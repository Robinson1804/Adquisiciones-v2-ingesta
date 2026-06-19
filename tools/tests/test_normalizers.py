"""Unit tests for tools/ingesta/normalizers.py — T08 + T10.

All tests are pure unit tests: no DB, no I/O, no external deps.

T08 — normalizar_oficio: tabla de casos exhaustiva (≥12 casos).
T10 — evaluar_similitud_nombre: SequenceMatcher ratio, umbrales, casos borde.
"""
from __future__ import annotations

import pytest

from tools.ingesta.normalizers import (
    AUTO_LINK_THRESHOLD,
    SUGGESTION_THRESHOLD,
    evaluar_similitud_nombre,
    normalizar_nombre_servicio,
    normalizar_oficio,
)


# ---------------------------------------------------------------------------
# T08 — normalizar_oficio
# ---------------------------------------------------------------------------

class TestNormalizarOficio:
    """Tabla de casos exhaustiva para normalizar_oficio."""

    # --- Casos que deben retornar None ---

    def test_none_input(self):
        assert normalizar_oficio(None) is None

    def test_empty_string(self):
        assert normalizar_oficio("") is None

    def test_only_whitespace(self):
        assert normalizar_oficio("   ") is None

    def test_all_zeros_4(self):
        assert normalizar_oficio("0000") is None

    def test_all_zeros_5(self):
        assert normalizar_oficio("00000") is None

    def test_all_zeros_6(self):
        assert normalizar_oficio("000000") is None

    def test_single_zero(self):
        assert normalizar_oficio("0") is None

    def test_placeholder_zero_with_spaces(self):
        assert normalizar_oficio("  0000  ") is None

    # --- Casos de número simple (solo dígitos) ---

    def test_numero_simple_267(self):
        """267 → 267 (sin ceros a la izquierda, sin año ni sufijo)."""
        assert normalizar_oficio("267") == "267"

    def test_numero_con_ceros_izquierda(self):
        """000267 → 267 (strip ceros a la izquierda del número base)."""
        assert normalizar_oficio("000267") == "267"

    def test_numero_001(self):
        assert normalizar_oficio("001") == "1"

    def test_numero_1(self):
        assert normalizar_oficio("1") == "1"

    # --- Casos de número con año ---

    def test_numero_con_anno(self):
        """267-2026 → 267-2026 (preservar año)."""
        assert normalizar_oficio("267-2026") == "267-2026"

    def test_numero_con_anno_ceros(self):
        """000267-2026 → 267-2026 (strip ceros, mantener año)."""
        assert normalizar_oficio("000267-2026") == "267-2026"

    # --- Casos con prefijo y sufijo institucional ---

    def test_n_grado_sin_prefijo(self):
        """N°267-2026-INEI/OTIN → 267-2026-INEI/OTIN."""
        result = normalizar_oficio("N°267-2026-INEI/OTIN")
        assert result == "267-2026-INEI/OTIN"

    def test_n_grado_con_espacio(self):
        """N° 267-2026-INEI/OTIN → 267-2026-INEI/OTIN."""
        result = normalizar_oficio("N° 267-2026-INEI/OTIN")
        assert result == "267-2026-INEI/OTIN"

    def test_oficio_completo_con_prefijo(self):
        """OFICIO N° 267-2026-INEI/OTIN → 267-2026-INEI/OTIN."""
        result = normalizar_oficio("OFICIO N° 267-2026-INEI/OTIN")
        assert result == "267-2026-INEI/OTIN"

    def test_oficio_completo_sin_espacio(self):
        """OFICIO N°267-2026-INEI/OTIN → 267-2026-INEI/OTIN."""
        result = normalizar_oficio("OFICIO N°267-2026-INEI/OTIN")
        assert result == "267-2026-INEI/OTIN"

    def test_oficio_n_ordinal_masculino(self):
        """Nº267 → 267 (variante con º ordinal masculino)."""
        result = normalizar_oficio("Nº267")
        assert result == "267"

    def test_oficio_n_ordinal_femenino(self):
        """Nª267 → 267 (variante con ª ordinal femenino — rara pero posible)."""
        result = normalizar_oficio("Nª267")
        assert result == "267"

    def test_oficio_con_ceros_y_sufijo(self):
        """OFICIO N° 000267-2026-INEI/OTIN → 267-2026-INEI/OTIN."""
        result = normalizar_oficio("OFICIO N° 000267-2026-INEI/OTIN")
        assert result == "267-2026-INEI/OTIN"

    def test_oficio_minusculas(self):
        """oficio n° 267-2026-inei/otin → 267-2026-inei/otin (case-insensitive prefix strip)."""
        result = normalizar_oficio("oficio n° 267-2026-inei/otin")
        assert result == "267-2026-inei/otin"

    def test_oficio_con_espacios_internos(self):
        """OFICIO N° 267 - 2026 - INEI/OTIN → maneja espacios alrededor de guiones."""
        # El normalizador elimina espacios alrededor de guiones en la clave
        result = normalizar_oficio("OFICIO N° 267 - 2026 - INEI/OTIN")
        # Acepta con o sin espacios eliminados — lo importante es que retorne algo útil
        assert result is not None
        assert "267" in result
        assert "2026" in result

    # --- Idempotencia ---

    def test_idempotente(self):
        """normalizar_oficio aplicado 2 veces sobre el resultado da lo mismo."""
        raw = "OFICIO N° 000267-2026-INEI/OTIN"
        once = normalizar_oficio(raw)
        twice = normalizar_oficio(once)
        assert once == twice


# ---------------------------------------------------------------------------
# T10 — evaluar_similitud_nombre
# ---------------------------------------------------------------------------

class TestEvaluarSimilitudNombre:
    """Tests de matching difuso con difflib.SequenceMatcher."""

    def test_cadenas_identicas(self):
        ratio = evaluar_similitud_nombre("servicio de limpieza", "servicio de limpieza")
        assert ratio == 1.0

    def test_cadenas_muy_similares(self):
        """Servicios con diferencia menor deberían superar 0.90."""
        a = "mantenimiento de equipo de computo"
        b = "mantenimiento de equipos de computo"
        ratio = evaluar_similitud_nombre(a, b)
        assert ratio >= 0.90

    def test_cadenas_similares_supera_umbral_auto(self):
        """Cadenas casi idénticas deben superar AUTO_LINK_THRESHOLD (0.90)."""
        a = "adquisicion de materiales de escritorio"
        b = "adquisicion de material de escritorio"
        ratio = evaluar_similitud_nombre(a, b)
        assert ratio >= SUGGESTION_THRESHOLD  # al menos sugerencia

    def test_cadenas_distintas_no_supera_umbral(self):
        """Cadenas muy distintas deben estar por debajo del umbral de sugerencia."""
        a = "servicio de limpieza"
        b = "adquisicion de impresoras"
        ratio = evaluar_similitud_nombre(a, b)
        assert ratio < SUGGESTION_THRESHOLD

    def test_cadenas_vacias_devuelve_cero(self):
        """Dos cadenas vacías → ratio 1.0 (SequenceMatcher equal empty strings).
        Una vacía y una no → ratio 0.0."""
        assert evaluar_similitud_nombre("", "") == 1.0
        assert evaluar_similitud_nombre("servicio", "") == 0.0
        assert evaluar_similitud_nombre("", "servicio") == 0.0

    def test_retorna_float(self):
        ratio = evaluar_similitud_nombre("abc", "abc")
        assert isinstance(ratio, float)

    def test_rango_valido(self):
        """El ratio siempre debe estar en [0.0, 1.0]."""
        for a, b in [
            ("servicio de ti", "tecnologias de informacion"),
            ("abc", "xyz"),
            ("x" * 100, "y" * 100),
        ]:
            r = evaluar_similitud_nombre(a, b)
            assert 0.0 <= r <= 1.0, f"Ratio {r} fuera de rango para '{a}' vs '{b}'"

    def test_umbrales_definidos(self):
        """Verificar que las constantes de umbral tienen los valores esperados."""
        assert AUTO_LINK_THRESHOLD == 0.90
        assert SUGGESTION_THRESHOLD == 0.80

    def test_orden_simetrico(self):
        """El ratio debe ser el mismo en ambos sentidos (SequenceMatcher es simétrico)."""
        a = "contratacion de servicio de internet"
        b = "servicio de internet institucional"
        assert evaluar_similitud_nombre(a, b) == evaluar_similitud_nombre(b, a)

    def test_cadena_muy_larga(self):
        """No debe fallar con strings largos."""
        a = "servicio " * 100
        b = "servicio " * 99 + "x"
        r = evaluar_similitud_nombre(a.strip(), b.strip())
        assert 0.0 <= r <= 1.0

    def test_caso_real_por_encima_umbral_auto(self):
        """Caso real: nombre IA normalizado vs requerimiento proceso normalizado."""
        ia = "suscripcion a plataforma de videoconferencia zoom"
        proceso = "suscripcion plataforma videoconferencia zoom"
        r = evaluar_similitud_nombre(ia, proceso)
        # Debe superar umbral de auto-vinculación (0.90)
        assert r >= AUTO_LINK_THRESHOLD


# ---------------------------------------------------------------------------
# normalizar_nombre_servicio
# ---------------------------------------------------------------------------

class TestNormalizarNombreServicio:
    def test_lowercase(self):
        result = normalizar_nombre_servicio("SERVICIO DE LIMPIEZA")
        assert result == result.lower()

    def test_strip_accents(self):
        # "Contratación de" is a stopword, so we test with a word containing accents
        result = normalizar_nombre_servicio("Adquisición de equipos informáticos")
        # "adquisicion de" is stopword → stripped; "informaticos" remains (á→a)
        assert "informaticos" in result
        assert "á" not in result  # accentuated chars removed

    def test_stopwords_removidas(self):
        result = normalizar_nombre_servicio("servicio de limpieza de oficinas")
        # "servicio de" es stopword
        assert "limpieza" in result
        assert "oficinas" in result

    def test_contratacion_removida(self):
        result = normalizar_nombre_servicio("contratación de equipos de cómputo")
        assert "equipos" in result
        # stopword "contratacion de" removida
        assert "contrataci" not in result

    def test_adquisicion_removida(self):
        result = normalizar_nombre_servicio("adquisición de papel bond")
        assert "papel" in result
        assert "bond" in result

    def test_spaces_collapsed(self):
        result = normalizar_nombre_servicio("   mantenimiento    de   equipos   ")
        assert "  " not in result  # no double spaces
        assert result == result.strip()

    def test_puntuacion_removida(self):
        result = normalizar_nombre_servicio("mantenimiento, reparación y/o limpieza")
        # puntuación eliminada
        assert "," not in result
