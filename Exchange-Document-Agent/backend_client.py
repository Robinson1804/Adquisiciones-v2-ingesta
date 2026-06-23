from __future__ import annotations

import re
from pathlib import Path
from urllib.parse import quote

import requests

from config import Settings


class BackendClientError(RuntimeError):
    pass


class BackendClient:
    def __init__(self, settings: Settings) -> None:
        self.base_url = settings.app_api_url.rstrip("/")
        self.token = settings.app_api_token
        if not self.token:
            raise BackendClientError(
                "Falta APP_API_TOKEN en .env. Inicia sesion en la app y configura un token Bearer."
            )

    def _headers(self) -> dict[str, str]:
        return {"Authorization": f"Bearer {self.token}"}

    def _request(self, method: str, path: str, **kwargs) -> requests.Response:
        url = f"{self.base_url}{path}"
        headers = kwargs.pop("headers", {})
        headers.update(self._headers())
        try:
            response = requests.request(method, url, headers=headers, timeout=60, **kwargs)
        except requests.RequestException as exc:
            raise BackendClientError(f"No se pudo conectar con el backend: {exc}") from exc

        if response.status_code >= 400:
            detail = response.text
            try:
                detail = response.json().get("detail", detail)
            except Exception:
                pass
            raise BackendClientError(f"Backend devolvio {response.status_code}: {detail}")
        return response

    def listar_ingesta(self, estado: str = "PENDIENTE", limite: int = 20) -> dict:
        response = self._request(
            "GET",
            f"/ingesta/pendientes?estado={quote(estado)}",
        )
        data = response.json()
        data["items"] = data.get("items", [])[:limite]
        data["total_mostrado"] = len(data["items"])
        return data

    def ver_correo(self, ingesta_id: int) -> dict:
        return self._request("GET", f"/ingesta/{ingesta_id}").json()

    def buscar_procesos(self, texto: str, limite: int = 10) -> dict:
        response = self._request(
            "GET",
            f"/procesos?search={quote(texto)}&page=1&page_size={int(limite)}",
        )
        return response.json()

    def ver_proceso(self, proceso_id: int) -> dict:
        return self._request("GET", f"/procesos/{int(proceso_id)}").json()

    def guardar_propuesta(self, ingesta_id: int, payload: dict) -> dict:
        return self._request(
            "POST",
            f"/ingesta/{int(ingesta_id)}/propuesta",
            json=payload,
        ).json()

    def descargar_documento(self, doc_id: int, nombre_original: str, dest_dir: Path) -> Path:
        dest_dir.mkdir(parents=True, exist_ok=True)
        safe_name = _safe_filename(nombre_original or f"documento_{doc_id}")
        dest = dest_dir / f"{doc_id}_{safe_name}"
        response = self._request("GET", f"/ingesta/documentos/{int(doc_id)}", stream=True)
        with dest.open("wb") as fh:
            for chunk in response.iter_content(chunk_size=1024 * 512):
                if chunk:
                    fh.write(chunk)
        return dest


def _safe_filename(value: str) -> str:
    value = re.sub(r"[^\w.\- ]+", "_", value, flags=re.UNICODE).strip()
    value = value.replace(" ", "_")
    return value[:180] or "documento"
