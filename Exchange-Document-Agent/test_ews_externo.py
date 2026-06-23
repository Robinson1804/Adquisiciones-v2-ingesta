"""Test de acceso EWS DESDE AFUERA de la red INEI.
Correr en la VPS (o cualquier maquina en internet, NO dentro del INEI).

  pip install exchangelib
  EWS_PASS='la-clave' python test_ews_externo.py

Resultado esperado si EWS funciona desde afuera:
  OK | cuenta: otin64@inei.gob.pe | inbox total: N
Si falla:
  - UnauthorizedError  -> el server rechaza auth desde afuera (EWS bloqueado externamente)
  - timeout / 503      -> el firewall/WAF no deja pasar EWS desde afuera
En cualquiera de esos casos -> el worker NO puede correr en VPS, hay que ir on-prem.
"""
import os

# NO forzamos NO_PROXY aca: en una VPS comun no hay proxy del INEI.
from exchangelib import (
    Account, BASIC, Build, Configuration, Credentials, DELEGATE, FailFast, NTLM, Version,
)
from exchangelib.errors import UnauthorizedError

SERVER = os.getenv("EWS_SERVER", "economicas2.inei.gob.pe")
EMAIL = os.getenv("EWS_EMAIL", "otin64@inei.gob.pe")
PASSWORD = os.environ["EWS_PASS"]
DOMAIN = os.getenv("EWS_DOMAIN", "INEI")
USER = os.getenv("EWS_USERNAME", "otin64")

version = Version(build=Build(14, 3, 123, 2))
user_dom = USER if ("\\" in USER or "@" in USER) else f"{DOMAIN}\\{USER}"

for auth, uname in ((BASIC, user_dom), (NTLM, user_dom), (BASIC, USER)):
    try:
        creds = Credentials(username=uname, password=PASSWORD)
        cfg = Configuration(server=SERVER, credentials=creds, auth_type=auth,
                            version=version, retry_policy=FailFast())
        acc = Account(primary_smtp_address=EMAIL, config=cfg,
                      autodiscover=False, access_type=DELEGATE)
        print(f"OK | auth={getattr(auth,'__name__',auth)} user={uname!r} | "
              f"cuenta: {acc.primary_smtp_address} | inbox total: {acc.inbox.total_count}")
        raise SystemExit(0)
    except UnauthorizedError as e:
        print(f"FAIL auth | {getattr(auth,'__name__',auth)} {uname!r} | {str(e).splitlines()[0][:100]}")
    except Exception as e:
        print(f"ERROR conexion | {getattr(auth,'__name__',auth)} {uname!r} | {type(e).__name__}: {str(e).splitlines()[0][:120]}")

print("\n>>> EWS NO autentica desde afuera -> plan B: correr el worker on-prem (tu PC o box INEI)")
raise SystemExit(1)
