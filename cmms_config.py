"""Faenas cerradas y feriados que se trabajan, leídos del CMMS (pedido de César, 22-12-2026: «Alinéalo»).

Desde el 22-12-2026 gerencia los cambia en el CMMS (Plan del mes → «Faenas y feriados»), tablas
plan_faena y plan_feriado_trabajado. El informe, la grilla, el resumen, los KPIs y
producciones.millalemu.com los leen de ahí, igual que el Plan del mes.

Usa SUPABASE_URL + SUPABASE_KEY (clave de servicio, las mismas de publicar_vma.py). Si faltan o el
CMMS no responde, devuelve None y cada módulo usa su lista local (faenas_cerradas.json, feriados.py),
que queda como respaldo. Se pide una vez por proceso.
"""
import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import date

_cache = {}


def _avisar(texto):
    print(f"[cmms_config] {texto}", file=sys.stderr)


def _leer(tabla, select):
    if tabla in _cache:
        return _cache[tabla]
    url, key = os.environ.get("SUPABASE_URL"), os.environ.get("SUPABASE_KEY")
    filas = None
    if not url or not key:
        _avisar(f"{tabla}: sin SUPABASE_URL / SUPABASE_KEY, se usa la lista local")
    else:
        req = urllib.request.Request(
            url.rstrip("/") + f"/rest/v1/{tabla}?select=" + urllib.parse.quote(select),
            headers={"apikey": key, "Authorization": "Bearer " + key})
        try:
            filas = json.loads(urllib.request.urlopen(req, timeout=20).read())
            if not isinstance(filas, list):
                filas = None
        except Exception as e:  # red o tabla que no existe: respaldo local
            _avisar(f"{tabla}: el CMMS no respondió ({e}), se usa la lista local")
            filas = None
        if filas is not None:
            _avisar(f"{tabla}: {len(filas)} filas del CMMS")
    _cache[tabla] = filas
    return filas


def team_de(faena_id):
    """'faena-m1-1' → 'M1.1'; 'faena-m17' → 'M17'."""
    s = str(faena_id or "")
    if not s.startswith("faena-m"):
        return None
    return "M" + s[len("faena-m"):].replace("-", ".")


def faenas_cerradas_cmms():
    """{team: date del último día} de plan_faena, o None si no se pudo leer."""
    filas = _leer("plan_faena", "faena_id,ultimo_dia")
    if filas is None:
        return None
    out = {}
    for f in filas:
        t, d = team_de(f.get("faena_id")), f.get("ultimo_dia")
        if not t or not d:
            continue
        try:
            out[t] = date.fromisoformat(str(d)[:10])
        except ValueError:
            continue
    return out


def feriados_trabajados_cmms():
    """{'AAAA-MM-DD', …} de plan_feriado_trabajado, o None si no se pudo leer."""
    filas = _leer("plan_feriado_trabajado", "fecha")
    if filas is None:
        return None
    return {str(f.get("fecha"))[:10] for f in filas if f.get("fecha")}
