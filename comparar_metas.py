"""Metas del mes: CMMS contra Excel, en paralelo (enero 2027).

Desde el 21-12-2026 la meta mensual de cada faena se arma y se aprueba en el CMMS
(pantalla Plan del mes: la editan los jefes de operaciones y la aprueba gerencia).
Durante enero el informe sigue usando la hoja CONFIGURACIÓN del Excel maestro; este
script solo COMPARA las dos y deja el resultado en comparar_metas.txt y en el log.
No cambia ningún informe. Desde febrero el informe pasará a leer la meta del CMMS.

Lee la RPC meta_mes_vigente(p_mes) con SUPABASE_URL + SUPABASE_KEY (clave de servicio).
Sin credenciales o sin metas aprobadas, lo dice y termina sin error.
"""
import json
import os
import sys
import urllib.error
import urllib.request
from datetime import date, datetime, timedelta, timezone

from generar_tablero_faena import metas_procesos

FAENA_TEAM = {'faena-m1-1': 'M1.1', 'faena-m1-2': 'M1.2', 'faena-m1-3': 'M1.3', 'faena-m1-4': 'M1.4',
              'faena-m5': 'M5', 'faena-m7': 'M7', 'faena-m9': 'M9', 'faena-m11': 'M11', 'faena-m17': 'M17'}
# Solo la meta de producción: volteo, madereo y clasificado se siguen tomando del Excel (César, 22-12-2026).
CAMPOS = {'PROCESADO': 'meta_procesado'}
TOLERANCIA = 0.5   # m³: diferencias menores son redondeo


def mes_del_informe(hoy=None):
    """El informe de la noche cubre el día de ayer (hora de Chile): ese es el mes que manda."""
    hoy = hoy or datetime.now(timezone(timedelta(hours=-3))).date()
    ayer = hoy - timedelta(days=1)
    return date(ayer.year, ayer.month, 1)


def metas_cmms(mes):
    url, key = os.environ.get('SUPABASE_URL'), os.environ.get('SUPABASE_KEY')
    if not url or not key:
        return None, 'sin SUPABASE_URL / SUPABASE_KEY'
    req = urllib.request.Request(
        url.rstrip('/') + '/rest/v1/rpc/meta_mes_vigente', data=json.dumps({'p_mes': mes.isoformat()}).encode(),
        method='POST', headers={'apikey': key, 'Authorization': 'Bearer ' + key, 'Content-Type': 'application/json'})
    try:
        filas = json.loads(urllib.request.urlopen(req, timeout=20).read())
    except urllib.error.HTTPError as e:
        return None, f'el CMMS respondió {e.code}'
    except Exception as e:  # red: no se compara hoy
        return None, f'sin conexión al CMMS ({e})'
    out = {}
    for f in filas:
        t = FAENA_TEAM.get(f.get('faena_id'))
        if t:
            out[t] = {p: (float(f[c]) if f.get(c) is not None else None) for p, c in CAMPOS.items()}
            out[t]['_version'] = f.get('version')
    return out, None


def comparar(excel, cmms):
    """Lista de líneas legibles: una por faena con meta aprobada, y qué proceso no calza."""
    lineas = []
    for t in FAENA_TEAM.values():
        c = cmms.get(t)
        if not c:
            lineas.append(f'{t}: sin meta aprobada en el CMMS (manda el Excel)')
            continue
        dif = []
        for p in CAMPOS:
            x, y = (excel.get(t) or {}).get(p), c.get(p)
            if x is None and y is None:
                continue
            if x is None or y is None or abs(x - y) > TOLERANCIA:
                dif.append(f'{p.lower()} Excel {x if x is not None else "—"} / CMMS {y if y is not None else "—"}')
        lineas.append(f'{t}: ' + ('calza' if not dif else 'NO CALZA: ' + '; '.join(dif)) + f' (versión {c["_version"]})')
    return lineas


def main():
    mes = mes_del_informe()
    cmms, err = metas_cmms(mes)
    if err:
        texto = f'Metas {mes:%m-%Y}: no se comparó, {err}.'
    else:
        texto = f'Metas {mes:%m-%Y}, CMMS contra Excel:\n' + '\n'.join(comparar(metas_procesos(), cmms))
    print(texto)
    with open('comparar_metas.txt', 'w', encoding='utf-8') as fh:
        fh.write(texto + '\n')
    return 0


if __name__ == '__main__':
    sys.exit(main())
