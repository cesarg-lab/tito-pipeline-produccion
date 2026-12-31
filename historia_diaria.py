#!/usr/bin/env python3
"""historia_diaria.py — m³ trozados por faena y día de los últimos ~2 meses (reporte PG del NOC).

Alimenta el techo de la faena en la meta del día (meta_dia.py), que mira 30 días hacia atrás: el resto del
pipeline solo baja el mes en curso, y a comienzos de mes no habría con qué calcularlo. Se bajan
65 días para que también alcance al regenerar el mes recién cerrado.

NO crítico: si falla queda el archivo de la corrida anterior o ninguno, y el techo se calcula con
lo que haya del mes en curso. historia_diaria.json NO se versiona (este repo es público).
"""
import json
import sys
from datetime import datetime, timedelta

from meta_dia import HISTORIA_JSON

DIAS = 65


def main():
    import pandas as pd
    import requests
    import descargar_noc_api as noc
    from generar_tablero_faena import base_diaria

    hoy = datetime.now()
    s = requests.Session()
    s.verify = False
    s.headers.update({'User-Agent': 'Mozilla/5.0'})
    tok = noc.obtener_token_arcgis(s)
    try:
        noc.establecer_sesion(s, tok)
    except Exception:
        pass
    datos = noc.descargar_reporte(s, tok, 'PG', (hoy - timedelta(days=DIAS)).strftime('%Y-%m-%d'),
                                  hoy.strftime('%Y-%m-%d'))
    if not datos:
        print("⚠️  el NOC no entregó historia; se conserva el archivo anterior")
        return 1
    g = base_diaria(pd.DataFrame(datos))
    out = {fa: {str(r.dia): round(float(r.m3), 1) for r in x.itertuples()}
           for fa, x in g.groupby('faena')}
    HISTORIA_JSON.write_text(json.dumps(out, ensure_ascii=False), encoding='utf-8')
    print(f"✅ historia_diaria.json — {len(out)} faenas, {g.dia.min()} a {g.dia.max()}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
