#!/usr/bin/env python3
"""capacidad_equipos.py — m³ que rinden en un día bueno las máquinas de cada faena, por proceso.

César, 31-12-2026, sobre el techo de la meta del día: «debería tener directa relación a la
productividad de cada equipo». De acá sale ese techo (meta_dia.py):

    capacidad del proceso = Σ de sus máquinas ( m³/h en un día bueno × horas que trabaja )

Son las reglas de la pantalla Productividad del CMMS (millalemu-cmms, productividad/derivations.ts):
  · m³ de la máquina: volteo y madereo = árboles que declaró el jefe × VMA; procesado y
    clasificado = m³ del NOC, repartidos por horas si hay más de una máquina.
  · horas = diferencia entre horómetros del pre-uso; valen los días de 4 h o más y hasta 150 m³/h.
  · «día bueno» = percentil 80 de sus m³/h de los últimos 90 días, en el tramo de VMA del bosque
    donde está la faena (con 5 días o más en ese tramo; si no, su valor general).
Lo propio de la meta del día:
  · VMA del bosque = mediana de los últimos 3 días con producción. Horas = mediana de los últimos 14 días.
  · Solo las máquinas con pre-uso en los últimos 3 días: una detenida no suma.
  · Si a alguna de ellas le faltan datos (menos de 15 días) el proceso queda SIN capacidad y la
    meta usa el techo anterior, el de la faena. No se inventa un rendimiento.

Lee las tablas del CMMS con la clave de servicio, solo lectura. NO crítico. El archivo que escribe
trae cifras reales: NO se versiona (este repo es público).
"""
import json
import os
import sys
import urllib.request
from urllib.parse import quote
from bisect import bisect_right
from collections import defaultdict
from datetime import date, timedelta
from statistics import median

from cmms_config import team_de
from meta_dia import CAPACIDAD_JSON, _percentil

TRAMOS_VMA = [0.2, 0.4, 0.7, 1.0]
HORAS_MIN, M3H_MAX = 4, 150          # iguales a la pantalla del CMMS
VENTANA_RITMO, VENTANA_HORAS, DIAS_VMA = 90, 14, 3
DIAS_ACTIVA, MIN_DIAS_TRAMO, MIN_DIAS_EQUIPO = 3, 5, 15
BUENO = 0.80
DIAS_SALIDA = 65                     # alcanza para regenerar el mes recién cerrado
PROCESO = {'PM': 'PROCESADO', 'GM': 'CLASIFICADO', 'FM': 'VOLTEO', 'HM': 'VOLTEO'}  # resto: MADEREO
NO_PRODUCEN = ('AM', 'CG')           # asistencia y carros


def proceso_de(cod):
    """'PM-01' → 'PROCESADO'; None si no cuenta producción. Espejo de proceso_de_equipo del CMMS."""
    tipo = cod.split('-')[0].upper()
    return None if tipo in NO_PRODUCEN else PROCESO.get(tipo, 'MADEREO')


def horas_por_dia(lecturas):
    """[(date, horómetro)] → {date: horas}. Solo entre lecturas del mismo día o del siguiente."""
    out = defaultdict(float)
    lec = sorted(lecturas)
    for (d, h), (d2, h2) in zip(lec, lec[1:]):
        if (d2 - d).days <= 1 and 0.5 <= h2 - h <= 24:
            out[d] += h2 - h
    return {d: min(24.0, h) for d, h in out.items()}


def ritmos(horas, m3, vma):
    """{date: (m³/h, tramo de VMA)} de los días que valen."""
    return {d: (m3[d] / h, bisect_right(TRAMOS_VMA, vma[d])) for d, h in horas.items()
            if h >= HORAS_MIN and m3.get(d, 0) > 0 and vma.get(d, 0) > 0 and m3[d] / h <= M3H_MAX}


def rinde(eq, hoy, vma_hoy):
    """Lo que rinde una máquina `hoy` (mira solo días anteriores): dict con m3h, horas, m3 y dias."""
    prev = [(r, t) for d, (r, t) in eq['ritmos'].items() if hoy - timedelta(VENTANA_RITMO) <= d < hoy]
    hrs = [h for d, h in eq['horas'].items() if hoy - timedelta(VENTANA_HORAS) <= d < hoy and h >= HORAS_MIN]
    tramo = bisect_right(TRAMOS_VMA, vma_hoy) if vma_hoy else None
    del_tramo = [r for r, t in prev if t == tramo]
    vals = del_tramo if len(del_tramo) >= MIN_DIAS_TRAMO else [r for r, _ in prev]
    if len(prev) < MIN_DIAS_EQUIPO or not hrs:
        return dict(eq=eq['cod'], dias=len(prev), m3=None)
    m3h, h = _percentil(vals, BUENO), median(hrs)
    return dict(eq=eq['cod'], dias=len(prev), m3h=round(m3h, 1), horas=round(h, 1), m3=round(m3h * h, 1))


def vma_bosque(vma, hoy):
    """VMA donde está la faena: mediana de sus últimos días con producción. Uno solo no basta: un
    folio mal digitado pone un árbol gigante por un día y la meta del siguiente salta al triple."""
    ult = sorted(d for d in vma if d < hoy)[-DIAS_VMA:]
    return median(vma[d] for d in ult) if ult else None


def capacidad(equipos, lecturas, arboles, noc, vma_jefe, desde, hasta):
    """{faena: {proceso: {'dias': {iso: m³ | None}, 'equipos': {iso: [detalle por máquina]}}}}

    equipos = {id: (código, faena)} · lecturas = {id: [(date, horómetro)]} · arboles = {id: {date: n}}
    noc = {faena: {date: (m³, VMA)}} · vma_jefe = {faena: {date: VMA que corrigió el jefe}}"""
    grupos = defaultdict(list)
    for i, (cod, fa) in equipos.items():
        if proceso_de(cod):
            grupos[fa, proceso_de(cod)].append(dict(id=i, cod=cod, horas=horas_por_dia(lecturas.get(i, []))))
    out = {}
    for (fa, pro), eqs in sorted(grupos.items()):
        dias_noc = noc.get(fa, {})
        vma = {d: v for d, (_, v) in dias_noc.items()}
        declarado = pro in ('VOLTEO', 'MADEREO')
        if declarado:
            vma.update({d: v for d, v in vma_jefe.get(fa, {}).items() if d in vma})
        for e in eqs:
            if declarado:
                m3 = {d: n * vma[d] for d, n in arboles.get(e['id'], {}).items() if vma.get(d)}
            else:
                m3 = {d: dias_noc[d][0] * h / sum(x['horas'].get(d, 0) for x in eqs)
                      for d, h in e['horas'].items() if d in dias_noc}
            e['ritmos'] = ritmos(e['horas'], m3, vma)
        dias, detalle = {}, {}
        for n in range((hasta - desde).days + 1):
            hoy = desde + timedelta(n)
            act = [e for e in eqs if any(hoy - timedelta(DIAS_ACTIVA) <= d < hoy
                                         for d, _ in lecturas.get(e['id'], []))]
            det = detalle[hoy.isoformat()] = [rinde(e, hoy, vma_bosque(vma, hoy)) for e in act]
            dias[hoy.isoformat()] = (round(sum(x['m3'] for x in det), 1)
                                     if det and all(x['m3'] for x in det) else None)
        out.setdefault(fa, {})[pro] = dict(dias=dias, equipos=detalle)
    return out


def _tabla(url, key, tabla, consulta):
    """Todas las filas, de a 1.000 (el tope de PostgREST)."""
    filas = []
    while True:
        req = urllib.request.Request(
            f"{url.rstrip('/')}/rest/v1/{tabla}?{quote(consulta, safe="=&.,:*")}&limit=1000&offset={len(filas)}",
            headers={'apikey': key, 'Authorization': 'Bearer ' + key})
        pag = json.loads(urllib.request.urlopen(req, timeout=30).read())
        filas += pag
        if len(pag) < 1000:
            return filas


def leer_cmms(url, key, desde):
    """Las cinco entradas de capacidad(), desde las tablas del CMMS."""
    f = date.fromisoformat
    equipos = {}
    for r in _tabla(url, key, 'nodos_activos',
                    'select=id,nombre:data->>nombre,faena:data->>parentId&data->>parentId=like.faena-m*&order=id'):
        cod = str(r.get('nombre') or '').split(' ')[0]
        if len(cod) > 3 and cod[:2].isalpha() and cod[2] == '-' and cod[3].isdigit():
            equipos[r['id']] = (cod, team_de(r['faena']))
    lecturas, arboles = defaultdict(list), defaultdict(dict)
    for r in _tabla(url, key, 'preuso', 'select=equipo_id,fecha,horometro,horometro_ilegible'
                    f'&fecha=gte.{desde}&horometro=not.is.null&order=id'):
        if r['equipo_id'] in equipos and not r['horometro_ilegible']:
            lecturas[r['equipo_id']].append((f(r['fecha'][:10]), float(r['horometro'])))
    for r in _tabla(url, key, 'avance_equipo_dia', 'select=equipo_id,fecha,arboles'
                    f'&fecha=gte.{desde}&arboles=gt.0&order=equipo_id,fecha'):
        arboles[r['equipo_id']][f(r['fecha'][:10])] = r['arboles']
    noc, jefe = defaultdict(dict), defaultdict(dict)
    for r in _tabla(url, key, 'vma_faena_dia', f'select=faena_id,fecha,m3,vma&fecha=gte.{desde}&order=faena_id,fecha'):
        if r['m3'] is not None and r['vma']:
            noc[team_de(r['faena_id'])][f(r['fecha'][:10])] = (float(r['m3']), float(r['vma']))
    for r in _tabla(url, key, 'avance_faena', 'select=faena_id,fecha,vma_usado'
                    f'&fecha=gte.{desde}&vma_origen=eq.jefe&vma_usado=not.is.null&order=faena_id,fecha'):
        jefe[team_de(r['faena_id'])][f(r['fecha'][:10])] = float(r['vma_usado'])
    return equipos, lecturas, arboles, noc, jefe


def main():
    url, key = os.environ.get('SUPABASE_URL'), os.environ.get('SUPABASE_KEY')
    if not url or not key:
        print("⚠️  sin SUPABASE_URL / SUPABASE_KEY: la meta del día usa el techo de la faena")
        return 1
    from zoneinfo import ZoneInfo
    from datetime import datetime
    manana = datetime.now(ZoneInfo('America/Santiago')).date() + timedelta(1)
    desde = manana - timedelta(DIAS_SALIDA)
    out = capacidad(*leer_cmms(url, key, desde - timedelta(VENTANA_RITMO + 1)), desde, manana)
    CAPACIDAD_JSON.write_text(json.dumps(out, ensure_ascii=False), encoding='utf-8')
    sin = [f"{fa} {p.lower()}" for fa, ps in out.items() for p, x in ps.items() if not x['dias'][manana.isoformat()]]
    print(f"✅ capacidad_equipos.json — {len(out)} faenas"
          + (f" · sin datos suficientes de máquina: {', '.join(sin)}" if sin else ""))
    return 0


if __name__ == '__main__':
    sys.exit(main())
