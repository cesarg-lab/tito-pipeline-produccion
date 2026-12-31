"""Pruebas de la meta del día con piso y techo (meta_dia.py) y de su uso en el informe de faena.
Cifras inventadas: este repo es público."""
import sys; sys.path.insert(0, str(__import__("pathlib").Path(__file__).parent))
from datetime import date, timedelta
import pandas as pd
from meta_dia import (techo_dia, meta_dia, metas_del_mes, ritmo_cierre, meta_total, unir_historia,
                      cargar_historia, corto, Meta)
import generar_informe_faena as inf

ok = fail = 0
def eq(nom, got, esp):
    global ok, fail
    if got == esp or (isinstance(got, (int, float)) and isinstance(esp, (int, float)) and abs(got-esp) < 1e-6):
        ok += 1; print(f"  ✅ {nom}: {got}")
    else:
        fail += 1; print(f"  ❌ {nom}: obtuve {got!r}, esperaba {esp!r}")

def serie(ini, vals):
    return {(ini + timedelta(days=i)).isoformat(): v for i, v in enumerate(vals)}

print("techo_dia")
h = serie(date(2026, 3, 1), [100 + 10*i for i in range(11)])       # 100..200
eq("percentil 90", techo_dia(h, date(2026, 3, 12), 50), 190)
eq("nunca menos que el plan", techo_dia(h, date(2026, 3, 12), 250), 250)
eq("no mira el mismo día ni los siguientes",
   techo_dia({**h, '2026-03-12': 9999, '2026-03-13': 9999}, date(2026, 3, 12), 50), 190)
eq("no mira más atrás de 30 días", techo_dia({**h, '2026-02-09': 9999}, date(2026, 3, 12), 50), 190)
eq("sin declarar, en cero o casi cero no cuentan",
   techo_dia({**h, '2026-02-26': None, '2026-02-27': 0, '2026-02-28': 0.3}, date(2026, 3, 12), 50), 190)
eq("menos de 7 días con dato → sin techo",
   techo_dia(serie(date(2026, 3, 1), [300]*6), date(2026, 3, 12), 80), None)
eq("sin historia → sin techo", techo_dia({}, date(2026, 3, 12), 80), None)

print("\ntecho_dia · con lo que rinden las máquinas")
f12 = date(2026, 3, 12)
eq("mandan las máquinas, no la historia de la faena", techo_dia(h, f12, 50, {'2026-03-12': 260}), 260)
eq("también cuando rinden menos que los mejores días", techo_dia(h, f12, 50, {'2026-03-12': 140}), 140)
eq("nunca menos que el plan", techo_dia(h, f12, 150, {'2026-03-12': 140}), 150)
eq("conteos del jefe: no pasa de lo que logra la faena", techo_dia(h, f12, 50, {'2026-03-12': 900}, True), 190)
eq("ese día sin dato de máquinas → el de la faena", techo_dia(h, f12, 50, {'2026-03-12': None}), 190)
eq("faena sin historia, con máquinas conocidas", techo_dia({}, f12, 50, {'2026-03-12': 120}), 120)
import meta_dia as md
md.PISO_PLAN = False
eq("sin piso la meta sigue a las máquinas aunque sea menos que el plan",
   meta_dia(2000, 1, 150, techo_dia(h, f12, 150, {'2026-03-12': 140})), Meta(140, True, 2000))
md.PISO_PLAN = True

print("\nmeta_dia")
eq("al día: la exigida", meta_dia(1000, 5, 150, 300), Meta(200, False, 200))
eq("adelantada: piso en el plan", meta_dia(100, 5, 150, 300), Meta(150, False, 150))
eq("atrasada: techo, y queda dicho", meta_dia(2000, 1, 150, 300), Meta(300, True, 2000))
eq("meta ya cumplida (falta negativa)", meta_dia(-50, 3, 150, 300), Meta(150, False, 150))
eq("sin techo: se pide el plan y no se afirma nada", meta_dia(2000, 1, 150, None), Meta(150, False, 2000))
eq("en el límite no avisa", meta_dia(300.4, 1, 150, 300).topada, False)

print("\nmetas_del_mes · atrasada")
ops = list(range(1, 31))                          # abril: 30 días, sin feriados
prod = {d: 100 for d in range(1, 30)}             # plan 200, hace 100
prev = serie(date(2026, 3, 1), [100, 220]*15 + [100])
m = metas_del_mes(6000, prod, ops, 2026, 4, prev)
eq("día 1 pide el plan", m[1].m3, 200)
eq("la exigida del último día es todo el atraso", m[30].exigida, 3100)
eq("ninguna meta pasa del mejor nivel reciente", max(x.m3 for x in m.values()) <= 220, True)
eq("nunca baja del plan", min(x.m3 for x in m.values()) >= 200, True)
eq("la meta de un día no cambia con lo que pasa después",
   metas_del_mes(6000, {d: 100 for d in range(1, 10)}, ops, 2026, 4, prev)[10], m[10])
print("\nmetas_del_mes · casos con pocos datos")
m = metas_del_mes(6000, {}, ops, 2026, 4, {})
eq("inicio de mes sin historia → plan", m[1], Meta(200, False, 200))
m = metas_del_mes(6000, {1: 0, 2: 0, 3: 0}, ops, 2026, 4, {})
eq("faena nueva atrasada → plan, sin afirmar que no se alcanza", (m[4].m3, m[4].topada), (200, False))
eq("feriado no lleva meta", 18 in metas_del_mes(6000, {}, [d for d in ops if d != 18], 2026, 4), False)
eq("sin meta cargada → vacío", metas_del_mes(0, prod, ops, 2026, 4, prev), {})

print("\nritmo_cierre / meta_total / historia")
eq("mes cerrado → None", ritmo_cierre(6000, 5000, 0, 30, {}, 2026, 4, 30), None)
eq("último día del mes no se cae", ritmo_cierre(6000, 5000, 1, 31, {}, 2026, 12, 31).exigida, 1000)
a, b = Meta(200, False, 200), Meta(300, True, 900)
eq("el total es la suma de lo que se pide", meta_total(1100, [a, b, None]), Meta(500, True, 1100))
eq("sin topes el total no cambia", meta_total(390, [a, a]), Meta(390, False, 390))
eq("del mes en curso manda la salida, no el archivo",
   unir_historia({'2026-03-31': 5, '2026-04-01': 99}, '2026-04', {1: 7}), {'2026-03-31': 5, '2026-04-01': 7})
eq("sin archivo → vacío", cargar_historia('/no/existe.json'), {})
eq("código corto", (corto('Millalemu 1.3'), corto('M9')), ('M1.3', 'M9'))

print("\ninforme · producción general")
def jul(vals): return pd.DataFrame({'dia': [f"2026-04-{d:02d}" for d in range(1, len(vals)+1)], 'm3': vals})
pg = inf.prod_general(jul([100.]*29), 6000, 2026, 4, 29, historia=unir_historia(prev, '2026-04', {d: 100 for d in range(1, 30)}))
eq("un día para el cierre: techo", (pg['meta_dia_req'] < 230, pg['topada'], pg['mes_cerrado']), (True, True, False))
txt = inf.nota_meta_dia(pg)
eq("dice que no se alcanza, el cierre y lo que falta",
   all(x in txt for x in ("no se alcanza", "3,000", "6,000", "queda <b>1</b> día")), True)
pg = inf.prod_general(jul([200.]*20), 6000, 2026, 4, 20)
eq("al día: texto de siempre", ("Meta día para llegar" in inf.nota_meta_dia(pg), pg['topada']), (True, False))
pg = inf.prod_general(jul([100.]*30), 6000, 2026, 4, 30)
eq("mes cerrado: no pide meta", ("Mes cerrado" in inf.nota_meta_dia(pg), "faltaron <b>3,000" in inf.nota_meta_dia(pg)), (True, True))

pg = inf.prod_general(jul([100.]*29), 6000, 2026, 4, 29, historia=prev, equipos={
    'dias': {'2026-04-30': 240}, 'equipos': {'2026-04-30': [dict(eq='PM-99', dias=40, m3h=30.0, horas=8.0, m3=240.0)]}})
eq("la nota dice de qué máquina sale el número",
   (pg['meta_dia_req'], "PM-99: 30.0 m³/h × 8.0 h = 240 m³" in inf.nota_meta_dia(pg)), (240, True))

pg = inf.prod_general(jul([100.]*29), 6000, 2026, 4, 29, historia=prev, equipos={
    'dias': {'2026-04-30': 150}, 'equipos': {'2026-04-30': [dict(eq='PM-99', dias=40, m3h=15.0, horas=10.0, m3=150.0)]}})
eq("si la máquina rinde menos que el plan, lo dice",
   (pg['meta_dia_req'], "no baja del plan" in inf.nota_meta_dia(pg)), (200, True))

print("\ninforme · hoja completa, faena muy atrasada a dos días del cierre")
g = pd.DataFrame([dict(faena="M7", dia=f"2026-04-{d:02d}", predio="1", especie="PIRA",
                       tec="SKIDDER 6X6 GRAPPLE", m3=100.0 + d % 3, arb=400.0, hrs=10.0, ciclos=40.0)
                  for d in range(1, 29)])
g['VMA'] = g.m3 / g.arb; g['rend'] = g.m3 / g.hrs; g['carga'] = g.m3 / g.ciclos; g['ritmo'] = g.ciclos / g.hrs
_d, _cell = inf.tabla_p75(g)
fid = inf.FAENA_ID['M7']
av = {f"2026-04-{d:02d}": {'vol_dia': 5.0 if d == 28 else 90.0, 'mad_dia': None if d % 2 else 95.0,
                           'arb_vol_dia': 300, 'arb_mad_dia': None} for d in range(1, 29)}
html = inf.sheet('M7', g, _cell, inf.teorico(_d), 6000, 100, {'avance_dias': {fid: av}}, None, None,
                 {'PROCESADO': 6000, 'VOLTEO': 9000, 'MADEREO': 9000, 'CLASIFICADO': 6000}, None, prev)
eq("avisa que no se alcanza y el atraso", all(x in html for x in ("no se alcanza", "Atraso contra el plan")), True)
eq("no queda 'Volumen a recuperar'", "Volumen a recuperar" in html, False)
fila28 = html.split(">28</td>")[1].split("</tr>")[0]
eq("5 m³ de volteo no es verde aunque la meta sea de miles", "<td class=bajo title='5 de" in fila28, True)
import re
topes = [float(x.replace(',', '')) for x in re.findall(r"<td class=tope[^>]*>([\d,]+)</td>", html)]
eq("hay metas con tope y ninguna es imposible", (len(topes) > 0, max(topes) <= 300), (True, True))

print(f"\n{ok} ok · {fail} con falla")
sys.exit(1 if fail else 0)
