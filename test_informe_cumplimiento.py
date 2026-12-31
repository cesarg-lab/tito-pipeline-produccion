"""Pruebas de lo que se agregó el 2026-09-09: rend real de volteo + horas por día del pre-uso."""
import sys; sys.path.insert(0, str(__import__("pathlib").Path(__file__).parent))
from generar_informe_faena import (rend_declarado, horas_preuso,
                                   plan_arboles, nota_planes, nota_respaldo, FAENA_ID)

MK = "2026-09"
ok = fail = 0
def eq(nom, got, esp):
    global ok, fail
    if got == esp or (isinstance(got, float) and isinstance(esp, float) and abs(got-esp) < 1e-6):
        ok += 1; print(f"  ✅ {nom}: {got}")
    else:
        fail += 1; print(f"  ❌ {nom}: obtuve {got!r}, esperaba {esp!r}")

# ── horas_preuso guarda las horas POR DÍA de los días medidos completos ──
print("horas_preuso · hfull_dia")
fa = 'M7'; fid = FAENA_ID[fa]
cmms = {'horas': {fid: {
    ('2026-09-01','VOLTEO'): {'horas': 8.0, 'equipos': 2, 'dotacion': 2},   # completo
    ('2026-09-02','VOLTEO'): {'horas': 5.0, 'equipos': 1, 'dotacion': 2},   # incompleto
    ('2026-09-03','VOLTEO'): {'horas': 9.0, 'equipos': 2, 'dotacion': 2},   # completo
    ('2026-08-31','VOLTEO'): {'horas': 99.,'equipos': 2, 'dotacion': 2},    # otro mes
}}}
hp = horas_preuso(fa, cmms, {}, MK)
eq("días completos", sorted(hp['VOLTEO']['dias_full']), [1, 3])
eq("horas por día", hp['VOLTEO']['hfull_dia'], {1: 8.0, 3: 9.0})
eq("no cruza de mes", hp['VOLTEO']['horas'], 22.0)

# ── rend_declarado ──
print("\nrend_declarado · volteo")
av = {'2026-09-01': {'vol_dia': 240.0},
      '2026-09-03': {'arb_vol_dia': 800},          # m³ nulo → se deriva con el VMA del NOC
      '2026-09-02': {'vol_dia': 999.0}}            # día sin pre-uso completo: NO debe entrar
vma = {3: 0.30}
r, h, nd = rend_declarado(hp, av, vma, MK, 'VOLTEO', 'vol_dia', 'arb_vol_dia')
eq("días usados", nd, 2)
eq("horas usadas (solo los 2 días declarados)", h, 17.0)
eq("rend = (240 + 800×0,30) ÷ 17", round(r, 3), round(480.0/17.0, 3))

print("\nrend_declarado · bordes")
eq("sin declaración → None", rend_declarado(hp, {}, vma, MK, 'VOLTEO','vol_dia','arb_vol_dia')[0], None)
eq("sin pre-uso → None", rend_declarado({}, av, vma, MK, 'VOLTEO','vol_dia','arb_vol_dia')[0], None)
eq("conteo sin VMA no inventa", rend_declarado(hp, {'2026-09-03': {'arb_vol_dia': 800}}, {},
                                               MK, 'VOLTEO','vol_dia','arb_vol_dia')[2], 0)
# un día declarado que NO tiene pre-uso completo no debe aportar horas ni m³
solo2 = rend_declarado(hp, {'2026-09-02': {'vol_dia': 999.0}}, vma, MK,'VOLTEO','vol_dia','arb_vol_dia')
eq("día sin pre-uso completo se ignora", solo2, (None, 0.0, 0))

print("\nnota_planes · UN recuadro para toda la columna Plan")
_np = nota_planes((8, 5.2, 41.6), 'SKIDDER 6X6 GRAPPLE', 'PIRA',
                  {'VOLTEO': 8855, 'PROCESADO': 8060, 'CLASIFICADO': None}, 28,
                  {'horas': 23.5, 'dias': 5, 'equipos': ['HM-05'], 'pct': 53.0, 'dias_pct': 5},
                  {'km_dia': 5.7}, {'km_dia': 15.2})
eq("un solo recuadro", _np.count('class=cob'), 1)
eq("plan de madereo", '41.6 m³/hr' in _np, True)
eq("plan de los otros tres", '28 días operables' in _np, True)
eq("delata la meta faltante", 'Clasificado' in _np, True)
eq("explica el sin-Plan UNA vez", _np.count('sin Plan'), 1)
eq("sin referencia de Arauco no revienta",
   'no publica referencia' in nota_planes(None, 'TORRE', 'EUNI', {}, 28, None, None, None), True)

print("\nnota_respaldo · toda la cobertura en un recuadro")
_nr = nota_respaldo({'VOLTEO': {'turnos': 7, 'dias': {1,2,3}}}, None, {'dias_fuera': 1, 'dias_ok': 7})
eq("un solo recuadro", _nr.count('class=cob'), 1)
eq("turnos de pre-uso", '7 turno(s)' in _nr, True)
eq("descarte de ciclos visible", 'descartado' in _nr, True)
eq("sin pre-uso lo dice", 'sin pre-usos' in nota_respaldo({}, None, None), True)

print("\nplan_arboles · M7 septiembre (meta volteo 8.855, VMA 0,342, 7 días declarados)")
eq("plan de los 7 días declarados", round(plan_arboles(8855, 28, 7, 0.342)), 6473)
eq("un día = plan diario ÷ VMA", round(plan_arboles(8855, 28, 1, 0.342)), 925)
eq("sin meta cargada", plan_arboles(None, 28, 7, 0.342), None)
eq("sin VMA no inventa", plan_arboles(8855, 28, 7, None), None)
eq("sin días declarados", plan_arboles(8855, 28, 0, 0.342), None)
# el período tiene que calzar: doble de días declarados, doble de plan
eq("escala con los días", plan_arboles(8855, 28, 14, 0.342), plan_arboles(8855, 28, 7, 0.342)*2)

print("\nbloque de productividad · 4 columnas como la planilla de Arauco")
src = open(__import__("pathlib").Path(__file__).parent / "generar_informe_faena.py",
           encoding="utf-8").read()
eq("cabecera sin Habitual", "Habitual</th>" in src, False)
eq("colspan del título", "colspan=4>{titulo}" in src, True)
eq("filas de 4 celdas", "for lab, plan, real, cum in filas" in src, True)
eq("el pie ya no la nombra", "<b>Habitual</b>" in src, False)

# ── BARRERA: nombres usados antes de existir ─────────────────────────────────────────
# Por qué está: el 2026-09-09 se usó `plan_arb` UNA LÍNEA antes de definirlo. `ast.parse`
# no lo ve (es sintaxis válida) y las pruebas de arriba tampoco (no ejecutan sheet()), así
# que llegó a producción. El run salió VERDE —el paso del informe es "no crítico": reintenta,
# avisa por Telegram y NO pisa el HTML publicado— y dejó el informe del día anterior en el
# hosting, que parece al día. Es exactamente el modo de falla que ya había mordido el 31-07.
#
# Se filtra a las DOS clases que revientan en runtime; el resto de pyflakes (imports sin usar,
# variables muertas) es ruido preexistente y una barrera que grita siempre no la mira nadie.
# Probada contra un caso bueno y uno malo antes de dejarla acá.
print("\nnombres usados antes de existir (pyflakes)")
import subprocess, pathlib
MORTALES = ('undefined name', 'referenced before assignment', 'local variable defined in enclosing scope')
_here = pathlib.Path(__file__).parent
try:
    for f in ('generar_informe_faena.py', 'generar_tablero_faena.py'):
        r = subprocess.run([sys.executable, '-m', 'pyflakes', str(_here / f)],
                           capture_output=True, text=True)
        graves = [l for l in r.stdout.splitlines() if any(m in l for m in MORTALES)]
        eq(f"{f} sin nombres indefinidos", graves, [])
except FileNotFoundError:
    print("  ⚠️  pyflakes no instalado (pip install pyflakes) — barrera omitida")

# ── HUMO: correr sheet() DE VERDAD ───────────────────────────────────────────────────
# La barrera de pyflakes tiene un punto ciego: dentro de un closure, un nombre usado antes
# de asignarse le parece una referencia legítima al scope de arriba. Comprobado — con
# CUMPL_OK definido después de fila_pg() que lo usa, pyflakes da CERO hallazgos y sheet()
# revienta con NameError en las 8 faenas. Solo ejecutarla lo detecta.
#
# Los 5 escenarios son los que de verdad se dan en producción: hoy 5 de 8 faenas no declaran
# nada y las metas por proceso pueden venir vacías, así que el camino "sin datos" se recorre
# más que el completo.
print("\nhumo · sheet() se ejecuta de punta a punta")
import pandas as pd
from generar_informe_faena import sheet, tabla_p75, teorico

def _g(mes="2026-09", faena="M7", dias=8):
    g = pd.DataFrame([dict(faena=faena, dia=f"{mes}-{d:02d}", predio="11076", especie="PIRA",
                           tec="SKIDDER 6X6 GRAPPLE", m3=250.0 + d, arb=800.0, hrs=10.0,
                           ciclos=40.0) for d in range(1, dias + 1)])
    g['VMA'] = (g.m3 / g.arb).round(3);   g['rend']  = (g.m3 / g.hrs).round(1)
    g['carga'] = (g.m3 / g.ciclos).round(2); g['ritmo'] = (g.ciclos / g.hrs).round(2)
    return g

_gg = _g(); _d, _cell = tabla_p75(_gg); _teo = teorico(_d)
_fid = FAENA_ID['M7']
_dias_dec = {f"2026-09-0{i}": {'vol_dia': 200.0, 'mad_dia': 190.0, 'arb_vol_dia': 700,
                               'arb_mad_dia': 650, 'ciclos_dia': 35} for i in range(1, 8)}
_cmms = {'horas': {_fid: {(f"2026-09-0{i}", pr): {'horas': 9.0, 'equipos': 1, 'dotacion': 1}
                          for i in range(1, 9)
                          for pr in ('VOLTEO', 'MADEREO', 'PROCESADO', 'CLASIFICADO')}},
         'avance_dias': {_fid: _dias_dec},
         'avance': {_fid: {'fecha': '2026-09-08', 'volteado': 100.0, 'cancha': 50.0,
                           'sin_clasificar': 0.0}},
         'shoveleo': {_fid: {}},
         'tp': {_fid: [{'fecha': '2026-09-03', 'dia': 3, 'proceso': 'MADEREO', 'horas': 9.5,
                        'causa': 'Volteo sin asistencia', 'nota': '', 'codigo': None,
                        'proceso_causante': None, 'tipo': 'perdida'}]}}
_mp = {'PROCESADO': 8060, 'VOLTEO': 8855, 'MADEREO': 8590, 'CLASIFICADO': 8060}
_1dia = {**_cmms, 'avance_dias': {_fid: {"2026-09-01": {'vol_dia': 200.0, 'arb_vol_dia': 700}}}}

_htmls = {}
for _nom, _c, _m in [("normal", _cmms, _mp), ("sin CMMS", {}, _mp),
                     ("sin metas por proceso", _cmms, {'PROCESADO': 8060}),
                     ("metas vacías", _cmms, {}), ("cobertura baja", _1dia, _mp)]:
    try:
        _h = sheet('M7', _gg, _cell, _teo, 8060, 468, _c, None, None, _m, None)
        _htmls[_nom] = _h
        eq(f"sheet() corre · {_nom}", bool(_h) and 'pgen' in _h, True)
    except Exception as _e:
        eq(f"sheet() corre · {_nom}", f"{type(_e).__name__}: {_e}", "sin excepción")

print("\nficha por proceso · reja de cobertura")
if 'normal' in _htmls:
    eq("las 4 filas están", all(x in _htmls['normal'] for x in
                                ('>Volteo<', '>Madereo<', '>Procesado<', '>Clasificado<')), True)
if 'cobertura baja' in _htmls:
    # 1 día declarado de 8 operables = 12% -> la proyección se calla y muestra la cobertura
    eq("con 1 de 8 días no proyecta", 'de 8 días' in _htmls['cobertura baja'], True)
if 'normal' in _htmls:
    eq("con 7 de 8 días sí proyecta", 'de 8 días' not in _htmls['normal'], True)
if 'metas vacías' in _htmls:
    eq("sin meta lo dice, no inventa",
       'sin meta cargada en CONFIGURACIÓN' in _htmls['metas vacías'], True)
if 'sin CMMS' in _htmls:
    eq("sin declaración lo dice",
       'no ha declarado producción' in _htmls['sin CMMS'], True)

# ── FILA AMARILLA = el día que viene, SIEMPRE con la Meta día de cada proceso ──────────
# (César, 2026-12-15). El informe de la noche trae lo notificado de hoy: la amarilla es
# mañana. Cuando mañana se notifica, esa fila se alinea con lo real y la amarilla avanza.
print("\nfila amarilla · el día que viene con la meta de cada proceso")
from datetime import datetime as _dt, timedelta as _td
import calendar as _cal, re as _re
_hoy = _dt.utcnow() - _td(hours=4)
_mk = _hoy.strftime('%Y-%m'); _hd = _hoy.day
_nm = _cal.monthrange(_hoy.year, _hoy.month)[1]
from datetime import date as _date
from feriados import es_feriado as _es_fer
from meta_dia import meta_dia, techo_dia
_feriado = lambda d: _es_fer(_hoy.year, _hoy.month, d)

def _amarilla(html):
    m = _re.search(r"<tr class=hoy><td class='[^']*'[^>]*>(\d\d)</td>(.*?)</tr>", html)
    if not m:
        return None, []
    celdas = _re.findall(r"<td[^>]*>(.*?)</td>", m.group(2))
    return int(m.group(1)), celdas

_mp_dic = {'PROCESADO': 8000, 'VOLTEO': 9062, 'MADEREO': 8708, 'CLASIFICADO': 8000}
for _nom, _ndias in [("NOC al día (trae hoy)", _hd), ("NOC un día atrás", _hd - 1)]:
    if _ndias < 1:
        continue
    _esp = max(_ndias + 1, _hd)
    while _esp <= _nm and _feriado(_esp):
        _esp += 1
    if _esp > _nm:
        print(f"  ({_nom}: fin de mes, no hay amarilla)"); continue
    _gh = _g(mes=_mk, dias=_ndias)
    _dh, _cellh = tabla_p75(_gh); _teoh = teorico(_dh)
    _decl = {f"{_mk}-{i:02d}": {'vol_dia': 200.0, 'mad_dia': 190.0} for i in range(1, _ndias + 1)}
    _hh = sheet('M7', _gh, _cellh, _teoh, 8000, 468, {**_cmms, 'avance_dias': {_fid: _decl}},
                None, None, _mp_dic, None)
    _dia, _c = _amarilla(_hh)
    eq(f"{_nom} · la amarilla es el {_esp:02d}", _dia, _esp)
    eq(f"{_nom} · 21 celdas como cualquier fila", len(_c) + 1, 21)   # +1 = la del día
    # orden: VMA(2) · VOLTEO Saldo,Meta,… (idx 2,3) · MADEREO (idx 8,9) · PROCESADO (idx 15,16)
    _ops = [d for d in range(1, _nm + 1) if not _feriado(d)]
    _quedan = len([d for d in _ops if d >= _esp])
    _num = lambda t: float(t.replace(',', ''))      # la hoja escribe los miles con coma
    # Con piso en el plan y techo en los mejores días (meta_dia.py): la faena de prueba declara
    # 200 y 190 m³ parejos, bajo el plan, así que cerca del fin de mes se le pide el plan.
    def _esperada(meta, por_dia):
        _pl = meta / len(_ops)
        _h = {k: por_dia for k in _decl}
        return meta_dia(meta - por_dia * _ndias, _quedan, _pl,
                        techo_dia(_h, _date(_hoy.year, _hoy.month, _esp), _pl)).m3
    _vol, _mad = _esperada(9062, 200.0), _esperada(8708, 190.0)
    eq(f"{_nom} · meta volteo", round(_num(_c[3])), round(_vol))
    eq(f"{_nom} · meta madereo", round(_num(_c[9])), round(_mad))
    eq(f"{_nom} · meta procesado con dato", _c[16] not in ('', '—'), True)
    eq(f"{_nom} · la tabla termina en la amarilla",
       f">{_esp + 1:02d}</td>" in _hh.split("<tr class=tot>")[0], False)

# ── FERIADOS (feriados.py, fuente única) ─────────────────────────────────────
# César, 2026-12-18: se trabaja el 25 y el 31 de diciembre de 2026.
print("\nferiados · 25-dic-2026 se trabaja, el resto de los irrenunciables no")
from feriados import es_feriado as _ef
from generar_informe_faena import dias_operables as _dop
eq("25-dic-2026 es operable", _ef(2026, 12, 25), False)
eq("31-dic-2026 es operable", _ef(2026, 12, 31), False)
eq("25-dic-2027 sigue siendo feriado", _ef(2027, 12, 25), True)
eq("1-ene-2027 sigue siendo feriado", _ef(2027, 1, 1), True)
eq("1-may-2026 sigue siendo feriado", _ef(2026, 5, 1), True)
eq("diciembre 2026: 31 días operables", len(_dop(2026, 12)[1]), 31)
eq("diciembre 2027: 30 días operables", len(_dop(2027, 12)[1]), 30)

print(f"\n{ok} ok · {fail} fallidas")
sys.exit(1 if fail else 0)
