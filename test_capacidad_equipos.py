"""Pruebas de capacidad_equipos.py. Cifras y máquinas inventadas: este repo es público."""
import sys; sys.path.insert(0, str(__import__("pathlib").Path(__file__).parent))
import io, json
from datetime import date, timedelta
import capacidad_equipos as ce

ok = fail = 0
def eq(nom, got, esp):
    global ok, fail
    if got == esp:
        ok += 1; print(f"  ✅ {nom}: {got}")
    else:
        fail += 1; print(f"  ❌ {nom}: obtuve {got!r}, esperaba {esp!r}")

D0 = date(2026, 3, 1)
dia = lambda n: D0 + timedelta(n)
HOY = dia(40)
lect = lambda hrs, n=41, ini=0: [(dia(ini + i), 1000 + hrs * i) for i in range(n)]

print("proceso_de")
eq("por prefijo", [ce.proceso_de(c) for c in ('PM-91', 'GM-91', 'FM-91', 'HM-91', 'SG-91', 'AP-91', 'AM-91', 'CG-91')],
   ['PROCESADO', 'CLASIFICADO', 'VOLTEO', 'VOLTEO', 'MADEREO', 'MADEREO', None, None])

print("\nhoras_por_dia")
eq("dos turnos el mismo día se suman",
   ce.horas_por_dia([(dia(0), 100), (dia(0), 108), (dia(1), 115)]), {dia(0): 15})
eq("día sin pre-uso, salto o retroceso no cuentan",
   ce.horas_por_dia([(dia(0), 100), (dia(2), 118), (dia(3), 900), (dia(4), 100)]), {})

print("\ncapacidad · procesado")
def cap(equipos, lecturas, arboles=None, noc=None, jefe=None):
    return ce.capacidad(equipos, lecturas, arboles or {}, noc or {}, jefe or {}, HOY, HOY)['M99']
noc = {'M99': {dia(i): (200.0, 0.5) for i in range(40)}}
c = cap({'a': ('PM-91', 'M99')}, {'a': lect(8)}, noc=noc)['PROCESADO']
eq("m³/h × horas", c['dias'][HOY.isoformat()], 200.0)
eq("y el detalle de la máquina", c['equipos'][HOY.isoformat()],
   [dict(eq='PM-91', dias=40, m3h=25.0, horas=8, m3=200.0)])
c = cap({'a': ('PM-91', 'M99'), 'b': ('PM-92', 'M99')}, {'a': lect(8), 'b': lect(4)}, noc=noc)['PROCESADO']
eq("dos máquinas se reparten el m³ del NOC por horas",
   [round(e['m3'], 1) for e in c['equipos'][HOY.isoformat()]], [133.3, 66.7])
c = cap({'a': ('PM-91', 'M99'), 'b': ('PM-92', 'M99')}, {'a': lect(8), 'b': lect(8, 30)}, noc=noc)['PROCESADO']
eq("la detenida (sin pre-uso en 3 días) no suma", [e['eq'] for e in c['equipos'][HOY.isoformat()]], ['PM-91'])
c = cap({'a': ('PM-91', 'M99')}, {'a': lect(8, 11, 30)}, noc=noc)['PROCESADO']
eq("máquina con pocos días → sin capacidad", c['dias'][HOY.isoformat()], None)
c = cap({'a': ('PM-91', 'M99')}, {'a': lect(8, 30)}, noc=noc)['PROCESADO']
eq("ninguna activa → sin capacidad", c['dias'][HOY.isoformat()], None)

print("\ncapacidad · el bosque cambia el rendimiento")
# 30 días en árbol grande a 25 m³/h; los últimos 10 en árbol chico a 10 m³/h
noc2 = {'M99': {dia(i): (200.0, 0.8) if i < 30 else (80.0, 0.15) for i in range(40)}}
c = cap({'a': ('PM-91', 'M99')}, {'a': lect(8)}, noc=noc2)['PROCESADO']
eq("usa lo que rindió en ese tramo de VMA", c['dias'][HOY.isoformat()], 80.0)
noc3 = {'M99': {**noc2['M99'], dia(38): (80.0, 0.5), dia(39): (80.0, 0.5)}}
c = cap({'a': ('PM-91', 'M99')}, {'a': lect(8)}, noc=noc3)['PROCESADO']
eq("tramo sin 5 días → su valor general", c['dias'][HOY.isoformat()], 200.0)
noc4 = {'M99': {**noc2['M99'], dia(39): (80.0, 9.0)}}
c = cap({'a': ('PM-91', 'M99')}, {'a': lect(8)}, noc=noc4)['PROCESADO']
eq("un solo VMA disparado no mueve la meta", c['dias'][HOY.isoformat()], 80.0)

print("\ncapacidad · volteo y madereo")
arb = {'v': {dia(i): 200 for i in range(40)}}
c = cap({'v': ('HM-91', 'M99')}, {'v': lect(8)}, arb, noc)['VOLTEO']
eq("árboles del jefe × VMA", c['dias'][HOY.isoformat()], 100.0)
c = cap({'v': ('HM-91', 'M99')}, {'v': lect(8)}, arb, noc, {'M99': {dia(i): 0.6 for i in range(40)}})['VOLTEO']
eq("si el jefe corrigió el VMA, manda el suyo", c['dias'][HOY.isoformat()], 120.0)
c = cap({'v': ('HM-91', 'M99')}, {'v': lect(8)},
        {'v': {dia(i): 200 if i % 2 else 9000 for i in range(40)}}, noc)['VOLTEO']
eq("conteo imposible (más de 150 m³/h) se descarta", c['dias'][HOY.isoformat()], 100.0)
c1 = ce.capacidad({'v': ('HM-91', 'M99')}, {'v': lect(8)}, arb, noc, {}, dia(30), HOY)['M99']['VOLTEO']['dias']
arb2 = {'v': {**arb['v'], dia(35): 1}}
c2 = ce.capacidad({'v': ('HM-91', 'M99')}, {'v': lect(8)}, arb2, noc, {}, dia(30), HOY)['M99']['VOLTEO']['dias']
eq("un día no mira lo que pasó después", c1[dia(35).isoformat()] == c2[dia(35).isoformat()], True)

print("\nlectura por páginas")
urls = []
def falso(req, timeout):
    urls.append(req.full_url)
    n = int(req.full_url.split('offset=')[1])
    return io.BytesIO(json.dumps([{}] * (1000 if n < 2000 else 7)).encode())
ce.urllib.request.urlopen = falso
eq("junta todas las páginas", len(ce._tabla('https://x/', 'k', 't', 'select=n:data->>nombre&order=id')), 2007)
eq("la consulta va codificada", '>' in urls[0], False)

print(f"\n{ok} ok · {fail} con falla")
sys.exit(1 if fail else 0)
