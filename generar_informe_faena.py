#!/usr/bin/env python3
"""
generar_informe_faena.py — INFORME ÚNICO por faena con la FORMA del "Tablero de Gestión
Diaria de Faena" de Arauco (la pizarra física), SOLO la mitad de PRODUCTIVIDAD.

Fusiona en un solo descargable/imprimible lo que hoy son dos pestañas (Tablero + Tablas de
Productividad). 1 hoja A4 por faena (page-break) + botón "Imprimir / Guardar PDF".
Es una GUÍA que el jefe de faena LLENA en terreno: pre-llena lo que el NOC ya sabe (trozado
real por día, metas, ritmo del procesador, VMA) y deja "por reportar" lo que solo el jefe sabe
(volteo, madereo en m³, tiempos perdidos, acta, stock).

QUEDA FUERA (SSO): Fichas IAP, Nivel de Madurez, Peligros/Riesgos, Tarea Crítica, Mapa de Riesgo.

Uso:  python3 generar_informe_faena.py [pg_historico.json]
      (sin argumento baja PG del mes por API vía descargar_noc_api — igual que el tablero)
Salida: Informe_Faena.html
"""
import sys, calendar
from datetime import date as _date, timedelta as _delta
import html as _html
from pathlib import Path
import pandas as pd, numpy as np

# Reutiliza TODO lo ya probado del generador del tablero (mismo módulo, mismos datos).
from generar_tablero_faena import (
    base_diaria, tabla_p75, teorico, metas_excel, metas_procesos, cargar_pg,
    CSS, TEC_NORM, TEAM_MAP, NOMBRE, ESP, ESPN, TECN, LB, TR, TRAMO_MID,
    USO, HDISP, METAS_DEFAULT, LOGO,
)

from normalizar_produccion import faena_cerrada  # noqa: E402
from meta_dia import (  # noqa: E402
    meta_dia as calc_meta_dia, techo_dia, unir_historia, cargar_historia, ritmo_cierre,
    cargar_capacidad)

BASE = Path(__file__).parent
FAENA_ORDER = ['M1.1','M1.2','M1.3','M1.4','M5','M7','M9','M11','M17']

# Código de salida cuando el CMMS RECHAZA la credencial (401/403). run_pipeline.sh lo
# distingue de cualquier otra falla del informe.
#
# Por qué existe: el 30-07-2026 un blindaje de seguridad le quitó a `anon` el EXECUTE de las
# tres RPC del informe. Las llamadas son best-effort a propósito (si el CMMS no responde el
# informe igual sirve con lo del NOC), así que el pipeline siguió marcando ✅ durante dos días
# mientras publicaba un informe sin volteo, sin madereo, sin tiempos perdidos y sin horas de
# pre-uso — la mitad del documento. Un 401 no es "un dato que falta": es configuración rota, y
# tiene que hacer ruido.
EXIT_CMMS_AUTH = 3

# Zonas para agrupar los PDF que van por Telegram. MISMO criterio que GENERAR_IMAGEN.py
# (grupos 'aereo' / 'terrestre') — si cambia allá, cambiar acá.
ZONAS = {
    'Aereo':     ['M5', 'M7', 'M9', 'M11'],
    'Terrestre': ['M1.1', 'M1.2', 'M1.3', 'M1.4', 'M17'],
}

# ── CSS extra del informe (encima del CSS del tablero) ──────────────────────
# Umbral del semáforo DIARIO del Real contra su Meta día: el mismo 95% binario que Arauco
# entregó por escrito para el tablero (sobre 95% verde, bajo eso rojo, sin ámbar). Va a nivel
# de módulo porque lo usa la tabla diaria, que se arma antes del bloque de cumplimiento.
CUMPL_OK_DIA = 95
CUMPL_OK = 95      # umbral binario de Arauco, compartido por todo el informe

CSS_INFORME = """
button.noprint{position:fixed;top:12px;right:14px;z-index:99;background:#417505;color:#fff;
  border:0;border-radius:8px;padding:9px 16px;font-size:13px;font-weight:600;cursor:pointer;
  box-shadow:0 2px 8px rgba(0,0,0,.2);font-family:'IBM Plex Sans',sans-serif}
button.noprint:hover{background:#345d04}
.sheet{max-width:194mm}
/* VMA: bloque angosto pegado al día. El corregido por el jefe va en ámbar para
   que se note a la pasada en qué días el factor NO es el medido por el NOC. */
.grpv{background:#eef3ea}
td.vma{font-variant-numeric:tabular-nums;color:#31708f}
td.vmac{font-variant-numeric:tabular-nums;color:#8a5a00;font-weight:600}
.ig{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:4px}
.ig div{flex:1;min-width:96px;background:#f6f8fa;border:1px solid #e0e5ea;border-radius:5px;padding:4px 8px}
.ig span{font-size:8.5px;color:#778;text-transform:uppercase;display:block}
.ig b{font-size:12px;color:#1b3a05}
.ig .fill{color:#a06000;font-style:italic;font-weight:400}
td.bl{background:#fffdf5}                 /* celda en blanco para llenar */
td.pr,.pr{color:#a06000;font-style:italic}/* "por reportar" (lo informa el jefe) */
td.nf{background:#eaf3e0;font-weight:700;color:#2d5202} /* pre-llenado del NOC */
/* Real del día contra su Meta día. El verde NO puede ser decorativo: si pinta igual el
   día que cumplió y el que no, deja de significar algo y se aprende a ignorar. Regla de
   Arauco, la misma del resto del informe: 95% binario, sin ámbar. */
td.ok{background:#bfdc9c;font-weight:700;color:#1e3a01;box-shadow:inset 3px 0 0 #2d5202} /* alcanzó su meta día. VERDE FUERTE Y CON BARRA: era idéntico a .nf byte por byte,    así que el semáforo diario no existía en el papel — el % vivía solo en el tooltip,    que impreso no es nada. .nf (verde claro) significa 'hay dato', no 'va bien'. */
/* Conteos declarados (árboles, ciclos, carga, shoveleo): son DATO, no desempeño. Van
   neutros a propósito — si el verde también los pinta a ellos deja de querer decir
   "cumplió la meta" y vuelve a ser decoración. */
td.dato{font-weight:600;color:#333}
td.tope{font-style:italic;color:#8a5a00} /* meta día con tope: el mes pedía más */
td.bajo{background:#fbeaea;font-weight:700;color:#943126}
td.gu{background:#f4f7fb;color:#1A5276;font-weight:600} /* guía / teórico */
/* Ficha por proceso (Producción General). Reemplaza la tira de 7 celdas que hablaba solo
   del procesado: es el bloque que Arauco lleva arriba de cada una de sus 4 hojas. */
table.pgen{width:100%;border-collapse:collapse;font-size:10.5px;margin-bottom:2px}
table.pgen th{background:#1A5276;color:#fff;font-weight:600;padding:3px 5px;font-size:9px;
  text-align:right;line-height:1.15}
table.pgen th.l{text-align:left}
table.pgen td{border:1px solid #d8dee6;padding:3px 5px;text-align:right}
table.pgen td.l{text-align:left;font-weight:600;color:#1b3a05;background:#f6f8fa}
table.colch{width:100%;border-collapse:collapse;font-size:10px;margin:3px 0}
table.colch th{background:#3d6b8a;color:#fff;font-weight:600;padding:2px 5px;font-size:8.5px;
  text-align:right;line-height:1.1}
table.colch th.l{text-align:left}
table.colch td{border:1px solid #d8dee6;padding:2px 5px;text-align:right;background:#fff}
table.colch td.l{text-align:left;font-weight:600;background:#f6f8fa}
td.tp,.tp{background:#fdecea;color:#a01b0b;font-weight:600} /* tiempo perdido (preuso) */
td.sp{background:#eaf3e0;color:#2d5202;font-weight:700}    /* turno limpio CONFIRMADO */
td.nd{color:#b7bec6;font-size:6.5px;letter-spacing:-.2px}  /* sin pre-uso: nadie declaró */
td.jA{background:#e3ecf5;box-shadow:inset 3px 0 0 #4a7ba7}  /* turno del jefe A */
td.jB{background:#f7efe2;box-shadow:inset 3px 0 0 #b9863e}  /* turno del jefe B */
.leyj{font-size:8.5px;color:#4a5a6a;margin:3px 0 0}
.leyj i{display:inline-block;width:9px;height:9px;border-radius:2px;margin:0 3px -1px 9px}
.tpaclab{font-size:9.5px;color:#778;text-transform:uppercase;letter-spacing:.3px;margin:2px 0}
.ig .jefe{flex:2;min-width:180px}
.cand{display:inline-block;font-size:11px;font-weight:600;color:#1b3a05;margin-right:9px;
  white-space:nowrap}
.cob{font-size:9.5px;color:#4a5a6a;background:#f6f8fa;border-left:3px solid #7f9c5a;
  border-radius:4px;padding:4px 8px;margin-top:3px;line-height:1.45}
.cob b{color:#2d5202}
table.tpac{width:auto;min-width:60%;margin-bottom:6px}
.diaria{font-size:7.6px}
.diaria td,.diaria th{padding:1px 2px}
.diaria th{font-size:7.4px}
.grp1{background:#eef3f8}.grp2{background:#f3f0ea}
table.prod{margin-bottom:6px}
th.proc{background:#1b4f72;color:#fff;letter-spacing:.06em;font-size:10px}
tr.hoy td{background:#fff3cf!important;box-shadow:inset 0 0 0 1px #e0a800}
tr.tot td{background:#eef1f4;border-top:2px solid #1b3a05;font-weight:700}
tr.hoy td.l{font-weight:700;color:#7a5c00}
.two{display:flex;gap:10px;align-items:flex-start}
.two>div{flex:1}
.guia{background:#f4f7fb;border:1px solid #d3ddea;border-left:4px solid #1A5276;border-radius:8px;
  padding:7px 11px;font-size:11px;color:#33475b;line-height:1.5;margin-top:4px}
.guia b{color:#1A5276}
.recu{background:#fff7e6;border:1px solid #e08e0b;border-radius:5px;padding:5px 9px;color:#8a5a00;
  font-size:11px;margin-top:4px}
.q{font-size:10.5px;color:#3a4a5a;margin:5px 0 2px}
.q b{color:#233}
.barra{position:sticky;top:0;z-index:99;display:flex;gap:12px;align-items:center;flex-wrap:wrap;
  background:#1b3a05;color:#fff;padding:9px 16px;font-family:'IBM Plex Sans',sans-serif;
  box-shadow:0 2px 8px rgba(0,0,0,.2);margin-bottom:10px}
.barra label{font-size:13px;font-weight:600;display:flex;align-items:center;gap:6px}
.barra select{font-size:13px;padding:5px 8px;border-radius:6px;border:0;font-family:inherit;min-width:190px}
.barra button{background:#417505;color:#fff;border:0;border-radius:8px;padding:8px 15px;
  font-size:13px;font-weight:600;cursor:pointer;font-family:inherit}
.barra button:hover{background:#5a9e0a}
.barra .hint{font-size:11px;opacity:.85;font-weight:400}
.oculto{display:none!important}
.analisis{page-break-before:always}
/* El registro del mes va en su propia hoja: antes el corte caía a mitad de la tabla
   diaria, partiendo el mes en dos por donde tocara. Ahora el quiebre es a propósito. */
.registro{page-break-before:always}
@media print{button.noprint{display:none!important}.barra{display:none!important}
  .diaria{font-size:7px}.sheet{padding:8px 10px}}
"""

MESES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto',
         'Septiembre','Octubre','Noviembre','Diciembre']


# ── Referencia OFICIAL de Arauco: ritmo y carga esperados por tecnología × especie ──────────
# Fuente: "Productividad Faena, KPI.xlsx" (hoja Madereo, bloque "Datos Referenciales").
#
# Decisión de gerencia 2026-07-30: ESTA es la columna "Plan". Antes el plan salía del p75 de
# nuestro propio historial, o sea la faena se comparaba consigo misma y una faena mediocre
# aparecía "sobre el plan" por el solo hecho de repetir su promedio. Ese p75 sigue a la vista
# como "Habitual" hasta el 2026-09-09, cuando se retiró de la hoja 1 por vacía y por
# confundirse con el Plan. La referencia de flota vive ahora solo en la Guía VMA (hoja 2).
#
# OJO: ritmo × carga da el mismo rendimiento en las dos especies del skidder (8×5,2 = 13×3,2 =
# 41,6 m³/hr): Arauco reparte distinto entre viajes y carga según el árbol, pero espera la misma
# productividad. Forwarder y Clambunk no están en la flota; van por completitud de la tabla.
REF_ARAUCO = {
    ('TORRE',               'EUGL'): (19.0,  1.2),
    ('TORRE',               'PIRA'): (12.0,  2.0),
    ('TORRE',               'EUNI'): (15.0,  1.8),
    ('SKIDDER 6X6 GRAPPLE', 'EUGL'): (13.0,  3.2),
    ('SKIDDER 6X6 GRAPPLE', 'PIRA'): ( 8.0,  5.2),
    ('SKIDDER 6X6 GRAPPLE', 'EUNI'): ( 8.0,  5.0),
    ('FORWARDER',           'EUGL'): ( 2.0, 16.0),
    ('FORWARDER',           'PIRA'): ( 1.6, 15.0),
    ('FORWARDER',           'EUNI'): ( 2.5, 15.0),
    ('CLAMBUNK',            'PIRA'): ( 2.3, 14.0),
}


def ref_arauco(tec, esp):
    """(ritmo, carga, rendimiento) de la referencia de Arauco. None si esa combinación no está
    en la tabla — el informe muestra "—" y nunca un número inventado."""
    v = REF_ARAUCO.get((str(tec).upper(), str(esp).upper()))
    if not v:
        return None
    ritmo, carga = v
    return ritmo, carga, ritmo * carga


# Feriados IRRENUNCIABLES (los únicos días que la faena no puede trabajar por ley).
# Fuente única en feriados.py (la usan también compute_kpis, el dashboard y la grilla).
from feriados import es_feriado


def dias_operables(anio, mes):
    """**Se trabaja TODOS los días, domingos incluidos** (gerencia 2026-07-25); solo se
    descuentan los feriados irrenunciables.

    MISMO criterio que DT/DD/DR de compute_kpis.py — si cambia uno, cambiar el otro. Antes el
    informe excluía los domingos y los KPIs no: en julio 2026 eso repartía la meta de M7 en 27
    días (299 m³/día) contra 31 (260 m³/día) de la pestaña KPIs, un 15% de diferencia entre dos
    números del mismo tablero."""
    n = calendar.monthrange(anio, mes)[1]
    ops = [d for d in range(1, n+1) if not es_feriado(anio, mes, d)]
    return n, ops


def fmt(x, dec=0):
    try:
        return f"{x:,.{dec}f}"
    except Exception:
        return "—"


def prod_general(jul, meta_mes, anio, mes, ult_dia, kpi=None, dr_kpi=None, historia=None, equipos=None):
    """Producción General. Si hay registro del kpis.json (kpi) usa su AVANCE y PROYECCIÓN para
    CALZAR con la pestaña KPIs; si no, recalcula. Devuelve dict con todos los campos."""
    n_mes, ops = dias_operables(anio, mes)
    n_op = max(len(ops), 1)
    op_hasta = max(len([d for d in ops if d <= ult_dia]), 1)  # días operables transcurridos
    real_dia = float(jul[jul.dia == jul.dia.max()].m3.sum())
    plan_diario = meta_mes / n_op
    avance_plan = plan_diario * op_hasta                       # dónde deberías ir (plan lineal)
    if kpi:                                                    # ← congruente con KPIs
        acum = float(kpi.get('vol_m3', jul.m3.sum()))
        proy = float(kpi.get('proy_cierre_m3', 0))
        dias_rest = max(int(dr_kpi) if dr_kpi else (n_op - op_hasta), 1)
    else:
        acum = float(jul.m3.sum())
        diast = max(int(jul.dia.nunique()), 1)
        dias_rest = max(n_op - op_hasta, 1)
        proy = acum + (acum / diast) * dias_rest               # = ritmo real × días restantes
    cumpl = acum / avance_plan * 100 if avance_plan else 0
    recuperar = max(0.0, (avance_plan - acum)) / dias_rest
    # Meta día DINÁMICA: lo que la meta exige por día de HOY a fin de mes, según lo YA procesado.
    # Cambia cada día con el real acumulado (si vas atrasado sube, si vas adelantado baja).
    # PISO EN EL PLAN (César, 2026-10-08): si vas adelantado la meta móvil BAJA y pedía trozar
    # menos que el plan — invita a aflojar. La meta del día es la MAYOR entre lo que falta ÷ los
    # días que quedan y el plan lineal. Misma regla en el dashboard y en el PNG de Telegram.
    # TECHO (César, 2026-12-31): nunca más que lo que rinden sus máquinas en un día bueno. Ver meta_dia.py.
    if historia is None:
        historia = unir_historia({}, f"{anio}-{mes:02d}",
                                 {int(k[8:10]): float(v) for k, v in jul.groupby('dia').m3.sum().items()})
    _m = ritmo_cierre(meta_mes, acum, dias_rest, n_op, historia, anio, mes, ult_dia, (equipos or {}).get('dias'))
    meta_dia_req = _m.m3 if _m else plan_diario
    # Mes sin días por delante: no hay a quién pedirle una meta del día (dias_rest tiene piso 1).
    mes_cerrado = (int(dr_kpi) <= 0) if (kpi and dr_kpi is not None) else (n_op - op_hasta <= 0)
    return dict(meta_mes=meta_mes, avance_plan=avance_plan, avance_real=acum, cumpl=cumpl,
                proy=proy, plan_diario=plan_diario, real_diario=real_dia,
                recuperar=recuperar, meta_dia_req=meta_dia_req, dias_rest=dias_rest,
                topada=bool(_m and _m.topada), mes_cerrado=mes_cerrado, 
                equipos=((equipos or {}).get('equipos') or {}).get(
                    (_date(anio, mes, ult_dia) + _delta(days=1)).isoformat()) or [],
                n_op=n_op, op_hasta=op_hasta, cumple_plan=(cumpl >= 100))


def nota_meta_dia(pg):
    """Línea "Meta del día" de Producción General. Con el techo actuando dice las tres cosas que
    el número solo ya no muestra: que la meta del mes no se alcanza, dónde cierra y cuánto falta."""
    falta = max(0.0, pg['meta_mes'] - pg['proy'])
    if pg['mes_cerrado']:
        fin = (f"faltaron <b>{fmt(pg['meta_mes'] - pg['avance_real'])} m³</b> para la meta"
               if pg['avance_real'] < pg['meta_mes'] else "se cumplió la meta")
        return (f"<div class=q><b>Mes cerrado</b> (procesado): {fmt(pg['avance_real'])} de "
                f"{fmt(pg['meta_mes'])} m³, {fin}. <b>Real diario</b>: {fmt(pg['real_diario'])} m³.</div>")
    n = int(pg['dias_rest'])
    quedan = "queda <b>1</b> día operable" if n == 1 else f"quedan <b>{n}</b> días operables"
    base = f"{fmt(pg['meta_dia_req'])} m³ · <b>Real diario</b>: {fmt(pg['real_diario'])} m³ · {quedan}."
    if not pg['topada']:
        return f"<div class=q><b>Meta día para llegar</b> (procesado): {base}</div>"
    # De dónde sale el número: cada máquina con lo que rinde. Sin datos de alguna, no se detalla.
    eqs = pg.get('equipos') or []
    rinden = (" Un día bueno de " + " y ".join(
        f"{e['eq']}: {e['m3h']:.1f} m³/h × {e['horas']:.1f} h = {fmt(e['m3'])} m³" for e in eqs)
        + ("; la meta no baja del plan." if sum(e.get('m3') or 0 for e in eqs) < pg['meta_dia_req'] - 0.5 else ".")
        if eqs and all(e.get('m3') for e in eqs) else "")
    como = "en un día bueno de sus máquinas" if rinden else "en los mejores días del último mes"
    return (f"<div class=q><b>Meta del día</b> (procesado): {base}{rinden}</div>"
            f"<div class=recu><b>La meta del mes no se alcanza</b> ni rindiendo todos los días como "
            f"{como}. Cierre proyectado: <b>{fmt(pg['proy'])}</b> de {fmt(pg['meta_mes'])} m³; "
            f"faltarían <b>{fmt(falta)} m³</b>.</div>")


def plan_productividad(fa, jul, cell):
    """Plan (guía VMA/especie) + Real (NOC) por proceso de madereo de la faena."""
    jd = jul.dropna(subset=['VMA','rend']); jd = jd[jd.hrs >= 3].copy()
    if len(jd):
        jd['tramo'] = pd.cut(jd.VMA, TR, labels=LB)
        p75s = [cell[k]['p75'] for k in ((r.tec, r.especie, r.tramo) for _, r in jd.iterrows()) if k in cell]
        cargas = [cell[k]['carga'] for k in ((r.tec, r.especie, r.tramo) for _, r in jd.iterrows()) if k in cell]
        ritmos = [cell[k]['ritmo'] for k in ((r.tec, r.especie, r.tramo) for _, r in jd.iterrows()) if k in cell]
    else:
        p75s = cargas = ritmos = []
    plan_rend = round(np.median(p75s), 1) if p75s else round(jul.rend.median(), 1)
    plan_carga = round(np.median(cargas), 2) if cargas else round(jul.carga.median(), 2)
    plan_ritmo = round(np.median(ritmos), 2) if ritmos else round(jul.ritmo.median(), 2)
    # REAL = ACUMULADO del mes (gerencia 2026-07-25), no la mediana de los días: mediana de
    # ratios ≠ ratio de totales, y daba números que contradecían a la hoja de análisis y a la
    # pestaña KPIs (M7: carga 4,62 por mediana contra 1,06 por acumulado). Con el acumulado las
    # tres vistas hablan del mismo número.
    _m3 = float(jul.m3.sum()); _hrs = float(jul.hrs.sum())
    real_rend = (_m3 / _hrs) if _hrs > 0 else float('nan')

    # CARGA y RITMO se calculan descartando los días con ciclos FUERA DE RANGO FÍSICO. Los
    # ciclos los declara la faena al NOC y se detectaron dos problemas reales (2026-07-25):
    # un dedazo en M7 el día 19 (381 ciclos/hr) que solo arrastraba el mes entero de 4 a 18, y
    # una diferencia sistemática de criterio entre los dos turnos de M1.4 (uno declara 7-8
    # ciclos/hr y el otro 20-43, todos los días de su semana). Sin filtro, la "palanca
    # limitante" del análisis apuntaba al problema equivocado.
    #
    # El techo es por TECNOLOGÍA y no relativo a la mediana de la faena: cuando la mayoría de
    # los días viene mal (M1.4), la mediana también está mal y el filtro descartaría los días
    # buenos. La torre tiene ciclos legítimamente más cortos que un skidder (M11 anda en 12-19
    # ciclos/hr y es correcto), por eso su techo es mayor.
    #
    # NO afecta al volumen ni al rendimiento: la producción del mes se calcula con TODOS los
    # días. Solo se limpia el divisor de estos dos indicadores.
    _tope = 30.0 if str(jul.tec.mode().iat[0] if len(jul.tec.mode()) else '').upper() == 'TORRE' else 15.0
    _d = jul[(jul.hrs > 0) & (jul.ciclos > 0)].copy()
    _d['_r'] = _d.ciclos / _d.hrs
    _ok = _d[(_d._r >= 0.5) & (_d._r <= _tope)]
    dias_fuera = int(len(_d) - len(_ok))
    _cic = float(_ok.ciclos.sum()); _hrs_ok = float(_ok.hrs.sum()); _m3_ok = float(_ok.m3.sum())
    real_carga = (_m3_ok / _cic) if _cic > 0 else float('nan')
    real_ritmo = (_cic / _hrs_ok) if _hrs_ok > 0 else float('nan')
    return dict(plan_rend=plan_rend, plan_carga=plan_carga, plan_ritmo=plan_ritmo,
                real_rend=real_rend, real_carga=real_carga, real_ritmo=real_ritmo,
                dias_fuera=dias_fuera, dias_ok=int(len(_ok)),
                # Ciclos del NOC de los días que SOBREVIVIERON el filtro de ritmo: son los
                # mismos con que se calcularon Carga y Ritmo, así que comparar el conteo del
                # jefe contra este número es comparar contra lo que el informe realmente usó
                # (no contra el total sucio, que incluye los días descartados por absurdos).
                ciclos_noc=_cic)


def horas_preuso(fa, cmms, real_por_dia, mes_key):
    """Uso Real y Rend Real por proceso, medidos con el HORÓMETRO DEL PRE-USO (RPC
    informe_horas_faena: Δ horómetro entre dos pre-usos de días consecutivos = un turno).

    · Uso real [%] = horas trabajadas ÷ (jornada 10,5 h × equipos-día medidos). Es un promedio
      por equipo-día, así que vale aunque solo una parte del proceso haya hecho pre-uso.
    · Rend real [m³/hr] = m³ del NOC ÷ horas, SOLO de los días con dato, y SOLO si ese día se
      midió el proceso COMPLETO (equipos = dotación): el m³ del NOC es de toda la faena, y
      dividirlo por las horas de un equipo de tres inflaría el rendimiento.
      Aplica al procesado/clasificado, que es lo que el NOC mide en m³.

    Devuelve {proceso: {horas, eq_dia, dias, turnos, uso, rend, rend_dias}}; vacío si no hay
    pre-uso con tramo de un día (el informe muestra "rep." y nunca un número reconstruido).
    """
    h = (cmms or {}).get('horas', {}).get(FAENA_ID.get(fa), {})
    out = {}
    # La RPC trae el mes actual Y el anterior: sin filtrar, en agosto se sumarían las horas de
    # julio y el día 15 de los dos meses caería en la misma celda.
    for (fecha, proc), v in h.items():
        if str(fecha)[:7] != mes_key:
            continue
        dia = int(str(fecha)[8:10])
        a = out.setdefault(proc, {'horas': 0.0, 'eq_dia': 0, 'turnos': 0,
                                  'dias': set(), 'dias_full': set(), 'horas_full': 0.0,
                                  'hfull_dia': {}})
        a['horas'] += v['horas']
        a['eq_dia'] += v['equipos']
        a['turnos'] += v['equipos']
        a['dias'].add(dia)
        if v['equipos'] >= v['dotacion']:          # proceso medido completo ese día
            a['dias_full'].add(dia)
            a['horas_full'] += v['horas']
            # Horas de ESE día, para poder cruzarlas con los días que el jefe declaró. Sin el
            # detalle por día, el rendimiento de volteo dividiría m³ de 5 días por horas de 7.
            a['hfull_dia'][dia] = a['hfull_dia'].get(dia, 0.0) + v['horas']
    for proc, a in out.items():
        a['uso'] = (a['horas'] / (HDISP * a['eq_dia']) * 100) if a['eq_dia'] else None
        # El m³ del NOC es TROZADO. Tiene sentido dividirlo por las horas del PROCESADO (el PM
        # que lo produjo) y por las del CLASIFICADO: si la GM no está en pana clasifica TODA la
        # madera que trozó el PM, así que su m³ del día es el mismo del NOC. Contra las horas
        # del volteo o del madereo daría un número sin significado (dio 106 m³/h en M7).
        if proc in ('PROCESADO', 'CLASIFICADO'):
            m3 = sum(real_por_dia.get(d, 0.0) for d in a['dias_full'])
            a['rend'] = (m3 / a['horas_full']) if (a['horas_full'] and m3) else None
        else:
            a['rend'] = None
        a['rend_dias'] = len(a['dias_full'])
    return out


def hoja_kpis(fa, kpi, dr, pp=None, bench=None, tm=None):
    """HOJA 2 — análisis. Lo que ya calcula compute_kpis por faena y el informe no mostraba:

      · cómo viene CADA TURNO (atribución 7×7 por jefe: m³/día y m³/hr) — la hoja 1 dice quién
        está hoy, esta dice cómo le va a cada uno;
      · la PALANCA que más limita (Uso, Ritmo o Carga) contra el mejor de su MISMA tecnología,
        con la brecha y los m³ que se ganarían cerrándola de aquí a fin de mes;
      · los tiempos perdidos según el NOC (mantención / operacional / proceso), que es la vista
        del cliente y contrasta con la del pre-uso de la hoja 1.

    Sin registro en kpis.json devuelve "" y el informe queda con una sola hoja."""
    if not kpi:
        return ""
    # Carga y Ritmo salen de la HOJA 1 (ya sin los días de ciclos mal declarados), NO de
    # kpis.json: si no, el mismo concepto saldría con dos cifras en el mismo documento — que es
    # justo lo que veníamos corrigiendo. El benchmark se recalcula con ese mismo criterio.
    # OJO: sin benchmark (M11 es la única torre, no tiene par de su tecnología) la hoja se
    # muestra IGUAL — solo se omite el bloque de palanca. Antes se devolvía "" y M11 perdía su
    # página entera de análisis, incluidos turnos y tiempos perdidos, que sí tiene.
    bt = dict(bench or {})
    mio = {'Uso': kpi.get('uso_pct'),
           'Ritmo': (pp or {}).get('real_ritmo'),
           'Carga': (pp or {}).get('real_carga')}
    gaps = {}
    for k in ('Uso', 'Ritmo', 'Carga'):
        ref, v = bt.get(k), mio.get(k)
        gaps[k] = round(max((ref - v) / ref * 100, 0), 1) if (ref and v and ref > 0) else 0.0
    pal = max(gaps, key=gaps.get) if gaps else None

    # ── Turnos (jefe A vs jefe B) ──
    turnos = kpi.get('turnos') or []
    if turnos:
        ft = ""
        mejor = max((t.get('m3_dia', 0) for t in turnos), default=0)
        for t in turnos:
            top = " style='background:#eaf3e0'" if t.get('m3_dia') == mejor and len(turnos) > 1 else ""
            ft += (f"<tr{top}><td class=l>{t.get('jefe','—')}</td><td>{t.get('dias','—')}</td>"
                   f"<td class=nf>{fmt(t.get('m3',0))}</td><td class=nf>{t.get('m3_dia','—')}</td>"
                   f"<td class=nf>{t.get('m3_hr','—')}</td></tr>")
        t_turnos = ("<table><tr><th class=l>Jefe de turno</th><th>Días</th><th>m³</th>"
                    "<th>m³/día</th><th>m³/hr</th></tr>" + ft + "</table>"
                    "<div class=cob>Atribución 7×7: cada jornada se asigna al jefe que estaba de "
                    "turno, con la misma rotación que usa la hoja 1. Verde = mejor m³/día del mes.</div>")
    else:
        t_turnos = "<div class=cob>Sin turnos atribuidos este mes.</div>"

    # ── Palanca limitante vs el mejor de su tecnología ──
    if pal and bt and any(bt.values()):
        filas = ""
        for nom, val, ref, dec in (
                ('Uso [%]', mio['Uso'], bt.get('Uso'), 0),
                ('Ritmo [ciclo/hr]', mio['Ritmo'], bt.get('Ritmo'), 2),
                ('Carga [m³/ciclo]', mio['Carga'], bt.get('Carga'), 2)):
            clave = nom.split(' ')[0]
            brecha = gaps.get(clave, 0)
            es_pal = clave == pal
            marca = " style='background:#fdecea;font-weight:700'" if es_pal else ""
            filas += (f"<tr{marca}><td class=l>{nom}{' ←' if es_pal else ''}</td>"
                      f"<td class=nf>{fmt(val, dec)}</td><td class=gu>{fmt(ref, dec)}</td>"
                      f"<td>{brecha:.1f}%</td></tr>")
        t_pal = ("<table><tr><th class=l>Palanca</th><th>Esta faena</th>"
                 "<th>Mejor de su tipo</th><th>Brecha</th></tr>" + filas + "</table>"
                 f"<div class=cob>La que más limita es <b>{pal}</b>: está "
                 f"<b>{gaps.get(pal, 0):.1f}%</b> bajo la mejor faena de su misma tecnología. "
                 f"Carga y Ritmo salen del mismo cálculo de la hoja 1 (sin los días con ciclos "
                 f"mal declarados), así que ambas hojas muestran la misma cifra.</div>")
    else:
        t_pal = ("<div class=cob>Esta faena es la única de su tecnología en la flota, así que no "
                 "hay contra quién comparar las palancas. Su referencia es su propio historial.</div>")

    # ── Tiempos perdidos del NOC (la vista del cliente) ──
    tmm, tmo, tmp = (kpi.get('tm_mant_min', 0), kpi.get('tm_oper_min', 0), kpi.get('tm_proc_min', 0))
    tot = tmm + tmo + tmp
    if tot:
        f_noc = ""
        for nom, mins in (('Mantención', tmm), ('Operacional', tmo), ('Proceso', tmp)):
            f_noc += (f"<tr><td class=l>{nom}</td><td class=tp>{mins/60:.1f}</td>"
                      f"<td>{mins/tot*100:.0f}%</td></tr>")
        t_noc = ("<table><tr><th class=l>Clasificación</th><th>Horas</th><th>%</th></tr>" + f_noc +
                 f"<tr><td class=l><b>Total</b></td><td class=tp><b>{tot/60:.1f}</b></td><td></td></tr>"
                 "</table><div class=cob>Tiempos perdidos <b>según el NOC</b> (lo que ve Arauco). "
                 "Contrastar con los del pre-uso de la hoja 1: si difieren mucho, algo no se está "
                 "declarando en alguno de los dos lados.</div>")
    else:
        t_noc = "<div class=cob>El NOC no registra tiempos perdidos de esta faena en el mes.</div>"

    # ── Evolución día a día (lo que salió de la hoja 1, acá en clave de análisis) ──
    dd = (kpi.get('dias_detalle') or [])
    if dd:
        rends = [x.get('rend', 0) for x in dd if x.get('rend')]
        mejor = max(rends) if rends else 0
        def _filas(items):
            out = ""
            for x in items:
                r = x.get('rend', 0)
                marca = " style='background:#eaf3e0;font-weight:700'" if r and r == mejor else ""
                out += (f"<tr{marca}><td class=l>{x.get('d',''):02d}</td><td class=nf>{fmt(x.get('vol',0))}</td>"
                        f"<td>{x.get('hrs','')}</td><td class=nf>{r}</td></tr>")
            return ("<table class=diaria><tr><th class=l>Día</th><th>m³</th><th>Hrs</th>"
                    "<th>Rend</th></tr>" + out + "</table>")
        # En DOS COLUMNAS: 24 filas seguidas desbordaban la hoja a una tercera página.
        mitad = (len(dd) + 1) // 2
        t_dd = (f"<div class=two><div>{_filas(dd[:mitad])}</div>"
                f"<div>{_filas(dd[mitad:])}</div></div>"
                "<div class=cob>Verde = el mejor rendimiento del mes: la jornada a igualar.</div>")
    else:
        t_dd = ""

    # ── Qué la detiene: top causas del NOC ──
    top = ((tm or {}).get(NOMBRE.get(fa, fa)) or {}).get('top_causas') or {}
    if top:
        tot_min = sum(top.values()) or 1
        f_top = ""
        for causa, mins in sorted(top.items(), key=lambda y: -y[1])[:6]:
            f_top += (f"<tr><td class=l>{causa[:46]}</td><td class=tp>{mins/60:.1f}</td>"
                      f"<td>{mins/tot_min*100:.0f}%</td></tr>")
        t_top = ("<table><tr><th class=l>Causa</th><th>Horas</th><th>% del total</th></tr>"
                 + f_top + "</table>")
    else:
        t_top = ""

    bloque_dd = f"<h2>Día a día del mes</h2>{t_dd}" if t_dd else ""
    bloque_top = f"<h2>Qué la detuvo — causas del NOC</h2>{t_top}" if t_top else ""

    return f"""<div class="sheet faena analisis" data-faena="{fa}">
<header>{'<img src="'+LOGO+'">' if LOGO else ''}<div>
<h1>Análisis de Faena · {NOMBRE.get(fa, fa)}</h1>
<div class=sub>KPIs Uso · Ritmo · Carga — comparación entre turnos y contra el mejor de su tecnología</div>
</div></header>
<h2>Cómo viene cada turno</h2>{t_turnos}
<h2>Palanca que más limita</h2>{t_pal}
<h2>Tiempos perdidos según el NOC</h2>{t_noc}
{bloque_top}
{bloque_dd}
<div class=foot>Hoja de ANÁLISIS: no se llena, se mira. Los datos salen del mismo kpis.json que
la pestaña KPIs del dashboard, así que ambos muestran las mismas cifras.</div>
</div>"""


def texto_tp(t):
    """Qué mostrar de un tiempo perdido. Con causa "Otro" la etiqueta no informa nada (todas las
    filas dirían "Otro"): manda la NOTA del operador, que es donde está el hecho. Con una causa
    real se muestra la causa, y la nota se agrega solo si aporta algo distinto."""
    causa = (t.get('causa') or '').strip()
    det = (t.get('detalle') or '').strip()
    if causa.lower() == 'otro':
        return det or causa
    return f"{causa} — {det}" if det else causa


def cargar_bn():
    """Lee Base2NOC.csv (reporte BN del NOC, que el pipeline ya descarga en el paso 1) y lo deja
    agrupado por FAENA. El PG que usa el resto del informe agrega por equipo/día y NO trae el
    desglose por producto, el acta, el stock ni el estado de la madera: eso solo viene en el BN.

    Sin archivo o ilegible → {} y las secciones quedan en blanco (best-effort: no rompe nada)."""
    import csv
    p = BASE / "Base2NOC.csv"
    if not p.exists():
        print("  ⚠️  Base2NOC.csv no está; acta y stock quedan para llenar a mano")
        return {}

    def num(s):
        try:
            return float(str(s).replace(',', '.'))
        except Exception:
            return 0.0

    out = {}
    try:
        with open(p, encoding='utf-8-sig', newline='') as f:
            for r in csv.DictReader(f, delimiter=';'):
                fa = TEAM_MAP.get(str(r.get('EQUIPO', '')).strip())
                if not fa:
                    continue
                out.setdefault(fa, []).append({
                    'fecha': str(r.get('FECHA', '')).strip(),          # dd-mm-yyyy
                    'producto': (r.get('PRODUCTO') or '').strip().upper(),
                    'destino': (r.get('NOMBRE_DESTINO') or r.get('CODIGO_DESTINO') or '').strip(),
                    'm3': num(r.get('M3SSC')),
                    'stock': num(r.get('STOCK')),
                    'acta': str(r.get('NUMERO_ACTA', '')).strip(),
                    # Condición del RODAL (Fresca / Quemada / Manchada). Llega en el BN desde
                    # siempre y no se usaba: es un dato de ENTRADA —con qué te tocó trabajar—,
                    # distinto del PRODUCTO, que es lo que salió. Explica por qué dos faenas
                    # con el mismo equipo y la misma especie rinden distinto, y relativiza la
                    # comparación contra la referencia de Arauco, que supone madera sana.
                    'estado': (r.get('ESTADO_MADERA') or '').strip(),
                })
    except Exception as e:
        print(f"  ⚠️  Base2NOC.csv no legible ({e}); acta y stock quedan en blanco")
        return {}
    return out


def tabla_acta(regs):
    """Cumplimiento Acta · UNA FILA POR ACTA, no un promedio del mes.

    El acta es la unidad del RODAL: es el trato con Arauco sobre un paño concreto. Una faena
    trabaja entre 2 y 6 actas en el mismo mes —M1.1 en dos predios distintos, M11 en seis
    actas— y esos rodales NO son comparables entre sí. Medido en el BN:

        M1.1 · acta 2078005 (predio 10073) → 98% fresca
              acta 2074817 (predio 11983) → 60% QUEMADA

    Promediarlos daba "81% fresca" para la faena, escondiendo que la mitad del mes se cosechó
    un paño quemado. Lo mismo con el mix de producto: M7 va de 61% pulpable en un acta a 100%
    aserrable en otra. Por eso acá se abre por acta y el total queda al pie como referencia.

    El **Plan del acta** (el mix comprometido con el cliente) sigue sin mostrarse: no es un dato
    de producción, el NOC no lo trae y no se inventa.
    """
    por_acta = {}
    for x in regs:
        if x['m3'] <= 0:
            continue
        a = por_acta.setdefault(x['acta'] or '—',
                                {'m3': 0.0, 'predio': x.get('destino', ''), 'prod': {}, 'est': {}})
        a['m3'] += x['m3']
        p = x['producto']
        if p in ('PODADO', 'ASERRABLE', 'PULPABLE'):
            a['prod'][p] = a['prod'].get(p, 0.0) + x['m3']
        e = (x.get('estado') or '').strip()
        if e:
            e = 'Quemada' if e.lower().startswith('quemada') else e
            a['est'][e] = a['est'].get(e, 0.0) + x['m3']
    if not por_acta:
        return "<div class=cob>El NOC no informa actas para esta faena en el período.</div>"

    def mix(prod, total):
        """Pod/Ase/Pul en tres números. En una columna de ~60 mm no cabe una tabla anidada."""
        if not total:
            return "—"
        return " · ".join(f"{prod.get(p, 0.0)/total*100:.0f}" for p in ('PODADO', 'ASERRABLE', 'PULPABLE'))

    def rodal(est, total):
        if not est or not total:
            return "<td>—</td>"
        nom, m3 = max(est.items(), key=lambda y: y[1])
        col = 'nf' if nom.lower().startswith('fresca') else 'tp'
        return f"<td class={col}>{m3/total*100:.0f}% {nom.lower()[:6]}</td>"

    filas = ""
    suma = 0.0
    tprod = {}
    for acta, a in sorted(por_acta.items(), key=lambda y: -y[1]['m3']):
        suma += a['m3']
        for k, v in a['prod'].items():
            tprod[k] = tprod.get(k, 0.0) + v
        filas += (f"<tr><td class=l>{acta}</td><td class=nf>{fmt(a['m3'])}</td>"
                  f"{rodal(a['est'], a['m3'])}<td>{mix(a['prod'], sum(a['prod'].values()))}</td></tr>")
    filas += (f"<tr class=tot><td class=l><b>TOTAL</b></td><td class=nf>{fmt(suma)}</td>"
              f"<td></td><td>{mix(tprod, sum(tprod.values()))}</td></tr>")
    return ("<table><tr><th class=l>Acta</th><th>m³</th><th>Rodal</th>"
            "<th title='Podado · Aserrable · Pulpable, en % del acta'>Pod·Ase·Pul</th></tr>"
            + filas + "</table>"
            "<div class=cob>Una fila por <b>acta</b>: es la unidad del rodal, y una faena "
            "trabaja varias en el mismo mes con condiciones distintas. El <b>plan</b> del acta "
            "(mix comprometido) no lo trae el NOC.</div>")


def tabla_stock(regs, hasta_iso):
    """Stock en Bosque por producto y destino.

    OJO: `STOCK` del NOC es un NIVEL de inventario, no un flujo — viene repetido en cada registro
    de esa combinación y **sumarlo da 7,5× la producción**. Se toma el ÚLTIMO valor por
    (producto, destino) y la antigüedad se cuenta desde esa fecha."""
    from datetime import date
    ult = {}
    for x in regs:
        if not x['producto'] or x['stock'] <= 0:
            continue
        try:
            d, m, a = x['fecha'].split('-')[:3]
            f = date(int(a), int(m), int(d))
        except Exception:
            continue
        k = (x['producto'], x['destino'])
        if k not in ult or f > ult[k][0]:
            ult[k] = (f, x['stock'])
    if not ult:
        return "<div class=cob>El NOC no informa stock para esta faena en el período.</div>"
    try:
        hoy = date.fromisoformat(hasta_iso[:10])
    except Exception:
        hoy = max(f for f, _ in ult.values())
    filas = ""
    for (prod, dest), (f, st) in sorted(ult.items(), key=lambda y: -y[1][1])[:6]:
        dias = (hoy - f).days
        col = "tp" if dias > 15 else "nf"          # stock viejo = riesgo de deterioro
        filas += (f"<tr><td class=l>{prod.title()}</td><td class=l>{dest[:22]}</td>"
                  f"<td class=nf>{fmt(st)}</td><td class={col}>{dias}</td></tr>")
    return ("<table><tr><th class=l>Producto</th><th class=l>Destino</th><th>Stock [m³]</th>"
            "<th>Antig. [días]</th></tr>" + filas + "</table>"
            "<div class=cob>Último nivel informado al NOC. Rojo sobre 15 días.</div>")


def jefe_de_turno(fa, dia_iso):
    """Jefe que está DE TURNO en esa faena ese día. Desde 2026-12-18 lo decide `jefes_faena`:
    los BLOQUES 7×7 salen de `turnos_config.json` (ref, ciclo, posR) y el NOMBRE de cada bloque
    sale de lo que el jefe registra en el CMMS (avance diario → temperatura → trozado), con el
    archivo como respaldo si la faena pasa más de 3 días sin datos. Es el MISMO resolvedor que
    usa `_turnos_schedule` de compute_kpis, así el informe y la pestaña KPIs nombran al mismo
    jefe. Devuelve None si la faena no está en la rotación (el campo queda en blanco)."""
    return turno_de(fa, dia_iso)[0]


def turno_de(fa, dia_iso):
    """(nombre del jefe, 'A'|'B') para ese día, o (None, None). Igual que `jefe_de_turno`, pero
    devolviendo también CUÁL de los dos bloques es, que es lo que permite pintar el bloque de
    turno en la tabla diaria. `jefes_faena` cachea la lectura del CMMS: una sola por corrida."""
    try:
        import jefes_faena
        return jefes_faena.turno(NOMBRE.get(fa, fa), dia_iso[:10])
    except Exception as e:
        print(f"  ⚠️  jefes de turno no disponibles ({e}); el campo Jefe de Faena queda en blanco")
        return None, None


def campo_jefes(fa, dia_iso):
    """Campo 'Jefe de Faena': UN nombre, el que está de turno ese día (ver `jefe_de_turno`).
    Sin dato → línea en blanco para llenar a mano (el informe nunca deja de servir)."""
    j = jefe_de_turno(fa, dia_iso)
    return f"<b>{j}</b>" if j else "<b class=fill>____________</b>"


def tramos_predio(jul, mes_key):
    """Parte el mes de la faena en TRAMOS por predio. Devuelve [(predio, [días...]), ...].

    POR QUÉ EXISTE. El colchón (volteado, cancha) es un saldo físico que vive en un paño
    concreto. Cuando la faena se muda, la madera volteada del paño viejo **no viaja**: se queda
    en el monte o ya se consumió. Arrastrar el saldo por encima del cambio hacía que el
    "calculado" se despegara del "declarado" justo ahí, y el informe lo reportaba como que los
    conteos de terreno no cuadran — cuando en terreno no pasaba nada. En agosto 2026 ninguna
    faena trabajó un solo paño (M1.4 y M7, siete actas cada una), así que no es un borde raro.

    ⚠️ EL PREDIO ES EL DEL NOC, o sea el de la máquina que firma el folio (madereo), NO el del
    frente de volteo, que va adelante. El aviso llega con uno o dos días de desfase contra la
    mudanza real del feller. Es una aproximación deliberada: el dato del frente solo lo tiene el
    jefe y hoy no se captura (avance_faena no tiene columna de predio).

    DOS REGLAS DE RUIDO, las dos por el mismo motivo — un reinicio falso destruye la cuenta del
    mes entero, así que ante la duda NO se corta:
      · Día sin predio informado por el NOC: se arrastra el anterior, no es un cambio.
      · Día suelto en otro paño (un camión de sobras del predio viejo, o dos actas abiertas a la
        vez) se absorbe en el tramo anterior. Un cambio necesita DOS días seguidos para contar.
        Efecto lateral buscado: una mudanza real el último día del mes no se toma hasta el día
        siguiente. Preferible a reiniciar por un camión.
    """
    filas = [(str(d), str(p).strip()) for d, p in zip(jul.dia, jul.predio)
             if str(d)[:7] == mes_key and str(p).strip()]
    if not filas:
        return []
    filas.sort()
    runs = []
    for d, p in filas:
        if runs and runs[-1][0] == p:
            runs[-1][1].append(d)
        else:
            runs.append([p, [d]])
    # Absorber los días sueltos y volver a fundir los tramos que quedan pegados del mismo predio.
    fus = []
    for p, ds in runs:
        if len(ds) == 1 and fus:
            fus[-1][1].extend(ds)
        elif fus and fus[-1][0] == p:
            fus[-1][1].extend(ds)
        else:
            fus.append([p, list(ds)])
    i = 0
    while i < len(fus) - 1:
        if fus[i][0] == fus[i + 1][0]:
            fus[i][1].extend(fus.pop(i + 1)[1])
        else:
            i += 1
    for _, ds in fus:
        ds.sort()
    return [(p, ds) for p, ds in fus]


def aviso_predio_nuevo(tramos, ritmo):
    """Anuncia el paño nuevo y el colchón que hay que volver a levantar.

    Al abrir predio el buffer parte de cero otra vez: el objetivo de 3 días de volteo adelantado
    no es un saldo que se hereda, es un peak de trabajo que hay que rehacer antes de que el
    procesador se quede sin qué trozar. El informe nunca lo decía."""
    if len(tramos) < 2 or not ritmo:
        return ""
    predio, dias = tramos[-1]
    ant = tramos[-2][0]
    return (f"<div class=cob><b>Predio nuevo</b>: el NOC pasó del predio {ant} al "
            f"<b>{predio}</b> el <b>{dias[0]}</b>. El colchón se cuenta desde ahí — la madera "
            f"volteada del paño anterior no se arrastra, se quedó allá. Para no parar el "
            f"procesador hay que volver a levantar <b>{ritmo*3:,.0f} m³</b> de volteo adelantado "
            f"y <b>{ritmo*2:,.0f} m³</b> en cancha. <i>El predio es el que reporta el NOC "
            f"(madereo); el frente de volteo se mudó uno o dos días antes.</i></div>")


def colchon_derivado(av_dias, real_por_dia, mes_key, ritmo, tramos=None):
    """Colchón CALCULADO por identidad contable, contra el que declaró el jefe.

        cancha(d)   = cancha(d-1) + madereado(d) - trozado NOC(d)
        volteado(d) = volteado(d-1) + volteado(d) - madereado(d)

    POR QUÉ CONVIVEN Y NO SE REEMPLAZA UNO POR OTRO. El declarado se corrige solo cada día:
    una mala cuenta de ayer no contamina la de hoy. El derivado ACUMULA: basta un día sin
    declarar para que el error quede arrastrado el resto del mes. Pero el derivado ve algo que
    el declarado no puede ver — que lo madereado y lo trozado no cuadran —, y esa brecha es
    justamente la información. Por eso el ancla es el declarado y esto es el control.

    EL CAMBIO DE PREDIO ES UN "1 DE MES" PARA EL COLCHÓN (ver tramos_predio). La cuenta se
    re-ancla en el nivel que declaró el jefe el primer día del paño nuevo. Se re-ancla, NO se
    pone en cero: la faena muchas veces deja madera volteada atrás para maderearla después, y
    cero sería tan inventado como arrastrar el saldo viejo.

    El cruce con el TROZADO solo se puede hacer acá: la app de terreno no tiene el dato del
    NOC. Devuelve '' si no hay con qué calcular; nunca un número inventado.
    """
    dias = sorted(k for k in (av_dias or {}) if str(k)[:7] == mes_key)
    # Ancla: el primer día declarado DEL TRAMO en curso, no del mes.
    desde, predio_act, hubo_cambio = None, None, False
    if tramos and len(tramos) > 1:
        predio_act, dtr = tramos[-1]
        desde, hubo_cambio = dtr[0], True
        dias = [k for k in dias if k >= desde]
    if len(dias) < 2:
        return {'reinicio': desde, 'predio': predio_act} if hubo_cambio else None
    # Se parte del PRIMER nivel declarado del tramo y se acumulan los flujos desde ahí.
    prim = av_dias[dias[0]]
    base_c, base_v = prim.get('cancha'), prim.get('volteado')
    if base_c is None and base_v is None:
        return None
    cancha, volteado, usados = base_c, base_v, 0
    for k in dias[1:]:
        v = av_dias[k]
        d = int(str(k)[8:10])
        mad, vol = v.get('mad_dia'), v.get('vol_dia')
        if mad is None and vol is None:
            continue
        usados += 1
        if cancha is not None and mad is not None:
            cancha = cancha + mad - real_por_dia.get(d, 0.0)
        if volteado is not None and vol is not None and mad is not None:
            volteado = volteado + vol - mad
    if not usados:
        return None
    ult = av_dias[dias[-1]]

    return {'volteado': volteado, 'cancha': cancha, 'usados': usados,
            'desde': desde if hubo_cambio else None, 'predio': predio_act}


def cruce_clasificado(av, tp_faena, hp):
    """CRUCE de dos fuentes independientes sobre el mismo hecho: la GM detenida.

      · El OPERADOR declara en su pre-uso las horas que la GM estuvo parada (turno_perdida).
      · El JEFE declara en el CMMS los m³ que quedaron sin clasificar (avance_faena).

    Con el rendimiento del clasificado ya medido, una predice a la otra:
        horas de pana × rend ≈ m³ sin clasificar
    Si una dice pana y la otra no reporta madera pendiente (o al revés), es una
    incongruencia que hay que mirar: alguna de las dos capturas está fallando.

    Devuelve el HTML de la línea, o "" si no hay con qué cruzar (no se inventa nada).
    """
    if not av:
        return ""
    dia_av = int(av['fecha'][8:10])
    horas_pana = sum(t['horas'] for t in tp_faena
                     if t['proceso'] == 'CLASIFICADO' and t['dia'] == dia_av)
    declarado = av.get('sin_clasificar')
    if declarado is None:
        # El jefe todavía no informa el pendiente (campo nuevo). Solo se reclama cuando
        # SÍ hubo pana: si no la hubo, no hay nada que declarar y el aviso sería ruido.
        if horas_pana:
            return (f"<br><b>Cruce del clasificado:</b> el operador declaró "
                    f"<b>{horas_pana:g} h</b> de GM detenida, pero "
                    f"<b style='color:#B9770E'>el jefe no informó los m³ que quedaron sin "
                    f"clasificar</b> ese día.")
        return ""
    rend = (hp.get('CLASIFICADO') or {}).get('rend')

    if horas_pana and rend:
        esperado = horas_pana * rend
        # ±40%: es un estimado al ojo contra un cálculo de horas, no una medición.
        cuadra = declarado > 0 and abs(declarado - esperado) <= 0.4 * max(esperado, declarado)
        col = '#1E8449' if cuadra else '#B9770E'
        veredicto = 'cuadra' if cuadra else 'NO cuadra — revisar'
        return (f"<br><b>Cruce del clasificado:</b> el operador declaró "
                f"<b>{horas_pana:g} h</b> de GM detenida × {rend:.1f} m³/h ≈ "
                f"<b>{esperado:,.0f} m³</b> · el jefe informó <b>{declarado:,.0f} m³</b> "
                f"sin clasificar → <b style='color:{col}'>{veredicto}</b>.")
    if horas_pana and not rend:
        return (f"<br><b>Cruce del clasificado:</b> el operador declaró <b>{horas_pana:g} h</b> "
                f"de GM detenida y el jefe informó <b>{declarado:,.0f} m³</b> sin clasificar. "
                f"Falta el rendimiento del clasificado (pre-uso de la GM en días seguidos) "
                f"para contrastar las cifras.")
    if declarado > 0:
        return (f"<br><b>Cruce del clasificado:</b> el jefe informó <b>{declarado:,.0f} m³</b> "
                f"sin clasificar, pero <b style='color:#B9770E'>nadie declaró tiempo perdido "
                f"de la GM</b> ese día en el pre-uso.")
    # Coinciden: NO se dice nada. Ocupaba 6,6 mm de la hoja para informar que no pasó nada,
    # y un aviso que suena todos los días se deja de leer justo cuando importa. Este bloque
    # existe para gritar la incongruencia; el silencio ya significa "cuadran".
    return ""


def nota_planes(ref, tec, esp, metas_p, n_op, sh, dsp_vol, dsp_mad):
    """UN recuadro para todo lo que explica la columna Plan.

    Antes eran TRES cajas azules seguidas (nota_ref + nota_shoveleo + nota_km) diciendo cada
    una de dónde sale —o por qué falta— un plan. Eran ~6 líneas de prosa para explicar una
    columna de 17 filas, en una hoja que ya se desborda. La información sigue entera; lo que
    se fue es la repetición de "va sin Plan a propósito" tres veces.

    La tecnología y la especie NO se repiten acá: ya están en Información General.
    """
    if ref:
        ritmo, carga, rend = ref
        t = (f"<b>Plan</b> — madereo: referencia de Arauco, <b>{ritmo:g} ciclo/hr × "
             f"{carga:g} m³/ciclo = {rend:.1f} m³/hr</b>.")
    else:
        t = (f"<b>Plan</b> — madereo: Arauco no publica referencia para "
             f"{TECN.get(tec, tec)} × {ESPN.get(esp, esp)}.")
    if n_op:
        t += (f" Volteo, procesado y clasificado: meta del proceso ÷ {n_op} días operables ÷ "
              f"{HDISP:g} h.")
        faltan = [x.title() for x in ('VOLTEO', 'PROCESADO', 'CLASIFICADO')
                  if not (metas_p or {}).get(x)]
        if faltan:
            t += f" <b>Sin meta en CONFIGURACIÓN: {', '.join(faltan)}</b>."
    # Por qué shoveleo y desplazamiento van en "—". Una celda vacía tiene que decir por qué lo
    # está o se lee como que el sistema no supo calcular, que es la queja original del cliente.
    sin = [n for n, v in (("shoveleo", sh), ("desplazamiento", dsp_vol or dsp_mad)) if v]
    if sin:
        t += (f" <b>{' y '.join(sin).capitalize()}</b>: sin Plan, Arauco no publica referencia "
              f"y no se inventa una")
        t += (" (el shoveleo ya está contado en la fila Horas del volteo)." if sh else ".")
    return f"<div class=cob>{t}</div>"


def nota_respaldo(hp, sh, pp):
    """UN recuadro con TODA la cobertura: cuántos turnos, días y descartes hay detrás de los
    números. Antes iba repartida en tres notas (cobertura_preuso + shoveleo + aviso_ciclos).

    Es lo que NO se puede quitar: un promedio de 3 días y uno de 25 se ven idénticos en la
    celda y no valen lo mismo. El descarte de Carga y Ritmo va acá a propósito — un día fuera
    de rango es un día MAL DECLARADO al NOC, y verlo es lo que empuja a corregirlo.
    """
    partes = []
    if hp:
        tot = sum(a['turnos'] for a in hp.values())
        dias = sorted({d for a in hp.values() for d in a['dias']})
        det = " · ".join(f"{p.title()[:5]}. {a['turnos']}" for p, a in sorted(hp.items()))
        ult = f", último día {max(dias):02d}" if dias else ""
        partes.append(f"pre-uso <b>{tot} turno(s) en {len(dias)} día(s)</b> ({det}){ult}")
    else:
        partes.append("<b>sin pre-usos de días consecutivos</b> este mes: Uso y Rend real se "
                      "llenan solos cuando el operador hace el pre-uso diario")
    if sh:
        pct = f", {sh['pct']:.0f}% del turno" if sh['pct'] is not None else ""
        partes.append(f"shoveleo {fmt(sh['horas'], 1)} h en {sh['dias']} día(s){pct} "
                      f"(horas <b>trabajadas</b>, no perdidas)")
    n = (pp or {}).get('dias_fuera', 0)
    if n:
        partes.append(f"Carga y Ritmo con {pp.get('dias_ok', 0)} día(s): <b>{n} descartado(s)</b> "
                      f"por ciclos fuera de rango físico (mal declarados al NOC; el volumen y el "
                      f"rendimiento del mes usan todos los días)")
    return f"<div class=cob><b>Respaldo</b>: {' · '.join(partes)}.</div>"


def nota_meta_procesos(metas_p, dias_con_flujo=0):
    """Nota bajo la tabla diaria: qué metas por proceso están cargadas y con cuántos días de
    producción declarada se está llenando volteo/madereo.

    Volteo y madereo dependen de dos cosas: la meta (Excel) y el FLUJO del día, que el jefe
    declara en /t/avance desde el 2026-07-31. Antes solo se guardaba el NIVEL del colchón, y un
    nivel no se descuenta de una meta (derivar el flujo restando dos niveles se probó con M7 y
    daba volteo NEGATIVO: son estimaciones al ojo)."""
    faltan = [p.title() for p in ('VOLTEO', 'MADEREO', 'CLASIFICADO')
              if not (metas_p or {}).get(p)]
    if faltan:
        return ("<div class=cob><b>Metas por proceso</b>: falta cargar "
                f"<b>{', '.join(faltan)}</b> en la hoja CONFIGURACIÓN del Excel maestro "
                "(columnas I, J y K). Mientras tanto esas columnas van en blanco — no se "
                "inventa una meta.</div>")
    if not dias_con_flujo:
        return ("<div class=cob><b>Volteo y madereo</b>: las metas están cargadas, pero el "
                "saldo no baja hasta que el jefe declare cuánto se <b>volteó y madereó cada "
                "día</b> en la app de terreno (Avance del día). El colchón que ya informa es un "
                "nivel, y un nivel no se descuenta de una meta.</div>")
    return (f"<div class=cob><b>Volteo y madereo</b>: saldo descontado con la producción "
            f"declarada por el jefe en {dias_con_flujo} día(s) del mes. Los días sin declarar "
            f"no descuentan — el saldo queda arriba de lo real hasta que se informen.</div>")


def shoveleo_mes(cmms, fid, mes_key):
    """Shoveleo del mes para una faena, desde `turno_shoveleo` (lo declara el operador de la
    shovel en su pre-uso, EN PROD 2026-07-31).

    El indicador que sirve NO son las horas sueltas: es **qué parte del turno de la shovel se
    va en acomodar madera** en vez de producir. El shoveleo es trabajo preparatorio — mueve y
    apila para que el skidder pueda cargar —, así que un porcentaje alto sostenido dice que el
    volteo está dejando la madera mal puesta, o que el terreno lo obliga.

    Base = horas REALES del turno (Δ horómetro), que es lo que se guardó junto a la
    declaración. Con la jornada nominal el porcentaje se pasaría del 100% la mitad de los días:
    la mediana de Δ horómetro de las shovels es 12,5 h contra 10,5 configuradas.

    Devuelve None si nadie declaró: la celda queda "rep.", nunca un 0 que se lea como medición.
    """
    filas = [x for x in ((cmms or {}).get('shoveleo', {}).get(fid) or [])
             if str(x.get('fecha', ''))[:7] == mes_key]
    if not filas:
        return None
    horas = sum(x['horas'] for x in filas)
    # Solo los días que traen la base pueden entrar al porcentaje; los otros suman horas y nada
    # más. Mezclarlos daría un porcentaje sobre un denominador incompleto.
    con_base = [x for x in filas if x.get('horas_turno')]
    base = sum(x['horas_turno'] for x in con_base)
    h_base = sum(x['horas'] for x in con_base)
    return {
        'dias': len(filas),
        'horas': horas,
        'h_dia': horas / len(filas),
        'pct': (h_base / base * 100) if base else None,
        'dias_pct': len(con_base),
        'equipos': sorted({x['equipo'] for x in filas if x.get('equipo')}),
    }


# Tipo de máquina de Wialon → proceso del informe. El nombre de la unidad en Wialon ya trae
# faena y tipo ("CEMA-Z.CONS-MILL-MILLALEMU 1.3-SKIDDER-T5869"), así que el crosswalk sale de
# ahí y no de un CSV a mano.
# OJO: solo las máquinas que efectivamente SE DESPLAZAN para hacer su trabajo.
#   · MADEREO = skidder y grapple: arrastran, y la distancia ES el trabajo.
#   · VOLTEO  = shovel y feller: avanzan por el frente.
# TIMBERMAX y FALCON quedan FUERA a propósito: son AM = **asistencia**, no arrastre. En el
# CMMS cuelgan de madereo (ahí la pregunta es a qué proceso se imputan sus horas), pero
# promediar sus km con los del skidder mezcla dos cosas distintas — en julio dieron 0,0 y
# 0,3 km/día contra 8-34 de los skidders, y metidos al promedio lo hunden sin significar nada.
# Se mide el SG y el HM, y nada más (gerencia 2026-07-31). Son las dos máquinas para las que
# DESPLAZARSE ES EL TRABAJO: el skidder arrastra hasta cancha, la shovel acomoda por el frente.
#   · SG (skidder) → Wialon lo nombra SKIDDER o GRAPPLE según la unidad (el T5882 de M1.1 es
#     el SG-13 y figura como GRAPPLE).
#   · HM (shovel)  → SHOVEL.
# FUERA quedan:
#   · AM (TIMBERMAX / FALCON) = **asistencia**, no arrastre. En el CMMS cuelga de madereo
#     porque ahí la pregunta es a qué proceso se imputan sus horas; sus km miden otra cosa.
#     En julio dieron 0,0 y 0,3 km/día contra 8-34 de los skidders.
#   · FM (FELLER): corta avanzando por el frente, otro trabajo. Promediarlo con la shovel
#     mezclaría dos cosas bajo un solo número.
TIPO_MAQUINA = {
    'SKIDDER': 'SG', 'GRAPPLE': 'SG',
    'SHOVEL': 'HM',
}

# Un Tigercat 625H no pasa de 12-13 km/h: sobre eso el equipo iba en CAMA BAJA, no trabajando.
# Ese día no es un día de faena y contarlo dispara el promedio (se midieron traslados de 108 y
# 133 km, contra 7-23 km de un día normal).
VEL_CAMA_BAJA = 13.0


def datos_wialon():
    """Desplazamiento diario por faena y proceso, del GPS. Lo produce descargar_wialon.py en el
    paso previo del pipeline. Sin archivo → {} y la fila queda 'por reportar'."""
    import json
    p = BASE / "wialon_km.json"
    if not p.exists():
        return {}
    try:
        return json.loads(p.read_text(encoding='utf-8'))
    except Exception as e:
        print(f"  ⚠️  wialon_km.json no legible ({e}); el desplazamiento queda sin dato")
        return {}


def desplazamiento(wia, fa, maquina):
    """km/día promedio de esa máquina (SG o HM) en esa faena, sobre los días CON movimiento.

    Se descartan los días de traslado en cama baja y los días sin mover: promediar sobre días
    en que la máquina no salió mete ceros que no son producción, sino que no hubo faena.
    Devuelve None si no queda nada — nunca un 0 que se lea como "no se desplazó".
    """
    eq = [v for v in (wia or {}).values()
          if v.get('faena') == fa and TIPO_MAQUINA.get(v.get('tipo')) == maquina]
    if not eq:
        return None
    km = 0.0
    dias = 0
    fuera = 0
    for v in eq:
        for d in (v.get('dias') or {}).values():
            k, h = d.get('km', 0.0), d.get('h_mov', 0.0)
            if k <= 0.5 or h <= 0:
                continue
            if k / h > VEL_CAMA_BAJA:
                fuera += 1
                continue
            km += k
            dias += 1
    if not dias:
        return None
    return {'km_dia': km / dias, 'dias': dias, 'fuera': fuera,
            'equipos': sorted({v['tipo'].title() for v in eq})}


def celda_km(dsp):
    """Celda del desplazamiento. El tooltip lleva la cobertura: un promedio de 3 días y uno de
    25 se ven idénticos en la tabla y no valen lo mismo."""
    if not dsp:
        return "<td class=pr>rep.</td>"
    eqs = ", ".join(dsp['equipos'])
    n = dsp['dias']
    km = dsp['km_dia']
    # Comillas simples adentro y variables fuera: anidar comillas dobles en un f-string es
    # sintaxis de 3.12+, y el runner del pipeline corre 3.11.
    return f"<td class=nf title='{n} día(s) con movimiento · {eqs}'>{km:.1f}</td>"


def plan_arboles(meta_proceso, n_op, dias, vma):
    """Árboles que exige la meta del proceso en `dias` días, al VMA del mes.

    A nivel de módulo para poder probarla: es la única fila de la tabla que el jefe puede
    verificar sin calcular nada (él cuenta árboles, no m³), así que la aritmética tiene que
    estar cubierta.

    `dias` son los días que el jefe DECLARÓ, no los del mes: el conteo real suma solo esos, y
    un plan del mes entero contra un real de 7 días daría un cumplimiento inventado hacia
    abajo. Sin meta, sin VMA o sin días declarados → None y la celda queda en "—".
    """
    if not meta_proceso or not vma or not dias:
        return None
    return (float(meta_proceso) / max(n_op, 1)) * dias / vma


def rend_declarado(hp, av_dias, vma_noc_dia, mes_key, proc, clave, arb_key):
    """Rend real [m³/hr] de un proceso cuyo m³ lo declara el JEFE (hoy solo volteo).

    El m³ del NOC es TROZADO: dividirlo por las horas del feller no significa nada (dio
    106 m³/h en M7), y por eso esta celda decía "rep." desde siempre. Con el flujo que el
    jefe declara en /t/avance el volteo ya tiene numerador propio.

    Se cuentan SOLO los días que tienen las DOS cosas: declaración del jefe y proceso medido
    completo en el pre-uso (equipos ≥ dotación). Sumar horas de días sin declarar hunde el
    rendimiento; sumar m³ de días sin pre-uso lo infla. Es el mismo criterio con que ya se
    calculan procesado y clasificado en horas_preuso().

    Devuelve (rend, horas usadas, días usados). Sin días en común → (None, 0, 0) y la celda
    se queda en "rep.": no se reconstruye nada.
    """
    a = (hp or {}).get(proc)
    if not a:
        return None, 0.0, 0
    m3 = hrs = 0.0
    nd = 0
    for d in sorted(a.get('dias_full') or ()):
        h = (a.get('hfull_dia') or {}).get(d)
        if not h:
            continue
        v = (av_dias or {}).get(f"{mes_key}-{d:02d}") or {}
        prod = v.get(clave)
        if prod is None:
            # Misma red de seguridad que la tabla diaria: el jefe contó árboles antes de que
            # el pipeline publicara el VMA del día, así que el m³ del CMMS viene nulo.
            _arb, _vma = v.get(arb_key), (vma_noc_dia or {}).get(d)
            prod = _arb * _vma if (_arb is not None and _vma) else None
        if prod is None:
            continue
        m3 += float(prod)
        hrs += float(h)
        nd += 1
    return ((m3 / hrs) if hrs else None), hrs, nd


def aviso_ciclos(pp):
    """Avisa si se dejaron días fuera del cálculo de Carga y Ritmo. Es visible a propósito:
    un día descartado es un día MAL DECLARADO al NOC, y el aviso es lo que empuja a corregirlo."""
    n = (pp or {}).get('dias_fuera', 0)
    if not n:
        return ""
    ok = pp.get('dias_ok', 0)
    return (f"<div class=cob><b>Carga y Ritmo</b> se calcularon con {ok} día(s): se dejaron "
            f"<b>{n}</b> fuera por tener ciclos fuera de rango físico (ciclos mal declarados al "
            f"NOC). El volumen y el rendimiento del mes NO se tocan: usan todos los días.</div>")


# Cuánto tiene que moverse el colchón de cancha, como fracción del volumen del mes, para
# que la Carga deje de ser leíble como medición. Bajo esto el sesgo es menor que el ruido
# propio de una estimación al ojo del jefe.
COLCHON_SESGO = 0.10


def aviso_colchon(av_dias, mes_key, m3_mes, hay_carga, tramos=None):
    """Avisa cuando el colchón de cancha se movió y la Carga quedó sesgada.

    La Carga es m³ ÷ ciclos, pero los dos números son de procesos DISTINTOS: el volumen
    es lo que trozó el PROCESADOR y los ciclos son los viajes del MADEREO (el NOC entrega
    los ciclos del equipo que firma el folio). Mientras lo madereado ≈ lo trozado el ratio
    es la carga real del skidder; en cuanto la cancha se acumula o se vacía, deja de serlo:

      · cancha SUBE  → el skidder movió más de lo que se trozó → la Carga SUBESTIMA
      · cancha BAJA  → se trozó de la cancha vieja            → la Carga SOBREESTIMA

    El nivel lo declara el jefe en /t/avance; sin al menos dos días declarados no hay forma
    de saberlo, y eso también se dice — callarlo deja leer la Carga como si fuera medición.

    Se mide DENTRO del tramo de predio en curso (ver tramos_predio). Un cambio de paño mueve el
    colchón de golpe sin que el skidder haya hecho ni un viaje de más: medir el delta contra el
    mes entero haría gritar "Carga sesgada" cada vez que la faena se muda. `m3_mes` tiene que
    venir recortado al mismo tramo, o se compara un delta de días contra el volumen del mes.
    """
    if not hay_carga:
        return ""
    dias = sorted(d for d in (av_dias or {}) if str(d)[:7] == mes_key)
    if tramos and len(tramos) > 1:
        dias = [d for d in dias if d >= tramos[-1][1][0]]
    niveles = [(d, av_dias[d].get('cancha')) for d in dias]
    niveles = [(d, v) for d, v in niveles if v is not None]
    if len(niveles) < 2:
        cual = ("en el predio nuevo" if tramos and len(tramos) > 1 else "este mes")
        return ("<div class=cob><b>Carga</b>: no se puede saber si está sesgada. Divide los m³ "
                "que trozó el procesador por los ciclos del madereo, así que solo es la carga "
                "real del skidder si la cancha no se movió — y el nivel de cancha no se declaró "
                f"lo suficiente {cual} para comprobarlo.</div>")
    delta = niveles[-1][1] - niveles[0][1]
    if not m3_mes or abs(delta) < m3_mes * COLCHON_SESGO:
        return ""
    if delta > 0:
        que = (f"la cancha <b>subió {delta:,.0f} m³</b> — el madereo movió más de lo que se trozó, "
               f"así que la Carga está <b>subestimada</b>")
    else:
        que = (f"la cancha <b>bajó {abs(delta):,.0f} m³</b> — parte de lo trozado salió del colchón "
               f"viejo y no de los viajes de este mes, así que la Carga está <b>sobreestimada</b>")
    return (f"<div class=cob><b>Carga sesgada este mes</b>: entre el {niveles[0][0]} y el "
            f"{niveles[-1][0]} {que}, contra {m3_mes:,.0f} m³ trozados. El Ritmo (ciclo/hr) no se "
            f"ve afectado: es del madereo de punta a punta.</div>")


# ── LÍNEAS DE LA TORRE (César, 2026-10-08) ───────────────────────────────────────────────
# En faenas con torre la operación exige, contando la que se maderea: EUCALIPTO 4 líneas
# (volteo · seguridad 1 · seguridad 2 · madereo) y PINO 3 (volteo · seguridad · madereo). Las de
# seguridad separan por distancia el volteo de la torre. Es un DATO junto al colchón en m³ (que
# sigue mandando); lo que sí se alerta es que falte seguridad. Las alertas además se escriben a
# `alertas_lineas.txt`, que GENERAR_RESUMEN agrega al resumen de Telegram.
ALERTAS_LINEAS = []


def seguridad_exigida(especie_cod):
    return 2 if str(especie_cod).upper().startswith('EU') else 1


def lineas_torre(fa, cmms, especie_cod, hoy_iso):
    """(html, alerta | None) con las últimas líneas declaradas hasta hoy."""
    regs = [r for r in ((cmms or {}).get('lineas', {}).get(FAENA_ID.get(fa), []))
            if r['fecha'] <= hoy_iso]
    exig = seguridad_exigida(especie_cod)
    esp_txt = 'eucalipto' if exig == 2 else 'pino'
    if not regs:
        return ("<div class=q><b>Líneas de la torre:</b> <span class=pr>sin dato</span> — el jefe aún "
                f"no las declara en el CMMS ({esp_txt}: volteo + {exig} de seguridad + madereo).</div>",
                None)
    u = regs[-1]
    segs = [x for x in (u['seg1'], u['seg2'] if exig == 2 else None) if x]
    usadas = [x for x in (u['volteo'], u['seg1'], u['seg2'], u['madereo']) if x]
    problemas = []
    if len(segs) < exig:
        problemas.append(f"{len(segs)} de {exig} línea{'s' if exig > 1 else ''} de seguridad")
    if not u['volteo'] or not u['madereo']:
        problemas.append("falta la línea en " + ("volteo" if not u['volteo'] else "madereo"))
    if len(set(usadas)) < len(usadas):
        problemas.append("una línea repetida en dos posiciones")
    fecha_txt = f"{u['fecha'][8:10]}-{u['fecha'][5:7]}"
    def L(x):
        return f"<b>{_html.escape(x)}</b>" if x else "<span class=pr>—</span>"
    seg_html = " · ".join(L(x) for x in ((u['seg1'], u['seg2']) if exig == 2 else (u['seg1'],)))
    viejo = "" if u['fecha'] == hoy_iso else f" (última declaración: {fecha_txt})"
    base = (f"<b>Líneas de la torre</b>{viejo}: volteo {L(u['volteo'])} · seguridad {seg_html} · "
            f"madereo {L(u['madereo'])}")
    if problemas:
        txt = "; ".join(problemas)
        return (f"<div class=q style='border-left-color:#943126;background:#fbe6e4'>⚠ {base}. "
                f"<b style='color:#943126'>Alerta de seguridad: {txt}</b> — {esp_txt} exige "
                f"volteo + {exig} de seguridad + madereo.</div>",
                f"⚠️ {fa}: {txt} (torre en {esp_txt}, declarado {fecha_txt})")
    return (f"<div class=q>{base} — completo para {esp_txt}.</div>", None)


def tramo_de(vma):
    """En qué tramo de la Guía VMA cae un árbol de ese tamaño. None si no hay VMA."""
    if vma is None or vma != vma:
        return None
    for i in range(len(TR) - 1):
        if TR[i] < vma <= TR[i + 1]:
            return LB[i]
    return LB[-1] if vma > TR[-2] else LB[0]


def guia_tabla(tec, esp, cell, teo, vma=None):
    """Tabla Habitual/Meta/Teórico por tramo VMA, para la tecnología+especie de la faena.

    RESALTA el tramo en el que está la faena. Sin eso la guía es una tabla de 6 filas y el jefe
    no tiene cómo saber cuál es la suya — que era justo el problema: todo el informe se apoya en
    el VMA para elegir contra qué compararte, y el número no aparecía por ninguna parte."""
    mio = tramo_de(vma)
    filas = ""
    for tr in LB:
        c = cell.get((tec, esp, tr))
        t = teo.get((tec, esp, tr))
        hab = f"{c['p50']}" if c else "—"
        meta = f"{c['p75']}" if c else "—"
        teov = f"{t}" if t is not None else "—"
        if not c and t is None:
            continue
        marca = " style='background:#fff3cf;font-weight:700' title='Tramo de esta faena'" if tr == mio else ""
        flecha = " ←" if tr == mio else ""
        # '<0,15' sin escapar el navegador lo toma como etiqueta y la celda sale vacía.
        filas += (f"<tr{marca}><td class=l>{tr.replace('<', '&lt;')}{flecha}</td><td>{hab}</td><td class=nf>{meta}</td>"
                  f"<td class=gu>{teov}</td></tr>")
    if not filas:
        return "<div class=pr>Sin muestra suficiente de VMA para esta tecnología/especie.</div>"
    return ("<table><tr><th class=l>Tramo VMA [m³/árbol]</th><th>Habitual<br>[m³/hr]</th>"
            "<th>Meta<br>[m³/hr]</th><th>Teórico<br>[m³/hr]</th></tr>" + filas + "</table>")


def sheet(fa, g, cell, teo, meta_mes, cap, cmms=None, kpis=None, bn=None, metas_p=None, wia=None,
          historia=None, capacidad=None):
    mes_key = g.dia.str[:7].max()
    anio, mes = int(mes_key[:4]), int(mes_key[5:7])
    jul = g[(g.faena == fa) & (g.dia.str[:7] == mes_key)].copy()
    if len(jul) == 0:
        return ""
    ult = jul.dia.max()
    ult_dia = int(ult[8:10])          # último día con producción CERRADA en el NOC
    # HOY es el día de calendario, NO el último con datos: el NOC va uno o dos días atrás y la
    # hoja se imprime y se usa HOY. Marcar el 30 como "hoy" un día 31 hace que el jefe lea una
    # hoja que parece de ayer. Solo aplica si el informe es del mes en curso; en un mes cerrado
    # no hay "hoy" que marcar.
    from datetime import datetime, timedelta
    _hoy = datetime.utcnow() - timedelta(hours=4)          # Chile = UTC-4
    hoy_dia = _hoy.day if _hoy.strftime('%Y-%m') == mes_key else None
    last = jul[jul.dia == ult].iloc[0]
    predio = last.predio
    especie_cod = last.especie
    especie = ESP.get(especie_cod, especie_cod)
    tec = jul.tec.mode().iat[0]

    kpi_fa = (kpis or {}).get('por_faena', {}).get(fa)
    # m³ por día de los últimos meses: de ahí sale el techo de la meta del día (meta_dia.py).
    hist_pro = unir_historia(historia, mes_key,
                             {int(k[8:10]): float(v) for k, v in jul.groupby('dia').m3.sum().items()})
    pg = prod_general(jul, meta_mes, anio, mes, ult_dia, kpi_fa, (kpis or {}).get('dr'), hist_pro,
                      (capacidad or {}).get('PROCESADO'))
    # Faena cerrada (faenas_cerradas.json): ya no trabaja; su proyección es lo producido y no
    # se le pide meta diaria para llegar.
    cerrada = faena_cerrada(fa, anio, mes, ult_dia)
    if cerrada:
        pg['proy'] = pg['avance_real']
    pp = plan_productividad(fa, jul, cell)
    n_mes, ops = dias_operables(anio, mes)
    meta_dia = meta_mes / max(len(ops), 1)

    # trozado real por día del mes (índice = día del mes)
    real_por_dia = {int(k[8:10]): float(v) for k, v in jul.groupby('dia').m3.sum().items()}

    # TRAMOS POR PREDIO. El colchón es un saldo que vive en un paño: si la faena se mudó, la
    # cuenta se re-ancla ahí en vez de arrastrar madera que se quedó en el predio anterior.
    tramos = tramos_predio(jul, mes_key)
    # m³ trozados DENTRO del tramo en curso: es contra esto que se mide si la Carga quedó
    # sesgada. Contra el mes entero, un cambio de paño la haría gritar sesgo todos los meses.
    m3_tramo = (float(jul[jul.dia >= tramos[-1][1][0]].m3.sum())
                if len(tramos) > 1 else float(jul.m3.sum()))

    # ── Datos del CMMS de esta faena (jefe + preuso) ──
    fid = FAENA_ID.get(fa)
    av_dias = (cmms or {}).get('avance_dias', {}).get(fid, {})   # 'YYYY-MM-DD' -> {volteado, cancha}
    # SOLO el mes del informe. La RPC devuelve todo el histórico de turno_perdida y acá se
    # agrupa por DÍA DEL MES: sin este filtro, en agosto el "acumulado del mes" sumaría julio,
    # y el 15 de julio caería en la misma celda que el 15 de agosto. Hoy no se nota porque solo
    # hay datos de un mes — se rompería el 1 de agosto.
    tp_faena = [t for t in ((cmms or {}).get('tp', {}).get(fid, []))
                if str(t.get('fecha', ''))[:7] == mes_key]
    # T.P POR PROCESO, NO POR MÁQUINA (César, 2026-10-07). El pre-uso declara horas de CADA
    # equipo; con dos harvester en volteo, M11 sumaba 16 h el 02-10 (9,5 + 6,5) en una columna
    # que se lee contra la jornada de 10,5 h. Se divide por la dotación productiva del proceso
    # (la misma de informe_horas_faena: sin winches ni skidder de apoyo en faena de torre), así
    # que el número es "horas de proceso completo perdidas" y nunca pasa la jornada. El detalle
    # por causa (Principales Tiempos Perdidos) sigue en horas de cada máquina.
    _dot = {}
    for (_f, _p), _v in ((cmms or {}).get('horas', {}).get(fid, {}) or {}).items():
        _dot[_p] = max(_dot.get(_p, 1), int(_v.get('dotacion') or 1))
    # EQUIPO DE APOYO (T-Winch, `apoyo` de informe_tp_faena; César, 2026-11-17). No está en la
    # dotación —no produce— pero su falla propia suma al proceso que ancla. Antes se SUMABA a la
    # máquina principal sobre dotación 1: M11 mostraba 13, 15 y 17 h de volteo en una jornada de
    # 10,5 (04-11: shovel 8,5 + winche 4,5). Se detienen JUNTOS, así que sus horas se traslapan:
    # la celda del día es la MAYOR entre (principal ÷ dotación) y (apoyo), topada en la jornada.
    # Cada fila se escala para que el detalle por causa siga sumando lo mismo que la celda.
    JORNADA_H = 10.5
    _crudo = {}                                                  # (día, proceso) -> [principal, apoyo]
    for t in tp_faena:
        c = _crudo.setdefault((t['dia'], t['proceso']), [0.0, 0.0])
        if t.get('apoyo'):
            c[1] = max(c[1], t['horas'])
        else:
            c[0] += t['horas'] / _dot.get(t['proceso'], 1)
    tp_dia_proc = {k: round(min(max(p, a), JORNADA_H), 2)        # (día, proceso) -> horas de proceso
                   for k, (p, a) in _crudo.items()}
    _suma = {}                                                   # aporte sin traslapar, para escalar
    for t in tp_faena:
        k = (t['dia'], t['proceso'])
        _suma[k] = _suma.get(k, 0) + (t['horas'] if t.get('apoyo')
                                      else t['horas'] / _dot.get(t['proceso'], 1))
    tp_proc_list = []
    for t in tp_faena:
        k = (t['dia'], t['proceso'])
        base = t['horas'] if t.get('apoyo') else t['horas'] / _dot.get(t['proceso'], 1)
        f = tp_dia_proc[k] / _suma[k] if _suma.get(k) else 0
        tp_proc_list.append(dict(t, horas=round(base * f, 2)))

    hp = horas_preuso(fa, cmms, real_por_dia, mes_key)

    # Qué días quedaron CONFIRMADOS: el tiempo perdido de un día se declara en el pre-uso de la
    # mañana SIGUIENTE ("ayer tu equipo trabajó"), así que el día D lo confirma el pre-uso de
    # D+1. Se usa `informe_preuso_dias` y NO las horas de `informe_horas_faena`: las horas
    # necesitan dos pre-usos de días CONSECUTIVOS (Δ horómetro) y ahí se pierden los días en que
    # el operador sí declaró pero el par no se pudo formar. Caso real (M7, julio): la GM-07 hizo
    # pre-uso el 28 y el 30 — con el salto de un día el par se descarta, y el clasificado de M7
    # quedaba sin una sola marca en todo el mes pese a haber declarado dos veces.
    from datetime import date, timedelta
    _pd = (cmms or {}).get('preuso_dias', {}).get(fid, set())
    dias_con_preuso = set()
    for f_iso, proc in _pd:
        try:
            d_conf = date.fromisoformat(f_iso) - timedelta(days=1)   # el pre-uso de hoy confirma AYER
        except Exception:
            continue
        if d_conf.strftime('%Y-%m') == mes_key:
            dias_con_preuso.add((d_conf.day, proc))

    def tp_cell(dd, proc):
        """Celda de tiempo perdido. Tres estados, y la diferencia importa:

          · ROJO con las horas — se declaró pérdida.
          · VERDE con un ✓     — hubo pre-uso de ese proceso ese día y NO se declaró pérdida:
                                 es un turno limpio CONFIRMADO.
          · EN BLANCO          — nadie declaró nada. NO se pinta verde: dar por bueno un día
                                 que no revisó nadie es exactamente el error que el informe
                                 viene evitando en todas las demás celdas ("rep." en vez de 0).
        """
        h = tp_dia_proc.get((dd, proc))
        if h:
            return f"<td class=tp>{h:g}</td>"
        if (dd, proc) in dias_con_preuso:
            return ("<td class=sp title='El operador declaró este día en el pre-uso de la mañana "
                    "siguiente y no reportó tiempo perdido'>✓</td>")
        # "s/p" = SIN PRE-USO. La celda vacía se leía como "no pasó nada" cuando en realidad
        # significa "nadie miró", que es lo contrario. Va en gris tenue a propósito: son 962 de
        # las 992 celdas del mes, y con el peso visual del rojo la tabla quedaría ilegible.
        # Solo en días PASADOS con producción — el futuro ya va en blanco y ahí el blanco sí
        # quiere decir "todavía no".
        if dd <= ult_dia:
            return ("<td class=nd title='Sin pre-uso: el operador no lo hizo el día siguiente, "
                    "así que no se sabe si hubo tiempo perdido'>s/p</td>")
        return "<td class=bl></td>"

    # VMA del mes: m³ ÷ árboles ACUMULADOS, no el promedio de los VMA diarios (misma regla
    # que carga y ritmo: promedio de razones ≠ razón de totales).
    _arb = float(jul.arb.sum())
    vma_mes = (float(jul.m3.sum()) / _arb) if _arb > 0 else None

    # ── Información General ──
    ig = (f"<div class=ig>"
          # Las DOS fechas: la del día que se está viviendo y la del último dato cerrado del
          # NOC. Mostrar solo una de las dos confunde — con "30/07" en un día 31 la hoja
          # parece atrasada, y con "31/07" parecería que hay datos del 31 y no los hay.
          + (f"<div><span>Fecha</span><b>{hoy_dia:02d} / {mes:02d} / {anio}</b>"
             f"<span style='text-transform:none'>datos al {ult_dia:02d}/{mes:02d}</span></div>"
             if hoy_dia and hoy_dia != ult_dia else
             f"<div><span>Fecha</span><b>{ult_dia:02d} / {mes:02d} / {anio}</b></div>")
          + f"<div><span>Team</span><b>{fa}</b></div>"
          f"<div><span>Predio</span><b>{predio}</b></div>"
          f"<div><span>Jefe de Faena</span>{campo_jefes(fa, ult)}</div>"
          f"<div><span>Especie</span><b>{especie}</b></div>"
          f"<div><span>Tecnología</span><b>{TECN.get(tec, tec)}</b></div>"
          # El VMA va ACÁ, junto a especie y tecnología: los tres describen con qué te tocó
          # trabajar, no lo que produjiste. Y es el que elige contra qué tramo de la Guía te
          # compara todo el resto del informe — hasta hoy no aparecía en la hoja.
          # El ESTADO DEL RODAL no va acá: se abre por ACTA en Cumplimiento Acta. Una faena
          # trabaja 2-6 actas al mes con condiciones distintas (M1.1: 98% fresca en una,
          # 60% quemada en otra) y el promedio del mes escondía justamente eso.
          + (f"<div title='m³ ÷ árboles del mes · tramo {tramo_de(vma_mes)} de la Guía'>"
             f"<span>VMA</span><b>{vma_mes:.3f} m³/árbol</b></div>" if vma_mes else
             "<div><span>VMA</span><b class=fill>sin dato</b></div>") + "</div>")


    # ── Tiempo perdido ACUMULADO del mes por proceso (del preuso) ──
    acum_proc = {}   # proceso -> {horas, causas:{texto:horas}}  (horas de proceso, ver _dot)
    for t in tp_proc_list:
        a = acum_proc.setdefault(t['proceso'], {'horas': 0.0, 'causas': {}})
        a['horas'] += t['horas']
        k = texto_tp(t)          # con "Otro" agrupa por la nota, no por la etiqueta vacía
        a['causas'][k] = a['causas'].get(k, 0) + t['horas']
    # La columna "Hizo perder" se RETIRÓ (gerencia 2026-07-26): CONTRADECÍA la fila de al lado.
    # Solo contaba las horas declaradas con la causa formal "sin frente", y en la práctica el
    # operador escribe el motivo en "Otro" — M7 mostraba "Procesado perdió 13,25 h por falta de
    # madereo" y a la vez "Madereo hizo perder 3,5". Un número que contradice a otro es peor que
    # no mostrarlo.
    # El dato sigue disponible (`proceso_causante` de informe_tp_faena): reponer la columna
    # cuando los operadores usen la causa del catálogo. Es más probable ahora que se llama
    # "Sin madera en cancha" / "Sin madera trozada" en vez del viejo "Sin frente / sin madera".
    # FAENA DE TORRE (César, 2026-10-07; migración CMMS 20261007_informe_madereo_manda_torre).
    # El ajuste lo hace informe_tp_faena; esta nota lo cuenta en la hoja para que nadie sume a
    # mano las horas del skidder y crea que el informe se las comió.
    es_torre = str(tec).upper() == 'TORRE'
    nota_torre = (
        "<div class=q><b>Madereo con torre:</b> manda la torre. Su tiempo perdido cuenta solo si "
        "ese día el skidder de apoyo no la cubrió (se descuentan las horas que trabajó). Las "
        "pérdidas propias del skidder no suman. El T-Winch no maderea: suma al volteo solo "
        "cuando falla él mismo. La producción del madereo sí es torre + skidder.</div>"
        if es_torre else "")
    if acum_proc:
        filas_ac = ""
        for proc in ['VOLTEO', 'MADEREO', 'PROCESADO', 'CLASIFICADO']:
            a = acum_proc.get(proc)
            if not a and proc == 'MADEREO' and es_torre:
                # En faena de torre un madereo sin pérdida es un dato, no un hueco: se muestra 0.
                filas_ac += "<tr><td class=l>Madereo</td><td class=tp>0</td><td class=l>—</td></tr>"
                continue
            if not a:
                continue
            causa_top = max(a['causas'], key=a['causas'].get)
            filas_ac += (f"<tr><td class=l>{proc.title()}</td><td class=tp>{a['horas']:g}</td>"
                         f"<td class=l>{causa_top}</td></tr>")
        # Esta tabla tiene LAS MISMAS 4 FILAS que la ficha por proceso, cinco bloques más
        # arriba: se leía el cumplimiento del madereo en una y la causa de su pérdida en la
        # otra. El NÚMERO de horas se muda a una columna de la ficha —ahí el "madereo cumple
        # 48%" queda al lado del "madereo perdió 80,75 h", que es la relación causal— y el
        # TEXTO de las causas se va a la hoja 2 con el detalle, que es donde vive el registro.
        tp_acum = ("<div class=tpaclab>Acumulado del mes por proceso (del preuso):</div>"
                   "<table class=tpac><tr><th class=l>Proceso</th>"
                   "<th>Perdió [hrs]</th><th class=l>Causa principal</th></tr>"
                   + filas_ac + "</table>"
                   + nota_torre)
    else:
        tp_acum = nota_torre

    # ── Principales Tiempos Perdidos: pre-llenado del preuso (turno_perdida), resto en blanco ──
    tp_ord = sorted(tp_faena, key=lambda t: -t['horas'])[:6]     # las de mayor pérdida primero
    tp_rows = ""
    for i, t in enumerate(tp_ord, 1):
        desc = texto_tp(t)
        # Código del NOC de Arauco, para que el jefe lo transcriba sin traducir de memoria.
        # Vacío = sin equivalente confirmado con Arauco; nunca un código inventado.
        cod = t.get('codigo_noc')
        cod_td = f"<td class=gu>{cod}</td>" if cod else "<td class=bl></td>"
        tp_rows += (f"<tr><td>{i}</td><td class=l>{t['proceso'].title()}</td>{cod_td}"
                    f"<td class=l>{desc}</td><td class=tp>{t['horas']:g}</td>"
                    f"<td>{t['fecha'][8:10]}/{t['fecha'][5:7]}</td></tr>")
    # HOJA 1 se queda con el ACUMULADO por proceso (eso es gestión: "el madereo perdió 80 h
    # por falta de volteo"). El DETALLE con fecha y código se va a la HOJA 2, que es el
    # registro: son 39,7 mm —medidos— y son la diferencia entre 2 y 3 páginas. La hoja 1
    # decía "Hoja 1 de 2" y salía en dos.
    tp = ""     # la hoja 1 ya no lleva bloque de T.P: el número está en la ficha
    tp_detalle = ("<table><tr><th>Nº</th><th class=l>Proceso</th><th title='Código de tiempo "
                  "perdido del NOC de Arauco'>Cód.<br>NOC</th><th class=l>Descripción</th>"
                  "<th>Tiempo [hrs]</th><th>Fecha</th></tr>" + tp_rows + "</table>")

    # "¿Se cumple avance plan del día? No (cumplimiento 95%)" y "Volumen proyectado mes" se
    # RETIRARON: desde que Producción General es una ficha por proceso, el cumplimiento y la
    # proyección están en su propia columna, tres bloques más arriba. Repetirlos costaba
    # 3,2 mm en una hoja a la que le sobraban 52,8.
    # Con el techo actuando, "a recuperar X m³/día" es el mismo imposible con otro nombre: se
    # informa el atraso completo y que ya no cabe en los días que quedan.
    _dq = int(pg['dias_rest'])
    _quedan = "el día operable que queda" if _dq == 1 else f"los {_dq} días operables que quedan"
    if pg['mes_cerrado'] or cerrada:
        cumpl_block = ""
    elif pg['topada']:
        cumpl_block = (
            f"<div class=recu>Atraso contra el plan: <b>{fmt(max(0.0, pg['avance_plan'] - pg['avance_real']))} m³</b>. "
            f"No se alcanza a recuperar en {_quedan}.</div>")
    else:
        cumpl_block = (
        f"<div class=recu>Volumen a recuperar: <b>{fmt(pg['recuperar'])} m³/día</b> "
        f"(sobre {pg['dias_rest']} "
        f"{'día operable restante' if int(pg['dias_rest']) == 1 else 'días operables restantes'})"
        f"</div>")

    # ── PRODUCCIÓN — tabla diaria por proceso ──
    procesos = ['VOLTEO', 'MADEREO', 'PROCESADO', 'CLASIFICADO']
    # Ancho de columnas por bloque: VOLTEO y MADEREO llevan los CONTEOS del jefe (árboles, y
    # los viajes en madereo, que es el único proceso con ciclos). El VMA va pegado al día
    # porque es contexto de TODA la fila —el tamaño de árbol del rodal de ese día— y con las
    # dos lecturas al lado: la del procesador (medida) y la corregida por el jefe si tuvo que
    # ajustarla. Ver de un vistazo cuándo y cuánto se corrigió es lo que da confianza en el m³.
    # CLASIFICADO va con UNA sola columna, su T.P. Saldo, Meta y Real repetían EXACTAMENTE
    # los del procesado —si la GM no está en pana clasifica toda la madera que el PM trozó, así
    # que su m³ del día ES el del NOC (ver 20260725, commit 5f806e6)— y tres columnas gemelas
    # gastan ancho y hacen dudar de si son el mismo número o dos que casualmente coinciden.
    # Lo único propio del clasificado es el tiempo que perdió.
    COLS = {'VOLTEO': 6, 'MADEREO': 7, 'PROCESADO': 4, 'CLASIFICADO': 1}
    head1 = ("<tr><th rowspan=2 class=l>Día</th>"
             "<th colspan=2 class=grpv title='Volumen medio del árbol. Proc. = medido por el "
             "NOC (m³ ÷ árboles del procesador). Corr. = el que ajustó el jefe en terreno'>VMA "
             "[m³/árbol]</th>" + "".join(
        f"<th colspan={COLS[p]} class='{'grp1' if i%2==0 else 'grp2'}'>{p}</th>"
        for i, p in enumerate(procesos)) + "</tr>")
    def _sub(i, proc):
        g = 'grp1' if i % 2 == 0 else 'grp2'
        if proc == 'CLASIFICADO':
            return (f"<th class='{g}' title='Saldo, meta y real son los MISMOS del procesado: "
                    f"la GM clasifica lo que el PM trozó'>T.P<br>[hrs]</th>")
        c = (f"<th class='{g}' title='Saldo por cumplir: parte en la meta del mes y baja con lo "
             f"producido'>Saldo<br>[m³]</th><th class='{g}'>Meta día<br>[m³]</th>"
             f"<th class='{g}'>Real<br>[m³]</th>")
        if proc in ('VOLTEO', 'MADEREO'):
            c += f"<th class='{g}' title='Árboles contados por el jefe'>Árb.<br>[n°]</th>"
        if proc == 'VOLTEO':
            # Horas que la shovel se llevó ACOMODANDO madera en vez de producir. Va en VOLTEO
            # porque la shovel trabaja para él, y por día porque el promedio del mes esconde
            # justo lo que interesa: los días en que el shoveleo se comió el turno.
            c += (f"<th class='{g}' title='Horas de shoveleo declaradas por el operador de la "
                  f"shovel en su pre-uso'>Shov.<br>[hrs]</th>")
        if proc == 'MADEREO':
            # Viajes y CARGA juntos: el viaje solo dice cuántas veces fue el skidder; la carga
            # dice cuánto trajo en cada uno, que es el número que mira Arauco (su referencia
            # para skidder en eucalipto es 3,2 m³/ciclo). Uno sin el otro no se puede leer.
            c += (f"<th class='{g}' title='Viajes contados por el jefe'>Viajes<br>[n°]</th>"
                  f"<th class='{g}' title='Carga por ciclo = m³ madereados ÷ ciclos declarados'>"
                  f"Carga<br>[m³/ciclo]</th>")
        return c + f"<th class='{g}'>T.P<br>[hrs]</th>"
    head2 = ("<tr><th class=grpv>Proc.</th><th class=grpv>Corr.</th>"
             + "".join(_sub(i, p) for i, p in enumerate(procesos)) + "</tr>")
    # VMA del día: el MEDIDO por el NOC (m³ ÷ árboles, ambos del procesador) y el CORREGIDO
    # por el jefe si tuvo que ajustarlo en terreno. Los dos al lado porque el m³ de volteo y
    # madereo se calcula con este factor: ver cuándo se corrigió, y cuánto, es lo que permite
    # confiar (o desconfiar) del volumen de esa fila.
    sh_dias = (cmms or {}).get('shoveleo', {}).get(fid) or []
    vma_noc_dia = {}
    for k, g in jul.groupby('dia'):
        _a = float(g.arb.sum())
        if _a > 0:
            vma_noc_dia[int(str(k)[8:10])] = float(g.m3.sum()) / _a

    # ── TOTALES DEL MES DE LO QUE DECLARA EL JEFE (2026-09-09) ────────────────────────
    # Volteo y madereo no los mide el NOC (solo trozado), así que su acumulado del mes salía
    # de ninguna parte: la fila TOTAL de la tabla diaria solo cerraba el procesado y Óscar
    # sumaba las columnas a mano en su Excel.
    #
    # Los días SIN declarar no suman 0 — misma regla que el saldo y que el conteo de árboles.
    # Se devuelve también CUÁNTOS días lo respaldan: un total de 7 días y uno de 30 se ven
    # igual en la celda y no valen lo mismo, y de esa cobertura depende que la proyección
    # signifique algo.
    def total_flujo(clave, arb_key=None):
        tot, n = 0.0, 0
        for k, v in av_dias.items():
            if str(k)[:7] != mes_key:
                continue
            val = v.get(clave)
            if val is None and arb_key:
                # Red de seguridad: el jefe contó árboles antes de que hubiera VMA publicado.
                _a = v.get(arb_key)
                _vm = vma_noc_dia.get(int(str(k)[8:10]))
                val = _a * _vm if (_a is not None and _vm) else None
            if val is not None:
                tot += float(val)
                n += 1
        return (tot, n) if n else (None, 0)

    sh = shoveleo_mes(cmms, fid, mes_key)   # lo usa la fila TOTAL y el bloque de productividad
    m3_vol_mes, dias_vol_mes = total_flujo('vol_dia', 'arb_vol_dia')
    m3_mad_mes, dias_mad_mes = total_flujo('mad_dia', 'arb_mad_dia')
    arb_vol_t, dias_arb_vol = total_flujo('arb_vol_dia')
    arb_mad_t, dias_arb_mad = total_flujo('arb_mad_dia')
    cic_jefe_mes, dias_cic = total_flujo('ciclos_dia')

    def celdas_vma(dd):
        n = vma_noc_dia.get(dd)
        av = av_dias.get(f"{mes_key}-{dd:02d}") or {}
        c = av.get('vma_usado') if av.get('vma_origen') == 'jefe' else None
        c_noc = f"<td class=vma>{n:.3f}</td>".replace('.', ',') if n else "<td class=bl></td>"
        # La corregida solo se pinta si el jefe REALMENTE ajustó: si usó la del NOC, repetir el
        # número en las dos columnas haría ruido y escondería los días que sí se tocaron.
        c_cor = f"<td class=vmac>{c:.3f}</td>".replace('.', ',') if c else "<td class=bl></td>"
        return c_noc + c_cor

    # SALDO por cumplir, no plan acumulado (así lo pide Arauco): la columna **parte en la meta
    # del mes y baja hasta 0** a medida que se produce, en vez de subir de 0 a la meta. Es una
    # cuenta regresiva de lo que falta. Descuenta lo REALMENTE trozado (no el plan): si el mes
    # va atrasado el saldo no llega a 0, y eso es justamente la información que hay que ver.
    # HASTA HOY, no el mes completo. La tabla llegaba hasta el día 31 con las filas de los días
    # que todavía no ocurren en blanco. En la bajada a faena eso se lee como un informe roto —
    # el que lo recibe por primera vez no distingue "todavía no pasa" de "nadie lo declaró", que
    # es justo la distinción que la hoja tiene que hacer. En un mes ya cerrado no se recorta
    # nada: todos sus días ocurrieron.
    #
    # SALDO = el que se tiene al EMPEZAR el día, no al cerrarlo (así lo lleva Arauco en su
    # "meta acumulada"). Antes se mostraba el de cierre y la Meta día de al lado se calculaba
    # con el de apertura: en la fila del día 1 se leía "7.520 | 258", donde el 258 sale de
    # 8.000 — un número que no aparecía en ninguna parte de la fila. Ahora las dos columnas
    # hablan del mismo saldo.
    #
    # Cada proceso lleva SU meta y por lo tanto SU saldo (metas_p). El clasificado descuenta el
    # mismo m³ del NOC que el procesado (si la GM no está en pana clasifica todo lo trozado).
    # Volteo y madereo NO tienen saldo: el CMMS captura el NIVEL del colchón, no la producción
    # del día, y un nivel no se puede descontar de una meta. Ver nota_meta_procesos().
    meta_cla = (metas_p or {}).get('CLASIFICADO')
    # VOLTEO y MADEREO ya tienen saldo cuando el jefe declara el FLUJO del día (columnas
    # m3_volteado_dia / m3_madereado_dia, EN PROD desde el 2026-07-31). Con la meta cargada y
    # el flujo declarado, la cuenta regresiva es la misma que la del procesado.
    flujo = {'VOLTEO': 'vol_dia', 'MADEREO': 'mad_dia'}
    # Días con producción declarada. Cuenta el CONTEO igual que el m³: desde 2026-08-06 el
    # jefe declara árboles, y el m³ puede venir nulo si cuando declaró no había VMA publicado.
    # Mirando solo el m³, un mes entero de conteos se leería como "nadie declaró" y el saldo
    # se quedaría en "—" pese a haber datos todos los días.
    dias_con_flujo = sum(1 for k, v in av_dias.items()
                         if k[:7] == mes_key
                         and (v.get('vol_dia') is not None or v.get('arb_vol_dia') is not None))
    saldos_p = {p: float(metas_p[p]) for p in flujo if (metas_p or {}).get(p)}
    filas = ""
    tot_real = tot_tp = 0.0
    saldo = float(meta_mes)
    saldo_cla = float(meta_cla) if meta_cla else None
    # FILA AMARILLA = EL DÍA QUE VIENE (César, 2026-12-15). Es el primer día que el NOC todavía
    # no notifica, nunca antes de hoy, y trae SIEMPRE el Saldo y la Meta día de cada proceso:
    # el mínimo de m³ que hay que entregar ese día. El informe llega en la noche con lo
    # notificado de hoy, así que la amarilla queda en MAÑANA; cuando mañana se notifica, esa
    # fila se alinea con lo real y la amarilla pasa al día siguiente. Antes la amarilla era el
    # día de calendario y salía en blanco para volteo y madereo.
    # Un feriado irrenunciable no se trabaja: la amarilla salta al siguiente día operable.
    amarilla = None
    if hoy_dia:
        amarilla = max(ult_dia + 1, hoy_dia)
        while amarilla <= n_mes and es_feriado(anio, mes, amarilla):
            amarilla += 1
        if amarilla > n_mes:
            amarilla = None
    ult_fila = amarilla or (max(hoy_dia, ult_dia) if hoy_dia else n_mes)
    # Historia por proceso para el techo. Volteo y madereo: lo que declaró el jefe, de este mes y
    # de los anteriores (la RPC trae todo). Un día sin declarar NO entra: no es un cero.
    def _prod_jefe(iso, clave, arb):
        v = av_dias.get(iso) or {}
        if v.get(clave) is not None:
            return float(v[clave])
        _vm = vma_noc_dia.get(int(iso[8:10])) if iso[:7] == mes_key else None
        return v[arb] * _vm if (v.get(arb) is not None and _vm) else None

    hist_p = {p: {str(k)[:10]: _prod_jefe(str(k)[:10], c, a) for k in av_dias}
              for p, c, a in (('VOLTEO', 'vol_dia', 'arb_vol_dia'),
                              ('MADEREO', 'mad_dia', 'arb_mad_dia'))}

    def _meta_d(falta, d, meta_p, hist, proc='PROCESADO'):
        """Meta del día d de un proceso, con lo que le faltaba al empezar ese día."""
        plan_p = meta_p / max(len(ops), 1)
        dias = len([x for x in ops if x >= d]) or 1
        rinden = ((capacidad or {}).get(proc) or {}).get('dias')      # sus máquinas, ese día
        return calc_meta_dia(falta, dias, plan_p, techo_dia(
            hist, _date(anio, mes, d), plan_p, rinden, declarado=proc in ('VOLTEO', 'MADEREO')))

    def _md_td(m3, topada):
        if topada:
            return (f"<td class=tope title='Con tope: lo que rinden sus máquinas en un día bueno. "
                    f"Para llegar a la meta del mes habría que hacer más'>{fmt(m3)}</td>")
        return f"<td>{fmt(m3)}</td>"

    for d in range(1, ult_fila+1):
        es_op = not es_feriado(anio, mes, d)   # se trabaja todos los días
        saldo_previo = saldo        # lo que faltaba al EMPEZAR el día → da la meta de ese día
        saldo_cla_previo = saldo_cla
        prev_p = dict(saldos_p)
        saldo = max(0.0, saldo - real_por_dia.get(d, 0.0))
        if saldo_cla is not None:
            saldo_cla = max(0.0, saldo_cla - real_por_dia.get(d, 0.0))
        _av_d = av_dias.get(f"{mes_key}-{d:02d}") or {}
        # El saldo baja con lo PRODUCIDO. Si el m³ viene nulo (el jefe contó antes de que
        # hubiera VMA), se deriva del conteo con el VMA del NOC de ese día: misma fórmula que
        # la app. Sin esto el saldo no bajaría nunca y la meta día se dispararía sola, que es
        # justo el absurdo que el guard de `dias_con_flujo` existe para evitar.
        ARB_FLUJO = {'VOLTEO': 'arb_vol_dia', 'MADEREO': 'arb_mad_dia'}
        for p, k in flujo.items():
            if p not in saldos_p:
                continue
            _prod = _av_d.get(k)
            if _prod is None:
                _a = _av_d.get(ARB_FLUJO.get(p, ''))
                _v = vma_noc_dia.get(d)
                _prod = _a * _v if (_a is not None and _v) else None
            if _prod is not None:
                saldos_p[p] = max(0.0, saldos_p[p] - float(_prod))
        # Días futuros: fila en blanco (la meta es día a día, no se proyecta hacia adelante).
        jnom, jlado = turno_de(fa, f"{mes_key}-{d:02d}")
        cl_dia = f"l j{jlado}" if jlado else "l"
        ttl = f" title='Turno de {jnom}'" if jnom else ""
        if d > ult_dia and d != amarilla:
            # Día sin notificar ANTES de la amarilla (el NOC viene atrasado o es feriado):
            # fila vacía, con su color de turno.
            filas += (f"<tr><td class='{cl_dia}'{ttl}>{d:02d}</td>"
                      + celdas_vma(d) + "<td class=bl></td>" * 18 + "</tr>")
            continue
        tot_real += real_por_dia.get(d, 0.0)
        tot_tp += sum(v for (dd_, _p), v in tp_dia_proc.items() if dd_ == d)
        real = real_por_dia.get(d)
        # VOLTEO / MADEREO: Real = lo PRODUCIDO ese día (flujo declarado por el jefe), que es lo
        # que significa la columna "Volumen día" del tablero de Arauco. NO el colchón: ese es un
        # nivel y vive en el bloque de buffers, no acá.
        # Nivel del colchón, por si ese día no hay flujo. Ver el comentario de abajo.
        NIVEL = {'VOLTEO': 'volteado', 'MADEREO': 'cancha'}

        def _real_td(valor, meta_dia):
            """Celda Real con el semáforo del día: verde si alcanzó su meta día (95%,
            regla de Arauco), rojo si no. Sin meta día no hay contra qué comparar y va
            neutra — pintar verde algo que no se puede evaluar sería inventar."""
            txt = f"{valor:,.0f}".replace(',', '.')
            if not meta_dia or meta_dia <= 0:
                return f"<td class=nf>{txt}</td>"
            cls = 'ok' if (valor / meta_dia) * 100 >= CUMPL_OK_DIA else 'bajo'
            return f"<td class={cls} title='{valor:,.0f} de {meta_dia:,.0f} m³ = {valor/meta_dia*100:.0f}%'>{txt}</td>"

        # Conteo del jefe por proceso, para poder derivar el m³ acá si el CMMS aún no lo hizo.
        ARB = {'VOLTEO': 'arb_vol_dia', 'MADEREO': 'arb_mad_dia'}

        def celdas_proc(proc, clave):
            m = (metas_p or {}).get(proc)
            prod = _av_d.get(clave)
            # RED DE SEGURIDAD: el jefe CONTÓ pero el m³ viene nulo porque cuando declaró
            # todavía no había VMA publicado para ese día (el pipeline lo sube en la noche).
            # Sin esto el informe diría "rep." —o sea "nadie declaró"— sobre un dato que sí
            # entregó, que es el peor error posible de esta columna. Se deriva con el VMA del
            # NOC de ese día, que es exactamente el mismo factor y la misma fórmula que usa
            # la app; en cuanto el CMMS complete la conversión, los dos números coinciden.
            if prod is None:
                _arb = _av_d.get(ARB.get(proc, ''))
                _vma_d = vma_noc_dia.get(d)
                if _arb is not None and _vma_d:
                    prod = _arb * _vma_d
            if prod is not None:
                real = None  # se arma al final: necesita la meta día para el semáforo
            else:
                # Sin flujo declarado, se muestra el COLCHÓN si el jefe lo informó ese día,
                # en el estilo azul de "guía" y con asterisco: es otro número, no la
                # producción del día, y mezclarlos sin marcarlos es lo que no se puede hacer.
                #
                # Por qué existe esta rama: la columna de flujo nació el 31-07-2026 y TODO el
                # histórico llega en null. Al cambiar esta celda de nivel a flujo, las
                # declaraciones que el jefe ya había hecho —M7 declaró los días 24 y 26 al 29—
                # desaparecieron del PDF y quedaron como "rep.", o sea "nadie declaró". Borrar
                # de la vista un dato que alguien sí entregó es peor que mostrarlo etiquetado.
                niv = _av_d.get(NIVEL.get(proc, ''))
                if niv is not None:
                    real = (f"<td class=gu title='Colchón declarado por el jefe: {niv:,.0f} m³ "
                            f"esperando el proceso siguiente. NO es la producción del día — esa "
                            f"se declara en la app de terreno desde el 31-07.'>{niv:,.0f}*</td>")
                else:
                    real = "<td class=pr>rep.</td>"
            if not m:
                # Sin meta cargada no hay ni saldo ni meta día: no se inventa el denominador,
                # y sin denominador tampoco hay semáforo — la celda va neutra.
                cel = _real_td(prod, None) if real is None else real
                return f"<td class=bl></td><td class=bl></td>{cel}"
            sal = fmt(prev_p.get(proc, m)) if dias_con_flujo else "<span class=pr>—</span>"
            mnum = None              # meta día en número, para el semáforo
            if not es_op:
                mdia = "<td>—</td>"
            elif not dias_con_flujo:
                # SIN NINGUNA declaración en el mes, la meta dinámica se dispara sola: el saldo
                # nunca baja, los días restantes sí, y para fin de mes pide un número absurdo
                # (M1.1 llegaba a 4.721 m³/día). Con cero datos lo honesto es el PLAN LINEAL, y
                # el saldo va en "—" en vez de repetir la meta entera 31 veces como si nada se
                # hubiera hecho. Al primer día declarado, las dos columnas pasan a ser dinámicas.
                mnum = m / max(len(ops), 1)
                mdia = _md_td(mnum, False)
            else:
                # Misma meta día que el procesado (piso en el plan, techo en lo que rinden sus máquinas).
                # Aquí el techo importa el doble: un día SIN DECLARAR no descuenta del saldo, así
                # que la exigencia sube por falta de dato y no solo por atraso.
                _mp = _meta_d(prev_p.get(proc, m), d, m, hist_p[proc], proc)
                mnum = _mp.m3
                mdia = _md_td(mnum, _mp.topada)
            # El semáforo compara contra el NÚMERO, no contra el texto: releer "1,234" cambiando
            # la coma por punto daba 1,234 m³, y toda meta sobre 1.000 salía en verde.
            if real is None:
                real = _real_td(prod, mnum)
            return f"<td>{sal}</td>{mdia}{real}"

        # Conteos del jefe: lo que él OBSERVÓ, no derivado. Vacío = no declaró ese día;
        # un 0 acá sería declarar por él que no volteó, que es otra cosa.
        def _cnt(clave):
            v = _av_d.get(clave)
            return f"<td class=dato>{v:,.0f}</td>".replace(',', '.') if v is not None else "<td class=bl></td>"

        # Shoveleo del día: suma de lo que declararon las shovels de la faena. Sin
        # declaración queda vacío, nunca 0 — un 0 se leería como "no hizo shoveleo".
        _sh_d = sum(x['horas'] for x in (sh_dias or []) if str(x.get('fecha', ''))[:10] == f"{mes_key}-{d:02d}")
        _sh_hay = any(str(x.get('fecha', ''))[:10] == f"{mes_key}-{d:02d}" for x in (sh_dias or []))
        shov = f"<td class=dato>{_sh_d:.1f}</td>".replace('.', ',') if _sh_hay else "<td class=bl></td>"
        vol = (f"{celdas_proc('VOLTEO', 'vol_dia')}{_cnt('arb_vol_dia')}{shov}"
               f"{tp_cell(d,'VOLTEO')}")
        # Carga del skidder = m³ madereados ÷ viajes, los dos del MISMO día y de la misma
        # fuente (lo que declaró el jefe). No se mezcla con el m³ del NOC, que es del
        # procesador: ahí la carga saldría falseada cuando la cancha sube o baja.
        _m3m, _cic = _av_d.get('mad_dia'), _av_d.get('ciclos_dia')
        carga = (f"<td class=dato>{_m3m / _cic:.2f}</td>".replace('.', ',')
                 if _m3m is not None and _cic else "<td class=bl></td>")
        mad = (f"{celdas_proc('MADEREO', 'mad_dia')}{_cnt('arb_mad_dia')}"
               f"{_cnt('ciclos_dia')}{carga}{tp_cell(d,'MADEREO')}")
        # PROCESADO: pre-llenado del NOC.
        # Meta día es DINÁMICA TODOS los días, no solo hoy: es lo que ese día había que trozar para
        # llegar a la meta, dado lo que se llevaba trozado hasta el día ANTERIOR, repartido en
        # los días que quedaban desde ahí. Si un día se produce poco, la meta de los siguientes
        # SUBE; si se produce de más, baja. El plan lineal fijo (meta ÷ días del mes) no servía:
        # no sabe cómo viene el mes.
        pm_ac = fmt(saldo_previo)
        if not es_op:
            pm_di = "<td>—</td>"
        elif d == amarilla and d == ult_dia + 1:
            # Fila amarilla (el día que viene, justo después de lo notificado): muestra el MISMO
            # número que "Meta día p/ llegar" de Producción General: lo que exige de aquí en
            # adelante. Evita dos "metas del día" distintas en la misma hoja.
            pm_di = _md_td(pg['meta_dia_req'], pg['topada'])
        else:
            # Días pasados: lo que ESE día había que trozar, con lo que se llevaba hasta el
            # anterior repartido en los días que quedaban desde ahí.
            _mp = _meta_d(saldo_previo, d, meta_mes, hist_pro)
            pm_di = _md_td(_mp.m3, _mp.topada)
        rr = f"<td class=nf>{fmt(real)}</td>" if real is not None else "<td class=bl></td>"
        pro = f"<td>{pm_ac}</td>{pm_di}{rr}{tp_cell(d,'PROCESADO')}"
        # CLASIFICADO: lo hace la GM (excavadora) sobre lo que trozó el PM. Si NO está en pana
        # clasifica TODA la madera del procesador → su Real Día es el mismo m³ del NOC.
        # Cuando la GM se empana el PM sigue trozando y queda madera sin clasificar: ese
        # pendiente lo informa el jefe en el CMMS (aún por capturar) y ahí habrá que restarlo.
        # Con meta propia cargada, el clasificado lleva SU saldo y SU meta día; si no, repite las
        # del procesado (es el comportamiento que había, y sigue siendo cierto: clasifica lo mismo
        # que se trozó — lo único que cambia es contra qué meta se mide).
        if saldo_cla_previo is not None:
            c_ac = fmt(saldo_cla_previo)
            if not es_op:
                c_di = "—"
            elif d == amarilla and d == ult_dia + 1:
                # MISMO criterio que el procesado en la fila amarilla: lo que falta DESPUÉS de hoy,
                # repartido en los días restantes de `kpis.json`. Sin esto los dos procesos
                # mostraban metas distintas en columnas pegadas (30-07: procesado 2.065 contra
                # clasificado 1.112) — el procesado contaba los días desde HOY y el clasificado
                # desde la fila. Dos "meta del día" en la misma hoja es el error que este
                # informe viene corrigiendo desde el principio.
                c_di = fmt(max(max(0.0, saldo_cla) / max(int(pg['dias_rest']), 1),
                               meta_cla / max(len(ops), 1)))  # piso en el plan
            else:
                dias_desde_d = len([x for x in ops if x >= d]) or 1
                c_di = fmt(max(max(0.0, saldo_cla_previo) / dias_desde_d,
                               meta_cla / max(len(ops), 1)))  # piso en el plan
        else:
            c_ac, c_di = pm_ac, pm_di
        cla = tp_cell(d, 'CLASIFICADO')
        cl_hoy = " class=hoy" if d == amarilla else ""
        # Bloque de turno en la celda del DÍA (no en la fila): la fila lleva celdas verdes,
        # rojas, azules y la barra amarilla de HOY, y un fondo encima las arruinaría todas.
        # Pintando solo el día queda una banda a la izquierda que muestra los bloques de 7 días
        # de un jefe y 7 del otro — y con eso se puede leer el mes por turno, no por faena.
        filas += (f"<tr{cl_hoy}><td class='{cl_dia}'{ttl}>{d:02d}</td>"
                  f"{celdas_vma(d)}{vol}{mad}{pro}{cla}</tr>")
    # Fila de TOTALES del mes al pie (lo que el tablero de Arauco cierra abajo).
    # Hasta el 2026-09-09 cerraba SOLO el procesado y dejaba 13 celdas en blanco: el acumulado
    # de volteo y madereo no aparecía en ninguna parte del informe y había que sumar la columna
    # a mano. La fila y las columnas ya existían — llenarlas no cuesta un milímetro de ancho.
    def _tot(v, dias, dec=0):
        """Celda de total con los días que la respaldan. Sin dato → en blanco, no cero."""
        if v is None:
            return "<td class=bl></td>"
        return (f"<td class=nf title='{dias} día(s) declarado(s) por el jefe'>"
                f"{v:,.{dec}f}</td>").replace(',', 'X').replace('.', ',').replace('X', '.')

    def _tp_proc(proc):
        h = sum(v for (_d, _p), v in tp_dia_proc.items() if _p == proc)
        return f"<td class=tp>{h:g}</td>" if h else "<td class=bl></td>"

    # Carga del mes = m³ ÷ ciclos (razón de totales, no promedio de razones — misma regla que
    # el resto del informe).
    _carga_t = (m3_mad_mes / cic_jefe_mes) if (m3_mad_mes and cic_jefe_mes) else None
    _shov_td = f"<td class=nf>{sh['horas']:g}</td>" if sh else "<td class=bl></td>"
    tot_row = (f"<tr class=tot><td class=l><b>TOTAL</b></td>"
               f"<td class=bl></td><td class=bl></td>"
               # VOLTEO: Saldo, Meta día, Real, Árb, Shov, T.P
               f"<td class=bl></td><td class=bl></td>{_tot(m3_vol_mes, dias_vol_mes)}"
               f"{_tot(arb_vol_t, dias_arb_vol)}"
               f"{_shov_td}"
               f"{_tp_proc('VOLTEO')}"
               # MADEREO: Saldo, Meta día, Real, Árb, Viajes, Carga, T.P
               f"<td class=bl></td><td class=bl></td>{_tot(m3_mad_mes, dias_mad_mes)}"
               f"{_tot(arb_mad_t, dias_arb_mad)}{_tot(cic_jefe_mes, dias_cic)}"
               f"{_tot(_carga_t, dias_mad_mes, 2)}{_tp_proc('MADEREO')}"
               # PROCESADO: Saldo, Meta día, Real, T.P  ·  CLASIFICADO: T.P
               f"<td></td><td></td><td class=nf>{fmt(tot_real)}</td>{_tp_proc('PROCESADO')}"
               f"{_tp_proc('CLASIFICADO')}</tr>")
    # Leyenda de los dos turnos. Con los NOMBRES: un color sin nombre obliga a adivinar, y el
    # sentido de esto es poder decir "este bloque es de fulano".
    jefes = []
    for lado in ('A', 'B'):
        nom = next((turno_de(fa, f"{mes_key}-{dd:02d}")[0] for dd in range(1, n_mes + 1)
                    if turno_de(fa, f"{mes_key}-{dd:02d}")[1] == lado), None)
        if nom:
            jefes.append(f"<i style='background:{'#e3ecf5' if lado=='A' else '#f7efe2'};"
                         f"border-left:3px solid {'#4a7ba7' if lado=='A' else '#b9863e'}'></i>{nom}")
    ley_turnos = (f"<div class=leyj>Turnos 7×7 en la columna del día:{''.join(jefes)}</div>"
                  if len(jefes) == 2 else "")
    # ── PRODUCCIÓN GENERAL: UNA FILA POR PROCESO (2026-09-09) ─────────────────────────
    # Era una tira de 7 celdas que hablaba SOLO del procesado. Es el bloque que Óscar tiene
    # arriba de cada una de sus 4 hojas, así que para volteo, madereo y clasificado lo rehacía
    # a mano en Excel. Se GENERALIZA el bloque que ya estaba en vez de agregar uno nuevo: la
    # hoja 1 ya se desborda y un bloque más la empujaría otra página.
    #
    # ⚠ El procesado conserva su avance y su proyección de kpis.json (pg), NO se recalculan:
    # es lo que hace que el informe CALCE con la pestaña KPIs. El clasificado sigue al
    # procesado (si la GM no está en pana clasifica todo lo que trozó el PM).
    #
    # REJA DE COBERTURA. Volteo y madereo se apoyan en lo que declara el jefe, y hoy 5 de 8
    # faenas declaran pocos días o ninguno:
    #   · el CUMPLIMIENTO se mide contra el plan DE LOS DÍAS DECLARADOS, así que es correcto
    #     con cualquier cobertura: dice "en los días que sabemos, cumplió X%".
    #   · la PROYECCIÓN extrapola ese ritmo al mes entero, y con 2 días declarados de 9 es
    #     basura. Bajo COB_MIN se calla y en su lugar va la cobertura.
    # Un porcentaje incompleto en un tablero que lee el cliente se lee como desempeño, y ese
    # es el error caro: el mismo motivo por el que un día sin declarar no descuenta del saldo.
    COB_MIN = 0.70
    op_hasta = max(int(pg['op_hasta']), 1)
    n_op_mes = max(len(ops), 1)

    tp_proc_h = {}
    for _t in tp_proc_list:
        tp_proc_h[_t['proceso']] = tp_proc_h.get(_t['proceso'], 0) + _t['horas']

    def _tp_td(proc):
        h = tp_proc_h.get(proc)
        return f"<td class=tp>{h:g}</td>" if h else "<td class=bl></td>"

    def fila_pg(nombre, meta, real, dias, proy=None, cumpl_pg=None, plan_pg=None):
        if not meta:
            return (f"<tr><td class=l>{nombre}</td><td class=gu colspan=5>"
                    f"sin meta cargada en CONFIGURACIÓN</td>{_tp_td(nombre.upper())}</tr>")
        if real is None:
            return (f"<tr><td class=l>{nombre}</td><td>{fmt(meta)}</td>"
                    f"<td class=pr colspan=4>el jefe no ha declarado producción este mes</td>"
                    f"{_tp_td(nombre.upper())}</tr>")
        plan = plan_pg if plan_pg is not None else (meta / n_op_mes * dias)
        c = (real / plan * 100) if plan else None
        c = cumpl_pg if cumpl_pg is not None else c
        col = '#1E8449' if (c is not None and c >= CUMPL_OK) else '#943126'
        cob = dias / op_hasta
        if proy is not None:
            pr = f"<td class=nf>{fmt(proy)}</td>"
        elif cob >= COB_MIN:
            pr = f"<td class=nf>{fmt(real / dias * n_op_mes)}</td>"
        else:
            pr = (f"<td class=pr title='Se necesitan {COB_MIN*100:.0f}% de los días declarados "
                  f"para proyectar'>{dias} de {op_hasta} días</td>")
        return (f"<tr><td class=l>{nombre}</td><td>{fmt(meta)}</td><td>{fmt(plan)}</td>"
                f"<td class=nf>{fmt(real)}</td>"
                f"<td style='color:{col};font-weight:700'>{c:.0f}%</td>{pr}"
                f"{_tp_td(nombre.upper())}</tr>")

    mp = metas_p or {}
    pgen = (
        "<table class=pgen><tr><th class=l>Proceso</th><th>Meta mes<br>[m³]</th>"
        "<th title='La meta repartida en los días que respaldan la columna Real'>"
        "Plan a la fecha<br>[m³]</th><th>Real<br>[m³]</th><th>Cumpl.</th>"
        "<th>Proyección<br>mes [m³]</th>"
        "<th title='Tiempo perdido del mes declarado en el pre-uso'>T.P<br>[hrs]</th></tr>"
        + fila_pg("Volteo", mp.get('VOLTEO'), m3_vol_mes, dias_vol_mes,
                  proy=(m3_vol_mes if cerrada else None))
        + fila_pg("Madereo", mp.get('MADEREO'), m3_mad_mes, dias_mad_mes,
                  proy=(m3_mad_mes if cerrada else None))
        + fila_pg("Procesado", pg['meta_mes'], pg['avance_real'], op_hasta,
                  proy=pg['proy'], cumpl_pg=pg['cumpl'], plan_pg=pg['avance_plan'])
        + fila_pg("Clasificado", mp.get('CLASIFICADO'), pg['avance_real'], op_hasta,
                  plan_pg=(mp.get('CLASIFICADO') or 0) / n_op_mes * op_hasta,
                  proy=(pg['proy'] if mp.get('CLASIFICADO') else None))
        + "</table>"
        # Las dos cifras del procesado que el jefe usa a diario y que no son por proceso.
        + (f"<div class=q><b>Faena cerrada</b>: último día trabajado el {ult_dia:02d}-{mes:02d}. "
           f"No se proyectan más días: la proyección del mes es lo producido.</div>" if cerrada else
           nota_meta_dia(pg))
        + (f"<div class=cob><b>Volteo y madereo</b>: el NOC no los mide, su Real son los días "
           f"que declaró el jefe ({dias_vol_mes} y {dias_mad_mes} de {op_hasta}). El "
           f"<b>Cumplimiento</b> va contra el plan de ESOS días; la <b>Proyección</b> se calla "
           f"bajo {COB_MIN*100:.0f}% de cobertura.</div>" if (dias_vol_mes or dias_mad_mes) else ""))

    diaria = (f"<table class=diaria>{head1}{head2}{filas}{tot_row}</table>" + ley_turnos
              + nota_meta_procesos(metas_p, dias_con_flujo))

    # ── PRODUCTIVIDAD por proceso (Plan guía vs Real NOC + horómetro del pre-uso) ──
    # Uso Real y Rend Real salen del HORÓMETRO DEL PRE-USO (ver horas_preuso). Donde no hay
    # pre-uso con tramo de un día la celda sigue diciendo "rep." — no se reconstruye nada.
    def uso_cell(proc):
        """HORAS trabajadas por equipo-día, no el porcentaje: es lo que el jefe copia a la
        pizarra de Arauco (ahí el casillero se llena con horas, ej. 11 plan / 10,4 real).
        El semáforo mantiene el criterio del 90% de la jornada, pero el número que se ve
        son las horas."""
        a = hp.get(proc)
        if not a or a['uso'] is None or not a['eq_dia']:
            return "<td class=pr>rep.</td>"
        hdia = a['horas'] / a['eq_dia']          # horas por equipo-día (comparable con la jornada)
        u = a['uso']
        col = '#1E8449' if u >= USO*100 else ('#B9770E' if u >= 60 else '#943126')
        extra = ' · sobre la jornada: el equipo trabajó doble turno' if hdia > HDISP * 1.3 else ''
        return (f"<td class=nf style='color:{col}' title='{a['horas']:g} h en {a['turnos']} "
                f"turno(s) de pre-uso · {u:.0f}% de la jornada de {HDISP} h{extra}'>{hdia:.1f}</td>")

    def rend_cell(proc, fallback=None):
        a = hp.get(proc)
        if a and a['rend'] is not None:
            return (f"<td class=nf title='m³ del NOC ÷ horas de pre-uso · "
                    f"{a['rend_dias']} día(s) con el proceso completo'>{a['rend']:.1f}</td>")
        if fallback is not None:
            return f"<td class=nf>{fallback:.1f}</td>"
        return "<td class=pr>rep.</td>"

    # Formato de la PIZARRA de Arauco (gerencia 2026-07-26): un bloque por proceso con SOLO los
    # factores que le aplican, en vez de una matriz con guiones. Carga y Ritmo existen únicamente
    # en madereo — el NOC solo entrega ciclos del equipo que reporta el folio —, así que en la
    # pizarra esas filas no están en los otros procesos y acá tampoco.
    # COLUMNA "HABITUAL" RETIRADA (2026-09-09). Estaba llena en 24 de 136 celdas (18%) y
    # SOLO en madereo: volteo, procesado y clasificado la tenían 100% vacía en las 8 faenas.
    # Además era el p75 de LA FLOTA en el cruce tecnología × especie × tramo de VMA —no de esta
    # faena, como decía el pie—, y sentada justo al lado del Plan se leía como una segunda meta:
    # exactamente la confusión que gerencia mandó arreglar el 2026-07-30 cuando ese p75 ERA el
    # plan. Sin ella la tabla queda con las MISMAS 4 columnas de la planilla de Arauco
    # (Factores · Plan · Real · % cumplimiento), que es el formato que el cliente lee.
    # La referencia de flota no se pierde: sigue en la Guía VMA de la hoja 2, por tramo y llena.
    def bloque(titulo, filas):
        fs = "".join(f"<tr><td class=l>{lab}</td>{plan}{real}{cum}</tr>"
                     for lab, plan, real, cum in filas)
        return (f"<div><table class=prod><tr><th class=proc colspan=4>{titulo}</th></tr>"
                f"<tr><th class=l>Factores</th>"
                f"<th title='Referencia de Arauco para esta tecnología y especie'>Plan</th>"
                f"<th>Real</th><th>Cumpl.</th></tr>{fs}</table></div>")

    gu  = lambda v: f"<td class=gu>{v}</td>"
    vac = "<td>—</td>"
    nada = "<td></td>"
    hplan = gu(f"{HDISP:g}")

    # Umbral del cumplimiento: 95%, BINARIO. Es la regla que Arauco fijó por escrito al
    # entregar el piloto del tablero de gestión integrado: "bajo 95% se marcará de color
    # rojo entregando una alerta para realizar gestión; sobre el 95% no requiere gestión,
    # se marcará de color verde". Sin ámbar: para el cliente o requiere gestión o no.
    #
    # Antes acá había 90/60 (verde/ámbar/rojo), que es el semáforo del DASHBOARD DE COSECHA
    # — otra métrica y otra decisión de gerencia, que NO se toca. Con 90 una faena al 92%
    # le salía verde a nuestro jefe y roja al cliente: le decíamos "vas bien" justo donde
    # Arauco pide gestionar.

    def cumpl(real, plan):
        """Columna '% cumplimiento' del tablero de Arauco (Real ÷ Plan). Sin plan o sin real
        queda vacía: el porcentaje contra un número que no existe no informa nada."""
        try:
            if not plan or real is None or real != real:
                return nada
            p = real / plan * 100
        except Exception:
            return nada
        col = '#1E8449' if p >= CUMPL_OK else '#943126'
        return f"<td style='color:{col};font-weight:600'>{p:.0f}%</td>"

    # Referencia de Arauco para ESTA faena. Solo aplica a MADEREO: el NOC únicamente entrega
    # ciclos del equipo que reporta el folio, así que carga y ritmo no están medidos en los
    # otros procesos — y en la pizarra de Arauco tampoco aparecen ahí.
    dsp_vol = desplazamiento(wia, fa, 'HM')   # shovel
    dsp_mad = desplazamiento(wia, fa, 'SG')   # skidder
    ref = ref_arauco(tec, especie_cod)
    r_ritmo, r_carga, r_rend = ref if ref else (None, None, None)
    ra = lambda v, d=2: gu(f"{v:.{d}f}") if v else vac

    # ── PLAN DE RENDIMIENTO POR PROCESO (2026-09-09) ──────────────────────────────────
    # Hasta hoy la columna Cumpl. solo se llenaba en MADEREO. El "Plan" salía de la tabla
    # referencial de Arauco, que únicamente publica ritmo y carga para las tecnologías de
    # madereo (torre / skidder / forwarder / clambunk); volteo, procesado y clasificado
    # quedaban con Plan "—" y por lo tanto SIN cumplimiento. Ese es el "no calcula" que
    # reporta el cliente, que termina rehaciendo la celda a mano en su propia planilla.
    #
    # El plan que usa la planilla de Arauco es la META del proceso repartida en la jornada:
    # meta mensual ÷ días operables ÷ 10,5 h. No pide ningún dato nuevo de terreno — las
    # cuatro metas ya están cargadas en la hoja CONFIGURACIÓN (E + I/J/K). Sin meta cargada
    # la celda se queda vacía: no se inventa el denominador.
    #
    # MADEREO conserva su Plan actual (la referencia de tecnología de Arauco, 8 ciclo/hr ×
    # 5,2 m³/ciclo). Es una referencia más específica que la meta y ya estaba acordada; si
    # se quiere unificar el criterio con los otros tres, se cambia acá y en nota_ref.
    def plan_rend_meta(proc):
        m = (metas_p or {}).get(proc)
        return (float(m) / max(len(ops), 1) / HDISP) if m else None

    plan_td = lambda v: gu(f"{v:.1f}") if v else vac

    def cumpl_uso(proc):
        """Columna Cumpl. de la fila HORAS = el Factor Uso de Arauco (horas reales ÷ jornada).
        Va contra SU propio objetivo —el 90% de la jornada— y no contra el 95% binario del
        volumen: son dos exigencias distintas de Arauco, y medir una con el umbral de la otra
        pinta de rojo un uso que el cliente da por bueno. Hasta hoy este % existía solo en el
        tooltip, o sea no existía en la hoja impresa, que es donde se llena la pizarra."""
        a = hp.get(proc)
        if not a or a.get('uso') is None:
            return nada
        u = a['uso']
        col = '#1E8449' if u >= USO * 100 else '#943126'
        return f"<td style='color:{col};font-weight:600'>{u:.0f}%</td>"

    pl_vol, pl_pro, pl_cla = (plan_rend_meta('VOLTEO'), plan_rend_meta('PROCESADO'),
                              plan_rend_meta('CLASIFICADO'))
    r_vol, h_vol, nd_vol = rend_declarado(hp, av_dias, vma_noc_dia, mes_key,
                                          'VOLTEO', 'vol_dia', 'arb_vol_dia')
    td_rend_vol = (f"<td class=nf title='m³ volteados declarados por el jefe ÷ {h_vol:g} h de "
                   f"pre-uso · {nd_vol} día(s) con volteo declarado y medido completo'>"
                   f"{r_vol:.1f}</td>") if r_vol else "<td class=pr>rep.</td>"
    rr_pro = (hp.get('PROCESADO') or {}).get('rend')
    rr_cla = (hp.get('CLASIFICADO') or {}).get('rend')

    # ── Lo que el JEFE contó este mes (árboles y viajes) ──
    # Desde 2026-08-05 el jefe declara CONTEOS en /t/avance en vez de estimar m³. Se suman los
    # días declarados del mes; los días sin declarar NO se cuentan como 0 (mentiría el total
    # hacia abajo, que es el error caro — misma regla que el saldo).
    arb_vol_mes, arb_mad_mes = arb_vol_t, arb_mad_t

    # ── PLAN DE ÁRBOLES (2026-09-09) ──────────────────────────────────────────────────
    # Es la casilla de conteo que Arauco pide y la única fila de la tabla que el jefe puede
    # verificar SIN calcular nada: él cuenta árboles, no m³. La meta del proceso está en m³,
    # así que se convierte con el VMA del mes (m³ del NOC ÷ árboles del NOC).
    #
    # Se compara sobre EL MISMO PERÍODO que el real: el conteo del jefe suma solo los días que
    # declaró, así que el plan se reparte en esos mismos días. Un plan del mes entero contra un
    # real de 7 días daría un cumplimiento inventado hacia abajo — el error caro de esta tabla,
    # el mismo que ya se evita en el saldo y en el total de la columna.
    plan_arb = lambda proc, dias: plan_arboles((metas_p or {}).get(proc), len(ops), dias, vma_mes)

    def celda_plan_arb(v, dias):
        if not v:
            return vac
        return (f"<td class=gu title='meta del proceso repartida en los {dias} día(s) que el "
                f"jefe declaró, convertida a árboles con el VMA del mes "
                f"({vma_mes:.3f} m³/árbol)'>{v:,.0f}</td>").replace(',', '.')

    pa_vol, pa_mad = plan_arb('VOLTEO', dias_arb_vol), plan_arb('MADEREO', dias_arb_mad)

    def celda_conteo(total, dias):
        """Conteo del mes con los días que lo respaldan en el tooltip. Sin declarar → 'rep.'"""
        if total is None:
            return "<td class=pr>rep.</td>"
        return (f"<td class=nf title='{dias} día(s) declarado(s) por el jefe'>"
                f"{total:,.0f}</td>".replace(',', '.'))

    # Los ciclos del NOC del mes, para poner los dos números lado a lado. Los del NOC los
    # declara Millalemu y vienen mal (M1.4 sistemático por turno, M7 un dedazo de 381
    # ciclos/hr): tener las dos fuentes juntas es lo que hace visible la discrepancia en vez
    # de que envenene Carga y Ritmo en silencio.
    cic_noc_mes = pp.get('ciclos_noc') if pp else None

    def celda_ciclos_noc():
        if not cic_noc_mes:
            return vac
        return f"<td>{cic_noc_mes:,.0f}</td>".replace(',', '.')

    def celda_brecha_ciclos():
        """% que el conteo del jefe representa del que Millalemu declaró al NOC."""
        if not cic_noc_mes or not cic_jefe_mes:
            return nada
        p = 100.0 * cic_jefe_mes / cic_noc_mes
        # Verde si las dos fuentes se parecen (±15%); si no, hay que mirar quién cuenta qué.
        col = '#1E8449' if 85 <= p <= 115 else '#943126'
        return f"<td style='color:{col};font-weight:600'>{p:.0f}%</td>"

    prodv = (
        "<div class=two>"
        + bloque("VOLTEO", [
            ("Horas [hrs]", hplan, uso_cell('VOLTEO'), cumpl_uso('VOLTEO')),
            ("Rendimiento [m³/hr]", plan_td(pl_vol), td_rend_vol,
             cumpl(r_vol, pl_vol)),
            # Árboles volteados del mes, contados por el jefe. Es el dato que Arauco pide en su
            # hoja de Volteo y que ninguna fuente propia tenía: el feller no firma folio en el
            # NOC (solo aparecen SKIDDER, GRAPPLE, TORRE500 y FORWINCH), así que sin este
            # conteo la casilla se llenaba a mano o se dejaba en blanco.
            ("Árboles volteados [n°]", celda_plan_arb(pa_vol, dias_arb_vol),
             celda_conteo(arb_vol_mes, dias_arb_vol), cumpl(arb_vol_mes, pa_vol)),
            # Shoveleo: va en VOLTEO porque es donde lo lleva Arauco en su planilla, y porque
            # la shovel trabaja para el volteo. Plan queda en "—": Arauco NO publica una
            # referencia de shoveleo (lo verifiqué en las 4 hojas de su libro), y poner una
            # inventada sería peor que no tenerla.
            ("Shoveleo [hrs/día]", vac,
             (f"<td class=nf title='{sh['horas']:g} h en {sh['dias']} día(s) declarados'>"
              f"{sh['h_dia']:.1f}</td>") if sh else "<td class=pr>rep.</td>", nada),
            ("Shoveleo [% turno]", vac,
             (f"<td class=nf>{sh['pct']:.0f}%</td>" if (sh and sh['pct'] is not None)
              else "<td class=pr>rep.</td>"), nada),
            # Desplazamiento del GPS. Plan en "—": Arauco no publica referencia de distancia
            # en ninguna de las 4 hojas de su libro, y una inventada sería peor que ninguna.
            ("Desplaz. shovel [km/día]", vac, celda_km(dsp_vol), nada)])
        + bloque("MADEREO", [
            ("Horas [hrs]", hplan, uso_cell('MADEREO'), cumpl_uso('MADEREO')),
            ("Rendimiento [m³/hr]", ra(r_rend, 1),
             f"<td class=nf>{pp['real_rend']:.1f}</td>", cumpl(pp['real_rend'], r_rend)),
            ("Carga [m³/ciclo]", ra(r_carga),
             f"<td class=nf>{pp['real_carga']:.2f}</td>", cumpl(pp['real_carga'], r_carga)),
            ("Ritmo [ciclo/hr]", ra(r_ritmo),
             f"<td class=nf>{pp['real_ritmo']:.2f}</td>", cumpl(pp['real_ritmo'], r_ritmo)),
            # Los VIAJES, con las DOS fuentes lado a lado: la columna de referencia trae los
            # del NOC (los declara Millalemu y vienen mal — M1.4 tiene diferencia sistemática
            # por turno y M7 tuvo un día en 381 ciclos/hr) y la de real trae los que contó el
            # jefe. El % compara una contra otra: si se separan, alguien cuenta otra cosa.
            ("Viajes [n°]", celda_ciclos_noc(),
             celda_conteo(cic_jefe_mes, dias_cic), celda_brecha_ciclos()),
            ("Árboles madereados [n°]", celda_plan_arb(pa_mad, dias_arb_mad),
             celda_conteo(arb_mad_mes, dias_arb_mad), cumpl(arb_mad_mes, pa_mad)),
            ("Desplaz. skidder apoyo [km/día]" if str(tec).upper() == 'TORRE' else "Desplaz. skidder [km/día]", vac, celda_km(dsp_mad), nada)])
        + "</div><div class=two>"
        + bloque("PROCESADO", [
            ("Horas [hrs]", hplan, uso_cell('PROCESADO'), cumpl_uso('PROCESADO')),
            ("Rendimiento [m³/hr]", plan_td(pl_pro),
             rend_cell('PROCESADO'), cumpl(rr_pro, pl_pro))])
        + bloque("CLASIFICADO", [
            ("Horas [hrs]", hplan, uso_cell('CLASIFICADO'), cumpl_uso('CLASIFICADO')),
            ("Rendimiento [m³/hr]", plan_td(pl_cla),
             rend_cell('CLASIFICADO'), cumpl(rr_cla, pl_cla))])
        + "</div>"
        + nota_planes(ref, tec, especie_cod, metas_p, len(ops), sh, dsp_vol, dsp_mad)
        + nota_respaldo(hp, sh, pp)
        + aviso_colchon(av_dias, mes_key, m3_tramo,
                        bool(pp) and pp.get('real_carga') is not None, tramos))

    # ── GUÍA DE PRODUCTIVIDAD integrada ──
    ritmo = cap
    if ritmo:
        # ── COLCHÓN COMO TABLA (2026-09-09) ───────────────────────────────────────────
        # Eran 7 líneas de prosa —31,9 mm medidos— para tres pares de números. Es una tabla:
        # cada colchón tiene nivel declarado, días de cobertura, objetivo, nivel calculado y
        # diferencia. En prosa había que leer la frase entera para encontrar un número; en
        # tabla se escanea la columna. Y el objetivo viaja pegado a su fila, no repetido.
        av = (cmms or {}).get('avance', {}).get(FAENA_ID.get(fa))
        der = colchon_derivado(av_dias, real_por_dia, mes_key, ritmo, tramos) if av else None
        nota_pred = aviso_predio_nuevo(tramos, ritmo)

        def _fila(nombre, m3, obj, calc, invertido=False):
            """Una fila de colchón. `invertido` es el pendiente de clasificado: es DEUDA, no
            colchón — menos es mejor, así que el semáforo va al revés."""
            if m3 is None:
                return ""
            d = m3 / ritmo if ritmo else 0
            if invertido:
                col = '#1E8449' if d <= obj else ('#B9770E' if d <= obj * 2 else '#943126')
                obj_td = f"≤ {obj:g} días"
            else:
                col = '#1E8449' if d >= obj else ('#B9770E' if d >= obj * .6 else '#943126')
                obj_td = f"≥ {obj:g} días = {ritmo*obj:,.0f}"
            if calc is None:
                cal_td, dif_td = "<td class=bl></td>", "<td class=bl></td>"
            else:
                dif = m3 - calc
                # Tolerancia 20% del nivel declarado (piso 50 m³): son conteos de terreno, no
                # contabilidad. Se marca solo cuando la brecha ya no la explica el redondeo.
                cd = '#943126' if abs(dif) > max(50.0, abs(m3) * 0.20) else '#555'
                # Calculado NEGATIVO se muestra tal cual: es la señal de que el NOC trozó más de
                # lo que el jefe declaró madereado. Recortarlo a 0 dejaba "0 · 0 · +59", una
                # resta que no cuadra a la vista.
                cal_td = f"<td>{calc:,.0f}</td>"
                dif_td = (f"<td style='color:{cd};font-weight:700'>"
                          f"{'+' if dif > 0 else ''}{dif:,.0f}</td>")
            return (f"<tr><td class=l>{nombre}</td>"
                    f"<td class=nf>{m3:,.0f}</td>"
                    f"<td style='color:{col};font-weight:700'>{d:.1f}</td>"
                    f"<td class=gu>{obj_td}</td>{cal_td}{dif_td}</tr>")

        filas_col = ""
        if av:
            filas_col = (_fila('Volteado', av.get('volteado'), 3, (der or {}).get('volteado'))
                         + _fila('En cancha', av.get('cancha'), 2, (der or {}).get('cancha'))
                         + _fila('Sin clasificar', av.get('sin_clasificar'), 0.5, None, True))
        if filas_col:
            pie = []
            if der and der.get('usados'):
                pie.append(f"calculado = {der['usados']} día(s) de flujo"
                           + (f" desde el {der['desde']} (predio {der['predio']} nuevo)"
                              if der.get('desde') else "")
                           + "; la cancha descuenta el trozado del NOC")
            if der and der.get('reinicio'):
                pie.append(f"la cuenta se reinició el {der['reinicio']} al entrar al predio "
                           f"{der['predio']}: aún no hay dos días declarados para comparar")
            # El "una diferencia grande no dice cuál fuente está mal, hay que mirarlo en
            # terreno" se retiró de la hoja: es el razonamiento de por qué existe la columna
            # Dif., y eso se lee una vez. La columna ya viene en rojo cuando se pasa de la
            # tolerancia, que es la señal accionable.
            objetivos = (
                f"Ritmo del procesador: <b>{ritmo:.0f} m³/día</b> · colchón al "
                f"{str(av['fecha'])[8:10]}-{str(av['fecha'])[5:7]}.{nota_pred}"
                "<table class=colch><tr><th class=l>Colchón</th><th>Declarado<br>[m³]</th>"
                "<th>Días</th><th>Objetivo</th><th>Calculado<br>[m³]</th><th>Dif.</th></tr>"
                + filas_col + "</table>"
                # .capitalize() NO: baja las mayúsculas del RESTO de la frase y dejaba
                # "el trozado del noc". Solo se sube la primera letra.
                f"<div class=q>{(lambda t: t[:1].upper() + t[1:])(' · '.join(pie))}.</div>"
                + cruce_clasificado(av, tp_faena, hp))
        else:
            objetivos = (f"Ritmo del procesador: <b>{ritmo:.0f} m³/día</b>. Objetivos: volteo "
                         f"≥ 3 días = <b>{ritmo*3:,.0f} m³</b> · madereo ≥ 2 días = "
                         f"<b>{ritmo*2:,.0f} m³</b>. El jefe aún no declara el colchón."
                         + nota_pred)
    else:
        objetivos = "Ritmo del procesador: sin capacidad cargada (sin dato de trozado del mes)."
    guia = guia_tabla(tec, especie_cod, cell, teo, vma_mes)
    if str(tec).upper() == 'TORRE':
        _l_html, _l_alerta = lineas_torre(fa, cmms, especie_cod, _hoy.strftime('%Y-%m-%d'))
        objetivos += _l_html
        if _l_alerta:
            ALERTAS_LINEAS.append(_l_alerta)
    guia_block = f"<div class=guia>{objetivos}</div>"

    # ── Stock en Bosque + Cumplimiento Acta (ambos del BN del NOC, ver cargar_bn) ──
    # Control Calidad se retiró: era una tabla vacía para llenar a mano y el informe ya no se
    # completa en papel (gerencia 2026-07-25).
    bn_fa = (bn or {}).get(fa, [])
    # Tres columnas: guía VMA + stock + acta. A ancho completo la guía empujaba el informe a
    # una página extra que quedaba casi vacía.
    otros = (
        "<div class=two>"
        f"<div><h2>Guía VMA · {ESPN.get(especie_cod, especie_cod)}</h2>{guia}</div>"
        f"<div><h2>Stock en Bosque</h2>{tabla_stock(bn_fa, ult)}</div>"
        f"<div><h2>Cumplimiento Acta</h2>{tabla_acta(bn_fa)}</div>"
        "</div>")

    return f"""<div class="sheet faena" data-faena="{fa}">
<header>{'<img src="'+LOGO+'">' if LOGO else ''}<div>
<h1>Tablero de Gestión Diaria de Faena · {NOMBRE.get(fa, fa)}</h1>
<div class=sub>{MESES[mes]} {anio} · Predio {predio} · {especie} · NOC + CMMS · <b>informe de gestión diaria</b></div>
</div></header>
<h2>Información General</h2>{ig}
<h2>Producción General</h2>{pgen}
<h2>Productividad según el VMA del bosque</h2>{guia_block}{prodv}
{cumpl_block}
<div class=foot>Hoja 1 de 2 · GESTIÓN. El registro del mes día por día va en la hoja siguiente.</div>
</div>
<div class="sheet faena registro" data-faena="{fa}">
<header>{'<img src="'+LOGO+'">' if LOGO else ''}<div>
<h1>Registro del mes · {NOMBRE.get(fa, fa)}</h1>
<div class=sub>{MESES[mes]} {anio} · Predio {predio} · {especie} · hoja 2 de 2</div>
</div></header>
<h2>Producción — tabla diaria por proceso</h2>{diaria}
<h2>Tiempos perdidos del mes</h2>{tp_acum}{tp_detalle}
<div class=foot>Verde claro = hay dato · <b>verde fuerte con barra</b> = ese día alcanzó su meta día (95%, regla de Arauco) · <b>rojo</b> = no la alcanzó · <i>rep.</i> = lo declara el jefe en el CMMS · <b>T.P</b> = horas del proceso completo (horas de las máquinas ÷ n° de máquinas del proceso; tope = jornada) · <b>✓</b> en T.P = hubo pre-uso y NO se declaró tiempo perdido (turno limpio); <b>s/p</b> = sin pre-uso, no se sabe · <b>*</b> = colchón declarado por el jefe, no producción del día · <b>fila amarilla</b> = el día que viene (el primero sin notificar): trae el mínimo de m³ de cada proceso. <b>Saldo</b> = lo que falta para la meta. <b>Meta día</b> = lo que falta ÷ los días que quedan, nunca menos que el plan (meta del mes ÷ días operables) ni más que lo que rinden sus máquinas en un día bueno (m³/h de pre-uso en ese VMA × sus horas; sin datos de alguna, los mejores días de la faena); <i>en cursiva</i> = actuó ese tope: la meta del mes pedía más.</div>
{otros}
</div>"""


# Faena (código NOC) → faena_id del CMMS (nodos_activos.parentId / avance_faena.faena_id).
FAENA_ID = {'M1.1':'faena-m1-1','M1.2':'faena-m1-2','M1.3':'faena-m1-3','M1.4':'faena-m1-4',
            'M5':'faena-m5','M7':'faena-m7','M9':'faena-m9','M11':'faena-m11','M17':'faena-m17'}

def datos_cmms():
    """Trae del CMMS (Supabase) lo que el NOC no sabe y el terreno declara, vía RPC de solo
    lectura con la CLAVE PÚBLICA (anon) — no necesita service-role ni expone las tablas:
      · informe_avance_dias() → volteado/cancha por faena y DÍA (jefe) → columnas VOLTEO/MADEREO
        y el último día → BUFFERS (colchón).
      · informe_tp_faena()    → tiempos perdidos del preuso por faena/día/proceso/causa → T.P.
      · informe_horas_faena() → horas trabajadas (Δ horómetro entre pre-usos de días seguidos)
        por faena/día/proceso → Factor Uso real y Rend real de la tabla de Productividad.
    Requiere SUPABASE_URL + SUPABASE_KEY en env; sin ellas devuelve vacío y el informe muestra
    "por reportar". Best-effort: cualquier error → vacío, no rompe el pipeline."""
    import os, json, urllib.request, urllib.error
    # avance: último por faena (buffers). avance_dias: faena -> {día_int -> {volteado,cancha}}.
    # tp: faena -> [{fecha, dia, proceso, causa, detalle, horas}]
    # horas: faena -> {(día_int, proceso) -> {horas, equipos, dotacion}}
    # _auth: RPCs que rechazaron la credencial → main() aborta con EXIT_CMMS_AUTH.
    out = {'avance': {}, 'avance_dias': {}, 'tp': {}, 'horas': {}, 'preuso_dias': {},
           'shoveleo': {}, 'lineas': {}, '_auth': []}
    url = os.environ.get('SUPABASE_URL'); key = os.environ.get('SUPABASE_KEY')
    if not url or not key:
        return out

    # PostgREST corta CADA respuesta en 1.000 filas, sin avisar. informe_preuso_dias ya pasaba
    # de 1.400 (octubre 2026) y se perdían ✓ al azar —M11 mostraba "s/p" el 01 y el 03 con la
    # torre declarada—. Se pagina con un orden estable para no repetir ni saltar filas.
    ORDEN_RPC = {'informe_preuso_dias': 'faena_id,fecha,proceso',
                 'informe_tp_faena': 'faena_id,fecha,proceso,causa,horas,detalle',
                 'informe_horas_faena': 'faena_id,fecha,proceso',
                 'informe_avance_dias': 'faena_id,fecha.desc',
                 'informe_lineas_torre': 'faena_id,fecha'}
    PAGINA = 1000

    def rpc(nombre):
        filas, offset = [], 0
        while True:
            q = f"?limit={PAGINA}&offset={offset}"
            if nombre in ORDEN_RPC:
                q += f"&order={ORDEN_RPC[nombre]}"
            pag = _rpc_pagina(nombre, q)
            if not isinstance(pag, list):          # RPC escalar/objeto: se devuelve tal cual
                return pag
            filas += pag
            if len(pag) < PAGINA:
                return filas
            offset += PAGINA

    def _rpc_pagina(nombre, q):
        req = urllib.request.Request(
            url.rstrip('/') + '/rest/v1/rpc/' + nombre + q, data=b'{}', method='POST',
            headers={'apikey': key, 'Authorization': 'Bearer ' + key,
                     'Content-Type': 'application/json'})
        try:
            return json.loads(urllib.request.urlopen(req, timeout=20).read())
        except urllib.error.HTTPError as e:
            # 401 = la clave no sirve · 403 = la clave sirve pero al rol le falta el GRANT.
            # Las dos son configuración, no red: se anotan para abortar al volver a main().
            if e.code in (401, 403):
                out['_auth'].append(nombre)
            raise

    try:
        for r in rpc('informe_avance_dias'):     # viene ordenado por faena, fecha desc
            fid = r['faena_id']; dia = str(r['fecha'])[:10]   # clave = fecha ISO, no día suelto
            # sin_clasificar: None = ese día no se informó (es campo nuevo), ≠ 0 declarado.
            sc = r.get('m3_sin_clasificar')
            # NIVEL del colchón (volteado/cancha) vs FLUJO del día (vol_dia/mad_dia). Son cosas
            # distintas: el nivel alimenta el semáforo de colchón, el flujo descuenta la meta
            # del proceso. None = no informado ≠ 0 declarado.
            vd, md = r.get('m3_volteado_dia'), r.get('m3_madereado_dia')
            # ⚠ TODOS los m³ pueden venir NULL desde 2026-08-05: son DERIVADOS (árboles × VMA)
            # y quedan vacíos si el jefe declaró antes de que el NOC publicara el VMA del día.
            # Un float(None) acá tumbaba el informe entero; 0.0 sería peor todavía, porque
            # "colchón vacío" y "todavía sin convertir" son cosas distintas — por eso el nivel
            # se deja en 0.0 solo para poder pintar, pero el FLUJO conserva el None.
            f = lambda x: None if x is None else float(x)
            i = lambda x: None if x is None else int(x)
            v = {'volteado': f(r.get('m3_volteado')) or 0.0,
                 'cancha': f(r.get('m3_cancha')) or 0.0,
                 'sin_clasificar': f(sc),
                 'vol_dia': f(vd), 'mad_dia': f(md),
                 # Lo que el jefe CONTÓ. Los ciclos son la 2ª fuente contra los del NOC, que
                 # vienen mal en M1.4 (sistemático por turno) y M7.
                 'arb_vol_dia': i(r.get('arboles_volteados_dia')),
                 'arb_mad_dia': i(r.get('arboles_madereados_dia')),
                 'ciclos_dia': i(r.get('ciclos_madereo_dia')),
                 'vma_usado': f(r.get('vma_usado')),
                 # 'jefe' = lo corrigió en terreno; 'noc' = el medido. Decide si se pinta
                 # la columna VMA corregido de la tabla diaria.
                 'vma_origen': r.get('vma_origen')}
            out['avance_dias'].setdefault(fid, {})[dia] = v
            if fid not in out['avance']:         # primer registro = el más reciente = buffer
                out['avance'][fid] = {**v, 'fecha': r['fecha']}
    except Exception as e:
        print(f"  ⚠️  CMMS avance no disponible ({e}); volteo/madereo quedan 'por reportar'")
    try:
        for r in rpc('informe_tp_faena'):
            out['tp'].setdefault(r['faena_id'], []).append(
                {'fecha': r['fecha'], 'dia': int(r['fecha'][8:10]), 'proceso': r['proceso'],
                 'causa': r['causa'], 'detalle': r.get('detalle'), 'horas': float(r['horas']),
                 'codigo_noc': r.get('codigo_noc'),
                 # T-Winch: sus horas se traslapan con la máquina que ancla (ver sheet())
                 'apoyo': bool(r.get('apoyo')),
                 # proceso que CAUSÓ la detención (eslabón anterior); None si no aplica
                 'causante': r.get('proceso_causante')})
    except Exception as e:
        print(f"  ⚠️  CMMS tiempos perdidos no disponibles ({e}); T.P queda para llenar")
    try:
        for r in rpc('informe_horas_faena'):
            out['horas'].setdefault(r['faena_id'], {})[(str(r['fecha'])[:10], r['proceso'])] = {
                'horas': float(r['horas']), 'equipos': int(r['equipos']),
                'dotacion': int(r['dotacion'])}
    except Exception as e:
        print(f"  ⚠️  CMMS horas de preuso no disponibles ({e}); Uso/Rend real quedan 'por reportar'")
    # Días con pre-uso (≠ días con horas calculadas): marca el turno limpio en la columna T.P.
    # Ver el comentario en sheet() sobre por qué NO sirven las horas para esto.
    try:
        for r in rpc('informe_preuso_dias'):
            out['preuso_dias'].setdefault(r['faena_id'], set()).add(
                (str(r['fecha'])[:10], r['proceso']))
    except Exception as e:
        print(f"  ⚠️  CMMS días de preuso no disponibles ({e}); la columna T.P no marca turnos limpios")
    # Horas de shoveleo declaradas por la shovel (tabla turno_shoveleo, EN PROD 2026-07-31).
    # Son horas TRABAJADAS, no tiempo perdido: por eso vienen de su propia RPC y NO de
    # informe_tp_faena. Ver la migración 20260731c del CMMS.
    try:
        for r in rpc('informe_shoveleo_faena'):
            out['shoveleo'].setdefault(r['faena_id'], []).append(
                {'fecha': str(r['fecha'])[:10], 'equipo': r.get('equipo'),
                 'horas': float(r['horas']),
                 'horas_turno': None if r.get('horas_turno') is None else float(r['horas_turno'])})
    except Exception as e:
        print(f"  ⚠️  CMMS shoveleo no disponible ({e}); la fila de shoveleo queda 'por reportar'")
    # Líneas de la torre que declara el jefe (migración CMMS 20261008_avance_lineas_torre).
    try:
        for r in rpc('informe_lineas_torre'):
            out['lineas'].setdefault(r['faena_id'], []).append(
                {'fecha': str(r['fecha'])[:10], 'volteo': r.get('linea_volteo'),
                 'seg1': r.get('linea_seguridad_1'), 'seg2': r.get('linea_seguridad_2'),
                 'madereo': r.get('linea_madereo')})
    except Exception as e:
        print(f"  ⚠️  CMMS líneas de la torre no disponibles ({e}); el informe las muestra 'sin dato'")
    return out

def datos_tm():
    """Top causas de tiempo perdido por faena, del NOC (lo genera compute_kpis en el paso 2.7).
    Sin archivo → {} y la hoja de análisis omite ese bloque."""
    import json
    p = BASE / "tm_por_faena.json"
    if not p.exists():
        return {}
    try:
        return json.loads(p.read_text(encoding='utf-8'))
    except Exception:
        return {}


def datos_kpis():
    """Lee kpis.json (lo genera compute_kpis en el paso 2.7, antes del informe) para que la
    proyección y el avance del informe CALCEN con la pestaña KPIs. Devuelve {faena→registro}
    más los conteos de días del mes. Sin el archivo → vacío (el informe recalcula solo)."""
    import json
    p = BASE / "kpis.json"
    if not p.exists():
        return {'por_faena': {}, 'dr': None}
    try:
        d = json.loads(p.read_text(encoding='utf-8'))
        return {'por_faena': {f['team']: f for f in d.get('faenas', [])},
                'dr': d.get('dias_restantes')}
    except Exception as e:
        print(f"  ⚠️  kpis.json no legible ({e}); la proyección se recalcula en el informe")
        return {'por_faena': {}, 'dr': None}


def main():
    df = cargar_pg()
    if df is None or len(df) == 0:
        print("❌ sin datos PG"); return 1
    g = base_diaria(df)
    d, cell = tabla_p75(g)
    teo = teorico(d)
    metas = metas_excel()
    metas_proc = metas_procesos()   # las 4 metas por proceso (E + I/J/K del Excel)
    mes_key = g.dia.str[:7].max()
    gm = g[g.dia.str[:7] == mes_key]
    cap = {fa: round(x.m3.quantile(.90)) for fa, x in gm.groupby('faena')}
    faenas = [f for f in FAENA_ORDER if f in set(gm.faena)]
    cmms = datos_cmms()
    # Se aborta ANTES de escribir el HTML: más vale dejar en el hosting el informe completo de
    # ayer que pisarlo con uno al que le falta la mitad. Ver EXIT_CMMS_AUTH.
    if cmms.get('_auth'):
        print("")
        print(f"❌ CMMS: credencial rechazada por {', '.join(cmms['_auth'])}")
        print("   El informe saldría SIN volteo, SIN madereo, SIN tiempos perdidos y SIN horas")
        print("   de pre-uso. NO se escribe el HTML y NO se sube: queda el del día anterior.")
        print("   Revisar el secret SUPABASE_KEY y el GRANT EXECUTE de esas RPC en Supabase.")
        return EXIT_CMMS_AUTH
    kpis = datos_kpis()
    bn = cargar_bn()      # acta + stock del NOC (reporte BN)
    wia = datos_wialon()  # desplazamiento diario del GPS
    historia = cargar_historia()   # m³ por día de los meses anteriores (techo de la meta día)
    capac = cargar_capacidad()     # lo que rinden las máquinas de cada faena (capacidad_equipos.py)
    tm = datos_tm()       # top causas de tiempo perdido del NOC

    logo_img = ('<img src="' + LOGO + '">') if LOGO else ''
    idx = (f"<div class=\"sheet cover\" style=\"page-break-after:auto\">"
           f"<header>{logo_img}<div>"
           f"<h1>Informe de Faena — {MESES[int(mes_key[5:7])]} {mes_key[:4]}</h1>"
           f"<div class=sub>Tablero de Gestión Diaria (formato Arauco) · mitad productividad · "
           f"{len(faenas)} faenas · una hoja A4 por faena</div></div></header>"
           f"<div class=foot>Guía impresa que el jefe de faena completa a mano en el predio. "
           f"Pre-llena lo que el NOC ya sabe; el resto es \"por reportar\". "
           f"SSO (IAP, madurez, riesgos, tarea crítica, mapa de riesgo) va fuera de este informe.</div></div>")

    # Cada faena aporta DOS hojas: la 1 es el tablero (NOC + CMMS) y la 2 el análisis de KPIs.
    # BENCHMARK por tecnología con el MISMO criterio de la hoja 1 (Carga y Ritmo ya sin los
    # días de ciclos mal declarados). No se usa el de kpis.json: venía del número sin filtrar.
    pps, tecs = {}, {}
    for fa in faenas:
        jul_fa = g[(g.faena == fa) & (g.dia.str[:7] == mes_key)]
        if not len(jul_fa):
            continue
        pps[fa] = plan_productividad(fa, jul_fa, cell)
        tecs[fa] = str(jul_fa.tec.mode().iat[0]) if len(jul_fa.tec.mode()) else ''
    bench = {}
    for fa in faenas:
        pares = [f for f in faenas if tecs.get(f) == tecs.get(fa) and f in pps]
        if len(pares) < 2:          # sin par de su tecnología no hay con quién compararse
            continue
        kfa = (kpis or {}).get('por_faena', {})
        usos = [kfa.get(f, {}).get('uso_pct') for f in pares if kfa.get(f, {}).get('uso_pct')]
        bench[fa] = {
            'Uso':   min(max(usos), 105) if usos else None,
            'Ritmo': max((pps[f]['real_ritmo'] for f in pares if pps[f]['real_ritmo'] == pps[f]['real_ritmo']), default=None),
            'Carga': max((pps[f]['real_carga'] for f in pares if pps[f]['real_carga'] == pps[f]['real_carga']), default=None),
        }

    hojas = {fa: sheet(fa, g, cell, teo, metas.get(fa, METAS_DEFAULT.get(fa, 0)), cap.get(fa),
                       cmms, kpis, bn, metas_proc.get(fa), wia, historia.get(fa),
                       capac.get(fa))
             for fa in faenas}
    sheets = "".join(hojas[fa] for fa in faenas)

    # Un HTML por ZONA (no por faena): son los 2 PDFs que se mandan por Telegram. Mismas zonas
    # que las tablas y las imágenes del pipeline (GENERAR_IMAGEN), así el chat queda con 2
    # archivos en vez de 8 y es manejable para reenviar. Cada zona trae sus 4 hojas A4, una por
    # faena, con page-break entre ellas. Sin la barra de selección: es para imprimir.
    for zona, fzona in ZONAS.items():
        cuales = [fa for fa in faenas if fa in fzona]
        if not cuales:
            continue
        doc = (f"<!doctype html><html lang=es><head><meta charset=utf-8>"
               f"<title>Informe de Faena {zona} {mes_key}</title>"
               f"<style>{CSS}{CSS_INFORME}</style></head><body>"
               + "".join(hojas[fa] for fa in cuales) + "</body></html>")
        (BASE / f"Informe_Zona_{zona}.html").write_text(doc, encoding="utf-8")

    opciones = "".join(f"<option value=\"{fa}\">{NOMBRE.get(fa, fa)}</option>" for fa in faenas)
    barra = (
        "<div class=barra>"
        "<label>Faena:&nbsp;"
        "<select id=selFaena onchange=filtrar()>"
        "<option value=''>Todas las faenas</option>" + opciones +
        "</select></label>"
        "<button onclick=\"window.print()\">🖨️ Descargar PDF</button>"
        "<span class=hint id=hint>Elige una faena y descarga solo ese informe.</span>"
        "</div>")
    js = ("<script>function filtrar(){"
          "var v=document.getElementById('selFaena').value;"
          "var h=document.getElementById('hint');"
          "document.querySelectorAll('.sheet').forEach(function(s){"
          "if(!v){s.classList.remove('oculto');return;}"
          "if(s.classList.contains('cover')){s.classList.add('oculto');return;}"
          "s.classList.toggle('oculto',s.getAttribute('data-faena')!==v);});"
          "h.textContent=v?('Mostrando 1 faena — \"Descargar PDF\" baja solo este informe.')"
          ":'Elige una faena y descarga solo ese informe.';}</script>")
    html = (f"<!doctype html><html lang=es><head><meta charset=utf-8>"
            f"<title>Informe de Faena {mes_key}</title>"
            f"<style>{CSS}{CSS_INFORME}</style></head><body>{barra}{idx}{sheets}{js}</body></html>")
    out = BASE / "Informe_Faena.html"
    out.write_text(html, encoding="utf-8")
    # COPIA CON EL MES EN EL NOMBRE = registro histórico. Cada corrida sobrescribe la del mes en
    # curso y, al cambiar de mes, la del mes cerrado queda congelada sola — sin lógica de cierre
    # ni tarea aparte. Mismo patrón que los snapshots del dashboard (Dashboard_Cosecha_AAAA-MM).
    (BASE / f"Informe_Faena_{mes_key}.html").write_text(html, encoding="utf-8")
    # Alertas de líneas de la torre para el resumen de Telegram (GENERAR_RESUMEN las agrega).
    # Se escribe SIEMPRE, vacío si no hay: un archivo de ayer no puede quedar alertando hoy.
    (BASE / "alertas_lineas.txt").write_text("\n".join(ALERTAS_LINEAS), encoding="utf-8")
    print(f"✅ Informe_Faena.html — {len(faenas)} faenas, mes {mes_key}, {len(html):,} bytes")
    print(f"   + registro histórico: Informe_Faena_{mes_key}.html")
    print(f"   + {len(ZONAS)} HTML por zona (Informe_Zona_<zona>.html) para los PDF de Telegram")
    print(f"   faenas: {faenas}")
    print(f"   capacidades (trozado p90): {cap}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
