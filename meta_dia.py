"""Meta del día: UNA sola regla para el informe de faena, la grilla de Telegram y el dashboard.

    exigida = lo que falta para la meta del mes ÷ los días operables que quedan
    piso    = plan lineal (meta del mes ÷ días operables). César, 2026-10-08, confirmado 15-12.
    techo   = lo que rinden en un día bueno las máquinas que tiene la faena, en el bosque donde
              está (capacidad_equipos.py), nunca menos que el plan. César, 2026-12-31: «debería
              tener directa relación a la productividad de cada equipo».
              Volteo y madereo salen de conteos que declara el jefe: ahí el techo tampoco pasa de
              lo que la faena logra en sus mejores días (percentil 90 de los últimos 30).
    meta    = exigida, sin bajar del piso ni pasar del techo.

POR QUÉ EL TECHO. Con la faena atrasada, cada día que pasa reparte el mismo atraso en menos
días, y el último del mes la "meta del día" era el atraso completo: varias veces lo que la faena
ha hecho en su mejor día. Un número imposible no orienta a nadie y deja el semáforo en rojo pase
lo que pase. El atraso NO se esconde: cuando el techo actúa (`topada`), cada salida lo marca, y
el informe dice que la meta del mes no se alcanza, el cierre proyectado y los m³ que faltarían.

POCOS DATOS. Sin datos suficientes de alguna máquina del proceso, el techo es el de la faena: el
percentil 90 de su producción diaria de los últimos 30 días. Y con menos de MIN_DIAS días con producción en la ventana (faena nueva, jefe que
recién empezó a declarar volteo o madereo) no hay con qué estimar un techo y se pide el PLAN,
igual que ya hacía el informe cuando no había ninguna declaración; ahí NO se afirma que la meta
del mes no se alcance (`topada` queda en False), porque no hay datos para decirlo. Los días sin declarar o en
cero no entran al percentil: no dicen lo que la faena puede hacer en un día bueno.

El techo de un día mira solo los días ANTERIORES: la meta que se pidió ayer no cambia hoy.
"""
import json
from datetime import date, timedelta
from pathlib import Path
from typing import NamedTuple

VENTANA_DIAS = 30      # días corridos hacia atrás
PERCENTIL = 0.90
MIN_DIAS = 7           # un turno 7×7 completo
M3_MINIMO = 1.0        # bajo 1 m³ no es un día de producción

PISO_PLAN = True       # False = la meta puede bajar del plan si las máquinas rinden menos que él

HISTORIA_JSON = Path(__file__).parent / "historia_diaria.json"
CAPACIDAD_JSON = Path(__file__).parent / "capacidad_equipos.json"


class Meta(NamedTuple):
    m3: float          # lo que se le pide a la faena ese día
    topada: bool       # True = la exigencia real pasaba el techo
    exigida: float     # lo que habría que hacer para llegar a la meta (con piso, sin techo)


def _percentil(vals, q):
    """Percentil con interpolación lineal (igual que numpy/pandas), sin depender de ellos."""
    v = sorted(vals)
    pos = (len(v) - 1) * q
    i = int(pos)
    return v[i] if i + 1 >= len(v) else v[i] + (v[i + 1] - v[i]) * (pos - i)


def techo_dia(historia, fecha, plan, equipos=None, declarado=False):
    """Techo de la meta para `fecha` (date). None = sin datos.

    historia = {'AAAA-MM-DD': m³ de la faena}; equipos = {'AAAA-MM-DD': m³ que rinden sus máquinas}.
    declarado = el m³ sale de conteos del jefe (volteo, madereo): el techo no pasa del de la faena."""
    piso = plan if PISO_PLAN else 0.0
    desde, hasta = (fecha - timedelta(days=VENTANA_DIAS)).isoformat(), fecha.isoformat()
    vals = [float(v) for f, v in (historia or {}).items()
            if desde <= f < hasta and v is not None and float(v) >= M3_MINIMO]
    faena = _percentil(vals, PERCENTIL) if len(vals) >= MIN_DIAS else None
    maquinas = (equipos or {}).get(hasta)
    if maquinas and declarado and faena is not None:
        return max(min(maquinas, faena), piso)
    if maquinas or faena is not None:
        return max(maquinas or faena, piso)
    return None


def meta_dia(falta, dias, plan, techo):
    """Meta de un día. falta = m³ para la meta del mes; dias = operables que quedan, ese incluido.
    techo None (historia insuficiente) → se pide el plan."""
    exigida = max(max(0.0, falta) / max(dias, 1), plan)
    if techo is None:
        return Meta(plan, False, exigida)
    tope = max(techo, plan) if PISO_PLAN else techo
    # Medio m³ de holgura: en pantalla son el mismo número, no un aviso.
    topada = exigida > tope + 0.5
    return Meta(tope if topada else exigida, topada, exigida)


def unir_historia(previa, mes_key, del_mes):
    """Historia de meses anteriores + los días de este mes tal como los muestra la salida.

    Del mes en curso manda SIEMPRE lo que trae la propia salida ({día: m³}): si Arauco corrigió
    un folio, el archivo de historia no puede contradecir a la tabla que se está pintando."""
    h = {f: v for f, v in (previa or {}).items() if f < f"{mes_key}-01"}
    h.update({f"{mes_key}-{int(d):02d}": v for d, v in (del_mes or {}).items()})
    return h


def metas_del_mes(meta_mes, produccion, ops, anio, mes, previa=None, equipos=None):
    """{día: Meta} de los días operables del mes. produccion = {día: m³}; ops = días operables.

    La meta de cada día sale de lo que se llevaba hasta el día ANTERIOR."""
    if not meta_mes or not ops:
        return {}
    ops = sorted(ops)
    plan = meta_mes / len(ops)
    hist = unir_historia(previa, f"{anio}-{mes:02d}", produccion)
    out = {}
    for d in ops:
        acum = sum(v for x, v in produccion.items() if x < d)
        dias = sum(1 for x in ops if x >= d)
        out[d] = meta_dia(meta_mes - acum, dias, plan, techo_dia(hist, date(anio, mes, d), plan, equipos))
    return out


def ritmo_cierre(meta_mes, acum, dias_rest, n_op, historia, anio, mes, ult_dia, equipos=None):
    """Lo que se pide por día DESDE MAÑANA hasta el cierre. None si ya no quedan días."""
    if dias_rest <= 0 or not meta_mes or not n_op:
        return None
    plan = meta_mes / n_op
    techo = techo_dia(historia, date(anio, mes, ult_dia) + timedelta(days=1), plan, equipos)
    return meta_dia(meta_mes - acum, dias_rest, plan, techo)


def meta_total(exigida_total, metas):
    """Meta de un grupo de faenas: nunca más que la suma de lo que se le pide a cada una.

    Si a ninguna le actuó el techo, la suma es ≥ exigida_total y el total queda como estaba."""
    metas = [m for m in metas if m is not None]
    if not any(m.topada for m in metas):
        return Meta(exigida_total, False, exigida_total)
    suma = sum(m.m3 for m in metas)
    return Meta(min(suma, exigida_total), suma < exigida_total, exigida_total)


def cargar_historia(ruta=HISTORIA_JSON):
    """{faena corta: {'AAAA-MM-DD': m³}}. Sin archivo → {}: la regla usa solo el mes en curso."""
    try:
        return json.loads(Path(ruta).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def cargar_capacidad(ruta=CAPACIDAD_JSON):
    """{faena corta: {proceso: {'dias': {'AAAA-MM-DD': m³}, 'equipos': {'AAAA-MM-DD': [detalle]}}}}. Sin archivo → {}."""
    return cargar_historia(ruta)


def equipos_dia(capacidad, faena, proceso='PROCESADO'):
    """{'AAAA-MM-DD': m³ que rinden las máquinas de ese proceso}, o {} si no hay."""
    return (((capacidad or {}).get(faena) or {}).get(proceso) or {}).get('dias') or {}


def corto(team):
    """'Millalemu 1.3' → 'M1.3' (la historia se guarda con el código corto)."""
    t = str(team).strip()
    return "M" + t[len("Millalemu "):] if t.startswith("Millalemu ") else t
