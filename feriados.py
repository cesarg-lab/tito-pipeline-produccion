"""Feriados irrenunciables: los únicos días que la faena no trabaja (se trabaja todos los
días, domingos incluidos). Fuente ÚNICA para el informe de faena, los KPIs, el dashboard,
la grilla, el resumen y el archivo del mes cerrado: si cambia aquí, cambia en todos.

TRABAJADOS lista los feriados irrenunciables que, por decisión de gerencia, sí se trabajan
ese año. Ese día cuenta como día operable: la meta del mes se reparte también sobre él.
"""

FERIADOS_IRR = {'01-01', '05-01', '12-25'}

# César, 2026-12-18: "Vamos a trabajar el 25 y el 31 igual". El 31 nunca fue feriado.
# Desde el 22-12-2026 la lista vive en el CMMS (tabla plan_feriado_trabajado, la cambia gerencia);
# esta queda como respaldo si el CMMS no responde.
TRABAJADOS = {'2026-12-25'}


def trabajados():
    """Feriados irrenunciables que se trabajan: los del CMMS, o TRABAJADOS si no se pudo leer."""
    from cmms_config import feriados_trabajados_cmms
    cmms = feriados_trabajados_cmms()
    return cmms if cmms is not None else TRABAJADOS


def es_feriado(anio, mes, dia):
    """True si ese día no se trabaja (feriado irrenunciable que no está en TRABAJADOS)."""
    md = f"{int(mes):02d}-{int(dia):02d}"
    return md in FERIADOS_IRR and f"{int(anio)}-{md}" not in trabajados()
