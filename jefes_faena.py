"""Jefe de faena de cada día, tomado de lo que el propio jefe registra en el CMMS.

POR QUÉ (2026-12-18). El jefe de turno salía solo de `turnos_config.json`, que se cambia a mano,
y Talana no refleja los movimientos reales entre faenas: el gerente de operaciones mueve a un
jefe y nadie actualiza el archivo. Revisado contra 6 semanas de CMMS:
  · avance_faena.reportado_por (la declaración diaria del jefe) existe todo el año y calza con
    quien toma la temperatura el 93 % de los días. Los que no calzan son M1.1, donde la
    temperatura la toma el ayudante (perfil con cargo «Ayudante…», que aquí se excluye).
  · control_temperatura_faena solo se llena en temporada de incendios (no en marzo-abril).
  · control_trozado con rol_evaluador = 'jefe_faena' calza 100 %, pero es escaso.
  · Las capacitaciones de SIGMA no sirven solas: las dicta también prevención/instructores.

REGLA (aprobada por Cesar el 18-dic):
  1. La rotación 7×7 de `turnos_config.json` (ref, ciclo, posR) define los BLOQUES de 7 días y
     su lado A/B. Eso no cambia: lo que se aprende es QUIÉN está en cada bloque.
  2. Por bloque se mira la fuente de mejor prioridad que tenga datos: avance (1) →
     temperatura (2) → trozado (3). Gana el nombre con más días en el bloque (empate: el más
     reciente).
  3. Bloque sin datos: si la faena registró algo en los 3 días previos (o es el bloque en curso /
     futuro de una faena activa), hereda el nombre del bloque anterior del MISMO lado (14 días
     antes). Así se cubren los jefes que no declaran avance (David Flores en M5, Jorge
     Henríquez en M1.4) fuera de temporada, y los días que aún no se informan.
  4. Si la faena pasó más de 3 días sin ningún dato, o no hay historia: `turnos_config.json`.

Lee las tablas con la clave del pipeline (SUPABASE_URL + SUPABASE_KEY, la misma de las RPC
informe_*), solo lectura. Best-effort: sin clave o con error → todo sale del archivo, como antes.
generar_informe_faena (jefe_de_turno, turno_de) y compute_kpis (_turnos_schedule) usan ESTE
módulo, así el informe y la pestaña KPIs nombran siempre al mismo jefe.

    python3 jefes_faena.py            # imprime el calendario del mes y escribe jefes_turno.json
"""
import json
import os
import re
import unicodedata
import urllib.error
import urllib.request
from datetime import date, timedelta
from pathlib import Path

BASE = Path(__file__).parent
CFG_FILE = BASE / "turnos_config.json"
SALIDA = BASE / "jefes_turno.json"

# faena del CMMS → nombre en turnos_config / compute_kpis
FAENA_CMMS = {'faena-m1-1': 'Millalemu 1.1', 'faena-m1-2': 'Millalemu 1.2',
              'faena-m1-3': 'Millalemu 1.3', 'faena-m1-4': 'Millalemu 1.4',
              'faena-m5': 'Millalemu 5', 'faena-m7': 'Millalemu 7', 'faena-m9': 'Millalemu 9',
              'faena-m11': 'Millalemu 11', 'faena-m17': 'Millalemu 17'}
PRIORIDAD = {'avance': 1, 'temperatura': 2, 'trozado': 3}
DIAS_SIN_DATO = 3          # más de esto sin ningún registro → vuelve al archivo
HISTORIA_DIAS = 400
EXCLUIR_CARGO = re.compile(r'ayudante|instructor', re.I)


# ── nombres ────────────────────────────────────────────────────────────────────────────
def _sin_tildes(s):
    return ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')


def nombre_corto(completo):
    """'Luis Ernesto Loyola Letelier' → 'Luis Loyola'; 'German Concha Toro' → 'German Concha'.
    Nombre de pila + apellido paterno, que es como se nombra a los jefes en el informe."""
    t = [x for x in (completo or '').split() if x]
    if not t:
        return None
    t = [x if not x.isupper() else x.capitalize() for x in t]   # 'JUAN' → 'Juan'
    if len(t) >= 4:
        return f"{t[0]} {t[-2]}"
    return f"{t[0]} {t[1]}" if len(t) >= 2 else t[0]


def _clave(nombre):
    return _sin_tildes(nombre or '').lower().strip()


# ── lectura del CMMS ───────────────────────────────────────────────────────────────────
def _get(url, key, ruta, orden):
    filas, offset, pagina = [], 0, 1000
    while True:
        req = urllib.request.Request(
            f"{url.rstrip('/')}/rest/v1/{ruta}&order={orden}&limit={pagina}&offset={offset}",
            headers={'apikey': key, 'Authorization': 'Bearer ' + key})
        pag = json.loads(urllib.request.urlopen(req, timeout=20).read())
        filas += pag
        if len(pag) < pagina:
            return filas
        offset += pagina


def observaciones_cmms(hoy=None):
    """[(faena_nombre, fecha_iso, prioridad, nombre_completo)] — una fila por registro.
    Vacía si no hay clave o falla algo (el informe sigue con el archivo)."""
    url = os.environ.get('SUPABASE_URL'); key = os.environ.get('SUPABASE_KEY')
    if not url or not key:
        return []
    hoy = hoy or date.today()
    desde = (hoy - timedelta(days=HISTORIA_DIAS)).isoformat()
    try:
        perf = _get(url, key, "perfiles?select=id,nombre,rol,cargo&rol=eq.jefe_faena", 'id')
        jefes = {p['id']: p['nombre'] for p in perf
                 if p.get('nombre') and not EXCLUIR_CARGO.search(p.get('cargo') or '')}
        out = []
        for ruta, col, fuente in (
                (f"avance_faena?select=faena_id,fecha,reportado_por&fecha=gte.{desde}",
                 'reportado_por', 'avance'),
                (f"control_temperatura_faena?select=faena_id,fecha,registrado_por_id&fecha=gte.{desde}",
                 'registrado_por_id', 'temperatura'),
                (f"control_trozado?select=faena_id,fecha,evaluador_id"
                 f"&rol_evaluador=eq.jefe_faena&fecha=gte.{desde}", 'evaluador_id', 'trozado')):
            try:
                for r in _get(url, key, ruta, 'faena_id,fecha'):
                    fa = FAENA_CMMS.get(r.get('faena_id'))
                    nom = jefes.get(r.get(col))
                    if fa and nom and r.get('fecha'):
                        out.append((fa, str(r['fecha'])[:10], PRIORIDAD[fuente], nom))
            except Exception as e:
                print(f"  ⚠️  jefes: {fuente} no disponible ({e})")
        return out
    except Exception as e:
        print(f"  ⚠️  jefes de faena desde el CMMS no disponibles ({e}); se usa turnos_config.json")
        return []


# ── la regla ───────────────────────────────────────────────────────────────────────────
def _bloque(c, ref, ciclo, d):
    """Índice del bloque de 7 días (puede ser negativo) y su lado. pos < mitad → A."""
    mitad = ciclo // 2
    k = (c['posR'] + (d - ref).days) // mitad
    return k, ('A' if k % 2 == 0 else 'B')


def construir(obs, cfg, hoy=None):
    """Devuelve un resolvedor (faena_nombre, fecha) → (jefe, lado, origen) con la regla de arriba.
    origen: 'cmms' (visto en el bloque), 'heredado' (bloque anterior del mismo lado) o 'archivo'."""
    hoy = hoy or date.today()
    ref = date.fromisoformat(cfg.get('ref', '2026-07-01'))
    ciclo = int(cfg.get('ciclo_dias', 14))
    mitad = ciclo // 2
    faenas = cfg.get('faenas', {})

    # por faena: bloque → {prioridad → {nombre → [días]}}; y fechas con algún dato
    por_bloque, fechas = {}, {}
    for fa, f_iso, pri, nom in obs:
        c = faenas.get(fa)
        if not c:
            continue
        d = date.fromisoformat(f_iso)
        k, _ = _bloque(c, ref, ciclo, d)
        dias = por_bloque.setdefault(fa, {}).setdefault(k, {}).setdefault(pri, {}).setdefault(nom, set())
        dias.add(d)
        fechas.setdefault(fa, set()).add(d)
    ord_fechas = {fa: sorted(v) for fa, v in fechas.items()}

    def canonico(fa, completo):
        """Nombre corto del CMMS, con la ortografía del archivo si es la misma persona."""
        corto = nombre_corto(completo)
        c = faenas[fa]
        for n in (c['jefeA'], c['jefeB']):
            if _clave(n) == _clave(corto):
                return n
        return corto

    def inicio_bloque(fa, k):
        return ref + timedelta(days=k * mitad - faenas[fa]['posR'])

    _visto_memo = {}

    def visto(fa, k):
        if (fa, k) in _visto_memo:
            return _visto_memo[(fa, k)]
        _visto_memo[(fa, k)] = None          # corta ciclos
        _visto_memo[(fa, k)] = _visto(fa, k)
        return _visto_memo[(fa, k)]

    def _visto(fa, k):
        """Nombre con más días en el bloque, en la mejor fuente disponible. El PRIMER día del
        bloque es el del cambio de turno: ahí el que se va suele registrar todavía, así que
        ese día no cuenta para el jefe del bloque anterior (si no, un bloque recién empezado
        quedaba con el nombre equivocado — M1.2 el 17-dic)."""
        b = por_bloque.get(fa, {}).get(k)
        if not b:
            return None
        d0 = inicio_bloque(fa, k)
        saliente = visto(fa, k - 1)
        for pri in sorted(b):
            noms = {}
            for nom, dias in b[pri].items():
                cn = canonico(fa, nom)
                ds = {d for d in dias if not (d == d0 and cn == saliente)}
                if ds:
                    noms.setdefault(cn, set()).update(ds)
            if noms:
                return max(noms, key=lambda n: (len(noms[n]), max(noms[n])))
        return None

    def ultimo_antes(fa, d):
        ult = None
        for x in ord_fechas.get(fa, []):
            if x <= d:
                ult = x
            else:
                break
        return ult

    memo = {}

    def resolver_bloque(fa, k):
        if (fa, k) in memo:
            return memo[(fa, k)]
        c = faenas[fa]
        lado = 'A' if k % 2 == 0 else 'B'
        archivo = c['jefeA'] if lado == 'A' else c['jefeB']
        nom = visto(fa, k)
        if nom:
            res = (nom, lado, 'cmms')
        else:
            # Bloque sin datos. Silencio de la faena medido hasta el fin del bloque (o hasta
            # hoy si el bloque está en curso o es futuro): más de DIAS_SIN_DATO → archivo.
            inicio = inicio_bloque(fa, k)
            corte = min(inicio + timedelta(days=mitad - 1), hoy)
            ult = ultimo_antes(fa, corte)
            if ult is not None and (corte - ult).days <= DIAS_SIN_DATO:
                prev = resolver_bloque(fa, k - 2)
                res = (prev[0], lado, 'heredado' if prev[2] != 'archivo' else 'archivo')
            else:
                res = (archivo, lado, 'archivo')
        memo[(fa, k)] = res
        return res

    def turno(fa, d):
        if fa not in faenas:
            return None, None, None
        if isinstance(d, str):
            d = date.fromisoformat(d[:10])
        k, _ = _bloque(faenas[fa], ref, ciclo, d)
        return resolver_bloque(fa, k)

    return turno


# ── acceso cacheado para el informe y los KPIs ──────────────────────────────────────────
_CACHE = {}


def _cfg():
    if 'cfg' not in _CACHE:
        try:
            _CACHE['cfg'] = json.loads(CFG_FILE.read_text(encoding='utf-8'))
        except Exception as e:
            print(f"  ⚠️  turnos_config.json no legible ({e})")
            _CACHE['cfg'] = None
    return _CACHE['cfg']


def resolvedor():
    """El resolvedor de la corrida: lee el CMMS una sola vez por proceso."""
    if 'fn' not in _CACHE:
        cfg = _cfg()
        if not cfg:
            _CACHE['fn'] = lambda fa, d: (None, None, None)
        else:
            obs = observaciones_cmms()
            if obs:
                print(f"  👷 Jefes de faena: {len(obs)} registros del CMMS (avance/temperatura/trozado)")
            _CACHE['fn'] = construir(obs, cfg)
    return _CACHE['fn']


def turno(faena_nombre, fecha):
    """(jefe, 'A'|'B') del día, o (None, None) si la faena no está en la rotación."""
    j, lado, _ = resolvedor()(faena_nombre, fecha)
    return j, lado


def faenas_config():
    cfg = _cfg() or {}
    return list(cfg.get('faenas', {}))


def main():
    import calendar
    hoy = date.today()
    fn = resolvedor()
    out = {}
    dm = calendar.monthrange(hoy.year, hoy.month)[1]
    for fa in faenas_config():
        dias = {}
        for dd in range(1, dm + 1):
            d = date(hoy.year, hoy.month, dd)
            j, lado, origen = fn(fa, d)
            dias[d.isoformat()] = {'jefe': j, 'lado': lado, 'origen': origen}
        out[fa] = dias
        hoyx = dias[hoy.isoformat()]
        print(f"  {fa:14s} hoy: {hoyx['jefe']} ({hoyx['lado']}, {hoyx['origen']})")
    SALIDA.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding='utf-8')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
