#!/usr/bin/env python3
"""
descargar_noc_api.py — Descarga GeoNOC vía API REST (sin Selenium)
═══════════════════════════════════════════════════════════════════════════════
Versión cloud-ready validada al peso 2026-05-21:
  - Auth: POST /portal/sharing/rest/generateToken (form-urlencoded)
  - API:  POST /geonocAPI/informevistanoc con header `Authorization: Bearer {token}`

Diferencias vs versión Mac:
  - Lee credenciales desde ENV vars (ARAUCO_USER, ARAUCO_PASS) — no .noc_config.json
  - Eliminados los 3 métodos de auth fallidos del intento anterior
  - Eliminada la sub-rutina establecer_sesion (innecesaria con Bearer)
  - Eliminada llamada a ACTUALIZAR_DASHBOARD.py (Mac/Excel only)
  - Eliminado subprocess osascript (Mac only)

Uso (Render cron job):
  ARAUCO_USER=<RUT_empresa> ARAUCO_PASS=<password> python3 descargar_noc_api.py
"""

import os
import sys
import json
import logging
from datetime import datetime, timedelta
from pathlib import Path

try:
    from zoneinfo import ZoneInfo
    CHILE_TZ = ZoneInfo("America/Santiago")
except Exception:
    # Fallback Python < 3.9 o sin tzdata: offset fijo UTC-4 (Chile verano)
    from datetime import timezone, timedelta
    CHILE_TZ = timezone(timedelta(hours=-4))

import requests
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ── Configuración ──────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
LOG_FILE = BASE_DIR / "descarga_log.txt"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(LOG_FILE, encoding="utf-8")
    ]
)
log = logging.getLogger(__name__)

# ── Credenciales desde ENV (con fallback a .noc_config.json para dev local) ──
USUARIO = os.environ.get("ARAUCO_USER")
PASSWORD = os.environ.get("ARAUCO_PASS")

if not USUARIO or not PASSWORD:
    CONFIG_FILE = BASE_DIR / ".noc_config.json"
    if CONFIG_FILE.exists():
        log.info("ENV vars no presentes — usando .noc_config.json (modo dev local)")
        with open(CONFIG_FILE, encoding="utf-8") as f:
            cfg = json.load(f)
        USUARIO = cfg["username"]
        PASSWORD = cfg["password"]
    else:
        log.error("Faltan credenciales: definir ENV vars ARAUCO_USER y ARAUCO_PASS")
        sys.exit(1)

EMSEFOR = USUARIO  # mismo RUT empresa

# URLs ArcGIS Enterprise + GeoNOC
PORTAL_URL = "https://araucaria.arauco.com/portal"
TOKEN_URL = f"{PORTAL_URL}/sharing/rest/generateToken"
GEONOC_API = "https://geonoc.arauco.com/geonocAPI/informevistanoc"
GEONOC_BASE = "https://geonoc.arauco.com"


# ── Autenticación ──────────────────────────────────────────────────────────
def obtener_token_arcgis(session: requests.Session) -> str:
    """Obtiene token ArcGIS via POST form-urlencoded a generateToken.

    Validado al peso 2026-05-21 — devuelve token con expiración 14 días.
    """
    log.info("Obteniendo token de ArcGIS Enterprise...")

    data = {
        "username": USUARIO,
        "password": PASSWORD,
        "client": "referer",
        "referer": GEONOC_BASE,
        "f": "json",
        "expiration": 20160,  # 14 días en minutos
    }

    resp = session.post(TOKEN_URL, data=data, verify=False, timeout=30)
    resp.raise_for_status()
    result = resp.json()

    if "token" in result:
        token = result["token"]
        expires_ms = result.get("expires", 0)
        expires = datetime.fromtimestamp(expires_ms / 1000) if expires_ms else None
        log.info(f"Token obtenido — expira: {expires.strftime('%d/%m/%Y %H:%M') if expires else 'desconocido'}")
        return token

    err = result.get("error", {})
    log.error(f"Error de autenticación: {err.get('message', err) if err else result}")
    sys.exit(1)


# ── Descarga de reportes ───────────────────────────────────────────────────
def descargar_reporte(session: requests.Session, token: str,
                      reporte: str, fecha_ini: str, fecha_fin: str) -> list:
    """Descarga un reporte de GeoNOC con Authorization Bearer.

    Método validado al peso 2026-05-21: 199 registros TP bajados en ~2 seg.

    Args:
        reporte: "PG" (Productividad Genérico) o "TP" (Tiempos Perdidos)
        fecha_ini: "YYYY-MM-DD"
        fecha_fin: "YYYY-MM-DD"
    """
    nombre = "Productividad Genérico" if reporte == "PG" else "Tiempos Perdidos"
    log.info(f"Descargando {nombre} ({fecha_ini} → {fecha_fin})...")

    payload = [{
        "EMSEFOR": EMSEFOR,
        "FECHA_INI": fecha_ini,
        "FECHA_FIN": fecha_fin,
        "ZONA": None,
        "REPORTE": reporte,
    }]

    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "X-Requested-With": "XMLHttpRequest",
        "Referer": f"{GEONOC_BASE}/planificacion/",
    }

    try:
        resp = session.post(
            GEONOC_API,
            json=payload,
            headers=headers,
            verify=False,
            timeout=120,
        )

        if resp.status_code == 200:
            data = resp.json()
            if isinstance(data, list):
                log.info(f"  ✅ {nombre}: {len(data)} registros")
                return data
            if isinstance(data, dict) and "error" in data:
                log.warning(f"  Error API: {data['error']}")
                return []
            log.info(f"  {nombre}: respuesta vacía o inesperada")
            return []

        log.warning(f"  HTTP {resp.status_code} — body: {resp.text[:300]}")
        return []

    except Exception as e:
        log.error(f"  ❌ Excepción: {e}")
        return []


# ── Conversión JSON → CSV ─────────────────────────────────────────────────
# Base 2 NOC (REPORTE=BN) — 49 columnas, mismo header que el CSV que descarga Selenium
BN_HEADERS = (
    "FOLIO;FECHA;CODIGO_PREDIO;NOMBRE_PREDIO;EQUIPO;UNIDAD_OPERATIVA;INTERVENCION;"
    "HORA_INICIO;HORA_TERMINO;TIEMPO_EFECTIVO;HORAS_COLACION;NUMERO_CICLOS;NUMERO_PERSONAS;"
    "RUT_EMPRESA;NOMBRE_EMPRESA;NUMERO_ACTA;SECUENCIA;RUT_CALIBRADOR;NOMBRE_CALIBRADOR;"
    "DIAMETRO;CODIGO_PRODUCTO;FACTOR_CORTEZA;ESPECIE;TROZOS;CODIGO_DESTINO;"
    "LARGO;LARGO_REAL;M3SSC;M3SSC_CABEZAL;STOCK;TIEMPOS_MUERTOS;TOTAL_HR_TMP_MUERTOS;"
    "TIPO_NOC;ESTADO_MADERA;FECHA_REGISTRO;FECHA_CORTE;ID_DETALLE_NOC;OBSERVACION;"
    "TIPO_EQUIPO;BIOMASA;PRODUCTO;NOMBRE_DESTINO;TEMPORADA;COMPLETA;"
    "ZONA_FORESTAL_PREDIO;ZONA_FORESTAL_MOVIL;ZONA_COSECHA;FSC_PRODUCCION;CERTFOR_PRODUCCION"
)

# Mapeo de columnas CSV → claves del JSON de Arauco
# Notar: API usa snake_case minúsculas mezclado con UPPERCASE en algunos campos
# y typo "ZONA_COCECHA" (que en CSV se llama ZONA_COSECHA)
BN_FIELDS = [
    "folio", "hora_inicio", "codigo_predio", "nombre_predio", "equipo",
    "unidad_operativa", "intervencion", "hora_inicio", "hora_termino",
    "tiempo_efectivo", "horas_colacion", "numero_ciclos", "numero_personas",
    "rut_empresa", "nombre_empresa", "Numero_Acta", "secuencia",
    "rut_calibrador", "nombre_calibrador", "diametro", "codigo_producto",
    "factor_corteza", "especie", "trozos", "codigo_destino",
    "largo", "largo_real", "m3ssc", "m3ssc_cabezal", "stock",
    "tiempos_muertos", "TOTAL_HR_TMP_MUERTOS", "TIPO_NOC", "estado_madera",
    "FECHA_REGISTRO", "FECHA_CORTE", "ID_DETALLE_NOC", "OBSERVACION",
    "tipo_equipo", "BIOMASA", "PRODUCTO", "NOMBRE_DESTINO", "TEMPORADA",
    "completa", "ZONA_FORESTAL_PREDIO", "ZONA_FORESTAL_MOVIL", "ZONA_COCECHA",
    "FSC_PRODUCCION", "CERTFOR_PRODUCCION"
]

TP_HEADERS = (
    "N°;Empresario;Fecha;Número Noc;Estado Noc;Código Equipo;"
    "Código Tiempo Perdido;Descripción;Tiempo (Min);Observación"
)

TP_FIELDS = [
    "N", "Empresario", "Fecha", "Numero_noc", "estado_noc",
    "codigo_equipo", "codigo_tiempo_perdido", "descripcion",
    "tiempo", "observacion"
]


def formato_fecha(valor):
    """
    Convierte timestamp Arauco → 'dd-mm-yyyy'.

    Decisión 2026-05-22 noche: NO convertir naive datetimes. Probamos asumir
    naive=UTC y empeoró (Selenium toma el valor tal cual sin convertir).
    """
    if not valor:
        return ""
    try:
        s = str(valor)
        # Si viene con "T", me quedo solo con la parte de fecha (igual que Selenium)
        if "T" in s:
            fecha_str = s.split("T")[0]  # "2026-04-30"
            dt = datetime.strptime(fecha_str, "%Y-%m-%d")
        else:
            dt = datetime.strptime(s, "%Y-%m-%d")
        return dt.strftime("%d-%m-%Y")
    except Exception:
        return str(valor) if valor else ""


def formato_numero(valor):
    if valor is None:
        return ""
    if isinstance(valor, float):
        return str(valor).replace(".", ",")
    return str(valor)


def valor_a_segundos(valor):
    if valor is None:
        return ""
    if isinstance(valor, (int, float)):
        return str(int(valor))
    val_str = str(valor)
    try:
        if val_str.endswith("Z"):
            val_str = val_str[:-1] + "+00:00"
        if "T" in val_str:
            dt = datetime.fromisoformat(val_str)
            # Misma conversión timezone: si viene aware, convertir a hora Chile
            if dt.tzinfo is not None:
                dt = dt.astimezone(CHILE_TZ)
            return str(dt.hour * 3600 + dt.minute * 60 + dt.second)
        if ":" in val_str:
            parts = val_str.split(":")
            h, m = int(parts[0]), int(parts[1])
            s = int(parts[2]) if len(parts) > 2 else 0
            return str(h * 3600 + m * 60 + s)
    except Exception:
        pass
    return str(valor) if valor else ""


def _iso_a_hhmm(valor):
    """Convierte ISO timestamp '2026-04-29T11:00:00' → 'HH:MM' en hora Chile."""
    if not valor:
        return ""
    try:
        s = str(valor)
        if s.endswith("Z"):
            s = s[:-1] + "+00:00"
        if "T" in s:
            dt = datetime.fromisoformat(s)
            if dt.tzinfo is not None:
                dt = dt.astimezone(CHILE_TZ)
            return dt.strftime("%H:%M")
    except Exception:
        pass
    return str(valor) if valor else ""


def _minutos_a_hmm(valor):
    """Convierte número de minutos (ej. 60) → formato 'H:MM' (1:00)."""
    if valor is None or valor == "":
        return ""
    try:
        mins = int(valor)
        h, m = divmod(mins, 60)
        return f"{h}:{m:02d}"
    except Exception:
        return str(valor) if valor else ""


def _fecha_registro(valor):
    """Convierte ISO '2026-05-01T08:49:26' → 'dd-mm-yyyy HH:MM:SS' tal cual sin conversión TZ."""
    if not valor:
        return ""
    try:
        s = str(valor)
        if s.endswith("Z"):
            s = s[:-1]
        if "T" in s:
            dt = datetime.fromisoformat(s.split("+")[0])
            return dt.strftime("%d-%m-%Y %H:%M:%S")
    except Exception:
        pass
    return str(valor) if valor else ""


def registro_bn_a_csv(rec: dict) -> str:
    """Convierte 1 registro JSON Base 2 NOC → 1 línea CSV con formato Selenium."""
    valores = []
    for i, campo in enumerate(BN_FIELDS):
        val = rec.get(campo)
        # FIX 2026-05-22 distribución por día Arauco:
        # Pos 1 = columna FECHA → usa hora_inicio (día operativo real del turno),
        # NO `fecha` (cierre administrativo que cae al día siguiente para registros
        # tardíos). Validado 184/184 match vs Selenium en mayo.
        if i == 1:
            val = formato_fecha(val)
        # Otros campos fecha solo (dd-mm-yyyy)
        elif campo == "FECHA_CORTE":
            val = formato_fecha(val)
        # Campo fecha con hora (FECHA_REGISTRO)
        elif campo == "FECHA_REGISTRO":
            val = _fecha_registro(val)
        # Campos hora HH:MM (pos 7, 8 — hora_inicio y hora_termino para columnas HORA_*)
        elif campo in ("hora_inicio", "hora_termino"):
            val = _iso_a_hhmm(val)
        # Tiempos en minutos → H:MM
        elif campo in ("tiempo_efectivo", "horas_colacion"):
            val = _minutos_a_hmm(val)
        # RUTs sin guión
        elif campo in ("rut_empresa", "rut_calibrador"):
            val = str(val).replace("-", "") if val else ""
        # Decimales con coma (largo, largo_real ya vienen así desde API
        # pero por seguridad convierto floats)
        elif campo in ("m3ssc", "m3ssc_cabezal", "largo"):
            val = formato_numero(val)
        # Resto: string sin transformar
        else:
            val = str(val) if val is not None else ""
        valores.append(val)
    return ";".join(valores)


def registro_tp_a_csv(rec: dict, indice: int) -> str:
    valores = []
    for campo in TP_FIELDS:
        val = rec.get(campo)
        if campo == "Fecha":
            val = formato_fecha(val)
        elif campo == "N":
            val = str(indice) if val is None else str(val)
        else:
            val = str(val) if val is not None else ""
        valores.append(val)
    return ";".join(valores)


def guardar_csv(datos: list, reporte: str, destino: Path):
    if reporte == "BN":
        nombre = "Base2NOC.csv"
        headers = BN_HEADERS
        parse_fn = lambda rec, i: registro_bn_a_csv(rec)
    else:
        nombre = "TiemposPerdidos.csv"
        headers = TP_HEADERS
        parse_fn = lambda rec, i: registro_tp_a_csv(rec, i)

    filepath = destino / nombre
    with open(filepath, "w", encoding="utf-8-sig", newline="") as f:
        f.write(headers + "\r\n")
        for i, rec in enumerate(datos, 1):
            f.write(parse_fn(rec, i) + "\r\n")

    size_kb = filepath.stat().st_size / 1024
    log.info(f"  💾 {nombre}: {len(datos)} registros, {size_kb:.1f} KB")
    return filepath


# ══════════════════════════════════════════════════════════════════════════════
# FLUJO PRINCIPAL
# ══════════════════════════════════════════════════════════════════════════════
def _en_rango(datos: list, fecha_ini: str, fecha_fin: str) -> list:
    """Registros cuyo día operativo (hora_inicio) cae en el rango; ver el filtro en main()."""
    return [r for r in datos if fecha_ini <= str(r.get('hora_inicio', '')).split('T')[0] <= fecha_fin]


def main():
    log.info("=" * 60)
    log.info(f"Descarga NOC vía API — {datetime.now().strftime('%d/%m/%Y %H:%M')}")

    hoy = datetime.now()
    primer_dia = hoy.replace(day=1)
    fecha_ini = primer_dia.strftime("%Y-%m-%d")
    fecha_fin = hoy.strftime("%Y-%m-%d")
    log.info(f"📅 Rango: {fecha_ini} → {fecha_fin}")

    for fname in ["Base2NOC.csv", "TiemposPerdidos.csv", "ProductividadGenerico.csv"]:
        fpath = BASE_DIR / fname
        if fpath.exists():
            fpath.unlink()
            log.info(f"  🗑️  Eliminado: {fname}")

    session = requests.Session()
    session.verify = False
    session.headers.update({
        "User-Agent": ("Mozilla/5.0 (X11; Linux x86_64) "
                       "AppleWebKit/537.36 (KHTML, like Gecko) "
                       "Chrome/131.0.0.0 Safari/537.36"),
    })

    token = obtener_token_arcgis(session)

    datos_bn = descargar_reporte(session, token, "BN", fecha_ini, fecha_fin)
    # Los primeros días del mes puede no haber producción todavía (01-01-2027, feriado): con el
    # archivo vacío GENERAR_HTML reventaba y no salía nada. En ese caso se informa el mes
    # anterior completo, igual que compute_kpis; con el primer folio del mes nuevo se pasa solo.
    # Solo hasta el día 3: más adelante un mes vacío es una falla del NOC y tiene que avisar.
    if hoy.day <= 3 and not _en_rango(datos_bn, fecha_ini, fecha_fin):
        ult_prev = primer_dia - timedelta(days=1)
        ini_prev, fin_prev = ult_prev.replace(day=1).strftime("%Y-%m-%d"), ult_prev.strftime("%Y-%m-%d")
        log.info(f"  ℹ️  {fecha_ini[:7]} todavía sin producción: se informa el cierre de {ini_prev[:7]}")
        fecha_ini, fecha_fin = ini_prev, fin_prev
        datos_bn = descargar_reporte(session, token, "BN", fecha_ini, fecha_fin)
    bn_ok = False
    if datos_bn:
        # Filtro post-API: descartar registros con día operativo fuera del rango.
        # FIX 2026-05-22 noche: filtrar por `hora_inicio` (día operativo real del
        # turno), NO por `fecha` (cierre administrativo). Sin esto, turnos del
        # último día del mes anterior registrados en madrugada del 1ro del mes
        # nuevo se colaban al cómputo del mes nuevo. Selenium ya viene filtrado
        # por día operativo. Validado al peso: 184 folios = 25.396,6 m³ (match
        # exacto dashboard manual).
        fecha_ini_only = fecha_ini  # "YYYY-MM-DD"
        fecha_fin_only = fecha_fin
        total_original = len(datos_bn)
        datos_bn_filtrados = []
        for r in datos_bn:
            hi_str = str(r.get('hora_inicio', ''))
            if 'T' in hi_str:
                hi_str = hi_str.split('T')[0]
            if fecha_ini_only <= hi_str <= fecha_fin_only:
                datos_bn_filtrados.append(r)
        descartados = total_original - len(datos_bn_filtrados)
        if descartados > 0:
            log.info(f"  🧹 Filtro hora_inicio: descartados {descartados} registros fuera del rango operativo {fecha_ini} → {fecha_fin}")
        datos_bn = datos_bn_filtrados

        # Deduplicación post-API (FIX 2026-05-22 noche): el API GeoNOC a veces
        # devuelve registros duplicados con mismo FOLIO+CODIGO_PRODUCTO+M3SSC+
        # LARGO+ESTADO_MADERA+CODIGO_DESTINO pero TROZOS distintos (blank vs "0").
        # Son la misma carga registrada 2 veces por bug de operario en GeoNOC.
        # El portal Selenium los deduplica al exportar; el API no. Validado caso
        # folio 826454 día 6-may con 10,117 m³ duplicados.
        vistos = set()
        datos_bn_dedup = []
        for r in datos_bn:
            clave_dedup = (
                str(r.get('folio', '')),
                str(r.get('codigo_producto', '')),
                str(r.get('m3ssc', '')),
                str(r.get('largo', '')),
                str(r.get('estado_madera', '')),
                str(r.get('codigo_destino', '')),
            )
            if clave_dedup in vistos:
                continue
            vistos.add(clave_dedup)
            datos_bn_dedup.append(r)
        duplicados = len(datos_bn) - len(datos_bn_dedup)
        if duplicados > 0:
            log.info(f"  🧹 Dedup: descartados {duplicados} registros duplicados (mismo folio+producto+m3+largo+estado+destino)")
        datos_bn = datos_bn_dedup

        guardar_csv(datos_bn, "BN", BASE_DIR)
        bn_ok = True
    else:
        log.warning("⚠️  Sin datos de Base 2 NOC")

    datos_tp = descargar_reporte(session, token, "TP", fecha_ini, fecha_fin)
    tp_ok = False
    if datos_tp:
        guardar_csv(datos_tp, "TP", BASE_DIR)
        tp_ok = True
    else:
        log.warning("⚠️  Sin datos de Tiempos Perdidos")

    if bn_ok and tp_ok:
        log.info("✅ Ambos archivos descargados correctamente")
    elif bn_ok or tp_ok:
        log.info("⚠️  Solo se descargó un archivo")
    else:
        log.error("❌ No se descargó ningún archivo")
        sys.exit(1)

    log.info("🎯 Proceso finalizado")
    log.info("=" * 60)


if __name__ == "__main__":
    main()
