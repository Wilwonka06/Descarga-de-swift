"""
Construcción de rutas dinámicas, creación de jerarquía de carpetas,
renombramiento y almacenamiento de documentos financieros.

Estructura destino:
  <RUTA_RAIZ>\CONTROL DE PAGOS <AÑO>\<TIPO>\<EMPRESA>\<MES_NUM.MES_NOMBRE>\<DIA MES_NOMBRE>\
"""

import shutil
import logging
from pathlib import Path
from datetime import date, datetime

logger = logging.getLogger(__name__)

# Meses en español, en mayúsculas, como aparecen en las carpetas reales.
MESES_ES = {
    1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL",
    5: "MAYO", 6: "JUNIO", 7: "JULIO", 8: "AGOSTO",
    9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE",
}

# Caracteres no permitidos en nombres de archivo Windows.
_CARS_INVALIDOS = '<>:"/\\|?*'


def _normalizar_fecha(fecha) -> date:
    """Acepta date, datetime o string ISO/varias y devuelve un date."""
    if isinstance(fecha, datetime):
        return fecha.date()
    if isinstance(fecha, date):
        return fecha
    if isinstance(fecha, str):
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
            try:
                return datetime.strptime(fecha.strip(), fmt).date()
            except ValueError:
                continue
        raise ValueError(f"Formato de fecha no reconocido: {fecha!r}")
    raise TypeError(f"Tipo de fecha no soportado: {type(fecha)}")


def construir_ruta(ruta_raiz, empresa: str, tipo_documento: str, fecha) -> Path:
    """
    Construye la ruta de carpeta destino (sin el nombre de archivo).
    """
    f = _normalizar_fecha(fecha)
    anio = f.year
    mes_nombre = MESES_ES[f.month]
    carpeta_mes = f"{f.month}.{mes_nombre}"      # ej. '6.JUNIO'
    carpeta_dia = f"{f.day} {mes_nombre}"         # ej. '24 JUNIO'

    ruta = (
        Path(ruta_raiz)
        / f"CONTROL DE PAGOS {anio}"
        / tipo_documento.upper()
        / empresa.upper()
        / carpeta_mes
        / carpeta_dia
    )
    logger.debug("Ruta construida: %s", ruta)
    return ruta


def asegurar_carpeta(ruta: Path) -> Path:
    """Crea la jerarquía completa de carpetas si no existe."""
    ruta = Path(ruta)
    try:
        ruta.mkdir(parents=True, exist_ok=True)
        logger.debug("Carpeta asegurada: %s", ruta)
    except OSError as e:
        logger.error("No se pudo crear la carpeta %s: %s", ruta, e)
        raise
    return ruta


def limpiar_nombre(texto: str) -> str:
    """Elimina caracteres inválidos para nombres de archivo de Windows."""
    limpio = "".join(c for c in str(texto) if c not in _CARS_INVALIDOS)
    return limpio.strip().rstrip(".")  # Windows no permite punto/espacio final


def construir_nombre_swift(importaciones, proveedor: str) -> str:
    """
    Nombre estándar: '<Importaciones>_<Proveedor>.pdf'.
    Múltiples importaciones separadas por espacio.
    """
    if isinstance(importaciones, (list, tuple)):
        imps = " ".join(str(i).strip() for i in importaciones if str(i).strip())
    else:
        imps = str(importaciones).strip()

    imps = limpiar_nombre(imps) or "SIN_IMPORTACION"
    prov = limpiar_nombre(proveedor) or "SIN_PROVEEDOR"
    return f"{imps}_{prov}.pdf"


def _ruta_sin_colision(destino: Path) -> Path:
    """Si el archivo ya existe, agrega sufijo _1, _2, ... para no sobrescribir."""
    if not destino.exists():
        return destino
    base, sufijo, i = destino.stem, destino.suffix, 1
    while True:
        candidato = destino.with_name(f"{base}_{i}{sufijo}")
        if not candidato.exists():
            logger.warning("Ya existía %s, se guardará como %s",
                           destino.name, candidato.name)
            return candidato
        i += 1


def almacenar(origen, carpeta_destino, nombre_archivo: str, mover: bool = True) -> Path:
    """
    Mueve (o copia) el archivo de origen a la carpeta destino con el nombre dado.
    Crea la carpeta si no existe y evita sobrescribir archivos existentes.
    """
    origen = Path(origen)
    if not origen.exists():
        raise FileNotFoundError(f"Archivo de origen no encontrado: {origen}")

    asegurar_carpeta(carpeta_destino)
    destino = _ruta_sin_colision(Path(carpeta_destino) / nombre_archivo)

    try:
        if mover:
            shutil.move(str(origen), str(destino))
        else:
            shutil.copy2(str(origen), str(destino))
    except OSError as e:
        logger.error("Error al %s %s -> %s: %s",
                     "mover" if mover else "copiar", origen, destino, e)
        raise

    logger.info("Documento almacenado: %s", destino)
    return destino


# ---------------------------------------------------------------------------
# Funciones de alto nivel: lo que main.py suele llamar directamente.
# ---------------------------------------------------------------------------

def almacenar_declaracion_liquidacion(origen, ruta_raiz, empresa, tipo_documento, fecha) -> Path:
    """
    Flujo simple (declaraciones/liquidaciones): construir ruta, crear carpeta,
    guardar conservando el nombre original del archivo.
    """
    carpeta = construir_ruta(ruta_raiz, empresa, tipo_documento, fecha)
    return almacenar(origen, carpeta, Path(origen).name, mover=True)


def almacenar_swift(origen, ruta_raiz, empresa, fecha, importaciones, proveedor) -> Path:
    """
    Flujo SWIFT: construir ruta desde el Interbank Settlement Date,
    renombrar con formato estándar y guardar.
    """
    carpeta = construir_ruta(ruta_raiz, empresa, "SWIFT", fecha)
    nombre = construir_nombre_swift(importaciones, proveedor)
    return almacenar(origen, carpeta, nombre, mover=True)


def mover_a_revision(origen, ruta_raiz, motivo: str = "") -> Path:
    """
    Mueve un documento que no pudo procesarse a una carpeta de revisión manual.
    Pensado para casos de EUR sin proyección o extracción fallida.
    """
    carpeta = Path(ruta_raiz) / "REVISION"
    asegurar_carpeta(carpeta)
    destino = almacenar(origen, carpeta, Path(origen).name, mover=True)
    logger.warning("Documento enviado a revisión (%s): %s", motivo or "sin motivo", destino)
    return destino