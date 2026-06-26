"""
Responsabilidades (según el plan de trabajo):
  - Desbloquear el PDF protegido con el NIT de la empresa (pikepdf).
  - Extraer los campos del SWIFT con texto posicional (pdfplumber):
        proveedor, monto, moneda, Interbank Settlement Date,
        lista de importaciones (Remittance Information).
"""

from __future__ import annotations

import re
import logging
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Optional

import pikepdf
import pdfplumber

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Estructura de datos del resultado
# ---------------------------------------------------------------------------

@dataclass
class DatosSwift:
    """Contenedor de los campos extraídos de un SWIFT.

    `incidencias` recoge los problemas detectados durante la extracción.
    Si la lista no está vacía, el documento NO es apto para validación
    automática y debe enviarse a revisión.

    IMPORTANTE sobre el Remittance:
      Lo que viene en el campo Remittance del SWIFT NO siempre es el número
      de importación. Puede ser:
        - número(s) de importación (5 dígitos, o IMP#### en John Uribe Telas)
        - número(s) de factura (alfanumérico, ej. 'LG26005ABC')
      Por eso se guarda en `remittance_tokens` SIN asumir su tipo. La fuente
      de verdad de las importaciones es el XLSB (validators.py); estos tokens
      solo sirven como pista y para verificación cruzada.
    """
    proveedor: Optional[str] = None
    moneda: Optional[str] = None
    monto: Optional[float] = None
    fecha_liquidacion: Optional[date] = None     # Interbank Settlement Date
    # Tokens crudos del Remittance, ya clasificados por formato:
    remittance_tokens: list[str] = field(default_factory=list)
    importaciones_remittance: list[str] = field(default_factory=list)
    facturas_remittance: list[str] = field(default_factory=list)
    formato: Optional[str] = None                # 'pacs008' | 'mt'
    # Campos auxiliares útiles para trazabilidad / cruce
    debtor_nit: Optional[str] = None
    debtor_nombre: Optional[str] = None
    uetr: Optional[str] = None
    instruction_id: Optional[str] = None
    remittance_raw: Optional[str] = None
    incidencias: list[str] = field(default_factory=list)

    @property
    def es_valido(self) -> bool:
        """True solo si no hay incidencias y los campos críticos existen."""
        criticos = [
            self.proveedor,
            self.moneda,
            self.monto,
            self.fecha_liquidacion,
        ]
        return not self.incidencias and all(c is not None for c in criticos)


# ---------------------------------------------------------------------------
# Desbloqueo del PDF
# ---------------------------------------------------------------------------

def desbloquear_pdf(ruta_origen: Path, password: str, ruta_destino: Path) -> Path:
    """Remueve la protección del PDF usando el NIT de la empresa como clave.

    Parameters
    ----------
    ruta_origen : Path
        PDF protegido (tal como se descargó del correo).
    password : str
        Contraseña del documento (NIT de la empresa identificada).
    ruta_destino : Path
        Dónde guardar la copia desbloqueada.

    Returns
    -------
    Path
        La ruta del PDF desbloqueado.

    Raises
    ------
    pikepdf.PasswordError
        Si el NIT entregado no abre el documento.
    """
    ruta_destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        with pikepdf.open(ruta_origen, password=password) as pdf:
            pdf.save(ruta_destino)
        logger.info("PDF desbloqueado: %s", ruta_destino.name)
        return ruta_destino
    except pikepdf.PasswordError:
        logger.error(
            "Contraseña incorrecta al desbloquear %s (NIT probado: %s)",
            ruta_origen.name, password,
        )
        raise


# ---------------------------------------------------------------------------
# Extracción de texto
# ---------------------------------------------------------------------------

def _extraer_texto(ruta_pdf: Path) -> str:
    """Devuelve el texto plano del SWIFT (todas las páginas concatenadas)."""
    partes: list[str] = []
    with pdfplumber.open(ruta_pdf) as pdf:
        for page in pdf.pages:
            txt = page.extract_text() or ""
            partes.append(txt)
    return "\n".join(partes)


# Patrones de campo. Los SWIFT vienen como "Etiqueta:   valor" con relleno
# de espacios; capturamos el valor en la misma línea de la etiqueta.
_RE_FECHA = re.compile(r"Interbank Settlement Date:\s*(\d{4}-\d{2}-\d{2})")
_RE_MONTO = re.compile(r"Interbank Settlement Amount:\s*([A-Z]{3})\s*([\d.,]*)")
_RE_DEBTOR = re.compile(r"Debtor:\s*(\d+)")
_RE_UETR = re.compile(r"UETR:\s*([0-9a-fA-F-]{36})")
_RE_INSTR = re.compile(r"Instruction Identification:\s*(\S+)")
_RE_REMIT = re.compile(r"Remittance Information Unstructured:\s*(.+)")


def _parse_monto(moneda_raw: str, valor_raw: str, datos: DatosSwift) -> None:
    """Valida y normaliza el monto.

    Casos detectados en documentos reales:
      - "USD4663.21"  -> válido
      - "USD12108."   -> truncado en el origen: NO confiable -> incidencia
    """
    datos.moneda = moneda_raw or None

    v = (valor_raw or "").strip()
    # Truncado: termina en punto sin decimales, o vacío.
    if not v or v.endswith("."):
        datos.incidencias.append(
            f"Monto truncado o ausente en el SWIFT: '{moneda_raw}{valor_raw}'. "
            f"No es confiable para el cruce contra el archivo de control."
        )
        return

    # Normaliza separadores: quita separador de miles, conserva decimal.
    # En estos SWIFT el formato es punto decimal sin separador de miles.
    try:
        # Si aparecen ambos signos, asume coma de miles + punto decimal.
        if "," in v and "." in v:
            v = v.replace(",", "")
        elif v.count(",") == 1 and "." not in v:
            # Coma como decimal.
            v = v.replace(",", ".")
        datos.monto = float(v)
    except ValueError:
        datos.incidencias.append(f"Monto no parseable: '{moneda_raw}{valor_raw}'.")


def _parse_proveedor(texto: str, datos: DatosSwift) -> None:
    """Extrae el nombre del proveedor (bloque bajo 'Creditor:').

    El nombre del proveedor aparece en la línea siguiente al número de
    cuenta del Creditor. El banco parte nombre y dirección en varias
    líneas con cortes a media palabra, por lo que se toma únicamente la
    PRIMERA línea de texto del bloque (el nombre), no la dirección.
    """
    lineas = texto.splitlines()
    for i, linea in enumerate(lineas):
        if re.match(r"\s*Creditor:\s*\S+", linea):
            # La línea inmediatamente siguiente es el nombre del proveedor.
            if i + 1 < len(lineas):
                nombre = lineas[i + 1].strip()
                if nombre:
                    datos.proveedor = nombre
            break

    if not datos.proveedor:
        datos.incidencias.append("No se pudo extraer el nombre del proveedor (Creditor).")


# Palabras de conexión que aparecen en el Remittance y NO son códigos.
_STOPWORDS_REMIT = {
    "pago", "pagos", "de", "del", "la", "el", "los", "las",
    "importacion", "importaciones", "importación", "importaciónes",
    "factura", "facturas", "b", "y", "abono",
}


def _clasificar_token(tok: str) -> Optional[str]:
    """Clasifica un token del Remittance como 'importacion', 'factura' o None.

    Reglas confirmadas con documentos reales:
      - Importación John Uribe Telas: 'IMP' + 4 dígitos  -> importacion
      - Importación estándar: exactamente 5 dígitos       -> importacion
      - Factura: alfanumérico mixto (letras+dígitos) o
        numérico de longitud distinta a 5                 -> factura
      - Conectores / palabras                              -> None
    """
    t = tok.strip()
    if not t or t.lower() in _STOPWORDS_REMIT:
        return None
    if not any(ch.isdigit() for ch in t):
        return None  # palabra sin dígitos (parte del nombre, etc.)

    # IMP#### (John Uribe Telas)
    if re.fullmatch(r"[Ii][Mm][Pp]\d{4}", t):
        return "importacion"
    # 5 dígitos exactos => importación estándar
    if re.fullmatch(r"\d{5}", t):
        return "importacion"
    # Resto con dígitos => se trata como factura (alfanumérico o numérico
    # de otra longitud, ej. 'LG26005ABC', 'D2604085', '060126523')
    return "factura"


def _parse_remittance(remittance: str, datos: DatosSwift) -> None:
    """Tokeniza y clasifica el contenido del Remittance.

    No asume que el contenido sean importaciones: los separa en
    `importaciones_remittance` y `facturas_remittance` según formato.
    La verdad final de las importaciones la determina validators.py
    contra el XLSB; esto es solo una pista y base de verificación cruzada.
    """
    datos.remittance_raw = remittance
    if not remittance:
        datos.incidencias.append("Remittance Information vacío.")
        return

    tokens = re.findall(r"[A-Za-z0-9]+", remittance)
    for tok in tokens:
        tipo = _clasificar_token(tok)
        if tipo == "importacion":
            datos.importaciones_remittance.append(tok)
            datos.remittance_tokens.append(tok)
        elif tipo == "factura":
            datos.facturas_remittance.append(tok)
            datos.remittance_tokens.append(tok)

    if not datos.remittance_tokens:
        datos.incidencias.append(
            f"No se identificó ningún código en Remittance: '{remittance}'."
        )


def _detectar_formato(texto: str) -> str:
    """Distingue el formato del SWIFT.

    - 'pacs008': layout 'Etiqueta: valor' con 'Interbank Settlement Date'.
    - 'mt'     : layout MT con 'Value Date/Currency/Interbank Settled Amount'
                 y campos separados (Date:, Currency:, Amount:). Usado en
                 los pagos en EUR.
    """
    if "Interbank Settlement Date:" in texto:
        return "pacs008"
    if "Interbank Settled Amount" in texto or "Details of payment" in texto:
        return "mt"
    # Fallback: si trae el patrón de fecha pacs008, asúmelo.
    return "pacs008"


# --- Patrones formato MT (pagos EUR / CELITA) ---
_RE_MT_DATE = re.compile(r"Date\s*:\s*(\d{8})")
_RE_MT_CCY = re.compile(r"Currency\s*:\s*([A-Z]{3})")
_RE_MT_AMT = re.compile(r"Amount\s*:\s*([\d.,]+)")
_RE_MT_BENEF = re.compile(r"Beneficiary Customer.*?\n.*?\n\s*(.+)", re.IGNORECASE)
_RE_MT_RFB = re.compile(r"/RFB/(.+)")
_RE_MT_ORDER = re.compile(r"Ordering Customer")


def _parse_monto_mt(valor_raw: str, datos: DatosSwift) -> None:
    """Parsea monto formato MT: '167,375.50' (coma miles, punto decimal)."""
    v = (valor_raw or "").strip()
    if not v or v.endswith("."):
        datos.incidencias.append(f"Monto truncado o ausente (MT): '{valor_raw}'.")
        return
    try:
        datos.monto = float(v.replace(",", ""))
    except ValueError:
        datos.incidencias.append(f"Monto no parseable (MT): '{valor_raw}'.")


# Fragmentos de texto de fondo (sello/marca de agua del banco) que se
# intercalan en el layout MT y deben descartarse al buscar nombres.
_RUIDO_MT = {
    "vigilado", "de colombia", "bancolombia s.a", "bancolombia s.a.",
    "superintendencia financiera", "establecimiento bancario",
}


def _es_ruido_mt(linea: str) -> bool:
    l = linea.strip().lower()
    return any(r in l for r in _RUIDO_MT)


def _es_linea_cuenta_mt(linea: str) -> bool:
    """True si la línea contiene un identificador de cuenta MT.

    El layout intercala fragmentos del sello del banco al inicio de la
    línea (ej. 'IV /PT5000...', 'N A /NIDN811...'), por eso no basta con
    startswith('/'). Buscamos el patrón de cuenta en cualquier posición.
    """
    return bool(re.search(r"/(PT|NIDN|[A-Z]{2}\d|RFB)", linea)) or "/" in linea.strip()[:6]


def _nombre_tras_cuenta(lineas: list[str], seccion: str) -> Optional[str]:
    """En layout MT, devuelve el nombre que sigue a la línea de cuenta.

    Bajo el encabezado `seccion` (ej. 'Beneficiary Customer'), localiza la
    primera línea de cuenta y devuelve la siguiente línea de texto que sea
    un nombre válido, ignorando el texto de fondo del banco. Las líneas de
    cuenta pueden traer prefijos de ruido pegados.
    """
    for i, linea in enumerate(lineas):
        if seccion in linea:
            vio_cuenta = False
            for j in range(i + 1, min(i + 10, len(lineas))):
                cand = lineas[j].strip()
                if not cand or _es_ruido_mt(cand):
                    continue
                if _es_linea_cuenta_mt(cand):
                    vio_cuenta = True
                    continue
                if vio_cuenta:
                    # Limpia posibles prefijos de ruido de 1-3 chars + espacio.
                    return re.sub(r"^[A-Z]{1,3}\s+(?=[A-Z])", "", cand).strip()
            break
    return None


def _extraer_mt(texto: str, datos: DatosSwift) -> None:
    """Extrae campos de un SWIFT formato MT (típicamente pagos EUR)."""
    datos.formato = "mt"
    lineas = texto.splitlines()

    # Fecha: AAAAMMDD
    m = _RE_MT_DATE.search(texto)
    if m:
        try:
            datos.fecha_liquidacion = datetime.strptime(m.group(1), "%Y%m%d").date()
        except ValueError:
            datos.incidencias.append(f"Fecha MT inválida: '{m.group(1)}'.")
    else:
        datos.incidencias.append("No se encontró fecha (MT Date).")

    # Moneda
    m = _RE_MT_CCY.search(texto)
    if m:
        datos.moneda = m.group(1)
    else:
        datos.incidencias.append("No se encontró moneda (MT Currency).")

    # Monto
    m = _RE_MT_AMT.search(texto)
    if m:
        _parse_monto_mt(m.group(1), datos)
    else:
        datos.incidencias.append("No se encontró monto (MT Amount).")

    # Proveedor (beneficiario): la línea de cuenta empieza con '/PT' o '/'
    # seguida del nombre. Buscamos bajo 'Beneficiary Customer' la primera
    # línea que empiece con '/' (cuenta) y tomamos la siguiente como nombre.
    datos.proveedor = _nombre_tras_cuenta(lineas, "Beneficiary Customer")
    if not datos.proveedor:
        datos.incidencias.append("No se pudo extraer el beneficiario (MT).")

    # Debtor (Ordering Customer): mismo patrón, línea de cuenta '/NIDN...'.
    datos.debtor_nombre = _nombre_tras_cuenta(lineas, "Ordering Customer")

    # Remittance: /RFB/...
    m = _RE_MT_RFB.search(texto)
    _parse_remittance(m.group(1).strip() if m else "", datos)


def extraer_datos_swift(ruta_pdf: Path) -> DatosSwift:
    """Extrae todos los campos relevantes de un SWIFT ya desbloqueado.

    Detecta automáticamente el formato (pacs.008 vs MT) y delega.
    Nunca lanza excepción por un campo faltante: registra la incidencia
    en `DatosSwift.incidencias` y continúa.
    """
    datos = DatosSwift()
    texto = _extraer_texto(ruta_pdf)
    formato = _detectar_formato(texto)

    if formato == "mt":
        _extraer_mt(texto, datos)
    else:
        _extraer_pacs008(texto, datos)

    if datos.incidencias:
        logger.warning(
            "SWIFT %s (%s) con %d incidencia(s): %s",
            ruta_pdf.name, datos.formato, len(datos.incidencias),
            "; ".join(datos.incidencias),
        )
    else:
        logger.info("SWIFT %s (%s) extraído sin incidencias.", ruta_pdf.name, datos.formato)

    return datos


def _extraer_pacs008(texto: str, datos: DatosSwift) -> None:
    """Extrae campos de un SWIFT formato pacs.008 (layout 'Etiqueta: valor')."""
    datos.formato = "pacs008"

    # Fecha de liquidación (Interbank Settlement Date)
    m = _RE_FECHA.search(texto)
    if m:
        try:
            datos.fecha_liquidacion = datetime.strptime(m.group(1), "%Y-%m-%d").date()
        except ValueError:
            datos.incidencias.append(f"Fecha de liquidación inválida: '{m.group(1)}'.")
    else:
        datos.incidencias.append("No se encontró Interbank Settlement Date.")

    # Monto y moneda
    m = _RE_MONTO.search(texto)
    if m:
        _parse_monto(m.group(1), m.group(2), datos)
    else:
        datos.incidencias.append("No se encontró Interbank Settlement Amount.")

    # Proveedor
    _parse_proveedor(texto, datos)

    # Remittance (clasificado en importaciones/facturas)
    m = _RE_REMIT.search(texto)
    _parse_remittance(m.group(1).strip() if m else "", datos)

    # Auxiliares
    m = _RE_DEBTOR.search(texto)
    if m:
        datos.debtor_nit = m.group(1)
        lineas = texto.splitlines()
        for i, linea in enumerate(lineas):
            if re.match(rf"\s*Debtor:\s*{datos.debtor_nit}", linea):
                if i + 1 < len(lineas):
                    datos.debtor_nombre = lineas[i + 1].strip()
                break

    m = _RE_UETR.search(texto)
    if m:
        datos.uetr = m.group(1)
    m = _RE_INSTR.search(texto)
    if m:
        datos.instruction_id = m.group(1)


# ---------------------------------------------------------------------------
# Prueba manual con los SWIFT de ejemplo (no se ejecuta en producción)
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import sys

    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")

    for ruta in sys.argv[1:]:
        p = Path(ruta)
        print(f"\n=== {p.name} ===")
        d = extraer_datos_swift(p)
        print(f"  Formato          : {d.formato}")
        print(f"  Empresa (Debtor) : {d.debtor_nombre} (NIT {d.debtor_nit})")
        print(f"  Proveedor        : {d.proveedor}")
        print(f"  Moneda / Monto   : {d.moneda} {d.monto}")
        print(f"  Fecha liquidación: {d.fecha_liquidacion}")
        print(f"  Remittance raw   : {d.remittance_raw!r}")
        print(f"  Import. (remit)  : {d.importaciones_remittance}")
        print(f"  Facturas (remit) : {d.facturas_remittance}")
        print(f"  ¿Válido?         : {d.es_valido}")
        if d.incidencias:
            print("  INCIDENCIAS:")
            for inc in d.incidencias:
                print(f"    - {inc}")