"""
Reglas de negocio que cruzan un SWIFT contra la cuenta de compensación
(archivo XLSB de control) y contra la proyección semanal.
"""

from __future__ import annotations

import re
import logging
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from difflib import SequenceMatcher
from pathlib import Path
from typing import Optional

import openpyxl
from pyxlsb import open_workbook

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------

# Mapa NIT de la empresa (debtor) -> nombre de hoja en el XLSB.
HOJA_POR_NIT = {
    "10400920": "COM",
    "10401772": "JU ",   # ojo: el nombre de la hoja trae un espacio final
}

UMBRAL_SIMILITUD_PROVEEDOR = 0.80   # 80% de coincidencia en el nombre
TOLERANCIA_MONTO = 0.02             # 2% de holgura por redondeos/cargos
VENTANA_DIAS_FECHA = 5              # match dentro de +/- N días

# --- Proyección semanal (xlsx) ---
# La hoja de la semana lleva la fecha de la proyección como nombre
# (ej. 'JUNIO 17'). Se localiza por configuración o heurística.
# Encabezados esperados en esa hoja (la fila de títulos puede variar de
# posición; se detecta buscando 'PROVEEDOR' y 'VALOR A PAGAR').
PROY_COL_PROVEEDOR = "PROVEEDOR"
PROY_COL_IMPO = "NRO. IMPO"
PROY_COL_VALOR = "VALOR A PAGAR"
PROY_COL_MONEDA = "MONEDA"


# ---------------------------------------------------------------------------
# Estructuras
# ---------------------------------------------------------------------------

@dataclass
class FilaCompensacion:
    fecha: Optional[date]
    detalle: str
    proveedor: str          # parte de DETALLE antes del '#'
    importacion: str        # parte de DETALLE despues del '#'
    debito: Optional[float]
    hoja: str
    fila_idx: int


@dataclass
class ResultadoCruce:
    es_factura: bool = False
    importaciones: list[str] = field(default_factory=list)
    filas_match: list[FilaCompensacion] = field(default_factory=list)
    monto_xlsb: Optional[float] = None
    incidencias: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Utilidades de normalización y comparación
# ---------------------------------------------------------------------------

def _xldate(n) -> Optional[date]:
    """Convierte serial de fecha de Excel a date."""
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(n))).date()
    except (TypeError, ValueError):
        return None


def normalizar_nombre(nombre: str) -> str:
    """Normaliza un nombre de proveedor para comparar.

    Minúsculas, sin acentos básicos, sin sufijos societarios, sin
    paréntesis, solo letras/números y espacios colapsados.
    """
    if not nombre:
        return ""
    s = nombre.lower()
    # Quitar contenido entre paréntesis (ej. 'm v 56 footwear (gagier)').
    s = re.sub(r"\(.*?\)", " ", s)
    # Acentos comunes.
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
        s = s.replace(a, b)
    # Sufijos / ruido societario.
    for suf in ("co ltd", "co limited", "limited", "ltd", "pvt", "corp",
                "corporation", "inc", "s a s", "s.a.s", "s.a", "sa",
                "import & export", "import and export", "co", "company"):
        s = re.sub(rf"\b{re.escape(suf)}\b", " ", s)
    # Solo alfanumérico + espacios.
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def similitud_nombre(a: str, b: str) -> float:
    """Similitud 0..1 entre dos nombres de proveedor normalizados.

    Combina ratio de secuencia con solape de tokens, para tolerar
    truncamientos (ej. 'JIANGSU PINYTEX TEXTILE DYEING ANDF') y
    palabras extra.
    """
    na, nb = normalizar_nombre(a), normalizar_nombre(b)
    if not na or not nb:
        return 0.0
    ratio = SequenceMatcher(None, na, nb).ratio()
    ta, tb = set(na.split()), set(nb.split())
    if not ta or not tb:
        return ratio
    interseccion = ta & tb
    # Solape relativo al conjunto MÁS PEQUEÑO: si todos los tokens del
    # nombre más corto aparecen en el más largo (caso truncamiento o
    # nombre comercial abreviado), el solape es 1.0.
    solape_min = len(interseccion) / min(len(ta), len(tb))
    # Solape relativo al MAYOR: penaliza nombres totalmente distintos.
    solape_max = len(interseccion) / max(len(ta), len(tb))
    # Combinación: prioriza subconjuntos pero exige al menos algo de solape
    # con el conjunto grande para evitar falsos positivos de 1 token.
    solape = solape_min if (len(interseccion) >= 2 or solape_max >= 0.5) else solape_max
    return max(ratio, solape)


def montos_coinciden(a: float, b: float, tol: float = TOLERANCIA_MONTO) -> bool:
    if a is None or b is None:
        return False
    if a == 0 or b == 0:
        return abs(a - b) < 0.01
    return abs(a - b) / max(abs(a), abs(b)) <= tol


# ---------------------------------------------------------------------------
# Carga e indexado del XLSB
# ---------------------------------------------------------------------------

_RE_DETALLE = re.compile(r"^(?P<prov>.*?)#\s*(?P<imp>\S+)?\s*$")


def cargar_cuenta_compensacion(
    ruta_xlsb: Path,
    hojas: Optional[list[str]] = None,
) -> dict[str, list[FilaCompensacion]]:
    """Lee el XLSB y devuelve, por hoja, las filas con '#' en DETALLE.

    Solo conserva filas con importación parseable. La columna DETALLE es
    la índice 4 (0-based) según la estructura observada:
    FORMULARIO(0) FECHA(1) EMPRESA(2) INDICA(3) DETALLE(4) DEBITO(5) ...
    """
    hojas = hojas or list(HOJA_POR_NIT.values())
    resultado: dict[str, list[FilaCompensacion]] = {}

    with open_workbook(str(ruta_xlsb)) as wb:
        disponibles = set(wb.sheets)
        for hoja in hojas:
            if hoja not in disponibles:
                logger.warning("Hoja '%s' no existe en el XLSB.", hoja)
                continue
            filas: list[FilaCompensacion] = []
            with wb.get_sheet(hoja) as s:
                for i, row in enumerate(s.rows()):
                    vals = [c.v for c in row]
                    detalle = vals[4] if len(vals) > 4 else None
                    if not (isinstance(detalle, str) and "#" in detalle):
                        continue
                    m = _RE_DETALLE.match(detalle.strip())
                    if not m or not m.group("imp"):
                        continue
                    prov = m.group("prov").strip()
                    imp = m.group("imp").strip()
                    fecha = _xldate(vals[1]) if len(vals) > 1 else None
                    debito = None
                    if len(vals) > 5 and isinstance(vals[5], (int, float)):
                        debito = float(vals[5])
                    filas.append(FilaCompensacion(
                        fecha=fecha, detalle=detalle.strip(), proveedor=prov,
                        importacion=imp, debito=debito, hoja=hoja, fila_idx=i,
                    ))
            resultado[hoja] = filas
            logger.info("Hoja '%s': %d filas con importación indexadas.", hoja, len(filas))
    return resultado


# ---------------------------------------------------------------------------
# Resolución de importaciones (cruce principal)
# ---------------------------------------------------------------------------

def _subset_suma(
    filas: list[FilaCompensacion],
    objetivo: float,
    tol_centavos: int = 2,
) -> Optional[list[FilaCompensacion]]:
    """Busca un subconjunto de `filas` cuyos DEBITO sumen `objetivo`.

    Trabaja en centavos (enteros) para evitar errores de coma flotante.
    Estrategia:
      1. Si la suma de TODAS las filas ya cuadra, devuelve todas (caso
         más común: el pago cubre todas las importaciones del proveedor).
      2. Si no, búsqueda subset-sum por bitmask acotada.
    Prefiere el subconjunto de mayor cardinalidad que cuadre.

    Devuelve la lista de filas o None si ningún subconjunto cuadra.
    """
    usables = [f for f in filas if f.debito is not None]
    if not usables:
        return None

    cent = [round(f.debito * 100) for f in usables]
    obj = round(objetivo * 100)

    # 1) ¿Suman todas?
    if abs(sum(cent) - obj) <= tol_centavos:
        return usables

    n = len(usables)
    # Acotar la explosión combinatoria.
    if n > 22:
        logger.warning("subset-sum: %d filas, demasiado grande; se omite.", n)
        return None

    mejor: Optional[list[int]] = None
    for mask in range(1, 1 << n):
        s = 0
        for i in range(n):
            if mask & (1 << i):
                s += cent[i]
        if abs(s - obj) <= tol_centavos:
            indices = [i for i in range(n) if mask & (1 << i)]
            if mejor is None or len(indices) > len(mejor):
                mejor = indices

    if mejor is None:
        return None
    return [usables[i] for i in mejor]


def resolver_importaciones(datos_swift, indice: dict[str, list[FilaCompensacion]]) -> ResultadoCruce:
    """Encuentra las importaciones reales de un SWIFT en la cuenta de compensación.

    Estrategia:
      1. Elegir la hoja según el NIT del debtor (empresa).
      2. Filtrar filas por proveedor (similitud >= 80%) y fecha (+/- ventana).
      3. De esas, priorizar las que individualmente o sumadas coincidan en
         monto con el SWIFT. Si el Remittance trae importaciones, se usan
         para confirmar/ordenar.
      4. es_factura = hubo match contra la cuenta de compensación.

    Devuelve ResultadoCruce con las importaciones a usar en el renombrado.
    """
    res = ResultadoCruce()

    nit = datos_swift.debtor_nit
    hoja = HOJA_POR_NIT.get(nit) if nit else None

    # Si no hay NIT (caso MT/EUR sin debtor confiable), buscar en todas.
    hojas_buscar = [hoja] if hoja else list(indice.keys())
    if not hoja:
        logger.info("Sin NIT confiable; se buscará en todas las hojas.")

    candidatas: list[FilaCompensacion] = []
    for h in hojas_buscar:
        for fila in indice.get(h, []):
            # Filtro por fecha.
            if datos_swift.fecha_liquidacion and fila.fecha:
                if abs((fila.fecha - datos_swift.fecha_liquidacion).days) > VENTANA_DIAS_FECHA:
                    continue
            # Filtro por proveedor.
            sim = similitud_nombre(datos_swift.proveedor or "", fila.proveedor)
            if sim >= UMBRAL_SIMILITUD_PROVEEDOR:
                candidatas.append(fila)

    if not candidatas:
        res.incidencias.append(
            "Sin coincidencias en la cuenta de compensación "
            f"(proveedor='{datos_swift.proveedor}', fecha={datos_swift.fecha_liquidacion}). "
            "Se trata como pago que no es de factura."
        )
        # Fallback: usar importaciones del Remittance si existen.
        if datos_swift.importaciones_remittance:
            res.importaciones = list(datos_swift.importaciones_remittance)
        return res

    # Hubo match de proveedor+fecha. Ahora desambiguar por monto vía
    # subset-sum: buscar el subconjunto de filas cuyos DEBITO sumen el
    # monto del SWIFT. Esto separa proveedores que comparten una palabra
    # (ej. 'shaoxing naying' vs 'shaoxing jinzhou') porque solo el
    # subconjunto correcto cuadra el monto.
    if datos_swift.monto is not None:
        subset = _subset_suma(candidatas, datos_swift.monto)
        if subset is not None:
            res.es_factura = True
            res.filas_match = subset
            res.importaciones = [f.importacion for f in subset]
            res.monto_xlsb = sum(f.debito for f in subset if f.debito)
            return _ordenar_resultado(res, datos_swift)

        # No se pudo cuadrar el monto con ningún subconjunto -> revisión.
        res.incidencias.append(
            f"Proveedor coincide pero ningún subconjunto de importaciones suma "
            f"el monto del SWIFT ({datos_swift.monto}). "
            f"Candidatas: {[(f.importacion, f.debito) for f in candidatas]}. "
            f"REQUIERE REVISIÓN MANUAL."
        )
        # es_factura queda como vino (hubo match de proveedor) pero sin
        # importaciones confiables: el orquestador lo manda a revisión.
        res.es_factura = True
        return res

    # Monto no disponible (ej. SWIFT truncado). No se puede aplicar
    # subset-sum. Si hay una única candidata, se usa; si hay varias,
    # va a revisión.
    res.es_factura = True
    if len(candidatas) == 1:
        res.filas_match = candidatas
        res.importaciones = [candidatas[0].importacion]
        res.monto_xlsb = candidatas[0].debito
        res.incidencias.append(
            "Monto del SWIFT no disponible (truncado); se tomó la única "
            "fila que coincide en proveedor+fecha. Verificar."
        )
        return _ordenar_resultado(res, datos_swift)

    res.incidencias.append(
        "Monto del SWIFT no disponible y hay varias filas candidatas; "
        "no se puede desambiguar. REQUIERE REVISIÓN MANUAL."
    )
    return res


def _ordenar_resultado(res: ResultadoCruce, datos_swift) -> ResultadoCruce:
    """Verificación cruzada y orden estable de las importaciones."""
    # Dedup conservando orden.
    vistos, orden = set(), []
    for imp in res.importaciones:
        if imp not in vistos:
            vistos.add(imp)
            orden.append(imp)
    res.importaciones = orden

    # Verificación cruzada con lo que traía el Remittance (si eran importaciones).
    if datos_swift.importaciones_remittance:
        rem = set(datos_swift.importaciones_remittance)
        xls = set(res.importaciones)
        faltan_en_xlsb = rem - xls
        if faltan_en_xlsb:
            res.incidencias.append(
                f"El Remittance traía importaciones no halladas en el XLSB: "
                f"{sorted(faltan_en_xlsb)}."
            )
    return res


# ---------------------------------------------------------------------------
# Pago EUR (proyección semanal)
# ---------------------------------------------------------------------------

@dataclass
class FilaProyeccion:
    proveedor: str
    importacion: str
    valor: Optional[float]
    moneda: str
    fila_idx: int


@dataclass
class ResultadoEur:
    """Resultado de validar un SWIFT EUR contra la proyección de la semana."""
    procesable: bool = False          # ¿se debe procesar este SWIFT EUR?
    hay_eur_en_proyeccion: bool = False
    importaciones: list[str] = field(default_factory=list)
    valor_proyeccion: Optional[float] = None
    filas_match: list[FilaProyeccion] = field(default_factory=list)
    incidencias: list[str] = field(default_factory=list)


def _norm_header(s) -> str:
    return re.sub(r"\s+", " ", str(s or "").replace("\xa0", " ")).strip().upper()


def _localizar_columnas_proy(ws) -> Optional[tuple[int, dict[str, int]]]:
    """Encuentra la fila de encabezados y el índice de cada columna clave.

    Devuelve (idx_fila_encabezado, {nombre_col: idx}) o None si no la halla.
    Busca en las primeras filas una que contenga 'PROVEEDOR' y 'VALOR A PAGAR'.
    """
    objetivo = {
        _norm_header(PROY_COL_PROVEEDOR): "proveedor",
        _norm_header(PROY_COL_IMPO): "importacion",
        _norm_header(PROY_COL_VALOR): "valor",
        _norm_header(PROY_COL_MONEDA): "moneda",
    }
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        headers = {_norm_header(c): j for j, c in enumerate(row) if c is not None}
        if _norm_header(PROY_COL_PROVEEDOR) in headers and _norm_header(PROY_COL_VALOR) in headers:
            cols = {dest: headers[h] for h, dest in objetivo.items() if h in headers}
            return i, cols
        if i > 10:
            break
    return None


def cargar_proyeccion_eur(
    ruta_proyeccion: Path,
    nombre_hoja: Optional[str] = None,
) -> list[FilaProyeccion]:
    """Lee los registros EUR de la hoja de la semana en la proyección.

    `nombre_hoja` debe ser la hoja que lleva la fecha de la proyección
    (ej. 'JUNIO 17'). Si no se indica, se usa la primera hoja del libro.

    Aplica arrastre de proveedor para celdas combinadas (cuando una
    importación deja la celda de proveedor vacía, hereda la de arriba).
    Solo conserva filas con MONEDA = EUR.
    """
    wb = openpyxl.load_workbook(ruta_proyeccion, read_only=True, data_only=True)
    hoja = nombre_hoja or wb.sheetnames[0]
    if hoja not in wb.sheetnames:
        logger.error("La hoja '%s' no existe en la proyección. Hojas: %s",
                     hoja, wb.sheetnames)
        return []

    ws = wb[hoja]
    loc = _localizar_columnas_proy(ws)
    if not loc:
        logger.error("No se hallaron los encabezados en la hoja '%s'.", hoja)
        return []
    fila_hdr, cols = loc

    filas: list[FilaProyeccion] = []
    last_prov = None
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i <= fila_hdr:
            continue
        r = list(row)

        def get(col):
            idx = cols.get(col)
            return r[idx] if idx is not None and idx < len(r) else None

        prov = get("proveedor")
        if prov:
            last_prov = prov
        prov = prov or last_prov

        moneda = get("moneda")
        if not moneda or "EUR" not in str(moneda).upper():
            continue

        impo = get("importacion")
        valor = get("valor")
        valor_f = float(valor) if isinstance(valor, (int, float)) else None
        filas.append(FilaProyeccion(
            proveedor=str(prov or "").strip(),
            importacion=str(impo).strip() if impo is not None else "",
            valor=valor_f,
            moneda=str(moneda).strip(),
            fila_idx=i,
        ))
    logger.info("Proyección '%s': %d registros EUR.", hoja, len(filas))
    return filas


def verificar_pago_eur(
    datos_swift,
    proyeccion_eur: list[FilaProyeccion],
) -> ResultadoEur:
    """Valida un SWIFT EUR contra la proyección de la semana.

    Reglas de negocio:
      - Si la moneda no es EUR, no aplica (procesable=True, sin cambios).
      - Si la proyección de la semana NO tiene registros EUR, ningún SWIFT
        EUR se procesa (procesable=False -> revisión).
      - Si tiene registros EUR, se busca por proveedor (>=80%) el subconjunto
        de importaciones cuyo VALOR A PAGAR sume el valor del SWIFT. Si
        cuadra, esas son las importaciones; si no, va a revisión.
    """
    res = ResultadoEur()

    if (datos_swift.moneda or "").upper() != "EUR":
        res.procesable = True
        return res

    if not proyeccion_eur:
        res.hay_eur_en_proyeccion = False
        res.incidencias.append(
            "La proyección de la semana no tiene registros EUR; "
            "el SWIFT EUR no se procesa (revisión)."
        )
        return res

    res.hay_eur_en_proyeccion = True

    # Candidatas por proveedor (>=80% de similitud).
    candidatas = [
        f for f in proyeccion_eur
        if similitud_nombre(datos_swift.proveedor or "", f.proveedor) >= UMBRAL_SIMILITUD_PROVEEDOR
    ]

    if not candidatas:
        res.incidencias.append(
            f"No hay registro EUR en la proyección para el proveedor "
            f"'{datos_swift.proveedor}'. El SWIFT EUR va a revisión."
        )
        return res

    # Subset-sum sobre VALOR A PAGAR para hallar las importaciones del pago.
    if datos_swift.monto is not None:
        subset = _subset_suma_proy(candidatas, datos_swift.monto)
        if subset is not None:
            res.procesable = True
            res.filas_match = subset
            res.importaciones = [f.importacion for f in subset if f.importacion]
            res.valor_proyeccion = sum(f.valor for f in subset if f.valor)
            return res

    res.incidencias.append(
        f"Proveedor coincide en la proyección EUR pero ningún subconjunto de "
        f"importaciones suma el valor del SWIFT ({datos_swift.monto}). "
        f"Candidatas: {[(f.importacion, f.valor) for f in candidatas]}. "
        f"REQUIERE REVISIÓN."
    )
    return res


def _subset_suma_proy(
    filas: list[FilaProyeccion],
    objetivo: float,
    tol_centavos: int = 2,
) -> Optional[list[FilaProyeccion]]:
    """Subset-sum sobre el VALOR A PAGAR de filas de la proyección."""
    usables = [f for f in filas if f.valor is not None]
    if not usables:
        return None
    cent = [round(f.valor * 100) for f in usables]
    obj = round(objetivo * 100)

    if abs(sum(cent) - obj) <= tol_centavos:
        return usables

    n = len(usables)
    if n > 22:
        logger.warning("subset-sum EUR: %d filas, demasiado grande; se omite.", n)
        return None

    mejor: Optional[list[int]] = None
    for mask in range(1, 1 << n):
        s = sum(cent[i] for i in range(n) if mask & (1 << i))
        if abs(s - obj) <= tol_centavos:
            idx = [i for i in range(n) if mask & (1 << i)]
            if mejor is None or len(idx) > len(mejor):
                mejor = idx
    return [usables[i] for i in mejor] if mejor else None


# ---------------------------------------------------------------------------
# Prueba manual
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import sys
    from pdf_handler import extraer_datos_swift

    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")

    ruta_xlsb = Path(sys.argv[1])
    print("Cargando cuenta de compensación...")
    indice = cargar_cuenta_compensacion(ruta_xlsb)

    for ruta in sys.argv[2:]:
        p = Path(ruta)
        d = extraer_datos_swift(p)
        print(f"\n=== {p.name} ===")
        print(f"  Proveedor (SWIFT): {d.proveedor} | {d.moneda} {d.monto} | {d.fecha_liquidacion}")
        print(f"  Remittance import: {d.importaciones_remittance}  facturas: {d.facturas_remittance}")
        r = resolver_importaciones(d, indice)
        print(f"  --> es_factura      : {r.es_factura}")
        print(f"  --> importaciones   : {r.importaciones}")
        print(f"  --> monto XLSB      : {r.monto_xlsb}")
        if r.filas_match:
            for f in r.filas_match:
                print(f"        [{f.hoja}] {f.detalle}  DEB={f.debito}  ({f.fecha})")
        if r.incidencias:
            for inc in r.incidencias:
                print(f"  !! {inc}")