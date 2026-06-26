import logging
from logging.handlers import TimedRotatingFileHandler
import sys

from config.config import config
from exchangelib import Account, Configuration, Credentials, DELEGATE
from core import file_manager
from services import mailer
from core import pdf_handler
from core import validators


# ---------------------------------------------------------------------------
# Logging rotativo diario en la unidad compartida
# ---------------------------------------------------------------------------
def configurar_logging() -> None:
    config.ruta_log.parent.mkdir(parents=True, exist_ok=True)
    handler = TimedRotatingFileHandler(
        str(config.ruta_log), when="midnight", backupCount=30, encoding="utf-8"
    )
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
        handlers=[handler, logging.StreamHandler(sys.stdout)],
    )


logger = logging.getLogger("main")


# ---------------------------------------------------------------------------
# Conexión al buzón
# ---------------------------------------------------------------------------
def conectar_cuenta() -> Account:
    cfg_correo = config.correo
    creds = Credentials(
        username=cfg_correo["usuario"], password=cfg_correo["password"]
    )
    cfg = Configuration(server=cfg_correo["servidor"], credentials=creds)
    account = Account(
        primary_smtp_address=cfg_correo["direccion"],
        config=cfg, access_type=DELEGATE, autodiscover=False,
    )
    logger.info("Conectado al buzón %s", cfg_correo["direccion"])
    return account


# ---------------------------------------------------------------------------
# Identificación de la empresa desde el cuerpo del correo
# ---------------------------------------------------------------------------
def identificar_empresa(cuerpo_correo: str) -> str | None:
    cuerpo = (cuerpo_correo or "").lower()
    for key, datos in config.empresas.items():
        if any(ident in cuerpo for ident in datos["identificadores"]):
            return key
    return None


# ---------------------------------------------------------------------------
# Clasificación por nombre de archivo
# ---------------------------------------------------------------------------
def clasificar_archivo(nombre: str) -> str | None:
    nombre_lower = nombre.lower()
    for tipo, palabras in config.clasificacion.items():
        if any(p in nombre_lower for p in palabras):
            return tipo
    return None


# ---------------------------------------------------------------------------
# Procesamiento de un SWIFT individual
# ---------------------------------------------------------------------------
def procesar_swift(account: Account, ruta_desbloqueado, empresa_key: str) -> None:
    empresa = config.empresas[empresa_key]
    datos = pdf_handler.extraer_datos_swift(ruta_desbloqueado)

    if datos.get("campos_faltantes"):
        file_manager.mover_a_revision(
            ruta_desbloqueado, config.ruta_raiz,
            motivo=f"campos faltantes: {datos['campos_faltantes']}"
        )
        mailer.notificar_area(
            account, "SWIFT con campos faltantes",
            f"No se pudieron extraer {datos['campos_faltantes']} "
            f"de un SWIFT de {empresa['nombre']}."
        )
        return

    # Caso especial: pago en EUR
    if datos["moneda"] == "EUR":
        proyeccion = validators.consultar_proyeccion_eur(datos["settlement_date"])
        if not proyeccion["hay_pago_eur"]:
            logger.info("No hay pago EUR proyectado. SWIFT EUR a revisión.")
            file_manager.mover_a_revision(
                ruta_desbloqueado, config.ruta_raiz, motivo="EUR sin proyección"
            )
            return
        if not validators.monto_eur_coincide(datos["monto"], proyeccion["valores"]):
            logger.info("Monto EUR no coincide con proyección. A revisión.")
            file_manager.mover_a_revision(
                ruta_desbloqueado, config.ruta_raiz, motivo="EUR sin coincidencia"
            )
            return

    # ¿Es SWIFT de factura? Cruce contra compensación: proveedor + semana + valor
    es_factura = validators.es_swift_factura(
        datos["proveedor"], datos["monto"], empresa_key
    )

    # Renombrar y almacenar (ruta estándar AÑO/MES)
    ruta_guardado = file_manager.almacenar_swift(
        ruta_desbloqueado, 
        config.ruta_raiz, 
        empresa["carpeta_empresa"], 
        datos["settlement_date"], 
        datos["importaciones"], 
        datos["proveedor"]
    )

    if es_factura:
        mailer.enviar_swift_factura(
            account, datos["proveedor"], ruta_guardado,
            empresa["nombre"], datos["importaciones"]
        )
    else:
        logger.info("SWIFT no es factura — no se envía: %s", ruta_guardado.name)


# ---------------------------------------------------------------------------
# Declaraciones y liquidaciones: solo almacenar
# ---------------------------------------------------------------------------
def procesar_simple(ruta_desbloqueado, empresa_key: str, tipo_doc: str) -> None:
    from datetime import date
    empresa = config.empresas[empresa_key]
    file_manager.almacenar_declaracion_liquidacion(
        ruta_desbloqueado, 
        config.ruta_raiz, 
        empresa["carpeta_empresa"], 
        tipo_doc, 
        date.today()
    )


# ---------------------------------------------------------------------------
# Procesamiento de un correo completo
# ---------------------------------------------------------------------------
def procesar_correo(account: Account, correo) -> None:
    empresa_key = identificar_empresa(correo.text_body or correo.body)
    if not empresa_key:
        logger.warning("No se pudo identificar la empresa del correo: %s",
                       correo.subject)
        mailer.notificar_area(
            account, "Correo sin empresa identificable",
            f"Asunto: {correo.subject}"
        )
        return

    empresa = config.empresas[empresa_key]
    config.carpeta_temp.mkdir(parents=True, exist_ok=True)

    for adjunto in correo.attachments:
        if not adjunto.name.lower().endswith(".pdf"):
            continue

        ruta_temp = config.carpeta_temp / adjunto.name
        with open(ruta_temp, "wb") as f:
            f.write(adjunto.content)

        ruta_desbloq = config.carpeta_temp / f"unlocked_{adjunto.name}"
        try:
            pdf_handler.desbloquear_pdf(ruta_temp, empresa["nit"], ruta_desbloq)
        except Exception as e:  # noqa: BLE001
            logger.error("Error al desbloquear %s: %s", adjunto.name, e)
            mailer.notificar_area(
                account, "Error al desbloquear PDF",
                f"Archivo {adjunto.name} de {empresa['nombre']}: {e}"
            )
            continue

        tipo = clasificar_archivo(adjunto.name)
        if tipo == "SWIFT":
            procesar_swift(account, ruta_desbloq, empresa_key)
        elif tipo in ("DECLARACION", "LIQUIDACION"):
            procesar_simple(ruta_desbloq, empresa_key, tipo)
        else:
            logger.warning("Archivo sin clasificación: %s", adjunto.name)
            file_manager.mover_a_revision(
                ruta_desbloq, config.ruta_raiz, motivo="sin clasificación"
            )

    correo.is_read = True
    correo.save(update_fields=["is_read"])


# ---------------------------------------------------------------------------
# Punto de entrada
# ---------------------------------------------------------------------------
def main() -> None:
    # Si no existe el .ini, generarlo y detener para que el usuario lo complete
    if not config.existe():
        ruta = config.crear_plantilla()
        print(f"Se creó la plantilla de configuración: {ruta.absolute()}")
        print("Complete credenciales, NITs y rutas reales y vuelva a ejecutar.")
        sys.exit(0)

    if not config.cargar():
        print("ERROR: no se pudo leer config_swift.ini")
        sys.exit(1)

    configurar_logging()
    logger.info("===== INICIO DEL PROCESO SEMANAL =====")
    try:
        account = conectar_cuenta()
        no_leidos = account.inbox.filter(is_read=False)
        logger.info("Correos no leídos a procesar: %d", no_leidos.count())

        for correo in no_leidos:
            try:
                procesar_correo(account, correo)
            except Exception as e:  # noqa: BLE001 — un correo fallido no detiene el resto
                logger.exception("Error procesando correo '%s': %s",
                                 correo.subject, e)
                mailer.notificar_area(
                    account, "Error procesando correo",
                    f"Asunto: {correo.subject}\nError: {e}"
                )
    except Exception as e:  # noqa: BLE001
        logger.exception("Error fatal en el proceso: %s", e)
        sys.exit(1)
    finally:
        logger.info("===== FIN DEL PROCESO SEMANAL =====")


if __name__ == "__main__":
    main()