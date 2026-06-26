import logging
from pathlib import Path

from exchangelib import Account, Message, Mailbox, FileAttachment

from config.config import config

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Resolución del responsable
# ---------------------------------------------------------------------------
def obtener_responsable(proveedor: str) -> str | None:
    """Busca el correo del responsable del proveedor (case-insensitive)."""
    clave = (proveedor or "").strip().lower()
    correo = config.responsables.get(clave)
    if not correo:
        logger.warning("Sin responsable definido para proveedor: '%s'", proveedor)
    return correo


# ---------------------------------------------------------------------------
# Envío del SWIFT de factura
# ---------------------------------------------------------------------------
def enviar_swift_factura(account: Account, proveedor: str,
                         ruta_pdf: Path, empresa_nombre: str,
                         importaciones: list[str]) -> bool:
    """
    Envía el SWIFT de factura al responsable correspondiente.
    """
    destinatario = obtener_responsable(proveedor)
    if not destinatario:
        notificar_area(
            account,
            asunto="SWIFT de factura sin responsable asignado",
            cuerpo=(f"El SWIFT del proveedor '{proveedor}' ({empresa_nombre}) "
                    f"no tiene responsable en la tabla. Archivo: {ruta_pdf.name}"),
        )
        return False

    imps = ", ".join(importaciones) if importaciones else "N/D"
    asunto = f"SWIFT de pago — {proveedor} — Importación(es): {imps}"
    cuerpo = (
        f"Buen día,\n\n"
        f"Se adjunta el comprobante SWIFT del pago al proveedor {proveedor} "
        f"de la empresa {empresa_nombre}.\n"
        f"Importación(es): {imps}\n\n"
        f"Este mensaje fue generado automáticamente.\n"
    )

    msg = Message(
        account=account,
        subject=asunto,
        body=cuerpo,
        to_recipients=[Mailbox(email_address=destinatario)],
    )
    with open(ruta_pdf, "rb") as f:
        msg.attach(FileAttachment(name=ruta_pdf.name, content=f.read()))

    msg.send()
    logger.info("SWIFT de factura enviado a %s (proveedor: %s)",
                destinatario, proveedor)
    return True


# ---------------------------------------------------------------------------
# Notificación de error / excepción al área
# ---------------------------------------------------------------------------
def notificar_area(account: Account, asunto: str, cuerpo: str) -> None:
    """Envía una notificación al correo del área definido en config."""
    try:
        msg = Message(
            account=account,
            subject=f"[Automatización SWIFT] {asunto}",
            body=cuerpo,
            to_recipients=[Mailbox(email_address=config.notificacion_area)],
        )
        msg.send()
        logger.info("Notificación enviada al área: %s", asunto)
    except Exception as e:  # noqa: BLE001 — no debe tumbar el proceso
        logger.error("No se pudo enviar la notificación al área: %s", e)