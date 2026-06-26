import argparse
import logging
import sys
from pathlib import Path
from typing import Iterable, Union

from pypdf import PdfReader, PdfWriter
from pypdf.errors import FileNotDecryptedError

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("desbloquear_pdf")


def unlock_pdf(
    input_path: Union[str, Path],
    output_path: Union[str, Path],
    passwords: Iterable[str],
) -> bool:
    """
    Intenta desbloquear un PDF probando una o varias contraseñas.

    Retorna True si lo logró (o si el PDF ya estaba sin contraseña),
    False si ninguna contraseña funcionó.
    """
    input_path = Path(input_path)
    output_path = Path(output_path)

    reader = PdfReader(str(input_path))

    if reader.is_encrypted:
        unlocked = False
        for pwd in passwords:
            try:
                # decrypt() retorna 0 si falló, 1 o 2 si funcionó (user/owner pwd)
                result = reader.decrypt(pwd)
                if result:
                    unlocked = True
                    log.info(f"  Contraseña correcta para '{input_path.name}'.")
                    break
            except Exception:
                continue

        if not unlocked:
            log.error(f"  No se pudo desbloquear '{input_path.name}' con las contraseñas dadas.")
            return False
    else:
        log.info(f"  '{input_path.name}' no tenía contraseña, se copia igual.")

    writer = PdfWriter()
    try:
        for page in reader.pages:
            writer.add_page(page)
    except FileNotDecryptedError:
        log.error(f"  '{input_path.name}': error al leer páginas, contraseña inválida.")
        return False

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, "wb") as f:
        writer.write(f)

    return True


def process_path(input_path: Path, output_path: Path, passwords: list[str]):
    ok_count = 0
    fail_count = 0

    if input_path.is_file():
        # Un solo archivo
        out_file = output_path if output_path.suffix.lower() == ".pdf" else output_path / input_path.name
        log.info(f"Procesando: {input_path.name}")
        if unlock_pdf(input_path, out_file, passwords):
            ok_count += 1
            log.info(f"  -> Guardado en: {out_file}")
        else:
            fail_count += 1

    elif input_path.is_dir():
        # Carpeta completa
        pdf_files = sorted(input_path.glob("*.pdf"))
        if not pdf_files:
            log.warning(f"No se encontraron archivos .pdf en '{input_path}'.")
            return

        output_path.mkdir(parents=True, exist_ok=True)
        log.info(f"Encontrados {len(pdf_files)} PDF(s) en '{input_path}'.")

        for pdf_file in pdf_files:
            log.info(f"Procesando: {pdf_file.name}")
            out_file = output_path / pdf_file.name
            if unlock_pdf(pdf_file, out_file, passwords):
                ok_count += 1
                log.info(f"  -> Guardado en: {out_file}")
            else:
                fail_count += 1
    else:
        log.error(f"Ruta no válida: {input_path}")
        sys.exit(1)

    log.info("—" * 40)
    log.info(f"Listo. Éxitos: {ok_count} | Fallidos: {fail_count}")
    if fail_count:
        sys.exit(2)  # útil para que un orquestador de RPA detecte el fallo


def main():
    parser = argparse.ArgumentParser(
        description="Desbloquea PDFs protegidos con contraseña (individual o por carpeta)."
    )
    parser.add_argument(
        "input",
        type=str,
        help="Archivo .pdf o carpeta con varios PDFs a desbloquear.",
    )
    parser.add_argument(
        "-p", "--password",
        type=str,
        nargs="+",
        required=True,
        help="Una o varias contraseñas candidatas a probar (en orden).",
    )
    parser.add_argument(
        "-o", "--output",
        type=str,
        default=None,
        help="Archivo o carpeta de salida. Por defecto: agrega '_desbloqueado' "
             "al archivo, o crea 'salida/' junto a la carpeta de entrada.",
    )

    args = parser.parse_args()
    input_path = Path(args.input).expanduser().resolve()

    if args.output:
        output_path = Path(args.output).expanduser().resolve()
    else:
        if input_path.is_file():
            output_path = input_path.with_name(f"{input_path.stem}_desbloqueado.pdf")
        else:
            output_path = input_path / "salida"

    process_path(input_path, output_path, args.password)


if __name__ == "__main__":
    main()