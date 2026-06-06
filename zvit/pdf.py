"""Конвертація DOCX у PDF через LibreOffice."""

import shutil
import subprocess
from pathlib import Path


def convert_docx_to_pdf(
    docx_path: Path | str,
    outdir: Path | str | None = None,
    *,
    docker_image: str = "linuxserver/libreoffice:latest",
) -> Path:
    """Конвертує DOCX у PDF. Повертає шлях до PDF."""
    docx_path = Path(docx_path).resolve()
    if not docx_path.exists():
        raise FileNotFoundError(f"DOCX not found: {docx_path}")

    outdir = Path(outdir or docx_path.parent).resolve()
    pdf_path = outdir / f"{docx_path.stem}.pdf"

    if shutil.which("soffice"):
        soffice = "soffice"
    elif Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").is_file():
        soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    elif shutil.which("docker"):
        subprocess.run(
            [
                "docker",
                "run",
                "--rm",
                "--entrypoint=",
                "-v",
                f"{outdir}:/work",
                "-w",
                "/work",
                docker_image,
                "soffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                "/work",
                docx_path.name,
            ],
            check=True,
        )
        return pdf_path

    soffice_cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(docx_path)]
    subprocess.run(soffice_cmd, check=True)
    return pdf_path
