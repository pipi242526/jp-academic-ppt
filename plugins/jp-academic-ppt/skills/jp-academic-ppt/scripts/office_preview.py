"""Render trusted .pptx files through LibreOffice, including line, bar and pie charts."""
import argparse
from pathlib import Path
import shutil
import subprocess
import tempfile
from pptx import Presentation


def office():
    return shutil.which("soffice") or shutil.which("libreoffice") or next((
        str(path) for path in (Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
                               Path("C:/Program Files/LibreOffice/program/soffice.exe"))
        if path.is_file()), None)


def render(deck, out):
    import pypdfium2 as pdf
    exe = office()
    if not exe:
        raise RuntimeError("Install LibreOffice or export from PowerPoint")
    if deck.suffix.lower() != ".pptx":
        raise ValueError("Expected .pptx")
    prs = Presentation(str(deck))
    out.mkdir(parents=True, exist_ok=False)
    with tempfile.TemporaryDirectory() as folder:
        profile = (Path(folder) / "profile").as_uri()
        subprocess.run([exe, "-env:UserInstallation="+profile, "--headless", "--convert-to",
                        'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}',
                        "--outdir", folder, str(deck.resolve())], timeout=180, check=True)
        with pdf.PdfDocument(str(Path(folder) / (deck.stem + ".pdf"))) as doc:
            if len(doc) != len(prs.slides):
                raise ValueError("Page count mismatch. Inspect hidden pages before using these previews.")
            for i, page in enumerate(doc, 1):
                bitmap = page.render(scale=1920/page.get_width())
                bitmap.to_pil().save(out / f"s{i:02d}.png")
                bitmap.close()
                page.close()
    print(f"LibreOffice static preview: {len(prs.slides)} pages")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("out", type=Path)
    args = parser.parse_args()
    render(args.deck, args.out)
