"""Slide images to show before sending: "Report (preview)/slide-01.png" and a contact sheet "all.png".

Drawn by whatever can open .pptx: PowerPoint on Mac or Windows, otherwise LibreOffice.
PDF is turned into images by pdftoppm if present, otherwise by the PyMuPDF library (installs itself).
Hidden PowerPoint slides do not appear in the preview.
"""
import glob
import os
import shutil
import subprocess
import sys
import tempfile
import uuid

import deck


def to_pdf(src, pdf):
    """Saves the presentation to PDF in the first available way; returns the name of the way or None."""
    if sys.platform == "darwin" and os.path.isdir("/Applications/Microsoft PowerPoint.app"):
        # PowerPoint in the sandbox writes only to its own folders and dislikes Cyrillic in the path: work in ~/Documents
        # the folder is permanent: for every new temporary folder PowerPoint asks for access and waits for an answer
        tmp = os.path.expanduser("~/Documents/pptx-deck-preview")
        os.makedirs(tmp, exist_ok=True)
        uid = "deck-preview-%s" % uuid.uuid4().hex[:8]
        try:
            name = uid + ".pptx"  # unique name: used to find our own presentation
            shutil.copy(src, os.path.join(tmp, name))
            # open returns nothing, so our presentation is found by name, not as the active presentation:
            # that could be the user's document, and close p saving no would close it without saving
            script = ('tell application "Microsoft PowerPoint"\n open POSIX file "%s/%s"\n delay 2\n'
                      ' set p to presentation "%s"\n save p in POSIX file "%s/%s.pdf" as save as PDF\n'
                      ' close p saving no\nend tell' % (tmp, name, name, tmp, uid))
            try:
                subprocess.run(["osascript", "-e", script], capture_output=True, timeout=180)
            except (subprocess.TimeoutExpired, OSError):
                pass
            if os.path.isfile(os.path.join(tmp, uid + ".pdf")):
                shutil.move(os.path.join(tmp, uid + ".pdf"), pdf)
                return "PowerPoint"
        finally:
            for f in (name, uid + ".pdf"):
                if os.path.exists(os.path.join(tmp, f)):
                    os.remove(os.path.join(tmp, f))
    if sys.platform == "win32":
        ps = ("$a = New-Object -ComObject PowerPoint.Application; "
              "$p = $a.Presentations.Open('%s', $true, $false, $false); $p.SaveAs('%s', 32); $p.Close()"
              % (os.path.abspath(src).replace("'", "''"), os.path.abspath(pdf).replace("'", "''")))
        try:
            subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=180)
        except (subprocess.TimeoutExpired, OSError):
            pass
        if os.path.isfile(pdf):
            return "PowerPoint"
    office = shutil.which("soffice") or shutil.which("libreoffice") or \
        next(iter(glob.glob("/Applications/LibreOffice.app/Contents/MacOS/soffice")), None)
    if office:
        out = tempfile.mkdtemp()
        try:
            subprocess.run([office, "--headless", "--convert-to", "pdf", "--outdir", out, src],
                           capture_output=True, timeout=300)
        except (subprocess.TimeoutExpired, OSError):
            pass
        got = glob.glob(os.path.join(out, "*.pdf"))
        if got:
            shutil.move(got[0], pdf)
            return "LibreOffice"
        shutil.rmtree(out, ignore_errors=True)
    return None


def pdf_to_png(pdf, folder, dpi=80):
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf, os.path.join(folder, "p")], check=True)
        files = sorted(glob.glob(os.path.join(folder, "p-*.png")), key=lambda f: int(f.rsplit("-", 1)[1][:-4]))
    else:
        deck._ensure_pptx("fitz", "pymupdf")
        import fitz
        files = []
        for i, page in enumerate(fitz.open(pdf), 1):
            f = os.path.join(folder, "p-%d.png" % i)
            page.get_pixmap(dpi=dpi).save(f)
            files.append(f)
    out = []
    for i, f in enumerate(files, 1):
        name = os.path.join(folder, "slide-%02d.png" % i)
        os.replace(f, name)
        out.append(name)
    return out


def sheet(files, path):
    from PIL import Image
    ims = [Image.open(f) for f in files]
    w, h = ims[0].size
    cols = 1 if len(ims) == 1 else 2
    big = Image.new("RGB", (w * cols, h * (-(-len(ims) // cols))), "white")
    for i, im in enumerate(ims):
        big.paste(im, ((i % cols) * w, (i // cols) * h))
    big.save(path)


def main(src):
    deck.setup_stdio()
    if not os.path.isfile(src):
        print("ERR  file %s not found" % src)
        return 1
    folder = os.path.splitext(src)[0] + " (preview)"
    shutil.rmtree(folder, ignore_errors=True)
    os.makedirs(folder)
    pdf = os.path.join(folder, "presentation.pdf")
    how = to_pdf(src, pdf)
    if not how:
        os.rmdir(folder)
        print("ERR  no way to make slide images: PowerPoint or LibreOffice is needed. Tell the user that there will be no preview "
              "and hand over the .pptx file itself")
        return 1
    files = pdf_to_png(pdf, folder)
    sheet(files, os.path.join(folder, "all.png"))
    from pptx import Presentation
    hidden = sum(1 for sl in Presentation(src).slides if sl._element.get("show") == "0")
    print("OK   preview via %s, slides: %d%s, folder \"%s\", contact sheet all.png, PDF presentation.pdf"
          % (how, len(files), ", hidden and skipped: %d" % hidden if hidden else "", folder))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]) if len(sys.argv) > 1 else print(__doc__) or 2)
