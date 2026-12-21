"""Shared script helpers: output encoding, reading JSON and CSV, Excel cells, self-installing packages.

Does not need python-pptx: only `ensure()` and `open_presentation()` install and open it.
"""
from __future__ import annotations

import csv
import json
import sys

# words in table headers by which the plan columns are recognised (Task, Start, End, Status...)
COLUMN_WORDS = {"name": ("задача", "работа", "этап", "название", "name", "task", "work", "stage"),
                "start": ("начало", "старт", "start", "с "), "end": ("конец", "окончание", "срок", "end", "finish", "due", "до"),
                "date": ("веха", "дата", "date", "milestone"), "status": ("статус", "status"),
                "lane": ("блок", "строка", "направление", "домен", "lane", "row", "area", "stream", "domain", "team", "команда", "поток"),
                "key": ("ключев", "wow", "key"), "id": ("id", "№", "номер"),
                "after": ("после", "зависит", "after", "depends", "предшеств")}


def ensure(module="pptx", package="python-pptx==1.0.2"):
    """The user never has to install libraries by hand: on the first run python-pptx installs itself."""
    try:
        __import__(module)
        return
    except ImportError:
        pass
    import subprocess
    print("First run: installing %s, this takes up to a minute..." % package, file=sys.stderr)
    for extra in ([], ["--user"], ["--user", "--break-system-packages"]):
        r = subprocess.run([sys.executable, "-m", "pip", "install", "-q", "--disable-pip-version-check", package] + extra,
                           capture_output=True, text=True)
        if r.returncode == 0:
            import site
            import importlib
            importlib.invalidate_caches()
            user_site = site.getusersitepackages()
            if user_site not in sys.path:
                sys.path.append(user_site)
            return


def setup_stdio():
    """Windows prints in cp1251/cp866 by default: Cyrillic in the report would turn into an encoding error."""
    for st in (sys.stdout, sys.stderr):
        try:
            st.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:  # replaced stream (tests, redirection)
            pass


def read_json(path):
    """JSON with BOM handling: PowerShell 5.1 writes UTF-16LE with BOM, Windows editors write UTF-8 with BOM."""
    with open(path, "rb") as f:
        raw = f.read()
    try:
        return json.loads(raw.decode("utf-16" if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig"))
    except UnicodeDecodeError:
        raise json.JSONDecodeError("file is not UTF-8 or UTF-16", "", 0)


def open_presentation(path):
    """Presentation(path), but also for a .potx template: python-pptx refuses it until the main part type is changed to "presentation"."""
    ensure()
    from pptx import Presentation
    try:
        return Presentation(path)
    except ValueError:
        import io
        import zipfile
        buf = io.BytesIO()
        with zipfile.ZipFile(path) as zi, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in zi.infolist():
                data = zi.read(it.filename)
                if it.filename == "[Content_Types].xml":
                    data = data.replace(b"presentationml.template.main+xml", b"presentationml.presentation.main+xml")
                zo.writestr(it, data)
        buf.seek(0)
        return Presentation(buf)


def cell_str(v):
    """Excel cell value as a string: 85.0 → 85, date → 2027-03-31."""
    import datetime
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def load_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        sample = f.read(4096)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        return [r for r in csv.reader(f, dialect) if any(x.strip() for x in r)]
