"""Data sources besides plain files: project plans (MS Project and similar tools) and links.

- `project_rows(path)` turns an MS Project XML (MSPDI, also written by ProjectLibre, OpenProj and others)
  or a GanttProject .gan file into table rows with the headers that the roadmap and Gantt blocks recognise.
- `fetch(url)` downloads a link once per run into a temporary folder and returns the local path.
  Google Sheets, Docs, Slides and Drive share links are turned into their download links.
"""
from __future__ import annotations

import datetime
import os
import re
import tempfile
from xml.etree import ElementTree as ET

PROJECT_EXT = (".xml", ".gan", ".mpp", ".mpx", ".pod")
HEADER = ["ID", "Lane", "Task", "Start", "End", "Milestone", "Status", "After"]
MAX_BYTES = 50 * 1024 * 1024
_cache = {}


class SourceError(Exception):
    pass


def is_url(p):
    return isinstance(p, str) and re.match(r"https?://", p.strip(), re.I) is not None


def is_project(path):
    ext = os.path.splitext(path)[1].lower()
    if ext != ".xml":
        return ext in PROJECT_EXT
    try:
        for _, el in ET.iterparse(path, events=("start",)):
            return el.tag.split("}")[-1] == "Project"
    except ET.ParseError:
        return False
    return False


def reject_dtd(path):
    """Rejects XML with DOCTYPE or ENTITY in the first 64 KB: MSPDI and .gan do not use them, and nested entities
    ("billion laughs") blow parsing up to gigabytes of memory."""
    with open(path, "rb") as f:
        head = f.read(65536).lower()
    for tag in ("<!doctype", "<!entity"):
        if any(enc in head for enc in (tag.encode(), tag.encode("utf-16-le"), tag.encode("utf-16-be"))):
            raise SourceError("%s contains %s: such XML is not read (MS Project and GanttProject files have none)"
                              % (os.path.basename(path), tag.upper() + "..."))


def _status(done, end, today):
    if done >= 100:
        return "done"
    if end and end < today:
        return "late"
    return "work" if done > 0 else "plan"


def _rows(tasks, today):
    """tasks: dicts with id, name, lane, start, end, milestone, done, after (list of ids)."""
    rows = [HEADER]
    tasks = [t for t in tasks if t["start"] or t["end"]]
    ids = {t["id"] for t in tasks}
    for t in tasks:
        status = _status(t["done"], t["end"], today)
        # a stage has one arrow on a slide: the first predecessor that is on the plan
        after = next((a for a in t["after"] if a in ids), "")
        if t["milestone"] or not (t["start"] and t["end"]):
            rows.append([t["id"], t["lane"], t["name"], "", "", t["end"] or t["start"], status, after])
        else:
            rows.append([t["id"], t["lane"], t["name"], t["start"], t["end"], "", status, after])
    if len(rows) == 1:
        raise SourceError("the project plan has no tasks with dates")
    return rows


def _mspdi(path, today):
    root = ET.parse(path).getroot()
    ns = root.tag[:-len("Project")]
    get = lambda el, name: (el.findtext(ns + name) or "").strip()
    tasks, parents = [], {}
    for el in root.iter(ns + "Task"):
        uid, name = get(el, "UID"), get(el, "Name")
        if uid == "0" or not name:  # UID 0 is the project itself
            continue
        level = int(get(el, "OutlineLevel") or 1)
        parents = {k: v for k, v in parents.items() if k < level}
        if get(el, "Summary") == "1":
            parents[level] = name
            continue
        tasks.append({"id": uid, "name": name, "lane": parents.get(1, name),
                      "start": get(el, "Start")[:10], "end": get(el, "Finish")[:10],
                      "milestone": get(el, "Milestone") == "1", "done": float(get(el, "PercentComplete") or 0),
                      "after": [get(p, "PredecessorUID") for p in el.findall(ns + "PredecessorLink")]})
    return _rows(tasks, today)


def _gan(path, today):
    root = ET.parse(path).getroot()
    tasks, after = [], {}

    def walk(el, lane):
        for t in el.findall("task"):
            name = t.get("name", "").strip()
            kids = t.findall("task")
            for d in t.findall("depend"):  # GanttProject stores the link on the predecessor
                after.setdefault(d.get("id"), []).append(t.get("id"))
            if kids:
                walk(t, lane or name)
                continue
            start = t.get("start", "")[:10]
            try:
                # shortcut: duration is counted in calendar days, GanttProject counts working days; fine for a slide
                end = (datetime.date.fromisoformat(start) + datetime.timedelta(days=max(int(t.get("duration", 1)) - 1, 0))).isoformat()
            except ValueError:
                continue
            tasks.append({"id": t.get("id"), "name": name, "lane": lane or name, "start": start, "end": end,
                          "milestone": t.get("meeting") == "true", "done": float(t.get("complete", 0)), "after": []})
    walk(root.find("tasks") if root.find("tasks") is not None else root, None)
    for t in tasks:
        t["after"] = after.get(t["id"], [])
    return _rows(tasks, today)


def project_rows(path, today=None):
    today = today or datetime.date.today().isoformat()
    ext = os.path.splitext(path)[1].lower()
    if ext in (".mpp", ".mpx", ".pod"):
        raise SourceError("%s is a binary project file. Ask the user to save it from MS Project or ProjectLibre "
                          "as XML (File → Save As → XML Format) or as Excel, and send that file" % os.path.basename(path))
    reject_dtd(path)
    try:
        return _gan(path, today) if ext == ".gan" else _mspdi(path, today)
    except ET.ParseError as e:
        raise SourceError("%s cannot be read as a project plan (%s)" % (os.path.basename(path), e))


def download_url(url):
    """A share link of Google Sheets, Docs, Slides or Drive becomes its download link; other links stay as is."""
    m = re.search(r"docs\.google\.com/(spreadsheets|document|presentation)/d/([\w-]+)", url)
    if m:
        fmt = {"spreadsheets": "xlsx", "document": "docx", "presentation": "pptx"}[m.group(1)]
        return "https://docs.google.com/%s/d/%s/export?format=%s" % (m.group(1), m.group(2), fmt), "." + fmt
    m = re.search(r"drive\.google\.com/(?:file/d/|open\?id=|uc\?(?:.*&)?id=)([\w-]+)", url)
    if m:
        return "https://drive.google.com/uc?export=download&id=%s" % m.group(1), None
    return url, None


def fetch(url):
    """Downloads a link into a temporary folder once per run and returns the file path."""
    url = url.strip()
    if url in _cache:
        return _cache[url]
    import urllib.request
    import urllib.error
    real, ext = download_url(url)
    req = urllib.request.Request(real, headers={"User-Agent": "pptx-deck"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            data = r.read(MAX_BYTES + 1)
            ctype = r.headers.get("Content-Type", "").lower()
            disp = r.headers.get("Content-Disposition", "")
            final = r.geturl()
    except (urllib.error.URLError, OSError, ValueError) as e:
        raise SourceError("could not open the link %s (%s). Ask the user for the file itself" % (url, e))
    if len(data) > MAX_BYTES:
        raise SourceError("the file at %s is larger than 50 MB; ask the user for the file itself" % url)
    if "text/html" in ctype:
        raise SourceError("the link %s opens a web page, not a file: it needs a sign-in or is not shared. "
                          "Use a Google Drive tool if you have one, or ask the user to download the file and send it" % url)
    name = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', disp)
    ext = ext or os.path.splitext(name.group(1) if name else final.split("?")[0])[1].lower() or \
        {"text/csv": ".csv", "application/json": ".json", "application/xml": ".xml", "text/xml": ".xml",
         "application/pdf": ".pdf"}.get(ctype.split(";")[0], ".txt")
    fd, path = tempfile.mkstemp(prefix="pptx-deck-", suffix=ext)
    with os.fdopen(fd, "wb") as f:
        f.write(data)
    _cache[url] = path
    return path


def local(base, p):
    """Path of a source given in the spec: a link is downloaded, a relative path is taken from the spec folder."""
    if is_url(p):
        return fetch(p)
    return p if os.path.isabs(p) else os.path.join(base, p)
