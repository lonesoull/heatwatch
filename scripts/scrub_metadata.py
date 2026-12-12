"""Remove personal names from Office file properties (author, last modified by, company).

Excel/Word/PowerPoint write the signed-in Office account into docProps when they save a file. This rewrites
docProps/core.xml and docProps/app.xml inside every .xlsx/.docx/.pptx under the project, leaving all other parts
byte-for-byte unchanged (PivotTables and formulas are untouched). Run after any build step that saves through Office.
"""
import os
import pathlib
import re
import shutil
import tempfile
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
NAME = "HeatWatch"
SKIP = {"HeatWatch_Project_Repository"}


def scrub(path):
    changed = False
    fd, name = tempfile.mkstemp(suffix=path.suffix)
    os.close(fd)  # mkstemp leaves the file open, which locks it on Windows
    tmp = pathlib.Path(name)
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/core.xml":
                s = data.decode("utf-8")
                new = re.sub(r"(<dc:creator>)[^<]*(</dc:creator>)", rf"\g<1>{NAME}\g<2>", s)
                new = re.sub(r"(<cp:lastModifiedBy>)[^<]*(</cp:lastModifiedBy>)", rf"\g<1>{NAME}\g<2>", new)
                changed |= new != s
                data = new.encode("utf-8")
            elif item.filename == "docProps/app.xml":
                s = data.decode("utf-8")
                new = re.sub(r"(<Company>)[^<]*(</Company>)", r"\g<1>\g<2>", s)
                new = re.sub(r"(<Manager>)[^<]*(</Manager>)", r"\g<1>\g<2>", new)
                changed |= new != s
                data = new.encode("utf-8")
            zout.writestr(item, data)
    if changed:
        shutil.move(tmp, path)
    else:
        tmp.unlink()
    return changed


n = 0
for f in ROOT.rglob("*"):
    if f.suffix.lower() in (".xlsx", ".docx", ".pptx") and not (SKIP & set(f.parts)) and not f.name.startswith("~$"):
        if scrub(f):
            n += 1
            print("scrubbed", f.relative_to(ROOT))
print("files changed:", n)
