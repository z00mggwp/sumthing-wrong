"""Puts src together as dist/SumThingWrong.oxt, which is a zip file. Needs only Python."""
import pathlib, zipfile
from xml.sax.saxutils import escape

VERSION = "0.1.0"
SRC = pathlib.Path(__file__).parent / "src"
OUT = SRC.parent / "dist"
MODULES = ["Refs", "Numbers", "Check", "Window"]
DOC = '<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE {0} PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "{1}">\n'
LIB = '<library:library xmlns:library="http://openoffice.org/2000/library" library:name="SumThing" library:readonly="false" library:passwordprotected="false">\n{}</library:library>\n'


def names(items):
    return LIB.format("".join(f' <library:element library:name="{n}"/>\n' for n in items))


files = {
    "META-INF/manifest.xml": '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="http://openoffice.org/2001/manifest">\n'
    ' <manifest:file-entry manifest:full-path="SumThing/" manifest:media-type="application/vnd.sun.star.basic-library"/>\n'
    ' <manifest:file-entry manifest:full-path="SumThing/" manifest:media-type="application/vnd.sun.star.dialog-library"/>\n'
    ' <manifest:file-entry manifest:full-path="Addons.xcu" manifest:media-type="application/vnd.sun.star.configuration-data"/>\n</manifest:manifest>\n',
    "description.xml": f'''<?xml version="1.0" encoding="UTF-8"?>
<description xmlns="http://openoffice.org/extensions/description/2006" xmlns:xlink="http://www.w3.org/1999/xlink">
 <identifier value="io.github.z00mggwp.sumthing"/>
 <version value="{VERSION}"/>
 <display-name><name lang="en">Sum Thing Wrong</name></display-name>
 <publisher><name xlink:href="https://github.com/z00mggwp/sumthing-wrong" lang="en">z00mggwp</name></publisher>
 <extension-description><src xlink:href="description.txt" lang="en"/></extension-description>
</description>
''',
    "description.txt": "Finds out why a Calc sheet calculates something else than you think: numbers that are only text, sums that stop too early, formulas unlike their neighbours, and the first cell of a chain of errors.\n",
    "LICENSE": (SRC.parent / "LICENSE").read_text(encoding="utf8"),
    "Addons.xcu": (SRC / "Addons.xcu").read_text(encoding="utf8"),
    "SumThing/script.xlb": DOC.format("library:library", "library.dtd") + names(MODULES),
    "SumThing/dialog.xlb": DOC.format("library:library", "library.dtd") + names(["Window1"]),
    "SumThing/Window1.xdl": (SRC / "Window1.xdl").read_text(encoding="utf8"),
}
for m in MODULES:
    code = (SRC / f"{m}.bas").read_text(encoding="utf8")
    files[f"SumThing/{m}.xba"] = DOC.format("script:module", "module.dtd") + (
        f'<script:module xmlns:script="http://openoffice.org/2000/script" script:name="{m}" script:language="StarBasic">{escape(code)}</script:module>\n')
OUT.mkdir(exist_ok=True)
with zipfile.ZipFile(OUT / "SumThingWrong.oxt", "w", zipfile.ZIP_DEFLATED) as z:
    for name, text in files.items():
        z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), text, zipfile.ZIP_DEFLATED)
print("wrote dist/SumThingWrong.oxt")
