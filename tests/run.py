"""Runs the installed extension in a real LibreOffice. Start it with tests/run.sh."""
import pathlib, re, sys, time, traceback
import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.lang import Locale


def connect():
    local = uno.getComponentContext()
    find = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            return find.resolve("uno:pipe,name=sumthing;urp;StarOffice.ComponentContext")
        except Exception:
            time.sleep(0.5)
    sys.exit("LibreOffice did not start")


ctx = connect()
desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
scripts = ctx.ServiceManager.createInstanceWithContext("com.sun.star.script.provider.MasterScriptProviderFactory", ctx).createScriptProvider("")


def basic(name, *args):
    return scripts.getScript(f"vnd.sun.star.script:SumThing.{name}?language=Basic&location=application").invoke(args, (), ())[0]


def compiles():
    """Basic says only "not found" when a module has a mistake. This finds the procedure."""
    libs = ctx.ServiceManager.createInstanceWithContext("com.sun.star.script.ApplicationScriptLibraryContainer", ctx)
    if not libs.hasByName("SumThing"):
        sys.exit("the library is not installed: " + ", ".join(libs.ElementNames))
    libs.loadLibrary("SumThing")
    bad, probe = [], libs.createLibrary("Probe")
    for module in ("Refs", "Numbers", "Check", "Window"):
        source = pathlib.Path(__file__).parent.parent.joinpath("src", module + ".bas").read_text(encoding="utf8")
        head, *parts = re.split(r"(?m)^(?=(?:Private )?(?:Sub|Function) )", source)
        for i, part in enumerate(parts):
            name = f"{module}{i}"
            probe.insertByName(name, f"{head}\n{part}\nFunction Works()\nWorks = 1\nEnd Function\n")
            try:
                scripts.getScript(f"vnd.sun.star.script:Probe.{name}.Works?language=Basic&location=application")
            except Exception:
                bad.append(f"{module}: {part.splitlines()[0]}")
    libs.removeLibrary("Probe")
    if bad:
        print("FAIL does not compile:\n" + "\n".join("FAIL " + b for b in bad))
        desktop.terminate()
        sys.exit(1)


compiles()


def sheet(cells, language=None, rows=None):
    """cells: {"B2": 5, "B3": "'12", "B4": "=B2*2"}; a text starts with '"""
    doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (PropertyValue("Hidden", 0, True, 0),))
    if language:
        doc.StyleFamilies.getByName("CellStyles").getByName("Default").CharLocale = Locale(*language, "")
    s = doc.Sheets.getByIndex(0)
    for place, v in cells.items():
        c = s.getCellRangeByName(place)
        if isinstance(v, (int, float)):
            c.Value = v
        elif v.startswith("'"):
            c.String = v[1:]
        else:
            c.Formula = v
    return doc


def found(doc):
    return " ".join(f"{a[0]}@{a[1]}" for a in basic("Check.Find", doc))


wrong = total = 0


def test(name):
    def run(f):
        global wrong, total
        total += 1
        try:
            f()
            print("ok  ", name)
        except Exception:
            wrong += 1
            print("FAIL", name, traceback.format_exc(limit=-1).strip().splitlines()[-1][:300])
    return run


def same(a, b):
    assert a == b, f"got {a!r}, expected {b!r}"


def column(col, first, values):
    return {f"{col}{first + i}": v for i, v in enumerate(values)}


US, DE = ("en", "US"), ("de", "DE")
CASES = {
    "numbers as text under a sum": (US, {**column("B", 2, ["'10", "'20", "'30"]), "B5": "=SUM(B2:B4)"}, "text@B2:B4"),
    "one text between numbers": (US, column("A", 1, [1, "'2", 3]), "text@A2"),
    "a space from a web page": (US, column("A", 1, [1, "'\u00a02 ", 3]), "text@A2"),
    "money": (US, column("A", 1, [1, "'$1,234.50", 3]), "text@A2"),
    "percent": (US, column("A", 1, [0.1, "'20%", 0.3]), "text@A2"),
    "German number": (DE, column("A", 1, [1, "'1.234,50", 3]), "text@A2"),
    "English number in a German sheet": (DE, column("A", 1, [1, "'12.50", 3]), "text@A2"),
    "codes stay texts": (US, column("A", 1, [1, "'007", 3, "'12-34", 5, "'1234567890123456", 7]), ""),
    "numbers as text that nobody adds": (US, column("A", 1, ["'2024", "'2025", "'2026"]), ""),
    "a sum that stops too early": (US, {**column("B", 1, [1, 2, 3, 4, 5]), "B6": "=SUM(B1:B3)"}, "short@B6"),
    "a sum above another block": (US, {**column("B", 1, [1, 2, 3]), "B4": "=SUM(B1:B3)", "B6": "=SUM(B1:B3)"}, ""),
    "a good sum": (US, {**column("B", 1, [1, 2, 3]), "B4": "=SUM(B1:B3)"}, ""),
    "a gap before the sum": (US, {**column("B", 1, [1, 2, 3]), "B5": "=SUM(B1:B3)"}, ""),
    "typed over a formula": (US, {**column("A", 1, [1, 2, 3, 4, 5]), **column("B", 1, ["=A1*2", "=A2*2", 7, "=A4*2", "=A5*2"])}, "typed@B3"),
    "another formula": (US, {**column("A", 1, [1, 2, 3, 4, 5]), **column("B", 1, ["=A1*$A$1", "=A2*$A$1", "=A3*$A$2", "=A4*$A$1", "=A5*$A$1"])}, "other@B3"),
    "all formulas alike": (US, {**column("A", 1, [1, 2, 3, 4]), **column("B", 1, ["=A1*$A$1", "=A2*$A$1", "=A3*$A$1", "=A4*$A$1"])}, ""),
    "a number in the formula that is also the row": (US, {**column("A", 1, [1] * 7), **column("B", 1, ["=A1*4", "=A2*4", "=A3*4", "=A4*4", "=A5*5", "=A6*4", "=A7*4"])}, "other@B5"),
    "a row number that is part of another": (US, {**column("A", 1, [1] * 16), **column("B", 10, ["=A10*$A$1", "=A11*$A$1", "=A12*$A$1", "=A13*$A$1", "=A14*$A$1"])}, ""),
    "running total": (US, {**column("A", 1, [1, 2, 3, 4]), **column("B", 1, ["=A1", "=B1+A2", "=B2+A3", "=B3+A4"])}, ""),
    "only the first error": (US, {"A1": 1, "B1": "=A1/A2", "C1": "=B1+1", "D1": "=C1*2"}, "error@B1"),
    "unknown word": (US, {"A1": "=SUMM(B1:B2)"}, "error@A1"),
    "formula as text": (US, {"A1": 1, "B1": "'=A1+1"}, "shown@B1"),
    "a line of signs is no formula": (US, {"A1": "'====", "A2": "'=> look"}, ""),
    "hidden space": (US, column("A", 1, ["'Ankara", "'Izmir", "'Ankara "]), "space@A3"),
    "space without a twin": (US, column("A", 1, ["'Ankara", "'Izmir "]), ""),
    "date as text": (US, column("A", 1, [46000, "'2026-01-31", 46002]), "date@A2"),
    "version number": (US, column("A", 1, ["'1.2.3", "'1.2.4"]), ""),
    "empty sheet": (US, {}, ""),
}
for name, (language, cells, want) in CASES.items():
    @test(name)
    def _():
        doc = sheet(cells, language)
        try:
            same(found(doc), want)
        finally:
            doc.close(True)


@test("hidden rows in a sum")
def _():
    doc = sheet({**column("A", 1, [1, 2, 3, 4]), "A5": "=SUM(A1:A4)", "A7": "=SUBTOTAL(109;A1:A4)"})
    s = doc.Sheets.getByIndex(0)
    s.Rows.getByIndex(1).IsVisible = False
    s.Rows.getByIndex(2).IsVisible = False
    same(found(doc), "hidden@A5")
    assert "2 rows" in basic("Check.Find", doc)[0][3]
    doc.close(True)


@test("calculation switched off")
def _():
    doc = sheet({"A1": 1})
    doc.enableAutomaticCalculation(False)
    same(found(doc), "manual@A1")
    assert basic("Check.Repair", doc, basic("Check.Find", doc)[0])
    assert doc.isAutomaticCalculationEnabled()
    doc.close(True)


@test("how many errors one cell causes")
def _():
    doc = sheet({"A1": 1, "B1": "=A1/A2", "C1": "=B1+1", "D1": "=C1*2"})
    a = basic("Check.Find", doc)[0]
    same(a[2], "Divided by nothing")
    assert a[3].endswith("2 more cells show an error because of this one."), a[3]
    doc.close(True)


@test("an error that comes from another sheet")
def _():
    doc = sheet({"A1": "=1/0"})
    doc.Sheets.insertNewByName("Next one", 1)
    doc.Sheets.getByIndex(1).getCellRangeByName("A1").Formula = "=$Sheet1.A1+1"
    doc.Sheets.getByIndex(0).getCellRangeByName("B1").Formula = "=$'Next one'.A1+1"
    same(found(doc), "error@A1")
    doc.close(True)


@test("repair everything, and undo")
def _():
    cells = {**column("A", 1, [1, 2, 3, 4, 5]), **column("B", 1, ["=A1*2", "=A2*2", 7, "=A4*2", "=A5*2"]),
             **column("C", 1, ["'10", "'1,000.5", "'20%"]), "C4": "=SUM(C1:C3)", **column("D", 1, [1, 2, 3]), "D4": "=SUM(D1:D2)",
             "E1": "'=A1+A2", **column("F", 1, ["'x", "'x "]), **column("G", 1, [46000, "'2026-01-31"])}
    doc = sheet(cells, US)
    s = doc.Sheets.getByIndex(0)
    at = s.getCellRangeByName
    everything = s.getCellRangeByName("A1:G6")
    before = everything.getFormulaArray()
    for a in basic("Check.Find", doc):
        assert basic("Check.Repair", doc, a), a
    same(found(doc), "")
    same(at("B3").Formula, "=A3*2")
    same(at("C4").Value, 1010.7)
    same(at("D4").Formula, "=SUM(D1:D3)")
    same(at("E1").Value, 3.0)
    same(at("F2").String, "x")
    same(at("G2").String, "01/31/26")
    while doc.UndoManager.isUndoPossible() and everything.getFormulaArray() != before:
        doc.UndoManager.undo()
    same(everything.getFormulaArray(), before)
    doc.close(True)


@test("repair a German number and an English one")
def _():
    doc = sheet({**column("A", 1, ["'1.234,50", "'12.50"]), "A3": "=SUM(A1:A2)"}, DE)
    a = basic("Check.Find", doc)
    same(len(a), 1)
    assert "another country" in a[0][3]
    basic("Check.Repair", doc, a[0])
    same(doc.Sheets.getByIndex(0).getCellRangeByName("A3").Value, 1247.0)
    doc.close(True)


@test("a protected sheet stays as it is")
def _():
    doc = sheet(column("A", 1, [1, "'2", 3]))
    s = doc.Sheets.getByIndex(0)
    s.protect("")
    a = basic("Check.Find", doc)
    same(basic("Check.Repair", doc, a[0]), False)
    same(s.getCellRangeByName("A2").String, "2")
    doc.close(True)


@test("20000 rows with formulas")
def _():
    n = 20000
    doc = sheet({})
    s = doc.Sheets.getByIndex(0)
    s.getCellRangeByName(f"A1:E{n}").setFormulaArray(tuple((i, f"=A{i}*2", f"=B{i}+$A$1", "abc", "12.5") for i in range(1, n + 1)))
    s.getCellRangeByName("B700").Value = 5
    t = time.time()
    same(found(doc), "typed@B700")
    t = time.time() - t
    print(f"     {n * 5} cells in {t:.1f} s")
    assert t < 15, "too slow"
    doc.close(True)


print(f"{total} tests, {wrong} wrong")
try:
    desktop.terminate()
except Exception:
    pass
sys.exit(bool(wrong))
