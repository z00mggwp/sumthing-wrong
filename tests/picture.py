"""Opens an example sheet and the window, for the picture in the README. Start it with tests/picture.sh."""
import subprocess, sys, threading, time
import uno
from com.sun.star.awt import Rectangle, FontWeight
from com.sun.star.lang import Locale

local = uno.getComponentContext()
find = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(80):
    try:
        ctx = find.resolve("uno:pipe,name=picture;urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(0.5)
desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, ())
doc.StyleFamilies.getByName("CellStyles").getByName("Default").CharLocale = Locale("en", "US", "")
s = doc.Sheets.getByIndex(0)
s.Name = "Bike shop"
rows = [("Part", "Price", "Sold", "Income"), ("Bell", 9.5, 41), ("Chain", 24, 18), ("Lamp", "39.90", 27), ("Lock", "54.00", 12),
        ("Pedal", "31.50", 16), ("Pump", 19, 22), ("Saddle", 45, 9), ("Tire", 28, 35), ("Helmet", 62, 14)]
for r, row in enumerate(rows):
    for c, v in enumerate(row):
        cell = s.getCellByPosition(c, r)
        if isinstance(v, str):
            cell.String = v
        else:
            cell.Value = v
    if r:
        s.getCellByPosition(3, r).Formula = f"=B{r + 1}*C{r + 1}"
s.getCellRangeByName("D7").Value = 380
s.getCellRangeByName("A12").String = "Total"
s.getCellRangeByName("C11").Formula = "=SUM(C2:C8)"
s.getCellRangeByName("A11").String = "Total"
s.getCellRangeByName("A12").String = "Average price"
s.getCellRangeByName("B12").Formula = "=AVERAGE(B2:B10)"
s.getCellRangeByName("A13").String = "Per bell"
s.getCellRangeByName("D13").Formula = "=D2/C14"
for place in ("A1:D1", "A11:D11"):
    s.getCellRangeByName(place).CharWeight = FontWeight.BOLD
s.Columns.getByIndex(0).Width = 3600
doc.CurrentController.Frame.ContainerWindow.setPosSize(0, 0, 1280, 800, 15)
scripts = ctx.ServiceManager.createInstanceWithContext("com.sun.star.script.provider.MasterScriptProviderFactory", ctx).createScriptProvider("")
time.sleep(3)
main = scripts.getScript("vnd.sun.star.script:SumThing.Window.Main?language=Basic&location=application")
threading.Thread(target=lambda: main.invoke((), (), ()), daemon=True).start()
time.sleep(4)
subprocess.run(["import", "-window", "root", sys.argv[1]], check=True)
