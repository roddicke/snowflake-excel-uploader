"""LibreOffice で .xlsm の VBA を実行する (python3-uno が入った Python で起動する)。

標準入力: {"workbook": パス, "steps": [[命令, 引数...], ...]} / 標準出力: 各命令の結果の JSON
"""
import json
import subprocess
import sys
import tempfile
import time

import uno
from com.sun.star.beans import PropertyValue

PORT = 2002


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def main():
    job = json.load(sys.stdin)
    profile = tempfile.mkdtemp()
    subprocess.Popen(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{profile}",
                      f"--accept=socket,host=localhost,port={PORT};urp;"],
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    ctx = uno.getComponentContext()
    resolver = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx)
    for _ in range(120):
        try:
            remote = resolver.resolve(f"uno:socket,host=localhost,port={PORT};urp;StarOffice.ComponentContext")
            break
        except Exception:
            time.sleep(0.5)
    desktop = remote.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", remote)
    try:
        doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(job["workbook"]), "_blank", 0,
                                           (prop("MacroExecutionMode", 4),))
        out = []
        for cmd, *args in job["steps"]:
            if cmd == "call":
                uri = f"vnd.sun.star.script:VBAProject.{args[0]}?language=Basic&location=document"
                out.append(doc.getScriptProvider().getScript(uri).invoke(tuple(args[1:]), (), ())[0])
            elif cmd == "get":
                out.append(doc.Sheets.getByName(args[0]).getCellRangeByName(args[1]).String)
            elif cmd == "set":
                doc.Sheets.getByName(args[0]).getCellRangeByName(args[1]).String = args[2]
                out.append(None)
            elif cmd == "date":
                if args[2]:
                    doc.Sheets.getByName(args[0]).getCellRangeByName(args[1]).Formula = args[2]
                out.append(None)
        doc.close(True)
        json.dump(out, sys.stdout)
    finally:
        try:
            desktop.terminate()
        except Exception:
            pass


if __name__ == "__main__":
    main()
