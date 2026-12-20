"""Recalculate all formulas in the workbook with headless LibreOffice and
save the cached values back into the xlsx.

Must run with a Python that can `import uno` (on Ubuntu: /usr/bin/python3
with python3-uno). openpyxl save drops cached values, so run this after
weekly_update.py and before build_site.py.

Usage: /usr/bin/python3 engine/recalc.py [path/to/COT_DATA.xlsx]
"""

import os
import subprocess
import sys
import tempfile
import time
from datetime import datetime, timedelta, timezone

PORT = 2002
CHECKS = {
    "QA_Validation": ("B3",),
    "Dashboard": ("B18",),
    "Correlation": ("A192",),
    "XAU": ("B2",),
}


def prop(name, value):
    from com.sun.star.beans import PropertyValue

    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def connect(resolver, deadline):
    while time.time() < deadline:
        try:
            return resolver.resolve(
                f"uno:socket,host=127.0.0.1,port={PORT};urp;StarOffice.ComponentContext"
            )
        except Exception:
            time.sleep(2)
    return None


def main():
    path = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else "data/COT_DATA.xlsx")
    if not os.path.exists(path):
        raise SystemExit(f"workbook not found: {path}")

    soffice = os.environ.get("SOFFICE_BIN", "soffice")
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    proc = subprocess.Popen(
        [
            soffice, "--headless", "--norestore", "--invisible", "--nologo",
            f"-env:UserInstallation=file://{profile}",
            f"--accept=socket,host=127.0.0.1,port={PORT};urp;StarOffice.ComponentContext",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.STDOUT,
    )
    try:
        import uno

        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local
        )
        ctx = connect(resolver, time.time() + 120)
        if ctx is None:
            raise SystemExit("could not connect to soffice within 120s")

        desktop = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", ctx
        )
        doc = desktop.loadComponentFromURL(
            uno.systemPathToFileUrl(path), "_blank", 0,
            (prop("Hidden", True), prop("ReadOnly", False)),
        )
        try:
            doc.calculateAll()
            bad = []
            for sheet, cells in CHECKS.items():
                s = doc.Sheets.getByName(sheet)
                for c in cells:
                    v = s.getCellRangeByName(c).getString().strip()
                    print(f"check {sheet}!{c} = {v[:100]}")
                    if len(v) < 3:
                        bad.append(f"{sheet}!{c}")
            if bad:
                raise SystemExit(f"recalc left empty cells: {', '.join(bad)}")
            # stamp the QA check in Thai time (runner clock is UTC) so the site shows one timezone
            th = datetime.now(timezone.utc) + timedelta(hours=7)
            stamp = f"{th.day}/{th.month}/{th.year + 543} {th.strftime('%H:%M')} น."
            doc.Sheets.getByName("QA_Validation").getCellRangeByName("B4").setString(stamp)
            doc.store()
        finally:
            doc.close(True)
    finally:
        proc.terminate()
        try:
            proc.wait(15)
        except Exception:
            proc.kill()
    print("recalculated OK:", path)


if __name__ == "__main__":
    main()
