# -*- coding: utf-8 -*-
"""Sestaví instalační balíčky do dist/:
     office-live-windows.zip  (složka office-live-windows/: windows/* + common/* + README.md = docs/navod.md)
     office-live-macos.zip    (složka office-live-macos/:   macos/*   + common/* + README.md = docs/navod.md)
   Názvy jsou bez čísla verze – odkaz https://github.com/martinsirovy/office-live/releases/latest/download/<zip>
   tak vždy vede na nejnovější verzi. Když repozitář leží ve složce tools (hub), zkopíruje balíčky i vedle něj
   jako office-live-<verze>-windows.zip / -macos.zip. Použití:  python build.py"""
import os
import re
import shutil
import time
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(ROOT, "dist")
PLATFORMS = {"windows": "windows", "macos": "macos"}


def version():
    with open(os.path.join(ROOT, "windows", "server.py"), encoding="utf-8") as f:
        return re.search(r'__version__ = "([^"]+)"', f.read()).group(1)


def files(platform):
    out = {}
    for folder in (platform, "common"):
        d = os.path.join(ROOT, folder)
        for name in sorted(os.listdir(d)):
            p = os.path.join(d, name)
            if os.path.isfile(p) and not name.endswith(".pyc"):
                out[name] = p
    out["README.md"] = os.path.join(ROOT, "docs", "navod.md")
    return out


def main():
    v = version()
    for name in ("windows/server.py", "windows/excel_server.py", "windows/ppt_server.py", "macos/server_mac.py",
                 "macos/excel_server_mac.py", "macos/ppt_server_mac.py", "common/office_live_tray.py"):
        with open(os.path.join(ROOT, name), encoding="utf-8") as f:
            found = re.search(r'__version__ = "([^"]+)"', f.read()).group(1)
        assert found == v, f"{name}: verze {found} ≠ {v}"
    os.makedirs(DIST, exist_ok=True)
    for platform in PLATFORMS:
        zpath = os.path.join(DIST, f"office-live-{platform}.zip")
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
            for name, path in files(platform).items():
                zi = zipfile.ZipInfo(f"office-live-{platform}/{name}", date_time=time.localtime()[:6])
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.create_system = 3  # Unix – jinak macOS příznak spustitelnosti ignoruje
                zi.external_attr = (0o100755 if name.endswith(".sh") else 0o100644) << 16  # .sh spustitelné
                with open(path, "rb") as f:
                    z.writestr(zi, f.read())
        print(f"{zpath}  ({os.path.getsize(zpath) // 1024} kB, verze {v})")
        # v hubu (repozitář leží ve složce tools\) dát vedle i balíček s číslem verze – k ručnímu předání
        if os.path.basename(os.path.dirname(ROOT)).lower() == "tools":
            hub = os.path.join(os.path.dirname(ROOT), f"office-live-{v}-{platform}.zip")
            shutil.copyfile(zpath, hub)
            print(f"{hub}  (kopie do hubu)")


if __name__ == "__main__":
    main()
