"""Build in a clean Windows venv with requirements.txt and PyInstaller."""
from pathlib import Path
import subprocess
import sys
import reader

base = reader.BASE_DIR
cfg = reader.load_config()
template = (base / "config.example.ini").read_text("utf8")
for code in ("BB", "BK", "PK", "SM"):
    name = cfg.get("branches", code, fallback="DEMO " + code)
    template = template.replace("DEMO " + code, name)
defaults = base / "build" / "defaults.ini"
defaults.parent.mkdir(exist_ok=True)
defaults.write_text(template, "utf8")
subprocess.run([sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile",
                "--name", "WSStockUpdate-Setup", "--log-level", "WARN",
                "--collect-submodules", "pywinauto", "--collect-submodules", "comtypes",
                "--add-data", str(defaults) + ";.", "desktop.py"], cwd=base, check=True)
