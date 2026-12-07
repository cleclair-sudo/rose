import json
import os
from pathlib import Path

import playwright
from PyInstaller.utils.hooks import collect_data_files


root = Path(SPECPATH)
driver = Path(playwright.__file__).parent / "driver" / "package"
browser_info = json.loads((driver / "browsers.json").read_text(encoding="utf-8"))
browser_cache = Path(os.environ["LOCALAPPDATA"]) / "ms-playwright"
datas = collect_data_files("playwright")
datas.append((str(root / "rosecheck_rose.png"), "."))

for browser in browser_info["browsers"]:
    if browser["name"] not in ("chromium", "ffmpeg", "winldd"):
        continue
    folder = f"{browser['name']}-{browser['revision']}"
    source = browser_cache / folder
    if not source.is_dir():
        raise RuntimeError(
            f"Browser bundle not found: {source}. "
            "Run python -m playwright install chromium before building."
        )
    datas.append((str(source), str(Path("browsers") / folder)))

analysis = Analysis(
    [str(root / "compare_tags.py")],
    pathex=[str(root)],
    binaries=[],
    datas=datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
archive = PYZ(analysis.pure)
exe = EXE(
    archive,
    analysis.scripts,
    analysis.binaries,
    analysis.datas,
    [],
    name="roSeChecker",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
)
