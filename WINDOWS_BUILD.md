# roSeChecker for Windows

`dist\roSeChecker.exe` is a standalone app for Windows 10/11, 64-bit Intel/AMD.
It includes Python, the rose image, Playwright, and Chromium. Users do not need
to install Python or a browser. Internet access is required for comparisons.
Older Windows versions and Windows ARM are not certified.

Double-click the executable, wait for extraction and the splash screen, then
click **Run comparison**. Extraction can make startup slower than the Python
script. The visible comparison browser is intentional.

Field mappings are saved in `%LOCALAPPDATA%\roSeChecker\compare_fields.json`.
GUI reports are saved automatically in `%LOCALAPPDATA%\roSeChecker\reports`,
named `rOseChecker-YYYY-MM-DD_HH-MM-SS.xlsx` using the run's local start time.
The GUI displays the folder and the finished report's path. There is no filename
entry or Browse button. These files survive replacing or moving the EXE.
Command-line mode still supports `--output-xlsx` for an explicit output path.

This build is unsigned, so Windows SmartScreen may show a warning. Verify the
file's origin before running it. Antivirus or organizational policies may
block unsigned apps. Do not disable security protections.

## Rebuild on 64-bit Windows

From this folder in PowerShell:

```powershell
.\.venv\Scripts\python.exe -m pip install -r .\requirements-build.txt
.\.venv\Scripts\python.exe -m playwright install chromium
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm .\roSeChecker.spec
```

Distribute only `dist\roSeChecker.exe`. Chromium's bundled license files are
included in the executable.

## GitHub releases

Pushing a version tag such as `v0.05` starts the Windows build and publishes
`roSeChecker.exe` as a GitHub release. The release title is derived from the
tag (for example, `Version 0.05`).
