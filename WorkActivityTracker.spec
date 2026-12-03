# WorkActivityTracker.spec — PyInstaller build for the Work Activity Tracker.
#
# Build on Windows with:   pyinstaller --noconfirm WorkActivityTracker.spec
# Output:                  dist\WorkActivityTracker\WorkActivityTracker.exe
#
# One-folder (onedir) build on purpose: it starts fast and avoids the DLL
# extraction issues onefile builds hit with ctranslate2/sounddevice. Zip the
# whole dist\WorkActivityTracker folder and attach it to a GitHub Release.

from PyInstaller.utils.hooks import collect_all

datas = [("work-activity-tracker.html", ".")]
binaries = []
hiddenimports = [
    "win32com", "win32com.client", "pythoncom", "pywintypes",
    "sounddevice",
    "PIL", "PIL.Image",        # openpyxl needs Pillow to keep template images
    "pypdf",                   # text of PDF meeting-notes attachments
]

# These ship native libraries / data files PyInstaller won't find on its own.
for pkg in ("faster_whisper", "ctranslate2", "av", "tokenizers", "huggingface_hub"):
    d, b, h = collect_all(pkg)
    datas += d
    binaries += b
    hiddenimports += h

a = Analysis(
    ["tracker_app.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="WorkActivityTracker",
    debug=False,
    console=False,          # no console window for end users
    icon=None,              # drop an .ico path here if you want a custom icon
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="WorkActivityTracker",
)
