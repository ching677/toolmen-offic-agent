# Build with build_exe.ps1 (Windows) or build_mac.sh (macOS).
import sys

from PyInstaller.utils.hooks import collect_data_files, copy_metadata

a = Analysis(
    ["tray.py"],
    pathex=["."],
    datas=[
        ("static", "static"),
        ("skills", "skills"),
        (".env.example", "."),
        *collect_data_files("docx"),
        *collect_data_files("pptx"),
        *copy_metadata("mcp"),
    ],
    hiddenimports=["win32timezone"] if sys.platform == "win32" else [],
    excludes=["pytest", "tkinter"],
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    exclude_binaries=True,
    name="ToolmenOfficeAgent",
    console=False,
    upx=False,
    icon="static/assets/app.ico" if sys.platform == "win32" else None,
)
coll = COLLECT(exe, a.binaries, a.datas, upx=False, name="ToolmenOfficeAgent")

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name="ToolmenOfficeAgent.app",
        bundle_identifier="com.toolmen.office-agent",
        info_plist={"LSUIElement": True},  # menu bar only, no Dock icon
    )
