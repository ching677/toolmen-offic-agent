# Build with build_exe.ps1 (Windows) or build_mac.sh (macOS).
import sys

from PyInstaller.utils.hooks import collect_data_files, copy_metadata

a = Analysis(
    ["tray.py"],
    pathex=["."],
    datas=[
        ("static", "static"),
        ("skills", "skills"),
        ("manifests", "manifests"),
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

if sys.platform == "win32":
    # One file to download from GitHub. It starts slower than the folder build because it unpacks first.
    EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        name="ToolmenOfficeAgent-win",
        console=False,
        upx=False,
        icon="static/assets/app.ico",
    )

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name="ToolmenOfficeAgent.app",
        bundle_identifier="com.toolmen.office-agent",
        info_plist={"LSUIElement": True},  # menu bar only, no Dock icon
    )
