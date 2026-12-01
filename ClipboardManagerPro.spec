# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files, collect_all

# customtkinter and tkinterdnd2 ship theme and DLL files that PyInstaller
# doesn't detect automatically.
ctk_datas = collect_data_files("customtkinter")
dnd_datas = collect_data_files("tkinterdnd2")

# ffpyplayer loads FFmpeg and SDL DLLs at runtime, so collect everything it
# ships. This matches the --collect-all flag used on macOS and Linux.
ffpy_datas, ffpy_binaries, ffpy_hidden = collect_all("ffpyplayer")

a = Analysis(
    ['copy_paste_02.py'],
    pathex=[],
    binaries=ffpy_binaries,
    datas=ctk_datas + dnd_datas + ffpy_datas + [
        # Read at runtime by resource_path() for the title bar and window icon
        ('app_icon.ico', '.'),
    ],
    hiddenimports=[
        'win32clipboard', 'win32con', 'pywintypes', 'pythoncom',
    ] + ffpy_hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='ClipboardManagerPro',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                  # UPX can corrupt FFmpeg/SDL/TkDnD DLLs and triggers AV flags
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,              # windowed app, no console popup
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='app_icon.ico',        # taskbar and Explorer icon for the exe
)