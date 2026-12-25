# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['msg_viewer_gui.py'],
    pathex=[],
    binaries=[],
    datas=[('favicon.png', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['numpy', 'cryptography', 'cffi', 'msoffcrypto', 'pycparser', 'PIL', 'win32', 'pydoc', 'win32con', 'winerror', 'win32evtlogutil', 'win32api', 'win32file', 'win32process', 'doctest', 'html5lib', 'ElementInclude', 'ElementSoup', 'soupparser', 'html5parser', '_html5lib'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='MSGViewer',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['favicon.ico'],
)
