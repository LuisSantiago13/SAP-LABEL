# -*- mode: python ; coding: utf-8 -*-

a = Analysis(
    ['main_2.1.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('imagenes', 'imagenes'),      # ✅ Incluye carpeta imagenes
        ('configuracion.json', '.'),   # ✅ Incluye el JSON (si quieres uno por defecto)
    ],
    hiddenimports=[
        'pyodbc',
        'pandas',
        'numpy',
        'pyautogui',
        'pywinauto',
        'win32gui',
        'win32con',
        'tkinter',
        'pynput',
        'keyboard',
        'pyperclip',
        'openpyxl',
        'xlrd',
        'ctypes',
        'threading',
        'queue',
        'warnings',
        'pathlib',
        'functools',
        'time',
        'os',
        'subprocess',
        'sys',
        'traceback',
        'pandas._libs.tslibs.timedeltas',
        'pandas._libs.tslibs.np_datetime',
        'pandas._libs.tslibs.nattype',
        'pandas._libs.skiplist',
        'pandas._libs.interval',
        'pandas._libs.tslibs.ccalendar',
        'pandas._libs.tslibs.offsets',
        'pandas._libs.tslibs.strptime',
        'pandas._libs.tslibs.parsing',
        'pandas._libs.tslibs.conversion',
        'pandas._libs.tslibs.base',
        'pandas._libs.tslibs.fields',
        'pandas._libs.ops_dispatch',
        'pandas._libs.missing',
        'pandas._libs.hashtable',
        'pandas._libs.lib',
        'dateutil',
        'pytz',
        'PIL',                          # ✅ NUEVO
        'PIL.Image',                    # ✅ NUEVO
        'PIL.ImageTk',                  # ✅ NUEVO
        'PIL._tkinter_finder',          # ✅ NUEVO
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'matplotlib',
        'scipy',
        # 'PIL',                        # ❌ ELIMINADO — NO excluir PIL
        'PyQt5',
        'PySide2',
        'PyQt6',
        'PySide6',
        'IPython',
        'jupyter',
        'notebook',
        'tornado',
        'zmq',
        'jinja2',
        'markupsafe',
        'docutils',
        'sphinx',
        'pytest',
        'unittest'
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='SAP_LABEL',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    icon='icono.ico'
)

# Opción adicional para crear versión sin consola (GUI)
windowed_exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='SAP_LABEL',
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
    icon='icono.ico'
)