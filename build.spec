# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller spec file for Outlook DeDupe Tool.

編譯方式:
    pyinstaller build.spec

產出:
    dist/OutlookDeDupe/OutlookDeDupe.exe  (資料夾模式)
"""

import sys

block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('config.json', '.'),
        ('img\\splash.png', 'img'),
        ('img\\icon_256.png', 'img'),
        ('docs\\USER_GUIDE.md', 'docs'),
    ],
    hiddenimports=[
        'pythoncom',
        'win32com',
        'win32com.client',
        'pywintypes',
        'win32timezone',
        'PySide6.QtCore',
        'PySide6.QtGui',
        'PySide6.QtWidgets',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'matplotlib', 'numpy', 'scipy', 'pandas',
        'tkinter', 'unittest', 'pytest',
        'PySide6.QtWebEngine', 'PySide6.QtWebEngineCore',
        'PySide6.QtWebEngineWidgets',
        'PySide6.Qt3DAnimation', 'PySide6.Qt3DCore',
        'PySide6.Qt3DExtras', 'PySide6.Qt3DInput',
        'PySide6.Qt3DLogic', 'PySide6.Qt3DRender',
        'PySide6.QtBluetooth', 'PySide6.QtCharts',
        'PySide6.QtDataVisualization',
        'PySide6.QtMultimedia', 'PySide6.QtMultimediaWidgets',
        'PySide6.QtPositioning', 'PySide6.QtLocation',
        'PySide6.QtSensors', 'PySide6.QtSerialPort',
        'PySide6.QtQuick', 'PySide6.QtQuickWidgets',
        'PySide6.QtQml', 'PySide6.QtQmlModels',
        'PySide6.QtRemoteObjects', 'PySide6.QtScxml',
        'PySide6.QtSql', 'PySide6.QtTest',
        'PySide6.QtOpenGL', 'PySide6.QtOpenGLWidgets',
        'PySide6.QtDesigner', 'PySide6.QtHelp',
        'PySide6.QtPdf', 'PySide6.QtPdfWidgets',
        'PySide6.QtNfc', 'PySide6.QtDBus',
        'PySide6.QtSvgWidgets', 'PySide6.QtSvg',
        'PySide6.QtXml', 'PySide6.QtConcurrent',
        'PySide6.QtNetworkAuth', 'PySide6.QtStateMachine',
        'PySide6.QtHttpServer', 'PySide6.QtShaderTools',
        'PySide6.QtSpatialAudio', 'PySide6.QtTextToSpeech',
        'PySide6.QtSerialBus', 'PySide6.QtWebChannel',
        'PySide6.QtWebSockets', 'PySide6.QtVirtualKeyboard',
        'PySide6.QtGraphs', 'PySide6.QtGraphsWidgets',
        'PySide6.QtAsyncio', 'PySide6.QtExampleIcons',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='Outlook Mail Deduplicator',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,           # GUI 程式，不顯示 console 視窗
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='img\\app.ico',
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Outlook Mail Deduplicator',
)
