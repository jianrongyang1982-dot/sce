# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['D:/WestlakeGroup/code/Project/_entry.py'],
    pathex=[],
    binaries=[],
    datas=[('D:/WestlakeGroup/code/Project/sce', 'sce'), ('D:/WestlakeGroup/code/Project/sce/config.yml', '.'), ('D:/WestlakeGroup/code/Project/sce/services', 'services')],
    hiddenimports=['pymysql', 'schedule', 'yaml', 'openpyxl', 'sce.config', 'sce.logging_setup', 'sce.timezone', 'sce.paths', 'sce.order_inventory.main', 'sce.order_inventory.db_client', 'sce.order_inventory.mail_sender', 'sce.order_inventory.query_builder', 'sce.order_inventory.report_generator', 'sce.order_inventory.weekly_mail', 'sce.wh_operation.settings', 'sce.wh_operation.report_service', 'sce.wh_operation.efficiency_service', 'sce.wh_operation.preflight', 'sce.wh_operation.sample_data', 'sce.wh_operation.cli'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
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
    name='main',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
