# -*- mode: python ; coding: utf-8 -*-


# 体积优化：排除 openpyxl 的可选重依赖（本项目仅用 read_only/data_only 读纯数据，
# 不涉及图表、图片、样式等，因此这些可选依赖不会被真正使用）。
EXCLUDES = [
    # openpyxl 可选依赖（图表/图片/样式相关，本项目用不到）
    "numpy", "PIL", "Pillow", "lxml", "bs4", "soupsieve", "yaml",
    "defusedxml", "matplotlib", "scipy", "pandas", "openpyxl.drawing",
    "openpyxl.chart",
    # 无关的标准库 / 调试模块
    "unittest", "pydoc", "doctest", "tkinter.test", "test",
    "lib2to3", "xmlrpc", "turtle", "idlelib",
    # 未使用的第三方
    "setuptools", "pip", "wheel",
]

a = Analysis(
    ['lookexpress_gui.py'],
    pathex=[],
    binaries=[],
    datas=[('../assets/app_icon.png', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=1,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='聚水潭物流轨迹查询',
    debug=False,
    bootloader_ignore_signals=False,
    strip=True,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['../assets/app_icon.ico'],
)
