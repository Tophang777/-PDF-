# build.spec
# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

# 添加所有需要的Python文件
a = Analysis(
    ['pdfall.py', 'pdf5.py', 'pdf9.py'],  # 主文件和模块文件
    pathex=[],
    binaries=[],
    datas=[],  # 如果需要包含其他数据文件，在这里添加
    hiddenimports=[
        'pdfplumber',
        'pandas',
        'openpyxl',
        'tkinter',
        'pdfplumber.pdf',
        'pdfplumber.page',
        'pdfplumber.table',
        # 添加其他可能需要的隐藏导入
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

# 设置exe文件选项
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='PDF税务处理系统',  # exe文件名
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,  # 使用UPX压缩，需要安装UPX
    console=False,  # 不显示控制台窗口（GUI程序）
    icon=None,  # 可以设置图标路径，如: 'icon.ico'
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)