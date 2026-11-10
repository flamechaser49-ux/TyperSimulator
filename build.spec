# -*- mode: python ; coding: utf-8 -*-
# TyperSimulator 构建脚本（瘦身版）
#
# 相比之前直接传 PyInstaller CLI 参数，用 spec 做两件 CLI 做不到的事：
#   1) excludes：砍掉静态分析误收的重模块链。PyInstaller 的分析不放过 try/except
#      守卫和函数级 import，于是 ctypes→sysconfig→_osx_support→tempfile→random
#      这条 macOS 专用死链把 hashlib→libcrypto-3.dll（1.77MB 压缩）拖进了包。
#      运行时探针已证实：app 全套 import 跑完后
#      这些模块在 sys.modules 里一个都不出现。
#   2) 过滤 a.datas：裁掉 Tcl 的 tzdata（时区数据）与 msgs（本地化文本），
#      保留 encoding（cp936 等编解码表，GBK 文件名/剪贴板转换需要）。
#
# 构建：cd typing_simulator && python -m PyInstaller --noconfirm build.spec

EXCLUDE_MODULES = [
    # ── crypto / decimal 重链（tempfile→random→{hashlib→libcrypto-3.dll 1.77MBc,
    #    statistics→fractions→decimal→_decimal.pyd 0.14MBc}；运行时零加载）──
    'random', 'secrets', 'hashlib', '_hashlib',
    'statistics', 'fractions', 'decimal', '_decimal',
    'tempfile',
    # ── 压缩扩展：zipfile/shutil/tarfile 对 bz2/lzma 全是 try/except ImportError
    #    守卫（zipfile:25-32、shutil:22/29、tarfile:382/394），docx 的 zip 部件
    #    全是 deflate（走内建 zlib），缺 bz2/lzma 只废掉 BZIP2/LZMA 压缩的 zip ──
    'bz2', '_bz2', 'lzma', '_lzma', 'gzip', 'tarfile',
    # ── 网络：Windows 上 subprocess 走 msvcrt 分支，select/selectors 是 POSIX
    #    分支的 import（subprocess:124-125）；socket/ssl 仅被 platform（函数级
    #    :693）与 types.__getattr__ 的 CapsuleType 懒解析（types:341）引用，
    #    运行时探针零加载 ──
    'ssl', '_ssl', 'socket', '_socket', 'select', 'selectors',
    # ── CLI/调试家族：argparse 的闭包内引用全在各模块 __main__ 块或 CLI 函数里
    #    （pickle:1834/code:376 为 __main__ 守卫；ast:1837/tokenize:503/dis:1055/
    #    calendar:700/py_compile:177/inspect:3417/zipfile:2317 均为函数级 CLI 入口），
    #    doctest 只在 heapq:602 的 __main__ 守卫里；pdb/pydoc/platform/webbrowser
    #    仅经 doctest→pdb→pydoc 函数级链到达——运行时探针零加载。
    #    不排除 inspect/ast/dis/tokenize/pickle/calendar：它们被 dataclasses:5、
    #    rlcompleter:34、bdb:7、cmd:45、tracemalloc:6、_strptime:16 以体级 import
    #    引用，留着只是几百 KB 的 PYZ，换来零崩溃风险。
    'argparse', 'doctest', 'pdb', 'pydoc', 'platform', 'webbrowser',
]

# Tcl 数据过滤：砍 tzdata（时区库 0.28MBc/609 条）与 msgs（本地化文本
# 0.05MBc/145 条）；保留 encoding（cp936 等）、图片、tcl 脚本本体。
def _keep_data(dest):
    p = dest.replace('\\', '/')
    return not ('/tzdata/' in p or '/msgs/' in p)

a = Analysis(
    ['app/TyperSimulator.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDE_MODULES,
    noarchive=False,
)
a.datas = [d for d in a.datas if _keep_data(d[0])]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='TyperSimulator',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    manifest='dpi.manifest',
)
