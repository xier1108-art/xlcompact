# PyInstaller spec — onefile, windowed (콘솔창 없음).
# tkinterdnd2는 tkdnd 네이티브 tcl 자산을 패키지 안에 동봉하는데, PyInstaller의
# 정적 분석이 이걸 자동으로 못 찾는 경우가 있어 collect_data_files로 명시한다.
from PyInstaller.utils.hooks import collect_data_files

datas = collect_data_files("tkinterdnd2")

a = Analysis(
    ["xlcompact/__main__.py"],
    pathex=["."],
    binaries=[],
    datas=datas,
    hiddenimports=["tkinterdnd2"],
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
    name="xlcompact",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    icon=None,
)
