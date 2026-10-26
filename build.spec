# PyInstaller spec — onefile, windowed (콘솔창 없음).
# 화면은 pywebview(Windows에 기본 설치된 Edge WebView2)로 띄운다. 화면 파일
# (xlcompact/ui/web)과 pywebview가 쓰는 WebView2 로더 DLL 등을 함께 묶는다.
from PyInstaller.utils.hooks import collect_data_files

datas = [("xlcompact/ui/web", "xlcompact/ui/web")]
datas += collect_data_files("webview")

a = Analysis(
    ["xlcompact/__main__.py"],
    pathex=["."],
    binaries=[],
    datas=datas,
    hiddenimports=["webview.platforms.edgechromium", "webview.platforms.winforms", "clr"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # 화면을 웹뷰로 바꿔서 tkinter는 더 이상 필요 없다 (exe 크기를 줄인다)
    excludes=["tkinter", "_tkinter"],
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
