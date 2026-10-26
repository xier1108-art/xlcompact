"""창 프로그램 진입점. python -m xlcompact 또는 패키징된 exe에서 실행된다."""
from __future__ import annotations

import sys
from pathlib import Path

import webview
from webview.dom import DOMEventHandler

from xlcompact.ui.api import Api

# exe로 빌드된 경우 번들된 화면(index.html)은 PyInstaller가 풀어놓은 임시
# 위치(_MEIPASS)에서 읽는다.
if getattr(sys, "frozen", False):
    WEB_DIR = Path(getattr(sys, "_MEIPASS")) / "xlcompact" / "ui" / "web"
else:
    WEB_DIR = Path(__file__).resolve().parent / "ui" / "web"


def _initial_background() -> str:
    """WebView2가 화면을 그리기 전 잠깐 보이는 창 배경을 OS 테마에 맞춘다
    (안 그러면 다크 모드에서 시작할 때 흰 화면이 번쩍인다)."""
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            light, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return "#faf8f4" if light else "#0c0d0f"
    except OSError:
        return "#faf8f4"


def main() -> None:
    api = Api()
    window = webview.create_window(
        "엑셀 압축기",
        url=str(WEB_DIR / "index.html"),
        js_api=api,
        width=980,
        height=760,
        min_size=(720, 520),
        background_color=_initial_background(),
    )
    api.attach(window)

    def on_drop(event: dict) -> None:
        files = event.get("dataTransfer", {}).get("files", [])
        paths = [f["pywebviewFullPath"] for f in files if f.get("pywebviewFullPath")]
        if paths:
            api.add_paths(paths)

    def on_loaded() -> None:
        window.dom.document.events.drop += DOMEventHandler(on_drop, True, True)

    window.events.loaded += on_loaded
    webview.start()


if __name__ == "__main__":
    main()
