from __future__ import annotations

import os
import socket
import sys
import threading
import webbrowser
from pathlib import Path
from werkzeug.serving import make_server

from .db import DEFAULT_DB_PATH
from .web import create_app


def _find_free_port(host: str, preferred: int) -> int:
    for port in range(preferred, preferred + 40):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((host, port))
                return port
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        return int(s.getsockname()[1])


def _configure_console_utf8() -> None:
    """Prevent UnicodeEncodeError on Windows CP1252/CP949 consoles when printing Korean."""
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def main(argv: list[str] | None = None) -> None:
    _configure_console_utf8()
    args = argv if argv is not None else sys.argv[1:]
    no_browser = ("--no-browser" in args) or (os.environ.get("TX_TRACKER_NO_BROWSER") == "1")

    host = "127.0.0.1"
    preferred_port = int(os.environ.get("TX_TRACKER_PORT", "8765"))
    port = _find_free_port(host, preferred_port)
    db_path = Path(os.environ.get("TX_TRACKER_DB_PATH", str(DEFAULT_DB_PATH)))

    server_holder: dict = {}

    def _trigger_shutdown() -> None:
        srv = server_holder.get("server")
        if srv is not None:
            threading.Thread(target=srv.shutdown, daemon=True).start()

    app = create_app(db_path=db_path, on_shutdown=_trigger_shutdown)
    server = make_server(host, port, app, threaded=True)
    server_holder["server"] = server

    url = f"http://{host}:{port}"
    print("=" * 56)
    print(f"  거래추적기 시작: {url}")
    print(f"  데이터 저장 폴더: {db_path.parent}")
    print("  100% 내 PC 로컬 실행 · 외부 서버로 전송되지 않습니다.")
    print("  종료하려면 웹 화면 우측 상단 [종료] 또는 Ctrl+C를 누르세요.")
    print("=" * 56)

    if not no_browser:
        threading.Timer(0.7, webbrowser.open, args=[url]).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        print("거래추적기를 안전하게 종료했습니다.")


if __name__ == "__main__":
    main()
