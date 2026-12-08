"""
一键启动器：
1. 检测本地记账服务 (http://127.0.0.1:8765/api/health) 是否已在运行；
2. 若未运行，在后台静默拉起服务进程（无黑框驻留）；
3. 服务就绪后自动用默认浏览器打开记账页面。
"""
from __future__ import annotations

from pathlib import Path
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser

HOST = "127.0.0.1"
PORT = 8765
BASE_URL = f"http://{HOST}:{PORT}"
HEALTH_URL = f"{BASE_URL}/api/health"


def is_server_alive(timeout: float = 0.6) -> bool:
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(HEALTH_URL, timeout=timeout) as resp:
            return resp.status == 200
    except (urllib.error.URLError, TimeoutError, OSError):
        return False


def start_background_server() -> None:
    root_dir = Path(__file__).resolve().parent
    creation_flags = 0
    if sys.platform == "win32":
        creation_flags = (
            getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
            | getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
        )

    subprocess.Popen(
        [sys.executable, "-m", "app.server", "--host", HOST, "--port", str(PORT)],
        cwd=str(root_dir),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        stdin=subprocess.DEVNULL,
        creationflags=creation_flags,
        close_fds=True,
    )


def main() -> int:
    if not is_server_alive():
        start_background_server()
        for _ in range(30):
            if is_server_alive(timeout=0.4):
                break
            time.sleep(0.15)
        else:
            print("启动本地记账服务超时，请尝试在终端运行: python -m app.server")
            return 1

    webbrowser.open(f"{BASE_URL}/")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
