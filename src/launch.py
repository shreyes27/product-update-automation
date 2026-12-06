"""Start the local web server, open its page, and shut it down on Ctrl+C."""

from __future__ import annotations

import os
import signal
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
URL = "http://127.0.0.1:8765"


def main() -> int:
    command = [sys.executable, "-m", "uvicorn", "src.web_app:app", "--host", "127.0.0.1", "--port", "8765"]
    flags = subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0
    try:
        server = subprocess.Popen(command, cwd=ROOT, creationflags=flags)
    except OSError as exc:
        print(f"Could not start the local server: {exc}")
        return 1

    try:
        deadline = time.monotonic() + 20
        while time.monotonic() < deadline:
            if server.poll() is not None:
                print("The server stopped before becoming ready. The port may already be in use.")
                return int(server.returncode or 1)
            try:
                with urllib.request.urlopen(f"{URL}/api/health", timeout=0.5) as response:
                    if response.status == 200:
                        break
            except (OSError, urllib.error.URLError):
                time.sleep(0.25)
        else:
            print("The server did not become ready within 20 seconds.")
            return 1

        print(f"Product Update Automation is running at {URL}")
        print("Keep this window open. Press Ctrl+C here to stop the server safely.")
        if not webbrowser.open(URL):
            print(f"Open this address in your browser: {URL}")
        return server.wait()
    except KeyboardInterrupt:
        print("Stopping the local server...")
        return 0
    finally:
        if server.poll() is None:
            try:
                if os.name == "nt":
                    server.send_signal(signal.CTRL_BREAK_EVENT)
                else:
                    server.terminate()
                server.wait(timeout=8)
            except (OSError, subprocess.TimeoutExpired):
                server.kill()
                server.wait(timeout=3)


if __name__ == "__main__":
    raise SystemExit(main())
