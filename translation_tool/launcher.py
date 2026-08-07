"""
launcher.py — PyInstaller EXE entry point v2.7
Fixes blank screen: uses subprocess with DETACHED_PROCESS flag,
socket polling for ready state, single browser open.
"""
import os
import sys
import time
import socket
import threading
import webbrowser
import subprocess

PORT = 8501
URL  = f"http://localhost:{PORT}"


def _is_port_open() -> bool:
    try:
        with socket.create_connection(("127.0.0.1", PORT), timeout=1):
            return True
    except OSError:
        return False


def _kill_existing():
    """Kill anything on PORT before starting."""
    if not _is_port_open():
        return
    try:
        if sys.platform == "win32":
            result = subprocess.run(
                ["netstat", "-aon"],
                capture_output=True, text=True
            )
            for line in result.stdout.splitlines():
                if f":{PORT}" in line and "LISTENING" in line:
                    parts = line.split()
                    pid = parts[-1]
                    subprocess.run(["taskkill", "/F", "/PID", pid],
                                   capture_output=True)
            time.sleep(1)
    except Exception:
        pass


def _open_browser_when_ready():
    """Wait until server responds, then open browser exactly once."""
    for _ in range(60):
        if _is_port_open():
            time.sleep(0.8)      # brief extra wait for Streamlit to fully init
            webbrowser.open(URL)
            return
        time.sleep(0.5)
    # Fallback: open anyway
    webbrowser.open(URL)


def _ensure_dirs(base: str):
    """Create required directories next to the exe."""
    for d in [
        "uploads", "outputs", "outputs/processed_docs",
        "outputs/reports", "logs", "glossary",
        "compare_output", "temp", "rules"
    ]:
        os.makedirs(os.path.join(base, d), exist_ok=True)


def main():
    # Base dir = folder containing the exe (frozen) or script (dev)
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
        meipass  = sys._MEIPASS
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        meipass  = base_dir

    app_path = os.path.join(meipass, "app.py")

    # Ensure output dirs exist alongside exe
    _ensure_dirs(base_dir)

    # Change working directory so relative paths (uploads/, outputs/, rules/) work
    os.chdir(base_dir)

    # Kill any existing server on PORT
    _kill_existing()

    # Start browser opener in background
    threading.Thread(target=_open_browser_when_ready, daemon=True).start()

    # Build Streamlit command
    cmd = [
        sys.executable, "-m", "streamlit", "run", app_path,
        "--server.headless",           "true",
        "--server.port",               str(PORT),
        "--server.address",            "127.0.0.1",
        "--browser.gatherUsageStats",  "false",
        "--server.maxUploadSize",      "500",
        "--server.enableCORS",         "false",
        "--server.enableXsrfProtection", "false",
    ]

    # Run Streamlit — blocks until closed
    env = os.environ.copy()
    env["PYTHONPATH"] = meipass + os.pathsep + env.get("PYTHONPATH", "")
    subprocess.run(cmd, env=env)


if __name__ == "__main__":
    main()
