"""
build_exe.py — Automated PyInstaller Packager for BillingServer.exe
Builds a standalone executable bundle so the server PC does not need Python installed!
"""
import os
import sys
import subprocess
import shutil

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def build():
    print("=" * 65)
    print("  BUILDING STANDALONE BillingServer.exe FOR WINDOWS")
    print("=" * 65)

    # 1. Check pyinstaller
    try:
        import PyInstaller
    except ImportError:
        print("[!] PyInstaller is not installed. Installing via pip...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller", "openpyxl"])

    # 2. Add-data syntax: on Windows it uses ';' on Mac/Linux ':'
    sep = ";" if sys.platform.startswith("win") else ":"
    web_data = f"web{sep}web"

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--onedir",
        "--name", "BillingServer",
        "--add-data", web_data,
        "--hidden-import", "openpyxl",
        "--hidden-import", "sqlite3",
        os.path.join(BASE_DIR, "start_server.py")
    ]

    print(f"[*] Running PyInstaller command:\n{' '.join(cmd)}\n")
    ret = subprocess.call(cmd, cwd=BASE_DIR)

    if ret == 0:
        dist_dir = os.path.join(BASE_DIR, "dist", "BillingServer")
        print("=" * 65)
        print("  BUILD SUCCESSFUL!")
        print(f"  Executable folder: {dist_dir}")
        print("  To run: Double-click BillingServer.exe inside that folder!")
        print("=" * 65)
    else:
        print(f"[!] PyInstaller failed with exit code {ret}")

if __name__ == "__main__":
    build()
