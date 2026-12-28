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

    # 1. Check required packaging & runtime dependencies (including cryptography>=42 for AES-256-GCM .ebak vaults)
    missing_pkgs = []
    for mod_name, pip_spec in (
        ("PyInstaller", "pyinstaller"),
        ("openpyxl", "openpyxl>=3.1.0"),
        ("cryptography", "cryptography>=42.0.0"),
        ("defusedxml", "defusedxml>=0.7.1"),
    ):
        try:
            __import__(mod_name)
        except ImportError:
            missing_pkgs.append(pip_spec)
    if missing_pkgs:
        print(f"[!] Missing build/runtime packages ({', '.join(missing_pkgs)}). Installing via pip...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_pkgs])

    # 2. Add-data syntax: on Windows it uses ';' on Mac/Linux ':'
    sep = ";" if sys.platform.startswith("win") else ":"
    web_data = f"web{sep}web"
    docs_data = f"docs{sep}docs"

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--onedir",
        "--name", "BillingServer",
        "--add-data", web_data,
        "--add-data", docs_data,
        "--hidden-import", "openpyxl",
        "--hidden-import", "defusedxml",
        "--hidden-import", "sqlite3",
        "--collect-all", "cryptography",
        "--hidden-import", "cryptography",
        "--hidden-import", "cryptography.hazmat.primitives.ciphers.aead",
        "--hidden-import", "cryptography.hazmat.bindings._rust",
        os.path.join(BASE_DIR, "start_server.py")
    ]

    print(f"[*] Running PyInstaller command:\n{' '.join(cmd)}\n")
    ret = subprocess.call(cmd, cwd=BASE_DIR)

    if ret == 0:
        dist_dir = os.path.join(BASE_DIR, "dist", "BillingServer")
        cfg_src = os.path.join(BASE_DIR, "server_config.json")
        if os.path.exists(cfg_src) and os.path.isdir(dist_dir):
            shutil.copy2(cfg_src, os.path.join(dist_dir, "server_config.json"))
            print(f"[*] Copied server_config.json -> {dist_dir}")
        print("=" * 65)
        print("  BUILD SUCCESSFUL!")
        print(f"  Executable folder: {dist_dir}")
        print("  To run: Double-click BillingServer.exe inside that folder!")
        print("=" * 65)
    else:
        print(f"[!] PyInstaller failed with exit code {ret}")
        sys.exit(ret)


if __name__ == "__main__":
    build()
