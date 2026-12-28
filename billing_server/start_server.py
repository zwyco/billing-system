#!/usr/bin/env python3
"""
start_server.py — One-Click Startup Script for Enterprise Billing Server
Double-click on Windows or run `python start_server.py` to start.
"""
import os
import sys

# Ensure billing_server directory is in sys.path
CUR_DIR = os.path.dirname(os.path.abspath(__file__))
if CUR_DIR not in sys.path:
    sys.path.insert(0, CUR_DIR)

from server.web_server import run_server

if __name__ == "__main__":
    run_server()
