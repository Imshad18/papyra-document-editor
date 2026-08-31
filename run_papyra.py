#!/usr/bin/env python3
"""Launcher for running Papyra from source: python run_papyra.py [file]"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from papyra.app import main

if __name__ == "__main__":
    sys.exit(main())
