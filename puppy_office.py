#!/usr/bin/env python3
"""小狗办公入口：无参数开界面，带参数走命令行。"""
import sys

from officecore.cli import main

if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
