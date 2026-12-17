"""打包入口（PyInstaller 用；开发时用 `python -m omniview`）。"""
import sys

from omniview.main import main

if __name__ == "__main__":
    sys.exit(main())
