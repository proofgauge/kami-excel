"""PyInstaller entry point: `kami.exe` with no arguments opens the browser GUI (double-click friendly);
with arguments it behaves exactly like the `kami` command."""
import sys

from kami_excel.cli import main

if __name__ == "__main__":
    sys.exit(main(sys.argv[1:] or ["gui"]))
