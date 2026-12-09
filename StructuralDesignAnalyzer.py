
"""Backward-compatible application launcher.

The application has been separated into independent modules.

The primary entry point is now main.py.

This file is retained for compatibility with existing
application shortcuts and build configurations.
"""

from main import main


if __name__ == "__main__":
    main()
