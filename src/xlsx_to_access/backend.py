import sys

if sys.platform == "win32":
    from .access import build
else:
    from .jackcess import build

__all__ = ["build"]
