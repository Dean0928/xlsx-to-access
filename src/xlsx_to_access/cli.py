import argparse
import json
import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path
from .backend import build
from .core import preflight, run


def main():
    parser = argparse.ArgumentParser(description="Convert local XLSX and CSV snapshots to ACCDB")
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--force", action="store_true", help="Rebuild unchanged workbooks")
    parser.add_argument("--check", action="store_true", help="Validate inputs without writing a database")
    args = parser.parse_args()
    try:
        config = json.loads(args.config.read_text(encoding="utf-8-sig"))
        paths = ("input_dir", "log_dir") if args.check else ("input_dir", "output_dir", "log_dir")
        for key in paths:
            path = Path(config[key]).expanduser()
            config[key] = str((args.config.resolve().parent / path).resolve())
        for key in ("recursive", "include_hidden"):
            if key in config and not isinstance(config[key], bool):
                raise ValueError(f"{key} must be a JSON boolean")
        settle = config.get("settle_seconds", 30)
        if not isinstance(settle, (int, float)) or settle < 0:
            raise ValueError("settle_seconds must be a nonnegative number")
        log_dir = Path(config["log_dir"])
        log_dir.mkdir(parents=True, exist_ok=True)
        handler = RotatingFileHandler(log_dir / "converter.log", maxBytes=5_000_000,
                                      backupCount=5, encoding="utf-8")
        logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                            handlers=[logging.StreamHandler(), handler] if sys.stderr else [handler],
                            force=True)
        if args.check:
            _, failures = preflight(config)
            return int(bool(failures))
        return run(config, build, args.force)
    except Exception:
        logging.exception("Run failed")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
