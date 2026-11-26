"""Open the desktop window, or run a configured batch from a scheduler."""
import sys


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] in {"--config", "--force", "--check", "--help"}:
        from xlsx_to_access.cli import main
        raise SystemExit(main())
    from xlsx_to_access.gui import main
    main()
