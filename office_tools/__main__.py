"""Allow running the package as `python -m office_tools`."""

from office_tools.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
