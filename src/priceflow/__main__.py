"""Allow running via `python -m priceflow`."""

from priceflow.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
