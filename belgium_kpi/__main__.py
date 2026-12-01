"""Keep the old command working while delegating to the generic package."""
from positive_balance_kpi.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
