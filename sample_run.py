

from pathlib import Path
from src.generator import run

DATA = Path("data") / "sales.csv"
OUT = Path("outputs") / "sales_report.xlsx"
CHART = Path("screenshots") / "sales_chart.png"

if __name__ == "__main__":
    OUT.parent.mkdir(parents=True, exist_ok=True)
    CHART.parent.mkdir(parents=True, exist_ok=True)
    run(str(DATA), str(OUT), str(CHART))
    print("Sample run complete. Check `outputs/` and `screenshots/`.")
