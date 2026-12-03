r"""
Run the whole side-conversation report in one go:
  1. src\extract.py    pull data from Zendesk   (period set at the top of extract.py)
  2. src\transform.py  build analysis tables
  3. src\report.py     build the Excel report in the output folder
  4. src\publish.py    copy Power BI-ready monthly files to the SharePoint folder

Run from the project folder:
    python main.py                  all three steps
    python main.py --skip-extract   rebuild from data already extracted
    python main.py --skip-report    skip the Excel report (faster)
    python main.py --skip-publish   do not copy files to SharePoint
In Jupyter:
    %run main.py
    %run main.py --skip-extract
"""

import runpy
import sys
import time
from pathlib import Path

SRC = Path(__file__).resolve().parent / "src"


def main():
    steps = ["extract", "transform", "report", "publish"]
    for step in ("extract", "report", "publish"):
        if f"--skip-{step}" in sys.argv:
            steps.remove(step)
    started = time.time()
    for n, step in enumerate(steps, start=1):
        print("\n" + "#" * 64)
        print(f"# Step {n} of {len(steps)}: {step}")
        print("#" * 64)
        runpy.run_path(str(SRC / f"{step}.py"), run_name="__main__")
    print(f"\nAll done in {(time.time() - started) / 60:.1f} minutes.")


if __name__ == "__main__":
    main()
