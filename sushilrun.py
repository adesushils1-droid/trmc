import glob
import os
import re
import subprocess
import sys
from datetime import date

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def apinse_number(name):
    m = re.fullmatch(r"apinse(\d+)\.py", name)
    return int(m.group(1)) if m else None


def discover_apinse_files():
    files = []
    for path in glob.glob(os.path.join(BASE_DIR, "apinse*.py")):
        name = os.path.basename(path)
        num = apinse_number(name)
        if num is not None:
            files.append((num, name))
    files.sort(key=lambda x: x[0])
    return [name for _, name in files]


def is_weekend(today: date):
    return today.weekday() >= 5  # 5=Sat, 6=Sun


def is_market_holiday(today: date):
    import json
    from pathlib import Path

    holiday_file = Path(BASE_DIR) / "nse_holidays_upto_2040.json"
    fallback_file = Path(BASE_DIR) / "nse_holidays_2026.json"
    file_to_use = holiday_file if holiday_file.exists() else fallback_file
    if not file_to_use.exists():
        print("Warning: No holiday file found, assuming no holidays", file=sys.stderr)
        return False
    with open(file_to_use) as f:
        data = json.load(f)
    today_str = today.isoformat()
    for h in data.get("holidays", []):
        if h["date"] == today_str:
            return True
    return False


SCRIPTS = ["sto.py"] + discover_apinse_files() + ["web.py"]


def run_script(name):
    print(f"Running {name}...")
    result = subprocess.run([sys.executable, name], cwd=BASE_DIR)
    if result.returncode != 0:
        print(f"{name} failed with exit code {result.returncode}")
        sys.exit(result.returncode)
    print(f"{name} completed.\n")


def main():
    today = date.today()

    if is_weekend(today):
        print(f"Today ({today.isoformat()}) is a weekend. Skipping run.")
        return

    if is_market_holiday(today):
        print(f"Today ({today.isoformat()}) is a market holiday. Skipping run.")
        return

    print(f"Today ({today.isoformat()}) is a trading day. Proceeding with run...\n")

    for script in SCRIPTS:
        run_script(script)

    print("Committing and pushing to GitHub...")
    subprocess.run(["git", "add", "-A"], check=True, cwd=BASE_DIR)
    subprocess.run(["git", "commit", "-m", "Save all: run sushilrun.py sequence"], check=True, cwd=BASE_DIR)
    subprocess.run(["git", "push", "origin", "main"], check=True, cwd=BASE_DIR)
    print("Done! Changes saved to GitHub.")


if __name__ == "__main__":
    main()
