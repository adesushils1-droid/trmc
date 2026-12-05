import glob
import os
import re
import subprocess
import sys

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


SCRIPTS = ["sto.py"] + discover_apinse_files() + ["web.py"]


def run_script(name):
    print(f"Running {name}...")
    result = subprocess.run([sys.executable, name], cwd=BASE_DIR)
    if result.returncode != 0:
        print(f"{name} failed with exit code {result.returncode}")
        sys.exit(result.returncode)
    print(f"{name} completed.\n")


def main():
    for script in SCRIPTS:
        run_script(script)

    print("Committing and pushing to GitHub...")
    subprocess.run(["git", "add", "-A"], check=True, cwd=BASE_DIR)
    subprocess.run(["git", "commit", "-m", "Save all: run sushilrun.py sequence"], check=True, cwd=BASE_DIR)
    subprocess.run(["git", "push", "origin", "main"], check=True, cwd=BASE_DIR)
    print("Done! Changes saved to GitHub.")


if __name__ == "__main__":
    main()
