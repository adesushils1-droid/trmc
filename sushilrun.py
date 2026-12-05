import subprocess
import sys
import os

SCRIPTS = [
    "sto.py",
    "apinse1.py",
    "apinse2.py",
    "apinse3.py",
    "apinse4.py",
    "apinse5.py",
    "apinse6.py",
    "web.py",
]


def run_script(name):
    print(f"Running {name}...")
    result = subprocess.run([sys.executable, name], cwd=os.path.dirname(os.path.abspath(__file__)))
    if result.returncode != 0:
        print(f"{name} failed with exit code {result.returncode}")
        sys.exit(result.returncode)
    print(f"{name} completed.\n")


def main():
    for script in SCRIPTS:
        run_script(script)

    print("Committing and pushing to GitHub...")
    subprocess.run(["git", "add", "-A"], check=True)
    subprocess.run(["git", "commit", "-m", "Save all: run sushilrun.py sequence"], check=True)
    subprocess.run(["git", "push", "origin", "main"], check=True)
    print("Done! Changes saved to GitHub.")


if __name__ == "__main__":
    main()
