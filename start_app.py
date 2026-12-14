"""
Start the Job Finder app.

    python start_app.py        (or: py start_app.py)

The first start downloads what the app needs (about 90 MB, with a progress
bar), then opens your browser at http://localhost:8501. Later starts skip the
download. Keep this window open while you use the app; close it to stop.
"""
import os
import subprocess
import sys
import threading
import webbrowser
from importlib import metadata

URL = "http://localhost:8501"
NEEDED = {"streamlit": (1, 50), "pandas": (2, 0), "openpyxl": (3, 1), "requests": (2, 28)}


def have_requirements():
    for pkg, minimum in NEEDED.items():
        try:
            parts = metadata.version(pkg).split(".")
            if tuple(int("".join(ch for ch in p if ch.isdigit()) or 0) for p in parts[:2]) < minimum:
                return False
        except metadata.PackageNotFoundError:
            return False
    return True


def main():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    if have_requirements():
        print("Requirements already installed.", flush=True)
    else:
        print("First start: downloading what the app needs (about 90 MB).", flush=True)
        print("This can take a few minutes on a slow connection; progress is shown below.\n", flush=True)
        code = subprocess.call([sys.executable, "-m", "pip", "install", "--prefer-binary",
                                "--disable-pip-version-check", "-r", "requirements.txt"])
        if code != 0:
            print("\nSome packages didn't install. The app will try to start anyway.", flush=True)
    print(f"\nJob Finder is starting at {URL}")
    print("Keep this window open while you use the app. Close it (or press Ctrl+C) to stop.\n", flush=True)
    threading.Timer(6, lambda: webbrowser.open(URL)).start()
    try:
        subprocess.call([sys.executable, "-m", "streamlit", "run", "app.py"])
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
