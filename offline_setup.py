"""Prepare the bundled CPython 3.13 x64 wheels without network access."""
from pathlib import Path
import hashlib
import subprocess
import sys

root = Path(__file__).resolve().parent


def prepare():
    manifest = root / "offline.lock"
    stamp = hashlib.sha256(manifest.read_bytes()).hexdigest()
    env = root / ".project-55"
    python = env / "Scripts" / "python.exe"
    marker = env / "ready"
    if python.exists() and marker.exists() and marker.read_text() == stamp:
        return
    print("Preparing the local environment. No internet download is needed.", flush=True)
    if not python.exists():
        subprocess.run([sys.executable, "-I", "-m", "venv", str(env)], check=True)
    pip = [str(python), "-I", "-m", "pip", "--isolated", "--disable-pip-version-check"]
    subprocess.run(pip + ["install", "--no-index", "--find-links", str(root / "wheels"),
                          "--only-binary=:all:", "--require-hashes", "--no-compile",
                          "-r", str(manifest)], check=True)
    subprocess.run(pip + ["check"], check=True)
    subprocess.run([str(python), "-I", "-c",
                    "import tkinter, docx, pptx, pypdf, bs4, requests, PIL, win32com.client, openpyxl"], check=True)
    marker.write_text(stamp)


if __name__ == "__main__":
    prepare()
