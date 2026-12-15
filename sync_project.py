"""Copy only known application files to an existing Windows project."""
from pathlib import Path
import subprocess
import sys
import tempfile
import os

FILES = ("offline_setup.py","launcher.py","Phone-VSCode.bat","PHONE.md", "classic_mail.py","Local.bat","Check-Outlook.cmd", "ocr.txt","InstallOCR.bat", "resident.py","DisableStartup.bat", "gpt_action.py", "ChatGPT.bat", "CHATGPT.md", "cases.py", "mobile.py", "Mobile.bat", "knowledge.py", "knowledge.txt", "requirements.txt", "Start.bat",
         "KNOWLEDGE.md", "check_knowledge.py", "Start.command")


def update(repo, dest):
    def git(*args):
        return subprocess.check_output(["git", "-C", str(repo), *args])

    dest.mkdir(parents=True, exist_ok=True)
    pending = {}
    for name in FILES:
        path = dest / name
        if path.is_symlink():
            raise RuntimeError(f"Skipped symlink: {path}")
        data = git("show", f"HEAD:{name}")
        if name.endswith(".bat"):
            data = data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
        if path.exists():
            current = path.read_bytes()
            if current == data:
                continue
            revisions = git("log", "--format=%H", "--", name).decode().splitlines()
            if not any(git("show", f"{rev}:{name}").replace(b"\r\n", b"\n")
                       == current.replace(b"\r\n", b"\n") for rev in revisions):
                raise RuntimeError(f"Local edits protected: {path}")
        pending[path] = data
    for path, data in pending.items():
        with tempfile.NamedTemporaryFile(dir=dest, delete=False) as temp:
            temp.write(data)
        os.replace(temp.name, path)
    print(f"Updated {len(pending)} files in {dest}")


if __name__ == "__main__":
    update(Path(__file__).resolve().parent, Path(sys.argv[1]))
