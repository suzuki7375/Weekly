"""Per-user Windows sign-in shortcut and DPAPI-protected Action configuration."""
import json
from pathlib import Path
import sys


def shortcut():
    from win32com.shell import shell, shellcon
    folder = shell.SHGetFolderPath(0,shellcon.CSIDL_STARTUP,0,0)
    return Path(folder)/"1.6T Project Search.lnk"


def install(home,key,paths,mail):
    import win32crypt
    import win32com.client
    config = json.dumps([key,paths,mail]).encode()
    encrypted = win32crypt.CryptProtectData(config,"1.6T Project",None,None,None,1)
    (home/"action.dpapi").write_bytes(encrypted)
    link = win32com.client.Dispatch("WScript.Shell").CreateShortcut(str(shortcut()))
    link.TargetPath = sys.executable
    link.Arguments = f'"{Path(__file__).with_name("gpt_action.py").absolute()}" --resident'
    link.WorkingDirectory = str(Path(__file__).absolute().parent)
    link.WindowStyle = 7
    link.Save()


def load(home):
    import win32crypt
    data = (home/"action.dpapi").read_bytes()
    return json.loads(win32crypt.CryptUnprotectData(data,None,None,None,1)[1])


def remove(home):
    shortcut().unlink(missing_ok=True)
    (home/"action.dpapi").unlink(missing_ok=True)
