"""Prepare EndNote before CWYW and cancel only a private worker's library dialog."""
import ctypes
from ctypes import wintypes as wt
import os
from pathlib import Path
import subprocess
import time

def windows():
    result = []
    api = ctypes.windll.user32
    @ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    def visitor(hwnd, _):
        title = ctypes.create_unicode_buffer(512)
        api.GetWindowTextW(wt.HWND(hwnd), title, len(title))
        if title.value:
            pid = wt.DWORD()
            api.GetWindowThreadProcessId(wt.HWND(hwnd), ctypes.byref(pid))
            result.append((pid.value, hwnd, title.value))
        return True
    api.EnumWindows(visitor, 0)
    return result


def prepare(path):
    """Don't start a second library when the requested one is already active."""
    library = Path(path)
    def ready():
        seen = windows()
        owners = {pid for pid, _, title in seen if title.casefold().startswith('endnote 21')}
        name = library.name.casefold()
        return any(pid in owners and title.casefold() in (name, 'endnote 21 - '+name)
                   for pid, _, title in seen)
    if ready():
        return
    os.startfile(str(library))
    deadline = time.monotonic() + 35
    while not ready():
        if time.monotonic() >= deadline:
            raise RuntimeError('EndNote 21 did not activate the selected .enl. Check open dialogs and library association.')
        time.sleep(.4)
    time.sleep(1)


def run_worker(cmd, folder):
    """Limit dialog handling to the isolated scratch document. Never kill WPS."""
    folder = Path(folder)
    with (folder/'worker.log').open('wb') as log:
        job = subprocess.Popen(cmd, stdout=log, stderr=subprocess.STDOUT,
                               creationflags=subprocess.CREATE_NO_WINDOW)
        start = time.monotonic()
        cancelled = set()
        try:
            while job.poll() is None:
                marker = folder/'hwnd.txt'
                if marker.exists():
                    raw = marker.read_text(encoding='ascii').strip()
                    if raw.isdigit() and int(raw):
                        pid = wt.DWORD()
                        api = ctypes.windll.user32
                        api.GetWindowThreadProcessId(wt.HWND(int(raw)), ctypes.byref(pid))
                        for owner, hwnd, name in windows():
                            if not pid.value or owner != pid.value or hwnd in cancelled:
                                continue
                            if name.strip(' :：') not in ('Select a Reference Library', '选择参考文献库', '选择文献库'):
                                continue
                            cls = ctypes.create_unicode_buffer(64)
                            api.GetClassNameW(wt.HWND(hwnd), cls, len(cls))
                            if cls.value == '#32770':
                                api.PostMessageW(wt.HWND(hwnd), 0x0010, 0, 0)
                                cancelled.add(hwnd)
                if time.monotonic()-start > 210:
                    raise TimeoutError('EndNote CWYW exceeded 210 seconds. Check EndNote dialogs before retrying.')
                time.sleep(.35)
        finally:
            if job.poll() is None:
                job.terminate()
                job.wait(timeout=5)
        if cancelled:
            raise RuntimeError('CWYW requested another library. Check that the active library matches the document.')
    if job.returncode:
        raise RuntimeError('Native CWYW failed: ' + (folder/'worker.log').read_text(encoding='utf8',errors='replace')[:650])
