"""Read-only Windows process and modal-window inventory for a bounded Word job."""
import ctypes as c
from ctypes import wintypes as w


def inventory():
    kernel = c.WinDLL('kernel32', use_last_error=True)
    user = c.WinDLL('user32', use_last_error=True)
    class Entry(c.Structure):
        _fields_ = [('size', w.DWORD), ('usage', w.DWORD), ('pid', w.DWORD),
                    ('heap', c.c_size_t), ('module', w.DWORD), ('threads', w.DWORD),
                    ('parent', w.DWORD), ('priority', w.LONG), ('flags', w.DWORD),
                    ('exe', w.WCHAR * 260)]
    kernel.CreateToolhelp32Snapshot.restype = w.HANDLE
    snap = kernel.CreateToolhelp32Snapshot(2, 0)
    if snap == w.HANDLE(-1).value:
        raise c.WinError(c.get_last_error())
    pids = set()
    try:
        entry = Entry()
        entry.size = c.sizeof(entry)
        for call in (kernel.Process32FirstW, kernel.Process32NextW):
            call.argtypes = (w.HANDLE, c.POINTER(Entry))
        ok = kernel.Process32FirstW(snap, c.byref(entry))
        while ok:
            if entry.exe.lower() == 'winword.exe':
                pids.add(entry.pid)
            ok = kernel.Process32NextW(snap, c.byref(entry))
        if c.get_last_error() != 18:
            raise c.WinError(c.get_last_error())
    finally:
        kernel.CloseHandle(w.HANDLE(snap))
    dialogs = set()
    if pids:
        @c.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)
        def visit(hwnd, unused):
            pid = w.DWORD()
            user.GetWindowThreadProcessId(w.HWND(hwnd), c.byref(pid))
            if pid.value in pids and user.IsWindowVisible(w.HWND(hwnd)):
                name = c.create_unicode_buffer(100)
                user.GetClassNameW(w.HWND(hwnd), name, len(name))
                if name.value == '#32770':
                    dialogs.add(pid.value)
            return True
        if not user.EnumWindows(visit, 0):
            raise c.WinError(c.get_last_error())
    return sorted(pids), sorted(dialogs)
