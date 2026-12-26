"""Windows 无控制台启动和退出入口。"""
import ctypes
import hashlib
from ctypes import wintypes
import os
from pathlib import Path
import sys
import threading
import time
import webbrowser

import server


class BrowserPages:
    def __init__(self):
        self.lock = threading.Lock()
        self.count = 0
        self.deadline = time.monotonic() + 120

    def update(self, change):
        with self.lock:
            self.count += change
            self.deadline = time.monotonic() + 5

    def expired(self):
        with self.lock:
            return self.count == 0 and time.monotonic() >= self.deadline


def run():
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.CreateEventW.argtypes = [ctypes.c_void_p, wintypes.BOOL, wintypes.BOOL, wintypes.LPCWSTR]
    kernel.CreateEventW.restype = wintypes.HANDLE
    kernel.SetEvent.argtypes = [wintypes.HANDLE]
    kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    name = 'Local\\GC9790Plus-' + os.path.normcase(server.BASE).replace('\\', '_')
    event = kernel.CreateEventW(None, True, False, name)
    if not event:
        raise ctypes.WinError(ctypes.get_last_error())
    running = ctypes.get_last_error() == 183
    address = Path(server.CFG_DIR) / ('local-port-%s.txt' % hashlib.sha256(name.encode()).hexdigest()[:12])
    try:
        if '--stop' in sys.argv:
            if running:
                kernel.SetEvent(event)
            return
        if running:
            for _ in range(50):
                if address.exists():
                    port = int(address.read_text('ascii'))
                    webbrowser.open(f'http://127.0.0.1:{port}/tcd')
                    return
                if kernel.WaitForSingleObject(event, 100) == 0:
                    return
            raise RuntimeError('服务仍在启动，请稍后重试')

        srv, port = server.make_server(int(server.load_settings().get('port') or server.PORT))
        with srv:
            srv.pages = BrowserPages()
            address.parent.mkdir(exist_ok=True)
            address.write_text(str(port), encoding='ascii')
            try:
                def wait_for_stop():
                    while kernel.WaitForSingleObject(event, 500) == 258:
                        if srv.pages.expired() and not server.folder_lock.locked():
                            break
                    srv.shutdown()

                threading.Thread(target=wait_for_stop, daemon=True).start()
                webbrowser.open(f'http://127.0.0.1:{port}/tcd')
                srv.serve_forever()
            finally:
                address.unlink(missing_ok=True)
    finally:
        kernel.CloseHandle(event)


if __name__ == '__main__':
    try:
        run()
    except BaseException as exc:
        server._log_exc('desktop')
        ctypes.windll.user32.MessageBoxW(None, str(exc), 'GC9790Plus', 16)
