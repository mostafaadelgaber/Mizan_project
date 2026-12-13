# -*- coding: utf-8 -*-
"""Single-instance guard for the whole suite.

A named mutex decides who is primary. The primary listens on a random local port
(written with a random token to the app data folder). Secondary launches send their
arguments (e.g. PDF paths from the Explorer context menu) to it and exit.
Only existing .pdf files are accepted from the socket.
"""

import ctypes
import json
import os
import secrets
import socket
import sys
import threading
import time
from typing import Callable, Optional

from core.log import get_logger
from core.paths import app_data_dir

log = get_logger("single_instance")

MUTEX_NAME = r"Local\MizanSuite_SingleInstance"
ERROR_ALREADY_EXISTS = 183
INFO_FILE = "ipc.json"


class SingleInstance:
    def __init__(self) -> None:
        self._handle = None
        self._server: Optional[socket.socket] = None
        self._token = secrets.token_hex(16)
        self._stop = threading.Event()

    def acquire(self) -> bool:
        """Return True when this process is the primary instance."""
        if sys.platform != "win32":
            return True
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateMutexW.restype = ctypes.c_void_p
        kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
        handle = kernel32.CreateMutexW(None, False, MUTEX_NAME)
        already = ctypes.get_last_error() == ERROR_ALREADY_EXISTS
        if not handle:
            return True
        if already:
            kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
            kernel32.CloseHandle(handle)
            return False
        self._handle = handle
        return True

    def start_server(self, on_message: Callable[[dict], None]) -> None:
        server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        server.bind(("127.0.0.1", 0))
        server.listen(8)
        server.settimeout(0.5)
        self._server = server
        info = {"port": server.getsockname()[1], "token": self._token, "pid": os.getpid()}
        (app_data_dir() / INFO_FILE).write_text(json.dumps(info), encoding="utf-8")
        threading.Thread(target=self._serve, args=(on_message,), daemon=True, name="ipc-server").start()

    def _serve(self, on_message: Callable[[dict], None]) -> None:
        while not self._stop.is_set():
            try:
                conn, _addr = self._server.accept()
            except socket.timeout:
                continue
            except OSError:
                break
            try:
                conn.settimeout(2.0)
                data = b""
                while len(data) < 1_000_000:
                    chunk = conn.recv(65536)
                    if not chunk:
                        break
                    data += chunk
                message = json.loads(data.decode("utf-8"))
                if message.get("token") == self._token:
                    on_message(message)
            except Exception as exc:  # malformed client must never kill the server
                log.warning("Rejected IPC message: %s", exc)
            finally:
                conn.close()

    def stop(self) -> None:
        self._stop.set()
        try:
            if self._server:
                self._server.close()
            (app_data_dir() / INFO_FILE).unlink(missing_ok=True)
        except OSError:
            pass
        if self._handle and sys.platform == "win32":
            ctypes.WinDLL("kernel32").CloseHandle(ctypes.c_void_p(self._handle))
            self._handle = None


def send_to_primary(message: dict, timeout_total: float = 8.0) -> bool:
    """Send a message to the running instance; retries while it is still starting."""
    deadline = time.time() + timeout_total
    while time.time() < deadline:
        try:
            info = json.loads((app_data_dir() / INFO_FILE).read_text(encoding="utf-8"))
            with socket.create_connection(("127.0.0.1", int(info["port"])), timeout=1.5) as conn:
                payload = dict(message, token=info["token"])
                conn.sendall(json.dumps(payload).encode("utf-8"))
            return True
        except (OSError, ValueError, KeyError):
            time.sleep(0.25)
    return False
