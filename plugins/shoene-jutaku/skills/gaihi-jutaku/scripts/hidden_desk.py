# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""Excel・Word を使う PowerShell を、見えない別のデスクトップで動かす（「発行中…」の窓をお客様の画面に出さない）。

使い方（ほかの道具から）：
    import hidden_desk
    r = hidden_desk.run(["powershell", "-NoProfile", "-File", "x.ps1", ...], timeout=600)
    r.returncode, r.stdout, r.stderr   （subprocess.run(capture_output=True, text=True) と同じ形）

- Excel の Visible=false・DisplayAlerts=false では「発行中…」（PDF の書き出し）の窓は消えない。
  そこで、自分のデスクトップ（CreateDesktop）を作り、STARTUPINFO.lpDesktop にその名前を入れて CreateProcess する。
  その中で動いた Excel・Word の窓は、お客様の画面に出ない。
- 最初から見えない形で動く（お客様の設定は要らない）。Windows でないとき・見えないデスクトップが作れないときは、ふつうに動かす。
- 確かめるために窓を見たいときだけ、環境変数 SHOENE_SHOW_OFFICE=1 でふつうに動かす。
同じファイルを住宅・非住宅のプラグインにも置く（中身は同じ。tools/test_haifu.py が同じかを見る）。
"""
import os
import subprocess
import sys
import threading
import uuid

ENV_SHOW = "SHOENE_SHOW_OFFICE"


class Result:
    def __init__(self, args, returncode, stdout, stderr):
        self.args, self.returncode, self.stdout, self.stderr = args, returncode, stdout, stderr


def _plain(args, timeout, env):
    r = subprocess.run(args, capture_output=True, timeout=timeout, env=env)
    return Result(args, r.returncode, r.stdout, r.stderr)


def _dec(b):
    for enc in ("utf-8", "cp932"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode("utf-8", "replace")


def run(args, timeout=600, env=None, **_same_as_subprocess):
    """capture_output・text・encoding・errors は subprocess.run と同じ書き方で渡してよい。
    text か encoding を渡したら文字（str）で、渡さなければ bytes で返す（subprocess.run と同じ）。"""
    as_text = bool(_same_as_subprocess.get("text") or _same_as_subprocess.get("encoding")
                   or _same_as_subprocess.get("universal_newlines"))
    if sys.platform != "win32" or os.environ.get(ENV_SHOW) == "1":
        r = _plain(args, timeout, env)
    else:
        try:
            r = _hidden(args, timeout, env)
        except _NoDesk:
            r = _plain(args, timeout, env)
    if as_text:
        r.stdout, r.stderr = _dec(r.stdout), _dec(r.stderr)
    return r


class _NoDesk(Exception):
    pass


def _hidden(args, timeout, env):
    import ctypes
    import msvcrt
    from ctypes import wintypes as W

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    u32 = ctypes.WinDLL("user32", use_last_error=True)

    class SA(ctypes.Structure):
        _fields_ = [("nLength", W.DWORD), ("lpSecurityDescriptor", W.LPVOID), ("bInheritHandle", W.BOOL)]

    class SI(ctypes.Structure):
        _fields_ = [("cb", W.DWORD), ("lpReserved", W.LPWSTR), ("lpDesktop", W.LPWSTR), ("lpTitle", W.LPWSTR),
                    ("dwX", W.DWORD), ("dwY", W.DWORD), ("dwXSize", W.DWORD), ("dwYSize", W.DWORD),
                    ("dwXCountChars", W.DWORD), ("dwYCountChars", W.DWORD), ("dwFillAttribute", W.DWORD),
                    ("dwFlags", W.DWORD), ("wShowWindow", W.WORD), ("cbReserved2", W.WORD), ("lpReserved2", W.LPVOID),
                    ("hStdInput", W.HANDLE), ("hStdOutput", W.HANDLE), ("hStdError", W.HANDLE)]

    class PI(ctypes.Structure):
        _fields_ = [("hProcess", W.HANDLE), ("hThread", W.HANDLE), ("dwProcessId", W.DWORD), ("dwThreadId", W.DWORD)]

    u32.CreateDesktopW.restype = W.HANDLE
    u32.CreateDesktopW.argtypes = [W.LPCWSTR, W.LPCWSTR, W.LPVOID, W.DWORD, W.DWORD, W.LPVOID]
    u32.CloseDesktop.argtypes = [W.HANDLE]
    k32.CreatePipe.argtypes = [ctypes.POINTER(W.HANDLE), ctypes.POINTER(W.HANDLE), ctypes.POINTER(SA), W.DWORD]
    k32.SetHandleInformation.argtypes = [W.HANDLE, W.DWORD, W.DWORD]
    k32.CreateProcessW.argtypes = [W.LPCWSTR, W.LPWSTR, W.LPVOID, W.LPVOID, W.BOOL, W.DWORD, W.LPVOID, W.LPCWSTR,
                                   ctypes.POINTER(SI), ctypes.POINTER(PI)]
    k32.WaitForSingleObject.argtypes = [W.HANDLE, W.DWORD]
    k32.WaitForSingleObject.restype = W.DWORD
    k32.GetExitCodeProcess.argtypes = [W.HANDLE, ctypes.POINTER(W.DWORD)]
    k32.TerminateProcess.argtypes = [W.HANDLE, W.UINT]
    k32.CloseHandle.argtypes = [W.HANDLE]

    name = "shoene_" + uuid.uuid4().hex[:12]
    GENERIC_ALL = 0x10000000
    desk = u32.CreateDesktopW(name, None, None, 0, GENERIC_ALL, None)
    if not desk:
        raise _NoDesk()
    try:
        sa = SA(ctypes.sizeof(SA), None, True)

        def pipe():
            r, w = W.HANDLE(), W.HANDLE()
            if not k32.CreatePipe(ctypes.byref(r), ctypes.byref(w), ctypes.byref(sa), 0):
                raise _NoDesk()
            k32.SetHandleInformation(r, 1, 0)       # 読む側は子に渡さない
            return r, w
        out_r, out_w = pipe()
        err_r, err_w = pipe()
        nul = open(os.devnull, "rb")
        h_in = W.HANDLE(msvcrt.get_osfhandle(nul.fileno()))
        k32.SetHandleInformation(h_in, 1, 1)

        si = SI()
        si.cb = ctypes.sizeof(SI)
        si.lpDesktop = name
        si.dwFlags = 0x00000100 | 0x00000001        # STARTF_USESTDHANDLES | STARTF_USESHOWWINDOW
        si.wShowWindow = 0                          # SW_HIDE
        si.hStdInput, si.hStdOutput, si.hStdError = h_in, out_w, err_w
        pi = PI()
        block = None
        if env is not None:
            block = ctypes.create_unicode_buffer("".join("%s=%s\0" % kv for kv in env.items()) + "\0")
        CREATE_UNICODE_ENVIRONMENT, CREATE_NO_WINDOW = 0x00000400, 0x08000000
        cmd = ctypes.create_unicode_buffer(subprocess.list2cmdline(args))
        ok = k32.CreateProcessW(None, cmd, None, None, True, CREATE_UNICODE_ENVIRONMENT | CREATE_NO_WINDOW,
                                ctypes.cast(block, W.LPVOID) if block is not None else None, None,
                                ctypes.byref(si), ctypes.byref(pi))
        k32.CloseHandle(out_w)
        k32.CloseHandle(err_w)
        nul.close()
        if not ok:
            k32.CloseHandle(out_r)
            k32.CloseHandle(err_r)
            raise _NoDesk()
        bufs = {}

        def reader(h, key):
            fd = msvcrt.open_osfhandle(h.value, os.O_RDONLY)
            with os.fdopen(fd, "rb") as f:
                bufs[key] = f.read()
        th = [threading.Thread(target=reader, args=(out_r, "o"), daemon=True),
              threading.Thread(target=reader, args=(err_r, "e"), daemon=True)]
        for t in th:
            t.start()
        wait_ms = 0xFFFFFFFF if timeout is None else int(timeout * 1000)
        timed_out = k32.WaitForSingleObject(pi.hProcess, wait_ms) == 0x00000102
        if timed_out:
            k32.TerminateProcess(pi.hProcess, 1)
            k32.WaitForSingleObject(pi.hProcess, 5000)
        code = W.DWORD()
        k32.GetExitCodeProcess(pi.hProcess, ctypes.byref(code))
        k32.CloseHandle(pi.hThread)
        k32.CloseHandle(pi.hProcess)
        for t in th:
            t.join(10)
        if timed_out:
            raise subprocess.TimeoutExpired(args, timeout, bufs.get("o", b""), bufs.get("e", b""))
        return Result(args, code.value, bufs.get("o", b""), bufs.get("e", b""))
    finally:
        u32.CloseDesktop(desk)


if __name__ == "__main__":
    # 試し：python hidden_desk.py powershell -NoProfile -Command "Write-Output ok"
    r = run(sys.argv[1:], text=True)
    sys.stdout.write(r.stdout)
    sys.stderr.write(r.stderr)
    sys.exit(r.returncode)
