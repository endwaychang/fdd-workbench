"""Hard per-process memory ceiling for disposable parsing / OCR workers."""

import os

_job = None


def available_memory_mb():
    if os.name != "nt":
        return None
    import ctypes as c

    class Status(c.Structure):
        _fields_ = [("length", c.c_ulong), ("load", c.c_ulong)] + [
            (n, c.c_ulonglong)
            for n in [
                "total",
                "available",
                "page_total",
                "page_available",
                "virtual_total",
                "virtual_available",
                "extended",
            ]
        ]

    status = Status()
    status.length = c.sizeof(status)
    return (
        status.available // 1024**2
        if c.windll.kernel32.GlobalMemoryStatusEx(c.byref(status))
        else None
    )


def memory_limit(megabytes=1536):
    global _job
    if os.name != "nt":
        try:
            import resource

            resource.setrlimit(
                resource.RLIMIT_AS, (megabytes * 1024**2, megabytes * 1024**2)
            )
            return True
        except (ImportError, ValueError, OSError):
            return False
    import ctypes as c
    from ctypes import wintypes as w

    class Basic(c.Structure):
        _fields_ = [
            ("process_time", c.c_int64),
            ("job_time", c.c_int64),
            ("flags", w.DWORD),
            ("min_ws", c.c_size_t),
            ("max_ws", c.c_size_t),
            ("active", w.DWORD),
            ("affinity", c.c_size_t),
            ("priority", w.DWORD),
            ("scheduling", w.DWORD),
        ]

    class IO(c.Structure):
        _fields_ = [
            (n, c.c_uint64)
            for n in [
                "readops",
                "writeops",
                "otherops",
                "readbytes",
                "writebytes",
                "otherbytes",
            ]
        ]

    class Extended(c.Structure):
        _fields_ = [
            ("basic", Basic),
            ("io", IO),
            ("process_memory", c.c_size_t),
            ("job_memory", c.c_size_t),
            ("peak_process", c.c_size_t),
            ("peak_job", c.c_size_t),
        ]

    kernel = c.WinDLL("kernel32", use_last_error=True)
    kernel.CreateJobObjectW.argtypes = [c.c_void_p, w.LPCWSTR]
    kernel.CreateJobObjectW.restype = w.HANDLE
    kernel.SetInformationJobObject.argtypes = [w.HANDLE, c.c_int, c.c_void_p, w.DWORD]
    kernel.SetInformationJobObject.restype = w.BOOL
    kernel.AssignProcessToJobObject.argtypes = [w.HANDLE, w.HANDLE]
    kernel.AssignProcessToJobObject.restype = w.BOOL
    kernel.GetCurrentProcess.restype = w.HANDLE
    job = kernel.CreateJobObjectW(None, None)
    info = Extended()
    info.basic.flags = 0x100
    info.process_memory = megabytes * 1024**2
    if (
        not job
        or not kernel.SetInformationJobObject(job, 9, c.byref(info), c.sizeof(info))
        or not kernel.AssignProcessToJobObject(job, kernel.GetCurrentProcess())
    ):
        return False
    _job = job
    return True
