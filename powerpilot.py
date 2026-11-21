#!/usr/bin/env python3
"""PowerPilot - power & performance control for the Acer Predator Helios Neo 16S (PHN16S-71).

What it controls (all without third-party kernel drivers):
  * Acer operating mode (Quiet / Eco / Balanced / Performance / Turbo) via the AcerGamingFunction
    WMI interface. This is what sets the real CPU PL1/PL2 and the GPU power limit (TGP).
  * Fans: Auto / Max / Custom CPU+GPU % via the same WMI interface.
  * CPU: Windows power mode, turbo-boost mode, max/min processor state (P-cores and E-cores separately),
    energy-performance preference (EPP) and per-core-type frequency caps (power plan settings).
  * GPU: core-clock cap and clock offsets via NVIDIA's NVML (same library nvidia-smi uses).
  * Live monitor: CPU/GPU temps, fan RPM, CPU package watts (Windows Energy Meter / RAPL), GPU watts and limit.

Needs admin (WMI + NVML clock control). Run:  pythonw powerpilot.py
CLI:  --apply "Profile"   --restore   --selftest   --startup (used by the logon task)
"""
from __future__ import annotations

import copy
import ctypes
import ctypes.wintypes as wt
import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import traceback
import uuid
import winreg

APP = "PowerPilot"
APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
BACKUP_PATH = os.path.join(APP_DIR, "backup.json")
LOG_PATH = os.path.join(APP_DIR, "powerpilot.log")
TASK_NAME = "PowerPilot startup"
NO_WINDOW = 0x08000000


def log(msg: str) -> None:
    line = time.strftime("%Y-%m-%d %H:%M:%S ") + msg
    try:
        if os.path.exists(LOG_PATH) and os.path.getsize(LOG_PATH) > 1_000_000:
            os.replace(LOG_PATH, LOG_PATH + ".old")
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def run_hidden(cmd, timeout=30):
    return subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, creationflags=NO_WINDOW)


def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def pythonw_path() -> str:
    d = os.path.dirname(sys.executable)
    cand = os.path.join(d, "pythonw.exe")
    if os.path.exists(cand):
        return cand
    return shutil.which("pythonw") or sys.executable


def relaunch_as_admin(args) -> bool:
    exe = pythonw_path() if "--selftest" not in args else sys.executable
    params = subprocess.list2cmdline([os.path.abspath(__file__)] + list(args))
    r = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, APP_DIR, 1)
    return r > 32


# --------------------------------------------------------------------------------------------------
# Acer WMI (root\WMI AcerGamingFunction)
# --------------------------------------------------------------------------------------------------
ACER_MODES = [  # (code, name, description) in UI order
    (0, "Quiet", "Lowest power limits, quietest fans"),
    (6, "Eco", "Battery-first, lowest power"),
    (1, "Balanced", "Everyday use (~70 W GPU)"),
    (4, "Performance", "Higher CPU + GPU power"),
    (5, "Turbo", "Max CPU + GPU power (~105 W GPU), loud"),
]
MODE_NAMES = {m[0]: m[1] for m in ACER_MODES}
MISC_SUPPORTED, MISC_PROFILE = 0x0A, 0x0B
FAN_SELECT = 0x1 | 0x8  # CPU fan bit | GPU fan bit
FAN_MODE = {"auto": 1, "max": 2, "custom": 3}
FAN_MODE_NAME = {v: k for k, v in FAN_MODE.items()}
FAN_IDS = {"cpu": 0x1, "gpu": 0x4}
SENSORS = {"cpu_temp": 0x01, "cpu_fan": 0x02, "sys_temp": 0x03, "gpu_fan": 0x06, "gpu_temp": 0x0A}


class AcerWMI:
    """Each call is an ACPI method (5-40 ms). Keep call rates low - long ACPI calls can glitch audio."""

    def __init__(self):
        import pythoncom  # noqa: F401  (COM must be initialised by the calling thread)
        import win32com.client
        loc = win32com.client.Dispatch("WbemScripting.SWbemLocator")
        self.svc = loc.ConnectServer(".", r"root\WMI")
        self.path = None
        for inst in self.svc.ExecQuery("SELECT * FROM AcerGamingFunction"):
            self.path = inst.Path_.RelPath
            break
        if not self.path:
            raise RuntimeError("AcerGamingFunction WMI not available (run as administrator)")
        self.cls = self.svc.Get("AcerGamingFunction")
        self.lock = threading.Lock()
        self.supported = self.supported_modes()

    def call(self, method: str, value: int) -> int:
        with self.lock:
            inp = self.cls.Methods_(method).InParameters.SpawnInstance_()
            prop = inp.Properties_.Item("gmInput")
            prop.Value = str(int(value)) if prop.CIMType == 21 else int(value)  # uint64 travels as string
            out = self.svc.ExecMethod(self.path, method, inp)
            return int(out.Properties_.Item("gmOutput").Value)

    def supported_modes(self):
        out = self.call("GetGamingMiscSetting", MISC_SUPPORTED)
        mask = (out >> 8) & 0xFF
        return [b for b in range(8) if mask >> b & 1] if out & 0xFF == 0 else [m[0] for m in ACER_MODES]

    def get_mode(self):
        out = self.call("GetGamingMiscSetting", MISC_PROFILE)
        return (out >> 8) & 0xFF if out & 0xFF == 0 else None

    def set_mode(self, mode: int) -> bool:
        return self.call("SetGamingMiscSetting", (mode << 8) | MISC_PROFILE) & 0xFF == 0

    def get_fans(self) -> dict:
        out = self.call("GetGamingFanBehavior", FAN_SELECT)
        v = out >> 8
        res = {"cpu_mode": FAN_MODE_NAME.get(v & 3, "auto"), "gpu_mode": FAN_MODE_NAME.get((v >> 6) & 3, "auto")}
        for k, fid in FAN_IDS.items():
            o = self.call("GetGamingFanSpeed", fid)
            res[k] = (o >> 8) & 0xFF if o & 0xFF == 0 else 0
        res["mode"] = res["cpu_mode"]
        return res

    def set_fans(self, mode: str, cpu: int = 60, gpu: int = 60) -> bool:
        m = FAN_MODE[mode]
        ok = self.call("SetGamingFanBehavior", FAN_SELECT | (m << 16) | (m << 22)) & 0xFF == 0
        if mode == "custom":
            for k, pct in (("cpu", cpu), ("gpu", gpu)):
                pct = max(0, min(100, int(pct)))
                ok &= self.call("SetGamingFanSpeed", FAN_IDS[k] | (pct << 8)) & 0xFF == 0
        return ok

    def sensor(self, sid: int):
        out = self.call("GetGamingSysInfo", 0x01 | (sid << 8))
        return (out >> 8) & 0xFFFF if out & 0xFF == 0 else None


# --------------------------------------------------------------------------------------------------
# NVIDIA NVML (ctypes)
# --------------------------------------------------------------------------------------------------
class NVMLError(RuntimeError):
    pass


THROTTLE_BITS = [
    (0x4, "power limit"), (0x40, "thermal (HW)"), (0x20, "thermal"), (0x8, "HW slowdown"),
    (0x80, "power brake"), (0x2, "clock cap"), (0x10, "sync boost"), (0x1, "idle"),
]


class NVML:
    def __init__(self):
        lib = None
        for p in (os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "nvml.dll"),
                  r"C:\Program Files\NVIDIA Corporation\NVSMI\nvml.dll"):
            if os.path.exists(p):
                lib = ctypes.CDLL(p)
                break
        if lib is None:
            raise NVMLError("nvml.dll not found")
        self.lib = lib
        lib.nvmlErrorString.restype = ctypes.c_char_p
        self._ok(lib.nvmlInit_v2(), "init")
        self.h = ctypes.c_void_p()
        self._ok(lib.nvmlDeviceGetHandleByIndex_v2(0, ctypes.byref(self.h)), "handle")
        buf = ctypes.create_string_buffer(96)
        lib.nvmlDeviceGetName(self.h, buf, 96)
        self.name = buf.value.decode(errors="replace")
        self.max_core = self.uint("nvmlDeviceGetMaxClockInfo", 0) or 3000
        self.max_mem = self.uint("nvmlDeviceGetMaxClockInfo", 2) or 0
        self.min_core = self._min_core() or 210
        # Newer drivers: nvmlDeviceGet/SetClockOffsets (per P-state). Older: Gpc/MemClkVfOffset.
        self.new_api = self._fn("nvmlDeviceGetClockOffsets") is not None and self._offsets_new(0) is not None
        if self.new_api:
            _, lo, hi = self._offsets_new(0)
            self.core_off_range = (lo, hi)
            m = self._offsets_new(2)
            self.mem_off_range = (m[1], m[2]) if m else None
        else:
            self.core_off_range = self._range("nvmlDeviceGetGpcClkMinMaxVfOffset")
            self.mem_off_range = self._range("nvmlDeviceGetMemClkMinMaxVfOffset")

    class _ClockOffset(ctypes.Structure):
        _fields_ = [("version", ctypes.c_uint), ("type", ctypes.c_int), ("pstate", ctypes.c_int),
                    ("offset", ctypes.c_int), ("min", ctypes.c_int), ("max", ctypes.c_int)]

    def _co(self, clock_type, offset=0):
        c = self._ClockOffset()
        c.version = ctypes.sizeof(self._ClockOffset) | (1 << 24)
        c.type, c.pstate, c.offset = clock_type, 0, offset  # P0 = full-performance state
        return c

    def _offsets_new(self, clock_type):
        c = self._co(clock_type)
        if self.lib.nvmlDeviceGetClockOffsets(self.h, ctypes.byref(c)) != 0 or c.min == c.max:
            return None
        return c.offset, c.min, c.max

    def _ok(self, r, what):
        if r != 0:
            raise NVMLError(f"NVML {what}: {self.lib.nvmlErrorString(r).decode()} ({r})")

    def _fn(self, name):
        return getattr(self.lib, name, None)

    def uint(self, fn, *args):
        f = self._fn(fn)
        if f is None:
            return None
        v = ctypes.c_uint()
        return v.value if f(self.h, *args, ctypes.byref(v)) == 0 else None

    def _range(self, fn):
        f = self._fn(fn)
        if f is None:
            return None
        lo, hi = ctypes.c_int(), ctypes.c_int()
        if f(self.h, ctypes.byref(lo), ctypes.byref(hi)) != 0 or lo.value == hi.value:
            return None
        return lo.value, hi.value

    def _min_core(self):
        try:
            n = ctypes.c_uint(32)
            mem = (ctypes.c_uint * 32)()
            if self.lib.nvmlDeviceGetSupportedMemoryClocks(self.h, ctypes.byref(n), mem) != 0 or n.value == 0:
                return None
            n2 = ctypes.c_uint(512)
            arr = (ctypes.c_uint * 512)()
            if self.lib.nvmlDeviceGetSupportedGraphicsClocks(self.h, ctypes.c_uint(mem[0]), ctypes.byref(n2), arr) != 0:
                return None
            vals = [arr[i] for i in range(n2.value) if arr[i] > 0]
            return min(vals) if vals else None
        except Exception:
            return None

    def telemetry(self) -> dict:
        t = {}
        p = self.uint("nvmlDeviceGetPowerUsage")
        t["gpu_w"] = p / 1000 if p is not None else None
        lim = self.uint("nvmlDeviceGetEnforcedPowerLimit")
        t["gpu_limit_w"] = lim / 1000 if lim is not None else None
        t["gpu_temp"] = self.uint("nvmlDeviceGetTemperature", 0)
        t["gpu_core"] = self.uint("nvmlDeviceGetClockInfo", 0)
        t["gpu_memclk"] = self.uint("nvmlDeviceGetClockInfo", 2)

        class Util(ctypes.Structure):
            _fields_ = [("gpu", ctypes.c_uint), ("memory", ctypes.c_uint)]
        u = Util()
        t["gpu_util"] = u.gpu if self.lib.nvmlDeviceGetUtilizationRates(self.h, ctypes.byref(u)) == 0 else None
        reasons = ctypes.c_ulonglong()
        f = self._fn("nvmlDeviceGetCurrentClocksEventReasons") or self._fn("nvmlDeviceGetCurrentClocksThrottleReasons")
        names = []
        if f is not None and f(self.h, ctypes.byref(reasons)) == 0:
            names = [n for bit, n in THROTTLE_BITS if reasons.value & bit]
        t["gpu_limiter"] = ", ".join(names[:2]) if names else "none"
        return t

    def set_core_max(self, mhz: int):
        if mhz and mhz > 0:
            self._ok(self.lib.nvmlDeviceSetGpuLockedClocks(self.h, ctypes.c_uint(self.min_core), ctypes.c_uint(int(mhz))),
                     "lock clocks")
        else:
            self._ok(self.lib.nvmlDeviceResetGpuLockedClocks(self.h), "reset clocks")

    def get_offset(self, kind):
        if self.new_api:
            r = self._offsets_new(0 if kind == "core" else 2)
            return r[0] if r else None
        f = self._fn("nvmlDeviceGetGpcClkVfOffset" if kind == "core" else "nvmlDeviceGetMemClkVfOffset")
        v = ctypes.c_int()
        return v.value if f is not None and f(self.h, ctypes.byref(v)) == 0 else None

    def set_offset(self, kind, mhz: int):
        rng = self.core_off_range if kind == "core" else self.mem_off_range
        if rng is None:
            return
        mhz = max(rng[0], min(rng[1], int(mhz)))
        if self.new_api:
            c = self._co(0 if kind == "core" else 2, mhz)
            self._ok(self.lib.nvmlDeviceSetClockOffsets(self.h, ctypes.byref(c)), f"{kind} offset")
            return
        f = self._fn("nvmlDeviceSetGpcClkVfOffset" if kind == "core" else "nvmlDeviceSetMemClkVfOffset")
        self._ok(f(self.h, ctypes.c_int(mhz)), f"{kind} offset")


# --------------------------------------------------------------------------------------------------
# Windows performance counters (PDH)
# --------------------------------------------------------------------------------------------------
class PDH_FMT_COUNTERVALUE(ctypes.Structure):
    _fields_ = [("CStatus", wt.DWORD), ("doubleValue", ctypes.c_double)]


class Pdh:
    PATHS = {
        "cpu_load": r"\Processor Information(_Total)\% Processor Utility",
        "cpu_perf": r"\Processor Information(_Total)\% Processor Performance",
        "cpu_w": r"\Energy Meter(RAPL_Package0_PKG)\Power",
    }

    def __init__(self):
        p = ctypes.WinDLL("pdh")
        p.PdhOpenQueryW.argtypes = [ctypes.c_wchar_p, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)]
        p.PdhOpenQueryW.restype = wt.DWORD
        p.PdhAddEnglishCounterW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_void_p,
                                            ctypes.POINTER(ctypes.c_void_p)]
        p.PdhAddEnglishCounterW.restype = wt.DWORD
        p.PdhCollectQueryData.argtypes = [ctypes.c_void_p]
        p.PdhCollectQueryData.restype = wt.DWORD
        p.PdhGetFormattedCounterValue.argtypes = [ctypes.c_void_p, wt.DWORD, ctypes.POINTER(wt.DWORD),
                                                  ctypes.POINTER(PDH_FMT_COUNTERVALUE)]
        p.PdhGetFormattedCounterValue.restype = wt.DWORD
        self.p = p
        self.q = ctypes.c_void_p()
        if p.PdhOpenQueryW(None, None, ctypes.byref(self.q)) != 0:
            raise RuntimeError("PdhOpenQuery failed")
        self.c = {}
        for k, path in self.PATHS.items():
            h = ctypes.c_void_p()
            if p.PdhAddEnglishCounterW(self.q, path, None, ctypes.byref(h)) == 0:
                self.c[k] = h
        p.PdhCollectQueryData(self.q)

    def read(self) -> dict:
        self.p.PdhCollectQueryData(self.q)
        out = {}
        for k, h in self.c.items():
            v = PDH_FMT_COUNTERVALUE()
            r = self.p.PdhGetFormattedCounterValue(h, 0x200 | 0x8000, None, ctypes.byref(v))  # DOUBLE | NOCAP100
            out[k] = v.doubleValue if r == 0 and v.CStatus in (0, 1) else None
        return out


# --------------------------------------------------------------------------------------------------
# Power plan settings (powrprof)
# --------------------------------------------------------------------------------------------------
class GUID(ctypes.Structure):
    _fields_ = [("Data1", ctypes.c_ulong), ("Data2", ctypes.c_ushort), ("Data3", ctypes.c_ushort),
                ("Data4", ctypes.c_ubyte * 8)]

    @classmethod
    def of(cls, s: str) -> "GUID":
        g = cls()
        ctypes.memmove(ctypes.byref(g), uuid.UUID(s).bytes_le, 16)
        return g

    def __str__(self):
        return str(uuid.UUID(bytes_le=bytes(self)))


SUB_PROCESSOR = "54533251-82be-4824-96c1-47b60b740d00"
CPU_MAP = {  # profile key -> power settings written (first one is read back for the UI)
    "boost": ["be337238-0d82-4146-a960-4f3749d470c7"],
    "max_p": ["bc5038f7-23e0-4960-96da-33abaf5935ec"],
    "max_e": ["bc5038f7-23e0-4960-96da-33abaf5935ed"],
    "min": ["893dee8e-2bef-41e0-89c6-b55d0929964c", "893dee8e-2bef-41e0-89c6-b55d0929964d"],
    "epp": ["36687f9e-e3a5-4dbf-b1dc-15eb381c6863", "36687f9e-e3a5-4dbf-b1dc-15eb381c6864",
            "36687f9e-e3a5-4dbf-b1dc-15eb381c6865"],
    "freq_p": ["75b0ae3f-bce0-45a7-8c89-c9611c25e100"],
    "freq_e": ["75b0ae3f-bce0-45a7-8c89-c9611c25e101"],
    "park": ["0cc5b647-c1df-4637-891a-dec35c318583", "0cc5b647-c1df-4637-891a-dec35c318584"],
}
BOOST_MODES = ["Disabled", "Enabled", "Aggressive", "Efficient Enabled", "Efficient Aggressive",
               "Aggressive At Guaranteed", "Efficient Aggressive At Guaranteed"]
OVERLAYS = {
    "efficiency": "961cc777-2547-4f9d-8174-7d86181b8a7a",
    "balanced": "00000000-0000-0000-0000-000000000000",
    "performance": "ded574b5-45a0-4f42-8737-46345c09c238",
}
OVERLAY_NAMES = {"efficiency": "Best power efficiency", "balanced": "Balanced", "performance": "Best performance"}
ULTIMATE_PLAN = "e9a42b02-d5df-448d-aa00-03f14749eb61"


class SYSTEM_POWER_STATUS(ctypes.Structure):
    _fields_ = [("ACLineStatus", ctypes.c_ubyte), ("BatteryFlag", ctypes.c_ubyte),
                ("BatteryLifePercent", ctypes.c_ubyte), ("SystemStatusFlag", ctypes.c_ubyte),
                ("BatteryLifeTime", wt.DWORD), ("BatteryFullLifeTime", wt.DWORD)]


def power_status():
    s = SYSTEM_POWER_STATUS()
    ctypes.windll.kernel32.GetSystemPowerStatus(ctypes.byref(s))
    return s.ACLineStatus != 0, (s.BatteryLifePercent if s.BatteryLifePercent <= 100 else None)


class PowerCfg:
    def __init__(self):
        self.pp = ctypes.WinDLL("powrprof")
        self.sub = GUID.of(SUB_PROCESSOR)
        self.has_overlay = hasattr(self.pp, "PowerSetActiveOverlayScheme")
        if self.has_overlay:
            self.pp.PowerSetActiveOverlayScheme.argtypes = [GUID]

    def active_scheme(self) -> GUID:
        p = ctypes.POINTER(GUID)()
        self.pp.PowerGetActiveScheme(None, ctypes.byref(p))
        g = GUID()
        ctypes.memmove(ctypes.byref(g), p, 16)
        ctypes.windll.kernel32.LocalFree(p)
        return g

    def read(self, setting: str, ac: bool, scheme: GUID | None = None):
        scheme = scheme or self.active_scheme()
        v = wt.DWORD()
        fn = self.pp.PowerReadACValueIndex if ac else self.pp.PowerReadDCValueIndex
        r = fn(None, ctypes.byref(scheme), ctypes.byref(self.sub), ctypes.byref(GUID.of(setting)), ctypes.byref(v))
        return v.value if r == 0 else None

    def write(self, setting: str, value: int, ac: bool, scheme: GUID | None = None) -> bool:
        scheme = scheme or self.active_scheme()
        fn = self.pp.PowerWriteACValueIndex if ac else self.pp.PowerWriteDCValueIndex
        return fn(None, ctypes.byref(scheme), ctypes.byref(self.sub), ctypes.byref(GUID.of(setting)),
                  wt.DWORD(int(value))) == 0

    def commit(self):
        s = self.active_scheme()
        self.pp.PowerSetActiveScheme(None, ctypes.byref(s))

    def get_overlay(self):
        if not hasattr(self.pp, "PowerGetEffectiveOverlayScheme"):
            return None
        g = GUID()
        if self.pp.PowerGetEffectiveOverlayScheme(ctypes.byref(g)) != 0:
            return None
        s = str(g)
        return next((k for k, v in OVERLAYS.items() if v == s), s)

    def set_overlay(self, key: str) -> bool:
        if not self.has_overlay or key not in OVERLAYS:
            return False
        return self.pp.PowerSetActiveOverlayScheme(GUID.of(OVERLAYS[key])) == 0

    def read_cpu(self, ac: bool) -> dict:
        s = self.active_scheme()
        return {k: self.read(g[0], ac, s) for k, g in CPU_MAP.items()}

    def write_cpu(self, cpu: dict) -> list:
        s = self.active_scheme()
        failed = []
        vals = dict(cpu)
        if vals.get("min") is not None and vals.get("max_p") is not None:
            vals["min"] = min(vals["min"], vals["max_p"])
        for key, guids in CPU_MAP.items():
            v = vals.get(key)
            if v is None:
                continue
            for i, g in enumerate(guids):
                for ac in (True, False):
                    if not self.write(g, v, ac, s) and i == 0:
                        failed.append(key)
        self.commit()
        return sorted(set(failed))

    @staticmethod
    def plans():
        out = run_hidden(["powercfg", "/list"]).stdout
        plans, seen = [], set()
        for line in out.splitlines():
            if "GUID:" not in line:
                continue
            rest = line.split("GUID:", 1)[1].strip()
            g = rest.split()[0]
            name = rest[rest.find("(") + 1: rest.rfind(")")] if "(" in rest else g
            if g in seen:
                continue
            seen.add(g)
            plans.append({"guid": g, "name": name, "active": rest.endswith("*")})
        return plans


# --------------------------------------------------------------------------------------------------
# Profiles
# --------------------------------------------------------------------------------------------------
def P(name, desc, mode, fan, win, boost, epp, gpu_max, core_off=0, mem_off=0, fan_cpu=60, fan_gpu=60,
      max_p=100, max_e=100, mn=5, freq_p=0, freq_e=0, park=None):
    return {"name": name, "builtin": True, "desc": desc, "acer_mode": mode,
            "fan": {"mode": fan, "cpu": fan_cpu, "gpu": fan_gpu},
            "cpu": {"win_mode": win, "boost": boost, "max_p": max_p, "max_e": max_e, "min": mn, "epp": epp,
                    "freq_p": freq_p, "freq_e": freq_e, "park": park},
            "gpu": {"core_max": gpu_max, "core_offset": core_off, "mem_offset": mem_off}}


# Notes on the GPU numbers: Acer's own Turbo mode already runs the GPU with a +100 MHz core offset, so +100 is a
# vendor-validated value. "Offset + clock cap" is how NVIDIA laptop GPUs are undervolted: the capped clock is
# reached at a lower voltage -> fewer watts and less heat for the same (or higher sustained) clocks.
BUILTIN_PROFILES = [
    P("Extreme OC", "Full potential for CPU and GPU together: Turbo limits, fans at max, every core unparked and "
      "held at full speed (min 100%, EPP 0, aggressive turbo, no MHz caps), GPU overclocked +175 core / +1000 "
      "memory with no clock cap. Both chips run as hot as the cooling allows (CPU ~104 °C under full load). "
      "If a game crashes or shows artefacts, use 'Turbo'. Plug in.",
      5, "max", "performance", 2, 0, 0, core_off=175, mem_off=1000, park=100, mn=100),
    P("Ultra CPU", "CPU-only work (rendering, compiling, encoding on CPU, simulations): Turbo limits, fans at max, "
      "all 20 cores unparked and held at full speed (min 100%, EPP 0, aggressive turbo, no caps). The GPU is "
      "parked at 600 MHz with no overclock so its heat doesn't share the cooling - don't use for games. Plug in.",
      5, "max", "performance", 2, 0, 600, park=100, mn=100),
    P("Extreme GPU", "GPU-heavy games: Turbo + max fans + GPU +175/+1000 MHz, with the CPU capped at 4.2 GHz (P) / "
      "3.4 GHz (E) to limit CPU heat. Benchmark: GPU alone ~20.6 TFLOPS, same as Extreme OC. Plug in.",
      5, "max", "performance", 4, 30, 0, core_off=175, mem_off=1000, park=100, freq_p=4200, freq_e=3400),
    P("Turbo", "PredatorSense Turbo, tuned: maximum CPU/GPU power limits, aggressive turbo, EPP 0, "
      "+100 MHz GPU core (Acer's own value) and +500 MHz memory. Fans on auto.",
      5, "auto", "performance", 2, 0, 0, core_off=100, mem_off=500, park=100),
    P("Performance Efficient", "Best performance per watt when plugged in: Performance limits, efficient "
      "aggressive turbo, GPU undervolt (2400 MHz cap + 100 MHz offset) - ~95% of Turbo FPS, cooler and quieter.",
      4, "auto", "performance", 4, 25, 2400, core_off=100, mem_off=500),
    P("Cool Gaming", "Performance mode + 75% fans + GPU undervolt at 2250 MHz: lower temps, steady clocks.",
      4, "custom", "performance", 4, 30, 2250, core_off=100, fan_cpu=75, fan_gpu=75),
    P("Normal", "Acer Balanced with normal Windows boosting and a stock GPU. Everyday default when plugged in.",
      1, "auto", "balanced", 1, 33, 0, park=None),
    P("Silent", "Quiet mode, efficient boosting, GPU undervolt at 1500 MHz - study, browsing, video calls.",
      0, "auto", "efficiency", 3, 60, 1500, core_off=100),
    P("Battery Efficient", "Unplugged but still snappy: Balanced limits, efficient turbo, P-cores capped at "
      "3.8 GHz, GPU undervolt at 1200 MHz. Good for work and light games on battery.",
      1, "auto", "efficiency", 3, 60, 1200, core_off=100, freq_p=3800, freq_e=3000),
    P("Battery Max Life", "Longest battery: Eco mode, CPU turbo off, EPP 90, GPU capped at 600 MHz.",
      6, "auto", "efficiency", 0, 90, 600),
]

DEFAULT_CONFIG = {"profiles": [], "ac_profile": "Turbo", "dc_profile": "Battery Efficient", "enforce": False, "startup": False,
                  "poll_seconds": 2, "acer_sensors": True, "last_profile": ""}


def load_config() -> dict:
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg.update(json.load(f))
    except (OSError, ValueError):
        pass
    return cfg


def save_config(cfg: dict) -> None:
    tmp = CONFIG_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)
    os.replace(tmp, CONFIG_PATH)


def all_profiles(cfg) -> list:
    return BUILTIN_PROFILES + [p for p in cfg.get("profiles", []) if isinstance(p, dict) and p.get("name")]


def find_profile(cfg, name):
    return next((p for p in all_profiles(cfg) if p["name"].lower() == (name or "").lower()), None)


def describe_profile(p: dict) -> str:
    lines = []
    if p.get("acer_mode") is not None:
        lines.append(f"Acer mode:        {MODE_NAMES.get(p['acer_mode'], p['acer_mode'])}")
    f = p.get("fan")
    if f:
        extra = f" (CPU {f.get('cpu')}%, GPU {f.get('gpu')}%)" if f.get("mode") == "custom" else ""
        lines.append(f"Fans:             {f.get('mode', 'auto').title()}{extra}")
    c = p.get("cpu") or {}
    if c:
        if c.get("win_mode"):
            lines.append(f"Windows mode:     {OVERLAY_NAMES.get(c['win_mode'], c['win_mode'])}")
        if c.get("boost") is not None:
            lines.append(f"CPU turbo boost:  {BOOST_MODES[c['boost']] if c['boost'] < len(BOOST_MODES) else c['boost']}")
        lines.append(f"CPU max state:    P-cores {c.get('max_p')}%, E-cores {c.get('max_e')}%   (min {c.get('min')}%)")
        lines.append(f"CPU EPP:          {c.get('epp')}   (0 = max performance, 100 = max saving)")
        fp, fe = c.get("freq_p") or 0, c.get("freq_e") or 0
        lines.append("CPU clock cap:    " + ("none" if not fp and not fe else
                                             f"P {fp or '-'} MHz, E {fe or '-'} MHz"))
        if c.get("park") is not None:
            lines.append(f"Core parking:     min {c['park']}% cores awake" + ("  (parking off)" if c["park"] >= 100 else ""))
    g = p.get("gpu") or {}
    if g:
        lines.append(f"GPU core clock:   {'no cap' if not g.get('core_max') else str(g['core_max']) + ' MHz max'}")
        if g.get("core_offset") or g.get("mem_offset"):
            lines.append(f"GPU offsets:      core {g.get('core_offset', 0):+d} MHz, mem {g.get('mem_offset', 0):+d} MHz")
    return "\n".join(lines)


# --------------------------------------------------------------------------------------------------
# Hardware facade (used only from the worker thread)
# --------------------------------------------------------------------------------------------------
class Hardware:
    def __init__(self):
        self.acer = self.nvml = self.pdh = None
        self.power = PowerCfg()
        self.errors = {}
        self.base_mhz = 2400

    def open(self):
        try:
            import pythoncom
            pythoncom.CoInitialize()
            self.acer = AcerWMI()
        except Exception as e:
            self.errors["acer"] = str(e)
        try:
            self.nvml = NVML()
        except Exception as e:
            self.errors["nvml"] = str(e)
        try:
            self.pdh = Pdh()
        except Exception as e:
            self.errors["pdh"] = str(e)
        try:
            k = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\CentralProcessor\0")
            self.base_mhz = winreg.QueryValueEx(k, "~MHz")[0] or 2400
            self.cpu_name = winreg.QueryValueEx(k, "ProcessorNameString")[0].strip()
        except OSError:
            self.cpu_name = "CPU"
        self.backup_if_needed()

    def describe(self) -> dict:
        n = self.nvml
        return {
            "admin": is_admin(), "errors": self.errors, "cpu_name": self.cpu_name,
            "acer": self.acer is not None, "modes": self.acer.supported if self.acer else [],
            "nvml": n is not None, "gpu_name": n.name if n else "GPU",
            "gpu_max_core": n.max_core if n else 3000, "gpu_min_core": n.min_core if n else 210,
            "core_off_range": n.core_off_range if n else None, "mem_off_range": n.mem_off_range if n else None,
            "overlay_ok": self.power.has_overlay,
        }

    def state(self) -> dict:
        ac, batt = power_status()
        st = {"ac": ac, "battery": batt, "cpu": self.power.read_cpu(ac), "overlay": self.power.get_overlay(),
              "plans": PowerCfg.plans()}
        if self.acer:
            try:
                st["acer_mode"] = self.acer.get_mode()
                st["fans"] = self.acer.get_fans()
            except Exception as e:
                st["acer_error"] = str(e)
        if self.nvml:
            st["core_offset"] = self.nvml.get_offset("core")
            st["mem_offset"] = self.nvml.get_offset("mem")
        return st

    def telemetry(self, acer_sensors: bool, read_mode: bool) -> dict:
        t = {}
        ac, batt = power_status()
        t["ac"], t["battery"] = ac, batt
        if self.pdh:
            r = self.pdh.read()
            t["cpu_load"] = min(100.0, r["cpu_load"]) if r.get("cpu_load") is not None else None
            t["cpu_mhz"] = self.base_mhz * r["cpu_perf"] / 100 if r.get("cpu_perf") is not None else None
            t["cpu_w"] = r["cpu_w"] / 1000 if r.get("cpu_w") is not None else None
        if self.nvml:
            try:
                t.update(self.nvml.telemetry())
            except Exception as e:
                t["gpu_error"] = str(e)
        if self.acer and acer_sensors:
            for k in ("cpu_temp", "cpu_fan", "gpu_fan"):
                try:
                    t[k] = self.acer.sensor(SENSORS[k])
                except Exception:
                    t[k] = None
        if self.acer and read_mode:
            try:
                t["acer_mode"] = self.acer.get_mode()
            except Exception:
                pass
        return t

    # ---- apply ----------------------------------------------------------------------------------
    def cpu_mismatch(self, cpu: dict) -> list:
        """Keys whose plan value differs from what the profile asked for (Acer software rewrites some)."""
        if not cpu:
            return []
        want = dict(cpu)
        if want.get("min") is not None and want.get("max_p") is not None:
            want["min"] = min(want["min"], want["max_p"])
        bad = []
        for ac in (True, False):
            have = self.power.read_cpu(ac)
            bad += [k for k, v in want.items() if k in CPU_MAP and v is not None and have.get(k) != v]
        return sorted(set(bad))

    def apply_profile(self, p: dict) -> list:
        msgs = []
        mode = p.get("acer_mode")
        mode_changed = False
        if mode is not None:
            if not self.acer:
                msgs.append("Acer mode skipped (no admin / WMI)")
            elif mode not in self.acer.supported:
                msgs.append(f"Mode {MODE_NAMES.get(mode, mode)} not supported")
            else:
                mode_changed = self.acer.get_mode() != mode
                self.acer.set_mode(mode)
                time.sleep(0.3)
                now = self.acer.get_mode()
                if now != mode:
                    msgs.append(f"Firmware kept {MODE_NAMES.get(now, now)} instead of {MODE_NAMES.get(mode, mode)}"
                                + (" (Turbo needs AC power)" if mode == 5 else ""))
        fan = p.get("fan")
        if fan and fan.get("mode"):
            if self.acer:
                if not self.acer.set_fans(fan["mode"], fan.get("cpu", 60), fan.get("gpu", 60)):
                    msgs.append("Fan command rejected by firmware")
            else:
                msgs.append("Fans skipped (no admin / WMI)")
        cpu = p.get("cpu")
        if cpu and mode_changed:
            time.sleep(2.5)  # Acer's services rewrite some plan values right after a mode change; let them finish
        if cpu:
            if "park" in cpu and cpu["park"] is None:
                self.restore_values(CPU_MAP["park"])
            failed = self.power.write_cpu(cpu)
            if failed:
                msgs.append("CPU settings not accepted: " + ", ".join(failed))
            if cpu.get("win_mode"):
                if not self.power.set_overlay(cpu["win_mode"]):
                    msgs.append("Windows power mode not changed (only works on Balanced-type plans)")
        gpu = p.get("gpu")
        if gpu:
            if not self.nvml:
                msgs.append("GPU skipped (NVML unavailable)")
            else:
                try:
                    self.nvml.set_core_max(gpu.get("core_max") or 0)
                except Exception as e:
                    msgs.append(f"GPU clock cap failed: {e}")
                for kind in ("core", "mem"):
                    v = gpu.get(f"{kind}_offset")
                    rng = self.nvml.core_off_range if kind == "core" else self.nvml.mem_off_range
                    if v is None or rng is None:
                        continue
                    try:
                        self.nvml.set_offset(kind, v)
                    except Exception as e:
                        msgs.append(f"GPU {kind} offset failed: {e}")
        if cpu:
            time.sleep(2.5 if mode_changed else 0.5)
            bad = self.cpu_mismatch(cpu)
            if bad:
                log(f"plan values changed by other software: {bad} - re-writing")
                self.power.write_cpu(cpu)
                time.sleep(0.5)
                still = self.cpu_mismatch(cpu)
                if still:
                    msgs.append("Windows/Acer kept its own values for: " + ", ".join(still))
        log(f"applied '{p.get('name', '?')}' -> {msgs or 'ok'}")
        return msgs

    # ---- backup / restore -----------------------------------------------------------------------
    def snapshot(self) -> dict:
        s = self.power.active_scheme()
        vals = {}
        for guids in CPU_MAP.values():
            for g in guids:
                vals[g] = [self.power.read(g, True, s), self.power.read(g, False, s)]
        snap = {"time": time.strftime("%Y-%m-%d %H:%M:%S"), "scheme": str(s), "values": vals,
                "overlay": self.power.get_overlay()}
        if self.acer:
            try:
                snap["acer_mode"] = self.acer.get_mode()
                snap["fans"] = self.acer.get_fans()
            except Exception:
                pass
        if self.nvml:
            snap["core_offset"] = self.nvml.get_offset("core")
            snap["mem_offset"] = self.nvml.get_offset("mem")
        return snap

    def backup_if_needed(self):
        if os.path.exists(BACKUP_PATH):
            return
        try:
            with open(BACKUP_PATH, "w", encoding="utf-8") as f:
                json.dump(self.snapshot(), f, indent=2)
            log("saved original settings to backup.json")
        except Exception as e:
            log(f"backup failed: {e}")

    def restore_values(self, guids):
        """Put specific plan settings back to the values saved in backup.json."""
        try:
            with open(BACKUP_PATH, encoding="utf-8") as f:
                vals = json.load(f).get("values", {})
        except (OSError, ValueError):
            return
        s = self.power.active_scheme()
        for g in guids:
            ac, dc = vals.get(g, (None, None))
            if ac is not None:
                self.power.write(g, ac, True, s)
            if dc is not None:
                self.power.write(g, dc, False, s)

    def restore_backup(self) -> list:
        with open(BACKUP_PATH, encoding="utf-8") as f:
            b = json.load(f)
        msgs = []
        if b.get("scheme"):
            run_hidden(["powercfg", "/setactive", b["scheme"]])
        s = self.power.active_scheme()
        for g, (ac, dc) in b.get("values", {}).items():
            if ac is not None:
                self.power.write(g, ac, True, s)
            if dc is not None:
                self.power.write(g, dc, False, s)
        self.power.commit()
        if b.get("overlay") in OVERLAYS:
            self.power.set_overlay(b["overlay"])
        if self.acer:
            m = b.get("acer_mode")
            if m in MODE_NAMES:
                self.acer.set_mode(m)
            fans = b.get("fans") or {}
            self.acer.set_fans(fans.get("mode", "auto"), fans.get("cpu", 60), fans.get("gpu", 60))
        if self.nvml:
            try:
                self.nvml.set_core_max(0)
                for kind in ("core", "mem"):
                    self.nvml.set_offset(kind, b.get(f"{kind}_offset") or 0)
            except Exception as e:
                msgs.append(f"GPU reset: {e}")
        log("restored backup.json")
        return msgs


# --------------------------------------------------------------------------------------------------
# Worker thread: owns all hardware access, posts results to the GUI queue
# --------------------------------------------------------------------------------------------------
class Worker(threading.Thread):
    def __init__(self, out_q: queue.Queue):
        super().__init__(daemon=True)
        self.jobs = queue.Queue()
        self.out = out_q
        self.settings = {}  # replaced atomically by the GUI
        self.stop_evt = threading.Event()
        self.effective = {}  # merged mode/fan settings last applied (for "keep applied")
        self.last_ac = None
        self.tick = 0
        self.hw = None

    def post(self, kind, data=None):
        self.out.put((kind, data))

    def submit(self, fn, *args):
        self.jobs.put((fn, args))

    def run(self):
        self.hw = Hardware()
        self.hw.open()
        self.post("ready", self.hw.describe())
        self.post("state", self.hw.state())
        next_tick = 0.0
        while not self.stop_evt.is_set():
            try:
                fn, args = self.jobs.get(timeout=max(0.0, next_tick - time.monotonic()))
                try:
                    fn(*args)
                except Exception as e:
                    log(traceback.format_exc())
                    self.post("error", str(e))
                continue
            except queue.Empty:
                pass
            s = self.settings
            next_tick = time.monotonic() + float(s.get("poll_seconds", 2))
            self.tick += 1
            try:
                t = self.hw.telemetry(s.get("acer_sensors", True), read_mode=self.tick % 5 == 1)
                self.post("telemetry", t)
                self.housekeeping(t)
            except Exception as e:
                log("telemetry: " + traceback.format_exc())
                self.post("error", str(e))

    # jobs ------------------------------------------------------------------------------------------
    def apply(self, profile: dict, label: str | None = None):
        msgs = self.hw.apply_profile(profile)
        for k in ("acer_mode", "fan", "cpu"):
            if profile.get(k) is not None:
                self.effective[k] = copy.deepcopy(profile[k])
        self.post("applied", {"name": label or profile.get("name", "Custom"), "msgs": msgs})
        self.post("state", self.hw.state())

    def refresh(self):
        self.post("state", self.hw.state())

    def set_plan(self, guid):
        r = run_hidden(["powercfg", "/setactive", guid])
        self.post("info", "Power plan activated" if r.returncode == 0 else f"powercfg: {r.stdout or r.stderr}")
        self.post("state", self.hw.state())

    def add_ultimate(self):
        r = run_hidden(["powercfg", "-duplicatescheme", ULTIMATE_PLAN])
        self.post("info", (r.stdout or r.stderr).strip() or "Done")
        self.post("state", self.hw.state())

    def restore(self):
        msgs = self.hw.restore_backup()
        self.effective = {}
        self.post("applied", {"name": "Original settings", "msgs": msgs})
        self.post("state", self.hw.state())

    # periodic --------------------------------------------------------------------------------------
    def housekeeping(self, t):
        s = self.settings
        ac = t.get("ac")
        if self.last_ac is None:
            self.last_ac = ac
        elif ac != self.last_ac:
            self.last_ac = ac
            name = s.get("ac_profile" if ac else "dc_profile")
            prof = next((p for p in s.get("profiles", []) if p["name"] == name), None)
            if prof:
                log(f"power source -> {'AC' if ac else 'battery'}: auto-applying {name}")
                self.apply(prof, f"{name} (auto: {'plugged in' if ac else 'on battery'})")
                return
        if s.get("enforce") and self.hw.acer and self.effective and self.tick % 5 == 0:
            want_mode = self.effective.get("acer_mode")
            fan = self.effective.get("fan")
            fix = {}
            if want_mode is not None and self.hw.acer.get_mode() != want_mode:
                fix["acer_mode"] = want_mode
            if fan and self.hw.acer.get_fans().get("mode") != fan.get("mode"):
                fix["fan"] = fan
            cpu = self.effective.get("cpu")
            if cpu and self.hw.cpu_mismatch(cpu):
                fix["cpu"] = cpu
            if fix:
                log(f"keep-applied: re-applying {list(fix)}")
                self.apply(fix, "Re-applied (changed elsewhere)")


# --------------------------------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------------------------------
import tkinter as tk  # noqa: E402
from tkinter import messagebox, simpledialog, ttk  # noqa: E402

BG, CARD, CARD2, BORDER = "#0b0f14", "#141a22", "#1b2330", "#253041"
FG, MUTED, ACCENT, ACCENT2 = "#e6edf3", "#8b98a9", "#00d4ff", "#7c5cff"
WARN, HOT, GOOD, TROUGH = "#f0b429", "#ff5c5c", "#3fd28b", "#26303d"
F_UI, F_SMALL, F_MONO = ("Segoe UI", 10), ("Segoe UI", 9), ("Consolas", 10)
F_H, F_BIG = ("Segoe UI Semibold", 11), ("Segoe UI Semibold", 22)


SCALE = 1.0  # screen pixels per 96-dpi pixel; set when the window is created


def px(n):
    return int(n * SCALE)


def temp_color(t):
    if t is None:
        return FG
    return GOOD if t < 70 else WARN if t < 88 else HOT


class Spark(tk.Canvas):
    def __init__(self, master, color, floor=10.0, n=90):
        super().__init__(master, height=px(44), bg=CARD, highlightthickness=0)
        self.color, self.floor, self.n, self.data = color, floor, n, []
        self.bind("<Configure>", lambda e: self.redraw())

    def push(self, v):
        if v is None:
            return
        self.data = (self.data + [v])[-self.n:]
        self.redraw()

    def redraw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if len(self.data) < 2 or w < 10:
            return
        top = max(max(self.data) * 1.15, self.floor)
        step = w / (self.n - 1)
        x0 = w - step * (len(self.data) - 1)
        pts = []
        for i, v in enumerate(self.data):
            pts += [x0 + i * step, h - 2 - (h - 6) * v / top]
        self.create_polygon([x0, h] + pts + [pts[-2], h], fill=CARD2, outline="")
        self.create_line(pts, fill=self.color, width=2, smooth=True)
        self.create_text(4, 2, anchor="nw", text=f"{top:.0f}", fill=MUTED, font=("Segoe UI", 7))


class App:
    def __init__(self, root: tk.Tk, startup=False):
        self.root = root
        self.cfg = load_config()
        self.q = queue.Queue()
        self.worker = Worker(self.q)
        self.info = {}
        self.state = {}
        self.startup = startup
        self.push_settings()
        root.title(f"{APP} - Predator power & performance")
        global SCALE
        SCALE = max(1.0, root.winfo_fpixels("1i") / 96)
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        w, h = min(px(1240), int(sw * 0.96)), min(px(860), int(sh * 0.9))
        root.geometry(f"{w}x{h}+{(sw - w) // 2}+{max(0, (sh - h) // 3)}")
        root.minsize(min(px(1000), w), min(px(700), h))
        root.configure(bg=BG)
        self.setup_style()
        ico = os.path.join(APP_DIR, "powerpilot.ico")
        if os.path.exists(ico):
            try:
                root.iconbitmap(ico)
            except tk.TclError:
                pass
        self.build()
        self.worker.start()
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(100, self.drain)
        if startup:
            root.iconify()

    # ---- infrastructure ------------------------------------------------------------------------
    def push_settings(self):
        s = {k: self.cfg.get(k) for k in ("ac_profile", "dc_profile", "enforce", "poll_seconds", "acer_sensors")}
        s["profiles"] = all_profiles(self.cfg)
        self.worker.settings = s

    def save(self):
        try:
            save_config(self.cfg)
        except OSError as e:
            self.status(f"Could not save config: {e}", HOT)
        self.push_settings()

    def status(self, text, color=MUTED):
        self.lbl_status.config(text=text, fg=color)

    def setup_style(self):
        st = ttk.Style()
        st.theme_use("clam")
        st.configure(".", background=BG, foreground=FG, fieldbackground=CARD2, bordercolor=BORDER,
                     darkcolor=CARD, lightcolor=CARD, troughcolor=TROUGH, font=F_UI)
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 0, 0, 0))
        st.configure("TNotebook.Tab", background=CARD, foreground=MUTED, padding=(16, 8), borderwidth=0,
                     font=("Segoe UI Semibold", 10))
        st.map("TNotebook.Tab", background=[("selected", CARD2)], foreground=[("selected", ACCENT)])
        st.configure("TButton", background=CARD2, foreground=FG, padding=(12, 6), borderwidth=1, focuscolor=CARD2)
        st.map("TButton", background=[("active", BORDER), ("disabled", CARD)], foreground=[("disabled", MUTED)])
        st.configure("Accent.TButton", background=ACCENT, foreground="#001018", font=("Segoe UI Semibold", 10))
        st.map("Accent.TButton", background=[("active", "#4fe3ff"), ("disabled", BORDER)])
        st.configure("TCheckbutton", background=CARD, foreground=FG, focuscolor=CARD, indicatorsize=px(14))
        st.map("TCheckbutton", background=[("active", CARD)], indicatorcolor=[("selected", ACCENT), ("!selected", CARD2)])
        st.configure("TRadiobutton", background=CARD, foreground=FG, focuscolor=CARD, indicatorsize=px(14))
        st.map("TRadiobutton", background=[("active", CARD)], indicatorcolor=[("selected", ACCENT), ("!selected", CARD2)],
               foreground=[("disabled", MUTED)])
        st.configure("TCombobox", fieldbackground=CARD2, background=CARD2, foreground=FG, arrowcolor=ACCENT,
                     selectbackground=CARD2, selectforeground=FG, padding=px(3))
        st.map("TCombobox", fieldbackground=[("readonly", CARD2)], foreground=[("readonly", FG)],
               selectbackground=[("readonly", CARD2)], selectforeground=[("readonly", FG)],
               background=[("readonly", CARD2)])
        self.root.option_add("*TCombobox*Listbox.background", CARD2)
        self.root.option_add("*TCombobox*Listbox.foreground", FG)
        self.root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)

    # ---- layout --------------------------------------------------------------------------------
    def build(self):
        hdr = tk.Frame(self.root, bg=BG)
        hdr.pack(fill="x", padx=18, pady=(14, 8))
        tk.Label(hdr, text="POWERPILOT", font=("Segoe UI Black", 18), fg=ACCENT, bg=BG).pack(side="left")
        self.lbl_sub = tk.Label(hdr, text="Starting...", font=F_UI, fg=MUTED, bg=BG)
        self.lbl_sub.pack(side="left", padx=14, pady=(6, 0))
        self.badges = {}
        for key in ("admin", "power", "mode"):
            b = tk.Label(hdr, text="...", font=("Segoe UI Semibold", 10), fg=FG, bg=CARD2, padx=12, pady=4)
            b.pack(side="right", padx=4)
            self.badges[key] = b

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=18)
        left = tk.Frame(body, bg=BG, width=px(320))
        left.pack(side="left", fill="y")
        left.pack_propagate(False)
        self.build_monitor(left)

        nb = ttk.Notebook(body)
        nb.pack(side="left", fill="both", expand=True, padx=(14, 0))
        self.nb = nb
        self.tab_profiles = self.page(nb, "  Profiles  ")
        self.tab_platform = self.page(nb, "  Mode & Fans  ")
        self.tab_cpu = self.page(nb, "  CPU  ")
        self.tab_gpu = self.page(nb, "  GPU  ")
        self.tab_plans = self.page(nb, "  Power plans  ")
        self.build_profiles()
        self.build_platform()
        self.build_cpu()
        self.build_gpu()
        self.build_plans()

        foot = tk.Frame(self.root, bg=BG)
        foot.pack(fill="x", padx=18, pady=(6, 10))
        self.lbl_status = tk.Label(foot, text="Reading hardware...", font=F_SMALL, fg=MUTED, bg=BG, anchor="w")
        self.lbl_status.pack(side="left", fill="x", expand=True)
        ttk.Button(foot, text="Save all tabs as profile...", command=self.save_as_profile).pack(side="right")

    def page(self, nb, title):
        outer = tk.Frame(nb, bg=CARD)
        nb.add(outer, text=title)
        inner = tk.Frame(outer, bg=CARD)
        inner.pack(fill="both", expand=True, padx=22, pady=16)
        return inner

    def heading(self, parent, text, sub=None):
        tk.Label(parent, text=text, font=F_H, fg=ACCENT, bg=CARD, anchor="w").pack(fill="x", pady=(10, 0))
        if sub:
            tk.Label(parent, text=sub, font=F_SMALL, fg=MUTED, bg=CARD, anchor="w", justify="left",
                     wraplength=px(780)).pack(fill="x", pady=(0, 4))

    def slider(self, parent, label, var, frm, to, res=1, fmt=None):
        fr = tk.Frame(parent, bg=CARD)
        fr.pack(fill="x", pady=2)
        tk.Label(fr, text=label, width=26, anchor="w", fg=FG, bg=CARD, font=F_UI).pack(side="left")
        val = tk.Label(fr, width=14, anchor="e", fg=ACCENT, bg=CARD, font=F_MONO)
        val.pack(side="right")
        sc = tk.Scale(fr, from_=frm, to=to, resolution=res, orient="horizontal", variable=var, showvalue=False,
                      bg=ACCENT, fg=FG, troughcolor=TROUGH, highlightthickness=0, bd=0, sliderrelief="flat",
                      activebackground="#7fe9ff", sliderlength=px(16), width=px(12))
        sc.pack(side="left", fill="x", expand=True, padx=10)

        def upd(*_):
            try:
                v = var.get()
            except tk.TclError:
                return
            val.config(text=fmt(v) if fmt else str(v))
        var.trace_add("write", upd)
        upd()
        return sc

    def build_monitor(self, left):
        def card(title, color):
            f = tk.Frame(left, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
            f.pack(fill="x", pady=(0, 12))
            top = tk.Frame(f, bg=CARD)
            top.pack(fill="x", padx=14, pady=(10, 0))
            tk.Label(top, text=title, font=F_H, fg=color, bg=CARD).pack(side="left", anchor="s")
            temp = tk.Label(top, text="--°C", font=F_BIG, fg=FG, bg=CARD)
            temp.pack(side="right")
            rows = tk.Frame(f, bg=CARD)
            rows.pack(fill="x", padx=14, pady=4)
            rows.columnconfigure(1, weight=1)
            spark = Spark(f, color)
            spark.pack(fill="x", padx=14, pady=(2, 4))
            tk.Label(f, text="power draw (W), last 3 min", font=("Segoe UI", 7), fg=MUTED, bg=CARD).pack(
                anchor="e", padx=14, pady=(0, 8))
            return temp, rows, spark

        def row(rows, label):
            r = len(rows.grid_slaves()) // 2
            tk.Label(rows, text=label, fg=MUTED, bg=CARD, font=F_SMALL).grid(row=r, column=0, sticky="w", pady=1)
            v = tk.Label(rows, text="--", fg=FG, bg=CARD, font=F_MONO)
            v.grid(row=r, column=1, sticky="e")
            return v

        self.cpu_temp, rows, self.cpu_spark = card("CPU", ACCENT)
        self.m = {}
        self.m["cpu_w"] = row(rows, "Package power")
        self.m["cpu_load"] = row(rows, "Load")
        self.m["cpu_mhz"] = row(rows, "Speed")
        self.m["cpu_fan"] = row(rows, "Fan")
        self.gpu_temp, rows, self.gpu_spark = card("GPU", ACCENT2)
        self.m["gpu_w"] = row(rows, "Power / limit")
        self.m["gpu_util"] = row(rows, "Load")
        self.m["gpu_core"] = row(rows, "Core / mem MHz")
        self.m["gpu_fan"] = row(rows, "Fan")
        self.m["gpu_limiter"] = row(rows, "Limited by")
        self.lbl_batt = tk.Label(left, text="", font=F_SMALL, fg=MUTED, bg=BG, anchor="w", justify="left")
        self.lbl_batt.pack(fill="x")

    # ---- Profiles tab --------------------------------------------------------------------------
    def build_profiles(self):
        p = self.tab_profiles
        top = tk.Frame(p, bg=CARD)
        top.pack(fill="both", expand=True)
        lf = tk.Frame(top, bg=CARD)
        lf.pack(side="left", fill="y")
        tk.Label(lf, text="Profiles", font=F_H, fg=ACCENT, bg=CARD, anchor="w").pack(fill="x")
        self.lst = tk.Listbox(lf, width=26, height=12, bg=CARD2, fg=FG, selectbackground=ACCENT,
                              selectforeground="#001018", highlightthickness=0, bd=0, font=("Segoe UI", 11),
                              activestyle="none")
        self.lst.pack(fill="y", expand=True, pady=6)
        self.lst.bind("<<ListboxSelect>>", lambda e: self.show_profile())
        self.lst.bind("<Double-Button-1>", lambda e: self.apply_selected())

        rf = tk.Frame(top, bg=CARD)
        rf.pack(side="left", fill="both", expand=True, padx=(20, 0))
        self.lbl_pname = tk.Label(rf, text="", font=("Segoe UI Semibold", 15), fg=FG, bg=CARD, anchor="w")
        self.lbl_pname.pack(fill="x")
        self.lbl_pdesc = tk.Label(rf, text="", font=F_UI, fg=MUTED, bg=CARD, anchor="w", justify="left",
                                  wraplength=px(500))
        self.lbl_pdesc.pack(fill="x", pady=(2, 8))
        self.lbl_pdetail = tk.Label(rf, text="", font=F_MONO, fg=FG, bg=CARD2, anchor="nw", justify="left",
                                    padx=12, pady=10)
        self.lbl_pdetail.pack(fill="x")
        btns = tk.Frame(rf, bg=CARD)
        btns.pack(fill="x", pady=10)
        self.btn_apply = ttk.Button(btns, text="Apply profile", style="Accent.TButton", command=self.apply_selected)
        self.btn_apply.pack(side="left")
        ttk.Button(btns, text="Edit in tabs", command=self.edit_selected).pack(side="left", padx=6)
        self.btn_update = ttk.Button(btns, text="Overwrite with current tabs", command=self.update_selected)
        self.btn_update.pack(side="left")
        self.btn_delete = ttk.Button(btns, text="Delete", command=self.delete_selected)
        self.btn_delete.pack(side="left", padx=6)

        auto = tk.Frame(p, bg=CARD)
        auto.pack(fill="x", pady=(6, 0))
        self.heading(auto, "Automation", "Profiles below switch automatically when you plug in or unplug "
                     "(while PowerPilot is running or minimised).")
        grid = tk.Frame(auto, bg=CARD)
        grid.pack(fill="x")
        self.v_ac = tk.StringVar(value=self.cfg.get("ac_profile") or "(don't switch)")
        self.v_dc = tk.StringVar(value=self.cfg.get("dc_profile") or "(don't switch)")
        for r, (lab, var, key) in enumerate((("When plugged in use", self.v_ac, "ac_profile"),
                                             ("On battery use", self.v_dc, "dc_profile"))):
            tk.Label(grid, text=lab, fg=FG, bg=CARD, font=F_UI).grid(row=r, column=0, sticky="w", pady=3)
            cb = ttk.Combobox(grid, textvariable=var, state="readonly", width=26)
            cb.grid(row=r, column=1, sticky="w", padx=10)
            cb.bind("<<ComboboxSelected>>", lambda e, k=key, v=var: self.set_auto(k, v))
            setattr(self, f"cb_{key}", cb)
        opts = tk.Frame(auto, bg=CARD)
        opts.pack(fill="x", pady=(8, 0))
        self.v_enforce = tk.BooleanVar(value=self.cfg.get("enforce"))
        self.v_startup = tk.BooleanVar(value=self.cfg.get("startup"))
        self.v_sensors = tk.BooleanVar(value=self.cfg.get("acer_sensors"))
        ttk.Checkbutton(opts, text="Keep mode & fans applied (undo changes made by PredatorSense / the mode key)",
                        variable=self.v_enforce, command=self.toggle_opts).pack(anchor="w")
        ttk.Checkbutton(opts, text="Start PowerPilot minimised at Windows logon and apply the plugged-in / "
                        "battery profile (no UAC prompt)", variable=self.v_startup,
                        command=self.toggle_startup).pack(anchor="w", pady=2)
        row = tk.Frame(opts, bg=CARD)
        row.pack(anchor="w", fill="x")
        ttk.Checkbutton(row, text="Read Acer temperature/fan sensors", variable=self.v_sensors,
                        command=self.toggle_opts).pack(side="left")
        tk.Label(row, text="   Refresh every", fg=FG, bg=CARD).pack(side="left")
        self.v_poll = tk.StringVar(value=str(self.cfg.get("poll_seconds", 2)))
        cb = ttk.Combobox(row, textvariable=self.v_poll, values=["1", "2", "3", "5", "10"], width=4, state="readonly")
        cb.pack(side="left", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda e: self.toggle_opts())
        tk.Label(row, text="s   (if audio ever crackles, use 5 s or untick the Acer sensors)", fg=MUTED, bg=CARD,
                 font=F_SMALL).pack(side="left")
        self.refresh_profile_list()

    def refresh_profile_list(self, select=None):
        profs = all_profiles(self.cfg)
        self.lst.delete(0, "end")
        for pr in profs:
            self.lst.insert("end", ("  " if pr.get("builtin") else "  ✎ ") + pr["name"])
        names = [pr["name"] for pr in profs]
        vals = ["(don't switch)"] + names
        self.cb_ac_profile.config(values=vals)
        self.cb_dc_profile.config(values=vals)
        target = select or self.cfg.get("last_profile")
        idx = names.index(target) if target in names else 0
        self.lst.selection_clear(0, "end")
        self.lst.selection_set(idx)
        self.lst.see(idx)
        self.show_profile()

    def selected_profile(self):
        sel = self.lst.curselection()
        profs = all_profiles(self.cfg)
        return profs[sel[0]] if sel and sel[0] < len(profs) else None

    def show_profile(self):
        pr = self.selected_profile()
        if not pr:
            return
        active = "   ● active" if pr["name"] == self.cfg.get("last_profile") else ""
        self.lbl_pname.config(text=pr["name"] + active)
        self.lbl_pdesc.config(text=pr.get("desc") or "Your custom profile.")
        self.lbl_pdetail.config(text=describe_profile(pr))
        custom = not pr.get("builtin")
        self.btn_update.state(["!disabled"] if custom else ["disabled"])
        self.btn_delete.state(["!disabled"] if custom else ["disabled"])

    def apply_selected(self):
        pr = self.selected_profile()
        if pr:
            self.load_into_tabs(pr)
            self.apply(pr, pr["name"])

    def edit_selected(self):
        pr = self.selected_profile()
        if pr:
            self.load_into_tabs(pr)
            self.nb.select(1)
            self.status(f"Loaded '{pr['name']}' into the tabs - nothing applied yet.", ACCENT)

    def update_selected(self):
        pr = self.selected_profile()
        if not pr or pr.get("builtin"):
            return
        new = self.collect(pr["name"])
        new["desc"] = pr.get("desc", "")
        self.cfg["profiles"] = [new if x["name"] == pr["name"] else x for x in self.cfg["profiles"]]
        self.save()
        self.refresh_profile_list(pr["name"])
        self.status(f"Profile '{pr['name']}' updated from the tabs.", GOOD)

    def delete_selected(self):
        pr = self.selected_profile()
        if not pr or pr.get("builtin"):
            return
        if not messagebox.askyesno(APP, f"Delete profile '{pr['name']}'?"):
            return
        self.cfg["profiles"] = [x for x in self.cfg["profiles"] if x["name"] != pr["name"]]
        for k in ("ac_profile", "dc_profile"):
            if self.cfg.get(k) == pr["name"]:
                self.cfg[k] = ""
        self.save()
        self.refresh_profile_list()

    def save_as_profile(self):
        name = simpledialog.askstring(APP, "Name for the new profile (saves all tabs: mode, fans, CPU, GPU):",
                                      parent=self.root)
        if not name or not name.strip():
            return
        name = name.strip()
        if any(p["name"].lower() == name.lower() for p in BUILTIN_PROFILES):
            messagebox.showerror(APP, "That name is used by a built-in profile.")
            return
        desc = simpledialog.askstring(APP, "Short description (optional):", parent=self.root) or ""
        new = self.collect(name)
        new["desc"] = desc
        self.cfg["profiles"] = [x for x in self.cfg["profiles"] if x["name"].lower() != name.lower()] + [new]
        self.save()
        self.refresh_profile_list(name)
        self.nb.select(0)
        self.status(f"Saved profile '{name}'.", GOOD)

    def set_auto(self, key, var):
        v = var.get()
        self.cfg[key] = "" if v.startswith("(") else v
        self.save()

    def toggle_opts(self):
        self.cfg["enforce"] = bool(self.v_enforce.get())
        self.cfg["acer_sensors"] = bool(self.v_sensors.get())
        self.cfg["poll_seconds"] = int(self.v_poll.get())
        self.save()

    def toggle_startup(self):
        want = bool(self.v_startup.get())
        ok, msg = set_startup_task(want)
        if not ok:
            self.v_startup.set(not want)
            messagebox.showerror(APP, f"Could not change the logon task:\n{msg}")
            return
        self.cfg["startup"] = want
        self.save()
        self.status("PowerPilot will start at logon." if want else "Logon start removed.", GOOD)

    # ---- Mode & fans tab -----------------------------------------------------------------------
    def build_platform(self):
        p = self.tab_platform
        self.heading(p, "Operating mode", "Sets the real CPU power limits (PL1/PL2) and the GPU power limit (TGP) in "
                     "the firmware - same as PredatorSense / the mode key. Turbo needs the charger plugged in.")
        self.v_mode = tk.IntVar(value=1)
        mf = tk.Frame(p, bg=CARD)
        mf.pack(fill="x", pady=4)
        self.mode_btns = {}
        for code, name, desc in ACER_MODES:
            col = tk.Frame(mf, bg=CARD2, padx=10, pady=8)
            col.pack(side="left", padx=(0, 8), fill="y")
            rb = ttk.Radiobutton(col, text=name, value=code, variable=self.v_mode, style="Mode.TRadiobutton")
            rb.pack(anchor="w")
            tk.Label(col, text=desc, fg=MUTED, bg=CARD2, font=("Segoe UI", 8), wraplength=px(118), justify="left").pack(
                anchor="w")
            self.mode_btns[code] = rb
        st = ttk.Style()
        st.configure("Mode.TRadiobutton", background=CARD2, font=("Segoe UI Semibold", 11))
        st.map("Mode.TRadiobutton", background=[("active", CARD2)])

        self.heading(p, "Fans", "Auto = firmware curve for the current mode.  Max = full speed (best sustained "
                     "boost).  Custom = fixed CPU / GPU fan speed.")
        self.v_fan = tk.StringVar(value="auto")
        ff = tk.Frame(p, bg=CARD)
        ff.pack(fill="x")
        for m in ("auto", "max", "custom"):
            ttk.Radiobutton(ff, text=m.title(), value=m, variable=self.v_fan,
                            command=self.fan_state).pack(side="left", padx=(0, 18))
        self.v_fan_cpu = tk.IntVar(value=60)
        self.v_fan_gpu = tk.IntVar(value=60)
        self.sc_fan_cpu = self.slider(p, "CPU fan speed", self.v_fan_cpu, 10, 100, 5, lambda v: f"{v}%")
        self.sc_fan_gpu = self.slider(p, "GPU fan speed", self.v_fan_gpu, 10, 100, 5, lambda v: f"{v}%")
        self.fan_state()
        b = tk.Frame(p, bg=CARD)
        b.pack(fill="x", pady=14)
        self.btn_plat = ttk.Button(b, text="Apply mode & fans", style="Accent.TButton", command=self.apply_platform)
        self.btn_plat.pack(side="left")
        self.lbl_plat_note = tk.Label(p, text="", fg=WARN, bg=CARD, font=F_SMALL, anchor="w", justify="left")
        self.lbl_plat_note.pack(fill="x")

    def fan_state(self):
        s = "normal" if self.v_fan.get() == "custom" else "disabled"
        for sc in (self.sc_fan_cpu, self.sc_fan_gpu):
            sc.config(state=s, bg=ACCENT if s == "normal" else BORDER)

    def apply_platform(self):
        self.apply({"name": "Mode & fans", "acer_mode": self.v_mode.get(), "fan": self.collect_fan()},
                   f"{MODE_NAMES.get(self.v_mode.get())} mode, fans {self.v_fan.get()}")

    def collect_fan(self):
        return {"mode": self.v_fan.get(), "cpu": self.v_fan_cpu.get(), "gpu": self.v_fan_gpu.get()}

    # ---- CPU tab -------------------------------------------------------------------------------
    def build_cpu(self):
        p = self.tab_cpu
        self.heading(p, "Windows power mode", "The Settings > Power mode slider. Applies on top of the plan below.")
        self.v_win = tk.StringVar(value="")
        wf = tk.Frame(p, bg=CARD)
        wf.pack(fill="x")
        for k in ("efficiency", "balanced", "performance"):
            ttk.Radiobutton(wf, text=OVERLAY_NAMES[k], value=k, variable=self.v_win).pack(side="left", padx=(0, 18))
        ttk.Radiobutton(wf, text="Don't change", value="", variable=self.v_win).pack(side="left")

        self.heading(p, "Boost & limits", "Written to the active power plan for both plugged-in and battery. "
                     "Lowering max state / turning turbo off / capping MHz is the most effective way to cut CPU "
                     "watts and heat; the hard watt limits come from the operating mode.")
        bf = tk.Frame(p, bg=CARD)
        bf.pack(fill="x", pady=2)
        tk.Label(bf, text="Turbo boost mode", width=26, anchor="w", fg=FG, bg=CARD).pack(side="left")
        self.v_boost = tk.StringVar(value=BOOST_MODES[2])
        ttk.Combobox(bf, textvariable=self.v_boost, values=BOOST_MODES, state="readonly", width=34).pack(
            side="left", padx=10)
        self.v_max_p, self.v_max_e, self.v_min = tk.IntVar(value=100), tk.IntVar(value=100), tk.IntVar(value=5)
        self.v_epp, self.v_freq_p, self.v_freq_e = tk.IntVar(value=25), tk.IntVar(value=0), tk.IntVar(value=0)
        pct = lambda v: f"{v}%"  # noqa: E731
        mhz = lambda v: "no cap" if not v else f"{v} MHz"  # noqa: E731
        self.slider(p, "Max state - P-cores", self.v_max_p, 5, 100, 1, pct)
        self.slider(p, "Max state - E-cores", self.v_max_e, 5, 100, 1, pct)
        self.slider(p, "Min state", self.v_min, 0, 100, 1, pct)
        self.slider(p, "Energy pref. (EPP)", self.v_epp, 0, 100, 1,
                    lambda v: f"{v} " + ("perf" if v < 34 else "bal" if v < 67 else "save"))
        tk.Label(p, text="EPP: 0 = clocks up instantly (max performance) ... 100 = prefers low clocks (max saving)",
                 fg=MUTED, bg=CARD, font=F_SMALL, anchor="w").pack(fill="x")
        self.slider(p, "Clock cap - P-cores", self.v_freq_p, 0, 5600, 100, mhz)
        self.slider(p, "Clock cap - E-cores", self.v_freq_e, 0, 4800, 100, mhz)
        self.v_park = tk.IntVar(value=50)
        self.slider(p, "Min cores awake (parking)", self.v_park, 0, 100, 5,
                    lambda v: f"{v}%" + (" (off)" if v >= 100 else ""))
        tk.Label(p, text="CPU undervolting: Intel locks voltage control on Core Ultra 200HX laptops (and it needs a "
                 "kernel driver such as ThrottleStop/XTU). PowerPilot gets the same effect - lower watts and temps - "
                 "with EPP, efficient turbo and clock caps instead.", fg=MUTED, bg=CARD, font=F_SMALL, anchor="w",
                 justify="left", wraplength=px(780)).pack(fill="x", pady=(6, 0))
        b = tk.Frame(p, bg=CARD)
        b.pack(fill="x", pady=12)
        ttk.Button(b, text="Apply CPU settings", style="Accent.TButton", command=self.apply_cpu).pack(side="left")
        ttk.Button(b, text="Reload current values", command=self.reload_cpu).pack(side="left", padx=8)

    def collect_cpu(self):
        return {"win_mode": self.v_win.get() or None, "boost": BOOST_MODES.index(self.v_boost.get()),
                "max_p": self.v_max_p.get(), "max_e": self.v_max_e.get(), "min": self.v_min.get(),
                "epp": self.v_epp.get(), "freq_p": self.v_freq_p.get(), "freq_e": self.v_freq_e.get(),
                "park": self.v_park.get()}

    def apply_cpu(self):
        self.apply({"name": "CPU", "cpu": self.collect_cpu()}, "CPU settings")

    def reload_cpu(self):
        self.worker.submit(self.worker.refresh)
        self.cpu_loaded = False

    # ---- GPU tab -------------------------------------------------------------------------------
    def build_gpu(self):
        p = self.tab_gpu
        self.heading(p, "GPU power limit", "NVIDIA locks the wattage on laptop GPUs; the limit follows the operating "
                     "mode (Balanced ≈ 72 W, Turbo ≈ 105 W, up to 115 W with Dynamic Boost).")
        self.lbl_gpu_limit = tk.Label(p, text="Current limit: --", fg=FG, bg=CARD2, font=F_MONO, anchor="w",
                                      padx=12, pady=8)
        self.lbl_gpu_limit.pack(fill="x", pady=4)
        self.heading(p, "Clock cap", "Caps the core clock - the reliable way to cut GPU watts, heat and fan noise "
                     "(e.g. 1500 MHz for light games / video). 0 = no cap. Resets at reboot unless the logon task "
                     "re-applies it.")
        self.v_gpu_max = tk.IntVar(value=0)
        self.sc_gpu_max = self.slider(p, "Max core clock", self.v_gpu_max, 0, 3100, 15,
                                      lambda v: "no cap" if not v else f"{v} MHz")
        self.heading(p, "Overclock / undervolt (offsets)", "Adds MHz to the whole voltage/frequency curve, like MSI Afterburner. "
                     "Acer's Turbo mode itself uses +100 core. Raise in +25 steps and test with a game; "
                     "crashes/artefacts = too high. UNDERVOLT = offset + clock cap above (same clock, less voltage). "
                     "Resets at reboot unless the logon task re-applies it.")
        self.v_core_off, self.v_mem_off = tk.IntVar(value=0), tk.IntVar(value=0)
        self.sc_core_off = self.slider(p, "Core clock offset", self.v_core_off, -300, 300, 5, lambda v: f"{v:+d} MHz")
        self.sc_mem_off = self.slider(p, "Memory clock offset", self.v_mem_off, -500, 1500, 25, lambda v: f"{v:+d} MHz")
        self.lbl_off_note = tk.Label(p, text="", fg=WARN, bg=CARD, font=F_SMALL, anchor="w")
        self.lbl_off_note.pack(fill="x")
        b = tk.Frame(p, bg=CARD)
        b.pack(fill="x", pady=12)
        ttk.Button(b, text="Apply GPU settings", style="Accent.TButton", command=self.apply_gpu).pack(side="left")
        ttk.Button(b, text="Reset GPU to stock", command=self.reset_gpu).pack(side="left", padx=8)

    def collect_gpu(self):
        g = {"core_max": self.v_gpu_max.get()}
        if self.info.get("core_off_range"):
            g["core_offset"] = self.v_core_off.get()
        if self.info.get("mem_off_range"):
            g["mem_offset"] = self.v_mem_off.get()
        return g

    def apply_gpu(self):
        self.apply({"name": "GPU", "gpu": self.collect_gpu()}, "GPU settings")

    def reset_gpu(self):
        self.v_gpu_max.set(0)
        self.v_core_off.set(0)
        self.v_mem_off.set(0)
        self.apply({"name": "GPU", "gpu": {"core_max": 0, "core_offset": 0, "mem_offset": 0}}, "GPU stock")

    # ---- Power plans tab -----------------------------------------------------------------------
    def build_plans(self):
        p = self.tab_plans
        self.heading(p, "Windows power plans", "CPU settings are written to whichever plan is active.")
        self.lst_plans = tk.Listbox(p, height=7, bg=CARD2, fg=FG, selectbackground=ACCENT, selectforeground="#001018",
                                    highlightthickness=0, bd=0, font=("Segoe UI", 11), activestyle="none")
        self.lst_plans.pack(fill="x", pady=6)
        b = tk.Frame(p, bg=CARD)
        b.pack(fill="x")
        ttk.Button(b, text="Activate selected plan", command=self.activate_plan).pack(side="left")
        ttk.Button(b, text="Add 'Ultimate Performance' plan",
                   command=lambda: self.worker.submit(self.worker.add_ultimate)).pack(side="left", padx=8)
        self.heading(p, "Undo everything", "PowerPilot saved your original settings (plan values, Windows power "
                     "mode, Acer mode, fans) the first time it ran. This puts them all back and resets the GPU.")
        b2 = tk.Frame(p, bg=CARD)
        b2.pack(fill="x", pady=4)
        ttk.Button(b2, text="Restore original settings", command=self.restore).pack(side="left")
        ttk.Button(b2, text="Open log", command=lambda: os.startfile(LOG_PATH) if os.path.exists(LOG_PATH) else None
                   ).pack(side="left", padx=8)
        ttk.Button(b2, text="Open app folder", command=lambda: os.startfile(APP_DIR)).pack(side="left")

    def activate_plan(self):
        sel = self.lst_plans.curselection()
        plans = self.state.get("plans") or []
        if sel and sel[0] < len(plans):
            self.worker.submit(self.worker.set_plan, plans[sel[0]]["guid"])

    def restore(self):
        if not os.path.exists(BACKUP_PATH):
            messagebox.showinfo(APP, "No backup found yet.")
            return
        if messagebox.askyesno(APP, "Restore the settings PowerPilot found when it first ran?"):
            self.cfg["last_profile"] = ""
            self.save()
            self.worker.submit(self.worker.restore)

    # ---- shared --------------------------------------------------------------------------------
    def collect(self, name):
        return {"name": name, "acer_mode": self.v_mode.get(), "fan": self.collect_fan(), "cpu": self.collect_cpu(),
                "gpu": self.collect_gpu()}

    def load_into_tabs(self, p):
        if p.get("acer_mode") is not None:
            self.v_mode.set(p["acer_mode"])
        f = p.get("fan") or {}
        if f.get("mode"):
            self.v_fan.set(f["mode"])
            self.v_fan_cpu.set(f.get("cpu", 60))
            self.v_fan_gpu.set(f.get("gpu", 60))
            self.fan_state()
        c = p.get("cpu") or {}
        if c:
            self.v_win.set(c.get("win_mode") or "")
            if c.get("boost") is not None and c["boost"] < len(BOOST_MODES):
                self.v_boost.set(BOOST_MODES[c["boost"]])
            for k, var in (("max_p", self.v_max_p), ("max_e", self.v_max_e), ("min", self.v_min),
                           ("epp", self.v_epp), ("freq_p", self.v_freq_p), ("freq_e", self.v_freq_e),
                           ("park", self.v_park)):
                if c.get(k) is not None:
                    var.set(c[k])
        g = p.get("gpu") or {}
        if g:
            self.v_gpu_max.set(g.get("core_max") or 0)
            self.v_core_off.set(g.get("core_offset") or 0)
            self.v_mem_off.set(g.get("mem_offset") or 0)

    def apply(self, profile, label):
        self.status(f"Applying {label}...", ACCENT)
        if profile.get("builtin") is not None or profile in self.cfg.get("profiles", []):
            self.cfg["last_profile"] = profile["name"]
            self.save()
        self.worker.submit(self.worker.apply, copy.deepcopy(profile), label)

    # ---- message pump --------------------------------------------------------------------------
    def drain(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                getattr(self, f"on_{kind}")(data)
        except queue.Empty:
            pass
        self.root.after(150, self.drain)

    def on_ready(self, info):
        self.info = info
        self.lbl_sub.config(text=f"{info['cpu_name']}  ·  {info['gpu_name']}")
        self.badges["admin"].config(text="Admin ✓" if info["admin"] else "No admin - limited",
                                    fg=GOOD if info["admin"] else WARN)
        problems = []
        if not info["acer"]:
            problems.append("Acer controls unavailable" + ("" if info["admin"] else " (start as administrator)"))
            for rb in self.mode_btns.values():
                rb.state(["disabled"])
            self.btn_plat.state(["disabled"])
        else:
            for code, rb in self.mode_btns.items():
                rb.state(["!disabled"] if code in info["modes"] else ["disabled"])
        if not info["nvml"]:
            problems.append("NVIDIA control unavailable")
        self.sc_gpu_max.config(to=info["gpu_max_core"])
        for key, sc, var in (("core_off_range", self.sc_core_off, self.v_core_off),
                             ("mem_off_range", self.sc_mem_off, self.v_mem_off)):
            rng = info.get(key)
            if rng:
                lo, hi = rng
                lo, hi = (max(lo, -500), min(hi, 500)) if key == "core_off_range" else (max(lo, -1000), min(hi, 3000))
                sc.config(from_=lo, to=hi, state="normal")
            else:
                sc.config(state="disabled", bg=BORDER)
        if not info.get("core_off_range") and not info.get("mem_off_range"):
            self.lbl_off_note.config(text="This driver doesn't allow clock offsets on this GPU through NVML.")
        self.status(" · ".join(problems) if problems else "Ready.", WARN if problems else GOOD)
        if self.startup:
            ac, _ = power_status()
            name = self.cfg.get("ac_profile" if ac else "dc_profile") or self.cfg.get("last_profile")
            pr = find_profile(self.cfg, name)
            if pr:
                self.load_into_tabs(pr)
                self.apply(pr, f"{pr['name']} (startup)")
        else:
            pr = find_profile(self.cfg, self.cfg.get("last_profile"))
            if pr and pr.get("gpu"):
                g = pr["gpu"]
                self.v_gpu_max.set(g.get("core_max") or 0)
        self.cpu_loaded = False

    def on_state(self, st):
        self.state = st
        mode = st.get("acer_mode")
        if mode is not None:
            self.badges["mode"].config(text=f"Mode: {MODE_NAMES.get(mode, f'#{mode}')}", fg=ACCENT)
            if not getattr(self, "mode_loaded", False):
                self.v_mode.set(mode)
                self.mode_loaded = True
        fans = st.get("fans")
        if fans and not getattr(self, "fans_loaded", False):
            self.v_fan.set(fans.get("mode", "auto"))
            if fans.get("cpu"):
                self.v_fan_cpu.set(fans["cpu"])
            if fans.get("gpu"):
                self.v_fan_gpu.set(fans["gpu"])
            self.fan_state()
            self.fans_loaded = True
        if not getattr(self, "cpu_loaded", False):
            c = st.get("cpu") or {}
            if c.get("boost") is not None and c["boost"] < len(BOOST_MODES):
                self.v_boost.set(BOOST_MODES[c["boost"]])
            for k, var in (("max_p", self.v_max_p), ("max_e", self.v_max_e), ("min", self.v_min),
                           ("epp", self.v_epp), ("freq_p", self.v_freq_p), ("freq_e", self.v_freq_e),
                           ("park", self.v_park)):
                if c.get(k) is not None:
                    var.set(c[k])
            ov = st.get("overlay")
            self.v_win.set(ov if ov in OVERLAYS else "")
            if st.get("core_offset") is not None:
                self.v_core_off.set(st["core_offset"])
            if st.get("mem_offset") is not None:
                self.v_mem_off.set(st["mem_offset"])
            self.cpu_loaded = True
        self.lst_plans.delete(0, "end")
        for pl in st.get("plans") or []:
            self.lst_plans.insert("end", ("  ● " if pl["active"] else "     ") + pl["name"] + f"   {pl['guid']}")

    def on_telemetry(self, t):
        m = self.m
        fmt = lambda v, f: "--" if v is None else f.format(v)  # noqa: E731
        ct = t.get("cpu_temp")
        self.cpu_temp.config(text=fmt(ct, "{:.0f}°C"), fg=temp_color(ct))
        m["cpu_w"].config(text=fmt(t.get("cpu_w"), "{:.1f} W"))
        m["cpu_load"].config(text=fmt(t.get("cpu_load"), "{:.0f} %"))
        m["cpu_mhz"].config(text=fmt(t.get("cpu_mhz"), "{:.0f} MHz"))
        m["cpu_fan"].config(text=fmt(t.get("cpu_fan"), "{} RPM"))
        self.cpu_spark.push(t.get("cpu_w"))
        gt = t.get("gpu_temp")
        self.gpu_temp.config(text=fmt(gt, "{:.0f}°C"), fg=temp_color(gt))
        gw, gl = t.get("gpu_w"), t.get("gpu_limit_w")
        m["gpu_w"].config(text=f"{fmt(gw, '{:.1f}')} / {fmt(gl, '{:.0f}')} W")
        m["gpu_util"].config(text=fmt(t.get("gpu_util"), "{} %"))
        m["gpu_core"].config(text=f"{fmt(t.get('gpu_core'), '{}')} / {fmt(t.get('gpu_memclk'), '{}')}")
        m["gpu_fan"].config(text=fmt(t.get("gpu_fan"), "{} RPM"))
        lim = t.get("gpu_limiter", "--")
        m["gpu_limiter"].config(text=lim, fg=WARN if "thermal" in lim else FG)
        self.gpu_spark.push(gw)
        if gl:
            self.lbl_gpu_limit.config(text=f"Current GPU power limit: {gl:.0f} W     (drawing {gw or 0:.1f} W)")
        ac, batt = t.get("ac"), t.get("battery")
        self.badges["power"].config(text=("AC" if ac else "Battery") + (f" {batt}%" if batt is not None else ""),
                                    fg=GOOD if ac else WARN)
        if t.get("acer_mode") is not None:
            self.badges["mode"].config(text=f"Mode: {MODE_NAMES.get(t['acer_mode'], '#' + str(t['acer_mode']))}")

    def on_applied(self, d):
        if d["msgs"]:
            self.status(f"Applied {d['name']} - " + "; ".join(d["msgs"]), WARN)
        else:
            self.status(f"Applied {d['name']} ✓   ({time.strftime('%H:%M:%S')})", GOOD)
        self.show_profile()

    def on_info(self, text):
        self.status(text, ACCENT)

    def on_error(self, text):
        self.status("Error: " + text, HOT)

    def on_close(self):
        self.worker.stop_evt.set()
        self.root.destroy()


# --------------------------------------------------------------------------------------------------
# Logon task
# --------------------------------------------------------------------------------------------------
def set_startup_task(enable: bool):
    def q(s):
        return "'" + s.replace("'", "''") + "'"
    if enable:
        ps = (f"$a = New-ScheduledTaskAction -Execute {q(pythonw_path())} "
              f"-Argument {q(subprocess.list2cmdline([os.path.abspath(__file__), '--startup']))} "
              f"-WorkingDirectory {q(APP_DIR)}; "
              "$u = \"$env:USERDOMAIN\\$env:USERNAME\"; "
              "$t = New-ScheduledTaskTrigger -AtLogOn -User $u; "
              "$p = New-ScheduledTaskPrincipal -UserId $u -LogonType Interactive -RunLevel Highest; "
              "$s = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries "
              "-ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew; "
              f"Register-ScheduledTask -TaskName {q(TASK_NAME)} -Action $a -Trigger $t -Principal $p "
              "-Settings $s -Force | Out-Null")
    else:
        ps = f"Unregister-ScheduledTask -TaskName {q(TASK_NAME)} -Confirm:$false -ErrorAction SilentlyContinue"
    r = run_hidden(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], timeout=60)
    log(f"startup task {'create' if enable else 'remove'}: rc={r.returncode} {r.stderr.strip()[:300]}")
    return r.returncode == 0, (r.stderr or r.stdout).strip()


# --------------------------------------------------------------------------------------------------
# Entry points
# --------------------------------------------------------------------------------------------------
def headless(fn):
    hw = Hardware()
    hw.open()
    return fn(hw)


def selftest():
    out = {}

    def run(hw):
        out["describe"] = hw.describe()
        out["state"] = hw.state()
        hw.telemetry(True, True)
        time.sleep(1.0)
        out["telemetry"] = hw.telemetry(True, True)
    try:
        headless(run)
    except Exception:
        out["exception"] = traceback.format_exc()
    path = os.path.join(APP_DIR, "selftest.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(out, f, indent=2, default=str)
    print(json.dumps(out, indent=2, default=str))


def main():
    args = sys.argv[1:]
    elevated_only = ("--apply", "--restore")
    if not is_admin() and "--no-elevate" not in args:
        if relaunch_as_admin(args):
            return
        if any(a in args for a in elevated_only):
            print("Administrator rights are required.")
            return
    if "--selftest" in args:
        selftest()
        return
    if "--apply" in args:
        name = args[args.index("--apply") + 1] if args.index("--apply") + 1 < len(args) else ""
        cfg = load_config()
        pr = find_profile(cfg, name)
        if not pr:
            log(f"--apply: no profile named {name!r}")
            return
        msgs = headless(lambda hw: hw.apply_profile(pr))
        cfg["last_profile"] = pr["name"]
        save_config(cfg)
        print(f"Applied {pr['name']}: {msgs or 'ok'}")
        return
    if "--restore" in args:
        print(headless(lambda hw: hw.restore_backup()) or "Restored.")
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    App(root, startup="--startup" in args)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        log("fatal: " + traceback.format_exc())
        raise
