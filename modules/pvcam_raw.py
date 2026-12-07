"""
Low-level ctypes wrapper around pvcam64.dll.

Replaces PyVCAM by calling the PVCAM C library directly, which means it works
with *any* installed PVCAM driver version — no Python-package / DLL mismatch.

C type cheat-sheet (from master.h):
    int16  -> ctypes.c_short   (16-bit signed)
    uns16  -> ctypes.c_ushort  (16-bit unsigned)
    int32  -> ctypes.c_int     (32-bit signed)
    uns32  -> ctypes.c_uint    (32-bit unsigned)
    rs_bool -> ctypes.c_ushort (PVCAM boolean — TRUE=1, FALSE=0)
    void*  -> ctypes.c_void_p  (generic pointer)
"""

import ctypes
import ctypes.wintypes
import logging
import numpy as np
from ctypes import (
    c_short, c_ushort, c_int, c_uint, c_void_p, c_char, c_char_p,
    byref, POINTER, Structure,
)

# ---------------------------------------------------------------------------
# Type aliases — mirrors master.h so you can read PVCAM docs side-by-side
# ---------------------------------------------------------------------------
int16   = c_short       # signed 16-bit
uns16   = c_ushort      # unsigned 16-bit
int32   = c_int         # signed 32-bit
uns32   = c_uint        # unsigned 32-bit
rs_bool = c_ushort      # PVCAM boolean (uns16 under the hood)

# ---------------------------------------------------------------------------
# Constants — generated from pvcam.h via pylablib reference
# ---------------------------------------------------------------------------
CAM_NAME_LEN   = 32
ERROR_MSG_LEN  = 255
PV_OK          = 1
PV_FAIL        = 0

# pl_cam_open() mode
OPEN_EXCLUSIVE = 0

# Exposure modes (pl_exp_setup_cont / pl_exp_setup_seq)
TIMED_MODE = 0

# Circular-buffer mode for pl_exp_setup_cont
CIRC_NONE      = 0
CIRC_OVERWRITE = 1
CIRC_NO_OVERWRITE = 2

# Camera status values returned by pl_exp_check_cont_status
READOUT_NOT_ACTIVE    = 0
EXPOSURE_IN_PROGRESS  = 1
READOUT_IN_PROGRESS   = 2
READOUT_COMPLETE      = 3
FRAME_AVAILABLE       = READOUT_COMPLETE
READOUT_FAILED        = 4

# Abort modes
CCS_NO_CHANGE      = 0
CCS_HALT           = 1
CCS_HALT_CLOSE_SHTR = 2

# Parameter attribute selectors for pl_get_param
ATTR_CURRENT  = 0
ATTR_COUNT    = 1
ATTR_TYPE     = 2
ATTR_MIN      = 3
ATTR_MAX      = 4
ATTR_DEFAULT  = 5
ATTR_INCREMENT = 6
ATTR_ACCESS   = 7
ATTR_AVAIL    = 8

ACC_READ_ONLY  = 1
ACC_READ_WRITE = 2
ACC_WRITE_ONLY = 4

TYPE_INT16   = 1
TYPE_INT32   = 2
TYPE_UNS16   = 6
TYPE_UNS32   = 7
TYPE_ENUM    = 9
TYPE_BOOLEAN = 11

# Helper to build PARAM_* IDs the way pvcam.h does:
#   param_id = (type << 16) | (class_ << 24) | id_
#   but stored as signed int32 in Python
def _param_id(cls, typ, idx):
    v = (cls << 16) | (typ << 24) | idx
    return ctypes.c_int32(v).value      # wrap to signed int32

# --- Commonly used parameters ---
# Sensor geometry
PARAM_SER_SIZE     = _param_id(2, 6, 58)   # sensor width  (uns16)
PARAM_PAR_SIZE     = _param_id(2, 6, 57)   # sensor height (uns16)
PARAM_BIT_DEPTH    = _param_id(2, 1, 511)  # bits per pixel (int16)
PARAM_CHIP_NAME    = _param_id(2, 13, 129) # sensor name   (char*)
PARAM_TEMP         = _param_id(2, 1, 525)  # CCD temp ×100 (int16)

# Exposure
PARAM_EXP_TIME     = _param_id(3, 6, 1)    # exposure time (uns16, ms)
PARAM_EXP_RES      = _param_id(3, 9, 2)    # exposure resolution (enum)
PARAM_EXPOSURE_TIME = _param_id(3, 8, 8)   # 64-bit exposure (uns64)

# Binning
PARAM_BINNING_SER  = _param_id(3, 9, 165)  # serial binning (enum)
PARAM_BINNING_PAR  = _param_id(3, 9, 166)  # parallel binning (enum)

# Readout configuration. Port, then speed, then gain — PVCAM requires that
# order, and a FireWire power cycle clears all three. Acquisition will start
# and still never deliver a frame until they are written again.
PARAM_READOUT_PORT   = _param_id(2, 9, 247)  # enum
PARAM_GAIN_INDEX     = _param_id(2, 1, 512)  # int16
PARAM_SPDTAB_INDEX   = _param_id(2, 1, 513)  # int16
PARAM_PMODE          = _param_id(2, 9, 524)  # sensor clocking mode (enum)
PARAM_FRAME_CAPABLE  = _param_id(2, 11, 509) # supports frame transfer (boolean)
PMODE_NORMAL, PMODE_FT = 0, 1
PARAM_SHTR_OPEN_MODE = _param_id(2, 9, 521)  # enum
PARAM_CLEAR_CYCLES   = _param_id(2, 6, 97)   # uns16
PARAM_CLEAR_MODE     = _param_id(2, 9, 523)  # enum
PARAM_EXPOSURE_MODE  = _param_id(2, 9, 535)  # enum
PARAM_EXP_RES_INDEX  = _param_id(3, 6, 4)    # uns16

EXP_RES_ONE_MILLISEC = 0
CLEAR_PRE_EXPOSURE   = 1
OPEN_PRE_EXPOSURE    = 1

_log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Structures — must match the C struct layout byte-for-byte
# ---------------------------------------------------------------------------
class rgn_type(Structure):
    """Region-of-interest for acquisition.

    In C:
        typedef struct {
            uns16 s1;    // serial (X) start pixel
            uns16 s2;    // serial (X) end pixel
            uns16 sbin;  // serial binning factor
            uns16 p1;    // parallel (Y) start pixel
            uns16 p2;    // parallel (Y) end pixel
            uns16 pbin;  // parallel binning factor
        } rgn_type;
    """
    _fields_ = [
        ("s1",   uns16),
        ("s2",   uns16),
        ("sbin", uns16),
        ("p1",   uns16),
        ("p2",   uns16),
        ("pbin", uns16),
    ]


# ---------------------------------------------------------------------------
# Load the DLL
# ---------------------------------------------------------------------------
_dll = None

def _load_dll():
    global _dll
    if _dll is not None:
        return _dll
    try:
        _dll = ctypes.WinDLL("pvcam64")
    except OSError:
        try:
            _dll = ctypes.WinDLL("pvcam32")
        except OSError:
            raise RuntimeError(
                "Cannot find pvcam64.dll or pvcam32.dll. "
                "Is PVCAM installed?"
            )

    # -- Declare function signatures so ctypes can marshal arguments --
    # Each line reads like: "this C function returns <restype> and takes <argtypes>"

    # rs_bool pl_pvcam_init(void)
    _dll.pl_pvcam_init.restype  = rs_bool
    _dll.pl_pvcam_init.argtypes = []

    # rs_bool pl_pvcam_uninit(void)
    _dll.pl_pvcam_uninit.restype  = rs_bool
    _dll.pl_pvcam_uninit.argtypes = []

    # int16 pl_error_code(void)
    _dll.pl_error_code.restype  = int16
    _dll.pl_error_code.argtypes = []

    # rs_bool pl_error_message(int16 err_code, char* msg)
    _dll.pl_error_message.restype  = rs_bool
    _dll.pl_error_message.argtypes = [int16, c_char_p]

    # rs_bool pl_cam_get_total(int16* totl_cams)
    _dll.pl_cam_get_total.restype  = rs_bool
    _dll.pl_cam_get_total.argtypes = [POINTER(int16)]

    # rs_bool pl_cam_get_name(int16 cam_num, char* camera_name)
    _dll.pl_cam_get_name.restype  = rs_bool
    _dll.pl_cam_get_name.argtypes = [int16, c_char_p]

    # rs_bool pl_cam_open(char* camera_name, int16* hcam, int16 o_mode)
    _dll.pl_cam_open.restype  = rs_bool
    _dll.pl_cam_open.argtypes = [c_char_p, POINTER(int16), int16]

    # rs_bool pl_cam_close(int16 hcam)
    _dll.pl_cam_close.restype  = rs_bool
    _dll.pl_cam_close.argtypes = [int16]

    # rs_bool pl_get_param(int16 hcam, uns32 param_id, int16 param_attribute,
    #                      void* param_value)
    _dll.pl_get_param.restype  = rs_bool
    _dll.pl_get_param.argtypes = [int16, uns32, int16, c_void_p]

    # rs_bool pl_set_param(int16 hcam, uns32 param_id, void* param_value)
    _dll.pl_set_param.restype  = rs_bool
    _dll.pl_set_param.argtypes = [int16, uns32, c_void_p]

    # rs_bool pl_exp_setup_seq(int16 hcam, uns16 exp_total, uns16 rgn_total,
    #     rgn_type* rgn_array, int16 exp_mode, uns32 exposure_time,
    #     uns32* exp_bytes)
    _dll.pl_exp_setup_seq.restype  = rs_bool
    _dll.pl_exp_setup_seq.argtypes = [
        int16, uns16, uns16, POINTER(rgn_type), int16, uns32, POINTER(uns32)
    ]

    # rs_bool pl_exp_start_seq(int16 hcam, void* pixel_stream)
    _dll.pl_exp_start_seq.restype  = rs_bool
    _dll.pl_exp_start_seq.argtypes = [int16, c_void_p]

    _dll.pl_exp_check_status.restype = rs_bool
    _dll.pl_exp_check_status.argtypes = [int16, POINTER(int16), POINTER(uns32)]

    # rs_bool pl_exp_setup_cont(int16 hcam, uns16 rgn_total,
    #     rgn_type* rgn_array, int16 exp_mode, uns32 exposure_time,
    #     uns32* exp_bytes, int16 buffer_mode)
    _dll.pl_exp_setup_cont.restype  = rs_bool
    _dll.pl_exp_setup_cont.argtypes = [
        int16, uns16, POINTER(rgn_type), int16, uns32, POINTER(uns32), int16
    ]

    # rs_bool pl_exp_start_cont(int16 hcam, void* pixel_stream, uns32 size)
    _dll.pl_exp_start_cont.restype  = rs_bool
    _dll.pl_exp_start_cont.argtypes = [int16, c_void_p, uns32]

    # rs_bool pl_exp_check_cont_status(int16 hcam, int16* status,
    #     uns32* bytes_arrived, uns32* buffer_cnt)
    _dll.pl_exp_check_cont_status.restype  = rs_bool
    _dll.pl_exp_check_cont_status.argtypes = [
        int16, POINTER(int16), POINTER(uns32), POINTER(uns32)
    ]

    # rs_bool pl_exp_get_latest_frame(int16 hcam, void** frame)
    _dll.pl_exp_get_latest_frame.restype  = rs_bool
    _dll.pl_exp_get_latest_frame.argtypes = [int16, POINTER(c_void_p)]

    # rs_bool pl_exp_abort(int16 hcam, int16 cam_state)
    _dll.pl_exp_abort.restype  = rs_bool
    _dll.pl_exp_abort.argtypes = [int16, int16]

    # rs_bool pl_exp_finish_seq(int16 hcam, void* pixel_stream, int16 hbuf)
    _dll.pl_exp_finish_seq.restype  = rs_bool
    _dll.pl_exp_finish_seq.argtypes = [int16, c_void_p, int16]

    return _dll


# ---------------------------------------------------------------------------
# Error handling
# ---------------------------------------------------------------------------
def _check(ok, context="PVCAM"):
    """Raise RuntimeError with PVCAM's own error message if a call failed."""
    if ok == PV_OK:
        return
    dll = _load_dll()
    code = dll.pl_error_code()
    msg_buf = ctypes.create_string_buffer(ERROR_MSG_LEN)
    dll.pl_error_message(code, msg_buf)
    raise RuntimeError(f"{context}: [{code}] {msg_buf.value.decode('ascii', errors='replace')}")


# ---------------------------------------------------------------------------
# Public API — Pythonic wrappers around the raw C functions
# ---------------------------------------------------------------------------

def init():
    """Initialize the PVCAM library. Call once at startup."""
    dll = _load_dll()
    _check(dll.pl_pvcam_init(), "pl_pvcam_init")


def uninit():
    """Shut down the PVCAM library."""
    dll = _load_dll()
    _check(dll.pl_pvcam_uninit(), "pl_pvcam_uninit")


def cam_count():
    """Return the number of cameras detected."""
    dll = _load_dll()
    total = int16(0)
    _check(dll.pl_cam_get_total(byref(total)), "pl_cam_get_total")
    return total.value


def cam_name(index=0):
    """Get the name of camera at *index* (e.g. 'PM1394Cam00')."""
    dll = _load_dll()
    name_buf = ctypes.create_string_buffer(CAM_NAME_LEN)
    _check(dll.pl_cam_get_name(int16(index), name_buf), "pl_cam_get_name")
    return name_buf.value.decode("ascii")


def cam_open(name):
    """Open a camera by name. Returns the camera handle (int16)."""
    dll = _load_dll()
    hcam = int16(0)
    _check(
        dll.pl_cam_open(name.encode("ascii"), byref(hcam), int16(OPEN_EXCLUSIVE)),
        "pl_cam_open",
    )
    return hcam.value


def cam_close(hcam):
    """Close a previously opened camera."""
    dll = _load_dll()
    _check(dll.pl_cam_close(int16(hcam)), "pl_cam_close")


# ---------------------------------------------------------------------------
# Parameter access
# ---------------------------------------------------------------------------

def get_param_uns16(hcam, param_id, attr=ATTR_CURRENT):
    dll = _load_dll()
    val = uns16(0)
    _check(
        dll.pl_get_param(int16(hcam), uns32(param_id), int16(attr), byref(val)),
        f"pl_get_param(0x{param_id & 0xFFFFFFFF:08X})",
    )
    return val.value


def get_param_int16(hcam, param_id, attr=ATTR_CURRENT):
    dll = _load_dll()
    val = int16(0)
    _check(
        dll.pl_get_param(int16(hcam), uns32(param_id), int16(attr), byref(val)),
        f"pl_get_param(0x{param_id & 0xFFFFFFFF:08X})",
    )
    return val.value


def get_param_int32(hcam, param_id, attr=ATTR_CURRENT):
    dll = _load_dll()
    val = int32(0)
    _check(
        dll.pl_get_param(int16(hcam), uns32(param_id), int16(attr), byref(val)),
        f"pl_get_param(0x{param_id & 0xFFFFFFFF:08X})",
    )
    return val.value


def get_param_uns32(hcam, param_id, attr=ATTR_CURRENT):
    dll = _load_dll()
    val = uns32(0)
    _check(
        dll.pl_get_param(int16(hcam), uns32(param_id), int16(attr), byref(val)),
        f"pl_get_param(0x{param_id & 0xFFFFFFFF:08X})",
    )
    return val.value


def get_param_str(hcam, param_id, attr=ATTR_CURRENT, buflen=256):
    dll = _load_dll()
    buf = ctypes.create_string_buffer(buflen)
    _check(
        dll.pl_get_param(int16(hcam), uns32(param_id), int16(attr), buf),
        f"pl_get_param(0x{param_id & 0xFFFFFFFF:08X})",
    )
    return buf.value.decode("ascii", errors="replace")


def set_param_uns32(hcam, param_id, value):
    dll = _load_dll()
    val = uns32(value)
    _check(
        dll.pl_set_param(int16(hcam), uns32(param_id), byref(val)),
        f"pl_set_param(0x{param_id & 0xFFFFFFFF:08X})",
    )


def set_param_value(hcam, param_id, value):
    """Write a numeric parameter using the width PVCAM reports for it."""
    dll = _load_dll()
    try:
        typ = get_param_uns16(hcam, param_id, ATTR_TYPE)
    except Exception:
        typ = TYPE_INT32
    if typ == TYPE_INT16:
        buf = int16(value)
    elif typ in (TYPE_UNS16, TYPE_BOOLEAN):
        buf = uns16(value)
    elif typ == TYPE_UNS32:
        buf = uns32(value)
    else:
        # TYPE_ENUM and TYPE_INT32. A wider buffer is safe: PVCAM reads
        # only the width it expects, and little-endian keeps the low bytes.
        buf = int32(value)
    _check(
        dll.pl_set_param(int16(hcam), uns32(param_id), byref(buf)),
        f"pl_set_param(0x{param_id & 0xFFFFFFFF:08X})",
    )


def param_available(hcam, param_id):
    dll = _load_dll()
    avail = rs_bool(0)
    ok = dll.pl_get_param(
        int16(hcam), uns32(param_id), int16(ATTR_AVAIL), byref(avail),
    )
    return ok == PV_OK and bool(avail.value)


def param_writable(hcam, param_id):
    if not param_available(hcam, param_id):
        return False
    try:
        access = get_param_uns16(hcam, param_id, ATTR_ACCESS)
    except Exception:
        return True
    return access in (ACC_READ_WRITE, ACC_WRITE_ONLY)


def _enum_param_value(hcam, param_id, index):
    """Return the enum value at `index`, or None when it cannot be read."""
    dll = _load_dll()
    fn = getattr(dll, "pl_get_enum_param", None)
    length_fn = getattr(dll, "pl_enum_str_length", None)
    if fn is None or length_fn is None:
        return None
    fn.restype = rs_bool
    fn.argtypes = [int16, uns32, uns32, POINTER(int32), c_char_p, uns32]
    value = int32(0)
    try:
        length_fn.restype = rs_bool
        length_fn.argtypes = [int16, uns32, uns32, POINTER(uns32)]
        length = uns32()
        if not length_fn(hcam, param_id, index, byref(length)) or not length.value:
            return None
        label = ctypes.create_string_buffer(length.value)
        ok = fn(
            int16(hcam), uns32(param_id), uns32(index),
            byref(value), label, length,
        )
    except (AttributeError, OSError):
        return None
    if ok != PV_OK:
        return None
    return int(value.value)


def _best_effort_set(hcam, param_id, value):
    try:
        set_param_value(hcam, param_id, value)
        return True
    except Exception:
        return False


def pp_reset(hcam):
    """Reset on-camera post-processing. Returns False if the camera has none."""
    dll = _load_dll()
    fn = getattr(dll, "pl_pp_reset", None)
    if fn is None:
        return False
    fn.restype = rs_bool
    fn.argtypes = [int16]
    try:
        return fn(int16(hcam)) == PV_OK
    except Exception:
        return False


def prime_camera(hcam):
    """Program the sensor clocking mode, then its dependent readout settings."""
    port = None
    speed = None
    gain = None

    if param_writable(hcam, PARAM_PMODE):
        frame_transfer = (param_available(hcam, PARAM_FRAME_CAPABLE)
                          and get_param_uns16(hcam, PARAM_FRAME_CAPABLE))
        set_param_value(hcam, PARAM_PMODE, PMODE_FT if frame_transfer else PMODE_NORMAL)

    if param_writable(hcam, PARAM_READOUT_PORT):
        port = _enum_param_value(hcam, PARAM_READOUT_PORT, 0)
        if port is None:
            port = get_param_int32(hcam, PARAM_READOUT_PORT)
        set_param_value(hcam, PARAM_READOUT_PORT, port)

    if param_writable(hcam, PARAM_SPDTAB_INDEX):
        try:
            speed = get_param_int16(hcam, PARAM_SPDTAB_INDEX, ATTR_DEFAULT)
        except RuntimeError:
            speed = get_param_int16(hcam, PARAM_SPDTAB_INDEX)
        if speed < 0:
            speed = 0
        set_param_value(hcam, PARAM_SPDTAB_INDEX, speed)

    if param_writable(hcam, PARAM_GAIN_INDEX):
        try:
            gain = get_param_int16(hcam, PARAM_GAIN_INDEX, ATTR_DEFAULT)
        except Exception:
            gain = get_param_int16(hcam, PARAM_GAIN_INDEX)
        if not _best_effort_set(hcam, PARAM_GAIN_INDEX, gain):
            if gain != 1 and _best_effort_set(hcam, PARAM_GAIN_INDEX, 1):
                gain = 1
            else:
                set_param_value(hcam, PARAM_GAIN_INDEX, gain)

    exp_ms = False
    if param_writable(hcam, PARAM_EXP_RES_INDEX):
        exp_ms = _best_effort_set(
            hcam, PARAM_EXP_RES_INDEX, EXP_RES_ONE_MILLISEC,
        )
    if not exp_ms and param_writable(hcam, PARAM_EXP_RES):
        exp_ms = _best_effort_set(hcam, PARAM_EXP_RES, EXP_RES_ONE_MILLISEC)

    if param_writable(hcam, PARAM_EXPOSURE_MODE):
        _best_effort_set(hcam, PARAM_EXPOSURE_MODE, TIMED_MODE)

    if param_writable(hcam, PARAM_CLEAR_MODE):
        if not _best_effort_set(hcam, PARAM_CLEAR_MODE, CLEAR_PRE_EXPOSURE):
            try:
                current = get_param_int32(hcam, PARAM_CLEAR_MODE)
            except Exception:
                current = None
            if current is not None:
                _best_effort_set(hcam, PARAM_CLEAR_MODE, current)

    if param_writable(hcam, PARAM_CLEAR_CYCLES):
        try:
            cycles = get_param_uns16(hcam, PARAM_CLEAR_CYCLES)
        except Exception:
            cycles = 2
        if cycles < 1:
            cycles = 2
        _best_effort_set(hcam, PARAM_CLEAR_CYCLES, cycles)

    if param_writable(hcam, PARAM_SHTR_OPEN_MODE):
        _best_effort_set(hcam, PARAM_SHTR_OPEN_MODE, OPEN_PRE_EXPOSURE)

    try:
        pp_reset(hcam)
    except Exception:
        pass

    _log.info(
        "PVCAM readout latched: port=%s speed=%s gain=%s exposure_ms=%s",
        port, speed, gain, exp_ms,
    )


# ---------------------------------------------------------------------------
# Convenience: sensor info
# ---------------------------------------------------------------------------

def sensor_size(hcam):
    """Return (width, height) of the full sensor in pixels."""
    w = get_param_uns16(hcam, PARAM_SER_SIZE)
    h = get_param_uns16(hcam, PARAM_PAR_SIZE)
    return (w, h)


def bit_depth(hcam):
    return get_param_int16(hcam, PARAM_BIT_DEPTH)


def chip_name(hcam):
    return get_param_str(hcam, PARAM_CHIP_NAME)


def sensor_temp_c(hcam):
    """CCD temperature in °C (PVCAM reports hundredths of a degree)."""
    raw = get_param_int16(hcam, PARAM_TEMP)
    return raw / 100.0


# ---------------------------------------------------------------------------
# Acquisition helpers
# ---------------------------------------------------------------------------

def make_region(hcam, binning=1):
    """Build a full-sensor rgn_type with the given binning."""
    w, h = sensor_size(hcam)
    r = rgn_type()
    r.s1   = 0
    r.s2   = w - 1
    r.sbin = binning
    r.p1   = 0
    r.p2   = h - 1
    r.pbin = binning
    return r


def setup_cont(hcam, exposure_ms, binning=1, circ_mode=CIRC_OVERWRITE):
    """Set up continuous (live) acquisition. Returns frame_size in bytes."""
    abort_quiet(hcam)
    dll = _load_dll()
    region = make_region(hcam, binning)
    frame_bytes = uns32(0)
    _check(
        dll.pl_exp_setup_cont(
            int16(hcam),
            uns16(1),                  # 1 region
            byref(region),
            int16(TIMED_MODE),
            uns32(exposure_ms),
            byref(frame_bytes),
            int16(circ_mode),
        ),
        "pl_exp_setup_cont",
    )
    return frame_bytes.value


def start_cont(hcam, buffer, buffer_size):
    """Start continuous acquisition into *buffer* (a ctypes array)."""
    dll = _load_dll()
    _check(
        dll.pl_exp_start_cont(
            int16(hcam),
            ctypes.cast(buffer, c_void_p),
            uns32(buffer_size),
        ),
        "pl_exp_start_cont",
    )


def check_cont_status(hcam):
    """Poll continuous acquisition status. Returns (status, bytes_arrived, buf_cnt)."""
    dll = _load_dll()
    status = int16(0)
    arrived = uns32(0)
    buf_cnt = uns32(0)
    _check(
        dll.pl_exp_check_cont_status(
            int16(hcam), byref(status), byref(arrived), byref(buf_cnt),
        ),
        "pl_exp_check_cont_status",
    )
    return status.value, arrived.value, buf_cnt.value


def get_latest_frame(hcam):
    """Return a ctypes void pointer to the latest frame data."""
    dll = _load_dll()
    frame_ptr = c_void_p(0)
    _check(
        dll.pl_exp_get_latest_frame(int16(hcam), byref(frame_ptr)),
        "pl_exp_get_latest_frame",
    )
    if not frame_ptr.value:
        raise RuntimeError("PVCAM returned an empty frame pointer")
    return frame_ptr


def abort(hcam, mode=CCS_HALT):
    """Abort acquisition."""
    dll = _load_dll()
    _check(dll.pl_exp_abort(int16(hcam), int16(mode)), "pl_exp_abort")


def abort_quiet(hcam):
    """Stop any acquisition left running. A camera that is already idle is fine."""
    try:
        abort(hcam)
    except Exception:
        pass


def finish_seq(hcam, buffer):
    """Finish a sequence acquisition."""
    dll = _load_dll()
    _check(
        dll.pl_exp_finish_seq(int16(hcam), ctypes.cast(buffer, c_void_p), int16(0)),
        "pl_exp_finish_seq",
    )


# ---------------------------------------------------------------------------
# Single-frame (sequence) acquisition
# ---------------------------------------------------------------------------

def setup_seq(hcam, exposure_ms, binning=1):
    """Set up a single-frame sequence. Returns frame_size in bytes."""
    abort_quiet(hcam)
    dll = _load_dll()
    region = make_region(hcam, binning)
    frame_bytes = uns32(0)
    _check(
        dll.pl_exp_setup_seq(
            int16(hcam),
            uns16(1),                  # 1 exposure
            uns16(1),                  # 1 region
            byref(region),
            int16(TIMED_MODE),
            uns32(exposure_ms),
            byref(frame_bytes),
        ),
        "pl_exp_setup_seq",
    )
    return frame_bytes.value


def start_seq(hcam, buffer):
    """Start a single-frame sequence into *buffer*."""
    dll = _load_dll()
    _check(
        dll.pl_exp_start_seq(int16(hcam), ctypes.cast(buffer, c_void_p)),
        "pl_exp_start_seq",
    )


def prime_with_sequence(hcam, exposure_ms, binning, timeout_s=3):
    """Run one finite timed acquisition before retrying continuous readout."""
    import time
    size = setup_seq(hcam, exposure_ms, binning)
    if not size:
        raise RuntimeError("PVCAM returned an empty sequence buffer size")
    buf = ctypes.create_string_buffer(size)
    status, arrived = int16(), uns32()
    dll = _load_dll()
    try:
        start_seq(hcam, buf)
        deadline = time.monotonic() + timeout_s
        while time.monotonic() < deadline:
            _check(dll.pl_exp_check_status(int16(hcam), byref(status), byref(arrived)),
                   "pl_exp_check_status")
            if frame_available(status.value):
                finish_seq(hcam, buf)
                return
            time.sleep(0.002)
        raise TimeoutError(f"PVCAM sequence timed out (status={status.value})")
    except Exception:
        abort_quiet(hcam)
        raise


# ---------------------------------------------------------------------------
# High-level: frame as numpy array
# ---------------------------------------------------------------------------

def frame_to_numpy(frame_ptr, width, height, binning=1):
    """Interpret a raw frame pointer as a 2-D numpy uint16 array.

    The DLL owns the memory — we copy immediately so it's safe to use
    after the next frame arrives.
    """
    bw = width // binning
    bh = height // binning
    n_pixels = bw * bh
    arr_type = (uns16 * n_pixels)
    raw = ctypes.cast(frame_ptr, POINTER(arr_type)).contents
    return np.ctypeslib.as_array(raw).reshape(bh, bw).copy()


def frame_available(status):
    """PVCAM statuses are enum values, not a progress counter."""
    if status == READOUT_FAILED:
        raise RuntimeError("PVCAM reported READOUT_FAILED")
    return status == FRAME_AVAILABLE


def poll_frame_numpy(hcam, width, height, binning=1, timeout_s=5.0):
    """Poll until a frame is ready, return it as a numpy array.

    Uses continuous-mode status polling (the reliable path for FireWire cameras).
    """
    import time
    deadline = time.monotonic() + timeout_s
    status = arrived = count = None
    while time.monotonic() < deadline:
        status, arrived, count = check_cont_status(hcam)
        if frame_available(status):
            ptr = get_latest_frame(hcam)
            return frame_to_numpy(ptr, width, height, binning)
        time.sleep(0.002)
    raise TimeoutError(f"No PVCAM frame within {timeout_s:g}s "
                       f"(status={status}, bytes={arrived}, buffers={count})")
