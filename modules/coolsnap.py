"""
CoolSNAP EZ camera module — direct control via pvcam64.dll (ctypes).

Uses a custom ctypes wrapper (pvcam_raw.py) that calls the PVCAM C library
directly, bypassing PyVCAM entirely. This avoids DLL-version mismatches
between the Python package and the installed PVCAM driver.

Provides:
  - Live view (WebSocket binary JPEG stream)
  - Snap (single frame capture + save)
  - Video recording (N frames to .tif)
  - Time-lapse (frames at an interval, saved as .tif stack)
  - Exposure time control (ms)
  - Binning (1x1, 2x2, 4x4, 8x8)
"""

from modules._api import expose, push_event
from modules import pvcam_raw as pvc
from modules.image_levels import estimate_display_levels, smooth_display_levels
import logging
import threading
import numpy as np
import base64
import io
import json
import os
import shutil
import subprocess
import time
from collections import OrderedDict
from datetime import datetime
import tifffile

_HAS_CV2 = True
try:
    import cv2
except ImportError:
    _HAS_CV2 = False


_HAS_PIL = True
try:
    from PIL import Image as _PILImage
except ImportError:
    _HAS_PIL = False

# ── Module state ─────────────────────────────────────────────────────────────

_lock = threading.Lock()
_hcam = None              # camera handle (int16) from pvcam_raw.cam_open()
_pvc_initialized = False
_verified_camera_name = None  # PVCAM name once verified to deliver frames
_needs_cold_recovery = False  # True on warm reconnect until first frame arrives
_last_connect_timing = {}
_sensor_w = 0             # full sensor width
_sensor_h = 0             # full sensor height
_bit_depth = 0
_cam_name_str = ""

_exposure_ms = 20
_binning = (1, 1)

_live_thread = None
_live_stop = threading.Event()
_mosaic_cancel = threading.Event()
_MOSAIC_SETTLE_S = 0.2
_live_fps = 0.0
_live_exposure_changed = threading.Event()

_capture_thread = None
_capture_stop = threading.Event()

_save_dir = os.path.join(os.path.dirname(__file__), "..", "captures")
_base_save_dir = _save_dir

_experiment_json_path = None
_experiment_meta = None
_experiment_lock = threading.Lock()

_frame_lock = threading.Lock()
_latest_jpeg = None          # raw JPEG bytes for WebSocket stream
_frame_event = threading.Event()
_raw_frame_condition = threading.Condition()
_latest_raw_frame = None
_latest_raw_frame_seq = 0

# One unsaved full-resolution snap retained while the preview confirmation
# dialog is open. The browser receives only a JPEG preview; saving writes this
# original uint16 frame as TIFF.
_pending_snap_lock = threading.Lock()
_pending_snap_frame = None
_pending_snap_scale = None

# Viewer TIFF sources. Entries are invalidated when either the file size or
# mtime changes. Pixel data is opened lazily so capture listings only read TIFF
# headers, and the selected frame is copied before releasing the lock so an
# evicted memmap cannot be closed while another request is using it.
_TIFF_CACHE_MAX_ENTRIES = 4
_tiff_cache = OrderedDict()
_tiff_cache_lock = threading.RLock()

# Circular buffer for continuous acquisition — kept alive while live view runs
_circ_buf = None
_circ_buf_size = 0

# Display range / auto-brightness
# Modes: "auto" = continuous EMA-smoothed percentile stretch (default)
#         "locked" = frozen min/max from last auto-adjust
_disp_mode = "auto"
_disp_vmin = 0.0
_disp_vmax = 65535.0
_disp_gamma = 1.0         # gamma correction: >1 darkens midtones, <1 brightens
_disp_brightness = 0      # -100 to 100, applied as offset after stretch
_disp_contrast = 0        # -100 to 100, applied as gain after stretch
_disp_levels_initialized = False

_gamma_lut = None          # cached uint8 LUT for current gamma value
_gamma_lut_val = None      # gamma value the LUT was built for
_gamma_lut_lock = threading.Lock()

# Pseudo-color: None = grayscale, or (R, G, B) tuple for tinting
_pseudo_color = None
_USE_GLOBAL_PSEUDO_COLOR = object()
_PSEUDO_COLOR_MAP = {
    "none":    None,
    "blue":    (0, 0, 255),
    "green":   (0, 255, 0),
    "red":     (255, 0, 0),
    "cyan":    (0, 255, 255),
    "magenta": (255, 0, 255),
    "yellow":  (255, 255, 0),
}
_pseudo_color_name = "none"

_FILTER_POS_COLOR = {
    1: "none",      # DIA (brightfield)
    2: "blue",      # DAPI
    3: "green",     # GFP
    4: "red",       # TxRed
}

# CoolSNAP EZ pixel pitch. Magnification names the turret positions. mm/px is
# stored only after a stage-micrometer calibration for that objective.
_SCALE_CONFIG_KEY = "coolsnap_scale"
_OBJECTIVE_MAGNIFICATIONS = {
    1: 2.0,
    2: 4.0,
    3: 4.0,
    4: 10.0,
    5: 20.0,
    6: 40.0,
}
_CAMERA_PIXEL_PITCH_UM = 6.45


class CamError(Exception):
    """Raised when a camera operation fails."""


_log = logging.getLogger(__name__)


# ── Helpers ──────────────────────────────────────────────────────────────────

_LIVE_PREVIEW_DIM = 800


class _TiffCacheEntry:
    def __init__(self, signature, shape, axes):
        self.signature = signature
        self.shape = tuple(shape)
        self.axes = (axes or "").upper()
        self.array = None


class _UnsupportedTiffShape(ValueError):
    def __init__(self, shape):
        self.shape = tuple(shape)
        super().__init__(f"Unsupported TIFF shape: {self.shape}")


def _close_tiff_array(array):
    """Close a cached numpy memmap, if the array owns one."""
    seen = set()
    current = array
    while current is not None and id(current) not in seen:
        seen.add(id(current))
        mmap = getattr(current, "_mmap", None)
        if mmap is not None:
            try:
                mmap.close()
            except Exception:
                pass
            return
        current = getattr(current, "base", None)


def _discard_tiff_entry(entry):
    if entry.array is not None:
        _close_tiff_array(entry.array)
        entry.array = None


def _clear_tiff_cache():
    """Clear cached TIFF metadata and close any mapped files."""
    with _tiff_cache_lock:
        entries = list(_tiff_cache.values())
        _tiff_cache.clear()
        for entry in entries:
            _discard_tiff_entry(entry)


def _tiff_signature(path):
    stat = os.stat(path)
    return stat.st_mtime_ns, stat.st_size


def _read_tiff_metadata(path):
    """Read the primary TIFF series shape/axes without decoding pixels."""
    with tifffile.TiffFile(path) as tif:
        series = tif.series[0]
        return tuple(int(d) for d in series.shape), getattr(series, "axes", "")


def _get_tiff_entry(path, load_array=False):
    """Return an mtime/size-validated cached TIFF entry."""
    cache_path = os.path.normcase(os.path.abspath(path))
    signature = _tiff_signature(cache_path)
    with _tiff_cache_lock:
        entry = _tiff_cache.get(cache_path)
        if entry is not None and entry.signature != signature:
            _tiff_cache.pop(cache_path)
            _discard_tiff_entry(entry)
            entry = None

        if entry is None:
            shape, axes = _read_tiff_metadata(cache_path)
            entry = _TiffCacheEntry(signature, shape, axes)
            _tiff_cache[cache_path] = entry
        else:
            _tiff_cache.move_to_end(cache_path)

        if load_array and entry.array is None:
            try:
                entry.array = tifffile.memmap(cache_path, mode="r")
            except Exception:
                # Compressed, tiled, or otherwise non-mappable TIFF layouts
                # still benefit from avoiding a decode on every frame request.
                entry.array = tifffile.imread(cache_path)
            entry.shape = tuple(int(d) for d in entry.array.shape)

        while len(_tiff_cache) > _TIFF_CACHE_MAX_ENTRIES:
            _, evicted = _tiff_cache.popitem(last=False)
            _discard_tiff_entry(evicted)
        return entry


def _get_tiff_frame(path, frame_idx=0):
    """Return (detached frame, selected index, frame count, full shape)."""
    with _tiff_cache_lock:
        entry = _get_tiff_entry(path, load_array=True)
        array = entry.array
        shape = entry.shape

        # Recorded camera files are either one grayscale frame or a grayscale
        # frame stack. Preserve the existing API contract that every 3-D TIFF
        # is indexed on its first axis; color TIFF support would also require
        # coordinated changes to auto-adjust and export.
        if len(shape) == 2:
            selected_idx = 0
            n_frames = 1
            frame = array
        elif len(shape) == 3:
            n_frames = int(shape[0])
            selected_idx = max(0, min(int(frame_idx), n_frames - 1))
            frame = array[selected_idx]
        else:
            raise _UnsupportedTiffShape(shape)

        # Detach one frame from the source before it can be evicted/closed.
        return np.array(frame, copy=True), selected_idx, n_frames, shape


def _auto_range(frame):
    """Estimate robust display levels without changing the raw frame."""
    return estimate_display_levels(frame, max_samples=50_000)


def _reset_auto_level_state():
    """Make continuous auto-level tracking initialize from the next frame."""
    global _disp_levels_initialized
    _disp_levels_initialized = False


def _get_gamma_lut(gamma):
    """Return a uint8[256] lookup table for the given gamma value."""
    global _gamma_lut, _gamma_lut_val
    with _gamma_lut_lock:
        if _gamma_lut_val == gamma and _gamma_lut is not None:
            return _gamma_lut
        lut = np.arange(256, dtype=np.float32) / 255.0
        lut = np.power(lut, gamma)
        _gamma_lut = (lut * 255).astype(np.uint8)
        _gamma_lut_val = gamma
        return _gamma_lut


def _normalize_u8(frame, max_dim=_LIVE_PREVIEW_DIM):
    """Downsample + contrast-stretch + gamma-correct a uint16 sensor frame to uint8.

    In 'auto' mode, uses EMA-smoothed percentiles to reduce flicker.
    In 'locked' mode, uses the frozen _disp_vmin/_disp_vmax values.
    Gamma correction (>1 darkens midtones) is applied via a fast uint8 LUT.
    """
    global _disp_vmin, _disp_vmax, _disp_levels_initialized

    h, w = frame.shape
    scale = max(1, max(h, w) // max_dim) if max_dim else 1
    small = frame[::scale, ::scale] if scale > 1 else frame

    if _disp_mode == "auto":
        lo, hi = _auto_range(small)
        if not _disp_levels_initialized:
            _disp_vmin, _disp_vmax = lo, hi
            _disp_levels_initialized = True
        else:
            _disp_vmin, _disp_vmax = smooth_display_levels(
                (_disp_vmin, _disp_vmax), (lo, hi)
            )

    vmin, vmax = _disp_vmin, _disp_vmax
    if vmax <= vmin:
        vmax = vmin + 1

    u8 = np.clip((small.astype(np.float32) - vmin) / (vmax - vmin) * 255,
                  0, 255).astype(np.uint8)

    gamma = _disp_gamma
    if gamma != 1.0:
        u8 = _get_gamma_lut(gamma)[u8]

    b, c = _disp_brightness, _disp_contrast
    if b != 0 or c != 0:
        gain = 1.0 + c / 100.0
        offset = b * 2.55
        u8 = np.clip(u8.astype(np.float32) * gain + offset, 0, 255).astype(np.uint8)

    pc = _pseudo_color
    if pc is not None:
        r, g, b = pc
        rgb = np.zeros((*u8.shape, 3), dtype=np.uint8)
        if r: rgb[:, :, 0] = (u8.astype(np.uint16) * r // 255).astype(np.uint8)
        if g: rgb[:, :, 1] = (u8.astype(np.uint16) * g // 255).astype(np.uint8)
        if b: rgb[:, :, 2] = (u8.astype(np.uint16) * b // 255).astype(np.uint8)
        return rgb

    return u8


def _frame_to_jpeg_bytes(frame, quality=80, max_dim=_LIVE_PREVIEW_DIM):
    """Convert a 2-D uint16 numpy array to raw JPEG bytes.

    Returns grayscale or RGB JPEG depending on pseudo-color setting.
    Uses cv2.imencode (libjpeg-turbo, ~3ms) with Pillow fallback (~12ms).
    """
    normed = _normalize_u8(frame, max_dim)

    if _HAS_CV2:
        if normed.ndim == 3:
            normed = cv2.cvtColor(normed, cv2.COLOR_RGB2BGR)
        ok, buf = cv2.imencode(".jpg", normed,
                               [cv2.IMWRITE_JPEG_QUALITY, quality])
        if ok:
            return buf.tobytes()

    if _HAS_PIL:
        pil_mode = "RGB" if normed.ndim == 3 else "L"
        img = _PILImage.fromarray(normed, mode=pil_mode)
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=quality)
        return buf.getvalue()

    raise CamError("No JPEG encoder available (install opencv-python or Pillow)")


def _frame_to_base64(frame, quality=85, max_dim=800):
    """Convert a 2-D uint16 numpy array to base64 JPEG for snap responses."""
    return base64.b64encode(_frame_to_jpeg_bytes(frame, quality, max_dim)).decode("ascii")


def _ensure_save_dir():
    os.makedirs(_save_dir, exist_ok=True)


def _timestamp():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _next_name(prefix, ext=".tif", directory=None):
    """Return the next sequential filename like 'video_1.tif', 'video_2.tif', etc."""
    d = directory or _save_dir
    existing = set()
    if os.path.isdir(d):
        for f in os.listdir(d):
            if f.startswith(prefix + "_") and f.endswith(ext):
                stem = f[len(prefix) + 1 : -len(ext)]
                if stem.isdigit():
                    existing.add(int(stem))
    n = 1
    while n in existing:
        n += 1
    return f"{prefix}_{n}{ext}"


def _safe(fn):
    """Call fn(), return result or None on any error/timeout."""
    try:
        return fn()
    except Exception:
        return None


def _gather_system_state():
    """Snapshot all hardware state. Returns None for anything disconnected."""
    state = {}

    # Camera
    state["camera"] = {
        "connected": _hcam is not None,
        "name": _cam_name_str if _hcam else None,
        "sensor": [_sensor_w, _sensor_h] if _hcam else None,
        "bit_depth": _bit_depth if _hcam else None,
        "exposure_ms": _exposure_ms,
        "binning": _binning[0],
        "pseudo_color": _pseudo_color_name,
        "display_mode": _disp_mode,
        "display_range": [round(_disp_vmin), round(_disp_vmax)],
        "gamma": _disp_gamma,
    }

    # Microscope
    try:
        import modules.nikon_ti as ti
        if ti.is_connected():
            state["microscope"] = {
                "connected": True,
                "objective": _safe(ti.nosepiece_get_position),
                "filter": _safe(ti.filter_get_position),
                "shutter": _safe(ti.shutter_get_state),
                "lamp": _safe(ti.dia_lamp_get_state),
                "z_nm": _safe(ti.z_get_position),
                "xy_nm": _safe(ti.xy_get_position),
                "pfs": _safe(ti.pfs_get_status),
            }
        else:
            state["microscope"] = {"connected": False}
    except Exception:
        state["microscope"] = None

    # Intensilight
    try:
        import modules.intensilight as il
        if il.is_connected():
            state["intensilight"] = _safe(il.get_state)
        else:
            state["intensilight"] = {"connected": False}
    except Exception:
        state["intensilight"] = None

    # Cavro pumps (read in-memory attrs only — no serial I/O)
    try:
        import modules.cavro as cavro
        pumps = []
        for i in range(cavro.NUM_CAVRO):
            p = cavro.get_pump(i)
            if p is not None:
                pumps.append({
                    "index": i,
                    "address": getattr(p, "address", None),
                    "syringe_ml": getattr(p, "syringe_volume_ml", None),
                    "continuous_running": (
                        cavro._cont_threads[i] is not None
                        and cavro._cont_threads[i].is_alive()),
                    "coordinated_running": (
                        cavro._coord_thread is not None
                        and cavro._coord_thread.is_alive()
                        and i in cavro._coord_pump_idxs),
                })
            else:
                pumps.append(None)
        state["cavro"] = {
            "connected": cavro._serial is not None,
            "pumps": pumps,
        }
    except Exception:
        state["cavro"] = None

    return state


def _save_experiment_json():
    """Write the in-memory experiment metadata to experiment.json."""
    if _experiment_json_path is None or _experiment_meta is None:
        return
    try:
        with open(_experiment_json_path, "w") as f:
            json.dump(_experiment_meta, f, indent=2, default=str)
    except Exception:
        pass


def _objective_scale_1x(calibration):
    """Return ``(µm/px, mm/px)`` owned by one objective at 1×1 binning."""
    if not isinstance(calibration, dict):
        return None
    if "mm_per_pixel_1x" in calibration:
        try:
            mm = float(calibration["mm_per_pixel_1x"])
        except (TypeError, ValueError):
            mm = None
        if mm is not None and np.isfinite(mm) and mm > 0:
            return mm * 1000.0, mm
    try:
        um = float(calibration.get("um_per_pixel_1x"))
    except (TypeError, ValueError):
        return None
    if np.isfinite(um) and um > 0:
        return um, um / 1000.0
    return None


def _sync_objective_scale(objective, saved=None):
    """Keep an objective's µm/px and mm/px on the same 1×1 value.

    A saved mm/px wins. Older configs that only stored µm/px are converted.
    Nominal defaults are left alone when the saved record has neither.
    """
    saved = saved if isinstance(saved, dict) else {}
    if "mm_per_pixel_1x" in saved:
        scale = _objective_scale_1x({"mm_per_pixel_1x": saved["mm_per_pixel_1x"]})
    elif "um_per_pixel_1x" in saved:
        scale = _objective_scale_1x({"um_per_pixel_1x": saved["um_per_pixel_1x"]})
    else:
        scale = _objective_scale_1x(objective)
    if scale is None:
        return objective
    um, mm = scale
    objective["um_per_pixel_1x"] = um
    objective["mm_per_pixel_1x"] = mm
    return objective


def _default_scale_config():
    return {
        "camera": "CoolSNAP EZ",
        "pixel_pitch_um": _CAMERA_PIXEL_PITCH_UM,
        "objectives": {
            str(pos): {
                "magnification": mag,
                "calibrated": False,
            }
            for pos, mag in _OBJECTIVE_MAGNIFICATIONS.items()
        },
    }


def _get_scale_config():
    """Return per-objective calibration. Uncalibrated objectives have no mm/px."""
    defaults = _default_scale_config()
    try:
        from modules import config as app_config
        saved = app_config.load(_SCALE_CONFIG_KEY)
    except Exception:
        saved = None
    if not isinstance(saved, dict):
        return defaults
    saved_objectives = saved.get("objectives")
    if isinstance(saved_objectives, dict):
        for pos, value in saved_objectives.items():
            if pos not in defaults["objectives"] or not isinstance(value, dict):
                continue
            if not value.get("calibrated"):
                continue
            defaults["objectives"][pos].update(value)
            _sync_objective_scale(defaults["objectives"][pos], value)
            defaults["objectives"][pos]["calibrated"] = True
    return defaults


def mosaic_step_nm(sensor_pixels, um_per_pixel_1x, overlap):
    """Stage step between adjacent mosaic tiles, in nanometers.

    The sample-plane field of view is ``sensor_pixels * um_per_pixel_1x``.
    Binning cancels out of that product. ``overlap`` is the fraction of the
    field shared with the next tile, so 0 steps by a full field and 0.1
    keeps a 10% overlap.
    """
    pixels = float(sensor_pixels)
    um_per_pixel = float(um_per_pixel_1x)
    shared = float(overlap)
    if not (pixels > 0) or not (um_per_pixel > 0):
        raise ValueError("Sensor size and µm/pixel must be positive")
    if not (0 <= shared < 1):
        raise ValueError("Overlap must be from 0 up to, but not including, 1")
    fov_um = pixels * um_per_pixel
    return int(round(fov_um * (1.0 - shared) * 1000.0))


def _mosaic_axis_offset(index, count):
    """Tile-center offset along one axis, in units of the mosaic step.

    Odd sizes put a tile on the current field (0). Even sizes put the
    corner of the four middle tiles on the current field (±0.5, ±1.5, …).
    """
    value = index - (count - 1) / 2.0
    if value == int(value):
        return int(value)
    return value


def mosaic_tile_offsets(cols=3, rows=3):
    """Serpentine ``(col, row)`` offsets centered on the current field.

    ``+col`` is stage +X (jog right) and ``+row`` is stage +Y (jog up).
    The grid starts at the upper-left tile and snakes across each row.
    """
    cols = int(cols)
    rows = int(rows)
    if cols < 1 or rows < 1:
        raise ValueError("Mosaic size must be at least 1×1")
    tiles = []
    for r in range(rows):
        row = _mosaic_axis_offset(rows - 1 - r, rows)
        col_order = range(cols) if r % 2 == 0 else range(cols - 1, -1, -1)
        for c in col_order:
            tiles.append((_mosaic_axis_offset(c, cols), row))
    return tiles


# This CoolSNAP is mirrored vs the stage: jogging right (+col) brings
# new sample in from the left of the frame, jogging up (+row) from the bottom.
_MOSAIC_SIGN_X = -1
_MOSAIC_SIGN_Y = 1
# Overlap registration may nudge a tile, but not far enough to swap neighbors.
_MOSAIC_MAX_SHIFT_PX = 12
_MOSAIC_SHIFT_MIN_PEAK = 0.12


def _mosaic_step_px(pixels, step_nm, frame_nm):
    step = float(step_nm or 0)
    full = float(frame_nm or 0)
    if pixels <= 0 or step <= 0 or full <= 0:
        return int(pixels)
    return max(1, min(int(pixels), int(round(pixels * step / full))))


def _mosaic_grid_positions(cols, rows, step_x, step_y):
    xs = [float(c) * _MOSAIC_SIGN_X * step_x for c in cols]
    ys = [float(r) * _MOSAIC_SIGN_Y * step_y for r in rows]
    min_x, min_y = min(xs), min(ys)
    return [(int(round(y - min_y)), int(round(x - min_x))) for y, x in zip(ys, xs)]


def _mosaic_neighbors(cols, rows):
    pairs = []
    for i, (ci, ri) in enumerate(zip(cols, rows)):
        for j, (cj, rj) in enumerate(zip(cols, rows)):
            if j <= i:
                continue
            if abs(ri - rj) < 1e-6 and abs(abs(ci - cj) - 1) < 1e-6:
                pairs.append((i, j))
            elif abs(ci - cj) < 1e-6 and abs(abs(ri - rj) - 1) < 1e-6:
                pairs.append((i, j))
    return pairs


def _mosaic_overlap_patches(img_a, pos_a, img_b, pos_b):
    ha, wa = img_a.shape
    hb, wb = img_b.shape
    ya, xa = pos_a
    yb, xb = pos_b
    y0, x0 = max(ya, yb), max(xa, xb)
    y1, x1 = min(ya + ha, yb + hb), min(xa + wa, xb + wb)
    if y1 - y0 < 16 or x1 - x0 < 16:
        return None
    return (
        img_a[y0 - ya:y1 - ya, x0 - xa:x1 - xa],
        img_b[y0 - yb:y1 - yb, x0 - xb:x1 - xb],
    )


def _box_highpass(img):
    img = np.asarray(img, dtype=np.float64)
    h, w = img.shape
    k = max(3, min(h, w) // 5)
    if k % 2 == 0:
        k += 1
    if k >= min(h, w):
        return img - float(img.mean())
    pad = k // 2
    padded = np.pad(img, pad, mode="edge")
    csum = np.pad(np.cumsum(np.cumsum(padded, 0), 1), ((1, 0), (1, 0)))
    blur = (
        csum[k:k + h, k:k + w]
        - csum[:h, k:k + w]
        - csum[k:k + h, :w]
        + csum[:h, :w]
    ) / (k * k)
    return img - blur


def _ncc(a, b):
    a = a - float(a.mean())
    b = b - float(b.mean())
    denom = np.sqrt(np.sum(a * a) * np.sum(b * b))
    if not np.isfinite(denom) or denom < 1e-6:
        return 0.0
    return float(np.sum(a * b) / denom)


def _phase_shift_limited(a, b, limit):
    """Return ``(dy, dx, score)`` so ``b`` is ``a`` rolled by that shift.

    Only shifts inside ``±limit`` pixels are considered, and only when that
    shift matches the overlap better than leaving it on the grid.
    """
    a = np.asarray(a, dtype=np.float64)
    b = np.asarray(b, dtype=np.float64)
    if a.shape != b.shape:
        return None
    limit = int(limit)
    if min(a.shape) < 16 or limit < 1:
        return None
    factor = 2 if max(a.shape) > 400 else 1
    if limit // factor < 2:
        factor = 1
    if factor > 1:
        a = a[::factor, ::factor]
        b = b[::factor, ::factor]
        limit = max(1, limit // factor)
    a = _box_highpass(a)
    b = _box_highpass(b)
    h, w = a.shape
    limit = min(limit, (min(h, w) - 8) // 2)
    if limit < 1:
        return None
    ref = a[limit:-limit, limit:-limit]
    zero = _ncc(ref, b[limit:-limit, limit:-limit])
    best = zero
    iy = ix = 0
    step = 1 if limit <= 12 else 2
    for dy in range(-limit, limit + 1, step):
        for dx in range(-limit, limit + 1, step):
            score = _ncc(
                ref,
                b[limit + dy:limit + dy + ref.shape[0],
                  limit + dx:limit + dx + ref.shape[1]],
            )
            if score > best:
                best = score
                iy, ix = dy, dx
    on_edge = abs(iy) >= limit or abs(ix) >= limit
    if on_edge or best < zero + 0.08 or best < _MOSAIC_SHIFT_MIN_PEAK:
        return None
    return iy * factor, ix * factor, best


def _mosaic_refine_positions(frames, cols, rows, guess, limit):
    """Nudge grid positions using overlap matches inside ``±limit`` pixels."""
    n = len(frames)
    if n < 2:
        return list(guess)
    constraints = []
    for i, j in _mosaic_neighbors(cols, rows):
        patches = _mosaic_overlap_patches(frames[i], guess[i], frames[j], guess[j])
        if patches is None:
            continue
        measured = _phase_shift_limited(patches[0], patches[1], limit)
        if measured is None:
            continue
        dy, dx, peak = measured
        if peak < _MOSAIC_SHIFT_MIN_PEAK:
            continue
        yi, xi = guess[i]
        yj, xj = guess[j]
        constraints.append((i, j, (yj - yi) - dy, (xj - xi) - dx, peak))
    if not constraints:
        return list(guess)

    origin = 0
    idx = [k for k in range(n) if k != origin]
    imap = {k: t for t, k in enumerate(idx)}
    m = len(idx)
    rows_m = []
    by = []
    bx = []

    def _add(i, j, dy, dx, weight):
        row = np.zeros(m)
        if i != origin:
            row[imap[i]] -= weight
        if j != origin:
            row[imap[j]] += weight
        rows_m.append(row)
        by.append(weight * dy)
        bx.append(weight * dx)

    gy0, gx0 = guess[origin]
    for k in idx:
        gy, gx = guess[k]
        _add(origin, k, gy - gy0, gx - gx0, 1.0)
    for i, j, dy, dx, peak in constraints:
        _add(i, j, dy, dx, 8.0 * float(peak))
    A = np.vstack(rows_m)
    yhat = np.linalg.lstsq(A, np.asarray(by, dtype=np.float64), rcond=None)[0]
    xhat = np.linalg.lstsq(A, np.asarray(bx, dtype=np.float64), rcond=None)[0]
    solved = [(0, 0)] * n
    solved[origin] = guess[origin]
    for k, t in imap.items():
        solved[k] = (int(round(gy0 + yhat[t])), int(round(gx0 + xhat[t])))
    clamped = []
    for (y, x), (gy, gx) in zip(solved, guess):
        y = int(gy + max(-limit, min(limit, y - gy)))
        x = int(gx + max(-limit, min(limit, x - gx)))
        clamped.append((y, x))
    return clamped


def stitch_mosaic_tiles(tiles):
    """Paste tiles onto the recorded N×N grid and average overlaps.

    Each TIFF already stores its ``col``/``row``. Placement follows that
    grid, with this camera's axes: ``+col`` is left, ``+row`` is bottom.
    Neighbor overlaps may then nudge a tile by at most
    ``_MOSAIC_MAX_SHIFT_PX`` pixels.
    """
    prepared = []
    for image, meta in tiles:
        frame = np.asarray(image)
        if frame.ndim != 2:
            raise ValueError("Mosaic tiles must be single frames")
        if not isinstance(meta, dict):
            raise ValueError("Mosaic tile is missing its grid position")
        prepared.append((frame, meta))
    if not prepared:
        raise ValueError("No mosaic tiles")
    height, width = prepared[0][0].shape
    frames = []
    cols = []
    rows = []
    for frame, meta in prepared:
        if frame.shape != (height, width):
            continue
        frames.append(frame)
        cols.append(float(meta["col"]))
        rows.append(float(meta["row"]))
    if not frames:
        raise ValueError("No mosaic tiles")
    ref = prepared[0][1]
    step_x = _mosaic_step_px(width, ref.get("step_x_nm"), ref.get("frame_x_nm"))
    step_y = _mosaic_step_px(height, ref.get("step_y_nm"), ref.get("frame_y_nm"))
    guess = _mosaic_grid_positions(cols, rows, step_x, step_y)
    positions = _mosaic_refine_positions(
        frames, cols, rows, guess, _MOSAIC_MAX_SHIFT_PX)
    min_y = min(y for y, _ in positions)
    min_x = min(x for _, x in positions)
    positions = [(y - min_y, x - min_x) for y, x in positions]
    out_h = int(max(y + height for y, _ in positions))
    out_w = int(max(x + width for _, x in positions))

    total = np.zeros((out_h, out_w), np.float64)
    weight = np.zeros((out_h, out_w), np.float64)
    for frame, (y, x) in zip(frames, positions):
        total[y:y + height, x:x + width] += frame
        weight[y:y + height, x:x + width] += 1
    stitched = np.zeros((out_h, out_w), np.uint16)
    covered = weight > 0
    stitched[covered] = np.clip(
        np.rint(total[covered] / weight[covered]), 0, 65535
    ).astype(np.uint16)
    return stitched


def mosaic_frame_nm(sensor_w, sensor_h, um_per_pixel_1x):
    """Sample-plane width and height of one full camera frame, in nanometers.

    Binning cancels: a 2×2 image has half the pixels and twice the mm/px.
    """
    um = float(um_per_pixel_1x)
    if not (sensor_w > 0 and sensor_h > 0 and um > 0):
        raise ValueError("Sensor size and µm/pixel must be positive")
    return (
        int(round(float(sensor_w) * um * 1000.0)),
        int(round(float(sensor_h) * um * 1000.0)),
    )


def _capture_scale_metadata(objective=None, binning=None, z_nm=None):
    """Resolve immutable scale metadata for one acquired frame."""
    if objective is None or z_nm is None:
        try:
            import modules.nikon_ti as ti
            if ti.is_connected():
                if objective is None:
                    objective = _safe(ti.nosepiece_get_position)
                if z_nm is None:
                    z_nm = _safe(ti.z_get_position)
        except Exception:
            pass

    b = int(binning if binning is not None else _binning[0])
    result = {"binning": b}
    if z_nm is not None:
        result["z_nm"] = int(z_nm)
    try:
        pos = int(objective)
    except (TypeError, ValueError):
        return result

    calibration = _get_scale_config()["objectives"].get(str(pos))
    result["objective_position"] = pos
    if not calibration or not calibration.get("calibrated"):
        if calibration and calibration.get("magnification") is not None:
            result["objective_magnification"] = float(calibration["magnification"])
        return result
    scale_1x = _objective_scale_1x(calibration)
    if scale_1x is None:
        return result
    base_um, base_mm = scale_1x
    um_per_pixel = base_um * b
    result.update({
        "objective_magnification": float(calibration["magnification"]),
        "um_per_pixel": um_per_pixel,
        "um_per_pixel_1x": base_um,
        "mm_per_pixel": base_mm * b,
        "mm_per_pixel_1x": base_mm,
        "calibration_source": "calibrated",
    })
    return result


def _make_capture_entry(color=None, colors=None, channels=None, scale=None):
    entry = {
        "timestamp": datetime.now().isoformat(),
        "color": color if color is not None else _pseudo_color_name,
    }
    if colors:
        entry["colors"] = colors
    if channels:
        entry["channels"] = channels
    if scale:
        entry["scale"] = scale
    return entry


def _record_capture(tif_path, color=None, colors=None, channels=None,
                    scale=None, entry=None):
    """Record a capture in experiment.json when an experiment is active."""
    if _experiment_meta is None:
        return
    exp_dir = os.path.dirname(_experiment_json_path)
    rel_key = os.path.relpath(tif_path, exp_dir).replace("\\", "/")
    if entry is None:
        entry = _make_capture_entry(color, colors, channels, scale)
    with _experiment_lock:
        _experiment_meta["captures"][rel_key] = entry
        _save_experiment_json()


def _write_capture_tiff(path, data, color=None, colors=None, channels=None,
                        scale=None):
    """Write pixels plus portable MOS acquisition metadata to one TIFF."""
    entry = _make_capture_entry(color, colors, channels, scale)
    tifffile.imwrite(
        path, data, photometric="minisblack",
        metadata={"mos_control": entry},
    )
    _record_capture(path, entry=entry)


def _read_tiff_capture_entry(tif_path):
    """Read embedded MOS metadata without decoding image pixels."""
    try:
        with tifffile.TiffFile(tif_path) as tif:
            description = tif.pages[0].description
        data = json.loads(description) if description else {}
        entry = data.get("mos_control") if isinstance(data, dict) else None
        return entry if isinstance(entry, dict) else {}
    except Exception:
        return {}


def _experiment_root_for_path(path):
    """Return the experiment folder that contains experiment.json for `path`."""
    d = os.path.dirname(path) if os.path.isfile(path) else path
    basename = os.path.basename(d)
    if basename in ("video", "stack", "timelapse"):
        return os.path.dirname(d)
    return d


def _load_experiment_captures(exp_root):
    exp_json = os.path.join(exp_root, "experiment.json")
    if not os.path.isfile(exp_json):
        return {}
    try:
        with open(exp_json) as f:
            data = json.load(f)
    except Exception:
        return {}
    return data.get("captures", {}) or {}


def _get_capture_entry(tif_path):
    """Load embedded metadata, supplemented by the experiment capture entry."""
    entry = _read_tiff_capture_entry(tif_path)
    exp_root = _experiment_root_for_path(tif_path)
    captures = _load_experiment_captures(exp_root)
    rel_key = os.path.relpath(tif_path, exp_root).replace("\\", "/")
    experiment_entry = captures.get(rel_key)
    if isinstance(experiment_entry, dict):
        entry.update(experiment_entry)
    return entry


def _get_capture_meta(tif_path):
    """Look up (color, colors) for a capture from its experiment.json.

    Walks up from the file to find the experiment root containing
    experiment.json, then looks up the relative path in the captures dict.
    Returns ("none", None) if not found.
    """
    entry = _get_capture_entry(tif_path)
    if not entry:
        return "none", None
    return entry.get("color", "none"), entry.get("colors")


def _stack_channel_identity(ch):
    """Stable (position, marker, color, filter) key for a stack channel."""
    if not isinstance(ch, dict):
        return ("", "", "none", None)
    return (
        str(ch.get("position") or ""),
        str(ch.get("marker_id") or ""),
        str(ch.get("color") or "none"),
        ch.get("filter"),
    )


def _match_stack_channel_index(channels, identity, fallback=0):
    """Find the channel in `channels` that matches a saved identity.

    Position+filter is preferred so stack-over-time follows the same
    field of view even if channel order changes between files.
    """
    if not channels or identity is None:
        return fallback
    pos, marker_id, color, filt = identity
    for i, ch in enumerate(channels):
        if not isinstance(ch, dict):
            continue
        same_pos = ((pos and ch.get("position") == pos) or
                    (marker_id and ch.get("marker_id") == marker_id))
        if not same_pos:
            continue
        ch_color = str(ch.get("color") or "none")
        if color and ch_color == color:
            return i
        if filt is not None and ch.get("filter") == filt:
            return i
        if not color and filt is None:
            return i
    if pos or marker_id:
        for i, ch in enumerate(channels):
            if not isinstance(ch, dict):
                continue
            if ((pos and ch.get("position") == pos) or
                    (marker_id and ch.get("marker_id") == marker_id)):
                return i
    return fallback


# ── Connection ───────────────────────────────────────────────────────────────

def _release_pvc_session(handle):
    """Release an active or partially opened session. Caller holds _lock."""
    global _pvc_initialized
    try:
        if handle is not None:
            pvc.cam_close(handle)
    finally:
        if _pvc_initialized:
            pvc.uninit()
            _pvc_initialized = False


def _open_and_verify_locked(allow_warm=True, start_with_sequence=False):
    """Open PVCAM and establish a camera handle. Caller holds _lock."""
    global _hcam, _pvc_initialized, _sensor_w, _sensor_h, _bit_depth, _cam_name_str
    global _verified_camera_name, _needs_cold_recovery, _last_connect_timing

    if _pvc_initialized:
        _release_pvc_session(None)

    retry_readout = start_with_sequence
    t_start = time.monotonic()
    for attempt in range(2):
        handle = None
        timing = {"init_ms": 0.0, "open_ms": 0.0, "prime_ms": 0.0, "probe_ms": 0.0}
        try:
            t0 = time.monotonic()
            pvc.init()
            _pvc_initialized = True
            timing["init_ms"] = round((time.monotonic() - t0) * 1000.0, 1)

            t0 = time.monotonic()
            if pvc.cam_count() < 1:
                raise CamError("No PVCAM cameras found")
            name = pvc.cam_name(0)
            handle = pvc.cam_open(name)
            timing["open_ms"] = round((time.monotonic() - t0) * 1000.0, 1)

            if allow_warm and attempt == 0 and _verified_camera_name == name:
                width, height = pvc.sensor_size(handle)
                depth = pvc.bit_depth(handle)
                try:
                    chip = pvc.chip_name(handle)
                except RuntimeError:
                    chip = name
                _sensor_w, _sensor_h, _bit_depth, _cam_name_str = width, height, depth, chip
                _hcam = handle
                _needs_cold_recovery = True
                timing["mode"] = "warm"
                timing["total_ms"] = round((time.monotonic() - t_start) * 1000.0, 1)
                _last_connect_timing = timing
                _log.info("CoolSNAP warm connect in %.1f ms (%s)", timing["total_ms"], timing)
                return None

            t0 = time.monotonic()
            pvc.prime_camera(handle)
            timing["prime_ms"] = round((time.monotonic() - t0) * 1000.0, 1)

            width, height = pvc.sensor_size(handle)
            depth = pvc.bit_depth(handle)
            try:
                chip = pvc.chip_name(handle)
            except RuntimeError:
                chip = name
            # Exercise the same continuous-readout path used by Snap and Live.
            # The probe is not saved and does not change the user's exposure.
            exposure, binning = min(_exposure_ms, 50), _binning[0]
            t0 = time.monotonic()
            if retry_readout:
                warmup_exp = min(exposure, 10)
                warmup_bin = (4 if width >= 4 and height >= 4
                              and width % 4 == 0 and height % 4 == 0
                              else binning)
                try:
                    pvc.prime_with_sequence(handle, warmup_exp, warmup_bin)
                except (RuntimeError, TimeoutError) as err:
                    _log.warning("Single-exposure warmup unavailable: %s", err)
            retry_readout = True
            probe_timeout = 5.0 if attempt else 2.0
            frame = _single_frame(handle, width, height, exposure, binning,
                                  timeout_s=probe_timeout)
            timing["probe_ms"] = round((time.monotonic() - t0) * 1000.0, 1)
        except Exception as exc:
            _verified_camera_name = None
            _needs_cold_recovery = False
            _release_pvc_session(handle)
            if attempt:
                raise CamError(f"CoolSNAP startup failed after retry: {exc}") from exc
            _log.warning("CoolSNAP startup failed (%s); reopening PVCAM", exc)
            continue

        _sensor_w, _sensor_h, _bit_depth, _cam_name_str = width, height, depth, chip
        _hcam = handle  # Publish only after a frame was actually delivered.
        _verified_camera_name = name
        _needs_cold_recovery = False
        timing["mode"] = "cold"
        timing["total_ms"] = round((time.monotonic() - t_start) * 1000.0, 1)
        _last_connect_timing = timing
        _log.info("CoolSNAP cold connect in %.1f ms (%s)", timing["total_ms"], timing)
        return frame


def _recover_cold_handle_locked():
    """Reopen and cold-prime a warm-reconnected handle after a readout failure."""
    global _hcam, _verified_camera_name, _needs_cold_recovery
    _verified_camera_name = None
    _needs_cold_recovery = False
    handle = _hcam
    _hcam = None
    try:
        if handle is not None:
            pvc.abort_quiet(handle)
        _release_pvc_session(handle)
    except Exception:
        _log.warning("Error releasing warm camera session before cold recovery", exc_info=True)
    _open_and_verify_locked(allow_warm=False, start_with_sequence=True)


def connect():
    """Return the first frame from a new cold session, or None on warm/already-open."""
    global _hcam, _verified_camera_name, _needs_cold_recovery, _last_connect_timing
    with _lock:
        if _hcam is not None:
            t0 = time.monotonic()
            try:
                pvc.sensor_size(_hcam)
                _last_connect_timing = {
                    "mode": "already_open",
                    "total_ms": round((time.monotonic() - t0) * 1000.0, 1),
                }
                return None
            except Exception:
                _log.info("Camera handle is dead after unplug; reopening")
                _verified_camera_name = None
                _needs_cold_recovery = False
                try:
                    _release_pvc_session(_hcam)
                except Exception:
                    _log.warning("Error releasing stale camera session", exc_info=True)
                _hcam = None
        return _open_and_verify_locked(allow_warm=True)


def disconnect():
    global _hcam, _pvc_initialized, _needs_cold_recovery
    global _pending_snap_frame, _pending_snap_scale
    live_stop()
    capture_stop()
    with _pending_snap_lock:
        _pending_snap_frame = None
        _pending_snap_scale = None
    with _lock:
        _needs_cold_recovery = False
        if _hcam is not None:
            try:
                pvc.cam_close(_hcam)
            except Exception:
                pass
            _hcam = None
        if _pvc_initialized:
            try:
                pvc.uninit()
            except Exception:
                pass
            _pvc_initialized = False


def is_connected():
    return _hcam is not None


def get_camera_info():
    if _hcam is None:
        raise CamError("Camera not connected")
    with _lock:
        return {
            "name": _cam_name_str,
            "sensor_size": [_sensor_w, _sensor_h],
            "bit_depth": _bit_depth,
        }


# ── Settings ─────────────────────────────────────────────────────────────────

def set_exposure(ms):
    global _exposure_ms
    _exposure_ms = max(1, int(ms))
    if _disp_mode == "auto":
        _reset_auto_level_state()
    _live_exposure_changed.set()


def get_exposure():
    return _exposure_ms


def set_binning(b):
    global _binning
    b = int(b)
    if b not in (1, 2, 4, 8):
        raise CamError(f"Binning must be 1, 2, 4, or 8 (got {b})")
    _binning = (b, b)
    _live_exposure_changed.set()
    if _disp_mode == "auto":
        _reset_auto_level_state()


def get_binning():
    return _binning[0]


# ── Snap (single frame) ─────────────────────────────────────────────────────

def _single_frame(handle, width, height, exposure_ms, binning, timeout_s):
    """Read one uint16 image using the CoolSNAP's continuous FireWire path."""
    frame_bytes = pvc.setup_cont(handle, exposure_ms, binning)
    if not width or not height or frame_bytes < (width // binning) * (height // binning) * 2:
        raise CamError(f"Invalid PVCAM frame size: {frame_bytes} bytes for {width}×{height}")
    buf_size = 2 * frame_bytes
    buf = (pvc.uns16 * (buf_size // 2))()
    try:
        pvc.start_cont(handle, buf, buf_size)
        frame = pvc.poll_frame_numpy(handle, width, height, binning, timeout_s=timeout_s)
    except Exception:
        pvc.abort_quiet(handle)
        raise
    pvc.abort(handle)
    return frame


def snap():
    global _needs_cold_recovery
    with _lock:
        if _hcam is None:
            raise CamError("Camera not connected")
        timeout_s = max(10, _exposure_ms / 1000 + 3)
        try:
            frame = _single_frame(_hcam, _sensor_w, _sensor_h, _exposure_ms, _binning[0],
                                  timeout_s=timeout_s)
            _needs_cold_recovery = False
            return frame
        except Exception as exc:
            if not _needs_cold_recovery:
                raise
            _log.warning("Warm reconnect needed cold recovery during snap (%s); re-priming", exc)
            _recover_cold_handle_locked()
            return _single_frame(_hcam, _sensor_w, _sensor_h, _exposure_ms, _binning[0],
                                 timeout_s=timeout_s)


def snap_and_save():
    """Snap a single frame, save to disk, return (frame, path)."""
    scale = _capture_scale_metadata()
    frame = snap()
    _ensure_save_dir()
    path = os.path.join(_save_dir, _next_name("snap"))
    _write_capture_tiff(path, frame, scale=scale)
    return frame, path


# ── Live view ────────────────────────────────────────────────────────────────

def live_start():
    global _live_thread
    if _hcam is None:
        raise CamError("Camera not connected")
    if _live_thread and _live_thread.is_alive():
        return
    _live_stop.clear()
    _live_thread = threading.Thread(target=_live_loop, daemon=True)
    _live_thread.start()


def live_stop():
    _live_stop.set()
    if _live_thread and _live_thread.is_alive():
        _live_thread.join(timeout=3)


def live_is_active():
    return _live_thread is not None and _live_thread.is_alive()


def _live_loop():
    """Background thread: continuously poll frames from the camera.

    Uses pvcam_raw's continuous acquisition mode with a 2-frame circular buffer.
    Each new frame is JPEG-encoded and stored for the WebSocket streamer.
    """
    global _latest_jpeg, _live_fps, _circ_buf, _circ_buf_size
    global _latest_raw_frame, _latest_raw_frame_seq, _needs_cold_recovery
    try:
        _live_exposure_changed.set()  # Start and reconfigure through the same path.
        t0 = time.monotonic()
        frames_count = 0
        _live_fps = 0.0
        while not _live_stop.is_set():
            if _live_exposure_changed.is_set():
                _live_exposure_changed.clear()
                with _lock:
                    exposure, binning = _exposure_ms, _binning[0]
                    frame_bytes = pvc.setup_cont(_hcam, exposure, binning)
                    _circ_buf_size = frame_bytes * 2
                    _circ_buf = (pvc.uns16 * (_circ_buf_size // 2))()
                    pvc.start_cont(_hcam, _circ_buf, _circ_buf_size)
                idle_since = time.monotonic()
                base_wait = 2.0 if _needs_cold_recovery else 5.0
                wait_s = max(base_wait, exposure / 1000.0 * 3 + 1)

            try:
                status, arrived, count = pvc.check_cont_status(_hcam)
                ready = pvc.frame_available(status)
                if not ready and time.monotonic() - idle_since > wait_s:
                    raise CamError(f"No live frame within {wait_s:g}s "
                                   f"(status={status}, bytes={arrived}, buffers={count})")
            except Exception as exc:
                if _needs_cold_recovery and not _live_stop.is_set():
                    _log.warning("Warm reconnect needed cold recovery in live view (%s); re-priming", exc)
                    with _lock:
                        _recover_cold_handle_locked()
                    _live_exposure_changed.set()
                    continue
                raise

            if not ready:
                time.sleep(0.002)
                continue
            ptr = pvc.get_latest_frame(_hcam)
            frame = pvc.frame_to_numpy(ptr, _sensor_w, _sensor_h, binning)
            _needs_cold_recovery = False
            idle_since = time.monotonic()
            frames_count += 1
            elapsed = idle_since - t0
            if elapsed > 0:
                _live_fps = frames_count / elapsed
            if elapsed > 2.0:
                t0 = idle_since
                frames_count = 0

            with _raw_frame_condition:
                _latest_raw_frame = frame.copy()
                _latest_raw_frame_seq += 1
                _raw_frame_condition.notify_all()
            jpeg = _frame_to_jpeg_bytes(frame, quality=75, max_dim=_LIVE_PREVIEW_DIM)
            with _frame_lock:
                _latest_jpeg = jpeg
            _frame_event.set()
    except Exception as exc:
        if not _live_stop.is_set():
            _log.exception("Live view stopped")
            push_event("onCamStatus", "error", f"Live view stopped: {exc}")
    finally:
        try:
            with _lock:
                if _hcam is not None:
                    pvc.abort(_hcam)
        except Exception:
            pass
        _circ_buf = None
        _live_fps = 0.0
        with _frame_lock:
            _latest_jpeg = None
        _frame_event.set()


def get_live_jpeg():
    """Return the latest JPEG bytes (for MJPEG HTTP endpoint)."""
    with _frame_lock:
        return _latest_jpeg


def get_live_fps():
    return round(_live_fps, 1)


def _wait_for_live_frame(after_seq, timeout_s=2.0):
    """Return a raw frame newer than ``after_seq`` from live acquisition."""
    deadline = time.monotonic() + float(timeout_s)
    with _raw_frame_condition:
        while _latest_raw_frame is None or _latest_raw_frame_seq <= after_seq:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise CamError("Timed out waiting for a fresh live frame")
            _raw_frame_condition.wait(timeout=remaining)
        return _latest_raw_frame.copy(), _latest_raw_frame_seq


# ── Video recording ──────────────────────────────────────────────────────────

def record_video(num_frames=100, duration_sec=None, fps=None):
    """Record video into a 3-D numpy array (frames, H, W).

    If duration_sec is provided, records for that many seconds.
    fps controls frame pacing; None = capture as fast as possible.
    """
    if _hcam is None:
        raise CamError("Camera not connected")

    _capture_stop.clear()
    frames = []
    frame_interval = 1.0 / fps if fps else None
    with _lock:
        frame_bytes = pvc.setup_cont(_hcam, _exposure_ms, _binning[0])
        n_circ = 2
        buf_size = frame_bytes * n_circ
        buf = (pvc.uns16 * (buf_size // 2))()
        pvc.start_cont(_hcam, buf, buf_size)
    try:
        collected = 0
        t0 = time.monotonic()
        next_frame_time = t0
        while True:
            if _capture_stop.is_set():
                break
            if duration_sec is not None:
                if time.monotonic() - t0 >= duration_sec:
                    break
            else:
                if collected >= num_frames:
                    break
            status, _, _ = pvc.check_cont_status(_hcam)
            if pvc.frame_available(status):
                now = time.monotonic()
                if frame_interval and now < next_frame_time:
                    time.sleep(max(0, next_frame_time - now))
                ptr = pvc.get_latest_frame(_hcam)
                frame = pvc.frame_to_numpy(
                    ptr, _sensor_w, _sensor_h, _binning[0],
                )
                frames.append(frame)
                collected += 1
                if frame_interval:
                    next_frame_time = t0 + collected * frame_interval
            else:
                time.sleep(0.001)
    finally:
        with _lock:
            pvc.abort(_hcam)

    if not frames:
        raise CamError("No frames captured")
    return np.stack(frames, axis=0)


def record_video_and_save(num_frames=100, duration_sec=None, fps=None, color=None):
    """Record video and save to .tif. Returns filepath."""
    scale = _capture_scale_metadata()
    video = record_video(num_frames, duration_sec=duration_sec, fps=fps)
    _ensure_save_dir()
    path = os.path.join(_save_dir, _next_name("video"))
    _write_capture_tiff(path, video, color=color, scale=scale)
    return path


# ── Time-lapse ───────────────────────────────────────────────────────────────

def timelapse(num_frames=10, interval_sec=5.0):
    """Capture num_frames images at interval_sec apart, return 3-D stack.

    The interval is measured from the START of each frame, so if snap takes
    300ms and interval is 1s, the wait after snap is only 700ms.
    """
    if _hcam is None:
        raise CamError("Camera not connected")

    _capture_stop.clear()
    frames = []
    for i in range(num_frames):
        if _capture_stop.is_set():
            break
        frame_t0 = time.monotonic()
        frame = snap()
        frames.append(frame.copy())
        push_event("onTimelapseProgress", i + 1, num_frames)
        if i < num_frames - 1:
            remaining = interval_sec - (time.monotonic() - frame_t0)
            if remaining > 0:
                deadline = time.monotonic() + remaining
                while time.monotonic() < deadline:
                    if _capture_stop.is_set():
                        break
                    time.sleep(0.1)

    if not frames:
        raise CamError("No frames captured")
    return np.stack(frames, axis=0)


def timelapse_and_save(num_frames=10, interval_sec=5.0, color=None):
    """Run time-lapse and save. Returns filepath."""
    scale = _capture_scale_metadata()
    stack = timelapse(num_frames, interval_sec)
    _ensure_save_dir()
    path = os.path.join(_save_dir, _next_name("timelapse"))
    _write_capture_tiff(path, stack, color=color, scale=scale)
    return path


# ── Image stack accumulation ─────────────────────────────────────────────────

_stack_frames = []
_stack_scale_metadata = []
_stack_lock = threading.Lock()


_stack_was_live = False

def stack_begin():
    """Clear the frame buffer and stop live preview to avoid conflicts."""
    global _stack_frames, _stack_scale_metadata, _stack_was_live
    _stack_was_live = live_is_active()
    if _stack_was_live:
        live_stop()
    with _stack_lock:
        _stack_frames = []
        _stack_scale_metadata = []


def stack_snap():
    """Snap one frame and append to the stack buffer. Returns frame index."""
    scale = _capture_scale_metadata()
    frame = snap()
    with _stack_lock:
        _stack_frames.append(frame.copy())
        _stack_scale_metadata.append(scale)
        return len(_stack_frames)


def stack_finish():
    """Save all accumulated frames as a single .tif and push event."""
    global _stack_frames, _stack_scale_metadata
    with _stack_lock:
        if not _stack_frames:
            raise CamError("No frames in stack")
        stacked = np.stack(_stack_frames, axis=0)
        channels = [{"scale": scale} for scale in _stack_scale_metadata]
        _stack_frames = []
        _stack_scale_metadata = []
    _ensure_save_dir()
    path = os.path.join(_save_dir, _next_name("stack"))
    _write_capture_tiff(path, stacked, channels=channels)
    fname = os.path.basename(path)
    push_event("onCamStatus", "idle", f"Saved: {fname}")
    push_event("onCamCaptureComplete", fname)
    if _stack_was_live:
        live_start()
    return path


def autofocus(z_range_nm=20000, steps=11, exposure_ms=None, metric="lapvar"):
    """Image-based autofocus: scan Z, score each frame, move to best.

    Scores a fresh live frame, or snaps when live view is inactive, at each of
    `steps` evenly-spaced Z positions across ``current_z ± z_range_nm/2``.
    Moves the stage to the best-scoring Z and returns
    ``(best_z_nm, best_score, scores, z_positions)``.
    """
    import modules.nikon_ti as ti

    if _hcam is None:
        raise CamError("Camera not connected")
    if not ti.is_connected():
        raise CamError("Microscope not connected")
    steps = max(3, int(steps))
    z_range_nm = max(1000, int(z_range_nm))

    if _capture_thread and _capture_thread.is_alive():
        _capture_thread.join(timeout=10)

    was_live = live_is_active()

    # Save & restore exposure
    orig_exposure = _exposure_ms
    if exposure_ms is not None:
        try:
            set_exposure(int(exposure_ms))
        except Exception:
            pass

    try:
        center_z = ti.z_get_position()
        half = z_range_nm // 2
        z_positions = [int(center_z - half + i * (z_range_nm / (steps - 1)))
                       for i in range(steps)]
        scores = []
        best_idx = 0
        best_score = -1.0
        push_event("onAutofocusProgress", 0, steps, "Starting…")

        for i, z in enumerate(z_positions):
            ti.z_move_absolute(z)
            time.sleep(0.15)  # settle
            if was_live:
                # Wait for a frame acquired after the stage has settled. This
                # keeps the live acquisition and browser WebSocket connected.
                with _raw_frame_condition:
                    previous_seq = _latest_raw_frame_seq
                frame, _ = _wait_for_live_frame(previous_seq)
            else:
                frame = snap()
            score = _af_score(frame, metric)
            scores.append(score)
            if score > best_score:
                best_score = score
                best_idx = i
            push_event("onAutofocusProgress", i + 1, steps,
                       f"Z={z/1000:.1f}µm  score={score:.1f}")

        best_z = z_positions[best_idx]
        ti.z_move_absolute(best_z)
        push_event("onAutofocusComplete", best_z, best_score)
        return best_z, best_score, scores, z_positions

    finally:
        if exposure_ms is not None:
            try:
                set_exposure(int(orig_exposure))
            except Exception:
                pass


def _af_score(frame, metric="lapvar"):
    """Sharpness score (higher = sharper)."""
    if metric == "lapvar" and _HAS_CV2:
        return float(cv2.Laplacian(frame.astype(np.float32), cv2.CV_32F).var())
    # Fallback / explicit gradient: use numpy-based gradient variance
    f = frame.astype(np.float32)
    gx = np.diff(f, axis=1)
    gy = np.diff(f, axis=0)
    return float(gx.var() + gy.var())


def _stack_channel_move(ti, ch, last_xy, last_z):
    """Move XY/Z for a stack channel when coordinates are present.

    Returns (moved, last_xy, last_z). Skips axes that already match the
    previous channel so consecutive frames at the same marker stay put.
    """
    moved = False
    x_nm, y_nm = ch.get("x_nm"), ch.get("y_nm")
    z_nm = ch.get("z_nm")
    if x_nm is not None and y_nm is not None:
        xy = (int(x_nm), int(y_nm))
        if xy != last_xy:
            ti.x_move_absolute(xy[0])
            ti.y_move_absolute(xy[1])
            last_xy = xy
            moved = True
    if z_nm is not None:
        z = int(z_nm)
        if z != last_z:
            ti.z_move_absolute(z)
            last_z = z
            moved = True
    return moved, last_xy, last_z


def stack_capture(channels, keep_shutter_open=False):
    """Execute an entire stack acquisition server-side for speed.

    channels: list of dicts, each with:
      objective, filter, lamp_intensity, lamp_on, exposure_ms, binning,
      il_shutter_open, il_nd, shutter_open
      optional x_nm, y_nm, z_nm — stage position for this channel
    """
    import modules.nikon_ti as ti
    import modules.intensilight as il

    if _capture_thread and _capture_thread.is_alive():
        _capture_thread.join(timeout=10)

    was_live = live_is_active()
    if was_live:
        live_stop()

    frames = []
    colors = []
    channel_meta = []
    use_il = il.is_connected()
    try:
        use_scope = ti.is_connected()
        last_xy = None
        last_z = None

        for i, ch in enumerate(channels):
            push_event("onCamStatus", "busy",
                        f"Stack ch {i+1}/{len(channels)}")

            moved = False
            if use_scope:
                moved, last_xy, last_z = _stack_channel_move(
                    ti, ch, last_xy, last_z)
                ti.apply_preset(
                    objective=ch.get("objective"),
                    filter_pos=ch.get("filter"),
                    lamp_intensity=ch.get("lamp_intensity"),
                    lamp_on=ch.get("lamp_on"),
                    shutter_open=ch.get("shutter_open"),
                )

            if use_il:
                il_nd = ch.get("il_nd")
                if il_nd is not None:
                    il.nd_set(int(il_nd))
                il_sh = ch.get("il_shutter_open")
                if il_sh is not None:
                    if il_sh:
                        il.shutter_open()
                    else:
                        il.shutter_close()

            if use_scope or use_il or moved:
                time.sleep(0.8 if moved else 0.5)

            exp = ch.get("exposure_ms")
            if exp is not None:
                set_exposure(int(exp))
            binn = ch.get("binning")
            if binn is not None:
                set_binning(int(binn))

            frame = snap()
            frames.append(frame.copy())
            ch_color = ch.get("color", "auto")
            if ch_color and ch_color != "auto":
                colors.append(ch_color)
            else:
                filt = ch.get("filter")
                colors.append(_FILTER_POS_COLOR.get(filt, "none") if filt else "none")
            channel_meta.append({
                "color": colors[-1],
                "filter": ch.get("filter"),
                "objective": ch.get("objective"),
                "binning": int(ch.get("binning") or _binning[0]),
                "position": ch.get("position") or None,
                "marker_id": ch.get("marker_id") or None,
                "x_nm": ch.get("x_nm"),
                "y_nm": ch.get("y_nm"),
                "z_nm": ch.get("z_nm"),
                "scale": _capture_scale_metadata(
                    objective=ch.get("objective"),
                    binning=ch.get("binning"),
                    z_nm=ch.get("z_nm"),
                ),
            })

    finally:
        try:
            if use_scope:
                ti.shutter_close()
                ti.dia_lamp_off()
            if use_il:
                il.shutter_close()
        except Exception:
            pass
        if was_live:
            live_start()

    if not frames:
        raise CamError("No frames captured")

    stacked = np.stack(frames, axis=0)
    _ensure_save_dir()
    path = os.path.join(_save_dir, _next_name("stack"))
    _write_capture_tiff(path, stacked, colors=colors, channels=channel_meta)
    fname = os.path.basename(path)
    push_event("onCamStatus", "idle", f"Saved: {fname}")
    push_event("onCamCaptureComplete", fname)
    return path


# ── Background capture thread ────────────────────────────────────────────────

def capture_stop():
    _capture_stop.set()
    if _capture_thread and _capture_thread.is_alive():
        _capture_thread.join(timeout=10)


def _run_capture(mode, **kwargs):
    """Run a capture task in the background."""
    global _capture_thread
    if _capture_thread and _capture_thread.is_alive():
        _capture_thread.join(timeout=5)
        if _capture_thread.is_alive():
            raise CamError("A capture is already in progress")
    _capture_stop.clear()
    _capture_thread = threading.Thread(
        target=_capture_worker, args=(mode,), kwargs=kwargs, daemon=True)
    _capture_thread.start()


def _capture_worker(mode, **kwargs):
    color = kwargs.pop('_color', _pseudo_color_name)
    was_live = live_is_active()
    if was_live:
        live_stop()
    fname = None
    try:
        if mode == "video":
            push_event("onCamStatus", "recording",
                        f"Recording {kwargs.get('num_frames', 100)} frames...")
            path = record_video_and_save(color=color, **kwargs)
        elif mode == "timelapse":
            n = kwargs.get('num_frames', 10)
            iv = kwargs.get('interval_sec', 5)
            push_event("onCamStatus", "recording",
                        f"Time-lapse: {n} frames, {iv}s interval...")
            path = timelapse_and_save(color=color, **kwargs)
        elif mode == "snap":
            push_event("onCamStatus", "snapping", "Snapping image...")
            _, path = snap_and_save()
        else:
            return

        fname = os.path.basename(path)
        push_event("onCamStatus", "idle", f"Saved: {fname}")
    except Exception as e:
        push_event("onCamStatus", "error", str(e))
    finally:
        if was_live:
            live_start()
        push_event("onCamCaptureComplete", fname)


# ── Eel-exposed wrappers ────────────────────────────────────────────────────

def _wrap(fn, *args, **kwargs):
    try:
        result = fn(*args, **kwargs)
        if isinstance(result, dict):
            return {"ok": True, **result}
        return {"ok": True, "value": result}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_connect():
    try:
        frame = connect()
        info = get_camera_info()
        timing = dict(_last_connect_timing)
        if frame is not None:
            t0 = time.monotonic()
            image = _frame_to_base64(frame)
            timing["encode_ms"] = round((time.monotonic() - t0) * 1000.0, 1)
            timing["total_ms"] = round(timing.get("total_ms", 0.0) + timing["encode_ms"], 1)
        else:
            image = None
        return {
            "ok": True,
            "image": image,
            "name": info["name"],
            "sensor": info["sensor_size"],
            "bit_depth": info["bit_depth"],
            "mode": timing.get("mode", "cold"),
            "timing_ms": timing,
            "save_dir": _save_dir,
        }
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_disconnect():
    try:
        disconnect()
        return {"ok": True}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_is_connected():
    return is_connected()


@expose
def cam_info():
    return _wrap(get_camera_info)


@expose
def cam_set_exposure(ms):
    set_exposure(ms)
    return {"ok": True, "exposure_ms": _exposure_ms}


@expose
def cam_get_exposure():
    return _exposure_ms


@expose
def cam_set_binning(b):
    return _wrap(set_binning, b)


@expose
def cam_get_binning():
    return get_binning()


@expose
def cam_get_scale_calibration():
    """Return per-objective sample-plane calibration at 1×1 binning."""
    return {"ok": True, **_get_scale_config()}


@expose
def cam_set_scale_calibration(objective_position, um_per_pixel_1x):
    """Persist a stage-micrometer calibration for one turret position."""
    try:
        pos = int(objective_position)
        value = float(um_per_pixel_1x)
    except (TypeError, ValueError):
        return {"error": "Objective position and µm/pixel must be numeric"}
    if str(pos) not in _get_scale_config()["objectives"]:
        return {"error": f"Unknown objective position: {pos}"}
    if not np.isfinite(value) or value <= 0:
        return {"error": "µm/pixel must be greater than zero"}

    config = _get_scale_config()
    objective = config["objectives"][str(pos)]
    objective["um_per_pixel_1x"] = value
    objective["mm_per_pixel_1x"] = value / 1000.0
    objective["calibrated"] = True
    try:
        from modules import config as app_config
        app_config.save(_SCALE_CONFIG_KEY, config)
    except Exception as e:
        return {"error": f"Could not save calibration: {e}"}
    return {"ok": True, **config}


@expose
def cam_snap():
    """Snap and retain the full frame while returning a JPEG preview."""
    global _pending_snap_frame, _pending_snap_scale
    try:
        scale = _capture_scale_metadata()
        frame = snap()
        with _pending_snap_lock:
            _pending_snap_frame = frame.copy()
            _pending_snap_scale = scale
        b64 = _frame_to_base64(frame)
        return {"ok": True, "image": b64,
                "width": int(frame.shape[1]), "height": int(frame.shape[0])}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_snap_save_pending():
    """Save the full-resolution frame currently shown in the snap dialog."""
    global _pending_snap_frame, _pending_snap_scale
    with _pending_snap_lock:
        if _pending_snap_frame is None:
            return {"error": "No unsaved snap is available"}
        frame = _pending_snap_frame
        scale = _pending_snap_scale
        try:
            _ensure_save_dir()
            path = os.path.join(_save_dir, _next_name("snap"))
            _write_capture_tiff(path, frame, scale=scale)
        except Exception as e:
            return {"error": str(e)}
        _pending_snap_frame = None
        _pending_snap_scale = None
    return {"ok": True, "file": os.path.basename(path)}


@expose
def cam_snap_discard():
    """Discard the full-resolution frame retained for preview."""
    global _pending_snap_frame, _pending_snap_scale
    with _pending_snap_lock:
        _pending_snap_frame = None
        _pending_snap_scale = None
    return {"ok": True}


@expose
def cam_snap_save():
    """Snap, save to disk, and return base64 + filename."""
    try:
        frame, path = snap_and_save()
        b64 = _frame_to_base64(frame)
        return {"ok": True, "image": b64, "file": os.path.basename(path),
                "width": int(frame.shape[1]), "height": int(frame.shape[0])}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_live_start():
    return _wrap(live_start)


@expose
def cam_live_stop():
    live_stop()
    return {"ok": True}


@expose
def cam_live_active():
    return live_is_active()


@expose
def cam_record_video(num_frames=100, duration_sec=None, fps=None):
    try:
        kw = {"_color": _pseudo_color_name}
        if duration_sec is not None:
            kw["duration_sec"] = float(duration_sec)
        else:
            kw["num_frames"] = int(num_frames)
        if fps is not None:
            kw["fps"] = float(fps)
        _run_capture("video", **kw)
        return {"ok": True, "msg": f"Recording..."}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_record_timelapse(num_frames=10, interval_sec=5.0):
    try:
        _run_capture("timelapse", num_frames=int(num_frames),
                     interval_sec=float(interval_sec),
                     _color=_pseudo_color_name)
        return {"ok": True, "msg": f"Timelapse: {num_frames} frames, {interval_sec}s interval..."}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_stack_begin():
    try:
        stack_begin()
        return {"ok": True}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_stack_snap():
    try:
        idx = stack_snap()
        return {"ok": True, "frame": idx}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_stack_finish():
    try:
        path = stack_finish()
        return {"ok": True, "file": os.path.basename(path)}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_autofocus(z_range_nm=20000, steps=11, exposure_ms=None, metric="lapvar"):
    """Image-based autofocus.  Z range in nm, steps count.  Returns best Z."""
    try:
        best_z, best_score, scores, z_positions = autofocus(
            z_range_nm=int(z_range_nm),
            steps=int(steps),
            exposure_ms=(int(exposure_ms) if exposure_ms is not None else None),
            metric=str(metric),
        )
        return {"ok": True, "best_z_nm": int(best_z), "best_score": float(best_score),
                "scores": [float(s) for s in scores],
                "z_positions": [int(z) for z in z_positions]}
    except Exception as e:
        return {"error": str(e)}


def mosaic_cancel():
    """Ask a running mosaic to stop after the current tile."""
    _mosaic_cancel.set()


def capture_mosaic(cols=3, rows=3, overlap=0.1):
    """Save a centered grid of fields and return the stage to the start.

    Each tile is one camera field, stepped by the calibrated sample-plane
    scale. ``overlap`` is the fraction of that field shared with the next
    tile. Odd grids put a tile on the current XY position. Even grids put
    the corner of the four middle tiles there.
    """
    import modules.nikon_ti as ti

    if _hcam is None:
        raise CamError("Camera not connected")
    if not ti.is_connected():
        raise CamError("Microscope not connected")
    cols, rows = int(cols), int(rows)
    if cols != rows:
        raise CamError("Mosaic must be square")
    if cols < 2 or cols > 9:
        raise CamError("Mosaic size must be from 2×2 to 9×9")

    scale = _capture_scale_metadata()
    um_per_pixel = scale.get("um_per_pixel_1x")
    if not um_per_pixel:
        raise CamError("Current objective has no mm/px scale")
    frame_x, frame_y = mosaic_frame_nm(_sensor_w, _sensor_h, um_per_pixel)
    step_x = mosaic_step_nm(_sensor_w, um_per_pixel, overlap)
    step_y = mosaic_step_nm(_sensor_h, um_per_pixel, overlap)
    if step_x <= 0 or step_y <= 0:
        raise CamError("Mosaic step is too small for this objective")

    origin = ti.xy_get_position()
    origin_x, origin_y = int(origin["x"]), int(origin["y"])
    tiles = mosaic_tile_offsets(cols, rows)
    was_live = live_is_active()
    if was_live:
        live_stop()

    _mosaic_cancel.clear()
    saved = []
    cancelled = False
    pos_x, pos_y = origin_x, origin_y
    try:
        for index, (col, row) in enumerate(tiles, start=1):
            if _mosaic_cancel.is_set():
                cancelled = True
                break
            target_x = origin_x + int(round(col * step_x))
            target_y = origin_y + int(round(row * step_y))
            # Relative moves are the same command the jog buttons use.
            # Absolute X moves are rejected by this stage.
            ti.x_move_relative(target_x - pos_x)
            ti.y_move_relative(target_y - pos_y)
            pos_x, pos_y = target_x, target_y
            time.sleep(_MOSAIC_SETTLE_S)
            frame_scale = dict(_capture_scale_metadata())
            frame_scale["mosaic"] = {
                "cols": cols,
                "rows": rows,
                "col": col,
                "row": row,
                "index": index,
                "step_x_nm": step_x,
                "step_y_nm": step_y,
                "frame_x_nm": frame_x,
                "frame_y_nm": frame_y,
                "origin_x_nm": origin_x,
                "origin_y_nm": origin_y,
            }
            frame = snap()
            _ensure_save_dir()
            path = os.path.join(_save_dir, _next_name("mosaic"))
            _write_capture_tiff(path, frame, scale=frame_scale)
            name = os.path.basename(path)
            saved.append(name)
            push_event("onMosaicProgress", index, len(tiles), name)
            push_event("onCamCaptureComplete", name)
        return {
            "files": saved,
            "count": len(saved),
            "cancelled": cancelled,
            "step_x_nm": step_x,
            "step_y_nm": step_y,
            "frame_x_nm": frame_x,
            "frame_y_nm": frame_y,
            "origin_x_nm": origin_x,
            "origin_y_nm": origin_y,
        }
    finally:
        try:
            ti.x_move_relative(origin_x - pos_x)
            ti.y_move_relative(origin_y - pos_y)
        except Exception:
            pass
        if was_live:
            try:
                live_start()
            except Exception:
                pass


@expose
def cam_mosaic_cancel():
    """Stop the mosaic after the tile currently being saved."""
    mosaic_cancel()
    return {"ok": True}


@expose
def cam_capture_mosaic(cols=3, rows=3, overlap=0.1):
    """Capture an N×N mosaic centered on the current stage position."""
    try:
        return {"ok": True, **capture_mosaic(cols, rows, overlap)}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_stack_capture(channels, keep_shutter_open=False):
    """Execute full stack server-side. channels is a list of channel dicts."""
    try:
        path = stack_capture(channels, keep_shutter_open)
        return {"ok": True, "file": os.path.basename(path)}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_timelapse(num_frames=10, interval_sec=5):
    try:
        _run_capture("timelapse", num_frames=int(num_frames),
                     interval_sec=float(interval_sec))
        return {"ok": True, "msg": f"Time-lapse: {num_frames} frames, {interval_sec}s apart"}
    except Exception as e:
        return {"error": str(e)}


@expose
def cam_capture_stop():
    capture_stop()
    return {"ok": True}


@expose
def cam_set_save_dir(path):
    global _save_dir, _base_save_dir
    _save_dir = path
    _base_save_dir = path
    os.makedirs(_save_dir, exist_ok=True)
    return {"ok": True, "path": _save_dir}


@expose
def cam_get_save_dir():
    return _save_dir


def _sanitize_filename(name):
    """Replace characters that are illegal in Windows paths."""
    import re
    name = re.sub(r'[<>:"/\\|?*]', '_', name)
    name = name.strip('. ')
    return name or "experiment"


@expose
def cam_experiment_start(name):
    """Create an experiment folder with timelapse/video/stack subfolders."""
    global _save_dir, _experiment_json_path, _experiment_meta
    name = _sanitize_filename(name)
    exp_dir = os.path.join(_base_save_dir, name)
    for sub in ("timelapse", "video", "stack"):
        os.makedirs(os.path.join(exp_dir, sub), exist_ok=True)
    _save_dir = exp_dir
    _experiment_json_path = os.path.join(exp_dir, "experiment.json")
    _experiment_meta = {
        "name": name,
        "saved": datetime.now().isoformat(),
        "payload": {},
        "captures": {},
    }
    _save_experiment_json()
    return {"ok": True, "path": exp_dir}


@expose
def cam_experiment_set_subdir(subdir):
    """Switch save target to a subfolder within the current experiment."""
    global _save_dir
    exp_dir = os.path.dirname(_save_dir) if os.path.basename(_save_dir) in ("timelapse", "video", "stack") else _save_dir
    _save_dir = os.path.join(exp_dir, subdir)
    os.makedirs(_save_dir, exist_ok=True)
    return {"ok": True, "path": _save_dir}


@expose
def cam_experiment_end():
    """Reset save directory back to the base captures folder."""
    global _save_dir, _experiment_json_path, _experiment_meta
    _save_dir = _base_save_dir
    _experiment_json_path = None
    _experiment_meta = None
    return {"ok": True, "path": _save_dir}


@expose
def cam_experiment_set_payload(payload):
    """Store presets + timeline config into the experiment JSON."""
    if _experiment_meta is None:
        return {"error": "No experiment in progress"}
    with _experiment_lock:
        _experiment_meta["payload"] = payload
        _experiment_meta["saved"] = datetime.now().isoformat()
        _save_experiment_json()
    return {"ok": True}


@expose
def cam_list_captures(subdir=None):
    """List image files (.tif and .npy) in a directory, newest first.

    subdir: optional relative path under _base_save_dir (e.g. "exp1/stack").
    If None, lists files in _base_save_dir itself.
    """
    base = os.path.normpath(_base_save_dir)
    if subdir:
        target = os.path.normpath(os.path.join(base, subdir))
    else:
        target = base
    if not os.path.isdir(target):
        return {"files": []}
    files = [f for f in os.listdir(target) if f.endswith(".tif")]
    files.sort(key=lambda f: os.path.getmtime(os.path.join(target, f)), reverse=True)
    exp_root = _experiment_root_for_path(target)
    captures = _load_experiment_captures(exp_root)
    result = []
    for f in files:
        path = os.path.join(target, f)
        try:
            entry = _get_tiff_entry(path)
            shape = [int(d) for d in entry.shape]
        except Exception:
            shape = []
        rel_key = os.path.relpath(path, exp_root).replace("\\", "/")
        cap = _read_tiff_capture_entry(path)
        exp_cap = captures.get(rel_key)
        if isinstance(exp_cap, dict):
            cap.update(exp_cap)
        item = {"name": f, "shape": shape}
        if cap.get("colors"):
            item["colors"] = cap["colors"]
        if cap.get("channels"):
            item["channels"] = cap["channels"]
        if cap.get("scale"):
            item["scale"] = cap["scale"]
        result.append(item)
    return {"files": result}


@expose
def cam_list_experiments():
    """List experiment folders in _base_save_dir (those containing subfolders)."""
    base = os.path.normpath(_base_save_dir)
    if not os.path.isdir(base):
        return {"experiments": []}
    experiments = []
    for name in sorted(os.listdir(base)):
        d = os.path.join(base, name)
        if os.path.isdir(d):
            subs = [s for s in ("video", "stack", "timelapse")
                    if os.path.isdir(os.path.join(d, s))]
            if subs:
                counts = {}
                for s in subs:
                    sd = os.path.join(d, s)
                    counts[s] = len([f for f in os.listdir(sd) if f.endswith(".tif")])
                experiments.append({"name": name, "types": subs, "counts": counts})
    return {"experiments": experiments}


def _apply_bcg(frame, brightness=0, contrast=100, gamma=1.0, max_dim=1200,
               display_min=None, display_max=None,
               pseudo_color=_USE_GLOBAL_PSEUDO_COLOR):
    """Apply brightness/contrast/gamma adjustments to a uint16 frame → uint8.

    At default settings (b=0, c=100, g=1.0) maps the full data range to 0-255.
    contrast > 100 tightens the window (brighter), < 100 widens it (darker).
    brightness shifts the window center.
    gamma: 0.1-5.0 (1.0 = linear). Applied via LUT.
    display_min/display_max: if both provided, lock the display range instead
    of auto-ranging per frame (prevents brightness flicker during playback).
    """
    h, w = frame.shape
    scale = max(1, max(h, w) // max_dim) if max_dim else 1
    small = frame[::scale, ::scale] if scale > 1 else frame

    if display_min is not None and display_max is not None:
        lo, hi = float(display_min), float(display_max)
    else:
        lo, hi = _auto_range(small)
    rng = hi - lo
    center = (lo + hi) / 2.0

    center += brightness / 100.0 * rng

    if contrast != 100:
        scale_f = max(100.0 / max(contrast, 1), 0.01)
        rng *= scale_f

    vmin = center - rng / 2.0
    vmax = center + rng / 2.0
    if vmax <= vmin:
        vmax = vmin + 1

    u8 = np.clip((small.astype(np.float32) - vmin) / (vmax - vmin) * 255,
                  0, 255).astype(np.uint8)

    if gamma != 1.0:
        lut = _get_gamma_lut(gamma)
        u8 = lut[u8]

    pc = (_pseudo_color if pseudo_color is _USE_GLOBAL_PSEUDO_COLOR
          else pseudo_color)
    if pc is not None and u8.ndim == 2:
        r, g, b = pc
        rgb = np.zeros((*u8.shape, 3), dtype=np.uint8)
        if r: rgb[:, :, 0] = (u8.astype(np.uint16) * r // 255).astype(np.uint8)
        if g: rgb[:, :, 1] = (u8.astype(np.uint16) * g // 255).astype(np.uint8)
        if b: rgb[:, :, 2] = (u8.astype(np.uint16) * b // 255).astype(np.uint8)
        return rgb, lo, hi

    return u8, lo, hi


@expose
def cam_npy_auto_adjust(filename, frame_idx=0, subdir=None):
    """Analyze a frame and return an explicit robust display window."""
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    try:
        arr = tifffile.imread(path)
    except Exception as e:
        return {"error": f"Cannot load: {e}"}

    frame_idx = int(frame_idx)
    if arr.ndim == 3:
        frame_idx = max(0, min(frame_idx, arr.shape[0] - 1))
        frame = arr[frame_idx]
    elif arr.ndim == 2:
        frame = arr
    else:
        return {"error": f"Unsupported shape: {arr.shape}"}

    h, w = frame.shape
    step = max(1, max(h, w) // 800)
    small = frame[::step, ::step]
    auto_lo, auto_hi = _auto_range(small)
    return {
        "ok": True,
        "display_min": auto_lo,
        "display_max": auto_hi,
        "brightness": 0,
        "contrast": 100,
        "gamma": 100,
    }


@expose
def cam_npy_histogram(filename, frame_idx=0, bins=256, subdir=None):
    """Return histogram data for a frame in an image file."""
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    frame_idx = int(frame_idx)
    try:
        frame, _, _, _ = _get_tiff_frame(path, frame_idx)
    except _UnsupportedTiffShape as e:
        return {"error": f"Unsupported shape: {e.shape}"}
    except Exception as e:
        return {"error": f"Cannot load: {e}"}

    bins = int(bins)
    flat = frame.ravel()
    sub = flat[::max(1, flat.size // 100000)]
    data_min, data_max = int(sub.min()), int(sub.max())
    if data_max <= data_min:
        data_max = data_min + 1
    hist, _ = np.histogram(sub, bins=bins, range=(data_min, data_max))
    return {"hist": hist.tolist(), "min": data_min, "max": data_max}


@expose
def cam_npy_stack(filename, mode="max", brightness=0, contrast=100, gamma=1.0,
                  subdir=None, display_min=None, display_max=None):
    """Return a composite of all frames in an image file as a base64 JPEG.

    mode: 'max' (max-intensity projection), 'mean' (average), 'sum' (sum clipped),
          'color' (multi-color merge using per-channel pseudo-colors from meta).
    subdir: optional relative path under _base_save_dir.
    """
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    try:
        arr = tifffile.imread(path)
    except Exception as e:
        return {"error": f"Cannot load: {e}"}

    if arr.ndim != 3 or arr.shape[0] < 2:
        return {"error": "Need a multi-frame file to stack"}

    meta_color, meta_colors = _get_capture_meta(path)

    brightness, contrast, gamma = float(brightness), float(contrast), float(gamma)

    if mode == "color":
        h, w = arr.shape[1], arr.shape[2]
        canvas = np.zeros((h, w, 3), dtype=np.float64)
        for i in range(arr.shape[0]):
            frame = arr[i]
            norm = frame.astype(np.float64) / max(1, frame.max())
            c_name = (meta_colors[i] if meta_colors and i < len(meta_colors)
                      else "none")
            rgb = _PSEUDO_COLOR_MAP.get(c_name)
            if rgb:
                for ch in range(3):
                    canvas[:, :, ch] += norm * (rgb[ch] / 255.0)
            else:
                canvas[:, :, 0] += norm
                canvas[:, :, 1] += norm
                canvas[:, :, 2] += norm
        canvas = np.clip(canvas * 255, 0, 255).astype(np.uint8)
        if _HAS_CV2:
            bgr = cv2.cvtColor(canvas, cv2.COLOR_RGB2BGR)
            ok, buf = cv2.imencode(".jpg", bgr,
                                   [cv2.IMWRITE_JPEG_QUALITY, 90])
            b64 = base64.b64encode(buf.tobytes()).decode("ascii") if ok else ""
        elif _HAS_PIL:
            img = _PILImage.fromarray(canvas, mode="RGB")
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=90)
            b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        else:
            b64 = ""
        return {
            "image": b64,
            "width": w, "height": h,
            "n_frames": int(arr.shape[0]),
            "mode": "color",
        }

    if mode == "mean":
        composite = np.mean(arr, axis=0).astype(arr.dtype)
    elif mode == "sum":
        composite = np.clip(np.sum(arr.astype(np.float64), axis=0),
                            0, np.iinfo(arr.dtype).max).astype(arr.dtype)
    else:
        composite = np.max(arr, axis=0)

    global _pseudo_color, _pseudo_color_name
    prev_color, prev_name = _pseudo_color, _pseudo_color_name
    _pseudo_color = _PSEUDO_COLOR_MAP.get(meta_color)
    _pseudo_color_name = meta_color
    try:
        u8, _, _ = _apply_bcg(
            composite, brightness, contrast, gamma, max_dim=1200,
            display_min=display_min, display_max=display_max,
        )
        if _HAS_CV2:
            if u8.ndim == 3:
                u8 = cv2.cvtColor(u8, cv2.COLOR_RGB2BGR)
            ok, buf = cv2.imencode(".jpg", u8,
                                   [cv2.IMWRITE_JPEG_QUALITY, 90])
            b64 = base64.b64encode(buf.tobytes()).decode("ascii") if ok else ""
        elif _HAS_PIL:
            pil_mode = "RGB" if u8.ndim == 3 else "L"
            img = _PILImage.fromarray(u8, mode=pil_mode)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=90)
            b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        else:
            b64 = _frame_to_base64(composite, quality=90, max_dim=1200)
    finally:
        _pseudo_color, _pseudo_color_name = prev_color, prev_name

    return {
        "image": b64,
        "width": int(composite.shape[1]),
        "height": int(composite.shape[0]),
        "n_frames": int(arr.shape[0]),
        "mode": mode,
    }


@expose
def cam_npy_merge(filename, weights=None, gamma=1.0, subdir=None, ranges=None):
    """Merge stack channels into an RGB composite with per-channel intensity.

    weights: list of floats (0.0–1.0), one per channel. Controls intensity.
             If None, all channels at 1.0.
    gamma: global gamma correction.
    ranges: list of [lo, hi] per channel to lock normalization. If None,
            robustly auto-ranges each channel.
    """
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    try:
        arr = tifffile.imread(path)
    except Exception as e:
        return {"error": f"Cannot load: {e}"}
    if arr.ndim != 3 or arr.shape[0] < 2:
        return {"error": "Need a multi-channel stack"}

    _, meta_colors = _get_capture_meta(path)

    gamma = float(gamma)
    n_ch, h, w = arr.shape
    if weights is None:
        weights = [1.0] * n_ch
    else:
        weights = [float(x) for x in weights]
        while len(weights) < n_ch:
            weights.append(1.0)

    computed_ranges = []
    canvas = np.zeros((h, w, 3), dtype=np.float64)
    for i in range(n_ch):
        frame = arr[i].astype(np.float64)
        if ranges and i < len(ranges) and ranges[i] is not None:
            lo, hi = float(ranges[i][0]), float(ranges[i][1])
        else:
            lo, hi = _auto_range(frame)
        if hi <= lo:
            hi = lo + 1
        computed_ranges.append([lo, hi])
        if weights[i] <= 0:
            continue
        norm = np.clip((frame - lo) / (hi - lo), 0, 1)
        c_name = (meta_colors[i] if meta_colors and i < len(meta_colors)
                  else "none")
        rgb = _PSEUDO_COLOR_MAP.get(c_name)
        if rgb:
            for ch in range(3):
                canvas[:, :, ch] += norm * (rgb[ch] / 255.0) * weights[i]
        else:
            for ch in range(3):
                canvas[:, :, ch] += norm * weights[i]

    if gamma != 1.0:
        canvas = np.power(np.clip(canvas, 0, 1), gamma)
    else:
        canvas = np.clip(canvas, 0, 1)

    u8 = (canvas * 255).astype(np.uint8)

    scale = max(1, max(h, w) // 1200)
    if scale > 1:
        u8 = u8[::scale, ::scale]

    if _HAS_CV2:
        bgr = cv2.cvtColor(u8, cv2.COLOR_RGB2BGR)
        ok, buf = cv2.imencode(".jpg", bgr, [cv2.IMWRITE_JPEG_QUALITY, 90])
        b64 = base64.b64encode(buf.tobytes()).decode("ascii") if ok else ""
    elif _HAS_PIL:
        img = _PILImage.fromarray(u8, mode="RGB")
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=90)
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    else:
        b64 = ""

    colors_out = []
    for i in range(n_ch):
        colors_out.append(meta_colors[i] if meta_colors and i < len(meta_colors)
                          else "none")

    return {
        "image": b64,
        "width": int(u8.shape[1]), "height": int(u8.shape[0]),
        "n_frames": n_ch,
        "colors": colors_out,
        "ranges": computed_ranges,
    }


def _capture_folder(subdir):
    base = os.path.normpath(_base_save_dir)
    if not subdir:
        return base
    folder = os.path.normpath(os.path.join(base, subdir))
    if os.path.commonpath([base, folder]) != base:
        raise CamError("Invalid folder")
    return folder


def _stitch_named_tiles(filenames, subdir=None):
    """Load mosaic TIFFs and return ``(stitched, scale, color)``."""
    if isinstance(filenames, str):
        filenames = [filenames]
    if not filenames:
        raise CamError("No mosaic tiles")
    folder = _capture_folder(subdir)
    tiles = []
    scale = None
    color = "none"
    for name in filenames:
        safe = os.path.basename(str(name))
        path = os.path.join(folder, safe)
        if not os.path.isfile(path):
            raise CamError(f"File not found: {safe}")
        frame = tifffile.imread(path)
        if frame.ndim == 3:
            frame = frame[0]
        entry = _get_capture_entry(path)
        tile_scale = entry.get("scale") if isinstance(entry, dict) else None
        mosaic = tile_scale.get("mosaic") if isinstance(tile_scale, dict) else None
        if not isinstance(mosaic, dict) or "col" not in mosaic or "row" not in mosaic:
            raise CamError(f"{safe} is not a mosaic tile")
        if scale is None and isinstance(tile_scale, dict):
            scale = tile_scale
            color = entry.get("color", "none")
        tiles.append((frame, mosaic))
    return stitch_mosaic_tiles(tiles), scale, color


def _histogram_payload(frame, bins=256):
    bins = int(bins)
    flat = np.asarray(frame).ravel()
    sub = flat[::max(1, flat.size // 100000)]
    data_min, data_max = int(sub.min()), int(sub.max())
    if data_max <= data_min:
        data_max = data_min + 1
    hist, _ = np.histogram(sub, bins=bins, range=(data_min, data_max))
    return {"hist": hist.tolist(), "min": data_min, "max": data_max}


@expose
def cam_stitch_preview(filenames, subdir=None, brightness=0, contrast=100,
                       gamma=1.0, display_min=None, display_max=None):
    """Return one JPEG of a mosaic stitched from its tile files."""
    try:
        frame, frame_scale, frame_color = _stitch_named_tiles(filenames, subdir)
    except Exception as e:
        return {"error": str(e)}
    dmin = float(display_min) if display_min is not None else None
    dmax = float(display_max) if display_max is not None else None
    u8, used_lo, used_hi = _apply_bcg(
        frame, float(brightness), float(contrast), float(gamma), max_dim=1200,
        display_min=dmin, display_max=dmax,
        pseudo_color=_PSEUDO_COLOR_MAP.get(frame_color),
    )
    quality = 90
    if _HAS_CV2:
        encoded = u8
        if encoded.ndim == 3:
            encoded = cv2.cvtColor(encoded, cv2.COLOR_RGB2BGR)
        ok, buf = cv2.imencode(".jpg", encoded, [cv2.IMWRITE_JPEG_QUALITY, quality])
        if not ok:
            return {"error": "Could not encode the stitched mosaic"}
        b64 = base64.b64encode(buf.tobytes()).decode("ascii")
    elif _HAS_PIL:
        pil_mode = "RGB" if u8.ndim == 3 else "L"
        img = _PILImage.fromarray(u8, mode=pil_mode)
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=quality)
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    else:
        return {"error": "No image library available"}
    result = {
        "image": b64,
        "width": int(frame.shape[1]),
        "height": int(frame.shape[0]),
        "n_frames": 1,
        "frame_idx": 0,
        "color": frame_color,
        "display_min": used_lo,
        "display_max": used_hi,
        "tiles": len(filenames) if not isinstance(filenames, str) else 1,
        **_histogram_payload(frame),
    }
    if frame_scale:
        result["scale"] = frame_scale
    return result


@expose
def cam_export_stitch(filenames, subdir=None, brightness=0, contrast=100,
                      gamma=1.0, display_min=None, display_max=None,
                      measure=None):
    """Save the stitched mosaic as a PNG."""
    try:
        frame, _, frame_color = _stitch_named_tiles(filenames, subdir)
    except Exception as e:
        return {"error": str(e)}
    rgb, _, _ = _render_frame_rgb(
        frame, frame_color, brightness, contrast, gamma,
        display_min=display_min, display_max=display_max,
    )
    rgb = draw_measure_overlay(rgb, measure)
    _ensure_exports_dir()
    out_name = "mosaic_stitch.png"
    out_path = os.path.join(_EXPORTS_DIR, out_name)
    if not _save_rgb_png(out_path, rgb):
        return {"error": "No image library available (cv2 or PIL required)"}
    return {"ok": True, "filename": out_name}


@expose
def cam_npy_preview(filename, frame_idx=0, brightness=0, contrast=100, gamma=1.0,
                    subdir=None, display_min=None, display_max=None):
    """Return a base64 JPEG preview of an image file.

    For 3D arrays (video/timelapse), frame_idx selects which frame.
    Reads pseudo-color from experiment.json if available.
    brightness/contrast/gamma allow viewer-side image adjustments.
    display_min/display_max: lock display range to prevent brightness flicker.
    subdir: optional relative path under _base_save_dir.
    """
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    frame_idx = int(frame_idx)
    try:
        frame, frame_idx, n_frames, shape = _get_tiff_frame(path, frame_idx)
    except _UnsupportedTiffShape as e:
        return {"error": f"Unsupported array shape: {e.shape}"}
    except Exception as e:
        return {"error": f"Cannot load: {e}"}

    brightness = float(brightness)
    contrast = float(contrast)
    gamma = float(gamma)

    meta_entry = _get_capture_entry(path)
    meta_color = meta_entry.get("color", "none") if meta_entry else "none"
    meta_colors = meta_entry.get("colors") if meta_entry else None
    meta_channels = meta_entry.get("channels") if meta_entry else None

    if meta_colors and frame_idx < len(meta_colors):
        frame_color = meta_colors[frame_idx]
    else:
        frame_color = meta_color
    frame_scale = meta_entry.get("scale") if meta_entry else None
    if meta_channels and frame_idx < len(meta_channels):
        channel = meta_channels[frame_idx]
        if isinstance(channel, dict) and isinstance(channel.get("scale"), dict):
            frame_scale = channel["scale"]

    dmin = float(display_min) if display_min is not None else None
    dmax = float(display_max) if display_max is not None else None
    u8, used_lo, used_hi = _apply_bcg(
        frame, brightness, contrast, gamma, max_dim=1200,
        display_min=dmin, display_max=dmax,
        pseudo_color=_PSEUDO_COLOR_MAP.get(frame_color),
    )
    quality = 90
    if _HAS_CV2:
        if u8.ndim == 3:
            u8 = cv2.cvtColor(u8, cv2.COLOR_RGB2BGR)
        ok, buf = cv2.imencode(".jpg", u8,
                               [cv2.IMWRITE_JPEG_QUALITY, quality])
        if ok:
            b64 = base64.b64encode(buf.tobytes()).decode("ascii")
        else:
            b64 = _frame_to_base64(frame, quality=quality, max_dim=1200)
    elif _HAS_PIL:
        pil_mode = "RGB" if u8.ndim == 3 else "L"
        img = _PILImage.fromarray(u8, mode=pil_mode)
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=quality)
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    else:
        b64 = _frame_to_base64(frame, quality=quality, max_dim=1200)
    result = {
        "image": b64,
        "width": int(frame.shape[1]),
        "height": int(frame.shape[0]),
        "n_frames": n_frames,
        "frame_idx": frame_idx,
        "shape": [int(d) for d in shape],
        "color": frame_color,
        "display_min": used_lo,
        "display_max": used_hi,
    }
    if meta_colors:
        result["colors"] = meta_colors
    if meta_channels:
        result["channels"] = meta_channels
    if frame_scale:
        result["scale"] = frame_scale
    return result


@expose
def cam_display_mode(mode=None):
    """Get or set display mode ('auto' or 'locked')."""
    global _disp_mode
    if mode is not None:
        if mode not in ("auto", "locked"):
            return {"error": "mode must be 'auto' or 'locked'"}
        _disp_mode = mode
        if mode == "auto":
            global _disp_vmin, _disp_vmax
            _disp_vmin, _disp_vmax = 0.0, 65535.0
            _reset_auto_level_state()
    return {"mode": _disp_mode, "vmin": round(_disp_vmin), "vmax": round(_disp_vmax),
            "gamma": _disp_gamma}


@expose
def cam_auto_adjust():
    """One-shot: compute display range from current frame and lock it."""
    global _disp_mode, _disp_vmin, _disp_vmax, _disp_levels_initialized
    frame = _latest_raw_frame
    if frame is None:
        if _hcam is None:
            return {"error": "Camera not connected"}
        try:
            frame = snap()
        except Exception as e:
            return {"error": str(e)}
    lo, hi = _auto_range(frame)
    if hi <= lo:
        hi = lo + 1
    _disp_vmin, _disp_vmax = lo, hi
    _disp_levels_initialized = True
    _disp_mode = "locked"
    return {"mode": "locked", "vmin": round(lo), "vmax": round(hi), "gamma": _disp_gamma}


@expose
def cam_get_histogram(bins=256):
    """Return histogram of the latest live frame for display widget."""
    frame = _latest_raw_frame
    if frame is None:
        return {"error": "No frame available"}
    bins = int(bins)
    flat = frame.ravel()
    sub = flat[::max(1, flat.size // 100000)]
    data_min, data_max = int(sub.min()), int(sub.max())
    if data_max <= data_min:
        data_max = data_min + 1
    hist, edges = np.histogram(sub, bins=bins, range=(data_min, data_max))
    return {
        "hist": hist.tolist(),
        "min": data_min,
        "max": data_max,
        "vmin": round(_disp_vmin),
        "vmax": round(_disp_vmax),
        "mode": _disp_mode,
    }


@expose
def cam_set_display_range(vmin, vmax):
    """Manually set display min/max and lock."""
    global _disp_mode, _disp_vmin, _disp_vmax, _disp_levels_initialized
    _disp_vmin = float(vmin)
    _disp_vmax = float(vmax)
    _disp_levels_initialized = True
    _disp_mode = "locked"
    return {"mode": "locked", "vmin": round(_disp_vmin), "vmax": round(_disp_vmax),
            "gamma": _disp_gamma}


@expose
def cam_get_display_range():
    """Return current display range, mode, and gamma."""
    return {"mode": _disp_mode, "vmin": round(_disp_vmin), "vmax": round(_disp_vmax),
            "gamma": _disp_gamma}


@expose
def cam_set_gamma(gamma):
    """Set gamma correction (>1 darkens midtones, <1 brightens). Range: 0.2–5.0."""
    global _disp_gamma
    gamma = float(gamma)
    gamma = max(0.2, min(5.0, gamma))
    _disp_gamma = round(gamma, 2)
    return {"gamma": _disp_gamma}


@expose
def cam_get_gamma():
    return {"gamma": _disp_gamma}


@expose
def cam_set_brightness(val):
    global _disp_brightness
    _disp_brightness = max(-100, min(100, int(val)))
    return {"brightness": _disp_brightness}


@expose
def cam_set_contrast(val):
    global _disp_contrast
    _disp_contrast = max(-100, min(100, int(val)))
    return {"contrast": _disp_contrast}


@expose
def cam_reset_display():
    """Reset brightness, contrast, and gamma to defaults."""
    global _disp_brightness, _disp_contrast, _disp_gamma, _disp_mode, _disp_vmin, _disp_vmax
    _disp_brightness = 0
    _disp_contrast = 0
    _disp_gamma = 1.0
    _disp_mode = "auto"
    _disp_vmin = 0.0
    _disp_vmax = 65535.0
    _reset_auto_level_state()
    return {"brightness": 0, "contrast": 0, "gamma": 1.0}


@expose
def cam_set_pseudo_color(color):
    """Set pseudo-color for display. Valid: none, blue, green, red, cyan, magenta, yellow."""
    global _pseudo_color, _pseudo_color_name
    color = str(color).lower().strip()
    if color not in _PSEUDO_COLOR_MAP:
        return {"error": f"Unknown color '{color}'. Valid: {', '.join(_PSEUDO_COLOR_MAP)}"}
    _pseudo_color = _PSEUDO_COLOR_MAP[color]
    _pseudo_color_name = color
    return {"color": _pseudo_color_name}


@expose
def cam_get_pseudo_color():
    return {"color": _pseudo_color_name}


# ── Export (image + video) ───────────────────────────────────────────────────

_EXPORTS_DIR = os.path.join(os.path.dirname(__file__), "..", "exports")


def _ensure_exports_dir():
    os.makedirs(_EXPORTS_DIR, exist_ok=True)


def draw_measure_overlay(rgb, measure):
    """Burn a two-point measurement onto an RGB image."""
    if not isinstance(measure, dict) or rgb is None or rgb.ndim != 3:
        return rgb
    try:
        x1 = float(measure["x1"])
        y1 = float(measure["y1"])
        x2 = float(measure["x2"])
        y2 = float(measure["y2"])
    except (KeyError, TypeError, ValueError):
        return rgb
    h, w = rgb.shape[:2]
    if h < 2 or w < 2:
        return rgb
    p1 = (int(round(x1 * (w - 1))), int(round(y1 * (h - 1))))
    p2 = (int(round(x2 * (w - 1))), int(round(y2 * (h - 1))))
    label = str(measure.get("label") or "")
    thickness = max(2, int(round(min(h, w) / 500)))
    radius = max(4, thickness * 2)
    yellow = (251, 191, 36)
    black = (20, 16, 8)
    out = np.ascontiguousarray(rgb.copy())
    if _HAS_CV2:
        cv2.line(out, p1, p2, black, thickness + 2, cv2.LINE_AA)
        cv2.line(out, p1, p2, yellow, thickness, cv2.LINE_AA)
        for point in (p1, p2):
            cv2.circle(out, point, radius, black, -1, cv2.LINE_AA)
            cv2.circle(out, point, max(1, radius - 1), yellow, -1, cv2.LINE_AA)
        if label:
            font = cv2.FONT_HERSHEY_SIMPLEX
            scale = max(0.5, min(h, w) / 700.0)
            (tw, th), _ = cv2.getTextSize(label, font, scale, max(1, thickness))
            tx = int((p1[0] + p2[0]) / 2 - tw / 2)
            ty = int((p1[1] + p2[1]) / 2 - max(12, thickness * 6))
            cv2.putText(out, label, (tx, ty), font, scale, black,
                        thickness + 2, cv2.LINE_AA)
            cv2.putText(out, label, (tx, ty), font, scale, yellow,
                        max(1, thickness), cv2.LINE_AA)
        return out
    if _HAS_PIL:
        from PIL import ImageDraw
        img = _PILImage.fromarray(out, mode="RGB")
        draw = ImageDraw.Draw(img)
        draw.line([p1, p2], fill=black, width=thickness + 2)
        draw.line([p1, p2], fill=yellow, width=max(1, thickness))
        for point in (p1, p2):
            box = [point[0] - radius, point[1] - radius,
                   point[0] + radius, point[1] + radius]
            draw.ellipse(box, fill=yellow, outline=black)
        if label:
            mx = (p1[0] + p2[0]) // 2
            my = (p1[1] + p2[1]) // 2 - 12
            draw.text((mx, my), label, fill=yellow)
        return np.asarray(img)
    return out


def _save_rgb_png(path, rgb):
    if _HAS_CV2:
        cv2.imwrite(path, cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR))
        return True
    if _HAS_PIL:
        _PILImage.fromarray(rgb, mode="RGB").save(path)
        return True
    return False


def _find_ffmpeg():
    """Locate FFmpeg, including its common WinGet installation directory."""
    path = shutil.which("ffmpeg")
    if path:
        return path
    if os.name == "nt":
        winget = os.path.expandvars(
            r"%LOCALAPPDATA%\Microsoft\WinGet\Packages"
        )
        if os.path.isdir(winget):
            for root, _dirs, files in os.walk(winget):
                if "ffmpeg.exe" in files:
                    return os.path.join(root, "ffmpeg.exe")
    return None


_FFMPEG = _find_ffmpeg()


def _encode_h264_mp4(out_path, fps, frame_w, frame_h, frames):
    """Encode RGB frames as macOS-compatible H.264/yuv420p MP4."""
    if not _FFMPEG:
        raise RuntimeError(
            "FFmpeg is required for MP4 export but was not found"
        )

    fps = max(1, int(fps))
    frame_w, frame_h = int(frame_w), int(frame_h)
    cmd = [
        _FFMPEG,
        "-y",
        "-hide_banner",
        "-loglevel", "error",
        "-f", "rawvideo",
        "-pix_fmt", "rgb24",
        "-s:v", f"{frame_w}x{frame_h}",
        "-r", str(fps),
        "-i", "pipe:0",
        "-an",
        "-c:v", "libx264",
        "-preset", "medium",
        "-crf", "18",
        "-vf", "pad=ceil(iw/2)*2:ceil(ih/2)*2",
        "-pix_fmt", "yuv420p",
        "-color_range", "tv",
        "-colorspace", "bt709",
        "-color_primaries", "bt709",
        "-color_trc", "bt709",
        "-movflags", "+faststart",
        out_path,
    ]
    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.PIPE,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    written = 0
    write_error = None
    try:
        for frame in frames:
            rgb = np.asarray(frame, dtype=np.uint8)
            if rgb.shape != (frame_h, frame_w, 3):
                raise ValueError(
                    f"MP4 frame has shape {rgb.shape}; expected "
                    f"{(frame_h, frame_w, 3)}"
                )
            proc.stdin.write(np.ascontiguousarray(rgb).tobytes())
            written += 1
    except Exception as exc:
        write_error = exc
    finally:
        if proc.stdin:
            try:
                proc.stdin.close()
            except Exception:
                pass

    stderr = proc.stderr.read().decode(errors="replace") if proc.stderr else ""
    return_code = proc.wait()
    if write_error is not None or return_code != 0 or written == 0:
        try:
            os.remove(out_path)
        except OSError:
            pass
        detail = str(write_error) if write_error is not None else stderr.strip()
        raise RuntimeError(detail or "FFmpeg did not encode any frames")
    return written


def _render_frame_rgb(frame, color_name, brightness=0, contrast=100, gamma=1.0,
                      display_min=None, display_max=None):
    """Render a uint16 frame to an 8-bit RGB numpy array (H, W, 3).

    Returns (rgb_array, lo, hi).
    """
    global _pseudo_color, _pseudo_color_name
    prev_color, prev_name = _pseudo_color, _pseudo_color_name
    _pseudo_color = _PSEUDO_COLOR_MAP.get(color_name)
    _pseudo_color_name = color_name
    try:
        img, lo, hi = _apply_bcg(frame, brightness, contrast, gamma,
                                 max_dim=0, display_min=display_min,
                                 display_max=display_max)
    finally:
        _pseudo_color, _pseudo_color_name = prev_color, prev_name
    if img.ndim == 2:
        img = np.stack([img, img, img], axis=-1)
    return img, lo, hi


def _render_merge_rgb(arr, meta_colors, weights, gamma, ranges=None):
    """Render a multi-channel stack (C, H, W) to merged RGB (H, W, 3).

    Returns (rgb_array, computed_ranges).
    """
    n_ch, h, w = arr.shape
    if weights is None:
        weights = [1.0] * n_ch
    computed = []
    canvas = np.zeros((h, w, 3), dtype=np.float64)
    for i in range(n_ch):
        frame = arr[i].astype(np.float64)
        if ranges and i < len(ranges) and ranges[i] is not None:
            lo, hi = float(ranges[i][0]), float(ranges[i][1])
        else:
            lo, hi = _auto_range(frame)
        if hi <= lo:
            hi = lo + 1
        computed.append([lo, hi])
        if weights[i] <= 0:
            continue
        norm = np.clip((frame - lo) / (hi - lo), 0, 1)
        c_name = (meta_colors[i] if meta_colors and i < len(meta_colors)
                  else "none")
        rgb = _PSEUDO_COLOR_MAP.get(c_name)
        if rgb:
            for ch in range(3):
                canvas[:, :, ch] += norm * (rgb[ch] / 255.0) * weights[i]
        else:
            for ch in range(3):
                canvas[:, :, ch] += norm * weights[i]
    if gamma != 1.0:
        canvas = np.power(np.clip(canvas, 0, 1), gamma)
    else:
        canvas = np.clip(canvas, 0, 1)
    return (canvas * 255).astype(np.uint8), computed


@expose
def cam_export_image(filename, frame_idx=0, brightness=0, contrast=100,
                     gamma=1.0, subdir=None, display_min=None,
                     display_max=None, measure=None):
    """Export the currently viewed frame as a full-resolution PNG."""
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    try:
        arr = tifffile.imread(path)
    except Exception as e:
        return {"error": f"Cannot load: {e}"}

    frame_idx = int(frame_idx)
    meta_color, meta_colors = _get_capture_meta(path)

    if arr.ndim == 2:
        frame = arr
    elif arr.ndim == 3:
        frame = arr[min(frame_idx, arr.shape[0] - 1)]
    else:
        return {"error": f"Unsupported shape: {arr.shape}"}

    if meta_colors and frame_idx < len(meta_colors):
        color = meta_colors[frame_idx]
    else:
        color = meta_color

    rgb, _, _ = _render_frame_rgb(
        frame, color, brightness, contrast, gamma,
        display_min=display_min, display_max=display_max,
    )
    rgb = draw_measure_overlay(rgb, measure)

    _ensure_exports_dir()
    stem = os.path.splitext(filename)[0]
    if arr.ndim == 3:
        out_name = f"{stem}_f{frame_idx}.png"
    else:
        out_name = f"{stem}.png"
    out_path = os.path.join(_EXPORTS_DIR, out_name)

    if not _save_rgb_png(out_path, rgb):
        return {"error": "No image library available (cv2 or PIL required)"}

    return {"ok": True, "filename": out_name}


@expose
def cam_export_merge_image(filename, weights=None, gamma=1.0, subdir=None,
                           measure=None):
    """Export the current merged stack view as a full-resolution PNG."""
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    try:
        arr = tifffile.imread(path)
    except Exception as e:
        return {"error": f"Cannot load: {e}"}
    if arr.ndim != 3 or arr.shape[0] < 2:
        return {"error": "Need a multi-channel stack"}

    _, meta_colors = _get_capture_meta(path)
    gamma = float(gamma)
    if weights:
        weights = [float(x) for x in weights]

    rgb, _ = _render_merge_rgb(arr, meta_colors, weights, gamma)
    rgb = draw_measure_overlay(rgb, measure)

    _ensure_exports_dir()
    stem = os.path.splitext(filename)[0]
    out_name = f"{stem}_merge.png"
    out_path = os.path.join(_EXPORTS_DIR, out_name)

    if not _save_rgb_png(out_path, rgb):
        return {"error": "No image library available"}

    return {"ok": True, "filename": out_name}


@expose
def cam_export_mp4(filename, fps=10, brightness=0, contrast=100, gamma=1.0,
                   subdir=None, display_min=None, display_max=None):
    """Export a video or timelapse .tif as an MP4 with display adjustments."""
    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    path = os.path.join(base, filename)
    if not os.path.isfile(path):
        return {"error": f"File not found: {filename}"}
    try:
        arr = tifffile.imread(path)
    except Exception as e:
        return {"error": f"Cannot load: {e}"}
    if arr.ndim != 3 or arr.shape[0] < 2:
        return {"error": "Need a multi-frame file (video/timelapse)"}

    meta_color, _ = _get_capture_meta(path)
    n_frames, h, w = arr.shape
    fps = int(fps)

    first_rgb, lo, hi = _render_frame_rgb(
        arr[0], meta_color, brightness, contrast, gamma,
        display_min=display_min, display_max=display_max,
    )
    frame_h, frame_w = first_rgb.shape[:2]

    _ensure_exports_dir()
    stem = os.path.splitext(filename)[0]
    out_name = f"{stem}.mp4"
    out_path = os.path.join(_EXPORTS_DIR, out_name)

    try:
        def rendered_frames():
            yield first_rgb
            for i in range(1, n_frames):
                rgb, _, _ = _render_frame_rgb(
                    arr[i], meta_color, brightness, contrast, gamma,
                    display_min=lo, display_max=hi,
                )
                yield rgb

        written = _encode_h264_mp4(
            out_path, fps, frame_w, frame_h, rendered_frames()
        )
    except Exception as e:
        return {"error": f"MP4 export failed: {e}"}

    return {
        "ok": True,
        "filename": out_name,
        "frames": written,
        "codec": "H.264",
        "pixel_format": "yuv420p",
    }


@expose
def cam_export_stack_tl_mp4(filenames, channel=0, fps=2, brightness=0,
                            contrast=100, gamma=1.0, subdir=None,
                            display_min=None, display_max=None):
    """Export a stack timelapse (single channel across files) as MP4."""
    if not filenames or len(filenames) < 2:
        return {"error": "Need at least 2 stack files"}

    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    fps = int(fps)
    channel = int(channel)

    first_path = os.path.join(base, filenames[0])
    if not os.path.isfile(first_path):
        return {"error": f"File not found: {filenames[0]}"}
    first_arr = tifffile.imread(first_path)
    if first_arr.ndim != 3:
        return {"error": "Files must be multi-channel stacks"}
    first_entry = _get_capture_entry(first_path)
    meta_colors = first_entry.get("colors")
    first_channels = first_entry.get("channels") or []
    identity = None
    if channel < len(first_channels):
        identity = _stack_channel_identity(first_channels[channel])
    color = (meta_colors[channel] if meta_colors and channel < len(meta_colors)
             else "none")
    if identity and identity[2]:
        color = identity[2]
    frame = first_arr[min(channel, first_arr.shape[0] - 1)]
    first_rgb, lo, hi = _render_frame_rgb(
        frame, color, brightness, contrast, gamma,
        display_min=display_min, display_max=display_max,
    )
    frame_h, frame_w = first_rgb.shape[:2]

    _ensure_exports_dir()
    out_name = _next_name(f"stack_tl_ch{channel}", ext=".mp4", directory=_EXPORTS_DIR)
    out_path = os.path.join(_EXPORTS_DIR, out_name)

    try:
        def rendered_frames():
            yield first_rgb
            for fn in filenames[1:]:
                p = os.path.join(base, fn)
                if not os.path.isfile(p):
                    continue
                arr = tifffile.imread(p)
                if arr.ndim != 3:
                    continue
                entry = _get_capture_entry(p)
                mc = entry.get("colors")
                chs = entry.get("channels") or []
                ch_idx = _match_stack_channel_index(chs, identity, channel)
                c = (mc[ch_idx] if mc and ch_idx < len(mc) else "none")
                f = arr[min(ch_idx, arr.shape[0] - 1)]
                rgb, _, _ = _render_frame_rgb(
                    f, c, brightness, contrast, gamma,
                    display_min=lo, display_max=hi,
                )
                yield rgb

        written = _encode_h264_mp4(
            out_path, fps, frame_w, frame_h, rendered_frames()
        )
    except Exception as e:
        return {"error": f"MP4 export failed: {e}"}

    return {
        "ok": True,
        "filename": out_name,
        "frames": written,
        "codec": "H.264",
        "pixel_format": "yuv420p",
    }


@expose
def cam_export_merge_mp4(filenames, weights=None, merge_gamma=1.0, fps=2,
                         subdir=None):
    """Export a merged stack timelapse as MP4."""
    if not filenames or len(filenames) < 2:
        return {"error": "Need at least 2 stack files"}

    base = os.path.normpath(_base_save_dir) if subdir else os.path.normpath(_save_dir)
    if subdir:
        base = os.path.join(base, subdir)
    fps = int(fps)
    merge_gamma = float(merge_gamma)
    if weights:
        weights = [float(x) for x in weights]

    first_path = os.path.join(base, filenames[0])
    if not os.path.isfile(first_path):
        return {"error": f"File not found: {filenames[0]}"}
    first_arr = tifffile.imread(first_path)
    if first_arr.ndim != 3:
        return {"error": "Files must be multi-channel stacks"}
    _, meta_colors = _get_capture_meta(first_path)

    first_rgb, locked_ranges = _render_merge_rgb(first_arr, meta_colors,
                                                 weights, merge_gamma)
    frame_h, frame_w = first_rgb.shape[:2]

    _ensure_exports_dir()
    out_name = _next_name("stack_tl_merge", ext=".mp4", directory=_EXPORTS_DIR)
    out_path = os.path.join(_EXPORTS_DIR, out_name)

    try:
        def rendered_frames():
            yield first_rgb
            for fn in filenames[1:]:
                p = os.path.join(base, fn)
                if not os.path.isfile(p):
                    continue
                arr = tifffile.imread(p)
                if arr.ndim != 3:
                    continue
                _, mc = _get_capture_meta(p)
                rgb, _ = _render_merge_rgb(
                    arr, mc or meta_colors, weights, merge_gamma,
                    ranges=locked_ranges,
                )
                yield rgb

        written = _encode_h264_mp4(
            out_path, fps, frame_w, frame_h, rendered_frames()
        )
    except Exception as e:
        return {"error": f"MP4 export failed: {e}"}

    return {
        "ok": True,
        "filename": out_name,
        "frames": written,
        "codec": "H.264",
        "pixel_format": "yuv420p",
    }
