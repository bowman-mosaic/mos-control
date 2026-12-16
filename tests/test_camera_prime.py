"""Readout programming that a power-cycled CoolSNAP needs before it will stream."""

import os
import sys
import threading

import numpy as np
import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from modules import pvcam_raw as pvc


def _macro(cls, typ, idx):
    return (cls << 16) + (typ << 24) + idx


def test_readout_param_ids_match_pvcam_header():
    assert pvc.PARAM_READOUT_PORT == _macro(2, 9, 247)
    assert pvc.PARAM_GAIN_INDEX == _macro(2, 1, 512)
    assert pvc.PARAM_SPDTAB_INDEX == _macro(2, 1, 513)
    assert pvc.PARAM_CLEAR_MODE == _macro(2, 9, 523)
    assert pvc.PARAM_EXP_RES_INDEX == _macro(3, 6, 4)
    assert pvc.PARAM_EXPOSURE_MODE == _macro(2, 9, 535)
    assert pvc.EXP_RES_ONE_MILLISEC == 0
    assert pvc.CLEAR_PRE_EXPOSURE == 1


def _install_prime_fakes(monkeypatch, sets, *, speed=1, gain=2, cycles=0,
                         port=10, fail_gain=None):
    """fail_gain: None, 'all', or 'keep-default' (value 1 still succeeds)."""
    monkeypatch.setattr(pvc, "param_available", lambda h, p: True)

    writable = {
        pvc.PARAM_READOUT_PORT, pvc.PARAM_SPDTAB_INDEX, pvc.PARAM_GAIN_INDEX,
        pvc.PARAM_EXP_RES_INDEX,
        pvc.PARAM_EXPOSURE_MODE,
        pvc.PARAM_CLEAR_MODE,
        pvc.PARAM_CLEAR_CYCLES,
        pvc.PARAM_SHTR_OPEN_MODE,
    }
    monkeypatch.setattr(pvc, "param_writable", lambda h, p: p in writable)
    monkeypatch.setattr(
        pvc, "_enum_param_value",
        lambda h, p, index: port if p == pvc.PARAM_READOUT_PORT and index == 0 else None,
    )

    def get_int16(h, p, attr=pvc.ATTR_CURRENT):
        if p == pvc.PARAM_SPDTAB_INDEX:
            return speed
        if p == pvc.PARAM_GAIN_INDEX and attr == pvc.ATTR_DEFAULT:
            return gain
        raise AssertionError((p, attr))

    monkeypatch.setattr(pvc, "get_param_int16", get_int16)
    monkeypatch.setattr(
        pvc, "get_param_uns16",
        lambda h, p, attr=pvc.ATTR_CURRENT: cycles,
    )

    def set_value(h, p, v):
        if p == pvc.PARAM_GAIN_INDEX and fail_gain == "all":
            raise RuntimeError("gain rejected")
        if p == pvc.PARAM_GAIN_INDEX and fail_gain == "keep-default" and v != 1:
            raise RuntimeError("default gain rejected")
        sets.append((p, v))

    monkeypatch.setattr(pvc, "set_param_value", set_value)
    reset = []
    monkeypatch.setattr(pvc, "pp_reset", lambda h: reset.append(h) or True)
    return reset


def test_prime_writes_port_then_speed_then_gain(monkeypatch):
    sets = []
    reset = _install_prime_fakes(monkeypatch, sets, cycles=0)
    pvc.prime_camera(7)

    ids = [param for param, _ in sets]
    assert ids.index(pvc.PARAM_READOUT_PORT) < ids.index(pvc.PARAM_SPDTAB_INDEX)
    assert ids.index(pvc.PARAM_SPDTAB_INDEX) < ids.index(pvc.PARAM_GAIN_INDEX)
    assert sets[:3] == [
        (pvc.PARAM_READOUT_PORT, 10),
        (pvc.PARAM_SPDTAB_INDEX, 1),
        (pvc.PARAM_GAIN_INDEX, 2),
    ]
    assert (pvc.PARAM_EXP_RES_INDEX, pvc.EXP_RES_ONE_MILLISEC) in sets
    assert (pvc.PARAM_EXPOSURE_MODE, pvc.TIMED_MODE) in sets
    assert (pvc.PARAM_CLEAR_MODE, pvc.CLEAR_PRE_EXPOSURE) in sets
    assert (pvc.PARAM_CLEAR_CYCLES, 2) in sets
    assert (pvc.PARAM_SHTR_OPEN_MODE, pvc.OPEN_PRE_EXPOSURE) in sets
    assert reset == [7]


def test_prime_falls_back_to_gain_one(monkeypatch):
    sets = []
    _install_prime_fakes(monkeypatch, sets, gain=3, fail_gain="keep-default")
    pvc.prime_camera(1)
    assert (pvc.PARAM_GAIN_INDEX, 1) in sets
    assert (pvc.PARAM_GAIN_INDEX, 3) not in sets


def test_prime_raises_when_gain_cannot_be_set(monkeypatch):
    sets = []
    _install_prime_fakes(monkeypatch, sets, fail_gain="all")
    with pytest.raises(RuntimeError, match="gain rejected"):
        pvc.prime_camera(1)


def test_negative_speed_is_replaced_with_zero(monkeypatch):
    sets = []
    _install_prime_fakes(monkeypatch, sets, speed=-1)
    pvc.prime_camera(1)
    assert (pvc.PARAM_SPDTAB_INDEX, 0) in sets


@pytest.mark.parametrize("capable,mode", [(0, pvc.PMODE_NORMAL), (1, pvc.PMODE_FT)])
def test_programs_supported_clocking_mode_before_readout(monkeypatch, capable, mode):
    sets = []
    _install_prime_fakes(monkeypatch, sets)
    writable = pvc.param_writable
    monkeypatch.setattr(pvc, "param_writable", lambda h, p: p == pvc.PARAM_PMODE or writable(h, p))
    monkeypatch.setattr(pvc, "get_param_uns16", lambda h, p: capable)
    pvc.prime_camera(7)
    assert sets[:2] == [(pvc.PARAM_PMODE, mode), (pvc.PARAM_READOUT_PORT, 10)]


def test_pp_reset_failure_does_not_fail_prime(monkeypatch):
    sets = []
    _install_prime_fakes(monkeypatch, sets)

    def boom(h):
        raise RuntimeError("no post processing")

    monkeypatch.setattr(pvc, "pp_reset", boom)
    pvc.prime_camera(1)
    assert sets[0][0] == pvc.PARAM_READOUT_PORT


def test_set_param_value_follows_reported_type(monkeypatch):
    seen = {}

    class Dll:
        def __init__(self, typ):
            self.typ = typ

        def pl_get_param(self, hcam, param_id, attr, ptr):
            assert int(attr.value) == pvc.ATTR_TYPE
            ptr._obj.value = self.typ
            return pvc.PV_OK

        def pl_set_param(self, hcam, param_id, ptr):
            seen["type"] = type(ptr._obj)
            seen["value"] = ptr._obj.value
            return pvc.PV_OK

    monkeypatch.setattr(pvc, "_load_dll", lambda: Dll(pvc.TYPE_INT16))
    pvc.set_param_value(1, pvc.PARAM_SPDTAB_INDEX, 4)
    assert seen == {"type": pvc.int16, "value": 4}

    monkeypatch.setattr(pvc, "_load_dll", lambda: Dll(pvc.TYPE_ENUM))
    pvc.set_param_value(1, pvc.PARAM_READOUT_PORT, 10)
    assert seen == {"type": pvc.int32, "value": 10}


@pytest.fixture
def camera():
    import modules.coolsnap as cs
    saved = (
        cs._hcam, cs._pvc_initialized, cs._sensor_w, cs._sensor_h,
        cs._bit_depth, cs._cam_name_str, cs._verified_camera_name,
        cs._needs_cold_recovery, dict(cs._last_connect_timing),
    )
    cs._hcam = None
    cs._pvc_initialized = False
    cs._verified_camera_name = None
    cs._needs_cold_recovery = False
    cs._last_connect_timing = {}
    yield cs
    (
        cs._hcam, cs._pvc_initialized, cs._sensor_w, cs._sensor_h,
        cs._bit_depth, cs._cam_name_str, cs._verified_camera_name,
        cs._needs_cold_recovery, cs._last_connect_timing,
    ) = saved


def _patch_open(monkeypatch, cs, trace, *, sensor_size=None, prime=None):
    pvc_mod = cs.pvc

    def _sensor(h):
        trace.append(("size", h))
        if sensor_size is not None:
            return sensor_size(h)
        return (1392, 1040)

    def _prime(h):
        trace.append(("prime", h))
        if prime is not None:
            prime(h)

    monkeypatch.setattr(pvc_mod, "sensor_size", _sensor)
    monkeypatch.setattr(pvc_mod, "prime_camera", _prime)
    monkeypatch.setattr(pvc_mod, "init", lambda: trace.append("init"))
    monkeypatch.setattr(pvc_mod, "uninit", lambda: trace.append("uninit"))
    monkeypatch.setattr(pvc_mod, "cam_count", lambda: 1)
    monkeypatch.setattr(pvc_mod, "cam_name", lambda index: "PM1394Cam00")
    monkeypatch.setattr(pvc_mod, "cam_open", lambda name: trace.append(("open", name)) or 7)
    monkeypatch.setattr(pvc_mod, "cam_close", lambda h: trace.append(("close", h)))
    monkeypatch.setattr(pvc_mod, "bit_depth", lambda h: 12)
    monkeypatch.setattr(pvc_mod, "chip_name", lambda h: "ICX285")
    monkeypatch.setattr(pvc_mod, "setup_cont", lambda *args: 1392 * 1040 * 2)
    monkeypatch.setattr(pvc_mod, "start_cont", lambda h, buf, size: trace.append("start"))
    monkeypatch.setattr(pvc_mod, "check_cont_status", lambda h: (pvc.FRAME_AVAILABLE, 0, 1))
    monkeypatch.setattr(pvc_mod, "get_latest_frame", lambda h: trace.append("frame") or 42)
    monkeypatch.setattr(pvc_mod, "frame_to_numpy",
                        lambda ptr, w, h, b: np.zeros((h // b, w // b), np.uint16))
    monkeypatch.setattr(pvc_mod, "abort", lambda h: trace.append("abort"))
    monkeypatch.setattr(pvc_mod, "prime_with_sequence",
                        lambda h, exp, binning: trace.append("warmup"))


def test_connect_primes_before_reading_geometry(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    result = camera.cam_connect()
    assert result["ok"] and result["image"]
    assert trace == [
        "init", ("open", "PM1394Cam00"), ("prime", 7), ("size", 7),
        "start", "frame", "abort",
    ]
    assert camera._hcam == 7
    assert camera.is_connected()


def test_connect_leaves_a_live_handle_alone(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    camera._hcam = 3
    camera.connect()
    assert trace == [("size", 3)]
    assert camera._hcam == 3


def test_connect_reopens_a_dead_handle_and_primes(camera, monkeypatch):
    trace = []

    def sensor_size(h):
        if h == 99:
            raise RuntimeError("unplugged")
        return (1392, 1040)

    _patch_open(monkeypatch, camera, trace, sensor_size=sensor_size)
    camera._hcam = 99
    camera._pvc_initialized = True
    camera.connect()
    assert trace == [
        ("size", 99), ("close", 99), "uninit", "init",
        ("open", "PM1394Cam00"), ("prime", 7), ("size", 7),
        "start", "frame", "abort",
    ]
    assert camera._hcam == 7


def test_connect_closes_the_camera_when_prime_fails(camera, monkeypatch):
    trace = []

    def prime(h):
        raise RuntimeError("readout port rejected")

    _patch_open(monkeypatch, camera, trace, prime=prime)
    with pytest.raises(camera.CamError, match="readout port rejected"):
        camera.connect()
    assert ("close", 7) in trace
    assert camera._hcam is None
    assert not camera.is_connected()


def test_first_failed_readout_reopens_and_delivers_frame(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    statuses = iter([pvc.READOUT_FAILED, 5, pvc.FRAME_AVAILABLE])

    def status(h):
        assert not camera.is_connected()
        return next(statuses), 0, 0

    monkeypatch.setattr(pvc, "check_cont_status", status)
    frame = camera.connect()
    # Dark is a valid delivered image; Connect doesn't require illumination.
    assert frame.shape == (1040, 1392)
    assert trace == [
        "init", ("open", "PM1394Cam00"), ("prime", 7), ("size", 7), "start",
        "abort", ("close", 7), "uninit",
        "init", ("open", "PM1394Cam00"), ("prime", 7), ("size", 7), "warmup", "start",
        "frame", "abort",
    ]


def test_no_first_frame_releases_session_and_allows_later_connect(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    def timeout(*args, **kwargs):
        raise TimeoutError("no frame within timeout")

    with monkeypatch.context() as m:
        m.setattr(pvc, "poll_frame_numpy", timeout)
        assert "no frame within timeout" in camera.cam_connect()["error"]
    assert not camera.is_connected() and not camera._pvc_initialized
    assert trace.count("abort") == trace.count(("close", 7)) == trace.count("uninit") == 2
    assert camera.cam_connect()["ok"]


@pytest.mark.parametrize("result, ending", [(pvc.FRAME_AVAILABLE, "finish"),
                                            (pvc.READOUT_FAILED, "abort")])
def test_sequence_warmup_lifetime(monkeypatch, result, ending):
    trace = []
    class Driver:
        def pl_exp_check_status(self, handle, status, arrived):
            status._obj.value = result
            return pvc.PV_OK

    monkeypatch.setattr(pvc, "_load_dll", Driver)
    monkeypatch.setattr(pvc, "setup_seq", lambda *args: 32)
    monkeypatch.setattr(pvc, "start_seq", lambda h, buf: trace.append(("start", len(buf))))
    monkeypatch.setattr(pvc, "finish_seq", lambda h, buf: trace.append("finish"))
    monkeypatch.setattr(pvc, "abort_quiet", lambda h: trace.append("abort"))
    if result == pvc.READOUT_FAILED:
        with pytest.raises(RuntimeError, match="READOUT_FAILED"):
            pvc.prime_with_sequence(7, 20, 1)
    else:
        pvc.prime_with_sequence(7, 20, 1)
    assert trace == [("start", 32), ending]


def test_live_readout_failure_stops_and_reports_error(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    camera._hcam = 7
    monkeypatch.setattr(camera, "_live_stop", threading.Event())
    monkeypatch.setattr(camera, "_live_exposure_changed", threading.Event())
    monkeypatch.setattr(pvc, "check_cont_status", lambda h: (pvc.READOUT_FAILED, 0, 0))
    monkeypatch.setattr(camera, "push_event", lambda *args: trace.append(args))
    camera._live_loop()
    assert "frame" not in trace
    assert ("onCamStatus", "error", "Live view stopped: PVCAM reported READOUT_FAILED") in trace
    assert trace[-1] == "abort"


def test_warm_reconnect_skips_prime_and_probe_after_verified_connect(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    first = camera.cam_connect()
    assert first["ok"] and first["mode"] == "cold" and first["image"]
    assert "timing_ms" in first and "save_dir" in first

    camera.disconnect()
    trace.clear()

    second = camera.cam_connect()
    assert second["ok"] and second["mode"] == "warm" and second["image"] is None
    assert trace == ["init", ("open", "PM1394Cam00"), ("size", 7)]
    assert camera._needs_cold_recovery is True


def test_warm_reconnect_falls_back_to_cold_connect_on_open_error(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    camera.connect()
    camera.disconnect()
    trace.clear()

    attempts = {"n": 0}

    def flaky_size(h):
        trace.append(("size", h))
        attempts["n"] += 1
        if attempts["n"] == 1:
            raise RuntimeError("stale bus")
        return (1392, 1040)

    monkeypatch.setattr(pvc, "sensor_size", flaky_size)
    result = camera.cam_connect()
    assert result["ok"] and result["mode"] == "cold" and result["image"]
    assert ("prime", 7) in trace and "frame" in trace
    assert camera._needs_cold_recovery is False


def test_warm_reconnect_snap_auto_recovers_after_unplug_while_disconnected(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    camera.connect()
    camera.disconnect()
    camera.connect()
    assert camera._needs_cold_recovery is True
    trace.clear()

    statuses = iter([pvc.READOUT_FAILED, pvc.FRAME_AVAILABLE, pvc.FRAME_AVAILABLE])
    monkeypatch.setattr(pvc, "check_cont_status", lambda h: (next(statuses), 0, 1))

    frame = camera.snap()
    assert frame.shape == (1040, 1392)
    assert camera._needs_cold_recovery is False
    assert ("prime", 7) in trace and "warmup" in trace


def test_warm_reconnect_live_auto_recovers_after_unplug_while_disconnected(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    camera.connect()
    camera.disconnect()
    camera.connect()
    assert camera._needs_cold_recovery is True
    trace.clear()

    stop_ev = threading.Event()
    monkeypatch.setattr(camera, "_live_stop", stop_ev)
    monkeypatch.setattr(camera, "_live_exposure_changed", threading.Event())
    monkeypatch.setattr(camera, "push_event", lambda *args: trace.append(args))

    # First check in live fails (unplugged while disconnected); recovery probe succeeds,
    # then live gets one frame and stops cleanly.
    statuses = iter([pvc.READOUT_FAILED, pvc.FRAME_AVAILABLE, pvc.FRAME_AVAILABLE])
    monkeypatch.setattr(pvc, "check_cont_status", lambda h: (next(statuses), 0, 1))

    def fake_get_frame(h):
        trace.append("frame")
        if trace.count("frame") >= 2:
            stop_ev.set()
        return 42

    monkeypatch.setattr(pvc, "get_latest_frame", fake_get_frame)
    camera._live_loop()
    assert camera._needs_cold_recovery is False
    assert ("prime", 7) in trace and "warmup" in trace
    assert not any(isinstance(x, tuple) and x[0] == "onCamStatus" for x in trace)


def test_cold_retry_uses_fast_binned_warmup_and_shorter_initial_timeout(camera, monkeypatch):
    trace = []
    _patch_open(monkeypatch, camera, trace)
    warmup_args = []
    timeouts = []

    monkeypatch.setattr(pvc, "prime_with_sequence",
                        lambda h, exp, b: warmup_args.append((exp, b)))

    def fake_poll(h, w, hh, b, timeout_s=5.0):
        timeouts.append(timeout_s)
        if len(timeouts) == 1:
            raise TimeoutError("first try stalled")
        return np.zeros((hh // b, w // b), np.uint16)

    monkeypatch.setattr(pvc, "poll_frame_numpy", fake_poll)
    camera._exposure_ms = 250
    frame = camera.connect()
    assert frame.shape == (1040, 1392)
    assert timeouts == [2.0, 5.0]
    assert warmup_args == [(10, 4)]
