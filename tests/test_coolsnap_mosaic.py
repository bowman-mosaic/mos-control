"""3×3 mosaic step size and capture sequencing, without a microscope."""

import os
import sys

import numpy as np
import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import modules.coolsnap as coolsnap
import modules.nikon_ti as ti


def test_step_is_one_field_minus_the_overlap():
    # 1392 sensor pixels * 0.645 µm/px = 897.84 µm. 10% overlap leaves 808.056 µm.
    assert coolsnap.mosaic_step_nm(1392, 0.645, 0.1) == 808056
    assert coolsnap.mosaic_step_nm(1000, 1.0, 0) == 1_000_000


def test_stitch_overlaps_tiles_and_matches_the_camera():
    left = np.zeros((4, 6), np.uint16)
    left[:, :] = np.arange(6, dtype=np.uint16)
    right = np.full((4, 6), 10, np.uint16)
    shared = {
        "step_x_nm": 50, "step_y_nm": 100,
        "frame_x_nm": 100, "frame_y_nm": 100,
    }
    # +col is left of this camera, so the left photo is the higher col.
    wide = coolsnap.stitch_mosaic_tiles([
        (left, {**shared, "col": 1, "row": 0}),
        (right, {**shared, "col": 0, "row": 0}),
    ])
    assert wide.shape == (4, 9)
    assert np.array_equal(wide[:, :3], left[:, :3])
    assert np.array_equal(wide[:, 6:], right[:, 3:])
    assert wide[0, 3] == int(round((left[0, 3] + 10) / 2))

    upper = np.full((4, 4), 1, np.uint16)
    lower = np.full((4, 4), 2, np.uint16)
    full = {"step_x_nm": 100, "step_y_nm": 100, "frame_x_nm": 100, "frame_y_nm": 100}
    stacked = coolsnap.stitch_mosaic_tiles([
        (lower, {**full, "col": 0, "row": 0}),
        (upper, {**full, "col": 0, "row": 1}),
    ])
    assert stacked.shape == (8, 4)
    assert np.all(stacked[:4] == 2)
    assert np.all(stacked[4:] == 1)


def _textured_scene(h, w, seed=1):
    rng = np.random.default_rng(seed)
    y, x = np.mgrid[0:h, 0:w]
    scene = (
        8000
        + 5000 * np.sin(x / 6.0)
        + 4000 * np.cos(y / 5.0)
        + 2500 * np.sin((x + 2 * y) / 9.0)
        + rng.integers(-400, 400, (h, w))
    )
    return np.clip(scene, 0, 65535).astype(np.uint16)


def test_stitch_nudges_a_small_overlap_error_and_no_farther():
    scene = _textured_scene(180, 400, seed=3)
    left = scene[:, 0:160]
    right = scene[:, 88:248]
    meta = {"step_x_nm": 96, "step_y_nm": 100, "frame_x_nm": 160, "frame_y_nm": 100}
    stitched = coolsnap.stitch_mosaic_tiles([
        (left, {**meta, "col": 1, "row": 0}),
        (right, {**meta, "col": 0, "row": 0}),
    ])
    # Grid step is 96. The photos actually overlap 8 px tighter than that.
    assert abs(stitched.shape[1] - (160 + 88)) <= 3
    assert abs(int(stitched[90, -4]) - int(scene[90, 244])) < 800

    far = scene[:, 40:200]
    held = coolsnap.stitch_mosaic_tiles([
        (left, {**meta, "col": 1, "row": 0}),
        (far, {**meta, "col": 0, "row": 0}),
    ])
    placed = held.shape[1] - 160
    assert abs(placed - 96) <= coolsnap._MOSAIC_MAX_SHIFT_PX
    assert placed > 50


def test_stitch_puts_each_tile_on_its_recorded_grid_square():
    shared = {
        "step_x_nm": 80, "step_y_nm": 80,
        "frame_x_nm": 100, "frame_y_nm": 100,
    }
    tiles = []
    for col in (-1.5, -0.5, 0.5, 1.5):
        value = int(col * 10 + 20)
        tiles.append((np.full((10, 10), value, np.uint16), {**shared, "col": col, "row": 0}))
    stitched = coolsnap.stitch_mosaic_tiles(tiles)
    # Unique strips: +col is left, so 1.5 … -1.5 from left to right.
    assert np.all(stitched[:, :8] == 35)
    assert np.all(stitched[:, 10:16] == 25)
    assert np.all(stitched[:, -8:] == 5)


def test_tiles_snake_across_a_centered_3x3():
    assert coolsnap.mosaic_tile_offsets() == [
        (-1, 1), (0, 1), (1, 1),
        (1, 0), (0, 0), (-1, 0),
        (-1, -1), (0, -1), (1, -1),
    ]


def test_even_mosaic_puts_the_middle_corner_on_the_current_field():
    tiles = coolsnap.mosaic_tile_offsets(4, 4)
    assert tiles[0] == (-1.5, 1.5)
    cols = sorted({col for col, _ in tiles})
    rows = sorted({row for _, row in tiles})
    assert cols == [-1.5, -0.5, 0.5, 1.5]
    assert rows == [-1.5, -0.5, 0.5, 1.5]
    assert (0, 0) not in tiles
    five = coolsnap.mosaic_tile_offsets(5, 5)
    assert (0, 0) in five
    assert len(five) == 25


def test_capture_saves_nine_tiles_and_returns_to_the_start(monkeypatch, tmp_path):
    moves = []
    monkeypatch.setattr(coolsnap, "_hcam", object())
    monkeypatch.setattr(coolsnap, "_sensor_w", 1000)
    monkeypatch.setattr(coolsnap, "_sensor_h", 800)
    monkeypatch.setattr(coolsnap, "_save_dir", str(tmp_path))
    monkeypatch.setattr(coolsnap, "_experiment_meta", None)
    monkeypatch.setattr(coolsnap, "_MOSAIC_SETTLE_S", 0)
    monkeypatch.setattr(coolsnap, "live_is_active", lambda: False)
    monkeypatch.setattr(coolsnap, "snap", lambda: np.zeros((4, 5), dtype=np.uint16))
    monkeypatch.setattr(
        coolsnap,
        "_capture_scale_metadata",
        lambda *args, **kwargs: {"um_per_pixel_1x": 1.0, "binning": 1},
    )
    monkeypatch.setattr(ti, "is_connected", lambda: True)
    monkeypatch.setattr(ti, "xy_get_position", lambda: {"x": 5_000_000, "y": 7_000_000})
    monkeypatch.setattr(ti, "xy_limits", lambda: {
        "x_min": -50_000_000, "x_max": 50_000_000,
        "y_min": -50_000_000, "y_max": 50_000_000,
    })
    monkeypatch.setattr(ti, "x_move_relative", lambda nm: moves.append(("x", int(nm))))
    monkeypatch.setattr(ti, "y_move_relative", lambda nm: moves.append(("y", int(nm))))

    result = coolsnap.capture_mosaic(overlap=0)

    assert result["count"] == 9
    assert result["cancelled"] is False
    assert result["step_x_nm"] == 1_000_000
    assert result["step_y_nm"] == 800_000
    assert [path.name for path in sorted(tmp_path.glob("mosaic_*.tif"), key=lambda p: p.name)] == [
        f"mosaic_{n}.tif" for n in range(1, 10)
    ]
    # First step is one field left and one field up. The last step returns home.
    assert moves[0] == ("x", -1_000_000)
    assert moves[1] == ("y", 800_000)
    assert moves[-2] == ("x", -1_000_000)
    assert moves[-1] == ("y", 800_000)


def test_even_capture_offsets_the_middle_corner_from_the_current_field(monkeypatch, tmp_path):
    moves = []
    monkeypatch.setattr(coolsnap, "_hcam", object())
    monkeypatch.setattr(coolsnap, "_sensor_w", 1000)
    monkeypatch.setattr(coolsnap, "_sensor_h", 800)
    monkeypatch.setattr(coolsnap, "_save_dir", str(tmp_path))
    monkeypatch.setattr(coolsnap, "_experiment_meta", None)
    monkeypatch.setattr(coolsnap, "_MOSAIC_SETTLE_S", 0)
    monkeypatch.setattr(coolsnap, "live_is_active", lambda: False)
    monkeypatch.setattr(coolsnap, "snap", lambda: np.zeros((4, 5), dtype=np.uint16))
    monkeypatch.setattr(
        coolsnap,
        "_capture_scale_metadata",
        lambda *args, **kwargs: {"um_per_pixel_1x": 1.0, "binning": 1},
    )
    monkeypatch.setattr(ti, "is_connected", lambda: True)
    monkeypatch.setattr(ti, "xy_get_position", lambda: {"x": 0, "y": 0})
    monkeypatch.setattr(ti, "xy_limits", lambda: {
        "x_min": -50_000_000, "x_max": 50_000_000,
        "y_min": -50_000_000, "y_max": 50_000_000,
    })
    monkeypatch.setattr(ti, "x_move_relative", lambda nm: moves.append(("x", int(nm))))
    monkeypatch.setattr(ti, "y_move_relative", lambda nm: moves.append(("y", int(nm))))

    result = coolsnap.capture_mosaic(4, 4, overlap=0)

    assert result["count"] == 16
    assert moves[0] == ("x", -1_500_000)
    assert moves[1] == ("y", 1_200_000)


def test_even_grid_stitches_without_a_center_tile():
    tiles = []
    for col, row in coolsnap.mosaic_tile_offsets(4, 4):
        tiles.append((
            np.full((10, 12), 80, np.uint16),
            {
                "col": col,
                "row": row,
                "step_x_nm": 9_000,
                "step_y_nm": 8_000,
                "frame_x_nm": 12_000,
                "frame_y_nm": 10_000,
            },
        ))
    stitched = coolsnap.stitch_mosaic_tiles(tiles)
    assert stitched.shape[1] > 12
    assert stitched.shape[0] > 10


def test_cancel_stops_between_tiles_and_still_returns_home(monkeypatch, tmp_path):
    moves = []
    monkeypatch.setattr(coolsnap, "_hcam", object())
    monkeypatch.setattr(coolsnap, "_sensor_w", 100)
    monkeypatch.setattr(coolsnap, "_sensor_h", 100)
    monkeypatch.setattr(coolsnap, "_save_dir", str(tmp_path))
    monkeypatch.setattr(coolsnap, "_experiment_meta", None)
    monkeypatch.setattr(coolsnap, "_MOSAIC_SETTLE_S", 0)
    monkeypatch.setattr(coolsnap, "live_is_active", lambda: False)
    monkeypatch.setattr(
        coolsnap,
        "_capture_scale_metadata",
        lambda *args, **kwargs: {"um_per_pixel_1x": 1.0},
    )

    def snap_and_cancel():
        coolsnap.mosaic_cancel()
        return np.zeros((2, 2), dtype=np.uint16)

    monkeypatch.setattr(coolsnap, "snap", snap_and_cancel)
    monkeypatch.setattr(ti, "is_connected", lambda: True)
    monkeypatch.setattr(ti, "xy_get_position", lambda: {"x": 0, "y": 0})
    monkeypatch.setattr(ti, "xy_limits", lambda: None)
    monkeypatch.setattr(ti, "x_move_relative", lambda nm: moves.append(("x", int(nm))))
    monkeypatch.setattr(ti, "y_move_relative", lambda nm: moves.append(("y", int(nm))))

    result = coolsnap.capture_mosaic(overlap=0)

    assert result["cancelled"] is True
    assert result["count"] == 1
    assert moves[-2:] == [("x", 100_000), ("y", -100_000)]


def test_frame_size_sets_the_mosaic_step():
    # 1392 × 1040 sensor at 3.257 µm/px is a 4.534 × 3.387 mm field.
    frame_x, frame_y = coolsnap.mosaic_frame_nm(1392, 1040, 3.257046650123691)
    assert frame_x == 4_533_809
    assert frame_y == 3_387_329
    assert coolsnap.mosaic_step_nm(1392, 3.257046650123691, 0.1) == int(round(frame_x * 0.9))
    assert coolsnap.mosaic_step_nm(1040, 3.257046650123691, 0.1) == int(round(frame_y * 0.9))


def test_mosaic_steps_one_frame_even_when_drive_limits_are_tiny(monkeypatch, tmp_path):
    moves = []
    monkeypatch.setattr(coolsnap, "_hcam", object())
    monkeypatch.setattr(coolsnap, "_sensor_w", 1000)
    monkeypatch.setattr(coolsnap, "_sensor_h", 800)
    monkeypatch.setattr(coolsnap, "_save_dir", str(tmp_path))
    monkeypatch.setattr(coolsnap, "_experiment_meta", None)
    monkeypatch.setattr(coolsnap, "_MOSAIC_SETTLE_S", 0)
    monkeypatch.setattr(coolsnap, "live_is_active", lambda: False)
    monkeypatch.setattr(coolsnap, "snap", lambda: np.zeros((4, 5), dtype=np.uint16))
    monkeypatch.setattr(
        coolsnap,
        "_capture_scale_metadata",
        lambda *args, **kwargs: {"um_per_pixel_1x": 1.0},
    )
    monkeypatch.setattr(ti, "is_connected", lambda: True)
    monkeypatch.setattr(ti, "xy_get_position", lambda: {"x": 0, "y": 0})
    monkeypatch.setattr(ti, "xy_limits", lambda: {
        "x_min": -550_000, "x_max": 550_000,
        "y_min": -550_000, "y_max": 550_000,
    })
    monkeypatch.setattr(ti, "x_move_relative", lambda nm: moves.append(("x", int(nm))))
    monkeypatch.setattr(ti, "y_move_relative", lambda nm: moves.append(("y", int(nm))))

    result = coolsnap.capture_mosaic(overlap=0)

    assert result["count"] == 9
    assert result["frame_x_nm"] == 1_000_000
    assert result["frame_y_nm"] == 800_000
    assert moves[0] == ("x", -1_000_000)
    assert moves[1] == ("y", 800_000)
