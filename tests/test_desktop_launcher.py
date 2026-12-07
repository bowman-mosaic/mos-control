"""Exercise redirected server output the way the Windows shortcut starts it."""

import runpy
import sys
from pathlib import Path


def test_shortcut_can_log_and_finish_a_timeline_pump_action(tmp_path, monkeypatch):
    root = Path(__file__).resolve().parents[1]
    launcher = runpy.run_path(str(root / "launcher.pyw"))
    # Even on a UTF-8 test machine, reproduce the failing Windows parent.
    monkeypatch.setenv("PYTHONIOENCODING", "cp1252:strict")
    action = """
from unittest.mock import Mock
from modules.cavro import _flush_to_port
pump = Mock(volume_ml=1)
_flush_to_port(pump, 2, 100, 'timeline flush')
pump.move_absolute_counts.assert_called_once_with(0, velocity_counts=100, wait=True)
"""
    log_path = tmp_path / "server.log"
    with log_path.open("wb") as log:
        # -c runs the mock action instead of opening a port or any devices.
        proc = launcher["_start_server"](log, [sys.executable, "-c", action])
        code = proc.wait(timeout=20)
    text = log_path.read_text(encoding="utf-8")
    assert code == 0, text
    assert "1.000 mL → port 2" in text
