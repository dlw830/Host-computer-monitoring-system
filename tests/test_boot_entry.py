import time
import unittest
from unittest.mock import patch, MagicMock

from serial import SerialException

from upgrade_ui import Task
from universal import Cancelled


class EntryTests(unittest.TestCase):
    def probe(self, entry, short=False):
        events = []
        port = MagicMock()
        port.out_waiting = 0
        port.is_open = False
        port.open.side_effect = lambda: setattr(port, "is_open", True)

        def write(frame):
            events.append((frame, time.monotonic()))
            return len(frame) - int(short)

        port.write.side_effect = write
        cfg = dict(action="probe", entry=entry, addr=1, port="SIM", boot_baud=115200,
                   app=(2400, 8, "N", 1), handoff_ms=500, path="", auto=False)
        task = Task(cfg, None)
        def detect(*args):
            write(b"detect")
            return "检测结束"

        with patch("upgrade_ui.serial.Serial") as serial, patch("upgrade_ui.Client") as client:
            serial.return_value.__enter__.return_value = port
            client.return_value.run.side_effect = detect
            task.run()
        return task, events

    def test_handoff(self):
        task, events = self.probe(0)
        self.assertTrue(task.ok)
        self.assertEqual(events[0][0], bytes.fromhex("A5 5A 01 70 00 00 00 28 F9"))
        self.assertGreaterEqual(events[1][1] - events[0][1], .5)

    def test_short_write_stops_before_hello(self):
        task, events = self.probe(0, True)
        self.assertFalse(task.ok)
        self.assertEqual(len(events), 1)

    def test_direct(self):
        task, events = self.probe(1)
        self.assertTrue(task.ok)
        self.assertEqual([e[0] for e in events], [b"detect"])

    def run_entry(self, entry, app=(2400, 7, "E", 2), response=(b"\x33", b"\x44"),
                  open_error=None, cancel_during_wait=False):
        events = []
        port = MagicMock()
        port.is_open = False
        port.out_waiting = 0

        def record(action, data=None):
            events.append((action, port.baudrate, port.bytesize, port.parity, port.stopbits, data))

        def open_port():
            record("open")
            if open_error:
                raise open_error
            port.is_open = True

        def write(data):
            record("write", data)
            return len(data)

        def read(size):
            record("read", size)
            data = next(replies, b"")
            if not data:
                time.sleep(0.03)
            return data

        replies = iter(response)
        port.open.side_effect = open_port
        port.write.side_effect = write
        port.read.side_effect = read
        port.reset_input_buffer.side_effect = lambda: record("clear")
        cfg = dict(action="probe", entry=entry, addr=1, port="SIM", boot_baud=115200,
                   app=app, cmd="11 22", ack="33 44", delay=20, handoff_ms=10,
                   path="", auto=False)
        task = Task(cfg, None)

        def cancel_during_handoff(ms):
            if any(event[0] == "read" for event in events):
                raise Cancelled()
            time.sleep(ms / 1000)

        def detect(*args):
            record("HELLO")
            return "检测结束"

        with (
            patch("upgrade_ui.serial.Serial") as serial,
            patch("upgrade_ui.Client") as client,
            patch.object(task, "msleep", side_effect=cancel_during_handoff if cancel_during_wait
                         else lambda ms: time.sleep(ms / 1000)),
        ):
            serial.return_value.__enter__.return_value = port
            serial.return_value.__exit__.side_effect = lambda *args: record("close")
            client.return_value.run.side_effect = detect
            task.run()
        return task, events

    def test_business_ack_and_cleanup_before_and_after_speed_change(self):
        task, events = self.run_entry(2)
        self.assertTrue(task.ok, task.result)
        self.assertEqual(events, [
            ("open", 2400, 7, "E", 2, None),
            ("clear", 2400, 7, "E", 2, None),
            ("write", 2400, 7, "E", 2, b"\x11\x22"),
            ("read", 2400, 7, "E", 2, 2),
            ("read", 2400, 7, "E", 2, 1),
            ("clear", 2400, 7, "E", 2, None),
            ("clear", 115200, 8, "N", 1, None),
            ("HELLO", 115200, 8, "N", 1, None),
            ("close", 115200, 8, "N", 1, None),
        ])

    def test_0x70_uses_app_speed_at_both_equal_and_mixed_rates(self):
        for speed in (2400, 115200):
            with self.subTest(speed=speed):
                task, events = self.run_entry(0, app=(speed, 8, "N", 1))
                self.assertTrue(task.ok, task.result)
                self.assertEqual([e[1] for e in events if e[0] == "write"], [speed])
                self.assertEqual(events[-2], ("HELLO", 115200, 8, "N", 1, None))

    def test_direct_uses_boot_settings_on_first_open(self):
        task, events = self.run_entry(1)
        self.assertTrue(task.ok, task.result)
        self.assertEqual([e[0] for e in events], ["open", "clear", "HELLO", "close"])
        self.assertTrue(all(e[1:5] == (115200, 8, "N", 1) for e in events))

    def test_ack_failure_and_cancellation_stop_before_switch(self):
        for response, cancel, reason in (
            ((b"\x33", b"\x66"), False, "ACK 不匹配"),
            ((b"\x33",), False, "ACK 超时"),
            ((b"\x33\x44",), True, "已请求取消"),
        ):
            with self.subTest(reason=reason):
                task, events = self.run_entry(2, response=response, cancel_during_wait=cancel)
                self.assertFalse(task.ok)
                self.assertIn(reason, task.result)
                self.assertTrue(all(e[1] == 2400 for e in events))
                self.assertEqual(events[-1][0], "close")

    def test_port_open_failure_reports_stage_and_does_not_send(self):
        for entry, mode in ((1, "BOOT"), (2, "APP")):
            task, events = self.run_entry(entry, open_error=SerialException("Access denied"))
            self.assertFalse(task.ok)
            self.assertIn(f"打开 {mode} 串口 SIM 失败", task.result)
            self.assertIn("占用", task.result)
            self.assertEqual([e[0] for e in events], ["open", "close"])
