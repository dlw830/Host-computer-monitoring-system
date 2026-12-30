"""Exercise Qt, worker, simulated serial line and native device together."""

import os
import time
import unittest
from unittest.mock import Mock, patch

from tests import test_universal as sim


def new_window(test, gui):
    test.enterContext(patch.multiple(
        gui.SerialMonitorApp,
        CONFIG_FILE=str(test.path.with_suffix(".json")),
        LAYOUT_FILE=str(test.path.with_name("window_layout.json")),
    ))
    window = gui.SerialMonitorApp()
    test.addCleanup(window.close)
    return window


class Packaging(unittest.TestCase):
    setUp = sim.Files.setUp

    def test_pack_dialog_offline(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import serial_monitor as gui
        import lhfw
        from pack_dialog import PackDialog

        app = gui.QApplication.instance() or gui.QApplication([])
        w = new_window(self, gui)

        def fill(dialog):
            dialog.set_profile(sim.PROFILE)
            dialog.source.setText(str(self.src))
            dialog.output.setText(str(self.path))
            dialog.finish()
            return dialog.result()

        with (
            patch("upgrade_ui.serial.Serial") as port,
            patch.object(PackDialog, "exec_", fill),
        ):
            self.assertFalse(w._load_rs485_firmware(str(self.src)))
            w.pack_button.click()
            until = time.monotonic() + 5
            while w._job and time.monotonic() < until:
                app.processEvents()
                time.sleep(0.005)
            self.assertIsNone(w._job)
            self.assertEqual(w.rs485_file_edit.text(), str(self.path))
            self.assertEqual(lhfw.load(self.path), lhfw.build(sim.PROFILE, self.src))
            self.assertTrue(w.rs485_start_button.isEnabled())
            self.assertEqual(fill(PackDialog(w)), 0)
            port.assert_not_called()

    def test_hex_profile_roundtrip(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import serial_monitor as gui
        from pack_dialog import PackDialog

        app = gui.QApplication.instance() or gui.QApplication([])
        dialog = PackDialog(previous=sim.PROFILE)
        self.assertEqual(dialog.profile(), sim.PROFILE)
        dialog.edits["version"].setText("2.5.0")
        self.assertEqual(dialog.profile()["version"], 0x00020500)
        dialog.edits["capacity"].setText("0")
        with self.assertRaises(ValueError):
            dialog.profile()

    def test_app_and_boot_config_roundtrip_and_legacy_defaults(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import serial_monitor as gui

        app = gui.QApplication.instance() or gui.QApplication([])
        w = new_window(self, gui)
        self.assertTrue(w.rs485_link_config.isHidden())
        w.rs485_link_config_toggle.click()
        self.assertFalse(w.rs485_link_config.isHidden())
        w.rs485_link_config_toggle.click()
        w.combo_baudrate.setCurrentText("4800")
        w.combo_databits.setCurrentText("7")
        w.combo_parity.setCurrentText("Even")
        w.combo_stopbits.setCurrentText("2")
        w.restore_universal(dict(baud="57600", entry=2, delay=750))
        legacy = w.universal_settings()
        self.assertEqual(
            tuple(legacy[k] for k in ("app_baud", "app_databits", "app_parity", "app_stopbits", "boot_baud")),
            ("4800", "7", "E", "2", "57600"),
        )
        independent = dict(legacy, app_baud="2400", boot_baud="115200", cmd="11 22", ack="33",
                           delay=900, handoff_ms=1000)
        w.restore_universal(independent)
        with patch.object(gui.QMessageBox, "information"):
            w.save_config()
        w.restore_universal(dict(baud="9600"))
        w.load_config()
        self.assertEqual(w.universal_settings(), independent)
        self.assertEqual(w.combo_baudrate.currentText(), "4800")

    def test_file_dialog_paths_are_persisted_immediately(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import json
        import serial_monitor as gui

        app = gui.QApplication.instance() or gui.QApplication([])
        self.path.write_bytes(sim.lhfw.build(sim.PROFILE, self.src).encode())
        save_directory = self.path.parent / "curve_data"
        save_directory.mkdir()
        w = new_window(self, gui)

        with (
            patch.object(gui.QFileDialog, "getOpenFileName", return_value=(str(self.path), "")),
            patch.object(gui.QFileDialog, "getExistingDirectory", return_value=str(save_directory)),
            patch.object(gui.QMessageBox, "information"),
            patch.object(w, "launch", return_value=True),
        ):
            w.browse_rs485_firmware()
            w.browse_auto_save_path()

        with open(w.CONFIG_FILE, encoding="utf-8") as file:
            saved = json.load(file)
        self.assertEqual(saved["rs485_config"]["firmware_path"], str(self.path))
        self.assertEqual(saved["auto_save_path"], str(save_directory))
        self.assertEqual(
            saved["file_dialog_memory"]["firmware_open_file"], str(self.path)
        )
        self.assertEqual(
            saved["file_dialog_memory"]["curve_auto_save_directory"],
            str(save_directory),
        )

        w.file_dialog_memory.clear()
        w.rs485_file_edit.clear()
        w.plot_canvas.set_auto_save_path("")
        with patch.object(w, "launch", return_value=True):
            w.load_config()
        self.assertEqual(w.rs485_file_edit.text(), str(self.path))
        self.assertEqual(w.plot_canvas.auto_save_path, str(save_directory))
        app.processEvents()

    def test_read_running_app_version(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import serial_monitor as gui
        from app_protocol import APP_VERSION_PREFIX, crc16_xmodem

        app = gui.QApplication.instance() or gui.QApplication([])
        w = new_window(self, gui)
        port = Mock()
        port.is_open = True
        port.write.side_effect = len
        w.serial_port = port
        w.read_app_version()
        request = port.write.call_args.args[0]
        self.assertEqual(request[:4], APP_VERSION_PREFIX)

        model, version = b"TB01145K-3", b"2.5.0"
        body = (
            APP_VERSION_PREFIX
            + bytes([len(model) + len(version) + 5, len(model), len(version), 0])
            + model
            + version
        )
        response = body + crc16_xmodem(body).to_bytes(2, "big")
        w.on_data_received(response)
        app.processEvents()
        self.assertIn("2.5.0", w.rs485_app_version_label.text())
        self.assertFalse(w.app_version_pending)

    def test_host_version_is_consistent(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import serial_monitor as gui

        app = gui.QApplication.instance() or gui.QApplication([])
        self.assertEqual(gui.HOST_VERSION, "3.3.2")
        splash = gui.SplashScreenWidget()
        self.assertIsNotNone(splash.pixmap())
        with patch.object(gui.QDialog, "exec_"):
            window = new_window(self, gui)
            window.show_about_dialog()


@unittest.skipUnless(sim.DLL, "native simulator required")
class Gui(unittest.TestCase):
    setUp = sim.Files.setUp
    device = sim.Native.device

    def test_ui_upgrade(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        import serial_monitor as gui

        app = gui.QApplication.instance() or gui.QApplication([])
        self.device()
        w = new_window(self, gui)
        w.combo_port.addItem("SIM")
        w.combo_port.setCurrentText("SIM")
        w.combo_baudrate.setCurrentText("4800")
        w.app_speed.setCurrentText("2400")
        w.boot_speed.setCurrentText("115200")
        w.entry.setCurrentIndex(2)
        w.command.setText("11 22")
        w.ack.setText("33")
        w.delay.setValue(0)
        w.rs485_auto_reset_check.setChecked(False)
        monitor_worker = Mock()
        monitor_worker.take_data.return_value = []
        w.serial_thread = monitor_worker
        w.preset_timers[0].start(60000)
        speeds = []
        opens = []
        app_requests = []
        original = self.port.write

        def write(data):
            speeds.append(self.port.baudrate)
            if data == b"\x11\x22":
                app_requests.append((data, self.port.baudrate))
                self.port.buf = b"\x33"
                return 2
            if data[3] == 0x70:
                app_requests.append((data, self.port.baudrate))
                return len(data)
            return original(data)

        def wait():
            deadline = time.monotonic() + 5
            while w._job and time.monotonic() < deadline:
                app.processEvents()
                time.sleep(0.005)
            self.assertIsNone(w._job)

        self.port.write = write
        def open_port():
            self.assertFalse(self.port.is_open)
            monitor_worker.stop.assert_called_once()
            self.assertIsNone(w.serial_thread)
            self.assertFalse(w.preset_timers[0].isActive())
            opens.append(self.port.baudrate)
            self.port.is_open = True

        self.port.open = open_port
        self.port.is_open = False
        self.port.out_waiting = 0
        self.port.reset_input_buffer = lambda: setattr(self.port, "buf", b"")
        with (
            patch("upgrade_ui.serial.Serial") as serial,
            patch.object(gui.QMessageBox, "question", return_value=gui.QMessageBox.Yes),
        ):
            serial.return_value.__enter__.return_value = self.port
            serial.return_value.__exit__.side_effect = lambda *args: setattr(self.port, "is_open", False)
            w._load_rs485_firmware(str(self.path))
            wait()
            self.assertIsNotNone(w._preview)
            w.start_rs485_upgrade()
            wait()
            self.assertIsNotNone(w._ticket, w.rs485_state_label.text())
            self.assertEqual(speeds[:2], [2400, 115200])
            self.assertTrue(all(speed == 115200 for speed in speeds[1:]))
            self.assertEqual(w.combo_baudrate.currentText(), "4800")
            self.assertEqual(w.rs485_progress.value(), 100)
            self.assertIn("BOOT 115200 bps，DATA/ACK 线路时间约 0.02 s",
                          w.rs485_log_text.toPlainText())
            previous_writes = len(speeds)
            w.entry.setCurrentIndex(1)
            w.start_rs485_upgrade()
            wait()
            self.assertIsNotNone(w._ticket, w.rs485_state_label.text())
            self.assertEqual(w.rs485_progress.value(), 100)
            self.assertTrue(all(speed == 115200 for speed in speeds[previous_writes:]))
            previous_writes = len(speeds)
            w.entry.setCurrentIndex(2)
            w.reset_rs485_device()
            wait()
            self.assertIn("已收到复位应答", w.rs485_state_label.text())
            self.assertEqual(opens, [2400, 115200, 115200])
            self.assertTrue(all(speed == 115200 for speed in speeds[previous_writes:]))
            self.assertEqual(self.count(2), 2)
            self.assertEqual(app_requests, [(b"\x11\x22", 2400)])

            w.entry.setCurrentIndex(0)
            w.app_speed.setCurrentText("115200")
            w.handoff.setValue(10)
            w.start_rs485_upgrade()
            wait()
            self.assertIsNotNone(w._ticket, w.rs485_state_label.text())
            self.assertEqual(app_requests[-1], (bytes.fromhex("A5 5A 01 70 00 00 00 28 F9"), 115200))
            self.assertEqual(opens, [2400, 115200, 115200, 115200])
            self.assertEqual(self.count(2), 3)
