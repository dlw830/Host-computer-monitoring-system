"""Qt bridge. V2 owns an isolated serial handle for one worker lifetime."""

import hashlib
import threading
import time

import serial
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtWidgets import (
    QComboBox,
    QGridLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QSizePolicy,
    QSpinBox,
    QToolButton,
    QWidget,
)

from lhfw import HEADER, MAX, bounded, build, check, format_version, parse
from pack_dialog import PackDialog
from rs485_bootloader import MAX_FRAME_PAYLOAD, encode_frame
from universal import Cancelled, Client

APP_REQUEST, DIRECT_BOOT, BUSINESS_COMMAND = range(3)
BAUD_RATES = ["115200", "57600", "38400", "19200", "9600", "2400", "230400", "460800"]


class Task(QThread):
    message = pyqtSignal(str)
    ask = pyqtSignal(str)
    progress = pyqtSignal(int, int)

    def __init__(self, config, parent):
        super().__init__(parent)
        self.c = config
        self.answer = threading.Event()
        self.accept = False
        self.ok = False
        self.result = "操作失败"
        self.stage = "准备"
        self.ticket = None
        self.preview = None

    def confirm(self, text):
        self.ask.emit(text)
        for _ in range(600):
            if self.isInterruptionRequested():
                return False
            if self.answer.wait(0.1):
                return self.accept
        return False

    def run(self):
        c = self.c
        client = None
        try:
            if c["action"] == "pack":
                profile, src, out = c["settings"]
                package = build(profile, src)
                if self.isInterruptionRequested():
                    raise Cancelled()
                blob = package.encode()
                c["expected"] = hashlib.sha256(blob).hexdigest()
                with open(out, "xb") as dest:
                    dest.write(blob)
                del blob, package
            if c["path"]:
                check(c["path"].lower().endswith(".lhfw"), "仅允许 LHFW 固件包")
                raw = bounded(c["path"], MAX + HEADER.size + 32)
                sha = hashlib.sha256(raw).hexdigest()
                pkg = parse(raw)
                check(
                    not c.get("expected") or c["expected"] == sha,
                    "预览后文件已变化，请重选",
                )
                self.preview = (c["path"], sha)
                if c["action"] in ("preview", "pack"):
                    self.result = (
                        f"固件包 1.0 未签名 · 产品 {pkg.profile['product']} · "
                        f"APP {format_version(pkg.profile['version'])} · "
                        f"{len(pkg.data)} B · 目标未核对\n"
                        f"分区 {pkg.profile['partition']} · 基址 0x{pkg.profile['base']:08X} · CRC32 {pkg.describe()['crc32']:08X}\n包 SHA256 {sha}"
                    )
                    self.ok = True
                    return
                del raw, pkg
            with serial.Serial(port=None, timeout=0.03, write_timeout=2) as port:
                port.port = c["port"]
                port.dtr = port.rts = False
                self.connect_boot(port)
                client = Client(
                    port,
                    c["addr"],
                    self.message.emit,
                    self.progress.emit,
                    self.isInterruptionRequested,
                )
                if c["action"] == "reset":
                    client.last = c["ticket"]
                    self.result = client.reset()
                else:
                    self.result = client.run(
                        c["path"],
                        self.confirm,
                        c["auto"],
                        self.preview and self.preview[1],
                    )
                    self.ticket = client.last
                    if c["action"] == "probe" and c["entry"] != DIRECT_BOOT:
                        self.result += "。设备仍在 BOOT 时，请用「已在 BOOT / 硬件按键」开始升级"
                self.ok = True
        except Exception as exc:
            stage = client.stage if client else self.stage
            reason = "已请求取消" if isinstance(exc, Cancelled) else str(exc)
            self.result = f"{stage}：{reason}"
            if stage in ("提交", "复查", "复位"):
                self.result += "。结果未知，请重新检测，勿直接重擦。"
            elif stage in ("擦除", "传输"):
                self.result += "。镜像可能不完整，请留在 Boot 重新检测。"

    def check_cancelled(self):
        if self.isInterruptionRequested():
            raise Cancelled()

    def connect_boot(self, port):
        c = self.c
        self.check_cancelled()
        if c["entry"] != DIRECT_BOOT:
            self.stage = "APP 进入维护"
            app_baud, databits, parity, stopbits = c["app"]
            port.baudrate, port.bytesize, port.parity, port.stopbits = c["app"]
            self.open_port(port, "APP")
            app_settings = f"{app_baud} bps {databits}{parity}{stopbits:g}"
            self.message.emit(f"APP 串口已打开，{app_settings}")
            port.reset_input_buffer()
            self.enter_boot(port)

        self.stage = "BOOT 串口配置"
        self.check_cancelled()
        if port.is_open:
            port.reset_input_buffer()
        port.baudrate = c["boot_baud"]
        port.bytesize, port.parity, port.stopbits = 8, "N", 1
        max_frame_seconds = (MAX_FRAME_PAYLOAD + 9) * 10 / port.baudrate
        port.write_timeout = max(2, max_frame_seconds + 0.2)
        if c["entry"] == DIRECT_BOOT:
            self.open_port(port, "BOOT")
            self.message.emit(f"直接打开 BOOT 串口，{port.baudrate} bps 8N1")
        else:
            self.message.emit(f"串口已从 APP {app_settings} 切换至 BOOT {port.baudrate} bps 8N1")
        port.reset_input_buffer()
        self.message.emit("BOOT 接收缓冲区已清空")

    @staticmethod
    def open_port(port, mode):
        try:
            port.open()
        except serial.SerialException as exc:
            raise OSError(f"打开 {mode} 串口 {port.port} 失败，请检查端口连接和占用情况（{exc}）") from exc

    def enter_boot(self, port):
        c = self.c
        if c["entry"] == APP_REQUEST:
            command = encode_frame(0x70, 0, address=c["addr"])
            ack = b""
            delay = c["handoff_ms"]
            mode = "0x70"
        else:
            command = bytes.fromhex(c["cmd"])
            ack = bytes.fromhex(c["ack"])
            check(0 < len(command) <= 256 and len(ack) <= 256, "业务请求或应答的 HEX 长度非法")
            delay = c["delay"]
            mode = "业务命令"

        bits_per_byte = 1 + port.bytesize + (port.parity != "N") + port.stopbits
        seconds_per_byte = bits_per_byte / port.baudrate
        self.check_cancelled()
        wire_seconds = len(command) * seconds_per_byte
        drain_budget = 2 + wire_seconds
        port.write_timeout = drain_budget
        wire_end = time.monotonic() + wire_seconds
        check(port.write(command) == len(command), f"{mode} 串口短写，停止握手")
        # Windows pyserial.flush() polls out_waiting without a timeout.
        deadline = time.monotonic() + drain_budget
        while port.out_waiting or time.monotonic() < wire_end:
            self.check_cancelled()
            if time.monotonic() >= deadline:
                raise TimeoutError(f"{mode} 发送队列未排空，停止握手")
            self.msleep(2)
        self.message.emit(f"APP TX {mode}，发送队列已排空：{command.hex(' ').upper()}")
        if ack:
            self.wait_for_ack(port, ack, 1 + len(ack) * seconds_per_byte)
        else:
            self.message.emit("APP 入口未配置 ACK")

        self.message.emit(f"等待 APP 保存状态并复位，交接等待 {delay} ms")
        start = time.monotonic()
        while True:
            self.check_cancelled()
            remaining = delay - (time.monotonic() - start) * 1000
            if remaining <= 0:
                break
            self.msleep(min(20, int(remaining) + 1))
        self.message.emit(f"交接等待结束，实际 {(time.monotonic()-start)*1000:.1f} ms")

    def wait_for_ack(self, port, expected, timeout):
        deadline = time.monotonic() + timeout
        received = bytearray()
        while len(received) < len(expected):
            self.check_cancelled()
            if time.monotonic() >= deadline:
                got = received.hex(" ").upper() or "无"
                raise TimeoutError(f"APP ACK 超时，已收到：{got}")
            received.extend(port.read(len(expected) - len(received)))
            if not expected.startswith(received):
                raise ValueError(
                    f"APP ACK 不匹配，期望：{expected.hex(' ').upper()}，收到：{received.hex(' ').upper()}"
                )
        self.message.emit(f"APP ACK 匹配：{received.hex(' ').upper()}")


class UpgradeMixin:
    _job = None
    _ticket = None
    _preview = None
    _last_profile = None

    def open_packer(self):
        dialog = PackDialog(self, self._last_profile)
        if dialog.exec_():
            self._last_profile, _, output = dialog.settings
            self.launch("pack", output, dialog.settings)

    def add_universal(self, grid):
        self.rs485_link_config_toggle = QToolButton()
        self.rs485_link_config_toggle.setText("串口参数配置")
        self.rs485_link_config_toggle.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.rs485_link_config_toggle.setArrowType(Qt.RightArrow)
        self.rs485_link_config_toggle.setCheckable(True)
        self.rs485_link_config_toggle.setAutoRaise(True)
        self.rs485_link_config_toggle.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.rs485_link_config_toggle.setStyleSheet(
            "QToolButton { font-weight: bold; padding: 4px 2px; text-align: left; }"
        )
        self.rs485_link_config = QWidget()
        serial_grid = QGridLayout(self.rs485_link_config)
        serial_grid.setContentsMargins(0, 4, 0, 0)
        serial_grid.setHorizontalSpacing(12)
        serial_grid.setVerticalSpacing(8)

        self.entry = QComboBox()
        self.entry.addItems(["APP 请求 0x70", "已在 BOOT / 硬件按键", "APP 业务 HEX 命令"])
        self.entry.setItemData(
            APP_REQUEST, "仅用于支持 0x70 且监听所填 APP 串口参数的设备", Qt.ToolTipRole
        )
        self.app_speed = QComboBox()
        self.boot_speed = QComboBox()
        for speed in (self.app_speed, self.boot_speed):
            speed.setEditable(True)
            speed.addItems(BAUD_RATES)
        self.app_databits = QComboBox()
        self.app_databits.addItems(["8", "7", "6", "5"])
        self.app_parity = QComboBox()
        self.app_parity.addItems(["N", "E", "O", "M", "S"])
        self.app_stopbits = QComboBox()
        self.app_stopbits.addItems(["1", "1.5", "2"])

        self.command = QLineEdit()
        self.command.setPlaceholderText("进入维护命令 HEX（含地址及校验）")
        self.ack = QLineEdit()
        self.ack.setPlaceholderText("可选 ACK HEX")
        self.delay = QSpinBox()
        self.delay.setRange(0, 30000)
        self.delay.setValue(300)
        self.delay.setSuffix(" ms")
        serial_grid.addWidget(self.entry, 0, 0, 1, 2)
        serial_grid.addWidget(QLabel("BOOT 波特率 (8N1)"), 0, 2)
        serial_grid.addWidget(self.boot_speed, 0, 3)
        serial_grid.addWidget(QLabel("APP 波特率"), 1, 0)
        serial_grid.addWidget(self.app_speed, 1, 1)
        serial_grid.addWidget(QLabel("APP 数据位"), 1, 2)
        serial_grid.addWidget(self.app_databits, 1, 3)
        serial_grid.addWidget(QLabel("APP 校验"), 2, 0)
        serial_grid.addWidget(self.app_parity, 2, 1)
        serial_grid.addWidget(QLabel("APP 停止位"), 2, 2)
        serial_grid.addWidget(self.app_stopbits, 2, 3)
        serial_grid.addWidget(self.command, 3, 0, 1, 2)
        serial_grid.addWidget(self.ack, 3, 2, 1, 2)
        handoff_label = QLabel("APP → BOOT 等待")
        self.handoff = QSpinBox()
        self.handoff.setRange(10, 30000)
        self.handoff.setValue(500)
        self.handoff.setSuffix(" ms")
        serial_grid.addWidget(handoff_label, 4, 0, 1, 2)
        serial_grid.addWidget(self.delay, 4, 2, 1, 2)
        serial_grid.addWidget(self.handoff, 4, 2, 1, 2)

        grid.addWidget(self.rs485_link_config_toggle, 2, 0, 1, 4)
        grid.addWidget(self.rs485_link_config, 3, 0, 1, 4)
        self.rs485_link_config.setVisible(False)

        def toggle_link_config(expanded):
            self.rs485_link_config.setVisible(expanded)
            self.rs485_link_config_toggle.setArrowType(
                Qt.DownArrow if expanded else Qt.RightArrow
            )

        self.rs485_link_config_toggle.toggled.connect(toggle_link_config)

        def toggle(i):
            handoff_label.setVisible(i != DIRECT_BOOT)
            self.handoff.setVisible(i == APP_REQUEST)
            for w in (self.command, self.ack, self.delay):
                w.setVisible(i == BUSINESS_COMMAND)

        self.entry.currentIndexChanged.connect(toggle)
        toggle(0)

    def universal_settings(self):
        return dict(
            entry=self.entry.currentIndex(),
            app_baud=self.app_speed.currentText(),
            app_databits=self.app_databits.currentText(),
            app_parity=self.app_parity.currentText(),
            app_stopbits=self.app_stopbits.currentText(),
            boot_baud=self.boot_speed.currentText(),
            cmd=self.command.text(),
            ack=self.ack.text(),
            delay=self.delay.value(),
            handoff_ms=self.handoff.value(),
        )

    def restore_universal(self, c):
        self.entry.setCurrentIndex(
            c.get("entry", APP_REQUEST)
            if c.get("entry", APP_REQUEST) in (APP_REQUEST, DIRECT_BOOT, BUSINESS_COMMAND)
            else DIRECT_BOOT
        )
        self.boot_speed.setCurrentText(str(c.get("boot_baud", c.get("baud", "115200"))))
        # Older configurations borrowed the monitor framing for APP business HEX.
        self.app_speed.setCurrentText(str(c.get("app_baud", self.combo_baudrate.currentText())))
        self.app_databits.setCurrentText(str(c.get("app_databits", self.combo_databits.currentText())))
        self.app_parity.setCurrentText(c.get("app_parity", self.combo_parity.currentText()[0]))
        self.app_stopbits.setCurrentText(str(c.get("app_stopbits", self.combo_stopbits.currentText())))
        self.command.setText(c.get("cmd", ""))
        self.ack.setText(c.get("ack", ""))
        self.delay.setValue(c.get("delay", 300))
        self.handoff.setValue(c.get("handoff_ms", 500))

    def launch(self, action, path="", settings=None):
        if self._job:
            self._rs485_log("WARNING", "已有任务在运行，请等待当前任务结束")
            return False
        c = dict(action=action, path=path, settings=settings)
        if action not in ("preview", "pack"):
            port = self.combo_port.currentText()
            if not port:
                QMessageBox.warning(self, "升级", "请选择串口")
                return False
            addr = self.rs485_address_spin.value()
            c.update(self.universal_settings())
            if action == "reset":
                c["entry"] = DIRECT_BOOT
            try:
                boot_baud = int(c["boot_baud"])
                check(300 <= boot_baud <= 4000000, "BOOT 波特率超出范围")
                if c["entry"] != DIRECT_BOOT:
                    app_baud = int(c["app_baud"])
                    check(300 <= app_baud <= 4000000, "APP 波特率超出范围")
                    c["app"] = (
                        app_baud,
                        int(c["app_databits"]),
                        c["app_parity"],
                        float(c["app_stopbits"]),
                    )
            except ValueError:
                QMessageBox.warning(self, "串口", "所用波特率须为 300～4000000 之间的整数")
                return False
            key = port, addr, boot_baud
            if action == "reset" and (not self._ticket or self._ticket[0] != key):
                QMessageBox.warning(self, "复位", "串口、目标地址或 BOOT 波特率已变化")
                return False
            link = f"BOOT {boot_baud} bps"
            if "app" in c:
                link = f"APP {app_baud} bps → {link}"
            if action in ("probe", "upgrade") and QMessageBox.question(
                self,
                "进入维护模式",
                f"{port} 地址 {addr} · {self.entry.currentText()} · {link}\n"
                "设备可能停止业务，周期发送将暂停。继续？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            ) != QMessageBox.Yes:
                return False
            c.update(
                port=port,
                addr=addr,
                boot_baud=boot_baud,
                key=key,
                auto=self.rs485_auto_reset_check.isChecked(),
                opened=bool(self.serial_port and self.serial_port.is_open),
            )
            if self._preview and path == self._preview[0]:
                c["expected"] = self._preview[1]
            if action == "reset":
                c["ticket"] = self._ticket[1]
            self.rs485_upgrade_mode = True
            self.stop_recovery_check()
            for timer in self.preset_timers:
                timer.stop()
            if c["opened"] or self.serial_thread:
                self.close_serial()
                if self.serial_thread or (self.serial_port and self.serial_port.is_open):
                    self.rs485_upgrade_mode = False
                    self._rs485_log("ERROR", "监视串口未能释放，已停止 BOOT 任务")
                    return False
            self.rs485_progress.setValue(0)
            self._rs485_log(
                "INFO", f"V3 任务 {time.time_ns()} {action} 地址={addr} {link}"
            )
        self._ticket = None
        worker = self._job = Task(c, self)
        self._set_rs485_controls_busy(True)
        self.rs485_state_label.setText(
            "正在制包并回读校验…" if action == "pack" else "处理中…"
        )
        worker.message.connect(self._report)
        worker.ask.connect(self._confirm_job)
        worker.progress.connect(self._rs485_progress_changed)
        worker.finished.connect(self._finish_job)
        worker.start()
        return True

    def _report(self, msg):
        self._rs485_log("INFO", msg)
        if msg.startswith("V2 "):
            self.rs485_device_label.setText(msg)

    def _confirm_job(self, text):
        job = self._job
        if job:
            job.accept = (
                QMessageBox.question(
                    self,
                    "确认擦除",
                    text,
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                == QMessageBox.Yes
            )
            job.answer.set()

    def _finish_job(self):
        job = self._job
        c = job.c
        if c["action"] in ("preview", "pack"):
            self._preview = job.preview
            self.rs485_file_edit.setText(c["path"] if job.ok else "")
            if job.ok and c["action"] == "pack":
                self._rs485_log("INFO", f"制包完成 {c['path']}")
            if job.ok:
                self._remember_file_dialog_path("firmware_open_file", c["path"])
            self.rs485_firmware_label.setText(job.result)
            self.rs485_firmware_label.setStyleSheet(
                "color:#1976aa" if job.ok else "color:#c22"
            )
        else:
            if job.ticket:
                self._ticket = (c["key"], job.ticket)
            if c["opened"] and self.combo_port.currentText() == c["port"]:
                self.open_serial()
            self.rs485_upgrade_mode = False
            job.result += "。业务周期发送保持暂停"
        self._job = None
        self._set_rs485_controls_busy(False)
        self.rs485_state_label.setText(
            job.result
            if c["action"] not in ("preview", "pack")
            else ("验包通过，目标未核对" if job.ok else "制包或验包失败")
        )
        self.rs485_state_label.setStyleSheet(
            "color:#1976aa" if job.ok else "color:#c22"
        )
        self._rs485_log("INFO" if job.ok else "ERROR", job.result)
        job.deleteLater()
