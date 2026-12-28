"""Offline LHFW package editor. The dialog never opens a serial port."""

import json
from pathlib import Path

from PyQt5.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QGridLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
)

from lhfw import (
    FIELDS,
    bounded,
    parse_profile,
    parse_version,
    profile_for_file,
    profile_ok,
    unique,
    version_text,
)

LABELS = (
    "产品 ID",
    "最低硬件版本",
    "最高硬件版本",
    "最低 Boot 版本",
    "APP 版本",
    "架构",
    "分区 ID",
    "链接基址",
    "容量 (B)",
    "镜像对齐 (B)",
    "RAM 下界",
    "RAM 栈顶上界",
)
HEX = ("base", "ram_lo", "ram_hi")
VERSION = ("min_boot", "version")


class PackDialog(QDialog):
    def __init__(self, parent=None, previous=None):
        super().__init__(parent)
        self.setWindowTitle("制作固件包")
        self.resize(650, 420)
        box = QVBoxLayout(self)
        info = QLabel(
            "只选择 APP 镜像，不要使用含 Boot 的全片文件。\n"
            "参数可输入十进制或 0x 十六进制；版本还可输入 major.minor.patch。"
            "包未签名，仅供研发验证。"
        )
        info.setWordWrap(True)
        box.addWidget(info)
        grid = QGridLayout()
        box.addLayout(grid)
        self.source = QLineEdit()
        self.output = QLineEdit()
        self.source.setPlaceholderText("选择 .hex / .ihx / .bin")
        self.output.setPlaceholderText("新建 .lhfw，不覆盖已有文件")
        self.source.setText(self.remembered_path("pack_source_file"))
        self.output.setText(self.remembered_path("pack_output_file"))
        for i, (title, edit, slot) in enumerate(
            (
                ("APP 镜像", self.source, self.choose_source),
                ("保存到", self.output, self.choose_output),
            )
        ):
            grid.addWidget(QLabel(title), i, 0)
            grid.addWidget(edit, i, 1, 1, 2)
            btn = QPushButton("浏览…")
            btn.clicked.connect(slot)
            grid.addWidget(btn, i, 3)
        grid.addWidget(QLabel("产品定义"), 2, 0)
        for i, (name, slot) in enumerate(
            (("导入 JSON…", self.read_profile), ("另存 JSON…", self.save_profile))
        ):
            button = QPushButton(name)
            button.clicked.connect(slot)
            grid.addWidget(button, 2, 1 + i)
        self.arch = QComboBox()
        for title, value in (
            ("Cortex-M", 1),
            ("RISC-V", 2),
            ("8051", 3),
            ("通用字节镜像", 255),
        ):
            self.arch.addItem(title, value)
        self.edits = {}
        for i, (key, title) in enumerate(zip(FIELDS, LABELS)):
            row, col = 3 + i % 6, 2 * (i // 6)
            grid.addWidget(QLabel(title), row, col)
            edit = self.arch if key == "arch" else QLineEdit()
            self.edits[key] = edit
            grid.addWidget(edit, row, col + 1)
        self.arch.currentIndexChanged.connect(self.update_ram)
        self.edits["alignment"].setText("4")
        self.edits["partition"].setText("1")
        if previous:
            self.set_profile(previous)
        self.error = QLabel()
        self.error.setWordWrap(True)
        self.error.setStyleSheet("color:#c0392b")
        box.addWidget(self.error)
        button = QPushButton("生成、验包并载入")
        button.setDefault(True)
        button.clicked.connect(self.finish)
        box.addWidget(button)

    def update_ram(self):
        for key in ("ram_lo", "ram_hi"):
            self.edits[key].setEnabled(self.arch.currentData() == 1)

    def remembered_path(self, key, fallback=""):
        parent = self.parent()
        if parent and hasattr(parent, "_remembered_dialog_path"):
            return parent._remembered_dialog_path(key, fallback)
        return fallback

    def remember_path(self, key, path):
        parent = self.parent()
        if path and parent and hasattr(parent, "_remember_file_dialog_path"):
            parent._remember_file_dialog_path(key, path)

    def choose_source(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 APP 镜像", self.source.text(), "APP (*.hex *.ihx *.bin)"
        )
        if path:
            self.source.setText(path)
            self.remember_path("pack_source_file", path)
            self.output.setText(str(Path(path).with_suffix(".lhfw")))

    def choose_output(self):
        path, _ = QFileDialog.getSaveFileName(
            self,
            "保存固件包",
            self.output.text(),
            "LHFW (*.lhfw)",
            options=QFileDialog.DontConfirmOverwrite,
        )
        if path:
            self.output.setText(
                path if path.lower().endswith(".lhfw") else path + ".lhfw"
            )
            self.remember_path("pack_output_file", self.output.text())

    def set_profile(self, p):
        p = parse_profile(p)
        for key, value in p.items():
            if key == "arch":
                self.arch.setCurrentIndex(self.arch.findData(value))
            elif key in VERSION:
                self.edits[key].setText(version_text(value))
            else:
                self.edits[key].setText(hex(value) if key in HEX else str(value))
        self.update_ram()

    def profile(self):
        p = {}
        for key, title in zip(FIELDS, LABELS):
            edit = self.edits[key]
            if key == "arch":
                p[key] = self.arch.currentData()
            elif not edit.isEnabled():
                p[key] = 0
            else:
                value = edit.text().strip()
                try:
                    p[key] = parse_version(value) if key in VERSION else int(
                        value, 16 if value.lower().startswith("0x") else 10
                    )
                except ValueError:
                    raise ValueError(f"请填写正确的{title}") from None
        profile_ok(p)
        if p["arch"] == 1 and p["ram_lo"] >= p["ram_hi"]:
            raise ValueError("RAM 上界必须大于下界")
        return p

    def read_profile(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "导入产品定义",
            self.remembered_path("pack_profile_open_file"),
            "JSON (*.json)",
        )
        if path:
            self.remember_path("pack_profile_open_file", path)
            try:
                self.set_profile(
                    json.loads(
                        bounded(path, 16384).decode("utf-8-sig"),
                        object_pairs_hook=unique,
                    )
                )
                self.error.clear()
            except (ValueError, OSError) as exc:
                self.error.setText(str(exc))

    def save_profile(self):
        try:
            data = json.dumps(profile_for_file(self.profile()), indent=2)
            path, _ = QFileDialog.getSaveFileName(
                self,
                "另存新配置",
                self.remembered_path("pack_profile_save_file"),
                "JSON (*.json)",
                options=QFileDialog.DontConfirmOverwrite,
            )
            if path:
                if not path.lower().endswith(".json"):
                    path += ".json"
                self.remember_path("pack_profile_save_file", path)
                with open(path, "x", encoding="utf8") as f:
                    f.write(data)
                self.error.clear()
        except (ValueError, OSError) as exc:
            self.error.setText(str(exc))

    def finish(self):
        try:
            p = self.profile()
            src = Path(self.source.text().strip())
            out = Path(self.output.text().strip())
            if not src.is_file() or src.suffix.lower() not in (".hex", ".ihx", ".bin"):
                raise ValueError("请选择有效的 APP 文件")
            if out.suffix.lower() != ".lhfw" or not out.parent.is_dir():
                raise ValueError("请指定 .lhfw 输出文件和有效目录")
            if out.exists():
                raise ValueError("目标文件已存在，请另选新文件名")
            source = str(src.resolve())
            output = str(out.absolute())
            self.settings = (p, source, output)
            self.remember_path("pack_source_file", source)
            self.remember_path("pack_output_file", output)
            self.accept()
        except (ValueError, OSError) as exc:
            self.error.setText(str(exc))
