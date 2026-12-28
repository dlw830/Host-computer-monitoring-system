"""Synchronous transport-independent V2 client. Run outside the UI thread."""

import hashlib
import math
import secrets
import struct
import time

from lhfw import HEADER, MAX, bounded, check, format_version, parse
from rs485_bootloader import BootResponse, DeviceInfo, FrameStreamParser, encode_frame

CAP = struct.Struct("<18I32s")
KEYS = (
    "product hw boot version arch partition base capacity alignment write chunk "
    "payload erase_ms write_ms verify_ms uid flags length digest"
).split()
U32 = struct.Struct("<I")


def capabilities(raw, info):
    out = None
    while raw:
        check(len(raw) >= 4, "TLV 截断")
        tag, n = struct.unpack_from("<HH", raw)
        val, raw = raw[4 : 4 + n], raw[4 + n :]
        check(len(val) == n, "TLV 长度错误")
        if tag == 0x8001:
            check(out is None and n == CAP.size, "重复或错误能力字段")
            out = dict(zip(KEYS, CAP.unpack(val)))
        else:
            check(tag < 0x8000, "未知必需能力")
    check(out is not None, "缺少设备描述")
    d = out
    check(d["flags"] == 1, "要求不支持的授权或升级策略")
    check(d["uid"] and d["product"] and d["partition"], "缺少身份")
    check(
        0 < d["capacity"] <= MAX and d["base"] + d["capacity"] <= 2**32, "设备分区越界"
    )
    check(
        (d["base"], d["capacity"], d["chunk"])
        == (info.app_base, info.app_capacity, info.max_chunk),
        "发现信息冲突",
    )
    check(
        HEADER.size + 12 <= d["payload"] <= 1024
        and 0 < d["chunk"] <= 1024
        and 1 <= d["alignment"] <= 512
        and 1 <= d["write"] <= 512,
        "传输参数错误",
    )
    check(
        all(1 <= d[k] <= 60000 for k in ("erase_ms", "write_ms", "verify_ms")),
        "超时预算错误",
    )
    return d


def match(pkg, d, app_valid=True):
    p = pkg.profile
    for k in ("product", "arch", "partition", "base", "capacity", "alignment"):
        check(p[k] == d[k], f"{k} 不匹配: 包 {p[k]} / 设备 {d[k]}")
    check(p["hw_min"] <= d["hw"] <= p["hw_max"], f"硬件版本 {d['hw']} 超出兼容范围")
    check(d["boot"] >= p["min_boot"], f"Boot {d['boot']} 低于 {p['min_boot']}")
    if app_valid:
        check(p["version"] >= d["version"], "禁止 APP 降级")
    unit = math.lcm(d["write"], d["alignment"])
    chunk = min(512, d["chunk"], d["payload"] - 12) // unit * unit
    check(chunk and len(pkg.data) % unit == 0, "无可用分包或末包未对齐")
    return chunk


class Cancelled(Exception):
    pass


class Client:
    def __init__(
        self, port, addr, log=print, progress=lambda a, b: None, cancelled=lambda: False
    ):
        self.port, self.addr, self.log = port, addr, log
        self.progress, self.cancelled = progress, cancelled
        self.seq = 0
        self.stage = "发现"
        self.sid = b""
        self.last = None

    def request(self, cmd, data=b"", budget=1.0, token=b"", offset=None, cleanup=False):
        seq = self.seq
        frame = encode_frame(cmd, seq, token + data, self.addr)
        parser = FrameStreamParser()
        discovery = cmd == 1
        timeout = (
            budget + (len(frame) + (1024 if cmd == 3 else 39)) * 10 / self.port.baudrate
        )
        stop = time.monotonic() + 5 if discovery else float("inf")
        for attempt in range(25 if discovery else (1 if cleanup else 4)):
            if not cleanup and self.cancelled():
                raise Cancelled()
            if time.monotonic() >= stop:
                break
            if attempt:
                self.log(f"CMD={cmd:02X} SEQ={seq} 重发 {attempt}")
            if cmd == 1 and not attempt:
                started = time.monotonic()
                self.log(f"TX 首帧 HELLO SEQ={seq}：{frame.hex(' ').upper()}")
            check(self.port.write(frame) == len(frame), "串口短写")
            deadline = min(stop, time.monotonic() + timeout)
            while time.monotonic() < deadline:
                if not cleanup and self.cancelled():
                    raise Cancelled()
                for f in parser.feed(
                    self.port.read(min(2048, self.port.in_waiting or 1))
                ):
                    if (f.address, f.command, f.sequence) != (
                        self.addr,
                        cmd | 128,
                        seq,
                    ):
                        continue
                    r = BootResponse.from_frame(f)
                    if r.request_command != cmd or not r.extra.startswith(token):
                        continue
                    if r.status:
                        raise ValueError(
                            f"CMD={cmd:02X} 错误 {r.status:02X} offset={r.expected_offset}"
                        )
                    if token and (
                        len(r.extra) != 8
                        or (offset is not None and r.expected_offset != offset)
                    ):
                        continue
                    check(
                        not token or r.expected_sequence == (seq + 1) % 256,
                        "下一序号错误",
                    )
                    self.seq = (seq + 1) % 256
                    return r
        raise TimeoutError(f"CMD={cmd:02X} SEQ={seq} 超时")

    def detect(self):
        started = time.monotonic()
        try:
            hello = DeviceInfo.from_response(self.request(1, budget=0.2))
        except Exception as exc:
            self.log(f"HELLO 握手未完成：{exc or '已取消'}")
            raise
        self.log(f"RX 0x81 HELLO 成功，协议 0x{hello.protocol_version:04X}，耗时 {(time.monotonic()-started)*1000:.1f} ms")
        check(
            hello.protocol_version == 0x200,
            f"设备协议 0x{hello.protocol_version:04X} 不支持，仅接受方案 C (0x0200)",
        )
        r = self.request(2)
        info = DeviceInfo.from_response(r)
        check(info == hello, "发现期间目标变化")
        d = capabilities(self.request(3).extra, info)
        app = (
            format_version(d["version"])
            if info.image_state == 0xFFFFFFFC
            else f"无有效镜像（记录值 0x{d['version']:08X}）"
        )
        self.log(
            f"V2 UID={d['uid']} 产品={d['product']} HW={d['hw']} "
            f"Boot={format_version(d['boot'])} APP={app} "
            f"分区={d['partition']} 0x{d['base']:X}+{d['capacity']} "
            f"状态={info.image_state:08X} 最大包={d['chunk']}"
        )
        return d, info.image_state, r.session_state

    def run(self, path=None, confirm=lambda text: False, reset=True, expected=None):
        if path:
            blob = bounded(path, MAX + HEADER.size + 32)
            pkg = parse(blob)
            digest = hashlib.sha256(blob).hexdigest()
            del blob
            if expected:
                check(digest == expected, "预览后文件已变化")
            self.log(f"包 SHA256={digest}")

            def unchanged():
                check(
                    hashlib.sha256(bounded(path, MAX + HEADER.size + 32)).hexdigest()
                    == digest,
                    "包文件变化",
                )

        snapshot = self.detect()
        if not path:
            return "检测结束，未擦写"
        d, image_state, state = snapshot
        check(state in (0, 2), "旧会话未退出，请复位后重试")
        app_valid = image_state == 0xFFFFFFFC
        chunk = match(pkg, d, app_valid)
        total = len(pkg.data)
        current_app = (
            format_version(d["version"])
            if app_valid
            else "无有效 APP"
        )
        # DATA adds 9 frame bytes, an 8-byte token and a 4-byte offset.
        # Its ACK adds 9 frame bytes, an 8-byte response prefix and an 8-byte token.
        wire_bytes = total + math.ceil(total / chunk) * (21 + 25)
        wire_seconds = wire_bytes * 10 / self.port.baudrate  # BOOT 8N1
        note = (
            f"UID {d['uid']} 产品 {d['product']} HW {d['hw']} 分区 {d['partition']}\n"
            f"Boot {format_version(d['boot'])}，"
            f"APP {current_app} → {format_version(pkg.profile['version'])}，"
            f"{total} B，分包 {chunk} B\n"
            f"BOOT {self.port.baudrate} bps，DATA/ACK 线路时间约 {wire_seconds:.2f} s（另计擦写、校验和重试）\n"
            f"包 SHA256 {digest}\n匹配通过。未签名研发包，单区擦除，业务中断且不可回滚。继续？"
        )
        check(confirm(note), "未确认，未擦写")
        check(snapshot == self.detect(), "确认后设备变化")
        unchanged()
        self.sid = secrets.token_bytes(8)

        def tx(cmd, data=b"", ms=500, offset=None):
            return self.request(cmd, data, ms / 1000 + 0.2, self.sid, offset)

        try:
            self.stage = "预检"
            self.log("PREPARE 已匹配 " + note)
            tx(7, U32.pack(d["uid"]) + pkg.header, offset=0)
            unchanged()
            self.stage = "擦除"
            self.log("BEGIN 擦除")
            check(tx(16, ms=d["erase_ms"], offset=0).session_state == 1, "擦除状态错误")
            self.stage = "传输"
            next_check = time.monotonic() + 0.5
            for off in range(0, total, chunk):
                if time.monotonic() >= next_check:
                    unchanged()
                    next_check = time.monotonic() + 0.5
                part = pkg.data[off : off + chunk]
                end = off + len(part)
                check(
                    tx(17, U32.pack(off) + part, d["write_ms"], end).session_state == 1,
                    "写入状态错误",
                )
                self.progress(end, total)
                if end == total or off // 65536 != end // 65536:
                    self.log(f"ACK {end}/{total}")
            unchanged()
            self.stage = "提交"
            self.log(f"END 校验 {total} B")
            try:
                check(
                    tx(18, ms=d["verify_ms"], offset=total).session_state == 2,
                    "提交状态错误",
                )
            except TimeoutError:
                self.log("提交应答丢失，查询实际镜像")
            self.stage = "复查"
            current, valid, state = self.detect()
            check(
                all(
                    current[k] == d[k]
                    for k in KEYS[:-1]
                    if k not in ("version", "length")
                )
                and valid == 0xFFFFFFFC
                and state == 2
                and current["digest"] == pkg.header[-32:]
                and current["length"] == total
                and current["version"] == pkg.profile["version"],
                "结果未知，提交信息不匹配",
            )
            self.last = (self.sid, current)
            if reset:
                return self.reset()
            return "镜像已提交，等待手动复位，APP 待人工确认"
        except Exception:
            if self.stage in ("预检", "擦除", "传输"):
                try:
                    self.request(19, budget=0.25, token=self.sid, cleanup=True)
                except Exception as exc:
                    self.log(f"取消未确认 {exc}")
            raise

    def reset(self):
        self.stage = "复位"
        sid, d = self.last
        check(self.detect() == (d, 0xFFFFFFFC, 2), "复位目标已变化")
        self.request(20, token=sid, offset=d["length"], cleanup=True)
        self.last = None
        return "镜像已提交，已收到复位应答，APP 待人工确认"
