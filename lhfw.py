"""LHFW 1: deterministic unsigned development packages, offline builder and verifier."""

import argparse
import hashlib
import json
import struct
import sys
import zlib
from dataclasses import dataclass
from pathlib import Path

MAX = 16 * 1024 * 1024
HEADER = struct.Struct("<4s16I32s")
FIELDS = "product hw_min hw_max min_boot version arch partition base capacity alignment ram_lo ram_hi".split()


def check(condition, reason):
    if not condition:
        raise ValueError(reason)


def bounded(path, limit):
    with Path(path).open("rb") as f:
        data = f.read(limit + 1)
    check(0 < len(data) <= limit, f"文件为空或超过 {limit} B")
    return data


def parse_version(value):
    """Parse a uint32 or major.minor.patch value in the default PC/firmware format."""
    if isinstance(value, int):
        number = value
    else:
        text = str(value).strip()
        if "." in text:
            parts = text.split(".")
            check(len(parts) == 3 and all(part.isdigit() for part in parts), "版本格式错误")
            major, minor, patch = (int(part) for part in parts)
            check(0 <= major <= 0xFFFF and 0 <= minor <= 0xFF and 0 <= patch <= 0xFF,
                  "版本分量超出范围")
            number = (major << 16) | (minor << 8) | patch
        else:
            try:
                number = int(text, 16 if text.lower().startswith("0x") else 10)
            except ValueError:
                raise ValueError("版本必须是整数、0x 十六进制或 major.minor.patch") from None
    check(type(number) is int and 0 <= number <= 0xFFFFFFFF, "版本字段必须为 uint32")
    return number


def version_text(value):
    """Return only the readable semantic form of a uint32 version."""
    value = parse_version(value)
    return f"{value >> 16}.{(value >> 8) & 0xFF}.{value & 0xFF}"


def format_version(value):
    """Return the semantic and raw forms of a uint32 version."""
    value = parse_version(value)
    return f"{version_text(value)} (0x{value:08X})"


def profile_ok(p):
    check(
        isinstance(p, dict) and set(p) == set(FIELDS),
        f"产品定义必须包含且仅包含 {FIELDS}",
    )
    check(
        all(type(i) is int and 0 <= i <= 0xFFFFFFFF for i in p.values()),
        "字段必须为 uint32",
    )
    check(
        p["product"] and p["partition"] and p["hw_min"] <= p["hw_max"],
        "产品、分区或硬件范围错误",
    )
    check(p["arch"] in (1, 2, 3, 255), "未知架构")
    check(0 < p["capacity"] <= MAX and p["base"] + p["capacity"] <= 2**32, "分区越界")
    check(1 <= p["alignment"] <= 512, "镜像对齐错误")
    return p


def parse_profile(p):
    """Validate a file profile and normalize readable version fields to uint32."""
    check(isinstance(p, dict) and set(p) == set(FIELDS), "产品定义字段不完整或包含未知字段")
    normalized = dict(p)
    normalized["min_boot"] = parse_version(p["min_boot"])
    normalized["version"] = parse_version(p["version"])
    return profile_ok(normalized)


def profile_for_file(p):
    """Use readable version values when saving a reusable product definition."""
    normalized = parse_profile(p)
    return dict(
        normalized,
        min_boot=version_text(normalized["min_boot"]),
        version=version_text(normalized["version"]),
    )


def vectors(p, data):
    if p["arch"] == 1:
        check(len(data) >= 8, "向量缺失")
        sp, pc = struct.unpack_from("<II", data)
        check(p["ram_lo"] < sp <= p["ram_hi"] and sp % 8 == 0, "初始栈错误")
        check(pc & 1 and p["base"] <= pc - 1 < p["base"] + len(data), "Thumb 入口错误")


def intel(raw, p):
    base, cap = p["base"], p["capacity"]
    buf, used = bytearray(b"\xff") * cap, bytearray(cap)
    ext = end = 0
    eof = False
    for line in raw.decode("ascii").splitlines():
        if not line.strip():
            continue
        check(
            not eof and line.startswith(":") and len(line) <= 521, "HEX 记录或 EOF 错误"
        )
        r = bytes.fromhex(line[1:])
        check(
            len(r) >= 5 and len(r) == r[0] + 5 and sum(r) % 256 == 0,
            "HEX 长度/校验和错误",
        )
        addr, kind, data = int.from_bytes(r[1:3], "big"), r[3], r[4:-1]
        if kind == 0:
            off = ext + addr - base
            check(
                0 <= off <= cap - len(data) and addr + len(data) <= 65536,
                "HEX 地址越界",
            )
            for i, b in enumerate(data, off):
                check(not used[i] or buf[i] == b, "HEX 重叠冲突")
                used[i], buf[i] = 1, b
            if data:
                end = max(end, off + len(data))
        elif kind == 1 and not addr and not data:
            eof = True
        elif kind in (2, 4) and not addr and len(data) == 2:
            ext = int.from_bytes(data, "big") << (4 if kind == 2 else 16)
        else:
            check(kind in (3, 5) and not addr and len(data) == 4, "未知 HEX 记录")
    check(
        eof and end and all(used[: 8 if p["arch"] == 1 else 1]), "缺少 EOF 或起始数据"
    )
    return bytes(buf[:end])


@dataclass(frozen=True)
class Package:
    header: bytes
    data: bytes

    @property
    def profile(self):
        return dict(zip(FIELDS, HEADER.unpack(self.header)[2:14]))

    def encode(self):
        return self.header + self.data + hashlib.sha256(self.header).digest()

    def describe(self):
        return dict(
            self.profile,
            size=len(self.data),
            crc32=zlib.crc32(self.data),
            sha256=self.header[-32:].hex(),
            signed=False,
        )


def validate_header(header):
    check(len(header) == HEADER.size, "包头长度错误")
    magic, fmt, *values = HEADER.unpack(header)
    check(magic == b"LHFW" and fmt == 0x10000 and values[14] == 0, "未知格式或授权策略")
    p = dict(zip(FIELDS, values))
    profile_ok(p)
    n = values[12]
    check(0 < n <= p["capacity"] and n % p["alignment"] == 0, "长度或对齐错误")
    return p, n


def parse(blob):
    h, data = blob[: HEADER.size], blob[HEADER.size : -32]
    check(hashlib.sha256(h).digest() == blob[-32:], "包头摘要错误")
    p, n = validate_header(h)
    check(
        len(data) == n and zlib.crc32(data) == HEADER.unpack(h)[15], "长度或 CRC32 错误"
    )
    check(hashlib.sha256(data).digest() == h[-32:], "SHA256 错误")
    vectors(p, data)
    return Package(h, data)


def build(profile, source):
    profile_ok(profile)
    ext = Path(source).suffix.lower()
    check(ext in (".hex", ".ihx", ".bin"), "仅支持 APP HEX/IHX/BIN")
    raw = bounded(source, MAX if ext == ".bin" else MAX * 4)
    data = raw if ext == ".bin" else intel(raw, profile)
    vectors(profile, data)
    data += b"\xff" * (-len(data) % profile["alignment"])
    header = HEADER.pack(
        b"LHFW",
        0x10000,
        *(profile[k] for k in FIELDS),
        len(data),
        zlib.crc32(data),
        0,
        hashlib.sha256(data).digest(),
    )
    return parse(Package(header, data).encode())


def load(path):
    return parse(bounded(path, MAX + HEADER.size + 32))


def unique(items):
    check(len(dict(items)) == len(items), "重复字段")
    return dict(items)


def main():
    cli = argparse.ArgumentParser(description="LHFW 1.0 unsigned development packages")
    sub = cli.add_subparsers(dest="cmd", required=True)
    new = sub.add_parser("pack")
    for k in ("profile", "source", "output"):
        new.add_argument(k)
    sub.add_parser("verify").add_argument("file")
    args = cli.parse_args()
    try:
        if args.cmd == "pack":
            pkg = build(
                parse_profile(json.loads(
                    bounded(args.profile, 16384).decode("utf-8-sig"),
                    object_pairs_hook=unique,
                )),
                args.source,
            )
            check(Path(args.output).suffix.lower() == ".lhfw", "输出应为 .lhfw")
            with open(args.output, "xb") as f:
                f.write(pkg.encode())
        else:
            pkg = load(args.file)
        print(json.dumps(pkg.describe(), indent=2))
    except (ValueError, OSError) as error:
        print(error, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
