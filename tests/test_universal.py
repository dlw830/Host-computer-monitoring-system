import ctypes
import os
import struct
import tempfile
import unittest
from pathlib import Path

import lhfw
from rs485_bootloader import encode_frame
from universal import Cancelled, Client, capabilities, match

PROFILE = dict(zip(lhfw.FIELDS, [42, 1, 3, 2, 5, 2, 1, 0x08004000, 65536, 4, 0, 0]))
DLL = os.getenv("LH_SIM")


class Files(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.src = Path(self.tmp.name) / "app.bin"
        self.src.write_bytes(b"123456789")
        self.path = self.src.with_suffix(".lhfw")

    def test_package(self):
        f = lhfw.build(PROFILE, self.src)
        self.assertEqual(f.data, b"123456789\xff\xff\xff")
        self.assertEqual(f.profile, PROFILE)
        self.assertEqual(lhfw.parse(f.encode()), f)
        for data in (
            f.encode() + b"x",
            f.header + f.data[:-1],
            f.header + b"x" * 12,
            b"",
        ):
            with self.assertRaises(ValueError):
                lhfw.parse(data)

    def test_versions_are_independent_and_readable(self):
        self.assertEqual(lhfw.parse_version("2.5.0"), 0x00020500)
        self.assertEqual(lhfw.parse_version("0x00020000"), 0x00020000)
        self.assertEqual(lhfw.format_version(0x00020500), "2.5.0 (0x00020500)")
        with self.assertRaises(ValueError):
            lhfw.parse_version("2.256.0")
        profile = dict(PROFILE, min_boot="2.0.0", version="2.5.0")
        self.assertEqual(lhfw.parse_profile(profile)["version"], 0x00020500)
        self.assertEqual(
            lhfw.profile_for_file(profile),
            dict(PROFILE, min_boot="2.0.0", version="2.5.0"),
        )

    def test_intel(self):
        p = dict(PROFILE, base=0)
        raw = b":020000000102FB\n:0100040003F8\n:00000001FF"
        self.assertEqual(lhfw.intel(raw, p), b"\1\2\xff\xff\3")
        for bad in (
            raw[:16],
            raw.replace(b"FB", b"FA"),
            b":0100000003FC\n" + raw,
            raw + b"\n" + raw,
        ):
            with self.assertRaises(ValueError):
                lhfw.intel(bad, p)

    def test_bad_vector(self):
        with self.assertRaises(ValueError):
            lhfw.build(dict(PROFILE, arch=1), self.src)

    def test_bad_caps(self):
        for raw in (b"", b"xxx", b"\x02\x80\0\0", b"\x01\x80\xff\xff"):
            with self.assertRaises(ValueError):
                capabilities(raw, None)

    def test_old_or_unknown_protocol_stops_after_hello(self):
        for version in (0x100, 0x201, 0xFFFF):
            port = Port(None)

            def answer(frame):
                port.sent.append(frame[3])
                info = struct.pack(
                    "<HBBHIIII", version, 1, 0, 128, 4096, 28160, 0xFFFFFFFF, 512
                )
                port.buf = encode_frame(0x81, 0, bytes([0, 1, 1, 0, 0, 0, 0, 0]) + info)
                return len(frame)

            port.write = answer
            self.path.write_bytes(lhfw.build(PROFILE, self.src).encode())
            with self.assertRaisesRegex(ValueError, "0x0200"):
                Client(port, 1, lambda _: None).run(self.path, lambda _: True)
            self.assertEqual(port.sent, [1])

    def test_app_version_does_not_have_to_follow_boot_version(self):
        pkg = lhfw.build(dict(PROFILE, min_boot=2, version=1), self.src)
        device = dict(
            product=42, hw=1, boot=2, version=0, arch=2, partition=1,
            base=0x08004000, capacity=65536, alignment=4, write=4, chunk=64,
            payload=1024,
        )
        self.assertEqual(match(pkg, device, app_valid=False), 64)


class Port:
    baudrate = 115200

    def __init__(self, dll):
        self.dll = dll
        self.buf = b""
        self.drop = set()
        self.sent = []

    @property
    def in_waiting(self):
        return len(self.buf)

    def write(self, data):
        self.sent.append(data)
        buf = ctypes.create_string_buffer(125)
        n = self.dll.exchange(data, len(data), buf)
        if data[3] in self.drop:
            self.drop.remove(data[3])
        else:
            self.buf += buf.raw[:n]
        return len(data)

    def read(self, n):
        n = min(n, 7)
        data, self.buf = self.buf[:n], self.buf[n:]
        return data


@unittest.skipUnless(DLL, "set LH_SIM to compiled boot_v2/sim shared library")
class Native(unittest.TestCase):
    setUp = Files.setUp

    def device(self, arch=2, chunk=64, size=100):
        dll = ctypes.CDLL(DLL)
        data = bytearray(b"A" * size)
        if arch == 1:
            struct.pack_into("<II", data, 0, 0x20001000, 0x08004009)
        self.src.write_bytes(data)
        f = lhfw.build(
            dict(PROFILE, arch=arch, ram_lo=0x20000000, ram_hi=0x20001000), self.src
        )
        self.path.write_bytes(f.encode())
        dll.init(f.data, len(f.data), arch, chunk)
        self.port = Port(dll)
        self.client = Client(self.port, 1, lambda msg: None)
        self.count = dll.count

    def test_retries(self):
        self.device()
        self.port.drop = {16, 17, 18}
        self.client.run(self.path, lambda _: True)
        self.assertEqual([self.count(i) for i in range(3)], [1, 2, 1])

    def test_cross_arch_and_wrap(self):
        for arch, chunk in [(1, 64), (2, 128), (3, 256), (255, 512)]:
            self.device(arch, chunk, 65536)
            self.client.run(self.path, lambda _: True, False)
            self.assertEqual(self.count(1), 65536 // chunk)
            self.client.reset()

    def test_mismatch(self):
        self.device()
        self.path.write_bytes(lhfw.build(dict(PROFILE, product=1), self.src).encode())
        with self.assertRaises(ValueError):
            self.client.run(self.path, lambda _: True)
        self.assertNotIn(16, [f[3] for f in self.port.sent])
        # Independent device-side rejection, bypass PC checks.
        self.port.write(
            encode_frame(
                7, 0, b"S" * 8 + struct.pack("<I", 789) + self.path.read_bytes()[:100]
            )
        )
        self.assertEqual(self.port.buf[7], 7)
        self.assertEqual(self.count(0), 0)

    def test_cancel(self):
        self.device()
        self.client.cancelled = lambda: self.count(1) > 0
        with self.assertRaises(Cancelled):
            self.client.run(self.path, lambda _: True)
        self.assertEqual(self.count(2), 0)
        self.assertEqual(self.port.sent[-1][3], 19)

    def test_changed(self):
        self.device()
        with self.assertRaises(ValueError):
            self.client.run(self.path, lambda _: self.path.write_bytes(b"x"))
        self.assertEqual(self.count(0), 0)

    def test_probe(self):
        self.device()
        self.client.run()
        self.assertEqual([f[3] for f in self.port.sent], [1, 2, 3])

    def test_repeated_upgrades(self):
        self.device()
        for _ in range(30):
            self.client.run(self.path, lambda _: True, False)
        self.assertEqual(self.count(0), 30)
        self.assertEqual(self.count(2), 30)

    def test_lower_app_version_than_boot_is_accepted(self):
        self.device()
        self.path.write_bytes(
            lhfw.build(dict(PROFILE, version=1), self.src).encode()
        )
        self.client.run(self.path, lambda _: True, False)
        self.assertEqual(self.count(0), 1)

    def test_no_authorization(self):
        self.device()
        with self.assertRaises(ValueError):
            self.client.run(self.path, lambda _: False)
        self.assertEqual(self.count(0), 0)

    def test_lost_commit_response(self):
        self.device()
        write = self.port.write

        def drop(frame):
            if frame[3] == 18:
                self.port.drop.add(18)
            return write(frame)

        self.port.write = drop
        self.client.run(self.path, lambda _: True)
        self.assertEqual([self.count(i) for i in range(3)], [1, 2, 1])

    def test_flash_mismatch(self):
        self.device()
        self.src.write_bytes(b"X" * 100)
        self.path.write_bytes(lhfw.build(PROFILE, self.src).encode())
        with self.assertRaisesRegex(ValueError, "09"):
            self.client.run(self.path, lambda _: True)
        self.assertNotIn(20, [f[3] for f in self.port.sent])

    def test_wrong_address_and_crc(self):
        self.device()
        self.port.write(encode_frame(1, 0, address=2))
        self.port.write(encode_frame(1, 0)[:-2] + bytes(2))
        self.assertEqual(self.port.buf, b"")
        self.assertEqual(self.count(0), 0)
