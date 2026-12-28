"""方案 C (0x0200) 帧编解码与发现应答。"""

from __future__ import annotations

import struct
import zlib
from dataclasses import dataclass

SOF = bytes.fromhex("A5 5A")
MAX_FRAME_PAYLOAD = 1024
CMD_HELLO = 1
CMD_GET_INFO = 2


class ProtocolError(ValueError):
    """A received protocol frame or response is malformed."""


def crc16_ccitt_false(data: bytes) -> int:
    """CRC-16/CCITT-FALSE (poly=0x1021, init=0xFFFF, xorout=0)."""
    crc = 0xFFFF
    for value in data:
        crc ^= value << 8
        for _ in range(8):
            if crc & 0x8000:
                crc = ((crc << 1) ^ 0x1021) & 0xFFFF
            else:
                crc = (crc << 1) & 0xFFFF
    return crc


def crc32_iso_hdlc(data: bytes) -> int:
    """CRC-32/ISO-HDLC, identical to zlib.crc32 for a complete buffer."""
    return zlib.crc32(data) & 0xFFFFFFFF


def encode_frame(
    command: int, sequence: int, payload: bytes = b"", address: int = 0x01
) -> bytes:
    """Encode one host request frame."""
    if not 0 <= address <= 0xFE:
        raise ProtocolError("设备地址必须在 0x00..0xFE，广播地址 0xFF 不可用")
    if not 0 <= command <= 0xFF or not 0 <= sequence <= 0xFF:
        raise ProtocolError("CMD 和 SEQ 必须是 8 位无符号数")
    if len(payload) > MAX_FRAME_PAYLOAD:
        raise ProtocolError("协议负载过长")
    body = struct.pack("<BBBH", address, command, sequence, len(payload)) + payload
    return SOF + body + struct.pack("<H", crc16_ccitt_false(body))


@dataclass(frozen=True)
class BootFrame:
    address: int
    command: int
    sequence: int
    payload: bytes
    raw: bytes


class FrameStreamParser:
    """Byte-stream parser with noise removal, split-frame and sticky-frame support."""

    def __init__(self, max_payload: int = MAX_FRAME_PAYLOAD):
        self.max_payload = max_payload
        self.buffer = bytearray()
        self.errors: list[str] = []

    def clear(self) -> None:
        self.buffer.clear()
        self.errors.clear()

    def feed(self, data: bytes) -> list[BootFrame]:
        self.buffer.extend(data)
        frames: list[BootFrame] = []
        self.errors.clear()

        while True:
            start = self.buffer.find(SOF)
            if start < 0:
                # Preserve a possible first SOF byte split across reads.
                self.buffer[:] = b"\xa5" if self.buffer.endswith(b"\xa5") else b""
                break
            if start:
                del self.buffer[:start]
            if len(self.buffer) < 7:
                break

            payload_length = struct.unpack_from("<H", self.buffer, 5)[0]
            if payload_length > self.max_payload:
                self.errors.append(f"LEN={payload_length} 超过上限 {self.max_payload}")
                del self.buffer[0]
                continue

            total_length = 9 + payload_length
            if len(self.buffer) < total_length:
                break

            raw = bytes(self.buffer[:total_length])
            body = raw[2 : 7 + payload_length]
            received_crc = struct.unpack_from("<H", raw, 7 + payload_length)[0]
            calculated_crc = crc16_ccitt_false(body)
            if received_crc != calculated_crc:
                self.errors.append(
                    f"响应 CRC16 错误: received=0x{received_crc:04X}, calculated=0x{calculated_crc:04X}"
                )
                del self.buffer[0]
                continue

            frames.append(
                BootFrame(
                    address=raw[2],
                    command=raw[3],
                    sequence=raw[4],
                    payload=raw[7 : 7 + payload_length],
                    raw=raw,
                )
            )
            del self.buffer[:total_length]

        # Bound garbage accumulation even if a hostile stream never completes.
        if len(self.buffer) > self.max_payload + 9:
            self.buffer[:] = self.buffer[-2:]
        return frames


@dataclass(frozen=True)
class BootResponse:
    frame: BootFrame
    status: int
    request_command: int
    expected_sequence: int
    session_state: int
    expected_offset: int
    extra: bytes

    @classmethod
    def from_frame(cls, frame: BootFrame) -> "BootResponse":
        if len(frame.payload) < 8:
            raise ProtocolError(f"响应 DATA 长度 {len(frame.payload)} 小于固定前缀 8")
        status, request_command, expected_sequence, session_state = frame.payload[:4]
        expected_offset = struct.unpack_from("<I", frame.payload, 4)[0]
        return cls(
            frame=frame,
            status=status,
            request_command=request_command,
            expected_sequence=expected_sequence,
            session_state=session_state,
            expected_offset=expected_offset,
            extra=frame.payload[8:],
        )


@dataclass(frozen=True)
class DeviceInfo:
    protocol_version: int
    boot_major: int
    boot_minor: int
    max_chunk: int
    app_base: int
    app_capacity: int
    image_state: int
    flash_page_size: int

    @classmethod
    def from_response(cls, response: BootResponse) -> "DeviceInfo":
        if len(response.extra) != 22:
            raise ProtocolError(
                f"HELLO/GET_INFO 附加信息应为 22 字节，实际 {len(response.extra)}"
            )
        protocol_version = struct.unpack_from("<H", response.extra, 0)[0]
        boot_major = response.extra[2]
        boot_minor = response.extra[3]
        max_chunk = struct.unpack_from("<H", response.extra, 4)[0]
        app_base, app_capacity, image_state, flash_page_size = struct.unpack_from(
            "<IIII", response.extra, 6
        )
        return cls(
            protocol_version,
            boot_major,
            boot_minor,
            max_chunk,
            app_base,
            app_capacity,
            image_state,
            flash_page_size,
        )
