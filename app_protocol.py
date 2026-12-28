"""TB01145K3 APP-side business protocol helpers."""

import binascii


APP_VERSION_PREFIX = bytes.fromhex("06 00 14 F0")


def crc16_xmodem(data):
    return binascii.crc_hqx(data, 0)


def encode_app_version_request():
    return APP_VERSION_PREFIX + crc16_xmodem(APP_VERSION_PREFIX).to_bytes(2, "little")


def decode_app_version_response(frame):
    if (
        len(frame) < 10
        or not frame.startswith(APP_VERSION_PREFIX)
        or len(frame) != 5 + frame[4]
    ):
        raise ValueError("APP 版本响应帧格式错误")
    calculated = crc16_xmodem(frame[:-2])
    received = int.from_bytes(frame[-2:], "little")
    if received != calculated and received.to_bytes(2, "little") != calculated.to_bytes(2, "big"):
        raise ValueError("APP 版本响应 CRC 错误")
    model_length, version_length = frame[5], frame[6]
    expected_length = model_length + version_length + 5
    if frame[4] != expected_length or not model_length or not version_length:
        raise ValueError("APP 版本响应长度错误")
    model_start = 8
    version_start = model_start + model_length
    model = frame[model_start:version_start].decode("ascii")
    version = frame[version_start:version_start + version_length].decode("ascii")
    return model, version


class AppVersionStream:
    def __init__(self):
        self.buffer = bytearray()

    def clear(self):
        self.buffer.clear()

    def feed(self, data):
        self.buffer.extend(data)
        while True:
            start = self.buffer.find(APP_VERSION_PREFIX)
            if start < 0:
                tail = len(APP_VERSION_PREFIX) - 1
                self.buffer[:] = self.buffer[-tail:]
                return None
            if start:
                del self.buffer[:start]
            if len(self.buffer) < 5:
                return None
            total = 5 + self.buffer[4]
            if total > 64:
                del self.buffer[:1]
                continue
            if len(self.buffer) < total:
                return None
            frame = bytes(self.buffer[:total])
            del self.buffer[:total]
            try:
                return decode_app_version_response(frame)
            except (UnicodeDecodeError, ValueError):
                continue
