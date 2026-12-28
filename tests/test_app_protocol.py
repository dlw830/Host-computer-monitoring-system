import unittest

from app_protocol import (
    APP_VERSION_PREFIX,
    AppVersionStream,
    crc16_xmodem,
    decode_app_version_response,
    encode_app_version_request,
)


def response(model=b"TB01145K-3", version=b"2.5.0", big_endian=True):
    payload_length = len(model) + len(version) + 5
    body = (
        APP_VERSION_PREFIX
        + bytes([payload_length, len(model), len(version), 0])
        + model
        + version
    )
    crc = crc16_xmodem(body)
    return body + crc.to_bytes(2, "big" if big_endian else "little")


class AppProtocolTests(unittest.TestCase):
    def test_request_has_xmodem_crc(self):
        frame = encode_app_version_request()
        self.assertEqual(frame[:4], APP_VERSION_PREFIX)
        self.assertEqual(int.from_bytes(frame[-2:], "little"), crc16_xmodem(frame[:4]))

    def test_response_accepts_firmware_and_little_endian_crc(self):
        for big_endian in (True, False):
            self.assertEqual(
                decode_app_version_response(response(big_endian=big_endian)),
                ("TB01145K-3", "2.5.0"),
            )

    def test_stream_handles_noise_and_split_response(self):
        parser = AppVersionStream()
        frame = response()
        self.assertIsNone(parser.feed(b"\xaa\x55" + frame[:5]))
        self.assertEqual(parser.feed(frame[5:]), ("TB01145K-3", "2.5.0"))

    def test_bad_crc_is_ignored(self):
        parser = AppVersionStream()
        bad = bytearray(response())
        bad[-1] ^= 1
        self.assertIsNone(parser.feed(bad))


if __name__ == "__main__":
    unittest.main()
