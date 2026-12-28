import unittest

from rs485_bootloader import (
    CMD_GET_INFO,
    CMD_HELLO,
    FrameStreamParser,
    crc16_ccitt_false,
    crc32_iso_hdlc,
    encode_frame,
)


class AlgorithmTests(unittest.TestCase):
    def test_fixed_vectors(self):
        self.assertEqual(crc16_ccitt_false(b"123456789"), 0x29B1)
        self.assertEqual(crc32_iso_hdlc(b"123456789"), 0xCBF43926)
        self.assertEqual(
            encode_frame(CMD_HELLO, 0).hex(" ").upper(),
            "A5 5A 01 01 00 00 00 E9 CD",
        )

    def test_stream_parser_split_sticky_and_noise(self):
        parser = FrameStreamParser()
        first = encode_frame(CMD_HELLO, 0)
        second = encode_frame(CMD_GET_INFO, 1)
        self.assertEqual(parser.feed(b"noise\xa5"), [])
        frames = parser.feed(first[1:5])
        self.assertEqual(frames, [])
        frames = parser.feed(first[5:] + second)
        self.assertEqual([frame.command for frame in frames], [CMD_HELLO, CMD_GET_INFO])

    def test_stream_parser_rejects_bad_crc_and_resynchronizes(self):
        parser = FrameStreamParser()
        damaged = bytearray(encode_frame(CMD_HELLO, 0))
        damaged[-1] ^= 0x80
        good = encode_frame(CMD_GET_INFO, 1)
        frames = parser.feed(bytes(damaged) + good)
        self.assertTrue(parser.errors)
        self.assertEqual(len(frames), 1)
        self.assertEqual(frames[0].command, CMD_GET_INFO)

    def test_stream_parser_rejects_oversize_length_and_resynchronizes(self):
        parser = FrameStreamParser(max_payload=132)
        invalid_header = b"\xa5\x5a\x01\x81\x00\xff\xff"
        good = encode_frame(CMD_HELLO, 0xFF)
        frames = parser.feed(invalid_header + good)
        self.assertTrue(parser.errors)
        self.assertEqual(len(frames), 1)
        self.assertEqual(frames[0].sequence, 0xFF)
