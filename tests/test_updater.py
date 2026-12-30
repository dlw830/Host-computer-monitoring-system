import hashlib
import tempfile
import unittest
from pathlib import Path

from updater import (
    ReleaseAsset,
    ReleaseInfo,
    UpdateError,
    apply_self_update,
    checksum_from_manifest,
    parse_version,
    select_latest_release,
    update_available,
)


class UpdateTests(unittest.TestCase):
    def test_version_ordering_accepts_release_tag_style(self):
        self.assertEqual(parse_version("v3.3"), (3, 3, 0))
        self.assertEqual(parse_version("3.3.2"), (3, 3, 2))
        self.assertTrue(
            update_available(
                "3.3.1",
                ReleaseInfo(
                    "3.3.2",
                    "v3.3.2",
                    "V3.3.2",
                    "",
                    "https://example.invalid",
                    ReleaseAsset("LiHua-V3.3.2.exe", "https://example.invalid/exe", 10),
                    ReleaseAsset("SHA256SUMS.sha256", "https://example.invalid/sum", 77),
                ),
            )
        )

    def test_latest_release_ignores_legacy_tag_and_requires_matching_assets(self):
        executable = {
            "name": "LiHua-V3.3.2.exe",
            "browser_download_url": "https://example.invalid/LiHua-V3.3.2.exe",
            "size": 100,
        }
        checksums = {
            "name": "SHA256SUMS.sha256",
            "browser_download_url": "https://example.invalid/SHA256SUMS.sha256",
            "size": 80,
        }
        payload = [
            {
                "tag_name": "串口上位机",
                "draft": False,
                "prerelease": False,
                "assets": [],
            },
            {
                "tag_name": "v3.3.2",
                "draft": False,
                "prerelease": False,
                "name": "LiHua V3.3.2",
                "body": "在线升级",
                "html_url": "https://example.invalid/release",
                "assets": [executable, checksums],
            },
            {
                "tag_name": "v4.0",
                "draft": True,
                "prerelease": False,
                "assets": [executable, checksums],
            },
        ]
        release = select_latest_release(payload)
        self.assertEqual(release.version, "3.3.2")
        self.assertEqual(release.executable.name, "LiHua-V3.3.2.exe")

    def test_checksum_manifest_selects_requested_executable(self):
        digest = "a" * 64
        manifest = f"{digest}  LiHua-V3.3.2.exe\n{'b' * 64}  other.exe\n"
        self.assertEqual(
            checksum_from_manifest(manifest, "LiHua-V3.3.2.exe"), digest
        )
        with self.assertRaises(UpdateError):
            checksum_from_manifest(manifest, "missing.exe")

    def test_self_update_replaces_verified_file_and_keeps_backup(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            target = root / "LiHua-V3.2.exe"
            source = root / "LiHua-V3.3.2.exe"
            target.write_bytes(b"old executable")
            source.write_bytes(b"new executable")
            checksum = hashlib.sha256(source.read_bytes()).hexdigest()

            backup = apply_self_update(
                source, target, checksum, parent_pid=0, restart=False
            )

            self.assertEqual(target.read_bytes(), b"new executable")
            self.assertEqual(backup.read_bytes(), b"old executable")
            self.assertFalse(source.exists())


if __name__ == "__main__":
    unittest.main()
