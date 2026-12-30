"""Build the portable Windows application without cleaning unrelated releases."""
from pathlib import Path
import hashlib
import subprocess
import sys


def main():
    root = Path(__file__).resolve().parent
    work = root / "build" / "onefile"
    name = "LiHua-V3.3.2"
    dest = root / "dist"
    args = [sys.executable, "-m", "PyInstaller", "--onefile", "--windowed",
            "--noconfirm", "--noupx", "--name", name, "--icon", str(root / "app.ico"),
            "--distpath", str(dest), "--specpath", str(work), "--workpath", str(work),
            "--hidden-import", "openpyxl"]
    for asset in ("app.ico", "app.png", "lihua_logo.png", "scifi_background.png"):
        args.extend(["--add-data", f"{root / asset};."])
    subprocess.run([*args, str(root / "serial_monitor.py")], cwd=root, check=True)
    exe = dest / (name + ".exe")
    digest = hashlib.sha256(exe.read_bytes()).hexdigest()
    manifest = dest / "SHA256SUMS.sha256"
    temporary = manifest.with_suffix(".tmp")
    temporary.write_bytes(f"{digest}  {exe.name}\n".encode("ascii"))
    temporary.replace(manifest)
    print(exe, digest)


if __name__ == "__main__":
    main()
