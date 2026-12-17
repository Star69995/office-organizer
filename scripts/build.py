"""Build dist/OfficeOrganizer.exe (one file, no console). Used by scripts/release.py."""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def build() -> Path:
    subprocess.run(
        [
            sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
            "--name", "OfficeOrganizer",
            "--icon", str(ROOT / "assets" / "icon.ico"),
            "--add-data", f"{ROOT / 'office_organizer' / 'ui'};office_organizer/ui",
            "--distpath", str(ROOT / "dist"), "--workpath", str(ROOT / "build"), "--specpath", str(ROOT / "build"),
            str(ROOT / "app.py"),
        ],
        check=True, cwd=ROOT,
    )
    return ROOT / "dist" / "OfficeOrganizer.exe"


if __name__ == "__main__":
    print(build())
