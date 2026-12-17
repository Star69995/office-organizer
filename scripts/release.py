"""Build, sign and publish a GitHub release the in-app updater picks up.

Usage: python scripts/release.py [--dry] [--yes] [notes.md]
  --dry   build + sign + write dist/latest.json, publish nothing
  --yes   don't ask before publishing
  notes   release notes file; default = commit subjects since the last release
Bump office_organizer/version.py, commit and push first: the release is tagged at the pushed HEAD.
Signing key: $OFFICE_ORGANIZER_KEY (base64) or ~/.office-organizer/update.key (scripts/keygen.py).
"""

import base64
import json
import os
import re
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

from nacl.signing import SigningKey

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build import ROOT, build  # noqa: E402

REPO = "Star69995/office-organizer"


def out(*cmd: str) -> str:
    return subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, check=True).stdout.strip()


def fail(msg: str):
    sys.exit(f"\n{msg}")


def notes_from_commits() -> str:
    since = ""
    try:
        last = out("gh", "release", "view", "--repo", REPO, "--json", "tagName", "-q", ".tagName")
        out("git", "fetch", "--tags", "-q")
        since = f"{last}..HEAD"
    except subprocess.CalledProcessError:
        pass
    skip = re.compile(r"^(docs|chore|style|ci|build|test)(\(.*?\))?!?:", re.I)
    lines = [re.sub(r"^\w+(\(.*?\))?!?:\s*", "", s) for s in out("git", "log", *([since] if since else []), "--no-merges", "--format=%s").splitlines() if s and not skip.match(s)]
    return "\n".join(f"- {s[:1].upper()}{s[1:]}" for s in lines) or "- Small fixes"


def main() -> None:
    args = sys.argv[1:]
    dry, yes = "--dry" in args, "--yes" in args
    notes_file = next((a for a in args if not a.startswith("--")), None)
    version = re.search(r'__version__\s*=\s*"([^"]+)"', (ROOT / "office_organizer" / "version.py").read_text(encoding="utf-8")).group(1)
    tag = f"v{version}"

    if not dry:
        if out("git", "status", "--porcelain"):
            fail("Commit your changes first - the release is tagged at HEAD.")
        try:
            pushed = out("git", "rev-parse", "@{u}")
        except subprocess.CalledProcessError:
            pushed = ""
        if out("git", "rev-parse", "HEAD") != pushed:
            fail("Push first - HEAD isn't on the remote branch.")
        if subprocess.run(["gh", "release", "view", tag, "--repo", REPO], capture_output=True).returncode == 0:
            fail(f"Release {tag} already exists - bump office_organizer/version.py.")

    notes = Path(notes_file).read_text(encoding="utf-8").strip() if notes_file else notes_from_commits()
    print(f"\nRelease {tag}{' (dry run)' if dry else ''} - notes:\n\n{notes}\n")
    if not dry and not yes:
        if input(f"Build and publish {tag}? [y/N] ").strip().lower() not in ("y", "yes"):
            fail("Cancelled.")

    key_b64 = os.environ.get("OFFICE_ORGANIZER_KEY") or (Path.home() / ".office-organizer" / "update.key").read_text(encoding="ascii")
    exe = build()
    signature = base64.b64encode(SigningKey(base64.b64decode(key_b64.strip())).sign(exe.read_bytes()).signature).decode()
    latest = {
        "version": version,
        "notes": notes,
        "pub_date": datetime.now(timezone.utc).isoformat(),
        "url": f"https://github.com/{REPO}/releases/download/{tag}/OfficeOrganizer.exe",
        "signature": signature,
    }
    latest_path = ROOT / "dist" / "latest.json"
    latest_path.write_text(json.dumps(latest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    notes_path = ROOT / "dist" / "release-notes.md"
    notes_path.write_text(notes + "\n", encoding="utf-8")
    print(f"\nWrote {latest_path}")
    if dry:
        print("Dry run - nothing published.")
        return
    subprocess.run(
        ["gh", "release", "create", tag, str(exe), str(latest_path), "--repo", REPO,
         "--target", out("git", "rev-parse", "HEAD"), "--title", f"Office Organizer {version}", "--notes-file", str(notes_path)],
        check=True, cwd=ROOT,
    )
    print(f"\nPublished {tag}")


if __name__ == "__main__":
    main()
