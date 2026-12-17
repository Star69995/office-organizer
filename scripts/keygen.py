"""Create the update-signing key pair (once).

Private key -> ~/.office-organizer/update.key (never commit, never lose: without it no update
can be published that existing copies accept). Public key -> printed and written into
office_organizer/updater.py (PUBLIC_KEY). Refuses to overwrite an existing private key.
"""

import base64
import re
import sys
from pathlib import Path

from nacl.signing import SigningKey

KEY = Path.home() / ".office-organizer" / "update.key"
UPDATER = Path(__file__).resolve().parent.parent / "office_organizer" / "updater.py"

if KEY.exists():
    sys.exit(f"{KEY} already exists - not overwriting (copies in the field trust its public key).")
key = SigningKey.generate()
KEY.parent.mkdir(parents=True, exist_ok=True)
KEY.write_text(base64.b64encode(bytes(key)).decode(), encoding="ascii")
public = base64.b64encode(bytes(key.verify_key)).decode()
text = UPDATER.read_text(encoding="utf-8")
UPDATER.write_text(re.sub(r'PUBLIC_KEY = "[^"]*"', f'PUBLIC_KEY = "{public}"', text), encoding="utf-8")
print(f"private key: {KEY}\npublic key written to {UPDATER}: {public}")
