"""Prepare a signed local web artifact. No network or implicit key selection."""
import argparse
import base64
import json
from pathlib import Path
import sys

from cryptography.hazmat.primitives.serialization import load_pem_private_key

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import update_feed
import web_assets


def package(ui, version, key):
    item = web_assets.payload(ui, version)
    signature = key.sign(update_feed.canonical(item))
    raw = json.dumps({"payload": item, "signature": base64.b64encode(signature).decode()},
                     ensure_ascii=False).encode()
    web_assets.verify(raw)
    return raw


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--key", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    raw = package(ROOT / "ui", args.version, load_pem_private_key(args.key.read_bytes(), None))
    with args.output.open("xb") as dest:
        dest.write(raw)
