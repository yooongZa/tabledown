"""Install the optional, pinned SheetJS CE reader next to this skill, once."""

import argparse
import shutil
import urllib.request
from hashlib import sha256
from pathlib import Path

VERSION = "0.20.3"
URL = f"https://cdn.sheetjs.com/xlsx-{VERSION}/package/dist/xlsx.full.min.js"
DIGEST = "cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41"
library = Path(__file__).resolve().parents[1] / ".runtime" / f"sheetjs-{VERSION}.cjs"


def verify(data):
    if sha256(data).hexdigest() != DIGEST:
        raise ValueError("sheetjs_checksum_mismatch")


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--from-file", type=Path, help="Local SheetJS CE xlsx.full.min.js for offline setup")
    args = ap.parse_args()
    if not shutil.which("node"):
        ap.error("Install Node.js first.")
    if library.parent.is_symlink() or library.is_symlink():
        ap.error("Unexpected runtime link.")
    if library.exists():
        verify(library.read_bytes())
    else:
        with (
            args.from_file.open("rb") if args.from_file else urllib.request.urlopen(URL, timeout=25)
        ) as stream:
            data = stream.read(2_000_000)
        verify(data)
        library.parent.mkdir(exist_ok=True)
        with library.open("xb") as f:
            f.write(data)
    print(f"SheetJS CE {VERSION} ready for local XLSB parsing.")


if __name__ == "__main__":
    main()
