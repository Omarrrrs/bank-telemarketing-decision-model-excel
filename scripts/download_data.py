"""Download the UCI Bank Marketing archive and extract bank-full.csv and bank-names.txt into data/raw/.

The repository already contains both files (the CC BY 4.0 licence permits redistribution with
attribution), so this script is only needed to re-create data/raw/ from the original source or to
confirm that the committed copy is byte-identical to the published one.

Source: Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning
Repository. https://doi.org/10.24432/C5K306 (CC BY 4.0).

The download (about 1 MB) can be slow. The archive contains two inner archives; only bank.zip is used:
  bank+marketing.zip -> bank.zip -> bank-full.csv, bank-names.txt

Usage
  python scripts/download_data.py                  # download from UCI, verify, extract
  python scripts/download_data.py --zip FILE       # use an archive downloaded by hand
  python scripts/download_data.py --out DIR        # extract somewhere else (default data/raw)
Existing files are only replaced with --force. Exit code 1 if a checksum does not match.
"""
import argparse
import hashlib
import io
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
URL = "https://archive.ics.uci.edu/static/public/222/bank+marketing.zip"
LANDING_PAGE = "https://archive.ics.uci.edu/dataset/222/bank+marketing"

# SHA-256 of the archive as downloaded for this project (1,023,843 bytes, the size UCI lists).
# UCI may re-package the archive: a different outer checksum is only a warning; the extracted files
# must still match.
ARCHIVE_SHA256 = "e0bf5f5de5b846e2f18e9d90606637267d46dfa260e0f17bb12e605db5efbeb4"
FILES = {  # file inside bank.zip -> expected SHA-256
    "bank-full.csv": "d1513ec63b385506f7cfce9f2c5caa9fe99e7ba4e8c3fa264b3aaf0f849ed32d",
    "bank-names.txt": "3899a77082573ed676a7dfce3765a5307915c7f11b1fe2f6f55fd3c5467c12f7",
}


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def fetch(url: str) -> bytes:
    print(f"Downloading {url} ...")
    req = urllib.request.Request(url, headers={"User-Agent": "python-urllib (dataset download script)"})
    with urllib.request.urlopen(req, timeout=300) as resp:
        return resp.read()


def extract(archive: bytes, out: Path, force: bool) -> None:
    if sha256(archive) != ARCHIVE_SHA256:
        print("Warning: the archive checksum differs from the recorded one (UCI may have re-packaged it); "
              "checking the extracted files instead.")
    with zipfile.ZipFile(io.BytesIO(archive)) as outer:
        inner = zipfile.ZipFile(io.BytesIO(outer.read("bank.zip")))
    out.mkdir(parents=True, exist_ok=True)
    failed = False
    for name, expected in FILES.items():
        data = inner.read(name)
        actual = sha256(data)
        target = out / name
        if actual != expected:
            print(f"FAIL {name}: SHA-256 {actual} (expected {expected})")
            failed = True
            continue
        if target.exists() and not force:
            same = sha256(target.read_bytes()) == expected
            print(f"Kept {target.relative_to(ROOT) if target.is_relative_to(ROOT) else target} "
                  f"({'identical to the source' if same else 'DIFFERS from the source: use --force'})")
            failed |= not same
            continue
        with tempfile.NamedTemporaryFile(dir=out, delete=False) as tmp:
            tmp.write(data)
        Path(tmp.name).replace(target)
        print(f"Wrote {name} ({len(data):,} bytes, SHA-256 verified)")
    if failed:
        sys.exit(1)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--zip", type=Path, help="use a local copy of bank+marketing.zip instead of downloading")
    ap.add_argument("--out", type=Path, default=ROOT / "data" / "raw", help="output folder (default data/raw)")
    ap.add_argument("--force", action="store_true", help="overwrite existing files")
    args = ap.parse_args()
    archive = args.zip.read_bytes() if args.zip else fetch(URL)
    extract(archive, args.out.resolve(), args.force)
    print(f"Done. Dataset page and licence: {LANDING_PAGE}")


if __name__ == "__main__":
    main()
