"""Optional one-time download of official Tesseract language and orientation data."""

import argparse
import hashlib
import os
import shutil
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import urlopen


REVISION = "e12c65a915945e4c28e237a9b52bc4a8f39a0cec"
UPSTREAM = f"https://raw.githubusercontent.com/tesseract-ocr/tessdata_best/{REVISION}"
SHA256 = {
    "LICENSE": "a6cba85bc92e0cff7a450b1d873c0eaa2e9fc96bf472df0247a26bec77bf3ff9",
    "eng.traineddata": "8280aed0782fe27257a68ea10fe7ef324ca0f8d85bd2fd145d1c2b560bcb66ba",
    "osd.traineddata": "9cf5d576fcc47564f11265841e5ca839001e7e6f38ff7f7aacf46d15a96b00ff",
    "vie.traineddata": "b6b49293d95d0b6dbd8780174627e82c75be957b6f4ed9862155540d6b00bb45",
}


def verify(path, expected):
    if path.is_symlink() or not path.is_file():
        raise ValueError(f"Expected a regular file for {path.name}")
    with path.open("rb") as stream:
        digest = hashlib.file_digest(stream, "sha256").hexdigest()
    if digest != expected:
        raise ValueError(f"SHA-256 mismatch for {path.name}. Choose an empty destination.")


def install(directory):
    directory.mkdir(parents=True, exist_ok=True)
    missing = []
    for name, expected in SHA256.items():
        path = directory / name
        if path.exists() or path.is_symlink():
            verify(path, expected)
        else:
            missing.append(name)
    if not missing:
        return
    with TemporaryDirectory(dir=directory) as temporary:
        staging = Path(temporary)
        for name in missing:
            path = staging / name
            with urlopen(f"{UPSTREAM}/{name}", timeout=90) as response, path.open("xb") as stream:
                shutil.copyfileobj(response, stream)
            verify(path, SHA256[name])
        for name in missing:
            # Do not replace a file created by another process during the download.
            os.link(staging / name, directory / name)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--directory", type=Path, default=Path("tessdata"))
    args = parser.parse_args()
    try:
        install(args.directory)
    except (OSError, ValueError) as error:
        parser.exit(1, f"Setup failed. {error}\n")
    print("Verified the English, Vietnamese, and orientation models and their license.")
