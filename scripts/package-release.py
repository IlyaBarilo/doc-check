"""Package the verified HTML for offline use and generate release checksums."""

import hashlib
import re
import shutil
import sys
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


def package_release(site, output, tag):
    output.mkdir(parents=True, exist_ok=True)
    file_tag = re.sub(r"[^A-Za-z0-9._-]", "_", tag)
    if file_tag.lower() in {"latest", "latest-update"}:
        file_tag = f"tag-{file_tag}"
    app = site / "doc-check.html"
    full = [app, site / "README.md", site / "CHANGELOG.md", site / "LICENSE"]
    for folder in ("docs", "specs"):
        full.extend(sorted((site / folder).rglob("*.md")))

    for suffix, files in [("", full), ("-update", [app])]:
        latest = output / f"doc-check-latest{suffix}.zip"
        versioned = output / f"doc-check-{file_tag}{suffix}.zip"
        with ZipFile(latest, "w", compression=ZIP_DEFLATED) as archive:
            for file in files:
                archive.write(file, file.relative_to(site))
        shutil.copyfile(latest, versioned)

        digest = hashlib.sha256(latest.read_bytes()).hexdigest()
        for archive_path in (latest, versioned):
            checksum = archive_path.with_suffix(".zip.sha256")
            checksum.write_text(f"{digest}  {archive_path.name}\n", encoding="ascii")


if __name__ == "__main__":
    site, output, tag = sys.argv[1:]
    package_release(Path(site), Path(output), tag)
