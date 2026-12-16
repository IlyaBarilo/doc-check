"""Package the offline HTML and the self-contained Windows x64 CLI."""

import argparse
import hashlib
import re
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import urlopen
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
NODE = "v24.24.0"
NODE_DIST = f"node-{NODE}-win-x64"
# https://nodejs.org/dist/v24.24.0/SHASUMS256.txt
NODE_SHA256 = "97cde0e6f2bfc44422cdb37ea507ca06f257b8bd70852ee532d44684e46561fc"


def portable_zip(destination, site, file_tag, node_zip):
    with TemporaryDirectory(prefix="doc-check-build-") as workdir:
        if node_zip is None:
            node_zip = Path(workdir) / f"{NODE_DIST}.zip"
            with urlopen(f"https://nodejs.org/dist/{NODE}/{node_zip.name}", timeout=90) as response:
                with node_zip.open("wb") as target:
                    shutil.copyfileobj(response, target)
        if hashlib.sha256(node_zip.read_bytes()).hexdigest() != NODE_SHA256:
            raise ValueError(f"SHA-256 mismatch for {NODE_DIST}.zip")

        bundle = Path(workdir) / "doc-check.cjs"
        subprocess.run(["node", ROOT / "scripts/build-cli.mjs", bundle], check=True)
        portable = ROOT / "scripts/portable"
        with ZipFile(node_zip) as node, ZipFile(destination, "w", compression=ZIP_DEFLATED) as archive:
            def text(name, content):
                archive.writestr("doc-check-cli/" + name, content.replace("\r\n", "\n").replace("\n", "\r\n"))

            with node.open(f"{NODE_DIST}/node.exe") as src, archive.open("doc-check-cli/runtime/node.exe", "w") as out:
                shutil.copyfileobj(src, out)
            text("runtime/licenses/node.txt", node.read(f"{NODE_DIST}/LICENSE").decode("utf-8"))
            text("runtime/licenses/xmldom.txt", (ROOT / "node_modules/@xmldom/xmldom/LICENSE").read_text("utf-8"))
            text("runtime/doc-check.cjs", bundle.read_text("utf-8"))
            text("doc-check.cmd", (portable / "doc-check.cmd").read_text("utf-8"))
            text("README.md", (portable / "README.md").read_text("utf-8") +
                 f"\n\nСборка `{file_tag}` · Node.js `{NODE}` · Windows x64\n")
            text("LICENSE", (site / "LICENSE").read_text("utf-8"))
            for spec in sorted((site / "specs").glob("*.md")):
                text("specs/" + spec.name, spec.read_text("utf-8"))


def package_release(site, output, tag, node_zip=None):
    output.mkdir(parents=True, exist_ok=True)
    file_tag = re.sub(r"[^A-Za-z0-9._-]", "_", tag)
    if file_tag.lower() in {"latest", "latest-update", "latest-cli-win-x64"}:
        file_tag = f"tag-{file_tag}"
    app = site / "doc-check.html"
    full = [app, site / "README.md", site / "CHANGELOG.md", site / "LICENSE"]
    for folder in ("docs", "specs"):
        full.extend(sorted((site / folder).rglob("*.md")))

    for suffix, files in [("", full), ("-update", [app]), ("-cli-win-x64", None)]:
        latest = output / f"doc-check-latest{suffix}.zip"
        versioned = output / f"doc-check-{file_tag}{suffix}.zip"
        if files is None:
            portable_zip(latest, site, file_tag, node_zip)
        else:
            with ZipFile(latest, "w", compression=ZIP_DEFLATED) as archive:
                for file in files:
                    archive.write(file, file.relative_to(site))
        shutil.copyfile(latest, versioned)

        digest = hashlib.sha256(latest.read_bytes()).hexdigest()
        for archive_path in (latest, versioned):
            checksum = archive_path.with_suffix(".zip.sha256")
            checksum.write_text(f"{digest}  {archive_path.name}\n", encoding="ascii")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("site", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("tag")
    parser.add_argument("--node-zip", type=Path, help=f"Local copy of {NODE_DIST}.zip")
    args = parser.parse_args()
    package_release(args.site, args.output, args.tag, args.node_zip)
