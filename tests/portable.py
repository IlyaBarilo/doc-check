"""Verify the shipped ZIP in isolation on Windows, without npm or Node.js on PATH."""

import hashlib
import os
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile


def verify(downloads):
    latest = downloads / "doc-check-latest-cli-win-x64.zip"
    copies = list(downloads.glob("doc-check-*-cli-win-x64.zip"))
    assert len(copies) == 2 and latest in copies
    digest = hashlib.sha256(latest.read_bytes()).hexdigest()
    for path in copies:
        assert hashlib.sha256(path.read_bytes()).hexdigest() == digest
        assert path.with_suffix(".zip.sha256").read_text("ascii").strip() == f"{digest}  {path.name}"

    with TemporaryDirectory(prefix="Проверка CLI ") as folder:
        root = Path(folder)
        with ZipFile(latest) as archive:
            archive.extractall(root)
        app = root / "doc-check-cli"
        for name in ("spec-vkr-check.md", "spec-mdp-check.md", "spec-kursovaya-rmp-check.md"):
            source = Path(__file__).resolve().parents[1] / "specs" / name
            assert (app / "specs" / name).read_text("utf-8") == source.read_text("utf-8")
        for name in ("README.md", "LICENSE", "runtime/licenses/node.txt", "runtime/licenses/xmldom.txt"):
            assert (app / name).stat().st_size > 0

        work = root / "Работы"
        work.mkdir()
        doc = work / "Тест CLI.docx"
        ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        with ZipFile(doc, "w", compression=ZIP_DEFLATED) as archive:
            archive.writestr("word/styles.xml", f"<w:styles {ns}/>")
            archive.writestr("word/document.xml", f"<w:document {ns}><w:body>"
                             "<w:p><w:r><w:t>ВВЕДЕНИЕ</w:t></w:r></w:p>"
                             "<w:p><w:r><w:t>Цель работы</w:t></w:r></w:p>"
                             "<w:sectPr/></w:body></w:document>")
        env = dict(os.environ, PATH=str(Path(os.environ["SystemRoot"]) / "System32"))

        def run(*args, expected=0):
            cmd = subprocess.run([app / "doc-check.cmd", *args], cwd=work, env=env, timeout=30,
                                 capture_output=True, encoding="utf-8")
            assert cmd.returncode == expected, (cmd.returncode, cmd.stdout, cmd.stderr)
            return cmd.stdout

        assert "doc-check check" in run("--help")
        report = run("check", doc.name, "--profile", "vkr")
        assert "(vkr)" in report and "DOCX_READABLE" in report
        assert "ВВЕДЕНИЕ" in run("structure", doc.name)
        part = run("extract", doc.name, "--paragraphs", "2", "--formatting")
        assert "Цель работы" in part and "ВВЕДЕНИЕ" not in part and "Данные оформления" in part
        assert list(work.iterdir()) == [doc]
        run("batch", ".", "--output", "Общий отчёт.md")
        assert "1 из 1" in (work / "Общий отчёт.md").read_text("utf-8")
        run("check", "missing.docx", expected=1)
        run("check", doc.name, "--profile", "invalid", expected=2)
    print("Portable Windows x64 CLI passed")


if __name__ == "__main__":
    verify(Path(sys.argv[1]))
