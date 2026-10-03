"""Verify published bytes and build provenance without automating Word."""

from hashlib import sha256
import json
from pathlib import Path
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile
from io import BytesIO


ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / "dist"
TEMPLATE = "PatentTools-2026-10-03-preview.dotm"
PREVIEW = "PatentTools-Windows-preview-2026-10-03.zip"


class PreviewRelease(unittest.TestCase):
    def test_archive_matches_template_installers_and_validation(self) -> None:
        with ZipFile(DIST / PREVIEW) as archive:
            names = archive.namelist()
            self.assertEqual(len(names), len(set(names)))
            self.assertEqual(set(names), {
                "PatentTools.dotm", "PatentTools.sha256", "BUILD_INFO.txt",
                "install-package.cmd", "install-package.vbs", "RELEASE_INFO.json",
                "INSTALL.txt", "windows-smoke.md", "VALIDATION.md",
            })
            template = archive.read("PatentTools.dotm")
            self.assertEqual(template, (DIST / TEMPLATE).read_bytes())
            digest = sha256(template).hexdigest()
            self.assertEqual(archive.read("PatentTools.sha256").decode().strip().lower(), digest)
            metadata = json.loads(archive.read("RELEASE_INFO.json"))
            self.assertEqual(metadata["template_sha256"], digest)
            self.assertRegex(metadata["source_commit"], r"^[0-9a-f]{40}$")
            self.assertIn("Not tested", metadata["windows7_word2010"])
            for name in ("install-package.cmd", "install-package.vbs"):
                self.assertEqual(archive.read(name), (ROOT / "scripts" / name).read_bytes())
            self.assertEqual(archive.read("windows-smoke.md"), (ROOT / "tests/windows-smoke.md").read_bytes())
            self.assertEqual(archive.read("VALIDATION.md"), (ROOT / "docs/windows-validation-2026-10-03.md").read_bytes())
            with ZipFile(BytesIO(template)) as document:
                self.assertIn("word/vbaProject.bin", document.namelist())
                body = ET.fromstring(document.read("word/document.xml"))
                self.assertFalse(any(node.text for node in body.iter(
                    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")))

    def test_build_info_matches_all_current_vba_source_files(self) -> None:
        with ZipFile(DIST / PREVIEW) as archive:
            info = archive.read("BUILD_INFO.txt").decode("ascii").replace("\r\n", "\n")
        hashes = {}
        for line in info.split("Source SHA-256:\n", 1)[1].splitlines():
            name, digest = line.split()
            hashes[name] = digest.lower()
        source = {path.name for path in (ROOT / "src").iterdir()
                  if path.suffix.lower() in {".bas", ".cls", ".frm", ".frx"}}
        self.assertEqual(set(hashes), source)
        for name, digest in hashes.items():
            self.assertEqual(sha256((ROOT / "src" / name).read_bytes()).hexdigest(), digest, name)

    def test_published_checksum_manifest(self) -> None:
        lines = (DIST / "SHA256SUMS-2026-10-03.txt").read_text(encoding="ascii").splitlines()
        hashes = dict(line.split(None, 1)[::-1] for line in lines if line.strip())
        self.assertEqual(set(hashes), {TEMPLATE, PREVIEW, "PatentTools-build-kit.zip"})
        for name, digest in hashes.items():
            self.assertEqual(sha256((DIST / name).read_bytes()).hexdigest(), digest, name)


if __name__ == "__main__":
    unittest.main()
