"""Check the shipped kit against the reviewed source, without running Word."""

from pathlib import Path
import unittest
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]


class BuildKit(unittest.TestCase):
    def test_kit_is_complete_and_contains_current_source(self) -> None:
        with ZipFile(ROOT / "dist" / "PatentTools-build-kit.zip") as kit:
            names = kit.namelist()
            self.assertEqual(len(names), len(set(names)), "Duplicate ZIP entries")
            required = {
                ".gitattributes",
                "安装专利文档工具箱.vbs",
                "src/frmPatentToolbox.frm",
                "src/frmPatentToolbox.frx",
                "scripts/build-package-windows.cmd",
                "scripts/build-package-windows.vbs",
                "scripts/install-package.cmd",
                "scripts/install-package.vbs",
                "tests/windows-smoke.md",
                "metadata/source-manifest.md",
                "README.md",
            }
            required.update(
                path.relative_to(ROOT).as_posix()
                for path in (ROOT / "src").iterdir()
                if path.suffix.lower() in {".bas", ".cls", ".frm", ".frx"}
            )
            required.update(path.relative_to(ROOT).as_posix()
                            for path in (ROOT / "docs").rglob("*.md"))
            self.assertEqual(set(names), required)
            for name in names:
                self.assertEqual(kit.read(name), (ROOT / name).read_bytes(), name)
            self.assertFalse(any(name.lower().endswith(".dotm") for name in names))


if __name__ == "__main__":
    unittest.main()
