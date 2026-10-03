"""Exercise hash parsing without starting Word or replacing a template."""

import os
from pathlib import Path
import subprocess
import tempfile
import unittest


ROOT = Path(__file__).resolve().parents[1]


@unittest.skipUnless(os.name == "nt", "Windows Script Host is required")
class InstallerHashFile(unittest.TestCase):
    def test_standard_hash_line_endings_reach_the_mismatch_guard(self) -> None:
        for ending in ("\r\n", "\n", ""):
            with self.subTest(ending=repr(ending)), tempfile.TemporaryDirectory() as tmp:
                package = Path(tmp)
                script = package / "install-package.vbs"
                script.write_bytes((ROOT / "scripts/install-package.vbs").read_bytes())
                (package / "PatentTools.dotm").write_bytes(b"synthetic invalid template fixture")
                (package / "PatentTools.sha256").write_bytes(("0" * 64 + ending).encode("ascii"))
                result = subprocess.run(["cscript.exe", "//nologo", str(script)],
                                        capture_output=True, timeout=30)
                self.assertEqual(result.returncode, 1)
                self.assertIn(b"Template SHA-256 does not match. Nothing was installed.", result.stdout)
                self.assertNotIn(b"PatentTools.sha256 is invalid.", result.stdout)


if __name__ == "__main__":
    unittest.main()
