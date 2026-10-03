"""Rebuild the source-only Windows kit using the Python standard library."""

from hashlib import sha256
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "dist" / "PatentTools-build-kit.zip"


def build_kit() -> None:
    paths = [
        Path(".gitattributes"),
        Path("安装专利文档工具箱.vbs"),
        *sorted(
            path.relative_to(ROOT)
            for path in (ROOT / "src").iterdir()
            if path.suffix.lower() in {".bas", ".cls", ".frm", ".frx"}
        ),
        Path("scripts/build-package-windows.cmd"),
        Path("scripts/build-package-windows.vbs"),
        Path("scripts/install-package.cmd"),
        Path("scripts/install-package.vbs"),
        Path("tests/windows-smoke.md"),
        Path("metadata/source-manifest.md"),
        *sorted(path.relative_to(ROOT) for path in (ROOT / "docs").rglob("*.md")),
        Path("README.md"),
    ]
    with ZipFile(OUTPUT, "w", compression=ZIP_DEFLATED) as archive:
        for path in paths:
            info = ZipInfo(path.as_posix(), date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = ZIP_DEFLATED
            info.external_attr = 0o100644 << 16
            archive.writestr(info, (ROOT / path).read_bytes())
    print(f"{OUTPUT.name}: {sha256(OUTPUT.read_bytes()).hexdigest()}")


if __name__ == "__main__":
    build_kit()
