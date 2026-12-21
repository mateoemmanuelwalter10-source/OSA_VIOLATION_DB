import struct
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class BrandingAssetTests(unittest.TestCase):
    def test_seal_is_resized_rgba_png_and_bundled_by_build_script(self) -> None:
        asset = (ROOT / "assets" / "dyci_seal.png").read_bytes()
        self.assertEqual(asset[:8], b"\x89PNG\r\n\x1a\n")
        self.assertEqual(struct.unpack(">II", asset[16:24]), (72, 72))
        self.assertEqual(asset[25], 6)

        build_script = (ROOT / "build.bat").read_text(encoding="utf-8")
        self.assertIn('cd /d "%~dp0"', build_script)
        self.assertIn('--add-data "%CD%\\assets\\dyci_seal.png;assets"', build_script)


if __name__ == "__main__":
    unittest.main()
