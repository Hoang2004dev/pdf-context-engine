import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import pdf_engine
import cpu_image
from PIL import Image


class CPUOnlyTests(unittest.TestCase):
    def test_doctor_without_torch(self):
        self.assertTrue(pdf_engine.doctor())

    def test_cpu_enhancement_retains_original(self):
        with tempfile.TemporaryDirectory() as root:
            folder = Path(root)
            source = folder / "source.png"
            destination = folder / "result.png"
            Image.new("RGB", (60, 40), (180, 180, 180)).save(source)
            before = source.read_bytes()
            out = cpu_image.process(source, destination, 1.1, True)
            self.assertEqual(out, destination)
            self.assertTrue(destination.exists())
            self.assertEqual(source.read_bytes(), before)
            with Image.open(destination) as img:
                self.assertEqual(img.size, (60, 40))

    def test_no_pytorch_import_in_engine(self):
        for name in ("pdf_engine.py", "cpu_image.py"):
            text = (ROOT / "scripts" / name).read_text(encoding="utf-8")
            self.assertNotIn("import torch", text)


if __name__ == "__main__":
    unittest.main()
