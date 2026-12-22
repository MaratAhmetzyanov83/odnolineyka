"""Проверка штатного обновления пакета на временной копии."""
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest


ROOT = Path(__file__).resolve().parents[1]
SCHEMA = Path("Однолинейка/SX_Schema.lsp")
V1 = b'(setq sx:ver "v3.32")\n'
V2 = b'(setq sx:ver "v3.33")\n'


class SchemaSyncTest(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        root = Path(work.name)
        tools = root / "SX_Tools"
        self.source = root / "2_AutoCAD" / SCHEMA
        self.target = tools / "CAD" / SCHEMA
        self.stamp = self.target.with_suffix(".lsp.sha256")
        self.source.parent.mkdir(parents=True)
        self.target.parent.mkdir(parents=True)
        self.script = tools / "sync_from_project.py"
        shutil.copyfile(ROOT / "SX_Tools" / self.script.name, self.script)
        shutil.copyfile(ROOT / "SX_Tools/Update_from_project.cmd", tools / "Update_from_project.cmd")
        dln = root / "2_AutoCAD/Длины_трасс/DLN.lsp"
        dln.parent.mkdir()
        dln.write_bytes(b"; test")
        guide = root / "4_Инструкции/Выпуск_комплекта.md"
        guide.parent.mkdir()
        guide.write_text("test", encoding="utf-8")
        (tools / "Docs").mkdir()
        self.source.write_bytes(V2 + b"version A\r\n")

    def update(self, error=None):
        command = ([os.environ["COMSPEC"], "/d", "/c", "Update_from_project.cmd"]
                   if os.name == "nt" else [sys.executable, self.script])
        result = subprocess.run(command, cwd=self.script.parent, input=b"\r\n", capture_output=True,
                                env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        self.assertEqual(result.returncode == 0, error is None, result.stderr.decode())
        if error:
            self.assertIn(error, result.stderr.decode())

    def test_publish_repeat_and_source_edit(self):
        self.update()
        self.assertEqual(self.target.read_bytes(), self.source.read_bytes())
        stamp = self.stamp.read_bytes()
        old_time = self.target.stat().st_mtime_ns
        self.update()
        self.assertEqual(self.target.stat().st_mtime_ns, old_time)
        self.source.write_bytes(V2 + b"version B\r\n")
        os.utime(self.source, (1_000_000, 1_000_000))
        self.update()
        self.assertEqual(self.target.read_bytes(), self.source.read_bytes())
        self.assertNotEqual(self.stamp.read_bytes(), stamp)

    def test_package_edit_and_missing_stamp(self):
        self.update()
        stamp = self.stamp.read_bytes()
        local = V2 + b"local edit\n"
        self.target.write_bytes(local)
        self.source.write_bytes(V2 + b"upstream edit\n")
        self.update("несверенная версия")
        self.assertEqual(self.target.read_bytes(), local)
        self.assertEqual(self.stamp.read_bytes(), stamp)
        self.stamp.unlink()
        self.update("несверенная версия")
        self.assertEqual(self.target.read_bytes(), local)
        self.assertFalse(self.stamp.exists())
        self.source.write_bytes(self.target.read_bytes())
        self.update()
        self.assertTrue(self.stamp.exists())

    def test_checkout_with_other_line_endings(self):
        self.update()
        self.target.write_bytes(V2 + b"version A\n")
        self.source.write_bytes(V2 + b"version B\n")
        self.update()
        self.assertEqual(self.target.read_bytes(), self.source.read_bytes())

    def test_no_downgrade(self):
        self.update()
        published = self.target.read_bytes(), self.stamp.read_bytes()
        self.source.write_bytes(V1)
        self.update("Версия исходника ниже")
        self.assertEqual((self.target.read_bytes(), self.stamp.read_bytes()), published)


if __name__ == "__main__":
    unittest.main()
