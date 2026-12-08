"""Проверка SX_Schema на искусственных строках в новой AutoCAD Core Console."""
from pathlib import Path
import argparse
import shutil
import subprocess
import tempfile


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--console", type=Path, default=Path("C:/Program Files/Autodesk/AutoCAD 2025/accoreconsole.exe"))
    parser.add_argument("--source-only", action="store_true", help="Проверить оригинал до сборки пакета SX_Tools")
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    with tempfile.TemporaryDirectory(prefix="sx331_test_") as tmp:
        folder = Path(tmp)
        src = root / "2_AutoCAD/Однолинейка/SX_Schema.lsp"
        if not args.source_only:
            assert src.read_bytes() == (root / "SX_Tools/CAD/Однолинейка/SX_Schema.lsp").read_bytes()
        shutil.copyfile(src, folder / "source.lsp")
        shutil.copyfile(src.with_name("SX_Details.lsp"), folder / "details.lsp")
        shutil.copyfile(root / "5_Проверка/test_schema_331.lsp", folder / "tests.lsp")
        script = folder / "run.scr"
        report = folder / "qa.txt"
        script.write_text(f'(load "{folder.as_posix()}/source.lsp")\n(load "{folder.as_posix()}/details.lsp")\n(setq qa:report "{report.as_posix()}")\n'
                          f'(load "{folder.as_posix()}/tests.lsp")\n_QUIT\n_Y\n', encoding="ascii")
        proc = subprocess.run([str(args.console), "/s", str(script), "/l", "en-US"], cwd=folder,
                              stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=160)
        rows = report.read_text(encoding="ascii").splitlines() if report.is_file() else []
        print(*rows, sep="\n")
        if not rows or rows[-1] != "DONE" or any(row.startswith("FAIL") for row in rows) or proc.returncode:
            print(proc.stdout.decode("utf-16le", errors="replace")[-3000:])
            raise RuntimeError("Core Console failed")


if __name__ == "__main__":
    main()
