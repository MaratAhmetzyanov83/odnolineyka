"""Полный AutoCAD. Проверка CPUPDATEALL на копии сценарной книги. Закрывается только свой PID."""
import hashlib
from pathlib import Path
import shutil
import sys
import tempfile
import time

import psutil
import win32com.client
import win32process


def lisp_path(path):
    return str(path).replace("\\", "/")


def retry(call, seconds=100):
    deadline = time.monotonic() + seconds
    while True:
        try:
            return call()
        except Exception:
            if time.monotonic() >= deadline:
                raise
            time.sleep(1)


def digest(path):
    return hashlib.sha256(path.read_bytes()).digest()


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    root = Path(__file__).resolve().parents[1]
    with tempfile.TemporaryDirectory(prefix="sx_cp_batch_") as folder:
        folder = Path(folder)
        print("QA", folder, flush=True)
        for src, dst in [
            ("1_Таблицы_Excel/Однолинейка_тест_сценарии.xlsx", "book.xlsx"),
            ("2_AutoCAD/Блоки/SX_Компоновка_пользовательские.dwg", "library.dwg"),
            ("2_AutoCAD/Компоновка/SX_Panel.lsp", "panel.lsp"),
        ]:
            source = root / src
            if dst == "library.dwg" and not source.exists():
                source = Path("G:/Мой диск/Однолинейка_базы/SX_Компоновка_пользовательские.dwg")
            shutil.copyfile(source, folder / dst)
        if "--set" in sys.argv:
            for src, dst in [("Однолинейка/SX_Schema.lsp","schema.lsp"),
                             ("Однолинейка/SX_Set.lsp","set.lsp"),
                             ("Блоки/SX_База_блоков.dwg","symbols.dwg")]:
                shutil.copyfile(root/"2_AutoCAD"/src, folder/dst)
        book = folder / "book.xlsx"
        trace = folder / "result.txt"
        before = digest(book)
        code = r"""
(defun qa:log (s / fh)
  (setq fh (open "FOLDER/result.txt" "a")) (write-line s fh) (close fh))
(defun qa:go ( / cp:quiet panel path marker name def pt sizes device key block results picks)
  (setq cp:quiet T panel (cp:ru '(1065 1057)) path "FOLDER/book.xlsx" cp:stage 'first-load)
  (setq cp:doc (vla-get-activedocument (vlax-get-acad-object))
        cp:cfg (append (list (cons 'path path) (cons 'panel panel)
                             (cons 'library "FOLDER/library.dwg")
                             '(oneblock . T) '(excel . T) '(wiring . T) '(control . T) '(npe . T)
                             '(rails . T) '(case . "-") '(comb . T) '(dense . T)
                             '(slots . 24) '(reserve . 20.0) '(nrows . 0) '(pitch . 18.0)
                             '(railpitch . 180.0) '(devh . 90.0) '(gap . 60.0)) nil))
  (qa:log "READ")
  (cp:read-book path)
  (qa:log (strcat "sheets " (itoa (length cp:panels))))
  (cp:import-library)
  (cp:collect panel)
  (qa:log (strcat "devices " (itoa (length cp:devices))))
  (foreach device cp:devices
    (setq key (nth 1 device) block (cp:default-block device))
    (if (or (not block) (= block "")) (progn (qa:log "NO DEFAULT BLOCK") (exit)))
    (qa:log block)
    (if (not (assoc key sizes)) (setq sizes (cons (list key block 1.0 0.0 nil) sizes))))
  (cp:put 'sizes sizes)
  (cp:lib-close)
  (setq name "CP_LAYOUT_BATCH_QA" pt '(111.0 222.0 0.0)
        def (vla-add (vla-get-blocks cp:doc) (cp:p 0 0) name))
  (vla-addcircle def (cp:p 0 0) 1.0)
  (setq marker (vla-insertblock (vla-get-modelspace cp:doc) (vlax-3d-point pt) name 1.5 1.5 1.5 0.2))
  (cp:tag marker)
  (qa:log (strcat "links " (itoa (length (cp:collect-links)))))
  (setq results (cp:update-all) picks (cp:collect-links))
  (qa:log (strcat "counts " (vl-princ-to-string results)))
  (qa:log (strcat "stage " (vl-princ-to-string cp:stage)))
  (qa:log (strcat "wires " (itoa (length cp:wirelist))))
  (if (and (equal results '(1 0)) (= (length picks) 1)
           (equal (caddar picks) (list pt 1.5 1.5 1.5 0.2) 0.00001)
           (assoc 'rail-data (cadar picks)) (> (length cp:wirelist) 0)
           (not (= (vla-get-name (caar picks)) name)))
    (qa:log "PASS") (qa:log "FAIL")))
(qa:log "LOADED")
(setq qa:result (vl-catch-all-apply 'qa:go nil))
(if (vl-catch-all-error-p qa:result)
  (progn (qa:log (strcat "ERROR " (vl-princ-to-string cp:stage) " " (vl-catch-all-error-message qa:result)))
         (cp:close-book) (cp:lib-close)))
(qa:log "DONE")
(princ)
""".replace("FOLDER", lisp_path(folder))
        if "--set" in sys.argv:
            job = r"""
  (load "FOLDER/schema.lsp")
  (load "FOLDER/set.lsp")
  (vlax-ldata-put "SX_Schema" "xls" path)
  (vlax-ldata-put "SX_Schema" "pt" '(1000.0 0.0 0.0))
  (vlax-ldata-put "SX_Schema" "panel" panel)
  (vlax-ldata-put "SX_Schema" "lib" "FOLDER/symbols.dwg")
  (sxset:run)
  (qa:log (strcat "SXSET " (getvar "USERS5")))
  (setq results (if (= (getvar "USERS5") "OK 1") '(1 0) '(0 1)) picks (cp:collect-links))
""".replace("FOLDER", lisp_path(folder))
            code = code.replace("  (setq results (cp:update-all) picks (cp:collect-links))", job)
        (folder / "test.lsp").write_text(code, encoding="ascii")
        before_pids = set(psutil.pids())
        app = win32com.client.DispatchEx("AutoCAD.Application")
        pid = retry(lambda: win32process.GetWindowThreadProcessId(app.HWND)[1])
        if pid in before_pids or psutil.Process(pid).name().lower() != "acad.exe":
            raise RuntimeError("DispatchEx did not start a dedicated AutoCAD instance")
        print("Isolated PID", pid, flush=True)
        doc = None
        try:
            app.Visible = False
            doc = retry(lambda: app.Documents.Add())
            time.sleep(1)
            cmd = f'(progn (load "{lisp_path(folder)}/panel.lsp") (load "{lisp_path(folder)}/test.lsp") (princ))\n'
            print("Loading CPUPDATEALL", flush=True)
            doc.SendCommand(cmd)
            deadline = time.monotonic() + 140
            prev = ""
            while time.monotonic() < deadline:
                if trace.exists():
                    text = trace.read_text(encoding="cp1251", errors="replace")
                    if text != prev:
                        print(text[len(prev):], flush=True, end="")
                        prev = text
                    if "DONE" in text:
                        break
                time.sleep(1)
            if "PASS" not in prev or "DONE" not in prev:
                raise RuntimeError("No complete AutoCAD batch test report")
            if before != digest(book):
                raise RuntimeError("The Excel copy has changed")
            print("Workbook hash preserved", flush=True)
        finally:
            if doc is not None:
                try:
                    retry(lambda: doc.Close(False), 12)
                except Exception as exc:
                    print("Close failed", exc, flush=True)
            retry(lambda: app.Quit(), 15)
            print("Closed isolated AutoCAD", pid, flush=True)


if __name__ == "__main__":
    main()
