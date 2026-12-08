# -*- coding: utf-8 -*-
"""Сверка кабелей HeatingBOX с отметкой SX_KJ.bas. Только временные книги, без Excel и AutoCAD."""
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from odn.core.model import Project  # noqa: E402
from odn.services import drawing_stamp as stamps  # noqa: E402
from odn.sources.excel_v312 import layout as X  # noqa: E402
from odn.sources.excel_v312.reader import ExcelV312, Rows, _hb_cables, _kj_rows  # noqa: E402


class TestHeatingJournal(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.addCleanup(self.wb.close)
        self.src = self.wb.active
        self.src.title = X.SRC
        self.odn = self.wb.create_sheet(X.ODN)
        self.kj = self.wb.create_sheet(X.KJ)
        for ch in range(1, 9):
            i = ch + 2
            self.src[f"D{i}"] = f"T{ch}"
            for col, value in {"A": "Щ1", "B": ch, "AH": "T.1", "O": ch, "BD": 1, "AY": 1, "R": f"T{ch}"}.items():
                self.odn[f"{col}{i}"] = value
            cable = [f"T{ch}", "Щ1", f"Привод {ch}", "3х0,75", None, None, f"Ø25 L={ch}", ch + 10]
            for j, value in enumerate(cable, X.KJ_COL):
                self.kj.cell(ch + 4, j).value = value
        self.odn["AI3"] = "ZCL-8HT230"

    def mark(self, r, mode, first, second=None):
        self.odn[f"CL{r}"] = "HeatingBOX"
        self.odn[f"CQ{r}"] = mode
        self.odn[f"CR{r}"] = first
        self.odn[f"CR{r + 1}"] = second

    def grouped(self, rows=None):
        return _hb_cables(_kj_rows(self.kj) if rows is None else rows,
                          Rows(self.odn, 10))

    def test_stamp_and_change(self):
        self.mark(3, 4, "14х0,75 L=106", "14х0,75 L=90")
        with tempfile.TemporaryDirectory() as tmp, patch.dict(os.environ, {"ODN_LOCAL": tmp}):
            path = Path(tmp, "Щ1.xlsx")
            self.wb.save(path)
            prj = Project(folder=tmp)
            doc = ExcelV312().read(str(path), path.name)
            self.assertFalse(doc.error)
            self.assertEqual(len(doc.panels[0].lines), 8)
            path.with_suffix(".kj.txt").write_text(
                "ROW\tT1\tЩ1\tПривод 1 (4 кан.)\t14х0,75\t\t\tØ25 L=1\t106\n"
                "ROW\tT5\tЩ1\tПривод 5 (4 кан.)\t14х0,75\t\t\tØ25 L=5\t90\n", encoding="utf-8")
            state = stamps.kj_state(prj, doc)
            self.assertEqual((state["state"], state["cables"]), ("ok", 2))
            self.odn["CR4"] = "14х0,75 L=91"
            self.wb.save(path)
            state = stamps.kj_state(prj, ExcelV312().read(str(path), path.name))
            self.assertEqual(state["state"], "stale")
            self.assertIn("T5 (гр. 8", state["why"])

    def test_without_marker_or_follower_rows(self):
        for i in (4, 5, 6, 8, 9, 10):
            self.odn[f"BG{i}"] = "+"
            self.kj[f"P{i + 2}"] = None
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp, "Щ1.xlsx")
            self.wb.save(path)
            doc = ExcelV312().read(str(path), path.name)
        self.assertEqual(doc.cable_journal, [
            ["T1", "Щ1", "Привод 1 (4 кан.)", "3х0,75", None, None, "Ø25 L=1", 11],
            ["T5", "Щ1", "Привод 5 (4 кан.)", "3х0,75", None, None, "Ø25 L=5", 15],
        ])

    def test_separate_or_unrelated(self):
        self.mark(3, "1", "14х0,75 L=106", "14х0,75 L=90")
        original = _kj_rows(self.kj)
        self.assertEqual(self.grouped(), original)
        self.odn["CL3"], self.odn["AI3"] = "UPS", "обычное реле"
        self.assertEqual(self.grouped(), original)

    def test_reserve_order_and_partial_module(self):
        self.odn["AI3"], self.odn["L3"] = None, "ZCL_6H 230V2"
        self.odn["BG3"], self.odn["BG5"] = "R", "="
        self.odn["AY8"], self.odn["BD9"], self.odn["O10"] = 0, 0, 9
        self.mark(3, None, "Кабель А l=12,5-0,11%", "Кабель Б")
        rows = _kj_rows(self.kj)
        # Порядок в КЖ не меняет ни головную линию, ни границу групп.
        actual = self.grouped([rows[3], rows[4], rows[1]])
        self.assertEqual(actual, [
            ["T5", "Щ1", "Привод 5", "Кабель Б", None, None, "Ø25 L=5", 15],
            ["T2", "Щ1", "Привод 2 (2 кан.)", "Кабель А", None, None, "Ø25 L=2", 12.5],
        ])
        self.assertEqual(rows[1][2:4], ["Привод 2", "3х0,75"])

    def test_same_numbers_in_different_panels(self):
        self.odn["AI3"] = "HeatingBox"
        self.odn["AI7"] = "ZCL-8H230V2"
        for i in range(7, 11):
            self.odn[f"A{i}"] = self.kj[f"Q{i + 2}"] = "Щ2"
            self.odn[f"O{i}"] = i - 6
            self.odn[f"R{i}"] = self.kj[f"P{i + 2}"] = f"T{i - 6}"
        self.mark(7, 4, "Кабель Б")
        self.assertEqual([r[:4] for r in self.grouped()], [
            ["T1", "Щ1", "Привод 1 (4 кан.)", "3х0,75"],
            ["T1", "Щ2", "Привод 5 (4 кан.)", "Кабель Б"],
        ])

    def test_missing_head_and_invalid_settings(self):
        with self.assertRaisesRegex(ValueError, "начало общего кабеля"):
            self.grouped(_kj_rows(self.kj)[1:])
        self.mark(3, 4, "Кабель А L=0")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp, "Щ1.xlsx")
            self.wb.save(path)
            doc = ExcelV312().read(str(path), path.name)
        self.assertEqual(doc.cable_journal, _kj_rows(self.kj))
        note = doc.panels[0].notes[-1]
        self.assertEqual((note.level, note.ref.sheet, note.ref.cell), (2, self.odn.title, "CR3"))
        self.odn["CQ3"] = 2
        with self.assertRaisesRegex(ValueError, "Режим"):
            self.grouped()
        self.odn["CL3"], self.odn["CL4"] = None, "HB"
        with self.assertRaisesRegex(ValueError, "первое место"):
            self.grouped()
        self.odn["CL3"], self.odn["B4"] = "HB", 1
        with self.assertRaisesRegex(ValueError, "Повтор HeatingBOX"):
            self.grouped()


if __name__ == "__main__":
    unittest.main()
