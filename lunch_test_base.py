"""Shared helpers for the lunch report tests (fake exports built with openpyxl, temp folders only)."""
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

import lunch_report as lr

TODAY = date(2026, 12, 22)
NOW = datetime(2026, 12, 22, 12, 30, 0)
# Real export has more columns than the report may show; the secrets below must never reach the output.
HEAD = ["선택", "확정", "중단", "발주일", "납품예정일", "납품일", "입고진행상태", "발주번호", "프로젝트번호", "프로젝트",
        "구매거래처", "발주품번", "발주품명", "발주품규격", "통화", "발주수량", "납품수량", "발주단가", "발주금액"]
SECRET = ["SECRETVENDOR", "SECRETPJTNAME", "SECRETSPEC", "98765.4321", "55555.1234", "SECRETCUR"]
FORBIDDEN_WORDS = ("단가", "금액", "거래처")


def row(po="PO1", pjt="P-1", order=10, deliv=0, item="품명A", due="2026-12-10", po_date="2026-12-01", susp="FALSE",
        dd="", part="PARTX"):
    return [None, "TRUE", susp, po_date, due, dd, "", po, pjt, "SECRETPJTNAME", "SECRETVENDOR", part, item,
            "SECRETSPEC", "SECRETCUR", order, deliv, 98765.4321, 55555.1234]


def sum_row():
    return [None] * 15 + [13795.0, 469.0, 98765.4321, 55555.1234]


class Base(unittest.TestCase):
    def setUp(self):
        self._t = tempfile.TemporaryDirectory()
        self.tmp = Path(self._t.name)
        self.state = self.tmp / "state"
        self.n = 0

    def tearDown(self):
        self._t.cleanup()

    def make(self, rows, head=HEAD):
        self.n += 1
        wb = Workbook()
        ws = wb.active
        ws.append(["프로젝트구매발주품목조회(S)"])
        ws.append(head)
        for r in rows:
            ws.append(r)
        f = self.tmp / f"e{self.n}.xlsx"
        wb.save(f)
        return f

    def report(self, per_project, emp="이학성", state=True, today=TODAY, now=NOW, **kw):
        kw.setdefault("full_list", True)   # most tests describe the per-PO list; Compact tests pass full_list=False
        items = [(p, self.make(rows)) for p, rows in per_project]
        return lr.run_report(items, self.tmp / "out", today, emp, stamp="T", state_dir=self.state if state else None,
                             date_from="2026-01-01", date_to="2026-12-22", now=now, **kw)

    def xrows(self, xlsx):
        ws = load_workbook(xlsx)[lr.SHEET]
        return [r for r in ws.iter_rows(min_row=2, values_only=True)]


HEAD_REST = HEAD + ["미납수량"]


def rrow(po="PO1", order=10, deliv=0, rest=None, **kw):
    """Row of a K-System export that has the 미납수량 column (rest=None -> blank cell)."""
    return row(po, kw.pop("pjt", "P-1"), order, deliv, **kw) + [rest]
