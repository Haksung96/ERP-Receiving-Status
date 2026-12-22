"""Tests for receipt_status.py. Run: py -3 -m unittest -v test_receipt_status  (from this folder)."""
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

import receipt_status as rs

HEAD = ["발주일", "납품예정일", "납품일", "입고진행상태", "발주번호", "프로젝트번호", "프로젝트", "구매거래처",
        "발주품번", "발주품명", "규격", "통화", "발주수량", "납품수량"]
TODAY = date(2026, 12, 21)


def row(po="PO1", pjt="P-1", order=10, deliv=0, item="A", po_date="2026-12-01", due="2026-12-10",
        k="", vendor="V", dd=""):
    return [po_date, due, dd, k, po, pjt, "프로젝트", vendor, item, "품명", "규격", "KRW", order, deliv]


def make(rows, head=HEAD, pre=0, tmp=None):
    wb = Workbook()
    ws = wb.active
    for _ in range(pre):
        ws.append(["프로젝트구매발주품목조회"])
    ws.append(head)
    for r in rows:
        ws.append(r)
    f = Path(tmp) / "t.xlsx"
    wb.save(f)
    return f


class Base(unittest.TestCase):
    def setUp(self):
        self._t = tempfile.TemporaryDirectory()
        self.tmp = self._t.name

    def tearDown(self):
        self._t.cleanup()

    def run_rows(self, rows, **kw):
        lines, blank = rs.load_lines(make(rows, tmp=self.tmp, **kw))
        return lines, blank, rs.summarize(lines, TODAY)


class ParseQty(unittest.TestCase):
    def test_values(self):
        cases = {
            "1,200개": (1200, ""), "(1,200)": (-1200, ""), "-5": (-5, ""), " 7 ": (7, ""),
            "0": (0, ""), 0: (0, ""), 3.5: (3.5, ""), "": (None, "공란"), None: (None, "공란"),
            "   ": (None, "공란"), "#N/A": (None, "숫자아님"), "abc": (None, "숫자아님"),
            "12-3": (None, "숫자아님"), "1,200 EA": (1200, ""),
        }
        for v, exp in cases.items():
            self.assertEqual(rs.parse_qty(v), exp, repr(v))

    def test_ambiguous_text_is_never_guessed(self):
        for v in ("1,2,3", "12 34", "1.200,5", "1e3", "0x10", "12개3", "(-5)", "1,20", "$0.85", float("inf"), float("nan")):
            self.assertEqual(rs.parse_qty(v), (None, "숫자아님"), repr(v))
        for v, n in (("1,234,567.5", 1234567.5), (" 10 EA", 10), ("( 1,200 )", -1200), ("+5", 5), (".5", 0.5), ("3.5kg", 3.5)):
            self.assertEqual(rs.parse_qty(v), (n, ""), repr(v))


class ParseDate(unittest.TestCase):
    def test_values(self):
        self.assertEqual(rs.parse_date("2026-12-15"), (date(2026, 12, 15), ""))
        self.assertEqual(rs.parse_date("26.12.15"), (date(2026, 12, 15), ""))
        self.assertEqual(rs.parse_date("20261215"), (date(2026, 12, 15), ""))
        self.assertEqual(rs.parse_date(datetime(2026, 12, 15, 9)), (date(2026, 12, 15), ""))
        self.assertEqual(rs.parse_date(46371), (date(2026, 12, 15), ""))  # excel serial
        self.assertEqual(rs.parse_date("2026-02-30"), (None, "날짜오류"))
        self.assertEqual(rs.parse_date("abc"), (None, "날짜오류"))
        self.assertEqual(rs.parse_date(""), (None, "공란"))
        self.assertEqual(rs.parse_date(None), (None, "공란"))
        for v in ("26.12.15.", "2026. 12. 15", "2026. 12. 15.", "2026 - 12 - 15"):
            self.assertEqual(rs.parse_date(v), (date(2026, 12, 15), ""), v)
        self.assertEqual(rs.parse_date("12/15"), (None, "날짜오류"))      # no year: only 납품예정일 may infer one

    def test_due_without_year_uses_the_order_date(self):
        d = lambda v, po: rs.parse_due(v, po)
        self.assertEqual(d("12/15", date(2026, 12, 1)), (date(2026, 12, 15), "연도추정"))
        self.assertEqual(d("01/10", date(2026, 12, 20)), (date(2027, 1, 10), "연도추정"))   # over the year end
        self.assertEqual(d("12/15", date(2026, 12, 20)), (date(2026, 12, 15), "연도추정"))  # a few days before the order
        self.assertEqual(d("11/30", date(2026, 3, 1)), (date(2026, 11, 30), "연도추정"))
        self.assertEqual(d("12/15", None), (None, "날짜오류"))
        self.assertEqual(d("02/30", date(2026, 1, 1)), (None, "날짜오류"))
        self.assertEqual(d("2026-12-15", None), (date(2026, 12, 15), ""))


class Status(Base):
    def test_basic_three_way(self):
        _, _, s = self.run_rows([row("A", order=10, deliv=10), row("B", order=10, deliv=3),
                                 row("C", order=10, deliv=0)])
        st = {r["발주번호"]: r["상태"] for r in s["rows"]}
        self.assertEqual(st, {"A": rs.DONE, "B": rs.PARTIAL, "C": rs.NONE_})

    def test_over_delivery_is_done_with_note(self):
        lines, _, _ = self.run_rows([row(order=10, deliv=12)])
        self.assertEqual(lines[0].status, rs.DONE)
        self.assertTrue(any("초과입고" in n for n in lines[0].notes))

    def test_odd_numbers(self):
        lines, _, s = self.run_rows([
            row("A", order="1,200개", deliv="1,200개"),   # done
            row("B", order=10, deliv=""),                 # blank deliv -> 0 -> 미입고 with note
            row("C", order=0, deliv=0),                   # 0 order -> check
            row("D", order=-5, deliv=0),                  # negative order -> check
            row("E", order=10, deliv="(3)"),              # accounting negative deliv -> check
            row("F", order="#N/A", deliv=1),              # error value -> check
            row("G", order="", deliv=1),                  # blank order -> check
            row("H", order=10, deliv="abc"),              # bad deliv -> check
        ])
        st = {l.po_no: l.status for l in lines}
        self.assertEqual(st, {"A": rs.DONE, "B": rs.NONE_, "C": rs.CHECK, "D": rs.CHECK,
                              "E": rs.CHECK, "F": rs.CHECK, "G": rs.CHECK, "H": rs.CHECK})
        self.assertTrue(any("공란" in n for n in lines[1].notes))
        self.assertEqual(s["n_lines"], 8)

    def test_bad_dates_kept_with_note(self):
        lines, _, s = self.run_rows([row(po_date="2026-02-30", due="미정", order=5, deliv=0)])
        self.assertEqual(len(lines), 1)
        self.assertEqual(lines[0].status, rs.NONE_)
        self.assertEqual(sum("날짜오류" in n for n in lines[0].notes), 2)
        self.assertEqual(s["rows"][0]["지연일"], 0)

    def test_overdue_days(self):
        _, _, s = self.run_rows([row(order=5, deliv=0, due="2026-12-11")])
        self.assertEqual(s["rows"][0]["지연일"], 10)

    def test_status_mismatch_note(self):
        lines, _, _ = self.run_rows([row(order=10, deliv=2, k="입고완료")])
        self.assertTrue(any("다름" in n for n in lines[0].notes))


class Grouping(Base):
    def test_group_by_po_and_project(self):
        _, _, s = self.run_rows([
            row("A", "P1", 10, 10, item="x"), row("A", "P1", 10, 0, item="y"),  # mixed -> 분할입고
            row("A", "P2", 10, 10),                                             # same PO, other project
            row("B", "P1", 10, 0, item="x"), row("B", "P1", 10, 0, item="y"),  # all 미입고
        ])
        st = {(r["발주번호"], r["프로젝트번호"]): r["상태"] for r in s["rows"]}
        self.assertEqual(st, {("A", "P1"): rs.PARTIAL, ("A", "P2"): rs.DONE, ("B", "P1"): rs.NONE_})
        self.assertEqual(s["n_lines"], 5)

    def test_check_overrides_group(self):
        _, _, s = self.run_rows([row("A", order=10, deliv=10, item="x"), row("A", order=0, deliv=0, item="y")])
        self.assertEqual(s["rows"][0]["상태"], rs.CHECK)

    def test_duplicate_rows_kept_and_flagged(self):
        lines, _, s = self.run_rows([row("A", item="x"), row("A", item="x"), row("A", item="z")])
        self.assertEqual(len(lines), 3)
        self.assertEqual(s["rows"][0]["품목수"], 3)
        self.assertEqual(sum(any("중복의심" in n for n in l.notes) for l in lines), 2)

    def test_blank_po_not_dropped(self):
        lines, _, s = self.run_rows([row("", "P1", 10, 0)])
        self.assertEqual(len(lines), 1)
        self.assertEqual(s["rows"][0]["발주번호"], rs.GROUP_NOKEY)
        self.assertIn("발주번호 공란", s["rows"][0]["비고"])

    def test_whitespace_in_keys_normalised(self):
        _, _, s = self.run_rows([row(" A ", "P 1", 10, 0, item="x"), row("A", "P 1", 10, 0, item="y")])
        self.assertEqual(len(s["rows"]), 1)


class Files(Base):
    def test_title_rows_before_header_and_blank_rows(self):
        f = make([row("A", order=5, deliv=5), [None] * 14, row("B", order=5, deliv=0)], pre=3, tmp=self.tmp)
        lines, blank = rs.load_lines(f)
        self.assertEqual((len(lines), blank), (2, 1))

    def test_header_spaces_and_column_order(self):
        head = ["발 주 번 호", "프로젝트번호", "발주수량", "납품수량"]
        f = make([["A", "P", 5, 0]], head=head, tmp=self.tmp)
        lines, _ = rs.load_lines(f)
        self.assertEqual(lines[0].status, rs.NONE_)

    def test_missing_header_message(self):
        f = make([["A", 1]], head=["foo", "bar"], tmp=self.tmp)
        with self.assertRaises(ValueError) as cm:
            rs.load_lines(f)
        self.assertIn("헤더", str(cm.exception))

    def test_not_xlsx(self):
        p = Path(self.tmp) / "x.xls"
        p.write_bytes(b"junk")
        with self.assertRaises(ValueError):
            rs.load_lines(p)
        q = Path(self.tmp) / "bad.xlsx"
        q.write_bytes(b"junk")
        with self.assertRaises(ValueError):
            rs.load_lines(q)

    def test_header_only_file(self):
        lines, blank, s = self.run_rows([])
        self.assertEqual((lines, blank, s["n_lines"]), ([], 0, 0))
        self.assertIn("발주 0건", rs.slack_text(lines, s, TODAY))

    def test_end_to_end_outputs_and_row_equality(self):
        rows = [row("A", order=10, deliv=10), row("B", order=10, deliv=4), row("C", order=10, deliv=0, due="2026-12-01"),
                row("D", order=0, deliv=0), row("C", order=10, deliv=0, due="2026-12-01")]
        src = make(rows, tmp=self.tmp)
        text, xlsx, txt = rs.run(src, Path(self.tmp) / "out", TODAY)
        self.assertIn("입고완료 1 · 분할입고 1 · 미입고 1 · 확인필요 1", text)
        self.assertIn("20일 지연", text)
        self.assertIn("입력 5행 = 출력 5행", text)
        self.assertTrue(txt.exists())
        wb = load_workbook(xlsx)
        self.assertEqual(wb["품목상세"].max_row - 1, 5)
        self.assertEqual(sum(r[5] for r in wb["발주별요약"].iter_rows(min_row=2, values_only=True)), 5)

    def test_slack_truncation_is_stated(self):
        rows = [row(f"P{i:03d}", order=1, deliv=0) for i in range(rs.MAX_SLACK_LINES + 5)]
        lines, _, s = self.run_rows(rows)
        text = rs.slack_text(lines, s, TODAY)
        self.assertIn("외 5건은 PC의 로컬전용 엑셀 참고", text)

# K-System export layout measured on the real file: row 1 merged title, row 2 header (62 columns), row 3 green sum row,
# row 4+ data. Only the columns the parser reads plus a few neighbours are reproduced (same names and order).
KS_HEAD = ["선택", "확정", "중단", "발주일", "납품예정일", "납품일", "입고진행상태", "발주번호", "프로젝트번호", "프로젝트",
           "구매거래처", "발주품번", "발주품명", "발주품규격", "통화", "발주수량", "납품수량", "미납수량", "발주단가", "발주금액"]


def ks_row(po, pjt, order, deliv, state="", due="2026-12-08", po_date="2026-11-24", dd="", item="R-1"):
    return [None, False, False, po_date, due, dd, state, po, pjt, "프로젝트명", "거래처", item, "품명", "규격값", "KRW",
            order, deliv, order - deliv, 1000.0, 1000.0 * order]


def make_ks(rows, tmp, sum_row=True):
    wb = Workbook()
    ws = wb.active
    ws.append(["프로젝트구매발주품목조회(S)"] + [None] * (len(KS_HEAD) - 1))
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(KS_HEAD))
    ws.append(KS_HEAD)
    if sum_row:
        ws.append([None] * 15 + [13795.0, 469.0, 13326.0, 23513976.01, 444847932.04])
    for r in rows:
        ws.append(r)
    f = Path(tmp) / "Excel_20261222121025.xlsx"
    wb.save(f)
    return f


class CommitSwitch(Base):
    def test_commit_state_switch(self):
        self.assertEqual(rs.main(["--commit-state", "--state-dir", str(Path(self.tmp) / "none")]), 2)   # nothing pending
        d = Path(self.tmp) / "st"
        d.mkdir()
        (d / "pending_state.json").write_text('{"items": {}, "stamp": "S"}', encoding="utf-8")
        args = ["--commit-state", "--state-dir", str(d), "--stamp", "S"]
        self.assertEqual(rs.main(args), 2)                 # no run time: age unknown, needs --force
        self.assertEqual(rs.main(args + ["--force"]), 0)
        self.assertTrue((d / "last_state.json").exists())
        self.assertFalse((d / "pending_state.json").exists())


class Suspended(Base):
    def test_is_suspended_forms(self):
        for v in (True, "TRUE", "true", 1, "1", "Y", "✔", "체크", " ｔｒｕｅ "):
            self.assertIs(rs.is_suspended(v), True, v)
        for v in (False, "FALSE", None, "", 0, "0", "N", "☐"):
            self.assertIs(rs.is_suspended(v), False, v)
        for v in ("이상", 2, "ㅁ"):
            self.assertIsNone(rs.is_suspended(v), v)

    def test_suspended_rows_kept_by_default_with_note(self):
        rows = [ks_row("PO1", "P-1", 5, 0), ks_row("PO2", "P-1", 5, 0)]
        rows[1][2] = "TRUE"
        lines, _ = rs.load_lines(make_ks(rows, self.tmp))
        self.assertEqual([l.po_no for l in lines], ["PO1", "PO2"])
        self.assertEqual((lines.suspended_rows, lines.suspended_included, lines.n_input), ([], [5], 3))
        self.assertEqual((lines[1].suspended, lines[1].notes[0], lines[1].status), (True, "중단", rs.NONE_))
        text = rs.slack_text(lines, rs.summarize(lines, TODAY), TODAY)
        self.assertIn("중단 1행 포함", text)

    def test_suspended_rows_dropped_with_accounting(self):
        rows = [ks_row("PO1", "P-1", 5, 0), ks_row("PO2", "P-1", 5, 0), ks_row("PO3", "P-1", 5, 0)]
        rows[1][2] = "TRUE"
        lines, _ = rs.load_lines(make_ks(rows, self.tmp), exclude_suspended=True)
        self.assertEqual([l.po_no for l in lines], ["PO1", "PO3"])
        self.assertEqual((lines.suspended_rows, lines.sum_rows, lines.n_input), ([5], [3], 4))
        text = rs.slack_text(lines, rs.summarize(lines, TODAY), TODAY)
        self.assertIn("중단 1행은 무시하고 제외: 입력 4행 = 반영 2 + 중단 1 + 합계 1", text)


class KSystemLayout(Base):
    def test_sum_row_dropped_and_rows_counted(self):
        rows = [ks_row("PO1", "P-1", 19, 19, "입고완료"), ks_row("PO2", "P-1", 4, 0, "미입고"), ks_row("PO3", "P-2", 10, 4)]
        lines, blank = rs.load_lines(make_ks(rows, self.tmp))
        self.assertEqual(len(lines), 3)
        self.assertEqual(lines.sum_rows, [3])
        self.assertEqual(blank, 0)
        self.assertEqual([l.row_no for l in lines], [4, 5, 6])
        self.assertEqual([l.status for l in lines], [rs.DONE, rs.NONE_, rs.PARTIAL])
        s = rs.summarize(lines, TODAY)
        self.assertEqual(s["n_lines"], 3)
        self.assertNotIn(rs.GROUP_NOKEY, [r["발주번호"] for r in s["rows"]])

    def test_real_header_names_are_read(self):
        lines, _ = rs.load_lines(make_ks([ks_row("PO1", "P-1", 19, 19, "입고완료", item="R-80D-00097")], self.tmp))
        r = lines[0].raw
        self.assertEqual((r["발주번호"], r["프로젝트번호"], r["발주품번"], r["규격"]), ("PO1", "P-1", "R-80D-00097", "규격값"))
        self.assertEqual((lines[0].order_qty, lines[0].deliv_qty), (19.0, 19.0))
        self.assertEqual(lines[0].due_date, date(2026, 12, 8))

    def test_without_sum_row_still_works(self):
        lines, _ = rs.load_lines(make_ks([ks_row("PO1", "P-1", 5, 0)], self.tmp, sum_row=False))
        self.assertEqual((len(lines), lines.sum_rows), (1, []))

    def test_sum_row_note_in_text_and_check_sheet(self):
        src = make_ks([ks_row("PO1", "P-1", 5, 0)], self.tmp)
        text, xlsx, _ = rs.run(src, Path(self.tmp) / "out", TODAY)
        self.assertIn("합계 행 1개는 품목이 아니라 제외", text)
        self.assertIn("입력 1행 = 출력 1행", text)
        wb = load_workbook(xlsx)
        self.assertEqual(wb["품목상세"].max_row - 1, 1)
        checks = {r[0]: r[1] for r in wb["점검"].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(checks["제외한 합계 행(원본 행번호)"], "3")

    def test_row_with_item_but_no_po_is_not_a_sum_row(self):
        rows = [ks_row("", "P-1", 5, 0, item="R-9")]
        lines, _ = rs.load_lines(make_ks(rows, self.tmp, sum_row=False))
        self.assertEqual((len(lines), lines.sum_rows), (1, []))
        self.assertIn("발주번호 공란", lines[0].notes)

    def test_raw_ksystem_temp_file_gives_clear_message(self):
        # K-System's own temp xlsx writes cell refs like r="A" (no row number); openpyxl cannot read it
        import zipfile
        f = Path(self.tmp) / "raw.xlsx"
        with zipfile.ZipFile(f, "w") as z:
            z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
            z.writestr("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
            z.writestr("xl/workbook.xml", '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="r1"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet.xml"/></Relationships>')
            z.writestr("xl/worksheets/sheet.xml", '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>')
        with self.assertRaises(ValueError) as cm:
            rs.load_lines(f)
        self.assertIn("xlsx로 다시 저장", str(cm.exception))

    def test_text_numbers_row_is_kept_not_dropped(self):
        # a row of text numbers is not recognised as the sum row: nothing is silently dropped
        rows = [[None] * 15 + ["1,200", "3", None, None, None]]
        lines, _ = rs.load_lines(make_ks(rows, self.tmp, sum_row=False))
        self.assertEqual(len(lines), 1)


class SlackSafe(Base):
    def test_slack_file_has_no_vendor_price_or_amount(self):
        def r(i, order, deliv, vendor="비밀상사㈜", **kw):
            x = ks_row(f"PO{i}", "P-1", order, deliv, **kw)
            x[KS_HEAD.index("구매거래처")] = vendor
            x[KS_HEAD.index("발주단가")], x[KS_HEAD.index("발주금액")] = 98765.0, 87654321.0
            return x
        rows = [r(i, 5, 0) for i in range(100, 100 + rs.MAX_SLACK_LINES + 3)]       # long list: cut-off line too
        rows += [r(1, 5, 5), r(2, 5, 2), r(3, 5, -1)]                               # done, split, check
        shifted = r(4, 5, 0, due="비밀상사㈜")                                       # columns moved by one
        shifted[KS_HEAD.index("발주수량")], shifted[KS_HEAD.index("납품수량")] = "비밀상사㈜", "₩98,765"
        rows.append(shifted)
        _, xlsx, txt = rs.run(make_ks(rows, self.tmp), Path(self.tmp) / "out", TODAY)
        body = txt.read_text(encoding="utf-8")
        for title in ("■ 미입고", "■ 분할입고", "■ 확인필요", "… 외"):
            self.assertIn(title, body)
        for word in ("비밀상사", "거래처", "단가", "금액", "98765", "98,765", "87654321", "87,654,321", "KRW"):
            self.assertNotIn(word, body)
        self.assertIn("PO2 / P-1 / 완료 0", body)
        self.assertTrue(txt.name.endswith("_슬랙용.txt"))
        self.assertTrue(xlsx.name.endswith("_로컬전용_입고현황.xlsx"))              # the vendor is allowed only here
        self.assertNotIn("슬랙", xlsx.name)
        self.assertEqual(load_workbook(xlsx)["발주별요약"]["D2"].value, "비밀상사㈜")


if __name__ == "__main__":
    unittest.main()