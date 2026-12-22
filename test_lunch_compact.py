"""Tests for the default (compact) Slack text and 분할입고. Run: py -3 -m unittest  (from this folder)."""
import json
import unittest
from datetime import date, datetime

from openpyxl import load_workbook

import lunch_report as lr
import receipt_status as rs
import state_store as ss
from lunch_test_base import FORBIDDEN_WORDS, HEAD, HEAD_REST, NOW, SECRET, TODAY, Base, row, rrow, sum_row


class Compact(Base):
    """Default Slack text: only what changed and what is urgent (--full-list restores the per-PO list)."""

    def rep(self, rows, day=TODAY, **kw):
        return self.report([("", rows)], today=day, now=datetime(day.year, day.month, day.day, 12, 30),
                           full_list=False, **kw)

    def sec(self, text, title):
        """Lines of one section (title line to the next blank line)."""
        out, on = [], False
        for ln in text.split("\n"):
            if ln.startswith(title):
                on = True
            elif on and not ln.strip():
                break
            if on:
                out.append(ln)
        return out

    def test_due_edges_today_7th_8th_day_and_overdue(self):
        text, _, _ = self.rep([row("T0", "P-1", 5, 0, due="2026-12-22"), row("T7", "P-1", 5, 0, due="2026-12-29"),
                               row("T8", "P-1", 5, 0, due="2026-12-30"), row("OV", "P-1", 5, 0, due="2026-12-20"),
                               row("NODUE", "P-1", 5, 0, due=""), row("DONE", "P-1", 5, 5, due="2026-12-01", dd="2026-12-02")])
        sec = "\n".join(self.sec(text, "■ 납기 지연·임박"))
        self.assertIn("■ 납기 지연·임박(7일 이내) 3건", sec)
        self.assertIn("OV | P-1 | 납기 2026-12-20 | 지연 2일", sec)
        self.assertIn("T0 | P-1 | 납기 2026-12-22 | D-0", sec)
        self.assertIn("T7 | P-1 | 납기 2026-12-29 | D-7", sec)
        for po in ("T8 ", "NODUE", "DONE"):
            self.assertNotIn(po, sec)
        self.assertLess(sec.index("OV |"), sec.index("T0 |"))      # overdue first, then nearest
        self.assertLess(sec.index("T0 |"), sec.index("T7 |"))

    def test_one_line_per_po_and_no_item_or_unrelated_po_lines(self):
        text, _, _ = self.rep([row("A", "P-1", 5, 0, item="품목갑", due="2026-12-10"), row("A", "P-1", 5, 0, item="품목을", due="2026-12-15"),
                               row("B", "P-1", 5, 0, item="품목병", due="2027-03-01", po_date="2026-12-10")])
        urgent = self.sec(text, "■ 납기 지연·임박")
        self.assertEqual(len([x for x in urgent if "| P-1 |" in x]), 1)
        self.assertIn("지연 12일", urgent[1])               # earliest due of PO A
        self.assertIn("2품목", urgent[1])
        self.assertNotIn("B |", text)                       # matches none of the sections: no PO line
        for item in ("품목갑", "품목을", "품목병"):
            self.assertNotIn(f"| {item}", text)

    def test_long_unreceived_lines(self):
        text, _, _ = self.rep([row("OLD", "P-1", 5, 0, po_date="2026-10-01", due="2027-01-30"),
                               row("EDGE", "P-1", 5, 0, po_date="2026-10-23", due="2027-01-30"),
                               row("FRESH", "P-1", 5, 0, po_date="2026-10-24", due="2027-01-30")])
        sec = "\n".join(self.sec(text, "■ 장기미입고"))
        self.assertIn("■ 장기미입고(60일 초과) 1건", sec)
        self.assertIn("OLD | P-1 | 미입고·분할 1품목 | 발주 후 82일", sec)
        self.assertNotIn("EDGE", sec)
        self.assertNotIn("FRESH", sec)

    def test_empty_sections_are_left_out(self):
        text, _, _ = self.rep([row("A", "P-1", 5, 0, due="2027-03-01", po_date="2026-12-15")])
        for title in ("★ 새로 입고된 건", "★ 신규 발주", "■ 납기 지연·임박", "■ 장기미입고"):
            self.assertNotIn(title, text)
        self.assertIn("■ 프로젝트별", text)
        self.assertIn("P-1 | 발주 1건 | 미입고 1 | 가장 이른 납기 2027-03-01", text)
        self.assertNotIn("A |", text)
        done, _, _ = self.rep([row("A", "P-1", 5, 5, dd="2026-12-01")], state=False)
        self.assertNotIn("■ 프로젝트별", done)             # nothing left open: project block is omitted too

    def test_summary_and_verify_lines(self):
        text, _, _ = self.rep([sum_row(), row("A", "P-1", 5, 0), row("A", "P-1", 5, 0, item="나"), row("B", "P-2", 5, 2),
                               row("C", "P-2", 5, "#N/A"), row("D", "P-3", 5, 0, susp="TRUE")])
        self.assertIn("요약: 미입고 3행(2개 발주) · 분할입고 1 · 확인필요 1 · 새입고 0 · 신규 발주 0 · 중단 1", text)
        self.assertIn("검증: 입력행수 6 = 반영 5 + 중단제외 0 + 합계행 1", text)
        self.assertIn("엑셀 점심_입고현황_T.xlsx", text.strip().split("\n")[-1])

    def baseline(self):
        self.report([("", [row("A", "P-1", 10, 0, item="가"), row("B", "P-1", 10, 4, item="나")])])

    def test_new_receipts_and_new_pos(self):
        self.baseline()
        d = date(2026, 12, 23)
        text, _, _ = self.rep([row("A", "P-1", 10, 10, item="가", dd="2026-12-23"), row("B", "P-1", 10, 7, item="나"),
                               row("N1", "P-9", 5, 0, item="신품", due="2027-02-01"), row("N1", "P-9", 5, 0, item="신품2", due="2027-01-05")],
                              day=d)
        self.assertIn("★ 새로 입고된 건 2건", text)
        self.assertIn("A | 가 | 입고일 2026-12-23", text)
        self.assertIn("B | 나 | 분할입고 +3 (납품 7/발주 10, 미납 3) | 입고일 -", text)
        self.assertIn("★ 신규 발주 1건", text)
        self.assertIn("N1 | P-9 | 품목 2개 | 가장 이른 납기 2027-01-05", text)
        self.assertIn("새입고 2 · 신규 발주 1", text)
        self.assertNotIn("A | P-1", text.split("★ 신규 발주")[1])      # existing PO is not new

    def test_first_run_and_legacy_state_do_not_flag_everything_new(self):
        text, _, _ = self.rep([row("A", "P-1", 10, 0), row("B", "P-2", 10, 0)])
        self.assertIn("기준선 저장", text)
        self.assertNotIn("★ 신규 발주", text)
        self.assertIn("신규 발주 0", text)
        # state written before this change has item keys only (no PO list) -> POs are derived from the keys
        st = json.loads((self.state / ss.LAST).read_text(encoding="utf-8"))
        self.assertTrue(all("|" in k for k in st["items"]))
        text2, _, _ = self.rep([row("A", "P-1", 10, 0), row("B", "P-2", 10, 0), row("C", "P-2", 10, 0)],
                               day=date(2026, 12, 23))
        self.assertIn("★ 신규 발주 1건", text2)
        self.assertIn("C | P-2 | 품목 1개", text2)
        self.assertNotIn("A | P-1 | 품목", text2)

    def test_legacy_state_without_suspended_flag_skips_suspended_only_po(self):
        self.baseline()
        st = json.loads((self.state / ss.LAST).read_text(encoding="utf-8"))
        st.pop("suspended_included", None)
        (self.state / ss.LAST).write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")
        text, _, _ = self.rep([row("A", "P-1", 10, 0, item="가"), row("B", "P-1", 10, 4, item="나"),
                               row("S", "P-5", 5, 0, susp="TRUE"), row("N", "P-5", 5, 0)], day=date(2026, 12, 23))
        self.assertIn("신규 발주 1", text)                 # N is new, S (suspended only, unknowable) is not

    def test_caps_with_remainder_note(self):
        self.baseline()
        rows = [row("A", "P-1", 10, 0, item="가"), row("B", "P-1", 10, 4, item="나")]
        rows += [row(f"N{i:03d}", f"P-{i % 3}", 5, 0, item=f"x{i}", due="2026-12-01", po_date="2026-09-01") for i in range(35)]
        text, _, _ = self.rep(rows, day=date(2026, 12, 23))
        for title, total, shown in (("★ 신규 발주 35건", 35, 30), ("■ 납기 지연·임박(7일 이내) 37건", 37, 30),
                                    ("■ 장기미입고(60일 초과) 35건", 35, 20)):    # A and B (due 2026-12-10) are overdue too
            sec = self.sec(text, title)
            self.assertEqual(len([x for x in sec if x.startswith("  - ")]), shown, title)
            self.assertIn(f"… 외 {total - shown}건은 엑셀 참고", sec[-1])
        r = [("", [row(f"R{i:02d}", "P-1", 5, 0, item=f"y{i}", due="2027-06-01") for i in range(40)])]
        self.report(r)                                     # baseline of 40 open rows
        done = [row(f"R{i:02d}", "P-1", 5, 5, item=f"y{i}", dd="2026-12-23", due="2027-06-01") for i in range(40)]
        text2, _, _ = self.rep(done, day=date(2026, 12, 23))
        self.assertIn("★ 새로 입고된 건 40건", text2)
        self.assertIn("… 외 10건은 엑셀 참고", text2)

    def test_project_line_extras_and_suspended_mark(self):
        text, _, _ = self.rep([row("A", "P-1", 5, 0, due="2027-03-01"), row("B", "P-1", 5, 2, due="2027-02-01", susp="TRUE"),
                               row("C", "P-1", 5, "#N/A", due="2027-04-01")])
        self.assertIn("P-1 | 발주 3건 | 미입고 1 · 분할 1 · 확인필요 1 | 가장 이른 납기 2027-02-01 | 중단 1", text)

    def test_full_list_switch_restores_per_po_text(self):
        rows = [row("A", "P-1", 5, 0, due="2027-03-01", po_date="2026-12-15")]
        compact, _, _ = self.rep(rows)
        full, _, _ = self.report([("", rows)], full_list=True)
        self.assertNotIn("A |", compact)
        self.assertIn("A |", full)
        self.assertIn("■ 미입고·분할입고·확인필요", full)

    def test_compact_text_is_safe_bom_and_about_20_lines(self):
        rows = [sum_row()] + [row(f"PO{i}", f"P-{i % 5}", 5, 0, due="2027-03-01", po_date="2026-12-10") for i in range(50)]
        rows += [row("U1", "P-0", 5, 0, due="2026-12-24", po_date="2026-12-10"), row("Z", "P-0", 5, 0, susp="TRUE")]
        text, xlsx, txt = self.rep(rows)
        self.assertLess(len(text.strip().split("\n")), 25)
        self.assertEqual(txt.read_bytes()[:3], b"\xef\xbb\xbf")
        blob = text + txt.read_text(encoding="utf-8")
        for w in SECRET + list(FORBIDDEN_WORDS):
            self.assertNotIn(w, blob)
        self.assertEqual(len(self.xrows(xlsx)[0]), 11)     # xlsx stays the full 11-column list
        self.assertEqual(len(self.xrows(xlsx)), 52)

    def test_cli_full_list_flag(self):
        f1 = self.make([row("A", "P-1", 10, 0, due="2027-03-01", po_date="2026-12-15")])
        man = self.tmp / "m.json"
        man.write_text(json.dumps({"emp": "x", "items": [{"project": "", "xlsx": str(f1)}]}), encoding="utf-8")
        args = ["--manifest", str(man), "--out-dir", str(self.tmp / "o"), "--state-dir", str(self.tmp / "st"), "--today", "2026-12-22", "--stamp", "S"]
        import contextlib, io
        for extra, expect in (([], False), (["--full-list"], True)):
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                self.assertEqual(lr.main(args + extra), 0)
            self.assertEqual("미입고·분할입고·확인필요" in buf.getvalue() or "미입고/분할입고/확인필요" in buf.getvalue(), expect)


class SplitReceipt(Base):
    """분할입고(미완료): 0 < 납품수량 < 발주수량 and 미납수량 > 0 stays open; 미납수량 decides when it is done."""

    def lines(self, rows, head=HEAD_REST):
        return rs.load_lines(self.make(rows, head))[0]

    def one(self, order, deliv, rest, **kw):
        ln = self.lines([rrow("A", order, deliv, rest, **kw)])[0]
        return ln.status, "; ".join(ln.notes)

    def test_core_cases(self):
        self.assertEqual(self.one(200, 100, 100)[0], rs.PARTIAL)
        self.assertEqual(rs.PARTIAL, "분할입고(미완료)")
        self.assertEqual(self.one(200, 200, 0)[0], rs.DONE)
        self.assertEqual(self.one(200, 0, 200)[0], rs.NONE_)
        st, note = self.one(200, 250, -50)
        self.assertEqual(st, rs.DONE)
        self.assertIn("초과입고", note)

    def test_blank_rest_column_value_or_missing_column_uses_arithmetic(self):
        for rest in (None, "", " "):
            st, note = self.one(200, 100, rest)
            self.assertEqual((st, note), (rs.PARTIAL, ""), rest)
        ln = self.lines([row("A", "P-1", 200, 100)], head=HEAD)[0]          # export without the column
        self.assertEqual(ln.status, rs.PARTIAL)
        self.assertEqual(lr.rest_qty(ln), 100)

    def test_rest_mismatch_is_check_never_guessed(self):
        for order, deliv, rest in ((200, 100, 50), (200, 200, 10), (200, 0, 0), (200, 100, 0), (200, 250, 0)):
            st, note = self.one(order, deliv, rest)
            self.assertEqual(st, rs.CHECK, (order, deliv, rest))
            self.assertIn("미납수량 불일치", note)
        st, note = self.one(200, 100, "abc")
        self.assertEqual(st, rs.CHECK)
        self.assertIn("미납수량 숫자아님", note)

    def test_text_numbers_negative_and_error_values(self):
        self.assertEqual(self.one("1,200개", "600개", "600개")[0], rs.PARTIAL)
        self.assertEqual(self.one(" 1,200 ", "1,200", "0")[0], rs.DONE)
        self.assertEqual(self.one(200, "250", "(50)")[0], rs.DONE)               # accounting negative
        self.assertEqual(self.one(200, "-5", "205")[0], rs.CHECK)                # negative 납품수량 stays 확인필요
        st, note = self.one(200, 100, "#N/A")
        self.assertEqual(st, rs.CHECK)
        self.assertEqual(self.one(200, "#N/A", 100)[0], rs.CHECK)

    def test_rounding_tolerance(self):
        self.assertEqual(self.one(0.3, 0.1 + 0.2, 0)[:1], (rs.DONE,))
        self.assertNotIn("초과", self.one(0.3, 0.1 + 0.2, 0)[1])                 # 0.30000000000000004 is not over-received
        self.assertEqual(self.one(0.3, 0.1, 0.2)[0], rs.PARTIAL)
        self.assertEqual(self.one(0.3, 0.1, 0.19999999)[0], rs.PARTIAL)          # inside 0.0001
        self.assertEqual(self.one(0.3, 0.1, 0.2002)[0], rs.CHECK)                # outside
        self.assertEqual(self.one(200, 199.99995, 0.00005)[0], rs.DONE)          # remainder below tolerance

    def test_duplicate_split_rows_stay_separate(self):
        lines = self.lines([rrow("A", 200, 100, 100), rrow("A", 200, 100, 100)])
        self.assertEqual([ln.status for ln in lines], [rs.PARTIAL, rs.PARTIAL])
        self.assertEqual(len(set(ss.line_keys(lines))), 2)
        self.assertTrue(all("중복의심" in "; ".join(ln.notes) for ln in lines))

    def test_kscreen_status_disagreement_is_noted_quantity_wins(self):
        row_ = rrow("A", 200, 100, 100)
        row_[6] = "입고완료"
        ln = self.lines([row_])[0]
        self.assertEqual(ln.status, rs.PARTIAL)
        self.assertIn("화면 입고진행상태 '입고완료'", "; ".join(ln.notes))

    def report2(self, rows, day=TODAY, **kw):
        kw.setdefault("full_list", False)
        return lr.run_report([("", self.make(rows, HEAD_REST))], self.tmp / "out", day, "이학성", stamp="T",
                             state_dir=self.state, date_from="2026-01-01", date_to="2026-12-22",
                             now=datetime(day.year, day.month, day.day, 12, 30), **kw)

    def test_text_summary_xlsx_and_po_line(self):
        rows = [rrow("A", 200, 100, 100, item="분할품"), rrow("A", 100, 40, 60, item="분할품2"), rrow("A", 5, 0, 5, item="미입고품"),
                rrow("B", 200, 200, 0, dd="2026-12-01")]
        text, xlsx, txt = self.report2(rows, full_list=True)
        self.assertIn("분할입고 2", text)
        self.assertIn("미입고 1행", text)
        self.assertIn("▸ A | 품목 3개 | 미입고 1 / 분할 2(미납 합계 160) |", text)
        self.assertNotIn("부분", text)
        ws = load_workbook(xlsx)[lr.SHEET]
        head = [c.value for c in ws[1]]
        self.assertEqual(head[3:7], ["발주수량", "납품수량", "미납수량", "납기"])
        by = {(r[0], r[2]): r for r in ws.iter_rows(min_row=2, values_only=True)}
        self.assertEqual(by[("A", "분할품")][3:6], (200, 100, 100))
        self.assertEqual(by[("A", "분할품")][7], "분할입고(미완료)")
        self.assertEqual(by[("B", "품명A")][5], 0)
        self.assertNotIn("부분", "".join(str(c) for r in ws.iter_rows(values_only=True) for c in r if c))
        for w in SECRET + list(FORBIDDEN_WORDS):
            self.assertNotIn(w, text)

    def test_compact_text_urgent_line_shows_split_rest(self):
        text, _, _ = self.report2([rrow("A", 200, 100, 100, due="2026-12-20"), rrow("A", 50, 0, 50, due="2026-12-21")])
        self.assertIn("A | P-1 | 납기 2026-12-20 | 지연 2일 | 미입고·분할 2품목 | 분할 1(미납 합계 100)", text)
        self.assertIn("요약: 미입고 1행(1개 발주) · 분할입고 1 ·", text)

    def test_split_increase_delta_and_done_only_when_rest_is_zero(self):
        self.report2([rrow("A", 200, 100, 100, item="가"), rrow("B", 200, 100, 100, item="나"), rrow("C", 200, 100, 100, item="다")])
        d = date(2026, 12, 23)
        text, xlsx, _ = self.report2([rrow("A", 200, 150, 50, item="가", dd="2026-12-23"),       # +50, rest 50: still open
                                       rrow("B", 200, 200, 0, item="나", dd="2026-12-23"),        # rest 0: done
                                       rrow("C", 200, 100, 100, item="다")], day=d)                # no change
        self.assertIn("A | 가 | 분할입고 +50 (납품 150/발주 200, 미납 50) | 입고일 2026-12-23", text)
        self.assertIn("B | 나 | 입고일 2026-12-23", text)
        self.assertNotIn("C | 다", text.split("■ 프로젝트별")[0])
        self.assertIn("새입고 2", text)
        r = {(x[0]): x for x in self.xrows(xlsx)}
        self.assertEqual((r["A"][7], r["B"][7], r["C"][7]), ("새입고(분할입고)", "새입고(입고완료)", "분할입고(미완료)"))

    def test_old_state_with_legacy_status_word_is_read_as_split(self):
        self.report2([rrow("A", 200, 100, 100, item="가"), rrow("B", 200, 0, 200, item="나")])
        st = json.loads((self.state / ss.LAST).read_text(encoding="utf-8"))
        for v in st["items"].values():
            for r in v["행"]:
                if r["상태"] == rs.PARTIAL:
                    r["상태"] = "부분입고"                 # as written by an earlier version
        (self.state / ss.LAST).write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")
        text, _, _ = self.report2([rrow("A", 200, 130, 70, item="가"), rrow("B", 200, 0, 200, item="나")], day=date(2026, 12, 23))
        self.assertIn("A | 가 | 분할입고 +30 (납품 130/발주 200, 미납 70)", text)
        text2, _, _ = self.report2([rrow("A", 200, 200, 0, item="가", dd="2026-12-23"), rrow("B", 200, 0, 200, item="나")],
                                   day=date(2026, 12, 24))
        self.assertIn("새입고 1", text2)


if __name__ == "__main__":
    unittest.main()
