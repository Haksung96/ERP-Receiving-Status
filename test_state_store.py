"""Tests for state_store.py (새입고 detection, commit) through run_report. Run: py -3 -m unittest  (from this folder)."""
import json
import unittest
from datetime import date, datetime

from openpyxl import load_workbook

import lunch_report as lr
import receipt_status as rs
import state_store as ss
from lunch_test_base import FORBIDDEN_WORDS, HEAD, HEAD_REST, NOW, SECRET, TODAY, Base, row, rrow, sum_row


class NewReceipts(Base):
    def test_first_run_is_baseline_and_silent(self):
        text, _, _ = self.report([("", [row("A", order=5, deliv=5, dd="2026-12-22"), row("B")])])
        self.assertIn("기준선 저장", text)
        self.assertIn("★ 새입고: 알리지 않음(기준선 저장)", text)
        self.assertTrue((self.state / ss.LAST).exists())
        self.assertFalse((self.state / ss.PENDING).exists())

    def run2(self, rows, day=date(2026, 12, 23), **kw):
        return self.report([("", rows)], today=day, now=datetime(day.year, day.month, day.day, 12, 30), **kw)

    def baseline(self):
        self.report([("", [row("A", "P-1", 10, 0, item="가"), row("B", "P-1", 10, 4, item="나"),
                            row("C", "P-1", 10, 10, item="다", dd="2026-12-01"), row("D", "P-2", 5, 0, item="라")])])

    def test_transitions_are_reported_once_listed_under_new(self):
        self.baseline()
        text, xlsx, _ = self.run2([row("A", "P-1", 10, 10, item="가", dd="2026-12-23"),       # 미입고 -> 입고완료
                                   row("B", "P-1", 10, 7, item="나"),                          # 부분 증가
                                   row("C", "P-1", 10, 10, item="다", dd="2026-12-01"),       # unchanged done
                                   row("D", "P-2", 5, 0, item="라")])                          # unchanged open
        new_part = text.split("■ 미입고")[0]
        self.assertIn("★ 새입고 2행", new_part)
        self.assertIn("가 | 발주 10 / 납품 10", new_part)
        self.assertIn("나 | 발주 10 / 납품 7", new_part)
        self.assertNotIn("다 |", text)
        self.assertNotIn("기준선 저장", text)
        r = {x[0]: x for x in self.xrows(xlsx)}
        self.assertEqual((r["A"][7], r["B"][7], r["C"][7], r["D"][7]),
                         ("새입고(입고완료)", "새입고(분할입고)", "입고완료", "미입고"))
        open_part = text.split("■ 미입고")[1]
        self.assertIn("▸ D |", open_part)
        self.assertIn("▸ B |", open_part)      # still partial -> also in the open list
        self.assertNotIn("▸ A |", open_part)   # fully received -> only in 새입고

    def test_partial_without_increase_and_decrease_are_not_new(self):
        self.baseline()
        text, _, _ = self.run2([row("B", "P-1", 10, 4, item="나"), row("D", "P-2", 5, 0, item="라")])
        self.assertIn("★ 새입고: 없음", text)

    def test_first_seen_complete_needs_delivery_on_or_after_last_run(self):
        self.baseline()
        text, _, _ = self.run2([row("N1", "P-1", 5, 5, item="신규오늘", dd="2026-12-22"),
                                row("N2", "P-1", 5, 5, item="신규옛날", dd="2026-12-10"),
                                row("N3", "P-1", 5, 5, item="신규날짜없음")])
        part = text.split("■ 미입고")[0]
        self.assertIn("신규오늘", part)
        self.assertNotIn("신규옛날", part)
        self.assertNotIn("신규날짜없음", part)

    def test_pending_until_commit_nothing_lost(self):
        self.baseline()
        recv = [row("A", "P-1", 10, 10, item="가", dd="2026-12-23")]
        t1, _, _ = self.run2(recv)
        self.assertTrue((self.state / ss.PENDING).exists())
        last_before = (self.state / ss.LAST).read_text(encoding="utf-8")
        t2, _, _ = self.run2(recv, day=date(2026, 12, 24))    # Slack post failed, no commit -> still new
        self.assertIn("★ 새입고 1행", t2)
        self.assertEqual((self.state / ss.LAST).read_text(encoding="utf-8"), last_before)
        msg = ss.commit(self.state, "T", now=datetime(2026, 12, 24, 13, 0, 0))
        self.assertIn("백업", msg)
        self.assertFalse((self.state / ss.PENDING).exists())
        self.assertEqual(len(list((self.state / "backup").glob("last_state_*.json"))), 1)
        t3, _, _ = self.run2(recv, day=date(2026, 12, 25))
        self.assertIn("★ 새입고: 없음", t3)

    def test_commit_without_pending_and_corrupt_state(self):
        with self.assertRaises(ValueError):
            ss.commit(self.state, "T", now=NOW)
        self.baseline()
        self.assertIn("이미 확정된", ss.commit(self.state, "T", now=NOW))   # baseline wrote no pending, asking again is harmless
        with self.assertRaises(ValueError):
            ss.commit(self.state, "OTHER", now=NOW)
        (self.state / ss.LAST).write_text("{broken", encoding="utf-8")
        with self.assertRaises(ValueError) as cm:
            self.run2([row("A")])
        self.assertIn("상태 파일을 읽지 못했습니다", str(cm.exception))
        self.assertEqual((self.state / ss.LAST).read_text(encoding="utf-8"), "{broken")   # not overwritten

    def test_duplicate_rows_have_distinct_keys(self):
        self.baseline()
        rows = [row("X", "P-1", 5, 0, item="중복"), row("X", "P-1", 5, 0, item="중복")]
        keys = ss.line_keys(rs.load_lines(self.make(rows))[0])
        self.assertEqual(len(set(keys)), 2)
        self.run2(rows)
        ss.commit(self.state, "T", now=NOW)
        rows2 = [row("X", "P-1", 5, 5, item="중복", dd="2026-12-24"), row("X", "P-1", 5, 0, item="중복")]
        text, _, _ = self.run2(rows2, day=date(2026, 12, 24))
        self.assertIn("★ 새입고 1행", text)

    def test_narrow_run_keeps_other_projects_in_state(self):
        self.baseline()
        self.run2([row("A", "P-1", 10, 0, item="가")])     # P-1 only (P-2 not queried)
        ss.commit(self.state, "T", now=NOW)
        meta, items = ss.load_state(self.state)
        self.assertTrue(any(k.startswith("D|P-2") for k in items))

    def test_state_has_no_prices_or_vendors(self):
        self.baseline()
        blob = (self.state / ss.LAST).read_text(encoding="utf-8")
        for s in SECRET:
            self.assertNotIn(s, blob)

    def test_suspended_rows_not_in_state(self):
        self.report([("", [row("A"), row("S", susp="TRUE")])], exclude_suspended=True)
        meta, items = ss.load_state(self.state)
        self.assertFalse(any(k.startswith("S|") for k in items))
        self.assertIs(meta["suspended_included"], False)

    def test_gone_rows_stated(self):
        self.baseline()
        text, _, _ = self.run2([row("A", "P-1", 10, 0, item="가")])
        self.assertIn("이번 조회에는 없습니다", text)


class ReviewState(Base):
    """Regression tests for the independent review of 2026-12-22 (state handling)."""

    def go(self, rows, day=TODAY, stamp="T", hour=12, **kw):
        kw.setdefault("date_from", "2025-01-01")
        kw.setdefault("date_to", day.isoformat())
        return lr.run_report([("", self.make(rows))], self.tmp / "out", day, "이학성", stamp=stamp, state_dir=self.state,
                             now=datetime(day.year, day.month, day.day, hour, 30), **kw)[0]

    def new_lines(self, text):
        return [x for x in text.split("■")[0].split("★ 신규 발주")[0].split("\n") if x.startswith("  - ")]

    def commit(self, day=TODAY, stamp="T", **kw):
        return ss.commit(self.state, stamp, now=datetime(day.year, day.month, day.day, 13, 0), **kw)

    D1, D2, D3 = date(2026, 12, 22), date(2026, 12, 23), date(2026, 12, 24)

    # 1: year change
    def test_last_years_open_order_survives_a_narrower_date_range(self):
        self.go([row("OLD", po_date="2026-12-01"), row("X", po_date="2026-12-02")])
        d = date(2027, 1, 2)
        text = self.go([row("NEW", po_date="2027-01-02", due="2027-03-01")], day=d, date_from="2027-01-01")
        self.assertNotIn("지난 상태에만", text)
        self.commit(d)
        meta, items = ss.load_state(self.state)
        self.assertIn("OLD|P-1|PARTX", items)
        self.assertEqual((meta["oldest_open_po_date"], meta["covered_from"]), ("2026-12-01", "2025-01-01"))

    def test_wider_range_does_not_make_old_orders_new(self):
        self.go([row("A")], date_from="2026-01-01")
        text = self.go([row("A"), row("Y2025", po_date="2025-06-01"), row("Y2025D", order=5, deliv=5, dd="2025-07-01", po_date="2025-06-01"),
                        row("N", po_date="2026-12-23")], day=self.D2)
        self.assertIn("신규 발주 1 ", text)
        self.assertIn("새입고 0", text)
        self.assertIn("- Y2025 |", text)                # but it is listed as overdue / long unreceived

    # 2: commit only what was posted
    def test_commit_refuses_other_stamp_stale_and_unstamped_pending(self):
        self.go([row("A"), row("B")], stamp="S0")
        self.go([row("A", deliv=10, dd="2026-12-23"), row("B")], day=self.D2, stamp="S1")
        self.go([row("A", deliv=10, dd="2026-12-23"), row("B", deliv=10, dd="2026-12-23")], day=self.D2, stamp="S2")
        before = (self.state / ss.LAST).read_text(encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "다른 실행이 있었습니다"):
            self.commit(self.D2, "S1")
        with self.assertRaisesRegex(ValueError, "--stamp"):
            self.commit(self.D2, "")
        with self.assertRaisesRegex(ValueError, "36시간"):
            self.commit(date(2026, 12, 25), "S2")
        self.assertEqual((self.state / ss.LAST).read_text(encoding="utf-8"), before)
        self.assertIn("확정했습니다", self.commit(date(2026, 12, 25), "S2", force=True))
        self.assertIn("이미 확정된", self.commit(date(2026, 12, 25), "S2"))

    def test_pending_age_edges_and_force_never_skips_the_stamp(self):
        self.go([row("A")])
        self.go([row("A")], day=self.D2, stamp="S")
        with self.assertRaises(ValueError):
            ss.commit(self.state, "WRONG", force=True, now=datetime(2026, 12, 23, 13))
        with self.assertRaises(ValueError):
            ss.commit(self.state, "S", now=datetime(2026, 12, 25, 0, 31))
        p = json.loads((self.state / ss.PENDING).read_text(encoding="utf-8"))
        del p["stamp"]
        (self.state / ss.PENDING).write_text(json.dumps(p), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "표식 없음"):
            ss.commit(self.state, "S", now=datetime(2026, 12, 23, 13))
        p["stamp"] = "S"
        (self.state / ss.PENDING).write_text(json.dumps(p), encoding="utf-8")
        self.assertIn("확정했습니다", ss.commit(self.state, "S", now=datetime(2026, 12, 25, 0, 30)))   # exactly 36 h

    # 5: keys without 발주수량, groups
    def test_row_order_of_equal_keys_does_not_matter(self):
        a, b = row("A", order=10, deliv=10, dd="2026-12-01"), row("A", order=10, deliv=0)
        self.go([a, b])
        self.assertIn("새입고 0", self.go([b, a], day=self.D2))

    def test_changed_item_number_of_a_received_row_is_not_new(self):
        self.go([row("A", order=5, deliv=5, dd="2026-12-22", part="OLDNO")])
        self.assertIn("새입고 0", self.go([row("A", order=5, deliv=5, dd="2026-12-22", part="NEWNO")], day=self.D2))

    def test_changed_item_number_of_an_open_row_that_was_received_is_new(self):
        self.go([row("A", order=5, deliv=0, part="OLDNO")])
        self.assertIn("새입고 1", self.go([row("A", order=5, deliv=5, dd="2026-12-20", part="NEWNO")], day=self.D2))

    def test_order_quantity_change_with_receipt_is_reported(self):
        self.go([row("A", order=10, deliv=8), row("B", order=10, deliv=2), row("C", order=10, deliv=10, dd="2026-12-01")])
        text = self.go([row("A", order=8, deliv=8, dd="2026-12-01"),       # completed because the order shrank
                        row("B", order=12, deliv=5),                         # order changed and more came in
                        row("C", order=20, deliv=15, dd="2026-12-23")], day=self.D2)   # raised order, more came in
        self.assertEqual(len(self.new_lines(text)), 3)
        self.assertIn("B | 품명A | 분할입고 +3 (납품 5/발주 12, 미납 7)", text)
        self.assertIn("C | 품명A | 분할입고 +5 (납품 15/발주 20, 미납 5)", text)

    def test_group_reports_only_the_grown_rows(self):
        self.go([row("A", order=10, deliv=4), row("A", order=10, deliv=0), row("A", order=10, deliv=10, dd="2026-12-01")])
        text = self.go([row("A", order=10, deliv=10, dd="2026-12-01"), row("A", order=10, deliv=6), row("A", order=10, deliv=0)], day=self.D2)
        self.assertEqual(self.new_lines(text), ["  - A | 품명A | 분할입고 +2 (납품 6/발주 10, 미납 4) | 입고일 -"])
        # moved between rows, same total and same number of complete rows: nothing new
        self.assertIn("새입고 0", self.go([row("A", order=10, deliv=10, dd="2026-12-01"), row("A", order=10, deliv=3), row("A", order=10, deliv=1)], day=self.D2))

    def test_blank_po_number_is_never_a_new_po(self):
        self.go([row("", order=5)])
        self.assertIn("신규 발주 0", self.go([row("", order=5), row("", order=6, item="x")], day=self.D2))

    # 6: 확인필요 in between
    def test_check_in_between_keeps_the_last_good_state(self):
        good = [row("P", order=10, deliv=4), row("D", order=5, deliv=5, dd="2026-12-01"), row("N", order=5, deliv=0)]
        self.go(good)
        self.assertIn("새입고 0", self.go([row("P", order=10, deliv="#N/A"), row("D", order="x", deliv=5), row("N", order=5, deliv="?")], day=self.D2))
        self.commit(self.D2)
        self.assertIn("새입고 0", self.go(good, day=self.D3))
        text = self.go([row("P", order=10, deliv=7), good[1], row("N", order=5, deliv=5, dd="2026-12-24")], day=self.D3)
        self.assertIn("P | 품명A | 분할입고 +3 (납품 7/발주 10, 미납 3)", text)
        self.assertIn("새입고 2", text)

    def test_never_readable_quantity_gives_no_made_up_delta(self):
        self.go([row("A", order=10, deliv="#N/A")])
        self.assertIn("새입고 0", self.go([row("A", order=10, deliv=4)], day=self.D2))
        self.assertIn("새입고 1", self.go([row("A", order=10, deliv=10, dd="2026-12-23")], day=self.D2))

    # version 1 files
    def v1(self, items, **meta):
        self.state.mkdir(exist_ok=True)
        (self.state / ss.LAST).write_text(json.dumps(dict({"version": 1, "run_date": "2026-12-22", "run_at": "2026-12-22 12:44:00",
            "suspended_included": True, "items": items}, **meta), ensure_ascii=False), encoding="utf-8")

    def test_version_1_state_is_converted(self):
        it = lambda st, q, d="": {"프로젝트번호": "P-1", "상태": st, "납품수량": q, "납품일": d}
        self.v1({"A|P-1|PARTX|10#1": it("입고완료", 10, "2026-12-01"), "A|P-1|PARTX|10#2": it("미입고", 0),
                 "B|P-1|PARTX|10#1": it("부분입고", 4), "C|P-1|PARTX|10#1": it("확인필요", 0), "D|P-1|PA|RT|10#1": it("미입고", 0)})
        same = [row("A", deliv=0), row("A", deliv=10, dd="2026-12-01"), row("B", deliv=4), row("C", deliv=4), row("D", part="PA|RT")]
        text = self.go(same, day=self.D2)
        self.assertIn("새입고 0 · 신규 발주 0", text)
        self.assertNotIn("지난 상태에만", text)
        self.assertIn("B | 품명A | 분할입고 +2", self.go(same[:2] + [row("B", deliv=6)] + same[3:], day=self.D2))

    # 18: damaged / missing state, empty first run
    def test_bad_item_gives_the_korean_message(self):
        for bad in ({"A|P-1|X|1#1": "text"}, {"A|P-1|X": {"행": "x"}}, {"A|P-1|X": {"행": [1]}}, []):
            self.v1(bad)
            with self.assertRaisesRegex(ValueError, "상태 파일을 읽지 못했습니다"):
                self.go([row("A")], day=self.D2)

    def test_missing_state_uses_the_newest_backup(self):
        self.go([row("A")])
        self.go([row("A")], day=self.D2)
        self.commit(self.D2)
        (self.state / ss.LAST).unlink()
        text = self.go([row("A", deliv=10, dd="2026-12-24")], day=self.D3)
        self.assertIn("※ 상태 파일이 없어 백업(last_state_", text)
        self.assertIn("새입고 1", text)
        self.assertFalse((self.state / ss.LAST).exists())
        self.commit(self.D3)
        self.assertTrue((self.state / ss.LAST).exists())

    def test_empty_first_run_saves_no_baseline(self):
        self.assertIn("기준선을 저장하지 않았습니다", self.go([sum_row()]))
        self.assertFalse((self.state / ss.LAST).exists())
        self.assertIn("기준선 저장", self.go([row("A")], day=self.D2))


if __name__ == "__main__":
    unittest.main()
