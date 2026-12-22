"""Tests for lunch_report.py: safety, content, command line. Run: py -3 -m unittest  (from this folder)."""
import json
import unittest
from datetime import date, datetime

from openpyxl import load_workbook

import lunch_report as lr
import receipt_status as rs
import state_store as ss
from lunch_test_base import FORBIDDEN_WORDS, HEAD, HEAD_REST, NOW, SECRET, TODAY, Base, row, rrow, sum_row


class SlackSafe(Base):
    def setUp(self):
        super().setUp()
        self.text, self.xlsx, self.txt = self.report([
            ("", [sum_row(), row("A", "P-1", 10, 10), row("B", "P-1", 10, 3), row("C", "P-1", 10, 0, due="2026-12-01"),
                  row("D", "P-2", 5, 0), row("E", "P-2", "#N/A", 1), row("Z", "P-1", 10, 0, susp="TRUE")]),
        ])

    def blob(self):
        wb = load_workbook(self.xlsx)
        cells = [str(c) for ws in wb for r in ws.iter_rows(values_only=True) for c in r if c is not None]
        return "\n".join(cells) + self.text + self.txt.read_text(encoding="utf-8")

    def test_only_allowed_columns_in_xlsx(self):
        wb = load_workbook(self.xlsx)
        self.assertEqual(wb.sheetnames, [lr.SHEET, lr.CHECK_SHEET])
        header = [c.value for c in wb[lr.SHEET][1]]
        self.assertEqual(tuple(header), lr.SAFE_COLUMNS)
        for forbidden in ("단가", "금액", "구매거래처", "거래처", "규격", "발주품번", "프로젝트", "통화", "발주일", "납품일"):
            self.assertNotIn(forbidden, header)

    def test_no_secret_value_anywhere(self):
        blob = self.blob()
        for s in SECRET + ["PARTX"]:
            self.assertNotIn(s, blob)
        for word in FORBIDDEN_WORDS:
            self.assertNotIn(word, blob)

    def test_still_safe_after_a_second_run_with_new_receipts(self):
        text, xlsx, txt = self.report([("", [row("A", "P-1", 10, 10), row("B", "P-1", 10, 10), row("C", "P-1", 10, 5),
                                              row("D", "P-2", 5, 5, dd="2026-12-22")])], today=date(2026, 12, 23))
        self.assertIn("새입고", text)
        wb = load_workbook(xlsx)
        blob = text + "\n".join(str(c) for ws in wb for r in ws.iter_rows(values_only=True) for c in r if c is not None)
        for s in SECRET + ["PARTX"]:
            self.assertNotIn(s, blob)
        for word in FORBIDDEN_WORDS:
            self.assertNotIn(word, blob)

    def test_row_check_input_equals_kept_plus_excluded(self):
        # 8 data rows... sum row 1 + 중단 1 + kept 5
        self.assertIn("입력행수 7 = 반영 6 + 중단제외 0 + 합계행 1 (중단 포함 1행", self.text)
        self.assertEqual(len(self.xrows(self.xlsx)), 6)
        chk = {r[0]: r[1] for r in load_workbook(self.xlsx)[lr.CHECK_SHEET].iter_rows(min_row=2, values_only=True)}
        self.assertEqual((chk["입력행수"], chk["반영"], chk["중단제외"], chk["중단포함"], chk["합계행"]), (7, 6, 0, 1, 1))

    def test_values_in_xlsx(self):
        r = {rw[0]: rw for rw in self.xrows(self.xlsx)}
        self.assertEqual(r["C"][2:9], ("품명A", 10, 0, r["C"][5], r["C"][6], "미입고", 21))
        self.assertEqual(r["A"][7:9], ("입고완료", 0))
        self.assertEqual(r["B"][7], "분할입고(미완료)")
        self.assertEqual(r["E"][7], "확인필요")
        self.assertEqual((r["Z"][7], r["Z"][9]), ("미입고", "중단"))   # kept, normal status, marked in 비고


class ReceiptDate(Base):
    def test_tenth_column_is_receipt_date_text_for_every_kept_row(self):
        serial = (date(2026, 12, 21) - date(1899, 12, 30)).days
        rows = [row("A", order=5, deliv=5, dd="2026-12-20"),      # ISO text
                row("B", order=5, deliv=0, dd=""),                 # not received: blank
                row("C", order=5, deliv=5, dd=serial),             # Excel serial number
                row("D", order=5, deliv=5, dd="26.12.15"),         # 2-digit year
                row("E", order=5, deliv=5, dd="2026/12/9"),
                row("F", order=5, deliv=5, dd="2026-02-30"),       # impossible date
                row("G", order=5, deliv=5, dd="abc"),
                row("H", order=5, deliv=5, dd="20261207"),
                row("I", order=5, deliv=5, dd=" 2026-12-08 ")]
        _, xlsx, _ = self.report([("", rows)])
        ws = load_workbook(xlsx)[lr.SHEET]
        self.assertEqual(ws.cell(1, 11).value, "입고일(납품일)")
        self.assertEqual(len(lr.SAFE_COLUMNS), 11)
        r = {x[0]: x for x in ws.iter_rows(min_row=2, values_only=True)}
        self.assertEqual(len(r), 9)       # nothing dropped, 입고완료 rows included
        got = {k: (v[10] or "") for k, v in r.items()}
        self.assertEqual(got, {"A": "2026-12-20", "B": "", "C": "2026-12-21", "D": "2026-12-15", "E": "2026-12-09",
                               "F": "", "G": "", "H": "2026-12-07", "I": "2026-12-08"})
        self.assertIn("날짜오류", r["F"][9])    # row kept, flagged in 비고
        self.assertIn("날짜오류", r["G"][9])
        self.assertTrue(all(isinstance(v[10], (str, type(None))) for v in r.values()))

    def test_rows_sorted_by_project_then_po(self):
        rows = [row("B2", "P-2", 5, 5), row("A9", "P-2", 5, 0), row("Z1", "P-1", 5, 5), row("A1", "P-1", 5, 0), row("A1", "P-1", 5, 0, item="둘")]
        _, xlsx, _ = self.report([("", rows)])
        got = [(x[1], x[0]) for x in self.xrows(xlsx)]
        self.assertEqual(got, [("P-1", "A1"), ("P-1", "A1"), ("P-1", "Z1"), ("P-2", "A9"), ("P-2", "B2")])

    def test_new_receipt_line_shows_receipt_date_short(self):
        self.report([("", [row("A", "P-1", 10, 0, item="가")])])
        text, xlsx, _ = self.report([("", [row("A", "P-1", 10, 10, item="가", dd="2026-12-23")])],
                                    today=date(2026, 12, 23), now=datetime(2026, 12, 23, 12, 30))
        new_part = text.split("■ 미입고")[0]
        self.assertIn("가 | 발주 10 / 납품 10 | 납기 2026-12-10 | 새입고(입고완료) | 입고일 2026-12-23", new_part)
        self.assertEqual([r for r in self.xrows(xlsx)][0][10], "2026-12-23")

    def test_open_lines_in_text_have_no_receipt_date_and_stay_safe(self):
        text, xlsx, _ = self.report([("", [row("A", "P-1", 10, 4, dd="2026-12-20")])])
        self.assertNotIn("입고일", text.split("■ 미입고")[1])
        blob = text + "".join(str(c) for ws in load_workbook(xlsx) for r in ws.iter_rows(values_only=True) for c in r if c is not None)
        for w in FORBIDDEN_WORDS:
            self.assertNotIn(w, blob)
        for sec in SECRET + ["PARTX"]:
            self.assertNotIn(sec, blob)


class SuspendedIncluded(Base):
    def test_true_row_counted_listed_and_marked(self):
        rows = [row("A", "P-1", 10, 0, item="중단미입고", susp="TRUE"), row("A", "P-1", 10, 0, item="정상"),
                row("B", "P-1", 5, 5, item="중단완료", susp="TRUE"), row("C", "P-2", 5, 2, susp="true")]
        text, xlsx, _ = self.report([("", rows)])
        self.assertIn("요약: 미입고 2행", text)           # 중단 미입고 + 정상 미입고 both counted
        self.assertIn("입고완료 1(목록 생략)", text)      # 중단 + 입고완료 is counted as received, not listed
        self.assertIn("중단 3행 포함", text)
        self.assertIn("▸ A | 품목 2개 | 미입고 2 / 분할 0 | 가장 이른 납기 2026-12-10 | 지연 12일 | 중단 1", text)
        self.assertIn("▸ C | 품목 1개 | 미입고 0 / 분할 1(미납 합계 3) | 가장 이른 납기 2026-12-10 | 지연 12일 | 중단 1", text)
        self.assertIn("■ 프로젝트 P-1 — 발주 2건 · 미입고 2 · 분할입고 0 · 확인필요 0 · 입고완료 1행(생략) · 중단 1", text)
        self.assertNotIn("▸ B |", text)
        self.assertIn("입력행수 4 = 반영 4 + 중단제외 0 + 합계행 0 (중단 포함 3행", text)
        r = self.xrows(xlsx)
        self.assertEqual(len(r), 4)
        by = {(x[0], x[2]): x for x in r}
        self.assertEqual((by[("A", "중단미입고")][7], by[("A", "중단미입고")][9]), ("미입고", "중단"))
        self.assertEqual((by[("B", "중단완료")][7], by[("B", "중단완료")][9]), ("입고완료", "중단"))
        self.assertEqual(by[("A", "정상")][9] or "", "")

    def test_mixed_file_with_odd_values_accounts_exactly(self):
        rows = [sum_row(), row("A", susp="TRUE"), row("B", susp="FALSE"), row("C", susp=""), row("D", susp="1"), row("E", susp="이상"),
                row("F", susp="✔"), row("G", order="1,200개", susp="Y")]
        text, xlsx, _ = self.report([("", rows)])
        self.assertIn("입력행수 8 = 반영 7 + 중단제외 0 + 합계행 1 (중단 포함 4행", text)   # TRUE, 1, ✔, Y
        notes = {x[0]: x[9] or "" for x in self.xrows(xlsx)}
        for po in "ADFG":
            self.assertTrue(notes[po].startswith("중단"), po)
        self.assertEqual(notes["B"] + notes["C"], "")
        self.assertIn("중단 값 확인", notes["E"])
        text2, xlsx2, _ = self.report([("", rows)], exclude_suspended=True)
        self.assertIn("입력행수 8 = 반영 3 + 중단제외 4 + 합계행 1", text2)

    def test_still_safe(self):
        text, xlsx, txt = self.report([("", [row("A", susp="TRUE"), row("B", order=5, deliv=5, susp="TRUE", dd="2026-12-20")])])
        blob = text + "".join(str(c) for ws in load_workbook(xlsx) for r in ws.iter_rows(values_only=True) for c in r if c is not None)
        for w in FORBIDDEN_WORDS:
            self.assertNotIn(w, blob)
        for sec in SECRET + ["PARTX"]:
            self.assertNotIn(sec, blob)

    def test_state_keys_do_not_change_and_old_state_causes_no_false_new(self):
        # legacy state: written while 중단 rows were ignored, no suspended_included flag
        self.report([("", [row("A", "P-1", 10, 0, item="가")])], exclude_suspended=True)
        sp = self.state / ss.LAST
        d = json.loads(sp.read_text(encoding="utf-8"))
        del d["suspended_included"]
        sp.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
        before_keys = set(d["items"])
        rows = [row("A", "P-1", 10, 0, item="가"),
                row("S", "P-1", 5, 5, item="중단완료", susp="TRUE", dd="2026-12-22"),    # was invisible before -> not 새입고
                row("N", "P-1", 5, 5, item="일반신규", dd="2026-12-22")]                # normal first-seen delivery -> 새입고
        day = date(2026, 12, 23)
        text, _, _ = self.report([("", rows)], today=day, now=datetime(2026, 12, 23, 12, 30))
        part = text.split("■ 미입고")[0]
        self.assertIn("일반신규", part)
        self.assertNotIn("중단완료", part)
        ss.commit(self.state, "T", now=NOW)
        meta, items = ss.load_state(self.state)
        self.assertTrue(before_keys <= set(items))                 # old keys unchanged
        self.assertTrue(meta["suspended_included"])
        self.assertTrue(any(k.startswith("S|P-1|") for k in items))   # same key format as any row

    def test_suspended_line_transition_is_reported_like_any_row(self):
        self.report([("", [row("A", "P-1", 10, 0, item="가", susp="TRUE")])])
        text, _, _ = self.report([("", [row("A", "P-1", 10, 10, item="가", susp="TRUE", dd="2026-12-23")])],
                                 today=date(2026, 12, 23), now=datetime(2026, 12, 23, 12, 30))
        self.assertIn("★ 새입고 1행", text)
        self.assertIn("비고: 중단", text.split("■ 미입고")[0])

    def test_marking_a_known_row_suspended_is_not_new(self):
        self.report([("", [row("A", "P-1", 10, 10, item="가", dd="2026-12-20")])])
        text, _, _ = self.report([("", [row("A", "P-1", 10, 10, item="가", dd="2026-12-20", susp="TRUE")])],
                                 today=date(2026, 12, 23), now=datetime(2026, 12, 23, 12, 30))
        self.assertIn("★ 새입고: 없음", text)

    def test_cli_exclude_flag_and_manifest_field(self):
        f1 = self.make([row("A", "P-1", 10, 0, susp="TRUE"), row("B", "P-1", 10, 0)])
        man = self.tmp / "m.json"
        man.write_text(json.dumps({"items": [{"project": "", "xlsx": str(f1)}]}), encoding="utf-8")
        out = self.tmp / "o"
        a = ["--manifest", str(man), "--out-dir", str(out), "--state-dir", str(self.tmp / "s1"), "--today", "2026-12-22", "--stamp", "S"]
        import contextlib, io
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(lr.main(a), 0)
            self.assertEqual(len(self.xrows(out / "점심_입고현황_S.xlsx")), 2)
            self.assertEqual(lr.main(a + ["--exclude-suspended", "--state-dir", str(self.tmp / "s2")]), 0)
            self.assertEqual(len(self.xrows(out / "점심_입고현황_S.xlsx")), 1)
            man.write_text(json.dumps({"exclude_suspended": True, "items": [{"project": "", "xlsx": str(f1)}]}), encoding="utf-8")
            self.assertEqual(lr.main(a[:-4] + ["--state-dir", str(self.tmp / "s3"), "--stamp", "S"]), 0)
            self.assertEqual(len(self.xrows(out / "점심_입고현황_S.xlsx")), 1)


class Suspended(Base):
    def test_all_checkbox_forms_are_dropped_and_others_kept(self):
        yes = [True, "TRUE", "true", " True ", 1, 1.0, "1", "Y", "y", "YES", "✔", "✓", "☑", "체크", "V"]
        no = [False, "FALSE", "false", None, "", " ", 0, "0", "N", "아니오", "☐"]
        rows = [row(f"Y{i}", "P-1", 10, 0, susp=v) for i, v in enumerate(yes)] + \
               [row(f"N{i}", "P-1", 10, 0, susp=v) for i, v in enumerate(no)] + [row("Q", "P-1", 10, 0, susp="이상값")]
        text, xlsx, _ = self.report([("", rows)], exclude_suspended=True)
        kept = [r[0] for r in self.xrows(xlsx)]
        self.assertEqual(len(kept), len(no) + 1)
        self.assertFalse(any(p.startswith("Y") for p in kept))
        self.assertIn(f"입력행수 {len(yes) + len(no) + 1} = 반영 {len(no) + 1} + 중단제외 {len(yes)} + 합계행 0", text)
        q = [r for r in self.xrows(xlsx) if r[0] == "Q"][0]
        self.assertIn("중단 값 확인", q[9])   # unreadable value: kept and flagged, never silently dropped

    def test_suspended_not_in_any_count_or_list(self):
        text, _, _ = self.report([("", [row("OPEN", "P-1", 10, 0), row("STOP", "P-1", 10, 0, susp="TRUE", item="중단품")])],
                                 exclude_suspended=True)
        self.assertNotIn("STOP", text)
        self.assertIn("미입고 1행", text)
        self.assertIn("중단 건 제외", text)

    def test_receipt_status_drops_suspended_too(self):
        lines, _ = rs.load_lines(self.make([sum_row(), row("A"), row("B", susp="TRUE")]), exclude_suspended=True)
        self.assertEqual((len(lines), lines.suspended_rows, lines.sum_rows, lines.n_input), (1, [5], [3], 3))
        lines, _ = rs.load_lines(self.make([sum_row(), row("A"), row("B", susp="TRUE")]))
        self.assertEqual((len(lines), lines.suspended_rows, lines.suspended_included, lines.n_input), (2, [], [5], 3))
        self.assertTrue(lines[1].suspended and lines[1].notes[0] == "중단")


class Content(Base):
    def test_header_has_run_time_range_condition(self):
        text, _, _ = self.report([("", [row("A")])])
        self.assertIn("2026-12-22 12:30 실행", text)
        self.assertIn("발주일 2026-01-01 ~ 2026-12-22", text)
        self.assertIn("발주담당자 이학성", text)
        self.assertIn("프로젝트 전체", text)
        self.assertIn("중단 건 포함(표시)", text)
        t2, _, _ = self.report([("P-1", [row("A")]), ("P-2", [row("B", "P-2")])], projects=["P-1", "P-2"])
        self.assertIn("프로젝트 2개(P-1, P-2)", t2)

    def test_po_level_lines_no_item_lines(self):
        text, _, _ = self.report([("", [row("A", "P-1", 10, 10, item="완료품"), row("B", "P-1", 10, 3, item="부분품"),
                                         row("B", "P-1", 10, 0, item="누락품"), row("C", "P-1", 10, 0, item="오래품", po_date="2026-09-01"),
                                         row("D", "P-1", "x", 0, item="이상품")])])
        for name in ("완료품", "부분품", "누락품", "오래품"):
            self.assertNotIn(name, text)             # no per-item lines in the Slack text
        self.assertIn("D | P-1 | 이상품 | 발주수량 숫자아님 |", text)      # only 확인필요 lines are listed per item
        self.assertNotIn("A |", text)                # fully received PO: only counted
        self.assertIn("입고완료 1행(생략)", text)
        self.assertIn("▸ B | 품목 2개 | 미입고 1 / 분할 1(미납 합계 7) | 가장 이른 납기 2026-12-10 | 지연 12일", text)
        self.assertIn("▸ C | 품목 1개 | 미입고 1 / 분할 0 | 가장 이른 납기 2026-12-10 | 장기미입고 | 지연 12일", text)
        self.assertIn("▸ D | 품목 1개 | 미입고 0 / 분할 0 / 확인필요 1", text)
        self.assertIn("점심_입고현황_T.xlsx", text)  # points to the attachment

    def test_grouped_by_project_then_po(self):
        text, _, _ = self.report([("", [row("A2", "P-2", 5, 0), row("A1", "P-1", 5, 0), row("A1", "P-1", 5, 0, item="두번째")])])
        i1, i2 = text.index("■ 프로젝트 P-1"), text.index("■ 프로젝트 P-2")
        self.assertLess(i1, i2)
        self.assertIn("▸ A1 | 품목 2개 | 미입고 2 / 분할 0", text[i1:i2])
        self.assertIn("▸ A2 | 품목 1개", text[i2:])
        self.assertEqual(text.count("▸ A1"), 1)     # one line per 발주번호

    def test_long_unreceived_marked_after_60_days(self):
        rows = [row("OLD", po_date="2026-10-01", item="오래된"), row("EDGE", po_date="2026-10-23", item="경계"),
                row("NEW", po_date="2026-12-01", item="최근"), row("OLDDONE", po_date="2026-01-05", order=5, deliv=5, item="완료오래")]
        _, xlsx, _ = self.report([("", rows)])
        r = {x[0]: x for x in self.xrows(xlsx)}
        self.assertIn("장기미입고", r["OLD"][9])       # 82 days
        self.assertNotIn("장기미입고", r["EDGE"][9] or "")   # exactly 60 days
        self.assertNotIn("장기미입고", r["NEW"][9] or "")
        self.assertNotIn("장기미입고", r["OLDDONE"][9] or "")
        text, _, _ = self.report([("", rows)])
        self.assertIn("▸ OLD | 품목 1개 | 미입고 1 / 분할 0 | 가장 이른 납기 2026-12-10 | 장기미입고 | 지연 12일", text)
        self.assertNotIn("▸ EDGE | 품목 1개 | 미입고 1 / 분할 0 | 가장 이른 납기 2026-12-10 | 장기미입고", text)
        self.assertIn("장기미입고 1)", text)

    def test_empty_project_is_reported_not_silent(self):
        text, xlsx, _ = self.report([("P-9", []), ("P-1", [row()])], projects=["P-9", "P-1"])
        self.assertIn("프로젝트 P-9: 조회 결과 0행", text)
        self.assertEqual(len(self.xrows(xlsx)), 1)

    def test_rows_outside_the_query_conditions_stop_the_report(self):
        with self.assertRaisesRegex(ValueError, "요청한 프로젝트가 아닌 행이 1개"):
            self.report([("P-1", [row("A", "P-1"), row("B", "P-9")])], projects=["P-1"])
        for d in ("2025-12-31", "2026-12-23"):
            with self.assertRaisesRegex(ValueError, "밖인 행이 1개"):
                self.report([("", [row("A"), row("B", po_date=d)])])
        self.assertFalse(self.state.exists())            # nothing written: no pending, no baseline
        self.report([("", [row("A", po_date="2026-01-01"), row("B", po_date="2026-12-22"), row("C", po_date="")])])

    def test_odd_inputs_never_dropped(self):
        rows = [row("A", order="1,200개", deliv="1,200개"), row("B", order=0, deliv=0), row("C", order=10, deliv=""),
                row("D", order="", deliv=1), row("E", order=10, deliv="(3)"), row("F", order=10, deliv="abc"),
                row("G", due="2026-02-30"), row("H", due="26.12.15"), row("A", order="1,200개", deliv="1,200개"),
                row("I", order=-5, deliv=0), row("J", po_date="2026-13-40")]
        text, xlsx, _ = self.report([("", rows)])
        self.assertEqual(len(self.xrows(xlsx)), len(rows))
        self.assertIn(f"입력행수 {len(rows)} = 반영 {len(rows)}", text)
        notes = [r[9] or "" for r in self.xrows(xlsx)]
        self.assertTrue(any("날짜오류" in n for n in notes))   # item-level detail lives in the xlsx
        self.assertEqual(sum("중복의심" in n for n in notes), 2)

    def test_blank_rows_stated(self):
        text, _, _ = self.report([("", [row(), [None] * len(HEAD)])])
        self.assertIn("완全 빈 줄 1개".replace("全", "전"), text)

    def test_realistic_run_fits_one_message(self):
        # like the live run: 377 rows, 350 open in ~70 POs of ~5 items
        rows = [row(f"PO26{i // 5:04d}", f"PJT-{i // 25:02d}", 10, 0, item="품목" * 8) for i in range(350)] + \
               [row(f"DN{i}", "PJT-00", 5, 5) for i in range(27)]
        text, xlsx, txt = self.report([("", rows)])
        self.assertLess(len(text), 12000)
        self.assertLess(text.count("\n"), 120)
        self.assertEqual(len(list((self.tmp / "out").glob("*슬랙용*.txt"))), 1)
        self.assertEqual(len(self.xrows(xlsx)), 377)
        self.assertIn("요약: 미입고 350행", text)

    def test_long_text_is_split_by_project_into_numbered_files(self):
        rows = [row(f"P{i:04d}", f"PJT-{i % 7}", 10, 0, item="품") for i in range(900)]
        text, xlsx, txt = self.report([("", rows)])
        files = sorted((self.tmp / "out").glob("*슬랙용*.txt"))
        n = len(files)
        self.assertGreaterEqual(n, 2)
        self.assertEqual([f.name for f in files], sorted(f"점심_입고현황_T_슬랙용_{i}of{n}.txt" for i in range(1, n + 1)))
        bodies = [f.read_text(encoding="utf-8-sig") for f in files]
        for i, b in enumerate(bodies, 1):
            self.assertLess(len(b), lr.PART_LIMIT + 200)
            self.assertIn(f"({i}/{n})", b.splitlines()[0])
        joined = "\n".join(bodies)
        self.assertEqual(sum(joined.count(f"▸ P{i:04d} |") for i in range(900)), 900)      # every PO once
        for j in range(7):
            self.assertEqual(sum(f"■ 프로젝트 PJT-{j} —" in b for b in bodies), 1)          # split at project boundaries
        self.assertIn("검증: 입력행수 900", bodies[0])
        self.assertNotIn("검증:", "\n".join(bodies[1:]))
        self.assertEqual(len(self.xrows(xlsx)), 900)
        for w in FORBIDDEN_WORDS:
            self.assertNotIn(w, joined)

    def test_single_huge_project_is_split_between_lines(self):
        rows = [row(f"P{i:04d}", "ONE", 10, 0) for i in range(700)]
        self.report([("", rows)])
        files = sorted((self.tmp / "out").glob("*슬랙용*.txt"))
        self.assertGreaterEqual(len(files), 2)
        joined = "\n".join(f.read_text(encoding="utf-8-sig") for f in files)
        self.assertEqual(sum(joined.count(f"▸ P{i:04d} |") for i in range(700)), 700)
        for f in files:
            self.assertLess(len(f.read_text(encoding="utf-8-sig")), lr.PART_LIMIT + 200)

    def test_txt_is_utf8_with_symbols_and_console_is_ascii_safe(self):
        text, _, txt = self.report([("", [row("A"), row("B", "P-2")])])
        raw = txt.read_bytes()
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
        body = raw.decode("utf-8-sig")
        for sym in "■▸★":
            self.assertIn(sym, body)
        safe = lr.console_safe(text)
        for sym in "■▸★":
            self.assertNotIn(sym, safe)
        self.assertIn("# 프로젝트 P-1", safe)


class Cli(Base):
    def test_manifest_end_to_end_commit_and_bad_file(self):
        f1 = self.make([row("A", "P-1", 10, 0)])
        man = self.tmp / "m.json"
        man.write_text(json.dumps({"emp": "이학성", "from": "2026-01-01", "to": "2026-12-22", "projects": [],
                                   "items": [{"project": "", "xlsx": str(f1)}]}, ensure_ascii=False), encoding="utf-8-sig")
        out, st = self.tmp / "o", self.tmp / "st"
        args = ["--manifest", str(man), "--out-dir", str(out), "--state-dir", str(st), "--today", "2026-12-22", "--stamp", "S"]
        import contextlib, io
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            self.assertEqual(lr.main(args), 0)
        for sym in "■▸★":
            self.assertNotIn(sym, buf.getvalue())      # console output is ASCII-safe
        self.assertTrue((out / "점심_입고현황_S.xlsx").exists())
        self.assertTrue((out / "점심_입고현황_S_슬랙용.txt").exists())
        self.assertEqual(lr.main(args), 0)     # second run writes pending
        self.assertTrue((st / ss.PENDING).exists())
        commit = ["--commit-state", "--state-dir", str(st)]
        self.assertEqual(lr.main(commit), 2)                         # no stamp
        self.assertEqual(lr.main(commit + ["--stamp", "OLD"]), 2)    # stamp of another report
        self.assertTrue((st / ss.PENDING).exists())
        self.assertIn("--commit-state --stamp S", buf.getvalue())
        self.assertEqual(lr.main(commit + ["--stamp", "S"]), 0)
        self.assertFalse((st / ss.PENDING).exists())
        self.assertEqual(lr.main(commit + ["--stamp", "S"]), 0)      # asked twice: already committed, nothing to do
        self.assertEqual(lr.main(commit + ["--stamp", "X"]), 2)      # nothing left to promote
        bad = self.tmp / "bad.xlsx"
        bad.write_bytes(b"junk")
        man.write_text(json.dumps({"items": [{"project": "P-2", "xlsx": str(bad)}]}), encoding="utf-8")
        self.assertEqual(lr.main(["--manifest", str(man), "--out-dir", str(out), "--state-dir", str(st)]), 2)
        man.write_text(json.dumps({"items": []}), encoding="utf-8")
        self.assertEqual(lr.main(["--manifest", str(man), "--out-dir", str(out), "--state-dir", str(st)]), 2)


class ReviewReport(Base):
    """Regression tests for the independent review of 2026-12-22 (report text and xlsx)."""

    def compact(self, rows, head=HEAD, **kw):
        return lr.run_report([("", self.make(rows, head))], self.tmp / "out", TODAY, "이학성", stamp="T", now=NOW, **kw)

    # 7
    def test_check_section_lists_unjudged_rows_and_date_errors(self):
        text, _, _ = self.compact([row("CHK", order="#N/A", due="2026-01-01", item="이상"), row("BAD", due="2026-02-30"),
                                   row("ODD", due="미정"), row("OK"), row("DONE", deliv=10, due="미정")])
        sec = text.split("■ 확인필요(날짜오류 포함) 3건")[1].split("\n\n")[0]
        self.assertIn("CHK | P-1 | 이상 | 발주수량 숫자아님 | 납기 2026-01-01 (지연 355일)", sec)
        self.assertIn("BAD | P-1 | 품명A | 납품예정일 날짜오류 | 납기 -", sec)
        self.assertIn("ODD |", sec)
        self.assertNotIn("OK |", sec)
        self.assertNotIn("DONE |", sec)
        self.assertIn("확인필요 1(그 밖의 날짜오류 2)", text)

    def test_check_section_cap_and_absence(self):
        text, _, _ = self.compact([row(f"C{i:02d}", order="x") for i in range(23)])
        sec = text.split("■ 확인필요(날짜오류 포함) 23건")[1].split("\n\n")[0]
        self.assertEqual(sec.count("  - "), 20)
        self.assertIn("… 외 3건은 엑셀 참고", sec)
        self.assertNotIn("■ 확인필요", self.compact([row("A")])[0])

    def test_loose_due_formats_reach_the_overdue_list(self):
        text, _, _ = self.compact([row("A", due="12/15"), row("B", due="26.12.15."), row("C", due="2026. 12. 15")])
        for po in "ABC":
            self.assertIn(f"{po} | P-1 | 납기 2026-12-15 | 지연 7일", text)

    # 8
    def test_missing_columns_stop_or_warn(self):
        for col in rs.VITAL:
            head = ["납기일자" if h == col else h for h in HEAD]
            with self.assertRaisesRegex(ValueError, f"필요한 열이 없습니다: {col}"):
                self.compact([row("A")], head)
        text, _, _ = self.compact([row("A")])                    # HEAD has no 미납수량
        self.assertTrue(text.startswith("⚠ 엑셀에 없는 열: 미납수량"))
        text, _, _ = self.compact([rrow("A", 10, 0, 10)], HEAD_REST)
        self.assertTrue(text.startswith("[입고현황]"))

    # 11
    def test_raw_cell_text_never_reaches_text_or_xlsx_notes(self):
        leak = "ACME 9999"
        rows = [row("A", susp=f"단가 {leak}"), row("B", order=leak), row("C", deliv=leak), row("D", po_date=leak),
                row("E", due=leak), row("F", dd=leak), row("G", deliv=-98765.4321)]
        rows = [r + [leak if r[7] == "A" else None] for r in rows] + [rrow("H", 10, 5, 55555.1234)]
        for full in (False, True):
            text, xlsx, txt = self.compact(rows, HEAD_REST, full_list=full)
            notes = " ".join(str(r[9]) for r in self.xrows(xlsx))
            for bad in ("9999", "ACME", "단가", "98765", "55555"):
                self.assertNotIn(bad, text)
                self.assertNotIn(bad, notes)
        for want in ("중단 값 확인", "미납수량 숫자아님", "미납수량 불일치", "발주수량 숫자아님", "납품수량 음수", "납품일 날짜오류"):
            self.assertIn(want, notes)

    # 14
    def test_only_the_first_row_can_be_the_sum_row(self):
        text, xlsx, _ = self.compact([sum_row(), row("A"), sum_row()])
        self.assertIn("입력행수 3 = 반영 2 + 중단제외 0 + 합계행 1", text)
        self.assertIn("식별 칸이 모두 공란", text)
        self.assertIn("확인필요 1", text)

    # 16
    def test_item_name_starting_with_equals_stays_text(self):
        f = self.make([row("A", item="x")])
        wb = load_workbook(f)
        c = next(c for r in wb.active.iter_rows() for c in r if c.value == "x")
        c.value = "=1+1"
        c.data_type = "s"
        wb.save(f)
        _, xlsx, _ = lr.run_report([("", f)], self.tmp / "out", TODAY, stamp="T", now=NOW)
        cell = load_workbook(xlsx)[lr.SHEET].cell(2, 3)
        self.assertEqual((cell.value, cell.data_type), ("=1+1", "s"))
        rs.run(f, self.tmp / "o2", TODAY)
        ws = load_workbook(self.tmp / "o2" / f"{f.stem}_로컬전용_입고현황.xlsx")["품목상세"]
        self.assertFalse(any(c.data_type == "f" for r in ws.iter_rows() for c in r))


if __name__ == "__main__":
    unittest.main()
