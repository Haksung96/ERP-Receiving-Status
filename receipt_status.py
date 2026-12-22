"""Receipt-status parser for the K-System 프로젝트구매발주품목조회(S) Excel export.

Reads one xlsx, groups lines by 발주번호 + 프로젝트번호, classifies each line by comparing
납품수량 with 발주수량 and writes a Korean Slack-ready text plus an xlsx.
Local only: no network access. Every input data row ends up in the output (nothing is dropped);
rows that cannot be judged are labelled '확인필요'.

Usage:  py -3 receipt_status.py <input.xlsx> [--out-dir DIR] [--today YYYY-MM-DD]
"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

DONE, PARTIAL, NONE_, CHECK = "입고완료", "분할입고(미완료)", "미입고", "확인필요"
LEGACY_PARTIAL = "부분입고"     # old name of PARTIAL: state files written before the rename still carry it
QTY_TOL = 0.0001                # rounding tolerance for 발주수량 - 납품수량 = 미납수량 and "fully received"


def norm_status(s):
    """Status text as stored in an older state file -> current status constant."""
    return PARTIAL if s == LEGACY_PARTIAL else s


GROUP_NOKEY = "(발주번호없음)"
MAX_SLACK_LINES = 30

REQUIRED = ("발주번호", "발주수량", "납품수량")
COLUMNS = (
    "발주일", "납품예정일", "납품일", "입고진행상태", "발주번호", "프로젝트번호", "프로젝트",
    "구매거래처", "발주품번", "발주품명", "규격", "통화", "발주수량", "납품수량",
)

# Columns the report relies on. Without a VITAL one whole lists would silently be empty or wrong (the lunch report stops);
# without a CROSSCHECK one only a double check is lost (the text starts with a warning).
VITAL = ("발주일", "납품예정일", "납품일", "프로젝트번호", "발주품번", "발주품명", "중단")
CROSSCHECK = ("미납수량", "입고진행상태")

# K-System header names that differ from the names used here (first match wins).
ALIASES = {"규격": ("규격", "발주품규격")}
# Columns that identify a real data line. A row where all of these are empty but a quantity is filled
# is K-System's green sum row (합계 행) when it is the first row under the header: it is not a data line.
ID_COLUMNS = ("발주번호", "프로젝트번호", "프로젝트", "구매거래처", "발주품번", "발주품명", "발주일", "납품예정일",
              "납품일", "입고진행상태")

# 중단 (suspended order) checkbox as it can appear in the saved xlsx: text TRUE/FALSE (K-System export), real
# booleans, 1/0, Y/N or check symbols. Anything else is kept (never silently dropped) and flagged.
_SUSPENDED_YES = {"TRUE", "T", "1", "Y", "YES", "ON", "CHECKED", "체크", "체크됨", "예", "✔", "✓", "✅", "☑", "☒", "√", "V"}
_SUSPENDED_NO = {"", "FALSE", "F", "0", "N", "NO", "OFF", "UNCHECKED", "아니오", "아니요", "☐", "□", "-"}

_ERR_RE = re.compile(r"^#(N/A|REF!|VALUE!|DIV/0!|NAME\?|NULL!|NUM!)", re.I)


def parse_qty(value):
    """Return (number | None, problem). problem: '' ok, '공란' blank, '숫자아님' unreadable.

    Accepts 1200, '1,200', '1,200개', '(1,200)' (accounting negative), '-5', ' 3 ', '10 EA'. Anything that could be
    read in two ways ('1,2,3', '12 34', '1.200,5', '1e3', '12개3', '(-5)') is 숫자아님, never a guess.
    """
    if value is None:
        return None, "공란"
    if isinstance(value, bool):
        return None, "숫자아님"
    if isinstance(value, (int, float)):
        if value != value or value in (float("inf"), float("-inf")):
            return None, "숫자아님"
        return float(value), ""
    s = str(value).replace("\u00a0", " ").strip()
    if s in ("", "-"):
        return None, "공란"
    if _ERR_RE.match(s):
        return None, "숫자아님"
    paren = re.fullmatch(r"\(\s*([^()+-]*?)\s*\)", s)
    if paren:
        s = paren.group(1)
    m = re.fullmatch(r"([+-]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)\s*(?:[^\W\d_]+\.?)?", s)  # trailing unit: letters only
    if not m:
        return None, "숫자아님"
    num = float(m.group(2).replace(",", ""))
    return (-num if paren or m.group(1) == "-" else num), ""


def parse_due(value, po_date):
    """parse_date for 납품예정일, which may also be month/day only ('12/15'). The year is then the first one that puts it
    no earlier than 30 days before the 발주일. Returns (date | None, problem); problem '연도추정' = year was filled in."""
    d, bad = parse_date(value)
    m = re.fullmatch(r"(\d{1,2})\s*[-./]\s*(\d{1,2})\.?", value.strip()) if isinstance(value, str) else None
    if bad != "날짜오류" or not m or po_date is None:
        return d, bad
    for y in range(po_date.year - 1, po_date.year + 2):
        try:
            d = date(y, int(m.group(1)), int(m.group(2)))
        except ValueError:
            continue
        if d >= po_date - timedelta(days=30):
            return d, "연도추정"
    return None, "날짜오류"


def parse_date(value):
    """Return (date | None, problem). problem '' ok, '공란', '날짜오류'."""
    if value is None or (isinstance(value, str) and value.strip() in ("", "-")):
        return None, "공란"
    if isinstance(value, datetime):
        return value.date(), ""
    if isinstance(value, date):
        return value, ""
    if isinstance(value, bool):
        return None, "날짜오류"
    if isinstance(value, (int, float)):
        if 20000 <= value <= 80000:  # Excel serial (1954..2119)
            return (datetime(1899, 12, 30) + timedelta(days=float(value))).date(), ""
        return _date_from_digits(str(int(value))) if float(value).is_integer() else (None, "날짜오류")
    s = str(value).strip()
    m = re.fullmatch(r"(\d{2,4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})\.?", s)   # also '26.12.15.' and '2026. 12. 15'
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if len(m.group(1)) == 2:
            y += 2000
        elif len(m.group(1)) == 3:
            return None, "날짜오류"
        try:
            return date(y, mo, d), ""
        except ValueError:
            return None, "날짜오류"
    if re.fullmatch(r"\d{8}", s):
        return _date_from_digits(s)
    if re.fullmatch(r"\d{5}(\.\d+)?", s):
        return parse_date(float(s))
    return None, "날짜오류"


def _date_from_digits(s):
    if len(s) == 8:
        try:
            return date(int(s[:4]), int(s[4:6]), int(s[6:])), ""
        except ValueError:
            pass
    return None, "날짜오류"


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return re.sub(r"\s+", " ", str(v)).strip()


def _fmt_qty(n):
    if n is None:
        return ""
    return str(int(n)) if float(n).is_integer() else f"{n:g}"


class Lines(list):
    """list of Line; sum_rows / suspended_rows hold the source row numbers of rows that are not lines:
    K-System's green sum row and 중단 (suspended) orders. n_input = every non-blank data row of the sheet."""
    sum_rows: list
    suspended_rows: list      # dropped (only with exclude_suspended)
    suspended_included: list  # kept, flagged '중단'

    def __init__(self, *a):
        super().__init__(*a)
        self.sum_rows = []
        self.suspended_rows = []
        self.suspended_included = []
        self.missing = []   # VITAL / CROSSCHECK columns the sheet does not have

    @property
    def n_input(self):
        return len(self) + len(self.sum_rows) + len(self.suspended_rows)


@dataclass
class Line:
    row_no: int  # row number in the source sheet
    raw: dict
    po_no: str = ""
    pjt_no: str = ""
    order_qty: float | None = None
    deliv_qty: float | None = None
    rest_qty: float | None = None   # 미납수량 as given by K-System (None = column missing or blank)
    po_date: date | None = None
    due_date: date | None = None
    status: str = ""
    notes: list = field(default_factory=list)   # column name + kind of error only, never a cell value (goes to Slack)
    date_error: bool = False        # 발주일 / 납품예정일 is filled but unreadable
    suspended: bool = False

    @property
    def key(self):
        return (self.po_no or GROUP_NOKEY, self.pjt_no)


def find_header(rows):
    """Header row index in the first 30 rows: the one holding all REQUIRED names."""
    for i, row in enumerate(rows[:30]):
        names = {re.sub(r"\s+", "", str(c)) for c in row if c is not None}
        if all(r in names for r in REQUIRED):
            return i
    raise ValueError(
        "헤더 행을 찾지 못했습니다. '발주번호', '발주수량', '납품수량' 열이 있는 "
        "프로젝트구매발주품목조회(S) 엑셀이 맞는지 확인하세요."
    )


def load_lines(path, exclude_suspended=False):
    """Read the sheet. Returns (lines, blank_rows). Raises ValueError with a Korean message.
    중단 (suspended) rows are kept like every other row and carry the note '중단' (default); with
    exclude_suspended=True they are dropped and only counted in lines.suspended_rows."""
    from openpyxl import load_workbook

    path = Path(path)
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError(f"xlsx 파일만 읽습니다: {path.name} (엑셀에서 xlsx로 다시 저장하세요)")
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
    except Exception as e:  # corrupt / not a zip
        raise ValueError(f"엑셀 파일을 열지 못했습니다: {path.name} ({e})") from e
    try:
        ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    except Exception as e:  # e.g. K-System's own temp file has cell refs without row numbers (r="A")
        raise ValueError(
            f"엑셀 파일 내용을 읽지 못했습니다: {path.name} ({e}). K-System이 직접 만든 임시 파일이면 엑셀에서 연 뒤 "
            "xlsx로 다시 저장한 파일을 쓰세요(export_po_items.ps1이 이 저장을 자동으로 합니다)"
        ) from e
    finally:
        wb.close()
    h = find_header(rows)
    names = [re.sub(r"\s+", "", str(c)) if c is not None else "" for c in rows[h]]
    idx = {}
    for j, n in enumerate(names):
        if n and n not in idx:
            idx[n] = j
    lines, blank = Lines(), 0
    lines.missing = [c for c in VITAL + CROSSCHECK if c not in idx]
    first = True
    for i, row in enumerate(rows[h + 1:], start=h + 2):
        if all(c is None or (isinstance(c, str) and c.strip() == "") for c in row):
            blank += 1
            continue
        raw = {c: _pick(row, idx, c) for c in COLUMNS}
        raw["미납수량"] = _pick(row, idx, "미납수량")   # optional column
        if _is_sum_row(raw) and first:
            lines.sum_rows.append(i)
            first = False
            continue
        first = False
        susp_raw = row[idx["중단"]] if "중단" in idx and idx["중단"] < len(row) else None
        susp = is_suspended(susp_raw)
        if susp is True and exclude_suspended:
            lines.suspended_rows.append(i)
            continue
        ln = classify(Line(row_no=i, raw=raw))
        if susp is True:
            ln.suspended = True
            ln.notes.insert(0, "중단")
            lines.suspended_included.append(i)
        if susp is None:
            ln.notes.append("중단 값 확인")
        lines.append(ln)
    mark_duplicates(lines)
    return lines, blank


def _pick(row, idx, col):
    for name in ALIASES.get(col, (col,)):
        if name in idx and idx[name] < len(row):
            return row[idx[name]]
    return None


def is_suspended(value):
    """True = 중단 checked, False = not checked, None = unreadable (caller keeps the row and flags it)."""
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        if value == 1:
            return True
        return False if value == 0 else None
    t = unicodedata.normalize("NFKC", str(value)).strip().upper()
    if t in _SUSPENDED_YES:
        return True
    if t in _SUSPENDED_NO:
        return False
    return None


def _is_sum_row(raw):
    """True for the K-System sum row: no identifying text at all, only numbers (e.g. 발주수량 합계)."""
    if any(_text(raw[c]) for c in ID_COLUMNS):
        return False
    return any(not isinstance(raw[c], bool) and isinstance(raw[c], (int, float)) for c in ("발주수량", "납품수량"))


def classify(ln: Line) -> Line:
    r = ln.raw
    ln.po_no, ln.pjt_no = _text(r["발주번호"]), _text(r["프로젝트번호"])
    if not ln.po_no:
        ln.notes.append("발주번호 공란")
    ln.order_qty, op = parse_qty(r["발주수량"])
    ln.deliv_qty, dp = parse_qty(r["납품수량"])
    ln.po_date, pd_ = parse_date(r["발주일"])
    ln.due_date, dd = parse_due(r["납품예정일"], ln.po_date)
    if pd_ == "날짜오류":
        ln.notes.append("발주일 날짜오류")
    if dd == "날짜오류":
        ln.notes.append("납품예정일 날짜오류")
    elif dd == "연도추정":
        ln.notes.append("납품예정일 연도 없음(발주일 기준으로 추정)")
    ln.date_error = "날짜오류" in (pd_, dd)
    if parse_date(r["납품일"])[1] == "날짜오류":
        ln.notes.append("납품일 날짜오류")

    def check(note):
        ln.status = CHECK
        ln.notes.append(note)

    if _is_sum_row(r):              # a second sum-like row, or one that is not right under the header
        check("발주번호·품명 등 식별 칸이 모두 공란")
    if op:
        check(f"발주수량 {op}")
    elif ln.order_qty <= 0:
        check("발주수량 0 이하")
    if dp == "숫자아님":
        check("납품수량 숫자아님")
    elif dp == "공란":
        ln.deliv_qty = 0.0
        ln.notes.append("납품수량 공란 → 0으로 봄")
    elif ln.deliv_qty < 0:
        check("납품수량 음수")
    if ln.status != CHECK:
        calc = ln.order_qty - ln.deliv_qty                      # 미납수량 by arithmetic (negative = over-received)
        rest, rp = parse_qty(r.get("미납수량"))
        if rp == "숫자아님":
            check("미납수량 숫자아님")
        elif rp == "":
            ln.rest_qty = rest
            if abs(rest - calc) > QTY_TOL:                      # never guess which of the two columns is right
                check("미납수량 불일치(발주수량-납품수량과 다름)")
    if not ln.status:
        if abs(ln.deliv_qty) <= QTY_TOL:
            ln.status = NONE_
        elif calc > QTY_TOL:                                    # 0 < 납품 < 발주, 미납 > 0: split receipt
            ln.status = PARTIAL
        else:
            ln.status = DONE
            if -calc > QTY_TOL:
                ln.notes.append("초과입고")
    # K-System's own 입고진행상태 column is only a cross-check; quantities decide.
    k = _text(r["입고진행상태"])
    if ln.status != CHECK and k in (DONE, NONE_) and k != ln.status:
        ln.notes.append(f"화면 입고진행상태 '{k}'와 수량 판정 '{ln.status}'이 다름")
    return ln


def mark_duplicates(lines):
    seen = {}
    for ln in lines:
        sig = tuple(_text(ln.raw[c]) for c in COLUMNS)
        seen.setdefault(sig, []).append(ln)
    for group in seen.values():
        if len(group) > 1:
            for ln in group:
                ln.notes.append(f"중복의심(같은 행 {len(group)}개)")


def group_lines(lines):
    groups = OrderedDict()
    for ln in lines:
        groups.setdefault(ln.key, []).append(ln)
    return groups


def group_status(items):
    st = {i.status for i in items}
    if CHECK in st:
        return CHECK
    if st == {DONE}:
        return DONE
    if st == {NONE_}:
        return NONE_
    return PARTIAL


def summarize(lines, today):
    """Return dict with group rows and counters. Raises AssertionError if rows are lost."""
    groups = group_lines(lines)
    rows = []
    for (po, pjt), items in groups.items():
        dues = [i.due_date for i in items if i.due_date and i.status != DONE]
        due = min(dues) if dues else None
        st = group_status(items)
        overdue = (today - due).days if (due and st != DONE and due < today) else 0
        rows.append({
            "발주번호": po, "프로젝트번호": pjt,
            "프로젝트": next((_text(i.raw["프로젝트"]) for i in items if _text(i.raw["프로젝트"])), ""),
            "구매거래처": next((_text(i.raw["구매거래처"]) for i in items if _text(i.raw["구매거래처"])), ""),
            "상태": st, "품목수": len(items),
            "입고완료": sum(i.status == DONE for i in items),
            "분할입고": sum(i.status == PARTIAL for i in items),
            "미입고": sum(i.status == NONE_ for i in items),
            "확인필요": sum(i.status == CHECK for i in items),
            "가장빠른미입고납기": due, "지연일": overdue,
            "비고": "; ".join(sorted({n for i in items for n in i.notes})),
        })
    n_in = len(lines)
    n_out = sum(r["품목수"] for r in rows)
    assert n_in == n_out, f"행 수 불일치: 입력 {n_in} / 출력 {n_out}"
    counts = {s: sum(r["상태"] == s for r in rows) for s in (DONE, PARTIAL, NONE_, CHECK)}
    return {"rows": rows, "counts": counts, "n_lines": n_in}


def slack_text(lines, summary, today, blank_rows=0):
    """Text that may be pasted to Slack: never 구매거래처, 단가 or 금액 (those stay in the local-only xlsx)."""
    sums = len(getattr(lines, "sum_rows", ()))
    susp = len(getattr(lines, "suspended_rows", ()))
    susp_in = len(getattr(lines, "suspended_included", ()))
    rows, c = summary["rows"], summary["counts"]
    pdates = [l.po_date for l in lines if l.po_date]
    span = f" (발주일 {min(pdates)} ~ {max(pdates)})" if pdates else ""
    out = [
        f"[입고현황] {today} 기준{span}",
        f"발주 {len(rows)}건 / 품목 {summary['n_lines']}행: 입고완료 {c[DONE]} · 분할입고 {c[PARTIAL]} · "
        f"미입고 {c[NONE_]} · 확인필요 {c[CHECK]}",
    ]

    def block(title, status, fmt):
        sel = [r for r in rows if r["상태"] == status]
        if not sel:
            return
        sel.sort(key=lambda r: (-r["지연일"], r["발주번호"]))
        out.append("")
        out.append(f"■ {title} {len(sel)}건")
        for r in sel[:MAX_SLACK_LINES]:
            out.append(fmt(r))
        if len(sel) > MAX_SLACK_LINES:
            out.append(f"… 외 {len(sel) - MAX_SLACK_LINES}건은 PC의 로컬전용 엑셀 참고")

    def late(r):
        return f" ⚠ {r['지연일']}일 지연" if r["지연일"] else ""

    def due(r):
        return f" 납기 {r['가장빠른미입고납기']}" if r["가장빠른미입고납기"] else ""

    base = lambda r: f"- {r['발주번호']} / {r['프로젝트번호'] or '-'}"
    block("미입고", NONE_, lambda r: f"{base(r)} / {r['미입고']}품목{due(r)}{late(r)}")
    block("분할입고", PARTIAL, lambda r: f"{base(r)} / 완료 {r['입고완료']}·분할 {r['분할입고']}·미입고 {r['미입고']}품목{due(r)}{late(r)}")
    block("확인필요", CHECK, lambda r: f"{base(r)} / {r['비고'] or '값 확인'}")
    out.append("")
    out.append(f"검증: 입력 {summary['n_lines']}행 = 출력 {summary['n_lines']}행"
               + (f" (완전 빈 줄 {blank_rows}개는 데이터가 없어 제외)" if blank_rows else "")
               + (f" (K-System 합계 행 {sums}개는 품목이 아니라 제외)" if sums else "")
               + (f" (중단 {susp_in}행 포함, 비고에 '중단' 표시)" if susp_in else "")
               + (f" (중단 {susp}행은 무시하고 제외: 입력 {summary['n_lines'] + sums + susp}행 = 반영 {summary['n_lines']} + 중단 {susp} + 합계 {sums})" if susp else ""))
    return "\n".join(out) + "\n"


def formulas_to_text(ws):
    """Text from K-System that starts with '=' must stay text, not become a formula in the output workbook."""
    for r in ws.iter_rows():
        for c in r:
            if c.data_type == "f":
                c.data_type = "s"


def write_xlsx(path, lines, summary, today):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "발주별요약"
    head = ["발주번호", "프로젝트번호", "프로젝트", "구매거래처", "상태", "품목수", "입고완료", "분할입고",
            "미입고", "확인필요", "가장빠른미입고납기", "지연일", "비고"]
    ws.append(head)
    for r in summary["rows"]:
        ws.append([r[h] for h in head])
    ws2 = wb.create_sheet("품목상세")
    head2 = ["원본행", "발주번호", "프로젝트번호", "판정"] + [c for c in COLUMNS if c not in ("발주번호", "프로젝트번호")] + ["비고"]
    ws2.append(head2)
    for ln in lines:
        vals = [ln.row_no, ln.po_no, ln.pjt_no, ln.status]
        for c in COLUMNS:
            if c in ("발주번호", "프로젝트번호"):
                continue
            v = ln.raw[c]
            vals.append(v if isinstance(v, (int, float, datetime, date)) or v is None else _text(v))
        vals.append("; ".join(ln.notes))
        ws2.append(vals)
    ws3 = wb.create_sheet("점검")
    ws3.append(["항목", "값"])
    c = summary["counts"]
    for k, v in (("기준일", str(today)), ("입력 데이터 행", summary["n_lines"]),
                 ("제외한 중단 행 수", len(getattr(lines, "suspended_rows", ()))),
                 ("포함한 중단 행 수", len(getattr(lines, "suspended_included", ()))),
                 ("제외한 합계 행(원본 행번호)", ", ".join(map(str, getattr(lines, "sum_rows", ()))) or "없음"),
                 ("출력 품목상세 행", len(lines)), ("발주(발주번호+프로젝트번호) 수", len(summary["rows"])),
                 *[(f"{s} 발주 수", c[s]) for s in (DONE, PARTIAL, NONE_, CHECK)]):
        ws3.append([k, v])
    for sheet in (ws, ws2, ws3):
        formulas_to_text(sheet)
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        sheet.freeze_panes = "A2"
        for j, col in enumerate(sheet.columns, start=1):
            w = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            sheet.column_dimensions[get_column_letter(j)].width = min(max(w + 2, 8), 40)
    wb.save(path)


def run(path, out_dir, today, exclude_suspended=False):
    lines, blank = load_lines(path, exclude_suspended)
    summary = summarize(lines, today)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = Path(path).stem
    xlsx = out_dir / f"{stem}_로컬전용_입고현황.xlsx"      # has 구매거래처: never for Slack
    txt = out_dir / f"{stem}_슬랙용.txt"
    write_xlsx(xlsx, lines, summary, today)
    text = slack_text(lines, summary, today, blank)
    if lines.missing:
        text = f"⚠ 엑셀에 없는 열: {', '.join(lines.missing)} (K-System 열 이름이 바뀌었는지 확인하세요)\n" + text
    txt.write_text(text, encoding="utf-8")
    return text, xlsx, txt


def main(argv=None):
    ap = argparse.ArgumentParser(description="발주품목조회 엑셀 → 입고현황 요약")
    ap.add_argument("input", nargs="?", help="K-System에서 내려받은 xlsx")
    ap.add_argument("--out-dir", default=str(Path(__file__).resolve().parent / "출력"))
    ap.add_argument("--today", default="", help="기준일 YYYY-MM-DD (기본: 오늘)")
    ap.add_argument("--exclude-suspended", action="store_true", help="중단 건을 빼고 계산(기본: 포함하고 비고에 중단 표시)")
    ap.add_argument("--state-dir", default=str(Path(__file__).resolve().parent / "state"))
    ap.add_argument("--commit-state", action="store_true",
                    help="Slack 게시가 성공한 뒤에만: state\\pending_state.json을 last_state.json으로 확정 (입력 파일 불필요)")
    ap.add_argument("--stamp", default="", help="--commit-state와 함께: 게시한 보고서의 stamp")
    ap.add_argument("--force", action="store_true", help="--commit-state와 함께: 36시간이 지난 상태도 확정")
    a = ap.parse_args(argv)
    if a.commit_state:
        import state_store
        try:
            msg = state_store.commit(a.state_dir, a.stamp, a.force)
        except ValueError as e:
            print(f"[오류] {e}", file=sys.stderr)
            return 2
        sys.stdout.reconfigure(encoding="utf-8")
        print(msg)
        return 0
    if not a.input:
        ap.error("입력 xlsx 파일이 필요합니다 (또는 --commit-state)")
    today = date.today()
    if a.today:
        today, bad = parse_date(a.today)
        if bad:
            ap.error("--today는 YYYY-MM-DD 형식이어야 합니다")
    try:
        text, xlsx, txt = run(a.input, a.out_dir, today, a.exclude_suspended)
    except ValueError as e:
        print(f"[오류] {e}", file=sys.stderr)
        return 2
    sys.stdout.reconfigure(encoding="utf-8")
    print(text)
    print(f"로컬전용 엑셀(거래처 포함, Slack 금지): {xlsx}\n슬랙용 글: {txt}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
