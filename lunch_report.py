"""Lunch-time report: merges the K-System exports into one Slack-safe text + xlsx.

Slack-safe means the xlsx and the text contain ONLY these facts per line:
발주번호, 프로젝트번호, 품명, 수량(발주/납품), 납기, 입고상태, 지연일, 비고, 입고일(납품일).
단가, 금액, 거래처, 규격, 품번, 프로젝트명 and every other column are never written.

Report content: one line per 발주번호 with open items (any age; 장기미입고 = 발주일 older than 60 days; per-item
detail only in the attached xlsx) plus the item lines that were NEWLY received since the last committed run (state\\last_state.json). Ordinary
already-received lines are only counted. 중단 (suspended) orders are INCLUDED like any other row (marked '중단' in
비고 and as a '중단 N' marker in the text); --full-list (manifest "full_list": true) restores the per-PO list; --exclude-suspended (manifest "exclude_suspended": true) drops them again.
Row check: 입력행수 = 반영 + 중단제외(기본 0) + 합계행 (completely blank sheet rows are not data and are stated apart).
Local only: no network access.

Usage:  py -3 lunch_report.py --manifest manifest.json [--out-dir DIR] [--state-dir DIR] [--today YYYY-MM-DD]
        py -3 lunch_report.py --commit-state --stamp STAMP [--force] [--state-dir DIR]   (only after the Slack post of
        that very report succeeded; STAMP = the one in 점심_입고현황_<STAMP>.xlsx and in the webhook JSON)
manifest.json: {"emp": "이학성", "from": "2026-01-01", "to": "2026-12-22", "projects": [],
                "items": [{"project": "", "xlsx": "path\\to\\export.xlsx"}, ...]}   (project "" = all projects)
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import date, datetime
from pathlib import Path

import receipt_status as rs
import state_store as ss

RECEIPT_COL = "입고일(납품일)"   # 납품일 = actual receipt date; blank while not received
SAFE_COLUMNS = ("발주번호", "프로젝트번호", "품명", "발주수량", "납품수량", "미납수량", "납기", "입고상태", "지연일", "비고", RECEIPT_COL)
SHEET, CHECK_SHEET = "입고현황", "점검"
CAP_NEW, CAP_NEW_PO, CAP_URGENT, CAP_LONG, CAP_PROJECTS = 30, 30, 30, 20, 60
CAP_CHECK = 20            # lines per section in the compact text
DUE_SOON_DAYS = 7         # 납기 임박: due within this many days (D-N)
LONG_DAYS = 60            # 발주일 older than this and still not received -> 장기미입고
SPLIT_OVER = 35000        # whole text longer than this -> numbered parts (Slack limit is about 40,000)
PART_LIMIT = 30000        # each part stays under this many characters
LABEL = {rs.NONE_: "미입고", rs.PARTIAL: "분할입고(미완료)", rs.CHECK: "확인필요", rs.DONE: "입고완료"}
EMPTY_BASELINE = "※ 조회 결과가 0행이라 기준선을 저장하지 않았습니다. 조회조건을 확인하세요."
NO_PJT = "(프로젝트번호 없음)"


def line_delay(ln, today):
    if ln.due_date and ln.status != rs.DONE and ln.due_date < today:
        return (today - ln.due_date).days
    return 0


def is_long_unreceived(ln, today):
    return ln.status in (rs.NONE_, rs.PARTIAL) and ln.po_date is not None and (today - ln.po_date).days > LONG_DAYS


def _qty(n):
    return rs._fmt_qty(n) if n is not None else "?"


def load_items(items, exclude_suspended=False):
    """items: [(project, xlsx path)] -> [(project, lines, blank_rows)]. Raises ValueError (Korean message)."""
    out = []
    for project, path in items:
        try:
            lines, blank = rs.load_lines(path, exclude_suspended)
        except ValueError as e:
            raise ValueError(f"프로젝트 {project or '전체'}: {e}") from e
        out.append((project, lines, blank))
    return out


def rest_qty(ln):
    """미납수량: the K-System column when it is there, else 발주수량 - 납품수량 (None when a quantity is unreadable)."""
    if ln.rest_qty is not None:
        return ln.rest_qty
    if ln.order_qty is None or ln.deliv_qty is None:
        return None
    return round(ln.order_qty - ln.deliv_qty, 6)


def _split_info(items):
    """(number of 분할입고 items, their 미납 total) for lines of one PO / project."""
    sp = [ln for ln in items if ln.status == rs.PARTIAL]
    return len(sp), sum(rest_qty(ln) or 0 for ln in sp)


def status_label(ln, new_reason):
    if new_reason:
        return "새입고(입고완료)" if ln.status == rs.DONE else "새입고(분할입고)"
    return LABEL[ln.status]


def line_note(ln, today):
    notes = list(ln.notes)
    if is_long_unreceived(ln, today):
        notes.append("장기미입고")
    return "; ".join(notes)


def receipt_date(ln):
    """납품일 as 'YYYY-MM-DD' text, '' when blank or unreadable (a bad value is already flagged in ln.notes)."""
    d, _bad = rs.parse_date(ln.raw["납품일"])
    return d.isoformat() if d else ""


def needs_check(ln):
    """Line for the 확인필요 section: quantities that cannot be judged, or an open line with an unreadable date / 중단 value."""
    return ln.status == rs.CHECK or (ln.status != rs.DONE and (ln.date_error or "중단 값 확인" in ln.notes))


def _check_section(lines, today):
    ent = []
    for ln in sorted((x for x in lines if needs_check(x)),
                     key=lambda x: (-line_delay(x, today), x.pjt_no, x.po_no)):
        late = line_delay(ln, today)
        ent.append(f"  - {ln.po_no or rs.GROUP_NOKEY} | {ln.pjt_no or '-'} | {rs._text(ln.raw['발주품명']) or '(품명없음)'} | "
                   f"{'; '.join(n for n in ln.notes if n != '중단') or '값 확인'} | "
                   + (f"납기 {ln.due_date}" + (f" (지연 {late}일)" if late else "") if ln.due_date else "납기 -"))
    return _capped("■ 확인필요(날짜오류 포함)", ent, CAP_CHECK)


def _date_error_mark(lines):
    n = sum(1 for ln in lines if ln.status not in (rs.DONE, rs.CHECK) and ln.date_error)
    return f"(그 밖의 날짜오류 {n})" if n else ""


def check_query(lines, projects, date_from, date_to):
    """The export must be the answer to THIS query. A condition K-System did not take shows up as rows outside it."""
    wanted = set(projects)
    n = sum(1 for ln in lines if wanted and ln.pjt_no not in wanted)
    if n:
        raise ValueError(f"조회 결과가 조건과 다릅니다: 요청한 프로젝트가 아닌 행이 {n}개 있습니다. 조회조건이 화면에 반영되지 않은 것으로 보고 멈춥니다")
    n = sum(1 for ln in lines if ln.po_date and ((date_from and ln.po_date.isoformat() < date_from)
                                                 or (date_to and ln.po_date.isoformat() > date_to)))
    if n:
        raise ValueError(f"조회 결과가 조건과 다릅니다: 발주일이 {date_from or '-'} ~ {date_to or '-'} 밖인 행이 {n}개 있습니다. "
                         "조회조건이 화면에 반영되지 않은 것으로 보고 멈춥니다")


def build_rows(lines, keys, new, today):
    """Slack-safe xlsx rows: every kept row, sorted by 프로젝트번호, 발주번호 (input order inside a PO)."""
    rows = [[ln.po_no or rs.GROUP_NOKEY, ln.pjt_no, rs._text(ln.raw["발주품명"]), ln.order_qty, ln.deliv_qty,
             rest_qty(ln), ln.due_date, status_label(ln, new.get(k)), line_delay(ln, today), line_note(ln, today), receipt_date(ln)]
            for k, ln in zip(keys, lines)]
    rows.sort(key=lambda r: (r[1] or "", r[0] or ""))   # stable
    return rows


def _line_text(ln, new_reason, today):
    late = line_delay(ln, today)
    parts = [rs._text(ln.raw["발주품명"]) or "(품명없음)", f"발주 {_qty(ln.order_qty)} / 납품 {_qty(ln.deliv_qty)}" + (f" / 미납 {_qty(rest_qty(ln))}" if ln.status == rs.PARTIAL else ""),
             f"납기 {ln.due_date}" if ln.due_date else "납기 -", status_label(ln, new_reason)]
    if late:
        parts.append(f"{late}일 지연")
    note = line_note(ln, today)
    if note:
        parts.append("비고: " + note)
    rd = receipt_date(ln) if new_reason else ""
    if rd:
        parts.append(f"입고일 {rd}")
    return "      · " + " | ".join(parts)


def _group(entries):
    """entries: [(key, line)] -> {project: {po: [(key, line)]}} (insertion order = input order)."""
    out = {}
    for k, ln in entries:
        out.setdefault(ln.pjt_no or NO_PJT, {}).setdefault(ln.po_no or rs.GROUP_NOKEY, []).append((k, ln))
    return out


def _po_order(pos, today):
    return sorted(pos, key=lambda po: (-max(line_delay(ln, today) for _k, ln in pos[po]), po))


def counts(lines, new, today):
    c = {"미입고": 0, "분할입고": 0, "확인필요": 0, "입고완료": 0, "장기미입고": 0, "새입고": 0, "중단포함": 0}
    keys = ss.line_keys(lines)
    for k, ln in zip(keys, lines):
        c["분할입고" if ln.status == rs.PARTIAL else LABEL[ln.status]] += 1
        c["장기미입고"] += is_long_unreceived(ln, today)
        c["새입고"] += k in new
        c["중단포함"] += bool(getattr(ln, "suspended", False))
    return c


def _po_line(po, pos, today):
    """One Slack line for a 발주번호: item counts, earliest due date, 장기미입고 flag, delay. No per-item detail."""
    lines = [ln for _k, ln in pos]
    open_ = [ln for ln in lines if ln.status != rs.DONE]
    n = {s: sum(1 for ln in open_ if ln.status == s) for s in (rs.NONE_, rs.PARTIAL, rs.CHECK)}
    n_sp, rest_sum = _split_info(open_)
    state = (f"미입고 {n[rs.NONE_]} / 분할 {n[rs.PARTIAL]}" + (f"(미납 합계 {_qty(rest_sum)})" if n_sp else "")
             + (f" / 확인필요 {n[rs.CHECK]}" if n[rs.CHECK] else ""))
    dues = [ln.due_date for ln in open_ if ln.due_date]
    due = min(dues) if dues else None
    parts = [po, f"품목 {len(lines)}개", state, f"가장 이른 납기 {due}" if due else "납기 없음"]
    if any(is_long_unreceived(ln, today) for ln in open_):
        parts.append("장기미입고")
    late = max((line_delay(ln, today) for ln in open_), default=0)
    if late:
        parts.append(f"지연 {late}일")
    n_susp = sum(1 for ln in open_ if getattr(ln, "suspended", False))
    if n_susp:
        parts.append(f"중단 {n_susp}")
    return "    ▸ " + " | ".join(parts)


def split_parts(head, units, limit):
    """Pack units (lists of lines, kept together when they fit) into parts under `limit` chars.
    Returns [[lines]]; the first part starts with `head`."""
    size = lambda ls: sum(len(x) + 1 for x in ls)
    parts, cur = [], list(head)
    for unit in units:
        if size(cur) + size(unit) <= limit:
            cur += unit
        elif size(unit) <= limit:
            parts.append(cur)
            cur = list(unit)
        else:                                  # one unit longer than a part: break between lines
            for line in unit:
                if size(cur) + len(line) + 1 > limit:
                    parts.append(cur)
                    cur = []
                cur.append(line)
    if cur:
        parts.append(cur)
    return parts


def _full_units(lines, keys, new, meta, today):
    """--full-list: the per-PO list (every 미입고/분할입고/확인필요 PO, grouped by project). Returns (head, units)."""
    c = counts(lines, new, today)
    proj_txt = f"{len(meta['projects'])}개({', '.join(meta['projects'])})" if meta["projects"] else "전체"
    head = [f"[입고현황] {meta['run_at']:%Y-%m-%d %H:%M} 실행 (기준일 {today})",
            f"조회: 발주일 {meta['date_from'] or '-'} ~ {meta['date_to'] or '-'} · 발주담당자 {meta['emp'] or '전체'} · "
            f"프로젝트 {proj_txt} · " + ("중단 건 제외" if meta["exclude_suspended"] else "중단 건 포함(표시)"),
            f"요약: 미입고 {c['미입고']}행(장기미입고 {c['장기미입고']}) / 분할입고 {c['분할입고']} · 확인필요 {c['확인필요']} · "
            f"새입고 {c['새입고']} · 입고완료 {c['입고완료']}(목록 생략)"
            + (f" · 중단 {c['중단포함']}행 포함" if c["중단포함"] else "")]
    if meta["restored"]:
        head.append(f"※ 상태 파일이 없어 백업({meta['restored']})과 비교했습니다.")
    if meta["baseline"] is True:
        head.append(EMPTY_BASELINE if not lines else f"※ 기준선 저장: 처음 실행이라 입고완료 {c['입고완료']}행을 이미 처리된 건으로 저장했고 새입고는 알리지 않습니다. "
                    "다음 실행부터 달라진 입고를 알립니다.")
    elif meta["prev_run"]:
        head.append(f"새입고 기준: {meta['prev_run']} 확정 상태와 비교")
    if meta.get("gone"):
        head.append(f"※ 지난 상태에 있던 {meta['gone']}행이 이번 조회에는 없습니다(조회 범위·중단·삭제 때문일 수 있음).")
    head.append(f"검증: 입력행수 {meta['n_input']} = 반영 {len(lines)} + 중단제외 {meta['susp']} + 합계행 {meta['sums']}"
                + (f" (중단 포함 {meta['susp_in']}행, 비고·목록에 '중단' 표시)" if meta["susp_in"] else "")
                + (f" (완전 빈 줄 {meta['blank']}개는 데이터가 없어 별도)" if meta["blank"] else ""))
    if meta.get("xlsx_name"):
        head.append(f"품목별 상세는 첨부 엑셀 {meta['xlsx_name']} 참고(이 글은 발주번호 단위 요약)")

    units = [_check_section(lines, today)]
    new_entries = [(k, ln) for k, ln in zip(keys, lines) if k in new]
    if meta["baseline"] is True:
        units.append(["", "★ 새입고: 알리지 않음(기준선 저장)"])
    elif not new_entries:
        units.append(["", "★ 새입고: 없음"])
    else:
        units.append(["", f"★ 새입고 {len(new_entries)}행 (품목 단위)"])
        for pj, pos in _group(new_entries).items():
            u = [f"  ■ 프로젝트 {pj}"]
            for po in _po_order(pos, today):
                u.append(f"    ▸ 발주 {po}")
                u.extend(_line_text(ln, new[k], today) for k, ln in pos[po])
            units.append(u)
    open_entries = [(k, ln) for k, ln in zip(keys, lines) if ln.status != rs.DONE]
    n_po_open = sum(len(v) for v in _group(open_entries).values())
    units.append(["", f"■ 미입고·분할입고·확인필요 {len(open_entries)}행 / 발주 {n_po_open}건 (프로젝트번호 > 발주번호)"])
    by_pj, all_pj = _group(open_entries), _group(list(zip(keys, lines)))
    for pj in sorted(set(by_pj) | set(all_pj)):
        n_done = sum(1 for _k, ln in sum(all_pj.get(pj, {}).values(), []) if ln.status == rs.DONE)
        pos = by_pj.get(pj, {})
        cnt = {s: sum(1 for _k, ln in sum(pos.values(), []) if ln.status == s) for s in (rs.NONE_, rs.PARTIAL, rs.CHECK)}
        n_susp = sum(1 for _k, ln in sum(pos.values(), []) if getattr(ln, "suspended", False))
        u = [f"  ■ 프로젝트 {pj} — 발주 {len(all_pj.get(pj, {}))}건 · 미입고 {cnt[rs.NONE_]} · 분할입고 {cnt[rs.PARTIAL]} · "
             f"확인필요 {cnt[rs.CHECK]} · 입고완료 {n_done}행(생략)" + (f" · 중단 {n_susp}" if n_susp else "")]
        u.extend(_po_line(po, pos[po], today) for po in _po_order(pos, today))
        units.append(u)
    tail = []
    for p in meta["empty_projects"]:
        tail.append(f"  ■ 프로젝트 {p}: 조회 결과 0행(발주가 없거나 프로젝트번호를 확인하세요)")
    if tail:
        units.append(tail)

    return head, units


def _finish(head, units, meta, today):
    """One string, or several numbered ones when the whole text would pass SPLIT_OVER chars."""
    whole = head + [l for u in units for l in u]
    if sum(len(x) + 1 for x in whole) <= SPLIT_OVER:
        return ["\n".join(whole) + "\n"]
    parts = split_parts(head, units, PART_LIMIT)
    n = len(parts)
    out = []
    for i, ls in enumerate(parts, 1):
        if i == 1:
            ls = [ls[0] + f"  ({i}/{n})"] + ls[1:]
        else:
            ls = [f"[입고현황] {meta['run_at']:%Y-%m-%d %H:%M} 실행 (기준일 {today}) ({i}/{n}) — 앞 글에서 이어짐"] + ls
        out.append("\n".join(ls) + "\n")
    return out


def _header_lines(meta, today):
    proj_txt = f"{len(meta['projects'])}개({', '.join(meta['projects'])})" if meta["projects"] else "전체"
    return [f"[입고현황] {meta['run_at']:%Y-%m-%d %H:%M} 실행 (기준일 {today})",
            f"조회: 발주일 {meta['date_from'] or '-'} ~ {meta['date_to'] or '-'} · 발주담당자 {meta['emp'] or '전체'} · "
            f"프로젝트 {proj_txt} · " + ("중단 건 제외" if meta["exclude_suspended"] else "중단 건 포함(표시)")]


def _capped(title, entries, cap):
    """Section: title with the total, at most `cap` lines, then '외 N건은 엑셀 참고'. Empty -> no lines at all."""
    if not entries:
        return []
    u = ["", f"{title} {len(entries)}건"] + entries[:cap]
    if len(entries) > cap:
        u.append(f"  … 외 {len(entries) - cap}건은 엑셀 참고")
    return u


def _compact_units(lines, keys, new, meta, today):
    """Default text: only what changed and what is urgent. Returns (head, units); empty sections are left out."""
    c = counts(lines, new, today)
    new_pos = meta.get("new_pos") or set()
    pos = {}
    for k, ln in zip(keys, lines):
        pos.setdefault(ln.po_no or rs.GROUP_NOKEY, []).append((k, ln))

    def pj_of(items):
        return "/".join(dict.fromkeys(ln.pjt_no for _k, ln in items if ln.pjt_no)) or "-"

    def susp_mark(items):
        n = sum(1 for _k, ln in items if getattr(ln, "suspended", False) and ln.status != rs.DONE)
        return f" | 중단 {n}" if n else ""

    def split_mark(items):
        n_sp, rest_sum = _split_info([ln for _k, ln in items])
        return f" | 분할 {n_sp}(미납 합계 {_qty(rest_sum)})" if n_sp else ""

    prev = meta.get("prev_deliv") or {}
    n_po_none = sum(1 for items in pos.values() if any(ln.status == rs.NONE_ for _k, ln in items))
    head = _header_lines(meta, today) + [
        f"요약: 미입고 {c['미입고']}행({n_po_none}개 발주) · 분할입고 {c['분할입고']} · 확인필요 {c['확인필요']}{_date_error_mark(lines)} · "
        f"새입고 {c['새입고']} · 신규 발주 {len(new_pos)} · 중단 {c['중단포함']}"
        + ("" if not meta["exclude_suspended"] else "(제외)")]
    if meta["restored"]:
        head.append(f"※ 상태 파일이 없어 백업({meta['restored']})과 비교했습니다.")
    if meta["baseline"] is True:
        head.append(EMPTY_BASELINE if not lines else "※ 기준선 저장: 처음 실행이라 새입고·신규 발주는 알리지 않고 지금 상태를 기준으로 저장했습니다.")
    head.append(f"검증: 입력행수 {meta['n_input']} = 반영 {len(lines)} + 중단제외 {meta['susp']} + 합계행 {meta['sums']}"
                + (f" (중단 포함 {meta['susp_in']}행)" if meta["susp_in"] else "")
                + (f" (완전 빈 줄 {meta['blank']}개는 별도)" if meta["blank"] else "")
                + (f" · 지난 상태에만 있는 {meta['gone']}행 있음" if meta.get("gone") else ""))

    units = []
    # (4) newly received, item level
    ent = []
    for k, ln in zip(keys, lines):
        if k in new:
            what = ""
            if ln.status == rs.PARTIAL:
                delta = (ln.deliv_qty or 0) - prev.get(k, 0)
                what = (f" | 분할입고 +{_qty(round(delta, 6))} (납품 {_qty(ln.deliv_qty)}/발주 {_qty(ln.order_qty)}, "
                        f"미납 {_qty(rest_qty(ln))})")
            ent.append(f"  - {ln.po_no or rs.GROUP_NOKEY} | {rs._text(ln.raw['발주품명']) or '(품명없음)'}{what} | "
                       f"입고일 {receipt_date(ln) or '-'}")
    units.append(_capped("★ 새로 입고된 건", ent, CAP_NEW))
    # needs a human look: unreadable or contradicting values, unreadable dates
    units.append(_check_section(lines, today))
    # (5) new POs
    ent = []
    for po in sorted((p for p in pos if p in new_pos), key=lambda p: (pj_of(pos[p]), p)):
        items = pos[po]
        dues = [ln.due_date for _k, ln in items if ln.due_date]
        ent.append(f"  - {po} | {pj_of(items)} | 품목 {len(items)}개 | 가장 이른 납기 {min(dues) if dues else '-'}")
    units.append(_capped("★ 신규 발주", ent, CAP_NEW_PO))
    # (6) overdue or due within 7 days (미입고/분할입고 items only)
    urgent = []
    for po, items in pos.items():
        open_ = [ln for _k, ln in items if ln.status in (rs.NONE_, rs.PARTIAL)]
        dues = [ln.due_date for ln in open_ if ln.due_date]
        if not dues:
            continue
        d = min(dues)
        delta = (d - today).days
        if delta < 0:
            tag = f"지연 {-delta}일"
        elif delta <= DUE_SOON_DAYS:
            tag = f"D-{delta}"
        else:
            continue
        urgent.append((delta, po, f"  - {po} | {pj_of(items)} | 납기 {d} | {tag} | 미입고·분할 {len(open_)}품목" + split_mark(items) + susp_mark(items)))
    urgent.sort(key=lambda x: (x[0], x[1]))
    units.append(_capped("■ 납기 지연·임박(7일 이내)", [e for _d, _p, e in urgent], CAP_URGENT))
    # (7) long unreceived
    long_ = []
    for po, items in pos.items():
        old = [ln for _k, ln in items if is_long_unreceived(ln, today)]
        if old:
            days = max((today - ln.po_date).days for ln in old)
            long_.append((-days, po, f"  - {po} | {pj_of(items)} | 미입고·분할 {len(old)}품목 | 발주 후 {days}일" + split_mark(items) + susp_mark(items)))
    long_.sort(key=lambda x: (x[0], x[1]))
    units.append(_capped(f"■ 장기미입고({LONG_DAYS}일 초과)", [e for _d, _p, e in long_], CAP_LONG))
    # (8) one line per project that still has open items
    by_pj = {}
    for k, ln in zip(keys, lines):
        if ln.status != rs.DONE:
            by_pj.setdefault(ln.pjt_no or NO_PJT, []).append(ln)
    ent = []
    for pj in sorted(by_pj):
        ls = by_pj[pj]
        n_none = sum(1 for ln in ls if ln.status == rs.NONE_)
        extra = "".join(f" · {lab} {n}" for lab, st in (("분할", rs.PARTIAL), ("확인필요", rs.CHECK))
                        for n in [sum(1 for ln in ls if ln.status == st)] if n)
        dues = [ln.due_date for ln in ls if ln.due_date]
        n_susp = sum(1 for ln in ls if getattr(ln, "suspended", False))
        ent.append(f"  - {pj} | 발주 {len({ln.po_no for ln in ls})}건 | 미입고 {n_none}{extra} | 가장 이른 납기 {min(dues) if dues else '-'}"
                   + (f" | 중단 {n_susp}" if n_susp else ""))
    units.append(_capped("■ 프로젝트별(남은 건이 있는 곳)", ent, CAP_PROJECTS))
    tail = []
    for p in meta["empty_projects"]:
        tail.append(f"※ 프로젝트 {p}: 조회 결과 0행(발주가 없거나 프로젝트번호를 확인하세요)")
    if tail:
        units.append([""] + tail)
    units = [u for u in units if u]
    foot = [""]
    if meta.get("xlsx_name"):
        foot.append(f"전체 목록·품목별 상세는 첨부 엑셀 {meta['xlsx_name']} 참고")
    units.append(foot)
    return head, units


def build_parts(lines, keys, new, meta, today):
    """Slack texts (default: compact 'changed + urgent' text; meta['full_list'] restores the per-PO list)."""
    head, units = (_full_units if meta.get("full_list") else _compact_units)(lines, keys, new, meta, today)
    if meta["missing"]:
        head.insert(0, f"⚠ 엑셀에 없는 열: {', '.join(meta['missing'])} (교차 확인을 하지 못했습니다. K-System 열 이름을 확인하세요)")
    return _finish(head, units, meta, today)


def console_safe(text):
    """ASCII stand-ins for symbols the Windows console shows as '?'. The .txt files keep the real symbols."""
    for a, b in (("■", "#"), ("▸", ">"), ("★", "*"), ("·", "/"), ("※", "*"), ("…", "..."), ("—", "-"), ("⚠", "!")):
        text = text.replace(a, b)
    return text


def write_xlsx(path, rows, check_rows):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.append(list(SAFE_COLUMNS))
    for r in rows:
        r = list(r)
        for i in (3, 4, 5, 6):
            r[i] = r[i] if r[i] is not None else ""
        ws.append(r)
    ws2 = wb.create_sheet(CHECK_SHEET)
    ws2.append(["항목", "값"])
    for r in check_rows:
        ws2.append(list(r))
    for sheet in (ws, ws2):
        rs.formulas_to_text(sheet)
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        sheet.freeze_panes = "A2"
        for j, col in enumerate(sheet.columns, start=1):
            w = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            sheet.column_dimensions[get_column_letter(j)].width = min(max(w + 2, 8), 50)
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=7):   # 납기
        for c in row:
            if isinstance(c.value, date):
                c.number_format = "yyyy-mm-dd"
    wb.save(path)


def run_report(items, out_dir, today, emp="", stamp=None, state_dir=None, date_from="", date_to="",
               projects=None, now=None, exclude_suspended=False, full_list=False):
    """items: [(project, xlsx)] (project '' = all). Returns (text, xlsx_path, txt_path).
    state_dir None = no state handling (no 새입고 detection, nothing written)."""
    if not items:
        raise ValueError("내보낸 엑셀이 하나도 없습니다")
    now = now or datetime.now()
    projects = list(projects or [])
    data = load_items(items, exclude_suspended)
    lines = [ln for _p, ls, _b in data for ln in ls]
    missing = [c for c in rs.VITAL + rs.CROSSCHECK if any(c in ls.missing for _p, ls, _b in data)]
    vital = [c for c in missing if c in rs.VITAL]
    if vital:
        raise ValueError(f"엑셀에 필요한 열이 없습니다: {', '.join(vital)}. K-System 화면의 열 이름이 바뀌었거나 열이 숨겨졌는지 "
                         "확인하세요. 잘못된 목록을 만들지 않도록 보고서를 만들지 않았습니다")
    check_query(lines, projects, date_from, date_to)
    keys = ss.line_keys(lines)
    n_input = sum(ls.n_input for _p, ls, _b in data)
    susp = sum(len(ls.suspended_rows) for _p, ls, _b in data)
    susp_in = sum(len(ls.suspended_included) for _p, ls, _b in data)
    sums = sum(len(ls.sum_rows) for _p, ls, _b in data)
    blank = sum(b for _p, _l, b in data)

    old = ss.load_state(state_dir) if state_dir else None   # ValueError when the state file is unreadable
    new, prev_deliv = ss.compare(lines, old)
    new_pos = ss.detect_new_pos(lines, old)
    gone = ss.count_gone(lines, old, date_from, date_to)
    meta = dict(run_at=now, date_from=date_from, date_to=date_to, emp=emp, projects=projects,
                baseline=(old is None) if state_dir else None, prev_run=(old[0].get("run_at", "") if old else ""),
                n_input=n_input, blank=blank, sums=sums, susp=susp, susp_in=susp_in, gone=gone, exclude_suspended=exclude_suspended,
                new_pos=new_pos, full_list=full_list, prev_deliv=prev_deliv, missing=missing,
                restored=old[0].get("restored_from", "") if old else "",
                empty_projects=[p for p, ls, _b in data if p and ls.n_input == 0])
    rows = build_rows(lines, keys, new, today)
    assert n_input == len(rows) + susp + sums, f"행 수 불일치: 입력 {n_input} / 반영 {len(rows)} + 중단 {susp} + 합계 {sums}"
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = stamp or now.strftime("%Y%m%d_%H%M")
    xlsx = out_dir / f"점심_입고현황_{stamp}.xlsx"
    meta["xlsx_name"] = xlsx.name
    texts = build_parts(lines, keys, new, meta, today)
    base = f"점심_입고현황_{stamp}_슬랙용"
    for old_part in out_dir.glob(base + "*.txt"):      # a rerun with the same stamp must not leave stale parts
        old_part.unlink()
    names = [f"{base}.txt"] if len(texts) == 1 else [f"{base}_{i}of{len(texts)}.txt" for i in range(1, len(texts) + 1)]
    c = counts(lines, new, today)
    check = [("실행 시각", f"{now:%Y-%m-%d %H:%M:%S}"), ("기준일", str(today)),
             ("조회 발주일", f"{date_from or '-'} ~ {date_to or '-'}"), ("발주담당자", emp or "전체"),
             ("프로젝트", ", ".join(projects) if projects else "전체"),
             ("입력행수", n_input), ("반영", len(rows)), ("중단제외", susp), ("중단포함", susp_in), ("합계행", sums), ("완전 빈 줄(별도)", blank),
             *[(k, v) for k, v in c.items()],
             ("엑셀에 없는 열", ", ".join(missing) or "없음"),
             ("새입고 기준", "기준선 저장(처음 실행)" if meta["baseline"] else (meta["prev_run"] or "상태 사용 안 함")),
             ("글 파일 수", len(texts))]
    write_xlsx(xlsx, rows, check)
    for name, t in zip(names, texts):   # UTF-8 with BOM: Windows PowerShell/Notepad then show ■ ▸ ★ correctly
        (out_dir / name).write_text(t, encoding="utf-8-sig")
    text = "\n".join(texts)
    txt = out_dir / names[0]
    if state_dir:
        ss.save_run(state_dir, lines, old, today, now, suspended_included=not exclude_suspended, stamp=stamp,
                    date_from=date_from, date_to=date_to)
    return text, xlsx, txt


def main(argv=None):
    ap = argparse.ArgumentParser(description="발주품목 엑셀 → 슬랙용 입고현황 (미입고 전체 + 새입고)")
    ap.add_argument("--manifest", help="내보낸 엑셀 경로 목록(JSON)")
    ap.add_argument("--out-dir", default=str(Path(__file__).resolve().parent / "출력"))
    ap.add_argument("--state-dir", default=str(Path(__file__).resolve().parent / "state"))
    ap.add_argument("--today", default="", help="기준일 YYYY-MM-DD (기본: 오늘)")
    ap.add_argument("--stamp", default="", help="출력 파일 이름 뒤 표식 (기본: 날짜_시분). --commit-state에서는 게시한 보고서의 표식(필수)")
    ap.add_argument("--force", action="store_true", help="--commit-state와 함께: 36시간이 지난 상태도 확정")
    ap.add_argument("--full-list", action="store_true", help="발주별 전체 목록을 슬랙 글에 싣는다(기본: 바뀐 것과 급한 것만)")
    ap.add_argument("--exclude-suspended", action="store_true", help="중단 건을 빼고 계산(기본: 포함하고 '중단' 표시)")
    ap.add_argument("--commit-state", action="store_true",
                    help="Slack 게시가 성공한 뒤에만: 방금 만든 pending_state.json을 last_state.json으로 확정")
    a = ap.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")   # keep the console encoding; symbols are made ASCII-safe below
    if a.commit_state:
        try:
            print(ss.commit(a.state_dir, a.stamp, a.force))
        except ValueError as e:
            print(f"[오류] {e}", file=sys.stderr)
            return 2
        return 0
    if not a.manifest:
        ap.error("--manifest 또는 --commit-state가 필요합니다")
    today = date.today()
    if a.today:
        today, bad = rs.parse_date(a.today)
        if bad:
            ap.error("--today는 YYYY-MM-DD 형식이어야 합니다")
    try:
        man = json.loads(Path(a.manifest).read_text(encoding="utf-8-sig"))
        items = [(str(i.get("project", "")), i["xlsx"]) for i in man["items"]]
        text, xlsx, txt = run_report(items, a.out_dir, today, man.get("emp", ""), a.stamp or None, a.state_dir,
                                     man.get("from", ""), man.get("to", ""),
                                     [man["projects"]] if isinstance(man.get("projects"), str) else man.get("projects", []),
                                     exclude_suspended=a.exclude_suspended or bool(man.get("exclude_suspended")),
                                     full_list=a.full_list or bool(man.get("full_list")))
    except (ValueError, KeyError, OSError) as e:
        print(f"[오류] {e}", file=sys.stderr)
        return 2
    print(console_safe(text))
    parts = sorted(txt.parent.glob(txt.name.split("_슬랙용")[0] + "_슬랙용*.txt"))
    print(f"엑셀: {xlsx}")
    for pt in parts:
        print(f"슬랙용 글: {pt}")
    stamp = xlsx.stem[len("점심_입고현황_"):]
    print(f"※ Slack에 올린 뒤 성공했을 때만: py -3 lunch_report.py --commit-state --stamp {stamp} (새입고 기준 확정)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
