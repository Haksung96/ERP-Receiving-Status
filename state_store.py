"""Local receipt state for new-receipt (새입고) detection. No network; files live in state\\ next to the scripts.

state\\last_state.json     state the last COMMITTED run left behind (diff base)
state\\pending_state.json  state of the latest run; becomes last_state.json only via commit(stamp of that very report)
state\\backup\\            copies of the previous last_state.json made at every commit

Version 2: items = {group key: {"프로젝트번호": .., "행": [row, ..]}}, group key = 발주번호|프로젝트번호|발주품번.
row = {"상태", "납품수량" (null = never readable), "발주수량", "납품일", "발주일"}   (no 단가, 금액, 거래처)
발주수량 is not part of the key (it can be corrected later), so rows sharing a key are compared as a group.
Version 1 files (key = 발주번호|프로젝트번호|발주품번|발주수량#n) are converted while reading.
"""
from __future__ import annotations

import json
import os
import shutil
from datetime import date, datetime, timedelta
from pathlib import Path

import receipt_status as rs

VERSION = 2
LAST, PENDING = "last_state.json", "pending_state.json"
KEEP_BACKUPS = 20
MAX_PENDING_HOURS = 36
NEW_DONE, NEW_PARTIAL, NEW_FIRST = "입고완료", "분할입고(증가)", "첫등장완료"
TOL = rs.QTY_TOL


# ---- keys and rows ----

def group_key(ln):
    return "|".join((ln.po_no, ln.pjt_no, rs._text(ln.raw["발주품번"])))


def line_keys(lines):
    """Key per line, unique inside one run: group key + '#n' (n = n-th line of the group)."""
    seen, keys = {}, []
    for ln in lines:
        g = group_key(ln)
        seen[g] = seen.get(g, 0) + 1
        keys.append(f"{g}#{seen[g]}")
    return keys


def _groups(lines):
    out = {}
    for i, ln in enumerate(lines):
        out.setdefault(group_key(ln), []).append(i)
    return out


def _iso(raw):
    d, _ = rs.parse_date(raw)
    return d.isoformat() if d else ""


def _row(ln):
    return {"상태": ln.status, "납품수량": ln.deliv_qty, "발주수량": ln.order_qty,
            "납품일": _iso(ln.raw["납품일"]), "발주일": ln.po_date.isoformat() if ln.po_date else ""}


def _num(v):
    if isinstance(v, bool):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _eq(a, b):
    return a is not None and b is not None and abs(a - b) <= TOL


def _pair(lines, idxs, olds):
    """{line index: old row | None}. Unchanged rows cancel out first, so the row order of the export does not matter;
    확인필요 lines take what is left over, so they never hide a change of a readable line."""
    free, out = list(olds), {}

    def take(i, cond, best=lambda o: 0):
        cand = [o for o in free if cond(o)]
        if i in out or not cand:
            return
        o = max(cand, key=best)
        free.remove(o)
        out[i] = o

    good = [i for i in idxs if lines[i].status != rs.CHECK]
    bad = [i for i in idxs if lines[i].status == rs.CHECK]
    qty = lambda o: o["납품수량"] if o["납품수량"] is not None else -1.0
    for same_order in (True, False):
        for i in good:
            ln = lines[i]
            take(i, lambda o: (o["상태"] == rs.DONE) == (ln.status == rs.DONE) and _eq(o["납품수량"], ln.deliv_qty)
                 and (not same_order or _eq(o["발주수량"], ln.order_qty)))
    for i in sorted(good, key=lambda j: -(lines[j].deliv_qty or 0)):
        ln = lines[i]
        take(i, lambda o: _eq(o["발주수량"], ln.order_qty) and qty(o) <= (ln.deliv_qty or 0) + TOL, qty)
        take(i, lambda o: True, qty)
    for i in bad:
        take(i, lambda o: _eq(o["발주수량"], lines[i].order_qty), qty)
        take(i, lambda o: True, qty)
    return {i: out.get(i) for i in idxs}


# ---- reading ----

def load_state(state_dir):
    """(meta, items) of last_state.json, or None when there is no state at all. When only last_state.json is gone, the
    newest readable backup is used instead (meta['restored_from']). Raises ValueError when the state is unreadable."""
    state_dir = Path(state_dir)
    if (state_dir / LAST).exists():
        return _read(state_dir / LAST)
    for b in sorted((state_dir / "backup").glob("last_state_*.json"), reverse=True):
        try:
            meta, items = _read(b)
        except ValueError:
            continue
        meta["restored_from"] = b.name
        return meta, items
    return None


def _read(p):
    try:
        data = json.loads(Path(p).read_text(encoding="utf-8-sig"))
        if not isinstance(data, dict) or not isinstance(data.get("items"), dict):
            raise TypeError("items 항목이 없거나 형식이 다름")
        items = {}
        for k, v in data["items"].items():
            if not isinstance(v, dict):
                raise TypeError("상태 항목이 객체가 아님")
            if "행" in v:
                rows, g = v["행"], k
                if not isinstance(rows, list) or not all(isinstance(r, dict) for r in rows):
                    raise TypeError("상태 항목의 '행' 형식이 다름")
            else:                                                       # version 1: one item per line
                g, _, tail = k.rpartition("|")
                rows = [dict(v, 발주수량=tail.split("#")[0])]
                if v.get("상태") == rs.CHECK:
                    rows[0]["납품수량"] = None                            # v1 wrote 0 for an unreadable quantity
            grp = items.setdefault(g, {"프로젝트번호": v.get("프로젝트번호", ""), "행": []})
            grp["행"] += [{"상태": rs.norm_status(r.get("상태")), "납품수량": _num(r.get("납품수량")),
                          "발주수량": _num(r.get("발주수량")), "납품일": str(r.get("납품일") or ""),
                          "발주일": str(r.get("발주일") or "")} for r in rows]
    except (OSError, ValueError, TypeError) as e:
        raise ValueError(f"상태 파일을 읽지 못했습니다: {p} ({e}). 이 파일을 다른 곳으로 옮겨 두면 다음 실행이 "
                         "state\\backup의 가장 최근 백업을 기준으로 씁니다(백업도 없으면 기준선을 새로 만듭니다)") from e
    return data, items


# ---- comparing ----

def compare(lines, old):
    """({line key: reason}, {line key: 납품수량 of the committed state}) for the newly received lines.
    A known group reports something only when its delivered total or its number of complete rows went up.
    old=None (baseline run) -> nothing is new."""
    if old is None:
        return {}, {}
    meta, items = old
    keys, groups = line_keys(lines), _groups(lines)
    last_run = rs.parse_date(meta.get("run_date", ""))[0]
    orphans = {}                      # rows whose key vanished, by (발주번호, 프로젝트번호): the 품번 may have been changed
    for g, v in items.items():
        if g not in groups:
            orphans.setdefault(tuple(g.split("|", 2)[:2]), []).extend(v["행"])
    found, prev = {}, {}
    for g, idxs in groups.items():
        if g in items:
            _compare_group(lines, idxs, items[g]["행"], keys, found, prev)
            continue
        for i in idxs:
            ln = lines[i]
            if ln.status != rs.DONE or (ln.suspended and not meta.get("suspended_included")):
                continue              # a state written while 중단 rows were ignored: they are not "first seen" now
            left = orphans.get((ln.po_no, ln.pjt_no), [])
            d = _iso(ln.raw["납품일"])
            same = next((o for o in left if o["상태"] == rs.DONE and _eq(o["납품수량"], ln.deliv_qty)
                         and o["납품일"] == d), None)
            if same is not None:      # already received under its old 품번
                left.remove(same)
                continue
            was_open = next((o for o in left if o["상태"] != rs.DONE and _eq(o["발주수량"], ln.order_qty)), None)
            if was_open is not None:
                left.remove(was_open)
            if was_open is not None or (d and last_run and d >= last_run.isoformat()):
                found[keys[i]] = NEW_FIRST
    return found, prev


def _compare_group(lines, idxs, olds, keys, found, prev):
    pairs = _pair(lines, idxs, olds)
    good = [i for i in idxs if lines[i].status != rs.CHECK]
    held = [id(pairs[i]) for i in idxs if lines[i].status == rs.CHECK and pairs[i] is not None]
    base = [o for o in olds if id(o) not in held]
    more = sum(lines[i].deliv_qty or 0 for i in good) - sum(o["납품수량"] or 0 for o in base) > TOL
    done = sum(lines[i].status == rs.DONE for i in good) > sum(o["상태"] == rs.DONE for o in base)
    if not (more or done):
        return
    for i in good:
        ln, o = lines[i], pairs[i]
        was = o["납품수량"] if o is not None else 0.0
        grew = was is not None and (ln.deliv_qty or 0) - was > TOL
        if ln.status == rs.DONE and (o is None or o["상태"] != rs.DONE or grew):
            found[keys[i]] = NEW_DONE
        elif ln.status == rs.PARTIAL and grew:      # was None: earlier quantity never readable, no delta can be told
            found[keys[i]] = NEW_PARTIAL
        else:
            continue
        prev[keys[i]] = was or 0.0


def _covered_from(meta):
    """First 발주일 the committed state knows about. Files without it were always queried from January 1st."""
    return str(meta.get("covered_from") or "") or str(meta.get("run_date") or "")[:4] + "-01-01"


def detect_new_pos(lines, old):
    """발주번호 values that are not in the previous committed state. Baseline run (old is None) -> empty set.
    Not new: POs dated before the range the state was queried with (the range got wider), and POs that consist only of
    중단 rows when the state was written while those were ignored."""
    if old is None:
        return set()
    meta, items = old
    known = {k.split("|", 1)[0] for k in items}
    legacy, since = not meta.get("suspended_included"), _covered_from(meta)
    by_po = {}
    for ln in lines:
        if ln.po_no:
            by_po.setdefault(ln.po_no, []).append(ln)
    return {po for po, ls in by_po.items()
            if po not in known and not (legacy and all(x.suspended for x in ls))
            and not all(x.po_date and x.po_date.isoformat() < since for x in ls)}


def count_gone(lines, old, date_from="", date_to=""):
    """Rows the committed state had inside this run's projects and 발주일 range that the export no longer has."""
    if old is None:
        return 0
    groups, in_run = _groups(lines), {ln.pjt_no for ln in lines}
    return sum(max(0, len(v["행"]) - len(groups.get(g, ()))) for g, v in old[1].items()
               if v["프로젝트번호"] in in_run and not _outside(v["행"], date_from, date_to))


# ---- writing ----

def _outside(rows, date_from, date_to):
    ds = [r["발주일"] for r in rows if r["발주일"]]
    return bool(ds) and all((date_from and d < date_from) or (date_to and d > date_to) for d in ds)


def merged_items(lines, old, date_from="", date_to=""):
    """Items of this run plus what this run could not see: projects that were not part of it and orders outside its
    발주일 range (a narrower query must not erase what an earlier wider run knew). A 확인필요 line keeps the last
    good status and quantity."""
    old_items = old[1] if old is not None else {}
    new = {}
    for g, idxs in _groups(lines).items():
        pairs = _pair(lines, idxs, old_items.get(g, {"행": []})["행"])
        rows = []
        for i in idxs:
            r, o = _row(lines[i]), pairs[i]
            if lines[i].status == rs.CHECK and o is not None and (o["상태"] != rs.CHECK or r["납품수량"] is None):
                r = dict(o, 발주일=r["발주일"] or o["발주일"])
            rows.append(r)
        new[g] = {"프로젝트번호": lines[idxs[0]].pjt_no, "행": rows}
    in_run = {v["프로젝트번호"] for v in new.values()}
    for g, v in old_items.items():
        if g not in new and (v["프로젝트번호"] not in in_run or _outside(v["행"], date_from, date_to)):
            new[g] = v
    return new


def _write(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, path)


def save_run(state_dir, lines, old, run_date: date, run_at: datetime, suspended_included=True, stamp="",
             date_from="", date_to=""):
    """First run (old is None): the baseline goes straight to last_state.json (nothing is reported as new, so
    nothing can be lost). Later runs: pending_state.json only. Returns the written path, None when a first run has no
    rows (an empty baseline would make everything look new next time)."""
    state_dir = Path(state_dir)
    if old is None and not lines:
        return None
    items = merged_items(lines, old, date_from, date_to)
    covered = [d for d in (date_from, _covered_from(old[0]) if old is not None else "") if d]
    opened = [r["발주일"] for v in items.values() for r in v["행"] if r["상태"] != rs.DONE and r["발주일"]]
    data = {"version": VERSION, "stamp": stamp, "run_date": run_date.isoformat(),
            "run_at": run_at.strftime("%Y-%m-%d %H:%M:%S"), "covered_from": min(covered, default=""),
            "oldest_open_po_date": min(opened, default=""),        # run_lunch.ps1 reads it for the query start date
            "suspended_included": bool(suspended_included), "items": items}
    path = state_dir / (LAST if old is None else PENDING)
    _write(path, data)
    if old is None:
        (state_dir / PENDING).unlink(missing_ok=True)
    return path


def commit(state_dir, stamp="", force=False, now: datetime | None = None):
    """Promote pending_state.json to last_state.json (previous one is backed up) when it belongs to the posted report:
    `stamp` must equal the pending stamp, and it must not be older than MAX_PENDING_HOURS unless force.
    Returns a Korean message. Raises ValueError when nothing may be promoted."""
    state_dir, now = Path(state_dir), now or datetime.now()
    pend, last = state_dir / PENDING, state_dir / LAST
    if not stamp:
        raise ValueError("확정할 보고서의 표식이 필요합니다: --commit-state --stamp <게시한 보고서의 stamp> "
                         "(파일 이름 점심_입고현황_<stamp>.xlsx의 <stamp>). 상태는 바꾸지 않았습니다")
    if not pend.exists():
        if last.exists() and _read(last)[0].get("stamp") == stamp:
            return f"이미 확정된 보고서입니다({stamp}). 할 일이 없습니다"
        raise ValueError(f"올릴 {PENDING}가 없습니다. 먼저 보고서를 만들거나(이미 올렸다면 할 일이 없습니다): {pend}")
    meta, _ = _read(pend)
    if meta.get("stamp") != stamp:
        raise ValueError(f"게시한 보고서({stamp})와 확정 대기 중인 상태({meta.get('stamp') or '표식 없음'})가 다릅니다. 그 사이 "
                         "다른 실행이 있었습니다. 확정하지 않았습니다. 가장 최근 보고서를 올린 뒤 그 stamp로 확정하세요")
    if not force:
        try:
            age = now - datetime.strptime(str(meta.get("run_at")), "%Y-%m-%d %H:%M:%S")
        except ValueError:
            age = None
        if age is None or age > timedelta(hours=MAX_PENDING_HOURS):
            raise ValueError(f"확정 대기 중인 상태가 {MAX_PENDING_HOURS}시간보다 오래됐습니다(실행 {meta.get('run_at') or '시각 모름'}). "
                             "확정하지 않았습니다. 새로 실행하거나, 정말 이 보고서를 올렸다면 --force를 붙이세요")
    note = ""
    if last.exists():
        bdir = state_dir / "backup"
        bdir.mkdir(parents=True, exist_ok=True)
        t = now.strftime("%Y%m%d_%H%M%S")
        b, n = bdir / f"last_state_{t}.json", 2
        while b.exists():
            b, n = bdir / f"last_state_{t}_{n}.json", n + 1
        shutil.copy2(last, b)
        for f in sorted(bdir.glob("last_state_*.json"))[:-KEEP_BACKUPS]:
            f.unlink()
        note = f" (이전 상태는 {b.name}로 백업)"
    os.replace(pend, last)
    return f"상태를 확정했습니다: {last}{note}"
