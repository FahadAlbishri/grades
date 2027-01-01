#!/usr/bin/env python3
"""Regenerate index.html (student grade lookup) from the gradebook xlsx files.

Usage:  python3 build_site.py            (reads sections.json next to this script)

To add a section or course: add an entry to "sections" in sections.json pointing
to its gradebook. The gradebook sheet must use the same column layout as
51150/English2_51150_Grades.xlsx (header in row 4, students from row 5):
  B training ID, C name, D registration status, F monthly 1, G monthly 2,
  I..L QUIZ 1..4, M writing assignment, O participation (10 or "معلّق (N)").
Optional per-section "items": [{"col": 0-based column, "name": "...", "max": 2.5}, ...]
for courses whose quizzes differ from English 2 (default I..M, max 2, English 2 names).
Optional per-section "participation_threshold" in sections.json (default 5, all sections since 2026-12-07) for the pending note.
Optional columns found by header: "بونص" (shown separately, NOT added to the total) and "سبب البونص".

Each student's record is encrypted with a key derived from their training ID,
so the page source does not expose the roster; a record opens only with its ID.
"""
import base64, hashlib, json, os, re, sys

import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

HERE = os.path.dirname(os.path.abspath(__file__))
ITERATIONS = 150_000
INST_ITER = 600_000
SALT = b"tvtc-grades-lookup-v1"


def num(v):
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return None  # blank is NOT zero
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        return None


def fmt(x):
    if x is None:
        return None
    return int(x) if float(x).is_integer() else round(x, 2)


def participation(v):
    if v is None or str(v).strip() == "":
        return {"state": "blank"}
    n = num(v)
    if n is not None:
        return {"state": "graded", "value": fmt(n)}
    m = re.search(r"معل[ّ]?ق\s*\((\d+)\)", str(v))
    if m:
        return {"state": "pending", "count": int(m.group(1))}
    return {"state": "blank"}


INSTRUCTOR = []  # instructor-only rows (encrypted with the instructor password)
SHOW_FINAL = False  # set from sections.json "show_final" in main()


def read_section(cfg):
    path = os.path.normpath(os.path.join(HERE, cfg["file"]))
    ws = openpyxl.load_workbook(path, data_only=False)[cfg["sheet"]]
    headers = [str(c.value or "").strip() for c in ws[4]]
    bcol = next((i for i, h in enumerate(headers) if "بونص" in h and "سبب" not in h), None)
    rcol = next((i for i, h in enumerate(headers) if "بونص" in h and "سبب" in h), None)
    wcol = next((i for i, h in enumerate(headers) if h.startswith("إضافة لأعمال السنة")), None)
    xcol = next((i for i, h in enumerate(headers) if h.startswith("إضافة للنهائي")), None)
    ycol = next((i for i, h in enumerate(headers) if h.startswith("نقل التقدير") and "لأعمال" in h), None)
    zcol = next((i for i, h in enumerate(headers) if h.startswith("نقل التقدير") and "للنهائي" in h), None)
    fcol = next((i for i, h in enumerate(headers) if "الاختبار النهائي" in h), None)
    ecol = next((i for i, h in enumerate(headers) if h.startswith("بونص إضافي")), None)
    ercol = next((i for i, h in enumerate(headers) if h.startswith("سبب البونص الإضافي")), None)
    subs_by_name = read_subs(path, cfg)
    log_rows = read_log(path)
    out = {}
    for row in ws.iter_rows(min_row=5, values_only=True):
        sid = row[1]
        if sid is None or not str(sid).strip().isdigit():
            continue
        sid = str(sid).strip()
        status = str(row[3] or "")
        rec = {
            "course": cfg["course"], "code": cfg["code"],
            "section": cfg["section"], "term": cfg["term"],
            "participationThreshold": cfg.get("participation_threshold", 5),
            "name": str(row[2]).strip(),
        }
        if "حرمان" in status and "معاد" not in status:
            rec["barred"] = True
            INSTRUCTOR.append({"id": sid, "name": rec["name"], "section": cfg["section"],
                               "course": cfg["course"], "status": status, "barred": True, "finalHeld": cfg.get("final_held", True)})
            out[sid] = rec
            continue
        m1, m2 = num(row[5]), num(row[6])
        approved = max(x for x in (m1, m2) if x is not None) * 2 if (m1 is not None or m2 is not None) else None
        icfg = cfg.get("items")  # optional per-course list of {"col": 0-based index, "name", "max"}
        cols = [it["col"] for it in icfg] if icfg else list(range(8, 13))  # default: QUIZ1-4 + writing
        items = [num(row[c]) for c in cols]
        sub = sum(x for x in items if x is not None) if any(x is not None for x in items) else None
        part = participation(row[14])
        bonus = num(row[bcol]) if bcol is not None and bcol < len(row) else None
        reason = str(row[rcol]).strip() if rcol is not None and rcol < len(row) and row[rcol] else ""
        reason = re.sub(r"\s*\(\d{4}-\d{2}-\d{2}\)\s*$", "", reason)  # drop log date
        if bonus == 0:
            bonus = None
        total = sum(x for x in (approved, sub, part.get("value")) if x is not None)
        bonus_in = None; bonus_final = None
        adjW = (num(row[wcol]) if wcol is not None and wcol < len(row) else None) or 0
        adjX = (num(row[xcol]) if xcol is not None and xcol < len(row) else None) or 0
        adjW2 = (num(row[ycol]) if ycol is not None and ycol < len(row) else None) or 0
        adjX2 = (num(row[zcol]) if zcol is not None and zcol < len(row) else None) or 0
        adjW += adjW2; adjX += adjX2
        fin0 = num(row[fcol]) if fcol is not None and fcol < len(row) else None
        base_total = total
        if cfg.get("bonus_included") and bonus:
            # Fahad 2026-12-31: bonus counts; added to coursework (/60), or to the final if coursework is already full (60)
            if total >= 60:
                bonus_in = "final"; bonus_final = bonus
            else:
                bonus_in = "work"; total += bonus
                total = min(total, 60)
            # Fahad 2026-12-31: if total WITH bonus is under 50, the bonus is cancelled (judged only once the final is recorded)
            if fin0 is not None and approved is not None and sub is not None and part.get("value") is not None:
                import math
                with_b = min(100, math.ceil(round(min(60, total + adjW) + fin0 + adjX + (bonus_final or 0), 2)))
                if with_b < 50:
                    bonus_in = "cancelled"; bonus_final = None; total = base_total
        if bonus_in != "cancelled":
            total = min(60, total + adjW)  # Fahad 2026-12-31: raise-to-60 additions (cols إضافة لأعمال السنة / للنهائي)
        rec.update({
            "m1": fmt(m1), "m2": fmt(m2), "approved": fmt(approved),
            "items": [fmt(x) for x in items], "itemsTotal": fmt(sub),
            "itemNames": [it["name"] for it in icfg] if icfg else None,
            "itemMax": [it.get("max", 2) for it in icfg] if icfg else None,
            "participation": part, "total": fmt(total),
            "bonus": None if bonus_in == "cancelled" else fmt(bonus), "bonusReason": "" if bonus_in == "cancelled" else (reason if bonus is not None else ""),
            "bonusIn": None if bonus_in == "cancelled" else bonus_in,
            "totalComplete": approved is not None and sub is not None
                             and None not in items and part["state"] == "graded",
        })
        # Final exam grade: read always, but only written to the record (hence to the page)
        # when sections.json has "show_final": true (hidden until Fahad says to reveal).
        fin = num(row[fcol]) if fcol is not None and fcol < len(row) else None
        fin_raw = fin
        if fin is not None and bonus_in != "cancelled":
            fin = fin + adjX
        # 2027-01-01 extra bonus (e.g. 51150 سعيد +5): added to the final AFTER the grade step-up; kept separate from the normal bonus
        extra = num(row[ecol]) if ecol is not None and ecol < len(row) else None
        extra_reason = re.sub(r"\s*\(\d{4}-\d{2}-\d{2}\)\s*$", "", str(row[ercol]).strip()) if ercol is not None and ercol < len(row) and row[ercol] else ""
        if extra and fin is not None:
            fin = fin + extra
        show_res = SHOW_FINAL or bool(cfg.get("show_results"))  # per-section reveal (English 1, Fahad 2026-12-31)
        rec["showResults"] = show_res
        rec["passAt50"] = bool(cfg.get("pass_at_50"))
        if show_res and fin is not None:
            # 2027-01-01 (Fahad): student record carries NO trace of bonus/raises; the +2 that went to the final is merged into the shown final
            rec["final"] = fmt(fin + (bonus_final or 0))
            rec["bonusFinal"] = None
        if cfg.get("bonus_included"):
            rec["bonus"] = None; rec["bonusReason"] = ""; rec["bonusIn"] = None
        ba = None
        if cfg.get("bonus_included"):
            ba = build_ba(base_total, total, fin0, fin, bonus, bonus_in, bonus_final, reason,
                          adjW - adjW2, adjW2, adjX - adjX2, adjX2, extra, extra_reason)
        INSTRUCTOR.append({
            "ba": ba, "finalHeld": cfg.get("final_held", True),
            "id": sid, "name": rec["name"], "section": cfg["section"], "course": cfg["course"],
            "subs": subs_by_name.get(norm_name(rec["name"])),
            "log": [l for l in log_rows if rec["name"] in l[1] and not l[1].startswith("جميع")] and [[l[0], l[2], l[3], l[4], l[5]] for l in log_rows if rec["name"] in l[1] and not l[1].startswith("جميع")],
            "status": status, "barred": False,
            "m1": rec["m1"], "m2": rec["m2"], "approved": rec["approved"],
            "items": rec["items"], "itemNames": rec["itemNames"], "itemMax": rec["itemMax"],
            "itemsTotal": rec["itemsTotal"], "part": part.get("value"),
            "work": rec["total"], "final": fmt(fin), "bonus": fmt(bonus),
            "bonusReason": rec["bonusReason"], "workOrig": fmt(base_total) if cfg.get("bonus_included") else None, "adjW": fmt(adjW - adjW2) if adjW - adjW2 else None, "adjX": fmt(adjX - adjX2) if adjX - adjX2 else None, "adjW2": fmt(adjW2) if adjW2 else None, "adjX2": fmt(adjX2) if adjX2 else None, "finalRaw": fmt(fin_raw), "passAt50": bool(cfg.get("pass_at_50")), "bonus2": fmt(extra), "bonus2Reason": extra_reason if extra else "", "bonusIn": bonus_in, "bonusFinal": fmt(bonus_final), "complete": rec["totalComplete"],
        })
        out[sid] = rec
    return out


def read_log(path):
    """Instructor-only: rows of the sheet «سجل التعديلات» (date, trainee(s), item, old, new, reason)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    if "سجل التعديلات" not in wb.sheetnames:
        return []
    out = []
    for r in wb["سجل التعديلات"].iter_rows(min_row=2, values_only=True):
        if r[0] and r[1]:
            out.append(["" if v is None else str(v) for v in (r[0], r[1], r[2], r[3], r[4], r[5])])
    return out


def norm_name(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def read_subs(path, cfg):
    """Instructor-only: per trainee, per item (same order as items): "S" submitted, "Z" submitted and got 0,
    "N" no submission. Read from the gradebook sheet «الكويزات» (status columns = headers with «حالة التسليم»)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    if "الكويزات" not in wb.sheetnames:
        return {}
    ws = wb["الكويزات"]
    hdr = [str(c.value or "") for c in ws[1]]
    scol = [i for i, h in enumerate(hdr) if "حالة التسليم" in h]
    main = openpyxl.load_workbook(path, data_only=True)[cfg["sheet"]]
    icfg = cfg.get("items")
    cols = [it["col"] for it in icfg] if icfg else list(range(8, 13))
    if len(scol) != len(cols):
        raise SystemExit(f"{cfg['section']}: submission columns {len(scol)} != items {len(cols)}")
    vals = {norm_name(r[2]): r for r in main.iter_rows(min_row=5, values_only=True) if r[2]}
    out = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r[0]:
            continue
        nm = norm_name(r[0]); g = vals.get(nm)
        codes = []
        for k, ci in enumerate(scol):
            st = r[ci] if ci < len(r) else None
            sub = st is not None and str(st).strip() not in ("", "No Submission", "محروم")
            v = num(g[cols[k]]) if g is not None else None
            codes.append("N" if not sub else ("Z" if v == 0 else "S"))
        out[nm] = codes
    return out


def build_ba(wb, wa, fb, fin_after, bonus, bonus_in, bonus_final, reason, raiseW, stepW, raiseX, stepX, extra, extra_reason):
    """Instructor-only: coursework and final BEFORE / each increase / AFTER (Fahad 2027-01-01)."""
    r2 = lambda x: round(x + 1e-9, 2)
    steps = []
    c = wb
    cancelled = bonus_in == "cancelled"
    if bonus:
        if cancelled:
            steps.append({"l": "البونص", "w": 0, "f": 0, "n": "مُلغى: المجموع معه أقل من 50", "nom": fmt(bonus)})
        elif bonus_in == "work":
            add = r2(min(60, c + bonus) - c); c += add
            n = "مُضاف لأعمال السنة"
            if add < bonus: n += " (الزائد عن 60 حُذف)"
            steps.append({"l": "بونص أعمال السنة", "w": fmt(add), "f": 0, "n": n})
        elif bonus_in == "final":
            steps.append({"l": "بونص أعمال السنة", "w": 0, "f": fmt(bonus_final), "n": "أعمال السنة كاملة 60 فأُضيف للنهائي"})
    for lab, aw, ax in (("رفع المجموع إلى 60", raiseW, raiseX), ("نقل التقدير للتالي", stepW, stepX)):
        if cancelled or not (aw or ax): continue
        add = r2(min(60, c + (aw or 0)) - c); c += add
        n = "أعمال السنة أولًا ثم النهائي"
        if add < (aw or 0): n += " (الزائد عن 60 حُذف)"
        steps.append({"l": lab, "w": fmt(add), "f": fmt(ax or 0), "n": n})
    if extra and fb is not None:
        steps.append({"l": "بونص إضافي", "w": 0, "f": fmt(extra), "n": extra_reason or "بأمر أ. فهد"})
    fa = None
    if fb is not None and fin_after is not None:
        fa_raw = r2(fin_after + (bonus_final or 0))
        fa = min(40, fa_raw)
        calc = r2(fb + sum(st["f"] for st in steps))
        assert abs(calc - fa_raw) < 0.01, (fb, calc, fa_raw, steps)
        if fa < fa_raw:
            steps.append({"l": "الزائد عن 40 يُحذف", "w": 0, "f": fmt(r2(fa - fa_raw)), "n": ""})
    assert abs(r2(c) - r2(wa)) < 0.01, (wb, c, wa, steps)
    return {"wb": fmt(wb), "wa": fmt(wa), "fb": fmt(fb), "fa": fmt(fa), "steps": steps}


def derive(sid):
    k = hashlib.pbkdf2_hmac("sha256", sid.encode(), SALT, ITERATIONS, dklen=64)
    return k[:32].hex(), k[32:]


def main():
    cfg = json.load(open(os.path.join(HERE, "sections.json"), encoding="utf-8"))
    global SHOW_FINAL
    SHOW_FINAL = bool(cfg.get("show_final", False))
    students = {}
    for sec in cfg["sections"]:
        for sid, rec in read_section(sec).items():
            students.setdefault(sid, []).append(rec)
    records = {}
    for sid, recs in students.items():
        tag, key = derive(sid)
        nonce = os.urandom(12)
        ct = AESGCM(key).encrypt(nonce, json.dumps(recs, ensure_ascii=False).encode(), None)
        records[tag] = base64.b64encode(nonce + ct).decode()
    # Instructor view: password comes from the environment, never stored in files.
    pw = os.environ.get("INSTRUCTOR_PW")
    inst = None
    if not pw:
        raise SystemExit("INSTRUCTOR_PW is required (otherwise the instructor view is lost)")
    if pw:
        isalt = os.urandom(16)
        ik = hashlib.pbkdf2_hmac("sha256", pw.encode(), isalt, INST_ITER, dklen=32)
        n2 = os.urandom(12)
        ict = AESGCM(ik).encrypt(n2, json.dumps(INSTRUCTOR, ensure_ascii=False).encode(), b"instructor-v1")
        inst = {"salt": base64.b64encode(isalt).decode(), "iterations": INST_ITER,
                "blob": base64.b64encode(n2 + ict).decode()}
    import time
    version = time.strftime("%Y%m%d%H%M%S", time.gmtime()) + "-" + os.urandom(3).hex()  # new id each build (live-update check)
    payload = {
        "version": version,
        "instructorData": inst,
        "title": cfg["site_title"], "instructor": cfg["instructor"],
        "updated": cfg["updated"], "iterations": ITERATIONS,
        "salt": SALT.decode(), "records": records,
    }
    tpl = open(os.path.join(HERE, "template.html"), encoding="utf-8").read()
    html = tpl.replace("/*__DATA__*/null", json.dumps(payload, ensure_ascii=False))
    open(os.path.join(HERE, "index.html"), "w", encoding="utf-8").write(html)
    open(os.path.join(HERE, "version.json"), "w", encoding="utf-8").write(json.dumps({"v": version}))
    print(f"version {version}")
    print(f"index.html written: {len(records)} students, {len(cfg['sections'])} section(s)")


if __name__ == "__main__":
    sys.exit(main())
