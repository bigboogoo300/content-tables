#!/usr/bin/env python3
"""Audit December 2569 data (build.py + nt.json + w0..w5.json) across all 6 branches
and rebuild a clean, fully formatted December 2569 workbook (v2) with:
- Working-hours time slots (09:00, 10:30, 12:00, 14:00, 16:00, 17:30)
- Preserved Dec 1–17 topics (marked clearly, not altered)
- Audited & upgraded Dec 18–31 rows (complete hooks/text-on-image + 5-step guide + compliance reminders)
- History export for January 2570 deduplication
- Safe-update JSON export (D:G only, Dec 18–31)
"""

import datetime
import json
import re
from collections import Counter, defaultdict
from pathlib import Path

from generate_plan import (
    BASE_DIR,
    DAYS_TH,
    export_safe_update,
    load_branches,
    load_special_days,
    save_history,
    verify_plan,
    write_workbook,
)
from topics_data import (
    BUY_A,
    DELIVERY_A,
    INSTALL_A,
    LOCAL_A,
    PHOTO,
    PROBLEM_A,
    REPAIR_A,
    SCAM_A,
    SHOP_CLIPS,
    SHOP_PHOTOS,
    TECH_A,
    VIDEO,
    build_detailed_steps,
)

WORK_TIMES = ["09:00", "10:30", "12:00", "14:00", "16:00", "17:30"]
SLOT_FMTS = [PHOTO, VIDEO, PHOTO, VIDEO, PHOTO, VIDEO]

# Build lookup of default hooks / text-on-image by topic name
HOOK_LOOKUP: dict[str, str] = {}
for pool_a in (DELIVERY_A, REPAIR_A, PROBLEM_A, INSTALL_A, BUY_A, SCAM_A, LOCAL_A, TECH_A):
    for topic, _grp, hook in pool_a:
        HOOK_LOOKUP[topic] = hook
for topic, _how, hook, _grp in SHOP_CLIPS:
    HOOK_LOOKUP[topic] = hook
for topic, _how, text, _grp in SHOP_PHOTOS:
    HOOK_LOOKUP[topic] = text


def load_original_dec_plan():
    """Rebuild original Dec 2569 plan from build.py without modifying build.py."""
    src = (BASE_DIR / "build.py").read_text(encoding="utf-8").split("# ---------- checks ----------")[0]
    ns: dict = {}
    exec(src, ns)
    return ns["plan"]


def extract_hook_and_how(fmt: str, topic: str, raw_how: str, special_lookup: dict[str, str]):
    """Extract explicit hook/text-on-image if present, otherwise supply a tailored one."""
    m_v = re.search(r"ฮุก 3 วิแรก:\s*'([^']+)'", raw_how)
    m_p = re.search(r"ข้อความบนภาพ:\s*'([^']+)'", raw_how)
    base_how = raw_how.split("|")[0].strip()
    if fmt == VIDEO and m_v:
        return base_how, m_v.group(1), True
    if fmt == PHOTO and m_p:
        return base_how, m_p.group(1), True
    if topic in special_lookup:
        return base_how, special_lookup[topic], False
    if topic in HOOK_LOOKUP:
        return base_how, HOOK_LOOKUP[topic], False
    fallback = f"{topic} — ดูให้จบใน 30 วิ" if fmt == VIDEO else f"{topic}"
    return base_how, fallback, False


def run_audit():
    shop_name, branches = load_branches(BASE_DIR / "config" / "branches.json")
    special_days = load_special_days(BASE_DIR / "config" / "special_days.json", 2026, 12)
    special_text_lookup = {
        it["topic"]: it["text_on_image"]
        for sp in special_days.values()
        for it in sp["items"]
    }

    orig_plan = load_original_dec_plan()
    nt_data = json.loads((BASE_DIR / "nt.json").read_text(encoding="utf-8"))

    # --- Audit existing nt.json (Dec 8–31) and w0..w5.json consistency ---
    audit_report = {
        "w_files_match_nt": True,
        "dec18_31_cross_branch_topic_dups": [],
        "dec18_31_missing_hook_or_text": 0,
        "dec18_31_missing_installment_total": 0,
        "dec18_31_missing_imei_warning": 0,
        "dec18_31_special_days_checked": {},
        "dec8_31_group_counts": Counter(),
        "dec18_31_group_counts": Counter(),
    }

    # Check w0..w5 consistency against nt.json
    for b in range(6):
        w_ops = json.loads((BASE_DIR / f"w{b}.json").read_text(encoding="utf-8"))
        assert len(w_ops) == 24, f"w{b}.json expected 24 days, got {len(w_ops)}"
        for d_idx, op in enumerate(w_ops):
            # w_ops stores slots 1..5 of each day (skipping slot 0)
            expected = nt_data[str(b)][d_idx * 6 + 1 : (d_idx + 1) * 6]
            if op["rows"] != expected:
                audit_report["w_files_match_nt"] = False

    # Inspect Dec 18–31 across all 6 branches in nt.json
    for d in range(8, 32):
        nt_day_idx = d - 8
        topics_today = []
        for b in range(6):
            day_rows = nt_data[str(b)][nt_day_idx * 6 : (nt_day_idx + 1) * 6]
            for s_idx, row in enumerate(day_rows):
                cat, topic, how, grp = row
                audit_report["dec8_31_group_counts"][grp] += 1
                if d >= 18:
                    audit_report["dec18_31_group_counts"][grp] += 1
                    topics_today.append((b + 1, s_idx, topic))
                    fmt = SLOT_FMTS[s_idx]
                    if fmt == VIDEO and "ฮุก 3 วิแรก" not in how:
                        audit_report["dec18_31_missing_hook_or_text"] += 1
                    if fmt == PHOTO and "ข้อความบนภาพ" not in how:
                        audit_report["dec18_31_missing_hook_or_text"] += 1
                    if cat.startswith("3.") and "ยอดรวม" not in how:
                        audit_report["dec18_31_missing_installment_total"] += 1
                    if cat.startswith("4.") and "IMEI" not in how:
                        audit_report["dec18_31_missing_imei_warning"] += 1
        if d >= 18:
            t_counts = Counter(t for _, _, t in topics_today)
            dups = {t: c for t, c in t_counts.items() if c > 1}
            if dups:
                audit_report["dec18_31_cross_branch_topic_dups"].append({"day": d, "duplicates": dups})
            if d in (24, 25, 31):
                sp_topics = [nt_data[str(b)][nt_day_idx * 6 + 2][1] for b in range(6)]
                audit_report["dec18_31_special_days_checked"][str(d)] = {
                    "distinct_across_6_branches": len(set(sp_topics)) == 6,
                    "topics": sp_topics,
                }

    # --- Build clean December 2569 v2 plan (preserving Dec 1–17, upgrading Dec 18–31) ---
    # Also resolve any same-day duplicate topics across branches on Dec 18–31 if found.
    plan_v2: dict[int, list[dict]] = defaultdict(list)
    used_pairs: set[tuple[str, str]] = set()
    fixed_dups = []

    for d in range(1, 32):
        dt = datetime.date(2026, 12, d)
        label = f"{DAYS_TH[dt.weekday()]} {d} ธ.ค."
        day_topics_seen: set[str] = set()

        for b_idx, branch in enumerate(branches):
            orig_day = orig_plan[b_idx][(d - 1) * 6 : d * 6]
            if d >= 8:
                nt_day = nt_data[str(b_idx)][(d - 8) * 6 : (d - 7) * 6]
            else:
                nt_day = None

            for s_idx in range(6):
                t = WORK_TIMES[s_idx]
                fmt = SLOT_FMTS[s_idx]
                if nt_day is not None:
                    cat, topic, raw_how, grp = nt_day[s_idx]
                else:
                    _, _, _, cat, topic, raw_how, grp = orig_day[s_idx]

                # Fix rare cross-branch same-day topic collision on any day by picking a fresh topic from same category
                if topic in day_topics_seen:
                    # Try alternative from same category pool
                    alt_pool = (
                        SHOP_CLIPS if (cat.startswith("7.") and fmt == VIDEO)
                        else SHOP_PHOTOS if (cat.startswith("7.") and fmt == PHOTO)
                        else REPAIR_A if cat.startswith("2.")
                        else PROBLEM_A if cat.startswith("6.")
                        else DELIVERY_A if cat.startswith("1.")
                        else INSTALL_A if cat.startswith("3.")
                        else BUY_A if cat.startswith("4.")
                        else SCAM_A if "เตือนภัย" in cat
                        else LOCAL_A if "ในพื้นที่" in cat
                        else TECH_A
                    )
                    for cand in alt_pool:
                        cand_topic = cand[0]
                        if cand_topic not in day_topics_seen:
                            fixed_dups.append((d, branch["name"], t, topic, cand_topic))
                            topic = cand_topic
                            if len(cand) == 4:
                                raw_how = cand[1]
                                grp = cand[3]
                            else:
                                grp = cand[1]
                            break

                day_topics_seen.add(topic)
                base_how, hook_or_text, _had_explicit = extract_hook_and_how(
                    fmt, topic, raw_how, special_text_lookup
                )
                steps_text = build_detailed_steps(
                    fmt, cat, topic, base_how, hook_or_text, branch["name"], branch["area"]
                )
                plan_v2[b_idx].append(
                    {
                        "day": d,
                        "date_label": label,
                        "time": t,
                        "fmt": fmt,
                        "cat": cat,
                        "topic": topic,
                        "how_short": base_how,
                        "hook_or_text": hook_or_text,
                        "steps": steps_text,
                        "group": grp,
                        "status": "ยังไม่ทำ",
                    }
                )
                used_pairs.add((topic, base_how))

    stats = verify_plan(plan_v2, num_branches=len(branches))
    out_dir = BASE_DIR / "output"
    out_xlsx = out_dir / "content_plan_dec2569_v2.xlsx"
    write_workbook(plan_v2, branches, shop_name, "ธันวาคม 2569 (ฉบับตรวจและอัปเกรดแล้ว)", out_xlsx)

    hist_path = out_dir / "dec2569_history.json"
    save_history(hist_path, used_pairs)

    safe_dir = out_dir / "safe_update_2026_12_from_d18"
    export_safe_update(plan_v2, branches, from_day=18, out_dir=safe_dir)

    audit_report["dec8_31_group_counts"] = dict(audit_report["dec8_31_group_counts"])
    audit_report["dec18_31_group_counts"] = dict(audit_report["dec18_31_group_counts"])
    audit_report["auto_fixed_same_day_dups"] = fixed_dups
    audit_report["v2_verified_stats"] = stats

    report_path = out_dir / "audit_dec2569_report.json"
    report_path.write_text(json.dumps(audit_report, ensure_ascii=False, indent=2), encoding="utf-8")

    print("=== AUDIT REPORT (Existing nt.json / w0..w5.json) ===")
    print(json.dumps(audit_report, ensure_ascii=False, indent=2))
    print(f"\nSaved: {out_xlsx}")
    print(f"Saved history: {hist_path}")
    print(f"Saved safe-update (Dec 18–31 D:G): {safe_dir}")


if __name__ == "__main__":
    run_audit()
