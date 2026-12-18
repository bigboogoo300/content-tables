#!/usr/bin/env python3
"""Unified Local Community Engagement Marketing Plan Generator for Nut-Mobile (6 branches).

Runs in parallel with phone-shop-content/generate_plan.py using the exact same
A:K table layout and 9-tab structure, scheduled at 10:00 and 15:00 so it never
collides with the main 6-post daily sales/repair slots (09:00, 10:30, 12:00, 14:00, 16:00, 17:30).
"""

import argparse
import calendar
import datetime
import json
import math
import random
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from community_data import (
    ALL,
    COMMUNITY_CAT,
    COMMUNITY_POOLS,
    OLD,
    PHOTO,
    TEEN,
    VIDEO,
    WORK,
    build_community_steps,
)

BASE_DIR = Path(__file__).resolve().parent
SHARED_BRANCHES = BASE_DIR.parent / "phone-shop-content" / "config" / "branches.json"

DAYS_TH = ["จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส.", "อา."]
MONTHS_TH = [
    "",
    "มกราคม",
    "กุมภาพันธ์",
    "มีนาคม",
    "เมษายน",
    "พฤษภาคม",
    "มิถุนายน",
    "กรกฎาคม",
    "สิงหาคม",
    "กันยายน",
    "ตุลาคม",
    "พฤศจิกายน",
    "ธันวาคม",
]
MONTHS_TH_SHORT = [
    "",
    "ม.ค.",
    "ก.พ.",
    "มี.ค.",
    "เม.ย.",
    "พ.ค.",
    "มิ.ย.",
    "ก.ค.",
    "ส.ค.",
    "ก.ย.",
    "ต.ค.",
    "พ.ย.",
    "ธ.ค.",
]

# Distinct pastel palette for Community slots (10:00 teal, 15:00 coral)
COMMUNITY_TIME_STYLES = {
    "10:00": ("E3F6F3", "ADE5DC"),  # soft teal
    "15:00": ("FDF0E9", "F9CDB7"),  # soft coral/peach
}

STATUS_OPTIONS = ["ยังไม่ทำ", "เตรียมแล้ว", "โพสต์แล้ว", "สลับหัวข้อ"]


def load_branches(config_path: Path):
    data = json.loads(config_path.read_text(encoding="utf-8"))
    return data["shop_name"], data["branches"]


def load_special_days(config_path: Path, year: int, month: int):
    data = json.loads(config_path.read_text(encoding="utf-8"))
    key = f"{year:04d}-{month:02d}"
    return {int(d): v for d, v in data.get(key, {}).items()}


def load_history(history_path: Path | None):
    if not history_path or not history_path.exists():
        return set()
    return {tuple(x) for x in json.loads(history_path.read_text(encoding="utf-8"))}


def save_history(history_path: Path, pairs: set[tuple[str, str]]):
    history_path.parent.mkdir(parents=True, exist_ok=True)
    history_path.write_text(
        json.dumps(sorted(list(pairs)), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


class CommunityPicker:
    """Draws non-repeating community engagement activities across 6 branches."""

    def __init__(self, seed: int, exclude_pairs: set[tuple[str, str]]):
        self.rng = random.Random(seed)
        self.exclude_pairs = set(exclude_pairs)
        self.remaining: dict[str, list[tuple[str, str, str, str, str]]] = {}
        self.last_topic: dict[tuple[str, int], str | None] = defaultdict(lambda: None)
        self.wraps = Counter()
        for pool in COMMUNITY_POOLS:
            self.remaining[pool] = self._build_pool_items(pool)

    def _build_pool_items(self, pool: str):
        A, B = COMMUNITY_POOLS[pool]
        items = [(topic, how, hook, cta, grp) for (topic, grp, hook, cta) in A for how in B]
        fresh = [x for x in items if (x[0], x[1]) not in self.exclude_pairs]
        stale = [x for x in items if (x[0], x[1]) in self.exclude_pairs]
        self.rng.shuffle(fresh)
        self.rng.shuffle(stale)
        return fresh + stale

    def take(self, pool: str, branch_idx: int, day_topics: set[str], day_pairs: set[tuple[str, str]]):
        lst = self.remaining[pool]
        if not lst:
            lst[:] = self._build_pool_items(pool)
            self.wraps[pool] += 1

        pick = None
        for i, (topic, how, hook, cta, grp) in enumerate(lst):
            if (
                topic not in day_topics
                and (topic, how) not in day_pairs
                and topic != self.last_topic[(pool, branch_idx)]
            ):
                pick = i
                break
        if pick is None:
            for i, (topic, how, hook, cta, grp) in enumerate(lst):
                if topic not in day_topics and (topic, how) not in day_pairs:
                    pick = i
                    break
        if pick is None:
            extra = self._build_pool_items(pool)
            for cand in extra:
                if cand[0] not in day_topics and (cand[0], cand[1]) not in day_pairs:
                    lst.append(cand)
                    pick = len(lst) - 1
                    self.wraps[pool] += 1
                    break
        if pick is None:
            pick = 0

        topic, how, hook, cta, grp = lst.pop(pick)
        self.last_topic[(pool, branch_idx)] = topic
        day_topics.add(topic)
        day_pairs.add((topic, how))
        return topic, how, hook, cta, grp


def generate_community_plan(
    year: int,
    month: int,
    branches: list[dict],
    special_days: dict[int, dict],
    start_day: int = 1,
    end_day: int | None = None,
    exclude_pairs: set[tuple[str, str]] | None = None,
):
    num_days = calendar.monthrange(year, month)[1]
    end_day = min(end_day or num_days, num_days)
    seed = year * 100 + month + 999
    picker = CommunityPicker(seed=seed, exclude_pairs=exclude_pairs or set())

    plan: dict[int, list[dict]] = defaultdict(list)
    used_pairs: set[tuple[str, str]] = set()
    m_short = MONTHS_TH_SHORT[month]

    # Morning 10:00 (รูป/โพล): rotate Poll, Alert, Help, Neighbor
    # Afternoon 15:00 (วิดีโอ/กิจกรรม): rotate Neighbor, Help, Story, Event (heavier Event/Help on weekends!)
    for d in range(start_day, end_day + 1):
        dt = datetime.date(year, month, d)
        is_weekend = dt.weekday() in (5, 6)
        label = f"{DAYS_TH[dt.weekday()]} {d} {m_short}"
        day_topics: set[str] = set()
        day_pairs: set[tuple[str, str]] = set()

        if d in special_days:
            for item in special_days[d]["items"]:
                day_topics.add(item["topic"])

        for b_idx, branch in enumerate(branches):
            k = d + b_idx
            morning_pool = ["poll_p", "alert_p", "help_p", "neighbor_p", "story_p"][k % 5]
            if is_weekend:
                afternoon_pool = ["event_v", "help_v", "neighbor_v", "story_v"][k % 4]
            else:
                afternoon_pool = ["neighbor_v", "help_v", "story_v", "poll_v", "alert_v", "event_v"][k % 6]

            slots = [
                ("10:00", PHOTO, morning_pool),
                ("15:00", VIDEO, afternoon_pool),
            ]

            for t, fmt, pool in slots:
                if t == "10:00" and d in special_days:
                    sp = special_days[d]
                    item = sp["items"][b_idx]
                    cat = sp["category"]
                    topic = item["topic"]
                    hook = item["hook"]
                    cta = item["cta"]
                    grp = item["group"]
                    how_short = "รูป/การ์ดหรือกิจกรรมหน้าร้านพิเศษประจำวันชุมชน ใส่ชื่อสาขาชัด"
                    steps_text = build_community_steps(
                        fmt, cat, topic, how_short, hook, cta, branch["name"], branch["area"]
                    )
                    plan[b_idx].append(
                        {
                            "day": d,
                            "date_label": label,
                            "time": t,
                            "fmt": fmt,
                            "cat": cat,
                            "topic": topic,
                            "how_short": how_short,
                            "hook": hook,
                            "cta": cta,
                            "steps": steps_text,
                            "group": grp,
                            "status": "ยังไม่ทำ",
                        }
                    )
                    used_pairs.add((topic, how_short))
                    continue

                topic, how_short, hook, cta, grp = picker.take(pool, b_idx, day_topics, day_pairs)
                cat = COMMUNITY_CAT[pool]
                steps_text = build_community_steps(
                    fmt, cat, topic, how_short, hook, cta, branch["name"], branch["area"]
                )
                plan[b_idx].append(
                    {
                        "day": d,
                        "date_label": label,
                        "time": t,
                        "fmt": fmt,
                        "cat": cat,
                        "topic": topic,
                        "how_short": how_short,
                        "hook": hook,
                        "cta": cta,
                        "steps": steps_text,
                        "group": grp,
                        "status": "ยังไม่ทำ",
                    }
                )
                used_pairs.add((topic, how_short))

    return plan, used_pairs, dict(picker.wraps)


def verify_community_plan(plan: dict[int, list[dict]], num_branches: int = 6):
    n_rows = len(plan[0])
    assert n_rows % 2 == 0, f"Expected multiple of 2 rows/branch, got {n_rows}"
    n_days = n_rows // 2

    for b in range(num_branches):
        assert len(plan[b]) == n_rows
        for d_idx in range(n_days):
            day_rows = plan[b][d_idx * 2 : (d_idx + 1) * 2]
            assert day_rows[0]["fmt"] == PHOTO and day_rows[1]["fmt"] == VIDEO
            assert day_rows[0]["time"] == "10:00" and day_rows[1]["time"] == "15:00"
            for r in day_rows:
                assert "คำถามชวนคอมเมนต์ / CTA:" in r["steps"]
                if r["fmt"] == VIDEO:
                    assert "ฮุก 3 วิแรก:" in r["steps"]
                else:
                    assert "ข้อความบนภาพ:" in r["steps"]

    # Strict cross-branch same-day uniqueness (all 12 daily posts distinct)
    for d_idx in range(n_days):
        topics_today = [plan[b][d_idx * 2 + s]["topic"] for b in range(num_branches) for s in range(2)]
        assert len(topics_today) == len(set(topics_today)), f"Duplicate topics on day idx {d_idx}"

    groups = Counter(r["group"] for b in range(num_branches) for r in plan[b])
    cats = Counter(r["cat"] for b in range(num_branches) for r in plan[b])
    return {
        "days": n_days,
        "rows_per_branch": n_rows,
        "total_posts": n_rows * num_branches,
        "same_day_topic_dups": 0,
        "groups": dict(groups),
        "categories": dict(cats),
    }


def _estimate_row_height(text: str, col_width: int = 62) -> float:
    if not text:
        return 24
    total_lines = sum(max(1, math.ceil(len(p) / max(1, col_width - 4))) for p in str(text).split("\n"))
    return max(28, min(165, total_lines * 15.5 + 10))


def write_community_workbook(
    plan: dict[int, list[dict]],
    branches: list[dict],
    shop_name: str,
    title_period: str,
    out_path: Path,
):
    wb = Workbook()

    FONT_NAME = "Sarabun"
    f_title = Font(name=FONT_NAME, bold=True, size=14, color="0F5132")
    f_sec = Font(name=FONT_NAME, bold=True, size=11, color="0F5132")
    f_hdr = Font(name=FONT_NAME, bold=True, size=11, color="FFFFFF")
    f_bold = Font(name=FONT_NAME, bold=True, size=10)
    f_reg = Font(name=FONT_NAME, size=10)
    f_muted = Font(name=FONT_NAME, size=10, color="888888")
    f_video = Font(name=FONT_NAME, bold=True, size=10, color="B45309")
    f_photo = Font(name=FONT_NAME, bold=True, size=10, color="0F766E")

    fill_hdr = PatternFill("solid", fgColor="145A4A")  # deep emerald teal header
    fill_subhdr = PatternFill("solid", fgColor="D1FAE5")
    fill_sec = PatternFill("solid", fgColor="FEF3C7")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    wrap_top = Alignment(wrap_text=True, vertical="top")
    wrap_center = Alignment(wrap_text=True, vertical="center", horizontal="center")
    wrap_vcenter = Alignment(wrap_text=True, vertical="center")

    thin_gray = Side(style="thin", color="D9D9D9")
    med_dark = Side(style="medium", color="334155")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_day_top = Border(left=thin_gray, right=thin_gray, top=med_dark, bottom=thin_gray)

    # ==================== TAB 1: คู่มือชุมชน 6 สาขา ====================
    ws = wb.active
    ws.title = "คู่มือชุมชน 6 สาขา"
    r = 1

    def put_row(row_idx, vals, font=None, fill=None, height=None):
        for i, v in enumerate(vals):
            c = ws.cell(row=row_idx, column=i + 1, value=v)
            c.alignment = wrap_top
            c.font = font or f_reg
            if fill:
                c.fill = fill
            c.border = border_cell
        if height:
            ws.row_dimensions[row_idx].height = height

    ws.merge_cells("A1:F1")
    ws.cell(
        row=1,
        column=1,
        value=f"คู่มือการตลาดปฏิสัมพันธ์กับชุมชน ({shop_name} 6 สาขา) — {title_period}",
    ).font = f_title
    ws.cell(row=1, column=1).alignment = wrap_vcenter
    ws.row_dimensions[1].height = 30
    r = 2

    put_row(
        r,
        [
            "เป้าหมายหลัก",
            "ทำให้แต่ละสาขาเป็น 'เพื่อนบ้านที่พึ่งพาได้ในอำเภอ' สร้างความคุ้นเคย การบอกต่อ และยอดคอมเมนต์/แชร์จากคนในพื้นที่จริง (เน้นความจริงใจ ไม่ขายตรงแข็ง ๆ)",
        ],
        height=34,
    )
    ws.cell(row=r, column=1).font = f_bold
    ws.merge_cells(f"B{r}:F{r}")
    r += 1
    put_row(
        r,
        [
            "การจัดเวลาคู่ขนานตารางหลัก",
            "ทำวันละ 2 งาน/สาขา เวลา 10:00 น. (รูป/โพลชวนคุย) และ 15:00 น. (วิดีโอ/กิจกรรมหน้าร้าน-ลงพื้นที่) ไม่ชนกับตารางขายหลัก (09:00, 10:30, 12:00, 14:00, 16:00, 17:30) และทั้ง 6 สาขาไม่ซ้ำหัวข้อกันในวันเดียวกัน",
        ],
        height=38,
    )
    ws.cell(row=r, column=1).font = f_bold
    ws.merge_cells(f"B{r}:F{r}")
    r += 2

    ws.merge_cells(f"A{r}:F{r}")
    put_row(r, ["1) 6 เสาหลักการตลาดปฏิสัมพันธ์กับชุมชน"], f_sec, fill_sec, 24)
    r += 1
    put_row(r, ["เสาหลัก", "เป้าหมายชุมชน", "ตัวอย่างกิจกรรม/โพสต์", "ช่องทางหลัก", "กลุ่มเป้าหมายหลัก", "หัวใจความสำเร็จ"], f_hdr, fill_hdr, 24)
    r += 1
    pillars = [
        ["1. บริการฟรีและช่วยเหลือชุมชน", "ให้คนพื้นที่กล้าเดินเข้าร้านและบอกต่อปากต่อปาก", "เป่าฝุ่นฟรี / คลินิกผู้สูงอายุ / จุดชาร์จไฟฟรีไรเดอร์", "Facebook เพจสาขา + ป้ายหน้าร้าน", "ผู้สูงอายุ + ทุกกลุ่ม", "ช่วยด้วยความเต็มใจ ห้ามยัดเยียดขายของ"],
        ["2. รีวิวของดีและเชื่อมร้านเพื่อนบ้าน", "สร้างเครือข่ายพันธมิตรร้านค้าในย่านเดียวกัน", "เปิดฝากร้านฟรี / พากินร้านข้างเคียง / รีวิวตลาดนัด", "Facebook + กลุ่มชุมชนอำเภอ", "วัยทำงาน + วัยรุ่น", "ขออนุญาตและแท็กเพจร้านเพื่อนบ้านทุกครั้ง"],
        ["3. ข่าวสารและเตือนภัยคนในพื้นที่", "ทำให้เพจสาขาเป็นแหล่งข้อมูลที่คนพื้นที่กดติดตาม", "ฝนตก–รถติด / เบอร์ฉุกเฉิน / เตือนภัย LINE ปลอม", "Facebook + LINE กลุ่มครอบครัว", "ผู้สูงอายุ + ทุกกลุ่ม", "ข้อมูลจริงมีแหล่งที่มา งดข่าวลือและการเมือง"],
        ["4. กิจกรรมชวนคุย โหวต และเกมลูกเพจ", "เพิ่มยอดคอมเมนต์ แชร์ และดันการมองเห็นเพจ", "โพลร้านอร่อย / ทายมุมในอำเภอ / Q&A ช่างตอบฟรี", "Facebook + TikTok", "ทุกกลุ่ม + วัยรุ่น", "ตอบคอมเมนต์ทุกคนภายใน 1 ชม. แบบเพื่อนบ้าน"],
        ["5. ร่วมงานชุมชน งานบุญ และโรงเรียน", "สร้างภาพจำแบรนด์ที่อยู่คู่ชุมชนจริง", "ออกบูธเช็กเครื่องตลาดนัด / สนับสนุนงานวันเด็ก–กีฬา", "ออฟไลน์ + Facebook อัลบั้ม/Reels", "ทุกกลุ่ม", "แต่งกายสุภาพมีโลโก้ร้าน ขออนุญาตก่อนถ่ายเด็ก/ชาวบ้าน"],
        ["6. เรื่องราวคนในพื้นที่และทีมสาขา", "ให้คนแถวบ้านจำหน้าพนักงานและไว้ใจเหมือนคนกันเอง", "แนะนำทีมช่าง / คุยกับไรเดอร์–แม่ค้า / เบื้องหลังเปิดร้าน", "TikTok + Reels + Facebook", "ทุกกลุ่ม", "เป็นธรรมชาติ จริงใจ ไม่ประดิษฐ์เกินจริง"],
    ]
    for pv in pillars:
        put_row(r, pv, height=38)
        ws.cell(row=r, column=1).font = f_bold
        r += 1
    r += 1

    ws.merge_cells(f"A{r}:F{r}")
    put_row(r, ["2) ช่วงเวลาทำงานปฏิสัมพันธ์ชุมชน (ไม่ชนตารางหลัก 6 โพสต์)"], f_sec, fill_sec, 24)
    r += 1
    put_row(r, ["เวลา", "ประเภท", "ลักษณะงาน", "เวลาที่ใช้ทำ", "เป้าหมายปฏิสัมพันธ์", "หมายเหตุ"], f_hdr, fill_hdr, 24)
    r += 1
    sched = [
        ["10:00", PHOTO, "โพลชวนโหวต / ข่าวพื้นที่ / เปิดฝากร้าน / ประกาศบริการฟรี", "10–15 นาที", "ยอดคอมเมนต์ + แชร์เข้ากลุ่มพื้นที่", "วันพิเศษชุมชนลงช่องนี้"],
        ["15:00", VIDEO, "คลิปสั้น 15–30 วิ / เดินรีวิวเพื่อนบ้าน / กิจกรรมหน้าร้าน-ตลาดนัด", "15–20 นาที", "ยอดดูคนพื้นที่ + คนเดินแวะหน้าร้าน", "เสาร์–อาทิตย์เน้นกิจกรรมชุมชน"],
    ]
    for sv in sched:
        put_row(r, sv, height=28)
        _, bg_badge = COMMUNITY_TIME_STYLES[sv[0]]
        ws.cell(row=r, column=1).fill = PatternFill("solid", fgColor=bg_badge)
        ws.cell(row=r, column=1).font = f_bold
        ws.cell(row=r, column=1).alignment = wrap_center
        ws.cell(row=r, column=2).font = f_video if sv[1] == VIDEO else f_photo
        ws.cell(row=r, column=2).alignment = wrap_center
        r += 1
    r += 1

    def add_section(title, items):
        nonlocal r
        ws.merge_cells(f"A{r}:F{r}")
        put_row(r, [title], f_sec, fill_sec, 24)
        r += 1
        for k, v in items:
            ws.merge_cells(f"B{r}:F{r}")
            put_row(r, [k, v], height=28)
            ws.cell(row=r, column=1).font = f_bold
            r += 1
        r += 1

    add_section(
        "3) กติกาการคุยกับชุมชนและกลุ่มเฟซบุ๊กพื้นที่",
        [
            ("ตอบทุกคอมเมนต์", "เมื่อคนในพื้นที่มาคอมเมนต์ ให้ตอบกลับแบบเป็นกันเองและถามต่อ (เช่น 'ร้านนี้เด็ดจริงครับ เมนูไหนห้ามพลาด?') ห้ามปล่อยร้าง"),
            ("แชร์เข้ากลุ่มชุมชนอย่างสุภาพ", "แชร์เฉพาะโพสต์ที่มีประโยชน์ต่อคนในพื้นที่ (ข่าวเตือนภัย/พิกัด/บริการฟรี/ฝากร้าน) เคารพกฎแอดมินกลุ่ม ไม่โพสต์ขายตรงถี่ ๆ"),
            ("ข้อห้ามสำคัญ", "ห้ามยุ่งเรื่องการเมือง/ดราม่าท้องถิ่น ห้ามวิจารณ์ร้านอื่น ห้ามถ่ายหน้าเด็กหรือชาวบ้านโดยไม่ได้รับอนุญาต และห้ามโชว์ข้อมูลส่วนตัว/IMEI"),
        ],
    )
    add_section(
        "4) ตัวชี้วัดผลชุมชนประจำสัปดาห์ (รายงานทุกวันอาทิตย์ควบคู่ตารางหลัก)",
        [
            ("1. ยอดคอมเมนต์ + แชร์", "ดูว่าโพสต์ไหนคนในอำเภอคุยด้วยและแชร์ต่อมากที่สุด เพื่อทำซ้ำในเดือนถัดไป"),
            ("2. จำนวนคนแวะบริการฟรี/รับของที่ระลึก", "จดจำนวนคนที่เดินเข้าร้านจากโพสต์บริการฟรีหรือกิจกรรมหน้าร้าน"),
            ("3. เครือข่ายร้านเพื่อนบ้าน", "จำนวนร้านข้างเคียง/ชุมชน/โรงเรียนที่ได้ร่วมรีวิวหรือร่วมกิจกรรมในสัปดาห์นั้น"),
        ],
    )

    for col, w in zip("ABCDEF", [28, 34, 34, 24, 22, 36]):
        ws.column_dimensions[col].width = w

    # ==================== TABS 2–7: สาขา 1 – สาขา 6 ====================
    headers = [
        "วันที่",
        "เวลา",
        "ประเภท",
        "หมวด",
        "หัวข้อ",
        "วิธีทำ / ขั้นตอนละเอียด",
        "กลุ่มเป้าหมาย",
        "สถานะ",
        "ผู้รับผิดชอบ",
        "ลิงก์โพสต์",
        "หมายเหตุ",
    ]
    col_widths = [13, 8, 13, 28, 34, 62, 13, 13, 14, 22, 22]

    for b_idx, branch in enumerate(branches):
        s = wb.create_sheet(branch["name"])
        rows = plan[b_idx]
        last_row = 2 + len(rows)

        s.merge_cells("A1:K1")
        s.cell(
            row=1,
            column=1,
            value=f"{branch['name']} — แผนการตลาดปฏิสัมพันธ์กับชุมชน {title_period} (วันละ 2 งาน: 10:00 รูป/โพล + 15:00 วิดีโอ/กิจกรรม)",
        ).font = f_title
        s.cell(row=1, column=1).alignment = wrap_vcenter
        s.row_dimensions[1].height = 28

        for i, h in enumerate(headers):
            c = s.cell(row=2, column=i + 1, value=h)
            c.font = f_hdr
            c.fill = fill_hdr
            c.alignment = wrap_center
            c.border = border_cell
        s.row_dimensions[2].height = 26

        for j, item in enumerate(rows):
            rr = j + 3
            is_day_start = (j % 2 == 0)
            row_bg_hex, badge_bg_hex = COMMUNITY_TIME_STYLES[item["time"]]
            row_fill = PatternFill("solid", fgColor=row_bg_hex)
            badge_fill = PatternFill("solid", fgColor=badge_bg_hex)
            cur_border = border_day_top if is_day_start else border_cell

            vals = [
                item["date_label"],
                item["time"],
                item["fmt"],
                item["cat"],
                item["topic"],
                item["steps"],
                item["group"],
                item["status"],
                None,
                None,
                None,
            ]
            for i, v in enumerate(vals):
                c = s.cell(row=rr, column=i + 1, value=v)
                c.border = cur_border
                c.fill = row_fill
                if i == 0:
                    c.font = f_bold if is_day_start else f_muted
                    c.alignment = wrap_center
                elif i == 1:
                    c.font = f_bold
                    c.fill = badge_fill
                    c.alignment = wrap_center
                elif i == 2:
                    c.font = f_video if v == VIDEO else f_photo
                    c.alignment = wrap_center
                elif i in (6, 7):
                    c.font = f_bold if i == 7 else f_reg
                    c.alignment = wrap_center
                elif i == 4:
                    c.font = f_bold
                    c.alignment = wrap_top
                else:
                    c.font = f_reg
                    c.alignment = wrap_top

            s.row_dimensions[rr].height = _estimate_row_height(item["steps"], col_width=62)

        for idx, w in enumerate(col_widths, start=1):
            s.column_dimensions[get_column_letter(idx)].width = w

        dv = DataValidation(
            type="list",
            formula1='"' + ",".join(STATUS_OPTIONS) + '"',
            allow_blank=True,
        )
        dv.promptTitle = "เลือกสถานะงานชุมชน"
        dv.prompt = "เลือก: ยังไม่ทำ / เตรียมแล้ว / โพสต์แล้ว / สลับหัวข้อ"
        s.add_data_validation(dv)
        dv.add(f"H3:H{last_row}")

        done_rule = FormulaRule(
            formula=['$H3="โพสต์แล้ว"'],
            font=Font(name=FONT_NAME, color="808080", strike=True),
        )
        s.conditional_formatting.add(f"A3:G{last_row}", done_rule)
        s.freeze_panes = "C3"

    # ==================== TAB 8: คลังไอเดียชุมชนสำรอง ====================
    ws_bank = wb.create_sheet("คลังไอเดียชุมชนสำรอง")
    ws_bank.merge_cells("A1:F1")
    ws_bank.cell(
        row=1,
        column=1,
        value="คลังไอเดียการตลาดปฏิสัมพันธ์กับชุมชนทั้ง 6 เสาหลัก (หยิบสลับใช้งานตามสถานการณ์พื้นที่ได้ทันที)",
    ).font = f_title
    ws_bank.row_dimensions[1].height = 28

    bank_headers = ["เสาหลักชุมชน", "ประเภท", "หัวข้อ", "ฮุก / ข้อความบนภาพ", "คำถามชวนคอมเมนต์ (CTA)", "กลุ่มเป้าหมาย"]
    for i, h in enumerate(bank_headers):
        c = ws_bank.cell(row=2, column=i + 1, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell
    ws_bank.row_dimensions[2].height = 24

    seen_bank = set()
    bank_rows = []
    for pool, (A, _B) in COMMUNITY_POOLS.items():
        fmt = VIDEO if pool.endswith("_v") else PHOTO
        cat = COMMUNITY_CAT[pool]
        for topic, grp, hook, cta in A:
            key = (cat, topic)
            if key in seen_bank:
                continue
            seen_bank.add(key)
            bank_rows.append((cat, "รูป/วิดีโอ", topic, hook, cta, grp))

    for idx, brow in enumerate(bank_rows, start=3):
        fill = fill_zebra if idx % 2 == 0 else None
        for i, val in enumerate(brow):
            c = ws_bank.cell(row=idx, column=i + 1, value=val)
            c.border = border_cell
            if fill:
                c.fill = fill
            c.font = f_bold if i == 2 else f_reg
            c.alignment = wrap_center if i in (1, 5) else wrap_top
        ws_bank.row_dimensions[idx].height = 30

    for col, w in zip("ABCDEF", [28, 12, 34, 40, 42, 14]):
        ws_bank.column_dimensions[col].width = w
    ws_bank.freeze_panes = "A3"

    # ==================== TAB 9: สรุปภาพรวม ====================
    ws_sum = wb.create_sheet("สรุปภาพรวม")
    ws_sum.merge_cells("A1:G1")
    ws_sum.cell(
        row=1,
        column=1,
        value=f"สรุปความคืบหน้าการตลาดปฏิสัมพันธ์กับชุมชน 6 สาขา — {title_period}",
    ).font = f_title
    ws_sum.row_dimensions[1].height = 28

    sum_headers = ["สาขา", "งานทั้งหมด", "ยังไม่ทำ", "เตรียมแล้ว", "โพสต์แล้ว", "สลับหัวข้อ", "% โพสต์แล้ว"]
    for i, h in enumerate(sum_headers):
        c = ws_sum.cell(row=3, column=i + 1, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell
    ws_sum.row_dimensions[3].height = 24

    for idx, branch in enumerate(branches):
        rr = 4 + idx
        bname = branch["name"]
        last_r = 2 + len(plan[idx])
        vals = [
            bname,
            f"=COUNTA('{bname}'!E3:E{last_r})",
            f"=COUNTIF('{bname}'!H3:H{last_r},\"ยังไม่ทำ\")",
            f"=COUNTIF('{bname}'!H3:H{last_r},\"เตรียมแล้ว\")",
            f"=COUNTIF('{bname}'!H3:H{last_r},\"โพสต์แล้ว\")",
            f"=COUNTIF('{bname}'!H3:H{last_r},\"สลับหัวข้อ\")",
            f"=IF(B{rr}=0,0,E{rr}/B{rr})",
        ]
        for i, v in enumerate(vals):
            c = ws_sum.cell(row=rr, column=i + 1, value=v)
            c.font = f_bold if i == 0 else f_reg
            c.alignment = wrap_center
            c.border = border_cell
            if i == 6:
                c.number_format = "0.0%"
        ws_sum.row_dimensions[rr].height = 24

    tot_r = 4 + len(branches)
    tot_vals = [
        "รวมทั้งหมด 6 สาขา",
        f"=SUM(B4:B{tot_r-1})",
        f"=SUM(C4:C{tot_r-1})",
        f"=SUM(D4:D{tot_r-1})",
        f"=SUM(E4:E{tot_r-1})",
        f"=SUM(F4:F{tot_r-1})",
        f"=IF(B{tot_r}=0,0,E{tot_r}/B{tot_r})",
    ]
    for i, v in enumerate(tot_vals):
        c = ws_sum.cell(row=tot_r, column=i + 1, value=v)
        c.font = f_bold
        c.fill = fill_subhdr
        c.alignment = wrap_center
        c.border = border_cell
        if i == 6:
            c.number_format = "0.0%"
    ws_sum.row_dimensions[tot_r].height = 26

    # Audience & Pillar breakdown
    aud_start = tot_r + 2
    ws_sum.merge_cells(f"A{aud_start}:C{aud_start}")
    c_aud = ws_sum.cell(row=aud_start, column=1, value="สัดส่วนกลุ่มเป้าหมาย (รวมทุกสาขา)")
    c_aud.font = f_sec
    c_aud.fill = fill_sec
    ws_sum.row_dimensions[aud_start].height = 24
    for i, h in enumerate(["กลุ่มเป้าหมาย", "จำนวนงาน", "สัดส่วน"]):
        c = ws_sum.cell(row=aud_start + 1, column=i + 1, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell

    group_counts = Counter(r["group"] for b in range(len(branches)) for r in plan[b])
    total_all = sum(group_counts.values()) or 1
    for offset, grp in enumerate([OLD, TEEN, WORK, ALL]):
        rr = aud_start + 2 + offset
        cnt = group_counts.get(grp, 0)
        for i, v in enumerate([grp, cnt, cnt / total_all]):
            c = ws_sum.cell(row=rr, column=i + 1, value=v)
            c.font = f_bold if i == 0 else f_reg
            c.alignment = wrap_center
            c.border = border_cell
            if i == 2:
                c.number_format = "0.0%"
        ws_sum.row_dimensions[rr].height = 22

    ws_sum.merge_cells(f"E{aud_start}:G{aud_start}")
    c_cat = ws_sum.cell(row=aud_start, column=5, value="สัดส่วนเสาหลักชุมชน (รวมทุกสาขา)")
    c_cat.font = f_sec
    c_cat.fill = fill_sec
    for i, h in enumerate(["เสาหลัก / วันพิเศษชุมชน", "จำนวนงาน", "สัดส่วน"]):
        c = ws_sum.cell(row=aud_start + 1, column=5 + i, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell

    cat_counts = Counter(r["cat"] for b in range(len(branches)) for r in plan[b])
    for offset, (cname, cnt) in enumerate(sorted(cat_counts.items())):
        rr = aud_start + 2 + offset
        for i, v in enumerate([cname, cnt, cnt / total_all]):
            c = ws_sum.cell(row=rr, column=5 + i, value=v)
            c.font = f_reg
            c.alignment = wrap_top if i == 0 else wrap_center
            c.border = border_cell
            if i == 2:
                c.number_format = "0.0%"
        ws_sum.row_dimensions[rr].height = 22

    for col, w in zip("ABCDEFG", [22, 14, 12, 12, 38, 14, 14]):
        ws_sum.column_dimensions[col].width = w

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def export_safe_update(plan: dict[int, list[dict]], branches: list[dict], from_day: int, out_dir: Path):
    out_dir.mkdir(parents=True, exist_ok=True)
    written = []
    for b_idx, branch in enumerate(branches):
        ops = []
        by_day = defaultdict(list)
        for j, item in enumerate(plan[b_idx]):
            if item["day"] >= from_day:
                by_day[item["day"]].append((j + 3, item))
        for d in sorted(by_day.keys()):
            entries = by_day[d]
            first_row = entries[0][0]
            ops.append(
                {
                    "kind": "writeCells",
                    "sheet": branch["name"],
                    "topLeft": f"D{first_row}",
                    "rows": [[it["cat"], it["topic"], it["steps"], it["group"]] for _, it in entries],
                }
            )
        p = out_dir / f"safe_update_branch{b_idx + 1}.json"
        p.write_text(json.dumps(ops, ensure_ascii=False, indent=2), encoding="utf-8")
        written.append(p)
    return written


def main():
    ap = argparse.ArgumentParser(description="Generate monthly community engagement schedule (6 branches).")
    ap.add_argument("--year", type=int, required=True)
    ap.add_argument("--month", type=int, required=True)
    ap.add_argument("--start-day", type=int, default=1)
    ap.add_argument("--end-day", type=int, default=None)
    ap.add_argument("--branches", type=Path, default=SHARED_BRANCHES)
    ap.add_argument("--special-days", type=Path, default=BASE_DIR / "config" / "community_special_days.json")
    ap.add_argument("--exclude-history", type=Path, default=None)
    ap.add_argument("--save-history", type=Path, default=None)
    ap.add_argument("--safe-update-from-day", type=int, default=None)
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()

    shop_name, branches = load_branches(args.branches)
    special_days = load_special_days(args.special_days, args.year, args.month)
    exclude_pairs = load_history(args.exclude_history)

    plan, used_pairs, wraps = generate_community_plan(
        year=args.year,
        month=args.month,
        branches=branches,
        special_days=special_days,
        start_day=args.start_day,
        end_day=args.end_day,
        exclude_pairs=exclude_pairs,
    )
    stats = verify_community_plan(plan, num_branches=len(branches))

    be_year = args.year + 543
    num_days = calendar.monthrange(args.year, args.month)[1]
    end_d = min(args.end_day or num_days, num_days)
    if args.start_day != 1 or end_d != num_days:
        title_period = f"{args.start_day}–{end_d} {MONTHS_TH[args.month]} {be_year}"
    else:
        title_period = f"{MONTHS_TH[args.month]} {be_year}"

    write_community_workbook(plan, branches, shop_name, title_period, args.out)
    print(f"Saved community workbook: {args.out}")
    print("QA Stats:", json.dumps(stats, ensure_ascii=False))
    print("Pool wraps:", wraps)

    if args.save_history:
        save_history(args.save_history, used_pairs)
        print(f"Saved history ({len(used_pairs)} pairs): {args.save_history}")

    if args.safe_update_from_day is not None:
        safe_dir = args.out.parent / f"safe_update_{args.year:04d}_{args.month:02d}_from_d{args.safe_update_from_day}"
        files = export_safe_update(plan, branches, args.safe_update_from_day, safe_dir)
        print(f"Saved {len(files)} safe-update JSON files in {safe_dir}")


if __name__ == "__main__":
    main()
