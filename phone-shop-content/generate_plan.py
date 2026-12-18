#!/usr/bin/env python3
"""Unified social content plan generator for Nut-Mobile (6 branches).

Generates Excel workbooks (importable to Google Sheets) with:
- คู่มือพนักงาน (complete staff handbook)
- สาขา 1 – สาขา 6 (daily 6-post working-hours schedule 09:00–17:30, hooks/text-on-image, 5-step guide, dropdowns, formatting)
- คลังหัวข้อสำรอง (backup topic bank across all 7 categories)
- สรุปภาพรวม (owner progress dashboard with live COUNTIF formulas)
- Optional safe-update JSON (D:G only, from a chosen start day onward, never touching H:K)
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

from topics_data import (
    ALL,
    CAT,
    OLD,
    PHOTO,
    POOLS,
    SHOP_CLIPS,
    SHOP_PHOTOS,
    TEEN,
    VIDEO,
    WORK,
    build_detailed_steps,
)

BASE_DIR = Path(__file__).resolve().parent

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

# Working-hours slot palette (matching fmt.py)
TIME_STYLES = {
    "09:00": ("DCEBFF", "B8D7FF"),  # blue
    "10:30": ("E2F5E9", "BBE8CD"),  # green
    "12:00": ("FFF8DC", "FFE999"),  # yellow
    "14:00": ("FFEEDB", "FFD3A8"),  # orange
    "16:00": ("F0E6FF", "D9C2FF"),  # purple
    "17:30": ("FCE4F1", "F7BFE0"),  # magenta/pink
}

STATUS_OPTIONS = ["ยังไม่ทำ", "ถ่ายแล้ว", "โพสต์แล้ว", "สลับหัวข้อ"]


def load_branches(config_path: Path):
    data = json.loads(config_path.read_text(encoding="utf-8"))
    return data["shop_name"], data["branches"]


def load_special_days(config_path: Path, year: int, month: int):
    data = json.loads(config_path.read_text(encoding="utf-8"))
    key = f"{year:04d}-{month:02d}"
    raw = data.get(key, {})
    return {int(day_str): val for day_str, val in raw.items()}


def load_history(history_path: Path | None):
    if not history_path or not history_path.exists():
        return set()
    items = json.loads(history_path.read_text(encoding="utf-8"))
    return {tuple(x) for x in items}


def save_history(history_path: Path, pairs: set[tuple[str, str]]):
    history_path.parent.mkdir(parents=True, exist_ok=True)
    history_path.write_text(
        json.dumps(sorted(list(pairs)), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


class TopicPicker:
    """Draws non-repeating (topic, how, hook, group) items across 6 branches and a full month."""

    def __init__(self, seed: int, exclude_pairs: set[tuple[str, str]]):
        self.rng = random.Random(seed)
        self.exclude_pairs = set(exclude_pairs)
        self.remaining: dict[str, list[tuple[str, str, str, str]]] = {}
        self.last_topic: dict[tuple[str, int], str | None] = defaultdict(lambda: None)
        self.wraps = Counter()
        self._init_pools()

    def _build_pool_items(self, pool: str):
        if pool == "shop_v":
            items = [(topic, how, hook, grp) for topic, how, hook, grp in SHOP_CLIPS]
            # Pair with slight variation angles if ever needed on wrap
        elif pool == "shop_p":
            items = [(topic, how, text, grp) for topic, how, text, grp in SHOP_PHOTOS]
        else:
            A, B = POOLS[pool]
            items = [(topic, how, hook, grp) for (topic, grp, hook) in A for how in B]
        # Prefer items not used in previous month first
        fresh = [x for x in items if (x[0], x[1]) not in self.exclude_pairs]
        stale = [x for x in items if (x[0], x[1]) in self.exclude_pairs]
        self.rng.shuffle(fresh)
        self.rng.shuffle(stale)
        return fresh + stale

    def _init_pools(self):
        for pool in list(POOLS.keys()) + ["shop_v", "shop_p"]:
            self.remaining[pool] = self._build_pool_items(pool)

    def take(self, pool: str, branch_idx: int, day_topics: set[str], day_pairs: set[tuple[str, str]]):
        lst = self.remaining[pool]
        if not lst:
            lst[:] = self._build_pool_items(pool)
            self.wraps[pool] += 1

        # Priority 1: brand-new topic today AND different from branch's previous topic in this pool
        pick = None
        for i, (topic, how, hook, grp) in enumerate(lst):
            if (
                topic not in day_topics
                and (topic, how) not in day_pairs
                and topic != self.last_topic[(pool, branch_idx)]
            ):
                pick = i
                break

        # Priority 2: brand-new topic today (allow same as previous day in same branch if pool tight)
        if pick is None:
            for i, (topic, how, hook, grp) in enumerate(lst):
                if topic not in day_topics and (topic, how) not in day_pairs:
                    pick = i
                    break

        # Priority 3: reload pool once to find an unused topic today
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

        topic, how, hook, grp = lst.pop(pick)
        self.last_topic[(pool, branch_idx)] = topic
        day_topics.add(topic)
        day_pairs.add((topic, how))
        return topic, how, hook, grp


def generate_month_plan(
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
    seed = year * 100 + month + 543
    picker = TopicPicker(seed=seed, exclude_pairs=exclude_pairs or set())

    plan: dict[int, list[dict]] = defaultdict(list)
    used_pairs: set[tuple[str, str]] = set()
    m_short = MONTHS_TH_SHORT[month]

    for d in range(start_day, end_day + 1):
        dt = datetime.date(year, month, d)
        label = f"{DAYS_TH[dt.weekday()]} {d} {m_short}"
        day_topics: set[str] = set()
        day_pairs: set[tuple[str, str]] = set()

        # Reserve special day topics upfront so normal slots never collide with them
        if d in special_days:
            for item in special_days[d]["items"]:
                day_topics.add(item["topic"])

        for b_idx, branch in enumerate(branches):
            k = d + b_idx
            slot0_pool = ["scam_p", "local_p", "prob_p", "rep_p"][k % 4]
            slot1_pool = "prob_v" if (k % 2 == 0) else "shop_v"
            slot2_pool = ["inst_p", "buy_p", "shop_p"][k % 3]
            slot3_pool = "rep_v"
            slot4_pool = "deliv_p" if (k % 2 == 0) else "shop_p"
            slot5_pool = ["shop_v", "buy_v", "inst_v", "tech_v", "deliv_v"][k % 5]

            slots = [
                ("09:00", PHOTO, slot0_pool),
                ("10:30", VIDEO, slot1_pool),
                ("12:00", PHOTO, slot2_pool),
                ("14:00", VIDEO, slot3_pool),
                ("16:00", PHOTO, slot4_pool),
                ("17:30", VIDEO, slot5_pool),
            ]

            for t, fmt, pool in slots:
                if t == "12:00" and d in special_days:
                    sp = special_days[d]
                    item = sp["items"][b_idx]
                    cat = sp["category"]
                    topic = item["topic"]
                    hook_or_text = item["text_on_image"]
                    grp = item["group"]
                    how_short = "รูปหรืออัลบั้ม 3–5 รูป ด้วยเทมเพลตร้าน ใส่ชื่อสาขาและเงื่อนไขครบ"
                    steps_text = build_detailed_steps(
                        fmt, cat, topic, how_short, hook_or_text, branch["name"], branch["area"]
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
                            "hook_or_text": hook_or_text,
                            "steps": steps_text,
                            "group": grp,
                            "status": "ยังไม่ทำ",
                        }
                    )
                    used_pairs.add((topic, how_short))
                    continue

                topic, how_short, hook_or_text, grp = picker.take(pool, b_idx, day_topics, day_pairs)
                cat = CAT[pool]
                steps_text = build_detailed_steps(
                    fmt, cat, topic, how_short, hook_or_text, branch["name"], branch["area"]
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
                        "hook_or_text": hook_or_text,
                        "steps": steps_text,
                        "group": grp,
                        "status": "ยังไม่ทำ",
                    }
                )
                used_pairs.add((topic, how_short))

    return plan, used_pairs, dict(picker.wraps)


def verify_plan(plan: dict[int, list[dict]], num_branches: int = 6):
    """Run strict automated QA assertions on the generated content plan."""
    n_rows = len(plan[0])
    assert n_rows % 6 == 0, f"Rows per branch must be multiple of 6, got {n_rows}"
    n_days = n_rows // 6

    for b in range(num_branches):
        assert len(plan[b]) == n_rows, f"Branch {b+1} row count mismatch"
        for d_idx in range(n_days):
            day_rows = plan[b][d_idx * 6 : (d_idx + 1) * 6]
            photos = sum(1 for r in day_rows if r["fmt"] == PHOTO)
            videos = sum(1 for r in day_rows if r["fmt"] == VIDEO)
            assert photos == 3 and videos == 3, f"Branch {b+1} day index {d_idx}: {photos}P/{videos}V"
            for r in day_rows:
                assert r["time"] in TIME_STYLES, f"Non-working-hour slot {r['time']}"
                if r["fmt"] == VIDEO:
                    assert "ฮุก 3 วิแรก:" in r["steps"], f"Missing video hook: {r['topic']}"
                else:
                    assert "ข้อความบนภาพ:" in r["steps"], f"Missing photo text: {r['topic']}"
                if r["cat"].startswith("3."):
                    assert "ยอดรวม" in r["steps"], f"Missing installment total reminder: {r['topic']}"
                if r["cat"].startswith("4."):
                    assert "IMEI" in r["steps"], f"Missing IMEI reminder: {r['topic']}"

    # Cross-branch same-day uniqueness check (strict topic uniqueness across all 36 daily posts!)
    same_day_topic_dups = 0
    for d_idx in range(n_days):
        topics_today = [plan[b][d_idx * 6 + s]["topic"] for b in range(num_branches) for s in range(6)]
        if len(topics_today) != len(set(topics_today)):
            dups = [t for t, c in Counter(topics_today).items() if c > 1]
            raise AssertionError(f"Same-day duplicate topics on day index {d_idx}: {dups}")
        same_day_topic_dups += len(topics_today) - len(set(topics_today))

    groups = Counter(r["group"] for b in range(num_branches) for r in plan[b])
    cats = Counter(r["cat"] for b in range(num_branches) for r in plan[b])
    return {
        "days": n_days,
        "rows_per_branch": n_rows,
        "total_posts": n_rows * num_branches,
        "same_day_topic_dups": same_day_topic_dups,
        "groups": dict(groups),
        "categories": dict(cats),
    }


def _estimate_row_height(text: str, col_width: int = 58) -> float:
    if not text:
        return 22
    total_lines = 0
    for para in str(text).split("\n"):
        # Thai characters render slightly narrower/taller; conservative estimate
        total_lines += max(1, math.ceil(len(para) / max(1, col_width - 4)))
    return max(26, min(165, total_lines * 15.5 + 10))


def write_workbook(
    plan: dict[int, list[dict]],
    branches: list[dict],
    shop_name: str,
    title_period: str,
    out_path: Path,
):
    wb = Workbook()

    # Shared styles
    FONT_NAME = "Sarabun"
    f_title = Font(name=FONT_NAME, bold=True, size=14, color="1F3864")
    f_sec = Font(name=FONT_NAME, bold=True, size=11, color="1F3864")
    f_hdr = Font(name=FONT_NAME, bold=True, size=11, color="FFFFFF")
    f_bold = Font(name=FONT_NAME, bold=True, size=10)
    f_reg = Font(name=FONT_NAME, size=10)
    f_muted = Font(name=FONT_NAME, size=10, color="888888")
    f_video = Font(name=FONT_NAME, bold=True, size=10, color="C00000")
    f_photo = Font(name=FONT_NAME, bold=True, size=10, color="0B5394")

    fill_hdr = PatternFill("solid", fgColor="1F4E78")
    fill_subhdr = PatternFill("solid", fgColor="D9E1F2")
    fill_sec = PatternFill("solid", fgColor="FFF2CC")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    wrap_top = Alignment(wrap_text=True, vertical="top")
    wrap_center = Alignment(wrap_text=True, vertical="center", horizontal="center")
    wrap_vcenter = Alignment(wrap_text=True, vertical="center")

    thin_gray = Side(style="thin", color="D9D9D9")
    med_dark = Side(style="medium", color="4A5568")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_day_top = Border(left=thin_gray, right=thin_gray, top=med_dark, bottom=thin_gray)

    # ==================== TAB 1: คู่มือพนักงาน ====================
    ws = wb.active
    ws.title = "คู่มือพนักงาน"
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
    c_title = ws.cell(row=1, column=1, value=f"คู่มือทำคอนเทนต์ร้าน {shop_name} 6 สาขา — {title_period}")
    c_title.font = f_title
    c_title.alignment = wrap_vcenter
    ws.row_dimensions[1].height = 30
    r = 2

    put_row(
        r,
        [
            "กติกาหลัก",
            "ทุกสาขาโพสต์วันละ 6 โพสต์ (รูป 3 + วิดีโอ 3) ในเวลางาน 08:30–18:00 น. หัวข้อของแต่ละสาขาในวันเดียวกันไม่ซ้ำกัน ห้ามนำรูปหรือคลิปของสาขาอื่นมาโพสต์ซ้ำ",
        ],
        height=34,
    )
    ws.cell(row=r, column=1).font = f_bold
    ws.merge_cells(f"B{r}:F{r}")
    r += 1
    put_row(
        r,
        [
            "ถ้าวันนั้นไม่มีเคสจริง",
            "เปิดแท็บ 'คลังหัวข้อสำรอง' หรือหมวด 7. สินค้าหน้าร้าน มาสลับใช้ได้ทันที แล้วเปลี่ยนสถานะเป็น 'สลับหัวข้อ' พร้อมเขียนเหตุผลในช่องหมายเหตุ ห้ามจัดฉากหรือแต่งรีวิวลูกค้าเอง",
        ],
        height=34,
    )
    ws.cell(row=r, column=1).font = f_bold
    ws.merge_cells(f"B{r}:F{r}")
    r += 2

    ws.merge_cells(f"A{r}:F{r}")
    put_row(r, ["1) เสาคอนเทนต์ 7 หมวด (ครอบคลุม 3 กลุ่มเป้าหมาย: ผู้สูงอายุ 50–70 / วัยรุ่น 15–25 / วัยทำงาน 35–45)"], f_sec, fill_sec, 24)
    r += 1
    put_row(r, ["หมวด", "เป้าหมาย", "รูปทำยังไง", "วิดีโอทำยังไง", "กลุ่มหลัก", "ต้องมีในโพสต์"], f_hdr, fill_hdr, 24)
    r += 1
    cats_guide = [
        ["1. ส่งมอบเครื่องขาย", "โชว์ลูกค้าจริงที่ได้เครื่อง + เหตุผลที่เลือกรุ่นนั้น", "ลูกค้าถือเครื่องหน้าป้ายร้าน / แกะกล่อง / อัลบั้มรวมเคส", "แกะกล่อง 15 วิ หรือสัมภาษณ์สั้น ‘ทำไมเลือกรุ่นนี้’", "ทุกกลุ่ม", "รุ่น + เหตุผลที่เลือก + ชื่อสาขา (ขออนุญาตลูกค้าก่อนทุกครั้ง)"],
        ["2. ซ่อม / ส่งมอบเครื่องซ่อม", "โชว์ฝีมือช่าง ความเร็ว และราคาที่ชัดเจน", "รูปคู่ก่อน–หลัง / ป้ายราคาและเวลาที่ใช้", "ก่อน → ระหว่างซ่อม (timelapse) → หลัง ใส่ราคาและเวลาบนจอ", "วัยทำงาน / ทุกกลุ่ม", "อาการ + ราคา + เวลาที่ใช้ซ่อม"],
        ["3. ผ่อนเครื่อง", "บอกให้ชัดว่างบเท่านี้ได้อะไร ลดความกลัวโดนหลอก", "ตารางงวด / เทียบ 2 รุ่นในงบเท่ากัน", "พนักงานอธิบาย 20–30 วิ / ถาม–ตอบ", "วัยทำงาน", "เงินดาวน์ + ผ่อนต่อเดือน + จำนวนงวด + ยอดรวม + เงื่อนไข"],
        ["4. รับซื้อ–ฝาก–ขาย", "สร้างความเชื่อใจว่าร้านตรวจละเอียด เครื่องมือสองปลอดภัย", "เครื่องพร้อมป้ายราคา / เทียบสภาพเกรด / สภาพ 4 มุม", "ทายราคารับซื้อ / ตรวจเครื่อง 5 จุด", "วัยทำงาน + วัยรุ่น", "สภาพเครื่อง + ราคา + ไม่รับเครื่องไม่มีที่มา (ปิด IMEI)"],
        ["5. ข่าวสาร (เตือนภัย/ในพื้นที่/นอกพื้นที่)", "ดึงคนดูและยอดแชร์ ทำให้เพจเป็นเพื่อนคนในพื้นที่", "การ์ดเตือนภัย / รูปข่าวพื้นที่พร้อมแหล่งที่มา", "สรุปข่าวไอที 30 วิ พูดหน้าร้าน", "ผู้สูงอายุ + ทุกกลุ่ม", "แหล่งที่มาของข่าวทุกครั้ง (งดข่าวลือ/การเมือง)"],
        ["6. ปัญหาที่ลูกค้ามาหน้าร้าน", "สอนแก้เบื้องต้นให้คนเซฟเก็บไว้ ไม่หายค่อยมาที่ร้าน", "อินโฟกราฟิกสรุป 3 ขั้นตอน / หน้าจอตั้งค่า", "อาการ → ลองทำ 3 ขั้น → ไม่หายมาร้าน", "ผู้สูงอายุ + ทุกกลุ่ม", "ขั้นตอนทำตามได้จริง + ชื่อสาขา"],
        ["7. สินค้าหน้าร้าน", "ถ่ายได้ทันทีทุกวันไม่ต้องรอเคสลูกค้า โชว์ของจริง", "เครื่องจริง+ราคา / เทียบสี / 3 จุดเด่น / เซตของแถม", "หมุนเครื่องสีจริง / แกะกล่อง / ซูมสด / เทียบ 2 รุ่น", "ทุกกลุ่ม", "รุ่น/ความจุ/ราคาชัด + พิกัดและช่องทางทักแชต"],
    ]
    for row_vals in cats_guide:
        put_row(r, row_vals, height=38)
        ws.cell(row=r, column=1).font = f_bold
        r += 1
    r += 1

    ws.merge_cells(f"A{r}:F{r}")
    put_row(r, ["2) ตารางเวลาโพสต์ประจำวัน (อยู่ในเวลางาน 08:30–18:00 น.)"], f_sec, fill_sec, 24)
    r += 1
    put_row(r, ["เวลา", "ประเภท", "หมวดหลัก", "ช่องทางหลัก", "จุดประสงค์ช่วงเวลา", "หมายเหตุ"], f_hdr, fill_hdr, 24)
    r += 1
    schedule_guide = [
        ["09:00", "รูป", "ข่าวสาร / เตือนภัย / ปัญหา / ซ่อมก่อน–หลัง", "Facebook + LINE", "ดึงคนดูตอนเช้า เพิ่มการแชร์", "โพสต์หลังเปิดร้าน"],
        ["10:30", "วิดีโอ", "6. ปัญหาหน้าร้าน / 7. สินค้าหน้าร้าน", "TikTok + Reels + Facebook", "คอนเทนต์ความรู้และโชว์ของจริง", "ต้องมีฮุก 3 วิแรก"],
        ["12:00", "รูป", "3. ผ่อน / 4. รับซื้อ / 7. สินค้า / วันพิเศษ", "Facebook + IG", "คนไถมือถือช่วงพักเที่ยง", "วันพิเศษลงช่องนี้"],
        ["14:00", "วิดีโอ", "2. ซ่อม / ส่งมอบเครื่องซ่อม", "TikTok + Reels + Facebook", "ใช้เคสซ่อมเสร็จช่วงเช้า", "ใส่ราคา+เวลาบนจอ"],
        ["16:00", "รูป", "1. ส่งมอบเครื่องขาย / 7. สินค้าหน้าร้าน", "Facebook + IG", "รวมเคสส่งมอบตั้งแต่เช้า", "ขออนุญาตลูกค้าก่อน"],
        ["17:30", "วิดีโอ", "สินค้าหน้าร้าน / ผ่อน / รับซื้อ / ข่าวไอที / ส่งมอบ", "TikTok + Reels + Facebook", "ช่วงคนเลิกงาน ปิดงานก่อน 18:00", "ตั้งเวลาโพสต์ล่วงหน้าได้"],
    ]
    for row_vals in schedule_guide:
        put_row(r, row_vals, height=28)
        bg_row, bg_badge = TIME_STYLES[row_vals[0]]
        ws.cell(row=r, column=1).fill = PatternFill("solid", fgColor=bg_badge)
        ws.cell(row=r, column=1).font = f_bold
        ws.cell(row=r, column=1).alignment = wrap_center
        ws.cell(row=r, column=2).font = f_video if row_vals[1] == VIDEO else f_photo
        ws.cell(row=r, column=2).alignment = wrap_center
        r += 1
    r += 1

    def add_guide_section(title, items):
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

    add_guide_section(
        "3) วิธีอัดวิดีโอ & ตัดต่อ (CapCut)",
        [
            ("สัดส่วน & คุณภาพ", "ถ่ายแนวตั้ง 9:16 ความละเอียด 1080p 30fps เช็ดเลนส์ก่อนถ่าย หันหน้าเข้าแสง ปิดเพลงในร้านตอนอัด"),
            ("ฮุก 3 วินาทีแรก", "เปิดด้วยประโยคดึงความสนใจตามช่อง 'วิธีทำ' ทันที ห้ามทักทายยาว ๆ"),
            ("ความยาว & ซับไตเติล", "15–45 วินาที (คลิปสอนผู้สูงอายุได้ 60–90 วิ) ใส่ซับไทยอัตโนมัติ ตัวใหญ่ อ่านง่าย เว้นขอบล่าง/ขวาไม่ให้ปุ่มบัง"),
            ("ปิดท้ายคลิป", "ใส่โลโก้ + ชื่อสาขา + ช่องทางทักแชต/พิกัด ด้วยเทมเพลตเดียวกันทุกสาขา"),
        ],
    )
    add_guide_section(
        "4) วิธีถ่ายรูป & ข้อความบนภาพ",
        [
            ("สัดส่วน & ฉากหลัง", "แนวตั้ง 4:5 สำหรับ Facebook / IG (ภาพสินค้าเว็บใช้ 1040×1040 px โลโก้ 'นัท-โมบาย') โต๊ะสะอาด เห็นป้าย/โลโก้ร้าน"),
            ("ข้อความบนภาพ", "ตัวหนังสือใหญ่ไม่เกิน 1–2 บรรทัดตามช่อง 'ข้อความบนภาพ' ใช้เทมเพลต Canva ของร้านให้โทนสีและตำแหน่งโลโก้เหมือนกันทุกสาขา"),
            ("แคปชัน & พิกัด", "บรรทัดแรกเป็นคำถาม/ฮุก + ชื่อสาขา/อำเภอ + วิธีติดต่อ + แฮชแท็ก 3–5 อัน + ปักหมุดตำแหน่งสาขาทุกโพสต์"),
        ],
    )
    add_guide_section(
        "5) ข้อควรระวังสำคัญ (ห้ามละเมิดเด็ดขาด)",
        [
            ("ขออนุญาต & PDPA", "ขออนุญาตลูกค้าก่อนถ่ายทุกครั้ง อายุต่ำกว่า 18 ต้องให้ผู้ปกครองอนุญาต ห้ามให้เห็นเบอร์โทร แชต IMEI ใบเสร็จ เลขบัตร หรือที่อยู่ลูกค้า"),
            ("ราคา & การผ่อน", "ราคาต้องตรงกับหน้าร้านจริง ห้ามใช้คำว่า 'ถูกที่สุด' / 'อนุมัติ 100%' โพสต์ผ่อนต้องมี เงินดาวน์ + ค่างวด + จำนวนงวด + ยอดรวม ทุกครั้ง"),
            ("รับซื้อ / ฝากขาย", "ไม่รับเครื่องติดล็อกบัญชีหรือไม่มีที่มา ห้ามโชว์ IMEI และห้ามโพสต์อัตราดอกเบี้ยเรื่องฝากเครื่องเองโดยไม่ได้รับอนุมัติจากเจ้าของร้าน"),
            ("ข่าว & ลิขสิทธิ์", "ใส่แหล่งที่มาข่าวทุกครั้ง งดข่าวลือ/การเมือง/อุบัติเหตุที่เห็นหน้าคน ใช้เฉพาะเพลงเชิงพาณิชย์ในแอป"),
        ],
    )
    add_guide_section(
        "6) ขั้นตอนทำงานรายวันและการรายงาน",
        [
            ("08:30–09:00 น.", "เปิดแท็บสาขาตัวเอง เช็กหัวข้อวันนี้ทั้ง 6 โพสต์ และเช็กข่าวพื้นที่ → โพสต์รูปแรกเวลา 09:00 น."),
            ("ระหว่างวัน", "ถ่ายเก็บตอนมีเคสจริง (ซ่อม/ส่งมอบ/ถามปัญหา) ถ้าไม่มีเคสให้หยิบหมวด 7 สินค้าหน้าร้านหรือคลังสำรองมาสลับ"),
            ("หลังโพสต์แต่ละชิ้น", "ตอบแชต/คอมเมนต์ภายใน 1 ชม. แล้วเปลี่ยนสถานะในคอลัมน์ H เป็น 'โพสต์แล้ว' พร้อมวางลิงก์โพสต์ในคอลัมน์ J"),
            ("ทุกวันอาทิตย์", "สรุปส่งเจ้าของร้าน 3 ตัวเลข: ยอดวิวรวม / จำนวนคนทักแชต / จำนวนลูกค้าหน้าร้านที่บอกว่าเห็นจากโพสต์"),
        ],
    )

    for col, w in zip("ABCDEF", [26, 36, 32, 32, 22, 38]):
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
    col_widths = [13, 8, 9, 25, 32, 62, 13, 13, 14, 22, 22]

    for b_idx, branch in enumerate(branches):
        s = wb.create_sheet(branch["name"])
        rows = plan[b_idx]
        last_row = 2 + len(rows)

        s.merge_cells("A1:K1")
        s.cell(
            row=1,
            column=1,
            value=f"{branch['name']} — แผนคอนเทนต์ {title_period} (วันละ 6 โพสต์: รูป 3 + วิดีโอ 3 | เวลางาน 08:30–18:00)",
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
            is_day_start = (j % 6 == 0)
            row_bg_hex, badge_bg_hex = TIME_STYLES[item["time"]]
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

        # Dropdown validation for Status column H
        dv = DataValidation(
            type="list",
            formula1='"' + ",".join(STATUS_OPTIONS) + '"',
            allow_blank=True,
        )
        dv.promptTitle = "เลือกสถานะงาน"
        dv.prompt = "เลือก: ยังไม่ทำ / ถ่ายแล้ว / โพสต์แล้ว / สลับหัวข้อ"
        s.add_data_validation(dv)
        dv.add(f"H3:H{last_row}")

        # Conditional formatting: strikethrough A:G when H == "โพสต์แล้ว"
        done_rule = FormulaRule(
            formula=['$H3="โพสต์แล้ว"'],
            font=Font(name=FONT_NAME, color="808080", strike=True),
        )
        s.conditional_formatting.add(f"A3:G{last_row}", done_rule)

        # Freeze header rows (1-2) and Date+Time columns (A-B)
        s.freeze_panes = "C3"

    # ==================== TAB 8: คลังหัวข้อสำรอง ====================
    wb_bank = wb.create_sheet("คลังหัวข้อสำรอง")
    wb_bank.merge_cells("A1:F1")
    wb_bank.cell(
        row=1,
        column=1,
        value="คลังหัวข้อสำรองทั้ง 7 หมวด (เลือกหยิบไปสลับได้ทันทีเมื่อวันนั้นไม่มีเคสลูกค้าจริง)",
    ).font = f_title
    wb_bank.row_dimensions[1].height = 28

    bank_headers = ["หมวด", "ประเภท", "หัวข้อ", "ฮุก 3 วิแรก / ข้อความบนภาพ", "มุมทำแนะนำ", "กลุ่มเป้าหมาย"]
    for i, h in enumerate(bank_headers):
        c = wb_bank.cell(row=2, column=i + 1, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell
    wb_bank.row_dimensions[2].height = 24

    bank_rows = []
    for topic, how, hook, grp in SHOP_CLIPS:
        bank_rows.append(("7. สินค้าหน้าร้าน", VIDEO, topic, f"ฮุก 3 วิแรก: '{hook}'", how, grp))
    for topic, how, text, grp in SHOP_PHOTOS:
        bank_rows.append(("7. สินค้าหน้าร้าน", PHOTO, topic, f"ข้อความบนภาพ: '{text}'", how, grp))
    for pool, (A, B) in POOLS.items():
        fmt = VIDEO if pool.endswith("_v") else PHOTO
        cat = CAT[pool]
        for topic, grp, hook in A:
            label = f"ฮุก 3 วิแรก: '{hook}'" if fmt == VIDEO else f"ข้อความบนภาพ: '{hook}'"
            bank_rows.append((cat, fmt, topic, label, " / ".join(B[:3]), grp))

    for idx, brow in enumerate(bank_rows, start=3):
        fill = fill_zebra if idx % 2 == 0 else None
        for i, val in enumerate(brow):
            c = wb_bank.cell(row=idx, column=i + 1, value=val)
            c.border = border_cell
            if fill:
                c.fill = fill
            if i == 1:
                c.font = f_video if val == VIDEO else f_photo
                c.alignment = wrap_center
            elif i == 2:
                c.font = f_bold
                c.alignment = wrap_top
            elif i == 5:
                c.font = f_reg
                c.alignment = wrap_center
            else:
                c.font = f_reg
                c.alignment = wrap_top
        wb_bank.row_dimensions[idx].height = 28

    for col, w in zip("ABCDEF", [26, 10, 32, 42, 46, 14]):
        wb_bank.column_dimensions[col].width = w
    wb_bank.freeze_panes = "A3"

    # ==================== TAB 9: สรุปภาพรวม (Owner Dashboard) ====================
    ws_sum = wb.create_sheet("สรุปภาพรวม")
    ws_sum.merge_cells("A1:G1")
    ws_sum.cell(row=1, column=1, value=f"สรุปความคืบหน้าคอนเทนต์ทั้ง 6 สาขา — {title_period}").font = f_title
    ws_sum.row_dimensions[1].height = 28

    sum_headers = ["สาขา", "โพสต์ทั้งหมด", "ยังไม่ทำ", "ถ่ายแล้ว", "โพสต์แล้ว", "สลับหัวข้อ", "% โพสต์แล้ว"]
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
            f"=COUNTIF('{bname}'!H3:H{last_r},\"ถ่ายแล้ว\")",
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

    # Audience breakdown table
    aud_start = tot_r + 2
    ws_sum.merge_cells(f"A{aud_start}:C{aud_start}")
    c_aud = ws_sum.cell(row=aud_start, column=1, value="สัดส่วนกลุ่มเป้าหมาย (รวมทุกสาขา)")
    c_aud.font = f_sec
    c_aud.fill = fill_sec
    ws_sum.row_dimensions[aud_start].height = 24

    for i, h in enumerate(["กลุ่มเป้าหมาย", "จำนวนโพสต์", "สัดส่วน"]):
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

    # Category breakdown table (columns E:G alongside audience)
    ws_sum.merge_cells(f"E{aud_start}:G{aud_start}")
    c_cat = ws_sum.cell(row=aud_start, column=5, value="สัดส่วนหมวดคอนเทนต์ (รวมทุกสาขา)")
    c_cat.font = f_sec
    c_cat.fill = fill_sec
    for i, h in enumerate(["หมวดคอนเทนต์", "จำนวนโพสต์", "สัดส่วน"]):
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

    for col, w in zip("ABCDEFG", [22, 14, 12, 12, 34, 14, 14]):
        ws_sum.column_dimensions[col].width = w

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def export_safe_update(plan: dict[int, list[dict]], branches: list[dict], from_day: int, out_dir: Path):
    """Export per-branch writeCells JSON (D:G only, from from_day onward, preserving H:K)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    written = []
    for b_idx, branch in enumerate(branches):
        ops = []
        rows = plan[b_idx]
        # Group by day
        by_day = defaultdict(list)
        for j, item in enumerate(rows):
            if item["day"] >= from_day:
                by_day[item["day"]].append((j + 3, item))
        for d in sorted(by_day.keys()):
            day_entries = by_day[d]
            first_row = day_entries[0][0]
            ops.append(
                {
                    "kind": "writeCells",
                    "sheet": branch["name"],
                    "topLeft": f"D{first_row}",
                    "rows": [[it["cat"], it["topic"], it["steps"], it["group"]] for _, it in day_entries],
                }
            )
        p = out_dir / f"safe_update_branch{b_idx + 1}.json"
        p.write_text(json.dumps(ops, ensure_ascii=False, indent=2), encoding="utf-8")
        written.append(p)
    return written


def main():
    ap = argparse.ArgumentParser(description="Generate monthly phone-shop content plan (6 branches).")
    ap.add_argument("--year", type=int, required=True, help="CE year (e.g. 2027)")
    ap.add_argument("--month", type=int, required=True, help="Month 1-12")
    ap.add_argument("--start-day", type=int, default=1, help="Start day of month")
    ap.add_argument("--end-day", type=int, default=None, help="End day of month")
    ap.add_argument("--branches", type=Path, default=BASE_DIR / "config" / "branches.json")
    ap.add_argument("--special-days", type=Path, default=BASE_DIR / "config" / "special_days.json")
    ap.add_argument("--exclude-history", type=Path, default=None)
    ap.add_argument("--save-history", type=Path, default=None)
    ap.add_argument("--safe-update-from-day", type=int, default=None)
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()

    shop_name, branches = load_branches(args.branches)
    special_days = load_special_days(args.special_days, args.year, args.month)
    exclude_pairs = load_history(args.exclude_history)

    plan, used_pairs, wraps = generate_month_plan(
        year=args.year,
        month=args.month,
        branches=branches,
        special_days=special_days,
        start_day=args.start_day,
        end_day=args.end_day,
        exclude_pairs=exclude_pairs,
    )
    stats = verify_plan(plan, num_branches=len(branches))

    be_year = args.year + 543
    title_period = f"{MONTHS_TH[args.month]} {be_year}"
    if args.start_day != 1 or (args.end_day and args.end_day != calendar.monthrange(args.year, args.month)[1]):
        end_d = args.end_day or calendar.monthrange(args.year, args.month)[1]
        title_period = f"{args.start_day}–{end_d} {MONTHS_TH[args.month]} {be_year}"

    write_workbook(plan, branches, shop_name, title_period, args.out)
    print(f"Saved workbook: {args.out}")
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
