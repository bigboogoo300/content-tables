#!/usr/bin/env python3
"""Hyper-Local News & Community Engagement Schedule Generator for all 6 real Nut-Mobile branches.

Uses real Google Maps addresses, neighbor shops, schools, temples, roads, and verified
Dec 2569 – Jan 2570 Loei & Nong Bua Lamphu local news/events.
Generates 3–4 hyper-local posts/day per branch (unlimited rich mix on event/weekend days)
and automatically schedules online-only posts on Sundays for นัทโมบาย หนองด่าน (closed Sundays).
"""

import argparse
import calendar
import datetime
import json
import math
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from hyperlocal_data import (
    ALL,
    EVENT,
    OLD,
    PHOTO,
    POLL,
    REGIONAL_EVENTS_RADAR,
    TEEN,
    VIDEO,
    WORK,
    build_branch_specific_pools,
    format_hyperlocal_steps,
    get_dated_hyperlocal_events,
)

BASE_DIR = Path(__file__).resolve().parent
SHARED_BRANCHES = BASE_DIR.parent / "phone-shop-content" / "config" / "branches.json"

DAYS_TH = ["จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส.", "อา."]
MONTHS_TH = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]
MONTHS_TH_SHORT = [
    "", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
    "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค.",
]

TIME_PALETTE = {
    "09:30": ("E0F2FE", "BAE6FD"),  # sky
    "10:00": ("E3F6F3", "ADE5DC"),  # teal
    "11:00": ("FEF9C3", "FDE68A"),  # warm yellow
    "13:00": ("F3E8FF", "DDD6FE"),  # soft violet
    "13:30": ("F3E8FF", "DDD6FE"),  # soft violet
    "15:00": ("FDF0E9", "F9CDB7"),  # coral
    "15:30": ("FCE7F3", "FBCFE8"),  # rose
}

STATUS_OPTIONS = ["ยังไม่ทำ", "เตรียมแล้ว", "โพสต์แล้ว", "สลับหัวข้อ"]


def load_branches(config_path: Path):
    data = json.loads(config_path.read_text(encoding="utf-8"))
    return data["shop_name"], data["branches"]


class BranchPoolRotator:
    def __init__(self, branch: dict):
        self.branch = branch
        self.pools = build_branch_specific_pools(branch)
        self.cursors = {k: 0 for k in self.pools}

    def take(self, pool_key: str, online_only: bool = False, avoid_topics: set[str] | None = None) -> dict:
        avoid = avoid_topics or set()
        items = self.pools[pool_key]
        n = len(items)
        # First pass: respect both online_only and avoid
        for step in range(n):
            idx = (self.cursors[pool_key] + step) % n
            cand = items[idx]
            if (not online_only or cand.get("online_ok", True)) and cand["topic"] not in avoid:
                self.cursors[pool_key] = (idx + 1) % n
                return cand
        # Second pass: respect online_only
        for step in range(n):
            idx = (self.cursors[pool_key] + step) % n
            cand = items[idx]
            if not online_only or cand.get("online_ok", True):
                self.cursors[pool_key] = (idx + 1) % n
                return cand
        # Fallback
        cand = items[self.cursors[pool_key] % n]
        self.cursors[pool_key] = (self.cursors[pool_key] + 1) % n
        return cand


def generate_hyperlocal_plan(
    year: int,
    month: int,
    branches: list[dict],
    start_day: int = 1,
    end_day: int | None = None,
):
    num_days = calendar.monthrange(year, month)[1]
    end_day = min(end_day or num_days, num_days)
    m_short = MONTHS_TH_SHORT[month]

    rotators = {b["id"]: BranchPoolRotator(b) for b in branches}
    plan: dict[int, list[dict]] = defaultdict(list)

    # Rotate which pool categories fill slots each day so every day feels fresh and varied
    weekday_recipes = [
        ["alert", "neighbor", "help"],
        ["poll", "neighbor", "story"],
        ["help", "poll", "neighbor"],
        ["alert", "story", "help"],
        ["neighbor", "poll", "story"],
    ]
    weekend_recipes = [
        ["alert", "neighbor", "poll", "help"],
        ["poll", "story", "neighbor", "alert"],
    ]

    for d in range(start_day, end_day + 1):
        dt = datetime.date(year, month, d)
        is_sunday = dt.weekday() == 6
        is_weekend = dt.weekday() in (5, 6)
        label = f"{DAYS_TH[dt.weekday()]} {d} {m_short}"

        for b_idx, branch in enumerate(branches):
            rot = rotators[branch["id"]]
            is_sunday_closed = bool(is_sunday and branch.get("closed_sunday", False))

            dated_items = get_dated_hyperlocal_events(year, month, d, branch)
            if is_sunday_closed:
                # Keep only online-compatible dated events on closed Sunday (or convert note)
                dated_items = [it for it in dated_items if it.get("online_ok", True)]

            day_rows = []
            used_today_branch = set()

            SOURCE_BY_CAT = [
                ("อากาศหนาว", "https://www.banmuang.co.th/news/region/501472"),
                ("ต้นคริสต์มาสภูเรือ", "https://www.dailynews.co.th/news/6397964/"),
                ("ภูเรือ", "https://www.dailynews.co.th/news/6397964/"),
                ("หีบอ้อย", "https://www.opsmoac.go.th/news-preview-482991791589"),
                ("ปีใหม่ 2570", "https://thainews.prd.go.th/thainews/news/view/2538480/?bid=1"),
                ("วันเด็ก", "https://childrenday.moe.go.th/"),
                ("วันครู", "https://info.go.th/service-point/94e568ab-2257-40d8-8634-df267a658589/view"),
                ("กาชาดหนองบัวลำภู", "https://nongbualamphu.prd.go.th/th/content/category/detail/id/9/iid/246983"),
                ("ดอกฝ้ายบาน", "https://loei.cdd.go.th/th/content/category/detail/id/8/iid/447015"),
                ("ท่องเที่ยวใกล้สาขา", "https://opt-news.com/news-highlight/25180"),
            ]

            for ev in dated_items:
                used_today_branch.add(ev["topic"])
                src_link = next((u for kw, u in SOURCE_BY_CAT if kw in ev["cat"] or kw in ev["topic"]), None)
                note_parts = []
                if is_sunday_closed:
                    note_parts.append("ตั้งเวลาโพสต์ล่วงหน้าวันเสาร์ (สาขาปิดวันอาทิตย์)")
                if src_link:
                    note_parts.append(f"แหล่งข่าว: {src_link}")
                day_rows.append(
                    {
                        "day": d,
                        "date_label": label,
                        "time": ev["time"],
                        "fmt": ev["fmt"],
                        "cat": ev["cat"],
                        "topic": ev["topic"],
                        "steps": format_hyperlocal_steps(ev, branch, is_sunday_closed),
                        "group": ev["group"],
                        "status": "ยังไม่ทำ",
                        "note": " | ".join(note_parts) if note_parts else None,
                    }
                )

            # Decide target daily volume:
            # - Closed Sunday (Nong Dan): 2 scheduled online posts total
            # - Event day or Weekend: 4 hyper-local posts/day
            # - Regular weekday: 3 hyper-local posts/day
            if is_sunday_closed:
                target_count = 2
                candidate_times = ["10:00", "15:00"]
                recipe = ["alert", "poll"]
            elif is_weekend or len(dated_items) > 0:
                target_count = 4
                candidate_times = ["09:30", "11:00", "13:30", "15:30"]
                recipe = weekend_recipes[(d + b_idx) % len(weekend_recipes)]
            else:
                target_count = 3
                candidate_times = ["10:00", "13:00", "15:00"]
                recipe = weekday_recipes[(d + b_idx) % len(weekday_recipes)]

            taken_times = {r["time"] for r in day_rows}
            avail_times = [t for t in candidate_times if t not in taken_times]
            # Fallback times if needed
            for extra_t in ["10:00", "11:00", "13:00", "13:30", "15:00", "15:30"]:
                if extra_t not in taken_times and extra_t not in avail_times:
                    avail_times.append(extra_t)

            rec_idx = 0
            while len(day_rows) < target_count and avail_times:
                pool_key = recipe[rec_idx % len(recipe)]
                rec_idx += 1
                cand = rot.take(pool_key, online_only=is_sunday_closed, avoid_topics=used_today_branch)
                used_today_branch.add(cand["topic"])
                slot_t = avail_times.pop(0)
                day_rows.append(
                    {
                        "day": d,
                        "date_label": label,
                        "time": slot_t,
                        "fmt": cand["fmt"],
                        "cat": cand["cat"],
                        "topic": cand["topic"],
                        "steps": format_hyperlocal_steps(cand, branch, is_sunday_closed),
                        "group": cand["group"],
                        "status": "ยังไม่ทำ",
                        "note": "ตั้งเวลาโพสต์ล่วงหน้าวันเสาร์ (สาขาปิดวันอาทิตย์)" if is_sunday_closed else None,
                    }
                )

            day_rows.sort(key=lambda x: x["time"])
            plan[b_idx].extend(day_rows)

    return plan


def verify_hyperlocal_plan(plan: dict[int, list[dict]], branches: list[dict]):
    total = 0
    per_branch = {}
    groups = Counter()
    cats = Counter()
    for b_idx, branch in enumerate(branches):
        rows = plan[b_idx]
        assert len(rows) > 0
        per_branch[branch["name"]] = len(rows)
        total += len(rows)
        for r in rows:
            assert "คำถามชวนคอมเมนต์ / CTA:" in r["steps"]
            assert branch["phone"] in r["steps"]
            groups[r["group"]] += 1
            cats[r["cat"]] += 1

    # Check same-day cross-branch uniqueness
    by_day_topics = defaultdict(list)
    for b_idx in range(len(branches)):
        for r in plan[b_idx]:
            by_day_topics[r["day"]].append(r["topic"])
    same_day_dups = sum(len(ts) - len(set(ts)) for ts in by_day_topics.values())
    assert same_day_dups == 0, f"Found {same_day_dups} cross-branch same-day duplicate topics!"

    return {
        "total_posts": total,
        "per_branch": per_branch,
        "same_day_cross_branch_dups": same_day_dups,
        "groups": dict(groups),
        "categories": dict(cats),
    }


def _estimate_height(text: str, col_width: int = 64) -> float:
    if not text:
        return 24
    total_lines = sum(max(1, math.ceil(len(p) / max(1, col_width - 4))) for p in str(text).split("\n"))
    return max(30, min(175, total_lines * 15.5 + 10))


def write_hyperlocal_workbook(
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
    f_poll = Font(name=FONT_NAME, bold=True, size=10, color="6D28D9")
    f_event = Font(name=FONT_NAME, bold=True, size=10, color="BE123C")

    fill_hdr = PatternFill("solid", fgColor="145A4A")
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

    def fmt_font(fmt_val: str):
        if fmt_val == VIDEO:
            return f_video
        if fmt_val == POLL:
            return f_poll
        if fmt_val == EVENT:
            return f_event
        return f_photo

    # ==================== TAB 1: ข้อมูล6สาขาและข่าวพื้นที่ ====================
    ws = wb.active
    ws.title = "ข้อมูล6สาขาและข่าวพื้นที่"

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

    ws.merge_cells("A1:G1")
    ws.cell(
        row=1,
        column=1,
        value=f"เรดาร์ข่าวสารและกิจกรรมชุมชนรอบ 6 สาขา {shop_name} (จ.เลย – จ.หนองบัวลำภู) — {title_period}",
    ).font = f_title
    ws.cell(row=1, column=1).alignment = wrap_vcenter
    ws.row_dimensions[1].height = 30

    r = 2
    ws.merge_cells(f"A{r}:G{r}")
    put_row(r, ["1) ข้อมูลพิกัดจริงทั้ง 6 สาขา และร้านเพื่อนบ้าน/วัด/โรงเรียนรอบสาขา (อัปเดตจาก Google Maps & Facebook)"], f_sec, fill_sec, 24)
    r += 1
    put_row(r, ["สาขา", "ที่อยู่จริง", "เบอร์โทร & เวลาเปิด", "ร้านเพื่อนบ้าน / ตลาดรอบร้าน", "วัด / โรงเรียน / จุดชุมชน", "ลิงก์ Facebook", "ลิงก์ Google Maps"], f_hdr, fill_hdr, 24)
    r += 1
    for b in branches:
        put_row(
            r,
            [
                b["name"],
                b["address"],
                f"{b['phone']}\n{b['hours']}",
                ", ".join(b["markets"] + b["neighbors"][:4]),
                ", ".join(b["temples_schools"] + b["nearby_spots"][:2]),
                b["facebook"],
                b["maps"],
            ],
            height=54,
        )
        ws.cell(row=r, column=1).font = f_bold
        r += 1

    r += 1
    ws.merge_cells(f"A{r}:G{r}")
    put_row(r, ["2) ปฏิทินข่าวสารและอีเวนต์จริงระดับจังหวัด/อำเภอ (ธ.ค. 2569 – ม.ค. 2570) พร้อมลิงก์แหล่งข้อมูลให้เข้าไปอ่านต่อได้"], f_sec, fill_sec, 24)
    r += 1
    put_row(r, ["ช่วงวันที่", "ข่าวสาร / อีเวนต์จริงในพื้นที่", "สาขาที่เกี่ยวข้อง", "แนวทางคอนเทนต์ชุมชนที่วางให้ในตาราง", None, "ลิงก์เว็บแหล่งข้อมูลอ้างอิง", None], f_hdr, fill_hdr, 24)
    ws.merge_cells(f"D{r}:E{r}")
    ws.merge_cells(f"F{r}:G{r}")
    r += 1
    for period, ev_name, scope, angle, src_urls in REGIONAL_EVENTS_RADAR:
        put_row(r, [period, ev_name, scope, angle, None, src_urls, None], height=56)
        ws.merge_cells(f"D{r}:E{r}")
        ws.merge_cells(f"F{r}:G{r}")
        ws.cell(row=r, column=1).font = f_bold
        ws.cell(row=r, column=6).font = Font(name=FONT_NAME, size=9, color="1155CC", underline="single")
        r += 1

    r += 1
    ws.merge_cells(f"A{r}:G{r}")
    put_row(
        r,
        [
            "หมายเหตุสำคัญ: 1) วันปกติจัดให้วันละ 3 คอนเทนต์ชุมชน/สาขา และวันหยุด/วันมีอีเวนต์จัดให้ 4 คอนเทนต์/สาขา (ไม่จำกัดคอนเทนต์ตามที่ต้องการ) "
            "2) สาขา นัทโมบาย หนองด่าน ปิดทำการวันอาทิตย์ จึงตั้งวันอาทิตย์เป็นคอนเทนต์ออนไลน์ (ตั้งเวลาโพสต์ล่วงหน้าวันเสาร์) "
            "3) ขออนุญาตร้านเพื่อนบ้าน/ลูกค้า/ผู้ปกครองก่อนถ่ายทุกครั้ง และงดข่าวลือ/การเมือง"
        ],
        f_bold,
        fill_subhdr,
        42,
    )

    for col, w in zip("ABCDEFG", [22, 34, 22, 34, 34, 30, 26]):
        ws.column_dimensions[col].width = w

    # ==================== TABS 2–7: 6 REAL BRANCHES ====================
    headers = [
        "วันที่", "เวลา", "ประเภท", "หมวด", "หัวข้อ",
        "วิธีทำ / ขั้นตอนละเอียด (ฮุก + วิธีทำ + คำถามชวนคุย + พิกัด)",
        "กลุ่มเป้าหมาย", "สถานะ", "ผู้รับผิดชอบ", "ลิงก์โพสต์", "หมายเหตุ",
    ]
    col_widths = [13, 8, 13, 28, 36, 66, 13, 13, 14, 22, 26]

    for b_idx, branch in enumerate(branches):
        s = wb.create_sheet(branch["name"])
        rows = plan[b_idx]
        last_row = 2 + len(rows)

        s.merge_cells("A1:K1")
        s.cell(
            row=1,
            column=1,
            value=f"{branch['name']} ({branch['area']}) — ข่าวสารและกิจกรรมชุมชน {title_period} | โทร {branch['phone']} ({branch['hours']})",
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

        prev_day = None
        for j, item in enumerate(rows):
            rr = j + 3
            is_day_start = item["day"] != prev_day
            prev_day = item["day"]

            row_bg_hex, badge_bg_hex = TIME_PALETTE.get(item["time"], ("F8FAFC", "E2E8F0"))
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
                item.get("note"),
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
                    c.font = fmt_font(v)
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

            s.row_dimensions[rr].height = _estimate_height(item["steps"], col_width=66)

        for idx, w in enumerate(col_widths, start=1):
            s.column_dimensions[get_column_letter(idx)].width = w

        dv = DataValidation(type="list", formula1='"' + ",".join(STATUS_OPTIONS) + '"', allow_blank=True)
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

    # ==================== TAB 8: คลังไอเดียชุมชนรายสาขา ====================
    ws_bank = wb.create_sheet("คลังไอเดียชุมชนรายสาขา")
    ws_bank.merge_cells("A1:F1")
    ws_bank.cell(row=1, column=1, value="คลังไอเดียข่าวพื้นที่และร้านเพื่อนบ้านแยกเฉพาะแต่ละสาขา (หยิบเพิ่มหรือสลับได้ไม่จำกัด)").font = f_title
    ws_bank.row_dimensions[1].height = 28

    for i, h in enumerate(["สาขา", "หมวด", "ประเภท", "หัวข้อเฉพาะพื้นที่", "ฮุก / ข้อความบนภาพ", "คำถามชวนคอมเมนต์ (CTA)"]):
        c = ws_bank.cell(row=2, column=i + 1, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell
    ws_bank.row_dimensions[2].height = 24

    brow_idx = 3
    for b in branches:
        bpools = build_branch_specific_pools(b)
        for pkey in ("neighbor", "help", "alert", "poll", "story"):
            for it in bpools[pkey]:
                fill = fill_zebra if brow_idx % 2 == 0 else None
                vals = [b["name"], it["cat"], it["fmt"], it["topic"], it["hook"], it["cta"]]
                for i, v in enumerate(vals):
                    c = ws_bank.cell(row=brow_idx, column=i + 1, value=v)
                    c.border = border_cell
                    if fill:
                        c.fill = fill
                    c.font = f_bold if i in (0, 3) else (fmt_font(v) if i == 2 else f_reg)
                    c.alignment = wrap_center if i == 2 else wrap_top
                ws_bank.row_dimensions[brow_idx].height = 30
                brow_idx += 1

    for col, w in zip("ABCDEF", [22, 26, 13, 38, 42, 42]):
        ws_bank.column_dimensions[col].width = w
    ws_bank.freeze_panes = "A3"

    # ==================== TAB 9: สรุปภาพรวม ====================
    ws_sum = wb.create_sheet("สรุปภาพรวม")
    ws_sum.merge_cells("A1:G1")
    ws_sum.cell(row=1, column=1, value=f"สรุปความคืบหน้าข่าวสารและกิจกรรมชุมชน 6 สาขา — {title_period}").font = f_title
    ws_sum.row_dimensions[1].height = 28

    for i, h in enumerate(["สาขา", "คอนเทนต์ทั้งหมด", "ยังไม่ทำ", "เตรียมแล้ว", "โพสต์แล้ว", "สลับหัวข้อ", "% โพสต์แล้ว"]):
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

    # Audience breakdown
    aud_start = tot_r + 2
    ws_sum.merge_cells(f"A{aud_start}:C{aud_start}")
    c_aud = ws_sum.cell(row=aud_start, column=1, value="สัดส่วนกลุ่มเป้าหมาย (รวม 6 สาขา)")
    c_aud.font = f_sec
    c_aud.fill = fill_sec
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

    # Format breakdown
    ws_sum.merge_cells(f"E{aud_start}:G{aud_start}")
    c_fmt = ws_sum.cell(row=aud_start, column=5, value="สัดส่วนรูปแบบคอนเทนต์ (รวม 6 สาขา)")
    c_fmt.font = f_sec
    c_fmt.fill = fill_sec
    for i, h in enumerate(["รูปแบบ", "จำนวนโพสต์", "สัดส่วน"]):
        c = ws_sum.cell(row=aud_start + 1, column=5 + i, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = wrap_center
        c.border = border_cell

    fmt_counts = Counter(r["fmt"] for b in range(len(branches)) for r in plan[b])
    for offset, (fname, cnt) in enumerate(sorted(fmt_counts.items())):
        rr = aud_start + 2 + offset
        for i, v in enumerate([fname, cnt, cnt / total_all]):
            c = ws_sum.cell(row=rr, column=5 + i, value=v)
            c.font = fmt_font(fname) if i == 0 else f_reg
            c.alignment = wrap_center
            c.border = border_cell
            if i == 2:
                c.number_format = "0.0%"
        ws_sum.row_dimensions[rr].height = 22

    for col, w in zip("ABCDEFG", [24, 16, 12, 12, 22, 14, 14]):
        ws_sum.column_dimensions[col].width = w

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description="Generate hyper-local 6-branch news & community schedules.")
    ap.add_argument("--year", type=int, required=True)
    ap.add_argument("--month", type=int, required=True)
    ap.add_argument("--start-day", type=int, default=1)
    ap.add_argument("--end-day", type=int, default=None)
    ap.add_argument("--branches", type=Path, default=SHARED_BRANCHES)
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()

    shop_name, branches = load_branches(args.branches)
    plan = generate_hyperlocal_plan(args.year, args.month, branches, args.start_day, args.end_day)
    stats = verify_hyperlocal_plan(plan, branches)

    be_year = args.year + 543
    num_days = calendar.monthrange(args.year, args.month)[1]
    end_d = min(args.end_day or num_days, num_days)
    if args.start_day != 1 or end_d != num_days:
        title_period = f"{args.start_day}–{end_d} {MONTHS_TH[args.month]} {be_year}"
    else:
        title_period = f"{MONTHS_TH[args.month]} {be_year}"

    write_hyperlocal_workbook(plan, branches, shop_name, title_period, args.out)
    print(f"Saved: {args.out}")
    print("QA Stats:", json.dumps(stats, ensure_ascii=False))


if __name__ == "__main__":
    main()
