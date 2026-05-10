"""Write the two v2 xlsx workbooks consumed by Excel / WPS.

Outputs:
    /projects/sandbox/smmz/图一_AI智能体后统计流程_v2.xlsx
    /projects/sandbox/smmz/图二_现在统计流程_v2.xlsx

Each workbook has 5 sheets in this order:
    1. 流程总表
    2. 一线填报层-各机列主操三班倒
    3. 角色职责清单
    4. 时间轴
    5. 领导批注原文

Font / color rules (user non-negotiable):
    - SimHei bold for Chinese text
    - Times New Roman bold for digits / time / IDs / machine-line labels
    - 图二 痛点/耗时 column: SimHei bold color FFC00000 (red)
    - 图一 AI替代/效率提升 column: SimHei bold color FF00B050 (green)
"""
from __future__ import annotations

import json
import os
import re
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from build_workflow_data import (
    LAYERS,
    MISSING,
    TIME_SLOTS,
    build_figure_one,
    build_figure_two,
)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROSTERS_PATH = os.path.join(ROOT, "scripts", "rosters.json")

# ----- style constants ----------------------------------------------------
FONT_CN = Font(name="SimHei", bold=True, size=11)
FONT_EN = Font(name="Times New Roman", bold=True, size=11)
FONT_TITLE = Font(name="SimHei", bold=True, size=14)
FONT_VERSION = Font(name="SimHei", bold=True, size=11)
FONT_HEADER = Font(name="SimHei", bold=True, size=11, color="FF000000")
FONT_PAIN = Font(name="SimHei", bold=True, color="FFC00000", size=11)
FONT_AI = Font(name="SimHei", bold=True, color="FF00B050", size=11)
FONT_EN_RED = Font(name="Times New Roman", bold=True, color="FFC00000", size=11)
FONT_EN_GREEN = Font(name="Times New Roman", bold=True, color="FF00B050", size=11)

FILL_L1 = PatternFill("solid", fgColor="FFDCE6F1")  # 一线
FILL_L2 = PatternFill("solid", fgColor="FFFFF2CC")  # 车间
FILL_L3 = PatternFill("solid", fgColor="FFE2EFDA")  # 分厂
FILL_L4 = PatternFill("solid", fgColor="FFF8CBAD")  # 公司
FILL_L5 = PatternFill("solid", fgColor="FFD9E1F2")  # 决策
FILL_TITLE = PatternFill("solid", fgColor="FFF2F2F2")
FILL_HEADER = PatternFill("solid", fgColor="FFBDD7EE")

LAYER_FILLS: dict[str, PatternFill] = {
    "一线填报层": FILL_L1,
    "车间汇总层": FILL_L2,
    "分厂审核层": FILL_L3,
    "公司汇总层": FILL_L4,
    "决策层": FILL_L5,
}

ALIGN = Alignment(wrap_text=True, vertical="center", horizontal="center")
ALIGN_LEFT = Alignment(wrap_text=True, vertical="center", horizontal="left")

THIN = Side(style="thin", color="FF808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

EN_RE = re.compile(r"^[\d\s:：\-#A-Za-z./]+$")


def _is_en_like(value: Any) -> bool:
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str) and value and EN_RE.match(value):
        return True
    return False


def apply_cell(
    ws,
    row: int,
    col: int,
    value: Any,
    *,
    force_font: Font | None = None,
    layer: str | None = None,
    is_pain: bool = False,
    is_ai: bool = False,
    title: bool = False,
    align: Alignment | None = None,
    header: bool = False,
) -> None:
    """Write `value` to (row, col) with the project font/color/fill rules."""
    cell = ws.cell(row=row, column=col, value=value)
    if title:
        font = FONT_TITLE
    elif header:
        font = FONT_HEADER
    elif is_pain:
        font = FONT_EN_RED if _is_en_like(value) else FONT_PAIN
    elif is_ai:
        font = FONT_EN_GREEN if _is_en_like(value) else FONT_AI
    elif force_font is not None:
        font = force_font
    elif _is_en_like(value):
        font = FONT_EN
    else:
        font = FONT_CN
    cell.font = font
    cell.alignment = align or ALIGN
    cell.border = BORDER
    if title:
        cell.fill = FILL_TITLE
    elif header:
        cell.fill = FILL_HEADER
    elif layer and layer in LAYER_FILLS:
        cell.fill = LAYER_FILLS[layer]


def _set_widths(ws, widths: list[int]) -> None:
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ----- sheet writers ------------------------------------------------------

FLOW_HEADERS_FIG_ONE = [
    "节点ID", "层级", "时间段", "车间", "机列", "班次", "角色", "姓名",
    "动作", "输出物", "耗时(分)", "工具/载体", "AI替代/效率提升",
]
FLOW_HEADERS_FIG_TWO = [
    "节点ID", "层级", "时间段", "车间", "机列", "班次", "角色", "姓名",
    "动作", "输出物", "耗时(分)", "工具/载体", "痛点/耗时",
]
FLOW_WIDTHS = [10, 14, 14, 14, 10, 10, 14, 14, 28, 20, 10, 26, 30]


def write_flow_sheet(ws, fig: dict[str, Any]) -> None:
    is_one = fig["figure"] == "one"
    headers = FLOW_HEADERS_FIG_ONE if is_one else FLOW_HEADERS_FIG_TWO
    ncol = len(headers)
    last_col_letter = get_column_letter(ncol)

    # row 1: title
    ws.merge_cells(f"A1:{last_col_letter}1")
    apply_cell(ws, 1, 1, fig["title"], title=True)
    # row 2: version line
    meta = (
        f"版本 {fig['version']}  ·  日期 {fig['date']}  ·  编制 {fig['author']}  ·  "
        f"节点 {len(fig['nodes'])}  ·  层级 {len(fig['layers'])}  ·  时间段 {len(fig['time_slots'])}"
    )
    ws.merge_cells(f"A2:{last_col_letter}2")
    apply_cell(ws, 2, 1, meta, force_font=FONT_VERSION)

    # row 3: headers
    for idx, h in enumerate(headers, start=1):
        apply_cell(ws, 3, idx, h, header=True)

    # body rows
    row = 4
    for node in fig["nodes"]:
        layer = node["layer"]
        values = [
            node["id"],
            layer,
            node["time_slot"],
            node["workshop"],
            node["machine_line"],
            node["shift"],
            node["role"],
            node["person"],
            node["action"],
            node["output"],
            node["duration_v2_min"] if is_one else node["duration_v1_min"],
            node["tools_v2"] if is_one else node["tools_v1"],
            node["ai_win_v2"] if is_one else node["pain_v1"],
        ]
        for idx, v in enumerate(values, start=1):
            if idx == 13:
                apply_cell(
                    ws, row, idx, v,
                    is_ai=is_one, is_pain=not is_one,
                    layer=layer, align=ALIGN_LEFT,
                )
            elif idx in (9, 10, 12):
                apply_cell(ws, row, idx, v, layer=layer, align=ALIGN_LEFT)
            else:
                apply_cell(ws, row, idx, v, layer=layer)
        ws.row_dimensions[row].height = 60
        row += 1

    last_row = row - 1
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22
    _set_widths(ws, FLOW_WIDTHS)
    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:{last_col_letter}{last_row}"


ROSTER_HEADERS = [
    "分厂", "子厂", "机列",
    "白班主操", "小夜主操", "大夜主操",
    "班长(白)", "班长(小)", "班长(大)",
    "副主任(白)", "副主任(小)", "副主任(大)",
    "统计员", "机修班长", "电工班长", "车间主任",
]
ROSTER_WIDTHS = [14, 14, 14, 16, 16, 16, 14, 14, 14, 14, 14, 14, 14, 14, 14, 16]


def write_roster_sheet(ws, fig: dict[str, Any]) -> None:
    with open(ROSTERS_PATH, "r", encoding="utf-8") as fh:
        rosters = json.load(fh)
    entries = [(k, v) for k, v in rosters.items() if k != "_meta"]
    # stable sort by 分厂 / 子厂 / 机列 (already grouped in rosters.json, but be explicit)
    entries.sort(key=lambda kv: (kv[1]["分厂"], kv[1]["子厂"], kv[1]["机列"]))

    ncol = len(ROSTER_HEADERS)
    last_col_letter = get_column_letter(ncol)

    ws.merge_cells(f"A1:{last_col_letter}1")
    apply_cell(ws, 1, 1, f"{fig['title']} · 一线填报层 各机列主操三班倒", title=True)

    meta = (
        f"版本 {fig['version']}  ·  日期 {fig['date']}  ·  编制 {fig['author']}  ·  "
        f"机列 {len(entries)}  ·  姓名取自两份排班表; 空缺 {MISSING}"
    )
    ws.merge_cells(f"A2:{last_col_letter}2")
    apply_cell(ws, 2, 1, meta, force_font=FONT_VERSION)

    for idx, h in enumerate(ROSTER_HEADERS, start=1):
        apply_cell(ws, 3, idx, h, header=True)

    row = 4
    for _, entry in entries:
        values = [
            entry["分厂"],
            entry["子厂"],
            entry["机列"],
            entry["白班主操"],
            entry["小夜主操"],
            entry["大夜主操"],
            entry["班长_白班"],
            entry["班长_小夜"],
            entry["班长_大夜"],
            entry["副主任_白班"],
            entry["副主任_小夜"],
            entry["副主任_大夜"],
            entry["统计员"],
            entry["机修班长"],
            entry["电工班长"],
            entry["车间主任"],
        ]
        for idx, v in enumerate(values, start=1):
            apply_cell(ws, row, idx, v, layer="一线填报层")
        ws.row_dimensions[row].height = 36
        row += 1

    last_row = row - 1
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22
    _set_widths(ws, ROSTER_WIDTHS)
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{last_col_letter}{last_row}"


ROLE_HEADERS = ["角色", "姓名/归属", "职责描述", "工作时段", "输出物", "上游", "下游"]
ROLE_WIDTHS = [14, 30, 40, 18, 28, 22, 22]


def write_roles_sheet(ws, fig: dict[str, Any]) -> None:
    ncol = len(ROLE_HEADERS)
    last_col_letter = get_column_letter(ncol)

    ws.merge_cells(f"A1:{last_col_letter}1")
    apply_cell(ws, 1, 1, f"{fig['title']} · 角色职责清单", title=True)

    meta = (
        f"版本 {fig['version']}  ·  日期 {fig['date']}  ·  编制 {fig['author']}  ·  "
        f"角色 {len(fig['roles'])}"
    )
    ws.merge_cells(f"A2:{last_col_letter}2")
    apply_cell(ws, 2, 1, meta, force_font=FONT_VERSION)

    for idx, h in enumerate(ROLE_HEADERS, start=1):
        apply_cell(ws, 3, idx, h, header=True)

    row = 4
    for role in fig["roles"]:
        values = [
            role["role"],
            role["person"],
            role["responsibility"],
            role["hours"],
            role["output"],
            role["upstream"],
            role["downstream"],
        ]
        for idx, v in enumerate(values, start=1):
            align = ALIGN_LEFT if idx in (2, 3, 5, 6, 7) else ALIGN
            apply_cell(ws, row, idx, v, align=align)
        ws.row_dimensions[row].height = 60
        row += 1

    last_row = row - 1
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22
    _set_widths(ws, ROLE_WIDTHS)
    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:{last_col_letter}{last_row}"


def write_timeline_sheet(ws, fig: dict[str, Any]) -> None:
    """Grid: rows = 5 layers, cols = 8 time slots, cells list node IDs."""
    time_slots: list[str] = fig["time_slots"]
    layers: list[str] = fig["layers"]
    ncol = 1 + len(time_slots)
    last_col_letter = get_column_letter(ncol)

    ws.merge_cells(f"A1:{last_col_letter}1")
    apply_cell(ws, 1, 1, f"{fig['title']} · 时间轴 (层级 × 时间段 → 节点ID)", title=True)

    meta = (
        f"版本 {fig['version']}  ·  日期 {fig['date']}  ·  编制 {fig['author']}  ·  "
        f"层级 {len(layers)} × 时间段 {len(time_slots)}"
    )
    ws.merge_cells(f"A2:{last_col_letter}2")
    apply_cell(ws, 2, 1, meta, force_font=FONT_VERSION)

    # header row
    apply_cell(ws, 3, 1, "层级 \\ 时间段", header=True)
    for idx, ts in enumerate(time_slots, start=2):
        apply_cell(ws, 3, idx, ts, header=True)

    # bucket: (layer, time_slot) -> [node ids]
    bucket: dict[tuple[str, str], list[str]] = {}
    for n in fig["nodes"]:
        bucket.setdefault((n["layer"], n["time_slot"]), []).append(n["id"])

    row = 4
    for layer in layers:
        apply_cell(ws, row, 1, layer, layer=layer, force_font=FONT_CN)
        for idx, ts in enumerate(time_slots, start=2):
            ids = bucket.get((layer, ts), [])
            if ids:
                value = ", ".join(sorted(ids))
                apply_cell(ws, row, idx, value, layer=layer, force_font=FONT_EN)
            else:
                apply_cell(ws, row, idx, "—", layer=layer, force_font=FONT_CN)
        ws.row_dimensions[row].height = 60
        row += 1

    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22
    widths = [18] + [22] * len(time_slots)
    _set_widths(ws, widths)
    ws.freeze_panes = "B4"


ANNO_HEADERS = ["页码", "原文", "涉及节点ID", "分类"]
ANNO_WIDTHS = [14, 60, 20, 22]


def write_annotations_sheet(ws, fig: dict[str, Any]) -> None:
    ncol = len(ANNO_HEADERS)
    last_col_letter = get_column_letter(ncol)

    ws.merge_cells(f"A1:{last_col_letter}1")
    apply_cell(ws, 1, 1, f"{fig['title']} · 领导批注原文", title=True)

    meta = (
        f"版本 {fig['version']}  ·  日期 {fig['date']}  ·  编制 {fig['author']}  ·  "
        f"来源 .tmp_scans/scan_*.png · 待用户转写"
    )
    ws.merge_cells(f"A2:{last_col_letter}2")
    apply_cell(ws, 2, 1, meta, force_font=FONT_VERSION)

    for idx, h in enumerate(ANNO_HEADERS, start=1):
        apply_cell(ws, 3, idx, h, header=True)

    row = 4
    for sec in fig["leader_annotations"]:
        page = sec.get("page", "")
        text = sec.get("text", "") or "[待用户转写]"
        category = sec.get("category", "[待用户转写]")
        # 页码 -> FONT_EN (it's an ID like scan_1_p1)
        apply_cell(ws, row, 1, page, force_font=FONT_EN)
        apply_cell(ws, row, 2, text, force_font=FONT_CN, align=ALIGN_LEFT)
        apply_cell(ws, row, 3, "N-90/N-91/N-92", force_font=FONT_EN)
        apply_cell(ws, row, 4, category, force_font=FONT_CN)
        # give empty/placeholder bodies enough room but don't balloon for short text
        approx = text.count("\n") + 1
        ws.row_dimensions[row].height = max(60, min(180, 24 * approx + 20))
        row += 1

    last_row = row - 1
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22
    _set_widths(ws, ANNO_WIDTHS)
    ws.freeze_panes = "B4"
    if last_row >= 4:
        ws.auto_filter.ref = f"A3:{last_col_letter}{last_row}"


# ----- workbook assembler -------------------------------------------------

SHEET_ORDER = [
    "流程总表",
    "一线填报层-各机列主操三班倒",
    "角色职责清单",
    "时间轴",
    "领导批注原文",
]


def build_workbook(fig: dict[str, Any], out_path: str) -> None:
    wb = Workbook()
    # default sheet
    ws = wb.active
    ws.title = SHEET_ORDER[0]
    write_flow_sheet(ws, fig)

    ws = wb.create_sheet(SHEET_ORDER[1])
    write_roster_sheet(ws, fig)

    ws = wb.create_sheet(SHEET_ORDER[2])
    write_roles_sheet(ws, fig)

    ws = wb.create_sheet(SHEET_ORDER[3])
    write_timeline_sheet(ws, fig)

    ws = wb.create_sheet(SHEET_ORDER[4])
    write_annotations_sheet(ws, fig)

    wb.save(out_path)


def _main() -> int:
    f1 = build_figure_one()
    f2 = build_figure_two()

    out1 = os.path.join(ROOT, "图一_AI智能体后统计流程_v2.xlsx")
    out2 = os.path.join(ROOT, "图二_现在统计流程_v2.xlsx")

    build_workbook(f1, out1)
    build_workbook(f2, out2)

    print(f"wrote {out1} ({len(f1['nodes'])} nodes, {len(f1['roles'])} roles)")
    print(f"wrote {out2} ({len(f2['nodes'])} nodes, {len(f2['roles'])} roles)")
    return 0


if __name__ == "__main__":
    raise SystemExit(_main())
