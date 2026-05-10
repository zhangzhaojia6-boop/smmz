"""Build in-memory workflow data dicts consumed by gen_xlsx.py.

Exposes:
    build_figure_one()  -> dict  # AI-after (v2) workflow
    build_figure_two()  -> dict  # current-state workflow

Both dicts share the same node ID space and differ only in which tool /
duration / gain-or-pain columns are surfaced.  The 5-layer, 8-time-slot
skeleton is fixed.  Personnel come from scripts/rosters.json only;
missing slots become '(排班待定)'.  Leader-annotation sections are parsed
from scripts/annotations.txt (placeholders until the user transcribes).
"""
from __future__ import annotations

import json
import os
import re
from typing import Any

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROSTERS_PATH = os.path.join(ROOT, "scripts", "rosters.json")
ANNOTATIONS_PATH = os.path.join(ROOT, "scripts", "annotations.txt")

# ----- fixed skeleton -----------------------------------------------------
TIME_SLOTS: list[str] = [
    "7:30前",
    "7:30-8:00",
    "8:00-8:30",
    "8:30-9:20",
    "9:20-9:30",
    "9:30-9:45",
    "9:45-9:50",
    "9:50-10:00",
]

LAYERS: list[str] = [
    "一线填报层",
    "车间汇总层",
    "分厂审核层",
    "公司汇总层",
    "决策层",
]

TITLE_FIG_ONE = "图一 · AI智能体后统计流程 (v2)"
TITLE_FIG_TWO = "图二 · 现在统计流程 (v2)"
VERSION = "v2"
DATE = "2026-05-09"
AUTHOR = "工艺/数据组"
MISSING = "(排班待定)"

# Priority 子厂 the user explicitly called out; used to pick machine-lines
# to surface in 流程总表 (sheet 1) without blowing up the row count.
PRIORITY_SUBPLANTS = [
    "铸轧二", "铸轧三", "铸锭",
    "1650冷轧", "2050冷轧", "1850冷轧",
    "热轧", "剪切", "拉矫",
    "新厂", "园区",
    "彩涂",
]

# Explicit machine-line selection (keys into rosters.json) used to drive
# the 流程总表 一线填报层 rows.  Keeps the sheet <= ~80 rows while covering
# every priority 子厂.
SELECTED_MACHINE_LINES: list[str] = [
    "铸轧分厂/铸轧二/1#",
    "铸轧分厂/铸轧二/2#",
    "铸轧分厂/铸轧三/1#",
    "铸轧分厂/铸轧三/2#",
    "铸锭/1#",
    "铸锭/2#",
    "冷轧分厂/1650冷轧/1650#",
    "冷轧分厂/2050冷轧/2050#",
    "冷轧分厂/1850冷轧/1#",
    "热轧/热轧机",
    "剪切分厂/剪切/1#",
    "剪切分厂/拉矫/拉矫",
    "在线退火分厂/新厂/新厂南",
    "在线退火分厂/园区/园区南",
    "彩涂/涂漆生产线",
]


def _load_rosters() -> dict[str, Any]:
    with open(ROSTERS_PATH, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _roster_entries(rosters: dict[str, Any]) -> dict[str, dict[str, str]]:
    return {k: v for k, v in rosters.items() if k != "_meta"}


def _nz(value: str) -> str:
    """Normalize to non-empty; fall back to placeholder."""
    if not value or not value.strip():
        return MISSING
    return value.strip()


# ----- leader annotations parser -----------------------------------------

def parse_annotations(path: str = ANNOTATIONS_PATH) -> list[dict[str, str]]:
    """Parse scripts/annotations.txt into a list of section dicts.

    Each section begins with a line like '# scan_1_p1'.  Returns:
        [{'page': 'scan_1_p1', 'text': '...', 'category': '...'}, ...]
    Blank sections are included so the sheet layout matches the 7 PNG pages.
    """
    if not os.path.exists(path):
        return []
    sections: list[dict[str, str]] = []
    current_page: str | None = None
    current_body: list[str] = []

    def flush() -> None:
        if current_page is None:
            return
        body = "\n".join(line for line in current_body if line.strip())
        # classifier: placeholder-aware
        if not body or "待用户转写" in body:
            category = "[待用户转写]"
        else:
            tags = []
            for tag in ("新增节点", "修改节点", "责任要求", "时间要求"):
                if tag in body:
                    tags.append(tag)
            category = "/".join(tags) if tags else "[未分类]"
        sections.append({"page": current_page, "text": body, "category": category})

    with open(path, "r", encoding="utf-8") as fh:
        for raw in fh:
            line = raw.rstrip("\n")
            m = re.match(r"^#\s*(scan_\d+_p\d+)\s*$", line)
            if m:
                flush()
                current_page = m.group(1)
                current_body = []
                continue
            if current_page is None:
                continue  # skip header comments
            current_body.append(line)
        flush()
    return sections


# ----- node constructors -------------------------------------------------

def _mk_node(**kwargs: Any) -> dict[str, Any]:
    """Create a node dict with default slots for optional keys."""
    defaults: dict[str, Any] = {
        "id": "",
        "layer": "",
        "time_slot": "",
        "workshop": "",
        "machine_line": "",
        "shift": "",
        "role": "",
        "person": MISSING,
        "action": "",
        "output": "",
        "tools_v1": "",
        "tools_v2": "",
        "duration_v1_min": 0,
        "duration_v2_min": 0,
        "pain_v1": "",
        "ai_win_v2": "",
        "source": "plan",
    }
    defaults.update(kwargs)
    return defaults


def _frontline_nodes(
    rosters: dict[str, dict[str, str]],
    next_id: list[int],
) -> list[dict[str, Any]]:
    """One row per selected machine-line per morning time slot, 白班 main.

    Each machine-line yields 3 rows (7:30前 / 7:30-8:00 / 8:00-8:30).
    Shift field is 白班 for 7:30-8:00 and 8:00-8:30 (active operator);
    7:30前 captures the cross-shift handoff and uses shift='三班交接'
    with the 白班 主操 as the receiving operator.
    """
    nodes: list[dict[str, Any]] = []
    for key in SELECTED_MACHINE_LINES:
        entry = rosters.get(key)
        if entry is None:
            # skip silently; the machine-line may have been dropped upstream
            continue
        fenchang = entry.get("分厂", "")
        zichang = entry.get("子厂", fenchang)
        ml = entry.get("机列", "")
        bai = _nz(entry.get("白班主操", ""))
        xiao = _nz(entry.get("小夜主操", ""))
        da = _nz(entry.get("大夜主操", ""))

        # 7:30前 — handoff: 大夜->白班 (record previous-shift production)
        nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
        nodes.append(_mk_node(
            id=nid, layer="一线填报层", time_slot="7:30前",
            workshop=zichang, machine_line=ml, shift="白班", role="主操",
            person=bai,
            action="接班·记录上班大夜产量与不合格品",
            output="班产记录卡(接班)",
            tools_v1="纸质班产卡+微信群+口头传达",
            tools_v2="AI语音录入+自动校验+实时同步",
            duration_v1_min=15, duration_v2_min=3,
            pain_v1="手抄易错/交接遗漏/信息口口相传",
            ai_win_v2="语音转写+AI交叉校验+自动汇总",
        ))

        # 7:30-8:00 — 白班 首检 / 首件填报
        nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
        nodes.append(_mk_node(
            id=nid, layer="一线填报层", time_slot="7:30-8:00",
            workshop=zichang, machine_line=ml, shift="白班", role="主操",
            person=bai,
            action="首检·首件检测与填报",
            output="首件检验记录",
            tools_v1="纸质首检表+对讲机",
            tools_v2="AI视觉辅检+电子首检单",
            duration_v1_min=20, duration_v2_min=5,
            pain_v1="判定依赖经验/记录不全/追溯难",
            ai_win_v2="视觉识别关键尺寸+自动存档+可追溯",
        ))

        # 8:00-8:30 — 白班 班中产量上报
        nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
        nodes.append(_mk_node(
            id=nid, layer="一线填报层", time_slot="8:00-8:30",
            workshop=zichang, machine_line=ml, shift="白班", role="主操",
            person=bai,
            action="班中产量与不合格品实时上报",
            output="班中产量流水",
            tools_v1="纸质流水账+微信群照片",
            tools_v2="AI智能体语音播报+看板联动",
            duration_v1_min=10, duration_v2_min=2,
            pain_v1="重复填报/数据滞后/口径不一",
            ai_win_v2="一次录入多点下发+实时看板",
        ))

        # Extra info preserved (小夜/大夜 操作员) — shown in sheet2 but also
        # stored here on the node for reference.
        nodes[-3]["extra_xiao_ye"] = xiao
        nodes[-3]["extra_da_ye"] = da
    return nodes


def _workshop_nodes(
    rosters: dict[str, dict[str, str]],
    next_id: list[int],
) -> list[dict[str, Any]]:
    """One node per key 子厂 for 班长汇总 (8:30-9:20) and 统计员复核 (9:20-9:30)."""
    # collect first roster entry per 子厂 to source 班长 / 统计员
    seen: dict[tuple[str, str], dict[str, str]] = {}
    order: list[tuple[str, str]] = []
    for key in SELECTED_MACHINE_LINES:
        entry = rosters.get(key)
        if not entry:
            continue
        pair = (entry.get("分厂", ""), entry.get("子厂", ""))
        if pair not in seen:
            seen[pair] = entry
            order.append(pair)
    nodes: list[dict[str, Any]] = []
    for fenchang, zichang in order:
        entry = seen[(fenchang, zichang)]
        banzhang = _nz(entry.get("班长_白班", ""))
        tongji = _nz(entry.get("统计员", ""))

        nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
        nodes.append(_mk_node(
            id=nid, layer="车间汇总层", time_slot="8:30-9:20",
            workshop=zichang, machine_line="", shift="白班", role="班长",
            person=banzhang,
            action="班长汇总各机列产量并二次核对",
            output="车间班产汇总表",
            tools_v1="纸质汇总表+Excel手工录入",
            tools_v2="AI自动汇总+异常弹窗",
            duration_v1_min=50, duration_v2_min=8,
            pain_v1="跨机列抄写/单位不统一/易漏项",
            ai_win_v2="机列数据自动归并+单位校验+异常预警",
        ))

        nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
        nodes.append(_mk_node(
            id=nid, layer="车间汇总层", time_slot="9:20-9:30",
            workshop=zichang, machine_line="", shift="白班", role="统计员",
            person=tongji,
            action="统计员复核班长汇总并格式化",
            output="车间汇总报表",
            tools_v1="Excel+打印传阅",
            tools_v2="一键生成标准报表",
            duration_v1_min=10, duration_v2_min=2,
            pain_v1="格式反复调整/版本混乱",
            ai_win_v2="标准模板+版本锁定+自动下发",
        ))
    return nodes


def _branch_nodes(
    rosters: dict[str, dict[str, str]],
    next_id: list[int],
) -> list[dict[str, Any]]:
    """One node per 分厂 at 9:30-9:45, role 副主任 (车间主任 as 备注)."""
    # first entry per 分厂
    seen: dict[str, dict[str, str]] = {}
    order: list[str] = []
    for key in SELECTED_MACHINE_LINES:
        entry = rosters.get(key)
        if not entry:
            continue
        fc = entry.get("分厂", "")
        if fc not in seen:
            seen[fc] = entry
            order.append(fc)
    nodes: list[dict[str, Any]] = []
    for fenchang in order:
        entry = seen[fenchang]
        fu_zhuren = _nz(entry.get("副主任_白班", ""))
        zhuren = _nz(entry.get("车间主任", ""))
        # prefer 副主任_白班; if missing, fall back to 车间主任
        person = fu_zhuren if fu_zhuren != MISSING else zhuren

        nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
        nodes.append(_mk_node(
            id=nid, layer="分厂审核层", time_slot="9:30-9:45",
            workshop=fenchang, machine_line="", shift="白班",
            role="副主任/车间主任", person=person,
            action="分厂审核各车间汇总并质疑异常",
            output="分厂审核意见单",
            tools_v1="Excel逐表核对+电话沟通",
            tools_v2="AI异常标注+一键回退申诉",
            duration_v1_min=15, duration_v2_min=4,
            pain_v1="异常定位慢/审核标准不统一",
            ai_win_v2="AI同比环比预警+统一口径审核",
        ))
    return nodes


def _company_and_decision_nodes(
    next_id: list[int],
) -> list[dict[str, Any]]:
    nodes: list[dict[str, Any]] = []
    nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
    nodes.append(_mk_node(
        id=nid, layer="公司汇总层", time_slot="9:45-9:50",
        workshop="公司", machine_line="", shift="白班", role="公司统计员",
        person=MISSING,
        action="公司级汇总分厂报表并生成全公司日产报表",
        output="公司日产报表",
        tools_v1="多Excel合并+邮件下发",
        tools_v2="AI智能体一键出表+钉钉/微信自动下发",
        duration_v1_min=5, duration_v2_min=1,
        pain_v1="格式不统一/合并耗时/易漏分厂",
        ai_win_v2="模板统一+自动合并+缺报预警",
    ))

    nid = f"N-{next_id[0]:02d}"; next_id[0] += 1
    nodes.append(_mk_node(
        id=nid, layer="决策层", time_slot="9:50-10:00",
        workshop="公司", machine_line="", shift="白班", role="副总/总经理",
        person=MISSING,
        action="早会决策·排产调整·异常处置",
        output="决策指令",
        tools_v1="口头+微信+纸质报表",
        tools_v2="决策看板+AI归因分析",
        duration_v1_min=10, duration_v2_min=10,
        pain_v1="数据滞后/口径不一/决策凭经验",
        ai_win_v2="实时全景看板+AI归因建议+指令留痕",
    ))
    return nodes


def _leader_annotation_nodes() -> list[dict[str, Any]]:
    """3 placeholder nodes at N-90/91/92 cross-referenced by 领导批注原文 sheet."""
    return [
        _mk_node(
            id="N-90", layer="一线填报层", time_slot="8:00-8:30",
            workshop="[待用户转写]", machine_line="", shift="白班",
            role="[待用户转写]", person="[待用户转写]",
            action="[待用户转写]", output="[待用户转写]",
            tools_v1="[待用户转写]", tools_v2="[待用户转写]",
            duration_v1_min=0, duration_v2_min=0,
            pain_v1="[待用户转写]", ai_win_v2="[待用户转写]",
            source="leader_annotation",
        ),
        _mk_node(
            id="N-91", layer="车间汇总层", time_slot="9:20-9:30",
            workshop="[待用户转写]", machine_line="", shift="白班",
            role="[待用户转写]", person="[待用户转写]",
            action="[待用户转写]", output="[待用户转写]",
            tools_v1="[待用户转写]", tools_v2="[待用户转写]",
            duration_v1_min=0, duration_v2_min=0,
            pain_v1="[待用户转写]", ai_win_v2="[待用户转写]",
            source="leader_annotation",
        ),
        _mk_node(
            id="N-92", layer="公司汇总层", time_slot="9:45-9:50",
            workshop="[待用户转写]", machine_line="", shift="白班",
            role="[待用户转写]", person="[待用户转写]",
            action="[待用户转写]", output="[待用户转写]",
            tools_v1="[待用户转写]", tools_v2="[待用户转写]",
            duration_v1_min=0, duration_v2_min=0,
            pain_v1="[待用户转写]", ai_win_v2="[待用户转写]",
            source="leader_annotation",
        ),
    ]


# ----- roles sheet data ---------------------------------------------------

def build_roles(rosters: dict[str, dict[str, str]]) -> list[dict[str, str]]:
    """Return the 角色职责清单 rows.  At least 12 roles."""
    # Pull representative 姓名/归属 from the first priority machine-line
    sample = None
    for k in SELECTED_MACHINE_LINES:
        if k in rosters:
            sample = rosters[k]
            break
    s = sample or {}
    return [
        {
            "role": "主操(白班)",
            "person": _nz(s.get("白班主操", "")) + " 等 · 详见[一线填报层-各机列主操三班倒]",
            "responsibility": "实时记录机列产量/不合格品/首检首件/设备状态, 交接时同步电子+口头",
            "hours": "7:30-15:30",
            "output": "班产记录卡 + 首件检验记录 + 班中产量流水",
            "upstream": "大夜主操(交接) / 生产调度",
            "downstream": "班长 / 统计员",
        },
        {
            "role": "主操(小夜)",
            "person": _nz(s.get("小夜主操", "")) + " 等 · 详见[一线填报层-各机列主操三班倒]",
            "responsibility": "15:30-23:30 班次产量实时填报, 接班核对白班数据, 设备异常报修",
            "hours": "15:30-23:30",
            "output": "班产记录卡 + 异常报修单",
            "upstream": "白班主操",
            "downstream": "大夜主操 / 班长",
        },
        {
            "role": "主操(大夜)",
            "person": _nz(s.get("大夜主操", "")) + " 等 · 详见[一线填报层-各机列主操三班倒]",
            "responsibility": "23:30-次日7:30 班次产量实时填报, 交班前完成夜班汇总",
            "hours": "23:30-07:30",
            "output": "班产记录卡 + 夜班汇总",
            "upstream": "小夜主操",
            "downstream": "白班主操(接班)",
        },
        {
            "role": "一副",
            "person": _nz(s.get("一副", "")) + " 等",
            "responsibility": "协助主操完成工艺执行与过程控制, 主操不在时顶岗",
            "hours": "随班",
            "output": "过程巡检记录",
            "upstream": "主操",
            "downstream": "二副",
        },
        {
            "role": "二副",
            "person": _nz(s.get("二副", "")) + " 等",
            "responsibility": "辅助工位操作·物料准备·成品转运",
            "hours": "随班",
            "output": "物料转运记录",
            "upstream": "一副",
            "downstream": "机修/电工",
        },
        {
            "role": "班长(白)",
            "person": _nz(s.get("班长_白班", "")) + " 等",
            "responsibility": "汇总本车间各机列白班产量, 二次核对并上报车间主任",
            "hours": "7:30-15:30",
            "output": "车间白班班产汇总表",
            "upstream": "主操(白班)",
            "downstream": "统计员 / 副主任",
        },
        {
            "role": "班长(小)",
            "person": _nz(s.get("班长_小夜", "")) + " 等",
            "responsibility": "汇总本车间小夜产量并交接给大夜班长",
            "hours": "15:30-23:30",
            "output": "小夜班产汇总",
            "upstream": "主操(小夜)",
            "downstream": "班长(大) / 统计员",
        },
        {
            "role": "班长(大)",
            "person": _nz(s.get("班长_大夜", "")) + " 等",
            "responsibility": "汇总本车间大夜产量并交接给白班班长",
            "hours": "23:30-07:30",
            "output": "大夜班产汇总",
            "upstream": "班长(小)",
            "downstream": "班长(白) / 统计员",
        },
        {
            "role": "副主任",
            "person": _nz(s.get("副主任_白班", "")) + " 等",
            "responsibility": "审核本车间三班汇总·质疑异常·签字确认",
            "hours": "7:30-10:00 (重点)",
            "output": "车间审核意见",
            "upstream": "班长 / 统计员",
            "downstream": "车间主任",
        },
        {
            "role": "车间主任",
            "person": _nz(s.get("车间主任", "")) + " 等",
            "responsibility": "车间日产终审, 代表车间向分厂/公司汇报",
            "hours": "7:30-10:00 (重点)",
            "output": "车间日产终审报表",
            "upstream": "副主任",
            "downstream": "分厂主任",
        },
        {
            "role": "统计员",
            "person": _nz(s.get("统计员", "")) + " 等",
            "responsibility": "复核班长汇总·标准化报表·上传分厂",
            "hours": "9:20-9:30 (重点)",
            "output": "车间汇总报表(标准格式)",
            "upstream": "班长",
            "downstream": "分厂统计",
        },
        {
            "role": "机修班长",
            "person": _nz(s.get("机修班长", "")) + " 等",
            "responsibility": "机械故障响应·保养计划·备件确认",
            "hours": "随班",
            "output": "机修工单",
            "upstream": "主操异常",
            "downstream": "车间主任",
        },
        {
            "role": "电工班长",
            "person": _nz(s.get("电工班长", "")) + " 等",
            "responsibility": "电气故障响应·用电安全·配电巡检",
            "hours": "随班",
            "output": "电工工单",
            "upstream": "主操异常",
            "downstream": "车间主任",
        },
        {
            "role": "分厂主任",
            "person": "(排班待定)",
            "responsibility": "分厂级日产审核·对公司负责·产量异常处置",
            "hours": "9:30-9:45 (重点)",
            "output": "分厂审核意见单",
            "upstream": "车间主任",
            "downstream": "公司统计员",
        },
        {
            "role": "公司统计员",
            "person": "(排班待定)",
            "responsibility": "汇总各分厂报表·生成全公司日产报表·下发早会",
            "hours": "9:45-9:50 (重点)",
            "output": "公司日产报表",
            "upstream": "分厂主任",
            "downstream": "副总/总经理",
        },
        {
            "role": "副总/总经理",
            "person": "(排班待定)",
            "responsibility": "早会决策·排产调整·异常处置",
            "hours": "9:50-10:00 (重点)",
            "output": "决策指令",
            "upstream": "公司统计员",
            "downstream": "各分厂执行",
        },
    ]


# ----- top-level builders -------------------------------------------------

def _build_common() -> tuple[list[dict[str, Any]], list[dict[str, str]], list[dict[str, str]]]:
    rosters_raw = _load_rosters()
    rosters = _roster_entries(rosters_raw)
    next_id = [1]
    nodes: list[dict[str, Any]] = []
    nodes.extend(_frontline_nodes(rosters, next_id))
    nodes.extend(_workshop_nodes(rosters, next_id))
    nodes.extend(_branch_nodes(rosters, next_id))
    nodes.extend(_company_and_decision_nodes(next_id))
    nodes.extend(_leader_annotation_nodes())
    roles = build_roles(rosters)
    annotations = parse_annotations()
    return nodes, roles, annotations


def build_figure_one() -> dict[str, Any]:
    nodes, roles, annotations = _build_common()
    return {
        "title": TITLE_FIG_ONE,
        "version": VERSION,
        "date": DATE,
        "author": AUTHOR,
        "time_slots": list(TIME_SLOTS),
        "layers": list(LAYERS),
        "nodes": nodes,
        "roles": roles,
        "leader_annotations": annotations,
        "figure": "one",
    }


def build_figure_two() -> dict[str, Any]:
    nodes, roles, annotations = _build_common()
    return {
        "title": TITLE_FIG_TWO,
        "version": VERSION,
        "date": DATE,
        "author": AUTHOR,
        "time_slots": list(TIME_SLOTS),
        "layers": list(LAYERS),
        "nodes": nodes,
        "roles": roles,
        "leader_annotations": annotations,
        "figure": "two",
    }


# ----- CLI ----------------------------------------------------------------

def _main() -> int:
    f1 = build_figure_one()
    f2 = build_figure_two()
    # sanity print
    from collections import Counter
    for fig in (f1, f2):
        by_layer = Counter(n["layer"] for n in fig["nodes"])
        print(
            f"[{fig['figure']}] title={fig['title']!r} nodes={len(fig['nodes'])} "
            f"roles={len(fig['roles'])} annotations={len(fig['leader_annotations'])} "
            f"by_layer={dict(by_layer)}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(_main())
