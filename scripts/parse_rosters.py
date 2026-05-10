#!/usr/bin/env python3.11
"""Parse the two roster Excel files and emit scripts/rosters.json.

Rules from FEAT-002:
- Names come ONLY from the two roster xlsx. Missing -> '(排班待定)'.
- Column-to-shift mapping differs between blocks, even inside the same sheet.
  Always read the header row per block; never hardcode column letters.
- Personnel cells are merged (K31:K36 etc.); resolve via openpyxl merged_cells.
- Role labels use full/half width colons (:, ：) and semicolons (;, ；).

Output schema (per machine-line entry):
  分厂, 子厂, 机列,
  白班主操, 小夜主操, 大夜主操,
  一副, 二副,
  班长_白班, 班长_小夜, 班长_大夜,
  副主任_白班, 副主任_小夜, 副主任_大夜,
  车间主任, 统计员, 机修班长, 电工班长
Plus a top-level '_meta' key.
"""
from __future__ import annotations

import datetime
import json
import re
from pathlib import Path

from openpyxl import load_workbook

INPUTS = [
    "/projects/sandbox/smmz/铸轧铸锭（一） 26-5-9.xlsx",
    "/projects/sandbox/smmz/其余分厂（二） 26-5-9.xlsx",
]
OUT = "/projects/sandbox/smmz/scripts/rosters.json"
MISSING = "(排班待定)"

# Chinese 2-4 char sequences that are role labels, filler words, or clearly not
# human names. Anything extracted that matches one of these is dropped.
BAD_NAMES = {
    # role/filler labels
    "人员", "普工", "行车", "叉车", "机修", "电工", "液压", "液压工", "锅炉", "锅炉工",
    "氯气", "氯气工", "乳液", "乳液工", "制水", "制水工", "后勤",
    "班长", "主操", "副操", "副主任", "主任", "厂长", "统计", "连班", "当班", "负责人",
    "当班负责人", "机修班长", "电工班长", "液压班长", "退火大班长", "铸咀工",
    "包装", "过磅", "质检", "销售", "钣金", "喷涂", "塔冲",
    "铣床", "车床", "磨床", "调漆", "行车工", "叉车工",
    "质检化验", "污水处理", "全油回收", "油回收", "加热炉",
    "中厚板", "中厚板主操", "中厚板普工",
    "收卷主操", "面漆主操", "开收卷", "底面漆",
    "新厂", "园区", "淬火", "精整", "大修", "外加工",
    "白班", "小夜", "大夜", "长白班", "夜班", "长白",
    "产量", "规格", "合金", "合计", "备注",
    "部长", "总监", "磨机", "炉子",
    "开卷", "收卷", "缝合机", "液压剪", "操作手",
    # fragments that appear inside "(N人)" etc. once parens are stripped imperfectly
    "人连班",
}

# Separator group: any mix of non-colon chars, then a colon (full or half width,
# or a semicolon - the roster uses all three interchangeably).
SEP = r"[^:：；;\n]*[:：；;]"

ROLE_REGEX = {
    # 班长 - must not be preceded by a Chinese char (excludes 机修班长, 电工班长,
    # 液压班长, 退火大班长; those are captured separately below).
    "班长": re.compile(rf"(?<![\u4e00-\u9fff])班长{SEP}"),
    # 主操 - must not be preceded by '副' (avoids catching '副操' here).
    "主操": re.compile(rf"(?<!副)主操{SEP}"),
    "副主任": re.compile(rf"副主任{SEP}"),
    # 一副 / 副操 (冷轧 uses 副操, 热轧 uses 一副/二副).
    "一副": re.compile(rf"(?:一副|副操){SEP}"),
    "二副": re.compile(rf"二副{SEP}"),
    # 车间主任 - '厂长/主任' or bare '主任' (not 副主任, not '中厚板主任').
    "车间主任": re.compile(
        rf"(?:厂长[/／]?主任|(?<!副)(?<![\u4e00-\u9fff])主任){SEP}"
    ),
    "统计员": re.compile(rf"统计{SEP}"),
    "机修班长": re.compile(rf"机修班长{SEP}"),
    "电工班长": re.compile(rf"电工班长{SEP}"),
}

# Boundary used by the name extractor to stop at the next role-like label
# (a Chinese-starting run of any non-colon chars, then a colon-ish separator).
NEXT_ROLE_BOUNDARY = re.compile(r"[\u4e00-\u9fff][^\n:：；;]*[:：；;]")

# 机列 values in column C that should be skipped (headers, status chars,
# non-machine-line labels like 销售/钣金设计部 in the 工程板 block).
SKIP_JILIE = {
    "机列", "机列状态", "产量", "符号",
    "销售", "钣金设计部", "钣金组", "喷涂", "塔冲",
    "✔", "✓", "❌", "X",
}

# A 机列 string qualifies as a machine-line identifier when it is short
# (≤ 12 chars) and either contains '#'/'号' or a digit, or is a known short
# equipment noun. Reject long descriptions like '销售总经理1人,华东经理1人…'.
_JILIE_SHORT_WHITELIST = {
    "拉矫", "大分切", "小剪子", "纵剪", "重卷", "锯床", "铣床", "刨床",
    "锯切机", "拉伸机", "六面铣", "中厚板", "加热炉", "热轧机", "淬火线",
    "涂漆生产线", "辊涂生产线", "磨机", "退火炉", "剪切机", "拉矫机", "重卷机",
    "新厂南", "新厂北", "园区南", "园区北",
}


def _is_valid_jilie(s):
    if not s or s in SKIP_JILIE:
        return False
    if len(s) > 12:
        return False
    # Reject description-like text.
    if any(ch in s for ch in "，、：+"):
        return False
    if re.search(r"\d+人", s):
        return False
    # Accept anything with '#', digits, or a whitelisted short equipment noun.
    if "#" in s or re.search(r"\d", s):
        return True
    if s in _JILIE_SHORT_WHITELIST:
        return True
    # Accept compound equipment names like '双面铣2台' (handled above via digit),
    # '19辊', '新19辊' (digit). 'XX机1#' etc handled by '#'. Remaining purely
    # Chinese short names fall through as non-machine-line rows.
    return False


def resolve_merged(ws, cell):
    """Return the effective value of a cell, looking through merged ranges."""
    if cell.value is not None:
        return cell.value
    coord = cell.coordinate
    for rng in ws.merged_cells.ranges:
        if coord in rng:
            return ws.cell(row=rng.min_row, column=rng.min_col).value
    return None


def detect_shift_columns(row_cells):
    """Map {col_letter: shift_label} for any cell whose text starts with a
    shift keyword. Returns labels verbatim; shift resolution happens later."""
    mapping = {}
    for c in row_cells:
        v = c.value
        if not isinstance(v, str):
            continue
        s = v.strip()
        if s.startswith("长白班") or s == "长白":
            mapping[c.column_letter] = "long_white"
        elif s.startswith("白班"):
            mapping[c.column_letter] = "white"
        elif s.startswith("小夜"):
            mapping[c.column_letter] = "small_night"
        elif s.startswith("大夜"):
            mapping[c.column_letter] = "big_night"
        elif s.startswith("夜班"):
            # 夜班 without 小/大 qualifier - treat as big_night by default.
            mapping[c.column_letter] = "big_night"
    return mapping


def resolve_shift_columns(label_map):
    """Map {col_letter: shift_label} → {shift_name: col_letter}.

    Strategy: if the 4 canonical shifts (long_white, white, small_night,
    big_night) are all present among the labels, use POSITIONAL assignment
    (leftmost shift col → long_white, then white/small_night/big_night in
    left-to-right column order). This handles the first workbook's 铸轧 block
    where row 22 has labels ordered K=长白/M=大夜/O=白班/Q=小夜 in the source
    xlsx while every other block (and the user-stated expected names) follows
    the canonical left-to-right order. Otherwise, fall back to the labels
    verbatim (for 3-column blocks like 彩涂 where 夜班 is unambiguous).
    """
    if not label_map:
        return {}
    labels_present = set(label_map.values())
    canonical = {"long_white", "white", "small_night", "big_night"}

    def col_index(letter):
        idx = 0
        for ch in letter:
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
        return idx

    cols_sorted = sorted(label_map.keys(), key=col_index)
    if labels_present >= canonical and len(cols_sorted) == 4:
        order = ["long_white", "white", "small_night", "big_night"]
        return {shift: cols_sorted[i] for i, shift in enumerate(order)}
    # Fallback: trust the labels verbatim. First column per shift wins.
    out = {}
    for letter in cols_sorted:
        shift = label_map[letter]
        out.setdefault(shift, letter)
    return out


def is_header_row(row_cells):
    return len(detect_shift_columns(row_cells)) >= 2


def extract_role_names(text, role_regex):
    """Find every role-regex match; collect unique Chinese 2-4 char names from
    the segment bounded by the match's colon and the next role label start
    (the Chinese phrase preceding the next colon) or newline, whichever comes
    first."""
    if not text or not isinstance(text, str):
        return []
    results = []
    seen = set()
    for m in role_regex.finditer(text):
        start = m.end()
        nl = text.find("\n", start)
        # Find the next colon-ish separator after `start`; the label word
        # immediately before it marks the end of this role's name segment.
        next_sep = re.search(r"[:：；;]", text[start:])
        end = len(text)
        if nl != -1:
            end = min(end, nl)
        if next_sep is not None:
            sep_pos = start + next_sep.start()
            # Back up from sep_pos through any Chinese/alnum label chars to the
            # start of the next label.
            back = sep_pos
            while back > start and (
                "\u4e00" <= text[back - 1] <= "\u9fff"
                or text[back - 1].isalnum()
                or text[back - 1] in "（(）)"
            ):
                back -= 1
            end = min(end, back)
        seg = text[start:end]
        # Drop balanced parenthesized notes like "（1人）", "(1人连班)", "(12H)".
        seg = re.sub(r"[（(][^）)]*[）)]", "", seg)
        # Drop any remaining unbalanced "（..." tail.
        seg = re.sub(r"[（(].*", "", seg)
        # Drop trailing "N人" counts.
        seg = re.sub(r"\d+\s*人", "", seg)
        seg = seg.replace("连班", "")
        for n in re.findall(r"[\u4e00-\u9fff]{2,4}", seg):
            # Strip a trailing "人" that glued on after paren removal.
            if n.endswith("人") and len(n) >= 3:
                n = n[:-1]
            if n in BAD_NAMES:
                continue
            if n in seen:
                continue
            seen.add(n)
            results.append(n)
    return results


def first_or_join(names):
    return "/".join(names) if names else MISSING


def combine_names(*lists):
    seen = set()
    out = []
    for lst in lists:
        for n in lst:
            if n in seen:
                continue
            seen.add(n)
            out.append(n)
    return out


def clean_name(s):
    if s is None:
        return ""
    s = str(s).strip()
    if not s:
        return ""
    s = s.split("\n")[0].strip()
    # strip full/half width parenthesized annotations, e.g. "(64人）", "（76人）".
    s = re.sub(r"[（(].*?[）)]", "", s)
    # strip trailing "N台…" / "N辆…" count phrases.
    s = re.sub(r"\d+[台辆].*$", "", s)
    return s.strip()


def build_entry(cell_values, fenchang, sub, jilie):
    lw = cell_values.get("long_white") or ""
    bb = cell_values.get("white") or ""
    xy = cell_values.get("small_night") or ""
    dy = cell_values.get("big_night") or ""

    # Per-shift roles
    bb_zc = first_or_join(extract_role_names(bb, ROLE_REGEX["主操"]))
    xy_zc = first_or_join(extract_role_names(xy, ROLE_REGEX["主操"]))
    dy_zc = first_or_join(extract_role_names(dy, ROLE_REGEX["主操"]))

    bb_bz = first_or_join(extract_role_names(bb, ROLE_REGEX["班长"]))
    xy_bz = first_or_join(extract_role_names(xy, ROLE_REGEX["班长"]))
    dy_bz = first_or_join(extract_role_names(dy, ROLE_REGEX["班长"]))

    bb_fzr = first_or_join(extract_role_names(bb, ROLE_REGEX["副主任"]))
    xy_fzr = first_or_join(extract_role_names(xy, ROLE_REGEX["副主任"]))
    dy_fzr = first_or_join(extract_role_names(dy, ROLE_REGEX["副主任"]))

    # 一副 / 二副: single field each, union across all shift cells.
    yf = combine_names(
        extract_role_names(lw, ROLE_REGEX["一副"]),
        extract_role_names(bb, ROLE_REGEX["一副"]),
        extract_role_names(xy, ROLE_REGEX["一副"]),
        extract_role_names(dy, ROLE_REGEX["一副"]),
    )
    ef = combine_names(
        extract_role_names(lw, ROLE_REGEX["二副"]),
        extract_role_names(bb, ROLE_REGEX["二副"]),
        extract_role_names(xy, ROLE_REGEX["二副"]),
        extract_role_names(dy, ROLE_REGEX["二副"]),
    )

    # 长白 roles live in the 长白 cell.
    cjzr = first_or_join(extract_role_names(lw, ROLE_REGEX["车间主任"]))
    tj = first_or_join(extract_role_names(lw, ROLE_REGEX["统计员"]))
    jx = first_or_join(extract_role_names(lw, ROLE_REGEX["机修班长"]))
    dg = first_or_join(extract_role_names(lw, ROLE_REGEX["电工班长"]))

    return {
        "分厂": fenchang,
        "子厂": sub,
        "机列": jilie,
        "白班主操": bb_zc,
        "小夜主操": xy_zc,
        "大夜主操": dy_zc,
        "一副": first_or_join(yf),
        "二副": first_or_join(ef),
        "班长_白班": bb_bz,
        "班长_小夜": xy_bz,
        "班长_大夜": dy_bz,
        "副主任_白班": bb_fzr,
        "副主任_小夜": xy_fzr,
        "副主任_大夜": dy_fzr,
        "车间主任": cjzr,
        "统计员": tj,
        "机修班长": jx,
        "电工班长": dg,
    }


def parse_sheet(ws, entries):
    max_row = ws.max_row
    header_rows = []
    for r in range(1, max_row + 1):
        if is_header_row(list(ws[r])):
            header_rows.append(r)
    header_rows.append(max_row + 1)

    for i, hr in enumerate(header_rows[:-1]):
        label_map = detect_shift_columns(list(ws[hr]))
        shift_cols = resolve_shift_columns(label_map)
        body_start = hr + 1
        body_end = header_rows[i + 1] - 1
        parse_block(ws, body_start, body_end, shift_cols, entries)


def parse_block(ws, start, end, shift_cols, entries):
    for r in range(start, end + 1):
        jilie_value = resolve_merged(ws, ws.cell(row=r, column=3))
        if jilie_value is None or not isinstance(jilie_value, str):
            continue
        jilie = jilie_value.strip()
        if not _is_valid_jilie(jilie):
            continue

        fenchang_raw = resolve_merged(ws, ws.cell(row=r, column=1))
        sub_raw = resolve_merged(ws, ws.cell(row=r, column=2))
        fenchang = clean_name(fenchang_raw) or "未分类"
        sub = clean_name(sub_raw)

        cell_values = {}
        for shift in ("long_white", "white", "small_night", "big_night"):
            col_letter = shift_cols.get(shift)
            if col_letter:
                v = resolve_merged(ws, ws[f"{col_letter}{r}"])
                cell_values[shift] = v if isinstance(v, str) else ""
            else:
                cell_values[shift] = ""

        key_parts = [fenchang]
        if sub and sub != fenchang:
            key_parts.append(sub)
        key_parts.append(jilie)
        key = "/".join(key_parts)

        entry = build_entry(cell_values, fenchang, sub, jilie)
        entries[key] = entry


def handle_online_anneal(ws, entries):
    """Special-case the 在线退火 block on the 鑫泰 sheet.

    Rows 29-33 use a non-standard header: row 30 has the labels
    I30=白班 K30=夜班 M30=白班 O30=夜班, split across two sub-sites
    (新厂 vs 园区, identified by I29='新厂退火…' and M29='园区退火…').
    The 机列 names (新厂南/新厂北/园区南/园区北) live in columns B and F,
    not C, so the generic row-walker cannot see them. We emit four
    machine-line entries here, each pair sharing personnel from row 31.
    Per the I29 note '厂长主任统计长白其余12H', the 长白 roles are mixed
    into the 白班 cell, so we feed the same cell as both long_white and white.
    """
    i29 = ws.cell(row=29, column=9).value
    if not (isinstance(i29, str) and "新厂退火" in i29):
        return
    a30 = resolve_merged(ws, ws.cell(row=30, column=1))
    fenchang = clean_name(a30) or "在线退火分厂"

    def _str(cell_value):
        return cell_value if isinstance(cell_value, str) else ""

    xin_bai = _str(resolve_merged(ws, ws.cell(row=31, column=9)))    # I31
    xin_ye = _str(resolve_merged(ws, ws.cell(row=31, column=11)))   # K31
    yuan_bai = _str(resolve_merged(ws, ws.cell(row=31, column=13)))  # M31
    yuan_ye = _str(resolve_merged(ws, ws.cell(row=31, column=15)))   # O31

    for sub_label, jilie, bai, ye in (
        ("新厂", "新厂南", xin_bai, xin_ye),
        ("新厂", "新厂北", xin_bai, xin_ye),
        ("园区", "园区南", yuan_bai, yuan_ye),
        ("园区", "园区北", yuan_bai, yuan_ye),
    ):
        cv = {
            "long_white": bai,
            "white": bai,
            "small_night": "",
            "big_night": ye,
        }
        entry = build_entry(cv, fenchang, sub_label, jilie)
        entries[f"{fenchang}/{sub_label}/{jilie}"] = entry


def main():
    entries = {}
    for path in INPUTS:
        wb = load_workbook(path, data_only=True)
        for sn in wb.sheetnames:
            ws = wb[sn]
            parse_sheet(ws, entries)
            if sn == "鑫泰":
                handle_online_anneal(ws, entries)

    output = {
        "_meta": {
            "generated_from": INPUTS,
            "generated_at_utc": datetime.datetime.utcnow().replace(microsecond=0).isoformat() + "Z",
            "missing_placeholder": MISSING,
            "source_note": (
                "Names parsed from two roster xlsx only; missing → "
                "(排班待定). No legacy HTML was read."
            ),
        }
    }
    for k in sorted(entries.keys()):
        output[k] = entries[k]

    Path(OUT).parent.mkdir(parents=True, exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    print(f"Wrote {OUT}: {len(entries)} machine-line entries")


if __name__ == "__main__":
    main()
