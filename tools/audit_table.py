#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""审校表的写、拼、验。

三个入口：

    build_table(rows, out, ...)     把 jsonl/dict 行写成带局部标红的 xlsx
    merge_tables(inputs, out, ...)  把各单元的 xlsx 拼成一张总表（只重编序号，保红字）
    verify_table(path, ...)         按验收项检查一份 xlsx，输出可直接写进质检退回.jsonl 的问题清单

命令行：
    python audit_table.py verify  结果.xlsx [--block 块文件.md] [--start P000001-S01 --end P000120-S04]
                                  [--chunk-index 3 --chunk-total 20]
    python audit_table.py merge   输出.xlsx 单元1.xlsx 单元2.xlsx ...
    python audit_table.py demo    输出.xlsx        # 生成一份虚构样例，用于确认环境可用

依赖：openpyxl >= 3.1（单元格内富文本需要 CellRichText，3.0 没有）。
"""

from __future__ import annotations

import argparse
import difflib
import json
import os
import re
import sys
from typing import Iterable, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Color, Font, PatternFill
from openpyxl.utils import get_column_letter

RED = "FFFF0000"
FONT_NAME = "宋体"
MAX_RED_RATIO = 0.6          # 一格红字超过这个比例就收缩到改动核心
MERGE_GAP = 2                # 相隔不超过这么多字的两处差异合成一段

MAIN = "审校总表"
DOUBT = "疑点"
LOG = "审读记录"
MERGE_LOG = "拼合记录"
VERDICT = "终校结论"
EVIDENCE = "核验依据"
STYLE_SHEET = "体例与排序"

HEADERS = {
    MAIN: ["序号", "位置标记", "错误原文", "修正后的原文", "解释说明"],
    DOUBT: ["序号", "位置标记", "原句", "疑点是什么", "已查到的情况", "倾向的改法", "为什么不能直接改"],
    LOG: ["块序号", "总块数", "块名", "段序号", "区段", "起始编号", "结束编号", "字数", "初读问题数", "复读新增问题数"],
    MERGE_LOG: ["文件名", "块序号", MAIN + "行数", "红字单元格数", DOUBT + "条数"],
    EVIDENCE: ["证据编号", "实体编号", "来源机构", "页面标题或附件名", "链接或截图路径", "访问日期",
               "直接显示的字段", "证据等级", "版本匹配说明"],
}

WIDTHS = {
    MAIN: [8, 20, 50, 50, 60],
    DOUBT: [6, 20, 50, 40, 40, 40, 40],
    LOG: [8, 8, 24, 8, 10, 16, 16, 10, 12, 14],
    EVIDENCE: [14, 12, 20, 40, 40, 12, 50, 10, 30],
}

PLACEHOLDERS = ("核实后", "待核", "建议核对", "请人工复核", "据实修改", "核实准确", "待定")
REVIEW_MARKERS = ("不宜", "不能", "不足以", "并不支持", "并非")

ID_RE = re.compile(r"^[A-Z]{1,6}\d{6}(-S\d{2})?$")
RANGE_RE = re.compile(r"[～~—,，、;；]|至|到")
MARKUP_RE = re.compile(r"\[[A-Z]{1,6}\d{6}(?:-S\d{2})?\]|<!--.*?-->|\*\*|__|`+|~~")


# ---------------------------------------------------------------- 文本处理

def strip_markup(text: str) -> str:
    """去掉稳定编号、注释标记与 Markdown 痕迹，用于比对。"""
    return MARKUP_RE.sub("", text or "")


def normalize(text: str) -> str:
    """比对用的归一化：去编号、去竖线斜杠、去空白。"""
    t = strip_markup(text)
    t = re.sub(r"[|｜/／\\]", "", t)
    t = re.sub(r"\s+", "", t)
    return t


def tidy(text: str) -> str:
    """写入单元格前的格式整理：只清排版痕迹，不改字。"""
    t = strip_markup(text)
    t = t.replace("\u200b", "").replace("\u00a0", " ").replace("\t", " ")
    t = re.sub(r"\r\n?", "\n", t)
    t = re.sub(r"\n+", " ", t)
    t = re.sub(r"[ ]{2,}", " ", t)
    # 中文之间、中文与标点之间的空格去掉
    t = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff\u3000-\u303f])", "", t)
    t = re.sub(r"(?<=[\u3000-\u303f])\s+|\s+(?=[\u3000-\u303f])", "", t)
    t = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=\d)|(?<=\d)\s+(?=[\u4e00-\u9fff])", "", t)
    return t.strip()


def diff_ranges(a: str, b: str) -> tuple[list[tuple[int, int]], list[tuple[int, int]]]:
    """逐字比对，返回 (a 要标红的区间, b 要标红的区间)。

    优先用最小编辑距的 DP（短文本），得到的标记更贴近「真正改了哪几个字」：
    能用一个字删除说清楚的地方，不会把整段判成替换。
    """
    ra: list[tuple[int, int]] = []
    rb: list[tuple[int, int]] = []
    for tag, i1, i2, j1, j2 in _edit_ops(a, b):
        if tag == "equal":
            continue
        if tag == "delete":                      # a 有 b 没有：b 标删除点前 1 字
            ra.append((i1, i2))
            rb.append((max(0, j1 - 1), j1))
        elif tag == "insert":                    # b 有 a 没有：a 标增补点前 1 字
            rb.append((j1, j2))
            ra.append((max(0, i1 - 1), i1))
        else:                                    # replace
            ra.append((i1, i2))
            rb.append((j1, j2))
    ra = [_expand_run(a, r) for r in ra]
    rb = [_expand_run(b, r) for r in rb]
    return _merge(ra, MERGE_GAP), _merge(rb, MERGE_GAP)


def _edit_ops(a: str, b: str) -> list[tuple[str, int, int, int, int]]:
    """最小编辑脚本。短文本用 LCS DP，长文本回退到 SequenceMatcher。"""
    if not a or not b or len(a) * len(b) > 250_000:
        return list(difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes())
    n, m = len(a), len(b)
    dp = [[0] * (m + 1) for _ in range(n + 1)]
    for i in range(n - 1, -1, -1):
        row, below = dp[i], dp[i + 1]
        for j in range(m - 1, -1, -1):
            row[j] = below[j + 1] + 1 if a[i] == b[j] else max(below[j], row[j + 1])
    ops: list[tuple[str, int, int, int, int]] = []
    i = j = 0
    while i < n and j < m:
        if a[i] == b[j]:
            si, sj = i, j
            while i < n and j < m and a[i] == b[j]:
                i += 1
                j += 1
            ops.append(("equal", si, i, sj, j))
        elif dp[i + 1][j] >= dp[i][j + 1]:       # 删 a[i]
            ops.append(("delete", i, i + 1, j, j))
            i += 1
        else:                                    # 插 b[j]
            ops.append(("insert", i, i, j, j + 1))
            j += 1
    if i < n:
        ops.append(("delete", i, n, j, j))
    if j < m:
        ops.append(("insert", i, i, j, m))
    # 相邻的删+插合并成一个 replace，避免同一处改动被拆成两半
    out: list[tuple[str, int, int, int, int]] = []
    k = 0
    while k < len(ops):
        tag, i1, i2, j1, j2 = ops[k]
        if k + 1 < len(ops) and {tag, ops[k + 1][0]} == {"delete", "insert"}:
            tag2, i3, i4, j3, j4 = ops[k + 1]
            out.append(("replace", min(i1, i3), max(i2, i4), min(j1, j3), max(j2, j4)))
            k += 2
        else:
            out.append(ops[k])
            k += 1
    return out


def _expand_run(text: str, run: tuple[int, int]) -> tuple[int, int]:
    """外文单词整词标红、数字整串标红。"""
    s, e = run
    s = max(0, min(s, len(text)))
    e = max(s, min(e, len(text)))
    if s == e:
        return (s, e)
    while s < e and text[s].isspace():        # 不要只标空白
        s += 1
    while e > s and text[e - 1].isspace():
        e -= 1
    if s == e:
        return (s, e)
    seg = text[s:e]
    if re.fullmatch(r"[A-Za-z'\-]+", seg):
        while s > 0 and re.match(r"[A-Za-z'\-]", text[s - 1]):
            s -= 1
        while e < len(text) and re.match(r"[A-Za-z'\-]", text[e]):
            e += 1
    elif re.fullmatch(r"[\d.,%\-]+", seg):
        while s > 0 and re.match(r"[\d.,%\-]", text[s - 1]):
            s -= 1
        while e < len(text) and re.match(r"[\d.,%\-]", text[e]):
            e += 1
    return (s, e)


def _merge(ranges: list[tuple[int, int]], gap: int) -> list[tuple[int, int]]:
    if not ranges:
        return []
    ranges = sorted(r for r in ranges if r[1] > r[0])
    if not ranges:
        return []
    out = [list(ranges[0])]
    for s, e in ranges[1:]:
        if s - out[-1][1] <= gap:
            out[-1][1] = max(out[-1][1], e)
        else:
            out.append([s, e])
    return [(s, e) for s, e in out]


def _shrink(ranges: list[tuple[int, int]], length: int) -> list[tuple[int, int]]:
    """红字比例过高时只留最长的一段，避免整句标红。"""
    if not length:
        return ranges
    if sum(e - s for s, e in ranges) / length <= MAX_RED_RATIO:
        return ranges
    longest = max(ranges, key=lambda r: r[1] - r[0])
    return [longest]


def rich(text: str, ranges: Sequence[tuple[int, int]]):
    """把文本与标红区间拼成 CellRichText；区间为空时返回纯字符串。"""
    text = text or ""
    ranges = _shrink([(max(0, s), min(len(text), e)) for s, e in ranges], len(text))
    if not ranges:
        return text
    parts = []
    cursor = 0
    for s, e in ranges:
        if s > cursor:
            parts.append(text[cursor:s])
        parts.append(TextBlock(InlineFont(color=Color(rgb=RED), rFont=FONT_NAME), text[s:e]))
        cursor = e
    if cursor < len(text):
        parts.append(text[cursor:])
    return CellRichText(parts)


def has_red(value) -> bool:
    """单元格里是否有红字。"""
    if isinstance(value, CellRichText):
        for block in value:
            if isinstance(block, TextBlock):
                color = getattr(block.font, "color", None)
                rgb = getattr(color, "rgb", None) if color is not None else None
                if isinstance(rgb, str) and rgb.upper().endswith("FF0000"):
                    return True
    return False


def plain(value) -> str:
    """取单元格文本（富文本取纯文本）。"""
    if value is None:
        return ""
    if isinstance(value, CellRichText):
        return "".join(b.text if isinstance(b, TextBlock) else str(b) for b in value)
    return str(value)


# ---------------------------------------------------------------- 写入

def _style_sheet(ws, header: Sequence[str], widths: Sequence[int] | None = None,
                 freeze: bool = True, autofilter: bool = True) -> None:
    ws.append(list(header))
    bold = Font(name=FONT_NAME, sz=10, bold=True)
    fill = PatternFill("solid", fgColor="FFF2F2F2")
    for idx, _ in enumerate(header, start=1):
        cell = ws.cell(row=1, column=idx)
        cell.font = bold
        cell.fill = fill
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    if widths:
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
    if freeze:
        ws.freeze_panes = "A2"
    if autofilter and ws.max_column:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}1"


def _body_style(ws, ncols: int) -> None:
    font = Font(name=FONT_NAME, sz=10)
    for row in ws.iter_rows(min_row=2, max_col=ncols):
        for cell in row:
            cell.font = font
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def build_table(rows: Iterable[dict], out: str,
                doubts: Iterable[dict] = (), records: Iterable[dict] = (),
                extra_sheets: dict | None = None,
                block_name: str = "") -> str:
    """写出一份单元审校表。

    rows      主表行：{"位置标记","错误原文","修正后的原文","解释说明"}
    doubts    疑点行：{"位置标记","原句","疑点是什么","已查到的情况","倾向的改法","为什么不能直接改"}
    records   审读记录行：{"块序号","总块数","块名","段序号","区段","起始编号","结束编号","字数",
                          "初读问题数","复读新增问题数"}
    """
    wb = Workbook()
    ws = wb.active
    ws.title = MAIN
    _style_sheet(ws, HEADERS[MAIN], WIDTHS[MAIN])

    seq = 0
    for row in rows:
        src = tidy(row.get("错误原文", ""))
        dst = tidy(row.get("修正后的原文", ""))
        seq += 1
        if src.strip() == "无" or dst.strip() == "无":
            ws.append([seq, row.get("位置标记", ""), src, dst, tidy(row.get("解释说明", ""))])
            continue
        ra, rb = diff_ranges(src, dst)
        ws.append([seq, row.get("位置标记", ""),
                   rich(src, ra), rich(dst, rb), tidy(row.get("解释说明", ""))])
    _body_style(ws, 5)

    wd = wb.create_sheet(DOUBT)
    _style_sheet(wd, HEADERS[DOUBT], WIDTHS[DOUBT])
    for i, d in enumerate(doubts, start=1):
        wd.append([i, d.get("位置标记", ""), tidy(d.get("原句", "")), tidy(d.get("疑点是什么", "")),
                   tidy(d.get("已查到的情况", "")), tidy(d.get("倾向的改法", "")),
                   tidy(d.get("为什么不能直接改", ""))])
    _body_style(wd, 7)

    wl = wb.create_sheet(LOG)
    _style_sheet(wl, HEADERS[LOG], WIDTHS[LOG])
    for r in records:
        wl.append([r.get(h, "") for h in HEADERS[LOG]])
    _body_style(wl, len(HEADERS[LOG]))

    for name, (header, data, widths) in (extra_sheets or {}).items():
        sx = wb.create_sheet(name)
        _style_sheet(sx, header, widths)
        for item in data:
            sx.append([item.get(h, "") for h in header])
        _body_style(sx, len(header))

    wb.properties.title = block_name or os.path.basename(out)
    wb.save(out)
    return out


def merge_tables(inputs: Sequence[str], out: str, merge_log: list[dict] | None = None) -> str:
    """按顺序拼合单元表；只重编序号，其余逐格照抄（红字原样保留）。"""
    src_wb = [load_workbook(p, rich_text=True) for p in inputs]
    for p, wb in zip(inputs, src_wb):
        for need in (MAIN, DOUBT, LOG):
            if need not in wb.sheetnames:
                raise ValueError(f"{p} 缺工作表：{need}")

    wb = Workbook()
    ws = wb.active
    ws.title = MAIN
    _style_sheet(ws, HEADERS[MAIN], WIDTHS[MAIN])

    counters = {MAIN: 0, DOUBT: 0}
    log_rows: list[list] = []
    per_file: list[dict] = []

    for path, book in zip(inputs, src_wb):
        sh = book[MAIN]
        red_cells = 0
        rows_added = 0
        for row in sh.iter_rows(min_row=2, values_only=True):
            if row is None or all(v in (None, "") for v in row):
                continue
            values = list(row[:5]) + [None] * (5 - len(row[:5]))
            counters[MAIN] += 1
            red_cells += int(has_red(values[2])) + int(has_red(values[3]))
            ws.append([counters[MAIN]] + values[1:5])
            rows_added += 1
        per_file.append({"文件名": os.path.basename(path), "块序号": _chunk_index(book),
                         MAIN + "行数": rows_added, "红字单元格数": red_cells,
                         DOUBT + "条数": max(0, book[DOUBT].max_row - 1)})
        log_rows.extend(_iter_rows(book[LOG]))
    _body_style(ws, 5)

    wd = wb.create_sheet(DOUBT)
    _style_sheet(wd, HEADERS[DOUBT], WIDTHS[DOUBT])
    for book in src_wb:
        for row in book[DOUBT].iter_rows(min_row=2, values_only=True):
            if row is None or all(v in (None, "") for v in row):
                continue
            counters[DOUBT] += 1
            wd.append([counters[DOUBT]] + list(row[1:7]))
    _body_style(wd, 7)

    wl = wb.create_sheet(LOG)
    _style_sheet(wl, HEADERS[LOG], WIDTHS[LOG])
    for row in log_rows:
        wl.append(row)
    _body_style(wl, len(HEADERS[LOG]))

    wm = wb.create_sheet(MERGE_LOG)
    _style_sheet(wm, HEADERS[MERGE_LOG], [30, 10, 14, 14, 12])
    total_red = sum(p["红字单元格数"] for p in per_file)
    for item in per_file:
        wm.append([item[h] for h in HEADERS[MERGE_LOG]])
    wm.append(["合计：%s" % os.path.basename(out), "", counters[MAIN], total_red, counters[DOUBT]])
    _body_style(wm, len(HEADERS[MERGE_LOG]))

    wb.save(out)
    if merge_log is not None:
        merge_log.extend(per_file)
    return out


def _iter_rows(ws) -> list[list]:
    out = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or all(v in (None, "") for v in row):
            continue
        out.append([plain(v) for v in row])
    return out


def _chunk_index(book) -> int | str:
    ws = book[LOG]
    for row in ws.iter_rows(min_row=2, max_row=2, values_only=True):
        if row and row[0] not in (None, ""):
            return row[0]
    return ""


# ---------------------------------------------------------------- 验收

def verify_table(path: str, block_text: str = "", start_id: str = "", end_id: str = "",
                 chunk_index=None, chunk_total=None, allow_none_row: bool = True) -> dict:
    """按验收项检查一份单元表。返回 {"ok":bool, "problems":[...], "stats":{...}}。

    problems 的字段与质检退回.jsonl 对齐，可以直接落盘。
    """
    problems: list[dict] = []
    unit = os.path.basename(path)

    def bad(row_no, pos, reason, record=None):
        problems.append({"来源文件": unit, "单元": "", "行号": row_no, "位置标记": pos or "",
                         "完整原记录": record or {}, "退回原因": reason})

    if not os.path.exists(path):
        bad("", "", "结果文件不存在")
        return {"ok": False, "problems": problems, "stats": {}}
    try:
        wb = load_workbook(path, rich_text=True)
    except Exception as exc:                                  # noqa: BLE001
        bad("", "", f"文件打不开：{exc}")
        return {"ok": False, "problems": problems, "stats": {}}

    for need in (MAIN, DOUBT, LOG):
        if need not in wb.sheetnames:
            bad("", "", f"缺工作表：{need}")
    if problems:
        return {"ok": False, "problems": problems, "stats": {}}

    ws = wb[MAIN]
    header = [plain(c.value).strip() for c in ws[1]]
    if header[:5] != HEADERS[MAIN]:
        bad(1, "", f"「{MAIN}」表头不对：{header[:5]}")

    block_norm = normalize(block_text) if block_text else ""
    none_rows = 0
    data_rows = 0
    for idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        values = [c.value for c in row]
        if all(plain(v).strip() == "" for v in values):
            continue
        pos = plain(values[1]).strip()
        src = plain(values[2]).strip()
        dst = plain(values[3]).strip()
        record = {"序号": plain(values[0]), "位置标记": pos, "错误原文": src,
                  "修正后的原文": dst, "解释说明": plain(values[4])}
        if src == "无" or dst == "无":
            none_rows += 1
            data_rows += 1
            continue
        data_rows += 1
        if not pos:
            bad(idx, pos, "位置标记为空", record)
        elif RANGE_RE.search(pos) or not ID_RE.match(pos):
            bad(idx, pos, "位置标记不止一个编号或是范围", record)
        elif start_id and end_id and not _in_range(pos, start_id, end_id):
            bad(idx, pos, f"位置标记越出本块范围 {start_id}～{end_id}", record)
        if not src:
            bad(idx, pos, "错误原文为空", record)
        elif block_norm and normalize(src) not in block_norm:
            bad(idx, pos, "错误原文在块文件里对不上", record)
        if not dst:
            bad(idx, pos, "修正后的原文为空", record)
        elif dst == src:
            bad(idx, pos, "修正后的原文与错误原文相同", record)
        hit = [w for w in PLACEHOLDERS if w in dst]
        if hit:
            bad(idx, pos, f"修正列含占位字样：{'、'.join(hit)}", record)
        if not has_red(values[2]) and not has_red(values[3]):
            bad(idx, pos, "两列都没有红字", record)
        extra = [w for w in REVIEW_MARKERS if w in dst and w not in src]
        if extra:
            bad(idx, pos, f"修正列出现评论式说法且原文没有：{'、'.join(extra)}（请对照母本确认）", record)

    if none_rows and data_rows > 1:
        bad("", "", "「无」行只能单独出现，不能与问题行并存")

    # 审读记录
    wl = wb[LOG]
    log_rows = [r for r in wl.iter_rows(min_row=2, values_only=True)
                if r and any(v not in (None, "") for v in r)]
    if not log_rows:
        bad("", "", "「审读记录」为空")
    else:
        first, last = log_rows[0], log_rows[-1]
        if chunk_index is not None and str(first[0]) != str(chunk_index):
            bad("", "", f"审读记录块序号 {first[0]} 与 YAML 的 {chunk_index} 不一致")
        if chunk_total is not None and str(first[1]) != str(chunk_total):
            bad("", "", f"审读记录总块数 {first[1]} 与 YAML 的 {chunk_total} 不一致")
        if start_id and str(first[5]).strip() != start_id:
            bad("", "", f"审读记录首段起始编号 {first[5]} 不是 canonical_start_id {start_id}")
        if end_id and str(last[6]).strip() != end_id:
            bad("", "", f"审读记录末段结束编号 {last[6]} 不是 canonical_end_id {end_id}")
        counted = sum(int(r[8] or 0) + int(r[9] or 0) for r in log_rows)
        if none_rows == 0 and counted != data_rows:
            bad("", "", f"审读记录问题数合计 {counted} 与主表条数 {data_rows} 不一致")

    # 疑点
    wd = wb[DOUBT]
    doubt_rows = [r for r in wd.iter_rows(min_row=2, values_only=True)
                  if r and any(v not in (None, "") for v in r)]
    for idx, row in enumerate(doubt_rows, start=2):
        pos = plain(row[1]).strip()
        if not pos:
            bad(idx, pos, "疑点行位置标记为空")
        elif RANGE_RE.search(pos) or not ID_RE.match(pos):
            bad(idx, pos, "疑点位置标记不止一个编号或是范围")
        if not plain(row[6]).strip():
            bad(idx, pos, "疑点行「为什么不能直接改」为空")
    if len(doubt_rows) > 3:
        bad("", "", f"疑点 {len(doubt_rows)} 条，超过 3 条（未复查前应退回一次）")

    stats = {"主表行数": data_rows, "无行数": none_rows, "疑点数": len(doubt_rows),
             "红字单元格数": sum(int(has_red(c.value)) for r in ws.iter_rows(min_row=2) for c in (r[2], r[3])),
             "审读记录行数": len(log_rows)}
    stats_ok = allow_none_row or none_rows == 0
    return {"ok": not problems and stats_ok, "problems": problems, "stats": stats}


def _in_range(pos: str, start_id: str, end_id: str) -> bool:
    """判断位置标记是否落在 [start_id, end_id] 内。

    只有同一序列才用区间比。表格 T、公式 F、图 IMG、代码 CODE、注释 N、书目 REF
    是独立的编号序列，每条都归属某个块，不与正文区间比大小。
    """
    side = {"H", "P", "S", "N", "T", "F", "IMG", "CODE", "REF"}

    def split(p):
        m = re.match(r"^([A-Z]{1,6})(\d{6})(?:-S(\d{2}))?$", p.strip())
        return (m.group(1), int(m.group(2)), int(m.group(3) or 0)) if m else None

    a, b, c = split(pos), split(start_id), split(end_id)
    if not (a and b and c):
        return True                       # 解析不了就不拦，交给人工看
    if a[0] != b[0] or a[0] != c[0]:
        return a[0] in side
    return b[1] <= a[1] <= c[1]


# ---------------------------------------------------------------- 命令行

def _read_jsonl(path: str) -> list[dict]:
    """读 JSONL 或 JSON 数组；空行跳过。"""
    if not path:
        return []
    with open(path, encoding="utf-8-sig") as fh:
        text = fh.read().strip()
    if not text:
        return []
    if text[0] == "[":
        data = json.loads(text)
        return [d for d in data if isinstance(d, dict)]
    out = []
    for line in text.splitlines():
        line = line.strip().rstrip(",")
        if line:
            out.append(json.loads(line))
    return out


def build_from_files(rows_path: str, out: str, doubts_path: str = "",
                     records_path: str = "", block_name: str = "") -> str:
    """把审校端给出的 JSONL 记录写成一份格式统一的单元表。"""
    rows = _read_jsonl(rows_path)
    if not rows:
        raise ValueError(f"主表行是空的：{rows_path}")
    return build_table(rows, out, doubts=_read_jsonl(doubts_path),
                       records=_read_jsonl(records_path), block_name=block_name)


def _demo(out: str) -> str:
    """生成一份内容全虚构的样例表，用来确认环境与红字效果。"""
    rows = [
        {"位置标记": "P000012-S03", "错误原文": "这一时期的译介活动**的的**确形成了规模。",
         "修正后的原文": "这一时期的译介活动**的**确形成了规模。",
         "解释说明": "「的的」为无意义重复字，删去一个。"},
        {"位置标记": "P000014-S01", "错误原文": "该书于 18579 年由长华印书馆刊行。",
         "修正后的原文": "该书于 1857 年由长华印书馆刊行。",
         "解释说明": "「18579」多出数字 9，据该书版权页应为 1857 年。"},
        {"位置标记": "P000018-S05", "错误原文": "Miler, John. *Early Essays*. London: Longman, 1902.",
         "修正后的原文": "Miller, John. *Early Essays*. London: Longman, 1902.",
         "解释说明": "英文人名误拼，「Miler」应为「Miller」。",
        },
        {"位置标记": "T000004", "错误原文": "1921 | 《海客杂记》 | 东京 | 东京神田印刷所 |",
         "修正后的原文": "1921 | 《海客杂记》 | 上海 | 长华印书馆 |",
         "解释说明": "表格该行出版地与出版者与正文所述不符，据该书版权页改。"},
    ]
    doubts = [{"位置标记": "P000021-S02", "原句": "作者生于 1797 年，卒于 1861 年。",
               "疑点是什么": "生年有 1797 与 1799 两种记法。",
               "已查到的情况": "两种年表分别见于两种传记，均无版权页级证据。",
               "倾向的改法": "", "为什么不能直接改": "两种写法并存，缺本体证据，不裁。"}]
    records = [{"块序号": 2, "总块数": 20, "块名": "CHUNK_002_导论", "段序号": 1, "区段": "正文",
                "起始编号": "P000012-S01", "结束编号": "P000018-S05", "字数": 3050,
                "初读问题数": 3, "复读新增问题数": 1},
               {"块序号": 2, "总块数": 20, "块名": "CHUNK_002_导论", "段序号": 2, "区段": "正文",
                "起始编号": "P000019-S01", "结束编号": "P000024-S03", "字数": 2870,
                "初读问题数": 0, "复读新增问题数": 0}]
    return build_table(rows, out, doubts=doubts, records=records, block_name="示例块")


def main(argv: Sequence[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="审校表的写、拼、验")
    sub = ap.add_subparsers(dest="cmd", required=True)

    v = sub.add_parser("verify", help="按验收项检查一份单元表")
    v.add_argument("path")
    v.add_argument("--block", default="", help="块文件路径，用来核对错误原文")
    v.add_argument("--start", default="")
    v.add_argument("--end", default="")
    v.add_argument("--chunk-index", type=int, default=None)
    v.add_argument("--chunk-total", type=int, default=None)
    v.add_argument("--json", action="store_true", help="输出完整 JSON")

    m = sub.add_parser("merge", help="拼合多个单元表")
    m.add_argument("out")
    m.add_argument("inputs", nargs="+")

    b = sub.add_parser("build", help="用 JSONL 记录写出一份单元表")
    b.add_argument("--rows", required=True, help="主表行 JSONL：[{位置标记, 错误原文, 修正后的原文, 解释说明}, …]")
    b.add_argument("--out", required=True, help="写出的 xlsx 路径")
    b.add_argument("--doubts", default="", help="疑点行 JSONL（可选）")
    b.add_argument("--records", default="", help="审读记录 JSONL（可选）")
    b.add_argument("--block-name", default="", help="块名，写进文件属性（可选）")

    d = sub.add_parser("demo", help="生成虚构样例")
    d.add_argument("out")

    args = ap.parse_args(argv)
    if args.cmd == "verify":
        block = ""
        if args.block and os.path.exists(args.block):
            with open(args.block, encoding="utf-8-sig") as fh:
                block = fh.read()
        res = verify_table(args.path, block, args.start, args.end, args.chunk_index, args.chunk_total)
        if args.json:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        else:
            print("合格" if res["ok"] else "不合格")
            for p in res["problems"]:
                print(f"  第{p['行号']}行 {p['位置标记']}：{p['退回原因']}")
            print("统计：", res["stats"])
        return 0 if res["ok"] else 2
    if args.cmd == "merge":
        log: list[dict] = []
        merge_tables(args.inputs, args.out, log)
        for item in log:
            print(f"{item['文件名']}\t块序号 {item['块序号']}\t主表 {item[MAIN + '行数']} 行\t红字 {item['红字单元格数']} 格")
        print("已写出：", args.out)
        return 0
    if args.cmd == "build":
        try:
            print("已写出：", build_from_files(args.rows, args.out, args.doubts,
                                              args.records, args.block_name))
        except ValueError as exc:
            print(f"没有成表：{exc}")
            return 2
        return 0
    if args.cmd == "demo":
        print("已写出：", _demo(args.out))
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
