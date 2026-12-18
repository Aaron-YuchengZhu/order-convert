#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RX 模块转换器（一张原单 → 一个成品 xlsx，两个 sheet）

纯生成式：不依赖任何模板/成品文件，只从【原单】按规则生成成品。
换一批原单（产品不同、dia 数量不同、组位置不同）同样适用。

表形与落位（同一套规则，支持 .xls/.xlsx、单表/多表）：
  - Sheet1 球光表（纵表，含 BASE CURVE / BASE / DIA 表头）：A17 起，3 列一组
    （BASE CURVE | 品名+直径 | 空列），按 dia 列动态拆表，只输出有数量的表。
    TOTAL 统一放在该表最后一行数据之后；没有 base 值和数量的空行不输出、不占位。
  - Sheet2 横向表（Base/BASE/BASE1 表头，Base 列可在 A/B/C）：第一个分 LR 块 A10 起，
    第一个不分 LR 块 A23 起；第三张起不再分类，按源表顺序从已占用最大行 +2 顺延。
    Base 标签列→成品 A、其后数据列依次左移；Base 规格两两合并；Total 只留标签；Grand Total 删除。

泛化点：
  - 遍历输入工作簿所有 sheet，不再只认 `Order matrix`。
  - Base 标签列动态识别（A/B/C），BASE CURVE 组允许单列，dia 列动态扫描。
  - 直径横纵双向查：表头直径列 + base 行头内嵌 `/65`（如 12.00/65mm）都拆表。
  - base 数字统一两位小数（Plano→0.00）；BASE1 不合并单元格，按原单每列一个规格。
  - .xls 通过 xlrd 读入并转成工作簿对象（仍需 openpyxl 写出 xlsx）。

用法：
  python module_converter.py --source 原单.xls|xlsx [--out 成品.xlsx] [--dry-run]
  不传 --out 时，输出自动命名为「原文件名_改.xlsx」，与原单同目录。

依赖：openpyxl；读 .xls 还需 xlrd（python -m pip install xlrd）
"""

import argparse
import re
import sys
from copy import copy
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("需要 openpyxl：python -m pip install openpyxl")


def is_base_curve(v):
    """纵表表头：BASE CURVE，或 PO 单里的 BASE / DIA。"""
    if not isinstance(v, str):
        return False
    s = v.strip().upper()
    return s in ("BASE CURVE", "BASE / DIA", "BASE/DIA")


def is_base_label(v):
    """横表 Base 标签（BASE / BASE1），不包含 BASE CURVE。"""
    return isinstance(v, str) and v.strip().upper() in ("BASE", "BASE1")


def is_dia_text(v):
    return isinstance(v, str) and "DIA" in v.upper() and bool(re.search(r"\d", v))


def is_dia_marker(v):
    """BASE CURVE 列里出现的直径标注（如 (65 MM) / Dia(65) / 65 MM DIA），表示第二直径段开始。"""
    return isinstance(v, str) and bool(re.search(r"\d", v)) and ("DIA" in v.upper() or "MM" in v.upper())


def is_num(v):
    return isinstance(v, (int, float)) or (isinstance(v, str) and bool(re.fullmatch(r"-?\d+(\.\d+)?", v.strip())))


def is_base_value(v):
    """行头 base 值：数字、Plano、或 10.00/65 / 12.00/65mm 这类带直径后缀。"""
    if is_num(v):
        return True
    if not isinstance(v, str):
        return False
    s = v.strip().upper()
    if s in ("PLANO", "0.00", "-0.00"):
        return True
    return bool(re.fullmatch(r"-?\d+(?:\.\d+)?\s*/\s*\d+(?:\.\d+)?\s*(?:MM)?", s))


def embedded_dia(v):
    """从 base 行头文本里提取内嵌直径，如 12.00/65mm -> 65 MM DIA。"""
    if not isinstance(v, str):
        return None
    m = re.search(r"/\s*(\d+(?:\.\d+)?)\s*(?:MM)?", v.strip(), re.I)
    return f"{m.group(1)} MM DIA" if m else None


def fmt2(v):
    """base / base 规格数字统一 0.00 两位；Plano 归 0.00。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return f"{float(v):.2f}"
    s = str(v).strip()
    if not s or s.upper() in ("PLANO", "0.00", "-0.00"):
        return "0.00"
    m = re.match(r"^\s*(-?\d+(?:\.\d+)?)", s)
    return f"{float(m.group(1)):.2f}" if m else s


def snap(cell):
    """复制原单单元格格式（跨工作簿不能直接复制 _style）。"""
    return (copy(cell.font), copy(cell.fill), copy(cell.border),
            copy(cell.alignment), cell.number_format, copy(cell.protection))


def put(ws, r, c, value, style, wrap=True):
    cell = ws.cell(r, c)
    cell.value = value
    if style is not None:
        font, fill, border, alignment, number_format, protection = style
        if wrap:
            alignment = copy(alignment)
            alignment.wrap_text = True
        cell.font = font
        cell.fill = fill
        cell.border = border
        cell.alignment = alignment
        cell.number_format = number_format
        cell.protection = protection


def find_groups(ws):
    """动态发现纵表组起点：含 BASE CURVE / BASE / DIA 表头的行。
    允许单列（PO 单产品表）也允许多列（RX 模块多产品），返回 [(行, [base列...])]。
    """
    groups = []
    seen = set()
    for r in range(1, ws.max_row + 1):
        cols = [c for c in range(1, ws.max_column + 1) if is_base_curve(ws.cell(r, c).value)]
        if not cols:
            continue
        # 同一批相邻表头只保留第一行，避免 BASE CURVE 行被重复扫描
        key = tuple(cols)
        if key in seen and any(is_base_curve(ws.cell(rr, cols[0]).value)
                               for rr in range(max(1, r - 3), r)):
            continue
        seen.add(key)
        groups.append((r, cols))
    return groups


def parse_group(ws, g, base_cols):
    """解析纵表组：dia 列动态扫描，每个 dia 独立成子表。"""
    # dia 标注行：组起点往下几行内，任意列出现 DIA + 数字
    dia_row = None
    dia_cols = []
    for rr in range(g + 1, min(g + 8, ws.max_row) + 1):
        cols = [c for c in range(1, ws.max_column + 1) if is_dia_text(ws.cell(rr, c).value)]
        if cols:
            dia_row, dia_cols = rr, cols
            break
    if not dia_cols:
        return []

    subs = []
    for qc in dia_cols:
        # 一个 dia 列归属最近的 BASE CURVE 列
        bc = max([c for c in base_cols if c <= qc], default=base_cols[0])
        if qc > ws.max_column:
            continue
        name = ws.cell(g, qc).value
        # 品名单元格可能横向合并，只在第一列有值；向左找回同组最近的非空品名
        if not (isinstance(name, str) and name.strip()):
            for cc in range(qc - 1, 0, -1):
                cand = ws.cell(g, cc).value
                if is_base_curve(cand) or is_base_label(cand):
                    continue
                if isinstance(cand, str) and cand.strip():
                    name = cand
                    break
        dia = ws.cell(dia_row, qc).value
        if not isinstance(name, str) or not name.strip():
            continue
        if not is_dia_text(dia):
            continue

        rows = []
        embedded = {}
        total_row = None
        style_total = None
        secondary = False
        r = dia_row + 1
        while r <= ws.max_row:
            base_v = ws.cell(r, bc).value
            qty = ws.cell(r, qc).value
            head = str(base_v).upper() if isinstance(base_v, str) else ""
            if is_base_curve(base_v) or is_base_label(base_v):
                break  # 下一组表头
            if "TOTAL" in head or "GRAND" in head:
                total_row = r
                style_total = snap(ws.cell(r, bc))
                break
            # 独立直径标注行（如 (65 MM)）出现后，其下整段属于第二直径，跳过
            if is_dia_marker(base_v):
                secondary = True
                r += 1
                continue
            if secondary:
                r += 1
                continue
            # base 值内嵌直径（如 10.00/65）→ 纵向直径分表，不丢
            ed = embedded_dia(base_v)
            if ed:
                embedded.setdefault(ed, []).append(
                    (base_v, qty, snap(ws.cell(r, bc)), snap(ws.cell(r, qc))))
                r += 1
                continue
            if base_v is None and qty is None:
                r += 1
                continue
            if is_base_value(base_v):
                rows.append((base_v, qty, snap(ws.cell(r, bc)), snap(ws.cell(r, qc))))
            r += 1

        def add_sub(sub_rows, sub_dia, st_dia):
            qty_vals = [q for _, q, _, _ in sub_rows
                        if isinstance(q, (int, float)) and q > 0]
            subs.append({
                "group_row": g,
                "base_col": get_column_letter(bc),
                "qty_col": get_column_letter(qc),
                "name": name.strip(),
                "dia": str(sub_dia).strip(),
                "style_name": snap(ws.cell(g, qc)),
                "style_base": snap(ws.cell(g, bc)),
                "style_dia": st_dia or snap(ws.cell(dia_row, qc)),
                "rows": sub_rows,
                "total_row": total_row,
                "style_total": style_total,
                "has_qty": len(qty_vals) > 0,
                "qty_count": len(qty_vals),
            })

        add_sub(rows, dia, snap(ws.cell(dia_row, qc)))
        for ed, ed_rows in embedded.items():
            add_sub(ed_rows, ed, snap(ws.cell(dia_row, qc)))
    return subs


def find_dia_base_groups(ws):
    """识别「BASE 标签 + 直径列」的球光表（易被误判成长表）。
    判定：Base 标签行右侧表头含 `DIA + 数字`，如 70 mm Dia / 75 mm Dia。
    """
    groups = []
    for r in range(1, ws.max_row + 1):
        for lc in (1, 2, 3):
            if not is_base_label(ws.cell(r, lc).value):
                continue
            dia_cols = [c for c in range(lc + 1, ws.max_column + 1)
                        if is_dia_text(ws.cell(r, c).value)]
            if dia_cols:
                groups.append((r, lc, dia_cols))
            break
    return groups


def parse_dia_base_group(ws, r, label_col, dia_cols):
    """把 BASE + 直径列拆成多个球光子表，结构与 parse_group 输出一致。"""
    name = ws.cell(r - 1, label_col).value
    if not (isinstance(name, str) and name.strip()):
        for cc in range(label_col - 1, 0, -1):
            cand = ws.cell(r - 1, cc).value
            if isinstance(cand, str) and cand.strip():
                name = cand
                break

    total_row = None
    for rr in range(r + 1, min(r + 40, ws.max_row) + 1):
        v = ws.cell(rr, label_col).value
        if isinstance(v, str) and "TOTAL" in v.upper():
            total_row = rr
            break
    if not (isinstance(name, str) and name.strip()) or total_row is None:
        return []

    subs = []
    embedded = {}
    # 纵向直径段：base 值内嵌 /65，横纵都查直径
    for rr in range(r + 1, total_row):
        base_v = ws.cell(rr, label_col).value
        ed = embedded_dia(base_v)
        if not ed:
            continue
        hit = [dc for dc in dia_cols
               if isinstance(ws.cell(rr, dc).value, (int, float))
               and ws.cell(rr, dc).value > 0]
        qcol = hit[0] if hit else dia_cols[0]
        embedded.setdefault(ed, []).append(
            (base_v, ws.cell(rr, qcol).value,
             snap(ws.cell(rr, label_col)), snap(ws.cell(rr, qcol))))

    def add_sub(sub_rows, sub_dia, qc, st_dia):
        qty_vals = [q for _, q, _, _ in sub_rows
                    if isinstance(q, (int, float)) and q > 0]
        subs.append({
            "group_row": r,
            "base_col": get_column_letter(label_col),
            "qty_col": get_column_letter(qc),
            "name": name.strip(),
            "dia": str(sub_dia).strip(),
            "style_name": snap(ws.cell(r - 1, label_col)),
            "style_base": snap(ws.cell(r, label_col)),
            "style_dia": st_dia or snap(ws.cell(r, qc)),
            "rows": sub_rows,
            "total_row": total_row,
            "style_total": snap(ws.cell(total_row, label_col)),
            "has_qty": len(qty_vals) > 0,
            "qty_count": len(qty_vals),
        })

    for qc in dia_cols:
        dia = ws.cell(r, qc).value
        rows = []
        rr = r + 1
        while rr < total_row:
            base_v = ws.cell(rr, label_col).value
            qty = ws.cell(rr, qc).value
            if is_base_label(base_v) or is_base_curve(base_v):
                break
            if embedded_dia(base_v):
                rr += 1
                continue
            if base_v is None and qty is None:
                rr += 1
                continue
            if is_base_value(base_v):
                rows.append((base_v, qty,
                             snap(ws.cell(rr, label_col)), snap(ws.cell(rr, qc))))
            rr += 1
        add_sub(rows, dia, qc, snap(ws.cell(r, qc)))

    for ed, ed_rows in embedded.items():
        add_sub(ed_rows, ed, dia_cols[0], snap(ws.cell(r, dia_cols[0])))
    return subs


def find_horizontal_blocks(ws):
    """动态发现横向表块：A/B/C 列出现 Base/BASE/BASE1 的行。
    返回 [(行, Base标签列, 是否分 R/L)]。
    """
    blocks = []
    for r in range(1, ws.max_row + 1):
        for lc in (1, 2, 3):
            if not is_base_label(ws.cell(r, lc).value):
                continue
            # 表头右侧是直径列 → 球光表，不是横向长表
            if any(is_dia_text(ws.cell(r, c).value)
                   for c in range(lc + 1, ws.max_column + 1)):
                continue
            rl = any(
                isinstance(ws.cell(r + 1, c).value, str)
                and ws.cell(r + 1, c).value.strip().upper() in ("R", "L")
                for c in range(lc + 1, ws.max_column + 1)
            )
            blocks.append((r, lc, rl))
            break
    return blocks


def parse_horizontal_block(ws, r, label_col, rl):
    """解析一个横向表块：Base 规格两两一组，数量列紧跟其后。"""
    # Total 行：Base 标签列含 TOTAL，决定数量列的最大范围
    total_row = None
    for rr in range(r + 1, min(r + 15, ws.max_row) + 1):
        v = ws.cell(rr, label_col).value
        if isinstance(v, str) and "TOTAL" in v.upper():
            total_row = rr
            break
    if total_row is None:
        return None

    max_qty_col = label_col
    for c in range(label_col + 1, ws.max_column + 1):
        if ws.cell(total_row, c).value is not None:
            max_qty_col = c

    # Base 规格：分 LR 两两一组；不分 LR 按原单每列一个，不合并
    specs = []
    if rl:
        c = label_col + 1
        while c <= max_qty_col and c + 1 <= ws.max_column:
            v = ws.cell(r, c).value
            if v is not None:
                specs.append({
                    "value": v,
                    "style": snap(ws.cell(r, c)),
                    "qty_cols": (c, c + 1),
                    "rl_labels": (ws.cell(r + 1, c).value, ws.cell(r + 1, c + 1).value),
                    "style_rl": (snap(ws.cell(r + 1, c)), snap(ws.cell(r + 1, c + 1))),
                })
            c += 2
    else:
        for c in range(label_col + 1, max_qty_col + 1):
            v = ws.cell(r, c).value
            if v is None or is_dia_text(v):
                continue
            specs.append({
                "value": v,
                "style": snap(ws.cell(r, c)),
                "qty_cols": (c,),
                "rl_labels": None,
                "style_rl": None,
            })

    if not specs:
        return None

    # 数据行：分 LR 从 r+2 起，不分 LR 从 r+1 起；无 Base 值的行跳过
    data_start = r + 2 if rl else r + 1
    rows = []
    for rr in range(data_start, total_row):
        base_v = ws.cell(rr, label_col).value
        if base_v is None or (isinstance(base_v, str) and not base_v.strip()):
            continue
        qtys = []
        styles = []
        for qcs in (sp["qty_cols"] for sp in specs):
            for qc in qcs:
                qtys.append(ws.cell(rr, qc).value)
                styles.append(snap(ws.cell(rr, qc)))
        rows.append({
            "base": base_v,
            "style_base": snap(ws.cell(rr, label_col)),
            "qtys": qtys,
            "styles": styles,
        })

    has_qty = any(
        isinstance(q, (int, float)) and q > 0
        for row in rows for q in row["qtys"]
    )
    return {
        "group_row": r,
        "label_col": label_col,
        "rl": rl,
        "title": ws.cell(r - 1, label_col).value,
        "style_title": snap(ws.cell(r - 1, label_col)),
        "label": "Base" if rl else "BASE1",
        "style_label": snap(ws.cell(r, label_col)),
        "specs": specs,
        "rows": rows,
        "style_total": snap(ws.cell(total_row, label_col)),
        "has_qty": has_qty,
        "qty_count": sum(
            1 for row in rows for q in row["qtys"]
            if isinstance(q, (int, float)) and q > 0
        ),
    }


def build_horizontal_sheet(wb, blocks):
    """把所有有数量的横向块写进同一个成品 xlsx 的 Sheet2。

    落位规则（2026-12-18 用户反馈）：
      1. 第一张必须是分 LR 块，固定 A10 起；
      2. 第二张必须是不分 LR 块，固定 A23 起；
      3. 从第三张起不再分类，按源表顺序从已占用最大行 +2 顺延。
    """
    active = [b for b in blocks if b is not None and b["has_qty"]]
    if not active:
        return []

    # 先挑出第一个分 LR 与第一个不分 LR 作为前两张，其余保持源表顺序
    first_rl = next((b for b in active if b["rl"]), None)
    first_nonrl = next((b for b in active if not b["rl"]), None)
    reserved = {id(b) for b in (first_rl, first_nonrl) if b is not None}
    ordered = [b for b in (first_rl, first_nonrl) if b is not None]
    ordered.extend(b for b in active if id(b) not in reserved)

    ws = wb.create_sheet("Sheet2")
    next_row = None

    for idx, b in enumerate(ordered):
        following = (next_row + 2) if next_row else 0
        start = None
        if idx == 0 and b["rl"]:
            start = 10
        elif idx == 0 and not b["rl"]:
            start = 23  # 没有分 LR 块时，第一个不分 LR 仍落 A23
        elif idx == 1 and not b["rl"]:
            start = 23
            if following > 23:
                print(f"警告：A23 与前面块结束行 {next_row} 重叠，仍按规则强制落 A23")
        else:
            start = following or 10

        specs = b["specs"]
        ncols = sum(len(sp["qty_cols"]) for sp in specs)
        last_col = 1 + ncols

        # 标题行：源 Base 标签列标题 → 成品 A 列，整行合并
        put(ws, start, 1, b["title"], b["style_title"])
        if last_col > 1:
            ws.merge_cells(start_row=start, start_column=1,
                           end_row=start, end_column=last_col)

        # Base 标签：仅分 LR 竖跨表头+R/L 两行；BASE1 不合并，按原单显示
        hdr = start + 1
        label_end = hdr + 1 if b["rl"] else hdr
        put(ws, hdr, 1, b["label"], b["style_label"])
        if label_end > hdr:
            ws.merge_cells(start_row=hdr, start_column=1,
                           end_row=label_end, end_column=1)

        # Base 规格：分 LR 两列合并；不分 LR 每列一个，不合并
        c = 2
        for sp in specs:
            qn = len(sp["qty_cols"])
            put(ws, hdr, c, fmt2(sp["value"]), sp["style"])
            if qn == 2:
                put(ws, hdr, c + 1, None, sp["style"])
                ws.merge_cells(start_row=hdr, start_column=c,
                               end_row=hdr, end_column=c + 1)
            c += qn

        # R/L 子头：分 LR 块才有
        data_start = hdr + 1
        if b["rl"]:
            c = 2
            for sp in specs:
                left, right = sp["rl_labels"]
                st_l, st_r = sp["style_rl"]
                put(ws, hdr + 1, c, left, st_l)
                put(ws, hdr + 1, c + 1, right, st_r)
                c += 2
            data_start = hdr + 2

        # 数据行：只输出有 Base 值的行；空行不输出、不占位
        for i, row in enumerate(b["rows"]):
            r_out = data_start + i
            put(ws, r_out, 1, fmt2(row["base"]), row["style_base"])
            for j, (q, st) in enumerate(zip(row["qtys"], row["styles"])):
                put(ws, r_out, 2 + j, q, st)

        # Total：只留标签，数量清空；仅分 LR 两两合并
        total_out = data_start + len(b["rows"])
        put(ws, total_out, 1, "TOTAL", b["style_total"])
        c = 2
        for sp in specs:
            qn = len(sp["qty_cols"])
            st = sp["style"]
            for k in range(qn):
                put(ws, total_out, c + k, None, st)
            if qn == 2:
                ws.merge_cells(start_row=total_out, start_column=c,
                               end_row=total_out, end_column=c + 1)
            c += qn
        next_row = total_out

    return active


def build_output(subs, out, dry_run=False, hblocks=None):
    """按规则生成新成品：Sheet1 球光纵表 + Sheet2 横向表，写进同一个 xlsx。"""
    active = [s for s in subs if s["has_qty"]]

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    for idx, s in enumerate(active):
        c_base = 1 + idx * 3
        c_qty = c_base + 1
        # 表头：品名 + 直径，格式沿用原单对应表头
        put(ws, 17, c_base, "BASE CURVE", s.get("style_base"))
        put(ws, 17, c_qty, s["name"].rstrip() + s["dia"], s.get("style_name"))
        put(ws, 20, c_qty, s["dia"], s.get("style_dia") or s.get("style_name"))
        # 成品纵表：BASE CURVE 标签竖向合并 4 行，品名列合并 3 行，直径落在第 20 行
        try:
            ws.merge_cells(start_row=17, start_column=c_base, end_row=20, end_column=c_base)
            ws.merge_cells(start_row=17, start_column=c_qty, end_row=19, end_column=c_qty)
        except Exception:
            pass
        # 数据：base 值 + 数量（去 Total，只写数值行）
        for i, row in enumerate(s["rows"]):
            base_v, qty, st_base, st_qty = row
            put(ws, 21 + i, c_base, fmt2(base_v), st_base)
            if qty is not None:
                put(ws, 21 + i, c_qty, qty, st_qty)
            else:
                put(ws, 21 + i, c_qty, None, st_qty)

        # TOTAL 紧贴最后一行数据；没有 BASE CURVE 值的空行不输出、不占位。
        base_style = s["rows"][-1][2] if s["rows"] else s.get("style_base")
        qty_style = s["rows"][-1][3] if s["rows"] else s.get("style_name")
        out_total = 21 + len(s["rows"])
        put(ws, out_total, c_base, "TOTAL", s.get("style_total") or base_style)
        put(ws, out_total, c_qty, None, qty_style)

    h_active = build_horizontal_sheet(wb, hblocks or [])

    if not active and not h_active:
        print("没有任何有数量的表，不产出。")
        return []

    if not dry_run:
        wb.save(out)
        print(f"[已写出] {out}（Sheet1: {len(active)} 个球光表，Sheet2: {len(h_active)} 个横向表）")
    return active


def xls_to_workbook(path):
    """用 xlrd 读 .xls，转成 openpyxl Workbook（值 + 基本样式 + 合并格）。"""
    try:
        import xlrd
        from openpyxl.styles import Alignment, Border, Font, Side
    except ImportError:
        sys.exit("读取 .xls 需要 xlrd：python -m pip install xlrd")

    try:
        bk = xlrd.open_workbook(path, formatting_info=True)
    except Exception:
        bk = xlrd.open_workbook(path, formatting_info=False)

    wb = Workbook()
    wb.remove(wb.active)
    hmap = {0: None, 1: "left", 2: "center", 3: "right"}
    vmap = {0: "top", 1: "center", 2: "bottom"}

    for sh in bk.sheets():
        ws = wb.create_sheet(sh.name[:31])
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                src = sh.cell(r, c)
                if src.ctype == xlrd.XL_CELL_EMPTY or src.value == "":
                    continue
                dst = ws.cell(r + 1, c + 1, src.value)
                try:
                    xf = bk.xf_list[src.xf_index]
                    font = bk.font_list[xf.font_index]
                    dst.font = Font(name=font.name, size=font.height / 20,
                                    bold=bool(font.bold), italic=bool(font.italic))
                    al = xf.alignment
                    dst.alignment = Alignment(horizontal=hmap.get(al.hor_align),
                                              vertical=vmap.get(al.vert_align),
                                              wrap_text=bool(al.text_wrapped))
                    bd = xf.border
                    side = Side(style="thin") if any(
                        getattr(bd, k + "_line_style", 0) for k in
                        ("left", "right", "top", "bottom")
                    ) else Side()
                    dst.border = Border(left=side, right=side, top=side, bottom=side)
                    dst.number_format = getattr(xf, "format_str", "General") or "General"
                except Exception:
                    pass
        for r1, r2, c1, c2 in sh.merged_cells:
            if r2 - r1 > 1 or c2 - c1 > 1:
                try:
                    ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1,
                                   end_row=r2, end_column=c2)
                except Exception:
                    pass
    return wb


def load_input(path):
    if Path(path).suffix.lower() == ".xls":
        return xls_to_workbook(path)
    return load_workbook(path, data_only=False)


def default_output_path(src):
    """未指定 --out 时：原文件名 + _改.xlsx，与原单同目录。"""
    p = Path(src)
    return str(p.with_name(p.stem + "_改.xlsx"))


def main():
    ap = argparse.ArgumentParser(description="RX 模块/PO 转换器（纯生成，不依赖模板）")
    ap.add_argument("--source", required=True, help="原单 xls/xlsx（遍历所有 sheet）")
    ap.add_argument("--out", help="不传则输出为「原文件名_改.xlsx」")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    if not Path(args.source).exists():
        sys.exit(f"文件不存在：{args.source}")
    out = args.out or default_output_path(args.source)

    wb = load_input(args.source)
    all_subs = []
    h_blocks = []

    for ws in wb.worksheets:
        groups = find_groups(ws)
        dia_base_groups = find_dia_base_groups(ws)
        h_pairs = find_horizontal_blocks(ws)
        if not groups and not dia_base_groups and not h_pairs:
            continue
        print(f"\n[{ws.title}] BASE CURVE 组 {len(groups)} 个，"
              f"BASE+直径组 {len(dia_base_groups)} 个，横向块 {len(h_pairs)} 个")

        for g, cols in groups:
            subs = parse_group(ws, g, cols)
            all_subs.extend(subs)
            for s in subs:
                flag = "有量" if s["has_qty"] else "空(跳过)"
                print(f"  纵表 r{g} {s['base_col']}/{s['qty_col']}: [{flag}] "
                      f"{s['name'][:34]} | {s['dia']} | {s['qty_count']}个数量")

        for r, lc, dia_cols in dia_base_groups:
            subs = parse_dia_base_group(ws, r, lc, dia_cols)
            all_subs.extend(subs)
            for s in subs:
                flag = "有量" if s["has_qty"] else "空(跳过)"
                print(f"  BASE+直径 r{r} {s['base_col']}/{s['qty_col']}: [{flag}] "
                      f"{s['name'][:32]} | {s['dia']} | {s['qty_count']}个数量")

        for r, lc, rl in h_pairs:
            b = parse_horizontal_block(ws, r, lc, rl)
            if b is None:
                continue
            h_blocks.append(b)
            flag = "有量" if b["has_qty"] else "空(跳过)"
            print(f"  横表 r{r} 标签列{lc} [{flag}] {'分LR' if rl else '不分LR'}: "
                  f"{str(b['title'])[:38]} | {b['qty_count']}个数量")

    active = [s for s in all_subs if s["has_qty"]]
    h_active = [b for b in h_blocks if b["has_qty"]]
    print(f"\n共 {len(all_subs)} 个 dia 子表（{len(active)} 个有量），"
          f"{len(h_blocks)} 个横向块（{len(h_active)} 个有量）")

    build_output(all_subs, out, args.dry_run, h_blocks)


if __name__ == "__main__":
    main()
