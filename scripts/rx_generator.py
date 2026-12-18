"""RX 基片纯规则生成器（运行时不读成品模板）。

输入：原单 + 基片品名对照表。输出：按已总结规律生成的成品单。

规律摘要：
  - 抬头区行保持原位；矩阵区整体下移 offset = 成品表头行 - 原表头行
  - A10/A12 标注 = 成品 U9 品名落位行；成品表头 = 落位行 + 1
  - FOTO 表固定：U9 品名第 9 行、表头第 10 行、矩阵标题行删除
  - 表头角格写 1；Sphs 标签在 B 列时替换为 -0.00，在 A 列时改为 Minus Sphs.
  - Plano -> -0.00；Total 行只留标签；G.Total/Grand Total/汇总行删除
  - 跨表公式行号按被引用 sheet 的行映射改写
  - 原单内容整体左移到第 1 列（FOTO FOG ID 原单内容从第 2 列开始）

用法：
  python rx_generator.py --source 原单.xlsx --mapping 对照表.xlsx
      [--out 成品.xlsx] [--only "sheet1,sheet2"] [--dry-run]
  不传 --out 时，输出自动命名为「原文件名_改.xlsx」，与原单同目录。
依赖：openpyxl
"""

import argparse
import re
import sys
from copy import copy
from difflib import SequenceMatcher
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.utils import column_index_from_string, get_column_letter
except ImportError:
    sys.exit("需要 openpyxl：python -m pip install openpyxl")

try:
    from module_converter import xls_to_workbook
except ImportError:
    xls_to_workbook = None


HEADER_KEYS = (
    "vision rx lab", "vision rx lens", "p4 kasba", "phone", "item name",
    "diameter", "seg.", "date", "delivery", "customer", "fax", "email",
    "tel", "we need in", "urgent order",
)
FULL_DROP_LABELS = (
    "g.total", "g. total", "grand total", "total (- / -)", "total (+ / -)",
    "total in",
)
MATRIX_LABELS = ("matrix", "+/+", "+/-", "-/-", "minus-minus", "plus-plus")
DIA_RE = re.compile(r"dia(?:meter)?\s*:?\s*(\d+)\s*(?:/\s*(\d+))?\s*(?:mm)?", re.I)
FORMULA_REF_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_ .()+\-]+))!\$?([A-Z]+)\$?(\d+)")


def norm(s):
    return re.sub(r"\s+", "", str(s)).lower()


def load_name_map(path):
    """E列客户品名 -> A列U9品名。"""
    wb = load_workbook(path, data_only=True)
    ws = wb["RX1"] if "RX1" in wb.sheetnames else wb.active
    mp = {}
    for r in range(1, ws.max_row + 1):
        a, e = ws.cell(r, 1).value, ws.cell(r, 5).value
        if a and e:
            mp.setdefault(norm(e), []).append(str(a))
    return mp


def find_header_row(ws):
    for r in range(1, min(ws.max_row, 60) + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column, 25) + 1)]
        if any(isinstance(v, str) and v.strip().upper() in ("SPH",) or
               (isinstance(v, str) and "Sphs" in v and len(v.strip()) < 20)
               for v in vals):
            return r
        nums = sum(1 for v in vals if isinstance(v, (int, float)) or
                   (isinstance(v, str) and re.fullmatch(r"-?\d+(\.\d+)?", v.strip())))
        if nums >= 3:
            return r
    return None


def read_annotations(ws):
    ann = {"landing": None, "add_dia": False}
    for row in ws.iter_rows():
        for cell in row:
            if cell.column <= 10 or cell.value is None:
                continue
            s = str(cell.value).strip()
            if s in ("A10", "A12"):
                ann["landing"] = int(s[1:])
            elif "直径" in s:
                ann["add_dia"] = True
    return ann


def row_text(ws, r, max_c=25):
    return " ".join(str(ws.cell(r, c).value) for c in range(1, min(max_c, ws.max_column) + 1)
                    if ws.cell(r, c).value is not None)


BAD_NAME_KEYS = ("vision rx", "vision rx lab", "p4 kasba", "phone", "delivery",
                 "date", "diameter", "matrix", "we need", "urgent", "fax", "kasba")
GOOD_NAME_KEYS = ("finished", "photochromic", "foto", "uv400", "uv 400", "uv++",
                  "uv420", "as uv", "kryptok", "fsv ")


def find_customer_name(ws, name_map=None):
    """在前 15 行找客户品名：优先命中对照表 / 品名特征，排除抬头行。"""
    best = None
    for r in range(1, min(ws.max_row, 15) + 1):
        for c in range(1, min(ws.max_column, 8) + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str) or len(v.strip()) < 8 or v.strip().startswith("="):
                continue
            s = v.strip()
            low = s.lower()
            key = norm(s)
            score = 0
            if name_map and key in name_map:
                score += 10
            if any(k in low for k in GOOD_NAME_KEYS):
                score += 5
            if any(k in low for k in BAD_NAME_KEYS):
                score -= 10
            if score > 0 and (best is None or score > best[0]):
                best = (score, r, v)
    return (best[2], best[1]) if best else (None, None)


def is_foto_sheet(ws):
    for r in range(1, min(ws.max_row, 15) + 1):
        if "photochromic" in row_text(ws, r).lower():
            return True
    return False


def is_module_sheet(ws):
    """模块/PO 表含 Base / BASE / BASE CURVE 标签，不是 RX 基片矩阵，直接跳过。"""
    for r in range(1, min(ws.max_row, 25) + 1):
        for c in range(1, min(ws.max_column, 25) + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip().upper() in (
                "BASE", "BASE1", "BASE CURVE", "BASE / DIA", "BASE/DIA"
            ):
                return True
    return False


def resolve_u9(cust, name_map, dia_no, hint=None):
    if not cust:
        return None
    key = norm(cust)
    # 已是 U9 命名（FSV 开头）时优先用对照表原值（保留尾空格），避开镜像行
    if key.startswith("fsv"):
        return cust
    cands = name_map.get(key, [])
    if len(cands) > 1 and dia_no:
        hit = [x for x in cands if str(dia_no) in x]
        if hit:
            return hit[0]
    if cands:
        return cands[0]
    # 原单品名常省略 "65/70/75mmHMC+" 等规格片段，用特征匹配兜底
    def feat(s):
        s = norm(s)
        return {
            "idx": (re.search(r"\d+\.\d+", s) or [None])[0],
            "hmc": "hmc+" in s,
            "uc": "uc" in s or "siuc" in s,
            "mr8": "mr-8" in s or "mr8" in s,
            "mr10": "mr-10" in s or "mr10" in s,
            "asph": "aspheric" in s,
            "white": "whitish" in s,
        }

    f = feat(cust + " " + hint if hint else cust)
    best, best_score = None, 0.0
    for k, vals in name_map.items():
        g = feat(k)
        score = 3.0 * (f["idx"] == g["idx"] and f["idx"] is not None)
        score += 2.0 * (f["hmc"] == g["hmc"])
        score += 1.5 * (f["uc"] == g["uc"])
        score += 2.0 * (f["mr8"] == g["mr8"])
        score += 2.0 * (f["mr10"] == g["mr10"])
        score += 1.0 * (f["asph"] == g["asph"])
        score += 1.0 * (f["white"] == g["white"])
        score += 2.0 * SequenceMatcher(None, key, k).ratio()
        if score > best_score:
            best, best_score = vals, score
    if best_score >= 6.0 and best:
        if len(best) > 1 and dia_no:
            hit = [x for x in best if str(dia_no) in x]
            if hit:
                return hit[0]
        return best[0]
    return None


def foto_u9(cust, ws, which=0):
    low = (cust or "").lower()
    idx = re.search(r"\d+\.\d+", cust or "")
    color = "Brown" if "brown" in low else "Gray"
    dia = None
    for r in range(1, min(ws.max_row, 12) + 1):
        m = DIA_RE.search(row_text(ws, r))
        if m:
            dia = m.group(1)
            break
    if not dia and cust:
        m = re.search(r"(\d+)\s*/\s*\d+", cust)
        dia = m.group(1) if m else None
    m2 = re.search(r"(\d+)\s*/\s*(\d+)", row_text(ws, 5) + " " + (cust or ""))
    if which and m2:
        dia = m2.group(2)
    return f"FSV {idx.group()} FOTO UV400 - {color} HMC {dia}" if idx and dia else None


def data_right_edge(ws, H):
    last = 1
    if H:
        for c in range(1, min(ws.max_column, 25) + 1):
            if ws.cell(H, c).value is not None:
                last = max(last, c)
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, (int, float)) and cell.column <= 25:
                last = max(last, cell.column)
    return min(last, 25)


def analyze(src, name_map=None):
    """第一遍：确定每张表的表头/落位/偏移/列偏移。"""
    info = {}
    for name in src.sheetnames:
        ws = src[name]
        foto = is_foto_sheet(ws)
        if is_module_sheet(ws):
            info[name] = {"skip": "模块表（含 Base/BASE CURVE）", "foto": foto}
            continue
        H = find_header_row(ws)
        if H is None:
            info[name] = {"skip": "找不到表头行", "foto": foto}
            continue
        ann = read_annotations(ws)
        if foto:
            cust, cust_row = find_customer_name(ws, name_map)
            L_out = (cust_row + 5) if cust_row else 9
            H_out = L_out + 1
        else:
            L_out = ann["landing"]
            H_out = (L_out + 1) if L_out else H
            if not L_out:
                L_out = H_out - 1
        # 内容最小列 -> FOTO FOG ID 原单从第 2 列起，成品需左移一列
        min_col = 99
        for r in range(1, min(ws.max_row, H + 2) + 1):
            for c in range(1, min(ws.max_column, 25) + 1):
                v = ws.cell(r, c).value
                if v is not None and str(v).strip() != "":
                    min_col = min(min_col, c)
                    break
            if min_col == 1:
                break
        if min_col == 99:
            min_col = 1
        right = data_right_edge(ws, H)
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and re.search(r"\d+\s*(?:/\s*\d+)?\s*mm", cell.value, re.I):
                    right = max(right, cell.column)
        info[name] = {
            "foto": foto, "H": H, "H_out": H_out, "L": L_out,
            "has_landing": bool(ann["landing"]),
            "offset": H_out - H, "cshift": 1 - min_col,
            "add_dia": ann["add_dia"], "right": min(right, 25),
            "skip": None,
        }
    return info


def make_row_map(ws, p):
    """原行 -> 成品行；None 表示删除。"""
    H, off = p["H"], p["offset"]
    rmap = {}
    for r in range(1, ws.max_row + 1):
        txt = row_text(ws, r)
        low = txt.lower()
        has_t_formula = any(isinstance(ws.cell(r, c).value, str) and
                            ws.cell(r, c).value.lower().startswith("=t")
                            for c in range(1, min(ws.max_column, 25) + 1))
        if (any(k in low for k in FULL_DROP_LABELS) or
                (p["foto"] and has_t_formula)):
            rmap[r] = None
            continue
        if r >= H:
            rmap[r] = r + off
            continue
        if p["foto"]:
            rmap[r] = r
            continue
        a = ws.cell(r, 1).value
        if isinstance(a, str) and any(k in a.lower() for k in MATRIX_LABELS):
            rmap[r] = p["L"] if (r == H - 1 and p["L"]) else r
            continue
        # 真实日期值随矩阵移动；抬头文字（含 Date/We need 等）保持原位
        if any(hasattr(ws.cell(r, c).value, "year") for c in range(1, p["right"] + 1)):
            rmap[r] = r + off
        elif any(k in low for k in HEADER_KEYS):
            rmap[r] = r
        else:
            rmap[r] = r + off
    return rmap


def rewrite_formula(v, info, rmap_by_sheet, cur_rmap=None):
    if not isinstance(v, str) or not v.startswith("="):
        return v
    if "!" not in v and cur_rmap:
        def same(m):
            col, row = m.group(1), int(m.group(2))
            nr = cur_rmap.get(row)
            return f"{col}{nr}" if nr is not None else m.group(0)
        v = re.sub(r"(?<![A-Za-z0-9_!$])(\$?[A-Z]{1,2}\$?)(\d+)", same, v)

    def sub(m):
        quoted, plain, col, row = m.group(1), m.group(2), m.group(3), int(m.group(4))
        sheet = quoted or plain
        rmap = rmap_by_sheet.get(sheet)
        new_row = rmap.get(row) if rmap else None
        if new_row is None:
            return m.group(0)
        lead = f"'{sheet}'" if quoted else sheet
        return f"{lead}!{col}{new_row}"

    return FORMULA_REF_RE.sub(sub, v)


def dia_notes(ws, p, rmap):
    """返回 [(成品行, 完整直径文本)]。"""
    out = []
    for r in range(1, ws.max_row + 1):
        if not DIA_RE.search(row_text(ws, r)) or rmap.get(r) is None:
            continue
        for c in range(1, min(ws.max_column, 25) + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and DIA_RE.search(v):
                out.append((rmap[r], v.strip()))
                break
    return out


def generate(src_ws, name_map, info, rmap_by_sheet):
    p = info[src_ws.title]
    if p.get("skip"):
        return None, p
    H, off, sh = p["H"], p["offset"], p["cshift"]
    right, foto = p["right"], p["foto"]
    rmap = make_row_map(src_ws, p)
    rmap_by_sheet[src_ws.title] = rmap

    cust, cust_row = find_customer_name(src_ws, name_map)
    if foto:
        u9 = foto_u9(cust, src_ws)
    else:
        dia_no = None
        for r in range(1, max(H, cust_row or 0) + 1):
            m = DIA_RE.search(row_text(src_ws, r))
            if m:
                dia_no = m.group(1)
                break
        u9 = resolve_u9(cust, name_map, dia_no, hint=src_ws.title)

    cells = {}
    styles = {}
    matrix_title_rows = []
    for r in range(1, src_ws.max_row + 1):
        tr = rmap[r]
        if tr is None:
            continue
        row_low = row_text(src_ws, r).lower()
        is_matrix = any(k in row_low for k in MATRIX_LABELS)
        a_val = src_ws.cell(r, 1).value
        is_total = isinstance(a_val, str) and "total" in a_val.lower() and not is_matrix
        for c in range(1, right + 1):
            v = src_ws.cell(r, c).value
            if v is None:
                continue
            tc = c + sh
            if tc < 1:
                continue
            if isinstance(v, str) and v.strip().upper().startswith("=SUM("):
                continue
            if is_total and c != 1:
                continue
            if (is_matrix and (p["add_dia"] or p["foto"] or r >= H or r == H - 1) and
                    isinstance(v, str) and any(k in v.lower() for k in MATRIX_LABELS)):
                if tc == 1:
                    matrix_title_rows.append(r)
                continue
            v = rewrite_formula(v, info, rmap_by_sheet, rmap)
            cells[(tr, tc)] = v
            sc = src_ws.cell(r, c)
            styles[(tr, tc)] = (copy(sc.font), copy(sc.fill), copy(sc.border),
                                copy(sc.alignment), sc.number_format, copy(sc.protection))

    # 表头改写：找所有 Sphs / SPH 标签行
    hdr_rows = []
    for r in range(1, src_ws.max_row + 1):
        tr = rmap.get(r)
        if tr is None:
            continue
        for c in range(1, right + 1):
            v = src_ws.cell(r, c).value
            if isinstance(v, str) and ("Sphs" in v or v.strip().upper() == "SPH") and len(v.strip()) < 20:
                hdr_rows.append((tr, c + sh))
                break
    for hr, lc in hdr_rows:
        if lc <= 1:
            label = cells.get((hr, 1))
            if isinstance(label, str) and "Sphs" in label:
                cells[(hr, 1)] = "Minus Sphs."
        else:
            cells.pop((hr, lc), None)
            cells[(hr, 1)] = 1
            if lc == 2:
                cells[(hr, 2)] = "-0.00"
        if not foto:
            r2 = hr + 1
            if isinstance(cells.get((r2, 1)), str) and cells[(r2, 1)].strip() == "Plano":
                cells[(r2, 1)] = "-0.00"
    if not foto:
        # 无 Sphs 标签的矩阵（如 1.499）角格补 1
        for hr in range(p["L"] + 1, max((r for r, _ in cells), default=0) + 1):
            v1 = cells.get((hr, 1))
            if v1 is not None and not (isinstance(v1, str) and not v1.strip()):
                continue
            has_total = any(isinstance(cells.get((hr, c)), str) and
                            "total" in cells[(hr, c)].lower() for c in range(2, right + 1))
            nums = sum(1 for c in range(2, right + 1)
                       if isinstance(cells.get((hr, c)), (int, float)) or
                       (isinstance(cells.get((hr, c)), str) and
                        re.fullmatch(r"-?\d+(\.\d+)?", cells[(hr, c)].strip())))
            if nums < 3:
                continue
            if has_total and (v1 is None or (isinstance(v1, str) and len(v1) >= 2)):
                continue
            cells[(hr, 1)] = 1
    if foto and sh != 0:
        cells[(p["H_out"], 1)] = 1

    # 品名落位
    if p["L"] and u9:
        cells[(p["L"], 1)] = u9
    notes = dia_notes(src_ws, p, rmap)
    if foto:
        # FOTO 第二块没有 Dia 文字，直径取表顶 65/70 的第二个值
        u9b = foto_u9(cust, src_ws, which=1)
        second_headers = []
        for hr in sorted(r for r, c in cells if c == 1 and r > p["L"] + 2):
            v1 = cells.get((hr, 1))
            if v1 is None or (isinstance(v1, str) and not re.fullmatch(r"-?\d+(\.\d+)?", v1.strip())):
                nums = sum(1 for c in range(2, right + 1)
                           if isinstance(cells.get((hr, c)), (int, float)) or
                           (isinstance(cells.get((hr, c)), str) and
                            re.fullmatch(r"-?\d+(\.\d+)?", cells[(hr, c)].strip())))
                if nums >= 3:
                    second_headers.append(hr)
        for hr in second_headers:
            if u9b:
                cells[(hr - 1, 1)] = u9b
            if sh != 0:
                cells[(hr, 1)] = 1
    elif u9 and notes:
        first_tr, first_txt = notes[0]
        target = p["L"] if first_tr <= p["L"] + 1 else first_tr + 1
        m = re.search(r"\d+", first_txt)
        u9_first = resolve_u9(cust, name_map, m.group() if m else None,
                              hint=src_ws.title) or u9
        cells[(target, 1)] = u9_first + (first_txt if p["add_dia"] else "")
        for tr, txt in notes[1:]:
            cur = cells.get((tr, 1))
            nr = tr if (cur is None or (isinstance(cur, str) and not cur.strip())) else tr + 1
            old = cells.get((nr, 1))
            free = old is None or (isinstance(old, str) and
                                   any(k in old.lower() for k in MATRIX_LABELS))
            if nr > target and free:
                m = re.search(r"\d+", txt)
                cand = resolve_u9(cust, name_map, m.group() if m else None,
                                  hint=src_ws.title) or u9
                cells[(nr, 1)] = cand + (txt if p["add_dia"] else "")

    if not foto and u9:
        # 第二块没有 Dia 文字时，按第二个矩阵表头回填品名
        for hr in sorted(r for r, c in cells if c == 1 and r > p["L"] + 2):
            v1 = cells.get((hr, 1))
            blankish = (v1 is None or v1 == 1 or (isinstance(v1, str) and not v1.strip()))
            sph_label = isinstance(v1, str) and ("Sphs" in v1 or v1.strip().upper() == "SPH")
            if not blankish and not sph_label:
                continue
            nums = sum(1 for c in range(2, right + 1)
                       if isinstance(cells.get((hr, c)), (int, float)) or
                       (isinstance(cells.get((hr, c)), str) and
                        re.fullmatch(r"-?\d+(\.\d+)?", cells[(hr, c)].strip())))
            if nums < 3:
                continue
            nr = hr - 1
            old_name = cells.get((nr, 1))
            occupied = (old_name is not None and
                        not (isinstance(old_name, str) and
                             (not old_name.strip() or
                              any(k in old_name.lower() for k in MATRIX_LABELS))))
            if occupied:
                continue
            dia_txt = None
            for c in range(1, right + 1):
                v = cells.get((nr, c))
                if isinstance(v, str) and re.search(r"\d+\s*mm", v, re.I):
                    dia_txt = v.strip()
                    break
            dno = re.search(r"\d+", dia_txt).group() if dia_txt else None
            cand = resolve_u9(cust, name_map, dno, hint=src_ws.title) or u9
            cells[(nr, 1)] = cand + (dia_txt if p["add_dia"] and dia_txt else "")

    # 生成格（U9 品名、角格等）借用对应原单格的格式，保证框线/换行/字体一致
    reverse_rows = {}
    for sr, tr in rmap.items():
        if tr is not None:
            reverse_rows.setdefault(tr, sr)
    for key in cells:
        if key in styles:
            continue
        r, c = key
        sr = reverse_rows.get(r)
        sc = c - sh
        def snap(src_cell):
            return (copy(src_cell.font), copy(src_cell.fill), copy(src_cell.border),
                    copy(src_cell.alignment), src_cell.number_format,
                    copy(src_cell.protection))
        if sr is not None and 1 <= sc <= src_ws.max_column:
            styles[key] = snap(src_ws.cell(sr, sc))
        elif sr is not None:
            styles[key] = snap(src_ws.cell(sr, 1))

    # 合并单元格：按行映射与列平移迁移原单的合并区域
    merges = []
    wrap_ranges = []

    def mapped_row(r):
        v = rmap.get(r)
        return v if v is not None else r + off

    for rng in src_ws.merged_cells.ranges:
        r1, r2 = mapped_row(rng.min_row), mapped_row(rng.max_row)
        c1, c2 = rng.min_col + sh, rng.max_col + sh
        if c1 < 1 or c2 < c1 or (r1 == r2 and c1 == c2):
            continue
        # 基片成品会拆掉 A 列相邻两行的竖合并，只保留横向分区合并
        if (not foto and p["has_landing"] and c1 == 1 and c2 == 1 and
                max(r1, r2) > min(r1, r2)):
            continue
        # 汇总行内容会删除，但其合并骨架仍按原偏移保留到成品
        top, bottom = min(r1, r2), max(r1, r2)
        merges.append(f"{get_column_letter(c1)}{top}:"
                      f"{get_column_letter(c2)}{bottom}")
        has_wrap = any(
            src_ws.cell(rr, cc).alignment is not None and
            src_ws.cell(rr, cc).alignment.wrap_text
            for rr in range(rng.min_row, rng.max_row + 1)
            for cc in range(rng.min_col, rng.max_col + 1)
        )
        if has_wrap or (foto and top < p["H_out"]):
            wrap_ranges.append((top, bottom, c1, c2))

    heights = {}
    for sr, tr in rmap.items():
        if tr is None:
            continue
        dim = src_ws.row_dimensions.get(sr)
        if dim is not None and dim.height is not None:
            heights[tr] = dim.height

    meta = dict(p)
    meta.update({"u9": u9, "cells_count": len(cells),
                 "_styles": styles, "_merges": merges,
                 "_wrap_ranges": wrap_ranges, "_heights": heights})
    return cells, meta


def write_output(sheets, out, dry_run=False):
    if not sheets:
        print("没有可输出的 RX 基片表，不写文件。")
        return
    wb = Workbook()
    wb.remove(wb.active)
    for name, (cells, meta) in sheets.items():
        ws = wb.create_sheet(title=name[:31])
        for (r, c), v in cells.items():
            cell = ws.cell(r, c)
            cell.value = v
            st = meta.get("_styles", {}).get((r, c))
            if st is not None:
                font, fill, border, alignment, number_format, protection = st
                cell.font = font
                cell.fill = fill
                cell.border = border
                cell.alignment = alignment
                cell.number_format = number_format
                cell.protection = protection
        for r, h in meta.get("_heights", {}).items():
            ws.row_dimensions[r].height = h
        for rng in meta.get("_merges", []):
            try:
                ws.merge_cells(rng)
            except Exception:
                pass
        for top, bottom, c1, c2 in meta.get("_wrap_ranges", []):
            anchor = ws.cell(top, c1)
            al = copy(anchor.alignment) if anchor.alignment is not None else None
            if al is None:
                from openpyxl.styles import Alignment
                al = Alignment()
            al.wrap_text = True
            anchor.alignment = al
            # 合并区内部单元格需要直接复制样式数组，wrapText 才能保留
            wrapped_style = copy(anchor._style)
            for rr in range(top, bottom + 1):
                for cc in range(c1, c2 + 1):
                    target = ws.cell(rr, cc)
                    if target is not anchor:
                        target._style = wrapped_style
    if not dry_run:
        wb.save(out)
        print(f"[已写出] {out}")


def default_output_path(src):
    """未指定 --out 时：原文件名 + _改.xlsx，与原单同目录。"""
    p = Path(src)
    return str(p.with_name(p.stem + "_改.xlsx"))


def main():
    ap = argparse.ArgumentParser(description="RX 基片纯生成器（不读模板）")
    ap.add_argument("--source", required=True)
    ap.add_argument("--mapping", required=True)
    ap.add_argument("--out", help="不传则输出为「原文件名_改.xlsx」")
    ap.add_argument("--only", help="只处理指定 sheet，逗号分隔")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    for p in (args.source, args.mapping):
        if not Path(p).exists():
            sys.exit(f"文件不存在：{p}")
    out = args.out or default_output_path(args.source)

    name_map = load_name_map(args.mapping)
    if Path(args.source).suffix.lower() == ".xls":
        if xls_to_workbook is None:
            sys.exit("读取 .xls 需要 xlrd：python -m pip install xlrd")
        src = xls_to_workbook(args.source)
    else:
        src = load_workbook(args.source, data_only=False)
    only = set(x.strip() for x in args.only.split(",")) if args.only else None
    info = analyze(src, name_map)
    # 先给每张表建行映射，供跨表公式改写使用
    rmap_by_sheet = {n: make_row_map(src[n], info[n]) for n in src.sheetnames
                     if not info[n].get("skip")}

    sheets = {}
    for name in src.sheetnames:
        if only and name not in only:
            continue
        cells, meta = generate(src[name], name_map, info, rmap_by_sheet)
        if cells is None:
            print(f"[{name}] 跳过：{meta.get('skip')}")
            continue
        sheets[name] = (cells, meta)
        print(f"[{name}] H={meta['H']}->{meta['H_out']} 列移={meta['cshift']} "
              f"品名={meta['u9']} 格数={meta['cells_count']}")

    write_output(sheets, out, args.dry_run)


if __name__ == "__main__":
    main()
