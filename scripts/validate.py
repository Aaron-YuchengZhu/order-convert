"""对比纯规则生成的 RX 基片成品与已知成品，定位剩余差异。"""
import argparse
import sys
from pathlib import Path

from openpyxl import load_workbook

from rx_generator import analyze, generate, load_name_map, make_row_map


def norm(v):
    if v is None:
        return ""
    return str(v)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    ap.add_argument("--finished", required=True)
    ap.add_argument("--mapping", required=True)
    ap.add_argument("--only", default="")
    ap.add_argument("--limit", type=int, default=25)
    args = ap.parse_args()

    name_map = load_name_map(args.mapping)
    src = load_workbook(args.source, data_only=False)
    dst = load_workbook(args.finished, data_only=False)
    only = set(x.strip() for x in args.only.split(",")) if args.only else None
    info = analyze(src, name_map)
    rmap_by_sheet = {n: make_row_map(src[n], info[n]) for n in src.sheetnames
                     if not info[n].get("skip")}

    total_same = total_diff = 0
    for name in src.sheetnames:
        if only and name not in only:
            continue
        if name not in dst.sheetnames:
            print(f"[{name}] 成品缺 sheet")
            continue
        cells, meta = generate(src[name], name_map, info, rmap_by_sheet)
        if cells is None:
            print(f"[{name}] 跳过: {meta.get('skip')}")
            continue
        fws = dst[name]
        fcells = {}
        for row in fws.iter_rows():
            for c in row:
                if c.value is not None:
                    fcells[(c.row, c.column)] = c.value
        keys = set(cells) | set(fcells)
        diff = []
        for k in sorted(keys):
            a, b = norm(cells.get(k)), norm(fcells.get(k))
            if a != b:
                diff.append((k, a, b))
        same = len(keys) - len(diff)
        total_same += same
        total_diff += len(diff)
        print(f"\n[{name}] H={meta['H']} L={meta['L']} off={meta['offset']} 同={same} 差={len(diff)}")
        for (r, c), a, b in diff[:args.limit]:
            print(f"  R{r}C{c}: 生成={a!r} | 成品={b!r}")
        if len(diff) > args.limit:
            print(f"  ... 还有 {len(diff)-args.limit} 处")
    print(f"\n总计 同={total_same} 异={total_diff}")


if __name__ == "__main__":
    main()
