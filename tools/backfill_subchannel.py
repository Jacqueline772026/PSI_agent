"""从 PSI Reports 历史原始文件回填 subchannel.json 的子渠道数据（GG/ROLV/Auchan/MAX/KTR）。
用法：.venv/Scripts/python -m tools.backfill_subchannel [--weeks 36-47] [--psi "路径"]
"""
import argparse
import json
import re
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from psi_tool.mapping import Mapper, latest_ttl, resolve
from psi_tool.paths import DATA, HISTORY, MAPPING, PSI_FILE
from psi_tool.sources import load_config, load_source, normalize_key

CONFIG = Path(__file__).resolve().parent.parent / "config" / "sources.yaml"
# 子渠道来源 → (sources.yaml 的 key, PSI Reports 里的根目录)
SUB_SOURCES = [
    ("MICHAIN_SO", "Michain"),
    ("KTR", "OM Others"),
    ("MAX", "OM Others"),
    ("AUCHAN", "OM Others"),
]


def backfill_week(reports, cfg, mapper, week, sheet_codes, projects):
    """处理一周，返回 {code: {sub: {so, stock}}}。"""
    subs = {}
    for src_name, root in SUB_SOURCES:
        if src_name not in cfg:
            continue
        root = Path(reports) / root
        if not root.exists():
            continue
        res = load_source(root, src_name, cfg[src_name], week)
        if res.rows is None or len(res.rows) == 0:
            continue
        df = res.rows
        for _, row in df.iterrows():
            code, cat, via = mapper.lookup(row.get("key_type", ""), row.get("key", ""))
            if cat == "exclude":
                continue
            if cat == "others":
                code = "Others"
            elif code is None:
                code = "Others"
            else:
                code = resolve(code, row.get("name", ""), sheet_codes, projects)
            sub = str(row.get("sub", src_name))
            key = (code, sub)
            if key not in subs:
                subs[key] = {"so": 0, "stock": 0}
            subs[key]["so"] += int(row.get("so", 0) or 0)
            subs[key]["stock"] += int(row.get("stock", 0) or 0)
    return subs


def main():
    ap = argparse.ArgumentParser(description="从 PSI Reports 回填子渠道数据")
    ap.add_argument("--weeks", default="36-47", help="周范围，如 36-47 或 43,45,47")
    ap.add_argument("--psi", default=str(PSI_FILE))
    ap.add_argument("--reports", default=str(HISTORY), help="历史周报文件夹（里面有 Michain、OM Others）")
    ap.add_argument("--ttl-dir", default=str(DATA))
    a = ap.parse_args()

    # 解析周范围
    if "-" in a.weeks:
        lo, hi = a.weeks.split("-")
        weeks = list(range(int(lo), int(hi) + 1))
    else:
        weeks = [int(w) for w in a.weeks.split(",")]

    cfg = load_config(CONFIG)
    mapper = Mapper(latest_ttl(Path(a.ttl_dir)), MAPPING)

    # 从 PSI 表读 sheet_codes 和 projects（用于 resolve）
    from checks.structure_check import COL_C, COL_G, load as load_psi
    psi = load_psi(a.psi)
    sheet_codes = set()
    projects = {}
    for sh_name in ["Michain", "OM Others"]:
        if sh_name not in psi:
            continue
        sh = psi[sh_name]
        for r in sh.product_rows("SO"):
            c = sh.code(r)
            sheet_codes.add(c)
            proj = str(sh.get(r, COL_G)).replace(" ", "")
            projects.setdefault(proj, []).append(c)

    # 读现有 subchannel.json
    sc_path = DATA / "subchannel.json"
    data = {}
    if sc_path.exists():
        try:
            data = json.loads(sc_path.read_text(encoding="utf-8"))
        except Exception:
            data = {}

    for wk in weeks:
        wk_str = str(wk)
        if wk_str in data and data[wk_str]:
            print(f"W{wk}: 已有数据，跳过（{len(data[wk_str])} 个代码）")
            continue
        subs = backfill_week(a.reports, cfg, mapper, wk, sheet_codes, projects)
        if not subs:
            print(f"W{wk}: 没有子渠道数据")
            continue
        data.setdefault(wk_str, {})
        for (code, sub), v in subs.items():
            data[wk_str].setdefault(code, {})[sub] = v
        print(f"W{wk}: 回填 {len(subs)} 个 (code, sub) 组合")

    sc_path.parent.mkdir(parents=True, exist_ok=True)
    sc_path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    total_weeks = len([w for w in data if data[w]])
    print(f"\n完成：subchannel.json 现有 {total_weeks} 周数据")


if __name__ == "__main__":
    main()
