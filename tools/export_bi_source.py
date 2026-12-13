"""PSI → BI（数鲸）文件数据源上传表生成。

从飞书导出的 PSI 生成标准化 CSV，作为固定看板的数据源；每周换新 PSI 重跑一遍
再上传/更新数据源，看板设计不动。字段按数鲸《飞书表格数据源使用说明》的限制定制：
  - 列名只含中英文/数字/下划线，不重复、非空；纯数值单元格（无公式、无合并单元格）
  - 手动上传口径上限 20000 行 / 50 列 → 事实表超限自动按周拆 H1/H2 两张
  - 指标只存原始数：环比（WoW 等）用数鲸复合指标在平台端算，达成率建模时定义
  - 追溯列 generated_at / source_file 每行带生成时间和来源文件名

用法：
  .venv/bin/python -m tools.export_bi_source [--psi 数据/Poland PSI DB+Channel.xlsx] [--out 数据/bi_export] [--max-rows 20000]

输出（UTF-8 with BOM，Excel 直接打开不乱码）：
  psi_weekly_fact[_H1|_H2].csv  事实表：一周 × 渠道 × 机型一行，SO/ST/库存/预测四指标
  psi_db_stock.csv              DB 库存：一周 × 客户（AB/ALSO/IM）一行
  psi_roadmap.csv               Roadmap：项目 × 月份 × 状态事件
"""
import argparse
import datetime as dt
from pathlib import Path

import pandas as pd

from checks.structure_check import COL_C, COL_E, COL_LABEL, OTHERS, is_number, load
from psi_tool.paths import PSI_FILE
from tools.dashboard import OM, OP, db_stock
from tools.dashboard_pages import parse_psi_roadmap

METRICS = {"SO": "so_qty", "ST": "st_qty", "Channel Inventory Actual": "stock_qty", "SO FCST": "fcst_qty"}
SERIES_MAP = {"RM Note": "Redmi Note", "Redmi": "Redmi", "xiaomi": "Xiaomi", "POCO": "POCO",
              "pad": "Pad", "poco_pad": "Pad"}


def week_start(week, year=2026):
    return dt.date.fromisocalendar(year, week, 1).isoformat()


def collect_fact(psi_path):
    psi = load(psi_path)
    rows = {}
    for name in OM + OP:
        sh = psi[name]
        for r in range(1, sh.last_label_row + 1):
            lab = sh.get(r, COL_LABEL)
            if lab not in METRICS:
                continue
            others = sh.get(r, COL_C) in OTHERS
            if not others and r < sh.first_product:  # 小计行
                continue
            code = "Others" if others else sh.code(r)
            series = SERIES_MAP.get(str(sh.get(r, COL_C) or ""), str(sh.get(r, COL_C) or ""))
            pname = "Others" if others else sh.get(r, COL_E)
            for w in range(1, 53):
                v = sh.get(r, sh.week_col(w))
                if not is_number(v):
                    continue
                key = (w, name, code)
                d = rows.setdefault(key, dict(week_num=w, channel=name,
                                              channel_type="OM" if name in OM else "OP",
                                              psi_code=code, product_name=pname, series=series))
                d[METRICS[lab]] = float(v)
    out = []
    for d in rows.values():
        if any(d.get(m) for m in METRICS.values()):  # 四个指标全空/全 0 的行不存
            out.append(d)
    return pd.DataFrame(out)


def main():
    ap = argparse.ArgumentParser(description="生成数鲸文件数据源上传表")
    ap.add_argument("--psi", default=str(PSI_FILE))
    ap.add_argument("--out", default=str(Path("数据") / "bi_export"))
    ap.add_argument("--max-rows", type=int, default=20000, help="单表行数上限，超过按周拆 H1/H2")
    a = ap.parse_args()

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    src = Path(a.psi).name

    # 1) 事实表
    fact = collect_fact(a.psi)
    fact.insert(0, "week_start", fact["week_num"].map(week_start))
    for m in METRICS.values():
        fact[m] = fact.get(m, pd.Series(dtype=float)).fillna(0).astype(int)
    fact["generated_at"] = now
    fact["source_file"] = src
    fact = fact.sort_values(["week_num", "channel", "psi_code"]).reset_index(drop=True)

    files = []
    if len(fact) > a.max_rows:
        for tag, part in (("H1", fact[fact["week_num"] <= 26]), ("H2", fact[fact["week_num"] > 26])):
            f = out / f"psi_weekly_fact_{tag}.csv"
            part.to_csv(f, index=False, encoding="utf-8-sig")
            files.append((f, len(part)))
    else:
        f = out / "psi_weekly_fact.csv"
        fact.to_csv(f, index=False, encoding="utf-8-sig")
        files.append((f, len(fact)))

    # 2) DB 库存（聚到 周 × 客户）
    db = db_stock(a.psi).groupby(["w", "db"], as_index=False)["v"].sum()
    db = db.rename(columns={"w": "week_num", "db": "db_name", "v": "stock_qty"})
    db.insert(0, "week_start", db["week_num"].map(week_start))
    db = db[["week_start", "week_num", "db_name", "stock_qty"]]
    db["stock_qty"] = db["stock_qty"].astype(int)
    db["generated_at"] = now
    db["source_file"] = src
    f = out / "psi_db_stock.csv"
    db.to_csv(f, index=False, encoding="utf-8-sig")
    files.append((f, len(db)))

    # 3) Roadmap
    rm = [dict(project=m["series"] or "", psi_code=m["code"], series=m["sheet"],
               product_name=m["name"] or m["model"], month_start=t.isoformat(), event=ev)
          for m in parse_psi_roadmap(a.psi) for t, ev in m["events"]]
    rm = pd.DataFrame(rm, columns=["project", "psi_code", "series", "product_name", "month_start", "event"])
    rm["generated_at"] = now
    rm["source_file"] = src
    f = out / "psi_roadmap.csv"
    rm.to_csv(f, index=False, encoding="utf-8-sig")
    files.append((f, len(rm)))

    for f, n in files:
        print(f"{f}  {n} 行")
    print(f"事实表列数 {len(fact.columns)} / 上限 50；行数上限 {a.max_rows}")


if __name__ == "__main__":
    main()
