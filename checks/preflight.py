"""出看板 / 交数之前的检查：哪家没填、是不是整页照抄了上周、原始文件有没有因为日期不对被跳过。

  - check_dashboard()：看板用。SO 或库存没填的页算"拦下"，其余只提醒
  - repeated()：某页某指标和上一周一模一样（整列照抄，多半是公式转数值时贴错了列）
  - record_run() / run_gaps()：psi_tool.run 把"跳过了文件"的页记到 数据/跳过文件记录.json，
    看板再看 PSI 里填的是不是还是缺了那个文件的数
"""
import json

from checks.structure_check import COL_LABEL, OM_SHEETS, OP_SHEETS, is_number
from psi_tool.paths import DATA

ACTUAL = "Channel Inventory Actual"
GAPS_FILE = DATA / "跳过文件记录.json"
MIN_CELLS = 5  # 至少这么多格是手填数字才算填了
MIN_REPEAT = 3  # 至少这么多个代码有量，完全相同才算照抄


def column_values(sheet, label, week):
    """{代码: 数}，只取手填的数字（公式 = 没填）。"""
    c, out = sheet.week_col(week), {}
    for r in sheet.product_rows(label):
        v = sheet.get(r, c)
        if is_number(v) and sheet.code(r):
            out[sheet.code(r)] = v
    return out


def repeated(sheet, label, week):
    """这一周整列和上一周完全相同时返回合计，否则 None。"""
    if week < 2:
        return None
    cur, prev = column_values(sheet, label, week), column_values(sheet, label, week - 1)
    common = set(cur) & set(prev)
    if sum(1 for k in common if cur[k]) < MIN_REPEAT or any(cur[k] != prev[k] for k in common):
        return None
    return sum(cur.values())


def sheet_total(sheet, label, week):
    """含 Others 的合计。"""
    c = sheet.week_col(week)
    rows = [r for r in sheet.others_rows if sheet.get(r, COL_LABEL) == label] + list(sheet.product_rows(label))
    return sum(v for v in (sheet.get(r, c) for r in rows) if is_number(v))


def record_run(week, gaps):
    """gaps：{sheet: dict(why=[...], so=工具合计, stock=工具合计)}；没有就把这一周的旧记录清掉。"""
    data = json.loads(GAPS_FILE.read_text(encoding="utf-8")) if GAPS_FILE.exists() else {}
    if gaps:
        data[str(week)] = gaps
    elif data.pop(str(week), None) is None:
        return
    GAPS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def run_gaps(psi, week):
    """跑工具时有文件被跳过、而且 PSI 里填的还是缺了那部分的数。"""
    if not GAPS_FILE.exists():
        return []
    gaps = json.loads(GAPS_FILE.read_text(encoding="utf-8")).get(str(week), {})
    return [f"{name}：{'；'.join(g['why'])}。PSI 里填的还是缺了这部分的数" for name, g in gaps.items()
            if sheet_total(psi[name], "SO", week) == g["so"] and sheet_total(psi[name], ACTUAL, week) == g["stock"]]


def check_dashboard(psi, week):
    """返回 (要拦下的, 只提醒的)。"""
    block, warn = [], []
    for name in OM_SHEETS + OP_SHEETS:
        s = psi[name]
        for label, word in (("SO", "SO"), (ACTUAL, "库存")):
            if len(column_values(s, label, week)) < MIN_CELLS:
                block.append(f"{name}：W{week} 的{word}还没填")
            elif repeated(s, label, week) is not None:
                block.append(f"{name}：W{week} 的{word}和 W{week - 1} 整列一样，像是贴了上周的数")
        st = repeated(s, "ST", week)
        if st is not None:
            warn.append(f"{name}：W{week} 的 ST 和 W{week - 1} 整列一样（合计 {st:.0f}），像是贴了上周的数")
    return block + run_gaps(psi, week), warn
