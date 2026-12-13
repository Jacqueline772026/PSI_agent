"""公开市场 SO 波动归因：哪个渠道、哪个机型拉动了这周的涨跌，并给出归因草稿。

口径：同口径比较 = 只比两周都有实际数的 渠道×机型。某家没交周报（PSI 里还是公式 / 预测）时，
两周都不算它，不拿预测当实际。EURO 只交了平板时，平板照算（从 psi_tool.run 的待粘贴表里取）。

归因里的依据分三种，写在文字前面：
  【数据】PSI 里能直接看到的：促销价变了（MEX 页 Promo Price 是计划价，不一定等于渠道执行价）、断货、上周冲高回落
  【沿用】预实分析表里上周同事写的归因，这周还没人更新
  【待确认】数据解释不了，要问渠道
人工改写的归因放 W{周}/W{周}_归因.json（{代码: 文字}），优先用它。

用法：.venv/bin/python -m tools.so_review --week 49 --table "预实分析表.xlsx"
"""
import argparse
import html
import json
import re
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

from checks.structure_check import COL_LABEL, is_number, load
from psi_tool.paths import DATA, PSI_FILE, ROOT

OM = ["EURO", "MEX", "MSH", "X-KOM", "Michain", "OM Others"]
SUBS = {"Michain": ["GG", "ROLV"], "OM Others": ["Auchan", "KTR", "MAX"]}
SERIES = {"Redmi": "Redmi", "RM Note": "Redmi Note", "xiaomi": "Xiaomi", "POCO": "POCO", "pad": "Pad"}
ORDER = ["Redmi", "Redmi Note", "Xiaomi", "POCO", "Pad"]
PINK = "FBBFBC"  # 和预实分析表的条件格式同色：环比 < 0
KEY_DROP = 30  # 跌 / 涨这么多台以上算重点


def prices(psi):
    """{代码: {周: 促销价}}，来自 PSI MEX 页的 Promo Price 行。"""
    s, out = psi["MEX"], {}
    for r in range(1, len(s.rows) + 1 if hasattr(s, "rows") else 2000):
        try:
            if s.get(r, COL_LABEL) != "Promo Price" or not s.code(r):
                continue
        except IndexError:
            break
        out[s.code(r)] = {w: v for w in range(1, 53) if is_number(v := s.get(r, s.week_col(w))) and v > 0}
    return out


def collect(psi, week, paste=None):
    """(so, stock, meta, missing)。so/stock：{(渠道, 代码): {周: 数}}；missing：整页没填的 sheet。"""
    so, stock, meta, missing, partial = {}, {}, {}, [], []
    for name in OM:
        s = psi[name]
        n = 0
        for r in s.product_rows("SO"):
            c = s.code(r)
            if not c:
                continue
            vals = {w: v for w in range(1, week + 1) if is_number(v := s.get(r, s.week_col(w)))}
            n += week in vals
            so[name, c] = vals
            e = str(s.get(r, 4) or "")
            ser = SERIES.get(str(s.get(r, 2) or "").strip()) or meta.get(c, {}).get("series")
            if c not in meta or meta[c]["name"].startswith("=") or not meta[c]["name"]:
                meta[c] = dict(name=e, series=ser)
        for r in s.product_rows("Channel Inventory Actual"):
            if s.code(r):
                stock[name, s.code(r)] = {w: v for w in range(1, week + 1) if is_number(v := s.get(r, s.week_col(w)))}
        if n < 5:
            missing.append(name)
    return so, stock, meta, missing, partial


def fill_from_paste(so, stock, meta, missing, week, paste):
    """PSI 没填、但待粘贴表里有一部分（比如 EURO 只来了平板）：只取平板。"""
    done = []
    if not paste or not Path(paste).exists():
        return done
    book = pd.read_excel(paste, sheet_name=None)
    for name in missing:
        if name != "EURO" or name not in book:
            continue
        for _, r in book[name].iterrows():
            c = str(r["代码"])
            if meta.get(c, {}).get("series") == "Pad":
                so.setdefault((name, c), {})[week] = int(r["W%d SO" % week] or 0)
                stock.setdefault((name, c), {})[week] = int(r["W%d 库存" % week] or 0)
                done.append(c)
    return done


def split_subs(so, week):
    """Michain / OM Others 拆成 GG、ROLV、Auchan、KTR、MAX（两周拆出来的合计都对得上 PSI 才拆）。"""
    f = DATA / "subchannel.json"
    raw = json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}
    get = lambda w, c, k: (raw.get(str(w), {}).get(c, {}).get(k) or {}).get("so", 0)
    out = {}
    for (ch, c), vals in so.items():
        subs = SUBS.get(ch)
        if subs and all(w in vals and sum(get(w, c, k) for k in subs) == vals[w] for w in (week - 1, week)):
            for k in subs:
                out[k, c] = {w: get(w, c, k) for w in range(week - 4, week + 1)}
        else:
            out[ch, c] = vals
    return out


def old_notes(table, week):
    """预实分析表 26W{week} 页每行：(代码, AW 波动, AX 归因)，按行号。"""
    if not table:
        return {}, {}
    wb = openpyxl.load_workbook(table, read_only=True)
    ws = wb[f"26W{week}"]
    ws.reset_dimensions()
    rows = list(ws.iter_rows(min_row=1, max_row=80, values_only=True))
    wow = next((i for i, v in enumerate(rows[2]) if isinstance(v, str) and re.match(rf"WK{week}/", v)), None)
    lines = {i + 1: r[0] for i, r in enumerate(rows) if r and r[0]}
    notes = {}
    for i, r in enumerate(rows):
        if wow and r and r[0] and len(r) > wow + 2 and isinstance(r[wow + 2], str) and len(r[wow + 2]) > 2:
            notes[r[0]] = r[wow + 2]
    return lines, notes


def n0(x):
    return f"{x:,.0f}"


def analyse(psi, week, paste=None, table=None, manual=None):
    so, stock, meta, missing, partial = collect(psi, week)
    filled = fill_from_paste(so, stock, meta, missing, week, paste)
    price = prices(psi)
    full_prev = {}
    for (ch, c), v in so.items():
        full_prev[c] = full_prev.get(c, 0) + v.get(week - 1, 0)
    ch_so = split_subs(so, week)
    lines, notes = old_notes(table, week)
    manual = manual or {}
    rows = {}
    for (ch, c), v in ch_so.items():
        if week not in v or week - 1 not in v:
            continue
        a, b = v[week - 1], v[week]
        m = rows.setdefault(c, dict(code=c, name=meta[c]["name"], series=meta[c]["series"], prev=0, cur=0, ch=[]))
        if m["name"].startswith("=") or not m["name"]:
            m["name"] = c
        m["prev"] += a
        m["cur"] += b
        if a or b:
            base = [v[w] for w in range(week - 4, week - 1) if w in v]
            parent = next((p for p, ks in SUBS.items() if ch in ks), ch)
            st = stock.get((parent, c), {})
            m["ch"].append(dict(ch=ch, prev=a, cur=b, diff=b - a, base=sum(base) / len(base) if base else None,
                                base_n=len(base), stock=st.get(week), stock_prev=st.get(week - 1)))
    for c, m in rows.items():
        m["diff"], m["full_prev"] = m["cur"] - m["prev"], full_prev.get(c, 0)
        m["pct"] = m["diff"] / m["prev"] if m["prev"] else None
        m["ch"].sort(key=lambda x: (x["diff"] * (1 if m["diff"] < 0 else -1), -abs(x["diff"])))
        p = price.get(c, {})
        m["price"] = (p.get(week - 1), p.get(week))
        m["move"] = move_text(m, week)
        m["why"] = manual.get(c) or why_text(m, week, notes.get(c))
        m["pink"] = m["diff"] < 0
        m["key"] = abs(m["diff"]) >= KEY_DROP
    return dict(week=week, rows=rows, missing=missing, filled=filled, lines=lines, notes=notes, manual=manual)


def move_text(m, week, top=3):
    """你的写法：渠道：上周→本周（差）。先列和合计同方向的，再补一个反方向大的。"""
    if not m["diff"] and not any(x["diff"] for x in m["ch"]):
        return ""
    sign = -1 if m["diff"] < 0 else 1
    limit = max(3, abs(m["diff"]) * 0.08)
    same = [x for x in m["ch"] if x["diff"] * sign >= limit][:top]
    other = sorted([x for x in m["ch"] if -x["diff"] * sign >= max(10, limit)], key=lambda x: -abs(x["diff"]))[:1]
    return "；".join(f"{x['ch']}：{n0(x['prev'])}(w{week - 1})→{n0(x['cur'])}(w{week})，{x['diff']:+,.0f}" for x in same + other)


def why_text(m, week, old=None):
    """按数据推归因；解释不了就写待确认。"""
    if abs(m["diff"]) < 10:
        return f"【沿用】{old}" if old else ""
    out, (p0, p1) = [], m["price"]
    down = m["diff"] < 0
    if p0 and p1 and p0 != p1 and (p1 > p0) == down:
        out.append(f"【数据】PSI 计划促销价 {p0:.0f}→{p1:.0f}，{'收促' if down else '加促'}")
    for x in m["ch"]:
        if abs(x["diff"]) < max(5, abs(m["diff"]) * 0.15) or (x["diff"] < 0) != down:
            continue
        if down and x["stock"] is not None and x["stock"] <= max(5, x["prev"] * 0.3) and x["ch"] not in sum(SUBS.values(), []):
            out.append(f"【数据】{x['ch']} 快断货（库存 {x['stock']:.0f}，上周卖 {x['prev']:.0f}）")
        elif down and x["base_n"] >= 3 and x["prev"] >= 30 and x["base"] and x["prev"] >= 2 * x["base"]:
            out.append(f"【数据】{x['ch']} 上周冲高（前 3 周均 {x['base']:.0f}），本周回落")
    if not out:
        if p0 and p1 and p0 != p1 and (p1 < p0) == down:
            out.append(f"【待确认】PSI 计划促销价 {p0:.0f}→{p1:.0f}，和销量方向相反，渠道可能没按计划调价")
        elif p0 and p1 and p0 == p1:
            out.append(f"【待确认】PSI 计划促销价没变（{p0:.0f}）、库存够，{'跌' if down else '涨'}因数据看不出来")
        else:
            out.append("【待确认】PSI 没有这款的促销价，要问渠道")
    if old:
        out.append(f"【沿用】{old}")
    return "；".join(out[:3])


def by_series(res):
    out = []
    groups = [("手机合计", ORDER[:4])] + [(s, [s]) for s in ORDER]
    for label, sers in groups:
        ms = [m for m in res["rows"].values() if m["series"] in sers]
        a, b = sum(m["prev"] for m in ms), sum(m["cur"] for m in ms)
        ch = {}
        for m in ms:
            for x in m["ch"]:
                d = ch.setdefault(x["ch"], dict(prev=0, cur=0, models=[]))
                d["prev"] += x["prev"]
                d["cur"] += x["cur"]
                d["models"].append((m["name"], m["code"], x["prev"], x["cur"]))
        rank = sorted(ch.items(), key=lambda kv: -abs(kv[1]["cur"] - kv[1]["prev"]))
        full = sum(m["full_prev"] for m in ms)
        out.append(dict(series=label, prev=a, cur=b, diff=b - a, pct=(b - a) / a if a else None, full_prev=full, ch=[
            dict(ch=k, prev=v["prev"], cur=v["cur"], diff=v["cur"] - v["prev"],
                 top=sorted(v["models"], key=lambda t: -abs(t[3] - t[2]) if (t[3] - t[2]) * (v["cur"] - v["prev"]) > 0 else 0)[:2])
            for k, v in rank if v["cur"] != v["prev"]]))
    return out


def series_text(s, top=3):
    return "；".join(f"{x['ch']} {n0(x['prev'])}→{n0(x['cur'])}（{x['diff']:+,.0f}：" + "、".join(
        f"{c} {b - a:+,.0f}" for _, c, a, b in x["top"] if a != b) + "）" for x in s["ch"][:top])


def sorted_rows(res):
    return sorted((m for m in res["rows"].values() if m["prev"] or m["cur"]),
                  key=lambda m: (ORDER.index(m["series"]) if m["series"] in ORDER else 9, m["diff"]))


def scope_text(res):
    if not res["missing"]:
        return "六家都有实际数"
    t = "、".join(res["missing"])
    extra = "（平板有，已算进来；手机两周都不算）" if res["filled"] else "（两周都不算）"
    return f"{t} 本周没有实际数{extra}，环比是同口径，不含预测"


def page(res):
    """看板上的"本周波动归因"页。"""
    e, w = html.escape, res["week"]
    pct = lambda v: "—" if v is None else f"{v:+.0%}"
    sers = by_series(res)
    rows1 = "".join(f'<tr{" style=background:#fde8e7" if s["diff"] < 0 else ""}><td><b>{s["series"]}</b></td><td class="num">{n0(s["prev"])}</td>'
                    f'<td class="num">{n0(s["cur"])}</td><td class="num">{s["diff"]:+,.0f}</td><td class="num">{pct(s["pct"])}</td>'
                    f'<td style="white-space:normal;min-width:380px">{e(series_text(s))}<div style="margin-top:4px">{e(res["manual"].get(s["series"], "")).replace("【", "<b>【").replace("】", "】</b>")}</div></td></tr>' for s in sers)

    def model_rows(ms):
        return "".join(
            f'<tr><td><b>{e(m["name"])}</b><div class="code">{e(m["code"])}</div></td><td>{m["series"]}</td><td class="num">{n0(m["prev"])}</td>'
            f'<td class="num">{n0(m["cur"])}</td><td class="num"{" style=background:#" + PINK + ";color:#1f2329" if m["diff"] < 0 else ""}>{m["diff"]:+,.0f}<br>{pct(m["pct"])}</td>'
            f'<td style="white-space:normal;min-width:260px">{e(m["move"]).replace("；", "<br>")}</td>'
            f'<td style="white-space:normal;min-width:280px">{e(m["why"]).replace("；【", "<br>【")}</td></tr>' for m in ms)
    allm = [m for m in res["rows"].values() if m["series"] in ORDER]
    down = sorted([m for m in allm if m["diff"] < 0 and m["key"]], key=lambda m: m["diff"])
    up = sorted([m for m in allm if m["diff"] > 0 and m["key"]], key=lambda m: -m["diff"])
    rest = [m for m in sorted_rows(res) if not m["key"] and (m["diff"] < 0)]
    head = f'<thead><tr><th>机型</th><th>系列</th><th class="num">W{w - 1}</th><th class="num">W{w}</th><th class="num">差</th><th>哪个渠道</th><th>归因草稿</th></tr></thead>'
    tbl = lambda ms: f'<div class="scroll"><table>{head}<tbody>{model_rows(ms) or "<tr><td colspan=7>没有</td></tr>"}</tbody></table></div>'
    return (f'<div class="card"><h2>W{w} 公开市场波动归因</h2><p class="hint">口径：{e(scope_text(res))}。粉色 = 环比下滑，和预实分析表一致。'
            f'归因前的标签：【数据】PSI 里能看到（促销价是计划价，执行价要核对）；【沿用】上周同事写的；【待确认】要问渠道。</p>'
            f'<div class="scroll"><table><thead><tr><th>品类</th><th class="num">W{w - 1}</th><th class="num">W{w}</th><th class="num">差</th><th class="num">环比</th><th>哪个渠道、哪个机型影响最大，以及归因</th></tr></thead><tbody>{rows1}</tbody></table></div></div>'
            f'<div class="card"><h2>重点下滑（少 {KEY_DROP} 台以上）</h2>{tbl(down)}</div>'
            f'<div class="card"><h2>重点上涨（多 {KEY_DROP} 台以上）</h2>{tbl(up)}</div>'
            f'<div class="card"><details><summary>其他粉色机型（{len(rest)} 个，跌幅不到 {KEY_DROP} 台）</summary>{tbl(rest)}</details></div>')


def load_review(psi, week, table=None):
    folder = ROOT / f"W{week}"
    f = folder / f"W{week}_归因.json"
    manual = json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}
    return analyse(psi, week, folder / "工具结果" / f"W{week}_paste.xlsx", table, manual)


HEAD = PatternFill("solid", fgColor="F0F0F0")


def sheet(wb, title, header, rows, widths, pink=None):
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), HEAD
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate(widths):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    if pink:
        for row in ws.iter_rows(min_row=2):
            if is_number(v := row[pink - 1].value) and v < 0:
                row[pink - 1].fill = PatternFill("solid", fgColor=PINK)
    ws.freeze_panes = "A2"
    return ws


def write_xlsx(res, path):
    w, wb = res["week"], openpyxl.Workbook()
    wb.remove(wb.active)
    ser = {s["series"]: s for s in by_series(res)}
    sheet(wb, "品类归因", ["品类", f"W{w - 1}", f"W{w}", "差", "环比", "哪个渠道、哪个机型影响最大", "归因草稿"],
          [(s["series"], s["prev"], s["cur"], s["diff"], s["pct"], series_text(s, 4), res["manual"].get(s["series"], "")) for s in ser.values()],
          [14, 9, 9, 9, 9, 80, 70], pink=4)
    for c in wb["品类归因"]["E"][1:]:
        c.number_format = "+0%;-0%"
    if res["lines"]:  # 和预实分析表行号一一对应，两列能整块粘过去
        ws = sheet(wb, "粘贴到预实表", [f"预实表 26W{w} 的 A 列", f"W{w - 1}（同口径）", f"W{w}（同口径）", "差", "粘到 AW：渠道波动", "粘到 AX：归因草稿"], [], [22, 12, 12, 9, 70, 80])
        total = {"Redmi TTL": "Redmi", "RM Note TTL": "Redmi Note", "Xiaomi TTL": "Xiaomi", "POCO TTL": "POCO", "Pad TTL": "Pad"}
        for r in range(2, max(res["lines"]) + 1):
            a = res["lines"].get(r)
            m, s = res["rows"].get(a), ser.get(total.get(a, ""))
            vals = ([a, m["prev"], m["cur"], m["diff"], m["move"], m["why"]] if m else
                    [a, s["prev"], s["cur"], s["diff"], series_text(s), res["manual"].get(s["series"], "")] if s else [a])
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if j == 4 and is_number(v) and v < 0:
                    c.fill = PatternFill("solid", fgColor=PINK)
    ms = [m for m in sorted_rows(res) if m["series"]]
    sheet(wb, "机型归因", ["系列", "机型", "代码", f"W{w - 1}", f"W{w}", "差", "环比", "渠道波动", "归因草稿", f"促销价 W{w - 1}→W{w}"],
          [(m["series"], m["name"], m["code"], m["prev"], m["cur"], m["diff"], m["pct"], m["move"], m["why"],
            f"{m['price'][0]:.0f}→{m['price'][1]:.0f}" if all(m["price"]) else "") for m in ms], [12, 22, 18, 9, 9, 9, 9, 60, 70, 16], pink=6)
    for c in wb["机型归因"]["G"][1:]:
        c.number_format = "+0%;-0%"
    sheet(wb, "渠道明细", ["系列", "机型", "代码", "渠道", f"W{w - 1}", f"W{w}", "差", "前 3 周均", f"W{w} 库存（Michain、OM Others 是整家）"],
          [(m["series"], m["name"], m["code"], x["ch"], x["prev"], x["cur"], x["diff"], round(x["base"]) if x["base"] is not None else "", x["stock"])
           for m in ms for x in m["ch"]], [12, 22, 18, 12, 9, 9, 9, 11, 18], pink=7)
    wb.save(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--week", type=int, required=True)
    ap.add_argument("--psi", default=str(PSI_FILE))
    ap.add_argument("--table", help="预实分析表 xlsx：给了就按它的行号出可粘贴列，并沿用上周归因")
    a = ap.parse_args()
    res = load_review(load(a.psi), a.week, a.table)
    out = ROOT / f"W{a.week}"
    out.mkdir(exist_ok=True)
    path = out / f"W{a.week}_SO波动归因.xlsx"
    write_xlsx(res, path)
    print(path)
    print(scope_text(res))
    for s in by_series(res):
        print(s["series"], s["prev"], s["cur"], f"{s['diff']:+.0f}", "" if s["pct"] is None else f"{s['pct']:+.0%}", "｜", series_text(s))


if __name__ == "__main__":
    main()
