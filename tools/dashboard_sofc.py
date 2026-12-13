"""SO 预实分析页（Pope 要求）：近 8 周任意周回看 + 可编辑备注 + 渠道矩阵 + 归因工作台。"""
import json as _json

import pandas as pd

from psi_tool.paths import DATA

OM = ["EURO", "MEX", "MSH", "X-KOM", "Michain", "OM Others"]
SER_MAP = {"RM Note": "Redmi Note", "Redmi": "Redmi", "xiaomi": "Xiaomi", "POCO": "POCO", "pad": "Pad"}
SER_ORDER = ["Redmi", "Redmi Note", "Xiaomi", "POCO", "Pad"]
# 细分渠道：Michain → GG/ROLV，OM Others → Auchan/MAX/KTR；其余保持 sheet 名
SUB_CHANNELS = ["EURO", "MEX", "MSH", "X-KOM", "GG", "ROLV", "Auchan", "MAX", "KTR"]
SHEET_TO_SUBS = {"Michain": ["GG", "ROLV"], "OM Others": ["Auchan", "MAX", "KTR"]}
# subchannel.json 里的 sub 名 → 显示渠道名
SUB_NAME_MAP = {
    "EURO_TEL": "EURO", "EURO_TAB": "EURO",
    "MEX": "MEX", "MSH": "MSH",
    "X-KOM": "X-KOM", "XKOM_TAB": "X-KOM",
    "GG": "GG", "ROLV": "ROLV",
    "Auchan": "Auchan", "MAX": "MAX", "KTR": "KTR",
}
# 预实分析表追踪的机型（对齐手工表口径）
TRACKED_CODES = [
    "C3ZN3+64","P15AE4+128","LEEDSA4+128","LEEDSA4+256","O19AE8+256","O19AE6+128","SOMALIAAN4+64",
    "O168+256","O16U12+512","O68+256","O7E6+128","O7E8+256","P16U12+512","P16U8+256","P168+256",
    "P68+256","P176+128","P7E8+256","P19AE6+256","P19AE4+128","P196+256",
    "BRUSSELS8+512","BRUSSELS8+256","MOSCOW6+256","MOSCOW8+512",
    "P312+512","P116+512","O12U12+512","O12U12+1024","O12A12+512","P12U12+512","P12U12+1024","P12A12+512",
    "P1012+512","P10U12+512","P15AP8+256","O1012+512","O10U12+512",
    "LEEDSAP6+128","LEEDSAP8+256","MOSCOWP8+256","P16UP12+512","P16UP8+256","P17P8+256",
    "O84E8+256","O84E4+128","P838+256","P836+128","P8112+512","P828+256","P854+64","P83X6+128",
    "O84XE4+128","O828+256",
]


def _load_subchannel():
    """读 subchannel.json → {code: {display_sub: {week: so}}}。"""
    f = DATA / "subchannel.json"
    if not f.exists():
        return {}
    try:
        raw = _json.loads(f.read_text(encoding="utf-8"))
    except Exception:
        return {}
    out = {}
    for wk_str, codes in raw.items():
        wk = int(wk_str)
        for code, subs in codes.items():
            for sub, v in subs.items():
                display = SUB_NAME_MAP.get(sub, sub)
                if display not in SUB_CHANNELS:
                    continue
                out.setdefault(code, {}).setdefault(display, {})[wk] = v.get("so", 0)
    return out


def build_payload(d, week):
    """OM 机型 × 周 × 子渠道 全量矩阵 → JSON dict。"""
    so = d[(d.lab == "SO") & d.sheet.isin(OM) & (d.code != "Others")]
    fc = d[(d.lab == "预测") & d.sheet.isin(OM) & (d.code != "Others")]
    weeks_all = sorted(so.w.unique().tolist())
    if not weeks_all:
        return None
    seen = {}
    code_series = {}  # code → series（从 so 直接提取，避免 sort 里查 DataFrame）
    def _is_bad_name(n):
        return n.startswith("=") or not n or n.lower() == 'nan'
    for _, r in so.iterrows():
        code = r["code"]
        if not code or str(code) == 'nan':
            continue
        code = str(code)
        name = str(r["name"] or "")
        if code not in seen or _is_bad_name(seen[code]):
            seen[code] = name
        if code not in code_series:
            code_series[code] = str(r["series"] or "")
        if code not in code_series:
            code_series[code] = str(r["series"] or "")
    def _ser_order(code):
        s = SER_MAP.get(code_series.get(code, ""), code_series.get(code, ""))
        return SER_ORDER.index(s) if s in SER_ORDER else 99
    models = sorted(seen.keys(), key=lambda c: (_ser_order(c), c))
    so_piv = so.pivot_table(index="code", columns="w", values="v", aggfunc="sum").fillna(0)
    fc_piv = fc.pivot_table(index="code", columns="w", values="v", aggfunc="sum").fillna(0)
    # 子渠道数据
    sub_data = _load_subchannel()
    notes = {}
    notes_file = DATA / "看板备注.json"
    if notes_file.exists():
        try:
            notes = _json.loads(notes_file.read_text(encoding="utf-8"))
        except Exception:
            notes = {}
    payload = dict(week=int(week), weeksAll=weeks_all, serOrder=SER_ORDER, chNames=SUB_CHANNELS,
                   models=[], notes=notes, trackedCodes=TRACKED_CODES)
    for code in models:
        name = str(seen[code] or "")
        ser_raw = code_series.get(code, "")
        ser = SER_MAP.get(ser_raw, ser_raw)
        # 公式引用（如 =E714）或空值时，用代码当名称
        if name.startswith("=") or not name or name.lower() == 'nan':
            name = code
        so_w = {str(w): int(so_piv.loc[code, w]) if code in so_piv.index and w in so_piv.columns else 0
                for w in weeks_all}
        fc_w = {str(w): int(fc_piv.loc[code, w]) if code in fc_piv.index and w in fc_piv.columns else 0
                for w in weeks_all}
        # 渠道拆分：优先用 subchannel.json 的子渠道数据，没有则回退到 sheet 级
        ch_w = {s: {} for s in SUB_CHANNELS}
        sd = sub_data.get(code, {})
        for s in SUB_CHANNELS:
            if s in sd:
                for w, v in sd[s].items():
                    if w in weeks_all:
                        ch_w[s][str(w)] = v
        # 对没有子渠道数据的渠道（EURO/MEX/MSH/X-KOM），从 PSI extract 补
        code_so = so[so.code == code]
        if len(code_so):
            sheet_piv = code_so.pivot_table(index="sheet", columns="w", values="v", aggfunc="sum")
            sheet_to_sub = {"EURO": "EURO", "MEX": "MEX", "MSH": "MSH", "X-KOM": "X-KOM"}
            for sheet, sub in sheet_to_sub.items():
                if sheet in sheet_piv.index:
                    for w in weeks_all:
                        if w in sheet_piv.columns and not ch_w[sub].get(str(w)):
                            val = sheet_piv.loc[sheet, w]
                            ch_w[sub][str(w)] = int(val) if pd.notna(val) else 0
        payload["models"].append(dict(code=code, name=name, series=ser, so=so_w, fcst=fc_w, ch=ch_w))
    return payload


HTML_TEMPLATE = """
<div class="card">
  <h2>SO 预实分析（OM 公开市场）</h2>
  <p class="hint">按周回看任意 8 周窗口：切换下方周标签即可。数字可导出 CSV；备注直接点击单元格编辑，自动保存到浏览器（导出 JSON 可带走）。
  达成率 = SO ÷ SO FCST（PSI 预测口径 = GTM 预测）。红/绿底色 = 环比涨跌 ≥ 30%。
  「在售需观察」= 近 8 周有数据的机型；「老品退市」= 8 周无数据，B/C/D 可隐藏但 A 系列表和总表始终包含。</p>
  <div id="sofc-controls" style="margin:10px 0;display:flex;flex-wrap:wrap;gap:8px;align-items:center">
    <label>查看截至：</label>
    <select id="sofc-week" onchange="sofcRender(parseInt(this.value))"></select>
    <button onclick="sofcExportCSV()" style="padding:4px 12px;border:1px solid var(--border);border-radius:6px;background:var(--surface-1);cursor:pointer">导出 CSV</button>
    <button onclick="sofcExportNotes()" style="padding:4px 12px;border:1px solid var(--border);border-radius:6px;background:var(--surface-1);cursor:pointer">导出备注 JSON</button>
    <span class="hint" style="margin-left:auto" id="sofc-range-label"></span>
  </div>
</div>
<style>.sofc-chip{padding:3px 10px;border:1px solid var(--border);border-radius:12px;font-size:12px;cursor:pointer;user-select:none;display:inline-block}.sofc-chip.active{background:var(--series-1);color:#fff;border-color:var(--series-1)}
.sofc-fbtn{display:inline-block;cursor:pointer;color:var(--text-muted);font-size:10px;margin-left:3px;padding:1px 3px;border-radius:3px;user-select:none}.sofc-fbtn:hover{background:var(--surface-0);color:var(--series-1)}.sofc-fbtn.active{background:var(--series-1);color:#fff}
.sofc-fdrop{display:none;position:fixed;z-index:9999;background:#fff;border:1px solid var(--border);border-radius:8px;box-shadow:0 8px 32px rgba(0,0,0,0.18);padding:0;min-width:220px;max-height:380px}
html[data-theme=dark] .sofc-fdrop{background:#1e1e1e}
.sofc-fdrop.open{display:flex;flex-direction:column}
.sofc-fdrop .fbtns{display:flex;gap:4px;padding:8px 10px;border-bottom:1px solid var(--border);flex-shrink:0}
.sofc-fdrop .fbtns button{padding:3px 10px;border:1px solid var(--border);border-radius:4px;font-size:11px;background:var(--surface-1);cursor:pointer;white-space:nowrap}.sofc-fdrop .fbtns button:hover{background:var(--series-1);color:#fff}
.sofc-fdrop input[type=text]{margin:8px 10px 4px;padding:4px 8px;border:1px solid var(--border);border-radius:4px;font-size:12px;width:calc(100% - 24px);flex-shrink:0;box-sizing:border-box}
.sofc-fdrop .fdrop-list{flex:1;overflow-y:auto;padding:4px 6px;min-height:80px}
.sofc-fdrop label{display:flex;align-items:center;gap:6px;padding:4px 6px;font-size:12px;cursor:pointer;border-radius:4px}.sofc-fdrop label:hover{background:rgba(0,0,0,0.05)}
.sofc-agen{display:inline-flex;gap:0;margin-left:8px;border:1px solid var(--border);border-radius:12px;overflow:hidden}.sofc-agen span{padding:3px 12px;font-size:12px;cursor:pointer;user-select:none}.sofc-agen span.active{background:var(--series-1);color:#fff}</style>
<div class="card">
  <div style="margin:0 0 8px;display:flex;flex-wrap:wrap;gap:6px;align-items:center">
    <span style="font-size:12px;color:var(--text-secondary)">系列：</span>
    <span class="sofc-chip active" data-val="ALL" onclick="sofcToggleSeries(this)">ALL</span>
    <span class="sofc-chip" data-val="Redmi" onclick="sofcToggleSeries(this)">Redmi</span>
    <span class="sofc-chip" data-val="Redmi Note" onclick="sofcToggleSeries(this)">Redmi Note</span>
    <span class="sofc-chip" data-val="Xiaomi" onclick="sofcToggleSeries(this)">Xiaomi</span>
    <span class="sofc-chip" data-val="POCO" onclick="sofcToggleSeries(this)">POCO</span>
    <span class="sofc-chip" data-val="Pad" onclick="sofcToggleSeries(this)">Pad</span>
    <span class="sofc-agen" style="margin-left:12px">
      <span class="active" data-val="all" onclick="sofcToggleAge(this)">全部</span>
      <span data-val="active" onclick="sofcToggleAge(this)">🟢 在售需观察</span>
      <span data-val="eol" onclick="sofcToggleAge(this)">📦 老品退市（8周无数据）</span>
    </span>
    <input type="text" id="sofc-search" placeholder="搜索代码 / 产品名…" oninput="sofcRender(parseInt(document.getElementById('sofc-week').value))"
      style="padding:4px 8px;border:1px solid var(--border);border-radius:6px;font-size:12px;width:180px;margin-left:8px">
    <span class="hint" id="sofc-filter-count" style="margin-left:8px"></span>
  </div>
</div>
<div id="sofc-nav" style="position:sticky;top:0;z-index:100;background:var(--surface-0);padding:8px 0;border-bottom:1px solid var(--border);margin:10px 0;display:flex;flex-wrap:wrap;gap:6px">
  <span style="font-size:12px;color:var(--text-secondary);align-self:center">快速跳转：</span>
  <a href="#sofc-a" onclick="sofcJump('sofc-a');return false" style="padding:3px 10px;border:1px solid var(--border);border-radius:12px;font-size:12px;color:var(--text-primary);text-decoration:none">A 系列趋势</a>
  <a href="#sofc-b" onclick="sofcJump('sofc-b');return false" style="padding:3px 10px;border:1px solid var(--border);border-radius:12px;font-size:12px;color:var(--text-primary);text-decoration:none">B 机型明细</a>
  <a href="#sofc-c" onclick="sofcJump('sofc-c');return false" style="padding:3px 10px;border:1px solid var(--border);border-radius:12px;font-size:12px;color:var(--text-primary);text-decoration:none">C 归因</a>
  <a href="#sofc-d" onclick="sofcJump('sofc-d');return false" style="padding:3px 10px;border:1px solid var(--border);border-radius:12px;font-size:12px;color:var(--text-primary);text-decoration:none">D 渠道矩阵</a>
</div>
<style>.sofc-anchor{scroll-margin-top:50px}</style>
<script>function sofcJump(id){const el=document.getElementById(id);if(el)el.scrollIntoView({behavior:'smooth',block:'start'})}</script>
<div class="card sofc-anchor" id="sofc-a"><h2>A · 系列 × 周趋势</h2><div class="scroll" id="sofc-series"></div></div>
<div class="card sofc-anchor" id="sofc-b"><h2>B · 机型明细（按系列分块）</h2><div class="scroll" id="sofc-models"></div></div>
<div class="card sofc-anchor" id="sofc-c"><h2>C · 归因工作台</h2>
  <p class="hint">AI 归因推荐基于趋势/渠道拆分/FCST 自动生成，供参考；「我的归因」点击格子可编辑（自动保存）。待归因 = 环比异常但无备注的机型。</p>
  <div class="scroll" id="sofc-workbench"></div></div>
<div class="card sofc-anchor" id="sofc-d"><h2>D · 渠道检测矩阵
  <span class="sofc-agen" style="margin-left:12px;vertical-align:middle">
    <span class="active" data-val="flag" onclick="sofcToggleChMode(this)">仅看异常</span>
    <span data-val="all" onclick="sofcToggleChMode(this)">显示全部</span>
  </span></h2>
  <p class="hint">格子上方 = SO 台数，下方 = 环比百分比（红涨绿跌）。「仅看异常」= 环比变化 ≥ 30% 或 ≥ 200 台；「显示全部」= 筛选范围内的所有机型。</p>
  <div class="scroll" id="sofc-chmatrix"></div></div>
<script>
const SOFC = __JSON_BLOB__;
function sofcNotes() {
  try { return {...SOFC.notes, ...JSON.parse(localStorage.getItem('psi_sofc_notes')||'{}')} } catch(e) { return SOFC.notes }
}
function sofcSaveNote(code, txt) {
  const cur = JSON.parse(localStorage.getItem('psi_sofc_notes')||'{}');
  if (txt) cur[code]=txt; else delete cur[code];
  localStorage.setItem('psi_sofc_notes', JSON.stringify(cur));
}
// ---- 筛选：系列多选 + 在售/退市 + 代码搜索 ----
let sofcActiveSeries = new Set(['ALL']);
let sofcAgeFilter = 'all'; // 'all' | 'active' | 'eol'
let sofcChMode = 'flag'; // 'flag' 只看异常 | 'all' 显示全部
function sofcToggleAge(el) {
  sofcAgeFilter = el.dataset.val;
  el.parentElement.querySelectorAll('span').forEach(s => s.classList.toggle('active', s.dataset.val === sofcAgeFilter));
  sofcRender(parseInt(document.getElementById('sofc-week').value));
}
function sofcToggleChMode(el) {
  sofcChMode = el.dataset.val;
  el.parentElement.querySelectorAll('span').forEach(s => s.classList.toggle('active', s.dataset.val === sofcChMode));
  sofcRender(parseInt(document.getElementById('sofc-week').value));
}
function sofcIsActive(m) {
  // 近 8 周有 SO = 在售需观察；全程 8 周无量 = 老品退市
  const ws = sofcWeeks(parseInt(document.getElementById('sofc-week')?.value || SOFC.week));
  return ws.some(w => (m.so[String(w)]||0) > 0);
}
function sofcToggleSeries(el) {
  const val = el.dataset.val;
  if (val === 'ALL') {
    sofcActiveSeries = new Set(['ALL']);
  } else {
    sofcActiveSeries.delete('ALL');
    if (sofcActiveSeries.has(val)) sofcActiveSeries.delete(val);
    else sofcActiveSeries.add(val);
    if (sofcActiveSeries.size === 0) sofcActiveSeries = new Set(['ALL']);
  }
  document.querySelectorAll('.sofc-chip').forEach(c => c.classList.toggle('active', sofcActiveSeries.has(c.dataset.val)));
  sofcRender(parseInt(document.getElementById('sofc-week').value));
}
function sofcFilteredModels() {
  const search = (document.getElementById('sofc-search')?.value || '').toLowerCase().trim();
  return SOFC.models.filter(m => {
    if (!sofcActiveSeries.has('ALL') && !sofcActiveSeries.has(m.series)) return false;
    if (sofcAgeFilter === 'active' && !sofcIsActive(m)) return false;
    if (sofcAgeFilter === 'eol' && sofcIsActive(m)) return false;
    if (search && !(m.code.toLowerCase().includes(search) || (m.name||'').toLowerCase().includes(search))) return false;
    // 列筛选（代码/产品下拉勾选）
    if (sofcColFilters.code.size && !sofcColFilters.code.has(m.code)) return false;
    if (sofcColFilters.name.size && !sofcColFilters.name.has(m.name)) return false;
    return true;
  });
}
// ---- Excel 式列筛选（代码/产品列下拉勾选） ----
const sofcColFilters = {code: new Set(), name: new Set()};
function sofcInitColFilters() {
  document.querySelectorAll('#sofc-models table').forEach(tbl => {
    const ths = tbl.querySelectorAll('thead th');
    if (ths.length < 2) return;
    [['code', 0, '代码'], ['name', 1, '产品']].forEach(([col, idx, label]) => {
      const th = ths[idx];
      if (th.querySelector('.sofc-fbtn')) return;
      const btn = document.createElement('span');
      btn.className = 'sofc-fbtn' + (sofcColFilters[col].size ? ' active' : '');
      btn.textContent = sofcColFilters[col].size ? '▼*' : '▼';
      btn.title = '点击筛选' + label;
      btn.onclick = (e) => { e.stopPropagation(); sofcToggleColFilter(col, btn, label); };
      th.appendChild(btn);
    });
  });
}
function sofcToggleColFilter(col, btn, label) {
  document.querySelectorAll('.sofc-fdrop').forEach(d => d.remove());
  const drop = document.createElement('div');
  drop.className = 'sofc-fdrop open';
  // 只列当前系列/新老品筛选范围内的值（和表格联动）
  const baseModels = SOFC.models.filter(m => {
    if (!sofcActiveSeries.has('ALL') && !sofcActiveSeries.has(m.series)) return false;
    if (sofcAgeFilter === 'active' && !sofcIsActive(m)) return false;
    if (sofcAgeFilter === 'eol' && sofcIsActive(m)) return false;
    return true;
  });
  const allVals = [...new Set(baseModels.map(m => col === 'code' ? m.code : (m.name || '')))].sort();
  const selected = sofcColFilters[col];
  drop.innerHTML = `<div class="fbtns">
      <button onclick="sofcColFilterAll('${col}',true)">全选</button>
      <button onclick="sofcColFilterAll('${col}',false)">清空</button>
      <button onclick="sofcColFilterApply('${col}')" style="background:var(--series-1);color:#fff;border-color:var(--series-1)">确定</button>
    </div>
    <input type="text" placeholder="搜索${label}…" oninput="sofcFilterDropSearch(this)">
    <div class="fdrop-list">${allVals.map(v =>
      `<label><input type="checkbox" value="${v.replace(/"/g,'&quot;')}" ${(!selected.size || selected.has(v))?'checked':''} onchange="sofcColFilterCheck('${col}',this)"> ${v}</label>`
    ).join('')}</div>`;
  document.body.appendChild(drop);
  // fixed 定位：跟随按钮位置，超出视口自动翻转
  const r = btn.getBoundingClientRect();
  const dw = 220, dh = 380;
  let left = Math.min(r.left, window.innerWidth - dw - 12);
  let top = r.bottom + 4;
  if (top + dh > window.innerHeight) top = Math.max(8, r.top - dh - 4);
  drop.style.left = left + 'px';
  drop.style.top = top + 'px';
}
function sofcFilterDropSearch(input) {
  const q = input.value.toLowerCase();
  input.parentElement.querySelectorAll('.fdrop-list label').forEach(l => {
    l.style.display = l.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
}
function sofcColFilterCheck(col, cb) {
  // 勾选状态实时更新到临时集（点"确定"才生效到筛选）
  // 简化：实时生效
  const val = cb.value;
  if (cb.checked) sofcColFilters[col].add(val); else sofcColFilters[col].delete(val);
  // 如果全部勾选，等效于清空筛选
  const allVals = [...new Set(SOFC.models.map(m => col === 'code' ? m.code : (m.name || '')))];
  if (sofcColFilters[col].size >= allVals.length) sofcColFilters[col].clear();
  sofcRender(parseInt(document.getElementById('sofc-week').value));
}
function sofcColFilterAll(col, check) {
  const drop = document.querySelector('.sofc-fdrop');
  if (!drop) return;
  drop.querySelectorAll('input[type=checkbox]').forEach(cb => {
    cb.checked = check;
    if (check) sofcColFilters[col].add(cb.value); else sofcColFilters[col].delete(cb.value);
  });
  if (check) sofcColFilters[col].clear(); // 全选 = 不筛
  sofcRender(parseInt(document.getElementById('sofc-week').value));
}
function sofcColFilterApply(col) {
  document.querySelectorAll('.sofc-fdrop').forEach(d => d.remove());
  sofcRender(parseInt(document.getElementById('sofc-week').value));
}
// ---- AI 归因推荐：基于趋势/渠道/FCST 自动生成 ----
function sofcAttribute(m, ws) {
  const last = ws[ws.length-1], prev = ws[ws.length-2]||ws[ws.length-1];
  const cur = m.so[String(last)]||0, prevV = m.so[String(prev)]||0;
  const delta = cur - prevV;
  const wow = sofcPctFull(cur, prevV);
  const vals = ws.map(w => m.so[String(w)]||0);
  const avg4 = vals.slice(-4).reduce((a,b)=>a+b,0) / Math.min(4, vals.length);
  // 渠道拆分
  const chD = {};
  for (const c of SOFC.chNames) {
    const cv = m.ch[c]?.[String(last)]||0, pv = m.ch[c]?.[String(prev)]||0;
    chD[c] = {cur: cv, prev: pv, delta: cv-pv};
  }
  const chSorted = Object.entries(chD).filter(([_,v])=>v.cur||v.prev).sort((a,b)=>Math.abs(b[1].delta)-Math.abs(a[1].delta));
  const topCh = chSorted[0];
  // 新品判定：首次出量的周在近 4 周内
  const firstWeek = ws.find(w => (m.so[String(w)]||0) > 0);
  const isNew = firstWeek && (ws.length - ws.indexOf(firstWeek)) <= 4;
  // 趋势方向
  const half = Math.floor(vals.length/2);
  const trendUp = vals.slice(half).reduce((a,b)=>a+b,0) > vals.slice(0,half).reduce((a,b)=>a+b,0) * 1.3;
  const trendDown = vals.slice(half).reduce((a,b)=>a+b,0) < vals.slice(0,half).reduce((a,b)=>a+b,0) * 0.7;
  // FCST 达成
  const f = m.fcst[String(last)]||0;
  const rate = f ? (cur/f*100).toFixed(0)+'%' : null;
  // 归因
  const reasons = [];
  if (isNew && delta > 0) reasons.push(`新品爬坡（W${firstWeek} 上市）`);
  if (topCh && Math.abs(topCh[1].delta) >= Math.abs(delta)*0.5 && Math.abs(delta) > 10) {
    reasons.push(`${topCh[0]} 渠道 ${topCh[1].delta>0?'+':''}${topCh[1].delta} 台（${topCh[1].delta>0?'放量':'回落'}）`);
  }
  if (!isNew && trendUp && delta > 0) reasons.push('持续上升趋势');
  if (trendDown && delta < 0) reasons.push('持续回落');
  if (cur === 0 && prevV > 0) reasons.push('本周断档');
  if (!isNew && !trendUp && !trendDown && avg4 > 0 && Math.abs(delta) < avg4*0.3) reasons.push('正常波动');
  if (!reasons.length) reasons.push('数据变化不显著');
  // 数据支持
  const chTop3 = chSorted.slice(0,3).map(([c,v])=>`${c} ${v.cur}`).join(' / ');
  const dataLine = `SO ${prevV}→${cur}（${sofcPct(cur,prevV)}），近4周均 ${avg4.toFixed(0)} 台${f?`，FCST ${f}，达成 ${rate}`:''}`;
  // 预测（线性外推）
  let pred = '';
  if (vals.length >= 3 && avg4 > 0) {
    const slope = (vals[vals.length-1] - vals[vals.length-3]) / 2;
    const next = Math.max(0, Math.round(cur + slope));
    const lo = Math.max(0, Math.round(next * 0.8)), hi = Math.round(next * 1.2);
    pred = `下周预估 ${lo}~${hi} 台（按趋势斜率 ${slope>0?'+':''}${slope.toFixed(0)}/周）`;
  }
  return {
    reason: reasons.join('；') || '数据不足',
    data: dataLine,
    ch: chTop3 ? `渠道分布：${chTop3}` : '',
    pred: pred
  };
}
function sofcSpark(vals, w, h, color) {
  if (!vals.length) return '';
  const mx = Math.max(...vals, 1);
  const pts = vals.map((v,i)=>`${2+i*(w-4)/Math.max(vals.length-1,1)},${h-3-v/mx*(h-6)}`).join(' ');
  return `<svg class="spark" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}"><polyline points="${pts}" fill="none" stroke="${color}" stroke-width="1.6"/></svg>`;
}
function sofcFmt(n) { return n===null||n===undefined||isNaN(n) ? '—' : n.toLocaleString('en-US') }
function sofcPct(a,b) { return (!b) ? '—' : (a/b-1>=0?'+':'')+((a/b-1)*100).toFixed(0)+'%' }
function sofcPctFull(a,b) { return (!b) ? null : a/b-1 }
function sofcWeeks(center) {
  const all = SOFC.weeksAll, idx = all.indexOf(center);
  if (idx<0) return all.slice(-8);
  return all.slice(Math.max(0,idx-7), idx+1);
}
function sofcRender(center) {
  const ws = sofcWeeks(center), notes = sofcNotes();
  const fModels = sofcFilteredModels();
  document.getElementById('sofc-range-label').textContent = `W${ws[0]} ~ W${ws[ws.length-1]}（8 周）`;
  document.getElementById('sofc-filter-count').textContent = fModels.length < SOFC.models.length ? `筛选出 ${fModels.length} / ${SOFC.models.length} 个机型` : '';

  // ---- A. 系列汇总（用追踪机型对齐手工表口径） ----
  let sh = `<table><thead><tr><th>系列</th>${ws.map(w=>`<th class="num">W${w}</th>`).join('')}<th class="num">环比</th><th>趋势</th><th class="num">FCST</th><th class="num">达成率</th></tr></thead><tbody>`;
  const trackedSet = new Set(SOFC.trackedCodes || []);
  const serAgg = {};  // 系列 → 周值数组（追踪机型）
  const serAggAll = {}; // 系列 → 周值数组（全部机型）
  for (const s of SOFC.serOrder) {
    serAgg[s] = ws.map(w => SOFC.models.filter(m=>m.series===s && trackedSet.has(m.code)).reduce((a,m)=>a+(m.so[String(w)]||0),0));
    serAggAll[s] = ws.map(w => SOFC.models.filter(m=>m.series===s).reduce((a,m)=>a+(m.so[String(w)]||0),0));
  }
  serAgg['ALL'] = ws.map((_,i) => SOFC.serOrder.reduce((a,s)=>a+serAgg[s][i],0));
  serAggAll['ALL'] = ws.map((_,i) => SOFC.serOrder.reduce((a,s)=>a+serAggAll[s][i],0));
  const untracked = ws.map((_,i) => serAggAll['ALL'][i] - serAgg['ALL'][i]);
  for (const s of ['ALL',...SOFC.serOrder]) {
    const vals = serAgg[s], cur = vals[vals.length-1], prev = vals[vals.length-2]||0;
    const wow = sofcPctFull(cur, prev);
    const bg = wow!==null&&wow>=0.3?'background:rgba(220,60,60,0.12)':wow!==null&&wow<=-0.3?'background:rgba(60,180,80,0.12)':'';
    const fcst = SOFC.models.filter(m=>(m.series===s||s==='ALL')&&trackedSet.has(m.code)).reduce((a,m)=>a+(m.fcst[String(ws[ws.length-1])]||0),0);
    const rate = fcst? (cur/fcst*100).toFixed(0)+'%' : '—';
    sh += `<tr${s==='ALL'?' style="font-weight:700;background:var(--surface-0)"':''}><td>${s}（追踪）</td>${vals.map(v=>`<td class="num">${sofcFmt(v)}</td>`).join('')}`+
      `<td class="num" style="${bg}">${sofcPct(cur,prev)}</td><td>${sofcSpark(vals,90,22,'var(--series-1)')}</td>`+
      `<td class="num">${sofcFmt(fcst)}</td><td class="num">${rate}</td></tr>`;
    if (s === 'ALL') {
      // ALL 行追加：未追踪、全部
      const uCur = untracked[untracked.length-1], uPrev = untracked[untracked.length-2]||0;
      sh += `<tr style="color:var(--text-muted)"><td>未追踪</td>${untracked.map(v=>`<td class="num">${sofcFmt(v)}</td>`).join('')}`+
        `<td class="num">${sofcPct(uCur,uPrev)}</td><td></td><td></td><td></td></tr>`;
      const aCur = serAggAll['ALL'][serAggAll['ALL'].length-1], aPrev = serAggAll['ALL'][serAggAll['ALL'].length-2]||0;
      sh += `<tr style="font-weight:700"><td>ALL（全部）</td>${serAggAll['ALL'].map(v=>`<td class="num">${sofcFmt(v)}</td>`).join('')}`+
        `<td class="num">${sofcPct(aCur,aPrev)}</td><td>${sofcSpark(serAggAll['ALL'],90,22,'var(--series-2)')}</td><td></td><td></td></tr>`;
    }
  }
  sh += '</tbody></table><p class="hint" style="margin-top:6px">「追踪」= 预实分析表追踪的 55 个机型（对齐手工表口径）；「未追踪」= 看板多出的机型（inbox 套装、新品等）。</p>';
  document.getElementById('sofc-series').innerHTML = sh;

  // ---- B. 机型明细（分系列块 + TTL） ----
  let mh = '';
  for (const s of SOFC.serOrder) {
    const mods = fModels.filter(m=>m.series===s);
    if (!mods.length) continue;
    mh += `<h3 style="margin:14px 0 6px;font-size:13px;color:var(--text-secondary)">${s}</h3>`;
    mh += `<table><thead><tr><th>代码</th><th>产品</th>${ws.map(w=>`<th class="num">W${w}</th>`).join('')}<th class="num">环比</th><th>趋势</th><th class="num">FCST</th><th class="num">达成率</th><th>备注</th></tr></thead><tbody>`;
    const ttl = ws.map(()=>0);
    for (const m of mods) {
      const vals = ws.map(w=>m.so[String(w)]||0);
      vals.forEach((v,i)=>ttl[i]+=v);
      const cur=vals[vals.length-1], prev=vals[vals.length-2]||0, wow=sofcPctFull(cur,prev);
      const bg = wow!==null&&wow>=0.3?'background:rgba(220,60,60,0.12)':wow!==null&&wow<=-0.3?'background:rgba(60,180,80,0.12)':'';
      const f = m.fcst[String(ws[ws.length-1])]||0;
      const rate = f? (cur/f*100).toFixed(0)+'%' : '—';
      const note = notes[m.code]||'';
      mh += `<tr><td><div class="code">${m.code}</div></td><td>${m.name}</td>${vals.map(v=>`<td class="num">${sofcFmt(v)}</td>`).join('')}`+
        `<td class="num" style="${bg}">${sofcPct(cur,prev)}</td><td>${sofcSpark(vals,70,20,'var(--series-1)')}</td>`+
        `<td class="num">${sofcFmt(f)}</td><td class="num">${rate}</td>`+
        `<td contenteditable="true" style="min-width:120px;font-size:12px;color:var(--text-secondary)" onblur="sofcSaveNote('${m.code}',this.textContent.trim())">${note}</td></tr>`;
    }
    const tcur=ttl[ttl.length-1], tprev=ttl[ttl.length-2]||0;
    mh += `<tr style="font-weight:700;background:var(--surface-0)"><td colspan="2">${s} TTL</td>${ttl.map(v=>`<td class="num">${sofcFmt(v)}</td>`).join('')}`+
      `<td class="num">${sofcPct(tcur,tprev)}</td><td></td><td></td><td></td><td></td></tr>`;
    mh += '</tbody></table>';
  }
  document.getElementById('sofc-models').innerHTML = mh;

  // ---- C. 渠道检测矩阵（环比异常机型 × 渠道） ----
  const last = String(ws[ws.length-1]), prevW = String(ws[ws.length-2]||'');
  let chHead = `<table><thead><tr><th>机型</th>${SOFC.chNames.map(c=>`<th class="num">${c}</th>`).join('')}<th class="num">合计</th><th>增量最大</th></tr></thead><tbody>`;
  let chRows = '';
  for (const m of fModels) {
    const totalCur = m.so[last]||0, totalPrev = m.so[prevW]||0;
    const delta = totalCur - totalPrev;
    const wow = sofcPctFull(totalCur, totalPrev);
    const isFlag = (wow!==null && Math.abs(wow)>=0.3) || Math.abs(delta)>=200;
    if (sofcChMode === 'flag' && !isFlag) continue;
    let bestS='—', bestD=0;
    const cells = SOFC.chNames.map(c => {
      const cur=m.ch[c]?.[last]||0, pv=m.ch[c]?.[prevW]||0, dd=cur-pv;
      if (Math.abs(dd)>Math.abs(bestD)) { bestS=c; bestD=dd; }
      const r = sofcPctFull(cur, pv);
      const bg = r===null?'': r>=0.3?'background:rgba(220,60,60,0.15)': r<=-0.3?'background:rgba(60,180,80,0.15)':'';
      const pctText = r===null?'':(r>=0?'+':'')+(r*100).toFixed(0)+'%';
      const pctColor = r===null?'':r>0?'color:#c0392b':r<0?'color:#27ae60':'color:var(--text-muted)';
      const deltaText = dd !== 0 ? (dd>0?'+':'')+dd+'台' : '';
      return `<td class="num" style="${bg}"><div style="font-weight:600">${cur||'·'}</div>${pctText?`<div style="font-size:11px;${pctColor}">${pctText}</div>`:''}${deltaText?`<div style="font-size:10px;${pctColor}">${deltaText}</div>`:''}</td>`;
    });
    chRows += `<tr><td>${m.name||m.code}<div class="code">${m.code}</div></td>${cells.join("")}<td class="num"><b>${totalCur}</b></td><td>${bestS} <span class="code">${bestD>0?'+':''}${bestD}</span></td></tr>`;
  }
  document.getElementById('sofc-chmatrix').innerHTML = chHead + (chRows||'<tr><td colspan="'+(SOFC.chNames.length+3)+'">本周没有环比异常的机型</td></tr>') + '</tbody></table>';

  // ---- D. 归因工作台（含 AI 归因推荐） ----
  let pending='', done='';
  for (const m of fModels) {
    const cur=m.so[last]||0, prev=m.so[prevW]||0, wow=sofcPctFull(cur,prev);
    const delta=cur-prev;
    const isFlag = (wow!==null && Math.abs(wow)>=0.3 && Math.abs(delta)>=50) || Math.abs(delta)>=300;
    if (!isFlag) continue;
    const note = notes[m.code]||'';
    const attr = sofcAttribute(m, ws);
    const attrHtml = `<div style="font-size:12px;line-height:1.5">
      <div style="font-weight:600;color:var(--series-1)">🔍 ${attr.reason}</div>
      ${attr.ch?`<div style="color:var(--text-secondary);font-size:11px">${attr.ch}</div>`:''}
      <div style="color:var(--text-muted);font-size:11px">${attr.data}</div>
      ${attr.pred?`<div style="color:var(--text-secondary);font-size:11px">📈 ${attr.pred}</div>`:''}
    </div>`;
    const row = `<tr><td>${m.name||m.code}<div class="code">${m.code}</div></td>`+
      `<td class="num">${prev}</td><td class="num">${cur}</td><td class="num">${sofcPct(cur,prev)}</td>`+
      `<td style="min-width:200px">${attrHtml}</td>`+
      `<td contenteditable="true" style="min-width:140px;font-size:12px" onblur="sofcSaveNote('${m.code}',this.textContent.trim())">${note}</td></tr>`;
    if (note) done += row; else pending += row;
  }
  const wh = '<table><thead><tr><th>机型</th><th class="num">上周</th><th class="num">本周</th><th class="num">环比</th><th>AI 归因推荐</th><th>我的归因（点击编辑）</th></tr></thead><tbody>';
  document.getElementById('sofc-workbench').innerHTML =
    `<h3 style="margin:0 0 8px;color:var(--warning)">⚠ 待归因（环比异常但无备注）</h3>` + wh + (pending||'<tr><td colspan="6">没有待归因的异常机型 ✅</td></tr>') + '</tbody></table>' +
    `<h3 style="margin:16px 0 8px;color:var(--good)">✔ 已归因（异常 + 有备注）</h3>` + wh + (done||'<tr><td colspan="6">—</td></tr>') + '</tbody></table>';
  // 初始化列筛选按钮
  sofcInitColFilters();
}

function sofcExportCSV() {
  const ws = sofcWeeks(parseInt(document.getElementById('sofc-week').value));
  const notes = sofcNotes();
  let csv = 'Series,Code,Name,' + ws.map(w=>'W'+w).join(',') + ',WoW,FCST,Attainment,Note\\n';
  for (const m of SOFC.models) {
    const vals = ws.map(w=>m.so[String(w)]||0);
    const cur=vals[vals.length-1], prev=vals[vals.length-2]||0;
    const f = m.fcst[String(ws[ws.length-1])]||0;
    csv += [m.series,m.code,'"'+m.name+'"',...vals,sofcPct(cur,prev),f,f?(cur/f*100).toFixed(0)+'%':'','"'+(notes[m.code]||'')+'"'].join(',') + '\\n';
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['\\ufeff'+csv],{type:'text/csv'}));
  a.download = 'SO预实分析_W'+ws[ws.length-1]+'.csv'; a.click();
}
function sofcExportNotes() {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([JSON.stringify(sofcNotes(),null,2)],{type:'application/json'}));
  a.download = '看板备注.json'; a.click();
}
// 初始化周选择器
(function() {
  const sel = document.getElementById('sofc-week');
  for (const w of [...SOFC.weeksAll].reverse()) {
    const o = document.createElement('option'); o.value=w; o.textContent='W'+w;
    if (w===SOFC.week) o.selected=true;
    sel.appendChild(o);
  }
  sofcRender(SOFC.week);
})();
// 点击外部关闭列筛选下拉
document.addEventListener('click', e => {
  if (!e.target.closest('.sofc-fdrop') && !e.target.closest('.sofc-fbtn')) {
    document.querySelectorAll('.sofc-fdrop').forEach(d => d.remove());
  }
});
</script>"""


def page_sofc(d, week):
    payload = build_payload(d, week)
    if payload is None:
        return "<div class='card'><h2>SO 预实分析</h2><p>OM 没有 SO 数据。</p></div>"
    blob = _json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    return HTML_TEMPLATE.replace("__JSON_BLOB__", blob)
