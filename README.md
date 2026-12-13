# PSI_agent

PSI_xiaomi：小米波兰 GTM 的 PSI 周更工具。它把经销商（AB / ALSO / IM）、公开市场 KA 和四大运营商的原始周报整理成可以直接粘贴进飞书「Poland PSI DB+Channel」的数据，并输出核对报告。

> ⚠️ 这个仓库**只放代码、配置和说明**。PSI 表、TTL ID 表、客户周报都是公司 L3 机密，已在 `.gitignore` 里排除，不要手动加进来。

## 第一次在一台电脑上使用（一键安装）

1. 拿到代码：GitHub 仓库页面 → 绿色 **Code** → **Download ZIP**，解压到桌面；或者用 GitHub Desktop clone。
2. 双击安装：
   - Windows：`一键安装_Windows.bat`
   - Mac：`一键安装_Mac.command`（第一次提示"无法打开"就右键 → 打开）

   它会自己找 Python（Windows 上找不到会用 winget 装 Python 3.13，只装给当前用户），建 `.venv`、装依赖、建 `数据` 文件夹。重复双击没关系。
3. 从飞书导出 PSI 表，改名为 `Poland PSI DB+Channel.xlsx`，放进 `数据` 文件夹。
4. 出看板：双击 `生成看板_Windows.bat` / `生成看板_Mac.command`，输入周数（直接回车 = 最近填好的一周），生成后自动打开 `W{周}/W{周}_PSI看板.html`。

装不上时把窗口截图发给负责人。公司电脑禁止 winget 的话，按窗口提示从 python.org 装 Python（勾选 "Add python.exe to PATH"），再双击一次安装。

### 手动安装（开发用）

```bash
git clone https://github.com/Jacqueline772026/PSI_agent.git
cd PSI_agent
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

然后把数据放进 `数据/` 文件夹（这个文件夹不在仓库里，要自己建）：
- `数据/Poland PSI DB+Channel.xlsx`：从飞书导出的 PSI 表
- `数据/TTL ID *.xlsx`：EAN → 代码对照表
- `数据/历史周报/`：过往周报（可选；从历史周报重新学映射、做验证时才需要）

想用 Jupyter 调试本的话，再注册一个 kernel：

```bash
.venv/bin/python -m ipykernel install --user --name psi-agent --display-name "Python (PSI agent)"
```

## 每周怎么用

完整步骤见 [使用说明.md](使用说明.md)，W44 的试运行清单见 [W44测试/W44测试清单.md](W44测试/W44测试清单.md)。主要命令：

```bash
# 1. 把下载文件夹里的周报按 来源 + 周 整理好
.venv/bin/python -m tools.sort_downloads ~/Downloads/PSI_W45 --week 45 --dest "W45/W45原始文件"

# 2. 生成待粘贴表、核对报告（含库存恒等式）和待确认邮件草稿
.venv/bin/python -m psi_tool.run --week 45 --inbox "W45/W45原始文件" --out "W45/工具结果"

# 3.（并行手工期间）和自己的 Excel 结果对数
.venv/bin/python -m tools.compare_manual --week 45 --template
.venv/bin/python -m tools.compare_manual --week 45

# 4. 检查 PSI 表本身的公式结构
.venv/bin/python -m checks.structure_check

# 5.（收到新的周报邮件原件后）重新整理各家联系人，只存在本地 数据/联系人.xlsx
.venv/bin/python -m tools.contacts

# 6. 在上周 PSI 上生成这一周的工具版 PSI + DB 可粘贴表（手工版做完后可逐格对比）
.venv/bin/python -m tools.update_psi --week 45 --inbox "W45/W45原始文件" --psi 上周PSI.xlsx --out "W45/PSI_W45_工具版.xlsx"

# 7. PSI 填完后生成看板（九页：总览 / 本周波动归因 / SO 预实 / 预警 / 渠道 / 库存 / Roadmap / 预测 / 数据质量）
#    数没齐时会停下；只想先看就加 --draft。加 --table 预实分析表.xlsx 会沿用表里上周写的归因
.venv/bin/python -m tools.dashboard --week 45

# 8. 公开市场 SO 波动归因：哪个渠道、哪个机型拉动了涨跌，按品类汇总，输出 W45/W45_SO波动归因.xlsx
#    人工改的归因写进 W45/W45_归因.json 再跑一次；没交周报的渠道两周都不算，不拿预测当实际
.venv/bin/python -m tools.so_review --week 45 --table 预实分析表.xlsx
```

各脚本的详细说明见 [docs/脚本功能手册.md](docs/脚本功能手册.md)。

## 文件夹

```
PSI_agent/
├── README.md / 使用说明.md / requirements.txt
├── psi_tool/               主程序：读文件、映射、汇总、输出（paths.py 里集中放所有默认路径）
├── config/sources.yaml     每家周报怎么读：文件名、表头、用哪几列、怎么筛选（客户改格式时改这里）
├── mapping/mapping.xlsx    人工确认过的 识别码 → PSI 代码（新品在这里补）
├── checks/                 PSI 表结构校验（公式漏行、重复代码、小计区间）
├── tools/                  整理下载文件夹、和 Excel 对数、从历史周报学映射、导出和核对对照表、PSI 看板
├── notebooks/              Jupyter 调试本：单独调试某一家
├── docs/各家周报列说明.md    每家每列是什么、PSI 用哪一列、历史上发现的错误
├── docs/易错清单.md          填 PSI 前过一遍；对照表和源表的错误
├── docs/对照表核对方法.md    怎么确认一个代码是对的；来了新货、新表怎么办
├── 前期资料/                需求文档、GTM 实习 SOP
├── W44测试/W44测试清单.md    第一次试运行的步骤
│
│   以下只在本地，不进仓库：
├── 数据/                   PSI 导出、TTL ID 表、历史周报
├── W44测试/ 里的数据、W45/ …  每周的原始文件和结果
├── mapping/PSI码对照表.xlsx  由 tools.export_mapping 生成
└── cache/ output/ .venv/
```
