# 🏛️ DC-PPT-Daili-Style｜方向 B 瑞士国际投行研报风 PPT 设计体系与 AI Agent Skill

[![Style](https://img.shields.io/badge/Aesthetic-Direction%20B%20%7C%20JLL%20%C3%97%20Savills%20%C3%97%20Goldman-0E1E36?style=flat-square)](references/visual_system_spec.md)
[![Editable](https://img.shields.io/badge/PPTX-100%25%20Native%20Editable%20Vector-B92B27?style=flat-square)](scripts/swiss_ppt_kit.py)
[![Charts](https://img.shields.io/badge/Charts-300%20DPI%20Seamless%20White%20Canvas-34547A?style=flat-square)](scripts/swiss_chart_kit.py)
[![QA](https://img.shields.io/badge/Visual%20QA-WPS%20Office%20COM%20Audit-1B5E53?style=flat-square)](scripts/wps_export_audit.py)
[![License: MIT](https://img.shields.io/badge/License-MIT-64748B?style=flat-square)](LICENSE)

> **告别“AI 味圆角卡片套壳”与“Excel 密字大表”！**  
> 本项目是一套面向**商业地产、房地产策划代理、资产运营、长租公寓研报、投资测算与股东会汇报**的工业级 **Direction B 瑞士国际投行研报风（JLL 仲量联行 × Savills 第一太平戴维斯 × Goldman Sachs 高盛）** PPT 美学规范、AI Agent Skill 与 **100% 原生可编辑 Python 矢量排版引擎**。

---

## 📸 真实实渲效果一览（100% 原生 PowerPoint 可编辑矢量渲染）

以下均为本套引擎实际生成、经 WPS Office 1600×900 实渲导出的真实页面，**所有文字、表格、圆点评分、进度条与建筑剖面均为原生可点击编辑对象，无任何 AI 糊字**：

<table>
  <tr>
    <td width="50%">
      <img src="resources/ref_s15_kpi_table_chart.png" alt="方向B核心数据页：开放式KPI + 双子图 + 投行三线表" />
      <p align="center"><b>① 投行旗舰数据页</b>：宽度自适应无框 KPI 带 + 无缝白底双子图 + 高盛三线表 + 左侧深红核心判断</p>
    </td>
    <td width="50%">
      <img src="resources/ref_s50_vector_scorecard.png" alt="去表格化示范一：原生矢量五点评分与回本进度条矩阵" />
      <p align="center"><b>② 去表格化示范 · 视觉评分矩阵</b>：原生矢量 5 点圆点评分 + 比例回本进度条 + 三翼策略收口（3 秒读懂 11 项评估）</p>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <img src="resources/ref_s53_vector_elevation.png" alt="去表格化示范二：多楼栋建筑立体剖面落位图" />
      <p align="center"><b>③ 去表格化示范 · 建筑立体剖面图</b>：把 10 行分栋定位文字大表重构为按层高比例绘制的五栋建筑剖切总图</p>
    </td>
    <td width="50%">
      <img src="resources/ref_s60_waterfall_navy_tower.png" alt="财务现金流瀑布桥接图 + 玄石深蓝摘要塔" />
      <p align="center"><b>④ 财务瀑布桥 + 玄石深蓝摘要塔</b>：现金流构成瀑布桥接图 + 三年节奏大数字 + 右侧通高深蓝全口径明细塔</p>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <img src="resources/ref_s63_dark_verdict.png" alt="股东会暗夜玄石蓝三柱终极决算页" />
      <p align="center"><b>⑤ 暗夜深蓝三柱终极决算页</b>：玄石海军蓝深色画布 + 珊瑚红亏损警示 vs 香槟金框推荐路径 + 底部授权决议条</p>
    </td>
    <td width="50%">
      <img src="resources/ref_direction_b_northstar.jpg" alt="方向B美学北极星定调蓝本" />
      <p align="center"><b>⑥ 美学北极星定调蓝本</b>：严格遵循仲量联行 / 高盛研报的 60-30-10 克制配色与 0.5pt 瑞士极细网格秩序</p>
    </td>
  </tr>
</table>

---

## 🎯 为什么我们需要这套体系？（治好常见地产/AI PPT 的六大丑病）

大多数传统地产汇报稿或 AI 自动生成的 PPT 看着“显廉价、越看越累”，根源不在文案，而在**底层美术语言走偏成了“2018 SaaS 数据后台”**：

| 常见审美痛点 | 旧式模板 / 普通 AI PPT 做法 | 本体系（方向 B · 瑞士国际投行研报风）硬规范 |
| :--- | :--- | :--- |
| **1. 圆角卡片套壳病** | 图表套灰框、要点套圆角卡片、再塞彩色小胶囊与粗边条 | **彻底去框化**：以留白与 `0.5pt` 瑞士极细线切分视觉层次，坚持锐利 90° 建筑直角 |
| **2. 配色噪杂失焦** | 蓝青 + 亮橙 + 浅蓝底 + 暖橙底五色同屏，毫无视觉重心 | **严格 60-30-10 律**：≥65% 极净画廊白 `#FFFFFF` + 28% 玄石海军蓝 `#0E1E36` + **≤7% 投行深红 `#B92B27`** |
| **3. 密字 Excel 大表** | 分栋规划、10+ 竞品/业态评估、准入条件全塞进带竖线的密字表 | **去表格化六步转译**：按信息本质转为**建筑立体剖面图、五点评分进度条矩阵、门禁清单、瀑布桥** |
| **4. 表格显土气** | 默认带黑竖线、深色条纹底、文字居中不对齐的 Word 表格 | **高盛三线投行表**：`1.5pt` 深蓝顶线、`0.5pt` 浅灰行线、`1.25pt` 底线、**零竖线**、数字严格右对齐 |
| **5. 图表补丁感** | 白色图表塞进灰色圆角框，内外双标题重复打架 | **无框无缝融合**：300-DPI 纯白底图表直接“长”在白底画布上，标题用 PPT 原生字体统一排版 |
| **6. 千篇一律视觉疲劳** | 连续几十页全是“左图右卡片 + 底部固定灰条结论” | **10 大原型 + 明暗呼吸节奏**：封面/篇章/摘要塔/终极决算用玄石深蓝，正文极净白底，连续两页绝不撞版 |

---

## 🎨 方向 B 视觉规范速览（Color & Grid Tokens）

完整规范详见 [references/visual_system_spec.md](references/visual_system_spec.md)。

| 角色 | Token | Hex | 严格使用边界 |
| :--- | :--- | :--- | :--- |
| **极净画廊白** | `BG_WHITE` | `#FFFFFF` | 正文内页与图表统一底色（占比 ≥65%） |
| **极浅冰灰底** | `BG_TINT` | `#F5F7FA` | 仅用于表格单行高亮与左侧竖条判断块（无外框） |
| **玄石海军蓝** | `NAVY` | `#0E1E36` | 主标题、表头、主柱状图，以及封面/篇章页/终极决算暗夜底色 |
| **理性钢蓝** | `STEEL` | `#34547A` | 次级数据系列、小标题索引、次级建筑区块 |
| **冷静银灰** | `SLATE_LIGHT` | `#94A3B8` | 中性对照柱、引导箭头、次要坐标轴 |
| **瑞士极细线** | `RULE_LIGHT` | `#DCE2EA` | `0.5pt–0.65pt` 结构分隔线与表格行分隔线 |
| **投行深红（唯一主点缀）** | `CRIMSON` | `#B92B27` | **全页严控 ≤7%**：左上角微色条、亏损/警示大数字、阈值虚线 |
| **暗面珊瑚红 / 香槟金** | `CRIMSON_LIGHT` / `CHAMPAGNE` | `#E05A52` / `#D6B278` | 仅用于玄石蓝暗夜页面的高对比警示数字与推荐方案框线 |
| **语义克制绿 / 建筑铜** | `EMERALD` / `BRONZE` | `#1B5E53` / `#A8763E` | 仅在多档评分矩阵、合规门禁与多楼栋分区图中使用 |

### 16:9 瑞士网格硬参数
- **页幅与留白**：`13.333" × 7.500"`，左右安全边距 `0.65"`（主内容宽 `12.033"`）。
- **页眉区（`y = 0.34"–1.22"`）**：左上 `0.36" × 0.06"` 深红微色条 + Kicker，右上极简项目名（无多余页码与厚重 Logo 块），`19.5–20.5pt` 单行行动结论标题（严控 ≤36 汉字），`y = 1.22"` `0.6pt` 通栏极细线。
- **主舞台（`y = 1.38"–6.82"`）**：释放高达 **`5.44"`** 的超大呼吸空间（彻底砍掉冗余底部结论灰条）。
- **脚注区（`y = 6.96"–7.30"`）**：`0.5pt` 细线 + `7.8pt` 浅灰数据口径与来源说明。

---

## 🧩 10 大去表格化原生矢量原型库

完整选型决策树见 [references/layout_archetypes.md](references/layout_archetypes.md)。

| # | 版式原型 | 核心封装函数 (`scripts/swiss_ppt_kit.py`) | 典型适用场景 |
| :-: | :--- | :--- | :--- |
| **01** | **非对称玄石蓝封面** | `add_swiss_cover()` | 左侧深度文字与四项极细线锚点数字 + 右侧 90° 出血实景建筑图 |
| **02** | **2×3 瑞士编排目录** | `add_swiss_toc()` | 6 大篇章无框顶线网格 + 底部左侧深红核心总判断 |
| **03** | **玄石蓝篇章分隔页** | `add_swiss_divider()` | 64pt 深红巨型章号 + 4 栏竖细线要点（零灰卡片） |
| **04** | **投行旗舰数据页** | `add_open_kpi_strip()` + `add_seamless_chart()` + `add_ib_table()` | 顶部宽度自适应防折行无框 KPI 带 + 左无框图 + 右高盛三线表 + 左侧红条判断 |
| **05** | **无框多栏/四象限总结** | 4 栏竖排 / 2×2 象限 / 3 档梯队 | 章节小结、商业模式四阵营对比、三层价格带分层 |
| **06** | **原生矢量五点评分矩阵** | `add_visual_scorecard()` | **替代 6–12 行对比大表**：左分组色条 + 实心/空心几何圆点 `●●●●○` + 比例回本条 |
| **07** | **多楼栋建筑立体剖面图** | `add_elevation_diagram()` | **替代分栋分层规划表**：楼层标尺 + 色带分区 + 沿街/地库双基座 + 动静分区轴 |
| **08** | **合规门禁核查清单** | `add_compliance_gates()` | **替代 5–8 项准入条件表**：编号横条 + 左侧状态色条 + 右侧状态标签（达标/待核/否决） |
| **09** | **瀑布桥 + 玄石深蓝摘要塔** | `plot_waterfall_bridge()` + `add_navy_summary_tower()` | 三年现金流构成、P&L 桥接、投入产出全口径账单 |
| **10** | **暗夜深蓝三柱终极决算** | `add_dark_verdict_columns()` | 多路径战略对比（现状空置 vs 降价抛售 vs 推荐操盘方案）与投委会授权收官 |

---

## 📂 仓库目录结构

```text
dc-ppt-daili-style/
├── README.md                            # 完整图文说明文档（本文件）
├── SKILL.md                             # AI Agent Skill 标准入口（Antigravity / Claude Code / Codex 通用）
├── LICENSE                              # MIT 开源协议
├── requirements.txt                     # Python 依赖清单
├── .gitignore
├── references/                          # 渐进式披露视觉与图表参考手册
│   ├── visual_system_spec.md            # 方向 B 色板、瑞士网格、字号规范与七大反模式禁令
│   ├── layout_archetypes.md             # 10 大去表格化原型速查与建表前决策树
│   └── chart_style_guide.md             # 300-DPI 纯白无框 Matplotlib 图表防碰撞规范
├── scripts/                             # 100% 项目无关、开箱即用的生产级 Python 工具箱
│   ├── swiss_ppt_kit.py                 # 原生可编辑 PowerPoint 矢量排版与图形引擎
│   ├── swiss_chart_kit.py               # 300-DPI 无框白底图表原语（瀑布桥、区间标尺、拼图验图）
│   └── wps_export_audit.py              # XML 禁用词体检 + WPS COM 1600×900 导出 + 2×3 验收拼图 CLI
├── examples/
│   └── demo_swiss_deck.py               # 独立可运行的 7 页旗舰示范 PPTX 生成脚本
└── resources/                           # 6 张高清视觉标杆基准图
    ├── ref_direction_b_northstar.jpg
    ├── ref_s15_kpi_table_chart.png
    ├── ref_s50_vector_scorecard.png
    ├── ref_s53_vector_elevation.png
    ├── ref_s60_waterfall_navy_tower.png
    └── ref_s63_dark_verdict.png
```

---

## 🚀 快速上手（AI Agent Skill 安装 & Python 独立运行）

### 方式一：作为 AI Agent Skill 安装（推荐）

#### 1. Google Antigravity（全局生效）
```powershell
git clone https://github.com/dcrylxb/dc-ppt-daili-style.git "$env:USERPROFILE\.gemini\config\skills\swiss-institutional-ppt"
pip install -r "$env:USERPROFILE\.gemini\config\skills\swiss-institutional-ppt\requirements.txt"
```
安装后，在任意新对话中只需说：
> **“请调用 `swiss-institutional-ppt`（方向 B 瑞士国际投行研报风）帮我把这份调研报告制作成高阶可编辑 PPT，重点做好去表格化可视化与 WPS 逐页验收。”**

#### 2. Claude Code / Codex CLI / Workspace 级技能
```bash
# 克隆到项目工作区的 .agents/skills/ 或 .claude/skills/ 目录
git clone https://github.com/dcrylxb/dc-ppt-daili-style.git .agents/skills/swiss-institutional-ppt
pip install -r .agents/skills/swiss-institutional-ppt/requirements.txt
```

---

### 方式二：30 秒本地运行 7 页旗舰示范 Demo

```bash
git clone https://github.com/dcrylxb/dc-ppt-daili-style.git
cd dc-ppt-daili-style
pip install -r requirements.txt

# 一键生成 7 页 100% 原生可编辑方向 B 示范 PPTX（含封面、KPI+三线表、矢量评分矩阵、五栋剖面图、瀑布+深蓝塔、暗夜三柱决算）
python examples/demo_swiss_deck.py
```
运行后将直接生成 `output/demo_swiss_institutional_deck.pptx`，可直接用 PowerPoint 或 WPS Office 打开任意编辑每一处文字、表格与矢量图形。

---

### 方式三：运行全自动 WPS 视觉验收与 XML 禁用词体检（Windows）

任何大册 PPT（30–80 页）交付前，**强烈建议运行本仓库自带的视觉验收闭环 CLI**：

```powershell
# 全册导出 1600×900 高清 PNG + 自动拼接 2×3 高清验收图 + 自动扫描禁用 AI 黑话
python scripts/wps_export_audit.py "output/demo_swiss_institutional_deck.pptx"

# 局部精修后，仅快速重导指定页码（如第 2、5、6 页）并自动刷新对应拼图
python scripts/wps_export_audit.py "output/demo_swiss_institutional_deck.pptx" --slides 2,5,6
```

CLI 会自动执行三件事：
1. **XML 文本禁用词扫描**：扫描全册文本框与表格单元格，杜绝“铁律、降维、王牌、杀手锏、生死线、暴雷、穿仓、核心导读”等 AI 套话混入正式商务提报；
2. **WPS Office COM 实渲导出**：以 `1600×900` 分辨率真实渲染每一页（彻底避免纯代码盲写导致的字体换行溢出、表高撞线、图表碰撞）；
3. **2×3 高清验收拼图**：输出 `_visual_qa/sheets/sheet_01_S01-S06.jpg` 等拼图，便于人工或 AI 多模态视觉模型逐页核查精修。

---

## 🛠️ 四阶段工业级出稿 SOP（内置于 `SKILL.md`）

1. **阶段一 · 财务先核账，版式先去重**：用 Python 独立验算所有毛回报、净回报、IRR、横纵加总尾差，确保数据经得起财务总监按计算器核对；同时将每页映射至 10 大视觉原型，确保相邻两页版式零重复。
2. **阶段二 · 无框白底 300-DPI 图表预验**：用 `swiss_chart_kit.py` 批量出图并拼成 `_verify_charts.jpg` 提前验图，杜绝任何图例、数值标签碰撞。
3. **阶段三 · 原生矢量排版构建**：用 `swiss_ppt_kit.py` 生成 100% 原生可编辑 PPTX；启用**宽度自适应防折行 KPI 算法**，双数值单元格强制显式 `\n` 换行防止负号孤行，深暗页面自动切换高对比 `CRIMSON_LIGHT (#E05A52)`。
4. **阶段四 · WPS 实渲逐页精修闭环**：调用 `wps_export_audit.py` 导出全册高清拼图，逐页查验单行标题、留白呼吸、表格底线与图文比例，定向 `--slides` 精修复验直至零瑕疵交付。

---

## 📜 开源协议

本项目基于 [MIT License](LICENSE) 开源，欢迎房地产策划代理团队、商办资管机构、金融投研分析师及 AI Agent 开发者自由使用、二次定制色板与扩展更多行业矢量图形组件。
