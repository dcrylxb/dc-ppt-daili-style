# 🏛️ DC-PPT-Daili-Style｜瑞士国际投行研报风 PPT 工程体系 & AI Agent Skill (v2.0)

<p align="center">
  <b>中文说明</b> ｜ <a href="README.en.md">English Documentation</a>
</p>

<p align="center">
  <a href="https://github.com/dcrylxb/dc-ppt-daili-style/actions/workflows/ci-validate.yml"><img src="https://github.com/dcrylxb/dc-ppt-daili-style/actions/workflows/ci-validate.yml/badge.svg" alt="CI Validate" /></a>
  <a href="references/themes.md"><img src="https://img.shields.io/badge/Themes-4%20Presets%20%2B%20WCAG%20Brand%20CLI-0E1E36?style=flat-square" alt="Themes" /></a>
  <a href="references/layout_lock.md"><img src="https://img.shields.io/badge/Layouts-L01%E2%80%93L16%20Locked%20Vector%20PPTX-B92B27?style=flat-square" alt="Layouts" /></a>
  <a href="scripts/validate_pptx_deck.py"><img src="https://img.shields.io/badge/Validator-12--Gate%20Cross--Platform%20QA-1B5E53?style=flat-square" alt="Validator" /></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-64748B?style=flat-square" alt="MIT License" /></a>
</p>

> **专治“AI 圆角卡片套壳”、“Excel 密字大表”与“不可二次编辑”！**  
> **v2.0 全面跃升至工业级 Skill 成熟度**：一套面向**商业地产研报、房地产策划代理提报、资管盘活测算、投研机构与股东会汇报**的 **100% 原生可编辑 PowerPoint (`.pptx`)** AI Agent Skill。融合 **JLL 仲量联行 × Savills 第一太平戴维斯 × Goldman Sachs 高盛** 瑞士国际投行美学，内置 **4 套 WCAG 核验机构色板 + 企业品牌色生成器、16 套锁定去表格化矢量版式（`L01–L16`）、原生 PowerPoint 演讲者备注与 CFO 追问预案、12 项跨平台 PPTX 自动化质检门禁，以及 WPS/PowerPoint 实渲视觉验收闭环**。

---

## 🎯 精准定位：什么时候用本 Skill vs HTML 演示页 Skill？

开源社区已有不少优秀的 HTML 演示文稿 Skill（如适合个人发布会、网页直出分享的瑞士/杂志风 HTML Slide），但在**企业级投研汇报、重财务表格、股东会审阅与多部门二次批注修改**场景下，静态网页往往难以进入正式交付流程。本仓库精准填补企业级 `.pptx` 缺口：

| 对比维度 | 静态 HTML 演示页 Skill | **DC-PPT-Daili-Style (`swiss-institutional-ppt` v2.0)** |
| :--- | :--- | :--- |
| **交付产物** | 单文件 HTML（浏览器播放） | **100% 原生可编辑 `.pptx`**（PowerPoint / WPS / Keynote 全原生修改文字、表格、矢量图形） |
| **最佳适用场景** | 个人演讲、科技发布会、轻量观念分享 | **房地产策划提报、商办资管研报、投委会决算、高盛三线财务表、30–80 页重数据报告** |
| **数据图表与表格** | 轻文字大字报为主，不适合密表与财务模型 | **高盛三线投行表（零竖线）+ 300-DPI 无框白底瀑布桥/标尺图 + 原生矢量五点评分/建筑剖面图** |
| **主题与品牌定制** | CSS 变量切换主题 | **`4 套机构预设` + `swiss_theme.py brand "#HEX"` WCAG 2.1 对比度校验生成器（PPT 与 Matplotlib 自动同色）** |
| **演讲辅助能力** | 浏览器双屏演讲模式 | **原生 PowerPoint 演讲者视图结构化提词（目的/要点/衔接/时长 + 股东会 CFO 追问预案）+ 一键导出 `演讲提词本.md`** |
| **自动化质检闭环** | HTML/Playwright 校验 | **双门禁：`validate_pptx_deck.py`（跨平台 12 项 P0/P1 校验 + CI）+ `wps_export_audit.py`（1600×900 实渲拼图验图）** |

---

## 📸 真实实渲效果一览（100% 原生 PowerPoint 可编辑矢量渲染）

以下页面全部由本引擎自动构建并经 WPS Office `1600×900` 实渲导出，**文字、表格、圆点评分、回本进度条与五栋建筑剖面均为原生可编辑矢量对象**：

<table>
  <tr>
    <td width="50%">
      <img src="resources/ref_s15_kpi_table_chart.png" alt="L04 投行旗舰数据页" />
      <p align="center"><b>① <code>L04</code> 投行旗舰数据页</b>：宽度自适应无框 KPI 带 + 无缝白底图表 + 高盛三线表 + 左侧深红核心判断</p>
    </td>
    <td width="50%">
      <img src="resources/ref_s50_vector_scorecard.png" alt="L07 原生矢量五点评分矩阵" />
      <p align="center"><b>② <code>L07</code> 去表格化 · 矢量评分矩阵</b>：实心/空心几何圆点 <code>●●●●○</code> + 比例回本进度条 + 右侧三翼收口</p>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <img src="resources/ref_s53_vector_elevation.png" alt="L08 多楼栋建筑立体剖面图" />
      <p align="center"><b>③ <code>L08</code> 去表格化 · 建筑立体剖面图</b>：按楼层比例绘制的多楼栋剖切总图 + 沿街/地库双基座 + 动静分区轴</p>
    </td>
    <td width="50%">
      <img src="resources/ref_s60_waterfall_navy_tower.png" alt="L10 财务瀑布桥与深蓝摘要塔" />
      <p align="center"><b>④ <code>L10</code> 瀑布桥 + 玄石深蓝摘要塔</b>：三年现金流构成瀑布桥接图 + 通高暗夜深蓝全口径明细塔与表外增益</p>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <img src="resources/ref_s63_dark_verdict.png" alt="L15 暗夜深蓝三柱终极决算页" />
      <p align="center"><b>⑤ <code>L15</code> 暗夜深蓝三柱终极决算</b>：珊瑚红亏损警示 vs 香槟金框推荐路径 + 底部投委会授权横条</p>
    </td>
    <td width="50%">
      <img src="resources/ref_direction_b_northstar.jpg" alt="方向B美学北极星蓝本" />
      <p align="center"><b>⑥ Direction B 美学北极星蓝本</b>：60-30-10 克制色域、90° 锐利建筑直角与 0.5pt 瑞士极细网格秩序</p>
    </td>
  </tr>
</table>

---

## ⚡ 三种极速安装方式（兼容 Antigravity / Claude Code / Codex / Cursor）

### 方式 1：一句话让你的 AI Agent 自动安装（最省心）
直接把下面这句话发给你的 AI 编程助手（Antigravity / Claude Code / Codex）：
> **“请帮我把 `https://github.com/dcrylxb/dc-ppt-daili-style.git` 安装为我的全局 Skill `swiss-institutional-ppt`，安装好 `requirements.txt` 里的 Python 依赖，并跑通 `examples/demo_swiss_deck.py` 和 `scripts/validate_pptx_deck.py` 确认环境可用。”**

后续升级只需发送：
> **“请检查 `swiss-institutional-ppt` 对应仓库 `dc-ppt-daili-style` 有没有新版本，有的话拉取更新并重跑校验测试。”**

### 方式 2：`npx skills` 一键 CLI 安装
```bash
npx skills add https://github.com/dcrylxb/dc-ppt-daili-style --skill swiss-institutional-ppt
```

### 方式 3：手动 Git 克隆安装
```powershell
# Google Antigravity 全局技能目录（Windows PowerShell）
git clone https://github.com/dcrylxb/dc-ppt-daili-style.git "$env:USERPROFILE\.gemini\config\skills\swiss-institutional-ppt"
pip install -r "$env:USERPROFILE\.gemini\config\skills\swiss-institutional-ppt\requirements.txt"

# 或 Claude Code / Codex 工作区级技能目录（macOS / Linux）
git clone https://github.com/dcrylxb/dc-ppt-daili-style.git .agents/skills/swiss-institutional-ppt
pip install -r .agents/skills/swiss-institutional-ppt/requirements.txt
```

---

## 🧭 如何在 Google Antigravity（及其他 AI Agent）中调用本 Skill？

> **重要区分**：本 GitHub 仓库名为 `dc-ppt-daili-style`，但安装到本地后注册的 **Skill 标识名称**为 **`swiss-institutional-ppt`**（由 `SKILL.md` 顶部的 `name: swiss-institutional-ppt` 定义）。

### 1. 安装落盘位置与自动发现机制
Antigravity 启动新对话时会自动扫描以下目录（无需手动配置 JSON）：
- **全局生效目录（推荐，本机所有项目通用）**：
  - Windows：`C:\Users\<你的用户名>\.gemini\config\skills\swiss-institutional-ppt\SKILL.md`
  - macOS / Linux：`~/.gemini/config/skills/swiss-institutional-ppt/SKILL.md`
- **工作区专属目录（仅当前项目生效，优先级高于全局）**：
  - `<项目根目录>\.agents\skills\swiss-institutional-ppt\SKILL.md`

### 2. 在 Antigravity 对话中的 3 种调用方式
Antigravity 采用**渐进式披露（Progressive Disclosure）**机制，默认只加载 Skill 名称与简介，触发后才会完整读取 `SKILL.md` 及其脚本/规范：

1. **直接点名调用（推荐，100% 精准命中）**：在新对话中直接写出 Skill 名称 `swiss-institutional-ppt`，例如：
   > “请调用 **`swiss-institutional-ppt`**，使用 `jll-crimson` 主题，把这份《项目市场研究报告.md》制作成 20 分钟向股东会汇报的可编辑 PPTX，并导出《演讲提词本.md》。”
2. **关键词自然触发（不写英文名也能激活）**：在需求中提到 **“方向 B / 瑞士国际投行研报风 / JLL 仲量联行风 / 高盛三线表 / 去表格化商业地产可编辑 PPT”** 等特征词，Antigravity 会根据 `SKILL.md` 描述自动识别并载入本 Skill。
3. **指定主题或企业品牌色一键启动**：
   - 指定内置主题：`使用 swiss-institutional-ppt 的 cbre-emerald 主题做一套长租公寓资管运营汇报`
   - 指定甲方品牌色：`使用 swiss-institutional-ppt，先按甲方品牌色 #1E40AF 生成通过 WCAG 校验的主题，再出 15 页投研汇报 PPTX`

### 3. 如何确认已经成功调用？
发送指令后，观察 Agent 的工具调用过程：只要看到它首先读取了 `.../skills/swiss-institutional-ppt/SKILL.md`，并按 **7 问立项 / 版式蓝图 → 财务核账 → 300-DPI 无框出图 → 原生可编辑 PPTX → `validate_pptx_deck.py` + `wps_export_audit.py` 双质检** 顺序推进，即说明已正确激活。

---

## 🎨 4 套机构预设主题 + WCAG 企业品牌色生成器（v2.0 新增）

拒绝用未经约束的高饱和荧光色毁掉汇报格调！详见 [references/themes.md](references/themes.md)。

| 主题 ID | 美学血统 | 画布 / 主墨色 / 主点缀色 | 最佳适用场景 |
| :--- | :--- | :--- | :--- |
| **`jll-crimson`** *（默认）* | 方向 B · 仲量联行 × 高盛研报 | `#FFFFFF` / `#0E1E36` / `#B92B27` | 商业地产市场研究、商办盘活提案、股东会汇报 |
| **`cbre-emerald`** | 世邦魏理仕 · 深松柏资管风 | `#FFFFFF` / `#0C2D27` / `#9B5616` | 绿城/国企平台项目、ESG 绿建、长租公寓资产运营 |
| **`knight-bronze`** | 莱坊 · 温润纸感建筑专刊 | `#FAF8F4` / `#1E1D1B` / `#9C5A2D` | 高端豪宅/城市更新、建筑美学定位、商业策划专刊 |
| **`goldman-cobalt`** | 高盛资本市场 · 石板墨钴蓝 | `#FFFFFF` / `#0F172A` / `#BE2525`（钢蓝 `#1D4ED8`） | REITs 发行、并购路演、宏观与资本市场深度研报 |

### 定制企业品牌色 CLI（自动执行 WCAG 2.1 对比度护栏）
```bash
# 查看 4 套内置预设及其 WCAG 对比度审计结果
python scripts/swiss_theme.py list

# 传入任意甲方品牌色，自动收束明度与饱和度并导出安全主题 JSON
python scripts/swiss_theme.py brand "#1E40AF" --id client-blue --out output/client_theme.json

# 用任意内置主题或自定义主题 JSON 一键生成 8 页旗舰示范 PPTX
python examples/demo_swiss_deck.py --theme cbre-emerald
python examples/demo_swiss_deck.py --theme output/client_theme.json
```

<table>
  <tr>
    <td width="33%">
      <img src="resources/ref_theme_cbre_emerald.png" alt="cbre-emerald 主题实渲" />
      <p align="center"><b><code>cbre-emerald</code> 深松柏资管风</b>：图表与深色摘要塔自动同色</p>
    </td>
    <td width="33%">
      <img src="resources/ref_theme_knight_bronze.png" alt="knight-bronze 主题实渲" />
      <p align="center"><b><code>knight-bronze</code> 温润专刊风</b>：Matplotlib 自动无缝匹配 <code>#FAF8F4</code> 暖纸底</p>
    </td>
    <td width="33%">
      <img src="resources/ref_l13_stage_stepper.png" alt="L13 分阶段路线图与止损阀" />
      <p align="center"><b>新增 <code>L13</code> 路线与止损阀原型</b>：原生箭头推进 + D30/D90/D365 风控条</p>
    </td>
  </tr>
</table>

---

## 🧩 16 套锁定去表格化版式库（`L01–L16`）

所有页面均注册于 [references/layout_lock.md](references/layout_lock.md)，并自动写入元数据供质检器拦截连页撞版：

| 编号 | 版式名称 | 暗/亮 | 核心函数 (`swiss_ppt_kit.py`) | 典型用途 |
| :-: | :--- | :-: | :--- | :--- |
| **`L01`** | 非对称暗夜分屏封面 | 暗 | `add_swiss_cover()` | 封面：左侧标题+四锚点数字，右侧 90° 出血实景图 |
| **`L02`** | 2×3 瑞士编排目录 | 亮 | `add_swiss_toc()` | 6 大篇章无框顶线目录 + 底部核心判断 |
| **`L03`** | 玄石深蓝篇章分隔页 | 暗 | `add_swiss_divider()` | 64pt 巨型章号 + 4 栏竖细线导读 |
| **`L04`** | 投行旗舰数据页 | 亮 | `add_open_kpi_strip` + 图 + `add_ib_table` + 判断 | 核心回报、市场量价、敏感性测算 |
| **`L05`** | 双图 / 双高盛表并排对比 | 亮 | 双 `add_seamless_chart` 或双 `add_ib_table` | 双赛道、双板块同口径横向对标 |
| **`L06`** | 无框多栏 / 2×2 象限总结 | 亮 | 3 档 / 4 栏 / 四象限顶线布局 | 章节复盘、商业模式阵营拆解 |
| **`L07`** | 原生矢量五点评分矩阵 | 亮 | `add_visual_scorecard()` | **替代 6–12 行密字表**：圆点评分 + 比例进度条 |
| **`L08`** | 多楼栋建筑立体剖面落位图 | 亮 | `add_elevation_diagram()` | **替代分栋分层规划表**：层高标尺 + 色带 + 沿街/地库基座 |
| **`L09`** | 合规与硬件门禁核查清单 | 亮 | `add_compliance_gates()` | **替代准入条件表**：编号横条 + 达标/待核/否决标签 |
| **`L10`** | 瀑布桥 + 暗夜深蓝摘要塔 | 亮+暗 | `plot_waterfall_bridge()` + `add_navy_summary_tower()` | 三年现金流构成、P&L 桥接与表外增益 |
| **`L11`** | 杂志锐角实景图库 + 工程细则 | 亮 | 2×2 / 3×2 `add_editorial_photo()` | 对标竞品实地调研图集与装修标准 |
| **`L12`** | 左侧 KPI 表格 + 右侧通高实景图 | 亮 | 左数据 + 右通高 `add_editorial_photo()` | 门头焕新、公区微改、主力店招引落位 |
| **`L13`** | 分阶段执行推进与止损检查阀 | 亮 | `add_stage_stepper()` | D30 / D90 / D365 推进路线与底部风控止损条 |
| **`L14`** | 矢量比例预算拆解条 + 右侧要点 | 亮 | `add_proportional_split_bar()` | 资金拆解、户型配比、渠道结构可视化 |
| **`L15`** | 暗夜深蓝三柱终极决算页 | 暗 | `add_dark_verdict_columns()` | 多路径战略对比（空置 vs 降价 vs 推荐方案）+ 授权条 |
| **`L16`** | 暗夜深蓝高管致谢封底 | 暗 | `add_swiss_closing()` | 致谢收官与答疑页 |

---

## 🛡️ 12 项跨平台自动质检门禁 + 原生演讲提词本（v2.0 新增）

不需要安装 Office 也能在 Windows / macOS / Linux / GitHub Actions CI 上一键体检任何 `.pptx`：

```bash
# 1. 运行 12 项 P0/P1 自动体检 + 校验 15 分钟讲述预算 + 一键导出可打印的《演讲提词本.md》
python scripts/validate_pptx_deck.py output/demo_swiss_institutional_deck.pptx \
  --require-notes --strict-layout --target-minutes 15 \
  --export-notes-md output/demo_rehearsal_script.md

# 2. 运行 WPS / PowerPoint（Windows）或 LibreOffice（macOS/Linux）1600×900 真实渲染拼图验收
python scripts/wps_export_audit.py output/demo_swiss_institutional_deck.pptx

# 3. 局部精修后，仅极速重导指定页码并刷新对应拼图
python scripts/wps_export_audit.py output/demo_swiss_institutional_deck.pptx --slides 2,5,7
```

**`validate_pptx_deck.py` 自动拦截的 12 类高发缺陷**：
1. 非 `13.333" × 7.500"` 标准 16:9 瑞士画幅；
2. 任何图形/文本框越出画布边界；
3. 浅色正文页元素下沿侵入 `y > 6.94"` 脚注安全区；
4. 顶部单行行动标题视觉长度超 38 汉字（防折行撞线）；
5. 全册任意字号跌破 `6.8pt` 投影可读底线；
6. 混入 SaaS 圆角矩形（`ROUNDED_RECTANGLE` 一票否决）；
7. 高盛三线表残留可见竖线边框（XML 级精准扫描 `a:lnL / a:lnR`）；
8. 残留 AI 套话黑话（`铁律/降维/王牌/杀手锏/生死线/暴雷/穿仓/★/核心导读`）或 `[必填]/TODO/XXX万` 占位符；
9. 未登记版式 ID、连续 3 页撞版或全册版式多样性不足；
10. 全册缺少深色锚点页或连续 12+ 页全白无呼吸感；
11. 缺失 PowerPoint 原生演讲者备注（开启 `--require-notes`）或总时长偏离目标 >25%；
12. 自动把所有页面的 `【本页目的】【核心讲述要点】【衔接下一页】【股东会 / CFO 追问预案】` 汇总输出为 `演讲提词本.md`！

---

## 💬 6 个开箱即用的实战提示词配方（直接复制给 AI）

1. **商业地产 / 商办盘活股东会汇报**
   > “请调用 `swiss-institutional-ppt` 技能，用默认的 `jll-crimson` 主题，把我这份《商办公寓盘活调研报告.md》做成 20 分钟向股东会汇报的可编辑 PPT。先核验所有 IRR 和三年现金流加总，分栋落位用 `L08` 建筑剖面图，业态筛选用 `L07` 评分矩阵，终页用 `L15` 暗夜三柱决算，并给每页写好演讲提词和 CFO 追问预案，最后跑完 `validate_pptx_deck.py` 和 WPS 视觉拼图验收再交给我。”
2. **绿城 / 国企平台长租资产运营方案（深松柏风）**
   > “用 `swiss-institutional-ppt` 的 `cbre-emerald` 主题，把这份长租公寓轻资产代管方案做成 18 页董事会提报 PPT，重点突出合规门禁（`L09`）与 30/90/180 天止损阀（`L13`），并导出打印版《演讲提词本.md》。”
3. **甲方定制企业品牌色路演**
   > “甲方企业标准色是 `#1E40AF`，请先运行 `swiss_theme.py brand '#1E40AF'` 生成通过 WCAG 对比度审计的品牌主题 JSON，再基于该主题生成 15 页投研汇报 PPTX，确保 Matplotlib 图表和表格边线全部同步品牌色。”
4. **把现有丑 PPT 重构为瑞士投行风**
   > “读取我当前目录下的 `old_deck.pptx`，保留核心业务数据并复核加总逻辑，用 `swiss-institutional-ppt`（`knight-bronze` 温润建筑专刊风）彻底去圆角套壳、去竖线表，重构为 100% 原生可编辑的精装版本。”
5. **只做 PPT 体检与演讲稿补齐**
   > “对这份 `report.pptx` 跑一遍 `validate_pptx_deck.py`，列出所有 P0/P1 排版与禁用词问题，修复后为每页补充董事会级演讲者备注与 CFO 追问预案。”
6. **高盛资本市场 REITs 路演**
   > “使用 `swiss-institutional-ppt` 的 `goldman-cobalt` 主题，基于这份 Excel 运营底稿绘制无框 300-DPI 瀑布桥接图与三线灵敏度表，输出 12 页机构路演 PPTX。”

---

## 📂 仓库目录结构

```text
dc-ppt-daili-style/
├── README.md                            # 中文完整图文手册（本文件）
├── README.en.md                         # English Full Documentation
├── SKILL.md                             # AI Agent Skill 6 步标准执行入口（7 问立项 + 双质检闭环）
├── CONTRIBUTING.md                      # 社区贡献规范与新增版式/主题提交流程
├── LICENSE                              # MIT 开源协议
├── requirements.txt                     # 跨平台 Python 依赖（Windows/macOS/Linux）
├── .github/
│   ├── workflows/ci-validate.yml        # GitHub Actions 自动化 CI（4 主题 + 品牌色 + 12 项门禁实测）
│   ├── ISSUE_TEMPLATE/                  # Bug 反馈与新原型/主题需求表单
│   └── pull_request_template.md
├── references/                          # 渐进式披露专业参考手册
│   ├── visual_system_spec.md            # 方向 B 视觉规范、16:9 网格与七大反模式禁令
│   ├── themes.md                        # 4 套机构预设色板 + WCAG 品牌色生成器指南
│   ├── layout_lock.md                   # L01–L16 锁定版式注册表与节奏防撞版规范
│   ├── layout_archetypes.md             # 去表格化六步决策树速查
│   ├── chart_style_guide.md             # 300-DPI 无框白底图表防碰撞规范
│   ├── presenter_notes.md               # 原生 PowerPoint 演讲者备注与 CFO 问答预案规范
│   ├── image_guidelines.md              # 建筑实景图裁切与零文字 AI 效果图提示词规范
│   └── checklist.md                     # 64 页实战踩坑提炼的 P0/P1/P2 终检清单
├── scripts/                             # 100% 原创 MIT 生产级 Python 工具链
│   ├── swiss_theme.py                   # 多主题系统 + WCAG 2.1 企业品牌色生成器 CLI
│   ├── swiss_ppt_kit.py                 # 100% 原生可编辑 PowerPoint 矢量排版与图形引擎
│   ├── swiss_chart_kit.py               # 主题同步 300-DPI 无框 Matplotlib 图表原语
│   ├── validate_pptx_deck.py            # 跨平台 12 项 PPTX 质检门禁 + 演讲提词本导出 CLI
│   └── wps_export_audit.py              # 静态审计 + WPS/PowerPoint/LibreOffice 1600×900 视觉拼图 CLI
├── examples/
│   └── demo_swiss_deck.py               # 支持 --theme 的 8 页旗舰示范生成脚本（含全页演讲备注）
└── resources/                           # 6 张 1600×900 真实标杆渲染图
```

---

## 📜 开源协议与致谢

本项目采用 [MIT License](LICENSE) 开源，所有 Python 排版引擎、主题算法与质检脚本均为 100% 原创实现。欢迎房地产策划代理、资管运营、投研分析及 AI Agent 开发者自由使用、二开与提交 PR。
