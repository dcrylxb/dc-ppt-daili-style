# -*- coding: utf-8 -*-
"""
Runnable 8-slide flagship showcase demo for Swiss Institutional PPT System (v2.0).

Features demonstrated:
  - Multi-theme CLI switch (--theme jll-crimson | cbre-emerald | knight-bronze | goldman-cobalt | custom.json)
  - 8 distinct registered locked layouts (L01, L04, L07, L08, L13, L10, L15, L16) — zero repetition
  - Seamless 300-DPI charts synced to active theme canvas
  - Structured native PowerPoint Presenter View speaker notes + CFO Q&A Defense on every slide (15.0 min budget)

Run:
    python examples/demo_swiss_deck.py
    python examples/demo_swiss_deck.py --theme cbre-emerald --out output/demo_cbre.pptx
    python scripts/validate_pptx_deck.py output/demo_swiss_institutional_deck.pptx --require-notes --strict-layout --target-minutes 15
"""
from __future__ import annotations
import argparse
import os
import sys

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT_DIR, "scripts"))

import swiss_ppt_kit as sk
import swiss_chart_kit as sc

OUT_DIR = os.path.join(ROOT_DIR, "output")
os.makedirs(OUT_DIR, exist_ok=True)


def build_demo(theme_ref: str = "jll-crimson", out_pptx: str = "") -> str:
    theme_id = sk.set_theme(theme_ref, sync_charts=True)
    wordmark = f"方向 B · 瑞士投行研报示范（{theme_id}）"

    # 1. Generate 2 seamless theme-synced 300-DPI demo charts
    ruler_png = sc.plot_horizontal_range_ruler(
        os.path.join(OUT_DIR, f"demo_range_ruler_{theme_id}.png"),
        items=[
            ("纯投资收益法 (4%年化)",  2100, 2900, sc.C_CRIMSON),
            ("同板块成交比价",         1900, 3200, sc.C_SLATE),
            ("同板块挂牌比价",         3100, 3900, sc.C_MIDBLUE),
            ("自用替代 (月租2,000)",   3400, 4400, sc.C_STEEL),
            ("自用替代 (月租2,500)",   4600, 6000, sc.C_NAVY),
        ],
        ref_line=4000, ref_label="拟定 4,000 元/㎡",
        xlabel="测算单价区间（元/㎡）", xlim=(0, 7100),
    )

    wf_png = sc.plot_waterfall_bridge(
        os.path.join(OUT_DIR, f"demo_waterfall_{theme_id}.png"),
        labels=["冷启动\n改造", "西栋自用\n销售净现", "低区电竞\n包租净现", "长租滚动\n快装净额",
                "东栋保租\n联合分成", "沿街底商\n租售回现", "车位及\n政企奖补", "三年累计\n净现金流"],
        deltas=[-31.4, 3421.7, 91.5, -262.7, 70.6, 461.1, 201.8, 3952.6],
        ylabel="净现金流（万元）", unit="万",
    )

    # 2. Build 8-slide 100% editable native vector showcase PPTX
    prs = sk.new_swiss_prs()

    # Slide 1: L01 Cover (Dark)
    s1 = sk.add_swiss_cover(
        prs,
        org_kicker=f"商业地产与资产运营专题示范  ·  THEME: {theme_id.upper()}",
        part_tag="SWISS INSTITUTIONAL RESEARCH  ｜  JLL × SAVILLS × GOLDMAN",
        title_lines="商业地产与商办公寓\n市场深度调研及\n资产盘活操盘报告",
        subtitle="100% 原生可编辑 PowerPoint 矢量排版体系，内置 4 套机构色板、16 套锁定版式、\n原生演讲者提词备注与 12 项自动化 PPTX 质检门禁，专治圆角套壳与密字大表。",
        kpis=[("508 套", "存量现房盘活"), ("16 套版式", "锁定去表格库"), ("+3,953 万", "三年净现金流"), ("3,780 万", "留存资产现值")],
        footer_meta="v2.0 示例演示稿  ｜  github.com/dcrylxb/dc-ppt-daili-style  ｜  100% Native Editable PPTX",
        slide_id="S01",
    )
    sk.add_speaker_notes(
        s1,
        purpose="开场 60 秒向董事会亮明核心结论：存量商办并非只能降价抛售，通过分栋运营可实现三年净回现近 4,000 万。",
        talking_points=[
            "先报底牌：本方案对应 508 套存量商办现房，测算三年累计净现金流 +3,953 万元，并留存 3,780 万元满租熟资产。",
            "全篇分为市场价值重估、业态筛选、三栋立体落位、分阶段执行与董事会决算五大环节，总计 15 分钟。",
        ],
        transition="接下来先算一笔最硬的财务账：为什么常规散售投资逻辑已经走不通。",
        minutes=1.0,
        qna_defense="若股东一上来问前期要投多少钱，直接答：首期冷启动改造 31.4 万 + 首批样板 90 万，后续全部由售房回款滚动覆盖，不向股东追加大额垫资。",
    )

    # Slide 2: L04 North Star Flagship Data Spread (Light)
    s2 = sk.add_swiss_slide(prs, layout_id="L04", slide_id="S02")
    sk.add_swiss_header(s2, "01 / 标杆数据页 L04 · 开放式大数字 + 无框图表 + 投行三线表",
                        "四种价值口径清晰定音：4,000 元/㎡ 只对自用替代成立，纯投资账难以说服市场",
                        wordmark=wordmark)
    sk.add_open_kpi_strip(s2, [
        ("4.77% / 4.42%", "主流月租毛回报 / 房东自管静态净回报", False),
        ("+0.65% / +2.49%", "27 年真实年化 IRR（残值 0 / 留 50% 残值）", True),
        ("2,100–2,900 元/㎡", "要求 4% 真实年化时纯投资客合理毛坯买价", True),
    ], y=1.38, h=0.92)
    sk.add_seamless_chart(s2, sk.MARGIN_L, 2.52, 6.45, 4.24, ruler_png, title="四种价值口径测算单价区间对比（元/㎡）")
    rx, rw = sk.MARGIN_L + 6.75, sk.CONTENT_W - 6.75
    sk.add_ib_table(
        s2, rx, 2.52, rw, 2.50,
        ["情景（月租×出租率）", "毛回报", "静净(自/托)", "IRR(残0)", "IRR(留50%)"],
        [
            ["1,200元 × 85%", "4.09%", "自3.77%\n托3.47%", "自-0.59%\n托-1.23%", "自+1.64%\n托+1.23%"],
            ["1,400元 × 85%（主流）", "4.77%", "自4.42%\n托4.07%", "自+0.65%\n托-0.02%", "自+2.49%\n托+2.02%"],
            ["1,650元 × 92%（较好）", "6.08%", "自5.74%\n托5.28%", "自+2.86%\n托+2.13%", "自+4.14%\n托+3.58%"],
        ],
        [1.56, 0.72, 1.00, 1.00, 1.00], highlight_rows=[1], right_cols=[1, 2, 3, 4],
        crimson_cells={(1, 3), (1, 4)}, font_size=8.0, header_size=8.2, title="三档租金敏感性投行三线表"
    )
    sk.add_editorial_verdict(
        s2, rx, 5.26, rw, 1.46, "核心判断",
        "所有表格均采用无竖线高盛三线表规范（1.5pt 顶线、0.5pt 行线、1.25pt 底线、数字右对齐）；图表零外框无缝融于主题画布，彻底释放视觉呼吸感。",
        font_size=9.0
    )
    sk.add_swiss_footnote(s2, "注：本页 100% 由 swiss_ppt_kit + swiss_chart_kit 原生生成；毛回报=月租×出租率×12/总投入，静态净回报已扣空置期物业费与维修预提。")
    sk.add_speaker_notes(
        s2,
        purpose="用全口径财务测算统一股东认知：4,000 元卖给纯收租投资客算不过账，必须转向经营自用与运营盘活。",
        talking_points=[
            "先看左上角三个大数字：主流 1,400 元月租对应毛回报 4.77%，但考虑商业土地仅剩 27 年产权折旧，真实年化 IRR 仅 +0.65% 至 +2.49%。",
            "看左侧标尺图：只有能省下每月 2,000–2,500 元住播双租的实体自用客，才支撑得住 4,000 元/㎡ 的定价。",
        ],
        transition="既然不能只靠纯散售，全城 8 种主流商办盘活业态里究竟哪些能落地？请看下一张评分矩阵。",
        minutes=2.5,
        qna_defense="若财务总监追问 4.42% 净回报的扣项口径：按现行市场惯例租期内物业费由租客承担，仅扣除 15% 空置期房东自担物业费及 3% 年维修备付，测算经 Python 交叉核验无误。",
    )

    # Slide 3: L07 Native Vector Visual Scorecard Matrix (Light)
    s3 = sk.add_swiss_slide(prs, layout_id="L07", slide_id="S03")
    sk.add_swiss_header(s3, "02 / 去表格化 L07 · 原生矢量圆点评分与回本进度条矩阵",
                        "把 8 行密字对比大表重构为“圆点评分 + 比例进度条”矩阵，3 秒锁定主力业态",
                        wordmark=wordmark)
    sk.add_visual_scorecard(
        s3, sk.MARGIN_L, 1.46, 8.68, 5.26,
        ["业态类别", "市场需求", "硬件适配", "回本周期", "出资方式", "项目落位 / 裁决"],
        [
            {"label": "主力\n核心", "color": sk.EMERALD, "tint": sk.BG_EMERALD_TINT, "rows": [
                ("直播工作室",   5, 5, 2.0, "1.5–2.5年", "买家自装",   "西栋 2–11F"),
                ("品牌长租公寓", 5, 4, 3.8, "3.0–4.5年", "甲方轻装",   "中栋 6–12F"),
                ("整栋保租房",   4, 5, 5.7, "5.2–6.2年", "合作方全出", "东栋整栋"),
            ]},
            {"label": "补充\n备选", "color": sk.BRONZE, "tint": sk.BG_BRONZE_TINT, "rows": [
                ("连锁电竞酒店", 4, 4, 3.0, "2.5–3.5年", "运营方带资", "中栋 2–5F"),
                ("医院陪护短租", 4, 4, 2.5, "2.0–3.0年", "甲方轻装",   "中栋 13–15F"),
                ("普惠月子中心", 3, 3, 3.2, "2.5–4.0年", "母婴机构",   "西栋高区限时"),
            ]},
            {"label": "引流\n剔除", "color": sk.CRIMSON, "tint": sk.BG_CRIMSON_TINT, "rows": [
                ("纯共享办公",   2, 3, None, None, None, "区域不盈利，仅作独栋免费引流入口"),
                ("失能养老院",   4, 1, None, None, None, "无医用担架梯 + LOFT 禁梯，硬件一票否决"),
            ]},
        ]
    )
    sk.add_vline(s3, sk.MARGIN_L + 8.82, 1.48, 5.22, pt=0.65)
    sk.add_editorial_notes_stack(s3, sk.MARGIN_L + 8.96, 1.54, sk.CONTENT_W - 8.96, 5.14, [
        ("01 /", "西翼现金流引擎", "承接外溢产业自用客群，靠低首付 + 政策包实现稳价回现。", True),
        ("02 /", "中翼样板现金牛", "低区电竞、中区品牌长租、高区陪护短租，做出真实满租水单。", False),
        ("03 /", "东翼零出资盘活", "锁死单一产权申报保租房切民水民电与低税，引入合作方带资。", False),
    ], num_prefix=True)
    sk.add_swiss_footnote(s3, "组件调用：swiss_ppt_kit.add_visual_scorecard() — 全部圆点与进度条均为 PowerPoint 原生矢量图形。")
    sk.add_speaker_notes(
        s3,
        purpose="展示业态筛选纪律：不是拍脑袋上业态，而是按需求、硬件、回本与出资方四维量化裁决。",
        talking_points=[
            "绿色第一梯队锁定三驾马车：直播工作室负责快速回现、品牌长租做出满租水单、东栋整栋保租房实现甲方零出资。",
            "红色底线坚决剔除失能养老（硬件一票否决）和纯收费共享办公（改作免费引流入口）。",
        ],
        transition="选出的主力与补充业态如何在一张空间图纸上互不干扰？我们直接看下一张五栋立体剖面落位图。",
        minutes=2.0,
        qna_defense="若被问为什么不做整栋养老：本案电梯井道不满足医用担架梯净深要求，且 5.55m LOFT 内部楼梯对失能老人构成硬伤。",
    )

    # Slide 4: L08 Native Vector Multi-Tower Architectural Elevation Cutaway (Light)
    s4 = sk.add_swiss_slide(prs, layout_id="L08", slide_id="S04")
    sk.add_swiss_header(s4, "03 / 去表格化 L08 · 通用多楼栋建筑立体剖面落位图",
                        "自西向东动静彻底隔离：把分栋分层文字大表转化为直观的建筑立面剖切总图",
                        wordmark=wordmark)
    sk.add_elevation_diagram(
        s4, max_floors=15, ticks=[1, 2, 5, 6, 11, 12, 14, 15],
        buildings=[
            {"title": "", "width_ratio": 1.0, "floors": 2.5,
             "lowrise_label_above": "西侧独栋 · 142㎡\n创客引流空间\n共享棚 + 免费工位",
             "bands": [(1, "聚客引流入口", sk.BG_BRONZE_TINT, sk.BRONZE, sk.BRONZE)]},
            {"title": "西栋 · 156套 · 自用销售", "width_ratio": 1.6, "floors": 14, "bands": [
                (3, "12–14F (5.20m · 36套)\n整层招商（90天未售转散售）", sk.BG_TINT, sk.NAVY, sk.SLATE_LIGHT),
                (11, "2–11F (5.55m · 120套)\n\n住播创客工作室\n自用销售 · 均价 4,000 元/㎡", sk.BRONZE, sk.INK_WHITE, None),
            ]},
            {"title": "中栋 · 196套 · 持有运营样板", "title_crimson": True, "width_ratio": 1.75, "floors": 15, "bands": [
                (3.1, "13–15F (40套) [梯控隔离]\n医院陪护 & 商旅短租", sk.STEEL, sk.INK_WHITE, None),
                (6.2, "6–12F (98套) [刷脸门禁]\n品牌长租青年公寓\n轻资产委托代管", sk.EMERALD, sk.INK_WHITE, None),
                (3.7, "2–5F (50套) [锁层隔离]\n连锁电竞酒店 · 带资包租", sk.NAVY, sk.INK_WHITE, None),
                (2.0, "1F 官方租售运营中心 + 共享洗烘客厅", sk.BG_TINT, sk.NAVY, sk.CRIMSON),
            ]},
            {"title": "东栋 · 156套 · 零散售整栋", "width_ratio": 1.6, "floors": 14, "bands": [
                (14, "2–14F (156套 · 0 散售)\n\n整栋保障性租赁住房\n民水民电 · 低税 5.69%\n合作方全出资分成", sk.NAVY, sk.INK_WHITE, None),
            ]},
            {"title": "", "width_ratio": 1.0, "floors": 2.5,
             "lowrise_label_above": "东侧独栋 · 228㎡\n通燃气现炒食堂\n全盘餐饮配套",
             "bands": [(1, "独立烟道 · 服务全盘", sk.BG_CRIMSON_TINT, sk.CRIMSON, sk.CRIMSON)]},
        ],
        base_layers=[
            ("首层沿街", sk.NAVY, "沿街 31 间底商 ｜ 生鲜超市 · 早茶夜宵 · 菜鸟驿站 · 前置仓（首年免租交物业费）", sk.BG_TINT),
            ("地下车库", sk.STEEL, "地下 400 个非人防产权车位 ｜ 购房换购 · 租客包月 100 元/月 · 货梯直达地库", sk.BG_WHITE),
        ],
        axis_zones=["← 西侧动区（经营 / 直播 / 引流）", "中轴过渡（电竞 + 青年长租 + 陪护）", "东侧静区（整栋人才寓 + 食堂）→"],
    )
    sk.add_swiss_footnote(s4, "组件调用：swiss_ppt_kit.add_elevation_diagram() — 支持任意楼栋数、层高比例与基座层次配置。")
    sk.add_speaker_notes(
        s4,
        purpose="一图讲透空间隔离逻辑：西动东静、中栋垂直梯控锁层，消除“混住扰民”与“产权破碎无法报保租房”两大隐患。",
        talking_points=[
            "西栋面向外部产业带客群，主打自用销售回现；东栋坚决一套不散售，保住单一产权资格以换取民水民电和 5.69% 综合低税。",
            "中栋通过刷脸梯控将 2–5F 电竞、6–12F 青年长租、13–15F 陪护短租物理隔离，首层打造租售运营中心。",
        ],
        transition="落位图定下来之后，分三年怎么按节奏推进、如何设止损检查阀？请看下一张执行路线图。",
        minutes=2.0,
        qna_defense="若股东担心电竞影响楼上长租：2–5F 设为独立锁层与独立隔音门禁，外卖由一楼智能柜集中存取，不与 6F 以上长租租客混乘电梯。",
    )

    # Slide 5: L13 Connected Multi-Stage Execution Stepper (Light)
    s5 = sk.add_swiss_slide(prs, layout_id="L13", slide_id="S05")
    sk.add_swiss_header(s5, "04 / 路线图原型 L13 · 分阶段执行推进与止损检查阀",
                        "小步快跑、以售养运：设置 30 / 90 / 180 天三道硬止损阀，严控甲方垫资敞口",
                        wordmark=wordmark)
    sk.add_stage_stepper(
        s5, sk.MARGIN_L, 1.54, sk.CONTENT_W, 5.14,
        stages=[
            {
                "phase": "PHASE 01 · D1–D30",
                "title": "冷启动亮灯与首批样板",
                "hero_metric": "31.4 万",
                "bullets": [
                    "完成官方租售运营中心门头微改造与沿街亮化工程",
                    "底商免租引入生鲜便利、快递驿站与现炒食堂，先点亮人气",
                    "西栋 4 间不同主题实景样板间（住播/轻办/长租）同步开放",
                    "启动东栋保租房纳保预审与电竞品牌带资踏勘签约",
                ],
                "gate": "D30 检查阀：底商意向签约 ≥ 40%，实景样板开放，无超预算支出",
                "is_accent": False,
            },
            {
                "phase": "PHASE 02 · D31–D90",
                "title": "西栋起量与中栋首批满租",
                "hero_metric": "回现 > 800 万",
                "bullets": [
                    "西栋 2–11F 面向产业带精准拓客，首季完成 25–35 套认购回款",
                    "中栋 6–7F 首批 30 套长租轻装开业，用真实出租率验证租金带",
                    "中栋 2–5F 电竞运营方进场施工，锁死 50 套稳定保底租金流",
                    "AI 视频矩阵与线下产业园区驻点双向放量，跑通低成本获客",
                ],
                "gate": "D90 止损阀：西栋若签约 < 15 套或长租首月去化 < 60%，立刻暂停二批装修垫资",
                "is_accent": True,
            },
            {
                "phase": "PHASE 03 · D91–D365",
                "title": "滚动复投、东栋纳保与整盘盘活",
                "hero_metric": "全年 +521 万",
                "bullets": [
                    "仅用西栋销售净回款滚动推进中栋 8–12F 轻装与高区陪护短租",
                    "东栋完成保租房认定并移交合作方全出资改造，切入民水民电",
                    "西栋 12–14F 满 90 天未整层签约则自动转入常规高区散售",
                    "年底形成“西栋持续回现 + 中东栋稳定收租”双现金流引擎",
                ],
                "gate": "D365 考核阀：全年净现金流转正 ≥ 500 万，中栋运营出租率 ≥ 85%",
                "is_accent": False,
            },
        ]
    )
    sk.add_swiss_footnote(s5, "组件调用：swiss_ppt_kit.add_stage_stepper() — 原生阶段推进箭头与底部左色条风控止损阀。")
    sk.add_speaker_notes(
        s5,
        purpose="打消股东最大的顾虑——怕先砸一大笔装修钱最后租不出去，通过 30/90/180 天三道硬止损阀锁死风险。",
        talking_points=[
            "第一阶段只花 31.4 万做冷启动硬件与亮灯，不做大规模毛坯垫资。",
            "重点强调 D90 止损阀：只有西栋卖动了、首批 30 套长租租满 60% 以上，才放行第二批滚动轻装。",
        ],
        transition="在这套严控垫资的节奏下，三年全口径现金流瀑布账长什么样？我们看下一页财务桥接图。",
        minutes=2.0,
        qna_defense="若问首年现金流最紧张的月份：集中在第 2–3 个月（冷启动 + 首批 30 套轻装约 121 万），只要西栋售出 6 套即可全额回正。",
    )

    # Slide 6: L10 Waterfall Bridge + Solid Obsidian Navy Summary Tower (Light + Dark Tower)
    s6 = sk.add_swiss_slide(prs, layout_id="L10", slide_id="S06")
    sk.add_swiss_header(s6, "05 / 财务视觉 L10 · 现金流瀑布桥接图 + 玄石深蓝摘要塔",
                        "基准情景三年累计净回笼现金 +3,952.64 万元，同步沉淀满租运营资产",
                        wordmark=wordmark)
    sk.add_seamless_chart(s6, sk.MARGIN_L, 1.44, 7.65, 3.84, wf_png, title="2027–2029 三年净现金流构成瀑布图（万元）")
    sk.add_hline(s6, sk.MARGIN_L, 5.42, 7.65, pt=0.65)
    sk.add_open_kpi_strip(s6, [
        ("+521.28 万", "2027 首年（扣启动即转正）", False),
        ("+1,428.66 万", "2028 次年（销售放量）", False),
        ("+2,002.70 万", "2029 第三年（清盘+满租）", True),
    ], y=5.56, h=1.18, x=sk.MARGIN_L, w=7.65, bottom_rule=False)
    sk.add_navy_summary_tower(
        s6, sk.MARGIN_L + 7.99, 1.44, sk.CONTENT_W - 7.99, 5.32,
        kicker="三年累计净现金流（全口径扣税佣投入）",
        hero_val="+3,952.64 万",
        rows=[
            ("西栋销售及先租后售", "+3,421.70 万", "三年清盘 156 套", True),
            ("沿街底商租售",       "+461.14 万",   "免租起租 + 售 8 间熟铺", False),
            ("车位及政企奖补",     "+201.77 万",   "售 105 位 + 月卡 + 奖补", False),
            ("低区电竞包租",       "+91.47 万",    "50 套 · 28 元/间/天", False),
            ("东栋保租房分成",     "+70.63 万",    "甲方 0 出资 · 5.69% 低税", False),
            ("中栋长租含滚动快装", "-262.67 万",   "已扣 494.4 万装修形成资产", False),
            ("冷启动改造底座",     "-31.40 万",    "一次性硬件与北街亮化", False),
        ],
        footer_note="表外增益（未计入上表）：三年另省空置物业费 319.50 万元，期末仍持有估值 3,780 万满租熟资产。",
    )
    sk.add_swiss_footnote(s6, "组件调用：swiss_chart_kit.plot_waterfall_bridge() + swiss_ppt_kit.add_navy_summary_tower()。")
    sk.add_speaker_notes(
        s6,
        purpose="把三年所有收支项摊在一页瀑布图与右侧全口径深蓝账单塔里，做到财务透明、加总零尾差。",
        talking_points=[
            "左侧瀑布图一眼看清回现主力：西栋销售贡献 +3,421.7 万，沿街底商 +461.1 万，中栋长租三年净额 -262.7 万是因为已全额扣除 494.4 万装修形成固定资产。",
            "特别提醒表外两笔隐形红利：三年少交空置物业费 319.5 万，以及期末还握在手里的 3,780 万满租经营性熟资产。",
        ],
        transition="最后我们把三种战略路径摆在同一张暗夜决算台上，请董事会拍板。",
        minutes=2.5,
        qna_defense="若财务总监核对加总：-31.40 + 3421.70 + 91.47 - 262.67 + 70.63 + 461.14 + 201.77 = +3952.64 万；三年分年 521.28 + 1428.66 + 2002.70 = +3952.64 万，分毫不差。",
    )

    # Slide 7: L15 Obsidian Navy 3-Column Boardroom Final Verdict (Dark)
    s7 = sk.add_swiss_slide(prs, bg_color=sk.NAVY, layout_id="L15", slide_id="S07", tone="dark")
    sk.add_swiss_header(s7, "06 / 股东会决算 L15 · 玄石深蓝三柱终极对比",
                        "空置三年亏 445 万，抛售少收 4,728 万，唯有“自用销售 + 持有运营”最优解",
                        wordmark=wordmark, dark=True)
    sk.add_dark_verdict_columns(
        s7,
        columns=[
            ("路径一 · 维持现状空置", "持续失血", "-445 万", "三年刚性空置物业费支出", False, [
                ("货值状态", "土地年限白白缩水，毛坯持续老化折价"),
                ("期末状态", "508 套继续空置，底商长期黑灯"),
                ("协同影响", "商业黑街拉低南区住宅看房估值"),
                ("前期投入", "0 元（但每年刚性失血约 148 万）"),
            ]),
            ("路径二 · 降价 2,500 抛售", "亏钱滞销", "-4,728 万", "较 4,000 元/㎡ 直接货值损失", False, [
                ("去化现实", "常规散售冰封，降价亦难批量走量"),
                ("期末状态", "资产低价流散，后续物业管理混乱"),
                ("协同影响", "低价商办砸穿全盘价格认知体系"),
                ("前期投入", "0 元（全城横向仍逊成熟二手小户）"),
            ]),
            ("路径三 · 本方案：自用+运营", "推荐拍板", "+3,953 万", "三年净现金流 · 另留 3,780 万熟资产", True, [
                ("货值守位", "守稳 4,000 元/㎡，另减物业费 319.5 万"),
                ("期末状态", "西栋清盘；中东栋及底商满租年收 268 万"),
                ("协同影响", "生鲜食堂亮灯开业，托高住宅成交均价"),
                ("前期投入", "启动 31.4 万 + 首批 90 万，余款售房滚动"),
            ]),
        ],
        resolution_lead="提请投委会授权",
        resolution_body="批准三栋分治定位、西栋 4,000 元自用定价、东栋锁死保租房及 31.40 万元冷启动改造预算。",
    )
    sk.add_speaker_notes(
        s7,
        purpose="收口促成决策：用极具冲击力的暗夜三柱对比，让“不作为的隐性亏损”可视化，推动投委会现场授权。",
        talking_points=[
            "不拍板并不是零成本：空置三年刚性失血 445 万，降价甩卖则直接砸掉 4,728 万货值并连累住宅定价。",
            "请求今天批准底部香槟金横条上的四项核心授权，团队 72 小时内启动北街亮灯与首批样板施工。",
        ],
        transition="以上为本次汇报全部内容，欢迎各位股东与财务领导质询。",
        minutes=2.0,
        qna_defense="若投委会希望再保守一层：可先仅授权 31.4 万冷启动亮灯与西栋样板，待 D30 看到北街签约进度与产业带蓄客实效后，再批中栋首批 90 万轻装。",
    )

    # Slide 8: L16 Closing (Dark)
    s8 = sk.add_swiss_closing(
        prs,
        report_title="Direction B · Swiss Institutional Real Estate PPT System (v2.0)",
        summary_lines="4 套机构色板 · 16 套锁定去表格原型 · 原生演讲提词备注 · 12 项跨平台 PPTX 质检门禁",
        presenter_footer="https://github.com/dcrylxb/dc-ppt-daili-style",
        slide_id="S08",
    )
    sk.add_speaker_notes(
        s8,
        purpose="致谢并进入自由问答与决议签署环节。",
        talking_points=[
            "感谢各位股东聆听，完整财务底稿与逐栋落位清单已备好，随时可调取核对。",
        ],
        minutes=1.0,
    )

    if not out_pptx:
        suffix = "" if theme_id == "jll-crimson" else f"_{theme_id}"
        out_pptx = os.path.join(OUT_DIR, f"demo_swiss_institutional_deck{suffix}.pptx")
    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    prs.save(out_pptx)
    print(f"SUCCESS: Generated {len(prs.slides)}-slide demo deck ({theme_id}) -> {out_pptx}")
    return out_pptx


def main():
    parser = argparse.ArgumentParser(description="Build 8-slide Swiss Institutional PPT v2.0 showcase deck")
    parser.add_argument("--theme", default="jll-crimson",
                        help="Theme preset ID (jll-crimson | cbre-emerald | knight-bronze | goldman-cobalt) or custom JSON path")
    parser.add_argument("--out", default="", help="Output .pptx file path")
    args = parser.parse_args()
    build_demo(theme_ref=args.theme, out_pptx=args.out)


if __name__ == "__main__":
    main()
