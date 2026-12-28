# -*- coding: utf-8 -*-
"""
Runnable 7-slide showcase demo for Direction B Swiss Institutional PPT System.
Run:
    python examples/demo_swiss_deck.py
Outputs:
    output/demo_swiss_institutional_deck.pptx
"""
import os
import sys

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT_DIR, "scripts"))

import swiss_ppt_kit as sk
import swiss_chart_kit as sc

OUT_DIR = os.path.join(ROOT_DIR, "output")
os.makedirs(OUT_DIR, exist_ok=True)


def main():
    # 1. Generate 2 seamless pure-white 300-DPI demo charts
    ruler_png = sc.plot_horizontal_range_ruler(
        os.path.join(OUT_DIR, "demo_range_ruler.png"),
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
        os.path.join(OUT_DIR, "demo_waterfall.png"),
        labels=["冷启动\n改造", "西栋自用\n销售净现", "低区电竞\n包租净现", "长租滚动\n快装净额",
                "东栋保租\n联合分成", "沿街底商\n租售回现", "车位及\n政企奖补", "三年累计\n净现金流"],
        deltas=[-31.4, 3421.7, 91.5, -262.7, 70.6, 461.1, 201.8, 3952.6],
        ylabel="净现金流（万元）", unit="万",
    )

    # 2. Build 7-slide 100% editable native vector showcase PPTX
    prs = sk.new_swiss_prs()

    # Slide 1: Cover
    sk.add_swiss_cover(
        prs,
        org_kicker="商业地产与资产运营专题示范  ·  DIRECTION B",
        part_tag="SWISS INSTITUTIONAL RESEARCH  ｜  JLL × SAVILLS × GOLDMAN",
        title_lines="商业地产与商办公寓\n市场深度调研及\n资产盘活操盘报告",
        subtitle="100% 原生可编辑 PowerPoint 矢量排版体系，彻底告别圆角卡片套壳与密字大表，\n以极净画廊白、玄石海军蓝、投行深红与瑞士极细网格重塑顶级研报视觉权威。",
        kpis=[("508 套", "存量现房盘活"), ("10 大原型", "去表格化图形"), ("+3,953 万", "三年净现金流"), ("3,780 万", "留存资产现值")],
        footer_meta="示例演示稿  ｜  github.com/dcrylxb/dc-ppt-daili-style  ｜  100% Native Editable PPTX",
    )

    # Slide 2: North Star Flagship Data Spread (KPI Strip + Seamless Chart + IB 3-Line Table + Left-Bar Verdict)
    s2 = sk.add_swiss_slide(prs)
    sk.add_swiss_header(s2, "01 / 标杆版式示范 · 开放式大数字 + 无框图表 + 投行三线表",
                        "四种价值口径清晰定音：4,000 元/㎡ 只对自用替代成立，纯投资账难以说服市场",
                        wordmark="方向 B · 瑞士投行研报示范")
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
        "所有表格均采用无竖线高盛三线表规范（1.5pt 顶线、0.5pt 行线、1.25pt 底线、数字右对齐）；图表零外框无缝融于纯白画布，彻底释放视觉呼吸感。",
        accent=sk.CRIMSON, font_size=9.0
    )
    sk.add_swiss_footnote(s2, "注：本页 100% 由 swiss_ppt_kit + swiss_chart_kit 原生生成，文字与表格可直接点击编辑。")

    # Slide 3: Native Vector Visual Scorecard Matrix
    s3 = sk.add_swiss_slide(prs)
    sk.add_swiss_header(s3, "02 / 去表格化示范一 · 原生矢量圆点评分与回本进度条矩阵",
                        "把 10 行密字对比大表重构为“圆点评分 + 比例进度条”矩阵，3 秒锁定主力业态",
                        wordmark="方向 B · 瑞士投行研报示范")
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
                ("纯共享办公",   2, 3, None, None, None, "乡镇不盈利，仅作独栋免费引流入口"),
                ("失能养老院",   4, 1, None, None, None, "无医用担架梯 + LOFT 禁梯，硬件一票否决"),
            ]},
        ]
    )
    sk.add_vline(s3, sk.MARGIN_L + 8.82, 1.48, 5.22, color=sk.RULE_LIGHT, pt=0.65)
    sk.add_editorial_notes_stack(s3, sk.MARGIN_L + 8.96, 1.54, sk.CONTENT_W - 8.96, 5.14, [
        ("01 /", "西翼现金流引擎", "承接外溢产业自用客群，靠低首付 + 政策包实现稳价回现。", True),
        ("02 /", "中翼样板现金牛", "低区电竞、中区品牌长租、高区陪护短租，做出真实满租水单。", False),
        ("03 /", "东翼零出资盘活", "锁死单一产权申报保租房切民水民电与低税，引入合作方带资。", False),
    ], num_prefix=True)
    sk.add_swiss_footnote(s3, "组件调用：swiss_ppt_kit.add_visual_scorecard() — 全部圆点与进度条均为 PowerPoint 原生矢量图形。")

    # Slide 4: Native Vector Multi-Tower Architectural Elevation Cutaway
    s4 = sk.add_swiss_slide(prs)
    sk.add_swiss_header(s4, "03 / 去表格化示范二 · 通用多楼栋建筑立体剖面落位图",
                        "自西向东动静彻底隔离：把分栋分层文字大表转化为直观的建筑立面剖切总图",
                        wordmark="方向 B · 瑞士投行研报示范")
    sk.add_elevation_diagram(
        s4, max_floors=15, ticks=[1, 2, 5, 6, 11, 12, 14, 15],
        buildings=[
            {"title": "", "width_ratio": 1.0, "floors": 2.5,
             "lowrise_label_above": "西侧独栋 · 142㎡\n创客引流空间\n共享棚 + 免费工位",
             "bands": [(1, "聚客引流入口", sk.BG_BRONZE_TINT, sk.BRONZE, sk.BRONZE)]},
            {"title": "西栋 · 156套 · 自用销售", "width_ratio": 1.6, "floors": 14, "bands": [
                (3, "12–14F (5.20m · 36套)\n整层招商（90天未售转散售）", sk.BG_TINT, sk.NAVY, sk.SLATE_LIGHT),
                (11, "2–11F (5.55m · 120套)\n\n住播创客工作室\n自用销售 · 均价 4,000 元/㎡", sk.BRONZE, sk.BG_WHITE, None),
            ]},
            {"title": "中栋 · 196套 · 持有运营样板", "title_crimson": True, "width_ratio": 1.75, "floors": 15, "bands": [
                (3.1, "13–15F (40套) [梯控隔离]\n医院陪护 & 商旅短租", sk.STEEL, sk.BG_WHITE, None),
                (6.2, "6–12F (98套) [刷脸门禁]\n品牌长租青年公寓\n轻资产委托代管", sk.EMERALD, sk.BG_WHITE, None),
                (3.7, "2–5F (50套) [锁层隔离]\n连锁电竞酒店 · 带资包租", sk.NAVY, sk.BG_WHITE, None),
                (2.0, "1F 官方租售运营中心 + 共享洗烘客厅", sk.BG_TINT, sk.NAVY, sk.CRIMSON),
            ]},
            {"title": "东栋 · 156套 · 零散售整栋", "width_ratio": 1.6, "floors": 14, "bands": [
                (14, "2–14F (156套 · 0 散售)\n\n整栋保障性租赁住房\n民水民电 · 低税 5.69%\n合作方全出资分成", sk.NAVY, sk.BG_WHITE, None),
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

    # Slide 5: Waterfall Bridge + Solid Obsidian Navy Summary Tower
    s5 = sk.add_swiss_slide(prs)
    sk.add_swiss_header(s5, "04 / 财务视觉示范 · 现金流瀑布桥接图 + 玄石深蓝摘要塔",
                        "基准情景三年累计净回笼现金 +3,952.64 万元，同步沉淀满租运营资产",
                        wordmark="方向 B · 瑞士投行研报示范")
    sk.add_seamless_chart(s5, sk.MARGIN_L, 1.44, 7.65, 3.84, wf_png, title="2027–2029 三年净现金流构成瀑布图（万元）")
    sk.add_hline(s5, sk.MARGIN_L, 5.42, 7.65, color=sk.RULE_LIGHT, pt=0.65)
    sk.add_open_kpi_strip(s5, [
        ("+521.28 万", "2027 首年（扣启动即转正）", False),
        ("+1,428.66 万", "2028 次年（销售放量）", False),
        ("+2,002.70 万", "2029 第三年（清盘+满租）", True),
    ], y=5.56, h=1.18, x=sk.MARGIN_L, w=7.65, bottom_rule=False)
    sk.add_navy_summary_tower(
        s5, sk.MARGIN_L + 7.99, 1.44, sk.CONTENT_W - 7.99, 5.32,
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
    sk.add_swiss_footnote(s5, "组件调用：swiss_chart_kit.plot_waterfall_bridge() + swiss_ppt_kit.add_navy_summary_tower()。")

    # Slide 6: Obsidian Navy 3-Column Boardroom Final Verdict
    s6 = sk.add_swiss_slide(prs, bg_color=sk.NAVY)
    sk.add_swiss_header(s6, "05 / 股东会决算示范 · 玄石深蓝三柱终极对比",
                        "空置躺平三年亏 445 万，降价抛售少收 4,728 万，唯有“自用销售 + 持有运营”最优解",
                        wordmark="方向 B · 瑞士投行研报示范", dark=True)
    sk.add_dark_verdict_columns(
        s6,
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

    # Slide 7: Closing
    sk.add_swiss_closing(
        prs,
        report_title="Direction B · Swiss Institutional Real Estate PPT System",
        summary_lines="JLL × Savills × Goldman Sachs 美学规范  ·  100% 原生可编辑矢量组件  ·  WPS 逐页视觉验收闭环",
        presenter_footer="https://github.com/dcrylxb/dc-ppt-daili-style",
    )

    out_pptx = os.path.join(OUT_DIR, "demo_swiss_institutional_deck.pptx")
    prs.save(out_pptx)
    print(f"SUCCESS: Generated {len(prs.slides)}-slide demo deck -> {out_pptx}")


if __name__ == "__main__":
    main()
