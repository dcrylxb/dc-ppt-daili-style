# Boardroom Presenter View & Speaker Notes Specification

PowerPoint and WPS Office ship a native **Presenter View (演讲者视图)** backed by every slide's `notes_slide.notes_text_frame`. Instead of leaving presenter notes empty, every executive deck built by this skill embeds **structured talking scripts, pacing minutes, transition hooks, and Board/CFO Q&A Defense**.

---

## 1. Python API (`swiss_ppt_kit.add_speaker_notes`)

```python
sk.add_speaker_notes(
    slide,
    purpose="用全口径财务测算统一股东认知：4,000 元卖给纯收租客算不过账。",
    talking_points=[
        "先看顶部大数字：毛回报 4.77%，但扣除 27 年产权折旧后真实 IRR 仅 +0.65%–+2.49%。",
        "左侧标尺图证明：只有月省 2,000–2,500 元双租的实体自用客才能支撑 4,000 元定价。",
    ],
    transition="既然纯投资逻辑走不通，全城 8 种主流运营业态究竟哪些能落地？请看下一页评分矩阵。",
    minutes=2.5,
    qna_defense="若财务总监追问 4.42% 净回报扣项：租期内物业费由租客承担，仅扣 15% 空置期物业费与 3% 维修备付。",
)
```

---

## 2. Five Required Fields for Boardroom Delivery

| Field | Role in Presenter View | Concise Standard |
| :--- | :--- | :--- |
| **`purpose`** (`【本页目的】`) | One-sentence rhetorical goal of this slide | 1 sentence (`<= 45` Chinese chars) |
| **`minutes`** (`【建议时长】`) | Pacing budget per slide | `0.5`–`3.0` min; Cover/Divider `0.5–1.0`, Data Spread `2.0–2.5` |
| **`talking_points`** (`【核心讲述要点】`) | Spoken narrative — **NEVER repeat slide text verbatim** | 2–3 spoken bullets explaining *why* the chart/number matters |
| **`transition`** (`【衔接下一页】`) | Verbal bridge to the next slide | 1 natural segue sentence |
| **`qna_defense`** (`【股东会 / CFO 追问预案】`) | Pre-computed rebuttal to tough executive questions | Concrete formula, arithmetic check, or downside fallback |

---

## 3. Exporting a Printable Rehearsal Teleprompter (`演讲提词本.md`)

Run the cross-platform validator with `--require-notes`, `--target-minutes`, and `--export-notes-md`:

```bash
python scripts/validate_pptx_deck.py output/deck.pptx \
  --require-notes \
  --target-minutes 20 \
  --export-notes-md output/boardroom_rehearsal_script.md
```

This generates:
1. A full-deck **Pacing Overview Table** (`P01..PN`, layout ID, tone, duration, headline);
2. **Slide-by-Slide Spoken Scripts + CFO Q&A Defense Cards** ready to print or read on an iPad during the board meeting;
3. Automatic **Time-Budget Drift Warnings** if the sum of slide durations deviates >25% from `--target-minutes`.
