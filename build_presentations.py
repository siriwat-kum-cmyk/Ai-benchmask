import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# =========================================================
# UNIFIED DESIGN SYSTEM
# =========================================================
NAVY = RGBColor(0x0F, 0x17, 0x2A)      # #0F172A
SLATE = RGBColor(0x33, 0x41, 0x55)     # #334155
MUTED = RGBColor(0x64, 0x74, 0x8B)     # #64748B
BLUE = RGBColor(0x25, 0x63, 0xEB)      # #2563EB
TEAL = RGBColor(0x0D, 0x94, 0x88)      # #0D9488
CORAL = RGBColor(0xEA, 0x58, 0x0C)     # #EA580C
CANVAS = RGBColor(0xF8, 0xFA, 0xFC)    # #F8FAFC
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BORDER = RGBColor(0xE2, 0xE8, 0xF0)    # #E2E8F0
LIGHT_BLUE = RGBColor(0xEF, 0xF6, 0xFF)
LIGHT_TEAL = RGBColor(0xF0, 0xFD, 0xFA)
LIGHT_ORANGE = RGBColor(0xFF, 0xF7, 0xED)

FONT_NAME = "Leelawadee UI"
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color, border_color=None, border_pt=1.0, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, x, y, w, h)
    if rounded:
        try:
            shp.adjustments[0] = 0.06
        except Exception:
            pass
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if border_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    return shp


def add_text(slide, x, y, w, h, text, size=14, color=NAVY, bold=False, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb


def add_bullets(slide, x, y, w, h, items, size=13.5, color=SLATE, space_after=8):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = "• " + lead + " "
            r1.font.name = FONT_NAME
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_NAME
            r2.font.size = Pt(size)
            r2.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = "• " + item
            r.font.name = FONT_NAME
            r.font.size = Pt(size)
            r.font.color.rgb = color
    return tb


def add_header(slide, title, subtitle, page_num):
    set_bg(slide, CANVAS)
    # Top accent bar
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.12), BLUE)
    add_text(slide, Inches(0.55), Inches(0.28), Inches(11.3), Inches(0.5), title, size=24, color=NAVY, bold=True)
    add_text(slide, Inches(0.55), Inches(0.76), Inches(11.5), Inches(0.32), subtitle, size=12.5, color=MUTED)
    # Subtle divider
    add_rect(slide, Inches(0.55), Inches(1.12), Inches(12.23), Inches(0.02), BORDER)
    # Footer
    add_text(
        slide,
        Inches(0.55),
        Inches(7.05),
        Inches(9.5),
        Inches(0.3),
        "AI Benchmark Analysis & Prediction  |  Data Visualization Mini Project  |  Source: benchlm.ai",
        size=9.5,
        color=MUTED,
    )
    add_text(
        slide,
        Inches(11.8),
        Inches(7.05),
        Inches(0.95),
        Inches(0.3),
        f"{page_num} / 10",
        size=9.5,
        color=MUTED,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )


def add_styled_table(slide, x, y, w, h, headers, rows, col_widths=None, font_size=11.5, highlight_row=None):
    table_shape = slide.shapes.add_table(len(rows) + 1, len(headers), x, y, w, h)
    table = table_shape.table
    if col_widths:
        for idx, cw in enumerate(col_widths):
            table.columns[idx].width = cw

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = h_text
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for r_idx, row in enumerate(rows):
        is_hl = highlight_row is not None and r_idx == highlight_row
        bg = LIGHT_BLUE if is_hl else (WHITE if r_idx % 2 == 0 else RGBColor(0xF1, 0xF5, 0xF9))
        for c_idx, val in enumerate(row):
            cell = table.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size - 0.5)
            r.font.bold = is_hl
            r.font.color.rgb = NAVY if (is_hl or c_idx == 0) else SLATE
    return table_shape


# =========================================================
# BUILD 10-SLIDE POWERPOINT PRESENTATION
# =========================================================
def build_pptx(output_path="AI_Benchmark_Presentation.pptx"):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    # ---------- Slide 1: Cover ----------
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, NAVY)
    add_rect(s1, Inches(0), Inches(0), Inches(0.28), SLIDE_H, BLUE)
    add_rect(s1, Inches(0.28), Inches(0), Inches(0.08), SLIDE_H, TEAL)
    # Decorative right accent cards
    add_rect(s1, Inches(9.2), Inches(1.4), Inches(3.5), Inches(1.35), RGBColor(0x1E, 0x29, 0x3B), rounded=True)
    add_text(s1, Inches(9.45), Inches(1.6), Inches(3.0), Inches(0.55), "50 โมเดล", size=28, color=RGBColor(0x60, 0xA5, 0xFA), bold=True)
    add_text(s1, Inches(9.45), Inches(2.15), Inches(3.0), Inches(0.35), "จาก 16 ผู้พัฒนาทั่วโลก", size=12, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(9.2), Inches(3.05), Inches(3.5), Inches(1.35), RGBColor(0x1E, 0x29, 0x3B), rounded=True)
    add_text(s1, Inches(9.45), Inches(3.25), Inches(3.0), Inches(0.55), "R² = 0.729", size=28, color=RGBColor(0x2D, 0xD4, 0xBF), bold=True)
    add_text(s1, Inches(9.45), Inches(3.8), Inches(3.0), Inches(0.35), "Linear Regression (RMSE 2.46)", size=12, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(9.2), Inches(4.7), Inches(3.5), Inches(1.35), RGBColor(0x1E, 0x29, 0x3B), rounded=True)
    add_text(s1, Inches(9.45), Inches(4.9), Inches(3.0), Inches(0.55), "r = 0.004", size=28, color=RGBColor(0xFB, 0x92, 0x3C), bold=True)
    add_text(s1, Inches(9.45), Inches(5.45), Inches(3.0), Inches(0.35), "ราคาแทบไม่สัมพันธ์กับความฉลาด", size=12, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(0.85), Inches(1.55), Inches(3.2), Inches(0.42), BLUE, rounded=True)
    add_text(s1, Inches(0.85), Inches(1.57), Inches(3.2), Inches(0.38), "DATA VISUALIZATION MINI PROJECT", size=11, color=WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s1, Inches(0.85), Inches(2.2), Inches(8.0), Inches(1.45), "AI Benchmark\nAnalysis & Prediction", size=46, color=WHITE, bold=True)
    add_text(s1, Inches(0.85), Inches(4.0), Inches(8.0), Inches(0.7), "การวิเคราะห์ความคุ้มค่าและพยากรณ์คะแนนโมเดล AI (LLM)\nเพื่อช่วยเลือกใช้งานให้เหมาะกับงบประมาณและประสิทธิภาพ", size=17, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(0.85), Inches(5.15), Inches(7.7), Inches(0.025), RGBColor(0x33, 0x41, 0x55))
    add_text(s1, Inches(0.85), Inches(5.38), Inches(7.8), Inches(0.4), "จัดทำโดย: [ใส่ชื่อ-นามสกุล / รหัสนักศึกษา]", size=14, color=WHITE, bold=True)
    add_text(s1, Inches(0.85), Inches(5.82), Inches(7.8), Inches(0.35), "แหล่งข้อมูล: https://benchlm.ai/#full-rankings  |  GitHub: siriwat-kum-cmyk/Ai-benchmask", size=11.5, color=RGBColor(0x94, 0xA3, 0xB8))

    # ---------- Slide 2: Problem & Target User ----------
    s2 = prs.slides.add_slide(blank)
    add_header(s2, "ที่มา โจทย์ และกลุ่มผู้ใช้งานเป้าหมาย (Target User)", "เหตุใดการเลือกใช้ LLM API จึงต้องอาศัยการเปรียบเทียบด้วยข้อมูลจริง", 2)

    # Left Card: Problem
    add_rect(s2, Inches(0.55), Inches(1.45), Inches(5.9), Inches(2.35), WHITE, BORDER, rounded=True)
    add_rect(s2, Inches(0.55), Inches(1.45), Inches(5.9), Inches(0.1), CORAL)
    add_text(s2, Inches(0.85), Inches(1.7), Inches(5.3), Inches(0.4), "ปัญหาที่พบในการเลือกโมเดล AI", size=17, color=NAVY, bold=True)
    add_bullets(s2, Inches(0.8), Inches(2.15), Inches(5.4), Inches(1.5), [
        ("ราคาต่างกันเกิน 100 เท่า:", "ตั้งแต่ $0.00 ถึง $105.00 ต่อ 1M tokens"),
        ("คะแนนกระจุกแคบกว่าที่คิด:", "อยู่ในช่วง 63.1–95.2 คะแนน"),
        ("ข้อมูลกระจายหลายแหล่ง:", "ยากต่อการเปรียบเทียบความคุ้มค่าในมุมมองเดียว"),
    ], size=13)

    # Right Card: Target User
    add_rect(s2, Inches(6.85), Inches(1.45), Inches(5.9), Inches(2.35), WHITE, BORDER, rounded=True)
    add_rect(s2, Inches(6.85), Inches(1.45), Inches(5.9), Inches(0.1), TEAL)
    add_text(s2, Inches(7.15), Inches(1.7), Inches(5.3), Inches(0.4), "กลุ่มผู้ใช้งานเป้าหมาย (Target User)", size=17, color=NAVY, bold=True)
    add_bullets(s2, Inches(7.1), Inches(2.15), Inches(5.4), Inches(1.5), [
        ("นักพัฒนา & วิศวกรซอฟต์แวร์:", "เลือก LLM ใส่แอปโดยคุมต้นทุน API"),
        ("ทีม Tech Lead / องค์กร:", "ชั่งน้ำหนักระหว่างโมเดลปิด (Proprietary) และ Open Weight"),
        ("ผู้ตัดสินใจด้านงบประมาณ:", "หาจุดสมดุลที่คุ้มที่สุดบนเส้น Pareto"),
    ], size=13)

    # Bottom: 3 Story Questions
    add_text(s2, Inches(0.55), Inches(4.15), Inches(12.2), Inches(0.4), "3 คำถามหลักในการเล่าเรื่อง (Story Topics)", size=17, color=NAVY, bold=True)
    q_cards = [
        ("01", "Performance vs Cost", "โมเดลไหนคุ้มค่าที่สุดบนเส้น Pareto Frontier เมื่อเทียบคะแนนความฉลาดกับต้นทุน API?", BLUE, LIGHT_BLUE),
        ("02", "Feature Correlation", "คะแนนย่อยด้านใดสัมพันธ์กับ overallScore มากที่สุด และราคาส่งผลต่อคะแนนจริงหรือไม่?", TEAL, LIGHT_TEAL),
        ("03", "Creator & Source Type", "คะแนนและราคาต่างกันอย่างไรตามผู้พัฒนา (Creator) และ Proprietary vs Open Weight?", CORAL, LIGHT_ORANGE),
    ]
    for idx, (num, head, desc, acc, bg) in enumerate(q_cards):
        cx = Inches(0.55 + idx * 4.18)
        add_rect(s2, cx, Inches(4.65), Inches(3.85), Inches(2.05), bg, BORDER, rounded=True)
        add_text(s2, cx + Inches(0.25), Inches(4.85), Inches(1.0), Inches(0.5), num, size=24, color=acc, bold=True)
        add_text(s2, cx + Inches(0.25), Inches(5.35), Inches(3.4), Inches(0.38), head, size=15, color=NAVY, bold=True)
        add_text(s2, cx + Inches(0.25), Inches(5.78), Inches(3.4), Inches(0.8), desc, size=12, color=SLATE)

    # ---------- Slide 3: Dataset & Data Preparation ----------
    s3 = prs.slides.add_slide(blank)
    add_header(s3, "ภาพรวม Dataset และการเตรียมข้อมูล (Data Preparation)", "แหล่งข้อมูล: BenchLM Full Rankings (https://benchlm.ai/#full-rankings)", 3)

    kpis = [
        ("50", "โมเดล AI (แถว)", BLUE),
        ("16", "ผู้พัฒนา (Creators)", TEAL),
        ("21 → 23", "คอลัมน์หลังเตรียม", NAVY),
        ("38 / 11 / 1", "Proprietary / Open / Pending", CORAL),
    ]
    for i, (val, lbl, col) in enumerate(kpis):
        kx = Inches(0.55 + i * 3.12)
        add_rect(s3, kx, Inches(1.4), Inches(2.88), Inches(1.05), WHITE, BORDER, rounded=True)
        add_text(s3, kx + Inches(0.15), Inches(1.52), Inches(2.6), Inches(0.5), val, size=24, color=col, bold=True, align=PP_ALIGN.CENTER)
        add_text(s3, kx + Inches(0.15), Inches(2.02), Inches(2.6), Inches(0.32), lbl, size=11, color=MUTED, align=PP_ALIGN.CENTER)

    # Missing Values Table
    add_text(s3, Inches(0.55), Inches(2.75), Inches(6.1), Inches(0.38), "สรุปค่าที่ขาดหาย (Missing Values ก่อนเตรียมข้อมูล)", size=15, color=NAVY, bold=True)
    mv_rows = [
        ["multilingual", "31", "62.0%"],
        ["math", "14", "28.0%"],
        ["instructionFollowing", "14", "28.0%"],
        ["multimodalGrounded", "9", "18.0%"],
        ["knowledge", "8", "16.0%"],
        ["coding / reasoning", "4", "8.0%"],
        ["inputPrice / outputPrice", "3", "6.0%"],
        ["agentic", "1", "2.0%"],
    ]
    add_styled_table(
        s3,
        Inches(0.55),
        Inches(3.2),
        Inches(6.05),
        Inches(3.3),
        ["คอลัมน์", "จำนวนว่าง", "สัดส่วน"],
        mv_rows,
        col_widths=[Inches(2.95), Inches(1.55), Inches(1.55)],
        font_size=11.5,
    )

    # Prep Steps Card
    add_rect(s3, Inches(6.9), Inches(2.75), Inches(5.88), Inches(3.75), WHITE, BORDER, rounded=True)
    add_rect(s3, Inches(6.9), Inches(2.75), Inches(5.88), Inches(0.1), BLUE)
    add_text(s3, Inches(7.2), Inches(3.0), Inches(5.3), Inches(0.4), "ขั้นตอนเตรียมข้อมูลและป้องกัน Data Leakage", size=15.5, color=NAVY, bold=True)
    add_bullets(s3, Inches(7.15), Inches(3.5), Inches(5.4), Inches(2.8), [
        ("ทำความสะอาดข้อมูล:", "แปลงตัวเลขด้วย pd.to_numeric() ตรวจแถวซ้ำและคัด overallScore > 0"),
        ("Feature Engineering (EDA เท่านั้น):", "สร้าง avg_price = (input+output)/2 และ value_index = overallScore/avg_price"),
        ("กัน Data Leakage:", "ไม่นำ value_index ไปเทรนโมเดลเด็ดขาด เพราะมีตัวแปรเป้าหมายปนอยู่"),
        ("จัดการค่าว่างใน Pipeline:", "ใช้ SimpleImputer(strategy='median') ภายใน Pipeline เพื่อคำนวณจากชุด Train เท่านั้น"),
        ("หมายเหตุราคาขาด:", "Muse Wonder Full, Ling 3.1 Flash และ Qwen3.8 Max ไม่มีราคา API จึงไม่แสดงในกราฟราคา"),
    ], size=12.5, space_after=9)

    # ---------- Slide 4: Chart #1 Top 15 ----------
    s4 = prs.slides.add_slide(blank)
    add_header(s4, "กราฟหลัก #1: Top 15 AI Models ตาม overallScore", "แยกสีตามผู้พัฒนา (Creator) และเริ่มแกน X ที่ 0 เพื่อให้เปรียบเทียบสัดส่วนได้อย่างถูกต้อง", 4)

    add_rect(s4, Inches(0.5), Inches(1.35), Inches(8.15), Inches(5.35), WHITE, BORDER, rounded=True)
    s4.shapes.add_picture("chart_top15_models.png", Inches(0.62), Inches(1.52), width=Inches(7.9))

    add_rect(s4, Inches(8.9), Inches(1.35), Inches(3.9), Inches(5.35), WHITE, BORDER, rounded=True)
    add_rect(s4, Inches(8.9), Inches(1.35), Inches(3.9), Inches(0.1), BLUE)
    add_text(s4, Inches(9.18), Inches(1.62), Inches(3.35), Inches(0.4), "ประเด็นสำคัญ (Key Takeaways)", size=16, color=NAVY, bold=True)
    add_bullets(s4, Inches(9.15), Inches(2.15), Inches(3.4), Inches(3.1), [
        ("อันดับ 1:", "GPT-6.3 Astra (OpenAI) ได้ 95.2 คะแนน"),
        ("อันดับ 2:", "Claude Fable 5.2 (Anthropic) ได้ 93.2 คะแนน"),
        ("อันดับ 3:", "Gemini 4 Neon (Google) ได้ 92.6 คะแนน"),
        ("Top 10 ผูกขาด:", "เป็นโมเดล Proprietary ทั้งหมดจาก 3 ค่ายใหญ่ (OpenAI, Google, Anthropic)"),
        ("Open Weight ม้ามืด:", "DeepSeek V4.1 Flash 1214 ติดอันดับ 15 ด้วยคะแนน 78.8"),
    ], size=12.8, space_after=11)
    add_rect(s4, Inches(9.18), Inches(5.45), Inches(3.35), Inches(0.95), LIGHT_BLUE, rounded=True)
    add_text(s4, Inches(9.32), Inches(5.58), Inches(3.08), Inches(0.72), "ส่วนต่าง Top 1 กับ Top 15\nอยู่ที่ 16.4 คะแนน (95.2 vs 78.8)", size=12, color=BLUE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # ---------- Slide 5: Chart #2 Scatter & Pareto ----------
    s5 = prs.slides.add_slide(blank)
    add_header(s5, "กราฟเฉพาะทาง: Performance vs Cost & Pareto Frontier", "ใช้สเกล symlog เพื่อให้เห็นทั้งโมเดลฟรี ($0) และ Outlier ราคาสูง ($105) พร้อมเส้นความคุ้มค่า Pareto", 5)

    add_rect(s5, Inches(0.5), Inches(1.35), Inches(8.15), Inches(5.35), WHITE, BORDER, rounded=True)
    s5.shapes.add_picture("chart_scatter_value.png", Inches(0.62), Inches(1.52), width=Inches(7.9))

    add_rect(s5, Inches(8.9), Inches(1.35), Inches(3.9), Inches(5.35), WHITE, BORDER, rounded=True)
    add_rect(s5, Inches(8.9), Inches(1.35), Inches(3.9), Inches(0.1), CORAL)
    add_text(s5, Inches(9.18), Inches(1.62), Inches(3.35), Inches(0.4), "อ่านกราฟ Pareto Frontier", size=16, color=NAVY, bold=True)
    add_bullets(s5, Inches(9.15), Inches(2.1), Inches(3.4), Inches(2.4), [
        ("ราคา ≠ ความฉลาด:", "ค่าสหสัมพันธ์กับ overallScore = 0.004"),
        ("Outlier แพงสุด:", "GPT-5.5/5.4/5.2 Pro ($94.5–$105) ได้แค่ 63.7–70.3"),
        ("คุ้มค่าที่สุด:", "โมเดล 8 ตัวบนเส้นประสีส้ม ไม่มีตัวใดถูกและเก่งกว่า"),
    ], size=12.5, space_after=9)

    p_rows = [
        ["Hy4 preview", "68.1", "$0.00"],
        ["Muse Ember 1.1", "68.2", "$0.21"],
        ["DeepSeek V4.1 Flash", "78.8", "$0.75"],
        ["GPT-6.1 Terra", "80.8", "$3.00"],
        ["Gemini Helium", "85.0", "$4.50"],
        ["GPT-6.2 Sol", "85.4", "$6.00"],
        ["Gemini 4 Neon", "92.6", "$9.00"],
        ["GPT-6.3 Astra", "95.2", "$24.00"],
    ]
    add_styled_table(
        s5,
        Inches(9.1),
        Inches(4.15),
        Inches(3.5),
        Inches(2.35),
        ["Pareto Model", "Score", "Avg $/1M"],
        p_rows,
        col_widths=[Inches(1.85), Inches(0.75), Inches(0.9)],
        font_size=9.5,
    )

    # ---------- Slide 6: Chart #3 Correlation Heatmap ----------
    s6 = prs.slides.add_slide(blank)
    add_header(s6, "กราฟบังคับ: Correlation Heatmap (-1 ถึง +1)", "ตรวจสอบความสัมพันธ์ระหว่างตัวแปรเพื่อคัดเลือก Feature เข้าโมเดล Regression", 6)

    add_rect(s6, Inches(0.5), Inches(1.35), Inches(7.2), Inches(5.4), WHITE, BORDER, rounded=True)
    s6.shapes.add_picture("chart_correlation_heatmap.png", Inches(0.72), Inches(1.44), height=Inches(5.22))

    add_rect(s6, Inches(7.98), Inches(1.35), Inches(4.8), Inches(5.4), WHITE, BORDER, rounded=True)
    add_rect(s6, Inches(7.98), Inches(1.35), Inches(4.8), Inches(0.1), TEAL)
    add_text(s6, Inches(8.26), Inches(1.62), Inches(4.25), Inches(0.4), "ค่าสหสัมพันธ์กับ overallScore", size=16, color=NAVY, bold=True)

    c_rows = [
        ["instructionFollowing", "0.984", "สูงมาก"],
        ["math", "0.979", "สูงมาก"],
        ["agentic", "0.971", "สูงมาก"],
        ["reasoning", "0.958", "สูงมาก"],
        ["multilingual", "0.952", "สูงมาก"],
        ["multimodalGrounded", "0.951", "สูงมาก"],
        ["coding", "0.930", "สูงมาก"],
        ["knowledge", "0.928", "สูงมาก"],
        ["inputPrice / outputPrice", "0.057 / -0.005", "แทบเป็น 0"],
    ]
    add_styled_table(
        s6,
        Inches(8.2),
        Inches(2.12),
        Inches(4.36),
        Inches(3.22),
        ["Feature", "r", "ระดับ"],
        c_rows,
        col_widths=[Inches(2.1), Inches(1.26), Inches(1.0)],
        font_size=10.5,
        highlight_row=8,
    )
    add_text(
        s6,
        Inches(8.22),
        Inches(5.48),
        Inches(4.3),
        Inches(1.05),
        "สรุปการเลือก Feature:\nใช้คะแนนย่อยทั้ง 8 ด้าน + ราคา input/output รวม 10 ฟีเจอร์ และตัด value_index ออกเพื่อกัน Data Leakage",
        size=12,
        color=SLATE,
    )

    # ---------- Slide 7: Data Storytelling Summary ----------
    s7 = prs.slides.add_slide(blank)
    add_header(s7, "Data Storytelling: สรุปภาพรวม 4 มุมมองในหน้าเดียว", "เปรียบเทียบเชิงกลยุทธ์ระหว่าง Proprietary กับ Open Weight เพื่อช่วยตัดสินใจ", 7)

    add_rect(s7, Inches(0.48), Inches(1.35), Inches(8.1), Inches(5.45), WHITE, BORDER, rounded=True)
    s7.shapes.add_picture("storytelling_dashboard.png", Inches(0.58), Inches(1.48), width=Inches(7.9))

    add_rect(s7, Inches(8.8), Inches(1.35), Inches(4.0), Inches(5.45), WHITE, BORDER, rounded=True)
    add_rect(s7, Inches(8.8), Inches(1.35), Inches(4.0), Inches(0.1), NAVY)
    add_text(s7, Inches(9.08), Inches(1.62), Inches(3.45), Inches(0.4), "3 Key Insights หลัก", size=16, color=NAVY, bold=True)
    add_bullets(s7, Inches(9.05), Inches(2.1), Inches(3.5), Inches(2.5), [
        ("1. จ่ายแพงไม่เท่ากับฉลาด:", "ค่า r ระหว่างราคากับคะแนน = 0.004 รุ่นแพงสุด ($105) แพ้ Gemini 4 Neon ($9) กว่า 22 คะแนน"),
        ("2. Sweet Spot คุ้มค่า:", "Gemini Helium ($4.50, 85.0) และ Neon ($9.00, 92.6) ได้คะแนนระดับเรือธงในราคาต่ำกว่ามาก"),
        ("3. Open Weight ไล่จี้:", "เฉลี่ยราคาถูกกว่าเกือบ 9 เท่า และ DeepSeek V4.1 Flash ทำได้ถึง 78.8"),
    ], size=12, space_after=9)

    st_rows = [
        ["Proprietary (38)", "75.38", "$18.00", "$9.00"],
        ["Open Weight (11)", "68.11", "$2.10", "$0.75"],
        ["Pending (1)", "68.40", "$1.67", "$1.67"],
    ]
    add_styled_table(
        s7,
        Inches(9.0),
        Inches(4.8),
        Inches(3.6),
        Inches(1.55),
        ["Source Type", "Mean", "Avg $", "Med $"],
        st_rows,
        col_widths=[Inches(1.45), Inches(0.7), Inches(0.75), Inches(0.7)],
        font_size=9.5,
    )

    # ---------- Slide 8: Model Training & Comparison ----------
    s8 = prs.slides.add_slide(blank)
    add_header(s8, "ผลลัพธ์โมเดล Regression เปรียบเทียบ 3 อัลกอริทึม", "แบ่งข้อมูล Train 80% (40 โมเดล) / Test 20% (10 โมเดล) random_state=42", 8)

    m_rows = [
        ["Linear Regression (Best)", "1.6600", "2.4619", "2.4837%", "0.7288"],
        ["Random Forest Regressor", "1.9600", "3.1139", "2.8983%", "0.5662"],
        ["Gradient Boosting Regressor", "2.3612", "3.4915", "3.4837%", "0.4546"],
    ]
    add_styled_table(
        s8,
        Inches(0.55),
        Inches(1.38),
        Inches(12.23),
        Inches(1.45),
        ["Model", "MAE", "RMSE (เกณฑ์หลัก)", "MAPE (%)", "R² Score"],
        m_rows,
        col_widths=[Inches(4.23), Inches(1.8), Inches(2.4), Inches(2.0), Inches(1.8)],
        font_size=12.5,
        highlight_row=0,
    )

    add_rect(s8, Inches(0.55), Inches(3.05), Inches(8.1), Inches(3.75), WHITE, BORDER, rounded=True)
    s8.shapes.add_picture("chart_actual_vs_predicted.png", Inches(0.68), Inches(3.15), width=Inches(7.85))

    add_rect(s8, Inches(8.9), Inches(3.05), Inches(3.88), Inches(3.75), LIGHT_ORANGE, BORDER, rounded=True)
    add_text(s8, Inches(9.18), Inches(3.25), Inches(3.35), Inches(0.4), "วิเคราะห์จุดคลาดเคลื่อน", size=15.5, color=CORAL, bold=True)
    add_bullets(s8, Inches(9.15), Inches(3.72), Inches(3.4), Inches(2.8), [
        ("ทำไม Linear ชนะ?", "ข้อมูล 50 แถว และความสัมพันธ์เชิงเส้นสูงมาก โมเดลต้นไม้จึง Overfit ง่ายกว่า"),
        ("Error สูงสุดคือ GPT-5.2 Pro:", "จริง 63.7 vs ทำนาย 69.67 (คลาด 5.97)"),
        ("สาเหตุ:", "เป็นแถว estimated ที่ขาดคะแนนย่อย 7 จาก 8 ด้าน เหลือแค่ reasoning (70.7) จึงถูกเติมค่ามัธยฐาน"),
    ], size=12, space_after=8)

    # ---------- Slide 9: Interactive Dashboard Demo ----------
    s9 = prs.slides.add_slide(blank)
    add_header(s9, "Interactive Dashboard Demo (Streamlit Cloud)", "ออกแบบให้ Target User กดกรอง สำรวจกราฟ ทดลองพยากรณ์ และดาวน์โหลด CSV ได้เอง", 9)

    features = [
        ("1. Sidebar Best Model Info", "ดึงค่า RMSE (2.4619), MAE (1.6600), MAPE (2.48%), R² (0.7288) จาก best_model_info.pkl ตรงกับหน้าหลัก 100%", BLUE),
        ("2. Dynamic Filters & KPIs", "กรองตาม Creator, Source Type และช่วงคะแนน อัปเดต KPI 4 ใบและราคามัธยฐานแบบเรียลไทม์", TEAL),
        ("3. Interactive Plotly + Pareto", "กราฟ Top 15, Scatter พร้อม Checkbox ซูม $0–$35 + เส้น Pareto Frontier, Bar/Box และ Heatmap", NAVY),
        ("4. Live Prediction Playground", "ปรับคะแนนย่อย 8 ด้านและราคาเพื่อเรียก best_model.pkl ทำนาย overallScore ทันที", CORAL),
        ("5. Evaluation & CSV Export", "กราฟ Actual vs Predicted + Absolute Error 2 ชั้น, ตาราง 3 โมเดล และปุ่มโหลดข้อมูลที่กรองแล้ว", BLUE),
    ]
    for i, (ft, fd, col) in enumerate(features):
        fy = Inches(1.42 + i * 1.05)
        add_rect(s9, Inches(0.55), fy, Inches(7.2), Inches(0.88), WHITE, BORDER, rounded=True)
        add_rect(s9, Inches(0.55), fy, Inches(0.14), Inches(0.88), col)
        add_text(s9, Inches(0.85), fy + Inches(0.08), Inches(6.7), Inches(0.32), ft, size=14, color=NAVY, bold=True)
        add_text(s9, Inches(0.85), fy + Inches(0.41), Inches(6.7), Inches(0.38), fd, size=11.5, color=SLATE)

    # Right: QR & Link Placeholder Box
    add_rect(s9, Inches(8.15), Inches(1.42), Inches(4.6), Inches(5.12), WHITE, BORDER, rounded=True)
    add_rect(s9, Inches(8.15), Inches(1.42), Inches(4.6), Inches(0.1), TEAL)
    add_text(s9, Inches(8.4), Inches(1.72), Inches(4.1), Inches(0.4), "ลิงก์ใช้งานออนไลน์ & โค้ด", size=16, color=NAVY, bold=True, align=PP_ALIGN.CENTER)

    add_rect(s9, Inches(9.05), Inches(2.3), Inches(2.8), Inches(2.5), RGBColor(0xF1, 0xF5, 0xF9), BORDER, rounded=True)
    add_text(s9, Inches(9.15), Inches(3.05), Inches(2.6), Inches(1.0), "[วาง QR Code ของ\nStreamlit Cloud ที่นี่\nหลัง Deploy เสร็จ]", size=12, color=MUTED, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s9, Inches(8.4), Inches(5.05), Inches(4.1), Inches(0.58), "Streamlit Cloud URL:\n[วางลิงก์ .streamlit.app ที่นี่]", size=11.5, color=BLUE, bold=True, align=PP_ALIGN.CENTER)
    add_text(s9, Inches(8.4), Inches(5.78), Inches(4.1), Inches(0.58), "GitHub Repository:\nhttps://github.com/siriwat-kum-cmyk/Ai-benchmask", size=10, color=SLATE, align=PP_ALIGN.CENTER)

    # ---------- Slide 10: Recommendations & Limitations ----------
    s10 = prs.slides.add_slide(blank)
    add_header(s10, "สรุปคุณค่าต่อ Target User ข้อจำกัด และข้อเสนอแนะ", "แนวทางเลือกโมเดล AI ตามงบประมาณและข้อควรระวังก่อนนำไปใช้ในระบบจริง", 10)

    add_text(s10, Inches(0.55), Inches(1.38), Inches(12.2), Inches(0.38), "คำแนะนำการเลือกโมเดลตามงบประมาณ (จากเส้น Pareto Frontier)", size=16, color=NAVY, bold=True)
    rec_rows = [
        ["ประหยัดสูงสุด / Open Weight", "DeepSeek V4.1 Flash 1214", "78.8", "$0.75", "เหมาะกับงานปริมาณมาก คุมต้นทุน หรือ Self-host"],
        ["สมดุล (Balanced #1)", "Gemini Helium", "85.0", "$4.50", "ประสิทธิภาพสูงขึ้นมาก ในงบระดับกลาง"],
        ["สมดุล (Balanced #2)", "Gemini 4 Neon", "92.6", "$9.00", "คะแนนระดับ Top 3 แต่ถูกกว่ารุ่นเรือธง $24 เกินครึ่ง"],
        ["ประสิทธิภาพสูงสุด (Flagship)", "GPT-6.3 Astra", "95.2", "$24.00", "เหมาะกับงานซับซ้อนที่เน้นคุณภาพสูงสุด"],
    ]
    add_styled_table(
        s10,
        Inches(0.55),
        Inches(1.85),
        Inches(12.23),
        Inches(2.35),
        ["กลุ่มการใช้งาน", "โมเดลแนะนำ", "Score", "Avg $/1M", "จุดเด่นที่ตอบโจทย์"],
        rec_rows,
        col_widths=[Inches(2.7), Inches(2.85), Inches(1.0), Inches(1.3), Inches(4.38)],
        font_size=12,
        highlight_row=2,
    )

    add_rect(s10, Inches(0.55), Inches(4.5), Inches(6.0), Inches(2.1), WHITE, BORDER, rounded=True)
    add_rect(s10, Inches(0.55), Inches(4.5), Inches(6.0), Inches(0.1), CORAL)
    add_text(s10, Inches(0.85), Inches(4.72), Inches(5.4), Inches(0.38), "ข้อจำกัดของข้อมูลและโมเดล", size=15.5, color=NAVY, bold=True)
    add_bullets(s10, Inches(0.8), Inches(5.15), Inches(5.5), Inches(1.35), [
        "มีค่าว่างใน Leaderboard สาธารณะ โดยเฉพาะ multilingual (62%)",
        "ขนาดข้อมูล 50 โมเดล (Test Set 10 โมเดล) จึงมีความผันผวนสูงในจุดขาดข้อมูล",
        "ผล Regression เป็นเพียงค่าประมาณเชิงสถิติ ควรทดสอบกับ Workload จริงเสมอ",
    ], size=12, space_after=6)

    add_rect(s10, Inches(6.85), Inches(4.5), Inches(5.93), Inches(2.1), NAVY, rounded=True)
    add_text(s10, Inches(7.15), Inches(4.82), Inches(5.35), Inches(0.55), "ขอบคุณครับ / ค่ะ", size=28, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_text(s10, Inches(7.15), Inches(5.48), Inches(5.35), Inches(0.85), "แหล่งอ้างอิง: https://benchlm.ai/#full-rankings\nGitHub: https://github.com/siriwat-kum-cmyk/Ai-benchmask", size=11.5, color=RGBColor(0xCB, 0xD5, 0xE1), align=PP_ALIGN.CENTER)

    prs.save(output_path)
    print(f"Saved {output_path} ({len(prs.slides)} slides)")


# =========================================================
# BUILD A3 POSTER HTML (297mm x 420mm strictly 1 page)
# =========================================================
def build_poster_html(output_path="poster_a3.html"):
    html = """<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<title>AI Benchmark Analysis &amp; Prediction - Poster A3</title>
<style>
  @page {
    size: 297mm 420mm;
    margin: 0;
  }
  * {
    box-sizing: border-box;
  }
  html, body {
    margin: 0;
    padding: 0;
    width: 297mm;
    height: 420mm;
    overflow: hidden;
    font-family: "Leelawadee UI", "Tahoma", sans-serif;
    background: #F1F5F9;
    color: #0F172A;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .page {
    width: 297mm;
    height: 420mm;
    display: flex;
    flex-direction: column;
    padding: 9mm 10mm 8mm 10mm;
    gap: 5.5mm;
    background: #F8FAFC;
  }
  .header {
    background: linear-gradient(125deg, #0F172A 0%, #1E3A8A 65%, #0D9488 100%);
    color: #FFFFFF;
    border-radius: 5mm;
    padding: 8mm 10mm 7mm 10mm;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8mm;
    flex-shrink: 0;
  }
  .badge {
    display: inline-block;
    background: rgba(255,255,255,0.16);
    border: 0.35mm solid rgba(255,255,255,0.35);
    padding: 1.3mm 3.6mm;
    border-radius: 99px;
    font-size: 9.5pt;
    font-weight: 700;
    letter-spacing: 0.4px;
    margin-bottom: 2.5mm;
  }
  .header h1 {
    margin: 0 0 2mm 0;
    font-size: 27pt;
    line-height: 1.15;
    font-weight: 800;
  }
  .header .sub {
    margin: 0;
    font-size: 12.2pt;
    color: #E2E8F0;
    line-height: 1.4;
  }
  .meta-box {
    background: rgba(15,23,42,0.52);
    border: 0.35mm solid rgba(255,255,255,0.22);
    border-radius: 3.5mm;
    padding: 4mm 5mm;
    min-width: 82mm;
    font-size: 9.2pt;
    line-height: 1.55;
    color: #F1F5F9;
  }
  .meta-box strong {
    color: #93C5FD;
  }
  .kpi-row {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 4.5mm;
    flex-shrink: 0;
  }
  .kpi {
    background: #FFFFFF;
    border: 0.35mm solid #CBD5E1;
    border-top: 1.4mm solid #2563EB;
    border-radius: 3.5mm;
    padding: 4.2mm 4.5mm;
  }
  .kpi.teal { border-top-color: #0D9488; }
  .kpi.coral { border-top-color: #EA580C; }
  .kpi.navy { border-top-color: #0F172A; }
  .kpi .lbl {
    font-size: 9pt;
    color: #64748B;
    font-weight: 600;
    margin-bottom: 1.2mm;
  }
  .kpi .val {
    font-size: 18pt;
    font-weight: 800;
    color: #0F172A;
    line-height: 1.15;
  }
  .kpi .desc {
    font-size: 8.6pt;
    color: #334155;
    margin-top: 1mm;
    line-height: 1.3;
  }
  .chart-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    grid-template-rows: 112mm 112mm;
    gap: 5mm;
    height: 229mm;
    flex-shrink: 0;
  }
  .card {
    background: #FFFFFF;
    border: 0.35mm solid #CBD5E1;
    border-radius: 4mm;
    padding: 3.8mm 4.2mm;
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }
  .card-title {
    font-size: 11.2pt;
    font-weight: 800;
    color: #0F172A;
    margin: 0 0 1.6mm 0;
    padding-bottom: 1.3mm;
    border-bottom: 0.35mm solid #E2E8F0;
    display: flex;
    align-items: center;
    gap: 2mm;
  }
  .dot {
    width: 3.2mm;
    height: 3.2mm;
    border-radius: 50%;
    display: inline-block;
    flex-shrink: 0;
  }
  .img-wrap {
    flex: 1 1 auto;
    display: flex;
    align-items: center;
    justify-content: center;
    min-height: 0;
    overflow: hidden;
    padding: 1mm 0;
  }
  .img-wrap img {
    max-width: 100%;
    max-height: 100%;
    width: auto;
    height: auto;
    object-fit: contain;
    display: block;
  }
  .caption {
    margin: 1.6mm 0 0 0;
    padding: 1.8mm 2.8mm;
    background: #F1F5F9;
    border-radius: 2mm;
    font-size: 8.6pt;
    color: #334155;
    line-height: 1.35;
  }
  .bottom-row {
    display: grid;
    grid-template-columns: 1.05fr 1.15fr 0.92fr;
    gap: 4.5mm;
    flex-shrink: 0;
    height: 75mm;
  }
  .bottom-card {
    background: #FFFFFF;
    border: 0.35mm solid #CBD5E1;
    border-top: 1.4mm solid #0F172A;
    border-radius: 4mm;
    padding: 4mm 4.5mm;
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }
  .bottom-card.blue { border-top-color: #2563EB; }
  .bottom-card.teal { border-top-color: #0D9488; }
  .bottom-card.coral { border-top-color: #EA580C; }
  .bottom-card h3 {
    margin: 0 0 2.5mm 0;
    font-size: 11.2pt;
    color: #0F172A;
    font-weight: 800;
  }
  .insight-list {
    margin: 0;
    padding: 0;
    list-style: none;
    display: flex;
    flex-direction: column;
    gap: 2.6mm;
    font-size: 8.8pt;
    line-height: 1.4;
    color: #334155;
  }
  .insight-list li {
    background: #F8FAFC;
    border-left: 1.1mm solid #2563EB;
    padding: 2mm 2.6mm;
    border-radius: 1.5mm;
  }
  .insight-list li.teal { border-left-color: #0D9488; }
  .insight-list li.coral { border-left-color: #EA580C; }
  .insight-list strong { color: #0F172A; }
  table {
    width: 100%;
    border-collapse: collapse;
    font-size: 8.1pt;
    margin-bottom: 2.6mm;
  }
  th {
    background: #0F172A;
    color: #FFFFFF;
    padding: 1.6mm 1.8mm;
    text-align: center;
    font-weight: 700;
  }
  th:first-child, td:first-child { text-align: left; }
  td {
    padding: 1.45mm 1.8mm;
    border-bottom: 0.25mm solid #E2E8F0;
    text-align: center;
    color: #334155;
  }
  tr.best td {
    background: #EFF6FF;
    color: #0F172A;
    font-weight: 700;
  }
  .rec-mini {
    background: #F0FDFA;
    border: 0.3mm solid #99F6E4;
    border-radius: 2.2mm;
    padding: 2.2mm 2.8mm;
    font-size: 8.1pt;
    line-height: 1.45;
    color: #134E4A;
  }
  .rec-mini strong { color: #0F172A; }
  .qr-area {
    border: 0.45mm dashed #94A3B8;
    background: #F8FAFC;
    border-radius: 2.5mm;
    height: 27mm;
    display: flex;
    align-items: center;
    justify-content: center;
    text-align: center;
    font-size: 8.2pt;
    color: #64748B;
    font-weight: 600;
    padding: 2mm;
    margin-bottom: 2.2mm;
  }
  .links {
    font-size: 7.7pt;
    color: #334155;
    line-height: 1.45;
    word-break: break-all;
  }
  .links strong { color: #0F172A; }
  .limit-note {
    margin-top: auto;
    background: #FFF7ED;
    border-left: 1mm solid #EA580C;
    padding: 1.8mm 2.4mm;
    font-size: 7.5pt;
    line-height: 1.38;
    color: #7C2D12;
    border-radius: 1.2mm;
  }
  .footer {
    text-align: center;
    font-size: 8pt;
    color: #64748B;
    flex-shrink: 0;
  }
</style>
</head>
<body>
<div class="page">

  <!-- HEADER -->
  <div class="header">
    <div>
      <div class="badge">DATA VISUALIZATION MINI PROJECT &bull; A3 SUMMARY POSTER</div>
      <h1>AI Benchmark Analysis &amp; Prediction</h1>
      <p class="sub">วิเคราะห์ความคุ้มค่าระหว่างคะแนนความสามารถและต้นทุน API พร้อมพยากรณ์คะแนนโมเดล AI (LLM) ด้วย Machine Learning</p>
    </div>
    <div class="meta-box">
      <div><strong>Target User:</strong> นักพัฒนา / ทีมวิศวกร / องค์กร</div>
      <div><strong>จัดทำโดย:</strong> [ใส่ชื่อ-นามสกุล / รหัสนักศึกษา]</div>
      <div><strong>Dataset:</strong> BenchLM Full Rankings (50 โมเดล)</div>
      <div><strong>URL:</strong> https://benchlm.ai/#full-rankings</div>
    </div>
  </div>

  <!-- KPI ROW -->
  <div class="kpi-row">
    <div class="kpi">
      <div class="lbl">จำนวนโมเดลในชุดข้อมูล</div>
      <div class="val">50 โมเดล</div>
      <div class="desc">16 ผู้พัฒนา &bull; Proprietary 38 / Open Weight 11 / Pending 1</div>
    </div>
    <div class="kpi navy">
      <div class="lbl">คะแนนสูงสุด (overallScore)</div>
      <div class="val">95.2</div>
      <div class="desc">GPT-6.3 Astra (OpenAI) ราคาเฉลี่ย $24.00 / 1M</div>
    </div>
    <div class="kpi teal">
      <div class="lbl">คุ้มค่าสูงสุด (Open Weight)</div>
      <div class="val">$0.75 / 1M</div>
      <div class="desc">DeepSeek V4.1 Flash 1214 (คะแนน 78.8)</div>
    </div>
    <div class="kpi coral">
      <div class="lbl">Best Model (Regression)</div>
      <div class="val">R&sup2; = 0.729</div>
      <div class="desc">Linear Regression &bull; RMSE 2.46 &bull; MAPE 2.48%</div>
    </div>
  </div>

  <!-- 2x2 CHART GRID -->
  <div class="chart-grid">
    <div class="card">
      <div class="card-title"><span class="dot" style="background:#2563EB;"></span>1) Top 15 AI Models ตาม overallScore (แยกสีตามผู้พัฒนา)</div>
      <div class="img-wrap"><img src="chart_top15_models.png" alt="Top 15 Models"></div>
      <p class="caption">Top 10 เป็นโมเดล Proprietary ทั้งหมดจาก OpenAI, Google และ Anthropic ขณะที่ <strong>DeepSeek V4.1 Flash 1214</strong> เป็น Open Weight ที่คะแนนสูงสุด (78.8)</p>
    </div>

    <div class="card">
      <div class="card-title"><span class="dot" style="background:#EA580C;"></span>2) ความคุ้มค่า: overallScore vs ราคาเฉลี่ย &amp; Pareto Frontier</div>
      <div class="img-wrap"><img src="chart_scatter_value.png" alt="Performance vs Price"></div>
      <p class="caption">ใช้สเกล symlog เห็นครบตั้งแต่ $0–$105 &bull; เส้นประสีส้มแสดงโมเดลคุ้มค่า 8 ตัว เช่น <strong>DeepSeek ($0.75)</strong>, <strong>Gemini Helium ($4.50)</strong>, <strong>Gemini 4 Neon ($9.00)</strong></p>
    </div>

    <div class="card">
      <div class="card-title"><span class="dot" style="background:#0D9488;"></span>3) Correlation Heatmap (-1 ถึง +1) คัดเลือกฟีเจอร์</div>
      <div class="img-wrap"><img src="chart_correlation_heatmap.png" alt="Correlation Heatmap"></div>
      <p class="caption">คะแนนย่อยสัมพันธ์กับ overallScore สูงมาก (<strong>instructionFollowing 0.98</strong>, <strong>math 0.98</strong>, <strong>agentic 0.97</strong>) ส่วนราคาแทบเป็นศูนย์ (<strong>0.06 / -0.00</strong>)</p>
    </div>

    <div class="card">
      <div class="card-title"><span class="dot" style="background:#0F172A;"></span>4) Actual vs Predicted เทียบ 3 โมเดล (Test Set 20%)</div>
      <div class="img-wrap"><img src="chart_actual_vs_predicted.png" alt="Actual vs Predicted"></div>
      <p class="caption"><strong>Linear Regression</strong> แม่นที่สุดเกาะเส้นจริงได้ดี &bull; จุดคลาดเคลื่อนสูงสุดคือ <strong>GPT-5.2 Pro (5.97)</strong> เพราะเป็นแถว estimated ที่ขาดคะแนนย่อย 7/8 ด้าน</p>
    </div>
  </div>

  <!-- BOTTOM 3-COLUMN SUMMARY -->
  <div class="bottom-row">
    <div class="bottom-card blue">
      <h3>3 Key Insights สำหรับตัดสินใจ</h3>
      <ul class="insight-list">
        <li><strong>1. จ่ายแพงไม่เท่ากับฉลาด:</strong> ค่าสหสัมพันธ์ระหว่าง avg_price กับคะแนน = <strong>0.004</strong> รุ่นแพงสุด ($94.5–$105) ได้คะแนนเพียง 63.7–70.3</li>
        <li class="teal"><strong>2. Proprietary vs Open Weight:</strong> โมเดลปิดได้คะแนนเฉลี่ยสูงกว่า (<strong>75.38 vs 68.11</strong>) แต่ราคาเฉลี่ยแพงกว่าเกือบ 9 เท่า (<strong>$18.00 vs $2.10</strong>)</li>
        <li class="coral"><strong>3. Sweet Spot ที่คุ้มสุด:</strong> <strong>Gemini 4 Neon</strong> ($9.00, คะแนน 92.6) ทำคะแนนระดับ Top 3 ในราคาต่ำกว่ารุ่นอันดับ 1 ($24.00) กว่า 62%</li>
      </ul>
    </div>

    <div class="bottom-card teal">
      <h3>ผลเปรียบเทียบ 3 โมเดล &amp; คำแนะนำ</h3>
      <table>
        <thead>
          <tr><th>Model</th><th>MAE</th><th>RMSE</th><th>MAPE</th><th>R&sup2;</th></tr>
        </thead>
        <tbody>
          <tr class="best"><td>Linear Regression</td><td>1.66</td><td>2.46</td><td>2.48%</td><td>0.729</td></tr>
          <tr><td>Random Forest</td><td>1.96</td><td>3.11</td><td>2.90%</td><td>0.566</td></tr>
          <tr><td>Gradient Boosting</td><td>2.36</td><td>3.49</td><td>3.48%</td><td>0.455</td></tr>
        </tbody>
      </table>
      <div class="rec-mini">
        <strong>เลือกโมเดลแนะนำตามงบประมาณ:</strong><br>
        &bull; <strong>ประหยัด / Open Weight:</strong> DeepSeek V4.1 Flash 1214 (78.8 | $0.75)<br>
        &bull; <strong>สมดุลคุ้มค่า:</strong> Gemini Helium (85.0 | $4.50) / Gemini 4 Neon (92.6 | $9.00)<br>
        &bull; <strong>เรือธงคะแนนสูงสุด:</strong> GPT-6.3 Astra (95.2 | $24.00)
      </div>
    </div>

    <div class="bottom-card coral">
      <h3>Interactive Dashboard &amp; ข้อจำกัด</h3>
      <div class="qr-area">[วาง QR Code ของ<br>Streamlit Cloud ที่นี่<br>หลัง Deploy เสร็จ]</div>
      <div class="links">
        <strong>Streamlit:</strong> [วางลิงก์ .streamlit.app]<br>
        <strong>GitHub:</strong> github.com/siriwat-kum-cmyk/Ai-benchmask
      </div>
      <div class="limit-note">
        <strong>ข้อจำกัด:</strong> ข้อมูล Leaderboard สาธารณะมีค่าขาดหาย (เช่น multilingual 62%) และผลทำนายเป็นค่าประมาณเชิงสถิติ ควรทดสอบกับ Workload จริงก่อนใช้งาน
      </div>
    </div>
  </div>

  <div class="footer">Data Visualization Mini Project &bull; Source: BenchLM Full Rankings (https://benchlm.ai/#full-rankings) &bull; Built with Python, scikit-learn, Plotly &amp; Streamlit</div>
</div>
</body>
</html>
"""
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Saved {output_path}")


if __name__ == "__main__":
    build_pptx()
    build_poster_html()
