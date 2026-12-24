import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# =========================================================
# UNIFIED DESIGN SYSTEM & STUDENT INFO
# =========================================================
STUDENT_NAME = "นายสิริวรรธน์ ขำปลื้มจิต"
STUDENT_ID = "056860405036-5"
STUDENT_FULL = f"{STUDENT_NAME}  รหัสนักศึกษา {STUDENT_ID}"

NAVY = RGBColor(0x0F, 0x17, 0x2A)      # #0F172A
SLATE = RGBColor(0x33, 0x41, 0x55)     # #334155
MUTED = RGBColor(0x64, 0x74, 0x8B)     # #64748B
BLUE = RGBColor(0x25, 0x63, 0xEB)      # #2563EB
TEAL = RGBColor(0x0D, 0x94, 0x88)      # #0D9488
CORAL = RGBColor(0xEA, 0x58, 0x0C)     # #EA580C
PURPLE = RGBColor(0x7C, 0x3A, 0xED)    # #7C3AED
CANVAS = RGBColor(0xF8, 0xFA, 0xFC)    # #F8FAFC
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BORDER = RGBColor(0xE2, 0xE8, 0xF0)    # #E2E8F0
LIGHT_BLUE = RGBColor(0xEF, 0xF6, 0xFF)
LIGHT_TEAL = RGBColor(0xF0, 0xFD, 0xFA)
LIGHT_ORANGE = RGBColor(0xFF, 0xF7, 0xED)

FONT_NAME = "Leelawadee UI"
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
TOTAL_SLIDES = 11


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


def add_bullets(slide, x, y, w, h, items, size=13, color=SLATE, space_after=7):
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
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.12), BLUE)
    add_text(slide, Inches(0.55), Inches(0.26), Inches(11.4), Inches(0.48), title, size=23, color=NAVY, bold=True)
    add_text(slide, Inches(0.55), Inches(0.73), Inches(11.6), Inches(0.32), subtitle, size=12, color=MUTED)
    add_rect(slide, Inches(0.55), Inches(1.09), Inches(12.23), Inches(0.02), BORDER)
    add_text(
        slide,
        Inches(0.55),
        Inches(7.06),
        Inches(10.5),
        Inches(0.3),
        f"AI Benchmark Analysis & Prediction  |  {STUDENT_NAME} ({STUDENT_ID})  |  Source: benchlm.ai",
        size=9.5,
        color=MUTED,
    )
    add_text(
        slide,
        Inches(11.8),
        Inches(7.06),
        Inches(0.95),
        Inches(0.3),
        f"{page_num} / {TOTAL_SLIDES}",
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
# BUILD 11-SLIDE POWERPOINT PRESENTATION
# (Covers 100% of Week 1 Instructor Review Requirements)
# =========================================================
def build_pptx(output_path="AI_Benchmark_Presentation.pptx"):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    # ---------- Slide 1: Cover & Self-Introduction ----------
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, NAVY)
    add_rect(s1, Inches(0), Inches(0), Inches(0.28), SLIDE_H, BLUE)
    add_rect(s1, Inches(0.28), Inches(0), Inches(0.08), SLIDE_H, TEAL)

    add_rect(s1, Inches(9.2), Inches(1.4), Inches(3.5), Inches(1.35), RGBColor(0x1E, 0x29, 0x3B), rounded=True)
    add_text(s1, Inches(9.45), Inches(1.6), Inches(3.0), Inches(0.55), "50 โมเดล", size=28, color=RGBColor(0x60, 0xA5, 0xFA), bold=True)
    add_text(s1, Inches(9.45), Inches(2.15), Inches(3.0), Inches(0.35), "จาก 16 ผู้พัฒนาทั่วโลก (BenchLM)", size=12, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(9.2), Inches(3.05), Inches(3.5), Inches(1.35), RGBColor(0x1E, 0x29, 0x3B), rounded=True)
    add_text(s1, Inches(9.45), Inches(3.25), Inches(3.0), Inches(0.55), "R² = 0.729", size=28, color=RGBColor(0x2D, 0xD4, 0xBF), bold=True)
    add_text(s1, Inches(9.45), Inches(3.8), Inches(3.0), Inches(0.35), "Linear Regression (RMSE 2.46)", size=12, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(9.2), Inches(4.7), Inches(3.5), Inches(1.35), RGBColor(0x1E, 0x29, 0x3B), rounded=True)
    add_text(s1, Inches(9.45), Inches(4.9), Inches(3.0), Inches(0.55), "r = 0.004", size=28, color=RGBColor(0xFB, 0x92, 0x3C), bold=True)
    add_text(s1, Inches(9.45), Inches(5.45), Inches(3.0), Inches(0.35), "ราคาแทบไม่สัมพันธ์กับความฉลาด", size=12, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(0.85), Inches(1.45), Inches(3.4), Inches(0.42), BLUE, rounded=True)
    add_text(s1, Inches(0.85), Inches(1.47), Inches(3.4), Inches(0.38), "DATA VISUALIZATION MINI PROJECT", size=11, color=WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s1, Inches(0.85), Inches(2.1), Inches(8.0), Inches(1.5), "AI Benchmark\nAnalysis & Prediction", size=46, color=WHITE, bold=True)
    add_text(s1, Inches(0.85), Inches(3.9), Inches(8.0), Inches(0.75), "การวิเคราะห์ความคุ้มค่าและพยากรณ์คะแนนโมเดล AI (LLM)\nเพื่อช่วยเลือกใช้งานให้เหมาะกับงบประมาณและประสิทธิภาพ", size=17, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_rect(s1, Inches(0.85), Inches(4.95), Inches(7.7), Inches(0.025), RGBColor(0x33, 0x41, 0x55))
    add_text(s1, Inches(0.85), Inches(5.18), Inches(7.9), Inches(0.42), f"จัดทำโดย: {STUDENT_NAME}", size=16, color=WHITE, bold=True)
    add_text(s1, Inches(0.85), Inches(5.6), Inches(7.9), Inches(0.36), f"รหัสนักศึกษา: {STUDENT_ID}", size=14, color=RGBColor(0x93, 0xC5, 0xFD), bold=True)
    add_text(s1, Inches(0.85), Inches(6.08), Inches(8.0), Inches(0.35), "แหล่งข้อมูล: https://benchlm.ai/#full-rankings  |  GitHub: siriwat-kum-cmyk/Ai-benchmask", size=11, color=RGBColor(0x94, 0xA3, 0xB8))

    # ---------- Slide 2: Objective, Target User & Story Topics ----------
    s2 = prs.slides.add_slide(blank)
    add_header(s2, "วัตถุประสงค์ในการเล่าเรื่อง ผู้ใช้งานเป้าหมาย และประเด็นเรื่องเล่า", "กำหนดกรอบการวิเคราะห์ให้ตอบโจทย์การตัดสินใจจริงของผู้ใช้งาน", 2)

    add_rect(s2, Inches(0.55), Inches(1.38), Inches(5.95), Inches(2.4), WHITE, BORDER, rounded=True)
    add_rect(s2, Inches(0.55), Inches(1.38), Inches(5.95), Inches(0.1), CORAL)
    add_text(s2, Inches(0.85), Inches(1.62), Inches(5.4), Inches(0.4), "วัตถุประสงค์ในการเล่าเรื่อง (Storytelling Objective)", size=16.5, color=NAVY, bold=True)
    add_bullets(s2, Inches(0.8), Inches(2.08), Inches(5.45), Inches(1.55), [
        ("แก้ปัญหาเลือกโมเดลไม่คุ้มงบ:", "ราคา API ต่างกันเกิน 100 เท่า ($0–$105/1M) ขณะที่คะแนนอยู่ช่วง 63.1–95.2"),
        ("เปลี่ยนตารางดิบเป็นภาพที่ตัดสินใจได้:", "ชี้จุดสมดุลระหว่างความฉลาดกับต้นทุนผ่านเส้น Pareto Frontier"),
        ("พยากรณ์คะแนนได้จริง:", "สร้างโมเดล ML และเปิดให้ทดลองใช้งานผ่านเว็บ Interactive Dashboard"),
    ], size=12.5)

    add_rect(s2, Inches(6.85), Inches(1.38), Inches(5.93), Inches(2.4), WHITE, BORDER, rounded=True)
    add_rect(s2, Inches(6.85), Inches(1.38), Inches(5.93), Inches(0.1), TEAL)
    add_text(s2, Inches(7.15), Inches(1.62), Inches(5.4), Inches(0.4), "ผู้ใช้งานเป้าหมาย (Target User)", size=16.5, color=NAVY, bold=True)
    add_bullets(s2, Inches(7.1), Inches(2.08), Inches(5.45), Inches(1.55), [
        ("นักพัฒนา & วิศวกรซอฟต์แวร์:", "ต้องการเลือก LLM API ใส่แอปพลิเคชันโดยคุมต้นทุนได้"),
        ("ทีม Tech Lead / องค์กร:", "ชั่งน้ำหนักระหว่างโมเดลปิด (Proprietary) และ Open Weight"),
        ("ผู้บริหารงบประมาณด้าน AI:", "ต้องการหลักฐานเชิงข้อมูลก่อนอนุมัติค่าใช้จ่าย API"),
    ], size=12.5)

    add_text(s2, Inches(0.55), Inches(4.08), Inches(12.2), Inches(0.4), "3 ประเด็นเรื่องเล่าจากกราฟ (Story Topics)", size=16.5, color=NAVY, bold=True)
    q_cards = [
        ("ประเด็นที่ 1", "Performance vs Cost", "โมเดลไหนคุ้มค่าที่สุดบนเส้น Pareto Frontier และราคาที่แพงกว่าการันตีความฉลาดจริงหรือไม่?", BLUE, LIGHT_BLUE),
        ("ประเด็นที่ 2", "Feature Correlation", "คะแนนย่อยด้านใดสัมพันธ์กับ overallScore มากที่สุด เพื่อคัดเลือกเป็นตัวแปรคุณลักษณะ (x)?", TEAL, LIGHT_TEAL),
        ("ประเด็นที่ 3", "Creator & Source Type", "คะแนนและราคาต่างกันอย่างไรระหว่างผู้พัฒนาแต่ละค่าย และกลุ่ม Proprietary vs Open Weight?", CORAL, LIGHT_ORANGE),
    ]
    for idx, (num, head, desc, acc, bg) in enumerate(q_cards):
        cx = Inches(0.55 + idx * 4.18)
        add_rect(s2, cx, Inches(4.56), Inches(3.85), Inches(2.15), bg, BORDER, rounded=True)
        add_text(s2, cx + Inches(0.24), Inches(4.74), Inches(2.0), Inches(0.36), num, size=13, color=acc, bold=True)
        add_text(s2, cx + Inches(0.24), Inches(5.12), Inches(3.4), Inches(0.38), head, size=16, color=NAVY, bold=True)
        add_text(s2, cx + Inches(0.24), Inches(5.58), Inches(3.4), Inches(0.95), desc, size=12, color=SLATE)

    # ---------- Slide 3: Dataset, Collection & Data Preparation ----------
    s3 = prs.slides.add_slide(blank)
    add_header(s3, "ข้อมูล แหล่งที่มา วิธีจัดเก็บ และการเตรียมข้อมูล (Data Preparation)", "ชื่อชุดข้อมูล: BenchLM Full Rankings (ai_benchmark_raw.csv)  |  แหล่งที่มา: https://benchlm.ai/#full-rankings", 3)

    kpis = [
        ("50 โมเดล", "16 ผู้พัฒนา (1 แถว = 1 โมเดล)", BLUE),
        ("21 → 23 คอลัมน์", "คะแนนรวม + 8 หมวด + ราคา API", NAVY),
        ("63.1 – 95.2", "ช่วงคะแนน overallScore (เฉลี่ย 73.64)", TEAL),
        ("$0 – $105 / 1M", "Proprietary 38 / Open 11 / Pending 1", CORAL),
    ]
    for i, (val, lbl, col) in enumerate(kpis):
        kx = Inches(0.55 + i * 3.12)
        add_rect(s3, kx, Inches(1.32), Inches(2.88), Inches(0.95), WHITE, BORDER, rounded=True)
        add_text(s3, kx + Inches(0.1), Inches(1.4), Inches(2.68), Inches(0.45), val, size=20, color=col, bold=True, align=PP_ALIGN.CENTER)
        add_text(s3, kx + Inches(0.1), Inches(1.86), Inches(2.68), Inches(0.32), lbl, size=10.2, color=MUTED, align=PP_ALIGN.CENTER)

    add_rect(s3, Inches(0.55), Inches(2.45), Inches(5.65), Inches(1.25), LIGHT_BLUE, BORDER, rounded=True)
    add_text(s3, Inches(0.78), Inches(2.54), Inches(5.2), Inches(0.32), "วิธีการจัดเก็บข้อมูล (Data Collection & Storage)", size=13.5, color=BLUE, bold=True)
    add_bullets(s3, Inches(0.75), Inches(2.86), Inches(5.25), Inches(0.8), [
        "Export ตาราง CSV จากเว็บ BenchLM บันทึกเป็น ai_benchmark_raw.csv",
        "จดแหล่งอ้างอิงใน แหล่งอ้างอิง.txt และจัดเก็บเป็นระบบบน GitHub Repo",
    ], size=11, space_after=3)

    add_text(s3, Inches(0.55), Inches(3.84), Inches(5.65), Inches(0.34), "สรุปค่าที่ขาดหาย (Missing Values ก่อนเตรียมข้อมูล)", size=13, color=NAVY, bold=True)
    mv_rows = [
        ["multilingual", "31 (62%)", "math / instructionFollowing", "14 (28%)"],
        ["multimodalGrounded", "9 (18%)", "knowledge", "8 (16%)"],
        ["coding / reasoning", "4 (8%)", "inputPrice / outputPrice", "3 (6%)"],
        ["agentic", "1 (2%)", "overallScore (Target y)", "0 (0%)"],
    ]
    add_styled_table(
        s3,
        Inches(0.55),
        Inches(4.2),
        Inches(5.65),
        Inches(2.45),
        ["คอลัมน์", "ว่าง", "คอลัมน์", "ว่าง"],
        mv_rows,
        col_widths=[Inches(1.85), Inches(0.95), Inches(1.9), Inches(0.95)],
        font_size=10,
    )

    add_rect(s3, Inches(6.48), Inches(2.45), Inches(6.3), Inches(4.2), WHITE, BORDER, rounded=True)
    add_rect(s3, Inches(6.48), Inches(2.45), Inches(6.3), Inches(0.1), TEAL)
    add_text(s3, Inches(6.75), Inches(2.68), Inches(5.8), Inches(0.38), "วิธีการจัดเตรียมข้อมูล: ทำอะไร → เพื่ออะไร", size=15, color=NAVY, bold=True)
    add_bullets(s3, Inches(6.72), Inches(3.12), Inches(5.85), Inches(3.4), [
        ("แปลงชนิดตัวเลข (pd.to_numeric):", "ล้างอักขระและเปลี่ยนช่องว่างเป็น NaN เพื่อให้คำนวณสถิติและ Correlation ได้ไม่ Error"),
        ("ตัดแถวซ้ำ & กรอง overallScore > 0:", "รับประกันข้อมูลสะอาดและป้องกันปัญหาหารศูนย์ตอนคำนวณ MAPE"),
        ("สร้าง avg_price & value_index (เฉพาะ EDA):", "ใช้วัดความคุ้มค่าบนกราฟ โดยไม่ส่งเข้าโมเดลเพื่อป้องกัน Data Leakage"),
        ("เติมค่าว่างใน Pipeline (SimpleImputer median):", "ให้เรียนรู้ค่ามัธยฐานจากชุด Train เท่านั้น ป้องกันข้อมูลชุด Test รั่วไหล"),
        ("บันทึกแบบ UTF-8-SIG (ai_benchmark_prepared.csv):", "เปิดใน Excel และ Streamlit ได้ภาษาไทยครบไม่เพี้ยน"),
    ], size=11.8, space_after=7)

    # ---------- Slide 4: Color Theme & Visual Design Principles (NEW) ----------
    s4 = prs.slides.add_slide(blank)
    add_header(s4, "การกำหนดธีมสีและหลักออกแบบภาพประกอบ (Design & Color Theme)", "คุมโทนสีเดียวกันทั้ง Notebook, สไลด์, โปสเตอร์ A3 และ Interactive Dashboard เพื่อการสื่อสารที่ชัดเจน", 4)

    swatches = [
        ("Primary Navy", "#0F172A", "หัวข้อหลัก เส้นค่าจริง\nและความน่าเชื่อถือ", NAVY, WHITE),
        ("Tech Blue", "#2563EB", "โมเดล Proprietary\nและกราฟหลัก", BLUE, WHITE),
        ("Value Teal", "#0D9488", "โมเดล Open Weight\nและกลุ่มคุ้มค่า", TEAL, WHITE),
        ("Accent Coral", "#EA580C", "เส้น Pareto Frontier\nและจุดเน้นสำคัญ", CORAL, WHITE),
        ("Clean Canvas", "#F8FAFC", "พื้นหลังสบายตา\nลดสัญญาณรบกวน", CANVAS, NAVY),
    ]
    for i, (name, hx, role, bg_c, txt_c) in enumerate(swatches):
        sx = Inches(0.55 + i * 2.49)
        add_rect(s4, sx, Inches(1.42), Inches(2.28), Inches(1.22), bg_c, BORDER if bg_c == CANVAS else None, rounded=True)
        add_text(s4, sx + Inches(0.14), Inches(1.56), Inches(2.0), Inches(0.36), name, size=14, color=txt_c, bold=True)
        add_text(s4, sx + Inches(0.14), Inches(1.94), Inches(2.0), Inches(0.3), hx, size=12, color=txt_c)
        add_rect(s4, sx, Inches(2.74), Inches(2.28), Inches(0.86), WHITE, BORDER, rounded=True)
        add_text(s4, sx + Inches(0.1), Inches(2.84), Inches(2.08), Inches(0.68), role, size=11, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_rect(s4, Inches(0.55), Inches(3.92), Inches(6.0), Inches(2.85), WHITE, BORDER, rounded=True)
    add_rect(s4, Inches(0.55), Inches(3.92), Inches(6.0), Inches(0.1), BLUE)
    add_text(s4, Inches(0.85), Inches(4.15), Inches(5.4), Inches(0.38), "หลักทฤษฎี Data Visualization ที่นำมาใช้", size=15.5, color=NAVY, bold=True)
    add_bullets(s4, Inches(0.8), Inches(4.6), Inches(5.5), Inches(2.0), [
        ("เลือกกราฟตรงโจทย์:", "Bar เปรียบเทียบอันดับ, Scatter + Pareto ดูความคุ้มค่า, Heatmap ดูสหสัมพันธ์, Line เทียบค่าจริง-พยากรณ์"),
        ("ไม่บิดเบือนสัดส่วน:", "กราฟแท่ง Top 15 เริ่มแกน X ที่ 0 พร้อมใส่ตัวเลขกำกับท้ายแท่งทุกตัว"),
        ("จัดการ Outlier อย่างเหมาะสม:", "ใช้แกน symlog ($0–$105) ให้เห็นทั้งรุ่นฟรี $0 และรุ่นแพง $105 โดยไม่เบียดกัน"),
        ("สเกลสีแบบ Diverging:", "Heatmap ล็อกช่วง -1 ถึง +1 (RdBu_r) ให้ค่าใกล้ศูนย์เป็นสีอ่อนอ่านง่าย"),
    ], size=12, space_after=6)

    add_rect(s4, Inches(6.85), Inches(3.92), Inches(5.93), Inches(2.85), WHITE, BORDER, rounded=True)
    add_rect(s4, Inches(6.85), Inches(3.92), Inches(5.93), Inches(0.1), TEAL)
    add_text(s4, Inches(7.15), Inches(4.15), Inches(5.4), Inches(0.38), "องค์ประกอบภาพประกอบและตัวอักษร", size=15.5, color=NAVY, bold=True)
    add_bullets(s4, Inches(7.1), Inches(4.6), Inches(5.45), Inches(2.0), [
        ("องค์ประกอบกราฟครบถ้วน:", "มีชื่อกราฟ ชื่อแกน X/Y พร้อมหน่วย (USD/1M), Legend และคำอธิบาย Insight"),
        ("ลดความรกของสี (Color Semantics):", "สีเดียวกันสื่อความหมายเดิมตลอดทั้งงาน เช่น เขียว = Open Weight, ส้ม = Pareto"),
        ("ฟอนต์ชัดเจนทั้งไทย-อังกฤษ:", "ใช้ Leelawadee UI ขนาดอ่านง่าย จัดวางสไลด์โปร่ง ไม่ยัดข้อความแน่น"),
        ("เชื่อมภาพนิ่งกับ Interactive:", "กราฟในสไลด์และโปสเตอร์ตรงกับแดชบอร์ด Streamlit ช่วยให้ผู้ฟังตามทันทันที"),
    ], size=12, space_after=6)

    # ---------- Slide 5: Chart #1 Top 15 ----------
    s5 = prs.slides.add_slide(blank)
    add_header(s5, "กราฟหลัก #1: Top 15 AI Models ตาม overallScore", "ตอบวัตถุประสงค์ด้านการจัดอันดับความสามารถและเปรียบเทียบผู้พัฒนา (Creator)", 5)

    add_rect(s5, Inches(0.5), Inches(1.32), Inches(8.15), Inches(5.4), WHITE, BORDER, rounded=True)
    s5.shapes.add_picture("chart_top15_models.png", Inches(0.62), Inches(1.48), width=Inches(7.9))

    add_rect(s5, Inches(8.9), Inches(1.32), Inches(3.9), Inches(5.4), WHITE, BORDER, rounded=True)
    add_rect(s5, Inches(8.9), Inches(1.32), Inches(3.9), Inches(0.1), BLUE)
    add_text(s5, Inches(9.18), Inches(1.58), Inches(3.35), Inches(0.4), "เรื่องราวจากกราฟ & ผู้ใช้งาน", size=15.5, color=NAVY, bold=True)
    add_bullets(s5, Inches(9.15), Inches(2.06), Inches(3.4), Inches(3.15), [
        ("Top 3 ระดับเรือธง:", "GPT-6.3 Astra (95.2), Claude Fable 5.2 (93.2), Gemini 4 Neon (92.6)"),
        ("Top 10 ผูกขาดโดย 3 ค่ายใหญ่:", "OpenAI, Google และ Anthropic ครองอันดับ 1–10 ทั้งหมด (Proprietary)"),
        ("Open Weight แข็งแกร่งขึ้น:", "DeepSeek V4.1 Flash 1214 ติดอันดับ 15 ด้วยคะแนน 78.8"),
        ("เชื่อมโยงผู้ใช้งาน:", "ถ้าเน้นคุณภาพสูงสุดเลือกกลุ่ม Top 3 แต่ถ้าต้องดูความคุ้มค่าต้องเทียบราคาในกราฟถัดไป"),
    ], size=12.2, space_after=9)
    add_rect(s5, Inches(9.18), Inches(5.5), Inches(3.35), Inches(0.95), LIGHT_BLUE, rounded=True)
    add_text(s5, Inches(9.3), Inches(5.6), Inches(3.12), Inches(0.75), "ช่วงห่าง Top 1 กับ Top 15\nเพียง 16.4 คะแนน (95.2 vs 78.8)", size=12, color=BLUE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # ---------- Slide 6: Chart #2 Scatter & Pareto ----------
    s6 = prs.slides.add_slide(blank)
    add_header(s6, "กราฟเฉพาะทาง: Performance vs Cost & Pareto Frontier", "ตอบประเด็นเรื่องเล่าที่ 1 — โมเดลใดคุ้มค่าที่สุดเมื่อเทียบคะแนนกับต้นทุน API", 6)

    add_rect(s6, Inches(0.5), Inches(1.32), Inches(8.15), Inches(5.4), WHITE, BORDER, rounded=True)
    s6.shapes.add_picture("chart_scatter_value.png", Inches(0.62), Inches(1.48), width=Inches(7.9))

    add_rect(s6, Inches(8.9), Inches(1.32), Inches(3.9), Inches(5.4), WHITE, BORDER, rounded=True)
    add_rect(s6, Inches(8.9), Inches(1.32), Inches(3.9), Inches(0.1), CORAL)
    add_text(s6, Inches(9.18), Inches(1.58), Inches(3.35), Inches(0.38), "เชื่อมโยงการตัดสินใจผู้ใช้งาน", size=15.5, color=NAVY, bold=True)
    add_bullets(s6, Inches(9.15), Inches(2.02), Inches(3.4), Inches(2.05), [
        ("จ่ายแพง ≠ ฉลาดกว่า:", "รุ่น Outlier ($94.5–$105) ได้แค่ 63.7–70.3 คะแนน"),
        ("เส้น Pareto Frontier:", "ชี้ 8 โมเดลที่ดีที่สุดในแต่ละระดับงบ ไม่มีตัวอื่นทั้งถูกกว่าและเก่งกว่า"),
    ], size=12, space_after=6)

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
        s6,
        Inches(9.1),
        Inches(4.02),
        Inches(3.5),
        Inches(2.5),
        ["Pareto Model", "Score", "Avg $/1M"],
        p_rows,
        col_widths=[Inches(1.85), Inches(0.75), Inches(0.9)],
        font_size=9.5,
    )

    # ---------- Slide 7: Chart #3 Correlation Heatmap & Feature Selection (x) ----------
    s7 = prs.slides.add_slide(blank)
    add_header(s7, "กราฟบังคับ: Correlation Heatmap & การคัดเลือกตัวแปรคุณลักษณะ (x)", "ตอบประเด็นเรื่องเล่าที่ 2 — ปัจจัยใดสัมพันธ์กับ overallScore มากที่สุด และที่มาของฟีเจอร์เข้าโมเดล", 7)

    add_rect(s7, Inches(0.5), Inches(1.32), Inches(7.1), Inches(5.42), WHITE, BORDER, rounded=True)
    s7.shapes.add_picture("chart_correlation_heatmap.png", Inches(0.7), Inches(1.42), height=Inches(5.22))

    add_rect(s7, Inches(7.88), Inches(1.32), Inches(4.9), Inches(5.42), WHITE, BORDER, rounded=True)
    add_rect(s7, Inches(7.88), Inches(1.32), Inches(4.9), Inches(0.1), TEAL)
    add_text(s7, Inches(8.16), Inches(1.56), Inches(4.35), Inches(0.38), "ค่าสหสัมพันธ์ & วิธีหาตัวแปร x (10 ตัว)", size=15.5, color=NAVY, bold=True)

    c_rows = [
        ["instructionFollowing / math", "0.984 / 0.979", "สูงมาก"],
        ["agentic / reasoning", "0.971 / 0.958", "สูงมาก"],
        ["multilingual / multimodal", "0.952 / 0.951", "สูงมาก"],
        ["coding / knowledge", "0.930 / 0.928", "สูงมาก"],
        ["inputPrice / outputPrice", "0.057 / -0.005", "แทบเป็น 0"],
    ]
    add_styled_table(
        s7,
        Inches(8.12),
        Inches(2.04),
        Inches(4.42),
        Inches(2.15),
        ["ตัวแปรคุณลักษณะ (x)", "r กับ y", "ระดับ"],
        c_rows,
        col_widths=[Inches(2.15), Inches(1.27), Inches(1.0)],
        font_size=10.5,
        highlight_row=4,
    )
    add_bullets(s7, Inches(8.12), Inches(4.34), Inches(4.42), Inches(2.25), [
        ("วิธีได้มาซึ่ง x (10 ตัว):", "คัดจาก Correlation Heatmap + บริบทโดเมน AI Benchmark (คะแนนย่อย 8 ด้าน + ราคา API 2 ด้าน)"),
        ("สิ่งที่ตัดออกเพื่อกัน Data Leakage:", "ไม่ใช้ rank, interval90Lower/Upper และ value_index เพราะคำนวณมาจาก overallScore โดยตรง"),
    ], size=11.8, space_after=8)

    # ---------- Slide 8: Data Storytelling Summary ----------
    s8 = prs.slides.add_slide(blank)
    add_header(s8, "Data Storytelling: สรุปเรื่องราว 4 มุมมองเชื่อมโยงผู้ใช้งาน", "ตอบประเด็นเรื่องเล่าที่ 3 — เปรียบเทียบ Proprietary กับ Open Weight เพื่อช่วยวางกลยุทธ์", 8)

    add_rect(s8, Inches(0.48), Inches(1.32), Inches(8.1), Inches(5.45), WHITE, BORDER, rounded=True)
    s8.shapes.add_picture("storytelling_dashboard.png", Inches(0.58), Inches(1.45), width=Inches(7.9))

    add_rect(s8, Inches(8.8), Inches(1.32), Inches(4.0), Inches(5.45), WHITE, BORDER, rounded=True)
    add_rect(s8, Inches(8.8), Inches(1.32), Inches(4.0), Inches(0.1), NAVY)
    add_text(s8, Inches(9.08), Inches(1.56), Inches(3.45), Inches(0.38), "เรื่องเล่าเชื่อมโยง Target User", size=15.5, color=NAVY, bold=True)
    add_bullets(s8, Inches(9.05), Inches(2.02), Inches(3.5), Inches(2.5), [
        ("1. อย่าตัดสินจากราคา:", "r = 0.004 รุ่นแพงสุด ($105) แพ้ Gemini 4 Neon ($9) กว่า 22 คะแนน"),
        ("2. โมเดลปิด vs Open Weight:", "Proprietary คะแนนเฉลี่ยสูงกว่า (+7.27) แต่ราคาเฉลี่ยแพงกว่าเกือบ 9 เท่า"),
        ("3. ใช้งานได้ทันที:", "สตาร์ทอัพประหยัดงบได้ทันทีด้วย DeepSeek ($0.75) หรือขยับไป Gemini 4 Neon ($9)"),
    ], size=11.8, space_after=8)

    st_rows = [
        ["Proprietary (38)", "75.38", "$18.00", "$9.00"],
        ["Open Weight (11)", "68.11", "$2.10", "$0.75"],
        ["Pending (1)", "68.40", "$1.67", "$1.67"],
    ]
    add_styled_table(
        s8,
        Inches(9.0),
        Inches(4.78),
        Inches(3.6),
        Inches(1.6),
        ["Source Type", "Mean", "Avg $", "Med $"],
        st_rows,
        col_widths=[Inches(1.45), Inches(0.7), Inches(0.75), Inches(0.7)],
        font_size=9.5,
    )

    # ---------- Slide 9: ML Model (All Instructor Sub-Points Explicit) ----------
    s9 = prs.slides.add_slide(blank)
    add_header(s9, "ส่วน Model Machine Learning: ประเภท ตัวแปร ตัวชี้วัด และผลเปรียบเทียบ", "แบ่งข้อมูล Train 80% (40 โมเดล) / Test 20% (10 โมเดล) | random_state=42", 9)

    spec_items = [
        ("ประเภท ML", "Regression\n(ทำนายค่าต่อเนื่อง)", BLUE),
        ("ตัวแปรเป้าหมาย (y)", "overallScore\n(คะแนนรวม 0–100)", NAVY),
        ("ตัวแปรคุณลักษณะ (x)", "10 ฟีเจอร์\n(8 คะแนนย่อย + 2 ราคา)", TEAL),
        ("ดัชนีวัดประสิทธิภาพ", "MAE, RMSE (หลัก)\nMAPE (%), R² Score", CORAL),
        ("Best Model", "Linear Regression\n(RMSE 2.46 | R² 0.729)", BLUE),
    ]
    for i, (k, v, col) in enumerate(spec_items):
        bx = Inches(0.55 + i * 2.49)
        add_rect(s9, bx, Inches(1.28), Inches(2.32), Inches(0.95), WHITE, BORDER, rounded=True)
        add_rect(s9, bx, Inches(1.28), Inches(2.32), Inches(0.08), col)
        add_text(s9, bx + Inches(0.08), Inches(1.38), Inches(2.16), Inches(0.28), k, size=10, color=MUTED, bold=True, align=PP_ALIGN.CENTER)
        add_text(s9, bx + Inches(0.08), Inches(1.65), Inches(2.16), Inches(0.52), v, size=10.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    m_rows = [
        ["Linear Regression (+ StandardScaler) — Best Model", "1.6600", "2.4619", "2.4837%", "0.7288"],
        ["Random Forest Regressor (n=200, max_depth=8)", "1.9600", "3.1139", "2.8983%", "0.5662"],
        ["Gradient Boosting Regressor (n=200, lr=0.05)", "2.3612", "3.4915", "3.4837%", "0.4546"],
    ]
    add_styled_table(
        s9,
        Inches(0.55),
        Inches(2.36),
        Inches(12.23),
        Inches(1.35),
        ["Model (3 อัลกอริทึม)", "MAE", "RMSE (เกณฑ์หลัก)", "MAPE (%)", "R² Score"],
        m_rows,
        col_widths=[Inches(4.73), Inches(1.6), Inches(2.2), Inches(1.9), Inches(1.8)],
        font_size=11.5,
        highlight_row=0,
    )

    add_rect(s9, Inches(0.55), Inches(3.86), Inches(8.1), Inches(3.0), WHITE, BORDER, rounded=True)
    s9.shapes.add_picture("chart_actual_vs_predicted.png", Inches(0.78), Inches(3.92), height=Inches(2.88))

    add_rect(s9, Inches(8.9), Inches(3.86), Inches(3.88), Inches(3.0), LIGHT_ORANGE, BORDER, rounded=True)
    add_text(s9, Inches(9.15), Inches(4.02), Inches(3.4), Inches(0.36), "อธิบายกราฟผลประสิทธิภาพ", size=14.5, color=CORAL, bold=True)
    add_bullets(s9, Inches(9.12), Inches(4.42), Inches(3.45), Inches(2.35), [
        ("Linear Regression ดีที่สุด:", "เส้นพยากรณ์เกาะค่าจริงใกล้สุด เพราะความสัมพันธ์ x→y เป็นเชิงเส้นสูงและข้อมูล 50 แถว"),
        ("จุด Error สูงสุด (GPT-5.2 Pro):", "จริง 63.7 ทำนาย 69.67 (คลาด 5.97) เพราะขาดคะแนนย่อย 7/8 ด้าน จึงถูกเติมมัธยฐาน"),
    ], size=11.5, space_after=6)

    # ---------- Slide 10: Interactive Dashboard & Prediction Workflow ----------
    s10 = prs.slides.add_slide(blank)
    add_header(s10, "การนำ Model มาประยุกต์ใน Interactive Dashboard & วิธีการพยากรณ์", "เชื่อมโยงไฟล์ best_model.pkl และ best_model_info.pkl เข้ากับเว็บ Streamlit Cloud", 10)

    flow_steps = [
        ("1. โหลดโมเดล (.pkl)", "โหลด best_model.pkl &\nbest_model_info.pkl\nด้วย @st.cache_resource", BLUE),
        ("2. แสดงผล Sidebar & KPI", "ดึง RMSE, MAE, MAPE, R²\nชุดเดียวกันแสดง Sidebar\nและกราฟประเมินผลตรงกัน", TEAL),
        ("3. รับค่า x (10 ฟีเจอร์)", "ผู้ใช้ปรับคะแนนย่อย 8 ด้าน\n+ ราคา input/output ใน\nPlayground (ค่าเริ่มต้น=มัธยฐาน)", CORAL),
        ("4. พยากรณ์ทันที", "แปลงเป็น DataFrame 1 แถว\nเรียก best_model.predict()\nแสดงคะแนน + เทียบค่าเฉลี่ย", NAVY),
    ]
    for i, (ft, fd, col) in enumerate(flow_steps):
        fx = Inches(0.55 + i * 3.12)
        add_rect(s10, fx, Inches(1.38), Inches(2.88), Inches(1.62), WHITE, BORDER, rounded=True)
        add_rect(s10, fx, Inches(1.38), Inches(2.88), Inches(0.1), col)
        add_text(s10, fx + Inches(0.12), Inches(1.55), Inches(2.64), Inches(0.36), ft, size=13, color=col, bold=True, align=PP_ALIGN.CENTER)
        add_text(s10, fx + Inches(0.12), Inches(1.94), Inches(2.64), Inches(0.95), fd, size=11, color=SLATE, align=PP_ALIGN.CENTER)

    add_rect(s10, Inches(0.55), Inches(3.26), Inches(7.2), Inches(3.45), WHITE, BORDER, rounded=True)
    add_rect(s10, Inches(0.55), Inches(3.26), Inches(7.2), Inches(0.1), BLUE)
    add_text(s10, Inches(0.85), Inches(3.48), Inches(6.6), Inches(0.38), "ความสามารถหลักของ Interactive Dashboard (app.py)", size=15.5, color=NAVY, bold=True)
    add_bullets(s10, Inches(0.8), Inches(3.94), Inches(6.7), Inches(2.65), [
        ("ตัวกรองแบบไดนามิก:", "เลือก Creator, Source Type และช่วงคะแนน อัปเดต KPI และกราฟทันที"),
        ("กราฟ Plotly เชิงโต้ตอบ:", "Hover ดูรายละเอียดโมเดล, ซูมช่วงราคา $0–$35 พร้อมเส้น Pareto Frontier"),
        ("หน้า Playground พยากรณ์สด:", "จำลองสเปกโมเดลใหม่เพื่อทำนาย overallScore จาก Pipeline เดียวกับตอนเทรน"),
        ("ประเมินผล + ดาวน์โหลด CSV:", "กราฟ Actual vs Predicted + Absolute Error และปุ่มโหลดตารางที่กรองแล้ว"),
    ], size=12.5, space_after=8)

    add_rect(s10, Inches(8.05), Inches(3.26), Inches(4.73), Inches(3.45), WHITE, BORDER, rounded=True)
    add_rect(s10, Inches(8.05), Inches(3.26), Inches(4.73), Inches(0.1), TEAL)
    add_text(s10, Inches(8.25), Inches(3.46), Inches(4.33), Inches(0.36), "ลิงก์ Streamlit Cloud & GitHub", size=14.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    add_rect(s10, Inches(9.32), Inches(3.9), Inches(2.2), Inches(1.65), RGBColor(0xF1, 0xF5, 0xF9), BORDER, rounded=True)
    add_text(s10, Inches(9.4), Inches(4.32), Inches(2.04), Inches(0.85), "[วาง QR Code\nStreamlit Cloud\nหลัง Deploy]", size=11, color=MUTED, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s10, Inches(8.2), Inches(5.68), Inches(4.43), Inches(0.9), "Streamlit: [วางลิงก์ .streamlit.app ที่นี่]\nGitHub: github.com/siriwat-kum-cmyk/Ai-benchmask", size=10.5, color=BLUE, bold=True, align=PP_ALIGN.CENTER)

    # ---------- Slide 11: User Value, Key Learnings & Closing ----------
    s11 = prs.slides.add_slide(blank)
    add_header(s11, "คำแนะนำผู้ใช้งาน ข้อจำกัด และสิ่งที่ผู้เรียนได้จากการทำ Mini Project", "สรุปคุณค่าเชิงปฏิบัติและบทเรียนสำคัญตลอดกระบวนการทำงาน", 11)

    rec_rows = [
        ["ประหยัด / Open Weight", "DeepSeek V4.1 Flash 1214", "78.8", "$0.75", "คุมต้นทุนงานปริมาณมาก หรือ Self-host"],
        ["สมดุลคุ้มค่า (Balanced)", "Gemini Helium / Gemini 4 Neon", "85.0 / 92.6", "$4.50 / $9.00", "คะแนนระดับ Top 3 ในราคาประหยัดกว่ารุ่นเรือธงเกินครึ่ง"],
        ["ประสิทธิภาพสูงสุด", "GPT-6.3 Astra", "95.2", "$24.00", "งานซับซ้อนที่ต้องการความแม่นยำสูงสุด"],
    ]
    add_styled_table(
        s11,
        Inches(0.55),
        Inches(1.34),
        Inches(12.23),
        Inches(1.85),
        ["กลุ่มงบประมาณ", "โมเดลแนะนำ", "Score", "Avg $/1M", "เหตุผลที่ตอบโจทย์ Target User"],
        rec_rows,
        col_widths=[Inches(2.4), Inches(2.9), Inches(1.35), Inches(1.45), Inches(4.13)],
        font_size=11.5,
        highlight_row=1,
    )

    add_rect(s11, Inches(0.55), Inches(3.45), Inches(6.9), Inches(3.32), LIGHT_TEAL, BORDER, rounded=True)
    add_rect(s11, Inches(0.55), Inches(3.45), Inches(6.9), Inches(0.1), TEAL)
    add_text(s11, Inches(0.82), Inches(3.68), Inches(6.35), Inches(0.38), "สิ่งที่ผู้เรียนได้รับจากการทำ Mini Project", size=16, color=NAVY, bold=True)
    add_bullets(s11, Inches(0.8), Inches(4.14), Inches(6.4), Inches(2.45), [
        ("การเตรียมข้อมูลอย่างมีวินัย:", "เข้าใจการจัดการ Missing Values และป้องกัน Data Leakage ด้วย sklearn Pipeline"),
        ("ทฤษฎี Data Visualization & Storytelling:", "ฝึกเลือกชนิดกราฟ ธีมสี และเล่าเรื่องให้ตอบโจทย์ Target User ไม่ใช่แค่พล็อตกราฟสวย"),
        ("การประเมินและวิเคราะห์โมเดล ML:", "เข้าใจเหตุผลว่าทำไม Linear Regression ถึงเหมาะกับข้อมูลชุดนี้ และวิเคราะห์จุด Error จากข้อมูลจริงได้"),
        ("ทักษะการขึ้นระบบจริง (End-to-End):", "ต่อยอดจาก Colab/Notebook ไปสู่ GitHub และเว็บ Interactive Dashboard บน Streamlit Cloud"),
    ], size=11.8, space_after=6)

    add_rect(s11, Inches(7.72), Inches(3.45), Inches(5.06), Inches(1.62), WHITE, BORDER, rounded=True)
    add_rect(s11, Inches(7.72), Inches(3.45), Inches(5.06), Inches(0.08), CORAL)
    add_text(s11, Inches(7.96), Inches(3.62), Inches(4.6), Inches(0.32), "ข้อจำกัดที่ควรทราบ", size=13.5, color=CORAL, bold=True)
    add_bullets(s11, Inches(7.94), Inches(3.96), Inches(4.65), Inches(1.05), [
        "ข้อมูล Leaderboard มีค่าขาดหาย (เช่น multilingual 62%) และมี 50 โมเดล",
        "ผล Regression เป็นค่าประมาณเชิงสถิติ ควรทดสอบกับ Workload จริง",
    ], size=11, space_after=4)

    add_rect(s11, Inches(7.72), Inches(5.22), Inches(5.06), Inches(1.55), NAVY, rounded=True)
    add_text(s11, Inches(7.92), Inches(5.36), Inches(4.66), Inches(0.45), "ขอบคุณอาจารย์และผู้รับชมครับ", size=20, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_text(s11, Inches(7.92), Inches(5.86), Inches(4.66), Inches(0.75), f"{STUDENT_NAME} ({STUDENT_ID})\nแหล่งอ้างอิง: https://benchlm.ai/#full-rankings", size=10.8, color=RGBColor(0xCB, 0xD5, 0xE1), align=PP_ALIGN.CENTER)

    prs.save(output_path)
    print(f"Saved {output_path} ({len(prs.slides)} slides)")


# =========================================================
# BUILD A3 POSTER HTML (297mm x 420mm strictly 1 page)
# =========================================================
def build_poster_html(output_path="poster_a3.html"):
    html = f"""<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<title>AI Benchmark Analysis &amp; Prediction - Poster A3</title>
<style>
  @page {{
    size: 297mm 420mm;
    margin: 0;
  }}
  * {{
    box-sizing: border-box;
  }}
  html, body {{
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
  }}
  .page {{
    width: 297mm;
    height: 420mm;
    display: flex;
    flex-direction: column;
    padding: 8.5mm 10mm 7.5mm 10mm;
    gap: 5mm;
    background: #F8FAFC;
  }}
  .header {{
    background: linear-gradient(125deg, #0F172A 0%, #1E3A8A 65%, #0D9488 100%);
    color: #FFFFFF;
    border-radius: 5mm;
    padding: 7.5mm 9.5mm 6.5mm 9.5mm;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 7mm;
    flex-shrink: 0;
  }}
  .badge {{
    display: inline-block;
    background: rgba(255,255,255,0.16);
    border: 0.35mm solid rgba(255,255,255,0.35);
    padding: 1.2mm 3.4mm;
    border-radius: 99px;
    font-size: 9pt;
    font-weight: 700;
    letter-spacing: 0.4px;
    margin-bottom: 2.2mm;
  }}
  .header h1 {{
    margin: 0 0 1.8mm 0;
    font-size: 26pt;
    line-height: 1.14;
    font-weight: 800;
  }}
  .header .sub {{
    margin: 0;
    font-size: 11.6pt;
    color: #E2E8F0;
    line-height: 1.38;
  }}
  .meta-box {{
    background: rgba(15,23,42,0.52);
    border: 0.35mm solid rgba(255,255,255,0.24);
    border-radius: 3.5mm;
    padding: 3.6mm 4.6mm;
    min-width: 89mm;
    font-size: 8.9pt;
    line-height: 1.52;
    color: #F1F5F9;
  }}
  .meta-box strong {{
    color: #93C5FD;
  }}
  .kpi-row {{
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 4.5mm;
    flex-shrink: 0;
  }}
  .kpi {{
    background: #FFFFFF;
    border: 0.35mm solid #CBD5E1;
    border-top: 1.4mm solid #2563EB;
    border-radius: 3.5mm;
    padding: 3.8mm 4.2mm;
  }}
  .kpi.teal {{ border-top-color: #0D9488; }}
  .kpi.coral {{ border-top-color: #EA580C; }}
  .kpi.navy {{ border-top-color: #0F172A; }}
  .kpi .lbl {{
    font-size: 8.8pt;
    color: #64748B;
    font-weight: 600;
    margin-bottom: 1mm;
  }}
  .kpi .val {{
    font-size: 17.5pt;
    font-weight: 800;
    color: #0F172A;
    line-height: 1.15;
  }}
  .kpi .desc {{
    font-size: 8.3pt;
    color: #334155;
    margin-top: 1mm;
    line-height: 1.3;
  }}
  .chart-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    grid-template-rows: 111mm 111mm;
    gap: 4.8mm;
    height: 226.8mm;
    flex-shrink: 0;
  }}
  .card {{
    background: #FFFFFF;
    border: 0.35mm solid #CBD5E1;
    border-radius: 4mm;
    padding: 3.6mm 4mm;
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }}
  .card-title {{
    font-size: 10.8pt;
    font-weight: 800;
    color: #0F172A;
    margin: 0 0 1.4mm 0;
    padding-bottom: 1.2mm;
    border-bottom: 0.35mm solid #E2E8F0;
    display: flex;
    align-items: center;
    gap: 2mm;
  }}
  .dot {{
    width: 3.2mm;
    height: 3.2mm;
    border-radius: 50%;
    display: inline-block;
    flex-shrink: 0;
  }}
  .img-wrap {{
    flex: 1 1 auto;
    display: flex;
    align-items: center;
    justify-content: center;
    min-height: 0;
    overflow: hidden;
    padding: 0.8mm 0;
  }}
  .img-wrap img {{
    max-width: 100%;
    max-height: 100%;
    width: auto;
    height: auto;
    object-fit: contain;
    display: block;
  }}
  .caption {{
    margin: 1.4mm 0 0 0;
    padding: 1.6mm 2.6mm;
    background: #F1F5F9;
    border-radius: 2mm;
    font-size: 8.4pt;
    color: #334155;
    line-height: 1.35;
  }}
  .bottom-row {{
    display: grid;
    grid-template-columns: 1.05fr 1.18fr 0.92fr;
    gap: 4.5mm;
    flex-shrink: 0;
    height: 82mm;
  }}
  .bottom-card {{
    background: #FFFFFF;
    border: 0.35mm solid #CBD5E1;
    border-top: 1.4mm solid #0F172A;
    border-radius: 4mm;
    padding: 3.8mm 4.2mm;
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }}
  .bottom-card.blue {{ border-top-color: #2563EB; }}
  .bottom-card.teal {{ border-top-color: #0D9488; }}
  .bottom-card.coral {{ border-top-color: #EA580C; }}
  .bottom-card h3 {{
    margin: 0 0 2.2mm 0;
    font-size: 10.8pt;
    color: #0F172A;
    font-weight: 800;
  }}
  .insight-list {{
    margin: 0;
    padding: 0;
    list-style: none;
    display: flex;
    flex-direction: column;
    gap: 2.1mm;
    font-size: 8.3pt;
    line-height: 1.36;
    color: #334155;
  }}
  .insight-list li {{
    background: #F8FAFC;
    border-left: 1.1mm solid #2563EB;
    padding: 1.7mm 2.4mm;
    border-radius: 1.5mm;
  }}
  .insight-list li.teal {{ border-left-color: #0D9488; }}
  .insight-list li.coral {{ border-left-color: #EA580C; }}
  .insight-list strong {{ color: #0F172A; }}
  .ml-spec {{
    background: #EFF6FF;
    border: 0.3mm solid #BFDBFE;
    border-radius: 2mm;
    padding: 1.5mm 2.4mm;
    font-size: 7.8pt;
    color: #1E3A8A;
    margin-bottom: 2mm;
    line-height: 1.35;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 7.9pt;
    margin-bottom: 2.2mm;
  }}
  th {{
    background: #0F172A;
    color: #FFFFFF;
    padding: 1.4mm 1.6mm;
    text-align: center;
    font-weight: 700;
  }}
  th:first-child, td:first-child {{ text-align: left; }}
  td {{
    padding: 1.3mm 1.6mm;
    border-bottom: 0.25mm solid #E2E8F0;
    text-align: center;
    color: #334155;
  }}
  tr.best td {{
    background: #EFF6FF;
    color: #0F172A;
    font-weight: 700;
  }}
  .rec-mini {{
    background: #F0FDFA;
    border: 0.3mm solid #99F6E4;
    border-radius: 2.2mm;
    padding: 2mm 2.6mm;
    font-size: 7.9pt;
    line-height: 1.4;
    color: #134E4A;
  }}
  .rec-mini strong {{ color: #0F172A; }}
  .qr-area {{
    border: 0.45mm dashed #94A3B8;
    background: #F8FAFC;
    border-radius: 2.5mm;
    height: 26mm;
    display: flex;
    align-items: center;
    justify-content: center;
    text-align: center;
    font-size: 8pt;
    color: #64748B;
    font-weight: 600;
    padding: 2mm;
    margin-bottom: 2mm;
  }}
  .links {{
    font-size: 7.6pt;
    color: #334155;
    line-height: 1.42;
    word-break: break-all;
  }}
  .links strong {{ color: #0F172A; }}
  .learn-note {{
    margin-top: auto;
    background: #FFF7ED;
    border-left: 1mm solid #EA580C;
    padding: 1.8mm 2.3mm;
    font-size: 7.4pt;
    line-height: 1.36;
    color: #7C2D12;
    border-radius: 1.2mm;
  }}
  .footer {{
    text-align: center;
    font-size: 7.9pt;
    color: #64748B;
    flex-shrink: 0;
  }}
</style>
</head>
<body>
<div class="page">

  <!-- HEADER -->
  <div class="header">
    <div>
      <div class="badge">DATA VISUALIZATION MINI PROJECT &bull; A3 SUMMARY POSTER</div>
      <h1>AI Benchmark Analysis &amp; Prediction</h1>
      <p class="sub">วิเคราะห์ความคุ้มค่าระหว่างคะแนนความสามารถและต้นทุน API พร้อมพยากรณ์คะแนนโมเดล AI (LLM) ด้วย Machine Learning (Regression)</p>
    </div>
    <div class="meta-box">
      <div><strong>จัดทำโดย:</strong> {STUDENT_NAME}</div>
      <div><strong>รหัสนักศึกษา:</strong> {STUDENT_ID}</div>
      <div><strong>Target User:</strong> นักพัฒนา / ทีมวิศวกร / องค์กร</div>
      <div><strong>Dataset:</strong> BenchLM Full Rankings (benchlm.ai)</div>
    </div>
  </div>

  <!-- KPI ROW -->
  <div class="kpi-row">
    <div class="kpi">
      <div class="lbl">ชุดข้อมูล (BenchLM)</div>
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
      <p class="caption">Top 10 เป็นโมเดล Proprietary จาก OpenAI, Google และ Anthropic ขณะที่ <strong>DeepSeek V4.1 Flash 1214</strong> เป็น Open Weight สูงสุด (78.8)</p>
    </div>

    <div class="card">
      <div class="card-title"><span class="dot" style="background:#EA580C;"></span>2) ความคุ้มค่า: overallScore vs ราคาเฉลี่ย &amp; Pareto Frontier</div>
      <div class="img-wrap"><img src="chart_scatter_value.png" alt="Performance vs Price"></div>
      <p class="caption">ใช้สเกล symlog เห็นครบ $0–$105 &bull; เส้นประสีส้มแสดงโมเดลคุ้มค่า 8 ตัว เช่น <strong>DeepSeek ($0.75)</strong>, <strong>Gemini Helium ($4.50)</strong>, <strong>Gemini 4 Neon ($9.00)</strong></p>
    </div>

    <div class="card">
      <div class="card-title"><span class="dot" style="background:#0D9488;"></span>3) Correlation Heatmap (-1 ถึง +1) คัดเลือกตัวแปร x</div>
      <div class="img-wrap"><img src="chart_correlation_heatmap.png" alt="Correlation Heatmap"></div>
      <p class="caption">คะแนนย่อยสัมพันธ์กับ overallScore สูงมาก (<strong>instructionFollowing 0.98</strong>, <strong>math 0.98</strong>, <strong>agentic 0.97</strong>) ส่วนราคาแทบเป็นศูนย์ (<strong>0.06 / -0.00</strong>)</p>
    </div>

    <div class="card">
      <div class="card-title"><span class="dot" style="background:#0F172A;"></span>4) Actual vs Predicted เทียบ 3 โมเดล (Test Set 20%)</div>
      <div class="img-wrap"><img src="chart_actual_vs_predicted.png" alt="Actual vs Predicted"></div>
      <p class="caption"><strong>Linear Regression</strong> แม่นที่สุดเกาะเส้นจริงได้ดี &bull; จุดคลาดเคลื่อนสูงสุดคือ <strong>GPT-5.2 Pro (5.97)</strong> เพราะเป็นแถว estimated ขาดคะแนนย่อย 7/8 ด้าน</p>
    </div>
  </div>

  <!-- BOTTOM 3-COLUMN SUMMARY -->
  <div class="bottom-row">
    <div class="bottom-card blue">
      <h3>3 Key Insights &amp; การออกแบบธีมสี</h3>
      <ul class="insight-list">
        <li><strong>1. จ่ายแพงไม่เท่ากับฉลาด:</strong> สหสัมพันธ์ราคากับคะแนน = <strong>0.004</strong> รุ่นแพงสุด ($94.5–$105) ได้เพียง 63.7–70.3</li>
        <li class="teal"><strong>2. Proprietary vs Open Weight:</strong> โมเดลปิดเฉลี่ยสูงกว่า (<strong>75.38 vs 68.11</strong>) แต่ราคาเฉลี่ยแพงกว่าเกือบ 9 เท่า (<strong>$18.00 vs $2.10</strong>)</li>
        <li class="coral"><strong>3. Sweet Spot คุ้มค่า:</strong> <strong>Gemini 4 Neon</strong> ($9.00, 92.6) ได้ระดับ Top 3 ในราคาถูกกว่าอันดับ 1 ($24) กว่า 62%</li>
        <li><strong>ธีมสีสื่อความหมาย:</strong> น้ำเงิน=Proprietary, เขียว=Open Weight, ส้ม=Pareto, ขาว-เทา=พื้นหลังสะอาดตา</li>
      </ul>
    </div>

    <div class="bottom-card teal">
      <h3>Model ML (Regression) &amp; คำแนะนำผู้ใช้งาน</h3>
      <div class="ml-spec">
        <strong>y:</strong> overallScore &bull; <strong>x (10 ตัว):</strong> 8 คะแนนย่อย + 2 ราคา (คัดจาก Heatmap, กัน Data Leakage) &bull; <strong>เกณฑ์หลัก:</strong> RMSE
      </div>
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
        <strong>เลือกโมเดลตามงบ:</strong> ประหยัด <strong>DeepSeek V4.1 Flash</strong> ($0.75, 78.8) &bull; สมดุล <strong>Gemini Helium</strong> ($4.50) / <strong>Neon</strong> ($9.00) &bull; สูงสุด <strong>GPT-6.3 Astra</strong> ($24.00)
      </div>
    </div>

    <div class="bottom-card coral">
      <h3>Interactive Dashboard &amp; สิ่งที่ได้รับ</h3>
      <div class="qr-area">[วาง QR Code ของ<br>Streamlit Cloud ที่นี่<br>หลัง Deploy เสร็จ]</div>
      <div class="links">
        <strong>Streamlit:</strong> [วางลิงก์ .streamlit.app]<br>
        <strong>GitHub:</strong> github.com/siriwat-kum-cmyk/Ai-benchmask
      </div>
      <div class="learn-note">
        <strong>สิ่งที่ได้เรียนรู้:</strong> การเตรียมข้อมูลกัน Data Leakage, ออกแบบ Data Viz + ธีมสีที่เชื่อมโยงผู้ใช้, เทียบโมเดล Regression และนำ .pkl ขึ้นเว็บ Streamlit ใช้งานจริง
      </div>
    </div>
  </div>

  <div class="footer">Data Visualization Mini Project &bull; {STUDENT_NAME} ({STUDENT_ID}) &bull; Source: https://benchlm.ai/#full-rankings</div>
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
