"""Part 00 — Shared Deck Intro: Full-Bleed Keynote Cover & 3-Layer Zero Trust Architecture Stack."""

import re
from typing import Sequence

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from core.animations import SlideAnimator
from core.layouts import L01_cover
from core.theme import (
    COLORS,
    FONT_BODY,
    FONT_DISPLAY,
    FONT_TITLE,
    MARGIN_X,
    _set_fill_alpha,
    _set_line_alpha,
    add_accent_strip,
    add_arrow_connector,
    add_blank_slide,
    add_footer,
    add_frosted_card,
    add_textbox,
    rgb,
)

_EN_SPAN_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\.\-/%&, ]*[A-Za-z0-9%]|[A-Za-z0-9%]")


def _set_rtl_notes(slide, lines: Sequence[str]) -> None:
    """Write native RTL Egyptian Arabic speaker notes with isolated LTR English runs."""
    for raw in lines:
        if "\u0627\u064b" in raw:
            raise ValueError(f"Invalid Arabic Tanween Fath on Alef in notes: {raw}")

    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.clear()
    tf.word_wrap = True

    for idx, raw_line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        p.space_after = Pt(8)
        pPr = p._p.get_or_add_pPr()
        pPr.set("rtl", "1")
        pPr.set("algn", "r")

        line = "\u200f• " + raw_line.strip()
        pos = 0
        for m in _EN_SPAN_RE.finditer(line):
            if m.start() > pos:
                r_ar = p.add_run()
                r_ar.text = line[pos:m.start()]
                r_ar.font.size = Pt(16)
                r_ar._r.get_or_add_rPr().set("lang", "ar-EG")

            en_chunk = m.group(0)
            r_en = p.add_run()
            r_en.text = f"\u200e{en_chunk}\u200e\u200f"
            r_en.font.size = Pt(16)
            r_en._r.get_or_add_rPr().set("lang", "en-US")
            pos = m.end()

        if pos < len(line):
            r_tail = p.add_run()
            r_tail.text = line[pos:]
            r_tail.font.size = Pt(16)
            r_tail._r.get_or_add_rPr().set("lang", "ar-EG")


def _add_layer_chip(slide, left: float, top: float, num: str, accent_token: str, name: str):
    chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(0.56), Inches(0.36))
    chip.name = name
    try:
        chip.adjustments[0] = 0.35
    except Exception:
        pass
    _set_fill_alpha(chip, COLORS[accent_token], 100.0, elevated=False, raw_hex=True)
    _set_line_alpha(chip, None, width_pt=0)
    tf = chip.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = num
    r.font.name = FONT_TITLE
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.color.rgb = rgb("PURE_WHITE")
    return chip


def build_part_00(prs) -> list:
    slides = []

    # Slide 1: True Full-Bleed Split Keynote Cover (L01)
    s1, _ = L01_cover(
        prs,
        title="Zero Trust Architecture\nfor University Campus Networks",
        subtitle="Eliminating implicit perimeter trust across open, heterogeneous academic environments",
        top_label="Computer Networks  ·  Team Research Presentation",
        badge_text="9-Pillar Campus Zero Trust",
        transition="fade",
    )
    _set_rtl_notes(
        s1,
        [
            "السلام عليكم، موضوعنا النهارده هو: Zero Trust Architecture for University Campus Networks.",
            "تخيلوا شبكة جامعة: آلاف أجهزة الطلبة الشخصية (BYOD)، دكاترة وباحثين، ضيوف، ومعامل مشتركة على شبكة واحدة مفتوحة. زمان كنا بنعتمد على Outer Firewall واحد واللي جوه نثق فيه تلقائيًا (Implicit Perimeter Trust) — والافتراض ده انهار تمامًا.",
            "النهارده هنقدم معمارية متكاملة مبنية على معيار NIST SP 800-207 بتلغي الثقة المبنية على مكان الجهاز، وبتتحقق من كل Session بشكل صريح ومستمر من أول الـ Identity لحد حماية الـ University Data نفسها.",
        ],
    )
    slides.append(s1)

    # Slide 2: 3-Layer Zero Trust Campus Architectural Stack & Team Map
    s2 = add_blank_slide(prs, bg="diagonal")
    h1 = add_textbox(
        s2,
        left=MARGIN_X,
        top=0.72,
        width=20.0 - 2 * MARGIN_X,
        height=0.86,
        text="Campus Zero Trust Architecture & Team Map",
        font_name=FONT_DISPLAY,
        font_size=46.0,
        color="WHITE",
        bold=True,
        align=PP_ALIGN.LEFT,
        name="RoadmapTitle",
    )
    sub = add_textbox(
        s2,
        left=MARGIN_X,
        top=1.56,
        width=17.0,
        height=0.46,
        text="Three interconnected architectural layers uniting nine specialized pillars from threat modeling to classified data protection.",
        font_name=FONT_BODY,
        font_size=19.5,
        color="ICE_MIST",
        align=PP_ALIGN.LEFT,
        name="RoadmapSubtitle",
    )

    layers = [
        (
            "LAYER 01",
            "Foundation &\nIdentity",
            "VERIFIED_MINT",
            [
                ("01", "Threat Model & Boundaries", "Ahmed Hassan Mohamed Mostafa"),
                ("02", "Identity & Authentication", "Omar Abdelsalam Abdelfattah"),
                ("03", "Device Security Posture", "Omar Mounir Mohamed Arafa"),
            ],
        ),
        (
            "LAYER 02",
            "Policy &\nNetwork Fabric",
            "DARK_TEAL",
            [
                ("04", "Authorization Policies", "Omar Ahmed Abdelaziz Mashhour"),
                ("05", "Network Segmentation", "Ali Mohamed Ali Abdallah Omara"),
                ("06", "Remote Resource Access", "Amr Abdelazeem Saeed Mohamed"),
            ],
        ),
        (
            "LAYER 03",
            "Telemetry,\nOps & Data",
            "GOLD_ACCENT",
            [
                ("07", "Monitoring & Response", "Omar Mohamed Fawzy Fahmy"),
                ("08", "Adoption & Evaluation", "Amr Khaled Husseini Mohamed"),
                ("09", "Data Security & Classification", "Mahmoud Mohamed Ragab"),
            ],
        ),
    ]

    band_w = 20.0 - 2 * MARGIN_X  # 17.76"
    band_h = 2.40
    band_gap = 0.24
    start_y = 2.24

    label_col_w = 2.55
    cards_x0 = MARGIN_X + label_col_w + 0.25  # 3.92"
    cw = 4.54
    ch = 1.96
    cgap = 0.52

    layer_groups = []
    for l_idx, (l_tag, l_name, accent, members) in enumerate(layers):
        by = start_y + l_idx * (band_h + band_gap)
        # Recessed Porcelain Mist Layer Band
        band = add_frosted_card(
            s2,
            left=MARGIN_X,
            top=by,
            width=band_w,
            height=band_h,
            fill_color="DEEP_PINE",
            radius=0.05,
            name=f"LayerBand_{l_idx+1}",
        )
        rail = add_accent_strip(
            s2,
            left=MARGIN_X + 0.16,
            top=by + 0.26,
            width=0.09,
            height=band_h - 0.52,
            color=accent,
            rounded=True,
            name=f"LayerRail_{l_idx+1}",
        )
        l_tb = add_textbox(
            s2,
            left=MARGIN_X + 0.42,
            top=by + 0.34,
            width=label_col_w - 0.30,
            height=band_h - 0.68,
            text=l_tag,
            font_name=FONT_TITLE,
            font_size=12.5,
            color=accent,
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            name=f"LayerTitle_{l_idx+1}",
        )
        p_ln = l_tb.text_frame.add_paragraph()
        p_ln.space_before = Pt(6)
        p_ln.line_spacing = 1.12
        r_ln = p_ln.add_run()
        r_ln.text = l_name
        r_ln.font.name = FONT_DISPLAY
        r_ln.font.size = Pt(21.0)
        r_ln.font.bold = True
        r_ln.font.color.rgb = rgb("WHITE")

        cy = by + (band_h - ch) / 2.0
        row_elems = [band, rail, l_tb]
        for c_idx, (num, topic, owner) in enumerate(members):
            cx = cards_x0 + c_idx * (cw + cgap)
            card = add_frosted_card(
                s2,
                left=cx,
                top=cy,
                width=cw,
                height=ch,
                fill_color="WHITE",
                radius=0.055,
                name=f"RoadmapCard_{num}",
            )
            chip = _add_layer_chip(s2, cx + 0.26, cy + 0.24, num, accent, name=f"RoadmapChip_{num}")

            tf = card.text_frame
            tf.vertical_anchor = MSO_ANCHOR.TOP
            tf.margin_left = Inches(0.26)
            tf.margin_right = Inches(0.24)
            tf.margin_top = Inches(0.72)

            p1 = tf.paragraphs[0]
            p1.alignment = PP_ALIGN.LEFT
            p1.space_after = Pt(5)
            p1.line_spacing = 1.10
            r1 = p1.add_run()
            r1.text = topic
            r1.font.name = FONT_TITLE
            r1.font.size = Pt(21.0)
            r1.font.bold = True
            r1.font.color.rgb = rgb("WHITE")

            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.LEFT
            r2 = p2.add_run()
            r2.text = owner
            r2.font.name = FONT_BODY
            r2.font.size = Pt(16.5)
            r2.font.color.rgb = rgb("ICE_MIST")

            row_elems.extend([card, chip])
            if c_idx < 2:
                arr = add_arrow_connector(
                    s2,
                    x1=cx + cw + 0.08,
                    y1=cy + ch / 2.0,
                    x2=cx + cw + cgap - 0.08,
                    y2=cy + ch / 2.0,
                    color=accent,
                    width_pt=1.8,
                    name=f"LayerArr_{num}",
                )
                row_elems.append(arr)

        layer_groups.append(row_elems)

    add_footer(s2, "Overview  ·  9-Pillar Architectural Stack")

    anim = SlideAnimator(s2, transition="fade")
    anim.fade_in(h1, trigger="on_load", duration_ms=340)
    anim.fade_in(sub, trigger="with_previous", duration_ms=320, delay_ms=60)
    for l_idx, elems in enumerate(layer_groups):
        trig = "after_previous" if l_idx == 0 else "with_previous"
        base_d = 0 if l_idx == 0 else l_idx * 160
        for e_idx, el in enumerate(elems):
            if e_idx == 0:
                anim.fly_in(el, direction="bottom", trigger=trig, duration_ms=320, delay_ms=base_d)
            else:
                anim.fade_in(el, trigger="with_previous", duration_ms=260, delay_ms=base_d + 40)
    anim.apply()
    _set_rtl_notes(
        s2,
        [
            "عشان البرزنتيشن تكون مترابطة زي System واحد مش أجزاء منفصلة، رتبنا الـ 9 Pillars بتوعنا في 3 Architectural Layers بيكمّلوا بعض:",
            "أول Layer هي Foundation & Identity: هنبدأ بـ Threat Model & Boundaries عشان نفهم ليه الـ Perimeter القديم فشل، وبعدها Identity & Authentication (مين الشخص؟)، وبعدها Device Security Posture (هل جهازه سليم؟).",
            "تاني Layer هي Policy & Network Fabric: بناخد الهوية وحالة الجهاز ندخلهم على Authorization Policies، ونعزل الشبكة داخليًا بـ Network Segmentation، ونأمّن اللي داخل من بره الجامعة بـ Remote Resource Access (ZTNA).",
            "تالت Layer هي Telemetry, Ops & Data: بنراقب كل الجلسات لحظيًا بـ Monitoring & Response، ونشوف خطة التطبيق التدريجي والـ KPIs في Adoption & Evaluation، ونختم بالهدف الأساسي لكل ده وهو Data Security & Classification.",
        ],
    )
    slides.append(s2)

    return slides
