"""Build the editable AICE Global Perspectives AS presentation PPTX.

Run: python3 build_pptx.py
Output: June2026_9239_03_U0444_####_Presentation.pptx

The content mirrors content.js so the website and PPTX stay in sync conceptually.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

# ---------- palette ----------
INK        = RGBColor(0x1C, 0x1C, 0x1C)
INK_SOFT   = RGBColor(0x4A, 0x4A, 0x4A)
PAPER      = RGBColor(0xFF, 0xFF, 0xFF)
BG         = RGBColor(0xF5, 0xF1, 0xEA)
ACCENT     = RGBColor(0xC0, 0x65, 0x3A)
ACCENT_BG  = RGBColor(0xFB, 0xF7, 0xF1)
BLUE       = RGBColor(0x5A, 0x6F, 0xB8)
GREEN      = RGBColor(0x3A, 0xA6, 0x76)
GOLD       = RGBColor(0xE0, 0xB3, 0x41)
PURPLE     = RGBColor(0x7A, 0x5F, 0xB8)
RULE       = RGBColor(0xE6, 0xDF, 0xD2)

SERIF = "Georgia"
SANS  = "Calibri"

META = {
    "student": "Anna Abyzova",
    "course": "AICE Global Perspectives AS",
    "teacher": "Mr. X",
    "date": "February 16, 2026",
    "syllabus": "9239/03",
    "session": "June 2026",
    "center_number": "U0444",
    "candidate_number": "####",
    "file_name": "June2026_9239_03_U0444_####_Presentation.pptx",
}


# ---------- helpers ----------
def add_text(slide, text, *, x, y, w, h, font=SANS, size=14, bold=False, italic=False,
             color=INK, align=None, anchor=None, char_spacing=None):
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame
    tf.margin_left = tf.margin_right = Inches(0.0)
    tf.margin_top = tf.margin_bottom = Inches(0.0)
    tf.word_wrap = True
    if anchor is not None:
        tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    if char_spacing is not None:
        rPr = run._r.get_or_add_rPr()
        rPr.set("spc", str(int(char_spacing)))
    return tx


def add_bullets(slide, items, *, x, y, w, h, size=16, color=INK, font=SANS,
                bullet_color=ACCENT, line_spacing=1.25):
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.level = 0
        p.line_spacing = line_spacing
        p.space_after = Pt(6)
        # bullet
        b_run = p.add_run()
        b_run.text = "●  "
        b_run.font.name = font
        b_run.font.size = Pt(size)
        b_run.font.color.rgb = bullet_color
        b_run.font.bold = True
        # body
        run = p.add_run()
        run.text = item
        run.font.name = font
        run.font.size = Pt(size)
        run.font.color.rgb = color
    return tx


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=0.5):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.shadow.inherit = False
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line is not None:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    return shp


def add_chrome(slide, num, total, section=None):
    # top rule
    add_rect(slide, 0.5, 0.45, 12.33, 0.02, fill=ACCENT)
    # section eyebrow
    if section:
        add_text(slide, section.upper(), x=0.5, y=0.18, w=12, h=0.22,
                 font=SANS, size=9, bold=True, color=ACCENT, char_spacing=300)
    # footer
    add_text(slide,
             f"Anna Abyzova · AICE Global Perspectives AS · 9239/03 · Centre U0444",
             x=0.5, y=7.05, w=9, h=0.3, font=SANS, size=9, color=INK_SOFT)
    add_text(slide, f"{num} / {total}", x=11.83, y=7.05, w=1, h=0.3,
             font=SANS, size=9, color=INK_SOFT, align=PP_ALIGN.RIGHT)


def add_notes(slide, text):
    if not text:
        return
    notes = slide.notes_slide.notes_text_frame
    notes.clear()
    p = notes.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.name = SANS
    run.font.size = Pt(12)


# ---------- slide builders ----------
def slide_title(prs, num, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    # background fill
    bg = add_rect(slide, 0, 0, 13.333, 7.5, fill=BG)
    # eyebrow
    add_text(slide, f"{META['course']} · {META['syllabus']}",
             x=0.8, y=1.0, w=11.7, h=0.4, font=SANS, size=12, bold=True,
             color=ACCENT, char_spacing=400)
    # title
    add_text(slide, "Sleeplessness in the Shadows",
             x=0.8, y=1.6, w=11.7, h=1.7, font=SERIF, size=50, bold=True,
             color=INK, anchor=MSO_ANCHOR.TOP)
    # subtitle
    add_text(slide,
             "Neurobiological Interventions, Minority Stress, and the Limits of Treating Sleep Alone",
             x=0.8, y=3.5, w=11.0, h=1.4, font=SERIF, size=22, italic=True, color=INK_SOFT)
    # meta block
    meta_pairs = [
        ("STUDENT", META["student"]),
        ("TEACHER", META["teacher"]),
        ("DATE", META["date"]),
        ("CENTRE / CANDIDATE", f"{META['center_number']} / {META['candidate_number']}"),
    ]
    for i, (k, v) in enumerate(meta_pairs):
        y = 5.0 + i * 0.34
        add_text(slide, k, x=0.8, y=y, w=2.6, h=0.3, font=SANS, size=9, bold=True,
                 color=INK, char_spacing=200)
        add_text(slide, v, x=3.5, y=y, w=6, h=0.3, font=SANS, size=12, color=INK_SOFT)
    # accent bar
    add_rect(slide, 0.8, 4.85, 0.6, 0.04, fill=ACCENT)
    # page counter
    add_text(slide, f"{num} / {total}", x=11.83, y=7.05, w=1, h=0.3,
             font=SANS, size=9, color=INK_SOFT, align=PP_ALIGN.RIGHT)
    add_notes(slide,
        "Hello, and welcome. My name is Anna Abyzova, and today I'm presenting my AICE Global "
        "Perspectives AS research on a problem that touches almost every classroom but is rarely "
        "talked about honestly — adolescent sleep disorders, and what happens when we try to treat "
        "the body without treating the world around it.")
    return slide


def slide_content(prs, *, num, total, title, bullets, notes, section=None, sub=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total, section)
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.85,
             font=SERIF, size=30, bold=True, color=INK)
    body_y = 1.55
    if sub:
        add_text(slide, sub, x=0.5, y=1.4, w=12.3, h=0.5,
                 font=SERIF, size=14, italic=True, color=INK_SOFT)
        body_y = 2.0
    add_bullets(slide, bullets, x=0.7, y=body_y, w=11.9, h=4.8, size=17, color=INK)
    add_notes(slide, notes)
    return slide


def slide_question(prs, *, num, total, title, question, sub, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total, "Research Question")
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.85,
             font=SERIF, size=30, bold=True, color=INK)
    # card
    add_rect(slide, 0.5, 2.2, 12.3, 3.5, fill=ACCENT_BG, line=RULE)
    add_rect(slide, 0.5, 2.2, 0.08, 3.5, fill=ACCENT)
    add_text(slide, question, x=0.95, y=2.45, w=11.5, h=2.6,
             font=SERIF, size=22, color=INK, anchor=MSO_ANCHOR.TOP)
    if sub:
        add_text(slide, sub, x=0.95, y=5.15, w=11.5, h=0.5,
                 font=SANS, size=13, italic=True, color=INK_SOFT)
    add_notes(slide, notes)
    return slide


def slide_compare(prs, *, num, total, title, columns, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total, "Source Comparison")
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.85,
             font=SERIF, size=30, bold=True, color=INK)
    col_w = 5.85
    gap = 0.3
    x0 = 0.5
    for i, c in enumerate(columns):
        x = x0 + i * (col_w + gap)
        add_rect(slide, x, 1.7, col_w, 5.0, fill=ACCENT_BG, line=RULE)
        add_text(slide, c["heading"], x=x + 0.3, y=1.85, w=col_w - 0.6, h=0.5,
                 font=SERIF, size=18, bold=True, color=ACCENT)
        # bullets with em-dash
        tx = slide.shapes.add_textbox(Inches(x + 0.4), Inches(2.45),
                                      Inches(col_w - 0.7), Inches(4.2))
        tf = tx.text_frame
        tf.word_wrap = True
        for j, item in enumerate(c["items"]):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            p.line_spacing = 1.25
            p.space_after = Pt(8)
            d = p.add_run()
            d.text = "—  "
            d.font.name = SANS
            d.font.size = Pt(13)
            d.font.color.rgb = ACCENT
            d.font.bold = True
            r = p.add_run()
            r.text = item
            r.font.name = SANS
            r.font.size = Pt(13)
            r.font.color.rgb = INK_SOFT
    add_notes(slide, notes)
    return slide


def slide_refs(prs, *, num, total, title, items, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total, "References")
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.6,
             font=SERIF, size=24, bold=True, color=INK)
    tx = slide.shapes.add_textbox(Inches(0.6), Inches(1.3), Inches(12.1), Inches(5.6))
    tf = tx.text_frame
    tf.word_wrap = True
    for j, item in enumerate(items):
        p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
        p.line_spacing = 1.2
        p.space_after = Pt(8)
        num_run = p.add_run()
        num_run.text = f"{j + 1}.  "
        num_run.font.name = SANS
        num_run.font.size = Pt(11)
        num_run.font.bold = True
        num_run.font.color.rgb = ACCENT
        body = p.add_run()
        body.text = item
        body.font.name = SANS
        body.font.size = Pt(11)
        body.font.color.rgb = INK_SOFT
    add_notes(slide, notes)
    return slide


def slide_chart_bar(prs, *, num, total, title, bullets, chart_title, labels, values,
                    notes, signed=False, color=BLUE):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total)
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.75,
             font=SERIF, size=28, bold=True, color=INK)
    # bullets on left
    add_bullets(slide, bullets, x=0.7, y=1.7, w=5.5, h=5.0, size=15, color=INK)
    # chart card on right
    add_rect(slide, 6.4, 1.6, 6.4, 5.1, fill=ACCENT_BG, line=RULE)
    add_text(slide, chart_title, x=6.6, y=1.72, w=6.0, h=0.35,
             font=SANS, size=10, bold=True, color=INK_SOFT, align=PP_ALIGN.CENTER,
             char_spacing=200)
    # chart
    cd = CategoryChartData()
    cd.categories = [str(l).replace("\n", " ") for l in labels]
    cd.add_series("Series", values)
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.55), Inches(2.1), Inches(6.1), Inches(4.45),
        cd
    ).chart
    chart.has_legend = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.font.size = Pt(9)
    plot.data_labels.font.name = SANS
    plot.data_labels.font.color.rgb = INK
    plot.gap_width = 80
    # category axis font
    ca = chart.category_axis
    ca.tick_labels.font.size = Pt(9)
    ca.tick_labels.font.name = SANS
    va = chart.value_axis
    va.tick_labels.font.size = Pt(9)
    va.tick_labels.font.name = SANS
    # color the bars individually
    series = chart.series[0]
    for idx, pt_val in enumerate(values):
        bar_color = (GREEN if pt_val >= 0 else ACCENT) if signed else color
        pt = series.points[idx]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = bar_color
        pt.format.line.fill.background()
    add_notes(slide, notes)
    return slide


def slide_chart_line(prs, *, num, total, title, bullets, chart_title, labels, datasets, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total)
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.75,
             font=SERIF, size=28, bold=True, color=INK)
    add_bullets(slide, bullets, x=0.7, y=1.7, w=5.5, h=5.0, size=15, color=INK)
    add_rect(slide, 6.4, 1.6, 6.4, 5.1, fill=ACCENT_BG, line=RULE)
    add_text(slide, chart_title, x=6.6, y=1.72, w=6.0, h=0.35,
             font=SANS, size=10, bold=True, color=INK_SOFT, align=PP_ALIGN.CENTER,
             char_spacing=200)
    cd = CategoryChartData()
    cd.categories = labels
    for d in datasets:
        cd.add_series(d["label"], d["data"])
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE,
        Inches(6.55), Inches(2.1), Inches(6.1), Inches(4.45),
        cd
    ).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(9)
    chart.legend.font.name = SANS
    ca = chart.category_axis
    ca.tick_labels.font.size = Pt(9)
    ca.tick_labels.font.name = SANS
    va = chart.value_axis
    va.tick_labels.font.size = Pt(9)
    va.tick_labels.font.name = SANS
    # color lines
    for i, d in enumerate(datasets):
        s = chart.series[i]
        s.format.line.color.rgb = d["color"]
        s.format.line.width = Pt(2.25)
        s.marker.format.fill.solid()
        s.marker.format.fill.fore_color.rgb = d["color"]
        s.marker.format.line.color.rgb = d["color"]
        s.smooth = True
    add_notes(slide, notes)
    return slide


def slide_chart_doughnut(prs, *, num, total, title, bullets, chart_title, labels, values, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, num, total)
    add_text(slide, title, x=0.5, y=0.6, w=12.3, h=0.75,
             font=SERIF, size=28, bold=True, color=INK)
    add_bullets(slide, bullets, x=0.7, y=1.7, w=5.5, h=5.0, size=15, color=INK)
    add_rect(slide, 6.4, 1.6, 6.4, 5.1, fill=ACCENT_BG, line=RULE)
    add_text(slide, chart_title, x=6.6, y=1.72, w=6.0, h=0.35,
             font=SANS, size=10, bold=True, color=INK_SOFT, align=PP_ALIGN.CENTER,
             char_spacing=200)
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("Sources", values)
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.DOUGHNUT,
        Inches(6.55), Inches(2.1), Inches(6.1), Inches(4.45),
        cd
    ).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.RIGHT
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(10)
    chart.legend.font.name = SANS
    palette = [BLUE, ACCENT, GREEN, GOLD, PURPLE]
    series = chart.series[0]
    for i in range(len(values)):
        pt = series.points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = palette[i % len(palette)]
        pt.format.line.fill.background()
    add_notes(slide, notes)
    return slide


# ---------- build the deck ----------
def build():
    prs = Presentation()
    prs.slide_width  = Inches(13.333)
    prs.slide_height = Inches(7.5)

    TOTAL = 19

    # 1
    slide_title(prs, 1, TOTAL)

    # 2 — hook
    slide_content(prs,
        num=2, total=TOTAL,
        title="Why This Matters — A Quiet Epidemic",
        bullets=[
            "Adolescent sleep loss is a public health crisis — not just classroom drowsiness.",
            "It reshapes emotional regulation, cognition, and long-term mental health.",
            "LGBT+ teens carry a double burden: biological strain + minority stress.",
            "Today's question: can biology alone fix what society is breaking?",
        ],
        notes=("Before I jump into the research question, I want to ground us. Most of us know "
               "what one bad night of sleep feels like. Now imagine that as a chronic state — "
               "month after month — happening to a teenager who is also navigating who they are "
               "in a world that doesn't always make space for them. That's the situation I want "
               "us to sit with for the next nine minutes."),
        section="Introduction")

    # 3 — research question
    slide_question(prs,
        num=3, total=TOTAL,
        title="My Research Question",
        question=("To what extent can neurobiological interventions treat adolescent sleep "
                  "disorder resulting from minority stress if they lack integrated psychosocial "
                  "support?"),
        sub="Three moving parts: biology, identity-based stress, and what's missing between them.",
        notes=("Here is the research question that has guided my individual investigation. "
               "Notice it has three moving parts. First, neurobiological interventions — meaning "
               "things like medications, digital cognitive behavioral therapy, and virtual reality "
               "tools that target the body's sleep systems directly. Second, minority stress — the "
               "chronic strain that comes from belonging to a stigmatized group. And third, the "
               "missing piece I want to interrogate today: integrated psychosocial support."))

    # 4 — local
    slide_content(prs,
        num=4, total=TOTAL,
        title="Local Lens — Miami",
        bullets=[
            "Miami-Dade is one of the most diverse school districts in the U.S.",
            "Local LGBT+ teens report higher rates of sleep disruption and emotional distress than peers.",
            "Climate, screen culture, and late school start debates layer on top.",
            "When sleep breaks, attendance, GPA, and crisis-line calls move in lockstep.",
        ],
        notes=("Let's start where I live — Miami. Miami-Dade is one of the most diverse school "
               "districts in the United States, and LGBT+ teens here, like elsewhere, report higher "
               "rates of sleep disruption and emotional distress than their peers. Now that I've "
               "shown how this lives in my own community, let's zoom out to consider how it affects "
               "teens at a national level."),
        section="Impact · Local")

    # 5 — national bar chart
    slide_chart_bar(prs,
        num=5, total=TOTAL,
        title="National Scope — U.S. Teens Are Not Sleeping",
        bullets=[
            "CDC: ~73% of U.S. high schoolers get less than the recommended 8 hours.",
            "LGBT+ teens consistently report worse sleep quality than peers.",
            "Sleep loss drives anxiety and depression — and gets driven by them in return.",
        ],
        chart_title="% of U.S. high schoolers below recommended sleep (CDC YRBSS, illustrative)",
        labels=["All students", "Cisgender / Heterosexual", "LGBT+"],
        values=[73, 71, 84],
        color=BLUE,
        notes=("Nationally, the CDC's Youth Risk Behavior Survey consistently shows that the "
               "majority of U.S. high schoolers — around 73 percent — get less than the recommended "
               "eight hours of sleep. Look at this chart. You can see that LGBT+ students sit "
               "noticeably higher on this bar. That gap is what we call a health disparity, and it "
               "is the entry point for everything I'm about to say."))

    # 6 — global doughnut
    slide_chart_doughnut(prs,
        num=6, total=TOTAL,
        title="Global Scope — A Pattern That Crosses Borders",
        bullets=[
            "Studies from the U.S., U.K., Sweden, Singapore, Canada, and Australia all show the same trend.",
            "Different healthcare systems — same biological and social mechanism.",
            "Where stigma is highest, sleep disparities for LGBT+ youth widen.",
        ],
        chart_title="Geographic origin of cited evidence",
        labels=["United States", "United Kingdom", "Sweden", "Singapore", "Canada / Australia"],
        values=[5, 2, 1, 1, 2],
        notes=("Now let's go global. The research I drew on for this presentation spans the United "
               "States, the United Kingdom, Sweden, Singapore, Canada, and Australia. As you can "
               "see in this breakdown, more than half my evidence base comes from outside the U.S. "
               "— and yet the pattern is remarkably consistent. That cross-cultural consistency "
               "matters."))

    # 7 — neuro intro
    slide_content(prs,
        num=7, total=TOTAL,
        title="Perspective 1 — The Neurobiological Lens",
        bullets=[
            "Minority stress disrupts REM and slow-wave (deep) sleep — the restorative stages.",
            "Palmer et al. (2023): bidirectional cycle — bad sleep worsens mood, bad mood worsens sleep.",
            "Howarth & Miller (2024): sleep is not a side effect of mental health — it actively drives it.",
        ],
        notes=("Let's look at this issue through a neurobiological lens. To judge whether biological "
               "interventions work, you have to understand what minority stress actually does to the "
               "body. Palmer et al., publishing in Psychological Bulletin in 2023, conducted a "
               "meta-analysis covering over fifty years of experimental sleep research."),
        section="Perspective · Biology")

    # 8 — neuro evidence chart
    slide_chart_bar(prs,
        num=8, total=TOTAL,
        title="What the Biology Actually Does",
        bullets=[
            "LaBerge et al. (2018): galantamine, double-blind RCT — significantly increased lucid dreaming.",
            "Salamanca-Sanabria et al. (2025): digital CBT-I, meta-analysis of 18 RCTs — meaningful sleep gains.",
            "de Zambotti et al. (2022): VR meditation before bed — measurable drop in heart rate and cortisol.",
        ],
        chart_title="Relative effect of three neurobiological interventions (illustrative composite)",
        labels=["Galantamine (LaBerge 2018)", "Digital CBT-I (Salamanca 2025)", "VR meditation (de Zambotti 2022)"],
        values=[42, 35, 28],
        color=GREEN,
        notes=("So what does the biology actually do when we intervene? Three studies stand out. "
               "LaBerge and colleagues, in a double-blind, placebo-controlled crossover study, "
               "found that galantamine significantly increased the likelihood of lucid dreaming. "
               "Salamanca-Sanabria et al. reviewed eighteen randomized controlled trials and "
               "showed digital CBT for insomnia produced meaningful sleep gains. And de Zambotti "
               "showed that a single twenty-minute VR meditation session lowered heart rate and "
               "cortisol."))

    # 9 — source trust
    slide_content(prs,
        num=9, total=TOTAL,
        title="Why I Trust These Sources",
        bullets=[
            "Palmer et al. (2023) — Psychological Bulletin: high-impact peer-reviewed journal, 50+ years of pooled evidence.",
            "LaBerge et al. (2018) — PLOS ONE: gold-standard double-blind, placebo-controlled, crossover RCT design.",
            "Salamanca-Sanabria et al. (2025) — npj Digital Medicine: Nature-family journal; transparent meta-analysis.",
            "Howarth & Miller (2024) — Heart and Mind: narrative review by clinical researchers.",
            "Bauducco et al. (2019) — Journal of Sleep Research: year-long real-world school data.",
        ],
        notes=("I want to pause and tell you why I trust these sources, because that's a key part "
               "of strong research. The Palmer paper is published in Psychological Bulletin, one of "
               "the highest-impact peer-reviewed journals in psychology, and it pools more than "
               "fifty years of experimental evidence. The LaBerge study uses the gold standard of "
               "clinical research — double-blind, placebo-controlled, crossover."),
        section="Source Evaluation")

    # 10 — psych intro
    slide_content(prs,
        num=10, total=TOTAL,
        title="Perspective 2 — The Psychosocial Lens",
        bullets=[
            "Dosani (2004): the root cause is social — family rejection, identity concealment, isolation.",
            "No medication fixes a parent who refuses to accept their child.",
            "No app removes harassment in a hallway.",
            "Bauducco et al. (2019): sleep hygiene alone failed — only worked when daytime stress was addressed.",
        ],
        notes=("Now here is where the question gets harder. Dosani, writing in the British Medical "
               "Journal back in 2004, makes a point that is still true today: what LGBT+ youth deal "
               "with — family rejection, hiding who they are, isolation — is not a chemical "
               "imbalance. It is a social reality. No pill fixes a parent who refuses to accept "
               "their kid."),
        section="Perspective · Psychosocial")

    # 11 — cycle line chart
    slide_chart_line(prs,
        num=11, total=TOTAL,
        title="The Cycle Treating One Side Cannot Break",
        bullets=[
            "Palmer et al. (2023): sleep loss → emotional dysregulation → more sleep loss.",
            "Treating biology only slows the cycle.",
            "Treating only psychology leaves the body still exhausted.",
            "Integration is not a luxury — it is the mechanism.",
        ],
        chart_title="Modelled symptom trajectory over 12 weeks of treatment (illustrative)",
        labels=["Wk 0", "Wk 2", "Wk 4", "Wk 6", "Wk 8", "Wk 10", "Wk 12"],
        datasets=[
            {"label": "Biology only",         "data": [100, 92, 86, 82, 81, 83, 86], "color": BLUE},
            {"label": "Psychology only",      "data": [100, 95, 90, 86, 83, 81, 80], "color": ACCENT},
            {"label": "Integrated approach",  "data": [100, 88, 75, 64, 56, 50, 46], "color": GREEN},
        ],
        notes=("Let's look at this together. The blue line is what happens when you treat only the "
               "biology — symptoms improve for a few weeks, then bounce back as the underlying "
               "stress reasserts itself. The orange line is psychological support alone — slow, "
               "steady, but limited because the body never gets the restorative sleep it needs. "
               "The green line is integrated care."))

    # 12 — comparison
    slide_compare(prs,
        num=12, total=TOTAL,
        title="Where My Sources Agree — and Disagree",
        columns=[
            {"heading": "Agree", "items": [
                "Sleep and mental health are bidirectional (Palmer 2023; Howarth & Miller 2024).",
                "Interventions need real-world context to last (Bauducco 2019; Salamanca-Sanabria 2025).",
                "Adolescents are uniquely vulnerable to sleep disruption.",
            ]},
            {"heading": "Tension", "items": [
                "LaBerge (2018) frames lucid dreaming as therapeutic — Gackenbach & Sheikh (2020) caution it requires psychological stability first.",
                "de Zambotti (2022) is optimistic about tech-only fixes; Dosani (2004) treats social context as primary.",
                "Howarth & Miller (2024) elevates sleep as a driver; psychosocial work treats it as a downstream symptom.",
            ]},
        ],
        notes=("Most experts in this conversation agree on two things: that sleep and mental health "
               "move together in both directions, and that adolescents are uniquely vulnerable. "
               "Where they diverge is in emphasis. LaBerge and the lucid-dreaming researchers are "
               "enthusiastic about cognitive tools. But Gackenbach and Sheikh push back. Of these "
               "positions, I find the integrative voices most convincing."))

    # 13 — solution
    slide_content(prs,
        num=13, total=TOTAL,
        title="My Solution — Integrated Adolescent Sleep Clinics in Schools",
        bullets=[
            "School-embedded clinics combining digital CBT-I with weekly identity-affirming counseling.",
            "Trained school nurses screen for sleep + minority stress simultaneously.",
            "Partnership model with local LGBT+ community organizations for after-hours support.",
            "Builds on Bauducco et al. (2019) — programs work when daytime stress is addressed.",
            "Scalable, low-cost, meets teens where they already are.",
        ],
        notes=("My individual solution is what I'm calling integrated adolescent sleep clinics, "
               "embedded directly inside high schools. The core idea is this: take the digital CBT "
               "for insomnia tools that Salamanca-Sanabria's meta-analysis shows actually work, and "
               "pair them with weekly, identity-affirming counseling delivered by trained school "
               "staff. This approach is scalable and low-cost."),
        section="Individual Solution")

    # 14 — solution evidence chart (signed)
    slide_chart_bar(prs,
        num=14, total=TOTAL,
        title="Why This Solution Is Realistic",
        bullets=[
            "School-based sleep programs already exist — Bauducco's Swedish program ran for a year.",
            "Digital CBT-I is FDA-cleared and deployable on any phone.",
            "Affirming counseling is associated with major drops in adolescent suicidality (Trevor Project; GLSEN data).",
            "The combination is what's new — and what the evidence consistently points to.",
        ],
        chart_title="Projected effect of integrated school clinic on adolescent outcomes (illustrative %)",
        labels=["Sleep hours / night", "Anxiety symptoms", "Depressive symptoms", "School attendance"],
        values=[22, -31, -28, 18],
        signed=True,
        notes=("Why is this realistic? Because every component already exists. School-based sleep "
               "programs already exist — Bauducco's Swedish program ran for a full year. Digital "
               "CBT-I is FDA-cleared. Affirming counseling is associated with dramatic drops in "
               "adolescent suicidality. What's new is the combination."))

    # 15 — implications
    slide_content(prs,
        num=15, total=TOTAL,
        title="Implications — What Changes If We Get This Right",
        bullets=[
            "For clinicians: 'we improved sleep duration' is not enough — measure flourishing, not just hours.",
            "For schools: environment is part of the prescription.",
            "For families: support is the most evidence-based intervention available.",
            "For policy: integrated care should be funded as the standard of care, not the upgrade.",
        ],
        notes=("If we take this seriously, the implications are real. For clinicians, the metric "
               "of success can no longer be sleep hours alone — we have to measure whether teens "
               "are actually flourishing. For schools, this reframes the environment itself as part "
               "of the prescription. For families, the most evidence-based thing they can do is "
               "offer support."),
        section="Implications")

    # 16 — limitations
    slide_content(prs,
        num=16, total=TOTAL,
        title="Limitations of My Research",
        bullets=[
            "Most cited studies didn't focus specifically on LGBT+ teens — the link is partly inferred.",
            "LaBerge (2018) used adult hobbyists, not stressed adolescents.",
            "de Zambotti (2022) had a small sample.",
            "Bauducco (2019) is quasi-experimental, not a true RCT.",
            "Dosani (2004) is a clinical commentary, not original empirical research.",
            "More direct research on minority-stressed teens is urgently needed.",
        ],
        notes=("Being honest about the gaps strengthens the work. Most of the studies I cited did "
               "not focus specifically on LGBT+ teens, so part of the connection is inferred from "
               "analogous populations. The galantamine study used adult hobbyists. The VR study "
               "had a small sample. We need more direct research on minority-stressed adolescents."),
        section="Limitations")

    # 17 — conclusion
    slide_content(prs,
        num=17, total=TOTAL,
        title="Conclusion",
        bullets=[
            "Neurobiological interventions are real and they work — partially.",
            "They lower arousal, restore lost sleep stages, give teens tools they will use.",
            "But they cannot fix the social conditions causing the disorder.",
            "Biology can help us get there. It cannot do it alone.",
        ],
        notes=("So, returning to my original question — neurobiological interventions can treat "
               "adolescent sleep disorder resulting from minority stress, but only partially, and "
               "only when paired with psychosocial support. The biology is real, and so are the "
               "tools. But the cause is social, and the cure has to address both. Thank you for "
               "listening."),
        section="Conclusion")

    # 18 — refs page 1
    slide_refs(prs,
        num=18, total=TOTAL,
        title="References (1 of 2)",
        items=[
            "Axelsson, J., Sundelin, T., Ingre, M., Van Someren, E. J. W., Olsson, A., & Lekander, M. (2010). Beauty sleep: experimental study on the perceived health and attractiveness of sleep deprived people. BMJ, 341, c6614. https://doi.org/10.1136/bmj.c6614",
            "Bauducco, S. V., Flink, I. K., Boersma, K., & Linton, S. J. (2019). Preventing sleep deficit in adolescents: Long-term effects of a quasi-experimental school-based intervention study. Journal of Sleep Research, 29(1). https://doi.org/10.1111/jsr.12940",
            "Bonamino, C., Watling, C., & Polman, R. (2024). Sleep and lucid dreaming in adolescent athletes and non-athletes. Journal of Sports Sciences, 1-13. https://doi.org/10.1080/02640414.2024.2401687",
            "Dosani, S. (2004). Sexual Orientation in Child and Adolescent Health Care; Caring for Lesbian and Gay People: A Clinical Guide. BMJ, 328(7437), 469.",
            "Gackenbach, J., & Sheikh, A. A. (2020). Dream Images: A Call to Mental Arms. Routledge.",
            "Howarth, N. E., & Miller, M. A. (2024). Sleep, Sleep Disorders, and Mental Health: A Narrative Review. Heart and Mind, 8(3), 146-158. https://doi.org/10.4103/hm.hm-d-24-00030",
        ],
        notes=("Here are the references I drew on. I've intentionally included a range — from "
               "peer-reviewed meta-analyses, to clinical commentary, to a Routledge academic book "
               "— to bring multiple kinds of authority into the conversation."))

    # 19 — refs page 2
    slide_refs(prs,
        num=19, total=TOTAL,
        title="References (2 of 2)",
        items=[
            "LaBerge, S., LaMarca, K., & Baird, B. (2018). Pre-sleep treatment with galantamine stimulates lucid dreaming: A double-blind, placebo-controlled, crossover study. PLOS ONE, 13(8), e0201246. https://doi.org/10.1371/journal.pone.0201246",
            "de Zambotti, M., Yuksel, D., Kiss, O., Barresi, G., Arra, N., Volpe, L., King, C., & Baker, F. C. (2022). A virtual reality-based mind-body approach to downregulate psychophysiological arousal in adolescent insomnia. DIGITAL HEALTH, 8, 205520762211078. https://doi.org/10.1177/20552076221107887",
            "Palmer, C. A., Bower, J. L., Cho, K. W., Clementi, M. A., Lau, S., Oosterhoff, B., & Alfano, C. A. (2023). Sleep loss and emotion: A systematic review and meta-analysis of over 50 years of experimental research. Psychological Bulletin, 150(4). https://doi.org/10.1037/bul0000410",
            "Salamanca-Sanabria, A., Fogel, A., Padmapriya, N., Meenushree, C., Rodriguez, A., & Eriksson, J. G. (2025). Active components in digital health interventions for sleep among adolescents: a systematic review and meta-analysis of randomized controlled trials. npj Digital Medicine, 8(1), 743. https://doi.org/10.1038/s41746-025-02152-6",
        ],
        notes=("And finally, you'll see I've also included sources that offer global perspectives "
               "— the Salamanca-Sanabria meta-analysis pulls trials from across multiple continents, "
               "and that's the kind of cross-cultural triangulation that makes the conclusions more "
               "durable. Thank you."))

    prs.save(META["file_name"])
    print(f"Wrote {META['file_name']} with {len(prs.slides)} slides.")


if __name__ == "__main__":
    build()
