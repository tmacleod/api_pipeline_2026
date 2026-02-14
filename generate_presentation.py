#!/usr/bin/env python3
"""
Generate a polished conference presentation PPTX for the API Pipeline Conference 2026.

Title: "Open-Source Transformer AI for Pipe Grade Verification Under 49 CFR 192.607:
        Complementing In-Situ NDE"
Author: Tristan MacLeod, Kiefner & Associates

Covers the use of TabPFN (open-source, published in Nature 2025) in a GUI tool
developed by Kiefner with Monte Carlo simulation for pipe grade determination
when TVC records are unavailable, as part of § 192.624 MAOP reconfirmation.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import copy

# ── Design constants ──────────────────────────────────────────────────────────
BG_COLOR = RGBColor(0x1B, 0x2A, 0x4A)       # Dark navy
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GOLD = RGBColor(0xE8, 0xB9, 0x30)
TEAL = RGBColor(0x2E, 0xCC, 0xC7)
LIGHT_GRAY = RGBColor(0xBB, 0xBB, 0xBB)
PLACEHOLDER_FILL = RGBColor(0x55, 0x55, 0x65)
DARK_TEXT = RGBColor(0x1B, 0x2A, 0x4A)

FONT_TITLE = "Calibri"
FONT_BODY = "Calibri"

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)


def set_slide_bg(slide, color=BG_COLOR):
    """Set slide background to a solid color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(slide, left, top, width, height, text, font_size=18,
                bold=False, color=WHITE, alignment=PP_ALIGN.LEFT,
                font_name=FONT_BODY, line_spacing=1.2):
    """Add a textbox with formatted text."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    p.space_after = Pt(4)
    run = p.runs[0] if p.runs else p.add_run()
    run.font.name = font_name
    return tf


def add_bullet_list(slide, left, top, width, height, bullets, font_size=18,
                    color=WHITE, bullet_color=GOLD, font_name=FONT_BODY,
                    spacing=Pt(10)):
    """Add a bulleted list. Each bullet is a string."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, bullet_text in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        # Use a gold bullet character + text
        run_bullet = p.add_run()
        run_bullet.text = "▸ "
        run_bullet.font.size = Pt(font_size)
        run_bullet.font.color.rgb = bullet_color
        run_bullet.font.name = font_name
        run_bullet.font.bold = True

        run_text = p.add_run()
        run_text.text = bullet_text
        run_text.font.size = Pt(font_size)
        run_text.font.color.rgb = color
        run_text.font.name = font_name

        p.space_after = spacing
        p.space_before = Pt(2)
    return tf


def add_placeholder_box(slide, left, top, width, height, label):
    """Add a gray rectangle placeholder with a centered descriptive label."""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = PLACEHOLDER_FILL
    shape.line.color.rgb = LIGHT_GRAY
    shape.line.width = Pt(1.5)

    tf = shape.text_frame
    tf.word_wrap = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = label
    run.font.size = Pt(14)
    run.font.color.rgb = LIGHT_GRAY
    run.font.name = FONT_BODY
    run.font.italic = True

    # Vertically center text
    tf.paragraphs[0].space_before = Pt(0)
    shape.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    # Approximate vertical centering via anchor
    try:
        shape.text_frame.word_wrap = True
        from pptx.oxml.ns import qn
        txBody = shape.text_frame._txBody
        bodyPr = txBody.find(qn("a:bodyPr"))
        bodyPr.set("anchor", "ctr")
    except Exception:
        pass

    return shape


def add_slide_number(slide, slide_num):
    """Add slide number in bottom-right corner."""
    txBox = slide.shapes.add_textbox(
        Inches(12.2), Inches(7.0), Inches(0.8), Inches(0.35)
    )
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = str(slide_num)
    p.font.size = Pt(11)
    p.font.color.rgb = LIGHT_GRAY
    p.font.name = FONT_BODY
    p.alignment = PP_ALIGN.RIGHT


def add_section_header(slide, title_text, subtitle_text=None):
    """Add a section/slide title at the top of a content slide."""
    # Accent bar
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(0.45), Inches(0.12), Inches(0.55)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()

    add_textbox(slide, Inches(0.9), Inches(0.35), Inches(11), Inches(0.7),
                title_text, font_size=30, bold=True, color=WHITE,
                font_name=FONT_TITLE)

    if subtitle_text:
        add_textbox(slide, Inches(0.9), Inches(0.95), Inches(11), Inches(0.4),
                    subtitle_text, font_size=16, bold=False, color=TEAL,
                    font_name=FONT_BODY)


def add_notes(slide, notes_text):
    """Set speaker notes for a slide."""
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = notes_text


def add_divider_line(slide, top):
    """Add a thin horizontal accent line."""
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.6), top, Inches(12.1), Pt(1.5)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = GOLD
    line.line.fill.background()


# ── Main presentation builder ─────────────────────────────────────────────────
def build_presentation():
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]  # blank layout

    slide_num = 0

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 1: Title Slide
    # ══════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)

    # Title
    add_textbox(slide, Inches(0.8), Inches(1.5), Inches(9.5), Inches(1.6),
                "Open-Source Transformer AI for Pipe Grade\nVerification Under 49 CFR 192.607",
                font_size=34, bold=True, color=WHITE, font_name=FONT_TITLE,
                alignment=PP_ALIGN.LEFT)

    # Subtitle
    add_textbox(slide, Inches(0.8), Inches(3.2), Inches(9.5), Inches(0.6),
                "Complementing In-Situ NDE",
                font_size=22, bold=False, color=TEAL, font_name=FONT_TITLE,
                alignment=PP_ALIGN.LEFT)

    # Accent line
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.9), Inches(3.5), Pt(3)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()

    # Author info
    add_textbox(slide, Inches(0.8), Inches(4.2), Inches(9), Inches(0.45),
                "Tristan MacLeod", font_size=20, bold=True, color=WHITE)
    add_textbox(slide, Inches(0.8), Inches(4.65), Inches(9), Inches(0.45),
                "Kiefner & Associates", font_size=18, bold=False, color=LIGHT_GRAY)
    add_textbox(slide, Inches(0.8), Inches(5.3), Inches(9), Inches(0.45),
                "API Pipeline Conference & Expo 2026", font_size=16,
                bold=False, color=LIGHT_GRAY)

    # Logo placeholder
    add_placeholder_box(slide, Inches(10.5), Inches(1.5), Inches(2.2), Inches(1.5),
                        "[COMPANY LOGO]")

    add_notes(slide,
              "Welcome and introduction. This presentation covers how TabPFN — an open-source "
              "transformer model published in Nature (2025) — can complement traditional in-situ "
              "NDE methods for verifying pipe grades under 49 CFR §192.607. We demonstrate a "
              "GUI implementation developed by Kiefner & Associates with integrated Monte Carlo "
              "simulation, trained on over 3,700 destructive test records. This is a non-commercial "
              "application of open-source AI for the broader §192.624 MAOP reconfirmation process. "
              "The talk is approximately 30 minutes with time for questions at the end.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 2: The Problem
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "The Problem")
    add_divider_line(slide, Inches(1.35))

    bullets = [
        "§192.624 requires MAOP reconfirmation for onshore steel\ntransmission pipelines — §192.607 governs pipe grade verification",
        "Operators must verify assumed grades when traceable, verifiable,\ncomplete (TVC) records are unavailable",
        "Thousands of miles of US pipelines lack adequate records",
        "Default approach: in-situ NDE (indentation / friction-based\nyield strength measurement)",
        "Core challenge: measured yield strength ≠ manufactured grade"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.6), Inches(11.5), Inches(5.0),
                    bullets, font_size=19)

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• §192.624 establishes the framework for MAOP reconfirmation of onshore steel "
              "transmission pipelines. Within that process, §192.607 requires gas pipeline "
              "operators to verify the grade of pipe when traceable, verifiable, and complete "
              "(TVC) records are not available for the material.\n\n"
              "• This affects a huge portion of the US gas transmission network. Many older "
              "pipelines were installed decades ago when record-keeping was less rigorous.\n\n"
              "• The standard approach is to perform in-situ non-destructive examination (NDE) "
              "— typically instrumented indentation testing or friction-based methods — to "
              "measure yield strength directly on the pipe in the field.\n\n"
              "• The fundamental challenge: yield strength is a continuous mechanical property, "
              "but grade is a categorical classification. Steel manufactured to meet a specific "
              "grade specification has natural variability in its properties. A joint that was "
              "manufactured and certified as X52, for example, might measure at 50.8 ksi in "
              "the field — below the 52 ksi SMYS threshold — simply due to normal material "
              "variability and measurement uncertainty.\n\n"
              "TRANSITION: Let's visualize why strength measurements alone create ambiguity.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 3: Why Strength Alone Isn't Enough
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Why Strength Alone Isn't Enough")
    add_divider_line(slide, Inches(1.35))

    # Large placeholder for figure
    add_placeholder_box(slide, Inches(0.8), Inches(1.7), Inches(7.5), Inches(5.0),
                        "[FIGURE: Overlapping yield strength distributions\n"
                        "for API 5L grades X42, X46, X52\n\n"
                        "Show bell curves with overlapping tails\n"
                        "near grade boundaries]")

    # Key point callout on right
    add_textbox(slide, Inches(8.8), Inches(2.0), Inches(4.0), Inches(0.5),
                "Key Insight:", font_size=20, bold=True, color=GOLD)
    bullets_right = [
        "Adjacent grades have overlapping\nyield strength distributions",
        "Near boundaries, a single YS\nmeasurement cannot reliably\ndistinguish grades",
        "Need additional discriminating\nattributes beyond strength"
    ]
    add_bullet_list(slide, Inches(8.8), Inches(2.6), Inches(4.0), Inches(4.0),
                    bullets_right, font_size=17, spacing=Pt(14))

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• This figure illustrates the core problem. Each API 5L grade has a minimum "
              "specified yield strength (SMYS), but the actual yield strengths of joints "
              "manufactured to that grade form a distribution.\n\n"
              "• For X42 (SMYS = 42 ksi), actual YS values might range from ~40 to 55+ ksi. "
              "For X46 (SMYS = 46 ksi), the range might be ~44 to 58 ksi. These distributions "
              "overlap significantly.\n\n"
              "• A field measurement of, say, 45 ksi could plausibly belong to X42, X46, or "
              "even a low-testing X52 joint. Without additional information, we cannot "
              "confidently assign a grade.\n\n"
              "• This is not a flaw in the measurement — it's a fundamental property of how "
              "steel grades work. The solution is to use more information than just strength.\n\n"
              "TRANSITION: So what additional information can we leverage? Let's talk about "
              "our approach.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 4: Our Approach: AI + NDE
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Our Approach: Open-Source AI + NDE",
                       "GUI tool built on TabPFN with Monte Carlo simulation")
    add_divider_line(slide, Inches(1.55))

    bullets_left = [
        "Complement (not replace) in-situ NDE using\nTabPFN — open-source, published in Nature (2025)",
        "Kiefner-developed GUI for pipeline operators\nwith integrated Monte Carlo simulation",
        "18 input attributes beyond just yield strength",
        "Trained on 3,700+ destructive test records\n(Kiefner database)"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.8), Inches(5.8), Inches(3.5),
                    bullets_left, font_size=18, spacing=Pt(12))

    # Attributes box on right
    add_textbox(slide, Inches(7.2), Inches(1.6), Inches(5.5), Inches(0.4),
                "18 Input Attributes:", font_size=18, bold=True, color=GOLD)

    attr_col1 = ["Outside Diameter (OD)", "Wall Thickness (WT)",
                 "Yield Strength (YS)", "Ultimate Tensile (UTS)",
                 "Carbon (%C)", "Manganese (%Mn)",
                 "Sulfur (%S)", "Phosphorus (%P)", "Silicon (%Si)"]
    attr_col2 = ["Aluminum (%Al)", "Chromium (%Cr)",
                 "Molybdenum (%Mo)", "Vanadium (%V)",
                 "Nickel (%Ni)", "Copper (%Cu)",
                 "Titanium (%Ti)", "Niobium (%Nb)",
                 "Year of Manufacture"]

    # Column 1
    txBox1 = slide.shapes.add_textbox(Inches(7.2), Inches(2.1), Inches(2.8), Inches(3.5))
    tf1 = txBox1.text_frame
    tf1.word_wrap = True
    for i, attr in enumerate(attr_col1):
        p = tf1.paragraphs[0] if i == 0 else tf1.add_paragraph()
        run = p.add_run()
        run.text = f"• {attr}"
        run.font.size = Pt(15)
        run.font.color.rgb = WHITE
        run.font.name = FONT_BODY
        p.space_after = Pt(4)

    # Column 2
    txBox2 = slide.shapes.add_textbox(Inches(10.0), Inches(2.1), Inches(2.8), Inches(3.5))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    for i, attr in enumerate(attr_col2):
        p = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
        run = p.add_run()
        run.text = f"• {attr}"
        run.font.size = Pt(15)
        run.font.color.rgb = WHITE
        run.font.name = FONT_BODY
        p.space_after = Pt(4)

    # Accent box
    highlight = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.3), Inches(11.8), Inches(1.2)
    )
    highlight.fill.solid()
    highlight.fill.fore_color.rgb = RGBColor(0x15, 0x22, 0x3A)
    highlight.line.color.rgb = TEAL
    highlight.line.width = Pt(1.5)

    add_textbox(slide, Inches(1.0), Inches(5.5), Inches(11.4), Inches(0.8),
                "Non-commercial, open-source AI: Grade is determined by the full manufacturing "
                "specification — not a single property. The GUI makes this accessible to operators.",
                font_size=17, bold=False, color=TEAL, alignment=PP_ALIGN.CENTER)

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• Our approach is explicitly designed to COMPLEMENT existing NDE — not replace "
              "it. The field measurements are critical inputs to the model.\n\n"
              "• We use 18 attributes: OD, WT, YS, UTS, and 13 chemistry elements "
              "(C, Mn, S, P, Si, Al, Cr, Mo, V, Ni, Cu, Ti, Nb), plus year of manufacture.\n\n"
              "• The AI model is TabPFN — open-source and published in Nature in 2025. This "
              "is a non-commercial application. Kiefner has developed a GUI implementation "
              "with integrated Monte Carlo simulation so pipeline operators can use it directly.\n\n"
              "• The training dataset is Kiefner's database of over 3,700 destructive test "
              "records. Each record has the full suite of mechanical properties, chemistry, "
              "dimensions, AND a verified grade.\n\n"
              "TRANSITION: Let's talk about why we chose TabPFN specifically.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 5: What is TabPFN?
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "What is TabPFN?",
                       "Open-source transformer model for tabular data — published in Nature (2025)")
    add_divider_line(slide, Inches(1.55))

    bullets = [
        "Open-source model published in Nature (2025) —\nstate-of-the-art for tabular classification",
        "Pre-trained on millions of synthetic datasets;\nperforms in-context learning at inference",
        "No hyperparameter tuning needed — unlike random\nforests, gradient boosting, or neural networks",
        "Non-commercial application: ideal for moderate-sized\ndatasets like ours (3,700 records)"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.8), Inches(6.5), Inches(4.5),
                    bullets, font_size=19, spacing=Pt(14))

    # Architecture placeholder
    add_placeholder_box(slide, Inches(7.8), Inches(1.8), Inches(4.8), Inches(4.5),
                        "[FIGURE: TabPFN Architecture Diagram\n\n"
                        "Show: Pre-training on synthetic data →\n"
                        "In-context learning with real data →\n"
                        "Classification output]")

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• TabPFN stands for Tabular Prior-Data Fitted Network. It is an open-source "
              "model published in Nature in 2025 by Hollmann et al. and represents a paradigm "
              "shift in how we approach tabular machine learning. Our use is non-commercial.\n\n"
              "• Traditional ML workflow: choose a model, tune hyperparameters, cross-validate, "
              "iterate. TabPFN eliminates most of this. It's pre-trained on millions of "
              "synthetic tabular datasets that cover a vast range of possible data patterns.\n\n"
              "• At inference time, it performs 'in-context learning' — similar to how large "
              "language models work. You provide training examples as context, and it learns "
              "the pattern and makes predictions, all in a single forward pass.\n\n"
              "• For our application, this is ideal: we have a moderately-sized dataset (3,700 "
              "records, which is large for pipeline materials testing but small by ML standards), "
              "and TabPFN excels on exactly this type of problem.\n\n"
              "• Importantly, the lack of hyperparameter tuning means our results are more "
              "reproducible and less susceptible to overfitting through excessive optimization.\n\n"
              "TRANSITION: One of our key innovations is how we handle measurement uncertainty. "
              "Let's look at that next.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 6: Handling Measurement Uncertainty
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Handling Measurement Uncertainty",
                       "Monte Carlo simulation integrated into the Kiefner GUI")
    add_divider_line(slide, Inches(1.55))

    bullets = [
        "Each input attribute is \"jittered\" within its known\nmeasurement tolerance",
        "Produces realistic distributions of model inputs —\nnot single point estimates",
        "Runs hundreds of simulations per joint to build\na distribution of predicted grades",
        "Result: grade probability per joint with quantified\nconfidence, not a single label"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.8), Inches(5.5), Inches(4.5),
                    bullets, font_size=19, spacing=Pt(14))

    # MC diagram placeholder
    add_placeholder_box(slide, Inches(6.8), Inches(1.8), Inches(5.8), Inches(4.8),
                        "[FIGURE: Monte Carlo in Kiefner GUI\n\n"
                        "Flow: 18 input attributes with tolerances →\n"
                        "MC jittering (N iterations) →\n"
                        "TabPFN model (open-source) →\n"
                        "Grade probability distribution\n\n"
                        "Show GUI screenshot with distribution histogram]")

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• This is one of the key innovations of our approach. Field measurements always "
              "have uncertainty — indentation YS might be ±2-3 ksi, wall thickness ±0.5-1%, "
              "chemistry from portable XRF has its own tolerances.\n\n"
              "• Rather than ignoring this uncertainty (as a simple point prediction would), "
              "we explicitly propagate it through the model using Monte Carlo simulation.\n\n"
              "• For each joint, we take the measured values and their known tolerances, "
              "generate hundreds of realistic input vectors by sampling within those tolerances, "
              "run each through the TabPFN model, and collect the distribution of predicted "
              "grades.\n\n"
              "• The output is not just 'this joint is X52' — it's 'this joint is X52 with "
              "87% probability, X46 with 10% probability, and X56 with 3% probability.' This "
              "is far more useful for engineering decision-making.\n\n"
              "• This also gives us a natural measure of classification confidence. If the "
              "distribution is tightly concentrated on one grade, we have high confidence. "
              "If it's spread across multiple grades, we know the classification is uncertain "
              "and may warrant additional investigation.\n\n"
              "TRANSITION: Let's look at how the model actually performs on our dataset.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 7: Model Performance
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Model Performance",
                       "Stratified cross-validation on 3,700+ destructive test records")
    add_divider_line(slide, Inches(1.55))

    bullets = [
        "Classification accuracy: up to 97%",
        "Strongest for common grades: X42, X52, X60, X65",
        "Rarer grades (X46, X56, X70+) have less training data\n→ slightly lower recall"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.8), Inches(5.0), Inches(3.0),
                    bullets, font_size=19, spacing=Pt(12))

    # Confusion matrix placeholder
    add_placeholder_box(slide, Inches(0.8), Inches(4.3), Inches(5.5), Inches(2.8),
                        "[FIGURE: Confusion Matrix\n\n"
                        "Heatmap showing predicted vs actual grades\n"
                        "for all API 5L grades in the dataset]")

    # Classification report placeholder
    add_placeholder_box(slide, Inches(6.8), Inches(1.8), Inches(5.8), Inches(5.3),
                        "[TABLE: Classification Report\n\n"
                        "Grade | Precision | Recall | F1-Score | Support\n"
                        "X42   |   0.xx    |  0.xx  |   0.xx   |   xxx\n"
                        "X46   |   0.xx    |  0.xx  |   0.xx   |   xxx\n"
                        "X52   |   0.xx    |  0.xx  |   0.xx   |   xxx\n"
                        "X56   |   0.xx    |  0.xx  |   0.xx   |   xxx\n"
                        "X60   |   0.xx    |  0.xx  |   0.xx   |   xxx\n"
                        "X65   |   0.xx    |  0.xx  |   0.xx   |   xxx\n"
                        "...   |   ...     |  ...   |   ...    |   ...]")

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• We evaluated the model using stratified k-fold cross-validation on the full "
              "3,700+ record database. This ensures each fold has representative proportions "
              "of all grades.\n\n"
              "• Overall classification accuracy reaches up to 97%, which is excellent for a "
              "multi-class problem with overlapping feature distributions.\n\n"
              "• Looking at the confusion matrix, you can see that the vast majority of "
              "predictions fall along the diagonal — correct classifications. The few "
              "misclassifications tend to be between adjacent grades (e.g., X42↔X46, X52↔X56), "
              "which makes physical sense given the overlapping distributions we saw earlier.\n\n"
              "• The classification report breaks this down by grade. Common grades like X42, "
              "X52, X60, and X65 have high precision and recall — these are well-represented "
              "in the training data. Less common grades like X46 or X70+ have somewhat lower "
              "recall due to fewer training examples, but precision remains high.\n\n"
              "• Important context: even where the model is 'wrong,' it's typically assigning "
              "an adjacent grade — not making large errors like calling X42 as X65.\n\n"
              "TRANSITION: Let's look at some specific case studies that illustrate how this "
              "works in practice.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 8: Case Study 1 — Ambiguous Classification
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Case Study 1: Resolving Ambiguous Classifications")
    add_divider_line(slide, Inches(1.35))

    # Scenario box
    scenario_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.8), Inches(1.6)
    )
    scenario_box.fill.solid()
    scenario_box.fill.fore_color.rgb = RGBColor(0x15, 0x22, 0x3A)
    scenario_box.line.color.rgb = GOLD
    scenario_box.line.width = Pt(1.5)

    add_textbox(slide, Inches(1.0), Inches(1.65), Inches(5.4), Inches(0.35),
                "Scenario", font_size=16, bold=True, color=GOLD)
    add_textbox(slide, Inches(1.0), Inches(2.0), Inches(5.4), Inches(1.0),
                "A joint measures YS = 43.5 ksi.\nIs it X42 (SMYS = 42) or X46 (SMYS = 46)?",
                font_size=18, bold=False, color=WHITE)

    bullets = [
        "Strength alone: ambiguous — 43.5 ksi is plausible\nfor both X42 and X46",
        "AI model uses chemistry + dimensions + vintage\n→ high-confidence X42 classification",
        "Multi-attribute analysis resolves what a single\nmeasurement cannot"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(3.5), Inches(5.8), Inches(3.2),
                    bullets, font_size=18, spacing=Pt(12))

    # Output visualization placeholder
    add_placeholder_box(slide, Inches(7.2), Inches(1.6), Inches(5.4), Inches(5.0),
                        "[FIGURE: Case Study 1 Output\n\n"
                        "Show grade probability bar chart:\n"
                        "X42: ~85%  ████████████\n"
                        "X46: ~12%  ██\n"
                        "X52:  ~3%  ▏\n\n"
                        "With input attribute summary]")

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• Here's a practical example. A field joint measures 43.5 ksi yield strength. "
              "This is above both the X42 SMYS (42 ksi) and the X46 SMYS (46 ksi)... wait, "
              "actually 43.5 is above X42's SMYS but below X46's SMYS of 46. So is this an "
              "X42 joint that's testing a bit above its minimum, or an X46 joint testing below "
              "its minimum?\n\n"
              "• With yield strength alone, we genuinely cannot tell. Both scenarios are "
              "physically plausible given normal material variability.\n\n"
              "• But when we feed all 18 attributes into the GUI — OD, WT, YS, UTS, 13 "
              "chemistry elements, and year of manufacture — the chemistry is consistent with "
              "X42-era steel, the Mn content is in the X42 range — the model assigns high "
              "confidence to X42.\n\n"
              "• The Monte Carlo analysis might show something like 85% probability X42, "
              "12% X46, 3% other. That's a clear, defensible result.\n\n"
              "TRANSITION: What about the even more concerning case — when strength tests "
              "BELOW the assumed SMYS?")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 9: Case Study 2 — YS Below SMYS
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Case Study 2: YS Below SMYS")
    add_divider_line(slide, Inches(1.35))

    # Scenario box
    scenario_box2 = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.8), Inches(1.6)
    )
    scenario_box2.fill.solid()
    scenario_box2.fill.fore_color.rgb = RGBColor(0x15, 0x22, 0x3A)
    scenario_box2.line.color.rgb = GOLD
    scenario_box2.line.width = Pt(1.5)

    add_textbox(slide, Inches(1.0), Inches(1.65), Inches(5.4), Inches(0.35),
                "Scenario", font_size=16, bold=True, color=GOLD)
    add_textbox(slide, Inches(1.0), Inches(2.0), Inches(5.4), Inches(1.0),
                "A joint assumed to be X52 measures YS = 50.8 ksi\n(below 52 ksi SMYS). Is the grade assumption wrong?",
                font_size=18, bold=False, color=WHITE)

    bullets = [
        "Strength alone suggests the joint may not be X52",
        "AI model incorporates all 18 attributes → identifies\nthis as natural variability, not incorrect grade",
        "Joint is still most likely X52 — avoids unnecessary\nand costly re-evaluation"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(3.5), Inches(5.8), Inches(3.2),
                    bullets, font_size=18, spacing=Pt(12))

    # Placeholder
    add_placeholder_box(slide, Inches(7.2), Inches(1.6), Inches(5.4), Inches(5.0),
                        "[FIGURE: Case Study 2 Output\n\n"
                        "Show grade probability bar chart:\n"
                        "X52: ~78%  ██████████\n"
                        "X46: ~15%  ███\n"
                        "X42:  ~5%  █\n"
                        "Other: ~2% ▏\n\n"
                        "Highlight: YS below SMYS but\n"
                        "chemistry/dimensions confirm X52]")

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• This is arguably the most important case study from a practical standpoint. "
              "An operator has assumed a pipe is X52, but field NDE measures 50.8 ksi — "
              "that's below the 52 ksi SMYS.\n\n"
              "• Under a strength-only paradigm, this is a problem. The operator might need "
              "to de-rate the pipe, assume a lower grade, or perform additional expensive "
              "testing — potentially including cut-outs for destructive testing.\n\n"
              "• But our model looks at ALL the attributes. The chemistry is right for X52 "
              "steel. The UTS and elongation are consistent with X52. The wall thickness and "
              "OD match X52 pipe. The vintage is consistent with X52 production.\n\n"
              "• The model recognizes this pattern: a yield strength of 50.8 ksi is within "
              "the normal variability for X52 steel. It's below SMYS, yes, but that doesn't "
              "mean it's the wrong grade — it means this particular joint is on the lower end "
              "of the manufacturing distribution.\n\n"
              "• The practical impact is significant: the operator avoids costly and disruptive "
              "remediation activities for a joint that is, in fact, the correct grade.\n\n"
              "TRANSITION: Let's look at one more case where chemistry plays the decisive role.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 10: Case Study 3 — Chemistry Corroborates Grade
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Case Study 3: Chemistry Corroborates Grade")
    add_divider_line(slide, Inches(1.35))

    # Scenario box
    scenario_box3 = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.8), Inches(1.4)
    )
    scenario_box3.fill.solid()
    scenario_box3.fill.fore_color.rgb = RGBColor(0x15, 0x22, 0x3A)
    scenario_box3.line.color.rgb = GOLD
    scenario_box3.line.width = Pt(1.5)

    add_textbox(slide, Inches(1.0), Inches(1.65), Inches(11.4), Inches(0.35),
                "Scenario", font_size=16, bold=True, color=GOLD)
    add_textbox(slide, Inches(1.0), Inches(2.0), Inches(11.4), Inches(0.8),
                "Measured YS is borderline, but chemical composition (Mn content, C content, etc.) "
                "is strongly consistent with the assumed grade.",
                font_size=18, bold=False, color=WHITE)

    bullets = [
        "Chemistry provides independent corroboration of grade assignment",
        "Model integrates chemistry data to increase classification confidence",
        "Demonstrates the multi-attribute advantage over strength-only methods",
        "Portable XRF analyzers make field chemistry data increasingly accessible"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(3.3), Inches(11.8), Inches(3.5),
                    bullets, font_size=19, spacing=Pt(14))

    # Highlight box
    highlight2 = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.6), Inches(11.8), Inches(1.1)
    )
    highlight2.fill.solid()
    highlight2.fill.fore_color.rgb = RGBColor(0x15, 0x22, 0x3A)
    highlight2.line.color.rgb = TEAL
    highlight2.line.width = Pt(1.5)

    add_textbox(slide, Inches(1.0), Inches(5.75), Inches(11.4), Inches(0.7),
                "Takeaway: When strength is ambiguous, chemistry often provides the discriminating "
                "information needed to resolve the classification with confidence.",
                font_size=17, bold=False, color=TEAL, alignment=PP_ALIGN.CENTER)

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• This case study highlights the role of chemical composition in the model.\n\n"
              "• Different grades of pipe steel have different chemistry specifications. X42 "
              "typically has lower Mn content than X52 or X60. Carbon content, Si, and trace "
              "elements also vary systematically by grade.\n\n"
              "• When a joint has borderline yield strength, chemistry can be the tiebreaker. "
              "If the Mn content is 1.4% and C is 0.08%, that chemistry profile is much more "
              "consistent with X52 or X60 than X42, regardless of what the YS measurement says.\n\n"
              "• The increasing availability of portable XRF analyzers in the field means "
              "chemical composition data is becoming more practical to obtain alongside "
              "traditional NDE measurements.\n\n"
              "• The model naturally weights chemistry appropriately — it learned these "
              "relationships from 3,700+ records where both chemistry and grade were verified.\n\n"
              "TRANSITION: Let's talk about how this approach meets regulatory expectations.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 11: Regulatory Defensibility
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Regulatory Alignment",
                       "§192.607(c) and §192.607(d) within the §192.624 MAOP reconfirmation process")
    add_divider_line(slide, Inches(1.55))

    bullets = [
        "Enhances §192.607(c): strengthens grade determination\nby integrating 18 attributes beyond strength alone",
        "Enhances §192.607(d): provides quantified confidence\nlevels and Monte Carlo uncertainty analysis",
        "Documented, repeatable methodology with transparent,\nauditable inputs and outputs",
        "Does not replace NDE — complements and enhances\nconfidence in NDE-based grade assignments",
        "Suitable for §192.624 MAOP reconfirmation\ndocumentation packages"
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.8), Inches(11.5), Inches(4.5),
                    bullets, font_size=20, spacing=Pt(18))

    # Regulatory compliance mini-box
    reg_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(3.0), Inches(5.5), Inches(7.3), Inches(1.1)
    )
    reg_box.fill.solid()
    reg_box.fill.fore_color.rgb = RGBColor(0x15, 0x22, 0x3A)
    reg_box.line.color.rgb = GOLD
    reg_box.line.width = Pt(1.5)

    add_textbox(slide, Inches(3.2), Inches(5.65), Inches(6.9), Inches(0.8),
                "§192.607(c)/(d) → §192.624 MAOP reconfirmation\n"
                "Verified methodology  •  Quantified uncertainty  •  Documented results",
                font_size=16, bold=False, color=GOLD, alignment=PP_ALIGN.CENTER)

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• This tool specifically enhances two clauses of §192.607:\n\n"
              "• §192.607(c): Our approach strengthens grade determination by integrating "
              "18 attributes — not just yield strength. The multi-attribute analysis provides "
              "a more robust basis for grade assignment than strength-only methods.\n\n"
              "• §192.607(d): The Monte Carlo simulation provides explicit, quantified "
              "confidence levels for each grade determination. This gives operators and "
              "regulators a clear measure of certainty in the result.\n\n"
              "• Note: This tool does not reduce the number of required digs — in-situ NDE "
              "tools still operate at approximately 1 joint per day, so we cannot help with "
              "alternative sample programs. The value is in enhanced accuracy and confidence "
              "of each determination.\n\n"
              "• All of this feeds into the broader §192.624 MAOP reconfirmation process "
              "for onshore steel transmission pipelines.\n\n"
              "• The methodology is fully documented, repeatable, and auditable. TabPFN is "
              "open-source, making the underlying model transparent and independently "
              "verifiable.\n\n"
              "TRANSITION: Let's bring it all together with a summary of the framework.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 12: Framework Summary
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Framework Summary")
    add_divider_line(slide, Inches(1.35))

    # Flow diagram placeholder — large, centered
    add_placeholder_box(slide, Inches(0.8), Inches(1.7), Inches(11.8), Inches(4.8),
                        "[FIGURE: Framework Flow Diagram\n\n"
                        "Field NDE Measurements (18 inputs)\n"
                        "          ↓\n"
                        "Kiefner GUI Application\n"
                        "          ↓\n"
                        "TabPFN (open-source) + MC Simulation\n"
                        "          ↓\n"
                        "Grade Prediction with Confidence Probabilities\n"
                        "          ↓\n"
                        "§192.607(c)/(d) → §192.624 Documentation]")

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• This slide provides a visual summary of the entire framework.\n\n"
              "• Starting from the left/top: field NDE measurements are collected using "
              "standard methods — instrumented indentation, portable XRF for chemistry, "
              "UT for wall thickness, etc.\n\n"
              "• These measurements are organized into the 18 input attributes. Each attribute "
              "has a known measurement tolerance that feeds into the Monte Carlo simulation.\n\n"
              "• The MC-jittered inputs are passed through the TabPFN classifier, which produces "
              "a grade probability distribution for each joint.\n\n"
              "• The grade prediction includes confidence levels — both the probability "
              "distribution across grades and the consistency across MC iterations.\n\n"
              "• Finally, all of this is packaged into regulatory documentation suitable for "
              "MAOP reconfirmation under §192.607.\n\n"
              "• The key message: this is a systematic, documented, end-to-end framework "
              "that takes field measurements and produces defensible grade assignments.\n\n"
              "TRANSITION: Let me leave you with the key takeaways from today's presentation.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 13: Key Takeaways
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)
    add_section_header(slide, "Key Takeaways")
    add_divider_line(slide, Inches(1.35))

    takeaways = [
        "Open-source TabPFN resolves grade ambiguity\nusing 18 attributes — not just yield strength",
        "Kiefner GUI with Monte Carlo simulation makes\nthis accessible to pipeline operators",
        "97% cross-validated accuracy on 3,700+ destructive\ntest records",
        "Enhances §192.607(c)/(d) for §192.624 MAOP\nreconfirmation — complements, not replaces, NDE"
    ]

    # Numbered takeaways with large numbers
    for i, takeaway in enumerate(takeaways):
        y_pos = Inches(1.7) + Inches(1.25) * i

        # Number circle
        num_shape = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(0.9), y_pos, Inches(0.55), Inches(0.55)
        )
        num_shape.fill.solid()
        num_shape.fill.fore_color.rgb = GOLD
        num_shape.line.fill.background()

        tf_num = num_shape.text_frame
        p_num = tf_num.paragraphs[0]
        p_num.alignment = PP_ALIGN.CENTER
        run_num = p_num.add_run()
        run_num.text = str(i + 1)
        run_num.font.size = Pt(22)
        run_num.font.bold = True
        run_num.font.color.rgb = DARK_TEXT
        run_num.font.name = FONT_TITLE
        # Vertical center
        try:
            from pptx.oxml.ns import qn
            bodyPr = tf_num._txBody.find(qn("a:bodyPr"))
            bodyPr.set("anchor", "ctr")
        except Exception:
            pass

        # Takeaway text
        add_textbox(slide, Inches(1.7), y_pos + Inches(0.02), Inches(10.5), Inches(0.7),
                    takeaway, font_size=20, bold=False, color=WHITE)

    add_slide_number(slide, slide_num)
    add_notes(slide,
              "TALKING POINTS:\n\n"
              "• Let me summarize the four key points from today's presentation.\n\n"
              "• First: measured yield strength is NOT the same as grade. This is a "
              "fundamental point that drives our entire approach. By using 18 attributes "
              "instead of just one, the AI model can resolve ambiguities that strength alone "
              "cannot.\n\n"
              "• Second: Monte Carlo simulation is essential. Real-world measurements have "
              "uncertainty, and pretending they don't leads to false precision. Our approach "
              "explicitly quantifies and propagates this uncertainty.\n\n"
              "• Third: the numbers speak for themselves. 97% cross-validated accuracy on "
              "over 3,700 records is strong performance, and this is validated using rigorous "
              "stratified cross-validation — not just training accuracy.\n\n"
              "• Fourth: this is designed to complement, not compete with, existing NDE "
              "methods. The field measurements are essential inputs. The AI adds analytical "
              "power and defensible documentation on top of those measurements.\n\n"
              "• Together, this provides operators with a practical, defensible tool for "
              "meeting their §192.607 obligations.\n\n"
              "TRANSITION: I'd like to open the floor for questions.")

    # ══════════════════════════════════════════════════════════════════════════
    # SLIDE 14: Questions / End Slide
    # ══════════════════════════════════════════════════════════════════════════
    slide_num += 1
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide)

    # "Questions?" text
    add_textbox(slide, Inches(0.8), Inches(2.0), Inches(11.5), Inches(1.2),
                "Questions?", font_size=44, bold=True, color=WHITE,
                font_name=FONT_TITLE, alignment=PP_ALIGN.CENTER)

    # Accent line
    bar2 = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(5.5), Inches(3.3), Inches(2.3), Pt(3)
    )
    bar2.fill.solid()
    bar2.fill.fore_color.rgb = GOLD
    bar2.line.fill.background()

    # Author info
    add_textbox(slide, Inches(0.8), Inches(3.7), Inches(11.5), Inches(0.45),
                "Tristan MacLeod", font_size=22, bold=True, color=WHITE,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(0.8), Inches(4.2), Inches(11.5), Inches(0.4),
                "email@placeholder.com", font_size=18, bold=False, color=TEAL,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(0.8), Inches(4.7), Inches(11.5), Inches(0.4),
                "Kiefner & Associates", font_size=18, bold=False, color=LIGHT_GRAY,
                alignment=PP_ALIGN.CENTER)

    # Logo placeholder
    add_placeholder_box(slide, Inches(5.5), Inches(5.5), Inches(2.3), Inches(1.3),
                        "[COMPANY LOGO]")

    add_notes(slide,
              "Thank the audience for their time and attention. Open the floor for questions. "
              "Be prepared to discuss:\n"
              "- How the model handles grades not in the training set\n"
              "- What happens when chemistry data is unavailable\n"
              "- How this compares to other ML approaches (random forest, XGBoost)\n"
              "- Plans for expanding the training database\n"
              "- Deployment logistics and software requirements\n"
              "- How confidence thresholds are determined for regulatory purposes")

    # ── Save ──────────────────────────────────────────────────────────────────
    output_path = "/home/user/api_pipeline_2026/pipe_grade_ai_presentation.pptx"
    prs.save(output_path)
    print(f"Presentation saved to: {output_path}")
    print(f"Total slides: {len(prs.slides)}")
    return output_path


if __name__ == "__main__":
    build_presentation()
