from pathlib import Path
from textwrap import wrap

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.pdfgen import canvas


OUTPUT_DIR = Path("deliverables")
PPTX_PATH = OUTPUT_DIR / "Loreal_Luxe_Fragrance_of_the_Future.pptx"
PDF_PATH = OUTPUT_DIR / "Loreal_Luxe_Fragrance_of_the_Future.pdf"


def rgb(hex_color: str) -> RGBColor:
    hex_color = hex_color.lstrip("#")
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))


COLORS = {
    "bg": "#1B0A3A",
    "card": "#2A1458",
    "accent_purple": "#6F42FF",
    "accent_blue": "#3A7BFF",
    "white": "#FFFFFF",
    "silver": "#DDE3F0",
    "silver_dark": "#AAB4CC",
}


def add_background(slide):
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = rgb(COLORS["bg"])

    circle1 = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(9.9),
        Inches(-1.2),
        Inches(4.0),
        Inches(4.0),
    )
    circle1.fill.solid()
    circle1.fill.fore_color.rgb = rgb(COLORS["accent_purple"])
    circle1.fill.transparency = 0.78
    circle1.line.fill.background()

    circle2 = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(-1.2),
        Inches(4.6),
        Inches(4.6),
        Inches(4.6),
    )
    circle2.fill.solid()
    circle2.fill.fore_color.rgb = rgb(COLORS["accent_blue"])
    circle2.fill.transparency = 0.82
    circle2.line.fill.background()


def add_textbox(slide, left, top, width, height, text, size=24, bold=False, color="white", line_spacing=1.2):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.clear()
    paragraph = tf.paragraphs[0]
    paragraph.text = text
    paragraph.font.name = "Calibri"
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = rgb(COLORS[color])
    paragraph.line_spacing = line_spacing
    return tf


def add_card(slide, left, top, width, height):
    card = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    card.fill.solid()
    card.fill.fore_color.rgb = rgb(COLORS["card"])
    card.fill.transparency = 0.16
    card.line.color.rgb = rgb(COLORS["silver_dark"])
    card.line.transparency = 0.35
    return card


def build_pptx():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1
    slide1 = prs.slides.add_slide(blank)
    add_background(slide1)
    add_textbox(slide1, 0.7, 0.4, 6.0, 0.35, "L'OREAL LUXE | FRAGRANCE OF THE FUTURE", size=12, bold=True, color="silver_dark")
    add_textbox(slide1, 0.7, 0.75, 7.5, 1.0, "ScentOS", size=52, bold=True)
    add_textbox(slide1, 0.7, 1.45, 8.5, 0.9, "The Fragrance Operating System", size=33, bold=True)
    add_textbox(slide1, 0.7, 2.05, 10.0, 0.5, "From static perfume to adaptive luxury sensory intelligence.", size=18, color="silver")

    add_card(slide1, 0.7, 2.55, 6.3, 4.2)
    add_card(slide1, 6.95, 2.55, 5.7, 4.2)

    left_text = (
        "The Opportunity\n"
        "- Fragrance remains largely static while identity and context are dynamic.\n"
        "- Luxury consumers now expect personalization, emotional relevance, and smart experiences.\n"
        "- The next frontier is not a new bottle - it is an intelligent fragrance ecosystem.\n\n"
        "The Big Idea\n"
        "- A connected system that creates, diffuses, and evolves scent in real time.\n"
        "- Personalized by AI, worn as a device, and generated on demand.\n"
        "- Shift from signature perfume to signature scent intelligence."
    )
    add_textbox(slide1, 1.0, 2.85, 5.7, 3.8, left_text, size=14, line_spacing=1.35)

    right_text = (
        "Category Positioning\n"
        "- Luxury + AI + Wearable Hybrid\n"
        "- Personal Sensory Device\n"
        "- Fragrance as a platform, not a product\n\n"
        "Strategic Fit for L'Oreal Luxe\n"
        "- Personalization leadership in prestige beauty\n"
        "- Experience-first luxury model\n"
        "- Emotional consumer connection at scale\n"
        "- Tech-enabled differentiation with premium design language"
    )
    add_textbox(slide1, 7.25, 2.85, 5.2, 3.8, right_text, size=14, line_spacing=1.35)

    bar = slide1.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.9), Inches(11.95), Inches(0.45))
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(COLORS["accent_purple"])
    bar.fill.transparency = 0.15
    bar.line.fill.background()
    add_textbox(
        slide1,
        0.95,
        6.97,
        11.4,
        0.3,
        "L'Oreal Luxe can define the operating system for next-generation fragrance.",
        size=14,
        bold=True,
    )

    # Slide 2
    slide2 = prs.slides.add_slide(blank)
    add_background(slide2)
    add_textbox(slide2, 0.7, 0.55, 9.5, 0.8, "Three Products. One Intelligent Sensory Ecosystem.", size=38, bold=True)

    add_card(slide2, 0.7, 1.6, 3.95, 4.8)
    add_card(slide2, 4.78, 1.6, 3.95, 4.8)
    add_card(slide2, 8.86, 1.6, 3.77, 4.8)

    card1 = (
        "Fragrance Printer\n(Core Engine)\n"
        "- Smart blending of cartridge-based scent accords\n"
        "- Outputs:\n"
        "  * Wearable Scent Pin refill (primary)\n"
        "  * Travel Tube mini vial\n"
        "- On-demand production for less waste and higher precision"
    )
    add_textbox(slide2, 0.95, 1.95, 3.45, 4.2, card1, size=13, line_spacing=1.35)

    card2 = (
        "Wearable Scent Pin\n(Daily Interface)\n"
        "- Luxury micro-diffuser worn visibly or hidden\n"
        "- Continuous personal scent bubble\n"
        "- Dynamic diffusion by context\n"
        "- Refillable directly from printer"
    )
    add_textbox(slide2, 5.02, 1.95, 3.45, 4.2, card2, size=13, line_spacing=1.35)

    card3 = (
        "AI App + Fragrance Agent\n(Intelligence Layer)\n"
        "- Builds Signature Scent DNA\n"
        "- Mood-based generation\n"
        "- Multimodal input:\n"
        "  image, music, text, voice, memory\n"
        "- Creative co-pilot for scent exploration"
    )
    add_textbox(slide2, 9.08, 1.95, 3.35, 4.2, card3, size=13, line_spacing=1.35)

    strip = slide2.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.55), Inches(11.95), Inches(0.78))
    strip.fill.solid()
    strip.fill.fore_color.rgb = rgb(COLORS["accent_blue"])
    strip.fill.transparency = 0.2
    strip.line.fill.background()
    add_textbox(slide2, 0.95, 6.62, 3.0, 0.25, "CONTENT LAYER - NEW BEHAVIOR", size=11, bold=True, color="silver")
    add_textbox(
        slide2,
        0.95,
        6.85,
        11.3,
        0.35,
        "Scent as content: fragrance of a song, film, place, or memory - shareable and collectible luxury experiences.",
        size=13,
    )

    # Slide 3
    slide3 = prs.slides.add_slide(blank)
    add_background(slide3)
    add_textbox(slide3, 0.7, 0.55, 9.5, 0.8, "Why This Wins: Disruption, Defensibility, Growth", size=38, bold=True)

    add_card(slide3, 0.7, 1.6, 3.95, 4.45)
    add_card(slide3, 4.78, 1.6, 3.95, 4.45)
    add_card(slide3, 8.86, 1.6, 3.77, 4.45)

    col1 = (
        "Disruptive Differentiation\n"
        "- First Fragrance Operating System in luxury beauty\n"
        "- Integrated hardware + AI + content ecosystem\n"
        "- High switching costs via personalization memory\n"
        "- L'Oreal can own fragrance intelligence"
    )
    add_textbox(slide3, 0.95, 1.92, 3.45, 3.8, col1, size=13, line_spacing=1.35)

    col2 = (
        "Consumer & Brand Value\n"
        "- Hyper-personalized scent identity for every moment\n"
        "- Emotional value: mood support and memory replay\n"
        "- Premium convenience: always-on wearable fragrance\n"
        "- Reinforces innovation authority in beauty tech"
    )
    add_textbox(slide3, 5.02, 1.92, 3.45, 3.8, col2, size=13, line_spacing=1.35)

    col3 = (
        "Business Potential & Feasibility\n"
        "- Recurring revenue: cartridges, AI plans, scent drops\n"
        "- Scalable across maisons, markets, partnerships\n"
        "- On-demand model lowers inventory waste\n"
        "- Phased rollout: app -> printer -> wearable expansion"
    )
    add_textbox(slide3, 9.08, 1.92, 3.35, 3.8, col3, size=13, line_spacing=1.35)

    chips = [
        "Innovation: Category-Creating",
        "Feasibility: Phased + Modular",
        "Desirability: Emotional Relevance",
        "Business Potential: Recurring + Scalable",
        "Differentiation: Defensible Ecosystem",
    ]
    chip_x = [0.75, 3.1, 5.55, 8.0, 10.45]
    chip_w = [2.2, 2.3, 2.35, 2.35, 2.15]
    for i, chip in enumerate(chips):
        shape = slide3.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(chip_x[i]), Inches(6.15), Inches(chip_w[i]), Inches(0.6))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(COLORS["bg"])
        shape.line.color.rgb = rgb(COLORS["accent_purple"])
        shape.line.width = Pt(1.3)
        add_textbox(slide3, chip_x[i] + 0.08, 6.31, chip_w[i] - 0.16, 0.25, chip, size=9, color="silver")

    add_textbox(
        slide3,
        0.75,
        6.86,
        11.7,
        0.4,
        "From perfume as product to perfume as platform - the next chapter of luxury fragrance.",
        size=14,
        bold=True,
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    prs.save(str(PPTX_PATH))


def draw_pdf_background(c, width, height):
    c.setFillColor(colors.HexColor(COLORS["bg"]))
    c.rect(0, 0, width, height, fill=1, stroke=0)
    c.setFillColor(colors.Color(111 / 255, 66 / 255, 1, alpha=0.16))
    c.circle(width * 0.88, height * 1.05, 140, fill=1, stroke=0)
    c.setFillColor(colors.Color(58 / 255, 123 / 255, 1, alpha=0.13))
    c.circle(width * 0.05, height * 0.03, 170, fill=1, stroke=0)


def draw_title(c, text, y, size=30):
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", size)
    c.drawString(42, y, text)


def draw_wrapped_bullets(c, x, y, lines, font_size=10, leading=14, width_chars=58):
    c.setFont("Helvetica", font_size)
    c.setFillColor(colors.HexColor(COLORS["silver"]))
    cursor = y
    for line in lines:
        wrapped = wrap(line, width=width_chars)
        for idx, piece in enumerate(wrapped):
            prefix = "- " if idx == 0 else "  "
            c.drawString(x, cursor, f"{prefix}{piece}")
            cursor -= leading
    return cursor


def draw_card_pdf(c, x, y, w, h):
    c.setFillColor(colors.Color(42 / 255, 20 / 255, 88 / 255, alpha=0.84))
    c.roundRect(x, y, w, h, 10, fill=1, stroke=0)
    c.setStrokeColor(colors.HexColor(COLORS["silver_dark"]))
    c.setLineWidth(0.8)
    c.roundRect(x, y, w, h, 10, fill=0, stroke=1)


def build_pdf():
    width = 13.333 * 72
    height = 7.5 * 72
    c = canvas.Canvas(str(PDF_PATH), pagesize=(width, height))

    # Slide 1
    draw_pdf_background(c, width, height)
    c.setFillColor(colors.HexColor(COLORS["silver_dark"]))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(42, height - 30, "L'OREAL LUXE | FRAGRANCE OF THE FUTURE")
    draw_title(c, "ScentOS", height - 78, size=44)
    c.setFont("Helvetica-Bold", 24)
    c.setFillColor(colors.white)
    c.drawString(42, height - 110, "The Fragrance Operating System")
    c.setFillColor(colors.HexColor(COLORS["silver"]))
    c.setFont("Helvetica", 13)
    c.drawString(42, height - 132, "From static perfume to adaptive luxury sensory intelligence.")

    draw_card_pdf(c, 42, 70, 450, 290)
    draw_card_pdf(c, 504, 70, 414, 290)

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(58, 340, "The Opportunity")
    draw_wrapped_bullets(
        c,
        58,
        322,
        [
            "Fragrance remains largely static while identity and context are dynamic.",
            "Luxury consumers now expect personalization, emotional relevance, and smart experiences.",
            "The next frontier is not a new bottle; it is an intelligent fragrance ecosystem.",
        ],
        width_chars=64,
    )
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(58, 238, "The Big Idea")
    draw_wrapped_bullets(
        c,
        58,
        220,
        [
            "A connected system that creates, diffuses, and evolves scent in real time.",
            "Personalized by AI, worn as a device, and generated on demand.",
            "Shift from signature perfume to signature scent intelligence.",
        ],
        width_chars=64,
    )

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(520, 340, "Category Positioning")
    draw_wrapped_bullets(
        c,
        520,
        322,
        [
            "Luxury + AI + Wearable Hybrid",
            "Personal Sensory Device",
            "Fragrance as a platform, not a product",
        ],
        width_chars=50,
    )
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(520, 264, "Strategic Fit for L'Oreal Luxe")
    draw_wrapped_bullets(
        c,
        520,
        246,
        [
            "Personalization leadership in prestige beauty",
            "Experience-first luxury model",
            "Emotional consumer connection at scale",
            "Tech-enabled differentiation with premium design language",
        ],
        width_chars=50,
    )

    c.setFillColor(colors.HexColor(COLORS["accent_purple"]))
    c.roundRect(42, 24, 876, 26, 8, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(58, 33, "L'Oreal Luxe can define the operating system for next-generation fragrance.")
    c.showPage()

    # Slide 2
    draw_pdf_background(c, width, height)
    draw_title(c, "Three Products. One Intelligent Sensory Ecosystem.", height - 62, size=30)
    draw_card_pdf(c, 42, 78, 286, 348)
    draw_card_pdf(c, 338, 78, 286, 348)
    draw_card_pdf(c, 634, 78, 284, 348)

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(58, 406, "Fragrance Printer (Core Engine)")
    draw_wrapped_bullets(
        c,
        58,
        388,
        [
            "Smart blending of cartridge-based scent accords",
            "Outputs wearable pin refill and travel tube mini vial",
            "On-demand production for less waste and higher precision",
        ],
        width_chars=43,
    )

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(354, 406, "Wearable Scent Pin (Daily Interface)")
    draw_wrapped_bullets(
        c,
        354,
        388,
        [
            "Luxury micro-diffuser worn visibly or hidden",
            "Continuous personal scent bubble",
            "Dynamic diffusion by context and direct refill from printer",
        ],
        width_chars=43,
    )

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(650, 406, "AI App + Fragrance Agent")
    draw_wrapped_bullets(
        c,
        650,
        388,
        [
            "Builds Signature Scent DNA",
            "Mood-based generation",
            "Multimodal input: image, music, text, voice, memory",
            "Creative co-pilot for scent exploration",
        ],
        width_chars=40,
    )

    c.setFillColor(colors.HexColor(COLORS["accent_blue"]))
    c.roundRect(42, 28, 876, 40, 8, fill=1, stroke=0)
    c.setFillColor(colors.HexColor(COLORS["silver"]))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(58, 54, "CONTENT LAYER - NEW BEHAVIOR")
    c.setFont("Helvetica", 10)
    c.drawString(
        58,
        38,
        "Scent as content: fragrance of a song, film, place, or memory - shareable and collectible luxury experiences.",
    )
    c.showPage()

    # Slide 3
    draw_pdf_background(c, width, height)
    draw_title(c, "Why This Wins: Disruption, Defensibility, Growth", height - 62, size=30)
    draw_card_pdf(c, 42, 102, 286, 322)
    draw_card_pdf(c, 338, 102, 286, 322)
    draw_card_pdf(c, 634, 102, 284, 322)

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(58, 406, "Disruptive Differentiation")
    draw_wrapped_bullets(
        c,
        58,
        388,
        [
            "First Fragrance Operating System in luxury beauty",
            "Integrated hardware + AI + content ecosystem",
            "High switching costs via personalization memory",
            "L'Oreal can own fragrance intelligence",
        ],
        width_chars=43,
    )

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(354, 406, "Consumer & Brand Value")
    draw_wrapped_bullets(
        c,
        354,
        388,
        [
            "Hyper-personalized scent identity for every moment",
            "Emotional value: mood support and memory replay",
            "Premium convenience: always-on wearable fragrance",
            "Reinforces innovation authority in beauty tech",
        ],
        width_chars=43,
    )

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(650, 406, "Business Potential & Feasibility")
    draw_wrapped_bullets(
        c,
        650,
        388,
        [
            "Recurring revenue: cartridges, AI plans, scent drops",
            "Scalable across maisons, markets, and partnerships",
            "On-demand model lowers inventory waste",
            "Phased rollout: app to printer to wearable expansion",
        ],
        width_chars=40,
    )

    chips = [
        "Innovation: Category-Creating",
        "Feasibility: Phased + Modular",
        "Desirability: Emotional Relevance",
        "Business: Recurring + Scalable",
        "Differentiation: Defensible",
    ]
    x = 42
    for chip in chips:
        c.setStrokeColor(colors.HexColor(COLORS["accent_purple"]))
        c.setLineWidth(1)
        c.roundRect(x, 60, 170, 22, 7, fill=0, stroke=1)
        c.setFillColor(colors.HexColor(COLORS["silver"]))
        c.setFont("Helvetica", 8)
        c.drawString(x + 7, 69, chip)
        x += 176

    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(
        42,
        34,
        "From perfume as product to perfume as platform - the next chapter of luxury fragrance.",
    )
    c.save()


def main():
    build_pptx()
    build_pdf()
    print(f"Created: {PPTX_PATH}")
    print(f"Created: {PDF_PATH}")


if __name__ == "__main__":
    main()
