from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

NAVY = RGBColor(0x0B, 0x1F, 0x3A)
GOLD = RGBColor(0xE0, 0xB1, 0x3B)
CREAM = RGBColor(0xF7, 0xF2, 0xE7)
INK = RGBColor(0x1A, 0x1A, 0x1A)
MUTED = RGBColor(0x55, 0x5B, 0x6E)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

slide = prs.slides.add_slide(prs.slide_layouts[6])

bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
bg.line.fill.background()
bg.fill.solid()
bg.fill.fore_color.rgb = CREAM

accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.35), prs.slide_height)
accent.line.fill.background()
accent.fill.solid()
accent.fill.fore_color.rgb = GOLD

eyebrow = slide.shapes.add_textbox(Inches(0.85), Inches(0.55), Inches(11.5), Inches(0.4))
tf = eyebrow.text_frame
tf.margin_left = tf.margin_right = 0
p = tf.paragraphs[0]
r = p.add_run()
r.text = "NANCY DUARTE  /  RESONATE"
r.font.name = "Calibri"
r.font.size = Pt(14)
r.font.bold = True
r.font.color.rgb = MUTED

title = slide.shapes.add_textbox(Inches(0.85), Inches(0.95), Inches(11.5), Inches(1.1))
tf = title.text_frame
tf.margin_left = tf.margin_right = 0
p = tf.paragraphs[0]
r = p.add_run()
r.text = "The Storytelling Arc"
r.font.name = "Calibri"
r.font.size = Pt(44)
r.font.bold = True
r.font.color.rgb = NAVY

subtitle = slide.shapes.add_textbox(Inches(0.85), Inches(2.0), Inches(11.5), Inches(0.5))
tf = subtitle.text_frame
tf.margin_left = tf.margin_right = 0
p = tf.paragraphs[0]
r = p.add_run()
r.text = "Move your audience from where they are to where they need to be."
r.font.name = "Calibri"
r.font.size = Pt(18)
r.font.italic = True
r.font.color.rgb = MUTED

beats = [
    ("WHAT IS", "Anchor in the audience's current reality."),
    ("WHAT COULD BE", "Contrast it with a better future."),
    ("BIG IDEA", "One clear, audience-centered claim."),
    ("S.T.A.R. MOMENT", "Something They'll Always Remember."),
    ("CALL TO ACTION", "Invite them to cross the threshold."),
]

card_top = Inches(3.0)
card_height = Inches(3.4)
gutter = Inches(0.2)
left_margin = Inches(0.85)
usable = prs.slide_width - left_margin - Inches(0.5)
card_width = Emu(int((usable - gutter * (len(beats) - 1)) / len(beats)))

for i, (heading, body) in enumerate(beats):
    left = left_margin + Emu(int(i * (card_width + gutter)))

    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, card_top, card_width, card_height)
    card.adjustments[0] = 0.08
    card.fill.solid()
    card.fill.fore_color.rgb = NAVY
    card.line.fill.background()

    num_box = slide.shapes.add_textbox(left, card_top + Inches(0.25), card_width, Inches(0.7))
    tf = num_box.text_frame
    tf.margin_left = tf.margin_right = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"0{i+1}"
    r.font.name = "Calibri"
    r.font.size = Pt(36)
    r.font.bold = True
    r.font.color.rgb = GOLD

    head_box = slide.shapes.add_textbox(left + Inches(0.1), card_top + Inches(1.05), card_width - Inches(0.2), Inches(0.5))
    tf = head_box.text_frame
    tf.margin_left = tf.margin_right = 0
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = heading
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = CREAM

    body_box = slide.shapes.add_textbox(left + Inches(0.15), card_top + Inches(1.65), card_width - Inches(0.3), Inches(1.6))
    tf = body_box.text_frame
    tf.margin_left = tf.margin_right = 0
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = body
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.color.rgb = CREAM

footer = slide.shapes.add_textbox(Inches(0.85), Inches(6.85), Inches(11.5), Inches(0.4))
tf = footer.text_frame
tf.margin_left = tf.margin_right = 0
p = tf.paragraphs[0]
r = p.add_run()
r.text = "Contrast what is with what could be — again and again — until the new bliss feels inevitable."
r.font.name = "Calibri"
r.font.size = Pt(12)
r.font.italic = True
r.font.color.rgb = MUTED

prs.save("duarte-resonate-arc.pptx")
print("wrote duarte-resonate-arc.pptx")
