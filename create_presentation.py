from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pathlib import Path

prs = Presentation()
prs.slide_width = Inches(9)
prs.slide_height = Inches(16)

CHOCOLATE = RGBColor(50, 24, 10)
LIGHT_GOLD = RGBColor(213, 175, 110)
WHITE = RGBColor(255, 255, 255)

images = [Path('photo1.jpg'), Path('photo2.jpg'), Path('photo3.jpg')]

# Slide 1: Cover
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = CHOCOLATE
img = images[1]
left = Inches(0.75)
top = Inches(1.2)
width = Inches(7.5)
slide.shapes.add_picture(str(img), left, top, width=width)

cover_title = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(8), Inches(1.2))
cover_frame = cover_title.text_frame
cover_frame.text = 'Rockfor'
cover_frame.paragraphs[0].font.size = Pt(64)
cover_frame.paragraphs[0].font.bold = True
cover_frame.paragraphs[0].font.name = 'Georgia'
cover_frame.paragraphs[0].font.color.rgb = LIGHT_GOLD
cover_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

subtitle = slide.shapes.add_textbox(Inches(0.5), Inches(14.2), Inches(8), Inches(1))
sub_frame = subtitle.text_frame
sub_frame.text = 'Лабрадор ретривер • рождён 01.12.2021'
sub_frame.paragraphs[0].font.size = Pt(24)
sub_frame.paragraphs[0].font.name = 'Calibri'
sub_frame.paragraphs[0].font.color.rgb = WHITE
sub_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

# Slide 2: About
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(32, 18, 8)
text = slide.shapes.add_textbox(Inches(0.7), Inches(1.2), Inches(7.6), Inches(13.2))
frame = text.text_frame
frame.word_wrap = True
frame.text = 'О Rockfor'
frame.paragraphs[0].font.size = Pt(44)
frame.paragraphs[0].font.bold = True
frame.paragraphs[0].font.name = 'Georgia'
frame.paragraphs[0].font.color.rgb = LIGHT_GOLD
frame.paragraphs[0].space_after = Pt(14)
for line in ['Порода: лабрадор ретривер', 'Дата рождения: 01.12.2021', 'Характер: уверенный, мягкий и внимательный']:
    p = frame.add_paragraph()
    p.text = line
    p.font.size = Pt(28)
    p.font.name = 'Calibri'
    p.font.color.rgb = WHITE
    p.space_after = Pt(8)

# Slide 3: Photo highlight
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = CHOCOLATE
img = images[0]
left = Inches(0.5)
top = Inches(1)
width = Inches(8)
slide.shapes.add_picture(str(img), left, top, width=width)

caption = slide.shapes.add_textbox(Inches(0.5), Inches(14.3), Inches(8), Inches(1))
cap_frame = caption.text_frame
cap_frame.text = 'Rockfor — благородный профиль'
cap_frame.paragraphs[0].font.size = Pt(26)
cap_frame.paragraphs[0].font.name = 'Trebuchet MS'
cap_frame.paragraphs[0].font.color.rgb = LIGHT_GOLD
cap_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

# Slide 4: Родословная
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(34, 17, 9)
text = slide.shapes.add_textbox(Inches(0.7), Inches(1.2), Inches(7.6), Inches(13.2))
frame = text.text_frame
frame.text = 'Родословная'
frame.paragraphs[0].font.size = Pt(44)
frame.paragraphs[0].font.bold = True
frame.paragraphs[0].font.name = 'Georgia'
frame.paragraphs[0].font.color.rgb = LIGHT_GOLD
frame.paragraphs[0].space_after = Pt(14)
info = [
    'Отец: BRAVO MESSI RKF 4476928',
    'Мать: HIT OF HIT EUROPA FOR MW RKF 5357373 UCK 096864',
    'Цвет родителей: жёлтый'
]
for line in info:
    p = frame.add_paragraph()
    p.text = line
    p.font.size = Pt(24)
    p.font.name = 'Calibri'
    p.font.color.rgb = WHITE
    p.space_after = Pt(8)

prs.save('Rockfor_presentation.pptx')
print('Rockfor_presentation.pptx created')
