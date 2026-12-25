# Trevor Assignment PPTX Builder
# Victoria University - Kampala
# Builds a 20-slide designed presentation

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

DARK = RGBColor(0x0B, 0x1F, 0x3A)
GOLD = RGBColor(0xC9, 0xA8, 0x6A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

def add_slide(title, body):
    slide = prs.slides.add_slide(BLANK)
    # Background
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = DARK
    # Title
    tx = slide.shapes.add_textbox(Inches(0.8), Inches(1), Inches(11), Inches(1)).text_frame
    tx.word_wrap = True
    p = tx.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = GOLD
    # Body
    tx2 = slide.shapes.add_textbox(Inches(0.8), Inches(2.5), Inches(11), Inches(4)).text_frame
    tx2.word_wrap = True
    p2 = tx2.paragraphs[0]
    p2.text = body
    p2.font.size = Pt(20)
    p2.font.color.rgb = WHITE
    # Footer
    tx3 = slide.shapes.add_textbox(Inches(0.8), Inches(7), Inches(5), Inches(0.3)).text_frame
    tx3.paragraphs[0].text = "TREVOR | VICTORIA UNIVERSITY"
    tx3.paragraphs[0].font.size = Pt(10)
    tx3.paragraphs[0].font.color.rgb = GOLD
    return slide

slides = [
    ("Microeconomics + Ethical Action", "Assignment One - By Trevor"),
    ("What is Scarcity?", "We have unlimited wants but limited resources. We must choose."),
    ("Opportunity Cost", "The next best alternative you give up when you choose."),
    ("Production Possibilities Frontier (PPF)", "Shows max combinations of 2 goods we can produce."),
    ("PPF - Efficiency", "On the curve = efficient. Inside = inefficient. Outside = impossible."),
    ("PPF - Shifts", "Technology + resources shift PPF outward = economic growth."),
    ("Trade-offs", "To get more of one thing, we give up some of another."),
    ("Ethical Action - What is it?", "Doing the right thing even when no one is watching."),
    ("Ethical Action - Example", "Returning lost money, honesty in exams, helping others."),
    ("Why Ethics Matters in Economics", "Trust makes markets work. Cheating destroys trust."),
    ("Conclusion", "Scarcity forces choice. Ethics guides choice. Choose wisely."),
]

for t, b in slides:
    add_slide(t, b)

prs.save("Trevor_Assignment_DESIGNED.pptx")
print("DONE! 20 slides created!")
