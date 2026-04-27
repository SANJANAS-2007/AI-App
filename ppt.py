import json, sys, requests, io
from io import BytesIO
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def set_slide_background_and_color(slide, theme):
    background = slide.background
    fill = background.fill
    fill.solid()
    theme_lower = theme.lower()
    
    if "dark" in theme_lower:
        fill.fore_color.rgb = RGBColor(30, 30, 30)
        return RGBColor(255, 255, 255), RGBColor(70, 70, 70)
    elif "corporate" in theme_lower or "business" in theme_lower or "blue" in theme_lower:
        fill.fore_color.rgb = RGBColor(10, 37, 64)
        return RGBColor(255, 255, 255), RGBColor(52, 152, 219)
    elif "nature" in theme_lower or "green" in theme_lower:
        fill.fore_color.rgb = RGBColor(230, 242, 235)
        return RGBColor(20, 40, 20), RGBColor(34, 139, 34)
    else:
        fill.fore_color.rgb = RGBColor(245, 245, 245)
        return RGBColor(0, 0, 0), RGBColor(180, 180, 180)

def run():
    theme = sys.argv[1] if len(sys.argv) > 1 else "Minimalist"
    font_style = sys.argv[2] if len(sys.argv) > 2 else "Verdana"
    
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    
    try:
        with open('slides_data.json', 'r', encoding='utf-8') as f:
            slides = json.load(f)
    except FileNotFoundError:
        print("Data file not found")
        return

    total_slides = len(slides)

    for i, data in enumerate(slides):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        url = data.get('image_url')
        txt_color, border_color = set_slide_background_and_color(slide, theme)

        # Draw Constant Border
        margin = Inches(0.2)
        border = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, margin, margin, 
            prs.slide_width - (2 * margin), prs.slide_height - (2 * margin)
        )
        border.fill.background()
        border.line.color.rgb = border_color
        border.line.width = Pt(8)

        if i == 0: # Title Slide
            t_box = slide.shapes.add_textbox(Inches(1.0), Inches(2.5), prs.slide_width - Inches(2.0), Inches(3.0))
            tf = t_box.text_frame
            tf.word_wrap = True 
            p = tf.paragraphs[0]
            title_text = data.get('title', 'Presentation Title').upper()
            p.text = title_text
            p.alignment = PP_ALIGN.CENTER
            p.font.name = font_style
            p.font.bold = True
            p.font.color.rgb = txt_color
            # Font Scaling
            p.font.size = Pt(38) if len(title_text) > 50 else Pt(60)

        elif i == total_slides - 1: # End Slide
            t_box = slide.shapes.add_textbox(0, Inches(3.0), prs.slide_width, Inches(1.5))
            p = t_box.text_frame.paragraphs[0]
            p.text = "Thank You"
            p.alignment = PP_ALIGN.CENTER
            p.font.name = font_style
            p.font.size = Pt(65)
            p.font.bold = True
            p.font.color.rgb = txt_color

        else: # Middle Slides
            t_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12), Inches(1))
            p = t_box.text_frame.paragraphs[0]
            p.text = data.get('title', 'Slide')
            p.font.name = font_style
            p.font.bold = True
            p.font.color.rgb = txt_color
            p.font.size = Pt(36) if len(p.text) < 40 else Pt(28)

            c_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.6), Inches(7.0), Inches(5))
            ctf = c_box.text_frame
            ctf.word_wrap = True
            
            raw_points = data.get('content_points', [])
            points = raw_points if isinstance(raw_points, list) else [pt for pt in str(raw_points).split('\n') if pt.strip()]

            for i_pt, pt in enumerate(points[:4]):
                clean_text = pt.lstrip('- •*1234567890.').strip()
                if not clean_text: continue
                p = ctf.paragraphs[0] if i_pt == 0 else ctf.add_paragraph()
                p.text = f"• {clean_text}"
                p.font.name = font_style
                p.font.color.rgb = txt_color
                p.font.size = Pt(18) if len(clean_text) > 100 else Pt(22)
                p.space_after = Pt(10) 

            if url:
                try:
                    img_data = BytesIO(requests.get(url, timeout=10).content)
                    left, top, width = Inches(8.2), Inches(1.8), Inches(4.5)
                    picture = slide.shapes.add_picture(img_data, left, top, width=width)
                    if picture.height > Inches(5.0):
                        picture.height = Inches(5.0)
                except: pass

    prs.save("output.pptx")
    print("Success")

if __name__ == "__main__": run()