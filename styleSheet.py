from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.document import Document as TDocument
from docx.styles import style
from docx.styles.styles import Styles


def render_docx(document: TDocument) -> None:
    document.styles["Normal"].font.name = "標楷體"
    document.styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    document.styles["Normal"].paragraph_format.alignment = 0

    styles = document.styles

    style_title_1: style._ParagraphStyle = styles.add_style("Self Def Title 1", 1)
    # style_title_1.base_style = styles["Title"]
    style_title_1.font.name = "標楷體"  # 這行一定要在下一行的前面, 否則會報錯
    style_title_1._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    style_title_1.font.color.rgb = RGBColor(0, 0, 0)
    style_title_1.font.size = Pt(20)
    style_title_1.paragraph_format.alignment = 1
    style_title_1.font.bold = True

    style_heading_1: style._ParagraphStyle = styles.add_style("Self Def Heading 1", 1)
    # style_heading_1.base_style = styles["Heading 1"]
    style_heading_1.font.name = "標楷體"
    style_heading_1.font.bold = True
    style_heading_1._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    style_heading_1.font.color.rgb = RGBColor(0, 0, 0)
    style_heading_1.font.size = Pt(18)
    style_heading_1.paragraph_format.alignment = 3

    style_heading_2: style._ParagraphStyle = styles.add_style("Self Def Heading 2", 1)
    # style_heading_2.base_style = styles["Heading 2"]
    style_heading_2.font.name = "標楷體"
    style_heading_2._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    style_heading_2.font.color.rgb = RGBColor(0, 0, 0)
    style_heading_2.font.size = Pt(18)
    style_heading_2.font.bold = True
    style_heading_2.paragraph_format.alignment = 3

    style_normal_text: style._ParagraphStyle = styles.add_style(
        "Self Def Normal Text", 1
    )
    style_normal_text.font.name = "標楷體"
    style_normal_text._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    style_normal_text.font.color.rgb = RGBColor(0, 0, 0)
    style_normal_text.font.size = Pt(18)
    style_normal_text.paragraph_format.left_indent = Cm(1.75)
    style_normal_text.paragraph_format.alignment = 3
    style_normal_text.paragraph_format.line_spacing = Cm(1.25)
    style_normal_text.paragraph_format.space_before = 0

    style_hyperLink: style._ParagraphStyle = styles.add_style("Self Def Hyperlink", 1)
    style_hyperLink.base_style = styles["Self Def Normal Text"]
    style_hyperLink.font.underline = True

    custom_list_number = document.styles["List Number"]
    custom_list_number.font.name = "標楷體"
    custom_list_number._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    custom_list_number.font.size = Pt(18)
    custom_list_number.paragraph_format.alignment = 3
    custom_list_number.font.bold = True
    custom_list_number.paragraph_format.space_after = 0

    custom_list_number3 = styles.add_style("Posts List Number", 1)
    custom_list_number3.base_style = document.styles["List Number 3"]
    custom_list_number3.font.name = "標楷體"
    custom_list_number3._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    custom_list_number3.font.size = Pt(18)
    custom_list_number3.font.bold = False
    custom_list_number3.paragraph_format.alignment = 3

    custom_list_number2 = document.styles["List Number 2"]
    custom_list_number2.font.size = Pt(18)
    custom_list_number2.paragraph_format.alignment = 3
    custom_list_number2.font.name = "標楷體"
    custom_list_number2._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    custom_list_number2.paragraph_format.line_spacing = Cm(1.25)
