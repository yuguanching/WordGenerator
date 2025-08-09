from docxtpl import DocxTemplate
from docxtpl import InlineImage


tpl = DocxTemplate("abnormal_account_template.docx")
context = {}
name = "測試"

tpl.render(context)
tpl.save(f"{name}.docx")