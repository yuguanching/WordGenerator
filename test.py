import docx
import emoji
import re
from docx.document import Document as TDocument
from Tool.DocxExtension import list_number
from docxtpl import DocxTemplate


tag_temp_list = [[]] * 25

tag_temp_list[0].extend([1])
print(tag_temp_list)
