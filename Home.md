Welcome to the python_docx_project wiki!
def insert_paragraph_after(paragraphs, idx, text=None):
    next_paragraph_idx = idx + 1
    if idx == len(paragraphs):
        return document.add_paragraph(text)
    next_paragraph = paragraphs[next_paragraph_idx]
    return next_paragraph.insert_paragraph_before(text)

from docx.enum.style import WD_STYLE_TYPE
from docx import *

document = Document()
styles = document.styles

#生成所有表样式
for s in styles:
    if s.type == WD_STYLE_TYPE.TABLE:
        document.add_paragraph("Table style is :  "+ s.name)
        document.add_table(3,3, style = s)
        document.add_paragraph("\n")

document.save('demo2.docx')

document = Document(file_path)

hash_context = {"设备配置：":equipment, "配置信息：":config, "测试步骤: ":test_step}

paragraphs = list(document.paragraphs)
for idx, paragraph in enumerate(paragraphs):
    if paragraph.text in hash_context:
        insert_paragraph_after(paragraphs, idx, hash_context[paragraph.text])