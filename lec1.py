from docx import Document
from docx.shared import Inches

# 创建 Word 文档
doc = Document()

# 添加标题
doc.add_heading('Python Word 教学示例', level=1)

# 添加段落
p = doc.add_paragraph()
p.add_run('这是普通文本。\n')
p.add_run('这是加粗文本。').bold = True

# 添加二级标题
doc.add_heading('1. 学生信息', level=2)

# 添加表格
table = doc.add_table(rows=1, cols=3)
table.style = 'Table Grid'

header = table.rows[0].cells
header[0].text = '姓名'
header[1].text = '年龄'
header[2].text = '成绩'

students = [
    ('张三', '18', '95'),
    ('李四', '19', '88'),
    ('王五', '18', '92')
]

for student in students:
    row = table.add_row().cells
    for i, value in enumerate(student):
        row[i].text = value

# 添加分页
doc.add_page_break()

# 第二页
doc.add_heading('2. 课程说明', level=2)

doc.add_paragraph(
    '本课程介绍 Python 自动化办公技术，'
    '包括 Word、Excel、PDF 等文件处理。'
)

# 添加图片（图片文件需存在）
# doc.add_picture('logo.png', width=Inches(2))

# 保存
doc.save('教学示例.docx')

print("Word文档生成成功")
