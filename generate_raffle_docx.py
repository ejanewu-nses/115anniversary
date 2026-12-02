import docx
from docx.shared import Inches, Pt, RGBColor, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
import json

with open('raffle_members.json', 'r', encoding='utf-8') as f:
    members = json.load(f)

# 2 blank backup tickets for VIP / on-site extras (158 + 2 = 160 = 20 A4 pages)
backup_tickets = [
    {
        'id': 158 + i,
        'category': 'guest',
        'category_name': '貴賓／志工專用',
        'seat_str': '現場加碼',
        'name': '＿＿＿＿＿＿',
        'role': '貴賓',
        'title': '現場備用摸彩券',
        'display_label': f'現場備用券 {i:02d}'
    }
    for i in range(1, 3)
]
all_tickets = members + backup_tickets

doc = docx.Document()

# Page setup: A4, 5mm margins for maximum ticket area and no unwanted page break
section = doc.sections[0]
section.page_width = Mm(210)
section.page_height = Mm(297)
section.top_margin = Mm(5)
section.bottom_margin = Mm(5)
section.left_margin = Mm(5)
section.right_margin = Mm(5)

def set_cell_border(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(r'''
        <w:tcBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:top w:val="dashed" w:sz="14" w:space="0" w:color="DC2626"/>
            <w:left w:val="dashed" w:sz="14" w:space="0" w:color="DC2626"/>
            <w:bottom w:val="dashed" w:sz="14" w:space="0" w:color="DC2626"/>
            <w:right w:val="dashed" w:sz="14" w:space="0" w:color="DC2626"/>
        </w:tcBorders>
    ''')
    tcPr.append(tcBorders)

def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'''
        <w:tcMar xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:top w:w="{top}" w:type="dxa"/>
            <w:bottom w:w="{bottom}" w:type="dxa"/>
            <w:left w:w="{left}" w:type="dxa"/>
            <w:right w:w="{right}" w:type="dxa"/>
        </w:tcMar>
    ''')
    tcPr.append(tcMar)

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:fill="{color_hex}"/>')
    tcPr.append(shd)

# 8 tickets per page (2 columns x 4 rows)
TICKETS_PER_PAGE = 8
num_pages = (len(all_tickets) + TICKETS_PER_PAGE - 1) // TICKETS_PER_PAGE

for page_idx in range(num_pages):
    if page_idx > 0:
        doc.add_page_break()
    
    page_tickets = all_tickets[page_idx * TICKETS_PER_PAGE : (page_idx + 1) * TICKETS_PER_PAGE]
    table = doc.add_table(rows=4, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    for row in table.rows:
        row.height = Mm(71.5)
        for cell in row.cells:
            cell.width = Mm(99)

    for i in range(8):
        r_idx = i // 2
        c_idx = i % 2
        cell = table.cell(r_idx, c_idx)
        set_cell_border(cell)
        set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
        
        if i < len(page_tickets):
            t = page_tickets[i]
            # Background shade
            if t['category'] == 'kindergarten':
                set_cell_shading(cell, 'FFF1F2')
            elif t['category'] == 'staff':
                set_cell_shading(cell, 'F0FDF4')
            elif t['category'] == 'guest':
                set_cell_shading(cell, 'FAF5FF')
            else:
                set_cell_shading(cell, 'FEFCE8')

            # 1. 頂部大會抬頭 (精簡極窄)
            p1 = cell.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(1)
            run1 = p1.add_run('南興國小 115學年度校慶運動大會 ｜ 🧧 全校大摸彩券')
            run1.font.name = '微軟正黑體'
            run1.font.size = Pt(8.5)
            run1.font.bold = True
            run1.font.color.rgb = RGBColor(185, 28, 28)

            # 2. 班級座號 (特大醒目 15pt 粗體)
            p2 = cell.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(1)
            
            sub_info = f"【 {t['category_name']}"
            if t['category'] == 'staff':
                sub_info += f" ｜ {t['title']} 】"
            elif t['category'] != 'guest':
                sub_info += f" ｜ 座號 {t['seat_str']} 號 】"
            else:
                sub_info += " ｜ 現場同樂 】"
            
            run2 = p2.add_run(sub_info)
            run2.font.name = '微軟正黑體'
            run2.font.size = Pt(15)
            run2.font.bold = True
            run2.font.color.rgb = RGBColor(17, 24, 39)

            # 3. 姓名 (滿版超大 38pt 標楷體，長官伸手一抽出秒看懂！)
            p3 = cell.add_paragraph()
            p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p3.paragraph_format.space_before = Pt(1)
            p3.paragraph_format.space_after = Pt(1)
            run3 = p3.add_run(t['name'])
            run3.font.name = '標楷體'
            run3.font.size = Pt(38)
            run3.font.bold = True
            run3.font.color.rgb = RGBColor(0, 0, 0)

            # 4. 底部備註
            p4 = cell.add_paragraph()
            p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p4.paragraph_format.space_before = Pt(0)
            p4.paragraph_format.space_after = Pt(0)
            run4 = p4.add_run('✂️ 請沿虛線裁切 ｜ 投入摸彩箱 ｜ 人人有獎')
            run4.font.name = '微軟正黑體'
            run4.font.size = Pt(7.5)
            run4.font.color.rgb = RGBColor(156, 163, 175)

out_file = '115學年度南興國小校慶大摸彩券套印名冊(158人完整版).docx'
doc.save(out_file)
print(f'Saved updated {out_file} successfully!')
