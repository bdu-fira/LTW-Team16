import re
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

def md_to_docx(md_path, docx_path):
    doc = Document()
    
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
        
    in_table = False
    table_data = []
    
    for i, line in enumerate(lines):
        line = line.strip()
        if not line:
            continue
            
        # Handle headers
        if line.startswith('# '):
            p = doc.add_heading(line[2:], level=1)
        elif line.startswith('## '):
            p = doc.add_heading(line[3:], level=2)
        elif line.startswith('### '):
            p = doc.add_heading(line[4:], level=3)
        elif line.startswith('#### '):
            p = doc.add_heading(line[5:], level=4)
        
        # Handle lists
        elif line.startswith('* ') or line.startswith('- '):
            p = doc.add_paragraph(line[2:], style='List Bullet')
        elif re.match(r'^\d+\.\s', line):
            p = doc.add_paragraph(re.sub(r'^\d+\.\s', '', line), style='List Number')
            
        # Handle Tables
        elif line.startswith('|'):
            in_table = True
            if not line.replace('|', '').replace('-', '').strip():
                # Separator line
                continue
            cells = [cell.strip() for cell in line.split('|')[1:-1]]
            table_data.append(cells)
            
            # If next line is not a table, render the table
            if i + 1 == len(lines) or not lines[i+1].strip().startswith('|'):
                if table_data:
                    table = doc.add_table(rows=len(table_data), cols=len(table_data[0]))
                    table.style = 'Table Grid'
                    for row_idx, row_data in enumerate(table_data):
                        row = table.rows[row_idx]
                        for col_idx, cell_text in enumerate(row_data):
                            row.cells[col_idx].text = cell_text
                table_data = []
                in_table = False
                
        # Handle bold/italics in normal paragraphs or highlights
        else:
            if in_table: continue
            p = doc.add_paragraph()
            
            # Highlight attention placeholders
            if '[🔥 CHÚ Ý' in line or '[📌 CHÚ Ý' in line:
                run = p.add_run(line)
                run.bold = True
                run.font.color.rgb = RGBColor(255, 0, 0)
            elif line.startswith('**') and line.endswith('**'):
                p.add_run(line[2:-2]).bold = True
            elif line.startswith('*') and line.endswith('*'):
                p.add_run(line[1:-1]).italic = True
            else:
                # Basic inline bold regex parsing
                parts = re.split(r'(\*\*.*?\*\*)', line)
                for part in parts:
                    if part.startswith('**') and part.endswith('**'):
                        p.add_run(part[2:-2]).bold = True
                    else:
                        p.add_run(part)

    doc.save(docx_path)

if __name__ == '__main__':
    import sys
    md_file = sys.argv[1]
    docx_file = sys.argv[2]
    md_to_docx(md_file, docx_file)
    print("Done")
