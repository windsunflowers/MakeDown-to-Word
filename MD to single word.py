import os
import re
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_BREAK
 
def clear_document_body_thoroughly(doc):
 
    body = doc._element.body
    for element in list(body):
        if not element.tag.endswith('sectPr'):
            body.remove(element)
 
def add_table_borders(table):
    """
    【强制边框】手动给表格添加黑色实线边框。
    """
    tbl = table._tbl
    tblPr = tbl.tblPr
    old_borders = tblPr.find(qn('w:tblBorders'))
    if old_borders is not None:
        tblPr.remove(old_borders)
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'auto')
        tblBorders.append(border)
    tblPr.append(tblBorders)
 
def safe_set_style(obj, style_candidates, doc):
    """
    【智能样式匹配】尝试应用中文或英文样式名。
    """
    available_styles = {s.name for s in doc.styles}
    for style_name in style_candidates:
        if style_name in available_styles:
            try:
                obj.style = style_name
                return True
            except:
                pass
    return False
 
def apply_markdown_formatting(paragraph, text):
    """
    解析 Markdown 行内格式（如 **粗体**）。
    """
    pattern = re.compile(r'(\*\*(.+?)\*\*)')
    last_idx = 0
    for match in pattern.finditer(text):
        start, end = match.span()
        if start > last_idx:
            paragraph.add_run(text[last_idx:start])
        bold_content = match.group(2)
        run = paragraph.add_run(bold_content)
        run.bold = True
        last_idx = end
    if last_idx < len(text):
        paragraph.add_run(text[last_idx:])
 
class MarkdownToDocxParser:
    def __init__(self, doc, header_offset=0):
        self.doc = doc
        self.table_buffer = []
        # 标题偏移量：如果该文件本身已经是"二级标题"章节，
        # 那么文件内容里的 "# 标题" 应该自动降级为 "三级标题"
        self.header_offset = header_offset 
 
    def flush_table(self):
        """渲染表格"""
        if not self.table_buffer:
            return
        
        rows_data = []
        for line in self.table_buffer:
            content = line.strip().strip('|')
            cells = [c.strip() for c in content.split('|')]
            rows_data.append(cells)
        
        cleaned_rows = []
        for row in rows_data:
            is_separator = True
            for cell in row:
                if not re.match(r'^[\s\-:]+$', cell):
                    is_separator = False
                    break
            if not is_separator:
                cleaned_rows.append(row)
        
        if not cleaned_rows:
            self.table_buffer = []
            return
 
        max_cols = max(len(r) for r in cleaned_rows) if cleaned_rows else 0
        if max_cols == 0:
            self.table_buffer = []
            return
 
        table = self.doc.add_table(rows=len(cleaned_rows), cols=max_cols)
        safe_set_style(table, ['网格型', 'Grid Table', 'Table Grid', 'Light Grid'], self.doc)
        add_table_borders(table)
 
        for i, row_data in enumerate(cleaned_rows):
            row = table.rows[i]
            for j, text in enumerate(row_data):
                if j < len(row.cells):
                    row.cells[j].text = text
        
        self.doc.add_paragraph()
        self.table_buffer = []
 
    def parse_line(self, line):
        stripped = line.strip()
        
        if stripped.startswith('|'):
            self.table_buffer.append(stripped)
            return
        else:
            self.flush_table()
 
        if not stripped:
            return
 
        # --- 处理标题 (#) ---
        if stripped.startswith('#'):
            level = 0
            for char in stripped:
                if char == '#':
                    level += 1
                else:
                    break
            
            if 0 < level <= 9 and stripped[level] == ' ':
                content = stripped[level:].strip()
                p = self.doc.add_paragraph()
                
                # 计算实际标题层级：Markdown层级 + 偏移量
                # 例如：文件是Heading 2，内容里的Heading 1 就变成 Heading 3
                actual_level = min(level + self.header_offset, 9)
                
                style_candidates = [f'Heading {actual_level}', f'标题 {actual_level}', f'标题{actual_level}']
                if not safe_set_style(p, style_candidates, self.doc):
                    run = p.add_run(content)
                    run.bold = True
                    run.font.size = Pt(16 - actual_level)
                else:
                    p.add_run(content)
                return
 
        # --- 列表与正文 ---
        if stripped.startswith('- ') or stripped.startswith('* '):
            content = stripped[2:].strip()
            p = self.doc.add_paragraph()
            safe_set_style(p, ['List Bullet', 'List Paragraph', '列表段落'], self.doc)
            apply_markdown_formatting(p, content)
            return
 
        if re.match(r'^\d+\.\s', stripped):
            p = self.doc.add_paragraph()
            safe_set_style(p, ['List Number', 'List Paragraph', '列表段落'], self.doc)
            apply_markdown_formatting(p, stripped) 
            return
 
        p = self.doc.add_paragraph()
        safe_set_style(p, ['Normal', '正文'], self.doc)
        apply_markdown_formatting(p, stripped)
 
    def finish(self):
        self.flush_table()
 
 
def process_directory_recursive(current_path, doc, level=1):
    """
    递归遍历目录，将内容合并到 doc 中。
    level 1 = Word 中的 Heading 1
    """
    try:
        # 获取当前目录下所有条目并排序，保证顺序一致
        entries = sorted(os.listdir(current_path))
    except OSError:
        return
 
    # 分离文件夹和文件
    dirs = []
    files = []
    for entry in entries:
        full_path = os.path.join(current_path, entry)
        if os.path.isdir(full_path):
            dirs.append((entry, full_path))
        elif entry.endswith('.md'):
            files.append((entry, full_path))
 
    # --- 策略：先处理子文件夹(API/模块)，再处理单独的文件(类) ---
    
    # 1. 处理子文件夹
    for dirname, dirpath in dirs:
        print(f" > 进入文件夹: {dirname}")
        
        # 在添加一级标题（文件夹名）前，插入分页符
        if level == 1 and len(doc.paragraphs) > 0:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
 
        # 添加文件夹名作为标题
        p = doc.add_paragraph()
        style_candidates = [f'Heading {level}', f'标题 {level}', f'标题{level}']
        
        if safe_set_style(p, style_candidates, doc):
            p.add_run(dirname)
        else:
            run = p.add_run(dirname)
            run.bold = True
            run.font.size = Pt(20) # 文件夹标题更大一点
 
        # 递归处理子文件夹的内容
        # 子内容的基础层级 + 1 (例如：文件夹是Heading 1，里面的文件就是Heading 2)
        process_directory_recursive(dirpath, doc, level + 1)
 
    # 2. 处理文件
    for filename, filepath in files:
        print(f"   + 添加文件: {filename}")
        
        # 添加文件名作为标题
        # 根目录下的文件是 Level 1 (Heading 1)，子目录下的文件是 Level 2, 3...
        # 只有当 level > 1 时（即在子文件夹里），我们才把文件名当作小节标题
        # 或者根目录文件也作为标题？通常合并文档最好都加标题。
        
        # 在添加一级标题前，插入分页符（除了文档开头）
        if level == 1 and len(doc.paragraphs) > 0:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
 
        p = doc.add_paragraph()
        title_text = os.path.splitext(filename)[0]
        style_candidates = [f'Heading {level}', f'标题 {level}', f'标题{level}']
        
        if safe_set_style(p, style_candidates, doc):
            p.add_run(title_text)
        else:
            run = p.add_run(title_text)
            run.bold = True
            run.font.size = Pt(18)
 
        # 读取并解析内容
        # 传入 header_offset=level，意味着如果文件名是 Heading 1，内容里的 # 就变成 Heading 2
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                content_lines = f.readlines()
            
            parser = MarkdownToDocxParser(doc, header_offset=level)
            for line in content_lines:
                parser.parse_line(line)
            parser.finish()
        except Exception as e:
            print(f"读取文件失败: {e}")
 
 
def merge_markdown_to_single_docx(source_root, template_path, output_dir):
    if not os.path.exists(template_path):
        print(f"错误：找不到模板文件 {template_path}")
        return
 
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
 
    output_filename = "Gaeaway API Documentation.docx"
    output_path = os.path.join(output_dir, output_filename)
 
    print(f"--- 开始合并转换 ---")
    print(f"源目录: {source_root}")
    print(f"目标文件: {output_path}")
 
    # 1. 加载模板并清空
    target_doc = Document(template_path)
    clear_document_body_thoroughly(target_doc)
 
    # 2. 递归处理
    # 根目录的内容作为 Level 1 开始处理
    process_directory_recursive(source_root, target_doc, level=1)
 
    # 3. 保存
    try:
        target_doc.save(output_path)
        print(f"合并完成！已保存到: {output_path}")
    except Exception as e:
        print(f"保存失败: {e}")
        print("请检查文件是否被占用。")
 
# --- 配置路径 ---
SOURCE_DIR = ""
TEMPLATE_FILE = ""
OUTPUT_DIR = ""
 
if __name__ == "__main__":
    merge_markdown_to_single_docx(SOURCE_DIR, TEMPLATE_FILE, OUTPUT_DIR)