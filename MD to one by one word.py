import os
import re
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
 
def clear_document_body_thoroughly(doc):
   
    body = doc._element.body
    for element in list(body):
        if not element.tag.endswith('sectPr'):
            body.remove(element)
 
def add_table_borders(table):
    """
    【强制边框】
    手动给表格添加全边框 (用于解决模板样式不带边框的问题)。
    直接操作 XML 确保生效。
    """
    tbl = table._tbl
    tblPr = tbl.tblPr
    
    # 移除旧的边框定义（如果有），防止冲突
    old_borders = tblPr.find(qn('w:tblBorders'))
    if old_borders is not None:
        tblPr.remove(old_borders)
        
    # 创建新的边框容器
    tblBorders = OxmlElement('w:tblBorders')
    
    # 定义 6 个方向的边框 (上、下、左、右、内部横线、内部竖线)
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single') # 单实线
        border.set(qn('w:sz'), '4')       # 宽度 (4 = 0.5pt)
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'auto') # 自动颜色(通常是黑)
        tblBorders.append(border)
    
    tblPr.append(tblBorders)
 
def safe_set_style(obj, style_candidates, doc):
    """
    【智能样式匹配】
    尝试应用样式。如果模板里是中文"标题 1"，就用中文；如果是"Heading 1"，就用英文。
    """
    # 获取模板里所有可用的样式名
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
    解析简单的 Markdown 行内格式（目前支持 **粗体**）
    """
    # 正则匹配 **bold**
    # 模式说明：捕获 **里面的内容**
    pattern = re.compile(r'(\*\*(.+?)\*\*)')
    
    last_idx = 0
    for match in pattern.finditer(text):
        start, end = match.span()
        
        # 1. 添加 ** 之前的普通文本
        if start > last_idx:
            paragraph.add_run(text[last_idx:start])
        
        # 2. 添加 ** 里面的粗体文本
        bold_content = match.group(2)
        run = paragraph.add_run(bold_content)
        run.bold = True
        
        last_idx = end
    
    # 3. 添加剩余的文本
    if last_idx < len(text):
        paragraph.add_run(text[last_idx:])
 
class MarkdownToDocxParser:
    def __init__(self, doc):
        self.doc = doc
        self.table_buffer = [] # 用于暂存表格行
        self.in_code_block = False
 
    def flush_table(self):
        """将暂存的表格行渲染进 Word"""
        if not self.table_buffer:
            return
 
        # 1. 解析表格数据
        rows_data = []
        for line in self.table_buffer:
            # 去除首尾的 |
            content = line.strip().strip('|')
            # 分割单元格
            cells = [c.strip() for c in content.split('|')]
            rows_data.append(cells)
        
        # 2. 过滤分隔行 (例如 |---|---| 或 |:---|)
        cleaned_rows = []
        for row in rows_data:
            # 只要这一行里有字母或数字，就不是分隔行
            # 如果全是 - 或 : 或 空格，那就是分隔行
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
 
        # 3. 创建 Word 表格
        # 计算最大列数
        max_cols = max(len(r) for r in cleaned_rows) if cleaned_rows else 0
        if max_cols == 0:
            self.table_buffer = []
            return
 
        table = self.doc.add_table(rows=len(cleaned_rows), cols=max_cols)
        
        # 尝试应用好看的表格样式 (如果模板有)
        safe_set_style(table, ['网格型', 'Grid Table', 'Table Grid', 'Light Grid'], self.doc)
        
        # 【关键修改】强制添加边框，确保表格可见
        add_table_borders(table)
 
        # 4. 填充数据
        for i, row_data in enumerate(cleaned_rows):
            row = table.rows[i]
            for j, text in enumerate(row_data):
                if j < len(row.cells):
                    row.cells[j].text = text
        
        # 在表格后加个空行，防止紧贴
        self.doc.add_paragraph()
        
        # 清空缓冲区
        self.table_buffer = []
 
    def parse_line(self, line):
        stripped = line.strip()
        
        # --- 处理表格 ---
        # 如果行以 | 开头并以 | 结尾（容错），或者是表格的中间行
        if stripped.startswith('|'):
            self.table_buffer.append(stripped)
            return
        else:
            # 遇到非表格行，先结算之前的表格
            self.flush_table()
 
        if not stripped:
            return # 跳过空行
 
        # --- 处理标题 (#) ---
        # 匹配 # 加上空格
        if stripped.startswith('#'):
            level = 0
            for char in stripped:
                if char == '#':
                    level += 1
                else:
                    break
            
            # Markdown 标题只支持 1-6 级
            if 0 < level <= 9 and stripped[level] == ' ':
                content = stripped[level:].strip()
                p = self.doc.add_paragraph()
                # 尝试匹配中文或英文标题样式
                style_candidates = [f'Heading {level}', f'标题 {level}', f'标题{level}']
                if not safe_set_style(p, style_candidates, self.doc):
                    # 如果没找到样式，就手动加粗加大作为兜底
                    run = p.add_run(content)
                    run.bold = True
                    run.font.size = Pt(18 - level) # 简单递减字号
                else:
                    # 找到了样式，只填内容
                    p.add_run(content)
                return
 
        # --- 处理无序列表 (- 或 *) ---
        if stripped.startswith('- ') or stripped.startswith('* '):
            content = stripped[2:].strip()
            p = self.doc.add_paragraph()
            # 尝试应用列表样式
            safe_set_style(p, ['List Bullet', 'List Paragraph', '列表段落'], self.doc)
            apply_markdown_formatting(p, content)
            return
 
        # --- 处理有序列表 (1. ) ---
        # 简单的正则匹配数字开头
        if re.match(r'^\d+\.\s', stripped):
            # 找到第一个空格的位置
            dot_index = stripped.find('.')
            content = stripped[dot_index+1:].strip()
            p = self.doc.add_paragraph()
            safe_set_style(p, ['List Number', 'List Paragraph', '列表段落'], self.doc)
            apply_markdown_formatting(p, stripped) 
            return
 
        # --- 普通段落 ---
        p = self.doc.add_paragraph()
        # 尝试应用正文样式
        safe_set_style(p, ['Normal', '正文'], self.doc)
        apply_markdown_formatting(p, stripped)
 
    def finish(self):
        """处理文件末尾可能遗留的表格"""
        self.flush_table()
 
def convert_md_recursive(source_root, template_path, output_root):
    if not os.path.exists(template_path):
        print(f"错误：找不到模板文件 {template_path}")
        return
 
    print(f"--- 开始 MD -> Word 转换 ---")
    
    total_processed_count = 0  # 初始化计数器
 
    for current_root, dirs, files in os.walk(source_root):
        rel_path = os.path.relpath(current_root, source_root)
        target_dir = os.path.join(output_root, rel_path)
        
        if not os.path.exists(target_dir):
            os.makedirs(target_dir)
 
        for filename in files:
            # 只处理 .md 文件
            if filename.endswith(".md"):
                source_file_path = os.path.join(current_root, filename)
                # 输出文件名改为 .docx
                output_filename = os.path.splitext(filename)[0] + ".docx"
                output_file_path = os.path.join(target_dir, output_filename)
                
                print(f"处理: {os.path.join(rel_path, filename)} -> {output_filename}")
                
                try:
                    # 1. 读取 MD 内容 (UTF-8)
                    with open(source_file_path, 'r', encoding='utf-8') as f:
                        md_lines = f.readlines()
 
                    # 2. 准备 Word
                    target_doc = Document(template_path)
                    clear_document_body_thoroughly(target_doc)
                    
                    # 3. 解析并写入
                    parser = MarkdownToDocxParser(target_doc)
                    for line in md_lines:
                        parser.parse_line(line)
                    parser.finish() # 别忘了收尾
 
                    # 4. 保存
                    target_doc.save(output_file_path)
                    print(f"成功")
                    total_processed_count += 1 # 计数加一
 
                except Exception as e:
                    print(f"失败: {e}")
 
    # 打印最终统计结果
    print(f"\n--- 全部完成，共成功生成/修改了 {total_processed_count} 个文件 ---")
 
# --- 配置路径 ---
SOURCE_DIR = ""
TEMPLATE_FILE = ""
OUTPUT_DIR = ""
 
if __name__ == "__main__":
    convert_md_recursive(SOURCE_DIR, TEMPLATE_FILE, OUTPUT_DIR)