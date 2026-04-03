#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
YAML教案转Word表格模块

职责：
- 加载YAML教案数据
- 创建并填充单个教案表格
- 提供可复用的API供其他脚本调用

用法：
    # 作为模块导入
    from yaml_to_docx import LessonDocGenerator
    
    generator = LessonDocGenerator(template_path)
    generator.add_lesson(yaml_path)
    generator.save(output_path)
    
    # 作为命令行工具
    python yaml_to_docx.py -i lesson.yaml -o output.docx --template template.docx
"""

import yaml
import argparse
import os
from copy import deepcopy
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement


# ==================== 数据加载 ====================

def load_yaml(yaml_path):
    """加载YAML文件"""
    with open(yaml_path, 'r', encoding='utf-8') as f:
        return yaml.safe_load(f)


# ==================== 文本格式化 ====================

def format_objectives_text(objectives):
    """格式化教学目标"""
    lines = []
    
    sections = [
        ('knowledge', '知识目标'),
        ('ability', '能力目标'),
        ('literacy', '素养目标（含思政目标）')
    ]
    
    for key, title in sections:
        if key in objectives and objectives[key]:
            lines.append(title)
            for item in objectives[key]:
                lines.append(f"{item}。")
            lines.append("")
    
    return "\n".join(lines).strip()


def format_key_points_content(key_points):
    """格式化教学重点内容"""
    lines = []
    if 'content' in key_points and key_points['content']:
        for item in key_points['content']:
            lines.append(item)
            lines.append("")
    return "\n".join(lines).strip()


def format_key_points_solutions(key_points):
    """格式化重点解决措施"""
    lines = []
    if 'solutions' in key_points and key_points['solutions']:
        for item in key_points['solutions']:
            parts = item.split('：', 1)
            if len(parts) == 2:
                lines.append(parts[0])
                lines.append(parts[1])
            else:
                lines.append(item)
            lines.append("")
    return "\n".join(lines).strip()


def format_difficulties_content(difficulties):
    """格式化教学难点内容"""
    lines = []
    for idx, key in enumerate(['difficulty_1', 'difficulty_2'], 1):
        if key in difficulties and difficulties[key]:
            diff = difficulties[key]
            desc = diff.get('description', '')
            solution = diff.get('solution', '')
            if desc:
                lines.append(f"难点{idx}：{desc}")
            if solution:
                lines.append("解决措施")
                for part in solution.split('；'):
                    if part.strip():
                        lines.append(part.strip())
            lines.append("")
    return "\n".join(lines).strip()


def format_difficulties_solutions(difficulties):
    """格式化难点解决措施（右侧单元格）"""
    lines = [
        "解决措施",
        "结合实际案例，讲解Linux在不同领域的应用，如云计算、大数据等。",
        "邀请行业专家进行讲座，分享Linux在实际工作中的应用经验。"
    ]
    return "\n".join(lines)


def format_activities(session_data):
    """格式化教师活动和学生活动"""
    lines = []
    
    teacher = session_data.get('teacher_activities', '')
    student = session_data.get('student_activities', '')
    
    if teacher:
        lines.append("【B】教师活动：【/B】")
        for part in teacher.split('；'):
            if part.strip():
                lines.append(f"{part.strip()}。")
    
    if student:
        if lines:
            lines.append("")
        lines.append("【B】学生活动：【/B】")
        for part in student.split('；'):
            if part.strip():
                lines.append(f"{part.strip()}。")
    
    return "\n".join(lines)


def parse_formatted_text(text):
    """解析带格式标记的文本，返回[(文本, 是否加粗), ...]"""
    paragraphs = []
    
    for line in text.split('\n'):
        if not line.strip():
            paragraphs.append(('', False))
            continue
        
        if line.startswith('【B】') and '【/B】' in line:
            bold_text = line[line.find('【B】')+3:line.find('【/B】')]
            paragraphs.append((bold_text, True))
            remaining = line[line.find('【/B】')+4:]
            if remaining:
                paragraphs.append((remaining, False))
        else:
            paragraphs.append((line, False))
    
    return paragraphs


# ==================== 单元格操作 ====================

def set_cell_text_content(tc, text, font_name='宋体', font_size=None):
    """设置单元格文本，支持多段落和加粗格式"""
    if not text:
        text = ""
    
    paragraphs = parse_formatted_text(text)
    p_list = list(tc.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p'))
    
    # 简单文本处理
    if len(paragraphs) == 1 and not paragraphs[0][1]:
        para_text = paragraphs[0][0]
        for p in p_list:
            p.getparent().remove(p)
        
        p = OxmlElement('w:p')
        tc.append(p)
        r = OxmlElement('w:r')
        p.append(r)
        t = OxmlElement('w:t')
        t.text = para_text
        r.append(t)
        return
    
    # 多段落处理
    if p_list:
        template_p = p_list[0]
        for p in p_list[1:]:
            p.getparent().remove(p)
    else:
        template_p = OxmlElement('w:p')
        tc.append(template_p)
    
    for child in list(template_p):
        template_p.remove(child)
    
    first = True
    for para_text, is_bold in paragraphs:
        if not para_text and not first:
            p = OxmlElement('w:p')
            tc.append(p)
            continue
        
        if not first:
            p = OxmlElement('w:p')
            tc.append(p)
        else:
            p = template_p
            first = False
        
        r = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        
        # 字体
        rFonts = OxmlElement('w:rFonts')
        rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', font_name)
        rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii', font_name)
        rPr.append(rFonts)
        
        # 字号
        if font_size:
            sz = OxmlElement('w:sz')
            sz.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', str(font_size))
            rPr.append(sz)
            szCs = OxmlElement('w:szCs')
            szCs.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', str(font_size))
            rPr.append(szCs)
        
        # 加粗
        if is_bold:
            b = OxmlElement('w:b')
            rPr.append(b)
        
        r.append(rPr)
        t = OxmlElement('w:t')
        t.text = para_text
        r.append(t)
        p.append(r)


# ==================== 表格填充 ====================

def fill_table_with_data(table, data):
    """将YAML数据填入表格"""
    tbl = table._tbl
    rows_xml = list(tbl.tr_lst)
    
    if len(rows_xml) < 19:
        print(f"警告：表格只有{len(rows_xml)}行，少于预期的19行")
        return
    
    def get_row_cells(row_idx):
        return list(rows_xml[row_idx].tc_lst)
    
    # 第1行: 基本信息 (6个tc: [标签,值,标签,值,标签,值])
    row0 = get_row_cells(0)
    if len(row0) >= 2:
        set_cell_text_content(row0[1], data.get('sequence_number', ''))
    if len(row0) >= 4:
        set_cell_text_content(row0[3], data.get('class_hours', ''))
    if len(row0) >= 6:
        set_cell_text_content(row0[5], data.get('location', ''))
    
    # 第2行: 授课题目 (2个tc: [标签,值])
    row1 = get_row_cells(1)
    if len(row1) >= 2:
        set_cell_text_content(row1[1], data.get('topic', ''))
    
    # 第3行: 教学目标 (2个tc: [标签,值])
    row2 = get_row_cells(2)
    if len(row2) >= 2:
        objectives = data.get('teaching_objectives', {})
        set_cell_text_content(row2[1], format_objectives_text(objectives))
    
    # 第4行: 教学重点 (4个tc: [标签,内容,标签,措施])
    row3 = get_row_cells(3)
    key_points = data.get('teaching_key_points', {})
    if len(row3) >= 2:
        set_cell_text_content(row3[1], format_key_points_content(key_points))
    if len(row3) >= 4:
        set_cell_text_content(row3[3], format_key_points_solutions(key_points))
    
    # 第5行: 教学难点 (4个tc: [标签,内容,标签,措施])
    row4 = get_row_cells(4)
    difficulties = data.get('teaching_difficulties', {})
    if len(row4) >= 2:
        set_cell_text_content(row4[1], format_difficulties_content(difficulties))
    if len(row4) >= 4:
        set_cell_text_content(row4[3], format_difficulties_solutions(difficulties))
    
    # 第9行: 课前导学 (4个tc: [标签,内容,设计,意图])
    row8 = get_row_cells(8)
    process = data.get('teaching_process', {})
    pre_class = process.get('pre_class', {})
    if len(row8) >= 2:
        set_cell_text_content(row8[1], pre_class.get('content', ''))
    if len(row8) >= 3:
        set_cell_text_content(row8[2], format_activities(pre_class))
    if len(row8) >= 4:
        set_cell_text_content(row8[3], pre_class.get('design_intent', ''))
    
    # 第11-15行: 5个教学环节 (4个tc: [环节,内容,设计,意图])
    in_class = process.get('in_class', {})
    sessions = [in_class.get(f'session_{i}', {}) for i in range(1, 6)]
    
    for idx, session in enumerate(sessions):
        row_idx = 10 + idx
        if row_idx >= len(rows_xml):
            break
        row = get_row_cells(row_idx)
        
        name = session.get('name', '')
        duration = session.get('duration', '')
        title = f"环节{idx+1}（{name}\n{duration}）" if duration else f"环节{idx+1}（{name}）"
        
        if len(row) >= 1:
            set_cell_text_content(row[0], title)
        if len(row) >= 2:
            set_cell_text_content(row[1], session.get('content', ''))
        if len(row) >= 3:
            set_cell_text_content(row[2], format_activities(session))
        if len(row) >= 4:
            set_cell_text_content(row[3], session.get('design_intent', ''))
    
    # 第17行: 课后拓学 (4个tc: [标签,内容,设计,意图])
    row16 = get_row_cells(16)
    post_class = process.get('post_class', {})
    if len(row16) >= 2:
        set_cell_text_content(row16[1], post_class.get('content', ''))
    if len(row16) >= 3:
        set_cell_text_content(row16[2], format_activities(post_class))
    if len(row16) >= 4:
        set_cell_text_content(row16[3], post_class.get('design_intent', ''))
    
    # 第18行: 教学反思-效果 (3个tc: [标签,标签,内容])
    row17 = get_row_cells(17)
    reflection = data.get('teaching_reflection', {})
    if len(row17) >= 3:
        effectiveness = reflection.get('effectiveness', '（分析教学目标是否达成，学生知识、能力、素养提升度等）')
        set_cell_text_content(row17[2], effectiveness)
    
    # 第19行: 教学反思-诊改 (3个tc: [空,标签,内容])
    row18 = get_row_cells(18)
    if len(row18) >= 3:
        set_cell_text_content(row18[2], reflection.get('improvement', ''))


# ==================== 表格复制 ====================

def deep_copy_table(source_table, target_doc, insert_after=None):
    """深度复制表格到目标文档
    
    Args:
        source_table: 源表格对象
        target_doc: 目标文档对象
        insert_after: 插入位置（Paragraph对象），表格将插入到该元素之后
    
    Returns:
        新表格对象
    """
    import copy
    
    source_tbl = source_table._tbl
    new_tbl = copy.deepcopy(source_tbl)
    
    # 清除表格ID避免冲突
    if hasattr(new_tbl, 'tblPr') and new_tbl.tblPr is not None:
        for tbl_id in new_tbl.tblPr.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tblId'):
            new_tbl.tblPr.remove(tbl_id)
    
    # 插入表格
    if insert_after is not None:
        insert_after._p.addnext(new_tbl)
    else:
        target_doc.element.body.append(new_tbl)
    
    # 通过XML元素比对找到正确的表格对象
    for table in target_doc.tables:
        if table._tbl is new_tbl:
            return table
    
    return target_doc.tables[-1]


def add_title_paragraph(doc, lesson_number):
    """添加教案标题段落，带keepNext属性"""
    title = doc.add_paragraph()
    title_run = title.add_run(f"课 时 教 案 {lesson_number}")
    title_run.font.size = Pt(14)
    title_run.font.bold = True
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加keepNext确保标题与表格不分离
    keep_with_next = OxmlElement('w:keepNext')
    title._p.get_or_add_pPr().append(keep_with_next)
    
    return title


# ==================== 核心类 ====================

class LessonDocGenerator:
    """教案文档生成器
    
    用法：
        generator = LessonDocGenerator('template.docx')
        generator.add_lesson('lesson1.yaml')
        generator.add_lesson('lesson2.yaml')
        generator.save('output.docx')
    """
    
    def __init__(self, template_path):
        """初始化生成器
        
        Args:
            template_path: 模板DOCX文件路径
        """
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"模板文件不存在: {template_path}")
        
        self.template_path = template_path
        self.template_doc = Document(template_path)
        
        if not self.template_doc.tables:
            raise ValueError("模板文档中没有表格")
        
        self.source_table = self.template_doc.tables[0]
        self.doc = Document()
        self.lesson_count = 0
    
    def add_lesson(self, yaml_path_or_data):
        """添加一个教案
        
        Args:
            yaml_path_or_data: YAML文件路径或已加载的数据字典
        """
        # 加载数据
        if isinstance(yaml_path_or_data, str):
            data = load_yaml(yaml_path_or_data)
        else:
            data = yaml_path_or_data
        
        # 添加标题
        lesson_number = data.get('lesson_number', self.lesson_count + 1)
        title_para = add_title_paragraph(self.doc, lesson_number)
        
        # 复制并填充表格
        new_table = deep_copy_table(self.source_table, self.doc, insert_after=title_para)
        fill_table_with_data(new_table, data)
        
        # 添加分隔空行
        self.doc.add_paragraph()
        
        self.lesson_count += 1
        return self
    
    def add_lessons(self, yaml_paths):
        """批量添加多个教案
        
        Args:
            yaml_paths: YAML文件路径列表
        """
        for path in yaml_paths:
            self.add_lesson(path)
        return self
    
    def save(self, output_path):
        """保存文档
        
        Args:
            output_path: 输出文件路径
        """
        self.doc.save(output_path)
        print(f"已保存: {output_path} (共{self.lesson_count}个教案)")
        return output_path


# ==================== 命令行接口 ====================

def main():
    parser = argparse.ArgumentParser(
        description='将YAML教案转换为DOCX格式',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例：
  # 单个教案转换
  python yaml_to_docx.py -i lesson.yaml -o output.docx -t template.docx
  
  # 追加到现有文档
  python yaml_to_docx.py -i lesson.yaml -o existing.docx -t template.docx --append
        '''
    )
    parser.add_argument('--input', '-i', required=True, help='输入YAML文件路径')
    parser.add_argument('--output', '-o', required=True, help='输出DOCX文件路径')
    parser.add_argument('--template', '-t', required=True, help='DOCX模板文件路径')
    parser.add_argument('--append', '-a', action='store_true', help='追加到现有文档')
    
    args = parser.parse_args()
    
    # 验证输入
    if not os.path.exists(args.input):
        print(f"错误：输入文件不存在 - {args.input}")
        return 1
    
    if not os.path.exists(args.template):
        print(f"错误：模板文件不存在 - {args.template}")
        return 1
    
    # 加载数据
    data = load_yaml(args.input)
    
    if args.append and os.path.exists(args.output):
        # 追加模式
        doc = Document(args.output)
        template_doc = Document(args.template)
        source_table = template_doc.tables[0]
        
        title_para = add_title_paragraph(doc, data.get('lesson_number', ''))
        new_table = deep_copy_table(source_table, doc, insert_after=title_para)
        fill_table_with_data(new_table, data)
        doc.add_paragraph()
        
        doc.save(args.output)
        print(f"已追加到: {args.output}")
    else:
        # 创建新文档
        generator = LessonDocGenerator(args.template)
        generator.add_lesson(data)
        generator.save(args.output)
    
    return 0


if __name__ == "__main__":
    exit(main())
