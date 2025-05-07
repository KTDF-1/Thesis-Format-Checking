"""
论文格式检查工具（最终修正版）
功能：全面检查论文结构、页边距、字体格式、页眉页脚等
支持格式：Word (.docx) 和 PDF (.pdf)
作者：AI助手
版本：5.1.1
"""

import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pdfplumber
import re
import os
import tempfile
import warnings
from typing import Dict, List, Tuple

# 忽略样式警告
warnings.filterwarnings("ignore", category=UserWarning,
                        message="style lookup by style_id is deprecated.*")


class PaperChecker:
    """论文格式检查核心类"""

    # ==================== 格式规则配置 ====================
    # 页面设置 (单位：厘米)
    PAGE_SETTINGS = {
        'margin_top': Cm(2.8),
        'margin_bottom': Cm(2.2),
        'margin_left': Cm(3.0),
        'margin_right': Cm(2.0),
        'header_distance': Cm(1.8),
        'footer_distance': Cm(1.4),
        'page_size': 'A4',
        'orientation': 'portrait'
    }

    # 必要结构顺序 (支持正则匹配)
    REQUIRED_STRUCTURE = [
        r'^封面$',
        r'^英文基本信息$',
        r'^论文原创性声明$',
        r'^使用授权声明$',
        r'^中文摘要$',
        r'^关键词：',
        r'^英文摘要$',
        r'^关键词：',
        r'^目录$',
        r'^引言|绪论$',
        r'^正文$',
        r'^结论$',
        r'^参考文献$'
    ]

    # 可选结构 (缺失时不报错但提醒)
    OPTIONAL_STRUCTURE = [
        r'^注释$',
        r'^致谢$',
        r'^附录'
    ]

    # 字体格式规则
    FONT_RULES = {
        '封面标题': {
            'font_name': '黑体',
            'font_size': Pt(22),  # 二号字
            'alignment': WD_ALIGN_PARAGRAPH.CENTER,
            'space_before': Pt(120),  # 段前10行
            'space_after': Pt(24)  # 段后2行
        },
        '一级标题': {
            'font_name': '黑体',
            'font_size': Pt(16),  # 三号
            'bold': True,
            'alignment': WD_ALIGN_PARAGRAPH.CENTER,
            'space_before': Pt(12),
            'space_after': Pt(12)
        },
        '正文': {
            'font_name': '宋体',
            'font_size': Pt(12),  # 小四
            'line_spacing': Pt(20),
            'first_line_indent': Cm(0.74)  # 2字符缩进
        }
    }

    def __init__(self):
        self._reset_status()

    def _reset_status(self) -> None:
        """重置检测状态"""
        self.errors = []  # 总错误列表
        self.warnings = []  # 警告列表
        self.current_section = 1
        self.structure_status = {}  # 结构存在状态记录

    # ==================== 核心检查方法 ====================
    def check_document(self, file_path: str) -> None:
        """主检查入口"""
        try:
            self._reset_status()
            doc = Document(file_path)

            # 执行检查流程
            self._check_page_setup(doc)
            self._check_structure(doc)
            self._check_font_formats(doc)
            self._check_header_footer(doc)
            self._check_tables_figures(doc)

        except PermissionError:
            self.errors.append("文件被占用，请关闭文档后重试")
        except Exception as e:
            self.errors.append(f"文件解析失败：{str(e)}")

    def _check_page_setup(self, doc: Document) -> None:
        """检查页面设置"""
        for i, section in enumerate(doc.sections):
            # 检查页边距
            margins = [
                (section.top_margin, self.PAGE_SETTINGS['margin_top'], '上边距'),
                (section.bottom_margin, self.PAGE_SETTINGS['margin_bottom'], '下边距'),
                (section.left_margin, self.PAGE_SETTINGS['margin_left'], '左边距'),
                (section.right_margin, self.PAGE_SETTINGS['margin_right'], '右边距')
            ]

            for actual, expected, name in margins:
                if abs(actual - expected) > Pt(0.5):
                    self.errors.append(
                        f"第{i + 1}节 {name}错误：应为{expected.cm:.1f}cm，实际{actual.cm:.1f}cm"
                    )

            # 检查页眉页脚距离
            self._check_margin(section.header_distance, self.PAGE_SETTINGS['header_distance'],
                               f"第{i + 1}节 页眉距离错误", Cm(0.1))
            self._check_margin(section.footer_distance, self.PAGE_SETTINGS['footer_distance'],
                               f"第{i + 1}节 页脚距离错误", Cm(0.1))

    def _check_margin(self, actual, expected, error_prefix, tolerance):
        """通用边距检查方法"""
        if abs(actual - expected) > tolerance:
            self.errors.append(
                f"{error_prefix}：应为{expected.cm:.1f}cm，实际{actual.cm:.1f}cm"
            )

    def _check_structure(self, doc: Document) -> None:
        """检查文档结构"""
        found_structures = []

        # 第一遍扫描：记录所有标题
        for para in doc.paragraphs:
            if para.style.name.startswith('Heading'):
                text = para.text.strip()
                found_structures.append(text)

        # 检查必要结构
        current_index = 0
        for pattern in self.REQUIRED_STRUCTURE:
            regex = re.compile(pattern)
            # 从当前索引开始查找
            for idx in range(current_index, len(found_structures)):
                if regex.search(found_structures[idx]):
                    current_index = idx + 1
                    self.structure_status[pattern] = True
                    break
            else:
                self.errors.append(f"缺少必要结构：{pattern}")
                self.structure_status[pattern] = False

        # 检查可选结构
        for pattern in self.OPTIONAL_STRUCTURE:
            regex = re.compile(pattern)
            if not any(regex.search(s) for s in found_structures):
                self.warnings.append(f"缺少可选结构：{pattern}")

        # 检查结构顺序
        ordered_titles = [s for s in found_structures if any(
            re.compile(p).search(s) for p in self.REQUIRED_STRUCTURE
        )]

        for i in range(1, len(ordered_titles)):
            prev = ordered_titles[i - 1]
            curr = ordered_titles[i]
            if self._get_structure_priority(prev) > self._get_structure_priority(curr):
                self.errors.append(f"结构顺序错误：'{prev}' 不应出现在 '{curr}' 之后")

    def _get_structure_priority(self, title: str) -> int:
        """获取结构优先级用于顺序验证"""
        for idx, pattern in enumerate(self.REQUIRED_STRUCTURE):
            if re.compile(pattern).search(title):
                return idx
        return len(self.REQUIRED_STRUCTURE)

    # ==================== 其他检查方法 ====================
    def _check_font_formats(self, doc: Document) -> None:
        """检查字体格式"""
        for para in doc.paragraphs:
            text = para.text.strip()

            # 封面标题检查
            if text == "河南开封科技传媒学院":
                self._validate_format(para, '封面标题', "封面标题格式错误")

            # 一级标题检查
            if para.style.name == 'Heading 1':
                self._validate_format(para, '一级标题', "一级标题格式错误")

            # 正文检查
            if para.style.name == 'Normal':
                self._validate_format(para, '正文', "正文格式错误")

    def _validate_format(self, para, rule_name: str, error_prefix: str) -> None:
        """验证段落格式是否符合指定规则"""
        rule = self.FONT_RULES[rule_name]
        fmt = para.paragraph_format
        runs = para.runs

        # 检查字体
        if any(run.font.name != rule.get('font_name') for run in runs if run.text.strip()):
            self.errors.append(f"{error_prefix}：字体应为{rule['font_name']}")

        # 检查字号
        if any(abs(run.font.size.pt - rule['font_size'].pt) > 0.5
               for run in runs if run.font.size):
            self.errors.append(f"{error_prefix}：字号应为{rule['font_size'].pt}磅")

        # 检查对齐方式
        if para.alignment != rule.get('alignment', WD_ALIGN_PARAGRAPH.LEFT):
            self.errors.append(f"{error_prefix}：对齐方式不正确")

        # 检查段落间距
        if rule.get('space_before') and abs(fmt.space_before - rule['space_before']) > Pt(1):
            self.errors.append(f"{error_prefix}：段前间距错误")

        # 检查首行缩进
        if rule.get('first_line_indent') and abs(fmt.first_line_indent - rule['first_line_indent']) > Cm(0.1):
            self.errors.append(f"{error_prefix}：首行缩进错误")

    def _check_header_footer(self, doc: Document) -> None:
        """检查页眉页脚内容"""
        for section in doc.sections:
            header = section.header
            if header and "河南开封科技传媒学院" not in header.paragraphs[0].text:
                self.errors.append("页眉内容不符合规范")

    def _check_tables_figures(self, doc: Document) -> None:
        """检查表格和插图"""
        for table in doc.tables:
            if not table.style.name.startswith('Table Grid'):
                self.warnings.append(f"表格样式不符合规范：{table.style.name}")

    # ==================== 报告生成 ====================
    def generate_report(self, file_path: str) -> str:
        """生成检测报告"""
        doc = Document()
        doc.add_heading('论文格式检测报告', 0)

        # 基本信息
        doc.add_paragraph(f"检测文件：{os.path.basename(file_path)}", style='Intense Quote')

        # 汇总结果
        stats = doc.add_paragraph()
        stats.add_run("检测结果：\n").bold = True
        stats.add_run(f"发现 {len(self.errors)} 处错误，{len(self.warnings)} 处警告")

        # 详细错误
        if self.errors:
            doc.add_heading('错误列表', level=1)
            for error in self.errors:
                doc.add_paragraph(error, style='ListBullet')

        # 警告信息
        if self.warnings:
            doc.add_heading('警告信息', level=1)
            for warn in self.warnings:
                doc.add_paragraph(warn, style='ListBullet')

        # 保存报告
        report_path = os.path.splitext(file_path)[0] + '_检测报告.docx'
        doc.save(report_path)
        return report_path

    @staticmethod
    def pdf_to_docx(pdf_path: str) -> str:
        """PDF转Word"""
        text = ""
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                text += page.extract_text() + "\n\f"

        temp_file = tempfile.NamedTemporaryFile(suffix='.docx', delete=False)
        doc = Document()
        doc.add_paragraph(text)
        doc.save(temp_file.name)
        return temp_file.name


class GUI:
    """图形用户界面"""

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("论文格式检查工具 v5.1.1")
        self.checker = PaperChecker()

        # 创建界面组件
        self.frame = tk.Frame(self.root, padx=20, pady=20)
        self.frame.pack()

        self.btn_select = tk.Button(
            self.frame, text="选择论文文件", command=self.select_file,
            width=20, height=2
        )
        self.btn_select.pack(pady=10)

        self.lbl_status = tk.Label(self.frame, text="等待选择文件...")
        self.lbl_status.pack()

    def select_file(self):
        """文件选择"""
        file_path = filedialog.askopenfilename(
            filetypes=[("文档文件", "*.docx;*.pdf"), ("所有文件", "*.*")]
        )

        if file_path:
            self.lbl_status.config(text="正在检测...")
            self.root.update()

            try:
                # 处理PDF文件
                if file_path.lower().endswith('.pdf'):
                    temp_docx = self.checker.pdf_to_docx(file_path)
                    check_path = temp_docx
                else:
                    check_path = file_path

                # 执行检测
                self.checker.check_document(check_path)
                report_path = self.checker.generate_report(file_path)

                # 显示结果
                message = f"检测完成！发现错误：{len(self.checker.errors)}处\n"
                message += f"生成报告：{report_path}"
                messagebox.showinfo("检测结果", message)

            except Exception as e:
                messagebox.showerror("错误", f"检测失败：{str(e)}")
            finally:
                if file_path.lower().endswith('.pdf'):
                    os.remove(temp_docx)
                self.lbl_status.config(text="检测完成")


if __name__ == "__main__":
    gui = GUI()
    gui.root.mainloop()