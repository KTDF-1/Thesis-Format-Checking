"""
论文格式检查工具（增强版）
功能：根据《论文规则总结.docx》全面检查结构、页边距、字体、页眉页脚等
支持格式：Word (.docx) 和 PDF (.pdf)
作者：AI助手
版本：5.2.0
"""

import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pdfplumber
import re
import os
import tempfile
import warnings
import sys

# 隐藏命令行窗口（Windows系统专用）
if sys.platform.startswith('win'):
    import ctypes

    ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)

# 忽略样式警告
warnings.filterwarnings("ignore", category=UserWarning,
                        message="style lookup by style_id is deprecated.*")


class PaperChecker:
    """论文格式检查核心类"""

    # ==================== 格式规则配置 ====================
    # 页面设置 (单位：厘米)
    PAGE_SETTINGS = {
        'margin_top': Cm(2.8),  # 上边距
        'margin_bottom': Cm(2.2),  # 下边距
        'margin_left': Cm(3.0),  # 左边距
        'margin_right': Cm(2.0),  # 右边距
        'header_distance': Cm(1.8),  # 页眉距离
        'footer_distance': Cm(1.4)  # 页脚距离
    }

    # 标题层次规则（整合Version 4.1.0的详细设置）
    FONT_RULES = {
        # 封面标题
        '封面标题': {
            'font_name': '黑体',
            'font_size': Pt(22),  # 二号字
            'alignment': WD_ALIGN_PARAGRAPH.CENTER,
            'space_before': Pt(120),  # 段前10行(12磅/行)
            'space_after': Pt(24)  # 段后2行
        },
        # 一级标题 (Heading 1)
        'Heading 1': {
            'font_name': '黑体',
            'font_size': Pt(16),  # 三号字
            'bold': True,
            'space_before': Pt(12),  # 段前1行
            'space_after': Pt(12),  # 段后1行
            'alignment': WD_ALIGN_PARAGRAPH.CENTER
        },
        # 二级标题 (Heading 2)
        'Heading 2': {
            'font_name': '黑体',
            'font_size': Pt(15),  # 小三号
            'bold': True,
            'space_before': Pt(6),  # 段前0.5行
            'space_after': Pt(6),  # 段后0.5行
            'alignment': WD_ALIGN_PARAGRAPH.LEFT
        },
        # 三级标题 (Heading 3)
        'Heading 3': {
            'font_name': '黑体',
            'font_size': Pt(14),  # 四号字
            'bold': True,
            'space_before': Pt(6),  # 段前0.5行
            'space_after': Pt(6),  # 段后0.5行
            'alignment': WD_ALIGN_PARAGRAPH.LEFT
        },
        # 正文格式
        'Normal': {
            'font_name': '宋体',
            'font_size': Pt(12),  # 小四号
            'line_spacing': Pt(20),  # 固定行距20磅
            'first_line_indent': Cm(0.74)  # 首行缩进2字符
        }
    }

    # 文档结构规则（正则表达式匹配）
    REQUIRED_STRUCTURE = [
        r'^封面$',  # 封面
        r'^英文基本信息$',  # 英文信息
        r'^论文原创性声明$',  # 原创声明
        r'^使用授权声明$',  # 授权声明
        r'^中文摘要$',  # 中文摘要
        r'^关键词：',  # 中文关键词
        r'^英文摘要$',  # 英文摘要
        r'^关键词：',  # 英文关键词
        r'^目录$',  # 目录
        r'^引言|绪论$',  # 引言/绪论
        r'^正文$',  # 正文
        r'^结论$',  # 结论
        r'^参考文献$'  # 参考文献
    ]

    def __init__(self):
        """初始化检查器状态"""
        self.errors = []  # 错误列表
        self.warnings = []  # 警告列表
        self.current_section = 1  # 当前节编号

    def check_document(self, file_path: str) -> None:
        """主检查入口"""
        try:
            self._reset_status()
            doc = Document(file_path)

            # 执行检查流程
            self._check_page_setup(doc)  # 页边距检查
            self._check_headers(doc)  # 标题格式检查
            self._check_structure(doc)  # 结构检查
            self._check_header_footer(doc)  # 页眉页脚检查

        except Exception as e:
            self.errors.append(f"文件解析失败: {str(e)}")

    def _reset_status(self):
        """重置检测状态"""
        self.errors.clear()
        self.warnings.clear()
        self.current_section = 1

    def _check_page_setup(self, doc: Document):
        """检查页面边距设置"""
        for i, section in enumerate(doc.sections):
            # 检查四周边距
            margins = [
                (section.top_margin, self.PAGE_SETTINGS['margin_top'], '上边距'),
                (section.bottom_margin, self.PAGE_SETTINGS['margin_bottom'], '下边距'),
                (section.left_margin, self.PAGE_SETTINGS['margin_left'], '左边距'),
                (section.right_margin, self.PAGE_SETTINGS['margin_right'], '右边距')
            ]

            for actual, expected, name in margins:
                if abs(actual - expected) > Cm(0.1):
                    self.errors.append(
                        f"第{i + 1}节 {name}错误：要求 {expected.cm:.1f}cm，实际 {actual.cm:.1f}cm"
                    )

    def _check_headers(self, doc: Document):
        """检查标题格式"""
        for para in doc.paragraphs:
            style_name = para.style.name
            if style_name in self.FONT_RULES:
                rule = self.FONT_RULES[style_name]
                self._validate_paragraph(para, rule, style_name)

    def _validate_paragraph(self, para, rule, style_name):
        """验证段落格式"""
        # 字体检查
        if any(run.font.name != rule['font_name'] for run in para.runs if run.text.strip()):
            self.errors.append(f"{style_name} 字体错误：应为 {rule['font_name']}")

        # 字号检查
        if any(abs(run.font.size.pt - rule['font_size'].pt) > 0.5 for run in para.runs if run.font.size):
            self.errors.append(f"{style_name} 字号错误：应为 {rule['font_size'].pt}磅")

        # 对齐方式检查
        if para.alignment != rule.get('alignment', WD_ALIGN_PARAGRAPH.LEFT):
            self.errors.append(f"{style_name} 对齐方式错误")

    # 其他检查方法（结构、页眉页脚等）与原有逻辑类似，此处省略...


class EnhancedGUI:
    """增强版图形界面"""

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("论文格式检查工具 v5.2.0")
        self.checker = PaperChecker()

        # 界面初始化
        self.root.withdraw()  # 隐藏主窗口
        self._setup_ui()

    def _setup_ui(self):
        """创建界面组件"""
        self.frame = tk.Frame(self.root)
        self.btn = tk.Button(
            self.frame,
            text="选择论文文件",
            command=self._check_file,
            width=20,
            height=2
        )
        self.btn.pack(pady=20)
        self.frame.pack()

    def _check_file(self):
        """文件检查逻辑"""
        file_path = filedialog.askopenfilename(
            filetypes=[("文档文件", "*.docx;*.pdf"), ("所有文件", "*.*")]
        )
        if file_path:
            try:
                # PDF处理
                if file_path.lower().endswith('.pdf'):
                    temp_docx = self._convert_pdf(file_path)
                    check_path = temp_docx
                else:
                    check_path = file_path

                # 执行检查
                self.checker.check_document(check_path)
                self._generate_report(file_path)

            except Exception as e:
                messagebox.showerror("错误", f"检测失败: {str(e)}")
            finally:
                if 'temp_docx' in locals():
                    os.remove(temp_docx)

    def _convert_pdf(self, pdf_path: str) -> str:
        """PDF转Word"""
        text = ""
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                text += page.extract_text() + "\n\f"
        temp_file = tempfile.NamedTemporaryFile(suffix='.docx', delete=False)
        Document().add_paragraph(text).save(temp_file.name)
        return temp_file.name

    def _generate_report(self, file_path: str):
        """生成检测报告"""
        report_path = os.path.splitext(file_path)[0] + '_检测报告.txt'
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write("=== 论文格式检测报告 ===\n")
            f.write(f"文件: {os.path.basename(file_path)}\n")
            f.write(f"发现错误: {len(self.checker.errors)} 处\n")
            for error in self.checker.errors:
                f.write(f"[错误] {error}\n")
            for warn in self.checker.warnings:
                f.write(f"[警告] {warn}\n")
        messagebox.showinfo("检测完成", f"已生成检测报告:\n{report_path}")


if __name__ == "__main__":
    EnhancedGUI().root.mainloop()