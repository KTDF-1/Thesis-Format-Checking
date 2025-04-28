import tkinter as tk
from tkinter import filedialog
from docx import Document
from docx.shared import Pt
import pdfplumber
import re
import os


class DocFormatChecker:
        # 格式格则
    FORMAT_RULES = {
    'title': {#标题
        'font_name': '宋体', #字体
        'font_size': Pt(16),  #字号三号
        'alignment': 1 # 0:左对齐 1:居中  3：两端对齐
        #'expected_order': 0   #预期顺序
    },
    'Heading 1': {#标题1
        'font_name': '宋体',
        'font_size': Pt(15),  # 小三字号约为15磅
        'bold': True,
        'space_before': Pt(12),  # 段前间距1行，1行默认约12磅
        'space_after': Pt(0),    #段后间距0行
        'line_spacing': Pt(20),  # 固定值20磅
        'first_line_indent': None  #没有首行缩进
    },
    'Heading 2': {#标题2
        'font_name': '宋体',
        'font_size': Pt(14),  # 四号字号约为14磅
        'bold': True,
        'space_before': Pt(0),  # 段前间距0行
        'space_after': Pt(0),   #段后间距0行
        'line_spacing': Pt(20),  # 固定值20磅
        'first_line_indent': Pt(18)  # 首行缩进2个字符
    },
    'Heading 3': {#标题3
        'font_name': '宋体',
        'font_size': Pt(12),  # 小四字号约为12磅
        'bold': True,
        'space_before': Pt(0),  # 段前间距0行
        'space_after': Pt(0),   #段后间距0行
        'line_spacing': Pt(20), # 固定值20磅
        'first_line_indent': Pt(16)    #首行缩进2个字符
    },
    'Normal': {  #正文格式
        'font_name': '宋体',
        'font_size': Pt(12),  # 小四字号约为12磅
        'bold': False,
        'space_before': Pt(0),  # 段前间距1行，1行默认约12磅
        'space_after': Pt(0),   #段后间距0行
        'line_spacing': Pt(20),# 固定值20磅
        'alignment': 3,    # 两端对齐
        #'line_spacing': 1.5,   #行间距
        'first_line_indent': Pt(20.7)    #首行缩进2个字符
    }

}

        #预期结构
    EXPECTED_STRUCTURE = [
    "Normal",
    "Heading 1",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 1",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 1",
    "Normal",
    "Heading 2",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 2",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Heading 2",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Heading 1",
    "Normal",
    "Heading 2",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 2",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Heading 3",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal",
    "Normal"
]

    def __init__(self):
        self.errors = []

    def check_margins(self, filepath):
        docx = Document(filepath)
        expected_margins = {
            'top': Pt(25),
            'bottom': Pt(25),
            'left': Pt(31),
            'right': Pt(31)
        }
        for i, section in enumerate(docx.sections):
            actual = {
                'top': section.top_margin,
                'bottom': section.bottom_margin,
                'left': section.left_margin,
                'right': section.right_margin
            }
            for side, value in expected_margins.items():
                if actual[side] != value:
                    self.errors.append(f"第{i + 1}节边距错误：{side}应为{value}磅，实际为{actual[side]}磅")

    def check_footer_margin(self, file_path):
        doc = Document(file_path)
        for idx, section in enumerate(doc.sections):
            footer_margin_cm = section.footer_distance.cm
            if not footer_margin_cm == 1.4:
                self.errors.append(f"第 {idx + 1} 节的页脚边距为 {footer_margin_cm:.2f} 厘米，不符合要求。")

    def check_word_format(self, filepath):
        doc = Document(filepath)
        for idx, para in enumerate(doc.paragraphs[:len(self.EXPECTED_STRUCTURE)]):
            style = para.style.name

            # 结构检测
            if idx < len(self.EXPECTED_STRUCTURE):
                expected_style = self.EXPECTED_STRUCTURE[idx]
                if not re.match(fr'^{expected_style}.*', style):
                    self.errors.append(f"结构错误 第{idx + 1}段: 应为'{expected_style}'，实际内容：'{style}...'")

            # 格式检测
            if style in self.FORMAT_RULES:
                rule = self.FORMAT_RULES[style]
                for run in para.runs:
                    self._check_font(run, rule, idx)
                self._check_paragraph_format(para, rule, idx)

    def _check_font(self, run, rule, idx):
        if run.font.name != rule['font_name']:
            self.errors.append(f"格式错误 第{idx + 1}段: 字体应为{rule['font_name']}，实际为{run.font.name}")
        if run.font.size != rule['font_size']:
            self.errors.append(
                f"格式错误 第{idx + 1}段: 字号应为{rule['font_size'].pt}pt，实际为{run.font.size.pt if run.font.size else '未指定'}pt")
        if run.bold != rule.get('bold', False):
            self.errors.append(f"格式错误 第{idx + 1}段: 粗体设置应为{rule.get('bold', False)}")

    def _check_paragraph_format(self, para, rule, idx):
        fmt = para.paragraph_format
        if fmt.space_before != rule['space_before']:
            self.errors.append(f"格式错误 第{idx + 1}段: 段前间距应为{rule['space_before']}，实际为{fmt.space_before}")
        if fmt.space_after != rule['space_after']:
            self.errors.append(f"格式错误 第{idx + 1}段: 段后间距应为{rule['space_after']}，实际为{fmt.space_after}")
        if fmt.first_line_indent != rule['first_line_indent']:
            self.errors.append(
                f"格式错误 第{idx + 1}段: 首行缩进应为{rule['first_line_indent']}，实际为{fmt.first_line_indent}")

    def generate_report(self, original_path):
        doc = Document()
        doc.add_heading('论文格式检测报告', 0)

        # 基本信息
        info = doc.add_paragraph()
        info.add_run("检测文件: ").bold = True
        info.add_run(os.path.basename(original_path))

        # 检测结果
        result = doc.add_paragraph()
        result.add_run("检测结果: ").bold = True
        result.add_run(f"共发现{len(self.errors)}处问题" if self.errors else "格式符合规范")

        if self.errors:
            doc.add_heading('详细问题列表', level=1)
            for error in self.errors:
                doc.add_paragraph(error, style='ListBullet')

        report_path = os.path.splitext(original_path)[0] + '_检测报告.docx'
        doc.save(report_path)
        return report_path

    @staticmethod
    def select_file():
        root = tk.Tk()
        root.withdraw()
        file_path = filedialog.askopenfilename(
            title="选择文件",
            filetypes=(("Word文档", "*.docx"), ("所有文件", "*.*"))
        )
        return file_path

    def run(self):
        file_path = self.select_file()
        if not file_path:
            print("未选择文件")
            return

        try:
            self.check_footer_margin(file_path)
            self.check_margins(file_path)
            self.check_word_format(file_path)
            report_path = self.generate_report(file_path)
            print(f"检测完成，报告已生成：{report_path}")
        except Exception as e:
            print(f"发生错误：{str(e)}")


if __name__ == "__main__":
    checker = DocFormatChecker()
    checker.run()










