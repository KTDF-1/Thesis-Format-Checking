import tkinter as tk            # 导入 tkinter 库并将其重命名为 tk ，用于创建图形用户界面
from tkinter import filedialog  # 从 tkinter 模块中导入 filedialog 子模块，用于打开文件对话框
from docx import Document       # 从 python-docx 导入 Document 类，用于操作 Word 文档
from docx.shared import Pt      # 导入 Pt 类，用于设置字体大小、间距等，一磅为单位
import pdfplumber       # 导入 pdfplumber 库，用于处理 PDF 文件
import re               # 导入 re 库，用于正则表达式操作
import os               # 导入 os 库，用于文件操作,如文件路径操作
import tempfile         # 导入 tempfile 库，用于创建临时文件和目录
import warnings         # 导入 warnings 库，用于处理警告信息


# 忽略关于 style_id 查找样式的警告
warnings.filterwarnings("ignore", category=UserWarning, 
    message="style lookup by style_id is deprecated.*")

# 定义一个名为 DocFormatChecker 的类，用于检查文档格式是否符合预期
class DocFormatChecker:
    # 格式规则
    FORMAT_RULES = {

        'title': {# 标题样式
            'font_name': '宋体',  # 字体为宋体
            'font_size': Pt(16),  # 字号为三号，约 16 磅
            'alignment': 1  # 对齐方式为居中，0: 左对齐，1: 居中，3: 两端对齐
        },
        'Heading 1': { #标题 1 样式
            'font_name': '宋体',         # 字体为宋体
            'font_size': Pt(15),        # 字号为小三号，约 15 磅
            'bold': True,  # 字体加粗
            'space_before': Pt(12),     # 段前间距 1 行，1 行默认约 12 磅
            'space_after': Pt(0),       # 段后间距 0 行
            'line_spacing': Pt(20),     # 固定行间距 20 磅
            'first_line_indent': None   # 没有首行缩进
        },
        'Heading 2': { # 标题 2 样式
            'font_name': '宋体',           # 字体为宋体
            'font_size': Pt(14),        # 字号为四号，约 14 磅
            'bold': True,               # 字体加粗
            'space_before': Pt(0),      # 段前间距 0 行
            'space_after': Pt(0),       # 段后间距 0 行
            'line_spacing': Pt(20),     # 固定行间距 20 磅
            'first_line_indent': Pt(18) # 首行缩进 2 个字符
        },
        'Heading 3': { # 标题 3 样式
            'font_name': '宋体',  # 字体为宋体
            'font_size': Pt(12),  # 字号为小四，约 12 磅
            'bold': True,           # 字体加粗
            'space_before': Pt(0),  # 段前间距 0 行
            'space_after': Pt(0),  # 段后间距 0 行
            'line_spacing': Pt(20),  # 固定行间距 20 磅
            'first_line_indent': Pt(16)  # 首行缩进 2 个字符
        },
        'Normal': { # 正文样式
            'font_name': '宋体',  # 字体为宋体
            'font_size': Pt(12),  # 字号为小四，约 12 磅
            'bold': False,  # 字体不加粗
            'space_before': Pt(0),  # 段前间距 0 行
            'space_after': Pt(0),  # 段后间距 0 行
            'line_spacing': Pt(20),  # 固定行间距 20 磅
            'alignment': 3,  # 对齐方式为两端对齐
            # 'line_spacing': 1.5,  # 行间距
            'first_line_indent': Pt(20.7)  # 首行缩进 2 个字符
        }
    }

    # 预期的文档结构，定义段落样式的顺序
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
        "Normal"    ]

    def __init__(self):
        # 初始化错误列表，用于存储检测到的错误信息
        self.errors = []
        # 初始化页边距错误列表，用于存储检测到的页边距错误信息
        self.margin_errors = []
        # 初始化页脚边距错误列表，用于存储检测到的页脚边距错误信息
        self.footer_errors = []
        # 初始化页眉边距错误列表，用于存储检测到的页眉边距错误信息
        self.header_errors = []
        # 初始化结构错误列表，用于存储检测到的结构错误信息
        self.structure_errors = []
        # 初始化格式错误列表，用于存储检测到的格式错误信息
        self.format_errors = []

    #检查文档各节的页边距是否符合预期
    def check_margins(self, filepath):

        docx = Document(filepath)
        # 定义预期的页边距
        expected_margins = {
            'top': Pt(25), # 页边距为 25 磅
            'bottom': Pt(25), # 页边距为 25 磅
            'left': Pt(31), # 页边距为 31 磅
            'right': Pt(31) # 页边距为 31 磅
        }
        for i, section in enumerate(docx.sections):
            # 获取实际的页边距
            actual = {
                'top': section.top_margin,
                'bottom': section.bottom_margin,
                'left': section.left_margin,
                'right': section.right_margin
            }
            for side, value in expected_margins.items():
                # 若实际页边距与预期不符，将错误信息添加到错误列表中
                if actual[side] != value:
                    error_msg = f"第{i + 1}节边距错误：{side}应为{value}磅，实际为{actual[side]}磅"
                    self.margin_errors.append(error_msg)
                    self.errors.append(error_msg)

    #检查文档各节的页脚边距是否符合要求
    def check_footer_margin(self, file_path):

        doc = Document(file_path)
        # 遍历文档中的每个节
        for idx, section in enumerate(doc.sections):
            # 获取页脚边距（以厘米为单位）
            footer_margin_cm = section.footer_distance.cm
            # 若页脚边距不符合要求，将错误信息添加到错误列表中
            if not footer_margin_cm == 1.4:
                error_msg = f"第 {idx + 1} 节的页脚边距为 {footer_margin_cm:.2f} 厘米，不符合要求。"
                self.footer_errors.append(error_msg)
                self.errors.append(error_msg)

    #检查 Word 文档的段落结构和格式是否符合预期。
    def check_header_margin(self, file_path):

        doc = Document(file_path)
        # 遍历文档中的每个节
        for idx, section in enumerate(doc.sections):
            # 获取页眉边距（以厘米为单位）
            header_margin_cm = section.header_distance.cm
            # 若页眉边距不符合要求，将错误信息添加到错误列表中
            if not header_margin_cm == 1.5:
                error_msg = f"第 {idx + 1} 节的页眉边距为 {header_margin_cm:.2f} 厘米，不符合要求。"
                self.header_errors.append(error_msg)
                self.errors.append(error_msg)
    #检查 Word 文档的段落结构和格式是否符合预期。
    def check_word_format(self, filepath):

        doc = Document(filepath)

        for idx, para in enumerate(doc.paragraphs[:len(self.EXPECTED_STRUCTURE)]):
            style = para.style.name

            # 结构检测
            if idx < len(self.EXPECTED_STRUCTURE):
                expected_style = self.EXPECTED_STRUCTURE[idx]
                # 若实际样式与预期不符，将错误信息添加到错误列表中
                if not re.match(fr'^{expected_style}.*', style):
                    error_msg = f"结构错误 第{idx + 1}段: 应为'{expected_style}'，实际内容：'{style}...'"
                    self.structure_errors.append(error_msg)
                    self.errors.append(error_msg)

            # 格式检测
            if style in self.FORMAT_RULES:
                # 检查字体和格式是否符合预期
                rule = self.FORMAT_RULES[style]
                # 若实际字体或格式与预期不符，将错误信息添加到错误列表中
                for run in para.runs:
                    self._check_font(run, rule, idx)
                self._check_paragraph_format(para, rule, idx)

    #检查 PDF 文档的格式是否符合预期。
    def check_pdf_format(self, filepath):
       # 遍历 PDF 中的每一页
        with pdfplumber.open(filepath) as pdf:
            # 遍历页面中的每个元素
            for page in pdf.pages:
                 # 检查元素类型是否为文本
                for idx, obj in enumerate(page.objects):
                   # 若元素类型为文本，检查字体和格式是否符合预期
                    if isinstance(obj, pdfplumber.layout.Line):
                        pass
   # 检查字体和格式是否符合预期
    def _check_font(self, run, rule, idx):
        # 若实际字体或格式与预期不符，将错误信息添加到错误列表中
        if run.font.name != rule['font_name']:
            error_msg = f"格式错误 第{idx + 1}段: 字体应为{rule['font_name']}，实际为{run.font.name}"
            self.format_errors.append(error_msg)
            self.errors.append(error_msg)
        # 若实际字体或格式与预期不符，将错误信息添加到错误列表中
        if run.font.size != rule['font_size']:
            error_msg = f"格式错误 第{idx + 1}段: 字号应为{rule['font_size'].pt}pt，实际为{run.font.size.pt if run.font.size else '未指定'}pt"
            self.format_errors.append(error_msg)
            self.errors.append(error_msg)
        # 若实际字体或格式与预期不符，将错误信息添加到错误列表中
        if run.bold != rule.get('bold', False):
            error_msg = f"格式错误 第{idx + 1}段: 粗体设置应为{rule.get('bold', False)}"
            self.format_errors.append(error_msg)
            self.errors.append(error_msg)

    # 检查段落格式是否符合预期
    def _check_paragraph_format(self, para, rule, idx):
        fmt = para.paragraph_format
         # 将 None 转换为 Pt(0)
        space_before = rule['space_before'] if rule['space_before'] is not None else Pt(0)
        space_after = rule['space_after'] if rule['space_after'] is not None else Pt(0)
        first_line_indent = rule['first_line_indent'] if rule['first_line_indent'] is not None else Pt(0)

        # 若实际格式与预期不符，将错误信息添加到错误列表中
        if fmt.space_before != space_before:
            error_msg = f"格式错误 第{idx + 1}段: 段前间距应为{space_before}，实际为{fmt.space_before}"
            self.format_errors.append(error_msg)
            self.errors.append(error_msg)
        # 若实际格式与预期不符，将错误信息添加到错误列表中
        if fmt.space_after != space_after:
            error_msg = f"格式错误 第{idx + 1}段: 段后间距应为{space_after}，实际为{fmt.space_after}"
            self.format_errors.append(error_msg)
            self.errors.append(error_msg)
        # 若实际格式与预期不符，将错误信息添加到错误列表中
        if fmt.first_line_indent != first_line_indent:
            error_msg = f"格式错误 第{idx + 1}段: 首行缩进应为{first_line_indent}，实际为{fmt.first_line_indent}"
            self.format_errors.append(error_msg)
            self.errors.append(error_msg)

    # 生成检测报告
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

        # 详细问题列表
        if self.errors:
            # 若存在错误，将错误信息添加到报告中
            doc.add_heading('详细问题列表', level=1)
            # 若存在边距错误，将错误信息添加到报告中
            if self.margin_errors:
                doc.add_heading('边距问题', level=2)
                for error in self.margin_errors:
                    doc.add_paragraph(error, style='ListBullet')
            if self.footer_errors:
                doc.add_heading('页脚边距问题', level=2)
                for error in self.footer_errors:
                    doc.add_paragraph(error, style='ListBullet')
            # 若存在页脚边距错误，将错误信息添加到报告中
            if self.header_errors:
                doc.add_heading('页眉边距问题', level=2)
                for error in self.header_errors:
                    doc.add_paragraph(error, style='ListBullet')
            # 若存在结构错误，将错误信息添加到报告中
            if self.structure_errors:
                doc.add_heading('结构问题', level=2)
                for error in self.structure_errors:
                    doc.add_paragraph(error, style='ListBullet')
            # 若存在格式错误，将错误信息添加到报告中
            if self.format_errors:
                doc.add_heading('格式问题', level=2)
                for error in self.format_errors:
                    doc.add_paragraph(error, style='ListBullet')
        # 保存报告
        report_path = os.path.splitext(original_path)[0] + '_检测报告.docx'
        doc.save(report_path)
        # 返回报告路径
        return report_path
    @staticmethod #将 select_file 方法标记为静态方法，使其可以在不实例化类的情况下调用
    #选择文件
    def select_file(): 
        root = tk.Tk()
        root.withdraw()
        file_path = filedialog.askopenfilename(
            title="选择文件",
            filetypes=(("Word文档", "*.docx"), ("PDF文件", "*.pdf"), ("所有文件", "*.*"))
        )
        return file_path
    #将 PDF 文件转换为 Word 文件
    def pdf_to_docx(self, pdf_path):
        # 使用 pdfplumber 库打开 PDF 文件，提取文本内容，将文本内容保存到临时 Word 文件中
        text = ""
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                text += page.extract_text()
        # 创建临时 Word 文件，将文本内容写入临时 Word 文件中，返回临时 Word 文件的路径
        temp_docx = tempfile.NamedTemporaryFile(suffix='.docx', delete=False)
        doc = Document()
        doc.add_paragraph(text)
        doc.save(temp_docx.name)
        return temp_docx.name

    # 运行检测
    def run(self):
        # 选择文件，若未选择文件，打印提示信息，返回；否则，检查文件格式，若文件格式不符合预期，打印错误信息，返回；否则，生成检测报告，打印报告路径，返回
        file_path = self.select_file()
        if not file_path:
            print("未选择文件")
            return

        try:
            if file_path.lower().endswith('.pdf'):
                print("检测到PDF文件，正在转换为Word文件...")
                temp_docx_path = self.pdf_to_docx(file_path)
                check_path = temp_docx_path
            else:
                check_path = file_path

            self.check_header_margin(check_path)
            self.check_footer_margin(check_path)
            self.check_margins(check_path)
            self.check_word_format(check_path)
            report_path = self.generate_report(file_path)
            print(f"检测完成，报告已生成：{report_path}")

            if file_path.lower().endswith('.pdf'):
                os.remove(temp_docx_path)

        except Exception as e:
            print(f"发生错误：{str(e)}")

# 主程序
if __name__ == "__main__":
    checker = DocFormatChecker()
    checker.run()
