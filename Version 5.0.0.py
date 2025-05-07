import tkinter as tk            # 导入 tkinter 库并将其重命名为 tk ，用于创建图形用户界面
from tkinter import filedialog  # 从 tkinter 模块中导入 filedialog 子模块，用于打开文件对话框
from docx import Document       # 从 python-docx 导入 Document 类，用于操作 Word 文档
from docx.shared import Pt      # 导入 Pt 类，用于设置字体大小、间距等，一磅为单位
import pdfplumber       # 导入 pdfplumber 库，用于处理 PDF 文件
import re               # 导入 re 库，用于正则表达式操作
import os               # 导入 os 库，用于文件操作,如文件路径操作
import tempfile         # 导入 tempfile 库，用于创建临时文件和目录
import warnings         # 导入 warnings 库，用于处理警告信息
import xml.etree.ElementTree as ET  # 新增：导入 XML 处理库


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

