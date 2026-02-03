# 导入必要的 PySide6 模块
import sys
import threading
import time

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtGui import QIcon
# 正确的
from PySide6.QtSvgWidgets import QSvgWidget
from PySide6.QtWidgets import QApplication, QProxyStyle, QStyle
from PySide6.QtWidgets import (
    QMainWindow, QProgressBar, QFileDialog, QLineEdit,
    QListWidget, QStackedWidget, QListWidgetItem
)
from PySide6.QtWidgets import QWidget, QVBoxLayout, QLabel, QPushButton, QHBoxLayout, QFrame
from pdf2docx import Converter
from PySide6.QtWidgets import QMessageBox
from PySide6.QtCore import QThread, Signal, QTimer
from pdf2docx import Converter
from docx import Document
import os

from PySide6.QtCore import QThread, Signal
from pdf2docx import Converter
import sys
import os
import ctypes
from PySide6.QtWidgets import QApplication, QMainWindow, QLabel, QVBoxLayout, QWidget
from PySide6.QtGui import QIcon
from PySide6.QtCore import Qt
class ConvertThread(QThread):
    finished = Signal(str)   # 成功时发出 docx 文件路径
    error = Signal(str)      # 出错时发出错误信息

    def __init__(self, pdf_file, docx_file):
        super().__init__()
        self.pdf_file = pdf_file
        self.docx_file = docx_file

    def run(self):
        try:
            cv = Converter(self.pdf_file)
            cv.convert(self.docx_file)
            cv.close()
            self.finished.emit(self.docx_file)
        except Exception as e:
            self.error.emit(str(e))





font_str = "Arial"


def create_info_block(svg_data: str, title: str, description: str) -> QFrame:
    """创建一个信息方块：SVG 图标 + 标题 + 描述"""
    frame = QFrame()
    frame.setFrameShape(QFrame.StyledPanel)
    frame.setStyleSheet("background-color: rgba(255,255,255,0.8); border-radius: 8px;")
    layout = QVBoxLayout(frame)
    layout.setAlignment(Qt.AlignCenter)

    # SVG 图标
    svg_widget = QSvgWidget()
    svg_widget.load(bytearray(svg_data, encoding="utf-8"))
    svg_widget.setFixedSize(64, 64)

    # 标题
    title_label = QLabel(title)
    title_label.setFont(QFont(font_str, 12, QFont.Bold))
    title_label.setAlignment(Qt.AlignCenter)

    # 描述
    desc_label = QLabel(description)
    desc_label.setFont(QFont(font_str, 10))
    desc_label.setAlignment(Qt.AlignCenter)
    desc_label.setWordWrap(True)

    layout.addWidget(svg_widget, alignment=Qt.AlignCenter)
    layout.addWidget(title_label, alignment=Qt.AlignCenter)
    layout.addWidget(desc_label, alignment=Qt.AlignCenter)

    return frame


class NoFocusStyle(QProxyStyle):
    def drawPrimitive(self, element, option, painter, widget=None):
        if element == QStyle.PE_FrameFocusRect:
            return  # 不绘制焦点矩形
        super().drawPrimitive(element, option, painter, widget)


def load_qss(app, qss_file):
    """加载外部 QSS 文件"""
    with open(qss_file, "r", encoding="utf-8") as f:
        qss = f.read()
        app.setStyleSheet(qss)


class PDFtoWordUI(QMainWindow):
    def __init__(self):
        super().__init__()

        # 设置主窗口标题
        self.setWindowTitle("FreePDF2Docx")
        # 设置窗口大小
        self.resize(800, 500)
        # 设置窗口图标（可替换为你自己的图标路径）
        self.setWindowIcon(QIcon("icon.png"))
        icon_path = os.path.join(os.path.dirname(__file__), "logo.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        # 主容器
        main_widget = QWidget()
        main_layout = QHBoxLayout(main_widget)

        # 左侧边栏（导航）
        self.sidebar = QListWidget()
        self.sidebar.setFixedWidth(200)
        self.sidebar.setFont(QFont(font_str, 10))
        self.sidebar.setSpacing(8)

        # 添加侧边栏选项
        self.sidebar.addItem(QListWidgetItem("Start Page"))
        self.sidebar.addItem(QListWidgetItem("Convert Panel"))
        self.sidebar.addItem(QListWidgetItem("About FreePDF2Docx"))

        # 右侧内容区（堆叠窗口）
        self.stack = QStackedWidget()
        self.stack.addWidget(self.create_start_page())
        self.stack.addWidget(self.create_function_page())
        self.stack.addWidget(self.create_about_page())

        # 绑定侧边栏点击事件
        self.sidebar.currentRowChanged.connect(self.stack.setCurrentIndex)

        # 添加到主布局
        main_layout.addWidget(self.sidebar)
        main_layout.addWidget(self.stack)

        # 设置主窗口中心控件
        self.setCentralWidget(main_widget)
        # 设置启动时默认选中第一个侧边栏项
        self.sidebar.setCurrentRow(0)
        # 同时让堆叠窗口显示第一个页面
        self.stack.setCurrentIndex(0)

    def create_start_page(self):
        """创建开始页面"""
        page = QWidget()
        layout = QVBoxLayout(page)

        # 欢迎文字
        label = QLabel("Welcome to FreePDF2Docx")
        label.setFont(QFont(font_str,20, QFont.Bold))
        label.setAlignment(Qt.AlignCenter)
        label2 = QLabel("Convert a PDF file to Word. Totally Free!")
        label2.setFont(QFont(font_str, 16))
        label2.setAlignment(Qt.AlignCenter)

        # 四个方块的 SVG 简单示例（用纯代码画出来）
        privacy_svg = """<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">
            <!-- 锁体：正方形 -->
            <rect x="20" y="28" width="24" height="24" fill="#4CAF50" stroke="white" stroke-width="2" rx="2"/>

            <!-- 锁环：半圆 -->
            <path d="M20 28 A12 12 0 0 1 44 28" fill="none" stroke="#4CAF50" stroke-width="4"/>

            <!-- 锁孔 -->
            <circle cx="32" cy="40" r="4" fill="white"/>
        </svg>"""

        fast_svg = """<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">
            <!-- 头部 -->
            <circle cx="32" cy="16" r="6" fill="#2196F3"/>

            <!-- 身体 -->
            <line x1="32" y1="22" x2="32" y2="36" stroke="#2196F3" stroke-width="4"/>

            <!-- 手臂 -->
            <line x1="32" y1="24" x2="20" y2="30" stroke="#2196F3" stroke-width="4"/>
            <line x1="32" y1="24" x2="44" y2="28" stroke="#2196F3" stroke-width="4"/>

            <!-- 腿部 -->
            <line x1="32" y1="36" x2="20" y2="48" stroke="#2196F3" stroke-width="4"/>
            <line x1="32" y1="36" x2="44" y2="52" stroke="#2196F3" stroke-width="4"/>

            <!-- 速度线条 -->
            <line x1="8" y1="28" x2="16" y2="28" stroke="#FF5722" stroke-width="3"/>
            <line x1="8" y1="36" x2="16" y2="36" stroke="#FF5722" stroke-width="3"/>
        </svg>"""

        secure_svg = """<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">
            <!-- 门框 -->
            <rect x="12" y="8" width="40" height="48" fill="none" stroke="#2196F3" stroke-width="3"/>

            <!-- 门板 -->
            <rect x="20" y="12" width="24" height="40" fill="#2196F3" stroke="white" stroke-width="2"/>

            <!-- 门把手 -->
            <circle cx="40" cy="32" r="3" fill="white"/>
        </svg>"""

        green_svg = """<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">
            <!-- 小树苗 -->
            <rect x="30" y="40" width="4" height="16" fill="#795548"/>
            <circle cx="32" cy="28" r="10" fill="#8BC34A"/>
            <circle cx="24" cy="32" r="6" fill="#AED581"/>
            <circle cx="40" cy="32" r="6" fill="#AED581"/>
        </svg>"""

        # 创建四个方块
        block_layout = QHBoxLayout()
        block_layout.setSpacing(15)
        block_layout.setAlignment(Qt.AlignCenter)

        block_layout.addWidget(create_info_block(privacy_svg, "Privacy", "Local file processing only"))
        block_layout.addWidget(create_info_block(fast_svg, "Fast", "Optimized with latest technology"))
        block_layout.addWidget(create_info_block(secure_svg, "Secure", "No malicious add-ons"))
        block_layout.addWidget(create_info_block(green_svg, "Green", "No pollution to system environment"))

        # 开始按钮
        start_btn = QPushButton("Start")
        start_btn.setFont(QFont(font_str, 12))
        start_btn.clicked.connect(lambda: self.sidebar.setCurrentRow(1))

        # 布局
        layout.addStretch()
        layout.addWidget(label)
        layout.addSpacing(20)
        layout.addWidget(label2)
        layout.addSpacing(20)
        layout.addLayout(block_layout)
        layout.addSpacing(20)
        layout.addWidget(start_btn, alignment=Qt.AlignCenter)
        layout.addStretch()

        return page

    import os
    import threading
    from pdf2docx import Converter
    from PySide6.QtWidgets import QMessageBox

    def start_conversion(self):
        pdf_file = self.file_input.text().strip()
        if not pdf_file:
            QMessageBox.warning(self, "Reminder", "Please select a PDF file first.")
            return

        docx_file = os.path.splitext(pdf_file)[0] + ".docx"

        # 设置进度条为忙碌模式
        self.progress.setRange(0, 0)

        # 启动线程
        self.thread = ConvertThread(pdf_file, docx_file)
        self.thread.finished.connect(self.on_conversion_finished)
        self.thread.error.connect(lambda msg: QMessageBox.critical(self, "Error", msg))
        self.thread.start()

    def on_conversion_finished(self, docx_file):

        self.progress.setTextVisible(False)
        self.progress.setValue(0)

        self.progress.setTextVisible(True)
        self.progress.setFormat("Pending File Selection...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        QMessageBox.information(self, "Completed", f"The output file has been saved at \n{docx_file}")

    def create_function_page(self):
        """创建功能页面"""
        page = QWidget()
        layout = QVBoxLayout()

        # 文件选择器布局
        file_layout = QHBoxLayout()
        self.file_input = QLineEdit()
        self.file_input.setPlaceholderText("Please select your PDF file")
        file_btn = QPushButton("Browse")
        file_btn.clicked.connect(self.select_file)

        file_layout.addWidget(self.file_input)
        file_layout.addWidget(file_btn)

        # 进度条
        self.progress = QProgressBar()
        self.progress.setTextVisible(True)
        self.progress.setFormat("Pending File Selection...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)

        # 转换按钮
        convert_btn = QPushButton("Start Conversion")
        convert_btn.clicked.connect(self.start_conversion)
        layout.addSpacing(20)
        layout.addLayout(file_layout)
        layout.addSpacing(20)
        layout.addWidget(self.progress)
        layout.addSpacing(20)
        layout.addWidget(convert_btn, alignment=Qt.AlignCenter)
        layout.addStretch()

        page.setLayout(layout)
        return page

    def create_about_page(self):
        """创建关于页面"""
        page = QWidget()
        layout = QVBoxLayout()



        label = QLabel(
            "## FreePDF2Docx v1.0\n"
            "---\n"
            "**An Open-Source PDF to Word Conversion Tool**\n\n"
         
            "**Project Information:**\n"
            "* **Developer:** bababoy-227\n"
            "* **GitHub:** [github.com/bababoy-227/FreePDF2Docx](https://github.com/bababoy-227/FreePDF2Docx)\n"
            "* **License:** Distributed under the **GNU GPLv3 License**.\n\n"
            "---\n"
            "*Built with Python and a passion for open-source tools.*"
        )

        # To render the Markdown/HTML correctly
        label.setTextFormat(Qt.MarkdownText)
        label.setOpenExternalLinks(True)

        # Reminder: To render the Markdown/HTML correctly, use:
        # label.setTextFormat(Qt.MarkdownText)
        # label.setOpenExternalLinks(True)
        label.setFont(QFont(font_str, 12))
        label.setAlignment(Qt.AlignCenter)

        layout.addStretch()
        layout.addWidget(label)
        layout.addStretch()

        page.setLayout(layout)
        return page

    def select_file(self):
        """文件选择器功能"""
        file_path, _ = QFileDialog.getOpenFileName(self, "选择 PDF 文件", "", "PDF 文件 (*.pdf)")
        if file_path:
            self.file_input.setText(file_path)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    load_qss(app, "style.qss")  # 加载外部 QSS 样式
    app.setStyle(NoFocusStyle())
    window = PDFtoWordUI()
    window.show()
    sys.exit(app.exec())
