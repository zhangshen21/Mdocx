import sys
import os
import time
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QLabel, QVBoxLayout, QWidget, QPushButton,
    QFileDialog, QMessageBox, QProgressBar, QHBoxLayout, QFrame
)
from PySide6.QtCore import Qt, QMimeData, QThread, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QFont, QIcon, QPixmap, QColor, QLinearGradient, QBrush, QPalette
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
import markdown
from bs4 import BeautifulSoup


class ConversionThread(QThread):
    progress = Signal(int)
    finished = Signal(bool, str)
    error = Signal(str)

    def __init__(self, md_file_path, word_file_path):
        super().__init__()
        self.md_file_path = md_file_path
        self.word_file_path = word_file_path

    def run(self):
        try:
            # 读取 Markdown 文件内容
            with open(self.md_file_path, 'r', encoding='utf-8') as md_file:
                md_content = md_file.read()
            self.progress.emit(20)

            # 将 Markdown 转换为 HTML
            html_content = markdown.markdown(md_content, extensions=['markdown.extensions.extra'])
            self.progress.emit(40)

            # 使用 BeautifulSoup 解析 HTML
            soup = BeautifulSoup(html_content, 'html.parser')
            self.progress.emit(60)

            # 创建 Word 文档
            doc = Document()
            self.progress.emit(65)

            # 设置全局字体为仿宋
            style = doc.styles['Normal']
            style.font.name = '仿宋'
            style.font.size = Pt(12)
            style._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')

            # 遍历 HTML 元素并添加到 Word 文档
            for element in soup.descendants:
                if element.name == 'h1':
                    heading = doc.add_heading(element.text.strip(), level=1)
                    heading.style.font.name = '黑体'
                    heading.style.font.size = Pt(18)
                    heading.style._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                elif element.name == 'h2':
                    heading = doc.add_heading(element.text.strip(), level=2)
                    heading.style.font.name = '黑体'
                    heading.style.font.size = Pt(16)
                    heading.style._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                elif element.name == 'h3':
                    heading = doc.add_heading(element.text.strip(), level=3)
                    heading.style.font.name = '黑体'
                    heading.style.font.size = Pt(14)
                    heading.style._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                elif element.name == 'p':
                    paragraph = doc.add_paragraph(element.text.strip())
                    for run in paragraph.runs:
                        run.font.name = '仿宋'
                        run.font.size = Pt(12)
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
                elif element.name == 'li':
                    paragraph = doc.add_paragraph(element.text.strip(), style='List Bullet')
                    for run in paragraph.runs:
                        run.font.name = '仿宋'
                        run.font.size = Pt(12)
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
                elif element.name == 'pre':
                    # 处理代码块
                    paragraph = doc.add_paragraph()
                    paragraph.paragraph_format.left_indent = Pt(20)
                    run = paragraph.add_run(element.text.strip())
                    run.font.name = 'Consolas'
                    run.font.size = Pt(10)
                    run.font.color.rgb = 0x333333
                    paragraph.style = "Intense Quote"

            self.progress.emit(90)

            # 保存为 Word 文件
            doc.save(self.word_file_path)
            self.progress.emit(100)
            self.finished.emit(True, self.word_file_path)
            
        except Exception as e:
            self.error.emit(f"转换失败：{str(e)}")
            self.finished.emit(False, "")


class ModernMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Mdocx - Markdown 转 Word 工具")
        self.setAcceptDrops(True)
        self.setMinimumSize(700, 500)
        
        # 设置窗口图标
        try:
            # 使用绝对路径引用图标文件
            icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icon.ico")
            self.setWindowIcon(QIcon(icon_path))
        except:
            pass  # 如果图标不存在则忽略

        # 设置全局字体
        font = QFont("Microsoft YaHei UI", 10)
        QApplication.setFont(font)

        # 创建主部件
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        
        # 主布局
        main_layout = QVBoxLayout(self.central_widget)
        main_layout.setContentsMargins(30, 30, 30, 30)
        main_layout.setSpacing(20)

        # 标题
        title_label = QLabel("Markdown 转 Word 转换器")
        title_label.setAlignment(Qt.AlignCenter)
        title_label.setStyleSheet("""
            QLabel {
                font-size: 24px;
                font-weight: bold;
                color: #2c3e50;
                margin-bottom: 20px;
            }
        """)
        main_layout.addWidget(title_label)

        # 分隔线
        separator = QFrame()
        separator.setFrameShape(QFrame.HLine)
        separator.setFrameShadow(QFrame.Sunken)
        separator.setStyleSheet("background-color: #e0e0e0;")
        main_layout.addWidget(separator)

        # 文件拖放区域
        self.drop_area = QWidget()
        self.drop_area.setObjectName("DropArea")
        self.drop_area.setMinimumHeight(200)
        drop_layout = QVBoxLayout(self.drop_area)
        drop_layout.setAlignment(Qt.AlignCenter)
        
        # 添加拖放图标
        icon_label = QLabel()
        icon_pixmap = QPixmap(":icon/drag_drop").scaled(80, 80, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        icon_label.setPixmap(icon_pixmap)
        icon_label.setAlignment(Qt.AlignCenter)
        drop_layout.addWidget(icon_label)
        
        # 添加拖放提示
        self.drop_label = QLabel("拖拽 Markdown 文件到此处或点击下方按钮选择文件")
        self.drop_label.setAlignment(Qt.AlignCenter)
        self.drop_label.setStyleSheet("font-size: 16px; color: #7f8c8d;")
        drop_layout.addWidget(self.drop_label)
        
        # 添加文件信息标签
        self.file_info = QLabel("")
        self.file_info.setAlignment(Qt.AlignCenter)
        self.file_info.setStyleSheet("font-size: 14px; color: #3498db;")
        drop_layout.addWidget(self.file_info)
        
        # 设置拖放区域样式
        self.drop_area.setStyleSheet("""
            #DropArea {
                background-color: #f8f9fa;
                border: 2px dashed #bdc3c7;
                border-radius: 10px;
                padding: 20px;
            }
            #DropArea:hover {
                background-color: #edf2f7;
                border-color: #3498db;
            }
        """)
        main_layout.addWidget(self.drop_area)

        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                height: 20px;
                text-align: center;
                border-radius: 10px;
                background-color: #e0e0e0;
            }
            QProgressBar::chunk {
                background-color: #3498db;
                border-radius: 10px;
            }
        """)
        self.progress_bar.hide()
        main_layout.addWidget(self.progress_bar)

        # 按钮区域
        button_layout = QHBoxLayout()
        button_layout.setSpacing(20)

        # 选择文件按钮
        self.select_button = QPushButton("选择 Markdown 文件")
        self.select_button.setIcon(QIcon.fromTheme("document-open"))
        self.select_button.setStyleSheet("""
            QPushButton {
                background-color: #3498db;
                color: white;
                font-size: 14px;
                font-weight: bold;
                padding: 12px 20px;
                border-radius: 5px;
                border: none;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton:pressed {
                background-color: #1c6ea4;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
            }
        """)
        self.select_button.clicked.connect(self.select_file)
        button_layout.addWidget(self.select_button)

        # 转换按钮
        self.convert_button = QPushButton("转换为 Word")
        self.convert_button.setIcon(QIcon.fromTheme("document-save"))
        self.convert_button.setStyleSheet("""
            QPushButton {
                background-color: #2ecc71;
                color: white;
                font-size: 14px;
                font-weight: bold;
                padding: 12px 20px;
                border-radius: 5px;
                border: none;
            }
            QPushButton:hover {
                background-color: #27ae60;
            }
            QPushButton:pressed {
                background-color: #219653;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
            }
        """)
        self.convert_button.setEnabled(False)
        self.convert_button.clicked.connect(self.convert_to_word)
        button_layout.addWidget(self.convert_button)

        main_layout.addLayout(button_layout)

        # 状态栏
        self.status_bar = self.statusBar()
        self.status_bar.setStyleSheet("""
            QStatusBar {
                background-color: #f0f4f8;
                color: #7f8c8d;
                font-size: 12px;
                padding: 5px;
            }
        """)
        self.status_bar.showMessage("就绪")

        # 当前文件路径
        self.current_file_path = None
        self.conversion_thread = None

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        for url in event.mimeData().urls():
            file_path = url.toLocalFile()
            if file_path.endswith(".md"):
                self.current_file_path = file_path
                self.drop_label.setText("文件已加载")
                self.file_info.setText(os.path.basename(file_path))
                self.convert_button.setEnabled(True)
                self.status_bar.showMessage(f"已加载文件: {os.path.basename(file_path)}")
                return
        self.status_bar.showMessage("错误: 仅支持 Markdown 文件！")
        QMessageBox.warning(self, "错误", "仅支持 Markdown 文件！")

    def select_file(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "选择 Markdown 文件", "", "Markdown 文件 (*.md)")
        if file_path:
            self.current_file_path = file_path
            self.drop_label.setText("文件已加载")
            self.file_info.setText(os.path.basename(file_path))
            self.convert_button.setEnabled(True)
            self.status_bar.showMessage(f"已加载文件: {os.path.basename(file_path)}")

    def convert_to_word(self):
        if not self.current_file_path:
            QMessageBox.warning(self, "错误", "请先选择 Markdown 文件！")
            return

        save_path, _ = QFileDialog.getSaveFileName(self, "保存为 Word 文件", "", "Word 文件 (*.docx)")
        if not save_path:
            return

        # 显示进度条
        self.progress_bar.show()
        self.progress_bar.setValue(0)
        self.set_ui_enabled(False)
        self.status_bar.showMessage("转换中...")

        # 创建并启动转换线程
        self.conversion_thread = ConversionThread(self.current_file_path, save_path)
        self.conversion_thread.progress.connect(self.progress_bar.setValue)
        self.conversion_thread.finished.connect(self.on_conversion_finished)
        self.conversion_thread.error.connect(self.on_conversion_error)
        self.conversion_thread.start()

    def on_conversion_finished(self, success, file_path):
        self.set_ui_enabled(True)
        self.progress_bar.hide()
        
        if success:
            self.status_bar.showMessage(f"转换成功: {os.path.basename(file_path)}")
            QMessageBox.information(self, "成功", f"文件已成功转换为 Word：\n{file_path}")
        else:
            self.status_bar.showMessage("转换失败")

    def on_conversion_error(self, message):
        self.set_ui_enabled(True)
        self.progress_bar.hide()
        self.status_bar.showMessage("转换失败")
        QMessageBox.critical(self, "错误", message)

    def set_ui_enabled(self, enabled):
        self.select_button.setEnabled(enabled)
        self.convert_button.setEnabled(enabled and self.current_file_path is not None)
        self.drop_area.setEnabled(enabled)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    
    # 设置应用样式
    app.setStyle("Fusion")
    
    # 设置调色板
    palette = app.palette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#f8f9fa"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#2c3e50"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#f0f4f8"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#2c3e50"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#2c3e50"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#2c3e50"))
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#3498db"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
    app.setPalette(palette)
    
    # 设置应用样式表
    app.setStyleSheet("""
        QToolTip {
            background-color: #2c3e50;
            color: #ffffff;
            border: 1px solid #3498db;
            border-radius: 4px;
            padding: 4px;
        }
    """)
    
    window = ModernMainWindow()
    window.show()
    sys.exit(app.exec())