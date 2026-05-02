import sys
import os
import pandas as pd
import traceback
from pathlib import Path
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QPushButton,
    QLabel, QFileDialog, QTextEdit, QLineEdit, QGridLayout, QProgressBar,
    QGroupBox, QHBoxLayout, QScrollArea, QFrame
)
from PyQt6.QtCore import QThread, pyqtSignal, Qt
from PyQt6.QtGui import QDragEnterEvent, QDropEvent

from src.core.processor import DataProcessor


class Worker(QThread):
    progress = pyqtSignal(int)
    log = pyqtSignal(str)
    finished = pyqtSignal(str)

    def __init__(self, files, output_dir, change_threshold, spike_std_dev, time_keywords, column_configs):
        super().__init__()
        self.files = files
        self.output_dir = Path(output_dir)
        self.change_threshold = change_threshold
        self.spike_std_dev = spike_std_dev
        self.time_keywords = time_keywords
        self.column_configs = column_configs

    def run(self):
        total_files = len(self.files)
        all_reports = []

        for i, file_path in enumerate(self.files):
            try:
                self.log.emit(f'正在处理: {Path(file_path).name}...')
                processor = DataProcessor(
                    file_path=file_path,
                    output_dir=self.output_dir,
                    change_threshold=self.change_threshold,
                    spike_std_dev=self.spike_std_dev,
                    time_keywords=self.time_keywords,
                    column_configs=self.column_configs
                )
                _, report_df = processor.process()

                if not report_df.empty:
                    all_reports.append(report_df)

                self.log.emit(f'{Path(file_path).name} 处理成功。')
            except Exception as e:
                error_details = traceback.format_exc()
                self.log.emit(f'!!!!!! 处理 {Path(file_path).name} 时发生严重错误 !!!!!!')
                self.log.emit(f'错误详情 (请将以下所有内容复制给我):')
                self.log.emit(f'-------------------------------------')
                self.log.emit(error_details)
                self.log.emit(f'-------------------------------------')

            self.progress.emit(int(((i + 1) / total_files) * 100))

        if all_reports:
            try:
                summary_df = pd.concat(all_reports, ignore_index=True)
                summary_path = self.output_dir / '异常报告.xlsx'
                summary_df.to_excel(summary_path, index=False, engine='openpyxl')
                self.log.emit(f'所有异常信息已汇总到: {summary_path}')
            except Exception as e:
                error_details = traceback.format_exc()
                self.log.emit(f'!!!!!! 创建总报告时发生严重错误 !!!!!!')
                self.log.emit(f'错误详情 (请将以下所有内容复制给我):')
                self.log.emit(f'-------------------------------------')
                self.log.emit(error_details)
                self.log.emit(f'-------------------------------------')

        self.finished.emit(str(self.output_dir))


class DropArea(QLabel):
    filesDropped = pyqtSignal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("dropArea")
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setTextFormat(Qt.TextFormat.RichText)
        self.setText("将 Excel 文件或包含文件的文件夹拖拽到此处")
        self.setStyleSheet("")
        self._empty_text = "将 Excel 文件或包含文件的文件夹拖拽到此处"

    def set_preview(self, files: list[str]):
        if not files:
            self.setText(self._empty_text)
            return

        stems = [Path(f).stem for f in files if f]
        stems = [s for s in stems if s]
        if not stems:
            self.setText(self._empty_text)
            return

        display = stems[0] if len(stems) == 1 else f"{stems[0]} + {len(stems) - 1}"
        self.setText(f"""
            <div style="text-align:center; padding: 8px 0;">
                <div style="font-size:36px; line-height:40px; color:#93c5fd; margin-bottom:6px;">📊</div>
                <div style="font-size:16px; font-weight:800; color:#e0f2fe;">{display}</div>
            </div>
        """)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        files = []
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isdir(path):
                for root, _, filenames in os.walk(path):
                    for filename in filenames:
                        if filename.lower().endswith(('.xlsx', '.xls')):
                            files.append(os.path.join(root, filename))
            elif path.lower().endswith(('.xlsx', '.xls')):
                files.append(path)

        if files:
            self.filesDropped.emit(files)


class ColumnConfigWidget(QFrame):
    def __init__(self, parent=None, config_id=0):
        super().__init__(parent)
        self.setObjectName("columnConfigCard")
        self.config_id = config_id
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setStyleSheet("")

        layout = QGridLayout(self)
        layout.setSpacing(4)
        layout.setContentsMargins(6, 6, 6, 6)

        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("给这组检测起个名字，如：正向有功")
        self.keywords_edit = QLineEdit()
        self.keywords_edit.setPlaceholderText("列名关键词，用逗号分隔，如：正向,有功")
        self.remove_btn = QPushButton("删除")
        self.remove_btn.setFixedWidth(50)
        self.remove_btn.setStyleSheet("""
            QPushButton {
                background-color: #7f1d1d;
                border: 1px solid #b91c1c;
                color: #fee2e2;
                font-size: 11px;
                padding: 2px;
            }
            QPushButton:hover {
                background-color: #991b1b;
            }
        """)

        layout.addWidget(QLabel("检测名称:"), 0, 0)
        layout.addWidget(self.name_edit, 0, 1)
        layout.addWidget(self.remove_btn, 0, 2)
        layout.addWidget(QLabel("匹配关键词:"), 1, 0)
        layout.addWidget(self.keywords_edit, 1, 1, 1, 2)

    def get_config(self):
        name = self.name_edit.text().strip()
        keywords_text = self.keywords_edit.text().strip()
        keywords = [k.strip() for k in keywords_text.split(',') if k.strip()]
        return {
            'id': self.config_id,
            'name': name if name else f'检测{self.config_id + 1}',
            'keywords': keywords
        }


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("IntelliMeter Cleaner")
        self.setGeometry(100, 100, 900, 700)
        self.files_to_process = []
        self.column_config_widgets = []
        self.config_counter = 0
        self.current_theme = "dark"

        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        main_layout.setContentsMargins(16, 16, 16, 16)
        main_layout.setSpacing(10)
        
        # === 顶部品牌栏 ===
        header = QFrame()
        header.setObjectName("headerCard")
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(14, 10, 14, 10)
        header_layout.setSpacing(6)

        title_layout = QVBoxLayout()
        title_layout.setSpacing(0)
        title = QLabel("IntelliMeter Cleaner")
        title.setObjectName("appTitle")
        subtitle = QLabel("电表数据异常检测与修复工具")
        subtitle.setObjectName("appSubtitle")
        title_layout.addWidget(title)
        title_layout.addWidget(subtitle)
        header_layout.addLayout(title_layout)
        header_layout.addStretch()

        self.theme_toggle_btn = QPushButton("切换浅色模式")
        self.theme_toggle_btn.setObjectName("secondaryBtn")
        self.theme_toggle_btn.clicked.connect(self.toggle_theme)
        header_layout.addWidget(self.theme_toggle_btn)

        main_layout.addWidget(header)

        # === 拖拽区域 ===
        self.drop_area = DropArea(self)
        self.drop_area.setMinimumHeight(100)
        main_layout.addWidget(self.drop_area, 1)

        # === 基础配置区域 ===
        base_group = QGroupBox("基础配置")
        base_layout = QGridLayout(base_group)

        self.output_path_edit = QLineEdit(os.path.join(os.path.expanduser("~"), "Desktop", "修复结果"))
        self.browse_button = QPushButton("选择路径")
        self.change_thresh_edit = QLineEdit("300000")
        self.spike_dev_edit = QLineEdit("3.0")
        self.time_keywords_edit = QLineEdit("时间,time,date,日期")

        base_layout.addWidget(QLabel("输出路径:"), 0, 0)
        base_layout.addWidget(self.output_path_edit, 0, 1)
        base_layout.addWidget(self.browse_button, 0, 2)
        base_layout.addWidget(QLabel("换表突变阈值:"), 1, 0)
        base_layout.addWidget(self.change_thresh_edit, 1, 1)
        base_layout.addWidget(QLabel("毛刺标准差倍数:"), 2, 0)
        base_layout.addWidget(self.spike_dev_edit, 2, 1)
        base_layout.addWidget(QLabel("时间列关键词 (逗号分隔):"), 3, 0)
        base_layout.addWidget(self.time_keywords_edit, 3, 1, 1, 2)

        main_layout.addWidget(base_group)

        # === 数据列检测配置区域 ===
        column_group = QGroupBox("数据列检测配置 (可添加多组，每组对应一列数据)")
        column_group_layout = QVBoxLayout(column_group)

        # 滚动区域容纳多组配置
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setMaximumHeight(200)
        self.column_configs_container = QWidget()
        self.column_configs_layout = QVBoxLayout(self.column_configs_container)
        self.column_configs_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.column_configs_layout.setSpacing(4)
        scroll.setWidget(self.column_configs_container)
        column_group_layout.addWidget(scroll)

        # 添加按钮
        btn_layout = QHBoxLayout()
        self.add_column_btn = QPushButton("+ 添加检测列")
        self.add_column_btn.setObjectName("secondaryBtn")
        btn_layout.addWidget(self.add_column_btn)
        btn_layout.addStretch()
        column_group_layout.addLayout(btn_layout)

        main_layout.addWidget(column_group)

        # === 日志和进度 ===
        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)
        self.progress_bar = QProgressBar()
        self.start_button = QPushButton("开始转换")
        self.start_button.setObjectName("primaryBtn")
        self.open_folder_button = QPushButton("打开结果文件夹")
        self.open_folder_button.setObjectName("secondaryBtn")
        self.open_folder_button.setEnabled(False)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(8)
        action_layout.addWidget(self.start_button, 2)
        action_layout.addWidget(self.open_folder_button, 1)

        main_layout.addWidget(self.log_area, 1)
        main_layout.addWidget(self.progress_bar)
        main_layout.addLayout(action_layout)

        # === 信号连接 ===
        self.browse_button.clicked.connect(self.browse_output_path)
        self.start_button.clicked.connect(self.start_processing)
        self.open_folder_button.clicked.connect(self.open_output_folder)
        self.drop_area.filesDropped.connect(self.add_files)
        self.add_column_btn.clicked.connect(self.add_column_config)

        # 默认添加一组配置
        self.add_column_config()
        self._apply_modern_theme()

    def _apply_modern_theme(self):
        if self.current_theme == "dark":
            self.setStyleSheet(self._dark_stylesheet())
        else:
            self.setStyleSheet(self._light_stylesheet())

    def toggle_theme(self):
        self.current_theme = "light" if self.current_theme == "dark" else "dark"
        self.theme_toggle_btn.setText("切换深色模式" if self.current_theme == "light" else "切换浅色模式")
        self._apply_modern_theme()

    def _dark_stylesheet(self):
        return """
            QMainWindow, QWidget {
                background-color: #0f172a;
                color: #e2e8f0;
                font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                font-size: 13px;
            }
            QFrame#headerCard {
                border: 1px solid #334155;
                border-radius: 10px;
                background-color: #111827;
            }
            QLabel#appTitle {
                font-size: 19px;
                font-weight: 700;
                color: #dbeafe;
            }
            QLabel#appSubtitle {
                color: #93c5fd;
                font-size: 12px;
            }
            QLabel#dropArea {
                border: 2px dashed #60a5fa;
                border-radius: 10px;
                font-size: 16px;
                font-weight: 600;
                color: #bfdbfe;
                background-color: #0b1220;
            }
            QFrame#columnConfigCard {
                border: 1px solid #334155;
                border-radius: 8px;
                background-color: #1e293b;
                margin: 2px;
                padding: 4px;
            }

            QGroupBox {
                border: 1px solid #334155;
                border-radius: 10px;
                margin-top: 14px;
                padding-top: 12px;
                background-color: #111827;
                font-weight: 600;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 6px;
                color: #93c5fd;
            }

            QLabel {
                color: #cbd5e1;
            }

            QLineEdit {
                border: 1px solid #334155;
                border-radius: 8px;
                padding: 8px 10px;
                background-color: #0b1220;
                color: #f8fafc;
                selection-background-color: #2563eb;
            }
            QLineEdit:focus {
                border: 1px solid #3b82f6;
                background-color: #111827;
            }

            QTextEdit {
                border: 1px solid #334155;
                border-radius: 10px;
                background-color: #0b1220;
                color: #d1d5db;
                padding: 8px;
            }

            QPushButton#primaryBtn {
                border: 1px solid #3b82f6;
                border-radius: 8px;
                background-color: #2563eb;
                color: #ffffff;
                padding: 8px 14px;
                font-weight: 600;
            }
            QPushButton#primaryBtn:hover {
                background-color: #3b82f6;
            }
            QPushButton#primaryBtn:pressed {
                background-color: #1d4ed8;
            }
            QPushButton#primaryBtn:disabled {
                background-color: #334155;
                border-color: #334155;
                color: #94a3b8;
            }
            QPushButton#secondaryBtn {
                border: 1px solid #475569;
                border-radius: 8px;
                background-color: #1e293b;
                color: #e2e8f0;
                padding: 8px 14px;
                font-weight: 600;
            }
            QPushButton#secondaryBtn:hover {
                background-color: #334155;
            }
            QPushButton#secondaryBtn:disabled {
                background-color: #1e293b;
                color: #64748b;
                border-color: #334155;
            }

            QScrollArea {
                border: 1px solid #334155;
                border-radius: 8px;
                background-color: #0b1220;
            }

            QProgressBar {
                border: 1px solid #334155;
                border-radius: 8px;
                background-color: #0b1220;
                text-align: center;
                color: #e2e8f0;
                min-height: 20px;
            }
            QProgressBar::chunk {
                border-radius: 7px;
                background-color: #22c55e;
            }
        """

    def _light_stylesheet(self):
        return """
            QMainWindow, QWidget {
                background-color: #f1f5f9;
                color: #0f172a;
                font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                font-size: 13px;
            }
            QFrame#headerCard {
                border: 1px solid #cbd5e1;
                border-radius: 10px;
                background-color: #ffffff;
            }
            QLabel#appTitle {
                font-size: 19px;
                font-weight: 700;
                color: #1d4ed8;
            }
            QLabel#appSubtitle {
                color: #475569;
                font-size: 12px;
            }
            QLabel#dropArea {
                border: 2px dashed #3b82f6;
                border-radius: 10px;
                font-size: 16px;
                font-weight: 600;
                color: #1e3a8a;
                background-color: #f8fafc;
            }
            QFrame#columnConfigCard {
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                background-color: #f8fafc;
                margin: 2px;
                padding: 4px;
            }
            QGroupBox {
                border: 1px solid #cbd5e1;
                border-radius: 10px;
                margin-top: 14px;
                padding-top: 12px;
                background-color: #ffffff;
                font-weight: 600;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 6px;
                color: #1e40af;
            }
            QLabel {
                color: #334155;
            }
            QLineEdit {
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                padding: 8px 10px;
                background-color: #ffffff;
                color: #0f172a;
                selection-background-color: #60a5fa;
            }
            QLineEdit:focus {
                border: 1px solid #3b82f6;
            }
            QTextEdit {
                border: 1px solid #cbd5e1;
                border-radius: 10px;
                background-color: #ffffff;
                color: #334155;
                padding: 8px;
            }
            QPushButton#primaryBtn {
                border: 1px solid #2563eb;
                border-radius: 8px;
                background-color: #2563eb;
                color: #ffffff;
                padding: 8px 14px;
                font-weight: 600;
            }
            QPushButton#primaryBtn:hover {
                background-color: #3b82f6;
            }
            QPushButton#primaryBtn:disabled {
                background-color: #94a3b8;
                border-color: #94a3b8;
                color: #e2e8f0;
            }
            QPushButton#secondaryBtn {
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                background-color: #ffffff;
                color: #0f172a;
                padding: 8px 14px;
                font-weight: 600;
            }
            QPushButton#secondaryBtn:hover {
                background-color: #f8fafc;
            }
            QPushButton#secondaryBtn:disabled {
                background-color: #f1f5f9;
                color: #94a3b8;
            }
            QScrollArea {
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                background-color: #ffffff;
            }
            QProgressBar {
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                background-color: #ffffff;
                text-align: center;
                color: #334155;
                min-height: 20px;
            }
            QProgressBar::chunk {
                border-radius: 7px;
                background-color: #16a34a;
            }
        """

    def add_column_config(self):
        config_widget = ColumnConfigWidget(config_id=self.config_counter)
        config_widget.remove_btn.clicked.connect(lambda: self.remove_column_config(config_widget))
        self.column_configs_layout.addWidget(config_widget)
        self.column_config_widgets.append(config_widget)
        self.config_counter += 1

    def remove_column_config(self, widget):
        if len(self.column_config_widgets) <= 1:
            self.log_area.append("提示: 至少需要保留一组检测配置。")
            return
        self.column_configs_layout.removeWidget(widget)
        widget.deleteLater()
        self.column_config_widgets.remove(widget)

    def add_files(self, files):
        self.files_to_process = []
        self.files_to_process.extend(files)
        self.drop_area.set_preview(files)
        self.log_area.setText(f"已添加 {len(files)} 个文件。准备就绪。")

    def browse_output_path(self):
        path = QFileDialog.getExistingDirectory(self, "选择输出文件夹")
        if path:
            self.output_path_edit.setText(path)

    def start_processing(self):
        if not self.files_to_process:
            self.log_area.append("错误: 没有要处理的文件。请先拖拽文件。")
            return

        output_dir = self.output_path_edit.text()
        if not os.path.exists(output_dir):
            try:
                os.makedirs(output_dir)
            except Exception as e:
                self.log_area.append(f"创建输出目录失败: {e}")
                return

        try:
            change_thresh = float(self.change_thresh_edit.text())
            spike_std = float(self.spike_dev_edit.text())

            time_keywords_text = self.time_keywords_edit.text()
            time_keywords = [k.strip() for k in time_keywords_text.split(',') if k.strip()]
            if not time_keywords:
                self.log_area.append("错误: 时间列关键词不能为空。")
                return
        except ValueError:
            self.log_area.append("错误: 阈值必须是数字。")
            return

        # 收集所有列检测配置
        column_configs = []
        for widget in self.column_config_widgets:
            config = widget.get_config()
            if not config['keywords']:
                self.log_area.append(f"错误: 检测配置 '{config['name']}' 的关键词不能为空。")
                return
            column_configs.append(config)

        self.start_button.setEnabled(False)
        self.open_folder_button.setEnabled(False)
        self.progress_bar.setValue(0)

        self.worker = Worker(self.files_to_process, output_dir, change_thresh, spike_std, time_keywords, column_configs)
        self.worker.progress.connect(self.progress_bar.setValue)
        self.worker.log.connect(self.log_area.append)
        self.worker.finished.connect(self.on_finished)
        self.worker.start()

    def on_finished(self, output_path):
        self.log_area.append("全部处理完成！")
        self.start_button.setEnabled(True)
        self.open_folder_button.setEnabled(True)
        self.last_output_path = output_path

    def open_output_folder(self):
        if hasattr(self, 'last_output_path') and os.path.exists(self.last_output_path):
            os.startfile(self.last_output_path)
        else:
            self.log_area.append("错误: 输出文件夹不存在或尚未创建。")


def run_ui():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
