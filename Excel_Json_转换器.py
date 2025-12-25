import sys
import os
import python_calamine
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QListWidget, QLabel, QPushButton, 
                             QTableWidget, QTableWidgetItem, QCheckBox, QHeaderView,
                             QLineEdit, QSplitter, QMessageBox, QProgressBar)
from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtGui import QIcon

# Import the logic from 常规版.py
try:
    from 常规版 import roster_json
except ImportError:
    # If 常规版.py is not importable for some reason, define a placeholder or handle it
    pass

class DropListWidget(QListWidget):
    files_dropped = pyqtSignal(list)

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setSelectionMode(QListWidget.ExtendedSelection)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        files = []
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                path = url.toLocalFile()
                if os.path.isdir(path):
                    for root, dirs, filenames in os.walk(path):
                        for filename in filenames:
                            if not filename.startswith('~$') and (filename.endswith('.xlsx') or filename.endswith('.xls')):
                                files.append(os.path.join(root, filename))
                elif os.path.isfile(path):
                    if path.endswith('.xlsx') or path.endswith('.xls'):
                        files.append(path)
            
            if files:
                self.files_dropped.emit(files)
            event.accept()
        else:
            event.ignore()

class JsonConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel_Json_转换器 作者：小庄-Python办公")
        self.resize(1000, 700)
        
        # Central Widget
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        # Splitter for File List and Config
        splitter = QSplitter(Qt.Horizontal)
        main_layout.addWidget(splitter)

        # Left Panel: File List
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.addWidget(QLabel("1. 拖入Excel文件/文件夹 (Drag Files Here)"))
        self.file_list = DropListWidget()
        self.file_list.files_dropped.connect(self.add_files)
        left_layout.addWidget(self.file_list)
        
        # Button to clear list
        self.clear_btn = QPushButton("清空列表")
        self.clear_btn.clicked.connect(self.clear_files)
        left_layout.addWidget(self.clear_btn)
        
        splitter.addWidget(left_widget)

        # Right Panel: Configuration
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        
        right_layout.addWidget(QLabel("2. 配置列 (Configure Columns)"))
        self.col_table = QTableWidget()
        self.col_table.setColumnCount(5)
        self.col_table.setHorizontalHeaderLabels(["列名", "唯一项", "值", "是否累加", "映射名"])
        header = self.col_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Stretch)
        header.setSectionResizeMode(4, QHeaderView.Stretch)
        right_layout.addWidget(self.col_table)
        
        # JSON Name Configuration
        name_layout = QHBoxLayout()
        name_layout.addWidget(QLabel("JSON文件名 (默认为文件前缀):"))
        self.json_name_edit = QLineEdit()
        self.json_name_edit.setPlaceholderText("留空则使用原文件名 (Empty for auto)")
        name_layout.addWidget(self.json_name_edit)
        right_layout.addLayout(name_layout)

        # Process Button
        self.process_btn = QPushButton("开始转换 (Start Process)")
        self.process_btn.clicked.connect(self.start_processing)
        self.process_btn.setHeight = 40
        self.process_btn.setStyleSheet("font-weight: bold; padding: 10px;")
        right_layout.addWidget(self.process_btn)

        # Progress Bar
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        right_layout.addWidget(self.progress_bar)

        splitter.addWidget(right_widget)
        splitter.setSizes([300, 700])

        self.current_headers = []

    def add_files(self, files):
        existing_files = {self.file_list.item(i).text() for i in range(self.file_list.count())}
        first_load = self.file_list.count() == 0
        
        for f in files:
            if f not in existing_files:
                self.file_list.addItem(f)
        
        if first_load and files:
            self.load_headers(files[0])

    def clear_files(self):
        self.file_list.clear()
        self.col_table.setRowCount(0)
        self.current_headers = []

    def load_headers(self, file_path):
        try:
            with open(file_path, 'rb') as f:
                xls = python_calamine.CalamineWorkbook.from_filelike(f)
                sheet = xls.get_sheet_by_index(0)
                rows = sheet.to_python()
                # Handle empty sheet
                if not rows:
                    return
                
                # Get headers (first row)
                self.current_headers = list(map(str, rows[0]))
                self.populate_table()
                
        except Exception as e:
            QMessageBox.warning(self, "读取错误", f"无法读取文件头: {str(e)}")

    def populate_table(self):
        self.col_table.setRowCount(len(self.current_headers))
        for row, col_name in enumerate(self.current_headers):
            # Column Name
            item_name = QTableWidgetItem(col_name)
            item_name.setFlags(item_name.flags() ^ Qt.ItemIsEditable) # Read only
            self.col_table.setItem(row, 0, item_name)
            
            # Key Checkbox
            key_cb = QTableWidgetItem()
            key_cb.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            key_cb.setCheckState(Qt.Unchecked)
            self.col_table.setItem(row, 1, key_cb)
            
            # Value Checkbox
            val_cb = QTableWidgetItem()
            val_cb.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            val_cb.setCheckState(Qt.Unchecked)
            self.col_table.setItem(row, 2, val_cb)
            
            # Accumulate Checkbox
            acc_cb = QTableWidgetItem()
            acc_cb.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            acc_cb.setCheckState(Qt.Unchecked)
            self.col_table.setItem(row, 3, acc_cb)
            
            # Mapping Edit
            map_edit = QTableWidgetItem("")
            self.col_table.setItem(row, 4, map_edit)

    def start_processing(self):
        if self.file_list.count() == 0:
            QMessageBox.warning(self, "提示", "请先添加文件")
            return

        # Gather Configuration
        key_columns = []
        value_columns = []
        accumulate_or_not = []
        columns_mapping = {}

        for row in range(self.col_table.rowCount()):
            col_name = self.col_table.item(row, 0).text()
            
            if self.col_table.item(row, 1).checkState() == Qt.Checked:
                key_columns.append(col_name)
            
            if self.col_table.item(row, 2).checkState() == Qt.Checked:
                value_columns.append(col_name)
            
            if self.col_table.item(row, 3).checkState() == Qt.Checked:
                accumulate_or_not.append(col_name)
            
            mapping_text = self.col_table.item(row, 4).text().strip()
            if mapping_text:
                columns_mapping[col_name] = mapping_text

        if not key_columns:
            QMessageBox.warning(self, "配置错误", "请至少选择一个 Key 列")
            return
        
        if not value_columns:
            QMessageBox.warning(self, "配置错误", "请至少选择一个 Value 列")
            return

        # Process Files
        files_to_process = [self.file_list.item(i).text() for i in range(self.file_list.count())]
        custom_json_name = self.json_name_edit.text().strip()
        
        self.progress_bar.setVisible(True)
        self.progress_bar.setRange(0, len(files_to_process))
        self.progress_bar.setValue(0)
        
        success_count = 0
        errors = []

        for i, file_path in enumerate(files_to_process):
            try:
                # Determine JSON name
                if custom_json_name:
                    # If multiple files, append index or use name if it's just one file?
                    # Requirement says "Default file name prefix".
                    # If user provides a name, we use it. If multiple files, we might overwrite or should append.
                    # Let's assume custom name is a prefix or exact name if single file.
                    if len(files_to_process) > 1:
                        base_name = custom_json_name + "_" + os.path.splitext(os.path.basename(file_path))[0]
                    else:
                        base_name = custom_json_name
                else:
                    base_name = os.path.splitext(os.path.basename(file_path))[0]
                
                roster_json(
                    file_path=file_path,
                    key_columns=key_columns,
                    value_columns=value_columns,
                    json_name=base_name,
                    accumulate_or_not=accumulate_or_not,
                    columns_mapping=columns_mapping
                )
                success_count += 1
            except Exception as e:
                errors.append(f"{os.path.basename(file_path)}: {str(e)}")
            
            self.progress_bar.setValue(i + 1)
            QApplication.processEvents() # Keep UI responsive

        self.progress_bar.setVisible(False)
        
        msg = f"处理完成!\n成功: {success_count}\n失败: {len(errors)}"
        if errors:
            msg += "\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                msg += "\n..."
        
        QMessageBox.information(self, "结果", msg)

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = JsonConverterApp()
    window.show()
    sys.exit(app.exec_())
