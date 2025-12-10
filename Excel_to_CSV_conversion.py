import sys
import os
import csv
import chardet
import python_calamine
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QLabel, QLineEdit, QPushButton, 
                             QTreeWidget, QTreeWidgetItem, QFileDialog, 
                             QMessageBox, QGroupBox, QRadioButton, QButtonGroup,
                             QProgressBar, QHeaderView)
from PyQt5.QtCore import Qt, QThread, pyqtSignal

class ConversionWorker(QThread):
    progress_signal = pyqtSignal(int, int) # current, total
    finished_signal = pyqtSignal(int, int) # success_count, error_count
    log_signal = pyqtSignal(str, str, str) # item_path, status, message

    def __init__(self, items, target_dir):
        super().__init__()
        self.items = items
        self.target_dir = target_dir
        self.is_running = True

    def run(self):
        success_count = 0
        error_count = 0
        total = len(self.items)
        
        for i, item in enumerate(self.items):
            if not self.is_running:
                break
            
            try:
                if item['type'] == 'csv':
                    self.convert_csv(item['path'])
                elif item['type'] == 'sheet':
                    self.convert_sheet(item['path'], item['sheet'])
                
                success_count += 1
                self.log_signal.emit(item['unique_id'], "OK", "Success")
            except Exception as e:
                error_count += 1
                self.log_signal.emit(item['unique_id'], "Error", str(e))
            
            self.progress_signal.emit(i + 1, total)

        self.finished_signal.emit(success_count, error_count)

    def convert_csv(self, file_path):
        filename = os.path.basename(file_path)
        with open(file_path, 'rb') as f:
            raw = f.read(10000)
            result = chardet.detect(raw)
            encoding = result['encoding'] or 'utf-8'

        with open(file_path, 'r', encoding=encoding, newline='', errors='replace') as f_r:
            reader = csv.reader(f_r)
            save_path = os.path.join(self.target_dir, filename)
            with open(save_path, 'w', encoding='utf-8', newline='') as f_w:
                writer = csv.writer(f_w)
                writer.writerows(reader)

    def convert_sheet(self, file_path, sheet_name):
        with open(file_path, 'rb') as f:
            workbook = python_calamine.CalamineWorkbook.from_filelike(f)
            sheet = workbook.get_sheet_by_name(sheet_name)
            data = sheet.to_python()
            
            base_name = os.path.splitext(os.path.basename(file_path))[0]
            # Sanitize sheet name for filename
            safe_sheet_name = "".join([c for c in sheet_name if c.isalnum() or c in (' ', '-', '_')]).strip()
            save_name = f"{base_name}_{safe_sheet_name}.csv"
            save_path = os.path.join(self.target_dir, save_name)

            with open(save_path, 'w', encoding='utf-8', newline='') as f_w:
                writer = csv.writer(f_w)
                writer.writerows(data)

    def stop(self):
        self.is_running = False

class ExcelConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel/CSV 批量转换工具 (PyQt5版)")
        self.resize(900, 700)
        
        # Data
        self.item_map = {} # Map QTreeWidgetItem -> data dict

        # UI Setup
        self.init_ui()

    def init_ui(self):
        self.setAcceptDrops(True)  # Enable Drag and Drop
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        # --- Settings Area ---
        settings_group = QGroupBox("设置")
        settings_layout = QVBoxLayout()
        settings_group.setLayout(settings_layout)
        main_layout.addWidget(settings_group)

        # Mode Selection
        mode_layout = QHBoxLayout()
        self.radio_folder = QRadioButton("转换文件夹")
        self.radio_file = QRadioButton("转换单个文件")
        self.radio_folder.setChecked(True)
        self.mode_group = QButtonGroup()
        self.mode_group.addButton(self.radio_folder)
        self.mode_group.addButton(self.radio_file)
        
        mode_layout.addWidget(QLabel("模式:"))
        mode_layout.addWidget(self.radio_folder)
        mode_layout.addWidget(self.radio_file)
        mode_layout.addStretch()
        settings_layout.addLayout(mode_layout)

        # Source Selection
        source_layout = QHBoxLayout()
        self.source_label = QLabel("源文件夹:")
        self.source_edit = QLineEdit()
        self.source_btn = QPushButton("浏览")
        self.source_btn.clicked.connect(self.select_source)
        
        source_layout.addWidget(self.source_label)
        source_layout.addWidget(self.source_edit)
        source_layout.addWidget(self.source_btn)
        settings_layout.addLayout(source_layout)

        # Target Selection
        target_layout = QHBoxLayout()
        target_layout.addWidget(QLabel("保存位置:"))
        self.target_edit = QLineEdit()
        self.target_btn = QPushButton("浏览")
        self.target_btn.clicked.connect(self.select_target)
        
        target_layout.addWidget(self.target_edit)
        target_layout.addWidget(self.target_btn)
        settings_layout.addLayout(target_layout)

        # Scan Button
        self.scan_btn = QPushButton("扫描 / 刷新列表")
        self.scan_btn.clicked.connect(self.scan_source)
        settings_layout.addWidget(self.scan_btn)

        # --- File List Area ---
        list_group = QGroupBox("待处理列表")
        list_layout = QVBoxLayout()
        list_group.setLayout(list_layout)
        main_layout.addWidget(list_group)

        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["名称", "类型", "路径", "状态"])
        self.tree.header().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tree.header().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tree.itemChanged.connect(self.on_item_changed)
        list_layout.addWidget(self.tree)

        # Selection Buttons
        sel_btn_layout = QHBoxLayout()
        self.btn_select_all = QPushButton("全选")
        self.btn_select_all.clicked.connect(lambda: self.set_all_check_state(Qt.Checked))
        self.btn_deselect_all = QPushButton("全不选")
        self.btn_deselect_all.clicked.connect(lambda: self.set_all_check_state(Qt.Unchecked))
        
        sel_btn_layout.addWidget(self.btn_select_all)
        sel_btn_layout.addWidget(self.btn_deselect_all)
        sel_btn_layout.addStretch()
        list_layout.addLayout(sel_btn_layout)

        # --- Action Area ---
        action_layout = QHBoxLayout()
        self.progress_bar = QProgressBar()
        self.start_btn = QPushButton("开始转换")
        self.start_btn.setFixedHeight(40)
        self.start_btn.setStyleSheet("font-weight: bold; font-size: 14px; background-color: #4CAF50; color: white;")
        self.start_btn.clicked.connect(self.start_conversion)

        action_layout.addWidget(self.progress_bar)
        action_layout.addWidget(self.start_btn)
        main_layout.addLayout(action_layout)

        # Mode Change Logic
        self.mode_group.buttonClicked.connect(self.on_mode_changed)

    def on_mode_changed(self):
        if self.radio_folder.isChecked():
            self.source_label.setText("源文件夹:")
            self.source_edit.setPlaceholderText("选择包含Excel/CSV文件的文件夹")
        else:
            self.source_label.setText("源文件:")
            self.source_edit.setPlaceholderText("选择单个Excel文件")
        
        # Clear list when mode changes
        self.tree.clear()
        self.item_map.clear()
        self.source_edit.clear()

    def select_source(self):
        if self.radio_folder.isChecked():
            path = QFileDialog.getExistingDirectory(self, "选择文件夹")
        else:
            path, _ = QFileDialog.getOpenFileName(self, "选择文件", "", "Excel Files (*.xlsx);;CSV Files (*.csv);;All Files (*)")
        
        if path:
            self.source_edit.setText(path)
            self.scan_source()

    def select_target(self):
        path = QFileDialog.getExistingDirectory(self, "选择保存文件夹")
        if path:
            self.target_edit.setText(path)

    def scan_source(self):
        source = self.source_edit.text()
        if not source or not os.path.exists(source):
            return

        self.tree.clear()
        self.item_map.clear()
        
        if self.radio_folder.isChecked():
            if not os.path.isdir(source):
                return
            for root_dir, _, files in os.walk(source):
                for f in files:
                    full_path = os.path.join(root_dir, f)
                    if f.lower().endswith('.csv'):
                        self.add_file_item(f, full_path, is_csv=True)
                    elif f.lower().endswith('.xlsx'):
                        self.add_file_item(f, full_path, is_csv=False)
        else:
            if not os.path.isfile(source):
                return
            f = os.path.basename(source)
            if f.lower().endswith('.csv'):
                self.add_file_item(f, source, is_csv=True)
            elif f.lower().endswith('.xlsx'):
                self.add_file_item(f, source, is_csv=False)

        self.tree.expandAll()

    def add_file_item(self, filename, full_path, is_csv):
        item = QTreeWidgetItem(self.tree)
        item.setText(0, filename)
        item.setCheckState(0, Qt.Checked)
        item.setText(2, full_path)
        item.setText(3, "Pending")
        
        unique_id = full_path # Use path as ID for root items
        
        if is_csv:
            item.setText(1, "CSV File")
            self.item_map[unique_id] = {"item": item, "type": "csv", "path": full_path}
        else:
            item.setText(1, "Excel File")
            self.item_map[unique_id] = {"item": item, "type": "xlsx_root", "path": full_path}
            try:
                with open(full_path, 'rb') as f:
                    workbook = python_calamine.CalamineWorkbook.from_filelike(f)
                    for sheet_name in workbook.sheet_names:
                        child = QTreeWidgetItem(item)
                        child.setText(0, sheet_name)
                        child.setText(1, "Sheet")
                        child.setText(2, full_path) # Same path
                        child.setCheckState(0, Qt.Checked)
                        child.setText(3, "Pending")
                        
                        child_id = f"{full_path}::{sheet_name}"
                        self.item_map[child_id] = {"item": child, "type": "sheet", "path": full_path, "sheet": sheet_name}
            except Exception as e:
                item.setText(3, f"Read Error: {e}")

    def on_item_changed(self, item, column):
        if column == 0:
            # Block signals to prevent recursion
            self.tree.blockSignals(True)
            
            state = item.checkState(0)
            
            # If item has children, set all children to same state
            count = item.childCount()
            if count > 0:
                for i in range(count):
                    child = item.child(i)
                    child.setCheckState(0, state)
            
            # If item has parent, update parent state based on siblings
            parent = item.parent()
            if parent:
                sibling_count = parent.childCount()
                checked_count = 0
                for i in range(sibling_count):
                    if parent.child(i).checkState(0) == Qt.Checked:
                        checked_count += 1
                
                if checked_count == sibling_count:
                    parent.setCheckState(0, Qt.Checked)
                elif checked_count == 0:
                    parent.setCheckState(0, Qt.Unchecked)
                else:
                    parent.setCheckState(0, Qt.PartiallyChecked)
            
            self.tree.blockSignals(False)

    def set_all_check_state(self, state):
        self.tree.blockSignals(True)
        root = self.tree.invisibleRootItem()
        for i in range(root.childCount()):
            item = root.child(i)
            item.setCheckState(0, state)
            for j in range(item.childCount()):
                child = item.child(j)
                child.setCheckState(0, state)
        self.tree.blockSignals(False)

    def start_conversion(self):
        target = self.target_edit.text()
        if not target:
            QMessageBox.warning(self, "警告", "请选择保存文件夹")
            return
        
        if not os.path.exists(target):
            try:
                os.makedirs(target)
            except Exception as e:
                QMessageBox.critical(self, "错误", f"无法创建文件夹: {e}")
                return

        # Collect checked items
        tasks = []
        root = self.tree.invisibleRootItem()
        for i in range(root.childCount()):
            item = root.child(i)
            
            # Check if it's a CSV (leaf at root level)
            if item.childCount() == 0:
                if item.checkState(0) == Qt.Checked:
                    full_path = item.text(2)
                    if full_path in self.item_map: # It's a CSV
                         meta = self.item_map[full_path]
                         if meta['type'] == 'csv':
                             tasks.append({"unique_id": full_path, "type": "csv", "path": full_path})
            else:
                # It's an Excel file, check children
                for j in range(item.childCount()):
                    child = item.child(j)
                    if child.checkState(0) == Qt.Checked:
                        full_path = child.text(2)
                        sheet_name = child.text(0)
                        child_id = f"{full_path}::{sheet_name}"
                        if child_id in self.item_map:
                            tasks.append({"unique_id": child_id, "type": "sheet", "path": full_path, "sheet": sheet_name})

        if not tasks:
            QMessageBox.information(self, "提示", "没有选择任何待转换的项目")
            return

        # Disable UI
        self.set_ui_enabled(False)
        self.progress_bar.setValue(0)
        self.progress_bar.setMaximum(len(tasks))

        # Start Worker
        self.worker = ConversionWorker(tasks, target)
        self.worker.progress_signal.connect(self.update_progress)
        self.worker.log_signal.connect(self.update_item_status)
        self.worker.finished_signal.connect(self.on_finished)
        self.worker.start()

    def update_progress(self, current, total):
        self.progress_bar.setValue(current)

    def update_item_status(self, unique_id, status, message):
        if unique_id in self.item_map:
            item = self.item_map[unique_id]["item"]
            item.setText(3, message if status == "Error" else status)
            if status == "Error":
                item.setForeground(3, Qt.red)
            else:
                item.setForeground(3, Qt.green)

    def on_finished(self, success, error):
        self.set_ui_enabled(True)
        QMessageBox.information(self, "完成", f"转换完成!\n成功: {success}\n失败: {error}")

    def set_ui_enabled(self, enabled):
        self.start_btn.setEnabled(enabled)
        self.scan_btn.setEnabled(enabled)
        self.source_btn.setEnabled(enabled)
        self.target_btn.setEnabled(enabled)

    # --- Drag and Drop Events ---
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            if os.path.exists(path):
                # Auto switch mode based on path type
                # Call on_mode_changed FIRST to update UI labels and clear previous state
                if os.path.isdir(path):
                    if not self.radio_folder.isChecked():
                        self.radio_folder.setChecked(True)
                        self.on_mode_changed()
                    elif self.radio_folder.isChecked(): 
                        # If already checked, on_mode_changed might not clear text if we didn't call it, 
                        # but it's safer to ensure UI state is clean or just set text directly.
                        # However, on_mode_changed clears the text. So if we are in same mode, we might just want to set text.
                        # But to be consistent and ensure fresh state, let's just set text after any potential clearing.
                        pass

                elif os.path.isfile(path):
                    if not self.radio_file.isChecked():
                        self.radio_file.setChecked(True)
                        self.on_mode_changed()
                    elif self.radio_file.isChecked():
                        pass
                
                # NOW set the text, after mode switch might have cleared it
                self.source_edit.setText(path)
                
                # Rescan
                self.scan_source()

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = ExcelConverterApp()
    window.show()
    sys.exit(app.exec_())
