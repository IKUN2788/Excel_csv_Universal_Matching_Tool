# -*- coding: UTF-8 -*-
'''
@Project ：excel&csv_2_json
@File    ：excel&csv_2_json.py
@IDE     ：PyCharm 
@Author  ：小庄-Python办公
@Date    ：2025/11/27 9:045
'''

import json
import python_calamine
import os
import csv
from PyQt5.QtWidgets import (QApplication, QWidget, QLabel, QPushButton, QLineEdit, 
                             QListWidget, QFileDialog, QMessageBox, QVBoxLayout, 
                             QHBoxLayout, QComboBox, QSpinBox, QTextEdit, QGroupBox, 
                             QListWidgetItem, QGridLayout, QSplitter)
from PyQt5.QtCore import Qt


class ExcelToJsonApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('Excel 转 JSON 工具 作者：小庄-Python办公')
        self.excel_path = ''
        self.output_path = ''
        self.header = []
        self.sheet_names = []
        self.batch_dir = ''

        # Main Layout
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(15, 15, 15, 15)

        # === Group 1: Data Source & Settings ===
        source_group = QGroupBox("数据源与设置")
        source_layout = QGridLayout()
        source_layout.setVerticalSpacing(10)
        source_group.setLayout(source_layout)

        # Row 0: Excel File
        source_layout.addWidget(QLabel('Excel 文件:'), 0, 0)
        self.excel_edit = QLineEdit()
        self.excel_edit.setReadOnly(True)
        self.excel_edit.setPlaceholderText("请选择 Excel 或 CSV 文件")
        source_layout.addWidget(self.excel_edit, 0, 1)
        self.btn_excel = QPushButton('选择文件')
        self.btn_excel.clicked.connect(self.select_excel)
        source_layout.addWidget(self.btn_excel, 0, 2)

        # Row 1: Directory
        source_layout.addWidget(QLabel('批量目录:'), 1, 0)
        self.dir_edit = QLineEdit()
        self.dir_edit.setReadOnly(True)
        self.dir_edit.setPlaceholderText("（可选）选择包含多个文件的文件夹")
        source_layout.addWidget(self.dir_edit, 1, 1)
        self.btn_dir = QPushButton('选择目录')
        self.btn_dir.clicked.connect(self.select_dir)
        source_layout.addWidget(self.btn_dir, 1, 2)

        # Row 2: Sheet & Header
        setting_sub_layout = QHBoxLayout()
        setting_sub_layout.addWidget(QLabel('工作表:'))
        self.sheet_combo = QComboBox()
        self.sheet_combo.setMinimumWidth(150)
        setting_sub_layout.addWidget(self.sheet_combo)
        
        setting_sub_layout.addSpacing(20)
        setting_sub_layout.addWidget(QLabel('表头行号:'))
        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 100000)
        self.header_spin.setValue(1)
        setting_sub_layout.addWidget(self.header_spin)
        
        self.btn_refresh = QPushButton('刷新表头')
        self.btn_refresh.clicked.connect(self.refresh_header)
        setting_sub_layout.addWidget(self.btn_refresh)
        setting_sub_layout.addStretch()
        
        source_layout.addLayout(setting_sub_layout, 2, 0, 1, 3)

        # Row 3: Stop Word
        stop_layout = QHBoxLayout()
        stop_layout.addWidget(QLabel('停止词:'))
        self.stop_edit = QLineEdit()
        self.stop_edit.setText('合 计')
        self.stop_edit.setPlaceholderText('读取到该文本时停止读取后续行')
        stop_layout.addWidget(self.stop_edit)
        source_layout.addLayout(stop_layout, 3, 0, 1, 3)

        main_layout.addWidget(source_group)

        # === Group 2: Column Mapping ===
        mapping_group = QGroupBox("字段映射")
        mapping_layout = QVBoxLayout()
        mapping_group.setLayout(mapping_layout)

        # Splitter for Key and Value lists
        splitter = QSplitter(Qt.Horizontal)
        
        # Left: Keys
        key_widget = QWidget()
        key_layout = QVBoxLayout(key_widget)
        key_layout.setContentsMargins(0, 0, 0, 0)
        key_header = QHBoxLayout()
        key_header.addWidget(QLabel('<b>键列 (Key)</b> - 用于唯一标识'))
        key_header.addStretch()
        self.btn_keys_select_all = QPushButton('全选/全不选')
        self.btn_keys_select_all.setFlat(True)
        self.btn_keys_select_all.clicked.connect(self.toggle_all_keys)
        key_header.addWidget(self.btn_keys_select_all)
        key_layout.addLayout(key_header)
        
        self.key_list = QListWidget()
        key_layout.addWidget(self.key_list)
        splitter.addWidget(key_widget)

        # Right: Values
        value_widget = QWidget()
        value_layout = QVBoxLayout(value_widget)
        value_layout.setContentsMargins(0, 0, 0, 0)
        value_header = QHBoxLayout()
        value_header.addWidget(QLabel('<b>值列 (Value)</b> - 需要提取的数据'))
        value_header.addStretch()
        self.btn_values_select_all = QPushButton('全选/全不选')
        self.btn_values_select_all.setFlat(True)
        self.btn_values_select_all.clicked.connect(self.toggle_all_values)
        value_header.addWidget(self.btn_values_select_all)
        value_layout.addLayout(value_header)

        self.value_list = QListWidget()
        value_layout.addWidget(self.value_list)
        splitter.addWidget(value_widget)

        mapping_layout.addWidget(splitter)
        main_layout.addWidget(mapping_group, stretch=1)

        # === Group 3: Output & Log ===
        output_group = QGroupBox("输出与日志")
        output_layout = QVBoxLayout()
        output_group.setLayout(output_layout)

        out_row = QHBoxLayout()
        out_row.addWidget(QLabel('输出目录:'))
        self.output_edit = QLineEdit()
        self.output_edit.setReadOnly(True)
        out_row.addWidget(self.output_edit)
        self.btn_output = QPushButton('选择输出位置')
        self.btn_output.clicked.connect(self.select_output)
        out_row.addWidget(self.btn_output)
        output_layout.addLayout(out_row)

        output_layout.addWidget(QLabel('运行日志:'))
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setMaximumHeight(100)
        output_layout.addWidget(self.log_text)

        main_layout.addWidget(output_group)

        # Convert Button
        self.btn_convert = QPushButton('开始转换并保存')
        self.btn_convert.setMinimumHeight(40)
        self.btn_convert.setStyleSheet("""
            QPushButton {
                font-size: 14px;
                font-weight: bold;
                background-color: #0078d7;
                color: white;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #1084e3;
            }
            QPushButton:pressed {
                background-color: #006cc1;
            }
        """)
        self.btn_convert.clicked.connect(self.convert_and_save)
        main_layout.addWidget(self.btn_convert)

        self.resize(800, 750)
        
        # Styles
        self.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                border: 1px solid #cccccc;
                border-radius: 6px;
                margin-top: 10px;
                padding-top: 15px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 0 5px;
                left: 10px; 
            }
        """)

    def select_excel(self):
        path, _ = QFileDialog.getOpenFileName(self, '选择 Excel/CSV 文件', '', 'Excel/CSV 文件 (*.xlsx *.xls *.csv)')
        if not path:
            return
        self.excel_path = path
        self.excel_edit.setText(path)
        self.batch_dir = ''
        self.dir_edit.clear()
        self.log('选择文件: ' + path)
        
        if path.lower().endswith('.csv'):
            self.sheet_names = ['Sheet1']
        else:
            try:
                wb = python_calamine.CalamineWorkbook.from_path(path)
                self.sheet_names = wb.sheet_names
            except Exception as e:
                self.log(f"读取文件失败: {e}")
                return
            
        self.sheet_combo.clear()
        for n in self.sheet_names:
            self.sheet_combo.addItem(n)
        if self.sheet_names:
            self.sheet_combo.setCurrentIndex(0)
        self.refresh_header()

    def select_dir(self):
        path = QFileDialog.getExistingDirectory(self, '选择目录', '')
        if not path:
            return
        self.batch_dir = path
        self.dir_edit.setText(path)
        self.log('选择目录: ' + path)
        files = []
        try:
            for name in os.listdir(path):
                if name.lower().endswith(('.xlsx', '.xls', '.csv')):
                    files.append(os.path.join(path, name))
        except Exception:
            files = []
        files.sort()
        if not files:
            QMessageBox.warning(self, '提示', '目录下没有Excel或CSV文件')
            return
        first = files[0]
        self.excel_path = first
        self.excel_edit.setText(first)
        self.log('基准文件: ' + first)
        
        if first.lower().endswith('.csv'):
            self.sheet_names = ['Sheet1']
        else:
            try:
                wb = python_calamine.CalamineWorkbook.from_path(first)
                self.sheet_names = wb.sheet_names
            except Exception as e:
                self.log(f"读取文件失败: {e}")
                return
            
        self.sheet_combo.clear()
        for n in self.sheet_names:
            self.sheet_combo.addItem(n)
        if self.sheet_names:
            self.sheet_combo.setCurrentIndex(0)
        self.refresh_header()

    def select_output(self):
        dir_path = QFileDialog.getExistingDirectory(self, '选择输出目录', '')
        if not dir_path:
            return
        self.output_path = os.path.join(dir_path, 'data_march.json')
        self.output_edit.setText(self.output_path)
        self.log('输出文件: ' + self.output_path)

    def get_rows(self, path, sheet_name):
        if path.lower().endswith('.csv'):
            encodings = ['utf-8-sig', 'gbk']
            for enc in encodings:
                try:
                    with open(path, 'r', encoding=enc) as f:
                        reader = csv.reader(f)
                        return list(reader)
                except UnicodeDecodeError:
                    continue
                except Exception as e:
                    self.log(f'读取CSV出错 {path}: {e}')
                    return []
            self.log(f'无法识别CSV编码: {path}')
            return []
        else:
            try:
                wb = python_calamine.CalamineWorkbook.from_path(path)
                return list(iter(wb.get_sheet_by_name(sheet_name).to_python()))
            except Exception as e:
                self.log(f'读取Excel出错 {path}: {e}')
                return []

    def refresh_header(self):
        if not self.excel_path:
            QMessageBox.warning(self, '提示', '请先选择 Excel 文件')
            return
        if self.sheet_combo.count() == 0:
            QMessageBox.warning(self, '提示', '没有可用工作表')
            return
        sheet_name = self.sheet_combo.currentText()
        header_row = self.header_spin.value()
        
        rows = self.get_rows(self.excel_path, sheet_name)
        
        if not rows or len(rows) < header_row:
            QMessageBox.warning(self, '提示', '表头所在行超出范围')
            return
        self.header = [str(x).strip() for x in rows[header_row - 1]]
        self.fill_lists(self.header)
        self.log('已载入表头列数: ' + str(len(self.header)))

    def fill_lists(self, header):
        self.key_list.clear()
        self.value_list.clear()
        for h in header:
            # Key Item
            item_k = QListWidgetItem(h)
            item_k.setFlags(item_k.flags() | Qt.ItemIsUserCheckable)
            item_k.setCheckState(Qt.Unchecked)
            self.key_list.addItem(item_k)
            
            # Value Item
            item_v = QListWidgetItem(h)
            item_v.setFlags(item_v.flags() | Qt.ItemIsUserCheckable)
            item_v.setCheckState(Qt.Unchecked)
            self.value_list.addItem(item_v)

    def convert_and_save(self):
        if not self.excel_path:
            QMessageBox.warning(self, '提示', '请先选择 Excel 文件')
            return
        if not self.header:
            self.refresh_header()
            if not self.header:
                return
        
        # Get Checked Indices
        key_indices = []
        for i in range(self.key_list.count()):
            if self.key_list.item(i).checkState() == Qt.Checked:
                key_indices.append(i)
        
        value_indices = []
        for i in range(self.value_list.count()):
            if self.value_list.item(i).checkState() == Qt.Checked:
                value_indices.append(i)
                
        if not key_indices:
            QMessageBox.warning(self, '提示', '请至少选择一个键列')
            return
            
        if not self.output_path:
            self.select_output()
            if not self.output_path:
                return
                
        sheet_name = self.sheet_combo.currentText()
        header_row = self.header_spin.value()
        files = [self.excel_path]
        if self.batch_dir:
            files = []
            for name in os.listdir(self.batch_dir):
                if name.lower().endswith(('.xlsx', '.xls', '.csv')):
                    files.append(os.path.join(self.batch_dir, name))
            files.sort()
        head = self.header
        data = {}
        stop_text = self.stop_edit.text().strip()
        any_stopped = False
        self.log('开始转换，文件数量: ' + str(len(files)))
        
        for fp in files:
            rows = []
            if fp.lower().endswith('.csv'):
                rows = self.get_rows(fp, None)
            else:
                try:
                    wb = python_calamine.CalamineWorkbook.from_path(fp)
                    if sheet_name not in wb.sheet_names:
                        continue
                    rows = list(iter(wb.get_sheet_by_name(sheet_name).to_python()))
                except Exception as e:
                    self.log(f'读取文件出错 {fp}: {e}')
                    continue
            
            if not rows:
                continue

            file_stopped = False
            for row in rows[header_row:]:
                r = [str(x) for x in row]
                if stop_text and any(stop_text in cell for cell in r):
                    file_stopped = True
                    any_stopped = True
                    break
                keys = [r[i] if i < len(r) else '' for i in key_indices]
                k = '|'.join(keys)
                
                if value_indices:
                    vals = {head[i]: (r[i] if i < len(r) else '') for i in value_indices if i < len(head)}
                else:
                    vals = {head[i]: (r[i] if i < len(r) else '') for i in range(len(head))}
                
                data[k] = vals
                
            if file_stopped:
                self.log('文件遇到停止词，已截断: ' + fp)
                continue
                
        try:
            with open(self.output_path, 'w', encoding='utf-8') as fp:
                json.dump(data, fp, ensure_ascii=False, indent=4)
            msg = '已保存: ' + self.output_path
            if any_stopped:
                msg += '（部分文件遇到停止词已截断）'
            QMessageBox.information(self, '完成', msg)
            self.log('运行结束: ' + msg)
        except Exception as e:
            QMessageBox.critical(self, '错误', str(e))
            self.log('错误: ' + str(e))

    def log(self, msg):
        self.log_text.append(msg)

    def toggle_all_keys(self):
        count = self.key_list.count()
        if count == 0: return
        # Check first item to decide toggle direction
        first_state = self.key_list.item(0).checkState()
        new_state = Qt.Unchecked if first_state == Qt.Checked else Qt.Checked
        for i in range(count):
            self.key_list.item(i).setCheckState(new_state)

    def toggle_all_values(self):
        count = self.value_list.count()
        if count == 0: return
        first_state = self.value_list.item(0).checkState()
        new_state = Qt.Unchecked if first_state == Qt.Checked else Qt.Checked
        for i in range(count):
            self.value_list.item(i).setCheckState(new_state)


def main():
    app = QApplication([])
    w = ExcelToJsonApp()
    w.show()
    app.exec()


if __name__ == '__main__':
    main()

