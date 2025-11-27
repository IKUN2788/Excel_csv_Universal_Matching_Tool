# -*- coding: UTF-8 -*-
'''
@Project ：march_json
@File    ：march.py
@IDE     ：PyCharm 
@Author  ：小庄-Python办公
@Date    ：2025/11/27 9:045
'''

import os
import json
import csv
import python_calamine
from PyQt5.QtWidgets import (QApplication, QWidget, QLabel, QPushButton, QLineEdit, 
                             QListWidget, QFileDialog, QMessageBox, QVBoxLayout, 
                             QHBoxLayout, QComboBox, QSpinBox, QTextEdit, QGroupBox,
                             QGridLayout, QSplitter, QListWidgetItem)
from PyQt5.QtCore import Qt

try:
    import openpyxl
    HAS_OPENPYXL = True
except Exception:
    HAS_OPENPYXL = False


class MarchMatchApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('Excel 匹配 JSON 工具 作者：小庄-Python办公')
        self.excel_path = ''
        self.batch_dir = ''
        self.sheet_names = []
        self.header = []
        self.json_path = ''
        self.json_dict = {}
        self.json_value_keys = []
        self.output_dir = ''
        self.output_path = ''

        # Main Layout
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(15, 15, 15, 15)

        # === Group 1: Data Sources ===
        source_group = QGroupBox("数据源设置")
        source_layout = QGridLayout()
        source_layout.setVerticalSpacing(10)
        source_group.setLayout(source_layout)

        # Row 0: Excel File
        source_layout.addWidget(QLabel('Excel 文件:'), 0, 0)
        self.excel_edit = QLineEdit()
        self.excel_edit.setReadOnly(True)
        self.excel_edit.setPlaceholderText("请选择基准 Excel 或 CSV 文件")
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

        # Row 3: JSON File
        source_layout.addWidget(QLabel('JSON 文件:'), 3, 0)
        self.json_edit = QLineEdit()
        self.json_edit.setReadOnly(True)
        self.json_edit.setPlaceholderText("选择用于匹配的 JSON 数据文件")
        source_layout.addWidget(self.json_edit, 3, 1)
        self.btn_json = QPushButton('选择JSON')
        self.btn_json.clicked.connect(self.select_json)
        source_layout.addWidget(self.btn_json, 3, 2)

        main_layout.addWidget(source_group)

        # === Group 2: Column Mapping ===
        mapping_group = QGroupBox("字段映射")
        mapping_layout = QVBoxLayout()
        mapping_group.setLayout(mapping_layout)

        # Splitter for Key and Value lists
        splitter = QSplitter(Qt.Horizontal)

        # Left: Excel Keys
        key_widget = QWidget()
        key_layout = QVBoxLayout(key_widget)
        key_layout.setContentsMargins(0, 0, 0, 0)
        key_header = QHBoxLayout()
        key_header.addWidget(QLabel('<b>Excel 键列 (Key)</b> - 用于匹配'))
        key_header.addStretch()
        self.btn_keys_select_all = QPushButton('全选/全不选')
        self.btn_keys_select_all.setFlat(True)
        self.btn_keys_select_all.clicked.connect(self.toggle_all_keys)
        key_header.addWidget(self.btn_keys_select_all)
        key_layout.addLayout(key_header)
        
        self.key_list = QListWidget()
        key_layout.addWidget(self.key_list)
        splitter.addWidget(key_widget)

        # Right: JSON Values
        val_widget = QWidget()
        val_layout = QVBoxLayout(val_widget)
        val_layout.setContentsMargins(0, 0, 0, 0)
        val_header = QHBoxLayout()
        val_header.addWidget(QLabel('<b>JSON 目标列 (Value)</b> - 提取内容'))
        val_header.addStretch()
        self.btn_json_values_select_all = QPushButton('全选/全不选')
        self.btn_json_values_select_all.setFlat(True)
        self.btn_json_values_select_all.clicked.connect(self.toggle_all_json_values)
        val_header.addWidget(self.btn_json_values_select_all)
        val_layout.addLayout(val_header)
        
        self.json_value_list = QListWidget()
        val_layout.addWidget(self.json_value_list)
        splitter.addWidget(val_widget)

        mapping_layout.addWidget(splitter)
        main_layout.addWidget(mapping_group, stretch=1)

        # === Group 3: Output & Log ===
        output_group = QGroupBox("输出与日志")
        output_layout = QVBoxLayout()
        output_group.setLayout(output_layout)

        out_row = QHBoxLayout()
        out_row.addWidget(QLabel('输出格式:'))
        self.out_format = QComboBox()
        self.out_format.addItems(['Excel', 'CSV'])
        self.out_format.currentIndexChanged.connect(self.update_output_path)
        out_row.addWidget(self.out_format)
        
        out_row.addSpacing(20)
        out_row.addWidget(QLabel('输出目录:'))
        self.output_edit = QLineEdit()
        self.output_edit.setReadOnly(True)
        out_row.addWidget(self.output_edit)
        self.btn_output = QPushButton('选择位置')
        self.btn_output.clicked.connect(self.select_output_dir)
        out_row.addWidget(self.btn_output)
        output_layout.addLayout(out_row)

        output_layout.addWidget(QLabel('运行日志:'))
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setMaximumHeight(100)
        output_layout.addWidget(self.log_text)

        main_layout.addWidget(output_group)

        # Match Button
        self.btn_match = QPushButton('开始匹配')
        self.btn_match.setMinimumHeight(40)
        self.btn_match.setStyleSheet("""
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
        self.btn_match.clicked.connect(self.start_match)
        main_layout.addWidget(self.btn_match)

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

    def select_output_dir(self):
        dir_path = QFileDialog.getExistingDirectory(self, '选择输出目录', '')
        if not dir_path:
            return
        self.output_dir = dir_path
        self.update_output_path()
        self.log('输出目录: ' + dir_path)

    def update_output_path(self):
        if not self.output_dir:
            return
        if self.batch_dir:
            self.output_path = ''
            self.output_edit.setText(self.output_dir)
            return
        if self.out_format.currentText() == 'Excel':
            self.output_path = os.path.join(self.output_dir, 'matched_march.xlsx')
        else:
            self.output_path = os.path.join(self.output_dir, 'matched_march.csv')
        self.output_edit.setText(self.output_path)

    def select_json(self):
        path, _ = QFileDialog.getOpenFileName(self, '选择 JSON 文件', '', 'JSON 文件 (*.json)')
        if not path:
            return
        self.json_path = path
        self.json_edit.setText(path)
        try:
            with open(path, 'r', encoding='utf-8') as fp:
                self.json_dict = json.load(fp)
        except Exception as e:
            QMessageBox.critical(self, '错误', str(e))
            self.json_dict = {}
            return
        self.json_value_keys = []
        for v in self.json_dict.values():
            if isinstance(v, dict):
                self.json_value_keys = list(v.keys())
                break
        self.json_value_list.clear()
        for k in self.json_value_keys:
            item = QListWidgetItem(k)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.json_value_list.addItem(item)
        self.log('已加载JSON字段数: ' + str(len(self.json_value_keys)))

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
            QMessageBox.warning(self, '提示', '请先选择 Excel 文件或目录')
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
        self.key_list.clear()
        for h in self.header:
            item = QListWidgetItem(h)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.key_list.addItem(item)
        self.log('已载入表头列数: ' + str(len(self.header)))

    def start_match(self):
        if not self.excel_path:
            QMessageBox.warning(self, '提示', '请先选择 Excel 文件或目录')
            return
        if not self.header:
            self.refresh_header()
            if not self.header:
                return
        if not self.json_dict:
            QMessageBox.warning(self, '提示', '请先选择匹配的 JSON 文件')
            return
            
        key_indices = []
        for i in range(self.key_list.count()):
            if self.key_list.item(i).checkState() == Qt.Checked:
                key_indices.append(i)
                
        if not key_indices:
            QMessageBox.warning(self, '提示', '请至少选择一个键列')
            return
            
        json_value_indices = []
        for i in range(self.json_value_list.count()):
            if self.json_value_list.item(i).checkState() == Qt.Checked:
                json_value_indices.append(i)
                
        if not self.output_dir:
            self.select_output_dir()
            if not self.output_dir:
                return
        self.update_output_path()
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
        out_head = head + [self.json_value_keys[i] for i in json_value_indices] if json_value_indices else head + self.json_value_keys

        try:
            if self.batch_dir:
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

                    out_rows = []
                    for row in rows[header_row:]:
                        r = [str(x) for x in row]
                        keys = [r[i] if i < len(r) else '' for i in key_indices]
                        k = '|'.join(keys)
                        excel_part = [r[i] if i < len(r) else '' for i in range(len(head))]
                        src = self.json_dict.get(k, {})
                        if json_value_indices:
                            json_vals = [str(src.get(self.json_value_keys[i], '')) for i in json_value_indices]
                        else:
                            json_vals = [str(src.get(c, '')) for c in self.json_value_keys]
                        out_rows.append(excel_part + json_vals)
                    base = os.path.splitext(os.path.basename(fp))[0]
                    if self.out_format.currentText() == 'Excel' and HAS_OPENPYXL:
                        outp = os.path.join(self.output_dir, f'匹配结果-{base}.xlsx')
                        wb2 = openpyxl.Workbook()
                        ws = wb2.active
                        ws.append(out_head)
                        for rr in out_rows:
                            ws.append(rr)
                        wb2.save(outp)
                    else:
                        outp = os.path.join(self.output_dir, f'匹配结果-{base}.csv')
                        with open(outp, 'w', newline='', encoding='utf-8-sig') as f:
                            w = csv.writer(f)
                            w.writerow(out_head)
                            w.writerows(out_rows)
                    self.log('已保存: ' + os.path.join(self.output_dir, f'匹配结果-{base}.' + ('xlsx' if self.out_format.currentText() == 'Excel' and HAS_OPENPYXL else 'csv')))
                QMessageBox.information(self, '完成', '已按文件保存到输出目录')
                self.log('运行结束')
            else:
                rows = self.get_rows(files[0], sheet_name)
                if not rows:
                    return

                out_rows = []
                for row in rows[header_row:]:
                    r = [str(x) for x in row]
                    keys = [r[i] if i < len(r) else '' for i in key_indices]
                    k = '|'.join(keys)
                    excel_part = [r[i] if i < len(r) else '' for i in range(len(head))]
                    src = self.json_dict.get(k, {})
                    if json_value_indices:
                        json_vals = [str(src.get(self.json_value_keys[i], '')) for i in json_value_indices]
                    else:
                        json_vals = [str(src.get(c, '')) for c in self.json_value_keys]
                    out_rows.append(excel_part + json_vals)
                if self.out_format.currentText() == 'Excel' and HAS_OPENPYXL:
                    wb2 = openpyxl.Workbook()
                    ws = wb2.active
                    ws.append(out_head)
                    for rr in out_rows:
                        ws.append(rr)
                    wb2.save(self.output_path)
                else:
                    outp = self.output_path if (self.out_format.currentText() == 'CSV' or not HAS_OPENPYXL) else os.path.join(self.output_dir, 'matched_march.csv')
                    with open(outp, 'w', newline='', encoding='utf-8-sig') as f:
                        w = csv.writer(f)
                        w.writerow(out_head)
                        w.writerows(out_rows)
                    self.output_path = outp
                QMessageBox.information(self, '完成', '已保存: ' + self.output_path)
                self.log('运行结束: 已保存 ' + self.output_path)
        except Exception as e:
            QMessageBox.critical(self, '错误', str(e))
            self.log('错误: ' + str(e))

    def log(self, msg):
        self.log_text.append(msg)

    def toggle_all_keys(self):
        count = self.key_list.count()
        if count == 0: return
        first_state = self.key_list.item(0).checkState()
        new_state = Qt.Unchecked if first_state == Qt.Checked else Qt.Checked
        for i in range(count):
            self.key_list.item(i).setCheckState(new_state)

    def toggle_all_json_values(self):
        count = self.json_value_list.count()
        if count == 0: return
        first_state = self.json_value_list.item(0).checkState()
        new_state = Qt.Unchecked if first_state == Qt.Checked else Qt.Checked
        for i in range(count):
            self.json_value_list.item(i).setCheckState(new_state)


def main():
    app = QApplication([])
    w = MarchMatchApp()
    w.show()
    app.exec()


if __name__ == '__main__':
    main()
