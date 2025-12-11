#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel数据脱敏工具 - 简化版
使用Python标准库实现，无需额外依赖
"""

import os
import sys
import zipfile
import tempfile
import shutil
from xml.etree import ElementTree as ET
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# 命名空间定义
NS = {
    'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
}

# 脱敏处理函数
def mask_data(value, mask_type='string'):
    """对数据进行脱敏处理"""
    if value is None or value == '':
        return value
    
    value_str = str(value)
    length = len(value_str)
    
    if mask_type == 'phone':
        # 手机号脱敏：保留前3位和后4位
        if length >= 7:
            return value_str[:3] + '*' * (length - 7) + value_str[-4:]
    elif mask_type == 'idcard':
        # 身份证号脱敏：保留前6位和后4位
        if length >= 10:
            return value_str[:6] + '*' * (length - 10) + value_str[-4:]
    elif mask_type == 'email':
        # 邮箱脱敏：保留前2位和域名
        if '@' in value_str:
            username, domain = value_str.split('@')
            if len(username) > 2:
                return username[:2] + '*' * (len(username) - 2) + '@' + domain
    elif mask_type == 'name':
        # 姓名脱敏：保留姓，名用*代替
        if length > 1:
            return value_str[0] + '*' * (length - 1)
    
    # 默认字符串脱敏：保留前2位和后2位
    if length <= 4:
        return '*' * length
    return value_str[:2] + '*' * (length - 4) + value_str[-2:]

class ExcelDesensitizer:
    """Excel数据脱敏类"""
    
    def __init__(self, file_path):
        self.file_path = file_path
        self.temp_dir = tempfile.mkdtemp()
        self.sheet_data = []
        self.headers = []
        self.selected_columns = []
        self.column_types = {}
        
    def __enter__(self):
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        shutil.rmtree(self.temp_dir)
    
    def extract_excel(self):
        """解压Excel文件"""
        with zipfile.ZipFile(self.file_path, 'r') as zf:
            zf.extractall(self.temp_dir)
    
    def get_sheets(self):
        """获取所有工作表名称"""
        content_path = os.path.join(self.temp_dir, 'xl', 'workbook.xml')
        tree = ET.parse(content_path)
        root = tree.getroot()
        
        sheets = []
        for sheet in root.findall('.//main:sheet', NS):
            sheets.append(sheet.get('name'))
        
        return sheets
    
    def parse_sheet(self, sheet_name='Sheet1'):
        """解析指定工作表"""
        # 找到工作表对应的XML文件
        sheets_path = os.path.join(self.temp_dir, 'xl', 'worksheets')
        for filename in os.listdir(sheets_path):
            if filename.endswith('.xml'):
                sheet_path = os.path.join(sheets_path, filename)
                tree = ET.parse(sheet_path)
                root = tree.getroot()
                
                # 解析数据
                self.sheet_data = []
                for row in root.findall('.//main:row', NS):
                    row_data = []
                    for cell in row.findall('.//main:c', NS):
                        value = cell.find('.//main:v', NS)
                        if value is not None:
                            row_data.append(value.text)
                        else:
                            row_data.append('')
                    self.sheet_data.append(row_data)
                
                # 获取表头
                if self.sheet_data:
                    self.headers = self.sheet_data[0]
                break
    
    def desensitize(self):
        """脱敏处理数据"""
        if not self.selected_columns:
            return
        
        for i, row in enumerate(self.sheet_data[1:], 1):  # 跳过表头
            for col_idx, header in enumerate(self.headers):
                if header in self.selected_columns and col_idx < len(row):
                    mask_type = self.column_types.get(header, 'string')
                    row[col_idx] = mask_data(row[col_idx], mask_type)
    
    def save(self, output_path):
        """保存脱敏后的Excel文件"""
        # 更新工作表数据
        sheets_path = os.path.join(self.temp_dir, 'xl', 'worksheets')
        for filename in os.listdir(sheets_path):
            if filename.endswith('.xml'):
                sheet_path = os.path.join(sheets_path, filename)
                tree = ET.parse(sheet_path)
                root = tree.getroot()
                
                # 更新行数据
                rows = root.findall('.//main:row', NS)
                for row_idx, row_elem in enumerate(rows):
                    if row_idx < len(self.sheet_data):
                        cells = row_elem.findall('.//main:c', NS)
                        row_data = self.sheet_data[row_idx]
                        
                        for cell_idx, cell_elem in enumerate(cells):
                            if cell_idx < len(row_data):
                                value_elem = cell_elem.find('.//main:v', NS)
                                if value_elem is not None:
                                    value_elem.text = str(row_data[cell_idx])
                
                # 保存更新后的XML
                tree.write(sheet_path, encoding='utf-8', xml_declaration=True)
                break
        
        # 重新打包为Excel文件
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            for root_dir, dirs, files in os.walk(self.temp_dir):
                for file in files:
                    file_path = os.path.join(root_dir, file)
                    arcname = os.path.relpath(file_path, self.temp_dir)
                    zf.write(file_path, arcname)

class DesensitizerApp:
    """GUI应用类"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("Excel数据脱敏工具")
        self.root.geometry("600x500")
        
        self.file_path = ""
        self.desensitizer = None
        
        self.create_widgets()
    
    def create_widgets(self):
        """创建GUI组件"""
        # 文件选择区域
        file_frame = tk.Frame(self.root, padx=10, pady=10)
        file_frame.pack(fill=tk.X)
        
        tk.Label(file_frame, text="选择Excel文件:").pack(anchor=tk.W)
        
        file_row = tk.Frame(file_frame)
        file_row.pack(fill=tk.X, pady=5)
        
        self.file_label = tk.Label(file_row, text="未选择文件", width=40, bg="#f0f0f0", relief=tk.SUNKEN)
        self.file_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        
        tk.Button(file_row, text="浏览", command=self.browse_file).pack(side=tk.RIGHT, padx=5)
        
        # 字段选择区域
        self.fields_frame = tk.Frame(self.root, padx=10, pady=10)
        self.fields_frame.pack(fill=tk.BOTH, expand=True)
        
        tk.Label(self.fields_frame, text="选择需要脱敏的字段:", font=("Arial", 12)).pack(anchor=tk.W, pady=5)
        
        # 滚动区域
        scroll_frame = tk.Frame(self.fields_frame)
        scroll_frame.pack(fill=tk.BOTH, expand=True)
        
        self.canvas = tk.Canvas(scroll_frame)
        self.scrollbar = tk.Scrollbar(scroll_frame, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas)
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        
        # 操作按钮
        btn_frame = tk.Frame(self.root, padx=10, pady=10)
        btn_frame.pack(fill=tk.X)
        
        tk.Button(btn_frame, text="开始脱敏", command=self.start_desensitize, width=15).pack(side=tk.RIGHT, padx=5)
        
    def browse_file(self):
        """选择Excel文件"""
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if file_path:
            self.file_path = file_path
            self.file_label.config(text=os.path.basename(file_path))
            self.load_fields()
    
    def load_fields(self):
        """加载字段列表"""
        # 清空现有字段
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        
        try:
            with ExcelDesensitizer(self.file_path) as desensitizer:
                desensitizer.extract_excel()
                desensitizer.parse_sheet()
                
                self.desensitizer = desensitizer
                
                # 添加字段选择项
                for header in desensitizer.headers:
                    row_frame = tk.Frame(self.scrollable_frame)
                    row_frame.pack(fill=tk.X, pady=2)
                    
                    var = tk.BooleanVar()
                    chk = tk.Checkbutton(row_frame, text=header, variable=var, width=20)
                    chk.pack(side=tk.LEFT, padx=5)
                    
                    # 保存变量引用
                    setattr(self, f"var_{header}", var)
                    
                    # 脱敏类型选择
                    type_var = tk.StringVar(value="string")
                    type_combo = ttk.Combobox(row_frame, textvariable=type_var, values=["string", "name", "phone", "idcard", "email"], width=10)
                    type_combo.pack(side=tk.RIGHT, padx=5)
                    
                    # 保存类型变量引用
                    setattr(self, f"type_{header}", type_var)
                    
        except Exception as e:
            messagebox.showerror("错误", f"解析文件失败: {str(e)}")
    
    def start_desensitize(self):
        """开始脱敏处理"""
        if not self.file_path:
            messagebox.showwarning("警告", "请先选择Excel文件")
            return
        
        if not self.desensitizer:
            messagebox.showwarning("警告", "请先加载文件字段")
            return
        
        # 收集选择的字段和类型
        selected_columns = []
        column_types = {}
        
        for header in self.desensitizer.headers:
            var = getattr(self, f"var_{header}", None)
            type_var = getattr(self, f"type_{header}", None)
            
            if var and var.get():
                selected_columns.append(header)
                if type_var:
                    column_types[header] = type_var.get()
        
        if not selected_columns:
            messagebox.showwarning("警告", "请至少选择一个需要脱敏的字段")
            return
        
        try:
            # 设置选择的字段和类型
            self.desensitizer.selected_columns = selected_columns
            self.desensitizer.column_types = column_types
            
            # 执行脱敏
            self.desensitizer.desensitize()
            
            # 保存文件
            output_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                initialfile=os.path.splitext(os.path.basename(self.file_path))[0] + "已脱敏.xlsx"
            )
            
            if output_path:
                self.desensitizer.save(output_path)
                messagebox.showinfo("成功", f"文件已成功保存到:\n{output_path}")
                
        except Exception as e:
            messagebox.showerror("错误", f"脱敏处理失败: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = DesensitizerApp(root)
    root.mainloop()
