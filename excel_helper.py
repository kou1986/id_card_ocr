"""
Excel操作辅助类
用于创建和写入身份证信息到Excel表格
"""

import os
from datetime import datetime
from typing import Optional
from openpyxl import Workbook, load_workbook


class ExcelHelper:
    """Excel操作辅助类"""

    def __init__(self, file_path: Optional[str] = None):
        """
        初始化Excel操作类

        Args:
            file_path: Excel文件路径，如果为None则创建新工作簿
        """
        self.file_path = file_path
        self.wb = None
        self.ws = None
        self.is_new_file = False

        if file_path and os.path.exists(file_path):
            self._load_existing(file_path)
        else:
            self._create_new()

    def _load_existing(self, file_path: str):
        """加载已存在的Excel文件"""
        self.wb = load_workbook(file_path)
        self.ws = self.wb.active

    def _create_new(self):
        """创建新的Excel工作簿"""
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "身份证信息"
        self._init_header()
        self.is_new_file = True

    def _init_header(self):
        """初始化表头"""
        headers = ['序号', '姓名', '身份证号', '性别', '录入时间']
        for col, header in enumerate(headers, 1):
            self.ws.cell(row=1, column=col, value=header)

    def append_row(self, name: str, id_number: str, gender: str) -> int:
        """
        追加一行数据

        Args:
            name: 姓名
            id_number: 身份证号
            gender: 性别

        Returns:
            当前行号
        """
        # 获取下一行号
        next_row = self.ws.max_row + 1
        if self.ws.max_row == 1 and self.is_new_file:
            next_row = 2  # 如果是新文件且只有表头，则从第2行开始

        # 写入数据
        self.ws.cell(row=next_row, column=1, value=next_row - 1)  # 序号
        self.ws.cell(row=next_row, column=2, value=name)           # 姓名
        self.ws.cell(row=next_row, column=3, value=id_number)      # 身份证号
        self.ws.cell(row=next_row, column=4, value=gender)          # 性别
        self.ws.cell(row=next_row, column=5, value=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))  # 录入时间

        return next_row

    def save(self, file_path: Optional[str] = None):
        """
        保存Excel文件

        Args:
            file_path: 保存路径，如果为None则保存到当前文件路径
        """
        save_path = file_path or self.file_path
        if not save_path:
            raise ValueError("必须指定保存路径")

        self.wb.save(save_path)
        self.file_path = save_path

    def get_row_count(self) -> int:
        """获取数据行数（不含表头）"""
        return max(0, self.ws.max_row - 1)

    def close(self):
        """关闭工作簿"""
        if self.wb:
            self.wb.close()

    @staticmethod
    def create_new_file(file_path: str) -> 'ExcelHelper':
        """
        创建新的Excel文件

        Args:
            file_path: 文件路径

        Returns:
            ExcelHelper实例
        """
        helper = ExcelHelper()
        helper.file_path = file_path
        helper.is_new_file = True
        helper._init_header()
        helper.save(file_path)
        return helper

    @staticmethod
    def create_temp_worker_file(file_path: str) -> 'ExcelHelper':
        """
        创建临时人员录入表格

        Args:
            file_path: 文件路径

        Returns:
            ExcelHelper实例
        """
        helper = ExcelHelper()
        helper.file_path = file_path
        helper.is_new_file = True
        helper._init_temp_worker_header()
        helper.save(file_path)
        return helper

    def _init_temp_worker_header(self):
        """初始化临时人员表格表头"""
        headers = ['姓名(必填)', '身份证号（必填）', '性别（必填）', '联系电话（必填）', '备注']
        for col, header in enumerate(headers, 1):
            self.ws.cell(row=1, column=col, value=header)

    def append_temp_worker(self, name: str, id_number: str, gender: str, phone: str = '13898098730', remark: str = '') -> int:
        """
        追加一行临时人员数据

        Args:
            name: 姓名
            id_number: 身份证号
            gender: 性别
            phone: 联系电话（默认13898098730）
            remark: 备注（默认空）

        Returns:
            当前行号
        """
        next_row = self.ws.max_row + 1

        # 写入数据
        self.ws.cell(row=next_row, column=1, value=name)           # 姓名
        self.ws.cell(row=next_row, column=2, value=id_number)     # 身份证号
        self.ws.cell(row=next_row, column=3, value=gender)         # 性别
        self.ws.cell(row=next_row, column=4, value=phone)          # 联系电话
        self.ws.cell(row=next_row, column=5, value=remark)         # 备注

        return next_row

    @staticmethod
    def create_long_term_file(file_path: str) -> 'ExcelHelper':
        """
        创建长期人员录入表格

        Args:
            file_path: 文件路径

        Returns:
            ExcelHelper实例
        """
        helper = ExcelHelper()
        helper.file_path = file_path
        helper.is_new_file = True
        helper._init_long_term_header()
        helper.save(file_path)
        return helper

    def _init_long_term_header(self):
        """初始化长期人员表格表头"""
        headers = ['姓名(必填)', '身份证号（必填）', '性别（必填）', '在岗状态（必填）', '联系电话（必填）', '备注']
        for col, header in enumerate(headers, 1):
            self.ws.cell(row=1, column=col, value=header)

    def append_long_term_worker(self, name: str, id_number: str, gender: str, status: str = '在职在岗', phone: str = '13898098730', remark: str = '') -> int:
        """
        追加一行长期人员数据

        Args:
            name: 姓名
            id_number: 身份证号
            gender: 性别
            status: 在岗状态（默认在职在岗）
            phone: 联系电话（默认13898098730）
            remark: 备注（默认空）

        Returns:
            当前行号
        """
        next_row = self.ws.max_row + 1

        # 写入数据
        self.ws.cell(row=next_row, column=1, value=name)           # 姓名
        self.ws.cell(row=next_row, column=2, value=id_number)     # 身份证号
        self.ws.cell(row=next_row, column=3, value=gender)         # 性别
        self.ws.cell(row=next_row, column=4, value=status)          # 在岗状态
        self.ws.cell(row=next_row, column=5, value=phone)          # 联系电话
        self.ws.cell(row=next_row, column=6, value=remark)         # 备注

        return next_row
