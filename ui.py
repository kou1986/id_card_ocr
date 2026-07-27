"""
身份证识别工具 - tkinter图形界面
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import List, Optional
from PIL import Image, ImageTk
import threading

from ocr_engine import IDCardOCR
from excel_helper import ExcelHelper


class IDCardRecognizerUI:
    """身份证识别工具主界面"""

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("身份证信息识别工具")
        self.root.geometry("900x700")
        self.root.resizable(True, True)

        # 初始化组件
        self.ocr_engine: Optional[IDCardOCR] = None
        self.excel_helper: Optional[ExcelHelper] = None
        self.selected_images: List[str] = []
        self.image_previews: List[ImageTk.PhotoImage] = []

        # Excel文件路径
        self.excel_path = tk.StringVar()

        # 是否使用临时人员表格格式
        self.use_temp_worker_format = False
        # 是否使用长期人员表格格式
        self.use_long_term_format = False

        # 当前识别结果
        self.current_results: List[dict] = []

        self._setup_ui()

    def _setup_ui(self):
        """设置界面布局"""
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ===== 第一行：文件选择按钮 =====
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Button(button_frame, text="选择Excel保存路径", command=self.select_excel_path).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="新建Excel文件", command=self.create_new_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="建立临时人员表格", command=self.create_temp_worker_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="建立长期人员表格", command=self.create_long_term_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="添加身份证图片", command=self.add_images).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="清空图片列表", command=self.clear_images).pack(side=tk.LEFT, padx=5)

        # ===== Excel路径显示 =====
        path_frame = ttk.Frame(main_frame)
        path_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(path_frame, text="Excel路径:").pack(side=tk.LEFT, padx=5)
        ttk.Entry(path_frame, textvariable=self.excel_path, width=60).pack(side=tk.LEFT, padx=5)
        ttk.Label(path_frame, text="(请先选择或新建Excel文件)").pack(side=tk.LEFT, padx=5)

        # ===== 图片预览区域 =====
        preview_label_frame = ttk.LabelFrame(main_frame, text="已选图片预览", padding="5")
        preview_label_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # 创建画布和滚动条
        canvas_frame = ttk.Frame(preview_label_frame)
        canvas_frame.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(canvas_frame, bg='#f0f0f0')
        scrollbar_y = ttk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        scrollbar_x = ttk.Scrollbar(canvas_frame, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(xscrollcommand=scrollbar_x.set, yscrollcommand=scrollbar_y.set)

        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)

        # 图片容器框架
        self.image_frame = ttk.Frame(self.canvas)
        self.canvas.create_window((0, 0), window=self.image_frame, anchor=tk.NW)

        # ===== 识别结果预览区域 =====
        result_label_frame = ttk.LabelFrame(main_frame, text="识别结果预览", padding="5")
        result_label_frame.pack(fill=tk.X, pady=(0, 10))

        self.result_text = tk.Text(result_label_frame, height=8, width=100)
        self.result_text.pack(fill=tk.X)

        # ===== 状态栏 =====
        self.status_var = tk.StringVar(value="就绪")
        self.status_label = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN)
        self.status_label.pack(fill=tk.X, pady=(0, 5))

        # ===== 操作按钮 =====
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X)

        self.start_button = ttk.Button(action_frame, text="开始识别并录入", command=self.start_recognition)
        self.start_button.pack(side=tk.LEFT, padx=5)

        ttk.Button(action_frame, text="打开Excel文件", command=self.open_excel).pack(side=tk.LEFT, padx=5)

    def select_excel_path(self):
        """选择Excel文件路径"""
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls")]
        )
        if file_path:
            self.excel_path.set(file_path)
            self.excel_helper = ExcelHelper(file_path)
            self.status_var.set(f"已加载: {os.path.basename(file_path)}")

    def create_new_excel(self):
        """创建新的Excel文件"""
        file_path = filedialog.asksaveasfilename(
            title="新建Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")]
        )
        if file_path:
            self.excel_helper = ExcelHelper.create_new_file(file_path)
            self.excel_path.set(file_path)
            self.use_temp_worker_format = False
            self.status_var.set(f"已创建: {os.path.basename(file_path)}")

    def create_temp_worker_excel(self):
        """创建临时人员录入表格"""
        file_path = filedialog.asksaveasfilename(
            title="建立临时人员表格",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")]
        )
        if file_path:
            self.excel_helper = ExcelHelper.create_temp_worker_file(file_path)
            self.excel_path.set(file_path)
            self.use_temp_worker_format = True
            self.use_long_term_format = False
            self.status_var.set(f"已创建临时人员表格: {os.path.basename(file_path)}")

    def create_long_term_excel(self):
        """创建长期人员录入表格"""
        file_path = filedialog.asksaveasfilename(
            title="建立长期人员表格",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")]
        )
        if file_path:
            self.excel_helper = ExcelHelper.create_long_term_file(file_path)
            self.excel_path.set(file_path)
            self.use_long_term_format = True
            self.use_temp_worker_format = False
            self.status_var.set(f"已创建长期人员表格: {os.path.basename(file_path)}")

    def add_images(self):
        """添加身份证图片"""
        file_paths = filedialog.askopenfilenames(
            title="选择身份证图片",
            filetypes=[
                ("图片文件", "*.jpg *.jpeg *.png *.bmp"),
                ("所有文件", "*.*")
            ]
        )
        if file_paths:
            for path in file_paths:
                if path not in self.selected_images:
                    self.selected_images.append(path)
            self._update_image_preview()
            self.status_var.set(f"已添加 {len(file_paths)} 张图片，共 {len(self.selected_images)} 张")

    def clear_images(self):
        """清空图片列表"""
        self.selected_images.clear()
        self._update_image_preview()
        self.result_text.delete(1.0, tk.END)
        self.current_results.clear()
        self.status_var.set("已清空图片列表")

    def _update_image_preview(self):
        """更新图片预览"""
        # 清除旧预览
        for widget in self.image_frame.winfo_children():
            widget.destroy()
        self.image_previews.clear()

        # 行列布局
        cols = 4
        for i, img_path in enumerate(self.selected_images):
            row = i // cols
            col = i % cols

            try:
                # 加载并缩放图片
                img = Image.open(img_path)
                img.thumbnail((120, 150), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img)
                self.image_previews.append(photo)

                # 创建图片框
                frame = ttk.Frame(self.image_frame)
                frame.grid(row=row, column=col, padx=5, pady=5)

                label = ttk.Label(frame, image=photo, text=os.path.basename(img_path), compound=tk.TOP)
                label.pack()

                # 删除按钮
                btn = ttk.Button(frame, text="删除", width=8,
                                command=lambda p=i: self._remove_image(p))
                btn.pack(pady=2)

            except Exception as e:
                print(f"无法加载图片 {img_path}: {e}")

        # 更新canvas滚动区域
        self.image_frame.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox(tk.ALL))

    def _remove_image(self, index: int):
        """删除指定图片"""
        if 0 <= index < len(self.selected_images):
            self.selected_images.pop(index)
            self._update_image_preview()

    def start_recognition(self):
        """开始识别并录入"""
        if not self.excel_path.get():
            messagebox.showwarning("提示", "请先选择或新建Excel文件！")
            return

        if self.excel_helper is None:
            messagebox.showwarning("提示", "请先选择或新建Excel文件！")
            return

        if not self.selected_images:
            messagebox.showwarning("提示", "请先添加身份证图片！")
            return

        # 禁用开始按钮
        self.start_button.configure(state=tk.DISABLED)
        self.status_var.set("正在识别中...")
        self.result_text.delete(1.0, tk.END)

        # 在新线程中执行识别
        thread = threading.Thread(target=self._recognition_worker)
        thread.daemon = True
        thread.start()

    def _recognition_worker(self):
        """识别工作线程"""
        try:
            # 初始化OCR引擎（延迟加载）
            if self.ocr_engine is None:
                self.root.after(0, lambda: self.status_var.set("正在初始化OCR引擎..."))
                self.ocr_engine = IDCardOCR()

            results = []
            total = len(self.selected_images)

            for i, img_path in enumerate(self.selected_images):
                self.root.after(0, lambda idx=i, total=total, path=img_path:
                    self.status_var.set(f"正在识别第 {idx+1}/{total} 张: {os.path.basename(path)}"))

                result = self.ocr_engine.extract_info(img_path)
                results.append(result)

                # 实时更新结果预览
                self.root.after(0, lambda r=result, i=i:
                    self._update_result_preview(r, i))

            # 写入Excel
            self.root.after(0, lambda: self.status_var.set("正在写入Excel..."))
            for result in results:
                if self.use_temp_worker_format:
                    self.excel_helper.append_temp_worker(
                        name=result.get('name', ''),
                        id_number=result.get('id_number', ''),
                        gender=result.get('gender', '')
                    )
                elif self.use_long_term_format:
                    self.excel_helper.append_long_term_worker(
                        name=result.get('name', ''),
                        id_number=result.get('id_number', ''),
                        gender=result.get('gender', '')
                    )
                else:
                    self.excel_helper.append_row(
                        name=result.get('name', ''),
                        id_number=result.get('id_number', ''),
                        gender=result.get('gender', '')
                    )
            self.excel_helper.save()
            self.current_results = results

            # 完成
            self.root.after(0, lambda: self.status_var.set(
                f"识别完成！已处理 {len(results)} 张图片"))
            self.root.after(0, lambda: messagebox.showinfo(
                "完成", f"成功处理 {len(results)} 张身份证图片\n数据已保存到Excel"))

        except Exception as e:
            error_msg = str(e)
            self.root.after(0, lambda: self.status_var.set(f"识别失败: {error_msg}"))
            self.root.after(0, lambda msg=error_msg: self._show_copyable_error("错误", f"识别过程出错:\n{msg}"))
        finally:
            self.root.after(0, lambda: self.start_button.configure(state=tk.NORMAL))

    def _update_result_preview(self, result: dict, index: int):
        """更新识别结果预览"""
        self.result_text.insert(tk.END, f"第 {index + 1} 张图片:\n")
        self.result_text.insert(tk.END, f"  姓名: {result.get('name') or '未识别'}\n")
        self.result_text.insert(tk.END, f"  身份证号: {result.get('id_number') or '未识别'}\n")
        self.result_text.insert(tk.END, f"  性别: {result.get('gender') or '未识别'}\n")
        self.result_text.insert(tk.END, "-" * 50 + "\n")
        self.result_text.see(tk.END)

    def _show_copyable_error(self, title: str, message: str):
        """显示可复制的错误信息对话框"""
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("500x200")
        dialog.resizable(True, True)

        # 消息标签
        label = ttk.Label(dialog, text=message.split('\n')[0] + ":", padding=10)
        label.pack(anchor=tk.W)

        # 可复制的文本框
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        text_widget = tk.Text(text_frame, wrap=tk.WORD, height=6)
        scrollbar = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)

        text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        text_widget.insert(1.0, message)
        text_widget.configure(state=tk.DISABLED)  # 只读但可复制

        # 关闭按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy).pack()

        # 让对话框模态
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.focus_set()

    def open_excel(self):
        """打开Excel文件"""
        if not self.excel_path.get():
            messagebox.showwarning("提示", "请先选择或新建Excel文件！")
            return

        try:
            os.startfile(self.excel_path.get()) if os.name == 'nt' else None
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件:\n{str(e)}")

    def run(self):
        """运行程序"""
        self.root.mainloop()
