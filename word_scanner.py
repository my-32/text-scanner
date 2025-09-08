import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import docx
from docx.shared import Pt, RGBColor
import os
import re


class WordScannerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Word文档扫描检查器")
        self.root.geometry("1000x700")
        self.root.minsize(800, 600)

        # 设置中文字体支持
        self.style = ttk.Style()
        self.style.configure(".", font=("SimHei", 10))

        # 存储选择的文件
        self.selected_files = []
        # 存储扫描结果
        self.scan_results = []

        # 创建主框架
        self.main_frame = ttk.Frame(root, padding="10")
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # 创建标签页
        self.tab_control = ttk.Notebook(self.main_frame)

        # 文件选择标签页
        self.file_tab = ttk.Frame(self.tab_control)
        self.tab_control.add(self.file_tab, text="选择文件")

        # 扫描设置标签页
        self.settings_tab = ttk.Frame(self.tab_control)
        self.tab_control.add(self.settings_tab, text="扫描设置")

        # 扫描结果标签页
        self.results_tab = ttk.Frame(self.tab_control)
        self.tab_control.add(self.results_tab, text="扫描结果")

        self.tab_control.pack(expand=1, fill="both")

        # 初始化各标签页
        self.init_file_tab()
        self.init_settings_tab()
        self.init_results_tab()

        # 初始化扫描设置
        self.init_scan_settings()

    def init_file_tab(self):
        """初始化文件选择标签页"""
        # 文件选择框架
        file_frame = ttk.LabelFrame(self.file_tab, text="选择Word文档", padding="10")
        file_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 按钮框架
        btn_frame = ttk.Frame(file_frame)
        btn_frame.pack(fill=tk.X, pady=5)

        # 添加文件按钮
        add_btn = ttk.Button(btn_frame, text="添加文件", command=self.add_files)
        add_btn.pack(side=tk.LEFT, padx=5)

        # 移除文件按钮
        remove_btn = ttk.Button(btn_frame, text="移除选中文件", command=self.remove_file)
        remove_btn.pack(side=tk.LEFT, padx=5)

        # 清空按钮
        clear_btn = ttk.Button(btn_frame, text="清空列表", command=self.clear_files)
        clear_btn.pack(side=tk.LEFT, padx=5)

        # 开始扫描按钮
        scan_btn = ttk.Button(btn_frame, text="开始扫描", command=self.start_scan)
        scan_btn.pack(side=tk.RIGHT, padx=5)

        # 文件列表
        self.file_listbox = tk.Listbox(file_frame, selectmode=tk.EXTENDED, height=15)
        self.file_listbox.pack(fill=tk.BOTH, expand=True, pady=5)

        # 滚动条
        scrollbar = ttk.Scrollbar(self.file_listbox, orient="vertical", command=self.file_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)

    def init_settings_tab(self):
        """初始化扫描设置标签页"""
        # 创建一个主框架放置滚动区域
        main_frame = ttk.Frame(self.settings_tab)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 创建滚动区域
        canvas = tk.Canvas(main_frame)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 文本内容检查设置
        content_frame = ttk.LabelFrame(scrollable_frame, text="文本内容检查", padding="10")
        content_frame.pack(fill=tk.X, padx=10, pady=5)

        # 检查拼写错误
        self.check_spelling = tk.BooleanVar(value=True)
        ttk.Checkbutton(content_frame, text="检查拼写错误", variable=self.check_spelling).pack(anchor=tk.W, pady=2)

        # 检查重复内容
        self.check_duplicates = tk.BooleanVar(value=True)
        ttk.Checkbutton(content_frame, text="检查重复内容", variable=self.check_duplicates).pack(anchor=tk.W, pady=2)

        # 自定义关键词检查
        keyword_frame = ttk.Frame(content_frame)
        keyword_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Label(keyword_frame, text="检查关键词（用逗号分隔）:").pack(side=tk.LEFT)
        self.keywords = tk.StringVar()
        ttk.Entry(keyword_frame, textvariable=self.keywords, width=50).pack(side=tk.LEFT, padx=5)

        # 字体格式检查设置
        font_frame = ttk.LabelFrame(scrollable_frame, text="字体格式检查", padding="10")
        font_frame.pack(fill=tk.X, padx=10, pady=5)

        # 检查字体
        self.check_font = tk.BooleanVar(value=True)
        font_check_frame = ttk.Frame(font_frame)
        font_check_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(font_check_frame, text="检查字体:", variable=self.check_font).pack(side=tk.LEFT)
        self.required_font = tk.StringVar(value="宋体")
        ttk.Entry(font_check_frame, textvariable=self.required_font, width=20).pack(side=tk.LEFT, padx=5)

        # 检查标题字体大小
        self.check_title_size = tk.BooleanVar(value=True)
        title_size_frame = ttk.Frame(font_frame)
        title_size_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(title_size_frame, text="标题字体大小:", variable=self.check_title_size).pack(side=tk.LEFT)
        self.title_font_size = tk.StringVar(value="24")
        ttk.Entry(title_size_frame, textvariable=self.title_font_size, width=5).pack(side=tk.LEFT, padx=5)
        ttk.Label(title_size_frame, text="pt").pack(side=tk.LEFT)

        # 检查正文字体大小
        self.check_body_size = tk.BooleanVar(value=True)
        body_size_frame = ttk.Frame(font_frame)
        body_size_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(body_size_frame, text="正文字体大小:", variable=self.check_body_size).pack(side=tk.LEFT)
        self.body_font_size = tk.StringVar(value="12")
        ttk.Entry(body_size_frame, textvariable=self.body_font_size, width=5).pack(side=tk.LEFT, padx=5)
        ttk.Label(body_size_frame, text="pt").pack(side=tk.LEFT)

        # 段落格式检查设置
        paragraph_frame = ttk.LabelFrame(scrollable_frame, text="段落格式检查", padding="10")
        paragraph_frame.pack(fill=tk.X, padx=10, pady=5)

        # 检查行间距
        self.check_line_spacing = tk.BooleanVar(value=True)
        line_spacing_frame = ttk.Frame(paragraph_frame)
        line_spacing_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(line_spacing_frame, text="行间距:", variable=self.check_line_spacing).pack(side=tk.LEFT)
        self.line_spacing = tk.StringVar(value="1.5")
        ttk.Entry(line_spacing_frame, textvariable=self.line_spacing, width=5).pack(side=tk.LEFT, padx=5)
        ttk.Label(line_spacing_frame, text="倍").pack(side=tk.LEFT)

        # 检查段前距
        self.check_before_spacing = tk.BooleanVar(value=True)
        before_spacing_frame = ttk.Frame(paragraph_frame)
        before_spacing_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(before_spacing_frame, text="段前距:", variable=self.check_before_spacing).pack(side=tk.LEFT)
        self.before_spacing = tk.StringVar(value="0")
        ttk.Entry(before_spacing_frame, textvariable=self.before_spacing, width=5).pack(side=tk.LEFT, padx=5)
        ttk.Label(before_spacing_frame, text="磅").pack(side=tk.LEFT)

        # 检查段后距
        self.check_after_spacing = tk.BooleanVar(value=True)
        after_spacing_frame = ttk.Frame(paragraph_frame)
        after_spacing_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(after_spacing_frame, text="段后距:", variable=self.check_after_spacing).pack(side=tk.LEFT)
        self.after_spacing = tk.StringVar(value="0")
        ttk.Entry(after_spacing_frame, textvariable=self.after_spacing, width=5).pack(side=tk.LEFT, padx=5)
        ttk.Label(after_spacing_frame, text="磅").pack(side=tk.LEFT)

        # 检查对齐方式
        self.check_alignment = tk.BooleanVar(value=True)
        alignment_frame = ttk.Frame(paragraph_frame)
        alignment_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(alignment_frame, text="对齐方式:", variable=self.check_alignment).pack(side=tk.LEFT)
        self.alignment = tk.StringVar(value="左对齐")
        alignments = ["左对齐", "居中对齐", "右对齐", "两端对齐"]
        ttk.Combobox(alignment_frame, textvariable=self.alignment, values=alignments, state="readonly", width=10).pack(
            side=tk.LEFT, padx=5)

        # 文档结构检查设置
        structure_frame = ttk.LabelFrame(scrollable_frame, text="文档结构检查", padding="10")
        structure_frame.pack(fill=tk.X, padx=10, pady=5)

        # 检查标题样式
        self.check_headings = tk.BooleanVar(value=True)
        ttk.Checkbutton(structure_frame, text="检查标题样式使用", variable=self.check_headings).pack(anchor=tk.W, pady=2)

        # 检查页码
        self.check_page_numbers = tk.BooleanVar(value=True)
        ttk.Checkbutton(structure_frame, text="检查页码设置", variable=self.check_page_numbers).pack(anchor=tk.W, pady=2)

        # 检查页眉页脚
        self.check_header_footer = tk.BooleanVar(value=True)
        ttk.Checkbutton(structure_frame, text="检查页眉页脚", variable=self.check_header_footer).pack(anchor=tk.W, pady=2)

        # 表格检查设置
        table_frame = ttk.LabelFrame(scrollable_frame, text="表格检查", padding="10")
        table_frame.pack(fill=tk.X, padx=10, pady=5)

        # 检查表格边框
        self.check_table_borders = tk.BooleanVar(value=True)
        ttk.Checkbutton(table_frame, text="检查表格边框", variable=self.check_table_borders).pack(anchor=tk.W, pady=2)

        # 检查表格对齐
        self.check_table_alignment = tk.BooleanVar(value=True)
        ttk.Checkbutton(table_frame, text="检查表格对齐", variable=self.check_table_alignment).pack(anchor=tk.W, pady=2)

        # 图片检查设置
        image_frame = ttk.LabelFrame(scrollable_frame, text="图片检查", padding="10")
        image_frame.pack(fill=tk.X, padx=10, pady=5)

        # 检查图片alt文本
        self.check_image_alt = tk.BooleanVar(value=True)
        ttk.Checkbutton(image_frame, text="检查图片是否有替代文本", variable=self.check_image_alt).pack(anchor=tk.W, pady=2)

        # 检查图片大小
        self.check_image_size = tk.BooleanVar(value=True)
        image_size_frame = ttk.Frame(image_frame)
        image_size_frame.pack(fill=tk.X, anchor=tk.W, pady=2)
        ttk.Checkbutton(image_size_frame, text="最大图片尺寸:", variable=self.check_image_size).pack(side=tk.LEFT)
        self.max_image_width = tk.StringVar(value="600")
        ttk.Label(image_size_frame, text="宽:").pack(side=tk.LEFT)
        ttk.Entry(image_size_frame, textvariable=self.max_image_width, width=5).pack(side=tk.LEFT, padx=2)
        ttk.Label(image_size_frame, text="px").pack(side=tk.LEFT, padx=2)
        self.max_image_height = tk.StringVar(value="400")
        ttk.Label(image_size_frame, text="高:").pack(side=tk.LEFT, padx=5)
        ttk.Entry(image_size_frame, textvariable=self.max_image_height, width=5).pack(side=tk.LEFT, padx=2)
        ttk.Label(image_size_frame, text="px").pack(side=tk.LEFT, padx=2)

        # 保存设置按钮
        save_btn = ttk.Button(scrollable_frame, text="保存设置", command=self.save_settings)
        save_btn.pack(pady=10)

    def init_results_tab(self):
        """初始化扫描结果标签页"""
        # 结果框架
        result_frame = ttk.LabelFrame(self.results_tab, text="扫描结果", padding="10")
        result_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 结果列表
        self.result_tree = ttk.Treeview(result_frame, columns=("file", "issue", "location", "suggestion"),
                                        show="headings")
        self.result_tree.heading("file", text="文件")
        self.result_tree.heading("issue", text="问题类型")
        self.result_tree.heading("location", text="位置")
        self.result_tree.heading("suggestion", text="建议")

        # 设置列宽
        self.result_tree.column("file", width=200)
        self.result_tree.column("issue", width=150)
        self.result_tree.column("location", width=100)
        self.result_tree.column("suggestion", width=400)

        # 添加滚动条
        yscrollbar = ttk.Scrollbar(result_frame, orient="vertical", command=self.result_tree.yview)
        yscrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.result_tree.configure(yscrollcommand=yscrollbar.set)

        xscrollbar = ttk.Scrollbar(result_frame, orient="horizontal", command=self.result_tree.xview)
        xscrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.result_tree.configure(xscrollcommand=xscrollbar.set)

        self.result_tree.pack(fill=tk.BOTH, expand=True)

        # 按钮框架
        btn_frame = ttk.Frame(result_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        # 导出结果按钮
        export_btn = ttk.Button(btn_frame, text="导出结果", command=self.export_results)
        export_btn.pack(side=tk.RIGHT, padx=5)

        # 清空结果按钮
        clear_btn = ttk.Button(btn_frame, text="清空结果", command=self.clear_results)
        clear_btn.pack(side=tk.RIGHT, padx=5)

    def init_scan_settings(self):
        """初始化扫描设置"""
        # 这里可以从配置文件加载设置
        pass

    def save_settings(self):
        """保存扫描设置"""
        # 这里可以将设置保存到配置文件
        messagebox.showinfo("保存成功", "扫描设置已保存")

    def add_files(self):
        """添加Word文件"""
        files = filedialog.askopenfilenames(
            title="选择Word文档",
            filetypes=[("Word文档", "*.docx"), ("所有文件", "*.*")]
        )

        if files:
            for file in files:
                if file not in self.selected_files:
                    self.selected_files.append(file)
                    self.file_listbox.insert(tk.END, os.path.basename(file))

    def remove_file(self):
        """移除选中的文件"""
        selected_indices = self.file_listbox.curselection()
        if not selected_indices:
            return

        # 从后往前删除，避免索引变化问题
        for i in sorted(selected_indices, reverse=True):
            self.file_listbox.delete(i)
            del self.selected_files[i]

    def clear_files(self):
        """清空文件列表"""
        self.file_listbox.delete(0, tk.END)
        self.selected_files = []

    def start_scan(self):
        """开始扫描选中的文件"""
        if not self.selected_files:
            messagebox.showwarning("警告", "请先添加Word文档")
            return

        # 清空之前的结果
        self.clear_results()

        # 扫描每个文件
        for file_path in self.selected_files:
            self.scan_document(file_path)

        messagebox.showinfo("完成", "扫描已完成")
        # 切换到结果标签页
        self.tab_control.select(2)

    def scan_document(self, file_path):
        """扫描单个Word文档"""
        try:
            doc = docx.Document(file_path)
            file_name = os.path.basename(file_path)

            # 检查文本内容
            self.check_content(doc, file_name)

            # 检查字体格式
            self.check_font_format(doc, file_name)

            # 检查段落格式
            self.check_paragraph_format(doc, file_name)

            # 检查文档结构
            self.check_document_structure(doc, file_name)

            # 检查表格
            self.check_tables(doc, file_name)

            # 检查图片
            self.check_images(doc, file_name)

        except Exception as e:
            self.add_result(file_name, "扫描错误", "", f"无法扫描文档: {str(e)}")

    def check_content(self, doc, file_name):
        """检查文档内容"""
        all_text = []
        paragraphs = []

        # 收集所有段落文本
        for para_idx, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            if text:
                all_text.append(text)
                paragraphs.append((para_idx + 1, text))

        # 检查拼写错误（简单示例）
        if self.check_spelling.get():
            # 这里只是简单示例，实际应用中应该使用专业拼写检查库
            misspelled_words = self.simple_spell_check(all_text)
            for word, para_idx in misspelled_words:
                self.add_result(
                    file_name,
                    "拼写错误",
                    f"段落 {para_idx}",
                    f"可能存在拼写错误: '{word}'，请检查是否正确"
                )

        # 检查重复内容
        if self.check_duplicates.get():
            duplicates = self.find_duplicates(paragraphs)
            for (para1, text), (para2, _) in duplicates:
                self.add_result(
                    file_name,
                    "重复内容",
                    f"段落 {para1} 和 {para2}",
                    f"发现重复内容: '{text[:50]}...'，建议合并或修改其中一段"
                )

        # 检查关键词
        keywords = self.keywords.get().strip()
        if keywords:
            keyword_list = [kw.strip() for kw in keywords.split(',') if kw.strip()]
            for kw in keyword_list:
                found = False
                for para_idx, text in paragraphs:
                    if kw in text:
                        found = True
                        break
                if not found:
                    self.add_result(
                        file_name,
                        "关键词缺失",
                        "全文",
                        f"未找到关键词: '{kw}'，建议适当添加该关键词"
                    )

    def check_font_format(self, doc, file_name):
        """检查字体格式"""
        # 检查字体
        if self.check_font.get():
            required_font = self.required_font.get()
            if required_font:
                for para_idx, para in enumerate(doc.paragraphs):
                    for run in para.runs:
                        if run.font.name != required_font:
                            self.add_result(
                                file_name,
                                "字体不符",
                                f"段落 {para_idx + 1}",
                                f"发现字体 '{run.font.name}'，建议改为 '{required_font}'"
                            )

        # 检查标题字体大小
        if self.check_title_size.get():
            try:
                required_size = float(self.title_font_size.get())
                # 检查标题样式的段落
                for para_idx, para in enumerate(doc.paragraphs):
                    if para.style.name.startswith(('Heading', '标题')):
                        for run in para.runs:
                            if run.font.size and run.font.size.pt != required_size:
                                self.add_result(
                                    file_name,
                                    "标题字体大小不符",
                                    f"段落 {para_idx + 1} (标题)",
                                    f"标题字体大小为 {run.font.size.pt}pt，建议改为 {required_size}pt"
                                )
            except ValueError:
                self.add_result(
                    file_name,
                    "设置错误",
                    "",
                    "标题字体大小设置无效，请检查设置"
                )

        # 检查正文字体大小
        if self.check_body_size.get():
            try:
                required_size = float(self.body_font_size.get())
                # 检查非标题样式的段落
                for para_idx, para in enumerate(doc.paragraphs):
                    if not para.style.name.startswith(('Heading', '标题')) and para.text.strip():
                        for run in para.runs:
                            if run.font.size and run.font.size.pt != required_size:
                                self.add_result(
                                    file_name,
                                    "正文字体大小不符",
                                    f"段落 {para_idx + 1}",
                                    f"正文字体大小为 {run.font.size.pt}pt，建议改为 {required_size}pt"
                                )
            except ValueError:
                self.add_result(
                    file_name,
                    "设置错误",
                    "",
                    "正文字体大小设置无效，请检查设置"
                )

    def check_paragraph_format(self, doc, file_name):
        """检查段落格式"""
        # 检查行间距
        if self.check_line_spacing.get():
            try:
                required_spacing = float(self.line_spacing.get())
                for para_idx, para in enumerate(doc.paragraphs):
                    if para.text.strip() and para.paragraph_format.line_spacing != required_spacing:
                        self.add_result(
                            file_name,
                            "行间距不符",
                            f"段落 {para_idx + 1}",
                            f"行间距为 {para.paragraph_format.line_spacing} 倍，建议改为 {required_spacing} 倍"
                        )
            except ValueError:
                self.add_result(
                    file_name,
                    "设置错误",
                    "",
                    "行间距设置无效，请检查设置"
                )

        # 检查段前距
        if self.check_before_spacing.get():
            try:
                required_before = float(self.before_spacing.get())
                for para_idx, para in enumerate(doc.paragraphs):
                    if para.text.strip() and para.paragraph_format.space_before != required_before:
                        self.add_result(
                            file_name,
                            "段前距不符",
                            f"段落 {para_idx + 1}",
                            f"段前距为 {para.paragraph_format.space_before} 磅，建议改为 {required_before} 磅"
                        )
            except ValueError:
                self.add_result(
                    file_name,
                    "设置错误",
                    "",
                    "段前距设置无效，请检查设置"
                )

        # 检查段后距
        if self.check_after_spacing.get():
            try:
                required_after = float(self.after_spacing.get())
                for para_idx, para in enumerate(doc.paragraphs):
                    if para.text.strip() and para.paragraph_format.space_after != required_after:
                        self.add_result(
                            file_name,
                            "段后距不符",
                            f"段落 {para_idx + 1}",
                            f"段后距为 {para.paragraph_format.space_after} 磅，建议改为 {required_after} 磅"
                        )
            except ValueError:
                self.add_result(
                    file_name,
                    "设置错误",
                    "",
                    "段后距设置无效，请检查设置"
                )

        # 检查对齐方式
        if self.check_alignment.get():
            alignment_map = {
                "左对齐": 0,
                "居中对齐": 1,
                "右对齐": 2,
                "两端对齐": 3
            }

            required_align = self.alignment.get()
            if required_align in alignment_map:
                required_code = alignment_map[required_align]
                for para_idx, para in enumerate(doc.paragraphs):
                    if para.text.strip() and para.paragraph_format.alignment != required_code:
                        current_align = [k for k, v in alignment_map.items() if v == para.paragraph_format.alignment][0]
                        self.add_result(
                            file_name,
                            "对齐方式不符",
                            f"段落 {para_idx + 1}",
                            f"对齐方式为 {current_align}，建议改为 {required_align}"
                        )

    def check_document_structure(self, doc, file_name):
        """检查文档结构"""
        # 检查标题样式使用
        if self.check_headings.get():
            has_headings = False
            for para in doc.paragraphs:
                if para.style.name.startswith(('Heading', '标题')):
                    has_headings = True
                    break

            if not has_headings:
                self.add_result(
                    file_name,
                    "缺少标题样式",
                    "全文",
                    "未发现使用标题样式的段落，建议使用标题样式组织文档结构"
                )

        # 检查页码（简单检查，实际可能需要更复杂的逻辑）
        if self.check_page_numbers.get():
            # 这里只是简单判断，实际页码检查比较复杂
            has_page_numbers = False
            # 检查页眉页脚中是否有页码字段
            for section in doc.sections:
                for para in section.header.paragraphs + section.footer.paragraphs:
                    for run in para.runs:
                        if 'PAGE' in run._element.xml:  # 简单判断是否包含页码字段
                            has_page_numbers = True
                            break
                if has_page_numbers:
                    break

            if not has_page_numbers:
                self.add_result(
                    file_name,
                    "缺少页码",
                    "文档",
                    "未发现页码设置，建议添加页码以便阅读"
                )

        # 检查页眉页脚
        if self.check_header_footer.get():
            has_header = False
            has_footer = False

            for section in doc.sections:
                if any(para.text.strip() for para in section.header.paragraphs):
                    has_header = True
                if any(para.text.strip() for para in section.footer.paragraphs):
                    has_footer = True

            if not has_header:
                self.add_result(
                    file_name,
                    "缺少页眉",
                    "文档",
                    "未发现页眉内容，建议添加适当的页眉信息"
                )

            if not has_footer:
                self.add_result(
                    file_name,
                    "缺少页脚",
                    "文档",
                    "未发现页脚内容，建议添加适当的页脚信息"
                )

    def check_tables(self, doc, file_name):
        """检查表格"""
        if not doc.tables:
            return

        # 检查表格边框
        if self.check_table_borders.get():
            for table_idx, table in enumerate(doc.tables):
                # 简单检查是否有边框（实际可能需要更复杂的检查）
                has_borders = False
                # 检查第一个单元格的边框
                if table.cell(0, 0)._tc.get_or_add_tcPr().get_or_add_tcBorders():
                    has_borders = True

                if not has_borders:
                    self.add_result(
                        file_name,
                        "表格缺少边框",
                        f"表格 {table_idx + 1}",
                        "表格可能缺少边框设置，建议添加边框以提高可读性"
                    )

        # 检查表格对齐
        if self.check_table_alignment.get():
            alignment_map = {
                0: "左对齐",
                1: "居中对齐",
                2: "右对齐"
            }

            for table_idx, table in enumerate(doc.tables):
                align = table.alignment
                if align != 1:  # 1 是居中对齐
                    current_align = alignment_map.get(align, "未知对齐")
                    self.add_result(
                        file_name,
                        "表格对齐方式",
                        f"表格 {table_idx + 1}",
                        f"表格当前为 {current_align}，建议设置为居中对齐"
                    )

    def check_images(self, doc, file_name):
        """检查图片"""
        # 统计文档中的图片数量
        image_count = 0
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                image_count += 1

        if image_count == 0:
            return

        # 检查图片替代文本（python-docx 对图片的支持有限，这里是简单检查）
        if self.check_image_alt.get():
            # 这是一个简化的检查，实际获取图片alt文本比较复杂
            # 这里只是提示检查，而不是实际验证
            self.add_result(
                file_name,
                "图片替代文本检查",
                f"所有图片 ({image_count} 张)",
                "建议检查所有图片是否包含适当的替代文本，以提高可访问性"
            )

        # 检查图片大小
        if self.check_image_size.get():
            try:
                max_width = int(self.max_image_width.get())
                max_height = int(self.max_image_height.get())
                # 这是一个简化的检查，实际获取图片尺寸需要更复杂的处理
                self.add_result(
                    file_name,
                    "图片大小检查",
                    f"所有图片 ({image_count} 张)",
                    f"建议检查图片大小，确保不超过 {max_width}x{max_height} 像素"
                )
            except ValueError:
                self.add_result(
                    file_name,
                    "设置错误",
                    "",
                    "图片大小设置无效，请检查设置"
                )

    def simple_spell_check(self, text_list):
        """简单的拼写检查（示例）"""
        # 这只是一个简单示例，实际应用中应该使用专业拼写检查库
        # 如 pyspellchecker 或其他语言处理库
        common_misspellings = {
            "teh": "the",
            "wrok": "work",
            "goign": "going",
            "thsi": "this",
            "taht": "that",
            "youe": "your",
            "beleive": "believe",
            "recieve": "receive"
        }

        misspelled = []
        for para_idx, text in enumerate(text_list):
            words = re.findall(r'\b\w+\b', text.lower())
            for word in words:
                if word in common_misspellings:
                    misspelled.append((word, para_idx + 1))

        return misspelled

    def find_duplicates(self, paragraphs):
        """查找重复的段落"""
        duplicates = []
        seen = {}

        for para_idx, text in paragraphs:
            # 简化文本，忽略大小写和标点符号
            simplified = re.sub(r'[^\w\s]', '', text.lower().strip())
            if len(simplified) < 10:  # 忽略过短的文本
                continue

            if simplified in seen:
                duplicates.append((seen[simplified], (para_idx, text)))
            else:
                seen[simplified] = (para_idx, text)

        return duplicates

    def add_result(self, file_name, issue, location, suggestion):
        """添加扫描结果"""
        self.result_tree.insert("", tk.END, values=(file_name, issue, location, suggestion))
        self.scan_results.append({
            "file": file_name,
            "issue": issue,
            "location": location,
            "suggestion": suggestion
        })

    def clear_results(self):
        """清空扫描结果"""
        for item in self.result_tree.get_children():
            self.result_tree.delete(item)
        self.scan_results = []

    def export_results(self):
        """导出扫描结果"""
        if not self.scan_results:
            messagebox.showwarning("警告", "没有可导出的结果")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
            title="导出扫描结果"
        )

        if file_path:
            try:
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write("Word文档扫描检查结果\n")
                    f.write("=" * 50 + "\n\n")

                    for result in self.scan_results:
                        f.write(f"文件: {result['file']}\n")
                        f.write(f"问题类型: {result['issue']}\n")
                        f.write(f"位置: {result['location']}\n")
                        f.write(f"建议: {result['suggestion']}\n")
                        f.write("-" * 50 + "\n")

                messagebox.showinfo("成功", f"结果已导出到 {file_path}")
            except Exception as e:
                messagebox.showerror("错误", f"导出失败: {str(e)}")


if __name__ == "__main__":
    # 确保中文显示正常
    root = tk.Tk()
    app = WordScannerApp(root)
    root.mainloop()
