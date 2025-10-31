"""
主应用程序模块
签证资料收集系统的主界面和业务逻辑
"""

import tkinter as tk
from tkinter import ttk, filedialog
from datetime import datetime
import os

from constants import (
    APP_TITLE, WINDOW_WIDTH, WINDOW_HEIGHT,
    LEFT_PANEL_WIDTH, MIDDLE_PANEL_WIDTH, RIGHT_PANEL_WIDTH,
    BG_COLOR, SURFACE_COLOR, TEXT_COLOR, GRAY_COLOR, TABLE_COLOR,
    PRIMARY_COLOR, PRIMARY_HOVER, PRIMARY_PRESSED,
    FONT_FAMILY, FONT_SIZE_NORMAL, FONT_SIZE_SMALL,
    TABLE_COLUMNS, TABLE_HEADERS, TABLE_COLUMN_WIDTHS,
    SUCCESS_COLOR, WARNING_COLOR, DANGER_COLOR, FIFTH_WORKDAY_COLOR,
    CANCELLED_COLOR, DISABLED_COLOR,
    SEND_STATUS_OPTIONS, MATERIALS_DIR
)
from utils import (
    hide_console, CenteredMessageBox, center_window,
    clear_placeholder, restore_placeholder, parse_datetime,
    validate_date_format, copy_to_clipboard, calculate_materials_completion
)
from typing import Dict, List, Any
from data_manager import DataManager
from visa_manager import VisaTypeManager, VisaTypeManagerDialog
from guest_manager import GuestManager, CustomizeMaterialsDialog
from holiday_manager import HolidayManager, HolidayManagerDialog
from ui_components import (
    CustomListbox, CustomText, StatusBar, ScrollableFrame,
    PlaceholderEntry, EditableTreeview
)


class VisaMaterialTracker:
    """签证资料收��系统主类"""

    def __init__(self, root):
        """初始化签证资料收集系统"""
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.root.resizable(True, True)  # 允许调整窗口大小

        # 计算窗口居中位置
        center_window(self.root, WINDOW_WIDTH, WINDOW_HEIGHT)

        # 设置样式
        self._configure_styles()

        # 初始化管理器
        self.visa_manager = VisaTypeManager(self.root)
        self.holiday_manager = HolidayManager()

        # 加载签证类型配置（在创建数据管理器之前）
        try:
            self.visa_manager.load_visa_types_from_config()
        except Exception as e:
            print(f"加载签证类型配置失败：{e}")
            # 使用内置默认配置
            self.visa_manager.visa_types = self.visa_manager.get_visa_types()

        # 关键修复：确保签证类型配置文件始终存在且是最新的
        if not self.visa_manager.get_visa_types():
            print("未找到签证类型配置，使用内置默认配置")
            # 重新初始化签证类型为默认值
            self.visa_manager.visa_types = self.visa_manager.get_visa_types()

        # 确保配置文件存在且完整
        self.visa_manager.ensure_config_file_exists()

        self.data_manager = DataManager(self.visa_manager.get_visa_types())
        self.guest_manager = GuestManager(self.data_manager, self.visa_manager)

        # 确保必要目录存在
        self._ensure_directories()

        # 加载数据
        try:
            self.data_manager.load_data()
        except Exception as e:
            print(f"加载数据失败：{e}")
            CenteredMessageBox.showerror("错误", f"加载数据失败：{e}")

        # 初始化UI
        self._create_widgets()

        # 刷新界面 - 使用after确保UI完全创建后再刷新
        self.root.after(100, self._refresh_interface)

        # 绑定窗口关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

    def _configure_styles(self):
        """配置界面样式"""
        # 设置根窗口背景
        self.root.configure(bg="#F5F5F5")

        # 创建样式对象
        self.style = ttk.Style()
        self.style.theme_use("clam")

        # 按钮样式
        self.style.configure(
            "TButton",
            background=PRIMARY_COLOR,
            foreground="white",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            padding=8,
            relief="flat",
        )
        self.style.map(
            "TButton",
            background=[("active", PRIMARY_HOVER), ("pressed", PRIMARY_PRESSED)],
            foreground=[("disabled", DISABLED_COLOR)],
        )

        # 输入框样式
        self.style.configure("TEntry", font=(FONT_FAMILY, FONT_SIZE_NORMAL))

        # 标签样式
        self.style.configure("TLabel", background=BG_COLOR, foreground=TEXT_COLOR)

        # 框架样式
        self.style.configure("TFrame", background=BG_COLOR)

        # LabelFrame样式（解决内部背景色问题）
        self.style.configure("TLabelFrame", background=BG_COLOR, borderwidth=1, relief="solid")
        self.style.configure("TLabelFrame.Label", background=BG_COLOR, foreground=TEXT_COLOR, font=(FONT_FAMILY, FONT_SIZE_NORMAL, "bold"))
        # 强制更新所有现有LabelFrame
        self.style.map("TLabelFrame", background=[("active", BG_COLOR), ("!disabled", BG_COLOR)])

        # Treeview（表格）样式
        self.style.configure(
            "Treeview",
            background=TABLE_COLOR,
            fieldbackground=TABLE_COLOR,
            foreground=TEXT_COLOR,
            rowheight=28,
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
        )
        self.style.configure(
            "Treeview.Heading",
            background=TABLE_COLOR,
            foreground=TEXT_COLOR,
            font=(FONT_FAMILY, FONT_SIZE_NORMAL, "bold"),
        )

    def _ensure_directories(self):
        """确保必要的目录存在"""
        import os
        directories = ['data', 'logs', 'uploads', 'web/uploads', 'web/templates']
        for directory in directories:
            try:
                os.makedirs(directory, exist_ok=True)
            except Exception as e:
                print(f"创建目录 {directory} 失败：{e}")

        # 确保资料目录存在
        if not os.path.exists(MATERIALS_DIR):
            os.makedirs(MATERIALS_DIR, exist_ok=True)

    def _create_widgets(self):
        """创建界面组件"""
        # 创建主框架
        self.main_frame = ttk.Frame(self.root, padding="10 10 10 10")
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧区域
        self._create_left_panel()

        # 中间区域
        self._create_middle_panel()

        # 右侧区域
        self._create_right_panel()

        # 状态栏
        self.status_bar = StatusBar(self.root)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def _create_left_panel(self):
        """创建左侧功能面板"""
        self.left_frame = ttk.Frame(self.main_frame, width=LEFT_PANEL_WIDTH)
        self.left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        self.left_frame.pack_propagate(False)

        # 添加新人区域
        self._create_add_guest_section()

        # 基础资料区域
        self._create_basic_info_section()

        # 系统功能区域
        self._create_functions_section()

        # 搜索检索功能区域
        self._create_search_section()

    def _create_add_guest_section(self):
        """创建添加客人区域"""
        add_frame = ttk.LabelFrame(self.left_frame, text="添加新人")
        add_frame.pack(fill=tk.X, pady=(0, 10))

        input_frame = ttk.Frame(add_frame)
        input_frame.pack(fill=tk.X, padx=10, pady=10)

        # 姓名输入框
        self.name_entry = PlaceholderEntry(
            input_frame,
            placeholder="客人姓名",
            width=15,
            font=(FONT_FAMILY, FONT_SIZE_SMALL)
        )
        self.name_entry.pack(fill=tk.X, padx=5, pady=3)

        # 签证类型下拉框
        self.visa_var = tk.StringVar()
        visa_types = list(self.visa_manager.get_visa_types().keys())
        self.visa_combobox = ttk.Combobox(
            input_frame,
            textvariable=self.visa_var,
            values=visa_types,
            state="readonly",
            width=15,
            font=(FONT_FAMILY, FONT_SIZE_SMALL)
        )
        self.visa_combobox.pack(fill=tk.X, padx=5, pady=3)
        if visa_types:
            self.visa_combobox.current(0)

        # 销售输入框
        self.sales_entry = PlaceholderEntry(
            input_frame,
            placeholder="销售",
            width=15,
            font=(FONT_FAMILY, FONT_SIZE_SMALL)
        )
        self.sales_entry.pack(fill=tk.X, padx=5, pady=3)

        # 添加客人按钮
        ttk.Button(input_frame, text="+ 添加客人", command=self._add_guest).pack(
            fill=tk.X, padx=5, pady=8
        )

    def _create_basic_info_section(self):
        """创建基础资料区域"""
        self.basic_info_frame = ttk.LabelFrame(self.left_frame, text="基础资料")
        self.basic_info_frame.pack(fill=tk.X, pady=(0, 0))
        try:
            self.basic_info_frame.configure(height=115)
        except Exception:
            pass
        self.basic_info_frame.pack_propagate(False)

        # 基础资料内容
        self.basic_info_content = ttk.Frame(self.basic_info_frame)
        self.basic_info_content.pack(fill=tk.BOTH, expand=True, padx=10, pady=2)

        # 显示提示信息
        self.basic_info_label = ttk.Label(
            self.basic_info_content,
            text="请选择客人查看基础资料",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            foreground=GRAY_COLOR,
        )
        self.basic_info_label.pack(pady=20)

    def _create_functions_section(self):
        """创建系统功能区域"""
        functions_frame = ttk.LabelFrame(self.left_frame, text="系统功能")
        functions_frame.pack(fill=tk.X, pady=(0, 10))

        button_frame = ttk.Frame(functions_frame)
        button_frame.pack(fill=tk.X, padx=10, pady=10)

        # 系统功能按钮
        ttk.Button(button_frame, text="签证配置", command=self._manage_visa_types).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="清单配置", command=self._customize_materials).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="假日管理", command=self._manage_holidays).pack(fill=tk.X, pady=2)

        # 数据管理下拉菜单
        self._create_data_management_menu(button_frame)

        ttk.Button(button_frame, text="刷新选中", command=self._refresh_guest_list).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="删除选中", command=self._delete_guest).pack(fill=tk.X, pady=2)

    def _create_search_section(self):
        """创建搜索检索区域"""
        search_frame = ttk.LabelFrame(self.left_frame, text="搜索检索")
        search_frame.pack(fill=tk.X, pady=(0, 0))

        search_content = ttk.Frame(search_frame)
        search_content.pack(fill=tk.X, padx=10, pady=3)

        # 搜索输入框
        self.search_var = tk.StringVar()
        self.search_entry = PlaceholderEntry(
            search_content,
            placeholder="搜索客人",
            textvariable=self.search_var,
            font=(FONT_FAMILY, FONT_SIZE_NORMAL)
        )
        self.search_entry.pack(fill=tk.X, pady=1)
        self.search_entry.bind("<KeyRelease>", self._on_search)

        # 送签状态筛选
        ttk.Label(search_content, text="送签状态:", font=(FONT_FAMILY, FONT_SIZE_SMALL)).pack(anchor=tk.W, pady=(5, 0))
        self.status_filter = ttk.Combobox(
            search_content,
            values=["全部状态"] + SEND_STATUS_OPTIONS,
            state="readonly",
            font=(FONT_FAMILY, FONT_SIZE_SMALL)
        )
        self.status_filter.set("全部状态")
        self.status_filter.pack(fill=tk.X, pady=1)
        self.status_filter.bind("<<ComboboxSelected>>", self._on_filter_change)

        # 签证类型筛选
        ttk.Label(search_content, text="签证类型:", font=(FONT_FAMILY, FONT_SIZE_SMALL)).pack(anchor=tk.W, pady=(5, 0))
        visa_types = list(self.visa_manager.get_visa_types().keys())
        self.visa_filter = ttk.Combobox(
            search_content,
            values=["全部类型"] + visa_types,
            state="readonly",
            font=(FONT_FAMILY, FONT_SIZE_SMALL)
        )
        self.visa_filter.set("全部类型")
        self.visa_filter.pack(fill=tk.X, pady=1)
        self.visa_filter.bind("<<ComboboxSelected>>", self._on_filter_change)

        # 清除筛选按钮
        ttk.Button(search_content, text="清除", command=self._clear_filters).pack(fill=tk.X, pady=(1, 0))

    def _create_data_management_menu(self, parent_frame):
        """创建数据管理弹窗按钮"""
        # 创建数据管理按钮框架
        data_mgmt_frame = ttk.Frame(parent_frame)
        data_mgmt_frame.pack(fill=tk.X, pady=2)

        # 数据管理按钮
        self.data_mgmt_button = ttk.Button(
            data_mgmt_frame,
            text="数据管理",
            command=self._show_data_management_dialog
        )
        self.data_mgmt_button.pack(fill=tk.X)

    def _show_data_management_dialog(self):
        """显示数据管理弹窗对话框"""
        # 计算居中位置
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width // 2) - 150
        y = (screen_height // 2) - 125

        # 创建弹窗时直接设置位置，避免在左上角显示
        dialog = tk.Toplevel(self.root)
        dialog.title("数据管理")
        dialog.geometry(f"300x250+{x}+{y}")
        dialog.resizable(False, False)
        dialog.withdraw()  # 先隐藏窗口

        # 设置窗口属性
        dialog.transient(self.root)
        dialog.grab_set()

        # 准备好内容后再显示窗口
        dialog.deiconify()  # 显示窗口
        dialog.focus_force()
        dialog.lift()

        # 创建主框架
        main_frame = ttk.Frame(dialog, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        title_label = ttk.Label(
            main_frame,
            text="数据管理",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL + 2, "bold")
        )
        title_label.pack(pady=(0, 20))

        # 数据管理按钮
        buttons_frame = ttk.Frame(main_frame)
        buttons_frame.pack(fill=tk.X, pady=10)

        # 数据统计按钮
        stats_btn = ttk.Button(
            buttons_frame,
            text="📊 数据统计",
            command=lambda: self._execute_dialog_action(dialog, self._show_statistics),
            width=25
        )
        stats_btn.pack(fill=tk.X, pady=5)

        # 导出数据按钮
        export_btn = ttk.Button(
            buttons_frame,
            text="📤 导出数据",
            command=lambda: self._execute_dialog_action(dialog, self._export_data),
            width=25
        )
        export_btn.pack(fill=tk.X, pady=5)

        # 导入数据按钮
        import_btn = ttk.Button(
            buttons_frame,
            text="📥 导入数据",
            command=lambda: self._execute_dialog_action(dialog, self._import_data),
            width=25
        )
        import_btn.pack(fill=tk.X, pady=5)

        # 关闭按钮
        close_btn = ttk.Button(
            buttons_frame,
            text="关闭",
            command=dialog.destroy,
            width=25
        )
        close_btn.pack(fill=tk.X, pady=(20, 0))

        # 绑定ESC键关闭
        dialog.bind("<Escape>", lambda e: dialog.destroy())

    def _execute_dialog_action(self, dialog, action):
        """执行弹窗中的操作并关闭弹窗"""
        dialog.destroy()
        action()

    def _create_middle_panel(self):
        """创建中间客人列表面板"""
        self.middle_frame = ttk.Frame(self.main_frame, width=MIDDLE_PANEL_WIDTH)
        self.middle_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=(0, 10))
        self.middle_frame.pack_propagate(False)

        # 客人列表表格
        table_frame = ttk.LabelFrame(self.middle_frame, text="客人列表")
        table_frame.pack(fill=tk.BOTH, expand=True)

        # 创建表格
        visa_types = list(self.visa_manager.get_visa_types().keys())
        self.tree = EditableTreeview(
            table_frame,
            visa_types=visa_types,
            columns=TABLE_COLUMNS,
            show="headings",
            height=32
        )

        # 设置表头
        for col_id in TABLE_COLUMNS:
            header_text = TABLE_HEADERS[col_id]
            self.tree.heading(col_id, text=header_text, anchor=tk.CENTER)
            self.tree.column(col_id, width=TABLE_COLUMN_WIDTHS[col_id], anchor=tk.CENTER)

        # 添加滚动条
        scrollbar_y = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar_y.set)

        # 布局表格和滚动条
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定事件
        self.tree.bind("<<TreeviewSelect>>", self._on_guest_select)
        self.tree.bind("<<CellEdited>>", self._on_cell_edited)

        # 创建编辑控件
        self._create_edit_widgets()

        # 绑定编辑相关事件 - 按照原始程序的方式
        self.tree.bind("<Button-1>", self._on_cell_click)
        self.tree.bind("<Double-1>", self._on_cell_double_click)  # 处理单元格编辑，会覆盖上面的绑定

    def _create_edit_widgets(self):
        """创建编辑控件"""
        # 签证类型选择器
        self.visa_type_combobox = ttk.Combobox(
            self.root,
            values=list(self.visa_manager.get_visa_types().keys()),
            state="readonly"
        )
        self.visa_type_combobox.bind("<<ComboboxSelected>>", self._on_visa_type_change)
        self.visa_type_combobox.bind("<FocusOut>", lambda e: self._hide_edit_widgets())

        # 状态选择器
        self.status_combobox = ttk.Combobox(
            self.root,
            values=["未送签", "已送签", "已出签", "已取消"],
            state="readonly"
        )
        self.status_combobox.bind("<<ComboboxSelected>>", self._on_status_change)
        self.status_combobox.bind("<FocusOut>", lambda e: self._hide_edit_widgets())

        # 日期输入框
        self.date_entry = ttk.Entry(self.root)
        self.date_entry.bind("<Return>", self._on_date_change)
        self.date_entry.bind("<FocusOut>", self._on_date_change)

        # 姓名编辑框（用于表格编辑）
        self.edit_name_entry = ttk.Entry(self.root)
        self.edit_name_entry.bind("<Return>", self._on_name_change)
        self.edit_name_entry.bind("<FocusOut>", self._on_name_change)

        # 销售编辑框（用于表格编辑）
        self.edit_sales_entry = ttk.Entry(self.root)
        self.edit_sales_entry.bind("<Return>", self._on_sales_change)
        self.edit_sales_entry.bind("<FocusOut>", self._on_sales_change)

        # 当前编辑的项目
        self.editing_item = None
        self.editing_column = None

        # 绑定全局点击事件
        try:
            self.root.bind("<Button-1>", self._on_global_click, add="+")
        except:
            pass

    def _on_cell_click(self, event):
        """处理表格单元格单击事件"""
        self._hide_edit_widgets()

    def _on_cell_double_click(self, event):
        """处理表格单元格双击事件"""
        item = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)

        if not item or not column:
            return

        column_name = self.tree.heading(column)["text"]

        selection = self.tree.selection()
        if not selection or item != selection[0]:
            return

        # 处理可编辑的列
        if column_name == "姓名":
            self._start_edit_cell(item, column, column_name)
        elif column_name == "销售":
            self._start_edit_cell(item, column, column_name)
        elif column_name == "签证类型":
            self._start_edit_cell(item, column, column_name)
        elif column_name == "签证状态":
            self._start_edit_cell(item, column, column_name)
        elif column_name == "送签日期":
            values = self.tree.item(item, "values")
            if len(values) > 4 and values[4] == "已送签":
                self._start_edit_cell(item, column, column_name)
        elif column_name == "资料":
            # 处理资料列的双击事件
            values = self.tree.item(item, "values")
            if values and len(values) > 0:
                username = values[0]
                self.guest_manager.open_user_materials_folder(username)

    def _on_tree_double_click(self, event):
        """处理表格双击事件 - 这个方法被第二个双击绑定覆盖了"""
        # 这个方法现在实际上不会被调用，因为被第二个双击绑定覆盖了
        pass

    def _start_edit_cell(self, item, column, column_name):
        """开始编辑单元格"""
        self._hide_edit_widgets()

        bbox = self.tree.bbox(item, column)
        if not bbox:
            return

        x, y, width, height = bbox
        values = self.tree.item(item, "values")

        adjusted_width = width - 10

        if column_name == "姓名":
            self.editing_item = item
            self.editing_column = "name"

            self.edit_name_entry.place(in_=self.tree, x=x, y=y, width=adjusted_width, height=height)
            self.edit_name_entry.delete(0, tk.END)
            self.edit_name_entry.insert(0, values[0])
            self.edit_name_entry.focus()
            self.edit_name_entry.select_range(0, tk.END)

        elif column_name == "销售":
            self.editing_item = item
            self.editing_column = "sales"

            self.edit_sales_entry.place(in_=self.tree, x=x, y=y, width=adjusted_width, height=height)
            self.edit_sales_entry.delete(0, tk.END)
            self.edit_sales_entry.insert(0, values[2])
            self.edit_sales_entry.focus()
            self.edit_sales_entry.select_range(0, tk.END)

        elif column_name == "签证类型":
            self.editing_item = item
            self.editing_column = "visa_type"

            self.visa_type_combobox.place(in_=self.tree, x=x, y=y, width=adjusted_width, height=height)
            self.visa_type_combobox.set(values[1])
            self.visa_type_combobox.focus()
            self.root.after(50, lambda: self.visa_type_combobox.event_generate('<Button-1>'))

        elif column_name == "签证状态":
            self.editing_item = item
            self.editing_column = "send_status"

            self.status_combobox.place(in_=self.tree, x=x, y=y, width=adjusted_width, height=height)
            self.status_combobox.set(values[4])
            self.status_combobox.focus()
            self.root.after(50, lambda: self.status_combobox.event_generate('<Button-1>'))

        elif column_name == "送签日期":
            self.editing_item = item
            self.editing_column = "send_date"

            self.date_entry.place(in_=self.tree, x=x, y=y, width=adjusted_width, height=height)
            self.date_entry.delete(0, tk.END)
            self.date_entry.insert(0, values[5])
            self.date_entry.focus()
            self.date_entry.select_range(0, tk.END)

    def _on_global_click(self, event):
        """全局点击事件"""
        try:
            if not getattr(self, 'editing_item', None):
                return
            target = event.widget
            keep_widgets = {
                getattr(self, 'status_combobox', None),
                getattr(self, 'visa_type_combobox', None),
                getattr(self, 'date_entry', None),
                getattr(self, 'edit_name_entry', None),
                getattr(self, 'edit_sales_entry', None),
                self.tree,
            }
            if target in keep_widgets:
                return
            self._hide_edit_widgets()
        except Exception:
            self._hide_edit_widgets()

    def _hide_edit_widgets(self):
        """隐藏所有编辑控件"""
        if hasattr(self, 'visa_type_combobox'):
            self.visa_type_combobox.place_forget()
        if hasattr(self, 'status_combobox'):
            self.status_combobox.place_forget()
        if hasattr(self, 'date_entry'):
            self.date_entry.place_forget()
        if hasattr(self, 'edit_name_entry'):
            self.edit_name_entry.place_forget()
        if hasattr(self, 'edit_sales_entry'):
            self.edit_sales_entry.place_forget()
        self.editing_item = None
        self.editing_column = None

    def _on_name_change(self, event=None):
        """姓名改变事件 - 包括资料文件夹重命名"""
        # 总是使用当前选中的项目
        selection = self.tree.selection()
        if not selection:
            self._hide_edit_widgets()
            return

        item = selection[0]
        values = list(self.tree.item(item, "values"))
        old_name = values[0]

        new_name = self.edit_name_entry.get().strip()

        # 验证新姓名
        if not new_name or new_name.strip() == "":
            CenteredMessageBox.showwarning("警告", "姓名不能为空！")
            self._hide_edit_widgets()
            return

        # 检查新姓名是否已存在（除了当前客人）
        all_guests = self.guest_manager.get_all_guests()
        if new_name in all_guests and new_name != old_name:
            CenteredMessageBox.showwarning("警告", f"姓名 '{new_name}' 已存在！")
            self._hide_edit_widgets()
            return

        # 如果姓名有变化，进行重命名操作
        if new_name != old_name:
            # 获取客人数据
            guest_info = self.guest_manager.get_guest(old_name)
            if guest_info:
                # 重命名资料文件夹
                import os
                import shutil
                from constants import MATERIALS_DIR

                old_folder = os.path.join(MATERIALS_DIR, old_name)
                new_folder = os.path.join(MATERIALS_DIR, new_name)

                try:
                    # 如果旧文件夹存在，重命名它
                    if os.path.exists(old_folder):
                        if os.path.exists(new_folder):
                            # 如果新文件夹已存在，询问用户是否合并
                            result = CenteredMessageBox.askyesno(
                                "文件夹已存在",
                                f"客人 '{new_name}' 的资料文件夹已存在。\n是否将 '{old_name}' 的资料合并到 '{new_name}'？"
                            )
                            if result:
                                # 合并文件夹内容
                                for filename in os.listdir(old_folder):
                                    src_file = os.path.join(old_folder, filename)
                                    dst_file = os.path.join(new_folder, filename)
                                    if os.path.exists(dst_file):
                                        # 如果文件已存在，添加序号
                                        base, ext = os.path.splitext(filename)
                                        counter = 1
                                        while os.path.exists(os.path.join(new_folder, f"{base}_{counter}{ext}")):
                                            counter += 1
                                        dst_file = os.path.join(new_folder, f"{base}_{counter}{ext}")
                                    shutil.move(src_file, dst_file)
                                shutil.rmtree(old_folder)
                            else:
                                shutil.rmtree(old_folder)  # 删除旧文件夹
                        else:
                            # 直接重命名文件夹
                            os.rename(old_folder, new_folder)

                    # 更新数据
                    self.guest_manager.data_manager.data[new_name] = guest_info
                    del self.guest_manager.data_manager.data[old_name]
                    self.guest_manager.data_manager.save_data()  # 立即保存

                    # 更新当前选中的客人名称
                    if self.current_guest_name == old_name:
                        self.current_guest_name = new_name

                    # 保存数据
                    self._save_data()

                    # 刷新界面
                    self._refresh_guest_list()

                    # 显示新的客人详情
                    self._show_guest_detail(new_name)

                    CenteredMessageBox.showinfo("成功", f"客人 '{old_name}' 已重命名为 '{new_name}'")

                except Exception as e:
                    CenteredMessageBox.showerror("错误", f"重命名失败：{str(e)}")

        self._hide_edit_widgets()

    def _on_sales_change(self, event=None):
        """销售改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if not selection:
                self._hide_edit_widgets()
                return

            item = selection[0]
            values = list(self.tree.item(item, "values"))
            name = values[0]
        else:
            values = list(self.tree.item(self.editing_item, "values"))
            name = values[0]

        new_sales = self.edit_sales_entry.get().strip()

        if name in self.guest_manager.data_manager.data:
            old_sales = self.guest_manager.data_manager.data[name].get("销售", "")

            if new_sales != old_sales:
                # 更新数据
                self.guest_manager.data_manager.data[name]["销售"] = new_sales
                self.guest_manager.data_manager.save_data()  # 立即保存

                # 更新界面
                values[2] = new_sales
                if self.editing_item:
                    self.tree.item(self.editing_item, values=values)
                else:
                    self.tree.item(item, values=values)

                # 保存数据
                self._save_data()

        self._hide_edit_widgets()

    def _on_visa_type_change(self, event=None):
        """签证类型改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if not selection:
                self._hide_edit_widgets()
                return

            item = selection[0]
            values = list(self.tree.item(item, "values"))
            name = values[0]

            new_visa_type = self.visa_type_combobox.get()

            if name in self.guest_manager.data_manager.data:
                old_visa_type = self.guest_manager.data_manager.data[name]["签证类型"]
                self.guest_manager.data_manager.data[name]["签证类型"] = new_visa_type

                if new_visa_type != old_visa_type:
                    new_materials = self.visa_manager.get_visa_materials(new_visa_type)
                    current_status = self.guest_manager.data_manager.data[name]["资料状态"]

                    new_status = {}
                    for material in new_materials:
                        if material.startswith('【') and material.endswith('】'):
                            continue
                        new_status[material] = current_status.get(material, False)

                    self.guest_manager.data_manager.data[name]["资料状态"] = new_status
                    self.guest_manager.data_manager.save_data()  # 立即保存

                    values[1] = new_visa_type
                    complete_count = sum(1 for v in current_status.values() if v)
                    total_count = len([v for v in current_status.keys() if not v.startswith('【') and not v.endswith('】')])
                    values[3] = f"{complete_count}/{total_count}"

                    self.tree.item(item, values=values)
                    self._save_data()
                    self._refresh_guest_list()

        self._hide_edit_widgets()

    def _on_status_change(self, event=None):
        """状态改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if not selection:
                self._hide_edit_widgets()
                return

            item = selection[0]
            values = list(self.tree.item(item, "values"))
            name = values[0]

            new_status = self.status_combobox.get()
            old_status = values[4]

            if new_status != old_status:
                values[4] = new_status
                self.tree.item(item, values=values)

                if name in self.guest_manager.data_manager.data:
                    self.guest_manager.data_manager.data[name]["送签状态"] = new_status
                    self.guest_manager.data_manager.mark_modified()
                    self._save_data()

                    if new_status == "已送签" and not values[5]:
                        from datetime import datetime
                        send_date = datetime.now().strftime("%Y-%m-%d")
                        values[5] = send_date
                        self.tree.item(item, values=values)
                        self.guest_manager.data_manager.data[name]["送签日期"] = send_date
                        self._save_data()

                        self._show_guest_detail(name)

                    self._refresh_guest_list()

        self._hide_edit_widgets()

    def _on_date_change(self, event=None):
        """日期改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if not selection:
                self._hide_edit_widgets()
                return

            item = selection[0]
            values = list(self.tree.item(item, "values"))
            name = values[0]

            new_date = self.date_entry.get().strip()

            # 验证日期格式
            is_valid, error_msg = validate_date_format(new_date)
            if not is_valid:
                CenteredMessageBox.showerror("错误", error_msg)
                self._hide_edit_widgets()
                return

            old_date = values[5]
            if new_date != old_date:
                values[5] = new_date
                self.tree.item(item, values=values)

                if name in self.guest_manager.data_manager.data:
                    self.guest_manager.data_manager.data[name]["送签日期"] = new_date
                    self.guest_manager.data_manager.mark_modified()
                    self._save_data()

                    self._show_guest_detail(name)

        self._hide_edit_widgets()

    def _create_right_panel(self):
        """创建右侧资料清单面板"""
        self.right_frame = ttk.Frame(self.main_frame, width=RIGHT_PANEL_WIDTH)
        self.right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=False)
        self.right_frame.pack_propagate(False)

        # 资料清单框架
        self.doc_frame = ttk.LabelFrame(self.right_frame, text="资料清单", height=635)
        self.doc_frame.pack(fill=tk.X, pady=(0, 0))
        self.doc_frame.pack_propagate(False)

        # 资料清单内容区域
        self.materials_content = ScrollableFrame(self.doc_frame)
        self.materials_content.pack(fill=tk.BOTH, expand=True, padx=0, pady=5)

        # 初始化右侧区域为空
        self.empty_label = ttk.Label(
            self.materials_content.get_scrollable_frame(),
            text="请选择客人查看资料清单",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            foreground=GRAY_COLOR,
        )
        self.empty_label.pack(expand=True)

        # 资料缺少标题和复制按钮
        title_frame = tk.Frame(self.right_frame, bg=PRIMARY_COLOR)
        title_frame.pack(fill=tk.X, padx=0, pady=(0, 0))

        title_label = tk.Label(
            title_frame,
            text="资料缺少",
            font=(FONT_FAMILY, FONT_SIZE_SMALL),
            bg=PRIMARY_COLOR,
            fg="white"
        )
        title_label.pack(side=tk.LEFT, padx=(0, 0))

        self.copy_btn = tk.Button(
            title_frame,
            text="复制",
            font=(FONT_FAMILY, FONT_SIZE_SMALL),
            bg=PRIMARY_COLOR,
            fg="white",
            relief="flat",
            bd=0,
            cursor="hand2",
            command=self._copy_current_materials
        )
        self.copy_btn.pack(side=tk.RIGHT, padx=(0, 0))

        # 资料缺少窗口
        self.missing_frame = ttk.Frame(self.right_frame, height=260, relief="solid", borderwidth=1)
        self.missing_frame.pack(fill=tk.X, pady=(0, 0))
        self.missing_frame.pack_propagate(False)

        # 资料缺少内容区域
        self.missing_content = ScrollableFrame(self.missing_frame)
        self.missing_content.pack(fill=tk.BOTH, expand=True, padx=0, pady=0)

        self.missing_label = ttk.Label(
            self.missing_content.get_scrollable_frame(),
            text="请选择客人查看缺少资料",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            foreground=GRAY_COLOR,
        )
        self.missing_label.pack(expand=True)

        # 初始化当前选中的客人名称
        self.current_guest_name = None

    # ===== 事件处理方法 =====

    def _add_guest(self):
        """添加新客人"""
        # 获取姓名（PlaceholderEntry的get方法会自动过滤占位符）
        name = self.name_entry.get().strip()

        if not name:
            CenteredMessageBox.showwarning("警告", "请输入客人姓名！")
            # 将焦点设置到姓名输入框
            self.name_entry.focus()
            return

        visa_type = self.visa_var.get()
        sales = self.sales_entry.get().strip()

        # 添加客人
        added_name = self.guest_manager.add_guest(name, visa_type, sales)

        # 如果姓名被修改（添加了序号），给出提示
        if added_name != name:
            CenteredMessageBox.showinfo("提示", f"姓名 '{name}' 已存在，已自动调整为 '{added_name}'")

        # 清空输入框
        self.name_entry.delete(0, tk.END)  # delete方法会自动显示占位符
        self.sales_entry.delete(0, tk.END)  # delete方法会自动显示占位符

        # 保存数据
        self._save_data()

        # 刷新界面
        self._refresh_interface()
        
        # 选中新添加的客人
        self._select_guest_by_name(added_name)

    def _select_guest_by_name(self, name):
        """根据姓名选择客人"""
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values and values[0] == name:
                self.tree.selection_set(item)
                self.tree.see(item)
                self._on_guest_select(item)
                break

    def _delete_guest(self):
        """删除选中的客人"""
        selection = self.tree.selection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择要删除的客人")
            return

        item = selection[0]
        name = self.tree.item(item, "values")[0]

        if CenteredMessageBox.askyesno("确认", f"确定要删除客人 '{name}' 吗？"):
            if self.guest_manager.delete_guest(name):
                self._refresh_guest_list()
                self._clear_right_panel()
                self._save_data()

    def _on_guest_select(self, event):
        """客人选择事件"""
        selection = self.tree.selection()
        if selection:
            item = selection[0]
            name = self.tree.item(item, "values")[0]
            self._show_guest_detail(name)

    def _on_tree_double_click(self, event):
        """处理表格双击事件"""
        column = self.tree.identify_column(event.x)
        item = self.tree.identify_row(event.y)

        if not item:
            return

        values = self.tree.item(item, "values")
        if not values:
            return

        # 如果双击资料列，打开资料文件夹
        if column == "#7":  # 资料列
            username = values[0]
            self.guest_manager.open_user_materials_folder(username)

    def _on_cell_edited(self, event):
        """处理单元格编辑完成事件"""
        try:
            item, column = event.data.split(',')
            values = list(self.tree.item(item, "values"))
            name = values[0]

            # 处理姓名列编辑（包含重命名逻辑）
            if column == "#1":  # 姓名列
                if ':' in event.data:
                    parts = event.data.split(':')
                    if len(parts) >= 3:
                        old_name = parts[1]
                        new_name = values[0]

                        # 验证新姓名
                        if not new_name or new_name.strip() == "":
                            CenteredMessageBox.showwarning("警告", "姓名不能为空！")
                            # 恢复原姓名
                            values[0] = old_name
                            self.tree.item(item, values=values)
                            return

                        # 检查新姓名是否已存在（除了当前客人）
                        all_guests = self.guest_manager.get_all_guests()
                        if new_name in all_guests and new_name != old_name:
                            CenteredMessageBox.showwarning("警告", f"姓名 '{new_name}' 已存在！")
                            # 恢复原姓名
                            values[0] = old_name
                            self.tree.item(item, values=values)
                            return

                        # 执行重命名操作
                        if new_name != old_name:
                            # 获取客人数据
                            guest_info = self.guest_manager.get_guest(old_name)
                            if guest_info:
                                # 删除旧记录
                                self.guest_manager.delete_guest(old_name)
                                # 添加新记录
                                self.guest_manager.data_manager.data[new_name] = guest_info
                                # 立即保存
                                self.guest_manager.data_manager.save_data()

                        # 更新当前选中的客人名称
                        if self.current_guest_name == old_name:
                            self.current_guest_name = new_name

                        name = new_name  # 更新name变量供后续使用

            # 处理签证类型列编辑
            elif column == "#2":  # 签证类型列
                new_visa_type = values[1]
                # 获取客人信息
                guest_info = self.guest_manager.get_guest(name)
                if guest_info:
                    # 更新签证类型
                    guest_info["签证类型"] = new_visa_type
                    # 重新初始化资料状态
                    materials = self.visa_manager.get_visa_materials(new_visa_type)
                    material_status = {}
                    for material in materials:
                        if material.startswith('【') and material.endswith('】'):
                            continue
                        material_status[material] = False
                    guest_info["资料状态"] = material_status

                    self.guest_manager.update_guest(name, guest_info)

            # 处理签证状态列编辑
            elif column == "#5":  # 签证状态列
                new_status = values[4]
                self.guest_manager.update_send_status(name, new_status)

            # 处理送签日期列编辑
            elif column == "#6":  # 送签日期列
                new_date = values[5]
                # 验证日期格式
                is_valid, error_msg = validate_date_format(new_date)
                if not is_valid:
                    CenteredMessageBox.showerror("错误", error_msg)
                    # 恢复原有值
                    guest_info = self.guest_manager.get_guest(name)
                    if guest_info:
                        values[5] = guest_info.get("送签日期", "")
                        self.tree.item(item, values=values)
                    return
                self.guest_manager.update_send_date(name, new_date)

            # 保存数据
            self._save_data()

            # 刷新界面（保持选中状态）
            self._refresh_guest_list()

            # 保持选中状态
            for tree_item in self.tree.get_children():
                item_values = self.tree.item(tree_item, "values")
                if item_values and item_values[0] == name:
                    self.tree.selection_set(tree_item)
                    self._show_guest_detail(name)
                    break

        except Exception as e:
            print(f"编辑单元格时出错：{e}")
            CenteredMessageBox.showerror("错误", f"编辑失败：{str(e)}")

    def _on_search(self, event):
        """搜索功能"""
        self._apply_filters()

    def _on_filter_change(self, event):
        """筛选条件改变事件"""
        self._apply_filters()

    def _clear_filters(self):
        """清除所有筛选条件"""
        self.search_var.set("")
        self.status_filter.set("全部状态")
        self.visa_filter.set("全部类型")
        self._refresh_guest_list()

    def _apply_filters(self):
        """应用筛选条件"""
        # 清空现有列表
        for item in self.tree.get_children():
            self.tree.delete(item)

        search_text = self.search_entry.get().strip()
        search_text = search_text.lower()
        status_filter = self.status_filter.get()
        visa_filter = self.visa_filter.get()

        guests = self.guest_manager.get_all_guests()

        # 分离已取消和其他状态的客人
        cancelled_guests = []
        other_guests = []

        for name, guest_info in guests.items():
            # 应用搜索条件
            if search_text and not (
                search_text in name.lower() or
                search_text in guest_info.get("销售", "").lower() or
                search_text in guest_info.get("签证类型", "").lower()
            ):
                continue

            # 应用筛选条件
            send_status = guest_info.get("送签状态") or "未送签"
            if status_filter != "全部状态" and send_status != status_filter:
                continue

            if visa_filter != "全部类型" and guest_info["签证类型"] != visa_filter:
                continue

            if send_status == "已取消":
                cancelled_guests.append((name, guest_info))
            else:
                other_guests.append((name, guest_info))

        # 按创建时间排序
        def safe_parse_datetime(date_str):
            try:
                return parse_datetime(date_str)
            except:
                return datetime.min

        other_guests.sort(
            key=lambda kv: safe_parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        cancelled_guests.sort(
            key=lambda kv: safe_parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )

        # 先添加其他客人，再添加已取消的客人
        for name, guest_info in other_guests + cancelled_guests:
            self._add_guest_to_tree(name, guest_info)

    def _add_guest_to_tree(self, name, guest_info):
        """将客人添加到表格中"""
        # 使用统一的计算方法（修复：排除【】括号内的内容）
        total_materials, completed_materials, all_complete = calculate_materials_completion(guest_info["资料状态"])
        status_text = "齐全" if all_complete else "未齐全"

        # 获取送签状态，确保有默认值
        send_status = guest_info.get("送签状态") or "未送签"

        # 根据送签状态确定标签和样式
        if send_status == "已取消":
            tag = "cancelled"
            if not self.tree.tag_has(tag):
                self.tree.tag_configure("cancelled", background=CANCELLED_COLOR, foreground="#808080")
        elif send_status == "已出签":
            tag = "issued"
            if not self.tree.tag_has(tag):
                self.tree.tag_configure("issued", background=DANGER_COLOR)
        elif send_status == "已送签" and guest_info.get("送签日期"):
            # 获取个人的工作日数量设置，默认为5天
            workdays_threshold = guest_info.get("工作日数量", 5)
            if self.holiday_manager.is_nth_workday_reached(guest_info["送签日期"], workdays_threshold):
                # 已送签且过了设定的工作日，高亮显示红色背景
                tag = "fifth_workday"
                if not self.tree.tag_has(tag):
                    self.tree.tag_configure("fifth_workday", background=FIFTH_WORKDAY_COLOR)
            else:
                tag = "complete" if all_complete else "incomplete"
                if not self.tree.tag_has("complete"):
                    self.tree.tag_configure("complete", background=SUCCESS_COLOR)
                if not self.tree.tag_has("incomplete"):
                    self.tree.tag_configure("incomplete", background=WARNING_COLOR)
        else:
            tag = "complete" if all_complete else "incomplete"
            if not self.tree.tag_has("complete"):
                self.tree.tag_configure("complete", background=SUCCESS_COLOR)
            if not self.tree.tag_has("incomplete"):
                self.tree.tag_configure("incomplete", background=WARNING_COLOR)

        # 送签日期显示规则
        display_send = ""
        if send_status == "已出签":
            display_send = "已出签"
        elif send_status == "已取消":
            display_send = "已取消"
        elif send_status == "已送签":
            display_send = guest_info["送签日期"] or ""

        # 资料列显示打开资料文字
        materials_icon = "打开资料"

        self.tree.insert(
            "",
            tk.END,
            values=(
                name,
                guest_info["签证类型"],
                guest_info["销售"],
                status_text,
                send_status,  # 使用处理过的送签状态
                display_send,
                materials_icon,
            ),
            tags=(tag,),
        )

    def _show_guest_detail(self, name):
        """显示客人详情"""
        # 清空材料内容区域
        for widget in self.materials_content.get_scrollable_frame().winfo_children():
            widget.destroy()

        guest_info = self.guest_manager.get_guest(name)
        if not guest_info:
            self.empty_label = ttk.Label(
                self.materials_content.get_scrollable_frame(),
                text="客人信息不存在",
                font=(FONT_FAMILY, FONT_SIZE_NORMAL)
            ).pack(expand=True)
            self._clear_missing_materials()
            self._clear_basic_info()
            return

        self.current_guest_name = name
        self._update_basic_info(name)

        # 显示资料清单
        self._display_materials(guest_info)

        # 显示缺少资料
        self._show_missing_materials(name)

        # 更新状态栏
        self._update_status_bar()

    def _display_materials(self, guest_info):
        """显示资料清单"""
        scrollable_frame = self.materials_content.get_scrollable_frame()

        # 获取签证类型的默认材料清单
        visa_type = guest_info['签证类型']
        default_materials = self.visa_manager.get_visa_materials(visa_type)

        # 获取客人的资料状态
        guest_materials_status = guest_info["资料状态"]

        # 合并显示：先显示默认清单，再显示客人的自定义材料
        all_materials = default_materials.copy()

        # 添加客人的自定义材料（不在默认清单中的）
        for material in guest_materials_status.keys():
            if material not in default_materials and not (material.startswith('【') and material.endswith('】')):
                all_materials.append(material)

        for material in all_materials:
            # 检查是否是【】括号内的内容
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容显示为普通文本
                label = ttk.Label(
                    scrollable_frame,
                    text=material,
                    anchor="w",
                    font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                    foreground=GRAY_COLOR,
                    background=BG_COLOR
                )
                label.pack(fill="x", anchor=tk.W, padx=10, pady=3)
            else:
                # 普通资料项显示为复选框，状态从客人资料状态中获取
                material_status = guest_materials_status.get(material, False)
                var = tk.BooleanVar(value=material_status)

                def on_check_changed(mat=material, v=var):
                    self.guest_manager.update_material_status(self.current_guest_name, mat, v.get())
                    self._show_missing_materials(self.current_guest_name)
                    self._update_status_bar()

                cb = tk.Checkbutton(
                    scrollable_frame,
                    text=material,
                    variable=var,
                    anchor="w",
                    font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                    command=on_check_changed,
                    bg=BG_COLOR,
                    selectcolor=BG_COLOR,
                    activebackground=BG_COLOR,
                    relief="flat"
                )
                cb.pack(fill="x", anchor=tk.W, padx=10, pady=3)

    def _show_missing_materials(self, name):
        """显示缺少的资料"""
        # 清空缺少资料显示
        for widget in self.missing_content.get_scrollable_frame().winfo_children():
            widget.destroy()

        missing_materials = self.guest_manager.get_missing_materials(name)

        if not missing_materials:
            label = ttk.Label(
                self.missing_content.get_scrollable_frame(),
                text="✓ 所有资料已齐全",
                font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                foreground="green",
            )
            label.pack(expand=True)
            return

        scrollable_frame = self.missing_content.get_scrollable_frame()

        for i, material in enumerate(missing_materials, 1):
            label = ttk.Label(
                scrollable_frame,
                text=f"{i}. {material}",
                anchor="w",
                justify="left",
                font=(FONT_FAMILY, FONT_SIZE_SMALL),
                foreground="red",
                wraplength=400
            )
            label.pack(fill="x", anchor=tk.W, padx=10, pady=2)

    def _update_basic_info(self, name):
        """更新左侧基础资料区域"""
        for w in self.basic_info_content.winfo_children():
            w.destroy()

        guest_info = self.guest_manager.get_guest(name)
        if not guest_info:
            self.basic_info_label = ttk.Label(
                self.basic_info_content,
                text="请选择客人查看基础资料",
                font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                foreground=GRAY_COLOR,
            )
            self.basic_info_label.pack(pady=20)
            return

        # 创建时间仅显示到"年月日"
        created_full = guest_info.get("创建时间", "") or ""
        created_date = created_full.split(" ")[0] if created_full else ""
        rows = [
            ("姓名", name),
            ("签证类型", guest_info.get("签证类型", "")),
            ("销售", guest_info.get("销售", "")),
            ("创建时间", created_date),
        ]

        for label, value in rows:
            row = ttk.Frame(self.basic_info_content)
            row.pack(fill=tk.X, pady=2)
            ttk.Label(row, text=f"{label}：", width=8, anchor=tk.W, font=(FONT_FAMILY, FONT_SIZE_SMALL)).pack(side=tk.LEFT)
            ttk.Label(row, text=(value or "-"), anchor=tk.W, font=(FONT_FAMILY, FONT_SIZE_SMALL)).pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _clear_basic_info(self):
        """清空左侧基础资料区域"""
        for w in self.basic_info_content.winfo_children():
            w.destroy()
        self.basic_info_label = ttk.Label(
            self.basic_info_content,
            text="请选择客人查看基础资料",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            foreground=GRAY_COLOR,
        )
        self.basic_info_label.pack(pady=20)

    def _clear_right_panel(self):
        """清空右侧面板显示"""
        for widget in self.materials_content.get_scrollable_frame().winfo_children():
            widget.destroy()
        self.empty_label = ttk.Label(
            self.materials_content.get_scrollable_frame(),
            text="请选择客人查看资料清单",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            foreground=GRAY_COLOR,
        )
        self.empty_label.pack(expand=True)
        self.current_guest_name = None
        self._clear_basic_info()

    def _clear_missing_materials(self):
        """清空资料缺少显示"""
        for widget in self.missing_content.get_scrollable_frame().winfo_children():
            widget.destroy()
        self.missing_label = ttk.Label(
            self.missing_content.get_scrollable_frame(),
            text="请选择客人查看缺少资料",
            font=(FONT_FAMILY, FONT_SIZE_NORMAL),
            foreground=GRAY_COLOR,
        )
        self.missing_label.pack(expand=True)

    def _copy_current_materials(self):
        """复制当前选中客人的缺失资料清单"""
        if not self.current_guest_name:
            CenteredMessageBox.showwarning("提示", "请先选择一个客人")
            return
        self.guest_manager.copy_missing_materials(self.current_guest_name)

    # ===== 系统功能方法 =====

    def _manage_visa_types(self):
        """管理签证类型"""
        dialog = VisaTypeManagerDialog(self.root, self.visa_manager, self.data_manager)
        self.root.wait_window(dialog.dialog)

        if dialog.result:
            # 重新加载数据
            self.data_manager.visa_types = self.visa_manager.get_visa_types()

            # 立即更新所有签证类型相关的下拉框
            self._update_all_visa_type_comboboxes()

            # 刷新界面显示
            self._refresh_guest_list()
            self._update_status_bar()

            # 如果当前有选中的客人，刷新右侧资料清单显示
            if self.current_guest_name:
                guest_info = self.guest_manager.get_guest(self.current_guest_name)
                if guest_info:
                    self._display_materials(guest_info)

    def _manage_holidays(self):
        """管理假日"""
        dialog = HolidayManagerDialog(self.root, self.holiday_manager)
        self.root.wait_window(dialog.dialog)

    def _customize_materials(self):
        """定制资料清单"""
        if not self.current_guest_name:
            CenteredMessageBox.showwarning("警告", "请先选择客人")
            return

        dialog = CustomizeMaterialsDialog(self.root, self.guest_manager, self.current_guest_name)
        self.root.wait_window(dialog.dialog)

        if dialog.result:
            # 重新显示选中客人的资料清单（而不是整个界面）
            self._show_guest_detail(self.current_guest_name)
            self._refresh_guest_list()  # 只刷新客人列表

    def _show_statistics(self):
        """显示数据统计"""
        stats = self.data_manager.get_statistics()
        if not stats:
            CenteredMessageBox.showinfo("统计信息", "暂无数据")
            return

        # 获取主窗口位置
        root_x = self.root.winfo_x()
        root_y = self.root.winfo_y()
        root_width = self.root.winfo_width()
        root_height = self.root.winfo_height()

        # 计算弹窗位置（居中）
        dialog_width = 360
        dialog_height = 460
        x = root_x + (root_width - dialog_width) // 2
        y = root_y + (root_height - dialog_height) // 2

        # 创建自定义统计弹窗
        dialog = tk.Toplevel(self.root)
        dialog.title("数据统计")
        dialog.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        # 设置样式
        style = ttk.Style()
        style.configure("Stats.TFrame", background="#f0f0f0")
        style.configure("Stats.TLabel", background="#f0f0f0", font=("Microsoft YaHei", 10))
        style.configure("Title.TLabel", background="#f0f0f0", font=("Microsoft YaHei", 12, "bold"))
        style.configure("Stats.TButton", font=("Microsoft YaHei", 9))

        # 主框架
        main_frame = ttk.Frame(dialog, style="Stats.TFrame")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)


        # 创建滚动文本框显��统计信息
        text_frame = ttk.Frame(main_frame)
        text_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 0))

        # 添加滚动条
        scrollbar = ttk.Scrollbar(text_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 统计信息文本
        stats_text_widget = tk.Text(
            text_frame,
            wrap=tk.WORD,
            yscrollcommand=scrollbar.set,
            font=("Microsoft YaHei", 10),
            bg="white",
            relief=tk.FLAT,
            bd=1
        )
        stats_text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=stats_text_widget.yview)

        # 格式化统计信息
        total_count = stats['total_count']
        complete_count = stats['complete_count']
        incomplete_count = stats['incomplete_count']
        sent_count = stats['sent_count']
        issued_count = stats['issued_count']
        cancelled_count = stats['cancelled_count']
        unsent_count = stats['unsent_count']
        visa_stats = stats['visa_stats']

        stats_text = "════════════════════════════════\n"
        stats_text += "         总体统计\n"
        stats_text += "════════════════════════════════\n\n"
        stats_text += f"总客人数：{total_count} 人\n\n"

        stats_text += "资料完成情况\n"
        stats_text += f"资料齐全：{complete_count} 人 ({complete_count/total_count*100:.1f}%)\n"
        stats_text += f"资料未齐全：{incomplete_count} 人 ({incomplete_count/total_count*100:.1f}%)\n\n"

        stats_text += "签证办理状态\n"
        stats_text += f"已送签：{sent_count} 人 ({sent_count/total_count*100:.1f}%)\n"
        stats_text += f"已出签：{issued_count} 人 ({issued_count/total_count*100:.1f}%)\n"
        stats_text += f"已取消：{cancelled_count} 人 ({cancelled_count/total_count*100:.1f}%)\n"
        stats_text += f"未送签：{unsent_count} 人 ({unsent_count/total_count*100:.1f}%)\n\n"

        stats_text += "════════════════════════════════\n"
        stats_text += "         签证类型统计\n"
        stats_text += "════════════════════════════════\n\n"

        for visa_type, count in visa_stats.items():
            stats_text += f"📄 {visa_type}：{count} 人\n"

        # 插入统计信息
        stats_text_widget.insert(1.0, stats_text)

        # 配置文本标签实现居中
        stats_text_widget.tag_config("center", justify="center")
        stats_text_widget.tag_add("center", "1.0", "end")

        stats_text_widget.config(state=tk.DISABLED)

        # 关闭按钮
        close_button = ttk.Button(
            main_frame,
            text="关闭",
            command=dialog.destroy,
            style="Stats.TButton"
        )
        close_button.pack()

        # 绑定ESC键关闭
        dialog.bind('<Escape>', lambda e: dialog.destroy())

        # 设置焦点到弹窗
        dialog.focus_set()

    def _export_data(self):
        """导出数据"""
        guests = self.guest_manager.get_all_guests()
        if not guests:
            CenteredMessageBox.showwarning("警告", "没有数据可导出")
            return

        file_path = filedialog.asksaveasfilename(
            title="导出数据",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if not file_path:
            return

        success, message = self.guest_manager.export_data_to_excel(file_path)
        if success:
            CenteredMessageBox.showinfo("成功", message)
        else:
            CenteredMessageBox.showerror("错误", message)

    def _import_data(self):
        """导入数据"""
        file_path = filedialog.askopenfilename(
            title="导入数据",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if not file_path:
            return

        success, message = self.guest_manager.import_data_from_excel(file_path)
        if success:
            CenteredMessageBox.showinfo("导入完成", message)
            self._refresh_interface()
        else:
            CenteredMessageBox.showerror("错误", message)

    def _refresh_guest_list(self):
        """刷新客人列表"""
        self._apply_filters()

    def _refresh_interface(self):
        """刷新整个界面"""
        self._refresh_guest_list()
        self._update_status_bar()

        # 使用统一的签证类型下拉框更新方法
        self._update_all_visa_type_comboboxes()

    def _update_all_visa_type_comboboxes(self):
        """更新所有的签证类型下拉框"""
        visa_types = list(self.visa_manager.get_visa_types().keys())

        # 更新添加新人区域的下拉框
        if hasattr(self, 'visa_combobox'):
            self.visa_combobox.config(values=visa_types)
            if visa_types:
                self.visa_combobox.current(0)

        # 更新搜索筛选下拉框
        if hasattr(self, 'visa_filter'):
            self.visa_filter.config(values=["全部类型"] + visa_types)

        # 更新表格编辑下拉框
        if hasattr(self, 'visa_type_combobox'):
            self.visa_type_combobox.config(values=visa_types)

        # 更新tree组件的签证类型列表
        if hasattr(self, 'tree'):
            self.tree.update_visa_types(visa_types)

    def _update_status_bar(self):
        """更新状态栏"""
        stats = self.data_manager.get_statistics()
        if stats:
            total = stats.get('total_count', 0)
            complete = stats.get('complete_count', 0)
            self.status_bar.set_stats(f"总客户: {total} | 资料齐全: {complete}")

        status_text = "就绪" if not self.data_manager.is_modified() else "已修改"
        self.status_bar.set_status(status_text)

    def _save_data(self):
        """保存数据"""
        self.data_manager.save_data()

    def _on_closing(self):
        """窗口关闭事件"""
        try:
            if self.data_manager.is_modified():
                # 直接保存数据，不提示用户
                self._save_data()
        except Exception as e:
            print(f"保存数据时出错：{e}")
        finally:
            self.root.destroy()


def main():
    """主函数"""
    # 隐藏控制台窗口
    hide_console()

    # 创建主窗口
    root = tk.Tk()
    app = VisaMaterialTracker(root)
    root.mainloop()


if __name__ == "__main__":
    main()