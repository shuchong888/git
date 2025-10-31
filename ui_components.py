"""
UI组件模块
包含自定义的UI组件类
"""

import tkinter as tk
from tkinter import ttk
from constants import (
    FONT_FAMILY, FONT_SIZE_NORMAL, SURFACE_COLOR, TEXT_COLOR,
    PRIMARY_COLOR, PRIMARY_HOVER, PRIMARY_PRESSED, DISABLED_COLOR
)


class CustomListbox(tk.Listbox):
    """自定义Listbox控件，防止失去选择状态"""

    def __init__(self, master=None, **kwargs):
        self.current_selection = None  # 存储当前选择
        self.prevent_clear = False  # 防止清除选择标志
        self._last_valid_selection = None  # 存储最后一个有效选择
        super().__init__(master, **kwargs)
        # 绑定选择改变事件
        self.bind("<<ListboxSelect>>", self.on_selection_change)

    def on_selection_change(self, event):
        """选择改变事件"""
        selection = self.curselection()
        if selection:
            self.current_selection = selection[0]
            self._last_valid_selection = selection[0]

    def curselection(self):
        """获取当前选择，如果没有选择则返回之前的选择"""
        selection = super().curselection()
        if not selection and self._last_valid_selection is not None and not self.prevent_clear:
            # 如果没有选择，但之前有选择，则恢复之前的选择
            self.prevent_clear = True  # 防止递归调用
            try:
                self.selection_set(self._last_valid_selection)
                self.see(self._last_valid_selection)
                selection = (self._last_valid_selection,)
            except Exception:
                pass
            finally:
                self.prevent_clear = False
        return selection

    def selection_clear(self, first, last=None):
        """重写清除选择方法，防止完全清除选择"""
        if self.prevent_clear:
            return

        if last is None:
            last = first

        # 记录当前选择状态
        current_selection = super().curselection()
        if current_selection:
            self._last_valid_selection = current_selection[0]

        # 如果要清除所有选择，则保留当前选择
        if first == 0 and last == tk.END and self._last_valid_selection is not None:
            # 延迟恢复选择，避免立即清除
            self.after(1, self._restore_selection)
            return
        else:
            super().selection_clear(first, last)

    def _restore_selection(self):
        """恢复选择状态"""
        if self._last_valid_selection is not None:
            try:
                self.selection_set(self._last_valid_selection)
                self.see(self._last_valid_selection)
            except Exception:
                pass

    def activate(self, index):
        """重写激活方法，确保激活项被选中"""
        super().activate(index)
        if not self.prevent_clear:
            self.selection_set(index)
            self.current_selection = index
            self._last_valid_selection = index

    def force_selection(self, index):
        """强制选择指定项"""
        try:
            self.selection_clear(0, tk.END)
            self.selection_set(index)
            self.see(index)
            self.current_selection = index
            self._last_valid_selection = index
        except Exception:
            pass


class CustomText(tk.Text):
    """自定义Text控件，防止编辑操作影响其他组件选择状态"""

    def __init__(self, master=None, **kwargs):
        self.visa_listbox = kwargs.pop("visa_listbox", None)
        self.current_visa_label = kwargs.pop("current_visa_label", None)
        self.current_visa_type = None  # 存储当前签证类型
        self._ignore_focus_events = False  # 忽略焦点事件的标志
        super().__init__(master, **kwargs)

        # 绑定各种可能影响选择状态的事件
        self.bind("<FocusOut>", self.on_focus_out)
        self.bind("<Button-1>", self.on_click)
        self.bind("<Double-Button-1>", self.on_double_click)
        self.bind("<B1-Motion>", self.on_drag)
        self.bind("<ButtonRelease-1>", self.on_button_release)
        self.bind("<Key>", self.on_key_press)

    def set_current_visa_type(self, visa_type):
        """设置当前签证类型"""
        self.current_visa_type = visa_type

    def on_click(self, event):
        """处理单击事件"""
        self._ignore_focus_events = True
        self.after(50, self.restore_listbox_selection)
        return None  # 不阻止默认行为

    def on_double_click(self, event):
        """处理双击事件"""
        self._ignore_focus_events = True
        self.after(50, self.restore_listbox_selection)
        return None  # 不阻止默认行为

    def on_drag(self, event):
        """处理拖拽事件"""
        self._ignore_focus_events = True
        self.after(50, self.restore_listbox_selection)
        return None  # 不阻止默认行为

    def on_button_release(self, event):
        """处理鼠标释放事件"""
        self._ignore_focus_events = True
        self.after(100, self.restore_listbox_selection)
        return None  # 不阻止默认行为

    def on_key_press(self, event):
        """处理按键事件"""
        self._ignore_focus_events = True
        self.after(50, self.restore_listbox_selection)
        return None  # 不阻止默认行为

    def on_focus_out(self, event):
        """处理失去焦点事件，确保Listbox保持选择状态"""
        if not self._ignore_focus_events and self.visa_listbox:
            self.after(10, self.restore_listbox_selection)

    def restore_listbox_selection(self):
        """恢复Listbox的选择状态"""
        self._ignore_focus_events = False  # 重置标志

        if not self.visa_listbox:
            return

        try:
            # 检查是否有选中的签证类型
            selection = self.visa_listbox.curselection()
            if not selection and self.current_visa_type:
                # 如果没有选中的签证类型，但有当前签证类型，则选中该签证类型
                for i in range(self.visa_listbox.size()):
                    if self.visa_listbox.get(i) == self.current_visa_type:
                        self.visa_listbox.selection_set(i)
                        self.visa_listbox.see(i)
                        return
            elif selection:
                # 如果有选择，确保选择状态保持
                self.visa_listbox.selection_set(selection[0])
                self.visa_listbox.see(selection[0])
        except Exception:
            # 如果出现异常，尝试从标签获取当前签证类型
            self.ensure_selection_from_label()

    def ensure_selection_from_label(self):
        """从标签确保签证类型列表保持选择状态"""
        if not self.visa_listbox or not self.current_visa_label:
            return

        try:
            current_text = self.current_visa_label.cget("text")
            if current_text.startswith("当前编辑："):
                visa_type = current_text[6:]  # 去掉"当前编辑："前缀
                self.current_visa_type = visa_type
                # 查找该签证类型在列表中的位置
                for i in range(self.visa_listbox.size()):
                    if self.visa_listbox.get(i) == visa_type:
                        # 选中该签证类型
                        self.visa_listbox.selection_set(i)
                        self.visa_listbox.see(i)
                        return
        except Exception:
            pass

    def ensure_selection(self):
        """确保签证类型列表保持选择状态"""
        if not self.visa_listbox:
            return

        try:
            # 如果有当前签证类型，确保它在列表中被选中
            if self.current_visa_type:
                selection = self.visa_listbox.curselection()
                if not selection:
                    for i in range(self.visa_listbox.size()):
                        if self.visa_listbox.get(i) == self.current_visa_type:
                            self.visa_listbox.selection_set(i)
                            self.visa_listbox.see(i)
                            return

            # 如果没有当前签证类型，尝试从当前编辑的签证类型标签中获取
            self.ensure_selection_from_label()
        except Exception:
            pass


class StatusBar(ttk.Frame):
    """状态栏组件"""

    def __init__(self, parent):
        super().__init__(parent, relief=tk.SUNKEN, borderwidth=1)

        self.status_label = ttk.Label(self, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2, pady=2)

        self.stats_label = ttk.Label(self, text="", relief=tk.SUNKEN, anchor=tk.E)
        self.stats_label.pack(side=tk.RIGHT, fill=tk.X, padx=2, pady=2)

    def set_status(self, text):
        """设置状态文本"""
        self.status_label.config(text=text)

    def set_stats(self, text):
        """设置统计文本"""
        self.stats_label.config(text=text)


class ScrollableFrame(ttk.Frame):
    """可滚动的框架组件"""

    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)

        # 创建画布和滚动条
        from constants import BG_COLOR
        self.canvas = tk.Canvas(self, bg=BG_COLOR, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas, bg=BG_COLOR)

        # 配置滚动
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        # 创建窗口ID
        self.window_id = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")

        # 布局
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        # 绑定事件
        self.scrollable_frame.bind("<Configure>", self.on_frame_configure)
        self.canvas.bind("<Configure>", self.on_canvas_configure)

    def on_frame_configure(self, event):
        """框架配置改变事件"""
        try:
            if self.canvas.winfo_exists():
                bbox = self.canvas.bbox("all")
                if bbox:
                    self.canvas.configure(scrollregion=bbox)
        except Exception:
            pass

    def on_canvas_configure(self, event):
        """画布配置改变事件"""
        try:
            if self.canvas.winfo_exists():
                self.canvas.itemconfig(self.window_id, width=event.width)
        except Exception:
            pass

    def get_scrollable_frame(self):
        """获取可滚动框架"""
        return self.scrollable_frame


class PlaceholderEntry(ttk.Entry):
    """带占位符的输入框"""

    def __init__(self, parent, placeholder="", *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.placeholder = placeholder

        # 绑定事件
        self.bind("<FocusIn>", self.on_focus_in)
        self.bind("<FocusOut>", self.on_focus_out)

        # 初始化占位符
        self.show_placeholder()

    def show_placeholder(self):
        """显示占位符"""
        current_value = super().get()
        if not current_value or current_value == self.placeholder:
            super().delete(0, tk.END)  # 清空现有内容
            super().insert(0, self.placeholder)
            self.configure(foreground="#999999")

    def hide_placeholder(self):
        """隐藏占位符"""
        current_value = super().get()
        if current_value == self.placeholder:
            super().delete(0, tk.END)
            self.configure(foreground="black")

    def on_focus_in(self, event):
        """获得焦点事件"""
        self.hide_placeholder()

    def on_focus_out(self, event):
        """失去焦点事件"""
        current_value = super().get()
        if not current_value or current_value.strip() == "":
            self.show_placeholder()

    def get(self, *args, **kwargs):
        """重写get方法，过滤占位符"""
        value = super().get(*args, **kwargs)
        # 确保过滤掉占位符，并处理各种边界情况
        if not value or value == self.placeholder or value.strip() == self.placeholder:
            return ""
        return value

    def delete(self, first, last=None):
        """重写delete方法，处理占位符"""
        current_value = super().get()
        super().delete(first, last)
        # 如果删除后内容为空，显示占位符
        if not super().get() or super().get() == "":
            self.show_placeholder()

    def insert(self, index, string):
        """重写insert方法，处理占位符"""
        # 如果当前显示的是占位符，先清除
        current_value = super().get()
        if current_value == self.placeholder:
            super().delete(0, tk.END)
            self.configure(foreground="black")
        super().insert(index, string)


class EditableTreeview(ttk.Treeview):
    """可编辑的表格组件 - 编辑功能已移至主程序"""

    def __init__(self, parent, visa_types=None, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        # 存储签证类型，用于更新下拉框选项
        self.visa_types = visa_types or []

    def update_visa_types(self, visa_types):
        """更新签证类型列表"""
        self.visa_types = visa_types