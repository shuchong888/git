"""
假日管理模块
提供工作日计算、假日管理等功能
"""

import json
import os
from datetime import datetime, timedelta
import calendar
import tkinter as tk
from tkinter import ttk
from utils import get_app_path, CenteredMessageBox


class HolidayManager:
    """假日管理器"""

    def __init__(self):
        self.holidays_file = os.path.join(get_app_path(), "holidays.json")
        self.workdays_file = os.path.join(get_app_path(), "workdays.json")

        # 加载数据
        self.holidays = self._load_holidays()
        self.workdays = self._load_workdays()

        # 确保数据文件存在
        self._ensure_files_exist()

    def _ensure_files_exist(self):
        """确保假日数据文件存在"""
        try:
            # 创建假日文件
            if not os.path.exists(self.holidays_file):
                with open(self.holidays_file, "w", encoding="utf-8") as f:
                    json.dump([], f, ensure_ascii=False, indent=2)
                print(f"已创建假日数据文件：{self.holidays_file}")

            # 创建调休工作日文件
            if not os.path.exists(self.workdays_file):
                with open(self.workdays_file, "w", encoding="utf-8") as f:
                    json.dump([], f, ensure_ascii=False, indent=2)
                print(f"已创建调休工作日数据文件：{self.workdays_file}")
        except Exception as e:
            print(f"创建假日数据文件失败：{e}")

    def _load_holidays(self):
        """从文件加载假日数据"""
        try:
            if os.path.exists(self.holidays_file):
                with open(self.holidays_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            return []
        except Exception as e:
            print(f"加载假日数据失败: {e}")
            return []

    def _load_workdays(self):
        """从文件加载调休工作日数据"""
        try:
            if os.path.exists(self.workdays_file):
                with open(self.workdays_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            return []
        except Exception as e:
            print(f"加载调休工作日数据失败: {e}")
            return []

    def save_holidays(self):
        """保存假日数据到文件"""
        try:
            with open(self.holidays_file, "w", encoding="utf-8") as f:
                json.dump(self.holidays, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"保存假日数据失败: {e}")
            return False

    def save_workdays(self):
        """保存调休工作日数据到文件"""
        try:
            with open(self.workdays_file, "w", encoding="utf-8") as f:
                json.dump(self.workdays, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"保存调休工作日数据失败: {e}")
            return False

    def is_workday(self, date_str):
        """判断指定日期是否为工作日（排除周六日和假期，但包括调休工作日）"""
        try:
            # 解析日期字符串
            date_obj = datetime.strptime(date_str, "%Y-%m-%d").date()

            # 检查是否为调休工作日
            if date_str in self.workdays:
                return True

            # 检查是否为周六日
            if date_obj.weekday() >= 5:  # 5=周六, 6=周日
                return False

            # 检查是否为假期
            if date_str in self.holidays:
                return False

            return True
        except Exception as e:
            print(f"判断工作日失败: {e}")
            return False

    def get_nth_workday(self, start_date_str, n):
        """获取从指定日期开始的第n个工作日"""
        try:
            # 解析开始日期
            start_date = datetime.strptime(start_date_str, "%Y-%m-%d").date()

            # 计算第n个工作日
            workday_count = 0
            current_date = start_date + timedelta(days=1)  # 从送签日的后一天开始计算

            while workday_count < n:
                current_date_str = current_date.strftime("%Y-%m-%d")
                if self.is_workday(current_date_str):
                    workday_count += 1
                    if workday_count == n:
                        return current_date_str
                current_date += timedelta(days=1)

            return None
        except Exception as e:
            print(f"计算第{n}个工作日失败: {e}")
            return None

    def is_nth_workday_reached(self, send_date_str, workdays=5):
        """判断从送签日期开始是否已经过了指定的工作日数量"""
        try:
            # 获取送签日期后第n个工作日的日期
            nth_workday = self.get_nth_workday(send_date_str, workdays)
            if not nth_workday:
                return False

            # 获取当前日期
            today = datetime.now().date()
            nth_workday_date = datetime.strptime(nth_workday, "%Y-%m-%d").date()

            # 如果当前日期大于或等于第n个工作日，返回True
            return today >= nth_workday_date
        except Exception as e:
            print(f"判断第{workdays}个工作日是否到达失败: {e}")
            return False

    def is_fifth_workday_reached(self, send_date_str):
        """判断从送签日期开始是否已经过了5个工作日（保留原方法以保持兼容性）"""
        return self.is_nth_workday_reached(send_date_str, 5)

    def add_holiday(self, date_str):
        """添加假期"""
        if date_str not in self.holidays:
            self.holidays.append(date_str)
            # 如果该日期也是调休工作日，先移除
            if date_str in self.workdays:
                self.workdays.remove(date_str)
                self.save_workdays()
            return self.save_holidays()
        return True

    def remove_holiday(self, date_str):
        """移除假期"""
        if date_str in self.holidays:
            self.holidays.remove(date_str)
            return self.save_holidays()
        return True

    def add_workday(self, date_str):
        """添加调休工作日"""
        if date_str not in self.workdays:
            self.workdays.append(date_str)
            # 如果该日期也是假期，先移除
            if date_str in self.holidays:
                self.holidays.remove(date_str)
                self.save_holidays()
            return self.save_workdays()
        return True

    def remove_workday(self, date_str):
        """移除调休工作日"""
        if date_str in self.workdays:
            self.workdays.remove(date_str)
            return self.save_workdays()
        return True

    def get_holidays(self):
        """获取所有假期"""
        return self.holidays.copy()

    def get_workdays(self):
        """获取所有调休工作日"""
        return self.workdays.copy()


class HolidayManagerDialog:
    """假日管理对话框"""

    def __init__(self, parent, holiday_manager):
        self.parent = parent
        self.holiday_manager = holiday_manager
        self.result = None

        # 创建对话框
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("假日管理")
        self.dialog.geometry("370x450")
        self.dialog.resizable(False, False)
        self.dialog.transient(parent)  # 设置为临时窗口

        # 计算窗口居中位置
        window_width = 370
        window_height = 450
        screen_width = self.dialog.winfo_screenwidth()
        screen_height = self.dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        self.dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        self._create_widgets()

        # 设置为模态窗口
        self.dialog.grab_set()

    def _create_widgets(self):
        """创建界面组件"""
        # 创建主框架
        main_frame = ttk.Frame(self.dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 创建标题
        title_label = ttk.Label(main_frame, text="假日管理", font=("方正公文小标宋", 12, "bold"))
        title_label.pack(pady=(0, 10))

        # 创建说明
        info_label = ttk.Label(main_frame, text="设置哪些日期是假期，这些日期将被排除在工作日计算之外",
                             font=("方正公文小标宋", 10))
        info_label.pack(pady=(0, 5))

        # 创建选项说明
        option_label = ttk.Label(main_frame, text="左键单击：设置/取消假期  右键单击：设置/取消调休工作日",
                             font=("方正公文小标宋", 9))
        option_label.pack(pady=(0, 10))

        # 创建日历框架
        calendar_frame = ttk.LabelFrame(main_frame, text="日历")
        calendar_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # 年份选择
        year_frame = ttk.Frame(calendar_frame)
        year_frame.pack(fill=tk.X, padx=35, pady=5)

        ttk.Label(year_frame, text="年份:", font=("方正公文小标宋", 10)).pack(side=tk.LEFT)

        current_year = datetime.now().year
        years = list(range(current_year - 2, current_year + 3))
        self.year_var = tk.StringVar(value=str(current_year))
        year_combobox = ttk.Combobox(year_frame, textvariable=self.year_var, values=years, state="readonly", width=10)
        year_combobox.pack(side=tk.LEFT, padx=(5, 10))

        # 月份选择
        ttk.Label(year_frame, text="月份:", font=("方正公文小标宋", 10)).pack(side=tk.LEFT)

        months = [f"{i:02d}月" for i in range(1, 13)]
        self.month_var = tk.StringVar(value=f"{datetime.now().month:02d}月")
        month_combobox = ttk.Combobox(year_frame, textvariable=self.month_var, values=months, state="readonly", width=10)
        month_combobox.pack(side=tk.LEFT, padx=(5, 10))

        # 创建日历
        cal_frame = ttk.Frame(calendar_frame)
        cal_frame.pack(fill=tk.BOTH, expand=True, padx=13, pady=5)

        # 星期标题
        week_days = ["一", "二", "三", "四", "五", "六", "日"]
        for i, day in enumerate(week_days):
            day_label = ttk.Label(cal_frame, text=day, font=("方正公文小标宋", 12, "bold"))
            day_label.grid(row=0, column=i, padx=8, pady=5, sticky="nsew")

        # 日期按钮的存储
        self.date_buttons = {}

        # 绑定年月选择变化事件
        year_combobox.bind("<<ComboboxSelected>>", lambda e: self._update_calendar())
        month_combobox.bind("<<ComboboxSelected>>", lambda e: self._update_calendar())

        # 初始化日历
        self._update_calendar()

        # 底部按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=(0, 10))

        # 添加图例说明
        legend_frame = ttk.Frame(button_frame)
        legend_frame.pack(side=tk.LEFT, padx=(0, 20))

        # 假期图例
        holiday_legend = tk.Frame(legend_frame, bg="#ffcccc", width=15, height=15)
        holiday_legend.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Label(legend_frame, text="假期", font=("方正公文小标宋", 9)).pack(side=tk.LEFT)

        # 调休工作日图例
        workday_legend = tk.Frame(legend_frame, bg="#ccffcc", width=15, height=15)
        workday_legend.pack(side=tk.LEFT, padx=(10, 5))
        ttk.Label(legend_frame, text="调休工作日", font=("方正公文小标宋", 9)).pack(side=tk.LEFT)

        # 刷新按钮
        refresh_btn = ttk.Button(button_frame, text="刷新", command=self._update_calendar, width=8)
        refresh_btn.pack(side=tk.RIGHT, padx=(0, 10))

        # 关闭按钮
        close_btn = ttk.Button(button_frame, text="关闭", command=self._close_dialog, width=8)
        close_btn.pack(side=tk.RIGHT)

    def _update_calendar(self):
        """更新日历显示"""
        # 清空现有日期按钮
        for widget in self._find_calendar_frame().winfo_children():
            if widget.grid_info()["row"] > 0:  # 保留星期标题行
                widget.destroy()

        # 获取选中的年月
        year = int(self.year_var.get())
        month = int(self.month_var.get()[:2])  # 从"01月"格式中提取数字

        # 使用calendar模块获取准确的月份信息
        month_calendar = calendar.monthcalendar(year, month)

        # 使用calendar模块的月份日历数据创建日期按钮
        cal_frame = self._find_calendar_frame()
        for week_num, week in enumerate(month_calendar, start=1):
            for day_of_week, day in enumerate(week):
                if day == 0:  # 0表示不属于当前月的日期
                    # 空白格子
                    empty_label = ttk.Label(cal_frame, text="")
                    empty_label.grid(row=week_num, column=day_of_week, padx=8, pady=5, sticky="nsew")
                else:
                    # 日期按钮
                    date_str = f"{year}-{month:02d}-{day:02d}"
                    is_holiday = date_str in self.holiday_manager.holidays
                    is_workday = date_str in self.holiday_manager.workdays

                    if is_holiday:
                        # 假期按钮
                        btn = tk.Button(
                            cal_frame,
                            text=str(day),
                            bg="#ffcccc",  # 浅红色背景
                            relief=tk.RAISED,
                            bd=1,
                            font=("Arial", 12),
                            command=lambda d=date_str: self._toggle_holiday(d)
                        )
                    elif is_workday:
                        # 调休工作日按钮
                        btn = tk.Button(
                            cal_frame,
                            text=str(day),
                            bg="#ccffcc",  # 浅绿色背景
                            relief=tk.RAISED,
                            bd=1,
                            font=("Arial", 12),
                            command=lambda d=date_str: self._toggle_workday(d)
                        )
                    else:
                        # 普通日期按钮
                        btn = tk.Button(
                            cal_frame,
                            text=str(day),
                            relief=tk.RAISED,
                            bd=1,
                            font=("Arial", 12),
                            command=lambda d=date_str: self._toggle_holiday(d)
                        )

                    # 周末日期使用灰色（除非是调休工作日）
                    if day_of_week >= 5 and not is_workday:  # 5=周六, 6=周日
                        btn.configure(bg="#f0f0f0")

                    # 绑定右键菜单
                    btn.bind("<Button-3>", lambda e, d=date_str: self._show_context_menu(e, d))

                    btn.grid(row=week_num, column=day_of_week, padx=8, pady=5, sticky="nsew")
                    self.date_buttons[date_str] = btn

    def _find_calendar_frame(self):
        """找到日历框架"""
        # 遍历子控件找到日历框架
        for widget in self.dialog.winfo_children():
            if isinstance(widget, ttk.Frame):
                for child in widget.winfo_children():
                    if isinstance(child, ttk.LabelFrame) and child.cget("text") == "日历":
                        for cal_child in child.winfo_children():
                            if isinstance(cal_child, ttk.Frame) and cal_child.winfo_children():
                                # 检查是否包含星期标题
                                has_week_headers = False
                                for week_child in cal_child.winfo_children():
                                    if isinstance(week_child, ttk.Label) and week_child.cget("text") in ["一", "二", "三", "四", "五", "六", "日"]:
                                        has_week_headers = True
                                        break
                                if has_week_headers:
                                    return cal_child
        return None

    def _toggle_holiday(self, date_str):
        """切换日期的假期状态"""
        # 如果是调休工作日，先取消调休工作日状态
        if date_str in self.holiday_manager.workdays:
            self.holiday_manager.remove_workday(date_str)

        if date_str in self.holiday_manager.holidays:
            # 如果是假期，则移除
            self.holiday_manager.remove_holiday(date_str)
            if date_str in self.date_buttons:
                weekday = datetime.strptime(date_str, "%Y-%m-%d").weekday()
                bg_color = "#f0f0f0" if weekday >= 5 else "SystemButtonFace"
                self.date_buttons[date_str].configure(bg=bg_color)
        else:
            # 如果不是假期，则添加
            self.holiday_manager.add_holiday(date_str)
            if date_str in self.date_buttons:
                self.date_buttons[date_str].configure(bg="#ffcccc")

    def _toggle_workday(self, date_str):
        """切换日期的调休工作日状态"""
        # 如果是假期，先取消假期状态
        if date_str in self.holiday_manager.holidays:
            self.holiday_manager.remove_holiday(date_str)

        if date_str in self.holiday_manager.workdays:
            # 如果是调休工作日，则移除
            self.holiday_manager.remove_workday(date_str)
            if date_str in self.date_buttons:
                weekday = datetime.strptime(date_str, "%Y-%m-%d").weekday()
                bg_color = "#f0f0f0" if weekday >= 5 else "SystemButtonFace"
                self.date_buttons[date_str].configure(bg=bg_color)
        else:
            # 如果不是调休工作日，则添加
            self.holiday_manager.add_workday(date_str)
            if date_str in self.date_buttons:
                self.date_buttons[date_str].configure(bg="#ccffcc")

    def _show_context_menu(self, event, date_str):
        """显示右键菜单"""
        # 创建右键菜单
        context_menu = tk.Menu(self.dialog, tearoff=0)

        # 根据当前状态显示不同的菜单项
        if date_str in self.holiday_manager.holidays:
            context_menu.add_command(label="取消假期", command=lambda: self._toggle_holiday(date_str))
        else:
            context_menu.add_command(label="设置为假期", command=lambda: self._toggle_holiday(date_str))

        context_menu.add_separator()

        if date_str in self.holiday_manager.workdays:
            context_menu.add_command(label="取消调休工作日", command=lambda: self._toggle_workday(date_str))
        else:
            context_menu.add_command(label="设为调休工作日", command=lambda: self._toggle_workday(date_str))

        # 显示菜单
        context_menu.post(event.x_root, event.y_root)

    def _close_dialog(self):
        """关闭对话框"""
        self.result = True
        self.dialog.destroy()