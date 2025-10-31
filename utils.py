"""
工具函数模块
包含自定义消息框、平台工具函数等
"""

import tkinter as tk
from tkinter import ttk
import platform
import subprocess
import os

def calculate_materials_completion(materials_status):
    """
    计算资料完成度，排除【】括号内的分类标题

    Args:
        materials_status (dict): 资料状态字典 {资料项: bool}

    Returns:
        tuple: (total_count, completed_count, is_complete)
    """
    actual_materials = []

    # 排除【】括号内的内容，只计算实际的资料项
    for material, status in materials_status.items():
        if not (material.startswith('【') and material.endswith('】')):
            actual_materials.append(status)

    total_count = len(actual_materials)
    completed_count = sum(1 for status in actual_materials if status)
    is_complete = total_count > 0 and completed_count == total_count

    return total_count, completed_count, is_complete
import sys
from datetime import datetime

try:
    import pyperclip  # type: ignore
except Exception:
    pyperclip = None


def get_app_path():
    """获取应用程序路径，兼容打包后的exe文件"""
    if hasattr(sys, 'frozen'):
        # 打包后的exe文件
        return os.path.dirname(os.path.abspath(sys.executable))
    else:
        # 源代码运行
        return os.path.dirname(os.path.abspath(__file__))


def hide_console():
    """隐藏控制台窗口（仅Windows）"""
    try:
        import ctypes
        if platform.system() == "Windows":
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except:
        pass


class CenteredMessageBox:
    """自定义消息框类，使其居中显示"""

    @staticmethod
    def showinfo(title, message, parent=None):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.resizable(False, False)

        # 计算窗口居中位置
        window_width = 300
        window_height = 150
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        # 添加控件
        ttk.Label(dialog, text=message, wraplength=250).pack(pady=20)
        ttk.Button(dialog, text="确定", command=dialog.destroy).pack(pady=10)

        # 模态窗口
        dialog.transient(parent)
        dialog.grab_set()

        # 等待对话框关闭
        if parent:
            parent.wait_window(dialog)
        else:
            dialog.wait_window()

    @staticmethod
    def showwarning(title, message, parent=None):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.resizable(False, False)

        # 计算窗口居中位置
        window_width = 300
        window_height = 150
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        # 添加控件
        ttk.Label(dialog, text=message, wraplength=250).pack(pady=20)
        ttk.Button(dialog, text="确定", command=dialog.destroy).pack(pady=10)

        # 模态窗口
        dialog.transient(parent)
        dialog.grab_set()

        # 等待对话框关闭
        if parent:
            parent.wait_window(dialog)
        else:
            dialog.wait_window()

    @staticmethod
    def showerror(title, message, parent=None):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.resizable(False, False)

        # 计算窗口居中位置
        window_width = 300
        window_height = 150
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        # 添加控件
        ttk.Label(dialog, text=message, wraplength=250).pack(pady=20)
        ttk.Button(dialog, text="确定", command=dialog.destroy).pack(pady=5)

        # 模态窗口
        dialog.transient(parent)
        dialog.grab_set()

        # 等待对话框关闭
        if parent:
            parent.wait_window(dialog)
        else:
            dialog.wait_window()

    @staticmethod
    def askyesno(title, message, parent=None):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.resizable(False, False)

        # 计算窗口居中位置
        window_width = 350
        window_height = 180
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        # 添加控件
        result = {"value": False}
        ttk.Label(dialog, text=message, wraplength=250).pack(pady=20)

        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)

        def on_yes():
            result["value"] = True
            dialog.destroy()

        def on_no():
            result["value"] = False
            dialog.destroy()

        ttk.Button(button_frame, text="是", command=on_yes).pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="否", command=on_no).pack(side=tk.LEFT, padx=10)

        # 模态窗口
        dialog.transient(parent)
        dialog.grab_set()

        # 等待对话框关闭
        if parent:
            parent.wait_window(dialog)
        else:
            dialog.wait_window()

        return result["value"]

    @staticmethod
    def askyesnocancel(title, message, parent=None):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.resizable(False, False)

        # 计算窗口居中位置
        window_width = 350
        window_height = 180
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        # 添加控件
        result = {"value": None}
        ttk.Label(dialog, text=message, wraplength=250).pack(pady=20)

        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)

        def on_yes():
            result["value"] = True
            dialog.destroy()

        def on_no():
            result["value"] = False
            dialog.destroy()

        def on_cancel():
            result["value"] = None
            dialog.destroy()

        ttk.Button(button_frame, text="是", command=on_yes).pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="否", command=on_no).pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="取消", command=on_cancel).pack(side=tk.LEFT, padx=10)

        # 模态窗口
        dialog.transient(parent)
        dialog.grab_set()

        # 等待对话框关闭
        if parent:
            parent.wait_window(dialog)
        else:
            dialog.wait_window()

        return result["value"]


def open_folder(folder_path):
    """打开文件夹"""
    try:
        if not os.path.exists(folder_path):
            return False

        abs_path = os.path.abspath(folder_path)
        system = platform.system()

        if system == "Windows":
            # 使用start命令打开文件夹
            abs_path = abs_path.replace("/", "\\")
            subprocess.run(f'start "" "{abs_path}"', shell=True)
        elif system == "Darwin":  # macOS
            subprocess.run(["open", abs_path])
        else:  # Linux
            subprocess.run(["xdg-open", abs_path])

        return True
    except Exception:
        return False


def copy_to_clipboard(text):
    """复制文本到剪贴板"""
    try:
        if pyperclip:
            pyperclip.copy(text)
            return True
        else:
            root = tk.Tk()
            root.withdraw()  # 隐藏主窗口
            root.clipboard_clear()
            root.clipboard_append(text)
            root.update()
            root.destroy()
            return True
    except Exception as e:
        print(f"复制到剪贴板失败：{e}")
        return False


def format_datetime(dt):
    """格式化日期时间"""
    if isinstance(dt, datetime):
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    elif isinstance(dt, str):
        return dt
    else:
        return str(dt)


def parse_datetime(date_str):
    """解析日期时间字符串"""
    if isinstance(date_str, datetime):
        return date_str
    if isinstance(date_str, str):
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
            try:
                return datetime.strptime(date_str, fmt)
            except Exception:
                pass
    return datetime.min


def validate_date_format(date_str):
    """验证日期格式 (YYYY-MM-DD)"""
    if not date_str:
        return True, ""

    try:
        datetime.strptime(date_str, "%Y-%m-%d")
        return True, ""
    except ValueError:
        return False, "日期格式错误，请使用 YYYY-MM-DD 格式"


def ensure_directories(directories):
    """确保目录存在"""
    for directory in directories:
        try:
            os.makedirs(directory, exist_ok=True)
        except Exception as e:
            print(f"创建目录 {directory} 失败：{e}")


def center_window(window, width, height):
    """将窗口居中显示"""
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    position_x = (screen_width - width) // 2
    position_y = (screen_height - height) // 2
    window.geometry(f"{width}x{height}+{position_x}+{position_y}")


def clear_placeholder(entry, placeholder):
    """清除占位符文本"""
    if entry.get() == placeholder:
        entry.delete(0, tk.END)
        entry.configure(foreground="black")


def restore_placeholder(entry, placeholder):
    """恢复占位符文本"""
    if not entry.get():
        entry.insert(0, placeholder)
        entry.configure(foreground="#999999")