import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import json
import os
import sys
from datetime import datetime
import csv
from tkinter import scrolledtext
import subprocess
import platform

# 隐藏控制台窗口
try:
    import ctypes
    if platform.system() == "Windows":
        ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
except:
    pass

try:
    import pyperclip  # type: ignore
except Exception:
    pyperclip = None

# 自定义消息框类，使其居中显示
class CenteredMessageBox:
    @staticmethod
    def showinfo(title, message, parent=None):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.resizable(False, False)
        
        # 计算窗口居中位置
        window_width = 500
        window_height = 600
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        # 设置为相对于程序窗口之上
        # dialog.attributes('-topmost', True)  # 注释掉，不在整个屏幕最上层显示
        
        # 添加控件
        ttk.Label(dialog, text=message, wraplength=250).pack(pady=10)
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
        window_width = 500
        window_height = 600
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        # 设置为相对于程序窗口之上
        # dialog.attributes('-topmost', True)  # 注释掉，不在整个屏幕最上层显示
        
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
        window_width = 500
        window_height = 600
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        # 设置为相对于程序窗口之上
        # dialog.attributes('-topmost', True)  # 注释掉，不在整个屏幕最上层显示
        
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
        window_width = 500
        window_height = 600
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        # 设置为相对于程序窗口之上
        # dialog.attributes('-topmost', True)  # 注释掉，不在整个屏幕最上层显示
        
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

# Excel support
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except Exception:
    Workbook = None
    load_workbook = None
    Font = None
    PatternFill = None
    Alignment = None
    get_column_letter = None

# -------------------------- 1. 签证资料清单（内置数据） --------------------------
VISA_MATERIALS = {
    "单次签证（山东领区）": [
        "签证资料表（正反面打印+亲笔签名）",
        "白底2寸彩照2张（35mm×45mm，与护照不同）",
        "护照（有效期6个月以上，旧护照签证页复印件）",
        "身份证复印件（正反面同页A4）",
        "全家户口本复印件（首页+户主页+索引页+所有人页）",
        "山东省居住证原件（非山东户籍需提供）",
        "收入证明（年薪10万+在职证明+营业执照复印件盖章）",
        "个人完税证明（近1年纳税≥4000元）",
        '工资流水（近1年，显示"工资"字样，余额充足）',
        "资产证明（房产证/购车证/存款证明等，可选）",
        "酒店预订单复印件",
        "机票预订单（含航空公司章或电子行程单）",
    ],
    "三年多次签证（不限目的地）": [
        "签证资料表（正反面打印+亲笔签名）",
        "白底2寸彩照2张（35mm×45mm，近3个月，与护照不同）",
        "护照（有效期6个月以上，旧护照原件+签证页）",
        "身份证复印件（正反面同页A4）",
        "全家户口本复印件（全套所有页）",
        "山东省居住证原件（非山东户籍需提供）",
        "收入证明（年薪20万+在职证明+营业执照复印件盖章）",
        "个人完税证明（近1年纳税≥5000元）",
        '工资流水（近1年，显示"工资"字样，余额充足）',
        "资产证明（房产证/购车证/存款/理财等，越多越好）",
        "酒店+机票预订单（旅行社预定真实订单）",
        "结婚证/离婚证复印件（已婚/离异者）",
        "出生证明复印件（未成年申请者）",
    ],
    "五年多次签证": [
        "签证资料表（正反面打印+亲笔签名）",
        "白底2寸彩照2张（35mm×45mm，近3个月，与护照不同）",
        "护照（有效期6个月以上，旧护照签证页复印件）",
        "身份证复印件（正反面同页A4）",
        "全家户口本复印件（首页+户主页+索引页+所有人页）",
        "山东省居住证原件（非山东户籍需提供）",
        "收入证明（年薪50万+在职证明+营业执照复印件盖章）",
        "个人完税证明（近1年纳税≥8.5万元）",
        '工资流水（近1年，显示\"工资\"字样，余额充足）',
        "资产证明（房产证/购车证/理财/股票等，可选）",
        "酒店+机票预订单（含航空公司章或电子行程单）",
        "结婚证复印件（配偶共同申请）",
        "出生证明/退休证（未成年/退休人员）",
    ],
    "留学签证": [
        "签证资料表（正反面打印+亲笔签名）",
        "白底2寸彩照2张（35mm×45mm，近3个月，与护照不同）",
        "护照（有效期6个月以上，旧护照签证页复印件）",
        "护照首页复印件",
        "户口本复印件（首页+索引页+本人页）",
        "山东省居住证原件（非山东户籍需提供）",
        "在留资格认定书复印件（编号填写至申请表）",
        "留学调查表（按模板填写）",
        "经费支付者在职证明（按模板填写）",
        "毕业证明书/毕业证复印件（高中以上需学信网验证）",
        "日语能力证明（等级证书或学时证明原件）",
        "亲属关系证明（经费支付者与本人不同户时）",
    ],
    "商务多次签证": [
        "签证资料表（正反面打印+亲笔签名）",
        "白底2寸彩照2张（35mm×45mm，近3个月，与护照不同）",
        "护照（有效期6个月以上，旧护照原件+签证页）",
        "护照首页复印件",
        "户口本复印件（首页+索引页+本人页）",
        "山东省居住证原件（非山东户籍需提供）",
        "在职证明（含入职时间/职务/收入，法人签字盖章）",
        "公司营业执照副本复印件（盖章）",
        "滞在予定表3份（本次+未来两次出行，按模板）",
        "公司出差计划书（盖章）",
        "赴日多次签证申请理由书（按模板）",
        "商务资质证明（企业类型/过往签证记录等）",
        "招聘理由书+身元保证书（按模板，建议提交）",
        "邀请单位资料（法人登记藤本/公司四季报等）",
    ],
     "商务单次":[
        "中方提交的材料：",
        "1）签证申请表（有模板）；",
        "2）护照（如有旧护照，而且上面有日本签证页，复印且一起带来）；",
        "3）护照首页复印件；",
        "4）近三个月的 45mm*35mm 白底照片 2 张（尤其注意，照片不能与护照照片相",
        "同）；",
        "5）户口本复印件（首页、索引页及本人页）；",
        "6）所在山东城市的居住证原件（只限户口不在山东省内的申请人）；",
        "7）在职证明（原件）；内容必须包括：入职时间、担任职务、出具在职证明的",
        "时间，法人签字并加盖公章；（参加比赛商务的孩子需要在读证明）",
        "8）公司营业执照副本（复印件）或组织机构代码证（复印件），并加盖公章。",
        "日方提交的材料：",
        "注意：日方所需所有材料，可提供扫描件至申请人处打印即可！",
        "1）招聘理由书（有模板）；",
        "2）身元保证书（有模板） ；",
        "3）滞在预定表 （有模板）；",
        "4）申请人名簿（2 名以上申请人时） ；",
        "5）邀请单位资料（以下任选一项，且三个月内有效期）",
        "①法人登记藤本原件（三个月内有效期）",
        "②日本上市企业的话，可提供公司四季报（最新版）的本企业部分复印件",
        "③公司·团体的概要说明书 和 全部事项说明书",
        "④简介书或者宣传册等可说明邀请机关情况的概要资料",
        "⑤大学教授或者准教授时，提交在职证明即可",
    ],
   "日本探亲": [
        "【中方提交的材料：】",
        "1）签证申请表（有模板）；",
        "2）护照（如有旧护照，而且上面有日本签证页，复印且一起带来）；",
        "3）护照首页复印件；",
        "4）近三个月的 45mm*35mm白底照片 2 张（尤其注意，照片不能与护照照片相同）；",
        "5）户口本复印件（首页、索引页及本人页）；",
        "6）所在山东城市的居住证原件（只限户口不在山东省内的申请人）；",
        "7）能证明与在日亲属或朋友关系的材料；亲属关系：亲属关系公证书（公证时间不超过三个月）；朋友关系：照片、书信等。",
        "【日方提交的材料：】",
        "①身元保证书（有模板、PDF）",
        "②住民票（标注家庭全体成员及其关系※外国人做担保不可省略记载事项）",
        "③在职证明（公司经营者可提供「法人登记簿誊本」；个体经营者可提供营业许可证或确定申告书（確定申告書）复印件、靠养老金等生活的无业者需提供「无法提交在职证明理由书」（格式不限）",
        "④标有总收入金额的：以下任一材料・课税（所得）证明书（市区町村长发行）",
        "・纳税证明书（样式2）（税务署长发行）",
        "・确定申告书（控）的复印件",
        "※e-Tax的话，要有“受理通知”及“确定申告书”的标识",
        "⑤有效的在留卡或外国人登录证明书正反两面的复印件（仅限外国人）",
        "【（注1）申请人为两人以上时，请将其中代表者的个人信息填写在身元保证书上，另外需提交一份全体申请人名单表。】",
        "【（注2）外国人做担保人时，必须是现居住日本，在留期间为 3 年及以上的人员。】",
        "【（注3）持「留学」在留资格在日留学的邀请人邀请其亲属赴日时，如果担保人是所在学校的专职教授或副教授时，身元保证书还需提交该教授或准教授的在职证明。】",
        "【邀请人所需准备材料】",
        "①招聘理由书（有模板、PDF）",
        "②滞在预定表（有模板、PDF）",
        "③住民票",
        "④查证申请人名簿（2 名以上申请者时）",
        "⑤在职证明或在学证明",
        "⑥有效的在留卡或外国人登录证明书正反两面的复印件（仅限外国人）",
        "⑦能佐证访日目的的材料（例如，医院的诊断书、结婚典礼的预约票、准考证的复印件等）",
        "【（注1）申请人为两人以上时，请将其中代表者的个人信息填写在招聘理由书上，另外需提交一份全体申请人名单表。】",
        "【（注2）申请探亲签证时，担保人及邀请人均不是在日亲属时，请提交在日亲属的住民票。】",
        "【（注3）在日担保人和邀请人为同一人时，上述3、5不用提交。另，根据审查需要，有时需追加提供上述以外的材料。】",
    ],
    "大学生签证": [
        "签证资料表（正反面打印+亲笔签名）",
        "白底2寸彩照2张（35mm×45mm，与护照不同）",
        "护照（有效期6个月以上，旧护照签证页复印件）",
        "身份证复印件（正反面同页A4）",
        "全家户口本复印件（首页+户主页+索引页+所有人页）",
        "山东省居住证原件（非山东户籍需提供）",
        "【学历证明】",
        "中国1243本科大学名录内院校毕业",
        "学信网下载学籍验证报告",
        "毕业3年以内",
        "资产证明（房产证/购车证/存款证明等，可选）",
        "酒店预订单复印件",
        "机票预订单（含航空公司章或电子行程单）",
    ],
    "商务单次": [
        "【中方提交的材料：】",
        "1）签证申请表（有模板）；",
        "2）护照（如有旧护照，而且上面有日本签证页，复印且一起带来）；",
        "3）护照首页复印件；",
        "4）近三个月的 45mm*35mm 白底照片 2 张（尤其注意，照片不能与护照照片相同）；",
        "5）户口本复印件（首页、索引页及本人页）；",
        "6）所在山东城市的居住证原件（只限户口不在山东省内的申请人）；",
        "7）在职证明（原件）；内容必须包括：入职时间、担任职务、出具在职证明的时间，法人签字并加盖公章；（参加比赛商务的孩子需要在读证明）",
        "8）公司营业执照副本（复印件）或组织机构代码证（复印件），并加盖公章。",
        "【日方提交的材料：】",
        "【注意：日方所需所有材料，可提供扫描件至申请人处打印即可！】",
        "1）招聘理由书（有模板）；",
        "2）身元保证书（有模板） ；",
        "3）滞在预定表 （有模板）；",
        "4）申请人名簿（2 名以上申请人时） ；",
        "【邀请单位资料（以下任选一项，且三个月内有效期）】",
        "①法人登记藤本原件（三个月内有效期）",
        "②日本上市企业的话，可提供公司四季报（最新版）的本企业部分复印件",
        "③公司·团体的概要说明书 和 全部事项说明书",
        "④简介书或者宣传册等可说明邀请机关情况的概要资料",
        "⑤大学教授或者准教授时，提交在职证明即可",
    ],
}

# 获取程序运行路径（兼容打包后的exe文件）
def get_app_path():
    """获取应用程序路径，兼容打包后的exe文件"""
    if hasattr(sys, 'frozen'):
        # 打包后的exe文件
        return os.path.dirname(os.path.abspath(sys.executable))
    else:
        # 源代码运行
        return os.path.dirname(os.path.abspath(__file__))

# 数据保存路径（仅保存客人数据，不保存签证类型配置）
SAVE_FILE = os.path.join(get_app_path(), "visa_materials_data.xlsx")

# 资料目录路径
MATERIALS_DIR = os.path.join(get_app_path(), "资料")


class VisaMaterialTracker:
    """
    签证资料收集系统主类
    
    该类负责管理签证资料的收集、整理和追踪，包括以下功能：
    - 添加、编辑和删除客人信息
    - 管理签证类型和资料清单
    - 跟踪资料准备状态和签证进度
    - 导入和导出数据
    - 统计分析功能
    """
    def __init__(self, root):
        """
        初始化签证资料收集系统
        
        参数:
            root: Tkinter根窗口对象
            
        功能:
            - 设置窗口标题和大小
            - 配置界面样式和主题
            - 确保必要目录存在
            - 加载签证类型和客户数据
            - 创建界面布局和组件
        """
        self.root = root
        self.root.title("签证资料收集系统")
        self.root.geometry("1280x870")
        self.root.resizable(True, True)
        
        # 计算窗口居中位置
        window_width = 1280
        window_height = 870
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")

        # 设置样式
        self.style = ttk.Style()
        self.style.theme_use("clam")

        # 定义颜色
        bg_color = "#f8f9fa"
        surface_color = "#ffffff"
        text_color = "#212529"

        # 按钮样式
        self.style.configure(
            "TButton",
            background="#007bff",
            foreground="white",
            font=("方正公文小标宋", 10),
            padding=8,
            relief="flat",
        )
        self.style.map(
            "TButton",
            background=[("active", "#006fe6"), ("pressed", "#0056b3")],
            foreground=[("disabled", "#bdbdbd")],
        )

        # 输入框样式
        self.style.configure("TEntry", font=("方正公文小标宋", 10))

        # Treeview（表格）样式
        self.style.configure(
            "Treeview",
            background=surface_color,
            fieldbackground=surface_color,
            foreground=text_color,
            rowheight=28,
            font=("方正公文小标宋", 10),
        )
        self.style.configure(
            "Treeview.Heading",
            background=bg_color,
            foreground=text_color,
            font=("方正公文小标宋", 10, "bold"),
        )

        # 设置根窗口背景
        self.root.configure(bg="#F5F5F5")

        # 确保必要的目录和文件存在
        self.ensure_data_files()
        
        # 确保资料目录存在
        self.ensure_materials_directory()# 直接使用内置的签证类型数据
        self.visa_types = VISA_MATERIALS.copy()
        # 加载用户自定义的签证类型（如果存在）
        self.load_visa_types_from_excel()
        self.data = self.load_data()

        # 创建主框架
        self.main_frame = ttk.Frame(root, padding="10 10 10 10")
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧区域 - 调整为150px宽度
        self.left_frame = ttk.Frame(self.main_frame, width=150)
        self.left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        self.left_frame.pack_propagate(False)

        # 添加新人区域
        self.add_guest_frame = ttk.LabelFrame(self.left_frame, text="添加新人")
        self.add_guest_frame.pack(fill=tk.X, pady=(0, 10))

        # 客人信息输入表单
        input_frame = ttk.Frame(self.add_guest_frame)
        input_frame.pack(fill=tk.X, padx=10, pady=10)

        # 姓名输入框（带占位提示）- 调整宽度适应150px
        self.name_entry = ttk.Entry(input_frame, width=15, font=("方正公文小标宋", 9))
        self.name_entry.pack(fill=tk.X, padx=5, pady=3)
        self.name_entry.insert(0, "客人姓名")
        self.name_entry.bind("<FocusIn>", lambda e: self.clear_placeholder(self.name_entry, "客人姓名"))
        self.name_entry.bind("<FocusOut>", lambda e: self.restore_placeholder(self.name_entry, "客人姓名"))
        self.name_entry.configure(foreground="gray")

        # 签证类型下拉框 - 调整宽度
        self.visa_var = tk.StringVar()
        self.visa_combobox = ttk.Combobox(
            input_frame,
            textvariable=self.visa_var,
            values=list(self.visa_types.keys()),
            state="readonly",
            width=15,
            font=("方正公文小标宋", 9)
        )
        self.visa_combobox.pack(fill=tk.X, padx=5, pady=3)
        self.visa_combobox.current(0)

        # 销售输入框（带占位提示）- 调整宽度
        self.sales_entry = ttk.Entry(input_frame, width=15, font=("方正公文小标宋", 9))
        self.sales_entry.pack(fill=tk.X, padx=5, pady=3)
        self.sales_entry.insert(0, "销售")
        self.sales_entry.bind("<FocusIn>", lambda e: self.clear_placeholder(self.sales_entry, "销售"))
        self.sales_entry.bind("<FocusOut>", lambda e: self.restore_placeholder(self.sales_entry, "销售"))
        self.sales_entry.configure(foreground="gray")

        # 添加客人按钮
        ttk.Button(input_frame, text="+ 添加客人", command=self.add_guest).pack(
            fill=tk.X, padx=5, pady=8
        )

        # 基础资料区域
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
            font=("方正公文小标宋", 10),
            foreground="gray",
        )
        self.basic_info_label.pack(pady=20)

        # 系统功能区域
        self.functions_frame = ttk.LabelFrame(self.left_frame, text="系统功能")
        self.functions_frame.pack(fill=tk.X, pady=(0, 10))

        # 添加功能按钮
        button_frame = ttk.Frame(self.functions_frame)
        button_frame.pack(fill=tk.X, padx=10, pady=10)

        # 系统功能按钮
        ttk.Button(button_frame, text="签证配置", command=self.manage_visa_types).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="清单配置", command=self.customize_materials).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="数据统计", command=self.show_statistics).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="导出数据", command=self.export_data).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="导入数据", command=self.import_data).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="刷新选中", command=self.refresh_guest_list).pack(fill=tk.X, pady=2)
        ttk.Button(button_frame, text="删除选中", command=self.delete_guest).pack(fill=tk.X, pady=2)

        # 搜索检索功能区域
        search_frame = ttk.LabelFrame(self.left_frame, text="搜索检索")
        search_frame.pack(fill=tk.X, pady=(0, 0))

        search_content = ttk.Frame(search_frame)
        search_content.pack(fill=tk.X, padx=10, pady=3)

        # 搜索输入框
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_content, textvariable=self.search_var, font=("方正公文小标宋", 10))
        self.search_entry.pack(fill=tk.X, pady=1)
        self.search_entry.insert(0, "搜索客人")
        self.search_entry.configure(foreground="gray")
        
        # 绑定搜索事件
        self.search_entry.bind("<FocusIn>", lambda e: self.clear_placeholder(self.search_entry, "搜索客人"))
        self.search_entry.bind("<FocusOut>", lambda e: self.restore_placeholder(self.search_entry, "搜索客人"))
        self.search_entry.bind("<KeyRelease>", self.on_search)

        # 送签状态筛选
        ttk.Label(search_content, text="送签状态:", font=("方正公文小标宋", 9)).pack(anchor=tk.W, pady=(5,0))
        self.status_filter = ttk.Combobox(search_content, values=["全部状态", "未送签", "已送签", "已出签", "已取消"], 
                                         state="readonly", font=("方正公文小标宋", 9))
        self.status_filter.set("全部状态")
        self.status_filter.pack(fill=tk.X, pady=1)
        self.status_filter.bind("<<ComboboxSelected>>", self.on_filter_change)

        # 签证类型筛选
        ttk.Label(search_content, text="签证类型:", font=("方正公文小标宋", 9)).pack(anchor=tk.W, pady=(5,0))
        self.visa_filter = ttk.Combobox(search_content, values=["全部类型"] + list(self.visa_types.keys()), 
                                       state="readonly", font=("方正公文小标宋", 9))
        self.visa_filter.set("全部类型")
        self.visa_filter.pack(fill=tk.X, pady=1)
        self.visa_filter.bind("<<ComboboxSelected>>", self.on_filter_change)

        # 清除筛选按钮 - 调整边距
        clear_btn = ttk.Button(search_content, text="清  除", command=self.clear_filters)
        clear_btn.pack(fill=tk.X, pady=(1,0), padx=0)

        # 中间区域 - 调整为685px宽度
        self.middle_frame = ttk.Frame(self.main_frame, width=685)
        self.middle_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=(0, 10))
        self.middle_frame.pack_propagate(False)

        # 客人列表表格 - 占满中间区域
        self.table_frame = ttk.LabelFrame(self.middle_frame, text="客人列表")
        self.table_frame.pack(fill=tk.BOTH, expand=True)

        # 创建表格 - 添加资料列
        columns = ("name", "visa_type", "sales", "status", "send_status", "send_date", "materials")
        self.tree = ttk.Treeview(
            self.table_frame, columns=columns, show="headings", height=32
        )

        # 定义列（表头和单元格内容均居中）
        self.tree.heading("name", text="姓名", anchor=tk.CENTER)
        self.tree.heading("visa_type", text="签证类型", anchor=tk.CENTER)
        self.tree.heading("sales", text="销售", anchor=tk.CENTER)
        self.tree.heading("status", text="资料状态", anchor=tk.CENTER)
        self.tree.heading("send_status", text="签证状态", anchor=tk.CENTER)
        self.tree.heading("send_date", text="送签日期", anchor=tk.CENTER)
        self.tree.heading("materials", text="资料", anchor=tk.CENTER)

        # 调整列宽并设置内容居中
        self.tree.column("name", width=100, anchor=tk.CENTER)
        self.tree.column("visa_type", width=150, anchor=tk.CENTER)
        self.tree.column("sales", width=70, anchor=tk.CENTER)
        self.tree.column("status", width=70, anchor=tk.CENTER)
        self.tree.column("send_status", width=80, anchor=tk.CENTER)
        self.tree.column("send_date", width=90, anchor=tk.CENTER)
        self.tree.column("materials", width=60, anchor=tk.CENTER)

        # 添加滚动条
        scrollbar_y = ttk.Scrollbar(
            self.table_frame, orient="vertical", command=self.tree.yview
        )
        self.tree.configure(yscrollcommand=scrollbar_y.set)

        # 布局表格和滚动条
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定表格选择事件
        self.tree.bind("<<TreeviewSelect>>", self.on_guest_select)
        
        # 绑定表格双击事件处理资料文件夹打开
        self.tree.bind("<Double-1>", self.on_tree_double_click)

        # 创建送签状态下拉框和送签日期编辑功能
        self.create_editable_widgets()

        # 右侧区域 - 资料清单，445px宽度
        self.right_frame = ttk.Frame(self.main_frame, width=445)
        self.right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=False)
        self.right_frame.pack_propagate(False)

        # 资料清单框架
        self.doc_frame = ttk.LabelFrame(self.right_frame, text="资料清单", height=635)
        self.doc_frame.pack(fill=tk.X, pady=(0, 0))
        self.doc_frame.pack_propagate(False)

        # 初始化右侧区域为空
        self.materials_content = ttk.Frame(self.doc_frame)
        self.materials_content.pack(fill=tk.BOTH, expand=True, padx=0, pady=5)
        
        self.empty_label = ttk.Label(
            self.materials_content,
            text="请选择客人查看资料清单",
            font=("方正公文小标宋", 10),
            foreground="gray",
        )
        self.empty_label.pack(expand=True)

        # 自定义标题栏 - 资料缺少标题和复制按钮，统一蓝色背景（独立于容器外）
        title_frame = tk.Frame(self.right_frame, bg="#007bff")
        title_frame.pack(fill=tk.X, padx=0, pady=(0, 0))
        
        title_label = tk.Label(title_frame, text="资料缺少", font=("方正公文小标宋", 9), 
                              bg="#007bff", fg="white")
        title_label.pack(side=tk.LEFT, padx=(0, 0))
        
        self.copy_btn = tk.Button(title_frame, text="复制", font=("方正公文小标宋", 9), 
                                 bg="#007bff", fg="white", relief="flat", bd=0, cursor="hand2",
                                 command=self.copy_current_materials)
        self.copy_btn.pack(side=tk.RIGHT, padx=(0, 0))

        # 资料缺少窗口 - 无标题，去掉边框
        self.missing_frame = ttk.Frame(self.right_frame, height=260, relief="solid", borderwidth=1)
        self.missing_frame.pack(fill=tk.X, pady=(0, 0))
        self.missing_frame.pack_propagate(False)

        # 资料缺少内容区域
        self.missing_content = ttk.Frame(self.missing_frame)
        self.missing_content.pack(fill=tk.BOTH, expand=True, padx=0, pady=0)
        
        self.missing_label = ttk.Label(
            self.missing_content,
            text="请选择客人查看缺少资料",
            font=("方正公文小标宋", 10),
            foreground="gray",
        )
        self.missing_label.pack(expand=True)

        # 初始化当前选中的客人名称
        self.current_guest_name = None
        # 初始化属性以避免静态检查与运行期访问未定义
        self.checkbuttons = []
        self.guest_materials_text = None

        # 刷新客人列表
        self.refresh_guest_list()

    def clear_placeholder(self, entry, placeholder):
        """清除占位符文本"""
        if entry.get() == placeholder:
            entry.delete(0, tk.END)
            entry.configure(foreground="black")

    def restore_placeholder(self, entry, placeholder):
        """恢复占位符文本"""
        if not entry.get():
            entry.insert(0, placeholder)
            entry.configure(foreground="gray")

    def on_search(self, event=None):
        """搜索功能（已取消的排到最底下，其他按创建时间倒序）"""
        search_text = self.search_var.get().strip()
        if search_text == "搜索客人" or not search_text:
            self.apply_filters()
            return
        
        # 清空现有列表
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # 分离已取消和其他状态的客人
        cancelled_guests = []
        other_guests = []
        
        for name, guest_info in self.data.items():
            if (search_text.lower() in name.lower() or 
                search_text.lower() in guest_info.get("销售", "").lower() or
                search_text.lower() in guest_info.get("签证类型", "").lower()):
                if self.matches_filters(guest_info):
                    if guest_info.get("送签状态") == "已取消":
                        cancelled_guests.append((name, guest_info))
                    else:
                        other_guests.append((name, guest_info))
        
        # 其他客人按创建时间倒序排列
        other_guests.sort(
            key=lambda kv: self._parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        
        # 已取消的客人也按创建时间倒序排列
        cancelled_guests.sort(
            key=lambda kv: self._parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        
        # 先添加其他客人，再添加已取消的客人
        for name, guest_info in other_guests:
            self.add_guest_to_tree(name, guest_info)
        
        for name, guest_info in cancelled_guests:
            self.add_guest_to_tree(name, guest_info)

    def on_filter_change(self, event=None):
        """筛选条件改变时的处理"""
        self.apply_filters()

    def apply_filters(self):
        """应用筛选条件（已取消的排到最底下，其他按创建时间倒序）"""
        # 清空现有列表
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        search_text = self.search_var.get().strip()
        if search_text == "搜索客人":
            search_text = ""
        
        # 分离已取消和其他状态的客人
        cancelled_guests = []
        other_guests = []
        
        for name, guest_info in self.data.items():
            # 应用搜索条件
            if search_text and not (
                search_text.lower() in name.lower() or 
                search_text.lower() in guest_info.get("销售", "").lower() or
                search_text.lower() in guest_info.get("签证类型", "").lower()
            ):
                continue
            
            # 应用筛选条件
            if self.matches_filters(guest_info):
                if guest_info.get("送签状态") == "已取消":
                    cancelled_guests.append((name, guest_info))
                else:
                    other_guests.append((name, guest_info))
        
        # 其他客人按创建时间倒序排列
        other_guests.sort(
            key=lambda kv: self._parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        
        # 已取消的客人也按创建时间倒序排列
        cancelled_guests.sort(
            key=lambda kv: self._parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        
        # 先添加其他客人，再添加已取消的客人
        for name, guest_info in other_guests:
            self.add_guest_to_tree(name, guest_info)
        
        for name, guest_info in cancelled_guests:
            self.add_guest_to_tree(name, guest_info)

    def matches_filters(self, guest_info):
        """检查是否匹配筛选条件"""
        # 送签状态筛选
        status_filter = self.status_filter.get()
        if status_filter != "全部状态" and guest_info["送签状态"] != status_filter:
            return False
        
        # 签证类型筛选
        visa_filter = self.visa_filter.get()
        if visa_filter != "全部类型" and guest_info["签证类型"] != visa_filter:
            return False
        
        return True

    def add_guest_to_tree(self, name, guest_info):
        """将客人添加到表格中"""
        # 获取客人自定义的资料清单，如果没有则使用默认的签证类型资料清单
        all_materials = list(guest_info["资料状态"].keys())
        if not all_materials:
            all_materials = self.visa_types.get(guest_info["签证类型"], [])
            
        # 检查哪些资料缺失，排除【】括号内的内容
        missing_materials = []
        for material in all_materials:
            # 检查是否是【】括号内的内容
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容不计入缺失资料
                continue
            # 检查普通资料项是否缺失
            if not guest_info["资料状态"].get(material, False):
                missing_materials.append(material)
                
        # 根据是否有缺失资料判断状态
        all_complete = len(missing_materials) == 0
        status_text = "齐全" if all_complete else "未齐全"
        
        # 根据送签状态确定标签和样式
        if guest_info["送签状态"] == "已取消":
            tag = "cancelled"
            if not self.tree.tag_has(tag):
                self.tree.tag_configure("cancelled", background="#d3d3d3", foreground="#808080")
        elif guest_info["送签状态"] == "已出签":
            tag = "issued"
            if not self.tree.tag_has(tag):
                self.tree.tag_configure("issued", background="#d1f5d1")
        else:
            tag = "complete" if all_complete else "incomplete"
            if not self.tree.tag_has("complete"):
                self.tree.tag_configure("complete", background="#e1f5e1")
            if not self.tree.tag_has("incomplete"):
                self.tree.tag_configure("incomplete", background="#fff3e0")
        
        # 送签日期显示规则：未送签 -> 空；已出签 -> 显示"已出签"；已送签 -> 显示日期；已取消 -> 显示"已取消"
        display_send = ""
        if guest_info["送签状态"] == "已出签":
            display_send = "已出签"
        elif guest_info["送签状态"] == "已取消":
            display_send = "已取消"
        elif guest_info["送签状态"] == "已送签":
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
                guest_info["送签状态"],
                display_send,
                materials_icon,
            ),
            tags=(tag,),
        )

    def clear_filters(self):
        """清除所有筛选条件"""
        self.search_var.set("")
        self.search_entry.delete(0, tk.END)
        self.search_entry.insert(0, "搜索客人")
        self.search_entry.configure(foreground="gray")
        
        self.status_filter.set("全部状态")
        self.visa_filter.set("全部类型")
        
        self.refresh_guest_list()

    def show_statistics(self):
        """显示数据统计"""
        if not self.data:
            CenteredMessageBox.showinfo("统计信息", "暂无数据")
            return
        
        total_count = len(self.data)
        complete_count = sum(1 for guest_info in self.data.values() 
                           if all(guest_info["资料状态"].values()))
        incomplete_count = total_count - complete_count
        
        sent_count = sum(1 for guest_info in self.data.values() 
                        if guest_info["送签状态"] in ["已送签", "已出签"])
        issued_count = sum(1 for guest_info in self.data.values() 
                          if guest_info["送签状态"] == "已出签")
        cancelled_count = sum(1 for guest_info in self.data.values() 
                             if guest_info["送签状态"] == "已取消")
        unsent_count = sum(1 for guest_info in self.data.values() 
                          if guest_info["送签状态"] == "未送签")
        
        # 按签证类型统计
        visa_stats = {}
        for guest_info in self.data.values():
            visa_type = guest_info["签证类型"]
            if visa_type not in visa_stats:
                visa_stats[visa_type] = 0
            visa_stats[visa_type] += 1
        
        stats_text = "数据统计信息：\n\n"
        stats_text += f"总客人数：{total_count}\n"
        stats_text += f"资料齐全：{complete_count} ({complete_count/total_count*100:.1f}%)\n"
        stats_text += f"资料未齐全：{incomplete_count} ({incomplete_count/total_count*100:.1f}%)\n\n"
        stats_text += f"已送签：{sent_count} ({sent_count/total_count*100:.1f}%)\n"
        stats_text += f"已出签：{issued_count} ({issued_count/total_count*100:.1f}%)\n\n"
        stats_text += "按签证类型统计：\n"
        
        for visa_type, count in visa_stats.items():
            stats_text += f"{visa_type}：{count}人\n"
        
        CenteredMessageBox.showinfo("统计信息", stats_text)

    def copy_current_materials(self):
        """复制当前选中客人的缺失资料清单"""
        if not self.current_guest_name or self.current_guest_name not in self.data:
            CenteredMessageBox.showwarning("提示", "请先选择一个客人")
            return
        
        self.copy_missing_materials(self.current_guest_name)

    def load_data(self):
        """从Excel文件加载数据，兼容新旧格式"""
        if not os.path.exists(SAVE_FILE):
            # 自动创建空的数据文件
            self.create_empty_data_file()
            return {}
        
        try:
            if load_workbook is None:
                CenteredMessageBox.showerror("错误", "缺少openpyxl库，无法读取Excel文件")
                return {}
            
            wb = load_workbook(SAVE_FILE)
            data = {}
            
            # 检查是否为新的多工作表格式
            sheet_names = wb.sheetnames
            has_stats_sheet = "统计" in sheet_names
            
            if has_stats_sheet:
                # 新格式：从各签证类型工作表读取数据
                for sheet_name in sheet_names:
                    if sheet_name == "统计":
                        continue
                    
                    # 找到对应的签证类型
                    visa_type = None
                    for vt in self.visa_types.keys():
                        clean_name = vt.replace("/", "_").replace("\\", "_").replace("*", "_").replace("?", "_").replace(":", "_").replace("[", "_").replace("]", "_")
                        if len(clean_name) > 31:
                            clean_name = clean_name[:31]
                        if clean_name == sheet_name:
                            visa_type = vt
                            break
                    
                    if not visa_type:
                        continue
                    
                    ws = wb[sheet_name]
                    if ws is None:
                        continue
                    
                    # 获取表头
                    headers = []
                    for cell in ws[1]:
                        if cell.value:
                            headers.append(cell.value)
                    
                    if not headers:
                        continue
                    
                    # 解析数据行
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if not row or len(row) == 0 or not row[0]:
                            continue
                        
                        try:
                            name = str(row[0]).strip()
                            if not name:
                                continue
                            
                            # 安全获取各字段
                            sales = str(row[1]) if len(row) > 1 and row[1] is not None else ""
                            send_status = str(row[2]) if len(row) > 2 and row[2] is not None else "未送签"
                            send_date = str(row[3]) if len(row) > 3 and row[3] is not None else ""
                            create_time = str(row[4]) if len(row) > 4 and row[4] is not None else datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            
                            # 解析资料状态
                            materials_status = {}
                            materials = VISA_MATERIALS.get(visa_type, [])
                            
                            # 从第6列开始是资料状态
                            for i, material in enumerate(materials):
                                col_index = 6 + i
                                if col_index < len(row) and row[col_index] is not None:
                                    value = row[col_index]
                                    if isinstance(value, str):
                                        materials_status[material] = value in ["✓", "True", "true", "1"]
                                    else:
                                        materials_status[material] = bool(value)
                                else:
                                    materials_status[material] = False
                            
                            data[name] = {
                                "签证类型": visa_type,
                                "销售": sales,
                                "送签状态": send_status,
                                "送签日期": send_date,
                                "创建时间": create_time,
                                "资料状态": materials_status
                             } 
                        except Exception as e:
                            print(f"解析行数据时出错：{e}")
                            continue
            
            else:
                # 旧格式：从活动工作表读取数据
                ws = wb.active
                if ws is not None:
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if not row or len(row) == 0 or not row[0]:
                            continue
                        
                        try:
                            name = str(row[0]).strip()
                            if not name:
                                continue
                            
                            visa_type = str(row[1]) if len(row) > 1 and row[1] is not None else ""
                            sales = str(row[2]) if len(row) > 2 and row[2] is not None else ""
                            send_status = str(row[3]) if len(row) > 3 and row[3] is not None else "未送签"
                            send_date = str(row[4]) if len(row) > 4 and row[4] is not None else ""
                            create_time = str(row[5]) if len(row) > 5 and row[5] is not None else datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            
                            # 解析资料状态（从第6列开始）
                            materials_status = {}
                            if visa_type in self.visa_types:
                                materials = self.visa_types[visa_type]
                                for i, material in enumerate(materials):
                                    col_index = 6 + i
                                    if col_index < len(row) and row[col_index] is not None:
                                        value = row[col_index]
                                        if isinstance(value, str):
                                            materials_status[material] = value in ["✓", "True", "true", "1"]
                                        else:
                                            materials_status[material] = bool(value)
                                    else:
                                        materials_status[material] = False
                            
                            data[name] = {
                                "签证类型": visa_type,
                                "销售": sales,
                                "送签状态": send_status,
                                "送签日期": send_date,
                                "创建时间": create_time,
                                "资料状态": materials_status
                            }
                            
                        except Exception as e:
                            print(f"解析行数据时出错：{e}")
                            continue
            
            wb.close()
            return data
            
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"加载数据失败：{str(e)}")
            return {}

    def _parse_datetime(self, v):
        """解析创建时间为 datetime。支持 datetime 或 'YYYY-MM-DD'/'YYYY-MM-DD HH:MM:SS' 字符串。"""
        if isinstance(v, datetime):
            return v
        if isinstance(v, str):
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                try:
                    return datetime.strptime(v, fmt)
                except Exception:
                    pass
        return datetime.min

    def ensure_data_files(self):
        """确保所有必要的数据文件存在"""
        # 确保数据目录存在
        data_dirs = ['data', 'logs', 'uploads', 'web/uploads', 'web/templates']
        for dir_path in data_dirs:
            if not os.path.exists(dir_path):
                try:
                    os.makedirs(dir_path, exist_ok=True)
                except Exception as e:
                    print(f"创建目录 {dir_path} 失败：{e}")
        
        # 确保主数据文件存在
        if not os.path.exists(SAVE_FILE):
            self.create_empty_data_file()
            
        # 确保签证类型配置文件存在（避免启动时提示错误）
        visa_types_file = os.path.join(os.path.dirname(__file__), "visa_types.xlsx")
        if not os.path.exists(visa_types_file):
            self.create_visa_types_file()

    def create_visa_types_file(self):
        """创建签证类型配置文件"""
        try:
            if Workbook is None:
                print("openpyxl模块未安装，无法创建签证类型配置文件")
                return
                
            visa_types_file = os.path.join(os.path.dirname(__file__), "visa_types.xlsx")
            wb = Workbook()
            ws = wb.active
            ws.title = "签证类型配置"
            
            # 写入表头
            ws.cell(row=1, column=1, value="签证类型")
            ws.cell(row=1, column=2, value="资料清单")
            
            # 写入默认签证类型数据
            row_num = 2
            for visa_type, materials in VISA_MATERIALS.items():
                ws.cell(row=row_num, column=1, value=visa_type)
                ws.cell(row=row_num, column=2, value="\n".join(materials))
                row_num += 1
                
            # 设置列宽
            if get_column_letter:
                ws.column_dimensions['A'].width = 20
                ws.column_dimensions['B'].width = 50
                
            wb.save(visa_types_file)
            wb.close()
            print(f"已创建签证类型配置文件：{visa_types_file}")
        except Exception as e:
            print(f"创建签证类型配置文件失败：{e}")
            
    def ensure_materials_directory(self):
        """确保资料主目录存在"""
        try:
            if not os.path.exists(MATERIALS_DIR):
                os.makedirs(MATERIALS_DIR, exist_ok=True)
                print(f"已创建资料主目录：{MATERIALS_DIR}")
        except Exception as e:
            print(f"创建资料目录失败：{e}")
            CenteredMessageBox.showerror("错误", f"创建资料目录失败：{e}")

    def create_user_materials_folder(self, username):
        """为用户创建个人资料文件夹"""
        try:
# 确保根资料目录存在
            if not os.path.exists(MATERIALS_DIR):
                os.makedirs(MATERIALS_DIR, exist_ok=True)
                print(f"已创建根资料目录：{MATERIALS_DIR}")
            
            user_folder = os.path.join(MATERIALS_DIR, username)
            if not os.path.exists(user_folder):
                os.makedirs(user_folder, exist_ok=True)
                print(f"已为用户 {username} 创建资料文件夹：{user_folder}")
            return user_folder
        except Exception as e:
            print(f"创建用户资料文件夹失败：{e}")
            CenteredMessageBox.showerror("错误", f"创建资料文件夹失败：{e}")
            return None

    def open_user_materials_folder(self, username):
        """打开用户的个人资料文件夹"""
        try:
            print(f"准备打开用户 {username} 的资料文件夹")
            user_folder = os.path.join(MATERIALS_DIR, username)
            print(f"用户文件夹路径: {user_folder}")
            print(f"资料根目录: {MATERIALS_DIR}")
            
            if not os.path.exists(user_folder):
                print(f"用户文件夹不存在，尝试创建")
                user_folder = self.create_user_materials_folder(username)
                if not user_folder:
                    CenteredMessageBox.showwarning("提示", f"无法为用户 {username} 创建资料文件夹")
                    return

            # 确保路径存在
            if not os.path.exists(user_folder):
                print(f"错误：用户文件夹创建后仍不存在")
                CenteredMessageBox.showerror("错误", f"资料文件夹不存在：{user_folder}")
                return
                
            print(f"准备打开文件夹: {user_folder}")
            abs_path = os.path.abspath(user_folder)
            print(f"绝对路径: {abs_path}")

            # 根据操作系统打开文件夹
            system = platform.system()
            print(f"当前操作系统: {system}")
            if system == "Windows":
                # 使用绝对路径确保能正确打开
                # 使用explorer.exe打开文件夹，确保能正确处理中文路径
                print(f"使用Windows explorer打开文件夹")
                # 确保路径使用正确的分隔符
                abs_path = abs_path.replace("/", "\\")
                print(f"处理后的路径: {abs_path}")
                # 使用start命令而不是直接调用explorer，更可靠
                subprocess.run(f'start "" "{abs_path}"', shell=True)
            elif system == "Darwin":  # macOS
                print(f"使用macOS open命令打开文件夹")
                subprocess.run(["open", os.path.abspath(user_folder)])
            else:  # Linux
                print(f"使用Linux xdg-open命令打开文件夹")
                subprocess.run(["xdg-open", os.path.abspath(user_folder)])
                
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"无法打开资料文件夹：{e}\n路径：{user_folder}")

    def on_tree_double_click(self, event):
        """处理表格双击事件"""
        # 获取点击的列
        column = self.tree.identify_column(event.x)
        item = self.tree.identify_row(event.y)
        
        # 打印调试信息
        print(f"双击事件 - 列: {column}, 行: {item}")
        
        if not item:
            print("没有选中行，返回")
            return
            
        # 获取所有列的值
        values = self.tree.item(item, "values")
        print(f"行的所有值: {values}")
        
        # 检查每一列的索引
        column_map = {}
        for i, col_name in enumerate(["name", "visa_type", "sales", "status", "send_status", "send_date", "materials"]):
            col_index = f"#{i+1}"
            column_map[col_name] = col_index
            print(f"列 {col_name} 的索引是 {col_index}")
        
        # 确定资料列的索引
        materials_column = column_map.get("materials", "#7")
        print(f"资料列的索引是: {materials_column}")
        
        # 如果点击的是资料列
        if column == materials_column:
            print(f"点击了资料列 ({materials_column})")
            if values and len(values) > 0:
                username = values[0]  # 获取用户名
                print(f"获取到的用户名: {username}")
                print(f"准备调用 open_user_materials_folder 函数")
                self.open_user_materials_folder(username)
                print(f"open_user_materials_folder 函数调用完成")
                return
        else:
            print(f"点击的不是资料列，而是: {column}")
            print(f"资料列应该是: {materials_column}")
        
        # 如果双击其他列，选中该行
        self.tree.selection_set(item)
        self.on_guest_select(None)

    def create_empty_data_file(self):
        """创建空的数据文件，包含统计工作表和各签证类型工作表"""
        try:
            if Workbook is None:
                return False
            
            wb = Workbook()
            
            # 创建统计工作表
            stats_ws = wb.active
            stats_ws.title = "统计"
            
            # 统计工作表的表头
            stats_headers = ["统计项目", "数值", "百分比", "备注"]
            for col, header in enumerate(stats_headers, 1):
                cell = stats_ws.cell(row=1, column=col, value=header)
                if Font:
                    cell.font = Font(bold=True)
                if PatternFill:
                    cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            
            # 添加统计项目
            stats_items = [
                ["总客人数", 0, "100%", "所有客人总数"],
                ["资料齐全", 0, "0%", "资料完全齐全的客人数"],
                ["资料未齐全", 0, "0%", "资料不完整的客人数"],
                ["已送签", 0, "0%", "已送签的客人数"],
                ["已出签", 0, "0%", "已出签的客人数"],
                ["未送签", 0, "0%", "未送签的客人数"]
            ]
            
            for row, item in enumerate(stats_items, 2):
                for col, value in enumerate(item, 1):
                    stats_ws.cell(row=row, column=col, value=value)
            
            # 为每个签证类型创建工作表
            for visa_type in self.visa_types.keys():
                # 创建工作表，处理特殊字符
                sheet_name = visa_type.replace("/", "_").replace("\\", "_").replace("*", "_").replace("?", "_").replace(":", "_").replace("[", "_").replace("]", "_")
                if len(sheet_name) > 31:  # Excel工作表名称限制
                    sheet_name = sheet_name[:31]
                
                visa_ws = wb.create_sheet(title=sheet_name)
                
                # 创建表头
                headers = ["姓名", "销售", "送签状态", "送签日期", "创建时间", "资料完成度"]
                
                # 添加该签证类型的所有资料项目作为列
                # 首先使用默认的签证类型配置
                materials = self.visa_types[visa_type].copy()
                
                # 然后检查是否有客人自定义了资料清单，如果有则合并
                for name, guest_info in self.data.items():
                    if guest_info["签证类型"] == visa_type:
                        custom_materials = list(guest_info["资料状态"].keys())
                        # 添加客人自定义但不在默认列表中的资料项
                        for material in custom_materials:
                            if material not in materials:
                                materials.append(material)
                
                headers.extend(materials)
                
                # 写入表头
                for col, header in enumerate(headers, 1):
                    cell = visa_ws.cell(row=1, column=col, value=header)
                    if Font:
                        cell.font = Font(bold=True)
                    if PatternFill:
                        cell.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
                
                # 设置列宽
                if get_column_letter:
                    for col in range(1, len(headers) + 1):
                        column_letter = get_column_letter(col)
                        visa_ws.column_dimensions[column_letter].width = 15
            
            wb.save(SAVE_FILE)
            wb.close()
            return True
            
        except Exception as e:
            print(f"创建空数据文件失败：{str(e)}")
            return False

    def save_data(self):
        """保存数据到Excel文件，包含统计工作表和各签证类型工作表"""
        try:
            if Workbook is None:
                CenteredMessageBox.showerror("错误", "缺少openpyxl库，无法保存Excel文件")
                return False
            
            wb = Workbook()
            
            # 创建统计工作表
            stats_ws = wb.active
            stats_ws.title = "统计"
            
            # 计算统计数据
            total_count = len(self.data)
            complete_count = sum(1 for guest_info in self.data.values() 
                               if all(guest_info["资料状态"].values()))
            incomplete_count = total_count - complete_count
            sent_count = sum(1 for guest_info in self.data.values() 
                            if guest_info["送签状态"] in ["已送签", "已出签"])
            issued_count = sum(1 for guest_info in self.data.values() 
                              if guest_info["送签状态"] == "已出签")
            unsent_count = total_count - sent_count
            
            # 统计工作表的表头
            stats_headers = ["统计项目", "数值", "百分比", "备注"]
            for col, header in enumerate(stats_headers, 1):
                cell = stats_ws.cell(row=1, column=col, value=header)
                if Font:
                    cell.font = Font(bold=True)
                if PatternFill:
                    cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            
            # 添加统计数据
            stats_data = [
                ["总客人数", total_count, "100%", "所有客人总数"],
                ["资料齐全", complete_count, f"{complete_count/total_count*100:.1f}%" if total_count > 0 else "0%", "资料完全齐全的客人数"],
                ["资料未齐全", incomplete_count, f"{incomplete_count/total_count*100:.1f}%" if total_count > 0 else "0%", "资料不完整的客人数"],
                ["已送签", sent_count, f"{sent_count/total_count*100:.1f}%" if total_count > 0 else "0%", "已送签的客人数"],
                ["已出签", issued_count, f"{issued_count/total_count*100:.1f}%" if total_count > 0 else "0%", "已出签的客人数"],
                ["未送签", unsent_count, f"{unsent_count/total_count*100:.1f}%" if total_count > 0 else "0%", "未送签的客人数"]
            ]
            
            for row, item in enumerate(stats_data, 2):
                for col, value in enumerate(item, 1):
                    stats_ws.cell(row=row, column=col, value=value)
            
            # 按签证类型统计
            visa_stats = {}
            for guest_info in self.data.values():
                visa_type = guest_info["签证类型"]
                if visa_type not in visa_stats:
                    visa_stats[visa_type] = 0
                visa_stats[visa_type] += 1
            
            # 添加签证类型统计
            row_num = len(stats_data) + 3
            stats_ws.cell(row=row_num, column=1, value="按签证类型统计：").font = Font(bold=True) if Font else None
            row_num += 1
            
            for visa_type, count in visa_stats.items():
                percentage = f"{count/total_count*100:.1f}%" if total_count > 0 else "0%"
                stats_ws.cell(row=row_num, column=1, value=visa_type)
                stats_ws.cell(row=row_num, column=2, value=count)
                stats_ws.cell(row=row_num, column=3, value=percentage)
                stats_ws.cell(row=row_num, column=4, value=f"{visa_type}类型客人数")
                row_num += 1
            
            # 为每个签证类型创建工作表
            for visa_type in self.visa_types.keys():
                # 创建工作表，处理特殊字符
                sheet_name = visa_type.replace("/", "_").replace("\\", "_").replace("*", "_").replace("?", "_").replace(":", "_").replace("[", "_").replace("]", "_")
                if len(sheet_name) > 31:  # Excel工作表名称限制
                    sheet_name = sheet_name[:31]
                
                visa_ws = wb.create_sheet(title=sheet_name)
                
                # 创建表头
                headers = ["姓名", "销售", "送签状态", "送签日期", "创建时间", "资料完成度"]
                
                # 添加该签证类型的所有资料项目作为列
                # 首先使用默认的签证类型配置
                materials = self.visa_types[visa_type].copy()
                
                # 然后检查是否有客人自定义了资料清单，如果有则合并
                for name, guest_info in self.data.items():
                    if guest_info["签证类型"] == visa_type:
                        custom_materials = list(guest_info["资料状态"].keys())
                        # 添加客人自定义但不在默认列表中的资料项
                        for material in custom_materials:
                            if material not in materials:
                                materials.append(material)
                
                headers.extend(materials)
                
                # 写入表头
                for col, header in enumerate(headers, 1):
                    cell = visa_ws.cell(row=1, column=col, value=header)
                    if Font:
                        cell.font = Font(bold=True)
                    if PatternFill:
                        cell.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
                
                # 写入该签证类型的客人数据
                row_num = 2
                for name, guest_info in self.data.items():
                    if guest_info["签证类型"] == visa_type:
                        visa_ws.cell(row=row_num, column=1, value=name)
                        visa_ws.cell(row=row_num, column=2, value=guest_info["销售"])
                        visa_ws.cell(row=row_num, column=3, value=guest_info["送签状态"])
                        visa_ws.cell(row=row_num, column=4, value=guest_info["送签日期"])
                        visa_ws.cell(row=row_num, column=5, value=guest_info["创建时间"])
                        
                        # 计算资料完成度
                        total_materials = len(guest_info["资料状态"])
                        completed_materials = sum(1 for status in guest_info["资料状态"].values() if status)
                        completion_rate = f"{completed_materials}/{total_materials} ({completed_materials/total_materials*100:.1f}%)" if total_materials > 0 else "0/0 (0%)"
                        visa_ws.cell(row=row_num, column=6, value=completion_rate)
                        
                        # 写入资料状态
                        for col, material in enumerate(materials, 7):
                            status = guest_info["资料状态"].get(material, False)
                            cell = visa_ws.cell(row=row_num, column=col, value="✓" if status else "✗")
                            if PatternFill:
                                if status:
                                    cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # 绿色
                                else:
                                    cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # 红色
                        
                        row_num += 1
                
                # 设置列宽
                if get_column_letter:
                    for col in range(1, len(headers) + 1):
                        column_letter = get_column_letter(col)
                        visa_ws.column_dimensions[column_letter].width = 15
            
            wb.save(SAVE_FILE)
            wb.close()
            return True
            
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"保存数据失败：{str(e)}")
            return False

    def save_visa_types_to_excel(self):
        """保存签证类型配置到Excel文件"""
        try:
            # 使用主数据文件保存签证类型配置
            if not os.path.exists(SAVE_FILE):
                self.create_empty_data_file()
            visa_types_file = SAVE_FILE
            
            if Workbook is None:
                return False
            
            # 加载现有的工作簿，如果不存在则创建新的
            try:
                wb = load_workbook(visa_types_file)
            except:
                wb = Workbook()
                # 删除默认创建的工作表
                if "Sheet" in wb.sheetnames:
                    wb.remove(wb["Sheet"])
            
            # 如果签证类型配置工作表已存在，则删除它
            if "签证类型配置" in wb.sheetnames:
                wb.remove(wb["签证类型配置"])
            
            # 创建新的签证类型配置工作表
            ws = wb.create_sheet(title="签证类型配置")
            
            # 写入表头
            ws.cell(row=1, column=1, value="签证类型")
            ws.cell(row=1, column=2, value="资料清单")
            
            # 写入签证类型数据
            row_num = 2
            for visa_type, materials in self.visa_types.items():
                ws.cell(row=row_num, column=1, value=visa_type)
                ws.cell(row=row_num, column=2, value="\n".join(materials))
                row_num += 1
            
            # 设置列宽
            if get_column_letter:
                ws.column_dimensions['A'].width = 20
                ws.column_dimensions['B'].width = 50
            
            wb.save(visa_types_file)
            wb.close()
            return True
        except Exception as e:
            print(f"保存签证类型配置失败：{e}")
            return False
            
    def write_visa_type_to_code(self, visa_type, materials):
        """
        将签证类型写入程序代码中（新增或更新）
        
        参数:
            visa_type: 签证类型名称
            materials: 资料清单列表
            
        返回:
            bool: 操作是否成功
        """
        try:
            # 获取当前文件路径
            file_path = os.path.abspath(__file__)
            
            # 读取文件内容
            with open(file_path, 'r', encoding='utf-8') as f:
                lines = f.readlines()
            
            # 查找VISA_MATERIALS字典的结束位置
            visa_materials_end = -1
            in_visa_materials = False
            brace_count = 0
            
            for i, line in enumerate(lines):
                # 查找VISA_MATERIALS字典的开始
                if "VISA_MATERIALS = {" in line and not in_visa_materials:
                    in_visa_materials = True
                    brace_count = 1
                    continue
                
                # 在VISA_MATERIALS字典内计算括号数量
                if in_visa_materials:
                    brace_count += line.count("{")
                    brace_count -= line.count("}")
                    
                    # 当括号计数归零时，找到字典结束位置
                    if brace_count == 0:
                        visa_materials_end = i
                        break
            
            if visa_materials_end == -1:
                print("错误：无法找到VISA_MATERIALS字典的结束位置")
                return False
            
            # 检查签证类型是否已存在
            visa_type_exists = False
            visa_type_start = -1
            visa_type_end = -1
            
            for i, line in enumerate(lines):
                if i > visa_materials_end:
                    break
                if f'"{visa_type}"' in line and ': [' in line:
                    visa_type_exists = True
                    visa_type_start = i
                    # 找到签证类型的结束位置
                    bracket_count = 0
                    for j in range(i, visa_materials_end + 1):
                        bracket_count += lines[j].count("[")
                        bracket_count -= lines[j].count("]")
                        if bracket_count == 0:
                            visa_type_end = j
                            break
                    break

            # 准备要插入的新签证类型内容
            new_visa_type_lines = [
                f'    "{visa_type}": [\n',
            ]
            
            # 添加资料清单项
            for material in materials:
                # 正确处理引号，确保不会破坏Python语法
                material_escaped = material.replace('"', '\\"')
                new_visa_type_lines.append(f'        "{material_escaped}",\n')
            
            # 添加结束括号和逗号
            new_visa_type_lines.append("    ],\n")
            
            # 根据签证类型是否已存在来决定是新增还是更新
            if visa_type_exists:
                # 更新已存在的签证类型
                # 删除旧的签证类型定义
                del lines[visa_type_start:visa_type_end+1]
                # 在原位置插入新的签证类型定义
                lines[visa_type_start:visa_type_start] = new_visa_type_lines
            else:
                # 添加新的签证类型
                # 在VISA_MATERIALS字典结束前插入新签证类型
                # 找到最后一个签证类型的结束位置
                last_visa_type_end = visa_materials_end - 1
                while last_visa_type_end > 0:
                    if lines[last_visa_type_end].strip() == "],":
                        break
                    last_visa_type_end -= 1

                # 如果找到了最后一个签证类型的结束位置，在该位置后插入新签证类型
                if last_visa_type_end > 0:
                    lines[last_visa_type_end+1:last_visa_type_end+1] = new_visa_type_lines
                else:
                    # 如果没找到，则在字典结束前插入
                    lines[visa_materials_end:visa_materials_end] = new_visa_type_lines
            
            # 创建备份文件
            backup_path = file_path + '.bak'
            with open(backup_path, 'w', encoding='utf-8') as f:
                f.writelines(lines)
            
            # 验证语法是否正确
            try:
                compile(''.join(lines), file_path, 'exec')
            except SyntaxError as e:
                print(f"语法错误：{e}")
                return False
            
            # 写回文件
            with open(file_path, 'w', encoding='utf-8') as f:
                f.writelines(lines)
            
            return True
            
        except Exception as e:
            print(f"写入签证类型到代码失败：{e}")
            return False
            
    def remove_visa_type_from_code(self, visa_type):
        """
        从程序代码中删除指定的签证类型
        
        参数:
            visa_type: 要删除的签证类型名称
            
        返回:
            bool: 操作是否成功
        """
        try:
            # 获取当前文件路径
            file_path = os.path.abspath(__file__)
            
            # 读取文件内容
            with open(file_path, 'r', encoding='utf-8') as f:
                lines = f.readlines()
            
            # 查找签证类型的开始和结束位置
            visa_type_start = -1
            visa_type_end = -1
            
            # 查找签证类型开始位置
            for i, line in enumerate(lines):
                if f'"{visa_type}"' in line and ': [' in line:
                    visa_type_start = i
                    break
            
            if visa_type_start == -1:
                print(f"错误：无法找到签证类型 {visa_type}")
                return False
            
            # 查找签证类型结束位置（找到对应的"]"）
            bracket_count = 0
            for i in range(visa_type_start, len(lines)):
                line = lines[i]
                if ': [' in line:
                    bracket_count = 1
                elif bracket_count > 0:
                    bracket_count += line.count("[")
                    bracket_count -= line.count("]")
                    if bracket_count == 0:
                        visa_type_end = i
                        break
                
            if visa_type_end == -1:
                print(f"错误：无法找到签证类型 {visa_type} 的结束位置")
                return False
            
            # 删除签证类型定义（包括结束的逗号）
            if visa_type_end + 1 < len(lines) and lines[visa_type_end + 1].strip() == ",":
                del lines[visa_type_start:visa_type_end + 2]
            else:
                del lines[visa_type_start:visa_type_end + 1]
            
            # 如果删除的是最后一个签证类型，需要确保前一个签证类型没有多余的逗号
            if visa_type_start > 0 and visa_type_start < len(lines):
                prev_line = lines[visa_type_start - 1]
                if prev_line.strip().endswith("],") and (visa_type_start >= len(lines) or not lines[visa_type_start].strip().startswith('"')):
                    # 前一行是签证类型的结束，且当前行不是新的签证类型开始
                    lines[visa_type_start - 1] = prev_line.rstrip().rstrip(',') + '\n'
            
            # 创建备份文件
            backup_path = file_path + '.bak'
            with open(backup_path, 'w', encoding='utf-8') as f:
                f.writelines(lines)
            
            # 验证语法是否正确
            try:
                compile(''.join(lines), file_path, 'exec')
            except SyntaxError as e:
                print(f"语法错误：{e}")
                return False
            
            # 写回文件
            with open(file_path, 'w', encoding='utf-8') as f:
                f.writelines(lines)
            
            return True
            
        except Exception as e:
            print(f"从代码中删除签证类型失败：{e}")
            return False

    def load_visa_types_from_excel(self):
        """从Excel文件加载签证类型配置"""
        try:
            # 使用主数据文件加载签证类型配置
            visa_types_file = SAVE_FILE
            
            if not os.path.exists(visa_types_file):
                print("数据文件不存在，使用默认配置")
                if Workbook is None:
                    print("openpyxl模块未安装，无法加载签证类型配置")
                    return
                
            wb = load_workbook(visa_types_file)
            if "签证类型配置" not in wb.sheetnames:
                # 不显示错误提示，直接使用默认配置
                wb.close()
                return
                
            ws = wb["签证类型配置"]
            
            # 从第2行开始读取数据（第1行是表头）
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] and row[1]:  # 确保签证类型和资料清单都存在
                    visa_type = str(row[0]).strip()
                    materials_str = str(row[1]).strip()
                    if materials_str:
                        # 将多行资料清单分割为列表
                        materials = [material.strip() for material in materials_str.split('\n') if material.strip()]
                        if materials:  # 确保材料列表不为空
                            self.visa_types[visa_type] = materials
                            print(f"加载签证类型：{visa_type}，资料数量：{len(materials)}")
            
            wb.close()
            print(f"签证类型配置加载完成，总计：{len(self.visa_types)}种类型")
            
        except Exception as e:
            print(f"加载签证类型配置失败：{e}")

    def customize_materials(self):
        """定制资料清单"""
        guest_name = self.current_guest_name
        if not guest_name:
            CenteredMessageBox.showwarning("警告", "请先选择客人")
            return
            
        # 其他代码保持不变...

    def add_guest(self):
        """
        添加新客人到系统中
        
        功能:
            - 验证输入的客人姓名
            - 处理重复姓名（自动添加序号）
            - 创建客人个人资料文件夹
            - 初始化客人资料状态
            - 保存数据并刷新界面
        """
        # 确保数据文件存在
        if not os.path.exists(SAVE_FILE):
            self.create_empty_data_file()
        
        original_name = self.name_entry.get().strip()
        if original_name == "客人姓名" or not original_name:
            CenteredMessageBox.showwarning("警告", "请输入客人姓名！")
            return
        
        visa_type = self.visa_var.get()
        sales = self.sales_entry.get().strip()
        if sales == "销售":
            sales = ""
        
        # 处理重复姓名，自动添加序号
        name = original_name
        counter = 2
        while name in self.data:
            name = f"{original_name}({counter})"
            counter += 1
        
        # 如果姓名被修改（添加了序号），给出提示
        if name != original_name:
            CenteredMessageBox.showinfo("提示", f"姓名 '{original_name}' 已存在，已自动调整为 '{name}'")
        
        # 为新用户创建个人资料文件夹
        self.create_user_materials_folder(name)
        
        # 初始化资料状态，【】括号内的内容不作为资料项
        materials = self.visa_types.get(visa_type, [])
        material_status = {}
        for material in materials:
            # 检查是否是【】括号内的内容
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容不计入资料状态
                continue
            material_status[material] = False

        self.data[name] = {
            "签证类型": visa_type,
            "资料状态": material_status,
            "送签状态": "未送签",
            "送签日期": "",
            "销售": sales,
            "创建时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        
        self.save_data()  # 自动保存数据
        self.refresh_guest_list()
        
        # 清空输入框并恢复占位符
        self.name_entry.delete(0, tk.END)
        self.name_entry.insert(0, "客人姓名")
        self.name_entry.configure(foreground="gray")
        
        self.sales_entry.delete(0, tk.END)
        self.sales_entry.insert(0, "销售")
        self.sales_entry.configure(foreground="gray")

    def refresh_guest_list(self):
        """刷新客人列表（已取消的排到最底下，其他按创建时间倒序）"""
        # 清空现有列表
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # 分离已取消和其他状态的客人
        cancelled_guests = []
        other_guests = []
        
        for name, guest_info in self.data.items():
            if guest_info.get("送签状态") == "已取消":
                cancelled_guests.append((name, guest_info))
            else:
                other_guests.append((name, guest_info))
        
        # 其他客人按创建时间倒序排列
        other_guests.sort(
            key=lambda kv: self._parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        
        # 已取消的客人也按创建时间倒序排列
        cancelled_guests.sort(
            key=lambda kv: self._parse_datetime(kv[1].get("创建时间")),
            reverse=True
        )
        
        # 先添加其他客人，再添加已取消的客人
        for name, guest_info in other_guests:
            self.add_guest_to_tree(name, guest_info)
        
        for name, guest_info in cancelled_guests:
            self.add_guest_to_tree(name, guest_info)

    def on_guest_select(self, event):
        """客人选择事件"""
        selection = self.tree.selection()
        if selection:
            item = selection[0]
            name = self.tree.item(item, "values")[0]
            self.show_guest_detail(name)

    def show_guest_detail(self, name):
        """显示客人详情"""
        # 清空材料内容区域
        for widget in self.materials_content.winfo_children():
            widget.destroy()

        if name not in self.data:
            ttk.Label(
                self.materials_content, text="客人信息不存在", font=("方正公文小标宋", 10)
            ).pack(expand=True)
            self.clear_missing_materials()
            self.clear_basic_info()
            return

        guest_info = self.data[name]
        self.current_guest_name = name
        self.update_basic_info(name)

        # 创建滚动区域
        canvas = tk.Canvas(self.materials_content, bg="white", highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.materials_content, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="white")

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        canvas.configure(yscrollcommand=scrollbar.set)

        window_id = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        # 显示资料清单
        self.checkbuttons = []

        # 获取客人自定义的资料清单，如果没有则使用默认的签证类型资料清单
        all_materials = list(guest_info["资料状态"].keys())
        if not all_materials:
            all_materials = self.visa_types.get(guest_info["签证类型"], [])

        for material in all_materials:
            # 检查是否是【】括号内的内容
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容显示为普通文本
                label = tk.Label(
                    scrollable_frame,
                    text=material,
                    bg="white",
                    anchor="w",
                    font=("方正公文小标宋", 10),
                    fg="gray"  # 使用灰色文本以区分
                )
                label.pack(fill="x", anchor=tk.W, padx=10, pady=3)
            else:
                # 普通资料项显示为复选框
                var = tk.BooleanVar(value=guest_info["资料状态"].get(material, False))
                # 使用优化的更新函数，减少界面刷新
                def on_check_changed(mat=material, v=var):
                    # 使用after延迟执行，避免界面闪烁
                    if hasattr(self, "_material_update_after"):
                        self.root.after_cancel(self._material_update_after)
                    self._material_update_after = self.root.after(50, lambda: self.update_material(name, mat, v.get()))
                    
                cb = tk.Checkbutton(
                    scrollable_frame,
                    text=material,
                    variable=var,
                    bg="white",
                    anchor="w",
                    font=("方正公文小标宋", 10),
                    command=on_check_changed,
                )
                cb.pack(fill="x", anchor=tk.W, padx=10, pady=3)
                self.checkbuttons.append((cb, var))

        # 更新滚动区域
        def update_scrollregion():
            # 控件可能已销毁，增加存活性检查
            try:
                if not (canvas.winfo_exists() and scrollable_frame.winfo_exists()):
                    return
            except Exception:
                return
            # 移除不必要的update_idletasks调用，减少界面刷新
            # scrollable_frame.update_idletasks()
            try:
                bbox = canvas.bbox("all")
            except Exception:
                return
            if bbox:
                try:
                    # 只在滚动区域确实需要更新时才更新
                    current_region = canvas.cget("scrollregion")
                    if current_region != str(bbox):
                        canvas.configure(scrollregion=bbox)
                except Exception:
                    pass
            try:
                if canvas.winfo_width() > 1:
                    canvas.itemconfig(window_id, width=canvas.winfo_width())
            except Exception:
                pass

        # 绑定滚动事件
        def on_frame_configure(event):
            try:
                if not canvas.winfo_exists():
                    return
                bbox = canvas.bbox("all")
                if bbox:
                    canvas.configure(scrollregion=bbox)
            except Exception:
                pass

        def on_canvas_configure(event):
            try:
                if not canvas.winfo_exists():
                    return
                canvas.itemconfig(window_id, width=event.width)
            except Exception:
                pass

        scrollable_frame.bind("<Configure>", on_frame_configure)
        canvas.bind("<Configure>", on_canvas_configure)

        # 减少滚动区域更新次数，避免闪烁
        update_scrollregion()
        # 移除额外的延迟更新，减少界面刷新
        
        # 同时显示缺少的资料
        self.show_missing_materials(name)

    def update_basic_info(self, name):
        """更新左侧基础资料区域"""
        if not hasattr(self, "basic_info_content"):
            return
        for w in self.basic_info_content.winfo_children():
            w.destroy()
        if name not in self.data:
            self.basic_info_label = ttk.Label(
                self.basic_info_content,
                text="请选择客人查看基础资料",
                font=("方正公文小标宋", 10),
                foreground="gray",
            )
            self.basic_info_label.pack(pady=20)
            return
        info = self.data[name]
        # 创建时间仅显示到"年月日"
        created_full = info.get("创建时间", "") or ""
        created_date = created_full.split(" ")[0] if created_full else ""
        rows = [
            ("姓名", name),
            ("签证类型", info.get("签证类型", "")),
            ("销售", info.get("销售", "")),
            ("创建时间", created_date),
        ]
        for label, value in rows:
            row = ttk.Frame(self.basic_info_content)
            row.pack(fill=tk.X, pady=2)
            ttk.Label(row, text=f"{label}：", width=8, anchor=tk.W, font=("方正公文小标宋", 9)).pack(side=tk.LEFT)
            ttk.Label(row, text=(value or "-"), anchor=tk.W, font=("方正公文小标宋", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)

    def clear_basic_info(self):
        """清空左侧基础资料区域"""
        if not hasattr(self, "basic_info_content"):
            return
        for w in self.basic_info_content.winfo_children():
            w.destroy()
        self.basic_info_label = ttk.Label(
            self.basic_info_content,
            text="请选择客人查看基础资料",
            font=("方正公文小标宋", 10),
            foreground="gray",
        )
        self.basic_info_label.pack(pady=20)

    def update_material(self, name, material, status):
        """更新资料状态"""
        if name in self.data:
            self.data[name]["资料状态"][material] = status
            
            # 延迟保存数据，减少频繁IO操作
            if hasattr(self, "_save_data_after"):
                self.root.after_cancel(self._save_data_after)
            self._save_data_after = self.root.after(500, self.save_data)
            # 不再刷新整个列表，只更新当前选中项
            # self.refresh_guest_list()
            
            # 只更新当前选中行的资料完成度
            selection = self.tree.selection()
            if selection:
                item = selection[0]
                values = list(self.tree.item(item, "values"))
                if values and values[0] == name:
                    # 计算新的完成度
                    guest_info = self.data[name]
                    total_materials = len(guest_info["资料状态"])
                    completed_materials = sum(1 for s in guest_info["资料状态"].values() if s)
                    completion_rate = f"{completed_materials}/{total_materials} ({completed_materials/total_materials*100:.1f}%)" if total_materials > 0 else "0/0 (0%)"
                    
                    # 保持资料列为"打开资料"，不显示完成度
                    # values[6]是资料列，应该始终显示"打开资料"
            
            # 延迟更新缺少资料显示，减少频繁刷新
            if hasattr(self, "_missing_materials_update_after"):
                self.missing_content.after_cancel(self._missing_materials_update_after)
            self._missing_materials_update_after = self.missing_content.after(300, lambda: self.show_missing_materials(name))
            
            # 移除不必要的选中状态保持，减少界面刷新
            # 当前项已经是选中状态，无需重复设置

    def copy_materials(self, name):
        """复制资料清单"""
        if name not in self.data:
            return
        
        guest_info = self.data[name]
        lines = [f"客人：{name}", f"签证类型：{guest_info['签证类型']}", "", "资料清单："]
        
        # 获取客人自定义的资料清单，如果没有则使用默认的签证类型资料清单
        all_materials = list(guest_info["资料状态"].keys())
        if not all_materials:
            all_materials = self.visa_types.get(guest_info['签证类型'], [])

        for material in all_materials:
            # 检查是否是【】括号内的内容，如果是则跳过不复制
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容不复制，直接跳过
                continue
            else:
                # 普通资料项显示勾选状态
                status = guest_info["资料状态"].get(material, False)
                check_mark = "✓" if status else "□"
                lines.append(f"{check_mark} {material}")
        
        text = "\n".join(lines)
        
        if pyperclip:
            pyperclip.copy(text)
        else:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
        
        CenteredMessageBox.showinfo("成功", "资料清单已复制到剪贴板")

    def copy_missing_materials(self, name):
        """复制缺失的资料清单"""
        if name not in self.data:
            return
        
        guest_info = self.data[name]
        missing_materials = []
        
        # 找出缺失的资料
        for material, status in guest_info["资料状态"].items():
            if not status:  # 未完成的资料
                # 跳过【】括号内的内容
                if not (material.startswith('【') and material.endswith('】')):
                    missing_materials.append(material)
        
        if not missing_materials:
            CenteredMessageBox.showinfo("提示", "所有资料都已齐全，没有缺失的资料")
            return
        
        lines = [f"客人：{name}", f"签证类型：{guest_info['签证类型']}", "", "缺失的资料清单："]
        for i, material in enumerate(missing_materials, 1):
            lines.append(f"{i}. {material}")
        
        text = "\n".join(lines)
        
        if pyperclip:
            pyperclip.copy(text)
        else:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
        
        CenteredMessageBox.showinfo("成功", "缺失的资料清单已复制到剪贴板")

    def create_editable_widgets(self):
        """创建可编辑的下拉框和日期输入框"""
        # 送签状态下拉框
        self.status_combobox = ttk.Combobox(
            self.root,
            values=["未送签", "已送签", "已出签", "已取消"],
            state="readonly",
            font=("方正公文小标宋", 9),
            width=15
        )
        self.status_combobox.bind("<<ComboboxSelected>>", self.on_status_change)
        self.status_combobox.bind("<FocusOut>", lambda e: self.hide_edit_widgets())
        
        # 签证类型下拉框
        self.visa_type_combobox = ttk.Combobox(
            self.root,
            values=list(self.visa_types.keys()),
            state="readonly",
            font=("方正公文小标宋", 9),
            width=15
        )
        self.visa_type_combobox.bind("<<ComboboxSelected>>", self.on_visa_type_change)
        self.visa_type_combobox.bind("<FocusOut>", lambda e: self.hide_edit_widgets())
        
        # 送签日期输入框
        self.date_entry = ttk.Entry(self.root, font=("方正公文小标宋", 9), width=100)
        vcmd = (self.root.register(self.validate_date_input), "%P", "%S", "%d")
        self.date_entry.configure(validate="key", validatecommand=vcmd)
        self.date_entry.bind("<Return>", self.on_date_change)
        self.date_entry.bind("<FocusOut>", self.on_date_change)
        
        # 绑定表格单击事件
        self.tree.bind("<Button-1>", self.on_cell_click)
        self.tree.bind("<Double-1>", self.on_cell_double_click)
        try:
            self.root.bind("<Button-1>", self.on_global_click, add="+")
        except Exception:
            pass
        
        # 当前编辑的项目
        self.editing_item = None
        self.editing_column = None

    def on_cell_double_click(self, event):
        """处理表格单元格双击事件"""
        item = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        
        if not item or not column:
            return
            
        column_name = self.tree.heading(column)["text"]
        
        selection = self.tree.selection()
        if not selection or item != selection[0]:
            return
            
        if column_name == "签证类型":
            self.start_edit_cell(item, column, column_name)
        elif column_name == "签证状态":
            self.start_edit_cell(item, column, column_name)
        elif column_name == "送签日期":
            values = self.tree.item(item, "values")
            if len(values) > 4 and values[4] == "已送签":
                self.start_edit_cell(item, column, column_name)
        elif column_name == "资料":
            # 处理资料列的双击事件
            values = self.tree.item(item, "values")
            if values and len(values) > 0:
                username = values[0]  # 获取用户名
                print(f"双击资料列，获取到的用户名: {username}")
                self.open_user_materials_folder(username)

    def start_edit_cell(self, item, column, column_name):
        """开始编辑单元格"""
        self.hide_edit_widgets()
        
        bbox = self.tree.bbox(item, column)
        if not bbox:
            return
        
        x, y, width, height = bbox
        values = self.tree.item(item, "values")
        name = values[0]
        
        adjusted_width = width - 10
        
        if column_name == "签证类型":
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
            if values[4] != "已送签":
                return
            self.editing_item = item
            self.editing_column = "send_date"
            
            entry_width = adjusted_width
            self.date_entry.place(in_=self.tree, x=x, y=y, width=entry_width, height=height)
            self.date_entry.delete(0, tk.END)
            self.date_entry.insert(0, values[5])
            self.date_entry.focus()
            self.date_entry.select_range(0, tk.END)

    def on_cell_click(self, event):
        """处理表格单元格单击事件"""
        self.hide_edit_widgets()

    def on_global_click(self, event):
        """全局点击事件"""
        try:
            if not getattr(self, 'editing_item', None):
                return
            target = event.widget
            keep_widgets = {
                getattr(self, 'status_combobox', None),
                getattr(self, 'visa_type_combobox', None),
                getattr(self, 'date_entry', None),
                getattr(self, 'tree', None),
            }
            if target in keep_widgets:
                return
            self.hide_edit_widgets()
        except Exception:
            self.hide_edit_widgets()

    def on_visa_type_change(self, event=None):
        """签证类型改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if not selection:
                self.hide_edit_widgets()
                return
            
            item = selection[0]
            values = list(self.tree.item(item, "values"))
            name = values[0]
            
            new_visa_type = self.visa_type_combobox.get()
            
            if name in self.data:
                old_visa_type = self.data[name]["签证类型"]
                self.data[name]["签证类型"] = new_visa_type
                
                if new_visa_type != old_visa_type:
                    new_materials = self.visa_types.get(new_visa_type, [])
                    current_status = self.data[name]["资料状态"]
                    
                    new_status = {}
                    for material in new_materials:
                        new_status[material] = current_status.get(material, False)
                    
                    self.data[name]["资料状态"] = new_status
        else:
            new_visa_type = self.visa_type_combobox.get()
            values = list(self.tree.item(self.editing_item, "values"))
            name = values[0]
            
            if name in self.data:
                old_visa_type = self.data[name]["签证类型"]
                self.data[name]["签证类型"] = new_visa_type
                
                if new_visa_type != old_visa_type:
                    new_materials = self.visa_types.get(new_visa_type, [])
                    current_status = self.data[name]["资料状态"]
                    
                    new_status = {}
                    for material in new_materials:
                        new_status[material] = current_status.get(material, False)
                    
                    self.data[name]["资料状态"] = new_status
        
        self.save_data()
        self.refresh_guest_list()
        self.hide_edit_widgets()
        
        # 保持选中状态并更新详情显示
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values and values[0] == name:
                self.tree.selection_set(item)
                break
        
        if self.current_guest_name == name:
            self.show_guest_detail(name)
            self.show_missing_materials(name)

    def on_status_change(self, event=None):
        """送签状态改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if not selection:
                self.hide_edit_widgets()
                return
            
            item = selection[0]
            values = list(self.tree.item(item, "values"))
            name = values[0]
            
            new_status = self.status_combobox.get()
            
            if name in self.data:
                self.data[name]["送签状态"] = new_status
                
                if new_status in ["已送签", "已出签"] and not self.data[name]["送签日期"]:
                    self.data[name]["送签日期"] = datetime.now().strftime("%Y-%m-%d")
        else:
            new_status = self.status_combobox.get()
            values = list(self.tree.item(self.editing_item, "values"))
            name = values[0]
            
            if name in self.data:
                self.data[name]["送签状态"] = new_status
                
                if new_status in ["已送签", "已出签"] and not self.data[name]["送签日期"]:
                    self.data[name]["送签日期"] = datetime.now().strftime("%Y-%m-%d")
                    self.date_entry.delete(0, tk.END)
                    self.date_entry.insert(0, self.data[name]["送签日期"])
        
        self.save_data()
        self.refresh_guest_list()
        self.hide_edit_widgets()
        
        # 保持选中状态
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values and values[0] == name:
                self.tree.selection_set(item)
                break

    def validate_date_input(self, proposed, inserted, action):
        """键入校验：仅允许 YYYY-MM-DD 格式"""
        if action != '1':
            return True
        if proposed is None:
            return True
        if len(proposed) > 10:
            return False
        for ch in proposed:
            if not (ch.isdigit() or ch == '-'):
                return False
        if len(proposed) > 4 and proposed[4] != '-':
            return False
        if len(proposed) > 7 and proposed[7] != '-':
            return False
        for i, ch in enumerate(proposed):
            if i in (4, 7):
                continue
            if not ch.isdigit():
                return False
        return True

    def on_date_change(self, event=None):
        """送签日期改变事件"""
        if not self.editing_item:
            selection = self.tree.selection()
            if selection:
                self.editing_item = selection[0]
            else:
                return
        
        new_date = self.date_entry.get().strip()
        values = list(self.tree.item(self.editing_item, "values"))
        name = values[0]
        
        if new_date:
            try:
                datetime.strptime(new_date, "%Y-%m-%d")
            except ValueError:
                CenteredMessageBox.showerror("错误", "日期格式错误，请使用 YYYY-MM-DD 格式")
                return
        
        if name in self.data:
            if self.data[name].get("送签状态") == "已送签":
                self.data[name]["送签日期"] = new_date

            status_now = self.data[name].get("送签状态", "")
            if status_now == "已出签":
                display_send = "已出签"
            elif status_now == "已送签":
                display_send = new_date
            else:
                display_send = ""
            try:
                self.tree.set(self.editing_item, "#6", display_send)
            except Exception:
                pass
            try:
                row_vals = list(self.tree.item(self.editing_item, "values"))
                if len(row_vals) >= 6:
                    row_vals[5] = display_send
                    self.tree.item(self.editing_item, values=tuple(row_vals))
            except Exception:
                pass
        
        self.save_data()
        self.refresh_guest_list()
        self.hide_edit_widgets()
        
        # 保持选中状态
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values and values[0] == name:
                self.tree.selection_set(item)
                break

    def hide_edit_widgets(self):
        """隐藏编辑控件"""
        self.status_combobox.place_forget()
        if hasattr(self, 'visa_type_combobox'):
            self.visa_type_combobox.place_forget()
        self.date_entry.place_forget()
        self.editing_item = None
        self.editing_column = None

    def manage_visa_types(self):
        """
        打开签证类型管理窗口
        
        功能:
            - 创建签证类型管理界面
            - 显示现有签证类型列表
            - 提供添加、删除和编辑签证类型的功能
            - 管理各签证类型的资料清单
        """
        visa_window = tk.Toplevel(self.root)
        visa_window.title("签证类型管理")
        visa_window.geometry("800x600")
        visa_window.resizable(True, True)
        # 设置窗口为临时窗口，保持在主程序之上
        visa_window.transient(self.root)
        visa_window.grab_set()  # 模态窗口，强制焦点
        
        # 计算窗口居中位置
        window_width = 800
        window_height = 600
        screen_width = visa_window.winfo_screenwidth()
        screen_height = visa_window.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        visa_window.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        main_frame = ttk.Frame(visa_window, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 左侧：签证类型列表
        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        ttk.Label(left_frame, text="签证类型列表：", font=("方正公文小标宋", 10)).pack(anchor=tk.W)
        
        # 签证类型列表框
        visa_listbox_frame = ttk.Frame(left_frame)
        visa_listbox_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 10))
        
        visa_scrollbar = ttk.Scrollbar(visa_listbox_frame)
        visa_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 创建自定义Listbox控件类，防止失去选择状态
        class CustomListbox(tk.Listbox):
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
        
        # 使用自定义Listbox控件
        self.visa_listbox = CustomListbox(
            visa_listbox_frame,
            font=("方正公文小标宋", 10),
            yscrollcommand=visa_scrollbar.set,
            width=30
        )
        self.visa_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        visa_scrollbar.config(command=self.visa_listbox.yview)
        
        # 填充签证类型列表
        for visa_type in self.visa_types.keys():
            self.visa_listbox.insert(tk.END, visa_type)
        
        # 绑定选择事件
        self.visa_listbox.bind("<<ListboxSelect>>", self.on_visa_select)
        
        # 绑定其他可能导致失焦的事件
        self.visa_listbox.bind("<FocusOut>", lambda e: self._restore_listbox_selection())
        
        # 左侧按钮
        left_button_frame = ttk.Frame(left_frame)
        left_button_frame.pack(fill=tk.X)
        
        ttk.Button(left_button_frame, text="新增签证类型", command=self.add_visa_type).pack(fill=tk.X, pady=2)
        ttk.Button(left_button_frame, text="删除选中类型", command=self.delete_visa_type).pack(fill=tk.X, pady=2)
        
        # 右侧：资料清单编辑
        right_frame = ttk.Frame(main_frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        ttk.Label(right_frame, text="资料清单编辑：", font=("方正公文小标宋", 10)).pack(anchor=tk.W)
        
        # 当前选中的签证类型显示
        self.current_visa_label = ttk.Label(
            right_frame, 
            text="请选择签证类型", 
            font=("方正公文小标宋", 10),
            foreground="gray"
        )
        self.current_visa_label.pack(anchor=tk.W, pady=(5, 10))
        
        # 资料清单编辑区域
        materials_frame = ttk.Frame(right_frame)
        materials_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        materials_scrollbar = ttk.Scrollbar(materials_frame)
        materials_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 创建自定义Text控件类，防止编辑操作影响签证类型列表选择状态
        class CustomText(tk.Text):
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
        
        # 使用自定义Text控件
        self.visa_materials_text = CustomText(
            materials_frame,
            font=("方正公文小标宋", 10),
            wrap=tk.WORD,
            yscrollcommand=materials_scrollbar.set,
            visa_listbox=self.visa_listbox,
            current_visa_label=self.current_visa_label
        )
        self.visa_materials_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        materials_scrollbar.config(command=self.visa_materials_text.yview)
        
        # 右侧按钮
        right_button_frame = ttk.Frame(right_frame)
        right_button_frame.pack(fill=tk.X)
        
        ttk.Button(right_button_frame, text="保存修改", command=self.save_visa_materials).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(right_button_frame, text="重置", command=self.reset_visa_materials).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(right_button_frame, text="关闭", command=visa_window.destroy).pack(side=tk.RIGHT)

    def _restore_listbox_selection(self):
        """恢复Listbox的选择状态"""
        # 使用after方法确保在事件处理完成后恢复选择状态
        if hasattr(self, 'visa_listbox') and self.visa_listbox:
            try:
                selection = self.visa_listbox.curselection()
                if not selection and hasattr(self, 'current_visa_label'):
                    # 如果没有选中的签证类型，尝试获取当前编辑的签证类型
                    current_text = self.current_visa_label.cget("text")
                    if current_text.startswith("当前编辑："):
                        visa_type = current_text[6:]  # 去掉"当前编辑："前缀
                        # 查找该签证类型在列表中的位置
                        for i in range(self.visa_listbox.size()):
                            if self.visa_listbox.get(i) == visa_type:
                                # 选中该签证类型
                                self.visa_listbox.force_selection(i)
                                return
            except Exception:
                pass

    def on_visa_select(self, event):
        """签证类型选择事件"""
        selection = self.visa_listbox.curselection()
        if not selection:
            return
        
        visa_type = self.visa_listbox.get(selection[0])
        self.current_visa_label.config(text=f"当前编辑：{visa_type}")
        
        # 更新自定义Text控件中的当前签证类型
        if hasattr(self.visa_materials_text, "set_current_visa_type"):
            self.visa_materials_text.set_current_visa_type(visa_type)
        
        # 显示该签证类型的资料清单
        materials = self.visa_types.get(visa_type, [])
        self.visa_materials_text.delete(1.0, tk.END)
        self.visa_materials_text.insert(1.0, "\n".join(materials))

    def add_visa_type(self):
        """
        添加新的签证类型到系统中
        
        功能:
            - 弹出对话框输入新签证类型名称
            - 验证签证类型名称是否已存在
            - 添加新签证类型到系统
            - 更新界面显示
            - 保存签证类型配置
        """
        # 创建自定义对话框，使其居中显示
        dialog = tk.Toplevel(self.root)
        dialog.title("新增签证类型")
        dialog.geometry("500x600")
        dialog.resizable(True, True)
        dialog.transient(self.root)  # 设置为主程序的临时窗口
        dialog.grab_set()  # 模态窗口，强制焦点
        
        # 计算窗口居中位置
        window_width = 500
        window_height = 600
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        dialog.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        # 添加主框架
        main_frame = ttk.Frame(dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 添加签证类型名称输入控件
        ttk.Label(main_frame, text="请输入新的签证类型名称：").pack(anchor=tk.W, pady=(10, 5))
        
        entry_var = tk.StringVar()
        entry = ttk.Entry(main_frame, textvariable=entry_var, width=50)
        entry.pack(fill=tk.X, pady=(0, 10))
        entry.focus()
        # 添加资料清单编辑区域
        ttk.Label(main_frame, text="请输入资料清单（每行一项）：").pack(anchor=tk.W, pady=(10, 5))
        
        materials_frame = ttk.Frame(main_frame)
        materials_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        materials_scrollbar = ttk.Scrollbar(materials_frame)
        materials_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        materials_text = tk.Text(
            materials_frame,
            font=("方正公文小标宋", 10),
            wrap=tk.WORD,
            yscrollcommand=materials_scrollbar.set,
            height=15
        )
        materials_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        materials_scrollbar.config(command=materials_text.yview)
        
        # 添加一些默认资料作为示例
        default_materials = "签证资料表（正反面打印+亲笔签名）\n"
        default_materials += "白底2寸彩照2张（35mm×45mm，近3个月）\n"
        default_materials += "护照（有效期6个月以上）\n"
        default_materials += "身份证复印件（正反面同页A4）\n"
        default_materials += "户口本复印件（首页+户主页+本人页）"
        materials_text.insert(1.0, default_materials)

        result = {"value": None, "materials": None}
        
        def on_ok():
            result["value"] = entry_var.get()
            materials_content = materials_text.get(1.0, tk.END).strip()
            if materials_content:
                result["materials"] = [line.strip() for line in materials_content.splitlines() if line.strip()]
            else:
                result["materials"] = []
            dialog.destroy()
            
        def on_cancel():
            dialog.destroy()
        
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=2)
        ttk.Button(button_frame, text="确定", command=on_ok).pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="取消", command=on_cancel).pack(side=tk.LEFT, padx=10)
        
        # 绑定回车键
        dialog.bind("<Return>", lambda e: on_ok())
        
        # 等待对话框关闭
        self.root.wait_window(dialog)
        
        new_type = result["value"]
        if not new_type or not new_type.strip():
            return

        new_type = new_type.strip()
        if new_type in self.visa_types:
            CenteredMessageBox.showwarning("警告", "该签证类型已存在！")
            return

        # 添加新的签证类型
        materials = result["materials"]
        self.visa_types[new_type] = materials

        # 将新签证类型写入程序代码
        self.write_visa_type_to_code(new_type, materials)

        # 更新列表框
        self.visa_listbox.insert(tk.END, new_type)

        # 更新下拉框
        self.visa_combobox.config(values=list(self.visa_types.keys()))

        # 立即保存签证类型配置到Excel
        self.save_visa_types_to_excel()

        # 立即保存数据，确保Excel包含新的签证类型工作表
        self.save_data()

        # 选中新添加的签证类型
        self.visa_listbox.selection_clear(0, tk.END)
        self.visa_listbox.selection_set(tk.END)
        
        # 显示新添加的签证类型的资料清单
        self.on_visa_select(None)

        # 添加成功后显示提示弹窗
        CenteredMessageBox.showinfo("成功", f"已成功添加签证类型：{new_type}")

    def delete_visa_type(self):
        """
        删除选中的签证类型
        
        功能:
            - 验证是否选择了签证类型
            - 检查是否有客人正在使用该签证类型
            - 确认删除操作
            - 从系统中删除签证类型
            - 更新界面显示
            - 保存签证类型配置
        """
        selection = self.visa_listbox.curselection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择要删除的签证类型！")
            return
        
        visa_type = self.visa_listbox.get(selection[0])
        
        # 检查是否有客人使用该签证类型
        using_guests = [name for name, info in self.data.items() if info["签证类型"] == visa_type]
        if using_guests:
            CenteredMessageBox.showwarning("警告", f"无法删除签证类型 '{visa_type}'，因为以下客人正在使用：\n" + "\n".join(using_guests))
            return
        
        if CenteredMessageBox.askyesno("确认", f"确定要删除签证类型 '{visa_type}' 吗？"):
            # 删除签证类型
            del self.visa_types[visa_type]

            # 从程序代码中删除签证类型
            self.remove_visa_type_from_code(visa_type)
            
            # 更新列表框
            self.visa_listbox.delete(selection[0])
            
            # 更新下拉框
            self.visa_combobox.config(values=list(self.visa_types.keys()))
            
            # 清空编辑区域
            self.current_visa_label.config(text="请选择签证类型")
            self.visa_materials_text.delete(1.0, tk.END)
            
            # 立即保存签证类型配置到Excel
            self.save_visa_types_to_excel()
            
            # 立即保存数据
            self.save_data()
            
            CenteredMessageBox.showinfo("成功", f"已删除签证类型：{visa_type}")

    def save_visa_materials(self):
        """
        保存签证类型的资料清单
        
        功能:
            - 验证是否选择了签证类型
            - 验证资料清单是否为空
            - 更新签证类型的资料清单
            - 更新使用该签证类型的客人的资料状态
            - 保存签证类型配置
            - 刷新界面显示
        """
        selection = self.visa_listbox.curselection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择签证类型！")
            return
        
        visa_type = self.visa_listbox.get(selection[0])
        materials_text = self.visa_materials_text.get(1.0, tk.END).strip()
        
        if not materials_text:
            CenteredMessageBox.showwarning("警告", "资料清单不能为空！")
            return
        
        materials = [line.strip() for line in materials_text.splitlines() if line.strip()]
        if not materials:
            CenteredMessageBox.showwarning("警告", "资料清单不能为空！")
            return
        
        # 更新签证类型的资料清单
        self.visa_types[visa_type] = materials
        
        # 将签证类型资料清单写入程序代码
        self.write_visa_type_to_code(visa_type, materials)
        
        # 更新使用该签证类型的客人的资料状态
        for name, guest_info in self.data.items():
            if guest_info["签证类型"] == visa_type:
                current_status = guest_info["资料状态"]
                new_status = {}
                for material in materials:
                    # 检查是否是【】括号内的内容
                    if material.startswith('【') and material.endswith('】'):
                        # 【】括号内的内容不计入资料状态
                        continue
                    new_status[material] = current_status.get(material, False)
                guest_info["资料状态"] = new_status
        
        # 立即保存签证类型配置到Excel
        self.save_visa_types_to_excel()
        
        # 保存数据
        self.save_data()
        self.refresh_guest_list()
        
        CenteredMessageBox.showinfo("成功", f"已保存签证类型 '{visa_type}' 的资料清单！")

    def reset_visa_materials(self):
        """重置签证类型的资料清单"""
        selection = self.visa_listbox.curselection()
        if not selection:
            return
        
        visa_type = self.visa_listbox.get(selection[0])
        materials = self.visa_types.get(visa_type, [])
        self.visa_materials_text.delete(1.0, tk.END)
        self.visa_materials_text.insert(1.0, "\n".join(materials))

    def customize_materials(self):
        """
        自定义资料清单配置 - 针对单个客人的资料清单调整
        
        功能:
            - 验证是否选择了客人
            - 打开自定义资料清单窗口
            - 显示客人当前资料清单
            - 允许编辑资料清单
            - 保存修改后的资料清单
        """
        selection = self.tree.selection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择一个客人！")
            return
        
        item = selection[0]
        name = self.tree.item(item, "values")[0]
        
        if name not in self.data:
            CenteredMessageBox.showerror("错误", "选中的客人信息不存在！")
            return
        
        guest_info = self.data[name]
        
        customize_window = tk.Toplevel(self.root)
        customize_window.title(f"客人 {name} 的资料清单调整")
        customize_window.geometry("600x500")
        customize_window.resizable(True, True)
        customize_window.transient(self.root)  # 设置为临时窗口
        
        # 计算窗口居中位置
        window_width = 600
        window_height = 500
        screen_width = customize_window.winfo_screenwidth()
        screen_height = customize_window.winfo_screenheight()
        position_x = (screen_width - window_width) // 2
        position_y = (screen_height - window_height) // 2
        customize_window.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        main_frame = ttk.Frame(customize_window, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(
            main_frame, 
            text=f"客人：{name}\n签证类型：{guest_info['签证类型']}",
            font=("方正公文小标宋", 10),
            justify=tk.LEFT
        ).pack(anchor=tk.W, pady=(0, 10))
        
        ttk.Label(
            main_frame, 
            text="资料清单（一行一条）：", 
            font=("方正公文小标宋", 10)
        ).pack(anchor=tk.W, pady=(0, 5))
        
        text_frame = ttk.Frame(main_frame)
        text_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        text_scrollbar = ttk.Scrollbar(text_frame)
        text_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.guest_materials_text = tk.Text(
            text_frame,
            font=("方正公文小标宋", 10),
            wrap=tk.WORD,
            yscrollcommand=text_scrollbar.set
        )
        self.guest_materials_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        text_scrollbar.config(command=self.guest_materials_text.yview)
        
        materials_list = list(guest_info["资料状态"].keys())
        self.guest_materials_text.insert(1.0, "\n".join(materials_list))
        
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X)
        
        ttk.Button(
            button_frame, 
            text="保存修改", 
            command=lambda: self.save_guest_materials_edit(name, customize_window)
        ).pack(side=tk.LEFT, padx=(0, 5))
        
        ttk.Button(
            button_frame, 
            text="重置", 
            command=lambda: self.reset_guest_materials_edit(name)
        ).pack(side=tk.LEFT, padx=(0, 5))
        
        ttk.Button(
            button_frame, 
            text="取消", 
            command=customize_window.destroy
        ).pack(side=tk.RIGHT)

    def save_guest_materials_edit(self, name, window):
        """
        保存客人资料清单编辑
        
        参数:
            name: 客人姓名
            window: 要关闭的窗口对象
            
        功能:
            - 验证客人信息是否存在
            - 验证资料清单是否为空
            - 更新客人资料状态
            - 保存数据
            - 刷新界面显示
            - 关闭编辑窗口
        """
        if name not in self.data:
            CenteredMessageBox.showerror("错误", "客人信息不存在！")
            return
        
        guest_info = self.data[name]
        
        materials_text = self.guest_materials_text.get(1.0, tk.END).strip()
        if not materials_text:
            CenteredMessageBox.showwarning("警告", "资料清单不能为空！")
            return
        
        materials = [line.strip() for line in materials_text.splitlines() if line.strip()]
        
        if not materials:
            CenteredMessageBox.showwarning("警告", "资料清单不能为空！")
            return
        
        current_status = guest_info["资料状态"]
        
        new_status = {}
        for material in materials:
            new_status[material] = current_status.get(material, False)
        
        guest_info["资料状态"] = new_status
        
        self.save_data()
        self.refresh_guest_list()
        
        if self.current_guest_name == name:
            self.show_guest_detail(name)
            self.show_missing_materials(name)
        
        CenteredMessageBox.showinfo("成功", f"客人 {name} 的资料清单已保存！")
        window.destroy()

    def reset_guest_materials_edit(self, name):
        """重置客人资料清单编辑"""
        if name not in self.data:
            return
        
        guest_info = self.data[name]
        materials_list = list(guest_info["资料状态"].keys())
        self.guest_materials_text.delete(1.0, tk.END)
        self.guest_materials_text.insert(1.0, "\n".join(materials_list))

    def export_data(self):
        """
        导出数据到Excel文件
        
        功能:
            - 验证是否有数据可导出
            - 弹出文件保存对话框
            - 创建Excel工作簿
            - 写入表头和数据
            - 设置单元格格式和列宽
            - 保存Excel文件
        """
        if not self.data:
            CenteredMessageBox.showwarning("警告", "没有数据可导出")
            return
        
        file_path = filedialog.asksaveasfilename(
            title="导出数据",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        
        if not file_path:
            return
        
        try:
            if Workbook is None:
                CenteredMessageBox.showerror("错误", "缺少openpyxl库，无法导出Excel文件")
                return
            
            wb = Workbook()
            ws = wb.active
            if ws is not None:
                ws.title = "签证资料数据"
                
                headers = ["姓名", "签证类型", "销售", "送签状态", "送签日期", "创建时间", "资料完成度"]
                
                all_materials = set()
                for guest_info in self.data.values():
                    all_materials.update(guest_info["资料状态"].keys())
                
                headers.extend(sorted(all_materials))
                
                for col, header in enumerate(headers, 1):
                    cell = ws.cell(row=1, column=col, value=header)
                    if cell is not None:
                        cell.font = cell.font.copy(bold=True)
                
                for row_num, (name, guest_info) in enumerate(self.data.items(), 2):
                    ws.cell(row=row_num, column=1, value=name)
                    ws.cell(row=row_num, column=2, value=guest_info["签证类型"])
                    ws.cell(row=row_num, column=3, value=guest_info["销售"])
                    ws.cell(row=row_num, column=4, value=guest_info["送签状态"])
                    ws.cell(row=row_num, column=5, value=guest_info["送签日期"])
                    ws.cell(row=row_num, column=6, value=guest_info["创建时间"])
                    
                    total_materials = len(guest_info["资料状态"])
                    completed_materials = sum(1 for status in guest_info["资料状态"].values() if status)
                    completion_rate = f"{completed_materials}/{total_materials} ({completed_materials/total_materials*100:.1f}%)"
                    ws.cell(row=row_num, column=7, value=completion_rate)
                    
                    for col, material in enumerate(sorted(all_materials), 8):
                        status = guest_info["资料状态"].get(material, False)
                        ws.cell(row=row_num, column=col, value="✓" if status else "✗")
                
                try:
                    for i, column in enumerate(ws.columns, 1):
                        column_letter = chr(ord('A') + i - 1) if i <= 26 else 'Z'
                        try:
                            ws.column_dimensions[column_letter].width = 20
                        except:
                            pass
                except:
                    pass
                
                wb.save(file_path)
            wb.close()
            CenteredMessageBox.showinfo("成功", f"数据已导出到：{file_path}")
            
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"导出失败：{str(e)}")

    def import_data(self):
        """
        从Excel文件导入数据
        
        功能:
            - 弹出文件选择对话框
            - 读取Excel文件内容
            - 解析表头和数据行
            - 处理重复姓名
            - 为导入的用户创建个人资料文件夹
            - 保存导入的数据
            - 刷新界面显示
        """
        file_path = filedialog.askopenfilename(
            title="导入数据",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        
        if not file_path:
            return
        
        try:
            if load_workbook is None:
                CenteredMessageBox.showerror("错误", "缺少openpyxl库，无法导入Excel文件")
                return
            
            wb = load_workbook(file_path)
            ws = wb.active
            
            imported_count = 0
            skipped_count = 0
            
            headers = []
            if ws is not None:
                for cell in ws[1]:
                    if cell.value:
                        headers.append(cell.value)
            
                name_col = headers.index("姓名") + 1 if "姓名" in headers else 1
                visa_type_col = headers.index("签证类型") + 1 if "签证类型" in headers else 2
                sales_col = headers.index("销售") + 1 if "销售" in headers else 3
                
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not row or not row[name_col-1]:
                        continue
                    
                    name = str(row[name_col-1]).strip()
                    visa_type = str(row[visa_type_col-1]) if len(row) > visa_type_col-1 and row[visa_type_col-1] else ""
                    sales = str(row[sales_col-1]) if len(row) > sales_col-1 and row[sales_col-1] else ""
                    
                    if name in self.data:
                        skipped_count += 1
                        continue
                    
                    if visa_type not in self.visa_types:
                        visa_type = list(self.visa_types.keys())[0]
                    
                    # 为导入的用户创建个人资料文件夹
                    self.create_user_materials_folder(name)
                    
                    self.data[name] = {
                        "签证类型": visa_type,
                        "销售": sales,
                        "送签状态": "未送签",
                        "送签日期": "",
                        "创建时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "资料状态": {material: False for material in self.visa_types.get(visa_type, [])}
                    }
                    imported_count += 1
            
            wb.close()
            
            if imported_count > 0:
                self.save_data()
                self.refresh_guest_list()
            
            CenteredMessageBox.showinfo("导入完成", f"成功导入 {imported_count} 条记录，跳过重复记录 {skipped_count} 条\n已为所有导入用户创建个人资料文件夹")

            
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"导入失败：{str(e)}")

    def delete_guest(self):
        """
        删除选中的客人
        
        功能:
            - 验证是否选择了客人
            - 确认删除操作
            - 从数据中删除客人信息
            - 保存数据
            - 刷新界面显示
            - 清空右侧面板显示
        """
        selection = self.tree.selection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择要删除的客人")
            return
        
        item = selection[0]
        name = self.tree.item(item, "values")[0]
        
        if CenteredMessageBox.askyesno("确认", f"确定要删除客人 '{name}' 吗？"):
            if name in self.data:
                del self.data[name]
                self.save_data()
                self.refresh_guest_list()
                
                self.clear_right_panel()
                self.clear_missing_materials()

    def clear_right_panel(self):
        """清空右侧面板显示"""
        for widget in self.materials_content.winfo_children():
            widget.destroy()
        self.empty_label = ttk.Label(
            self.materials_content,
            text="请选择客人查看资料清单",
            font=("方正公文小标宋", 10),
            foreground="gray",
        )
        self.empty_label.pack(expand=True)
        self.current_guest_name = None
        self.clear_basic_info()

    def clear_missing_materials(self):
        """清空资料缺少显示"""
        for widget in self.missing_content.winfo_children():
            widget.destroy()
        self.missing_label = ttk.Label(
            self.missing_content,
            text="请选择客人查看缺少资料",
            font=("方正公文小标宋", 10),
            foreground="gray",
        )
        self.missing_label.pack(expand=True)

    def show_missing_materials(self, name):
        """显示缺少的资料"""
        for widget in self.missing_content.winfo_children():
            widget.destroy()

        if name not in self.data:
            self.missing_label = ttk.Label(
                self.missing_content,
                text="客人信息不存在",
                font=("方正公文小标宋", 10),
                foreground="gray",
            )
            self.missing_label.pack(expand=True)
            return

        guest_info = self.data[name]
        missing_materials = []
        
        # 获取客人自定义的资料清单，如果没有则使用默认的签证类型资料清单
        all_materials = list(guest_info["资料状态"].keys())
        if not all_materials:
            all_materials = self.visa_types.get(guest_info["签证类型"], [])

        # 检查哪些资料缺失
        for material in all_materials:
            # 检查是否是【】括号内的内容
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容不计入缺失资料
                continue
            # 检查普通资料项是否缺失
            if not guest_info["资料状态"].get(material, False):
                missing_materials.append(material)

        if not missing_materials:
            self.missing_label = ttk.Label(
                self.missing_content,
                text="✓ 所有资料已齐全",
                font=("方正公文小标宋", 10),
                foreground="green",
            )
            self.missing_label.pack(expand=True)
            return
        
        canvas = tk.Canvas(self.missing_content, bg="white", highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.missing_content, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="white")

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        canvas.configure(yscrollcommand=scrollbar.set)

        window_id = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        for i, material in enumerate(missing_materials, 1):
            label = tk.Label(
                scrollable_frame,
                text=f"{i}. {material}",
                bg="white",
                anchor="w",
                justify="left",  # 添加左对齐
                font=("方正公文小标宋", 9),
                foreground="red",
                wraplength=400
            )
            label.pack(fill="x", anchor=tk.W, padx=10, pady=2)

        def update_scrollregion():
            # 控件可能已销毁，增加存活性检查
            try:
                if not (canvas.winfo_exists() and scrollable_frame.winfo_exists()):
                    return
            except Exception:
                return
            # 移除不必要的update_idletasks调用，减少界面刷新
            # scrollable_frame.update_idletasks()
            try:
                bbox = canvas.bbox("all")
            except Exception:
                return
            if bbox:
                try:
                    # 只在滚动区域确实需要更新时才更新
                    current_region = canvas.cget("scrollregion")
                    if current_region != str(bbox):
                        canvas.configure(scrollregion=bbox)
                except Exception:
                    pass
            try:
                if canvas.winfo_width() > 1:
                    canvas.itemconfig(window_id, width=canvas.winfo_width())
            except Exception:
                pass

        def on_frame_configure(event):
            try:
                if not canvas.winfo_exists():
                    return
                bbox = canvas.bbox("all")
                if bbox:
                    canvas.configure(scrollregion=bbox)
            except Exception:
                pass

        def on_canvas_configure(event):
            try:
                if not canvas.winfo_exists():
                    return
                canvas.itemconfig(window_id, width=event.width)
            except Exception:
                pass

        scrollable_frame.bind("<Configure>", on_frame_configure)
        canvas.bind("<Configure>", on_canvas_configure)

        # 减少滚动区域更新次数，避免闪烁
        update_scrollregion()
        # 移除额外的延迟更新，减少界面刷新


if __name__ == "__main__":
    """
    程序入口点
    
    功能:
        - 创建Tkinter根窗口
        - 初始化签证资料收集系统
        - 设置程序关闭时的数据保存处理
        - 启动主事件循环
    """
    print("启动签证追踪系统...")
    try:
        root = tk.Tk()
        print("Tkinter窗口创建成功")
        app = VisaMaterialTracker(root)
        print("应用程序初始化完成")
        
        # 程序关闭时自动保存数据
        def on_closing():
            try:
                app.save_data()
                print("程序关闭前已保存所有数据")
            except Exception as e:
                print(f"保存数据时出错：{e}")
            finally:
                root.destroy()
        
        root.protocol("WM_DELETE_WINDOW", on_closing)
        root.mainloop()
    except Exception as e:
        print(f"程序启动错误: {e}")
        import traceback
        traceback.print_exc()