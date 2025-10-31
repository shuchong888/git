"""
客户管理模块
负责客户的增删改查和资料状态管理
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog
from datetime import datetime
from constants import MATERIALS_DIR, SEND_STATUS_OPTIONS
from utils import CenteredMessageBox, center_window, open_folder, copy_to_clipboard
from ui_components import ScrollableFrame


class GuestManager:
    """客户管理器"""

    def __init__(self, data_manager, visa_manager):
        self.data_manager = data_manager
        self.visa_manager = visa_manager
        self.current_guest_name = None

    def add_guest(self, name, visa_type, sales=""):
        """添加客户"""
        # 处理重复姓名，自动添加序号
        original_name = name
        counter = 2
        while name in self.data_manager.get_all_guests():
            name = f"{original_name}({counter})"
            counter += 1

        # 创建个人资料文件夹
        self.create_user_materials_folder(name)

        # 初始化资料状态，【】括号内的内容也要保存用于显示
        materials = self.visa_manager.get_visa_materials(visa_type)
        material_status = {}
        for material in materials:
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容保存为True，表示这是分类标题
                material_status[material] = True
            else:
                # 普通资料项设为False（未完成）
                material_status[material] = False

        guest_data = {
            "签证类型": visa_type,
            "资料状态": material_status,
            "送签状态": "未送签",
            "送签日期": "",
            "销售": sales,
            "创建时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "工作日数量": 5,  # 默认5个工作日
        }

        self.data_manager.add_guest(name, guest_data)

        # 返回最终的姓名（可能已添加序号）
        return name

    def update_guest(self, name, guest_data):
        """更新客户信息"""
        try:
            self.data_manager.update_guest(name, guest_data)
            return True
        except Exception as e:
            print(f"更新客户信息失败：{e}")
            return False

    def delete_guest(self, name):
        """删除客户"""
        return self.data_manager.delete_guest(name)

    def get_guest(self, name):
        """获取客户信息"""
        return self.data_manager.get_guest(name)

    def get_all_guests(self):
        """获取所有客户"""
        if hasattr(self.data_manager, 'load_data'):  # 统一数据管理器
            return self.data_manager.load_data()
        else:  # 原有数据管理器
            return self.data_manager.get_all_guests()

    def update_material_status(self, name, material, status):
        """更新资料状态"""
        # 对于SimpleJSONManager，使用update_guest来处理完整的资料状态更新
        if hasattr(self.data_manager, 'update_guest'):
            # 获取当前客人信息
            guest_info = self.get_guest(name)
            if guest_info:
                # 更新材料状态
                guest_info["资料状态"][material] = status
                # 使用update_guest来保存完整的客人信息
                self.data_manager.update_guest(name, guest_info)
        else:
            # 原有逻辑
            guest_info = self.get_guest(name)
            if guest_info:
                guest_info["资料状态"][material] = status
                self.data_manager.update_guest(name, guest_info)  # 使用update_guest来保存

    def update_send_status(self, name, status):
        """更新送签状态"""
        guest_info = self.get_guest(name)
        if guest_info:
            guest_info["送签状态"] = status
            # 如果状态变为已送签或已出签，自动设置送签日期
            if status in ["已送签", "已出签"] and not guest_info.get("送签日期"):
                guest_info["送签日期"] = datetime.now().strftime("%Y-%m-%d")
            self.data_manager.update_guest(name, guest_info)  # 使用update_guest来保存

    def update_send_date(self, name, date):
        """更新送签日期"""
        guest_info = self.get_guest(name)
        if guest_info:
            guest_info["送签日期"] = date
            self.data_manager.update_guest(name, guest_info)  # 使用update_guest来保存

    def get_missing_materials(self, name):
        """获取缺失的资料清单 - 按照签证类型配置的顺序"""
        guest_info = self.get_guest(name)
        if not guest_info:
            return []

        # 获取该签证类型的原始配置顺序
        visa_type = guest_info.get("签证类型", "")
        if hasattr(self.visa_manager, 'get_visa_materials'):
            visa_type_materials = self.visa_manager.get_visa_materials(visa_type)
        else:
            # 如果无法获取签证类型配置，使用原有逻辑
            visa_type_materials = list(guest_info["资料状态"].keys())

        guest_materials_status = guest_info["资料状态"]
        missing_materials = []

        # 按照签证类型配置顺序找出缺失的资料
        for material in visa_type_materials:
            # 检查是否是【】括号内的内容
            if material.startswith('【') and material.endswith('】'):
                # 【】括号内的内容不计入缺失资料
                continue
            # 检查普通资料项是否缺失
            if material in guest_materials_status and not guest_materials_status.get(material, False):
                missing_materials.append(material)

        # 检查客人的自定义材料（不在默认清单中的）
        custom_materials = []
        for material in guest_materials_status.keys():
            if material not in visa_type_materials:
                # 检查是否是【】括号内的内容
                if not (material.startswith('【') and material.endswith('】')):
                    # 检查普通资料项是否缺失
                    if not guest_materials_status.get(material, False):
                        custom_materials.append(material)

        missing_materials.extend(custom_materials)

        return missing_materials

    def get_completion_rate(self, name):
        """获取资料完成率"""
        guest_info = self.get_guest(name)
        if not guest_info:
            return "0/0 (0%)"

        total_materials = len(guest_info["资料状态"])
        completed_materials = sum(1 for status in guest_info["资料状态"].values() if status)
        return f"{completed_materials}/{total_materials} ({completed_materials/total_materials*100:.1f}%)" if total_materials > 0 else "0/0 (0%)"

    def create_user_materials_folder(self, username):
        """为用户创建个人资料文件夹"""
        try:
            # 确保根资料目录存在
            if not os.path.exists(MATERIALS_DIR):
                os.makedirs(MATERIALS_DIR, exist_ok=True)

            user_folder = os.path.join(MATERIALS_DIR, username)
            if not os.path.exists(user_folder):
                os.makedirs(user_folder, exist_ok=True)
            return user_folder
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"创建资料文件夹失败：{e}")
            return None

    def open_user_materials_folder(self, username):
        """打开用户的个人资料文件夹"""
        try:
            user_folder = os.path.join(MATERIALS_DIR, username)

            if not os.path.exists(user_folder):
                user_folder = self.create_user_materials_folder(username)
                if not user_folder:
                    CenteredMessageBox.showwarning("提示", f"无法为用户 {username} 创建资料文件夹")
                    return False

            return open_folder(user_folder)
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"无法打开资料文件夹：{e}")
            return False

    def copy_materials(self, name):
        """复制资料清单"""
        guest_info = self.get_guest(name)
        if not guest_info:
            return False

        lines = [f"客人：{name}", f"签证类型：{guest_info['签证类型']}", "", "资料清单："]

        # 关键修复：优先使用客人自定义的资料清单
        all_materials = list(guest_info["资料状态"].keys())

        # 如果客人没有自定义清单，则使用默认的签证类型资料清单
        if not all_materials:
            all_materials = self.visa_manager.get_visa_materials(guest_info['签证类型'])

        # 进一步确保：获取完整的资料项列表（包括其他客人的自定义项）
        if all_materials:
            try:
                # 从数据管理器获取完整的资料项列表
                visa_type = guest_info['签证类型']
                complete_materials = self.data_manager._get_all_materials_for_visa_type(visa_type)

                # 合并客人已有资料项和完整资料项列表，以客人的为准
                final_materials = []
                seen = set()

                # 首先添加客人自己的资料项（保持原有顺序）
                for material in all_materials:
                    if material not in seen:
                        final_materials.append(material)
                        seen.add(material)

                # 然后添加其他可能缺少的资料项
                for material in complete_materials:
                    if material not in seen:
                        final_materials.append(material)
                        seen.add(material)

                all_materials = final_materials

            except Exception as e:
                print(f"获取完整资料项失败，使用客人自有清单：{e}")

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
        return copy_to_clipboard(text)

    def copy_missing_materials(self, name):
        """复制缺失的资料清单"""
        guest_info = self.get_guest(name)
        if not guest_info:
            return False

        missing_materials = self.get_missing_materials(name)

        if not missing_materials:
            CenteredMessageBox.showinfo("提示", "所有资料都已齐全，没有缺失的资料")
            return True

        lines = [f"客人：{name}", f"签证类型：{guest_info['签证类型']}", "", "缺失的资料清单："]
        for i, material in enumerate(missing_materials, 1):
            lines.append(f"{i}. {material}")

        text = "\n".join(lines)
        return copy_to_clipboard(text)

    def import_data_from_excel(self, file_path):
        """从Excel文件导入数据"""
        # 使用DataManager的导入功能
        success, message = self.data_manager.import_from_excel(file_path)

        if success:
            # 为新导入的客人创建资料文件夹
            all_guests = self.data_manager.get_all_guests()
            for name in all_guests.keys():
                self.create_user_materials_folder(name)

        return success, message

    def export_data_to_excel(self, file_path):
        """导出数据到Excel文件"""
        # 使用DataManager的导出功能
        success, message = self.data_manager.export_to_excel(file_path)
        return success, message


class CustomizeMaterialsDialog:
    """自定义资料清单对话框"""

    def __init__(self, parent, guest_manager, name):
        self.parent = parent
        self.guest_manager = guest_manager
        self.name = name
        self.result = False
        self.materials_text = None
        self.workdays_var = None

        self.create_dialog()

    def create_dialog(self):
        """创建对话框"""
        guest_info = self.guest_manager.get_guest(self.name)
        if not guest_info:
            CenteredMessageBox.showerror("错误", "客户信息不存在！")
            return

        self.dialog = tk.Toplevel(self.parent)
        self.dialog.title(f"客人 {self.name} 的配置")
        self.dialog.geometry("600x600")
        self.dialog.resizable(True, True)
        self.dialog.transient(self.parent)

        # 计算窗口居中位置
        center_window(self.dialog, 600, 600)

        main_frame = ttk.Frame(self.dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 顶部信息区域（客人信息 + 工作日配置）
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(0, 10))

        # 左侧：客人信息
        info_frame = ttk.LabelFrame(top_frame, text="客人信息", padding="10")
        info_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

        ttk.Label(
            info_frame,
            text=f"姓名：{self.name}\n签证类型：{guest_info['签证类型']}",
            justify=tk.LEFT
        ).pack(anchor=tk.W)

        # 右侧：工作日配置
        workdays_frame = ttk.LabelFrame(top_frame, text="工作日配置", padding="10")
        workdays_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0))

        # 获取当前工作日设置，默认为5天
        current_workdays = guest_info.get('工作日数量', 5)

        ttk.Label(
            workdays_frame,
            text="高亮工作日："
        ).pack(anchor=tk.W, pady=(0, 10))

        workdays_input_frame = ttk.Frame(workdays_frame)
        workdays_input_frame.pack(anchor=tk.W, pady=(0, 5))

        self.workdays_var = tk.IntVar(value=current_workdays)
        workdays_spinbox = ttk.Spinbox(
            workdays_input_frame,
            from_=1,
            to=30,
            textvariable=self.workdays_var,
            width=10,
            justify=tk.CENTER
        )
        workdays_spinbox.pack(side=tk.LEFT, padx=(0, 5))

        ttk.Label(
            workdays_input_frame,
            text="天"
        ).pack(side=tk.LEFT)

        # 资料清单
        materials_frame = ttk.LabelFrame(main_frame, text="资料清单", padding="10")
        materials_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        ttk.Label(
            materials_frame,
            text="资料清单（一行一条）："
        ).pack(anchor=tk.W, pady=(0, 5))

        text_frame = ttk.Frame(materials_frame)
        text_frame.pack(fill=tk.BOTH, expand=True)

        text_scrollbar = ttk.Scrollbar(text_frame)
        text_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.materials_text = tk.Text(
            text_frame,
            wrap=tk.WORD,
            yscrollcommand=text_scrollbar.set
        )
        self.materials_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        text_scrollbar.config(command=self.materials_text.yview)

        materials_list = list(guest_info["资料状态"].keys())
        self.materials_text.insert(1.0, "\n".join(materials_list))

        # 按钮
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X)

        ttk.Button(
            button_frame,
            text="保存修改",
            command=self.save_guest_materials_edit
        ).pack(side=tk.LEFT, padx=(0, 5))

        ttk.Button(
            button_frame,
            text="重置",
            command=self.reset_guest_materials_edit
        ).pack(side=tk.LEFT, padx=(0, 5))

        ttk.Button(
            button_frame,
            text="取消",
            command=self.on_close
        ).pack(side=tk.RIGHT)

        # 绑定ESC键（回车键不绑定，让Text组件正常用于换行）
        self.dialog.bind('<Escape>', lambda e: self.on_close())

        # 设置焦点到窗口
        self.dialog.focus_set()

    def save_guest_materials_edit(self):
        """保存客人资料清单编辑"""
        try:
            guest_info = self.guest_manager.get_guest(self.name)
            if not guest_info:
                CenteredMessageBox.showerror("错误", "客人信息不存在！")
                return

            materials_text = self.materials_text.get(1.0, tk.END).strip()
            if not materials_text:
                CenteredMessageBox.showwarning("警告", "资料清单不能为空！")
                return

            materials = [line.strip() for line in materials_text.splitlines() if line.strip()]

            if not materials:
                CenteredMessageBox.showwarning("警告", "资料清单不能为空！")
                return

            # 保存工作日数量设置
            workdays_value = self.workdays_var.get()
            if workdays_value < 1 or workdays_value > 30:
                CenteredMessageBox.showwarning("警告", "工作日数量必须在1-30之间！")
                return

            # 获取当前的资料状态
            current_status = guest_info.get("资料状态", {})
            new_status = {}

            # 保留原有资料状态，新增资料默认为False
            for material in materials:
                if material in current_status:
                    new_status[material] = current_status[material]
                else:
                    new_status[material] = False

            # 创建新的客人信息对象（避免直接修改原对象）
            updated_guest_info = guest_info.copy()
            updated_guest_info["资料状态"] = new_status
            updated_guest_info["工作日数量"] = workdays_value
            # 保留其他字段不变
            for key, value in guest_info.items():
                if key not in ["资料状态", "工作日数量"]:
                    updated_guest_info[key] = value

            # 使用数据管理器更新客人信息
            success = self.guest_manager.update_guest(self.name, updated_guest_info)

            if success:
                self.result = True
                CenteredMessageBox.showinfo("成功", f"客人的配置已更新！\n资料清单：{len(materials)}项\n工作日数量：{workdays_value}天")
                self.on_close()
            else:
                CenteredMessageBox.showerror("错误", "保存失败，请检查文件是否可写！")

        except Exception as e:
            error_msg = f"保存时发生错误：{str(e)}"
            CenteredMessageBox.showerror("错误", error_msg)
            print(f"保存客人配置时出错：{e}")
            import traceback
            traceback.print_exc()

    def reset_guest_materials_edit(self):
        """重置客人资料清单"""
        try:
            guest_info = self.guest_manager.get_guest(self.name)
            if not guest_info:
                CenteredMessageBox.showerror("错误", "客人信息不存在！")
                return

            # 重置为默认签证类型的资料清单
            visa_type = guest_info['签证类型']
            default_materials = self.guest_manager.visa_manager.get_visa_materials(visa_type)

            materials_list = [m for m in default_materials if not (m.startswith('【') and m.endswith('】'))]
            self.materials_text.delete(1.0, tk.END)
            self.materials_text.insert(1.0, "\n".join(materials_list))

            # 重置工作日数量为默认值
            self.workdays_var.set(5)

            CenteredMessageBox.showinfo("提示", "已重置为默认资料清单和5个工作日")
        except Exception as e:
            CenteredMessageBox.showerror("错误", f"重置失败：{str(e)}")

    def on_close(self):
        """关闭对话框"""
        self.dialog.destroy()


