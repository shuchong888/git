"""
签证类型管理模块 - JSON版本
负责签证类型的增删改查和资料清单管理
"""

import os
import json
import tkinter as tk
from tkinter import ttk
from datetime import datetime
from constants import VISA_MATERIALS, SAVE_FILE, VISA_TYPES_FILE
from utils import CenteredMessageBox, center_window
from ui_components import CustomListbox, CustomText


class VisaTypeManager:
    """签证类型管理器 - JSON版本"""

    def __init__(self, parent_window):
        self.parent_window = parent_window
        self.visa_types = VISA_MATERIALS.copy()
        self.current_visa_type = None
        self.modified = False

    def get_visa_types(self):
        """获取所有签证类型"""
        return self.visa_types.copy()

    def get_visa_materials(self, visa_type):
        """获取指定签证类型的资料清单"""
        return self.visa_types.get(visa_type, [])

    def add_visa_type(self, visa_type, materials):
        """添加签证类型"""
        if visa_type in self.visa_types:
            return False

        self.visa_types[visa_type] = materials.copy()
        self.modified = True
        return True

    def update_visa_type(self, visa_type, materials):
        """更新签证类型"""
        if visa_type not in self.visa_types:
            return False

        self.visa_types[visa_type] = materials.copy()
        self.modified = True
        return True

    def delete_visa_type(self, visa_type):
        """删除签证类型"""
        if visa_type not in self.visa_types:
            return False

        del self.visa_types[visa_type]
        self.modified = True
        return True

    def ensure_config_file_exists(self):
        """确保签证类型配置文件存在且包含完整的默认签证类型"""
        try:
            # 首先获取默认的签证类型
            default_visa_types = self.get_visa_types()  # 这会从VISA_MATERIALS获取默认值

            if not default_visa_types:
                print("警告：没有找到默认签证类型配置")
                return False

            # 检查文件是否存在
            file_exists = os.path.exists(VISA_TYPES_FILE)

            if not file_exists:
                print(f"签证类型配置文件不存在，创建新文件：{VISA_TYPES_FILE}")
                # 使用默认签证类型创建配置文件
                self.visa_types = default_visa_types.copy()
                return self.save_visa_types_to_json()

            # 如果文件存在，检查内容是否完整
            try:
                with open(VISA_TYPES_FILE, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)

                # 检查是否是有效的JSON格式
                if not isinstance(config_data, dict) or 'visa_types' not in config_data:
                    print("签证类型配置文件格式错误，重新创建...")
                    self.visa_types = default_visa_types.copy()
                    return self.save_visa_types_to_json()

                # 比较当前加载的签证类型和默认签证类型
                current_types = config_data.get('visa_types', {})
                if not current_types:
                    print("签证类型配置为空，使用默认配置重新初始化...")
                    self.visa_types = default_visa_types.copy()
                    return self.save_visa_types_to_json()

                # 检查是否有新增的默认签证类型需要添加
                current_type_names = set(current_types.keys())
                default_type_names = set(default_visa_types.keys())

                missing_types = default_type_names - current_type_names
                if missing_types:
                    print(f"发现新的默认签证类型：{missing_types}，正在更新配置文件...")
                    # 合并现有类型和新的默认类型
                    merged_types = default_visa_types.copy()
                    merged_types.update(current_types)  # 现有类型优先级更高
                    self.visa_types = merged_types
                    return self.save_visa_types_to_json()

                # 更新当前签证类型为加载的数据
                self.visa_types = current_types
                print(f"签证类型配置文件检查完成，包含 {len(current_types)} 种签证类型")
                return True

            except json.JSONDecodeError as e:
                print(f"JSON解析错误：{e}，重新创建...")
                self.visa_types = default_visa_types.copy()
                return self.save_visa_types_to_json()
            except Exception as e:
                print(f"检查配置文件时出错：{e}，重新创建...")
                self.visa_types = default_visa_types.copy()
                return self.save_visa_types_to_json()

        except Exception as e:
            print(f"确保配置文件存在时出错：{e}")
            return False

    def load_visa_types_from_config(self):
        """从JSON文件加载签证类型配置（保持方法名兼容性）"""
        try:
            if not os.path.exists(VISA_TYPES_FILE):
                print("签证类型配置文件不存在，使用默认配置")
                return

            try:
                with open(VISA_TYPES_FILE, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)

                if isinstance(config_data, dict) and 'visa_types' in config_data:
                    self.visa_types = config_data['visa_types']
                else:
                    # 兼容旧格式（直接是签证类型字典）
                    if isinstance(config_data, dict):
                        self.visa_types = config_data
                    else:
                        print("签证类型配置文件格式错误，使用默认配置")
                        return

                print(f"签证类型配置加载完成，总计：{len(self.visa_types)}种类型")
                for visa_type, materials in self.visa_types.items():
                    print(f"  {visa_type}: {len(materials)} 项资料")
                self.modified = False

            except json.JSONDecodeError as e:
                print(f"JSON解析错误：{e}")
                print("使用默认签证类型配置")

        except Exception as e:
            print(f"加载签证类型配置失败：{e}")

    def save_visa_types_to_config(self):
        """保存签证类型配置到JSON文件（保持方法名兼容性）"""
        try:
            # 确保目录存在
            os.makedirs(os.path.dirname(VISA_TYPES_FILE), exist_ok=True)

            # 检查文件是否已存在，如果存在则保留原有的created_time
            existing_created_time = None
            if os.path.exists(VISA_TYPES_FILE):
                try:
                    with open(VISA_TYPES_FILE, 'r', encoding='utf-8') as f:
                        existing_data = json.load(f)
                        existing_created_time = existing_data.get('created_time')
                except:
                    pass  # 如果读取失败，忽略并使用新的时间

            config_data = {
                'version': '2.0',
                'created_time': existing_created_time or datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),  # 添加最后更新时间
                'visa_types': self.visa_types
            }

            with open(VISA_TYPES_FILE, 'w', encoding='utf-8') as f:
                json.dump(config_data, f, ensure_ascii=False, indent=2)

            self.modified = False
            return True

        except Exception as e:
            print(f"保存签证类型配置失败：{e}")
            return False

    def save_visa_types_to_json(self):
        """保存签证类型配置到JSON文件"""
        return self.save_visa_types_to_config()  # 调用上面的方法

    def write_visa_type_to_code(self, visa_type, materials):
        """将签证类型写入程序代码中（新增或更新）"""
        try:
            # 获取当前文件路径
            file_path = os.path.abspath(__file__)

            # 这里简化处理，只保存到JSON文件
            return self.save_visa_types_to_config()

        except Exception as e:
            print(f"写入签证类型到代码失败：{e}")
            return False

    def remove_visa_type_from_code(self, visa_type):
        """从程序代码中删除指定的签证类型"""
        try:
            # 这里简化处理，只从JSON文件删除
            return self.save_visa_types_to_config()

        except Exception as e:
            print(f"从代码中删除签证类型失败：{e}")
            return False

    def is_modified(self):
        """检查是否已修改"""
        return self.modified

    def mark_modified(self):
        """标记为已修改"""
        self.modified = True


class VisaTypeManagerDialog:
    """签证类型管理对话框"""

    def __init__(self, parent, visa_manager, data_manager):
        self.parent = parent
        self.visa_manager = visa_manager
        self.data_manager = data_manager
        self.result = False
        self.visa_listbox = None
        self.visa_materials_text = None
        self.current_visa_label = None

        self.create_dialog()

    def create_dialog(self):
        """创建对话框"""
        self.dialog = tk.Toplevel(self.parent)
        self.dialog.title("签证类型管理")
        self.dialog.geometry("750x500")
        self.dialog.resizable(True, True)

        # 设置窗口为临时窗口，保持在主程序之上
        self.dialog.transient(self.parent)
        self.dialog.grab_set()  # 模态窗口，强制焦点

        # 计算窗口居中位置
        center_window(self.dialog, 750, 500)

        main_frame = ttk.Frame(self.dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧：签证类型列表
        self.create_left_panel(main_frame)

        # 右侧：资料清单编辑
        self.create_right_panel(main_frame)

        # 绑定窗口关闭事件
        self.dialog.protocol("WM_DELETE_WINDOW", self.on_close)

    def create_left_panel(self, parent):
        """创建左侧面板"""
        left_frame = ttk.Frame(parent)
        left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        ttk.Label(left_frame, text="签证类型列表：").pack(anchor=tk.W)

        # 签证类型列表框
        visa_listbox_frame = ttk.Frame(left_frame)
        visa_listbox_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 10))

        visa_scrollbar = ttk.Scrollbar(visa_listbox_frame)
        visa_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 使用自定义Listbox控件
        self.visa_listbox = CustomListbox(
            visa_listbox_frame,
            yscrollcommand=visa_scrollbar.set,
            width=30
        )
        self.visa_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        visa_scrollbar.config(command=self.visa_listbox.yview)

        # 填充签证类型列表
        for visa_type in self.visa_manager.get_visa_types().keys():
            self.visa_listbox.insert(tk.END, visa_type)

        # 绑定选择事件
        self.visa_listbox.bind("<<ListboxSelect>>", self.on_visa_select)

        # 左侧按钮
        left_button_frame = ttk.Frame(left_frame)
        left_button_frame.pack(fill=tk.X)

        ttk.Button(left_button_frame, text="新增签证类型", command=self.add_visa_type).pack(fill=tk.X, pady=2)
        ttk.Button(left_button_frame, text="删除选中类型", command=self.delete_visa_type).pack(fill=tk.X, pady=2)

    def create_right_panel(self, parent):
        """创建右侧面板"""
        right_frame = ttk.Frame(parent)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        ttk.Label(right_frame, text="资料清单编辑：").pack(anchor=tk.W)

        # 当前选中的签证类型显示
        self.current_visa_label = ttk.Label(
            right_frame,
            text="请选择签证类型",
            foreground="#999999"
        )
        self.current_visa_label.pack(anchor=tk.W, pady=(5, 10))

        # 资料清单编辑区域
        materials_frame = ttk.Frame(right_frame)
        materials_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        materials_scrollbar = ttk.Scrollbar(materials_frame)
        materials_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 使用自定义Text控件
        self.visa_materials_text = CustomText(
            materials_frame,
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
        ttk.Button(right_button_frame, text="关闭", command=self.on_close).pack(side=tk.RIGHT)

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
        materials = self.visa_manager.get_visa_materials(visa_type)
        self.visa_materials_text.delete(1.0, tk.END)
        self.visa_materials_text.insert(1.0, "\n".join(materials))

    def add_visa_type(self):
        """添加新的签证类型"""
        dialog = tk.Toplevel(self.dialog)
        dialog.title("新增签证类型")
        dialog.geometry("450x400")
        dialog.resizable(True, True)
        dialog.transient(self.dialog)
        dialog.grab_set()

        # 计算窗口居中位置
        center_window(dialog, 450, 400)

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
            result["value"] = entry_var.get().strip()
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
        self.dialog.wait_window(dialog)

        new_type = result["value"]
        if not new_type:
            return

        if new_type in self.visa_manager.get_visa_types():
            CenteredMessageBox.showwarning("警告", "该签证类型已存在！", parent=self.dialog)
            return

        # 添加新的签证类型
        materials = result["materials"]
        if self.visa_manager.add_visa_type(new_type, materials):
            # 更新列表框
            self.visa_listbox.insert(tk.END, new_type)

            # 保存签证类型配置
            self.visa_manager.save_visa_types_to_config()

            # 选中新添加的签证类型
            self.visa_listbox.selection_clear(0, tk.END)
            self.visa_listbox.selection_set(tk.END)

            # 显示新添加的签证类型的资料清单
            self.on_visa_select(None)

            CenteredMessageBox.showinfo("成功", f"已成功添加签证类型：{new_type}", parent=self.dialog)

    def delete_visa_type(self):
        """删除选中的签证类型"""
        selection = self.visa_listbox.curselection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择要删除的签证类型！", parent=self.dialog)
            return

        visa_type = self.visa_listbox.get(selection[0])

        # 检查是否有客人使用该签证类型
        using_guests = [name for name, info in self.data_manager.get_all_guests().items()
                        if info["签证类型"] == visa_type]
        if using_guests:
            CenteredMessageBox.showwarning("警告",
                f"无法删除签证类型 '{visa_type}'，因为以下客人正在使用：\n" + "\n".join(using_guests),
                parent=self.dialog)
            return

        if CenteredMessageBox.askyesno("确认", f"确定要删除签证类型 '{visa_type}' 吗？", parent=self.dialog):
            if self.visa_manager.delete_visa_type(visa_type):
                # 更新列表框
                self.visa_listbox.delete(selection[0])

                # 清空编辑区域
                self.current_visa_label.config(text="请选择签证类型")
                self.visa_materials_text.delete(1.0, tk.END)

                # 保存签证类型配置
                self.visa_manager.save_visa_types_to_config()

                CenteredMessageBox.showinfo("成功", f"已删除签证类型：{visa_type}", parent=self.dialog)

    def save_visa_materials(self):
        """保存签证类型的资料清单"""
        selection = self.visa_listbox.curselection()
        if not selection:
            CenteredMessageBox.showwarning("警告", "请先选择签证类型！", parent=self.dialog)
            return

        visa_type = self.visa_listbox.get(selection[0])
        materials_text = self.visa_materials_text.get(1.0, tk.END).strip()

        if not materials_text:
            CenteredMessageBox.showwarning("警告", "资料清单不能为空！", parent=self.dialog)
            return

        materials = [line.strip() for line in materials_text.splitlines() if line.strip()]
        if not materials:
            CenteredMessageBox.showwarning("警告", "资料清单不能为空！", parent=self.dialog)
            return

        # 更新签证类型的资料清单
        if self.visa_manager.update_visa_type(visa_type, materials):
            # 更新使用该签证类型的客人的资料状态
            self._update_guests_materials(visa_type, materials)

            # 保存签证类型配置
            self.visa_manager.save_visa_types_to_config()

            CenteredMessageBox.showinfo("成功", f"已保存签证类型 '{visa_type}' 的资料清单！", parent=self.dialog)

    def _update_guests_materials(self, visa_type, new_materials):
        """更新使用该签证类型的客人的资料状态"""
        updated_guests = []
        for name, guest_info in self.data_manager.get_all_guests().items():
            if guest_info["签证类型"] == visa_type:
                current_status = guest_info["资料状态"]
                new_status = {}
                for material in new_materials:
                    if material.startswith('【') and material.endswith('】'):
                        # 【】括号内的内容也保存到资料状态中，但不参与计算
                        new_status[material] = True  # 设为True表示这只是分类标题
                    else:
                        new_status[material] = current_status.get(material, False)
                guest_info["资料状态"] = new_status
                updated_guests.append((name, guest_info))

        # 统一保存所有更新的客人信息
        for name, guest_info in updated_guests:
            self.data_manager.update_guest(name, guest_info)

    def reset_visa_materials(self):
        """重置签证类型的资料清单"""
        selection = self.visa_listbox.curselection()
        if not selection:
            return

        visa_type = self.visa_listbox.get(selection[0])
        materials = self.visa_manager.get_visa_materials(visa_type)
        self.visa_materials_text.delete(1.0, tk.END)
        self.visa_materials_text.insert(1.0, "\n".join(materials))

    def on_close(self):
        """关闭对话框"""
        self.result = True
        self.dialog.destroy()