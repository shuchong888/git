#!/usr/bin/env python3
"""
数据格式转换器
支持不同数据格式之间的转换，带有图形界面操作
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import json
import os
from datetime import datetime
from typing import Dict, List, Any, Optional
import shutil
try:
    import openpyxl
    EXCEL_SUPPORT = True
except ImportError:
    EXCEL_SUPPORT = False
    print("警告: openpyxl未安装，Excel功能将不可用")

class DataFormatConverter:
    """数据格式转换器核心类"""

    def __init__(self):
        self.supported_formats = {
            "excel_to_json": "Excel文件转JSON",
            "current_format": "当前格式 (guest_data.json + visa_materials_data.json)",
            "unified_format": "统一格式 (new_data_format.json)"
        }

    def detect_format(self, file_path: str) -> Optional[str]:
        """检测文件格式"""
        if not os.path.exists(file_path):
            return None

        file_ext = os.path.splitext(file_path)[1].lower()

        if file_ext == '.json':
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)

                # 检测是否为当前格式
                if 'visa_types' in data and 'default_materials' in str(data):
                    return "current_format"
                # 检测是否为统一格式
                elif 'guests' in data and 'materials' in str(data):
                    return "unified_format"
                # 其他JSON格式
                else:
                    return "unknown_json"
            except:
                return None

        elif file_ext == '.xlsx':
            return "excel_format"

        return None

    def convert_current_to_unified(self, guest_data_path: str, visa_materials_path: str, output_path: str) -> bool:
        """将当前格式转换为统一格式"""
        try:
            # 读取当前格式数据
            with open(guest_data_path, 'r', encoding='utf-8') as f:
                guest_data = json.load(f)

            with open(visa_materials_path, 'r', encoding='utf-8') as f:
                visa_materials = json.load(f)

            # 构建统一格式
            unified_data = {
                "version": "3.0",
                "created_date": datetime.now().strftime("%Y-%m-%d"),
                "last_updated": datetime.now().isoformat(),
                "conversion_info": {
                    "converted_from": "current_format",
                    "conversion_time": datetime.now().isoformat(),
                    "source_files": {
                        "guest_data": guest_data_path,
                        "visa_materials": visa_materials_path
                    }
                },
                "visa_types": {},
                "guests": {}
            }

            # 转换签证类型配置
            for visa_name, visa_info in visa_materials.get('visa_types', {}).items():
                unified_data['visa_types'][visa_name] = {
                    "id": visa_info.get('id', f"visa_{visa_name}"),
                    "description": visa_info.get('description', ''),
                    "default_materials": visa_info.get('default_materials', []),
                    "category": visa_info.get('category', '标准签证'),
                    "processing_time": visa_info.get('processing_time', 5),
                    "requirements": visa_info.get('requirements', {})
                }

            # 转换客人数据
            for guest_name, guest_info in guest_data.get('guests', {}).items():
                # 获取对应的签证类型
                visa_type = guest_info.get('签证类型', '')

                unified_data['guests'][guest_name] = {
                    "id": f"guest_{guest_name.replace(' ', '_').replace(',', '')}",
                    "visa_type": visa_type,
                    "created_date": guest_info.get('创建时间', datetime.now().strftime("%Y-%m-%d %H:%M:%S")).split(' ')[0],
                    "last_updated": datetime.now().isoformat(),
                    "personal_info": {
                        "销售": guest_info.get('销售', ''),
                        "送签状态": guest_info.get('送签状态', ''),
                        "送签日期": guest_info.get('送签日期', ''),
                        "工作日数量": guest_info.get('工作日数量', 0),
                        "创建时间": guest_info.get('创建时间', ''),
                        "备注": guest_info.get('备注', '')
                    },
                    "materials": {},
                    "custom_materials": []
                }

                # 转换资料状态
                materials_status = guest_info.get('资料状态', {})
                for material_name, status in materials_status.items():
                    unified_data['guests'][guest_name]['materials'][material_name] = {
                        "status": bool(status),
                        "last_updated": datetime.now().isoformat(),
                        "notes": ""
                    }

            # 保存统一格式数据
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(unified_data, f, ensure_ascii=False, indent=2)

            return True

        except Exception as e:
            print(f"转换错误: {e}")
            return False

    def convert_unified_to_current(self, unified_data_path: str, guest_output_path: str, visa_output_path: str) -> bool:
        """将统一格式转换为当前格式"""
        try:
            with open(unified_data_path, 'r', encoding='utf-8') as f:
                unified_data = json.load(f)

            # 构建当前格式的客人数据
            guest_data = {
                "version": "2.0",
                "created_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "guests": {}
            }

            # 构建当前格式的签证材料数据
            visa_materials = {
                "version": "2.0",
                "created_date": datetime.now().strftime("%Y-%m-%d"),
                "last_updated": datetime.now().isoformat(),
                "visa_types": {}
            }

            # 转换签证类型
            for visa_name, visa_info in unified_data.get('visa_types', {}).items():
                visa_materials['visa_types'][visa_name] = {
                    "id": visa_info.get('id', f"visa_{visa_name}"),
                    "description": visa_info.get('description', ''),
                    "default_materials": visa_info.get('default_materials', []),
                    "category": visa_info.get('category', '标准签证'),
                    "processing_time": visa_info.get('processing_time', 5),
                    "requirements": visa_info.get('requirements', {})
                }

            # 转换客人数据
            for guest_name, guest_info in unified_data.get('guests', {}).items():
                personal_info = guest_info.get('personal_info', {})

                guest_data['guests'][guest_name] = {
                    "签证类型": guest_info.get('visa_type', ''),
                    "销售": personal_info.get('销售', ''),
                    "送签状态": personal_info.get('送签状态', ''),
                    "送签日期": personal_info.get('送签日期', ''),
                    "创建时间": personal_info.get('创建时间', ''),
                    "工作日数量": personal_info.get('工作日数量', 0),
                    "备注": personal_info.get('备注', ''),
                    "资料状态": {}
                }

                # 转换资料状态
                materials = guest_info.get('materials', {})
                for material_name, material_info in materials.items():
                    guest_data['guests'][guest_name]['资料状态'][material_name] = material_info.get('status', False)

            # 保存文件
            with open(guest_output_path, 'w', encoding='utf-8') as f:
                json.dump(guest_data, f, ensure_ascii=False, indent=2)

            with open(visa_output_path, 'w', encoding='utf-8') as f:
                json.dump(visa_materials, f, ensure_ascii=False, indent=2)

            return True

        except Exception as e:
            print(f"转换错误: {e}")
            return False

    def convert_excel_to_json(self, excel_path: str, output_path: str, conversion_type: str = "auto") -> bool:
        """将Excel文件转换为JSON格式"""
        if not EXCEL_SUPPORT:
            print("错误: openpyxl未安装，无法处理Excel文件")
            return False

        try:
            # 加载Excel文件
            workbook = openpyxl.load_workbook(excel_path, data_only=True)

            # 根据转换类型选择处理方式
            if conversion_type == "visa_materials":
                return self._convert_excel_to_visa_materials(workbook, output_path)
            elif conversion_type == "guest_data":
                return self._convert_excel_to_guest_data(workbook, output_path)
            else:  # auto
                # 自动检测转换类型
                if self._is_visa_materials_excel(workbook):
                    return self._convert_excel_to_visa_materials(workbook, output_path)
                else:
                    return self._convert_excel_to_guest_data(workbook, output_path)

        except Exception as e:
            print(f"Excel转换错误: {e}")
            return False

    def _is_visa_materials_excel(self, workbook) -> bool:
        """检测是否为签证材料Excel文件"""
        try:
            # 检查是否有多个签证类型工作表
            sheet_names = workbook.sheetnames
            visa_keywords = ["签证", "单次", "三年", "多次", "五年"]

            for sheet_name in sheet_names:
                if any(keyword in sheet_name for keyword in visa_keywords):
                    return True
            return False
        except:
            return False

    def _convert_excel_to_visa_materials(self, workbook, output_path: str) -> bool:
        """将Excel转换为签证材料JSON格式"""
        try:
            # 创建标准格式的签证材料数据 (匹配visa_materials_data.json格式)
            visa_data = {
                "version": "2.0",
                "created_date": datetime.now().strftime("%Y-%m-%d"),
                "last_updated": datetime.now().isoformat(),
                "visa_types": {}
            }

            # 遍历所有工作表
            for sheet_name in workbook.sheetnames:
                if sheet_name == "统计":
                    continue  # 跳过统计页面

                worksheet = workbook[sheet_name]

                # 读取签证类型信息
                visa_type_info = {
                    "id": f"visa_{sheet_name.replace('（', '_').replace('）', '_').replace('，', '_')}",
                    "description": f"从Excel迁移的{sheet_name}",
                    "default_materials": [],
                    "category": "标准签证",
                    "processing_time": 5,
                    "requirements": {}
                }

                # 读取材料清单 - 按列读取，更准确
                materials = []
                for col in worksheet.iter_cols(values_only=True):
                    for cell in col:
                        if cell and isinstance(cell, str) and cell.strip():
                            material = cell.strip()
                            # 检查是否为材料项（包含括号或描述性文字）
                            if (material and
                                len(material) > 5 and  # 过滤太短的文字
                                not material.startswith('签证类型') and
                                not material.startswith('材料') and
                                not material.startswith('【') and
                                not material.isdigit() and
                                # 过滤统计数据
                                not '/' in material and
                                not '%' in material and
                                not material.replace('.', '').replace('/', '').isdigit() and
                                # 检查是否包含材料关键词
                                ('复印件' in material or '原件' in material or
                                 '证明' in material or '照片' in material or
                                 '资料表' in material or '护照' in material or
                                 '身份证' in material or '户口本' in material or
                                 '居住证' in material or '流水' in material or
                                 '预订单' in material or '正反面' in material or
                                 '（' in material or '）' in material)):
                                if material not in materials:
                                    materials.append(material)

                # 按顺序整理材料（【分类标题】在前，具体材料在后）
                organized_materials = []
                categories = ["【基本资料】", "【收入证明】", "【资产证明】", "【行程安排】", "【婚姻状况证明】", "【其他】"]

                # 先添加分类标题
                for material in materials:
                    if material.startswith('【') and material.endswith('】'):
                        organized_materials.append(material)

                # 再添加具体材料
                for material in materials:
                    if not material.startswith('【') or not material.endswith('】'):
                        organized_materials.append(material)

                visa_type_info["default_materials"] = organized_materials

                # 添加到结果中
                visa_data["visa_types"][sheet_name] = visa_type_info

            # 保存JSON文件
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(visa_data, f, ensure_ascii=False, indent=2)

            print(f"成功转换签证材料数据，共 {len(visa_data['visa_types'])} 个签证类型")
            return True

        except Exception as e:
            print(f"签证材料格式转换错误: {e}")
            return False

    def _convert_excel_to_guest_data(self, workbook, output_path: str) -> bool:
        """将Excel转换为客人数据JSON格式"""
        try:
            # 创建标准格式的客人数据 (匹配guest_data.json格式)
            guest_data = {
                "version": "2.0",
                "created_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "guests": {}
            }

            # 使用活动工作表
            worksheet = workbook.active

            # 读取表头
            headers = []
            for row in worksheet.iter_rows(max_row=1, values_only=True):
                headers = [cell for cell in row if cell is not None]
                break

            # 查找关键列的索引
            name_col = 0
            visa_type_col = self._find_column_index(headers, ["签证类型", "签证种类"])
            sales_col = self._find_column_index(headers, ["销售", "销售人员"])
            status_col = self._find_column_index(headers, ["送签状态", "状态"])
            date_col = self._find_column_index(headers, ["送签日期", "日期"])

            # 读取数据行
            for row_num, row in enumerate(worksheet.iter_rows(min_row=2, values_only=True), start=2):
                if not any(row):
                    continue  # 跳过空行

                # 获取客人姓名
                guest_name = str(row[name_col]).strip() if row[name_col] else f"客人_{row_num}"
                if not guest_name or guest_name == "None":
                    continue

                # 创建客人记录
                guest_record = {
                    "签证类型": str(row[visa_type_col]).strip() if visa_type_col < len(row) and row[visa_type_col] else "",
                    "销售": str(row[sales_col]).strip() if sales_col < len(row) and row[sales_col] else "",
                    "送签状态": str(row[status_col]).strip() if status_col < len(row) and row[status_col] else "",
                    "送签日期": str(row[date_col]).strip() if date_col < len(row) and row[date_col] else "",
                    "创建时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "工作日数量": 5,
                    "资料状态": {}
                }

                # TODO: 根据签证类型添加材料状态字段
                visa_type = guest_record["签证类型"]
                if visa_type:
                    guest_record["资料状态"] = self._create_default_materials_status(visa_type)

                guest_data["guests"][guest_name] = guest_record

            # 保存JSON文件
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(guest_data, f, ensure_ascii=False, indent=2)

            print(f"成功转换客人数据，共 {len(guest_data['guests'])} 个客人")
            return True

        except Exception as e:
            print(f"客人数据格式转换错误: {e}")
            return False

    def _find_column_index(self, headers: List, keywords: List) -> int:
        """查找列索引"""
        for i, header in enumerate(headers):
            if header and any(keyword in str(header) for keyword in keywords):
                return i
        return -1

    def _create_default_materials_status(self, visa_type: str) -> Dict[str, bool]:
        """根据签证类型创建默认材料状态"""
        # 这里可以根据签证类型返回对应的材料清单
        # 为简化，先返回一些通用材料
        common_materials = [
            "签证资料表（正反面打印+亲笔签名）",
            "白底2寸彩照2张（35mm×45mm）",
            "护照（有效期6个月以上）",
            "身份证复印件（正反面同页A4）",
            "户口本复印件"
        ]

        return {material: False for material in common_materials}

    def get_excel_sheets(self, excel_path: str) -> List[str]:
        """获取Excel文件中的所有工作表名称"""
        if not EXCEL_SUPPORT:
            return []

        try:
            workbook = openpyxl.load_workbook(excel_path, read_only=True)
            return workbook.sheetnames
        except Exception as e:
            print(f"获取工作表列表错误: {e}")
            return []

    def backup_file(self, file_path: str) -> str:

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        file_dir = os.path.dirname(file_path)
        file_name = os.path.basename(file_path)
        name, ext = os.path.splitext(file_name)

        backup_path = os.path.join(file_dir, f"{name}_backup_{timestamp}{ext}")
        shutil.copy2(file_path, backup_path)
        return backup_path

class DataConverterGUI:
    """数据格式转换器图形界面"""

    def __init__(self):
        self.converter = DataFormatConverter()
        self.setup_ui()

    def setup_ui(self):
        """设置用户界面"""
        self.root = tk.Tk()
        self.root.title("数据格式转换器")
        self.root.geometry("900x700")
        self.root.configure(bg='#f0f0f0')

        # 主标题
        title_frame = tk.Frame(self.root, bg='#2c3e50', height=60)
        title_frame.pack(fill=tk.X, padx=0, pady=0)
        title_frame.pack_propagate(False)

        title_label = tk.Label(title_frame, text="数据格式转换器",
                              font=('微软雅黑', 18, 'bold'),
                              fg='white', bg='#2c3e50')
        title_label.pack(expand=True)

        # 主要内容区域
        main_frame = tk.Frame(self.root, bg='#f0f0f0')
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # 转换选项区域
        options_frame = tk.LabelFrame(main_frame, text="转换选项",
                                     font=('微软雅黑', 12, 'bold'),
                                     bg='#f0f0f0', padx=15, pady=15)
        options_frame.pack(fill=tk.X, pady=(0, 20))

        # 源格式选择
        tk.Label(options_frame, text="源格式:", font=('微软雅黑', 10),
                bg='#f0f0f0').grid(row=0, column=0, sticky='w', pady=5)

        self.source_format = ttk.Combobox(options_frame, width=40, state='readonly')
        self.source_format['values'] = list(self.converter.supported_formats.values())
        self.source_format.grid(row=0, column=1, pady=5, padx=(10, 0))
        self.source_format.bind('<<ComboboxSelected>>', self.on_source_format_changed)

        # 目标格式选择
        tk.Label(options_frame, text="目标格式:", font=('微软雅黑', 10),
                bg='#f0f0f0').grid(row=1, column=0, sticky='w', pady=5)

        self.target_format = ttk.Combobox(options_frame, width=40, state='readonly')
        self.target_format['values'] = list(self.converter.supported_formats.values())
        self.target_format.grid(row=1, column=1, pady=5, padx=(10, 0))

        # 文件选择区域
        files_frame = tk.LabelFrame(main_frame, text="文件选择",
                                   font=('微软雅黑', 12, 'bold'),
                                   bg='#f0f0f0', padx=15, pady=15)
        files_frame.pack(fill=tk.X, pady=(0, 20))

        # 动态创建文件选择控件
        self.file_widgets = []
        self.create_file_selection_widgets(files_frame)

        # 操作按钮
        buttons_frame = tk.Frame(main_frame, bg='#f0f0f0')
        buttons_frame.pack(fill=tk.X, pady=(0, 20))

        self.convert_btn = tk.Button(buttons_frame, text="开始转换",
                                    command=self.start_conversion,
                                    font=('微软雅黑', 12, 'bold'),
                                    bg='#27ae60', fg='white',
                                    padx=20, pady=10)
        self.convert_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.backup_btn = tk.Button(buttons_frame, text="备份原文件",
                                   command=self.backup_files,
                                   font=('微软雅黑', 10),
                                   bg='#f39c12', fg='white',
                                   padx=15, pady=8)
        self.backup_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 日志显示区域
        log_frame = tk.LabelFrame(main_frame, text="转换日志",
                                 font=('微软雅黑', 12, 'bold'),
                                 bg='#f0f0f0', padx=15, pady=15)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=10,
                                                  font=('Consolas', 9),
                                                  wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # 状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_bar = tk.Label(self.root, textvariable=self.status_var,
                             bd=1, relief=tk.SUNKEN, anchor=tk.W,
                             font=('微软雅黑', 9))
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.log_message("数据格式转换器已启动")

    def create_file_selection_widgets(self, parent):
        """创建文件选择控件"""
        # 清除现有控件
        for widget in self.file_widgets:
            widget.destroy()
        self.file_widgets.clear()

        # 默认创建基础文件选择控件
        row = 0

        # 输入文件1
        tk.Label(parent, text="输入文件1:", font=('微软雅黑', 10),
                bg='#f0f0f0').grid(row=row, column=0, sticky='w', pady=5)

        self.input_file1_var = tk.StringVar()
        entry1 = tk.Entry(parent, textvariable=self.input_file1_var, width=50)
        entry1.grid(row=row, column=1, pady=5, padx=(10, 5))
        self.file_widgets.append(entry1)

        btn1 = tk.Button(parent, text="浏览", command=lambda: self.browse_file(self.input_file1_var, "json"),
                        font=('微软雅黑', 9), bg='#3498db', fg='white', padx=10)
        btn1.grid(row=row, column=2, pady=5)
        self.file_widgets.append(btn1)

        # 输入文件2
        row += 1
        tk.Label(parent, text="输入文件2:", font=('微软雅黑', 10),
                bg='#f0f0f0').grid(row=row, column=0, sticky='w', pady=5)

        self.input_file2_var = tk.StringVar()
        entry2 = tk.Entry(parent, textvariable=self.input_file2_var, width=50)
        entry2.grid(row=row, column=1, pady=5, padx=(10, 5))
        self.file_widgets.append(entry2)

        btn2 = tk.Button(parent, text="浏览", command=lambda: self.browse_file(self.input_file2_var, "json"),
                        font=('微软雅黑', 9), bg='#3498db', fg='white', padx=10)
        btn2.grid(row=row, column=2, pady=5)
        self.file_widgets.append(btn2)

        # 输出文件
        row += 1
        tk.Label(parent, text="输出文件:", font=('微软雅黑', 10),
                bg='#f0f0f0').grid(row=row, column=0, sticky='w', pady=5)

        self.output_file_var = tk.StringVar()
        entry3 = tk.Entry(parent, textvariable=self.output_file_var, width=50)
        entry3.grid(row=row, column=1, pady=5, padx=(10, 5))
        self.file_widgets.append(entry3)

        btn3 = tk.Button(parent, text="浏览", command=lambda: self.browse_file(self.output_file_var, "save"),
                        font=('微软雅黑', 9), bg='#3498db', fg='white', padx=10)
        btn3.grid(row=row, column=2, pady=5)
        self.file_widgets.append(btn3)

    def on_source_format_changed(self, event=None):
        """源格式改变时的处理"""
        source_format = self.source_format.get()

        # 根据源格式调整界面
        if "Excel文件转JSON" in source_format:
            self.input_file1_var.set(os.path.join(os.getcwd(), "visa_materials_data.xlsx"))
            self.input_file2_var.set("")
            self.output_file_var.set(os.path.join(os.getcwd(), "converted_from_excel.json"))
        elif "当前格式" in source_format:
            self.input_file1_var.set(os.path.join(os.getcwd(), "guest_data.json"))
            self.input_file2_var.set(os.path.join(os.getcwd(), "visa_materials_data.json"))
            self.output_file_var.set(os.path.join(os.getcwd(), "converted_unified_data.json"))
        elif "统一格式" in source_format:
            self.input_file1_var.set(os.path.join(os.getcwd(), "new_data_format.json"))
            self.input_file2_var.set("")
            self.output_file_var.set(os.path.join(os.getcwd(), "converted_current_format"))

    def browse_file(self, var_var, mode="open"):
        """浏览文件"""
        if mode == "save":
            file_path = filedialog.asksaveasfilename(
                defaultextension=".json",
                filetypes=[("JSON文件", "*.json"), ("所有文件", "*.*")]
            )
        else:
            # 检查选择的源格式
            source_format = self.source_format.get()
            if "Excel文件转JSON" in source_format:
                # Excel转换模式，优先选择Excel文件
                file_path = filedialog.askopenfilename(
                    filetypes=[
                        ("Excel文件", "*.xlsx"),
                        ("Excel文件", "*.xls"),
                        ("所有文件", "*.*")
                    ]
                )
            else:
                # 其他模式，优先选择JSON文件
                file_path = filedialog.askopenfilename(
                    filetypes=[("JSON文件", "*.json"), ("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
                )

        if file_path:
            var_var.set(file_path)

    def log_message(self, message):
        """添加日志消息"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def backup_files(self):
        """备份文件"""
        files_to_backup = []

        if self.input_file1_var.get():
            files_to_backup.append(self.input_file1_var.get())
        if self.input_file2_var.get():
            files_to_backup.append(self.input_file2_var.get())

        if not files_to_backup:
            messagebox.showwarning("警告", "没有选择需要备份的文件")
            return

        backup_count = 0
        for file_path in files_to_backup:
            if os.path.exists(file_path):
                backup_path = self.converter.backup_file(file_path)
                if backup_path:
                    self.log_message(f"已备份: {file_path} -> {backup_path}")
                    backup_count += 1
                else:
                    self.log_message(f"备份失败: {file_path}")
            else:
                self.log_message(f"文件不存在，跳过备份: {file_path}")

        if backup_count > 0:
            messagebox.showinfo("完成", f"已成功备份 {backup_count} 个文件")
        else:
            messagebox.showwarning("警告", "没有文件被备份")

    def start_conversion(self):
        """开始转换"""
        source_format = self.source_format.get()
        target_format = self.target_format.get()

        if not source_format:
            messagebox.showwarning("警告", "请选择源格式")
            return

        if "Excel文件转JSON" in source_format:
            # Excel到JSON转换
            self.start_excel_to_json_conversion()
            return

        # 其他类型的转换检查
        if not target_format:
            messagebox.showwarning("警告", "请选择目标格式")
            return

        if source_format == target_format:
            messagebox.showwarning("警告", "源格式和目标格式不能相同")
            return

        self.convert_btn.config(state=tk.DISABLED)
        self.status_var.set("转换中...")
        self.log_message("开始数据格式转换...")

        try:
            success = False

            # 当前格式 -> 统一格式
            if "当前格式" in source_format and "统一格式" in target_format:
                input1 = self.input_file1_var.get()
                input2 = self.input_file2_var.get()
                output = self.output_file_var.get()

                if not all([input1, input2, output]):
                    messagebox.showwarning("警告", "请选择所有必需的文件")
                    return

                self.log_message(f"转换类型: 当前格式 -> 统一格式")
                self.log_message(f"输入文件1: {input1}")
                self.log_message(f"输入文件2: {input2}")
                self.log_message(f"输出��件: {output}")

                success = self.converter.convert_current_to_unified(input1, input2, output)

            # 统一格式 -> 当前格式
            elif "统一格式" in source_format and "当前格式" in target_format:
                input1 = self.input_file1_var.get()
                output_base = self.output_file_var.get()

                if not input1 or not output_base:
                    messagebox.showwarning("警告", "请选择输入文件和输出路径")
                    return

                guest_output = f"{output_base}_guest_data.json"
                visa_output = f"{output_base}_visa_materials_data.json"

                self.log_message(f"转换类型: 统一格式 -> 当前格式")
                self.log_message(f"输入文件: {input1}")
                self.log_message(f"输出文件1: {guest_output}")
                self.log_message(f"输出文件2: {visa_output}")

                success = self.converter.convert_unified_to_current(input1, guest_output, visa_output)

            else:
                messagebox.showinfo("提示", "该转换功能暂未实现")
                return

            if success:
                self.log_message("转换完成！")
                messagebox.showinfo("成功", "数据格式转换成功完成！")
                self.status_var.set("转换完成")
            else:
                self.log_message("转换失败！")
                messagebox.showerror("失败", "数据格式转换失败，请检查文件格式和权限")
                self.status_var.set("转换失败")

        except Exception as e:
            error_msg = f"转换过程中发生错误: {str(e)}"
            self.log_message(error_msg)
            messagebox.showerror("错误", error_msg)
            self.status_var.set("转换出错")

        finally:
            self.convert_btn.config(state=tk.NORMAL)

    def start_excel_to_json_conversion(self):
        """开始Excel到JSON转换"""
        input_file = self.input_file1_var.get()
        output_file = self.output_file_var.get()

        if not input_file:
            messagebox.showwarning("警告", "请选择Excel文件")
            return

        if not output_file:
            messagebox.showwarning("警告", "请选择输出文件路径")
            return

        if not os.path.exists(input_file):
            messagebox.showwarning("警告", f"文件不存在: {input_file}")
            return

        self.convert_btn.config(state=tk.DISABLED)
        self.status_var.set("转换中...")
        self.log_message("开始Excel到JSON转换...")

        try:
            self.log_message(f"输入Excel文件: {input_file}")
            self.log_message(f"输出JSON文件: {output_file}")

            # 自动检测转换类型并执行转换
            success = self.converter.convert_excel_to_json(input_file, output_file, "auto")

            if success:
                self.log_message("Excel到JSON转换完成！")
                messagebox.showinfo("成功", "Excel文件已成功转换为JSON格式！")
                self.status_var.set("转换完成")
            else:
                self.log_message("转换失败！")
                messagebox.showerror("失败", "Excel到JSON转换失败，请检查文件格式")
                self.status_var.set("转换失败")

        except Exception as e:
            error_msg = f"转换过程中发生错误: {str(e)}"
            self.log_message(error_msg)
            messagebox.showerror("错误", error_msg)
            self.status_var.set("转换出错")

        finally:
            self.convert_btn.config(state=tk.NORMAL)

    def run(self):
        """运行界面"""
        self.root.mainloop()

def main():
    """主函数"""
    app = DataConverterGUI()
    app.run()

if __name__ == "__main__":
    main()