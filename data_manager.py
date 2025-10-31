"""
数据管理模块 - JSON版本
负责JSON数据的读取、写入和统计功能
"""

import os
import json
from datetime import datetime
from constants import SAVE_FILE, DATA_DIRS
from utils import CenteredMessageBox, parse_datetime, ensure_directories, calculate_materials_completion


class DataManager:
    """数据管理类，负责所有数据操作 - JSON版本"""

    def __init__(self, visa_types):
        self.visa_types = visa_types
        self.data = {}
        self.modified = False

    def load_data(self):
        """从JSON文件加载数据"""
        if not os.path.exists(SAVE_FILE):
            self.create_empty_data_file()
            return {}

        try:
            with open(SAVE_FILE, 'r', encoding='utf-8') as f:
                json_data = json.load(f)

            # 兼容旧版本的数据格式
            if isinstance(json_data, dict) and 'guests' in json_data:
                # 新JSON格式
                data = json_data.get('guests', {})
            else:
                # 可能是旧版本转换的数据或直接的数据字典
                data = json_data if isinstance(json_data, dict) else {}

            # 确保数据格式正确
            if not isinstance(data, dict):
                print("数据格式错误，重新创建空数据文件")
                self.create_empty_data_file()
                return {}

            self.data = data
            self.modified = False
            return data

        except json.JSONDecodeError as e:
            print(f"JSON解析错误：{e}")
            CenteredMessageBox.showerror("错误", f"数据文件格式错误：{str(e)}")
            # 备份损坏的文件并创建新的
            self._backup_corrupted_file()
            self.create_empty_data_file()
            return {}
        except Exception as e:
            print(f"加载数据失败：{e}")
            CenteredMessageBox.showerror("错误", f"加载数据失败：{str(e)}")
            return {}

    def _backup_corrupted_file(self):
        """备份损坏的数据文件"""
        try:
            if os.path.exists(SAVE_FILE):
                backup_name = SAVE_FILE.replace('.json', '_corrupted_backup.json')
                os.rename(SAVE_FILE, backup_name)
                print(f"已将损坏的文件备份为：{backup_name}")
        except Exception as e:
            print(f"备份文件失败：{e}")

    def save_data(self):
        """保存数据到JSON文件"""
        try:
            # 确保目录存在
            os.makedirs(os.path.dirname(SAVE_FILE), exist_ok=True)

            # 检查文件是否已存在，如果存在则保留原有的created_time
            existing_created_time = None
            if os.path.exists(SAVE_FILE):
                try:
                    with open(SAVE_FILE, 'r', encoding='utf-8') as f:
                        existing_data = json.load(f)
                        existing_created_time = existing_data.get('created_time')
                except:
                    pass  # 如果读取失败，忽略并使用新的时间

            # 构建JSON数据结构
            json_data = {
                'version': '2.0',  # 版本号
                'created_time': existing_created_time or datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),  # 添加最后更新时间
                'guests': self.data
            }

            # 写入文件
            with open(SAVE_FILE, 'w', encoding='utf-8') as f:
                json.dump(json_data, f, ensure_ascii=False, indent=2)

            self.modified = False
            return True

        except PermissionError as e:
            print(f"文件权限错误：{e}")
            CenteredMessageBox.showerror("保存失败", f"文件权限错误，请确保文件未被其他程序打开：\n{SAVE_FILE}")
            return False
        except Exception as e:
            error_msg = f"保存数据失败：{str(e)}"
            print(error_msg)
            try:
                CenteredMessageBox.showerror("错误", error_msg)
            except:
                print(error_msg)
            return False

    def create_empty_data_file(self):
        """创建空的数据文件"""
        try:
            json_data = {
                'version': '2.0',
                'created_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'guests': {}
            }

            with open(SAVE_FILE, 'w', encoding='utf-8') as f:
                json.dump(json_data, f, ensure_ascii=False, indent=2)

            return True

        except Exception as e:
            print(f"创建空数据文件失败：{str(e)}")
            return False

    def ensure_data_files(self):
        """确保所有必要的数据文件存在"""
        # 确保数据目录存在
        ensure_directories(DATA_DIRS)

        # 确保主数据文件存在
        if not os.path.exists(SAVE_FILE):
            self.create_empty_data_file()

    def get_statistics(self):
        """获取统计信息"""
        if not self.data:
            return {}

        total_count = len(self.data)
        complete_count = 0
        incomplete_count = 0

        for guest_info in self.data.values():
            _, _, is_complete = calculate_materials_completion(guest_info["资料状态"])
            if is_complete:
                complete_count += 1
            else:
                incomplete_count += 1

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

        return {
            'total_count': total_count,
            'complete_count': complete_count,
            'incomplete_count': incomplete_count,
            'sent_count': sent_count,
            'issued_count': issued_count,
            'cancelled_count': cancelled_count,
            'unsent_count': unsent_count,
            'visa_stats': visa_stats
        }

    def is_modified(self):
        """检查数据是否已修改"""
        return self.modified

    def mark_modified(self):
        """标记数据为已修改"""
        self.modified = True

    def add_guest(self, name, guest_data):
        """添加客人"""
        self.data[name] = guest_data
        self.modified = True
        # 立即保存数据到文件
        self.save_data()

    def update_guest(self, name, guest_data):
        """更新客人信息"""
        if name in self.data:
            self.data[name] = guest_data
            self.modified = True
            # 立即保存数据到文件
            try:
                self.save_data()
                return True
            except Exception as e:
                print(f"保存客人数据失败：{e}")
                return False
        return False

    def delete_guest(self, name):
        """删除客人"""
        if name in self.data:
            del self.data[name]
            self.modified = True
            # 立即保存数据到文件
            self.save_data()
            return True
        return False

    def get_guest(self, name):
        """获取客人信息"""
        return self.data.get(name)

    def get_all_guests(self):
        """获取所有客人"""
        return self.data.copy()

    def export_to_excel(self, file_path):
        """导出数据到Excel文件（用于导出功能）"""
        try:
            # 尝试导入openpyxl用于导出
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill

            wb = Workbook()
            ws = wb.active
            ws.title = "客人数据"

            # 创建表头
            headers = ["姓名", "签证类型", "销售", "送签状态", "送签日期", "创建时间", "工作日数量"]

            # 获取所有资料项
            all_materials = set()
            for guest_info in self.data.values():
                all_materials.update(guest_info.get("资料状态", {}).keys())

            # 排序资料项
            sorted_materials = sorted(all_materials)
            headers.extend(sorted_materials)

            # 写入表头
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")

            # 写入数据
            for row_num, (name, guest_info) in enumerate(self.data.values(), 2):
                ws.cell(row=row_num, column=1, value=name)
                ws.cell(row=row_num, column=2, value=guest_info.get("签证类型", ""))
                ws.cell(row=row_num, column=3, value=guest_info.get("销售", ""))
                ws.cell(row=row_num, column=4, value=guest_info.get("送签状态", ""))
                ws.cell(row=row_num, column=5, value=guest_info.get("送签日期", ""))
                ws.cell(row=row_num, column=6, value=guest_info.get("创建时间", ""))
                ws.cell(row=row_num, column=7, value=guest_info.get("工作日数量", 5))

                # 写入资料状态
                materials_status = guest_info.get("资料状态", {})
                for col, material in enumerate(sorted_materials, 8):
                    status = materials_status.get(material, False)
                    ws.cell(row=row_num, column=col, value="✓" if status else "✗")
                    cell = ws.cell(row=row_num, column=col)
                    if status:
                        cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    else:
                        cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

            # 设置列宽
            for col in range(1, len(headers) + 1):
                ws.column_dimensions[chr(64 + col)].width = 15

            wb.save(file_path)
            wb.close()
            return True, "数据导出成功"

        except ImportError:
            return False, "缺少openpyxl库，无法导出Excel文件"
        except Exception as e:
            return False, f"导出失败：{str(e)}"

    def import_from_excel(self, file_path):
        """从Excel文件导入数据（用于导入功能）"""
        try:
            from openpyxl import load_workbook

            wb = load_workbook(file_path)
            ws = wb.active

            # 获取表头
            headers = []
            for cell in ws[1]:
                if cell.value:
                    headers.append(cell.value)

            if not headers:
                return False, "Excel文件没有表头"

            # 解析数据
            imported_data = {}
            name_col = headers.index("姓名") if "姓名" in headers else 0

            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue

                name = str(row[name_col]).strip()
                if not name:
                    continue

                # 解析客人数据
                guest_data = {
                    "签证类型": row[1] if len(row) > 1 and row[1] else "",
                    "销售": row[2] if len(row) > 2 and row[2] else "",
                    "送签状态": row[3] if len(row) > 3 and row[3] else "未送签",
                    "送签日期": str(row[4]) if len(row) > 4 and row[4] else "",
                    "创建时间": str(row[5]) if len(row) > 5 and row[5] else datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "工作日数量": int(row[6]) if len(row) > 6 and row[6] and isinstance(row[6], (int, float)) else 5,
                    "资料状态": {}
                }

                # 解析资料状态（从第8列开始）
                materials_status = {}
                for i, material in enumerate(headers[7:], 8):
                    if i < len(row) and row[i] is not None:
                        value = row[i]
                        if isinstance(value, str):
                            materials_status[material] = value in ["✓", "True", "true", "1"]
                        else:
                            materials_status[material] = bool(value)
                    else:
                        materials_status[material] = False

                guest_data["资料状态"] = materials_status
                imported_data[name] = guest_data

            wb.close()

            # 合并导入的数据
            self.data.update(imported_data)
            self.modified = True
            self.save_data()

            return True, f"成功导入 {len(imported_data)} 条客人数据"

        except ImportError:
            return False, "缺少openpyxl库，无法导入Excel文件"
        except Exception as e:
            return False, f"导入失败：{str(e)}"