# 03 - API参考

## 📚 API概览

本文档描述了签证资料收集系统的内部API接口，包括主要类和方法的详细说明。

**⚠️ 警告**: 当前版本存在安全问题，不建议在生产环境使用这些API。

---

## 🏗️ 核心类 API

### `VisaMaterialTracker` - 主应用类

**位置**: `main_app.py:38`

**类职责**: 系统主控制器，负责界面管理和业务协调

#### 构造函数
```python
def __init__(self, root: tk.Tk) -> None
```
**参数**:
- `root`: Tkinter根窗口对象

**功能**: 初始化应用程序，创建界面和加载数据

#### 主要方法

##### 界面初始化
```python
def _create_widgets(self) -> None
```
创建所有界面组件，包括三栏布局

##### 客户管理
```python
def _add_guest(self) -> None
```
添加新客户到系统

**处理流程**:
1. 获取输入的姓名、签证类型、销售信息
2. 验证输入数据
3. 调用`guest_manager.add_guest()`
4. 刷新界面显示

```python
def _delete_guest(self) -> None
```
删除选中的客户

**安全风险**: ⚠️ 缺乏权限验证，任何用户都可删除

##### 数据操作
```python
def _save_data(self) -> None
```
保存当前数据到Excel文件

**风险**: 🚨 无异常处理，可能导致数据丢失

```python
def _refresh_interface(self) -> None
```
刷新整个界面显示

---

### `DataManager` - 数据管理类

**位置**: `data_manager.py:25`

**类职责**: 负责Excel文件的读写和数据持久化

#### 构造函数
```python
def __init__(self, visa_types: Dict[str, List[str]]) -> None
```
**参数**:
- `visa_types`: 签证类型配置字典

#### 核心方法

##### 数据加载
```python
def load_data(self) -> Dict[str, Any]
```
从Excel文件加载所有客户数据

**返回值**: 客户数据字典

**异常处理**: ⚠️ 仅返回空字典，可能丢失数据

```python
def save_data(self) -> bool
```
保存数据到Excel文件

**返回值**: 保存成功返回True，失败返回False

**性能问题**: 大数据量时速度缓慢

##### 客户操作
```python
def add_guest(self, name: str, guest_data: Dict[str, Any]) -> None
```
添加新客户

**参数**:
- `name`: 客户姓名
- `guest_data`: 客户详细信息

```python
def update_guest(self, name: str, guest_data: Dict[str, Any]) -> bool
```
更新客户信息

**返回值**: 更新成功返回True

```python
def delete_guest(self, name: str) -> bool
```
删除客户

**安全风险**: 🚨 无确认机制，可能误删

##### 统计功能
```python
def get_statistics(self) -> Dict[str, Any]
```
获取系统统计信息

**返回值**: 包含各种统计数据的字典

**统计项**:
- 总客户数
- 资料完成情况
- 送签状态分布
- 签证类型分布

---

### `GuestManager` - 客户管理类

**位置**: `guest_manager.py:15`

#### 构造函数
```python
def __init__(self, data_manager: DataManager, visa_manager: VisaTypeManager) -> None
```

#### 主要方法

##### 客户生命周期
```python
def add_guest(self, name: str, visa_type: str, sales: str = "") -> str
```
添加新客户，自动处理重复姓名

**返回值**: 最终的客户姓名（可能添加序号）

```python
def update_material_status(self, name: str, material: str, status: bool) -> None
```
更新客户资料状态

**参数**:
- `name`: 客户姓名
- `material`: 资料项目名称
- `status`: 完成状态

```python
def update_send_status(self, name: str, status: str) -> None
```
更新送签状态

**自动处理**: 状态变为"已送签"时自动设置送签日期

##### 文件操作
```python
def create_user_materials_folder(self, name: str) -> None
```
为客户创建资料文件夹

**路径安全**: 🚨 存在路径遍历漏洞

```python
def open_user_materials_folder(self, name: str) -> bool
```
打开客户资料文件夹

**返回值**: 成功打开返回True

##### 数据导出
```python
def export_data_to_excel(self, file_path: str) -> Tuple[bool, str]
```
导出客户数据到Excel文件

**返回值**: (成功状态, 消息)

```python
def import_data_from_excel(self, file_path: str) -> Tuple[bool, str]
```
从Excel文件导入数据

**安全风险**: ⚠️ 缺乏数据验证

---

### `VisaTypeManager` - 签证类型管理类

**位置**: `visa_manager.py:24`

#### 主要方法

##### 签证类型管理
```python
def get_visa_types(self) -> Dict[str, List[str]]
```
获取所有签证类型配置

```python
def get_visa_materials(self, visa_type: str) -> List[str]
```
获取指定签证类型的资料清单

```python
def add_visa_type(self, visa_type: str, materials: List[str]) -> bool
```
添加新的签证类型

**返回值**: 添加成功返回True

##### 配置持久化
```python
def load_visa_types_from_excel(self) -> None
```
从Excel配置文件加载签证类型

```python
def save_visa_types_to_excel(self) -> None
```
保存签证类型配置到Excel

---

### `HolidayManager` - 假日管理类

**位置**: `holiday_manager.py`

#### 主要方法

```python
def is_nth_workday_reached(self, start_date: str, n: int) -> bool
```
检查从开始日期起是否已过第n个工作日

**参数**:
- `start_date`: 开始日期 (YYYY-MM-DD)
- `n`: 工作日数量

**返回值**: 已达到返回True

---

## 🎨 UI组件 API

### `CustomListbox` - 自定义列表框

**位置**: `ui_components.py:14`

**特性**: 防止失去选择状态

#### 主要方法
```python
def force_selection(self, index: int) -> None
```
强制选择指定项

```python
def curselection(self) -> Tuple[int, ...]
```
获取当前选择，自动恢复失去的选择

### `EditableTreeview` - 可编辑表格

**位置**: `ui_components.py`

**特性**: 支持单元格编辑

#### 事件处理
```python
def _on_cell_edited(self, event: Event) -> None
```
处理单元格编辑完成事件

---

## 🔧 工具函数 API

### 文件操作工具

**位置**: `utils.py`

```python
def open_folder(folder_path: str) -> bool
```
打开系统文件管理器到指定路径

**安全风险**: 🚨 路径注入风险

```python
def copy_to_clipboard(text: str) -> bool
```
复制文本到系统剪贴板

### 日期时间工具

```python
def parse_datetime(date_str: str) -> datetime
```
解析日期时间字符串

**支持格式**:
- "YYYY-MM-DD HH:MM:SS"
- "YYYY-MM-DD"

```python
def validate_date_format(date_str: str) -> Tuple[bool, str]
```
验证日期格式是否正确

**返回值**: (是否有效, 错误信息)

### 消息框工具

**位置**: `utils.py:40`

```python
class CenteredMessageBox:
    @staticmethod
    def showinfo(title: str, message: str, parent=None) -> None

    @staticmethod
    def showwarning(title: str, message: str, parent=None) -> None

    @staticmethod
    def showerror(title: str, message: str, parent=None) -> None

    @staticmethod
    def askyesno(title: str, message: str, parent=None) -> bool
```

所有消息框都会自动居中显示

---

## 📊 数据模型

### 客户数据结构

```python
GuestData = {
    "签证类型": str,           # 签证类型名称
    "销售": str,              # 销售人员姓名
    "送签状态": str,          # 未送签|已送签|已出签|已取消
    "送签日期": str,          # YYYY-MM-DD格式
    "创建时间": str,          # YYYY-MM-DD HH:MM:SS格式
    "工作日数量": int,        # 默认5
    "资料状态": {             # 资料完成状态字典
        "资料项目名": bool,   # True=已完成, False=未完成
        # ...
    }
}
```

### 签证类型数据结构

```python
VisaTypeConfig = {
    "签证类型名称": [
        "资料项目1",
        "资料项目2",
        # ...
    ],
    # ...
}
```

---

## 🚨 API安全警告

### 高风险API

1. **文件操作API**
   - `create_user_materials_folder()`
   - `open_folder()`
   - 所有Excel文件操作

2. **数据修改API**
   - `delete_guest()`
   - `update_guest()`
   - `save_data()`

3. **导入导出API**
   - `import_data_from_excel()`
   - `export_data_to_excel()`

### 使用建议

1. **输入验证**: 所有用户输入必须严格验证
2. **权限控制**: 实现基于角色的访问控制
3. **日志记录**: 记录所有关键操作
4. **错误处理**: 完善异常处理机制
5. **数据备份**: 定期备份重要数据

---

**📋 相关文档**: [系统架构](./02-系统架构.md) | [开发指南](./05-开发指南.md) | [问题修复清单](./07-问题修复清单.md)