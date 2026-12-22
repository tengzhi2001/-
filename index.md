---
title: 数字化文件制作系统
---

# 数字化文件制作系统

基于 PySide6 的 Windows 桌面文件批处理工具，面向资料整理场景，提供文件夹整理、文件批量重命名、PDF/Excel 数据提取与 Excel 预览能力。

- 界面：PySide6（Qt Widgets），统一浅色主题
- 数据处理：pandas、openpyxl、pdfplumber
- 架构：View（界面）→ Controller（流程与状态）→ Core（业务）/ Threads（耗时任务）

---

## 1. 功能概览

### 1.1 文件夹操作

- 提取目标文件夹下所有子文件夹中的文件，提取前检测重名冲突，冲突文件自动追加序号后缀
- 提取二级文件夹
- 提取文件夹名并生成 Excel
- 生成 Mapping 表
- 按 Excel 内容批量重命名文件夹
- 按文件名关键字整理文件
- 按 Excel 内容整理文件夹
- 撤销上一步操作

### 1.2 文件重命名

- 按 Excel 内容批量重命名文件
- 添加/删除前缀、后缀（支持分隔符与流水号）
- 批量替换文件名关键词
- 提取文件名到 Excel
- 撤销上一步操作

### 1.3 Excel 数据提取

- PDF 批量转 Excel（依赖文本型 PDF）
- 清理 Excel 空白单元格
- 数据映射配置：表头单元格、数据单元格、自定义列名
- 映射输入框与 Excel 预览联动：双击单元格自动填写、输入框之间支持键盘导航
- 映射模板的保存、加载与清空
- 按映射关系批量提取并合并 Excel 数据
- Excel 预览与全屏预览

---

## 2. 技术栈与运行环境

| 项目 | 版本 / 说明 |
| --- | --- |
| 操作系统 | Windows |
| Python | 3.12（本机验证环境 3.12.10） |
| PySide6 | >= 6.5（本机验证环境 6.11.1） |
| pandas | >= 1.5（本机验证环境 3.0.3） |
| openpyxl | >= 3.1（本机验证环境 3.1.5） |
| pdfplumber | >= 0.10（本机验证环境 0.11.10） |


---

## 3. 快速开始

项目根目录为 `pdf_renamer_project`。本机已配置 `.venv`，推荐直接使用虚拟环境中的解释器。

```powershell
cd c:\Users\admin\Desktop\d\pdf_renamer_project

# 方式一：激活虚拟环境
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py

# 方式二：不激活，直接运行
& .\.venv\Scripts\python.exe main.py
```

如果 PowerShell 禁止执行脚本：

```powershell
Set-ExecutionPolicy -Scope Process Bypass
```

首次在没有 `.venv` 的机器上运行：

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

---

## 4. 目录结构

```text
pdf_renamer_project/
├── main.py                          # 程序入口：QApplication、主题、启动页、主窗口
├── requirements.txt                 # 依赖声明
├── README.md                        # 本文档
├── test_views.py                    # 视图方法完整性自检脚本
│
├── config/
│   └── constants.py                 # 应用名、窗口尺寸、文件类型、预览行列等常量
│
├── controllers/                     # 控制器层：业务流程、撤销状态、线程装配
│   ├── function1_controller.py
│   ├── function2_controller.py
│   └── function9_controller.py
│
├── core/                            # 核心业务层：纯文件/Excel/PDF 处理
│   ├── file_processor.py            # 提取、整理、重命名、Mapping 表
│   ├── excel_processor.py           # Excel 清理、合并、重命名、前后缀、关键词替换
│   └── pdf_processor.py             # PDF 转 Excel
│
├── threads/                         # 后台线程层
│   ├── worker_thread.py             # 通用工作线程（Excel 重命名、关键词替换、撤销）
│   ├── pdf_thread.py                # PDF 转 Excel 线程
│   └── excel_thread.py              # Excel 数据提取线程
│
├── ui/
│   ├── theme.py                     # 颜色、字体、浅色调色板、全局 QSS
│   ├── styles.py                    # 按钮语义样式（primary/secondary/warning/danger）
│   ├── main_window.py               # 主窗口、导航、功能按钮区与页面切换
│   ├── views/                       # 功能视图：只负责界面与交互
│   │   ├── function1_view.py        # 重命名（含“提取”下拉功能）
│   │   ├── function2_view.py
│   │   └── function9_view.py
│   └── widgets/
│       ├── navigation.py            # 映射输入框（焦点/方向键导航）
│       ├── excel_viewer.py          # Excel 预览表格
│       ├── fullscreen_preview.py    # 全屏 Excel 预览
│       └── splash_screen.py         # 启动画面
│
├── utils/
│   ├── helpers.py                   # 自然排序、单元格地址转换等工具
│   └── resource_path.py             # 资源路径解析，兼容 PyInstaller
│
└── resources/
    └── icon.ico                     # 应用图标
```

---

## 5. 架构与数据流

### 5.1 分层职责

| 层 | 目录 | 职责 | 不应该做什么 |
| --- | --- | --- | --- |
| 界面层 | `ui/views/`、`ui/widgets/` | 布局、读取控件、简单校验、弹窗、日志展示 | 不直接调用 `core/`，不创建业务线程 |
| 控制器层 | `controllers/` | 业务流程编排、撤销历史、线程生命周期、结果转发 | 不操作具体控件，不弹窗 |
| 业务层 | `core/` | 纯文件、Excel、PDF 处理，返回数量与变更记录 | 不依赖 Qt 界面 |
| 线程层 | `threads/` | 执行耗时任务，通过信号回传进度/结果 | 不直接改界面 |
| 基础设施 | `config/`、`utils/` | 常量、路径、通用工具 | — |

### 5.2 典型信号流

```text
用户点击按钮
    ↓
View 读取输入并做简单校验
    ↓
Controller 方法（记录撤销历史 / 创建线程）
    ↓
Core 业务方法 或 QThread（WorkerThread / PDFProcessorThread / ExcelProcessorThread）
    ↓
线程信号：progress_updated / status_updated / finished_signal / changes_signal
    ↓
Controller 转发信号：progress / status / pdf_finished / extraction_finished / log / failed
    ↓
View 更新进度条、状态文字、日志，必要时弹 QMessageBox
```

### 5.3 控制器信号一览

| 控制器 | 信号 |
| --- | --- |
| `Function1Controller` | `log(str)`、`finished(str)`、`failed(str)`、`undo_finished()`、`task_finished(str, object)` |
| `Function2Controller` | `log(str)`、`undo_finished()`、`redo_finished()`、`task_finished(str, object)` |
| `Function9Controller` | `progress(int)`、`status(str)`、`pdf_finished(bool, str)`、`extraction_finished(bool, str)` |

---

## 6. 二次开发修改指南

### 6.1 常用修改速查表

| 想修改的内容 | 修改文件 | 具体位置 / 方法 |
| --- | --- | --- |
| 应用名称 | `config/constants.py` | `APP_NAME`（主窗口与启动页自动引用） |
| 应用版本号 | `config/constants.py` | `APP_VERSION`（当前未在界面展示） |
| 窗口默认尺寸、最小尺寸 | `config/constants.py`、`ui/main_window.py` | `MAIN_WINDOW_WIDTH/HEIGHT`；`MainWindow.__init__` 中的 `setMinimumSize` |
| 侧栏宽度 | `config/constants.py` | `LEFT_PANEL_WIDTH` |
| 主色、辅助色、背景色、圆角 | `ui/theme.py` | 文件顶部的颜色常量与 `APP_STYLESHEET` |
| 全局字体、字号 | `ui/theme.py` | `FONT_FAMILY`、`FONT_SIZE`、`apply_theme()` |
| 浅色/深色调色板 | `ui/theme.py` | `_light_palette()` |
| 按钮的主色/次要/危险样式 | `ui/styles.py` | `_BUTTON_STYLES`、`_VARIANT_BY_COLOR`、`button_style()` |
| 侧栏品牌名、导航项、顺序 | `ui/main_window.py` | `create_left_panel()` |
| 页面注册与切换 | `ui/main_window.py` | `create_content_panel()`、`show_function_1/2/9()` |
| 启动页布局、文案、进度时长 | `ui/widgets/splash_screen.py` | `__init__()`、`start()`、`update_progress()` |
| 提取类按钮（提取下拉菜单） | `ui/main_window.py` | `_refresh_action_panel()` 中的 `_create_action_icon_button(..., menu_actions=...)` |
| 提取类业务流程与撤销 | `controllers/function1_controller.py` | `create_mapping_table`、`extract_*`、`scan_secondary_files`、`undo()` |
| 文件提取/整理/重命名规则 | `core/file_processor.py` | `check_secondary_file_conflicts`、`extract_secondary_files`、`organize_files`、`excel_rename_folders` 等 |
| 功能1整体布局 | `ui/views/function1_view.py` | `init_ui()`、`_create_file_type_section()`、`_create_three_columns()` |
| 功能1三列内容 | `ui/views/function1_view.py` | `_create_excel_column()`、`_create_prefix_suffix_column()`、`_create_keyword_column()` |
| 功能1业务流程与撤销 | `controllers/function1_controller.py` | `extract_filenames`、`rename_with_excel`、`apply_prefix_suffix`、`replace_keyword`、`undo()` |
| Excel 重命名/前后缀/关键词规则 | `core/excel_processor.py` | `excel_rename_files`、`prefix_suffix_rename`、`keyword_replace` |
| 撤销的底层执行 | `threads/worker_thread.py` | `_do_undo()` |
| 功能2整体布局 | `ui/views/function2_view.py` | `init_ui()`、`_create_left_panel()` |
| PDF 区域、路径区域 | `ui/views/function2_view.py` | `_create_pdf_section()`、`_create_path_section()` |
| 映射表区域与行操作 | `ui/views/function2_view.py` | `_create_mapping_section()`、`_add_mapping_row()`、`_add_new_mapping_row()`、`_remove_last_mapping_row()` |
| 映射输入联动/键盘导航 | `ui/views/function2_view.py` | `on_mapping_focus_in()`、`navigate_mapping()`、`on_excel_cell_double_clicked()` |
| 映射数据读取规则 | `ui/views/function2_view.py` | `get_mapping_pairs()` |
| PDF 转 Excel / 数据提取线程 | `controllers/function2_controller.py` | `start_pdf_processing()`、`start_extraction()` |
| 映射模板保存/加载 | `controllers/function2_controller.py` | `save_mapping_template()`、`load_mapping_template()` |
| PDF 转 Excel 规则 | `core/pdf_processor.py`、`threads/pdf_thread.py` | `pdf_to_excel()`、`PDFProcessorThread.run()` |
| Excel 空白清理 | `core/excel_processor.py` | `clean_excel_blanks()`、`_clean_single_excel_file()` |
| Excel 合并提取 | `core/excel_processor.py`、`threads/excel_thread.py` | `merge_excel_files()`、`ExcelProcessorThread.run()` |
| Excel 预览加载与高亮 | `ui/widgets/excel_viewer.py` | `load_excel_file()`、`highlight_selected_cell()`、`clear_highlight()` |
| 全屏预览 | `ui/widgets/fullscreen_preview.py` | `init_ui()`、`load_excel_data()` |
| 文件类型下拉选项 | `config/constants.py` | `SUPPORTED_FILE_TYPES` |
| 默认工作表名 | `config/constants.py` | `DEFAULT_SHEET_NAME` |
| Excel 预览行列数 | `config/constants.py` | `EXCEL_PREVIEW_ROWS/COLS`、`EXCEL_FULLSCREEN_ROWS/COLS` |
| 映射表初始行数 | `config/constants.py` | `DEFAULT_MAPPING_ROWS` |
| 文件选择对话框过滤器 | 各 View 的 `browse_*` 方法 | `QFileDialog.getOpenFileName/getExistingDirectory` |
| 日志文字 | 各 View 的 `log_message()` 调用处 | 直接修改对应字符串 |
| 功能帮助弹窗 | `ui/widgets/*_dialog.py` | 各对话框内的使用说明常量（如 `FILE_MOVE_HELP`） |
| 资源路径/打包兼容 | `utils/resource_path.py` | `resource_path()`、`get_project_root()` |
| 通用排序与单元格工具 | `utils/helpers.py` | `natural_sort_key`、`extract_number_from_*`、`cell_to_coordinates` 等 |
| 视图方法自检 | `test_views.py` | 新增视图方法后可补充检查项 |

### 6.2 修改主题与配色

1. 打开 `ui/theme.py`，修改顶部颜色常量：

   - `PRIMARY`：主色
   - `PRIMARY_HOVER` / `PRIMARY_PRESSED` / `PRIMARY_SOFT`：悬停、按下、浅色底
   - `SUCCESS` / `WARNING` / `DANGER`：语义色
   - `BACKGROUND` / `SURFACE` / `BORDER`：背景、卡片、边框
   - `TEXT` / `TEXT_SECONDARY` / `TEXT_MUTED`：三级文字

2. 修改字体：

   ```python
   FONT_FAMILY = "Microsoft YaHei"
   FONT_SIZE = 10
   ```

3. 修改控件细节（输入框、表格、滚动条、进度条、启动页卡片）直接编辑 `APP_STYLESHEET` 中对应的选择器。

4. 新增按钮样式：优先在 `ui/styles.py` 的 `_BUTTON_STYLES` 中增加语义变体，不要在新代码里写死十六进制颜色。

### 6.3 修改界面文案或按钮

以功能1为例：

- 按钮创建位置：`ui/main_window.py` 的 `_refresh_action_panel()`
- 点击事件绑定：同一个方法中的 `clicked.connect(...)`
- 处理逻辑：`controllers/function1_controller.py` 中对应方法
- 底层规则：`core/file_processor.py`、`core/excel_processor.py`

修改顺序建议：先改文案 → 再改 View 中的参数读取 → 再改 Controller 调用 → 最后改 Core 规则。

### 6.4 修改业务规则

- 只改「怎么做」：改 `core/` 下对应方法，保持返回结构不变。
- 需要新增步骤、记录撤销、启动线程：在 `controllers/` 对应控制器中增加方法。
- 需要新增后台执行类型：在 `threads/worker_thread.py` 的 `run()` 中增加分支，并实现 `_do_xxx()`。

`WorkerThread` 当前支持的操作类型：

```text
excel_rename       按 Excel 重命名
keyword_replace    关键词替换
undo               撤销
redo               恢复
```

撤销记录的数据结构必须保持为：

```python
{
    "operation": "操作名称",
    "changes": [ ... ]   # Core 方法返回的变更列表
}
```

`threads/worker_thread.py` 的撤销逻辑依赖该结构。

### 6.5 新增一个功能页

1. 在 `ui/views/` 新建 `function4_view.py`，参考 `function1_view.py` 的结构：
   - `__init__()`：创建控制器（如有）
   - `init_ui()`：组装页面
   - `_create_*_section()`：拆分区块
2. 在 `controllers/` 新建对应控制器（如果只是纯界面可省略）。
3. 在 `ui/main_window.py` 中：
   - `create_left_panel()` 增加导航按钮并加入 `nav_group`
   - `create_right_panel()` 实例化新视图并 `addWidget` 到 `stacked_widget`
   - 新增 `show_function_4()`，设置 `setCurrentIndex(3)` 与 `setChecked(True)`
4. 在 `core/` 中实现业务方法。
5. 在 `test_views.py` 中补充方法检查，运行自检。

### 6.6 新增一个后台任务

1. 在 `core/` 写纯业务方法，返回数量或变更列表。
2. 在 `controllers/` 增加方法，创建 QThread 并连接信号。
3. 线程对象必须保存为控制器属性，避免被垃圾回收。
4. 在 View 中连接控制器的 `progress/status/finished/failed` 信号更新界面。
5. 确保线程异常通过 `failed` 信号回传，不要吞掉。

---

## 7. 开发约定

- View 只负责界面与交互，不直接 `import core` 或 `threads`。
- 所有文件操作、Excel/PDF 处理放在 `core/`；流程、撤销、线程放在 `controllers/`。
- 颜色、字体、圆角统一走 `ui/theme.py`；按钮样式统一走 `ui/styles.py`。
- 尺寸、行列数、文件类型等可配置项放到 `config/constants.py`。
- 访问资源文件统一使用 `utils/resource_path.resource_path()`，保证 PyInstaller 打包后可用。
- 新的耗时操作必须放到 QThread，禁止在 UI 线程里做批量文件处理。
- 修改撤销相关代码时，必须同步检查 `WorkerThread` 对 `changes` 结构的使用。

---

## 8. 测试与自检

### 8.1 视图方法完整性

```powershell
& .\.venv\Scripts\python.exe test_views.py
```

该脚本会检查三个 View 的关键方法是否存在，适合在重命名方法后快速回归。

### 8.2 语法编译检查

```powershell
& .\.venv\Scripts\python.exe -m compileall -q .
```

### 8.3 离屏启动检查

```powershell
$env:QT_QPA_PLATFORM='offscreen'
& .\.venv\Scripts\python.exe -c "import sys; from PySide6.QtWidgets import QApplication; from ui.theme import apply_theme; from ui.main_window import MainWindow; app=QApplication(sys.argv); apply_theme(app); w=MainWindow(); print(w.stacked_widget.count())"
```

### 8.4 手工检查清单

- 三个导航项能正常切换，选中态正确
- 各页按钮、输入框、下拉框样式一致
- 撤销按钮在无历史时给出提示
- 文件选择、Excel 预览、模板保存/加载可用
- 批量操作期间界面不卡死，进度与日志正常刷新

---

## 9. 常见问题

**Q：启动时报 `ModuleNotFoundError: No module named 'PySide6'`**

使用项目虚拟环境运行：

```powershell
& .\.venv\Scripts\python.exe main.py
```

**Q：PowerShell 提示无法加载 `Activate.ps1`**

```powershell
Set-ExecutionPolicy -Scope Process Bypass
```

**Q：Excel 操作失败或提示权限错误**

目标 Excel 可能正被 Excel/WPS 占用，关闭文件后重试。

**Q：PDF 转 Excel 没有提取到内容**

当前依赖 `pdfplumber` 提取文本，扫描件或纯图片 PDF 通常无法识别，需要先做 OCR。

**Q：打包后图标或资源找不到**

确保打包配置包含 `resources/` 目录，并继续使用 `resource_path()` 访问资源。

**Q：想恢复系统深色模式**

`ui/theme.py` 的 `_light_palette()` 与 `APP_STYLESHEET` 固定了浅色主题，删除或改写这两处即可。

**Q：撤销能保留多久**

撤销历史保存在控制器内存中，关闭程序后清空；支持按操作栈逐步回退。

**Q：为什么 View 里看不到 `FileProcessor` 了**

业务调用已下沉到 `controllers/`，View 只保留界面与交互，便于单独调整界面或业务规则。

---

## 10. 版权

Copyright © 2026 XiTengzhi
