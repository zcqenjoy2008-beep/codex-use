# 成交流水处理桌面工具

## 项目作用
本项目将原有的 Excel 成交流水 Python 脚本改造为可双击使用的 Windows 桌面程序（GUI）。
用户不需要修改代码，通过界面选择输入目录、模板文件和输出路径后，一键执行处理。

## 功能概览
- 批量读取两个目录中的 `.xls/.xlsx` 文件及其全部 sheet。
- 按既有业务规则进行字段清洗和转换。
- 将结果写入模板中的以下工作表：
  - `现券买卖`
  - `质押式回购`
  - `协议回购`
- 日志区展示处理进度、文件数、写入结果和错误信息。
- 成功/失败弹窗提示。

## 目录结构
```
.
├── main.py
├── requirements.txt
├── core/
│   └── excel_processor.py
├── ui/
│   └── main_window.py
└── scripts/
    └── package_for_transfer.py
```

## 安装依赖
```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## 启动方式
```bash
python main.py
```

## 使用步骤
1. 打开程序。
2. 选择“成交信息 pb 文件夹”。
3. 选择“协议回购成交信息 pb 文件夹”。
4. 选择 Excel 模板文件（必须包含 `现券买卖`、`质押式回购`、`协议回购` 三个 sheet）。
5. 选择输出文件路径。
6. 点击“开始处理”。
7. 查看日志与弹窗结果。

## 把代码搬到另一个环境（你这次提到的需求）

### 方案 A（推荐）：生成迁移压缩包
在当前环境执行：
```bash
python scripts/package_for_transfer.py
```

执行后会生成：
- `transfer_bundle/excel_tool_project.zip`

把这个 zip 复制到新环境后解压，按 `QUICKSTART.md` 执行即可。

### 方案 B：直接拷贝项目目录
把以下文件/目录拷贝到新环境：
- `main.py`
- `requirements.txt`
- `README.md`
- `core/`
- `ui/`

然后在新环境执行：
```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

## 已修复的原脚本问题
1. **写入数据源错误**：原脚本把 `质押式回购` 也写成了 `merged_data1`，现已修复为写入 `merged_data2`。
2. **Excel 保存方式不规范**：去掉 `ExcelWriter + writer.book` 混用，改为 `openpyxl.load_workbook/save` 一致流程。
3. **缺列报错不清晰**：新增“文件名 + sheet + 缺失列”明确提示。
4. **空目录与空数据健壮性**：空目录不再崩溃，日志提示并写入空结果。
5. **缺 sheet 检查**：模板缺少目标工作表时给出明确错误。
6. **避免 UI 卡死**：处理逻辑在后台线程执行，日志实时回显。

## 常见报错说明
- `缺少必要列`：输入文件列名与模板规则不一致，请检查源数据。
- `模板缺少工作表`：模板中必须存在 `现券买卖`、`质押式回购`、`协议回购`。
- `无法打开 Excel 文件`：文件损坏、被占用或 `.xls` 引擎缺失导致。

## Windows 打包（PyInstaller）

### 安装
```bash
pip install pyinstaller
```

### 打包命令
```bash
pyinstaller --noconfirm --clean --windowed --name 成交流水处理工具 main.py
```

### 产物位置
- 可执行文件：`dist/成交流水处理工具/成交流水处理工具.exe`

### 用户如何双击运行
1. 打开 `dist/成交流水处理工具` 目录。
2. 双击 `成交流水处理工具.exe`。
3. 按“使用步骤”进行操作即可。
