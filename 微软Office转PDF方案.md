# 使用微软 Office 替代 LibreOffice 转换 PDF 方案说明

> **实施状态**：方案已落地到 `organize_to_pdf.py`（`MSOfficeRunner` + `--engine ms`（默认）/ `auto` / `lo`）、`app_gui.py`（引擎单选）及 Windows 独立版打包。
> 实测补充的 COM 细节：`FitToPagesTall` 自动页高须传 `False`（布尔），一页高须传整数 `1`（传 `0` 或 `True` 都会报错）；子进程工作入口为 `--ms-office-worker`。
> 本文件下方代码片段为早期设计示例，实际实现以 `organize_to_pdf.py` 为准。

## 一、结论

**完全可以不使用 LibreOffice。**

你的电脑已安装微软 Office（Word / Excel），在 Windows 下可以通过 **Office COM 自动化接口**（Python 的 `pywin32` 库）直接调用微软 Word / Excel 自身的“导出为 PDF”功能：

- **Word（.doc / .docx / .rtf）**：调用 `Document.ExportAsFixedFormat` 导出 PDF。
- **Excel（.xls / .xlsx / .xlsm）**：调用 `Workbook.ExportAsFixedFormat` 导出 PDF。

转 PDF 的核心引擎换成微软 Office 后，后面的“合并、A4 竖向排版、横向页旋转、横向图片旋转、命名 `0-xxx-已排版.pdf`、生成书签”等逻辑**完全不用变**，直接复用现有代码。

---

## 二、为什么推荐用微软 Office（对比 LibreOffice）

| 对比项 | 微软 Office（COM 自动化） | LibreOffice（当前方案） |
| --- | --- | --- |
| 是否需要安装软件 | 不需要，直接用你已装的 Office | 需要另外安装，或随程序打包 |
| 排版还原度 | **最高**，与你在 Word/Excel 里点“打印/导出 PDF”效果一致 | 个别字体、复杂表格分页可能有细微差异 |
| 中文字体 | 直接调用 Windows 系统字体，不会出现字体缺失/乱码 | 需配置中文字体（之前 WSL 测试配错字体会出现方框） |
| Excel 复杂对象 | **图表、数据透视表、图片、条件格式完整保留** | 当前 openpyxl 预处理遇到图表会跳过版式调整；openpyxl 另存还可能丢失图表/图片 |
| Excel 打印设置 | 可在 Office 内直接设置 A4、横竖版、1 页宽缩放、重复标题行，再导出，**不经过 openpyxl 二次另存** | 依赖 openpyxl 修改打印设置后转 PDF |
| 软件包体积 | **大幅瘦身**：无需附带约 1GB 的 LibreOffice，解压后约 180MB，zip 压缩包约 **60–80MB**（当前约 432MB） | 需要附带精简版 LibreOffice，解压后约 1.2GB |
| 跨平台能力 | 仅限 **Windows + 桌面版微软 Office** | Windows / Linux / macOS 均可 |
| 运行限制 | 不能同时弹窗交互使用同一文件；需处理密码保护、宏提示、受保护视图等弹窗 | 完全无界面后台运行，与桌面 Office 互不干扰 |

**一句话总结**：只在 Windows 上跑、且电脑已装 Office → 用微软 Office 转 PDF 效果更好、程序体积更小；跨平台或不想依赖 Office → 保留 LibreOffice 作为备用。

---

## 三、技术实现方案

### 1. 转换方式：Office COM 接口

Python 通过 `pywin32` 调用 Office，不需要打开窗口，也不需要模拟鼠标键盘点击：

```python
import win32com.client
import pythoncom

# Word 转 PDF
word = win32com.client.DispatchEx("Word.Application")  # 独立进程，不影响已打开的 Word
word.Visible = False
word.DisplayAlerts = 0  # 不弹提示框
doc = word.Documents.Open(str(docx_path), ReadOnly=True, AddToRecentFiles=False)
doc.ExportAsFixedFormat(OutputFileName=str(pdf_path), ExportFormat=17)  # 17 = PDF
doc.Close(SaveChanges=False)
word.Quit()

# Excel 转 PDF
excel = win32com.client.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True, UpdateLinks=0)
wb.ExportAsFixedFormat(Type=0, Filename=str(pdf_path))  # 0 = xlTypePDF
wb.Close(SaveChanges=False)
excel.Quit()
```

### 2. 关键细节设计

1. **互不干扰已打开的 Office 窗口**
   - 使用 `DispatchEx` 启动独立的 Word/Excel 后台实例，不用 `Dispatch`（后者可能接管你正在编辑的窗口）。
   - 全程 `Visible = False`、`DisplayAlerts = False`。
   - 转换在**临时副本**上进行，绝不修改或覆盖你的原始文件；转换完成后只关闭本次打开的文件并退出自己启动的实例。

2. **Excel 版式直接在 Excel 里设置（不再依赖 openpyxl 另存）**
   - 先把 Excel 文件复制到临时目录。
   - 用 COM 打开临时副本，逐工作表设置 `PageSetup`：
     - 纸张 `PaperSize = 9`（A4）
     - 横竖版 `Orientation`（按内容列宽估算：宽表横向、窄表竖向，规则沿用现在脚本逻辑）
     - `FitToPagesWide = 1`（按 1 页宽缩放）、短表 `FitToPagesTall = 1`
     - 页边距：上 2.0cm、下 3.0cm、左右 1.5cm，水平居中 `CenterHorizontally = True`
     - 自动打印区域 `PrintArea`、重复标题行 `PrintTitleRows`（跨页重复表头）
   - 设置完**不保存原文件**（`Close(SaveChanges=False)`），直接 `ExportAsFixedFormat` 导出 PDF。
   - 好处：`.xls` 老格式不用先转 `.xlsx`，图表/透视表/图片也不会被 openpyxl 弄丢。

3. **防卡死与异常处理**
   - COM 自动化没有内置超时，建议把 COM 转换放到独立工作子进程（或带超时的守护线程）里执行；若某个文件弹出隐藏对话框导致超时，强制结束该工作进程并记录该文件失败，**不会卡死整个批处理**。
   - 所有 COM 调用前先 `pythoncom.CoInitialize()`，结束后 `CoUninitialize()`。
   - 以下文件会生成“错误占位页”并写入原因，不中断整体流程：
     - 有打开密码的文件
     - 损坏或无法识别的文件
     - 触发“受保护视图”且无法编辑打开的文件（缓解办法：文件先复制到本地临时目录再打开，通常可避开网络路径/附件来源限制）
   - 若电脑同时装了 WPS，需确认 `Word.Application` / `Excel.Application` 指向的是微软 Office 而不是 WPS（必要时用版本号 ProgID 或指定路径检查）。

4. **代码改动位置（改动很小）**
   - `organize_to_pdf.py`：
     - 新增 `MSOfficeRunner` 类，接口与现有 `OfficeRunner` 对齐（`run(inputs, fmt, outdir)` 返回 `{输入路径: PDF路径}`）。
     - `prepare_office_items()` 中：当使用微软 Office 时，跳过 openpyxl 预处理与 LibreOffice 调用，直接调用 `MSOfficeRunner` 在临时副本上完成 Excel 版式设置 + PDF 导出。
     - 新增命令行参数 `--engine {auto,ms,lo}`：
       - `ms`：只用微软 Office，**完全不依赖 LibreOffice**。
       - `lo`：只用 LibreOffice（保持现有行为）。
       - `auto`（默认）：Windows 且能启动微软 Office 时优先用微软 Office，失败再回退 LibreOffice。
     - 保留 `--skip-office`、`--office-timeout` 参数。
   - `app_gui.py`（图形界面）：
     - 在“选项”区增加下拉框：“转换引擎：自动 / 微软 Office（推荐） / LibreOffice”，默认“自动”或“微软 Office”。
   - 打包（PyInstaller）：
     - 增加依赖 `pywin32`（PyInstaller 会自动收集 `win32com`）。
     - 如果确认以后只用微软 Office，可以**不再把 `libreoffice/` 目录放进压缩包**，软件包从 432MB 降到约 60–80MB。
     - 也可以同时提供两个版本：轻量版（需本机装 Office）和全自带版（内置 LibreOffice，免装 Office）。

---

## 四、命令行使用方式（改完后）

```bat
:: 只用微软 Office 转换（不使用 LibreOffice）
底稿资料整理.exe "D:\底稿\测试文件" --engine ms

:: 自动优先用微软 Office，失败回退 LibreOffice（默认）
底稿资料整理.exe "D:\底稿\测试文件" --engine auto

:: 不打包 LibreOffice 的轻量 exe：脚本源码同样支持
python organize_to_pdf.py "D:\底稿\测试文件" --engine ms
```

---

## 五、测试计划（确认实施后会执行）

1. 在你的 Windows 环境里安装 `pywin32` 到打包用的虚拟环境。
2. 用小样本（docx、xls、xlsx、pdf、jpg、png）实测 `--engine ms`：
   - 验证 Word 中文、表格、分页与 Office 打开导出结果一致。
   - 验证 Excel 宽表横向、窄表竖向、跨页重复表头、图表不丢失，且最终合并后每页都是 A4 竖向。
   - 验证你电脑已打开 Word/Excel 编辑文档时，批处理不会关闭或改动你正在编辑的文件。
3. 对完整 `测试文件` 跑一遍，对比之前 LibreOffice 的输出页数与版面效果。
4. 打包精简版（不带 LibreOffice）并实测 exe，确认体积与运行速度。

---

## 六、需要确认的两点

1. **打包形态**：是做一个**不带 LibreOffice 的轻量版**（要求电脑装有微软 Office），还是保留一个带 LibreOffice 的全自带版备用？（也可以两个都打）
2. **默认引擎**：界面默认选“微软 Office（推荐）”还是“自动”？
