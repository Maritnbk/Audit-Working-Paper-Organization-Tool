# Audit Working Paper Organization Tool — 底稿资料整理

把目标文件夹中的 Word / Excel / PDF / 图片自动整理成便于打印的 **A4 竖向汇总 PDF**。

不想安装 Python 的 Windows 用户：可到 [Releases](https://github.com/Maritnbk/Audit-Working-Paper-Organization-Tool/releases) 下载最新版的 `Audit-Working-Paper-Organization-Tool-Windows-x64.zip`，解压后进入 `底稿资料整理` 文件夹双击 `底稿资料整理.exe` 即可使用（默认调用电脑已安装的微软 Office 转换 Word/Excel）。

## 输出规则

- 目标文件夹的**每个一级子文件夹**生成一个 PDF，命名为 `0-{子文件夹名称}-已排版.pdf`，默认保存在该子文件夹内（可用 `-o` 统一输出到别处）。
- 目标文件夹**根目录下的散文件**（如有）汇总为 `0-{目标文件夹名称}-已排版.pdf`。
- 每个 PDF 按目录树自然排序包含全部文件并带 PDF 书签；**目录页和页脚默认不生成**（可用 `--toc` / `--footer` 开启）。
- 所有页面统一为 A4 竖向（210×297mm）；横向 PDF 页面默认顺时针旋转 90° 以充分利用版面（`--no-rotate-pdf` 可关闭）；横向图片默认**顺时针旋转 90°** 成竖向后再放入页面（`--no-rotate-images` 可关闭）。
- 无法转换的文件会生成一页错误占位说明，不会中断整体流程。

支持的文件类型：

| 类型 | 扩展名 | 处理方式 |
| --- | --- | --- |
| Word | .doc .docx .rtf .odt | 默认用微软 Word COM `ExportAsFixedFormat` 转 PDF（`--engine lo` 时改用 LibreOffice） |
| Excel | .xls .xlsx .xlsm | 默认用微软 Excel 直接设置 A4 打印版式并 `ExportAsFixedFormat` 转 PDF（`--engine lo` 时先由 openpyxl 预处理版式再交 LibreOffice 转换） |
| PDF | .pdf | 直接合入 |
| 图片 | .jpg .jpeg .png .bmp .tif .tiff .webp .gif | Pillow 转 JPEG（横向图默认顺时针旋转 90°）后居中放置 |

## Excel 排版规则

Excel 打印设置参考了开源项目 [Excel-Report-Formatting-Tool](https://github.com/Maritnbk/Excel-Report-Formatting-Tool)（AGPL-3.0）的排版规则，仅借鉴规则思路、未复制其代码：

- **纸张与边距**：A4；页边距 上 2.0cm、下 3.0cm、左右 1.5cm，页眉页脚 0.8cm；水平居中，不打印网格线。
- **横竖版自动判断**：按列宽（字符数×5.6pt）估算内容宽度，宽度能放进 A4 竖向可用宽度（约 510pt）的 70% 以上用竖向，否则用横向。
- **缩放与分页**：`fitToWidth=1` 强制按一页宽缩放；内容缩放后高度不超过一页的 115% 时再设 `fitToHeight=1`，让短表正好一页，长表按页数分页。
- **打印区域**：自动按数据边界（已用单元格范围，跳过隐藏行列）设置 `print_area`；表格外有图表/图片等绘图对象时不自动设区域。
- **重复表头**：自动识别表头起止行（支持多级合并表头，避开标题行和“编制单位/日期/币种”等表前说明行）并设置为 `print_title_rows`，跨页时每页重复。
- 每个工作表单独判断横竖版；原始文件不修改。
  - 微软 Office 模式（默认）：直接在临时副本的 Excel COM 会话中设置 `PageSetup`（不经过 openpyxl 另存，不丢图表/透视表/格式），导出后关闭且不保存。
  - LibreOffice 模式（`--engine lo`）：openpyxl 预处理写入临时副本再交给 LibreOffice（含图表/透视表等复杂文件跳过预处理）。

## 依赖

```bash
pip install -r requirements.txt
```

- Python 3.9+（本机测试环境为 Python 3.14）
- **微软桌面版 Word / Excel + `pywin32`**（Windows 默认引擎，`--engine ms`）：无需安装 LibreOffice。
  转换在独立子进程里进行，使用 `DispatchEx` 新建独立 Office 实例，不会关闭或修改你正在打开的 Office 文档；
  单批超时后会清理本批进程，未转换的文件再分批重试，卡死文件单独跳过并生成占位页。
- **LibreOffice**（仅 `--engine lo` 或 `--engine auto` 回退时需要）：<https://www.libreoffice.org/download/>
  - 可用 `--soffice` 指定 soffice 路径，或设置环境变量 `SOFFICE` / `LIBREOFFICE_PATH`。
- 非 Windows 系统（如 Linux）自动使用 LibreOffice，不能直接用微软 Office COM。
- 脚本目录下若有 `.pylibs/`（免安装依赖），会优先从其中加载 pymupdf / Pillow / openpyxl。

## 用法

```bash
python3 organize_to_pdf.py "测试文件"
# Windows 示例
python organize_to_pdf.py "D:\底稿\测试文件"
```

常用选项：

```
-o, --outdir DIR        统一输出目录（默认输出到各一级子文件夹内）
--font FILE             指定中文字体文件（.ttf/.ttc/.otf），用于目录和页脚
--toc                   生成目录页（默认不生成）
--footer                生成页脚（默认不生成）
--no-rotate-pdf         横向 PDF 页面不旋转（默认顺时针旋转 90°）
--no-rotate-images      横向图片不旋转（默认顺时针旋转 90° 成竖向）
--margin MM             页边距，默认 12
--bottom-margin MM      下边距，默认 16（留出页脚空间）
--max-image-px N        图片最长边像素上限，默认 3000
--skip-office           跳过 Word / Excel 文件
--engine {ms,auto,lo}   Office 转换引擎：ms=微软 Office（默认）、auto=优先微软、失败回退 LibreOffice、lo=只用 LibreOffice
--soffice PATH          LibreOffice soffice 路径
--office-timeout SEC    Office 批量转换超时，默认 600
--dry-run               只列出将要处理的文件，不生成 PDF
```

## 测试记录

对 `测试文件` 运行结果：生成 **1 个 PDF**（一级子文件夹 `4.审计资料24`），共 350 个文件、**550 页**；全部页面均为 A4 竖向（595.3×841.9 pt），无目录页、无页脚、无错误占位页。

对 `测试文件/4.审计资料24` 运行结果：生成 **19 个 PDF**（18 个一级子文件夹 + 根目录散文件）；全部页面均为 A4 竖向（595.3×841.9 pt），无目录页、无页脚、无错误占位页。

## Windows 独立版（打包）

附带 Windows 独立版（`底稿资料整理-Windows-x64.zip`）：解压后双击 `底稿资料整理.exe` 即可使用，无需安装 Python 或 LibreOffice；Word/Excel 默认调用电脑已安装的**微软 Office** 转换（需安装微软桌面版 Office）。

- 图形界面：选择目标文件夹（可选输出目录），可选 Office 转换引擎（默认“微软 Office”）与选项后点击“开始整理”，运行日志实时显示，完成后可“打开输出位置”。
- 命令行：`底稿资料整理.exe "目标文件夹" [-o 输出目录] [--engine ms] [--toc] [--footer] ...`（与 `organize_to_pdf.py` 选项一致）。
- 重新打包（Windows 版 Python 3.14，已安装 `pyinstaller`、`pymupdf`、`Pillow`、`openpyxl`、`pywin32`）：
  `pyinstaller --noconfirm --clean --windowed --name 底稿资料整理 --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32process app_gui.py`
  无需再复制 LibreOffice 目录。
- 打包后体积约 167MB，压缩包约 91MB（不再捆绑约 1GB 的 LibreOffice；旧版捆绑 LibreOffice 的包为解压约 1.2GB、压缩 432MB）。

Windows 独立版（exe）在 Windows 上实测：用含 docx / xlsx / pdf / jpg 的示例文件夹运行，生成 2 个一级子文件夹 PDF，全部页面 A4 竖向，文字提取正常。

微软 Office 模式实测（Windows 本机微软 Office 16.0 + pywin32，含源码与打包后 exe 两种运行）：
- 覆盖 `.xls`、`.xlsx`（多张表、宽表、带黄色底纹表头与多级表头的台账、固定资产表）、`.docx`、PDF、JPG 混合目录：
  生成 2 个汇总 PDF，共 24 页，全部 A4 竖向，0 错误占位页，书签页码正确；表头跨页重复、页边距居中生效。
- 转换期间用户已打开且未保存的 Word 文档保持不变，不会被关闭或修改；原始文件 MD5 前后一致；结束后无残留 WINWORD/EXCEL 进程。
