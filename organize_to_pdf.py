#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把目标文件夹中的 Word / Excel / PDF / 图片整理成便于打印的 A4 竖向汇总 PDF。

- 目标文件夹的每个一级子文件夹生成一个 PDF，命名为 "0-{子文件夹名称}-已排版.pdf"
  （默认保存在该子文件夹内；可用 -o 指定统一输出目录）。
- 目标文件夹根目录下的散文件（如有）汇总为 "0-{目标文件夹名称}-已排版.pdf"。
- 每份 PDF 按目录树排序包含全部文件并带 PDF 书签；目录页和页脚默认不生成（可用 --toc / --footer 开启）。
- 所有页面均为 A4 竖向；横向的 PDF 页面默认顺时针旋转 90° 放置以充分利用版面，
  横向图片默认顺时针旋转 90° 成竖向后再放入页面。

依赖：PyMuPDF（pymupdf）、Pillow、openpyxl；
Word/Excel 转换默认使用微软 Office（Windows + pywin32，--engine ms），
也可选择 LibreOffice（--engine lo）或自动回退（--engine auto）。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

def app_dir() -> Path:
    """程序所在目录：源码运行取脚本目录，PyInstaller 打包后取 exe 所在目录。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# 如果程序所在目录有随附的 .pylibs（免安装依赖），优先使用它（打包后不需要）
_SCRIPT_DIR = app_dir()
_LOCAL_LIBS = _SCRIPT_DIR / ".pylibs"
if not getattr(sys, "frozen", False) and _LOCAL_LIBS.is_dir() and str(_LOCAL_LIBS) not in sys.path:
    sys.path.insert(0, str(_LOCAL_LIBS))

# ----------------------------------------------------------------------------
# 常量
# ----------------------------------------------------------------------------
A4_W, A4_H = 595.276, 841.89  # A4 210mm x 297mm (pt)
MM = 72.0 / 25.4

WORD_EXTS = {".doc", ".docx", ".rtf", ".odt"}
EXCEL_EXTS = {".xls", ".xlsx", ".xlsm"}
PDF_EXTS = {".pdf"}
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp", ".gif"}

OUTPUT_RE = re.compile(r"^0-.*-已排版\.pdf$", re.IGNORECASE)

TOC_SIZE = 10.5
TOC_LINE_H = 14.5
TOC_ROW_GAP = 4.0

FOOTER_SIZE = 8.5

# 含图表/图片/数据透视表等内容的 xlsx 不适合用 openpyxl 重新保存（会丢失这些对象），
# 这类文件跳过版式预处理，直接交给 LibreOffice 转换。
RICH_XLSX_PREFIXES = (
    "xl/charts/",
    "xl/drawings/",
    "xl/media/",
    "xl/pivottables/",
    "xl/pivotcache/",
    "xl/activex/",
    "xl/embeddings/",
    "xl/ctrlprops/",
    "xl/slicers/",
    "xl/slicercache/",
)

# ---- Excel 打印版式规则（参考 Excel-Report-Formatting-Tool 的 A4 版面分析）----
# A4 可用打印区（pt，已扣除该项目的页边距）：竖向 510.24 x 700.16，横向 756.85 x 453.55
A4_PORTRAIT_USABLE = (510.24, 700.16)
A4_LANDSCAPE_USABLE = (756.85, 453.55)
# 内容宽度按竖版可用宽度缩放后的比例低于此值时改用横向（避免文字被压得过小）
PORTRAIT_SCALE_THRESHOLD = 0.70
# 短表（内容高度按宽度缩放后不超过可用高度的 115%）直接压到一页高，避免只多出几行就多出一页
SINGLE_PAGE_HEIGHT_TOLERANCE = 1.15

# 常见中文表头关键词：用于识别真正的业务表头行（决定重复打印的表头行）
STRONG_HEADER_LABELS = frozenset(
    "序号 编号 凭证号 凭证字号 项目 项目名称 名称 摘要 日期 金额 审核金额 "
    "数量 单价 单位 规格 型号 科目 科目编码 科目名称 行次 备注 部门 "
    "期初 期初余额 期末 期末余额 发生额 借方 贷方 余额 会计年月 会计期间 字号".split()
)
# 表前元信息标签（如“编制单位：…”），这类行不应被当成表头重复打印
PRE_HEADER_INFO_LABELS = (
    "编制单位", "编制人", "制表单位", "制表人", "复核人", "公司名称", "日期", "截止日期",
    "报表日期", "币种", "货币单位", "金额单位", "计量单位", "单位", "期间", "制表",
    "报送日期", "填表人", "审核人", "制表日期", "编制日期", "填报日期", "报出日期",
)


# ----------------------------------------------------------------------------
# 依赖检查
# ----------------------------------------------------------------------------
def _import_deps():
    try:
        import pymupdf  # noqa: F401
    except ImportError:
        try:
            import fitz as pymupdf  # type: ignore
        except ImportError:
            sys.exit(
                "缺少依赖 PyMuPDF。请先执行：\n"
                "    pip install -r requirements.txt\n"
                "（或 pip install pymupdf pillow openpyxl）"
            )
    return pymupdf


pymupdf = _import_deps()


def _import_pil():
    try:
        from PIL import Image, ImageOps
    except ImportError:
        sys.exit(
            "缺少依赖 Pillow。请先执行：\n"
            "    pip install -r requirements.txt\n"
            "（或 pip install pymupdf pillow openpyxl）"
        )
    return Image, ImageOps


# ----------------------------------------------------------------------------
# 工具函数
# ----------------------------------------------------------------------------
def natural_key(name: str):
    """自然排序：2 < 10，忽略大小写。"""
    return [int(t) if t.isdigit() else t.casefold() for t in re.split(r"(\d+)", name)]


def kind_of_ext(ext: str):
    ext = ext.lower()
    if ext in PDF_EXTS:
        return "pdf"
    if ext in IMAGE_EXTS:
        return "image"
    if ext in WORD_EXTS:
        return "office"
    if ext in EXCEL_EXTS:
        return "office"
    return None


def wrap_text(text: str, max_width: float, size: float, fonts: "Fonts"):
    """按字符宽度折行（中英文混排均可）。"""
    if not text:
        return [""]
    widths = [fonts.width(ch, size) for ch in text]
    lines = []
    cur = ""
    cur_w = 0.0
    for ch, w in zip(text, widths):
        if cur and cur_w + w > max_width:
            lines.append(cur)
            cur = ch
            cur_w = w
        else:
            cur += ch
            cur_w += w
    if cur:
        lines.append(cur)
    return lines or [""]


def truncate_to_width(text: str, max_width: float, size: float, fonts: "Fonts") -> str:
    if fonts.width(text, size) <= max_width:
        return text
    ell = "…"
    ell_w = fonts.width(ell, size)
    out = ""
    w = 0.0
    for ch in text:
        cw = fonts.width(ch, size)
        if w + cw + ell_w > max_width:
            break
        out += ch
        w += cw
    return out + ell


# ----------------------------------------------------------------------------
# 字体
# ----------------------------------------------------------------------------
FONT_CANDIDATE_NAMES = [
    "NotoSansCJKsc-Regular.otf",
    "NotoSansCJKsc-Regular.ttc",
    "NotoSansCJK-Regular.ttc",
    "SourceHanSansSC-Regular.otf",
    "SourceHanSansCN-Regular.otf",
    "msyh.ttc",
    "msyh.ttf",
    "simsun.ttc",
    "simhei.ttf",
    "wqy-zenhei.ttc",
    "wqy-microhei.ttc",
    "DroidSansFallbackFull.ttf",
    "PingFang.ttc",
    "Arial Unicode.ttf",
]

FONT_KEYWORDS = (
    "notosanscjk",
    "notoserifcjk",
    "sourcehansans",
    "sourcehanserif",
    "msyh",
    "simsun",
    "simhei",
    "wqy",
    "droidsansfallback",
    "pingfang",
    "stheiti",
    "songti",
    "hiragino",
    "arial unicode",
)


def _iter_font_files(directory: Path, exts=(".ttf", ".ttc")):
    try:
        for entry in os.scandir(directory):
            if entry.is_dir(follow_symlinks=False):
                continue
            if entry.name.lower().endswith(exts):
                yield Path(entry.path)
    except OSError:
        return


def _find_font_in_dir(directory: Path):
    """在目录中找中文字体（仅 .ttf/.ttc）：先匹配已知文件名，再按关键字匹配。
    注意：Noto CJK 的 OTF（CFF）字体会导致目录文字复制/搜索时变成兼容汉字，
    因此自动发现只考虑 TrueType 字体；内置 china-s 字体文字提取是干净的。"""
    files = list(_iter_font_files(directory))
    if not files:
        return None
    by_lower = {f.name.lower(): f for f in files}
    for name in FONT_CANDIDATE_NAMES:
        if name.lower() in by_lower:
            return str(by_lower[name.lower()])
    for f in sorted(files, key=lambda p: p.name.lower()):
        low = f.name.lower()
        if any(k in low for k in FONT_KEYWORDS):
            return str(f)
    return None


def find_cjk_font(explicit: str | None = None) -> str | None:
    if explicit:
        p = Path(explicit).expanduser()
        if p.is_file():
            return str(p)
        raise SystemExit(f"字体文件不存在：{explicit}")

    env = os.environ.get("CJK_FONT")
    if env:
        p = Path(env).expanduser()
        if p.is_file():
            return str(p)

    script_dir = app_dir()
    cwd = Path.cwd()
    search_dirs = [
        script_dir / ".fonts",
        script_dir / "fonts",
        cwd / ".fonts",
        cwd / "fonts",
    ]
    if sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        search_dirs.append(Path(windir) / "Fonts")
    elif sys.platform == "darwin":
        search_dirs += [Path("/System/Library/Fonts"), Path("/Library/Fonts")]
    else:
        search_dirs += [
            Path("/usr/share/fonts/opentype/noto"),
            Path("/usr/share/fonts/truetype/noto"),
            Path("/usr/share/fonts/noto-cjk"),
            Path("/usr/share/fonts/truetype/wqy"),
            Path("/usr/share/fonts/truetype/droid"),
            Path("/usr/share/fonts/truetype/arphic"),
            Path("/usr/share/fonts"),
        ]

    for d in search_dirs:
        if d.is_dir():
            found = _find_font_in_dir(d)
            if found:
                return found
    return None


class Fonts:
    """封装目录/页脚用到的中文字体（支持字体文件或 PyMuPDF 内置 china-s）。"""

    def __init__(self, path: str | None):
        self.path = None
        if path:
            try:
                self._font = pymupdf.Font(fontfile=path)
                self.path = path
                self.name = "cjk"
            except Exception as e:
                print(f"警告：无法加载字体 {path}（{e}），改用内置 china-s 字体", file=sys.stderr)
        if not self.path:
            self.name = "china-s"
            self._font = pymupdf.Font(fontname="china-s")

    def width(self, text: str, size: float) -> float:
        try:
            return float(self._font.text_length(text, size))
        except Exception:
            w = 0.0
            for ch in text:
                w += size if ord(ch) > 0x2E80 else size * 0.55
            return w

    def apply(self, page):
        if self.path:
            page.insert_font(fontname=self.name, fontfile=self.path)


# ----------------------------------------------------------------------------
# 文件收集
# ----------------------------------------------------------------------------
class Item:
    def __init__(self, path: Path, rel: str, kind: str):
        self.path = path
        self.rel = rel
        self.kind = kind  # pdf / image / office
        self.pdf_path: Path | None = None
        self.page_count = 0
        self.start_page = 0  # 最终 PDF 中的 1-based 起始页
        self.error: str | None = None

    def __repr__(self):
        return f"<Item {self.rel} {self.kind}>"


class Job:
    def __init__(self, folder: Path, name: str, out_path: Path, items, skipped):
        self.folder = folder
        self.name = name
        self.out_path = out_path
        self.items = items
        self.skipped = skipped


def is_ignored_file(name: str) -> bool:
    if name.startswith(".") or name.startswith("~$"):
        return True
    if OUTPUT_RE.match(name):
        return True
    return False


def collect_items(folder: Path, out_paths, recursive: bool = True):
    """按目录树自然顺序收集文件（文件在前、子目录在后）。"""
    items: list[Item] = []
    skipped: dict[str, int] = {}
    out_resolved = {p.resolve() for p in out_paths}

    def add_file(p: Path):
        if p.resolve() in out_resolved:
            return
        ext = p.suffix.lower()
        kind = kind_of_ext(ext)
        if kind is None:
            key = ext or "(无扩展名)"
            skipped[key] = skipped.get(key, 0) + 1
            return
        try:
            rel = p.relative_to(folder).as_posix()
        except ValueError:
            rel = p.name
        items.append(Item(p, rel, kind))

    if recursive:
        for dirpath, dirnames, filenames in os.walk(folder):
            dirnames[:] = sorted(
                [d for d in dirnames if not d.startswith(".")], key=natural_key
            )
            for fn in sorted(filenames, key=natural_key):
                if is_ignored_file(fn):
                    continue
                add_file(Path(dirpath) / fn)
    else:
        try:
            entries = sorted(os.scandir(folder), key=lambda e: natural_key(e.name))
        except OSError as e:
            raise SystemExit(f"无法读取文件夹 {folder}: {e}")
        for e in entries:
            if not e.is_file():
                continue
            if is_ignored_file(e.name):
                continue
            add_file(Path(e.path))
    return items, skipped


# ----------------------------------------------------------------------------
# LibreOffice
# ----------------------------------------------------------------------------
def find_soffice(explicit: str | None = None) -> str | None:
    cands: list[str] = []
    if explicit:
        cands.append(explicit)
    env = os.environ.get("SOFFICE") or os.environ.get("LIBREOFFICE_PATH")
    if env:
        cands.append(env)
    # 随应用打包的 LibreOffice（与 exe 同目录）
    base = app_dir()
    if sys.platform == "win32":
        cands += [
            str(base / "libreoffice" / "program" / "soffice.com"),
            str(base / "libreoffice" / "program" / "soffice.exe"),
            str(base / "LibreOffice" / "program" / "soffice.com"),
            str(base / "LibreOffice" / "program" / "soffice.exe"),
            str(base / "libreoffice" / "App" / "libreoffice" / "program" / "soffice.com"),
            str(base / "libreoffice" / "App" / "libreoffice" / "program" / "soffice.exe"),
        ]
    else:
        cands += [
            str(base / "libreoffice" / "program" / "soffice"),
            str(base / "LibreOffice" / "program" / "soffice"),
        ]
    for name in ("soffice", "libreoffice"):
        w = shutil.which(name)
        if w:
            cands.append(w)
    if sys.platform == "win32":
        for base in (
            os.environ.get("PROGRAMFILES"),
            os.environ.get("PROGRAMFILES(X86)"),
            r"C:\Program Files",
            r"C:\Program Files (x86)",
        ):
            if base:
                cands.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    elif sys.platform == "darwin":
        cands.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    else:
        cands += [
            "/usr/bin/soffice",
            "/usr/bin/libreoffice",
            "/usr/lib/libreoffice/program/soffice",
            "/opt/libreoffice/program/soffice",
            "/snap/bin/libreoffice",
        ]
        try:
            for p in sorted(Path("/opt").glob("libreoffice*/program/soffice")):
                cands.append(str(p))
        except OSError:
            pass
    for c in cands:
        if not c:
            continue
        if os.path.isfile(c):
            return c
        w = shutil.which(c)
        if w:
            return w
    return None


class OfficeRunner:
    def __init__(self, soffice: str, workdir: Path, timeout: int = 600):
        self.soffice = soffice
        self.workdir = workdir
        self.profile = workdir / "lo_profile"
        self.timeout = timeout

    def run(self, inputs: list[Path], fmt: str, outdir: Path):
        """批量转换，返回 (成功输入->输出路径 dict, 错误信息或 None)。"""
        outdir.mkdir(parents=True, exist_ok=True)
        cmd = [
            self.soffice,
            "--headless",
            "--norestore",
            "--nologo",
            "-env:UserInstallation=" + self.profile.resolve().as_uri(),
            "--convert-to",
            fmt,
            "--outdir",
            str(outdir),
        ] + [str(p) for p in inputs]
        env = os.environ.copy()
        # 避免外部 PYTHONPATH 干扰 LibreOffice 自带的 Python 组件
        env.pop("PYTHONPATH", None)
        env.pop("PYTHONHOME", None)
        # Windows 下打包为无控制台程序时，避免弹出 soffice 的控制台窗口
        popen_kwargs = {}
        if sys.platform == "win32":
            popen_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        proc = None
        for attempt in range(2):
            try:
                proc = subprocess.run(
                    cmd,
                    env=env,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    timeout=self.timeout,
                    **popen_kwargs,
                )
            except subprocess.TimeoutExpired:
                return {}, f"LibreOffice 转换超时（{self.timeout} 秒）"
            except OSError as e:
                return {}, f"无法启动 LibreOffice：{e}"
            # 退出码 81 = 首次运行创建用户配置后要求重启，重试一次即可
            if proc.returncode == 81 and attempt == 0:
                continue
            break
        result = {}
        ext = ".pdf" if fmt == "pdf" else "." + fmt
        for inp in inputs:
            out = outdir / (inp.stem + ext)
            if out.is_file() and out.stat().st_size > 0:
                result[inp] = out
        err = None
        if len(result) < len(inputs):
            tail = ""
            if proc is not None:
                tail = (proc.stderr or proc.stdout or "").strip().splitlines()
                tail = " | ".join(tail[-3:])
            err = f"LibreOffice 转换失败（退出码 {proc.returncode if proc else '?'}）：{tail}"
        return result, err


class MSOfficeRunner:
    """通过微软 Office COM 自动化转换 Word / Excel 为 PDF（仅 Windows）。

    不直接在当前进程调用 COM，而是启动独立工作子进程执行，避免单个文件弹窗或损坏导致整个批处理卡死；
    超时后清理本批工作进程启动的 WINWORD/EXCEL 进程，不会碰用户已打开的 Office。
    """

    engine = "ms"

    def __init__(self, workdir: Path, timeout: int = 600):
        self.workdir = workdir
        self.timeout = timeout
        self.last_errors: dict[str, str] = {}
        workdir.mkdir(parents=True, exist_ok=True)

    def _worker_cmd(self, job_file: Path) -> list[str]:
        if getattr(sys, "frozen", False):
            return [sys.executable, "--ms-office-worker", str(job_file)]
        script = Path(__file__).resolve()
        return [sys.executable, str(script), "--ms-office-worker", str(job_file)]

    def _kill_pids(self, pids_file: Path):
        try:
            pids = json.loads(pids_file.read_text(encoding="utf-8"))
        except Exception:
            return
        for pid in pids:
            try:
                os.kill(int(pid), signal.SIGTERM)
            except Exception:
                pass

    def _run_worker_once(self, inputs: list[Path], outdir: Path, tag: str, timeout: int):
        """运行一批转换，返回 (结果 dict: 绝对路径字符串 -> (pdf或None, error或None), 卡住的input路径或None)。"""
        batch_dir = self.workdir / tag
        batch_dir.mkdir(parents=True, exist_ok=True)
        results_file = batch_dir / "results.jsonl"
        progress_file = batch_dir / "progress.txt"
        pids_file = batch_dir / "pids.json"
        job_file = batch_dir / "job.json"
        for f in (results_file, progress_file, pids_file):
            if f.exists():
                try:
                    f.unlink()
                except OSError:
                    pass
        payload = {
            "inputs": [str(p.resolve()) for p in inputs],
            "outdir": str(outdir.resolve()),
            "results_file": str(results_file),
            "progress_file": str(progress_file),
            "pids_file": str(pids_file),
        }
        job_file.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        env.pop("PYTHONHOME", None)
        popen_kwargs = {}
        if sys.platform == "win32":
            popen_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)

        try:
            proc = subprocess.Popen(
                self._worker_cmd(job_file),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=env,
                **popen_kwargs,
            )
        except OSError as e:
            return {str(p.resolve()): (None, f"无法启动转换进程：{e}") for p in inputs}, None

        def _pump():
            try:
                assert proc.stdout is not None
                for line in proc.stdout:
                    line = line.rstrip("\r\n")
                    if line:
                        print(f"  [MS Office] {line}", flush=True)
            except Exception:
                pass

        reader = threading.Thread(target=_pump, daemon=True)
        reader.start()

        deadline = time.time() + timeout
        timed_out = False
        while True:
            rc = proc.poll()
            if rc is not None:
                break
            if time.time() > deadline:
                timed_out = True
                try:
                    proc.kill()
                except Exception:
                    pass
                self._kill_pids(pids_file)
                break
            time.sleep(0.3)
        try:
            proc.wait(timeout=10)
        except Exception:
            pass
        reader.join(timeout=3)
        if timed_out or proc.returncode != 0:
            self._kill_pids(pids_file)

        results: dict[str, tuple[str | None, str | None]] = {}
        if results_file.is_file():
            for line in results_file.read_text(encoding="utf-8", errors="replace").splitlines():
                if not line.strip():
                    continue
                try:
                    rec = json.loads(line)
                    results[rec["input"]] = (rec.get("pdf"), rec.get("error"))
                except Exception:
                    continue

        stuck_input = None
        if timed_out:
            stuck_idx = None
            try:
                stuck_idx = int(progress_file.read_text(encoding="utf-8").strip())
            except Exception:
                stuck_idx = None
            if stuck_idx is not None and 0 <= stuck_idx < len(inputs):
                key = str(inputs[stuck_idx].resolve())
                if key not in results:
                    results[key] = (None, f"转换超时（>{timeout} 秒），已跳过该文件")
                    stuck_input = inputs[stuck_idx]
            elif stuck_idx is None:
                # 还没开始具体某个文件就超时（如 Office 启动卡住）：保留已完成的，其余返回失败
                for p in inputs:
                    key = str(p.resolve())
                    if key not in results:
                        results[key] = (None, f"Office 转换超时（>{timeout} 秒）")
                stuck_input = inputs[0] if inputs else None
        return results, stuck_input

    def run(self, inputs: list[Path], fmt: str, outdir: Path):
        """接口与 OfficeRunner.run 对齐：批量转 PDF，返回 (input->pdf dict, 总体错误信息或 None)。"""
        outdir.mkdir(parents=True, exist_ok=True)
        self.last_errors = {}
        remaining = list(inputs)
        merged: dict[str, tuple[str | None, str | None]] = {}
        pass_idx = 0
        # 最多 6 轮：首轮批量快转，后续只把“未超时且尚未转换”的剩余文件再试，单文件卡死不影响其余
        while remaining and pass_idx < 6:
            tag = f"batch_{pass_idx:02d}"
            tmo = self.timeout if pass_idx == 0 else min(self.timeout, 180)
            res, stuck = self._run_worker_once(remaining, outdir, tag, tmo)
            for k, v in res.items():
                merged[k] = v
            if not res and stuck is None:
                # 子进程启动即失败（未产生任何结果且非超时），无需反复重试
                break
            if stuck is not None:
                remaining = [
                    p for p in remaining
                    if str(p.resolve()) not in merged and p.resolve() != stuck.resolve()
                ]
            else:
                remaining = [p for p in remaining if str(p.resolve()) not in merged]
            pass_idx += 1

        for p in remaining:
            merged[str(p.resolve())] = (None, "Office 转换多次超时，已跳过")

        result: dict[Path, Path] = {}
        errors = []
        for p in inputs:
            pdf_str, err = merged.get(str(p.resolve()), (None, "未知错误"))
            expected = outdir / (p.stem + ".pdf")
            if pdf_str and Path(pdf_str).is_file() and Path(pdf_str).stat().st_size > 0:
                result[p] = Path(pdf_str)
            elif expected.is_file() and expected.stat().st_size > 0:
                result[p] = expected
            else:
                specific = err or "转换失败"
                self.last_errors[str(p.resolve())] = specific
                errors.append(f"{p.name}: {specific}")
        return result, ("；".join(errors[:5]) if errors else None)


def check_ms_office_available() -> tuple[bool, str]:
    """检测当前 Windows 环境能否通过 COM 启动微软 Word 或 Excel（用于 auto 模式）。"""
    if sys.platform != "win32":
        return False, "非 Windows 系统，微软 Office COM 不可用"
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except Exception as e:
        return False, f"未安装 pywin32：{e}"
    ok_apps = []
    for progid, label in (("Word.Application", "Word"), ("Excel.Application", "Excel")):
        try:
            app = win32com.client.DispatchEx(progid)
            try:
                app.Quit()
            except Exception:
                pass
            ok_apps.append(label)
        except Exception:
            continue
    if ok_apps:
        return True, "、".join(ok_apps)
    return False, "未能通过 COM 启动微软 Word / Excel"


class _ComSheetView:
    """把 COM 读到的值与合并区域包装成 openpyxl ws 的最小接口，复用 _detect_header_rows。"""

    def __init__(self, cell_map: dict, merge_ranges: list):
        self._cells = cell_map
        self.merged_cells = type("_M", (), {"ranges": merge_ranges})()


def _as_2d(vals, nrow: int, ncol: int) -> list[list]:
    if nrow == 1 and ncol == 1:
        return [[vals]]
    if nrow == 1:
        row0 = list(vals) if isinstance(vals, (tuple, list)) else [vals]
        return [row0[:ncol] + [None] * max(0, ncol - len(row0))]
    out = []
    for r in vals or ():
        row_l = list(r) if isinstance(r, (tuple, list)) else [r]
        if ncol > 1:
            row_l = row_l[:ncol] + [None] * max(0, ncol - len(row_l))
        out.append(row_l)
    while len(out) < nrow:
        out.append([None] * ncol)
    return out


def _com_apply_sheet_layout(ws):
    """在 Excel COM 内按 A4 版面规则设置单个工作表的 PageSetup（不保存原文件）。"""
    from types import SimpleNamespace
    from openpyxl.utils import get_column_letter

    if int(ws.Visible) != -1:  # -1 = xlSheetVisible
        return
    ur = ws.UsedRange
    r0, c0 = int(ur.Row), int(ur.Column)
    nr, nc = int(ur.Rows.Count), int(ur.Columns.Count)
    max_col = min(c0 + nc - 1, c0 + 499)

    cell_map: dict = {}
    bounds = None
    if nr * nc <= 1_000_000 and nc <= 500:
        vals = ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + nr - 1, c0 + nc - 1)).Value
        grid = _as_2d(vals, nr, nc)
        for i, row_vals in enumerate(grid):
            r = r0 + i
            for j, v in enumerate(row_vals):
                if _cell_has_value(v):
                    col = c0 + j
                    cell_map[(r, col)] = SimpleNamespace(value=v, row=r, column=col)
        fake_tmp = _ComSheetView(cell_map, [])
        bounds = _sheet_data_bounds(fake_tmp)
    else:
        bounds = (r0, r0 + nr - 1, c0, min(max_col, c0 + nc - 1))

    merge_ranges = []
    if bounds is not None:
        m_min_r, m_max_r, m_min_c, m_max_c = bounds
        search_max_r = min(m_max_r, m_min_r + 25)
        try:
            mvals = ws.Range(
                ws.Cells(m_min_r, m_min_c), ws.Cells(search_max_r, min(m_max_c, max_col))
            ).MergeCells
            mgrid = _as_2d(mvals, search_max_r - m_min_r + 1, min(m_max_c, max_col) - m_min_c + 1)
            for i, row_flags in enumerate(mgrid):
                j = 0
                while j < len(row_flags):
                    if row_flags[j]:
                        j2 = j
                        while j2 + 1 < len(row_flags) and row_flags[j2 + 1]:
                            j2 += 1
                        r_abs = m_min_r + i
                        c_abs = m_min_c + j
                        last_c = m_min_c + j2
                        if last_c > c_abs:
                            merge_ranges.append(
                                SimpleNamespace(min_row=r_abs, max_row=r_abs, min_col=c_abs, max_col=last_c)
                            )
                        j = j2 + 1
                    else:
                        j += 1
        except Exception:
            merge_ranges = []

    has_drawing = False
    try:
        has_drawing = int(ws.Shapes.Count) > 0
    except Exception:
        has_drawing = False

    existing_area = ""
    try:
        existing_area = ws.PageSetup.PrintArea or ""
    except Exception:
        pass
    existing_titles = ""
    try:
        existing_titles = ws.PageSetup.PrintTitleRows or ""
    except Exception:
        pass

    # 宽度估算（列宽字符 × 5.6 pt），与 openpyxl 版规则一致
    width_chars = 0.0
    if bounds:
        mn_c, mx_c = bounds[2], min(bounds[3], max_col)
    else:
        mn_c, mx_c = c0, max_col
    for c in range(mn_c, mx_c + 1):
        try:
            col_obj = ws.Columns(c)
            if bool(col_obj.Hidden):
                continue
            w = col_obj.ColumnWidth
            w = 8.43 if w is None or w <= 0 else min(float(w), 255.0)
        except Exception:
            w = 8.43
        width_chars += w
    width_pt = width_chars * 5.6

    height_pt = 0.0
    if bounds:
        try:
            height_pt = float(ws.Range(ws.Rows(bounds[0]), ws.Rows(bounds[1])).Height or 0.0)
        except Exception:
            height_pt = (bounds[1] - bounds[0] + 1) * 15.0

    portrait = (A4_PORTRAIT_USABLE[0] / width_pt) >= PORTRAIT_SCALE_THRESHOLD if width_pt > 0 else True
    usable_w, usable_h = A4_PORTRAIT_USABLE if portrait else A4_LANDSCAPE_USABLE
    effective_scale = min(1.0, usable_w / max(width_pt, 1.0))
    fit_height = (
        1
        if bounds and not has_drawing and height_pt * effective_scale <= usable_h * SINGLE_PAGE_HEIGHT_TOLERANCE
        else 0
    )

    ps = ws.PageSetup
    ps.PaperSize = 9  # xlPaperA4
    ps.Orientation = 1 if portrait else 2  # xlPortrait / xlLandscape
    ps.Zoom = False  # 必须先关掉 Zoom，FitToPages 才会生效
    ps.FitToPagesWide = 1
    # FitToPagesTall：自动页高需传 Boolean False（传 0 报错），一页高传整数 1（传 True 即 -1 也报错）
    ps.FitToPagesTall = 1 if fit_height else False
    cm_pt = 72.0 / 2.54
    for attr, val in (
        ("LeftMargin", 1.5 * cm_pt),
        ("RightMargin", 1.5 * cm_pt),
        ("TopMargin", 2.0 * cm_pt),
        ("BottomMargin", 3.0 * cm_pt),
        ("HeaderMargin", 0.8 * cm_pt),
        ("FooterMargin", 0.8 * cm_pt),
        ("CenterHorizontally", True),
        ("CenterVertically", False),
        ("PrintGridlines", False),
    ):
        try:
            setattr(ps, attr, val)
        except Exception:
            pass

    if bounds and not existing_area and not has_drawing:
        min_row, max_row, min_col, max_col = bounds
        area = f"${get_column_letter(min_col)}${min_row}:${get_column_letter(max_col)}${max_row}"
        try:
            ps.PrintArea = area
        except Exception:
            pass
    if bounds and not existing_titles:
        fake = _ComSheetView(cell_map, merge_ranges)
        header = _detect_header_rows(fake, bounds)
        if header:
            try:
                ps.PrintTitleRows = f"${header[0]}:${header[1]}"
            except Exception:
                pass


def ms_office_worker(job_file: str) -> int:
    """子进程入口：调用本机微软 Word / Excel COM 逐个转换 PDF，逐条写入 results.jsonl。"""
    import pythoncom
    import win32com.client
    import win32process

    job = json.loads(Path(job_file).read_text(encoding="utf-8"))
    inputs = [Path(p) for p in job["inputs"]]
    outdir = Path(job["outdir"])
    outdir.mkdir(parents=True, exist_ok=True)
    results_file = Path(job["results_file"])
    progress_file = Path(job["progress_file"])
    pids_file = Path(job["pids_file"])

    pythoncom.CoInitialize()
    word = None
    excel = None
    office_pids: list[int] = []

    def record_pid(app):
        try:
            _, pid = win32process.GetWindowThreadProcessId(app.Hwnd)
            if pid and pid not in office_pids:
                office_pids.append(int(pid))
                pids_file.write_text(json.dumps(office_pids), encoding="utf-8")
        except Exception:
            pass

    def get_word():
        nonlocal word
        if word is None:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            try:
                word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            except Exception:
                pass
            record_pid(word)
        return word

    def get_excel():
        nonlocal excel
        if excel is None:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            try:
                excel.AskToUpdateLinks = False
                excel.EnableEvents = False
                excel.AutomationSecurity = 3
            except Exception:
                pass
            record_pid(excel)
        return excel

    def write_result(inp: Path, pdf: Path | None, err: str | None):
        rec = {"input": str(inp.resolve()), "pdf": str(pdf.resolve()) if pdf else None, "error": err}
        with results_file.open("a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")

    try:
        for idx, inp in enumerate(inputs):
            progress_file.write_text(str(idx), encoding="utf-8")
            out_pdf = (outdir / (inp.stem + ".pdf")).resolve()
            if out_pdf.exists():
                try:
                    out_pdf.unlink()
                except OSError:
                    pass
            ext = inp.suffix.lower()
            t0 = time.time()
            try:
                if ext in WORD_EXTS:
                    app = get_word()
                    doc = app.Documents.Open(str(inp.resolve()), False, True, False)
                    try:
                        doc.ExportAsFixedFormat(str(out_pdf), 17)
                    finally:
                        try:
                            doc.Close(0)
                        except Exception:
                            pass
                elif ext in EXCEL_EXTS:
                    app = get_excel()
                    wb = app.Workbooks.Open(str(inp.resolve()), 0, True)
                    try:
                        try:
                            for i in range(1, int(wb.Worksheets.Count) + 1):
                                try:
                                    _com_apply_sheet_layout(wb.Worksheets(i))
                                except Exception as e:
                                    print(f"工作表版式设置跳过：{e}", flush=True)
                        except Exception:
                            pass
                        try:
                            wb.ExportAsFixedFormat(0, str(out_pdf))
                        except Exception:
                            # 整簿导出失败时尝试导出当前工作表
                            wb.ActiveSheet.ExportAsFixedFormat(0, str(out_pdf))
                    finally:
                        try:
                            wb.Close(False)
                        except Exception:
                            pass
                else:
                    raise ValueError(f"不支持的 Office 文件类型：{ext}")

                if out_pdf.is_file() and out_pdf.stat().st_size > 0:
                    write_result(inp, out_pdf, None)
                    print(f"{inp.name} -> 完成（{time.time() - t0:.1f}s）", flush=True)
                else:
                    write_result(inp, None, "Office 未生成 PDF（可能是空文档或受保护视图拦截）")
            except Exception as e:
                msg = str(e).strip().replace("\r", " ").replace("\n", " ")
                write_result(inp, None, f"微软 Office 转换失败：{msg[:200]}")
                print(f"{inp.name} -> 失败：{msg[:120]}", flush=True)
        progress_file.write_text(str(len(inputs)), encoding="utf-8")
    finally:
        for app in (word, excel):
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
        time.sleep(0.5)
        # 退出后仍未结束的实例只清理本进程启动的那几个
        for pid in office_pids:
            try:
                import ctypes

                kernel32 = ctypes.windll.kernel32
                handle = kernel32.OpenProcess(0x0001, False, int(pid))  # PROCESS_TERMINATE
                if handle:
                    kernel32.TerminateProcess(handle, 0)
                    kernel32.CloseHandle(handle)
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
    return 0


def xlsx_has_rich_content(path: Path) -> bool:
    try:
        import zipfile

        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                low = name.lower()
                if any(low.startswith(p) for p in RICH_XLSX_PREFIXES):
                    return True
    except Exception:
        return False
    return False


def _cell_has_value(v) -> bool:
    if v is None:
        return False
    if isinstance(v, str):
        return bool(v.strip())
    return True


def _is_year_number(v) -> bool:
    return (
        isinstance(v, (int, float))
        and not isinstance(v, bool)
        and float(v).is_integer()
        and 1900 <= float(v) <= 2100
    )


def _get_cell_value(ws, row: int, col: int):
    cells = getattr(ws, "_cells", None)
    if cells is not None:
        cell = cells.get((row, col))
        return cell.value if cell is not None else None
    return ws.cell(row=row, column=col).value


def _sheet_data_bounds(ws):
    """返回工作表内容（含合并区域）边界 (min_row, max_row, min_col, max_col)，无内容返回 None。"""
    min_row = min_col = None
    max_row = max_col = 0
    cells = getattr(ws, "_cells", None)
    values = cells.values() if cells is not None else (c for row in ws.iter_rows() for c in row)
    for cell in values:
        if not _cell_has_value(cell.value):
            continue
        r, c = cell.row, cell.column
        if min_row is None or r < min_row:
            min_row = r
        if min_col is None or c < min_col:
            min_col = c
        if r > max_row:
            max_row = r
        if c > max_col:
            max_col = c
    for rng in ws.merged_cells.ranges:
        if not _cell_has_value(_get_cell_value(ws, rng.min_row, rng.min_col)):
            continue
        if min_row is None or rng.min_row < min_row:
            min_row = rng.min_row
        if min_col is None or rng.min_col < min_col:
            min_col = rng.min_col
        max_row = max(max_row, rng.max_row)
        max_col = max(max_col, rng.max_col)
    if min_row is None or min_col is None:
        return None
    return min_row, max_row, min_col, max_col


def _merge_map(ws):
    """{(row, col): (last_row, last_col)} 仅记录合并区域左上角。"""
    merges = {}
    for rng in ws.merged_cells.ranges:
        merges[(rng.min_row, rng.min_col)] = (rng.max_row, rng.max_col)
    return merges


def _row_cells(ws, row: int, min_col: int, max_col: int):
    """返回 [(col, value), ...] 该行在边界内的非空单元格。"""
    out = []
    for c in range(min_col, max_col + 1):
        v = _get_cell_value(ws, row, c)
        if _cell_has_value(v):
            out.append((c, v))
    return out


def _is_title_row(cells, merges, row: int) -> bool:
    if not cells:
        return False
    # 跨行合并的单元格说明不是标题行
    if any(merges.get((row, col), (row, col))[0] > row for col, _ in cells):
        return False
    width = 0
    for col, _ in cells:
        _, last_col = merges.get((row, col), (row, col))
        width += last_col - col + 1
    for col, _ in cells:
        _, last_col = merges.get((row, col), (row, col))
        if last_col > col and (last_col - col + 1) * 5 >= width * 4:
            return True
    # 整行只有一个非空单元格也视为标题/说明行
    return len(cells) == 1


def _is_pre_header_info_row(cells) -> bool:
    if not cells:
        return False
    for _, v in cells:
        if not isinstance(v, str):
            return False
        text = v.strip()
        label = text
        for sep in ("：", ":"):
            idx = text.find(sep)
            if idx >= 0:
                label = text[:idx].strip()
                break
        if label not in PRE_HEADER_INFO_LABELS:
            return False
    return True


def _is_text_value(v) -> bool:
    return isinstance(v, str) and bool(v.strip()) and not v.strip().startswith("=")


def _is_strong_header_row(cells) -> bool:
    return any(_is_text_value(v) and v.strip() in STRONG_HEADER_LABELS for _, v in cells)


def _header_cell_ratio(cells) -> float:
    """表头行中“文字或年份”单元格占比；数据行数字多，占比低。"""
    if not cells:
        return 0.0
    good = sum(1 for _, v in cells if _is_text_value(v) or _is_year_number(v))
    return good / len(cells)


def _row_cell_spans(ws, row, min_col, max_col, merges):
    """返回 [(col, last_col, last_row), ...]，用于判断子表头是否落在父列之下。"""
    out = []
    for col, _ in _row_cells(ws, row, min_col, max_col):
        last_row, last_col = merges.get((row, col), (row, col))
        out.append((col, last_col, last_row))
    return out


def _has_later_strong_header(ws, row, search_end, min_col, max_col, merges) -> bool:
    for r in range(row + 1, search_end + 1):
        cells = _row_cells(ws, r, min_col, max_col)
        if cells and not _is_title_row(cells, merges, r) and _is_strong_header_row(cells):
            return True
    return False


def _detect_header_rows(ws, bounds):
    """识别表头起止行（用于打印标题行），找不到返回 None。"""
    min_row, max_row, min_col, max_col = bounds
    search_end = min(min_row + 9, max_row)
    merges = _merge_map(ws)
    for row in range(min_row, search_end + 1):
        cells = _row_cells(ws, row, min_col, max_col)
        if not cells or _is_title_row(cells, merges, row):
            continue
        # 允许少量表格外的数字/杂项单元格，按“文字或年份”占比判断
        if _header_cell_ratio(cells) < 0.6:
            continue
        texts = [v.strip() for _, v in cells if _is_text_value(v)]
        years = [v for _, v in cells if _is_year_number(v)]
        if len(texts) < 2 and not (len(texts) == 1 and len(years) >= 2):
            continue
        strong = _is_strong_header_row(cells)
        # 没有常见表头关键词时，要求至少 3 个文字单元格，避免把“公司名+日期”这类说明行当表头
        if not strong and len(texts) < 3:
            continue
        # 表前“编制单位：…｜日期：…｜币种：…”说明行不能盖过下方真正的业务表头
        if _is_pre_header_info_row(cells) and _has_later_strong_header(
            ws, row, search_end, min_col, max_col, merges
        ):
            continue
        end = row
        parents = _row_cell_spans(ws, row, min_col, max_col, merges)
        limit = min(row + 5, max_row)
        for nxt in range(row + 1, limit + 1):
            c2 = _row_cells(ws, nxt, min_col, max_col)
            if not c2 or _is_title_row(c2, merges, nxt):
                break
            if _header_cell_ratio(c2) < 0.6:
                break
            t2 = [v for _, v in c2 if _is_text_value(v)]
            if len(t2) < 2:
                break
            # 子行文字落在“未纵向合并的父列”下，说明这是数据行而不是子表头
            if any(
                _is_text_value(v)
                and any(
                    p_col == col and p_last_col == p_col and p_last_row < nxt
                    for p_col, p_last_col, p_last_row in parents
                )
                for col, v in c2
            ):
                break
            end = nxt
            parents = _row_cell_spans(ws, nxt, min_col, max_col, merges)
        return row, end
    return None


def _measure_sheet(ws, bounds):
    """按参考项目的口径估算内容尺寸（pt）：列宽（字符）×5.6，行高累加。"""
    min_row, max_row, min_col, max_col = bounds
    widths = {}
    for cd in ws.column_dimensions.values():
        if cd.hidden:
            w = 0.0
        elif cd.width is not None and cd.width > 0:
            w = min(cd.width, 255.0)
        else:
            w = None
        mn, mx = cd.min, cd.max
        if not mn or not mx:
            continue
        for c in range(max(mn, min_col), min(mx, max_col) + 1):
            widths[c] = w
    default_w = ws.sheet_format.defaultColWidth
    if default_w is None or default_w <= 0:
        default_w = 8.43
    width_chars = 0.0
    for c in range(min_col, max_col + 1):
        w = widths.get(c)
        width_chars += default_w if w is None else max(w, 0.0)
    width_pt = width_chars * 5.6

    default_h = ws.sheet_format.defaultRowHeight
    if default_h is None or default_h <= 0:
        default_h = 15.0
    height_pt = 0.0
    for r in range(min_row, max_row + 1):
        rd = ws.row_dimensions.get(r)
        if rd is not None and rd.hidden:
            continue
        height_pt += rd.height if (rd is not None and rd.height is not None) else default_h
    return width_pt, height_pt


def _apply_sheet_print_layout(ws):
    """按参考项目的 A4 版面规则设置单个工作表的打印版式。"""
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.properties import PageSetupProperties

    bounds = _sheet_data_bounds(ws)
    has_drawing = bool(getattr(ws, "_images", None) or getattr(ws, "_charts", None))
    existing_area = ws.print_area
    has_existing_area = bool(existing_area)
    width_pt, height_pt = _measure_sheet(ws, bounds) if bounds else (0.0, 0.0)

    if width_pt > 0:
        portrait = (A4_PORTRAIT_USABLE[0] / width_pt) >= PORTRAIT_SCALE_THRESHOLD
    else:
        portrait = True
    usable_w, usable_h = A4_PORTRAIT_USABLE if portrait else A4_LANDSCAPE_USABLE
    effective_scale = min(1.0, usable_w / max(width_pt, 1.0))
    fit_height = (
        1
        if bounds
        and not has_drawing
        and height_pt * effective_scale <= usable_h * SINGLE_PAGE_HEIGHT_TOLERANCE
        else 0
    )

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait" if portrait else "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True, autoPageBreaks=False)
    # 页边距（cm → 英寸）：上 2.0、下 3.0、左右 1.5、页眉页脚 0.8
    ws.page_margins.left = ws.page_margins.right = 1.5 / 2.54
    ws.page_margins.top = 2.0 / 2.54
    ws.page_margins.bottom = 3.0 / 2.54
    ws.page_margins.header = ws.page_margins.footer = 0.8 / 2.54
    ws.print_options.horizontalCentered = True
    ws.print_options.gridLines = False

    if bounds and not has_existing_area and not has_drawing:
        min_row, max_row, min_col, max_col = bounds
        ws.print_area = (
            f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"
        )
    if bounds and not ws.print_title_rows:
        header = _detect_header_rows(ws, bounds)
        if header:
            ws.print_title_rows = f"{header[0]}:{header[1]}"


def set_excel_print_setup(src: Path, dst: Path) -> Path:
    """设置 Excel 打印版式（参考 Excel-Report-Formatting-Tool 的 A4 版面规则）：
    自动横/竖向、适应一页宽（短表压到一页高）、内容边界打印区域、重复表头、页边距、居中。
    返回用于转 PDF 的文件：成功设置返回 dst，否则退回原文件 src。"""
    if xlsx_has_rich_content(src):
        return src
    try:
        import openpyxl

        wb = openpyxl.load_workbook(src)
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            _apply_sheet_print_layout(ws)
        wb.save(dst)
        return dst
    except Exception:
        return src


def prepare_office_items(items: list[Item], office, job_dir: Path):
    """把 Word / Excel 文件批量转换为 PDF（Excel 先设置打印版式）。"""
    office_items = [it for it in items if it.kind == "office"]
    if not office_items:
        return

    src_dir = job_dir / "src"
    xlsx_dir = job_dir / "xlsx"
    prepped_dir = job_dir / "prepped"
    pdf_dir = job_dir / "pdf"
    for d in (src_dir, xlsx_dir, prepped_dir, pdf_dir):
        d.mkdir(parents=True, exist_ok=True)

    # 1) 复制到临时目录，使用 ASCII 文件名，避免同名冲突与路径编码问题
    staged: dict[Item, Path] = {}
    for i, it in enumerate(office_items):
        ext = it.path.suffix.lower()
        if ext in EXCEL_EXTS:
            dst = src_dir / f"x{i:04d}{ext}"
        else:
            dst = src_dir / f"w{i:04d}{ext}"
        try:
            shutil.copyfile(it.path, dst)
            staged[it] = dst
        except OSError as e:
            it.error = f"无法读取文件：{e}"

    # 微软 Office 模式：直接在 Excel/Word 内设置打印版式并导出 PDF，无需 openpyxl / LibreOffice
    if getattr(office, "engine", "lo") == "ms":
        inputs = list(staged.values())
        owner = {staged[it]: it for it in staged}
        converted, err = office.run(inputs, "pdf", pdf_dir)
        for inp, it in owner.items():
            out = converted.get(inp)
            if out is not None:
                it.pdf_path = out
            else:
                it.error = (
                    getattr(office, "last_errors", {}).get(str(inp.resolve()))
                    or err
                    or "微软 Office 转换失败"
                )
        return

    # 2) xls / xlsm 先转为 xlsx
    need_xlsx = [it for it in staged if it.path.suffix.lower() in (".xls", ".xlsm")]
    xlsx_map: dict[Item, Path] = {}
    if need_xlsx:
        inputs = [staged[it] for it in need_xlsx]
        converted, err = office.run(inputs, "xlsx", xlsx_dir)
        for it in need_xlsx:
            out = converted.get(staged[it])
            if out is None:
                it.error = err or "LibreOffice 无法转换该 Excel 文件"
            else:
                xlsx_map[it] = out

    # 3) 所有 xlsx（原生 xlsx 与 xls 转换所得）设置打印版式
    xlsx_items = [it for it in staged if it.path.suffix.lower() == ".xlsx"]
    xlsx_items += list(xlsx_map)
    to_pdf_xlsx: dict[Item, Path] = {}
    for it in xlsx_items:
        src = xlsx_map.get(it, staged.get(it))
        if src is None:
            continue
        dst = prepped_dir / (src.stem + ".xlsx")
        to_pdf_xlsx[it] = set_excel_print_setup(src, dst)

    # 4) 所有 Word 与 Excel 转 PDF
    pdf_inputs: list[Path] = []
    input_owner: dict[Path, Item] = {}
    for it in staged:
        ext = it.path.suffix.lower()
        if ext in EXCEL_EXTS:
            p = to_pdf_xlsx.get(it)
            if p is not None:
                pdf_inputs.append(p)
                input_owner[p] = it
        else:
            pdf_inputs.append(staged[it])
            input_owner[staged[it]] = it

    if not pdf_inputs:
        return
    converted, err = office.run(pdf_inputs, "pdf", pdf_dir)
    for inp, it in input_owner.items():
        out = converted.get(inp)
        if out is not None:
            it.pdf_path = out

    # 5) 失败项回退：用未做版式预处理的原始文件再试一次
    for inp, it in input_owner.items():
        if it.pdf_path is not None or it.error is not None:
            continue
        retry = xlsx_map.get(it, staged.get(it))
        if retry is not None and retry != inp:
            conv2, err2 = office.run([retry], "pdf", pdf_dir)
            if retry in conv2:
                it.pdf_path = conv2[retry]
                continue
        it.error = err or "LibreOffice 转换失败"


# ----------------------------------------------------------------------------
# 图片
# ----------------------------------------------------------------------------
def prepare_image(src: Path, dst_jpg: Path, max_px: int, rotate_landscape: bool) -> Path:
    Image, ImageOps = _import_pil()
    resample = getattr(Image, "Resampling", Image).LANCZOS
    # PIL 的 ROTATE_270 是顺时针旋转 90°：把横向图片转成竖向
    rotate_cw_90 = getattr(getattr(Image, "Transpose", Image), "ROTATE_270", 270)
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            rgba = im.convert("RGBA")
            bg = Image.new("RGB", rgba.size, "white")
            bg.paste(rgba, mask=rgba.split()[-1])
            im = bg
        elif im.mode != "RGB":
            im = im.convert("RGB")
        w, h = im.size
        if rotate_landscape and w > h:
            im = im.transpose(rotate_cw_90)
            w, h = im.size
        if max(w, h) > max_px:
            scale = max_px / max(w, h)
            im = im.resize(
                (max(1, round(w * scale)), max(1, round(h * scale))), resample
            )
        im.save(dst_jpg, "JPEG", quality=92, optimize=True)
    return dst_jpg


# ----------------------------------------------------------------------------
# PDF 生成
# ----------------------------------------------------------------------------
class Config:
    def __init__(self, args, fonts: Fonts):
        self.fonts = fonts
        self.margin = args.margin * MM
        self.bottom_margin = args.bottom_margin * MM
        self.toc = args.toc
        self.footer = args.footer
        self.rotate_pdf = not args.no_rotate_pdf
        self.rotate_images = not args.no_rotate_images
        self.max_image_px = args.max_image_px

    def content_rect(self):
        return pymupdf.Rect(
            self.margin,
            self.margin,
            A4_W - self.margin,
            A4_H - (self.bottom_margin if self.footer else self.margin),
        )


def add_placeholder(doc, it: Item, message: str, cfg: Config):
    fonts = cfg.fonts
    page = doc.new_page(width=A4_W, height=A4_H)
    fonts.apply(page)
    rect = cfg.content_rect()
    y = rect.y0 + 40
    page.insert_text(
        (rect.x0, y), "无法处理该文件", fontname=fonts.name, fontsize=16, color=(0.8, 0, 0)
    )
    y += 26
    for ln in wrap_text(it.rel, rect.width, 11, fonts):
        page.insert_text((rect.x0, y), ln, fontname=fonts.name, fontsize=11, color=(0, 0, 0))
        y += 16
    y += 8
    msg = message or "未知错误"
    for para in msg.splitlines() or [""]:
        for ln in wrap_text(para, rect.width, 9.5, fonts):
            page.insert_text(
                (rect.x0, y), ln, fontname=fonts.name, fontsize=9.5, color=(0.3, 0.3, 0.3)
            )
            y += 14
            if y > rect.y1 - 10:
                return


def add_pdf_item(doc, it: Item, cfg: Config) -> int:
    """把源 PDF 的各页放入 A4 竖向页面，返回实际页数。"""
    start_len = doc.page_count
    try:
        src = pymupdf.open(str(it.pdf_path))
        try:
            rect = cfg.content_rect()
            for pno in range(src.page_count):
                sp = src[pno]
                rot = 270 if (cfg.rotate_pdf and sp.rect.width > sp.rect.height + 1) else 0
                page = doc.new_page(width=A4_W, height=A4_H)
                page.show_pdf_page(rect, src, pno, rotate=rot)
        finally:
            src.close()
        return doc.page_count - start_len
    except Exception as e:
        while doc.page_count > start_len:
            doc.delete_page(doc.page_count - 1)
        it.error = f"无法处理 PDF：{e}"
        add_placeholder(doc, it, it.error, cfg)
        return 1


def add_image_item(doc, it: Item, cfg: Config, tmp_dir: Path, index: int) -> int:
    """把图片放入一张 A4 竖向页面，返回实际页数。"""
    try:
        jpg = prepare_image(
            it.path, tmp_dir / f"img_{index:05d}.jpg", cfg.max_image_px, cfg.rotate_images
        )
    except Exception as e:
        it.error = f"无法处理图片：{e}"
        add_placeholder(doc, it, it.error, cfg)
        return 1
    start_len = doc.page_count
    try:
        page = doc.new_page(width=A4_W, height=A4_H)
        page.insert_image(cfg.content_rect(), filename=str(jpg), keep_proportion=True)
        return 1
    except Exception as e:
        while doc.page_count > start_len:
            doc.delete_page(doc.page_count - 1)
        it.error = f"无法处理图片：{e}"
        add_placeholder(doc, it, it.error, cfg)
        return 1


def toc_layout(entries, cfg: Config, title: str, summary: str):
    """计算目录页布局，返回 [[(x, y, text, size), ...], ...]。"""
    fonts = cfg.fonts
    margin = cfg.margin
    bottom = A4_H - cfg.bottom_margin
    content_w = A4_W - 2 * margin
    pages = []
    ops = []
    y = margin + 18
    ops.append((margin, y, title, 16.0))
    y += 24
    ops.append((margin, y, "目录", 12.5))
    y += 18
    ops.append((margin, y, summary, 9.0))
    y += 18
    page_num_col = 44.0

    def page_break():
        nonlocal ops, y
        pages.append(ops)
        ops = []
        y = margin + 16

    for i, e in enumerate(entries, 1):
        num = f"{i}."
        num_w = fonts.width(num + " ", TOC_SIZE)
        avail = content_w - num_w - page_num_col
        lines = wrap_text(e["rel"], avail, TOC_SIZE, fonts)
        row_h = len(lines) * TOC_LINE_H + TOC_ROW_GAP
        if y + row_h > bottom:
            page_break()
        ops.append((margin, y, num, TOC_SIZE))
        for j, ln in enumerate(lines):
            ops.append((margin + num_w, y + j * TOC_LINE_H, ln, TOC_SIZE))
        pg = str(e["page"])
        ops.append((A4_W - margin - fonts.width(pg, TOC_SIZE), y, pg, TOC_SIZE))
        y += row_h
    pages.append(ops)
    return pages


def render_toc(doc, layout, cfg: Config):
    fonts = cfg.fonts
    for ops in layout:
        page = doc.new_page(width=A4_W, height=A4_H)
        fonts.apply(page)
        for x, y, text, size in ops:
            page.insert_text(
                (x, y), text, fontname=fonts.name, fontsize=size, color=(0, 0, 0)
            )


def add_footers(doc, items: list[Item], cfg: Config, title: str, toc_pages: int):
    fonts = cfg.fonts
    total = doc.page_count
    margin = cfg.margin
    line_y = A4_H - 30
    base_y = A4_H - 18
    left_w_max = A4_W - 2 * margin - 70

    left_map: dict[int, str] = {}
    for i in range(1, toc_pages + 1):
        left_map[i] = f"{title} · 目录"
    for it in items:
        for p in range(it.start_page, it.start_page + max(1, it.page_count)):
            left_map[p] = it.rel

    for idx in range(total):
        page = doc[idx]
        fonts.apply(page)
        pno = idx + 1
        left = truncate_to_width(left_map.get(pno, title), left_w_max, FOOTER_SIZE, fonts)
        right = f"第 {pno} / {total} 页"
        page.draw_line(
            pymupdf.Point(margin, line_y),
            pymupdf.Point(A4_W - margin, line_y),
            color=(0.75, 0.75, 0.75),
            width=0.5,
        )
        page.insert_text(
            (margin, base_y),
            left,
            fontname=fonts.name,
            fontsize=FOOTER_SIZE,
            color=(0.35, 0.35, 0.35),
        )
        rx = A4_W - margin - fonts.width(right, FOOTER_SIZE)
        page.insert_text(
            (rx, base_y),
            right,
            fontname=fonts.name,
            fontsize=FOOTER_SIZE,
            color=(0.35, 0.35, 0.35),
        )


def build_job(job: Job, cfg: Config, tmp_root: Path, office, job_idx: int):
    t0 = time.time()
    items = job.items
    job_dir = tmp_root / f"job_{job_idx:03d}"
    job_dir.mkdir(parents=True, exist_ok=True)

    # 1) Office 转换
    if office is not None:
        prepare_office_items(items, office, job_dir)
    else:
        for it in items:
            if it.kind == "office":
                it.error = "未找到可用的 Office 转换引擎（微软 Office 或 LibreOffice）"

    # 2) 预检页数
    for it in items:
        if it.error:
            it.page_count = 1
            continue
        if it.kind == "pdf":
            it.pdf_path = it.path
        if it.kind in ("pdf", "office"):
            try:
                d = pymupdf.open(str(it.pdf_path))
                n = d.page_count
                d.close()
                if n <= 0:
                    raise ValueError("PDF 没有页面")
                it.page_count = n
            except Exception as e:
                it.error = f"无法读取 PDF：{e}"
                it.page_count = 1
        else:
            it.page_count = 1

    # 3) 先生成内容页（不含目录），同时得到每个文件实际页数
    content = pymupdf.open()
    for idx, it in enumerate(items):
        if it.error:
            add_placeholder(content, it, it.error, cfg)
            it.page_count = 1
        elif it.kind == "image":
            it.page_count = add_image_item(content, it, cfg, job_dir, idx)
        else:
            it.page_count = add_pdf_item(content, it, cfg)
    content_pages = content.page_count

    # 记录各文件在内容区中的起始偏移（0-based）
    off = 0
    for it in items:
        it.start_page = off
        off += it.page_count

    # 4) 计算目录页数（目录页数变化会影响所有页码，迭代至稳定）
    toc_pages = 0
    layout = None
    if cfg.toc and items:
        toc_pages = 1
        for _ in range(8):
            entries = []
            for it in items:
                entries.append({"rel": it.rel, "page": toc_pages + 1 + it.start_page})
            summary = f"共 {len(items)} 个文件，内容 {content_pages} 页"
            layout = toc_layout(entries, cfg, job.name, summary)
            if len(layout) == toc_pages:
                break
            toc_pages = len(layout)

    # 5) 合并目录与内容
    if layout:
        doc = pymupdf.open()
        render_toc(doc, layout, cfg)
        doc.insert_pdf(content)
        content.close()
    else:
        doc = content

    # 转成绝对页码（1-based）
    for it in items:
        it.start_page = toc_pages + 1 + it.start_page

    # 6) 书签
    outline = []
    if toc_pages:
        outline.append([1, "目录", 1])
    for it in items:
        outline.append([1, it.rel, it.start_page])
    if outline:
        try:
            doc.set_toc(outline)
        except Exception:
            pass

    # 7) 页脚
    if cfg.footer:
        add_footers(doc, items, cfg, job.name, toc_pages)

    # 8) 元数据
    doc.set_metadata(
        {
            "title": f"0-{job.name}-已排版",
            "subject": f"{job.name} 资料汇总",
            "creator": "organize_to_pdf.py",
            "producer": "PyMuPDF",
        }
    )

    # 9) 原子写出
    job.out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_out = job.out_path.with_name(job.out_path.name + ".part")
    doc.save(str(tmp_out), garbage=3, deflate=True)
    total_pages = doc.page_count
    doc.close()
    os.replace(tmp_out, job.out_path)

    elapsed = time.time() - t0
    errors = [it for it in items if it.error]
    print(
        f"  已生成：{job.out_path}\n"
        f"    文件 {len(items)} 个（含错误占位 {len(errors)} 个），共 {total_pages} 页"
        f"（目录 {toc_pages} 页），用时 {elapsed:.1f}s",
        flush=True,
    )
    return errors


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------
def parse_args(argv=None):
    p = argparse.ArgumentParser(
        description="把目标文件夹中的 Word / Excel / PDF / 图片整理为 A4 竖向汇总 PDF（每个一级子文件夹一个 PDF）。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument("target", help="目标文件夹")
    p.add_argument("-o", "--outdir", help="统一输出目录（默认输出到各一级子文件夹内）")
    p.add_argument("--font", help="中文字体文件路径（.ttf/.ttc/.otf），用于目录与页脚")
    p.add_argument("--toc", action="store_true", help="生成目录页（默认不生成）")
    p.add_argument("--footer", action="store_true", help="生成页脚（默认不生成）")
    p.add_argument(
        "--no-rotate-pdf",
        action="store_true",
        help="横向的 PDF 页面不旋转（默认顺时针旋转 90° 以充分利用 A4 版面）",
    )
    p.add_argument(
        "--no-rotate-images",
        action="store_true",
        help="横向图片不旋转（默认顺时针旋转 90° 成竖向后再放入页面）",
    )
    p.add_argument("--margin", type=float, default=12.0, help="页边距（毫米）")
    p.add_argument(
        "--bottom-margin", type=float, default=16.0, help="下边距（毫米，留出页脚空间）"
    )
    p.add_argument("--max-image-px", type=int, default=3000, help="图片最长边像素上限")
    p.add_argument(
        "--skip-office",
        action="store_true",
        help="跳过 Word / Excel 文件（不转换为 PDF）",
    )
    p.add_argument(
        "--engine",
        choices=["ms", "auto", "lo"],
        default="ms",
        help="Word/Excel 转换引擎：ms=只用微软 Office（默认，需 Windows 安装微软 Office 和 pywin32）；"
        "lo=只用 LibreOffice；auto=优先微软 Office，不可用时回退 LibreOffice",
    )
    p.add_argument("--soffice", help="LibreOffice 的 soffice 可执行文件路径（--engine lo 或 auto 回退时使用）")
    p.add_argument(
        "--office-timeout",
        type=int,
        default=600,
        help="Office 批量转换超时时间（秒），超时自动跳过卡住的单个文件",
    )
    p.add_argument("--dry-run", action="store_true", help="只列出将要处理的文件，不生成 PDF")
    return p.parse_args(argv)


def main(argv=None) -> int:
    if argv is None:
        argv = sys.argv[1:]
    if argv and argv[0] == "--ms-office-worker":
        return ms_office_worker(argv[1])
    args = parse_args(argv)
    try:
        pymupdf.TOOLS.mupdf_display_errors(False)
        pymupdf.TOOLS.mupdf_display_warnings(False)
    except Exception:
        pass

    target = Path(args.target).expanduser()
    if not target.exists():
        print(f"目标文件夹不存在：{target}", file=sys.stderr)
        return 2
    if not target.is_dir():
        print(f"目标不是文件夹：{target}", file=sys.stderr)
        return 2
    target = target.resolve()

    outdir = Path(args.outdir).expanduser().resolve() if args.outdir else None
    font_path = find_cjk_font(args.font)
    fonts = Fonts(font_path)
    if font_path:
        print(f"目录字体：{font_path}")
    else:
        print("目录字体：PyMuPDF 内置 china-s（可用 --font 指定中文字体文件）")

    cfg = Config(args, fonts)

    # 组装任务：每个一级子文件夹一个 PDF
    subdirs = sorted(
        [d for d in target.iterdir() if d.is_dir() and not d.name.startswith(".")],
        key=lambda p: natural_key(p.name),
    )
    jobs: list[Job] = []
    for d in subdirs:
        name = d.name
        outp = (outdir or d) / f"0-{name}-已排版.pdf"
        items, skipped = collect_items(d, {outp}, recursive=True)
        jobs.append(Job(d, name, outp, items, skipped))

    # 根目录散文件
    root_items, root_skipped = collect_items(
        target,
        {(outdir or target) / f"0-{target.name}-已排版.pdf"},
        recursive=False,
    )
    if root_items:
        name = target.name
        outp = (outdir or target) / f"0-{name}-已排版.pdf"
        jobs.append(Job(target, name, outp, root_items, root_skipped))

    if not jobs:
        print("没有找到可处理的文件。")
        return 0

    if args.skip_office:
        for j in jobs:
            kept = [it for it in j.items if it.kind != "office"]
            skipped_n = len(j.items) - len(kept)
            if skipped_n:
                j.skipped[".docx/.xlsx 等 Office 文件"] = (
                    j.skipped.get(".docx/.xlsx 等 Office 文件", 0) + skipped_n
                )
            j.items = kept

    # 选择 Office 转换引擎
    office_needed = any(it.kind == "office" for j in jobs for it in j.items)
    engine_used = None
    soffice = None
    if office_needed:
        if args.engine in ("ms", "auto"):
            if sys.platform != "win32":
                if args.engine == "ms":
                    print("微软 Office COM 转换仅支持 Windows 系统。", file=sys.stderr)
                    return 2
            else:
                try:
                    import pythoncom  # noqa: F401
                    import win32com.client  # noqa: F401

                    ms_ok = True
                    ms_reason = ""
                except Exception as e:
                    ms_ok = False
                    ms_reason = f"缺少 pywin32 依赖（{e}）"
                if ms_ok and args.engine == "auto":
                    ms_ok, ms_reason = check_ms_office_available()
                if ms_ok:
                    engine_used = "ms"
                    print("Office 转换引擎：微软 Office（COM 自动化）")
                elif args.engine == "ms":
                    print(
                        f"无法使用微软 Office 转换：{ms_reason or '请确认已安装微软桌面版 Office'}。\n"
                        "也可以改用 --engine lo（LibreOffice）或 --skip-office。",
                        file=sys.stderr,
                    )
                    return 2
                else:
                    print(f"微软 Office 不可用（{ms_reason}），尝试回退 LibreOffice…")
        if engine_used is None:
            soffice = find_soffice(args.soffice)
            if not soffice:
                print(
                    "未找到可用的转换引擎。\n"
                    "微软 Office 模式需要 Windows 安装微软 Office 和 pywin32；\n"
                    "LibreOffice 模式请安装 LibreOffice（https://www.libreoffice.org/download/）"
                    "或用 --soffice 指定路径；\n"
                    "也可以用 --skip-office 跳过 Office 文件。",
                    file=sys.stderr,
                )
                return 2
            engine_used = "lo"
            print(f"Office 转换引擎：LibreOffice（{soffice}）")

    if args.dry_run:
        for j in jobs:
            kinds: dict[str, int] = {}
            for it in j.items:
                kinds[it.kind] = kinds.get(it.kind, 0) + 1
            print(
                f"[{j.name}] 文件 {len(j.items)} 个 {kinds}，跳过 {sum(j.skipped.values())} 个"
                f" {j.skipped or ''} -> {j.out_path}"
            )
        return 0

    tmp_root = Path(tempfile.mkdtemp(prefix="orgpdf_"))
    if engine_used == "ms":
        office = MSOfficeRunner(tmp_root / "ms_office", args.office_timeout)
    elif engine_used == "lo":
        office = OfficeRunner(soffice, tmp_root / "office", args.office_timeout)
    else:
        office = None
    all_errors: list[Item] = []
    failed_jobs = 0
    try:
        for idx, j in enumerate(jobs):
            print(
                f"[{idx + 1}/{len(jobs)}] {j.name}：{len(j.items)} 个文件"
                f"（跳过 {sum(j.skipped.values())} 个）",
                flush=True,
            )
            try:
                errs = build_job(j, cfg, tmp_root, office, idx)
                all_errors.extend(errs)
            except Exception as e:
                failed_jobs += 1
                print(f"  处理失败：{e}", file=sys.stderr)
    finally:
        shutil.rmtree(tmp_root, ignore_errors=True)

    print()
    print(f"完成：生成 {len(jobs) - failed_jobs} 个 PDF。")
    if all_errors:
        print(f"有 {len(all_errors)} 个文件处理失败（已用占位页代替）：")
        for it in all_errors[:30]:
            print(f"  - {it.rel}: {it.error}")
        if len(all_errors) > 30:
            print(f"  ... 其余 {len(all_errors) - 30} 个略")
    if failed_jobs:
        print(f"有 {failed_jobs} 个一级子文件夹整体处理失败，请查看上面的错误信息。")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
