#!/usr/bin/env python3
"""运行环境与依赖能力自动探测器（Dependency Check & Fallback Advisor）。

设计目标：
- 零外部依赖（仅使用 Python 标准库即可运行）。
- 自动检测 Python 版本、`uv` 包管理器、各可选 Python 库（`python-docx`、`pypdf`、`pymupdf`、`pdfplumber`、`typst`、`pdf2docx`）、
  平台原生 Office 引擎（Windows Word COM / macOS Word AppleScript）、系统级中文字体以及本地 OCR 工具。
- 对任何缺失的可选依赖给出明确的降级执行方案，确保绝不因缺少单一可选依赖导致整个 Skill 不可用。
"""

from __future__ import annotations

import argparse
import importlib.metadata
import importlib.util
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from status_and_log import STATUS_PASS, STATUS_WARN, emit_json, ensure_utf8_stdio


PYTHON_PACKAGES: list[tuple[str, str, str, str]] = [
    # (import_name, dist_name, capability_desc, fallback_advice)
    (
        "docx",
        "python-docx",
        "Word (.docx) 样式、双字体、段落缩进与学术三线表排版",
        "可通过 `uv run --no-project --with python-docx` 按需加载，或降级使用本机 Microsoft Word COM / AppleScript 原生模式。",
    ),
    (
        "pypdf",
        "pypdf",
        "PDF 无损结构合并、拆分、重排、旋转（保留书签/链接/AcroForm）",
        "可通过 `uv run --no-project --with pypdf` 按需加载。",
    ),
    (
        "pymupdf",
        "pymupdf",
        "PDF 结构探测、裁剪、中文印章水印、表单填写、页面渲染与版式/取证质检",
        "可通过 `uv run --no-project --with pymupdf` 按需加载；若版本 < 2.0，压缩自动降级为无损流压缩。",
    ),
    (
        "pdfplumber",
        "pdfplumber",
        "PDF 结构化数据表格提取",
        "可通过 `uv run --no-project --with pdfplumber` 加载，或降级为 `render` 渲染 PNG + 视觉识读。",
    ),
    (
        "typst",
        "typst",
        "Typst 中文理工科学术讲义、试卷、实验报告与复杂数学公式编译",
        "可通过 `uv run --no-project --with typst` 加载，或降级使用双格式引擎生成原生 OMML 公式 Word 文档。",
    ),
    (
        "pdf2docx",
        "pdf2docx",
        "文字型 PDF 无头转换为可编辑 Word (.docx)",
        "可通过 `uv run --no-project --with pdf2docx` 加载，或采用 `extract-text` + Typst/Word 重排路径。",
    ),
]


CJK_FONT_CANDIDATES: list[tuple[str, str]] = [
    (r"C:\Windows\Fonts\simsun.ttc", "SimSun (宋体)"),
    (r"C:\Windows\Fonts\simhei.ttf", "SimHei (黑体)"),
    (r"C:\Windows\Fonts\msyh.ttc", "Microsoft YaHei (微软雅黑)"),
    (r"C:\Windows\Fonts\kaiti.ttf", "KaiTi (楷体)"),
    (r"C:\Windows\Fonts\simfang.ttf", "FangSong (仿宋)"),
    ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"),
    ("/System/Library/Fonts/STHeiti Light.ttc", "STHeiti"),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK"),
    ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "WenQuanYi Zen Hei"),
]


def _is_windowsapps_stub(exe_path: str | None) -> bool:
    if not exe_path:
        return False
    norm = exe_path.replace("/", "\\").lower()
    return "\\microsoft\\windowsapps\\" in norm


def _probe_package(import_name: str, dist_name: str) -> dict[str, Any]:
    """在不触发重型副作用的前提下检测当前 Python 解释器是否已安装目标库及版本号。"""
    spec = importlib.util.find_spec(import_name)
    if spec is None:
        return {"installed_in_current_python": False, "version": None}
    ver: str | None = None
    for candidate_dist in (dist_name, dist_name.lower(), import_name):
        try:
            ver = importlib.metadata.version(candidate_dist)
            break
        except importlib.metadata.PackageNotFoundError:
            continue
    if ver is None:
        try:
            mod = __import__(import_name)
            ver = getattr(mod, "__version__", "installed")
        except Exception:
            ver = "installed"
    return {"installed_in_current_python": True, "version": ver}


def _detect_word_native() -> dict[str, Any]:
    """检测本机桌面版 Microsoft Word 自动化能力（不主动拉起 WINWORD.EXE 进程，避免弹窗或耗时）。"""
    sys_name = platform.system().lower()
    if sys_name == "windows":
        clsid_registered = False
        try:
            import winreg

            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID") as key:
                val, _ = winreg.QueryValueEx(key, "")
                clsid_registered = bool(val)
        except Exception:
            clsid_registered = False
        ps_exe = shutil.which("powershell.exe") or shutil.which("pwsh")
        available = bool(clsid_registered and ps_exe)
        return {
            "platform": "windows",
            "engine": "Word.Application COM (PowerShell)",
            "available": available,
            "clsid_registered": clsid_registered,
            "powershell": ps_exe,
            "fallback": (
                None
                if available
                else "当前环境不可用 Word COM：Word 排版走纯 python-docx 路径（提醒用户按 Ctrl+A -> F9 刷新域）；PDF 生成优先走 Typst 学术编译路径。"
            ),
        }
    if sys_name == "darwin":
        app_exists = Path("/Applications/Microsoft Word.app").is_dir()
        osascript_exe = shutil.which("osascript")
        available = bool(app_exists and osascript_exe)
        return {
            "platform": "macos",
            "engine": "Microsoft Word for Mac (AppleScript)",
            "available": available,
            "app_installed": app_exists,
            "osascript": osascript_exe,
            "fallback": (
                "首次运行需允许 macOS 自动化权限；AppleScript 不返回域更新错误索引，刷新后须运行 verify_docx.py 复核。"
                if available
                else "未检测到 Microsoft Word for Mac：Word 排版走纯 python-docx 路径；PDF 生成走 Typst 编译路径。"
            ),
        }
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    return {
        "platform": sys_name,
        "engine": "none (Linux/other)",
        "available": False,
        "libreoffice_detected": soffice,
        "fallback": "Linux 环境无原生 Microsoft Word：Word 结构检查、校验与 python-docx 排版 100% 可用；PDF 排版与生成请走 Typst 路径。",
    }


def detect_cjk_fonts() -> list[dict[str, str]]:
    """枚举当前操作系统可直接用于 PDF 中文印章、表单渲染与 Typst 编译的中文字体。"""
    found: list[dict[str, str]] = []
    for fpath, label in CJK_FONT_CANDIDATES:
        if Path(fpath).is_file():
            found.append({"path": fpath, "label": label})
    return found


def check_environment(probe_uv_cache: bool = False) -> dict[str, Any]:
    """执行完整运行环境与依赖能力体检。"""
    uv_exe = shutil.which("uv")
    uv_version: str | None = None
    if uv_exe:
        try:
            proc = subprocess.run([uv_exe, "--version"], capture_output=True, text=True, timeout=5)
            if proc.returncode == 0:
                uv_version = proc.stdout.strip()
        except Exception:
            pass

    git_bash = shutil.which("bash")
    if os.name == "nt" and not git_bash:
        default_gb = Path(r"C:\Program Files\Git\bin\bash.exe")
        if default_gb.is_file():
            git_bash = str(default_gb)

    packages_report: dict[str, dict[str, Any]] = {}
    for imp_name, dist_name, desc, fallback in PYTHON_PACKAGES:
        info = _probe_package(imp_name, dist_name)
        packages_report[dist_name] = {
            **info,
            "import_name": imp_name,
            "capability": desc,
            "uv_on_demand_flag": f"--with {dist_name}",
            "fallback": fallback,
        }

    # 可选：探测 uv 本地离线缓存是否已具备核心依赖包
    uv_offline_ready = False
    if probe_uv_cache and uv_exe:
        try:
            cmd = [
                uv_exe, "run", "--no-project", "--offline", "--link-mode=copy",
                "--with", "python-docx", "--with", "pypdf", "--with", "pymupdf",
                "--with", "pdfplumber", "--with", "typst", "--with", "pdf2docx",
                "python", "-c", "import docx, pypdf, pymupdf, pdfplumber, typst, pdf2docx; print('OK')",
            ]
            pr = subprocess.run(cmd, capture_output=True, text=True, timeout=25)
            uv_offline_ready = (pr.returncode == 0 and "OK" in pr.stdout)
        except Exception:
            uv_offline_ready = False

    word_native = _detect_word_native()
    cjk_fonts = detect_cjk_fonts()
    ocr_tools = {
        "tesseract": shutil.which("tesseract"),
        "docling": shutil.which("docling"),
        "mineru": shutil.which("mineru"),
        "multimodal_render_fallback": "短篇扫描件（<=15页）或混合型 PDF 缺失页无需安装重型 OCR，直接调用 `render` 导出 PNG 结合多模态视觉按页转录（重型 MinerU/Docling 首次下载权重前必须征得用户确认）。",
    }

    warnings: list[str] = []
    if not uv_exe and not all(v["installed_in_current_python"] for v in packages_report.values()):
        warnings.append("未检测到 `uv` 且当前 Python 环境缺少部分可选库；建议安装 `uv` 以实现零虚拟环境按需运行。")
    if not cjk_fonts:
        warnings.append("未在标准字体目录检测到中文字体（如宋体/黑体/微软雅黑/PingFang/NotoSansCJK），PDF 中文印章与表单外观流将降级为西文字体。")
    if not word_native["available"]:
        warnings.append(str(word_native["fallback"]))

    status = STATUS_WARN if warnings else STATUS_PASS
    return {
        "status": status,
        "platform": {
            "system": platform.system(),
            "release": platform.release(),
            "machine": platform.machine(),
            "python_executable": sys.executable,
            "python_version": sys.version.split()[0],
            "is_windowsapps_stub": _is_windowsapps_stub(sys.executable),
        },
        "runners": {
            "uv_available": bool(uv_exe),
            "uv_path": uv_exe,
            "uv_version": uv_version,
            "uv_offline_all_cached": uv_offline_ready if probe_uv_cache else "not_probed",
            "bash_path": git_bash,
        },
        "stdlib_zero_dep_capabilities": [
            "Word 结构深度探测 (scripts/word/inspect_docx.py)",
            "Word 排版前后取证级完整性校验 (scripts/word/verify_docx.py)",
            "智能任务路由与需求识别 (scripts/common/document_router.py)",
            "环境依赖与降级方案检查 (scripts/common/dependency_check.py)",
        ],
        "python_packages": packages_report,
        "word_native_automation": word_native,
        "cjk_fonts": {
            "available_count": len(cjk_fonts),
            "primary_font": cjk_fonts[0] if cjk_fonts else None,
            "fonts": cjk_fonts,
        },
        "ocr_capabilities": ocr_tools,
        "warnings": warnings,
        "recommended_uv_command_prefix": (
            "uv run --no-project --with python-docx --with pypdf --with pymupdf --with pdfplumber --with typst --with pdf2docx python"
        ),
    }


def main() -> int:
    ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="检查 academic-document-master 运行环境、依赖状态及自动降级方案")
    ap.add_argument("--probe-uv-cache", action="store_true", help="同时验证 uv 本地离线缓存是否已齐备全部核心包")
    args = ap.parse_args()
    emit_json(check_environment(probe_uv_cache=args.probe_uv_cache))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
