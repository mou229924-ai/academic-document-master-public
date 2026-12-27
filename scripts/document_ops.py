#!/usr/bin/env python3
"""academic-document-master 统一命令行总入口（Unified Document Operations CLI）。

本脚本作为整个 Skill 的唯一 Python 总控调度层，全部内部路径均基于 `__file__` 动态相对解析，
支持任意目录迁移与中文/空格/Unicode 路径，统一串联以下子系统：
- `env`          : 运行环境、Python/uv 包、Word COM/AppleScript、中文字体及降级方案体检
- `route`        : 自然语言需求识别、智能模块分发与按需加载参考文档推荐
- `inspect`      : 自动按扩展名识别并一键探测 `.docx`、`.pdf` 或 `.typ` 文档结构
- `word`         : Word 文档处理子系统（`inspect` / `format` / `verify` / `native`）
- `pdf`          : PDF 原生处理与表单/水印/提取子系统（转发至 `pdf/pdf_ops.py` 全部子命令）
- `typst`        : Typst 中文理工科编译、公式检查与修复快捷入口（`build` / `check-stem` / `auto-repair`）
- `convert`      : Word <-> PDF 双向转换与现有 PDF 重排流水线（`pdf-to-word` / `word-to-pdf` / `pdf-reformat`）
- `dual-generate`: 单一验证源同时生成原生 OMML 公式 Word 与出版级 PDF + 跨格式一致性核验
- `qa`           : 统一五层质量检查系统（文件 / 内容 / 视觉版式 / 理工科公式 / 跨格式一致性）
- `auto-repair`  : 默认最多 3 轮的幂等、非破坏性自动修复闭环
"""

from __future__ import annotations

import argparse
import json
import platform
import subprocess
import sys
from pathlib import Path
from typing import Any

SCRIPTS_ROOT = Path(__file__).resolve().parent
COMMON_DIR = SCRIPTS_ROOT / "common"
WORD_DIR = SCRIPTS_ROOT / "word"
PDF_DIR = SCRIPTS_ROOT / "pdf"
WORKFLOWS_DIR = SCRIPTS_ROOT / "workflows"

for _mod_dir in (SCRIPTS_ROOT, COMMON_DIR, WORD_DIR, PDF_DIR, WORKFLOWS_DIR):
    if str(_mod_dir) not in sys.path:
        sys.path.insert(0, str(_mod_dir))

from dependency_check import check_environment
from document_router import route_request
from file_guard import OutputGuardError
from status_and_log import (
    EXIT_ENGINE_ERROR,
    EXIT_OK,
    EXIT_USAGE_OR_GUARD,
    STATUS_FAIL,
    STATUS_PASS,
    emit_json,
    ensure_utf8_stdio,
    status_to_exit_code,
)


def _run_python_script_inproc_or_subproc(script_path: Path, argv: list[str]) -> int:
    """在当前解释器子进程中运行目标子模块脚本，完整保留其参数解析与标准输出流。"""
    proc = subprocess.run([sys.executable, str(script_path), *argv])
    return proc.returncode


def _handle_env(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(prog="document_ops.py env", description="检查运行环境、依赖及降级方案")
    ap.add_argument("--probe-uv-cache", action="store_true", help="检测 uv 离线本地缓存是否已包含全部核心依赖")
    args = ap.parse_args(argv)
    emit_json(check_environment(probe_uv_cache=args.probe_uv_cache))
    return EXIT_OK


def _handle_route(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(prog="document_ops.py route", description="根据自然语言请求自动分发执行模块与参考文档")
    ap.add_argument("--query", required=True, help="用户自然语言需求")
    ap.add_argument("--inputs", nargs="*", default=None, help="输入文件路径列表")
    ap.add_argument("--template", default=None, help="可选模板路径 (.docx/.dotx)")
    args = ap.parse_args(argv)
    emit_json(route_request(args.query, inputs=args.inputs, template=args.template))
    return EXIT_OK


def _handle_auto_inspect(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(prog="document_ops.py inspect", description="自动按文件类型探测 .docx / .pdf / .typ 文档结构")
    ap.add_argument("input", type=Path, help="待检查的文件路径")
    ap.add_argument("--format", choices=("json", "markdown"), default="json", help="输出格式（默认 json）")
    args, extra = ap.parse_known_args(argv)
    target = args.input.resolve()
    if not target.is_file():
        emit_json({"status": STATUS_FAIL, "reason": f"文件不存在: {target}"}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD

    ext = target.suffix.lower()
    if ext in (".docx", ".docm"):
        return _run_python_script_inproc_or_subproc(
            WORD_DIR / "inspect_docx.py",
            [str(target), "--format", args.format, *extra],
        )
    if ext == ".pdf":
        return _run_python_script_inproc_or_subproc(
            PDF_DIR / "pdf_ops.py",
            ["inspect", str(target), *extra],
        )
    if ext == ".typ":
        import pdf_qa

        rep = pdf_qa.analyze_stem_content(target)
        emit_json({"status": rep["status"], "type": "typst_source", "stem_inspection": rep})
        return status_to_exit_code(rep["status"])

    emit_json({"status": STATUS_FAIL, "reason": f"不支持自动结构探测的文件扩展名: {ext}"}, to_stderr=True)
    return EXIT_USAGE_OR_GUARD


def _handle_word(argv: list[str]) -> int:
    if not argv or argv[0] in ("-h", "--help"):
        print(
            "Usage: document_ops.py word <inspect|format|verify|native> [args...]\n"
            "  inspect <input.docx> [--format json|markdown]\n"
            "  format  <input.docx> [--output <out.docx>] [--spec <spec.json>] [--repair-pdf-artifacts]\n"
            "  verify  <orig.docx> <fmt.docx> [--format json|markdown] [--allow-paragraph-splits]\n"
            "  native  --action <UpdateFields|ExportPdf|UpdateAndExportPdf|CopyTemplateStyles|ConvertToTransitional> "
            "--input <in.docx> [--output <out.docx>] [--template <tpl.dotx>] [--pdf <out.pdf>] [--source-pdf <src.pdf>] [--in-place] [--overwrite]"
        )
        return EXIT_OK if argv else EXIT_USAGE_OR_GUARD

    sub = argv[0]
    rest = argv[1:]
    if sub == "inspect":
        return _run_python_script_inproc_or_subproc(WORD_DIR / "inspect_docx.py", rest)
    if sub == "format":
        return _run_python_script_inproc_or_subproc(WORD_DIR / "format_docx.py", rest)
    if sub == "verify":
        return _run_python_script_inproc_or_subproc(WORD_DIR / "verify_docx.py", rest)
    if sub == "native":
        ap = argparse.ArgumentParser(prog="document_ops.py word native")
        ap.add_argument("--action", default="UpdateFields")
        ap.add_argument("--input", required=True)
        ap.add_argument("--output", default="")
        ap.add_argument("--template", default="")
        ap.add_argument("--pdf", default="")
        ap.add_argument("--source-pdf", default="")
        ap.add_argument("--in-place", action="store_true")
        ap.add_argument("--overwrite", action="store_true")
        ns = ap.parse_args(rest)

        sys_name = platform.system().lower()
        if sys_name == "windows":
            import tempfile

            payload = {
                "InputPath": str(Path(ns.input).resolve()),
                "Action": ns.action,
                "OutputPath": str(Path(ns.output).resolve()) if ns.output else "",
                "TemplatePath": str(Path(ns.template).resolve()) if ns.template else "",
                "PdfPath": str(Path(ns.pdf).resolve()) if ns.pdf else "",
                "SourcePdfPath": str(Path(ns.source_pdf).resolve()) if ns.source_pdf else "",
                "InPlace": bool(ns.in_place),
                "Overwrite": bool(ns.overwrite),
            }
            with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", prefix="adm_wcom_", suffix=".json", delete=False) as tf:
                json.dump(payload, tf, ensure_ascii=False)
                tf_path = Path(tf.name)
            try:
                pr = subprocess.run([
                    "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                    "-File", str(WORD_DIR / "word_com_ops.ps1"),
                    "-ParamsJsonPath", str(tf_path),
                ])
                return pr.returncode
            finally:
                tf_path.unlink(missing_ok=True)

        if sys_name == "darwin":
            cmd = ["bash", str(WORD_DIR / "word_ops.sh"), "word", "--action", ns.action, "--input", ns.input]
            if ns.output:
                cmd.extend(["--output", ns.output])
            if ns.template:
                cmd.extend(["--template", ns.template])
            if ns.pdf:
                cmd.extend(["--pdf", ns.pdf])
            if ns.source_pdf:
                cmd.extend(["--source-pdf", ns.source_pdf])
            if ns.in_place:
                cmd.append("--in-place")
            if ns.overwrite:
                cmd.append("--overwrite")
            return subprocess.run(cmd).returncode

        emit_json({
            "status": "NEEDS_REVIEW",
            "reason": f"当前操作系统 ({sys_name}) 不支持桌面版 Microsoft Word 原生自动化。",
        }, to_stderr=True)
        return EXIT_ENGINE_ERROR

    emit_json({"status": STATUS_FAIL, "reason": f"未知的 word 子命令: {sub}"}, to_stderr=True)
    return EXIT_USAGE_OR_GUARD


def _handle_pdf(argv: list[str]) -> int:
    return _run_python_script_inproc_or_subproc(PDF_DIR / "pdf_ops.py", argv)


def _handle_typst(argv: list[str]) -> int:
    if not argv or argv[0] in ("-h", "--help"):
        print(
            "Usage: document_ops.py typst <build|check-stem|auto-repair> [args...]\n"
            "  build       <doc.typ> [--output <doc.pdf>] [--font-dir <dir>] [--overwrite]\n"
            "  check-stem  <doc.typ> [--strict]\n"
            "  auto-repair <doc.typ> [--max-rounds 3] [--output <fixed.typ>] [--pdf-output <out.pdf>] [--render-dir <dir>]"
        )
        return EXIT_OK if argv else EXIT_USAGE_OR_GUARD

    sub = argv[0]
    rest = argv[1:]
    if sub == "build":
        return _run_python_script_inproc_or_subproc(PDF_DIR / "pdf_ops.py", ["typst-build", *rest])
    if sub == "check-stem":
        return _run_python_script_inproc_or_subproc(PDF_DIR / "pdf_ops.py", ["check-stem", *rest])
    if sub in ("auto-repair", "auto-fix"):
        return _run_python_script_inproc_or_subproc(WORKFLOWS_DIR / "quality_control.py", ["auto-repair", *rest])

    emit_json({"status": STATUS_FAIL, "reason": f"未知的 typst 子命令: {sub}"}, to_stderr=True)
    return EXIT_USAGE_OR_GUARD


def _handle_convert(argv: list[str]) -> int:
    return _run_python_script_inproc_or_subproc(WORKFLOWS_DIR / "conversion_pipeline.py", argv)


def _handle_dual_generate(argv: list[str]) -> int:
    return _run_python_script_inproc_or_subproc(WORKFLOWS_DIR / "dual_source_generator.py", argv)


def _handle_qa(argv: list[str]) -> int:
    return _run_python_script_inproc_or_subproc(WORKFLOWS_DIR / "quality_control.py", ["check", *argv])


def _handle_auto_repair(argv: list[str]) -> int:
    return _run_python_script_inproc_or_subproc(WORKFLOWS_DIR / "quality_control.py", ["auto-repair", *argv])


def print_top_help() -> None:
    print(
        """academic-document-master — 统一学术文档处理、跨格式转换与五层质检系统

Usage:
  python scripts/document_ops.py <command> [options...]

Top-Level Commands:
  env            环境体检、依赖版本检测及自动降级方案报告
  route          根据自然语言请求识别意图、分发执行模块与按需加载参考文档
  inspect        自动识别 .docx / .pdf / .typ 并执行一键结构探测
  word           Word (.docx) 学术文档子系统 (inspect | format | verify | native)
  pdf            PDF 原生处理子系统 (inspect | merge | split | reorder | rotate | crop | compress |
                 encrypt | decrypt | stamp | extract-text | extract-tables | render | forms-list |
                 forms-fill | typst-build | pdf-to-docx | verify | check-layout | check-stem | auto-fix)
  typst          Typst 中文理工科排版子系统 (build | check-stem | auto-repair)
  convert        Word <-> PDF 双向转换与重排 (pdf-to-word | word-to-pdf | pdf-reformat)
  dual-generate  单一验证源同时生成原生公式 Word (.docx) 与出版级 PDF (.pdf)
  qa             统一五层质量检查 (文件 / 内容 / 视觉版式 / 理工科公式 / 跨格式一致性)
  auto-repair    最多三轮幂等自动修复闭环 (支持 .docx / .typ / .pdf)
"""
    )


DISPATCH_TABLE = {
    "env": _handle_env,
    "route": _handle_route,
    "inspect": _handle_auto_inspect,
    "word": _handle_word,
    "pdf": _handle_pdf,
    "typst": _handle_typst,
    "convert": _handle_convert,
    "dual-generate": _handle_dual_generate,
    "qa": _handle_qa,
    "auto-repair": _handle_auto_repair,
}


def main() -> int:
    ensure_utf8_stdio()
    if len(sys.argv) < 2 or sys.argv[1] in ("-h", "--help", "help"):
        print_top_help()
        return EXIT_OK if len(sys.argv) >= 2 else EXIT_USAGE_OR_GUARD

    cmd = sys.argv[1]
    rest = sys.argv[2:]
    handler = DISPATCH_TABLE.get(cmd)
    if handler is None:
        emit_json({
            "status": STATUS_FAIL,
            "reason": f"未知顶层命令 '{cmd}'。可用命令: {sorted(DISPATCH_TABLE.keys())}",
        }, to_stderr=True)
        return EXIT_USAGE_OR_GUARD

    try:
        return handler(rest)
    except OutputGuardError as exc:
        emit_json({"status": STATUS_FAIL, "error_type": "OutputGuardError", "reason": str(exc)}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD
    except (FileNotFoundError, ValueError) as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD
    except Exception as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_ENGINE_ERROR


if __name__ == "__main__":
    raise SystemExit(main())
