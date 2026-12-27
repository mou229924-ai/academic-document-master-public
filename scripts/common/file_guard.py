#!/usr/bin/env python3
"""跨模块统一原子文件保护器（File Guard）。

核心安全铁律：
1. 绝对禁止覆盖任何输入源文件或模板文件（结合规范化路径、大小写不敏感匹配与 `os.path.samefile` 硬件文件标识检查），
   即使显式传入 `--overwrite` 也严禁覆盖输入源。
2. 省略显式输出路径时，自动生成 `<stem>_<suffix><ext>`，遇到同名已有文件自动递增 `_v2`、`_v3`...
3. 显式指定输出路径且目标文件已存在时，默认拒绝覆盖并抛出 `OutputGuardError`（需用户显式授权 `--overwrite`）。
4. 所有写入均先落盘至同目录隐藏临时文件（staging file），完成非空与格式完整性校验后再通过 `O_CREAT | O_EXCL`
   占位 + `os.replace` 原子提交，彻底杜绝半截损坏文件与并发竞态覆盖（TOCTOU）。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import uuid
import zipfile
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterable, Iterator


class OutputGuardError(ValueError):
    """当目标输出路径命中源文件保护或已有输出文件防覆盖规则时抛出。"""


def sha256_file(path: Path) -> str:
    """计算文件的 SHA-256 校验和，用于排版/转换前后验证源文件零字节篡改。"""
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def paths_refer_to_same_file(a: Path, b: Path) -> bool:
    """识别两个路径是否指向同一物理文件（兼容符号链接、硬链接、Windows 大小写及 8.3 短路径）。"""
    ra = Path(a).resolve(strict=False)
    rb = Path(b).resolve(strict=False)
    if os.name == "nt":
        if str(ra).rstrip("\\/").lower() == str(rb).rstrip("\\/").lower():
            return True
    elif ra == rb:
        return True
    if Path(a).exists() and Path(b).exists():
        try:
            return os.path.samefile(a, b)
        except OSError:
            pass
    return False


def check_not_same_as_inputs(target: Path, inputs: Iterable[Path]) -> None:
    """严格拦截任何覆盖输入文件/模板文件或写入已有目录的行为。"""
    t_str = str(target)
    if t_str.endswith(("/", "\\")) or (target.exists() and target.is_dir()):
        raise OutputGuardError(f"输出路径指向了目录而非文件: '{target}'")
    for inp in inputs:
        if inp is None:
            continue
        if paths_refer_to_same_file(target, Path(inp)):
            raise OutputGuardError(
                f"源文件保护触发：禁止覆盖输入/模板文件（目标 '{target}' 与源 '{inp}' 为同一文件）。"
            )


def check_dir_not_same_as_inputs(target_dir: Path, inputs: Iterable[Path]) -> Path:
    """校验输出目录路径：允许指向已存在的目录或待新建目录，但严禁指向普通文件或任何输入源路径。"""
    resolved_dir = Path(target_dir).resolve(strict=False)
    if resolved_dir.exists() and not resolved_dir.is_dir():
        raise OutputGuardError(f"输出目录路径已被普通文件占用，拒绝覆盖: '{resolved_dir}'")
    for inp in inputs:
        if inp is None:
            continue
        if paths_refer_to_same_file(resolved_dir, Path(inp)):
            raise OutputGuardError(
                f"源文件保护触发：输出目录不能与输入文件相同（'{resolved_dir}' 与 '{inp}'）。"
            )
    return resolved_dir


def allocate_output_path(
    inputs: Iterable[Path],
    explicit_output: str | Path | None,
    *,
    default_dir: Path | None = None,
    default_stem: str | None = None,
    suffix: str = "out",
    ext: str = ".pdf",
    overwrite: bool = False,
    allowed_exts: Iterable[str] | None = None,
) -> tuple[Path, bool]:
    """分配并校验安全输出路径，返回 `(target_path, is_explicit)`。"""
    resolved_inputs = [Path(p).resolve(strict=False) for p in inputs if p is not None]
    norm_allowed: tuple[str, ...] | None = None
    if allowed_exts is not None:
        norm_allowed = tuple(
            e.lower() if e.startswith(".") else f".{e.lower()}"
            for e in allowed_exts
        )
    if explicit_output:
        raw_str = str(explicit_output)
        if raw_str.endswith(("/", "\\")):
            raise OutputGuardError(f"输出路径不能以目录分隔符结尾: '{raw_str}'")
        out = Path(explicit_output).resolve(strict=False)
        check_not_same_as_inputs(out, resolved_inputs)
        if norm_allowed and out.suffix.lower() not in norm_allowed:
            raise OutputGuardError(
                f"输出路径扩展名不匹配: '{out}'（实际扩展名 '{out.suffix}'，要求为 {norm_allowed}），已拦截以防误覆盖配置文件或异构原件。"
            )
        if out.exists() and not overwrite:
            raise OutputGuardError(
                f"目标输出文件已存在: '{out}'。为防止误覆盖历史成果，请改用新文件名、省略输出路径以自动递增 _v2，或在用户明确授权时传 --overwrite。"
            )
        out.parent.mkdir(parents=True, exist_ok=True)
        return out, True

    base_dir = (
        Path(default_dir).resolve(strict=False)
        if default_dir is not None
        else (resolved_inputs[0].parent if resolved_inputs else None)
    )
    stem = (
        default_stem
        if default_stem is not None
        else (resolved_inputs[0].stem if resolved_inputs else None)
    )
    if base_dir is None or not stem:
        raise OutputGuardError("无可用输入文件名推断默认输出路径，请显式指定输出路径。")

    base_dir.mkdir(parents=True, exist_ok=True)
    base_prefix = f"{stem}_{suffix}" if suffix else stem
    for n in range(1, 10000):
        name = f"{base_prefix}{ext}" if n == 1 else f"{base_prefix}_v{n}{ext}"
        cand = base_dir / name
        if any(paths_refer_to_same_file(cand, inp) for inp in resolved_inputs):
            continue
        if not cand.exists():
            return cand, False
    raise OutputGuardError(f"在目录 '{base_dir}' 中无法为 '{base_prefix}{ext}' 分配唯一递增文件名（1..9999 已耗尽）。")


def _validate_pdf_stdlib_fallback(tmp_path: Path) -> None:
    """当运行环境中既未安装 pymupdf 也未安装 pypdf 时（例如仅安装了 typst 的最小环境），
    使用纯 Python 标准库对生成的 PDF 进行结构级兜底校验，彻底解决 Typst 编译后缺失 PDF 校验依赖崩溃的问题。
    """
    size = tmp_path.stat().st_size
    if size < 128:
        raise RuntimeError(f"生成的 PDF 文件异常过小 ({size} bytes): '{tmp_path}'")
    data = tmp_path.read_bytes()
    if b"%PDF-" not in data[:1024]:
        raise RuntimeError("生成的 PDF 缺少合法的 %PDF- 文件头。")
    if b"%%EOF" not in data[-2048:]:
        raise RuntimeError("生成的 PDF 缺少合法的 %%EOF 文件尾，可能写入不完整。")
    # 检查对象流或非压缩字典中是否包含页面树节点
    has_page = bool(re.search(rb"/Type\s*/Page\b|/Type\s*/Pages\b|/ObjStm\b", data))
    if not has_page:
        raise RuntimeError("生成的 PDF 未检测到任何 /Page 或 /Pages 结构。")


def validate_staged_artifact(tmp_path: Path, kind: str) -> None:
    """在将临时文件原子替换为正式输出前，验证临时文件非空且格式合法。"""
    if not tmp_path.is_file() or tmp_path.stat().st_size == 0:
        raise RuntimeError(f"临时输出文件不存在或为空文件 (0 字节): '{tmp_path}'")

    if kind == "pdf":
        with open(tmp_path, "rb") as fh:
            hdr = fh.read(1024)
        if b"%PDF-" not in hdr:
            raise RuntimeError("生成的临时文件缺少合法 %PDF- 头部。")
        # 三级渐进校验：优先 PyMuPDF -> 其次 pypdf -> 最后纯标准库结构校验（绝不因缺少可选依赖崩溃）
        try:
            import pymupdf

            doc = pymupdf.open(tmp_path)
            try:
                if not doc.needs_pass and doc.page_count <= 0:
                    raise RuntimeError("生成的 PDF 页数为 0。")
            finally:
                doc.close()
        except ImportError:
            try:
                from pypdf import PdfReader

                reader = PdfReader(tmp_path)
                if not reader.is_encrypted and len(reader.pages) <= 0:
                    raise RuntimeError("生成的 PDF 页数为 0。")
            except ImportError:
                _validate_pdf_stdlib_fallback(tmp_path)

    elif kind == "docx":
        if not zipfile.is_zipfile(tmp_path):
            raise RuntimeError("生成的 DOCX 不是合法的 ZIP/OOXML 归档包。")
        with zipfile.ZipFile(tmp_path, "r") as zf:
            names = set(zf.namelist())
            if "[Content_Types].xml" not in names or "_rels/.rels" not in names:
                raise RuntimeError("生成的 DOCX 缺少核心 OOXML 清单 ([Content_Types].xml 或 _rels/.rels)。")

    elif kind == "json":
        json.loads(tmp_path.read_text(encoding="utf-8"))

    elif kind == "text":
        tmp_path.read_text(encoding="utf-8")

    elif kind == "png":
        with open(tmp_path, "rb") as fh:
            sig = fh.read(8)
        if sig != b"\x89PNG\r\n\x1a\n":
            raise RuntimeError("生成的 PNG 预览图像缺少合法的 PNG 文件头签名。")


@contextmanager
def staged_output_file(
    inputs: Iterable[Path],
    explicit_output: str | Path | None,
    *,
    default_dir: Path | None = None,
    default_stem: str | None = None,
    suffix: str = "out",
    ext: str = ".pdf",
    overwrite: bool = False,
    validate_kind: str = "pdf",
    allowed_exts: Iterable[str] | None = None,
) -> Iterator[dict[str, Any]]:
    """原子输出文件上下文管理器。

    调用方将内容写入 `ctx['tmp_path']`，正常退出代码块时自动执行完整性校验，
    并以无竞态方式提交至 `ctx['final_path']`；若中途抛出任何异常，自动清理临时文件，保证目标目录零脏文件残留。
    """
    resolved_inputs = [Path(p).resolve(strict=False) for p in inputs if p is not None]
    final_path, is_explicit = allocate_output_path(
        resolved_inputs,
        explicit_output,
        default_dir=default_dir,
        default_stem=default_stem,
        suffix=suffix,
        ext=ext,
        overwrite=overwrite,
        allowed_exts=allowed_exts,
    )
    tmp_name = f".{final_path.stem}.staging.{os.getpid()}.{uuid.uuid4().hex[:8]}{ext}"
    tmp_path = final_path.parent / tmp_name
    ctx: dict[str, Any] = {
        "tmp_path": tmp_path,
        "final_path": final_path,
        "is_explicit": is_explicit,
    }
    try:
        yield ctx
        validate_staged_artifact(tmp_path, validate_kind)
        check_not_same_as_inputs(final_path, resolved_inputs)

        if overwrite and is_explicit:
            os.replace(tmp_path, final_path)
            ctx["final_path"] = final_path
        else:
            committed = False
            candidate = final_path
            base_stem = (
                default_stem
                if default_stem is not None
                else (resolved_inputs[0].stem if resolved_inputs else final_path.stem)
            )
            base_prefix = f"{base_stem}_{suffix}" if suffix else base_stem
            for attempt in range(1, 10000):
                check_not_same_as_inputs(candidate, resolved_inputs)
                try:
                    # 原子抢占目标文件名，防止多进程并行时发生 TOCTOU 覆盖
                    fd = os.open(str(candidate), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                    os.close(fd)
                    try:
                        os.replace(tmp_path, candidate)
                        ctx["final_path"] = candidate
                        committed = True
                        break
                    except Exception:
                        try:
                            os.unlink(candidate)
                        except OSError:
                            pass
                        raise
                except FileExistsError:
                    if is_explicit:
                        raise OutputGuardError(
                            f"目标输出文件在提交前被并发创建且未启用 --overwrite: '{candidate}'"
                        )
                    next_idx = attempt + 1
                    candidate = final_path.parent / f"{base_prefix}_v{next_idx}{ext}"
            if not committed:
                raise OutputGuardError("无法原子提交自动递增输出文件。")
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
