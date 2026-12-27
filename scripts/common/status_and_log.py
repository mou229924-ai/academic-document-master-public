#!/usr/bin/env python3
"""统一状态枚举、退出码映射、UTF-8 控制台初始化及结构化日志工具。

所有子模块（Word、PDF、Typst、跨格式转换、五层质量检查与自动修复闭环）
均通过本模块统一最终状态与返回码，确保任一必要检查失败时绝不误报完全成功。
"""

from __future__ import annotations

import datetime as _dt
import json
import sys
from typing import Any, Iterable

# 统一四级最终交付状态及严重度权重（数值越大优先级越高）
STATUS_PASS = "PASS"
STATUS_WARN = "WARN"
STATUS_NEEDS_REVIEW = "NEEDS_REVIEW"
STATUS_FAIL = "FAIL"

STATUS_SEVERITY: dict[str, int] = {
    STATUS_PASS: 0,
    STATUS_WARN: 1,
    STATUS_NEEDS_REVIEW: 2,
    STATUS_FAIL: 3,
}

# 统一命令行退出码规范
EXIT_OK = 0             # PASS 或 WARN（在非 strict 模式下）
EXIT_CHECK_FAILED = 1   # FAIL 或未豁免的 NEEDS_REVIEW
EXIT_USAGE_OR_GUARD = 2 # 参数非法、输入文件缺失或触发源文件/输出文件防覆盖保护
EXIT_ENGINE_ERROR = 3   # 外部引擎错误（如 Word COM 域更新断链、PDF 密码错误等）


def ensure_utf8_stdio() -> None:
    """在 Windows PowerShell 5.1 / CMD / Git Bash 下强制启用 UTF-8 标准流编码，防止中文路径或报告乱码。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def normalize_status(raw_status: str | None) -> str:
    """将历史子模块的旧状态码规范化为统一的 PASS / WARN / NEEDS_REVIEW / FAIL 四级状态。"""
    if not raw_status:
        return STATUS_FAIL
    up = raw_status.strip().upper()
    if up in ("PASS", "OK", "SUCCESS"):
        return STATUS_PASS
    if up in ("WARN", "WARNING", "PASS_WITH_WARNINGS", "PARTIAL", "WARN_LINGERING_COM"):
        return STATUS_WARN
    if up in ("NEEDS_REVIEW", "REVIEW", "NEEDS_MANUAL_EDIT", "NEEDS_REFORMAT_ROUTE_E", "SKIPPED", "UNVERIFIED"):
        return STATUS_NEEDS_REVIEW
    return STATUS_FAIL


def aggregate_statuses(statuses: Iterable[str]) -> str:
    """按最高严重度聚合多项检查状态：FAIL > NEEDS_REVIEW > WARN > PASS。

    保证任一必要检查层返回 FAIL 或 NEEDS_REVIEW 时，整体状态绝不会被报告为 PASS。
    """
    worst = STATUS_PASS
    worst_rank = STATUS_SEVERITY[STATUS_PASS]
    for st in statuses:
        norm = normalize_status(st)
        rank = STATUS_SEVERITY.get(norm, STATUS_SEVERITY[STATUS_FAIL])
        if rank > worst_rank:
            worst = norm
            worst_rank = rank
    return worst


def status_to_exit_code(
    status: str,
    *,
    strict_warn: bool = False,
    allow_review: bool = False,
) -> int:
    """将统一状态转换为进程退出码。"""
    norm = normalize_status(status)
    if norm == STATUS_PASS:
        return EXIT_OK
    if norm == STATUS_WARN:
        return EXIT_CHECK_FAILED if strict_warn else EXIT_OK
    if norm == STATUS_NEEDS_REVIEW:
        return EXIT_OK if allow_review else EXIT_CHECK_FAILED
    return EXIT_CHECK_FAILED


def make_log_entry(level: str, stage: str, message: str, **extra: Any) -> dict[str, Any]:
    """构建带 ISO-8601 时间戳的标准日志条目，便于多轮自动修复追踪审计。"""
    entry: dict[str, Any] = {
        "timestamp": _dt.datetime.now(_dt.timezone.utc).astimezone().isoformat(timespec="seconds"),
        "level": level.upper(),
        "stage": stage,
        "message": message,
    }
    if extra:
        entry.update(extra)
    return entry


def emit_json(payload: dict[str, Any], *, to_stderr: bool = False, indent: int | None = 2) -> None:
    """以 UTF-8 JSON 格式输出统一结构化结果。"""
    ensure_utf8_stdio()
    target = sys.stderr if to_stderr else sys.stdout
    print(json.dumps(payload, ensure_ascii=False, indent=indent), file=target)
