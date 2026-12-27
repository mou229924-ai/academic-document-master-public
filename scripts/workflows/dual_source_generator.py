#!/usr/bin/env python3
"""Word 与 PDF 双格式同源生成引擎（Dual-Format Single-Source Generator）。

核心设计目标（解决双格式独立生成导致公式、数值、章节不一致的痛点）：
1. 支持从单一结构化学术文档规范（`--spec <spec.json>`）同源编译生成：
   - 含真正 Word 原生 OMML 数学公式（`<m:oMath>`，支持分式、上下标、根式、积分/求和算子、希腊字母及右对齐公式编号）、
     标准学术三线表、中英双字体、图片题注、页眉页码与悬挂缩进参考文献的 `.docx` 文档；
   - 含完全一致章节、正文、数据表格、公式编号与参考文献的 Typst 出版级 `.typ` + `.pdf` 文档（或可选调用本机 Word 原生引擎从该 `.docx` 直接导出 `.pdf`）。
2. 支持从单一已验证的可编辑 Word 母版（`--from-docx <master.docx>`）规范排版后调用本机 Word 原生引擎导出 `.pdf`。
3. 所有输出文件均通过 `common.file_guard` 原子写入，保护输入规范与母版文件零修改。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
COMMON_DIR = SCRIPT_DIR.parent / "common"
WORD_DIR = SCRIPT_DIR.parent / "word"
PDF_DIR = SCRIPT_DIR.parent / "pdf"
for _d in (SCRIPT_DIR, COMMON_DIR, WORD_DIR, PDF_DIR):
    if str(_d) not in sys.path:
        sys.path.insert(0, str(_d))

from file_guard import OutputGuardError, allocate_output_path, staged_output_file
from format_docx import (
    PPR_ORDER,
    RPR_ORDER,
    format_docx_document,
    format_three_line_table,
    insert_in_schema_order,
    set_first_line_chars,
    set_hanging_chars,
    set_ooxml_toggle,
    set_rpr_fonts,
    set_rpr_size_pt,
)
from status_and_log import (
    EXIT_CHECK_FAILED,
    EXIT_OK,
    EXIT_USAGE_OR_GUARD,
    STATUS_FAIL,
    STATUS_NEEDS_REVIEW,
    STATUS_PASS,
    aggregate_statuses,
    emit_json,
    ensure_utf8_stdio,
    status_to_exit_code,
)

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

GREEK_MAP: dict[str, str] = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "kappa": "κ", "lambda": "λ",
    "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ",
    "upsilon": "υ", "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Delta": "Δ", "Gamma": "Γ", "Theta": "Θ", "Lambda": "Λ", "Pi": "Π", "Sigma": "Σ",
    "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "times": "×", "cdot": "·", "dot": "·", "pm": "±", "approx": "≈", "neq": "≠",
    "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "infty": "∞", "partial": "∂", "nabla": "∇",
}


# ---------------------------------------------------------------------------
# 原生 Word OMML (<m:oMath>) 数学公式构建器
# ---------------------------------------------------------------------------

def _m_el(local: str) -> Any:
    from docx.oxml import OxmlElement

    return OxmlElement(f"m:{local}")


def _append_omml_run(parent: Any, text: str, *, upright: bool = False) -> None:
    """向 OMML 容器追加 `<m:r><m:t>...</m:t></m:r>` 数学文本节点（支持正体下标/单位属性 `m:nor`）。"""
    from docx.oxml.ns import qn

    if not text:
        return
    r = _m_el("r")
    if upright:
        rpr = _m_el("rPr")
        nor = _m_el("nor")
        rpr.append(nor)
        r.append(rpr)
    t = _m_el("t")
    t.text = text
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    parent.append(r)


def _replace_greek_tokens(s: str) -> str:
    """将公式字符串中的希腊字母与运算符名称替换为标准 Unicode 数学符号。"""
    def _sub(m: re.Match[str]) -> str:
        word = m.group(1)
        return GREEK_MAP.get(word, m.group(0))

    return re.sub(r"\\?([A-Za-z]+)", _sub, s)


class MathParseError(ValueError):
    """当数学公式字符串存在未闭合括号、歧义上下标或无法可靠解析的语法时抛出。"""


_MATH_TOKEN_SPEC = re.compile(
    r"""
    (?P<WS>\s+)
    |(?P<STRING>"[^"]*")
    |(?P<UNCLOSED_QUOTE>")
    |(?P<NUMBER>\d+(?:\.\d+)?)
    |(?P<REL>!=|<=|>=|==|=|<|>|≈|≠|≤|≥)
    |(?P<OP>\+-|±|\+|-|−|\*|/|·|×|\^|_|,)
    |(?P<LPAREN>\()
    |(?P<RPAREN>\))
    |(?P<LBRACE>\{)
    |(?P<RBRACE>\})
    |(?P<LBRACK>\[)
    |(?P<RBRACK>\])
    |(?P<IDENT>\\?[A-Za-z\u0370-\u03ff\u1f00-\u1fff\u2200-\u22ff]+)
    |(?P<UNKNOWN>.)
    """,
    re.VERBOSE,
)

_WORD_REL_MAP: dict[str, str] = {
    "approx": "≈",
    "neq": "≠",
    "leq": "≤",
    "le": "≤",
    "geq": "≥",
    "ge": "≥",
}
_WORD_OP_MAP: dict[str, str] = {
    "pm": "±",
    "cdot": "·",
    "dot": "·",
    "times": "×",
}
_MATH_FUNCS: set[str] = {
    "sin", "cos", "tan", "cot", "sec", "csc",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "ln", "log", "exp", "lim", "max", "min",
}
_NARY_MAP: dict[str, str] = {
    "sum": "∑", "∑": "∑",
    "int": "∫", "integral": "∫", "∫": "∫",
}


class _MathTok:
    __slots__ = ("kind", "value", "start", "end")

    def __init__(self, kind: str, value: str, start: int, end: int) -> None:
        self.kind = kind
        self.value = value
        self.start = start
        self.end = end


def _tokenize_math_expr(expr: str) -> list[_MathTok]:
    tokens: list[_MathTok] = []
    for m in _MATH_TOKEN_SPEC.finditer(expr):
        kind = m.lastgroup or "UNKNOWN"
        val = m.group()
        s_i, e_i = m.start(), m.end()
        if kind == "WS":
            continue
        if kind == "UNCLOSED_QUOTE":
            raise MathParseError(f"数学公式存在未闭合的双引号: {expr!r}")
        if kind == "UNKNOWN":
            raise MathParseError(f"数学公式包含无法可靠解析的字符 {val!r}: {expr!r}")
        if kind == "STRING":
            tokens.append(_MathTok("STRING", val[1:-1], s_i, e_i))
            continue
        if kind == "OP":
            norm_op = "-" if val == "−" else ("±" if val == "+-" else val)
            tokens.append(_MathTok("OP", norm_op, s_i, e_i))
            continue
        if kind == "IDENT":
            clean = val.lstrip("\\")
            if clean in ("quad", "qquad", "thin", "med", "thick", "space"):
                continue
            if clean in _WORD_REL_MAP:
                tokens.append(_MathTok("REL", _WORD_REL_MAP[clean], s_i, e_i))
                continue
            if clean in _WORD_OP_MAP:
                tokens.append(_MathTok("OP", _WORD_OP_MAP[clean], s_i, e_i))
                continue
            if val in ("≈", "≠", "≤", "≥"):
                tokens.append(_MathTok("REL", val, s_i, e_i))
                continue
            if val in ("±", "·", "×"):
                tokens.append(_MathTok("OP", val, s_i, e_i))
                continue
        tokens.append(_MathTok(kind, val, s_i, e_i))
    tokens.append(_MathTok("EOF", "", len(expr), len(expr)))
    return tokens


class _RecursiveMathParser:
    """统一数学表达式递归下降语法分析器（同时服务 Word OMML 与 Typst 编译）。

    运算符优先级（由低到高，严格对齐 Typst 与标准数学排版规则）：
    1. 逗号序列 `,`
    2. 关系运算 `=`, `!=`, `≈`, `≤`, `≥`, `<`, `>`
    3. 加减运算 `+`, `-`, `±`（左结合：`x^2+1` 解析为 `(x^2) + 1`，绝不把 `+1` 吞入上标）
    4. 乘法与隐式并置 `A B`, `A * B`, `A · B`, `A × B`（`1/2 x` 解析为 `(1/2) * x`，绝不把 `x` 吞入分母）
    5. 紧绑定分式 `/`（左结合：`x/2/3` 解析为 `((x/2)/3)`）
    6. 一元正负号 `+x`, `-x`
    7. 上下标后缀 `_`, `^`（未加括号时仅绑定单个原子词元；连续未加括号的 `x^2^3` 报错拦截）
    8. 括号分组 `(...)`/`[...]`/`{...}`、根式 `sqrt(...)`、积分求和 `int`/`sum`、初等函数及原子符号。
    """

    def __init__(self, expr: str) -> None:
        self.expr = expr
        self.tokens = _tokenize_math_expr(expr)
        self.pos = 0

    def peek(self, offset: int = 0) -> _MathTok:
        idx = min(self.pos + offset, len(self.tokens) - 1)
        return self.tokens[idx]

    def consume(self) -> _MathTok:
        tok = self.tokens[self.pos]
        if self.pos < len(self.tokens) - 1:
            self.pos += 1
        return tok

    def expect(self, kind: str, msg: str) -> _MathTok:
        tok = self.peek()
        if tok.kind != kind:
            raise MathParseError(f"{msg}（实际遇到 {tok.value or tok.kind!r}，表达式: {self.expr!r}）")
        return self.consume()

    def parse(self) -> dict[str, Any]:
        if self.peek().kind == "EOF":
            return {"type": "text", "val": ""}
        node = self.parse_comma_seq()
        if self.peek().kind != "EOF":
            raise MathParseError(f"公式存在多余或未配对的尾部语法片段 {self.peek().value!r}: {self.expr!r}")
        return node

    def parse_comma_seq(self) -> dict[str, Any]:
        items = [self.parse_relation()]
        while self.peek().kind == "OP" and self.peek().value == ",":
            self.consume()
            items.append({"type": "op", "val": ", "})
            items.append(self.parse_relation())
        return items[0] if len(items) == 1 else {"type": "seq", "items": items}

    def parse_relation(self) -> dict[str, Any]:
        left = self.parse_add_sub()
        while self.peek().kind == "REL":
            op = self.consume().value
            right = self.parse_add_sub()
            left = {"type": "rel", "op": op, "left": left, "right": right}
        return left

    def parse_add_sub(self) -> dict[str, Any]:
        left = self.parse_mul()
        while self.peek().kind == "OP" and self.peek().value in ("+", "-", "±"):
            op = self.consume().value
            right = self.parse_mul()
            left = {"type": "binop", "op": op, "left": left, "right": right}
        return left

    def _can_start_implicit_factor(self) -> bool:
        return self.peek().kind in ("NUMBER", "IDENT", "STRING", "LPAREN", "LBRACK", "LBRACE")

    def parse_mul(self) -> dict[str, Any]:
        factors: list[dict[str, Any]] = [self.parse_slash()]
        while True:
            tk = self.peek()
            if tk.kind == "OP" and tk.value in ("*", "·", "×"):
                op_v = self.consume().value
                disp = "·" if op_v == "*" else op_v
                factors.append({"type": "op", "val": f" {disp} ", "mul_sep": disp})
                factors.append(self.parse_slash())
            elif self._can_start_implicit_factor():
                factors.append(self.parse_slash())
            else:
                break
        return factors[0] if len(factors) == 1 else {"type": "mul", "factors": factors}

    @staticmethod
    def _unwrap_paren_delim(node: dict[str, Any]) -> dict[str, Any]:
        if node.get("type") == "delim" and node.get("open") == "(" and node.get("close") == ")":
            body = node.get("body")
            if isinstance(body, dict):
                return body
        return node

    def parse_slash(self) -> dict[str, Any]:
        node = self.parse_unary()
        while self.peek().kind == "OP" and self.peek().value == "/":
            self.consume()
            rhs = self.parse_unary()
            node = {
                "type": "frac",
                "num": self._unwrap_paren_delim(node),
                "den": self._unwrap_paren_delim(rhs),
            }
        return node

    def parse_unary(self) -> dict[str, Any]:
        if self.peek().kind == "OP" and self.peek().value in ("+", "-"):
            op = self.consume().value
            arg = self.parse_unary()
            return {"type": "unary", "op": op, "arg": arg}
        return self.parse_postfix()

    def parse_script_arg(self, *, is_subscript: bool) -> dict[str, Any]:
        tk = self.peek()
        if tk.kind == "LPAREN":
            self.consume()
            inner = self.parse_comma_seq()
            self.expect("RPAREN", "上下标括号 () 未闭合")
            return inner
        if tk.kind == "LBRACE":
            self.consume()
            inner = self.parse_comma_seq()
            self.expect("RBRACE", "上下标花括号 {} 未闭合")
            return inner
        if tk.kind == "STRING":
            s_val = self.consume().value
            return {"type": "text", "val": s_val, "upright": len(s_val) > 1}
        if tk.kind in ("IDENT", "NUMBER"):
            t0 = self.consume()
            parts = [_replace_greek_tokens(t0.value)]
            # 兼容无空格紧凑复合下标，如 C_p,m 或 C_V,m
            while (
                is_subscript
                and self.peek().kind == "OP"
                and self.peek().value == ","
                and self.peek().start == t0.end
                and self.peek(1).kind in ("IDENT", "NUMBER")
                and self.peek(1).start == self.peek().end
            ):
                self.consume()
                nxt = self.consume()
                parts.append("," + _replace_greek_tokens(nxt.value))
                t0 = nxt
            combined = "".join(parts)
            if self.peek().kind == "OP" and self.peek().value in ("^", "_"):
                # 例如 x^2^3 属于未加括号的歧义双层上下标
                pass
            return {
                "type": "text",
                "val": combined,
                "upright": (len(combined) > 1 and not combined.replace(".", "").isdigit()),
            }
        raise MathParseError(
            f"上下标符号后必须紧跟单个标识符/数字或括号分组（遇到 {tk.value or tk.kind!r}，表达式: {self.expr!r}）"
        )

    def parse_postfix(self) -> dict[str, Any]:
        tk = self.peek()
        if tk.kind == "IDENT" and tk.value.lstrip("\\") in _NARY_MAP:
            raw_name = self.consume().value.lstrip("\\")
            chr_sym = _NARY_MAP[raw_name]
            sub_n: dict[str, Any] | str = ""
            sup_n: dict[str, Any] | str = ""
            for _ in range(2):
                if self.peek().kind == "OP" and self.peek().value == "_" and sub_n == "":
                    self.consume()
                    sub_n = self.parse_script_arg(is_subscript=True)
                elif self.peek().kind == "OP" and self.peek().value == "^" and sup_n == "":
                    self.consume()
                    sup_n = self.parse_script_arg(is_subscript=False)
                else:
                    break
            body = self.parse_slash()
            return {"type": "nary", "chr": chr_sym, "sub": sub_n, "sup": sup_n, "body": body}

        base = self.parse_primary()
        sub_node: dict[str, Any] | None = None
        sup_node: dict[str, Any] | None = None
        while self.peek().kind == "OP" and self.peek().value in ("_", "^"):
            op_v = self.consume().value
            if op_v == "_":
                if sub_node is not None:
                    raise MathParseError(f"连续多重下标未加括号分组消除歧义: {self.expr!r}")
                sub_node = self.parse_script_arg(is_subscript=True)
            else:
                if sup_node is not None:
                    raise MathParseError(f"连续多重上标未加括号分组消除歧义: {self.expr!r}")
                sup_node = self.parse_script_arg(is_subscript=False)

        if sub_node is not None and sup_node is not None:
            return {"type": "subsup", "base": base, "sub": sub_node, "sup": sup_node}
        if sub_node is not None:
            return {"type": "sub", "base": base, "sub": sub_node}
        if sup_node is not None:
            return {"type": "sup", "base": base, "sup": sup_node}
        return base

    def parse_primary(self) -> dict[str, Any]:
        tk = self.peek()
        if tk.kind == "LPAREN":
            self.consume()
            inner = self.parse_comma_seq()
            self.expect("RPAREN", "圆括号 () 未闭合")
            return {"type": "delim", "open": "(", "close": ")", "body": inner}
        if tk.kind == "LBRACK":
            self.consume()
            inner = self.parse_comma_seq()
            self.expect("RBRACK", "方括号 [] 未闭合")
            return {"type": "delim", "open": "[", "close": "]", "body": inner}
        if tk.kind == "LBRACE":
            self.consume()
            inner = self.parse_comma_seq()
            self.expect("RBRACE", "花括号 {} 未闭合")
            return inner
        if tk.kind == "STRING":
            s_val = self.consume().value
            return {"type": "text", "val": s_val, "upright": True}
        if tk.kind == "NUMBER":
            return {"type": "text", "val": self.consume().value}
        if tk.kind == "IDENT":
            raw = self.consume().value
            clean = raw.lstrip("\\")
            if clean == "sqrt" and self.peek().kind in ("LPAREN", "LBRACE"):
                open_k = self.consume().kind
                close_k = "RPAREN" if open_k == "LPAREN" else "RBRACE"
                arg = self.parse_comma_seq()
                self.expect(close_k, "sqrt(...) 参数括号未闭合")
                return {"type": "sqrt", "arg": arg}
            if clean in _MATH_FUNCS and self.peek().kind == "LPAREN":
                self.consume()
                arg = self.parse_comma_seq()
                self.expect("RPAREN", f"函数 {clean}(...) 括号未闭合")
                return {"type": "func", "name": clean, "arg": arg}
            mapped = GREEK_MAP.get(clean, clean)
            return {"type": "text", "val": mapped}
        raise MathParseError(f"数学公式语法错误：期望变量、常数或括号，但遇到 {tk.value or tk.kind!r} ({self.expr!r})")


def parse_math_expr_to_ast(expr: str) -> dict[str, Any]:
    """将紧凑数学公式字符串解析为统一 AST，供 Word OMML 与 Typst 双引擎同源渲染及一致性核验。"""
    return _RecursiveMathParser(expr.strip()).parse()


def _format_typst_script_atom(node: Any) -> str:
    """格式化 Typst 上下标子项：单字符直接输出，多字符正体文本加双引号，复合表达式加圆括号。"""
    if isinstance(node, str):
        s = node.strip().strip('"')
        if not s:
            return ""
        if re.fullmatch(r"[A-Za-z0-9\u0370-\u03ff]", s):
            return s
        if re.fullmatch(r"[A-Za-z0-9,._-]+", s):
            return f'"{s}"'
        return f"({ast_to_typst(parse_math_expr_to_ast(s))})"
    if isinstance(node, dict) and node.get("type") == "text":
        v = str(node.get("val", "")).strip()
        if not v:
            return ""
        if re.fullmatch(r"[A-Za-z0-9\u0370-\u03ff]", v) and not node.get("upright"):
            return v
        if v.isdigit():
            return v
        return f'"{v}"'
    rendered = ast_to_typst(node)
    return f"({rendered})"


def ast_to_typst(node: Any) -> str:
    """从统一数学 AST 生成无歧义 Typst 数学源码，确保与 Word OMML 来自同一棵语法树。"""
    if node is None:
        return ""
    if isinstance(node, (int, float)):
        return str(node)
    if isinstance(node, str):
        s = node.strip()
        return ast_to_typst(parse_math_expr_to_ast(s)) if s else ""
    if isinstance(node, list):
        return " ".join(ast_to_typst(x) for x in node if x is not None)
    if not isinstance(node, dict):
        return str(node)

    ntype = node.get("type", "text")
    if ntype == "text":
        val = _replace_greek_tokens(str(node.get("val", "")))
        if not val:
            return ""
        if node.get("upright") and len(val) > 1 and not val.replace(".", "").isdigit() and val not in _MATH_FUNCS:
            return f'"{val}"'
        return val
    if ntype == "op":
        raw_v = str(node.get("mul_sep") or node.get("val", "")).strip()
        return {"·": "dot.c", "×": "times", ",": ","}.get(raw_v, raw_v)
    if ntype in ("mul", "seq"):
        items = node.get("factors") or node.get("items") or []
        parts: list[str] = []
        for it in items:
            s_it = ast_to_typst(it)
            if not s_it:
                continue
            # 若乘积因子内部是加减运算且未带括号，补充圆括号保持优先级一致
            if ntype == "mul" and isinstance(it, dict) and it.get("type") == "binop":
                s_it = f"({s_it})"
            parts.append(s_it)
        if ntype == "mul" and node.get("sep"):
            sep_s = {"·": "dot.c", "×": "times", "*": "dot.c"}.get(str(node["sep"]).strip(), str(node["sep"]).strip())
            return f" {sep_s} ".join(parts)
        return " ".join(parts)
    if ntype == "frac":
        num_s = ast_to_typst(node.get("num", ""))
        den_s = ast_to_typst(node.get("den", ""))
        return f"({num_s}) / ({den_s})"
    if ntype == "sub":
        b_node = node.get("base", "")
        b_s = ast_to_typst(b_node)
        if isinstance(b_node, dict) and b_node.get("type") in ("binop", "frac", "mul", "unary"):
            b_s = f"({b_s})"
        sub_s = _format_typst_script_atom(node.get("sub", ""))
        return f"{b_s}_{sub_s}" if sub_s else b_s
    if ntype == "sup":
        b_node = node.get("base", "")
        b_s = ast_to_typst(b_node)
        if isinstance(b_node, dict) and b_node.get("type") in ("binop", "frac", "mul", "unary"):
            b_s = f"({b_s})"
        sup_s = _format_typst_script_atom(node.get("sup", ""))
        return f"{b_s}^{sup_s}" if sup_s else b_s
    if ntype == "subsup":
        b_node = node.get("base", "")
        b_s = ast_to_typst(b_node)
        if isinstance(b_node, dict) and b_node.get("type") in ("binop", "frac", "mul", "unary"):
            b_s = f"({b_s})"
        sub_s = _format_typst_script_atom(node.get("sub", ""))
        sup_s = _format_typst_script_atom(node.get("sup", ""))
        return f"{b_s}_{sub_s}^{sup_s}"
    if ntype == "sqrt":
        return f"sqrt({ast_to_typst(node.get('arg', ''))})"
    if ntype == "func":
        return f"{node.get('name', '')}({ast_to_typst(node.get('arg', ''))})"
    if ntype == "nary":
        ch = str(node.get("chr", "∫"))
        kw = "sum" if ch == "∑" else "integral"
        sub_v = node.get("sub", "")
        sup_v = node.get("sup", "")
        lim = ""
        if sub_v != "" and sub_v is not None:
            s_sub = _format_typst_script_atom(sub_v)
            if s_sub:
                lim += f"_{s_sub}"
        if sup_v != "" and sup_v is not None:
            s_sup = _format_typst_script_atom(sup_v)
            if s_sup:
                lim += f"^{s_sup}"
        return f"{kw}{lim} {ast_to_typst(node.get('body', ''))}".strip()
    if ntype == "delim":
        op_c = str(node.get("open", "("))
        cl_c = str(node.get("close", ")"))
        return f"{op_c}{ast_to_typst(node.get('body', ''))}{cl_c}"
    if ntype == "unary":
        op_v = str(node.get("op", "-"))
        arg_n = node.get("arg", "")
        arg_s = ast_to_typst(arg_n)
        if isinstance(arg_n, dict) and arg_n.get("type") == "binop":
            arg_s = f"({arg_s})"
        return f"{op_v}{arg_s}"
    if ntype == "binop":
        op_v = {"±": "plus.minus"}.get(str(node.get("op", "+")), str(node.get("op", "+")))
        l_s = ast_to_typst(node.get("left", ""))
        r_n = node.get("right", "")
        r_s = ast_to_typst(r_n)
        if str(node.get("op")) == "-" and isinstance(r_n, dict) and r_n.get("type") == "binop":
            r_s = f"({r_s})"
        return f"{l_s} {op_v} {r_s}"
    if ntype == "rel":
        op_v = {"≠": "!=", "≤": "<=", "≥": ">=", "≈": "approx"}.get(str(node.get("op", "=")), str(node.get("op", "=")))
        return f"{ast_to_typst(node.get('left', ''))} {op_v} {ast_to_typst(node.get('right', ''))}"
    return _replace_greek_tokens(str(node.get("val", "")))


def canonicalize_math_ast(node: Any) -> Any:
    """将任意 AST 字典或公式字符串规约为代数结构等价元组，用于拦截双端公式定义冲突（如 3/2 vs 2/3）。"""
    if node is None or node == "":
        return ("empty",)
    if isinstance(node, (int, float)):
        return ("text", str(node))
    if isinstance(node, str):
        s = node.strip()
        if not s:
            return ("empty",)
        # 纯文本/复合下标（如 "p,m"）直接作为原子，其余交由语法分析器规约
        unq = s.strip('"')
        if re.fullmatch(r"[A-Za-z0-9\u0370-\u03ff]+(?:,[A-Za-z0-9\u0370-\u03ff]+)*", unq):
            return ("text", _replace_greek_tokens(unq))
        return canonicalize_math_ast(parse_math_expr_to_ast(s))
    if isinstance(node, list):
        items = [canonicalize_math_ast(x) for x in node if x is not None]
        return items[0] if len(items) == 1 else ("mul", tuple(items))
    if not isinstance(node, dict):
        return ("text", str(node))

    ntype = node.get("type", "text")
    if ntype == "text":
        val = _replace_greek_tokens(str(node.get("val", "")).strip().strip('"'))
        return ("text", val) if val else ("empty",)
    if ntype == "op":
        raw_v = str(node.get("mul_sep") or node.get("val", "")).strip()
        if raw_v in ("", "*", "·"):
            return ("mul_dot",)
        return ("op", raw_v)
    if ntype in ("mul", "seq"):
        raw_items = node.get("factors") or node.get("items") or []
        flat: list[Any] = []
        for it in raw_items:
            c_it = canonicalize_math_ast(it)
            if c_it in (("empty",), ("mul_dot",)):
                continue
            if isinstance(c_it, tuple) and c_it and c_it[0] == "mul":
                flat.extend(c_it[1])
            else:
                flat.append(c_it)
        if not flat:
            return ("empty",)
        return flat[0] if len(flat) == 1 else ("mul", tuple(flat))
    if ntype == "delim":
        op_c = str(node.get("open", "("))
        cl_c = str(node.get("close", ")"))
        c_body = canonicalize_math_ast(node.get("body", ""))
        # 剥离对运算优先级无影响的冗余外层圆括号，使 `(3 / 2) k_B T` 与 `3/2 k_B T` 规约一致
        if op_c == "(" and cl_c == ")" and isinstance(c_body, tuple) and c_body[0] in (
            "frac", "text", "sub", "sup", "subsup", "sqrt", "func",
        ):
            return c_body
        return ("delim", op_c, cl_c, c_body)
    if ntype == "frac":
        return ("frac", canonicalize_math_ast(node.get("num", "")), canonicalize_math_ast(node.get("den", "")))
    if ntype == "sub":
        return ("sub", canonicalize_math_ast(node.get("base", "")), canonicalize_math_ast(node.get("sub", "")))
    if ntype == "sup":
        return ("sup", canonicalize_math_ast(node.get("base", "")), canonicalize_math_ast(node.get("sup", "")))
    if ntype == "subsup":
        return (
            "subsup",
            canonicalize_math_ast(node.get("base", "")),
            canonicalize_math_ast(node.get("sub", "")),
            canonicalize_math_ast(node.get("sup", "")),
        )
    if ntype == "sqrt":
        return ("sqrt", canonicalize_math_ast(node.get("arg", "")))
    if ntype == "func":
        return ("func", str(node.get("name", "")), canonicalize_math_ast(node.get("arg", "")))
    if ntype == "nary":
        return (
            "nary",
            str(node.get("chr", "∫")),
            canonicalize_math_ast(node.get("sub", "")),
            canonicalize_math_ast(node.get("sup", "")),
            canonicalize_math_ast(node.get("body", "")),
        )
    if ntype == "unary":
        op_v = str(node.get("op", "-"))
        c_arg = canonicalize_math_ast(node.get("arg", ""))
        return c_arg if op_v == "+" else ("unary", "-", c_arg)
    if ntype == "binop":
        return (
            "binop",
            str(node.get("op", "+")),
            canonicalize_math_ast(node.get("left", "")),
            canonicalize_math_ast(node.get("right", "")),
        )
    if ntype == "rel":
        return (
            "rel",
            str(node.get("op", "=")),
            canonicalize_math_ast(node.get("left", "")),
            canonicalize_math_ast(node.get("right", "")),
        )
    return ("text", _replace_greek_tokens(str(node.get("val", ""))))


def build_omml_node_from_ast(parent: Any, node: Any) -> None:
    """递归将统一数学 AST 节点编译为标准 Word 原生 OMML XML 子树。"""
    from docx.oxml.ns import qn

    if node is None:
        return
    if isinstance(node, (int, float)):
        _append_omml_run(parent, str(node))
        return
    if isinstance(node, list):
        for item in node:
            build_omml_node_from_ast(parent, item)
        return
    if isinstance(node, str):
        s = node.strip()
        if s:
            build_omml_node_from_ast(parent, parse_math_expr_to_ast(s))
        return
    if not isinstance(node, dict):
        _append_omml_run(parent, str(node))
        return

    ntype = node.get("type", "text")
    if ntype == "text":
        val = _replace_greek_tokens(str(node.get("val", "")))
        _append_omml_run(parent, val, upright=bool(node.get("upright", False)))
    elif ntype == "op":
        _append_omml_run(parent, str(node.get("val", "")))
    elif ntype in ("mul", "seq"):
        factors = node.get("factors") or node.get("items") or []
        for idx, f in enumerate(factors):
            if idx > 0 and ntype == "mul" and node.get("sep"):
                _append_omml_run(parent, str(node["sep"]))
            build_omml_node_from_ast(parent, f)
    elif ntype == "frac":
        f_el = _m_el("f")
        num_el = _m_el("num")
        den_el = _m_el("den")
        build_omml_node_from_ast(num_el, node.get("num", ""))
        build_omml_node_from_ast(den_el, node.get("den", ""))
        f_el.append(num_el)
        f_el.append(den_el)
        parent.append(f_el)
    elif ntype == "sub":
        ss = _m_el("sSub")
        e_el = _m_el("e")
        sub_el = _m_el("sub")
        build_omml_node_from_ast(e_el, node.get("base", ""))
        sub_v = node.get("sub", "")
        if isinstance(sub_v, str):
            clean_sub = _replace_greek_tokens(sub_v.strip('"'))
            _append_omml_run(sub_el, clean_sub, upright=(len(clean_sub) > 1 and not clean_sub.isdigit()))
        else:
            build_omml_node_from_ast(sub_el, sub_v)
        ss.append(e_el)
        ss.append(sub_el)
        parent.append(ss)
    elif ntype == "sup":
        sp = _m_el("sSup")
        e_el = _m_el("e")
        sup_el = _m_el("sup")
        build_omml_node_from_ast(e_el, node.get("base", ""))
        build_omml_node_from_ast(sup_el, node.get("sup", ""))
        sp.append(e_el)
        sp.append(sup_el)
        parent.append(sp)
    elif ntype == "subsup":
        ssp = _m_el("sSubSup")
        e_el = _m_el("e")
        sub_el = _m_el("sub")
        sup_el = _m_el("sup")
        build_omml_node_from_ast(e_el, node.get("base", ""))
        build_omml_node_from_ast(sub_el, node.get("sub", ""))
        build_omml_node_from_ast(sup_el, node.get("sup", ""))
        ssp.append(e_el)
        ssp.append(sub_el)
        ssp.append(sup_el)
        parent.append(ssp)
    elif ntype == "sqrt":
        rad = _m_el("rad")
        rpr = _m_el("radPr")
        dh = _m_el("degHide")
        dh.set(qn("m:val"), "1")
        rpr.append(dh)
        deg = _m_el("deg")
        e_el = _m_el("e")
        build_omml_node_from_ast(e_el, node.get("arg", ""))
        rad.append(rpr)
        rad.append(deg)
        rad.append(e_el)
        parent.append(rad)
    elif ntype == "func":
        _append_omml_run(parent, str(node.get("name", "")), upright=True)
        build_omml_node_from_ast(
            parent,
            {"type": "delim", "open": "(", "close": ")", "body": node.get("arg", "")},
        )
    elif ntype == "nary":
        nary = _m_el("nary")
        npr = _m_el("naryPr")
        chr_el = _m_el("chr")
        chr_el.set(qn("m:val"), str(node.get("chr", "∫")))
        npr.append(chr_el)
        sub_el = _m_el("sub")
        sup_el = _m_el("sup")
        e_el = _m_el("e")
        build_omml_node_from_ast(sub_el, node.get("sub", ""))
        build_omml_node_from_ast(sup_el, node.get("sup", ""))
        build_omml_node_from_ast(e_el, node.get("body", ""))
        nary.append(npr)
        nary.append(sub_el)
        nary.append(sup_el)
        nary.append(e_el)
        parent.append(nary)
    elif ntype == "delim":
        d_el = _m_el("d")
        dpr = _m_el("dPr")
        beg = _m_el("begChr")
        beg.set(qn("m:val"), str(node.get("open", "(")))
        end = _m_el("endChr")
        end.set(qn("m:val"), str(node.get("close", ")")))
        dpr.append(beg)
        dpr.append(end)
        e_el = _m_el("e")
        build_omml_node_from_ast(e_el, node.get("body", ""))
        d_el.append(dpr)
        d_el.append(e_el)
        parent.append(d_el)
    elif ntype == "unary":
        _append_omml_run(parent, str(node.get("op", "-")))
        arg_n = node.get("arg", "")
        if isinstance(arg_n, dict) and arg_n.get("type") == "binop":
            build_omml_node_from_ast(parent, {"type": "delim", "open": "(", "close": ")", "body": arg_n})
        else:
            build_omml_node_from_ast(parent, arg_n)
    elif ntype == "binop":
        build_omml_node_from_ast(parent, node.get("left", ""))
        _append_omml_run(parent, f" {node.get('op', '+')} ")
        r_n = node.get("right", "")
        if str(node.get("op")) == "-" and isinstance(r_n, dict) and r_n.get("type") == "binop":
            build_omml_node_from_ast(parent, {"type": "delim", "open": "(", "close": ")", "body": r_n})
        else:
            build_omml_node_from_ast(parent, r_n)
    elif ntype == "rel":
        build_omml_node_from_ast(parent, node.get("left", ""))
        _append_omml_run(parent, f" {node.get('op', '=')} ")
        build_omml_node_from_ast(parent, node.get("right", ""))
    else:
        _append_omml_run(parent, _replace_greek_tokens(str(node.get("val", ""))))


def _parse_string_expr_into_omml(parent: Any, expr: str) -> None:
    """使用统一递归下降数学解析器将字符串编译为原生 Word OMML 节点。"""
    if not expr or not expr.strip():
        return
    build_omml_node_from_ast(parent, parse_math_expr_to_ast(expr))


def build_display_equation_omml_element(lhs: str, rhs_node: Any) -> Any:
    """构建完整的行间公式 `<m:oMathPara><m:oMath>LHS = RHS</m:oMath></m:oMathPara>` 节点。"""
    omath_para = _m_el("oMathPara")
    omath = _m_el("oMath")
    if lhs and lhs.strip():
        build_omml_node_from_ast(omath, parse_math_expr_to_ast(lhs))
        _append_omml_run(omath, " = ")
    build_omml_node_from_ast(omath, rhs_node)
    omath_para.append(omath)
    return omath_para


def _prepare_and_validate_dual_spec(spec: dict[str, Any], base_dir: Path) -> dict[str, Any]:
    """在写入任何文件前，对输入 JSON 规范执行严格完整性与同源公式树一致性校验：
    1. 将每条公式统一编译为单一语法树 `_unified_rhs_ast` 与 `_unified_lhs_ast`；
       若同时提供了 `rhs_omml`、`rhs_typst` 或 `plain_check`，校验其规约语法树是否完全等价（拦截 `3/2` vs `2/3` 等冲突）。
    2. 校验所有表格每一行单元格数与列数严格一致，严禁静默截断多出的列。
    3. 校验所有指定插图路径真实存在且非空，严禁漏图只留图注。
    """
    if not isinstance(spec, dict):
        raise ValueError("双格式生成规范顶层必须是 JSON 对象。")
    sections = spec.get("sections")
    if not isinstance(sections, list) or not sections:
        raise ValueError("双格式生成规范缺少非空的 `sections` 列表。")

    for s_idx, sec in enumerate(sections, start=1):
        sec_label = f"第 {s_idx} 节 ({sec.get('title', '')})"

        # 1. 公式解析与双端冲突检测
        for e_idx, eq in enumerate(sec.get("equations", []) or [], start=1):
            eq_num = str(eq.get("number") or f"#{s_idx}.{e_idx}").strip()
            lhs_raw = str(eq.get("lhs", "")).strip()
            rhs_omml_raw = eq.get("rhs_omml")
            rhs_typst_raw = str(eq.get("rhs_typst") or "").strip()
            plain_raw = str(eq.get("plain_check") or "").strip()

            try:
                lhs_ast = parse_math_expr_to_ast(lhs_raw) if lhs_raw else None
            except MathParseError as exc:
                raise ValueError(f"{sec_label} 公式 {eq_num} 左侧表达式 `{lhs_raw}` 无法可靠解析: {exc}") from exc

            if rhs_omml_raw is None and not rhs_typst_raw and not plain_raw:
                raise ValueError(f"{sec_label} 公式 {eq_num} 缺少右侧表达式（需提供 rhs_typst 或 rhs_omml）。")

            parsed_typst_ast: Any = None
            if rhs_typst_raw:
                try:
                    parsed_typst_ast = parse_math_expr_to_ast(rhs_typst_raw)
                except MathParseError as exc:
                    raise ValueError(f"{sec_label} 公式 {eq_num} 表达式 `{rhs_typst_raw}` 无法可靠解析，请人工复核或补充括号: {exc}") from exc

            if rhs_omml_raw is not None and parsed_typst_ast is not None:
                c_omml = canonicalize_math_ast(rhs_omml_raw)
                c_typst = canonicalize_math_ast(parsed_typst_ast)
                if c_omml != c_typst:
                    raise ValueError(
                        f"{sec_label} 公式 {eq_num} 双端定义冲突：Word `rhs_omml` ({c_omml}) 与 Typst `rhs_typst` (`{rhs_typst_raw}` -> {c_typst}) 不一致！"
                    )

            unified_rhs = parsed_typst_ast if parsed_typst_ast is not None else rhs_omml_raw
            if unified_rhs is None and plain_raw:
                rhs_part = plain_raw.split("=", 1)[1].strip() if ("=" in plain_raw and lhs_raw) else plain_raw
                unified_rhs = parse_math_expr_to_ast(rhs_part)

            if plain_raw and unified_rhs is not None:
                rhs_part = plain_raw.split("=", 1)[1].strip() if ("=" in plain_raw and lhs_raw) else plain_raw
                try:
                    c_plain = canonicalize_math_ast(parse_math_expr_to_ast(rhs_part))
                    c_uni = canonicalize_math_ast(unified_rhs)
                    if c_plain != c_uni:
                        raise ValueError(
                            f"{sec_label} 公式 {eq_num} 与 `plain_check` (`{plain_raw}`) 校验表达式冲突！"
                        )
                except MathParseError as exc:
                    raise ValueError(f"{sec_label} 公式 {eq_num} 的 `plain_check` 无法解析: {exc}") from exc

            eq["_unified_lhs_ast"] = lhs_ast
            eq["_unified_rhs_ast"] = unified_rhs
            eq["_unified_lhs_typst"] = ast_to_typst(lhs_ast) if lhs_ast is not None else ""
            eq["_unified_rhs_typst"] = ast_to_typst(unified_rhs)

        # 2. 插图文件存在性与非空校验
        for f_idx, fig in enumerate(sec.get("figures", []) or [], start=1):
            img_rel = str(fig.get("path") or "").strip()
            if not img_rel:
                raise ValueError(f"{sec_label} 第 {f_idx} 张插图缺少 `path` 字段。")
            img_path = (base_dir / img_rel).resolve() if not Path(img_rel).is_absolute() else Path(img_rel).resolve()
            if not img_path.is_file() or img_path.stat().st_size == 0:
                raise FileNotFoundError(
                    f"{sec_label} 指定的插图不存在或为空文件: '{img_rel}' (解析路径: '{img_path}')"
                )

        # 3. 表格列宽与数据行完整性校验（严禁无提示丢弃超出表头列数的数据）
        for t_idx, tbl_spec in enumerate(sec.get("tables", []) or [], start=1):
            t_cap = str(tbl_spec.get("caption") or f"表格 {t_idx}")
            headers = tbl_spec.get("headers") or []
            rows_data = tbl_spec.get("rows") or []
            if not isinstance(headers, list) or not isinstance(rows_data, list):
                raise ValueError(f"{sec_label} {t_cap} 的 `headers` 与 `rows` 必须为列表。")
            n_cols = len(headers) if headers else (len(rows_data[0]) if rows_data else 0)
            if n_cols <= 0:
                raise ValueError(f"{sec_label} {t_cap} 列数为 0，无法生成有效表格。")
            for r_i, row_vals in enumerate(rows_data, start=1):
                if not isinstance(row_vals, list) or len(row_vals) != n_cols:
                    actual_len = len(row_vals) if isinstance(row_vals, list) else -1
                    raise ValueError(
                        f"{sec_label} `{t_cap}` 第 {r_i} 行包含 {actual_len} 个单元格，与预期列数 {n_cols} 不一致（拒绝截断数据: {row_vals}）。"
                    )

    return spec

def _add_word_page_number_footer(section: Any, header_text: str | None = None) -> None:
    """为 Word 分节添加规范的学术页眉与“第 X 页 / 共 Y 页”动态域页脚。"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    if header_text:
        hdr = section.header
        hp = hdr.paragraphs[0] if hdr.paragraphs else hdr.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(header_text)
        rpr = hr._r.get_or_add_rPr()
        set_rpr_fonts(rpr, east_asia="宋体", ascii_font="Times New Roman")
        set_rpr_size_pt(rpr, 9.0)

    ftr = section.footer
    fp = ftr.paragraphs[0] if ftr.paragraphs else ftr.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def _add_txt(s: str) -> None:
        r = fp.add_run(s)
        rpr = r._r.get_or_add_rPr()
        set_rpr_fonts(rpr, east_asia="宋体", ascii_font="Times New Roman")
        set_rpr_size_pt(rpr, 9.0)

    def _add_simple_fld(instr: str, placeholder: str = "1") -> None:
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), instr)
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        set_rpr_fonts(rpr, east_asia="宋体", ascii_font="Times New Roman")
        set_rpr_size_pt(rpr, 9.0)
        t = OxmlElement("w:t")
        t.text = placeholder
        r.append(rpr)
        r.append(t)
        fld.append(r)
        fp._p.append(fld)

    _add_txt("第 ")
    _add_simple_fld("PAGE", "1")
    _add_txt(" 页 / 共 ")
    _add_simple_fld("NUMPAGES", "1")
    _add_txt(" 页")


def _build_docx_from_spec(spec: dict[str, Any], tmp_docx_path: Path, base_dir: Path) -> None:
    """将统一结构化 JSON 规范编译为包含原生 OMML 公式与三线表的 Word (.docx) 文档。"""
    import docx
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Mm(210)
    sec0.page_height = Mm(297)
    sec0.top_margin = Mm(25.4)
    sec0.bottom_margin = Mm(25.4)
    sec0.left_margin = Mm(25.4)
    sec0.right_margin = Mm(25.4)

    _add_word_page_number_footer(sec0, header_text=spec.get("header_text"))

    def _add_styled_para(
        text: str,
        *,
        ea_font: str = "宋体",
        ascii_font: str = "Times New Roman",
        size_pt: float = 12.0,
        bold: bool = False,
        align: Any = WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_chars: int = 200,
        space_before_pt: float = 0.0,
        space_after_pt: float = 0.0,
        keep_next: bool = False,
        outline_lvl: int | None = None,
        style_name: str | None = None,
    ) -> Any:
        p = doc.add_paragraph()
        if style_name:
            try:
                p.style = doc.styles[style_name]
            except KeyError:
                pass
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before_pt)
        p.paragraph_format.space_after = Pt(space_after_pt)
        p.paragraph_format.line_spacing = 1.5
        set_first_line_chars(p._p, first_line_chars)
        pPr = p._p.get_or_add_pPr()
        if keep_next:
            set_ooxml_toggle(pPr, "keepNext", True, PPR_ORDER)
        if outline_lvl is not None:
            ol = pPr.find(qn("w:outlineLvl"))
            if ol is None:
                ol = OxmlElement("w:outlineLvl")
                insert_in_schema_order(pPr, ol, PPR_ORDER)
            ol.set(qn("w:val"), str(outline_lvl))
        if text:
            r = p.add_run(text)
            rpr = r._r.get_or_add_rPr()
            set_rpr_fonts(rpr, east_asia=ea_font, ascii_font=ascii_font)
            set_rpr_size_pt(rpr, size_pt)
            if bold:
                set_ooxml_toggle(rpr, "b", True, RPR_ORDER)
        return p

    # 1. 文档主标题与作者信息块
    title = str(spec.get("title") or "学术报告").strip()
    _add_styled_para(
        title,
        ea_font="黑体",
        size_pt=18.0,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_chars=0,
        space_before_pt=6.0,
        space_after_pt=8.0,
        keep_next=True,
    )

    meta_parts: list[str] = []
    if spec.get("authors"):
        authors_str = "、".join(str(a) for a in spec["authors"]) if isinstance(spec["authors"], list) else str(spec["authors"])
        meta_parts.append(f"作者：{authors_str}")
    if spec.get("affiliation"):
        meta_parts.append(f"单位：{spec['affiliation']}")
    if spec.get("date"):
        meta_parts.append(f"日期：{spec['date']}")
    if meta_parts:
        _add_styled_para(
            "    ".join(meta_parts),
            ea_font="宋体",
            size_pt=10.5,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_chars=0,
            space_after_pt=10.0,
        )

    # 2. 摘要与关键词
    if spec.get("abstract"):
        _add_styled_para(
            f"摘要：{spec['abstract']}",
            ea_font="宋体",
            size_pt=10.5,
            first_line_chars=0,
            space_after_pt=4.0,
        )
    if spec.get("keywords"):
        kws = "；".join(str(k) for k in spec["keywords"]) if isinstance(spec["keywords"], list) else str(spec["keywords"])
        _add_styled_para(
            f"关键词：{kws}",
            ea_font="宋体",
            size_pt=10.5,
            first_line_chars=0,
            space_after_pt=10.0,
        )

    # 3. 章节、正文、原生 OMML 公式、图片及三线表
    h_sizes = {1: 16.0, 2: 14.0, 3: 12.0}
    for sec in spec.get("sections", []):
        lvl = max(1, min(3, int(sec.get("level", 1))))
        sec_num = str(sec.get("number", "")).strip()
        sec_title = str(sec.get("title", "")).strip()
        full_heading = f"{sec_num} {sec_title}".strip() if sec_num else sec_title
        _add_styled_para(
            full_heading,
            ea_font="黑体",
            size_pt=h_sizes[lvl],
            bold=True,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_chars=0,
            space_before_pt=(12.0 if lvl == 1 else 6.0),
            space_after_pt=6.0,
            keep_next=True,
            outline_lvl=lvl - 1,
            style_name=f"Heading {lvl}",
        )

        for para_txt in sec.get("paragraphs", []):
            _add_styled_para(str(para_txt), size_pt=12.0, first_line_chars=200)

        # 行间原生 OMML 公式（使用同一棵验证后的 AST 生成，确保与 Typst 100% 同构）
        for eq in sec.get("equations", []):
            lhs = str(eq.get("lhs", "")).strip()
            rhs_ast = eq.get("_unified_rhs_ast") if eq.get("_unified_rhs_ast") is not None else (
                eq.get("rhs_omml") if eq.get("rhs_omml") is not None else eq.get("rhs_typst", "")
            )
            eq_num = str(eq.get("number", "")).strip()
            omml_para = build_display_equation_omml_element(lhs, rhs_ast)

            if eq_num:
                eq_tbl = doc.add_table(rows=1, cols=2)
                eq_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                c_eq, c_num = eq_tbl.rows[0].cells[0], eq_tbl.rows[0].cells[1]
                c_eq.width = Mm(138)
                c_num.width = Mm(20)
                p_eq = c_eq.paragraphs[0]
                p_eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_first_line_chars(p_eq._p, 0)
                p_eq._p.append(omml_para)

                p_num = c_num.paragraphs[0]
                p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                set_first_line_chars(p_num._p, 0)
                rn = p_num.add_run(eq_num)
                rpr_n = rn._r.get_or_add_rPr()
                set_rpr_fonts(rpr_n, east_asia="宋体", ascii_font="Times New Roman")
                set_rpr_size_pt(rpr_n, 12.0)
            else:
                p_eq = _add_styled_para("", align=WD_ALIGN_PARAGRAPH.CENTER, first_line_chars=0)
                p_eq._p.append(omml_para)

        for fig in sec.get("figures", []):
            img_rel = fig.get("path")
            if img_rel:
                img_path = (base_dir / img_rel).resolve() if not Path(img_rel).is_absolute() else Path(img_rel)
                if img_path.is_file():
                    width_mm = min(145.0, float(fig.get("width_mm", 110.0)))
                    p_img = _add_styled_para("", align=WD_ALIGN_PARAGRAPH.CENTER, first_line_chars=0, keep_next=True)
                    p_img.add_run().add_picture(str(img_path), width=Mm(width_mm))
            if fig.get("caption"):
                _add_styled_para(
                    str(fig["caption"]),
                    size_pt=10.5,
                    align=WD_ALIGN_PARAGRAPH.CENTER,
                    first_line_chars=0,
                    space_before_pt=3.0,
                    space_after_pt=6.0,
                )

        for tbl_spec in sec.get("tables", []):
            if tbl_spec.get("caption"):
                _add_styled_para(
                    str(tbl_spec["caption"]),
                    size_pt=10.5,
                    align=WD_ALIGN_PARAGRAPH.CENTER,
                    first_line_chars=0,
                    space_before_pt=6.0,
                    space_after_pt=3.0,
                    keep_next=True,
                )
            headers = [str(h) for h in tbl_spec.get("headers", [])]
            rows_data = tbl_spec.get("rows", [])
            n_cols = len(headers) if headers else (len(rows_data[0]) if rows_data else 0)
            if n_cols > 0:
                total_rows = (1 if headers else 0) + len(rows_data)
                w_tbl = doc.add_table(rows=total_rows, cols=n_cols)
                r_offset = 0
                if headers:
                    for c_i, h_txt in enumerate(headers):
                        w_tbl.rows[0].cells[c_i].text = h_txt
                        w_tbl.rows[0].cells[c_i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    r_offset = 1
                for r_i, row_vals in enumerate(rows_data):
                    for c_i, val in enumerate(row_vals[:n_cols]):
                        w_tbl.rows[r_offset + r_i].cells[c_i].text = str(val)
                        w_tbl.rows[r_offset + r_i].cells[c_i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                format_three_line_table(w_tbl, header_rows=1, table_size_pt=10.5)

        for post_txt in sec.get("post_paragraphs", []):
            _add_styled_para(str(post_txt), size_pt=12.0, first_line_chars=200)

    # 4. 参考文献章节（2 字符悬挂缩进）
    refs = spec.get("references") or []
    if refs:
        _add_styled_para(
            "参考文献",
            ea_font="黑体",
            size_pt=16.0,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_chars=0,
            space_before_pt=12.0,
            space_after_pt=6.0,
            keep_next=True,
            outline_lvl=0,
            style_name="Heading 1",
        )
        for ref_item in refs:
            p_ref = _add_styled_para(str(ref_item), size_pt=10.5, first_line_chars=0)
            set_hanging_chars(p_ref._p, 200)

    doc.save(str(tmp_docx_path))


def _typst_escape_prose(s: str) -> str:
    """安全转义普通中文段落中的 Typst 特殊标记字符，同时保留行内数学模式（若有）。"""
    # 若文本未显式使用 $...$，则转义 #, *, _, @, <, > 以保证散文与文本上下标一致输出
    if "$" in s:
        return s
    escaped = (
        s.replace("\\", "\\\\")
        .replace("#", "\\#")
        .replace("*", "\\*")
        .replace("_", "\\_")
        .replace("@", "\\@")
        .replace("<", "\\<")
        .replace(">", "\\>")
    )
    return escaped


def _typst_lhs_format(lhs: str) -> str:
    """将公式左侧符号（如 E_k, C_{p,m}, γ）规范化为合法的 Typst 数学表达式。"""
    s = lhs.strip()
    # 将 C_{p,m} 转为 C_"p,m"
    s = re.sub(r"_\{([^}]+)\}", lambda m: f'_"{m.group(1)}"' if len(m.group(1)) > 1 else f"_{m.group(1)}", s)
    s = re.sub(r"\b([A-Za-z]+)_([A-Za-z,]{2,})\b", r'\1_"\2"', s)
    return s


def _build_typst_source_from_spec(spec: dict[str, Any], typ_dir: Path, base_dir: Path) -> str:
    """将同一份结构化 JSON 规范编译为完全同源的 Typst 源码（`.typ`）。"""
    hdr = _typst_escape_prose(str(spec.get("header_text") or ""))
    lines: list[str] = [
        "#set page(",
        '  paper: "a4",',
        "  margin: (top: 25.4mm, bottom: 25.4mm, left: 25.4mm, right: 25.4mm),",
        '  numbering: "第 1 页 / 共 1 页",',
        "  number-align: center,",
        f"  header: align(center)[#text(size: 9pt, fill: luma(100))[{hdr}]],",
        ")",
        '#set text(font: ("Times New Roman", "SimSun"), size: 12pt, lang: "zh", region: "cn")',
        "#set par(justify: true, leading: 0.9em, first-line-indent: (amount: 2em, all: false))",
        "#show heading: set block(sticky: true)",
        '#show heading: set text(font: ("Times New Roman", "SimHei"), weight: "bold")',
        "#show heading.where(level: 1): it => { v(0.7em); set text(size: 16pt); it; v(0.3em) }",
        "#show heading.where(level: 2): it => { v(0.5em); set text(size: 14pt); it; v(0.2em) }",
        "#show heading.where(level: 3): it => { v(0.3em); set text(size: 12pt); it; v(0.2em) }",
        "",
        "#let three_line_long_table(columns: auto, header: (), ..cells) = {",
        "  align(center)[",
        "    #set text(size: 10.5pt)",
        "    #table(",
        "      columns: columns,",
        "      stroke: none,",
        "      inset: (x: 8pt, y: 5pt),",
        "      align: center + horizon,",
        "      table.hline(y: 0, stroke: 1.5pt),",
        "      table.header(repeat: true, ..header),",
        "      table.hline(y: 1, stroke: 0.75pt),",
        "      ..cells,",
        "      table.hline(stroke: 1.5pt),",
        "    )",
        "  ]",
        "}",
        "",
    ]

    title = _typst_escape_prose(str(spec.get("title") or "学术报告").strip())
    lines.append("#align(center)[")
    lines.append(f'  #text(font: ("Times New Roman", "SimHei"), size: 18pt, weight: "bold")[{title}]')

    meta_parts: list[str] = []
    if spec.get("authors"):
        a_str = "、".join(str(a) for a in spec["authors"]) if isinstance(spec["authors"], list) else str(spec["authors"])
        meta_parts.append(f"作者：{a_str}")
    if spec.get("affiliation"):
        meta_parts.append(f"单位：{spec['affiliation']}")
    if spec.get("date"):
        meta_parts.append(f"日期：{spec['date']}")
    if meta_parts:
        lines.append("  #v(0.3em)")
        lines.append(f"  #text(size: 10.5pt)[{_typst_escape_prose('    '.join(meta_parts))}]")
    lines.append("]")
    lines.append("#v(0.5em)")

    if spec.get("abstract"):
        lines.append(f"#par(first-line-indent: 0em)[#text(size: 10.5pt)[摘要：{_typst_escape_prose(str(spec['abstract']))}]]")
    if spec.get("keywords"):
        kws = "；".join(str(k) for k in spec["keywords"]) if isinstance(spec["keywords"], list) else str(spec["keywords"])
        lines.append(f"#par(first-line-indent: 0em)[#text(size: 10.5pt)[关键词：{_typst_escape_prose(kws)}]]")
        lines.append("#v(0.4em)")

    for sec in spec.get("sections", []):
        lvl = max(1, min(3, int(sec.get("level", 1))))
        eq_marks = "=" * lvl
        sec_num = str(sec.get("number", "")).strip()
        sec_title = str(sec.get("title", "")).strip()
        full_h = f"{sec_num} {sec_title}".strip() if sec_num else sec_title
        lines.append("")
        lines.append(f"{eq_marks} {_typst_escape_prose(full_h)}")
        lines.append("")

        for p_txt in sec.get("paragraphs", []):
            lines.append(_typst_escape_prose(str(p_txt)))
            lines.append("")

        for eq in sec.get("equations", []):
            lhs = str(eq.get("_unified_lhs_typst") or _typst_lhs_format(str(eq.get("lhs", "")))).strip()
            rhs = str(eq.get("_unified_rhs_typst") or ast_to_typst(eq.get("rhs_typst") or eq.get("rhs_omml") or "")).strip()
            if "=" in rhs and not lhs:
                math_body = rhs
            else:
                math_body = f"{lhs} = {rhs}" if lhs else rhs
            eq_num = _typst_escape_prose(str(eq.get("number", "")).strip())
            if eq_num:
                lines.append(
                    f"#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ {math_body} $], [{eq_num}])"
                )
            else:
                lines.append(f"$ {math_body} $")
            lines.append("")

        for fig in sec.get("figures", []):
            img_rel = fig.get("path")
            if img_rel:
                img_path = (base_dir / img_rel).resolve() if not Path(img_rel).is_absolute() else Path(img_rel)
                if img_path.is_file():
                    try:
                        rel_to_typ = img_path.relative_to(typ_dir).as_posix()
                    except ValueError:
                        # 复制图片资源或计算相对路径以符合 Typst root 沙箱限制
                        import os

                        rel_to_typ = Path(os.path.relpath(img_path, typ_dir)).as_posix()
                    w_mm = min(145.0, float(fig.get("width_mm", 110.0)))
                    lines.append(f'#align(center)[#image("{rel_to_typ}", width: {w_mm}mm)]')
            if fig.get("caption"):
                lines.append(f"#align(center)[#text(size: 10.5pt)[{_typst_escape_prose(str(fig['caption']))}]]")
                lines.append("")

        for tbl_spec in sec.get("tables", []):
            if tbl_spec.get("caption"):
                lines.append(
                    f"#block(sticky: true)[#align(center)[#text(size: 10.5pt)[{_typst_escape_prose(str(tbl_spec['caption']))}]]]"
                )
            headers = [str(h) for h in tbl_spec.get("headers", [])]
            rows_data = tbl_spec.get("rows", [])
            n_cols = len(headers) if headers else (len(rows_data[0]) if rows_data else 0)
            if n_cols > 0:
                col_spec = "(" + ", ".join(["auto"] * n_cols) + ")"
                hdr_cells = ", ".join(f"[*{_typst_escape_prose(h)}*]" for h in headers)
                lines.append(f"#three_line_long_table(columns: {col_spec}, header: ({hdr_cells},),")
                for row_vals in rows_data:
                    row_cells = ", ".join(f"[{_typst_escape_prose(str(v))}]" for v in row_vals[:n_cols])
                    lines.append(f"  {row_cells},")
                lines.append(")")
                lines.append("")

        for post_txt in sec.get("post_paragraphs", []):
            lines.append(_typst_escape_prose(str(post_txt)))
            lines.append("")

    refs = spec.get("references") or []
    if refs:
        lines.append("= 参考文献")
        lines.append("")
        for ref_item in refs:
            lines.append(
                f"#par(first-line-indent: 0em, hanging-indent: 2em)[#text(size: 10.5pt)[{_typst_escape_prose(str(ref_item))}]]"
            )
            lines.append("")

    return "\n".join(lines)


def generate_dual_documents(
    *,
    spec_path: Path | None = None,
    from_docx: Path | None = None,
    out_dir: Path | None = None,
    docx_output: str | Path | None = None,
    pdf_output: str | Path | None = None,
    pdf_engine: str = "auto",
    overwrite: bool = False,
) -> dict[str, Any]:
    """执行 Word + PDF 双格式同源生成并自动运行第五层跨格式一致性检查。"""
    from quality_control import run_five_layer_qa

    if bool(spec_path) == bool(from_docx):
        raise ValueError("必须且仅能指定 `--spec <spec.json>` 或 `--from-docx <master.docx>` 其中之一。")

    if spec_path is not None:
        src_spec = Path(spec_path).resolve()
        if not src_spec.is_file():
            raise FileNotFoundError(f"结构化规范文件不存在: {src_spec}")
        import copy

        spec_data = _prepare_and_validate_dual_spec(
            copy.deepcopy(json.loads(src_spec.read_text(encoding="utf-8"))),
            src_spec.parent,
        )
        target_dir = Path(out_dir).resolve() if out_dir else src_spec.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        stem = src_spec.stem

        # 1. 生成原生 OMML 公式 Word 文档
        with staged_output_file(
            [src_spec],
            docx_output,
            default_dir=target_dir,
            default_stem=stem,
            suffix="dual",
            ext=".docx",
            overwrite=overwrite,
            validate_kind="docx",
            allowed_exts=(".docx",),
        ) as docx_ctx:
            _build_docx_from_spec(spec_data, docx_ctx["tmp_path"], src_spec.parent)
        final_docx = docx_ctx["final_path"]

        # 2. 生成完全同源的 PDF 文档（优先 Typst 出版级数学排版，或按请求走 Word COM 原生导出）
        engine_used = pdf_engine
        final_typ: Path | None = None
        if pdf_engine in ("auto", "typst"):
            import typst

            engine_used = "typst"
            typ_target, _ = allocate_output_path(
                [src_spec, final_docx],
                None,
                default_dir=target_dir,
                default_stem=stem,
                suffix="dual",
                ext=".typ",
                overwrite=overwrite,
            )
            typ_code = _build_typst_source_from_spec(spec_data, target_dir, src_spec.parent)
            with staged_output_file(
                [src_spec, final_docx],
                typ_target,
                suffix="dual",
                ext=".typ",
                overwrite=True,
                validate_kind="text",
            ) as typ_ctx:
                typ_ctx["tmp_path"].write_text(typ_code, encoding="utf-8")
            final_typ = typ_ctx["final_path"]

            import os

            try:
                typst_root = os.path.commonpath([str(final_typ.parent.resolve()), str(src_spec.parent.resolve())])
            except ValueError:
                typst_root = str(final_typ.parent.resolve())

            font_paths = [p for p in (r"C:\Windows\Fonts", "/System/Library/Fonts", "/usr/share/fonts") if Path(p).is_dir()]
            with staged_output_file(
                [src_spec, final_docx, final_typ],
                pdf_output,
                default_dir=target_dir,
                default_stem=stem,
                suffix="dual",
                ext=".pdf",
                overwrite=overwrite,
                validate_kind="pdf",
                allowed_exts=(".pdf",),
            ) as pdf_ctx:
                typst.compile(
                    str(final_typ),
                    output=str(pdf_ctx["tmp_path"]),
                    root=typst_root,
                    font_paths=font_paths or None,
                )
            final_pdf = pdf_ctx["final_path"]
        else:
            from conversion_pipeline import convert_word_to_pdf

            engine_used = "word_native"
            w2p = convert_word_to_pdf(final_docx, output_pdf=pdf_output, overwrite=overwrite)
            if not w2p.get("output_pdf"):
                return {
                    "status": normalize_or_fail(w2p.get("status")),
                    "action": "dual-generate",
                    "engine_used": engine_used,
                    "output_docx": str(final_docx),
                    "output_pdf": None,
                    "word_export_detail": w2p,
                }
            final_pdf = Path(w2p["output_pdf"])

        # 3. 默认在交付入口完整执行全部五层质量检查（1~5 层含内容重复检测、理工科符号定义核查与跨格式一致性核验）
        qa_report = run_five_layer_qa(
            target_path=final_docx,
            paired_pdf_path=final_pdf,
            layers=[1, 2, 3, 4, 5],
        )
        pdf_layout_qa = run_five_layer_qa(
            target_path=final_pdf,
            layers=[1, 2, 3],
        )
        overall_status = aggregate_statuses([qa_report["status"], pdf_layout_qa["status"]])

        return {
            "status": overall_status,
            "action": "dual-generate",
            "source_mode": "structured_spec",
            "source_spec": str(src_spec),
            "pdf_engine_used": engine_used,
            "output_docx": str(final_docx),
            "output_typ": str(final_typ) if final_typ else None,
            "output_pdf": str(final_pdf),
            "qa_summary": {
                "docx_and_cross_format_layers_executed": [1, 2, 3, 4, 5],
                "pdf_layers_executed": [1, 2, 3],
                "cross_format_and_docx_status": qa_report["status"],
                "pdf_layout_status": pdf_layout_qa["status"],
                "docx_layers": {k: v.get("status") for k, v in qa_report["layers"].items()},
                "layer5_cross_format": qa_report["layers"].get("layer5_cross_format_consistency"),
            },
        }

    # 模式二：从单一可编辑 DOCX 母版生成规范排版 DOCX + 原生导出 PDF
    from conversion_pipeline import convert_word_to_pdf

    master_docx = Path(from_docx).resolve()  # type: ignore[arg-type]
    if not master_docx.is_file():
        raise FileNotFoundError(f"输入母版 Word 文件不存在: {master_docx}")
    target_dir = Path(out_dir).resolve() if out_dir else master_docx.parent
    target_dir.mkdir(parents=True, exist_ok=True)

    fmt_out = docx_output or str(
        allocate_output_path([master_docx], None, default_dir=target_dir, default_stem=master_docx.stem, suffix="dual", ext=".docx")[0]
    )
    fmt_res = format_docx_document(master_docx, fmt_out, overwrite=overwrite)
    final_docx = Path(fmt_res["output"])

    w2p = convert_word_to_pdf(final_docx, output_pdf=pdf_output, overwrite=overwrite)
    if not w2p.get("output_pdf"):
        return {
            "status": w2p.get("status", STATUS_NEEDS_REVIEW),
            "action": "dual-generate",
            "source_mode": "docx_master",
            "source_docx": str(master_docx),
            "output_docx": str(final_docx),
            "output_pdf": None,
            "note": "Word 文档已排版完成，但当前环境未完成 Word 原生 PDF 导出，请查看 word_to_pdf_result。",
            "word_to_pdf_result": w2p,
        }

    final_pdf = Path(w2p["output_pdf"])
    qa_report = run_five_layer_qa(
        target_path=final_docx,
        original_path=master_docx,
        paired_pdf_path=final_pdf,
        layers=[1, 2, 3, 4, 5],
    )
    pdf_layout_qa = run_five_layer_qa(
        target_path=final_pdf,
        layers=[1, 2, 3],
    )
    overall_status = aggregate_statuses([w2p["status"], qa_report["status"], pdf_layout_qa["status"]])
    return {
        "status": overall_status,
        "action": "dual-generate",
        "source_mode": "docx_master",
        "source_docx": str(master_docx),
        "pdf_engine_used": "word_native",
        "output_docx": str(final_docx),
        "output_pdf": str(final_pdf),
        "qa_summary": qa_report,
        "pdf_layout_qa": pdf_layout_qa,
    }


def normalize_or_fail(st: str | None) -> str:
    return st if st in (STATUS_PASS, "WARN", STATUS_NEEDS_REVIEW, STATUS_FAIL) else STATUS_FAIL


def main() -> int:
    ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Word (.docx) 与 PDF (.pdf) 双格式同源生成与跨格式一致性验证工具")
    ap.add_argument("--spec", type=Path, default=None, help="结构化学术文档 JSON 规范路径（同源生成原生 OMML Word + Typst PDF）")
    ap.add_argument("--from-docx", type=Path, default=None, help="从单一可编辑 Word 母版同时生成规范 Word 与 PDF")
    ap.add_argument("--out-dir", type=Path, default=None, help="输出目录（默认与源文件同目录）")
    ap.add_argument("--docx-output", default=None, help="可选显式 Word 输出文件路径")
    ap.add_argument("--pdf-output", default=None, help="可选显式 PDF 输出文件路径")
    ap.add_argument("--pdf-engine", choices=("auto", "typst", "word"), default="auto", help="PDF 渲染引擎（默认 auto）")
    ap.add_argument("--overwrite", action="store_true", help="允许覆盖已存在的显式输出路径")
    ap.add_argument("--allow-review", action="store_true", help="当状态为 NEEDS_REVIEW 时返回退出码 0")
    args = ap.parse_args()

    try:
        res = generate_dual_documents(
            spec_path=args.spec,
            from_docx=args.from_docx,
            out_dir=args.out_dir,
            docx_output=args.docx_output,
            pdf_output=args.pdf_output,
            pdf_engine=args.pdf_engine,
            overwrite=args.overwrite,
        )
        emit_json(res)
        return status_to_exit_code(res["status"], allow_review=args.allow_review)
    except (OutputGuardError, FileNotFoundError, ValueError) as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD
    except Exception as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_CHECK_FAILED


if __name__ == "__main__":
    raise SystemExit(main())
