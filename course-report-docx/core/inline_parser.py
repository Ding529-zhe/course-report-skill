#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统一行内标记词法解析器（纯 Python 3 标准库，单一真源）。

供路径 B（mode_any_template/docx_primitives.py）与路径 C（presets/standard-academic-docx/scripts/build_report.py）
共同消费，彻底消除双轨正则漂移（解决 FB-001 / FB-006）。

支持语法：
  - 交叉引用 / 引文：[@fig:id] [@tbl:id] [@code:id] [@alg:id] [@eq:id] [@sec:id]
                    [@cite:k1,k2] [@citesubj:k1]
  - 字面转义：\\~  \\^  \\*（输出字面 ~ / ^ / *）
  - 粗体：**bold**（首尾非空白且两侧不紧贴 ASCII 标识字符，免疫 x**2 + y**2）
  - 斜体：*italic*（首尾非空白且两侧不紧贴 ASCII 标识字符，免疫 a * b + c * d、a*b + c*d、int *p, *q）
  - 显式上下标：^{sup}  _{sub}（无歧义，支持复杂表达式与数字后下标如 10_{2}、2^{n+1}）
  - 简写上下标：
      ^sup^（无空白短指数，免疫 x ^ y ^ z，保留 *O*(*n*^2^)、O(n^2^)、10^-3^）
      ~sub~（前置 (?<![0-9.]) 的无空白短变量，免疫 5.64~5.84GB、F01~F20、0.1~0.2元，
             保留 *c*~i~、H~2~O、a~i,j~）
"""

from __future__ import annotations

import re
from typing import Iterator

INLINE_TOKEN_RE = re.compile(
    r'(\[@(?:fig|tbl|code|alg|eq|sec|cite|citesubj):[^\]]+\]'
    r'|\\[~^*]'
    r'|(?<![A-Za-z0-9_*])\*\*(?!\s)[^*\n]+?(?<!\s)\*\*(?![A-Za-z0-9_*])'
    r'|(?<![A-Za-z0-9_*])\*(?!\s)[^*\n]+?(?<!\s)\*(?![A-Za-z0-9_*])'
    r'|\^\{[^}\n]{1,24}\}'
    r'|_\{[^}\n]{1,24}\}'
    r'|\^[A-Za-z0-9_+\-*/,.()α-ωΑ-Ω]{1,12}\^'
    r'|(?<![0-9.])~[A-Za-z0-9_+\-α-ωΑ-Ω]{1,10}(?:,[A-Za-z0-9_+\-α-ωΑ-Ω]{1,4})?~)'
)

REF_TAG_RE = re.compile(r'\[@(fig|tbl|code|alg|eq|sec|cite|citesubj):([^\]]+)\]')


def parse_inline(text: str) -> list[tuple[str, str]]:
    """将行内字符串解析为结构化 Token 列表 [(kind, value), ...]。

    kind 取值：
      - 'ref'    : value 为 'kind:payload'（例如 'fig:arch'、'cite:k1,k2'）
      - 'bold'   : 粗体内容
      - 'italic' : 斜体内容
      - 'sup'    : 上标内容
      - 'sub'    : 下标内容
      - 'text'   : 普通文本（相邻普通文本与转义字面自动合并）
    """
    if not text:
        return []
    tokens: list[tuple[str, str]] = []

    def push_text(s: str) -> None:
        if not s:
            return
        if tokens and tokens[-1][0] == 'text':
            tokens[-1] = ('text', tokens[-1][1] + s)
        else:
            tokens.append(('text', s))

    for tok in INLINE_TOKEN_RE.split(str(text)):
        if not tok:
            continue
        if tok.startswith('[@') and tok.endswith(']') and ':' in tok:
            tokens.append(('ref', tok[2:-1]))
        elif tok in ('\\~', '\\^', '\\*'):
            push_text(tok[1])
        elif tok.startswith('**') and tok.endswith('**') and len(tok) > 4:
            tokens.append(('bold', tok[2:-2]))
        elif tok.startswith('*') and tok.endswith('*') and len(tok) > 2:
            tokens.append(('italic', tok[1:-1]))
        elif tok.startswith('^{') and tok.endswith('}') and len(tok) > 3:
            tokens.append(('sup', tok[2:-1]))
        elif tok.startswith('_{') and tok.endswith('}') and len(tok) > 3:
            tokens.append(('sub', tok[2:-1]))
        elif tok.startswith('^') and tok.endswith('^') and len(tok) > 2:
            tokens.append(('sup', tok[1:-1]))
        elif tok.startswith('~') and tok.endswith('~') and len(tok) > 2:
            tokens.append(('sub', tok[1:-1]))
        else:
            push_text(tok)

    return tokens


def iter_ref_tags(text: str) -> Iterator[tuple[str, str]]:
    """遍历文本中所有 [@kind:payload] 标记，产出 (kind, payload)。"""
    if not text:
        return
    for m in REF_TAG_RE.finditer(str(text)):
        yield m.group(1).lower(), m.group(2).strip()
