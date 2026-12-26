# -*- coding: utf-8 -*-
"""course-report-docx v2.0 共享内核（纯 Python 3 标准库，零第三方依赖）。"""

from .inline_parser import INLINE_TOKEN_RE, iter_ref_tags, parse_inline
from .png_cleaner import (
    PNG_TOOL_RE,
    clean_image_bytes,
    decode_png_text_chunk,
    iter_png_chunks,
    read_image_size,
    scan_png_tool_chunks,
    strip_png_tool_chunks,
)

__all__ = [
    'INLINE_TOKEN_RE',
    'parse_inline',
    'iter_ref_tags',
    'PNG_TOOL_RE',
    'iter_png_chunks',
    'decode_png_text_chunk',
    'scan_png_tool_chunks',
    'strip_png_tool_chunks',
    'read_image_size',
    'clean_image_bytes',
]
