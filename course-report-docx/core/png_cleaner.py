#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""纯 Python 3 标准库 PNG 绘图软件元数据块无损剥离与基础图片宽高读取。

设计要点（解决 FB-010）：
- 不依赖 Pillow：即使在无 Pillow 环境下，也能字节级无损剥离 Matplotlib / Graphviz / Mermaid /
  Pillow / Inkscape 等脚本绘图库写入的 PNG tEXt / iTXt / zTXt 文本块；
- 保留 pHYs（DPI）、IDAT（像素流）、非工具标识的合法 tEXt（如 Title）逐字节不变；
- 提供纯标准库 PNG IHDR 与 JPEG SOF 像素宽高解析；JPEG 若已装 Pillow 则顺带剥离 EXIF/软件标签。
"""

from __future__ import annotations

import io
import re
import struct
import zlib
from pathlib import Path

try:
    from PIL import Image as _PILImage
except ImportError:  # pragma: no cover
    _PILImage = None

PNG_SIG = b'\x89PNG\r\n\x1a\n'

PNG_TOOL_RE = re.compile(
    r'(matplotlib|graphviz|mermaid|pillow|python|inkscape|chatgpt|dall-e|midjourney)',
    re.I,
)


def iter_png_chunks(data: bytes):
    """Yield (start_pos, end_pos, chunk_type, payload) for a PNG byte stream."""
    if not data.startswith(PNG_SIG):
        return
    pos = 8
    n = len(data)
    while pos + 12 <= n:
        length = struct.unpack('>I', data[pos:pos + 4])[0]
        end = pos + 12 + length
        if end > n:
            break
        ctype = data[pos + 4:pos + 8].decode('ascii', 'replace')
        payload = data[pos + 8:pos + 8 + length]
        yield pos, end, ctype, payload
        pos = end


def decode_png_text_chunk(ctype: str, payload: bytes) -> str:
    if ctype == 'tEXt':
        return payload.decode('latin1', 'replace').replace('\x00', ': ')
    if ctype == 'iTXt':
        return payload.decode('utf-8', 'replace').replace('\x00', ': ')
    if ctype == 'zTXt':
        nul = payload.find(b'\x00')
        if nul != -1 and nul + 2 <= len(payload):
            kw = payload[:nul].decode('latin1', 'replace')
            try:
                body = zlib.decompress(payload[nul + 2:]).decode('utf-8', 'replace')
            except Exception:
                body = payload[nul + 2:nul + 62].decode('latin1', 'replace')
            return f'{kw}: {body}'
        return payload[:80].decode('latin1', 'replace')
    return ''


def scan_png_tool_chunks(data: bytes) -> list[str]:
    hits: list[str] = []
    for _, _, ctype, payload in iter_png_chunks(data):
        if ctype in ('tEXt', 'iTXt', 'zTXt'):
            txt = decode_png_text_chunk(ctype, payload)
            if txt and PNG_TOOL_RE.search(txt):
                hits.append(txt[:80])
    return hits


def strip_png_tool_chunks(data: bytes) -> tuple[bytes, list[str]]:
    """无损移除匹配 PNG_TOOL_RE 的 tEXt/iTXt/zTXt 块，保留 pHYs/IDAT 及非工具元数据逐字节不变。"""
    if not data.startswith(PNG_SIG):
        return data, []
    out = bytearray(data[:8])
    removed: list[str] = []
    last_end = 8
    for start, end, ctype, payload in iter_png_chunks(data):
        last_end = end
        if ctype in ('tEXt', 'iTXt', 'zTXt'):
            txt = decode_png_text_chunk(ctype, payload)
            if txt and PNG_TOOL_RE.search(txt):
                removed.append(f'{ctype}({txt[:48]})')
                continue
        out.extend(data[start:end])
    if last_end < len(data):
        out.extend(data[last_end:])
    return bytes(out), removed


def read_image_size(data: bytes) -> tuple[int | None, int | None]:
    """纯标准库读取 PNG / JPEG 像素宽高（失败返回 (None, None)）。"""
    if data.startswith(PNG_SIG) and len(data) >= 24:
        w_px, h_px = struct.unpack('>II', data[16:24])
        return w_px, h_px
    if data.startswith(b'\xff\xd8'):
        pos = 2
        n = len(data)
        while pos + 4 < n:
            if data[pos] != 0xFF:
                break
            marker = data[pos + 1]
            pos += 2
            if marker in (0xD8, 0xD9):
                continue
            if pos + 2 > n:
                break
            seg_len = struct.unpack('>H', data[pos:pos + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2) and pos + 7 <= n:
                h_px, w_px = struct.unpack('>HH', data[pos + 3:pos + 7])
                return w_px, h_px
            pos += seg_len
    return None, None


def clean_image_bytes(
    path: str | Path,
    *,
    allow_pillow_jpeg: bool = True,
) -> tuple[bytes, str, int | None, int | None, list[str]]:
    """读取并清洗本地图片，返回 (bytes, ext, w_px, h_px, removed_chunks)。

    - PNG：始终走纯标准库无损块剥离（保留 pHYs DPI、不重编码像素、无需 Pillow）。
    - JPEG：若允许且已装 Pillow 则重存去 EXIF/软件标记；否则纯标准库读取原字节与 SOF 尺寸。
    """
    p = Path(path)
    raw = p.read_bytes()
    ext = p.suffix.lower().lstrip('.')

    if raw.startswith(PNG_SIG) or ext == 'png':
        cleaned, removed = strip_png_tool_chunks(raw)
        w_px, h_px = read_image_size(cleaned)
        return cleaned, 'png', w_px, h_px, removed

    if raw.startswith(b'\xff\xd8') or ext in ('jpg', 'jpeg'):
        if allow_pillow_jpeg and _PILImage is not None:
            try:
                with _PILImage.open(io.BytesIO(raw)) as im:
                    w_px, h_px = im.size
                    buf = io.BytesIO()
                    im.convert('RGB').save(buf, format='JPEG', quality=92)
                    return buf.getvalue(), 'jpeg', w_px, h_px, []
            except Exception:
                pass
        w_px, h_px = read_image_size(raw)
        return raw, 'jpeg', w_px, h_px, []

    w_px, h_px = read_image_size(raw)
    if (w_px is None or h_px is None) and _PILImage is not None:
        try:
            with _PILImage.open(io.BytesIO(raw)) as im:
                w_px, h_px = im.size
        except Exception:
            pass
    return raw, ext or 'png', w_px, h_px, []
