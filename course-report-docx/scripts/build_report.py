#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""课程报告 / 毕业论文 .docx 原生 OOXML 构建器

从结构化 JSON 依托 assets/course-report-template.docx 构建完整的 Word 长文档，
全面使用 Word 原生底层机制（非纯文本假序号）：
  - 封面：原位替换 7 处占位符，完整保留 5x2 浮动信息表与内嵌方正大黑简体
  - 标题：套用模板内置 heading 1/2/3（挂接 numId=1 多级联动编号）+ _Toc 书签
  - 分条列表：动态创建 restarted <w:num> + startOverride=1（1. -> (1) -> (a)）
  - 目录：原生 TOC \\o "1-3" \\h \\z \\u 域 + HYPERLINK + PAGEREF 缓存条目
  - 题注：原生 STYLEREF 1 \\s + 不换行连字符 + SEQ（图/表/公式/代码）+ 隐藏 _Ref 书签
  - 交叉引用：正文 [@fig:id] / [@tbl:id] / [@alg:id] / [@eq:id] / [@sec:id]
              自动编译为原生 { REF _Ref... \\h \\* MERGEFORMAT }（支持 Ctrl+Click 跳转与 F9 重算）
  - 参考文献：原生 word/endnotes.xml 尾注（按首次引用顺序自动编号、五号宋体悬挂缩进、
              节末尾 sectEnd + 阿拉伯数字 decimal + 无分隔横线）；
              重复引用自动编译为 { NOTEREF _Ref... \\h }（支持 Ctrl+Click 跳转）；
              支持 [@cite:k1,k2,k3] 自动合并为 [1-3]（中间尾注 vanish 隐藏）与 [@citesubj:k1] 作主语不上标
  - 算法框：2x1 三线式表格（上下 1.5 磅、无竖线、五号 10.5pt）+ 每框重启 1: 自动行号
  - 反水印：自动剥离嵌入 PNG/JPEG 软件元数据（有 Pillow 时）并清空文档工具水印

用法:
    python build_report.py report.json --out 输出.docx
    python build_report.py report.json --template assets/course-report-template.docx --out 输出.docx

只依赖 Python 3 标准库（若已安装 Pillow 则自动启用图片元数据剥离）。
"""

import argparse
import io
import json
import os
import re
import struct
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

try:
    from PIL import Image
except ImportError:
    Image = None

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
PIC = '{http://schemas.openxmlformats.org/drawingml/2006/picture}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE = SCRIPT_DIR.parent / 'assets' / 'course-report-template.docx'

HDR_PLACEHOLDER = 'XXXXXXX课程报告'
COVER_PLACEHOLDERS = {
    'title': '{{REPORT_TITLE}}',
    'date': '{{DATE}}',
    'name': '{{NAME}}',
    'student_id': '{{STUDENT_ID}}',
    'college': '{{COLLEGE}}',
    'major': '{{MAJOR}}',
    'grade': '{{GRADE}}',
}

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
             'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd',
             'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
             'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind',
             'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl',
             'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps',
             'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
             'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
             'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
             'eastAsianLayout', 'specVanish', 'oMath',
             'ins', 'del', 'moveFrom', 'moveTo', 'rPrChange']

# 行内语法正则：
# - 交叉引用/尾注：[@fig:id] [@tbl:id] [@alg:id] [@eq:id] [@sec:id] [@cite:a,b] [@citesubj:a]
# - 显式转义：\~ \^（输出字面 ~ / ^）
# - 粗体/斜体：**bold** *italic*
# - 显式上下标：^{sup} _{sub}（无歧义，支持复杂下标或数字后下标）
# - 简写上下标：^sup^ 与收窄后的短变量下标 ~sub~（前置 (?<![0-9.]) 防止误吞 5.64~5.84 / F01~F20 等范围波浪号）
INLINE_TOKEN_RE = re.compile(
    r'(\[@(?:fig|tbl|alg|eq|sec|cite|citesubj):[^\]]+\]'
    r'|\\[~^]'
    r'|\*\*[^*\n]+?\*\*'
    r'|\*[^*\n]+?\*'
    r'|\^\{[^}\n]{1,24}\}'
    r'|_\{[^}\n]{1,24}\}'
    r'|\^[A-Za-z0-9_+\-*/,.()α-ωΑ-Ω]{1,12}\^'
    r'|(?<![0-9.])~[A-Za-z0-9_+\-α-ωΑ-Ω]{1,10}(?:,[A-Za-z0-9_+\-α-ωΑ-Ω]{1,4})?~)'
)

LEAD_CHAP_RE = re.compile(r'^第\s*\d+\s*章\s*')
LEAD_SEC_RE = re.compile(r'^\d+(?:\.\d+)+\s*')


# ---------------------------------------------------------------- XML 基础工具
def q(tag, ns=W):
    return ns + tag


def register_ns(raw):
    head = raw[:8000].decode('utf-8', 'ignore')
    for pfx, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        if pfx in ('xml', 'xmlns'):
            continue
        try:
            ET.register_namespace(pfx, uri)
        except (ValueError, TypeError):
            pass


def load_xml(raw):
    register_ns(raw)
    return ET.fromstring(raw)


def serialize_xml(root, orig_raw=None):
    s = ET.tostring(root, encoding='UTF-8', xml_declaration=True).decode('utf-8')
    s = re.sub(r'^<\?xml[^>]*\?>',
               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', s)
    if orig_raw is not None:
        decls = re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"',
                           orig_raw[:8000].decode('utf-8', 'ignore'))
        i = 0
        while True:
            i = s.find('<', i)
            if i < 0:
                break
            if len(s) > i + 1 and s[i + 1] not in '?!':
                break
            i += 1
        if i >= 0:
            tag = s[i:s.find('>', i) + 1]
            add = ''.join(' xmlns:%s="%s"' % (p, u) for p, u in decls
                          if ('xmlns:%s="' % p) not in tag)
            if add:
                fixed = tag[:-1].rstrip() + add + ('/>' if tag.endswith('/>') else '>')
                s = s.replace(tag, fixed, 1)
    return s.encode('utf-8')


def mk(tag, attrs=None, text=None, ns=W):
    el = ET.Element(ns + tag)
    if attrs:
        for k, v in attrs.items():
            if k.startswith('{'):
                el.set(k, str(v))
            else:
                el.set(ns + k, str(v))
    if text is not None:
        el.text = text
    return el


def make_rPr(east='宋体', ascii_font='Times New Roman', sz=24, bold=False,
             italic=False, vert_align=None, vanish=False, rstyle=None,
             hint='eastAsia', color=None, underline=False):
    rPr = mk('rPr')
    if rstyle:
        rPr.append(mk('rStyle', {'val': rstyle}))
    rf_attrs = {}
    if hint:
        rf_attrs['hint'] = hint
    if ascii_font:
        rf_attrs['ascii'] = ascii_font
        rf_attrs['hAnsi'] = ascii_font
        rf_attrs['cs'] = ascii_font
    if east:
        rf_attrs['eastAsia'] = east
    if rf_attrs:
        rPr.append(mk('rFonts', rf_attrs))
    if bold:
        rPr.append(mk('b'))
        rPr.append(mk('bCs'))
    if italic:
        rPr.append(mk('i'))
        rPr.append(mk('iCs'))
    if vanish:
        rPr.append(mk('vanish'))
    if color:
        rPr.append(mk('color', {'val': color}))
    if sz is not None:
        rPr.append(mk('sz', {'val': str(sz)}))
        rPr.append(mk('szCs', {'val': str(sz)}))
    if underline:
        rPr.append(mk('u', {'val': 'single'}))
    if vert_align:
        rPr.append(mk('vertAlign', {'val': vert_align}))
    return rPr


def clone_el(el):
    return ET.fromstring(ET.tostring(el, encoding='utf-8'))


def add_run(p, text, rPr=None):
    r = mk('r')
    if rPr is not None:
        r.append(clone_el(rPr))
    t = mk('t', text=text)
    if text and (text[0].isspace() or text[-1].isspace() or '  ' in text):
        t.set(XML_SPACE, 'preserve')
    r.append(t)
    p.append(r)
    return r


def add_nbhyphen_run(p, rPr=None):
    r = mk('r')
    if rPr is not None:
        cp = clone_el(rPr)
        # 去除 hint="eastAsia"，避免 WPS 在不换行连字符后插入中西文间距（如“图2- 1”）
        rf = cp.find(q('rFonts'))
        if rf is not None:
            rf.attrib.pop(q('hint'), None)
        r.append(cp)
    r.append(mk('noBreakHyphen'))
    p.append(r)


def add_tab_run(p, rPr=None):
    r = mk('r')
    if rPr is not None:
        r.append(clone_el(rPr))
    r.append(mk('tab'))
    p.append(r)


def add_complex_field(p, instr, cached_text, rPr=None, result_rPr=None):
    """按 Word 原生规范以 5 个同级兄弟 <w:r> 生成复杂域（绝不嵌套 <w:r>）。"""
    # 1. begin
    r1 = mk('r')
    if rPr is not None:
        r1.append(clone_el(rPr))
    r1.append(mk('fldChar', {'fldCharType': 'begin'}))
    p.append(r1)
    # 2. instrText
    r2 = mk('r')
    if rPr is not None:
        r2.append(clone_el(rPr))
    it = mk('instrText', text=' ' + instr.strip() + ' ')
    it.set(XML_SPACE, 'preserve')
    r2.append(it)
    p.append(r2)
    # 3. separate
    r3 = mk('r')
    if rPr is not None:
        r3.append(clone_el(rPr))
    r3.append(mk('fldChar', {'fldCharType': 'separate'}))
    p.append(r3)
    # 4. cached display text
    disp_rPr = result_rPr if result_rPr is not None else rPr
    if cached_text:
        add_run(p, cached_text, disp_rPr)
    # 5. end
    r5 = mk('r')
    if rPr is not None:
        r5.append(clone_el(rPr))
    r5.append(mk('fldChar', {'fldCharType': 'end'}))
    p.append(r5)


def replace_across_runs(p, old, new, limit=8):
    cnt = 0
    for _ in range(limit):
        ts = list(p.iter(q('t')))
        if not ts:
            break
        spans, full, pos = [], '', 0
        for t in ts:
            s = t.text or ''
            spans.append((t, pos, pos + len(s)))
            full += s
            pos += len(s)
        i = full.find(old)
        if i < 0:
            break
        j = i + len(old)
        placed = False
        for t, a, b in spans:
            if b <= i or a >= j:
                continue
            seg = t.text or ''
            ls, le = max(a, i) - a, min(b, j) - a
            t.text = seg[:ls] + (new if not placed else '') + seg[le:]
            placed = True
        cnt += 1
    return cnt


def read_image_bytes_and_size(path: Path):
    """读取图片字节与像素宽高；若安装 Pillow 则剥离 PNG/JPEG 软件元数据。"""
    ext = path.suffix.lower()
    if Image is not None and ext in ('.png', '.jpg', '.jpeg'):
        with Image.open(path) as im:
            w_px, h_px = im.size
            buf = io.BytesIO()
            if ext in ('.jpg', '.jpeg'):
                im.convert('RGB').save(buf, format='JPEG', quality=92)
                return buf.getvalue(), 'jpeg', w_px, h_px
            mode = 'RGBA' if im.mode in ('RGBA', 'LA', 'P') else 'RGB'
            im.convert(mode).save(buf, format='PNG', optimize=True)
            return buf.getvalue(), 'png', w_px, h_px

    data = path.read_bytes()
    w_px, h_px = None, None
    if data.startswith(b'\x89PNG\r\n\x1a\n') and len(data) >= 24:
        w_px, h_px = struct.unpack('>II', data[16:24])
        return data, 'png', w_px, h_px
    if data.startswith(b'\xff\xd8'):
        pos = 2
        while pos + 4 < len(data):
            if data[pos] != 0xFF:
                break
            marker = data[pos + 1]
            pos += 2
            if marker in (0xD8, 0xD9):
                continue
            if pos + 2 > len(data):
                break
            seg_len = struct.unpack('>H', data[pos:pos + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2) and pos + 7 <= len(data):
                h_px, w_px = struct.unpack('>HH', data[pos + 3:pos + 7])
                break
            pos += seg_len
        return data, 'jpeg', w_px, h_px
    return data, ext.lstrip('.') or 'png', w_px, h_px


def make_inline_drawing(rid, docpr_id, name, cx_emu, cy_emu):
    """构造标准 DrawingML 嵌入式图片 <w:drawing> 元素。"""
    xml_str = (
        '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        '<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:docPr id="{did}" name="{name}"/>'
        '<wp:cNvGraphicFramePr>'
        '<a:graphicFrameLocks noChangeAspect="1"/>'
        '</wp:cNvGraphicFramePr>'
        '<a:graphic>'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic>'
        '<pic:nvPicPr>'
        '<pic:cNvPr id="{did}" name="{name}"/>'
        '<pic:cNvPicPr/>'
        '</pic:nvPicPr>'
        '<pic:blipFill>'
        '<a:blip r:embed="{rid}"/>'
        '<a:stretch><a:fillRect/></a:stretch>'
        '</pic:blipFill>'
        '<pic:spPr>'
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '</pic:spPr>'
        '</pic:pic>'
        '</a:graphicData>'
        '</a:graphic>'
        '</wp:inline>'
        '</w:drawing>'
    ).format(cx=cx_emu, cy=cy_emu, did=docpr_id, name=name, rid=rid)
    return ET.fromstring(xml_str)


# ---------------------------------------------------------------- 核心构建器
class CourseReportBuilder:
    def __init__(self, template_path: Path, config: dict, base_dir: Path):
        self.template_path = template_path
        self.cfg = config
        self.base_dir = base_dir

        self.bm_counter = 100
        self.docpr_counter = 100
        self.media_counter = 100
        self.new_media = {}       # zip_path -> bytes
        self.new_rels = []        # (rId, type_uri, target)
        self.next_rid_num = 100
        self.extra_extensions = set()

        # 样式内置名 -> styleId
        self.style_ids = {}
        self.char_style_ids = {}

        # Pass 1 登记表
        self.targets = {}         # semantic id -> {'kind', 'bm', 'cached', 'toc_bm'}
        self.toc_entries = []     # [{'level', 'num', 'title', 'toc_bm', 'numbered'}]

        # 模式与分节开关（FB-002：支持 full 5节标准版 / light 2节精简版 / 细粒度开关自由组合）
        raw_mode = str(config.get('mode') or 'full').strip().lower()
        if raw_mode not in ('full', 'light'):
            raise ValueError("mode 仅支持 'full' 或 'light'，收到：%r" % raw_mode)
        self.mode = raw_mode
        default_on = (raw_mode == 'full')
        self.include_abstract = bool(config['include_abstract']) if 'include_abstract' in config else default_on
        self.include_toc = bool(config['include_toc']) if 'include_toc' in config else default_on
        self.include_references = bool(config['include_references']) if 'include_references' in config else default_on

        # 参考文献尾注登记表（按正文首次引用顺序分配；同时支持 dict 与 list[{"id","text"}]）
        self.ref_catalog = {}     # key -> text
        raw_refs = config.get('references')
        if isinstance(raw_refs, dict):
            for k, v in raw_refs.items():
                if str(k).strip() and str(v).strip():
                    self.ref_catalog[str(k).strip()] = str(v).strip()
        elif isinstance(raw_refs, list):
            for item in raw_refs:
                if isinstance(item, dict) and item.get('id') and item.get('text'):
                    self.ref_catalog[str(item['id']).strip()] = str(item['text']).strip()
        self.cited_order = []     # [key1, key2, ...]
        self.cited_info = {}      # key -> {'num': 1, 'en_id': 1, 'bm': '_Ref...'}

        # numbering.xml 动态状态
        self.num_root = None
        self.sublist_abstract_id = None
        self.algo_abstract_id = '1'
        self.next_num_id = 10

        self.warnings = []

    def next_bm_id(self):
        self.bm_counter += 1
        return str(self.bm_counter)

    def make_ref_bm_name(self):
        self.bm_counter += 1
        return '_Ref%09d' % (520000000 + self.bm_counter)

    def make_toc_bm_name(self):
        self.bm_counter += 1
        return '_Toc%09d' % (520000000 + self.bm_counter)

    def alloc_rid(self):
        self.next_rid_num += 1
        return 'rId%d' % self.next_rid_num

    def resolve_path(self, raw):
        p = Path(raw)
        if p.is_absolute():
            return p
        for base in (self.base_dir, Path.cwd()):
            cand = base / p
            if cand.exists():
                return cand
        return self.base_dir / p

    # ---------------- numbering.xml 扩展（重启子列表 & 算法行号）
    def init_numbering(self, num_raw):
        self.num_root = load_xml(num_raw)
        abs_ids = [int(a.get(q('abstractNumId'))) for a in self.num_root.findall(q('abstractNum'))
                   if (a.get(q('abstractNumId')) or '').isdigit()]
        num_ids = [int(n.get(q('numId'))) for n in self.num_root.findall(q('num'))
                   if (n.get(q('numId')) or '').isdigit()]
        self.next_num_id = max(num_ids, default=3) + 1
        new_abs_id = str(max(abs_ids, default=2) + 1)
        self.sublist_abstract_id = new_abs_id

        # 新增 3 级正文分项多级列表：1. -> （1） -> （a）（严格匹配原模板批注 15）
        abs_xml = (
            '<w:abstractNum xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
            ' w:abstractNumId="{aid}">'
            '<w:multiLevelType w:val="multilevel"/>'
            '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            '<w:suff w:val="space"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="840" w:hanging="360"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
            '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:lvl>'
            '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            '<w:suff w:val="space"/><w:lvlText w:val="（%2）"/><w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="1260" w:hanging="420"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
            '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:lvl>'
            '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/>'
            '<w:suff w:val="space"/><w:lvlText w:val="（%3）"/><w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="1680" w:hanging="420"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
            '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:lvl>'
            '</w:abstractNum>'
        ).format(aid=new_abs_id)
        abs_el = ET.fromstring(abs_xml)
        # ECMA-376 要求所有 abstractNum 必须排在第一个 w:num 之前
        children = list(self.num_root)
        first_num_idx = next((i for i, c in enumerate(children) if c.tag == q('num')), len(children))
        self.num_root.insert(first_num_idx, abs_el)

    def alloc_restarted_num(self, abstract_id):
        nid = str(self.next_num_id)
        self.next_num_id += 1
        num_el = mk('num', {'numId': nid})
        num_el.append(mk('abstractNumId', {'val': str(abstract_id)}))
        lo = mk('lvlOverride', {'ilvl': '0'})
        lo.append(mk('startOverride', {'val': '1'}))
        num_el.append(lo)
        self.num_root.append(num_el)
        return nid

    # ---------------- Pass 1：预登记所有标题、图表公式算法编号与书签
    def pass1_index(self):
        for ci, ch in enumerate(self.cfg.get('chapters') or [], 1):
            ch_title = LEAD_CHAP_RE.sub('', str(ch.get('title', '')).strip())
            toc_bm = self.make_toc_bm_name()
            ch['_toc_bm'] = toc_bm
            ch['_clean_title'] = ch_title
            ch['_num'] = ci
            disp_title = (ch_title[0] + '  ' + ch_title[1]) if len(ch_title) == 2 else ch_title
            ch['_disp_title'] = disp_title
            self.toc_entries.append({
                'level': 1, 'num': '第%d章' % ci, 'title': disp_title,
                'toc_bm': toc_bm, 'numbered': True,
            })
            if ch.get('id'):
                ref_bm = self.make_ref_bm_name()
                ch['_ref_bm'] = ref_bm
                self.targets[ch['id']] = {
                    'kind': 'sec', 'bm': ref_bm, 'cached': '第%d章' % ci
                }

            counters = {'图': 0, '表': 0, '公式': 0, '代码': 0}

            def scan_blocks(blocks):
                for b in blocks or []:
                    bt = b.get('type', 'p')
                    if bt == 'figure':
                        counters['图'] += 1
                        num_str = '%d-%d' % (ci, counters['图'])
                        bm = self.make_ref_bm_name()
                        b['_chap'] = ci
                        b['_seq'] = counters['图']
                        b['_bm'] = bm
                        if b.get('id'):
                            self.targets[b['id']] = {
                                'kind': 'fig', 'bm': bm, 'cached': '图' + num_str
                            }
                    elif bt == 'table':
                        counters['表'] += 1
                        num_str = '%d-%d' % (ci, counters['表'])
                        bm = self.make_ref_bm_name()
                        b['_chap'] = ci
                        b['_seq'] = counters['表']
                        b['_bm'] = bm
                        if b.get('id'):
                            self.targets[b['id']] = {
                                'kind': 'tbl', 'bm': bm, 'cached': '表' + num_str
                            }
                    elif bt == 'equation':
                        counters['公式'] += 1
                        num_str = '%d-%d' % (ci, counters['公式'])
                        bm = self.make_ref_bm_name()
                        b['_chap'] = ci
                        b['_seq'] = counters['公式']
                        b['_bm'] = bm
                        if b.get('id'):
                            self.targets[b['id']] = {
                                'kind': 'eq', 'bm': bm, 'cached': num_str
                            }
                    elif bt == 'algorithm':
                        counters['代码'] += 1
                        num_str = '%d-%d' % (ci, counters['代码'])
                        bm = self.make_ref_bm_name()
                        b['_chap'] = ci
                        b['_seq'] = counters['代码']
                        b['_bm'] = bm
                        if b.get('id'):
                            self.targets[b['id']] = {
                                'kind': 'alg', 'bm': bm, 'cached': '算法' + num_str
                            }

            scan_blocks(ch.get('blocks'))
            for si, sec in enumerate(ch.get('sections') or [], 1):
                stitle = LEAD_SEC_RE.sub('', str(sec.get('title', '')).strip())
                s_bm = self.make_toc_bm_name()
                sec['_toc_bm'] = s_bm
                sec['_clean_title'] = stitle
                sec_num = '%d.%d' % (ci, si)
                self.toc_entries.append({
                    'level': 2, 'num': sec_num, 'title': stitle,
                    'toc_bm': s_bm, 'numbered': True,
                })
                if sec.get('id'):
                    s_ref_bm = self.make_ref_bm_name()
                    sec['_ref_bm'] = s_ref_bm
                    self.targets[sec['id']] = {
                        'kind': 'sec', 'bm': s_ref_bm, 'cached': sec_num
                    }
                scan_blocks(sec.get('blocks'))
                for ssi, sub in enumerate(sec.get('subsections') or [], 1):
                    sstitle = LEAD_SEC_RE.sub('', str(sub.get('title', '')).strip())
                    ss_bm = self.make_toc_bm_name()
                    sub['_toc_bm'] = ss_bm
                    sub['_clean_title'] = sstitle
                    sub_num = '%d.%d.%d' % (ci, si, ssi)
                    self.toc_entries.append({
                        'level': 3, 'num': sub_num, 'title': sstitle,
                        'toc_bm': ss_bm, 'numbered': True,
                    })
                    if sub.get('id'):
                        ss_ref_bm = self.make_ref_bm_name()
                        sub['_ref_bm'] = ss_ref_bm
                        self.targets[sub['id']] = {
                            'kind': 'sec', 'bm': ss_ref_bm, 'cached': sub_num
                        }
                    scan_blocks(sub.get('blocks'))

        # 参考文献仅在启用时收入一级目录（无编号）
        if self.include_references:
            self.ref_toc_bm = self.make_toc_bm_name()
            self.toc_entries.append({
                'level': 1, 'num': '', 'title': '参考文献',
                'toc_bm': self.ref_toc_bm, 'numbered': False,
            })
        else:
            self.ref_toc_bm = None
        if self.cfg.get('acknowledgement'):
            self.ack_toc_bm = self.make_toc_bm_name()
            self.toc_entries.append({
                'level': 1, 'num': '', 'title': '致  谢',
                'toc_bm': self.ack_toc_bm, 'numbered': False,
            })
        else:
            self.ack_toc_bm = None

    # ---------------- 行内文本 + 交叉引用 + 尾注渲染
    def emit_citation(self, p, keys, base_sz=24, as_subject=False):
        """原生 Word 尾注引用（首次插 endnoteReference + 书签，重复插 NOTEREF \\h）。

        支持：
          - 单篇：[1]（上标）或作主语 [7]（基线）
          - 两篇：[1,2]
          - 3 篇及以上连续：[1-3]（中间引用设 vanish 隐藏）
        """
        valid_keys = [k.strip() for k in keys if k.strip()]
        if not valid_keys:
            return
        vert = None if as_subject else 'superscript'
        # 所有引用括号/逗号/连字符/编号均设 hint=None（纯 Times New Roman），
        # 避免 hint=eastAsia 在 Word/WPS 下触发中西文间距或字高错位
        brk_rPr = make_rPr(
            east='宋体', ascii_font='Times New Roman', sz=base_sz,
            vert_align=vert, hint=None,
        )

        # 注册每个 key 并记录是否首次出现
        resolved = []
        for k in valid_keys:
            if k not in self.ref_catalog:
                self.warnings.append('引用了未在 references 中定义的文献 key：%s' % k)
                self.ref_catalog[k] = '待补文献：%s' % k
            first = k not in self.cited_info
            if first:
                num = len(self.cited_order) + 1
                self.cited_order.append(k)
                self.cited_info[k] = {
                    'num': num,
                    'en_id': num,       # endnote id 从 1 起（separator=-1, cont=0）
                    'bm': self.make_ref_bm_name(),
                }
            info = self.cited_info[k]
            resolved.append((k, info, first))

        add_run(p, '[', brk_rPr)
        nums = [info['num'] for _, info, _ in resolved]
        is_consecutive_range = (
            len(resolved) >= 3
            and all(nums[i] + 1 == nums[i + 1] for i in range(len(nums) - 1))
        )

        en_ref_style = self.char_style_ids.get('endnote reference')

        def emit_single(info, first, hidden=False):
            if first:
                bm_id = self.next_bm_id()
                p.append(mk('bookmarkStart', {'id': bm_id, 'name': info['bm']}))
                r = mk('r')
                # 上标态同时显式写 vertAlign=superscript + endnote reference 样式，双保险防回退；
                # 作主语态（as_subject）不挂上标样式且显式 baseline，彻底杜绝 Word/WPS 刷域或复制时误翻上标
                rPr = make_rPr(
                    east='宋体', ascii_font='Times New Roman', sz=base_sz,
                    vert_align='baseline' if as_subject else 'superscript',
                    vanish=hidden,
                    rstyle=None if as_subject else en_ref_style,
                    hint=None,
                )
                r.append(rPr)
                r.append(mk('endnoteReference', {'id': str(info['en_id'])}))
                p.append(r)
                p.append(mk('bookmarkEnd', {'id': bm_id}))
            else:
                rPr = make_rPr(
                    east='宋体', ascii_font='Times New Roman', sz=base_sz,
                    vert_align=vert, vanish=hidden, hint=None,
                )
                # NOTEREF \h \* MERGEFORMAT：支持 Ctrl+Click 跳转，按 F9 刷新后仍锁定上标/基线格式
                add_complex_field(
                    p,
                    'NOTEREF %s \\h \\* MERGEFORMAT' % info['bm'],
                    str(info['num']),
                    rPr=rPr,
                )

        if is_consecutive_range:
            emit_single(resolved[0][1], resolved[0][2], hidden=False)
            add_run(p, '-', brk_rPr)
            for _, info, first in resolved[1:-1]:
                emit_single(info, first, hidden=True)
            emit_single(resolved[-1][1], resolved[-1][2], hidden=False)
        else:
            for idx, (_, info, first) in enumerate(resolved):
                if idx > 0:
                    add_run(p, ',', brk_rPr)
                emit_single(info, first, hidden=False)

        add_run(p, ']', brk_rPr)

    def emit_inline(self, p, text, east='宋体', ascii_font='Times New Roman',
                    sz=24, bold=False, italic=False):
        if not text:
            return
        base_rPr = make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=bold, italic=italic)
        for tok in INLINE_TOKEN_RE.split(text):
            if not tok:
                continue
            if tok.startswith('[@') and tok.endswith(']'):
                inner = tok[2:-1]
                kind, payload = inner.split(':', 1)
                if kind == 'cite':
                    self.emit_citation(p, payload.split(','), base_sz=sz, as_subject=False)
                elif kind == 'citesubj':
                    self.emit_citation(p, payload.split(','), base_sz=sz, as_subject=True)
                elif kind in ('fig', 'tbl', 'alg', 'eq', 'sec'):
                    tid = payload.strip()
                    tgt = self.targets.get(tid)
                    if not tgt:
                        self.warnings.append('未找到交叉引用目标：%s' % tok)
                        add_run(p, tok, base_rPr)
                        continue
                    if kind == 'eq':
                        add_run(p, '公式', base_rPr)
                        add_complex_field(
                            p, 'REF %s \\h \\* MERGEFORMAT' % tgt['bm'],
                            tgt['cached'], rPr=base_rPr,
                        )
                    elif kind == 'sec':
                        add_complex_field(
                            p, 'REF %s \\w \\h \\* MERGEFORMAT' % tgt['bm'],
                            tgt['cached'], rPr=base_rPr,
                        )
                    else:
                        add_complex_field(
                            p, 'REF %s \\h \\* MERGEFORMAT' % tgt['bm'],
                            tgt['cached'], rPr=base_rPr,
                        )
                else:
                    add_run(p, tok, base_rPr)
            elif tok in ('\\~', '\\^'):
                add_run(p, tok[1], base_rPr)
            elif tok.startswith('**') and tok.endswith('**') and len(tok) > 4:
                add_run(p, tok[2:-2], make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=True, italic=italic))
            elif tok.startswith('*') and tok.endswith('*') and len(tok) > 2:
                add_run(p, tok[1:-1], make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=bold, italic=True))
            elif tok.startswith('^{') and tok.endswith('}') and len(tok) > 3:
                add_run(p, tok[2:-1], make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=bold, vert_align='superscript', hint=None))
            elif tok.startswith('_{') and tok.endswith('}') and len(tok) > 3:
                add_run(p, tok[2:-1], make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=bold, vert_align='subscript', hint=None))
            elif tok.startswith('^') and tok.endswith('^') and len(tok) > 2:
                add_run(p, tok[1:-1], make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=bold, vert_align='superscript', hint=None))
            elif tok.startswith('~') and tok.endswith('~') and len(tok) > 2:
                add_run(p, tok[1:-1], make_rPr(east=east, ascii_font=ascii_font, sz=sz, bold=bold, vert_align='subscript', hint=None))
            else:
                add_run(p, tok, base_rPr)

    # ---------------- 各类块元素生成
    def build_heading(self, level, title, toc_bm, numbered=True, sz=None, pbb=None, ref_bm=None):
        p = mk('p')
        pPr = mk('pPr')
        sid = self.style_ids['heading %d' % level]
        pPr.append(mk('pStyle', {'val': sid}))
        if pbb is None:
            pbb = (level == 1)
        if pbb:
            pPr.append(mk('pageBreakBefore'))
        if not numbered:
            npr = mk('numPr')
            npr.append(mk('ilvl', {'val': '0'}))
            npr.append(mk('numId', {'val': '0'}))
            pPr.append(npr)

        if level == 1:
            pPr.append(mk('spacing', {
                'before': '249', 'beforeLines': '80',
                'after': '156', 'afterLines': '50',
                'line': '360', 'lineRule': 'auto',
            }))
            if numbered:
                pPr.append(mk('ind', {'left': '643', 'hanging': '643', 'hangingChars': '200'}))
            pPr.append(mk('jc', {'val': 'center'}))
            use_sz = sz if sz is not None else (32 if numbered else 36)
        elif level == 2:
            pPr.append(mk('spacing', {
                'before': '156', 'beforeLines': '50',
                'after': '156', 'afterLines': '50',
                'line': '360', 'lineRule': 'auto',
            }))
            pPr.append(mk('ind', {'left': '1124', 'hanging': '1124', 'hangingChars': '400'}))
            use_sz = sz if sz is not None else 28
        else:
            pPr.append(mk('spacing', {
                'before': '156', 'beforeLines': '50',
                'after': '156', 'afterLines': '50',
                'line': '360', 'lineRule': 'auto',
            }))
            pPr.append(mk('ind', {'left': '964', 'hanging': '964', 'hangingChars': '400'}))
            use_sz = sz if sz is not None else 24

        rPr = make_rPr(east='黑体', ascii_font='黑体', sz=use_sz, bold=True)
        pPr.append(clone_el(rPr))
        p.append(pPr)

        if level == 1 and numbered:
            add_run(p, ' ', rPr)
        bm_id = self.next_bm_id()
        ref_bm_id = self.next_bm_id() if ref_bm else None
        p.append(mk('bookmarkStart', {'id': bm_id, 'name': toc_bm}))
        if ref_bm:
            p.append(mk('bookmarkStart', {'id': ref_bm_id, 'name': ref_bm}))
        add_run(p, title, rPr)
        if ref_bm:
            p.append(mk('bookmarkEnd', {'id': ref_bm_id}))
        p.append(mk('bookmarkEnd', {'id': bm_id}))
        return p

    def build_body_p(self, text, first_line=True):
        p = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
        if first_line:
            pPr.append(mk('ind', {'firstLine': '480', 'firstLineChars': '200'}))
        pPr.append(mk('jc', {'val': 'both'}))
        rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=24)
        pPr.append(clone_el(rPr))
        p.append(pPr)
        self.emit_inline(p, text, east='宋体', ascii_font='Times New Roman', sz=24)
        return p

    def build_list_blocks(self, block):
        """原生重启多级列表（1. -> （1） -> （a））。"""
        nid = self.alloc_restarted_num(self.sublist_abstract_id)
        out = []

        def emit_items(items, ilvl=0):
            ind_map = {0: ('840', '360'), 1: ('1260', '420'), 2: ('1680', '420')}
            left, hang = ind_map.get(ilvl, ('1680', '420'))
            for item in items or []:
                if isinstance(item, str):
                    txt, bold_head, desc, children = item, False, '', []
                else:
                    txt = str(item.get('text', ''))
                    bold_head = bool(item.get('bold', False))
                    desc = str(item.get('detail', ''))
                    children = item.get('items') or []
                p = mk('p')
                pPr = mk('pPr')
                npr = mk('numPr')
                npr.append(mk('ilvl', {'val': str(ilvl)}))
                npr.append(mk('numId', {'val': nid}))
                pPr.append(npr)
                pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
                pPr.append(mk('ind', {'left': left, 'hanging': hang}))
                pPr.append(mk('jc', {'val': 'both'}))
                rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=24, bold=bold_head)
                pPr.append(clone_el(rPr))
                p.append(pPr)
                self.emit_inline(p, txt, east='宋体', ascii_font='Times New Roman', sz=24, bold=bold_head)
                out.append(p)
                if desc:
                    out.append(self.build_body_p(desc))
                if children and ilvl < 2:
                    emit_items(children, ilvl + 1)

        emit_items(block.get('items'), ilvl=0)
        return out

    def build_caption_p(self, label_prefix, seq_tag, chap_num, seq_num, title,
                        bm_name, keep_next=False, sep_spaces=' '):
        """构造统一规范题注：宋体五号 10.5pt、加粗、居中、无缩进 + STYLEREF/SEQ + 隐藏 _Ref 书签。"""
        p = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('pStyle', {'val': self.style_ids['caption']}))
        if keep_next:
            pPr.append(mk('keepNext'))
        pPr.append(mk('jc', {'val': 'center'}))
        cap_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=21, bold=True)
        pPr.append(clone_el(cap_rPr))
        p.append(pPr)

        bm_id = self.next_bm_id()
        p.append(mk('bookmarkStart', {'id': bm_id, 'name': bm_name}))
        add_run(p, label_prefix, cap_rPr)
        add_complex_field(p, 'STYLEREF 1 \\s', str(chap_num), rPr=cap_rPr)
        add_nbhyphen_run(p, cap_rPr)
        add_complex_field(p, 'SEQ %s \\* ARABIC \\s 1' % seq_tag, str(seq_num), rPr=cap_rPr)
        p.append(mk('bookmarkEnd', {'id': bm_id}))
        if title:
            add_run(p, sep_spaces + title, cap_rPr)
        return p

    def build_figure_blocks(self, block):
        out = []
        raw_path = block.get('path', '')
        p_img = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('keepNext'))
        pPr.append(mk('jc', {'val': 'center'}))
        p_img.append(pPr)

        if raw_path:
            fpath = self.resolve_path(raw_path)
            if not fpath.exists():
                raise FileNotFoundError('插图文件不存在：%s' % fpath)
            img_bytes, ext, w_px, h_px = read_image_bytes_and_size(fpath)
            self.media_counter += 1
            media_rel = 'media/report_img_%d.%s' % (self.media_counter, ext)
            self.new_media['word/' + media_rel] = img_bytes
            self.extra_extensions.add(ext)
            rid = self.alloc_rid()
            self.new_rels.append((
                rid,
                'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                media_rel,
            ))

            width_cm = float(block.get('width_cm', 12.0))
            max_h_cm = float(block.get('max_height_cm', 16.0))
            if w_px and h_px:
                height_cm = width_cm * h_px / w_px
                if height_cm > max_h_cm:
                    height_cm = max_h_cm
                    width_cm = height_cm * w_px / h_px
            else:
                height_cm = float(block.get('height_cm', 7.0))

            self.docpr_counter += 1
            r = mk('r')
            r.append(make_inline_drawing(
                rid, self.docpr_counter, '图%d-%d' % (block['_chap'], block['_seq']),
                int(width_cm * 360000), int(height_cm * 360000),
            ))
            p_img.append(r)
        else:
            self.warnings.append('图 %s 未提供 path，已跳过插图实体' % block.get('caption', ''))
        out.append(p_img)

        out.append(self.build_caption_p(
            '图', '图', block['_chap'], block['_seq'],
            str(block.get('caption', '')).strip(), block['_bm'],
            keep_next=False, sep_spaces=' ',
        ))
        return out

    def build_table_blocks(self, block):
        out = []
        out.append(self.build_caption_p(
            '表', '表', block['_chap'], block['_seq'],
            str(block.get('caption', '')).strip(), block['_bm'],
            keep_next=True, sep_spaces=' ',
        ))

        header = block.get('header') or []
        rows = block.get('rows') or []
        ncols = max([len(header)] + [len(r) for r in rows]) if (header or rows) else 1
        widths_cm = block.get('widths_cm')
        if widths_cm and len(widths_cm) == ncols:
            col_twips = [int(float(w) * 566.93) for w in widths_cm]
        else:
            # 正文版心宽 21 - 6 = 15 cm ≈ 8504 缇，留余量 8200 缇均分
            each = 8200 // ncols
            col_twips = [each] * ncols

        aligns = block.get('align') or ['center'] * ncols
        tbl = mk('tbl')
        tblPr = mk('tblPr')
        if 'table grid' in self.style_ids:
            tblPr.append(mk('tblStyle', {'val': self.style_ids['table grid']}))
        tblPr.append(mk('tblW', {'w': str(sum(col_twips)), 'type': 'dxa'}))
        tblPr.append(mk('jc', {'val': 'center'}))
        borders = mk('tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            borders.append(mk(side, {'val': 'single', 'color': 'auto', 'sz': '4', 'space': '0'}))
        tblPr.append(borders)
        tblPr.append(mk('tblLayout', {'type': 'fixed'}))
        mar = mk('tblCellMar')
        mar.append(mk('top', {'w': '40', 'type': 'dxa'}))
        mar.append(mk('left', {'w': '108', 'type': 'dxa'}))
        mar.append(mk('bottom', {'w': '40', 'type': 'dxa'}))
        mar.append(mk('right', {'w': '108', 'type': 'dxa'}))
        tblPr.append(mar)
        tbl.append(tblPr)

        grid = mk('tblGrid')
        for cw in col_twips:
            grid.append(mk('gridCol', {'w': str(cw)}))
        tbl.append(grid)

        def make_row(cells_text, is_header=False):
            tr = mk('tr')
            trPr = mk('trPr')
            trPr.append(mk('cantSplit'))
            if is_header:
                trPr.append(mk('tblHeader'))
            trPr.append(mk('jc', {'val': 'center'}))
            tr.append(trPr)
            for ci in range(ncols):
                tc = mk('tc')
                tcPr = mk('tcPr')
                tcPr.append(mk('tcW', {'w': str(col_twips[ci]), 'type': 'dxa'}))
                tcPr.append(mk('vAlign', {'val': 'center'}))
                tc.append(tcPr)
                p = mk('p')
                pPr = mk('pPr')
                pPr.append(mk('spacing', {'line': '240', 'lineRule': 'auto'}))
                jc_val = 'center' if is_header else aligns[ci]
                pPr.append(mk('jc', {'val': jc_val}))
                c_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=21, bold=is_header)
                pPr.append(clone_el(c_rPr))
                p.append(pPr)
                val = str(cells_text[ci]) if ci < len(cells_text) else ''
                self.emit_inline(p, val, east='宋体', ascii_font='Times New Roman', sz=21, bold=is_header)
                tc.append(p)
                tr.append(tc)
            return tr

        if header:
            tbl.append(make_row(header, is_header=True))
        for row in rows:
            tbl.append(make_row(row, is_header=False))

        out.append(tbl)
        return out

    def build_equation_block(self, block):
        """居中公式 + 右对齐编号（章-序），带 STYLEREF + SEQ 公式 + 隐藏 _Ref 书签。"""
        p = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('pStyle', {'val': self.style_ids['caption']}))
        tabs = mk('tabs')
        tabs.append(mk('tab', {'val': 'center', 'pos': '4252'}))
        tabs.append(mk('tab', {'val': 'right', 'pos': '8504'}))
        pPr.append(tabs)
        pPr.append(mk('spacing', {'before': '120', 'after': '120', 'line': '360', 'lineRule': 'auto'}))
        pPr.append(mk('jc', {'val': 'left'}))
        eq_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=24)
        pPr.append(clone_el(eq_rPr))
        p.append(pPr)

        add_tab_run(p, eq_rPr)
        self.emit_inline(p, str(block.get('text', '')), east='宋体', ascii_font='Times New Roman', sz=24)
        add_tab_run(p, eq_rPr)
        add_run(p, '（', eq_rPr)
        bm_id = self.next_bm_id()
        p.append(mk('bookmarkStart', {'id': bm_id, 'name': block['_bm']}))
        add_complex_field(p, 'STYLEREF 1 \\s', str(block['_chap']), rPr=eq_rPr)
        add_nbhyphen_run(p, eq_rPr)
        add_complex_field(p, 'SEQ 公式 \\* ARABIC \\s 1', str(block['_seq']), rPr=eq_rPr)
        p.append(mk('bookmarkEnd', {'id': bm_id}))
        add_run(p, '）', eq_rPr)
        return [p]

    def build_algorithm_blocks(self, block):
        """算法题注 + 2x1 三线式算法框（五号 10.5pt + 每框重启 1: 自动行号）。"""
        out = []
        out.append(self.build_caption_p(
            '算法', '代码', block['_chap'], block['_seq'],
            str(block.get('caption', '')).strip(), block['_bm'],
            keep_next=True, sep_spaces='  ',
        ))

        nid = self.alloc_restarted_num(self.algo_abstract_id)
        tbl_w = int(float(block.get('width_cm', 13.5)) * 566.93)
        tbl = mk('tbl')
        tblPr = mk('tblPr')
        if 'table grid' in self.style_ids:
            tblPr.append(mk('tblStyle', {'val': self.style_ids['table grid']}))
        tblPr.append(mk('tblW', {'w': str(tbl_w), 'type': 'dxa'}))
        tblPr.append(mk('jc', {'val': 'center'}))
        borders = mk('tblBorders')
        borders.append(mk('top', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        borders.append(mk('left', {'val': 'none', 'color': 'auto', 'sz': '0', 'space': '0'}))
        borders.append(mk('bottom', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        borders.append(mk('right', {'val': 'none', 'color': 'auto', 'sz': '0', 'space': '0'}))
        borders.append(mk('insideH', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        borders.append(mk('insideV', {'val': 'none', 'color': 'auto', 'sz': '0', 'space': '0'}))
        tblPr.append(borders)
        tblPr.append(mk('tblLayout', {'type': 'fixed'}))
        mar = mk('tblCellMar')
        mar.append(mk('top', {'w': '40', 'type': 'dxa'}))
        mar.append(mk('left', {'w': '108', 'type': 'dxa'}))
        mar.append(mk('bottom', {'w': '40', 'type': 'dxa'}))
        mar.append(mk('right', {'w': '108', 'type': 'dxa'}))
        tblPr.append(mar)
        tbl.append(tblPr)
        grid = mk('tblGrid')
        grid.append(mk('gridCol', {'w': str(tbl_w)}))
        tbl.append(grid)

        # Row 0: 算法英文/中文标题行
        tr0 = mk('tr')
        trPr0 = mk('trPr')
        trPr0.append(mk('cantSplit'))
        trPr0.append(mk('trHeight', {'val': '388', 'hRule': 'atLeast'}))
        tr0.append(trPr0)
        tc0 = mk('tc')
        tcPr0 = mk('tcPr')
        tcPr0.append(mk('tcW', {'w': str(tbl_w), 'type': 'dxa'}))
        tcB0 = mk('tcBorders')
        tcB0.append(mk('top', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        tcB0.append(mk('left', {'val': 'nil'}))
        tcB0.append(mk('bottom', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        tcB0.append(mk('right', {'val': 'nil'}))
        tcPr0.append(tcB0)
        tc0.append(tcPr0)
        p0 = mk('p')
        pPr0 = mk('pPr')
        pPr0.append(mk('keepNext'))
        pPr0.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
        pPr0.append(mk('jc', {'val': 'left'}))
        t0_rPr = make_rPr(east='黑体', ascii_font='Calibri', sz=21, bold=True)
        pPr0.append(clone_el(t0_rPr))
        p0.append(pPr0)
        add_run(p0, str(block.get('title') or block.get('caption') or 'Algorithm'), t0_rPr)
        tc0.append(p0)
        tr0.append(tc0)
        tbl.append(tr0)

        # Row 1: INPUT / OUTPUT + 自动编号伪代码行（五号 10.5pt）
        tr1 = mk('tr')
        trPr1 = mk('trPr')
        trPr1.append(mk('cantSplit'))
        tr1.append(trPr1)
        tc1 = mk('tc')
        tcPr1 = mk('tcPr')
        tcPr1.append(mk('tcW', {'w': str(tbl_w), 'type': 'dxa'}))
        tcB1 = mk('tcBorders')
        tcB1.append(mk('top', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        tcB1.append(mk('left', {'val': 'nil'}))
        tcB1.append(mk('bottom', {'val': 'single', 'color': 'auto', 'sz': '12', 'space': '0'}))
        tcB1.append(mk('right', {'val': 'nil'}))
        tcPr1.append(tcB1)
        tc1.append(tcPr1)

        code_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=21)
        code_bold_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=21, bold=True)

        def add_io(prefix, items):
            for idx, line in enumerate(items or []):
                p = mk('p')
                pPr = mk('pPr')
                pPr.append(mk('spacing', {'line': '300', 'lineRule': 'exact'}))
                if idx > 0:
                    pPr.append(mk('ind', {'firstLine': '540', 'firstLineChars': '300'}))
                pPr.append(mk('jc', {'val': 'left'}))
                pPr.append(mk('textAlignment', {'val': 'center'}))
                pPr.append(clone_el(code_rPr))
                p.append(pPr)
                if idx == 0:
                    add_run(p, prefix + '：', code_bold_rPr)
                self.emit_inline(p, str(line), east='宋体', ascii_font='Times New Roman', sz=21)
                tc1.append(p)

        add_io('INPUT', block.get('inputs'))
        add_io('OUTPUT', block.get('outputs'))

        lines = block.get('lines') or []
        if not lines and block.get('code'):
            lines = str(block['code']).splitlines()
        for line in lines:
            p = mk('p')
            pPr = mk('pPr')
            npr = mk('numPr')
            npr.append(mk('ilvl', {'val': '0'}))
            npr.append(mk('numId', {'val': nid}))
            pPr.append(npr)
            pPr.append(mk('spacing', {'line': '300', 'lineRule': 'exact'}))
            pPr.append(mk('ind', {'left': '420', 'hanging': '420'}))
            pPr.append(mk('jc', {'val': 'left'}))
            pPr.append(mk('textAlignment', {'val': 'center'}))
            pPr.append(clone_el(code_rPr))
            p.append(pPr)
            self.emit_inline(p, str(line), east='宋体', ascii_font='Times New Roman', sz=21)
            tc1.append(p)

        if tc1.find(q('p')) is None:
            tc1.append(mk('p'))
        tr1.append(tc1)
        tbl.append(tr1)
        out.append(tbl)
        return out

    def build_theorem_block(self, block):
        p = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
        pPr.append(mk('ind', {'firstLine': '480', 'firstLineChars': '200'}))
        pPr.append(mk('jc', {'val': 'both'}))
        base_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=24)
        pPr.append(clone_el(base_rPr))
        p.append(pPr)
        lbl = str(block.get('label', '定义1')).strip().rstrip('：:')
        add_run(p, lbl, make_rPr(east='宋体', ascii_font='Times New Roman', sz=24, bold=True))
        add_run(p, '：', base_rPr)
        self.emit_inline(p, str(block.get('text', '')), east='宋体', ascii_font='Times New Roman', sz=24)
        return [p]

    def build_blocks(self, blocks):
        out = []
        for b in blocks or []:
            bt = b.get('type', 'p')
            if bt == 'p':
                out.append(self.build_body_p(str(b.get('text', ''))))
            elif bt in ('list', 'numbered_list'):
                out.extend(self.build_list_blocks(b))
            elif bt == 'figure':
                out.extend(self.build_figure_blocks(b))
            elif bt == 'table':
                out.extend(self.build_table_blocks(b))
            elif bt == 'equation':
                out.extend(self.build_equation_block(b))
            elif bt == 'algorithm':
                out.extend(self.build_algorithm_blocks(b))
            elif bt == 'theorem':
                out.extend(self.build_theorem_block(b))
            else:
                raise ValueError('未知的块类型：%s' % bt)
        return out

    # ---------------- Section 2（摘要）与 Section 3（目录）构造
    def build_section2_abstract(self, sect2_pr):
        out = []
        # 中文摘要标题
        p_t = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('pageBreakBefore'))
        pPr.append(mk('spacing', {'before': '249', 'beforeLines': '80', 'after': '156', 'afterLines': '50', 'line': '360', 'lineRule': 'auto'}))
        pPr.append(mk('jc', {'val': 'center'}))
        rPr_t = make_rPr(east='黑体', ascii_font='黑体', sz=36, bold=True)
        pPr.append(clone_el(rPr_t))
        p_t.append(pPr)
        add_run(p_t, '摘    要', rPr_t)
        out.append(p_t)

        # 中文摘要正文（支持单字符串或多段列表）
        abs_zh = self.cfg.get('abstract_zh', '')
        zh_paras = abs_zh if isinstance(abs_zh, list) else [p for p in str(abs_zh).split('\n') if p.strip()]
        for txt in zh_paras:
            out.append(self.build_body_p(txt))

        # 摘要与关键词间空行
        p_sp = mk('p')
        pPr_sp = mk('pPr')
        pPr_sp.append(mk('spacing', {'line': '400', 'lineRule': 'exact'}))
        p_sp.append(pPr_sp)
        out.append(p_sp)

        # 中文关键词（无缩进，固定值 20 磅）
        kw_zh = self.cfg.get('keywords_zh') or []
        kw_zh_str = '；'.join(kw_zh) if isinstance(kw_zh, list) else str(kw_zh)
        p_kw = mk('p')
        pPr_kw = mk('pPr')
        pPr_kw.append(mk('spacing', {'line': '400', 'lineRule': 'exact'}))
        pPr_kw.append(mk('jc', {'val': 'both'}))
        p_kw.append(pPr_kw)
        add_run(p_kw, '关键词', make_rPr(east='黑体', ascii_font='黑体', sz=24, bold=True))
        add_run(p_kw, '：', make_rPr(east='宋体', ascii_font='宋体', sz=24, bold=True))
        add_run(p_kw, kw_zh_str, make_rPr(east='宋体', ascii_font='Times New Roman', sz=24))
        out.append(p_kw)

        # 英文摘要（FB-002：当 abstract_en 与 keywords_en 均为空时自动跳过，不输出空白英文摘要页）
        abs_en = self.cfg.get('abstract_en', '')
        en_paras = [str(p).strip() for p in abs_en if str(p).strip()] if isinstance(abs_en, list) else [p.strip() for p in str(abs_en).split('\n') if p.strip()]
        kw_en = self.cfg.get('keywords_en') or []
        kw_en_str = ', '.join(str(k).strip() for k in kw_en if str(k).strip()) if isinstance(kw_en, list) else str(kw_en).strip()

        if en_paras or kw_en_str:
            p_et = mk('p')
            pPr_et = mk('pPr')
            pPr_et.append(mk('pageBreakBefore'))
            pPr_et.append(mk('spacing', {'before': '249', 'beforeLines': '80', 'after': '156', 'afterLines': '50', 'line': '360', 'lineRule': 'auto'}))
            pPr_et.append(mk('jc', {'val': 'center'}))
            rPr_et = make_rPr(east='Times New Roman', ascii_font='Times New Roman', sz=36, bold=True, hint=None)
            pPr_et.append(clone_el(rPr_et))
            p_et.append(pPr_et)
            add_run(p_et, 'ABSTRACT', rPr_et)
            out.append(p_et)

            rPr_en = make_rPr(east='Times New Roman', ascii_font='Times New Roman', sz=24, hint=None)
            for txt in en_paras:
                p = mk('p')
                pPr = mk('pPr')
                pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
                pPr.append(mk('ind', {'firstLine': '600', 'firstLineChars': '250'}))
                pPr.append(mk('jc', {'val': 'both'}))
                pPr.append(clone_el(rPr_en))
                p.append(pPr)
                add_run(p, txt, rPr_en)
                out.append(p)

            out.append(mk('p'))

            p_ekw = mk('p')
            pPr_ekw = mk('pPr')
            pPr_ekw.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
            pPr_ekw.append(mk('jc', {'val': 'both'}))
            pPr_ekw.append(pPr_ekw)
            add_run(p_ekw, 'Keywords:', make_rPr(east='Times New Roman', ascii_font='Times New Roman', sz=24, bold=True, hint=None))
            add_run(p_ekw, ' ' + kw_en_str, rPr_en)
            out.append(p_ekw)

        # 第 2 节分节段
        p_s2 = mk('p')
        pPr_s2 = mk('pPr')
        pPr_s2.append(clone_el(sect2_pr))
        p_s2.append(pPr_s2)
        out.append(p_s2)
        return out

    def build_section3_toc(self, sect3_pr):
        out = []
        p_t = mk('p')
        pPr = mk('pPr')
        pPr.append(mk('pageBreakBefore'))
        pPr.append(mk('spacing', {'after': '312', 'afterLines': '100', 'line': '360', 'lineRule': 'auto'}))
        pPr.append(mk('jc', {'val': 'center'}))
        rPr_t = make_rPr(east='黑体', ascii_font='黑体', sz=36, bold=True)
        pPr.append(clone_el(rPr_t))
        p_t.append(pPr)
        add_run(p_t, '目    录', rPr_t)
        out.append(p_t)

        toc_rPr = make_rPr(east='宋体', ascii_font='宋体', sz=24)
        hl_sid = self.char_style_ids.get('hyperlink')
        hl_rPr = make_rPr(east='宋体', ascii_font='宋体', sz=24, rstyle=hl_sid)

        for idx, entry in enumerate(self.toc_entries):
            lvl = entry['level']
            p = mk('p')
            pPr = mk('pPr')
            pPr.append(mk('pStyle', {'val': self.style_ids['toc %d' % lvl]}))
            if lvl == 1:
                tabs = mk('tabs')
                if entry['numbered']:
                    tabs.append(mk('tab', {'val': 'left', 'pos': '1050'}))
                tabs.append(mk('tab', {'val': 'right', 'leader': 'dot', 'pos': '8302'}))
                pPr.append(tabs)
                pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
            elif lvl == 2:
                tabs = mk('tabs')
                tabs.append(mk('tab', {'val': 'right', 'leader': 'dot', 'pos': '8302'}))
                pPr.append(tabs)
                pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
            pPr.append(clone_el(toc_rPr))
            p.append(pPr)

            # 第一条前开启外层 TOC 域
            if idx == 0:
                r1 = mk('r')
                r1.append(mk('fldChar', {'fldCharType': 'begin'}))
                p.append(r1)
                r2 = mk('r')
                it = mk('instrText', text=' TOC \\o "1-3" \\h \\z \\u ')
                it.set(XML_SPACE, 'preserve')
                r2.append(it)
                p.append(r2)
                r3 = mk('r')
                r3.append(mk('fldChar', {'fldCharType': 'separate'}))
                p.append(r3)

            # 内层 HYPERLINK 域（点击跳转至对应标题 _Toc 书签）
            r_hb = mk('r')
            r_hb.append(mk('fldChar', {'fldCharType': 'begin'}))
            p.append(r_hb)
            r_hi = mk('r')
            hit = mk('instrText', text=' HYPERLINK \\l "%s" ' % entry['toc_bm'])
            hit.set(XML_SPACE, 'preserve')
            r_hi.append(hit)
            p.append(r_hi)
            r_hs = mk('r')
            r_hs.append(mk('fldChar', {'fldCharType': 'separate'}))
            p.append(r_hs)

            if lvl == 1 and entry['numbered']:
                add_run(p, entry['num'], hl_rPr)
                add_tab_run(p, toc_rPr)
                add_run(p, entry['title'], hl_rPr)
            elif entry['num']:
                add_run(p, entry['num'], hl_rPr)
                add_run(p, ' ' + entry['title'], hl_rPr)
            else:
                add_run(p, entry['title'], hl_rPr)

            add_tab_run(p, toc_rPr)
            add_complex_field(p, 'PAGEREF %s \\h' % entry['toc_bm'], '1', rPr=toc_rPr)

            r_he = mk('r')
            r_he.append(clone_el(toc_rPr))
            r_he.append(mk('fldChar', {'fldCharType': 'end'}))
            p.append(r_he)
            out.append(p)

        # 关闭外层 TOC 域 + 承载第 3 节分节符
        p_end = mk('p')
        pPr_end = mk('pPr')
        pPr_end.append(clone_el(sect3_pr))
        p_end.append(pPr_end)
        if self.toc_entries:
            r_te = mk('r')
            r_te.append(mk('fldChar', {'fldCharType': 'end'}))
            p_end.append(r_te)
        out.append(p_end)
        return out

    # ---------------- 构造 word/endnotes.xml（标准五号宋体悬挂缩进、无分隔横线）
    def build_endnotes_xml(self, orig_raw):
        root = load_xml(orig_raw)
        for ch in list(root):
            root.remove(ch)

        # 空分隔线（separator=-1, continuationSeparator=0，避免与 1..N 文献 ID 冲突）
        for etype, eid in (('separator', '-1'), ('continuationSeparator', '0')):
            en = mk('endnote', {'type': etype, 'id': eid})
            en.append(mk('p'))
            root.append(en)

        en_text_sid = self.style_ids.get('endnote text')
        en_ref_sid = self.char_style_ids.get('endnote reference')
        base_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=21)
        ref_rPr = make_rPr(east='宋体', ascii_font='Times New Roman', sz=21,
                           vert_align='baseline', rstyle=en_ref_sid)

        for key in self.cited_order:
            info = self.cited_info[key]
            text = self.ref_catalog[key]
            en = mk('endnote', {'id': str(info['en_id'])})
            p = mk('p')
            pPr = mk('pPr')
            if en_text_sid:
                pPr.append(mk('pStyle', {'val': en_text_sid}))
            pPr.append(mk('spacing', {'line': '360', 'lineRule': 'auto'}))
            pPr.append(mk('ind', {'left': '420', 'hanging': '420', 'hangingChars': '200'}))
            pPr.append(mk('jc', {'val': 'both'}))
            pPr.append(clone_el(base_rPr))
            p.append(pPr)

            add_run(p, '[', base_rPr)
            r = mk('r')
            r.append(clone_el(ref_rPr))
            r.append(mk('endnoteRef'))
            p.append(r)
            add_run(p, '] ' + text, base_rPr)
            en.append(p)
            root.append(en)

        # 检查 references 中未被正文引用的文献
        uncited = [k for k in self.ref_catalog if k not in self.cited_info]
        if uncited:
            self.warnings.append('以下文献在 JSON 中定义但正文未引用，未写入尾注：%s' % ', '.join(uncited))

        return serialize_xml(root, orig_raw)

    # ---------------- FB-004：封面 5×2 浮动信息表长学号/列宽自适应
    @staticmethod
    def _text_em_width(text: str) -> float:
        w = 0.0
        for ch in str(text):
            if ord(ch) > 127:
                w += 1.0
            elif ch in ' .,;:/-':
                w += 0.35
            else:
                w += 0.56
        return w

    def _adjust_cover_info_table(self, cover_elements, cover_cfg):
        cover_tbl = next((el for el in cover_elements if el.tag == q('tbl')), None)
        if cover_tbl is None:
            return
        grid = cover_tbl.find(q('tblGrid'))
        cols = grid.findall(q('gridCol')) if grid is not None else []
        if len(cols) < 2:
            return
        orig_w2 = int(cols[1].get(q('w')) or 3699)
        tblp = cover_tbl.find(q('tblPr') + '/' + q('tblpPr'))
        orig_x = int(tblp.get(q('tblpX')) or 3310) if tblp is not None else 3310

        sid_text = str(cover_cfg.get('student_id') or '').strip()
        name_text = str(cover_cfg.get('name') or '').strip()
        explicit_col_cm = cover_cfg.get('table_value_col_cm')
        explicit_sid_pt = cover_cfg.get('student_id_pt')

        new_w2 = orig_w2
        if explicit_col_cm is not None:
            new_w2 = max(2800, min(6200, int(round(float(explicit_col_cm) / 2.54 * 1440))))

        sid_em = self._text_em_width(sid_text)
        name_em = self._text_em_width(name_text)
        target_sid_pt = float(explicit_sid_pt) if explicit_sid_pt is not None else None

        # 未显式指定字号时，若学号按默认 14pt 超出单行可用宽度，自动适配字号与适度列宽
        avail = new_w2 - 240
        if target_sid_pt is None and sid_em * 280 > avail:
            # 若未显式锁定列宽，优先在安全上限（8.9 cm ≈ 5046 dxa）内兼顾扩列与温和降字号，力争单行排下、不挂行尾标点
            if explicit_col_cm is None:
                chosen = None
                for cand_pt in (12.0, 11.0, 10.5, 10.0):
                    need_w = int(sid_em * (cand_pt * 20) + 280)
                    if need_w <= 5046:
                        chosen = (cand_pt, max(orig_w2, need_w))
                        break
                if chosen is not None:
                    target_sid_pt, new_w2 = chosen
                else:
                    target_sid_pt = 10.0
                    new_w2 = 5046
            else:
                for cand_pt in (12.0, 11.0, 10.5, 10.0, 9.5):
                    if sid_em * (cand_pt * 20) <= avail:
                        target_sid_pt = cand_pt
                        break
                else:
                    target_sid_pt = 10.0

        # 多人姓名同样在未锁列宽时适度防折行
        if explicit_col_cm is None and name_em * 280 > (new_w2 - 240):
            need_name_w = int(name_em * 280 + 280)
            if need_name_w <= 5046:
                new_w2 = max(new_w2, need_name_w)

        # 应用新列宽并按宽度差左移 tblpX 保持水平居中
        if new_w2 != orig_w2:
            cols[1].set(q('w'), str(new_w2))
            for tr in cover_tbl.findall(q('tr')):
                tcs = tr.findall(q('tc'))
                if len(tcs) >= 2:
                    tcW = tcs[1].find(q('tcPr') + '/' + q('tcW'))
                    if tcW is not None:
                        tcW.set(q('w'), str(new_w2))
            if tblp is not None:
                delta = new_w2 - orig_w2
                new_x = max(1440, orig_x - int(round(delta / 2.0)))
                tblp.set(q('tblpX'), str(new_x))

        # 应用学号行（第 2 行，含“学号”标签）字号
        if target_sid_pt is not None:
            sz_hp = str(int(round(target_sid_pt * 2)))
            for tr in cover_tbl.findall(q('tr')):
                tcs = tr.findall(q('tc'))
                if len(tcs) < 2:
                    continue
                lbl = re.sub(r'[\s\u3000]+', '', ''.join(t.text or '' for t in tcs[0].iter(q('t'))))
                if '学号' not in lbl:
                    continue
                for p in tcs[1].findall(q('p')):
                    pPr = p.find(q('pPr'))
                    if pPr is not None:
                        pr_rpr = pPr.find(q('rPr'))
                        if pr_rpr is not None:
                            for stag in ('sz', 'szCs'):
                                el = pr_rpr.find(q(stag))
                                if el is not None:
                                    el.set(q('val'), sz_hp)
                    for r in p.findall(q('r')):
                        rPr = r.find(q('rPr'))
                        if rPr is None:
                            rPr = mk('rPr')
                            r.insert(0, rPr)
                        for stag in ('sz', 'szCs'):
                            el = rPr.find(q(stag))
                            if el is None:
                                el = mk(stag)
                                rPr.append(el)
                            el.set(q('val'), sz_hp)
                        r_order = {q(t): i for i, t in enumerate(RPR_ORDER)}
                        rPr[:] = sorted(list(rPr), key=lambda el: r_order.get(el.tag, 999))
                break

    # ---------------- 主构建流程
    def build(self, out_path: Path):
        with zipfile.ZipFile(self.template_path, 'r') as zin:
            names = zin.namelist()
            # 1. 解析样式内置名，并固化 toc 1/2/3 的 1.5 倍行距与小四 12pt（确保 Word 更新目录后不丢失）
            st_raw = zin.read('word/styles.xml')
            st_root = load_xml(st_raw)
            for st in st_root.findall(q('style')):
                sid = st.get(q('styleId'))
                nm = st.find(q('name'))
                if nm is None:
                    continue
                key = (nm.get(q('val')) or '').strip().lower()
                stype = st.get(q('type')) or 'paragraph'
                if stype in ('paragraph', 'table') and key not in self.style_ids:
                    self.style_ids[key] = sid
                elif stype == 'character' and key not in self.char_style_ids:
                    self.char_style_ids[key] = sid
                if stype == 'paragraph' and key in ('toc 1', 'toc 2', 'toc 3'):
                    pPr = st.find(q('pPr'))
                    if pPr is None:
                        pPr = mk('pPr')
                        st.append(pPr)
                    sp = pPr.find(q('spacing'))
                    if sp is None:
                        sp = mk('spacing')
                        pPr.append(sp)
                    sp.set(q('line'), '360')
                    sp.set(q('lineRule'), 'auto')
                    # 按 ECMA-376 重排 pPr 子元素
                    order_map = {q(t): i for i, t in enumerate(PPR_ORDER)}
                    pPr[:] = sorted(list(pPr), key=lambda el: order_map.get(el.tag, 999))
                    rPr = st.find(q('rPr'))
                    if rPr is None:
                        rPr = mk('rPr')
                        st.append(rPr)
                    rf = rPr.find(q('rFonts'))
                    if rf is None:
                        rf = mk('rFonts')
                        rPr.insert(0, rf)
                    rf.set(q('ascii'), 'Times New Roman')
                    rf.set(q('hAnsi'), 'Times New Roman')
                    rf.set(q('eastAsia'), '宋体')
                    rf.set(q('cs'), 'Times New Roman')
                    for stag in ('sz', 'szCs'):
                        sz_el = rPr.find(q(stag))
                        if sz_el is None:
                            sz_el = mk(stag)
                            rPr.append(sz_el)
                        sz_el.set(q('val'), '24')
                    r_order = {q(t): i for i, t in enumerate(RPR_ORDER)}
                    rPr[:] = sorted(list(rPr), key=lambda el: r_order.get(el.tag, 999))

            # 2. 解析现有 document.xml.rels 最大 rId
            rels_raw = zin.read('word/_rels/document.xml.rels')
            rels_root = load_xml(rels_raw)
            rid_nums = [int(m.group(1)) for rel in rels_root
                        for m in [re.match(r'^rId(\d+)$', rel.get('Id', ''))] if m]
            self.next_rid_num = max(rid_nums, default=50) + 1

            # 3. 初始化 numbering.xml
            self.init_numbering(zin.read('word/numbering.xml'))

            # 4. 读取原模板 document.xml，提取封面全部元素与 5 个 sectPr
            doc_raw = zin.read('word/document.xml')
            doc_root = load_xml(doc_raw)
            body = doc_root.find(q('body'))

            orig_sects = list(doc_root.iter(q('sectPr')))
            assert len(orig_sects) >= 5, '模板分节数不足 5 节'
            sect2_pr = clone_el(orig_sects[1])
            sect3_pr = clone_el(orig_sects[2])
            sect4_pr = clone_el(orig_sects[3])
            sect5_pr = clone_el(orig_sects[4])

            # 确保第 4 节 sectPr 有 decimal 尾注编号
            en_pr = sect4_pr.find(q('endnotePr'))
            if en_pr is None:
                en_pr = mk('endnotePr')
                # 插在 headerReference / footerReference 之后
                ins_idx = 0
                for idx, ch in enumerate(sect4_pr):
                    if ch.tag in (q('headerReference'), q('footerReference')):
                        ins_idx = idx + 1
                sect4_pr.insert(ins_idx, en_pr)
            if en_pr.find(q('numFmt')) is None:
                en_pr.append(mk('numFmt', {'val': 'decimal'}))

            # 保留封面区（至第 1 个承载 sectPr 的元素为止）
            cover_elements = []
            for el in list(body):
                cover_elements.append(el)
                if el.find(q('pPr') + '/' + q('sectPr')) is not None:
                    break

            # 填充封面 7 个占位符（原位跨 run 替换，不碰表格结构）
            cover_cfg = self.cfg.get('cover') or {}
            for el in cover_elements:
                for p in ([el] if el.tag == q('p') else list(el.iter(q('p')))):
                    for key, ph in COVER_PLACEHOLDERS.items():
                        val = cover_cfg.get(key)
                        if val is not None and str(val) != '':
                            replace_across_runs(p, ph, str(val))

            # FB-004：多人小组封面长学号/多姓名自适应（支持显式 student_id_pt / table_value_col_cm 或超长自动适配）
            self._adjust_cover_info_table(cover_elements, cover_cfg)

            # 可选替换封面校徽图片
            logo_raw_path = cover_cfg.get('logo_path')
            if logo_raw_path:
                lp = self.resolve_path(logo_raw_path)
                if lp.exists():
                    img_bytes, ext, _, _ = read_image_bytes_and_size(lp)
                    self.media_counter += 1
                    media_rel = 'media/cover_logo_%d.%s' % (self.media_counter, ext)
                    self.new_media['word/' + media_rel] = img_bytes
                    self.extra_extensions.add(ext)
                    rid = self.alloc_rid()
                    self.new_rels.append((
                        rid,
                        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                        media_rel,
                    ))
                    for blip in cover_elements[0].iter(q('blip', A)):
                        blip.set(q('embed', R), rid)

            # Pass 1 预建编号与书签索引
            self.pass1_index()

            # Pass 2 组装新的 body（FB-002：按开关动态组装 2/3/4/5 节）
            new_body_children = list(cover_elements)
            if self.include_abstract:
                new_body_children.extend(self.build_section2_abstract(sect2_pr))
            if self.include_toc:
                new_body_children.extend(self.build_section3_toc(sect3_pr))

            # 正文各章（先渲染正文，以便确认是否实际引用了尾注）
            chapter_blocks = []
            for ch in self.cfg.get('chapters') or []:
                chapter_blocks.append(self.build_heading(1, ch['_disp_title'], ch['_toc_bm'], numbered=True, ref_bm=ch.get('_ref_bm')))
                chapter_blocks.extend(self.build_blocks(ch.get('blocks')))
                for sec in ch.get('sections') or []:
                    chapter_blocks.append(self.build_heading(2, sec['_clean_title'], sec['_toc_bm'], numbered=True, ref_bm=sec.get('_ref_bm')))
                    chapter_blocks.extend(self.build_blocks(sec.get('blocks')))
                    for sub in sec.get('subsections') or []:
                        chapter_blocks.append(self.build_heading(3, sub['_clean_title'], sub['_toc_bm'], numbered=True, ref_bm=sub.get('_ref_bm')))
                        chapter_blocks.extend(self.build_blocks(sub.get('blocks')))
            new_body_children.extend(chapter_blocks)

            # 若正文实际引用了尾注，自动确保输出参考文献与承载 sectEnd 的末节
            emit_refs = self.include_references or bool(self.cited_order)
            ack_list = self.cfg.get('acknowledgement') or []
            if emit_refs or ack_list:
                if emit_refs:
                    ref_bm = self.ref_toc_bm or self.make_toc_bm_name()
                    new_body_children.append(self.build_heading(1, '参考文献', ref_bm, numbered=False, sz=36, pbb=True))
                p_s4 = mk('p')
                pPr_s4 = mk('pPr')
                pPr_s4.append(sect4_pr)
                p_s4.append(pPr_s4)
                new_body_children.append(p_s4)

                # 末节（可选致谢，否则留空段承载 sectEnd 尾注）+ 最终 sectPr
                if ack_list:
                    pg_mar = sect5_pr.find(q('pgMar'))
                    if pg_mar is not None:
                        pg_mar.set(q('top'), '1418')
                        pg_mar.set(q('bottom'), '1418')
                        pg_mar.set(q('left'), '1701')
                        pg_mar.set(q('right'), '1701')
                    new_body_children.append(self.build_heading(1, '致  谢', self.ack_toc_bm, numbered=False, sz=36, pbb=True))
                    for txt in ack_list:
                        new_body_children.append(self.build_body_p(str(txt)))
                else:
                    new_body_children.append(mk('p'))
                new_body_children.append(sect5_pr)
            else:
                # 精简无尾注模式（如 2 节封面+正文 或 3 节封面+摘要+正文）：正文节直接作为 body 末尾 sectPr
                new_body_children.append(sect4_pr)

            for el in list(body):
                body.remove(el)
            for el in new_body_children:
                body.append(el)

            # 5. 更新各个 XML 部件
            replace = {}
            drop = {n for n in names if re.match(r'word/comments.*\.xml$', n) or n == 'word/people.xml'}

            replace['word/document.xml'] = serialize_xml(doc_root, doc_raw)
            replace['word/styles.xml'] = serialize_xml(st_root, st_raw)
            replace['word/numbering.xml'] = serialize_xml(self.num_root, zin.read('word/numbering.xml'))
            replace['word/endnotes.xml'] = self.build_endnotes_xml(zin.read('word/endnotes.xml'))

            # 页眉 & 目录页脚
            course_name = str(self.cfg.get('course') or HDR_PLACEHOLDER)
            for hn in [x for x in names if re.match(r'word/(header|footer)\d*\.xml$', x)]:
                raw_h = zin.read(hn)
                hroot = load_xml(raw_h)
                for p in hroot.iter(q('p')):
                    replace_across_runs(p, HDR_PLACEHOLDER, course_name)
                    if 'header2' in hn or 'footer3' in hn:
                        for r in p.iter(q('r')):
                            if r.find(q('t')) is None:
                                continue
                            rPr = r.find(q('rPr'))
                            if rPr is None:
                                rPr = mk('rPr')
                                r.insert(0, rPr)
                            rf = rPr.find(q('rFonts'))
                            if rf is None:
                                rf = mk('rFonts')
                                rPr.insert(0, rf)
                            rf.set(q('ascii'), 'Times New Roman')
                            rf.set(q('hAnsi'), 'Times New Roman')
                            if 'header2' in hn:
                                rf.set(q('eastAsia'), '宋体')
                replace[hn] = serialize_xml(hroot, raw_h)

            # settings.xml：确保 updateFields=true 且 endnotePr separator id=-1/0 + pos=sectEnd
            st_raw = zin.read('word/settings.xml')
            sroot = load_xml(st_raw)
            en_s = sroot.find(q('endnotePr'))
            if en_s is not None:
                for ch in list(en_s):
                    en_s.remove(ch)
                en_s.append(mk('pos', {'val': 'sectEnd'}))
                en_s.append(mk('endnote', {'id': '-1'}))
                en_s.append(mk('endnote', {'id': '0'}))
            if sroot.find(q('updateFields')) is None:
                uf = mk('updateFields', {'val': 'true'})
                children = list(sroot)
                ins_pos = next((i for i, c in enumerate(children)
                                if c.tag in (q('footnotePr'), q('endnotePr'), q('compat'))),
                               len(children))
                sroot.insert(ins_pos, uf)
            replace['word/settings.xml'] = serialize_xml(sroot, st_raw)

            # document.xml.rels：删批注与 people 关系，追加新增图片关系
            for rel in list(rels_root):
                tgt = rel.get('Target') or ''
                if 'comments' in tgt or 'people.xml' in tgt:
                    rels_root.remove(rel)
            rel_ns = rels_root.tag.split('}')[0] + '}' if '}' in rels_root.tag else ''
            for rid, rtype, tgt in self.new_rels:
                el = ET.Element(rel_ns + 'Relationship')
                el.set('Id', rid)
                el.set('Type', rtype)
                el.set('Target', tgt)
                rels_root.append(el)
            replace['word/_rels/document.xml.rels'] = serialize_xml(rels_root, rels_raw)

            # [Content_Types].xml：删批注 Override，补缺省图片扩展名
            ct_raw = zin.read('[Content_Types].xml')
            ct_root = load_xml(ct_raw)
            ct_ns = ct_root.tag.split('}')[0] + '}' if '}' in ct_root.tag else ''
            existing_exts = set()
            for el in list(ct_root):
                local = el.tag.split('}')[-1]
                if local == 'Override' and (el.get('PartName') or '').lstrip('/') in drop:
                    ct_root.remove(el)
                elif local == 'Default':
                    existing_exts.add((el.get('Extension') or '').lower())
            mime_map = {'png': 'image/png', 'jpeg': 'image/jpeg', 'jpg': 'image/jpeg'}
            for ext in self.extra_extensions:
                if ext not in existing_exts and ext in mime_map:
                    el = ET.Element(ct_ns + 'Default')
                    el.set('Extension', ext)
                    el.set('ContentType', mime_map[ext])
                    ct_root.insert(0, el)
            replace['[Content_Types].xml'] = serialize_xml(ct_root, ct_raw)

            # 清理 docProps/core.xml & app.xml（去除模板历史作者与 WPS 工具标识）
            if 'docProps/core.xml' in names:
                c_raw = zin.read('docProps/core.xml')
                c_root = load_xml(c_raw)
                author = str(cover_cfg.get('name') or '')
                for el in c_root:
                    local = el.tag.split('}')[-1]
                    if local == 'description':
                        el.text = ''
                    elif local in ('creator', 'lastModifiedBy'):
                        el.text = author
                    elif local == 'title':
                        el.text = str(cover_cfg.get('title') or '')
                replace['docProps/core.xml'] = serialize_xml(c_root, c_raw)
            if 'docProps/app.xml' in names:
                a_raw = zin.read('docProps/app.xml')
                a_root = load_xml(a_raw)
                for el in a_root:
                    if el.tag.split('}')[-1] == 'Application':
                        el.text = 'Microsoft Office Word'
                replace['docProps/app.xml'] = serialize_xml(a_root, a_raw)

            # 写出最终 .docx
            out_path.parent.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename in drop:
                        continue
                    data = replace.get(item.filename)
                    if data is None:
                        data = zin.read(item.filename)
                    zout.writestr(item, data)
                for mpath, mbytes in self.new_media.items():
                    zout.writestr(mpath, mbytes)

        return {
            'mode': self.mode,
            'sections': len(list(doc_root.iter(q('sectPr')))),
            'chapters': len(self.cfg.get('chapters') or []),
            'toc_entries': len(self.toc_entries) if self.include_toc else 0,
            'targets': len(self.targets),
            'endnotes': len(self.cited_order),
            'images': len(self.new_media),
            'warnings': self.warnings,
        }


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    parser = argparse.ArgumentParser(description='从 JSON 构建原生 OOXML 课程报告 .docx')
    parser.add_argument('config', help='JSON 内容配置文件路径')
    parser.add_argument('--template', default=str(DEFAULT_TEMPLATE), help='源模板 .docx 路径')
    parser.add_argument('--out', required=True, help='输出 .docx 路径')
    args = parser.parse_args()

    cfg_path = Path(args.config).resolve()
    config = json.loads(cfg_path.read_text(encoding='utf-8'))
    tpl_path = Path(args.template).resolve()
    out_path = Path(args.out).resolve()

    builder = CourseReportBuilder(tpl_path, config, cfg_path.parent)
    stats = builder.build(out_path)
    print('已生成课程报告：%s' % out_path)
    print('  模式 / 分节数       : %s / %d 节' % (stats['mode'], stats['sections']))
    print('  章节数 / 目录条目数 : %d / %d' % (stats['chapters'], stats['toc_entries']))
    print('  可交叉引用目标数    : %d（图/表/公式/算法/章节）' % stats['targets'])
    print('  原生尾注参考文献数  : %d' % stats['endnotes'])
    print('  嵌入插图数          : %d' % stats['images'])
    for w in stats['warnings']:
        print('  [WARN] %s' % w)
    print('\n下一步建议：')
    print('  1. 刷新真实目录页码与全部域（Windows 本机已装 Word）：')
    print('     powershell -ExecutionPolicy Bypass -File scripts/render_check.ps1 -Path "%s" -UpdateFields' % out_path)
    print('  2. XML 格式与反水印自检：')
    print('     python scripts/check_report.py "%s"' % out_path)


if __name__ == '__main__':
    main()
