#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""课程报告 / 毕业论文 .docx 格式、反水印与轻量文风自检（v1.5）

用法:
    python check_report.py 报告.docx [--mode auto|full|light]

只依赖 Python 3 标准库（zipfile + xml.etree）。
输出 PASS / WARN / FAIL 三类结果，退出码：0 = 无 FAIL；1 = 存在 FAIL。
"""

import argparse
import sys
import os
import re
import struct
import zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'

# ---------------------------------------------------------------- 规范常量
A4_W, A4_H = 11906, 16838
BODY_MARGIN_TB, BODY_MARGIN_LR = 1418, 1701
FRONT_MARGIN_TB, FRONT_MARGIN_LR = 1440, 1797
HDR_DIST, FTR_DIST = 850, 992
TOL = 6
SZ_BODY = 24
SZ_CAPTION = 21
LINE_1_5 = 360
LINE_1_0 = 240
FIRST_LINE_CHARS = 200
FIRST_LINE_TWIP = (420, 480)
TBL_BORDER_SZ = 4
ALGO_BORDER_SZ = 12
HDR_BORDER_SZ = 6
EXPECTED_SECTIONS = 5
PLACEHOLDERS = [
    'XXXXXXX课程报告', '20XX级', 'XXXXXXXXXXXX', 'XXXXXX',
    '{{REPORT_TITLE}}', '{{DATE}}', '{{NAME}}', '{{STUDENT_ID}}',
    '{{COLLEGE}}', '{{MAJOR}}', '{{GRADE}}',
]
RED = {'ff0000'}
CAPTION_SEQS = {'SEQ 图': '图', 'SEQ 表': '表', 'SEQ 代码': '算法'}
MIN_BODY_LEN = 20
TOL_IND = 20

CAPTION_STYLE_NAME = 'caption'
HEADING_LEVELS = (0, 1, 2)
HEADING_NAMES = {0: '标题1', 1: '标题2', 2: '标题3'}
THEME_FONTS = {'majorEastAsia', 'minorEastAsia', 'majorHAnsi', 'minorHAnsi',
               'majorBidi', 'minorBidi'}

HEADING_SPEC = {
    0: {'sz': 32, 'font': '黑体', 'jc': 'center', 'pbb': True,
        'ind_left': 643, 'ind_hanging': 643, 'hanging_chars': 200},
    1: {'sz': 28, 'font': '黑体', 'jc': None, 'pbb': False,
        'ind_left': 1124, 'ind_hanging': 1124, 'hanging_chars': 400},
    2: {'sz': 24, 'font': '黑体', 'jc': None, 'pbb': False,
        'ind_left': 964, 'ind_hanging': 964, 'hanging_chars': 400},
}
UNNUMBERED_HEADING_SZ = (32, 36)

NUMBERING_EXPECT = {0: '第%1章', 1: '%1.%2', 2: '%1.%2.%3'}

TOC_ENTRY_SZ = 24
TOC_RIGHT_TAB = {1: 8302, 2: 8302, 3: 8296}
TOC_L1_LEFT_TAB = 1050
TOC_IND_LEFT = {1: 0, 2: 420, 3: 840}
TOC_NAME_RE = re.compile(r'^toc\s*([123])$', re.I)
TOC_L1_NUM_RE = re.compile(r'^第\s*\d+\s*章')

META_WATERMARK_RE = re.compile(
    r'(模板生成|python-docx|pandoc|typora|chatgpt|claude|deepseek|kimi|gemini|ai\s*生成|lab-report)',
    re.I,
)
PNG_TOOL_RE = re.compile(
    r'(matplotlib|graphviz|mermaid|pillow|python|dall-e|midjourney)',
    re.I,
)
INVISIBLE_CHARS = {
    '\u200b': 'U+200B', '\u200c': 'U+200C', '\u200d': 'U+200D',
    '\ufeff': 'U+FEFF', '\u202f': 'U+202F', '\u2060': 'U+2060',
}
PROMPT_LEAK_RE = re.compile(r'(【写作提示】|【待补】|\[(?:FIX|EXT|REF)(?:-\d+)?\]|\bTODO\b)')
MD_SYNTAX_RE = re.compile(r'(\*\*[^*\n]{2,40}\*\*|^\s*#{1,4}\s+\S)', re.M)
FORBIDDEN_FIG_PHRASE_RE = re.compile(r'(如上图|如下图|见上图|见下图)')
REF_FIELD_RE = re.compile(r'\b(REF|NOTEREF)\s+([A-Za-z0-9_]+)(.*)')

# 文风与排版轻量自检正则（仅触发 WARN 提示人工复核，绝不设为 FAIL）
PANGU_L_SPACED_RE = re.compile(r'[\u4e00-\u9fff][ \t]+(?:[A-Za-z]{2,}|\d+)')
PANGU_R_SPACED_RE = re.compile(r'(?:[A-Za-z]{2,}|\d+)[ \t]+[\u4e00-\u9fff]')
PANGU_L_TIGHT_RE = re.compile(r'[\u4e00-\u9fff](?:[A-Za-z]{2,}|\d+)')
PANGU_R_TIGHT_RE = re.compile(r'(?:[A-Za-z]{2,}|\d+)[\u4e00-\u9fff]')
LEAD_ITEM_PREFIX_RE = re.compile(
    r'^(?:(?:定义|定理|引理|推论|例)\s*\d+(?:\.\d+)*|（?\d+）?\.?|[a-zA-Z]\.)[ \t]+'
)
PAREN_EXPL_RE = re.compile(r'（[^（）]{2,}）|\([^()]{3,}\)')
NESTED_PAREN_RE = re.compile(r'（[^（）]*（|\([^()]*[\u4e00-\u9fff][^()]*\(')
ZH_ASCII_PAREN_RE = re.compile(r'\([^()]*[\u4e00-\u9fff][^()]*\)')
ELLIPSIS_ASCII_RE = re.compile(r'(?<!\.)\.{3}(?!\.)')
SINGLE_EMDASH_RE = re.compile(r'(?<!—)—(?!—)')
AI_ZH_CLICHE_RE = re.compile(
    r'(?:值得注意的是|不可否认的是|综上所述|总而言之|毫不夸张地说|毋庸置疑|显而易见的是'
    r'|这充分说明了|充分彰显了|彰显了|标志着[^，。；]{0,12}新时代|具有深远意义'
    r'|底层逻辑|抓手|赋能|完全咬合|严丝合缝|机遇与挑战并存'
    r'|为下一章奠定了(?:坚实)?基础|本(?:章|节)将首先介绍)'
)
AI_EN_STRONG_RE = re.compile(
    r'\b(?:delve|delves|delving|underscore|underscores|underscoring|tapestry'
    r'|pivotal|testament|showcase|showcases|showcasing|unparalleled|groundbreaking)\b',
    re.I,
)
AI_EN_SOFT_RE = re.compile(
    r'\b(?:intricate|foster|fosters|fostering|landscape|paramount'
    r'|meticulous|meticulously|realm|seamlessly|transformative|revolutionize)\b',
    re.I,
)


def scan_png_text(data):
    if not data.startswith(b'\x89PNG\r\n\x1a\n'):
        return []
    hits = []
    pos = 8
    while pos + 8 <= len(data):
        length = struct.unpack('>I', data[pos:pos + 4])[0]
        ctype = data[pos + 4:pos + 8].decode('ascii', 'replace')
        payload = data[pos + 8:pos + 8 + length]
        if ctype in ('tEXt', 'iTXt'):
            hits.append(payload.decode('utf-8', 'replace').replace('\x00', ': '))
        elif ctype == 'zTXt':
            hits.append(payload[:80].decode('latin1', 'replace'))
        pos += 12 + length
    return hits


class Report:
    def __init__(self):
        self.rows = []

    def _add(self, level, group, name, detail=''):
        self.rows.append((level, group, name, detail))

    def ok(self, g, n, d=''):
        self._add('PASS', g, n, d)

    def warn(self, g, n, d=''):
        self._add('WARN', g, n, d)

    def fail(self, g, n, d=''):
        self._add('FAIL', g, n, d)

    def render(self):
        icon = {'PASS': '[PASS]', 'WARN': '[WARN]', 'FAIL': '[FAIL]'}
        group = None
        for level, g, n, d in self.rows:
            if g != group:
                group = g
                print('\n== %s ==' % g)
            line = '  %s %s' % (icon[level], n)
            if d:
                line += '   ->  %s' % d
            print(line)
        c = {}
        for level, _, _, _ in self.rows:
            c[level] = c.get(level, 0) + 1
        fails = c.get('FAIL', 0)
        print('\n' + '-' * 64)
        print('合计 %d 项：PASS %d  WARN %d  FAIL %d'
              % (len(self.rows), c.get('PASS', 0), c.get('WARN', 0), fails))
        if fails:
            print('存在未通过的硬性格式要求，请先修正 FAIL 项再交付。')
        else:
            print('未发现硬性格式问题。')
        return fails


# ---------------------------------------------------------------- 取值辅助
def to_int(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def ival(el, attr='val', default=None):
    if el is None:
        return default
    v = el.get(W + attr) or el.get(attr)
    return to_int(v) if v is not None else default


def pr(p):
    return p.find(W + 'pPr')


def pstyle(p):
    pPr = pr(p)
    if pPr is None:
        return None
    s = pPr.find(W + 'pStyle')
    return s.get(W + 'val') if s is not None else None


def ptext(p):
    return ''.join(t.text or '' for t in p.iter(W + 't'))


def field_instrs(p):
    """按 fldChar 嵌套栈提取段落内每条完整域指令（兼容 Word 拆分中文/西文 instrText 跑道）及 fldSimple。"""
    out = []
    stack = []
    for el in p.iter():
        if el.tag == W + 'fldSimple':
            ins = re.sub(r'\s+', ' ', (el.get(W + 'instr') or '')).strip()
            if ins:
                out.append(ins)
        elif el.tag == W + 'fldChar':
            ft = el.get(W + 'fldCharType')
            if ft == 'begin':
                stack.append({'parts': [], 'in_instr': True})
            elif ft == 'separate':
                if stack:
                    stack[-1]['in_instr'] = False
            elif ft == 'end':
                if stack:
                    cur = stack.pop()
                    ins = re.sub(r'\s+', ' ', ''.join(cur['parts'])).strip()
                    if ins:
                        out.append(ins)
        elif el.tag == W + 'instrText':
            if stack and stack[-1]['in_instr']:
                stack[-1]['parts'].append(el.text or '')
    # 跨段域（如 TOC 域在首段 begin+separate、末段 end）：冲刷未闭合栈项
    for cur in stack:
        ins = re.sub(r'\s+', ' ', ''.join(cur['parts'])).strip()
        if ins:
            out.append(ins)
    # 兜底：若存在孤立 instrText（无 fldChar）
    if not out:
        raw = re.sub(r'\s+', ' ', ''.join(t.text or '' for t in p.iter(W + 'instrText'))).strip()
        if raw:
            out.append(raw)
    return out


def instr_text(p):
    return ' | '.join(field_instrs(p))


def has_tag(root, tag):
    for _ in root.iter(W + tag):
        return True
    return False


def body_blocks(body):
    out = []
    for el in body:
        if el.tag == W + 'sdt':
            sc = el.find(W + 'sdtContent')
            if sc is not None:
                out.extend(body_blocks(sc))
            continue
        out.append(el)
    return out


def iter_txbx_paragraphs(root):
    """遍历文本框内段落，跳过 mc:Fallback 避免 AlternateContent 双重计数。"""
    out = []

    def walk(node):
        for ch in node:
            if ch.tag == MC + 'Fallback':
                continue
            if ch.tag == W + 'txbxContent':
                for p in ch.findall(W + 'p'):
                    out.append(p)
                continue
            walk(ch)

    walk(root)
    return out


def build_table_styles(z):
    """读取 word/styles.xml 中表格样式的 tblBorders（含 basedOn 继承）。"""
    if 'word/styles.xml' not in z.namelist():
        return {}
    root = ET.fromstring(z.read('word/styles.xml'))
    raw = {}
    for st in root.iter(W + 'style'):
        if st.get(W + 'type') != 'table':
            continue
        sid = st.get(W + 'styleId')
        bo = st.find(W + 'basedOn')
        borders = st.find(W + 'tblPr/' + W + 'tblBorders')
        bdict = {}
        if borders is not None:
            for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
                el = borders.find(W + side)
                if el is not None:
                    bdict[side] = (el.get(W + 'val'), ival(el, 'sz'))
        raw[sid] = {'_basedOn': bo.get(W + 'val') if bo is not None else None, 'borders': bdict}

    def resolve(sid, depth=0):
        if sid is None or sid not in raw or depth > 8:
            return {}
        merged = dict(resolve(raw[sid]['_basedOn'], depth + 1))
        merged.update(raw[sid]['borders'])
        return merged

    return {sid: resolve(sid) for sid in raw}


def eff_tbl_borders(tbl, tbl_styles):
    """返回表格六条边的有效 (val, sz)，综合表样式与表格直设边框。"""
    ts = tbl.find(W + 'tblPr/' + W + 'tblStyle')
    merged = dict(tbl_styles.get(ts.get(W + 'val'), {})) if ts is not None else {}
    borders = tbl.find(W + 'tblPr/' + W + 'tblBorders')
    if borders is not None:
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            el = borders.find(W + side)
            if el is not None:
                merged[side] = (el.get(W + 'val'), ival(el, 'sz'))
    return merged


def build_styles(z):
    raw, default_id, doc_default_sz = {}, None, None
    if 'word/styles.xml' not in z.namelist():
        return {}, None, None
    root = ET.fromstring(z.read('word/styles.xml'))
    dd = root.find(W + 'docDefaults')
    if dd is not None:
        sz = dd.find(W + 'rPrDefault/' + W + 'rPr/' + W + 'sz')
        doc_default_sz = ival(sz)

    for st in root.iter(W + 'style'):
        if st.get(W + 'type') not in (None, 'paragraph'):
            continue
        sid = st.get(W + 'styleId')
        d = {'_basedOn': None}
        bo = st.find(W + 'basedOn')
        if bo is not None:
            d['_basedOn'] = bo.get(W + 'val')
        nm = st.find(W + 'name')
        if nm is not None:
            d['name'] = nm.get(W + 'val')
        ppr, rpr = st.find(W + 'pPr'), st.find(W + 'rPr')
        if rpr is not None:
            sz = rpr.find(W + 'sz')
            if sz is not None:
                d['sz'] = ival(sz)
            b = rpr.find(W + 'b')
            if b is not None:
                d['b'] = b.get(W + 'val') not in ('0', 'false')
            rf = rpr.find(W + 'rFonts')
            if rf is not None:
                d['eastAsia'] = rf.get(W + 'eastAsia') or rf.get(W + 'eastAsiaTheme') or ''
        if ppr is not None:
            ol = ppr.find(W + 'outlineLvl')
            if ol is not None:
                d['outlineLvl'] = ival(ol)
            jc = ppr.find(W + 'jc')
            if jc is not None:
                d['jc'] = jc.get(W + 'val')
            sp = ppr.find(W + 'spacing')
            if sp is not None:
                if sp.get(W + 'line') is not None:
                    d['line'] = ival(sp, 'line')
                if sp.get(W + 'lineRule') is not None:
                    d['lineRule'] = sp.get(W + 'lineRule')
            ind = ppr.find(W + 'ind')
            if ind is not None:
                d['ind'] = {k.split('}')[-1]: v for k, v in ind.attrib.items()}
            tabs = ppr.find(W + 'tabs')
            if tabs is not None:
                d['tabs'] = [{k.split('}')[-1]: v for k, v in t.attrib.items()} for t in tabs]
            if ppr.find(W + 'keepNext') is not None:
                d['keepNext'] = True
            pb = ppr.find(W + 'pageBreakBefore')
            if pb is not None:
                d['pbb'] = pb.get(W + 'val') not in ('0', 'false')
            npr = ppr.find(W + 'numPr')
            if npr is not None:
                d['numPr'] = True
                il = npr.find(W + 'ilvl')
                if il is not None:
                    d['numPrIlvl'] = ival(il)
                nl = npr.find(W + 'numId')
                if nl is not None:
                    d['numPrId'] = nl.get(W + 'val')
            pbd = ppr.find(W + 'pBdr')
            if pbd is not None:
                bo2 = pbd.find(W + 'bottom')
                if bo2 is not None:
                    d['pBdrBottom'] = ival(bo2, 'sz')
        raw[sid] = d
        if st.get(W + 'default') in ('1', 'true'):
            default_id = sid

    def resolve(sid, depth=0):
        if sid is None or sid not in raw or depth > 8:
            return {}
        d = raw[sid]
        merged = dict(resolve(d.get('_basedOn'), depth + 1))
        for k, v in d.items():
            if k == '_basedOn':
                continue
            if k == 'ind' and isinstance(v, dict) and isinstance(merged.get('ind'), dict):
                m = dict(merged['ind'])
                m.update(v)
                merged['ind'] = m
            else:
                merged[k] = v
        return merged

    return {sid: resolve(sid) for sid in raw}, default_id, doc_default_sz


def para_style_d(p, styles, default_id):
    return styles.get(pstyle(p) or default_id, {})


def para_rpr(p):
    pPr = pr(p)
    return pPr.find(W + 'rPr') if pPr is not None else None


def resolve_east_font(rpr):
    if rpr is None:
        return None
    rf = rpr.find(W + 'rFonts')
    if rf is None:
        return None
    ea = rf.get(W + 'eastAsia')
    if ea:
        return ea
    th = rf.get(W + 'eastAsiaTheme')
    if th in ('minorEastAsia', 'majorEastAsia'):
        return '宋体'       # 本模板 theme1.xml Hans 均为宋体
    return None


def run_sizes(p, sd, default_sz):
    prpr = para_rpr(p)
    p_sz = ival(prpr.find(W + 'sz')) if prpr is not None else None
    if p_sz is None:
        p_sz = sd.get('sz', default_sz)
    out = set()
    for r in p.findall(W + 'r'):
        if not ''.join(t.text or '' for t in r.iter(W + 't')):
            continue
        rpr = r.find(W + 'rPr')
        sz = ival(rpr.find(W + 'sz')) if rpr is not None else None
        out.add(sz if sz is not None else p_sz)
    return {s for s in out if s is not None}


def run_fonts(p, sd, resolve_theme=False):
    style_font = sd.get('eastAsia')
    if style_font in THEME_FONTS:
        style_font = '宋体' if (resolve_theme and 'EastAsia' in style_font) else None
    p_font = resolve_east_font(para_rpr(p)) if resolve_theme else None
    if not resolve_theme and para_rpr(p) is not None:
        rf = para_rpr(p).find(W + 'rFonts')
        if rf is not None:
            p_font = rf.get(W + 'eastAsia')
    out = set()
    for r in p.findall(W + 'r'):
        if not ''.join(t.text or '' for t in r.iter(W + 't')):
            continue
        f = resolve_east_font(r.find(W + 'rPr')) if resolve_theme else None
        if not resolve_theme and r.find(W + 'rPr') is not None:
            rf = r.find(W + 'rPr').find(W + 'rFonts')
            if rf is not None:
                f = rf.get(W + 'eastAsia')
        f = f or p_font or style_font
        if f:
            out.add(f)
    return out


def run_bolds(p, sd):
    out = []
    for r in p.findall(W + 'r'):
        if not ''.join(t.text or '' for t in r.iter(W + 't')):
            continue
        rpr = r.find(W + 'rPr')
        b = rpr.find(W + 'b') if rpr is not None else None
        out.append(b.get(W + 'val') not in ('0', 'false') if b is not None
                   else bool(sd.get('b')))
    return out


def eff_jc(p, sd):
    pPr = pr(p)
    if pPr is not None:
        jc = pPr.find(W + 'jc')
        if jc is not None:
            return jc.get(W + 'val')
    return sd.get('jc')


def eff_line(p, sd):
    pPr = pr(p)
    if pPr is not None:
        sp = pPr.find(W + 'spacing')
        if sp is not None and sp.get(W + 'line') is not None:
            return ival(sp, 'line'), sp.get(W + 'lineRule')
    return sd.get('line'), sd.get('lineRule')


def eff_ind(p, sd):
    pPr = pr(p)
    if pPr is not None:
        ind = pPr.find(W + 'ind')
        if ind is not None:
            return {k.split('}')[-1]: v for k, v in ind.attrib.items()}
    return sd.get('ind', {}) or {}


def eff_keepnext(p, sd):
    pPr = pr(p)
    if pPr is not None and pPr.find(W + 'keepNext') is not None:
        return True
    return bool(sd.get('keepNext'))


def eff_pbb(p, sd):
    pPr = pr(p)
    if pPr is not None:
        el = pPr.find(W + 'pageBreakBefore')
        if el is not None:
            return el.get(W + 'val') not in ('0', 'false')
    return bool(sd.get('pbb'))


def eff_tabs(p, sd):
    base = [dict(t) for t in (sd.get('tabs') or [])]
    pPr = pr(p)
    if pPr is not None:
        tabs = pPr.find(W + 'tabs')
        if tabs is not None:
            for t in tabs:
                d = {k.split('}')[-1]: v for k, v in t.attrib.items()}
                pos = d.get('pos')
                base = [b for b in base if b.get('pos') != pos]
                if d.get('val') != 'clear':
                    base.append(d)
    return base


def tab_at(tabs, pos, val, leader=None):
    for t in tabs:
        if to_int(t.get('pos')) == pos and t.get('val') == val:
            if leader is None or t.get('leader') == leader:
                return True
    return False


def heading_level(p, styles):
    d = styles.get(pstyle(p) or '')
    lvl = d.get('outlineLvl') if d else None
    return lvl if lvl in HEADING_LEVELS else None


def heading_num_id(p, sd):
    pPr = pr(p)
    if pPr is not None:
        npr = pPr.find(W + 'numPr')
        if npr is not None:
            el = npr.find(W + 'numId')
            if el is not None:
                return to_int(el.get(W + 'val'))
    return to_int(sd.get('numPrId'))


def heading_ind_ok(ind, spec):
    left = to_int(ind.get('left'))
    if left is None or abs(left - spec['ind_left']) > TOL_IND:
        return False
    hang = to_int(ind.get('hanging'))
    if hang is not None and abs(hang - spec['ind_hanging']) > TOL_IND:
        return False
    hc = to_int(ind.get('hangingChars'))
    if hc is not None and hc != spec['hanging_chars']:
        return False
    return True


def toc_level(p, styles):
    nm = (styles.get(pstyle(p) or '') or {}).get('name') or ''
    m = TOC_NAME_RE.match(nm.strip())
    return int(m.group(1)) if m else None


def build_numbering(z):
    """解析 numbering.xml（正确读取 w:lvl/w:pPr/w:ind 与 w:suff）。"""
    abstracts, num_map = {}, {}
    if 'word/numbering.xml' not in z.namelist():
        return abstracts, num_map
    root = ET.fromstring(z.read('word/numbering.xml'))
    for an in root.iter(W + 'abstractNum'):
        lv = {}
        for l in an.findall(W + 'lvl'):
            i = to_int(l.get(W + 'ilvl'))
            if i is None:
                continue
            rpr = l.find(W + 'rPr')
            rf = rpr.find(W + 'rFonts') if rpr is not None else None
            sz = rpr.find(W + 'sz') if rpr is not None else None
            lt = l.find(W + 'lvlText')
            sf = l.find(W + 'suff')
            ind = l.find(W + 'pPr/' + W + 'ind')
            lv[i] = {
                'text': lt.get(W + 'val') if lt is not None else None,
                'suff': sf.get(W + 'val') if sf is not None else 'tab',
                'ind': {k.split('}')[-1]: v for k, v in ind.attrib.items()}
                       if ind is not None else {},
                'hint': rf.get(W + 'hint') if rf is not None else None,
                'eastAsia': rf.get(W + 'eastAsia') if rf is not None else None,
                'sz': ival(sz),
            }
        abstracts[an.get(W + 'abstractNumId')] = lv
    for nm_ in root.iter(W + 'num'):
        a = nm_.find(W + 'abstractNumId')
        if a is not None:
            num_map[nm_.get(W + 'numId')] = a.get(W + 'val')
    return abstracts, num_map


def indent_ok(ind):
    flc = to_int(ind.get('firstLineChars'))
    if flc == FIRST_LINE_CHARS:
        return True
    return to_int(ind.get('firstLine')) in FIRST_LINE_TWIP


def is_caption(p):
    ins = instr_text(p)
    return any(seq in ins for seq in CAPTION_SEQS)


def caption_kind(p):
    ins = instr_text(p)
    for seq, label in CAPTION_SEQS.items():
        if seq in ins:
            return label
    return None


def is_figure_container(p):
    return (p.find('.//' + W + 'txbxContent') is not None
            or p.find('.//' + W + 'drawing') is not None
            or p.find('.//' + W + 'pict') is not None)


def is_algorithm_table(tbl):
    """识别 2x1 三线式算法框（单元格左右无竖线 + 上下 1.5 磅单实线）。"""
    rows = tbl.findall(W + 'tr')
    if len(rows) != 2:
        return False
    if any(len(r.findall(W + 'tc')) != 1 for r in rows):
        return False
    tc0_b = rows[0].find(W + 'tc/' + W + 'tcPr/' + W + 'tcBorders')
    if tc0_b is not None:
        left = tc0_b.find(W + 'left')
        top = tc0_b.find(W + 'top')
        if (left is not None and left.get(W + 'val') in ('nil', 'none')
                and ival(top, 'sz') == ALGO_BORDER_SZ):
            return True
    tb = tbl.find(W + 'tblPr/' + W + 'tblBorders')
    if tb is not None:
        left = tb.find(W + 'left')
        top = tb.find(W + 'top')
        if (left is not None and left.get(W + 'val') in ('nil', 'none')
                and ival(top, 'sz') == ALGO_BORDER_SZ):
            return True
    return False


def split_sections(blocks):
    """按 sectPr 边界将顶层段落分入各节：0封面 / 1..N 其余节。"""
    sec_ps, cur = [], []
    for el in blocks:
        if el.tag == W + 'p':
            cur.append(el)
            if el.find(W + 'pPr/' + W + 'sectPr') is not None:
                sec_ps.append(cur)
                cur = []
    sec_ps.append(cur)
    return sec_ps


def classify_sections(sec_ps, styles):
    """按节内实际内容智能识别封面/摘要/目录/正文/末节索引，支持 2/3/4/5 节且永不把封面混入正文。"""
    n = len(sec_ps)
    if n <= 1:
        return {'cover': None, 'abstract': None, 'toc': None, 'body': 0 if n == 1 else None, 'tail': None}

    cover_idx = 0
    abs_idx = None
    toc_idx = None
    heading_secs = []

    for i in range(1, n):
        ps = sec_ps[i]
        texts = [ptext(p).strip() for p in ps if ptext(p).strip()]
        has_toc_style = any(toc_level(p, styles) is not None for p in ps)
        has_toc_field = any('TOC' in instr_text(p) for p in ps)
        has_toc_title = any(re.match(r'^目\s*录$', t) for t in texts)
        if toc_idx is None and (has_toc_style or has_toc_field or has_toc_title):
            toc_idx = i
            continue

        has_abs_title = any(re.match(r'^摘\s*要$', t) or t.upper() == 'ABSTRACT' for t in texts)
        has_kw = any(t.startswith('关键词') or re.match(r'^Keywords\s*:', t, re.I) for t in texts)
        if abs_idx is None and (has_abs_title or has_kw):
            abs_idx = i
            continue

        # 统计非「致谢」章节标题，区分正文节与致谢末节
        h_texts = [ptext(p).strip() for p in ps if heading_level(p, styles) is not None and ptext(p).strip()]
        non_ack_h = [t for t in h_texts if not re.match(r'^致\s*谢$', t)]
        if non_ack_h:
            heading_secs.append((i, len(non_ack_h), len(texts)))

    if heading_secs:
        body_idx = max(heading_secs, key=lambda x: (x[1], x[2]))[0]
    else:
        cands = [i for i in range(1, n) if i not in (abs_idx, toc_idx)]
        if len(cands) >= 2 and not any(ptext(p).strip() for p in sec_ps[cands[-1]]):
            body_idx = cands[-2]
        elif cands:
            body_idx = cands[0]
        else:
            body_idx = 1

    tail_idx = (n - 1) if (body_idx is not None and body_idx < n - 1) else None
    return {
        'cover': cover_idx,
        'abstract': abs_idx,
        'toc': toc_idx,
        'body': body_idx,
        'tail': tail_idx,
    }


def scan_suspicious_subscripts(paragraphs):
    """检测疑似因成对半角 ~ 范围符号误触发的异常下标（>12 字符、含中文标点或连续≥3 汉字）。"""
    hits = []
    cn_punct_re = re.compile(r'[，。、；：（）？！]')
    cn_run_re = re.compile(r'[\u4e00-\u9fff]{3,}')
    for p in paragraphs:
        buf = []

        def flush():
            if not buf:
                return
            seg = ''.join(buf).strip()
            buf.clear()
            if not seg:
                return
            if len(seg) > 12 or cn_punct_re.search(seg) or cn_run_re.search(seg):
                hits.append(seg[:28])

        for ch in p:
            if ch.tag != W + 'r':
                flush()
                continue
            va = ch.find(W + 'rPr/' + W + 'vertAlign')
            is_sub = va is not None and va.get(W + 'val') == 'subscript'
            txt = ''.join(t.text or '' for t in ch.iter(W + 't'))
            if is_sub and txt:
                buf.append(txt)
            elif txt or ch.find(W + 'tab') is not None:
                flush()
        flush()
    return hits


# ---------------------------------------------------------------- 主检查
def check(path, mode='auto'):
    r = Report()

    if not os.path.isfile(path):
        r.fail('文件', '目标文件存在', path)
        return r
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        r.fail('文件', '是合法的 .docx（zip）', '无法解压，文件可能损坏或加密')
        return r

    names = z.namelist()
    need = ['word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/settings.xml']
    missing = [n for n in need if n not in names]
    if missing:
        r.fail('文件', 'OOXML 必需部件齐全', '缺少 ' + ', '.join(missing))
        return r
    r.ok('文件', 'OOXML 必需部件齐全', '%d 个部件' % len(names))

    doc = ET.fromstring(z.read('word/document.xml'))
    styles, default_id, default_sz = build_styles(z)
    tbl_styles = build_table_styles(z)
    abstracts, num_map = build_numbering(z)
    body = doc.find(W + 'body')
    blocks = body_blocks(body)
    direct_ps = [el for el in blocks if el.tag == W + 'p']
    sec_ps = split_sections(blocks)

    sid_by_name = {}
    for sid, d in styles.items():
        nm = (d.get('name') or '').strip().lower()
        if nm and nm not in sid_by_name:
            sid_by_name[nm] = sid
    caption_sid = sid_by_name.get(CAPTION_STYLE_NAME)

    # FB-003：按内容识别各节角色，正文采样始终排除封面节 sec_ps[0]
    sec_roles = classify_sections(sec_ps, styles)
    cover_idx = sec_roles['cover']
    abs_idx = sec_roles['abstract']
    toc_idx = sec_roles['toc']
    body_idx = sec_roles['body']
    tail_idx = sec_roles['tail']

    cover_ps = sec_ps[cover_idx] if cover_idx is not None else []
    abstract_ps = sec_ps[abs_idx] if abs_idx is not None else []
    body_sec_ps = sec_ps[body_idx] if body_idx is not None else [p for p in direct_ps if p not in cover_ps]

    # ------------------------------------------------ 1. 页面与分节
    sects = list(doc.iter(W + 'sectPr'))
    n = len(sects)
    is_light = (mode == 'light') or (mode == 'auto' and n in (2, 3, 4) and (toc_idx is None or tail_idx is None))
    role_labels = []
    for i in range(n):
        if i == cover_idx:
            role_labels.append('封面')
        elif i == abs_idx:
            role_labels.append('摘要')
        elif i == toc_idx:
            role_labels.append('目录')
        elif i == body_idx:
            role_labels.append('正文')
        elif i == tail_idx:
            role_labels.append('末节')
        else:
            role_labels.append('节%d' % (i + 1))

    if n == EXPECTED_SECTIONS:
        r.ok('页面与分节', '分节数为 %d（%s）' % (n, '/'.join(role_labels)))
    elif is_light and 2 <= n <= 4:
        r.ok('页面与分节', '分节数为 %d（精简模式：%s）' % (n, '/'.join(role_labels)))
    else:
        r.warn('页面与分节', '分节数为 %d，规范期望 %d' % (n, EXPECTED_SECTIONS),
               '当前结构（%s）；若为轻量/分报告可加 --mode light' % '/'.join(role_labels))

    pgsz = None
    for sp in sects:
        el = sp.find(W + 'pgSz')
        if el is not None and ival(el, 'w') and ival(el, 'h'):
            pgsz = (ival(el, 'w'), ival(el, 'h'))
    if pgsz == (A4_W, A4_H):
        r.ok('页面与分节', '纸张 A4 纵向', '%d x %d 缇' % pgsz)
    elif pgsz:
        r.fail('页面与分节', '纸张 A4 纵向', '实测 %d x %d 缇' % pgsz)
    else:
        r.warn('页面与分节', '纸张 A4 纵向', '未读到 pgSz')

    def near(a, b):
        return a is not None and abs(a - b) <= TOL

    front_bad, body_ok, dist_bad = 0, False, 0
    for i, sp in enumerate(sects):
        m = sp.find(W + 'pgMar')
        if m is None:
            continue
        t, b = ival(m, 'top'), ival(m, 'bottom')
        l, ri = ival(m, 'left'), ival(m, 'right')
        if not near(ival(m, 'header'), HDR_DIST) or not near(ival(m, 'footer'), FTR_DIST):
            dist_bad += 1
        if tail_idx is not None and i == tail_idx:
            continue
        if body_idx is not None and i == body_idx:
            body_ok = (near(t, BODY_MARGIN_TB) and near(b, BODY_MARGIN_TB)
                       and near(l, BODY_MARGIN_LR) and near(ri, BODY_MARGIN_LR))
        elif body_idx is None or i < body_idx:
            if not (near(t, FRONT_MARGIN_TB) and near(b, FRONT_MARGIN_TB)
                    and near(l, FRONT_MARGIN_LR) and near(ri, FRONT_MARGIN_LR)):
                front_bad += 1

    if body_ok:
        r.ok('页面与分节', '正文节页边距 2.5cm / 3.0cm')
    else:
        r.fail('页面与分节', '正文节页边距 2.5cm / 3.0cm', '应为 1418 / 1701 缇')
    if front_bad == 0:
        r.ok('页面与分节', '前置节页边距 2.54cm / 3.17cm')
    else:
        r.warn('页面与分节', '前置节页边距 2.54cm / 3.17cm', '%d 个节不符' % front_bad)
    if dist_bad == 0:
        r.ok('页面与分节', '页眉/页脚距边界 1.5cm / 1.75cm')
    else:
        r.warn('页面与分节', '页眉/页脚距边界 1.5cm / 1.75cm', '%d 个节不符' % dist_bad)

    # ------------------------------------------------ 2. 页码与页眉（按实际识别的目录/正文节精准断言）
    if toc_idx is not None and toc_idx < n:
        p_toc = sects[toc_idx].find(W + 'pgNumType')
        if p_toc is not None and p_toc.get(W + 'fmt') == 'upperRoman' and ival(p_toc, 'start') == 1:
            r.ok('页码与页眉', '目录节（第 %d 节）页码为罗马数字从 I 开始' % (toc_idx + 1))
        else:
            r.fail('页码与页眉', '目录节（第 %d 节）页码为罗马数字从 I 开始' % (toc_idx + 1),
                   '第 %d 节缺少 fmt=upperRoman start=1' % (toc_idx + 1))
    elif not is_light:
        r.warn('页码与页眉', '目录节页码为罗马数字从 I 开始', '未识别到目录节')

    if body_idx is not None and body_idx < n:
        p_body = sects[body_idx].find(W + 'pgNumType')
        if p_body is not None and ival(p_body, 'start') == 1 and p_body.get(W + 'fmt') in (None, 'decimal'):
            r.ok('页码与页眉', '正文节（第 %d 节）阿拉伯数字页码从 1 开始' % (body_idx + 1))
        else:
            r.fail('页码与页眉', '正文节（第 %d 节）阿拉伯数字页码从 1 开始' % (body_idx + 1),
                   '第 %d 节未设置阿拉伯数字 start=1' % (body_idx + 1))
    else:
        r.warn('页码与页眉', '正文节分节页码', '未识别到独立正文节')

    if not sects:
        r.warn('页码与页眉', '封面不显示页码', '未读到节属性')
    else:
        c0 = sects[0]
        bad = []
        if c0.find(W + 'footerReference') is not None:
            bad.append('封面节带 footerReference')
        if c0.find(W + 'headerReference') is not None:
            bad.append('封面节带 headerReference')
        if c0.find(W + 'pgNumType') is not None:
            bad.append('封面节设了 pgNumType')
        if [p for p in cover_ps if 'PAGE' in instr_text(p).replace('NUMPAGES', '')]:
            bad.append('封面段落内嵌 PAGE 域')
        if bad:
            r.fail('页码与页眉', '封面不显示页码', '；'.join(bad))
        else:
            r.ok('页码与页眉', '封面不显示页码', '封面节无页脚引用、无 pgNumType')

    hdr_parts = [x for x in names if x.startswith('word/header')]
    ph_hit, hdr_seen, hdr_ok_n = [], 0, 0
    for hp in hdr_parts:
        try:
            hr = ET.fromstring(z.read(hp))
        except ET.ParseError:
            continue
        for p in hr.iter(W + 'p'):
            t = ptext(p).strip()
            if not t:
                continue
            for ph in PLACEHOLDERS:
                if ph in t:
                    ph_hit.append('%s：%s' % (hp.split('/')[-1], ph))
            hdr_seen += 1
            sd = para_style_d(p, styles, default_id)
            jc, bot = eff_jc(p, sd), None
            pPr = pr(p)
            if pPr is not None:
                pb = pPr.find(W + 'pBdr')
                if pb is not None:
                    bot = ival(pb.find(W + 'bottom'), 'sz')
            if bot is None:
                bot = sd.get('pBdrBottom')
            if jc == 'center' and bot == HDR_BORDER_SZ:
                hdr_ok_n += 1

    if ph_hit:
        r.fail('页码与页眉', '页眉占位符已替换为真实课程名', '；'.join(ph_hit))
    else:
        r.ok('页码与页眉', '页眉占位符已替换为真实课程名')
    if hdr_seen and hdr_ok_n == hdr_seen:
        r.ok('页码与页眉', '页眉居中且带 0.75 磅下框线', '%d 处' % hdr_ok_n)
    elif hdr_seen:
        r.warn('页码与页眉', '页眉居中且带 0.75 磅下框线', '%d/%d 处符合' % (hdr_ok_n, hdr_seen))
    else:
        r.warn('页码与页眉', '页眉居中且带 0.75 磅下框线', '页眉中无文字')

    # ------------------------------------------------ 3. 摘要与关键词（独立检查第 2 节）
    zh_abs_text, en_abs_text = '', ''
    if abstract_ps:
        kw_zh_p, kw_en_p = None, None
        in_en = False
        for p in abstract_ps:
            t = ptext(p).strip()
            if not t:
                continue
            if re.match(r'^摘\s*要$', t):
                continue
            if t.upper() == 'ABSTRACT':
                in_en = True
                continue
            if t.startswith('关键词'):
                kw_zh_p = p
                continue
            if re.match(r'^Keywords\s*:', t, re.I):
                kw_en_p = p
                continue
            if not in_en:
                zh_abs_text += t
            else:
                en_abs_text += (' ' if en_abs_text else '') + t
        zh_cn_len = len(re.findall(r'[\u4e00-\u9fff]', zh_abs_text))
        if 300 <= zh_cn_len <= 550:
            r.ok('摘要与关键词', '中文摘要字数（300~500 字）', '实测 %d 汉字' % zh_cn_len)
        else:
            r.warn('摘要与关键词', '中文摘要字数（300~500 字）',
                   '实测 %d 汉字（批注 2 建议 300~500 字）' % zh_cn_len)
        if kw_zh_p is not None:
            ind_kw = eff_ind(kw_zh_p, para_style_d(kw_zh_p, styles, default_id))
            if to_int(ind_kw.get('firstLine')) or to_int(ind_kw.get('firstLineChars')):
                r.warn('摘要与关键词', '中文关键词无缩进', '检测到首行缩进（批注 3 要求无缩进）')
            else:
                r.ok('摘要与关键词', '中文关键词无缩进')
        if kw_en_p is not None:
            en_kw_txt = ptext(kw_en_p).strip()
            body_kw = re.sub(r'^Keywords\s*:\s*', '', en_kw_txt, flags=re.I)
            issues = []
            if ';' in body_kw or '；' in body_kw:
                issues.append('混用分号（批注 6 要求逗号隔开）')
            if body_kw.endswith('.'):
                issues.append('末尾多余句号')
            if issues:
                r.warn('摘要与关键词', '英文关键词标点与格式', '；'.join(issues))
            else:
                r.ok('摘要与关键词', '英文关键词标点与格式')

    # ------------------------------------------------ 4. 正文格式（仅取第 4 节正文，不再误伤摘要/关键词）
    para_ps = []
    for p in body_sec_ps:
        if heading_level(p, styles) is not None:
            continue
        if caption_sid is not None and pstyle(p) == caption_sid:
            continue
        if len(ptext(p).strip()) < MIN_BODY_LEN:
            continue
        if is_figure_container(p):
            continue
        if any(seq in instr_text(p) for seq in CAPTION_SEQS):
            continue
        # 跳过带自动编号的列表段（如 1. / （1）），列表缩进规则不同于普通段
        pPr_c = pr(p)
        if pPr_c is not None and pPr_c.find(W + 'numPr') is not None:
            continue
        para_ps.append(p)

    if not para_ps:
        r.warn('正文格式', '正文段落取样', '未找到足够长的正文段落')
    else:
        sd_of = lambda p: para_style_d(p, styles, default_id)

        bad_sz = [p for p in para_ps
                  if (run_sizes(p, sd_of(p), default_sz) or {SZ_BODY}) != {SZ_BODY}]
        if not bad_sz:
            r.ok('正文格式', '正文字号小四 12pt', '%d 段全部符合' % len(para_ps))
        else:
            r.fail('正文格式', '正文字号小四 12pt',
                   '%d/%d 段不符（如：%s…）'
                   % (len(bad_sz), len(para_ps), ptext(bad_sz[0]).strip()[:24]))

        bad_line = [p for p in para_ps if eff_line(p, sd_of(p)) != (LINE_1_5, 'auto')]
        if not bad_line:
            r.ok('正文格式', '正文行距 1.5 倍', '%d 段' % len(para_ps))
        else:
            r.warn('正文格式', '正文行距 1.5 倍', '%d/%d 段不符' % (len(bad_line), len(para_ps)))

        bad_jc = [p for p in para_ps if eff_jc(p, sd_of(p)) not in (None, 'both')]
        if not bad_jc:
            r.ok('正文格式', '正文两端对齐', '%d 段' % len(para_ps))
        else:
            r.fail('正文格式', '正文两端对齐', '%d/%d 段不符' % (len(bad_jc), len(para_ps)))

        bad_ind = [p for p in para_ps if not indent_ok(eff_ind(p, sd_of(p)))]
        if not bad_ind:
            r.ok('正文格式', '正文首行缩进 2 字符', '%d 段' % len(para_ps))
        else:
            r.warn('正文格式', '正文首行缩进 2 字符',
                   '%d/%d 段不符（如：%s…）'
                   % (len(bad_ind), len(para_ps), ptext(bad_ind[0]).strip()[:20]))

    # ------------------------------------------------ 5. 标题（样式契约 + 实际排版含 1.5 倍行距）
    h_sid = {lvl: sid_by_name.get('heading %d' % (lvl + 1)) for lvl in HEADING_LEVELS}
    missing_h = [HEADING_NAMES[l] for l in HEADING_LEVELS if not h_sid[l]]

    if missing_h:
        r.fail('标题', '内置标题 1/2/3 样式存在', '缺少 %s' % '、'.join(missing_h))
    else:
        r.ok('标题', '内置标题 1/2/3 样式存在',
             ' / '.join('%s=%s' % (HEADING_NAMES[l], h_sid[l]) for l in HEADING_LEVELS))
        bad_ol = ['%s 实测 %s' % (HEADING_NAMES[l], styles[h_sid[l]].get('outlineLvl'))
                  for l in HEADING_LEVELS if styles[h_sid[l]].get('outlineLvl') != l]
        if bad_ol:
            r.fail('标题', '标题样式 outlineLvl 为 0/1/2', '；'.join(bad_ol))
        else:
            r.ok('标题', '标题样式 outlineLvl 为 0/1/2')

        bad_np = [HEADING_NAMES[l] for l in HEADING_LEVELS
                  if not to_int(styles[h_sid[l]].get('numPrId'))]
        if bad_np:
            r.fail('标题', '标题样式挂接多级列表自动编号', '、'.join(bad_np) + ' 缺失 numPr')
        else:
            r.ok('标题', '标题样式挂接多级列表自动编号',
                 ' / '.join('%s=%s' % (HEADING_NAMES[l], styles[h_sid[l]]['numPrId'])
                            for l in HEADING_LEVELS))

        bad_b = [HEADING_NAMES[l] for l in HEADING_LEVELS if not styles[h_sid[l]].get('b')]
        if bad_b:
            r.fail('标题', '标题样式定义加粗', '、'.join(bad_b) + ' 未加粗')
        else:
            r.ok('标题', '标题样式定义加粗')

    hd_ps = [(heading_level(p, styles), p) for p in direct_ps if heading_level(p, styles) is not None]
    struct_h, unnum_h, num_h = [], [], []
    for lvl, p in hd_ps:
        sd = para_style_d(p, styles, default_id)
        if p.find(W + 'pPr/' + W + 'sectPr') is not None and not ptext(p).strip():
            struct_h.append((lvl, p))
        elif heading_num_id(p, sd) == 0:
            unnum_h.append((lvl, p))
        else:
            num_h.append((lvl, p))

    if struct_h:
        r.warn('标题', '检测到承载分节符的空标题段落',
               '%d 处（建议改为普通空段，避免标题与条目间意外换页）' % len(struct_h))

    if not num_h:
        r.warn('标题', '标题实际排版', '未检出带编号的标题段落')
    else:
        bad = {'sz': [], 'font': [], 'jc': [], 'pbb': [], 'ind': [], 'line': []}
        for lvl, p in num_h:
            sd = para_style_d(p, styles, default_id)
            spec = HEADING_SPEC[lvl]

            szs = run_sizes(p, sd, default_sz)
            if szs and szs != {spec['sz']}:
                bad['sz'].append((lvl, p, '%g pt' % (sorted(szs)[0] / 2.0)))

            fs = run_fonts(p, sd)
            if fs and spec['font'] not in fs:
                bad['font'].append((lvl, p, '/'.join(sorted(fs))))

            jc = eff_jc(p, sd)
            if spec['jc'] == 'center':
                if jc != 'center':
                    bad['jc'].append((lvl, p, jc or '左对齐'))
            elif jc == 'center':
                bad['jc'].append((lvl, p, 'center'))

            pbb = eff_pbb(p, sd)
            if pbb != spec['pbb']:
                bad['pbb'].append((lvl, p, '设了段前分页' if pbb else '未设段前分页'))

            ind = eff_ind(p, sd)
            if not heading_ind_ok(ind, spec):
                bad['ind'].append((lvl, p, 'left=%s hanging=%s'
                                   % (ind.get('left') or '-', ind.get('hanging') or '-')))

            ln = eff_line(p, sd)
            if ln != (LINE_1_5, 'auto'):
                bad['line'].append((lvl, p, 'line=%s' % (ln[0],)))

        def hv(items, name, expect, level='fail'):
            if not items:
                r.ok('标题', name, expect)
                return
            det = ['%s《%s》%s' % (HEADING_NAMES[l], ptext(p).strip()[:12] or '空', g)
                   for l, p, g in items[:3]]
            tail = '' if len(items) <= 3 else ' 等 %d 处' % len(items)
            msg = '；'.join(det) + tail + '；应为 ' + expect
            if level == 'warn':
                r.warn('标题', name, msg)
            else:
                r.fail('标题', name, msg)

        hv(bad['sz'], '标题字号', '一级 16pt、二级 14pt、三级 12pt')
        hv(bad['font'], '标题中文字体', '黑体')
        hv(bad['jc'], '一级标题居中、二三级不居中', '一级 center，二三级不居中')
        hv(bad['pbb'], '仅一级标题段前分页', '一级 pageBreakBefore，二三级不设')
        hv(bad['ind'], '标题悬挂缩进为编号让位', '一级 643、二级 1124、三级 964')
        hv(bad['line'], '一二三级标题均为 1.5 倍行距', 'line=360 auto（批注 9/10/14）', level='warn')

    if unnum_h:
        bad_u = []
        for lvl, p in unnum_h:
            sd = para_style_d(p, styles, default_id)
            label = ptext(p).strip()[:12] or '空'
            szs = run_sizes(p, sd, default_sz)
            if szs and not szs <= set(UNNUMBERED_HEADING_SZ):
                bad_u.append('《%s》字号 %g pt' % (label, sorted(szs)[0] / 2.0))
            if eff_jc(p, sd) != 'center':
                bad_u.append('《%s》未居中' % label)
            if not eff_pbb(p, sd):
                bad_u.append('《%s》未段前分页' % label)
        if bad_u:
            r.warn('标题', '无编号一级标题（参考文献/致谢）', '；'.join(bad_u))
        else:
            r.ok('标题', '无编号一级标题（参考文献/致谢）', '%d 处符合' % len(unnum_h))

    # ------------------------------------------------ 6. 多级列表（修正后的 pPr/ind 与 suff 检查）
    h_num = [(lvl, to_int(styles[h_sid[lvl]].get('numPrId')))
             for lvl in HEADING_LEVELS if h_sid.get(lvl) and to_int(styles[h_sid[lvl]].get('numPrId'))]
    if not h_num:
        r.warn('多级列表', '标题编号定义', '标题样式未挂有效 numId')
    else:
        uniq = sorted({nid for _, nid in h_num})
        if len(uniq) != 1:
            r.warn('多级列表', '三级标题共用同一 numId', '实测 %s' % uniq)
        else:
            nid = uniq[0]
            aid = num_map.get(str(nid))
            if aid is None:
                r.fail('多级列表', 'numId 指向有效的 abstractNum', 'numId=%d 无对应项' % nid)
            else:
                lv = abstracts.get(aid, {})
                r.ok('多级列表', 'numId 指向有效的 abstractNum', 'numId=%d -> abstractNumId=%s' % (nid, aid))
                bad_txt = ['ilvl=%d 实测 %r' % (ilvl, (lv.get(ilvl) or {}).get('text'))
                           for ilvl, exp in NUMBERING_EXPECT.items()
                           if (lv.get(ilvl) or {}).get('text') != exp]
                if bad_txt:
                    r.fail('多级列表', '编号格式 第X章 / X.X / X.X.X', '；'.join(bad_txt))
                else:
                    r.ok('多级列表', '编号格式 第X章 / X.X / X.X.X', '第%1章 / %1.%2 / %1.%2.%3')

                bad_hint = [ilvl for ilvl in NUMBERING_EXPECT
                            if (lv.get(ilvl) or {}).get('hint') != 'eastAsia'
                            and not (lv.get(ilvl) or {}).get('eastAsia')]
                if bad_hint:
                    r.warn('多级列表', '编号数字使用中文字体', 'ilvl %s 未标 hint=eastAsia' % bad_hint)
                else:
                    r.ok('多级列表', '编号数字使用中文字体', 'rFonts hint=eastAsia')

                bad_suff = [ilvl for ilvl in (1, 2) if (lv.get(ilvl) or {}).get('suff') != 'space']
                if bad_suff:
                    r.warn('多级列表', '二三级编号后缀为空格', 'ilvl %s 非 space' % bad_suff)
                else:
                    r.ok('多级列表', '二三级编号后缀为空格', 'ilvl 1/2 suff=space')

    # ------------------------------------------------ 7. 目录
    toc_ps = [(toc_level(p, styles), p) for p in doc.iter(W + 'p') if toc_level(p, styles) is not None]
    real_h = len(num_h) + len(unnum_h)
    if not toc_ps:
        if is_light and toc_idx is None:
            r.ok('目录', '精简无目录模式（已跳过 TOC 条目检查）')
        else:
            r.warn('目录', '目录条目按 toc 1/2/3 样式排版', '未检出 toc 样式条目')
    else:
        r.ok('目录', '目录条目按 toc 1/2/3 样式排版',
             '一级 %d / 二级 %d / 三级 %d'
             % tuple(sum(1 for l, _ in toc_ps if l == i) for i in (1, 2, 3)))
        if len(toc_ps) == real_h:
            r.ok('目录', '目录条目数与正文标题数一致', '各 %d 条' % real_h)
        else:
            r.warn('目录', '目录条目数与正文标题数一致',
                   '目录 %d 条 / 正文标题 %d 条（需按 F9 更新域）' % (len(toc_ps), real_h))

        bad_tsz, bad_ttab, bad_tind, bad_tline = [], [], [], []
        for lvl, p in toc_ps:
            sd = para_style_d(p, styles, default_id)
            label = ptext(p).strip()[:12] or '空'
            szs = run_sizes(p, sd, default_sz)
            if szs and szs != {TOC_ENTRY_SZ}:
                bad_tsz.append((lvl, p, '%g pt' % (sorted(szs)[0] / 2.0)))
            tabs = eff_tabs(p, sd)
            exp_pos = TOC_RIGHT_TAB[lvl]
            if not tab_at(tabs, exp_pos, 'right', 'dot'):
                bad_ttab.append((lvl, p, '缺右点线制表位 %d' % exp_pos))
            elif lvl == 1:
                has_num = bool(TOC_L1_NUM_RE.match(label))
                has_left = any(
                    t.get('val') == 'left' and 600 <= (to_int(t.get('pos')) or 0) <= 1200
                    for t in tabs
                )
                if has_num and not has_left:
                    bad_ttab.append((lvl, p, '带编号一级缺左制表位（600~1200）'))
                if not has_num and has_left:
                    bad_ttab.append((lvl, p, '无编号一级多了左制表位'))
            left = to_int(eff_ind(p, sd).get('left')) or 0
            if left != TOC_IND_LEFT[lvl]:
                bad_tind.append((lvl, p, 'left=%d' % left))
            if eff_line(p, sd) != (LINE_1_5, 'auto'):
                bad_tline.append((lvl, p, 'line=%s' % (eff_line(p, sd)[0],)))

        def tv(items, name, expect):
            if not items:
                r.ok('目录', name, expect)
                return
            det = ['%d 级《%s》%s' % (l, ptext(p).strip()[:12] or '空', g) for l, p, g in items[:3]]
            r.fail('目录', name, '；'.join(det) + '；应为 ' + expect)

        tv(bad_tsz, '目录条目字号', '小四 12pt')
        tv(bad_ttab, '目录条目制表位', '一级 1050+8302 / 无编号 8302 / 二级 8302 / 三级 8296')
        tv(bad_tind, '目录条目缩进', '0 / 420 / 840')
        tv(bad_tline, '目录条目行距', '1.5 倍')

    # ------------------------------------------------ 8. 题注（含字体检查 + 文本框组合图题注）
    all_cap_candidates = list(direct_ps) + iter_txbx_paragraphs(body)
    caps = [p for p in all_cap_candidates
            if caption_sid is not None and pstyle(p) == caption_sid and is_caption(p)]
    if not caps:
        r.warn('题注', '题注格式统一', '未检出带 SEQ 域的题注段落')
    else:
        bad_align, bad_bold, bad_sz, bad_font, bad_ind, bad_kn = [], [], [], [], [], []
        kinds = {'图': 0, '表': 0, '算法': 0}
        for p in caps:
            sd = para_style_d(p, styles, default_id)
            k = caption_kind(p)
            if k in kinds:
                kinds[k] += 1
            if eff_jc(p, sd) != 'center':
                bad_align.append(p)
            szs = run_sizes(p, sd, default_sz)
            if szs and szs != {SZ_CAPTION}:
                bad_sz.append(p)
            fs = run_fonts(p, sd, resolve_theme=True)
            if fs and fs != {'宋体'}:
                bad_font.append((p, '/'.join(sorted(fs))))
            bs = run_bolds(p, sd)
            if bs and not all(bs):
                bad_bold.append(p)
            ind = eff_ind(p, sd)
            if to_int(ind.get('firstLine')) or to_int(ind.get('firstLineChars')):
                bad_ind.append(p)
            if k == '图' and eff_keepnext(p, sd):
                bad_kn.append(p)
            if k in ('表', '算法') and not eff_keepnext(p, sd):
                bad_kn.append(p)

        total = len(caps)
        r.ok('题注', '识别到题注（含文本框）', '图 %d / 表 %d / 算法 %d'
             % (kinds['图'], kinds['表'], kinds['算法']))

        def verdict(bad, name, msg):
            if not bad:
                r.ok('题注', name, '%d 处全部符合' % total)
            else:
                r.fail('题注', name, '%d/%d 处%s' % (len(bad), total, msg))

        verdict(bad_align, '题注居中', '不居中')
        verdict(bad_bold, '题注加粗（图/表/算法统一）', '未加粗')
        verdict(bad_sz, '题注字号五号 10.5pt', '字号不符')
        if not bad_font:
            r.ok('题注', '题注字体为宋体（非黑体）', '%d 处全部符合' % total)
        else:
            sample = '；'.join('%s(%s)' % (ptext(p).strip()[:10], f) for p, f in bad_font[:3])
            r.fail('题注', '题注字体为宋体（非黑体）', '%d/%d 处不符：%s' % (len(bad_font), total, sample))
        verdict(bad_ind, '题注不首行缩进', '仍带缩进')
        verdict(bad_kn, '"与下段同页"（图题注不设，表/算法题注设）', '设置不符')

    img_figs, img_kn_bad = 0, 0
    for i, p in enumerate(direct_ps):
        if not is_figure_container(p):
            continue
        nxt = None
        for j in range(i + 1, min(i + 3, len(direct_ps))):
            if ptext(direct_ps[j]).strip():
                nxt = direct_ps[j]
                break
        if nxt is None or caption_kind(nxt) != '图':
            continue
        img_figs += 1
        if not eff_keepnext(p, para_style_d(p, styles, default_id)):
            img_kn_bad += 1
    if img_figs:
        if img_kn_bad == 0:
            r.ok('题注', '图片段落设"与下段同页"', '%d 处' % img_figs)
        else:
            r.fail('题注', '图片段落设"与下段同页"', '%d/%d 处缺失' % (img_kn_bad, img_figs))
    else:
        r.warn('题注', '图片段落设"与下段同页"', '未找到紧邻图题注的图片段落')

    # ------------------------------------------------ 9. 表格、算法框与域
    cover_tbls = set()
    if len(sec_ps) >= 2:
        for el in blocks:
            if el.tag == W + 'tbl':
                cover_tbls.add(id(el))
            elif el.tag == W + 'p' and el.find(W + 'pPr/' + W + 'sectPr') is not None:
                break
    body_tbls = [t for t in body.iter(W + 'tbl') if id(t) not in cover_tbls]
    data_tbls = [t for t in body_tbls if not is_algorithm_table(t)]
    algo_tbls = [t for t in body_tbls if is_algorithm_table(t)]

    if data_tbls:
        bad_t, bad_cell_sz = 0, 0
        for t in data_tbls:
            eff_b = eff_tbl_borders(t, tbl_styles)
            if not all(
                eff_b.get(s, (None, None))[0] not in (None, 'none', 'nil')
                and eff_b.get(s, (None, None))[1] == TBL_BORDER_SZ
                for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
            ):
                bad_t += 1
            # 检查表内有字单元格是否为五号 10.5pt
            for p in t.iter(W + 'p'):
                if not ptext(p).strip():
                    continue
                szs = run_sizes(p, para_style_d(p, styles, default_id), default_sz)
                if szs and szs != {SZ_CAPTION}:
                    bad_cell_sz += 1
                    break
        if bad_t == 0:
            r.ok('表格与域', '数据表格为六边全框线 0.5 磅', '%d 张数据表' % len(data_tbls))
        else:
            r.warn('表格与域', '数据表格为六边全框线 0.5 磅', '%d/%d 张不符' % (bad_t, len(data_tbls)))
        if bad_cell_sz == 0:
            r.ok('表格与域', '表内文字为五号 10.5pt', '%d 张数据表' % len(data_tbls))
        else:
            r.warn('表格与域', '表内文字为五号 10.5pt', '%d/%d 张含非五号单元格' % (bad_cell_sz, len(data_tbls)))
    else:
        r.warn('表格与域', '数据表格检查', '正文中没有数据表格')

    if algo_tbls:
        bad_algo_sz = 0
        for t in algo_tbls:
            rows = t.findall(W + 'tr')
            for p in rows[1].iter(W + 'p'):
                if not ptext(p).strip():
                    continue
                szs = run_sizes(p, para_style_d(p, styles, default_id), default_sz)
                if szs and szs != {SZ_CAPTION}:
                    bad_algo_sz += 1
                    break
        if bad_algo_sz == 0:
            r.ok('表格与域', '三线算法框代码为五号 10.5pt', '%d 个算法框' % len(algo_tbls))
        else:
            r.warn('表格与域', '三线算法框代码为五号 10.5pt',
                   '%d/%d 个算法框非五号（原模板示例为 9pt，规范要求五号 10.5pt）'
                   % (bad_algo_sz, len(algo_tbls)))

    doc_instr = ' '.join(instr_text(p) for p in doc.iter(W + 'p'))
    if 'TOC' in doc_instr:
        r.ok('表格与域', '目录由 TOC 域自动生成')
    elif is_light and toc_idx is None:
        r.ok('表格与域', '目录域检查（精简无目录模式，已跳过）')
    else:
        r.fail('表格与域', '目录由 TOC 域自动生成', 'document.xml 中无 TOC 域')
    for seq, label in (('SEQ 图', '图'), ('SEQ 表', '表')):
        if seq in doc_instr:
            r.ok('表格与域', '%s题注使用自动编号域' % label)
        else:
            r.warn('表格与域', '%s题注使用自动编号域' % label, '未检出')

    # ------------------------------------------------ 10. 参考文献与交叉引用（新增）
    bookmarks = {bm.get(W + 'name') for bm in doc.iter(W + 'bookmarkStart') if bm.get(W + 'name')}
    ref_total, ref_no_h, ref_broken = 0, 0, []
    for p in doc.iter(W + 'p'):
        for ins in field_instrs(p):
            m = REF_FIELD_RE.search(ins)
            if not m:
                continue
            ref_total += 1
            bname, switches = m.group(2), m.group(3)
            if '\\h' not in switches:
                ref_no_h += 1
            if bname not in bookmarks:
                ref_broken.append(bname)
    if ref_broken:
        r.fail('参考文献与交叉引用', '交叉引用目标书签全部存在', '断链：%s' % ', '.join(ref_broken[:4]))
    elif ref_total:
        r.ok('参考文献与交叉引用', '交叉引用目标书签全部存在', '共 %d 处 REF/NOTEREF 域' % ref_total)
    else:
        r.warn('参考文献与交叉引用', '交叉引用检查', '正文未检出 REF/NOTEREF 交叉引用域')

    if ref_total:
        if ref_no_h == 0:
            r.ok('参考文献与交叉引用', '交叉引用均带 \\h 开关（支持 Ctrl+Click 跳转）', '%d 处' % ref_total)
        else:
            r.warn('参考文献与交叉引用', '交叉引用均带 \\h 开关（支持 Ctrl+Click 跳转）',
                   '%d/%d 处缺少 \\h' % (ref_no_h, ref_total))

    # 禁写"如上图/如下图"
    body_text_only = '\n'.join(ptext(p) for p in body_sec_ps)
    forbid_hits = FORBIDDEN_FIG_PHRASE_RE.findall(body_text_only)
    if forbid_hits:
        r.warn('参考文献与交叉引用', '无“如上图/如下图”模糊引用（批注 16）',
               '检出 %d 处：%s' % (len(forbid_hits), '、'.join(sorted(set(forbid_hits)))))
    else:
        r.ok('参考文献与交叉引用', '无“如上图/如下图”模糊引用（批注 16）')

    # 原生尾注参考文献检查
    has_ref_heading = any(re.match(r'^参\s*考\s*文\s*献$', ptext(p).strip()) for p in doc.iter(W + 'p'))
    settings_root = ET.fromstring(z.read('word/settings.xml'))
    en_pos = settings_root.find(W + 'endnotePr/' + W + 'pos')
    if en_pos is not None and en_pos.get(W + 'val') == 'sectEnd':
        r.ok('参考文献与交叉引用', '尾注位置设为节末尾（sectEnd）')
    else:
        r.warn('参考文献与交叉引用', '尾注位置设为节末尾（sectEnd）', 'settings.xml 未设 sectEnd')

    if body_idx is not None and body_idx < n:
        en_fmt = sects[body_idx].find(W + 'endnotePr/' + W + 'numFmt')
        if en_fmt is not None and en_fmt.get(W + 'val') == 'decimal':
            r.ok('参考文献与交叉引用', '正文节（第 %d 节）尾注编号为阿拉伯数字（decimal）' % (body_idx + 1))
        else:
            r.warn('参考文献与交叉引用', '正文节（第 %d 节）尾注编号为阿拉伯数字（decimal）' % (body_idx + 1), '默认可能显示罗马数字 i,ii')

    if 'word/endnotes.xml' in names:
        en_root = ET.fromstring(z.read('word/endnotes.xml'))
        sep_dirty = False
        real_ens = []
        for en in en_root.findall(W + 'endnote'):
            etype = en.get(W + 'type')
            if etype in ('separator', 'continuationSeparator'):
                if en.find('.//' + W + 'separator') is not None or en.find('.//' + W + 'continuationSeparator') is not None:
                    sep_dirty = True
            else:
                real_ens.append(en)
        if sep_dirty:
            r.warn('参考文献与交叉引用', '已清除尾注默认分隔横线', 'endnotes.xml 仍含 separator 横线')
        else:
            r.ok('参考文献与交叉引用', '已清除尾注默认分隔横线')

        if real_ens:
            en_cnt = len(real_ens)
            en_english = 0
            en_bad_fmt = 0
            for en in real_ens:
                p = en.find(W + 'p')
                if p is None:
                    continue
                txt = ptext(p).strip()
                cn_c = len(re.findall(r'[\u4e00-\u9fff]', txt))
                en_c = len(re.findall(r'[A-Za-z]', txt))
                if en_c > cn_c * 2:
                    en_english += 1
                sd = para_style_d(p, styles, default_id)
                ind = eff_ind(p, sd)
                hang_ok = (to_int(ind.get('hangingChars')) == 200 or to_int(ind.get('hanging')) in (420, 480))
                if eff_line(p, sd) != (LINE_1_5, 'auto') or eff_jc(p, sd) != 'both' or not hang_ok:
                    en_bad_fmt += 1
            ratio = 100.0 * en_english / en_cnt
            if en_cnt >= 10:
                r.ok('参考文献与交叉引用', '参考文献数量 ≥ 10 篇（批注 22）', '共 %d 篇' % en_cnt)
            else:
                r.warn('参考文献与交叉引用', '参考文献数量 ≥ 10 篇（批注 22）', '当前 %d 篇（建议不少于 10 篇）' % en_cnt)
            if ratio >= 50.0:
                r.ok('参考文献与交叉引用', '英文参考文献占比 ≥ 50%（批注 22）', '%d/%d（%.0f%%）' % (en_english, en_cnt, ratio))
            else:
                r.warn('参考文献与交叉引用', '英文参考文献占比 ≥ 50%（批注 22）',
                       '%d/%d（%.0f%%，批注 22 要求不少于 50%%）' % (en_english, en_cnt, ratio))
            if en_bad_fmt == 0:
                r.ok('参考文献与交叉引用', '参考文献条目格式（1.5倍/两端对齐/悬挂2字符）', '%d 条全部符合' % en_cnt)
            else:
                r.warn('参考文献与交叉引用', '参考文献条目格式（1.5倍/两端对齐/悬挂2字符）',
                       '%d/%d 条不符' % (en_bad_fmt, en_cnt))
        elif is_light and not has_ref_heading:
            r.ok('参考文献与交叉引用', '原生尾注参考文献条目（精简无参考文献模式，已跳过）')
        else:
            r.warn('参考文献与交叉引用', '原生尾注参考文献条目', 'endnotes.xml 中无文献条目')

    # ------------------------------------------------ 11. 结构完整性
    empty_tc = [tc for tc in doc.iter(W + 'tc') if tc.find(W + 'p') is None]
    if empty_tc:
        r.fail('结构完整性', '每个单元格至少含一个段落', '%d 个 w:tc 为空' % len(empty_tc))
    else:
        r.ok('结构完整性', '每个单元格至少含一个段落')

    last = list(body)[-1] if len(body) else None
    if last is not None and last.tag == W + 'sectPr':
        r.ok('结构完整性', 'body 以 sectPr 结尾')
    else:
        r.fail('结构完整性', 'body 以 sectPr 结尾',
               '最后元素是 %s' % (last.tag.split('}')[-1] if last is not None else '空'))

    bad_tbl2 = [t for t in doc.iter(W + 'tbl') if t.find(W + 'tr') is None]
    if bad_tbl2:
        r.fail('结构完整性', '表格至少含一行', '%d 张空表' % len(bad_tbl2))
    else:
        r.ok('结构完整性', '表格至少含一行')

    anchors = sum(1 for t in ('commentRangeStart', 'commentRangeEnd', 'commentReference')
                  for _ in doc.iter(W + t))
    has_comments = 'word/comments.xml' in names
    if anchors and not has_comments:
        r.fail('结构完整性', '批注部件与正文锚点一致',
               'comments.xml 已删但正文仍剩 %d 个批注锚点' % anchors)
    elif anchors:
        r.ok('结构完整性', '批注部件与正文锚点一致', '%d 个锚点，comments.xml 在' % anchors)
    else:
        r.ok('结构完整性', '批注部件与正文锚点一致')

    # ------------------------------------------------ 12. 残留清理（含封面表格内占位符！）
    red_runs = 0
    for p in doc.iter(W + 'p'):
        for r_el in p.findall(W + 'r'):
            if not ''.join(t.text or '' for t in r_el.iter(W + 't')).strip():
                continue
            c = r_el.find(W + 'rPr/' + W + 'color')
            if c is not None and (c.get(W + 'val') or '').lower() in RED:
                red_runs += 1
    if red_runs == 0:
        r.ok('残留清理', '没有红色说明文字残留')
    else:
        r.fail('残留清理', '没有红色说明文字残留', '%d 处红色 run 未删除' % red_runs)

    all_doc_ps = list(doc.iter(W + 'p'))
    hit = sorted({ph for ph in PLACEHOLDERS if any(ph in ptext(p) for p in all_doc_ps)})
    if hit:
        r.fail('残留清理', '封面与正文占位符已全部替换', '仍存在 ' + ', '.join(hit))
    else:
        r.ok('残留清理', '封面与正文占位符已全部替换')

    if 'word/comments.xml' in names:
        r.fail('残留清理', '没有批注残留', '存在 word/comments.xml')
    else:
        r.ok('残留清理', '没有批注残留')

    if has_tag(doc, 'ins') or has_tag(doc, 'del'):
        r.fail('残留清理', '没有修订痕迹残留', '存在 w:ins / w:del')
    else:
        r.ok('残留清理', '没有修订痕迹残留')

    # ------------------------------------------------ 13. 元数据与工具残留
    meta_hits = []
    for prop_part in ('docProps/core.xml', 'docProps/app.xml', 'docProps/custom.xml'):
        if prop_part not in names:
            continue
        try:
            proot = ET.fromstring(z.read(prop_part))
            for el in proot.iter():
                val = (el.text or '').strip()
                if val and META_WATERMARK_RE.search(val):
                    meta_hits.append('%s:%s=%r' % (prop_part.split('/')[-1], el.tag.split('}')[-1], val))
        except ET.ParseError:
            pass
    if meta_hits:
        r.fail('元数据与工具残留', '文档属性不含生成工具水印', '；'.join(meta_hits))
    else:
        r.ok('元数据与工具残留', '文档属性不含生成工具水印')

    png_hits = []
    for nm in names:
        if nm.startswith('word/media/') and nm.lower().endswith('.png'):
            for chunk in scan_png_text(z.read(nm)):
                if PNG_TOOL_RE.search(chunk):
                    png_hits.append('%s(%s)' % (nm.split('/')[-1], chunk[:48]))
    if png_hits:
        r.warn('元数据与工具残留', '插图不含脚本绘图软件元数据', '；'.join(png_hits[:3]))
    else:
        r.ok('元数据与工具残留', '插图不含脚本绘图软件元数据')

    full_body = '\n'.join(ptext(p) for p in all_doc_ps)
    inv_hits = [code for ch, code in INVISIBLE_CHARS.items() if ch in full_body]
    if inv_hits:
        r.fail('元数据与工具残留', '正文不含零宽/隐形 Unicode 水印字符', '检出 ' + ', '.join(inv_hits))
    else:
        r.ok('元数据与工具残留', '正文不含零宽/隐形 Unicode 水印字符')

    leak_hits = sorted(set(PROMPT_LEAK_RE.findall(full_body)))
    md_hits = MD_SYNTAX_RE.findall(full_body)
    if any(x in leak_hits for x in ('【写作提示】', '【待补】')):
        r.fail('元数据与工具残留', '正文不含写作提示/工程标签或 Markdown 残留', '检出 ' + ', '.join(leak_hits))
    elif leak_hits or md_hits:
        det = []
        if leak_hits:
            det.append('标签 ' + ', '.join(leak_hits[:4]))
        if md_hits:
            det.append('疑似 Markdown 语法 %d 处' % len(md_hits))
        r.warn('元数据与工具残留', '正文不含写作提示/工程标签或 Markdown 残留', '；'.join(det))
    else:
        r.ok('元数据与工具残留', '正文不含写作提示/工程标签或 Markdown 残留')

    # 收集纯中文散文段（摘要 + 第 4 节非标题/非题注/非图表/非公式顶层段），避免英文摘要、代码表、参考文献干扰
    zh_prose_texts = []
    if zh_abs_text.strip():
        zh_prose_texts.append(zh_abs_text.strip())
    for p in body_sec_ps:
        if heading_level(p, styles) is not None:
            continue
        if caption_sid is not None and pstyle(p) == caption_sid:
            continue
        if is_figure_container(p):
            continue
        ins_p = instr_text(p)
        if any(seq in ins_p for seq in CAPTION_SEQS) or 'SEQ 公式' in ins_p:
            continue
        t = LEAD_ITEM_PREFIX_RE.sub('', ptext(p).strip())
        if len(re.findall(r'[\u4e00-\u9fff]', t)) >= 12:
            zh_prose_texts.append(t)

    zh_prose_joined = '\n'.join(zh_prose_texts)
    spaced = len(PANGU_L_SPACED_RE.findall(zh_prose_joined)) + len(PANGU_R_SPACED_RE.findall(zh_prose_joined))
    tight = len(PANGU_L_TIGHT_RE.findall(zh_prose_joined)) + len(PANGU_R_TIGHT_RE.findall(zh_prose_joined))
    total_mix = spaced + tight
    if (total_mix >= 15 and (spaced / total_mix) >= 0.20) or spaced >= 12:
        r.warn('元数据与工具残留', '中文正文间距自然（无机械盘古之白）',
               '中英/数字加空格 %d 处（占 %.0f%%，已排除单字母数学变量）'
               % (spaced, 100.0 * spaced / max(total_mix, 1)))
    else:
        r.ok('元数据与工具残留', '中文正文间距自然（无机械盘古之白）',
             '检出 %d/%d 处' % (spaced, total_mix) if total_mix else '无中英混排样本')

    # FB-001：检测疑似因成对半角 ~ 误触发的异常下标（正文 + 摘要 + 数据表）
    sub_scan_ps = list(abstract_ps) + list(body_sec_ps) + [p for t in data_tbls for p in t.iter(W + 'p')]
    bad_subs = scan_suspicious_subscripts(sub_scan_ps)
    if bad_subs:
        r.warn('元数据与工具残留', '无疑似误触发的异常长/中文下标（成对 ~ 排查）',
               '检出 %d 处：%s（范围请用全角 ～ 或 \\~ 转义）' % (len(bad_subs), '；'.join(bad_subs[:3])))
    else:
        r.ok('元数据与工具残留', '无疑似误触发的异常长/中文下标（成对 ~ 排查）')

    # ------------------------------------------------ 14. 文风与表达自查（仅作 WARN 人工复核提示，不设 FAIL）
    # 14.1 句长节奏（防过度去 AI 味导致的电报碎句腔：全文高比例或单段连续碎句）
    long_prose = [t for t in zh_prose_texts if len(re.findall(r'[\u4e00-\u9fff]', t)) >= 25]
    sents = [s.strip() for t in long_prose for s in re.split(r'[。！？；]', t) if len(s.strip()) >= 4]
    telegraph_paras = []
    for t in long_prose:
        ps = [s.strip() for s in re.split(r'[。！？；]', t) if len(s.strip()) >= 4]
        if len(ps) >= 8:
            sc = sum(1 for s in ps if len(s) <= 18)
            if sc / len(ps) >= 0.75:
                telegraph_paras.append('%d/%d句（%s…）' % (sc, len(ps), t[:14]))
    if len(sents) >= 15:
        short_cnt = sum(1 for s in sents if len(s) <= 18)
        short_ratio = short_cnt / len(sents)
        if short_ratio >= 0.45 or telegraph_paras:
            reasons = []
            if short_ratio >= 0.45:
                reasons.append('全文≤18字短句占比 %.0f%%（%d/%d）' % (100.0 * short_ratio, short_cnt, len(sents)))
            if telegraph_paras:
                reasons.append('单段连续碎句 %d 段：%s' % (len(telegraph_paras), '；'.join(telegraph_paras[:2])))
            r.warn('文风与表达自查', '句长节奏自然（防过度拆句电报腔）',
                   '；'.join(reasons) + '，建议复核是否过度拆句')
        else:
            r.ok('文风与表达自查', '句长节奏自然（防过度拆句电报腔）',
                 '≤18字短句 %d/%d（%.0f%%）' % (short_cnt, len(sents), 100.0 * short_ratio))
    else:
        r.ok('文风与表达自查', '句长节奏自然（防过度拆句电报腔）', '正文样本 %d 句（低于统计门槛）' % len(sents))

    # 14.2 段落括注密度与括号套括号
    dense_paren_samples, nested_paren_cnt = [], 0
    for t in zh_prose_texts:
        if NESTED_PAREN_RE.search(t):
            nested_paren_cnt += 1
        if len(t) >= 60:
            pcnt = len(PAREN_EXPL_RE.findall(t))
            if pcnt >= 3 and (len(t) / pcnt) < 65:
                dense_paren_samples.append('%d组/%d字（%s…）' % (pcnt, len(t), t[:14]))
    if dense_paren_samples or nested_paren_cnt:
        det = []
        if dense_paren_samples:
            det.append('高密括注 %d 段：%s' % (len(dense_paren_samples), '；'.join(dense_paren_samples[:2])))
        if nested_paren_cnt:
            det.append('括号套括号 %d 段' % nested_paren_cnt)
        r.warn('文风与表达自查', '段落括注密度克制（无高密/套娃括号）', '；'.join(det))
    else:
        r.ok('文风与表达自查', '段落括注密度克制（无高密/套娃括号）')

    # 14.3 中文正文标点规范（半角三点省略号 / 单根破折号 / 半角括号包裹中文）
    ellipsis_hits = len(ELLIPSIS_ASCII_RE.findall(zh_prose_joined))
    emdash_hits = len(SINGLE_EMDASH_RE.findall(zh_prose_joined))
    ascii_paren_hits = ZH_ASCII_PAREN_RE.findall(zh_prose_joined)
    punct_issues = []
    if ellipsis_hits:
        punct_issues.append('英文三点省略号 ... %d 处（应用 ……）' % ellipsis_hits)
    if emdash_hits:
        punct_issues.append('单根破折号 — %d 处（中文应用 ——）' % emdash_hits)
    if ascii_paren_hits:
        punct_issues.append('半角括号含中文 %d 处（如 %s）' % (len(ascii_paren_hits), ascii_paren_hits[0][:16]))
    if punct_issues:
        r.warn('文风与表达自查', '中文正文标点规范（无 ... / 单破折号 / 半角中文括号）', '；'.join(punct_issues))
    else:
        r.ok('文风与表达自查', '中文正文标点规范（无 ... / 单破折号 / 半角中文括号）')

    # 14.4 中文 AI 高频套话抽样（多处扎堆才提示，避免黑名单误杀）
    zh_cliche_hits = AI_ZH_CLICHE_RE.findall(zh_prose_joined)
    zh_cliche_uniq = sorted(set(zh_cliche_hits))
    if len(zh_cliche_uniq) >= 2 or len(zh_cliche_hits) >= 3:
        r.warn('文风与表达自查', '中文 AI 高频套话抽样（多处扎堆时提醒复核）',
               '命中 %d 处：%s' % (len(zh_cliche_hits), '、'.join(zh_cliche_uniq[:6])))
    else:
        r.ok('文风与表达自查', '中文 AI 高频套话抽样（多处扎堆时提醒复核）',
             '零扎堆命中' if not zh_cliche_hits else '仅零星 1 处（%s），未达告警阈值' % zh_cliche_uniq[0])

    # 14.5 英文摘要（ABSTRACT）AI 高频词抽样
    if en_abs_text.strip():
        en_strong = sorted({m.lower() for m in AI_EN_STRONG_RE.findall(en_abs_text)})
        en_soft = sorted({m.lower() for m in AI_EN_SOFT_RE.findall(en_abs_text)})
        en_all = sorted(set(en_strong + en_soft))
        if en_strong or len(en_all) >= 2:
            r.warn('文风与表达自查', '英文摘要（ABSTRACT）AI 重灾词抽样',
                   '检出 %d 个高频词：%s（建议与中文摘要平实对照核查）' % (len(en_all), ', '.join(en_all[:6])))
        else:
            r.ok('文风与表达自查', '英文摘要（ABSTRACT）AI 重灾词抽样')
    else:
        r.ok('文风与表达自查', '英文摘要（ABSTRACT）AI 重灾词抽样', '未检出英文摘要正文')

    return r


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    parser = argparse.ArgumentParser(description='课程报告 / 毕业论文 .docx 格式、反水印与轻量文风自检')
    parser.add_argument('docx', help='待检查的 .docx 文件路径')
    parser.add_argument('--mode', choices=['auto', 'full', 'light'], default='auto',
                        help='检查模式：auto 自动识别 2/3/4/5 节，full 强制 5 节标准，light 适配精简/分报告（默认 auto）')
    args = parser.parse_args()
    print('检查文件：%s' % args.docx)
    fails = check(args.docx, mode=args.mode).render()
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
