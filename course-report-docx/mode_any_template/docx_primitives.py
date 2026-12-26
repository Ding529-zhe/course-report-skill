#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模板无关的 Word (.docx) 原生题注、交叉引用与表格原位填表原语库（v2.0）。

设计定位：
- 不绑定任何学校/课程的固定封面、分节、页眉或目录架构；
- 仅在操作老师任意 .docx 模板时按需依赖 python-docx（不影响 core/ 与 presets/ 零依赖运行）；
- 复用共享内核 core/inline_parser.py、core/png_cleaner.py、core/audit_engine.py 与 core/word_com_check.ps1。

v2.0 关键修复与新增能力：
  1. [FB-005 P0] numbering_mode='chapter' 自动检测/注入 Heading 1 多级自动编号并绑定 Heading 1/2/3 样式，
     避免 Word COM 刷域报 STYLEREF 错误；[@sec:id] 按目标段是否含 numPr 动态决定是否加 \\w（支持前向与后向引用），
     无 numPr 时给编号前缀（或标题文本）挂书签并用普通 REF \\h，彻底杜绝 Word 刷出 0。
  2. [FB-006 P0] 接入共享 core/inline_parser.py，免疫 5.64~5.84GB / F01~F20 / a * b + c * d / x ^ y ^ z，
     支持 ^{...} / _{...} 与 \\~ / \\^ / \\* 转义。
  3. [FB-007 P1] 表格列数/列宽/对齐安全归一化绝不 IndexError；tcPr 严格按 ECMA-376
     tcW < gridSpan < vMerge < tcBorders < shd < tcMar < vAlign 顺序写入。
  4. [FB-012 P1] 新增表格型 Word 模板原位填表原语：inspect_template()、find_cell_by_label()、fill_cell()，
     完整保留原单元格边框、底纹、列宽与合并跨度，支持在单元格内直接写入正文、代码块与原生 SEQ/REF 域。
"""

from __future__ import annotations

import io
import json
import platform
import re
import subprocess
import sys
from pathlib import Path

_SKILL_ROOT = Path(__file__).resolve().parent.parent
if str(_SKILL_ROOT) not in sys.path:
    sys.path.insert(0, str(_SKILL_ROOT))

from core.audit_engine import META_WATERMARK_RE, TEMPLATE_RESIDUAL_AUTHOR_RE  # noqa: E402
from core.inline_parser import parse_inline  # noqa: E402
from core.png_cleaner import clean_image_bytes  # noqa: E402

try:
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError as exc:  # pragma: no cover
    raise ImportError(
        'mode_any_template/docx_primitives.py 需要安装 python-docx（执行: pip install python-docx）'
    ) from exc

NBHYPHEN = '\u2011'  # 不换行连字符（用于分章编号 图2‑1）

KIND_PREFIX_TO_CN = {
    'fig': '图',
    'tbl': '表',
    'code': '代码',
    'alg': '算法',
    'eq': '公式',
}
CN_TO_KIND_PREFIX = {v: k for k, v in KIND_PREFIX_TO_CN.items()}

# ECMA-376 CT_TcPr 严格子元素顺序（解决 FB-007）
TCPR_ORDER = [
    'cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd',
    'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark',
    'headers', 'cellIns', 'cellDel', 'cellMerge', 'tcPrChange',
]

# ECMA-376 CT_PPr 严格子元素顺序
PPR_ORDER = [
    'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
    'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
    'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct',
    'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
    'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents',
    'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
    'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr',
    'pPrChange',
]

HEADING_PREFIX_RE = re.compile(
    r'^((?:第\s*\d+\s*[章节部分]|[一二三四五六七八九十]+|\d+(?:\.\d+)*))(\s*[、.．]?\s*.*)$'
)

ALIGN_MAP = {
    'left': WD_ALIGN_PARAGRAPH.LEFT,
    'center': WD_ALIGN_PARAGRAPH.CENTER,
    'right': WD_ALIGN_PARAGRAPH.RIGHT,
    'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
    'both': WD_ALIGN_PARAGRAPH.JUSTIFY,
}

PLACEHOLDER_CELL_RE = re.compile(
    r'(【[^】]{1,40}】|\[待补[^\]]*\]|\{\{[^}]+\}\}|请在此(?:填写|输入|补充)|TODO|TBD)',
    re.I,
)


def _localname(tag: str) -> str:
    return tag.split('}')[-1]


def _ordered_set_child(parent, child, order: list[str], *, replace_existing: bool = True):
    """按 ECMA-376 子元素顺序插入/替换子元素。"""
    lt = _localname(child.tag)
    if replace_existing:
        for old in list(parent):
            if _localname(old.tag) == lt:
                parent.remove(old)
    idx = order.index(lt) if lt in order else len(order)
    for i, existing in enumerate(parent):
        le = _localname(existing.tag)
        eidx = order.index(le) if le in order else len(order)
        if eidx > idx:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child


def _ordered_set_tcpr(tcPr, child):
    return _ordered_set_child(tcPr, child, TCPR_ORDER, replace_existing=True)


def _ordered_set_ppr(pPr, child):
    return _ordered_set_child(pPr, child, PPR_ORDER, replace_existing=True)


def make_rPr_xml(
    east: str = '宋体',
    ascii_font: str = 'Times New Roman',
    size: float = 12,
    bold: bool = False,
    italic: bool = False,
    color: str | None = None,
    hint: bool = True,
    vert_align: str | None = None,
):
    """Build a standalone <w:rPr> conforming to ECMA-376 child element order."""
    rpr = OxmlElement('w:rPr')
    rfonts = OxmlElement('w:rFonts')
    rfonts.set(qn('w:ascii'), ascii_font)
    rfonts.set(qn('w:hAnsi'), ascii_font)
    rfonts.set(qn('w:eastAsia'), east)
    rfonts.set(qn('w:cs'), ascii_font)
    if hint:
        rfonts.set(qn('w:hint'), 'eastAsia')
    rpr.append(rfonts)
    if bold:
        rpr.append(OxmlElement('w:b'))
        rpr.append(OxmlElement('w:bCs'))
    if italic:
        rpr.append(OxmlElement('w:i'))
        rpr.append(OxmlElement('w:iCs'))
    if color:
        c = OxmlElement('w:color')
        c.set(qn('w:val'), color.lstrip('#'))
        rpr.append(c)
    hp = str(int(round(float(size) * 2)))
    for tag in ('w:sz', 'w:szCs'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), hp)
        rpr.append(el)
    if vert_align:
        va = OxmlElement('w:vertAlign')
        va.set(qn('w:val'), vert_align)
        rpr.append(va)
    return rpr


def set_run_font(
    run,
    east: str = '宋体',
    ascii_font: str = 'Times New Roman',
    size: float = 12,
    bold: bool = False,
    italic: bool = False,
    color: str | None = None,
    hint: bool = True,
    vert_align: str | None = None,
):
    run.font.name = ascii_font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color.lstrip('#'))
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    rfonts.set(qn('w:ascii'), ascii_font)
    rfonts.set(qn('w:hAnsi'), ascii_font)
    rfonts.set(qn('w:eastAsia'), east)
    rfonts.set(qn('w:cs'), ascii_font)
    if hint:
        rfonts.set(qn('w:hint'), 'eastAsia')
    else:
        rfonts.attrib.pop(qn('w:hint'), None)
    if vert_align:
        va = rpr.find(qn('w:vertAlign'))
        if va is None:
            va = OxmlElement('w:vertAlign')
            rpr.append(va)
        va.set(qn('w:val'), vert_align)


def append_complex_field(
    p,
    instr: str,
    cached_text: str,
    *,
    east: str = '宋体',
    ascii_font: str = 'Times New Roman',
    size: float = 12,
    bold: bool = False,
    italic: bool = False,
    color: str | None = None,
    hint: bool = True,
    vert_align: str | None = None,
    return_instr: bool = False,
):
    """Append a 5-run Word complex field and return cached <w:t> (or (instr_el, t_el))."""
    p_el = p._p

    def _mk_run():
        r = OxmlElement('w:r')
        r.append(make_rPr_xml(
            east=east, ascii_font=ascii_font, size=size,
            bold=bold, italic=italic, color=color, hint=hint, vert_align=vert_align,
        ))
        return r

    r_b = _mk_run()
    fc_b = OxmlElement('w:fldChar')
    fc_b.set(qn('w:fldCharType'), 'begin')
    r_b.append(fc_b)
    p_el.append(r_b)

    r_i = _mk_run()
    it = OxmlElement('w:instrText')
    it.set(qn('xml:space'), 'preserve')
    it.text = f' {instr.strip()} '
    r_i.append(it)
    p_el.append(r_i)

    r_s = _mk_run()
    fc_s = OxmlElement('w:fldChar')
    fc_s.set(qn('w:fldCharType'), 'separate')
    r_s.append(fc_s)
    p_el.append(r_s)

    r_v = _mk_run()
    t = OxmlElement('w:t')
    t.set(qn('xml:space'), 'preserve')
    t.text = str(cached_text)
    r_v.append(t)
    p_el.append(r_v)

    r_e = _mk_run()
    fc_e = OxmlElement('w:fldChar')
    fc_e.set(qn('w:fldCharType'), 'end')
    r_e.append(fc_e)
    p_el.append(r_e)
    return (it, t) if return_instr else t


def ensure_update_fields(doc) -> None:
    """Insert <w:updateFields w:val="true"/> in settings.xml respecting ECMA-376 element order."""
    settings_el = doc.settings.element
    if settings_el.find(qn('w:updateFields')) is not None:
        return
    uf = OxmlElement('w:updateFields')
    uf.set(qn('w:val'), 'true')
    for tag in ('w:footnotePr', 'w:endnotePr', 'w:compat'):
        target = settings_el.find(qn(tag))
        if target is not None:
            target.addprevious(uf)
            return
    settings_el.append(uf)


# ---------------------------------------------------------------- 样式与编号自检/注入（FB-005）
def _find_builtin_heading_style(doc, level: int):
    target_name = f'heading {level}'
    for st in doc.styles:
        if getattr(st, 'type', None) != 1:  # WD_STYLE_TYPE.PARAGRAPH == 1
            continue
        nm_el = st._element.find(qn('w:name'))
        nm_val = (nm_el.get(qn('w:val')) or '').strip().lower() if nm_el is not None else ''
        if nm_val == target_name or (st.name or '').strip().lower() == target_name:
            return st
    return None


def _style_has_numpr(doc, style_id: str | None) -> bool:
    if not style_id:
        return False
    styles_el = doc.styles.element
    by_id = {
        st.get(qn('w:styleId')): st
        for st in styles_el.findall(qn('w:style'))
        if st.get(qn('w:styleId'))
    }
    cur = style_id
    for _ in range(10):
        st = by_id.get(cur)
        if st is None:
            return False
        ppr = st.find(qn('w:pPr'))
        if ppr is not None:
            npr = ppr.find(qn('w:numPr'))
            if npr is not None:
                nid = npr.find(qn('w:numId'))
                if nid is not None:
                    val = (nid.get(qn('w:val')) or '').strip()
                    return bool(val and val != '0')
        bo = st.find(qn('w:basedOn'))
        cur = bo.get(qn('w:val')) if bo is not None else None
        if not cur:
            return False
    return False


def _paragraph_has_numpr(p, doc) -> bool:
    ppr = p._p.find(qn('w:pPr'))
    if ppr is not None:
        npr = ppr.find(qn('w:numPr'))
        if npr is not None:
            nid = npr.find(qn('w:numId'))
            if nid is not None:
                val = (nid.get(qn('w:val')) or '').strip()
                return bool(val and val != '0')
        ps = ppr.find(qn('w:pStyle'))
        if ps is not None:
            return _style_has_numpr(doc, ps.get(qn('w:val')))
    return False


def _doc_has_heading1_paragraph(doc) -> bool:
    h1 = _find_builtin_heading_style(doc, 1)
    if h1 is None:
        return False
    h1_id = h1.style_id
    for p in doc.element.body.iter(qn('w:p')):
        ps = p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        if ps is not None and ps.get(qn('w:val')) == h1_id:
            return True
    return False


def _get_or_create_numbering_root(doc):
    """获取文档的 <w:numbering> 根元素；若模板缺少 numbering.xml 则按 OOXML 标准动态创建。"""
    try:
        return doc.part.numbering_part.numbering_definitions._numbering
    except NotImplementedError:
        from docx.opc.constants import CONTENT_TYPE as CT
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        from docx.opc.packuri import PackURI
        from docx.parts.numbering import NumberingPart

        pkg = doc.part.package
        num_el = parse_xml(f'<w:numbering {nsdecls("w")}/>')
        part = NumberingPart(PackURI('/word/numbering.xml'), CT.WML_NUMBERING, num_el, pkg)
        doc.part.relate_to(part, RT.NUMBERING)
        return part.numbering_definitions._numbering


def _ensure_chapter_heading_numbering(
    doc,
    *,
    lvl1_text: str = '第%1章',
    lvl2_text: str = '%1.%2',
    lvl3_text: str = '%1.%2.%3',
    head_east: str = '黑体',
    ascii_font: str = 'Times New Roman',
) -> tuple[bool, dict[int, str]]:
    """确保文档 Heading 1/2/3 绑定了合法的多级自动编号（满足 STYLEREF 1 \\s 与 REF \\w 前提）。"""
    h_styles = {lvl: _find_builtin_heading_style(doc, lvl) for lvl in (1, 2, 3)}
    h1 = h_styles[1]
    if h1 is None:
        return False, {}
    style_names = {lvl: st.name for lvl, st in h_styles.items() if st is not None}

    if _style_has_numpr(doc, h1.style_id):
        return True, style_names

    try:
        num_root = _get_or_create_numbering_root(doc)
    except Exception:
        return False, style_names

    abs_ids = [
        int(a.get(qn('w:abstractNumId')))
        for a in num_root.findall(qn('w:abstractNum'))
        if (a.get(qn('w:abstractNumId')) or '').isdigit()
    ]
    num_ids = [
        int(n.get(qn('w:numId')))
        for n in num_root.findall(qn('w:num'))
        if (n.get(qn('w:numId')) or '').isdigit()
    ]
    new_abs_id = str(max(abs_ids, default=0) + 1)
    new_num_id = str(max(num_ids, default=0) + 1)

    lvl_specs = [
        (0, False, h_styles[1].style_id if h_styles[1] else None, lvl1_text),
        (1, True, h_styles[2].style_id if h_styles[2] else None, lvl2_text),
        (2, True, h_styles[3].style_id if h_styles[3] else None, lvl3_text),
    ]

    # 严格按 Word / ECMA-376 顺序构造：start -> numFmt -> pStyle -> isLgl -> suff -> lvlText -> lvlJc -> rPr
    # （多级列表子级默认随父级自动重启，不写 lvlRestart 避免低版本/本地化 Word 误重置子级编号）
    abs_el = OxmlElement('w:abstractNum')
    abs_el.set(qn('w:abstractNumId'), new_abs_id)
    mlt = OxmlElement('w:multiLevelType')
    mlt.set(qn('w:val'), 'multilevel')
    abs_el.append(mlt)

    for ilvl, use_lgl, sid, ltext in lvl_specs:
        lvl = OxmlElement('w:lvl')
        lvl.set(qn('w:ilvl'), str(ilvl))
        st_el = OxmlElement('w:start')
        st_el.set(qn('w:val'), '1')
        lvl.append(st_el)
        nf_el = OxmlElement('w:numFmt')
        nf_el.set(qn('w:val'), 'decimal')
        lvl.append(nf_el)
        if sid:
            ps_el = OxmlElement('w:pStyle')
            ps_el.set(qn('w:val'), sid)
            lvl.append(ps_el)
        if use_lgl:
            lvl.append(OxmlElement('w:isLgl'))
        sf_el = OxmlElement('w:suff')
        sf_el.set(qn('w:val'), 'space')
        lvl.append(sf_el)
        lt_el = OxmlElement('w:lvlText')
        lt_el.set(qn('w:val'), ltext)
        lvl.append(lt_el)
        jc_el = OxmlElement('w:lvlJc')
        jc_el.set(qn('w:val'), 'left')
        lvl.append(jc_el)
        rpr = OxmlElement('w:rPr')
        rf = OxmlElement('w:rFonts')
        rf.set(qn('w:ascii'), ascii_font)
        rf.set(qn('w:hAnsi'), ascii_font)
        rf.set(qn('w:eastAsia'), head_east)
        rf.set(qn('w:cs'), ascii_font)
        rf.set(qn('w:hint'), 'eastAsia')
        rpr.append(rf)
        rpr.append(OxmlElement('w:b'))
        lvl.append(rpr)
        abs_el.append(lvl)

    # ECMA-376：所有 abstractNum 必须排在第一个 w:num 之前
    children = list(num_root)
    first_num_idx = next((i for i, c in enumerate(children) if c.tag == qn('w:num')), len(children))
    num_root.insert(first_num_idx, abs_el)

    num_el = OxmlElement('w:num')
    num_el.set(qn('w:numId'), new_num_id)
    ani = OxmlElement('w:abstractNumId')
    ani.set(qn('w:val'), new_abs_id)
    num_el.append(ani)
    num_root.append(num_el)

    # 将 numPr 挂到 Heading 1/2/3 样式上（ECMA-376 CT_PPr 顺序）
    for ilvl, _, _, _ in lvl_specs:
        st_obj = h_styles[ilvl + 1]
        if st_obj is None:
            continue
        ppr = st_obj._element.find(qn('w:pPr'))
        if ppr is None:
            ppr = OxmlElement('w:pPr')
            st_obj._element.append(ppr)
        npr = OxmlElement('w:numPr')
        il_el = OxmlElement('w:ilvl')
        il_el.set(qn('w:val'), str(ilvl))
        ni_el = OxmlElement('w:numId')
        ni_el.set(qn('w:val'), new_num_id)
        npr.append(il_el)
        npr.append(ni_el)
        _ordered_set_ppr(ppr, npr)

    return True, style_names


def _clean_image_stream(img_path: Path) -> tuple[io.BytesIO, tuple[int, int] | None]:
    raw, _, w_px, h_px, _ = clean_image_bytes(img_path)
    size_px = (w_px, h_px) if (w_px and h_px) else None
    return io.BytesIO(raw), size_px


# ---------------------------------------------------------------- 表格型模板原位填表原语（FB-012）
def _cell_meta(tc) -> tuple[int, str | None, float | None]:
    tcPr = tc.find(qn('w:tcPr'))
    grid_span = 1
    v_merge = None
    width_cm = None
    if tcPr is not None:
        gs = tcPr.find(qn('w:gridSpan'))
        if gs is not None and (gs.get(qn('w:val')) or '').isdigit():
            grid_span = int(gs.get(qn('w:val')))
        vm = tcPr.find(qn('w:vMerge'))
        if vm is not None:
            v_merge = vm.get(qn('w:val')) or 'continue'
        tcw = tcPr.find(qn('w:tcW'))
        if tcw is not None and tcw.get(qn('w:type')) in (None, 'dxa'):
            w_val = tcw.get(qn('w:w'))
            if w_val and w_val.isdigit():
                width_cm = round(int(w_val) / 566.93, 2)
    return grid_span, v_merge, width_cm


def inspect_template(doc) -> list[dict]:
    """扫描任意 .docx 模板中的全部表格、合并单元格结构与占位提示，返回结构化摘要列表。"""
    results: list[dict] = []
    for ti, tbl in enumerate(doc.tables):
        # 持有 CT_Tc 对象集合而非 id(tc)，避免 lxml 代理回收复用内存地址导致误判重复单元格
        seen_tcs: set = set()
        cells_info: list[dict] = []
        row_cell_matrix = [row.cells for row in tbl.rows]
        ncols = max((len(rc) for rc in row_cell_matrix), default=0)
        for ri, row_cells in enumerate(row_cell_matrix):
            for ci, cell in enumerate(row_cells):
                tc = cell._tc
                is_dup = tc in seen_tcs
                seen_tcs.add(tc)
                grid_span, v_merge, width_cm = _cell_meta(tc)
                txt = re.sub(r'\s+', ' ', cell.text or '').strip()
                cells_info.append({
                    'row': ri,
                    'col': ci,
                    'grid_span': grid_span,
                    'v_merge': v_merge,
                    'width_cm': width_cm,
                    'text': txt[:80],
                    'is_merged_dup': is_dup,
                    'has_placeholder': (not txt) or bool(PLACEHOLDER_CELL_RE.search(txt)),
                })
        results.append({
            'table_index': ti,
            'rows': len(tbl.rows),
            'cols': ncols,
            'cells': cells_info,
        })
    return results


def find_cell_by_label(
    doc,
    label_pattern: str | re.Pattern,
    offset: tuple[int, int] = (0, 1),
    *,
    table_index: int | None = None,
):
    """按左侧/上方/自身标签单元格定位目标填写单元格（自动跨越被合并列/行，避免落回同一单元格）。"""
    rx = re.compile(label_pattern) if isinstance(label_pattern, str) else label_pattern
    dr, dc = offset
    tables = (
        [(table_index, doc.tables[table_index])]
        if table_index is not None and 0 <= table_index < len(doc.tables)
        else list(enumerate(doc.tables))
    )

    for _, tbl in tables:
        row_matrix = [r.cells for r in tbl.rows]
        n_rows = len(row_matrix)
        for ri in range(n_rows):
            row_cells = row_matrix[ri]
            n_cols = len(row_cells)
            for ci in range(n_cols):
                cell = row_cells[ci]
                compact = re.sub(r'[\s\u3000]+', '', cell.text or '')
                raw_txt = (cell.text or '').strip()
                if not (rx.search(compact) or rx.search(raw_txt)):
                    continue
                src_tc = cell._tc
                if dr == 0 and dc != 0:
                    step = 1 if dc > 0 else -1
                    remaining = abs(dc)
                    cur = ci
                    prev_tc = src_tc
                    while 0 <= cur + step < n_cols and remaining > 0:
                        cur += step
                        cand_tc = row_cells[cur]._tc
                        if cand_tc != prev_tc:
                            remaining -= 1
                            prev_tc = cand_tc
                    if remaining == 0 and row_cells[cur]._tc != src_tc:
                        return row_cells[cur]
                elif dc == 0 and dr != 0:
                    step = 1 if dr > 0 else -1
                    remaining = abs(dr)
                    cur = ri
                    prev_tc = src_tc
                    while 0 <= cur + step < n_rows and remaining > 0:
                        cur += step
                        cand_row = row_matrix[cur]
                        if ci >= len(cand_row):
                            break
                        cand_tc = cand_row[ci]._tc
                        if cand_tc != prev_tc:
                            remaining -= 1
                            prev_tc = cand_tc
                    if remaining == 0 and row_matrix[cur][ci]._tc != src_tc:
                        return row_matrix[cur][ci]
                else:
                    tr = ri + dr
                    tc_col = ci + dc
                    if 0 <= tr < n_rows and 0 <= tc_col < len(row_matrix[tr]):
                        return row_matrix[tr][tc_col]
    return None


def _clear_cell_content_preserve_tcpr(cell) -> None:
    """清空单元格内全部段落与嵌套表格，完整保留 <w:tcPr>（边框、底纹、列宽、合并跨度零改动）。"""
    tc = cell._tc
    for ch in list(tc):
        if ch.tag != qn('w:tcPr'):
            tc.remove(ch)


def _ensure_cell_ends_with_paragraph(cell) -> None:
    """OOXML 强制约束：单元格至少包含一个段落，且嵌套表格后必须跟一个段落。"""
    tc = cell._tc
    content_children = [ch for ch in tc if ch.tag != qn('w:tcPr')]
    if not content_children or content_children[-1].tag != qn('w:p'):
        p = OxmlElement('w:p')
        ppr = OxmlElement('w:pPr')
        sp = OxmlElement('w:spacing')
        sp.set(qn('w:before'), '0')
        sp.set(qn('w:after'), '0')
        sp.set(qn('w:line'), '240')
        sp.set(qn('w:lineRule'), 'auto')
        ppr.append(sp)
        p.append(ppr)
        tc.append(p)


def fill_cell(
    cell,
    content,
    *,
    builder: 'ReportDocxBuilder | None' = None,
    clear_placeholder: bool = True,
    first_line_chars: int = 0,
):
    """原位填充已有 Word 表格单元格（零破坏原边框、底纹、宽度与合并结构，解决 FB-012）。

    content 支持：
      - str：按空行/换行拆为正文段写入（支持行内格式与 [@fig:]/[@tbl:]/[@code:]/[@sec:]）；
      - list[str | dict]：结构化块列表，dict 支持 type = 'p' | 'heading' | 'figure' | 'table' | 'code' | 'equation'。
    """
    if builder is None:
        raise ValueError('fill_cell() 需要传入 ReportDocxBuilder 实例（或直接调用 builder.fill_cell(...)）')
    return builder.fill_cell(
        cell, content, clear_placeholder=clear_placeholder, first_line_chars=first_line_chars
    )


# ---------------------------------------------------------------- 主构建器
class ReportDocxBuilder:
    """Template-agnostic helper that writes native Word SEQ captions, Ctrl+Click REF fields, and cell fills."""

    def __init__(
        self,
        doc,
        *,
        numbering_mode: str = 'flat',
        chapter_numbering_strategy: str = 'auto',
        chapter_lvl1_text: str = '第%1章',
        body_east: str = '宋体',
        head_east: str = '黑体',
        ascii_font: str = 'Times New Roman',
        code_font: str = 'Consolas',
        body_size: float = 12,
        caption_size: float = 10.5,
        line_spacing: float = 1.35,
    ):
        if numbering_mode not in ('flat', 'chapter'):
            raise ValueError("numbering_mode 仅支持 'flat' 或 'chapter'")
        if chapter_numbering_strategy not in ('auto', 'fallback', 'strict'):
            raise ValueError("chapter_numbering_strategy 仅支持 'auto'、'fallback' 或 'strict'")

        self.doc = doc
        self.numbering_mode = numbering_mode
        self.chapter_numbering_strategy = chapter_numbering_strategy
        self.chapter_lvl1_text = chapter_lvl1_text
        self.body_east = body_east
        self.head_east = head_east
        self.ascii_font = ascii_font
        self.code_font = code_font
        self.body_size = body_size
        self.caption_size = caption_size
        self.line_spacing = line_spacing

        self.warnings: list[str] = []
        self._heading_style_names: dict[int, str] = {}
        self._chapter_headings_emitted = 0
        self._chapter_no = 0
        self._sec_counters: dict[int, int] = {1: 0, 2: 0, 3: 0}
        self._counters: dict[str, int] = {k: 0 for k in CN_TO_KIND_PREFIX}
        self._bm_id = self._scan_max_bookmark_id(doc) + 1
        self._bm_seq = 1

        # key = (kind_prefix, ref_id) -> {'bm': str, 'cached': str, 'defined': bool, 'has_numpr': bool}
        self._targets: dict[tuple[str, str], dict] = {}
        # key = (kind_prefix, ref_id) -> list[(instr_el, t_el, kind_raw)]
        self._pending_refs: dict[tuple[str, str], list[tuple]] = {}

        if self.numbering_mode == 'chapter':
            self._init_chapter_mode()

    def _init_chapter_mode(self) -> None:
        h1 = _find_builtin_heading_style(self.doc, 1)
        has_existing_num = h1 is not None and _style_has_numpr(self.doc, h1.style_id)
        if has_existing_num:
            for lvl in (1, 2, 3):
                st = _find_builtin_heading_style(self.doc, lvl)
                if st is not None:
                    self._heading_style_names[lvl] = st.name
            return

        if self.chapter_numbering_strategy == 'strict':
            raise ValueError(
                'chapter 模式要求模板内置 Heading 1 样式已配置多级自动编号（numPr），'
                '否则 Word 刷新 STYLEREF 1 \\s 会报错。请改用 chapter_numbering_strategy="auto" 或 numbering_mode="flat"。'
            )
        if self.chapter_numbering_strategy == 'fallback':
            self.numbering_mode = 'flat'
            self.warnings.append('模板 Heading 1 未挂接自动编号，已按 fallback 策略安全回退为 numbering_mode="flat"')
            return

        ok, names = _ensure_chapter_heading_numbering(
            self.doc,
            lvl1_text=self.chapter_lvl1_text,
            head_east=self.head_east,
            ascii_font=self.ascii_font,
        )
        if ok:
            self._heading_style_names = names
        else:
            self.numbering_mode = 'flat'
            self.warnings.append('无法为当前文档注入 Heading 1 自动编号，已安全回退为 numbering_mode="flat"')

    @staticmethod
    def _scan_max_bookmark_id(doc) -> int:
        mx = 100
        for bm in doc.element.body.iter(qn('w:bookmarkStart')):
            v = bm.get(qn('w:id'))
            if v and v.isdigit():
                mx = max(mx, int(v))
        return mx

    def _alloc_bm_id(self) -> str:
        bid = str(self._bm_id)
        self._bm_id += 1
        return bid

    def _alloc_bm_name(self) -> str:
        name = f'_RefRH{self._bm_seq:04d}'
        self._bm_seq += 1
        return name

    def _get_or_reserve_target(self, kind_prefix: str, ref_id: str) -> dict:
        key = (kind_prefix, ref_id)
        tgt = self._targets.get(key)
        if tgt is None:
            tgt = {
                'bm': self._alloc_bm_name(),
                'cached': f'[{kind_prefix}:{ref_id}]',
                'defined': False,
                'has_numpr': False,
            }
            self._targets[key] = tgt
        return tgt

    @staticmethod
    def _ref_instr_for(kind_raw: str, bm_name: str, has_numpr: bool) -> str:
        if kind_raw == 'sec' and has_numpr:
            return f'REF {bm_name} \\w \\h \\* MERGEFORMAT'
        return f'REF {bm_name} \\h \\* MERGEFORMAT'

    def _define_target(self, kind_prefix: str, ref_id: str, cached_label: str, *, has_numpr: bool = False) -> str:
        tgt = self._get_or_reserve_target(kind_prefix, ref_id)
        tgt['cached'] = cached_label
        tgt['defined'] = True
        tgt['has_numpr'] = has_numpr
        for instr_el, t_el, kind_raw in self._pending_refs.pop((kind_prefix, ref_id), []):
            t_el.text = cached_label
            instr_el.text = f" {self._ref_instr_for(kind_raw, tgt['bm'], has_numpr)} "
        return tgt['bm']

    def next_chapter(self, chapter_no: int | None = None) -> int:
        """Advance chapter counter (used when numbering_mode='chapter') and reset per-chapter SEQ counters."""
        self._chapter_no = (self._chapter_no + 1) if chapter_no is None else int(chapter_no)
        self._sec_counters[1] = self._chapter_no
        self._sec_counters[2] = 0
        self._sec_counters[3] = 0
        for k in self._counters:
            self._counters[k] = 0
        return self._chapter_no

    # ---------------------------------------------------------------- 行内富文本与交叉引用（复用 core/inline_parser）
    def add_inline(
        self,
        p,
        text: str,
        *,
        east: str | None = None,
        ascii_font: str | None = None,
        size: float | None = None,
        bold: bool = False,
        italic: bool = False,
        color: str | None = None,
    ):
        """Render inline text using core.inline_parser + native Word REF \\h cross-references."""
        if not text:
            return
        east = east or self.body_east
        ascii_font = ascii_font or self.ascii_font
        size = self.body_size if size is None else size

        for kind, val in parse_inline(str(text)):
            if kind == 'ref' and ':' in val:
                kind_raw, ref_id = val.split(':', 1)
                kind_raw = kind_raw.strip().lower()
                ref_id = ref_id.strip()
                norm_kind = 'cite' if kind_raw == 'citesubj' else kind_raw
                tgt = self._get_or_reserve_target(norm_kind, ref_id)
                instr = self._ref_instr_for(kind_raw, tgt['bm'], tgt['has_numpr'])
                vert = 'superscript' if kind_raw == 'cite' else None
                instr_el, t_el = append_complex_field(
                    p, instr, tgt['cached'],
                    east=east, ascii_font=ascii_font, size=size,
                    bold=bold, italic=italic, color=color,
                    hint=(vert is None), vert_align=vert, return_instr=True,
                )
                if not tgt['defined']:
                    self._pending_refs.setdefault((norm_kind, ref_id), []).append((instr_el, t_el, kind_raw))
            elif kind == 'bold':
                r = p.add_run(val)
                set_run_font(r, east=east, ascii_font=ascii_font, size=size, bold=True, italic=italic, color=color)
            elif kind == 'italic':
                r = p.add_run(val)
                set_run_font(r, east=east, ascii_font=ascii_font, size=size, bold=bold, italic=True, color=color)
            elif kind == 'sup':
                r = p.add_run(val)
                set_run_font(r, east=east, ascii_font=ascii_font, size=size, bold=bold, italic=italic,
                             color=color, hint=False, vert_align='superscript')
            elif kind == 'sub':
                r = p.add_run(val)
                set_run_font(r, east=east, ascii_font=ascii_font, size=size, bold=bold, italic=italic,
                             color=color, hint=False, vert_align='subscript')
            else:
                r = p.add_run(val)
                set_run_font(r, east=east, ascii_font=ascii_font, size=size, bold=bold, italic=italic, color=color)

    # ---------------------------------------------------------------- 段落与标题
    def add_body(
        self,
        text: str,
        *,
        container=None,
        first_line_chars: int = 2,
        space_before: float = 0,
        space_after: float = 4,
        line_spacing: float | None = None,
        size: float | None = None,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    ):
        container = container or self.doc
        size = self.body_size if size is None else size
        if isinstance(align, str):
            align = ALIGN_MAP.get(align.strip().lower(), WD_ALIGN_PARAGRAPH.JUSTIFY)
        p = container.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = self.line_spacing if line_spacing is None else line_spacing
        if first_line_chars:
            ppr = p._p.get_or_add_pPr()
            ind = OxmlElement('w:ind')
            ind.set(qn('w:firstLineChars'), str(first_line_chars * 100))
            ind.set(qn('w:firstLine'), str(int(round(size * 20 * first_line_chars))))
            _ordered_set_ppr(ppr, ind)
        self.add_inline(p, text, size=size)
        return p

    def add_heading(
        self,
        text: str,
        *,
        level: int = 1,
        ref_id: str | None = None,
        cached_sec_label: str | None = None,
        container=None,
        size: float | None = None,
        space_before: float | None = None,
        space_after: float | None = None,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        style_name: str | None = None,
    ):
        container = container or self.doc
        lvl = max(1, min(6, int(level)))
        lvl0 = lvl - 1
        if lvl == 1 and self.numbering_mode == 'chapter':
            self.next_chapter()
            self._chapter_headings_emitted += 1
        elif lvl == 2 and self.numbering_mode == 'chapter':
            self._sec_counters[2] += 1
            self._sec_counters[3] = 0
        elif lvl == 3 and self.numbering_mode == 'chapter':
            self._sec_counters[3] += 1

        p = container.add_paragraph()
        resolved_style = style_name
        if resolved_style is None and self.numbering_mode == 'chapter' and lvl in self._heading_style_names:
            resolved_style = self._heading_style_names[lvl]
        if resolved_style:
            try:
                p.style = resolved_style
            except KeyError:
                pass

        p.alignment = align
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_before = Pt(space_before if space_before is not None else (10 if lvl0 == 0 else 8))
        p.paragraph_format.space_after = Pt(space_after if space_after is not None else (4 if lvl0 == 0 else 3))

        ppr = p._p.get_or_add_pPr()
        if not resolved_style and ppr.find(qn('w:outlineLvl')) is None:
            ol = OxmlElement('w:outlineLvl')
            ol.set(qn('w:val'), str(lvl0))
            _ordered_set_ppr(ppr, ol)

        h_size = size if size is not None else ({0: 14, 1: 13, 2: 12}.get(lvl0, 12))
        has_numpr = _paragraph_has_numpr(p, self.doc)
        text_str = str(text)

        if ref_id:
            if has_numpr:
                if cached_sec_label:
                    cached = cached_sec_label
                elif lvl == 1:
                    cached = self.chapter_lvl1_text.replace('%1', str(self._chapter_no or 1))
                elif lvl == 2:
                    cached = f"{self._sec_counters[1] or 1}.{self._sec_counters[2] or 1}"
                elif lvl == 3:
                    cached = f"{self._sec_counters[1] or 1}.{self._sec_counters[2] or 1}.{self._sec_counters[3] or 1}"
                else:
                    cached = text_str.split()[0]
                bm_name = self._define_target('sec', ref_id, cached, has_numpr=True)
                bid = self._alloc_bm_id()
                bm_s = OxmlElement('w:bookmarkStart')
                bm_s.set(qn('w:id'), bid)
                bm_s.set(qn('w:name'), bm_name)
                p._p.append(bm_s)
                r = p.add_run(text_str)
                set_run_font(r, east=self.head_east, ascii_font=self.ascii_font, size=h_size, bold=True)
                bm_e = OxmlElement('w:bookmarkEnd')
                bm_e.set(qn('w:id'), bid)
                p._p.append(bm_e)
            else:
                # FB-005：无 numPr 时严禁使用 REF \w（Word 会求值为 0）；
                # 仅给编号前缀（如“第1节”“2.1”“1”）挂书签，无编号前缀则给整段标题挂书签，配合普通 REF \h
                m_pfx = HEADING_PREFIX_RE.match(text_str.strip())
                if m_pfx:
                    bm_part = m_pfx.group(1)
                    rest_part = m_pfx.group(2)
                else:
                    bm_part = text_str
                    rest_part = ''
                bm_name = self._define_target('sec', ref_id, bm_part, has_numpr=False)
                bid = self._alloc_bm_id()
                bm_s = OxmlElement('w:bookmarkStart')
                bm_s.set(qn('w:id'), bid)
                bm_s.set(qn('w:name'), bm_name)
                p._p.append(bm_s)
                r1 = p.add_run(bm_part)
                set_run_font(r1, east=self.head_east, ascii_font=self.ascii_font, size=h_size, bold=True)
                bm_e = OxmlElement('w:bookmarkEnd')
                bm_e.set(qn('w:id'), bid)
                p._p.append(bm_e)
                if rest_part:
                    r2 = p.add_run(rest_part)
                    set_run_font(r2, east=self.head_east, ascii_font=self.ascii_font, size=h_size, bold=True)
        else:
            r = p.add_run(text_str)
            set_run_font(r, east=self.head_east, ascii_font=self.ascii_font, size=h_size, bold=True)
        return p

    # ---------------------------------------------------------------- 原生 SEQ 题注
    def _use_chapter_styleref(self) -> bool:
        if self.numbering_mode != 'chapter':
            return False
        if self._chapter_headings_emitted > 0 or _doc_has_heading1_paragraph(self.doc):
            return True
        if self.chapter_numbering_strategy == 'strict':
            raise ValueError('chapter 模式下在调用 add_caption() 前必须先插入至少一个 level=1 标题（Heading 1）')
        self.warnings.append('在插入 level=1 标题前调用了 add_caption()，该题注已安全降级为扁平 SEQ 编号以防 STYLEREF 报错')
        return False

    def add_caption(
        self,
        kind_cn: str,
        title: str,
        *,
        ref_id: str | None = None,
        container=None,
        keep_next: bool = False,
        sep_spaces: str = ' ',
    ):
        """Emit a native Word SEQ caption wrapped with a hidden _Ref bookmark (covers label+number only)."""
        if kind_cn not in CN_TO_KIND_PREFIX:
            raise ValueError(f'不支持的题注类型：{kind_cn}（可选：{list(CN_TO_KIND_PREFIX)}）')
        container = container or self.doc
        kind_prefix = CN_TO_KIND_PREFIX[kind_cn]

        clean_title = re.sub(rf'^{re.escape(kind_cn)}\s*\d+(?:[-—–\u2011.]\d+)?\s*', '', str(title).strip())

        self._counters[kind_cn] += 1
        seq_no = self._counters[kind_cn]
        use_chap = self._use_chapter_styleref()
        if use_chap:
            chap = self._chapter_no or 1
            cached_label = f'{kind_cn}{chap}{NBHYPHEN}{seq_no}'
        else:
            cached_label = f'{kind_cn}{seq_no}'

        bm_name = self._define_target(kind_prefix, ref_id, cached_label) if ref_id else self._alloc_bm_name()

        p = container.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4 if keep_next else 2)
        p.paragraph_format.space_after = Pt(2 if keep_next else 6)
        p.paragraph_format.keep_with_next = keep_next
        p.paragraph_format.line_spacing = 1.15

        bid = self._alloc_bm_id()
        bm_s = OxmlElement('w:bookmarkStart')
        bm_s.set(qn('w:id'), bid)
        bm_s.set(qn('w:name'), bm_name)
        p._p.append(bm_s)

        r_lbl = p.add_run(kind_cn)
        set_run_font(r_lbl, east=self.body_east, ascii_font=self.ascii_font, size=self.caption_size, bold=True)

        if use_chap:
            chap = self._chapter_no or 1
            append_complex_field(
                p, 'STYLEREF 1 \\s', str(chap),
                east=self.body_east, ascii_font=self.ascii_font, size=self.caption_size, bold=True, hint=False,
            )
            r_hy = p.add_run(NBHYPHEN)
            set_run_font(r_hy, east=self.body_east, ascii_font=self.ascii_font, size=self.caption_size, bold=True, hint=False)
            seq_instr = f'SEQ {kind_cn} \\* ARABIC \\s 1'
        else:
            seq_instr = f'SEQ {kind_cn} \\* ARABIC'

        append_complex_field(
            p, seq_instr, str(seq_no),
            east=self.body_east, ascii_font=self.ascii_font, size=self.caption_size, bold=True, hint=False,
        )

        bm_e = OxmlElement('w:bookmarkEnd')
        bm_e.set(qn('w:id'), bid)
        p._p.append(bm_e)

        if clean_title:
            self.add_inline(p, sep_spaces + clean_title, east=self.body_east, size=self.caption_size, bold=True)
        return p

    # ---------------------------------------------------------------- 插图 / 表格 / 代码块 / 公式
    def add_figure(
        self,
        img_path: str | Path,
        caption: str,
        *,
        ref_id: str | None = None,
        container=None,
        width_cm: float = 13.6,
        max_height_cm: float | None = None,
    ):
        container = container or self.doc
        img_path = Path(img_path)
        if not img_path.is_file():
            raise FileNotFoundError(f'插图文件不存在：{img_path}')
        stream, size_px = _clean_image_stream(img_path)

        final_w = width_cm
        if max_height_cm and size_px and size_px[0] > 0 and size_px[1] > 0:
            est_h = width_cm * (size_px[1] / size_px[0])
            if est_h > max_height_cm:
                final_w = width_cm * (max_height_cm / est_h)

        p = container.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(stream, width=Cm(final_w))

        return self.add_caption('图', caption, ref_id=ref_id, container=container, keep_next=False)

    def add_table(
        self,
        caption: str,
        headers: list[str],
        rows: list[list[str]],
        *,
        widths_cm: list[float] | None = None,
        align: list[str] | None = None,
        ref_id: str | None = None,
        container=None,
        font_size: float = 10.5,
        header_fill: str = 'EFEFEF',
        total_width_cm: float = 14.2,
    ):
        """生成全框线数据表（安全归一化不齐列数/列宽/对齐，且严格遵守 ECMA-376 tcPr 顺序，解决 FB-007）。"""
        container = container or self.doc
        if caption:
            self.add_caption('表', caption, ref_id=ref_id, container=container, keep_next=True)

        headers_list = list(headers or [])
        rows_list = [list(r or []) for r in (rows or [])]
        ncols = max([len(headers_list)] + [len(r) for r in rows_list]) if (headers_list or rows_list) else 1

        norm_headers = [headers_list[i] if i < len(headers_list) else '' for i in range(ncols)]
        norm_rows = [
            [r[i] if i < len(r) else '' for i in range(ncols)]
            for r in rows_list
        ]

        if not widths_cm:
            norm_widths = [round(total_width_cm / ncols, 2)] * ncols
        else:
            w_in = [float(x) for x in widths_cm if float(x) > 0]
            if len(w_in) >= ncols:
                norm_widths = w_in[:ncols]
            elif w_in:
                rem = max(1.5, total_width_cm - sum(w_in))
                pad_each = round(rem / (ncols - len(w_in)), 2)
                norm_widths = w_in + [pad_each] * (ncols - len(w_in))
            else:
                norm_widths = [round(total_width_cm / ncols, 2)] * ncols

        align_list = list(align or [])
        norm_aligns = []
        for ci in range(ncols):
            if ci < len(align_list):
                a_raw = align_list[ci]
                norm_aligns.append(
                    ALIGN_MAP.get(a_raw.strip().lower(), WD_ALIGN_PARAGRAPH.LEFT)
                    if isinstance(a_raw, str)
                    else a_raw
                )
            else:
                norm_aligns.append(WD_ALIGN_PARAGRAPH.CENTER if ci == 0 else WD_ALIGN_PARAGRAPH.LEFT)

        all_rows = ([norm_headers] if headers_list else []) + norm_rows
        if not all_rows:
            all_rows = [[''] * ncols]

        tbl = container.add_table(rows=len(all_rows), cols=ncols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False

        tblPr = tbl._tbl.tblPr
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="555555"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="555555"/>'
            '</w:tblBorders>'
        ))

        has_header = bool(headers_list)
        for r_idx, row_vals in enumerate(all_rows):
            is_hdr = has_header and r_idx == 0
            tr = tbl.rows[r_idx]
            trPr = tr._tr.get_or_add_trPr()
            trPr.append(OxmlElement('w:cantSplit'))
            if is_hdr:
                trPr.append(OxmlElement('w:tblHeader'))
            for c_idx in range(ncols):
                val = row_vals[c_idx]
                cell = tr.cells[c_idx]
                tcPr = cell._tc.get_or_add_tcPr()
                # 严格按 ECMA-376 CT_TcPr 顺序：tcW -> shd -> tcMar -> vAlign（解决 FB-007）
                tcW = OxmlElement('w:tcW')
                tcW.set(qn('w:w'), str(int(round(norm_widths[c_idx] * 567))))
                tcW.set(qn('w:type'), 'dxa')
                _ordered_set_tcpr(tcPr, tcW)

                if is_hdr and header_fill:
                    _ordered_set_tcpr(tcPr, parse_xml(f'<w:shd {nsdecls("w")} w:fill="{header_fill}"/>'))

                _ordered_set_tcpr(tcPr, parse_xml(
                    f'<w:tcMar {nsdecls("w")}>'
                    '<w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
                    '<w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>'
                    '</w:tcMar>'
                ))
                v_al = OxmlElement('w:vAlign')
                v_al.set(qn('w:val'), 'center')
                _ordered_set_tcpr(tcPr, v_al)

                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.15
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if is_hdr else norm_aligns[c_idx]
                self.add_inline(
                    p, str(val),
                    east=self.head_east if is_hdr else self.body_east,
                    size=font_size, bold=is_hdr,
                )

        sp = container.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)
        return tbl

    def add_code_block(
        self,
        caption: str,
        code_text: str,
        *,
        ref_id: str | None = None,
        kind_cn: str = '代码',
        container=None,
        font_size: float = 8.5,
        width_cm: float = 14.4,
    ):
        container = container or self.doc
        if caption:
            self.add_caption(kind_cn, caption, ref_id=ref_id, container=container, keep_next=True)

        tbl = container.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        cell = tbl.rows[0].cells[0]
        tcPr = cell._tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:w'), str(int(round(width_cm * 567))))
        tcW.set(qn('w:type'), 'dxa')
        _ordered_set_tcpr(tcPr, tcW)
        _ordered_set_tcpr(tcPr, parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
            '<w:left w:val="single" w:sz="12" w:space="0" w:color="888888"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
            '</w:tcBorders>'
        ))
        _ordered_set_tcpr(tcPr, parse_xml(f'<w:shd {nsdecls("w")} w:fill="F7F7F7"/>'))
        _ordered_set_tcpr(tcPr, parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            '<w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/>'
            '<w:left w:w="140" w:type="dxa"/><w:right w:w="120" w:type="dxa"/>'
            '</w:tcMar>'
        ))

        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        pPr = p._p.get_or_add_pPr()
        snap = OxmlElement('w:snapToGrid')
        snap.set(qn('w:val'), '0')
        _ordered_set_ppr(pPr, snap)
        r = p.add_run(code_text)
        set_run_font(r, east=self.body_east, ascii_font=self.code_font, size=font_size, hint=False)

        sp = container.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        return tbl

    def add_equation(
        self,
        formula_text: str,
        *,
        ref_id: str | None = None,
        container=None,
        width_cm: float = 14.2,
    ):
        """Emit a borderless 1x2 equation row with centered formula and right-aligned native SEQ number."""
        container = container or self.doc
        self._counters['公式'] += 1
        seq_no = self._counters['公式']
        use_chap = self._use_chapter_styleref()
        if use_chap:
            chap = self._chapter_no or 1
            cached_num = f'（{chap}{NBHYPHEN}{seq_no}）'
        else:
            cached_num = f'（{seq_no}）'
        bm_name = self._define_target('eq', ref_id, cached_num) if ref_id else self._alloc_bm_name()

        tbl = container.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tbl._tbl.tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        ))
        w_left, w_right = max(4.0, width_cm - 2.2), 2.2
        c0, c1 = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        for cell_i, w_cm in ((c0, w_left), (c1, w_right)):
            tcPr = cell_i._tc.get_or_add_tcPr()
            tcW = OxmlElement('w:tcW')
            tcW.set(qn('w:w'), str(int(round(w_cm * 567))))
            tcW.set(qn('w:type'), 'dxa')
            _ordered_set_tcpr(tcPr, tcW)
            v_al = OxmlElement('w:vAlign')
            v_al.set(qn('w:val'), 'center')
            _ordered_set_tcpr(tcPr, v_al)

        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.add_inline(p0, formula_text, size=self.body_size)

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        bid = self._alloc_bm_id()
        bm_s = OxmlElement('w:bookmarkStart')
        bm_s.set(qn('w:id'), bid)
        bm_s.set(qn('w:name'), bm_name)
        p1._p.append(bm_s)

        r_l = p1.add_run('（')
        set_run_font(r_l, east=self.body_east, ascii_font=self.ascii_font, size=self.body_size)
        if use_chap:
            chap = self._chapter_no or 1
            append_complex_field(p1, 'STYLEREF 1 \\s', str(chap),
                                 east=self.body_east, ascii_font=self.ascii_font, size=self.body_size, hint=False)
            r_hy = p1.add_run(NBHYPHEN)
            set_run_font(r_hy, east=self.body_east, ascii_font=self.ascii_font, size=self.body_size, hint=False)
            seq_instr = 'SEQ 公式 \\* ARABIC \\s 1'
        else:
            seq_instr = 'SEQ 公式 \\* ARABIC'
        append_complex_field(p1, seq_instr, str(seq_no),
                             east=self.body_east, ascii_font=self.ascii_font, size=self.body_size, hint=False)
        r_r = p1.add_run('）')
        set_run_font(r_r, east=self.body_east, ascii_font=self.ascii_font, size=self.body_size)

        bm_e = OxmlElement('w:bookmarkEnd')
        bm_e.set(qn('w:id'), bid)
        p1._p.append(bm_e)
        return tbl

    def add_reference_item(
        self,
        index: int,
        entry_text: str,
        *,
        ref_id: str | None = None,
        container=None,
        size: float = 10.5,
    ):
        """Emit a GB/T 7714 reference entry with optional _Ref bookmark for [@cite:id]/[@citesubj:id]."""
        container = container or self.doc
        label = f'[{index}]'
        p = container.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        ppr = p._p.get_or_add_pPr()
        ind = OxmlElement('w:ind')
        ind.set(qn('w:leftChars'), '200')
        ind.set(qn('w:hangingChars'), '200')
        _ordered_set_ppr(ppr, ind)

        if ref_id:
            bm_name = self._define_target('cite', ref_id, label)
            bid = self._alloc_bm_id()
            bm_s = OxmlElement('w:bookmarkStart')
            bm_s.set(qn('w:id'), bid)
            bm_s.set(qn('w:name'), bm_name)
            p._p.append(bm_s)
            r_num = p.add_run(label)
            set_run_font(r_num, east=self.body_east, ascii_font=self.ascii_font, size=size, hint=False)
            bm_e = OxmlElement('w:bookmarkEnd')
            bm_e.set(qn('w:id'), bid)
            p._p.append(bm_e)
        else:
            r_num = p.add_run(label)
            set_run_font(r_num, east=self.body_east, ascii_font=self.ascii_font, size=size, hint=False)

        r_txt = p.add_run(' ' + entry_text.strip())
        set_run_font(r_txt, east=self.body_east, ascii_font=self.ascii_font, size=size)
        return p

    # ---------------------------------------------------------------- 单元格原位填充（FB-012）
    def fill_cell(
        self,
        cell,
        content,
        *,
        clear_placeholder: bool = True,
        first_line_chars: int = 0,
    ):
        """保留目标单元格全部原版 tcPr（边框/底纹/宽度/合并），向单元格内原位渲染富文本/图表/代码块。"""
        _, _, cell_w_cm = _cell_meta(cell._tc)
        inner_max_w = max(5.0, (cell_w_cm - 0.8)) if (cell_w_cm and cell_w_cm > 2.0) else 12.0

        if clear_placeholder:
            _clear_cell_content_preserve_tcpr(cell)

        items = []
        if isinstance(content, str):
            items = [seg.strip() for seg in content.splitlines() if seg.strip()]
        elif isinstance(content, list):
            items = content
        elif isinstance(content, dict):
            items = [content]

        for item in items:
            if isinstance(item, str):
                self.add_body(item, container=cell, first_line_chars=first_line_chars)
                continue
            if not isinstance(item, dict):
                continue
            bt = str(item.get('type', 'p')).lower()
            if bt == 'p':
                self.add_body(
                    str(item.get('text', '')),
                    container=cell,
                    first_line_chars=int(item.get('first_line_chars', first_line_chars)),
                    size=item.get('size'),
                    align=item.get('align', WD_ALIGN_PARAGRAPH.JUSTIFY),
                )
            elif bt == 'heading':
                self.add_heading(
                    str(item.get('text', '')),
                    level=int(item.get('level', 2)),
                    ref_id=item.get('ref_id'),
                    container=cell,
                    size=item.get('size'),
                )
            elif bt == 'figure':
                w_cm = min(float(item.get('width_cm', inner_max_w)), inner_max_w)
                self.add_figure(
                    item['path'],
                    str(item.get('caption', '')),
                    ref_id=item.get('ref_id'),
                    container=cell,
                    width_cm=w_cm,
                    max_height_cm=item.get('max_height_cm'),
                )
            elif bt == 'table':
                self.add_table(
                    str(item.get('caption', '')),
                    item.get('headers') or item.get('header') or [],
                    item.get('rows') or [],
                    widths_cm=item.get('widths_cm'),
                    align=item.get('align'),
                    ref_id=item.get('ref_id'),
                    container=cell,
                    font_size=float(item.get('font_size', 10.0)),
                    total_width_cm=min(float(item.get('total_width_cm', inner_max_w)), inner_max_w),
                )
            elif bt in ('code', 'code_block'):
                w_cm = min(float(item.get('width_cm', inner_max_w)), inner_max_w)
                self.add_code_block(
                    str(item.get('caption', '')),
                    str(item.get('code', item.get('text', ''))),
                    ref_id=item.get('ref_id'),
                    kind_cn=str(item.get('kind_cn', '代码')),
                    container=cell,
                    font_size=float(item.get('font_size', 8.5)),
                    width_cm=w_cm,
                )
            elif bt == 'equation':
                w_cm = min(float(item.get('width_cm', inner_max_w)), inner_max_w)
                self.add_equation(
                    str(item.get('text', '')),
                    ref_id=item.get('ref_id'),
                    container=cell,
                    width_cm=w_cm,
                )
            else:
                raise ValueError(f'fill_cell 不支持的块类型：{bt}')

        _ensure_cell_ends_with_paragraph(cell)
        return cell

    # ---------------------------------------------------------------- 收尾与域校验
    def unresolved_refs(self) -> list[str]:
        return [f'[@{k[0]}:{k[1]}]' for k, v in self._targets.items() if not v['defined']]

    def finalize(
        self,
        *,
        strict: bool = True,
        author: str | None = None,
        title: str | None = None,
    ) -> list[str]:
        """Write updateFields=true, sanitize core_properties watermarks, and verify all refs resolved."""
        ensure_update_fields(self.doc)
        props = self.doc.core_properties
        if props.comments and META_WATERMARK_RE.search(props.comments):
            props.comments = ''
        if author is not None:
            props.author = author
            props.last_modified_by = author
        else:
            if props.author and (META_WATERMARK_RE.search(props.author) or TEMPLATE_RESIDUAL_AUTHOR_RE.match(props.author)):
                props.author = ''
            if props.last_modified_by and (
                META_WATERMARK_RE.search(props.last_modified_by)
                or TEMPLATE_RESIDUAL_AUTHOR_RE.match(props.last_modified_by)
            ):
                props.last_modified_by = ''
        if title is not None:
            props.title = title
        elif props.title and META_WATERMARK_RE.search(props.title):
            props.title = ''

        missing = self.unresolved_refs()
        if strict and missing:
            raise ValueError(f"存在未定义的交叉引用目标：{', '.join(missing)}")
        return missing


def refresh_fields_word_com(
    docx_path: str | Path,
    *,
    mode: str = 'generic',
    pdf: str | Path | None = None,
) -> dict:
    """调用共享内核 core/word_com_check.ps1 通过本机 Microsoft Word COM 刷域并核验（Windows 可用）。"""
    p = Path(docx_path).resolve()
    if platform.system() != 'Windows':
        return {'refreshed': False, 'skipped': True, 'reason': 'non-Windows platform'}

    ps_script = _SKILL_ROOT / 'core' / 'word_com_check.ps1'
    if not ps_script.is_file():
        return {'refreshed': False, 'skipped': False, 'reason': f'missing {ps_script}'}

    cmd = [
        'powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
        '-File', str(ps_script),
        '-Path', str(p),
        '-Mode', mode,
        '-UpdateFields',
        '-Json',
    ]
    if pdf is not None:
        cmd.extend(['-Pdf', str(Path(pdf).resolve())])

    proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    out = (proc.stdout or '').strip()
    if not out:
        return {'refreshed': False, 'skipped': False, 'reason': (proc.stderr or f'exit={proc.returncode}').strip()}
    try:
        # 取最后一行 JSON（防御偶发非 JSON 警告行）
        last_line = out.splitlines()[-1].strip()
        return json.loads(last_line)
    except Exception:
        return {'refreshed': False, 'skipped': False, 'reason': out[:240]}
