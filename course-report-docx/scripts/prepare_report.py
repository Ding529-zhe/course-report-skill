#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""课程报告模板预处理：把模板变成一份可直接填内容的"干净起点"

用法:
    python prepare_report.py 源模板.docx 输出.docx --course "数据库课程报告" \
        --title "基于关系型数据库的系统设计" --date "2026年12月" \
        --name "张三" --student-id "202400000001" \
        --college "软件学院" --major "软件工程" --grade "2024级"

它会自动完成：
    1. 删除所有红色（FF0000）说明文字，并清掉因此变空的段落
    2. 删除批注部件（comments*.xml / people.xml）及正文批注锚点
    3. 接受所有修订（展开 w:ins，丢弃 w:del / *Change）
    4. 把页眉里的 XXXXXXX课程报告 替换为 --course 指定的课程名，并补齐西文字体 Times New Roman
    5. 原位替换封面 7 处占位符（{{REPORT_TITLE}} / {{DATE}} / {{NAME}} / {{STUDENT_ID}} /
       {{COLLEGE}} / {{MAJOR}} / {{GRADE}}），不破坏浮动信息表结构
    6. 统一题注格式：图/表/算法题注一律宋体五号（10.5pt）、居中、加粗、不缩进；
       表与算法题注设"与下段同页"，图题注不设
    7. 给紧邻图题注的图片段落补上"与下段同页"
    8. 给缺缩进或段距的标题补上规范悬挂缩进与段前/段后 0.5 行（如模板中漏设的"数学方面"）
    9. 给无样式的长正文段落补齐小四 12pt / 宋体
   10. 清理文档属性中的历史作者与工具残留，写入 <w:updateFields w:val="true"/>

源文件永远只读，输出写到新路径。只依赖 Python 3 标准库。
"""

import sys
import re
import zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
CT = '{http://schemas.openxmlformats.org/package/2006/content-types}'
PR = '{http://schemas.openxmlformats.org/package/2006/relationships}'

RED = {'ff0000'}
SZ_BODY = 24
SZ_CAPTION = 21
HDR_PLACEHOLDER = 'XXXXXXX课程报告'
CAPTION_SEQS = {'SEQ 图': '图', 'SEQ 表': '表', 'SEQ 代码': '算法'}
MIN_BODY_LEN = 20

COVER_PLACEHOLDERS = {
    'title': '{{REPORT_TITLE}}',
    'date': '{{DATE}}',
    'name': '{{NAME}}',
    'student_id': '{{STUDENT_ID}}',
    'college': '{{COLLEGE}}',
    'major': '{{MAJOR}}',
    'grade': '{{GRADE}}',
}

# 标题悬挂缩进：(left, hanging, hangingChars)
HEADING_IND = {0: (643, 643, 200), 1: (1124, 1124, 400), 2: (964, 964, 400)}
# 二/三级标题段距（0.5 行 = 156 缇，行距继承样式的 1.5 倍）
HEADING_SPACING = {
    0: {'before': '249', 'beforeLines': '80', 'after': '156', 'afterLines': '50',
        'line': '360', 'lineRule': 'auto'},
    1: {'before': '156', 'beforeLines': '50', 'after': '156', 'afterLines': '50'},
    2: {'before': '156', 'beforeLines': '50', 'after': '156', 'afterLines': '50'},
}

# CT_PPr / CT_RPr 子元素顺序（ECMA-376）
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

REMOVE_TAGS = ['pPrChange', 'rPrChange', 'tblPrChange', 'trPrChange',
               'tcPrChange', 'sectPrChange', 'del', 'moveFrom', 'cellDel',
               'tblGridChange', 'numberingChange']
UNWRAP_TAGS = ['ins', 'moveTo', 'cellIns']
COMMENT_TAGS = ['commentRangeStart', 'commentRangeEnd', 'commentReference']


def q(tag):
    return W + tag


def register_ns(raw):
    head = raw[:8000].decode('utf-8', 'ignore')
    for pfx, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        if pfx in ('xml', 'xmlns'):
            continue
        try:
            ET.register_namespace(pfx, uri)
        except (ValueError, TypeError):
            pass


def load(raw):
    register_ns(raw)
    return ET.fromstring(raw)


def root_open_tag(s):
    i = 0
    while True:
        i = s.find('<', i)
        if i < 0:
            return None
        if len(s) > i + 1 and s[i + 1] not in '?!':
            break
        i += 1
    return s[i:s.find('>', i) + 1]


def serialize(root, orig_raw=None):
    s = ET.tostring(root, encoding='UTF-8', xml_declaration=True).decode('utf-8')
    s = re.sub(r'^<\?xml[^>]*\?>',
               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', s)
    if orig_raw is not None:
        decls = re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"',
                           orig_raw[:8000].decode('utf-8', 'ignore'))
        tag = root_open_tag(s)
        if tag:
            add = ''.join(' xmlns:%s="%s"' % (p, u) for p, u in decls
                          if ('xmlns:%s="' % p) not in tag)
            if add:
                fixed = tag[:-1].rstrip() + add + ('/>' if tag.endswith('/>') else '>')
                s = s.replace(tag, fixed, 1)
    return s.encode('utf-8')


def parent_map(root):
    return {c: p for p in root.iter() for c in p}


def pPr_has_table_ancestor(el, pm):
    node = pm.get(el)
    while node is not None:
        if node.tag == q('tbl'):
            return True
        node = pm.get(node)
    return False


def localname(tag):
    return tag.split('}')[-1]


def ordered_insert(parent, child, order):
    lt = localname(child.tag)
    idx = order.index(lt) if lt in order else len(order)
    for i, existing in enumerate(parent):
        le = localname(existing.tag)
        eidx = order.index(le) if le in order else len(order)
        if eidx > idx:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child


def set_child(parent, tag, attrs, order):
    el = parent.find(tag)
    if el is None:
        el = ordered_insert(parent, ET.Element(tag), order)
    for k, v in attrs.items():
        el.set(W + k, v)
    return el


def drop_child(parent, tag):
    el = parent.find(tag)
    if el is not None:
        parent.remove(el)
    return el


def ensure_pPr(p):
    pPr = p.find(q('pPr'))
    if pPr is None:
        pPr = ET.Element(q('pPr'))
        p.insert(0, pPr)
    return pPr


def ensure_rPr(r):
    rPr = r.find(q('rPr'))
    if rPr is None:
        rPr = ET.Element(q('rPr'))
        r.insert(0, rPr)
    return rPr


def ptext(p):
    return ''.join(t.text or '' for t in p.iter(q('t')))


def instr_text(p):
    return ' '.join(t.text or '' for t in p.iter(q('instrText')))


def visible_runs(el):
    out = []
    for r in el.iter(q('r')):
        if ''.join(t.text or '' for t in r.iter(q('t'))):
            out.append(r)
    return out


def is_red(run):
    c = run.find(q('rPr') + '/' + q('color'))
    return c is not None and (c.get(W + 'val') or '').lower() in RED


def caption_kind(p):
    ins = instr_text(p)
    for seq, label in CAPTION_SEQS.items():
        if seq in ins:
            return label
    return None


def has_figure(p):
    return (p.find('.//' + q('drawing')) is not None
            or p.find('.//' + q('pict')) is not None
            or p.find('.//' + q('txbxContent')) is not None)


def set_caption_font(rPr):
    """显式覆写题注字体为宋体 + Times New Roman，字号五号 10.5pt，加粗。"""
    rf = rPr.find(q('rFonts'))
    if rf is None:
        rf = ordered_insert(rPr, ET.Element(q('rFonts')), RPR_ORDER)
    for attr in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
        rf.attrib.pop(W + attr, None)
    rf.set(W + 'ascii', 'Times New Roman')
    rf.set(W + 'hAnsi', 'Times New Roman')
    rf.set(W + 'eastAsia', '宋体')
    rf.set(W + 'cs', 'Times New Roman')
    rf.set(W + 'hint', 'eastAsia')
    set_child(rPr, q('b'), {}, RPR_ORDER)
    set_child(rPr, q('sz'), {'val': str(SZ_CAPTION)}, RPR_ORDER)
    set_child(rPr, q('szCs'), {'val': str(SZ_CAPTION)}, RPR_ORDER)


# ---------------------------------------------------------------- 样式索引与前置校验
def load_style_index(z):
    """按 w:name 内置名解析样式索引，彻底不依赖 styleId 编号。"""
    by_name, outline, num_ids = {}, {}, {}
    if 'word/styles.xml' not in z.namelist():
        return by_name, outline, num_ids
    root = ET.fromstring(z.read('word/styles.xml'))
    for st in root.iter(q('style')):
        if st.get(W + 'type') not in (None, 'paragraph'):
            continue
        sid = st.get(W + 'styleId')
        nm = st.find(q('name'))
        if nm is not None:
            key = (nm.get(W + 'val') or '').strip().lower()
            if key and key not in by_name:
                by_name[key] = sid
        ppr = st.find(q('pPr'))
        if ppr is None:
            continue
        ol = ppr.find(q('outlineLvl'))
        if ol is not None:
            try:
                outline[sid] = int(ol.get(W + 'val'))
            except (TypeError, ValueError):
                pass
        npr = ppr.find(q('numPr'))
        if npr is not None:
            e = npr.find(q('numId'))
            if e is not None:
                num_ids[sid] = e.get(W + 'val')
    return by_name, outline, num_ids


def assert_heading_contract(by_name, outline, num_ids, force=False):
    """按内置名 + outlineLvl + numPr 校验标题样式契约（不硬编码 styleId）。"""
    errors = []
    for idx, name in enumerate(('heading 1', 'heading 2', 'heading 3')):
        sid = by_name.get(name)
        if not sid:
            errors.append('缺少内置样式 %s' % name)
            continue
        if outline.get(sid) != idx:
            errors.append('%s(styleId=%s) 的 outlineLvl=%s（应为 %d）'
                          % (name, sid, outline.get(sid), idx))
        nid = num_ids.get(sid)
        if not nid or nid == '0':
            errors.append('%s(styleId=%s) 未挂接多级列表 numPr' % (name, sid))
    if not errors:
        return
    detail = '；'.join(errors)
    if force:
        print('[警告] 标题样式契约不完整：%s（已按 --force 继续）' % detail)
        return
    print('[终止] 标题样式契约不满足：%s' % detail)
    print('       如需强制在非标准模板上运行，请追加 --force。')
    sys.exit(1)


# ---------------------------------------------------------------- 各个处理步骤
def is_last_para_in_cell(p, pm):
    node = pm.get(p)
    while node is not None and node.tag not in (q('tc'), q('txbxContent')):
        node = pm.get(node)
    if node is None:
        return False
    return len(list(node.iter(q('p')))) <= 1


def strip_red_runs(root, stats):
    touched = set()
    for _ in range(3):
        pm = parent_map(root)
        changed = False
        for r in [e for e in root.iter(q('r'))]:
            if is_red(r) and r in pm:
                node = pm[r]
                while node is not None and node.tag != q('p'):
                    node = pm.get(node)
                if node is not None:
                    touched.add(node)
                pm[r].remove(r)
                stats['red_runs'] += 1
                changed = True
        if not changed:
            break

    pm = parent_map(root)
    for p in list(touched):
        if p not in pm:
            continue
        if ptext(p).strip() or has_figure(p):
            continue
        pPr = p.find(q('pPr'))
        if pPr is not None and pPr.find(q('sectPr')) is not None:
            continue
        if p.find(q('r')) is not None or p.find(q('hyperlink')) is not None:
            continue
        if is_last_para_in_cell(p, pm):
            continue
        pm[p].remove(p)
        stats['empty_paras'] += 1


def strip_comment_markers(root, stats):
    tags = {q(t) for t in COMMENT_TAGS}
    pm = parent_map(root)
    hit = [e for e in root.iter() if e.tag in tags and e in pm]
    dirty = []
    for e in hit:
        par = pm[e]
        par.remove(e)
        stats['comment_marks'] = stats.get('comment_marks', 0) + 1
        if par.tag == q('r'):
            dirty.append(par)
    if dirty:
        pm2 = parent_map(root)
        for r in dirty:
            if r not in pm2:
                continue
            if not [c for c in r if c.tag != q('rPr')]:
                pm2[r].remove(r)


def accept_revisions(root, stats):
    for _ in range(4):
        pm = parent_map(root)
        changed = False
        for e in list(root.iter()):
            if e not in pm:
                continue
            local = e.tag.split('}')[-1]
            parent = pm[e]
            if local in REMOVE_TAGS:
                parent.remove(e)
                stats['rev_removed'] += 1
                changed = True
            elif local in UNWRAP_TAGS:
                idx = list(parent).index(e)
                for child in list(e):
                    e.remove(child)
                    parent.insert(idx, child)
                    idx += 1
                parent.remove(e)
                stats['rev_unwrapped'] += 1
                changed = True
        if not changed:
            break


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


def replace_header_placeholder(root, course, stats, part_name=''):
    for p in root.iter(q('p')):
        stats['header_replaced'] += replace_across_runs(p, HDR_PLACEHOLDER, course)
        if 'header' in part_name and ptext(p).strip():
            for r in visible_runs(p):
                rPr = ensure_rPr(r)
                rf = rPr.find(q('rFonts'))
                if rf is None:
                    rf = ordered_insert(rPr, ET.Element(q('rFonts')), RPR_ORDER)
                if not rf.get(W + 'ascii'):
                    rf.set(W + 'ascii', 'Times New Roman')
                    rf.set(W + 'hAnsi', 'Times New Roman')
                    rf.set(W + 'eastAsia', '宋体')
        elif 'footer3' in part_name and ptext(p).strip():
            for r in visible_runs(p):
                rPr = ensure_rPr(r)
                rf = rPr.find(q('rFonts'))
                if rf is None:
                    rf = ordered_insert(rPr, ET.Element(q('rFonts')), RPR_ORDER)
                if not rf.get(W + 'ascii'):
                    rf.set(W + 'ascii', 'Times New Roman')
                    rf.set(W + 'hAnsi', 'Times New Roman')


def fill_cover_placeholders(root, cover_vals, stats):
    for p in root.iter(q('p')):
        for key, ph in COVER_PLACEHOLDERS.items():
            val = cover_vals.get(key)
            if val is not None and val != '':
                n = replace_across_runs(p, ph, val)
                if n:
                    stats['cover_replaced'][key] = stats['cover_replaced'].get(key, 0) + n


def unify_captions(root, stats, caption_sid=None):
    """图/表/算法题注统一：宋体五号 10.5pt、居中、加粗、不缩进；keepNext 按类型设置。"""
    for p in root.iter(q('p')):
        pPr = p.find(q('pPr'))
        if pPr is None:
            continue
        st = pPr.find(q('pStyle'))
        if st is None or st.get(W + 'val') != caption_sid:
            continue
        kind = caption_kind(p)
        if kind is None:
            continue
        set_child(pPr, q('jc'), {'val': 'center'}, PPR_ORDER)
        ind = pPr.find(q('ind'))
        if ind is not None:
            for a in ('firstLine', 'firstLineChars', 'left', 'leftChars',
                      'hanging', 'hangingChars'):
                ind.attrib.pop(W + a, None)
            if not ind.attrib:
                pPr.remove(ind)
        p_rPr = pPr.find(q('rPr'))
        if p_rPr is None:
            p_rPr = ordered_insert(pPr, ET.Element(q('rPr')), PPR_ORDER)
        set_caption_font(p_rPr)
        for r in p.iter(q('r')):
            set_caption_font(ensure_rPr(r))
        if kind == '图':
            drop_child(pPr, q('keepNext'))
        else:
            set_child(pPr, q('keepNext'), {}, PPR_ORDER)
        stats['captions_fixed'] += 1


def fix_image_keepnext(root, stats):
    body = root.find(q('body'))
    if body is None:
        return
    kids = [el for el in body if el.tag == q('p')]
    for i, p in enumerate(kids):
        if not has_figure(p):
            continue
        nxt = None
        for j in range(i + 1, min(i + 3, len(kids))):
            if ptext(kids[j]).strip():
                nxt = kids[j]
                break
        if nxt is None or caption_kind(nxt) != '图':
            continue
        pPr = ensure_pPr(p)
        if pPr.find(q('keepNext')) is None:
            set_child(pPr, q('keepNext'), {}, PPR_ORDER)
            stats['img_keepnext'] += 1


def fix_heading_layout(root, outline, num_ids, stats):
    """补齐标题悬挂缩进与段前/段后 0.5 行（行距继承样式 1.5 倍）。"""
    for p in root.iter(q('p')):
        pPr = p.find(q('pPr'))
        if pPr is None:
            continue
        st = pPr.find(q('pStyle'))
        if st is None:
            continue
        sid = st.get(W + 'val')
        lvl = outline.get(sid)
        if lvl not in HEADING_IND:
            continue
        if pPr.find(q('sectPr')) is not None:
            continue
        npr = pPr.find(q('numPr'))
        para_num = None
        if npr is not None:
            e = npr.find(q('numId'))
            if e is not None:
                para_num = e.get(W + 'val')
        if (para_num or num_ids.get(sid) or '') == '0':
            continue

        # 补段前/段后间距（原模板"数学方面"缺失 spacing）
        if pPr.find(q('spacing')) is None and lvl in HEADING_SPACING:
            set_child(pPr, q('spacing'), HEADING_SPACING[lvl], PPR_ORDER)
            stats['heading_sp_fixed'] += 1

        left, hang, hc = HEADING_IND[lvl]
        want = {'left': str(left), 'hanging': str(hang), 'hangingChars': str(hc)}
        ind = pPr.find(q('ind'))
        if ind is not None:
            cur = {k.split('}')[-1]: v for k, v in ind.attrib.items()}
            if all(cur.get(k) == v for k, v in want.items()):
                continue
            for k, v in want.items():
                ind.set(W + k, v)
            for a in ('leftChars', 'firstLine', 'firstLineChars'):
                ind.attrib.pop(W + a, None)
            stats['heading_ind_fixed'] += 1
        else:
            set_child(pPr, q('ind'), want, PPR_ORDER)
            stats['heading_ind_fixed'] += 1


def fill_body_font(root, stats):
    pm = parent_map(root)
    for p in root.iter(q('p')):
        if pPr_has_table_ancestor(p, pm):
            continue
        pPr = p.find(q('pPr'))
        if pPr is not None and pPr.find(q('pStyle')) is not None:
            continue
        if len(ptext(p).strip()) < MIN_BODY_LEN or has_figure(p):
            continue
        for r in visible_runs(p):
            rPr = ensure_rPr(r)
            if rPr.find(q('sz')) is None:
                set_child(rPr, q('sz'), {'val': str(SZ_BODY)}, RPR_ORDER)
                set_child(rPr, q('szCs'), {'val': str(SZ_BODY)}, RPR_ORDER)
                stats['font_filled'] += 1
            if rPr.find(q('rFonts')) is None:
                set_child(rPr, q('rFonts'),
                          {'ascii': 'Times New Roman', 'hAnsi': 'Times New Roman',
                           'eastAsia': '宋体'}, RPR_ORDER)


def ensure_update_fields(raw_settings):
    root = load(raw_settings)
    if root.find(q('updateFields')) is None:
        uf = ET.Element(q('updateFields'))
        uf.set(W + 'val', 'true')
        children = list(root)
        ins_pos = next((i for i, c in enumerate(children)
                        if c.tag in (q('footnotePr'), q('endnotePr'), q('compat'))),
                       len(children))
        root.insert(ins_pos, uf)
    return serialize(root, raw_settings)


def clean_core_props(raw_core, author='', title=''):
    root = load(raw_core)
    for el in root:
        local = el.tag.split('}')[-1]
        if local == 'description':
            el.text = ''
        elif local in ('creator', 'lastModifiedBy'):
            el.text = author or ''
        elif local == 'title' and title:
            el.text = title
    return serialize(root, raw_core)


def strip_comments(names, drop):
    parts = [n for n in names if re.match(r'word/comments.*\.xml$', n)
             or n in ('word/people.xml',)]
    for n in parts:
        drop.add(n)
    return parts


def fix_rels(raw, rel_ids_to_drop, target_substrings):
    root = load(raw)
    removed = 0
    for rel in list(root):
        rid = rel.get('Id')
        tgt = rel.get('Target') or ''
        if rid in rel_ids_to_drop or any(s in tgt for s in target_substrings):
            root.remove(rel)
            removed += 1
    return serialize(root, raw), removed


def fix_content_types(raw, part_names):
    root = load(raw)
    removed = 0
    for ov in list(root):
        pn = ov.get('PartName') or ''
        if pn.lstrip('/') in part_names:
            root.remove(ov)
            removed += 1
    return serialize(root, raw), removed


def normalize_toc_styles(raw_styles):
    """为 toc 1/2/3 样式补齐 1.5 倍行距与小四 12pt 宋体，确保 Word 更新目录后不丢失行距和字号。"""
    root = load(raw_styles)
    p_order = {q(t): i for i, t in enumerate(PPR_ORDER)}
    r_order = {q(t): i for i, t in enumerate(RPR_ORDER)}
    for st in root.findall(q('style')):
        if st.get(q('type')) != 'paragraph':
            continue
        nm = st.find(q('name'))
        if nm is None or (nm.get(q('val')) or '').strip().lower() not in ('toc 1', 'toc 2', 'toc 3'):
            continue
        pPr = st.find(q('pPr'))
        if pPr is None:
            pPr = ET.SubElement(st, q('pPr'))
        sp = pPr.find(q('spacing'))
        if sp is None:
            sp = ET.SubElement(pPr, q('spacing'))
        sp.set(q('line'), '360')
        sp.set(q('lineRule'), 'auto')
        pPr[:] = sorted(list(pPr), key=lambda el: p_order.get(el.tag, 999))
        rPr = st.find(q('rPr'))
        if rPr is None:
            rPr = ET.SubElement(st, q('rPr'))
        rf = rPr.find(q('rFonts'))
        if rf is None:
            rf = ET.Element(q('rFonts'))
            rPr.insert(0, rf)
        rf.set(q('ascii'), 'Times New Roman')
        rf.set(q('hAnsi'), 'Times New Roman')
        rf.set(q('eastAsia'), '宋体')
        rf.set(q('cs'), 'Times New Roman')
        for stag in ('sz', 'szCs'):
            el = rPr.find(q(stag))
            if el is None:
                el = ET.SubElement(rPr, q(stag))
            el.set(q('val'), '24')
        rPr[:] = sorted(list(rPr), key=lambda el: r_order.get(el.tag, 999))
    return serialize(root, raw_styles)


def prepare(src, dst, course, title=None, date=None, name=None, student_id=None,
            college=None, major=None, grade=None, keep_samples=False,
            verbose=True, force=False):
    cover_vals = {
        'title': title, 'date': date, 'name': name, 'student_id': student_id,
        'college': college, 'major': major, 'grade': grade,
    }
    stats = {'red_runs': 0, 'empty_paras': 0, 'rev_removed': 0, 'rev_unwrapped': 0,
             'header_replaced': 0, 'cover_replaced': {},
             'captions_fixed': 0, 'img_keepnext': 0, 'heading_ind_fixed': 0,
             'heading_sp_fixed': 0, 'font_filled': 0, 'parts_dropped': 0,
             'rels_removed': 0, 'comment_marks': 0}

    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        replace, drop = {}, set()

        by_name, outline, num_ids = load_style_index(z)
        assert_heading_contract(by_name, outline, num_ids, force=force)
        caption_sid = by_name.get('caption')

        raw = z.read('word/document.xml')
        doc = load(raw)
        strip_red_runs(doc, stats)
        accept_revisions(doc, stats)
        if not keep_samples:
            strip_comment_markers(doc, stats)
        fill_cover_placeholders(doc, cover_vals, stats)
        unify_captions(doc, stats, caption_sid)
        fix_image_keepnext(doc, stats)
        fix_heading_layout(doc, outline, num_ids, stats)
        fill_body_font(doc, stats)
        replace['word/document.xml'] = serialize(doc, raw)

        for n in [x for x in names if re.match(r'word/(header|footer)\d*\.xml$', x)]:
            raw_h = z.read(n)
            h = load(raw_h)
            replace_header_placeholder(h, course, stats, part_name=n)
            replace[n] = serialize(h, raw_h)

        if 'word/styles.xml' in names:
            replace['word/styles.xml'] = normalize_toc_styles(z.read('word/styles.xml'))

        if 'word/settings.xml' in names:
            replace['word/settings.xml'] = ensure_update_fields(z.read('word/settings.xml'))

        if 'docProps/core.xml' in names:
            replace['docProps/core.xml'] = clean_core_props(
                z.read('docProps/core.xml'), author=name or '', title=title or '')

        if not keep_samples:
            drop.update(strip_comments(names, drop))
            rels_name = 'word/_rels/document.xml.rels'
            if rels_name in names:
                new_rels, n_removed = fix_rels(
                    z.read(rels_name), set(), ['comments', 'people.xml'])
                replace[rels_name] = new_rels
                stats['rels_removed'] = n_removed

        if drop and '[Content_Types].xml' in names:
            new_ct, n_removed = fix_content_types(z.read('[Content_Types].xml'), drop)
            replace['[Content_Types].xml'] = new_ct
            stats['parts_dropped'] = n_removed

        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as out:
            for item in z.infolist():
                if item.filename in drop:
                    continue
                data = replace.get(item.filename)
                if data is None:
                    data = z.read(item.filename)
                out.writestr(item, data)

    if verbose:
        print('已生成干净起点：%s' % dst)
        print('  删除红色说明文字 run      : %d' % stats['red_runs'])
        print('  删除变空的段落            : %d' % stats['empty_paras'])
        print('  展开修订 / 删除修订标记   : %d / %d' % (stats['rev_unwrapped'], stats['rev_removed']))
        print('  清除批注锚点              : %d 处' % stats['comment_marks'])
        print('  页眉占位符替换            : %d' % stats['header_replaced'])
        print('  封面占位符替换            : %d 项' % len(stats['cover_replaced']))
        print('  题注统一（宋体五号加粗）  : %d 处' % stats['captions_fixed'])
        print('  图片段落补"与下段同页"    : %d 处' % stats['img_keepnext'])
        print('  标题补悬挂缩进 / 补段距   : %d / %d 处'
              % (stats['heading_ind_fixed'], stats['heading_sp_fixed']))
        print('  正文 run 补小四字号       : %d' % stats['font_filled'])
        print('  删除批注等部件            : %d 个' % stats['parts_dropped'])

        left = [ph for key, ph in COVER_PLACEHOLDERS.items()
                if not stats['cover_replaced'].get(key)]
        if left:
            print('\n注意：以下封面占位符仍留在文档里，交付前需替换：%s' % '、'.join(left))
        print('\n提示：如需一键写入完整正文、自动编号标题、题注域、交叉引用与尾注参考文献，')
        print('      可直接使用 scripts/build_report.py 从 JSON 构建。')
    return stats


def take_opt(args, name, default=None):
    if name in args:
        i = args.index(name)
        if i + 1 >= len(args):
            print('%s 后面要跟一个值' % name)
            sys.exit(2)
        val = args[i + 1]
        del args[i:i + 2]
        return val
    return default


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass

    args = list(sys.argv[1:])
    keep_samples = '--keepsamples' in args
    force = '--force' in args
    args = [a for a in args if a not in ('--keepsamples', '--force')]

    course = take_opt(args, '--course', HDR_PLACEHOLDER)
    title = take_opt(args, '--title')
    date = take_opt(args, '--date')
    name = take_opt(args, '--name')
    student_id = take_opt(args, '--student-id')
    college = take_opt(args, '--college')
    major = take_opt(args, '--major')
    grade = take_opt(args, '--grade')

    if len(args) != 2:
        print(__doc__)
        sys.exit(2)
    prepare(args[0], args[1], course, title=title, date=date, name=name,
            student_id=student_id, college=college, major=major, grade=grade,
            keep_samples=keep_samples, force=force)


if __name__ == '__main__':
    main()
