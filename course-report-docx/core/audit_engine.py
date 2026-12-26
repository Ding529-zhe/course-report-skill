#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统一反水印、排版、原生域引用与轻量文风体检引擎（v2.0 共享内核）。

纯 Python 3 标准库，零第三方依赖。支持 .docx / .md / .txt / .tex / stdin，
同时提供 Python API 供 presets/standard-academic-docx/scripts/check_report.py 复用，
彻底消除双轨漂移（解决 FB-009 / FB-010）。

用法:
    python core/audit_engine.py audit <文件|-> [--profile auto|word|markdown|latex] [--final] [--json] [--en]
    python core/audit_engine.py clean-meta <输入.docx> [-o 输出.docx | --in-place] [--author 姓名] [--title 标题]

退出码（audit）:
    0 = 无 FAIL（允许存在供人工复核的 WARN）
    1 = 存在硬性 FAIL（文档水印、隐形字符、.docx 未渲染 Markdown、断链/域报错、终稿残留占位符等）
    2 = 参数或文件读取错误
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

_CORE_DIR = Path(__file__).resolve().parent
if str(_CORE_DIR.parent) not in sys.path:
    sys.path.insert(0, str(_CORE_DIR.parent))

from core.png_cleaner import (  # noqa: E402
    PNG_TOOL_RE,
    decode_png_text_chunk,
    iter_png_chunks,
    scan_png_tool_chunks,
    strip_png_tool_chunks,
)

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
DC_NS = '{http://purl.org/dc/elements/1.1/}'
CP_NS = '{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}'

MONO_FONTS = {
    'consolas', 'courier new', 'courier', 'cascadia mono', 'cascadia code',
    'menlo', 'monaco', 'dejavu sans mono', 'fira code', 'source code pro',
    'jetbrains mono', 'lucida console',
}

META_WATERMARK_RE = re.compile(
    r'(模板生成|python-docx|pandoc|typora|chatgpt|claude|deepseek|kimi|gemini'
    r'|ai\s*生成|lab-report|wpsuser|kingsoft|kso|wps\s*office)',
    re.I,
)
TEMPLATE_RESIDUAL_AUTHOR_RE = re.compile(
    r'^(?:wanlin|wpsuser|python-docx|pandoc|chatgpt|claude|deepseek|kimi|gemini)$',
    re.I,
)
INVISIBLE_CHARS = {
    '\u200b': 'U+200B(零宽空格)',
    '\u200c': 'U+200C(零宽非连接符)',
    '\u200d': 'U+200D(零宽连接符)',
    '\ufeff': 'U+FEFF(BOM/ZWNBSP)',
    '\u202f': 'U+202F(窄不换行空格)',
    '\u2060': 'U+2060(词连接符)',
}
PLACEHOLDER_RE = re.compile(
    r'(【写作提示】|【待补】|\[待补(?:[^\]\n]{0,40})\]|\[(?:FIX|EXT|REF)(?:-\d+)?\]|\bTODO\b|\bTBD\b)'
)
# FB-009：排除紧贴 ASCII 字母/数字的算术幂次（如 x**2 + y**2），保留 **加粗** / ### 标题 / `code`
DOCX_MD_LEAK_RE = re.compile(
    r'((?<![A-Za-z0-9_*])\*\*(?!\s)[^*\n]{1,40}(?<!\s)\*\*(?![A-Za-z0-9_*])'
    r'|^\s*#{1,6}\s+\S'
    r'|`[^`\n]{1,40}`)',
    re.M,
)

# 盘古之白（覆盖复合词元如 TPC-H / PL/0 / 38.4%，排除单字母数学变量如“时间窗口 W 内”）
_ASCII_MULTI = r'(?:[A-Za-z0-9][A-Za-z0-9_./+%-]*[A-Za-z0-9%]|\d+)'
PANGU_L_SPACED_RE = re.compile(rf'[\u4e00-\u9fff][ \t]+{_ASCII_MULTI}')
PANGU_R_SPACED_RE = re.compile(rf'{_ASCII_MULTI}[ \t]+[\u4e00-\u9fff]')
PANGU_L_TIGHT_RE = re.compile(rf'[\u4e00-\u9fff]{_ASCII_MULTI}')
PANGU_R_TIGHT_RE = re.compile(rf'{_ASCII_MULTI}[\u4e00-\u9fff]')
LEAD_PREFIX_RE = re.compile(
    r'^(?:(?:定义|定理|引理|推论|例|图|表|算法|代码)\s*\d+(?:[.-]\d+)*'
    r'|（?\d+）?\.?|\(\d+\)|[a-zA-Z]\.|•|·)[ \t]+'
)

# 标点规范（中文正文）
ELLIPSIS_ASCII_RE = re.compile(r'(?<!\.)\.{3}(?!\.)')
SINGLE_EMDASH_RE = re.compile(r'(?<!—)—(?!—)')
ZH_ASCII_PAREN_RE = re.compile(r'\([^()]*[\u4e00-\u9fff][^()]*\)')
ZH_STRAIGHT_QUOTE_RE = re.compile(r'"[^"\n]*[\u4e00-\u9fff][^"\n]*"')

# 括注密度与套娃括号
PAREN_EXPL_RE = re.compile(r'（[^（）]{2,}）|\([^()]{3,}\)')
NESTED_PAREN_RE = re.compile(r'（[^（）]*（|\([^()]*[\u4e00-\u9fff][^()]*\(')

# 中文 AI 高频套话与报幕过渡
AI_ZH_CLICHE_RE = re.compile(
    r'(?:值得注意的是|不可否认的是|综上所述|总而言之|毫不夸张地说|毋庸置疑|显而易见的是'
    r'|这充分说明了|充分彰显了|彰显了|标志着[^，。；]{0,12}新时代|具有深远意义'
    r'|底层逻辑|抓手|赋能|完全咬合|严丝合缝|机遇与挑战并存'
    r'|为下一章奠定了(?:坚实)?基础|本(?:章|节)将首先介绍)'
)

# 机械“短标签：长解释”连续列表
MD_BOLD_LABEL_ITEM_RE = re.compile(r'^\s*(?:[-*+]|\d+\.)\s+\*\*[^*\n]{2,12}\*\*\s*[：:]\s*(.+)$')
PLAIN_LABEL_ITEM_RE = re.compile(r'^\s*(?:[-*+•]|\d+\.|（\d+）)?\s*[\u4e00-\u9fffA-Za-z0-9]{2,10}[：:]\s*(.+)$')

# 模糊图表引用（同时覆盖图与表，解决 FB-010）
VAGUE_REF_RE = re.compile(r'(?:如上图|如下图|见上图|见下图|如下表|如上表|见上表|见下表)')

# 原生题注与交叉引用检查（.docx）
CAPTION_START_RE = re.compile(r'^(图|表|代码|算法)\s*(\d+(?:[-—–\u2011.]\d+)?)')
STATIC_INLINE_REF_RE = re.compile(
    r'(?<![0-9A-Za-z])((?:图|表|代码|算法)\s*\d+(?:[-—–\u2011.]\d+)?)(?![0-9A-Za-z])'
)
REF_FIELD_RE = re.compile(r'\b(REF|NOTEREF)\s+([A-Za-z0-9_]+)(.*)', re.I)
WORD_FIELD_ERR_RE = re.compile(
    r'(?:错误[!！]\s*(?:未找到引用源|未定义书签|文档中没有指定样式的文字|书签未定义)?'
    r'|Error!\s*(?:Reference source not found|Bookmark not defined|No text of specified style|Use the Home tab))',
    re.I,
)

# 英文摘要 / 英文正文 AI 重灾词（分层：强信号 >=1 提醒，软信号 >=2 提醒）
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

# FB-009：兼容带编号前缀的参考文献标题（如“五、参考文献”“第6章 参考文献”“6.1 参考文献”“7 References”）
REF_HEADING_RE = re.compile(
    r'^(?:第\s*[0-9一二三四五六七八九十]+\s*章\s*|[0-9]+(?:\.[0-9]+)*\.?\s*|[一二三四五六七八九十]+[、.．]\s*)?'
    r'(?:参\s*考\s*文\s*献|references|bibliography)$',
    re.I,
)
ABSTRACT_EN_HEAD_RE = re.compile(r'^(?:abstract)$', re.I)
END_EN_ABS_RE = re.compile(r'^(?:keywords?\s*[:：]|目\s*录|第\s*\d+\s*章|1[\s.])', re.I)
BIB_LINE_RE = re.compile(r'(?:\[[JMDNCPRS]\]|doi:|https?://|Proceedings of|Vol\.|pp\.)', re.I)


# ---------------------------------------------------------------- 结果容器
class AuditReport:
    def __init__(self, source: str, profile: str, final: bool):
        self.source = source
        self.profile = profile
        self.final = final
        self.items: list[dict] = []

    def add(self, level: str, group: str, name: str, detail: str = '', samples: list[str] | None = None):
        self.items.append({
            'level': level,
            'group': group,
            'name': name,
            'detail': detail,
            'samples': samples or [],
        })

    def ok(self, g: str, n: str, d: str = ''):
        self.add('PASS', g, n, d)

    def warn(self, g: str, n: str, d: str = '', samples: list[str] | None = None):
        self.add('WARN', g, n, d, samples)

    def fail(self, g: str, n: str, d: str = '', samples: list[str] | None = None):
        self.add('FAIL', g, n, d, samples)

    def counts(self) -> dict[str, int]:
        c = {'PASS': 0, 'WARN': 0, 'FAIL': 0}
        for it in self.items:
            c[it['level']] = c.get(it['level'], 0) + 1
        return c

    def to_dict(self) -> dict:
        return {
            'source': self.source,
            'profile': self.profile,
            'final': self.final,
            'summary': self.counts(),
            'items': self.items,
        }

    def render_text(self) -> str:
        lines = [
            f'检查目标：{self.source}',
            f'检测模式：profile={self.profile}  final={self.final}',
        ]
        cur_group = None
        for it in self.items:
            if it['group'] != cur_group:
                cur_group = it['group']
                lines.append(f'\n== {cur_group} ==')
            row = f"  [{it['level']}] {it['name']}"
            if it['detail']:
                row += f"  ->  {it['detail']}"
            lines.append(row)
            for sp in it['samples'][:4]:
                lines.append(f'         · {sp}')
        c = self.counts()
        lines.append('\n' + '-' * 64)
        lines.append(f"合计 {len(self.items)} 项：PASS {c['PASS']}  WARN {c['WARN']}  FAIL {c['FAIL']}")
        if c['FAIL']:
            lines.append('存在硬性 FAIL 项，请先修复再交付。')
        elif c['WARN']:
            lines.append('无硬性 FAIL；请结合上下文逐条复核上述 WARN 提示（切勿按词表机械误删）。')
        else:
            lines.append('全部通过，未发现水印或显著 AI 文风扎堆特征。')
        return '\n'.join(lines)


# ---------------------------------------------------------------- 共享原子扫描 API（供 preset check_report 复用）
def scan_docx_metadata_watermarks(z: zipfile.ZipFile) -> list[str]:
    """扫描 docProps/{core,app,custom}.xml 中的工具水印、模板残留作者与 WPS/KSO 属性名。"""
    names = set(z.namelist())
    meta_hits: list[str] = []
    for part in ('docProps/core.xml', 'docProps/app.xml', 'docProps/custom.xml'):
        if part not in names:
            continue
        try:
            proot = ET.fromstring(z.read(part))
            for el in proot.iter():
                tag = el.tag.split('}')[-1]
                val = (el.text or '').strip()
                name_attr = (el.get('name') or '').strip()
                if val and (
                    META_WATERMARK_RE.search(val)
                    or (tag in ('creator', 'lastModifiedBy') and TEMPLATE_RESIDUAL_AUTHOR_RE.match(val))
                ):
                    meta_hits.append(f"{part.split('/')[-1]}:{tag}={val!r}")
                elif name_attr and META_WATERMARK_RE.search(name_attr):
                    meta_hits.append(f"{part.split('/')[-1]}:prop({name_attr})={val!r}")
        except ET.ParseError:
            pass
    return meta_hits


def scan_docx_png_watermarks(z: zipfile.ZipFile) -> list[str]:
    png_hits: list[str] = []
    for nm in z.namelist():
        if nm.startswith('word/media/') and nm.lower().endswith('.png'):
            for h in scan_png_tool_chunks(z.read(nm)):
                png_hits.append(f"{nm.split('/')[-1]}: {h}")
    return png_hits


def scan_invisible_chars(text: str) -> list[str]:
    return [desc for ch, desc in INVISIBLE_CHARS.items() if ch in text]


def scan_placeholders_and_md(
    lines: list[tuple[str, str]],
    *,
    is_docx: bool = True,
) -> dict:
    ph_samples: list[str] = []
    ph_tags: set[str] = set()
    md_samples: list[str] = []
    for loc, txt in lines:
        ms = PLACEHOLDER_RE.findall(txt)
        if ms:
            for m in ms:
                ph_tags.add(m)
            ph_samples.append(f'{loc}: {txt[:48]}')
        if is_docx and DOCX_MD_LEAK_RE.search(txt):
            md_samples.append(f'{loc}: {txt[:52]}')
    return {
        'ph_tags': sorted(ph_tags),
        'ph_samples': ph_samples,
        'md_samples': md_samples,
    }


def _count_cjk(s: str) -> int:
    return len(re.findall(r'[\u4e00-\u9fff]', s))


def _count_en_words(s: str) -> int:
    return len(re.findall(r'\b[A-Za-z]{2,}\b', s))


def _is_english_prose(s: str) -> bool:
    if _count_cjk(s) > 3:
        return False
    if BIB_LINE_RE.search(s):
        return False
    return _count_en_words(s) >= 18


def audit_zh_pangu(zh_prose: list[tuple[str, str]], *, min_samples: int = 10) -> dict:
    zh_joined = '\n'.join(t for _, t in zh_prose)
    spaced = len(PANGU_L_SPACED_RE.findall(zh_joined)) + len(PANGU_R_SPACED_RE.findall(zh_joined))
    tight = len(PANGU_L_TIGHT_RE.findall(zh_joined)) + len(PANGU_R_TIGHT_RE.findall(zh_joined))
    total_mix = spaced + tight
    warn = (total_mix >= min_samples and (spaced / total_mix) >= 0.20) or spaced >= 12
    return {
        'warn': warn,
        'spaced': spaced,
        'tight': tight,
        'total': total_mix,
        'ratio_pct': 100.0 * spaced / max(total_mix, 1),
    }


def audit_style_signals(
    zh_prose: list[tuple[str, str]],
    en_prose: list[tuple[str, str]],
    label_lines: list[tuple[str, str]],
    *,
    force_en: bool = False,
    fallback_en_text: str = '',
) -> dict:
    """统一文风与标点信号计算（绝不返回 FAIL，仅返回各维度的 warn/detail/samples）。"""
    # 1. 中文标点规范
    punct_issues: list[str] = []
    punct_samples: list[str] = []
    e_cnt = d_cnt = p_cnt = q_cnt = 0
    for loc, txt in zh_prose:
        e = len(ELLIPSIS_ASCII_RE.findall(txt))
        d = len(SINGLE_EMDASH_RE.findall(txt))
        pa = ZH_ASCII_PAREN_RE.findall(txt)
        qu = ZH_STRAIGHT_QUOTE_RE.findall(txt)
        if e:
            e_cnt += e
            punct_samples.append(f'{loc} 英文省略号 ...：{txt[:40]}')
        if d:
            d_cnt += d
            punct_samples.append(f'{loc} 单根破折号 —：{txt[:40]}')
        if pa:
            p_cnt += len(pa)
            punct_samples.append(f'{loc} 半角中文括号：{pa[0][:24]}')
        if qu:
            q_cnt += len(qu)
            punct_samples.append(f'{loc} 半角直引号：{qu[0][:24]}')
    if e_cnt:
        punct_issues.append(f'英文三点 ... {e_cnt} 处（应用 ……）')
    if d_cnt:
        punct_issues.append(f'单根破折号 — {d_cnt} 处（中文应用 ——）')
    if p_cnt:
        punct_issues.append(f'半角括号含中文 {p_cnt} 处')
    if q_cnt:
        punct_issues.append(f'半角直引号含中文 {q_cnt} 处（应用 “”）')

    # 2. 电报碎句腔（含 <15 句小样本下的单段连续碎句检测，解决 FB-010）
    long_prose = [(loc, t) for loc, t in zh_prose if _count_cjk(t) >= 25]
    sents = [s.strip() for _, t in long_prose for s in re.split(r'[。！？；]', t) if len(s.strip()) >= 4]
    telegraph_samples: list[str] = []
    for loc, t in long_prose:
        ps = [s.strip() for s in re.split(r'[。！？；]', t) if len(s.strip()) >= 4]
        if len(ps) >= 8:
            sc = sum(1 for s in ps if len(s) <= 18)
            if sc / len(ps) >= 0.75:
                telegraph_samples.append(f'{loc} 单段 {sc}/{len(ps)} 句≤18字：{t[:28]}…')
    tele_warn = False
    if len(sents) >= 15:
        short_cnt = sum(1 for s in sents if len(s) <= 18)
        short_ratio = short_cnt / len(sents)
        if short_ratio >= 0.45 or telegraph_samples:
            reasons = []
            if short_ratio >= 0.45:
                reasons.append(f'全文≤18字短句占比 {100.0 * short_ratio:.0f}%（{short_cnt}/{len(sents)}）')
            if telegraph_samples:
                reasons.append(f'单段连续碎句 {len(telegraph_samples)} 段')
            tele_warn = True
            tele_detail = '；'.join(reasons)
        else:
            tele_detail = f'≤18字短句 {short_cnt}/{len(sents)}（{100.0 * short_ratio:.0f}%）'
    elif telegraph_samples:
        tele_warn = True
        tele_detail = f'单段连续碎句 {len(telegraph_samples)} 段'
    else:
        tele_detail = f'正文样本 {len(sents)} 句'

    # 3. 高密括注与套娃括号
    dense_samples: list[str] = []
    nested_samples: list[str] = []
    for loc, t in zh_prose:
        if NESTED_PAREN_RE.search(t):
            nested_samples.append(f'{loc} 套娃括号：{t[:36]}…')
        if len(t) >= 60:
            pcnt = len(PAREN_EXPL_RE.findall(t))
            if pcnt >= 3 and (len(t) / pcnt) < 65:
                dense_samples.append(f'{loc} 高密括注 {pcnt}组/{len(t)}字：{t[:30]}…')
    paren_det: list[str] = []
    if dense_samples:
        paren_det.append(f'高密括注 {len(dense_samples)} 段')
    if nested_samples:
        paren_det.append(f'套娃括号 {len(nested_samples)} 段')

    # 4. 中文 AI 高频套话与报幕过渡
    cliche_hits: list[str] = []
    cliche_samples: list[str] = []
    for loc, t in zh_prose:
        ms = AI_ZH_CLICHE_RE.findall(t)
        if ms:
            cliche_hits.extend(ms)
            cliche_samples.append(f"{loc} 命中「{'、'.join(sorted(set(ms)))}」：{t[:36]}…")
    cliche_uniq = sorted(set(cliche_hits))
    cliche_warn = len(cliche_uniq) >= 2 or len(cliche_hits) >= 3
    if cliche_warn:
        cliche_detail = f"命中 {len(cliche_hits)} 处（{'、'.join(cliche_uniq[:6])}）"
    else:
        cliche_detail = '零扎堆命中' if not cliche_hits else f'仅零星 1 处（{cliche_uniq[0]}），未达告警阈值'

    # 5. 机械“短标签：长解释”连续列表
    streak = 0
    streak_start = ''
    streak_hits: list[str] = []
    for loc, raw in label_lines:
        m1 = MD_BOLD_LABEL_ITEM_RE.match(raw)
        m2 = PLAIN_LABEL_ITEM_RE.match(raw) if not m1 else None
        matched = False
        if m1 and len(m1.group(1).strip()) >= 12:
            matched = True
        elif m2 and len(m2.group(1).strip()) >= 18:
            matched = True
        if matched:
            if streak == 0:
                streak_start = f'{loc}: {raw.strip()[:36]}'
            streak += 1
        else:
            if streak >= 3:
                streak_hits.append(f'连续 {streak} 条（始于 {streak_start}…）')
            streak = 0
    if streak >= 3:
        streak_hits.append(f'连续 {streak} 条（始于 {streak_start}…）')

    # 6. 模糊图表引用（含“如上表/如下表”）
    vague_hits: list[str] = []
    vague_samples: list[str] = []
    for loc, t in zh_prose:
        ms = VAGUE_REF_RE.findall(t)
        if ms:
            vague_hits.extend(ms)
            vague_samples.append(f"{loc}（{'、'.join(sorted(set(ms)))}）：{t[:36]}…")

    # 7. 英文摘要 / 英文段落 AI 重灾词
    en_joined = '\n'.join(t for _, t in en_prose)
    en_warn = False
    if en_joined.strip() or force_en:
        scan_en = en_joined if en_joined.strip() else fallback_en_text
        en_strong = sorted({m.lower() for m in AI_EN_STRONG_RE.findall(scan_en)})
        en_soft = sorted({m.lower() for m in AI_EN_SOFT_RE.findall(scan_en)})
        en_all = sorted(set(en_strong + en_soft))
        if en_strong or len(en_all) >= 2:
            en_warn = True
            en_detail = f"检出 {len(en_all)} 个高频词：{', '.join(en_all[:8])}（建议与中文平实对照核查）"
        else:
            en_detail = f'已检 {len(en_prose)} 段英文内容'
    else:
        en_detail = '未检出英文摘要或长英文段落'

    return {
        'punct': {'warn': bool(punct_issues), 'detail': '；'.join(punct_issues), 'samples': punct_samples[:4]},
        'telegraph': {'warn': tele_warn, 'detail': tele_detail, 'samples': telegraph_samples[:4]},
        'paren': {'warn': bool(paren_det), 'detail': '；'.join(paren_det), 'samples': (dense_samples + nested_samples)[:4]},
        'cliche': {'warn': cliche_warn, 'detail': cliche_detail, 'samples': cliche_samples[:4]},
        'label_list': {
            'warn': bool(streak_hits),
            'detail': f'检出 {len(streak_hits)} 组连续≥3条同构列表' if streak_hits else '',
            'samples': streak_hits[:3],
        },
        'vague_ref': {
            'warn': bool(vague_hits),
            'detail': f'检出 {len(vague_hits)} 处（建议改用明确编号如“图2-1”“表3-2”）' if vague_hits else '',
            'samples': vague_samples[:4],
            'hits': vague_hits,
        },
        'en_ai': {'warn': en_warn, 'detail': en_detail, 'samples': []},
    }


# ---------------------------------------------------------------- 文档抽取器（模板无关）
def _docx_field_instrs_list(p_el: ET.Element) -> list[str]:
    """Extract normalized field instructions using fldChar nesting stack (handles split instrText runs)."""
    out: list[str] = []
    stack: list[dict] = []
    for el in p_el.iter():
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
    for cur in stack:
        ins = re.sub(r'\s+', ' ', ''.join(cur['parts'])).strip()
        if ins:
            out.append(ins)
    if not out:
        raw = re.sub(r'\s+', ' ', ''.join(t.text or '' for t in p_el.iter(W + 'instrText'))).strip()
        if raw:
            out.append(raw)
    return out


def _docx_plain_text_outside_fields(p_el: ET.Element) -> str:
    parts: list[str] = []
    depth = 0

    def walk(node: ET.Element):
        nonlocal depth
        for ch in node:
            if ch.tag == MC + 'Fallback':
                continue
            if ch.tag == W + 'fldSimple':
                continue
            if ch.tag == W + 'fldChar':
                ft = ch.get(W + 'fldCharType')
                if ft == 'begin':
                    depth += 1
                elif ft == 'end' and depth > 0:
                    depth -= 1
                continue
            if ch.tag == W + 't' and depth == 0:
                parts.append(ch.text or '')
                continue
            walk(ch)

    walk(p_el)
    return ''.join(parts)


def _docx_para_text(p_el: ET.Element) -> str:
    return ''.join(t.text or '' for t in p_el.iter(W + 't'))


def _docx_is_mono_code(p_el: ET.Element) -> bool:
    fonts = []
    for rf in p_el.iter(W + 'rFonts'):
        for attr in ('ascii', 'hAnsi'):
            v = rf.get(W + attr)
            if v:
                fonts.append(v.strip().lower())
    return bool(fonts) and all(f in MONO_FONTS for f in fonts)


def _iter_docx_paragraphs(node: ET.Element, _parent_id: int = 0):
    """遍历文档段落并附带直接容器标识（如所在 w:tc / w:body），跳过 mc:Fallback。"""
    for ch in node:
        if ch.tag == MC + 'Fallback':
            continue
        if ch.tag == W + 'p':
            yield ch, _parent_id
        else:
            next_pid = id(ch) if ch.tag in (W + 'tc', W + 'body') else _parent_id
            yield from _iter_docx_paragraphs(ch, next_pid)


def extract_docx(path: Path) -> dict:
    with zipfile.ZipFile(path, 'r') as z:
        names = z.namelist()
        if 'word/document.xml' not in names:
            raise ValueError('无效的 .docx 文件：缺少 word/document.xml')

        style_meta: dict[str, dict] = {}
        if 'word/styles.xml' in names:
            sroot = ET.fromstring(z.read('word/styles.xml'))
            for st in sroot.findall(W + 'style'):
                sid = st.get(W + 'styleId')
                if not sid:
                    continue
                nm_el = st.find(W + 'name')
                ol_el = st.find(W + 'pPr/' + W + 'outlineLvl')
                style_meta[sid] = {
                    'name': (nm_el.get(W + 'val') or '').strip().lower() if nm_el is not None else '',
                    'has_ol': ol_el is not None,
                }

        meta_hits = scan_docx_metadata_watermarks(z)
        png_hits = scan_docx_png_watermarks(z)

        doc = ET.fromstring(z.read('word/document.xml'))
        body = doc.find(W + 'body')
        bookmarks = {
            bm.get(W + 'name')
            for bm in doc.iter(W + 'bookmarkStart')
            if bm.get(W + 'name')
        }
        all_non_code_lines: list[tuple[str, str]] = []
        zh_prose: list[tuple[str, str]] = []
        en_prose: list[tuple[str, str]] = []
        label_lines: list[tuple[str, str]] = []
        ref_fields: list[dict] = []
        field_errors: list[str] = []
        captions: list[dict] = []
        static_refs: list[tuple[str, str, str]] = []

        in_refs = False
        in_en_abs = False
        idx = 0
        prev_container_id = None
        for p, container_id in (_iter_docx_paragraphs(body, id(body)) if body is not None else []):
            idx += 1
            if prev_container_id is not None and container_id != prev_container_id:
                # 跨表格单元格边界打断列表连续计数，避免把表格型实验报告的“实验目的/硬件环境/软件环境”误判为连排短标签列表
                label_lines.append(('', ''))
            prev_container_id = container_id
            raw = _docx_para_text(p).strip()
            if not raw:
                continue

            loc = f'段{idx}'
            ins_list = _docx_field_instrs_list(p)
            ins = ' | '.join(ins_list)

            for f_ins in ins_list:
                m_ref = REF_FIELD_RE.search(f_ins)
                if m_ref:
                    ref_fields.append({
                        'loc': loc,
                        'kind': m_ref.group(1).upper(),
                        'bm': m_ref.group(2),
                        'has_h': '\\h' in m_ref.group(3),
                    })
            if WORD_FIELD_ERR_RE.search(raw):
                field_errors.append(f'{loc}: {raw[:48]}')

            if _docx_is_mono_code(p):
                continue

            pPr = p.find(W + 'pPr')
            ps = pPr.find(W + 'pStyle') if pPr is not None else None
            sid = ps.get(W + 'val') if ps is not None else ''
            sm = style_meta.get(sid, {'name': '', 'has_ol': False})
            sname = sm['name']
            jc_el = pPr.find(W + 'jc') if pPr is not None else None
            is_center = jc_el is not None and jc_el.get(W + 'val') == 'center'

            is_toc = bool(re.match(r'^toc\s*\d$', sname)) or 'PAGEREF' in ins or 'TOC ' in ins
            if is_toc:
                continue

            is_heading = (
                bool(re.match(r'^(?:heading|标题)\s*\d$', sname))
                or sm['has_ol']
                or (pPr is not None and pPr.find(W + 'outlineLvl') is not None)
            )
            m_cap = CAPTION_START_RE.match(raw)
            has_seq_field = any(k in ins for k in ('SEQ 图', 'SEQ 表', 'SEQ 代码', 'SEQ 算法', 'SEQ 公式'))
            is_caption = (
                sname == 'caption'
                or has_seq_field
                or (bool(m_cap) and is_center and len(raw) <= 80)
            )
            if is_caption and m_cap:
                kind_cn = m_cap.group(1)
                captions.append({
                    'loc': loc,
                    'kind': kind_cn,
                    'has_seq': (f'SEQ {kind_cn}' in ins),
                    'text': raw[:40],
                })

            all_non_code_lines.append((loc, raw))

            if ABSTRACT_EN_HEAD_RE.match(raw):
                in_en_abs = True
                in_refs = False
                continue
            if is_heading or REF_HEADING_RE.match(raw):
                label_lines.append(('', ''))
                in_en_abs = False
                if REF_HEADING_RE.match(raw):
                    in_refs = True
                elif in_refs and is_heading:
                    in_refs = False
                continue
            if in_en_abs and END_EN_ABS_RE.match(raw):
                in_en_abs = False
                continue
            if in_refs or is_caption:
                continue

            plain_out = _docx_plain_text_outside_fields(p).strip()
            for m_sr in STATIC_INLINE_REF_RE.finditer(plain_out):
                static_refs.append((loc, m_sr.group(1), raw[:44]))

            cleaned = LEAD_PREFIX_RE.sub('', raw)
            if in_en_abs or _is_english_prose(cleaned):
                en_prose.append((loc, cleaned))
            elif _count_cjk(cleaned) >= 12:
                zh_prose.append((loc, cleaned))
                label_lines.append((loc, raw))

        return {
            'is_docx': True,
            'meta_hits': meta_hits,
            'png_hits': png_hits,
            'all_lines': all_non_code_lines,
            'zh_prose': zh_prose,
            'en_prose': en_prose,
            'label_lines': label_lines,
            'bookmarks': bookmarks,
            'ref_fields': ref_fields,
            'field_errors': field_errors,
            'captions': captions,
            'static_refs': static_refs,
        }


def _strip_md_inline(s: str) -> str:
    s = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', s)
    s = re.sub(r'\[([^\]]+)\]\([^)]*\)', r'\1', s)
    s = re.sub(r'`[^`]+`', ' ', s)
    s = re.sub(r'\*\*([^*]+)\*\*', r'\1', s)
    s = re.sub(r'\*([^*]+)\*', r'\1', s)
    s = re.sub(r'~~([^~]+)~~', r'\1', s)
    return s.strip()


def extract_markdown(text: str) -> dict:
    lines = text.splitlines()
    start_idx = 0
    if lines and lines[0].strip() == '---':
        for i in range(1, len(lines)):
            if lines[i].strip() == '---':
                start_idx = i + 1
                break

    all_lines: list[tuple[str, str]] = []
    zh_prose: list[tuple[str, str]] = []
    en_prose: list[tuple[str, str]] = []
    label_lines: list[tuple[str, str]] = []

    in_fence = False
    fence_char = ''
    in_refs = False
    in_en_abs = False
    buf_lines: list[str] = []
    buf_start = 0

    def flush_buf():
        nonlocal buf_lines, buf_start
        if not buf_lines:
            return
        joined = ' '.join(buf_lines).strip()
        loc = f'L{buf_start}'
        cleaned = LEAD_PREFIX_RE.sub('', _strip_md_inline(joined))
        if not in_refs:
            if in_en_abs or _is_english_prose(cleaned):
                en_prose.append((loc, cleaned))
            elif _count_cjk(cleaned) >= 12:
                zh_prose.append((loc, cleaned))
        buf_lines = []
        buf_start = 0

    for lineno in range(start_idx + 1, len(lines) + 1):
        raw = lines[lineno - 1]
        s = raw.strip()

        m_fence = re.match(r'^(`{3,}|~{3,})', s)
        if m_fence:
            flush_buf()
            if not in_fence:
                in_fence = True
                fence_char = m_fence.group(1)[0]
            elif s.startswith(fence_char * 3):
                in_fence = False
            continue
        if in_fence:
            continue

        loc = f'L{lineno}'
        if s:
            all_lines.append((loc, raw))

        if not s or re.match(r'^[-*_]{3,}$', s) or s.startswith('|'):
            flush_buf()
            continue

        m_head = re.match(r'^#{1,6}\s+(.+)$', s)
        if m_head:
            flush_buf()
            htxt = m_head.group(1).strip()
            if ABSTRACT_EN_HEAD_RE.match(htxt):
                in_en_abs = True
                in_refs = False
            elif REF_HEADING_RE.match(htxt):
                in_refs = True
                in_en_abs = False
            else:
                in_en_abs = False
                if in_refs:
                    in_refs = False
            continue

        if in_en_abs and END_EN_ABS_RE.match(_strip_md_inline(s)):
            flush_buf()
            in_en_abs = False
            continue

        m_list = re.match(r'^\s*(?:[-*+]|\d+\.)\s+(.+)$', raw)
        if m_list:
            flush_buf()
            if not in_refs:
                label_lines.append((loc, raw))
                cleaned = LEAD_PREFIX_RE.sub('', _strip_md_inline(m_list.group(1)))
                if _is_english_prose(cleaned):
                    en_prose.append((loc, cleaned))
                elif _count_cjk(cleaned) >= 12:
                    zh_prose.append((loc, cleaned))
            continue

        line_body = re.sub(r'^\s*>\s*', '', raw).strip()
        if not line_body:
            flush_buf()
            continue
        if not buf_lines:
            buf_start = lineno
        buf_lines.append(line_body)

    flush_buf()
    return {
        'is_docx': False,
        'meta_hits': [],
        'png_hits': [],
        'all_lines': all_lines,
        'zh_prose': zh_prose,
        'en_prose': en_prose,
        'label_lines': label_lines,
    }


def extract_latex(text: str) -> dict:
    m_doc = re.search(r'\\begin\{document\}', text)
    body = text[m_doc.end():] if m_doc else text
    m_end = re.search(r'\\end\{document\}', body)
    if m_end:
        body = body[:m_end.start()]

    for env in ('verbatim', 'lstlisting', 'minted', 'equation', 'equation*',
                'align', 'align*', 'gather', 'gather*', 'tabular', 'thebibliography'):
        body = re.sub(
            rf'\\begin\{{{re.escape(env)}\}}.*?\\end\{{{re.escape(env)}\}}',
            '\n\n', body, flags=re.S
        )

    clean_lines = [re.sub(r'(?<!\\)%.*$', '', raw) for raw in body.splitlines()]
    cleaned_full = '\n'.join(clean_lines)

    cleaned_full = re.sub(r'\\begin\{abstract\}', '\n\nABSTRACT\n\n', cleaned_full, flags=re.I)
    cleaned_full = re.sub(r'\\end\{abstract\}', '\n\n', cleaned_full, flags=re.I)

    cleaned_full = re.sub(r'\\verb(.)(.*?)\1', ' ', cleaned_full)
    cleaned_full = re.sub(r'\\(?:texttt|cite|citep|citet|ref|eqref|label|url)\*?\{[^}]*\}', ' ', cleaned_full)
    cleaned_full = re.sub(r'\\href\{[^}]*\}\{([^}]*)\}', r'\1', cleaned_full)
    cleaned_full = re.sub(r'\\(?:textbf|textit|emph|underline)\{([^}]*)\}', r'\1', cleaned_full)
    cleaned_full = re.sub(
        r'\\(?:section|subsection|subsubsection|chapter|paragraph)\*?\{([^}]*)\}',
        r'\n\n\1\n\n',
        cleaned_full,
    )
    cleaned_full = re.sub(r'\\[A-Za-z]+\*?(?:\[[^\]]*\])?', ' ', cleaned_full)
    cleaned_full = re.sub(r'[{}]', '', cleaned_full)

    return extract_plain_text(cleaned_full)


def extract_plain_text(text: str) -> dict:
    all_lines: list[tuple[str, str]] = []
    zh_prose: list[tuple[str, str]] = []
    en_prose: list[tuple[str, str]] = []
    label_lines: list[tuple[str, str]] = []

    raw_lines = text.splitlines()
    for i, ln in enumerate(raw_lines, 1):
        if ln.strip():
            all_lines.append((f'L{i}', ln))

    paragraphs: list[tuple[str, str]] = []
    buf: list[str] = []
    start_l = 0
    for i, ln in enumerate(raw_lines, 1):
        s = ln.strip()
        if not s:
            if buf:
                paragraphs.append((f'L{start_l}', ' '.join(buf)))
                buf, start_l = [], 0
            continue
        if not buf:
            start_l = i
        if len(s) >= 40 and s[-1] in '。！？.!?':
            if buf:
                paragraphs.append((f'L{start_l}', ' '.join(buf)))
                buf = []
            paragraphs.append((f'L{i}', s))
            start_l = 0
        else:
            buf.append(s)
    if buf:
        paragraphs.append((f'L{start_l}', ' '.join(buf)))

    in_refs = False
    in_en_abs = False
    for loc, p in paragraphs:
        if ABSTRACT_EN_HEAD_RE.match(p):
            in_en_abs = True
            in_refs = False
            continue
        if REF_HEADING_RE.match(p):
            in_refs = True
            in_en_abs = False
            continue
        if in_en_abs and END_EN_ABS_RE.match(p):
            in_en_abs = False
            continue
        if in_refs:
            continue
        cleaned = LEAD_PREFIX_RE.sub('', p)
        if in_en_abs or _is_english_prose(cleaned):
            en_prose.append((loc, cleaned))
        elif _count_cjk(cleaned) >= 12:
            zh_prose.append((loc, cleaned))
            label_lines.append((loc, p))

    return {
        'is_docx': False,
        'meta_hits': [],
        'png_hits': [],
        'all_lines': all_lines,
        'zh_prose': zh_prose,
        'en_prose': en_prose,
        'label_lines': label_lines,
    }


# ---------------------------------------------------------------- 体检执行
def detect_profile(path_str: str, requested: str) -> str:
    if requested != 'auto':
        return requested
    ext = Path(path_str).suffix.lower() if path_str != '-' else ''
    if ext == '.docx':
        return 'word'
    if ext in ('.md', '.markdown'):
        return 'markdown'
    if ext == '.tex':
        return 'latex'
    return 'word'


def run_audit(path_str: str, profile: str = 'auto', final: bool = False, force_en: bool = False) -> AuditReport:
    resolved_profile = detect_profile(path_str, profile)
    if path_str == '-':
        raw = sys.stdin.read()
        data = extract_markdown(raw) if resolved_profile == 'markdown' else extract_plain_text(raw)
        label = '<stdin>'
    else:
        p = Path(path_str)
        if not p.is_file():
            raise FileNotFoundError(f'文件不存在：{p}')
        ext = p.suffix.lower()
        label = str(p)
        if ext == '.docx':
            data = extract_docx(p)
        elif ext in ('.md', '.markdown'):
            data = extract_markdown(p.read_text(encoding='utf-8', errors='replace'))
        elif ext == '.tex':
            data = extract_latex(p.read_text(encoding='utf-8', errors='replace'))
        else:
            data = extract_plain_text(p.read_text(encoding='utf-8', errors='replace'))

    rep = AuditReport(label, resolved_profile, final)
    all_text = '\n'.join(t for _, t in data['all_lines'])
    zh_prose: list[tuple[str, str]] = data['zh_prose']
    en_prose: list[tuple[str, str]] = data['en_prose']

    # ---------------- 1. 水印与残留（硬门禁）
    g1 = '水印与残留'
    if data['is_docx']:
        if data['meta_hits']:
            rep.fail(g1, 'Word 文档属性不含生成工具/模板水印',
                     f"检出 {len(data['meta_hits'])} 处（可用 clean-meta 清除）",
                     data['meta_hits'][:4])
        else:
            rep.ok(g1, 'Word 文档属性不含生成工具/模板水印')

        if data['png_hits']:
            rep.warn(g1, '嵌入 PNG 不含脚本绘图库元数据',
                     f"检出 {len(data['png_hits'])} 处（可用 clean-meta 无损剥离）",
                     data['png_hits'][:4])
        else:
            rep.ok(g1, '嵌入 PNG 不含脚本绘图库元数据')

    inv_hits = scan_invisible_chars(all_text)
    if inv_hits:
        rep.fail(g1, '不含隐形/零宽 Unicode 水印字符', '检出 ' + '、'.join(inv_hits))
    else:
        rep.ok(g1, '不含隐形/零宽 Unicode 水印字符')

    pm_res = scan_placeholders_and_md(data['all_lines'], is_docx=data['is_docx'])
    if pm_res['ph_tags']:
        detail = f"检出 {len(pm_res['ph_samples'])} 处（{'、'.join(pm_res['ph_tags'][:5])}）"
        if final:
            rep.fail(g1, '终稿不含写作提示/待补占位或内部追踪标签', detail, pm_res['ph_samples'][:4])
        else:
            rep.warn(g1, '草稿期占位/内部标签提醒（终稿前须清零）', detail, pm_res['ph_samples'][:4])
    else:
        rep.ok(g1, '不含写作提示/待补占位或内部追踪标签')

    if data['is_docx']:
        if pm_res['md_samples']:
            rep.fail(g1, 'Word 正文不含未渲染 Markdown 语法残留',
                     f"检出 {len(pm_res['md_samples'])} 处（** / ### / `code`）", pm_res['md_samples'][:4])
        else:
            rep.ok(g1, 'Word 正文不含未渲染 Markdown 语法残留')

    # ---------------- 2. 排版与标点（仅 PASS/WARN）
    g2 = '排版与标点'
    if resolved_profile == 'word':
        pg = audit_zh_pangu(zh_prose, min_samples=10)
        if pg['warn']:
            rep.warn(g2, '中文正文间距自然（无机械盘古之白）',
                     f"中英/数字加空格 {pg['spaced']} 处（占 {pg['ratio_pct']:.0f}%，已排除单字母数学变量）")
        else:
            rep.ok(g2, '中文正文间距自然（无机械盘古之白）',
                   f"检出 {pg['spaced']}/{pg['total']} 处" if pg['total'] else '无中英混排样本')
    else:
        rep.ok(g2, f'盘古之白检测（profile={resolved_profile} 默认放行）')

    sig = audit_style_signals(
        zh_prose, en_prose, data['label_lines'],
        force_en=force_en, fallback_en_text=all_text,
    )

    if sig['punct']['warn']:
        rep.warn(g2, '中文正文标点规范', sig['punct']['detail'], sig['punct']['samples'])
    else:
        rep.ok(g2, '中文正文标点规范')

    # ---------------- 3. 文风与结构信号（全部仅 PASS/WARN，绝不设 FAIL）
    g3 = '文风与结构信号（人工结合语境复核）'
    for key, title in (
        ('telegraph', '句长节奏自然（防过度拆句电报腔）'),
        ('paren', '段落括注密度克制（无高密/套娃括号）'),
        ('cliche', '中文 AI 高频套话与报幕过渡抽样'),
        ('label_list', '无机械“短标签：长解释”连续列表堆叠'),
        ('vague_ref', '无模糊图表方位引用（如上图/如下表）'),
        ('en_ai', '英文摘要/英文段落 AI 重灾词抽样'),
    ):
        item = sig[key]
        if item['warn']:
            rep.warn(g3, title, item['detail'], item['samples'])
        else:
            rep.ok(g3, title, item['detail'])

    # ---------------- 4. 引用与题注规范（仅对 .docx 生效）
    if data['is_docx']:
        g4 = '引用与题注规范（Word 原生域）'
        bookmarks = data.get('bookmarks') or set()
        ref_fields = data.get('ref_fields') or []
        field_errors = data.get('field_errors') or []
        captions = data.get('captions') or []
        static_refs = data.get('static_refs') or []

        broken_refs = [f"{rf['loc']} -> {rf['bm']}" for rf in ref_fields if rf['bm'] not in bookmarks]
        if broken_refs or field_errors:
            det_parts = []
            if broken_refs:
                det_parts.append(f'断链书签 {len(broken_refs)} 处')
            if field_errors:
                det_parts.append(f'域报错文案 {len(field_errors)} 处')
            rep.fail(g4, '交叉引用域书签完整且无域报错', '；'.join(det_parts), (broken_refs + field_errors)[:4])
        elif ref_fields:
            rep.ok(g4, '交叉引用域书签完整且无域报错', f'共 {len(ref_fields)} 处 REF/NOTEREF 域全部有效')
        else:
            rep.ok(g4, '交叉引用域书签完整且无域报错', '文档无 REF 域断链或域报错')

        if captions:
            manual_caps = [c for c in captions if not c['has_seq']]
            if manual_caps:
                rep.warn(
                    g4,
                    '图/表/代码/算法题注使用 Word 原生 SEQ 自动编号域',
                    f'{len(manual_caps)}/{len(captions)} 处为静态手写编号（建议用 mode_any_template/docx_primitives.py 改为原生 SEQ 域）',
                    [f"{c['loc']}: {c['text']}" for c in manual_caps[:4]],
                )
            else:
                rep.ok(g4, '图/表/代码/算法题注使用 Word 原生 SEQ 自动编号域', f'{len(captions)} 处全部使用 SEQ 域')
        else:
            rep.ok(g4, '图/表/代码/算法题注使用 Word 原生 SEQ 自动编号域', '未检出图/表/代码/算法题注')

        no_h_refs = [rf for rf in ref_fields if not rf['has_h']]
        ref_warns = []
        ref_samples = []
        if no_h_refs:
            ref_warns.append(f'{len(no_h_refs)}/{len(ref_fields)} 处 REF 域缺少 \\h 跳转开关')
            ref_samples.extend(f"{rf['loc']} 缺\\h -> {rf['bm']}" for rf in no_h_refs[:2])
        if static_refs:
            ref_warns.append(f'正文检出 {len(static_refs)} 处静态手写编号引用（建议改为原生 REF \\h 域支持 Ctrl+Click 跳转）')
            ref_samples.extend(f'{loc} 静态「{tok}」：{preview}…' for loc, tok, preview in static_refs[:4])
        if ref_warns:
            rep.warn(g4, '正文图表/代码交叉引用使用原生 REF \\h 域', '；'.join(ref_warns), ref_samples[:4])
        elif ref_fields:
            rep.ok(g4, '正文图表/代码交叉引用使用原生 REF \\h 域', f'{len(ref_fields)} 处均支持 Ctrl+Click 跳转且无静态手写编号')
        else:
            rep.ok(g4, '正文图表/代码交叉引用使用原生 REF \\h 域', '正文未检出需交叉引用的图表/代码编号')

    return rep


# ---------------------------------------------------------------- .docx 无损去水印
def _register_xml_namespaces(raw_xml: bytes):
    head = raw_xml[:4000].decode('utf-8', 'ignore')
    for pfx, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        if pfx in ('xml', 'xmlns'):
            continue
        try:
            ET.register_namespace(pfx, uri)
        except (ValueError, TypeError):
            pass
    m_def = re.search(r'xmlns="([^"]+)"', head)
    if m_def:
        ET.register_namespace('', m_def.group(1))


def clean_core_xml(raw: bytes, author: str | None = None, title: str | None = None) -> tuple[bytes, list[str]]:
    """清理 core.xml 水印；当显式传入 author/title 且原 XML 缺对应节点时自动补建（解决 FB-009）。"""
    ET.register_namespace('cp', 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties')
    ET.register_namespace('dc', 'http://purl.org/dc/elements/1.1/')
    _register_xml_namespaces(raw)
    root = ET.fromstring(raw)
    changes: list[str] = []

    for tag_full, kind in ((DC_NS + 'description', 'description'),
                           (DC_NS + 'creator', 'creator'),
                           (CP_NS + 'lastModifiedBy', 'lastModifiedBy'),
                           (DC_NS + 'title', 'title')):
        el = root.find(tag_full)
        if kind == 'description':
            if el is not None:
                cur = (el.text or '').strip()
                if cur and META_WATERMARK_RE.search(cur):
                    el.text = ''
                    changes.append(f'core.xml:清空 description({cur!r})')
        elif kind in ('creator', 'lastModifiedBy'):
            if author is not None:
                if el is None:
                    el = ET.SubElement(root, tag_full)
                    el.text = author
                    changes.append(f'core.xml:新增 {kind}->{author!r}')
                else:
                    cur = (el.text or '').strip()
                    if cur != author:
                        el.text = author
                        changes.append(f'core.xml:{kind}->{author!r}')
            elif el is not None:
                cur = (el.text or '').strip()
                if cur and (META_WATERMARK_RE.search(cur) or TEMPLATE_RESIDUAL_AUTHOR_RE.match(cur)):
                    el.text = ''
                    changes.append(f'core.xml:清空 {kind}({cur!r})')
        elif kind == 'title':
            if title is not None:
                if el is None:
                    el = ET.SubElement(root, tag_full)
                    el.text = title
                    changes.append(f'core.xml:新增 title->{title!r}')
                else:
                    cur = (el.text or '').strip()
                    if cur != title:
                        el.text = title
                        changes.append(f'core.xml:title->{title!r}')
            elif el is not None:
                cur = (el.text or '').strip()
                if cur and (META_WATERMARK_RE.search(cur) or cur in ('空白演示', '空白文档')):
                    el.text = ''
                    changes.append(f'core.xml:清空 title({cur!r})')

    if not changes:
        return raw, []
    return ET.tostring(root, encoding='utf-8', xml_declaration=True), changes


def clean_app_xml(raw: bytes) -> tuple[bytes, list[str]]:
    _register_xml_namespaces(raw)
    root = ET.fromstring(raw)
    changes: list[str] = []
    for el in root.iter():
        if el.tag.split('}')[-1] == 'Application':
            cur = (el.text or '').strip()
            if cur and META_WATERMARK_RE.search(cur):
                el.text = 'Microsoft Office Word'
                changes.append(f'app.xml:Application({cur!r})->Microsoft Office Word')
    if not changes:
        return raw, []
    return ET.tostring(root, encoding='utf-8', xml_declaration=True), changes


def clean_custom_xml(raw: bytes) -> tuple[bytes, list[str]]:
    _register_xml_namespaces(raw)
    root = ET.fromstring(raw)
    changes: list[str] = []
    for prop in list(root):
        pname = (prop.get('name') or '').strip()
        pval = ''.join(prop.itertext()).strip()
        if META_WATERMARK_RE.search(pname) or META_WATERMARK_RE.search(pval):
            root.remove(prop)
            changes.append(f'custom.xml:移除属性 {pname!r}')
    if not changes:
        return raw, []
    return ET.tostring(root, encoding='utf-8', xml_declaration=True), changes


# 兼容旧内部命名
_clean_core_xml = clean_core_xml
_clean_app_xml = clean_app_xml
_clean_custom_xml = clean_custom_xml


def run_clean_meta(
    src_path: Path,
    out_path: Path | None = None,
    in_place: bool = False,
    author: str | None = None,
    title: str | None = None,
) -> tuple[Path, list[str]]:
    if not src_path.is_file():
        raise FileNotFoundError(f'文件不存在：{src_path}')
    if src_path.suffix.lower() != '.docx':
        raise ValueError('clean-meta 仅支持 .docx 文件')
    if in_place and out_path is not None:
        raise ValueError('--in-place 与 -o 不能同时指定')

    target = src_path if in_place else (out_path or src_path.with_name(src_path.stem + '_cleaned.docx'))
    changes: list[str] = []

    fd, tmp_name = tempfile.mkstemp(suffix='.docx', dir=str(target.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(src_path, 'r') as zin, zipfile.ZipFile(tmp_path, 'w') as zout:
            for info in zin.infolist():
                raw = zin.read(info.filename)
                new_bytes = raw
                if info.filename == 'docProps/core.xml':
                    new_bytes, c = clean_core_xml(raw, author, title)
                    changes.extend(c)
                elif info.filename == 'docProps/app.xml':
                    new_bytes, c = clean_app_xml(raw)
                    changes.extend(c)
                elif info.filename == 'docProps/custom.xml':
                    new_bytes, c = clean_custom_xml(raw)
                    changes.extend(c)
                elif info.filename.startswith('word/media/') and info.filename.lower().endswith('.png'):
                    new_bytes, removed = strip_png_tool_chunks(raw)
                    for r_item in removed:
                        changes.append(f"{info.filename.split('/')[-1]}:移除 {r_item}")
                zinfo = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zinfo.compress_type = info.compress_type
                zout.writestr(zinfo, new_bytes)
        os.replace(tmp_path, target)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise

    return target, changes


# ---------------------------------------------------------------- CLI 入口
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog='audit_engine.py',
        description='统一报告/论文反 AI 味体检与 .docx 无损去水印工具（零第三方依赖）',
    )
    sub = p.add_subparsers(dest='cmd', required=True)

    p_aud = sub.add_parser('audit', help='对 .docx / .md / .txt / .tex / stdin 执行水印与轻量文风体检')
    p_aud.add_argument('target', help='待检文件路径，传 - 表示读取标准输入')
    p_aud.add_argument('--profile', choices=['auto', 'word', 'markdown', 'latex'], default='auto',
                       help='排版检测模式：word 开启盘古之白检测，markdown/latex 默认放行（默认 auto）')
    p_aud.add_argument('--final', action='store_true',
                       help='终稿门禁模式：将残余【待补】/[待补]/TODO 等标签升格为 FAIL')
    p_aud.add_argument('--en', action='store_true',
                       help='强制执行英文 AI 重灾词抽样（适合全英文论文或英文草稿）')
    p_aud.add_argument('--json', action='store_true', dest='as_json',
                       help='以 JSON 格式输出检测结果')

    p_cln = sub.add_parser('clean-meta', help='无损清除 .docx 文档属性水印与 PNG 绘图库文本块（零版式改动）')
    p_cln.add_argument('input_docx', help='输入 .docx 路径')
    p_cln.add_argument('-o', '--output', help='输出路径（默认在同目录生成 *_cleaned.docx）')
    p_cln.add_argument('--in-place', action='store_true', help='原子覆盖原文件')
    p_cln.add_argument('--author', help='将作者与最后修改人更新为指定姓名（缺节点自动创建）')
    p_cln.add_argument('--title', help='更新文档标题属性（缺节点自动创建）')
    return p


def main(argv: list[str] | None = None) -> int:
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except Exception:
        pass

    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        if args.cmd == 'audit':
            rep = run_audit(args.target, profile=args.profile, final=args.final, force_en=args.en)
            if args.as_json:
                print(json.dumps(rep.to_dict(), ensure_ascii=False, indent=2))
            else:
                print(rep.render_text())
            return 1 if rep.counts()['FAIL'] > 0 else 0

        if args.cmd == 'clean-meta':
            out = Path(args.output) if args.output else None
            target, changes = run_clean_meta(
                Path(args.input_docx),
                out_path=out,
                in_place=args.in_place,
                author=args.author,
                title=args.title,
            )
            print(f'已输出清理后文件：{target}')
            if changes:
                print(f'共清理 {len(changes)} 处元数据：')
                for c in changes:
                    print(f'  - {c}')
            else:
                print('未发现需要清理的文档属性或 PNG 软件元数据（已原样输出）。')
            return 0
    except Exception as exc:
        print(f'错误：{exc}', file=sys.stderr)
        return 2

    return 0


if __name__ == '__main__':
    sys.exit(main())
