#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""v2.0 共享内核自动化回归测试：core/inline_parser.py、core/png_cleaner.py、core/audit_engine.py。

覆盖 FB-001 / FB-006 / FB-009 / FB-010 全部正反边界（纯 Python 3 标准库）。
"""

from __future__ import annotations

import json
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
if str(SKILL_ROOT) not in sys.path:
    sys.path.insert(0, str(SKILL_ROOT))

from core import audit_engine as mod  # noqa: E402
from core.inline_parser import iter_ref_tags, parse_inline  # noqa: E402
from core.png_cleaner import (  # noqa: E402
    clean_image_bytes,
    iter_png_chunks,
    read_image_size,
    scan_png_tool_chunks,
    strip_png_tool_chunks,
)


def _png_chunk(ctype: bytes, payload: bytes) -> bytes:
    crc = zlib.crc32(ctype + payload) & 0xFFFFFFFF
    return struct.pack('>I', len(payload)) + ctype + payload + struct.pack('>I', crc)


def make_test_png(with_tool_tag: bool = True, width: int = 2, height: int = 2) -> bytes:
    """Construct a valid RGB PNG with pHYs DPI chunk and optional Matplotlib/Graphviz tEXt/zTXt chunks."""
    ihdr = struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)
    phys = struct.pack('>IIB', 3780, 3780, 1)  # 96 DPI
    row = b'\x00' + (b'\x33\x66\x99' * width)
    idat = zlib.compress(row * height)
    parts = [
        b'\x89PNG\r\n\x1a\n',
        _png_chunk(b'IHDR', ihdr),
        _png_chunk(b'pHYs', phys),
    ]
    if with_tool_tag:
        parts.append(_png_chunk(b'tEXt', b'Software\x00Matplotlib version 3.9.0, https://matplotlib.org/'))
        parts.append(_png_chunk(b'zTXt', b'Creator\x00\x00' + zlib.compress(b'Graphviz dot 9.0')))
        parts.append(_png_chunk(b'tEXt', b'Title\x00Architecture Diagram'))
    parts.append(_png_chunk(b'IDAT', idat))
    parts.append(_png_chunk(b'IEND', b''))
    return b''.join(parts)


def make_synthetic_docx(
    path: Path,
    paragraphs: list[tuple[str, str | None]],
    *,
    table_paras: list[str] | None = None,
    meta_dirty: bool = False,
    png_dirty: bool = False,
    omit_creator_nodes: bool = False,
) -> Path:
    p_xml_parts = []
    for text, font in paragraphs:
        rpr = f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}"/></w:rPr>' if font else ''
        esc = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        p_xml_parts.append(f'<w:p><w:r>{rpr}<w:t>{esc}</w:t></w:r></w:p>')

    tbl_xml = ''
    if table_paras:
        cells = []
        for t in table_paras:
            esc = t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            cells.append(f'<w:p><w:r><w:t>{esc}</w:t></w:r></w:p>')
        tbl_xml = f'<w:tbl><w:tr><w:tc>{"".join(cells)}</w:tc></w:tr></w:tbl>'

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:body>{"".join(p_xml_parts)}{tbl_xml}<w:sectPr/></w:body></w:document>'
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '</w:styles>'
    )
    if omit_creator_nodes:
        core_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties '
            'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            '</cp:coreProperties>'
        )
    else:
        creator = 'python-docx' if meta_dirty else 'Author'
        last_mod = 'wanlin' if meta_dirty else 'Author'
        desc = '由模板生成工具自动构建' if meta_dirty else ''
        core_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties '
            'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            f'<dc:title>Report</dc:title>'
            f'<dc:creator>{creator}</dc:creator>'
            f'<dc:description>{desc}</dc:description>'
            f'<cp:lastModifiedBy>{last_mod}</cp:lastModifiedBy>'
            '</cp:coreProperties>'
        )
    app_name = 'WPS Office 12.1' if meta_dirty else 'Microsoft Office Word'
    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        f'<Application>{app_name}</Application>'
        '</Properties>'
    )
    custom_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="KSOProductBuildVer">'
        '<vt:lpwstr>2052-12.1.0</vt:lpwstr></property>'
        '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="CustomCourse">'
        '<vt:lpwstr>OS</vt:lpwstr></property>'
        '</Properties>'
    )

    with zipfile.ZipFile(path, 'w', compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', document_xml.encode('utf-8'))
        z.writestr('word/styles.xml', styles_xml.encode('utf-8'))
        z.writestr('docProps/core.xml', core_xml.encode('utf-8'))
        z.writestr('docProps/app.xml', app_xml.encode('utf-8'))
        if meta_dirty:
            z.writestr('docProps/custom.xml', custom_xml.encode('utf-8'))
        z.writestr('word/media/image1.png', make_test_png(with_tool_tag=png_dirty))
    return path


class TestCoreInlineParser(unittest.TestCase):
    def test_fb006_negative_cases_preserved_verbatim(self):
        cases = [
            '性能区间5.64~5.84GB，费用约0.1~0.2元，模块F01~F20与UC01~UC04',
            '公式 a * b + c * d 与 a*b + c*d 以及指针 int *p, *q',
            '异或表达式 x ^ y ^ z 与幂次 x**2 + y**2',
        ]
        for s in cases:
            self.assertEqual(parse_inline(s), [('text', s)], f'unexpected tokenization for {s!r}')

    def test_fb006_positive_and_escape_cases(self):
        self.assertEqual(
            parse_inline('*c*~i~、H~2~O、a~i,j~、10_{2}、2^{n+1}、*O*(*n*^2^)'),
            [
                ('italic', 'c'), ('sub', 'i'),
                ('text', '、H'), ('sub', '2'),
                ('text', 'O、a'), ('sub', 'i,j'),
                ('text', '、10'), ('sub', '2'),
                ('text', '、2'), ('sup', 'n+1'),
                ('text', '、'), ('italic', 'O'), ('text', '('), ('italic', 'n'), ('sup', '2'), ('text', ')'),
            ],
        )
        self.assertEqual(
            parse_inline(r'转义 \~ 与 \^ 与 \* 以及 **粗体** 和 [@fig:arch]'),
            [
                ('text', '转义 ~ 与 ^ 与 * 以及 '),
                ('bold', '粗体'),
                ('text', ' 和 '),
                ('ref', 'fig:arch'),
            ],
        )
        self.assertEqual(
            list(iter_ref_tags('见[@fig:f1]与[@cite:k1,k2]以及[@citesubj:k3]')),
            [('fig', 'f1'), ('cite', 'k1,k2'), ('citesubj', 'k3')],
        )


class TestCorePngCleaner(unittest.TestCase):
    def test_lossless_strip_without_pillow(self):
        raw = make_test_png(with_tool_tag=True, width=12, height=8)
        self.assertEqual(len(scan_png_tool_chunks(raw)), 2)
        cleaned, removed = strip_png_tool_chunks(raw)
        self.assertEqual(len(removed), 2)
        self.assertEqual(scan_png_tool_chunks(cleaned), [])
        self.assertEqual(read_image_size(cleaned), (12, 8))
        chunks = [(ct, pl) for _, _, ct, pl in iter_png_chunks(cleaned)]
        ctypes = [ct for ct, _ in chunks]
        self.assertIn('pHYs', ctypes)
        self.assertIn('IDAT', ctypes)
        self.assertTrue(any(ct == 'tEXt' and b'Architecture Diagram' in pl for ct, pl in chunks))

        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / 'fig.png'
            p.write_bytes(raw)
            out_b, ext, w, h, rem = clean_image_bytes(p, allow_pillow_jpeg=False)
            self.assertEqual((ext, w, h, len(rem)), ('png', 12, 8, 2))
            self.assertEqual(scan_png_tool_chunks(out_b), [])


class TestCoreAuditEngine(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.td = Path(self._td.name)

    def tearDown(self):
        self._td.cleanup()

    def _by_name(self, rep: mod.AuditReport) -> dict[str, dict]:
        return {it['name']: it for it in rep.items}

    def test_clean_markdown_passes_zero_warn(self):
        md = self.td / 'clean.md'
        md.write_text(
            '---\ntitle: Sample\n---\n\n'
            '# 缓存模块设计与验证\n\n'
            '值得注意的是，本实验在时间窗口 W 内统计活动记录（AR）与执行延迟（ms）的变化趋势——'
            '通过递归调用函数 `foo(bar(x))` 完成归一化计算，测试覆盖偏移 3 与偏移 4……\n\n'
            '在混合负载测试中，分段 LRU 策略将平均延迟从 186.5ms 降至 114.9ms，详见图2-1与表2-1。'
            '实现中把新写入页放入试用队列，仅在二次命中后才晋升至保护队列，避免单次顺序扫描冲刷热点页。\n\n'
            '```python\n# TODO: code comment inside fence should be ignored\nprint("hello...")\n```\n\n'
            '## ABSTRACT\n\n'
            'This report designs and evaluates a segmented LRU buffer pool for mixed workloads. '
            'Benchmark results show that the implementation reduces average query latency by 38.4% '
            'compared with the static baseline while staying within the memory budget.\n\n'
            '## 五、参考文献\n\n'
            '[1] Doe J. Delving into pivotal database landscapes[J]. VLDB, 2025.\n',
            encoding='utf-8',
        )
        rep = mod.run_audit(str(md), profile='auto', final=True)
        self.assertEqual(rep.counts()['FAIL'], 0, rep.render_text())
        self.assertEqual(rep.counts()['WARN'], 0, rep.render_text())

    def test_fb009_power_operator_numbered_refs_and_missing_creator_nodes(self):
        # 1. x**2 + y**2 MUST NOT trigger Markdown leak FAIL; numbered ref heading exempts bibliography
        docx_ok = self.td / 'fb009_ok.docx'
        make_synthetic_docx(
            docx_ok,
            paragraphs=[
                ('一、实验方法', None),
                ('本算法计算表达式为x**2 + y**2，结果保存在缓存数组中，整体运行稳定且无溢出。', None),
                ('第6章 参考文献', None),
                ('[1] Smith A. Delving into pivotal landscapes of systems[J]. SOSP, 2025.', None),
            ],
            omit_creator_nodes=True,
        )
        rep = mod.run_audit(str(docx_ok), profile='word', final=True)
        by = self._by_name(rep)
        self.assertEqual(rep.counts()['FAIL'], 0, rep.render_text())
        self.assertEqual(by['Word 正文不含未渲染 Markdown 语法残留']['level'], 'PASS')
        self.assertEqual(by['英文摘要/英文段落 AI 重灾词抽样']['level'], 'PASS')

        # 2. clean-meta --author --title creates missing dc:creator / cp:lastModifiedBy / dc:title
        cleaned = self.td / 'fb009_cleaned.docx'
        _, changes = mod.run_clean_meta(docx_ok, out_path=cleaned, author='测试作者', title='实验报告')
        self.assertEqual(len(changes), 3, changes)
        with zipfile.ZipFile(cleaned) as z:
            core_txt = z.read('docProps/core.xml').decode('utf-8')
            self.assertIn('测试作者', core_txt)
            self.assertIn('实验报告', core_txt)
            self.assertIn('creator', core_txt)
            self.assertIn('lastModifiedBy', core_txt)

    def test_negative_slop_and_fb010_small_sample_telegraph_and_vague_table(self):
        md = self.td / 'slop.md'
        md.write_text(
            '# 实验报告\n\n'
            '值得注意的是，在实验 3 中系统采用 Python 3.12 对 120 组 TPC-H 负载展开评估，'
            '与 PostgreSQL 16 引擎完全咬合。前三个单元固定作为联系单元，S[B]存放静态链SL（指向直接外层（不含自身）基址），'
            'S[B+1]存放动态链DL（指向调用者的活动记录基址），S[B+2]存放返回地址RA（保存调用点之后的下一条指令下标）；'
            '相对地址从 3 开始(对应S[B+3]、S[B+4]...)—这种设计全面赋能查询优化。如上表所示，综上所述，效果显著。\n\n'
            '系统包含四个模块。第一是监控器。第二是生成器。第三是评估器。第四是调度器。'
            '监控器收集日志。生成器提出候选。评估器计算代价。调度器执行变更。\n\n'
            '- **高内聚低耦合**：模块职责划分非常清晰，各子组件之间全部通过标准接口通信，易于后续长期维护。\n'
            '- **极致性能表现**：通过热点数据常驻内存的方式大幅减少磁盘随机访问次数，显著提升系统吞吐量。\n'
            '- **良好可扩展性**：架构预留了多种替换策略的抽象接口，便于后续根据真实业务场景灵活切换。\n\n'
            '实验结果见 [待补：运行截图]，同时保留了"半角引号"。\n\n'
            '## ABSTRACT\n\n'
            'This paper delves into adaptive indexing and underscores its pivotal role '
            'in the intricate landscape of database optimization.\n',
            encoding='utf-8',
        )
        rep_draft = mod.run_audit(str(md), profile='word', final=False)
        self.assertEqual(rep_draft.counts()['FAIL'], 0, rep_draft.render_text())
        by = self._by_name(rep_draft)
        for name in (
            '中文正文间距自然（无机械盘古之白）',
            '中文正文标点规范',
            '句长节奏自然（防过度拆句电报腔）',
            '段落括注密度克制（无高密/套娃括号）',
            '中文 AI 高频套话与报幕过渡抽样',
            '无机械“短标签：长解释”连续列表堆叠',
            '无模糊图表方位引用（如上图/如下表）',
            '英文摘要/英文段落 AI 重灾词抽样',
            '草稿期占位/内部标签提醒（终稿前须清零）',
        ):
            self.assertEqual(by[name]['level'], 'WARN', f'Expected WARN for {name}')

        rep_final = mod.run_audit(str(md), profile='word', final=True)
        self.assertEqual(rep_final.counts()['FAIL'], 1, rep_final.render_text())

    def test_docx_watermarks_backticks_and_lossless_clean_meta(self):
        docx_path = self.td / 'dirty.docx'
        make_synthetic_docx(
            docx_path,
            paragraphs=[
                ('实验报告', None),
                ('printf("TODO: %d...", x);', 'Consolas'),
            ],
            table_paras=[
                '正文存在隐形字符\u200b、未渲染的**加粗**以及反引号`foo()`残留。',
            ],
            meta_dirty=True,
            png_dirty=True,
        )
        rep = mod.run_audit(str(docx_path), profile='auto', final=True)
        by = self._by_name(rep)
        self.assertEqual(by['Word 文档属性不含生成工具/模板水印']['level'], 'FAIL')
        self.assertEqual(by['嵌入 PNG 不含脚本绘图库元数据']['level'], 'WARN')
        self.assertEqual(by['不含隐形/零宽 Unicode 水印字符']['level'], 'FAIL')
        self.assertEqual(by['Word 正文不含未渲染 Markdown 语法残留']['level'], 'FAIL')
        self.assertEqual(by['不含写作提示/待补占位或内部追踪标签']['level'], 'PASS')

        cleaned = self.td / 'cleaned.docx'
        _, changes = mod.run_clean_meta(docx_path, out_path=cleaned, author='测试作者')
        self.assertGreaterEqual(len(changes), 5)
        with zipfile.ZipFile(docx_path) as z0, zipfile.ZipFile(cleaned) as z1:
            self.assertEqual(z0.read('word/document.xml'), z1.read('word/document.xml'))
            self.assertEqual(scan_png_tool_chunks(z1.read('word/media/image1.png')), [])
            cust = z1.read('docProps/custom.xml').decode('utf-8')
            self.assertIn('CustomCourse', cust)
            self.assertNotIn('KSOProductBuildVer', cust)

        rep2 = mod.run_audit(str(cleaned), profile='auto', final=False)
        by2 = self._by_name(rep2)
        self.assertEqual(by2['Word 文档属性不含生成工具/模板水印']['level'], 'PASS')
        self.assertEqual(by2['嵌入 PNG 不含脚本绘图库元数据']['level'], 'PASS')

    def test_cli_json_and_stdin(self):
        script = SKILL_ROOT / 'core' / 'audit_engine.py'
        proc = subprocess.run(
            [sys.executable, '-B', str(script), 'audit', '-', '--profile', 'word', '--json'],
            input='本实验实现了词法分析程序，输入源程序文件后依次输出单词编码与分类统计。\n',
            text=True,
            encoding='utf-8',
            capture_output=True,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        payload = json.loads(proc.stdout)
        self.assertEqual(payload['summary']['FAIL'], 0)
        self.assertEqual(payload['profile'], 'word')


if __name__ == '__main__':
    unittest.main(verbosity=2)
