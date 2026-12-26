#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""v2.0 路径 B（mode_any_template）自动化回归测试。

覆盖 FB-005 / FB-006 / FB-007 / FB-011 / FB-012：
  - flat 模式前向/后向引用 + [@sec:] 无 numPr 不刷 0
  - chapter 模式自动注入 Heading 1/2/3 多级编号 + STYLEREF 1 \\s + REF \\w \\h 真机 Word COM 实测
  - 不齐列数/列宽/对齐表格安全归一化 + 刷域前 ECMA-376 tcPr 顺序断言
  - 合成合并单元格表格型实验报告模板原位 inspect_template / find_cell_by_label / fill_cell + Word COM
  - word_com_check.ps1 拦截英文 Error! 域报错反例验证
"""

from __future__ import annotations

import json
import platform
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
import xml.etree.ElementTree as ET
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
if str(SKILL_ROOT) not in sys.path:
    sys.path.insert(0, str(SKILL_ROOT))

from core.audit_engine import run_audit  # noqa: E402

try:
    from docx import Document
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn
    from mode_any_template.docx_primitives import (
        NBHYPHEN,
        TCPR_ORDER,
        ReportDocxBuilder,
        find_cell_by_label,
        inspect_template,
        refresh_fields_word_com,
    )
    HAS_DOCX = True
except ImportError:  # pragma: no cover
    HAS_DOCX = False

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def _png_chunk(ctype: bytes, payload: bytes) -> bytes:
    crc = zlib.crc32(ctype + payload) & 0xFFFFFFFF
    return struct.pack('>I', len(payload)) + ctype + payload + struct.pack('>I', crc)


def make_dirty_png() -> bytes:
    ihdr = struct.pack('>IIBBBBB', 4, 4, 8, 2, 0, 0, 0)
    phys = struct.pack('>IIB', 3780, 3780, 1)
    idat = zlib.compress((b'\x00' + b'\x44\x88\xcc' * 4) * 4)
    return b''.join([
        b'\x89PNG\r\n\x1a\n',
        _png_chunk(b'IHDR', ihdr),
        _png_chunk(b'pHYs', phys),
        _png_chunk(b'tEXt', b'Software\x00Matplotlib 3.9'),
        _png_chunk(b'IDAT', idat),
        _png_chunk(b'IEND', b''),
    ])


def _assert_tcpr_order(testcase: unittest.TestCase, docx_path: Path):
    with zipfile.ZipFile(docx_path) as z:
        root = ET.fromstring(z.read('word/document.xml'))
    for tcPr in root.iter(W + 'tcPr'):
        tags = [ch.tag.split('}')[-1] for ch in tcPr]
        idxs = [TCPR_ORDER.index(t) for t in tags if t in TCPR_ORDER]
        testcase.assertEqual(idxs, sorted(idxs), f'Invalid ECMA-376 tcPr order: {tags}')


@unittest.skipUnless(HAS_DOCX, 'python-docx not installed')
class TestAnyTemplateDocx(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.td = Path(self._td.name)
        self.img = self.td / 'diag.png'
        self.img.write_bytes(make_dirty_png())

    def tearDown(self):
        self._td.cleanup()

    def test_flat_mode_forward_refs_and_no_zero_sec_ref(self):
        out = self.td / 'flat.docx'
        doc = Document()
        b = ReportDocxBuilder(doc, numbering_mode='flat')
        b.add_body(
            '前向引用[@sec:sec_design]、[@sec:sec_plain]、[@fig:pipe]、[@tbl:fields]、[@code:scan]、式[@eq:cost]，'
            '范围5.64~5.84GB与F01~F20以及公式 a * b + c * d 和异或 x ^ y ^ z，下标*c*~i~与H~2~O与10_{2}与2^{n+1}。'
        )
        b.add_heading('第1节 设计与实现', level=1, ref_id='sec_design')
        b.add_figure(self.img, '含H~2~O下标的系统拓扑', ref_id='pipe', width_cm=8.0)
        # FB-007：故意传入不齐行（行长 3 > 表头长 2）与短 align 数组
        b.add_table('核心字段分工', ['字段', '说明'], [['sym', '当前单词类别码', '附加备注']], align=['left'], ref_id='fields')
        b.add_code_block('词法扫描主循环', "while (ch == ' ') getch();", ref_id='scan')
        b.add_equation('T(n) = O(n^2^)', ref_id='cost')
        b.add_heading('实验总结', level=1, ref_id='sec_plain')
        b.add_body('后向回溯[@sec:sec_design]与[@sec:sec_plain]，文献[@citesubj:knuth]提出[@cite:knuth]。')
        b.add_heading('参考文献', level=1)
        b.add_reference_item(1, 'Knuth D E. The Art of Computer Programming[M]. 1997.', ref_id='knuth')
        b.finalize(strict=True, author='测试作者')
        doc.save(str(out))

        # 刷域前断言 tcPr 严格满足 ECMA-376 顺序（FB-007）
        _assert_tcpr_order(self, out)

        # 真机 Word COM 刷域验证（FB-005）
        res = refresh_fields_word_com(out, mode='generic')
        if not res.get('skipped'):
            self.assertTrue(res.get('refreshed'), res)
            self.assertEqual(res.get('field_errors'), 0, res)
            doc_after = Document(str(out))
            joined = '\n'.join(p.text for p in doc_after.paragraphs)
            self.assertIn('前向引用第1节、实验总结、图1、表1、代码1、式（1）', joined)
            self.assertIn('后向回溯第1节与实验总结', joined)
            self.assertIn('5.64~5.84GB与F01~F20以及公式 a * b + c * d 和异或 x ^ y ^ z', joined)
            self.assertNotIn('错误', joined)

        rep = run_audit(str(out), profile='word', final=True)
        self.assertEqual(rep.counts()['FAIL'], 0, rep.render_text())
        self.assertEqual(rep.counts()['WARN'], 0, rep.render_text())

    def test_fb005_chapter_mode_word_com_zero_errors_and_strategies(self):
        # 1. strict strategy on blank doc (no Heading 1 numPr) raises ValueError
        with self.assertRaises(ValueError):
            ReportDocxBuilder(Document(), numbering_mode='chapter', chapter_numbering_strategy='strict')

        # 2. fallback strategy downgrades safely to flat
        b_fb = ReportDocxBuilder(Document(), numbering_mode='chapter', chapter_numbering_strategy='fallback')
        self.assertEqual(b_fb.numbering_mode, 'flat')
        self.assertTrue(b_fb.warnings)

        # 3. auto strategy injects Heading 1/2/3 numbering and passes real Word COM
        out = self.td / 'chapter.docx'
        doc = Document()
        b = ReportDocxBuilder(doc, numbering_mode='chapter', chapter_numbering_strategy='auto')
        b.add_heading('绪论', level=1, ref_id='s1')
        b.add_body('前文[@sec:s1]见[@tbl:t1]，后文见[@sec:s2]与[@sec:s21]。')
        b.add_table('指标表', ['指标', '数值'], [['延迟', '12ms']], ref_id='t1')
        b.add_heading('方法设计', level=1, ref_id='s2')
        b.add_heading('核心算法', level=2, ref_id='s21')
        b.add_figure(self.img, '算法流程图', ref_id='f2', width_cm=8.0)
        b.add_body('参见[@fig:f2]与[@sec:s21]。')
        b.finalize(strict=True, author='测试作者')
        doc.save(str(out))

        with zipfile.ZipFile(out) as z:
            dxml = z.read('word/document.xml').decode('utf-8')
            self.assertIn('STYLEREF 1 \\s', dxml)
            self.assertIn('SEQ 表 \\* ARABIC \\s 1', dxml)
            self.assertIn(NBHYPHEN, dxml)

        res = refresh_fields_word_com(out, mode='generic')
        if not res.get('skipped'):
            self.assertTrue(res.get('refreshed'), res)
            self.assertEqual(res.get('field_errors'), 0, res)
            doc_after = Document(str(out))
            joined = '\n'.join(p.text for p in doc_after.paragraphs)
            self.assertIn('前文第1章见表1\u20111，后文见第2章与2.1。', joined)
            self.assertIn('参见图2\u20111与2.1。', joined)

        rep = run_audit(str(out), profile='word', final=True)
        self.assertEqual(rep.counts()['FAIL'], 0, rep.render_text())
        self.assertEqual(rep.counts()['WARN'], 0, rep.render_text())

    def test_fb012_table_template_in_place_fill_preserves_borders_and_merges(self):
        # 构造一个典型的合并单元格实验报告大表模板（4 行 × 4 列，含横向 gridSpan 与纵向 vMerge + 底纹 + 边框）
        tpl_path = self.td / 'lab_form_template.docx'
        doc = Document()
        tbl = doc.add_table(rows=4, cols=4)
        # Row 0: 姓名 | [待补] | 学号 | [待补]
        tbl.cell(0, 0).text = '姓  名'
        tbl.cell(0, 1).text = '【请在此填写】'
        tbl.cell(0, 2).text = '学  号'
        tbl.cell(0, 3).text = '【请在此填写】'
        # Row 1: 实验目的（跨 1 列）| 内容区（横向合并 3 列，设自定义边框与浅灰底纹）
        tbl.cell(1, 0).text = '实验目的'
        merged_goal = tbl.cell(1, 1).merge(tbl.cell(1, 3))
        merged_goal.text = '【待补：填写实验目的】'
        merged_goal._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}><w:bottom w:val="double" w:sz="6" w:space="0" w:color="224466"/></w:tcBorders>'
        ))
        merged_goal._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="FAFAFA"/>'))
        # Row 2: 标题横幅（全行合并 4 列）
        hdr_banner = tbl.cell(2, 0).merge(tbl.cell(2, 3))
        hdr_banner.text = '实验过程与结果'
        # Row 3: 内容大框（全行合并 4 列）
        merged_proc = tbl.cell(3, 0).merge(tbl.cell(3, 3))
        merged_proc.text = '【待补：粘贴代码与截图】'
        doc.save(str(tpl_path))

        # 读取模板并执行 inspect_template -> find_cell_by_label -> fill_cell
        doc_work = Document(str(tpl_path))
        info = inspect_template(doc_work)
        self.assertEqual(len(info), 1)
        self.assertEqual((info[0]['rows'], info[0]['cols']), (4, 4))

        c_name = find_cell_by_label(doc_work, r'姓名', offset=(0, 1))
        c_sid = find_cell_by_label(doc_work, r'学号', offset=(0, 1))
        c_goal = find_cell_by_label(doc_work, r'实验目的', offset=(0, 1))
        c_proc = find_cell_by_label(doc_work, r'实验过程与结果', offset=(1, 0))
        self.assertIsNotNone(c_name)
        self.assertIsNotNone(c_sid)
        self.assertIsNotNone(c_goal)
        self.assertIsNotNone(c_proc)

        # 记录填充前的 tcPr XML，确保原位填充后零破坏
        orig_goal_tcpr = c_goal._tc.find(qn('w:tcPr')).xml
        orig_proc_tcpr = c_proc._tc.find(qn('w:tcPr')).xml

        b = ReportDocxBuilder(doc_work, numbering_mode='flat')
        b.fill_cell(c_name, '测试作者')
        b.fill_cell(c_sid, '202400000001')
        b.fill_cell(c_goal, '掌握词法分析程序的状态转换实现，并验证异常字符定位与恢复能力。')
        b.fill_cell(c_proc, [
            '核心扫描函数见[@code:scan]，编译与运行界面见[@fig:run]。',
            {'type': 'code', 'caption': '词法扫描核心代码', 'code': 'int getsym(void) { return 0; }', 'ref_id': 'scan'},
            {'type': 'figure', 'path': self.img, 'caption': '终端编译与运行输出', 'ref_id': 'run', 'width_cm': 8.0},
        ])
        b.finalize(strict=True, author='测试作者')

        # 断言原有边框、底纹与合并跨度 tcPr 逐字节保持不变
        self.assertEqual(c_goal._tc.find(qn('w:tcPr')).xml, orig_goal_tcpr)
        self.assertEqual(c_proc._tc.find(qn('w:tcPr')).xml, orig_proc_tcpr)

        out = self.td / 'lab_form_filled.docx'
        doc_work.save(str(out))

        res = refresh_fields_word_com(out, mode='generic')
        if not res.get('skipped'):
            self.assertTrue(res.get('refreshed'), res)
            self.assertEqual(res.get('field_errors'), 0, res)

        rep = run_audit(str(out), profile='word', final=True)
        self.assertEqual(rep.counts()['FAIL'], 0, rep.render_text())
        self.assertEqual(rep.counts()['WARN'], 0, rep.render_text())

    def test_fb011_word_com_catches_english_error_text(self):
        if platform.system() != 'Windows':
            self.skipTest('Windows-only Word COM test')
        bad_doc = self.td / 'en_error.docx'
        doc = Document()
        doc.add_paragraph('Result: Error! Reference source not found.')
        doc.save(str(bad_doc))

        ps1 = SKILL_ROOT / 'core' / 'word_com_check.ps1'
        proc = subprocess.run(
            ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
             '-File', str(ps1), '-Path', str(bad_doc), '-Mode', 'generic', '-Json'],
            capture_output=True, text=True, encoding='utf-8',
        )
        payload = json.loads(proc.stdout.strip().splitlines()[-1])
        if payload.get('skipped'):
            self.skipTest('Word COM unavailable')
        self.assertGreaterEqual(payload['field_errors'], 1, payload)
        self.assertEqual(proc.returncode, 1)


if __name__ == '__main__':
    unittest.main(verbosity=2)
