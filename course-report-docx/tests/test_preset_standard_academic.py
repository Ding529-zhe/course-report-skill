#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""v2.0 路径 C（presets/standard-academic-docx）全组合自动化回归测试。

覆盖 FB-001 ~ FB-004 + FB-006 ~ FB-011：
  - 5 节全量（含无 Pillow 纯标准库 PNG 清洗、题注/英文摘要行内格式、短 align 数组、3 人长学号封面）+ Word COM 11/11 PASS
  - 无英文摘要 5 节（0 空白页）
  - 4 节无摘要（check_report 识别精简版 0 WARN + word_com_check -ExpectSections 0 PASS）
  - 3 节中文摘要 & 2 节 light 模式
  - FB-008：include_toc=True + include_references=False + 正文含 [@cite:] 目录缓存同步 0 WARN
  - FB-010：反例注入（反引号、如上表、TPC-H 盘古、小样本单段电报腔、WPS/KSO 属性名、x**2+y**2 豁免）
  - logo_path 缺失显式报错；prepare_report.py 0 FAIL
"""

from __future__ import annotations

import copy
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
PRESET_ROOT = SKILL_ROOT / 'presets' / 'standard-academic-docx'
SCRIPTS_DIR = PRESET_ROOT / 'scripts'
for p in (SKILL_ROOT, SCRIPTS_DIR):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))

import build_report  # noqa: E402
import check_report  # noqa: E402
import prepare_report  # noqa: E402
from core.png_cleaner import scan_png_tool_chunks  # noqa: E402

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def _png_chunk(ctype: bytes, payload: bytes) -> bytes:
    crc = zlib.crc32(ctype + payload) & 0xFFFFFFFF
    return struct.pack('>I', len(payload)) + ctype + payload + struct.pack('>I', crc)


def make_dirty_png() -> bytes:
    ihdr = struct.pack('>IIBBBBB', 8, 6, 8, 2, 0, 0, 0)
    phys = struct.pack('>IIB', 3780, 3780, 1)
    idat = zlib.compress((b'\x00' + b'\x55\x88\xaa' * 8) * 6)
    return b''.join([
        b'\x89PNG\r\n\x1a\n',
        _png_chunk(b'IHDR', ihdr),
        _png_chunk(b'pHYs', phys),
        _png_chunk(b'tEXt', b'Software\x00Matplotlib 3.9.0'),
        _png_chunk(b'zTXt', b'Creator\x00\x00' + zlib.compress(b'Graphviz 10.0')),
        _png_chunk(b'IDAT', idat),
        _png_chunk(b'IEND', b''),
    ])


def run_word_com(docx_path: Path, mode: str = 'standard', expect_sections: int = 0) -> dict:
    if platform.system() != 'Windows':
        return {'skipped': True}
    ps1 = SKILL_ROOT / 'core' / 'word_com_check.ps1'
    proc = subprocess.run(
        ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
         '-File', str(ps1), '-Path', str(docx_path),
         '-Mode', mode, '-ExpectSections', str(expect_sections),
         '-UpdateFields', '-Json'],
        capture_output=True, text=True, encoding='utf-8',
    )
    out = (proc.stdout or '').strip()
    if not out:
        return {'skipped': False, 'fail': 1, 'raw': proc.stderr}
    return json.loads(out.splitlines()[-1])


class TestPresetStandardAcademic(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.td = Path(self._td.name)
        self.template = PRESET_ROOT / 'assets' / 'course-report-template.docx'
        self.base_cfg = json.loads((PRESET_ROOT / 'examples' / 'sample-report.json').read_text(encoding='utf-8'))
        self.img = self.td / 'fig_dirty.png'
        self.img.write_bytes(make_dirty_png())

    def tearDown(self):
        self._td.cleanup()

    def _build(self, cfg: dict, name: str) -> tuple[Path, dict]:
        out = self.td / name
        builder = build_report.CourseReportBuilder(self.template, cfg, self.td)
        stats = builder.build(out)
        return out, stats

    def test_full_5sec_inline_captions_en_abs_long_cover_no_pillow_png_and_word_com(self):
        cfg = copy.deepcopy(self.base_cfg)
        # FB-004: 3 名成员 12 位学号小组封面
        cfg['cover']['name'] = '示例甲、示例乙、示例丙'
        cfg['cover']['student_id'] = '202300000001、202300000002、202300000003'
        # FB-006: 英文摘要含斜体与上下标；正文含负例边界 + 算术表达式；题注含 H~2~O 与 2^{n+1}
        cfg['abstract_en'] += ' The baseline evaluates *O*(*n*^2^) over H~2~O synthetic traces with 2^{n+1} buckets.'
        cfg['chapters'][1]['sections'][0]['blocks'].insert(1, {
            'type': 'p',
            'text': '系统总体拓扑见[@fig:fig_topo]。性能区间5.64~5.84GB，模块F01~F20；公式 a * b + c * d，异或 x ^ y ^ z，幂次 x**2 + y**2。',
        })
        cfg['chapters'][1]['sections'][0]['blocks'].insert(2, {
            'type': 'figure',
            'id': 'fig_topo',
            'path': str(self.img),
            'caption': '含H~2~O下标与2^{n+1}上标的系统拓扑图',
            'width_cm': 10.0,
        })
        # FB-007: 短 align 数组（仅传 1 项给 3 列表）
        cfg['chapters'][2]['sections'][0]['blocks'][1]['align'] = ['left']

        out, _ = self._build(cfg, 'full_5sec.docx')

        # 校验 PNG 在不依赖 Pillow 情况下已被无损剥离绘图软件块，且题注/英文摘要上下标真实生成
        with zipfile.ZipFile(out) as z:
            pngs = [n for n in z.namelist() if n.startswith('word/media/report_img_') and n.endswith('.png')]
            self.assertEqual(len(pngs), 1)
            self.assertEqual(scan_png_tool_chunks(z.read(pngs[0])), [])
            doc_root = ET.fromstring(z.read('word/document.xml'))
            cap_texts = [
                ''.join(t.text or '' for t in p.iter(W + 't'))
                for p in doc_root.iter(W + 'p')
                if 'SEQ 图' in ''.join(it.text or '' for it in p.iter(W + 'instrText'))
            ]
            self.assertTrue(any('含H2O下标与2n+1上标的系统拓扑图' in ct for ct in cap_texts), cap_texts)
            full_txt = ''.join(t.text or '' for t in doc_root.iter(W + 't'))
            self.assertIn('5.64~5.84GB，模块F01~F20；公式 a * b + c * d，异或 x ^ y ^ z，幂次 x**2 + y**2', full_txt)
            self.assertNotIn('H~2~O', full_txt)
            self.assertNotIn('2^{n+1}', full_txt)

        com = run_word_com(out, mode='standard', expect_sections=0)
        if not com.get('skipped'):
            self.assertEqual(com['fail'], 0, com)
            self.assertEqual(com['warn'], 0, com)
            self.assertEqual(com['field_errors'], 0, com)
            self.assertEqual(com['blank_pages'], [], com)

        rep = check_report.check(str(out), mode='auto')
        self.assertEqual(rep.counts()['FAIL'], 0, rep.rows)
        self.assertEqual(rep.counts()['WARN'], 0, [row for row in rep.rows if row[0] != 'PASS'])

    def test_fb008_toc_sync_when_include_references_false_but_body_has_citations(self):
        cfg = copy.deepcopy(self.base_cfg)
        cfg['include_toc'] = True
        cfg['include_references'] = False  # 正文里实际仍有 [@cite:...]
        out, stats = self._build(cfg, 'fb008_toc_sync.docx')
        self.assertEqual(stats['sections'], 5)
        rep = check_report.check(str(out), mode='auto')
        toc_row = next(row for row in rep.rows if row[2] == '目录条目数与正文标题数一致')
        self.assertEqual(toc_row[0], 'PASS', toc_row)
        self.assertEqual(rep.counts()['FAIL'], 0, [row for row in rep.rows if row[0] == 'FAIL'])

    def test_2_3_4_section_and_no_en_abstract_combinations(self):
        # 1. 4 节无摘要（FB-010 曾误报节数 WARN）
        cfg4 = copy.deepcopy(self.base_cfg)
        cfg4['include_abstract'] = False
        cfg4['include_toc'] = True
        cfg4['include_references'] = True
        cfg4['chapters'][1]['sections'][0]['blocks'].insert(1, {
            'type': 'figure', 'id': 'f4', 'path': str(self.img), 'caption': '系统框图', 'width_cm': 9.0,
        })
        out4, stats4 = self._build(cfg4, 'sec4_no_abs.docx')
        self.assertEqual(stats4['sections'], 4)
        com4 = run_word_com(out4, mode='standard', expect_sections=0)
        if not com4.get('skipped'):
            self.assertEqual(com4['fail'], 0, com4)
            self.assertEqual(com4['warn'], 0, com4)
        rep4 = check_report.check(str(out4), mode='auto')
        self.assertEqual(rep4.counts()['FAIL'], 0, [row for row in rep4.rows if row[0] == 'FAIL'])
        self.assertEqual(rep4.counts()['WARN'], 0, [row for row in rep4.rows if row[0] == 'WARN'])

        # 2. 无英文摘要 5 节
        cfg_no_en = copy.deepcopy(self.base_cfg)
        cfg_no_en['abstract_en'] = ''
        cfg_no_en['keywords_en'] = []
        out_no_en, _ = self._build(cfg_no_en, 'sec5_no_en.docx')
        com_ne = run_word_com(out_no_en, mode='standard', expect_sections=0)
        if not com_ne.get('skipped'):
            self.assertEqual(com_ne['fail'], 0, com_ne)
            self.assertEqual(com_ne['blank_pages'], [], com_ne)
        rep_ne = check_report.check(str(out_no_en), mode='auto')
        self.assertEqual(rep_ne.counts()['FAIL'], 0)

        # 3. 2 节 light 模式（移除正文引文以保持纯 2 节）
        cfg2 = {
            'mode': 'light',
            'course': '数据库系统课程报告',
            'cover': self.base_cfg['cover'],
            'chapters': [{
                'id': 'ch1', 'title': '实验总结',
                'blocks': [
                    {'type': 'p', 'text': '本分报告记录查询优化模块的实现过程与验证结果，核心指标列于[@tbl:t1]。'},
                    {'type': 'table', 'id': 't1', 'caption': '测试指标', 'header': ['项', '值'], 'rows': [['延迟', '114ms']]},
                ],
            }],
        }
        out2, stats2 = self._build(cfg2, 'sec2_light.docx')
        self.assertEqual(stats2['sections'], 2)
        com2 = run_word_com(out2, mode='standard', expect_sections=0)
        if not com2.get('skipped'):
            self.assertEqual(com2['fail'], 0, com2)
            self.assertEqual(com2['blank_pages'], [], com2)
        rep2 = check_report.check(str(out2), mode='auto')
        self.assertEqual(rep2.counts()['FAIL'], 0, [row for row in rep2.rows if row[0] == 'FAIL'])

        # 4. 3 节（封面 + 中文摘要 + 正文）
        cfg3 = copy.deepcopy(cfg2)
        cfg3['include_abstract'] = True
        cfg3['abstract_zh'] = self.base_cfg['abstract_zh']
        cfg3['keywords_zh'] = self.base_cfg['keywords_zh']
        out3, stats3 = self._build(cfg3, 'sec3_zh_abs.docx')
        self.assertEqual(stats3['sections'], 3)
        rep3 = check_report.check(str(out3), mode='auto')
        self.assertEqual(rep3.counts()['FAIL'], 0, [row for row in rep3.rows if row[0] == 'FAIL'])

    def test_fb010_check_report_catches_backticks_vague_table_compound_pangu_and_small_telegraph(self):
        cfg = {
            'mode': 'light',
            'course': '数据库系统课程报告',
            'cover': self.base_cfg['cover'],
            'chapters': [{
                'id': 'ch1', 'title': '反例检测',
                'blocks': [
                    {
                        'type': 'p',
                        'text': '在 TPC-H 与 PL/0 场景下使用 Python 3.12 和 PostgreSQL 16 调用 `run_query()` 处理 120 组数据，耗时约 38.4% 提升，详细数据见如上表，计算满足x**2 + y**2。',
                    },
                    {
                        'type': 'p',
                        'text': '系统包含四个模块。第一是监控器。第二是生成器。第三是评估器。第四是调度器。监控器收集日志。生成器提出候选。评估器计算代价。调度器执行变更。',
                    },
                    {
                        'type': 'table', 'id': 't1', 'caption': '反例表',
                        'header': ['项', '值'], 'rows': [['A', '1']],
                    },
                ],
            }],
        }
        out, _ = self._build(cfg, 'fb010_neg.docx')
        rep = check_report.check(str(out), mode='auto')
        by = {name: (lvl, det) for lvl, _, name, det in rep.rows}
        self.assertEqual(by['正文不含写作提示/工程标签或 Markdown 残留'][0], 'WARN', by)
        self.assertEqual(by['无“如上图/如下图/如上表/如下表”模糊引用（批注 16）'][0], 'WARN', by)
        self.assertEqual(by['句长节奏自然（防过度拆句电报腔）'][0], 'WARN', by)
        self.assertEqual(by['中文正文间距自然（无机械盘古之白）'][0], 'WARN', by)

    def test_missing_logo_raises_and_prepare_report_passes(self):
        cfg = copy.deepcopy(self.base_cfg)
        cfg['cover']['logo_path'] = str(self.td / 'nonexistent_logo.png')
        with self.assertRaises(FileNotFoundError):
            self._build(cfg, 'bad_logo.docx')

        prep_out = self.td / 'prepared.docx'
        prepare_report.prepare(
            str(self.template), str(prep_out),
            course='数据库系统课程报告', title='基于关系数据库的查询优化',
            date='2026年12月', name='示例作者', student_id='202300000001',
            college='计算机学院', major='软件工程', grade='2023级',
            verbose=False,
        )
        rep = check_report.check(str(prep_out), mode='auto')
        self.assertEqual(rep.counts()['FAIL'], 0, [row for row in rep.rows if row[0] == 'FAIL'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
