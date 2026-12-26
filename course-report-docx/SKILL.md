---
name: course-report-docx
description: >-
  高校课程报告、实验报告、课程设计报告与毕业论文的统一写作、排版与去 AI 味工作台（v2.0）。
  覆盖三类高频场景：(A) 已有稿件（.docx/.md/.txt/.tex）反水印与去 AI 味精修；
  (B) 给定任意老师模板（表格型/章节型 .docx、PDF 任务书、.md/.tex 骨架或评分要求）结合真实项目素材的内容生成、原位填表与原生 SEQ/REF 域落盘；
  (C) 老师未给特定模板时调用内置标准学术 2/3/4/5 节 .docx 模板（多级自动编号标题、STYLEREF+SEQ 题注、Ctrl+Click 交叉引用、原生尾注与 81+ 项专项校验）。
  不用于山大《编译原理》固定实验模板（用 compiler-lab-report）、通用散文/评论轻润色（用 humanizer-zh）、自媒体深度改写（用 libai-skill）、PPT 清洗（用 ppt-humanizer）或纯存量 .docx 修订批注（用 word-docx）。
agent_created: true
metadata:
  version: "2.0.0"
  updated: "2026-12-24"
---

# 高校报告与论文统一工作台（v2.0）

采用**「薄路由 + 纯标准库共享内核 + 三条隔离路径」**分层架构：按场景只加载当前路径的文档与脚本，避免冗余上下文开销与规则漂移。

---

## 三条不可违背铁律

1. **语义与事实保真优先于“去痕迹”**：绝不为显具体而编造实验指标、耗时、运行日志、代码片段或文献；不篡改“可能/约/尚未验证/仅适用于”等限定词；缺失素材一律标 `[待补：具体内容]`，终稿前由作者补齐。
2. **模板边界严格服从**：老师给了任意模板或任务书时，栏目结构、编号、字数与文献硬规一律服从老师要求，绝不强套 5 节课程报告结构；仅当未提供模板或明确选用标准课程报告模板时进入预设路径。
3. **双向纠偏守住工科/学术语域**：既清除工程水印与原生 AI 腔（高密对称括注、报幕过渡、机械短标签排比、英文摘要夸张词），也严防过度拆句导致的“电报碎句腔”与失真口语。

---

## 三路径分流决策树（按需懒加载）

根据用户诉求匹配唯一路径，**只读取本路径列出的参考文件**：

| 路径 | 触发场景 | 必读指南（懒加载） | 核心脚本 / 依赖 |
| --- | --- | --- | --- |
| **路径 A：已有稿件精修**（`mode_polish`） | 已有 `.docx`/`.md`/`.txt`/`.tex` 或文本草稿，要求降 AI 味、润色、查排版或清元数据水印 | 1. [mode_polish/guide.md](./mode_polish/guide.md)<br>2. [core/writing-rules.md](./core/writing-rules.md) | `core/audit_engine.py`（纯标准库） |
| **路径 B：任意老师模板**（`mode_any_template`） | 老师给了表格型/章节型 `.docx`、PDF 任务书、`.md`/`.tex` 骨架或口头评分要求 + 项目素材 | 1. [mode_any_template/template-adaptation.md](./mode_any_template/template-adaptation.md)<br>2. [core/writing-rules.md](./core/writing-rules.md) | `mode_any_template/docx_primitives.py`（按需 `python-docx`）+ `core/audit_engine.py` + `core/word_com_check.ps1` |
| **路径 C：标准学术预设**（`presets/standard-academic-docx`） | 老师未给特定模板，或要求按内置高校《课程报告》标准模板产出 2/3/4/5 节正式 `.docx` | 1. [presets/standard-academic-docx/writing-skeleton.md](./presets/standard-academic-docx/writing-skeleton.md)<br>2. [presets/standard-academic-docx/format-spec.md](./presets/standard-academic-docx/format-spec.md)<br>3. [core/writing-rules.md](./core/writing-rules.md) | `presets/standard-academic-docx/scripts/build_report.py`（首选 JSON 原生构建，纯标准库）或 `prepare_report.py` + `check_report.py` + `core/word_com_check.ps1` |

---

## 共享内核速查（`core/`，纯 Python 3 标准库零依赖）

| 模块 | 职责 |
| --- | --- |
| `core/writing-rules.md` | 唯一真源：语义保真铁律、四层 AI 特征图谱、保留边界、建表判据与 5 组正反改写范例 |
| `core/inline_parser.py` | 唯一行内词法解析器：`[@fig/tbl/code/alg/eq/sec/cite/citesubj:...]`、`**粗体**`、`*斜体*`、`^{上标}`、`_{下标}`、`\~`/`\^`/`\*` 转义（免疫 `5.64~5.84GB`、`F01~F20`、`a * b + c * d`、`x ^ y ^ z`、`x**2 + y**2`） |
| `core/png_cleaner.py` | 纯标准库字节级剥离 PNG 绘图软件元数据（`Matplotlib`/`Graphviz`/`Mermaid` 等），保留 `pHYs` DPI 与合法文本块 |
| `core/audit_engine.py` | `audit` 通用反水印/标点/文风/原生域体检；`clean-meta` 无损清理 `docProps/{core,app,custom}.xml` 与 PNG 元数据 |
| `core/word_com_check.ps1` | Windows 本机 Word COM 刷域、渲染检查与中英文域报错（`错误!`/`错误！`/`Error!`）拦截，支持 `-Mode standard\|generic` 与 `-ExpectSections 0` 自适应 |

---

## 统一交付门禁

### 路径 A / B 交付前必跑

```bash
# 1. 若交付 .docx 且需清水印（零版式改动）
python core/audit_engine.py clean-meta "<初稿.docx>" -o "<终稿.docx>" --author "<真实姓名>"
# 2. Windows 本机 Word COM 刷域并检零报错（未装 Word 自动跳过返回 0）
powershell -ExecutionPolicy Bypass -File core/word_com_check.ps1 -Path "<终稿.docx>" -Mode generic -UpdateFields
# 3. 终稿全项体检（0 FAIL，逐条核查 WARN）
python core/audit_engine.py audit "<终稿路径>" --profile auto --final
```

### 路径 C（标准学术预设）交付前必跑

```bash
# 1. JSON 原生构建（支持 full 5 节 / light 2 节 / include_abstract|toc|references 自由组合）
python presets/standard-academic-docx/scripts/build_report.py report.json --out "<终稿.docx>"
# 2. Windows 本机 Word COM 刷新目录与全部域并核验版面（-ExpectSections 0 自动适配 2~5 节）
powershell -ExecutionPolicy Bypass -File core/word_com_check.ps1 -Path "<终稿.docx>" -Mode standard -UpdateFields
# 3. 81+ 项专项版式、反水印与轻量文风自检（0 FAIL，逐条复核 WARN）
python presets/standard-academic-docx/scripts/check_report.py "<终稿.docx>"
```

---

## 交付清单

- [ ] 所有代码、命令、运行输出、实验数据与文献均来自真实素材，无虚构数字或被篡改的限定词。
- [ ] `.docx` 图/表/代码/算法/公式均使用原生 `SEQ` 题注域与 `REF \h` 交叉引用（零手写死编号、零断链、零中英文域报错）。
- [ ] 已清理 `docProps` 生成工具/旧作者水印与 PNG 绘图软件元数据；终稿体检 **0 FAIL**，全部 `WARN` 已结合语境复核。
