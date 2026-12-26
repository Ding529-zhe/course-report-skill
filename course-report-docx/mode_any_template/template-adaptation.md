# 路径 B：任意老师模板适配与原位回填指南

本指南用于**路径 B（给定任意老师模板、任务书、评分细则 + 项目真实素材）**。核心原则：完全服从老师给定模板的栏目结构与版式，绝不强行套用 5 节课程报告固定架构。

---

## 一、解析五类常见老师模板

拿到老师提供的材料后，先提取**栏目清单 + 硬性约束（字数/页数/图表/摘要/文献/命名）**：

| 老师给的模板形态 | 读取方式 | 必须提取的要素 |
| --- | --- | --- |
| **1. Word 表格型模板（`.docx`）**（实验目的/环境/步骤/结论合并大表） | 调用 `mode_any_template/docx_primitives.py` 的 `inspect_template(doc)`，同步查看灰色/红色提示文字 | 表格索引、行列合并结构、标签单元格名称、必填元数据、灰色写作提示（终稿须删）、原版边框与列宽 |
| **2. Word 章节型模板（`.docx`）**（带自定封面、目录、正文章节） | 检查分节、标题样式是否带 `numPr`、红字说明与 `word/comments.xml` 批注 | 封面占位符、摘要字数与关键词格式、章/节编号规则、参考文献硬规 |
| **3. PDF / 图片 / 截图要求**（任务书、实验指导书、评分细则） | 文档用 `mineru` 或文本抽取；照片/截图直接视觉读取 | 任务清单、得分权重、必测用例或对比基线、提交命名规范 |
| **4. Markdown / LaTeX 骨架（`.md`/`.tex`）** | 直接读取源文件 | 保留原有宏包、标题层级、`\label`/`\ref`/`\cite` 锚点与编译链路 |
| **5. 仅给题目与口头要求** | 一次确认 4 个要素 | ① 报告类型与篇幅；② 章节骨架；③ 输出格式；④ 真实素材路径 |

---

## 二、读者画像与真实素材盘点

1. **读者画像校准**：
   - **授课教师 / 助教**：跳过教材级词条科普，重点写架构边界、设计取舍、边界条件、真实运行过程与排障定位；
   - **跨方向评审 / 答辩老师**：专有缩写首次出现用一句平实短句交代，突出问题背景、方案对比与量化结果；
   - **工程同行**：直奔目标、接口契约、复现命令、日志证据与已知局限。
2. **一手真实素材盘点**：
   - 直接读取源码、运行日志、数据表、截图与文献清单，禁止凭记忆编造函数名、报错号或指标；
   - 缺失截图/压测数据/硬件信息处插入 `[待补：具体内容]`，草稿态下 `audit_engine.py` 仅报 `WARN`，补齐后以 `--final` 强制 0 `FAIL`。

---

## 三、使用 `docx_primitives.py` 原位落盘（严禁手写死编号）

始终**先复制老师原模板再填充**，绝不直接覆盖原模板。

### 3.1 章节型 Word 模板

```python
from docx import Document
from mode_any_template.docx_primitives import ReportDocxBuilder, refresh_fields_word_com

doc = Document('teacher_template_copy.docx')
# 单章/实验报告选 flat（图1/表1/代码1）；分章报告选 chapter（自动检测或注入 Heading 1 自动编号，输出 图2-1/表2-1）
b = ReportDocxBuilder(doc, numbering_mode='chapter')  # 或 numbering_mode='flat'
b.add_heading('绪论', level=1, ref_id='sec_intro')
b.add_body('架构见[@fig:arch]，指标列于[@tbl:perf]，详见[@sec:sec_intro]。')
b.add_figure('arch.png', '系统整体拓扑', ref_id='arch', width_cm=12.5)
b.add_table('性能对比', ['方案', '延迟(ms)'], [['基线', '186.5'], ['本文', '114.9']], ref_id='perf')
b.finalize(strict=True, author='真实姓名')
doc.save('out.docx')
res = refresh_fields_word_com('out.docx', mode='generic')  # Windows 本机 Word 刷域并核验 field_errors==0
```

- **行内语法（共享 `core/inline_parser.py`）**：`[@fig:id]`、`[@tbl:id]`、`[@code:id]`、`[@alg:id]`、`[@eq:id]`、`[@sec:id]`、`[@cite:id]`、`[@citesubj:id]`、`**粗体**`、`*斜体*`、`^{上标}`、`_{下标}`、`^短上标^`、`~短下标~`，字面转义 `\~` / `\^` / `\*`（自动免疫 `5.64~5.84GB`、`F01~F20`、`a * b + c * d`、`x ^ y ^ z`、`x**2 + y**2`）。
- **`[@sec:id]` 自适应机制**：目标标题带 Word 自动编号（`numPr`）时自动用 `REF \w \h`；普通无编号标题仅给编号前缀（或标题文本）挂书签并用 `REF \h`，彻底杜绝 Word 刷出 `0`。

### 3.2 复杂表格型 Word 模板（原位填表）

```python
from docx import Document
from mode_any_template.docx_primitives import (
    ReportDocxBuilder, inspect_template, find_cell_by_label, refresh_fields_word_com,
)

doc = Document('lab_table_template_copy.docx')
print(inspect_template(doc))  # 先看清所有表格、合并单元格与占位提示

b = ReportDocxBuilder(doc, numbering_mode='flat')
c_goal = find_cell_by_label(doc, r'实验目的', offset=(0, 1))
b.fill_cell(c_goal, '掌握词法分析器状态转换表构造方法，验证异常字符报错恢复机制。')

c_proc = find_cell_by_label(doc, r'实验过程与结果', offset=(1, 0))  # 标签在上方、内容格在下方
b.fill_cell(c_proc, [
    '词法扫描主循环见[@code:scan]，实测运行输出见[@fig:run]。',
    {'type': 'code', 'caption': '主扫描函数', 'code': 'int getsym(void) { ... }', 'ref_id': 'scan'},
    {'type': 'figure', 'path': 'run.png', 'caption': '编译与运行输出', 'ref_id': 'run'},
])
b.finalize(strict=True, author='真实姓名')
doc.save('lab_out.docx')
refresh_fields_word_com('lab_out.docx', mode='generic')
```

- `fill_cell()` 完整保留目标单元格原有 `<w:tcPr>`（边框、底纹、列宽、横纵合并），并在嵌套表格后自动补齐 OOXML 必需尾段。

---

## 四、交付前必跑门禁

```bash
# 1. 无损清除残留文档属性水印与 PNG 绘图软件文本块
python core/audit_engine.py clean-meta "<生成稿.docx>" -o "<终稿.docx>" --author "<真实姓名>"

# 2. Windows 本机 Word COM 刷域并核验 0 域报错（含英文 Error!）
powershell -ExecutionPolicy Bypass -File core/word_com_check.ps1 -Path "<终稿.docx>" -Mode generic -UpdateFields

# 3. 终稿全项体检（0 FAIL，逐条复核 WARN）
python core/audit_engine.py audit "<终稿.docx>" --profile word --final
```
