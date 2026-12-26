# 更新记录

本仓库的版本号供人阅读与回滚使用。CC Switch 的更新检测基于内容哈希，与版本号无关。

## 2.0.0 — 2026-12-24

完成 `course-report-docx` 与 `report-humanizer` 的**分层融合重构**，一次性解决 `FEEDBACK.md` 全部 9 条 `OPEN` 缺陷与需求（`FB-005` ～ `FB-013`），建立统一报告与论文工作台并补齐全量自动化回归与 Word COM 真机验证。

**架构升级（[FB-013]）**

- **薄路由壳 `SKILL.md`（65 行）**：提炼 3 条不可违背铁律 + A/B/C 三路径按需懒加载分流，纯文字去 AI 味不再加载 5 节课程报告版式规范
- **纯标准库共享内核 `core/`（零第三方依赖）**：收口单一真源 `writing-rules.md`、`inline_parser.py`、`png_cleaner.py`、`audit_engine.py` 与 `word_com_check.ps1`，彻底消灭双轨漂移
- **三条隔离路径**：
  - `mode_polish/`（路径 A）：已有 `.docx`/`.md`/`.txt`/`.tex` 稿件体检、去水印与去 AI 味精修
  - `mode_any_template/`（路径 B）：任意老师模板适配、修复版 `ReportDocxBuilder` 与复杂表格型模板原位填表原语
  - `presets/standard-academic-docx/`（路径 C）：原标准学术 2/3/4/5 节模板与 81+ 项专项检查器零损失迁入，全面复用共享内核

**全量缺陷修复与功能增强（`FB-005` ～ `FB-012`）**

- **[FB-005 · P0] 修复 `chapter` 模式 `STYLEREF` 域报错与 `[@sec:]` 求值为 `0`**：
  - `mode_any_template/docx_primitives.py` 在 `chapter` 模式下自动检测或按 ECMA-376 合规顺序注入 `Heading 1/2/3` 多级自动编号（支持 `auto`/`fallback`/`strict` 三策略）并自动绑定标题样式
  - `[@sec:id]` 按目标段落是否含 `numPr` 动态决定是否加 `\w`（前向与后向引用均自适应）；无 `numPr` 时仅给编号前缀（或标题文本）挂书签并用普通 `REF \h`，Word COM 实测零报错、零 `0` 退化
- **[FB-006 · P0] 统一行内词法解析器并打通题注与英文摘要**：
  - `core/inline_parser.py` 彻底免疫 `5.64~5.84GB`、`F01~F20`、`a * b + c * d`、`a*b + c*d`、`int *p, *q`、`x ^ y ^ z` 与 `x**2 + y**2`，同时精确支持 `*c*~i~`、`H~2~O`、`10_{2}`、`2^{n+1}`、`*O*(*n*^2^)` 及 `\~`/`\^`/`\*` 转义
  - `build_report.py` 的 `build_caption_p()` 与英文摘要段落均接入统一行内解析
- **[FB-007 · P1] 表格数组越界归一化与 `CT_TcPr` 顺序合规**：
  - `build_report.py` 与 `docx_primitives.py` 均按最大列数安全归一化 `header`/`rows`/`align`/`widths_cm`
  - `docx_primitives.py` 新增 `_ordered_set_tcpr()` 严格按 `tcW < tcBorders < shd < tcMar < vAlign` 写入
- **[FB-008 · P1] 修复关闭 `include_references` 但正文含引文时目录缓存漏收「参考文献」**：
  - `build_report.py` 的 `pass1_index()` 预扫描正文引文并同步 `emit_refs` 与 `toc_entries`
- **[FB-009 · P1] 修复 `audit_engine.py` 三处边界缺陷**：
  - `DOCX_MD_LEAK_RE` 放行 `x**2 + y**2` 算术幂次；`clean-meta --author/--title` 缺 XML 节点时自动创建；`REF_HEADING_RE` 兼容 `五、参考文献`/`第6章 参考文献`/`6.1 参考文献`/`7 References`；跨表格单元格边界自动打断列表连续计数避免表单行误报
- **[FB-010 · P1] 消除 `check_report.py` 与 `audit_engine.py` 双轨漂移**：
  - `check_report.py` 直接调用 `core/audit_engine.py`，修复 4 节无摘要版式识别，补齐反引号、如上表/如下表、`TPC-H` 复合词元盘古之白、小样本单段电报腔与 WPS/KSO/custom.xml 检测
  - `build_report.py` 接入 `core/png_cleaner.py` 实现无 Pillow 纯标准库 PNG 块无损剥离，`logo_path` 缺失显式报错；`prepare_report.py` 同步清理 `app.xml`/`custom.xml`
- **[FB-011 · P2] 统一 Word COM 渲染脚本中英文域报错与节数自适应**：
  - `core/word_com_check.ps1` 同时拦截中文 `错误!`/`错误！` 与英文 `Error!`，默认 `-ExpectSections 0` 自动适配 2/3/4/5 节，支持 `-Mode standard|generic` 与 `-Json` 输出
- **[FB-012 · P1] 新增表格型 Word 模板原位填表原语**：
  - `docx_primitives.py` 新增 `inspect_template()`、`find_cell_by_label()`（自动跨合并列/行）与 `fill_cell()`（零破坏原单元格边框/底纹/合并跨度，支持单元格内写入富文本、代码块与原生 `SEQ`/`REF \h`）
- **仓库与同步流程**：新增 `tools/sync-from-antigravity.ps1` 以 Antigravity 目录作为唯一源目录同步（自动排除 `__pycache__` / `*.pyc`）

**验证**

- `tests/` 3 套自动化回归测试（17 项用例，含真实 Microsoft Word COM 刷域渲染与英文 `Error!` 反例拦截）：**17/17 PASS**
- 真实 9×4 合并单元格实验报告模板原位填表回归：`inspect_template` 识别全部 12 个独立单元格，Word COM `field_errors=0 / fig_splits=0`，`audit_engine --final` **16 PASS / 0 WARN / 0 FAIL**

## 1.5.0 — 2026-12-23

集中修复 `FEEDBACK.md` 中登记的 **4 条跨会话使用缺陷与需求（FB-001 ~ FB-004）**，新增跨会话缺陷台账工具。

**缺陷修复与功能增强**

- **[FB-001 · P0] 修复 `build_report.py` 成对半角范围波浪号 `~` 误触发下标**：
  - 收窄 `INLINE_TOKEN_RE` 简写下标规则（限定无空白/无汉字短变量且前置 `(?<![0-9.])`，彻底避免 `F01~F20`、`5.64~5.84GB`、`0.1~0.2元` 被吞为下标），新增显式无歧义上下标 `^{...}` / `_{...}` 与字面转义 `\~` / `\^`
  - `check_report.py` 新增「无疑似误触发的异常长/中文下标」检查项（第 81 项，`WARN` 提示长度 >12、含中文标点或连续 ≥3 汉字的 `subscript` run）
- **[FB-002 · P1] 新增轻量课程报告 / 个人分报告模式与空英文摘要自动跳过**：
  - `build_section2_abstract()` 当 `abstract_en` 与 `keywords_en` 均为空时自动跳过英文摘要页，不再输出空白 `ABSTRACT`/`Keywords:` 页
  - `build_report.py` 新增 `"mode": "light"`（2 节：封面 + 正文从第 1 页起，继承正文页眉与 2.5cm/3.0cm 页边距）及细粒度开关 `include_abstract`、`include_toc`、`include_references`，支持 2/3/4/5 节自由组合
- **[FB-003 · P1] 修复 `check_report.py` 对非 5 节精简版误把封面题目当正文段检查**：
  - 新增 `classify_sections()` 按节内实际内容识别封面/摘要/目录/正文/末节，正文采样始终排除封面节 `sec_ps[0]`
  - 页边距、页码、目录与尾注检查改为绑定实际识别节，并新增 `--mode auto|full|light` 参数（默认 `auto` 自动适配 2/3/4/5 节版式）
- **[FB-004 · P2] 多人小组封面长学号防折行与列宽居中自适应**：
  - `cover` 新增可选配置 `student_id_pt` 与 `table_value_col_cm`（按宽度差自动左移 `tblpX` 保持水平居中），未显式指定时对超长多人学号自动阶梯降字号并适度扩宽值列，单行排下、不挂行尾标点且不撑高封面信息表
- **仓库工程化**：新增跨会话反馈台账 `FEEDBACK.md` 与脱敏登记/归档脚本 `tools/log-feedback.py`

**验证**

- 标准 5 节样例：Word COM 11/11 PASS，XML 自检 81 项 0 FAIL
- 成对 `~` 与上下标正反例：`F01~F20` / `5.64~5.84GB` / `0.1~0.2元` / `\~` 原样保留，`*c*~i~` / `H~2~O` / `a~i,j~` / `10_{2}` / `2^{n+1}` 精确渲染，人工注入长中文下标精准触发 `WARN`
- 无英文摘要模式：9 页 0 空白页，Word COM 11/11 PASS，XML 0 FAIL
- 2 节 `light` 与 3 节中文摘要模式：封面恰好 1 页无页码、正文从第 1 页起，XML 自检 `auto` 自动识别精简版 0 FAIL，封面题目零误伤
- 3 名成员 12 位学号小组封面（自动适配与显式 `student_id_pt=11 / table_value_col_cm=8.8`）：信息表底高保持 `573.8 pt` 未撑高，Word COM 11/11 PASS

## 1.4.0 — 2026-12-20

升级**去 AI 味写作约束**与**轻量文风体检**（仅 `WARN` 提示人工复核，不设 `FAIL`），补齐括注密度、语义保真、中文标点混用、电报碎句与英文摘要专项自查。

**检查器升级（75 项 → 80 项）**

- `scripts/check_report.py`：
  - 收紧中文正文盘古之白检测：改为仅扫描中文摘要与正文散文段落（排除英文摘要、参考文献、代码框、标题与单字母数学变量），阈值由 `75%` 收紧至 `≥20%`（样本 ≥15）或累计 `≥12` 处即 `WARN`
  - 新增第 14 组「文风与表达自查」（5 项，全部为 `PASS`/`WARN` 提示，绝不触发 `FAIL`）：
    - 句长节奏检测（全文 ≤18 字短句 ≥45% 或单段 ≥8 句且短句占比 ≥75%，防过度拆句形成“电报碎句腔”）
    - 段落括注密度与括号套括号检测（单段 ≥3 组解释性括注且平均间隔 <65 字，或出现中文套娃括号）
    - 中文正文标点规范（检出英文三点 `...`、单根破折号 `—` 及半角括号包裹中文）
    - 中文 AI 高频套话扎堆抽样（命中 ≥2 种或 ≥3 处才提醒，避免词语黑名单误杀）
    - 英文摘要（ABSTRACT）AI 重灾词抽样（检出 *delve*、*underscore*、*pivotal*、*tapestry* 等高频英文 AI 词时提示与中文摘要平实对照）

**写作指南与示例更新**

- `references/writing-guide.md`：重构末节「反 AI 味与实操一致性自查」，确立“语义保真优先于去痕迹”前置铁律，补齐括注密度与复述尾巴治理、保留边界与建表边界、英文摘要专项检查及图只画拓扑规范
- `SKILL.md`：第 3 步与第 5 步同步联动新版写作指南与 14 组（80 项）自检项，版本升至 `1.4.0`
- `examples/sample-report.json`：统一第 3 章正文与摘要/第 1 章的中英数字间距风格

**验证**

- 正例（`examples/sample-report.json`）：80 项自检 0 FAIL，全部元数据与文风项 PASS
- 反例（注入盘古空格、单段 21 句电报腔、高密/套娃括注、标点混用、中文套话扎堆与英文摘要 AI 词）：6 类目标检测项全部精准触发 `WARN` 且 0 FAIL
- 边界用例（单字母数学变量、单个零星套话、常规缩写/单位括号、规范双破折号 `——` 与省略号 `……`、函数嵌套调用 `foo(bar(x))`）：0 误报

## 1.3.0 — 2026-12-01

新增**原生 OOXML 报告构建器**（支持 Word 原生多级标题、题注域、`Ctrl+Click` 交叉引用与尾注参考文献），完成封面脱敏、规范全面校准与 `Word COM` 域刷新升级。

**新增原生构建器与示例**

- 新增 `scripts/build_report.py`（纯 Python 3 标准库，可选 Pillow 剥离图片软件元数据）与 `examples/sample-report.json`：
  - 封面原位替换全部 7 处占位符，保留 5×2 浮动信息表与内嵌方正大黑简体，可选替换校徽
  - 标题直接挂接模板内置 `heading 1/2/3`（`numId=1` 多级自动编号）并给被引用标题附加独立 `_Ref` 书签（与 `_Toc` 分离，防止更新目录冲坏交叉引用）
  - 正文分条列表通过 `<w:startOverride val="1"/>` 实现每块独立重启（`1.` → `（1）` → `（a）`）
  - 图/表/公式/算法题注使用原生 `STYLEREF 1 \s` + 不换行连字符 + `SEQ` 域与隐藏 `_Ref` 书签；图/表/算法统一宋体五号（10.5 pt）加粗居中
  - 正文行内 `[@fig:]/[@tbl:]/[@alg:]/[@eq:]/[@sec:]` 编译为 `{ REF _Ref... \h \* MERGEFORMAT }`（`sec` 用 `\w \h`），支持 `Ctrl+Click` 跳转与 `F9` 重算
  - 正文 `[@cite:]`/`[@citesubj:]` 编译为原生 `word/endnotes.xml` 尾注（节末尾 `sectEnd`、阿拉伯数字 `decimal`、清除分隔横线、五号宋体悬挂 2 字符），重复引用自动使用 `{ NOTEREF _Ref... \h }`，3 篇以上连续编号自动通过 `<w:vanish/>` 合并为 `[1-3]`
  - 三线式算法框采用 2×1 表格（1.5 磅上下与行间线、五号 10.5 pt、标题行 `keepNext` 防跨页拆分）+ 每框重启 `1:` 自动行号
  - 引用括号/尾注编号/不换行连字符统一去 `hint="eastAsia"`，`NOTEREF` 补齐 `\* MERGEFORMAT` 且显式锁定上标/基线，确保 Word 与 WPS 下反复刷域不漂移、无连字符微距
  - 自动固化 `toc 1/2/3` 样式的 1.5 倍行距与小四 12 pt（避免 Word 执行“更新整个目录”后行距/字号回退），并在 `settings.xml` 写入 `<w:updateFields w:val="true"/>`

**模板脱敏与预处理升级**

- `assets/course-report-template.docx`：封面 5×2 浮动信息表中的 5 项个人信息原位替换为 `{{NAME}}`/`{{STUDENT_ID}}`/`{{COLLEGE}}`/`{{MAJOR}}`/`{{GRADE}}` 占位符，并清理 `docProps/core.xml` 历史作者；完整保留浮动表几何、底边线与 22 个撑版空段
- `scripts/prepare_report.py`：新增 `--name`/`--student-id`/`--college`/`--major`/`--grade` 参数；修正 `unify_captions` 强制覆盖 `caption` 样式的黑体 10 pt 为宋体 10.5 pt 加粗（含域内全部 run）；补齐二级/三级标题段距并固化 `toc 1/2/3` 样式；写入 `updateFields=true` 并修复 `--keepsamples` 误删批注关系的缺陷

**检查器与渲染脚本升级（61 项 → 75 项）**

- `scripts/check_report.py`：
  - 按 `fldChar` 嵌套栈拼接完整域指令（兼容 Word 保存时拆分中英文 `instrText` 跑道及跨段 `TOC` 域）
  - 表格边框检查支持回退继承 `styles.xml` 中 `Table Grid` 样式（兼容 Word 省略冗余直设边框），并区分普通数据表与三线算法框
  - 新增「摘要与关键词」「参考文献与交叉引用」专项核对（摘要 300–500 字、书签完整性、`\h` 开关、`sectEnd`/`decimal`/去横线、≥10 篇且英文 ≥50%、禁写“如上图/如下图”），独立隔离摘要节与正文节抽样
  - 修正 `numbering.xml` 的 `pPr/ind` 读取路径，补齐全部 7 处封面表内占位符与题注宋体/文本框扫描，补齐一二三级标题 1.5 倍行距校验
- `scripts/render_check.ps1`：新增 `-UpdateFields` 参数，调用 Word COM 刷新目录与全部故事流域并保存，修正输出错别字

**规范文档全面校准**

- `references/format-spec.md` 与 `references/writing-guide.md`：根据原模板 XML 与 23 条批注同步修正二级/三级标题行距（1.5 倍）、`caption` 与 `endnote text` 样式实值、`numbering.xml` 缩进覆盖关系、`numId=3` 算法行号用途、摘要/参考文献硬性指标与封面 7 占位符说明

**验证**

- 路径 A1（`build_report.py` → `render_check.ps1 -UpdateFields` → `check_report.py`）：Word COM 渲染 11/11 PASS（0 WARN 0 FAIL），XML 自检 75/75 PASS（0 WARN 0 FAIL）
- 路径 A2（`prepare_report.py` → `render_check.ps1 -UpdateFields` → `check_report.py`）：Word COM 渲染 0 FAIL，XML 自检 68 PASS / 6 WARN（示例内容提醒）/ 0 FAIL

## 1.2.0 — 2026-11-26

补齐交付前的**元数据与工具残留（反 AI 水印）**自检与写作约束。

**检查器（56 项 → 61 项）**

- 新增「元数据与工具残留」检查组（5 项，纯 Python 标准库）：
  - 文档属性 `docProps/core.xml` 不含生成工具/模板水印声明（FAIL）
  - 嵌入 PNG 不含 `Matplotlib` / `Graphviz` / `Mermaid` 等脚本绘图软件元数据（WARN）
  - 正文不含零宽/隐形 Unicode 水印字符（`U+200B`/`U+200C`/`U+200D`/`U+FEFF`/`U+202F`/`U+2060`，FAIL）
  - 正文不含 `【写作提示】`/`【待补】`/`[FIX-n]`/`[EXT-n]`/`TODO` 或未渲染 Markdown 语法（FAIL/WARN）
  - 中英文/数字间距统计检测，拦截高比例机械盘古之白（WARN）

**写作指南**

- `references/writing-guide.md` 新增「反 AI 味与实操一致性自查」一节：涵盖元数据与图片清理、杜绝原生 AI 腔与过度拆句碎句腔、强化设计思路/程序结构/运行过程与文码一致性核对。

## 1.1.0 — 2026-10-18

修的是**"规范、模板、检查器"三方没对齐**的问题：自检报 PASS，排版却不符规范。

**根因**

- `check_report.py` 写死 `HEADING_STYLES = {'2': '标题1', '3': '标题2', '4': '标题3'}`。styleId 由 Word 按模板与界面语言分配，扫描 606 个本机 .docx 后发现 8 种形态（`2/3/4`、`1/2/3`、`Heading1/2/3`、`000002`、`00000b`、`6qc6ic`、`000004`…），写死等于只对一份文档有效。
- 断言读的是 `styles.xml` 的**定义值**，而模板的样式定义与实际排版大面积不符：标题 1 定义 12 pt 实际 16 pt、标题 2 定义 16 pt 实际 14 pt、题注定义 10 pt 实际 10.5 pt。
- 取字号时只读 run 的 `rPr`，漏了段落 `pPr/rPr`。「参考文献」标题的 18 pt 写在段落级，被误算成样式里的 12 pt，却仍判 PASS。

**检查器（37 项 → 56 项）**

- 标题：新增 `sz` / `rFonts` / `jc` / `pageBreakBefore` / `ind` 五项断言，并区分"样式契约"（内置名存在、`outlineLvl` 0/1/2、挂 `numPr`、加粗）与"实际排版"两层
- 多级列表（新增组）：`numId` 有效性、`lvlText` 为 `第%1章`/`%1.%2`/`%1.%2.%3`、编号 `rFonts` 带 `hint=eastAsia`、编号层不得设 `w:ind`
- 目录（新增组）：条目字号 12 pt、一级带编号条目 1050 左制表位 + 8302 右点线、**无编号一级条目只有 8302**、二三级制表位与缩进 0/420/840、行距 1.5 倍、条目数与标题数一致
- 改为按 `outlineLvl` 判层级、按 `w:name` 内置名找样式，彻底不依赖 styleId
- 新增 `run_fonts()`，`run_sizes()` 补上段落 `pPr/rPr` 回退

**构建脚本**

- 新增前置校验 `assert_heading_contract()`：源文件标题样式与断言基准不一致时直接终止并说明原因，不再拿错标准去判文档；`--force` 可跳过
- 新增 `fix_heading_indent()`：给缺缩进/缩进不对的标题补规范悬挂缩进（模板里"数学方面"就漏了这项）
- 题注识别改为按 `caption` 内置名解析，不再写死 `styleId='5'`

**规范文档修正 4 处**

- 6.2：补"无编号一级目录条目（参考文献）不带 1050 左制表位"这一例外
- 7.1：澄清 643 缇在段落 `pPr/ind` 上、`numbering.xml` 各级 `w:ind` 为空；"绪 论"中间是字面空格不是制表符
- 17.1：原表把编号层缩进写成 420/840/839，实测各级 `w:ind` 全为空，更正为"编号层不设缩进，缩进由段落控制"
- 三：补"末节 `sectPr` 挂在一个空的标题 1 段落里"，说明它同时导致标题数 21 vs 目录 20 的假阳性
- 二十：新增第 12–15 条不一致点，并在开头写明"判格式一律取有效值，不要读样式定义"

**验证**

- 生成物：`check_report.py` 56 项 PASS 54 / WARN 2 / FAIL 0；`render_check.ps1` PASS 9 / WARN 1 / FAIL 0
- 反例：把 heading styleId 改成 `Heading1/2/3` 后，标题、多级列表、目录三组仍全部正确识别
- 反例：改名、缺样式、`outlineLvl` 错位三种情况，前置校验全部拦截

## 2026-11-04 — 仓库维护（不涉及技能内容，不升版本）

- 新增 `AGENTS.md`：改动流程、发布要求、布局约束三条规则
- `tools/sync-from-workbuddy.ps1`：注释中的 `skills/<skill>` 更正为根目录 `<skill>/`，修正上一次调整布局后遗留的过时说明
- 技能目录 `course-report-docx/` 逐字节未变，版本仍为 1.0.0，不打 tag

## 1.0.0 — 2026-10-18

首个公开版本。

**技能内容**

- 完整格式规范 `references/format-spec.md`（20 节），含页面与分节、字体总表、封面、摘要、目录、标题、正文、插图、表格、公式、算法、定义定理、参考文献、页眉页脚、样式清单、多级编号、模板原文要求、已知不一致点、题注统一约定
- 章节骨架与写作要求 `references/writing-guide.md`
- 主模板 `assets/course-report-template.docx`：5 个分节、页眉页脚、题注域、多级编号、内嵌方正大黑简体

**封面**

- 改用 5 行 × 2 列浮动表格排版，按页锚定（`tblpX=3310` / `tblpY=8834`），换字体不再错位
- 填写区横线来自单元格底边线（`tcBorders/bottom`，0.5 磅），不是文字下划线
- 仅保留两个占位符：`{{REPORT_TITLE}}`、`{{DATE}}`
- 修正原封面的页脚引用与 `pgNumType`，避免封面印出页码
- 删除原表格末尾的空行

**脚本**

- `prepare_report.py`：删红色说明文字、清批注锚点与部件、删修订、替换页眉与封面占位符、统一题注、补小四字号；支持 `--course` / `--title` / `--date`
- `check_report.py`：37 项 XML 级检查，新增「结构完整性」组，拦截会让 Word 报"文件可能已经损坏"的硬伤
- `render_check.ps1`：11 项渲染级检查，可导出 PDF

**已修复的三个导致 Word 打不开的问题**

- 删批注部件后正文残留 66 个 `commentRangeStart/End/commentReference` 锚点
- 清理空段落时删掉单元格里仅剩的 `w:p`，产生 21 个空 `w:tc`
- 清理空段落时删掉封面 22 个撑版空段落，导致日期从 y=717 顶到 y=373 与信息表重叠
