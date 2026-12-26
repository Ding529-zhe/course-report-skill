# 技能使用反馈与缺陷台账（FEEDBACK）

本文件用于跨会话沉淀日常使用 `course-report-docx` 时遇到的 Bug、排版瑕疵与功能改进需求，方便后续在专门维护本仓库的会话中集中修复、批量发版。

## 跨会话闭环工作流

1. **在任意业务会话中随时记录**：使用 `course-report-docx` 发现问题后，运行以下命令自动分配编号并写入本文件（脚本内置敏感信息拦截）：
   ```bash
   python tools/log-feedback.py add \
     --severity P0 \
     --type Bug \
     --component scripts/build_report.py \
     --title "简明问题标题" \
     --symptom "实际出现的异常现象" \
     --repro "最小脱敏复现样例" \
     --suggestion "初步修复思路"
   ```
2. **在专门的维护会话中集中修复**：新开会话后只需提示：
   > “读取 `course-report-skill` 仓库根目录 `FEEDBACK.md` 中所有 `OPEN` 条目，按 `P0 → P1 → P2` 顺序在技能源目录中统一修复并跑回归测试。”
3. **修复后关闭归档**：每修完一项，执行关闭命令将条目自动迁移至下方「已解决归档」，再按 `AGENTS.md` 同步并更新 `CHANGELOG.md`：
   ```bash
   python tools/log-feedback.py close FB-001 --version 1.5.0 --note "修复说明与验证结论"
   ```

> **公开仓库脱敏红线**：本仓库公开可见，禁止在本文件记录真实姓名、学号、课程私人路径、内网地址或密钥。

---

## 待处理问题（OPEN）

### [FB-014] 正文零散解释性/举例型括注与超长单括注未被检出，需强化融入正文的写作约定

- **状态**：`OPEN`
- **日期**：2026-12-25
- **严重度**：`P1`
- **类别**：`Check`
- **涉及模块**：`core/writing-rules.md & core/audit_engine.py`
- **现象**：当前 audit_engine.py 仅在单段出现>=3组括注且平均间隔<65字时告警，导致正文中大量单发或成对出现的举例型括注（如「（如pypdf、pdfplumber）」「（含……）」）及超过25字的超长解释括注均显示PASS；writing-rules.md 也未将“举例与长解释应优先融进正文、避免套小括号”列为明确硬性约定。
- **最小复现**：正文写入「替换为宽松许可组件（如pypdf、pdfplumber）」或单段塞入60字以上参数括注，运行 core/audit_engine.py audit -> 段落括注密度项返回PASS。
- **建议方案**：1) 在 core/writing-rules.md 第三层与保留边界中明确约定：除术语首现缩写、单位/版本与极简独立条件外，凡（如…）（例如…）（含…）（包括…）（即…）类举例与解释短语及超长括注（>25字）一律融进自然句式；2) 在 core/audit_engine.py 括注检查中补充轻量WARN，检出正文散文里的举例/解释型括注与超长单括注（排除表格单元格与参考文献）。

### [FB-015] 生成docx的docProps/core.xml残留模板旧创建时间（2024年）与高修订号（revision=14）

- **状态**：`OPEN`
- **日期**：2026-12-26
- **严重度**：`P2`
- **类别**：`Bug`
- **涉及模块**：`presets/standard-academic-docx/scripts/build_report.py & core/audit_engine.py`
- **现象**：使用标准课程报告模板构建的docx文件在docProps/core.xml中继承了原始模板的dcterms:created（2024-10-12）和cp:revision（14），即便运行clean-meta清理作者后，文件属性仍显示创建于两年前且修订次数异常偏高，与实际报告日期明显不符。
- **最小复现**：用build_report.py生成2026年课程报告并运行audit_engine.py clean-meta后，解压查看docProps/core.xml -> created仍为2024-10-12T01:10:00Z，revision仍为14。
- **建议方案**：1) 在build_report.py写入docProps/core.xml时，自动将dcterms:created与dcterms:modified重置为当前UTC时间、cp:revision重置为1，并按cover.title同步dc:title；2) 在audit_engine.py clean-meta中新增可选参数或默认重置模板历史created/revision，并在audit检查中对created早于正文日期超过1年的残留模板时间给出轻量WARN。

---

## 已解决归档（FIXED）

<!-- 使用 python tools/log-feedback.py close <FB-ID> --version <版本号> --note "<修复说明>" 自动归档至此 -->

### [FB-001] `build_report.py` 行内下标正则误吞成对半角范围波浪号 `~`

- **状态**：`FIXED`
- **日期**：2026-12-22
- **严重度**：`P0`
- **类别**：`Bug`
- **涉及模块**：`scripts/build_report.py`、`scripts/check_report.py`
- **现象**：同一段落或单元格中出现两个半角波浪号 `~` 表示数值/编号范围时，`INLINE_TOKEN_RE` 的 `~[^~\n]+?~` 会吃掉两个 `~`，并将两者之间夹着的全部中英文文字错误渲染为 Word 下标（`subscript`）。
- **最小复现**：`"完成了F01~F20功能规约、UC01~UC04用例规约"` 或 `"占用5.64~5.84GB，费用约0.1~0.2元"` → 中间整段内容变为下标且波浪号消失。
- **建议方案**：
  1. 在 `build_report.py` 中收窄下标匹配规则（例如仅匹配无空白且不含中文/标点的短变量下标 `~[A-Za-z0-9_+-]{1,12}~`，或改用显式语法如 `_{...}` / 支持 `\~` 转义），并在 `SKILL.md` / `writing-guide.md` 提示中文数值范围优先用全角 `～`；
  2. 在 `check_report.py` 中新增轻量告警：若正文中出现长度 > 12 字符或包含中文逗号/顿号/句号的 `subscript` run，直接 `WARN` 提示疑似误触发下标。
- **解决版本**：`1.5.0`（2026-12-23）
- **修复记录**：收窄 build_report.py 下标正则防误吞成对 ~，新增 ^{...}/_{...} 与 \~ 转义；check_report.py 新增异常长/中文下标 WARN 检查；正反例实测通过。

### [FB-002] 缺少“轻量课程报告 / 个人分报告”模式（英文摘要、目录、参考文献目前强耦合）

- **状态**：`FIXED`
- **日期**：2026-12-22
- **严重度**：`P1`
- **类别**：`Feature`
- **涉及模块**：`scripts/build_report.py`、`SKILL.md`
- **现象**：当前 `build_report.py` 固定生成 5 节毕业论文完整结构；即使 JSON 中 `abstract_en` 为空，仍会强行输出空的 `ABSTRACT` 与 `Keywords:` 页；当用户只需提交普通课程报告（无英文摘要）或团队成员个人分工报告（仅需“封面 + 正文”2 节，无需摘要/目录/参考文献）时，只能手动做 OOXML 后处理。
- **最小复现**：JSON 设置 `"abstract_en": ""`、`"keywords_en": []` 运行 `build_report.py` → 仍生成空白英文摘要页。
- **建议方案**：
  1. 当 `abstract_en` 与 `keywords_en` 均为空时，`build_section2_abstract()` 自动跳过英文摘要区块；
  2. 新增可选配置项（如 `"mode": "light"` 或细粒度开关 `"include_abstract"`、`"include_toc"`、`"include_references"`），开启精简模式时自动合并为 2 节（封面 + 正文从第 1 页起，继承正文页眉与页边距）。
- **解决版本**：`1.5.0`（2026-12-23）
- **修复记录**：abstract_en 与 keywords_en 均为空时自动跳过英文摘要页；新增 mode=light（2节）及 include_abstract/include_toc/include_references 开关支持 2/3/4/5 节；Word COM 实测无空白页。

### [FB-003] `check_report.py` 对非 5 节精简报告误把封面题目当作正文段检查

- **状态**：`FIXED`
- **日期**：2026-12-22
- **严重度**：`P1`
- **类别**：`Bug`
- **涉及模块**：`scripts/check_report.py`
- **现象**：当报告被精简为 2 节（封面 + 正文）或 3 节（封面 + 摘要 + 正文）时，`check_report.py` 中 `body_sec_ps = sec_ps[3] if len(sec_ps) >= 5 else direct_ps` 会回退扫描全文 `direct_ps`，导致封面上的 `题目：...`（16 pt 居中无缩进）被误报为正文小四字号、行距、两端对齐和首行缩进 `FAIL`；页边距检查同样写死 `sects[n-2]`。
- **最小复现**：构造 2 节（封面 + 正文）的 `.docx` 并运行 `python scripts/check_report.py`。
- **建议方案**：正文段采样始终排除封面节 `sec_ps[0]`（若 `len(sec_ps) >= 2`，默认取最后一个含正文章节的节），并为 `check_report.py` 提供 `--mode light` 或自动识别 2/3/5 节版式。
- **解决版本**：`1.5.0`（2026-12-23）
- **修复记录**：check_report.py 新增 classify_sections() 始终排除封面节并智能识别 2/3/4/5 节，页边距/页码/目录/尾注检查绑定实际识别节，新增 --mode auto|full|light；2节与3节实测 0 FAIL。

### [FB-004] 多人小组总稿封面学号过长时自动折行且标点挂行尾

- **状态**：`FIXED`
- **日期**：2026-12-22
- **严重度**：`P2`
- **类别**：`Feature`
- **涉及模块**：`scripts/build_report.py`
- **现象**：小组课程报告封面“学号”栏填 3 名成员的 12 位学号时，默认 6.52 cm 列宽配 14 pt 字号会折成 3 行且行尾挂顿号，拉高 5×2 浮动信息表，视觉上接近底部日期行。
- **最小复现**：`cover.student_id` 填入 3 个 12 位学号运行 `build_report.py`。
- **建议方案**：在 `cover` 配置中支持可选 `student_id_pt` 与 `table_value_col_cm`（自动按宽度差微调 `tblpX` 保持居中），或在字符长度超过阈值时自动微调学号字号。
- **解决版本**：`1.5.0`（2026-12-23）
- **修复记录**：build_report.py 新增 cover.student_id_pt 与 cover.table_value_col_cm（自动左移 tblpX 居中），未显式配置时对超长多人学号自动降字号并适度扩宽值列；3人12位学号实测单行容纳且信息表底高保持 573.8pt。

### [FB-005] chapter 模式在 Word COM 刷域后报 STYLEREF 错误且 [@sec:] 在无列表标题上求值为 0

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P0`
- **类别**：`Bug`
- **涉及模块**：`report-humanizer/scripts/docx_helpers.py`
- **现象**：numbering_mode=chapter 生成的题注使用 STYLEREF 1 \s，但 add_heading() 默认不套用内置 Heading 1 样式且未挂编号列表，Word COM 实测刷域后输出“表错误!文档中没有指定样式的文字。-1”；[@sec:id] 写死 REF \w \h，遇到无 numPr 的普通标题被 Word 刷为字面量 0。
- **最小复现**：Document() + ReportDocxBuilder(doc, numbering_mode=chapter) + add_heading(绪论, level=1, ref_id=s1) + add_body(前文[@sec:s1]见[@tbl:t1]) + add_table(...)，再运行 refresh_fields_word_com() -> 正文变为“前文0见表错误!文档中没有指定样式的文字。-1”。
- **建议方案**：1) add_heading 在 chapter 模式下自动套用/校验 Heading 1 样式与编号前提，若模板未配置标题自动编号则自动降级或显式提示；2) [@sec:] 仅在目标段含 numPr 时加 \w，无 numPr 时给标题编号前缀挂书签并用普通 REF \h；3) 单元测试补齐 Word COM 真机刷域断言。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：docx_primitives.py chapter 模式自动注入 ECMA-376 合规 Heading 1/2/3 多级编号并支持 auto/fallback/strict；[@sec:] 按目标段是否含 numPr 动态决定是否加 \\w（支持前向与后向引用）；Word COM 实测 field_errors=0 且无 0 退化。

### [FB-006] 行内标记正则误吞成对 ~/ * / ^，且 build_report 题注与英文摘要未接入行内解析

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P0`
- **类别**：`Bug`
- **涉及模块**：`core/inline_parser（原 docx_helpers.py & build_report.py）`
- **现象**：1) report-humanizer/docx_helpers.py 尚未同步 FB-001，5.64~5.84GB 与 F01~F20 之间文字被吞成下标，x ^ y ^ z 误变上标；2) build_report.py 与 docx_helpers.py 的 *...* 均会误吞 a * b + c * d 中的乘号并把中间文字变斜体；3) build_report.py 的 build_caption_p() 与英文摘要直接调用 add_run()，导致题注中 H~2~O 等上下标原样输出字面量。
- **最小复现**：正文写入“性能区间5.64~5.84GB，模块F01~F20；公式 a * b + c * d，异或 x ^ y ^ z”，题注写入“含H~2~O下标的表题注” -> 乘号消失且中间斜体，docx_helpers 下标/上标误触发，题注 H~2~O 未渲染。
- **建议方案**：抽取单一共享 core/inline_parser.py：收窄 *...*（首尾非空白且排除二元乘号）、收窄 ~...~ / ^...^、统一支持 \~ / \^ / \* 转义与 ^{...} / _{...} 显式上下标，并接入正文、表格、题注与英文摘要全部入口。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：抽取共享内核 core/inline_parser.py，免疫 5.64~5.84GB / F01~F20 / a * b + c * d / x ^ y ^ z / x**2 + y**2，支持 ^{...}/_{...} 与 \\~/\\^/\\* 转义；build_report.py 题注与英文摘要全部接入统一解析。

### [FB-007] 表格 align/列宽数组与实际列数不等抛 IndexError，且 docx_helpers 违反 tcPr 元素顺序

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P1`
- **类别**：`Bug`
- **涉及模块**：`scripts/build_report.py & docx_helpers.py`
- **现象**：1) build_report.py 表格配置 align 长度短于列数时在 aligns[ci] 抛 IndexError；2) docx_helpers.py add_table() 当某行单元格数多于表头时抛 IndexError；3) docx_helpers.py 先设 cell.vertical_alignment 再 append tcW/tcMar/shd，刷域前 XML 违反 ECMA-376 CT_TcPr 顺序（vAlign 排在前面）。
- **最小复现**：build_report.py 传 3 列表配 align=[left,center] -> IndexError；docx_helpers.add_table(短表头,[A,B],[[1,2,3]]) -> IndexError。
- **建议方案**：统一按 max(len(header), max_row_len) 规范化列数与对齐/列宽数组（缺省补齐、超长截断或扩展）；tcPr 严格按 tcW -> tcBorders -> shd -> tcMar -> vAlign 顺序写入。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：build_report.py 与 docx_primitives.py 均按最大列数归一化 header/rows/align/widths_cm；docx_primitives.py 经 _ordered_set_tcpr() 严格按 tcW < tcBorders < shd < tcMar < vAlign 写入并通过刷域前 XML 顺序断言。

### [FB-008] include_toc=True 且 include_references=False 但正文含引用时，目录缓存漏收参考文献

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P1`
- **类别**：`Bug`
- **涉及模块**：`scripts/build_report.py`
- **现象**：当配置关闭 include_references 但正文实际写了 [@cite:...] 时，build() 会自动补出“参考文献”章与末节，但 pass1_index() 未把“参考文献”加入 toc_entries，导致刷新前目录缓存比正文少 1 条（check_report 报目录条目数不一致 WARN）。
- **最小复现**：JSON 设 include_toc=true, include_references=false，正文含 [@cite:k1]，构建后跑 check_report.py -> WARN 目录 12 条 / 正文标题 13 条。
- **建议方案**：在 pass1_index() 中预扫描正文块是否包含 [@cite:/[@citesubj:，若有则同步置 emit_refs=True 并提前登记 ref_toc_bm 写入目录缓存。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：build_report.py 的 pass1_index() 预扫描正文块全部引文标记并同步 emit_refs 与 toc_entries，实测目录条目数与正文标题数 100% 一致（0 WARN）。

### [FB-009] audit_style 存在 3 处边界缺陷：x**2+y**2 误报 FAIL、clean-meta 缺节点失效、编号参考文献漏识别

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P1`
- **类别**：`Bug`
- **涉及模块**：`report-humanizer/scripts/audit_style.py`
- **现象**：1) Word 正文写 x**2 + y**2 会被 DOCX_MD_LEAK_RE 误判为未渲染 Markdown 粗体并触发硬性 FAIL；2) 当 core.xml 原本缺少 <dc:creator>/<cp:lastModifiedBy> 节点时，clean-meta --author 静默跳过不写入；3) REF_HEADING_RE 仅匹配裸“参考文献”，遇到“五、参考文献”“第6章 参考文献”时未进入参考文献豁免态。
- **最小复现**：docx 含段落“计算表达式为x**2 + y**2”跑 audit -> FAIL；剥离 core.xml 中 dc:creator 后跑 clean-meta --author 测试作者 -> changes=[]。
- **建议方案**：1) DOCX_MD_LEAK_RE 排除紧贴字母/数字的算术幂次 **；2) _clean_core_xml 在用户显式传 --author/--title 且节点缺失时自动创建对应 XML 元素；3) 放宽 REF_HEADING_RE 支持常见中文/数字章节前缀。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：core/audit_engine.py 放行 x**2 + y**2 算术幂次；clean-meta 缺 dc:creator/cp:lastModifiedBy/dc:title 时自动创建节点；REF_HEADING_RE 兼容带编号参考文献标题；跨表格单元格打断列表计数避免表单行误报。

### [FB-010] 双轨能力漂移：check_report 漏检 4 节无摘要版式、反引号、如上表、复合词元盘古之白与无 Pillow PNG 清洗

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P1`
- **类别**：`Check`
- **涉及模块**：`scripts/check_report.py & scripts/build_report.py`
- **现象**：1) 缺摘要的 4 节组合（封面/目录/正文/末节）被 check_report 误判为非精简模式报节数 WARN；2) MD_SYNTAX_RE 未检正文反引号 `code`；3) FORBIDDEN_FIG_PHRASE_RE 只检“如上图/如下图”漏检“如上表/如下表”；4) 盘古之白漏 TPC-H 等复合词元、水印漏 WPS/KSO/custom.xml 属性名、正文<15句时跳过单段电报腔；5) build_report 无 Pillow 时未剥离 PNG 软件元数据块。
- **最小复现**：构造 4 节无摘要报告且正文含反引号 `foo()` 与“如上表”跑 check_report.py -> 节数报 WARN，反引号与如上表均误报 PASS。
- **建议方案**：统一收口到共享内核 core/audit_engine.py 与 core/png_cleaner（纯标准库无损剥离），并修正 classify_sections/is_light 对 4 节无摘要组合的识别。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：check_report.py 直接复用 core/audit_engine.py 并修复 4 节无摘要精简版识别，补齐反引号、如上表/如下表、复合词元盘古之白、小样本电报腔与 WPS/KSO/custom.xml 检测；build_report.py 接入 core/png_cleaner.py 无 Pillow 剥离 PNG 软件块；prepare_report.py 同步清理 app.xml/custom.xml。

### [FB-011] render_check.ps1 域错误检查未覆盖英文 Word 的 Error!，且精简多节模式默认按 5 节告警

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P2`
- **类别**：`Check`
- **涉及模块**：`scripts/render_check.ps1`
- **现象**：render_check.ps1 仅查找中文“错误！”，在英文界面 Microsoft Word 下会漏检 Error! Reference source not found；且 -ExpectSections 默认固定 5，跑 2/3/4 节精简报告不手动传参时会报节数 WARN。
- **最小复现**：英文界面 Word 打开断链文档或直接对 2 节精简报告跑 render_check.ps1 -Path out.docx。
- **建议方案**：同时检索中文“错误！”与英文“Error!”，新增 -ExpectSections 0（默认自适应）或按封面/正文结构自动判定合理节数范围。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：共享 core/word_com_check.ps1 同时覆盖中文 错误!/错误！ 与英文 Error! 域报错（遍历全部 StoryRanges），默认 -ExpectSections 0 自动适配 2~5 节并支持 -Mode standard|generic 与 -Json。

### [FB-012] 任意模板适配缺少“复杂表格型 Word 模板原位填表”原语

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P1`
- **类别**：`Feature`
- **涉及模块**：`mode_any_template/docx_primitives.py`
- **现象**：高校实验报告常见“整页合并单元格大表格”模板（实验目的/环境/过程/结果写在既有单元格内），当前 docx_helpers.py 仅支持顺序追加段落/新表，缺少按标签定位单元格并原位写入富文本/原生 SEQ 题注/REF 引用的原语。
- **最小复现**：给定表格型实验报告模板，需要在不破坏原单元格边框、合并跨度与列宽前提下填入多段正文、代码块与原生图题注。
- **建议方案**：在 mode_any_template/docx_primitives.py 中新增 inspect_template()、find_cell_by_label()、fill_cell() 原语，复用 ReportDocxBuilder 的行内解析与 SEQ/REF 域能力直接渲染到目标单元格。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：mode_any_template/docx_primitives.py 新增 inspect_template()、find_cell_by_label() 与 fill_cell()，合成模板与真实 9x4 合并单元格实验报告模板实测原位填表零破坏原 tcPr 边框/底纹/合并结构，Word COM 0 域报错且 audit_engine --final 0 FAIL / 0 WARN。

### [FB-013] 将 course-report-docx 与 report-humanizer 分层融合为统一报告工作台（薄路由 + 共享内核 + 3 条隔离路径）

- **状态**：`FIXED`
- **日期**：2026-12-24
- **严重度**：`P1`
- **类别**：`Feature`
- **涉及模块**：`全局架构（v2.0 分层融合）`
- **现象**：当前两个 Skill 分别维护同源的反 AI 味写作规则、行内语法解析、反水印体检与 Word COM 刷域脚本，已出现明显的 Bug 复发与检测口径漂移；且用户在“内置标准模板”与“老师任意模板/纯草稿去 AI 味”之间存在切换割裂。
- **最小复现**：对比 course-report-docx v1.5.0 与 report-humanizer v0.2.0 在行内解析、反引号/如上表检查与 PNG 清洗上的不一致。
- **建议方案**：按 docs/v2.0-unified-plan.md 实施分层融合：保留 ≤120 行薄路由 SKILL.md，抽取 core/ 共享内核（纯 Python 3 标准库），分流 mode_polish（纯去 AI 味）、mode_any_template（任意老师模板）与 presets/standard-academic-docx（原标准课程报告引擎），同步清理 __pycache__ 并跑全量单元测试与 Word COM 回归。
- **解决版本**：`2.0.0`（2026-12-24）
- **修复记录**：完成 course-report-docx 与 report-humanizer 分层融合（65 行薄路由 SKILL.md + 纯标准库 core/ + 3 条隔离路径 + 3 套 17 项回归测试），移除独立 report-humanizer，切换至 Antigravity 单源同步。
