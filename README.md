# course-report-skill

高校课程报告、实验报告、课程设计报告与毕业论文的统一写作、排版与去 AI 味工作台（`v2.0.0`）。

采用**「薄路由（≤120 行） + 纯标准库共享内核 + 三条隔离路径」**架构，一次覆盖三类真实场景：
- **路径 A（`mode_polish`）**：已有稿件（`.docx`/`.md`/`.txt`/`.tex`）反水印、标点/文风体检与去 AI 味精修；
- **路径 B（`mode_any_template`）**：老师给定任意模板（表格型/章节型 `.docx`、PDF 任务书、`.md`/`.tex` 骨架）结合真实素材生成内容、表格原位填表与原生 `SEQ`/`REF \h` 落盘；
- **路径 C（`presets/standard-academic-docx`）**：老师未给特定模板时调用内置高质量标准学术 2/3/4/5 节 `.docx` 模板（多级自动编号标题、`STYLEREF`+`SEQ` 题注、`Ctrl+Click` 交叉引用、原生尾注与 81+ 项专项校验）。

## 内容结构

```text
course-report-docx/
├── SKILL.md                                # 薄路由壳（65 行）：三条铁律 + 三路径懒加载分流 + 交付门禁
├── core/                                   # 共享内核（纯 Python 3 标准库零依赖）
│   ├── writing-rules.md                    # 单一真源反 AI 味写作规则、保留边界与 5 组正反范例
│   ├── inline_parser.py                    # 统一行内标记词法解析器
│   ├── png_cleaner.py                      # 纯标准库 PNG 绘图软件元数据无损剥离与宽高解析
│   ├── audit_engine.py                     # 统一体检（audit）与 .docx 无损去水印（clean-meta）CLI
│   └── word_com_check.ps1                  # 统一 Word COM 刷域、渲染检查与中英文域报错拦截
├── mode_polish/
│   └── guide.md                            # 路径 A：已有稿件轻量去 AI 味闭环指南
├── mode_any_template/
│   ├── template-adaptation.md              # 路径 B：5 类老师模板适配与原位填表指南
│   └── docx_primitives.py                  # 模板无关原生 SEQ/REF 构建器 + 表格原位填表原语
├── presets/
│   └── standard-academic-docx/             # 路径 C：内置标准学术 2/3/4/5 节预设模板
│       ├── format-spec.md                  # 20 节完整版式规范
│       ├── writing-skeleton.md             # 课设/毕设章节骨架与摘要/文献硬规
│       ├── assets/course-report-template.docx
│       ├── examples/sample-report.json
│       └── scripts/
│           ├── build_report.py             # JSON -> 原生 OOXML .docx 构建器
│           ├── prepare_report.py           # 手改模式模板预处理
│           └── check_report.py             # 81+ 项专项版式 + 反水印与轻量文风自检
└── tests/                                  # 3 套全量自动化回归测试（含 Word COM 真机验证）
```

> 技能直接放在**仓库根目录**（`course-report-docx/`），`tools/` 与文档同级。CC Switch 扫描仓库根下的一级目录（`<repo>/<技能名>/SKILL.md`）。

## 安装

### 方式一：CC Switch（推荐，可一键更新）

仓库管理 → 添加仓库，填四项：

| 字段 | 值 |
|---|---|
| Owner | `Ding529-zhe` |
| Name | `course-report-skill` |
| Branch | `main` |
| Subdirectory | 留空 |

添加后点「刷新」，技能卡片出现，点「安装」。

### 方式二：手动复制

把仓库里的 `course-report-docx/` 整个目录复制到目标应用的 skills 目录，例如：

- Antigravity：`~/.gemini/config/plugins/personal-guidelines/skills/`
- Claude Code：`~/.claude/skills/`
- Codex：`~/.codex/skills/`

## 开发与同步流程

日常只在 Antigravity 本地副本修改（`~/.gemini/config/plugins/personal-guidelines/skills/course-report-docx`），改完跑测试并同步至本仓库：

```powershell
python -B -m unittest discover -s ~/.gemini/config/plugins/personal-guidelines/skills/course-report-docx/tests -v
powershell -ExecutionPolicy Bypass -File tools/sync-from-antigravity.ps1
```

加 `-NoCommit` 仅镜像复制，加 `-NoPush` 只提交不推送，加 `-Message "..."` 自定义提交信息。

## 环境要求

- `core/` 与 `presets/standard-academic-docx/`：**纯 Python 3 标准库零第三方依赖**（`Pillow` 完全可选，无 Pillow 也能无损剥离 PNG 软件元数据）
- `mode_any_template/docx_primitives.py`：仅在操作老师任意 `.docx` 模板时按需依赖 `python-docx`
- `core/word_com_check.ps1`：Windows + Microsoft Word（可选，未安装时自动跳过并返回 0）

## 版本

见 [CHANGELOG.md](CHANGELOG.md)。当前 `2.0.0`。
