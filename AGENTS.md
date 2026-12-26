# AGENTS.md — course-report-skill 仓库规则

## 改动流程

技能本体只在 Antigravity 本地技能目录 `~/.gemini/config/plugins/personal-guidelines/skills/course-report-docx` 修改，改完运行：

```powershell
powershell -ExecutionPolicy Bypass -File tools/sync-from-antigravity.ps1
```

脚本把技能目录镜像到本仓库根目录的 `course-report-docx/`（自动排除 `__pycache__` 与 `*.pyc`），然后提交并推送（加 `-NoCommit` 仅镜像，加 `-NoPush` 只提交不推送）。

## 发布要求

- 同步后更新 `CHANGELOG.md` 顶部条目与 `course-report-docx/SKILL.md` 的 `metadata.version`
- 发布前须使用 `python -B -m unittest discover -s course-report-docx/tests -v` 跑通全量回归并确认无 `__pycache__`/`.pyc` 与 PII 泄漏
- 版本号递增后打 tag 并推送：`git push --tags`
- 版本号供人阅读与回滚；CC Switch 按内容哈希检测更新，不读版本号

## 布局约束

- 技能目录必须在仓库根目录一级（`course-report-docx/`），不得移入 `skills/` 等子目录
- 不使用 Git LFS；`.gitattributes` 保持 `* text=auto eol=lf` 加二进制文件标注
- 本仓库公开，禁止写入内网地址、账号、真实姓名、学号或本地用户绝对路径等敏感信息

## 跨会话反馈与缺陷台账

- 根目录 `FEEDBACK.md` 记录日常使用 `course-report-docx` 暴露的脱敏 Bug 与改进需求，不受同步脚本镜像影响。
- 在业务会话发现问题时，通过 `python tools/log-feedback.py add ...` 登记（脚本内置学号/路径/密钥脱敏拦截）。
- 在专门维护本仓库的新会话中，先执行 `python tools/log-feedback.py list` 查看全部 `OPEN` 条目，按 `P0 → P1 → P2` 在技能源目录集中修复并验证，再用 `python tools/log-feedback.py close FB-xxx --version <ver> --note "<说明>"` 归档。
