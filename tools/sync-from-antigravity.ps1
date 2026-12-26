<#
.SYNOPSIS
    把 Antigravity 里的 skill 同步进本仓库，并可选提交推送。

.DESCRIPTION
    日常只在 ~/.gemini/config/plugins/personal-guidelines/skills/<skill> 里改技能，
    改完跑这个脚本，仓库根目录的 <skill>/ 会被镜像成一致的内容（自动排除 __pycache__ 与 *.pyc），
    然后提交并推送。推上去之后 CC Switch 点「刷新」就能看到更新。

.PARAMETER SkillName
    技能目录名，默认 course-report-docx。必须与 SKILL.md 里的 name 一致。

.PARAMETER Source
    源目录，默认 %USERPROFILE%\.gemini\config\plugins\personal-guidelines\skills\<SkillName>。

.PARAMETER Message
    提交信息。留空则自动生成带时间戳的默认信息。

.PARAMETER NoCommit
    只做镜像同步，不执行 git commit 与 git push。

.PARAMETER NoPush
    只提交不推送。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools/sync-from-antigravity.ps1 -NoCommit

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools/sync-from-antigravity.ps1 -Message "feat: 升级 v2.0.0"
#>
[CmdletBinding()]
param(
    [string]$SkillName = 'course-report-docx',
    [string]$Source = '',
    [string]$Message = '',
    [switch]$NoCommit,
    [switch]$NoPush
)

$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent $PSScriptRoot
if ($Source -eq '') {
    $Source = Join-Path $env:USERPROFILE ".gemini\config\plugins\personal-guidelines\skills\$SkillName"
}
$dest = Join-Path $repo $SkillName

if (-not (Test-Path -LiteralPath $Source)) {
    throw "源目录不存在：$Source"
}
if (-not (Test-Path -LiteralPath (Join-Path $repo '.git'))) {
    throw "当前目录不是 git 仓库：$repo"
}

Write-Output "源  ：$Source"
Write-Output "目标：$dest"
Write-Output ''

# 镜像复制（排除 .git 与 __pycache__ / *.pyc）。robocopy 退出码 0-7 均算成功，>=8 才是真错误。
robocopy $Source $dest /MIR /NFL /NDL /NJH /NJS /NP /XD .git __pycache__ /XF *.pyc | Out-Null
if ($LASTEXITCODE -ge 8) {
    throw "robocopy 失败，退出码 $LASTEXITCODE"
}

if ($NoCommit) {
    Write-Output '已完成镜像同步（按 -NoCommit 要求，未提交未推送）。'
    exit 0
}

$status = git -C $repo status --porcelain
if (-not $status) {
    Write-Output '内容没有变化，无需提交。'
    exit 0
}

Write-Output '变更文件：'
$status | ForEach-Object { Write-Output "  $_" }
Write-Output ''

if ($Message -eq '') {
    $stamp = Get-Date -Format 'yyyy-MM-dd HH:mm'
    $Message = "chore: 同步 $SkillName（$stamp）"
}

git -C $repo add -A
git -C $repo commit -m $Message | Out-Null
Write-Output "已提交：$Message"

if ($NoPush) {
    Write-Output '按 -NoPush 要求，未推送。'
    exit 0
}

git -C $repo push
Write-Output ''
Write-Output '已推送。CC Switch 点「刷新」即可看到更新。'
