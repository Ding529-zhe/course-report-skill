<#
.SYNOPSIS
    统一 Word COM 刷域与渲染级自检脚本（v2.0 共享内核，解决 FB-011）。

.DESCRIPTION
    调用本机 Microsoft Word 实际排版并测量分页、空白页、图题贴合、表格跨页与中英文域错误。
    支持两种模式：
      - standard（默认）：面向标准预设课程报告（2/3/4/5 节自适应），含封面 1 页、封面无页码、
        封面纵向顺序（题目 -> 信息表底 -> 日期）等 11 项完整渲染检查；
      - generic：面向任意老师 .docx 模板，执行打开、刷域、总页数、无空白页、图题同页与零域报错检查。

    本脚本为可选真机步骤；未安装 Microsoft Word 时跳过并返回 0。

.PARAMETER Path
    待检查的 .docx 路径。

.PARAMETER Mode
    检查模式：standard（默认）或 generic。

.PARAMETER ExpectSections
    standard 模式下的期望节数。默认 0（自动适配 2~5 节）；传具体正整数时按严格匹配检查。

.PARAMETER UpdateFields
    以读写方式打开文档，刷新全部 StoryRanges 域与目录并保存后再执行渲染检查。

.PARAMETER Pdf
    可选，额外导出 PDF 到该路径。

.PARAMETER Json
    可选，仅输出单行 JSON 汇总（供 Python 脚本调用）。
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Path,
    [ValidateSet('standard', 'generic')]
    [string]$Mode = 'standard',
    [int]$ExpectSections = 0,
    [string]$Pdf = '',
    [switch]$UpdateFields,
    [switch]$Json
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------- 结果收集
$script:Rows = New-Object System.Collections.ArrayList

function Add-Row([string]$Level, [string]$Name, [string]$Detail) {
    [void]$script:Rows.Add([pscustomobject]@{
        Level  = $Level
        Name   = $Name
        Detail = $Detail
    })
}

function Clean-Text([string]$s) {
    if ($null -eq $s) { return '' }
    return ($s -replace "[`r`n`a`t]", ' ').Trim()
}

function Get-PageOf($range) {
    # wdActiveEndPageNumber = 3
    return [int]$range.Information(3)
}

# ---------------------------------------------------------------- 前置检查
if (-not (Test-Path -LiteralPath $Path)) {
    if ($Json.IsPresent) {
        Write-Output ('{"refreshed":false,"skipped":false,"reason":"file not found","exit_code":2}')
    }
    else {
        Write-Output "文件不存在：$Path"
    }
    exit 2
}
$full = (Resolve-Path -LiteralPath $Path).Path

$word = $null
try {
    $word = New-Object -ComObject Word.Application
}
catch {
    if ($Json.IsPresent) {
        Write-Output ('{"refreshed":false,"skipped":true,"reason":"Word COM unavailable","exit_code":0}')
    }
    else {
        Write-Output '未检测到 Microsoft Word（或 COM 组件不可用），跳过渲染级检查。'
        Write-Output 'XML 级检查请运行 core/audit_engine.py 或 presets/standard-academic-docx/scripts/check_report.py。'
    }
    exit 0
}

$word.Visible = $false
$word.DisplayAlerts = 0
try { $word.AutomationSecurity = 3 } catch { }

$doc = $null
$exitCode = 0
$refreshed = $false
$secCount = 0
$totalPages = 0
$blankPages = @()
$errHits = 0
$errSamples = @()
$splitFig = 0

try {
    try {
        $readOnly = -not $UpdateFields.IsPresent
        $doc = $word.Documents.Open($full, $false, $readOnly)
        Add-Row 'PASS' 'Word 能正常打开' '未触发自动修复'
        if ($UpdateFields.IsPresent) {
            try {
                [void]$doc.Fields.Update()
                foreach ($story in $doc.StoryRanges) {
                    $cur = $story
                    while ($null -ne $cur) {
                        [void]$cur.Fields.Update()
                        $cur = $cur.NextStoryRange
                    }
                }
                for ($ti = 1; $ti -le $doc.TablesOfContents.Count; $ti++) {
                    $doc.TablesOfContents.Item($ti).Update()
                }
                $doc.Repaginate()
                $doc.Save()
                $refreshed = $true
                Add-Row 'PASS' '刷新全部域与目录' '已调用 Word 更新并保存'
            }
            catch {
                Add-Row 'WARN' '刷新全部域与目录' $_.Exception.Message
            }
        }
    }
    catch {
        Add-Row 'FAIL' 'Word 能正常打开' $_.Exception.Message
        throw
    }

    # ------------------------------------------------ 节数与页数
    $secCount = [int]$doc.Sections.Count
    if ($Mode -eq 'standard') {
        if ($ExpectSections -gt 0) {
            if ($secCount -eq $ExpectSections) {
                Add-Row 'PASS' '节数' "$secCount 节"
            }
            else {
                Add-Row 'WARN' '节数' "$secCount 节，期望 $ExpectSections 节"
            }
        }
        else {
            if ($secCount -ge 2 -and $secCount -le 5) {
                $modeDesc = if ($secCount -eq 5) { '标准 5 节' } else { "精简 $secCount 节（自适应）" }
                Add-Row 'PASS' '节数' $modeDesc
            }
            else {
                Add-Row 'WARN' '节数' "$secCount 节（标准/精简通常为 2~5 节）"
            }
        }
    }

    $totalPages = [int]$doc.ComputeStatistics(2)     # wdStatisticPages
    Add-Row 'PASS' '总页数' "$totalPages 页"

    # ------------------------------------------------ 逐段扫页号
    $paraCount = $doc.Paragraphs.Count
    $occupied = @{}
    $imgPages = New-Object System.Collections.ArrayList
    $paraPage = @{}

    for ($i = 1; $i -le $paraCount; $i++) {
        $r = $doc.Paragraphs.Item($i).Range
        $pg = Get-PageOf $r
        $paraPage[$i] = $pg
        $t = Clean-Text $r.Text
        if ($t.Length -gt 0) { $occupied[$pg] = $true }
        if ($r.InlineShapes.Count -gt 0) { [void]$imgPages.Add($i) }
    }

    # ------------------------------------------------ 空白页
    $blank = @()
    for ($p = 1; $p -le $totalPages; $p++) {
        if (-not $occupied.ContainsKey($p)) { $blank += $p }
    }
    $blankPages = $blank
    if ($blank.Count -eq 0) {
        Add-Row 'PASS' '无空白页' "$totalPages 页均有内容"
    }
    else {
        Add-Row 'FAIL' '无空白页' ("第 " + ($blank -join ', ') + " 页是空白页")
    }

    # ------------------------------------------------ standard 模式专项封面与表格检查
    if ($Mode -eq 'standard') {
        $sec1 = $doc.Sections.Item(1)
        $coverLastPage = Get-PageOf $sec1.Range.Paragraphs.Last.Range
        if ($coverLastPage -eq 1) {
            Add-Row 'PASS' '封面恰好 1 页' '封面内容未溢出到第 2 页'
        }
        else {
            Add-Row 'FAIL' '封面恰好 1 页' "封面被撑到第 $coverLastPage 页（撑破版心或多出空行）"
        }

        $ftr = $sec1.Footers.Item(1)
        $ftrText = Clean-Text $ftr.Range.Text
        $pnCount = $ftr.PageNumbers.Count
        if ($ftrText.Length -eq 0 -and $pnCount -eq 0) {
            Add-Row 'PASS' '封面不显示页码' '封面节页脚为空'
        }
        else {
            $why = @()
            if ($ftrText.Length -gt 0) { $why += "页脚文字[$ftrText]" }
            if ($pnCount -gt 0) { $why += "$pnCount 个页码域" }
            Add-Row 'FAIL' '封面不显示页码' ($why -join '，')
        }

        $yTitle = -1
        $yDate = -1
        $sec1Paras = $sec1.Range.Paragraphs.Count
        for ($i = 1; $i -le $sec1Paras; $i++) {
            $r = $sec1.Range.Paragraphs.Item($i).Range
            $t = Clean-Text $r.Text
            if ($yTitle -lt 0 -and $t -match '^题目') {
                $yTitle = [math]::Round($r.Information(6), 1)
            }
            if ($yDate -lt 0 -and $t -match '\d{4}\s*年\s*\d{1,2}\s*月') {
                $yDate = [math]::Round($r.Information(6), 1)
            }
        }
        $yTblBottom = -1
        if ($doc.Tables.Count -ge 1) {
            $t0 = $doc.Tables.Item(1)
            try {
                $yTblBottom = [math]::Round($t0.Rows.Item($t0.Rows.Count).Range.Information(6), 1)
            }
            catch { }
        }
        if ($yTitle -gt 0 -and $yTblBottom -gt 0 -and $yDate -gt 0) {
            if (($yTitle -lt $yTblBottom) -and ($yTblBottom -lt $yDate)) {
                Add-Row 'PASS' '封面纵向顺序' "题目 $yTitle -> 信息表底 $yTblBottom -> 日期 $yDate pt"
            }
            else {
                Add-Row 'FAIL' '封面纵向顺序' ("题目 $yTitle / 信息表底 $yTblBottom / 日期 $yDate pt 顺序不对" +
                    "（撑版空段落被误删时会这样）")
            }
        }
        else {
            Add-Row 'WARN' '封面纵向顺序' '未能识别题目/信息表/日期，跳过'
        }

        $tblCount = $doc.Tables.Count
        $tblSplit = 0
        $tblDetail = ''
        for ($i = 1; $i -le $tblCount; $i++) {
            $t = $doc.Tables.Item($i)
            try {
                $p1 = Get-PageOf $t.Rows.Item(1).Range
                $p2 = Get-PageOf $t.Rows.Item($t.Rows.Count).Range
                if ($p1 -ne $p2) {
                    $tblSplit++
                    $head = Clean-Text $t.Rows.Item(1).Range.Text
                    if ($head.Length -gt 18) { $head = $head.Substring(0, 18) }
                    $tblDetail = $tblDetail + "表$i（第$p1-$p2页：$head）; "
                }
            }
            catch { }
        }
        if ($tblCount -eq 0) {
            Add-Row 'WARN' '表格不被分页切断' '文档中没有表格'
        }
        elseif ($tblSplit -eq 0) {
            Add-Row 'PASS' '表格不被分页切断' "$tblCount 张表均在一页内"
        }
        else {
            Add-Row 'WARN' '表格不被分页切断' "$tblSplit/$tblCount 张跨页：$tblDetail"
        }
    }

    # ------------------------------------------------ 图与题注同页
    $figChecked = 0
    foreach ($idx in $imgPages) {
        $imgPage = $paraPage[$idx]
        for ($j = $idx + 1; $j -le [Math]::Min($idx + 2, $paraCount); $j++) {
            $t2 = Clean-Text $doc.Paragraphs.Item($j).Range.Text
            if ($t2.Length -gt 0) {
                $figChecked++
                if ($paraPage[$j] -ne $imgPage) { $splitFig++ }
                break
            }
        }
    }
    if ($figChecked -eq 0) {
        if ($Mode -eq 'standard') {
            Add-Row 'WARN' '图与题注同页' '未找到图片段落'
        }
        else {
            Add-Row 'PASS' '图与题注同页' '文档未含图片段落'
        }
    }
    elseif ($splitFig -eq 0) {
        Add-Row 'PASS' '图与题注同页' "$figChecked 处图片与后续文字同页"
    }
    else {
        Add-Row 'WARN' '图与题注同页' "$splitFig/$figChecked 处被分页拆开"
    }

    # ------------------------------------------------ 中英文域错误检查（覆盖全部 StoryRanges，解决 FB-011）
    $errRegex = [regex]::new('错误[!！][^。\r\n]{0,32}|Error![^.\r\n]{0,48}', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $allStoryTexts = New-Object System.Collections.ArrayList
    foreach ($story in $doc.StoryRanges) {
        $cur = $story
        while ($null -ne $cur) {
            try { [void]$allStoryTexts.Add([string]$cur.Text) } catch { }
            $cur = $cur.NextStoryRange
        }
    }
    $combinedTxt = ($allStoryTexts -join "`n")
    $matches = $errRegex.Matches($combinedTxt)
    $errHits = $matches.Count
    foreach ($m in $matches) {
        if ($errSamples.Count -lt 4) {
            $errSamples += (Clean-Text $m.Value)
        }
    }
    if ($errHits -eq 0) {
        Add-Row 'PASS' '无域错误' '未发现中文"错误!/错误！"或英文"Error!"域报错'
    }
    else {
        $preview = ($errSamples -join '；')
        Add-Row 'FAIL' '无域错误' "$errHits 处域错误（$preview），请检查标题样式/书签并在 Word 中 Ctrl+A 后按 F9"
    }

    # ------------------------------------------------ 可选导出 PDF
    if ($Pdf -ne '') {
        try {
            $pdfFull = [System.IO.Path]::GetFullPath($Pdf)
            $doc.ExportAsFixedFormat($pdfFull, 17)    # wdExportFormatPDF
            $size = (Get-Item -LiteralPath $pdfFull).Length
            Add-Row 'PASS' '导出 PDF' "$pdfFull（$size 字节）"
        }
        catch {
            Add-Row 'WARN' '导出 PDF' $_.Exception.Message
        }
    }
}
finally {
    if ($null -ne $doc) {
        try { $doc.Close(0) } catch { }
    }
    try { $word.Quit() } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch { }
    [GC]::Collect()
}

# ---------------------------------------------------------------- 输出
$pass = 0; $warn = 0; $fail = 0
foreach ($row in $script:Rows) {
    if ($row.Level -eq 'PASS') { $pass++ }
    elseif ($row.Level -eq 'WARN') { $warn++ }
    elseif ($row.Level -eq 'FAIL') { $fail++ }
}
if ($fail -gt 0) { $exitCode = 1 }

if ($Json.IsPresent) {
    $payload = [ordered]@{
        refreshed    = $refreshed
        skipped      = $false
        mode         = $Mode
        sections     = $secCount
        pages        = $totalPages
        blank_pages  = $blankPages
        field_errors = $errHits
        error_samples = $errSamples
        fig_splits   = $splitFig
        pass         = $pass
        warn         = $warn
        fail         = $fail
        exit_code    = $exitCode
        rows         = @($script:Rows)
    }
    Write-Output ($payload | ConvertTo-Json -Depth 4 -Compress)
    exit $exitCode
}

Write-Output ''
Write-Output "检查文件（渲染级 / mode=$Mode）：$full"
Write-Output ('-' * 64)
foreach ($row in $script:Rows) {
    $icon = "[$($row.Level)]"
    $line = "  $icon $($row.Name)"
    if ($row.Detail -ne '') { $line = $line + "   ->  $($row.Detail)" }
    Write-Output $line
}
Write-Output ('-' * 64)
Write-Output ("合计 " + $script:Rows.Count + " 项：PASS $pass  WARN $warn  FAIL $fail")
if ($fail -gt 0) {
    Write-Output '渲染层面存在硬性问题，请修正 FAIL 项后再交付。'
}
else {
    Write-Output '渲染层面未发现硬性问题。'
}

exit $exitCode
