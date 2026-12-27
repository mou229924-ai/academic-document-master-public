<#
.SYNOPSIS
    academic-document-master 统一事务型 Windows Microsoft Word COM 自动化引擎。

.DESCRIPTION
    本脚本彻底合并并消除了原 `word_com_ops.ps1` 与 `pdf_word_bridge.ps1` 两套导出脚本之间的功能重叠与冲突，
    作为 Windows 平台唯一权威的 Word COM 调用层，统一支持以下操作：
    - UpdateFields          : 刷新全文目录 (TOC)、图表目录 (TOF)、交叉引用、题注及页眉页脚域；若存在断链引用返回退出码 3。
    - CopyTemplateStyles    : 从学校/期刊官方 .docx/.dotx 模板复制样式定义。
    - ExportPdf             : 使用 Word 原生排版引擎无损导出 PDF（保留书签大纲）。
    - DocxToPdf             : ExportPdf 的跨模块兼容动作（兼容 pdf_word_bridge.ps1 调用约定，支持 -OutputPath 指定 PDF）。
    - UpdateAndExportPdf    : 单次 Word 会话内完成全部域/目录刷新、保存 DOCX 并原子导出 PDF。
    - ConvertToTransitional : 将 Strict OOXML 副本无损另存为 Transitional OOXML (.docx)，供 python-docx 处理。

    关键工程修复与安全保证：
    1. 全面参数防覆盖门禁：禁止覆盖 InputPath、TemplatePath 与 SourcePdfPath（防止 PDF->Word->PDF 重排时覆盖源 PDF）；
       显式指定已存在的 OutputPath 或 PdfPath 时，默认拒绝覆盖（必须显式传 -Overwrite 才允许备份替换）。
    2. UTF-8 JSON 参数通道（-ParamsJsonPath）：彻底解决中文路径、空格路径与特殊 Unicode 字符跨 Shell 传递乱码问题。
    3. 原子默认路径预留（FileMode.CreateNew + _v2/_v3 递增）：杜绝并发任务 TOCTOU 竞态冲突。
    4. 修复 Word 16/365 COM 退出超时导致误回滚的历史问题：
       - 将 COM 会话封装于独立函数作用域内，在函数返回弹出调用栈后于外层执行双轮 `[GC]::Collect()` 与 `WaitForPendingFinalizers()`，
         确保 PowerShell 隐式局部变量持有的 RCW 引用计数彻底归零；
       - 仅认领带 `-Embedding` / `-Automation` 启动参数的自动化 WINWORD.EXE 进程（绝不误伤用户自己打开的桌面 Word 窗口）；
       - 若文档已完整保存关闭且导出 PDF 通过 `%PDF-` 头部校验，但某个加载项（如 Zotero/MathType/Acrobat）导致该后台 `-Embedding`
         进程在 10 秒等待后仍未退出，则仅对该受控 `-Embedding` PID 执行安全清理并记录 `WARN`，绝不误删已经成功导出的有效成果！
#>

[CmdletBinding()]
param(
    [string]$InputPath = "",

    [string]$Action = "UpdateFields",

    [string]$OutputPath = "",

    [string]$TemplatePath = "",

    [string]$PdfPath = "",

    [string]$SourcePdfPath = "",

    [switch]$InPlace,

    [switch]$Overwrite,

    [string]$ParamsJsonPath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# 1. 支持通过 UTF-8 JSON 文件读取参数，避免跨进程命令行中文乱码
if (-not [string]::IsNullOrWhiteSpace($ParamsJsonPath)) {
    if (-not (Test-Path -LiteralPath $ParamsJsonPath -PathType Leaf)) {
        throw "ParamsJsonPath 文件不存在: $ParamsJsonPath"
    }
    $rawJson = [System.IO.File]::ReadAllText((Resolve-Path -LiteralPath $ParamsJsonPath).Path, [System.Text.Encoding]::UTF8)
    $cfg = $rawJson | ConvertFrom-Json
    if ($cfg.PSObject.Properties.Name -contains "InputPath" -and $cfg.InputPath)         { $InputPath     = [string]$cfg.InputPath }
    if ($cfg.PSObject.Properties.Name -contains "Action" -and $cfg.Action)               { $Action        = [string]$cfg.Action }
    if ($cfg.PSObject.Properties.Name -contains "OutputPath" -and $cfg.OutputPath)       { $OutputPath    = [string]$cfg.OutputPath }
    if ($cfg.PSObject.Properties.Name -contains "TemplatePath" -and $cfg.TemplatePath)   { $TemplatePath  = [string]$cfg.TemplatePath }
    if ($cfg.PSObject.Properties.Name -contains "PdfPath" -and $cfg.PdfPath)             { $PdfPath       = [string]$cfg.PdfPath }
    if ($cfg.PSObject.Properties.Name -contains "SourcePdfPath" -and $cfg.SourcePdfPath) { $SourcePdfPath = [string]$cfg.SourcePdfPath }
    if ($cfg.PSObject.Properties.Name -contains "InPlace" -and $cfg.InPlace)             { $InPlace       = [switch]$true }
    if ($cfg.PSObject.Properties.Name -contains "Overwrite" -and $cfg.Overwrite)         { $Overwrite     = [switch]$true }
}

$VALID_ACTIONS = @("UpdateFields", "ExportPdf", "DocxToPdf", "UpdateAndExportPdf", "CopyTemplateStyles", "ConvertToTransitional")
if ($Action -notin $VALID_ACTIONS) {
    throw "无效的 Action '$Action'，允许值: $($VALID_ACTIONS -join ', ')"
}
if ([string]::IsNullOrWhiteSpace($InputPath)) {
    throw "必须提供 -InputPath 参数。"
}

# 兼容 DocxToPdf 桥接调用：当 Action 为 DocxToPdf 且调用方使用 -OutputPath 传入目标 PDF 时，自动映射至 $PdfPath
$isBridgeAlias = ($Action -eq "DocxToPdf")
$effectiveAction = if ($isBridgeAlias) { "ExportPdf" } else { $Action }
if (($effectiveAction -eq "ExportPdf") -and (-not [string]::IsNullOrWhiteSpace($OutputPath)) -and [string]::IsNullOrWhiteSpace($PdfPath)) {
    $PdfPath = $OutputPath
    $OutputPath = ""
}

# Word COM 数值常量（无需安装 Office PIA 程序集）
$wdAlertsNone                = 0
$wdDoNotSaveChanges          = 0
$wdFormatXMLDocument         = 12   # Transitional .docx
$wdExportFormatPDF           = 17
$wdExportOptimizeForPrint    = 0
$wdExportAllDocument         = 0
$wdExportDocumentContent     = 0
$wdExportCreateHeadingBkmks  = 1
$msoAutomationForceDisable   = 3

# StoryRanges ID 列表（使用整数索引遍历，避免 PowerShell foreach 产生未释放的 COM IEnumerator）
$STORY_TYPES = @(
    @{ Id = 1;  Name = "MainText" },
    @{ Id = 2;  Name = "Footnotes" },
    @{ Id = 3;  Name = "Endnotes" },
    @{ Id = 4;  Name = "Comments" },
    @{ Id = 5;  Name = "TextFrame" },
    @{ Id = 6;  Name = "EvenPagesHeader" },
    @{ Id = 7;  Name = "PrimaryHeader" },
    @{ Id = 8;  Name = "EvenPagesFooter" },
    @{ Id = 9;  Name = "PrimaryFooter" },
    @{ Id = 10; Name = "FirstPageHeader" },
    @{ Id = 11; Name = "FirstPageFooter" }
)

$HF_INDICES = @(
    @{ Id = 1; Name = "Primary" },
    @{ Id = 2; Name = "FirstPage" },
    @{ Id = 3; Name = "EvenPages" }
)

function Assert-NotDirectory([string]$PathValue, [string]$ParamName) {
    if ([string]::IsNullOrWhiteSpace($PathValue)) { return }
    if ($PathValue.EndsWith('\') -or $PathValue.EndsWith('/')) {
        throw "$ParamName 指向目录路径而非文件: $PathValue"
    }
    if (Test-Path -LiteralPath $PathValue -PathType Container) {
        throw "$ParamName 指向已存在的目录而非文件: $PathValue"
    }
}

function Resolve-FullPath([string]$PathValue, [switch]$MustExist, [string]$ParamName = "Path") {
    Assert-NotDirectory -PathValue $PathValue -ParamName $ParamName
    if ($MustExist) {
        if (-not (Test-Path -LiteralPath $PathValue -PathType Leaf)) {
            throw "$ParamName 文件不存在: $PathValue"
        }
        return (Resolve-Path -LiteralPath $PathValue).Path
    }
    $full = [System.IO.Path]::GetFullPath($PathValue)
    Assert-NotDirectory -PathValue $full -ParamName $ParamName
    if (Test-Path -LiteralPath $full -PathType Leaf) {
        return (Resolve-Path -LiteralPath $full).Path
    }
    return $full
}

function Test-SameFileIdentity([string]$PathA, [string]$PathB) {
    if ([string]::IsNullOrWhiteSpace($PathA) -or [string]::IsNullOrWhiteSpace($PathB)) {
        return $false
    }
    $fullA = [System.IO.Path]::GetFullPath($PathA).TrimEnd('\', '/')
    $fullB = [System.IO.Path]::GetFullPath($PathB).TrimEnd('\', '/')
    if ($fullA.Equals($fullB, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }
    if ((Test-Path -LiteralPath $fullA -PathType Leaf) -and (Test-Path -LiteralPath $fullB -PathType Leaf)) {
        try {
            $itemA = Get-Item -LiteralPath $fullA -Force
            $itemB = Get-Item -LiteralPath $fullB -Force
            if ($itemA.FullName.Equals($itemB.FullName, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $true
            }
        } catch {}
    }
    return $false
}

function Reserve-UniqueFilePath {
    param(
        [string]$Directory,
        [string]$BaseStem,
        [string]$Extension,
        [string[]]$GuardPaths = @()
    )
    if (-not (Test-Path -LiteralPath $Directory)) {
        $null = New-Item -ItemType Directory -Path $Directory -Force
    }
    for ($n = 1; $n -le 10000; $n++) {
        $name = if ($n -eq 1) { "{0}{1}" -f $BaseStem, $Extension } else { "{0}_v{1}{2}" -f $BaseStem, $n, $Extension }
        $candidate = Join-Path $Directory $name
        $collides = $false
        foreach ($gp in $GuardPaths) {
            if (-not [string]::IsNullOrWhiteSpace($gp) -and (Test-SameFileIdentity $candidate $gp)) {
                $collides = $true
                break
            }
        }
        if ($collides -or (Test-Path -LiteralPath $candidate)) {
            continue
        }
        try {
            $fs = [System.IO.File]::Open(
                $candidate,
                [System.IO.FileMode]::CreateNew,
                [System.IO.FileAccess]::Write,
                [System.IO.FileShare]::None
            )
            $fs.Close()
            $fs.Dispose()
            return $candidate
        } catch [System.IO.IOException] {
            if (Test-Path -LiteralPath $candidate) { continue }
            throw
        }
    }
    throw "无法在目录 '$Directory' 中为 '$BaseStem$Extension' 预留唯一递增输出路径。"
}

function New-SiblingTempPath([string]$TargetPath, [string]$Kind, [string]$ForceExt = "") {
    $dir  = [System.IO.Path]::GetDirectoryName($TargetPath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($TargetPath)
    $ext  = if ($ForceExt) { $ForceExt } else { [System.IO.Path]::GetExtension($TargetPath) }
    $token = [Guid]::NewGuid().ToString("N").Substring(0, 8)
    return Join-Path $dir (".{0}.{1}_{2}{3}" -f $stem, $Kind, $token, $ext)
}

function Remove-FileWithRetry([string]$FilePath) {
    if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        return $true
    }
    for ($i = 0; $i -lt 6; $i++) {
        try {
            Remove-Item -LiteralPath $FilePath -Force
            return $true
        } catch {
            Start-Sleep -Milliseconds 150
        }
    }
    return $false
}

function Restore-BackupWithRetry([string]$BackupPath, [string]$DestPath) {
    if ([string]::IsNullOrWhiteSpace($BackupPath) -or -not (Test-Path -LiteralPath $BackupPath -PathType Leaf)) {
        return [PSCustomObject]@{ Restored = $true; LastError = "" }
    }
    $lastErr = ""
    for ($i = 0; $i -lt 6; $i++) {
        try {
            if (Test-Path -LiteralPath $DestPath -PathType Leaf) {
                Remove-Item -LiteralPath $DestPath -Force
            }
            Move-Item -LiteralPath $BackupPath -Destination $DestPath -Force
            return [PSCustomObject]@{ Restored = $true; LastError = "" }
        } catch {
            $lastErr = $_.Exception.Message
            Start-Sleep -Milliseconds 200
        }
    }
    return [PSCustomObject]@{ Restored = $false; LastError = $lastErr }
}

function Get-WinwordProcessMap {
    # 建立 PID -> CommandLine 映射，以便精准区分 COM 启动的 (-Embedding) 实例与用户打开的桌面 Word 窗口
    $map = @{}
    try {
        foreach ($p in @(Get-CimInstance -ClassName Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction Stop)) {
            $map[[int]$p.ProcessId] = [string]$p.CommandLine
        }
        return $map
    } catch {
        try {
            foreach ($p in @(Get-WmiObject -Class Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction Stop)) {
                $map[[int]$p.ProcessId] = [string]$p.CommandLine
            }
            return $map
        } catch {
            foreach ($p in @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue)) {
                $map[[int]$p.Id] = $null
            }
            return $map
        }
    }
}

function Release-ComRef([ref]$ComObj) {
    if ($null -ne $ComObj.Value) {
        try {
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($ComObj.Value)) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObj.Value)
            }
        } catch {}
        $ComObj.Value = $null
    }
}

function Assert-ValidExportedPdf([string]$PdfFile) {
    if (-not (Test-Path -LiteralPath $PdfFile -PathType Leaf)) {
        throw "Word COM ExportAsFixedFormat 未生成目标 PDF 文件。"
    }
    $item = Get-Item -LiteralPath $PdfFile
    if ($item.Length -lt 128) {
        throw "导出的 PDF 文件异常过小 ($($item.Length) bytes)。"
    }
    $fs = [System.IO.File]::OpenRead($PdfFile)
    try {
        $buf = New-Object byte[] ([math]::Min(1024, [int]$item.Length))
        [void]$fs.Read($buf, 0, $buf.Length)
        $hdr = [System.Text.Encoding]::ASCII.GetString($buf)
        if (-not $hdr.Contains("%PDF-")) {
            throw "导出的文件缺少合法的 %PDF- 头部。"
        }
    } finally {
        $fs.Close()
    }
}

function Invoke-UpdateFieldsOnObject {
    param(
        $ParentObj,
        [string]$Location,
        [System.Collections.Generic.List[object]]$ErrorList
    )
    $fields = $null
    try {
        $fields = $ParentObj.Fields
        if ($null -eq $fields) { return }
        $rc = [int]$fields.Update()
        if ($rc -ne 0) {
            $codeText = ""
            $resultText = ""
            $badField = $null
            $codeRange = $null
            $resRange = $null
            try {
                if ($rc -ge 1 -and $rc -le [int]$fields.Count) {
                    $badField = $fields.Item($rc)
                    $codeRange = $badField.Code
                    $resRange = $badField.Result
                    if ($null -ne $codeRange) { $codeText = ([string]$codeRange.Text).Trim() }
                    if ($null -ne $resRange)  { $resultText = ([string]$resRange.Text).Trim() }
                }
            } catch {} finally {
                Release-ComRef ([ref]$resRange)
                Release-ComRef ([ref]$codeRange)
                Release-ComRef ([ref]$badField)
            }
            $ErrorList.Add([PSCustomObject][ordered]@{
                location          = $Location
                first_error_index = $rc
                field_code        = $codeText
                field_result      = $resultText
            })
        }
    } finally {
        Release-ComRef ([ref]$fields)
    }
}

# ==============================================================================
# 第一阶段：纯参数校验与防覆盖门禁（在所有检查通过前绝不创建任何文件或目录）
# ==============================================================================

$resolvedInput = Resolve-FullPath -PathValue $InputPath -MustExist -ParamName "-InputPath"
$extLower = [System.IO.Path]::GetExtension($resolvedInput).ToLowerInvariant()
if ($extLower -notin @(".docx", ".doc", ".docm")) {
    throw "不支持的 Word 文件扩展名: $extLower（仅支持 .docx, .doc, .docm）"
}

$resolvedSrcPdf = ""
if (-not [string]::IsNullOrWhiteSpace($SourcePdfPath)) {
    $resolvedSrcPdf = Resolve-FullPath -PathValue $SourcePdfPath -ParamName "-SourcePdfPath"
}

$mutatesDoc = $effectiveAction -in @("UpdateFields", "UpdateAndExportPdf", "CopyTemplateStyles", "ConvertToTransitional")
$exportsPdf = $effectiveAction -in @("ExportPdf", "UpdateAndExportPdf")

$resolvedTemplate = ""
if ($effectiveAction -eq "CopyTemplateStyles") {
    if ([string]::IsNullOrWhiteSpace($TemplatePath)) {
        throw "-Action CopyTemplateStyles 必须提供 -TemplatePath 参数。"
    }
    $resolvedTemplate = Resolve-FullPath -PathValue $TemplatePath -MustExist -ParamName "-TemplatePath"
    $tplExt = [System.IO.Path]::GetExtension($resolvedTemplate).ToLowerInvariant()
    if ($tplExt -notin @(".docx", ".dotx", ".doc", ".dot", ".docm", ".dotm")) {
        throw "不支持的模板文件扩展名: $tplExt"
    }
}

if (-not $mutatesDoc) {
    if ($InPlace) {
        throw "-InPlace 仅适用于修改 Word 文档的操作，不能用于 -Action $Action。"
    }
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        throw "-OutputPath 不适用于 -Action $Action（请使用 -PdfPath）。"
    }
}

$workPath = $resolvedInput
$needDefaultDocReserve = $false
$defaultDocSuffix = ""
$defaultDocExt = ""

if ($mutatesDoc) {
    if ($InPlace) {
        if ($effectiveAction -eq "ConvertToTransitional") {
            throw "ConvertToTransitional 不允许使用 -InPlace，请输出到新的 .docx 副本。"
        }
        if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
            throw "不能同时指定 -InPlace 和 -OutputPath。"
        }
        if ($resolvedTemplate -and (Test-SameFileIdentity $resolvedInput $resolvedTemplate)) {
            throw "源文件保护触发：禁止原地修改模板文件 $resolvedTemplate"
        }
        $workPath = $resolvedInput
    } else {
        if ([string]::IsNullOrWhiteSpace($OutputPath)) {
            $needDefaultDocReserve = $true
            $defaultDocSuffix = switch ($effectiveAction) {
                "CopyTemplateStyles"    { "styled" }
                "ConvertToTransitional" { "transitional" }
                default                 { "updated" }
            }
            $defaultDocExt = if ($effectiveAction -eq "ConvertToTransitional") { ".docx" } else { $extLower }
        } else {
            $workPath = Resolve-FullPath -PathValue $OutputPath -ParamName "-OutputPath"
            $outExt = [System.IO.Path]::GetExtension($workPath).ToLowerInvariant()
            if ($effectiveAction -eq "ConvertToTransitional") {
                if ($outExt -ne ".docx") {
                    throw "ConvertToTransitional 的 OutputPath 必须以 .docx 结尾: $workPath"
                }
            } elseif ($outExt -ne $extLower) {
                throw "OutputPath 扩展名 '$outExt' 与 InputPath 扩展名 '$extLower' 不一致。"
            }
            if (Test-SameFileIdentity $workPath $resolvedInput) {
                throw "源文件保护触发：OutputPath 与 InputPath 指向同一文件（若需原地刷新工作副本请显式传 -InPlace）。"
            }
            if ($resolvedTemplate -and (Test-SameFileIdentity $workPath $resolvedTemplate)) {
                throw "模板保护触发：禁止覆盖 TemplatePath: $workPath"
            }
            if ($resolvedSrcPdf -and (Test-SameFileIdentity $workPath $resolvedSrcPdf)) {
                throw "源 PDF 保护触发：禁止覆盖 SourcePdfPath: $workPath"
            }
            if ((Test-Path -LiteralPath $workPath -PathType Leaf) -and (-not $Overwrite.IsPresent)) {
                throw "目标输出文件已存在（需传 -Overwrite 才允许覆盖，或省略 -OutputPath 以自动递增 _v2）: $workPath"
            }
        }
    }
}

$resolvedPdf = ""
$needDefaultPdfReserve = $false
if ($exportsPdf) {
    if ([string]::IsNullOrWhiteSpace($PdfPath)) {
        $needDefaultPdfReserve = $true
    } else {
        $resolvedPdf = Resolve-FullPath -PathValue $PdfPath -ParamName "-PdfPath"
        $pdfExt = [System.IO.Path]::GetExtension($resolvedPdf).ToLowerInvariant()
        if ($pdfExt -ne ".pdf") {
            throw "PdfPath 必须以 .pdf 结尾: $resolvedPdf"
        }
        if ((Test-SameFileIdentity $resolvedPdf $resolvedInput) -or
            ($resolvedTemplate -and (Test-SameFileIdentity $resolvedPdf $resolvedTemplate)) -or
            ($resolvedSrcPdf -and (Test-SameFileIdentity $resolvedPdf $resolvedSrcPdf)) -or
            (-not $needDefaultDocReserve -and (Test-SameFileIdentity $resolvedPdf $workPath))) {
            throw "源文件保护触发：禁止使用 PdfPath 覆盖输入 Word、模板或原始 SourcePdfPath: $resolvedPdf"
        }
        if ((Test-Path -LiteralPath $resolvedPdf -PathType Leaf) -and (-not $Overwrite.IsPresent)) {
            throw "目标 PDF 输出文件已存在（需传 -Overwrite 才允许覆盖，或省略 -PdfPath 以自动递增 _v2）: $resolvedPdf"
        }
    }
} elseif (-not [string]::IsNullOrWhiteSpace($PdfPath)) {
    throw "-PdfPath 仅在导出 PDF 操作中有效。"
}

# ==============================================================================
# 第二阶段：独立作用域 Word COM 会话函数（确保函数返回后全部局部 RCW 出栈可被 GC 回收）
# ==============================================================================

function Invoke-WordSession {
    param(
        [string]$SessionAction,
        [string]$SourcePath,
        [string]$TargetPath,
        [string]$TplPath,
        [string]$TargetPdf,
        [bool]$IsMutating,
        [System.Collections.IDictionary]$SummaryRef,
        [System.Collections.Generic.List[object]]$FieldErrList,
        [System.Collections.Generic.List[string]]$CleanupErrList
    )

    $preProcMap = Get-WinwordProcessMap
    $word = $null
    $docs = $null
    $doc  = $null
    $normalTpl = $null
    $spawnedPids = @()

    try {
        $word = New-Object -ComObject Word.Application
        $postProcMap = Get-WinwordProcessMap
        $newPids = @($postProcMap.Keys | Where-Object { -not $preProcMap.ContainsKey($_) })

        # 仅认领由 COM 启动（命令行含 -Embedding 或 -Automation）的 WINWORD.EXE 进程
        $comPids = New-Object 'System.Collections.Generic.List[int]'
        foreach ($npid in $newPids) {
            $cmdLine = $postProcMap[$npid]
            if ($null -eq $cmdLine) {
                if ($newPids.Count -eq 1) { $comPids.Add([int]$npid) }
            } elseif ($cmdLine -match '(?i)(?:^|\s)[-/](?:Embedding|Automation)(?:\s|$)') {
                $comPids.Add([int]$npid)
            }
        }
        $spawnedPids = $comPids.ToArray()

        $word.Visible = $false
        $word.DisplayAlerts = $wdAlertsNone
        $word.AutomationSecurity = $msoAutomationForceDisable

        $openPath = if ($SessionAction -eq "ConvertToTransitional") { $SourcePath } else { $TargetPath }
        $openReadOnly = ($SessionAction -in @("ExportPdf", "ConvertToTransitional"))

        $docs = $word.Documents
        $doc = $docs.Open($openPath, $false, $openReadOnly, $false)

        if ($SessionAction -eq "ConvertToTransitional") {
            $doc.SaveAs2($TargetPath, $wdFormatXMLDocument)
        }

        if ($SessionAction -eq "CopyTemplateStyles") {
            $doc.CopyStylesFromTemplate($TplPath)
        }

        if ($SessionAction -in @("UpdateFields", "UpdateAndExportPdf")) {
            Invoke-UpdateFieldsOnObject -ParentObj $doc -Location "Document.Fields" -ErrorList $FieldErrList

            $storyRanges = $null
            try {
                $storyRanges = $doc.StoryRanges
                foreach ($st in $STORY_TYPES) {
                    $range = $null
                    try { $range = $storyRanges.Item([int]$st.Id) } catch { $range = $null }
                    $guard = 0
                    while ($null -ne $range -and $guard -lt 200) {
                        Invoke-UpdateFieldsOnObject -ParentObj $range -Location ("StoryRange.{0}[{1}]" -f $st.Name, $guard) -ErrorList $FieldErrList
                        $SummaryRef.stories_walked++
                        $nextRange = $null
                        try { $nextRange = $range.NextStoryRange } catch { $nextRange = $null }
                        Release-ComRef ([ref]$range)
                        $range = $nextRange
                        $guard++
                    }
                    Release-ComRef ([ref]$range)
                }
            } finally {
                Release-ComRef ([ref]$storyRanges)
            }

            $sections = $null
            try {
                $sections = $doc.Sections
                $secCount = [int]$sections.Count
                for ($si = 1; $si -le $secCount; $si++) {
                    $sec = $null
                    $headers = $null
                    $footers = $null
                    try {
                        $sec = $sections.Item($si)
                        $headers = $sec.Headers
                        foreach ($hf in $HF_INDICES) {
                            $hdr = $null
                            $hdrRange = $null
                            try {
                                $hdr = $headers.Item([int]$hf.Id)
                                if ($hdr.Exists) {
                                    $hdrRange = $hdr.Range
                                    Invoke-UpdateFieldsOnObject -ParentObj $hdrRange -Location ("Section[{0}].Header.{1}" -f $si, $hf.Name) -ErrorList $FieldErrList
                                }
                            } finally {
                                Release-ComRef ([ref]$hdrRange)
                                Release-ComRef ([ref]$hdr)
                            }
                        }

                        $footers = $sec.Footers
                        foreach ($hf in $HF_INDICES) {
                            $ftr = $null
                            $ftrRange = $null
                            try {
                                $ftr = $footers.Item([int]$hf.Id)
                                if ($ftr.Exists) {
                                    $ftrRange = $ftr.Range
                                    Invoke-UpdateFieldsOnObject -ParentObj $ftrRange -Location ("Section[{0}].Footer.{1}" -f $si, $hf.Name) -ErrorList $FieldErrList
                                }
                            } finally {
                                Release-ComRef ([ref]$ftrRange)
                                Release-ComRef ([ref]$ftr)
                            }
                        }
                    } finally {
                        Release-ComRef ([ref]$footers)
                        Release-ComRef ([ref]$headers)
                        Release-ComRef ([ref]$sec)
                    }
                }
            } finally {
                Release-ComRef ([ref]$sections)
            }

            $tocs = $null
            try {
                $tocs = $doc.TablesOfContents
                $tocCount = [int]$tocs.Count
                for ($ti = 1; $ti -le $tocCount; $ti++) {
                    $toc = $null
                    try {
                        $toc = $tocs.Item($ti)
                        $toc.Update()
                        $SummaryRef.tocs_updated++
                    } finally {
                        Release-ComRef ([ref]$toc)
                    }
                }
            } finally {
                Release-ComRef ([ref]$tocs)
            }

            $tofs = $null
            try {
                $tofs = $doc.TablesOfFigures
                $tofCount = [int]$tofs.Count
                for ($fi = 1; $fi -le $tofCount; $fi++) {
                    $tof = $null
                    try {
                        $tof = $tofs.Item($fi)
                        $tof.Update()
                        $SummaryRef.tofs_updated++
                    } finally {
                        Release-ComRef ([ref]$tof)
                    }
                }
            } finally {
                Release-ComRef ([ref]$tofs)
            }

            $doc.Repaginate()
        }

        if ($IsMutating -and $SessionAction -ne "ConvertToTransitional") {
            $doc.Save()
        }

        if ($SessionAction -in @("ExportPdf", "UpdateAndExportPdf")) {
            $doc.ExportAsFixedFormat(
                $TargetPdf,
                $wdExportFormatPDF,
                $false,
                $wdExportOptimizeForPrint,
                $wdExportAllDocument,
                1, 1,
                $wdExportDocumentContent,
                $false,
                $true,
                $wdExportCreateHeadingBkmks
            )
        }
    } finally {
        if ($null -ne $doc) {
            try { $saveOpt = $wdDoNotSaveChanges; $doc.Close([ref]$saveOpt) } catch {
                try { $doc.Close($wdDoNotSaveChanges) } catch {
                    $CleanupErrList.Add("doc.Close failed: $($_.Exception.Message)")
                }
            }
            Release-ComRef ([ref]$doc)
        }
        Release-ComRef ([ref]$docs)
        if ($null -ne $word) {
            try {
                $normalTpl = $word.NormalTemplate
                if ($null -ne $normalTpl) { $normalTpl.Saved = $true }
            } catch {} finally {
                Release-ComRef ([ref]$normalTpl)
            }
            try { $quitOpt = $wdDoNotSaveChanges; $word.Quit([ref]$quitOpt) } catch {
                try { $word.Quit($wdDoNotSaveChanges) } catch {
                    $CleanupErrList.Add("word.Quit failed: $($_.Exception.Message)")
                }
            }
            Release-ComRef ([ref]$word)
        }
    }

    return $spawnedPids
}

# ==============================================================================
# 第三阶段：事务工作区准备、COM 调用、出栈后 GC 进程回收与原子提交
# ==============================================================================

$useManagedWork = ($mutatesDoc -and -not $InPlace)
$rollbackInPlaceOnPdfFail = ($InPlace -and $exportsPdf)

$fieldErrors   = New-Object 'System.Collections.Generic.List[object]'
$cleanupErrors = New-Object 'System.Collections.Generic.List[string]'
$warningsList  = New-Object 'System.Collections.Generic.List[string]'

$reservedDefaultDoc = $false
$reservedDefaultPdf = $false
$stagePdfPath = ""
$backupDocPath = ""
$backupPdfPath = ""
$backupTaken = $false
$backupPdfTaken = $false
$workPlaced = $false
$committedAll = $false

try {
    $guardList = @($resolvedInput, $resolvedTemplate, $resolvedSrcPdf)

    if ($needDefaultDocReserve) {
        $inDir = [System.IO.Path]::GetDirectoryName($resolvedInput)
        $inStem = [System.IO.Path]::GetFileNameWithoutExtension($resolvedInput)
        $workPath = Reserve-UniqueFilePath -Directory $inDir -BaseStem ("{0}_{1}" -f $inStem, $defaultDocSuffix) -Extension $defaultDocExt -GuardPaths $guardList
        $reservedDefaultDoc = $true
    }

    if ($exportsPdf) {
        if ($needDefaultPdfReserve) {
            $pdfBase = if ($mutatesDoc) { $workPath } else { $resolvedInput }
            $pdfDir = [System.IO.Path]::GetDirectoryName($pdfBase)
            $pdfStem = [System.IO.Path]::GetFileNameWithoutExtension($pdfBase)
            # 兼容 DocxToPdf 默认命名（若与 SourcePdfPath 同名则自动避让或追加 _exported / _v2）
            $baseForPdf = if ($isBridgeAlias) { "{0}_exported" -f $pdfStem } else { $pdfStem }
            $resolvedPdf = Reserve-UniqueFilePath -Directory $pdfDir -BaseStem $baseForPdf -Extension ".pdf" -GuardPaths ($guardList + @($workPath))
            $reservedDefaultPdf = $true
        } else {
            $pdfDir = [System.IO.Path]::GetDirectoryName($resolvedPdf)
            if (-not (Test-Path -LiteralPath $pdfDir)) {
                $null = New-Item -ItemType Directory -Path $pdfDir -Force
            }
        }
        $stagePdfPath = New-SiblingTempPath -TargetPath $resolvedPdf -Kind "tmp" -ForceExt ".pdf"
    }

    if ($useManagedWork) {
        if (-not $reservedDefaultDoc) {
            $outDir = [System.IO.Path]::GetDirectoryName($workPath)
            if (-not (Test-Path -LiteralPath $outDir)) {
                $null = New-Item -ItemType Directory -Path $outDir -Force
            }
            if (Test-Path -LiteralPath $workPath -PathType Leaf) {
                $backupDocPath = New-SiblingTempPath -TargetPath $workPath -Kind "bak"
                Move-Item -LiteralPath $workPath -Destination $backupDocPath -Force
                $backupTaken = $true
            }
        }
        if ($effectiveAction -ne "ConvertToTransitional") {
            Copy-Item -LiteralPath $resolvedInput -Destination $workPath -Force
        }
        $workPlaced = $true
    } elseif ($rollbackInPlaceOnPdfFail) {
        $backupDocPath = New-SiblingTempPath -TargetPath $workPath -Kind "bak"
        Copy-Item -LiteralPath $workPath -Destination $backupDocPath -Force
        $backupTaken = $true
        $workPlaced = $true
    }

    $summary = [ordered]@{
        status                   = "PASS"
        action                   = $Action
        effective_action         = $effectiveAction
        input                    = $resolvedInput
        source_pdf_guarded       = if ($resolvedSrcPdf) { $resolvedSrcPdf } else { $null }
        output_docx              = if ($mutatesDoc) { $workPath } else { $null }
        output_pdf               = if ($exportsPdf) { $resolvedPdf } else { $null }
        output                   = if ($exportsPdf -and -not $mutatesDoc) { $resolvedPdf } else { $workPath }
        pdf_verified             = $false
        size_kb                  = $null
        tocs_updated             = 0
        tofs_updated             = 0
        stories_walked           = 0
        spawned_word_pids        = @()
        force_terminated_pids    = @()
        com_process_exited       = $true
        warnings                 = @()
        field_update_errors      = @()
        cleanup_errors           = @()
    }

    $spawned = @(Invoke-WordSession `
        -SessionAction $effectiveAction `
        -SourcePath $resolvedInput `
        -TargetPath $workPath `
        -TplPath $resolvedTemplate `
        -TargetPdf $stagePdfPath `
        -IsMutating $mutatesDoc `
        -SummaryRef $summary `
        -FieldErrList $fieldErrors `
        -CleanupErrList $cleanupErrors)

    $summary.spawned_word_pids = $spawned

    # 关键修复：在 Invoke-WordSession 返回出栈后执行双轮 GC，确保所有隐式栈帧 RCW 全部终结释放
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # 等待本会话启动的 -Embedding WINWORD.EXE 自然退出（最长 10 秒）；若因插件滞留则精准终结该后台自动化 PID，不误毁已导出的成果
    $forceKilled = New-Object 'System.Collections.Generic.List[int]'
    $stillLingering = New-Object 'System.Collections.Generic.List[int]'
    foreach ($procId in $spawned) {
        if ($null -eq $procId -or $procId -le 0) { continue }
        $exited = $false
        for ($attempt = 0; $attempt -lt 40; $attempt++) {
            $proc = Get-Process -Id $procId -ErrorAction SilentlyContinue
            if ($null -eq $proc -or $proc.HasExited) {
                $exited = $true
                break
            }
            Start-Sleep -Milliseconds 250
        }
        if (-not $exited) {
            try {
                Stop-Process -Id $procId -Force -ErrorAction Stop
                Start-Sleep -Milliseconds 200
                $forceKilled.Add([int]$procId)
                $warningsList.Add("COM automation WINWORD.EXE (-Embedding PID=$procId) lingered due to an add-in after Quit() and was safely terminated.")
            } catch {
                $stillLingering.Add([int]$procId)
                $cleanupErrors.Add("Failed to terminate lingering COM WINWORD.EXE (PID=$procId): $($_.Exception.Message)")
            }
        }
    }

    $summary.force_terminated_pids = $forceKilled.ToArray()
    $summary.com_process_exited = ($stillLingering.Count -eq 0)
    $summary.field_update_errors = $fieldErrors.ToArray()
    $summary.cleanup_errors = $cleanupErrors.ToArray()
    $summary.warnings = $warningsList.ToArray()

    # 若存在断链交叉引用或真正的 doc.Close/Quit 异常，则中止并触发回滚
    if ($fieldErrors.Count -gt 0 -or $cleanupErrors.Count -gt 0) {
        $summary.status = "FAIL"
        $summary.failure_reason = if ($fieldErrors.Count -gt 0) { "field_update_failed" } else { "cleanup_failed" }
        if ($useManagedWork) { $summary.output_docx = $null }
        if ($exportsPdf) { $summary.output_pdf = $null }
        if ($InPlace -and -not $exportsPdf) {
            $committedAll = $true
        }
        $summary | ConvertTo-Json -Depth 5
        exit 3
    }

    # 校验并原子提交导出的 PDF
    if ($exportsPdf) {
        Assert-ValidExportedPdf -PdfFile $stagePdfPath
        if (-not $reservedDefaultPdf -and (Test-Path -LiteralPath $resolvedPdf -PathType Leaf)) {
            $backupPdfPath = New-SiblingTempPath -TargetPath $resolvedPdf -Kind "bakpdf" -ForceExt ".pdf"
            Move-Item -LiteralPath $resolvedPdf -Destination $backupPdfPath -Force
            $backupPdfTaken = $true
        }
        Move-Item -LiteralPath $stagePdfPath -Destination $resolvedPdf -Force
        $summary.pdf_verified = $true
        $summary.size_kb = [math]::Round((Get-Item -LiteralPath $resolvedPdf).Length / 1KB, 1)
    } elseif ($mutatesDoc -and (Test-Path -LiteralPath $workPath -PathType Leaf)) {
        $summary.size_kb = [math]::Round((Get-Item -LiteralPath $workPath).Length / 1KB, 1)
    }

    $committedAll = $true
    if ($backupDocPath) { $null = Remove-FileWithRetry -FilePath $backupDocPath }
    if ($backupPdfPath) { $null = Remove-FileWithRetry -FilePath $backupPdfPath }

    if ($warningsList.Count -gt 0) {
        $summary.status = "WARN"
    }
    $summary | ConvertTo-Json -Depth 5
    exit 0
}
finally {
    if (-not $committedAll) {
        if ($backupTaken -and $backupDocPath) {
            $restoreRes = Restore-BackupWithRetry -BackupPath $backupDocPath -DestPath $workPath
            if (-not $restoreRes.Restored) {
                [Console]::Error.WriteLine(
                    "CRITICAL ROLLBACK ERROR: 无法从备份 '$backupDocPath' 恢复原文件 '$workPath'，请手动将备份移回。原因: $($restoreRes.LastError)"
                )
            }
        } elseif (($workPlaced -or $reservedDefaultDoc) -and $useManagedWork) {
            $null = Remove-FileWithRetry -FilePath $workPath
        }
        if ($backupPdfTaken -and $backupPdfPath) {
            $null = Restore-BackupWithRetry -BackupPath $backupPdfPath -DestPath $resolvedPdf
        } elseif ($reservedDefaultPdf -and $resolvedPdf) {
            $null = Remove-FileWithRetry -FilePath $resolvedPdf
        }
        if ($stagePdfPath) {
            $null = Remove-FileWithRetry -FilePath $stagePdfPath
        }
    }
}
