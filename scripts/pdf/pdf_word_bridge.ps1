<#
.SYNOPSIS
    轻量级 PDF-Word COM 导出兼容桥接器（单一事实来源委托至 ../word/word_com_ops.ps1）。

.DESCRIPTION
    为保持目录接口兼容性保留本入口，底层 100% 委托调用统一的 `scripts/word/word_com_ops.ps1`，
    彻底消除原 `pdf_word_bridge.ps1` 与 `word_com_ops.ps1` 两套导出脚本之间的代码重复、默认命名冲突与覆盖门禁差异。
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [string]$OutputPath = "",

    [string]$SourcePdfPath = "",

    [ValidateSet("DocxToPdf", "ExportPdf", "UpdateAndExportPdf")]
    [string]$Action = "DocxToPdf",

    [switch]$Overwrite
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$unifiedScript = Join-Path $PSScriptRoot "..\word\word_com_ops.ps1"
if (-not (Test-Path -LiteralPath $unifiedScript -PathType Leaf)) {
    throw "未找到统一 Word COM 脚本: $unifiedScript"
}
$resolvedUnified = (Resolve-Path -LiteralPath $unifiedScript).Path

$invokeArgs = @{
    InputPath = $InputPath
    Action    = $Action
}
if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $invokeArgs["PdfPath"] = $OutputPath
}
if (-not [string]::IsNullOrWhiteSpace($SourcePdfPath)) {
    $invokeArgs["SourcePdfPath"] = $SourcePdfPath
}
if ($Overwrite.IsPresent) {
    $invokeArgs["Overwrite"] = $true
}

& $resolvedUnified @invokeArgs
exit $LASTEXITCODE
