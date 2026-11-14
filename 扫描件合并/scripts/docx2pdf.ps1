# docx → PDF（Word COM，wdFormatPDF=17），并回报真实页数
# 用法：
#   powershell -ExecutionPolicy Bypass -File docx2pdf.ps1 -Docx "C:\a\b.docx"
#   powershell ... -Docx "C:\a\b.docx" -Pdf "C:\out\b.pdf"
# 说明：
#   * 只读打开（ReadOnly=$true），不改源文件。
#   * ComputeStatistics(2) 取页数 —— 用于核对文内「第X页 共N页」的 N。
#   * 本机 Word.Application 可能被 WPS 接管（Version 返回 12.0），SaveAs2/17 两者兼容。
param(
    [Parameter(Mandatory = $true)][string]$Docx,
    [string]$Pdf
)
if (-not (Test-Path -LiteralPath $Docx)) { throw "找不到文件：$Docx" }
if (-not $Pdf) { $Pdf = [System.IO.Path]::ChangeExtension($Docx, '.pdf') }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($Docx, $false, $true)
    $pages = $doc.ComputeStatistics(2)
    if (Test-Path -LiteralPath $Pdf) { Remove-Item -LiteralPath $Pdf -Force }
    $doc.SaveAs2($Pdf, 17)
    $doc.Close($false)
    [pscustomobject]@{ pdf = $Pdf; pages = $pages; word_version = $word.Version } |
        ConvertTo-Json -Compress
}
finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
