# Windows PowerShell 5.1+: optional packaging in user's Excel.
# Does not change macro/security settings. Manual import is the fallback.
[CmdletBinding()]
param(
    [string]$Template = "",
    [string]$Output = ""
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not $Template) {
    $files = @(Get-ChildItem -LiteralPath $root -Filter '*.xlsx' -File)
    if ($files.Count -ne 1) { throw 'Specify -Template with the workbook path.' }
    $Template = $files[0].FullName
}
$Template = (Resolve-Path -LiteralPath $Template).Path
if (-not $Output) { $Output = Join-Path $root 'CAD-Layout-Manager.xlsm' }
$Output = [System.IO.Path]::GetFullPath($Output)
if (Test-Path -LiteralPath $Output) { throw 'Output already exists. Choose a different path.' }
$source = Join-Path $root 'src\CadLayoutManager.bas'
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    # Disable all macros while opening input; source module is only imported, never auto-executed.
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($Template, 0, $false)
    try {
        $null = $book.VBProject.VBComponents.Import($source)
    } catch {
        throw "Cannot import source through VBProject. Do NOT weaken global macro security. Save as .xlsm and import the .bas in Excel's VBA editor manually. $($_.Exception.Message)"
    }
    $book.SaveAs($Output, 52)
    Write-Output "Built: $Output"
    Write-Output 'Open the reviewed workbook, then run InstallButtons or the entry-point macros from Alt+F8.'
} finally {
    if ($null -ne $book) { $book.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    if ($null -ne $excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
