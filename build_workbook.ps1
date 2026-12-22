param(
    [string]$OutputPath = (Join-Path $PSScriptRoot 'Excel Pixel Animation V1.0.xlsm')
)

$ErrorActionPreference = 'Stop'
$projectRoot = (Resolve-Path -LiteralPath $PSScriptRoot).Path
$vbaRoot = Join-Path $projectRoot 'vba'
$moduleFiles = @(
    'modCanvas.bas',
    'modRender.bas',
    'modPlayer.bas',
    'modSettings.bas',
    'modLauncher.bas',
    'modUI.bas'
)

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1

    $workbook = $excel.Workbooks.Add()
    while ($workbook.Worksheets.Count -lt 4) {
        [void]$workbook.Worksheets.Add([System.Type]::Missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    }
    while ($workbook.Worksheets.Count -gt 4) {
        $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete()
    }

    $sheetNames = @('Home', 'Canvas', 'FrameData', 'Config')
    for ($index = 1; $index -le 4; $index++) {
        $workbook.Worksheets.Item($index).Name = $sheetNames[$index - 1]
    }

    foreach ($moduleFile in $moduleFiles) {
        $modulePath = Join-Path $vbaRoot $moduleFile
        if (-not (Test-Path -LiteralPath $modulePath)) {
            throw "Missing VBA module: $modulePath"
        }
        [void]$workbook.VBProject.VBComponents.Import($modulePath)
    }

    $thisWorkbookCode = Get-Content -LiteralPath (Join-Path $vbaRoot 'ThisWorkbook.cls') -Raw
    $codeModule = $workbook.VBProject.VBComponents.Item('ThisWorkbook').CodeModule
    if ($codeModule.CountOfLines -gt 0) {
        $codeModule.DeleteLines(1, $codeModule.CountOfLines)
    }
    $codeModule.AddFromString($thisWorkbookCode)

    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $workbook.SaveAs($resolvedOutput, 52)
    $excel.EnableEvents = $true

    $excel.Run("'" + $workbook.Name + "'!CreateHomeUI")
    $excel.Run("'" + $workbook.Name + "'!CreateConfigUI")
    $excel.Run("'" + $workbook.Name + "'!CreateCanvas", 64, 36)
    $workbook.Worksheets.Item('FrameData').Visible = 2
    $excel.Run("'" + $workbook.Name + "'!GoHome")
    $workbook.Save()
    Write-Output "Created: $resolvedOutput"
}
finally {
    if ($null -ne $workbook) {
        $workbook.Close($true)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    if ($null -ne $excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
