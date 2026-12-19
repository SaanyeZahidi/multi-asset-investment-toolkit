# Recalculate workbooks in Microsoft Excel so cached values are stored in the file
# (openpyxl writes formulas only). Usage: powershell -File scripts/recalc_excel.ps1 models/*.xlsx
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Paths)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    foreach ($p in $Paths) {
        foreach ($file in (Resolve-Path $p)) {
            $wb = $excel.Workbooks.Open($file.Path)
            $excel.CalculateFull()
            $errors = 0
            foreach ($ws in $wb.Worksheets) {
                $used = $ws.UsedRange
                foreach ($cell in $used.Cells) {
                    if ($cell.HasFormula -and ($cell.Text -match '^#')) {
                        Write-Output ("  ERROR {0}!{1}: {2}  {3}" -f $ws.Name, $cell.Address(0, 0), $cell.Text, $cell.Formula)
                        $errors++
                    }
                }
            }
            $wb.Worksheets.Item(1).Activate()
            $wb.Save()
            $wb.Close($false)
            Write-Output ("Recalculated {0} ({1} formula errors)" -f $file.Path, $errors)
        }
    }
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
