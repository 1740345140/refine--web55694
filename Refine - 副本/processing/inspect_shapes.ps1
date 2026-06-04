$ErrorActionPreference = "Stop"

$logPath = Join-Path (Get-Location) "inspect_shapes.log"
Set-Content -LiteralPath $logPath -Value "[start]"

function Write-Log {
    param([string]$Message)
    Add-Content -LiteralPath $logPath -Value $Message
}

function Invoke-ComCall {
    param(
        [scriptblock]$Action,
        [int]$Attempts = 10,
        [int]$DelayMs = 300
    )

    for ($try = 1; $try -le $Attempts; $try++) {
        try {
            return & $Action
        }
        catch [System.Runtime.InteropServices.COMException] {
            if ($try -eq $Attempts) {
                throw
            }

            Start-Sleep -Milliseconds $DelayMs
        }
    }
}

$path = Get-ChildItem -LiteralPath (Get-Location) -File |
    Where-Object { $_.Extension -eq ".xlsx" -and $_.Name.Length -eq 9 -and $_.Name -notmatch " " } |
    Select-Object -First 1 -ExpandProperty FullName

if (-not $path) {
    throw "Workbook not found."
}

$excel = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $workbook = Invoke-ComCall { $excel.Workbooks.Open($path) }

    foreach ($sheet in $workbook.Worksheets) {
        $used = $sheet.UsedRange
        Write-Log ("[Sheet] {0} Rows={1} Cols={2}" -f $sheet.Name, $used.Rows.Count, $used.Columns.Count)

        $matched = 0
        for ($i = 1; $i -le $sheet.Shapes.Count; $i++) {
            $shape = Invoke-ComCall { $sheet.Shapes.Item($i) }
            $cell = Invoke-ComCall { $shape.TopLeftCell }

            if ($cell.Column -in 3, 4) {
                $matched++
                Write-Log ("  Shape[{0}] Name={1}; Type={2}; Connector={3}; Row={4}; Col={5}; Left={6}; Top={7}; Width={8}; Height={9}" -f `
                    $i, $shape.Name, $shape.Type, $shape.Connector, $cell.Row, $cell.Column, `
                    [math]::Round($shape.Left, 2), [math]::Round($shape.Top, 2), `
                    [math]::Round($shape.Width, 2), [math]::Round($shape.Height, 2))
            }

            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shape)
        }

        Write-Log ("  Shapes in C/D by TopLeftCell: {0}" -f $matched)

        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet)
    }

    try {
        Invoke-ComCall { $workbook.Close($false) } | Out-Null
    }
    catch {
    }
}
catch {
    Write-Log ("[error] " + $_.Exception.Message)
}
finally {
    if ($workbook) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }

    if ($excel) {
        try {
            $excel.Quit()
        }
        catch {
        }

        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Get-Content -LiteralPath $logPath
