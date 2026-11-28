param([string]$Path, [string]$FigDir)
$ErrorActionPreference = "Stop"
function Retry([scriptblock]$b) {
    for ($k = 0; $k -lt 120; $k++) {
        try { return & $b } catch {
            if ($_.Exception.Message -match "RPC_E_CALL_REJECTED|0x80010001|0x8001010A") { Start-Sleep -Milliseconds 500 } else { throw }
        }
    }
    throw "Excel ocupado demasiado tiempo"
}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = Retry { $xl.Workbooks.Open($Path) }
    Retry { $xl.CalculateFull() } | Out-Null
    for ($k = 0; $k -lt 240; $k++) { $st = Retry { $xl.CalculationState }; if ($st -eq 0) { break }; Start-Sleep -Milliseconds 500 }
    Retry { $wb.Save() } | Out-Null
    if ($FigDir) {
        New-Item -ItemType Directory -Force -Path $FigDir | Out-Null
        $ws = Retry { $wb.Worksheets.Item("GRAFICOS") }
        Retry { $ws.Activate() } | Out-Null
        $n = Retry { $ws.ChartObjects().Count }
        for ($i = 1; $i -le $n; $i++) {
            $co = Retry { $ws.ChartObjects($i) }
            $f = Join-Path $FigDir ("excel_grafico_{0}.png" -f $i)
            Retry { $co.Width = $co.Width * 1.6; $co.Height = $co.Height * 1.6 } | Out-Null
            Retry { $co.Chart.HasTitle = $false } | Out-Null
            Retry { $co.Chart.ChartArea.Font.Size = 15 } | Out-Null
            for ($t = 0; $t -lt 20; $t++) {
                Retry { $co.Activate() } | Out-Null
                Retry { $co.Chart.Refresh() } | Out-Null
                Start-Sleep -Milliseconds 400
                Retry { $co.Chart.Export($f) } | Out-Null
                if ((Test-Path $f) -and ((Get-Item $f).Length -gt 0)) { break }
            }
            Write-Output ("exported " + $f)
        }
    }
    $ctl = Retry { $wb.Worksheets.Item("CONTROL") }
    $used = Retry { $ctl.UsedRange.Rows.Count }
    for ($r = 4; $r -le $used + 2; $r++) {
        $lab = Retry { $ctl.Cells.Item($r, 2).Text }
        if ($lab) { $v = Retry { $ctl.Cells.Item($r, 5).Text }; $c = Retry { $ctl.Cells.Item($r, 3).Text }; Write-Output ("CTL {0}: {1} | {2} | {3}" -f $r, $v, $c, $lab) }
    }
    Retry { $wb.Close($false) } | Out-Null
} finally {
    $xl.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
