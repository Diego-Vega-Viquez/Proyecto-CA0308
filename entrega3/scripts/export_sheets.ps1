param([string]$Path, [string]$OutDir)
$ErrorActionPreference = "Stop"
function Retry([scriptblock]$b) {
    for ($k = 0; $k -lt 120; $k++) {
        try { return & $b } catch {
            if ($_.Exception.Message -match "RPC_E_CALL_REJECTED|0x80010001|0x8001010A") { Start-Sleep -Milliseconds 500 } else { throw }
        }
    }
    throw "Excel ocupado"
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$targets = @(
    @("README", "A1:F45"), @("PARAMETROS", "A1:F62"), @("DATOS_REALES", "A1:R30"), @("EXPOSICION", "A1:K55"),
    @("COBERTURAS", "A1:I82"), @("VOLATILIDAD", "A1:K82"), @("LIQUIDEZ", "A1:I68"), @("CEZ_REAL", "A1:P92"),
    @("COMPARACION", "A1:G14"), @("FUENTES", "A1:G35"), @("CONTROL", "A1:E46")
)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = Retry { $xl.Workbooks.Open($Path, 0, $true) }
    foreach ($t in $targets) {
        $ws = Retry { $wb.Worksheets.Item($t[0]) }
        Retry { $ws.PageSetup.PrintArea = $t[1] } | Out-Null
        Retry { $ws.PageSetup.Orientation = 2 } | Out-Null
        Retry { $ws.PageSetup.Zoom = $false } | Out-Null
        Retry { $ws.PageSetup.FitToPagesWide = 1 } | Out-Null
        Retry { $ws.PageSetup.FitToPagesTall = $false } | Out-Null
        $f = Join-Path $OutDir ($t[0] + ".pdf")
        Retry { $ws.ExportAsFixedFormat(0, $f) } | Out-Null
        Write-Output ("exported " + $f)
    }
    Retry { $wb.Close($false) } | Out-Null
} finally {
    $xl.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
