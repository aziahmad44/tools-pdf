# Ekspor satu dokumen ke PDF memakai Microsoft Office. Dipanggil oleh msoffice.py.
# Dokumen dibuka hanya-baca dengan makro dimatikan. Jendela Office milik pengguna tidak ditutup.
param(
    [Parameter(Mandatory)][ValidateSet("word", "excel", "powerpoint")][string]$Kind,
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Target,
    [Parameter(Mandatory)][string]$PidFile
)
$ErrorActionPreference = "Stop"
$processName = @{ word = "WINWORD"; excel = "EXCEL"; powerpoint = "POWERPNT" }[$Kind]
$progId = @{ word = "Word.Application"; excel = "Excel.Application"; powerpoint = "PowerPoint.Application" }[$Kind]
# Password asal-asalan: file terkunci langsung gagal, bukan memunculkan dialog yang menggantung.
$noPassword = "tools-pdf-tanpa-password"

$before = @(Get-Process -Name $processName -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$app = $null
$document = $null
$quit = $false
$started = @()
try {
    $app = New-Object -ComObject $progId
    $started = @(Get-Process -Name $processName -ErrorAction SilentlyContinue |
        Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
    # Dicatat supaya proses ini bisa dihentikan bila konversi macet.
    Set-Content -LiteralPath $PidFile -Value ($started -join "`n") -Encoding ascii

    $previousSecurity = $app.AutomationSecurity
    $app.AutomationSecurity = 3    # makro dimatikan

    if ($Kind -eq "word") {
        $app.Visible = $false
        $app.DisplayAlerts = 0
        $document = $app.Documents.Open($Source, $false, $true, $false, $noPassword)
        # 17 = PDF, 0 = mutu cetak, 1 = bookmark dari judul
        $document.ExportAsFixedFormat($Target, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1)
    }
    elseif ($Kind -eq "excel") {
        $app.Visible = $false
        $app.DisplayAlerts = $false
        $app.AskToUpdateLinks = $false
        $document = $app.Workbooks.Open($Source, 0, $true, [Type]::Missing, $noPassword)
        $document.ExportAsFixedFormat(0, $Target, 0)
    }
    else {
        # ReadOnly, tanpa judul baru, tanpa jendela.
        $document = $app.Presentations.Open($Source, -1, 0, 0)
        $document.SaveAs($Target, 32)
    }
}
finally {
    if ($null -ne $document) {
        try { if ($Kind -eq "powerpoint") { $document.Close() } else { $document.Close($false) } } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
    }
    if ($null -ne $app) {
        try {
            if ($null -ne $previousSecurity) { $app.AutomationSecurity = $previousSecurity }
            $open = switch ($Kind) {
                "word" { $app.Documents.Count }
                "excel" { $app.Workbooks.Count }
                "powerpoint" { $app.Presentations.Count }
            }
            # PowerPoint hanya punya satu proses: jangan ditutup bila sudah berjalan sebelumnya.
            if ($open -eq 0 -and ($Kind -ne "powerpoint" -or $before.Count -eq 0)) {
                $app.Quit()
                $quit = $true
            }
        } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($quit) {
        foreach ($id in $started) {
            $process = Get-Process -Id $id -ErrorAction SilentlyContinue
            if ($process -and -not $process.WaitForExit(8000) -and $process.MainWindowHandle -eq 0) {
                Stop-Process -Id $id -Force -Confirm:$false -ErrorAction SilentlyContinue
            }
        }
    }
}
