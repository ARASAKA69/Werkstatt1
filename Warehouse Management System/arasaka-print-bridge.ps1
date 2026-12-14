# ARASAKA PRINT BRIDGE v1.5
# Commands:
#   powershell -ExecutionPolicy Bypass -File .\arasaka-print-bridge.ps1
#   powershell -ExecutionPolicy Bypass -File .\arasaka-print-bridge.ps1 stop
#   powershell -ExecutionPolicy Bypass -File .\arasaka-print-bridge.ps1 restart
#   powershell -ExecutionPolicy Bypass -File .\arasaka-print-bridge.ps1 debug
#   powershell -ExecutionPolicy Bypass -File .\arasaka-print-bridge.ps1 install
#   powershell -ExecutionPolicy Bypass -File .\arasaka-print-bridge.ps1 uninstall
#
# Or just double-click: arasaka-print-bridge.bat

param([string]$Action)


if ((Get-ExecutionPolicy -Scope Process) -ne 'Bypass') {
    $scriptFile = $MyInvocation.MyCommand.Path
    if (-not $scriptFile) { $scriptFile = $PSCommandPath }
    $cmd = "Set-ExecutionPolicy Bypass -Scope Process -Force; & '$($scriptFile -replace "'","''")'"
    if ($Action) { $cmd += " '$Action'" }
    Start-Process powershell -ArgumentList "-NoExit", "-Command", $cmd
    exit 0
}

$Port = 9150
$BridgeUrl = "http://localhost:$Port"
$ScriptPath = $MyInvocation.MyCommand.Path
$ConfigFile = Join-Path $PSScriptRoot "arasaka-print-config.json"
$LogFile = Join-Path $PSScriptRoot "arasaka-print.log"
$TempDir = Join-Path $env:TEMP "arasaka-print"
$SumatraPath = Join-Path $env:LOCALAPPDATA "arasaka-tools\SumatraPDF.exe"
$StartupLink = Join-Path ([Environment]::GetFolderPath('Startup')) "ArasakaPrintBridge.lnk"

if ($Action) {
    switch ($Action.ToLower()) {
        "stop" {
            try {
                Invoke-RestMethod "$BridgeUrl/shutdown" -Method POST -TimeoutSec 3 | Out-Null
                Write-Host "Bridge stopped." -ForegroundColor Green
            } catch { Write-Host "Bridge not running." -ForegroundColor Yellow }
            exit 0
        }
        "restart" {
            try { Invoke-RestMethod "$BridgeUrl/shutdown" -Method POST -TimeoutSec 3 | Out-Null } catch { }
            Start-Sleep -Seconds 2
            $cmd = "Set-ExecutionPolicy Bypass -Scope Process -Force; & '$($ScriptPath -replace "'","''")'"
            Start-Process powershell -ArgumentList "-NoExit", "-Command", $cmd
            Write-Host "Bridge restarted." -ForegroundColor Green
            exit 0
        }
        "debug" {
            if (Test-Path $LogFile) {
                Get-Content $LogFile -Tail 50
            } else { Write-Host "No log file found." -ForegroundColor Yellow }
            exit 0
        }
        "install" {
            $ws = New-Object -ComObject WScript.Shell
            $sc = $ws.CreateShortcut($StartupLink)
            $sc.TargetPath = "powershell.exe"
            $escapedPath = $ScriptPath -replace "'", "''"
            $sc.Arguments = "-NoExit -Command `"Set-ExecutionPolicy Bypass -Scope Process -Force; & '$escapedPath'`""
            $sc.WorkingDirectory = $PSScriptRoot
            $sc.WindowStyle = 7
            $sc.Save()
            Write-Host "Autostart installed: $StartupLink" -ForegroundColor Green
            exit 0
        }
        "uninstall" {
            if (Test-Path $StartupLink) {
                Remove-Item $StartupLink -Force
                Write-Host "Autostart removed." -ForegroundColor Green
            } else { Write-Host "No autostart found." -ForegroundColor Yellow }
            exit 0
        }
        default { Write-Host "Unknown action: $Action" -ForegroundColor Red; exit 1 }
    }
}

function Log($msg) {
    $line = "[$(Get-Date -Format 'HH:mm:ss')] $msg"
    Write-Host "  $line"
    Add-Content $LogFile $line -ErrorAction SilentlyContinue
}

function Import-Config {
    if (Test-Path $ConfigFile) {
        try { return (Get-Content $ConfigFile -Raw | ConvertFrom-Json) } catch { }
    }
    return [PSCustomObject]@{ printer = "" }
}

function Export-Config($cfg) { $cfg | ConvertTo-Json | Set-Content $ConfigFile -Encoding UTF8 }

if (-not (Test-Path $TempDir)) { New-Item $TempDir -ItemType Directory -Force | Out-Null }

function Initialize-SumatraPDF {
    if (Test-Path $script:SumatraPath) { return $true }

    $searchPaths = @(
        (Join-Path $env:LOCALAPPDATA "SumatraPDF\SumatraPDF.exe"),
        (Join-Path ${env:ProgramFiles} "SumatraPDF\SumatraPDF.exe")
    )
    if ($env:ProgramW6432) { $searchPaths += Join-Path $env:ProgramW6432 "SumatraPDF\SumatraPDF.exe" }
    if (${env:ProgramFiles(x86)}) { $searchPaths += Join-Path ${env:ProgramFiles(x86)} "SumatraPDF\SumatraPDF.exe" }
    $searchPaths += Join-Path $PSScriptRoot "SumatraPDF.exe"

    foreach ($sp in $searchPaths) {
        if ($sp -and (Test-Path $sp)) {
            $script:SumatraPath = $sp
            Write-Host "  SumatraPDF found: $sp" -ForegroundColor Green
            return $true
        }
    }

    $inPath = Get-Command SumatraPDF -ErrorAction SilentlyContinue
    if ($inPath) {
        $script:SumatraPath = $inPath.Source
        Write-Host "  SumatraPDF found in PATH: $($inPath.Source)" -ForegroundColor Green
        return $true
    }

    Write-Host "  SumatraPDF not found. Downloading portable version..." -ForegroundColor Yellow
    $toolsDir = Split-Path $script:SumatraPath -Parent
    if (-not (Test-Path $toolsDir)) { New-Item $toolsDir -ItemType Directory -Force | Out-Null }

    $dlUrl = "https://www.sumatrapdfreader.org/dl/rel/3.5.2/SumatraPDF-3.5.2-64.exe"
    try {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
        $wc = New-Object System.Net.WebClient
        $wc.DownloadFile($dlUrl, $script:SumatraPath)
        $wc.Dispose()
        if (Test-Path $script:SumatraPath) {
            Write-Host "  SumatraPDF downloaded OK -> $($script:SumatraPath)" -ForegroundColor Green
            return $true
        }
    } catch {
        Write-Host "  Auto-download failed: $($_.Exception.Message)" -ForegroundColor Red
    }

    Write-Host "  ERROR: SumatraPDF could not be found or downloaded." -ForegroundColor Red
    Write-Host "  Install it manually from https://www.sumatrapdfreader.org/download-free-pdf-viewer" -ForegroundColor Yellow
    return $false
}

function Test-SpoolerRunning {
    try {
        $svc = Get-Service -Name Spooler -ErrorAction Stop
        return ($svc.Status -eq 'Running')
    } catch {
        return $false
    }
}

function Start-PrintSpooler {
    try {
        $svc = Get-Service -Name Spooler -ErrorAction Stop
        if ($svc.Status -eq 'Running') { return $true }
        if ($svc.Status -eq 'StartPending') {
            $svc.WaitForStatus('Running', (New-TimeSpan -Seconds 10))
            return ($svc.Status -eq 'Running')
        }
        Start-Service -Name Spooler -ErrorAction Stop
        $svc.Refresh()
        return ($svc.Status -eq 'Running')
    } catch {
        return $false
    }
}

function Get-PrinterList {
    try {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        $list = @([System.Drawing.Printing.PrinterSettings]::InstalledPrinters | Where-Object { $_ })
        if ($list.Count -gt 0) { return $list }
    } catch { }
    try {
        $list = @(Get-Printer -ErrorAction Stop | Select-Object -ExpandProperty Name | Where-Object { $_ })
        if ($list.Count -gt 0) { return $list }
    } catch { }
    try {
        $list = @(Get-CimInstance Win32_Printer -ErrorAction Stop | Select-Object -ExpandProperty Name | Where-Object { $_ })
        if ($list.Count -gt 0) { return $list }
    } catch { }
    return @()
}

function Receive-Pdf($url) {
    $fp = Join-Path $TempDir "arasaka_$(Get-Date -Format 'yyyyMMdd_HHmmss').pdf"
    try {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
        $wc = New-Object System.Net.WebClient
        $wc.DownloadFile($url, $fp)
        $wc.Dispose()
        return $fp
    } catch { return $null }
}

function Find-Chrome {
    $candidates = @(
        (Join-Path ${env:ProgramFiles} "Google\Chrome\Application\chrome.exe"),
        (Join-Path ${env:ProgramFiles(x86)} "Google\Chrome\Application\chrome.exe"),
        (Join-Path $env:LOCALAPPDATA "Google\Chrome\Application\chrome.exe")
    )
    foreach ($c in $candidates) { if ($c -and (Test-Path $c)) { return $c } }
    $inPath = Get-Command chrome -ErrorAction SilentlyContinue
    if ($inPath) { return $inPath.Source }
    return $null
}
$ChromePath = Find-Chrome

function Convert-HtmlToPdf($htmlPath) {
    if (-not $ChromePath) { return $null }
    $pdfPath = [System.IO.Path]::ChangeExtension($htmlPath, ".pdf")
    try {
        $p = Start-Process -FilePath $ChromePath -ArgumentList "--headless --disable-gpu --no-pdf-header-footer --print-to-pdf=`"$pdfPath`" `"$htmlPath`"" -PassThru -WindowStyle Hidden
        $null = $p.WaitForExit(20000)
        if (-not $p.HasExited) { $p.Kill() }
        if (Test-Path $pdfPath) { return $pdfPath }
    } catch { }
    return $null
}

function Invoke-PdfPrint($filePath, $printerName, $copies) {
    if (-not $copies) { $copies = 1 }
    if (-not (Test-Path $SumatraPath)) { return "SumatraPDF not found at $SumatraPath" }
    if (-not (Test-SpoolerRunning)) { return "Print Spooler service is not running" }
    for ($i = 0; $i -lt $copies; $i++) {
        $p = Start-Process -FilePath $SumatraPath -ArgumentList "-print-to `"$printerName`" -print-settings `"simplex`" -silent `"$filePath`"" -PassThru -WindowStyle Hidden
        $null = $p.WaitForExit(30000)
        if (-not $p.HasExited) { $p.Kill() }
    }
    Start-Job -ScriptBlock { param($f); Start-Sleep 15; Remove-Item $f -Force -EA SilentlyContinue } -ArgumentList $filePath | Out-Null
    return $null
}

function Get-TyreByEan($ean) {
    $curl = Join-Path $env:SystemRoot "System32\curl.exe"
    if (-not (Test-Path $curl)) { return @{ success=$false; error="curl.exe not found" } }
    $url = "https://www.reifen.de/reifen/pkw?freeTextSearch=true&text=$ean"
    $ua = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    try {
        $out = & $curl -s --compressed --max-time 25 -A $ua -H "Accept-Language: de-DE,de;q=0.9" $url 2>$null
    } catch {
        return @{ success=$false; error="fetch: $($_.Exception.Message)" }
    }
    $html = ($out -join "`n")
    if (-not $html) { return @{ success=$false; error="empty response" } }

    $marker = 'itemprop="mpn">' + $ean + '<'
    $idx = $html.IndexOf($marker)
    if ($idx -lt 0) { return @{ success=$true; found=$false } }

    $start = [Math]::Max(0, $idx - 4000)
    $head = $html.Substring($start, $idx - $start)
    $ai = $head.LastIndexOf('<article itemprop="item"')
    if ($ai -ge 0) { $head = $head.Substring($ai) }

    $size = ""
    foreach ($mm in [regex]::Matches($head, 'search-result-desc-list-item"\s+title="([^"]+)"')) {
        $t = $mm.Groups[1].Value
        if ($t -match '\d{2,3}\s*/\s*\d{2}\s*(ZR|R)\s*\d{2}\s*C?\s*\d{2,3}(/\d{2,3})?\s*[A-Z]{1,2}') { $size = $t; break }
    }
    if (-not $size) { return @{ success=$true; found=$false } }

    $tail = $html.Substring($idx, [Math]::Min(400, $html.Length - $idx))
    $brand = ""
    $bm = [regex]::Match($tail, 'itemprop="brand"[^>]*>\s*([^<]+?)\s*<')
    if ($bm.Success) { $brand = $bm.Groups[1].Value.Trim() }
    $name = ""
    foreach ($nm in [regex]::Matches($head, 'itemprop="name">\s*([^<]+?)\s*<')) { $name = $nm.Groups[1].Value.Trim() }

    return @{ success=$true; found=$true; ean=$ean; size=$size; hersteller=$brand; modell=$name }
}

function Send-Response($stream, $code, $status, $body) {
    $b = [System.Text.Encoding]::UTF8.GetBytes($body)
    $h = "HTTP/1.1 $code $status`r`nContent-Type: application/json; charset=utf-8`r`nContent-Length: $($b.Length)`r`nAccess-Control-Allow-Origin: *`r`nAccess-Control-Allow-Methods: GET, POST, OPTIONS`r`nAccess-Control-Allow-Headers: Content-Type`r`nConnection: close`r`n`r`n"
    $hb = [System.Text.Encoding]::ASCII.GetBytes($h)
    $stream.Write($hb, 0, $hb.Length); $stream.Write($b, 0, $b.Length); $stream.Flush()
}

function Ok($s, $o) { Send-Response $s 200 "OK" ($o | ConvertTo-Json -Compress) }
function Err($s, $c, $m) { Send-Response $s $c "Error" (@{success=$false;error=$m} | ConvertTo-Json -Compress) }

function Read-Request($client) {
    $s = $client.GetStream(); $s.ReadTimeout = 5000
    $buf = New-Object byte[] 65536; $raw = ""
    try { do { $n = $s.Read($buf,0,$buf.Length); if($n -gt 0){ $raw += [System.Text.Encoding]::UTF8.GetString($buf,0,$n) } } while($s.DataAvailable) } catch {}
    if (-not $raw) { return $null }
    $parts = ($raw -split "`r`n")[0] -split " "
    $bi = $raw.IndexOf("`r`n`r`n"); $body = ""; if($bi -ge 0){ $body = $raw.Substring($bi+4) }
    return @{ Method=$parts[0]; Path=$parts[1]; Body=$body; Stream=$s; Client=$client }
}

trap { Log "FATAL: $($_.Exception.Message)"; Read-Host "Enter to exit"; exit 1 }

if (Test-Path $LogFile) { Clear-Content $LogFile -ErrorAction SilentlyContinue }

$config = Import-Config
$running = $true

Write-Host ""
Write-Host "  ARASAKA PRINT BRIDGE v1.5" -ForegroundColor Cyan
Write-Host "  Port $Port | Chrome headless" -ForegroundColor Cyan

$spoolerOk = Start-PrintSpooler
if (-not $spoolerOk) {
    Write-Host ""
    Write-Host "  WARNUNG: Windows-Dienst 'Druckwarteschlange' (Spooler) laeuft nicht!" -ForegroundColor Red
    Write-Host "  Ohne Druckwarteschlange koennen keine Drucker gefunden oder genutzt werden." -ForegroundColor Yellow
    $ans = Read-Host "  Druckwarteschlange jetzt als Administrator starten? (J/N)"
    if ($ans -match '^[jJyY]') {
        try {
            Start-Process powershell -Verb RunAs -ArgumentList "-NoProfile", "-Command", "Start-Service Spooler" -Wait
            Start-Sleep -Seconds 1
            $spoolerOk = Test-SpoolerRunning
        } catch {
            Write-Host "  Start fehlgeschlagen: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
    if ($spoolerOk) {
        Write-Host "  Druckwarteschlange gestartet." -ForegroundColor Green
    } else {
        Write-Host "  Hinweis: Dienst manuell starten via services.msc -> Druckwarteschlange." -ForegroundColor Yellow
    }
}

$allPrinters = @(Get-PrinterList)

if ($allPrinters.Count -eq 0) {
    Write-Host ""
    Write-Host "  WARNUNG: Keine Drucker gefunden." -ForegroundColor Red
    if (-not $spoolerOk) {
        Write-Host "  Ursache: Druckwarteschlange (Spooler) ist gestoppt." -ForegroundColor Yellow
    }
    Write-Host "  Bridge startet ohne Drucker (Drucken erst moeglich, sobald ein Drucker verfuegbar ist)." -ForegroundColor Yellow
} elseif (-not $config.printer -or ($allPrinters -notcontains $config.printer)) {
    Write-Host ""
    Write-Host "  Kein Drucker konfiguriert. Bitte waehlen:" -ForegroundColor Yellow
    Write-Host ""
    for ($i = 0; $i -lt $allPrinters.Count; $i++) {
        Write-Host "    [$($i+1)] $($allPrinters[$i])" -ForegroundColor White
    }
    Write-Host ""
    $choice = 0
    while ($choice -lt 1 -or $choice -gt $allPrinters.Count) {
        $userInput = Read-Host "  Nummer eingeben (1-$($allPrinters.Count))"
        try { $choice = [int]$userInput } catch { $choice = 0 }
    }
    $config.printer = $allPrinters[$choice - 1]
    Export-Config $config
    Write-Host ""
    Write-Host "  Drucker gesetzt: $($config.printer)" -ForegroundColor Green
}

if (-not (Initialize-SumatraPDF)) {
    Write-Host "" 
    Write-Host "  Bridge cannot start without SumatraPDF." -ForegroundColor Red
    Read-Host "  Enter to exit"
    exit 1
}
Write-Host "  SumatraPDF: $SumatraPath" -ForegroundColor DarkGray
if ($ChromePath) { Write-Host "  Chrome: $ChromePath" -ForegroundColor DarkGray }
else { Write-Host "  Chrome: NOT FOUND (HTML printing disabled)" -ForegroundColor Yellow }

if ($config.printer) { Write-Host "  Printer: $($config.printer)" -ForegroundColor Green }
else { Write-Host "  Printer: NOT CONFIGURED" -ForegroundColor Yellow }
Write-Host "  Printers:" -ForegroundColor DarkGray
foreach ($p in $allPrinters) {
    if ($p -eq $config.printer) { Write-Host "    > $p" -ForegroundColor Green }
    else { Write-Host "    - $p" -ForegroundColor DarkGray }
}
Write-Host "  Listening..." -ForegroundColor Green
Write-Host ""

try {
    $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
    $listener.Start()
} catch {
    Log "Cannot bind port $Port - $($_.Exception.Message)"
    Read-Host "Enter to exit"; exit 1
}

try {
    while ($running) {
        if (-not $listener.Pending()) { Start-Sleep -Milliseconds 100; continue }
        $client = $listener.AcceptTcpClient()
        $req = Read-Request $client
        if (-not $req) { $client.Close(); continue }
        $m = $req.Method; $pa = $req.Path; $st = $req.Stream
        try {
            if ($m -eq "OPTIONS") { Send-Response $st 204 "No Content" "" }
            elseif ($m -eq "GET" -and $pa -eq "/status") {
                Log "GET /status"
                Ok $st @{ success=$true; service="arasaka-print-bridge"; version="1.5"; printer=$config.printer; configured=[bool]$config.printer; spoolerRunning=(Test-SpoolerRunning) }
            }
            elseif ($m -eq "GET" -and $pa -like "/tyre-ean*") {
                $ean = ""
                if ($pa -match 'ean=(\d{6,14})') { $ean = $matches[1] }
                if (-not $ean) { Err $st 400 "Missing ean"; $client.Close(); continue }
                Log "TYRE-EAN $ean"
                $tr = Get-TyreByEan $ean
                if ($tr.found) { Log "TYRE-EAN $ean -> $($tr.size)" } else { Log "TYRE-EAN $ean -> miss" }
                Ok $st $tr
            }
            elseif ($m -eq "GET" -and $pa -eq "/printers") {
                Log "GET /printers"
                Ok $st @{ success=$true; printers=@(Get-PrinterList); selected=$config.printer; spoolerRunning=(Test-SpoolerRunning) }
            }
            elseif ($m -eq "POST" -and $pa -eq "/config") {
                try { $d = $req.Body | ConvertFrom-Json; $np = $d.printer } catch { Err $st 400 "Bad JSON"; $client.Close(); continue }
                if (-not $np) { Err $st 400 "Missing printer"; $client.Close(); continue }
                if (@(Get-PrinterList) -notcontains $np) { Err $st 400 "Printer not found"; $client.Close(); continue }
                $config.printer = $np; Export-Config $config
                Log "Printer set: $np"
                Ok $st @{ success=$true; printer=$np }
            }
            elseif ($m -eq "POST" -and $pa -eq "/print") {
                if (-not $config.printer) { Err $st 400 "No printer set"; $client.Close(); continue }
                try { $d = $req.Body | ConvertFrom-Json } catch { Err $st 400 "Bad JSON"; $client.Close(); continue }
                $url = $d.url; $cp = 1; if($d.copies){ $cp = [int]$d.copies }
                if (-not $url) { Err $st 400 "Missing url"; $client.Close(); continue }
                Log "PRINT $url x$cp"
                $fp = Receive-Pdf $url
                if (-not $fp) { Log "Download FAIL"; Err $st 500 "Download failed"; $client.Close(); continue }
                $pe = Invoke-PdfPrint $fp $config.printer $cp
                if ($pe) { Log "Print FAIL: $pe"; Err $st 500 "Print failed: $pe" }
                else { Log "Print OK -> $($config.printer)"; Ok $st @{ success=$true; printer=$config.printer; copies=$cp; message="Sent" } }
            }
            elseif ($m -eq "POST" -and $pa -eq "/print-b64") {
                if (-not $config.printer) { Err $st 400 "No printer set"; $client.Close(); continue }
                try { $d = $req.Body | ConvertFrom-Json } catch { Err $st 400 "Bad JSON"; $client.Close(); continue }
                $b64 = $d.b64; $cp = 1; if($d.copies){ $cp = [int]$d.copies }
                if (-not $b64) { Err $st 400 "Missing b64"; $client.Close(); continue }
                Log "PRINT-B64 x$cp"
                try {
                    $bytes = [Convert]::FromBase64String($b64)
                } catch {
                    Log "Base64 decode FAIL"
                    Err $st 400 "Invalid base64"; $client.Close(); continue
                }
                $pdfPath = Join-Path $TempDir "arasaka_$(Get-Date -Format 'yyyyMMdd_HHmmss').pdf"
                [System.IO.File]::WriteAllBytes($pdfPath, $bytes)
                $pe = Invoke-PdfPrint $pdfPath $config.printer $cp
                if ($pe) { Log "Print FAIL: $pe"; Err $st 500 "Print failed: $pe" }
                else { Log "Print-B64 OK -> $($config.printer)"; Ok $st @{ success=$true; printer=$config.printer; copies=$cp; message="Sent" } }
            }
            elseif ($m -eq "POST" -and $pa -eq "/print-html") {
                if (-not $config.printer) { Err $st 400 "No printer set"; $client.Close(); continue }
                if (-not $ChromePath) { Err $st 500 "Chrome not found for HTML-to-PDF"; $client.Close(); continue }
                try { $d = $req.Body | ConvertFrom-Json } catch { Err $st 400 "Bad JSON"; $client.Close(); continue }
                $htmlContent = $d.html; $cp = 1; if($d.copies){ $cp = [int]$d.copies }
                if (-not $htmlContent) { Err $st 400 "Missing html"; $client.Close(); continue }
                Log "PRINT-HTML x$cp"
                $htmlFile = Join-Path $TempDir "arasaka_$(Get-Date -Format 'yyyyMMdd_HHmmss').html"
                [System.IO.File]::WriteAllText($htmlFile, $htmlContent, [System.Text.Encoding]::UTF8)
                $pdfFile = Convert-HtmlToPdf $htmlFile
                Remove-Item $htmlFile -Force -ErrorAction SilentlyContinue
                if (-not $pdfFile) { Log "HTML-to-PDF FAIL"; Err $st 500 "HTML to PDF conversion failed"; $client.Close(); continue }
                $pe = Invoke-PdfPrint $pdfFile $config.printer $cp
                if ($pe) { Log "Print FAIL: $pe"; Err $st 500 "Print failed: $pe" }
                else { Log "Print-HTML OK -> $($config.printer)"; Ok $st @{ success=$true; printer=$config.printer; copies=$cp; message="Sent" } }
            }
            elseif ($m -eq "POST" -and $pa -eq "/shutdown") {
                Log "Shutdown"; Ok $st @{ success=$true; message="Bye" }; $running = $false
            }
            else { Err $st 404 "Not found" }
        } catch {
            Log "ERR: $($_.Exception.Message)"
            try { Err $st 500 $_.Exception.Message } catch {}
        } finally { try { $client.Close() } catch {} }
    }
} finally {
    $listener.Stop()
    Log "Stopped."
}
