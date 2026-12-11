$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcDir  = Join-Path $RootDir "src"
$SrcFile = Join-Path $SrcDir "main.rs"
$OutExe  = Join-Path $RootDir "OfficeTab_App.exe"

if (-not (Get-Command link.exe -ErrorAction SilentlyContinue)) {
    $vcvars = Get-ChildItem -Path "C:\Program Files (x86)\Microsoft Visual Studio", "C:\Program Files\Microsoft Visual Studio" -Filter "vcvars64.bat" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($vcvars) {
        Write-Host "Loading MSVC environment from $($vcvars.FullName)..." -ForegroundColor DarkGray
        cmd /c "`"$($vcvars.FullName)`" && set" | ForEach-Object {
            if ($_ -match "^([^=]+)=(.*)$") {
                [System.Environment]::SetEnvironmentVariable($matches[1], $matches[2], "Process")
            }
        }
    }
}

Write-Host "Compiling resources with rc.exe..." -ForegroundColor Cyan
$RcFile = Join-Path $SrcDir "app.rc"
$ResFile = Join-Path $RootDir "app.res"
& rc.exe /nologo /fo $ResFile $RcFile
if ($LASTEXITCODE -ne 0) {
    Write-Host "Resource compilation failed!" -ForegroundColor Red
    exit $LASTEXITCODE
}

Write-Host "Compiling OfficeTab_App.exe with rustc..." -ForegroundColor Cyan

& rustc.exe `
    --edition 2021 `
    -O `
    -C opt-level=s `
    -C lto=fat `
    -C strip=symbols `
    -C panic=abort `
    -C link-arg="$ResFile" `
    -l user32 `
    -l gdi32 `
    -l kernel32 `
    -l shell32 `
    -l advapi32 `
    -l ole32 `
    -o $OutExe `
    $SrcFile

if ($LASTEXITCODE -ne 0) {
    Write-Host "Build failed!" -ForegroundColor Red
    exit $LASTEXITCODE
}

Remove-Item $ResFile -Force -ErrorAction SilentlyContinue
$FileSizeKB = [math]::Round((Get-Item $OutExe).Length / 1KB, 1)
Write-Host "Build succeeded: $OutExe ($FileSizeKB KB)" -ForegroundColor Green

$signToolPath = 'C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64\signtool.exe'
$signTool = if (Test-Path -LiteralPath $signToolPath) { Get-Item -LiteralPath $signToolPath } else { $null }
$now = Get-Date
$certEntry = @('CurrentUser', 'LocalMachine') | ForEach-Object {
    $store = $_
    Get-ChildItem "Cert:\$store\My" -ErrorAction SilentlyContinue | Where-Object {
        $_.Subject -match '(?:^|,\s*)CN=Le Quoc Viet(?:,|$)' -and $_.HasPrivateKey -and $_.NotBefore -le $now -and $_.NotAfter -gt $now
    } | ForEach-Object { [pscustomobject]@{ Cert = $_; IsMachine = ($store -eq 'LocalMachine') } }
} | Sort-Object { $_.Cert.NotAfter } -Descending | Select-Object -First 1

$cert = if ($certEntry) { $certEntry.Cert } else { $null }

if ($cert -and $signTool) {
    foreach ($server in 'http://timestamp.digicert.com', 'http://timestamp.sectigo.com', '') {
        $argsSign = @('sign', '/sha1', $cert.Thumbprint, '/s', 'My', '/fd', 'SHA256', '/d', '"OfficeTab_App"')
        if ($certEntry.IsMachine) { $argsSign += @('/sm') }
        if ($server) { $argsSign += @('/tr', $server, '/td', 'SHA256') }
        $proc = Start-Process $signTool.FullName -ArgumentList ($argsSign + @($OutExe)) -WindowStyle Hidden -PassThru
        if (-not $proc.WaitForExit(60000)) { $proc.Kill(); throw 'Ký số quá thời gian chờ.' }
        if ($proc.ExitCode -eq 0) { break }
    }
    $sig = Get-AuthenticodeSignature $OutExe
    if ($sig.SignerCertificate.Thumbprint -ne $cert.Thumbprint -or $sig.Status -in 'NotSigned', 'HashMismatch') {
        throw 'Xác minh chữ ký thất bại.'
    }
    & $signTool.FullName verify /pa /v $OutExe
    Write-Host "Đã ký: $($cert.Thumbprint), hết hạn $($cert.NotAfter), $($sig.Status)" -ForegroundColor Green
} else {
    Write-Host "CHƯA KÝ — thiếu chứng chỉ ký mã Le Quoc Viet hoặc thiếu SignTool." -ForegroundColor Yellow
}

$p = Start-Process $OutExe -PassThru
Start-Sleep -Milliseconds 500
Get-Process -Id $p.Id | Select-Object Name, Id, @{Name="RAM_MB";Expression={[math]::Round($_.WorkingSet64 / 1MB, 2)}}
Stop-Process -Id $p.Id
