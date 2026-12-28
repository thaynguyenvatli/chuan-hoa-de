# Tai ban moi cua add-in Chuan hoa de tu GitHub, kiem tra SHA-256, roi chep vao thu muc STARTUP cua Word.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$Goc = 'https://raw.githubusercontent.com/thaynguyenvatli/chuan-hoa-de/main/ban'
$App = Join-Path $env:LOCALAPPDATA 'ChuanHoaDe'
$TepPhienBan = Join-Path $App 'phien-ban.txt'

function Hoi([string]$loi, [string]$nut = 'OK', [string]$hinh = 'Information') {
    Add-Type -AssemblyName System.Windows.Forms
    $f = New-Object System.Windows.Forms.Form
    $f.TopMost = $true
    $kq = [System.Windows.Forms.MessageBox]::Show($f, $loi, 'Cập nhật Chuẩn hóa đề', $nut, $hinh)
    $f.Dispose()
    return "$kq"
}

function ThuMucStartup {
    $k = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\Word\Options' -ErrorAction SilentlyContinue
    if ($k -and $k.'STARTUP-PATH') { return [Environment]::ExpandEnvironmentVariables($k.'STARTUP-PATH') }
    return (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP')
}

function WordDangMo { return [bool](Get-Process -Name WINWORD -ErrorAction SilentlyContinue) }

$tam = $null
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $cu = [version]'1.0'
    if (Test-Path -LiteralPath $TepPhienBan) { $cu = [version]((Get-Content -LiteralPath $TepPhienBan -TotalCount 1).Trim()) }

    # moi-nhat.json: { "phienBan": "1.2", "ghiChu": "...", "tep": { "ChuanHoaDe.dotm": "<sha256>", "CapNhat.ps1": "<sha256>" } }
    $r = Invoke-WebRequest -UseBasicParsing -Uri ("$Goc/moi-nhat.json?t=" + [DateTime]::UtcNow.Ticks)
    $moi = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray()) | ConvertFrom-Json
    $pb = [version]$moi.phienBan
    if ($pb -le $cu) {
        [void](Hoi "Thầy đang dùng bản mới nhất ($cu).")
        exit
    }

    $tam = Join-Path ([IO.Path]::GetTempPath()) ('ChuanHoaDe-' + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $tam)
    foreach ($ten in 'ChuanHoaDe.dotm', 'CapNhat.ps1') {
        $dich = Join-Path $tam $ten
        Invoke-WebRequest -UseBasicParsing -Uri "$Goc/$pb/$ten" -OutFile $dich
        if ((Get-FileHash -LiteralPath $dich -Algorithm SHA256).Hash -ne $moi.tep.$ten) { throw "Tệp $ten tải về bị lỗi." }
    }

    $loi = "Đã tải bản $pb.`n`n$($moi.ghiChu)`n`nHãy lưu bài, đóng hết cửa sổ Word rồi bấm OK để cập nhật."
    if ((Hoi $loi 'OKCancel') -ne 'OK') { exit }
    while (WordDangMo) {
        if ((Hoi 'Word vẫn đang mở. Hãy đóng hết Word rồi bấm Retry.' 'RetryCancel' 'Warning') -ne 'Retry') { exit }
        Start-Sleep -Milliseconds 800
    }

    $st = ThuMucStartup
    [void](New-Item -ItemType Directory -Force -Path $st, $App)
    Copy-Item -LiteralPath (Join-Path $tam 'ChuanHoaDe.dotm') -Destination $st -Force
    Copy-Item -LiteralPath (Join-Path $tam 'CapNhat.ps1') -Destination $App -Force
    Set-Content -LiteralPath $TepPhienBan -Value "$pb" -Encoding ASCII
    [void](Hoi "Đã cập nhật lên bản $pb. Thầy mở lại Word để dùng.")
}
catch {
    [void](Hoi "Chưa cập nhật được, add-in cũ vẫn dùng bình thường.`n`nHãy kiểm tra mạng rồi thử lại. Chi tiết: $($_.Exception.Message)" 'OK' 'Warning')
}
finally {
    if ($tam -and (Test-Path -LiteralPath $tam)) { Remove-Item -LiteralPath $tam -Recurse -Force }
}
