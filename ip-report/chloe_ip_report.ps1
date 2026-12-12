<#
  chloe_ip_report.ps1 — 家の外向けIPv4アドレスを調べて、学習ノートの「IP記録」タブに送る。

  使い方:
    初回の設定(送り先URLと合言葉を聞いて、同じフォルダの chloe_ip_report.config.json に保存):
      powershell -NoProfile -ExecutionPolicy Bypass -File .\chloe_ip_report.ps1 -Setup
    ふだん(タスクスケジューラから、ログオン時と毎日 8:00・18:00):
      powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File .\chloe_ip_report.ps1

  - IPv6 ではなく IPv4 を取る(IPv4 専用の確認サイトを順に試し、IPv4 の形のものだけ使う)。
  - 結果は同じフォルダの chloe_ip_report.log に1行ずつ書く(IP アドレスと合言葉は書かない)。
  - 設定ファイル(URL・合言葉)は人に見せない・どこにも上げない。
#>
param([switch]$Setup)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$configPath = Join-Path $PSScriptRoot 'chloe_ip_report.config.json'
$logPath    = Join-Path $PSScriptRoot 'chloe_ip_report.log'
$maxLogLines = 500

function Write-ReportLog([string]$message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm:ss'), $message
    Add-Content -Path $logPath -Value $line -Encoding UTF8
    $lines = @(Get-Content -Path $logPath -Encoding UTF8)
    if ($lines.Count -gt $maxLogLines) {
        $lines[($lines.Count - $maxLogLines)..($lines.Count - 1)] | Set-Content -Path $logPath -Encoding UTF8
    }
}

function Test-IPv4Text([string]$text) {
    if ($text -notmatch '^\d{1,3}(\.\d{1,3}){3}$') { return $false }
    $addr = $null
    if (-not [Net.IPAddress]::TryParse($text, [ref]$addr)) { return $false }
    return $addr.AddressFamily -eq [Net.Sockets.AddressFamily]::InterNetwork
}

function Get-ExternalIPv4 {
    # どれも IPv4 で問い合わせたときの元アドレスだけを返すサイト
    $sources = @('https://api.ipify.org', 'https://ipv4.icanhazip.com', 'https://v4.ident.me')
    foreach ($url in $sources) {
        try {
            $text = ([string](Invoke-RestMethod -Uri $url -TimeoutSec 15 -UseBasicParsing)).Trim()
            if (Test-IPv4Text $text) { return $text }
        } catch { }
    }
    return $null
}

# ---- 初回の設定 ----
if ($Setup) {
    Write-Host '学習ノートの「IP記録」へ送るための設定をします。'
    $url = (Read-Host 'ウェブアプリのURL(https://script.google.com/macros/s/.../exec)').Trim()
    if ($url -notmatch '^https://script\.google\.com/macros/s/[^/]+/exec$') {
        Write-Host 'URL の形が違います(最後が /exec のウェブアプリURLを貼ってください)。やり直してください。'
        exit 1
    }
    $secure = Read-Host '合言葉(setupIpReport の実行ログに出たもの。入力は表示されません)' -AsSecureString
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try { $token = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr).Trim() }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    if ($token -notmatch '^[0-9a-fA-F]{64}$') {
        Write-Host '合言葉の形が違います(英数字64文字)。やり直してください。'
        exit 1
    }
    @{ url = $url; token = $token } | ConvertTo-Json | Set-Content -Path $configPath -Encoding UTF8
    Write-Host ('設定を保存しました: ' + $configPath)
    Write-Host '続けて、試しに1回送ります…'
}

# ---- 記録 ----
try {
    if (-not (Test-Path $configPath)) {
        throw ('設定ファイルがありません。先に -Setup を付けて実行してください: ' + $configPath)
    }
    $config = Get-Content -Path $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $config.url -or -not $config.token) { throw '設定ファイルに url か token がありません。-Setup でやり直してください。' }

    # ログオン直後はネットがまだつながっていないことがあるので、3回まで試す
    $ip = $null
    for ($i = 1; $i -le 3 -and -not $ip; $i++) {
        $ip = Get-ExternalIPv4
        if (-not $ip -and $i -lt 3) { Start-Sleep -Seconds 30 }
    }
    if (-not $ip) { throw '外向けIPv4アドレスを取れませんでした(ネットにつながっていない?)' }

    $json = @{ token = [string]$config.token; ip = $ip } | ConvertTo-Json -Compress
    $res = Invoke-RestMethod -Uri $config.url -Method Post -TimeoutSec 60 `
        -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($json))

    if ($res -isnot [string] -and $res.ok -eq $true) {
        $msg = switch ($res.status) {
            'first'   { '記録しました(初回)' }
            'changed' { '記録しました(IPが変わりました)' }
            default   { '確認しました(IPは前回と同じ)' }
        }
        Write-ReportLog $msg
        if ($Setup) { Write-Host ($msg + '。学習ノートの「IP記録」タブを見てください。') }
    } elseif ($res -isnot [string] -and $res.ok -eq $false) {
        $detail = if ($res.error) { [string]$res.error } else { '合言葉が合っていない可能性があります' }
        throw ('送り先に断られました: ' + $detail)
    } else {
        throw '送り先の返事がおかしいです(ウェブアプリのアクセスが「全員」になっているか、URLが /exec かを確認)'
    }
} catch {
    Write-ReportLog ('失敗: ' + $_.Exception.Message)
    if ($Setup) { Write-Host ('失敗: ' + $_.Exception.Message) }
    exit 1
}
