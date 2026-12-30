# KuaiPai add-in local settings server (loopback only, Windows PowerShell 5.1)
# Serves settings.html / static files from this folder and stores kuaipai_config.json.
# Started hidden at logon by HKCU Run value "KuaiPaiAddonServer" (set by installer).
param([int]$Port = 38471)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$configPath = Join-Path $root 'kuaipai_config.json'
$utf8 = New-Object System.Text.UTF8Encoding($false)

$mime = @{
  '.html' = 'text/html; charset=utf-8'
  '.htm'  = 'text/html; charset=utf-8'
  '.js'   = 'application/javascript; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.png'  = 'image/png'
  '.svg'  = 'image/svg+xml'
  '.xml'  = 'application/xml; charset=utf-8'
  '.txt'  = 'text/plain; charset=utf-8'
}

function Send-Response {
  param($Stream, [int]$Code, [string]$Status, [string]$ContentType, [byte[]]$BodyBytes, [bool]$HeadOnly)
  if ($null -eq $BodyBytes) { $BodyBytes = [byte[]]@() }
  $header = "HTTP/1.1 $Code $Status`r`n" +
            "Content-Type: $ContentType`r`n" +
            "Content-Length: $($BodyBytes.Length)`r`n" +
            "Access-Control-Allow-Origin: *`r`n" +
            "Access-Control-Allow-Headers: *`r`n" +
            "Access-Control-Allow-Methods: GET, POST, OPTIONS, HEAD`r`n" +
            "Cache-Control: no-store`r`n" +
            "Connection: close`r`n`r`n"
  $hb = [System.Text.Encoding]::ASCII.GetBytes($header)
  $Stream.Write($hb, 0, $hb.Length)
  if (-not $HeadOnly -and $BodyBytes.Length -gt 0) { $Stream.Write($BodyBytes, 0, $BodyBytes.Length) }
  $Stream.Flush()
}

function Send-Text {
  param($Stream, [int]$Code, [string]$Status, [string]$Text, [string]$ContentType = 'text/plain; charset=utf-8', [bool]$HeadOnly = $false)
  Send-Response -Stream $Stream -Code $Code -Status $Status -ContentType $ContentType -BodyBytes ($utf8.GetBytes($Text)) -HeadOnly $HeadOnly
}

$listener = $null
for ($try = 0; $try -lt 6; $try++) {
  try {
    $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
    $listener.Start()
    break
  } catch {
    $listener = $null
    Start-Sleep -Milliseconds 300
  }
}
if ($null -eq $listener) { exit 1 }

while ($true) {
  $client = $null
  try {
    $client = $listener.AcceptTcpClient()
    $client.ReceiveTimeout = 5000
    $client.SendTimeout = 5000
    $stream = $client.GetStream()

    $all = New-Object 'System.Collections.Generic.List[byte]'
    $buf = New-Object byte[] 8192
    $headerEnd = -1
    while ($headerEnd -lt 0) {
      $n = $stream.Read($buf, 0, $buf.Length)
      if ($n -le 0) { break }
      for ($j = 0; $j -lt $n; $j++) { $all.Add($buf[$j]) }
      if ($all.Count -ge 4) {
        $probe = [System.Text.Encoding]::ASCII.GetString($all.ToArray())
        $headerEnd = $probe.IndexOf("`r`n`r`n")
      }
    }
    if ($headerEnd -lt 0) { $client.Close(); continue }

    $arr = $all.ToArray()
    $headText = [System.Text.Encoding]::ASCII.GetString($arr, 0, $headerEnd)
    $lines = $headText -split "`r`n"
    $reqParts = $lines[0] -split ' '
    if ($reqParts.Length -lt 2) { $client.Close(); continue }
    $method = $reqParts[0].ToUpperInvariant()
    $rawTarget = $reqParts[1]

    $contentLength = 0
    for ($k = 1; $k -lt $lines.Length; $k++) {
      if ($lines[$k] -match '^(?i)Content-Length:\s*(\d+)') { $contentLength = [int]$Matches[1] }
    }

    $bodyStart = $headerEnd + 4
    $bodyBytes = New-Object byte[] $contentLength
    $have = [Math]::Min($contentLength, $arr.Length - $bodyStart)
    if ($have -gt 0) { [Array]::Copy($arr, $bodyStart, $bodyBytes, 0, $have) }
    while ($have -lt $contentLength) {
      $n = $stream.Read($bodyBytes, $have, $contentLength - $have)
      if ($n -le 0) { break }
      $have += $n
    }

    $pathOnly = ($rawTarget -split '\?')[0]
    $isHead = ($method -eq 'HEAD')

    if ($method -eq 'OPTIONS') {
      Send-Text -Stream $stream -Code 204 -Status 'No Content' -Text '' -HeadOnly $true
      $client.Close(); continue
    }

    if ($pathOnly -eq '/ping') {
      Send-Text -Stream $stream -Code 200 -Status 'OK' -Text 'pong' -HeadOnly $isHead
      $client.Close(); continue
    }

    if ($pathOnly -eq '/api/config') {
      if ($method -eq 'POST') {
        $jsonText = $utf8.GetString($bodyBytes)
        $valid = $false
        try {
          $obj = $jsonText | ConvertFrom-Json
          if ($null -ne $obj -and $null -ne $obj.version) { $valid = $true }
        } catch { $valid = $false }
        if (-not $valid) {
          Send-Text -Stream $stream -Code 400 -Status 'Bad Request' -Text '{"ok":false,"message":"invalid json"}'
          $client.Close(); continue
        }
        [System.IO.File]::WriteAllText($configPath, $jsonText, $utf8)
        Send-Text -Stream $stream -Code 200 -Status 'OK' -Text '{"ok":true}' -ContentType 'application/json; charset=utf-8'
        $client.Close(); continue
      } else {
        if (Test-Path -LiteralPath $configPath) { $bytes = [System.IO.File]::ReadAllBytes($configPath) }
        else { $bytes = $utf8.GetBytes('{}') }
        Send-Response -Stream $stream -Code 200 -Status 'OK' -ContentType 'application/json; charset=utf-8' -BodyBytes $bytes -HeadOnly $isHead
        $client.Close(); continue
      }
    }

    $rel = [System.Uri]::UnescapeDataString($pathOnly).TrimStart('/')
    if ([string]::IsNullOrEmpty($rel)) { $rel = 'settings.html' }
    $full = [System.IO.Path]::GetFullPath((Join-Path $root $rel))
    $rootFull = [System.IO.Path]::GetFullPath($root + [System.IO.Path]::DirectorySeparatorChar)
    if (-not $full.StartsWith($rootFull, [System.StringComparison]::OrdinalIgnoreCase) -or -not (Test-Path -LiteralPath $full -PathType Leaf)) {
      Send-Text -Stream $stream -Code 404 -Status 'Not Found' -Text 'Not found' -HeadOnly $isHead
      $client.Close(); continue
    }
    $ext = [System.IO.Path]::GetExtension($full).ToLowerInvariant()
    $ct = $mime[$ext]
    if (-not $ct) { $ct = 'application/octet-stream' }
    $fileBytes = [System.IO.File]::ReadAllBytes($full)
    Send-Response -Stream $stream -Code 200 -Status 'OK' -ContentType $ct -BodyBytes $fileBytes -HeadOnly $isHead
    $client.Close()
  } catch {
    try { if ($null -ne $client) { $client.Close() } } catch {}
  }
}
