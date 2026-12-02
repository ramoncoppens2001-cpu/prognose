# Proefopstelling: draait index.html in Chrome zonder venster, met een testscript erachter geplakt.
# Gebruik: draai.ps1 -Test <bestand.js> [-Foto <png>] [-Breed 1280] [-Hoog 1600] [-Hash "stap=raam"]
param([string]$Test, [string]$Foto = '', [int]$Breed = 1280, [int]$Hoog = 1600, [string]$Hash = '', [int]$Kader = 0)
$hier = Split-Path -Parent $MyInvocation.MyCommand.Path
$project = Split-Path -Parent (Split-Path -Parent $hier)
$html = [IO.File]::ReadAllText("$project\index.html", [Text.Encoding]::UTF8)
$js = if ($Test) { [IO.File]::ReadAllText($Test, [Text.Encoding]::UTF8) } else { '' }
$opvang = '<script>window.__fouten=[];addEventListener("error",e=>__fouten.push((e.message||"")+" @"+(e.lineno||"")));addEventListener("unhandledrejection",e=>__fouten.push("belofte: "+(e.reason&&e.reason.message||e.reason)));</script>'
$html = $html.Replace('<body>', '<body>' + $opvang)
$staart = '<pre id="testuit"></pre><script>' + "`n" + $js + "`n" + '</scr' + 'ipt>'
$i = $html.LastIndexOf('</body>'); if ($i -lt 0) { $html += $staart } else { $html = $html.Substring(0, $i) + $staart + $html.Substring($i) }
[IO.File]::WriteAllText("$hier\test.html", $html, (New-Object Text.UTF8Encoding $false))
$chrome = "C:\Program Files\Google\Chrome\Application\chrome.exe"
$doel = 'test.html'
if ($Kader -gt 0) {
  $k = '<!doctype html><meta charset="utf-8"><body style="margin:0;background:#8a8a8a"><iframe src="test.html' + $(if ($Hash) { '#' + $Hash } else { '' }) + '" style="width:' + $Kader + 'px;height:' + $Hoog + 'px;border:0;display:block;background:#fff"></iframe><pre id="testuit"></pre><script>addEventListener("message", e => { document.getElementById("testuit").textContent = e.data; });</scr' + 'ipt>'
  [IO.File]::WriteAllText("$hier\kader.html", $k, (New-Object Text.UTF8Encoding $false)); $doel = 'kader.html'; $Breed = [math]::Max($Kader, 520)
}
$url = 'file:///' + ("$hier\$doel" -replace '\\', '/') + $(if ($Hash -and $Kader -le 0) { '#' + $Hash } else { '' })
$arg = @('--headless=new', '--disable-gpu', '--no-first-run', '--allow-file-access-from-files', "--user-data-dir=$hier\profiel", "--window-size=$Breed,$Hoog", '--virtual-time-budget=20000', '--hide-scrollbars')
if ($Foto) { $arg += "--screenshot=$Foto" } else { $arg += '--dump-dom' }
$arg += $url
$p = Start-Process -FilePath $chrome -ArgumentList ($arg | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -Wait -PassThru -NoNewWindow -RedirectStandardOutput "$hier\uit.txt" -RedirectStandardError "$hier\fout.txt"
$uit = if (Test-Path "$hier\uit.txt") { Get-Content "$hier\uit.txt" -Encoding utf8 } else { @() }
if (-not $Foto) { $t = ($uit -join "`n"); if ($t -match '(?s)<pre id="testuit">(.*?)</pre>') { [System.Net.WebUtility]::HtmlDecode($Matches[1]) } else { 'GEEN testuit gevonden; lengte DOM: ' + $t.Length } }


