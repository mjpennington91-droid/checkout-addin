# Points the manifest at where this folder is hosted, for example:
#   powershell -ExecutionPolicy Bypass -File .\tools\set-host.ps1 -Url https://yourname.github.io/checkout-addin
# Writes manifest.hosted.xml (the file you upload to Outlook) and leaves manifest.xml as the template.
param([Parameter(Mandatory = $true)][string]$Url)
$Url = $Url.TrimEnd("/")
if ($Url -notmatch '^https://[^\s/]+') { throw "The address must start with https:// (Outlook only loads add-ins over HTTPS)." }
$root = Join-Path $PSScriptRoot ".."
$src = Join-Path $root "manifest.xml"
$out = Join-Path $root "manifest.hosted.xml"
$xml = [System.IO.File]::ReadAllText($src)
$origin = ([Uri]$Url).GetLeftPart([UriPartial]::Authority)
# AppDomain takes the origin only; every other address takes the full folder address
$xml = $xml.Replace("<AppDomain>https://YOUR-HOST</AppDomain>", "<AppDomain>$origin</AppDomain>")
$xml = $xml.Replace("https://YOUR-HOST", $Url)
[System.IO.File]::WriteAllText($out, $xml, (New-Object System.Text.UTF8Encoding($false)))
[xml]$check = $xml   # fails loudly if the result isn't well-formed XML
Write-Output "Wrote $out for $Url"
