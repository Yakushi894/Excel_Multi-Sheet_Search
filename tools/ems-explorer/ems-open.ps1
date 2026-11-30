param([string]$Url)
if (-not $Url) { exit }
$u = $Url -replace '^ems-explorer:', ''
$path = [System.Uri]::UnescapeDataString($u)
if (Test-Path -LiteralPath $path) {
    Start-Process explorer.exe -ArgumentList "/select,`"$path`""
}
