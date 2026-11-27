# Use the private SDK installed for this migration when available; otherwise use PATH.
$privateDotnet = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Konverter/dotnet/dotnet.exe'
$repositoryRoot = Split-Path $PSScriptRoot -Parent
$globalJsonPath = Join-Path $repositoryRoot 'global.json'
$requiredVersion = if (Test-Path -LiteralPath $globalJsonPath) {
    (Get-Content -LiteralPath $globalJsonPath -Raw | ConvertFrom-Json).sdk.version
} else {
    $null
}
$privateSdk = if ($requiredVersion) {
    Join-Path (Join-Path (Split-Path $privateDotnet) 'sdk') $requiredVersion
} else {
    $null
}
$usePrivate = (Test-Path -LiteralPath $privateDotnet) -and
    (-not $requiredVersion -or (Test-Path -LiteralPath $privateSdk))
$command = if ($usePrivate) { $privateDotnet } else { 'dotnet' }
& $command @args
exit $LASTEXITCODE
