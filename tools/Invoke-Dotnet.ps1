# Use the private SDK installed for this migration when available; otherwise use PATH.
$privateDotnet = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Konverter/dotnet/dotnet.exe'
$command = if (Test-Path -LiteralPath $privateDotnet) { $privateDotnet } else { 'dotnet' }
& $command @args
exit $LASTEXITCODE
