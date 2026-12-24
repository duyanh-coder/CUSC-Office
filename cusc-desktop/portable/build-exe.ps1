$ErrorActionPreference = "Stop"
$root = "e:\Learning\CDAOffice"
$distDir = Join-Path $root "cusc-app\dist"
$releaseDir = Join-Path $root "release"
$zipPath = Join-Path $root "cusc-desktop\portable\dist.zip"
$exePath = Join-Path $releaseDir "CUSC-OFFICE.exe"
$iconPath = Join-Path $root "cusc-desktop\icons\icon.ico"
$csPath = Join-Path $root "cusc-desktop\portable\Program.cs"
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

New-Item -ItemType Directory -Force $releaseDir | Out-Null
if (Test-Path $zipPath) { Remove-Item -Force $zipPath }

Write-Host "[1/2] Packaging cusc-app/dist into embedded dist.zip..."
Compress-Archive -Path "$distDir\*" -DestinationPath $zipPath -CompressionLevel Optimal

Write-Host "[2/2] Compiling standalone Windows executable: $exePath"
& $csc /nologo /target:winexe /optimize+ /out:"$exePath" /win32icon:"$iconPath" /resource:"$zipPath,CUSC_DIST_ZIP" /reference:System.IO.Compression.dll /reference:System.IO.Compression.FileSystem.dll "$csPath"

if ($LASTEXITCODE -ne 0) { throw "csc.exe build failed with code $LASTEXITCODE" }
Get-Item $exePath | Select-Object Name, FullName, @{Name="SizeMB";Expression={[math]::Round($_.Length / 1MB, 2)}}
