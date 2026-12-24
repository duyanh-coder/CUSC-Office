$ErrorActionPreference = "Stop"
$root = "e:\Learning\CDAOffice"
$distDir = Join-Path $root "cusc-app\dist"
$releaseDir = Join-Path $root "release"
$zipPath = Join-Path $root "cusc-desktop\portable\dist.zip"
$exePath = Join-Path $releaseDir "CUSC-OFFICE.exe"
$iconPath = Join-Path $root "cusc-desktop\icons\icon.ico"
$csPath = Join-Path $root "cusc-desktop\portable\Program.cs"
$wv2Pkg = Join-Path $root "cusc-desktop\portable\wv2pkg"
$coreDll = Join-Path $wv2Pkg "lib\net462\Microsoft.Web.WebView2.Core.dll"
$wfDll = Join-Path $wv2Pkg "lib\net462\Microsoft.Web.WebView2.WinForms.dll"
$loaderDll = Join-Path $wv2Pkg "runtimes\win-x64\native\WebView2Loader.dll"
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

New-Item -ItemType Directory -Force $releaseDir | Out-Null
if (Test-Path $zipPath) { Remove-Item -Force $zipPath }

Write-Host "[1/2] Packaging cusc-app/dist into embedded dist.zip..."
Compress-Archive -Path "$distDir\*" -DestinationPath $zipPath -CompressionLevel Optimal

Write-Host "[2/2] Compiling true native Windows software (Form + WebView2): $exePath"
& $csc /nologo /platform:x64 /target:winexe /optimize+ /out:"$exePath" /win32icon:"$iconPath" `
  /resource:"$zipPath,CUSC_DIST_ZIP" `
  /resource:"$coreDll,WV2_CORE_DLL" `
  /resource:"$wfDll,WV2_WINFORMS_DLL" `
  /resource:"$loaderDll,WV2_LOADER_DLL" `
  /reference:System.Drawing.dll `
  /reference:System.Windows.Forms.dll `
  /reference:System.Web.Extensions.dll `
  /reference:System.IO.Compression.dll `
  /reference:System.IO.Compression.FileSystem.dll `
  /reference:"$coreDll" `
  /reference:"$wfDll" `
  "$csPath"

if ($LASTEXITCODE -ne 0) { throw "csc.exe build failed with code $LASTEXITCODE" }
Get-Item $exePath | Select-Object Name, FullName, @{Name="SizeMB";Expression={[math]::Round($_.Length / 1MB, 2)}}
