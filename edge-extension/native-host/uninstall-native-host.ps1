$ErrorActionPreference = 'Stop'
$hostName = 'kr.co.humetro.handy_launcher'
$registryPath = "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$hostName"
if (Test-Path -LiteralPath $registryPath) { Remove-Item -LiteralPath $registryPath -Recurse -Force }
Write-Host "등록 해제 완료: $hostName"
