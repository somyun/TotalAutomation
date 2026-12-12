param(
    [ValidatePattern('^[a-p]{32}$')]
    [string]$ExtensionId = ''
)

$ErrorActionPreference = 'Stop'
$hostName = 'kr.co.humetro.handy_launcher'
$hostDirectory = [IO.Path]::GetFullPath($PSScriptRoot)
$sourcePath = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'HandyLauncher.cs'))
$executablePath = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'HandyLauncher.exe'))
$stagedExecutablePath = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'HandyLauncher.build.exe'))
$interopPath = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'Interop.UIAutomationClient.dll'))
$prebuiltExecutablePath = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'HandyLauncher.dist.exe'))
if (-not (Test-Path -LiteralPath $interopPath)) { throw 'CUIAutomation8 COM interop 어셈블리를 찾지 못했습니다.' }

if (Test-Path -LiteralPath $prebuiltExecutablePath) {
    # 통합자동화(Main.exe)는 릴리스 빌드에서 미리 만든 Host를 함께 배포한다.
    # 배포 PC에서 C# 컴파일을 하지 않으므로 백신 오탐 위험을 줄인다.
    Copy-Item -LiteralPath $prebuiltExecutablePath -Destination $stagedExecutablePath -Force
} else {
    $compilerCandidates = @(
        "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe",
        "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
    )
    $compilerPath = $compilerCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $compilerPath) { throw '.NET Framework C# 컴파일러를 찾지 못했습니다.' }
    & $compilerPath /nologo /target:exe "/out:$stagedExecutablePath" /reference:System.Web.Extensions.dll /reference:System.Security.dll "/reference:$interopPath" $sourcePath
    if ($LASTEXITCODE -ne 0) { throw '핸디웨어 실행 도우미 컴파일에 실패했습니다.' }
}

# 업데이트 중인 기존 Host만 종료한 뒤 새 빌드로 교체한다. Edge 서비스 워커가
# 등록 완료 후 자동으로 다시 연결하므로 Edge 자체를 종료할 필요는 없다.
Get-Process -Name 'HandyLauncher' -ErrorAction SilentlyContinue | Where-Object {
    try { $_.Path -eq $executablePath } catch { $false }
} | Stop-Process -Force
Start-Sleep -Milliseconds 300
Move-Item -LiteralPath $stagedExecutablePath -Destination $executablePath -Force

$registerScript = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'register-native-host.ps1'))
if (-not (Test-Path -LiteralPath $registerScript)) {
    throw "Native Host 등록 스크립트를 찾지 못했습니다: $registerScript"
}
if ($ExtensionId) {
    & $registerScript -ExtensionId $ExtensionId | Out-Null
} else {
    & $registerScript | Out-Null
}

Write-Host "설치 완료: $hostName"
Write-Host 'Edge 확장 프로그램을 다시 로드하세요.'
