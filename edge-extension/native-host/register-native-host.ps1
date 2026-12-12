param(
    [ValidatePattern('^[a-p]{32}$')]
    [string]$ExtensionId = '',
    [switch]$CheckOnly
)

$ErrorActionPreference = 'Stop'
$hostName = 'kr.co.humetro.handy_launcher'
$hostDirectory = [IO.Path]::GetFullPath($PSScriptRoot)
$extensionDirectory = [IO.Directory]::GetParent($hostDirectory).FullName.TrimEnd('\')
$extensionManifestPath = [IO.Path]::GetFullPath((Join-Path $extensionDirectory 'manifest.json'))
$executablePath = [IO.Path]::GetFullPath((Join-Path $hostDirectory 'HandyLauncher.exe'))
$manifestPath = [IO.Path]::GetFullPath((Join-Path $hostDirectory "$hostName.json"))
$registryPath = "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$hostName"

$extensionIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$installedExtensionIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$previouslyRegisteredIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
if ($ExtensionId) { [void]$extensionIds.Add($ExtensionId) }

$extensionDisplayName = ''
try {
    $extensionDisplayName = [string](Get-Content -LiteralPath $extensionManifestPath -Encoding UTF8 -Raw | ConvertFrom-Json).name
} catch {
    # manifest가 없으면 기존의 정확한 경로/등록 ID 판정만 사용한다.
}

# 컴파일된 EXE는 확장 파일을 LOCALAPPDATA의 고정 런타임 폴더에 푼다. 과거에
# 소스/배포 폴더에서 확장을 로드했다면 Edge에 저장된 path는 새 런타임 폴더와
# 다르지만 확장 ID는 기존 Native Host manifest에 남아 있다. 그 ID를 읽어 경로
# 이동 후에도 같은 확장을 현재 Host에 다시 연결한다.
try {
    $registeredManifestPath = [string](Get-Item -LiteralPath $registryPath -ErrorAction Stop).GetValue('')
    if ($registeredManifestPath -and (Test-Path -LiteralPath $registeredManifestPath)) {
        $registeredManifest = Get-Content -LiteralPath $registeredManifestPath -Encoding UTF8 -Raw | ConvertFrom-Json
        foreach ($origin in @($registeredManifest.allowed_origins)) {
            if ([string]$origin -match '^chrome-extension://([a-p]{32})/$') {
                [void]$previouslyRegisteredIds.Add($Matches[1])
            }
        }
    }
} catch {
    # 최초 설치이거나 이전 등록이 손상된 경우에는 현재 폴더 검색 결과만 사용한다.
}

# 압축해제 확장의 ID는 설치 경로에 따라 달라진다. 설치된 Edge 채널의
# 프로필 설정에서 현재 edge-extension 폴더와 정확히 일치하는 ID를 매번 찾는다.
$edgeUserDataRoots = @(
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge Beta\User Data'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge Dev\User Data'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge SxS\User Data')
) | Select-Object -Unique

foreach ($edgeUserData in $edgeUserDataRoots) {
    if (-not (Test-Path -LiteralPath $edgeUserData)) { continue }
    Get-ChildItem -LiteralPath $edgeUserData -File -Recurse -Depth 2 -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -in @('Preferences', 'Secure Preferences') } |
        ForEach-Object {
        try {
            $preferences = Get-Content -LiteralPath $_.FullName -Encoding UTF8 -Raw | ConvertFrom-Json
            $settings = $preferences.extensions.settings
            if (-not $settings) { return }
            foreach ($property in $settings.PSObject.Properties) {
                # 삭제 후 ID 키만 null로 남는 항목은 설치 기록이 아니다.
                # 이전 Native Host ID와의 교집합에도 포함하지 않는다.
                if ($null -eq $property.Value -or
                    (-not $property.Value.path -and -not $property.Value.manifest)) {
                    continue
                }
                if ($property.Name -match '^[a-p]{32}$') {
                    [void]$installedExtensionIds.Add($property.Name)
                }
                $configuredPath = [string]$property.Value.path
                if (-not $configuredPath) { continue }
                try {
                    if (-not [IO.Path]::IsPathRooted($configuredPath)) {
                        $configuredPath = Join-Path $_.DirectoryName $configuredPath
                    }
                    $configuredPath = [IO.Path]::GetFullPath($configuredPath).TrimEnd('\')
                } catch { continue }
                if ($configuredPath -ieq $extensionDirectory -and $property.Name -match '^[a-p]{32}$') {
                    [void]$extensionIds.Add($property.Name)
                    continue
                }

                # EXE 변환 전 소스 폴더 등 다른 위치에서 로드한 동일 확장도 찾는다.
                # 압축해제 확장은 경로가 바뀌면 ID가 달라질 수 있으므로 경로 자체가
                # 아니라 실제 기존 폴더의 manifest 이름을 비교해야 한다.
                if ($extensionDisplayName -and $property.Name -match '^[a-p]{32}$') {
                    try {
                        $configuredManifestPath = Join-Path $configuredPath 'manifest.json'
                        $configuredName = [string](Get-Content -LiteralPath $configuredManifestPath -Encoding UTF8 -Raw | ConvertFrom-Json).name
                        if ($configuredName -ceq $extensionDisplayName) {
                            [void]$extensionIds.Add($property.Name)
                        }
                    } catch {
                        # 삭제됐거나 읽을 수 없는 확장 폴더는 건너뛴다.
                    }
                }
            }
        } catch {
            # 잠겨 있거나 손상된 다른 프로필은 건너뛰고 나머지 프로필을 계속 확인한다.
        }
    }
}

# 이전에 등록했던 ID 중 현재 Edge 프로필에도 실제로 존재하는 것만 승계한다.
# 레지스트리에 남은, 이미 삭제된 확장을 설치된 것으로 오인하지 않게 교집합을 쓴다.
foreach ($registeredId in $previouslyRegisteredIds) {
    if ($installedExtensionIds.Contains($registeredId)) {
        [void]$extensionIds.Add($registeredId)
    }
}

if ($extensionIds.Count -eq 0) {
    throw '설치된 문서조회 도우미 Edge 확장 ID를 찾지 못했습니다. edge://extensions에서 압축해제된 확장 프로그램을 먼저 로드하세요.'
}

if ($CheckOnly) {
    [pscustomobject]@{
        Installed = $true
        ExtensionDirectory = $extensionDirectory
        ExtensionIds = @($extensionIds | Sort-Object)
    }
    return
}

if (-not (Test-Path -LiteralPath $executablePath)) {
    throw "Native Host 실행 파일을 찾지 못했습니다: $executablePath"
}

$manifest = [ordered]@{
    name = $hostName
    description = 'HUMETRO Handy xsclient8 protocol launcher'
    # Windows용 Native Messaging Host의 실행 파일 경로는 절대경로로 기록한다.
    # 프로젝트나 배포 폴더가 이동하면 이 스크립트를 다시 실행해 새 위치로 갱신한다.
    path = $executablePath
    type = 'stdio'
    allowed_origins = @($extensionIds | Sort-Object | ForEach-Object { "chrome-extension://$_/" })
} | ConvertTo-Json -Depth 4
[IO.File]::WriteAllText($manifestPath, $manifest, [Text.UTF8Encoding]::new($false))

# Edge 규격상 레지스트리 값은 매니페스트의 절대경로여야 한다. 매 실행 시
# 현재 스크립트 위치로 갱신하므로 프로젝트 폴더가 이동해도 이전 경로가 남지 않는다.
New-Item -Path $registryPath -Force | Out-Null
Set-Item -Path $registryPath -Value $manifestPath

[pscustomobject]@{
    ManifestPath = $manifestPath
    ExecutablePath = $executablePath
    ExtensionIds = @($extensionIds | Sort-Object)
}
