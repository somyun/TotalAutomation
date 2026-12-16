#Requires AutoHotkey v2.0

; ==============================================================================
; 브라우저 통합연결 커넥터(Edge 확장, 조회도우미와 공용) 설치·업데이트
; 조회도우미와 같은 폴더(%LOCALAPPDATA%\Humetro\DocsAuto\edge-extension)를 써서
; 같은 확장 ID와 Native Host를 공유한다. 설치 UI는 EdgeInstaller.ahk(조회도우미 install.ahk)를 쓴다.
; ==============================================================================
global EDGE_EXTENSION_BUNDLED_VERSION := "0.6.2"
global EdgeExtensionSetupAsked := false

; EdgeInstaller.ahk가 설치 후 확장이 최신인지 확인할 때 호출한다.
EdgeExtensionBridgeProbe(timeoutMs := 1500) {
    return EdgeBridge.IsReady() && EdgeBridge.HostSupportsSessionSharing()
        && EdgeBridge.ExtensionVersion(timeoutMs) >= EdgeBridge.RequiredExtensionVersion
}

; 설치된 확장 파일이 번들보다 오래되었거나 없으면 내장 파일로 교체한다. 교체했으면 true.
PrepareEdgeExtensionFiles() {
    global DOCS_EXTENSION_DIR, EDGE_EXTENSION_BUNDLED_VERSION
    installedVersion := ReadEdgeExtensionManifestVersion(DOCS_EXTENSION_DIR "\manifest.json")
    if (CompareEdgeExtensionVersion(installedVersion, EDGE_EXTENSION_BUNDLED_VERSION) >= 0
        && FileExist(DOCS_EXTENSION_DIR "\native-host\HandyLauncher.dist.exe"))
        return false

    for directory in [DOCS_EXTENSION_DIR, DOCS_EXTENSION_DIR "\icons", DOCS_EXTENSION_DIR "\native-host"] {
        if !DirExist(directory)
            DirCreate(directory)
    }
    _InstallEdgeExtensionFiles()
    LogDebug("[Edge확장] 확장 파일 교체 | " (installedVersion = "" ? "(없음)" : installedVersion) " -> " EDGE_EXTENSION_BUNDLED_VERSION)
    return true
}

_InstallEdgeExtensionFiles() {
    global DOCS_EXTENSION_DIR
    ; 비컴파일 실행 시 FileInstall은 A_ScriptDir 기준 저장소 파일을 복사한다(작업 폴더와 무관).
    ; manifest.json이 참조하는 파일이 하나라도 빠지면 Edge가 확장 전체를 로드하지 못하므로
    ; 확장 폴더에 파일을 추가하면 여기에도 추가한다.
    FileInstall("edge-extension\background.js", DOCS_EXTENSION_DIR "\background.js", 1)
    FileInstall("edge-extension\worklog-runner.js", DOCS_EXTENSION_DIR "\worklog-runner.js", 1)
    FileInstall("edge-extension\app.html", DOCS_EXTENSION_DIR "\app.html", 1)
    FileInstall("edge-extension\app.css", DOCS_EXTENSION_DIR "\app.css", 1)
    FileInstall("edge-extension\app.js", DOCS_EXTENSION_DIR "\app.js", 1)
    FileInstall("edge-extension\auto-circulation-badge.js", DOCS_EXTENSION_DIR "\auto-circulation-badge.js", 1)
    FileInstall("edge-extension\mail-popup-bridge.js", DOCS_EXTENSION_DIR "\mail-popup-bridge.js", 1)
    FileInstall("edge-extension\icons\mail-new.png", DOCS_EXTENSION_DIR "\icons\mail-new.png", 1)
    FileInstall("edge-extension\icons\mail-unread.png", DOCS_EXTENSION_DIR "\icons\mail-unread.png", 1)
    FileInstall("edge-extension\icons\mail-read.png", DOCS_EXTENSION_DIR "\icons\mail-read.png", 1)
    FileInstall("edge-extension\icons\mail-attachment.png", DOCS_EXTENSION_DIR "\icons\mail-attachment.png", 1)
    FileInstall("edge-extension\icons\icon16.png", DOCS_EXTENSION_DIR "\icons\icon16.png", 1)
    FileInstall("edge-extension\icons\icon32.png", DOCS_EXTENSION_DIR "\icons\icon32.png", 1)
    FileInstall("edge-extension\icons\icon48.png", DOCS_EXTENSION_DIR "\icons\icon48.png", 1)
    FileInstall("edge-extension\icons\icon128.png", DOCS_EXTENSION_DIR "\icons\icon128.png", 1)
    FileInstall("edge-extension\icons\document-button.png", DOCS_EXTENSION_DIR "\icons\document-button.png", 1)
    FileInstall("edge-extension\icons\문서.ico", DOCS_EXTENSION_DIR "\icons\문서.ico", 1)
    FileInstall("edge-extension\native-host\HandyLauncher.cs", DOCS_EXTENSION_DIR "\native-host\HandyLauncher.cs", 1)
    ; 릴리스 빌드(ReleaseBuilder)에서 미리 만든 Host. 배포 PC에서는 컴파일하지 않는다.
    FileInstall("edge-extension\native-host\HandyLauncher.exe", DOCS_EXTENSION_DIR "\native-host\HandyLauncher.dist.exe", 1)
    if !FileExist(DOCS_EXTENSION_DIR "\native-host\Interop.UIAutomationClient.dll")
        FileInstall("edge-extension\native-host\Interop.UIAutomationClient.dll", DOCS_EXTENSION_DIR "\native-host\Interop.UIAutomationClient.dll", 1)
    FileInstall("edge-extension\native-host\Interop.UIAutomationClient.LICENSE.txt", DOCS_EXTENSION_DIR "\native-host\Interop.UIAutomationClient.LICENSE.txt", 1)
    FileInstall("edge-extension\native-host\install-native-host.ps1", DOCS_EXTENSION_DIR "\native-host\install-native-host.ps1", 1)
    FileInstall("edge-extension\native-host\register-native-host.ps1", DOCS_EXTENSION_DIR "\native-host\register-native-host.ps1", 1)
    FileInstall("edge-extension\native-host\uninstall-native-host.ps1", DOCS_EXTENSION_DIR "\native-host\uninstall-native-host.ps1", 1)
    ; manifest는 마지막에 기록해 중간 실패 시 다음 실행에서 다시 교체되게 한다.
    FileInstall("edge-extension\manifest.json", DOCS_EXTENSION_DIR "\manifest.json", 1)
}

; 시작 시 한 번: 확장 파일을 준비하고, Edge에 커넥터가 아예 설치되어 있지 않은지 확인한다.
; 설치되어 있으면(연결 끊김·업데이트 필요 포함) false — 그 경우는 Main.ahk의 StartupConnectorCheck가 연결 복구 창으로 처리한다.
EdgeExtensionInstallNeeded() {
    try PrepareEdgeExtensionFiles()
    catch as err {
        LogDebug("[Edge확장] 확장 파일 준비 실패: " DescribeError(err))
        return false
    }
    try {
        if IsExtensionInstalledWithoutOpeningEdge()
            return false
    } catch {
        return false
    }
    LogDebug("[Edge확장] 커넥터 미설치 - 시작 시 설치 안내")
    return true
}

; 시작 후 한 번 확인한다. 세션 공유가 준비되지 않았으면 설치 창(설치/닫기)을 띄운다.
; 닫으면 기존 방식(앱 직접 로그인)으로 계속 동작한다.
CheckEdgeExtensionSetup(*) {
    global EdgeExtensionSetupAsked
    updated := false
    try updated := PrepareEdgeExtensionFiles()
    catch as err {
        LogDebug("[Edge확장] 확장 파일 준비 실패: " DescribeError(err))
        return
    }
    try {
        if !updated && EdgeBridge.EnsureRunning() && EdgeExtensionBridgeProbe(3000) {
            LogDebug("[Edge확장] 세션 공유 준비 완료")
            return
        }
    }
    if EdgeExtensionSetupAsked
        return
    EdgeExtensionSetupAsked := true
    LogDebug("[Edge확장] 세션 공유 미준비 | 파일교체=" updated)
    RunExtensionInstaller(OnEdgeExtensionInstallerDone, true)
}

OnEdgeExtensionInstallerDone(succeeded := true, *) {
    global MainGui
    LogDebug("[Edge확장] 설치기 종료 | 세션공유=" (EdgeExtensionBridgeProbe(3000) ? "준비" : "미준비"))
    try {
        MainGui.Show()
        WinActivate("ahk_id " MainGui.Hwnd)
    }
}

ReadEdgeExtensionManifestVersion(path) {
    try {
        manifest := JSON.parse(FileRead(path, "UTF-8"))
        return String(manifest["version"])
    }
    return ""
}

; a<b 이면 -1, 같으면 0, a>b 이면 1. 빈 값은 가장 낮은 버전으로 본다.
CompareEdgeExtensionVersion(a, b) {
    if (a = b)
        return 0
    if (a = "")
        return -1
    if (b = "")
        return 1
    partsA := StrSplit(a, ".")
    partsB := StrSplit(b, ".")
    loop Max(partsA.Length, partsB.Length) {
        valueA := A_Index <= partsA.Length && IsInteger(partsA[A_Index]) ? Integer(partsA[A_Index]) : 0
        valueB := A_Index <= partsB.Length && IsInteger(partsB[A_Index]) ? Integer(partsB[A_Index]) : 0
        if (valueA != valueB)
            return valueA < valueB ? -1 : 1
    }
    return 0
}
