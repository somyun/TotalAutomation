#Requires AutoHotkey v2.0
#SingleInstance Off
; 배포 검사 모드: 설정/로그인/업데이트/UI 실행 없이 내장 RFC EXE만 추출·검증한다.
if A_Args.Length = 1 && A_Args[1] = "--verify-sap-package" {
    try {
        ; 릴리스 빌드는 SAPRFC.exe 자체 버전 검사를 먼저 수행한다.
        ; 여기서는 중첩 프로세스 실행 없이 내장 파일의 추출 가능 여부만 확인한다.
        InstallSapRfcHelper(false)
        ExitApp(0)
    } catch as err {
        try FileAppend(err.Message "`n", A_ScriptDir "\package-verification-error.log", "UTF-8")
        ExitApp(1)
    }
}
; UAC 승격 프로세스는 현재 대화형 사용자의 HKCU 대신 대상 SID 하이브에만
; Edge 백그라운드 정책을 기록하고 종료한다. 메인 앱 초기화/단일 인스턴스와 분리한다.
if A_Args.Length = 2 && A_Args[1] = "--set-edge-background-mode" {
    try {
        targetSid := A_Args[2]
        if !RegExMatch(targetSid, "^S-1-(?:\d+-)+\d+$")
            throw Error("Windows 사용자 SID 형식이 올바르지 않습니다.")
        targetPolicyKey := "HKU\" targetSid "\Software\Policies\Microsoft\Edge"
        currentValue := ""
        try currentValue := RegRead(targetPolicyKey, "BackgroundModeEnabled")
        catch
            currentValue := ""
        if currentValue != 1
            RegWrite(1, "REG_DWORD", targetPolicyKey, "BackgroundModeEnabled")
        ExitApp(0)
    } catch as err {
        MsgBox("Edge 백그라운드 모드 설정에 실패했습니다.`n`n" err.Message,
            "통합자동화 - 권한 설정 실패", "Iconx")
        ExitApp(1)
    }
}
DetectHiddenWindows True
SetTitleMatchMode 3
hMutex := DllCall("CreateMutex", "ptr", 0, "int", false, "str", "통합자동화 ahk_exe main.exe", "ptr")
if (DllCall("GetLastError") = 183) {
    ; 기존 프로세스 깨우기
    DetectHiddenWindows False
    isHidden := !WinExist("통합자동화 ahk_exe main.exe")
    DetectHiddenWindows True
    if WinExist("통합자동화 ahk_exe main.exe") {
        if (isHidden) {
            ; 트레이 상태: 암호 요구 메시지 전송
            PostMessage(0x8500, 0, 0, , "통합자동화 ahk_exe main.exe")
        } else {
            ; 일반 창 상태: 활성화만
            WinShow()
            WinActivate()
        }
    }
    ExitApp
}
DetectHiddenWindows false
SetTitleMatchMode 2

#Include "Lib\JSON.ahk"
#Include "Lib\WebView2.ahk"
#Include "Lib\CryptAES.ahk"
#Include "Lib\UIA.ahk"
#Include "Lib\UIA_Browser.ahk"
#Include "Lib\OCR.ahk"
#Include "Lib\Gdip_All.ahk"
#Include "Lib\TrayToast.ahk"

#Include "Lib\SecretStore.ahk"
#Include "세션관리.ahk"
#Include "로그인관리.ahk"
#Include "단축기능.ahk"
#Include "유저로그인.ahk"
#Include "URL.ahk"
#Include "선로출입.ahk"
#Include "승인정보조회.ahk"
#Include "철도운행협의서조회.ahk"
#Include "차량일지.ahk"
#Include "Lib\WorkLogForm.ahk"
#Include "업무일지.ahk"
#Include "ERP점검.ahk"
#Include "설정관리.ahk"
#Include "헤드리스.ahk"
#Include "Lib\LocationImportService.ahk"
#Include "Lib\SapRfcRelease.ahk"
#Include "Lib\SapRfcService.ahk"
#Include "Lib\MaterialLocationService.ahk"
; Edge 확장(조회도우미와 공유) 설치기: 조회도우미 install.ahk를 포함 모드로 사용한다.
global INSTALL_INCLUDED_MODE := true
global DOCS_EXTENSION_DIR := EnvGet("LOCALAPPDATA") "\Humetro\DocsAuto\edge-extension"
global InstallerBridgeProbe := EdgeExtensionBridgeProbe
#Include "EdgeInstaller.ahk"
#Include "Lib\EdgeExtensionSetup.ahk"

; ==============================================================================
; 컴파일러 지시문
; ==============================================================================
;@Ahk2Exe-SetVersion 3.7.1.0
;@Ahk2Exe-SetProductVersion v3.7.1
;@Ahk2Exe-SetDescription 통합자동화
; ==============================================================================
; ==============================================================================
; 초기화
; ==============================================================================
global AppVersion := "v3.7.1"
global wvc := ""
global wv := ""
global MainGui := ""
global LoadingGui := ""
global SettingsConfirmGui := ""
global SettingsConfirmRequestId := ""
global PendingAutoWorkerImport := 0

if !ConfigManager.Load()
    ExitApp

; 매크로 후 Reload로 다시 시작했다면 이전 프로세스가 넘긴 2차 비밀번호를 메모리 보관소로 옮긴다.
SecretStore.RestoreAfterReload()

; 복호화 실패로 암호가 초기화되었을 경우 알림 메시지 출력
if (ConfigManager.NeedsPasswordReset) {
    LogDebug("[경고] 저장 비밀번호 복호화 실패 - 비밀번호 초기화")
    MsgBox("다른 PC나 다른 Windows 사용자로 옮겨진 설정이라`n저장된 비밀번호를 읽을 수 없어 초기화했습니다.`n`n로그인할 때 통합 비밀번호를, SAP 작업 때 SAP 비밀번호를 다시 입력받습니다.", "보안 알림", "Iconi")
}

; ==============================================================================
; 구버전 찌꺼기 파일 정리 (블랙리스트 방식)
; ==============================================================================
CleanupLegacyFiles() {
    legacyDirs := [
        A_ScriptDir "\automation",
        A_ScriptDir "\node",
        A_ScriptDir "\node_modules"
    ]

    legacyFiles := [
        A_ScriptDir "\dist.zip",
        A_ScriptDir "\temp_node_pkg.zip"
    ]

    for dir in legacyDirs {
        if DirExist(dir)
            try DirDelete(dir, true) ; true = 하위 파일까지 강제 삭제
    }

    for file in legacyFiles {
        if FileExist(file)
            try FileDelete(file)
    }
}
CleanupLegacyFiles()

; ==============================================================================
; [Self-Bootstrapping] 필수 파일 내장 및 추출
; ==============================================================================
; 설명: 컴파일된 Main.exe는 아래 파일들을 내장하고 있으며, 실행 시마다 최신 버전으로 덮어씁니다.
; 이를 통해 Main.exe만 배포해도 모든 구성요소가 자동으로 업데이트됩니다.
if (A_IsCompiled) {
    try {
        InstallSapRfcHelper()
    } catch {
        SapRfcService.Ready := false
        MsgBox("SAPRFC.exe 설치 또는 버전 확인에 실패했습니다. SAP 조회 종료 후 프로그램을 다시 실행해주세요.", "SAP 조회 모듈 설치 오류", "Iconx")
    }
    try {
        ; 1. 실행 파일 (updater.exe, 세션BG.exe)
        FileInstall("Updater.exe", A_ScriptDir "\Updater.exe", 1)
        FileInstall("세션BG.exe", A_ScriptDir "\세션BG.exe", 1)
        if !DirExist(A_ScriptDir "\Lib")
            DirCreate(A_ScriptDir "\Lib")
        FileInstall("Lib\JSON.ahk", A_ScriptDir "\Lib\JSON.ahk", 1)

        ; 2. 라이브러리 (DLL)
        if !DirExist(A_ScriptDir "\Lib\64bit")
            DirCreate(A_ScriptDir "\Lib\64bit")
        FileInstall("Lib\64bit\WebView2Loader.dll", A_ScriptDir "\Lib\64bit\WebView2Loader.dll", 1)

        ; 3. UI 리소스
        if !DirExist(A_ScriptDir "\ui\img")
            DirCreate(A_ScriptDir "\ui\img")
        if !DirExist(A_ScriptDir "\ui\assets")
            DirCreate(A_ScriptDir "\ui\assets")

        FileInstall("ui\index.html", A_ScriptDir "\ui\index.html", 1)
        FileInstall("ui\app.js", A_ScriptDir "\ui\app.js", 1)
        FileInstall("ui\style.css", A_ScriptDir "\ui\style.css", 1)
        FileInstall("ui\img\loading.gif", A_ScriptDir "\ui\img\loading.gif", 1)
        FileInstall("ui\assets\icon.ico", A_ScriptDir "\ui\assets\icon.ico", 1)

        ;4. UI 라이브러리
        if !DirExist(A_ScriptDir "\ui\lib")
            DirCreate(A_ScriptDir "\ui\lib")
        FileInstall("ui\lib\vue.global.prod.js", A_ScriptDir "\ui\lib\vue.global.prod.js", 1)

    } catch as e {
        ; 파일 사용 중 등으로 실패할 경우 로그만 남기고 진행 (치명적이지 않음)
        LogDebug("내장 파일 추출 경고: " e.Message)
    }
}

InstallSapRfcHelper(verifyHelper := true) {
    SapRfcService.Ready := false
    if ProcessExist("SAPRFC.exe")
        throw Error("실행 중인 SAP 조회가 있습니다.")
    FileInstall("SAPRFC.exe", A_ScriptDir "\SAPRFC.exe", 1)
    if verifyHelper
        SapRfcService.VerifyHelper()
    SapRfcService.Ready := true
}

; 업데이트 확인 (차단 대기) - 컴파일된 경우(프로덕션 모드)에만 실행
skipUpdate := false
for arg in A_Args {
    if (arg = "/skipupdate")
        skipUpdate := true
}

if (A_IsCompiled && !skipUpdate) {
    updaterExe := A_ScriptDir "\Updater.exe"
    if FileExist(updaterExe) {
        try RunWait(updaterExe)
    }
}

; ------------------------------------------------------------------------------
; 초기화 시퀀스 (비동기 호출)
; ------------------------------------------------------------------------------
PerformReadySequence() {

    profiles := ConfigManager.GetProfiles()

    ; 기존 로직 재사용: 현재 시점의 근무조 컨텍스트 가져오기
    context := WorkLogManager.GetCurrentContext()
    loginShift := context["current"] "조"

    ; 출근 버퍼 시간대(08:30~09:00, 17:30~18:00)에는 출근하는(다음) 근무조를 우선함
    timeVal := Integer(FormatTime(A_Now, "H")) * 100 + Integer(FormatTime(A_Now, "m"))
    if ((timeVal >= 830 && timeVal <= 900) || (timeVal >= 1730 && timeVal <= 1800)) {
        loginShift := context["next"] "조"
    }

    preSelectUid := ConfigManager.Get("appSettings.lastUser_" loginShift, "")

    ; 호환성을 위해 기존 lastUser 도 확인 (최초 실행 시 등)
    if (preSelectUid == "") {
        preSelectUid := ConfigManager.Get("appSettings.lastUser", "")
    }

    payload := Map("type", "initLogin", "users", profiles, "preSelectUid", preSelectUid)
    wv.PostWebMessageAsJson(JSON.stringify(payload))

    ; 자동 로그인 복구 초기화
    restartFile := A_ScriptDir "\.restart_login"
    if FileExist(restartFile) {
        try {
            savedID := FileRead(restartFile)
            FileDelete(restartFile)
            ; 재시작 복구 로그인은 이전 프로세스가 넘긴 2차 비밀번호가 있을 때만 한다(없으면 로그인 화면).
            if (savedID != "" && SecretStore.Has("pw2")) {
                ; 복구 로그인 시에도 AHK 내부 상태 동기화 (아래의 로그인 처리와 동일)
                ConfigManager.Set("appSettings.lastUser", savedID)

                userRoot := ConfigManager.GetUserRoot(savedID)
                profile := userRoot.Has("profile") ? userRoot["profile"] : Map("id", savedID, "name", "Unknown")
                ConfigManager.CurrentUser := profile

                ; 근무조별 마지막 유저 저장
                if (profile.Has("team") && profile["team"] != "") {
                    ConfigManager.Set("appSettings.lastUser_" profile["team"], savedID)
                }

                LoadConfigData()

                payload := Map("type", "loginSuccess", "profile", ConfigManager.UiProfile(profile))

                jsonResp := JSON.stringify(payload)
                wv.PostWebMessageAsJson(jsonResp)

                ; [추가] 근무 조 정보 전송 (복구 시에도 업데이트)
                userTeam := profile.Has("team") ? profile["team"] : ""
                shiftContext := WorkLogManager.GetCurrentContext(userTeam)
                shiftPayload := Map("type", "updateShiftStatus", "data", shiftContext)
                wv.PostWebMessageAsJson(JSON.stringify(shiftPayload))

                ; UI 상태 복원 (로그인 복구 후 실행)
                stateFile := A_ScriptDir "\.restore_state.json"
                if FileExist(stateFile) {
                    try {
                        jsonStr := FileRead(stateFile)
                        FileDelete(stateFile)
                        if (jsonStr != "") {
                            state := JSON.parse(jsonStr)
                            payload := Map("type", "restoreUiState", "data", state)
                            wv.PostWebMessageAsJson(JSON.stringify(payload))
                        }
                    }
                }

                ; 저장 CookieJar 검증 또는 통합 세션 재획득은 백그라운드에서 수행한다.
                if (profile.Has("webPW") && profile["webPW"] != "")
                    SessionManager.AcquireAsync(LoginFlow.SessionUser(profile), AutoImportWorkersOnLogin)

                ; 작업보고.sap 파일 갱신 (자동 로그인)
                UpdateSapFile(savedID)

                ; 자동 종료 타이머 시작
                StartAutoExitTimer(profile)
            }
        }
    }

    ; Firestore FormList는 WebView2에서 실시간 구독하며,
    ; AHK는 받은 목록을 로컬에서 날짜별로 계산한다.
    ERP점검.StartRealtimeStatus()
}

; ==============================================================================
; 유틸리티 함수
; ==============================================================================
LogDebug(text) {
    try {
        FileAppend(FormatTime(A_Now, "yyyy-MM-dd HH:mm:ss") " [Main] " text "`n", A_ScriptDir "\debug_main.txt",
        "UTF-8")
    }
}

UnzipFile(zipPath, destDir) {
    shell := ComObject("Shell.Application")
    if !DirExist(destDir)
        DirCreate(destDir)

    try {
        zipFolder := shell.NameSpace(zipPath)
        destFolder := shell.NameSpace(destDir)

        if (zipFolder && destFolder) {
            ; 4 (No Progress UI) + 16 (Yes to All)
            destFolder.CopyHere(zipFolder.Items, 20)
            Sleep 1000
        }
    } catch as e {
        throw Error("Unzip failed: " e.Message)
    }
}

; ==============================================================================
; 예외 진단 로그
; 매크로 진행 단계를 기록해 두고, 처리되지 않은 예외가 발생하면 단계와 위치를
; debug_main.txt에 남긴다. err.Extra에는 입력값이 들어갈 수 있으므로 기록하지 않는다.
; ==============================================================================
global MacroStep := ""

SetMacroStep(step) {
    global MacroStep
    MacroStep := step
    if (step != "")
        LogDebug("[단계] " step)
}

DescribeError(err) {
    if !IsObject(err)
        return String(err)
    message := err.HasProp("Message") ? err.Message : ""
    what := err.HasProp("What") ? err.What : ""
    line := err.HasProp("Line") ? err.Line : ""
    file := ""
    if err.HasProp("File") {
        SplitPath(err.File, &file)
    }
    return Type(err) ": " message " | what=" what " | " file ":" line
}

LogUnhandledError(err, mode) {
    global MacroStep
    try {
        LogDebug("[예외] " DescribeError(err) (MacroStep != "" ? " | step=" MacroStep : "") " | mode=" mode)
        if IsObject(err) && err.HasProp("Stack") && err.Stack != ""
            LogDebug("[예외 스택] " StrReplace(Trim(err.Stack, "`r`n "), "`n", " <- "))
    }
    return 0 ; 기본 오류 대화상자 동작은 유지한다.
}
OnError(LogUnhandledError)

LogDebug("========== Main.ahk 시작 ==========")

; ==============================================================================
; 창 및 트레이 도우미
; ==============================================================================
OnWindowClose(*) {
    if (ConfigManager.GetCurrentUserID() == "") {
        OnExitApp()
    }
    MainGui.Hide()
    ; Windows 기본 알림 대신 열기/종료 버튼이 있는 자체 알림 상자를 바로 표시한다(3초 후 자동 닫힘).
    TrayToast.Show("시스템 트레이에서 실행 중입니다", RestoreWindow, OnExitApp)
}

RestoreWindow(*) {
    TrayToast.Close()
    if !IsObject(MainGui) ; 시작 시 커넥터 설치 창이 떠 있는 동안에는 메인 창이 아직 없다.
        return
    MainGui.Show()
    WinActivate("ahk_id " MainGui.Hwnd)
    try wv.PostWebMessageAsJson('{"type": "requireAuth"}')
}
OnMessage(0x8500, RestoreWindow)

; 2. 메인 창
; 브라우저 통합연결 커넥터(Edge 확장) 연결을 사용자 선택(로그인) 화면보다 먼저 확인한다.
; 미설치면 설치 창, 설치되어 있지만 연결이 안 되면(업데이트·끊김) 연결 복구 창을 띄우고,
; 연결이 확인된 뒤에만 메인 창을 띄운다. /offline 실행은 확인하지 않는다.
StartupConnectorCheck()

StartupConnectorCheck() {
    global EdgeExtensionSetupAsked
    for arg in A_Args {
        if (arg = "/offline") {
            ShowMainWindow()
            return
        }
    }
    updated := false
    try updated := PrepareEdgeExtensionFiles()
    catch as err
        LogDebug("[Edge확장] 확장 파일 준비 실패: " DescribeError(err))
    if EdgeExtensionInstallNeeded() {
        RunExtensionInstaller(OnStartupExtensionInstallerDone)
        return
    }
    if (!updated && StartupConnectorReady()) {
        LogDebug("[Edge확장] 시작 시 연결 확인 완료")
        ShowMainWindow()
        return
    }
    EdgeExtensionSetupAsked := true
    LogDebug("[Edge확장] 시작 시 연결 미확인 - 연결 복구 안내 | 파일교체=" updated)
    RunExtensionInstaller(OnStartupExtensionInstallerDone, true)
}

; Edge를 깨워 커넥터 응답을 확인한다. 확인하는 동안 작은 안내 창을 띄운다.
StartupConnectorReady() {
    splash := Gui("+AlwaysOnTop -Caption +ToolWindow +Border")
    splash.BackColor := "1F3A5F"
    splash.SetFont("s10 cFFFFFF", "Malgun Gothic")
    splash.Add("Text", "x18 y14 w260", "브라우저 통합연결 커넥터 확인 중…")
    splash.Show("w296 h48 NA")
    ready := false
    try {
        if EdgeBridge.EnsureRunning(8000) {
            loop 3 {
                if EdgeExtensionBridgeProbe(3000) {
                    ready := true
                    break
                }
                Sleep(500)
            }
        }
    }
    try splash.Destroy()
    return ready
}

; 시작 시 설치·복구 창이 닫히면 연결을 다시 확인하고, 확인되면 메인 창을 띄운다.
OnStartupExtensionInstallerDone(succeeded := false, *) {
    global EdgeExtensionSetupAsked
    EdgeExtensionSetupAsked := true ; 같은 실행에서 메인 창 뒤 확인 창을 다시 띄우지 않는다.
    ready := StartupConnectorReady()
    LogDebug("[Edge확장] 시작 설치 창 종료 | 완료=" (succeeded ? "Y" : "N") " | 연결=" (ready ? "Y" : "N"))
    if !ready {
        answer := MsgBox("브라우저 통합연결 커넥터 연결이 확인되지 않았습니다.`n`n[다시 시도]: 연결 복구 창을 다시 엽니다.`n[취소]: 프로그램을 종료합니다.",
            "커넥터 연결", "RetryCancel Icon! 262144")
        if (answer = "Retry") {
            RunExtensionInstaller(OnStartupExtensionInstallerDone, true)
            return
        }
        ExitApp()
    }
    ShowMainWindow()
    try WinActivate("ahk_id " MainGui.Hwnd)
}

; ==============================================================================
; 메인 로직
; ==============================================================================
ShowMainWindow() {
    global MainGui, wvc, wv

    ; 테두리 없는 창 생성
    ; 크기 조절 가능한 테두리 없는 창 생성 (WS_THICKFRAME = +Resize, 0x00040000)
    ; 이를 통해 캡션 없이도 표준 Windows 10/11 그림자 효과를 사용할 수 있습니다.
    ; 필요한 경우 OnMessage를 통해 수동으로 크기 조절을 방지할 수 있지만, 현재는 최신 앱 동작에 따라 허용합니다.
    ; 인수 확인
    titleSuffix := ""
    for arg in A_Args {
        if (arg = "/offline")
            titleSuffix := " - 오프라인 모드"
    }

    ;MainGui := Gui("-Caption +Resize", "통합자동화 " AppVersion titleSuffix)
    MainGui := Gui("-Caption +Resize", "통합자동화")
    MainGui.SetFont("S10", "Malgun Gothic")
    MainGui.BackColor := "FFFFFF"

    ; 이벤트 핸들러
    MainGui.OnEvent("Close", OnWindowClose)
    MainGui.OnEvent("Size", OnGuiSize)

    ; 트레이 메뉴 설정
    A_TrayMenu.Delete() ; 기본값 지우기
    A_TrayMenu.Add("열기", RestoreWindow)
    A_TrayMenu.Add("종료", OnExitApp)
    A_TrayMenu.Default := "열기"
    A_TrayMenu.ClickCount := 1 ; 한 번 클릭으로 복원

    ; 초기 단축키 설정 및 데이터 로드
    LoadConfigData()

    ; WebView2 설정
    try {
        dllPath := A_ScriptDir "\Lib\" (A_PtrSize = 8 ? "64bit" : "32bit") "\WebView2Loader.dll"
        if !FileExist(dllPath)
            throw Error("WebView2Loader.dll not found")

        wvc := WebView2.create(MainGui.Hwnd, , , , , , dllPath)
        wvc.IsVisible := true
        wv := wvc.CoreWebView2

        ; 브라우저 기능 비활성화
        settings := wv.Settings
        settings.AreDefaultContextMenusEnabled := false
        settings.IsZoomControlEnabled := false
        settings.IsStatusBarEnabled := false
        settings.AreBrowserAcceleratorKeysEnabled := true ; 디버그를 위해 F12 허용

        wv.add_WebMessageReceived(OnWebMessage)

        ; HTML 경로 로직
        htmlPath := A_ScriptDir "\ui\index.html"
        if !FileExist(htmlPath) {
            throw Error("HTML file not found: " htmlPath)
        }

        ; 경로 정규화
        htmlPath := StrReplace(htmlPath, "\", "/")

        ; UNC 대 로컬 경로 처리
        if (SubStr(htmlPath, 1, 2) == "//") {
            ; UNC 경로: //server/share -> file://server/share
            uri := "file:" htmlPath
        } else {
            ; 로컬 경로: C:/... -> file:///C:/...
            uri := "file:///" htmlPath
        }

        wv.Navigate(uri)

    } catch as e {
        LogDebug("[치명] WebView2 초기화 실패: " e.Message)
        MsgBox("Error: " e.Message)
        ExitApp
    }

    MainGui.Show("w800 h600 Center")

    if (wvc) {
        wvc.Fill()
    }

    ; DWM 확장 프레임을 사용하여 그림자 처리 (CS_DROPSHADOW나 단순 NCCALCSIZE보다 잘 작동함)
    if (VerCompare(A_OSVersion, "6.0") >= 0) {
        MARGINS := Buffer(16, 0)
        NumPut("Int", 1, MARGINS, 0) ; 왼쪽
        NumPut("Int", 1, MARGINS, 4) ; 오른쪽
        NumPut("Int", 1, MARGINS, 8) ; 위쪽
        NumPut("Int", 1, MARGINS, 12) ; 아래쪽
        DllCall("Dwmapi\DwmExtendFrameIntoClientArea", "Ptr", MainGui.Hwnd, "Ptr", MARGINS)
    }
}

OnGuiSize(guiObj, minMax, width, height) {
    if (wvc) {
        wvc.Fill()
    }
}

OnExitApp(*) {
    try SessionManager.Save()

    ; 1. UI 복구 파일 삭제
    stateFile := A_ScriptDir "\.restore_state.json"
    loginFile := A_ScriptDir "\.restart_login"
    erpTempFile := A_ScriptDir "\erp_status_temp.json"
    tempfile := A_WorkingDir . "\temp_*.json"
    try FileDelete(tempfile)
    try FileDelete(stateFile)
    try FileDelete(loginFile)
    try FileDelete(erpTempFile)

    ; 백그라운드 매니저 정리
    BackgroundProcessManager.Cleanup()

    ; 4. 종료
    ExitApp
}

; ==============================================================================
; 브리지: JS -> AHK
; ==============================================================================
; ------------------------------------------------------------------------------
; WebView 메시지 수신 핸들러 (JS -> AHK)
; 설명: WebView(React/JS)에서 window.chrome.webview.postMessage로 보낸 JSON을 처리합니다.
; ------------------------------------------------------------------------------
OnWebMessage(sender, args) {
    jsonStr := args.WebMessageAsJson

    if (jsonStr == "")
        return

    ; JSON 데이터 파싱
    try {
        msg := JSON.parse(jsonStr)
    } catch as e {
        LogDebug("WebMessage JSON 파싱 실패: " e.Message)
        return
    }

    ; 커맨드 추출
    command := msg.Has("command") ? msg["command"] : "Unknown"
    LogDebug("WebMessage 수신: " command)

    ; --- 1. 초기화 및 로그인 ---
    if (command == "ready") {
        ; 초기화 로직을 비동기(Timer)로 분리하여 WebView 응답성 확보
        ; 바로 실행 시 Unzip 등으로 인해 UI 스레드가 차단될 수 있음
        SetTimer PerformReadySequence, -10
    }
    else if (command == "updateERPFormList") {
        items := msg.Has("items") ? msg["items"] : []
        ERP점검.ApplyFormList(items)
    }
    else if (command == "erpFormListError") {
        errorMessage := msg.Has("message") ? msg["message"] : "알 수 없는 Firestore 오류"
        LogDebug("[ERP FormList] 실시간 구독 오류: " errorMessage)
    }
    else if (command == "tryLogin") { ; 로그인 처리
        uid := msg.Has("id") ? msg["id"] : ""
        pw2 := msg.Has("pw2") ? String(msg["pw2"]) : ""

        ; 같은 값의 로그인 요청이 짧은 간격으로 중복 수신되면(자동 제출 + Enter)
        ; 포털 확인이 두 번 나가 비밀번호 오류 횟수가 두 배로 쌓인다. 두 번째 요청은 무시한다.
        static lastTryLoginTick := 0
        if (uid != "" && A_TickCount - lastTryLoginTick < 3000
            && SecretStore.Get("lasttry") == uid "`n" pw2) {
            LogDebug("중복 로그인 요청 무시. ID: " uid)
            return
        }
        lastTryLoginTick := A_TickCount
        SecretStore.Set("lasttry", uid "`n" pw2)
        pw2 := ""
        LoginFlow.HandleTryLogin(msg)
    }
    else if (command == "verifyNewUser") { ; 새 사용자: 계정 확인 + 정보 조회
        LoginFlow.HandleVerifyNewUser(msg)
    }
    else if (command == "confirmNewUser") { ; 새 사용자: 확인한 정보로 등록 후 로그인
        LoginFlow.HandleConfirmNewUser(msg)
    }
    else if (command == "cancelNewUser") {
        LoginFlow.HandleCancelNewUser()
    }
    else if (command == "passwordPromptResult") { ; 1차 비밀번호 입력 모달 응답
        LoginFlow.HandlePasswordPromptResult(msg)
    }
    ; --- 2. 데이터/설정 관리 ---
    else if (command == "requestConfig") {
        cfg := ConfigManager.ForUi()
        payload := Map("type", "loadConfig", "data", cfg)
        wv.PostWebMessageAsJson(JSON.stringify(payload))
    } else if (command == "msgbox") {
        text := msg.Has("text") ? msg["text"] : ""
        title := msg.Has("title") ? msg["title"] : "알림"
        MsgBox(text, title)
    } else if (command == "confirmMsgbox") {
        text := msg.Has("text") ? msg["text"] : ""
        title := msg.Has("title") ? msg["title"] : "확인"
        requestId := msg.Has("requestId") ? msg["requestId"] : ""
        question := msg.Has("question") ? msg["question"] : "위 내용으로 클라우드에 내보내기 하시겠습니까?"
        ShowSettingsConfirmationWindow(text, title, requestId, question)
    } else if (command == "confirmWorkerImport" || command == "confirmLocationImport") {
        text := msg.Has("text") ? msg["text"] : ""
        title := msg.Has("title") ? msg["title"] : "작업자 불러오기 확인"
        requestId := msg.Has("requestId") ? msg["requestId"] : ""
        confirmed := MsgBox(text, title, "OKCancel Icon!") == "OK"
        if (requestId != "") {
            payload := Map("type", "confirmMsgboxResult", "requestId", requestId, "confirmed", confirmed)
            wv.PostWebMessageAsJson(JSON.stringify(payload))
        }
    }
    else if (command == "loadTrackAgreement") {
        participants := msg.Has("participants") ? msg["participants"] : []
        try {
            targetDate := FormatTime(DateAdd(A_Now, 1, "Days"), "yyyyMMdd")
            matches := TrackAgreementService.FindMatches(participants, targetDate)
            if (matches.Length = 0)
                throw Error("내일 날짜에 해당하고 협의서의 모든 작업관계자가 현재 입력된 이름에 포함되는 철도운행협의서를 찾지 못했습니다.")

            selectedNo := ""
            for index, agreement in matches {
                message := "협의번호: " agreement["AgreementNo"]
                    . "`n작업명: " agreement["WorkName"]
                    . "`n작업기간: " agreement["WorkPeriod"]
                    . "`n작업구간: " agreement["WorkSection"]
                    . "`n작업관계자: " agreement["Participants"]
                    . "`n작업인원: " agreement["EmployeeCount"]
                    . "`n`n이 협의서가 맞습니까?"
                title := "철도운행협의서 확인"
                if (matches.Length > 1)
                    title .= " (" index "/" matches.Length ")"
                if (MsgBox(message, title, "YesNo Icon?") = "Yes") {
                    selectedNo := agreement["AgreementNo"]
                    break
                }
            }

            payload := Map("type", "trackAgreementResult")
            if (selectedNo != "")
                payload["value"] := selectedNo
            else
                payload["error"] := "선택한 철도운행협의서가 없습니다."
            wv.PostWebMessageAsJson(JSON.stringify(payload))
        } catch as err {
            LogDebug("철도운행협의서 불러오기 실패: " err.Message)
            payload := Map("type", "trackAgreementResult", "error", err.Message)
            wv.PostWebMessageAsJson(JSON.stringify(payload))
        }
    }
    else if (command == "confirmTrackAgreementRenewal") {
        confirmed := MsgBox(
            "협의번호 갱신이 필요합니다. 다음달 협의번호를 불러올까요?",
            "철도운행협의서 갱신",
            "OKCancel Icon?"
        ) = "OK"
        payload := Map("type", "trackAgreementRenewalConfirmResult", "confirmed", confirmed)
        wv.PostWebMessageAsJson(JSON.stringify(payload))
    }
    else if (command == "deleteUser") { ; 유저 삭제
        if (msg.Has("id")) {
            targetID := msg["id"]
            if (MsgBox("정말로 해당 유저를 삭제하시겠습니까?`n(ID: " targetID ")", "삭제 확인", "YesNo Icon?") == "Yes") {
                if ConfigManager.Config["users"].Has(targetID) {
                    ConfigManager.Config["users"].Delete(targetID)
                    ConfigManager.Save()
                    MsgBox("삭제되었습니다.", "알림")
                }
                profiles := ConfigManager.GetProfiles()

                payload := Map("type", "initLogin", "users", profiles)
                jsonResp := JSON.stringify(payload)
                wv.PostWebMessageAsJson(jsonResp)
            }
        }
    }
    ; --- 3. UI 제어 ---
    else if (command == "minimize") {
        MainGui.Minimize()
    }
    else if (command == "close") {
        OnWindowClose() ; 최소화 로직 재사용
    }
    else if (command == "saveConfig") { ; 설정 저장
        if msg.Has("data") {
            newConfig := msg["data"]
            ; 비밀번호는 UI 값이 아니라 저장된 값을 유지한다(로그인 확인 때 바뀐 비밀번호만 저장).
            ConfigManager.ReplaceFromUi(newConfig)
            ConfigManager.Save()

            ; [Hot Reload] 즉시 적용 로직 (백엔드만 갱신)
            ; UI 리로드 메시지(initLogin, loadConfig)는 입력 포커스를 뺏으므로 제거함.

            ; 1. CurrentUser 재연결 (Config 객체가 교체되었으므로 참조 갱신)
            uid := ConfigManager.GetCurrentUserID()
            if (uid != "") {
                ConfigManager.CurrentUser := ConfigManager.GetUserRoot(uid)["profile"]
            }

            ; 2. AHK 내부 갱신 (전역변수, Types, Orders, Hotkeys)
            LoadConfigData()

            ; 3. ERP 점검 상태 갱신 (설정창과 무관하므로 유지)
            ERP점검.ValidLocations := Map() ; 캐시 초기화
            ERP점검.RefreshStatusForToday() ; Firestore 캐시로 로컬 재계산
        }
    }
    ; --- 4. 매크로 제어 ---
    else if (command == "runTask") {
        taskName := msg.Has("task") ? msg["task"] : ""

        ; 메인 창 최소화 및 로딩 GUI 표시
        ShowLoadingGUI()

        ; 작업을 비동기식으로 실행x 스레드 충돌 허용x
        RunTaskAsync(taskName, msg)
    }
    else if (command == "stopTask") {
        StopMacro()
    }
    else if (command == "dragWindow") { ; 창 드래그 (커스텀 타이틀바용)
        DllCall("User32\ReleaseCapture")
        PostMessage(0xA1, 2, 0, , "ahk_id " MainGui.Hwnd)
    }
    else if (command == "getReleaseNotes") { ; 릴리즈 노트 조회
        repo := "MyungjinSong/TotalAutomation"

        url := "https://api.github.com/repos/" repo "/releases?per_page=100"

        try {
            whr := ComObject("WinHttp.WinHttpRequest.5.1")
            whr.Open("GET", url, true)
            whr.Option[4] := 13056
            whr.Send()
            whr.WaitForResponse()

            if (whr.Status == 200) {
                releases := JSON.parse(whr.ResponseText)
                payload := Map("type", "releaseNotes", "data", releases)
                wv.PostWebMessageAsJson(JSON.stringify(payload))
            } else {
                wv.PostWebMessageAsJson(JSON.stringify(Map("type", "releaseNotes", "error", "GitHub API Error: " whr
                    .Status
                )))
            }
        } catch as e {
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "releaseNotes", "error", e.Message)))
        }
    }

    ; --- 5. 기타 및 상태 저장 ---
    else if (command == "saveUiState") {
        if (msg.Has("data")) {
            uiState := msg["data"]
            stateFile := A_ScriptDir "\.restore_state.json"
            try {
                FileOpen(stateFile, "w", "UTF-8").Write(JSON.stringify(uiState))
            }
        }
        SecretStore.HandOffForReload() ; 2차 비밀번호를 재시작한 프로세스로 넘긴다(메모리 전용)
        Reload
    }
    ; --- 7. ERP Webapp 및 헤드리스 갱신 요청 ---
    else if (command == "refreshERPOrder") {
        LogDebug("ERP 주문 갱신 요청 수신")
        try {
            ERP점검.RefreshStatusForToday()

            ; [Headless] 실제 브라우저 연결 (Attach Mode)
            LogDebug("Headless 연결 시도 (Attach Mode)...")
            arbpl := GetCurrentUserArbpl()
            if (arbpl = "")
                throw Error("현재 사용자의 작업장 코드(arbpl)가 없어 오더 목록을 조회하지 않습니다.")
            headless := HeadlessAutomation(true, LogDebug)
            orders := headless.GetOrderList(arbpl)
            LogDebug("ERP 주문 목록 조회 완료. 작업장: " arbpl " | 개수: " orders.Length)

            ; 결과 전송
            payload := Map("type", "updateERPOrderList", "orders", orders)
            jsonPayload := JSON.stringify(payload)
            LogDebug("ERP 결과 전송 (길이): " StrLen(jsonPayload))
            wv.PostWebMessageAsJson(jsonPayload)
        } catch as e {
            LogDebug("Headless 오류 (refreshERPOrder): " e.Message)
        }
    }
    ; --- 7-2. 작업자 명단 불러오기 (Headless) ---
    else if (command == "importWorkers") {
        LogDebug("작업자 명단 불러오기 요청 수신")
        arbpl := msg.Has("arbpl") && msg["arbpl"] != "" ? msg["arbpl"] : GetCurrentUserArbpl()
        if (arbpl = "") {
            LogDebug("[작업자] 작업장 코드(arbpl)가 없어 명단 불러오기를 건너뜀")
            MsgBox("작업장 코드가 설정되지 않았습니다.`n설정에서 분소 코드를 확인해 주세요.", "알림", "Icon!")
        } else {
            ImportWorkersAndNotify(arbpl)
        }
    }
    ; --- 7-3. 작업장소 불러오기 (네이티브 SAP RFC, 조회 전용) ---
    else if (command == "searchMaterialLocations") {
        employeeId := ConfigManager.GetCurrentUserID()
        requestId := msg.Has("requestId") ? msg["requestId"] : ""
        try {
            if employeeId = "" || !SessionManager.IsReady(employeeId)
                || !msg.Has("employeeId") || msg["employeeId"] != employeeId
                throw Error("로그인 세션을 확인해주세요.")
            rows := MaterialLocationService.Query(employeeId, msg["locations"], msg["search"])
            if ConfigManager.GetCurrentUserID() != employeeId || !SessionManager.IsReady(employeeId)
                throw Error("조회 중 로그인 사용자가 변경되었습니다.")
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "materialLocationResult", "employeeId", employeeId,
                "requestId", requestId, "rows", rows)))
        } catch as e {
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "materialLocationResult", "employeeId", employeeId,
                "requestId", requestId, "error", e.Message)))
        }
    }
    else if (command == "importLocations") {
        employeeId := ConfigManager.GetCurrentUserID()
        requestId := msg.Has("requestId") ? msg["requestId"] : ""
        try {
            if employeeId = "" || !SessionManager.IsReady(employeeId)
                throw Error("로그인 세션이 준비되지 않았습니다. 다시 로그인해주세요.")
            if !msg.Has("employeeId") || msg["employeeId"] != employeeId
                throw Error("로그인 사용자가 변경되었습니다. 다시 불러와주세요.")
            profile := ConfigManager.CurrentUser
            arbpl := profile.Has("arbpl") ? profile["arbpl"] : ""
            if arbpl = ""
                throw Error("로그인 사용자의 작업장 번호가 설정되지 않았습니다.")
            rows := LocationImportService.Query(arbpl, employeeId)
            if ConfigManager.GetCurrentUserID() != employeeId || !SessionManager.IsReady(employeeId)
                throw Error("조회 중 로그인 사용자가 변경되었습니다. 다시 불러와주세요.")
            locations := HeadlessAutomation.LocationsFromOrders(rows)
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "updateLocationList", "data", locations,
                "employeeId", employeeId, "requestId", requestId)))
            LogDebug("SAP RFC 작업장소 조회 완료: " locations.Length "건")
        } catch as e {
            LogDebug("작업장소 조회 실패: " e.Message)
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "locationImportFailed",
                "employeeId", employeeId, "requestId", requestId)))
            ; 로그인 직후 자동 조회는 실패해도 알림 없이 다음 로그인에서 다시 시도한다.
            if !(msg.Has("automatic") && msg["automatic"])
                MsgBox("작업장소 조회 실패: " e.Message, "작업장소 불러오기 오류", "Iconx")
        }
    }
    else if (command == "checkLocationOrders") {
        employeeId := ConfigManager.GetCurrentUserID()
        requestId := msg.Has("requestId") ? msg["requestId"] : ""
        try {
            if employeeId = "" || !SessionManager.IsReady(employeeId)
                || !msg.Has("employeeId") || msg["employeeId"] != employeeId
                throw Error("로그인 세션 또는 사용자가 변경되었습니다.")
            profile := ConfigManager.CurrentUser
            arbpl := profile.Has("arbpl") ? profile["arbpl"] : ""
            if !msg.Has("orders") || !(msg["orders"] is Array)
                throw Error("점검장소 오더번호 목록이 없습니다.")
            result := LocationImportService.Maintenance(arbpl, employeeId, msg["orders"])
            if ConfigManager.GetCurrentUserID() != employeeId || !SessionManager.IsReady(employeeId)
                throw Error("조회 중 로그인 사용자가 변경되었습니다.")
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "locationOrderMaintenanceResult",
                "employeeId", employeeId, "requestId", requestId, "data", result)))
        } catch as e {
            ; 자동 조회 실패는 목록을 보존하고 다음 로그인에서 재시도한다.
            LogDebug("[점검장소 자동 확인] " e.Message)
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "locationOrderMaintenanceResult",
                "employeeId", employeeId, "requestId", requestId, "error", true)))
        }
    }
    ; --- 8. 설정창 닫힘 (UI 갱신 요청) ---
    else if (command == "exitSettings") {
        ; 1. UI 갱신: 유저 정보 및 프로필
        profiles := ConfigManager.GetProfiles()
        payload := Map("type", "initLogin", "users", profiles)
        wv.PostWebMessageAsJson(JSON.stringify(payload))

        ; 2. UI 갱신: 설정창 데이터 및 프리셋
        cfg := ConfigManager.ForUi()
        payload := Map("type", "loadConfig", "data", cfg)
        wv.PostWebMessageAsJson(JSON.stringify(payload))

        ; 3. UI 갱신: ERP 점검 상태
        ERP점검.ValidLocations := Map() ; 캐시 초기화
        ERP점검.RefreshStatusForToday() ; Firestore 캐시로 로컬 재계산
    }
}

; ==============================================================================
; 단축키 로직
; ==============================================================================
LoadConfigData() {
    global types, Orders
    global ID, PW

    ; 1. 사용자 식별
    uid := ConfigManager.GetCurrentUserID()
    if (uid == "")
        return

    ; 2. 사용자 루트 객체 로드
    userRoot := ConfigManager.GetUserRoot(uid)

    ; 3. ERP 데이터(types, Orders) 로드 (ERP점검.ahk 호환성)
    types := Map()
    Orders := Map()

    appSettings := ConfigManager.Get("appSettings", Map())
    if (appSettings.Has("locations")) {
        for loc in appSettings["locations"] {
            ; location 객체 구조: {name: "변전소A", type: "변전소", order: "1234"}
            if (loc.Has("name")) {
                name := loc["name"]
                if (loc.Has("type"))
                    types[name] := loc["type"]
                if (loc.Has("order"))
                    Orders[name] := loc["order"]
            }
        }
    }

    ; 4. 단축키 설정
    static RegisteredHotkeys := [] ; 이전에 등록된 핫키들을 기억하는 정적 배열

    ; 기존 핫키 모두 해제
    for hkKey in RegisteredHotkeys {
        try Hotkey hkKey, "Off"
    }
    RegisteredHotkeys := [] ; 목록 초기화

    if (userRoot.Has("hotkeys")) {
        for hk in userRoot["hotkeys"] {
            ; 활성화 확인
            isEnabled := (hk.Has("enabled") && hk["enabled"])

            if (hk.Has("key") && hk["key"] != "") {

                keyName := hk["key"]

                ; 핫키 등록 시도 (활성 상태일 때만)
                if (isEnabled) {
                    try {
                        action := hk["action"]

                        if (action == "ForceExit") {
                            Hotkey keyName, ShortcutActions.ForceExitAction, "On"
                            RegisteredHotkeys.Push(keyName)
                        }
                        else if (action == "AutoLogin") {
                            Hotkey keyName, ShortcutActions.AutoLoginAction, "On"
                            RegisteredHotkeys.Push(keyName)
                        }
                        else if (action == "OpenLog") {
                            Hotkey keyName, ShortcutActions.OpenLogAction, "On"
                            RegisteredHotkeys.Push(keyName)
                        }
                        else if (action == "ConvertExcel") {
                            Hotkey keyName, ShortcutActions.ConvertExcelAction, "On"
                            RegisteredHotkeys.Push(keyName)
                        }
                        else if (action == "CopyExcel") {
                            Hotkey keyName, ShortcutActions.CopyExcelAction, "On"
                            RegisteredHotkeys.Push(keyName)
                        }
                        else if (action == "PasteExcel") {
                            Hotkey keyName, ShortcutActions.PasteExcelAction, "On"
                            RegisteredHotkeys.Push(keyName)
                        }
                    } catch as e {
                        ; 유효하지 않은 키 무시
                    }
                }
            }
        }
    }

    ; 5. 전역 변수 설정 (레거시 호환)
    if (ConfigManager.CurrentUser.Has("id"))
        ID := ConfigManager.CurrentUser["id"]
    else
        ID := ""

    if (ConfigManager.CurrentUser.Has("sapPW"))
        PW := ConfigManager.CurrentUser["sapPW"]
    else
        PW := ""
}

; ==============================================================================
; 설정 내보내기/불러오기 확인용 독립 팝업 창
; 긴 내용을 MsgBox에 넣으면 버튼이 화면 밖으로 밀릴 수 있으므로,
; 실제 표를 렌더링하는 독립 창과 하단 고정 버튼으로 표시한다.
ShowSettingsConfirmationWindow(text, title, requestId, question) {
    global MainGui, SettingsConfirmGui, SettingsConfirmRequestId

    if (SettingsConfirmGui != "") {
        try SettingsConfirmGui.Destroy()
    }

    SettingsConfirmRequestId := requestId
    SettingsConfirmGui := Gui("+AlwaysOnTop +Owner" MainGui.Hwnd, title)
    SettingsConfirmGui.SetFont("S10", "Malgun Gothic")
    SettingsConfirmGui.MarginX := 14
    SettingsConfirmGui.MarginY := 12
    windowHeight := Min(850, A_ScreenHeight - 90)
    contentHeight := windowHeight - 100
    browser := SettingsConfirmGui.Add("ActiveX", "x14 y12 w1072 h" contentHeight, "Shell.Explorer").Value
    SettingsConfirmGui.Add("Text", "x14 y" (contentHeight + 23) " w750 h28", question)
    btnOk := SettingsConfirmGui.Add("Button", "x904 y" (contentHeight + 20) " w85 h32 Default", "확인")
    btnCancel := SettingsConfirmGui.Add("Button", "x1001 y" (contentHeight + 20) " w85 h32", "취소")

    btnOk.OnEvent("Click", (*) => FinishSettingsConfirmation(true))
    btnCancel.OnEvent("Click", (*) => FinishSettingsConfirmation(false))
    SettingsConfirmGui.OnEvent("Close", (*) => FinishSettingsConfirmation(false))
    SettingsConfirmGui.OnEvent("Escape", (*) => FinishSettingsConfirmation(false))
    SettingsConfirmGui.Show("w1100 h" windowHeight " Center")
    try {
        browser.Navigate("about:blank")
        deadline := A_TickCount + 3000
        while (browser.ReadyState != 4 && A_TickCount < deadline)
            Sleep(20)
        browser.Document.Open()
        browser.Document.Write(text)
        browser.Document.Close()
    } catch as err {
        MsgBox("설정 목록을 표시하지 못했습니다. 다시 시도해 주세요.`n" err.Message, title, "Iconx")
        FinishSettingsConfirmation(false)
    }
}

FinishSettingsConfirmation(confirmed) {
    global SettingsConfirmGui, SettingsConfirmRequestId, wv

    requestId := SettingsConfirmRequestId
    gui := SettingsConfirmGui
    SettingsConfirmGui := ""
    SettingsConfirmRequestId := ""
    if (gui != "") {
        try gui.Destroy()
    }

    if (requestId != "") {
        payload := Map("type", "confirmMsgboxResult", "requestId", requestId, "confirmed", confirmed)
        try wv.PostWebMessageAsJson(JSON.stringify(payload))
    }
}

; 로딩 GUI 및 매크로 제어
; ==============================================================================
ShowLoadingGUI() {
    global MainGui, LoadingGui

    MainGui.Minimize()

    ; ToolWindow 생성
    LoadingGui := Gui("+AlwaysOnTop -Caption +ToolWindow", "MacroRunning")
    LoadingGui.BackColor := "D3D3D3"

    ; 크기 계산 (200x70) - 가로 레이아웃에 더 적합
    w := 200
    h := 70
    ; 위치: 너비 80%, 높이 20%
    x := A_ScreenWidth * 0.8
    y := A_ScreenHeight * 0.2

    ; 화면 밖으로 나가지 않도록 확인
    if (x + w > A_ScreenWidth)
        x := A_ScreenWidth - w - 20

    LoadingGui.Show("x" x " y" y " w" w " h" h " NoActivate")

    ; GIF 및 텍스트용 ActiveX 생성 (Shell.Explorer)
    try {
        wb := LoadingGui.Add("ActiveX", "x0 y0 w" w " h" h, "Shell.Explorer").Value

        gifPath := A_ScriptDir "\ui\img\loading.gif"

        html :=
            "<html><body style='margin:0; padding:0; overflow:hidden; background-color:#D3D3D3; height:100%; border:none; font-family:`"Malgun Gothic`";'>"
            . "<table width='100%' height='100%' cellpadding='0' cellspacing='0' border='0'>"
            . "<tr>"
            . "<td align='right' width='60' style='padding-right:10px;'><img src='" gifPath "' width='40' height='40' style='display:block;'></td>"
            . "<td align='left' valign='middle'>"
            . "<div style='font-size:15px; font-weight:bold; color:#333; margin-bottom:2px;'>진행중</div>"
            . "<div style='font-size:11px; color:#555;'>(중지: ESC)</div>"
            . "</td>"
            . "</tr>"
            . "</table>"
            . "</body></html>"

        wb.Navigate("about:blank")
        wb.document.write(html)
        wb.silent := true
    } catch {
        LoadingGui.Add("Text", "x0 y30 w" w " Center", "Loading...")
    }

    ; ESC 단축키 등록
    Hotkey "Esc", StopMacro, "On"
}

StopMacro(*) {

    ; [중요] 실행 중인 외부 프로세스(curl) 정리
    ; 다운로드 중 재시작 시 좀비 프로세스 방지 및 파일 잠금 해제
    try {
        RunWait "taskkill /F /IM curl.exe", , "Hide"
        ; 임시 JSON 파일 정리 (ERP 점검용)
        try FileDelete(A_WorkingDir "\temp_*.json")
    }

    Hotkey "Esc", "Off"

    ; [Refactor] 즉시 Reload (상태는 RunTaskAsync 시작 시 저장됨)
    SecretStore.HandOffForReload() ; 2차 비밀번호를 재시작한 프로세스로 넘긴다(메모리 전용)
    Reload
}

EndMacro(*) {
    global MainGui, LoadingGui

    ; GUI 정리
    if (LoadingGui) {
        LoadingGui.Destroy()
        LoadingGui := ""
    }
    Hotkey "Esc", "Off"

    MainGui.Show()
}

; ==============================================================================
; 비동기 작업 실행기
; ==============================================================================
; 설명:
;   WebView에서 'runTask' 명령으로 전달된 작업을 수행합니다.
; 'msg' 객체에는 UI에서 보낸 모든 파라미터(옵션, 날짜, 타겟 등)가 들어있으므로 이를 적극 활용하세요.
; ==============================================================================
RunTaskAsync(taskName, msg) {

    MainGui.Hide()

    ; --------------------------------------------------------------------------
    ; 공통 데이터 주입 (전역 변수 의존성 제거)
    ; --------------------------------------------------------------------------
    currentID := ConfigManager.GetCurrentUserID()
    if (currentID != "") {
        msg["ID"] := currentID
        userRoot := ConfigManager.GetUserRoot(currentID)
        if (userRoot.Has("profile")) {
            profile := userRoot["profile"]
            msg["department"] := profile.Has("department") ? profile["department"] : ""
            msg["webPW"] := profile.Has("webPW") ? profile["webPW"] : ""
            msg["sapPW"] := profile.Has("sapPW") ? profile["sapPW"] : ""
        } else {
            msg["webPW"] := ""
            msg["sapPW"] := ""
        }

        ; 빠른 재시작을 위해 ID 저장
        try {
            FileOpen(A_ScriptDir "\.restart_login", "w").Write(currentID)
        }

        ; 앱에서 전달받은 UI 상태 저장 (있을 경우)
        if (msg.Has("uiState")) {
            stateFile := A_ScriptDir "\.restore_state.json"
            try {
                FileOpen(stateFile, "w", "UTF-8").Write(JSON.stringify(msg["uiState"]))
            }
        }
    }

    ; 1. 업무일지
    if (taskName == "createWorkLog") {

        workLog := RunWorkLog(msg.Has("data") ? msg["data"] : map())
        if workLog.Run() {
            EndMacro()
            LogDebug("일지작성 완료")
            workLog.FocusPopup()
            MsgBox(workLog.DoneMessage, "알림", "Iconi 262144")
            workLog.FocusPopup()
        }

    }
    ; 2. ERP 점검 (변전소/전기실 등)
    else if (taskName == "ERPCheck") {

        batchMode := msg.Has("batchmode") ? msg["batchmode"] : false
        ERP점검.Start(msg, batchMode)

        EndMacro()
    }
    ; 3. 선로 출입 일지
    else if (taskName == "TrackAccess") {

        RunTrackAccess(msg.Has("data") ? msg["data"] : map())

        EndMacro()
    }
    ; 4. 차량 운행 일지
    else if (taskName == "VehicleLog") {

        RunVehicleLog(msg.Has("data") ? msg["data"] : map())

        EndMacro()
    }
    ; 4-1. 승인정보 가져오기
    else if (taskName == "bringApproval") {

        BringApproval(msg.Has("data") ? msg["data"] : map())

        EndMacro()
    }
    ; 5. 알 수 없는 작업 처리
    else {
        LogDebug("[오류] 알 수 없는 작업 요청 (MsgBox 표시): " taskName)
        MsgBox("알 수 없는 작업: " taskName)
        StopMacro()
    }
}

; ==============================================================================
; SAP 파일 관리 함수
; ==============================================================================
UpdateSapFile(userId) {
    if (userId == "")
        return

    sapPath := A_ScriptDir "\작업보고.sap"

    ; 1. 파일이 없으면 템플릿 생성
    if !FileExist(sapPath) {
        template := "[System]`n"
            . "Name=BEP`n"
            . "Description=02. ERP 운영시스템`n"
            . "Client=100`n"
            . "[User]`n"
            . "Name=`n"
            . "Language=KO`n"
            . "[Function]`n"
            . "Title=작업완료보고`n"
            . "Command=ZPMM2418`n"
            . "[Configuration]`n"
            . "GuiSize=Maximized`n"
            . "WorkDir=C:\Users\user\Documents\SAP\SAP GUI`n"
            . "[Options]`n"
            . "Reuse=1`n"

        try {
            FileAppend(template, sapPath, "CP0")
        } catch as e {
            LogDebug("[오류] SAP 파일 생성 실패 (MsgBox 표시): " e.Message)
            MsgBox("SAP 파일 생성 실패: " e.Message)
            return
        }
    }

    ; 2. 유저 ID 업데이트 (IniWrite 사용)
    try {
        IniWrite(userId, sapPath, "User", "Name")
    } catch as e {
        ; 파일이 사용 중이거나 권한 문제 등 무시
    }
}

; ==============================================================================
; 자동 종료 기능
; ==============================================================================
global AutoExitTarget := ""

StartAutoExitTimer(profile) {
    global AutoExitTarget

    ; 1. 근무 컨텍스트 확인
    userTeam := profile.Has("team") ? profile["team"] : ""
    context := WorkLogManager.GetCurrentContext(userTeam)
    isNight := context["isNight"]
    currentTeam := context["current"]

    ; 근무 외 시간 로그인 감지 (유저 조 ≠ 현재 당번 조)
    normalizedUserTeam := StrReplace(userTeam, "조", "")
    if (normalizedUserTeam != "" && normalizedUserTeam != currentTeam) {
        LogDebug("[AutoExit] 근무 외 시간 로그인 감지. 유저: " userTeam " / 현재 근무: " currentTeam "조 (" context["shiftName"] ")")
    }

    ; 2. 절대 퇴근 시각 계산 (YYYYMMDDHHmmss 형식)
    ;    주간: 오늘 18:00:00
    ;    야간: 다음 09:00:00 (현재 시각이 09:00 이전이면 오늘, 이후면 내일)
    now := A_Now
    todayDate := FormatTime(now, "yyyyMMdd")
    tomorrowDate := FormatTime(DateAdd(now, 1, "Days"), "yyyyMMdd")

    if (!isNight) {
        ; 주간 → 오늘 17:45
        AutoExitTarget := todayDate "174500"
    } else {
        ; 야간 → 다음 08:45
        ; 현재 시각이 09:00 이전이면 아직 오늘 08:45가 남아있음
        ; 현재 시각이 09:00 이후(=18:00~23:59)이면 내일 08:45
        currentHour := Integer(FormatTime(now, "H"))
        if (currentHour < 9)
            AutoExitTarget := todayDate "084500"
        else
            AutoExitTarget := tomorrowDate "084500"
    }

    ; 3. 이미 지난 시각이면 타이머 등록 안 함
    ;    (비정상적인 경우 방어: 로그인 시점에 이미 퇴근 시간이 지난 경우)
    if (now >= AutoExitTarget) {
        LogDebug("[AutoExit] 퇴근 시간이 이미 지났습니다. 타이머 미등록. (목표: " AutoExitTarget ", 현재: " now ")")
        AutoExitTarget := ""
        return
    }

    LogDebug("[AutoExit] 자동 종료 타이머 시작. 목표: " FormatTime(AutoExitTarget, "yyyy-MM-dd HH:mm") " (" (isNight ? "야간→09:00" :
        "주간→18:00") ")")

    ; 4. 타이머 시작 (30초 간격)
    SetTimer CheckAutoExit, 30000

    ; 즉시 한 번 체크
    CheckAutoExit()
}

CheckAutoExit() {
    global AutoExitTarget
    if (AutoExitTarget == "")
        return

    ; >= 비교: 30초 타이머가 정확한 분을 건너뛰어도 반드시 종료됨
    if (A_Now >= AutoExitTarget) {
        LogDebug("[AutoExit] 자동 종료 실행. 현재: " FormatTime(A_Now, "yyyy-MM-dd HH:mm:ss") " / 목표: " FormatTime(
            AutoExitTarget, "yyyy-MM-dd HH:mm"))
        SetTimer CheckAutoExit, 0  ; 타이머 해제 (재진입 방지)
        AutoExitTarget := ""
        OnExitApp()
    }
}

; ------------------------------------------------------------------------------
; 주기적 ERP 주문 갱신 (세션 유지 목적)
; ------------------------------------------------------------------------------
; 현재 로그인 사용자의 작업장(분소) 코드. 없으면 빈 문자열(특정 분소 코드로 대체하지 않는다).
GetCurrentUserArbpl() {
    user := ConfigManager.CurrentUser
    if IsObject(user) && user.Has("arbpl")
        return Trim(String(user["arbpl"]))
    return ""
}

AutoRefreshERPOrder() {
    global wv
    LogDebug("[AutoRefresh] ERP 주문 주기적 갱신 시작 (세션 연장)")
    try {
        try {
            SessionManager.ValidateMis()
        } catch as misErr {
            ; MIS(XPlatform) 세션만 먼저 끊겨 "통합 로그인" 응답이 오는 경우가 매시간 반복되었다.
            ; 포털 세션은 살아 있으므로 포털 재로그인 없이 MIS SSO만 다시 준비한다.
            if !InStr(misErr.Message, "MIS 통합 SSO 초기화")
                throw misErr
            LogDebug("[AutoRefresh] MIS 세션 만료 감지: 포털 재로그인 없이 MIS SSO 재초기화 시도")
            if !SessionManager.IsReady()
                throw misErr
            SessionAuthenticator.PrepareMisSession(SessionManager.Session, SessionManager.Session.EmployeeId)
            SessionManager.Save()
            LogDebug("[AutoRefresh] MIS SSO 재초기화 성공")
        }
        ERP점검.RefreshStatusForToday()

        arbpl := GetCurrentUserArbpl()
        if (arbpl = "") {
            LogDebug("[AutoRefresh] 작업장 코드(arbpl)가 없어 오더 목록 조회를 건너뜀")
            return
        }
        headless := HeadlessAutomation(true, LogDebug)
        orders := headless.GetOrderList(arbpl)
        LogDebug("[AutoRefresh] ERP 주문 목록 조회 완료. 작업장: " arbpl " | 개수: " orders.Length)

        if (wv) {
            payload := Map("type", "updateERPOrderList", "orders", orders)
            jsonPayload := JSON.stringify(payload)
            wv.PostWebMessageAsJson(jsonPayload)
        }
    } catch as e {
        LogDebug("[AutoRefresh] 오류: " e.Message)
        if SessionManager.IsExpiredError(e)
            SessionManager.Reacquire()
    }
}

; ------------------------------------------------------------------------------
; 로그인 세션 확보 후 작업자 명단 1회 조회
; ------------------------------------------------------------------------------
AutoImportWorkersOnLogin(session) {
    global PendingAutoWorkerImport

    employeeId := session.EmployeeId
    if (ConfigManager.GetCurrentUserID() != employeeId)
        return

    userRoot := ConfigManager.GetUserRoot(employeeId)
    profile := userRoot.Has("profile") ? userRoot["profile"] : Map()
    arbpl := profile.Has("arbpl") ? profile["arbpl"] : ""
    if (arbpl == "") {
        LogDebug("[작업자] 분소 코드가 없어 로그인 후 자동 조회를 건너뜀")
        return
    }

    ; SessionManager가 근태 조회를 끝낸 뒤 실행할 수 있도록 요청만 보관한다.
    PendingAutoWorkerImport := {Arbpl: arbpl, EmployeeId: employeeId}
    LogDebug("[작업자] 로그인 후 자동 조회 예약 (사번: " employeeId ")")
}

RunPendingAutoImportWorkers(session) {
    global PendingAutoWorkerImport

    if !IsObject(PendingAutoWorkerImport)
        return

    pending := PendingAutoWorkerImport
    PendingAutoWorkerImport := 0
    if (pending.EmployeeId != session.EmployeeId
        || ConfigManager.GetCurrentUserID() != session.EmployeeId) {
        LogDebug("[작업자] 로그인 사용자가 변경되어 예약된 자동 조회를 취소함")
        return
    }

    ; RequestGuntaeData가 완료된 뒤 다음 AHK 실행 기회에 작업자 조회를 시작한다.
    SetTimer(() => RunLoginListChecks(pending), -1)
}

RunLoginListChecks(pending) {
    global wv
    try ImportWorkersAndNotify(pending.Arbpl, true, pending.EmployeeId)
    finally {
        if SessionManager.IsReady(pending.EmployeeId) && ConfigManager.GetCurrentUserID() = pending.EmployeeId
            wv.PostWebMessageAsJson(JSON.stringify(Map("type", "locationOrderMaintenanceReady",
                "employeeId", pending.EmployeeId)))
    }
}

ImportWorkersAndNotify(arbpl, automatic := false, employeeId := "") {
    global wv

    if (automatic && (!SessionManager.IsReady(employeeId)
        || ConfigManager.GetCurrentUserID() != employeeId))
        return

    try {
        headless := HeadlessAutomation(true, LogDebug)
        workers := headless.GetWorkerList(arbpl)
        if (workers.Length = 0)
            throw Error("불러올 작업자가 없거나 조회에 실패했습니다.")

        payload := Map("type", "updateWorkerList", "data", workers,
            "automatic", automatic, "employeeId", employeeId)
        wv.PostWebMessageAsJson(JSON.stringify(payload))
        LogDebug("작업자 명단 불러오기 성공: " workers.Length "명")
    } catch as e {
        LogDebug("[오류] 작업자 조회 실패: " e.Message)
        MsgBox("작업자 조회 실패: " e.Message, "작업자 불러오기 오류", "Iconx")
    }
}

; ------------------------------------------------------------------------------
; 근태 조회 (세션 확보 후 자동 실행)
; ------------------------------------------------------------------------------
SendGuntaeStatus(status) {
    global wv
    if wv {
        payload := Map("type", "updateGuntaeStatus", "status", status)
        wv.PostWebMessageAsJson(JSON.stringify(payload))
    }
}

RequestGuntaeData() {
    global wv
    try {
        SendGuntaeStatus("loading")

        uid := ConfigManager.GetCurrentUserID()
        if (uid == "") {
            SendGuntaeStatus("failure")
            return
        }

        userRoot := ConfigManager.GetUserRoot(uid)
        if (!userRoot.Has("profile")) {
            SendGuntaeStatus("failure")
            return
        }

        profile := userRoot["profile"]
        codeVal := profile.Has("codeval") ? profile["codeval"] : ""

        if (codeVal == "") {
            LogDebug("[근태] codeval 미설정 - 근태조회 건너뜀")
            SendGuntaeStatus("failure")
            return
        }

        ; 날짜 계산 (GetCurrentContext 기반)
        userTeam := profile.Has("team") ? profile["team"] : ""
        context := WorkLogManager.GetCurrentContext(userTeam)
        dateRaw := context["date"]  ; "yyyyMMdd" 형식
        dateVal := SubStr(dateRaw, 1, 4) "-" SubStr(dateRaw, 5, 2) "-" SubStr(dateRaw, 7, 2)

        LogDebug("[근태] 조회 시작 (codeval: " codeVal ", date: " dateVal ")")

        headless := HeadlessAutomation(true, LogDebug)
        guntaeResult := headless.GetGuntae(codeVal, dateVal)

        if (guntaeResult.Length > 0 && wv) {
            payload := Map("type", "updateGuntae", "data", guntaeResult)
            wv.PostWebMessageAsJson(JSON.stringify(payload))
            LogDebug("[근태] UI에 데이터 전송 완료 (" guntaeResult.Length "명)")
        } else {
            LogDebug("[근태] 조회 결과가 비어 있어 UI에 전송하지 않음")
            SendGuntaeStatus("failure")
        }
    } catch as e {
        LogDebug("[근태] 조회 실패: " e.Message)
        SendGuntaeStatus("failure")
    }
}
