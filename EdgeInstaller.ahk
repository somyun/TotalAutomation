#Requires AutoHotkey v2.0
; 조회도우미(Xplatform\install.ahk)의 Edge 확장 설치기를 통합자동화에 포함 모드로 가져온 사본.
; Main.ahk가 UIA/JSON을 먼저 포함하고 INSTALL_INCLUDED_MODE, DOCS_EXTENSION_DIR, InstallerBridgeProbe를 정의한다.
; 원본과 수정 사항을 맞출 때는 이 머리말과 단독 실행 블록 제거만 차이로 남긴다.

; Edge 확장 관리 화면에서 카드를 찾는 실제 확장 이름(조회도우미와 공용 manifest의 name). 화면 문구에는 쓰지 않는다.
global EXTENSION_NAME := "문서조회 도우미"
global INSTALLER_DISPLAY_NAME := "통합자동화"
global installerGui := ""
global installButton := ""
global closeButton := ""
global progressBar := ""
global statusTitle := ""
global statusDetail := ""
global installerEmbedded := false
global installerFinished := false
global installerCompletionCallback := 0
global installerForceRepair := false
global installerEdgeHwnd := 0
global installerOwnsEdgeWindow := false
global installerOpenedExtensionsSidebar := false
global installerExistingInstallation := false
global EDGE_DEV_WARNING_SNOOZE_DAYS := 90
global EDGE_DEV_WARNING_RENEW_BEFORE_DAYS := 60
global EDGE_DEV_WARNING_RESTART_BEFORE_DAYS := 7
global edgeDeveloperSnoozeDeferred := false
global edgeDeveloperSnoozeLifecycleRegistered := false


RunExtensionInstaller(completionCallback := 0, forceRepair := false) {
    global installerEmbedded, installerFinished, installerCompletionCallback, installerForceRepair
    global installerEdgeHwnd, installerOwnsEdgeWindow, installerOpenedExtensionsSidebar, installerExistingInstallation
    installerEmbedded := IsObject(completionCallback)
    installerFinished := false
    installerCompletionCallback := completionCallback
    installerForceRepair := !!forceRepair
    installerEdgeHwnd := 0
    installerOwnsEdgeWindow := false
    installerOpenedExtensionsSidebar := false
    installerExistingInstallation := false
    InstallerDebugLog("installer.run embedded=" installerEmbedded " forceRepair=" installerForceRepair)
    BuildInstallerGui()
    SetTimer(CheckInstallationStatus, -100)
}

BuildInstallerGui() {
    global installerGui, installButton, closeButton, progressBar, statusTitle, statusDetail

    installerGui := Gui("+AlwaysOnTop +MinSize520x260", INSTALLER_DISPLAY_NAME " 설치")
    installerGui.BackColor := "FFFFFF"
    installerGui.SetFont("s10", "Segoe UI")
    installerGui.MarginX := 28
    installerGui.MarginY := 24
    installerGui.OnEvent("Close", CloseInstaller)

    installerGui.SetFont("s17 w600 c1F2937", "Segoe UI")
    installerGui.AddText("xm ym w460", INSTALLER_DISPLAY_NAME)
    installerGui.SetFont("s10 w400 c5F6B7A", "Segoe UI")
    installerGui.AddText("xm y+8 w460", "Microsoft Edge용 브라우저 통합연결 커넥터")

    installerGui.AddText("xm y+22 w460 h1 0x10")
    installerGui.SetFont("s11 w600 c1F2937", "Segoe UI")
    statusTitle := installerGui.AddText("xm y+20 w460", "설치 상태 확인 중…")
    installerGui.SetFont("s9 w400 c5F6B7A", "Segoe UI")
    statusDetail := installerGui.AddText("xm y+6 w460 h34", "")

    progressBar := installerGui.AddProgress("xm y+12 w460 h8 Range0-100 c007B72 BackgroundE5E7EB", 0)

    installerGui.SetFont("s10 w600 c1F2937", "Segoe UI")
    closeButton := installerGui.AddButton("x302 y208 w88 h34", "취소")
    closeButton.OnEvent("Click", CloseInstaller)
    installButton := installerGui.AddButton("x400 y208 w88 h34 Default", "설치")
    installButton.Enabled := false
    installButton.OnEvent("Click", InstallExtension)
    SetInstallerButtonElevationShield(true)

    installerGui.Show("w520 h260 Center")
    try WinRestore("ahk_id " installerGui.Hwnd)
    try WinActivate("ahk_id " installerGui.Hwnd)
    InstallerDebugLog("installer.gui-shown hwnd=" installerGui.Hwnd)
}

CheckInstallationStatus(*) {
    global installerGui, installButton, closeButton, EXTENSION_NAME, installerFinished, installerForceRepair
    global installerExistingInstallation
    installButton.Enabled := false
    closeButton.Enabled := false
    try {
        InstallerDebugLog("installer.status-check begin")
        UpdateInstallerStatus("설치 상태 확인 중…", "Edge 창을 열지 않고 현재 프로필 설정을 확인하고 있습니다.", 15)
        if IsExtensionInstalledWithoutOpeningEdge() {
            installerExistingInstallation := true
            InstallerDebugLog("installer.status-check extension-installed")
            if !installerForceRepair && IsInstallerBridgeReady() {
                installerFinished := true
                UpdateInstallerStatus("설치 상태가 정상입니다", "확장 프로그램과 백그라운드 연결이 정상적으로 실행 중입니다.", 100)
                installButton.Text := "설치됨"
                installButton.Enabled := false
                SetInstallerButtonElevationShield(false)
            } else {
                installerFinished := false
                UpdateInstallerStatus("브라우저 통합연결 커넥터 연결을 복구합니다", "연결 복구를 누르면 비활성 확장을 먼저 켜고, 활성 상태라면 브리지를 다시 연결합니다.", 55)
                installButton.Text := "연결 복구"
                installButton.Enabled := true
                SetInstallerButtonElevationShield(true)
                installButton.Focus()
            }
        } else {
            installerExistingInstallation := false
            InstallerDebugLog("installer.status-check extension-not-installed")
            UpdateInstallerStatus("브라우저 통합연결 커넥터를 설치합니다", "msedge 확장프로그램을 설치해야 합니다. 설치를 눌러 진행하세요.", 0)
            installButton.Text := "설치"
            installButton.Enabled := true
            SetInstallerButtonElevationShield(true)
            installButton.Focus()
        }
    } catch as err {
        InstallerDebugLog("installer.status-check error", err)
        UpdateInstallerStatus("설치 상태를 확인하지 못했습니다", err.Message, 0, true)
        installButton.Text := "다시 시도"
        installButton.Enabled := true
        SetInstallerButtonElevationShield(true)
    } finally {
        closeButton.Text := "닫기"
        closeButton.Enabled := true
        installerGui.Show("Center")
        try WinRestore("ahk_id " installerGui.Hwnd)
        WinActivate("ahk_id " installerGui.Hwnd)
    }
}

IsExtensionInstalledWithoutOpeningEdge() {
    extensionDirectory := GetInstallerExtensionDirectory()
    scriptPath := extensionDirectory "\native-host\register-native-host.ps1"
    if !DirExist(extensionDirectory) || !FileExist(scriptPath)
        return false
    powershellPath := FindWindowsPowerShell()
    command := '"' powershellPath '" -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' scriptPath '" -CheckOnly'
    try return RunWait(command, extensionDirectory "\native-host", "Hide") = 0
    catch
        return false
}

IsInstallerBridgeReady() {
    bridgeDirectory := EnvGet("LOCALAPPDATA") "\Humetro\GongramBridge"
    readyPath := bridgeDirectory "\bridge.ready"
    versionPath := bridgeDirectory "\bridge.version"
    if !FileExist(readyPath) || !FileExist(versionPath)
        return false
    try {
        bridgePid := Trim(FileRead(readyPath, "UTF-8")) + 0
        version := Trim(FileRead(versionPath, "UTF-8"))
        return bridgePid && ProcessExist(bridgePid) && version = "3"
    } catch {
        return false
    }
}

InstallExtension(*) {
    global installButton, closeButton, EXTENSION_NAME, installerFinished, installerEmbedded, installerEdgeHwnd
    global installerExistingInstallation
    extensionDir := GetInstallerExtensionDirectory()

    installButton.Enabled := false
    closeButton.Enabled := false

    try {
        InstallerDebugLog("installer.install begin button=" installButton.Text " extensionDir=" extensionDir)
        UpdateInstallerStatus("권한 확인 중…", "Edge 백그라운드 모드 설정을 확인하고 있습니다.", 3)
        ConfigureEdgeBackgroundMode()
        UpdateInstallerStatus("설치 준비 중…", "개발자 모드 프로필의 경고 유예 기간을 확인하고 있습니다.", 5)
        if !EnsureEdgeDeveloperWarningSnooze() {
            throw Error("Edge 재시작이 취소되어 확장 프로그램 설치 또는 연결 복구를 중단했습니다.`n다시 진행하려면 설치 버튼을 눌러 주세요.")
        }
        ; 사용자가 안내에 따라 Edge에서 직접 다시 로드한 뒤 누른 "다시 시도"는
        ; UI의 다시 로드 버튼을 또 찾지 않고 실제 브리지 회복 여부부터 확인한다.
        if installButton.Text = "다시 시도" {
            UpdateInstallerStatus("연결 확인 중…", "확장 서비스 워커가 다시 연결되었는지 확인하고 있습니다.", 75)
            if WaitForInstallerBridge(3000) {
                CompleteInstallerRecovery("수동 다시 로드를 확인했습니다.", installerEdgeHwnd)
                return
            }
        }

        if !DirExist(extensionDir)
            throw Error("확장 프로그램 폴더를 찾을 수 없습니다.`n" extensionDir)

        UpdateInstallerStatus("Edge를 여는 중…", "확장 프로그램 관리 화면을 준비하고 있습니다.", 15)
        edgeHwnd := OpenExtensionManagementTab()
        InstallerDebugLog("installer.edge-management-open hwnd=" edgeHwnd)

        edgeElement := UIA.ElementFromHandle(edgeHwnd)
        UpdateInstallerStatus("설치 상태 확인 중…", "현재 Edge 프로필에 같은 확장 프로그램이 있는지 확인하고 있습니다.", 35)
        if existingExtension := TryGetInstalledExtensionElement(edgeElement, 3) {
            InstallerDebugLog("installer.existing-extension-found")
            UpdateInstallerStatus("커넥터 상태 확인 중…", "설치된 확장 프로그램의 활성화 상태를 확인하고 있습니다.", 55)
            activationResult := EnsureInstalledExtensionEnabled(existingExtension)
            if activationResult < 0
                throw Error("통합연결 커넥터의 활성화 토글을 찾지 못했습니다.`nEdge 확장 관리 화면에서 확장 프로그램을 직접 켠 뒤 다시 시도해 주세요.")
            if activationResult {
                InstallerDebugLog("installer.existing-extension-enabled")
                UpdateInstallerStatus("커넥터를 켰습니다", "Native Messaging Host를 다시 연결하고 있습니다.", 65)
            } else {
                InstallerDebugLog("installer.existing-extension-already-enabled")
                UpdateInstallerStatus("커넥터 연결 중…", "중단된 Native Messaging Host 연결을 복구하고 있습니다.", 65)
            }

            ; 활성화 토글을 누르면 확장 카드의 UIA 요소가 다시 생성될 수 있으므로
            ; Native Host 설치 전에 최신 요소를 다시 가져온다.
            edgeElement := UIA.ElementFromHandle(edgeHwnd)
            refreshedExtension := TryGetInstalledExtensionElement(edgeElement, 3)
            if refreshedExtension
                existingExtension := refreshedExtension
            InstallNativeHost(existingExtension)
            UpdateInstallerStatus("연결 확인 중…", "활성화된 확장 프로그램의 응답을 확인하고 있습니다.", 78)
            if WaitForInstallerBridge(3000) {
                detail := activationResult
                    ? "확장 프로그램을 활성화하고 Native Messaging Host를 연결했습니다."
                    : "중단된 Native Messaging Host 연결을 복구했습니다."
                CompleteInstallerRecovery(detail, edgeHwnd)
                InstallerDebugLog("installer.recovery-complete without-reload")
                return
            }

            ; 활성화와 Native Host 재등록만으로 브리지가 돌아오지 않을 때만
            ; 개발자 모드의 다시 로드를 마지막 복구 수단으로 사용한다.
            UpdateInstallerStatus("커넥터 다시 시작 중…", "브리지가 응답하지 않아 서비스 워커를 다시 시작하고 있습니다.", 88)
            edgeHwnd := EnsureInstallerDeveloperMode(edgeHwnd)
            edgeElement := UIA.ElementFromHandle(edgeHwnd)
            existingExtension := TryGetInstalledExtensionElement(edgeElement, 3)
            if !existingExtension || !TryReloadInstalledExtension(existingExtension, edgeElement)
                throw Error("확장 프로그램은 활성화했지만 브리지가 응답하지 않고 '다시 로드' 버튼도 찾지 못했습니다.`nEdge 확장 관리 화면에서 오류를 확인해 주세요.")
            if !WaitForInstallerBridge(8000, 8000)
                throw Error("확장 프로그램을 다시 로드했지만 백그라운드 브리지가 시작되지 않았습니다.`nEdge 확장 관리 화면에서 오류를 확인한 뒤 다시 시도해 주세요.")
            CompleteInstallerRecovery("확장 서비스 워커를 다시 로드하고 Native Messaging Host를 연결했습니다.", edgeHwnd)
            InstallerDebugLog("installer.recovery-complete")
            return
        }

        ; 설정 확인 이후 삭제했거나 다른 프로필의 설치 기록만 있을 수 있다.
        ; 현재 관리 화면에 카드가 없으면 신규 설치로 진행한다. 아래 개발자
        ; 모드/로드 버튼 확인이 페이지 준비 여부도 검증한다.
        if installerExistingInstallation {
            InstallerDebugLog("installer.existing-record-without-card switching-to-install")
            installerExistingInstallation := false
        }

        edgeHwnd := EnsureInstallerDeveloperMode(edgeHwnd)
        UpdateInstallerStatus("커넥터 설치 중…", "설치 폴더를 Edge에 등록하고 있습니다.", 65)
        edgeElement := UIA.ElementFromHandle(edgeHwnd)
        loadButton := WaitForAnyUIAElement(edgeElement, [
            {Type: "Button", AutomationId: "loadUnpacked"},
            {Type: "Button", Name: "압축 풀린 파일 로드"},
            {Type: "Button", Name: "Load unpacked"}
        ], 3)
        loadButton.Click()

        dialogHwnd := WinWait("ahk_class #32770 ahk_exe msedge.exe",, 3)
        if !dialogHwnd
            throw Error("확장 프로그램 폴더 선택 창이 열리지 않았습니다.")

        WinActivate(dialogHwnd)
        if !WinWaitActive(dialogHwnd,, 3)
            throw Error("폴더 선택 창을 활성화하지 못했습니다.")

        Send("^l")
        Sleep(100)
        SendText(extensionDir)
        Send("{Enter}")
        Sleep(500)

        dialogElement := UIA.ElementFromHandle(dialogHwnd)
        selectButton := WaitForAnyUIAElement(dialogElement, [
            {Type: "Button", Name: "폴더 선택"},
            {Type: "Button", Name: "Select Folder"}
        ], 3)
        selectButton.Click()

        if !WinWaitClose(dialogHwnd,, 3)
            throw Error("폴더 선택 창이 닫히지 않았습니다.")

        UpdateInstallerStatus("설치 확인 중…", "Edge가 확장 프로그램을 정상적으로 등록했는지 확인하고 있습니다.", 85)
        edgeElement := UIA.ElementFromHandle(edgeHwnd)
        installedExtension := TryGetInstalledExtensionElement(edgeElement, 3)
        if !installedExtension
            throw Error("설치 후 확장 프로그램 항목을 확인하지 못했습니다. Edge 화면의 오류 메시지를 확인하세요.")

        extensionId := FindExtensionId(installedExtension)
        InstallerDebugLog("installer.new-extension-found id=" extensionId)

        UpdateInstallerStatus("연결 설정 중…", "Native Messaging Host와 레지스트리를 등록하고 있습니다.", 92)
        InstallNativeHost(installedExtension)
        InstallerDebugLog("installer.native-host-installed")
        ReloadInstalledExtensionIfOutdated(edgeHwnd)

        ; 도구 모음 고정 단계는 두지 않는다(Edge가 고정 상태를 유지하지 않음).
        CloseExtensionManagementTab(edgeHwnd)
        FinishInstall("설치가 완료되었습니다", "브라우저 통합연결 커넥터를 설치했습니다.", false)
        InstallerDebugLog("installer.install-complete embedded=" installerEmbedded)
        if installerEmbedded
            CloseInstaller()
        else
            OpenInstalledExtension(edgeHwnd, extensionId)
    } catch as err {
        InstallerDebugLog("installer.install error", err)
        UpdateInstallerStatus("설치하지 못했습니다", err.Message, 0, true)
        installButton.Text := "다시 시도"
        installButton.Enabled := true
        SetInstallerButtonElevationShield(true)
        closeButton.Text := "닫기"
        closeButton.Enabled := true
        ; 오류 원인을 확인할 수 있도록 확장 관리 탭은 닫지 않는다.
        ShowInstallResult("설치하지 못했습니다", err.Message, true)
    }
}

OpenExtensionManagementTab() {
    global installerEdgeHwnd, installerOwnsEdgeWindow
    edgeHwnd := FindVisibleEdgeWindow()
    if !edgeHwnd {
        edgePath := FindEdgeExecutable()
        Run('"' edgePath '"')
        deadline := A_TickCount + 3000
        while A_TickCount < deadline && !(edgeHwnd := FindVisibleEdgeWindow())
            Sleep(100)
        if !edgeHwnd
            throw Error("Microsoft Edge를 열지 못했습니다.")
        installerOwnsEdgeWindow := true
    }

    installerEdgeHwnd := edgeHwnd
    WinActivate(edgeHwnd)
    if !WinWaitActive(edgeHwnd,, 3)
        throw Error("Microsoft Edge 창을 활성화하지 못했습니다.")

    ; 사용자가 보고 있던 탭을 보존하기 위해 새 탭에서 관리 화면을 연다.
    Send("^t")
    Sleep(150)
    Send("^l")
    SendText("edge://extensions/")
    Send("{Enter}")
    return edgeHwnd
}

FindVisibleEdgeWindow() {
    for hwnd in WinGetList("ahk_exe msedge.exe") {
        if DllCall("User32\IsWindowVisible", "Ptr", hwnd, "Int")
            return hwnd
    }
    return 0
}

FindEdgeExecutable() {
    candidates := []
    for registryKey in [
        "HKCU\Software\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe",
        "HKLM\Software\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe"
    ] {
        try candidates.Push(RegRead(registryKey))
    }

    programFilesX86 := EnvGet("ProgramFiles(x86)")
    localAppData := EnvGet("LOCALAPPDATA")
    candidates.Push(A_ProgramFiles "\Microsoft\Edge\Application\msedge.exe")
    if programFilesX86
        candidates.Push(programFilesX86 "\Microsoft\Edge\Application\msedge.exe")
    if localAppData
        candidates.Push(localAppData "\Microsoft\Edge\Application\msedge.exe")

    for candidate in candidates {
        if candidate && FileExist(candidate)
            return candidate
    }
    throw Error("Microsoft Edge 실행 파일을 찾을 수 없습니다.")
}

EnsureEdgeDeveloperWarningSnooze(forceRefresh := false) {
    global EDGE_DEV_WARNING_SNOOZE_DAYS, EDGE_DEV_WARNING_RESTART_BEFORE_DAYS

    targets := FindEdgeDeveloperSnoozeProfiles(forceRefresh)
    edgeWasRunning := !!ProcessExist("msedge.exe")
    if !forceRefresh && !targets.Length {
        InstallerDebugLog("edge-snooze.skip no-renewal-needed")
        return true
    }

    ; 60일 미만이면 갱신 대상으로 유지하되, Edge가 실행 중이고 7일 이상
    ; 남아 있으면 사용자에게 알리지 않고 종료 시점까지 기다린다.
    restartBefore := ChromiumTimeAfterDays(EDGE_DEV_WARNING_RESTART_BEFORE_DAYS)
    restartRequired := forceRefresh
    if !restartRequired {
        for target in targets {
            if target["Expiration"] < restartBefore {
                restartRequired := true
                break
            }
        }
    }
    if edgeWasRunning && !restartRequired {
        ScheduleDeferredEdgeDeveloperWarningSnooze()
        InstallerDebugLog("edge-snooze.deferred edge-running targets=" targets.Length)
        return true
    }

    ; 개발자 모드를 방금 켠 경우에는 Edge가 종료되면서 Secure Preferences에
    ; 최종 상태를 기록하므로, 종료 전 검색 결과가 비어 있어도 한 번 재시작한다.
    if edgeWasRunning {
        answer := MsgBox(
            "개발자 모드 기간 연장을 위해 브라우저가 재시작됩니다. 작업중인 내용을 모두 저장해주세요. 계속하시겠습니까?",
            INSTALLER_DISPLAY_NAME " - 브라우저 재시작 안내",
            "YesNo Icon! Default2 0x40000"
        )
        if answer != "Yes" {
            ScheduleDeferredEdgeDeveloperWarningSnooze()
            InstallerDebugLog("edge-snooze.cancelled-by-user")
            return false
        }
    }

    hadVisibleWindow := !!FindVisibleEdgeWindow()
    edgeClosedForUpdate := false
    try {
        if edgeWasRunning {
            InstallerDebugLog("edge-snooze.edge-close begin")
            edgeClosedForUpdate := true
            CloseEdgeForDeveloperWarningSnooze()
            InstallerDebugLog("edge-snooze.edge-close complete")
        }

        ; Edge 종료 후 디스크에 확정된 개발자 모드 상태를 다시 읽는다.
        targets := FindEdgeDeveloperSnoozeProfiles(forceRefresh)
        if forceRefresh && !targets.Length
            throw Error("Edge 프로필에서 활성화된 개발자 모드 상태를 확인하지 못했습니다.")

        expiration := ChromiumTimeAfterDays(EDGE_DEV_WARNING_SNOOZE_DAYS)
        updated := 0
        for target in targets {
            if ProcessExist("msedge.exe")
                throw Error("설정 갱신 중 Microsoft Edge가 다시 실행되어 작업을 중단했습니다.")
            UpdateEdgeDeveloperWarningSnooze(target["PreferencesPath"], expiration)
            updated += 1
            InstallerDebugLog("edge-snooze.profile-updated path=" target["ProfilePath"])
        }
        InstallerDebugLog("edge-snooze.complete updated=" updated " days=" EDGE_DEV_WARNING_SNOOZE_DAYS)
    } finally {
        if edgeClosedForUpdate {
            try RestartEdgeAfterDeveloperWarningSnooze(hadVisibleWindow)
            catch as restartError
                InstallerDebugLog("edge-snooze.edge-restart error", restartError)
        }
    }
    return true
}

RegisterEdgeDeveloperWarningSnoozeLifecycle() {
    global edgeDeveloperSnoozeLifecycleRegistered
    if edgeDeveloperSnoozeLifecycleRegistered
        return
    edgeDeveloperSnoozeLifecycleRegistered := true
    OnExit(TryDeferredEdgeDeveloperWarningSnooze)
}

ScheduleDeferredEdgeDeveloperWarningSnooze() {
    global edgeDeveloperSnoozeDeferred
    edgeDeveloperSnoozeDeferred := true
    ; 주기적으로 감시하지 않는다. 조회도우미 종료 시 Edge 상태를 다시 확인한다.
}

TryDeferredEdgeDeveloperWarningSnooze(args*) {
    global edgeDeveloperSnoozeDeferred, EDGE_DEV_WARNING_SNOOZE_DAYS
    ; OnExit에서는 예약 여부와 관계없이 마지막으로 한 번 확인한다.
    isExitCheck := args.Length > 0
    if (!edgeDeveloperSnoozeDeferred && !isExitCheck) || ProcessExist("msedge.exe")
        return false

    try {
        targets := FindEdgeDeveloperSnoozeProfiles(false)
        if !targets.Length {
            edgeDeveloperSnoozeDeferred := false
            return true
        }
        expiration := ChromiumTimeAfterDays(EDGE_DEV_WARNING_SNOOZE_DAYS)
        for target in targets
            UpdateEdgeDeveloperWarningSnooze(target["PreferencesPath"], expiration)
        edgeDeveloperSnoozeDeferred := false
        InstallerDebugLog("edge-snooze.exit-check-complete updated=" targets.Length)
        return true
    } catch as err {
        InstallerDebugLog("edge-snooze.deferred-error", err)
        return false
    }
}

FindEdgeDeveloperSnoozeProfiles(forceRefresh := false, userDataRoots := 0) {
    global EDGE_DEV_WARNING_RENEW_BEFORE_DAYS
    if !IsObject(userDataRoots)
        userDataRoots := GetEdgeUserDataRoots()

    profiles := []
    renewBefore := ChromiumTimeAfterDays(EDGE_DEV_WARNING_RENEW_BEFORE_DAYS)
    for userDataRoot in userDataRoots {
        if !DirExist(userDataRoot)
            continue
        loop files userDataRoot "\*", "D" {
            profileName := A_LoopFileName
            if profileName = "Guest Profile" || profileName = "System Profile"
                continue
            profilePath := A_LoopFileFullPath
            preferencesPath := profilePath "\Preferences"
            if !FileExist(preferencesPath) || !EdgeProfileDeveloperModeEnabled(profilePath)
                continue
            expiration := ReadEdgeDeveloperWarningSnooze(preferencesPath)
            if forceRefresh || expiration < renewBefore {
                profiles.Push(Map(
                    "ProfilePath", profilePath,
                    "PreferencesPath", preferencesPath,
                    "Expiration", expiration
                ))
            }
        }
    }
    return profiles
}

GetEdgeUserDataRoots() {
    localAppData := EnvGet("LOCALAPPDATA")
    return [
        localAppData "\Microsoft\Edge\User Data",
        localAppData "\Microsoft\Edge Beta\User Data",
        localAppData "\Microsoft\Edge Dev\User Data",
        localAppData "\Microsoft\Edge SxS\User Data"
    ]
}

EdgeProfileDeveloperModeEnabled(profilePath) {
    for fileName in ["Secure Preferences", "Preferences"] {
        preferencesPath := profilePath "\" fileName
        if !FileExist(preferencesPath)
            continue
        try {
            preferences := JSON.parse(FileRead(preferencesPath, "UTF-8"))
            if preferences is Map
                && preferences.Has("extensions") && preferences["extensions"] is Map
                && preferences["extensions"].Has("ui") && preferences["extensions"]["ui"] is Map
                && preferences["extensions"]["ui"].Get("developer_mode", false)
                return true
        } catch as err {
            InstallerDebugLog("edge-snooze.developer-mode-read-error path=" preferencesPath, err)
        }
    }
    return false
}

ReadEdgeDeveloperWarningSnooze(preferencesPath) {
    try {
        preferences := JSON.parse(FileRead(preferencesPath, "UTF-8"))
        if !(preferences is Map)
            return 0
        extensions := preferences.Get("extensions", 0)
        if !(extensions is Map)
            return 0
        ui := extensions.Get("ui", 0)
        if !(ui is Map)
            return 0
        value := String(ui.Get("dev_mode_warning_snooze_end_time", ""))
        return RegExMatch(value, "^\d{15,18}$") ? value + 0 : 0
    } catch as err {
        InstallerDebugLog("edge-snooze.expiration-read-error path=" preferencesPath, err)
        return 0
    }
}

UpdateEdgeDeveloperWarningSnooze(preferencesPath, expiration) {
    if ProcessExist("msedge.exe")
        throw Error("Microsoft Edge가 실행 중이어서 프로필 설정을 수정하지 않았습니다.")

    preferences := JSON.parse(FileRead(preferencesPath, "UTF-8"), true)
    if !(preferences is Map)
        throw Error("Edge Preferences의 최상위 JSON 형식이 올바르지 않습니다.`n" preferencesPath)
    if !preferences.Has("extensions") || !(preferences["extensions"] is Map)
        preferences["extensions"] := Map()
    extensions := preferences["extensions"]
    if !extensions.Has("ui") || !(extensions["ui"] is Map)
        extensions["ui"] := Map()
    extensions["ui"]["dev_mode_warning_snooze_end_time"] := String(expiration)

    serialized := JSON.stringify(preferences, 0)
    ; 기록 전에 새 JSON을 다시 해석해 대상 값과 전체 문법을 검증한다.
    verified := JSON.parse(serialized)
    actual := verified["extensions"]["ui"].Get("dev_mode_warning_snooze_end_time", "")
    if String(actual) != String(expiration)
        throw Error("Edge 개발자 모드 경고 유예 값 검증에 실패했습니다.")

    temporaryPath := preferencesPath ".docs-auto-" DllCall("GetCurrentProcessId", "UInt") ".tmp"
    try {
        if FileExist(temporaryPath)
            FileDelete(temporaryPath)
        FileAppend(serialized, temporaryPath, "UTF-8-RAW")
        if ProcessExist("msedge.exe")
            throw Error("Microsoft Edge가 다시 실행되어 프로필 설정 교체를 중단했습니다.")
        if !DllCall("Kernel32\MoveFileExW", "Str", temporaryPath, "Str", preferencesPath, "UInt", 0x9, "Int")
            throw OSError(A_LastError, "Edge Preferences 원자적 교체 실패")
    } catch {
        try FileDelete(temporaryPath)
        throw
    }
}

ChromiumTimeAfterDays(days) {
    fileTime := Buffer(8, 0)
    DllCall("Kernel32\GetSystemTimeAsFileTime", "Ptr", fileTime)
    currentMicroseconds := NumGet(fileTime, 0, "Int64") // 10
    return currentMicroseconds + Round(days * 86400 * 1000000)
}

CloseEdgeForDeveloperWarningSnooze() {
    for hwnd in WinGetList("ahk_exe msedge.exe") {
        if DllCall("User32\IsWindowVisible", "Ptr", hwnd, "Int")
            try WinClose(hwnd)
    }

    gracefulDeadline := A_TickCount + 5000
    while ProcessExist("msedge.exe") && A_TickCount < gracefulDeadline
        Sleep(100)

    ; 백그라운드 모드 프로세스는 창을 닫아도 남으므로 사용자 확인 후에만 종료한다.
    forceDeadline := A_TickCount + 5000
    while pid := ProcessExist("msedge.exe") {
        try ProcessClose(pid)
        if A_TickCount >= forceDeadline
            break
        Sleep(100)
    }
    if ProcessExist("msedge.exe")
        throw Error("Microsoft Edge를 완전히 종료하지 못했습니다. Edge를 직접 종료한 뒤 다시 시도해 주세요.")
}

RestartEdgeAfterDeveloperWarningSnooze(hadVisibleWindow) {
    edgePath := FindEdgeExecutable()
    command := '"' edgePath '"'
    command .= hadVisibleWindow ? " --restore-last-session" : " --no-startup-window --win-session-start"
    Run(command)
    deadline := A_TickCount + 5000
    while !ProcessExist("msedge.exe") && A_TickCount < deadline
        Sleep(100)
    if !ProcessExist("msedge.exe")
        throw Error("Microsoft Edge를 다시 시작하지 못했습니다.")
}

CloseExtensionManagementTab(edgeHwnd) {
    global installerOwnsEdgeWindow, installerEdgeHwnd
    if !edgeHwnd || !WinExist(edgeHwnd)
        return
    if installerOwnsEdgeWindow {
        WinClose(edgeHwnd)
        installerOwnsEdgeWindow := false
        installerEdgeHwnd := 0
        return
    }
    WinActivate(edgeHwnd)
    if !WinWaitActive(edgeHwnd,, 3)
        return
    ; 사용자가 보던 탭을 닫지 않도록, 확장 관리 화면(edge://extensions)이 앞에 있을 때만 닫는다.
    Sleep(250)
    loop 3 {
        title := ""
        try title := WinGetTitle(edgeHwnd)
        if RegExMatch(title, "i)^(확장|Extensions)(\s|$)") {
            Send("^w")
            InstallerDebugLog("installer.extensions-tab closed")
            return
        }
        Sleep(300)
    }
    InstallerDebugLog("installer.extensions-tab not-front title-skip")
}

FinishInstall(title, detail, showResult := true) {
    global installButton, closeButton, installerFinished
    installerFinished := true
    UpdateInstallerStatus(title, detail, 100)
    installButton.Visible := false
    SetInstallerButtonElevationShield(false)
    closeButton.Text := "닫기"
    closeButton.Enabled := true
    closeButton.Focus()
    if showResult
        ShowInstallResult(title, detail)
}

CloseInstaller(*) {
    global installerGui, installerEmbedded, installerFinished, installerCompletionCallback
    try installerGui.Destroy()
    InstallerDebugLog("installer.close finished=" installerFinished " embedded=" installerEmbedded)
    if installerEmbedded {
        callback := installerCompletionCallback
        installerCompletionCallback := 0
        if IsObject(callback)
            SetTimer(callback.Bind(installerFinished), -10)
        return
    }
    ExitApp()
}

GetInstallerExtensionDirectory() {
    global DOCS_EXTENSION_DIR
    if IsSet(DOCS_EXTENSION_DIR) && DirExist(DOCS_EXTENSION_DIR)
        return GetInstallerFullPath(DOCS_EXTENSION_DIR)
    if DirExist(A_ScriptDir "\edge-extension")
        return GetInstallerFullPath(A_ScriptDir "\edge-extension")
    return GetInstallerFullPath(A_ScriptDir "\edge-extension")
}

GetInstallerFullPath(path) {
    required := DllCall("Kernel32\GetFullPathNameW", "Str", path, "UInt", 0, "Ptr", 0, "Ptr", 0, "UInt")
    if !required
        throw OSError(A_LastError, "절대경로 변환 실패")
    pathBuffer := Buffer(required * 2, 0)
    length := DllCall("Kernel32\GetFullPathNameW", "Str", path, "UInt", required, "Ptr", pathBuffer.Ptr, "Ptr", 0, "UInt")
    if !length || length >= required
        throw OSError(A_LastError, "절대경로 변환 실패")
    return RTrim(StrGet(pathBuffer), "\/")
}

ConfigureEdgeBackgroundMode() {
    machinePolicyKey := "HKLM\Software\Policies\Microsoft\Edge"
    try machinePolicyValue := RegRead(machinePolicyKey, "BackgroundModeEnabled")
    catch
        machinePolicyValue := ""
    if machinePolicyValue = 0
        throw Error("조직의 Microsoft Edge 정책이 백그라운드 실행을 차단하고 있습니다.`n정책 관리자에게 BackgroundModeEnabled 허용을 요청해 주세요.")
    if machinePolicyValue = 1
        return true

    userPolicyKey := "HKCU\Software\Policies\Microsoft\Edge"
    try userPolicyValue := RegRead(userPolicyKey, "BackgroundModeEnabled")
    catch
        userPolicyValue := ""
    if userPolicyValue = 1
        return true

    ; 설치/복구 버튼에서 표시한 UAC 권한으로 대상 Windows 사용자의 HKCU에 기록한다.
    ; 표준 사용자가 다른 관리자 계정의 자격 증명을 입력해도 대상 SID를 유지한다.
    userSid := GetCurrentWindowsUserSid()
    commandTarget := A_IsCompiled
        ? '"' A_ScriptFullPath '"'
        : '"' A_AhkPath '" "' A_ScriptFullPath '"'
    command := '*RunAs ' commandTarget ' --set-edge-background-mode "' userSid '"'
    try exitCode := RunWait(command, A_ScriptDir, "Hide")
    catch as err
        throw Error("Microsoft Edge 백그라운드 모드 설정을 위한 UAC 권한을 얻지 못했습니다.`n" err.Message)
    if exitCode != 0
        throw Error("Microsoft Edge 백그라운드 모드를 설정하지 못했습니다. (권한 설정 프로세스 종료 코드: " exitCode ")")
    InstallerDebugLog("edge-background-mode.set-by-elevated-helper sid=" userSid)
    return true
}

SetInstallerButtonElevationShield(show := true) {
    global installButton
    if !IsObject(installButton)
        return
    ; BCM_SETSHIELD: Windows가 버튼에 표준 UAC 방패 아이콘을 표시한다.
    try SendMessage(0x160C, 0, show ? 1 : 0, installButton)
}

GetCurrentWindowsUserSid() {
    tokenHandle := 0
    sidStringPtr := 0
    processHandle := DllCall("Kernel32\GetCurrentProcess", "Ptr")
    if !DllCall("Advapi32\OpenProcessToken", "Ptr", processHandle, "UInt", 0x0008, "Ptr*", &tokenHandle, "Int")
        throw OSError(A_LastError, "현재 Windows 사용자 토큰 열기 실패")
    try {
        requiredSize := 0
        DllCall("Advapi32\GetTokenInformation", "Ptr", tokenHandle, "Int", 1, "Ptr", 0, "UInt", 0, "UInt*", &requiredSize, "Int")
        if !requiredSize
            throw OSError(A_LastError, "현재 Windows 사용자 SID 크기 확인 실패")
        tokenUser := Buffer(requiredSize, 0)
        if !DllCall("Advapi32\GetTokenInformation", "Ptr", tokenHandle, "Int", 1, "Ptr", tokenUser.Ptr, "UInt", requiredSize, "UInt*", &requiredSize, "Int")
            throw OSError(A_LastError, "현재 Windows 사용자 SID 확인 실패")
        sidPointer := NumGet(tokenUser, 0, "Ptr")
        if !DllCall("Advapi32\ConvertSidToStringSidW", "Ptr", sidPointer, "Ptr*", &sidStringPtr, "Int")
            throw OSError(A_LastError, "현재 Windows 사용자 SID 변환 실패")
        return StrGet(sidStringPtr, "UTF-16")
    } finally {
        if sidStringPtr
            DllCall("Kernel32\LocalFree", "Ptr", sidStringPtr, "Ptr")
        DllCall("Kernel32\CloseHandle", "Ptr", tokenHandle)
    }
}

ShowInstallResult(title, detail, isError := false) {
    global installerGui
    installerGui.Show("Center")
    try WinRestore("ahk_id " installerGui.Hwnd)
    WinActivate("ahk_id " installerGui.Hwnd)
    WinWaitActive("ahk_id " installerGui.Hwnd,, 2)
    ; MB_TOPMOST를 사용해 Edge 뒤에 결과 안내가 가려지지 않도록 한다.
    icon := isError ? 0x10 : 0x40
    MsgBox(detail, title, icon | 0x40000)
    WinActivate("ahk_id " installerGui.Hwnd)
}

UpdateInstallerStatus(title, detail, progress, isError := false) {
    global statusTitle, statusDetail, progressBar
    statusTitle.Text := title
    statusTitle.SetFont(isError ? "cB3261E" : "c1F2937")
    ; 진행 중 설명은 어려운 용어가 많아 표시하지 않고, 오류일 때만 이유를 보여 준다.
    statusDetail.Text := isError ? detail : ""
    progressBar.Value := progress
}

OpenInstalledExtension(edgeHwnd, extensionId) {
    if !edgeHwnd || !WinExist(edgeHwnd)
        return
    WinActivate(edgeHwnd)
    if !WinWaitActive(edgeHwnd,, 3)
        return
    Send("^t")
    Sleep(150)
    Send("^l")
    SendText("chrome-extension://" extensionId "/app.html")
    Send("{Enter}")
}

WaitForUIAElement(rootElement, condition, timeoutSeconds := 3) {
    timeoutSeconds := Max(0, Min(timeoutSeconds, 3))
    deadline := A_TickCount + (timeoutSeconds * 1000)
    lastError := ""
    while A_TickCount < deadline {
        try return rootElement.FindElement(condition)
        catch as err
            lastError := err.Message
        Sleep(150)
    }
    throw Error("화면 요소를 찾지 못했습니다." (lastError ? "`n" lastError : ""))
}

WaitForAnyUIAElement(rootElement, conditions, timeoutSeconds := 3) {
    timeoutSeconds := Max(0, Min(timeoutSeconds, 3))
    deadline := A_TickCount + (timeoutSeconds * 1000)
    while A_TickCount < deadline {
        for condition in conditions {
            try return rootElement.FindElement(condition)
        }
        Sleep(150)
    }
    throw Error("필요한 화면 단추를 찾지 못했습니다.")
}

TryGetUIAElement(rootElement, condition, timeoutSeconds := 1) {
    timeoutSeconds := Max(0, Min(timeoutSeconds, 3))
    deadline := A_TickCount + (timeoutSeconds * 1000)
    while A_TickCount < deadline {
        try return rootElement.FindElement(condition)
        Sleep(150)
    }
    return 0
}

TryGetInstalledExtensionElement(rootElement, timeoutSeconds := 3) {
    global EXTENSION_NAME
    timeoutSeconds := Max(0, Min(timeoutSeconds, 3))
    deadline := A_TickCount + (timeoutSeconds * 1000)
    while A_TickCount < deadline {
        ; 페이지 로드가 끝난 뒤 노출되는 정확한 제목 요소를 우선 사용한다.
        try return rootElement.FindElement({Name: EXTENSION_NAME})

        ; Edge 버전에 따라 카드 전체의 접근성 이름에 확장 이름·버전·ID가
        ; 합쳐져 노출된다. 정확한 제목이 아직 없으면 해당 카드도 허용한다.
        try {
            elements := rootElement.GetChildren(, 4)
            for element in elements {
                name := ""
                try name := String(element.Name)
                if InStr(name, EXTENSION_NAME) = 1
                    && (InStr(name, "ID:") || InStr(name, "확장 꺼짐") || InStr(name, "확장 켜짐"))
                    return element
            }
        }
        Sleep(100)
    }
    return 0
}

EnsureInstalledExtensionEnabled(nameElement) {
    toggle := FindInstalledExtensionEnableToggle(nameElement)
    if !toggle {
        InstallerDebugLog("installer.extension-enable toggle-not-found")
        return -1
    }

    state := -1
    try state := toggle.ToggleState
    InstallerDebugLog("installer.extension-enable state=" state)
    if state = 1
        return 0
    if state != 0
        return -1

    try toggle.Click()
    catch as err {
        InstallerDebugLog("installer.extension-enable click-error", err)
        return -1
    }

    deadline := A_TickCount + 3000
    while A_TickCount < deadline {
        try {
            if toggle.ToggleState = 1 {
                Sleep(250)
                return 1
            }
        }
        Sleep(100)
    }
    InstallerDebugLog("installer.extension-enable timeout")
    return -1
}

FindInstalledExtensionEnableToggle(nameElement) {
    container := nameElement
    Loop 14 {
        ; Chromium 확장 카드의 cr-toggle은 보통 DOM id가 UIA AutomationId로
        ; 노출된다. 확장 이름에서 가까운 조상부터 찾아 다른 확장의 토글을
        ; 잘못 누르지 않도록 한다.
        for automationId in ["enableToggle", "enable-toggle"] {
            try {
                candidate := container.FindElement({AutomationId: automationId})
                if candidate.IsTogglePatternAvailable
                    return candidate
            }
        }

        ; Edge 버전에 따라 AutomationId가 비어 있는 경우에는 현재 카드 안의
        ; TogglePattern 요소가 정확히 하나일 때만 안전하게 사용한다.
        toggleCandidates := []
        try {
            elements := container.GetChildren(, 4)
            for element in elements {
                try {
                    if !element.IsTogglePatternAvailable
                        continue
                    toggleCandidates.Push(element)
                }
            }
        }
        if toggleCandidates.Length = 1
            return toggleCandidates[1]

        try container := container.Parent
        catch
            break
    }
    return 0
}

TryReloadInstalledExtension(nameElement, rootElement := 0) {
    container := nameElement
    Loop 14 {
        try {
            reloadButton := container.FindElement({Type: "Button", AutomationId: "dev-reload-button"})
            reloadButton.Click()
            Sleep(800)
            return true
        }
        try {
            reloadButton := container.FindElement({Type: "Button", Name: "다시 로드"})
            reloadButton.Click()
            Sleep(800)
            return true
        }
        try container := container.Parent
        catch
            break
    }
    ; Edge 버전에 따라 확장 이름과 다시 로드 버튼이 UIA 트리의 서로 다른
    ; 가지에 놓인다. 전체 화면에서 후보가 하나뿐이면 안전하게 그 버튼을 쓴다.
    if rootElement {
        for condition in [
            {Type: "Button", AutomationId: "dev-reload-button"},
            {Type: "Button", Name: "다시 로드"},
            {Type: "Button", Name: "Reload"}
        ] {
            try {
                candidates := rootElement.FindAll(condition)
                if candidates.Length = 1 {
                    candidates[1].Click()
                    Sleep(800)
                    return true
                }
            }
        }
    }
    return false
}

WaitForInstallerBridge(timeoutMs := 3000, limitMs := 3000) {
    timeoutMs := Max(0, Min(timeoutMs, limitMs))
    deadline := A_TickCount + timeoutMs
    while A_TickCount < deadline {
        if IsInstallerBridgeReady() && InstallerBridgeIsCurrent()
            return true
        Sleep(100)
    }
    return false
}

; 브리지 프로세스가 살아 있어도 Edge가 캐시해 둔 예전 서비스 워커(background.js)를
; 계속 실행하고 있을 수 있다. 조회도우미에 포함되어 실행될 때는 실제 명령 버전까지
; 확인해, 예전 버전이면 호출부가 확장 프로그램을 다시 로드하도록 한다.
InstallerBridgeIsCurrent() {
    global InstallerBridgeProbe
    if !(IsSet(InstallerBridgeProbe) && InstallerBridgeProbe is Func)
        return true
    try return InstallerBridgeProbe.Call(1500)
    catch
        return false
}

; 새로 등록한 확장이 예전 서비스 워커로 떠 있으면 개발자 모드의 다시 로드로 교체한다.
ReloadInstalledExtensionIfOutdated(edgeHwnd) {
    global InstallerBridgeProbe
    if !(IsSet(InstallerBridgeProbe) && InstallerBridgeProbe is Func)
        return
    if WaitForInstallerBridge(3000)
        return
    InstallerDebugLog("installer.bridge-outdated reloading-extension")
    UpdateInstallerStatus("커넥터 다시 시작 중…", "이전 버전의 서비스 워커를 새 버전으로 교체하고 있습니다.", 94)
    edgeElement := UIA.ElementFromHandle(edgeHwnd)
    extensionElement := TryGetInstalledExtensionElement(edgeElement, 3)
    if !extensionElement || !TryReloadInstalledExtension(extensionElement, edgeElement)
        throw Error("확장 프로그램이 이전 버전으로 실행 중인데 '다시 로드' 버튼을 찾지 못했습니다.`nEdge 확장 관리 화면에서 통합연결 커넥터(문서조회 도우미)를 직접 다시 로드한 뒤 다시 시도해 주세요.")
    if !WaitForInstallerBridge(8000, 8000)
        throw Error("확장 프로그램을 다시 로드했지만 새 버전의 브리지가 시작되지 않았습니다.`nEdge 확장 관리 화면에서 오류를 확인한 뒤 다시 시도해 주세요.")
    InstallerDebugLog("installer.bridge-outdated reload-complete")
}

CompleteInstallerRecovery(detail, edgeHwnd := 0) {
    global installButton, closeButton, installerFinished, installerEmbedded, installerEdgeHwnd
    installerFinished := true
    if !edgeHwnd
        edgeHwnd := installerEdgeHwnd
    if edgeHwnd
        CloseExtensionManagementTab(edgeHwnd)
    UpdateInstallerStatus("연결 복구가 완료되었습니다", detail, 100)
    installButton.Text := "설치됨"
    installButton.Enabled := false
    closeButton.Text := "닫기"
    closeButton.Enabled := true
    if installerEmbedded
        CloseInstaller()
}

InstallNativeHost(extensionElement) {
    extensionDirectory := GetInstallerExtensionDirectory()
    hostDirectory := extensionDirectory "\native-host"
    scriptPath := hostDirectory "\install-native-host.ps1"
    executablePath := hostDirectory "\HandyLauncher.exe"
    manifestPath := GetInstallerFullPath(hostDirectory "\kr.co.humetro.handy_launcher.json")
    registryKey := "HKCU\Software\Microsoft\Edge\NativeMessagingHosts\kr.co.humetro.handy_launcher"

    if !FileExist(scriptPath)
        throw Error("핸디웨어 실행 도우미 설치 스크립트를 찾을 수 없습니다.`n" scriptPath)

    extensionId := ""
    try extensionId := FindExtensionId(extensionElement)
    InstallerDebugLog("native-host.install begin id=" extensionId " directory=" hostDirectory)
    powershellPath := FindWindowsPowerShell()
    command := '"' powershellPath '" -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' scriptPath '"'
    if extensionId
        command .= ' -ExtensionId "' extensionId '"'

    try exitCode := RunWait(command, hostDirectory, "Hide")
    catch as err
        throw Error("핸디웨어 실행 도우미 설치 스크립트를 실행하지 못했습니다.`n" err.Message)

    if exitCode != 0
        throw Error("핸디웨어 실행 도우미 설치가 실패했습니다. (PowerShell 종료 코드: " exitCode ")")
    InstallerDebugLog("native-host.install script-exitCode=" exitCode)
    if !FileExist(executablePath)
        throw Error("핸디웨어 실행 도우미 EXE가 생성되지 않았습니다.`n" executablePath)
    if !FileExist(manifestPath)
        throw Error("Native Messaging Host 등록 파일이 생성되지 않았습니다.`n" manifestPath)

    try registeredManifest := RegRead(registryKey)
    catch as err
        throw Error("Native Messaging Host 레지스트리 등록을 확인하지 못했습니다.`n" err.Message)
    registeredManifest := GetInstallerFullPath(registeredManifest)
    if StrLower(registeredManifest) != StrLower(manifestPath)
        throw Error("Native Messaging Host 레지스트리 경로가 올바르지 않습니다.`n" registeredManifest)

    manifestText := FileRead(manifestPath, "UTF-8")
    if extensionId && !InStr(manifestText, "chrome-extension://" extensionId "/")
        throw Error("Native Messaging Host에 현재 확장 프로그램 ID가 등록되지 않았습니다.")
    if !extensionId && !RegExMatch(manifestText, "i)chrome-extension://[a-p]{32}/")
        throw Error("Native Messaging Host에서 등록된 확장 프로그램 ID를 확인하지 못했습니다.")
    InstallerDebugLog("native-host.install verified manifest=" manifestPath)
}

EnsureInstallerDeveloperMode(edgeHwnd) {
    edgeElement := UIA.ElementFromHandle(edgeHwnd)
    devSwitch := FindDeveloperModeSwitch(edgeHwnd, edgeElement)
    toggleState := -1
    try toggleState := devSwitch.ToggleState
    if toggleState != 1 {
        UpdateInstallerStatus("설치 준비 중…", "확장 프로그램을 다시 로드할 수 있도록 준비하고 있습니다.", 84)
        devSwitch.Click()
        Sleep(500)
    }
    CloseExtensionsSidebarIfOpened(edgeHwnd)
    if toggleState != 1 {
        if !EnsureEdgeDeveloperWarningSnooze(true)
            throw Error("Edge 재시작이 취소되어 개발자 모드 경고 유예 설정을 완료하지 못했습니다.")
        edgeHwnd := OpenExtensionManagementTab()
    }
    return edgeHwnd
}

FindDeveloperModeSwitch(edgeHwnd, edgeElement) {
    global installerOpenedExtensionsSidebar
    ; 좁은 Edge 창에서는 확장 관리 페이지가 내비게이션 서랍을 접으면서
    ; 개발자 모드 토글도 UIA 트리에서 사라진다. 먼저 바로 찾고, 없으면
    ; cr-toolbar의 메뉴 버튼을 눌러 서랍을 연 뒤 다시 찾는다.
    try return edgeElement.FindElement({Type: "Button", AutomationId: "dev-switch"})

    menuButton := 0
    for condition in [
        {Type: "Button", Name: "확장 메뉴"},
        {Type: "Button", AutomationId: "menuButton"},
        {Type: "Button", Name: "기본 메뉴"},
        {Type: "Button", Name: "주 메뉴"},
        {Type: "Button", Name: "메인 메뉴"},
        {Type: "Button", Name: "Main menu"},
        {Type: "Button", Name: "Menu"}
    ] {
        try menuButton := edgeElement.FindElement(condition)
        if menuButton {
            matchedName := ""
            matchedAutomationId := ""
            try matchedName := condition.Name
            try matchedAutomationId := condition.AutomationId
            InstallerDebugLog("installer.extensions-sidebar menu-found name=" matchedName
                " automationId=" matchedAutomationId)
            break
        }
    }
    if menuButton {
        InstallerDebugLog("installer.extensions-sidebar opening")
        menuButton.Click()
        Sleep(500)
        installerOpenedExtensionsSidebar := true
        edgeElement := UIA.ElementFromHandle(edgeHwnd)
    } else {
        InstallerDebugLog("installer.extensions-sidebar menu-button-not-found")
    }
    return WaitForUIAElement(edgeElement, {Type: "Button", AutomationId: "dev-switch"}, 3)
}

CloseExtensionsSidebarIfOpened(edgeHwnd) {
    global installerOpenedExtensionsSidebar
    if !installerOpenedExtensionsSidebar
        return

    edgeElement := UIA.ElementFromHandle(edgeHwnd)
    menuButton := TryGetUIAElement(edgeElement, {Type: "Button", Name: "확장 메뉴"}, 3)
    if !menuButton
        throw Error("확장 관리 화면의 좌측 메뉴를 닫지 못했습니다.`n'확장 메뉴' 단추를 확인해 주세요.")
    InstallerDebugLog("installer.extensions-sidebar closing")
    menuButton.Click()
    Sleep(500)
    installerOpenedExtensionsSidebar := false
}

InstallerDebugLog(message, err := 0) {
    logDirectory := EnvGet("LOCALAPPDATA") "\Humetro\DocsAuto\logs"
    logPath := logDirectory "\docs-auto.log"
    try {
        if !DirExist(logDirectory)
            DirCreate(logDirectory)
        detail := ""
        if IsObject(err) {
            detail := " | message=" err.Message
            try detail .= " what=" err.What
            try detail .= " file=" err.File
            try detail .= " line=" err.Line
            try detail .= " stack=" StrReplace(err.Stack, "`n", " <- ")
        }
        line := FormatTime(, "yyyy-MM-dd HH:mm:ss") " | tick=" A_TickCount
        line .= " | pid=" DllCall("GetCurrentProcessId", "UInt") " | " message detail "`r`n"
        FileAppend(line, logPath, "UTF-8")
    }
}

FindWindowsPowerShell() {
    candidates := [
        A_WinDir "\System32\WindowsPowerShell\v1.0\powershell.exe",
        A_WinDir "\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
    ]
    for candidate in candidates {
        if FileExist(candidate)
            return candidate
    }
    throw Error("Windows PowerShell 실행 파일을 찾을 수 없습니다.")
}

FindExtensionId(nameElement) {
    container := nameElement
    Loop 8 {
        if extensionId := FindExtensionIdInTree(container)
            return extensionId
        try container := container.Parent
        catch
            break
    }
    throw Error("Edge 확장 프로그램 ID를 확인하지 못했습니다.`n개발자 모드에서 확장 프로그램 ID가 표시되는지 확인하세요.")
}

FindExtensionIdInTree(rootElement) {
    elements := [rootElement]
    try elements.Push(rootElement.GetChildren(, 4)*)

    for element in elements {
        values := []
        try values.Push(element.Name)
        try {
            if element.IsValuePatternAvailable
                values.Push(element.Value)
        }
        try values.Push(element.HelpText)
        for value in values {
            if RegExMatch(String(value), "i)(?:ID\s*:\s*)?([a-p]{32})", &match)
                return StrLower(match[1])
        }
    }
    return ""
}
