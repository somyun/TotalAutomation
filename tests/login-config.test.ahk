#Requires AutoHotkey v2.0
#NoTrayIcon
#SingleInstance Off
; 로그인 개선(2단계) 검사: 설정 비밀번호 저장 형식, UI 전달 시 비밀번호 제거, 메모리 보관소, 포털 오류 분류.
; 실제 포털·SAP에는 접속하지 않는다.
#Include %A_ScriptDir%\..\Lib\JSON.ahk
#Include %A_ScriptDir%\..\Lib\CryptAES.ahk
#Include %A_ScriptDir%\..\Lib\HttpSession.ahk
#Include %A_ScriptDir%\..\Lib\SessionAuth.ahk
#Include %A_ScriptDir%\..\Lib\EdgeBridge.ahk
#Include %A_ScriptDir%\..\Lib\SecretStore.ahk
#Include %A_ScriptDir%\..\설정관리.ahk
#Include %A_ScriptDir%\..\로그인관리.ahk

; 로그인관리.ahk가 참조하는 Main 쪽 함수·객체 대역
global wv := 0, ConfigBinId := "", ConfigApiKey := "", MainGui := ""
LogDebug(*) {
}
RestoreWindow(*) {
}
LoadConfigData(*) {
}
UpdateSapFile(*) {
}
StartAutoExitTimer(*) {
}
AutoImportWorkersOnLogin(*) {
}
RequestGuntaeData(*) {
}
RunPendingAutoImportWorkers(*) {
}
AutoRefreshERPOrder(*) {
}
class SessionManager {
    static AuthFailure := 0, SkipReadyHooks := false, Session := 0
    static IsReady(*) => false
    static AcquireAsync(*) => false
    static Reacquire(*) => false
    static Clear(*) {
    }
    static PromptAuthFailure(*) {
    }
    static PromptPasswordChange(*) {
    }
}
class SapRfcService {
    static VerifyPassword(*) => "error"
}
class HeadlessAutomation {
    __New(*) {
    }
    GetWorkerList(*) => []
}
class WorkLogManager {
    static GetCurrentContext(*) => Map()
}

failures := []
Check(condition, label) {
    global failures
    if !condition
        failures.Push(label)
}

workDir := A_Temp "\ta-login-config-test-" A_TickCount
DirCreate(workDir)
ConfigManager.ConfigPath := workDir "\config.json"

try {
    ; 1) 구버전 설정: 평문 + 2차 비밀번호 저장 → 로드 시 2차 제거, DPAPI로 다시 저장
    legacy := '{"users":{"123456":{"profile":{"id":"123456","name":"홍길동","webPW":"Web!pw1","pw2":"654321","sapPW":"Sap#pw2"}}},"appSettings":{}}'
    FileAppend(legacy, ConfigManager.ConfigPath, "UTF-8-RAW")
    Check(ConfigManager.Load(), "load plain legacy")
    raw := FileRead(ConfigManager.ConfigPath, "UTF-8")
    Check(!InStr(raw, "pw2"), "pw2 removed from file")
    Check(!InStr(raw, "Web!pw1") && !InStr(raw, "Sap#pw2"), "no plaintext in file")
    Check(InStr(raw, '"webPW":"DPAPI_') && InStr(raw, '"sapPW":"DPAPI_'), "dpapi format saved")
    profile := ConfigManager.Config["users"]["123456"]["profile"]
    Check(profile["webPW"] == "Web!pw1" && profile["sapPW"] == "Sap#pw2", "decrypted in memory after migration")
    Check(!profile.Has("pw2"), "pw2 removed in memory")

    ; 2) DPAPI 형식 다시 읽기
    ConfigManager.Config := Map()
    Check(ConfigManager.Load(), "reload dpapi")
    profile := ConfigManager.Config["users"]["123456"]["profile"]
    Check(profile["webPW"] == "Web!pw1" && profile["sapPW"] == "Sap#pw2", "dpapi roundtrip")
    Check(!ConfigManager.NeedsPasswordReset, "no reset after dpapi reload")

    ; 3) 구 형식 ENC_(파일 ID 키 AES) 읽기 → DPAPI로 전환
    key := ConfigManager.GetKey()
    encWeb := "ENC_" Encrypt("_OK_Old*web", key)
    oldCfg := '{"users":{"222222":{"profile":{"id":"222222","name":"구버전","webPW":"' encWeb '","pw2":"ENC_x"}}},"appSettings":{}}'
    FileOpen(ConfigManager.ConfigPath, "w", "UTF-8-RAW").Write(oldCfg)
    ConfigManager.Config := Map()
    Check(ConfigManager.Load(), "load ENC_ legacy")
    profile := ConfigManager.Config["users"]["222222"]["profile"]
    Check(profile["webPW"] == "Old*web", "ENC_ decrypted")
    raw := FileRead(ConfigManager.ConfigPath, "UTF-8")
    Check(InStr(raw, '"webPW":"DPAPI_') && !InStr(raw, "ENC_") && !InStr(raw, "pw2"), "ENC_ migrated to dpapi")

    ; 4) UI 전달용 사본에는 비밀번호가 없다
    ConfigManager.Config["users"]["123456"] := Map("profile", Map("id", "123456", "name", "홍길동", "webPW", "Web!pw1", "sapPW", ""))
    ui := ConfigManager.ForUi()
    uiProfile := ui["users"]["123456"]["profile"]
    Check(!uiProfile.Has("webPW") && !uiProfile.Has("sapPW") && !uiProfile.Has("pw2"), "ForUi strips secrets")
    Check(uiProfile["hasWebPW"] == JSON.true && uiProfile["hasSapPW"] == JSON.false, "ForUi has flags")
    Check(!InStr(JSON.stringify(ui), "Web!pw1"), "ForUi json has no secret")
    for p in ConfigManager.GetProfiles()
        Check(!p.Has("webPW"), "GetProfiles strips secrets")
    Check(ConfigManager.Config["users"]["123456"]["profile"]["webPW"] == "Web!pw1", "ForUi does not modify config")

    ; 5) UI가 보낸 설정으로 교체해도 비밀번호는 기존 값 유지(UI 값 무시)
    fromUi := JSON.parse(JSON.stringify(ui))
    fromUi["users"]["123456"]["profile"]["webPW"] := "Injected"
    fromUi["users"]["123456"]["profile"]["pw2"] := "111111"
    fromUi["users"]["123456"]["profile"]["team"] := "B조"
    ConfigManager.ReplaceFromUi(fromUi)
    p := ConfigManager.Config["users"]["123456"]["profile"]
    Check(p["webPW"] == "Web!pw1", "ReplaceFromUi keeps stored webPW")
    Check(!p.Has("pw2") && !p.Has("hasWebPW"), "ReplaceFromUi drops pw2 and flags")
    Check(p["team"] == "B조", "ReplaceFromUi applies other fields")

    ; 6) 비밀번호 저장은 허용 항목만
    ConfigManager.SetUserSecret("123456", "sapPW", "New$ap")
    Check(ConfigManager.Config["users"]["123456"]["profile"]["sapPW"] == "New$ap", "SetUserSecret sapPW")
    threw := false
    try ConfigManager.SetUserSecret("123456", "pw2", "123123")
    catch
        threw := true
    Check(threw, "SetUserSecret refuses pw2")
    Check(!InStr(FileRead(ConfigManager.ConfigPath, "UTF-8"), "New$ap"), "saved secret encrypted")

    ; 7) 포털 오류 분류
    Check(LoginFlow.ClassifyPortalError("포털 1차 비밀번호가 일치하지 않습니다. (오류 1/5회)") = "first", "classify first")
    Check(LoginFlow.ClassifyPortalError("포털 1차 비밀번호 확인에 실패했습니다.") = "first", "classify first generic")
    Check(LoginFlow.ClassifyPortalError("포털 1차 사용자 확인에 실패했습니다.") = "user", "classify user")
    Check(LoginFlow.ClassifyPortalError("포털 2차 비밀번호 확인에 실패했습니다.") = "second", "classify second")
    Check(LoginFlow.ClassifyPortalError("PORTAL_LOCKED: x") = "locked", "classify locked")
    Check(LoginFlow.ClassifyPortalError("PASSWORD_CHANGE_REQUIRED: x") = "change", "classify change")
    Check(LoginFlow.ClassifyPortalError("PW2_REQUIRED: x") = "pw2missing", "classify pw2 missing")
    Check(LoginFlow.ClassifyPortalError("포털 로그인 페이지 요청 실패: HTTP 0") = "network", "classify network")
    Check(LoginFlow.DisplayMessage("PORTAL_LOCKED: 잠김") == "잠김", "display strips prefix")

    ; 8) 근무조 표기 정리
    Check(LoginFlow.NormalizeTeam("A조") == "A조", "team A조")
    Check(LoginFlow.NormalizeTeam("c") == "C조", "team c")
    Check(LoginFlow.NormalizeTeam(" D 조 ") == "D조", "team D 조")
    Check(LoginFlow.NormalizeTeam("일근") == "일근", "team 일근")
    Check(LoginFlow.NormalizeTeam("교대") == "", "team unknown")

    ; 9) 세션 사용자: 저장 프로필 + 메모리 2차 비밀번호, 원본 프로필은 바꾸지 않음
    SecretStore.Set("pw2", "246810")
    base := Map("id", "123456", "webPW", "Web!pw1")
    su := LoginFlow.SessionUser(base)
    Check(su["pw2"] == "246810" && !base.Has("pw2"), "SessionUser adds pw2 to copy only")
    SecretStore.Clear()
    Check(LoginFlow.SessionUser(base)["pw2"] == "", "SessionUser empty pw2 when cleared")
} catch as err {
    failures.Push("exception: " err.Message " @" err.Line)
} finally {
    try DirDelete(workDir, true)
}

if failures.Length {
    out := "FAIL`n"
    for f in failures
        out .= f "`n"
    FileAppend(out, "*", "UTF-8")
    ExitApp(1)
}
FileAppend("PASS`n", "*", "UTF-8")
ExitApp(0)
