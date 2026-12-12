#Requires AutoHotkey v2.0
#Include "Lib\SessionAuth.ahk"
#Include "Lib\EdgeBridge.ahk"

class SessionManager {
    static Session := 0
    static State := "empty" ; empty, acquiring, ready, error
    static CurrentUser := 0
    static ReadyCallbacks := []
    static ErrorCallbacks := []
    ; 마지막으로 포털 인증에 실패한 자격정보는 SecretStore("authfail")에 암호화해 둔다. 같은 비밀번호로
    ; 자동 재시도하면 포털 오류 횟수(5회 잠금)만 늘어나므로, 비밀번호가 바뀌기 전까지 재시도를 막는다.
    static AuthFailure {
        get => SecretStore.Has("authfail")
        set {
            if !value
                SecretStore.Delete("authfail")
        }
    }
    ; 새 사용자 등록 중에는 세션 준비 후 근태·작업자 자동 조회를 하지 않는다(로그인 전 상태).
    static SkipReadyHooks := false

    static AcquireAsync(user, onReady := 0, onError := 0) {
        if IsObject(onReady)
            this.ReadyCallbacks.Push(onReady)
        if IsObject(onError)
            this.ErrorCallbacks.Push(onError)

        if (this.State = "acquiring")
            return true
        if !IsObject(user) || !user.Has("id") || user["id"] = "" {
            this.Fail("로그인 사용자 정보가 없습니다.")
            return false
        }
        if !user.Has("webPW") || user["webPW"] = "" {
            this.Fail("통합 비밀번호가 등록되지 않았습니다.")
            return false
        }
        ; 2차 비밀번호는 비어 있을 수 있다. Edge 공유·저장 세션이 없을 때만 필요하다(PW2_REQUIRED).
        if !user.Has("pw2")
            user["pw2"] := SecretStore.Get("pw2")
        if this._IsBlockedCredential(user) {
            LogDebug("인증 실패 이력이 있는 동일 비밀번호라 포털 로그인을 시도하지 않음. ID: " user["id"])
            this.Fail("AUTH_BLOCKED: 저장된 통합 비밀번호가 포털과 일치하지 않아 로그인을 중단했습니다. "
                . "계정 잠금을 막기 위해 같은 비밀번호로는 다시 시도하지 않습니다.")
            return false
        }

        ; 비밀번호는 보관하지 않고 사번만 기억한다(재획득 시 ConfigManager·SecretStore에서 다시 읽음).
        this.CurrentUser := Map("id", user["id"])
        SecretStore.Set("lastattempt", user["id"] "`n" user["webPW"] "`n" user["pw2"])
        this.Session := 0
        this.State := "acquiring"
        this.NotifyState("acquiring")

        if A_IsCompiled {
            workerPath := A_ScriptDir "\세션BG.exe"
            commandLine := Format('"{1}"', workerPath)
        } else {
            workerPath := A_ScriptDir "\세션BG.ahk"
            commandLine := Format('"{1}" "{2}" --session-worker', A_AhkPath, workerPath)
        }

        if !FileExist(workerPath) {
            this.Fail("세션 백그라운드 실행 파일을 찾을 수 없습니다.")
            return false
        }

        if !BackgroundProcessManager.Launch(commandLine, ObjBindMethod(this, "HandleWorkerFrame")) {
            this.Fail("세션 백그라운드 프로세스를 실행하지 못했습니다.")
            return false
        }

        credentials := Map(
            "사번", user["id"],
            "1차비번", user["webPW"],
            "2차비번", user["pw2"]
        )
        frame := SessionProtocol.EncodeFrame("SESSION_ACQUIRE", credentials)
        if !BackgroundProcessManager.SendInput(frame, false) {
            credentials["1차비번"] := ""
            credentials["2차비번"] := ""
            this.Fail("세션 인증정보를 백그라운드 프로세스에 전달하지 못했습니다.")
            return false
        }
        credentials["1차비번"] := ""
        credentials["2차비번"] := ""
        return true
    }

    static HandleWorkerFrame(line) {
        if (SubStr(line, 1, 15) = "SESSION_RESULT|") {
            try {
                frame := SessionProtocol.DecodeFrame(line, "SESSION_RESULT")
                session := SessionStore.FromBundle(frame.Payload)
                if !IsObject(this.CurrentUser) || session.EmployeeId != this.CurrentUser["id"]
                    throw Error("수신 세션의 사용자가 현재 로그인 계정과 다릅니다.")

                this.Session := session
                this.State := "ready"
                this.Save()
                ; 정적 검색에도 구 저장 형식이 소비처처럼 남지 않도록 이름을 분리해 1회 정리만 한다.
                legacyFile := A_ScriptDir "\." "saved_" "cookies" ".json"
                if FileExist(legacyFile)
                    try FileDelete(legacyFile)
                BackgroundProcessManager.SendInput("SESSION_SAVED")
                this.NotifyState("ready")
                LogDebug("통합 CookieJar 세션 준비 완료: 쿠키 " session.CookieJar.Count "개")

                callbacks := this.ReadyCallbacks
                this.ReadyCallbacks := []
                this.ErrorCallbacks := []
                for callback in callbacks {
                    try callback.Call(session)
                    catch as err
                        LogDebug("세션 준비 후 작업 실행 오류: " err.Message)
                }

                ; 작업자 자동 조회보다 근태 조회를 먼저 끝내 업무일지 상태가 누락되지 않게 한다.
                ; 새 사용자 등록 중(로그인 전)에는 등록 완료 후 LoginFlow.CompleteLogin이 실행한다.
                if this.SkipReadyHooks
                    return
                try RequestGuntaeData()
                try RunPendingAutoImportWorkers(session)
                try SetTimer AutoRefreshERPOrder, 3600000
            } catch as err {
                this.Fail(err.Message)
            }
            return
        }

        if (SubStr(line, 1, 14) = "SESSION_ERROR|") {
            try {
                frame := SessionProtocol.DecodeFrame(line, "SESSION_ERROR")
                message := frame.Payload.Has("message") ? frame.Payload["message"] : "통합 로그인 실패"
            } catch as err {
                message := "세션 오류 응답을 해석하지 못했습니다: " err.Message
            }
            this.Fail(message)
        }
    }

    static IsReady(employeeId := "") {
        if (this.State != "ready" || !IsObject(this.Session))
            return false
        if (employeeId != "" && this.Session.EmployeeId != employeeId)
            return false
        return this.Session.CookieJar.Count > 0
    }

    static Request(method, url, body := "", headers := 0) {
        if !this.IsReady()
            throw Error("SESSION_NOT_READY: 통합 로그인 세션이 준비되지 않았습니다.")

        try {
            return this._RequestOnce(method, url, body, headers)
        } catch as firstError {
            if !this.IsExpiredError(firstError)
                throw firstError

            LogDebug("요청에서 세션 만료 감지: 통합 세션을 재획득한 뒤 요청을 1회 재실행합니다.")
            if !this._ReacquireAndWait(&acquireError)
                throw Error("SESSION_RETRY_FAILED: " acquireError)

            try {
                return this._RequestOnce(method, url, body, headers)
            } catch as secondError {
                throw Error("SESSION_RETRY_FAILED: " secondError.Message)
            }
        }
    }

    static _RequestOnce(method, url, body := "", headers := 0) {
        if !this.IsReady()
            throw Error("SESSION_NOT_READY: 통합 로그인 세션이 준비되지 않았습니다.")
        beforeRevision := this.Session.CookieRevision
        try {
            response := this.Session.Request(method, url, body, headers)
            if this._LooksExpiredResponse(response)
                throw Error("SESSION_EXPIRED: 서버가 로그인 만료 응답을 반환했습니다.")
            if (this.Session.CookieRevision != beforeRevision)
                this.Save()
            return response
        } catch as err {
            if this.IsExpiredError(err)
                this.State := "empty"
            throw err
        }
    }

    static _ReacquireAndWait(&errorMessage) {
        waiter := {Done: false, Success: false, Message: ""}
        readyCallback := ObjBindMethod(this, "_CompleteWaitReady", waiter)
        errorCallback := ObjBindMethod(this, "_CompleteWaitError", waiter)
        if !this.Reacquire(readyCallback, errorCallback) {
            errorMessage := "통합 세션 재획득을 시작하지 못했습니다."
            return false
        }

        startedAt := A_TickCount
        while !waiter.Done && (A_TickCount - startedAt < 180000)
            Sleep(50)

        if !waiter.Done {
            BackgroundProcessManager.Cleanup()
            this.Fail("통합 세션 재획득 시간이 초과되었습니다.")
            errorMessage := "통합 세션 재획득 시간이 초과되었습니다."
            return false
        }
        errorMessage := waiter.Message
        return waiter.Success
    }

    static _CompleteWaitReady(waiter, *) {
        waiter.Success := true
        waiter.Done := true
    }

    static _CompleteWaitError(waiter, message) {
        waiter.Message := message
        waiter.Done := true
    }

    static _LooksExpiredResponse(response) {
        lowerUrl := StrLower(response.Url)
        if InStr(lowerUrl, "/user/login.face") || InStr(lowerUrl, "/irj/portal/login")
            return true

        text := response.Text
        if RegExMatch(text, "i)<Parameter[^>]+id=.ErrorCode.[^>]*>\s*-99999")
            return true
        if RegExMatch(text, "i)<title[^>]*>\s*로그\s*아웃\s*</title>")
            return true
        if InStr(lowerUrl, "ep.humetro.busan.kr") {
            lowerText := StrLower(text)
            if InStr(lowerText, 'name="j_password"') || InStr(lowerText, "name='j_password'")
                return true
        }
        return false
    }

    static GetCookieHeaderForUrl(url) {
        if !this.IsReady()
            return ""
        return this.Session.GetCookieHeaderForUrl(url)
    }

    static HasCookieForUrl(url, name) {
        return this.IsReady() && this.Session.HasCookieForUrl(url, name)
    }

    static Save() {
        if this.IsReady()
            SessionStore.Save(this.Session)
    }

    static Clear(deletePersisted := false) {
        this.Session := 0
        this.State := "empty"
        this.ReadyCallbacks := []
        this.ErrorCallbacks := []
        if deletePersisted
            SessionStore.Clear()
    }

    static Reacquire(onReady := 0, onError := 0) {
        ; 비밀번호는 보관하지 않으므로 현재 로그인 사용자의 저장 프로필과 메모리의 2차 비밀번호로 다시 만든다.
        user := LoginFlow.SessionUser(ConfigManager.CurrentUser)
        this.Clear(true)
        return this.AcquireAsync(user, onReady, onError)
    }

    static ValidateMis() {
        if !this.IsReady()
            return false
        response := this.Request("POST", SessionAuthenticator.BaseMis "/ssoLogin.do",
            XPlatformProtocol.BuildSsoLoginXml(this.Session.EmployeeId),
            Map("Content-Type", "text/xml;charset=UTF-8"))
        XPlatformProtocol.EnsureSuccess(response.Text, true)
        return true
    }

    static IsExpiredError(err) {
        message := err.Message
        if InStr(message, "SESSION_RETRY_FAILED:") = 1
            return false
        return InStr(message, "SESSION_EXPIRED")
            || InStr(message, "SESSION_NOT_READY")
            || InStr(message, "세션이 만료")
            || InStr(message, "세션이 없")
            || InStr(message, "HTTP 오류 401")
            || InStr(message, "HTTP 오류 403")
    }

    ; 포털이 비밀번호 불일치·잠금으로 거부한 응답인지 판별한다(네트워크 오류 등은 제외).
    static IsAuthRejected(message) {
        return InStr(message, "PORTAL_LOCKED:") = 1
            || InStr(message, "포털 1차 사용자 확인에 실패")
            || InStr(message, "포털 1차 비밀번호가 일치하지 않습니다")
            || InStr(message, "포털 1차 비밀번호 확인에 실패")
            || InStr(message, "포털 2차 비밀번호 확인에 실패")
    }

    static _IsBlockedCredential(user) {
        if !SecretStore.Has("authfail")
            return false
        return SecretStore.Get("authfail") == user["id"] "`n" user["webPW"] "`n" user["pw2"]
    }

    static Fail(message) {
        this.Session := 0
        this.State := "error"
        LogDebug("통합 세션 오류: " message)
        if this.IsAuthRejected(message) && SecretStore.Has("lastattempt")
            SecretStore.Set("authfail", SecretStore.Get("lastattempt"))
        BackgroundProcessManager.SendInput("SESSION_SAVED")
        displayMessage := RegExReplace(message, "^(PASSWORD_CHANGE_REQUIRED|PORTAL_LOCKED|AUTH_BLOCKED|PW2_REQUIRED):\s*")
        this.NotifyState("error", displayMessage)
        ; 새 사용자 등록 중에는 등록 화면이 결과를 처리한다.
        if !this.SkipReadyHooks {
            if (InStr(message, "PASSWORD_CHANGE_REQUIRED:") = 1)
                SetTimer(ObjBindMethod(this, "PromptPasswordChange", displayMessage), -100)
            else if (InStr(message, "PW2_REQUIRED:") = 1)
                SetTimer(ObjBindMethod(this, "RequestSecondPassword"), -100)
            else if this.IsAuthRejected(message) || InStr(message, "AUTH_BLOCKED:") = 1
                SetTimer(ObjBindMethod(LoginFlow, "RecoverFromAuthFailure", message), -100)
        }

        callbacks := this.ErrorCallbacks
        this.ReadyCallbacks := []
        this.ErrorCallbacks := []
        for callback in callbacks {
            try callback.Call(message)
            catch
                continue
        }
    }

    ; 재시작 후 2차 비밀번호를 넘겨받지 못했고 새로 로그인해야 하면 2차 비밀번호를 다시 입력받는다.
    static RequestSecondPassword() {
        global wv
        if (ConfigManager.GetCurrentUserID() = "")
            return
        LogDebug("통합 로그인에 2차 비밀번호가 필요해 입력 화면을 표시합니다.")
        try RestoreWindow()
        catch
            try wv.PostWebMessageAsJson('{"type": "requireAuth"}')
    }

    ; 포털이 주기적 비밀번호 변경(1차/2차)을 요구하면 안내 후 브라우저로 통합포털 로그인 페이지를 열고 종료한다.
    ; 비밀번호 변경은 사용자가 포털 화면에서 직접 수행하며, 프로그램은 변경 요청을 대신 보내지 않는다.
    static PromptPasswordChange(detail) {
        static handled := false
        if handled
            return
        handled := true

        LogDebug("비밀번호 변경 요청 감지: 안내 후 통합포털 로그인 페이지를 열고 종료합니다.")
        MsgBox(detail
            . "`n`n확인을 누르면 브라우저에서 통합포털 로그인 페이지를 엽니다."
            . "`n포털에서 비밀번호를 변경한 뒤 프로그램을 다시 실행해 로그인하면"
            . "`n새 통합 비밀번호를 입력받아 저장합니다."
            . "`n`n프로그램은 자동으로 종료됩니다.",
            "비밀번호 변경 안내", "Iconi 0x40000")

        portalUrl := SessionAuthenticator.BasePortal "/user/login.face?destination=%2Fportal%2F"
        try Run(portalUrl)
        catch as err
            LogDebug("통합포털 로그인 페이지 열기 실패: " err.Message)
        OnExitApp()
    }

    ; 상단 상태 표시는 3초 뒤 사라지므로, 비밀번호 불일치·잠금은 확인 창으로 한 번 더 알린다.
    ; 사용자가 원인을 모른 채 재로그인을 반복해 포털 계정이 잠기는 것을 막기 위함이다.
    static PromptAuthFailure(detail) {
        static showing := false
        if showing
            return
        showing := true
        try MsgBox(detail
            . "`n`n통합포털에서 비밀번호를 변경했다면 설정에서 통합 비밀번호를 새 비밀번호로 수정해 주세요."
            . "`n비밀번호를 5회 이상 틀리면 통합포털 로그인이 잠깁니다.",
            "통합 로그인 실패", "Icon! 0x40000")
        showing := false
    }

    static NotifyState(state, message := "") {
        global wv
        if !wv
            return
        payload := Map("type", "sessionStatus", "state", state)
        if (message != "")
            payload["message"] := message
        try wv.PostWebMessageAsJson(JSON.stringify(payload))
    }
}
