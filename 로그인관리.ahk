; ==============================================================================
; 로그인·새 사용자 등록·비밀번호 변경 흐름
; - 2차 비밀번호는 저장하지 않는다. 로그인 때 입력받아 SecretStore(메모리 암호화)에만 둔다.
; - 로그인할 때마다 포털 확인 단계(사용자·1차·2차 확인)만 호출해 계정을 확인한다.
;   최종 로그인은 하지 않으므로 Edge에 로그인된 세션을 끊지 않는다.
; - 저장된 통합(1차) 비밀번호가 틀리면 그 자리에서 새 비밀번호를 받아 확인 후 저장한다.
; - SAP 비밀번호는 SAPRFC.exe로 RFC 로그온만 해 보고 확인한다(창 없음).
; - 비밀번호는 로그·UI로 보내지 않는다.
; ==============================================================================
class LoginFlow {
    static Busy := false
    static PendingNewUser := 0

    static Post(payload) {
        global wv
        try wv.PostWebMessageAsJson(JSON.stringify(payload))
    }

    static SecondPassword() => SecretStore.Get("pw2")

    ; 세션 획득에 쓸 사용자 정보: 저장 프로필 + 메모리의 2차 비밀번호
    static SessionUser(profile) {
        user := profile.Clone()
        user["pw2"] := this.SecondPassword()
        return user
    }

    ; 포털 확인 실패 메시지를 분류한다: user | first | second | locked | change | pw2missing | network
    static ClassifyPortalError(message) {
        if InStr(message, "PASSWORD_CHANGE_REQUIRED:") = 1
            return "change"
        if InStr(message, "PORTAL_LOCKED:") = 1
            return "locked"
        if InStr(message, "PW2_REQUIRED:") = 1
            return "pw2missing"
        if InStr(message, "포털 2차 비밀번호")
            return "second"
        if InStr(message, "포털 1차 사용자 확인")
            return "user"
        if InStr(message, "포털 1차")
            return "first"
        return "network"
    }

    static DisplayMessage(message) {
        return RegExReplace(message, "^(PASSWORD_CHANGE_REQUIRED|PORTAL_LOCKED|AUTH_BLOCKED|PW2_REQUIRED):\s*")
    }

    ; 새 통합 비밀번호를 받는다. 취소하면 "".
    static PromptWebPassword(reason) {
        result := InputBox(reason
            . "`n`n통합포털에서 비밀번호를 바꿨다면 새 통합(1차) 비밀번호를 입력하세요."
            . "`n(포털 비밀번호를 5회 틀리면 로그인이 잠깁니다)",
            "통합 비밀번호 확인", "Password w380 h200")
        return result.Result = "OK" ? result.Value : ""
    }

    ; 통합 비밀번호를 포털에서 확인한다. 1차 비밀번호가 틀리면 새 비밀번호를 받아 다시 확인한다.
    ; 확인된 통합 비밀번호를 반환하고, 그 외 실패는 예외로 던진다.
    static VerifyWithRecovery(uid, webPW, pw2) {
        if (webPW = "") {
            webPW := this.PromptWebPassword("저장된 통합 비밀번호가 없습니다.")
            if (webPW = "")
                throw Error("통합 비밀번호를 입력하지 않았습니다.")
        }
        loop {
            try {
                SessionAuthenticator.VerifyPortalCredentials(Map("사번", uid, "1차비번", webPW, "2차비번", pw2))
                return webPW
            } catch as err {
                if (this.ClassifyPortalError(err.Message) != "first")
                    throw err
                LogDebug("포털 1차 비밀번호 불일치: 새 통합 비밀번호 입력 요청")
                webPW := this.PromptWebPassword(this.DisplayMessage(err.Message))
                if (webPW = "")
                    throw err
            }
        }
    }

    ; ---------------------------------------------------------------------------
    ; 로그인
    ; ---------------------------------------------------------------------------
    static HandleTryLogin(msg) {
        uid := msg.Has("id") ? String(msg["id"]) : ""
        pw2 := msg.Has("pw2") ? String(msg["pw2"]) : ""
        if (uid = "" || pw2 = "") {
            this.Post(Map("type", "loginFail", "message", "2차 비밀번호를 입력해주세요."))
            return
        }
        ; 트레이에서 돌아올 때의 잠금 해제: 이미 로그인한 사용자는 메모리 값과만 비교한다.
        if (ConfigManager.GetCurrentUserID() = uid && SecretStore.Has("pw2")) {
            if (pw2 == this.SecondPassword()) {
                this.Post(Map("type", "loginSuccess", "profile", ConfigManager.UiProfile(ConfigManager.CurrentUser)))
            } else {
                this.Post(Map("type", "loginFail", "message", "2차 비밀번호가 일치하지 않습니다."))
            }
            return
        }
        if this.Busy
            return
        this.Busy := true
        this.Post(Map("type", "loginProgress", "message", "통합포털에서 계정을 확인하는 중..."))
        SetTimer(ObjBindMethod(this, "_VerifyAndLogin", uid, pw2), -10)
    }

    static _VerifyAndLogin(uid, pw2) {
        try {
            profile := ConfigManager.GetUserRoot(uid)["profile"]
            storedWebPW := profile.Has("webPW") ? profile["webPW"] : ""
            webPW := this.VerifyWithRecovery(uid, storedWebPW, pw2)
            if (webPW != storedWebPW) {
                ConfigManager.SetUserSecret(uid, "webPW", webPW)
                LogDebug("변경된 통합 비밀번호 저장. ID: " uid)
            }
            webPW := "", storedWebPW := ""
            SecretStore.Set("pw2", pw2)
            SessionManager.AuthFailure := 0
            this.CompleteLogin(uid)
        } catch as err {
            message := err.Message
            LogDebug("로그인 계정 확인 실패. ID: " uid " | " this.DisplayMessage(message))
            if (this.ClassifyPortalError(message) = "change") {
                this.Post(Map("type", "loginFail", "message", this.DisplayMessage(message), "silent", JSON.true))
                SetTimer(ObjBindMethod(SessionManager, "PromptPasswordChange", this.DisplayMessage(message)), -100)
            } else if (this.ClassifyPortalError(message) = "network") {
                this.Post(Map("type", "loginFail", "message", "통합포털에 연결하지 못해 계정을 확인할 수 없습니다.`n" message))
            } else {
                this.Post(Map("type", "loginFail", "message", this.DisplayMessage(message)))
            }
        } finally {
            this.Busy := false
        }
    }

    ; 계정 확인을 마친 사용자로 앱에 로그인한다. sessionReady면 이미 받은 세션을 그대로 쓴다(새 사용자 등록).
    static CompleteLogin(uid, sessionReady := false) {
        ConfigManager.Set("appSettings.lastUser", uid)
        LogDebug("로그인 프로세스 시작. ID: " uid)

        userRoot := ConfigManager.GetUserRoot(uid)
        profile := userRoot.Has("profile") ? userRoot["profile"] : Map("id", uid, "name", "Unknown")
        ConfigManager.CurrentUser := profile
        if (profile.Has("team") && profile["team"] != "")
            ConfigManager.Set("appSettings.lastUser_" profile["team"], uid)

        LoadConfigData()

        if sessionReady && SessionManager.IsReady(uid) {
            session := SessionManager.Session
            try AutoImportWorkersOnLogin(session)
            try RequestGuntaeData()
            try RunPendingAutoImportWorkers(session)
            try SetTimer(AutoRefreshERPOrder, 3600000)
        } else {
            try SessionManager.AcquireAsync(this.SessionUser(profile), AutoImportWorkersOnLogin)
            catch as e
                LogDebug("백그라운드 세션 시작 오류: " e.Message)
        }

        this.Post(Map("type", "loginSuccess", "profile", ConfigManager.UiProfile(profile)))

        userTeam := profile.Has("team") ? profile["team"] : ""
        shiftContext := WorkLogManager.GetCurrentContext(userTeam)
        this.Post(Map("type", "updateShiftStatus", "data", shiftContext))

        UpdateSapFile(uid)
        StartAutoExitTimer(profile)
    }

    ; 세션 재획득 중 포털이 저장된 1차 비밀번호를 거부하면 새 비밀번호를 받아 저장하고 다시 시도한다.
    static RecoverFromAuthFailure(message) {
        static running := false
        if running
            return
        running := true
        try {
            uid := ConfigManager.GetCurrentUserID()
            kind := this.ClassifyPortalError(message)
            if (uid = "" || kind = "locked") {
                SessionManager.PromptAuthFailure(this.DisplayMessage(message))
                return
            }
            if (kind = "second" || !SecretStore.Has("pw2")) {
                ; 2차 비밀번호는 다시 로그인하며 입력받는다.
                SecretStore.Delete("pw2")
                MsgBox(this.DisplayMessage(message) "`n`n2차 비밀번호를 다시 입력해 주세요.", "통합 로그인", "Icon! 0x40000")
                RestoreWindow()
                return
            }
            webPW := this.VerifyWithRecovery(uid, "", this.SecondPassword()) ; 저장값이 거부되었으므로 새 값을 받는다
            ConfigManager.SetUserSecret(uid, "webPW", webPW)
            webPW := ""
            SessionManager.AuthFailure := 0
            LogDebug("변경된 통합 비밀번호 저장 후 세션 재획득. ID: " uid)
            SessionManager.Reacquire()
        } catch as err {
            SessionManager.PromptAuthFailure(this.DisplayMessage(err.Message))
        } finally {
            running := false
        }
    }

    ; ---------------------------------------------------------------------------
    ; 새 사용자 등록: 계정 확인 → SAP 확인 → 포털에서 사용자 정보 조회 → 사용자 확인 후 등록
    ; ---------------------------------------------------------------------------
    static HandleVerifyNewUser(msg) {
        data := msg.Has("data") && msg["data"] is Map ? msg["data"] : Map()
        id := Trim(String(data.Get("id", "")))
        webPW := String(data.Get("webPW", ""))
        pw2 := String(data.Get("pw2", ""))
        sapPW := String(data.Get("sapPW", ""))
        departments := msg.Has("departments") && msg["departments"] is Array ? msg["departments"] : []

        if !RegExMatch(id, "^\d+$")
            return this._NewUserFail("id", "사번을 숫자로 입력해주세요.")
        if (webPW = "")
            return this._NewUserFail("webPW", "통합 비밀번호를 입력해주세요.")
        if (pw2 = "")
            return this._NewUserFail("pw2", "2차 비밀번호를 입력해주세요.")
        if ConfigManager.Config.Has("users") && ConfigManager.Config["users"].Has(id)
            return this._NewUserFail("id", "이미 등록된 사번입니다.")
        if this.Busy
            return
        this.Busy := true
        this._ClearPendingNewUser()
        SetTimer(ObjBindMethod(this, "_VerifyNewUser", id, webPW, pw2, sapPW, departments), -10)
    }

    static _VerifyNewUser(id, webPW, pw2, sapPW, departments) {
        keepBusy := false
        try {
            this.Post(Map("type", "newUserProgress", "message", "통합포털에서 계정을 확인하는 중..."))
            try {
                SessionAuthenticator.VerifyPortalCredentials(Map("사번", id, "1차비번", webPW, "2차비번", pw2))
            } catch as err {
                kind := this.ClassifyPortalError(err.Message)
                field := kind = "second" ? "pw2" : (kind = "first" ? "webPW" : (kind = "user" ? "id" : ""))
                if (kind = "network")
                    return this._NewUserFail("", "통합포털에 연결하지 못했습니다.`n" err.Message)
                return this._NewUserFail(field, this.DisplayMessage(err.Message))
            }

            sapStatus := "skipped"
            if (sapPW != "") {
                this.Post(Map("type", "newUserProgress", "message", "SAP 비밀번호를 확인하는 중..."))
                try sapStatus := SapRfcService.VerifyPassword(id, sapPW)
                catch as err {
                    LogDebug("SAP 비밀번호 확인 불가: " err.Message)
                    sapStatus := "error"
                }
                if (sapStatus != "ok" && sapStatus != "error")
                    return this._NewUserFail("sapPW", this.SapStatusMessage(sapStatus))
            }

            SecretStore.Set("new:webPW", webPW)
            SecretStore.Set("new:pw2", pw2)
            SecretStore.Set("new:sapPW", sapPW)
            webPW := "", pw2 := "", sapPW := ""
            this.PendingNewUser := {Id: id, Departments: departments, SapStatus: sapStatus}

            this.Post(Map("type", "newUserProgress", "message", "포털에서 사용자 정보를 불러오는 중..."))
            SessionManager.SkipReadyHooks := true
            started := SessionManager.AcquireAsync(Map("id", id, "webPW", SecretStore.Get("new:webPW"), "pw2", SecretStore.Get("new:pw2")),
                ObjBindMethod(this, "_OnNewUserSession"), ObjBindMethod(this, "_OnNewUserSessionError"))
            ; 시작에 실패하면 AcquireAsync가 이미 오류 콜백(_OnNewUserSessionError)을 불렀다.
            keepBusy := started
        } finally {
            if !keepBusy
                this.Busy := false
        }
    }

    static SapStatusMessage(status) {
        switch status {
            case "rejected": return "SAP 비밀번호가 일치하지 않습니다."
            case "locked": return "SAP 계정이 잠겨 있습니다. 담당 부서에 잠금 해제를 요청해 주세요."
            case "expired": return "SAP 비밀번호 변경이 필요합니다. SAP GUI에서 비밀번호를 변경한 뒤 새 비밀번호를 입력해 주세요."
            case "error": return "SAP에 연결하지 못해 비밀번호를 확인하지 못했습니다."
        }
        return ""
    }

    static _OnNewUserSession(session) {
        SetTimer(ObjBindMethod(this, "_LookupNewUserInfo"), -10)
    }

    static _OnNewUserSessionError(message) {
        SessionManager.SkipReadyHooks := false
        if !IsObject(this.PendingNewUser) {
            this.Busy := false
            return
        }
        LogDebug("새 사용자 정보 조회용 세션 실패: " this.DisplayMessage(message))
        this._PostNewUserLookup(Map("id", this.PendingNewUser.Id), "포털 세션을 열지 못해 사용자 정보를 불러오지 못했습니다. 직접 입력해 주세요.")
    }

    static _LookupNewUserInfo() {
        pending := this.PendingNewUser
        if !IsObject(pending) {
            this.Busy := false
            return
        }
        info := Map("id", pending.Id, "name", "", "arbpl", "", "department", "", "team", "")
        notice := ""
        try {
            session := SessionManager.Session
            ep := session.HasOwnProp("EpUser") && session.EpUser is Map ? session.EpUser : 0
            if !IsObject(ep) {
                try ep := SessionAuthenticator.FetchEpUserValues(session)
                catch as err
                    LogDebug("EP 사용자 정보 조회 실패: " err.Message)
            }
            if IsObject(ep) {
                info["name"] := Trim(ep.Get("NAME", ""))
                deptName := Trim(ep.Get("BUSEO_NAME", ""))
                for dept in pending.Departments {
                    if (dept is Map) && deptName != "" && (dept.Get("name", "") = deptName
                        || InStr(deptName, dept.Get("name", "")) || InStr(dept.Get("name", ""), deptName)) {
                        info["arbpl"] := dept.Get("value", "")
                        info["department"] := dept.Get("name", "")
                        break
                    }
                }
                if (info["arbpl"] = "" && deptName != "")
                    info["epDepartment"] := deptName
            }

            ; 근무조(와 분소)는 작업자 명단에서 찾는다. 분소를 모르면 분소별 명단을 차례로 확인한다.
            headless := HeadlessAutomation(true, LogDebug)
            candidates := []
            if (info["arbpl"] != "")
                candidates.Push(Map("value", info["arbpl"], "name", info["department"]))
            for dept in pending.Departments {
                if (dept is Map) && dept.Get("value", "") != info["arbpl"]
                    candidates.Push(dept)
            }
            for dept in candidates {
                found := 0
                for worker in headless.GetWorkerList(dept.Get("value", "")) {
                    if (String(worker["사번"]) = String(pending.Id)) {
                        found := worker
                        break
                    }
                }
                if IsObject(found) {
                    info["arbpl"] := dept.Get("value", "")
                    info["department"] := dept.Get("name", "")
                    if (info["name"] = "")
                        info["name"] := found["이름"]
                    info["team"] := this.NormalizeTeam(found["근무조"])
                    info["rawTeam"] := found["근무조"]
                    break
                }
                if (info["arbpl"] != "" && A_Index = 1 && candidates.Length > 1 && dept.Get("value", "") = info["arbpl"])
                    LogDebug("EP 부서 명단에서 사번을 찾지 못해 다른 분소 명단을 확인합니다.")
            }
        } catch as err {
            LogDebug("새 사용자 정보 조회 오류: " err.Message)
            notice := "사용자 정보를 일부 불러오지 못했습니다. 비어 있는 항목을 직접 선택해 주세요."
        }
        if (notice = "" && (info["name"] = "" || info["arbpl"] = "" || info["team"] = ""))
            notice := "포털에서 찾지 못한 항목이 있습니다. 비어 있는 항목을 직접 선택해 주세요."
        this._PostNewUserLookup(info, notice)
    }

    static NormalizeTeam(value) {
        value := Trim(String(value))
        ; 명단의 근무조 표기는 "A조" 또는 "A" 형태를 모두 받는다.
        if RegExMatch(value, "i)([A-D])\s*조", &m) || RegExMatch(value, "i)^([A-D])$", &m)
            return StrUpper(m[1]) "조"
        if InStr(value, "일근")
            return "일근"
        return ""
    }

    static _PostNewUserLookup(info, notice := "") {
        this.Busy := false
        payload := Map("type", "newUserLookup", "profile", info)
        if (notice != "")
            payload["notice"] := notice
        if IsObject(this.PendingNewUser) && this.PendingNewUser.SapStatus = "error"
            payload["sapWarning"] := "SAP에 연결하지 못해 SAP 비밀번호는 확인하지 못했습니다. 처음 SAP 작업 때 다시 확인합니다."
        this.Post(payload)
    }

    static HandleConfirmNewUser(msg) {
        pending := this.PendingNewUser
        data := msg.Has("data") && msg["data"] is Map ? msg["data"] : Map()
        if !IsObject(pending) || String(data.Get("id", "")) != String(pending.Id) {
            this._NewUserFail("", "등록할 사용자 확인 정보가 없습니다. 처음부터 다시 진행해 주세요.")
            return
        }
        id := pending.Id
        if ConfigManager.Config["users"].Has(id) {
            this._NewUserFail("id", "이미 등록된 사번입니다.")
            return
        }
        name := Trim(String(data.Get("name", "")))
        arbpl := Trim(String(data.Get("arbpl", "")))
        team := Trim(String(data.Get("team", "")))
        if (name = "" || arbpl = "" || team = "") {
            this.Post(Map("type", "newUserConfirmFail", "message", "이름, 분소, 근무조를 모두 선택해주세요."))
            return
        }
        profile := Map(
            "id", id, "name", name, "team", team, "arbpl", arbpl,
            "department", String(data.Get("department", "")), "codeval", String(data.Get("codeval", "")),
            "webPW", SecretStore.Get("new:webPW"), "sapPW", SecretStore.Get("new:sapPW")
        )
        userRoot := Map("profile", profile, "hotkeys", [], "presets", Map())
        if (msg.Has("defaults") && msg["defaults"] is Map) {
            for key in ["hotkeys", "dailyLogDefaults"] {
                if msg["defaults"].Has(key)
                    userRoot[key] := msg["defaults"][key]
            }
        }
        ConfigManager.Config["users"][id] := userRoot
        ConfigManager.Save()
        LogDebug("새 사용자 등록 완료. ID: " id)

        SecretStore.Set("pw2", SecretStore.Get("new:pw2"))
        sessionReady := SessionManager.IsReady(id)
        this._ClearPendingNewUser()
        SessionManager.SkipReadyHooks := false
        this.Post(Map("type", "initLogin", "users", ConfigManager.GetProfiles(), "preSelectUid", id))
        this.CompleteLogin(id, sessionReady)
    }

    static HandleCancelNewUser(*) {
        pending := this.PendingNewUser
        this._ClearPendingNewUser()
        SessionManager.SkipReadyHooks := false
        ; 등록하지 않은 사용자의 세션은 남기지 않는다.
        if IsObject(pending) && IsObject(SessionManager.Session) && SessionManager.Session.EmployeeId = pending.Id
            SessionManager.Clear(true)
        this.Busy := false
    }

    static _ClearPendingNewUser() {
        for name in ["new:webPW", "new:pw2", "new:sapPW"]
            SecretStore.Delete(name)
        this.PendingNewUser := 0
    }

    static _NewUserFail(field, message) {
        this.Busy := false
        this.Post(Map("type", "newUserFail", "field", field, "message", message))
        return false
    }

    ; ---------------------------------------------------------------------------
    ; 설정에서 비밀번호 변경: 확인을 통과해야 저장한다.
    ; ---------------------------------------------------------------------------
    static HandleUpdatePassword(msg) {
        field := msg.Has("field") ? String(msg["field"]) : ""
        value := msg.Has("value") ? String(msg["value"]) : ""
        uid := ConfigManager.GetCurrentUserID()
        if (uid = "" || value = "" || (field != "webPW" && field != "sapPW")) {
            this._PasswordResult(field, false, "변경할 비밀번호를 입력해주세요.")
            return
        }
        if this.Busy
            return
        this.Busy := true
        SetTimer(ObjBindMethod(this, "_UpdatePassword", uid, field, value), -10)
    }

    static _UpdatePassword(uid, field, value) {
        try {
            if (field = "webPW") {
                pw2 := this.SecondPassword()
                if (pw2 = "")
                    return this._PasswordResult(field, false, "다시 로그인한 뒤 변경해 주세요.")
                try SessionAuthenticator.VerifyPortalCredentials(Map("사번", uid, "1차비번", value, "2차비번", pw2))
                catch as err
                    return this._PasswordResult(field, false, this.DisplayMessage(err.Message))
                ConfigManager.SetUserSecret(uid, "webPW", value)
                SessionManager.AuthFailure := 0
                if !SessionManager.IsReady(uid)
                    SessionManager.Reacquire()
                return this._PasswordResult(field, true, "통합 비밀번호를 확인하고 저장했습니다.")
            }
            status := "error"
            try status := SapRfcService.VerifyPassword(uid, value)
            catch as err
                LogDebug("SAP 비밀번호 확인 불가: " err.Message)
            if (status = "ok" || status = "error") {
                ConfigManager.SetUserSecret(uid, "sapPW", value)
                return this._PasswordResult(field, true, status = "ok"
                    ? "SAP 비밀번호를 확인하고 저장했습니다."
                    : "SAP에 연결하지 못해 확인 없이 저장했습니다. 처음 SAP 작업 때 다시 확인합니다.")
            }
            return this._PasswordResult(field, false, this.SapStatusMessage(status))
        } finally {
            value := ""
            this.Busy := false
        }
    }

    static _PasswordResult(field, ok, message) {
        this.Post(Map("type", "passwordUpdateResult", "field", field, "ok", ok ? JSON.true : JSON.false, "message", message))
        if ok
            this.Post(Map("type", "loadConfig", "data", ConfigManager.ForUi()))
        return ok
    }

    ; ---------------------------------------------------------------------------
    ; SAP 작업 전 비밀번호 확인: 틀렸거나 바뀌었으면 새 비밀번호를 받아 확인 후 저장한다.
    ; 확인된(또는 확인할 수 없어 기존) 비밀번호를 반환하고, 사용자가 취소하면 ""를 반환한다.
    ; ---------------------------------------------------------------------------
    static EnsureSapPassword(uid, sapPW) {
        status := "missing"
        if (sapPW != "") {
            status := "error"
            try status := SapRfcService.VerifyPassword(uid, sapPW)
            catch as err
                LogDebug("SAP 비밀번호 사전 확인 불가(그대로 진행): " err.Message)
        }
        loop {
            if (status = "ok" || status = "error") {
                if (A_Index > 1) {
                    ConfigManager.SetUserSecret(uid, "sapPW", sapPW)
                    LogDebug("변경된 SAP 비밀번호 저장. ID: " uid)
                }
                return sapPW
            }
            if (status = "locked") {
                MsgBox(this.SapStatusMessage(status), "SAP 로그인", "Iconx 0x40000")
                return ""
            }
            LogDebug("SAP 비밀번호 확인 실패: " status)
            reason := status = "missing" ? "SAP 비밀번호가 등록되어 있지 않습니다." : this.SapStatusMessage(status)
            input := InputBox(reason "`n`n새 SAP 비밀번호를 입력하세요.`n(SAP 비밀번호를 여러 번 틀리면 계정이 잠깁니다)",
                "SAP 비밀번호 확인", "Password w380 h190")
            if (input.Result != "OK" || input.Value = "")
                return ""
            sapPW := input.Value
            status := "error"
            try status := SapRfcService.VerifyPassword(uid, sapPW)
            catch as err
                LogDebug("SAP 비밀번호 확인 불가: " err.Message)
        }
    }
}
