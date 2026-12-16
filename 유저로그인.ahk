; ==============================================================================
; 웹 자동 로그인 관리 클래스
; ==============================================================================
class WebAutoLogin {
    static PortalURL := "https://btcep.humetro.busan.kr/portal"
    static ERP_PortalURL := "https://niw.humetro.busan.kr/erpep.jsp"
    static Worklog_List :=
        "http://ep.humetro.busan.kr/irj/portal?NavigationTarget=ROLES%3A%2F%2Fportal_content%2Fhumetro%2Frole%2Fmaintenance%2Frole.09%2Fworkset.07%2Fworkset.01%2Fworkset.03&sapDocumentRenderingMode=EmulateIE8"
    ;static Worklog_List_Direct :="http://ep.humetro.busan.kr/irj/servlet/prt/portal/prtroot/pcd!3aportal_content!2fhumetro!2frole!2fmaintenance!2frole.09!2fworkset.07!2fworkset.01!2fworkset.03!2fiview.02?sapDocumentRenderingMode=EmulateIE8" ;헤더미포함

    ; ==============================================================================
    ; [메서드] EnsureReady
    ; 설명: 작업 유형에 따른 브라우저 상태를 준비합니다.
    ;       업무일지는 전달받은 근무 기준일을 생성/조회/팝업 탐색에 공통 사용합니다.
    ; ==============================================================================
    static EnsureReady(taskType, targetDate := "") {
        user := ConfigManager.CurrentUser
        if (!user.Has("id")) {
            LogDebug("[오류] 로그인된 사용자가 없음 (EnsureReady)")
            MsgBox("로그인된 사용자가 없습니다. 먼저 로컬 로그인을 수행해주세요.", "오류", "Iconx")
            return false
        }

        isWorkLogTask := (taskType == "WorkLog_Create" || taskType == "WorkLog_View")
        if isWorkLogTask {
            ; 직접 호출 경로(단축키/차량일지)는 날짜를 전달하지 않으므로 같은 교대
            ; 컨텍스트 규칙으로 여기서 보완하고, 이후에는 yyyyMMdd 값을 그대로 전달합니다.
            targetDate := this._ResolveWorkLogTargetDate(user, targetDate)
            LogDebug("[일지준비] EnsureReady 시작 | taskType=" taskType " | targetDate=" targetDate)
        }

        ; 1. 정상 조건: 쿠키 데이터가 존재하고 webPW가 있는 경우 (Headless/CDP 주입 방식)
        if (user.Has("webPW") && user["webPW"] != "" && SessionManager.IsReady(user["id"])) {
            if (taskType == "WorkLog_Create" || taskType == "WorkLog_View")
                LogDebug("[일지준비] 통합 세션/CDP 경로 선택 | taskType=" taskType)
            if (taskType == "SessionCheck") {
                ; '선로출입관리', '승인정보불러오기' 등 XPLATFORM 구동용 세션 연동
                return this.LaunchXPlatformSession(user)
            }
            else if (taskType == "WorkLog_Create") {
                try {
                    return this.LaunchLogSession(user, "reg", targetDate)
                } catch as e {
                    LogDebug("[오류] 업무일지 생성 화면 이동 중 오류: " e.Message)
                    MsgBox("업무일지 생성 화면 이동 중 오류: " e.Message, "오류", "Iconx")
                    return false
                }
            }
            else if (taskType == "WorkLog_View") {
                existingLog := this._FindBrowserByElement(targetDate)

                if existingLog {
                    LogDebug("[일지준비] 통합 세션 경로에서 이미 열린 조회 팝업 발견 | hwnd=" existingLog.BrowserId)
                    ; 일지가 이미 존재 → 리스트 페이지를 먼저 준비(최대화/active)
                    if !this._ActivateListWindow() {
                        LogDebug("[일지준비] 기존 팝업은 있으나 목록 창 없음 | 목록 창 준비 시작")
                        ; 리스트 창이 없으면(Case 3) 리스트만 생성
                        try this.LaunchLogSession(user, "mod", targetDate, true)
                    }
                    ; 기존 일지 페이지 active
                    Sleep 200
                    WinActivate("ahk_id " existingLog.BrowserId)
                    return existingLog
                }

                ; 일지가 없으면 생성 (Case 1, 2, 5)
                try {
                    return this.LaunchLogSession(user, "mod", targetDate)
                } catch as e {
                    LogDebug("[오류] 업무일지 조회 화면 이동 중 오류: " e.Message)
                    MsgBox("업무일지 조회 화면 이동 중 오류: " e.Message, "오류", "Iconx")
                    return false
                }
            }
            return true
        } else {
            if (taskType == "WorkLog_Create" || taskType == "WorkLog_View")
                LogDebug("[일지준비] 레거시 UIA 경로 선택 | taskType=" taskType)
            ; 2. 폴백 (Fallback): webpw가 없는 경우 단순 레거시 런칭 방식으로 직접 제어
            if (taskType == "SessionCheck") {
                Run(
                    "https://mis.humetro.busan.kr/FS/xui/install/x_installChromeSSO.jsp?gv_selSystGubn=LA&gv_userBrowser=Edg"
                )
                if WinWait("개별업무통합관리", , 15) {
                    while !WinExist("개별업무통합관리 - 선로출입현황 조회") {
                        if (PixelGetColor(450, 470) == 0x0063B5) {
                            targetId := WinExist("A")
                            WinClose("ahk_id " targetId)

                            ; login_start
                            Run("msedge.exe https://btcep.humetro.busan.kr/user/login.face?destination=%2Fportal%2F")
                            if WinWaitActive(":: 부산교통공사", , 30) {
                                Sleep 500
                                LogDebug("[알림] 로그인이 필요합니다 (MsgBox 표시)")
                                MsgBox("로그인이 필요합니다", "알림", "icon! T5")
                            }
                            if !WinWait(":: 부산교통공사 :: ", , 15) {
                                LogDebug("[오류] 로그인 15초 타임아웃")
                                MsgBox("로그인 15초 타임아웃", "오류", "Iconx")
                                return false
                            }
                            Run(
                                "https://mis.humetro.busan.kr/FS/xui/install/x_installChromeSSO.jsp?gv_selSystGubn=LA&gv_userBrowser=Edg"
                            )
                            break
                        }
                        Sleep 500
                    }
                }

                if !WinWait("개별업무통합관리 - 선로출입현황 조회", , 30) {
                    LogDebug("[오류] 선로출입현황 조회 창 대기 타임아웃")
                    MsgBox("선로출입현황 조회 창 대기 타임아웃", "오류", "Iconx")
                    return false
                }
                return true
            }
            else if (taskType == "WorkLog_Create") {
                prepareTick := A_TickCount
                cUIA := this._PrepareSessionOnly(user)
                if !cUIA {
                    LogDebug("[일지준비] 생성용 브라우저 준비 실패 | elapsed=" (A_TickCount - prepareTick) "ms")
                    return false
                }

                if !this._GoToWorklogList(cUIA) {
                    LogDebug("[일지준비] 생성용 업무일지 목록 이동 실패 | elapsed=" (A_TickCount - prepareTick) "ms")
                    return false
                }

                try {
                    cUIA.WaitElement({ LocalizedType: "링크", Name: "생성" }, 5000).Invoke()
                    LogDebug("[일지준비] 생성 버튼 호출 완료 | elapsed=" (A_TickCount - prepareTick) "ms")
                } catch as e {
                    LogDebug("[오류] 생성 버튼 대기/호출 실패 | elapsed=" (A_TickCount - prepareTick) "ms | " e.Message)
                    MsgBox("생성 버튼 대기 타임아웃.`n매크로 동작을 중지합니다.", "오류", "Iconx")
                    return false
                }

                popupTick := A_TickCount
                LogDebug("[일지팝업] 생성 팝업 UIA 탐색 시작 | timeout=5000ms")
                loop 20 {
                    if cBrowser := this._FindBrowserByElement(targetDate) {
                        LogDebug("[일지팝업] 생성 팝업 UIA 탐색 성공 | elapsed=" (A_TickCount - popupTick) "ms | hwnd=" cBrowser.BrowserId)
                        return cBrowser
                    }
                    Sleep 250
                }
                LogDebug("[오류] 팝업창(업무일지 생성)을 감지하지 못함 | elapsed=" (A_TickCount - popupTick) "ms")
                this._LogWorkLogBrowserSnapshot(targetDate, "레거시 생성 팝업 타임아웃")
                MsgBox("팝업창(업무일지 생성)을 감지하지 못했습니다.", "오류", "Iconx")
                return false
            }
            else if (taskType == "WorkLog_View") {
                ; 조회 시 기존 팝업창이 열려있는지 1회 확인
                if cUIA := this._FindBrowserByElement(targetDate) {
                    LogDebug("[일지준비] 이미 열린 조회 팝업 발견 | hwnd=" cUIA.BrowserId)
                    return cUIA
                }

                LogDebug("[일지준비] 열린 조회 팝업 없음 | 목록에서 조회 진행")
                cUIA := this._PrepareSessionOnly(user)
                if !cUIA {
                    LogDebug("[일지준비] 조회용 브라우저 준비 실패")
                    return false
                }
                return this._NavToWorkLogView(cUIA, user, targetDate)
            }
            return true
        }
    }

    ; ==============================================================================
    ; [메서드] LaunchLogSession
    ; 설명: 사용자 Edge(조회도우미 확장)에서 지정 기준일의 일지 작성/조회 창을 엽니다.
    ;       확장이 새 탭에 chrome.debugger를 잠시 붙여 부서 조회 응답을 사용자 분소로
    ;       대체하고 상세 팝업(fn_detail_open)을 연 뒤 바로 분리합니다.
    ;       별도 프로필 브라우저를 띄우지 않으므로 사용자의 Edge 로그인 세션이 유지됩니다.
    ; ==============================================================================
    static LaunchLogSession(user, mode := "mod", targetDate := "", skipPopup := false, returnTab := false) {
        launchTick := A_TickCount
        targetDate := this._ResolveWorkLogTargetDate(user, targetDate)
        LogDebug("[일지준비] LaunchLogSession 시작 | mode=" mode " | targetDate=" targetDate " | skipPopup=" skipPopup)
        if (mode != "mod" && mode != "reg")
            return false

        arbpl := user.Has("arbpl") ? Trim(String(user["arbpl"])) : ""
        if (arbpl = "") {
            ; 작업장 코드는 분소마다 다르므로 기본값을 두지 않고 직접 입력받는다.
            arbplInput := InputBox("작업장 코드를 불러오지 못했습니다.`n소속 작업장 코드를 직접 입력해 주세요.", "작업장코드 입력", "w260 h150")
            if (arbplInput.Result = "Cancel" || Trim(arbplInput.Value) = "")
                return false
            arbpl := Trim(arbplInput.Value)
            user["arbpl"] := arbpl
        }

        iljino := ""
        if (!skipPopup && mode == "mod") {
            headless := HeadlessAutomation(true, LogDebug)
            ; 조회와 팝업 검증에서 같은 근무 기준일을 사용하도록 날짜를 명시합니다.
            iljino := headless.GetTodayWorkLogNumber(user["id"], arbpl, targetDate)
            LogDebug("[일지준비] 오늘자 일지번호 조회 완료 | found=" (iljino != "") " | elapsed=" (A_TickCount - launchTick) "ms")
            if (iljino == "") {
                LogDebug("[오류] 오늘자 일지번호 찾기 실패 (작업장코드: " arbpl ")")
                MsgBox("오늘자 일지번호 찾기에 실패했습니다`n재시작 후 다시 시도해 보기 바랍니다`n(작업장코드: " arbpl ")")
                return false
            }
        }

        ; 앱 세션을 Edge에도 맞춘다(Edge 포털 세션이 끊겨 있으면 포털·SSO 쿠키까지 함께).
        this._SyncEdgeWorkLogSession()

        ; 업무일지 목록의 부서 조회(BOOKSCH) 응답을 사용자 분소 정보로 대체한다.
        sabun := user.Has("id") ? user["id"] : ""
        dept := user.Has("department") ? Trim(String(user["department"])) : ""
        fakeResp := ":" sabun "::5010:전기사업소:" arbpl ":" dept "::::::::::::::::::::::::::::::::"
        params := Map(
            "listUrl", this.Worklog_List,
            "mode", mode,
            "iljino", iljino,
            "fakeBody", WebAutoLogin._Base64Encode(fakeResp),
            "skipPopup", skipPopup ? JSON.true : JSON.false
        )

        try {
            result := EdgeBridge.OpenWorkLog(params)
            state := result is Map ? String(result.Get("state", "")) : ""
            ; 목록 대신 통합로그인 화면으로 넘어간 경우(Edge의 EP·포털 세션 만료):
            ; 1) 앱 세션을 확인(만료 시 자동 재획득)해 Edge에 다시 맞추고 같은 탭에서 재시도,
            ; 2) 그래도 안 되면 통합 세션을 새로 받아 한 번 더 재시도한다.
            for forceReacquire in [false, true] {
                if (state != "login_required")
                    break
                LogDebug("[일지준비] Edge 업무일지 목록이 로그인 화면으로 이동 | 세션 재동기화 후 재시도"
                    . " | reacquire=" forceReacquire " | elapsed=" (A_TickCount - launchTick) "ms")
                if !this._RepairEdgeWorkLogSession(forceReacquire)
                    continue
                params["tabId"] := result.Get("tabId", 0)
                result := EdgeBridge.OpenWorkLog(params)
                state := result is Map ? String(result.Get("state", "")) : ""
            }
        } catch as e {
            LogDebug("[오류] Edge 확장 업무일지 열기 실패 | elapsed=" (A_TickCount - launchTick) "ms | " e.Message)
            MsgBox("Edge에서 업무일지를 열지 못했습니다.`n" e.Message
                . "`n`n문서조회 도우미 확장 프로그램이 설치되어 있는지 확인해 주세요.", "오류", "Iconx")
            return false
        }
        if (state = "login_required") {
            LogDebug("[오류] 세션 재동기화 후에도 업무일지 목록이 로그인 화면으로 이동 | elapsed=" (A_TickCount - launchTick) "ms")
            MsgBox("업무일지 목록을 여는 중 통합로그인 화면으로 이동했습니다.`n"
                . "로그인 세션을 다시 맞추지 못했습니다. Edge에서 통합포털에 로그인한 뒤 다시 시도해 주세요.", "오류", "Iconx")
            return false
        }
        fulfilled := result is Map && result.Get("fulfilled", 0) ? true : false
        LogDebug("[일지준비] 확장 업무일지 열기 응답 | state=" state " | fulfilled=" fulfilled " | elapsed=" (A_TickCount - launchTick) "ms")

        if (skipPopup) {
            if WinWait("업무일지관리 - 부산교통공사", , 5)
                this._ActivateListWindow()
            LogDebug("[일지준비] 목록 창 준비 완료(skipPopup) | elapsed=" (A_TickCount - launchTick) "ms")
            return true
        }

        if (state != "popup_invoked") {
            trace := result is Map ? result.Get("trace", "") : ""
            detail := trace is Map ? trace.Get("detail", "") : ""
            jsError := trace is Map ? trace.Get("error", "") : ""
            LogDebug("[오류] 업무일지 팝업 호출 실패 | state=" state " | detail=" detail " | error=" jsError)
            MsgBox("업무일지 상세창을 열지 못했습니다.`n(상태: " (state = "" ? "알 수 없음" : state) ")", "오류", "Iconx")
            return false
        }

        ; DOM 입력 경로: 확장이 openerTabId로 특정한 팝업 탭 번호를 그대로 돌려준다.
        if returnTab {
            popupTabId := result is Map ? result.Get("popupTabId", 0) + 0 : 0
            if !popupTabId
                popupTabId := EdgeBridge.FindWorkLog(this._FormatWorkLogDate(targetDate))
            LogDebug("[일지팝업] 팝업 탭 확인 | mode=" mode " | tab=" popupTabId " | total=" (A_TickCount - launchTick) "ms")
            if !popupTabId
                MsgBox("업무일지 상세창을 찾지 못했습니다.", "오류", "Iconx")
            return popupTabId
        }

        ; 업무일지 팝업의 UIA 객체를 최대 5초간 탐색
        popupTick := A_TickCount
        loop 50 {
            Sleep 100
            if cUIA := this._FindBrowserByElement(targetDate) {
                LogDebug("[일지팝업] 팝업 UIA 연결 성공 | mode=" mode " | elapsed=" (A_TickCount - popupTick) "ms | total=" (A_TickCount - launchTick) "ms | hwnd=" cUIA.BrowserId)
                return cUIA
            }
        }
        this._LogWorkLogBrowserSnapshot(targetDate, "확장 팝업 타임아웃")
        LogDebug("[오류] 일지 상세창(팝업) 호출 시간 초과 - cUIA 연결 실패 | timeout=5000ms | total=" (A_TickCount - launchTick) "ms")
        MsgBox("일지 상세창(팝업) 호출 시간 초과`ncUIA 연결 실패", "알림", "Iconx")
        return false
    }

    ; ==============================================================================
    ; [내부] _SyncEdgeWorkLogSession / _RepairEdgeWorkLogSession
    ; 설명: 업무일지 목록(EP)을 Edge에서 열기 전에 앱의 통합 세션을 Edge 쿠키에 맞춥니다.
    ;       EP 로그온 티켓(MYSAPSSO2)이 만료되면 EP는 통합로그인(btcep)으로 보내 자동 재인증하는데,
    ;       Edge의 포털 세션이 끊겨 있으면(공람도우미 로그아웃·만료·앱 직접 로그인 등) 그 화면에서 멈춥니다.
    ;       예전 CDP 방식은 새 프로필에 앱 세션 전체를 넣었으므로 이 문제가 없었습니다.
    ;       full=false: Edge 포털 세션이 살아 있으면 EP 쿠키만, 끊겨 있으면 전체를 반영합니다.
    ;       (살아 있는 Edge 포털 세션을 앱 세션으로 덮어쓰지 않기 위함)
    ; ==============================================================================
    static _SyncEdgeWorkLogSession(full := false) {
        static epFilter := "i)^(ep\.)?humetro\.busan\.kr$"
        static allFilter := "i)(^|\.)humetro\.busan\.kr$"
        try {
            if !full {
                edgePortal := true
                try edgePortal := EdgeBridge.Status()["portal"]
                catch as statusErr
                    LogDebug("[일지준비] Edge 포털 세션 확인 실패(EP 쿠키만 반영): " statusErr.Message)
                full := !edgePortal
            }
            count := EdgeBridge.ImportCookies(SessionManager.Session, full ? allFilter : epFilter)
            LogDebug("[일지준비] Edge 세션 쿠키 동기화 | scope=" (full ? "전체" : "EP") " | count=" count)
            return true
        } catch as syncErr {
            LogDebug("[일지준비] Edge 세션 쿠키 동기화 실패(계속 진행): " syncErr.Message)
            return false
        }
    }

    ; 로그인 화면으로 넘어간 뒤의 복구: 앱 세션을 확인(또는 새로 받아) Edge에 전체 반영한다. 성공 시 true.
    static _RepairEdgeWorkLogSession(forceReacquire) {
        progressLabel := WorkLogProgress.gui ? WorkLogProgress.label : ""
        if (progressLabel != "")
            WorkLogProgress.Show("업무일지 로그인 세션 다시 맞추는 중")
        try {
            if forceReacquire {
                if !SessionManager._ReacquireAndWait(&acquireError) {
                    LogDebug("[일지준비] 통합 세션 재획득 실패: " acquireError)
                    return false
                }
            } else {
                ; 만료 응답이면 SessionManager.Request가 통합 세션을 재획득한 뒤 다시 요청한다.
                SessionManager.Request("GET", SessionAuthenticator.BasePortal "/portal/")
                SessionManager.Request("GET", "http://ep.humetro.busan.kr/irj/portal")
            }
            return this._SyncEdgeWorkLogSession(true)
        } catch as repairErr {
            LogDebug("[일지준비] 업무일지 세션 복구 실패 | reacquire=" forceReacquire " | " repairErr.Message)
            return false
        } finally {
            if (progressLabel != "" && WorkLogProgress.gui)
                WorkLogProgress.Show(progressLabel)
        }
    }

    ; ==============================================================================
    ; [메서드] LaunchXPlatformSession
    ; 설명: XPLATFORM 로컬 런처 (7936 포트)와 통신하여 쿠키를 주입하고 XPLATFORM을 구동합니다.
    ; ==============================================================================
    static LaunchXPlatformSession(user) {
        http := ComObject("WinHttp.WinHttpRequest.5.1")
        http.Option[3] := 0  ; EnableCookieExchange = False
        http.Option[4] := 13056 ; IgnoreCertErrors

        try {
            launcherUrl := "https://127.0.0.1:7936/launcher/xplatform/" A_TickCount

            ; 1. Create
            http.Open("POST", launcherUrl, false)
            http.SetRequestHeader("Content-Type", "text/plain;charset=UTF-8")
            http.Send('{"platform":"xplatform","action":"create"}')

            createResp := JSON.parse(http.ResponseText)
            if (createResp.Has("result") && createResp["result"] != "success")
                throw Error("런처 세션 생성 실패")

            launchId := createResp["id"]

            ; 2. setproperty
            setPropVal := Map(
                "key", "eGovXplatform",
                "xadl", "https://mis.humetro.busan.kr:443/FS/xui/XUI.xadl",
                "componentpath", "%USERAPPLOCAL%\XPLATFORM\921\component\",
                "cachedir", "%CACHE%",
                "splashimage", "https://mis.humetro.busan.kr:443/FS/xui//install/img/loading_img.gif",
                "loadingimage", "https://mis.humetro.busan.kr:443/FS/xui//install/img/loading_img.gif",
                "commthreadwaittime", 1,
                "version", "9.2.1",
                "commthreadcount", 3,
                "errorfile", "xplatform.xml",
                "globalvalue", "gv_selSystGubn=LA,gv_userBrowser=Edg,,gv_ssoUserId=" user["id"] ",gv_svcUrl=https://mis.humetro.busan.kr:443/FS/",
                "onlyone", false,
                "showiniterror", false,
                "usewininet", true,
                "enginesetupkey", "{AA890DB4-7357-4237-82BB-D0B931AAB420}",
                "splashmessage", "new lanucher test..."
            )
            setPropPayload := JSON.stringify(Map("platform", "xplatform", "action", "setproperty", "id", launchId,
                "value", setPropVal))

            http.Open("POST", launcherUrl, false)
            http.Send(setPropPayload)

            ; 3. addWebInfo (ep 도메인 쿠키)
            epCookieStr := SessionManager.GetCookieHeaderForUrl(
                "http://ep.humetro.busan.kr/irj/portal")
            if (epCookieStr == "") {
                LogDebug("[오류] XPLATFORM ep 쿠키 정보 없음")
                MsgBox("XPLATFORM 구동에 필요한 ep 쿠키 정보를 찾을 수 없습니다.", "에러", "Iconx")
                return false
            }

            addWebInfoPayload := JSON.stringify(Map(
                "platform", "xplatform",
                "action", "method",
                "id", launchId,
                "value", Map("addWebInfo", Map("param", [epCookieStr]))
            ))

            http.Open("POST", launcherUrl, false)
            http.Send(addWebInfoPayload)

            ; 4. launch
            launchPayload := JSON.stringify(Map(
                "platform", "xplatform",
                "action", "method",
                "id", launchId,
                "value", Map("launch", "ok")
            ))

            http.Open("POST", launcherUrl, false)
            http.Send(launchPayload)

            return true

        } catch as err {
            LogDebug("[오류] XPLATFORM 실행 중 오류: " err.Message)
            MsgBox("XPLATFORM 실행 중 오류 발생 (런처 데몬이 종료되었거나 포트가 다릅니다): " err.Message, "오류", "Iconx")
            return false
        }
    }

    ; ==============================================================================
    ; [내부] _ResolveWorkLogTargetDate / _FormatWorkLogDate
    ; 설명: 업무일지 전 과정에서 사용할 근무 기준일을 yyyyMMdd로 정규화합니다.
    ;       호출자가 날짜를 생략하면 현재 사용자의 교대 컨텍스트로 계산합니다.
    ; ==============================================================================
    ; ==============================================================================
    ; [메서드] CanUseWorkLogDom / OpenWorkLogTab
    ; 설명: 업무일지를 사용자 Edge 창 안에서 직접 입력(DOM)할 수 있는지 확인하고,
    ;       기준일의 업무일지 창을 준비해 확장이 쓰는 탭 번호를 돌려줍니다(실패 시 0).
    ;       조회는 이미 열린 같은 기준일 창이 있으면 그 창을 씁니다.
    ; ==============================================================================
    static CanUseWorkLogDom() {
        user := ConfigManager.CurrentUser
        if !user.Has("id") || !SessionManager.IsReady(user["id"])
            return false
        try {
            ; Edge가 꺼져 있으면 창 없이 깨워 확장 연결을 확인한다.
            EdgeBridge.EnsureRunning()
            return EdgeBridge.IsSessionSharingReady()
        } catch
            return false
    }

    ; 기준일의 업무일지가 이미 등록되어 있으면 일지번호를, 없거나 확인하지 못하면 ""를 돌려준다.
    static FindExistingWorkLog(targetDate := "") {
        user := ConfigManager.CurrentUser
        arbpl := user.Has("arbpl") ? Trim(String(user["arbpl"])) : ""
        if (arbpl = "" || !user.Has("id"))
            return ""
        try {
            headless := HeadlessAutomation(true, LogDebug)
            return headless.GetTodayWorkLogNumber(user["id"], arbpl, this._ResolveWorkLogTargetDate(user, targetDate))
        } catch as err {
            LogDebug("[일지준비] 기존 일지 확인 실패(계속 진행): " err.Message)
            return ""
        }
    }

    static OpenWorkLogTab(taskType, targetDate := "") {
        user := ConfigManager.CurrentUser
        targetDate := this._ResolveWorkLogTargetDate(user, targetDate)
        if (taskType == "WorkLog_View") {
            existing := 0
            try existing := EdgeBridge.FindWorkLog(this._FormatWorkLogDate(targetDate))
            if existing {
                LogDebug("[일지준비] 이미 열린 업무일지 창 사용 | tab=" existing)
                return existing
            }
            return this.LaunchLogSession(user, "mod", targetDate, false, true)
        }
        return this.LaunchLogSession(user, "reg", targetDate, false, true)
    }

    static _ResolveWorkLogTargetDate(user, targetDate := "") {
        normalizedDate := StrReplace(Trim(targetDate), "-", "")
        if RegExMatch(normalizedDate, "^\d{8}$")
            return normalizedDate

        if (targetDate != "")
            LogDebug("[일지준비] 잘못된 targetDate를 교대 컨텍스트 날짜로 대체 | value=" targetDate)

        userTeam := user.Has("team") ? user["team"] : ""
        context := WorkLogManager.GetCurrentContext(userTeam)
        return context["date"]
    }

    static _FormatWorkLogDate(targetDate) {
        normalizedDate := StrReplace(Trim(targetDate), "-", "")
        if !RegExMatch(normalizedDate, "^\d{8}$")
            throw Error("올바르지 않은 업무일지 기준일: " targetDate)

        return SubStr(normalizedDate, 1, 4) "-" SubStr(normalizedDate, 5, 2) "-" SubStr(normalizedDate, 7, 2)
    }

    ; ==============================================================================
    ; [내부] _FindBrowserByElement
    ; 설명: CDP/레거시 경로에서 열린 브라우저 창을 공통 탐색하고, 전달받은
    ;       근무 기준일의 업무일지 상세 팝업을 UIA 객체로 반환합니다.
    ; ==============================================================================
    static _FindBrowserByElement(targetDate) {
        expectedDate := this._FormatWorkLogDate(targetDate)
        targetBrowsers := ["msedge.exe", "chrome.exe", "whale.exe"]
        for exe in targetBrowsers {
            if !ProcessExist(exe)
                continue
            try hwndList := WinGetList("ahk_exe " exe)
            catch
                continue

            for hwnd in hwndList {
                if !InStr(WinGetTitle("ahk_id " hwnd), "부산교통공사 - ")
                    continue
                try {
                    cUIA := UIA_Browser("ahk_id " hwnd)
                    if cUIA.FindElement({ AutomationId: "I_GIJUND", Value: expectedDate }) {
                        WinRestore("ahk_id " hwnd)
                        WinActivate("ahk_id " hwnd)
                        return cUIA
                    }
                }
            }
        }
        return false
    }

    ; 업무일지 팝업 탐색 실패 시 실제 탐색에 사용한 기준일과 브라우저/UIA
    ; 상태를 함께 기록하여 팝업 미생성과 날짜 불일치를 구분합니다.
    static _LogWorkLogBrowserSnapshot(targetDate, reason := "") {
        expectedDate := this._FormatWorkLogDate(targetDate)
        targetBrowsers := ["msedge.exe", "chrome.exe", "whale.exe"]
        browserCount := 0
        LogDebug("[일지팝업진단] 스냅샷 시작 | reason=" reason " | targetDate=" targetDate " | expectedDate=" expectedDate)

        for exe in targetBrowsers {
            if !ProcessExist(exe) {
                LogDebug("[일지팝업진단] 프로세스 없음 | exe=" exe)
                continue
            }

            try hwndList := WinGetList("ahk_exe " exe)
            catch as e {
                LogDebug("[일지팝업진단] 창 목록 조회 실패 | exe=" exe " | " e.Message)
                continue
            }

            for hwnd in hwndList {
                browserCount += 1
                title := ""
                try title := WinGetTitle("ahk_id " hwnd)
                titleMatched := InStr(title, "부산교통공사 - ") ? true : false
                LogDebug("[일지팝업진단] 브라우저 창 | exe=" exe " | hwnd=" hwnd " | titleMatched=" titleMatched " | title=" title)

                if !titleMatched
                    continue

                try {
                    cUIA := UIA_Browser("ahk_id " hwnd)
                    dateElement := cUIA.FindElement({ AutomationId: "I_GIJUND" })
                    if !dateElement {
                        LogDebug("[일지팝업진단] UIA 연결 성공, I_GIJUND 없음 | hwnd=" hwnd)
                        continue
                    }

                    actualDate := "<읽기 실패>"
                    try actualDate := dateElement.Value
                    catch as e
                        LogDebug("[일지팝업진단] I_GIJUND 값 읽기 실패 | hwnd=" hwnd " | " e.Message)
                    LogDebug("[일지팝업진단] UIA 날짜 확인 | hwnd=" hwnd " | actualDate=" actualDate " | expectedDate=" expectedDate " | matched=" (actualDate == expectedDate))
                } catch as e {
                    LogDebug("[일지팝업진단] UIA 연결/탐색 실패 | hwnd=" hwnd " | " e.Message)
                }
            }
        }

        LogDebug("[일지팝업진단] 스냅샷 종료 | browserWindowCount=" browserCount)
    }

    ; ==============================================================================
    ; [내부] _ActivateListWindow
    ; 설명: "업무일지관리" 타이틀 윈도우를 찾아 최대화 및 활성화
    ; ==============================================================================
    static _ActivateListWindow() {
        targetBrowsers := ["msedge.exe", "chrome.exe", "whale.exe"]
        for exe in targetBrowsers {
            if !ProcessExist(exe)
                continue
            try hwndList := WinGetList("ahk_exe " exe)
            catch
                continue
            for hwnd in hwndList {
                if InStr(WinGetTitle("ahk_id " hwnd), "업무일지관리 - 부산교통공사") {
                    WinMaximize("ahk_id " hwnd)
                    WinActivate("ahk_id " hwnd)
                    return true
                }
            }
        }
        return false
    }

    ; [내부] _PrepareSessionOnly
    ; ==============================================================================
    static _PrepareSessionOnly(user) {
        exeName := this.GetBrowserExe()
        Run(exeName " " this.PortalURL)
        WinMaximize hwnd := WinWaitActive("ahk_exe " exeName, , 5)

        try {
            cUIA := UIA_Browser(hwnd)
        } catch as e {
            LogDebug("[오류] cUIA 연결 실패 (_PrepareSessionOnly)")
            MsgBox("cUIA 연결 실패", "오류", "Iconx")
            return false
        }

        ; IsLoggedIn 5초 대기 (50회 x 100ms)
        if !this.IsLoggedIn(cUIA, true, 50) {
            return this.Login(user["id"], user.Has("webPW") ? user["webPW"] : "", SecretStore.Get("pw2"),
            cUIA)
        }
        return cUIA
    }

    ; ==============================================================================
    ; [내부] _NavToWorkLogView
    ; ==============================================================================
    static _NavToWorkLogView(cUIA, user, targetDate) {
        navTick := A_TickCount
        LogDebug("[일지준비] 레거시 조회 화면 이동 시작 | targetDate=" targetDate)
        try {
            if !this._GoToWorklogList(cUIA) {
                LogDebug("[일지준비] 레거시 조회 목록 이동 실패 | elapsed=" (A_TickCount - navTick) "ms")
                return false
            }
            dept := user.Has("department") ? Trim(String(user["department"])) : ""
            targetName := targetDate " " dept " 업무일지"

            try {
                ; 페이지 진입 직후 5초 대기
                cUIA.WaitElement({ LocalizedType: "텍스트", Name: targetName }, 5000).Click("Left")
                Sleep 250
                ; 기본 2초 대기
                cUIA.WaitElement({ LocalizedType: "링크", Name: "변경/조회" }, 2000).Invoke()
                LogDebug("[일지준비] 변경/조회 버튼 호출 완료 | target=" targetName " | elapsed=" (A_TickCount - navTick) "ms")
            } catch as e {
                LogDebug("[오류] 오늘자 업무일지 요소 대기/호출 실패: " targetName " | elapsed=" (A_TickCount - navTick) "ms | " e.Message)
                MsgBox("오늘자 업무일지(" targetName ") 요소 대기 타임아웃.`n매크로 동작을 중단합니다.", "오류", "Icon!")
                return false
            }

            popupTick := A_TickCount
            LogDebug("[일지팝업] 조회 팝업 UIA 탐색 시작 | timeout=5000ms")
            loop 20 {
                if cBrowser := this._FindBrowserByElement(targetDate) {
                    LogDebug("[일지팝업] 조회 팝업 UIA 탐색 성공 | elapsed=" (A_TickCount - popupTick) "ms | hwnd=" cBrowser.BrowserId)
                    return cBrowser
                }
                Sleep 250
            }
            LogDebug("[오류] 업무일지 조회 팝업창을 찾을 수 없음 | elapsed=" (A_TickCount - popupTick) "ms")
            this._LogWorkLogBrowserSnapshot(targetDate, "레거시 조회 팝업 타임아웃")
            MsgBox("업무일지 조회 팝업창을 찾을 수 없습니다.", "오류", "Iconx")
            return false
        } catch as e {
            LogDebug("[오류] 업무일지 조회 화면 이동 중 오류: " e.Message)
            MsgBox("업무일지 조회 화면 이동 중 오류: " e.Message, "오류", "Iconx")
            return false
        }
    }

    ; ==============================================================================
    ; [헬퍼] 업무일지 리스트 메뉴 이동
    ; ==============================================================================
    static _GoToWorklogList(cUIA) {
        currentTitle := WinGetTitle("ahk_id " cUIA.BrowserId)
        isList := InStr(currentTitle, "업무일지관리 - 부산교통공사")
        isERP := InStr(currentTitle, "ERP포털시스템 - 부산교통공사")
        isIntegrated := InStr(currentTitle, ":: 부산교통공사 ::")

        if (isList)
            return true

        if (!isERP) {
            if (isIntegrated) {
                try {
                    cUIA.WaitElement({ Type: "Link", Name: "ERP" }, 2000).Invoke()
                } catch {
                    cUIA.navigate(this.ERP_PortalURL, , 10000)
                }
            } else {
                cUIA.navigate(this.ERP_PortalURL, , 10000)
            }

            try {
                foundEl := cUIA.WaitElement([{ AutomationId: "userId" }, { Name: "업무일지 업무일지" }], 10000)
                if (foundEl.AutomationId == "userId") {
                    user := ConfigManager.CurrentUser
                    if this.Login(user["id"], user.Has("webPW") ? user["webPW"] : "", SecretStore.Get("pw2"),
                        cUIA) {
                        cUIA.navigate(this.ERP_PortalURL, , 10000)
                        cUIA.WaitElement({ Name: "업무일지 업무일지" }, 10000)
                    } else {
                        throw Error("세션 만료 후 재로그인 실패")
                    }
                }
            } catch as e {
                LogDebug("[오류] 페이지 이동 중 타임아웃: " e.Message)
                MsgBox("페이지 이동 중 타임아웃 오류 발생: " e.Message, "오류", "Iconx")
                return false
            }
        }

        try {
            cUIA.WaitElement({ Name: "업무일지 업무일지" }, 10000).Invoke()
        } catch {
            LogDebug("[오류] 업무일지 메뉴 타임아웃")
            MsgBox("업무일지 메뉴 타임아웃.`n매크로 동작을 중단합니다.", "오류", "Iconx")
            return false
        }

        return true
    }

    ; ============================================================
    ; 정적 헬퍼 메서드 추가
    ; ============================================================

    static _Base64Encode(str) {
        bytes := Buffer(StrPut(str, "UTF-8") - 1)
        StrPut(str, bytes, "UTF-8")
        size := 0
        DllCall("Crypt32\CryptBinaryToString", "Ptr", bytes, "UInt", bytes.Size, "UInt", 0x40000001, "Ptr", 0, "UInt*", &
            size)
        buf := Buffer(size * 2)
        DllCall("Crypt32\CryptBinaryToString", "Ptr", bytes, "UInt", bytes.Size, "UInt", 0x40000001, "Ptr", buf,
            "UInt*", &size)
        return StrReplace(StrReplace(StrGet(buf, "UTF-16"), "`r", ""), "`n", "")
    }

    static _BuildAlertPatch() {
        js := "
        (
        (function() {
            ; ── 진단용 마커: 이 스크립트가 실행된 window에 표시
            window.__alertPatched = true;
            console.log('[PATCH] addScriptToEvaluateOnNewDocument 적용됨:', location.href);

            ; ── alert 오버라이드
            var _orig = window.alert;
            window.alert = function(msg) {
                if (typeof msg === 'string' && (
                    msg.includes('플랜트')   ||
                    msg.includes('작업장')   ||
                    msg.includes('일치')     ||
                    msg.includes('필수항목') ||
                    msg.includes('부서') )) {
                    console.warn('[PATCH] alert 억제:', location.href, '|', msg);
                    return;
                }
                return _orig.apply(this, arguments);
            };
        })();
        )"

        return js
    }

    static _BuildPatchScript(user) {
        patchJS := "
        (
        (function() {

            // 원본 alert 함수 저장
            var _origAlert = window.alert;

            // alert 함수 가로채기
            window.alert = function(msg) {
                // 특정 메시지 포함된 alert은 차단
                if (typeof msg === 'string' && (
                    msg.includes('플랜트') ||
                    msg.includes('작업장') ||
                    msg.includes('일치') ||
                    msg.includes('부서'))) {
                    console.warn('[패치] alert 차단:', msg);
                    return;
                }
                // 다른 alert은 원본 alert으로 처리
                return _origAlert.apply(this, arguments);
            };

            // #ivuFrm_page0ivu1 안의 #isolatedWorkArea 내에서도 alert 차단
            var iframe = document.querySelector('#ivuFrm_page0ivu1');
            if (iframe) {
                var iframeWindow = iframe.contentWindow;
                // iframe 내에서도 alert 가로채기
                var _iframeAlert = iframeWindow.alert;
                iframeWindow.alert = function(msg) {
                    if (typeof msg === 'string' && (
                        msg.includes('플랜트') ||
                        msg.includes('작업장') ||
                        msg.includes('일치') ||
                        msg.includes('부서'))) {
                        console.warn('[패치] iframe 내 alert 차단:', msg);
                        return;
                    }
                    return _iframeAlert.apply(this, arguments);
                };
            }

            // #isolatedWorkArea 내의 alert 차단
            var isolatedWorkArea = document.querySelector('#isolatedWorkArea');
            if (isolatedWorkArea) {
                var _isolatedAlert = isolatedWorkArea.contentWindow.alert;
                isolatedWorkArea.contentWindow.alert = function(msg) {
                    if (typeof msg === 'string' && (
                        msg.includes('플랜트') ||
                        msg.includes('작업장') ||
                        msg.includes('일치') ||
                        msg.includes('부서'))) {
                        console.warn('[패치] isolatedWorkArea 내 alert 차단:', msg);
                        return;
                    }
                    return _isolatedAlert.apply(this, arguments);
                };
            }

        })();
        )"

        return patchJS
    }

    static _BuildPatchScript__(user) {
        ; AHK의 user 객체 값을 JS에 직접 삽입
        ; → SESS_* 서버 렌더링에 의존하지 않아도 됨
        arbpl := user["arbpl"]   ; 예: "5129"
        pernr := user["id"]      ; 예: "116713"

        patchJS := "
        (
        (function() {

            /* ── ① alert 억제 ─────────────────────────────────────
               fn_Sch2() 내부의 '플랜트가 작업장 플랜트와 일치하지 않습니다'
               alert이 실행 흐름을 막는 것을 방지                          */
            var _origAlert = window.alert;
            window.alert = function(msg) {
                if (typeof msg === 'string' && (
                    msg.includes('플랜트') ||
                    msg.includes('작업장') ||
                    msg.includes('일치') ||
                    msg.includes('부서') )) {
                    console.warn('[패치] alert 억제:', msg);
                    return;   // 무시
                }
                return _origAlert.apply(this, arguments);
            };

            /* ── ② BOOKSCH XHR 인터셉트 ───────────────────────────
               즐겨찾기 없는 응답이 돌아오면:
                 a) jQuery success 콜백(else 분기 + fn_Sch2)이 먼저 실행됨
                 b) alert은 ①에서 억제됨
                 c) loadend 후 200ms 뒤 값을 교정하고 fn_Sch2() 재실행   */
            var _arbpl  = '__ARBPL__';    ; AHK가 치환
            var _pernr  = '__PERNR__';    ; AHK가 치환

            var _origSend = XMLHttpRequest.prototype.send;
            XMLHttpRequest.prototype.send = function(body) {
                if (body && typeof body === 'string' && body.includes('BOOKSCH')) {
                    var xhr = this;
                    xhr.addEventListener('loadend', function() {
                        try {
                            var resp = xhr.responseText || '';

                            /* 첫 글자가 ':'가 아니면 즐겨찾기 없는 실패 응답 */
                            if (resp.charAt(0) !== ':') {

                                setTimeout(function() {

                                    /* ARBPL이 비어있거나 디폴트(1081)로 세팅된 경우만 교정 */
                                    var curArbpl = (typeof $ !== 'undefined')
                                                   ? $('#I_ARBPL').val() : '';
                                    if (curArbpl !== '' && curArbpl !== '1081') return;

                                    /* SESS_* (서버 렌더링) 또는 AHK 주입값 우선 사용 */
                                    var targetWerks    = (typeof SESS_WERKS    !== 'undefined' && SESS_WERKS)
                                                         ? SESS_WERKS    : '5010';
                                    var targetArbpl    = (typeof SESS_ARBPL    !== 'undefined' && SESS_ARBPL)
                                                         ? SESS_ARBPL    : _arbpl;
                                    var targetArbplTxt = (typeof SESS_ARBPLTEXT !== 'undefined' && SESS_ARBPLTEXT)
                                                         ? SESS_ARBPLTEXT : '';

                                    if (!targetArbpl) return;  ; 값이 없으면 포기

                                    /* 필드 교정 */
                                    $('#I_ARWRK').val(targetWerks);
                                    $('#I_WERKS').val(targetWerks);
                                    $('#I_ARBPL').val(targetArbpl);
                                    $('#I_ARBPLTEXT').val(targetArbplTxt);

                                    console.log('[패치] 작업장 교정 완료:', targetArbpl, targetArbplTxt);

                                    /* fn_Sch2() 재실행 → 이번엔 ARWRK==WERKS이므로 정상 검색 */
                                    if (typeof fn_Sch2 === 'function') fn_Sch2();

                                }, 200);
                            }
                        } catch(e) {
                            console.warn('[패치] BOOKSCH 처리 오류:', e);
                        }
                    });
                }
                return _origSend.apply(this, arguments);
            };

        })();
        )"
        ; AHK 변수 치환
        patchJS := StrReplace(patchJS, "__ARBPL__", arbpl)
        patchJS := StrReplace(patchJS, "__PERNR__", pernr)
        return patchJS
    }

    ; ==============================================================================
    ; [헬퍼] 브라우저 이름 탐색
    ; ==============================================================================
    static GetBrowserExe() {
        targetBrowsers := ["msedge.exe", "chrome.exe", "whale.exe"]
        for exe in targetBrowsers {
            if !ProcessExist(exe)
                continue
            try {
                hwndList := WinGetList("ahk_exe " exe)
            } catch {
                continue
            }
            for hwnd in hwndList {
                if !InStr(WinGetTitle(hwnd), "부산교통공사")
                    continue
                try {
                    cUIA := UIA_Browser("ahk_id " hwnd)
                    tabs := cUIA.GetAllTabs()
                    for tabItem in tabs {
                        if InStr(tabItem.Name, "부산교통공사")
                            return exe
                    }
                } catch {
                    continue
                }
            }
        }
        return "msedge.exe"
    }

    ; ==============================================================================
    ; [메서드] IsLoggedIn
    ; ==============================================================================
    static IsLoggedIn(cUIA := "", silent := false, loops := 30) {
        try {
            if !cUIA
                cUIA := UIA_Browser("A")
            loop loops {
                try {
                    if cUIA.FindElement({ Name: "로그아웃" })
                        return cUIA
                }
                try {
                    if cUIA.FindElement({ Name: "업무일지 업무일지" })
                        return cUIA
                }
                try {
                    if cUIA.FindElement({ AutomationId: "userId" })
                        return false
                }
                Sleep 100
            }
            if !silent
                LogDebug("[오류] 로그인 상태 확인 실패 또는 알 수 없는 상태")
                MsgBox("로그인 상태 확인을 지연(로딩 중)하거나 알 수 없는 상태입니다.", "알림", "Iconi")
            return false
        } catch {
            return false
        }
    }

    ; ==============================================================================
    ; [메서드] Login
    ; ==============================================================================
    static Login(id, pw, pw2, cUIA := "") {
        if !cUIA
            cUIA := UIA_Browser("A")

        if (id == "" || pw == "") {
            LogDebug("[알림] 통합pw 미설정 - 수동 로그인 대기")
            MsgBox("통합pw가 지정되어 있지 않습니다. 브라우저에서 직접 로그인해주세요.`n확인을 누르면 15초간 로그인을 대기합니다.", "로그인 대기", "Iconi")
            loop 15 {
                Sleep 1000
                if (this.IsLoggedIn(cUIA, true, 10))
                    return cUIA
            }
            LogDebug("[오류] 로그인 대기 시간(15초) 초과")
            MsgBox("로그인 대기 시간(15초)이 초과되었습니다.`n위 기능 사용이 제한되며 매크로 작업을 종료합니다.", "시간 초과", "Iconx")
            return false
        }

        try {
            cUIA.WaitElement({ AutomationId: "userId" }, 2000).Value := id
            cUIA.FindElement({ AutomationId: "password" }).Value := pw
            cUIA.FindElement({ ClassName: "btn_login" }).Invoke()

            try {
                cUIA.WaitElement({ AutomationId: "certi_num" }, 2000).Value := pw2
                cUIA.FindElement({ ClassName: "btn_blue" }).Invoke()
            } catch as e {
                LogDebug("[오류] 2차인증 실패: " e.Message)
                MsgBox("2차인증 실패`n" e.Message, "오류")
                return false
            }

            try {
                cUIA.WaitElement({ Name: "로그아웃" }, 10000)
                Sleep 1000
                return cUIA
            } catch {
                LogDebug("[오류] 로그인 후 응답 지연 또는 실패")
                MsgBox("로그인 후 응답이 지연되거나 실패했습니다.", "오류")
                return false
            }
        } catch as e {
            LogDebug("[오류] 자동 로그인 실패: " e.Message)
            MsgBox("자동 로그인 실패: " e.Message, "오류", "Iconx")
            return false
        }
    }
}
