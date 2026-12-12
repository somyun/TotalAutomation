#Requires AutoHotkey v2.0

; --------------------------------------------------------------------------
; 공공데이터포털 공휴일 API 조회
; 오늘이 공휴일인지 확인하여 true/false 반환
; --------------------------------------------------------------------------
IsHoliday() {
    static cached := Map()  ; "YYYYMMDD" -> true/false 캐시
    today := FormatTime(, "yyyyMMdd")
    if cached.Has(today)
        return cached[today]

    year := FormatTime(, "yyyy")
    month := FormatTime(, "MM")
    serviceKey := "440932145a09ac077626e96b6b69172916fb8adea8324d917da8e75c3a1231b9"
    url := "http://apis.data.go.kr/B090041/openapi/service/SpcdeInfoService/getRestDeInfo"
    url .= "?serviceKey=" serviceKey "&solYear=" year "&solMonth=" month "&_type=json"

    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        whr.Open("GET", url, true)
        whr.Send()
        whr.WaitForResponse(5)  ; 최대 5초 대기

        responseText := whr.ResponseText

        ; JSON에서 locdate 값들을 찾아 오늘 날짜와 비교
        ; 정규식으로 "locdate":YYYYMMDD 패턴을 모두 추출
        pos := 1
        while (pos := RegExMatch(responseText, '"locdate"\s*:\s*(\d{8})', &match, pos)) {
            if (match[1] == today) {
                cached[today] := true
                return true
            }
            pos += match.Len
        }

        cached[today] := false
        return false
    } catch {
        ; API 호출 실패 시 공휴일이 아닌 것으로 간주
        return false
    }
}

class WorkLogManager {
    static BaseDate := "20260101"   ; 기준일

    ; 주간 근무 순서: A -> D -> C -> B
    static DayShiftOrder := ["A", "D", "C", "B"]

    ; 야간 근무 순서: B -> A -> D -> C
    static NightShiftOrder := ["B", "A", "D", "C"]

    ; --------------------------------------------------------------------------
    ; 현재 컨텍스트(이전/현재/다음 근무) 반환
    ; --------------------------------------------------------------------------
    static GetCurrentContext(userTeam := "") {
        now := A_Now

        ; 00:00 ~ 09:00 사이인 경우 전날 야간으로 간주 (전역 로직)
        hour := Integer(FormatTime(now, "H"))
        min := Integer(FormatTime(now, "m"))
        timeVal := hour * 100 + min ; 비교를 쉽게 하기 위한 HHmm 형식

        isNightCorrection := (hour < 9)

        targetDate := now
        if (isNightCorrection) {
            targetDate := DateAdd(now, -1, "Days")
        }

        ; 전역 표준 로직
        ; 09:00 ~ 17:59 : 주간
        ; 18:00 ~ 08:59 : 야간 (익일 09시 전까지)
        isNight := (hour >= 18 || hour < 9)

        currentTeam := this.CalculateTeam(targetDate, isNight)

        ; --- 버퍼 로직 재정의 (출근 30분) ---
        ; 아침 버퍼: 08:30 (830) ~ 09:00 (900)
        ; 저녁 버퍼: 17:30 (1730) ~ 18:00 (1800)
        if (userTeam != "") {
            ; 조 이름 정규화 ("조" 접미사가 있다면 제거)
            userTeam := StrReplace(userTeam, "조", "")

            ; 1. 아침 버퍼 (08:30 ~ 09:00)
            if (timeVal >= 830 && timeVal <= 900) {
                ; 주간 (출근)
                teamDay := this.CalculateTeam(now, false) ; 오늘 주간

                if (userTeam == teamDay) {
                    ; 주간 컨텍스트 강제
                    isNight := false
                    targetDate := now
                    currentTeam := teamDay
                }
            }
            ; 2. 저녁 버퍼 (17:30 ~ 18:00)
            else if (timeVal >= 1730 && timeVal <= 1800) {
                ; 야간 (출근)
                teamNight := this.CalculateTeam(now, true) ; 오늘 야간

                if (userTeam == teamNight) {
                    ; 야간 컨텍스트 강제
                    isNight := true
                    currentTeam := teamNight
                }
            }
        }

        ; 이전/다음 근무 계산 (확정된 isNight/currentTeam 기준)
        if (!isNight) { ; 현재 주간
            prevTeam := this.CalculateTeam(DateAdd(targetDate, -1, "Days"), true) ; 전날 야간
            nextTeam := this.CalculateTeam(targetDate, true)                      ; 오늘 야간
            shiftName := "주간"
        } else { ; 현재 야간
            prevTeam := this.CalculateTeam(targetDate, false)                     ; 오늘 주간
            nextTeam := this.CalculateTeam(DateAdd(targetDate, 1, "Days"), false) ; 내일 주간
            shiftName := "야간"
        }

        return Map(
            "date", FormatTime(targetDate, "yyyyMMdd"),
            "isNight", isNight,
            "shiftName", shiftName,
            "prev", prevTeam,
            "current", currentTeam,
            "next", nextTeam
        )
    }

    ; --------------------------------------------------------------------------
    ; 특정 날짜/시간대의 근무조 계산
    ; --------------------------------------------------------------------------
    static CalculateTeam(dateStr, isNight) {
        ; 날짜 차이 계산 (일 단위)
        diff := DateDiff(dateStr, this.BaseDate, "Days")

        ; 음수 처리 (기준일 이전)
        if (diff < 0) {
            diff := Mod(diff, 4) + 4
        }

        idx := Mod(diff, 4) + 1 ; 1부터 시작하는 인덱스

        if (isNight)
            return this.NightShiftOrder[idx]
        else
            return this.DayShiftOrder[idx]
    }
}

class workers {
    ; 클래스의 속성을 정의합니다.
    Day := true
    Weekday := true
    schedule := ""

    ;일지생성 야간 작성/검토자 승인자
    nightMaker := ""               ;야간작성자
    nightChecker := ""             ;야간검토자
    approver := ""                  ;승인자

    ;인수자
    handover := ""                  ;인수자

    ;교육사항 인원
    TotalCnt := 0					;총원
    attendCnt := 0					;참석자
    absentCnt := 0					;결석자
    tutor := ""						;강사
    _vacaReason := Map()			;불참사유

    ;기타사항 인원(음주검사)
    firstChecker := ""				;음주검사자
    secondChecker := ""				;음주검사자 차석
    drinkAttendees := ""			;음주측정대상자

    ;운전적합성검사 인원
    drivers := array()				;모터카운전원들
    driverChker := ""				;운전적합성 검사자
    TrackSafetyManager := ""		;철도운행안전관리자 - 야간, 운전원을 제외한 인원 중 차선임자, 4명 이상 근무 시에만 선임

    ;안전관리 인원
    firstWorker := ""				;작업책임자
    workers := ""					;작업자
    workersArray := Array()			;작업자 배열

    ; 생성자: app.js에서 전달받은 data 객체를 직접 파싱하여 초기화합니다.
    __New(data) {

        ; 0. 승인자(분소장) 설정
        try {
            colleagues := ConfigManager.Get("appSettings")["colleagues"]
            for col in colleagues {
                if (col.Has("isManager") && col["isManager"]) {
                    this.approver := col["name"]
                    break
                }
            }
        }

        ; 1. 스케줄 설정 (app.js: workType="day"/"night")
        this.schedule := (data.Has("workType") && data["workType"] == "day") ? "주간" : "야간"
        this.day := (this.schedule == "주간")
        ; weekday(평일) 판단: 주간 스케줄 + 토/일 아님 + 공휴일 아님
        isWeekend := (A_WDay == 1 || A_WDay == 7)  ; 1=일요일, 7=토요일
        this.weekday := (this.schedule == "주간") && !isWeekend && !IsHoliday()

        ; 2. 작업자 및 운전원 초기화
        workerList := data.Has("workers") ? data["workers"] : []
        this.drivers := []

        for _worker in workerList {
            name := _worker["name"]
            reason := _worker.Has("reason") ? _worker["reason"] : ""
            team := _worker.Has("team") ? _worker["team"] : ""
            attend := _worker["attend"]

            ; driverRole 처리 ("정", "부", "검사자")
            if (_worker.Has("driverRole") && _worker["driverRole"] != "") {
                role := _worker["driverRole"]
                if (role == "정")
                    this.drivers.InsertAt(1, name)
                else if (role == "부")
                    this.drivers.Push(name)
                else if (role == "검사자")
                    this.driverChker := name ; 명시적 검사자 지정
            }

            if !attend {
                if team != "일근" or this.weekday {
                    this.absentCnt++
                    if (reason != "") { ; 사유가 있을 때만 집계
                        if !this._vacaReason.Has(reason)
                            this._vacaReason[reason] := ""
                        this._vacaReason[reason] .= name ", "
                    }
                }
            }
            else {	;출근자
                this.workersArray.Push(name)
                ;음주
                if this.firstChecker == ""
                    this.firstChecker := name			;측정자가 비어있으면 지정
                else {
                    if this.firstChecker != "" and this.secondChecker == ""
                        this.secondChecker := name		;차선임 측정자가 비어있으면 지정
                    this.drinkAttendees .= name ", "	;측정대상자 누적
                }

                ;작업 전 교육
                if this.tutor == ""
                    this.tutor := name					;최선임자가 강사
                this.attendCnt++						;참석자 체크

                ;안전
                if this.approver != name and this.firstWorker == ""		;최선임자가
                    this.firstWorker := name						;조책임자
                else
                    if team != "일근" ; 일근자 제외
                        this.workers .= name ", "

                ;운전적합성 검사자 (자동 지정 로직 - 명시적 지정이 없을 때 동작)
                if this.driverChker == "" and this.drivers.Length {	;검사자가 비어있고 운전자가 있고
                    yesDriver := false
                    for drivername in this.drivers
                        if drivername == name
                            yesDriver := true
                    if !yesDriver						;운전자가 아니면 지정
                        this.driverChker := name
                }

                ;철운안자
                ; 야간, 운전자를 제외한 차석, 아직 철운안자 미 지정 시
                try {
                    if this.day or this.drivers.Length > 0 and this.drivers[1] == name or StrLen(this.TrackSafetyManager
                    ) > 1
                        continue
                    else
                        if this.TrackSafetyManager == ""
                            this.TrackSafetyManager := 1
                        else
                            this.TrackSafetyManager := name
                }

            }

        }

        this.TotalCnt := this.attendCnt + this.absentCnt
        this.workers := SubStr(this.workers, 1, -2)
        this.drinkAttendees := SubStr(this.drinkAttendees, 1, -2)

        ;철운안자 4명 이상 근무 시에만 선임
        if this.attendCnt < 4
            this.TrackSafetyManager := ""

        ; --------------------------------------------------------------------------
        ; 기본정보인원 및 인수자 자동 계산 로직
        ; --------------------------------------------------------------------------
        try {
            ; 1. 현재 유저의 근무조 확인
            currentUserTeam := ""
            if (ConfigManager.CurrentUser.Has("team")) {
                currentUserTeam := ConfigManager.CurrentUser["team"]
            }

            if (currentUserTeam != "") {
                ; 2. 다음 근무조 계산 (WorkLogManager 활용)
                ; 주의: 현재 컨텍스트가 아닌 '나의 근무조' 기준의 다음 주기를 찾아야 하므로
                ; WorkLogManager.GetCurrentContext(currentUserTeam)을 호출하면
                ; 현재 시간과 내 근무조에 맞는 'Next' 팀을 반환함.
                context := WorkLogManager.GetCurrentContext(currentUserTeam)
                nextTeam := context["next"] "조"

                ; 3. 전체 직원 명단에서 다음 근무조 인원 필터링
                allColleagues := ConfigManager.Get("appSettings")["colleagues"]
                nextTeamMembers := []

                for col in allColleagues {
                    if (col.Has("team") && col["team"] == nextTeam) {
                        nextTeamMembers.Push(col)
                        ;msg .= col["id"] " " col["name"] "`n"
                    }
                }

                ; 4. 사번 순 정렬 (오름차순: 낮은 숫자가 선임)
                ; Bubble Sort
                if (nextTeamMembers.Length > 1) {
                    loop nextTeamMembers.Length - 1 {
                        i := A_Index
                        loop nextTeamMembers.Length - i {
                            j := A_Index
                            id1 := Number(nextTeamMembers[j]["id"])
                            id2 := Number(nextTeamMembers[j + 1]["id"])
                            if (id1 > id2) {
                                temp := nextTeamMembers[j]
                                nextTeamMembers[j] := nextTeamMembers[j + 1]
                                nextTeamMembers[j + 1] := temp
                            }
                        }
                    }
                }

                if (nextTeamMembers.Length > 0) {
                    senior := nextTeamMembers[1]["name"]
                    junior := nextTeamMembers[nextTeamMembers.Length]["name"]

                    ; 5. 인수자 (항상 다음 근무조 최선임)
                    this.handover := senior

                    ; 6. 야간 작성자/검토자 (주간 근무일 때만 필요)
                    if this.day {
                        this.nightMaker := junior  ; 야간 최후임
                        this.nightChecker := senior ; 야간 최선임
                    }

                }

            }
        } catch as e {
            LogDebug("[오류] 인원 파악 중 오류: " e.Message)
            MsgBox("인원 파악 중 오류: " e.Message)
            OnExitApp()
        }
    }	;생성자 끝

    getReasons() {
        result := ""
        for reason, names in this._vacaReason {
            result .= reason "(" SubStr(names, 1, -2) "), "
        }
        return SubStr(result, 1, -2)
    }

}

class RunWorkLog {
    cUIA := ""
    targetDate := ""
    tabId := 0
    gijund := ""
    autoSave := false
    DoneMessage := "일지작성이 완료되었습니다."

    __New(data) {
        this.data := data

        ; 1. 옵션 매핑 (app.js options{...} -> AHK this.data["chk..."])
        if (data.Has("options")) {
            opt := data["options"]
            this.data["chkCreate"] := opt.Has("makeLog") ? opt["makeLog"] : false
            this.data["chkGeneralWork"] := opt.Has("general") ? opt["general"] : false
            this.data["chkSafety"] := opt.Has("safe") ? opt["safe"] : false
            this.data["chkDriving"] := opt.Has("driving") ? opt["driving"] : false
            this.data["chkDrinkDetect"] := opt.Has("drink") ? opt["drink"] : false
            this.autoSave := opt.Has("autoSave") && opt["autoSave"] ? true : false
        }

        ; 2. 안전관리 데이터 변환 (app.js safetyData{...} -> AHK this.data["safetyList"][...])
        if (data.Has("safetyData")) {
            sData := data["safetyData"]
            safetyList := []

            ; Row 1
            if (sData.Has("content1") && sData["content1"] != "") {
                item := Map()
                item["content"] := sData["content1"]

                ; 날짜+시간(HH:mm -> HHmm) 병합
                d := sData.Has("date1") ? sData["date1"] : ""
                s := StrReplace(sData.Has("start1") ? sData["start1"] : "", ":", "")
                e := StrReplace(sData.Has("end1") ? sData["end1"] : "", ":", "")

                item["start"] := d . s
                item["end"] := d . e
                ; confirm 등은 기본값 사용(allOK)

                safetyList.Push(item)
            }

            ; Row 2
            if (sData.Has("content2") && sData["content2"] != "") {
                item := Map()
                item["content"] := sData["content2"]

                d := sData.Has("date2") ? sData["date2"] : ""
                s := StrReplace(sData.Has("start2") ? sData["start2"] : "", ":", "")
                e := StrReplace(sData.Has("end2") ? sData["end2"] : "", ":", "")

                item["start"] := d . s
                item["end"] := d . e

                safetyList.Push(item)
            }

            this.data["safetyList"] := safetyList
        }

        this.workers := workers(data)
    }

    Run() {
        ; 실행 도중 교대 시각(09:00/18:00)을 지나더라도 생성과 조회가 같은 일지를
        ; 사용하도록 현재 사용자의 교대 컨텍스트에서 근무 기준일을 한 번만 확정합니다.
        userTeam := ConfigManager.CurrentUser.Has("team") ? ConfigManager.CurrentUser["team"] : ""
        workContext := WorkLogManager.GetCurrentContext(userTeam)
        this.targetDate := workContext["date"]

        LogDebug("[일지준비] RunWorkLog.Run 시작 | targetDate=" this.targetDate " | shift=" workContext["shiftName"] " | create=" this.data["chkCreate"] " | general=" this.data["chkGeneralWork"] " | safety=" this.data["chkSafety"] " | driving=" this.data["chkDriving"])

        ; 사용자 Edge의 통합연결 커넥터로 업무일지 창 안에서 직접 입력한다(DOM).
        ; 커넥터가 연결되지 않은 경우에만 아래의 기존 UIA 경로를 쓴다(4단계에서 제거 예정).
        if WebAutoLogin.CanUseWorkLogDom()
            return this._RunDom()
        LogDebug("[일지준비] 커넥터 미연결 | 기존 UIA 경로 사용")
        ; 각 영역은 _RunSection으로 감싸 UIA 요소를 찾지 못하는 등의 예외가 발생해도
        ; 런타임 오류 창 대신 실패 단계와 원인을 로그에 남기고 매크로를 정리합니다.
        ; 1. 일지 생성
        if this.data["chkCreate"] {
            if !this._RunSection("일지 생성", "WorkLog_Create", ObjBindMethod(this, "CreateLog"))
                return false
        }

        ; 2. 일반 업무
        if this.data["chkGeneralWork"] {
            if !this._RunSection("일반업무", "WorkLog_View", ObjBindMethod(this, "GeneralWork"))
                return false
        }

        ; 3. 안전 관리
        if this.data["chkSafety"] {
            if !this._RunSection("안전관리", "WorkLog_View", ObjBindMethod(this, "SafeManage"))
                return false
        }

        ; 4. 운전 적합성
        if this.data["chkDriving"] {
            if !this._RunSection("운전적합성", "WorkLog_View", ObjBindMethod(this, "DrivingCheck"))
                return false
        }

        SetMacroStep("")
        return true
    }

    ; 영역 하나를 준비(브라우저/팝업 연결)한 뒤 실행합니다.
    ; 생성은 항상 새로 준비하고, 조회 영역은 이미 연결된 팝업이 있으면 재사용합니다(기존 동작 유지).
    ; 준비 실패와 실행 중 예외 모두 안내 후 StopMacro로 정리하고 false를 반환합니다.
    _RunSection(sectionName, readyType, sectionFunc) {
        SetMacroStep(sectionName " 준비")
        try {
            ready := (readyType = "WorkLog_View" && this.cUIA) ? true : this.EnsureReady(readyType)
        } catch as err {
            LogDebug("[오류] 업무일지 '" sectionName "' 준비 중 예외 | " DescribeError(err))
            ready := false
        }
        if !ready {
            LogDebug("[오류] 업무일지 '" sectionName "' 준비 실패 | readyType=" readyType)
            MsgBox("업무일지 " sectionName " 준비에 실패하였습니다.", "알림", "Iconx")
            SetMacroStep("")
            StopMacro()
            return false
        }

        SetMacroStep(sectionName)
        try {
            sectionFunc.Call()
        } catch as err {
            failedStep := MacroStep
            LogDebug("[오류] 업무일지 '" sectionName "' 실행 실패 | step=" failedStep " | " DescribeError(err))
            MsgBox("업무일지 " sectionName " 입력 중 오류가 발생하여 매크로를 중단합니다.`n`n"
                . "단계: " failedStep "`n원인: " err.Message "`n`n"
                . "통합포털 화면 구성이 바뀌었거나 화면이 아직 로딩 중일 수 있습니다.", "업무일지 오류", "Iconx")
            SetMacroStep("")
            StopMacro()
            return false
        }
        return true
    }

    ; ==========================================================================
    ; DOM 입력 경로: 확장이 업무일지 창 안에서 직접 입력한다(Lib/WorkLogForm.ahk의 화면 정의 사용).
    ; 사전 점검에서 항목이 하나라도 없으면 입력하지 않고 멈추며, 바뀐 칸은 창에 색으로 표시된다.
    ; 진행 순서(사람 저장): 메뉴 입력 → '확인 후 저장하세요'(확인) → 사람이 [저장] → '다음 메뉴를 진행하시겠습니까?'(예/아니오)
    ;   마지막 메뉴는 '모든 입력이 완료되었습니다' 안내로 끝낸다. 기본정보저장은 저장 방식과 관계없이 항상 사람이 누른다.
    ; ==========================================================================
    _RunDom() {
        this.gijund := WebAutoLogin._FormatWorkLogDate(this.targetDate)
        sections := []
        if this.data["chkCreate"] {
            WorkLogProgress.Show("기존 업무일지 확인 중")
            existing := WebAutoLogin.FindExistingWorkLog(this.targetDate)
            if (existing != "") {
                WorkLogProgress.Close()
                LogDebug("[일지DOM] 기준일 업무일지가 이미 등록되어 있음 | 일지번호=" existing)
                answer := this._AskYesNo(this.gijund " 업무일지가 이미 생성되어 있습니다.`n`n이미 생성된 일지를 열고 나머지 입력을 진행하시겠습니까?", "업무일지 생성")
                if !answer {
                    SetMacroStep("")
                    StopMacro()
                    return false
                }
            } else {
                sections.Push(["일지 생성", "WorkLog_Create", "_DomCreate", ""])
                sections.Push(["인원현황", "WorkLog_View", "_DomPerson", "person"])
            }
        }
        if this.data["chkGeneralWork"]
            sections.Push(["일반업무", "WorkLog_View", "_DomGeneral", "general"])
        if this.data["chkSafety"] && this.data.Has("safetyList") && this.data["safetyList"].Length
            sections.Push(["안전관리", "WorkLog_View", "_DomSafety", "safety"])
        if this.data["chkDriving"]
            sections.Push(["운전적합성", "WorkLog_View", "_DomDriving", "driving"])
        LogDebug("[일지DOM] 시작 | gijund=" this.gijund " | sections=" sections.Length " | autoSave=" this.autoSave)
        this.DoneMessage := "일지작성이 완료되었습니다.`n업무일지 창의 '자동 입력 내역'에서 입력한 내용을 확인할 수 있습니다."
        if !sections.Length {
            WorkLogProgress.Close()
            this.DoneMessage := "진행할 업무일지 입력이 없습니다."
            return true
        }
        try {
            return this._RunDomSections(sections)
        } finally {
            WorkLogProgress.Close()
        }
    }

    _RunDomSections(sections) {
        for index, section in sections {
            name := section[1]
            isCreate := section[3] = "_DomCreate"
            SetMacroStep(name " 준비")
            if (isCreate || !this.tabId) {
                WorkLogProgress.Show("업무일지 창 여는 중 (포털 응답 대기)")
                try {
                    this.tabId := WebAutoLogin.OpenWorkLogTab(section[2], this.targetDate)
                } catch as err {
                    LogDebug("[오류] 업무일지 '" name "' 창 준비 중 예외 | " DescribeError(err))
                    this.tabId := 0
                }
                if !this.tabId {
                    LogDebug("[오류] 업무일지 '" name "' 창 준비 실패")
                    WorkLogProgress.Close()
                    MsgBox("업무일지 " name " 준비에 실패하였습니다.", "알림", "Iconx")
                    SetMacroStep("")
                    StopMacro()
                    return false
                }
            }

            SetMacroStep(name)
            this.FocusPopup()
            WorkLogProgress.Show(name " 입력 중")
            ok := false
            try {
                ok := this.%section[3]%()
            } catch as err {
                LogDebug("[오류] 업무일지 '" name "' DOM 입력 예외 | step=" MacroStep " | " DescribeError(err))
                WorkLogProgress.Close()
                MsgBox("업무일지 " name " 입력 중 오류가 발생하여 매크로를 중단합니다.`n`n원인: " err.Message, "업무일지 오류", "Iconx")
            }
            if !ok {
                SetMacroStep("")
                StopMacro()
                return false
            }

            ; 자동 저장이면 다음 메뉴로 바로 넘어간다(기본정보저장만 사람이 누른다).
            if (this.autoSave && !isCreate)
                continue
            saveName := isCreate ? "[기본정보저장]" : "[저장]"
            if (index = sections.Length) {
                this.DoneMessage := "모든 입력이 완료되었습니다.`n내역을 확인 후 " saveName "을 누르세요."
                break
            }
            WorkLogProgress.Close()
            this.FocusPopup()
            this._Notice("업무일지 입력 내역을 확인 후 " saveName "을 누르세요.")
            this.FocusPopup()
            if !this._WaitHumanSave(section) {
                SetMacroStep("")
                StopMacro()
                return false
            }
            if this.autoSave
                continue
            nextName := sections[index + 1][1]
            if !this._AskYesNo(nextName WorkLogJosa(nextName) " 진행하시겠습니까?") {
                LogDebug("[일지DOM] 사용자가 '" nextName "' 진행 전 종료")
                this.DoneMessage := "업무일지 입력을 마쳤습니다."
                break
            }
        }
        SetMacroStep("")
        return true
    }

    ; 업무일지 상세창을 맨 앞으로 가져온다(실패해도 진행).
    FocusPopup() {
        if !this.tabId
            return
        try EdgeBridge.FocusWorkLog(this.tabId)
        catch as err
            LogDebug("[일지DOM] 상세창 앞으로 가져오기 실패: " err.Message)
    }

    ; 사람이 업무일지 창에서 저장할 때까지 기다린다. Esc로 매크로를 멈출 수 있다.
    _WaitHumanSave(section) {
        name := section[1]
        if (section[3] = "_DomCreate") {
            f := WorkLogForm.Create
            job := WorkLogJob("create-wait", name, this.gijund)
            job.WaitSaved("기본정보저장", f["iljino"], "^\d+$", ["이미 등록"])
        } else {
            job := WorkLogJob(section[4] "-wait", name, this.gijund).InFrame(section[4])
            job.WaitSaved(name " 저장")
        }
        WorkLogProgress.Show(name ": 업무일지 창에서 " (section[3] = "_DomCreate" ? "[기본정보저장]" : "[저장]") "을 누르면 다음으로 넘어갑니다 (중단: Esc)")
        SetMacroStep(name " 저장 대기")
        loop {
            result := EdgeBridge.RunWorkLogJob(this.tabId, this._WithPanel(job.Build()), 70000)
            if !(result is Map)
                throw Error("업무일지 저장 확인 결과 형식이 올바르지 않습니다.")
            if result.Get("tabId", 0)
                this.tabId := result["tabId"]
            this._SavePanelSize(result)
            state := result.Get("state", "")
            if (state = "save_failed") {
                this._LogJobResult(name " 저장 대기", result)
                WorkLogProgress.Close()
                message := result.Get("message", "")
                guide := InStr(message, "이미 등록") ? "`n`n이미 등록된 일지는 '일지 생성'을 끄고 다시 실행해 주세요." : ""
                MsgBox(name " 저장이 되지 않았습니다.`n(" message ")" guide, "업무일지", "Iconx 262144")
                return false
            }
            if !result.Get("ok", 0) {
                this._LogJobResult(name " 저장 대기", result)
                WorkLogProgress.Close()
                MsgBox(state = "popup_missing" ? "업무일지 창이 닫혀 매크로를 멈춥니다." : this._JobFailureText(name, result), "업무일지", "Iconx 262144")
                return false
            }
            if result.Get("saved", 0) {
                LogDebug("[일지DOM] " name " 저장 확인")
                WorkLogProgress.Close()
                Sleep(400) ; 포털의 저장 완료 알림창이 먼저 뜨도록 잠깐 기다린다.
                return true
            }
        }
    }

    ; 작업 하나를 확장에 보내 실행한다. 성공하면 결과 Map, 실패하면 안내 후 "".
    _RunJob(job, name) {
        loop {
            result := EdgeBridge.RunWorkLogJob(this.tabId, this._WithPanel(job))
            if !(result is Map)
                throw Error("업무일지 입력 결과 형식이 올바르지 않습니다.")
            if result.Get("tabId", 0)
                this.tabId := result["tabId"]
            this._SavePanelSize(result)
            this._LogJobResult(name, result)
            if result.Get("ok", 0)
                return result
            if (result.Get("state", "") = "unsaved") {
                WorkLogProgress.Close()
                if this._AskReview(result.Get("message", "") "`n`n업무일지 창의 해당 메뉴에서 [저장]을 누른 뒤 [확인]을 누르면 계속합니다.") {
                    WorkLogProgress.Show(name " 입력 중")
                    continue
                }
                return ""
            }
            break
        }
        WorkLogProgress.Close()
        MsgBox(this._JobFailureText(name, result), "업무일지", "Iconx 262144")
        return ""
    }

    ; 패널 크기는 사용자별 설정(worklogPanel)으로 저장해 다음에도 같은 크기로 띄운다.
    _WithPanel(job) {
        size := ConfigManager.GetUserConfig("worklogPanel", "")
        if size is Map && size.Has("width")
            job["panelSize"] := size
        ; 사용자를 구분하는 키(사번 해시). 매크로가 끝난 뒤 바꾼 크기는 창 쪽에 이 키로 남아 다음 실행 때 설정에 반영된다.
        hash := 5381
        loop parse ConfigManager.GetCurrentUserID()
            hash := Mod(hash * 33 + Ord(A_LoopField), 4294967296)
        job["panelKey"] := Format("{:08x}", hash)
        return job
    }

    _SavePanelSize(result) {
        size := result.Get("panelSize", "")
        if !(size is Map) || !size.Has("width")
            return
        width := Round(size["width"] + 0), height := Round(size.Get("height", 0) + 0)
        saved := ConfigManager.GetUserConfig("worklogPanel", "")
        if saved is Map && saved.Get("width", 0) = width && saved.Get("height", 0) = height
            return
        try ConfigManager.SetUserConfig("worklogPanel", Map("width", width, "height", height))
    }

    _LogJobResult(name, result) {
        changes := result.Get("changes", [])
        missing := result.Get("missing", [])
        alerts := result.Get("alerts", [])
        counts := Map("new", 0, "changed", 0, "row", 0, "action", 0)
        if changes is Array
            for change in changes
                if change is Map && counts.Has(change.Get("kind", ""))
                    counts[change["kind"]] += 1
        line := "[일지DOM] " name " | state=" result.Get("state", "") " | step=" result.Get("step", "")
            . " | 신규=" counts["new"] " 변경=" counts["changed"] " 행추가=" counts["row"] " 실행=" counts["action"]
        if (result.Get("message", "") != "")
            line .= " | msg=" result["message"]
        if missing is Array && missing.Length {
            items := ""
            for item in missing
                items .= (items = "" ? "" : "; ") item
            line .= " | missing=" items
        }
        if alerts is Array && alerts.Length {
            items := ""
            for item in alerts
                items .= (items = "" ? "" : " / ") item
            line .= " | alerts=" items
        }
        LogDebug(line)
    }

    _JobFailureText(name, result) {
        state := result.Get("state", "")
        text := "업무일지 " name " 입력을 멈췄습니다.`n`n" result.Get("message", "")
        missing := result.Get("missing", [])
        if missing is Array && missing.Length {
            text .= "`n`n확인이 필요한 항목:"
            for i, item in missing {
                if (i > 12) {
                    text .= "`n… 외 " (missing.Length - 12) "건"
                    break
                }
                text .= "`n· " item
            }
        }
        if (state = "missing")
            text .= "`n`n아무것도 입력하지 않았습니다.`n통합포털 화면이 바뀌었거나 설정한 이름이 포털과 다를 수 있습니다."
        else if (state = "error") {
            text .= "`n`n멈춘 단계: " result.Get("step", "")
            changes := result.Get("changes", [])
            if changes is Array && changes.Length
                text .= "`n그 전까지 입력한 칸은 업무일지 창에 색으로 표시되어 있습니다. 확인 후 저장하거나 창을 닫아 주세요."
        }
        return text
    }

    ; 확인 상자들은 화면 가운데에 맨 위로 띄운다.
    _AskReview(text, title := "업무일지 확인") {
        SetTimer(() => MoveMsgBoxToCenter(title), -50)
        return MsgBox(text, title, "OKCancel Iconi 262144") = "OK"
    }

    _Notice(text, title := "업무일지 확인") {
        SetTimer(() => MoveMsgBoxToCenter(title), -50)
        MsgBox(text, title, "OK Iconi 262144")
    }

    _AskYesNo(text, title := "업무일지 진행") {
        SetTimer(() => MoveMsgBoxToCenter(title), -50)
        return MsgBox(text, title, "YesNo Icon? 262144") = "Yes"
    }

    _AskName(prompt) {
        answer := InputBox(prompt, "업무일지", "w260 h130")
        return answer.Result = "OK" ? Trim(answer.Value) : ""
    }

    ; 야간 근무 시각(09:00 이전)이면 기준일 다음 날짜를 쓴다.
    _ShiftDate(time, isDay) {
        if !isDay && (SubStr(time, 1, 2) + 0) <= 9
            return FormatTime(DateAdd(this.targetDate, 1, "Days"), "yyyy-MM-dd")
        return this.gijund
    }

    _SafetyEducationText() {
        days := ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
        wday := FormatTime(this.targetDate, "WDay") + 0
        dayKey := days[wday]
        if (this.data.Has("safetyEdu") && this.data["safetyEdu"].Has(dayKey) && this.data["safetyEdu"][dayKey] != "")
            return this.data["safetyEdu"][dayKey]
        fallbackContents := ["안전 확보 요강 및 기타 작업에 필요한 사항 등", "안전보건 11대 수칙", "전기원 안전수칙", "일반전기작업 안전수칙", "시설물 안전점검 수칙",
            "작업장 내 정리 정돈 안전 수칙", "사다리 작업 및 정전작업 요령"]
        return fallbackContents[wday]
    }

    ; 일지 생성: 결재구분·결재자만 입력한다. 기본정보저장은 사람이 확인 후 누른다.
    _DomCreate() {
        approver := this.workers.approver
        if !approver {
            LogDebug("[오류] 분소장(승인자)가 설정되지 않음")
            WorkLogProgress.Close()
            MsgBox("설정 -> 작업자 메뉴에서 분소장을 지정 후 시작해 주세요")
            return false
        }
        nightMaker := this.workers.nightMaker
        nightChecker := this.workers.nightChecker
        if (nightMaker = "" || nightChecker = "")
            WorkLogProgress.Close()
        if (nightMaker = "")
            nightMaker := this._AskName("야간 작성자 성함")
        if (nightChecker = "")
            nightChecker := this._AskName("야간 검토자 성함")
        if (nightMaker = "" || nightChecker = "")
            return false

        f := WorkLogForm.Create
        dept := Map("frame", "", "id", f["dept"])
        job := WorkLogJob("create", "일지 생성", this.gijund)
        job.Select("결재구분", f["gyeljae"], "교대")
        job.Person("주간 검토자", "", f["dayChecker"], this.workers.firstWorker, dept, , true)
        job.Person("주간 승인자", "", f["dayApprover"], approver, dept, , true)
        job.Person("야간 작성자", "", f["nightMaker"], nightMaker, dept, , true)
        job.Person("야간 검토자", "", f["nightChecker"], nightChecker, dept, , true)
        job.Person("야간 승인자", "", f["nightApprover"], approver, dept, , true)
        return this._RunJob(job.Build(), "일지 생성") ? true : false
    }

    ; 인원현황: 분소인원을 불러온다. 불러오기만으로는 변경 표시가 켜지지 않아 직접 켠다(저장 확인용).
    _DomPerson() {
        p := WorkLogForm.Person
        job := WorkLogJob("person", "인원현황", this.gijund).Menu("person")
        job.Click("분소인원 불러오기", p["load"]).WaitRows("분소인원 목록", p["table"], 2).MarkEdited()
        job.Save(p["save"], this.autoSave, "인원현황 저장")
        return this._RunJob(job.Build(), "인원현황") ? true : false
    }

    _DomGeneral() {
        uid := ConfigManager.GetCurrentUserID()
        userRoot := ConfigManager.GetUserRoot(uid)
        presetList := []
        if (userRoot.Has("dailyLogDefaults") && userRoot["dailyLogDefaults"].Has("generalWork")) {
            for preset in userRoot["dailyLogDefaults"]["generalWork"] {
                if (preset.Has("workType") && InStr(this.workers.schedule, preset["workType"]))
                    presetList.Push(preset)
            }
        }
        isDay := InStr(this.workers.schedule, "주간") ? true : false
        g := WorkLogForm.General
        job := WorkLogJob("general", "일반업무", this.gijund).Menu("general")

        ; 인수인계: 주간은 1행, 야간은 2행
        h := g["handover"]
        job.Row("handover", "인수인계", h["table"], Map("index", isDay ? 1 : 2, "addButton", h["add"]))
        job.Set("인계자", WorkLogCell("handover", h["giver"]), this.workers.firstWorker)
        job.Set("인수자", WorkLogCell("handover", h["taker"]), this.workers.handover)
        job.Set("지시사항", WorkLogCell("handover", h["note"]), "특이사항 없음.")

        ; 일반업무 프리셋: 같은 내용의 행 → 빈 행 → 새 행 순서로 쓴다(다시 실행해도 행이 늘지 않게).
        w := g["work"]
        qty := this.workers.workersArray.Length
        for i, preset in presetList {
            key := "work" i
            label := "일반업무 " i
            content := preset.Has("content") ? preset["content"] : ""
            options := Map("addButton", w["add"], "emptyName", w["content"])
            if (content != "")
                options["match"] := Map(w["content"], content)
            job.Row(key, label, w["table"], options)
            category := preset.Has("category") ? preset["category"] : ""
            if isDay {
                if (category != "" && category != "전체")
                    job.Select(label " 구분", WorkLogCell(key, w["category"]), category)
            } else {
                job.Select(label " 구분", WorkLogCell(key, w["category"]), category != "" ? category : "점검업무")
            }
            if (content != "")
                job.Set(label " 내용", WorkLogCell(key, w["content"]), content)
            if preset.Has("manager")
                job.Set(label " 책임자", WorkLogCell(key, w["manager"]), preset["manager"])
            job.Set(label " 인원", WorkLogCell(key, w["qty"]), qty)
            if preset.Has("start") {
                job.Set(label " 시작일", WorkLogCell(key, w["startDay"]), this._ShiftDate(preset["start"], isDay))
                job.Set(label " 시작시간", WorkLogCell(key, w["startTime"]), preset["start"])
            }
            if preset.Has("end") {
                job.Set(label " 종료일", WorkLogCell(key, w["endDay"]), this._ShiftDate(preset["end"], isDay))
                job.Set(label " 종료시간", WorkLogCell(key, w["endTime"]), preset["end"])
            }
        }

        ; 점검표 불러오기(주간): 안전의날(금요일)/안전점검의날(4일), 에너지절약, 안전보건 11대 수칙, 작업 전 업무적합성
        if isDay {
            c := g["checklists"]
            if (SubStr(this.targetDate, 7, 2) = "04" || FormatTime(this.targetDate, "WDay") = 6)
                job.Click("안전의날 점검표 불러오기", c["safetyDay"])
            job.Click("에너지절약 점검표 불러오기", c["energy"])
            job.Click("안전보건 11대 수칙 불러오기", c["rules11"])
            job.Click("작업 전 업무적합성 불러오기", c["fitness"])
        }

        ; 작업 전 교육
        e := g["edu"]
        eduStart := isDay ? "09:00" : "18:00"
        eduEnd := isDay ? "09:10" : "18:10"
        job.Row("edu", "작업 전 교육", e["table"], Map("addButton", e["add"], "emptyName", e["course"],
            "match", Map(e["course"], "작업 전 안전교육", e["start"], eduStart)))
        job.Set("교육과정", WorkLogCell("edu", e["course"]), "작업 전 안전교육")
        job.Set("교육일", WorkLogCell("edu", e["day"]), this.gijund)
        job.Set("강사", WorkLogCell("edu", e["tutor"]), this.workers.tutor)
        job.Set("교육 시작시간", WorkLogCell("edu", e["start"]), eduStart)
        job.Set("교육 종료시간", WorkLogCell("edu", e["end"]), eduEnd)
        job.Set("교육 대상", WorkLogCell("edu", e["target"]), this.workers.TotalCnt)
        job.Set("교육 참석", WorkLogCell("edu", e["attend"]), this.workers.attendCnt)
        if this.workers.absentCnt
            job.Set("교육 불참", WorkLogCell("edu", e["absent"]), this.workers.absentCnt)
        job.Set("불참 사유", WorkLogCell("edu", e["reason"]), this.workers.getReasons())
        job.Set("교육 내용", WorkLogCell("edu", e["content"]), this._SafetyEducationText())

        ; 기타사항 음주검사(주간)
        chkDrink := this.data.Has("chkDrinkDetect") ? this.data["chkDrinkDetect"] : false
        if (isDay && chkDrink) {
            job.Row("etc", "기타사항", g["etc"]["table"], Map("index", 1))
            job.Set("음주 검사", WorkLogCell("etc", g["etc"]["content"]), "주간 근무자 음주관련 검사 실시 : 1. 검사시행자 : " this.workers.tutor
                . " 2. 시간 : 09:10 3. 대상자 : " this.workers.tutor ", " this.workers.drinkAttendees " 4. 검사결과 : 이상없음")
        }

        job.Save(g["save"], this.autoSave, "일반업무 저장")
        return this._RunJob(job.Build(), "일반업무") ? true : false
    }

    _DomSafety() {
        safetyList := this.data.Has("safetyList") ? this.data["safetyList"] : []
        s := WorkLogForm.Safety
        wk := s["work"]
        job := WorkLogJob("safety", "안전관리", this.gijund).Menu("safety")
        added := 0
        for idx, item in safetyList {
            startStr := item.Has("start") ? item["start"] : ""
            endStr := item.Has("end") ? item["end"] : ""
            if (startStr = "" || endStr = "")
                continue
            ; 시작 시각으로 시간대 표를 고른다: 오전 tb1, 오후 tb2, 저녁 tb3, 새벽 tb4
            startHour := Number(SubStr(startStr, 9, 2))
            count := startHour < 8 ? 4 : startHour < 12 ? 1 : startHour < 18 ? 2 : 3
            key := "safe" idx
            label := "안전관리 " idx
            job.Row(key, label, "tb" count, Map("index", 1))
            job.Set(label " 작업내용", WorkLogCell(key, wk["content"]), item.Has("content") ? item["content"] : "")
            job.Set(label " 시작일", WorkLogCell(key, wk["startDay"]), SubStr(startStr, 1, 4) "-" SubStr(startStr, 5, 2) "-" SubStr(startStr, 7, 2))
            job.Set(label " 시작시간", WorkLogCell(key, wk["startTime"]), SubStr(startStr, 9, 2) ":" SubStr(startStr, 11, 2))
            job.Set(label " 종료일", WorkLogCell(key, wk["endDay"]), SubStr(endStr, 1, 4) "-" SubStr(endStr, 5, 2) "-" SubStr(endStr, 7, 2))
            job.Set(label " 종료시간", WorkLogCell(key, wk["endTime"]), SubStr(endStr, 9, 2) ":" SubStr(endStr, 11, 2))
            job.Set(label " 작업책임자", WorkLogCell(key, wk["officer"]), this.workers.firstWorker)
            job.Set(label " 작업자", WorkLogCell(key, wk["worker"]), this.workers.workers)
            job.Click(label " 점검표 불러오기", "btnOpen" count)
            ; 일상점검(새벽 제외): 6·9·10·11행은 N/A
            if (count != 4) {
                job.WaitRows(label " 점검표", "tbs" count, s["check"]["rows"])
                for n in [6, 9, 10, 11] {
                    checkKey := key "_check" n
                    job.Row(checkKey, label " 점검 " n "행", "tbs" count, Map("index", n))
                    job.SelectValue(label " 점검 " n "행", Map("row", checkKey, "name", s["check"]["select"], "deferred", JSON.true), "N/A")
                }
            }
            added += 1
        }
        if !added
            return true
        job.Save(s["save"], this.autoSave, "안전관리 저장")
        return this._RunJob(job.Build(), "안전관리") ? true : false
    }

    _DomDriving() {
        d := WorkLogForm.Driving
        drivers := this.workers.drivers
        if !drivers.Length {
            LogDebug("[일지DOM] 운전원이 지정되지 않아 운전적합성 생략")
            WorkLogProgress.Close()
            MsgBox("운전원(정/부)이 지정되지 않아 운전적합성 입력을 건너뜁니다.", "업무일지", "Iconi 262144")
            return true
        }
        chkTime := this.data.Has("drivingTime") ? this.data["drivingTime"] : "18:10"
        checker := this.data.Has("drivingChecker") ? this.data["drivingChecker"] : ""
        if (checker = "" && drivers.Length = 1)
            checker := this.workers.driverChker
        ; 검사자: 지정 검사자가 있으면 그 사람, 없으면 운전원끼리 서로 검사한다(기존 방식).
        testers := [checker != "" ? checker : (drivers.Length >= 2 ? drivers[2] : ""), checker != "" ? checker : drivers[1]]

        job := WorkLogJob("driving", "운전적합성", this.gijund).Menu("driving")
        ; 사람 검색 부서는 일지 생성과 같은 창 최상위 부서(I_STEXT)를 쓴다.
        dept := Map("frame", "", "id", WorkLogForm.Create["dept"])
        loop Min(drivers.Length, 2) {
            n := A_Index
            key := "driver" n
            label := "운전자 " n
            job.Row(key, label, d["table"], Map("addButton", d["add"], "emptyName", d["subject"][2], "match", Map(d["subject"][2], drivers[n])))
            job.Person(label " 피검사자", Map("row", key), d["subject"], drivers[n], dept)
            job.Set(label " 점검일", WorkLogCell(key, d["day"]), this.gijund)
            job.Set(label " 점검시간", WorkLogCell(key, d["time"]), chkTime)
            job.SelectAll(label " 적합 항목", key, d["check"], "OK")
            job.SelectAll(label " 종합 판정", key, d["suit"], "OK")
            job.Person(label " 검사자", Map("row", key), d["tester"], testers[n], dept, [Map("name", d["testerJob"], "field", "STEXT1")])
        }
        job.Save(d["save"], this.autoSave, "운전적합성 저장")
        return this._RunJob(job.Build(), "운전적합성") ? true : false
    }

    EnsureReady(type) {
        ; Run()에서 확정한 근무 기준일을 브라우저 준비와 팝업 탐색까지 전달합니다.
        this.cUIA := WebAutoLogin.EnsureReady(type, this.targetDate)
        if (!this.cUIA) {
            return false
        }
        return true
    }

    CreateLog() {

        if this.workers.approver
            approver := this.workers.approver
        else {
            LogDebug("[오류] 분소장(승인자)가 설정되지 않음")
            MsgBox "설정 -> 작업자 메뉴에서 분소장을 지정 후 시작해 주세요"
            return false
        }

        nightMaker := this.workers.nightMaker ? this.workers.nightMaker : InputBox("야간 작성자 성함")
        nightChecker := this.workers.nightChecker ? this.workers.nightChecker : InputBox("야간 승인자 성함")

        ;일근/교대 선택
        SetMacroStep("일지 생성 > 일근/교대 선택")
        comboBox := this.cUIA.WaitElement({ AutomationId: "I_GYELJAE" }, 3000)
        comboBox.expand()
        Sleep 50
        comboBox.WaitElement({ Name: "교대" }, 3000).invoke()
        Sleep 100
        comboBox.collapse()

        ;검토자
        SetMacroStep("일지 생성 > 주간 검토자·승인자 지정")
        주간 := this.cUIA.WaitElement({ AutomationId: "pernrView1" }, 3000)
        if 주간.WaitElement({ AutomationId: "I_PERNR12_TEXT" }).value != this.workers.firstWorker {
            주간.WaitElement({ Type: "Image", Name: "검토자" }).Invoke()
            lensInput(this.cUIA.browserID, , this.workers.firstWorker)	;부서, 이름 검색 후 클릭
        }

        ;승인자
        WinWaitActive(this.cUIA.browserID)
        if 주간.WaitElement({ AutomationId: "I_PERNR13_TEXT" }).value != approver {
            주간.WaitElement({ Type: "Image", Name: "승인자" }).Invoke()
            lensInput(this.cUIA.browserID, , approver)
        }

        ;야간
        SetMacroStep("일지 생성 > 야간 작성자·검토자·승인자 지정")
        야간 := this.cUIA.WaitElement({ AutomationId: "pernrView2" })
        ;작성자
        WinWaitActive(this.cUIA.browserID)
        야간.WaitElement({ Type: "Image", Name: "작성자" }).Invoke()
        lensInput(this.cUIA.browserID, , nightMaker)

        ;검토자
        WinWaitActive(this.cUIA.browserID)
        야간.WaitElement({ Type: "Image", Name: "검토자" }).Invoke()
        lensInput(this.cUIA.browserID, , nightChecker)

        ;승인자
        WinWaitActive(this.cUIA.browserID)
        if 야간.WaitElement({ AutomationId: "I_PERNR23_TEXT" }).value != approver {
            야간.WaitElement({ Type: "Image", Name: "승인자" }).Invoke()
            lensInput(this.cUIA.browserID, , approver)
        }

        if MsgBox("기본정보저장을 하시겠습니까?", , "Y/N icon?") == "Yes" {
            SetMacroStep("일지 생성 > 기본정보저장")
            this.cUIA.FindElement({ LocalizedType: "링크", Name: "기본정보저장" }).Invoke()
            sleep 1000

            this.cUIA.WaitElement({ AutomationId: "btnOpn" }, 3000).Invoke()
            table := this.cUIA.FindElement({ AutomationId: "tb_person" })
            table.WaitElement({ Name: approver }, 3000) ;approver
            Sleep 250

            this.cUIA.FindElement({ AutomationId: "btnSave" }).Invoke()
            this.cUIA.WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()
            this.cUIA.WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()
        }
        else
            return false
    }

    GeneralWork() {
        uid := ConfigManager.GetCurrentUserID()
        userRoot := ConfigManager.GetUserRoot(uid)

        presetList := []
        if (userRoot.Has("dailyLogDefaults") && userRoot["dailyLogDefaults"].Has("generalWork")) {
            for preset in userRoot["dailyLogDefaults"]["generalWork"] {
                if (preset.Has("workType") && InStr(this.workers.schedule, preset["workType"])) {
                    presetList.Push(preset)
                }
            }
        }
        presetCount := presetList.Length

        days := ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
        dayKey := days[A_WDay]
        safeEduContent := ""
        if (this.data.Has("safetyEdu") && this.data["safetyEdu"].Has(dayKey) && this.data["safetyEdu"][dayKey] != "") {
            safeEduContent := this.data["safetyEdu"][dayKey]
        } else {
            ; Fallback defaults if config is missing
            fallbackContents := ["안전 확보 요강 및 기타 작업에 필요한 사항 등", "안전보건 11대 수칙", "전기원 안전수칙", "일반전기작업 안전수칙", "시설물 안전점검 수칙",
                "작업장 내 정리 정돈 안전 수칙", "사다리 작업 및 정전작업 요령"]
            safeEduContent := fallbackContents[A_WDay]
        }

        SetMacroStep("일반업무 > 메뉴 진입")
        menuClick(this.cUIA, "일반업무")							;메뉴진입

        ;주간
        if InStr(this.workers.schedule, "주간") {
            ;인수인계
            SetMacroStep("일반업무 > 주간 인수인계")
            table := this.cUIA.WaitElement({ AutomationId: "tb1" }, 2000)
            Sleep 250
            table.FindElement({ AutomationId: "I_INGYEP" }).value := this.workers.firstworker
            table.FindElement({ AutomationId: "I_INSUP" }).value := this.workers.handover
            table.FindElement({ AutomationId: "I_ITEXT" }).value := "특이사항 없음."

            ;일반업무
            SetMacroStep("일반업무 > 주간 일반업무 프리셋 입력")
            if (presetCount > 0) {
                loop presetCount - 1 { ;프리셋 항목 수 - 1 개 만큼 '추가' 클릭
                    this.cUIA.FindElement({ AutomationId: "btnAdd10" }).Invoke()
                    Sleep 100
                }
                Sleep 250

                table := this.cUIA.FindElement({ AutomationId: "tb10" })
                rows := table.FindAll({ LocalizedType: "행" })
                loop presetCount { ;프리셋 항목 수 만큼 루프
                    row := rows[A_Index + 1]
                    preset := presetList[A_Index]

                    ;점검항목
                    if preset.Has("category") and preset["category"] != "전체" {
                        comboBox := row.WaitElement({ AutomationId: "I_WGUBUN", mm: 1 }, 50)
                        comboBox.expand()
                        Sleep 50
                        comboBox.WaitElement({ Name: preset.Has("category") ? preset["category"] : "점검업무" }, 3000).invoke()
                        Sleep 100
                        comboBox.collapse()
                    }

                    if preset.Has("content")
                        row.WaitElement({ AutomationId: "I_WTEXT", mm: 1 }, 50).value := preset["content"]
                    if preset.Has("manager")
                        row.WaitElement({ AutomationId: "I_WSARAM", mm: 1 }, 50).value := preset["manager"]

                    row.WaitElement({ AutomationId: "I_WQTY", mm: 1 }, 50).value := this.workers.workersArray.length

                    if preset.Has("start") {
                        row.WaitElement({ AutomationId: "I_STARTDAY", mm: 1 }, 50).value := FormatTime(, "yyyy-MM-dd")   ;시작날짜
                        row.WaitElement({ AutomationId: "I_STARTTIME", mm: 1 }, 50).value := preset["start"]   ;시작시간
                    }

                    if preset.Has("end") {
                        row.WaitElement({ AutomationId: "I_ENDDAY", mm: 1 }, 50).value := FormatTime(, "yyyy-MM-dd")   ;종료날짜
                        row.WaitElement([{ AutomationId: "I_EDTIME", mm: 1 }, { AutomationId: "I_ENDTIME", mm: 1 }], 50
                        ).value := preset["end"]   ;종료시간
                    }
                }
            }

            ;안전의날(매주금요일)/안전점검의날(매월4일)
            SetMacroStep("일반업무 > 점검표 불러오기")
            if A_DD == 4 or A_DDD == "금" {
                this.cUIA.FindElement({ AutomationId: "btnOpen_05" }).Invoke()
            }
            this.cUIA.FindElement({ AutomationId: "btnOpen_06" }).Invoke()	;에너지절약 점검표
            this.cUIA.FindElement({ AutomationId: "btnOpen_07" }).Invoke()	;안전보건 11대 수칙
            this.cUIA.FindElement({ AutomationId: "btnOpen_11" }).Invoke()	;작업 전 업무적합성 검사

            ;교육사항
            SetMacroStep("일반업무 > 교육사항 행 찾기")
            table := this.cUIA.FindElement({ AutomationId: "tb7" })
            n := 1
            row := table.Findall({ LocalizedType: "행" })[n + 1]
        }
        else {
            ;인수인계
            SetMacroStep("일반업무 > 야간 인수인계")
            table := this.cUIA.WaitElement({ AutomationId: "tb1" }, 2000)
            Sleep 250
            try
                table.FindAll({ AutomationId: "I_INGYEP" })[2].value := this.workers.firstworker
            catch {
                this.cUIA.WaitElement({ AutomationId: "btnAdd1" }, 2000).Invoke()
                Sleep 250
                table.FindAll({ AutomationId: "I_INGYEP" })[2].value := this.workers.firstworker
            }
            table.FindAll({ AutomationId: "I_INSUP" })[2].value := this.workers.handover
            table.FindAll({ AutomationId: "I_ITEXT" })[2].value := "특이사항 없음."

            ;일반업무
            SetMacroStep("일반업무 > 야간 일반업무 프리셋 입력")
            if (presetCount > 0) {
                loop presetCount { ;프리셋 항목 수 만큼 '추가' 클릭
                    this.cUIA.FindElement({ AutomationId: "btnAdd10" }).Invoke()
                    Sleep 100
                }
                table := this.cUIA.FindElement({ AutomationId: "tb10" })
                rows := table.FindAll({ LocalizedType: "행" })
                loop presetCount {  ;프리셋 항목수 만큼 루프
                    n := rows.Length - presetCount + A_Index - 1
                    row := rows[n + 1]
                    preset := presetList[A_Index]

                    ;점검항목
                    comboBox := row.WaitElement({ AutomationId: "I_WGUBUN", mm: 1 }, 50)
                    comboBox.expand()
                    Sleep 50
                    comboBox.WaitElement({ Name: preset.Has("category") ? preset["category"] : "점검업무" }, 3000).invoke()
                    Sleep 100
                    comboBox.collapse()

                    if preset.Has("content")
                        row.WaitElement({ AutomationId: "I_WTEXT", mm: 1 }, 50).value := preset["content"]
                    if preset.Has("manager")
                        row.WaitElement({ AutomationId: "I_WSARAM", mm: 1 }, 50).value := preset["manager"]

                    row.WaitElement({ AutomationId: "I_WQTY", mm: 1 }, 50).value := this.workers.workersArray.length

                    if preset.Has("start") {

                        if (SubStr(preset["start"], 1, 2) + 0) <= 9
                            startDay := FormatTime(DateAdd(A_Now, 1, "Days"), "yyyy-MM-dd")
                        else
                            startDay := FormatTime(, "yyyy-MM-dd")

                        row.WaitElement({ AutomationId: "I_STARTDAY", mm: 1 }, 50).value := startDay   ;시작날짜
                        row.WaitElement({ AutomationId: "I_STARTTIME", mm: 1 }, 50).value := preset["start"]   ;시작시간
                    }

                    if preset.Has("end") {

                        if (SubStr(preset["end"], 1, 2) + 0) <= 9
                            endDay := FormatTime(DateAdd(A_Now, 1, "Days"), "yyyy-MM-dd")
                        else
                            endDay := FormatTime(, "yyyy-MM-dd")

                        row.WaitElement({ AutomationId: "I_ENDDAY", mm: 1 }, 50).value := endDay   ;종료날짜
                        row.WaitElement([{ AutomationId: "I_EDTIME", mm: 1 }, { AutomationId: "I_ENDTIME", mm: 1 }], 50
                        ).value := preset["end"]   ;종료시간
                    }
                }
            }

            ;교육사항
            SetMacroStep("일반업무 > 교육사항 행 추가")
            this.cUIA.FindElement({ AutomationId: "btnAdd7" }).Invoke()
            sleep 250
            rows := this.cUIA.FindElement({ AutomationId: "tb7" }).Findall({ LocalizedType: "행" })
            n := rows.Length - 1
            row := rows[n + 1]
        }

        ;작업 전 교육 내용
        SetMacroStep("일반업무 > 작업 전 교육 내용 입력")
        row.WaitElement({ AutomationId: "I_EDUCASE", mm: 1 }, 50).value := "작업 전 안전교육"
        row.WaitElement({ AutomationId: "I_EDUDAY", mm: 1 }, 50).value := FormatTime(, "yyyy-MM-dd")
        row.WaitElement({ AutomationId: "I_EDUSARAM", mm: 1 }, 50).value := this.workers.tutor
        row.WaitElement({ AutomationId: "I_STTIME", mm: 1 }, 50).value := InStr(this.workers.schedule, "주간") ?
            "09:00" :
            "18:00"
        row.WaitElement([{ AutomationId: "I_EDTIME", mm: 1 }, { AutomationId: "I_ENDTIME", mm: 1 }], 50).value := InStr(
            this.workers.schedule, "주간") ?
            "09:10" :
            "18:10"
        row.WaitElement({ AutomationId: "I_DAESANG", mm: 1 }, 50).value := this.workers.TotalCnt
        row.WaitElement({ AutomationId: "I_ATTQTY", mm: 1 }, 50).value := this.workers.attendCnt
        if this.workers.absentCnt
            row.WaitElement({ AutomationId: "I_NTATTQTY", mm: 1 }, 50).value := this.workers.absentCnt
        row.WaitElement({ AutomationId: "I_SAYU", mm: 1 }, 50).value := this.workers.getReasons()
        row.WaitElement({ AutomationId: "I_NAEYONG", mm: 1 }, 50).value := safeEduContent

        ;기타사항 음주
        chkDrink := this.data.Has("chkDrinkDetect") ? this.data["chkDrinkDetect"] : false
        if InStr(this.workers.schedule, "주간") && chkDrink {
            ;기타사항 한줄 추가 - 필요시 주석 해제
            ;this.cUIA.FindElement({ AutomationId: "btnAdd8" }).Invoke()
            ;Sleep 250

            ;교정 여부
            SetMacroStep("일반업무 > 기타사항 음주검사 입력")
            chkCalib := this.data.Has("chkDrinkDetectorCalibration") ? this.data["chkDrinkDetectorCalibration"] : false
            drinkDetector := chkCalib ? "음주육안검사" : "음주감지기"

            table := this.cUIA.WaitElement({ AutomationId: "tb8" })
            rows := this.cUIA.FindElement({ AutomationId: "tb8" }).Findall({ LocalizedType: "행" })

            ;첫째줄
            ;row[1].WaitElement({ AutomationId: "I_NAEYONG", mm: 1 }).value := "음주측정 : 검사시행자(" this.workers.tutor "), 일시(" A_YYYY "." A_MM "." A_DD " 09:10), 대상자(" this
            ;.workers.drinkAttendees ") - " drinkDetector ", 정상"
            rows[2].WaitElement({ AutomationId: "I_NAEYONG", mm: 1 }, 50).value := "주간 근무자 음주관련 검사 실시 : 1. 검사시행자 : " this.workers.tutor " 2. 시간 : 09:10 3. 대상자 : " this.workers.tutor ", " this.workers.drinkAttendees " 4. 검사결과 : 이상없음"
            ;둘째줄 - 필요 시 주석 해제
            ;table.FindAll({ AutomationId: "I_NAEYONG" })[2].value := "음주측정 : 검사시행자(" this.workers.secondChecker "), 일시(" A_YYYY "." A_MM "." A_DD " 09:10), 대상자(" this.workers.tutor ") - " drinkDetector ", 정상"
        }

        ;저장
        SetMacroStep("일반업무 > 저장")
        this.cUIA.FindElement({ AutomationId: "btnSave" }).Invoke()
        this.cUIA.WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()
        this.cUIA.WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()
    }

    SafeManage() {
        ; 데이터 소스: this.data["safetyList"] (가정)
        ; 구조: [{content: "", start: "", end: "", confirm: []}, ...]
        safetyList := this.data.Has("safetyList") ? this.data["safetyList"] : []

        if (safetyList.Length == 0)
            return

        SetMacroStep("안전관리 > 메뉴 진입")
        menuClick(this.cUIA, "안전관리")							;메뉴진입

        ; 안전관리 탭 ID가 tb1, tb2, tb3, tb4임.
        ; loop 대신 safetyList를 순회하며 입력.

        for idx, item in safetyList {
            startStr := item.Has("start") ? item["start"] : ""
            endStr := item.Has("end") ? item["end"] : ""
            content := item.Has("content") ? item["content"] : ""
            confirm := item.Has("confirm") ? item["confirm"] : "allOK"

            if (startStr == "" || endStr == "")
                continue

            startHour := Number(SubStr(startStr, 9, 2))
            if startHour < 8
                count := 4				;새벽
            else if startHour < 12
                count := 1				;오전
            else if startHour < 18
                count := 2				;오후
            else
                count := 3				;저녁

            ; 해당 시간대 테이블 찾기
            SetMacroStep("안전관리 > " idx "번째 작업 입력(시간대 tb" count ")")
            table := this.cUIA.WaitElement({ AutomationId: "tb" count }, 2000)

            ;작업내용
            table.FindElement({ AutomationId: "I_ORTEXT" }).value := content
            ;시작일
            table.FindElement({ AutomationId: "I_STARTDAY" count }).value := SubStr(startStr, 1, 4) "-" SubStr(
                startStr,
                5, 2) "-" SubStr(startStr, 7, 2)
            ;시작시간
            table.FindElement({ AutomationId: "I_STARTTIME" count }).value := SubStr(startStr, 9, 2) ":" SubStr(
                startStr, 11, 2)
            ;종료일
            table.FindElement({ AutomationId: "I_ENDDAY" count }).value := SubStr(endStr, 1, 4) "-" SubStr(endStr,
                5, 2
            ) "-" SubStr(endStr, 7, 2)
            ;종료시간
            table.FindElement({ AutomationId: "I_ENDTIME" count }).value := SubStr(endStr, 9, 2) ":" SubStr(endStr,
                11,
                2)
            ;책임자
            table.FindElement({ AutomationId: "I_OFFICER" }).value := this.workers.firstWorker
            ;작업자
            table.FindElement({ AutomationId: "I_WORKER" }).value := this.workers.workers
            ;불러오기
            table.FindElement({ AutomationId: "btnOpen" count }).Invoke()
            Sleep 250

            ;일상점검 시 (새벽시간대 제외)
            if count != 4 {
                SetMacroStep("안전관리 > " idx "번째 일상점검 N/A 지정")
                rows := this.cUIA.WaitElement({ AutomationId: "tbs" count }, 2000).Findall({ LocalizedType: "행" })
                ; (6,9,10,11행은 N/A)
                NA := [6, 9, 10, 11]

                loop 4 {

                    ;rows[NA[A_Index] + 1].WaitElement({ AutomationId: "I_DAYCHECK" }, 100).setFocus()
                    ;this.cUIA.send("{up 2}")

                    ;콤보박스 직접제어 개선버전
                    comboBox := rows[NA[A_Index] + 1].WaitElement({ AutomationId: "I_DAYCHECK" }, 100)
                    comboBox.expand()
                    Sleep 75
                    comboBox.WaitElement({ Name: "N/A" }, 3000).invoke()
                    Sleep 125
                    comboBox.collapse()
                    Sleep 50
                }
            }
        }

        SetMacroStep("안전관리 > 저장")
        this.cUIA.FindElement({ AutomationId: "btnSave" }).Invoke()
        this.cUIA.WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()

    }

    DrivingCheck() {
        chkTime := this.data.Has("drivingTime") ? this.data["drivingTime"] : "18:10"
        chker := this.data.Has("drivingChecker") ? this.data["drivingChecker"] : ""

        ; 운전자 정보는 workers 객체에서 가져옴 (생성자에서 drivers 리스트로 초기화됨)
        drivers := this.workers.drivers

        thisID := WinExist("A")
        SetMacroStep("운전적합성 > 메뉴 진입")
        menuClick(this.cUIA, "운전적합성 점검표")			;메뉴진입
        SetMacroStep("운전적합성 > 피검사자·검사자 지정")

        ; 로컬 함수 정의 (thisID 사용 불가하므로 직접 호출)
        ; elementFuncScript는 외부 함수이므로 그대로 사용 가능하나 thisID 참조 주의
        ; 여기선 JS 호출이 필요함.

        this.cUIA.WaitElement({ Type: "Image", Name: "피검사자" }).Invoke()
        lensInput(thisID, , drivers[1])

        ;검사자 지정여부
        this.cUIA.WaitElement({ Type: "Image", Name: "검사자" }).Invoke()
        if chker or drivers.Length == 1
            lensInput(thisID, , chker)				;검사자 입력
        else
            lensInput(thisID, , drivers[2])			;운전자2 입력

        if drivers.Length == 2 {					;운전자2가 있을 때
            this.cUIA.WaitElement({ AutomationId: "btnAdd1" }).Invoke()
            sleep 250

            this.cUIA.Findall({ Type: "Image", Name: "피검사자" })[2].Invoke()
            lensInput(thisID, , drivers[2])				;운전자2 입력

            this.cUIA.Findall({ Type: "Image", Name: "검사자" })[2].Invoke()
            if chker
                lensInput(thisID, , chker)				;검사자 입력
            else
                lensInput(thisID, , drivers[1])			;운전자1입력
        }

        loop drivers.Length {
            n := A_Index
            SetMacroStep("운전적합성 > " n "번째 운전자 점검 입력")
            ;날짜
            this.cUIA.WaitElement({ AutomationId: "I_ZCHECK_DAY" n }, 100).value := FormatTime(, "yyyy-MM-dd")
            ;시간
            this.cUIA.WaitElement({ AutomationId: "I_ZCHECK_TIME" n }, 100).value := chkTime

            ;적합 x8
            loop 7 {
                this.cUIA.WaitElement({ AutomationId: "I_ZCHECK_" A_Index "00" n }, 100).setFocus()
                this.cUIA.send("{PgDn}")
            }
            this.cUIA.WaitElement({ AutomationId: "I_ZSUIT" n }, 100).setFocus()
            this.cUIA.send("{PgDn}")

        }
        Sleep 250

        ;저장
        SetMacroStep("운전적합성 > 저장")
        this.cUIA.FindElement({ AutomationId: "btnSave" }).Invoke()
        this.cUIA.WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()
    }

}

; 확인 상자(MsgBox)를 주 모니터 작업 영역의 오른쪽 아래로 옮긴다.
; 메시지 상자를 주 모니터 작업 영역 가운데로 옮긴다.
; 숨은 창에서 띄운 MsgBox는 Windows가 마우스 근처·화면 구석에 놓기도 하므로 직접 맞춘다.
MoveMsgBoxToCenter(title) {
    if !WinWait(title " ahk_class #32770", , 2)
        return
    try {
        WinGetPos(, , &width, &height)
        MonitorGetWorkArea(MonitorGetPrimary(), &left, &top, &right, &bottom)
        WinMove(left + (right - left - width) // 2, top + (bottom - top - height) // 2)
    }
}

; 받침 유무에 맞는 조사(을/를 등)를 고른다.
WorkLogJosa(word, withFinal := "을", withoutFinal := "를") {
    code := Ord(SubStr(word, -1))
    if (code >= 0xAC00 && code <= 0xD7A3)
        return Mod(code - 0xAC00, 28) ? withFinal : withoutFinal
    return withFinal
}

; 업무일지 매크로 진행 표시: 화면 아래 가운데에 지금 하는 일과 경과 시간을 보여 준다(포커스를 가져가지 않음).
; 포털 응답을 기다리는 동안에도 초가 올라가 멈춘 것처럼 보이지 않게 한다.
class WorkLogProgress {
    static gui := ""
    static text := ""
    static label := ""
    static start := 0
    static frame := 0
    static timer := ""

    static Show(label) {
        if !this.gui {
            g := Gui("+AlwaysOnTop -Caption +ToolWindow +Border +E0x08000000")
            g.BackColor := "1F3A5F"
            g.MarginX := 14, g.MarginY := 10
            g.SetFont("s10 cFFFFFF", "Malgun Gothic")
            this.text := g.Add("Text", "w600 h22", "")
            this.gui := g
            MonitorGetWorkArea(MonitorGetPrimary(), &left, &top, &right, &bottom)
            g.Show("NA AutoSize x" (left + (right - left - 630) // 2) " y" (bottom - 70))
            this.timer := ObjBindMethod(this, "_Tick")
            SetTimer(this.timer, 250)
        }
        this.label := label
        this.start := A_TickCount
        this._Tick()
    }

    static Close() {
        if this.timer
            SetTimer(this.timer, 0)
        this.timer := ""
        try this.gui.Destroy()
        this.gui := ""
    }

    static _Tick() {
        if !this.gui
            return
        this.frame := Mod(this.frame + 1, 4)
        spinner := ["◐", "◓", "◑", "◒"][this.frame + 1]
        try this.text.Value := spinner "  " this.label "  ·  " (A_TickCount - this.start) // 1000 "초"
    }
}
