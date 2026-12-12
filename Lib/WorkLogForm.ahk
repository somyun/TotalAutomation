#Requires AutoHotkey v2.0

; ==============================================================================
; 업무일지 화면 정의 (선언형)
; 통합포털 업무일지 창(WorkLogReg)의 메뉴·표·입력칸 이름을 한곳에 모았다.
; 포털 화면이 바뀌면 이 파일의 이름만 고치면 된다. 값을 넣는 순서와 규칙은 업무일지.ahk가 정한다.
; 2026-12-12 수집한 화면 구조 기준. 같은 표의 행마다 id가 달라(I_EDTIME_102 등) 행 안에서는 name으로 찾는다.
; ==============================================================================
class WorkLogForm {
    ; 저장 시 자동으로 '확인'해도 되는 확인창 문구. 그 밖의 확인창은 취소하고 보고한다.
    static AcceptConfirms := ["현재 내용으로 변경하시겠습니까?"]

    ; 행 번호(index)는 제목 줄을 뺀 데이터 행(입력칸이 있는 행) 기준으로 1부터 센다.
    ; 메뉴(상단 탭) 순서와 iframe. index는 상단 탭 순서(0부터).
    static Menus := Map(
        "person", Map("index", 0, "frame", "tab_frame0", "page", "WorkLogPerson", "title", "인원현황"),
        "general", Map("index", 1, "frame", "tab_frame1", "page", "WorkLogGeneral", "title", "일반업무"),
        "safety", Map("index", 5, "frame", "tab_frame5", "page", "WorkLogSafe", "title", "안전관리"),
        "driving", Map("index", 8, "frame", "tab_frame8", "page", "WorkLogDriveSuit", "title", "운전적합성")
    )

    ; 생성 화면(창 최상위). 사람 칸은 [사번 칸, 이름 칸].
    static Create := Map(
        "gyeljae", "I_GYELJAE",
        "dept", "I_STEXT",
        "dayChecker", ["I_PERNR12", "I_PERNR12_TEXT"],
        "dayApprover", ["I_PERNR13", "I_PERNR13_TEXT"],
        "nightMaker", ["I_PERNR21", "I_PERNR21_TEXT"],
        "nightChecker", ["I_PERNR22", "I_PERNR22_TEXT"],
        "nightApprover", ["I_PERNR23", "I_PERNR23_TEXT"],
        "saveBasic", "btnReg",
        "iljino", "I_ILJINO"
    )

    static Person := Map("load", "btnOpn", "table", "tb_person", "save", "btnSave")

    static General := Map(
        "save", "btnSave",
        "handover", Map("table", "tb1", "add", "btnAdd1", "giver", "I_INGYEP", "taker", "I_INSUP", "note", "I_ITEXT"),
        "work", Map("table", "tb10", "add", "btnAdd10", "category", "I_WGUBUN_10", "content", "I_WTEXT_10",
            "manager", "I_WSARAM_10", "qty", "I_WQTY_10", "startDay", "I_STARTDAY_10", "startTime", "I_STARTTIME_10",
            "endDay", "I_ENDDAY_10", "endTime", "I_ENDTIME_10"),
        "edu", Map("table", "tb7", "add", "btnAdd7", "course", "I_EDUCASE", "day", "I_EDUDAY", "tutor", "I_EDUSARAM",
            "start", "I_STTIME", "end", "I_ENDTIME", "target", "I_DAESANG", "attend", "I_ATTQTY", "absent", "I_NTATTQTY",
            "reason", "I_SAYU", "content", "I_NAEYONG"),
        "etc", Map("table", "tb8", "content", "I_NAEYONG"),
        "checklists", Map("safetyDay", "btnOpen_05", "energy", "btnOpen_06", "rules11", "btnOpen_07", "fitness", "btnOpen_11")
    )

    ; 안전관리: 시간대마다 작업표 tbN, 점검표 tbsN, 불러오기 btnOpenN (N=1~10)
    static Safety := Map(
        "save", "btnSave",
        "work", Map("content", "I_ORTEXT", "startDay", "I_STARTDAY", "startTime", "I_STARTTIME", "endDay", "I_ENDDAY",
            "endTime", "I_ENDTIME", "officer", "I_OFFICER", "worker", "I_WORKER"),
        "check", Map("select", "I_DAYCHECK", "rows", 12)
    )

    static Driving := Map(
        "save", "btnSave", "table", "tb1", "add", "btnAdd1", "dept", "I_ARBPLTEXT",
        "day", "I_ZCHECK_DAY", "time", "I_ZCHECK_TIME", "check", "I_ZCHECK", "suit", "I_ZSUIT",
        "subject", ["I_PERNR", "I_SMNAM"], "tester", ["I_TESTER", "I_TESTER_NM"], "testerJob", "I_JSARAM"
    )

    static TabNames() {
        names := Map()
        for _, menu in this.Menus
            names[String(menu["index"])] := menu["title"]
        return names
    }
}

; ==============================================================================
; 업무일지 입력 작업(job) 작성기
; 확장의 worklog-runner.js가 실행하는 형식으로 단계 목록을 만든다.
; ==============================================================================
class WorkLogJob {
    __New(section, title, gijund) {
        this.frame := ""
        this.job := Map(
            "section", section, "title", title, "gijund", gijund,
            "steps", [], "rows", Map(),
            "acceptConfirms", WorkLogForm.AcceptConfirms, "tabNames", WorkLogForm.TabNames()
        )
    }

    Menu(key) {
        menu := WorkLogForm.Menus[key]
        this.frame := menu["frame"]
        this.job["menu"] := menu["index"]
        this.job["frame"] := menu["frame"]
        this.job["page"] := menu["page"]
        this.job["checkUnsaved"] := JSON.true
        return this
    }

    ; 메뉴를 열지 않고 그 메뉴의 프레임만 대상으로 삼는다(저장 대기용).
    InFrame(key) {
        this.frame := WorkLogForm.Menus[key]["frame"]
        return this
    }

    ; 행 정의. options: index(고정 행) 또는 match(Map 이름→값)·emptyName(빈 행 판정 칸), add(행 추가 버튼)
    Row(key, label, table, options := "") {
        def := Map("frame", this.frame, "table", table, "label", label)
        if options is Map
            for name, value in options
                def[name] := value
        this.job["rows"][key] := def
        return this
    }

    Set(label, target, value, required := true) {
        return this._Push(Map("kind", "set", "label", label, "value", String(value)), target, required)
    }

    Select(label, target, text, required := true) {
        return this._Push(Map("kind", "select", "label", label, "text", String(text)), target, required)
    }

    SelectValue(label, target, value, required := true) {
        return this._Push(Map("kind", "select", "label", label, "optionValue", String(value)), target, required)
    }

    ; 행 안의 같은 name 칸을 모두 같은 값으로 선택한다(운전적합성 적합 항목 등).
    SelectAll(label, rowKey, name, value) {
        return this._Push(Map("kind", "select", "label", label, "optionValue", String(value), "all", JSON.true, "row", rowKey, "name", name), "", true)
    }

    ; 사람 지정: 검색 창과 같은 조회로 한 명만 일치할 때 사번·이름 칸(과 extra 칸)을 채운다.
    ; target: 행 안이면 Map("row", key), 창 최상위·프레임이면 ""; fields: [사번 칸, 이름 칸]
    Person(label, target, fields, name, dept, extra := "", skipSameText := false) {
        step := Map("kind", "person", "label", label, "person", String(name), "dept", dept)
        if (target is Map && target.Has("row")) {
            step["codeName"] := fields[1], step["textName"] := fields[2]
        } else {
            step["codeId"] := fields[1], step["textId"] := fields[2]
        }
        if extra is Array
            step["extra"] := extra
        if skipSameText
            step["skipSameText"] := JSON.true
        return this._Push(step, target is Map ? target : "", true)
    }

    Click(label, id, required := true) {
        return this._Push(Map("kind", "click", "label", label, "id", id), "", required)
    }

    WaitRows(label, table, minRows, required := true, timeout := 8000) {
        return this._Push(Map("kind", "waitRows", "label", label, "table", table, "minRows", minRows, "timeout", timeout), "", required)
    }

    ; pattern: 값이 이 정규식과 맞을 때까지 기다린다(예: 일지번호는 숫자만).
    WaitValue(label, id, timeout := 15000, pattern := "") {
        step := Map("kind", "waitValue", "label", label, "id", id, "timeout", timeout)
        if (pattern != "")
            step["pattern"] := pattern
        return this._Push(step, "", true)
    }

    ; 사람이 저장할 때까지 기다린다(passive 작업 전용).
    ; id가 있으면 그 칸 값이 pattern과 맞을 때, 없으면 현재 프레임 EDIT_CHK가 "N"이 될 때 저장된 것으로 본다.
    ; failAlerts 문구가 담긴 알림창이 뜨면 저장 실패로 끝낸다.
    WaitSaved(label, id := "", pattern := "", failAlerts := "", timeout := 45000) {
        step := Map("kind", "waitSaved", "label", label, "timeout", timeout)
        if (id != "")
            step["id"] := id
        if (pattern != "")
            step["pattern"] := pattern
        if failAlerts is Array
            step["failAlerts"] := failAlerts
        this.job["passive"] := JSON.true
        return this._Push(step, "", true)
    }

    ; 현재 프레임의 EDIT_CHK를 "Y"로 둔다(불러오기만으로는 변경 표시가 켜지지 않는 화면).
    MarkEdited() {
        return this._Push(Map("kind", "markEdited", "label", "변경 표시"), "", true)
    }

    Save(buttonId, autoSave, label := "저장") {
        this.job["save"] := Map("frame", this.frame, "button", buttonId, "label", label)
        this.job["autoSave"] := autoSave ? JSON.true : JSON.false
        return this
    }

    HookFrames(frames) {
        this.job["hookFrames"] := frames
        return this
    }

    Build() => this.job

    ; target: "" → 현재 프레임의 id 칸(step에 id가 이미 있으면 그대로),
    ;         문자열 → 현재 프레임의 해당 id 칸, Map("row", key, "name", 칸 이름) → 행 안의 칸
    _Push(step, target, required) {
        step["frame"] := this.frame
        if target is Map {
            for name, value in target
                step[name] := value
        } else if (target != "") {
            step["id"] := target
        }
        if !required
            step["required"] := JSON.false
        this.job["steps"].Push(step)
        return this
    }
}

; 행 안의 칸 지정
WorkLogCell(rowKey, name) => Map("row", rowKey, "name", name)
