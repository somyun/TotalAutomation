#Requires AutoHotkey v2.0

; ==============================================================================
; 엑셀 자동화 핸들러 클래스
; 전역 변수 대신 정적 프로퍼티를 사용하여 엑셀 상태를 관리합니다.
; ==============================================================================
class ExcelHandler {
    static App := ""
    static Workbook := ""
    static Sheet := ""

    ; 엑셀 연결 (Win+Alt+C)
    static ConnectToActiveSheet() {
        if !WinActive("ahk_class XLMAIN") {
            MsgBox "엑셀 창이 아닙니다`n일지내용이 적힌 엑셀창에서 단축키를 실행하세요", "복사 실패", "Iconx"
            return
        }

        try {
            MainHwnd := WinExist("A")
            try {
                SheetHwnd := ControlGetHwnd("EXCEL71", MainHwnd)
            } catch {
                MsgBox "엑셀 시트 영역(EXCEL71)을 찾을 수 없습니다.`n엑셀 파일이 열려있는지 확인해주세요.", "오류", "IconX"
                return
            }

            IID_IDispatch := "{00020400-0000-0000-C000-000000000046}"
            GUID := Buffer(16)
            DllCall("Ole32\CLSIDFromString", "Str", IID_IDispatch, "Ptr", GUID)

            pacc := 0
            if DllCall("oleacc\AccessibleObjectFromWindow", "Ptr", SheetHwnd, "UInt", -16, "Ptr", GUID, "Ptr*", &pacc) !=
            0 {
                MsgBox "엑셀 객체 연결 실패.`n관리자 권한 문제이거나 셀 편집 중일 수 있습니다.", "오류", "IconX"
                return
            }

            WindowObject := ComValue(9, pacc, 1)

            ; 정적 프로퍼티에 저장
            ExcelHandler.App := WindowObject.Application
            ExcelHandler.Workbook := ExcelHandler.App.ActiveWorkbook
            ExcelHandler.Sheet := ExcelHandler.App.ActiveSheet

            MsgBox "복사 대기 완료`n`n파일: " ExcelHandler.Workbook.Name "`n시트: " ExcelHandler.Sheet.Name, "복사 성공", "Iconi"

        } catch as e {
            MsgBox "연결 중 오류가 발생했습니다.`n" e.Message, "오류", "Iconx"
        }
    }

    ; 웹 테이블 -> 엑셀 변환 (Win+Alt+A)
    static WebTableToExcel() {
        try {
            ; 현재 활성창 기준 UIA 스캔
            targetWin := WinExist("A")
            api := UIA_Browser(targetWin)
            table := api.FindElement({ AutomationId: "tb10" })
        } catch {
            MsgBox "업무일지 일반업무 창이 아니거나 일지 로딩에 실패하였습니다", "일반업무도우미", "iconx"
            return
        }

        try {
            xl := ComObject("Excel.Application")
            wb := xl.Workbooks.Add()
            sh := wb.Sheets(1)
            sh.name := "일반업무"
            sh.Cells.Font.Size := 10

            ; 점검구분 유효성검사
            try
                sh.Range("B2:B100").Validation.Add(3, 1, 1, "전체,내부업무,점검업무,유지보수,협조사항")
            catch as e
                OutputDebug "유효성 검사 설정 실패: " e.Message

            xl.Visible := True
            xl.WindowState := -4143 ; Normal

            ; 화면 우측 하단으로 이동 (해상도에 따라 다를 수 있음, 일단 원본 로직 유지)
            try WinMove(, , 1300, 700, "ahk_id " xl.Hwnd)

            sh.Range("G:G, I:I").NumberFormat := '0000"-"00"-"00'
            sh.Range("H:H, J:J").NumberFormat := '00":"00'

            xl.ScreenUpdating := False

            for Row in table.FindAll({ LocalizedType: "행" }) {
                RowIndex := A_Index
                for Cell in Row.FindAll({ Type: "DataItem" }) {
                    CellValue := Cell.Name

                    ; 날짜/시간 필드 포맷팅 (G,H,I,J 열)
                    if (A_Index >= 7 && A_Index <= 10) {
                        CellValue := StrReplace(CellValue, "-", "")
                        CellValue := StrReplace(CellValue, ":", "")
                        if StrLen(CellValue) == 6 and (A_Index == 8 or A_Index == 10)
                            CellValue := SubStr(CellValue, 1, 4)
                        if (CellValue == "")
                            CellValue := ""
                    }
                    sh.Cells(RowIndex, A_Index).Value := CellValue
                }
            }

            sh.UsedRange.EntireColumn.AutoFit()
            xl.ScreenUpdating := True

            MsgBox "일반업무 내용을 엑셀에 복사했습니다.", "완료", "Iconi"
            WinActivate("ahk_id " xl.Hwnd)

        } catch as e {
            MsgBox "엑셀 생성 중 오류 발생: " e.Message, "오류", "Iconx"
        }
    }

    ; 엑셀 -> 웹 테이블 (Win+Alt+V)
    static ExcelToWebTable() {
        if (!ExcelHandler.App || !ExcelHandler.Sheet) {
            MsgBox "엑셀이 연결되지 않았습니다. 먼저 Win+Alt+C 로 엑셀을 연결해주세요.", "오류", "Iconx"
            return
        }

        try {
            if !targetWin := WinActive("부산교통공사 - ") {
                MsgBox "업무일지 페이지가 아닙니다.", "오류", "Iconx"
                return
            }
            api := UIA_Browser(targetWin)
            table := api.FindElement({ AutomationId: "tb10" })
        } catch {
            MsgBox "일반업무 테이블(tb10)을 찾을 수 없습니다.", "오류", "Iconx"
            return
        }

        if (MsgBox("현재 일지의 일반업무에 엑셀의 내용으로 덮어씁니다.`n`n계속 하시겠습니까?", "덮어쓰기 주의", "YesNo Icon!") == "No")
            return

        try {
            Rows := table.FindAll({ LocalizedType: "행" })
            ExcelLastRow := ExcelHandler.Sheet.UsedRange.Rows.Count

            ; 부족한 행 추가
            while Rows.Length < ExcelLastRow {
                api.FindElement({ AutomationId: "btnAdd10" }).Invoke()
                Sleep 50
                Rows := table.FindAll({ LocalizedType: "행" })
                Sleep 50
            }

            for Row in Rows {
                RowIndex := A_Index
                if (RowIndex == 1) ; 헤더 스킵
                    continue

                Cells := Row.FindAll({ Type: "DataItem" })
                for Cell in Cells {
                    ColIndex := A_Index
                    ExcelValue := ExcelHandler.Sheet.Cells(RowIndex, ColIndex).Text

                    if ColIndex == 1 {
                        if !ExcelValue
                            break
                        continue ; 순번 컬럼 스킵
                    }

                    try {
                        InputControl := Cell.FindElement({})
                        ExcelHandler.SetElementValue(InputControl, ExcelValue)
                    } catch {
                        ; Read-only or empty structure
                    }
                }
            }
            MsgBox "붙여넣기 완료", "완료", "IconI"

        } catch as e {
            MsgBox "데이터 입력 중 오류 발생: " e.Message
        }
    }

    ; UIA 요소 값 설정 헬퍼
    static SetElementValue(obj, val) {
        if obj.parent.Name == val
            return

        if obj.Type == 50003 { ; ComboBox or similar
            obj.expand()
            Sleep 50
            try obj.waitelement({ Name: val }, 3000).invoke()
            Sleep 50
            obj.collapse()
            Sleep 50
        } else {
            obj.value := val
        }
    }
}

; ==============================================================================
; 단축키 동작 클래스
; 단축키 동작을 정의합니다.
; ==============================================================================
class ShortcutActions {

    ; 공통: 브라우저 실행 및 쿠키 주입 후 이동

    ; Win + Z : 통합포털 열기
    ; 앱이 로그인할 때 Edge 확장과 세션을 공유하므로, Edge에 그 세션을 맞춘 뒤 포털을 연다(입력 자동화 없음).
    ; 확장 연결이 없거나 세션을 맞추지 못한 경우에만 예전 화면 입력(UIA) 로그인을 쓴다.
    static AutoLoginAction(*) {
        user := ConfigManager.CurrentUser
        if (!user || !user.Has("id") || user["id"] == "") {
            MsgBox "로그인된 사용자가 없습니다."
            return
        }
        if ShortcutActions._OpenPortalWithSharedSession(user)
            return
        ShortcutActions._LegacyAutoLogin(user)
    }

    static _OpenPortalWithSharedSession(user) {
        static portalUrl := "https://btcep.humetro.busan.kr/portal/"
        tick := A_TickCount
        try {
            if !EdgeBridge.EnsureRunning() || !EdgeBridge.IsSessionSharingReady()
                return false
            loggedIn := EdgeBridge.Status()["portal"]
            if (!loggedIn && SessionManager.IsReady(user["id"])
                && SessionManager.HasCookieForUrl(portalUrl, "JSESSIONID")) {
                count := EdgeBridge.ImportCookies(SessionManager.Session, "i)(^|\.)humetro\.busan\.kr$")
                LogDebug("[포털열기] 앱 세션 쿠키를 Edge에 반영 | count=" count)
                loggedIn := EdgeBridge.Status()["portal"]
            }
            if !loggedIn {
                LogDebug("[포털열기] Edge 포털 세션 없음 → 화면 입력 로그인으로 전환")
                return false
            }
            command := '"' EdgeBridge.FindEdgeExecutable() '"'
            profile := EdgeBridge.FindLastUsedProfile()
            if (profile != "")
                command .= ' --profile-directory="' profile '"'
            Run(command ' ' portalUrl, , "Max")
            if hwnd := WinWait(":: 부산교통공사 ahk_exe msedge.exe", , 10) {
                WinActivate("ahk_id " hwnd)
                try WinMaximize("ahk_id " hwnd)
            }
            LogDebug("[포털열기] 공유 세션으로 포털 열기 | elapsed=" (A_TickCount - tick) "ms")
            return true
        } catch as e {
            LogDebug("[포털열기] 공유 세션 경로 실패(화면 입력 로그인으로 전환): " e.Message)
            return false
        }
    }

    ; 예전 방식: Edge를 열고 로그인 화면에 아이디·비밀번호를 화면 입력(UIA)한다.
    static _LegacyAutoLogin(user) {
        if (!user.Has("webPW") || user["webPW"] == "") {
            MsgBox "통합비번이 등록되어있지 않습니다."
            return
        }

        ; 1. 브라우저 실행
        url := "https://btcep.humetro.busan.kr/portal/"
        edgePath := "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

        Run(Format('"{1}" {2}', edgePath, url), , "Max")

        ; 2. 통합 CookieJar 준비 대기 (중복 로그인 방지)
        loop 16 {
            if (SessionManager.IsReady(user["id"])
                && SessionManager.HasCookieForUrl("https://btcep.humetro.busan.kr/portal/", "JSESSIONID")
                && SessionManager.HasCookieForUrl("http://ep.humetro.busan.kr/irj/portal", "MYSAPSSO2"))
                break
            if A_Index == 16 {
                MsgBox "통합 로그인 세션 확보 확인 실패"
                return
            }

            Sleep 250
        }

        ; 3. UIA 로그인 진행
        try {

            TargetHwnd := 0
            loop 50 {
                hwnds := WinGetList("ahk_exe msedge.exe")
                for hwnd in hwnds {
                    if InStr(WinGetTitle(hwnd), ":: 부산교통공사 ::") { ;이미 로그인상태 여부 확인
                        cUIA := UIA.ElementFromHandle(hwnd)
                        try {
                            cUIA.WaitElement({ ClassName: "btn_logout" }, 1500)
                            WinMaximize hwnd
                            return
                        }
                        catch
                            continue 2
                    }
                    else if InStr(WinGetTitle(hwnd), ":: 부산교통공사 포털시스템 ::") { ;로그인 필요
                        WinMaximize hwnd
                        cUIA := UIA_browser(hwnd)
                        TargetHwnd := hwnd
                        break 2
                    }
                    else if InStr(WinGetTitle(hwnd), "로그 아웃 ") { ;중복 로그인 발생 처리 후 로그인
                        UIA.ElementFromHandle(hwnd).WaitElement({ LocalizedType: "단추", Name: "확인" }, 3000).Invoke()
                        WinMaximize hwnd
                        cUIA := UIA.ElementFromHandle(hwnd)
                        TargetHwnd := hwnd
                        break 2
                    }
                }
                Sleep 50
                if A_Index == 50 {
                    MsgBox "인터넷 브라우저 상태를 감지할 수 없습니다"
                    return
                }
            }

            ; 아이디 입력창 대기
            cUIA.WaitElement({ AutomationId: "userId" }, 3000).Value := user["id"]
            cUIA.WaitElement({ AutomationId: "password" }, 1000).Value := user["webPW"]
            cUIA.WaitElement({ ClassName: "btn_login" }, 1000).Invoke()

            ; 2차 비밀번호
            cUIA.WaitElement({ AutomationId: "certi_num" }, 3000).Value := SecretStore.Get("pw2")
            cUIA.WaitElement({ ClassName: "btn_blue" }, 1000).Invoke()

            ; 브라우저 접미사나 SetTitleMatchMode 설정에 영향을 받지 않도록 InStr 기반 대기 로직 적용 (최대 5초)
            loop 50 {
                if InStr(WinGetTitle(TargetHwnd), ":: 부산교통공사 ::")
                    break
                Sleep 100
            }

            ; 로그인 후 포커스 해결
            cUIA.WaitElement({ ClassName: "lastestip" }, 5000)
            cUIA.send("{esc}")

        }
        catch as e
            MsgBox("UIA 할당 실패`n" e.Line " " e.Message)

        return
    }

    ; Win + Alt + Z : 현재 근무 기준일의 업무일지 열기
    ; 확장이 업무일지 목록·상세창을 직접 연다(이미 열린 같은 기준일 상세창이 있으면 그 창을 앞으로).
    ; 확장 연결이 없을 때만 예전 경로(창 화면 탐색, UIA)를 쓴다.
    static OpenLogAction(*) {
        if !WebAutoLogin.CanUseWorkLogDom() {
            LogDebug("[일지열기] 확장 연결 없음 → 예전 경로")
            WebAutoLogin.EnsureReady("WorkLog_View")
            return
        }
        WorkLogProgress.Show("업무일지 창 여는 중")
        try {
            tabId := WebAutoLogin.OpenWorkLogTab("WorkLog_View")
            LogDebug("[일지열기] 단축키 업무일지 열기 | tab=" tabId)
        } catch as e {
            LogDebug("[일지열기] 실패: " e.Message)
            WorkLogProgress.Close()
            MsgBox("업무일지 창을 열지 못했습니다.`n" e.Message, "오류", "Iconx 262144")
        } finally {
            WorkLogProgress.Close()
        }
    }

    ; Win + Alt + A : 웹 -> 엑셀
    static ConvertExcelAction(*) {
        ExcelHandler.WebTableToExcel()
    }

    ; Win + Alt + C : 엑셀 복사
    static CopyExcelAction(*) {
        ExcelHandler.ConnectToActiveSheet()
    }

    ; Win + Alt + V : 엑셀 -> 웹
    static PasteExcelAction(*) {
        ExcelHandler.ExcelToWebTable()
    }

    ; Win + Ctrl + Esc : 종료
    static ForceExitAction(*) {
        OnExitApp()
    }
}
