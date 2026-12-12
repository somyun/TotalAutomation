#Requires AutoHotkey v2.0

; ==============================================================================
; EdgeBridge
; 조회도우미와 공유하는 Edge 확장 프로그램("문서조회 도우미")과 파일 브리지로 통신한다.
;   AHK  → %LOCALAPPDATA%\Humetro\GongramBridge\<id>.request
;   Native Host(HandyLauncher.exe) → 확장 서비스 워커 → <id>.response
; 통합자동화는 이 브리지로 Edge에 이미 로그인된 통합포털 세션을 가져다 쓴다.
; 쿠키·자격정보는 Windows DPAPI 암호문으로만 파일에 기록된다(Native Host가 복호화).
; 로그·문서에 쿠키나 비밀번호 원문을 남기지 않는다.
; ==============================================================================
class EdgeBridge {
    static Dir := EnvGet("LOCALAPPDATA") "\Humetro\GongramBridge"
    static RequiredProtocolVersion := "3"
    static RequiredExtensionVersion := 11
    static RequiredFeature := "dpapi-session-cookies"

    ; Native Host가 실행 중이고(=확장 서비스 워커가 연결됨) 프로토콜이 맞는지 확인한다.
    static IsReady() {
        readyPath := this.Dir "\bridge.ready"
        if !FileExist(readyPath)
            return false
        try bridgePid := Trim(FileRead(readyPath, "UTF-8")) + 0
        catch
            return false
        if !bridgePid || !ProcessExist(bridgePid)
            return false
        try return Trim(FileRead(this.Dir "\bridge.version", "UTF-8")) = this.RequiredProtocolVersion
        catch
            return false
    }

    ; 통합자동화용 기능(DPAPI 쿠키 공유)을 지원하는 Native Host인지 확인한다.
    static HostSupportsSessionSharing() {
        try return InStr(FileRead(this.Dir "\bridge.features", "UTF-8"), this.RequiredFeature) > 0
        catch
            return false
    }

    ; 확장 서비스 워커의 브리지 버전(bridge.ping). 실패하면 0.
    static ExtensionVersion(timeoutMs := 3000) {
        try {
            data := this.WebView(Map("type", "bridge.ping"), timeoutMs)
            return data is Map ? data.Get("version", 0) + 0 : 0
        } catch {
            return 0
        }
    }

    ; 세션 공유에 필요한 확장·Native Host가 모두 최신인지 확인한다.
    static IsSessionSharingReady(timeoutMs := 3000) {
        return this.IsReady() && this.HostSupportsSessionSharing()
            && this.ExtensionVersion(timeoutMs) >= this.RequiredExtensionVersion
    }

    ; Edge가 꺼져 있으면 창 없이 백그라운드로 시작해 확장 서비스 워커를 깨운다.
    static EnsureRunning(timeoutMs := 5000) {
        if this.IsReady()
            return true
        try {
            edgePath := this.FindEdgeExecutable()
            command := '"' edgePath '" --no-startup-window --win-session-start'
            profile := this.FindLastUsedProfile()
            if (profile != "")
                command .= ' --profile-directory="' profile '"'
            Run(command, , "Hide")
        } catch {
            return false
        }
        deadline := A_TickCount + timeoutMs
        while (A_TickCount < deadline) {
            if this.IsReady()
                return true
            Sleep(100)
        }
        return this.IsReady()
    }

    ; --- 세션 ------------------------------------------------------------------

    ; 반환: Map("portal", bool, "employeeId", 사번)
    static Status(timeoutMs := 20000) {
        data := this.WebView(Map("type", "session.status"), timeoutMs)
        portal := data is Map && data.Get("portal", 0) ? true : false
        employeeId := data is Map ? String(data.Get("employeeId", "")) : ""
        return Map("portal", portal, "employeeId", employeeId)
    }

    ; Edge(확장) 안에서 통합포털에 로그인한다. 쿠키가 Edge에 저장되므로 사용자 브라우저와 세션이 하나가 된다.
    static Login(employeeId, password1, password2, timeoutMs := 60000) {
        protected := this.ProtectText(employeeId "`n" password1 "`n" password2)
        lines := this.Request("login", "", protected, timeoutMs)
        response := lines.Length ? lines[1] : ""
        if (SubStr(response, 1, 2) != "1`t")
            throw Error("Edge 통합포털 로그인 응답을 확인하지 못했습니다.")
        return this.Base64DecodeText(SubStr(response, 3))
    }

    ; Edge에 로그인된 세션의 *.humetro.busan.kr 쿠키를 HttpSession 형식으로 받는다.
    static ExportCookies(employeeId, timeoutMs := 30000) {
        lines := this.Request("cookies.export", employeeId, "", timeoutMs)
        payload := lines.Length ? lines[1] : ""
        if (SubStr(payload, 1, 6) != "DPAPI:")
            throw Error("Native Host가 세션 쿠키를 암호화하지 않았습니다. 확장 프로그램을 다시 설치해 주세요.")
        clear := this.UnprotectText(SubStr(payload, 7))
        data := JSON.parse(clear)
        clear := ""
        if !(data is Map) || String(data.Get("employeeId", "")) != String(employeeId) || !(data.Get("cookies", "") is Array)
            throw Error("Edge 세션 쿠키 응답이 올바르지 않습니다.")
        return this.FromChromeCookies(data["cookies"])
    }

    ; HttpSession 쿠키(필요한 호스트만)를 Edge에 반영한다. hostFilter: 정규식(빈 값이면 전체)
    static ImportCookies(session, hostFilter := "", timeoutMs := 30000) {
        cookies := this.ToChromeCookies(session, hostFilter)
        if !cookies.Length
            return 0
        protected := this.ProtectText(JSON.stringify(cookies))
        lines := this.Request("cookies.import", "", protected, timeoutMs)
        return lines.Length ? Integer(lines[1]) : 0
    }

    ; 업무일지 목록을 Edge 새 탭에 열고(확장이 chrome.debugger로 잠시 제어) 상세 팝업을 띄운다.
    static OpenWorkLog(params, timeoutMs := 60000) {
        encoded := this.Base64EncodeText(JSON.stringify(params))
        lines := this.Request("worklog.open", encoded, "", timeoutMs)
        if !lines.Length || lines[1] = ""
            throw Error("업무일지 열기 응답이 비어 있습니다.")
        return JSON.parse(this.Base64DecodeText(lines[1]))
    }

    ; 기준일(yyyy-MM-dd)이 같은 업무일지 창을 찾는다. 찾으면 탭 번호, 없으면 0.
    static FindWorkLog(gijund, tabId := 0, focus := true, timeoutMs := 20000) {
        params := Map("gijund", gijund, "tabId", tabId, "focus", focus ? JSON.true : JSON.false)
        lines := this.Request("worklog.find", this.Base64EncodeText(JSON.stringify(params)), "", timeoutMs)
        result := lines.Length && lines[1] != "" ? JSON.parse(this.Base64DecodeText(lines[1])) : ""
        return result is Map && result.Get("found", 0) ? result.Get("tabId", 0) + 0 : 0
    }

    ; 업무일지 상세창을 맨 앞으로 가져온다. 확장이 창 제목에 잠시 붙인 표식으로 창을 찾아 직접 활성화한다.
    ; 반환: 상세창 탭 번호(없으면 0)
    static FocusWorkLog(tabId := 0, timeoutMs := 5000) {
        token := "TA" A_TickCount Random(100, 999)
        lines := this.Request("worklog.focus", (tabId + 0) ":" token, "", timeoutMs)
        focused := lines.Length && RegExMatch(lines[1], "^\d+$") ? lines[1] + 0 : 0
        if !focused
            return 0
        if hwnd := WinWait("[" token "] ahk_exe msedge.exe", , 1.5) {
            try WinActivate("ahk_id " hwnd)
        }
        return focused
    }

    ; 업무일지 창 안에서 입력 작업(job)을 실행한다. 반환: Map(ok, state, message, missing[], changes[], alerts[] ...)
    static RunWorkLogJob(tabId, job, timeoutMs := 180000) {
        params := Map("tabId", tabId, "job", job)
        lines := this.Request("worklog.run", this.Base64EncodeText(JSON.stringify(params)), "", timeoutMs)
        if !lines.Length || lines[1] = ""
            throw Error("업무일지 입력 응답이 비어 있습니다.")
        return JSON.parse(this.Base64DecodeText(lines[1]))
    }

    ; --- 저수준 요청 -------------------------------------------------------------

    static WebView(request, timeoutMs := 20000) {
        payload := this.Base64EncodeText(JSON.stringify(request))
        lines := this.Request("webview", payload, "", timeoutMs)
        if !lines.Length || lines[1] = ""
            throw Error("Edge 확장 프로그램이 빈 응답을 반환했습니다.")
        response := JSON.parse(this.Base64DecodeText(lines[1]))
        if !(response is Map) || !response.Get("ok", 0)
            throw Error("Edge 확장 프로그램 요청이 실패했습니다.")
        return response.Get("data", "")
    }

    ; 요청 파일 형식: 1행 action, 2행 인자, 3행 DPAPI 암호문(선택)
    static Request(action, argument := "", protectedLine := "", timeoutMs := 20000) {
        if !this.IsReady() && !this.EnsureRunning()
            throw Error("EDGE_BRIDGE_UNAVAILABLE: Edge 확장 프로그램 브리지에 연결하지 못했습니다.")

        requestId := DllCall("GetCurrentProcessId", "UInt") "_" A_TickCount "_" Random(1000, 9999)
        requestPath := this.Dir "\" requestId ".request"
        responsePath := this.Dir "\" requestId ".response"
        content := action "`n" argument
        if (protectedLine != "")
            content .= "`n" protectedLine
        try {
            ; 공유를 막은 채 최종 이름에 바로 기록한다(Host는 쓰기가 끝난 뒤에만 가져갈 수 있다).
            requestFile := FileOpen(requestPath, "w-rwd", "UTF-8-RAW")
            if !IsObject(requestFile)
                throw Error("Edge 브리지 요청 파일을 만들지 못했습니다.")
            try requestFile.Write(content)
            finally requestFile.Close()
            content := ""

            deadline := A_TickCount + timeoutMs
            while !FileExist(responsePath) {
                if (A_TickCount >= deadline)
                    throw Error("EDGE_BRIDGE_TIMEOUT: Edge 확장 프로그램 응답 시간이 초과되었습니다. (" action ")")
                if !this.IsReady()
                    throw Error("EDGE_BRIDGE_UNAVAILABLE: 요청 처리 중 Edge 브리지 연결이 종료되었습니다.")
                Sleep(50)
            }
            text := ""
            loop 20 {
                try {
                    text := FileRead(responsePath, "UTF-8")
                    break
                } catch {
                    Sleep(50)
                }
            }
            lines := StrSplit(text, "`n", "`r")
            text := ""
            status := lines.Length ? lines.RemoveAt(1) : ""
            if (status = "ERROR")
                throw Error(lines.Length ? this.Base64DecodeText(lines[1]) : "Edge 확장 프로그램 요청이 실패했습니다.")
            if (status != "OK")
                throw Error("Edge 확장 프로그램 응답 형식이 올바르지 않습니다.")
            return lines
        } finally {
            try FileDelete(requestPath)
            try FileDelete(responsePath)
        }
    }

    ; --- 쿠키 형식 변환 ----------------------------------------------------------

    static FromChromeCookies(cookies) {
        result := []
        for cookie in cookies {
            if !(cookie is Map) || cookie.Get("name", "") = ""
                continue
            item := Map(
                "name", cookie["name"],
                "value", cookie.Get("value", ""),
                "domain", LTrim(cookie.Get("domain", ""), "."),
                "path", cookie.Get("path", "/"),
                "secure", cookie.Get("secure", 0) ? true : false,
                "hostOnly", cookie.Get("hostOnly", 0) ? true : false,
                "httpOnly", cookie.Get("httpOnly", 0) ? true : false,
                "sameSite", this.SameSiteFromChrome(cookie.Get("sameSite", "")),
                "expires", ""
            )
            expirationDate := cookie.Get("expirationDate", "")
            if !cookie.Get("session", 0) && IsNumber(expirationDate) && expirationDate > 0
                item["expires"] := this.UnixToHttpDate(Floor(expirationDate))
            result.Push(item)
        }
        return result
    }

    static ToChromeCookies(session, hostFilter := "") {
        result := []
        for _, cookie in session.CookieJar {
            if (hostFilter != "" && !RegExMatch(cookie.Domain, hostFilter))
                continue
            item := Map(
                "name", cookie.Name,
                "value", cookie.Value,
                "domain", cookie.HostOnly ? cookie.Domain : "." cookie.Domain,
                "path", cookie.Path,
                "secure", cookie.Secure ? JSON.true : JSON.false,
                "httpOnly", cookie.HttpOnly ? JSON.true : JSON.false,
                "hostOnly", cookie.HostOnly ? JSON.true : JSON.false,
                "sameSite", this.SameSiteToChrome(cookie.SameSite),
                "session", JSON.true
            )
            if (cookie.Expires != "" && session.TryHttpDateToUnix(cookie.Expires, &expiresAt) && expiresAt > 0) {
                item["session"] := JSON.false
                item["expirationDate"] := expiresAt
            }
            result.Push(item)
        }
        return result
    }

    static SameSiteFromChrome(value) {
        switch StrLower(value) {
            case "no_restriction": return "None"
            case "lax": return "Lax"
            case "strict": return "Strict"
            default: return ""
        }
    }

    static SameSiteToChrome(value) {
        switch StrLower(value) {
            case "none": return "no_restriction"
            case "lax": return "lax"
            case "strict": return "strict"
            default: return "unspecified"
        }
    }

    static UnixToHttpDate(seconds) {
        stamp := DateAdd("19700101000000", seconds, "Seconds")
        days := ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
        months := ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        return days[FormatTime(stamp, "WDay")] ", " FormatTime(stamp, "dd") " "
            . months[Integer(FormatTime(stamp, "M"))] " " FormatTime(stamp, "yyyy HH:mm:ss") " GMT"
    }

    ; --- DPAPI / Base64 --------------------------------------------------------

    static ProtectText(text) {
        encrypted := SessionStore.DpapiProtect(text)
        return this.Base64Encode(encrypted, encrypted.Size)
    }

    static UnprotectText(base64Text) {
        return SessionStore.DpapiUnprotect(this.Base64Decode(base64Text))
    }

    static Base64EncodeText(text) {
        size := StrPut(text, "UTF-8") - 1
        raw := Buffer(size + 1, 0)
        StrPut(text, raw, "UTF-8")
        return this.Base64Encode(raw, size)
    }

    static Base64DecodeText(base64Text) {
        if (base64Text = "")
            return ""
        decoded := this.Base64Decode(base64Text)
        return StrGet(decoded, decoded.Size, "UTF-8")
    }

    static Base64Encode(raw, size) {
        if (size <= 0)
            return ""
        flags := 0x40000001 ; CRYPT_STRING_BASE64 | CRYPT_STRING_NOCRLF
        chars := 0
        DllCall("Crypt32.dll\CryptBinaryToStringW", "Ptr", raw.Ptr, "UInt", size, "UInt", flags, "Ptr", 0, "UInt*", &chars)
        output := Buffer(chars * 2, 0)
        DllCall("Crypt32.dll\CryptBinaryToStringW", "Ptr", raw.Ptr, "UInt", size, "UInt", flags, "Ptr", output.Ptr, "UInt*", &chars)
        return StrGet(output, "UTF-16")
    }

    static Base64Decode(base64Text) {
        flags := 0x1 ; CRYPT_STRING_BASE64
        bytes := 0
        if !DllCall("Crypt32.dll\CryptStringToBinaryW", "Str", base64Text, "UInt", 0, "UInt", flags, "Ptr", 0, "UInt*", &bytes, "Ptr", 0, "Ptr", 0)
            throw Error("Base64 형식이 올바르지 않습니다.")
        output := Buffer(Max(bytes, 1), 0)
        DllCall("Crypt32.dll\CryptStringToBinaryW", "Str", base64Text, "UInt", 0, "UInt", flags, "Ptr", output.Ptr, "UInt*", &bytes, "Ptr", 0, "Ptr", 0)
        if (output.Size != bytes) {
            trimmed := Buffer(Max(bytes, 1), 0)
            DllCall("Kernel32.dll\RtlMoveMemory", "Ptr", trimmed.Ptr, "Ptr", output.Ptr, "UPtr", bytes)
            return trimmed
        }
        return output
    }

    ; --- Edge 실행 정보 ----------------------------------------------------------

    static FindEdgeExecutable() {
        for regKey in ["HKCU\Software\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe",
            "HKLM\Software\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe"] {
            try {
                path := RegRead(regKey)
                if FileExist(path)
                    return path
            }
        }
        for path in [EnvGet("ProgramFiles(x86)") "\Microsoft\Edge\Application\msedge.exe",
            EnvGet("ProgramFiles") "\Microsoft\Edge\Application\msedge.exe"] {
            if FileExist(path)
                return path
        }
        throw Error("Microsoft Edge 실행 파일을 찾지 못했습니다.")
    }

    static FindLastUsedProfile() {
        localStatePath := EnvGet("LOCALAPPDATA") "\Microsoft\Edge\User Data\Local State"
        try {
            state := JSON.parse(FileRead(localStatePath, "UTF-8"))
            candidate := state["profile"]["last_used"]
            if RegExMatch(candidate, "^(?:Default|Profile \d+)$")
                return candidate
        }
        return ""
    }
}
