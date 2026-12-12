#Requires AutoHotkey v2.0
#NoTrayIcon
#Include %A_ScriptDir%\..\Lib\JSON.ahk
#Include %A_ScriptDir%\..\Lib\HttpSession.ahk
#Include %A_ScriptDir%\..\Lib\SessionAuth.ahk
#Include %A_ScriptDir%\..\Lib\EdgeBridge.ahk

LogDebug(*) {
}

failures := []
Check(condition, label) {
    global failures
    if !condition
        failures.Push(label)
}

; Base64 왕복(한글 포함)
text := "사번`n비밀번호!@#`n2차"
Check(EdgeBridge.Base64DecodeText(EdgeBridge.Base64EncodeText(text)) == text, "base64 roundtrip")
Check(EdgeBridge.Base64EncodeText("abc") == "YWJj", "base64 known value")

; DPAPI 왕복
Check(EdgeBridge.UnprotectText(EdgeBridge.ProtectText(text)) == text, "dpapi roundtrip")

; HTTP 날짜 변환
Check(EdgeBridge.UnixToHttpDate(0) == "Thu, 01 Jan 1970 00:00:00 GMT", "unix epoch to http date")
Check(EdgeBridge.UnixToHttpDate(1767225600) == "Thu, 01 Jan 2026 00:00:00 GMT", "2026 to http date")

; Chrome 쿠키 → HttpSession → Chrome 쿠키
chromeCookies := JSON.parse('[{"name":"JSESSIONID","value":"v1","domain":"btcep.humetro.busan.kr","path":"/","secure":true,"httpOnly":true,"hostOnly":true,"sameSite":"unspecified","session":true},'
    . '{"name":"MYSAPSSO2","value":"t%2B1","domain":".humetro.busan.kr","path":"/","secure":false,"httpOnly":false,"hostOnly":false,"sameSite":"no_restriction","session":false,"expirationDate":1767225600.5},'
    . '{"name":"evil","value":"x","domain":".example.com","path":"/","secure":false,"httpOnly":false,"hostOnly":false,"sameSite":"lax","session":true}]')
session := HttpSession()
session.ImportCookies(EdgeBridge.FromChromeCookies(chromeCookies))
Check(session.CookieJar.Count = 2, "foreign domain filtered on import (count=" session.CookieJar.Count ")")
Check(session.HasCookieForUrl("https://btcep.humetro.busan.kr/portal/", "JSESSIONID"), "portal cookie usable")
Check(!session.HasCookieForUrl("http://btcep.humetro.busan.kr/portal/", "JSESSIONID"), "secure cookie not sent over http")
roundTrip := EdgeBridge.ToChromeCookies(session)
Check(roundTrip.Length = 2, "export count")
sso := ""
for item in roundTrip
    if item["name"] = "MYSAPSSO2"
        sso := item
Check(IsObject(sso) && sso["domain"] = ".humetro.busan.kr" && sso["sameSite"] = "no_restriction"
    && sso["expirationDate"] = 1767225600 && sso["value"] = "t%2B1", "sso cookie roundtrip")
Check(EdgeBridge.ToChromeCookies(session, "i)^btcep\.").Length = 1, "host filter")

out := failures.Length ? "FAIL`n" : "PASS`n"
for failure in failures
    out .= " - " failure "`n"
FileAppend(out, A_Args.Length ? A_Args[1] : "*", "UTF-8")
ExitApp(failures.Length ? 1 : 0)
