#Requires AutoHotkey v2.0
#NoTrayIcon
; FileInstall(비컴파일)은 A_ScriptDir 기준으로 원본을 찾으므로 이 파일 옆에 edge-extension\ 사본을 둔 임시 폴더에서 실행한다:
;   <임시>\Lib\, <임시>\edge-extension\, <임시>\tests\edge-extension\, <임시>\tests\이 파일
; 사용 예: AutoHotkey64.exe <임시>\tests\edge-extension-setup.test.ahk <풀 폴더> <결과파일>
#Include %A_ScriptDir%\..\Lib\JSON.ahk
#Include %A_ScriptDir%\..\Lib\HttpSession.ahk
#Include %A_ScriptDir%\..\Lib\SessionAuth.ahk
#Include %A_ScriptDir%\..\Lib\EdgeBridge.ahk
#Include %A_ScriptDir%\..\Lib\EdgeExtensionSetup.ahk

global DOCS_EXTENSION_DIR := A_Args[1]
DescribeError(err) => err.Message
IsExtensionInstalledWithoutOpeningEdge(*) => true
global MainGui := ""
RunExtensionInstaller(*) {
}
LogDebug(*) {
}

failures := []
Check(condition, label) {
    global failures
    if !condition
        failures.Push(label)
}

Check(CompareEdgeExtensionVersion("0.3.28", "0.4.0") = -1, "version older")
Check(CompareEdgeExtensionVersion("0.4.0", "0.4.0") = 0, "version equal")
Check(CompareEdgeExtensionVersion("0.10.0", "0.4.0") = 1, "version numeric compare")
Check(CompareEdgeExtensionVersion("", "0.4.0") = -1, "missing version")

; 번들 상수와 저장소 manifest 버전이 같아야 업데이트 판정이 맞는다.
repoVersion := ReadEdgeExtensionManifestVersion(A_ScriptDir "\..\edge-extension\manifest.json")
Check(repoVersion = EDGE_EXTENSION_BUNDLED_VERSION, "bundled version constant (" repoVersion ")")

SetWorkingDir(A_Temp) ; 작업 폴더와 무관하게 A_ScriptDir 기준으로 원본을 찾는지 확인
try Check(PrepareEdgeExtensionFiles() = true, "first extract")
catch as err
    failures.Push("first extract threw: " err.Message " " err.Extra)
Check(ReadEdgeExtensionManifestVersion(DOCS_EXTENSION_DIR "\manifest.json") = EDGE_EXTENSION_BUNDLED_VERSION, "extracted manifest")
Check(FileExist(DOCS_EXTENSION_DIR "\native-host\HandyLauncher.dist.exe"), "prebuilt host extracted")
Check(FileExist(DOCS_EXTENSION_DIR "\icons\문서.ico"), "unicode icon extracted")
Check(A_WorkingDir = A_Temp, "working dir restored")
Check(PrepareEdgeExtensionFiles() = false, "second run skips")

; manifest가 참조하는 파일이 모두 풀렸는지 확인
manifest := JSON.parse(FileRead(DOCS_EXTENSION_DIR "\manifest.json", "UTF-8"))
referenced := [manifest["background"]["service_worker"]]
for _, path in manifest["icons"]
    referenced.Push(path)
if manifest.Has("content_scripts")
    for script in manifest["content_scripts"]
        for js in script.Get("js", [])
            referenced.Push(js)
; background.js가 import하는 모듈
referenced.Push("worklog-runner.js")
for path in referenced
    Check(FileExist(DOCS_EXTENSION_DIR "\" StrReplace(path, "/", "\")), "referenced file " path)

out := failures.Length ? "FAIL`n" : "PASS`n"
for failure in failures
    out .= " - " failure "`n"
FileAppend(out, A_Args[2], "UTF-8")
ExitApp(failures.Length ? 1 : 0)
