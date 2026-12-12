using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using Interop.UIAutomationClient;

internal static class HandyLauncher
{
    private const string BridgeProtocolVersion = "3";
    private const int RequiredExtensionBridgeVersion = 4;
    // 통합자동화 세션 공유: 쿠키 응답/요청을 DPAPI로 보호한다.
    private const string BridgeFeatures = "dpapi-session-cookies";
    private static readonly HashSet<string> ProtectedRequestActions = new HashSet<string> { "cookies.import" };
    private static readonly HashSet<string> ProtectedResponseActions = new HashSet<string> { "cookies.export" };
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, bool> ProtectedResponseRequests =
        new System.Collections.Concurrent.ConcurrentDictionary<string, bool>();
    private static readonly JavaScriptSerializer Json = new JavaScriptSerializer();
    private static readonly object OutputLock = new object();
    private static readonly string BridgeDirectory = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Humetro", "GongramBridge");
    private static readonly string LegacyAccountFile = Path.Combine(BridgeDirectory, "account.dat");
    private static readonly string AccountProfilesDirectory = Path.Combine(BridgeDirectory, "accounts");
    private static readonly string LegacyAccountOwnerFile = Path.Combine(BridgeDirectory, "account.owner");
    private static IUIAutomation2 NativeAutomation;

    [STAThread]
    private static void Main()
    {
        Stream input = Console.OpenStandardInput();
        Stream output = Console.OpenStandardOutput();
        bool bridgeMode = false;
        while (true)
        {
            byte[] lengthBytes = ReadExact(input, 4);
            if (lengthBytes == null) { CleanupBridge(bridgeMode); return; }
            int length = BitConverter.ToInt32(lengthBytes, 0);
            if (length <= 0 || length > 1024 * 1024) { CleanupBridge(bridgeMode); return; }
            byte[] messageBytes = ReadExact(input, length);
            if (messageBytes == null) { CleanupBridge(bridgeMode); return; }

            Dictionary<string, object> response;
            try
            {
                var message = Json.Deserialize<Dictionary<string, object>>(Encoding.UTF8.GetString(messageBytes));
                string type = message.ContainsKey("type") ? Convert.ToString(message["type"]) : "";
                if (type == "bridge.init")
                {
                    int clientVersion = message.ContainsKey("clientVersion") ? Convert.ToInt32(message["clientVersion"]) : 0;
                    if (clientVersion < RequiredExtensionBridgeVersion)
                        throw new InvalidOperationException("Edge 확장 프로그램을 새 버전으로 다시 로드해야 합니다.");
                    if (!bridgeMode)
                    {
                        bridgeMode = true;
                        StartBridgeWorker(output);
                    }
                    continue;
                }
                if (type == "bridge.response")
                {
                    WriteBridgeResponse(message);
                    continue;
                }
                if (type == "bridge.event")
                {
                    WriteBridgeEvent(message);
                    continue;
                }
                if (type.StartsWith("account.", StringComparison.Ordinal))
                {
                    response = HandleAccountMessage(type, message);
                    WriteMessageSynchronized(output, Json.Serialize(response));
                    continue;
                }
                string url = message.ContainsKey("url") ? Convert.ToString(message["url"]) : "";
                if (!url.StartsWith("xsclient8://", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("허용되지 않은 실행 URL입니다.");

                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
                bool automatic = message.ContainsKey("automatic") && Convert.ToBoolean(message["automatic"]);
                int readCount = 0;
                if (automatic)
                {
                    string[] titles = ReadStringArray(message, "titles");
                    if (titles.Length == 0) throw new InvalidOperationException("자동공람할 문서 제목이 없습니다.");
                    readCount = RunAutomaticCirculation(titles);
                }
                response = new Dictionary<string, object> { { "ok", true }, { "readCount", readCount } };
            }
            catch (Exception error)
            {
                response = new Dictionary<string, object> { { "ok", false }, { "error", error.Message } };
            }
            WriteMessageSynchronized(output, Json.Serialize(response));
        }
    }

    private static Dictionary<string, object> HandleAccountMessage(string type, Dictionary<string, object> message)
    {
        string accountFile = ResolveAccountFile(message);
        if (type == "account.delete")
        {
            if (File.Exists(accountFile)) File.Delete(accountFile);
            return new Dictionary<string, object> { { "ok", true }, { "exists", false }, { "autoLogin", false } };
        }

        if (type == "account.save")
        {
            Dictionary<string, object> credentials = ReadDictionary(message, "credentials");
            string employeeId = ReadRequiredCredential(credentials, "employeeId", "사번").Trim();
            string password1 = ReadRequiredCredential(credentials, "password1", "1차 비밀번호");
            string password2 = ReadRequiredCredential(credentials, "password2", "2차 비밀번호");
            bool autoLogin = message.ContainsKey("autoLogin") && Convert.ToBoolean(message["autoLogin"]);
            SaveAccount(accountFile, employeeId, password1, password2, autoLogin);
            return AccountResponse(accountFile, false);
        }

        if (type == "account.update")
        {
            if (!File.Exists(accountFile))
                return new Dictionary<string, object> { { "ok", true }, { "exists", false }, { "autoLogin", false } };
            string[] values = LoadAccountValues(accountFile);
            bool autoLogin = message.ContainsKey("autoLogin") && Convert.ToBoolean(message["autoLogin"]);
            SaveAccount(accountFile, values[0], values[1], values[2], autoLogin);
            return AccountResponse(accountFile, false);
        }

        if (type == "account.settings") return AccountResponse(accountFile, false);
        if (type == "account.load") return AccountResponse(accountFile, true);
        throw new InvalidOperationException("지원하지 않는 계정정보 요청입니다.");
    }

    private static string ResolveAccountFile(Dictionary<string, object> message)
    {
        object scopeValue;
        string scope = message.TryGetValue("accountScope", out scopeValue) ? Convert.ToString(scopeValue) : "";
        if (String.IsNullOrWhiteSpace(scope)) return ResolveUnscopedAccountFile();

        string normalizedScope;
        try
        {
            if (!Path.IsPathRooted(scope)) throw new ArgumentException();
            normalizedScope = Path.GetFullPath(scope.Trim());
            string root = Path.GetPathRoot(normalizedScope);
            while (normalizedScope.Length > root.Length
                && (normalizedScope.EndsWith("\\", StringComparison.Ordinal) || normalizedScope.EndsWith("/", StringComparison.Ordinal)))
                normalizedScope = normalizedScope.Substring(0, normalizedScope.Length - 1);
            normalizedScope = normalizedScope.ToUpperInvariant();
        }
        catch
        {
            throw new InvalidOperationException("계정정보 실행 폴더 경로가 올바르지 않습니다.");
        }

        string scopeHash;
        using (SHA256 sha256 = SHA256.Create())
            scopeHash = BitConverter.ToString(sha256.ComputeHash(Encoding.UTF8.GetBytes(normalizedScope))).Replace("-", "").ToLowerInvariant();
        string accountFile = Path.Combine(AccountProfilesDirectory, scopeHash, "account.dat");
        ClaimLegacyAccount(scopeHash, accountFile);
        return accountFile;
    }

    private static string ResolveUnscopedAccountFile()
    {
        try
        {
            if (!File.Exists(LegacyAccountOwnerFile)) return LegacyAccountFile;
            string owner = File.ReadAllText(LegacyAccountOwnerFile, Encoding.UTF8).Trim().ToLowerInvariant();
            if (owner.Length == 64 && owner.All(character => Uri.IsHexDigit(character)))
                return Path.Combine(AccountProfilesDirectory, owner, "account.dat");
        }
        catch { }
        return LegacyAccountFile;
    }

    private static void ClaimLegacyAccount(string scopeHash, string accountFile)
    {
        if (File.Exists(LegacyAccountOwnerFile) || File.Exists(accountFile)) return;
        bool lockTaken = false;
        using (var migrationLock = new Mutex(false, "Local\\Humetro_GongramBridge_AccountMigration"))
        {
            try
            {
                lockTaken = migrationLock.WaitOne(TimeSpan.FromSeconds(10));
                if (!lockTaken) throw new InvalidOperationException("기존 계정정보 이전 작업이 끝나지 않았습니다. 잠시 후 다시 시도하세요.");
                if (File.Exists(LegacyAccountOwnerFile) || File.Exists(accountFile)) return;

                Directory.CreateDirectory(Path.GetDirectoryName(accountFile));
                string ownerTemporaryPath = LegacyAccountOwnerFile + ".tmp";
                File.WriteAllText(ownerTemporaryPath, scopeHash, new UTF8Encoding(false));
                if (File.Exists(LegacyAccountOwnerFile)) File.Delete(ownerTemporaryPath);
                else File.Move(ownerTemporaryPath, LegacyAccountOwnerFile);

                try
                {
                    if (File.Exists(LegacyAccountFile)) File.Move(LegacyAccountFile, accountFile);
                }
                catch
                {
                    try { File.Delete(LegacyAccountOwnerFile); } catch { }
                    throw;
                }
            }
            finally
            {
                if (lockTaken) migrationLock.ReleaseMutex();
            }
        }
    }

    private static Dictionary<string, object> AccountResponse(string accountFile, bool includeCredentials)
    {
        if (!File.Exists(accountFile))
            return new Dictionary<string, object> { { "ok", true }, { "exists", false }, { "autoLogin", false }, { "employeeId", "" } };
        string[] values = LoadAccountValues(accountFile);
        var response = new Dictionary<string, object> {
            { "ok", true }, { "exists", true }, { "autoLogin", values[3] == "1" }, { "employeeId", values[0] }
        };
        if (includeCredentials)
        {
            response["credentials"] = new Dictionary<string, object> {
                { "employeeId", values[0] }, { "password1", values[1] }, { "password2", values[2] }
            };
        }
        return response;
    }

    private static void SaveAccount(string accountFile, string employeeId, string password1, string password2, bool autoLogin)
    {
        foreach (string value in new[] { employeeId, password1, password2 })
            if (value.IndexOfAny(new[] { '\r', '\n' }) >= 0)
                throw new InvalidOperationException("계정정보에는 줄바꿈을 입력할 수 없습니다.");

        byte[] clear = Encoding.UTF8.GetBytes(employeeId + "\n" + password1 + "\n" + password2 + "\n" + (autoLogin ? "1" : "0"));
        byte[] encrypted = null;
        try
        {
            encrypted = ProtectedData.Protect(clear, null, DataProtectionScope.CurrentUser);
            Directory.CreateDirectory(Path.GetDirectoryName(accountFile));
            string temporaryPath = accountFile + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(temporaryPath, Convert.ToBase64String(encrypted), new UTF8Encoding(false));
            if (File.Exists(accountFile)) File.Delete(accountFile);
            File.Move(temporaryPath, accountFile);
        }
        finally
        {
            Array.Clear(clear, 0, clear.Length);
            if (encrypted != null) Array.Clear(encrypted, 0, encrypted.Length);
        }
    }

    private static string[] LoadAccountValues(string accountFile)
    {
        string protectedText = File.ReadAllText(accountFile, Encoding.UTF8).Trim();
        byte[] encrypted;
        try { encrypted = Convert.FromBase64String(protectedText); }
        catch { throw new InvalidOperationException("저장된 계정정보 형식이 올바르지 않습니다."); }
        byte[] clear;
        try { clear = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser); }
        catch { throw new InvalidOperationException("저장된 계정정보를 현재 Windows 사용자로 복호화하지 못했습니다."); }
        try
        {
            string[] values = Encoding.UTF8.GetString(clear).Split(new[] { '\n' });
            if (values.Length < 4 || values.Take(3).Any(String.IsNullOrWhiteSpace))
                throw new InvalidOperationException("저장된 계정정보에 사번과 비밀번호가 모두 필요합니다.");
            values[0] = values[0].Trim();
            values[3] = values[3].Trim();
            return values;
        }
        finally
        {
            Array.Clear(clear, 0, clear.Length);
            Array.Clear(encrypted, 0, encrypted.Length);
        }
    }

    private static Dictionary<string, object> ReadDictionary(Dictionary<string, object> message, string key)
    {
        object value;
        var result = message.TryGetValue(key, out value) ? value as Dictionary<string, object> : null;
        if (result == null) throw new InvalidOperationException("계정정보 요청 형식이 올바르지 않습니다.");
        return result;
    }

    private static string ReadRequiredCredential(Dictionary<string, object> credentials, string key, string label)
    {
        object value;
        string text = credentials.TryGetValue(key, out value) ? Convert.ToString(value) : "";
        if (String.IsNullOrWhiteSpace(text)) throw new InvalidOperationException(label + "를 입력하세요.");
        return text;
    }

    private static void StartBridgeWorker(Stream output)
    {
        Directory.CreateDirectory(BridgeDirectory);
        File.WriteAllText(Path.Combine(BridgeDirectory, "bridge.ready"),
            Process.GetCurrentProcess().Id.ToString(), new UTF8Encoding(false));
        File.WriteAllText(Path.Combine(BridgeDirectory, "bridge.version"),
            BridgeProtocolVersion, new UTF8Encoding(false));
        // bridge.version은 기존 조회도우미가 "3"으로 정확히 비교하므로 올리지 않는다.
        // 추가 기능은 bridge.features로 알린다(통합자동화가 확인).
        File.WriteAllText(Path.Combine(BridgeDirectory, "bridge.features"),
            BridgeFeatures, new UTF8Encoding(false));
        var thread = new Thread(() => BridgeWorker(output));
        thread.IsBackground = true;
        thread.Start();
    }

    private static void BridgeWorker(Stream output)
    {
        while (true)
        {
            try
            {
                foreach (string requestPath in Directory.GetFiles(BridgeDirectory, "*.request"))
                {
                    string requestId = Path.GetFileNameWithoutExtension(requestPath);
                    string processingPath = Path.Combine(BridgeDirectory, requestId + ".processing");
                    try { File.Move(requestPath, processingPath); }
                    catch (IOException) { continue; }
                    try
                    {
                        string[] lines = File.ReadAllLines(processingPath, Encoding.UTF8);
                        string action = lines.Length > 0 ? lines[0].Trim() : "";
                        string indexes = lines.Length > 1 ? lines[1].Trim() : "";
                        var request = new Dictionary<string, object> {
                            { "type", "bridge.request" }, { "requestId", requestId },
                            { "action", action }, { "indexes", indexes }
                        };
                        if (action == "login")
                        {
                            string protectedCredentials = lines.Length > 2 ? lines[2].Trim() : "";
                            request["credentials"] = UnprotectCredentials(protectedCredentials);
                        }
                        else if (ProtectedRequestActions.Contains(action))
                        {
                            // 세션 쿠키처럼 민감한 요청 본문은 DPAPI 암호문으로만 파일에 기록된다.
                            string protectedPayload = lines.Length > 2 ? lines[2].Trim() : "";
                            request["protectedPayload"] = UnprotectText(protectedPayload);
                        }
                        if (ProtectedResponseActions.Contains(action))
                            ProtectedResponseRequests[requestId] = true;
                        WriteMessageSynchronized(output, Json.Serialize(request));
                    }
                    catch (Exception error)
                    {
                        WriteBridgeError(requestId, error.Message);
                    }
                    finally
                    {
                        try { File.Delete(processingPath); } catch { }
                    }
                }
            }
            catch { }
            Thread.Sleep(100);
        }
    }

    private static void CleanupBridge(bool bridgeMode)
    {
        if (!bridgeMode) return;
        try
        {
            string readyPath = Path.Combine(BridgeDirectory, "bridge.ready");
            if (!File.Exists(readyPath)) return;
            string ownerPid = File.ReadAllText(readyPath, Encoding.UTF8).Trim();
            if (ownerPid == Process.GetCurrentProcess().Id.ToString())
            {
                File.Delete(readyPath);
                string versionPath = Path.Combine(BridgeDirectory, "bridge.version");
                if (File.Exists(versionPath)) File.Delete(versionPath);
                string featuresPath = Path.Combine(BridgeDirectory, "bridge.features");
                if (File.Exists(featuresPath)) File.Delete(featuresPath);
            }
        }
        catch { }
    }

    private static Dictionary<string, object> UnprotectCredentials(string protectedText)
    {
        if (String.IsNullOrWhiteSpace(protectedText)) throw new InvalidOperationException("로그인 계정정보가 없습니다.");
        byte[] encrypted;
        try { encrypted = Convert.FromBase64String(protectedText); }
        catch { throw new InvalidOperationException("암호화된 계정정보 형식이 올바르지 않습니다."); }
        byte[] clear;
        try { clear = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser); }
        catch { throw new InvalidOperationException("Windows DPAPI 계정정보를 복호화하지 못했습니다. 현재 Windows 사용자로 다시 입력하세요."); }
        string[] values = Encoding.UTF8.GetString(clear).Split(new[] { '\n' });
        Array.Clear(clear, 0, clear.Length);
        if (values.Length < 3 || values.Take(3).Any(String.IsNullOrWhiteSpace))
            throw new InvalidOperationException("암호화된 계정정보에 사번과 비밀번호가 모두 필요합니다.");
        return new Dictionary<string, object> {
            { "employeeId", values[0].Trim() }, { "password1", values[1] }, { "password2", values[2] }
        };
    }

    private static void WriteBridgeResponse(Dictionary<string, object> message)
    {
        string requestId = message.ContainsKey("requestId") ? Convert.ToString(message["requestId"]) : "";
        if (String.IsNullOrWhiteSpace(requestId) || requestId.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return;
        bool ok = message.ContainsKey("ok") && Convert.ToBoolean(message["ok"]);
        bool protectResponse;
        ProtectedResponseRequests.TryRemove(requestId, out protectResponse);
        string payload = message.ContainsKey("payload") ? Convert.ToString(message["payload"]) : "";
        // 세션 쿠키 응답은 평문 대신 현재 Windows 사용자 DPAPI 암호문(Base64)으로 기록한다.
        if (ok && protectResponse) payload = "DPAPI:" + ProtectText(payload);
        string content = ok
            ? "OK\n" + payload
            : "ERROR\n" + ToBase64(message.ContainsKey("error") ? Convert.ToString(message["error"]) : "확장 프로그램 요청이 실패했습니다.");
        WriteBridgeFile(requestId, content);
    }

    private static string ProtectText(string value)
    {
        byte[] clear = Encoding.UTF8.GetBytes(value ?? "");
        try { return Convert.ToBase64String(ProtectedData.Protect(clear, null, DataProtectionScope.CurrentUser)); }
        finally { Array.Clear(clear, 0, clear.Length); }
    }

    private static string UnprotectText(string protectedText)
    {
        if (String.IsNullOrWhiteSpace(protectedText)) throw new InvalidOperationException("암호화된 요청 본문이 없습니다.");
        byte[] encrypted;
        try { encrypted = Convert.FromBase64String(protectedText); }
        catch { throw new InvalidOperationException("암호화된 요청 본문 형식이 올바르지 않습니다."); }
        byte[] clear;
        try { clear = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser); }
        catch { throw new InvalidOperationException("Windows DPAPI 요청 본문을 복호화하지 못했습니다."); }
        try { return Encoding.UTF8.GetString(clear); }
        finally { Array.Clear(clear, 0, clear.Length); }
    }

    private static void WriteBridgeError(string requestId, string error)
    {
        WriteBridgeFile(requestId, "ERROR\n" + ToBase64(error));
    }

    private static void WriteBridgeEvent(Dictionary<string, object> message)
    {
        if (!IsWebViewListenerReady()) return;
        object payload;
        if (!message.TryGetValue("message", out payload) || payload == null) return;
        string eventId = Process.GetCurrentProcess().Id + "_" + Guid.NewGuid().ToString("N");
        string eventPath = Path.Combine(BridgeDirectory, eventId + ".event");
        string temporaryPath = eventPath + ".tmp";
        File.WriteAllText(temporaryPath, Json.Serialize(payload), new UTF8Encoding(false));
        File.Move(temporaryPath, eventPath);
    }

    private static bool IsWebViewListenerReady()
    {
        string listenerPath = Path.Combine(BridgeDirectory, "webview.ready");
        try
        {
            if (!File.Exists(listenerPath)) return false;
            int listenerPid;
            if (!Int32.TryParse(File.ReadAllText(listenerPath, Encoding.UTF8).Trim(), out listenerPid)) return false;
            Process.GetProcessById(listenerPid);
            return true;
        }
        catch
        {
            try { if (File.Exists(listenerPath)) File.Delete(listenerPath); } catch { }
            return false;
        }
    }

    private static void WriteBridgeFile(string requestId, string content)
    {
        string responsePath = Path.Combine(BridgeDirectory, requestId + ".response");
        string temporaryPath = responsePath + ".tmp";
        File.WriteAllText(temporaryPath, content, new UTF8Encoding(false));
        if (File.Exists(responsePath)) File.Delete(responsePath);
        File.Move(temporaryPath, responsePath);
    }

    private static string ToBase64(string value)
    {
        return Convert.ToBase64String(Encoding.UTF8.GetBytes(value ?? ""));
    }

    private static string[] ReadStringArray(Dictionary<string, object> message, string key)
    {
        object value;
        if (!message.TryGetValue(key, out value) || value == null) return new string[0];
        var values = value as System.Collections.IEnumerable;
        if (values == null || value is string) return new string[0];
        return values.Cast<object>().Select(item => Convert.ToString(item) ?? "").ToArray();
    }

    private static int RunAutomaticCirculation(string[] titles)
    {
        EnsureNativeAutomation();
        HandyWindow = WaitForDocument(titles[0], 15000);
        // 첫 문서의 도구모음 구성이 끝날 때까지 잠시 기다린다.
        using (var watcher = new TransitionWatcher(HandyWindow)) watcher.WaitForQuiet(5000, 400);
        int readCount = 1;
        for (int index = 1; index < titles.Length; index++)
        {
            // 제목은 같은 문서명이 연속되거나 공백 표기가 달라 신뢰할 수 없으므로,
            // HANDY가 문서를 바꿀 때마다 도구모음을 다시 만드는 이벤트로 전환을 판단한다.
            using (var watcher = new TransitionWatcher(HandyWindow))
            {
                InvokeButtonWithRetry("다음문서", 10000);
                if (!watcher.WaitForTransition(15000))
                    throw new TimeoutException("HANDY 다음 문서 전환 시간 초과: " + titles[index]);
            }
            readCount++;
        }

        Thread.Sleep(500);
        IUIAutomationElement next = FindButton("다음문서");
        IUIAutomationElement close = FindButton("닫기");
        try
        {
            if (close != null && close.CurrentIsEnabled != 0 && (next == null || next.CurrentIsEnabled == 0))
                Invoke(close, "닫기");
        }
        finally
        {
            ReleaseComObject(next);
            ReleaseComObject(close);
        }
        return readCount;
    }

    private static IntPtr WaitForDocument(string title, int timeoutMilliseconds)
    {
        Stopwatch timer = Stopwatch.StartNew();
        while (timer.ElapsedMilliseconds < timeoutMilliseconds)
        {
            IntPtr window = FindHandyWindow(title);
            if (window != IntPtr.Zero) return window;
            Thread.Sleep(100);
        }
        throw new TimeoutException("HANDY 문서 열기 시간 초과: " + title);
    }

    // 목록의 제목은 연속 공백이 한 칸으로 줄어 있지만 HANDY 창 제목은 기안자가 입력한 그대로이므로
    // 공백을 모두 제거한 뒤 비교한다.
    private static string NormalizeTitle(string value)
    {
        return new string((value ?? "").Where(character => !Char.IsWhiteSpace(character)).ToArray());
    }

    private static bool TitleMatches(string windowTitle, string expectedTitle)
    {
        return NormalizeTitle(windowTitle).IndexOf(NormalizeTitle(expectedTitle), StringComparison.CurrentCultureIgnoreCase) >= 0;
    }

    private static string GetWindowClassName(IntPtr window)
    {
        var buffer = new StringBuilder(128);
        GetClassName(window, buffer, buffer.Capacity);
        return buffer.ToString();
    }

    // Process.MainWindowHandle은 도구모음 툴팁이 떠 있는 동안 문서 창을 가리키지 않을 수 있어
    // HANDY 문서 창 클래스로 직접 찾는다. expectedTitle이 null이면 가장 앞에 있는 문서 창을 반환한다.
    private static IntPtr FindHandyWindow(string expectedTitle)
    {
        IntPtr found = IntPtr.Zero;
        EnumWindows((window, parameter) =>
        {
            if (!IsWindowVisible(window) || GetWindowClassName(window) != HandyWindowClass) return true;
            if (expectedTitle != null)
            {
                var text = new StringBuilder(512);
                GetWindowText(window, text, text.Capacity);
                if (!TitleMatches(text.ToString(), expectedTitle)) return true;
            }
            found = window;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    private static IntPtr CurrentHandyWindow()
    {
        if (HandyWindow == IntPtr.Zero || !IsWindow(HandyWindow)) HandyWindow = FindHandyWindow(null);
        return HandyWindow;
    }

    private const string HandyWindowClass = "XSView8WndClass";
    private const uint EventObjectCreate = 0x8000;
    private const uint EventObjectDestroy = 0x8001;
    private const uint EventObjectReorder = 0x8004;
    private const uint EventObjectStateChange = 0x800A;
    private const uint EventObjectNameChange = 0x800C;
    private const int ObjectIdWindow = 0;
    private const int ObjectIdClient = -4;
    private static IntPtr HandyWindow;

    private delegate void WinEventProc(IntPtr hook, uint eventType, IntPtr window, int objectId, int childId, uint thread, uint time);
    private delegate bool EnumWindowsProc(IntPtr window, IntPtr parameter);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeMessage
    {
        public IntPtr Window; public uint Message; public IntPtr WParam; public IntPtr LParam; public uint Time; public int X; public int Y;
    }

    [DllImport("user32.dll")] private static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr module, WinEventProc callback, uint processId, uint threadId, uint flags);
    [DllImport("user32.dll")] private static extern bool UnhookWinEvent(IntPtr hook);
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr parameter);
    [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder buffer, int capacity);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr window, StringBuilder buffer, int capacity);
    [DllImport("user32.dll")] private static extern bool PeekMessage(out NativeMessage message, IntPtr window, uint filterMin, uint filterMax, uint remove);
    [DllImport("user32.dll")] private static extern bool TranslateMessage(ref NativeMessage message);
    [DllImport("user32.dll")] private static extern IntPtr DispatchMessage(ref NativeMessage message);
    [DllImport("user32.dll")] private static extern uint MsgWaitForMultipleObjectsEx(uint count, IntPtr handles, uint milliseconds, uint wakeMask, uint flags);

    // HANDY 문서 창이 문서를 바꿀 때 내보내는 접근성 이벤트를 받아 전환 완료 시점을 판단한다.
    // 관찰된 순서: 첨부 목록 재생성 → 창 제목 설정 → 도구모음 버튼 전체 재생성 → 버튼 상태 최종 갱신.
    // 이벤트는 훅을 건 스레드의 메시지 큐로 전달되므로 대기 중에 메시지를 직접 펌프한다.
    private sealed class TransitionWatcher : IDisposable
    {
        private const int SettledQuietMilliseconds = 300;
        private const int RebuiltOnlyQuietMilliseconds = 1500;
        private readonly IntPtr window;
        private readonly WinEventProc callback;
        private readonly Stopwatch clock = Stopwatch.StartNew();
        private IntPtr hook;
        private long lastActivity;
        private bool toolbarRebuilt;
        private bool stateUpdatedAfterRebuild;

        public TransitionWatcher(IntPtr window)
        {
            this.window = window;
            uint processId;
            GetWindowThreadProcessId(window, out processId);
            if (processId == 0) throw new InvalidOperationException("HANDY 문서 창을 찾지 못했습니다.");
            callback = OnEvent;
            // WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS
            hook = SetWinEventHook(EventObjectCreate, EventObjectNameChange, IntPtr.Zero, callback, processId, 0, 2);
            if (hook == IntPtr.Zero) throw new InvalidOperationException("HANDY 창 이벤트를 구독하지 못했습니다.");
        }

        private void OnEvent(IntPtr eventHook, uint eventType, IntPtr source, int objectId, int childId, uint thread, uint time)
        {
            if (source == IntPtr.Zero) return;
            if (eventType == EventObjectNameChange)
            {
                if (source == window && objectId == ObjectIdWindow) lastActivity = clock.ElapsedMilliseconds;
                return;
            }
            if (eventType != EventObjectCreate && eventType != EventObjectDestroy &&
                eventType != EventObjectReorder && eventType != EventObjectStateChange) return;
            string className = GetWindowClassName(source);
            if (className == "ToolbarWindow32")
            {
                if (eventType == EventObjectCreate && objectId == ObjectIdClient && childId != 0) toolbarRebuilt = true;
                else if (eventType == EventObjectStateChange && toolbarRebuilt) stateUpdatedAfterRebuild = true;
                lastActivity = clock.ElapsedMilliseconds;
            }
            else if (className == "SysListView32")
            {
                lastActivity = clock.ElapsedMilliseconds;
            }
        }

        // 도구모음이 다시 만들어지고 버튼 상태 갱신까지 끝난 뒤 이벤트가 잠잠해지면 전환 완료로 본다.
        public bool WaitForTransition(int timeoutMilliseconds)
        {
            long start = clock.ElapsedMilliseconds;
            while (clock.ElapsedMilliseconds - start < timeoutMilliseconds)
            {
                Pump();
                long quiet = clock.ElapsedMilliseconds - lastActivity;
                if (toolbarRebuilt && stateUpdatedAfterRebuild && quiet >= SettledQuietMilliseconds) return true;
                // 버튼 상태 갱신 이벤트가 오지 않는 문서를 위한 보정이다.
                if (toolbarRebuilt && quiet >= RebuiltOnlyQuietMilliseconds) return true;
                WaitForMessage(30);
            }
            return false;
        }

        // 이벤트가 quietMilliseconds 동안 없으면 반환한다. 최대 timeoutMilliseconds까지만 기다린다.
        public void WaitForQuiet(int timeoutMilliseconds, int quietMilliseconds)
        {
            long start = clock.ElapsedMilliseconds;
            lastActivity = start;
            while (clock.ElapsedMilliseconds - start < timeoutMilliseconds)
            {
                Pump();
                if (clock.ElapsedMilliseconds - lastActivity >= quietMilliseconds) return;
                WaitForMessage(30);
            }
        }

        private static void Pump()
        {
            NativeMessage message;
            while (PeekMessage(out message, IntPtr.Zero, 0, 0, 1))
            {
                TranslateMessage(ref message);
                DispatchMessage(ref message);
            }
        }

        private static void WaitForMessage(uint milliseconds)
        {
            // QS_ALLINPUT, MWMO_INPUTAVAILABLE
            MsgWaitForMultipleObjectsEx(0, IntPtr.Zero, milliseconds, 0x04FF, 0x0004);
        }

        public void Dispose()
        {
            if (hook == IntPtr.Zero) return;
            UnhookWinEvent(hook);
            hook = IntPtr.Zero;
            GC.KeepAlive(callback);
        }
    }

    private static void InvokeButtonWithRetry(string name, int timeoutMilliseconds)
    {
        Stopwatch timer = Stopwatch.StartNew();
        Exception lastError = null;
        while (timer.ElapsedMilliseconds < timeoutMilliseconds)
        {
            IUIAutomationElement button = FindButton(name);
            try
            {
                if (button != null && button.CurrentIsEnabled != 0)
                {
                    Invoke(button, name);
                    return;
                }
            }
            catch (Exception error)
            {
                // HANDY가 문서를 전환하는 짧은 순간에는 이전 요소가 무효화될 수 있다.
                // 네이티브 CUIAutomation8에서 요소를 새로 받아 다시 시도한다.
                lastError = error;
            }
            finally { ReleaseComObject(button); }
            Thread.Sleep(100);
        }
        string detail = lastError == null ? "" : " (마지막 오류: " + lastError.Message + ")";
        throw new TimeoutException("HANDY '" + name + "' 버튼 실행 시간이 초과되었습니다." + detail);
    }

    private static void EnsureNativeAutomation()
    {
        if (NativeAutomation == null) NativeAutomation = new CUIAutomation8();
    }

    private static IUIAutomationElement FindButton(string name)
    {
        IntPtr handle = CurrentHandyWindow();
        if (handle != IntPtr.Zero)
        {
            IUIAutomationElement window = null;
            IUIAutomationCondition nameCondition = null;
            IUIAutomationCondition typeCondition = null;
            IUIAutomationCondition buttonCondition = null;
            try
            {
                window = NativeAutomation.ElementFromHandle(handle);
                nameCondition = NativeAutomation.CreatePropertyCondition(UIA_PropertyIds.UIA_NamePropertyId, name);
                typeCondition = NativeAutomation.CreatePropertyCondition(
                    UIA_PropertyIds.UIA_ControlTypePropertyId, UIA_ControlTypeIds.UIA_ButtonControlTypeId);
                buttonCondition = NativeAutomation.CreateAndCondition(nameCondition, typeCondition);
                IUIAutomationElement element = window.FindFirst(TreeScope.TreeScope_Descendants, buttonCondition);
                if (element != null) return element;
            }
            catch { }
            finally
            {
                ReleaseComObject(buttonCondition);
                ReleaseComObject(typeCondition);
                ReleaseComObject(nameCondition);
                ReleaseComObject(window);
            }
        }
        return null;
    }

    private static void Invoke(IUIAutomationElement element, string name)
    {
        object patternObject = null;
        try
        {
            patternObject = element.GetCurrentPattern(UIA_PatternIds.UIA_InvokePatternId);
            IUIAutomationInvokePattern pattern = patternObject as IUIAutomationInvokePattern;
            if (pattern == null) throw new InvalidOperationException("HANDY '" + name + "' 버튼을 실행할 수 없습니다.");
            pattern.Invoke();
        }
        finally { ReleaseComObject(patternObject); }
    }

    private static void ReleaseComObject(object value)
    {
        if (value == null || !Marshal.IsComObject(value)) return;
        try { Marshal.ReleaseComObject(value); } catch { }
    }

    private static byte[] ReadExact(Stream input, int count)
    {
        byte[] buffer = new byte[count];
        int offset = 0;
        while (offset < count)
        {
            int read = input.Read(buffer, offset, count - offset);
            if (read == 0)
            {
                if (offset == 0) return null;
                throw new EndOfStreamException();
            }
            offset += read;
        }
        return buffer;
    }

    private static void WriteMessage(Stream output, string json)
    {
        byte[] payload = Encoding.UTF8.GetBytes(json);
        byte[] length = BitConverter.GetBytes(payload.Length);
        output.Write(length, 0, length.Length);
        output.Write(payload, 0, payload.Length);
        output.Flush();
    }

    private static void WriteMessageSynchronized(Stream output, string json)
    {
        lock (OutputLock) WriteMessage(output, json);
    }
}
