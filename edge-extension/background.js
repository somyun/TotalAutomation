import { runWorkLogJob, readWorkLogHeader } from "./worklog-runner.js";

const PORTAL = "https://btcep.humetro.busan.kr";
const MIS = "https://mis.humetro.busan.kr/FS";
const NIW = "https://niw.humetro.busan.kr";
const HANDY_NATIVE_HOST = "kr.co.humetro.handy_launcher";
const PORTAL_KEEP_ALIVE_ALARM = "portal-session-keep-alive";
let handyNotificationSocket = null;
let handyNotificationUserId = "";
let handyNotificationConnected = false;
let handyNotificationPingTimer = 0;
let handyNotificationReconnectTimer = 0;
let employeeIdentityRetryAt = 0;
let misSessionPromise = null;
let automaticLoginPromise = null;
let sessionRecoveryPromise = null;
let sessionShutdownPromise = null;
let programSessionAttached = false;
let portalCookieSnapshot = null;
let sessionRecoveryBlocked = false;
let sessionRecoveryEpoch = 0;
let ahkBridgePort = null;
let ahkBridgeMeta = null;
let ahkBridgeRows = [];
const badgePageKinds = new Map();
const mailPopupPayloads = new Map();

chrome.action.onClicked.addListener(() => openApp());
const headerRulesReady = installHeaderRules();
ensureSessionKeepAliveAlarm();
connectAhkBridge();

function connectAhkBridge() {
  try {
    const port = chrome.runtime.connectNative(HANDY_NATIVE_HOST);
    ahkBridgePort = port;
    port.onMessage.addListener((message) => {
      if (message?.type !== "bridge.request") return;
      handleAhkBridgeRequest(message)
        .then((payload) => port.postMessage({ type: "bridge.response", requestId: message.requestId, ok: true, payload }))
        .catch((error) => port.postMessage({ type: "bridge.response", requestId: message.requestId, ok: false, error: error?.message || String(error) }));
    });
    port.onDisconnect.addListener(() => {
      if (ahkBridgePort === port) ahkBridgePort = null;
      setTimeout(connectAhkBridge, 1500);
    });
    port.postMessage({ type: "bridge.init", clientVersion: 4 });
  } catch {
    setTimeout(connectAhkBridge, 1500);
  }
}

// 2026-12-04 비전자문서 분석용 임시 캡처가 남긴 기록(세션 키 포함)을 정리한다.
chrome.storage.local.get(null).then((all) => {
  const keys = Object.keys(all).filter((key) => key.startsWith("codexCapture:"));
  if (keys.length) return chrome.storage.local.remove(keys);
}).catch(() => {});

function broadcastUiMessage(message) {
  chrome.runtime.sendMessage(message).catch(() => {});
  try { ahkBridgePort?.postMessage({ type: "bridge.event", message }); } catch {}
}

async function handleAhkBridgeRequest(message) {
  await headerRulesReady;
  const action = String(message.action || "");
  if (action === "webview") {
    let request;
    try {
      request = JSON.parse(base64Utf8Decode(String(message.indexes || "")));
    } catch {
      throw new Error("WebView2 요청 형식이 올바르지 않습니다.");
    }
    const data = await handleMessage(request);
    return base64Utf8(JSON.stringify({ ok: true, data }));
  }
  if (action === "session") {
    const status = await getSessionStatus();
    return status.portal ? `1\t${base64Utf8(status.employeeId || "")}` : "0";
  }
  if (action === "logout") {
    await logout();
    ahkBridgeMeta = null;
    ahkBridgeRows = [];
    return "LOGGED_OUT";
  }
  if (action === "logoutIfUnused") {
    const result = await logoutIfUnused();
    if (result.loggedOut) {
      ahkBridgeMeta = null;
      ahkBridgeRows = [];
    }
    return result.loggedOut ? "LOGGED_OUT" : `KEPT_OPEN_TABS\t${result.openTabs}`;
  }
  if (action === "login") {
    const credentials = message.credentials || {};
    const status = await getSessionStatus();
    if (status.portal) return `1\t${base64Utf8(status.employeeId || "")}`;
    const loginResult = await login(credentials);
    if (loginResult?.loginOutcome === "passwordChangeRequired") throw new Error("포털 1차 비밀번호 변경이 필요합니다.");
    return `1\t${base64Utf8(loginResult.employeeId || credentials.employeeId || "")}`;
  }
  if (action === "refresh") {
    const status = await getSessionStatus();
    if (!status.portal) throw new Error("포털 로그인이 필요합니다. 공람도우미를 다시 실행하세요.");
    ahkBridgeMeta = await prepareHandy();
    ahkBridgeRows = await fetchAllHandyRowsForBridge("wait", ahkBridgeMeta);
    return [String(ahkBridgeRows.length), ...ahkBridgeRows.map((item) => [
      item.DocumentType, item.Title, item.OriginalDrafter || item.Drafter, item.DraftDate, item.Circulator
    ].map(base64Utf8).join("\t"))].join("\n");
  }
  // --- 통합자동화(Main.exe) 세션 공유 ---
  // 통합자동화는 별도 로그인 대신 이 Edge 프로필의 통합포털 세션을 가져다 쓴다.
  // 쿠키 원문은 Native Host가 Windows DPAPI로 암호화한 뒤 응답 파일에 기록한다.
  if (action === "cookies.export") {
    return JSON.stringify(await exportSessionCookies(String(message.indexes || "")));
  }
  if (action === "cookies.import") {
    let cookies;
    try {
      cookies = JSON.parse(String(message.protectedPayload || ""));
    } catch {
      throw new Error("가져올 세션 쿠키 형식이 올바르지 않습니다.");
    }
    return String(await importSessionCookies(cookies));
  }
  if (action === "worklog.open") {
    let params;
    try {
      params = JSON.parse(base64Utf8Decode(String(message.indexes || "")));
    } catch {
      throw new Error("업무일지 열기 요청 형식이 올바르지 않습니다.");
    }
    return base64Utf8(JSON.stringify(await openWorkLogWindow(params)));
  }
  if (action === "worklog.focus") {
    const [tabText, token] = String(message.indexes || "").split(":");
    return String(await focusWorkLogPopup(Number(tabText) || 0, String(token || "")));
  }
  if (action === "worklog.find" || action === "worklog.run") {
    let params;
    try {
      params = JSON.parse(base64Utf8Decode(String(message.indexes || "")));
    } catch {
      throw new Error("업무일지 요청 형식이 올바르지 않습니다.");
    }
    const result = action === "worklog.find" ? await findWorkLogPopup(params) : await runWorkLogInPopup(params);
    return base64Utf8(JSON.stringify(result));
  }
  if (!ahkBridgeMeta?.K || !ahkBridgeRows.length) throw new Error("공람대기 목록을 먼저 새로고침하세요.");
  const indexes = String(message.indexes || "").split(",").map(Number)
    .filter((index) => Number.isInteger(index) && index >= 1 && index <= ahkBridgeRows.length);
  const selected = indexes.map((index) => ahkBridgeRows[index - 1]);
  if (!selected.length) throw new Error("선택한 문서를 찾지 못했습니다. 목록을 새로고침하세요.");
  if (action === "open") {
    await requestHandyClientUrl("wait", selected[0], [selected[0]], ahkBridgeMeta);
    return "OPENED";
  }
  if (action === "auto") {
    const result = await requestHandyClientUrl("wait", selected[0], selected, ahkBridgeMeta, selected.map((item) => item.Title));
    return String(result.readCount || selected.length);
  }
  throw new Error("지원하지 않는 공람도우미 요청입니다.");
}

const SESSION_COOKIE_DOMAIN = "humetro.busan.kr";
const WORKLOG_LIST_URL_PATTERN = /^http:\/\/ep\.humetro\.busan\.kr\/irj\/portal\?/i;

function isSessionCookieDomain(domain) {
  const host = String(domain || "").replace(/^\./, "").toLowerCase();
  return host === SESSION_COOKIE_DOMAIN || host.endsWith(`.${SESSION_COOKIE_DOMAIN}`);
}

// 현재 Edge에 로그인된 사번이 요청한 사번과 같을 때만 *.humetro.busan.kr 쿠키를 내보낸다.
async function exportSessionCookies(expectedEmployeeId) {
  const employeeId = String(expectedEmployeeId || "").trim();
  if (!/^\d+$/.test(employeeId)) throw new Error("세션을 요청한 사번 형식이 올바르지 않습니다.");
  const status = await getSessionStatus();
  if (!status.portal) throw new Error("EDGE_NOT_LOGGED_IN: Edge에 통합포털 로그인 세션이 없습니다.");
  if (status.employeeId !== employeeId)
    throw new Error(`EDGE_ACCOUNT_MISMATCH: Edge에 다른 사번(${status.employeeId || "확인 불가"})으로 로그인되어 있습니다.`);
  const cookies = (await chrome.cookies.getAll({ domain: SESSION_COOKIE_DOMAIN }))
    .filter((cookie) => isSessionCookieDomain(cookie.domain))
    .map((cookie) => ({
      name: cookie.name, value: cookie.value, domain: cookie.domain, path: cookie.path || "/",
      secure: cookie.secure, httpOnly: cookie.httpOnly, hostOnly: cookie.hostOnly,
      sameSite: cookie.sameSite, session: cookie.session,
      expirationDate: cookie.session ? undefined : cookie.expirationDate
    }));
  return { employeeId, cookies };
}

// 통합자동화가 새로 준비한 세션 쿠키(예: EP/MIS)를 Edge에도 반영해 같은 세션을 쓰게 한다.
async function importSessionCookies(cookies) {
  if (!Array.isArray(cookies)) throw new Error("가져올 세션 쿠키 목록이 없습니다.");
  let imported = 0;
  for (const cookie of cookies) {
    if (!cookie || !cookie.name || !isSessionCookieDomain(cookie.domain)) continue;
    const host = String(cookie.domain).replace(/^\./, "");
    const details = {
      url: `${cookie.secure ? "https" : "http"}://${host}${cookie.path || "/"}`,
      name: String(cookie.name), value: String(cookie.value ?? ""), path: cookie.path || "/",
      secure: Boolean(cookie.secure), httpOnly: Boolean(cookie.httpOnly)
    };
    if (!cookie.hostOnly) details.domain = cookie.domain;
    if (["no_restriction", "lax", "strict", "unspecified"].includes(cookie.sameSite)) details.sameSite = cookie.sameSite;
    if (!cookie.session && Number(cookie.expirationDate) > 0) details.expirationDate = Number(cookie.expirationDate);
    try {
      await chrome.cookies.set(details);
      imported += 1;
    } catch {
      // 한 쿠키가 거부되어도 나머지는 반영한다(결과 개수로 판단).
    }
  }
  return imported;
}

// 업무일지 목록을 사용자 Edge 새 탭에 열고 (1) 부서 조회(BOOKSCH) 응답을 사용자 설정 분소로 대체한 뒤
// (2) 상세 팝업을 연다. chrome.debugger는 쓰지 않는다(Edge가 모든 창에 '디버깅 중' 안내 줄을 띄우므로).
// 부서 조회 응답은 목록 페이지 프레임이 열리는 즉시 페이지 안 XMLHttpRequest를 가로채 대체한다.
async function openWorkLogWindow(params) {
  const listUrl = String(params?.listUrl || "");
  if (!WORKLOG_LIST_URL_PATTERN.test(listUrl)) throw new Error("허용되지 않은 업무일지 주소입니다.");
  const mode = params?.mode === "mod" ? "MOD" : "REG";
  const iljino = String(params?.iljino || "");
  if (mode === "MOD" && !params?.skipPopup && !/^[0-9A-Za-z]+$/.test(iljino)) throw new Error("업무일지 번호 형식이 올바르지 않습니다.");
  const fakeBody = params?.fakeBody ? base64Utf8Decode(String(params.fakeBody)) : "";
  const skipPopup = Boolean(params?.skipPopup);

  // 재시도(로그인 화면으로 넘어갔던 경우)는 앞서 연 목록 탭을 그대로 다시 쓴다(로그인 화면 탭이 남지 않게).
  const reuseTabId = Number(params?.tabId) || 0;
  const reusable = reuseTabId ? await chrome.tabs.get(reuseTabId).catch(() => null) : null;
  const normalWindows = reusable ? [] : await chrome.windows.getAll({ windowTypes: ["normal"] });
  const targetWindow = normalWindows.find((window) => window.focused) || normalWindows.at(-1);
  let tab;
  if (reusable) {
    tab = reusable;
    await chrome.tabs.update(tab.id, { active: true }).catch(() => {});
    await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
  } else if (targetWindow) {
    tab = await chrome.tabs.create({ windowId: targetWindow.id, url: "about:blank", active: true });
    await chrome.windows.update(targetWindow.id, { focused: true, state: "maximized" });
  } else {
    const created = await chrome.windows.create({ url: "about:blank", type: "normal", focused: true, state: "maximized" });
    tab = created.tabs[0];
  }

  const onCommitted = (details) => {
    if (details.tabId !== tab.id || !fakeBody || !/^https?:/i.test(details.url || "")) return;
    chrome.scripting.executeScript({
      target: { tabId: tab.id, frameIds: [details.frameId] }, world: "MAIN", injectImmediately: true,
      func: installBookschHook, args: [fakeBody]
    }).catch(() => {});
  };
  const fulfilledInTab = async () => {
    try {
      const results = await chrome.scripting.executeScript({
        target: { tabId: tab.id, allFrames: true }, world: "MAIN", func: () => Boolean(window.__taBookDone)
      });
      return results.some((item) => item?.result === true);
    } catch {
      return false;
    }
  };

  chrome.webNavigation.onCommitted.addListener(onCommitted);
  try {
    await chrome.tabs.update(tab.id, { url: listUrl });
    // EP 세션(로그온 티켓)이 Edge에서 끊겨 있으면 목록 대신 통합로그인 화면으로 넘어간다.
    // 그때는 기다리지 않고 바로 알려 통합자동화가 세션을 다시 맞춘 뒤 같은 탭에서 재시도하게 한다.
    const login = createLoginWatcher(tab.id);
    let fulfilled = false;
    if (fakeBody) {
      await waitUntil(async () => {
        if (await login.landed()) return true;
        fulfilled = await fulfilledInTab();
        return fulfilled;
      }, 15000);
    }
    if (!fulfilled && await login.landed()) return { state: "login_required", fulfilled, tabId: tab.id, popupTabId: 0 };
    if (skipPopup) return { state: "list_ready", fulfilled, tabId: tab.id };

    // 상세창은 포털 함수(fn_detail_open: window.open + 양식 전송) 대신 직접 연다.
    // 스크립트로 연 창은 팝업 차단에 걸리고, 같은 이름의 창이 있으면 새 탭 없이 재사용되어 찾기 어렵기 때문이다.
    // 목록 작업 영역의 WorkLogForm 값을 읽어, 열린 상세창이 있으면 그 창에서, 없으면 확장이 만든 포털 빈 창에서 같은 값을 전송한다.
    const form = await readListForm(tab.id, mode, iljino, fulfilled ? null : login);
    if (form.state === "login_required") return { state: "login_required", fulfilled, tabId: tab.id, popupTabId: 0 };
    const trace = { state: form.state, detail: form.detail || "", error: form.error || "" };
    if (form.state !== "form_ready") return { state: trace.state, trace, fulfilled, tabId: tab.id, popupTabId: 0 };
    const popupTabId = await preparePopupTab(await readScreenArea(tab.id));
    await chrome.scripting.executeScript({
      target: { tabId: popupTabId, frameIds: [0] }, world: "MAIN", func: submitWorkLogForm, args: [WORKLOG_REG_ACTION, form]
    });
    lastWorkLogPopupTabId = popupTabId;
    trace.state = "popup_invoked";
    return { state: trace.state, trace, fulfilled, tabId: tab.id, popupTabId };
  } finally {
    chrome.webNavigation.onCommitted.removeListener(onCommitted);
  }
}

const WORKLOG_REG_ACTION = "http://ep.humetro.busan.kr/irj/servlet/prt/portal/prtroot/kr.busan.humetro.cbo.erp.work_log.WorkLogReg";
const PORTAL_BLANK_URL = "http://ep.humetro.busan.kr/irj/servlet/prt/portal/prtroot/kr.busan.humetro.cbo.ep.mis_menu.BLANK";

// 탭이 로그인 화면(통합포털 로그인·EP 로그온)에 머물러 있는지 확인한다.
// SSO 중간 단계로 로그인 주소를 잠깐 거쳐 가는 경우를 로그인 화면으로 오인하지 않도록
// 로그인 화면이 1.2초 이상 계속 보일 때만 도착한 것으로 본다.
function createLoginWatcher(tabId, holdMs = 1200) {
  let since = 0;
  return {
    async landed() {
      if (await isLoginScreen(tabId)) {
        if (!since) since = Date.now();
        return Date.now() - since >= holdMs;
      }
      since = 0;
      return false;
    }
  };
}

const LOGIN_URL_PATTERN = /^https:\/\/btcep\.humetro\.busan\.kr\/user\/login|^https:\/\/sso\.humetro\.busan\.kr\/[^?#]*login|^https?:\/\/ep\.humetro\.busan\.kr\/irj\/portal\/login/i;

async function isLoginScreen(tabId) {
  const tab = await chrome.tabs.get(tabId).catch(() => null);
  if (!tab) return false;
  const url = String(tab.url || tab.pendingUrl || "");
  if (LOGIN_URL_PATTERN.test(url)) return true;
  if (!/^https?:\/\/[^/]*humetro\.busan\.kr\//i.test(url) || tab.status !== "complete") return false;
  try {
    // EP 로그온 화면은 주소가 /irj/portal 그대로일 수 있어 비밀번호 입력란으로 판단한다(목록 화면에는 없다).
    const [result] = await chrome.scripting.executeScript({
      target: { tabId, frameIds: [0] }, world: "MAIN",
      func: () => Boolean(document.querySelector("input[type='password'], input[name='j_password']"))
    });
    return result?.result === true;
  } catch {
    return false;
  }
}

// 목록 탭에서 상세창 양식 값을 읽는다(작업 영역이 준비될 때까지 최대 6초).
// login이 주어지면 로그인 화면에 도착했을 때 기다리지 않고 login_required를 돌려준다.
async function readListForm(tabId, modeCode, iljino, login = null) {
  let form = { state: "trace_missing" };
  const deadline = Date.now() + 6000;
  while (Date.now() < deadline) {
    if (login && await login.landed()) return { state: "login_required" };
    try {
      const [result] = await chrome.scripting.executeScript({
        target: { tabId, frameIds: [0] }, world: "MAIN", func: collectWorkLogForm, args: [modeCode, iljino]
      });
      form = result?.result || form;
    } catch (error) {
      form = { state: "javascript_error", error: String(error?.message || error) };
    }
    if (form.state === "form_ready") break;
    await delay(100);
  }
  return form;
}

// MAIN world에 주입된다. 목록 작업 영역의 WorkLogForm에 조회 방식·일지번호를 넣고 전송할 값을 모은다.
function collectWorkLogForm(modeCode, iljino) {
  try {
    const outer = document.querySelector("#ivuFrm_page0ivu1");
    if (!outer) return { state: "outer_iframe_missing" };
    const inner = outer.contentDocument?.querySelector("iframe[name='isolatedWorkArea']");
    if (!inner) return { state: "inner_iframe_missing" };
    const win = inner.contentWindow;
    const form = win.document?.WorkLogForm;
    const detail = `jquery=${!!win.$},WorkLogForm=${!!form}`;
    if (!win.$ || !form || win.document.readyState === "loading") return { state: "popup_function_not_ready", detail };
    if (modeCode === "MOD" && iljino) win.$("#V_ILJINO").val(iljino);
    win.$("#I_MODE").val(modeCode);
    const fields = [];
    for (const element of form.elements) {
      if (!element.name || element.disabled) continue;
      const type = String(element.type || "").toLowerCase();
      if (["button", "submit", "reset", "file", "image"].includes(type)) continue;
      if ((type === "checkbox" || type === "radio") && !element.checked) continue;
      if (element.tagName === "SELECT" && element.multiple) {
        for (const option of element.options) if (option.selected) fields.push([element.name, option.value]);
        continue;
      }
      fields.push([element.name, element.value]);
    }
    return {
      state: "form_ready", detail, fields, charset: win.document.characterSet || "UTF-8",
      method: form.method || "post", enctype: form.enctype || "application/x-www-form-urlencoded"
    };
  } catch (error) {
    return { state: "javascript_error", error: String(error?.message || error) };
  }
}

// 업무일지 상세창을 맨 앞으로 가져온다. Windows가 다른 프로그램의 창 전환을 막을 수 있으므로
// 창 제목에 잠시 표식(token)을 붙여 통합자동화가 그 창을 직접 활성화할 수 있게 한다(1.5초 뒤 원래 제목).
async function focusWorkLogPopup(tabId, token) {
  const id = tabId || lastWorkLogPopupTabId;
  const tab = id ? await chrome.tabs.get(id).catch(() => null) : null;
  if (!tab || !isWorkLogPopupUrl(tab.url)) return 0;
  await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
  await chrome.tabs.update(tab.id, { active: true }).catch(() => {});
  if (/^[0-9A-Za-z_]{4,40}$/.test(token)) {
    await chrome.scripting.executeScript({
      target: { tabId: tab.id, frameIds: [0] }, world: "MAIN", args: [token],
      func: (mark) => {
        const original = document.title.replace(/^\[\w+\] /, "");
        document.title = `[${mark}] ${original}`;
        setTimeout(() => { if (document.title.startsWith(`[${mark}] `)) document.title = original; }, 1500);
      }
    }).catch(() => {});
  }
  return tab.id;
}

// 목록 탭이 있는 화면의 작업 영역(작업 표시줄 제외, 창 좌표와 같은 단위). 실패하면 null.
async function readScreenArea(tabId) {
  try {
    const [result] = await chrome.scripting.executeScript({
      target: { tabId, frameIds: [0] }, world: "MAIN",
      func: () => ({ left: screen.availLeft, top: screen.availTop, width: screen.availWidth, height: screen.availHeight })
    });
    const area = result?.result;
    return area && area.width > 0 && area.height > 0 ? area : null;
  } catch {
    return null;
  }
}

// 상세창으로 쓸 탭: 열린 업무일지 상세창이 있으면 그 탭(위치 그대로), 없으면 포털 빈 페이지 팝업 창을 화면 가운데에 새로 만든다.
async function preparePopupTab(screenArea) {
  const tabs = await chrome.tabs.query({ url: WORKLOG_POPUP_URL });
  const existing = tabs.find((tab) => tab.id === lastWorkLogPopupTabId) || tabs.sort((a, b) => b.id - a.id)[0];
  if (existing) {
    await chrome.windows.update(existing.windowId, { focused: true }).catch(() => {});
    return existing.id;
  }
  const area = screenArea || { left: 0, top: 0, width: 1280, height: 900 };
  const width = Math.min(1040, area.width);
  const height = Math.min(800, area.height);
  const created = await chrome.windows.create({
    url: PORTAL_BLANK_URL, type: "popup", focused: true, width, height,
    left: Math.round(area.left + (area.width - width) / 2),
    top: Math.round(area.top + (area.height - height) / 2)
  });
  const tabId = created.tabs[0].id;
  // 빈 페이지가 포털 주소로 열려야 같은 출처로 양식을 보낼 수 있다(쿠키 포함).
  await waitUntil(async () => {
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    return !!tab && String(tab.url || "").startsWith("http://ep.humetro.busan.kr/") && tab.status === "complete";
  }, 10000);
  return tabId;
}

// MAIN world에 주입된다. 이 창에서 상세창 양식을 전송하고, 포털 응답을 기다리는 동안 안내를 띄운다.
function submitWorkLogForm(action, data) {
  window.__taLeaving = true; // 창 찾기가 곧 사라질 이전 화면을 고르지 않게 한다.
  window.name = "reg";
  try {
    const box = document.createElement("div");
    box.style.cssText = "position:fixed;inset:0;z-index:2147483647;display:flex;align-items:center;justify-content:center;flex-direction:column;gap:10px;"
      + "font:bold 15px 'Malgun Gothic',sans-serif;color:#1f3a5f;background:rgba(245,248,251,.96)";
    box.innerHTML = "<div>통합자동화 · 업무일지 화면을 불러오는 중…</div><div style='font-weight:normal;font-size:12px;color:#52606d'>포털 응답을 기다리고 있습니다. 화면이 열리면 바로 입력을 시작합니다.</div>";
    (document.body || document.documentElement).appendChild(box);
  } catch {
    // 안내 표시는 보조 기능이다.
  }
  const form = document.createElement("form");
  form.method = data.method || "post";
  form.action = action;
  form.target = "_self";
  form.enctype = data.enctype || "application/x-www-form-urlencoded";
  form.acceptCharset = data.charset || "UTF-8";
  for (const [name, value] of data.fields || []) {
    const input = document.createElement("input");
    input.type = "hidden";
    input.name = name;
    input.value = value;
    form.appendChild(input);
  }
  (document.body || document.documentElement).appendChild(form);
  HTMLFormElement.prototype.submit.call(form);
  return true;
}

// 업무일지 목록 페이지의 부서 조회(BOOKSCH) 요청 하나를 서버에 보내지 않고 준비한 응답으로 끝낸다.
// 목록 프레임이 열리는 즉시 MAIN world에 주입된다(바깥 변수를 쓰지 않는다).
function installBookschHook(body) {
  if (window.__taBookHook) return;
  window.__taBookHook = true;
  const proto = XMLHttpRequest.prototype;
  const open = proto.open;
  const send = proto.send;
  proto.open = function (method, url) {
    this.__taUrl = String(url || "");
    return open.apply(this, arguments);
  };
  proto.send = function (data) {
    if (!window.__taBookDone && /WorkLogData/i.test(this.__taUrl || "") && typeof data === "string" && data.includes("BOOKSCH")) {
      window.__taBookDone = true;
      const xhr = this;
      const define = (name, value) => Object.defineProperty(xhr, name, { configurable: true, get: () => value });
      define("readyState", 4);
      define("status", 200);
      define("statusText", "OK");
      define("responseText", body);
      define("response", body);
      define("responseURL", xhr.__taUrl);
      xhr.getAllResponseHeaders = () => "content-type: text/plain; charset=utf-8\r\n";
      xhr.getResponseHeader = (name) => (/^content-type$/i.test(String(name)) ? "text/plain; charset=utf-8" : null);
      setTimeout(() => {
        for (const type of ["readystatechange", "load", "loadend"]) {
          try { xhr.dispatchEvent(new Event(type)); } catch { /* 처리기 오류는 페이지 몫 */ }
        }
      }, 0);
      return undefined;
    }
    return send.apply(this, arguments);
  };
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function waitUntil(predicate, timeoutMs) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (await predicate()) return true;
    await delay(100);
  }
  return Boolean(await predicate());
}

// --- 업무일지 상세창(WorkLogReg) 입력 ---------------------------------------------------
// 창은 제목이 아니라 탭 주소와 화면의 기준일(I_GIJUND)로 찾는다. 입력은 그 창의 최상위 프레임에
// worklog-runner.js의 함수를 MAIN world로 주입해 페이지 안에서 실행한다.
const WORKLOG_POPUP_URL = "http://ep.humetro.busan.kr/irj/servlet/prt/portal/prtroot/kr.busan.humetro.cbo.erp.work_log.WorkLogReg*";
let lastWorkLogPopupTabId = 0;

function isWorkLogPopupUrl(url) {
  return /^http:\/\/ep\.humetro\.busan\.kr\/irj\/servlet\/prt\/portal\/prtroot\/kr\.busan\.humetro\.cbo\.erp\.work_log\.WorkLogReg/i.test(String(url || ""));
}

function normalizeWorkLogDate(value) {
  return String(value || "").replace(/\D/g, "");
}

async function readPopupHeader(tabId) {
  try {
    const [result] = await chrome.scripting.executeScript({ target: { tabId, frameIds: [0] }, world: "MAIN", func: readWorkLogHeader });
    return result?.result || null;
  } catch {
    return null;
  }
}

// 기준일이 같은 업무일지 창을 찾는다. tabId를 주면 그 탭을 먼저 확인한다.
async function findWorkLogPopup(params) {
  const gijund = normalizeWorkLogDate(params?.gijund);
  const candidates = [];
  for (const id of [Number(params?.tabId) || 0, lastWorkLogPopupTabId]) {
    if (id && !candidates.includes(id)) candidates.push(id);
  }
  const tabs = await chrome.tabs.query({ url: WORKLOG_POPUP_URL });
  for (const tab of tabs.sort((a, b) => b.id - a.id)) if (!candidates.includes(tab.id)) candidates.push(tab.id);
  for (const tabId of candidates) {
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    if (!tab || !isWorkLogPopupUrl(tab.url)) continue;
    const header = await readPopupHeader(tabId);
    // 양식을 보내 곧 바뀔 이전 화면이나 아직 불러오는 중인 화면은 고르지 않는다.
    if (!header || header.leaving || !header.ready) continue;
    if (gijund && normalizeWorkLogDate(header.gijund) !== gijund) continue;
    if (params?.focus) {
      await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
      await chrome.tabs.update(tabId, { active: true }).catch(() => {});
    }
    lastWorkLogPopupTabId = tabId;
    return { found: true, tabId, gijund: header.gijund, iljino: header.iljino, mode: header.mode };
  }
  return { found: false, tabId: 0 };
}

async function runWorkLogInPopup(params) {
  const job = params?.job;
  if (!job || typeof job !== "object") throw new Error("업무일지 입력 작업이 비어 있습니다.");
  // 방금 연 상세창은 포털 응답이 올 때까지 주소가 비어 있으므로, 그 탭이 살아 있는 동안 기다린다.
  let popup = await findWorkLogPopup({ tabId: params.tabId, gijund: job.gijund, focus: true });
  const deadline = Date.now() + 30000;
  while (!popup.found && Number(params.tabId) && Date.now() < deadline && await chrome.tabs.get(Number(params.tabId)).catch(() => null)) {
    await delay(150);
    popup = await findWorkLogPopup({ tabId: params.tabId, gijund: job.gijund, focus: true });
  }
  if (!popup.found) return { ok: false, state: "popup_missing", message: "기준일이 맞는 업무일지 창을 찾지 못했습니다." };
  const [result] = await chrome.scripting.executeScript({
    target: { tabId: popup.tabId, frameIds: [0] }, world: "MAIN", func: runWorkLogJob, args: [job]
  });
  const value = result?.result;
  if (!value || typeof value !== "object") return { ok: false, state: "error", message: "업무일지 입력 결과를 받지 못했습니다.", tabId: popup.tabId };
  return { ...value, tabId: popup.tabId };
}

async function fetchAllHandyRowsForBridge(kind, meta) {
  const rows = [];
  let pageNumber = 1;
  let totalPages = 1;
  let paginationFields = null;
  do {
    const result = await requestHandyPage(kind, pageNumber, paginationFields, meta);
    const parsed = parseHandyPageForBridge(result.html, result.folderName, kind);
    rows.push(...parsed.rows);
    totalPages = parsed.totalPages;
    paginationFields = parsed.paginationFields;
    pageNumber += 1;
  } while (pageNumber <= totalPages);
  return rows;
}

function parseHandyPageForBridge(html, folderName, kind) {
  ensureHandyPage(html);
  const plainText = htmlFragmentTextForBridge(html);
  const escapedLabel = folderName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const total = Number((plainText.match(new RegExp(`${escapedLabel}\\s*\\(\\s*([\\d,]+)\\s*\\)`))?.[1] || "0").replaceAll(",", ""));
  const fieldIndexes = extractFieldIndexesForBridge(html);
  const tbodyMatches = [...html.matchAll(/<tbody\b[^>]*>([\s\S]*?)<\/tbody>/gi)];
  const listBody = tbodyMatches.find((match) => /<input\b[^>]*\bname\s*=\s*["']docinfo["']/i.test(match[1]))?.[1] || tbodyMatches[1]?.[1];
  if (!listBody) throw new Error("핸디웨어 문서 목록 영역을 찾지 못했습니다.");
  const rows = [];
  for (const rowMatch of listBody.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const rowHtml = rowMatch[1];
    if (!/<a\b/i.test(rowHtml)) continue;
    const cells = [...rowHtml.matchAll(/<td\b[^>]*>([\s\S]*?)<\/td>/gi)].map((match) => match[1]);
    if (cells.length < 9) continue;
    rows.push({
      Kind: kind, DocumentType: htmlFragmentTextForBridge(cells[1]), Title: htmlFragmentTextForBridge(cells[2]),
      OriginalDrafter: htmlFragmentTextForBridge(cells[3]), Drafter: htmlFragmentTextForBridge(cells[4]),
      DraftDate: htmlFragmentTextForBridge(cells[5]), Circulator: htmlFragmentTextForBridge(cells[7]),
      ViewData: extractViewDataForBridge(rowHtml, rows.length, fieldIndexes)
    });
  }
  if (total > 0 && !rows.length) throw new Error(`핸디웨어가 ${total}건을 반환했지만 문서 행을 해석하지 못했습니다.`);
  const formHtml = html.match(/<form\b[^>]*(?:id|name)\s*=\s*["'](?:paginationInfo|aform)["'][^>]*>([\s\S]*?)<\/form>/i)?.[1] || "";
  const paginationFields = {};
  for (const input of formHtml.match(/<input\b[^>]*>/gi) || []) {
    const name = attr(input, "name");
    const type = attr(input, "type").toLowerCase();
    if (!name || ["docinfo", "allCheckBox"].includes(name) || ["checkbox", "radio", "button", "submit", "image", "file", "reset"].includes(type)) continue;
    paginationFields[name] = decodeHtml(attr(input, "value"));
  }
  paginationFields.pageUnit = "50";
  paginationFields.pageIndex ||= "1";
  paginationFields.target_page ||= "1";
  return { rows, totalPages: Math.max(1, Math.ceil(total / 50)), paginationFields };
}

function extractFieldIndexesForBridge(html) {
  const indexes = { APPRID: 1, APPRSTATUS: 2, DRAFTERID: 3, APPRTYPE: 4, WORDTYPE: 5, MENUMASK: 6, DOCATTR: 9, EXTERNALDOCF: 10, DRAFTSRC: 12, ORGAPPRID: 13 };
  for (const name of ["APPRID", "APPRSTATUS", "DRAFTERID", "APPRTYPE", "WORDTYPE", "MENUMASK", "DOCATTR", "EXTERNALDOCF", "DRAFTSRC", "ORGAPPRID", "SIGNERTYPE", "PARTICIPANTID", "ADDOFFUSERID"]) {
    const match = html.match(new RegExp(`\\bvar\\s+${name}\\s*=\\s*(\\d+)\\s*;`, "im"));
    if (match) indexes[name] = Number(match[1]);
  }
  return indexes;
}

function extractViewDataForBridge(rowHtml, documentIndex, fieldIndexes) {
  const inputs = rowHtml.match(/<input\b[^>]*>/gi) || [];
  const docInput = inputs.find((tag) => attr(tag, "name").toLowerCase() === "docinfo");
  if (!docInput) return {};
  const fields = decodeHtml(attr(docInput, "value")).split(",");
  let documentIndexId = fields[(fieldIndexes.APPRID || 1) - 1] || "";
  let menuId = "1";
  let batchProcess = "";
  const args = rowHtml.match(/doCallClientApp(?:Real)?\s*\((.*?)\)/is)?.[1];
  if (args) {
    const quoted = [...args.matchAll(/(["'])(.*?)\1/g)].map((match) => match[2]);
    documentIndexId = quoted[0] || documentIndexId;
    menuId = quoted[2] || menuId;
    batchProcess = quoted[3] || "";
  }
  // 비전자문서(WORDTYPE=8)는 포털에서 HANDY 클라이언트가 아니라 fncNoelecView 웹 팝업으로 열린다.
  const noElecArgs = rowHtml.match(/(?:fnc|doCall)NoelecView\s*\((.*?)\)/is)?.[1];
  const noElecQuoted = noElecArgs ? [...noElecArgs.matchAll(/(["'])(.*?)\1/g)].map((match) => match[2]) : [];
  const noElec = noElecArgs ? { SendId: noElecQuoted[1] || "" } : null;
  return { Fields: fields, FieldIndexes: fieldIndexes, DocumentIndexId: documentIndexId, DocumentIndex: documentIndex, MenuId: menuId, BatchProcess: batchProcess, NoElec: noElec };
}

function htmlFragmentTextForBridge(html) {
  return decodeHtml(String(html || "").replace(/<script\b[\s\S]*?<\/script>/gi, " ").replace(/<style\b[\s\S]*?<\/style>/gi, " ").replace(/<[^>]+>/g, " ")).replace(/\s+/g, " ").trim();
}

function base64Utf8(value) {
  const bytes = new TextEncoder().encode(String(value || ""));
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary);
}

function base64Utf8Decode(value) {
  const binary = atob(value);
  const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
  return new TextDecoder().decode(bytes);
}

chrome.runtime.onInstalled.addListener(() => ensureSessionKeepAliveAlarm());
chrome.runtime.onStartup.addListener(() => ensureSessionKeepAliveAlarm());
chrome.tabs.onRemoved.addListener((tabId) => badgePageKinds.delete(tabId));
chrome.webNavigation.onCommitted.addListener(({ tabId }) => updateBadgeVisibilityFromFrames(tabId));
chrome.webNavigation.onCompleted.addListener(({ tabId }) => updateBadgeVisibilityFromFrames(tabId));
chrome.webNavigation.onErrorOccurred.addListener(({ tabId }) => updateBadgeVisibilityFromFrames(tabId));
chrome.alarms.onAlarm.addListener((alarm) => {
  if (alarm.name !== PORTAL_KEEP_ALIVE_ALARM) return;
  maintainPortalSession().catch(() => {});
});

chrome.cookies.onChanged.addListener((changeInfo) => {
  if (!changeInfo.removed || changeInfo.cookie.name !== "JSESSIONID"
      || !changeInfo.cookie.domain.endsWith("humetro.busan.kr")) return;
  broadcastUiMessage({ type: "session.changed", reason: "cookie.removed", diagnosticVersion: 1,
    occurredAt: new Date().toISOString(), cookieDomain: changeInfo.cookie.domain,
    cookiePath: changeInfo.cookie.path, cookieCause: changeInfo.cause });
});

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  handleMessage(message, sender)
    .then((data) => sendResponse({ ok: true, data }))
    .catch((error) => sendResponse({ ok: false, error: normalizeError(error) }));
  return true;
});

async function openApp() {
  const url = chrome.runtime.getURL("app.html");
  const tabs = await chrome.tabs.query({ url: `${url}*` });
  if (tabs.length) {
    await chrome.tabs.update(tabs[0].id, { active: true });
    if (tabs[0].windowId) await chrome.windows.update(tabs[0].windowId, { focused: true });
    return;
  }
  await chrome.tabs.create({ url });
}

async function handleMessage(message, sender = null) {
  await headerRulesReady;
  const accountScope = String(message?.accountScope || "");
  switch (message?.type) {
    case "bridge.ping":
      // 5: 사내메일 검색·안읽은 메일 조회(mail.page query), 6: 내용 검색용 본문 조회(mail.bodies).
      // background.js의 요청 형식을 바꾸면 조회도우미.ahk의 요구 버전과 함께 올린다.
      // 7: 통합자동화 세션 공유(cookies.export/import)와 업무일지 열기(worklog.open).
      // 8: 업무일지 창 찾기·페이지 안 입력(worklog.find/run).
      // 9: 디버거 없이 업무일지 열기(webNavigation·scripting), 저장 대기·진행 표시.
      // 10: 상세창을 팝업 차단과 무관하게 직접 열기(양식 전송).
      // 11: 업무일지 상세창 맨 앞으로(worklog.focus), 새 상세창 화면 가운데.
      // 12: 업무일지 목록이 로그인 화면으로 넘어가면 login_required 응답, 재시도 시 같은 탭 재사용(worklog.open tabId).
      return { version: 12 };
    case "session.status":
      return getSessionStatus();
    case "session.attach":
      return attachProgramSession();
    case "session.login":
      sessionRecoveryBlocked = false;
      return login(message.credentials, {
        manageSavedAccount: true,
        rememberCredentials: Boolean(message.rememberCredentials),
        autoLogin: Boolean(message.autoLogin),
        accountScope
      });
    case "session.autoLogin":
      sessionRecoveryBlocked = false;
      return autoLoginFromSavedAccount(accountScope);
    case "session.recover":
      return recoverPortalSession(message);
    case "session.stopRecovery":
      return stopProgramSession();
    case "session.logout":
      return logout();
    case "account.settings":
      return getSavedAccountSettings(accountScope);
    case "account.prefill":
      return getSavedAccountPrefill(accountScope);
    case "account.update":
      return updateSavedAccountSettings(Boolean(message.saveEnabled), Boolean(message.autoLogin), accountScope);
    case "session.prepare":
      return prepareMisSession();
    case "xplatform.query":
      return queryXplatform(message.startDate, message.endDate);
    case "xplatform.driverQuery":
      return queryXplatformDriver(message.startDate, message.endDate, message.driverName, Boolean(message.partial));
    case "xplatform.trackAccess":
      return queryTrackAccess(message.startDate, message.endDate);
    case "handy.prepare":
      return prepareHandy();
    case "handy.page":
      return requestHandyPage(message.kind, message.pageNumber, message.paginationFields, message.meta);
    case "handy.count":
      return requestHandyFolderCount(message.meta);
    case "handy.open":
      return requestHandyClientUrl(message.kind, message.item, message.selectedItems, message.meta);
    case "handy.autoOpen":
      return requestHandyClientUrl(message.kind, message.item, message.selectedItems, message.meta, message.titles);
    case "badge.autoCirculation":
      return runBadgeAutomaticCirculation(sender);
    case "badge.getVisibility":
      return getBadgeVisibility(sender);
    case "documents.prepare":
      return prepareDocumentCabinet();
    case "documents.page":
      return requestDocumentPage(message.pageNumber, message.paginationFields, message.meta, message.criteria);
    case "documents.open":
      return requestDocumentClientUrl(message.item, message.meta);
    case "mail.prepare":
      return prepareMail();
    case "mail.page":
      return requestMailPage(message.pageNumber, message.meta, message.query);
    case "mail.bodies":
      return requestMailBodies(message.items, message.meta);
    case "mail.count":
      return requestMailUnreadCount(message.meta);
    case "mail.open":
      return openMailPopup(message.item, message.meta);
    case "mail.popupPayload":
      return takeMailPopupPayload(message.token);
    case "mail.messageViewed":
      return notifyMailViewed(message.number, Boolean(message.wasUnread), sender, message.mid);
    case "portal.open":
      return openPortalWindow();
    default:
      throw new Error("지원하지 않는 확장 프로그램 요청입니다.");
  }
}

async function runBadgeAutomaticCirculation(sender) {
  const tabId = sender?.tab?.id;
  if (!Number.isInteger(tabId)) throw new Error("공람대기 브라우저 탭을 확인하지 못했습니다.");
  const response = await chrome.tabs.sendMessage(tabId, { type: "badge.collectAutomaticCirculationSelection" });
  if (!response?.ok) {
    const error = response?.error;
    throw new Error(error?.message || error || "공람대기 목록과 연결하지 못했습니다.");
  }
  const selected = response.data?.selectedItems;
  if (!Array.isArray(selected) || !selected.length) throw new Error("자동공람할 문서를 먼저 체크하세요.");
  const meta = await prepareHandy();
  return requestHandyClientUrl("wait", selected[0], selected, meta, selected.map((item) => item.Title));
}

async function updateBadgeVisibilityFromFrames(tabId) {
  if (!Number.isInteger(tabId) || tabId < 0) return;
  try {
    const frames = await chrome.webNavigation.getAllFrames({ tabId });
    if (!frames) return;
    const portalOpen = frames.some((frame) => frame.frameId === 0 && isApprovalPortalUrl(frame.url));
    const visible = portalOpen && frames.some((frame) => isHandyWaitListUrl(frame.url));
    badgePageKinds.set(tabId, visible ? "wait" : "other");
    await chrome.tabs.sendMessage(tabId, { type: "badge.setVisibility", visible }, { frameId: 0 });
  } catch {}
}

function getBadgeVisibility(sender) {
  const tabId = sender?.tab?.id;
  return { visible: Number.isInteger(tabId) && badgePageKinds.get(tabId) === "wait" };
}

function isApprovalPortalUrl(value) {
  try {
    const url = new URL(value);
    return url.hostname === "btcep.humetro.busan.kr"
      && url.pathname.endsWith("/portal/default/main/groupware/gwapproval.page");
  } catch {
    return false;
  }
}

function isHandyWaitListUrl(value) {
  try {
    const url = new URL(value);
    return url.hostname === "niw.humetro.busan.kr"
      && url.pathname.endsWith("/bms/com/hs/gwweb/appr/retrieveCnrsWaitDocList.act");
  } catch {
    return false;
  }
}

async function installHeaderRules() {
  // 확장 프로그램 fetch의 Origin/Referer를 기존 웹 요청과 맞춘다.
  // initiatorDomains로 이 확장 프로그램에서 시작된 요청에만 적용한다.
  const initiatorDomains = [chrome.runtime.id];
  const rules = [
    {
      id: 1,
      priority: 1,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: PORTAL },
        { header: "Referer", operation: "set", value: `${PORTAL}/user/login.face?destination=%2Fportal%2F` }
      ] },
      condition: { regexFilter: "^https://btcep\\.humetro\\.busan\\.kr/user/", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 2,
      priority: 1,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Referer", operation: "set", value: `${PORTAL}/` }
      ] },
      condition: { regexFilter: "^https://(niw|sso)\\.humetro\\.busan\\.kr/sso/", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 3,
      priority: 1,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: NIW },
        { header: "Referer", operation: "set", value: `${NIW}/bms/` }
      ] },
      condition: { regexFilter: "^https://niw\\.humetro\\.busan\\.kr/bms/", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 4,
      priority: 1,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: "https://mis.humetro.busan.kr" },
        { header: "Referer", operation: "set", value: `${MIS}/xui/install/x_installChromeSSO.jsp?gv_selSystGubn=LA&gv_userBrowser=Edg` }
      ] },
      condition: { regexFilter: "^https://mis\\.humetro\\.busan\\.kr/FS/(ssoLogin|selectList)\\.do", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 5,
      priority: 2,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Referer", operation: "set", value: `${NIW}/bms/com/hs/gwweb/appr/retrieveCnrsWaitDocList.act` }
      ] },
      condition: { regexFilter: "^https://niw\\.humetro\\.busan\\.kr/bms/com/hs/gwweb/appr/hstCmdEx\\.act\\?extensionFolder=wait", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 6,
      priority: 2,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Referer", operation: "set", value: `${NIW}/bms/com/hs/gwweb/appr/retrieveCnrsComptDocList.act` }
      ] },
      condition: { regexFilter: "^https://niw\\.humetro\\.busan\\.kr/bms/com/hs/gwweb/appr/hstCmdEx\\.act\\?extensionFolder=complete", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 7,
      priority: 2,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: NIW }
      ] },
      condition: { regexFilter: "^wss://niw\\.humetro\\.busan\\.kr/noti/", initiatorDomains, resourceTypes: ["websocket"] }
    },
    {
      id: 8,
      priority: 3,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: NIW },
        { header: "Referer", operation: "set", value: `${NIW}/bms/com/hs/gwweb/doc/retrieveDocRegistBizUnitList.act` }
      ] },
      condition: { regexFilter: "^https://niw\\.humetro\\.busan\\.kr/bms/com/hs/gwweb/appr/chkDocView\\.act$", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 9,
      priority: 3,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: NIW },
        { header: "Referer", operation: "set", value: `${NIW}/bms/com/hs/gwweb/doc/retrieveDocRegistBizUnitList.act` }
      ] },
      condition: { regexFilter: "^https://niw\\.humetro\\.busan\\.kr/bms/com/hs/gwweb/appr/hstCmdEx\\.act$", initiatorDomains, resourceTypes: ["xmlhttprequest"] }
    },
    {
      id: 10,
      priority: 3,
      action: { type: "modifyHeaders", requestHeaders: [
        { header: "Origin", operation: "set", value: NIW },
        { header: "Referer", operation: "set", value: `${NIW}/wma/fld.do` }
      ] },
      condition: { regexFilter: "^https://niw\\.humetro\\.busan\\.kr/wma/fld\\.do(?:\\?|$)", initiatorDomains, resourceTypes: ["main_frame", "xmlhttprequest"] }
    }
  ];
  await chrome.declarativeNetRequest.updateSessionRules({
    removeRuleIds: rules.map((rule) => rule.id),
    addRules: rules
  });
}

async function request(url, options = {}) {
  const { timeoutMs = 45000, signal: suppliedSignal, ...fetchOptions } = options;
  const controller = suppliedSignal ? null : new AbortController();
  const timeout = controller && timeoutMs > 0
    ? setTimeout(() => controller.abort(), timeoutMs)
    : 0;
  try {
    const response = await fetch(url, {
      credentials: "include",
      cache: "no-store",
      redirect: "follow",
      ...fetchOptions,
      signal: suppliedSignal || controller?.signal,
      headers: { "Accept-Language": "ko-KR,ko;q=0.9", ...(fetchOptions.headers || {}) }
    });
    const text = await response.text();
    if (!response.ok) throw new Error(`HTTP ${response.status}: ${safeUrl(response.url)}`);
    return { text, url: response.url, status: response.status };
  } catch (error) {
    if (error?.name === "AbortError")
      throw new Error(`서버 응답 시간이 초과되었습니다: ${safeUrl(url)}`);
    throw error;
  } finally {
    if (timeout) clearTimeout(timeout);
  }
}

async function ensureSessionKeepAliveAlarm() {
  const existing = await chrome.alarms.get(PORTAL_KEEP_ALIVE_ALARM);
  if (!existing) chrome.alarms.create(PORTAL_KEEP_ALIVE_ALARM, { delayInMinutes: 1, periodInMinutes: 5 });
}

async function probePortalSession() {
  try {
    const response = await request(`${PORTAL}/portal/`, {
      timeoutMs: 15000,
      headers: { Accept: "text/html,application/xhtml+xml" }
    });
    return response.url.startsWith(`${PORTAL}/portal/`);
  } catch {
    return false;
  }
}

async function maintainPortalSession() {
  const cookies = await chrome.cookies.getAll({ url: `${PORTAL}/` });
  if (!cookies.some((cookie) => cookie.name === "JSESSIONID")) return;
  const portal = await probePortalSession();
  if (portal) return;
  stopHandyNotification();
  broadcastUiMessage({ type: "session.changed", reason: "keepAlive.expired", diagnosticVersion: 1,
    occurredAt: new Date().toISOString() });
}

async function getSessionStatus() {
  const [portal, portalCookies, ssoCookies, misCookies, bmsCookies] = await Promise.all([
    probePortalSession(),
    chrome.cookies.getAll({ url: `${PORTAL}/` }),
    chrome.cookies.getAll({ url: "https://sso.humetro.busan.kr/sso/" }),
    chrome.cookies.getAll({ url: `${MIS}/` }),
    chrome.cookies.getAll({ url: `${NIW}/bms/` })
  ]);
  let { employeeId = "" } = await chrome.storage.local.get("employeeId");
  if (!portal) {
    stopHandyNotification();
    employeeIdentityRetryAt = 0;
    employeeId = "";
    await chrome.storage.local.remove("employeeId");
  } else if (!employeeId && Date.now() >= employeeIdentityRetryAt) {
    employeeIdentityRetryAt = Date.now() + 60000;
    try {
      employeeId = (await prepareMisSession()).employeeId;
      employeeIdentityRetryAt = 0;
    } catch {
      employeeId = "";
    }
  }
  if (portal && employeeId && programSessionAttached && !sessionRecoveryBlocked && !sessionRecoveryPromise) {
    await capturePortalCookies(employeeId);
  }
  return {
    portal,
    diagnosticVersion: 5,
    employeeId,
    portalCookie: portalCookies.some((c) => c.name === "JSESSIONID"),
    centralSso: ssoCookies.some((c) => c.name === "JSESSIONID"),
    mis: misCookies.some((c) => c.name === "JSESSIONID"),
    handy: bmsCookies.some((c) => c.name === "JSESSIONID")
  };
}

async function login(credentials, preferences = {}) {
  const employeeId = String(credentials?.employeeId || "").trim();
  const password1 = String(credentials?.password1 || "");
  const password2 = String(credentials?.password2 || "");
  if (!employeeId || !password1 || !password2) throw new Error("사번과 1·2차 비밀번호를 모두 입력하세요.");

  await ensureLanguageCookie();
  const loginPage = `${PORTAL}/user/login.face?destination=%2Fportal%2F`;
  await request(loginPage);
  const ajaxHeaders = { "Content-Type": "application/json;charset=UTF-8", "X-Requested-With": "XMLHttpRequest" };
  const firstJson = JSON.stringify({ userId: employeeId, pwd: password1 });
  const checkUser = await request(`${PORTAL}/user/checkUser.face`, { method: "POST", headers: ajaxHeaders, body: firstJson });
  if (checkUser.text.trim() !== "1") throw new Error("포털 1차 사용자 확인에 실패했습니다.");
  const checkLogin = await request(`${PORTAL}/user/checkLogin.face`, { method: "POST", headers: ajaxHeaders, body: firstJson });
  if (isFirstPasswordChangeRequired(checkLogin)) {
    return { loginOutcome: "passwordChangeRequired", employeeId };
  }
  if (!/"str"\s*:\s*"success"/i.test(checkLogin.text)) throw new Error("포털 1차 비밀번호 확인에 실패했습니다.");
  const secondJson = JSON.stringify({ userId: employeeId, secondpwd: password2 });
  const secondLogin = await request(`${PORTAL}/user/secondLoginYn.face`, { method: "POST", headers: ajaxHeaders, body: secondJson });
  if (secondLogin.text.trim() !== "1") throw new Error("포털 2차 비밀번호 확인에 실패했습니다.");
  await request(`${PORTAL}/user/failReset.face`, { method: "POST", headers: ajaxHeaders, body: secondJson });

  const form = new URLSearchParams({ username: employeeId, userId: employeeId, password: password1 });
  const result = await request(`${PORTAL}/user/loginProcess.face?destination=%2Fportal%2F`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: form.toString()
  });
  if (!result.url.startsWith(`${PORTAL}/portal/`)) throw new Error("포털 최종 로그인 페이지에 도달하지 못했습니다.");
  await ensureLanguageCookie();
  // 포털 로그인 직후 발생하는 cookie.changed/상태 갱신이 별도의 MIS 초기화를
  // 시작하지 않도록 사번을 먼저 기록한다.
  await chrome.storage.local.set({ employeeId });
  const prepared = await prepareMisSession(employeeId);
  if (preferences.manageSavedAccount) {
    if (preferences.rememberCredentials) {
      await sendAccountNativeMessage({
        type: "account.save",
        credentials: { employeeId, password1, password2 },
        autoLogin: preferences.autoLogin,
        accountScope: preferences.accountScope
      });
    } else {
      await sendAccountNativeMessage({ type: "account.delete", accountScope: preferences.accountScope });
    }
  }
  await chrome.storage.local.set({ employeeId: prepared.employeeId });
  return { employeeId: prepared.employeeId, status: await getSessionStatus() };
}

async function getSavedAccountSettings(accountScope = "") {
  const response = await sendAccountNativeMessage({ type: "account.settings", accountScope });
  return { exists: Boolean(response.exists), autoLogin: Boolean(response.autoLogin), employeeId: response.employeeId || "" };
}

async function getSavedAccountPrefill(accountScope = "") {
  const response = await sendAccountNativeMessage({ type: "account.load", accountScope });
  const credentials = response.credentials || {};
  return {
    exists: Boolean(response.exists),
    autoLogin: Boolean(response.autoLogin),
    employeeId: credentials.employeeId || response.employeeId || "",
    password1: credentials.password1 || ""
  };
}

async function updateSavedAccountSettings(saveEnabled, autoLogin, accountScope = "") {
  const response = await sendAccountNativeMessage(saveEnabled
    ? { type: "account.update", autoLogin, accountScope }
    : { type: "account.delete", accountScope });
  return { exists: Boolean(response.exists), autoLogin: Boolean(response.autoLogin), employeeId: response.employeeId || "" };
}

async function openPortalWindow() {
  const url = `${PORTAL}/portal/`;
  const existingTabs = await chrome.tabs.query({ url: `${PORTAL}/*` });
  if (existingTabs.length) {
    const tab = existingTabs[0];
    await chrome.tabs.update(tab.id, { active: true });
    if (tab.windowId) await chrome.windows.update(tab.windowId, { focused: true });
    return { opened: true, reused: true };
  }

  const normalWindows = await chrome.windows.getAll({ windowTypes: ["normal"] });
  const targetWindow = normalWindows.find((window) => window.focused) || normalWindows.at(-1);
  if (targetWindow) {
    await chrome.tabs.create({ windowId: targetWindow.id, url, active: true });
    await chrome.windows.update(targetWindow.id, { focused: true });
  } else {
    await chrome.windows.create({ url, type: "normal", focused: true });
  }
  return { opened: true, reused: false };
}

async function autoLoginFromSavedAccount(accountScope = "") {
  if (automaticLoginPromise) return automaticLoginPromise;
  automaticLoginPromise = (async () => {
    if (await probePortalSession()) return { loggedIn: false, reason: "alreadyConnected", status: await getSessionStatus() };
    const saved = await sendAccountNativeMessage({ type: "account.load", accountScope });
    if (!saved.exists || !saved.autoLogin || !saved.credentials) return { loggedIn: false, reason: "disabled" };
    const result = await login(saved.credentials);
    if (result.loginOutcome === "passwordChangeRequired") throw new Error("포털 1차 비밀번호 변경이 필요합니다.");
    if (!result.status?.portal) throw new Error("자동로그인 후 포털 세션을 확인하지 못했습니다.");
    return { loggedIn: true, employeeId: result.employeeId, status: result.status };
  })();
  try {
    return await automaticLoginPromise;
  } finally {
    automaticLoginPromise = null;
  }
}

async function recoverPortalSession(options) {
  if (sessionRecoveryBlocked) return { recovered: false, diagnosticVersion: 5, reason: "cancelled" };
  if (sessionRecoveryPromise) return sessionRecoveryPromise;
  const epoch = sessionRecoveryEpoch;
  sessionRecoveryPromise = (async () => {
    const cancelled = () => sessionRecoveryBlocked || epoch !== sessionRecoveryEpoch;
    const cookiesRestored = await restorePortalCookies(options.expectedEmployeeId, cancelled);
    if (cancelled()) return { recovered: false, diagnosticVersion: 5, reason: "cancelled" };
    if (!cookiesRestored) return { recovered: false, diagnosticVersion: 5, reason: "sessionExpired" };
    const result = { status: await getSessionStatus() };
    if (cancelled()) return { recovered: false, diagnosticVersion: 5, reason: "cancelled" };
    if (!result.status?.portal) return { recovered: false, diagnosticVersion: 5, reason: "notConnected" };
    if (result.status.employeeId !== options.expectedEmployeeId) return { recovered: false, diagnosticVersion: 5, reason: "accountMismatch" };
    // 새 세션의 K 및 알림 구독을 준비하되 화면의 목록과 선택은 유지한다.
    const handyMeta = options.prepareHandy ? await prepareHandy() : null;
    if (cancelled()) return { recovered: false, diagnosticVersion: 5, reason: "cancelled" };
    const documentMeta = options.prepareDocuments ? await prepareDocumentCabinet() : null;
    if (cancelled()) return { recovered: false, diagnosticVersion: 5, reason: "cancelled" };
    const status = await getSessionStatus();
    if (cancelled()) return { recovered: false, diagnosticVersion: 5, reason: "cancelled" };
    if (!status.portal || status.employeeId !== options.expectedEmployeeId) return { recovered: false, diagnosticVersion: 5, reason: "notConnected" };
    await capturePortalCookies(status.employeeId);
    return { recovered: true, diagnosticVersion: 5, reason: "cookiesRestored", status, handyMeta, documentMeta };
  })();
  try {
    return await sessionRecoveryPromise;
  } finally {
    sessionRecoveryPromise = null;
  }
}

async function attachProgramSession() {
  // 이전 프로그램 종료가 대기 중이라면 정리가 끝난 뒤 새 실행을 활성화한다.
  if (sessionShutdownPromise) await sessionShutdownPromise.catch(() => {});
  if (sessionRecoveryPromise) await sessionRecoveryPromise.catch(() => {});
  sessionRecoveryEpoch += 1;
  sessionRecoveryBlocked = false;
  programSessionAttached = true;
  portalCookieSnapshot = null;
  await getSessionStatus();
  return { attached: true, diagnosticVersion: 5 };
}

async function stopProgramSession() {
  if (sessionShutdownPromise) return sessionShutdownPromise;
  sessionRecoveryBlocked = true;
  programSessionAttached = false;
  portalCookieSnapshot = null;
  sessionRecoveryEpoch += 1;
  sessionShutdownPromise = (async () => {
    if (sessionRecoveryPromise) await sessionRecoveryPromise.catch(() => {});
    return logoutIfUnused();
  })();
  try {
    return await sessionShutdownPromise;
  } finally {
    sessionShutdownPromise = null;
  }
}

async function capturePortalCookies(employeeId) {
  if (!programSessionAttached || sessionRecoveryBlocked) return;
  const cookies = await chrome.cookies.getAll({ domain: "humetro.busan.kr" });
  if (!programSessionAttached || sessionRecoveryBlocked) return;
  if (cookies.some(cookie => cookie.name === "JSESSIONID"
      && ["btcep.humetro.busan.kr", ".btcep.humetro.busan.kr", ".humetro.busan.kr"].includes(cookie.domain))) {
    portalCookieSnapshot = { employeeId, cookies };
  }
}

async function restorePortalCookies(employeeId, cancelled) {
  const snapshot = portalCookieSnapshot;
  if (!programSessionAttached || !snapshot || snapshot.employeeId !== employeeId || cancelled()) return false;
  // 한 번만 사용한다. 실패한 세션을 매번 되살리거나 쿠키 변경 이벤트를 순환시키지 않는다.
  portalCookieSnapshot = null;
  for (const cookie of snapshot.cookies) {
    if (cancelled()) return false;
    const host = cookie.domain.replace(/^\./, "");
    const details = {
      url: `${cookie.secure ? "https" : "http"}://${host}${cookie.path || "/"}`,
      name: cookie.name, value: cookie.value, path: cookie.path,
      secure: cookie.secure, httpOnly: cookie.httpOnly, sameSite: cookie.sameSite, storeId: cookie.storeId
    };
    if (!cookie.hostOnly) details.domain = cookie.domain;
    if (!cookie.session && cookie.expirationDate) details.expirationDate = cookie.expirationDate;
    if (cookie.partitionKey) details.partitionKey = cookie.partitionKey;
    try { await chrome.cookies.set(details); } catch { return false; }
  }
  if (cancelled()) return false;
  return probePortalSession();
}

async function sendAccountNativeMessage(message) {
  let response;
  try {
    response = await chrome.runtime.sendNativeMessage(HANDY_NATIVE_HOST, message);
  } catch {
    throw new Error("계정정보 저장을 위해 핸디웨어 실행 도우미를 다시 설치하세요.");
  }
  if (!response?.ok) throw new Error(response?.error || "계정정보를 처리하지 못했습니다.");
  return response;
}

function isFirstPasswordChangeRequired(response) {
  if (response.status !== 200 || response.url !== `${PORTAL}/user/checkLogin.face`) return false;
  try {
    return JSON.parse(response.text)?.str === "firstChange";
  } catch {
    return false;
  }
}

async function logout() {
  sessionRecoveryBlocked = true;
  portalCookieSnapshot = null;
  sessionRecoveryEpoch += 1;
  if (sessionRecoveryPromise) await sessionRecoveryPromise.catch(() => {});
  stopHandyNotification();
  try {
    await request(`${PORTAL}/user/logout.face`);
  } catch {
    // 서버 로그아웃 엔드포인트가 세션 상태에 따라 오류를 반환해도
    // 브라우저에 남은 인증 쿠키는 모두 제거한다.
  }
  const cookies = await chrome.cookies.getAll({ domain: "humetro.busan.kr" });
  await Promise.all(cookies.map((cookie) => {
    const host = cookie.domain.replace(/^\./, "");
    const scheme = cookie.secure ? "https" : "http";
    return chrome.cookies.remove({ url: `${scheme}://${host}${cookie.path || "/"}`, name: cookie.name, storeId: cookie.storeId });
  }));
  await chrome.storage.local.remove("employeeId");
  return { status: await getSessionStatus() };
}

async function logoutIfUnused() {
  const tabs = await chrome.tabs.query({});
  const humetroTabs = tabs.filter((tab) => /^https?:\/\/(?:[^/]+\.)?humetro\.busan\.kr\//i.test(tab.url || ""));
  if (humetroTabs.length) return { loggedOut: false, openTabs: humetroTabs.length };
  await logout();
  return { loggedOut: true, openTabs: 0 };
}

async function ensureLanguageCookie() {
  await chrome.cookies.set({
    url: `${PORTAL}/`, name: "EnviewLangKnd", value: "ko",
    domain: ".humetro.busan.kr", path: "/", secure: true, sameSite: "unspecified"
  });
}

async function prepareMisSession(expectedEmployeeId = "") {
  if (misSessionPromise) {
    const shared = await misSessionPromise;
    if (expectedEmployeeId && shared.employeeId !== expectedEmployeeId) throw new Error("포털 로그인 사용자와 입력한 사번이 다릅니다.");
    return shared;
  }
  misSessionPromise = prepareMisSessionWithRetry(expectedEmployeeId);
  try {
    return await misSessionPromise;
  } finally {
    misSessionPromise = null;
  }
}

async function prepareMisSessionWithRetry(expectedEmployeeId = "") {
  let lastError = null;
  for (let attempt = 0; attempt < 3; attempt += 1) {
    try {
      return await prepareMisSessionOnce(expectedEmployeeId);
    } catch (error) {
      lastError = error;
      if (!/SSO|통합 로그인|세션/i.test(error.message) || attempt === 2) throw error;
      await new Promise((resolve) => setTimeout(resolve, 500 * (attempt + 1)));
    }
  }
  throw lastError;
}

async function prepareMisSessionOnce(expectedEmployeeId = "") {
  await initializeNiwMisBridge();
  await request(`${MIS}/index.jsp?gv_selSystGubn=LA`);
  await request(`${MIS}/xui/install.jsp?gv_selSystGubn=LA`);
  const ssoPage = await request(`${MIS}/xui/install/x_installChromeSSO.jsp?gv_selSystGubn=LA&gv_userBrowser=Edg`);
  const employeeId = (ssoPage.text.match(/var\s+userId\s*=\s*'([^']*)'/i)?.[1] || "").trim();
  if (!employeeId) throw new Error("현재 Edge 포털 세션에서 사용자 사번을 확인하지 못했습니다. 포털에 먼저 로그인하세요.");
  if (expectedEmployeeId && expectedEmployeeId !== employeeId) throw new Error("포털 로그인 사용자와 입력한 사번이 다릅니다.");
  const init = await request(`${MIS}/ssoLogin.do`, {
    method: "POST", headers: { "Content-Type": "text/xml;charset=UTF-8" }, body: buildSsoLoginXml(employeeId)
  });
  ensureXpSuccess(init.text, true);
  const initialData = extractXpInitialData(init.text);
  if (!initialData.departmentCode) throw new Error("XPlatform 초기 데이터에서 로그인 사용자의 소속 부서 코드를 찾지 못했습니다.");
  await chrome.storage.local.set({ employeeId });
  return { employeeId, ...initialData };
}

async function initializeNiwMisBridge() {
  let last = null;
  for (let attempt = 0; attempt < 2; attempt += 1) {
    const url = `${NIW}/sso/index.jsp?callType=callMenu&menuType=fwdlogin&bw=edge&callback=showJsonMISSSO&_=${Date.now()}`;
    last = await request(url, { headers: { Accept: "*/*" } });
    if (last.url.startsWith(`${NIW}/sso/index.jsp`) && /"Result"\s*:\s*"S"/i.test(last.text)) return;
    await new Promise((resolve) => setTimeout(resolve, 500));
  }
  throw new Error(`NIW 선행 SSO 브리지 초기화에 실패했습니다: ${safeUrl(last?.url || "")}`);
}

async function queryXplatform(startDate, endDate) {
  validateDateRange(startDate, endDate);
  let response = await request(`${MIS}/selectList.do`, {
    method: "POST", headers: { "Content-Type": "text/xml;charset=UTF-8" }, body: buildQueryXml(startDate, endDate)
  });
  try {
    ensureXpSuccess(response.text);
  } catch (error) {
    if (!isSessionError(error)) throw error;
    await prepareMisSession();
    response = await request(`${MIS}/selectList.do`, {
      method: "POST", headers: { "Content-Type": "text/xml;charset=UTF-8" }, body: buildQueryXml(startDate, endDate)
    });
    ensureXpSuccess(response.text);
  }
  return { xml: response.text };
}

async function queryXplatformDriver(startDate, endDate, driverName, partial) {
  const needle = String(driverName || "").trim().toLocaleLowerCase("ko");
  if (!needle) throw new Error("운전자 이름을 입력하세요.");
  const { xml } = await queryXplatform(startDate, endDate);
  const rows = extractXpDatasetRows(xml, "ds_out");
  const items = rows
    .filter((values) => {
      const actual = String(values.DRIV_NAME || "").trim().toLocaleLowerCase("ko");
      return partial ? actual.includes(needle) : actual === needle;
    })
    .map(xpTrackAccessItem);
  // 전체 XML은 Native Messaging의 메시지 크기 제한을 넘을 수 있으므로
  // 백그라운드에서 필터링한 작은 JSON 결과만 WebView로 전달한다.
  return { total: rows.length, items };
}

// 통합포털이 XPlatform 로그인 직후 내려주는 ds_out의 사용자·부서 정보를
// 그대로 사용한다. 화면에서 부서명을 입력받거나 추정하지 않는다.
async function queryTrackAccess(startDate, endDate) {
  validateDateRange(startDate, endDate);
  let initialData = await prepareMisSession();
  let response = await request(`${MIS}/selectList.do`, {
    method: "POST", headers: { "Content-Type": "text/xml;charset=UTF-8" },
    body: buildQueryXml(startDate, endDate, initialData.departmentCode)
  });
  try {
    ensureXpSuccess(response.text);
  } catch (error) {
    if (!isSessionError(error)) throw error;
    initialData = await prepareMisSession();
    response = await request(`${MIS}/selectList.do`, {
      method: "POST", headers: { "Content-Type": "text/xml;charset=UTF-8" },
      body: buildQueryXml(startDate, endDate, initialData.departmentCode)
    });
    ensureXpSuccess(response.text);
  }
  return { xml: response.text, ...initialData };
}

function validateDateRange(startDate, endDate) {
  if (!/^\d{8}$/.test(startDate) || !/^\d{8}$/.test(endDate)) throw new Error("날짜는 yyyyMMdd 형식이어야 합니다.");
  if (startDate > endDate) throw new Error("종료일은 시작일보다 빠를 수 없습니다.");
}

function buildSsoLoginXml(employeeId) {
  const trans = buildTransInfo("ssoLogin", "ssoLogin.do", "ds_in", "ds_out3", true);
  const input = `<Dataset id="ds_in"><ColumnInfo>${buildColumn("IN_USERID")}${buildColumn("IN_PASSWORD")}${buildColumn("IN_CERT_NUMB")}</ColumnInfo><Rows><Row type="insert"><Col id="IN_USERID">${xmlEscape(employeeId)}</Col></Row></Rows></Dataset>`;
  return xpRoot(buildParameters({ queryId: "login.userSSOSelect" }) + trans + input);
}

function buildQueryXml(startDate, endDate, departmentCode = "") {
  const params = {
    queryId: "LA10100.searchExcel", IN_START_DATE: startDate, IN_END_DATE: endDate,
    IN_LINE_CODE: "", IN_STST_CODE: "", IN_FNST_CODE: "", IN_REQU_BSCD: departmentCode, IN_WORK_CODE: "", IN_STUS: ""
  };
  return xpRoot(buildParameters(params) + buildTransInfo("searchExcel", "selectList.do", "", "", false));
}

function buildTransInfo(serviceId, url, inputName, outputName, includeRow) {
  const row = includeRow ? `<Row type="insert"><Col id="strSvcID">${xmlEscape(serviceId)}</Col><Col id="strURL">${xmlEscape(url)}</Col><Col id="strInDatasets">${xmlEscape(inputName)}</Col><Col id="strOutDatasets">${xmlEscape(outputName)}</Col></Row>` : "";
  return `<Dataset id="__DS_TRANS_INFO__"><ColumnInfo>${buildColumn("strSvcID")}${buildColumn("strURL")}${buildColumn("strInDatasets")}${buildColumn("strOutDatasets")}</ColumnInfo><Rows>${row}</Rows></Dataset>`;
}

function buildColumn(id) { return `<Column id="${id}" type="STRING" size="256"/>`; }
function buildParameters(values) { return `<Parameters>${Object.entries(values).map(([key, value]) => `<Parameter id="${key}">${xmlEscape(value)}</Parameter>`).join("")}</Parameters>`; }
function xpRoot(inner) { return `<?xml version="1.0" encoding="UTF-8"?><Root xmlns="http://www.tobesoft.com/platform/Dataset" ver="5000">${inner}</Root>`; }
function xmlEscape(value) { return String(value).replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;").replaceAll("'", "&apos;"); }

function ensureXpSuccess(xml, ssoInit = false) {
  const code = extractXmlParameter(xml, "ErrorCode");
  const message = extractXmlParameter(xml, "ErrorMsg") || "알 수 없는 오류";
  if (code === "0") return;
  if (code === "" || code == null) throw new Error("XPlatform 응답에 ErrorCode가 없습니다.");
  if (code === "-99999") throw new Error("MIS 세션이 없거나 만료되었습니다.");
  if (ssoInit && message.includes("통합 로그인")) throw new Error("MIS 통합 SSO 초기화에 실패했습니다.");
  throw new Error(`XPlatform 오류 ${code}: ${decodeXml(message)}`);
}

function extractXmlParameter(xml, id) {
  const escaped = id.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = xml.match(new RegExp(`<Parameter\\s+[^>]*id=["']${escaped}["'][^>]*>([\\s\\S]*?)<\\/Parameter>`, "i"));
  return match ? decodeXml(match[1]).trim() : null;
}

function extractXpInitialData(xml) {
  const dataset = xml.match(/<Dataset\s+[^>]*id=["']ds_out["'][^>]*>[\s\S]*?<Rows>\s*<Row[^>]*>([\s\S]*?)<\/Row>/i)?.[1] || "";
  const value = (id) => dataset.match(new RegExp(`<Col\\s+[^>]*id=["']${id}["'][^>]*>([\\s\\S]*?)<\\/Col>`, "i"))?.[1] || "";
  return {
    // 실제 LA10100 초기 화면의 요청부서 조건은 사용자의 소속부서 DEPT_ID이다.
    // BUSEO_ID는 상위 부서 코드이므로 사용하면 하위 소속부서의 결과가 0건이 된다.
    departmentCode: decodeXml(value("DEPT_ID")).trim(),
    departmentName: decodeXml(value("DEPT_NAME")).trim(),
    departmentPath: decodeXml(value("DEPT_NAME_ALL")).trim()
  };
}

function extractXpDatasetRows(xml, datasetId) {
  const escapedId = String(datasetId).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const dataset = xml.match(new RegExp(`<Dataset\\s+[^>]*id=["']${escapedId}["'][^>]*>([\\s\\S]*?)<\\/Dataset>`, "i"))?.[1] || "";
  const rows = [];
  for (const row of dataset.matchAll(/<Row(?:\s[^>]*)?>([\s\S]*?)<\/Row>/gi)) {
    const values = {};
    for (const col of row[1].matchAll(/<Col\s+[^>]*id=["']([^"']+)["'][^>]*>([\s\S]*?)<\/Col>/gi)) {
      values[col[1]] = decodeXml(col[2]).trim();
    }
    rows.push(values);
  }
  return rows;
}

function xpTrackAccessItem(values) {
  return {
    AccessNo: values.LIAC_SEQU || "", RequestDept: values.REQU_BSNM || "", Details: values.PRMT_CTNT || "",
    WorkType: values.WORK_NAME || values.WORK_CODE || "", WorkFrom: values.STST_NAME || "", WorkTo: values.FNST_NAME || "",
    MotorFrom: values.EQUI_STNM || "", MotorTo: values.EQUI_FNNM || "", Status: values.STUS_NAME || "",
    ApprovalNo: values.APPR_NUMB || "", Dept: values.CNAP_BSNM || "", Approver: values.CNAP_NAME || ""
  };
}

function isSessionError(error) { return /세션|통합 SSO|ErrorCode/i.test(error.message); }

async function prepareMail() {
  const portalPage = await request(`${PORTAL}/portal/default/main/groupwaremail/mail.page`, {
    headers: { Accept: "text/html,application/xhtml+xml" }
  });
  if (!portalPage.url.startsWith(`${PORTAL}/portal/`)) throw new Error("사내메일을 사용하려면 포털 로그인이 필요합니다.");
  const embeddedSso = portalPage.text.match(/https:\/\/niw\.humetro\.busan\.kr\/sso\/index\.jsp\?[^"'<>\s]*/i)?.[0];
  const ssoUrl = embeddedSso
    ? decodeHtml(embeddedSso)
    : `${NIW}/sso/index.jsp?menuType=mail&callType=callMenu`;
  const ssoPage = await request(ssoUrl, { headers: { Accept: "text/html,application/xhtml+xml" } });
  const inputs = extractInputs(ssoPage.text);
  const mailK = inputs.K;
  if (!mailK) throw new Error("사내메일 SSO 응답에서 K를 찾지 못했습니다.");
  const frameFields = {};
  for (const key of ["K", "GWLANG", "ctms", "gnbType", "flagFromHome", "bodyView", "linkage", "mainurl", "CLOSEOFF", "isPortal", "menuType"]) {
    if (key in inputs) frameFields[key] = inputs[key];
  }
  frameFields.menuType = "mail";
  await request(`${NIW}/jsp/main/frame.jsp`, {
    method: "POST", headers: formHeaders(), body: new URLSearchParams(frameFields).toString()
  });
  await chrome.cookies.set({ url: `${NIW}/`, name: "pageUnit", value: "50", path: "/", secure: true });
  await request(`${NIW}/jsp/main/menu.jsp?${new URLSearchParams({ K: mailK, menuType: "mail", flagFromHome: "" })}`);
  const main = await request(`${NIW}/wma/fld.do?${new URLSearchParams({
    acton: "main", pagename: "main_web", K: mailK, _NOARG: String(Date.now())
  })}`);
  ensureMailPage(main.text);
  const userId = extractJs(main.text, "userId");
  const userKey = extractJs(main.text, "userKey");
  if (!userId || !userKey) throw new Error("사내메일 사용자 세션 정보를 찾지 못했습니다.");
  const session = await request(`${NIW}/wma/wma.do?${new URLSearchParams({
    acton: "session", todo: "login", work: "autofetch", uid: userId, key: userKey
  })}`);
  ensureMailPage(session.text);
  return { K: mailK };
}

// query: { filter: "unread" } 또는 { term } (제목+작성자 검색)
// 웹메일 main_web.js의 getFilterMessages / simpleSearchMessages와 같은 요청이다.
// 제목+내용 검색은 서버가 지원하지 않아 앱이 mail.bodies로 본문을 받아 직접 찾는다.
function applyMailQuery(fields, query) {
  if (query?.filter === "unread") {
    fields.acton = "filtermessages";
    fields.filter = "unread";
    return;
  }
  const term = String(query?.term || "").trim().slice(0, 100);
  if (!term) return;
  fields.acton = "simplemessages";
  fields.term = term;
  fields.criteria = "from_subject";
}

async function requestMailPage(pageNumber, meta, query = null) {
  if (!meta?.K) throw new Error("사내메일 세션 정보가 없습니다. 받은 편지함을 다시 조회하세요.");
  const page = Math.max(0, Number(pageNumber) || 0);
  const fields = {
    acton: "normalmessages", path: "INBOX", page: String(page), filter: "null", term: "", criteria: "null",
    pagename: "messages", subjectterm: "", senderterm: "", filenameterm: "", deptnameterm: "",
    torecterm: "", ccrecterm: "", flagunread: "", flagseen: "false", flagreply: "false",
    flagforward: "false", flaghasatt: "false", flagnoatt: "false", fromdateterm: "", todateterm: "",
    issentterm: "false", asc: "false", ordername: "", allmailbox: "", sendertermmail: "",
    torectermmail: "", ccrectermmail: "", pagingFlag: "false", submailbox: ""
  };
  applyMailQuery(fields, query);
  const response = await request(`${NIW}/wma/fld.do`, {
    method: "POST",
    headers: { ...formHeaders(), "X-Requested-With": "XMLHttpRequest" },
    body: new URLSearchParams(fields).toString()
  });
  ensureMailPage(response.text);
  return { html: response.text };
}

// 내용 검색용: 메일 열람 페이지를 받아 본문 텍스트와 첨부 파일 이름만 돌려준다.
// 읽음 처리와 수신확인 회신은 열람 페이지의 스크립트(setRead)가 따로 요청하는 것이라,
// 페이지 HTML만 받는 이 요청으로는 메일이 읽음으로 바뀌지 않는다.
async function requestMailBodies(items, meta) {
  if (!meta?.K) throw new Error("사내메일 세션 정보가 없습니다. 받은 편지함을 다시 조회하세요.");
  const targets = (Array.isArray(items) ? items : []).slice(0, 8);
  const results = await Promise.all(targets.map(async (item) => {
    const number = String(item?.Number || "").trim();
    const mid = String(item?.Mid || "").trim();
    try {
      if (!number || !mid) throw new Error("메일 식별 정보가 없습니다.");
      const response = await request(`${NIW}/wma/fld.do`, {
        method: "POST",
        headers: formHeaders(),
        body: new URLSearchParams({
          acton: "viewmessage", path: "INBOX", number, secure: "false", lowMode: "false",
          viewMode: "normalmessages", order: "", mid, pagename: "message", popup: "true", K: meta.K
        }).toString()
      });
      ensureMailPage(response.text);
      const html = response.text;
      // 순번(number)은 메일이 삭제되면 밀리므로 고유 ID가 같은 메일인지 확인한다.
      const uniqueId = html.match(/id="uniqID"[^>]*value="([^"]*)"/i)?.[1] || "";
      if (uniqueId !== mid) throw new Error("메일 순번이 변경되었습니다.");
      const bodyStart = html.search(/id="mail_view_area"/i);
      const body = bodyStart >= 0 ? html.slice(html.indexOf(">", bodyStart) + 1) : "";
      const attachments = [...html.matchAll(/id="attachment-\d+"[^>]*title="([^"]*)"/gi)].map((match) => match[1]);
      const text = mailHtmlToText(`${attachments.join(" ")} ${body}`).slice(0, 200000);
      return { mid, text };
    } catch (error) {
      return { mid, error: error?.message || "본문을 가져오지 못했습니다." };
    }
  }));
  return { results };
}

function mailHtmlToText(html) {
  const stripped = String(html || "")
    .replace(/<(script|style)\b[\s\S]*?<\/\1>/gi, " ")
    .replace(/<!--[\s\S]*?-->/g, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ");
  return decodeHtml(stripped).replace(/\s+/g, " ").trim();
}

// 목록을 조회하지 않고 받은 편지함의 안읽은 메일 수만 확인한다(웹메일 checkDefaultFolderCount와 동일).
async function requestMailUnreadCount(meta) {
  if (!meta?.K) throw new Error("사내메일 세션 정보가 없습니다. 받은 편지함을 다시 조회하세요.");
  const response = await request(`${NIW}/wma/fld.do`, {
    method: "POST",
    headers: { ...formHeaders(), "X-Requested-With": "XMLHttpRequest" },
    body: "acton=defaultfoldercount"
  });
  let counts;
  try { counts = JSON.parse(response.text); } catch {
    ensureMailPage(response.text);
    throw new Error("사내메일 세션이 만료되었습니다. 다시 로그인하세요.");
  }
  return { unread: Math.max(0, Number(counts?.inbox_unread_count) || 0) };
}

async function openMailPopup(item, meta) {
  const number = String(item?.Number || "").trim();
  const mid = String(item?.Mid || "").trim();
  const path = String(item?.Path || "INBOX").trim();
  if (!meta?.K || !number || !mid || path !== "INBOX") throw new Error("메일 열기 정보가 올바르지 않습니다.");
  const now = Date.now();
  for (const [key, value] of mailPopupPayloads) {
    if (now - value.createdAt > 60000) mailPopupPayloads.delete(key);
  }
  const token = crypto.randomUUID();
  mailPopupPayloads.set(token, {
    createdAt: now,
    action: `${NIW}/wma/fld.do`,
    fields: {
      acton: "viewmessage", path, number, secure: "false", lowMode: "false",
      viewMode: "normalmessages", order: "", mid, pagename: "message", popup: "true", K: meta.K
    }
  });
  try {
    await chrome.windows.create({
      url: `${NIW}/wma/fld.do#codexMailPopupToken=${encodeURIComponent(token)}`,
      type: "popup", width: 1000, height: 820, focused: true
    });
  } catch (error) {
    mailPopupPayloads.delete(token);
    throw error;
  }
  return { opened: true };
}

function takeMailPopupPayload(token) {
  const key = String(token || "");
  const payload = mailPopupPayloads.get(key);
  mailPopupPayloads.delete(key);
  if (!payload || Date.now() - payload.createdAt > 60000) throw new Error("메일 팝업 요청이 만료되었습니다. 제목을 다시 눌러주세요.");
  return { action: payload.action, fields: payload.fields };
}

function notifyMailViewed(number, wasUnread, sender, mid = "") {
  const senderUrl = String(sender?.tab?.url || sender?.url || "");
  if (!senderUrl.startsWith(`${NIW}/wma/fld.do`)) throw new Error("사내메일 열람 페이지를 확인하지 못했습니다.");
  if (!String(number || "").trim()) throw new Error("열람한 메일 번호가 없습니다.");
  if (wasUnread) broadcastUiMessage({ type: "mail.refresh", reason: "unread.message.viewed", number: String(number).trim(), mid: String(mid || "").trim() });
  return { notified: wasUnread };
}

function ensureMailPage(html) {
  if (/<title[^>]*>\s*세션\s*에러\s*<\/title>/is.test(html)
      || /(?:로그인|login)[^<]{0,30}(?:필요|required)/i.test(html)) {
    throw new Error("사내메일 세션이 만료되었습니다. 다시 로그인하세요.");
  }
}

async function prepareHandy() {
  const portalEntry = `${PORTAL}/jeon/jeonja.jsp?menuType=approval&callType=callMenu`;
  let ssoPage = await request(portalEntry);
  if (!ssoPage.url.startsWith(`${NIW}/sso/index.jsp`)) {
    await prepareMisSession();
    ssoPage = await request(portalEntry);
  }
  const inputs = extractInputs(ssoPage.text);
  const handyK = inputs.K;
  if (!handyK) throw new Error("핸디웨어 SSO 응답에서 K를 찾지 못했습니다.");
  await request(`${NIW}/bms/login.cmmn`, { method: "POST", headers: formHeaders(), body: new URLSearchParams({ K: handyK }).toString() });
  const frameFields = {};
  for (const key of ["K", "GWLANG", "ctms", "gnbType", "flagFromHome", "bodyView", "linkage", "mainurl", "CLOSEOFF", "isPortal", "menuType"]) {
    if (key in inputs) frameFields[key] = inputs[key];
  }
  await request(`${NIW}/jsp/main/frame.jsp`, { method: "POST", headers: formHeaders(), body: new URLSearchParams(frameFields).toString() });
  await chrome.cookies.set({ url: `${NIW}/`, name: "pageUnit", value: "50", path: "/", secure: true });
  const meta = await discoverHandyMetadata(handyK);
  startHandyNotification(meta.UserId);
  return meta;
}

async function discoverHandyMetadata(handyK) {
  const menuUrl = `${NIW}/jsp/main/menu.jsp?K=${encodeURIComponent(handyK)}&menuType=approval&flagFromHome=`;
  const menu = await request(menuUrl);
  ensureHandyPage(menu.text);
  const query = {
    USU: requireJs(menu.text, "usu"), DOCADMIN: requireJs(menu.text, "isDocAdmin"),
    SIMSAJA: requireJs(menu.text, "isSimsaJa"), SUSINADMIN: requireJs(menu.text, "isSusinAdmin"),
    DEPTID: requireJs(menu.text, "GPSaveDocDeptID"), USERDEPTID: requireJs(menu.text, "UserDeptID"),
    "$ONMENU$": "MENU_HOMS_SBOX", "$MENUMASK$": "4294967295", "$INITCALL$": "false",
    "$EFKEY$": handyK, EFKEY: handyK, K: handyK, _NOARG: String(Date.now())
  };
  const frame = await request(`${NIW}/bms/cz/cb/viw/retrieveApprFrame.act?${new URLSearchParams(query)}`);
  ensureHandyPage(frame.text);
  const privatePath = frame.text.match(/(?:src|href)\s*=\s*["']([^"']*retrieveFldrPrivate\.act[^"']*)/is)?.[1];
  if (!privatePath) throw new Error("핸디웨어 개인 결재폴더 주소를 찾지 못했습니다.");
  const privateUrl = new URL(decodeHtml(privatePath), frame.url).href;
  const privatePage = await request(privateUrl);
  ensureHandyPage(privatePage.text);
  const meta = {
    K: requireJs(privatePage.text, "g_K"), UserId: requireJs(privatePage.text, "g_userid"),
    DeptId: requireJs(privatePage.text, "g_deptid"), UserDeptId: requireJs(privatePage.text, "g_userdeptid"),
    SaveDeptId: requireJs(privatePage.text, "g_deptid"), Referer: frame.url
  };
  const treeBase = {
    userId: meta.UserId, deptId: meta.DeptId, userDeptId: meta.UserDeptId,
    exids: extractJs(privatePage.text, "g_EXIDS"), K: meta.K, actFldr: "0", auditorFlag: "",
    fMode: "appr", cacheType: "1", _NOARG: String(Date.now())
  };
  treeBase.RETURNURLPARAM = new URLSearchParams(treeBase).toString();
  const tree = await request(`${NIW}/bms/com/hs/gwweb/folder/retrieveFldrPrivateTree.act`, {
    method: "POST", headers: formHeaders(), body: new URLSearchParams(treeBase).toString()
  });
  ensureHandyPage(tree.text);
  meta.Wait = extractHandyFolder(tree.text, "공람대기", "3020");
  meta.Complete = extractHandyFolder(tree.text, "공람완료", "3010");
  return meta;
}

async function requestHandyPage(kind, pageNumber, paginationFields, meta) {
  if (!meta?.K) throw new Error("공람 세션 정보가 없습니다. 공람 세션을 다시 준비하세요.");
  const isWait = kind === "wait";
  const folder = meta[isWait ? "Wait" : "Complete"];
  const folderName = isWait ? "공람대기" : "공람완료";
  const endpoint = isWait ? "retrieveCnrsWaitDocList.act" : "retrieveCnrsComptDocList.act";
  let fields;
  if (pageNumber === 1) {
    fields = {
      fldrName: folderName, deptId: meta.DeptId, userId: meta.UserId, userDeptId: meta.UserDeptId,
      saveDeptId: meta.SaveDeptId, APPLID: folder.AppId, applId: folder.AppId, applType: folder.Type,
      fldrId: folder.Id, customFolder: "false", K: meta.K, _NOARG: String(Date.now())
    };
    fields.RETURNURLPARAM = new URLSearchParams(fields).toString();
  } else {
    fields = { ...(paginationFields || {}), pageIndex: String(pageNumber), pageUnit: "50", target_page: String(pageNumber) };
  }
  const url = `${NIW}/bms/com/hs/gwweb/appr/${endpoint}`;
  const response = await request(url, { method: "POST", headers: formHeaders(), body: new URLSearchParams(fields).toString() });
  ensureHandyPage(response.text);
  return { html: response.text, folderName };
}

async function prepareDocumentCabinet() {
  const portalEntry = `${PORTAL}/jeon/jeonja.jsp?menuType=cabinet&callType=callMenu`;
  let ssoPage = await request(portalEntry);
  if (!ssoPage.url.startsWith(`${NIW}/sso/index.jsp`)) {
    await prepareMisSession();
    ssoPage = await request(portalEntry);
  }
  const inputs = extractInputs(ssoPage.text);
  const handyK = inputs.K;
  if (!handyK) throw new Error("핸디웨어 문서함 SSO 응답에서 K를 찾지 못했습니다.");
  await request(`${NIW}/bms/login.cmmn`, { method: "POST", headers: formHeaders(), body: new URLSearchParams({ K: handyK }).toString() });
  const frameFields = {};
  for (const key of ["K", "GWLANG", "ctms", "gnbType", "flagFromHome", "bodyView", "linkage", "mainurl", "CLOSEOFF", "isPortal", "menuType"]) {
    if (key in inputs) frameFields[key] = inputs[key];
  }
  await request(`${NIW}/jsp/main/frame.jsp`, { method: "POST", headers: formHeaders(), body: new URLSearchParams(frameFields).toString() });
  await chrome.cookies.set({ url: `${NIW}/`, name: "pageUnit", value: "50", path: "/", secure: true });

  const menu = await request(`${NIW}/jsp/main/menu.jsp?K=${encodeURIComponent(handyK)}&menuType=cabinet&flagFromHome=`);
  ensureHandyPage(menu.text);
  const userId = String(requireJs(menu.text, "user_id"));
  const deptId = requireJs(menu.text, "GPSaveDocDeptID");
  const userDeptId = requireJs(menu.text, "UserDeptID");
  const docAdmin = String(requireJs(menu.text, "isDocAdmin")) === "true" ? "1" : "0";
  const query = {
    USU: userId, DOCADMIN: docAdmin, SIMSAJA: String(requireJs(menu.text, "isSimsaJa")) === "true" ? "1" : "0",
    SUSINADMIN: String(requireJs(menu.text, "isSusinAdmin")) === "true" ? "1" : "0", DEPTID: deptId, USERDEPTID: userDeptId,
    "$ONMENU$": "MENU_HOMS_DRAFT_BOX", "$MENUMASK$": "4294967295", "$INITCALL$": "false",
    "$EFKEY$": handyK, EFKEY: handyK, K: handyK, _NOARG: String(Date.now())
  };
  const frame = await request(`${NIW}/bms/cz/cb/viw/retrieveDocFrame.act?${new URLSearchParams(query)}`);
  ensureHandyPage(frame.text);
  const departmentPath = frame.text.match(/(?:src|href)\s*=\s*["']([^"']*retrieveDocFldrDept\.act[^"']*)/is)?.[1];
  if (!departmentPath) throw new Error("핸디웨어 문서함 부서 폴더 주소를 찾지 못했습니다.");
  const departmentPage = await request(new URL(decodeHtml(departmentPath), frame.url).href);
  ensureHandyPage(departmentPage.text);
  const year = extractJs(departmentPage.text, "yearCurrent") || String(new Date().getFullYear());
  // HAR의 공유 부서 트리 요청과 동일한 필드로 부서별 기록물등록대장을 조회한다.
  const treeFields = {
    userId, deptId, userDeptId, fMode: "doc", exids: extractJs(departmentPage.text, "g_EXIDS"),
    actFldr: "0", K: handyK, szyear: year, _NOARG: String(Date.now())
  };
  treeFields.RETURNURLPARAM = new URLSearchParams(treeFields).toString();
  const tree = await request(`${NIW}/bms/com/hs/gwweb/folder/retrieveDocFldrPublicTree.act`, {
    method: "POST", headers: formHeaders(), body: new URLSearchParams(treeFields).toString()
  });
  ensureHandyPage(tree.text);
  const departments = extractDocumentDepartments(tree.text);
  if (!departments.length) throw new Error("핸디웨어 공유 폴더 트리에서 부서 목록을 찾지 못했습니다.");
  const selected = departments.find((department) => department.DeptId === deptId)
    || departments.find((department) => department.DeptId === userDeptId)
    || departments[0];
  return {
    K: handyK, UserId: userId, DeptId: selected.DeptId, UserDeptId: userDeptId, Year: year,
    SelectedDepartmentId: selected.DeptId, Departments: departments, Document: selected.Document
  };
}

function extractDocumentDepartments(html) {
  const departments = [];
  const seen = new Set();
  let departmentName = "";
  const itemPattern = /new\s+WebFXTreeItem\(\s*(["'])(.*?)\1\s*,\s*(?:null|["'][^"']*["'])\s*,\s*(["'])(.*?)\3/gi;
  for (const match of html.matchAll(itemPattern)) {
    const name = decodeHtml(match[2]).trim();
    const values = decodeHtml(match[4]).split(",");
    if (values[0] === "00000000000000000000" && values[2] === "0") {
      departmentName = name;
      continue;
    }
    if (!departmentName || values[2] !== "8010" || !values[0] || !values[6] || seen.has(values[6])) continue;
    seen.add(values[6]);
    departments.push({
      Name: departmentName,
      DeptId: values[6],
      Document: {
        Id: values[0], Type: values[1], AppId: values[2], AppType: values[3], Name: name,
        BizUnitCode: values[6] || "", FolderYear: values[7] || "0000", FolderEndYear: values[8] || "9999",
        InfoYear: values[9] || "0000", ProductionYear: values[10] || "0000", ProductionEndYear: values[11] || "9999",
        Share: true
      }
    });
  }
  return departments;
}

async function requestDocumentPage(pageNumber, paginationFields, meta, criteria = {}) {
  if (!meta?.K || !meta?.Document?.Id) throw new Error("문서함 세션 정보가 없습니다. 문서함 세션을 다시 준비하세요.");
  let fields;
  if (pageNumber === 1) {
    const folderFields = {
      fldrName: meta.Document.Name, hideFormIds: "", deptId: meta.DeptId,
      APPLID: meta.Document.AppId, applId: meta.Document.AppId, fldrId: meta.Document.Id,
      APPLTYPE: meta.Document.AppType, fldrShare: meta.Document.Share ? "Y" : "",
      folderEndYear: meta.Year, fldrYear: meta.Document.FolderYear, fldrEndYear: meta.Document.FolderEndYear,
      fldrInfoYear: meta.Document.InfoYear, afdProdYear: meta.Document.ProductionYear,
      afdEndYear: meta.Document.ProductionEndYear, K: meta.K, _NOARG: String(Date.now())
    };
    fields = {
      ...folderFields, RETURNURLPARAM: new URLSearchParams(folderFields).toString(),
      detailSearch: "", detailSearchSort: "", excel: "", selectFolderYear: meta.Year,
      externalDocPrint: "false", searchName: "", isIndexFlag: "false", customFolder: "false",
      searchCriteriaProperty: "[]", informalDoc: "", sj: String(criteria.title || ""),
      reportr: String(criteria.drafter || ""), registDate: String(criteria.registrationFrom || ""),
      registDate3: String(criteria.registrationTo || ""), docNo: String(criteria.documentNumber || ""),
      lastSignerNm: "", draftDate: "", draftDate3: "", coMan: String(criteria.receiver || ""),
      orgReportr: "", enfrcDt: "", enfrcDt3: "", docKnd: "", reportCours: "",
      _readngLmtt: "on", reportCoursFilterTy: "", reportCoursPosition: "", reportCoursPositionID: "",
      reportCoursDuty: "", reportCoursDutyID: "", formName: "",
      orgDraftDeptName: String(criteria.draftDepartment || ""), _othbcAt: "on",
      orgRegNo: "", orgDocRegNo: "", _detachedDocNo: "on",
      regClass: "", sanctnDocTy: "", specialList: "", coManID: "", reportrID: "",
      reportrDeptID: "", orgReportrID: "", orgReportrDeptID: "", orgDraftDeptID: "",
      reportCoursID: "", reportCoursDeptID: "", pageUnit: "50",
      userId: meta.UserId, deptId: meta.DeptId, pageIndex: "1", docAttribute: "", sendType: "",
      fldrInfoYear: meta.Document.InfoYear, K: meta.K
    };
  } else {
    fields = {
      ...(paginationFields || {}),
      // 검색 결과 HTML은 페이지네이션 폼의 검색어 값을 비워서 반환한다.
      // 따라서 다음 페이지마다 현재 검색 조건을 명시적으로 다시 전송해야 한다.
      sj: String(criteria.title || ""), reportr: String(criteria.drafter || ""),
      registDate: String(criteria.registrationFrom || ""), registDate3: String(criteria.registrationTo || ""),
      docNo: String(criteria.documentNumber || ""), coMan: String(criteria.receiver || ""),
      orgDraftDeptName: String(criteria.draftDepartment || ""),
      K: meta.K, userId: meta.UserId, deptId: meta.DeptId, userDeptId: meta.UserDeptId,
      fldrShare: meta.Document.Share ? "Y" : "", fldrId: meta.Document.Id, applId: meta.Document.AppId,
      pageIndex: String(pageNumber), pageUnit: "50", target_page: String(pageNumber)
    };
  }
  const query = new URLSearchParams({ leftMenu: "1", userId: meta.UserId, deptId: meta.DeptId });
  const response = await request(`${NIW}/bms/com/hs/gwweb/doc/retrieveDocRegistBizUnitList.act?${query}`, {
    method: "POST", headers: formHeaders(), body: new URLSearchParams(fields).toString()
  });
  ensureHandyPage(response.text);
  return { html: response.text };
}

async function requestDocumentClientUrl(item, meta) {
  if (!meta?.K || !meta?.Document?.AppId || !item?.ViewData?.Fields?.length) {
    throw new Error("선택한 문서의 열람정보가 없습니다. 문서함을 다시 조회하세요.");
  }
  const field = (name, fallback = 0) => getNamedField(item.ViewData, name, fallback);
  const apprId = field("APPRID", 1) || item.ViewData.DocumentIndexId;
  if (!apprId) throw new Error("선택한 문서의 문서 ID를 확인하지 못했습니다.");

  const permission = await request(`${NIW}/bms/com/hs/gwweb/appr/chkDocView.act`, {
    method: "POST",
    headers: { ...formHeaders(), Accept: "application/json, text/javascript, */*; q=0.01", "X-Requested-With": "XMLHttpRequest" },
    body: new URLSearchParams({
      DOCID: apprId, USERID: meta.UserId, APPLID: meta.Document.AppId,
      FLDRSHARE: meta.Document.Share ? "true" : "false", VIEWRANGE: field("VIEWRESTRICTION", 36) || "0", _: ""
    }).toString()
  });
  let permissionPayload;
  try { permissionPayload = JSON.parse(permission.text); } catch { throw new Error("문서 열람 권한 응답을 해석하지 못했습니다."); }
  if (!permissionPayload.ok) throw new Error(permissionPayload.message || "이 문서를 열람할 권한이 없습니다.");

  // 비전자문서(WORDTYPE=8)는 HANDY가 열지 못하므로 포털과 같은 웹 팝업으로 연다.
  if (isNoElecItem(item, 6)) {
    await openNoElecPopup(noElecViewUrl(item, meta, meta.Document.AppId, meta.Document.Share));
    return { opened: true };
  }

  const params = {
    USERID: meta.UserId, APPRIDLIST: apprId, APPRDEPTID: meta.DeptId, APPRIDXID: apprId,
    APPLID: meta.Document.AppId, DOCINFOIDX: "", CLTAPP: "1", APPRSTATUSLIST: field("APPRSTATUS", 2),
    APPRTYPELIST: field("APPRTYPE", 4), MENUMASKLIST: field("MENUMASK", 11),
    EXTERNALDOCF: field("EXTERNALDOCF", 5), EXTERNALDOCFLIST: field("EXTERNALDOCF", 5),
    DRAFTSRC: field("DRAFTSRC", 24), DRAFTSRCLIST: field("DRAFTSRC", 24),
    POSTSTATUSLIST: field("POSTSTATUS", 27), WEBIP: NIW, USERAGENT: "edge", XSCLTMODE: "0",
    WORDTYPE: field("WORDTYPE", 6), APPRDEPTIDLIST: field("APPRDEPTID", 23) || meta.DeptId,
    fldrShare: meta.Document.Share ? "true" : "false", fldrShareDeptId: meta.DeptId, externalDocPrint: "false",
    DISCARDFLAGLIST: normalizeBooleanFlag(field("DISUSEDOCFLAG", 37)), DOCATTRLIST: field("DOCATTR", 13),
    ORGAPPRIDLIST: field("ORGAPPRID", 33), SENDIDLIST: field("SENDID", 18), K: meta.K
  };
  const response = await request(`${NIW}/bms/com/hs/gwweb/appr/hstCmdEx.act`, {
    method: "POST",
    headers: { ...formHeaders(), Accept: "application/json, text/javascript, */*; q=0.01", "X-Requested-With": "XMLHttpRequest" },
    body: new URLSearchParams(params).toString()
  });
  let payload;
  try { payload = JSON.parse(response.text); } catch { throw new Error("핸디그룹웨어 문서 실행 응답을 해석하지 못했습니다."); }
  if (!payload.ok || !/^xsclient8:\/\//i.test(payload.clientURL || "")) {
    throw new Error(payload.message || "핸디그룹웨어가 문서 실행 URL을 반환하지 않았습니다.");
  }
  const clientUrl = !/^xsclient8:\/\/handysoft\.co\.kr\/open&/i.test(payload.clientURL)
    ? payload.clientURL.replace(/^xsclient8:\/\//i, "xsclient8://handysoft.co.kr/open&")
    : payload.clientURL;
  await launchHandyNative(clientUrl);
  return { opened: true };
}

function normalizeBooleanFlag(value) {
  if (/^(?:true|1)$/i.test(String(value || ""))) return "1";
  return "0";
}

function isNoElecItem(entry, wordTypeFallback = 5) {
  return Boolean(entry?.ViewData?.NoElec) || getNamedField(entry?.ViewData || {}, "WORDTYPE", wordTypeFallback) === "8";
}

function noElecViewUrl(entry, meta, applId, fldrShare = false) {
  const field = (name, fallback = 0) => getNamedField(entry.ViewData, name, fallback);
  const apprId = field("APPRID", 1) || entry.ViewData.DocumentIndexId;
  // 포털 doCallNoelecView가 여는 팝업 주소와 같은 파라미터 순서·값을 쓴다.
  const query = new URLSearchParams({
    DOCID: apprId, USERID: meta.UserId, DEPTID: meta.UserDeptId || meta.DeptId,
    SENDID: entry.ViewData.NoElec?.SendId || field("SENDID") || "00000000000000000000", APPLID: applId,
    PARTICIPANTID: field("PARTICIPANTID"), externalDocPrint: "false", APPRIDLIST: apprId,
    fldrShare: fldrShare ? "true" : "false", SIGNERTYPELIST: field("SIGNERTYPE"), ADDOFFUSERIDLIST: field("ADDOFFUSERID")
  });
  return `${NIW}/bms/com/hs/gwweb/doc/ppd/retrieveInqirePrdctnDoc.act?${query}`;
}

async function openNoElecPopup(url) {
  // 팝업 페이지가 로드되면서 스스로 공람완료(retrieveDocCnrsComptCnfirm)와 열람 로그를 남긴다.
  await chrome.windows.create({ url, type: "popup", width: 800, height: 730, focused: true });
}

async function openNoElecDocument(kind, entry, meta) {
  await openNoElecPopup(noElecViewUrl(entry, meta, meta[kind === "wait" ? "Wait" : "Complete"].AppId));
}

async function confirmNoElecCirculation(entry, meta, title = "") {
  const field = (name, fallback = 0) => getNamedField(entry.ViewData, name, fallback);
  const apprId = field("APPRID", 1) || entry.ViewData.DocumentIndexId;
  const headers = { ...formHeaders(), Accept: "application/json, text/javascript, */*; q=0.01", "X-Requested-With": "XMLHttpRequest" };
  const response = await request(`${NIW}/bms/com/hs/gwweb/appr/retrieveDocCnrsComptCnfirm.act`, {
    method: "POST", headers,
    body: new URLSearchParams({ apprID: apprId, UID: meta.UserId, PARTICIPANTID: field("PARTICIPANTID"), OPINION: "", _: "" }).toString()
  });
  let payload;
  try { payload = JSON.parse(response.text); } catch { throw new Error("비전자문서 공람완료 응답을 해석하지 못했습니다."); }
  if (!payload.ok || Number(payload.succCnt || 0) < 1) throw new Error(payload.message || `비전자문서 공람완료에 실패했습니다: ${title || apprId}`);
  await request(`${NIW}/bms/com/hs/gwweb/actionlog/addActionLog.act`, {
    method: "POST", headers, body: new URLSearchParams({ DOCID: apprId, TITLE: title, ACTION: "S7" }).toString()
  }).catch(() => {});
}

async function requestHandyClientUrl(kind, item, selectedItems, meta, automaticTitles = null) {
  const items = selectedItems?.length ? selectedItems : [item];
  const automatic = Array.isArray(automaticTitles);
  if (!items.some(isNoElecItem)) return launchHandyClientForItems(kind, item, items, meta, automaticTitles);

  if (!automatic) {
    // 수동 열람: 비전자문서는 HANDY가 열지 못하므로(wordtype=8 오류) 포털과 같은 웹 팝업으로 연다.
    const targets = isNoElecItem(item) ? items.filter(isNoElecItem) : [];
    if (targets.length) {
      for (const entry of targets) await openNoElecDocument(kind, entry, meta);
      return { opened: true, readCount: targets.length, notificationConnected: handyNotificationConnected };
    }
    return launchHandyClientForItems(kind, item, items.filter((entry) => !isNoElecItem(entry)), meta, null);
  }

  // 자동공람: 비전자문서는 서버에 공람완료를 직접 요청하고, 나머지는 기존 HANDY 자동 열람으로 처리한다.
  let readCount = 0;
  const handyItems = [];
  const handyTitles = [];
  for (const [index, entry] of items.entries()) {
    if (isNoElecItem(entry)) {
      await confirmNoElecCirculation(entry, meta, automaticTitles[index] || entry.Title || "");
      readCount += 1;
    } else {
      handyItems.push(entry);
      handyTitles.push(automaticTitles[index]);
    }
  }
  if (handyItems.length) {
    const result = await launchHandyClientForItems(kind, handyItems[0], handyItems, meta, handyTitles);
    readCount += Number(result.readCount || handyItems.length);
  }
  return { opened: true, readCount, notificationConnected: handyNotificationConnected };
}

async function launchHandyClientForItems(kind, item, items, meta, automaticTitles = null) {
  const field = (entry, name, fallback = 0) => getNamedField(entry.ViewData, name, fallback);
  const join = (name, fallback = 0) => items.map((entry) => field(entry, name, fallback)).join(",");
  // 공람완료 목록에는 SIGNERTYPE·PARTICIPANTID·ADDOFFUSERID 열이 없다. 여러 건을 열 때 ","처럼
  // 빈 값만 이어 붙여 보내면 HANDY가 문서를 열지 못하므로, 포털처럼 빈 문자열(또는 생략)로 보낸다.
  const joinOptional = (name) => { const values = items.map((entry) => field(entry, name)); return values.some(Boolean) ? values.join(",") : ""; };
  const folder = meta[kind === "wait" ? "Wait" : "Complete"];
  const params = {
    USERID: meta.UserId, APPRIDLIST: join("APPRID", 1), APPRDEPTID: meta.DeptId,
    APPRIDXID: item.ViewData.DocumentIndexId, WORDTYPE: join("WORDTYPE", 5),
    APPRSTATUSLIST: join("APPRSTATUS", 2), APPRTYPELIST: join("APPRTYPE", 4),
    MENUMASKLIST: join("MENUMASK", 6), SIGNERTYPELIST: joinOptional("SIGNERTYPE"), APPLID: folder.AppId,
    PARTICIPANTID: field(item, "PARTICIPANTID"), EXTERNALDOCF: field(item, "EXTERNALDOCF", 10),
    EXTERNALDOCFLIST: join("EXTERNALDOCF", 10), DRAFTSRCLIST: join("DRAFTSRC", 12),
    menuID: item.ViewData.MenuId, WEBIP: NIW, USERAGENT: "edge", K: meta.K,
    DOCATTRLIST: join("DOCATTR", 9), externalDocPrint: "false", CLTAPP: "1", fldrShare: "false",
    fldrShareDeptId: meta.DeptId, ORGAPPRIDLIST: join("ORGAPPRID", 13), _NOARG: String(Date.now())
  };
  const participantList = joinOptional("PARTICIPANTID");
  const additionalList = joinOptional("ADDOFFUSERID");
  if (participantList) params.PARTICIPANTIDLIST = participantList;
  if (additionalList) params.ADDOFFUSERIDLIST = additionalList;
  if (item.ViewData.BatchProcess) params.BATCHPROCESS = item.ViewData.BatchProcess;
  const response = await request(`${NIW}/bms/com/hs/gwweb/appr/hstCmdEx.act?extensionFolder=${encodeURIComponent(kind)}`, {
    method: "POST", headers: { ...formHeaders(), Accept: "application/json, text/javascript, */*; q=0.01", "X-Requested-With": "XMLHttpRequest" },
    body: new URLSearchParams(params).toString()
  });
  let payload;
  try { payload = JSON.parse(response.text); } catch { throw new Error("핸디그룹웨어 문서 실행 응답을 해석하지 못했습니다."); }
  if (!payload.ok || !/^xsclient8:\/\//i.test(payload.clientURL || "")) throw new Error("핸디그룹웨어가 안전한 문서 실행 URL을 반환하지 않았습니다.");
  const clientUrl = !/^xsclient8:\/\/handysoft\.co\.kr\/open&/i.test(payload.clientURL)
    ? payload.clientURL.replace(/^xsclient8:\/\//i, "xsclient8://handysoft.co.kr/open&")
    : payload.clientURL;
  const automatic = Array.isArray(automaticTitles);
  const launchResult = await launchHandyNative(clientUrl, automatic ? { automatic: true, titles: automaticTitles } : {});
  return { opened: true, readCount: launchResult.readCount, notificationConnected: handyNotificationConnected };
}

function startHandyNotification(userId) {
  if (!userId) return;
  if (handyNotificationUserId === userId && handyNotificationSocket
      && [WebSocket.CONNECTING, WebSocket.OPEN].includes(handyNotificationSocket.readyState)) return;
  stopHandyNotification(false);
  handyNotificationUserId = userId;
  const serverId = String(Math.floor(Math.random() * 1000)).padStart(3, "0");
  const sessionId = randomSockJsSessionId();
  const socket = new WebSocket(`wss://niw.humetro.busan.kr/noti/${serverId}/${sessionId}/websocket`);
  handyNotificationSocket = socket;
  socket.addEventListener("message", (event) => handleHandyNotificationFrame(socket, event.data));
  socket.addEventListener("close", () => {
    if (handyNotificationSocket !== socket) return;
    handyNotificationConnected = false;
    clearInterval(handyNotificationPingTimer);
    handyNotificationPingTimer = 0;
    handyNotificationSocket = null;
    if (handyNotificationUserId) {
      clearTimeout(handyNotificationReconnectTimer);
      handyNotificationReconnectTimer = setTimeout(() => startHandyNotification(handyNotificationUserId), 10000);
    }
  });
  socket.addEventListener("error", () => { try { socket.close(); } catch {} });
}

function handleHandyNotificationFrame(socket, frame) {
  if (socket !== handyNotificationSocket || typeof frame !== "string") return;
  if (frame === "o") {
    handyNotificationConnected = true;
    sendSockJsMessage(socket, { type: "ping" });
    sendSockJsMessage(socket, { type: "register", address: `appr_${handyNotificationUserId}` });
    clearInterval(handyNotificationPingTimer);
    handyNotificationPingTimer = setInterval(() => sendSockJsMessage(socket, { type: "ping" }), 5000);
    return;
  }
  if (frame === "h" || !frame.startsWith("a")) return;
  let messages;
  try { messages = JSON.parse(frame.slice(1)); } catch { return; }
  for (const encoded of messages) {
    let envelope;
    try { envelope = JSON.parse(encoded); } catch { continue; }
    if (envelope.type !== "rec" || envelope.address !== `appr_${handyNotificationUserId}`) continue;
    let body = envelope.body;
    if (typeof body === "string") {
      try { body = JSON.parse(body); } catch { body = {}; }
    }
    if (body?.command === "refresh") broadcastUiMessage({ type: "handy.refresh" });
  }
}

function sendSockJsMessage(socket, message) {
  if (socket?.readyState !== WebSocket.OPEN) return;
  socket.send(JSON.stringify([JSON.stringify(message)]));
}

function stopHandyNotification(clearUser = true) {
  clearTimeout(handyNotificationReconnectTimer);
  clearInterval(handyNotificationPingTimer);
  handyNotificationReconnectTimer = 0;
  handyNotificationPingTimer = 0;
  handyNotificationConnected = false;
  const socket = handyNotificationSocket;
  handyNotificationSocket = null;
  if (clearUser) handyNotificationUserId = "";
  try { socket?.close(); } catch {}
}

function randomSockJsSessionId() {
  const alphabet = "abcdefghijklmnopqrstuvwxyz0123456789";
  return Array.from({ length: 8 }, () => alphabet[Math.floor(Math.random() * alphabet.length)]).join("");
}

async function requestHandyFolderCount(meta) {
  const response = await request(`${NIW}/bms/getApprovalFolderCount.act`, {
    method: "POST", headers: { ...formHeaders(), Accept: "application/json, text/javascript, */*; q=0.01", "X-Requested-With": "XMLHttpRequest" },
    body: new URLSearchParams({ userId: meta.UserId }).toString()
  });
  let payload;
  try { payload = JSON.parse(response.text); } catch { throw new Error("핸디웨어 폴더 건수 응답을 해석하지 못했습니다."); }
  const publicWait = Number(payload.publicwait);
  if (!Number.isFinite(publicWait)) throw new Error("핸디웨어 공람대기 건수를 확인하지 못했습니다.");
  return { publicWait };
}

async function launchHandyNative(clientUrl, options = {}) {
  let response;
  try {
    response = await chrome.runtime.sendNativeMessage(HANDY_NATIVE_HOST, { url: clientUrl, ...options });
  } catch (error) {
    throw new Error("핸디웨어 실행 도우미가 설치되지 않았습니다. native-host/install-native-host.ps1을 관리자 권한 없이 한 번 실행하세요.");
  }
  if (!response?.ok) throw new Error(response?.error || "핸디웨어 실행 도우미가 문서를 열지 못했습니다.");
  return response;
}

function getNamedField(viewData, name, fallback = 0) {
  const index = viewData.FieldIndexes?.[name] || fallback;
  return index > 0 ? (viewData.Fields[index - 1] || "") : "";
}

function extractInputs(html) {
  const values = {};
  for (const tag of html.match(/<input\b[^>]*>/gis) || []) {
    const name = attr(tag, "name");
    if (name) values[name] = decodeHtml(attr(tag, "value"));
  }
  return values;
}

function extractJs(html, name) {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return decodeHtml(html.match(new RegExp(`(?:var\\s+)?${escaped}\\s*=\\s*(["'])(.*?)\\1\\s*;`, "is"))?.[2] || "");
}
function requireJs(html, name) { const value = extractJs(html, name); if (!value) throw new Error(`핸디웨어 동적 값 '${name}'을 찾지 못했습니다.`); return value; }
function ensureHandyPage(html) { if (/<title[^>]*>\s*세션\s*에러\s*<\/title>/is.test(html)) throw new Error("HANDY_SESSION_EXPIRED: 핸디웨어 세션이 만료되었습니다."); }
function extractHandyFolder(html, label, appId) {
  const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = html.match(new RegExp(`new\\s+WebFXTreeItem\\(\\s*["']${escaped}["']\\s*,\\s*["']([^"']+)["']\\s*,\\s*["']([^"']+)["']`, "is"));
  if (!match) throw new Error(`${label} 폴더를 찾지 못했습니다.`);
  const parts = match[2].split(",");
  if (parts.length < 4 || parts[2].trim() !== appId) throw new Error(`${label} 폴더 메타데이터가 예상과 다릅니다.`);
  return { Id: match[1], AppId: parts[2].trim(), Type: parts[3].trim() };
}

function attr(tag, name) {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return tag.match(new RegExp(`\\b${escaped}\\s*=\\s*"([^"]*)"`, "is"))?.[1]
    ?? tag.match(new RegExp(`\\b${escaped}\\s*=\\s*'([^']*)'`, "is"))?.[1] ?? "";
}
function formHeaders() { return { "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8" }; }
function decodeXml(value) { return decodeHtml(value); }
function decodeHtml(value) {
  return String(value || "").replace(/&#(x[0-9a-f]+|\d+);/gi, (_, code) => String.fromCodePoint(parseInt(code.replace(/^x/i, ""), /^x/i.test(code) ? 16 : 10)))
    .replaceAll("&quot;", '"').replaceAll("&#39;", "'").replaceAll("&lt;", "<").replaceAll("&gt;", ">").replaceAll("&amp;", "&");
}
function safeUrl(url) { try { const parsed = new URL(url); return parsed.origin + parsed.pathname; } catch { return "요청 URL"; } }
function normalizeError(error) { return { message: error?.message || String(error), name: error?.name || "Error" }; }
