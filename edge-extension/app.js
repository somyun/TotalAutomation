const state = {
  handyMeta: null,
  handyKind: "",
  handyRows: [],
  filteredHandyRows: [],
  documentMeta: null,
  documentDepartmentId: "",
  documentRows: [],
  filteredDocumentRows: [],
  documentFilters: { status: new Set(), registrationType: new Set() },
  documentPage: 0,
  documentTotal: 0,
  documentTotalPages: 1,
  documentPaginationFields: null,
  documentCriteria: {},
  documentKeywordCounts: [],
  documentLoading: false,
  documentGeneration: 0,
  mailMeta: null,
  mailRows: [],
  mailPage: -1,
  mailTotal: 0,
  mailTotalPages: 1,
  mailLoading: false,
  mailGeneration: 0,
  mailViewMode: "new",
  mailViewManual: false,
  mailDefaultPending: true,
  openingMailIndex: -1,
  mailQuery: null,
  // 새 메일(R0) 표시는 서버에서 목록을 다시 조회하면 안읽음(R1)으로 바뀔 수 있어,
  // 한 번 새 메일로 확인한 메일은 읽을 때까지 이 집합(Mid)에 유지한다.
  mailNewMids: new Set(),
  mailViewedMids: new Map(),
  mailUnreadCount: -1,
  // 제목+내용 검색용 본문 캐시(Mid → 소문자 텍스트). 메모리에만 두고 로그아웃·종료 시 사라진다.
  mailBodyCache: new Map(),
  mailBodyScanComplete: false,
  mailContentFailed: 0,
  mailBadgeBusy: false,
  mailBadgeTimer: 0,
  driverRows: [],
  sessionConnected: false,
  filters: { status: new Set(), type: new Set() },
  filterStates: { wait: createHandyFilterState("wait"), complete: createHandyFilterState("complete") },
  openFilterMenu: "",
  openingDocumentIndex: -1,
  openingCabinetDocumentIndex: -1,
  pendingReadTargets: new Set(),
  pendingReadMonitor: false,
  handySearchGeneration: 0,
  handyRefreshTimer: 0,
  automaticCirculationActive: false,
  automaticCirculationRefreshPending: false,
  handyPointerMoved: false
};

const $ = (id) => document.getElementById(id);
const today = new Date();
const extensionRuntime = globalThis.chrome?.runtime?.id ? globalThis.chrome.runtime : null;
const webViewBridge = !extensionRuntime ? globalThis.chrome?.webview : null;
const webViewPending = new Map();
let webViewRequestSequence = 0;
let sessionRefreshPromise = null;
let manualLogout = false;

if (webViewBridge) {
  webViewBridge.addEventListener("message", (event) => {
    const message = event.data;
    if (message?.kind === "bridge.event") {
      dispatchBackendEvent(message.message);
      return;
    }
    if (message?.kind !== "bridge.response" || !message.requestId) return;
    const pending = webViewPending.get(message.requestId);
    if (!pending) return;
    webViewPending.delete(message.requestId);
    if (message.ok) pending.resolve(message.response);
    else pending.reject(new Error(message.error || "Edge 확장 프로그램 요청이 실패했습니다."));
  });
}

document.querySelectorAll(".tab").forEach((button) => button.addEventListener("click", () => selectTab(button.dataset.tab)));
$("loginButton").addEventListener("click", toggleLogin);
$("portalButton").addEventListener("click", () => busy(["portalButton"], async () => {
  await call("portal.open");
  toast("통합포털을 열었습니다.");
}));
$("saveCredentials").addEventListener("change", updateAccountPreferences);
$("autoLogin").addEventListener("change", updateAccountPreferences);
$("password2").addEventListener("keydown", (event) => {
  if (event.key !== "Enter") return;
  event.preventDefault();
  $("loginButton").click();
});
$("password2").addEventListener("input", (event) => {
  event.target.value = event.target.value.replace(/\D/g, "").slice(0, 6);
});
$("driverSearchButton").addEventListener("click", searchDriver);
$("driverCopyButton").addEventListener("click", copyDriverRows);
$("clearFiltersButton").addEventListener("click", clearFilters);
$("selectAllHandy").addEventListener("change", (event) => {
  $("handyRows").querySelectorAll("input[type=checkbox]").forEach((input) => {
    input.checked = event.target.checked;
    input.closest("tr")?.classList.toggle("selected-row", input.checked);
  });
  updateHandySelectAll();
});
$("statusFilterButton").addEventListener("click", () => toggleFilterMenu("status"));
$("typeFilterButton").addEventListener("click", () => toggleFilterMenu("type"));
for (const id of ["titleFilter", "originalDrafterFilter", "approverFilter", "circulatorFilter"]) {
  $(id).addEventListener("input", applyHandyFilters);
}
$("documentStatusFilterButton").addEventListener("click", () => toggleDocumentFilterMenu("status"));
$("documentRegistrationTypeFilterButton").addEventListener("click", () => toggleDocumentFilterMenu("registrationType"));
for (const id of ["documentNumberFilter", "documentTitleFilter", "documentDrafterFilter", "documentDraftDepartmentFilter", "documentReceiverFilter"]) {
  $(id).addEventListener("keydown", (event) => {
    if (event.key === "Enter") $("documentSearchButton").click();
  });
}
$("documentSearchButton").addEventListener("click", () => busy(["documentSearchButton"], searchDocuments));
$("mailViewToggleButton").addEventListener("click", cycleMailViewMode);
$("mailRefreshButton").addEventListener("click", () => busy(["mailRefreshButton"], searchMail));
$("mailSearchButton").addEventListener("click", () => busy(["mailSearchButton"], runMailSearch));
$("mailSearchClearButton").addEventListener("click", () => {
  $("mailSearchInput").value = "";
  busy(["mailSearchClearButton"], runMailSearch);
});
$("mailSearchInput").addEventListener("keydown", (event) => {
  if (event.key !== "Enter") return;
  event.preventDefault();
  $("mailSearchButton").click();
});
$("mailSearchKind").addEventListener("change", () => {
  if (state.mailQuery) $("mailSearchButton").click();
});
$("documentDepartmentSelect").addEventListener("change", (event) => {
  state.documentDepartmentId = event.target.value;
  busy(["documentDepartmentSelect", "documentSearchButton"], searchDocuments).catch(showError);
});
$("automaticCirculationButton").addEventListener("click", () => busy(["automaticCirculationButton"], automaticCirculation));
window.addEventListener("scroll", maybeLoadNextDocumentPage, { passive: true });
window.addEventListener("scroll", maybeLoadNextMailPage, { passive: true });
setupDateMask("startDate", () => {});
setupDateMask("endDate", () => {});
setupDateMask("draftFrom");
setupDateMask("draftTo");
setupDateMask("documentDateFrom", () => {});
setupDateMask("documentDateTo", () => {});
const yearStart = new Date(today.getFullYear(), 0, 1);
setMaskedDateValue("startDate", formatDate(today));
setMaskedDateValue("endDate", formatDate(new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1)));
for (const [fromId, toId] of [["draftFrom", "draftTo"], ["documentDateFrom", "documentDateTo"]]) {
  setMaskedDateValue(fromId, formatDate(yearStart));
  setMaskedDateValue(toId, formatDate(today));
}
for (const id of ["startDate", "endDate"]) {
  $(id).addEventListener("keydown", (event) => {
    if (event.key === "Enter") $("driverSearchButton").click();
  });
}
for (const id of ["documentDateFrom", "documentDateTo"]) {
  $(id).addEventListener("keydown", (event) => {
    if (event.key === "Enter") $("documentSearchButton").click();
  });
}
document.addEventListener("click", (event) => {
  if (!event.target.closest(".multi-filter")) closeFilterMenus();
  if (!event.target.closest(".date-mask")) closeCalendars();
});
document.addEventListener("mousemove", () => { state.handyPointerMoved = true; }, { passive: true });
function dispatchBackendEvent(message) {
  if (message?.type === "session.changed") refreshSessionStatus(message.reason || "event.unknown").catch(showError);
  if (message?.type === "handy.refresh") scheduleHandyPushRefresh();
  if (message?.type === "mail.refresh") handleMailViewed(message);
}

if (extensionRuntime) extensionRuntime.onMessage.addListener(dispatchBackendEvent);

// 화면 상단의 버전은 manifest.json의 version을 그대로 보여 준다.
fetch("manifest.json").then((response) => response.json()).then((manifest) => {
  if (manifest?.version) $("appVersion").textContent = `v${manifest.version}`;
}).catch(() => {});

initialize().catch(showError);
setInterval(() => refreshSessionStatus("poll.10s").catch(() => {}), 10000);
setInterval(() => refreshMailBadge().catch(() => {}), 60000);

async function initialize() {
  // 브라우저의 기존 세션을 채택해도 새 프로그램 실행의 복구 권한을 활성화한다.
  if (webViewBridge) await call("session.attach");
  const [stored, account] = await Promise.all([
    call("session.status", { diagnosticReason: "initialize", diagnosticVersion: 1 }),
    call("account.settings")
  ]);
  $("saveCredentials").checked = account.exists;
  $("autoLogin").checked = account.exists && account.autoLogin;
  $("employeeId").value = stored.employeeId || account.employeeId || "";
  await refreshSessionStatus();
  if (!state.sessionConnected && account.exists && account.autoLogin) {
    const result = await call("session.autoLogin");
    if (result.loggedIn) toast("저장된 계정정보로 자동로그인했습니다.");
    await refreshSessionStatus();
  }
  if (!state.sessionConnected) {
    const restored = account.exists && await restoreSavedLoginFields(true);
    if (!restored) requestAnimationFrame(() => $("employeeId").focus());
  }
}

async function updateAccountPreferences(event) {
  if (event.target === $("autoLogin") && $("autoLogin").checked) $("saveCredentials").checked = true;
  if (event.target === $("saveCredentials") && !$("saveCredentials").checked) $("autoLogin").checked = false;
  try {
    const result = await call("account.update", {
      saveEnabled: $("saveCredentials").checked,
      autoLogin: $("autoLogin").checked
    });
    if (!$("saveCredentials").checked) {
      $("password1").value = "";
      $("password2").value = "";
      toast("저장된 계정정보를 삭제했습니다.");
    } else if (result.exists) {
      if (!state.sessionConnected) await restoreSavedLoginFields(true);
      toast($("autoLogin").checked ? "자동로그인을 사용합니다." : "자동로그인을 해제했습니다.");
    } else {
      if (!state.sessionConnected) $("password1").focus();
      toast("다음 로그인 때 입력한 계정정보를 안전하게 저장합니다.");
    }
  } catch (error) {
    showError(error);
  }
}

function selectTab(name) {
  if ((state.handyKind === "wait" || state.handyKind === "complete") && state.handyKind !== name) captureHandyFilters(state.handyKind);
  document.querySelectorAll(".tab").forEach((tab) => tab.classList.toggle("active", tab.dataset.tab === name));
  $("xplatformPanel").classList.toggle("active", name === "xplatform");
  const handyTab = name === "wait" || name === "complete";
  $("handyPanel").classList.toggle("active", handyTab);
  $("automaticCirculationButton").hidden = name !== "wait";
  $("documentsPanel").classList.toggle("active", name === "documents");
  $("mailPanel").classList.toggle("active", name === "mail");
  if (handyTab && state.handyKind !== name) {
    restoreHandyFilters(name);
    state.handyKind = name;
    searchHandy(name).catch(showError);
  }
  if (name === "xplatform") searchTrackAccess().catch(showError);
  if (name === "documents" && state.documentPage === 0 && !state.documentLoading) searchDocuments().catch(showError);
  if (name === "mail" && state.mailPage < 0 && !state.mailLoading) searchMail().catch(showError);
}

async function toggleLogin() {
  if (state.sessionConnected) {
    manualLogout = true;
    await busy(["loginButton"], async () => {
      await call("session.logout");
      if (sessionRefreshPromise) await sessionRefreshPromise.catch(() => {});
      state.handyMeta = null;
      state.handyKind = "";
      state.handyRows = [];
      state.filteredHandyRows = [];
      resetDocumentDepartmentSelection();
      resetDocumentList();
      state.mailMeta = null;
      resetMailList();
      const account = await call("account.settings");
      $("employeeId").value = account.employeeId || "";
      $("password1").value = "";
      $("password2").value = "";
      if (account.exists) await restoreSavedLoginFields(true);
      renderHandyRows();
      renderDocumentRows();
      toast("로그아웃했습니다.");
      await refreshSessionStatus();
    });
    return;
  }
  await login();
}

async function login() {
  manualLogout = false;
  await busy(["loginButton"], async () => {
    const credentials = {
      employeeId: $("employeeId").value.trim(), password1: $("password1").value, password2: $("password2").value
    };
    const result = await call("session.login", { credentials,
      rememberCredentials: $("saveCredentials").checked, autoLogin: $("autoLogin").checked });
    $("password1").value = "";
    $("password2").value = "";
    $("employeeId").value = result.employeeId;
    if (result.loginOutcome === "passwordChangeRequired") {
      toast("새 비밀번호 변경 요청: 포털에서 1차 비밀번호를 변경한 후 다시 로그인하세요.");
      return;
    }
    toast("로그인했습니다.");
    await refreshSessionStatus();
  });
}

async function refreshSessionStatus(reason = "ui.refresh") {
  if (sessionRefreshPromise) return sessionRefreshPromise;
  sessionRefreshPromise = refreshSessionStatusOnce(reason);
  try {
    return await sessionRefreshPromise;
  } finally {
    sessionRefreshPromise = null;
  }
}

async function refreshSessionStatusOnce(reason) {
  let status = await call("session.status", { diagnosticReason: reason, diagnosticVersion: 1 });
  let recoveryError = "";
  if (!status.portal && state.sessionConnected && webViewBridge && !manualLogout) {
    try {
      const result = await call("session.recover", {
        diagnosticReason: reason, expectedEmployeeId: $("employeeId").value.trim(),
        prepareHandy: Boolean(state.handyMeta), prepareDocuments: Boolean(state.documentMeta)
      });
      if (manualLogout) return;
      if (result.recovered) {
        status = result.status;
        if (result.handyMeta) state.handyMeta = result.handyMeta;
        if (result.documentMeta) state.documentMeta = result.documentMeta;
      }
    } catch (error) {
      recoveryError = error.message || "세션을 복원하지 못했습니다. 다시 로그인하세요.";
    }
  }
  const connected = status.portal;
  const changed = connected !== state.sessionConnected;
  state.sessionConnected = connected;
  if (connected && status.employeeId) $("employeeId").value = status.employeeId;
  $("employeeId").disabled = connected;
  document.querySelectorAll(".password-field").forEach((field) => { field.hidden = connected; });
  $("loginButton").textContent = connected ? "로그아웃" : "로그인";
  $("loginButton").classList.toggle("danger", connected);
  if (changed && connected) {
    const activeTab = document.querySelector(".tab.active")?.dataset.tab;
    if ((activeTab === "wait" || activeTab === "complete") && state.handyKind !== activeTab) selectTab(activeTab);
    scheduleMailBadgeRefresh(1500);
  }
  if (changed && !connected) {
    state.handyMeta = null;
    state.handyKind = "";
    state.handyRows = [];
    state.filteredHandyRows = [];
    resetDocumentDepartmentSelection();
    resetDocumentList();
    state.mailMeta = null;
    resetMailList();
    renderHandyRows();
    renderDocumentRows();
    try {
      const account = await call("account.settings");
      if (account.exists) await restoreSavedLoginFields(true);
    } catch (error) {
      showError(error);
    }
    if (!manualLogout) toast(recoveryError || "통합포털 세션이 만료되었거나 로그아웃되었습니다. 다시 로그인하세요.", true);
  }
}

async function restoreSavedLoginFields(focusSecondPassword = false) {
  const saved = await call("account.prefill");
  if (!saved.exists) return false;
  $("employeeId").value = saved.employeeId || $("employeeId").value;
  $("password1").value = saved.password1 || "";
  $("password2").value = "";
  if (focusSecondPassword && !state.sessionConnected) {
    requestAnimationFrame(() => $("password2").focus());
  }
  return true;
}

async function searchDriver() {
  const name = $("driverName").value.trim();
  if (!name) return showError(new Error("운전자 이름을 입력하세요."));
  await busy(["driverSearchButton"], async () => {
    setStatus("driverStatus", "Edge 세션으로 운전자 정보를 조회 중…");
    const result = await call("xplatform.driverQuery", {
      startDate: readMaskedDate("startDate"), endDate: readMaskedDate("endDate"),
      driverName: name, partial: $("partialMatch").checked
    });
    state.driverRows = result.items;
    renderDriverRows();
    setStatus("driverStatus", `전체 ${result.total}건 · 운전자 일치 ${result.items.length}건`);
    await refreshSessionStatus();
  });
}

async function searchTrackAccess() {
  await busy(["driverSearchButton"], async () => {
    setStatus("driverStatus", "통합포털 XPlatform 초기 데이터와 선로출입 정보를 수신 중…");
    const { xml, departmentName, departmentPath } = await call("xplatform.trackAccess", {
      startDate: readMaskedDate("startDate"), endDate: readMaskedDate("endDate")
    });
    const result = parseTrackAccessXml(xml);
    state.driverRows = result.items;
    renderDriverRows();
    const department = departmentPath || departmentName || "로그인 부서";
    setStatus("driverStatus", `${department} · ${result.items.length}건`);
    await refreshSessionStatus();
  });
}

function parseTrackAccessXml(xml) {
  const documentNode = new DOMParser().parseFromString(xml.replace(/^\uFEFF/, ""), "application/xml");
  if (documentNode.querySelector("parsererror")) throw new Error("XPlatform XML 응답을 해석하지 못했습니다.");
  const datasets = [...documentNode.getElementsByTagNameNS("*", "Dataset")];
  const dataset = datasets.find((node) => node.getAttribute("id") === "ds_out");
  const rows = dataset ? [...dataset.getElementsByTagNameNS("*", "Row")] : [];
  const items = [];
  for (const row of rows) {
    const values = Object.fromEntries([...row.getElementsByTagNameNS("*", "Col")].map((col) => [col.getAttribute("id"), col.textContent || ""]));
    items.push(trackAccessItem(values));
  }
  return { total: rows.length, items };
}

function trackAccessItem(values) {
  return {
    AccessNo: values.LIAC_SEQU || "", RequestDept: values.REQU_BSNM || "", Details: values.PRMT_CTNT || "",
    WorkType: values.WORK_NAME || values.WORK_CODE || "",
    WorkFrom: values.STST_NAME || "", WorkTo: values.FNST_NAME || "",
    MotorFrom: values.EQUI_STNM || "", MotorTo: values.EQUI_FNNM || "", Status: values.STUS_NAME || "",
    ApprovalNo: values.APPR_NUMB || "", Dept: values.CNAP_BSNM || "", Approver: values.CNAP_NAME || ""
  };
}

function renderDriverRows() {
  const body = $("driverRows");
  body.replaceChildren();
  if (!state.driverRows.length) return body.append(emptyRow(13));
  state.driverRows.forEach((item, index) => {
    const row = document.createElement("tr");
    row.dataset.index = index;
    row.append(checkCell(), ...trackAccessValues(item).map(textCell));
    body.append(row);
  });
}

async function copyDriverRows() {
  const selected = selectedIndexes("driverRows").map((index) => state.driverRows[index]);
  if (!selected.length) return showError(new Error("복사할 행을 선택하세요."));
  await navigator.clipboard.writeText(selected.map((item) => trackAccessValues(item).join("\t")).join("\r\n"));
  toast(`${selected.length}개 행을 복사했습니다.`);
}

function trackAccessValues(item) {
  return [item.AccessNo, item.RequestDept, item.Details, item.WorkType, item.WorkFrom, item.WorkTo, item.MotorFrom, item.MotorTo,
    item.Status, item.ApprovalNo, item.Dept, item.Approver];
}

async function searchHandy(kind) {
  const label = kind === "wait" ? "공람대기" : "공람완료";
  const generation = ++state.handySearchGeneration;
  await busy([], async () => {
    setStatus("handyStatus", `${label} 세션 준비 중…`);
    const meta = await call("handy.prepare");
    if (generation !== state.handySearchGeneration || state.handyKind !== kind) return;
    state.handyMeta = meta;
    state.handyKind = kind;
    state.handyRows = [];
    rebuildChoiceFilters(false);
    applyHandyFilters();
    let page = 1;
    let totalPages = 1;
    let paginationFields = null;
    do {
      setStatus("handyStatus", `${label} ${page}/${totalPages} 페이지 조회 중…`);
      const result = await call("handy.page", { kind, pageNumber: page, paginationFields, meta });
      if (generation !== state.handySearchGeneration || state.handyKind !== kind) return;
      const parsed = parseHandyPage(result.html, result.folderName, kind);
      state.handyRows.push(...parsed.rows);
      totalPages = parsed.totalPages;
      paginationFields = parsed.paginationFields;
      rebuildChoiceFilters(false);
      applyHandyFilters();
      setStatus("handyStatus", `${label} ${page}/${totalPages} 페이지 · 누적 ${state.handyRows.length}건`);
      page += 1;
    } while (page <= totalPages);
    rebuildChoiceFilters(true);
    applyHandyFilters();
    setStatus("handyStatus", `${label} 전체 ${state.handyRows.length}건`);
    await refreshSessionStatus();
  });
}

async function fetchHandySnapshot(kind, meta) {
  const rows = [];
  let page = 1;
  let totalPages = 1;
  let paginationFields = null;
  do {
    const result = await call("handy.page", { kind, pageNumber: page, paginationFields, meta });
    const parsed = parseHandyPage(result.html, result.folderName, kind);
    rows.push(...parsed.rows);
    totalPages = parsed.totalPages;
    paginationFields = parsed.paginationFields;
    page += 1;
  } while (page <= totalPages);
  return rows;
}

function parseHandyPage(html, folderName, kind) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  if (/세션\s*에러/.test(doc.title)) throw new Error("핸디웨어 세션이 만료되었습니다.");
  const text = doc.body.textContent || "";
  const escapedLabel = folderName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const total = Number((text.match(new RegExp(`${escapedLabel}\\s*\\(\\s*([\\d,]+)\\s*\\)`))?.[1] || "0").replaceAll(",", ""));
  const fieldIndexes = extractFieldIndexes(html);
  // 핸디웨어가 반환하는 일부 목록 HTML은 셀/폼 태그의 중첩이 올바르지 않다.
  // DOMParser는 이를 보정하면서 원문의 9개 td를 7개로 재배치하므로 원문 tbody를 기준으로 읽는다.
  const tbodyMatches = [...html.matchAll(/<tbody\b[^>]*>([\s\S]*?)<\/tbody>/gi)];
  const listBody = tbodyMatches.find((match) => /<input\b[^>]*\bname\s*=\s*["']docinfo["']/i.test(match[1]))?.[1]
    || tbodyMatches[1]?.[1];
  if (!listBody) throw new Error("핸디웨어 문서 목록 영역을 찾지 못했습니다.");
  const rows = [];
  for (const rowMatch of listBody.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const rowHtml = rowMatch[1];
    if (!/<a\b/i.test(rowHtml)) continue;
    const cells = [...rowHtml.matchAll(/<td\b[^>]*>([\s\S]*?)<\/td>/gi)].map((match) => match[1]);
    if (cells.length < 9) continue;
    const statusImages = [...cells[0].matchAll(/<img\b[^>]*>/gi)].map((match) => match[0]);
    const statusLabels = statusImages
      .flatMap((tag) => (decodeHtmlValue(htmlAttribute(tag, "title") || htmlAttribute(tag, "alt"))).split("/"))
      .map((value) => value.trim()).filter(Boolean);
    const status = [...new Set(statusLabels)].join("/") || htmlFragmentText(cells[0]);
    const iconFiles = [...new Set(statusImages.map((tag) => {
      const source = htmlAttribute(tag, "src").replaceAll("\\", "/").split("?")[0];
      return source.match(/([^/]+\.gif)$/i)?.[1] || "";
    }).filter((file) => /^[0-9a-z_]+\.gif$/i.test(file)))];
    const viewData = extractViewData(rowHtml, rows.length, fieldIndexes);
    rows.push({
      Kind: kind, Status: status, IconFiles: iconFiles, DocumentType: htmlFragmentText(cells[1]), Title: htmlFragmentText(cells[2]),
      OriginalDrafter: htmlFragmentText(cells[3]), Drafter: htmlFragmentText(cells[4]), DraftDate: htmlFragmentText(cells[5]),
      FinalApprover: htmlFragmentText(cells[6]), Circulator: htmlFragmentText(cells[7]), CirculationDate: htmlFragmentText(cells[8]), ViewData: viewData
    });
  }
  if (total > 0 && rows.length === 0) {
    throw new Error(`핸디웨어가 ${total}건을 반환했지만 문서 행을 해석하지 못했습니다. 확장 프로그램을 다시 로드한 뒤 재시도하세요.`);
  }
  const form = doc.querySelector("form#paginationInfo, form[name='paginationInfo'], form#aform, form[name='aform']");
  const paginationFields = {};
  if (form) {
    for (const input of form.querySelectorAll("input[name]")) {
      if (["docinfo", "allCheckBox"].includes(input.name) || ["checkbox", "radio", "button", "submit", "image", "file", "reset"].includes(input.type)) continue;
      paginationFields[input.name] = input.value;
    }
  }
  paginationFields.pageUnit = "50";
  paginationFields.pageIndex ||= "1";
  paginationFields.target_page ||= "1";
  return { rows, totalPages: Math.max(1, Math.ceil(total / 50)), paginationFields };
}

async function searchDocuments() {
  const criteria = collectDocumentCriteria();
  const generation = ++state.documentGeneration;
  resetDocumentList(false);
  state.documentCriteria = criteria;
  state.documentLoading = true;
  try {
    setStatus("documentsStatus", "문서함 세션 준비 중…");
    state.documentMeta = await call("documents.prepare");
    if (generation !== state.documentGeneration) return;
    selectDocumentDepartment(state.documentMeta);
  } catch (error) {
    setStatus("documentsStatus", error.message || "문서함 세션을 준비하지 못했습니다.", true);
    throw error;
  } finally {
    state.documentLoading = false;
  }
  if (criteria.titleTokens.length >= 2) await searchDocumentsByLeastKeyword(generation);
  else await loadNextDocumentPage(generation);
}

function selectDocumentDepartment(meta) {
  const departments = Array.isArray(meta?.Departments) ? meta.Departments : [];
  if (!departments.length) throw new Error("조회할 수 있는 부서 목록이 없습니다.");
  const select = $("documentDepartmentSelect");
  const preferredId = state.documentDepartmentId || meta.SelectedDepartmentId;
  const selected = departments.find((department) => department.DeptId === preferredId) || departments[0];
  state.documentDepartmentId = selected.DeptId;
  select.replaceChildren(...departments.map((department) => {
    const option = document.createElement("option");
    option.value = department.DeptId;
    option.textContent = department.Name;
    option.selected = department.DeptId === selected.DeptId;
    return option;
  }));
  select.disabled = false;
  meta.DeptId = selected.DeptId;
  meta.DepartmentName = selected.Name;
  meta.Document = selected.Document;
}

function resetDocumentDepartmentSelection() {
  state.documentDepartmentId = "";
  const select = $("documentDepartmentSelect");
  const option = document.createElement("option");
  option.value = "";
  option.textContent = "부서 불러오는 중…";
  select.replaceChildren(option);
  select.disabled = true;
}

async function searchDocumentsByLeastKeyword(generation) {
  if (generation !== state.documentGeneration || !state.documentMeta) return;
  state.documentLoading = true;
  let selected = null;
  try {
    const probes = [];
    const tokens = state.documentCriteria.titleTokens;
    for (const [index, term] of tokens.entries()) {
      setStatus("documentsStatus", `제목 키워드 검색 건수 확인 중 ${index + 1}/${tokens.length} · '${term}'`);
      const result = await call("documents.page", {
        pageNumber: 1, paginationFields: null, meta: state.documentMeta,
        criteria: { ...state.documentCriteria, title: term }
      });
      if (generation !== state.documentGeneration) return;
      probes.push({ term, index, parsed: parseDocumentPage(result.html) });
    }
    selected = probes.reduce((best, probe) => probe.parsed.total < best.parsed.total ? probe : best);
    state.documentCriteria.title = selected.term;
    state.documentKeywordCounts = probes
      .sort((left, right) => left.index - right.index)
      .map(({ term, parsed }) => ({ term, total: parsed.total }));
    const counts = state.documentKeywordCounts.map(({ term, total }) => `${term} ${Number(total).toLocaleString("ko-KR")}건`).join(" · ");
    setStatus("documentsStatus", `키워드별 ${counts} · 최소 키워드 '${selected.term}'로 서버 검색 시작…`);
  } catch (error) {
    setStatus("documentsStatus", error.message || "제목 키워드별 검색 건수를 확인하지 못했습니다.", true);
    throw error;
  } finally {
    state.documentLoading = false;
  }
  if (generation !== state.documentGeneration || !selected) return;
  await loadNextDocumentPage(generation);
}

async function loadNextDocumentPage(generation = state.documentGeneration) {
  if (generation !== state.documentGeneration) return;
  if (state.documentLoading || state.documentPage >= state.documentTotalPages || !state.documentMeta) return;
  const pageNumber = state.documentPage + 1;
  state.documentLoading = true;
  setStatus("documentsStatus", `문서함 ${pageNumber}/${state.documentTotalPages} 페이지 조회 중…`);
  try {
    const result = await call("documents.page", {
      pageNumber, paginationFields: state.documentPaginationFields, meta: state.documentMeta,
      criteria: state.documentCriteria
    });
    if (generation !== state.documentGeneration) return;
    const parsed = parseDocumentPage(result.html);
    consumeDocumentPage(parsed, pageNumber);
    updateDocumentStatus();
  } catch (error) {
    setStatus("documentsStatus", error.message || "문서함 목록을 불러오지 못했습니다.", true);
    throw error;
  } finally {
    state.documentLoading = false;
  }
  if (generation === state.documentGeneration && shouldContinueDocumentCandidateScan()) {
    setStatus("documentsStatus", documentStatusText(true));
    setTimeout(() => loadNextDocumentPage(generation).catch(showError), 0);
  }
}

function consumeDocumentPage(parsed, pageNumber) {
  if (pageNumber > 1 && parsed.total !== state.documentTotal) {
    throw new Error(`문서함 검색 조건이 다음 페이지에서 유지되지 않았습니다. 조회를 중단합니다. (${state.documentTotal}건 → ${parsed.total}건)`);
  }
  state.documentRows.push(...parsed.rows);
  state.documentPage = pageNumber;
  if (pageNumber === 1) {
    state.documentTotal = parsed.total;
    state.documentTotalPages = parsed.totalPages;
  }
  state.documentPaginationFields = parsed.paginationFields;
  rebuildDocumentChoiceFilters(false);
  applyDocumentFilters();
}

function collectDocumentCriteria() {
  const from = readRequiredMaskedDate("documentDateFrom", "시작날짜");
  const to = readRequiredMaskedDate("documentDateTo", "종료날짜");
  if (from && to && from > to) throw new Error("종료날짜는 시작날짜보다 빠를 수 없습니다.");
  const iso = (digits) => digits ? `${digits.slice(0, 4)}-${digits.slice(4, 6)}-${digits.slice(6, 8)}` : "";
  const titleQuery = $("documentTitleFilter").value.trim();
  const titleTerms = splitSearchTerms(titleQuery);
  return {
    documentNumber: $("documentNumberFilter").value.trim(),
    title: titleTerms[0] || "",
    titleQuery,
    titleTokens: titleTerms,
    drafter: $("documentDrafterFilter").value.trim(),
    draftDepartment: $("documentDraftDepartmentFilter").value.trim(),
    receiver: $("documentReceiverFilter").value.trim(),
    registrationFrom: iso(from), registrationTo: iso(to)
  };
}

function readRequiredMaskedDate(id, label) {
  const digits = $(id).dataset.digits || "";
  if (!digits) return "";
  if (digits.length !== 8 || !isValidDateDigits(digits)) throw new Error(`${label}를 yyyy-mm-dd 형식으로 입력하세요.`);
  return digits;
}

function maybeLoadNextDocumentPage() {
  if (!document.querySelector('.tab.active[data-tab="documents"]')) return;
  const root = document.documentElement;
  if (window.scrollY + window.innerHeight < root.scrollHeight - 80) return;
  loadNextDocumentPage().catch(showError);
}

function parseDocumentPage(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  if (/세션\s*에러/.test(doc.title)) throw new Error("핸디웨어 세션이 만료되었습니다.");
  const titleText = cleanText(doc.querySelector("#title_txt_left"));
  const total = Number((titleText.match(/\(([\d,]+)\)/)?.[1] || "0").replaceAll(",", ""));
  const fieldIndexes = extractFieldIndexes(html);
  const rows = [];
  for (const row of doc.querySelectorAll("#tbList tr")) {
    const cells = [...row.children].filter((cell) => cell.tagName === "TD");
    if (cells.length < 13) continue;
    const statusImages = [...cells[0].querySelectorAll("img")];
    const status = [...new Set(statusImages.flatMap((image) => (image.title || image.alt || "").split("/")).map((value) => value.trim()).filter(Boolean))].join("/");
    const iconFiles = [...new Set(statusImages.map((image) => new URL(image.getAttribute("src") || "", "https://niw.humetro.busan.kr").pathname.split("/").pop()).filter((file) => /^[0-9a-z_]+\.gif$/i.test(file)))];
    const viewData = extractViewData(row.outerHTML, rows.length, fieldIndexes);
    rows.push({
      Status: status, IconFiles: iconFiles, RegistrationType: cleanText(cells[1]), DocumentNumber: cleanText(cells[2]),
      Title: cleanText(cells[3]), Drafter: cleanText(cells[4]), DraftDepartment: cleanText(cells[5]), Receiver: cleanText(cells[6]),
      RegistrationDate: cleanText(cells[10]), RegistrationNumber: cleanText(cells[11]), EnforcementDate: cleanText(cells[12]),
      ViewData: viewData
    });
  }
  if (total > 0 && rows.length === 0) throw new Error("문서함 목록 행을 해석하지 못했습니다.");
  const paginationFields = {};
  const form = doc.querySelector("form#paginationInfo, form[name='aform']");
  if (form) {
    for (const control of form.querySelectorAll("input[name], select[name]")) {
      if (["docinfo", "allCheckBox"].includes(control.name) || ["checkbox", "radio", "button", "submit", "image", "file", "reset"].includes(control.type)) continue;
      paginationFields[control.name] = control.value;
    }
  }
  paginationFields.pageUnit = "50";
  return { rows, total, totalPages: Math.max(1, Math.ceil(total / 50)), paginationFields };
}

function rebuildDocumentChoiceFilters(pruneUnavailable = true) {
  populateDocumentFilterMenu("status", [...new Set(state.documentRows.map((item) => item.Status).filter(Boolean))].sort(), pruneUnavailable);
  populateDocumentFilterMenu("registrationType", [...new Set(state.documentRows.map((item) => item.RegistrationType).filter(Boolean))].sort(), pruneUnavailable);
}

function populateDocumentFilterMenu(kind, values, pruneUnavailable = true) {
  const prefix = kind === "status" ? "documentStatus" : "documentRegistrationType";
  const menu = $(`${prefix}FilterMenu`);
  const previous = state.documentFilters[kind];
  const available = new Set(values);
  state.documentFilters[kind] = pruneUnavailable ? new Set([...previous].filter((value) => available.has(value))) : new Set(previous);
  menu.replaceChildren(...values.map((value) => {
    const label = document.createElement("label");
    const input = document.createElement("input");
    input.type = "checkbox";
    input.checked = state.documentFilters[kind].has(value);
    input.addEventListener("change", () => {
      if (input.checked) state.documentFilters[kind].add(value); else state.documentFilters[kind].delete(value);
      updateDocumentFilterButton(kind);
      applyDocumentFilters();
    });
    label.append(input, document.createTextNode(value));
    return label;
  }));
  updateDocumentFilterButton(kind);
}

function updateDocumentFilterButton(kind) {
  const values = [...state.documentFilters[kind]];
  const prefix = kind === "status" ? "documentStatus" : "documentRegistrationType";
  $(`${prefix}FilterButton`).textContent = values.length ? (values.length > 1 ? `${values[0]} 외 ${values.length - 1}` : values[0]) : "전체";
}

function toggleDocumentFilterMenu(kind) {
  const prefix = kind === "status" ? "documentStatus" : "documentRegistrationType";
  const menu = $(`${prefix}FilterMenu`);
  const key = `document-${kind}`;
  const nextOpen = state.openFilterMenu === key;
  closeFilterMenus();
  if (!nextOpen) {
    menu.classList.add("open");
    state.openFilterMenu = key;
  }
}

function applyDocumentFilters() {
  state.filteredDocumentRows = state.documentRows.filter((item) => {
    if (state.documentFilters.status.size && !state.documentFilters.status.has(item.Status)) return false;
    if (state.documentFilters.registrationType.size && !state.documentFilters.registrationType.has(item.RegistrationType)) return false;
    if (!matchesAllTokens(item.Title, state.documentCriteria.titleTokens || [])) return false;
    return true;
  });
  renderDocumentRows();
  if (state.documentPage > 0 && !state.documentLoading) updateDocumentStatus();
}

function shouldContinueDocumentCandidateScan() {
  const tokens = state.documentCriteria.titleTokens || [];
  return tokens.length >= 2 && state.documentPage < state.documentTotalPages;
}

function updateDocumentStatus(scanning = false) {
  setStatus("documentsStatus", documentStatusText(scanning));
}

function documentStatusText() {
  const format = (value) => Number(value || 0).toLocaleString("ko-KR");
  const tokens = state.documentCriteria.titleTokens || [];
  const hasClientFilters = tokens.length >= 2 || state.documentFilters.status.size > 0 || state.documentFilters.registrationType.size > 0;
  const resultCount = hasClientFilters ? state.filteredDocumentRows.length : state.documentTotal;
  return `검색결과 ${format(resultCount)}건`;
}

function renderDocumentRows() {
  const body = $("documentRows");
  body.replaceChildren();
  if (!state.filteredDocumentRows.length) return body.append(emptyRow(10));
  state.filteredDocumentRows.forEach((item, index) => {
    const row = document.createElement("tr");
    row.append(
      statusCell(item), textCell(item.RegistrationType), highlightedTextCell(item.DocumentNumber, $("documentNumberFilter").value),
      documentCabinetTitleCell(item, index), highlightedTextCell(item.Drafter, $("documentDrafterFilter").value),
      highlightedTextCell(item.DraftDepartment, $("documentDraftDepartmentFilter").value), highlightedTextCell(item.Receiver, $("documentReceiverFilter").value),
      textCell(item.RegistrationDate), textCell(item.EnforcementDate), document.createElement("td")
    );
    body.append(row);
  });
}

function resetDocumentList(incrementGeneration = true) {
  if (incrementGeneration) state.documentGeneration += 1;
  state.documentMeta = null;
  state.documentRows = [];
  state.filteredDocumentRows = [];
  state.documentPage = 0;
  state.documentTotal = 0;
  state.documentTotalPages = 1;
  state.documentPaginationFields = null;
  state.documentKeywordCounts = [];
  state.documentLoading = false;
}

async function searchMail() {
  const generation = ++state.mailGeneration;
  if (!state.mailViewManual) {
    state.mailViewMode = "new";
    state.mailDefaultPending = true;
  }
  resetMailList(false);
  state.mailLoading = true;
  try {
    setStatus("mailStatus", "사내메일 세션 준비 중…");
    state.mailMeta = await call("mail.prepare");
    if (generation !== state.mailGeneration) return;
  } catch (error) {
    setStatus("mailStatus", error.message || "사내메일 세션을 준비하지 못했습니다.", true);
    throw error;
  } finally {
    state.mailLoading = false;
  }
  if (state.mailQuery?.kind === "content") await runMailContentSearch(generation);
  else await loadNextMailPage(generation);
}

// 서버가 본문 검색을 지원하지 않아, 받은 편지함 전체 목록을 모은 뒤 메일 본문을
// 조금씩 받아 와 직접 찾는다. 받은 본문은 캐시해 두어 다음 검색부터는 새 메일만 읽는다.
async function runMailContentSearch(generation) {
  const query = state.mailQuery;
  const keywords = query.term.toLowerCase().split(/\s+/).filter(Boolean);
  const matches = (item) => {
    const body = state.mailBodyCache.get(item.Mid);
    if (body === undefined) return false;
    const text = `${item.Subject}\n${body}`.toLowerCase();
    return keywords.every((keyword) => text.includes(keyword));
  };
  const cancelled = () => generation !== state.mailGeneration;
  const count = (value) => Number(value || 0).toLocaleString("ko-KR");
  state.mailLoading = true;
  state.mailPage = 0;
  state.mailTotalPages = 1;
  state.mailContentFailed = 0;
  setMailProgress(0);
  try {
    const all = [];
    let totalPages = 1;
    for (let pageNumber = 0; pageNumber < totalPages; pageNumber += 1) {
      setStatus("mailStatus", `제목+내용 검색: 메일 목록 수집 중… ${pageNumber + 1}/${totalPages} 페이지`);
      const result = await call("mail.page", { pageNumber, meta: state.mailMeta });
      if (cancelled()) return;
      const parsed = parseMailPage(result.html);
      all.push(...parsed.rows);
      totalPages = parsed.totalPages;
      setMailProgress(5 * (pageNumber + 1) / totalPages);
    }
    rememberNewMails(all);
    if (state.mailDefaultPending) {
      state.mailViewMode = state.mailNewMids.size > 0 ? "new" : "all";
      state.mailDefaultPending = false;
      updateMailViewToggleButton();
    }
    const pending = all.filter((item) => item.Mid && !state.mailBodyCache.has(item.Mid));
    let processed = all.length - pending.length;
    const showProgress = () => {
      state.mailRows = all.filter(matches);
      state.mailTotal = state.mailRows.length;
      renderMailRows();
      const percent = all.length ? Math.floor(processed / all.length * 100) : 100;
      setMailProgress(5 + percent * 0.95);
      setStatus("mailStatus", `제목+내용 검색 중… ${count(processed)}/${count(all.length)}건 (${percent}%) · 일치 ${count(state.mailTotal)}건`);
    };
    showProgress();
    const batchSize = 6;
    for (let offset = 0; offset < pending.length; offset += batchSize) {
      const batch = pending.slice(offset, offset + batchSize);
      const response = await call("mail.bodies", {
        items: batch.map(({ Number, Mid }) => ({ Number, Mid })), meta: state.mailMeta
      });
      if (cancelled()) return;
      for (const entry of response.results || []) {
        if (entry.error) state.mailContentFailed += 1;
        else state.mailBodyCache.set(entry.mid, String(entry.text || "").toLowerCase());
      }
      processed += batch.length;
      showProgress();
    }
    state.mailBodyScanComplete = state.mailContentFailed === 0;
    showProgress();
    state.mailLoading = false;
    updateMailStatus();
  } catch (error) {
    if (cancelled()) return;
    setStatus("mailStatus", error.message || "제목+내용 검색을 완료하지 못했습니다.", true);
    throw error;
  } finally {
    if (!cancelled()) {
      state.mailLoading = false;
      setMailProgress(-1);
    }
  }
}

function setMailProgress(percent) {
  const progress = $("mailProgress");
  progress.hidden = percent < 0;
  if (percent < 0) return;
  const value = Math.max(0, Math.min(100, Math.round(percent)));
  progress.setAttribute("aria-valuenow", String(value));
  $("mailProgressBar").style.width = `${value}%`;
}

async function loadNextMailPage(generation = state.mailGeneration) {
  if (generation !== state.mailGeneration || state.mailLoading || !state.mailMeta) return;
  if (state.mailPage + 1 >= state.mailTotalPages && state.mailPage >= 0) return;
  const pageNumber = state.mailPage + 1;
  state.mailLoading = true;
  setStatus("mailStatus", `받은 편지함 ${pageNumber + 1}/${state.mailTotalPages} 페이지 조회 중…`);
  try {
    const result = await call("mail.page", { pageNumber, meta: state.mailMeta, query: state.mailQuery });
    if (generation !== state.mailGeneration) return;
    const parsed = parseMailPage(result.html);
    if (pageNumber > 0 && parsed.total !== state.mailTotal) {
      throw new Error(`받은 편지함의 전체 건수가 조회 중 변경되었습니다. 새로고침해 주세요. (${state.mailTotal}건 → ${parsed.total}건)`);
    }
    state.mailRows.push(...parsed.rows);
    rememberNewMails(parsed.rows);
    updateMailBadge();
    if (pageNumber === 0 && state.mailDefaultPending) {
      state.mailViewMode = state.mailNewMids.size > 0 ? "new" : "all";
      state.mailDefaultPending = false;
      updateMailViewToggleButton();
    }
    state.mailPage = pageNumber;
    state.mailTotal = parsed.total;
    state.mailTotalPages = parsed.totalPages;
    renderMailRows();
    updateMailStatus();
  } catch (error) {
    setStatus("mailStatus", error.message || "받은 편지함을 불러오지 못했습니다.", true);
    throw error;
  } finally {
    state.mailLoading = false;
  }
  if (generation === state.mailGeneration) requestAnimationFrame(maybeLoadNextMailPage);
  // 첫 페이지 밖에 있는 새 메일까지 배지에 반영한다.
  if (pageNumber === 0 && generation === state.mailGeneration) scheduleMailBadgeRefresh(300, true);
}

async function runMailSearch() {
  const term = $("mailSearchInput").value.trim();
  const kind = $("mailSearchKind").value === "content" ? "content" : "all";
  if (term && kind === "content" && !state.mailBodyScanComplete) {
    const proceed = await confirmDialog("내용 검색은 메일이 많으면 시간이 오래 걸릴 수 있습니다.", "검색");
    if (!proceed) return;
  }
  state.mailQuery = term ? { term, kind } : null;
  $("mailSearchClearButton").hidden = !state.mailQuery;
  $("mailViewToggleButton").disabled = Boolean(state.mailQuery);
  await searchMail();
}

function isNewMail(item) { return !item.Seen && state.mailNewMids.has(item.Mid); }
function mailKind(item) { return isNewMail(item) ? "new" : item.Seen ? "read" : "unread"; }
function mailKindLabel(kind) { return kind === "new" ? "새 메일" : kind === "unread" ? "안읽음" : "읽음"; }

function rememberNewMails(rows) {
  const now = Date.now();
  for (const [mid, viewedAt] of state.mailViewedMids) {
    if (now - viewedAt > 20000) state.mailViewedMids.delete(mid);
  }
  for (const item of rows) {
    // 방금 열람한 메일은 서버의 읽음 처리가 끝나기 전 응답에 안읽음으로 남아 있을 수 있다.
    if (state.mailViewedMids.has(item.Mid)) markMailRead(item);
    else if (item.Mid && item.StatusKind === "new") state.mailNewMids.add(item.Mid);
  }
}

function markMailRead(item) {
  item.StatusKind = "read";
  item.Status = "읽음";
  item.Seen = true;
}

function updateMailBadge() {
  // 배지는 받은 편지함의 안읽은 메일 수(새 메일 포함)를 보여 준다.
  const badge = $("mailTabBadge");
  const count = Math.max(0, state.mailUnreadCount);
  badge.hidden = count === 0;
  badge.textContent = count > 99 ? "99+" : String(count);
  badge.title = count ? `안읽은 메일 ${count}건` : "";
}

// 새 메일이 있다가 모두 없어지면 '새 메일만 표시'를 '모든 메일 표시'로 되돌린다.
function afterMailNewStateChanged(hadNew) {
  updateMailBadge();
  if (hadNew && state.mailNewMids.size === 0 && state.mailViewMode === "new") {
    state.mailViewMode = "all";
    state.mailViewManual = false;
    state.mailDefaultPending = false;
    updateMailViewToggleButton();
  }
  renderMailRows();
  if (state.mailPage >= 0 && !state.mailLoading) updateMailStatus();
  requestAnimationFrame(maybeLoadNextMailPage);
}

function handleMailViewed(message) {
  const number = String(message?.number || "");
  let mid = String(message?.mid || "");
  if (!mid && number) mid = state.mailRows.find((item) => item.Number === number)?.Mid || "";
  if (!mid) {
    scheduleMailBadgeRefresh(700, true);
    return;
  }
  const hadNew = state.mailNewMids.size > 0;
  state.mailViewedMids.set(mid, Date.now());
  state.mailNewMids.delete(mid);
  for (const item of state.mailRows) {
    if (item.Mid === mid) markMailRead(item);
  }
  if (state.mailUnreadCount > 0) state.mailUnreadCount -= 1;
  afterMailNewStateChanged(hadNew);
  // 서버 상태로 한 번 더 맞춘다(다른 곳에서 읽은 메일, 새로 도착한 메일 포함).
  scheduleMailBadgeRefresh(2500, true);
}

function scheduleMailBadgeRefresh(delay = 0, force = false) {
  clearTimeout(state.mailBadgeTimer);
  state.mailBadgeTimer = setTimeout(() => refreshMailBadge(force).catch(() => {}), delay);
}

async function refreshMailBadge(force = false) {
  if (!state.sessionConnected || manualLogout || state.mailBadgeBusy || state.automaticCirculationActive) return;
  state.mailBadgeBusy = true;
  const generation = state.mailGeneration;
  try {
    let unread;
    try {
      if (!state.mailMeta) state.mailMeta = await call("mail.prepare");
      unread = (await call("mail.count", { meta: state.mailMeta })).unread;
    } catch {
      // 사내메일 세션만 만료된 경우 한 번 다시 준비한다.
      const meta = await call("mail.prepare");
      if (generation !== state.mailGeneration) return;
      state.mailMeta = meta;
      unread = (await call("mail.count", { meta })).unread;
    }
    if (generation !== state.mailGeneration) return;
    const previous = state.mailUnreadCount;
    if (!force && unread === previous) return;
    const unreadRows = [];
    let complete = false;
    for (let pageNumber = 0; pageNumber < 4 && !complete; pageNumber += 1) {
      const result = await call("mail.page", { pageNumber, meta: state.mailMeta, query: { filter: "unread" } });
      if (generation !== state.mailGeneration) return;
      const parsed = parseMailPage(result.html);
      unreadRows.push(...parsed.rows);
      complete = pageNumber + 1 >= parsed.totalPages;
    }
    state.mailUnreadCount = unread;
    applyMailUnreadSnapshot(unreadRows, complete);
    const listIdle = state.mailPage === 0 && !state.mailLoading && !state.mailQuery && state.openingMailIndex < 0;
    if (previous >= 0 && unread > previous && listIdle && window.scrollY < 200) {
      // 새 메일이 도착했고 사용자가 목록 맨 위를 보고 있으면 목록도 새로 불러온다.
      await searchMail();
    }
  } finally {
    state.mailBadgeBusy = false;
  }
}

function applyMailUnreadSnapshot(unreadRows, complete) {
  const hadNew = state.mailNewMids.size > 0;
  rememberNewMails(unreadRows);
  const unreadByMid = new Map(unreadRows.filter((item) => !item.Seen).map((item) => [item.Mid, item]));
  if (complete) {
    for (const mid of [...state.mailNewMids]) {
      if (!unreadByMid.has(mid)) state.mailNewMids.delete(mid);
    }
  }
  for (const item of state.mailRows) {
    const current = unreadByMid.get(item.Mid);
    if (current) {
      item.StatusKind = current.StatusKind;
      item.Status = current.Status;
      item.Seen = false;
    } else if (complete && !item.Seen) {
      markMailRead(item);
    }
  }
  afterMailNewStateChanged(hadNew);
}

function maybeLoadNextMailPage() {
  if (!document.querySelector('.tab.active[data-tab="mail"]')) return;
  const sentinel = $("mailScrollSentinel");
  if (!sentinel || sentinel.getBoundingClientRect().top > window.innerHeight + 120) return;
  loadNextMailPage().catch(showError);
}

function parseMailPage(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  if (/세션\s*에러/.test(doc.title)) throw new Error("사내메일 세션이 만료되었습니다.");
  const total = Number((doc.querySelector("#msgTotalCount")?.value || "0").replaceAll(",", ""));
  const lastPage = Number(doc.querySelector("#lastpage")?.value || "0");
  const rows = [];
  for (const row of doc.querySelectorAll('tr[id^="mail_list-"]')) {
    const selector = row.querySelector('input[name="numbers"]');
    const titleLink = row.querySelector("td.subj a.tit");
    if (!selector || !titleLink) continue;
    const statusSource = row.querySelector('img[id^="wma-icon-"]')?.getAttribute("src") || "";
    const statusFile = statusSource.replaceAll("\\", "/").split("/").pop() || "";
    const senderCell = row.querySelector("td.writer");
    const senderDetail = senderCell?.getAttribute("title") || "";
    const statusCode = statusFile.match(/^R(\d)/i)?.[1] || "2";
    const statusKind = statusCode === "0" ? "new" : statusCode === "1" ? "unread" : "read";
    rows.push({
      Number: selector.value || "",
      Mid: selector.dataset.mid || row.querySelector('input[id^="mid-"]')?.value || "",
      Path: selector.dataset.path || "INBOX",
      Status: statusKind === "new" ? "새 메일" : statusKind === "unread" ? "안읽음" : "읽음",
      StatusKind: statusKind,
      Seen: statusKind === "read",
      HasAttachment: /A(?=\.gif$)/i.test(statusFile),
      Secure: /S/i.test(statusFile),
      Sender: cleanText(senderCell),
      SenderDetail: senderDetail,
      Subject: titleLink.getAttribute("title") || cleanText(titleLink),
      Date: cleanText(row.querySelector("td.date")),
      Size: cleanText(row.querySelector("td.hit"))
    });
  }
  if (total > 0 && rows.length === 0) throw new Error("받은 편지함 목록 행을 해석하지 못했습니다.");
  return { rows, total, totalPages: Math.max(1, lastPage + 1) };
}

function renderMailRows() {
  const body = $("mailRows");
  body.replaceChildren();
  const entries = visibleMailEntries();
  if (!entries.length) return body.append(emptyRow(6));
  entries.forEach(({ item, index }) => {
    const row = document.createElement("tr");
    if (!item.Seen) row.classList.add("mail-unread");
    const kind = mailKind(item);
    const sender = textCell(item.Sender);
    if (item.SenderDetail) sender.title = item.SenderDetail;
    const titleCell = document.createElement("td");
    const title = document.createElement("button");
    title.type = "button";
    title.className = "mail-title";
    title.textContent = item.Subject;
    title.disabled = state.openingMailIndex === index;
    title.addEventListener("click", () => openMail(index).catch(showError));
    titleCell.append(title);
    row.append(
      mailIconCell(`icons/mail-${kind}.png`, mailKindLabel(kind)),
      item.HasAttachment ? mailIconCell("icons/mail-attachment.png", item.Secure ? "보안 첨부" : "첨부", true) : textCell(""),
      sender, titleCell, textCell(item.Date), textCell(item.Size)
    );
    body.append(row);
  });
}

function mailIconCell(source, label, attachment = false) {
  const cell = document.createElement("td");
  const viewport = document.createElement("span");
  viewport.className = `mail-icon-viewport${attachment ? " attachment" : ""}`;
  const image = document.createElement("img");
  image.src = source;
  image.alt = label;
  image.title = label;
  viewport.append(image);
  cell.append(viewport);
  return cell;
}

function visibleMailEntries() {
  return state.mailRows
    .map((item, index) => ({ item, index }))
    .filter(({ item }) => state.mailQuery || state.mailViewMode === "all"
      || (state.mailViewMode === "new" && isNewMail(item))
      || (state.mailViewMode === "unread" && !item.Seen));
}

function cycleMailViewMode() {
  const modes = ["all", "new", "unread"];
  state.mailViewMode = modes[(modes.indexOf(state.mailViewMode) + 1) % modes.length];
  state.mailViewManual = true;
  state.mailDefaultPending = false;
  updateMailViewToggleButton();
  renderMailRows();
  updateMailStatus();
  requestAnimationFrame(maybeLoadNextMailPage);
}

function updateMailViewToggleButton() {
  const labels = { new: "새 메일만 표시", unread: "안읽은 메일만 표시", all: "모든 메일 표시" };
  $("mailViewToggleButton").textContent = labels[state.mailViewMode] || labels.all;
}

function updateMailStatus() {
  const format = (value) => Number(value || 0).toLocaleString("ko-KR");
  const visible = visibleMailEntries().length;
  if (state.mailQuery) {
    const kindLabel = state.mailQuery.kind === "content" ? "제목+내용" : "제목+작성자";
    const failed = state.mailQuery.kind === "content" && state.mailContentFailed
      ? ` · 본문을 읽지 못한 메일 ${format(state.mailContentFailed)}건 제외` : "";
    setStatus("mailStatus", `${kindLabel} 검색 "${state.mailQuery.term}" · ${format(state.mailTotal)}건${failed}`);
    return;
  }
  if (state.mailViewMode === "all") {
    setStatus("mailStatus", `받은 편지함 ${format(state.mailTotal)}건`);
    return;
  }
  const modeLabel = state.mailViewMode === "new" ? "새 메일" : "안읽은 메일";
  setStatus("mailStatus", `받은 편지함 ${format(state.mailTotal)}건 · ${modeLabel} ${format(visible)}건 표시`);
}

async function openMail(index) {
  if (state.openingMailIndex >= 0) return;
  const item = state.mailRows[index];
  if (!item) throw new Error("열 메일을 찾지 못했습니다.");
  state.openingMailIndex = index;
  renderMailRows();
  try {
    await call("mail.open", { item, meta: state.mailMeta });
  } finally {
    state.openingMailIndex = -1;
    renderMailRows();
  }
}

function resetMailList(incrementGeneration = true) {
  if (incrementGeneration) {
    state.mailGeneration += 1;
    state.mailViewMode = "new";
    state.mailViewManual = false;
    state.mailDefaultPending = true;
    // 로그아웃·세션 만료: 검색 조건과 새 메일 배지도 함께 비운다.
    state.mailQuery = null;
    $("mailSearchInput").value = "";
    $("mailSearchClearButton").hidden = true;
    $("mailViewToggleButton").disabled = false;
    clearTimeout(state.mailBadgeTimer);
    state.mailNewMids.clear();
    state.mailViewedMids.clear();
    state.mailBodyCache.clear();
    state.mailBodyScanComplete = false;
    state.mailContentFailed = 0;
    state.mailUnreadCount = -1;
    updateMailBadge();
  }
  setMailProgress(-1);
  state.mailMeta = null;
  state.mailRows = [];
  state.mailPage = -1;
  state.mailTotal = 0;
  state.mailTotalPages = 1;
  state.mailLoading = false;
  state.openingMailIndex = -1;
  updateMailViewToggleButton();
  renderMailRows();
}

function extractFieldIndexes(html) {
  const indexes = { APPRID: 1, APPRSTATUS: 2, DRAFTERID: 3, APPRTYPE: 4, WORDTYPE: 5, MENUMASK: 6, SECFLAG: 7, DOCNUM: 8, DOCATTR: 9, EXTERNALDOCF: 10, POSTSTATUS: 11, DRAFTSRC: 12, ORGAPPRID: 13, DOCREGSTATUS: 14 };
  for (const name of ["APPRID", "APPRSTATUS", "DRAFTERID", "APPRTYPE", "WORDTYPE", "MENUMASK", "SECFLAG", "DOCNUM", "DOCATTR", "EXTERNALDOCF", "POSTSTATUS", "DRAFTSRC", "ORGAPPRID", "DOCREGSTATUS", "SIGNERTYPE", "LINETYPE", "PARTICIPANTID", "ADDOFFUSERID", "COMMENTMASK", "BROADDEPTID", "SENDID", "APPRDEPTID", "VIEWRESTRICTION", "DISUSEDOCFLAG"]) {
    const match = html.match(new RegExp(`\\bvar\\s+${name}\\s*=\\s*(\\d+)\\s*;`, "im"));
    if (match) indexes[name] = Number(match[1]);
  }
  return indexes;
}

function extractViewData(rowHtml, documentIndex, fieldIndexes) {
  const inputTags = [...rowHtml.matchAll(/<input\b[^>]*>/gi)].map((match) => match[0]);
  const docInput = inputTags.find((tag) => htmlAttribute(tag, "name").toLowerCase() === "docinfo")
    || inputTags.find((tag) => {
      const value = decodeHtmlValue(htmlAttribute(tag, "value"));
      return value.includes(",") && value.split(",").length >= 5;
    });
  if (!docInput) return {};
  const fields = decodeHtmlValue(htmlAttribute(docInput, "value")).split(",");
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

function htmlAttribute(tag, name) {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return tag.match(new RegExp(`\\b${escaped}\\s*=\\s*"([^"]*)"`, "is"))?.[1]
    ?? tag.match(new RegExp(`\\b${escaped}\\s*=\\s*'([^']*)'`, "is"))?.[1] ?? "";
}

function decodeHtmlValue(value) {
  const parsed = new DOMParser().parseFromString(`<body>${String(value || "")}</body>`, "text/html");
  return parsed.body.textContent || "";
}

function htmlFragmentText(html) {
  const parsed = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  return (parsed.body.textContent || "").replace(/\s+/g, " ").trim();
}

function rebuildChoiceFilters(pruneUnavailable = true) {
  populateFilterMenu("status", [...new Set(state.handyRows.map((item) => item.Status).filter(Boolean))].sort(), pruneUnavailable);
  populateFilterMenu("type", [...new Set(state.handyRows.map((item) => item.DocumentType).filter(Boolean))].sort(), pruneUnavailable);
}

function createHandyFilterState(kind = "wait") {
  const current = new Date();
  return {
    status: [], type: [], title: "", originalDrafter: "", approver: "", circulator: "",
    draftFrom: formatDate(kind === "complete"
      ? new Date(current.getFullYear(), current.getMonth(), current.getDate() - 16)
      : new Date(current.getFullYear(), 0, 1)),
    draftTo: formatDate(current)
  };
}

function captureHandyFilters(kind) {
  if (!state.filterStates[kind]) return;
  state.filterStates[kind] = {
    status: [...state.filters.status],
    type: [...state.filters.type],
    title: $("titleFilter").value,
    originalDrafter: $("originalDrafterFilter").value,
    approver: $("approverFilter").value,
    circulator: $("circulatorFilter").value,
    draftFrom: $("draftFrom").dataset.digits || "",
    draftTo: $("draftTo").dataset.digits || ""
  };
}

function restoreHandyFilters(kind) {
  const saved = state.filterStates[kind] || createHandyFilterState(kind);
  state.filters = { status: new Set(saved.status), type: new Set(saved.type) };
  $("titleFilter").value = saved.title;
  $("originalDrafterFilter").value = saved.originalDrafter;
  $("approverFilter").value = saved.approver;
  $("circulatorFilter").value = saved.circulator;
  setMaskedDateValue("draftFrom", saved.draftFrom);
  setMaskedDateValue("draftTo", saved.draftTo);
}

function populateFilterMenu(kind, values, pruneUnavailable = true) {
  const menu = $(`${kind}FilterMenu`);
  const previous = state.filters[kind];
  const available = new Set(values);
  state.filters[kind] = pruneUnavailable ? new Set([...previous].filter((value) => available.has(value))) : new Set(previous);
  menu.replaceChildren(...values.map((value) => {
    const label = document.createElement("label");
    const input = document.createElement("input");
    input.type = "checkbox";
    input.checked = state.filters[kind].has(value);
    input.addEventListener("change", () => {
      if (input.checked) state.filters[kind].add(value); else state.filters[kind].delete(value);
      updateFilterButton(kind);
      applyHandyFilters();
    });
    label.append(input, document.createTextNode(value));
    return label;
  }));
  updateFilterButton(kind);
}

function applyHandyFilters() {
  const statuses = state.filters.status;
  const types = state.filters.type;
  const contains = (actual, id) => matchesAllTokens(actual, $(id).value);
  state.filteredHandyRows = state.handyRows.filter((item) => {
    if (statuses.size && !statuses.has(item.Status)) return false;
    if (types.size && !types.has(item.DocumentType)) return false;
    if (!contains(item.Title, "titleFilter") || !contains(item.OriginalDrafter, "originalDrafterFilter") || !contains(item.FinalApprover, "approverFilter") || !contains(item.Circulator, "circulatorFilter")) return false;
    return inDateRange(item.DraftDate, readMaskedDate("draftFrom"), readMaskedDate("draftTo"));
  });
  renderHandyRows();
  captureHandyFilters(state.handyKind);
  if (state.handyKind) setStatus("handyStatus", `${state.handyKind === "wait" ? "공람대기" : "공람완료"} 전체 ${state.handyRows.length}건 · 표시 ${state.filteredHandyRows.length}건`);
}

function filterTokens(query) {
  const values = Array.isArray(query) ? query : splitSearchTerms(query);
  return [...new Set(values.filter(Boolean).map((value) => String(value).toLocaleLowerCase("ko")))];
}

function splitSearchTerms(query) {
  return [...new Set(String(query || "").trim().split(/[\s%]+/).map((value) => value.trim()).filter(Boolean))];
}

function matchesAllTokens(actual, query) {
  const tokens = filterTokens(query);
  if (!tokens.length) return true;
  const text = String(actual || "").toLocaleLowerCase("ko");
  return tokens.every((token) => text.includes(token));
}

function toggleFilterMenu(kind) {
  const menu = $(`${kind}FilterMenu`);
  const nextOpen = state.openFilterMenu === kind ? "" : kind;
  closeFilterMenus();
  if (nextOpen) {
    menu.classList.add("open");
    state.openFilterMenu = kind;
  }
}

function closeFilterMenus() {
  document.querySelectorAll(".check-menu.open").forEach((menu) => menu.classList.remove("open"));
  state.openFilterMenu = "";
}

function updateFilterButton(kind) {
  const values = [...state.filters[kind]];
  const button = $(`${kind}FilterButton`);
  button.textContent = values.length ? (values.length > 1 ? `${values[0]} 외 ${values.length - 1}` : values[0]) : "전체";
}

function renderHandyRows() {
  const body = $("handyRows");
  const selectedIds = new Set([...body.querySelectorAll("tr")].filter((row) => row.querySelector("input[type=checkbox]")?.checked).map((row) => row.dataset.apprId).filter(Boolean));
  body.replaceChildren();
  $("selectAllHandy").checked = false;
  $("selectAllHandy").indeterminate = false;
  if (!state.filteredHandyRows.length) return body.append(emptyRow(10));
  state.filteredHandyRows.forEach((item, index) => {
    const row = document.createElement("tr");
    row.dataset.index = index;
    row.dataset.apprId = namedField(item, "APPRID", 1);
    row.tabIndex = 0;
    row.setAttribute("aria-label", `${item.Title || "문서"} 선택`);
    const selected = selectedIds.has(row.dataset.apprId);
    row.classList.toggle("selected-row", selected);
    row.append(
      checkCell((event) => {
        row.classList.toggle("selected-row", event.target.checked);
        updateHandySelectAll();
      }, true, selected),
      statusCell(item),
      textCell(item.DocumentType),
      titleCell(item, index),
      highlightedTextCell(item.OriginalDrafter, $("originalDrafterFilter").value),
      highlightedTextCell(item.FinalApprover, $("approverFilter").value),
      highlightedTextCell(item.Circulator, $("circulatorFilter").value),
      textCell(item.DraftDate),
      textCell(item.CirculationDate),
      textCell("")
    );
    row.addEventListener("dblclick", (event) => {
      if (event.target.closest(".document-title, input")) return;
      openHandyDocument(index).catch(showError);
    });
    row.addEventListener("mouseenter", () => {
      if (!state.handyPointerMoved) return;
      state.handyPointerMoved = false;
      row.focus({ preventScroll: true });
    });
    row.addEventListener("keydown", moveHandyRowFocus);
    body.append(row);
  });
  updateHandySelectAll();
}

function updateHandySelectAll() {
  const boxes = [...$("handyRows").querySelectorAll("input[type=checkbox]")];
  const checked = boxes.filter((input) => input.checked).length;
  $("selectAllHandy").checked = boxes.length > 0 && checked === boxes.length;
  $("selectAllHandy").indeterminate = checked > 0 && checked < boxes.length;
}

function statusCell(item) {
  const cell = document.createElement("td");
  cell.className = "status-cell";
  const wrapper = document.createElement("span");
  wrapper.className = "status-value";
  wrapper.title = item.Status || "상태";
  for (const file of item.IconFiles || []) {
    const image = document.createElement("img");
    image.src = `https://niw.humetro.busan.kr/img/bms/status/${encodeURIComponent(file)}`;
    image.alt = "";
    image.title = item.Status || "상태";
    wrapper.append(image);
  }
  if (!wrapper.childElementCount) {
    const fallback = document.createElement("span");
    fallback.className = "status-fallback";
    fallback.setAttribute("aria-label", item.Status || "상태");
    wrapper.append(fallback);
  }
  cell.append(wrapper);
  return cell;
}

function titleCell(item, index) {
  const cell = document.createElement("td");
  const button = document.createElement("button");
  button.type = "button";
  button.className = "document-title";
  appendHighlightedText(button, item.Title, $("titleFilter").value);
  button.addEventListener("click", (event) => {
    event.stopPropagation();
    openHandyDocument(index).catch(showError);
  });
  cell.append(button);
  return cell;
}

function documentCabinetTitleCell(item, index) {
  const cell = document.createElement("td");
  const button = document.createElement("button");
  button.type = "button";
  button.className = "document-title";
  appendHighlightedText(button, item.Title, $("documentTitleFilter").value);
  button.addEventListener("click", (event) => {
    event.stopPropagation();
    openCabinetDocument(index).catch(showError);
  });
  cell.append(button);
  return cell;
}

async function openCabinetDocument(index) {
  if (state.openingCabinetDocumentIndex === index) return;
  const item = state.filteredDocumentRows[index];
  if (!item?.ViewData?.DocumentIndexId) throw new Error("선택한 문서의 열람정보가 없습니다.");
  state.openingCabinetDocumentIndex = index;
  try {
    await call("documents.open", { item, meta: state.documentMeta });
  } finally {
    state.openingCabinetDocumentIndex = -1;
  }
}

function highlightedTextCell(value, keyword) {
  const cell = document.createElement("td");
  appendHighlightedText(cell, value, keyword);
  return cell;
}

function appendHighlightedText(parent, value, keyword) {
  const text = String(value || "");
  const tokens = filterTokens(keyword);
  if (!tokens.length) {
    parent.append(document.createTextNode(text));
    return;
  }
  const lowered = text.toLocaleLowerCase("ko");
  let offset = 0;
  while (offset < text.length) {
    const matches = tokens.map((token) => ({ token, index: lowered.indexOf(token, offset) })).filter((match) => match.index >= 0);
    if (!matches.length) break;
    matches.sort((a, b) => a.index - b.index || b.token.length - a.token.length);
    const match = matches[0];
    if (match.index > offset) parent.append(document.createTextNode(text.slice(offset, match.index)));
    const strong = document.createElement("strong");
    strong.textContent = text.slice(match.index, match.index + match.token.length);
    parent.append(strong);
    offset = match.index + match.token.length;
  }
  if (offset < text.length) parent.append(document.createTextNode(text.slice(offset)));
}

async function openHandyDocument(index) {
  if (state.openingDocumentIndex === index) return;
  const item = state.filteredHandyRows[index];
  if (!item?.ViewData?.DocumentIndexId) return showError(new Error("선택한 문서의 열람정보가 없습니다."));
  const selected = selectedIndexes("handyRows").map((rowIndex) => state.filteredHandyRows[rowIndex]);
  const clickedSelected = selected.includes(item);
  const candidates = clickedSelected ? selected : [item];
  const wordType = namedField(item, "WORDTYPE", 5);
  const additionalId = namedField(item, "ADDOFFUSERID");
  const compatible = candidates.filter((candidate) => namedField(candidate, "WORDTYPE", 5) === wordType && namedField(candidate, "ADDOFFUSERID") === additionalId);
  const documentKind = item.Kind || state.handyKind;
  const pendingCountBeforeOpen = documentKind === "wait" ? state.handyRows.length : null;
  state.openingDocumentIndex = index;
  try {
    const openResult = await call("handy.open", { kind: documentKind, item, selectedItems: compatible, meta: state.handyMeta });
    if (documentKind === "wait") {
      for (const candidate of compatible) {
        const apprId = namedField(candidate, "APPRID", 1);
        if (apprId) state.pendingReadTargets.add(apprId);
      }
      if (!openResult.notificationConnected) {
        monitorPendingReads(state.handyMeta, pendingCountBeforeOpen).catch((error) => console.error("공람 열람상태 확인 실패", error));
      }
    }
  } finally {
    state.openingDocumentIndex = -1;
  }
}

async function automaticCirculation() {
  if (state.handyKind !== "wait") throw new Error("자동공람은 공람대기 탭에서만 실행할 수 있습니다.");
  const selected = selectedIndexes("handyRows").map((index) => state.filteredHandyRows[index]).filter(Boolean);
  if (!selected.length) throw new Error("자동공람할 문서를 선택하세요.");
  if (!state.handyMeta?.K) throw new Error("공람 세션 정보가 없습니다. 공람대기 목록을 다시 조회하세요.");
  if (selected.some((item) => !item.ViewData?.DocumentIndexId)) throw new Error("선택한 문서 중 열람정보가 없는 문서가 있습니다.");

  clearTimeout(state.handyRefreshTimer);
  state.handyRefreshTimer = 0;
  state.automaticCirculationActive = true;
  state.automaticCirculationRefreshPending = false;
  setStatus("handyStatus", `선택한 ${selected.length}건을 자동공람 중… HANDY 창을 조작하지 마세요.`);
  let operationError = null;
  try {
    const result = await call("handy.autoOpen", {
      kind: "wait", item: selected[0], selectedItems: selected, meta: state.handyMeta,
      titles: selected.map((item) => item.Title)
    });
    toast(`${result.readCount || selected.length}건 자동공람을 완료했습니다.`);
  } catch (error) {
    operationError = error;
    setStatus("handyStatus", `자동공람 중단: ${error.message || String(error)}`, true);
    throw error;
  } finally {
    clearTimeout(state.handyRefreshTimer);
    state.handyRefreshTimer = 0;
    state.automaticCirculationRefreshPending = false;
    try {
      await searchHandy("wait");
      if (operationError) setStatus("handyStatus", `자동공람 중단: ${operationError.message || String(operationError)}`, true);
    } catch (refreshError) {
      if (!operationError) throw refreshError;
      console.error("자동공람 종료 후 목록 갱신 실패", refreshError);
    } finally {
      state.automaticCirculationActive = false;
      state.automaticCirculationRefreshPending = false;
    }
  }
}

function scheduleHandyPushRefresh() {
  state.pendingReadTargets.clear();
  if (state.automaticCirculationActive) {
    state.automaticCirculationRefreshPending = true;
    return;
  }
  clearTimeout(state.handyRefreshTimer);
  state.handyRefreshTimer = setTimeout(() => {
    state.handyRefreshTimer = 0;
    if (state.automaticCirculationActive) {
      state.automaticCirculationRefreshPending = true;
      return;
    }
    if ($("handyPanel").classList.contains("active") && ["wait", "complete"].includes(state.handyKind)) {
      searchHandy(state.handyKind).catch(showError);
    }
  }, 250);
}

async function monitorPendingReads(meta, initialCount) {
  if (state.pendingReadMonitor) return;
  state.pendingReadMonitor = true;
  const deadline = Date.now() + 900000;
  let previousCount = initialCount;
  let pollCount = 0;
  try {
    while (state.pendingReadTargets.size && Date.now() < deadline) {
      await delay(pollCount < 24 ? 2500 : 10000);
      pollCount += 1;
      const { publicWait } = await call("handy.count", { meta });
      if (previousCount === null) {
        previousCount = publicWait;
        continue;
      }
      if (publicWait === previousCount) continue;
      previousCount = publicWait;
      const rows = await fetchHandySnapshot("wait", meta);
      const currentIds = new Set(rows.map((row) => namedField(row, "APPRID", 1)).filter(Boolean));
      for (const apprId of [...state.pendingReadTargets]) {
        if (!currentIds.has(apprId)) state.pendingReadTargets.delete(apprId);
      }
      if (state.handyKind === "wait") {
        state.handyRows = rows;
        rebuildChoiceFilters();
        applyHandyFilters();
      }
    }
  } finally {
    state.pendingReadMonitor = false;
    if (Date.now() >= deadline) state.pendingReadTargets.clear();
  }
}

function delay(milliseconds) {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

function namedField(item, name, fallback = 0) {
  const index = item.ViewData.FieldIndexes?.[name] || fallback;
  return index > 0 ? (item.ViewData.Fields[index - 1] || "") : "";
}

function clearFilters() {
  state.filters.status.clear();
  state.filters.type.clear();
  populateFilterMenu("status", [...new Set(state.handyRows.map((item) => item.Status).filter(Boolean))].sort());
  populateFilterMenu("type", [...new Set(state.handyRows.map((item) => item.DocumentType).filter(Boolean))].sort());
  for (const id of ["titleFilter", "originalDrafterFilter", "approverFilter", "circulatorFilter"]) $(id).value = "";
  setMaskedDateValue("draftFrom", "");
  setMaskedDateValue("draftTo", "");
  applyHandyFilters();
}

function setupDateMask(id, onChange = applyHandyFilters) {
  const input = $(id);
  const calendar = $(`${id}Calendar`);
  const calendarButton = input.parentElement.querySelector(".calendar-button");
  input.dateMaskOnChange = onChange;
  setMaskedDateValue(id, "");

  input.addEventListener("keydown", (event) => {
    if (/^\d$/.test(event.key)) {
      event.preventDefault();
      const replaceAll = input.selectionStart === 0 && input.selectionEnd === input.value.length;
      const digits = (replaceAll ? "" : (input.dataset.digits || "")) + event.key;
      setMaskedDateValue(id, digits.slice(0, 8));
      notifyDateMaskChange(id);
      return;
    }
    if (event.key === "Backspace") {
      event.preventDefault();
      const selectedAll = input.selectionStart === 0 && input.selectionEnd === input.value.length;
      setMaskedDateValue(id, selectedAll ? "" : (input.dataset.digits || "").slice(0, -1));
      notifyDateMaskChange(id);
      return;
    }
    if (event.key === "Delete") {
      event.preventDefault();
      setMaskedDateValue(id, "");
      notifyDateMaskChange(id);
      return;
    }
    if (["Tab", "Shift", "Control", "Alt", "Meta", "ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
    if ((event.ctrlKey || event.metaKey) && ["a", "c", "v"].includes(event.key.toLowerCase())) return;
    event.preventDefault();
  });

  input.addEventListener("input", () => {
    setMaskedDateValue(id, input.value.replace(/\D/g, "").slice(0, 8));
    notifyDateMaskChange(id);
  });
  input.addEventListener("paste", (event) => {
    event.preventDefault();
    setMaskedDateValue(id, event.clipboardData.getData("text").replace(/\D/g, "").slice(0, 8));
    notifyDateMaskChange(id);
  });
  input.addEventListener("focus", () => {
    input.select();
    openCalendar(id);
  });
  input.addEventListener("click", () => input.select());
  calendarButton.addEventListener("click", (event) => {
    event.stopPropagation();
    if (calendar.hidden) openCalendar(id); else calendar.hidden = true;
  });
}

function notifyDateMaskChange(id) {
  const callback = $(id).dateMaskOnChange;
  if (typeof callback === "function") callback();
}

function setMaskedDateValue(id, rawDigits) {
  const input = $(id);
  const digits = String(rawDigits || "").replace(/\D/g, "").slice(0, 8);
  const slots = [0, 1, 2, 3, 5, 6, 8, 9];
  const characters = "____-__-__".split("");
  [...digits].forEach((digit, index) => { characters[slots[index]] = digit; });
  input.dataset.digits = digits;
  input.value = characters.join("");
  const valid = digits.length < 8 || isValidDateDigits(digits);
  input.classList.toggle("invalid", !valid);
  input.setCustomValidity(valid ? "" : "유효한 날짜를 yyyy-mm-dd 형식으로 입력하세요.");
  moveDateCaretToEnd(input);
}

function openCalendar(id) {
  closeCalendars(id);
  const calendar = $(`${id}Calendar`);
  const digits = readMaskedDate(id);
  const base = digits
    ? new Date(Number(digits.slice(0, 4)), Number(digits.slice(4, 6)) - 1, Number(digits.slice(6, 8)))
    : new Date();
  calendar.dataset.year = String(base.getFullYear());
  calendar.dataset.month = String(base.getMonth());
  renderCalendar(id);
  calendar.hidden = false;
}

function closeCalendars(exceptId = "") {
  document.querySelectorAll(".calendar-popover").forEach((calendar) => {
    if (calendar.id !== `${exceptId}Calendar`) calendar.hidden = true;
  });
}

function renderCalendar(id) {
  const calendar = $(`${id}Calendar`);
  const year = Number(calendar.dataset.year);
  const month = Number(calendar.dataset.month);
  const selected = readMaskedDate(id);
  const header = document.createElement("div");
  header.className = "calendar-header";
  const previous = document.createElement("button");
  previous.type = "button";
  previous.tabIndex = -1;
  previous.textContent = "‹";
  previous.setAttribute("aria-label", "이전 달");
  const caption = document.createElement("div");
  caption.className = "calendar-caption";
  caption.textContent = `${year}년 ${month + 1}월`;
  const next = document.createElement("button");
  next.type = "button";
  next.tabIndex = -1;
  next.textContent = "›";
  next.setAttribute("aria-label", "다음 달");
  previous.addEventListener("click", (event) => { event.stopPropagation(); changeCalendarMonth(id, -1); });
  next.addEventListener("click", (event) => { event.stopPropagation(); changeCalendarMonth(id, 1); });
  header.append(previous, caption, next);

  const grid = document.createElement("div");
  grid.className = "calendar-grid";
  ["일", "월", "화", "수", "목", "금", "토"].forEach((label, dayIndex) => {
    const weekday = document.createElement("div");
    weekday.className = `calendar-weekday${dayIndex === 0 ? " sunday" : dayIndex === 6 ? " saturday" : ""}`;
    weekday.textContent = label;
    grid.append(weekday);
  });
  const firstWeekday = new Date(year, month, 1).getDay();
  for (let index = 0; index < firstWeekday; index += 1) {
    const blank = document.createElement("span");
    blank.className = "calendar-blank";
    grid.append(blank);
  }
  const days = new Date(year, month + 1, 0).getDate();
  const todayDigits = formatDate(new Date());
  for (let day = 1; day <= days; day += 1) {
    const date = new Date(year, month, day);
    const digits = formatDate(date);
    const button = document.createElement("button");
    button.type = "button";
    button.tabIndex = -1;
    button.className = `calendar-day${date.getDay() === 0 ? " sunday" : date.getDay() === 6 ? " saturday" : ""}`;
    if (digits === selected) button.classList.add("selected");
    if (digits === todayDigits) button.classList.add("today");
    button.textContent = String(day);
    button.setAttribute("aria-label", `${year}년 ${month + 1}월 ${day}일`);
    button.addEventListener("click", (event) => {
      event.stopPropagation();
      setMaskedDateValue(id, digits);
      notifyDateMaskChange(id);
      calendar.hidden = true;
    });
    grid.append(button);
  }
  calendar.replaceChildren(header, grid);
}

function changeCalendarMonth(id, amount) {
  const calendar = $(`${id}Calendar`);
  const date = new Date(Number(calendar.dataset.year), Number(calendar.dataset.month) + amount, 1);
  calendar.dataset.year = String(date.getFullYear());
  calendar.dataset.month = String(date.getMonth());
  renderCalendar(id);
}

function readMaskedDate(id) {
  const digits = $(id).dataset.digits || "";
  return digits.length === 8 && isValidDateDigits(digits) ? digits : "";
}

function isValidDateDigits(digits) {
  const year = Number(digits.slice(0, 4));
  const month = Number(digits.slice(4, 6));
  const day = Number(digits.slice(6, 8));
  const date = new Date(year, month - 1, day);
  return year >= 1900 && date.getFullYear() === year && date.getMonth() === month - 1 && date.getDate() === day;
}

function moveDateCaretToEnd(input) {
  requestAnimationFrame(() => {
    const digitCount = (input.dataset.digits || "").length;
    const positions = [0, 1, 2, 3, 5, 6, 8, 9];
    const caret = digitCount >= 8 ? 10 : positions[digitCount];
    input.setSelectionRange(caret, caret);
  });
}

function inDateRange(actual, from, to) {
  const value = String(actual || "").replace(/\D/g, "").slice(0, 8);
  const start = String(from || "").replace(/\D/g, "").slice(0, 8);
  const end = String(to || "").replace(/\D/g, "").slice(0, 8);
  return (!start || value >= start) && (!end || value <= end);
}
function selectedIndexes(bodyId) { return [...$(bodyId).querySelectorAll("tr")].filter((row) => row.querySelector("input[type=checkbox]")?.checked).map((row) => Number(row.dataset.index)); }
function checkCell(onChange, arrowNavigation = false, checked = false) { const cell = document.createElement("td"); cell.className = "select-col"; const input = document.createElement("input"); input.type = "checkbox"; input.checked = checked; if (onChange) input.addEventListener("change", onChange); if (arrowNavigation) input.addEventListener("keydown", moveHandyCheckboxFocus); cell.append(input); return cell; }
function moveHandyCheckboxFocus(event) { if (!['ArrowUp', 'ArrowDown'].includes(event.key)) return; state.handyPointerMoved = false; event.preventDefault(); const boxes = [...$("handyRows").querySelectorAll("input[type=checkbox]")]; const current = boxes.indexOf(event.currentTarget); const next = event.key === 'ArrowUp' ? current - 1 : current + 1; if (boxes[next]) boxes[next].focus(); }
function moveHandyRowFocus(event) {
  if (event.target !== event.currentTarget) return;
  state.handyPointerMoved = false;
  if (event.key === " " || event.key === "Spacebar") {
    event.preventDefault();
    const checkbox = event.currentTarget.querySelector("input[type=checkbox]");
    if (!checkbox) return;
    checkbox.click();
    return;
  }
  if (!["ArrowUp", "ArrowDown"].includes(event.key)) return;
  event.preventDefault();
  const rows = [...$("handyRows").querySelectorAll("tr")].filter((row) => row.querySelector("input[type=checkbox]"));
  const current = rows.indexOf(event.currentTarget);
  const next = event.key === "ArrowUp" ? current - 1 : current + 1;
  if (rows[next]) rows[next].focus();
}
function textCell(value) { const cell = document.createElement("td"); cell.textContent = value || ""; return cell; }
function emptyRow(span) { const row = document.createElement("tr"); const cell = document.createElement("td"); cell.colSpan = span; cell.className = "empty"; cell.textContent = "표시할 결과가 없습니다."; row.append(cell); return row; }
function cleanText(node) { return (node?.textContent || "").replace(/\s+/g, " ").trim(); }
function formatDate(date) { return `${date.getFullYear()}${String(date.getMonth() + 1).padStart(2, "0")}${String(date.getDate()).padStart(2, "0")}`; }

async function call(type, payload = {}) {
  // 업무 요청은 복구가 끝난 뒤 실행한다. 문서 열기/공람 요청은 재전송하지 않는다.
  if (webViewBridge && /^(handy|documents|xplatform|mail)\./.test(type)) {
    await refreshSessionStatus("request.before");
    if (!state.sessionConnected || manualLogout) throw new Error("포털 로그인이 필요합니다.");
    if (payload.meta && type.startsWith("handy.") && state.handyMeta) payload = { ...payload, meta: state.handyMeta };
    if (payload.meta && type.startsWith("documents.") && state.documentMeta) payload = { ...payload, meta: state.documentMeta };
    if (payload.meta && type.startsWith("mail.") && state.mailMeta) payload = { ...payload, meta: state.mailMeta };
  }
  const message = { type, ...payload };
  let response;
  if (extensionRuntime) {
    response = await extensionRuntime.sendMessage(message);
  } else if (webViewBridge) {
    const requestId = `${Date.now()}-${++webViewRequestSequence}`;
    response = await new Promise((resolve, reject) => {
      webViewPending.set(requestId, { resolve, reject });
      webViewBridge.postMessage({ kind: "bridge.request", requestId, message });
    });
  } else {
    throw new Error("Edge 확장 프로그램 또는 AHK WebView2 브리지를 찾지 못했습니다.");
  }
  if (!response?.ok) throw new Error(response?.error?.message || "확장 프로그램 서비스 워커 응답이 없습니다.");
  return response.data;
}

// 앱 화면 안에 뜨는 확인 모달. 확인 버튼이면 true, 취소·Esc면 false.
let confirmDialogResolve = null;
function settleConfirmDialog(accepted) {
  const resolve = confirmDialogResolve;
  confirmDialogResolve = null;
  if ($("confirmDialog").open) $("confirmDialog").close();
  if (resolve) resolve(accepted);
}
$("confirmDialogOk").addEventListener("click", () => settleConfirmDialog(true));
$("confirmDialogCancel").addEventListener("click", () => settleConfirmDialog(false));
$("confirmDialog").addEventListener("cancel", (event) => { event.preventDefault(); settleConfirmDialog(false); });
$("confirmDialog").addEventListener("close", () => settleConfirmDialog(false));
function confirmDialog(message, okLabel = "확인") {
  settleConfirmDialog(false);
  return new Promise((resolve) => {
    confirmDialogResolve = resolve;
    $("confirmDialogMessage").textContent = message;
    $("confirmDialogOk").textContent = okLabel;
    $("confirmDialog").showModal();
    $("confirmDialogOk").focus();
  });
}

async function busy(ids, operation) {
  ids.forEach((id) => { $(id).disabled = true; });
  try { await operation(); } catch (error) { showError(error); } finally { ids.forEach((id) => { $(id).disabled = false; }); }
}
function setStatus(id, message, error = false) { $(id).textContent = message; $(id).classList.toggle("error", error); }
function showError(error) { console.error(error); toast(error.message || String(error), true); }
let toastTimer;
function toast(message, error = false) { const element = $("toast"); element.textContent = message; element.className = `show ${error ? "error" : ""}`; clearTimeout(toastTimer); toastTimer = setTimeout(() => { element.className = ""; }, 5000); }
