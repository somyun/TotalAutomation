// 통합자동화 업무일지 입력 실행기.
// background.js가 chrome.scripting.executeScript(world: "MAIN")로 업무일지 창(WorkLogReg)의
// 최상위 프레임에 이 함수를 주입한다. 주입 시 함수 본문만 직렬화되므로 바깥 변수를 쓰지 않는다.
//
// 동작 순서
//   1. 창 확인: 기준일(I_GIJUND)·결재상태·다른 메뉴의 미저장 입력을 확인한다.
//   2. 메뉴 이동: 필요한 메뉴(iframe)를 열고 로딩이 끝날 때까지 기다린다.
//   3. 사전 점검: 모든 필수 항목·선택지·사람 검색 결과를 먼저 확인하고, 하나라도 없으면 입력하지 않는다.
//   4. 입력: 값을 넣은 뒤 사람이 입력할 때와 같이 input/change 이벤트를 일으킨다(EDIT_CHK 갱신).
//   5. 저장(자동 저장일 때만): 알려진 확인창에만 '확인'하고 EDIT_CHK가 "N"으로 돌아오는지 확인한다.
//   6. 변경 표시: 바뀐 칸에 색을 입히고, 창 구석에 변경 목록 패널을 띄운다.
export async function runWorkLogJob(job) {
  const W = window;
  const D = document;
  const out = { ok: false, state: "", message: "", missing: [], changes: [], alerts: [], confirms: [], step: "" };
  const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const norm = (value) => String(value ?? "").replace(/[\s:\-_.]/g, "");
  const until = async (fn, timeout = 8000, interval = 100) => {
    const end = Date.now() + timeout;
    while (Date.now() < end) {
      try { const value = fn(); if (value) return value; } catch { /* 로딩 중 */ }
      await sleep(interval);
    }
    try { return fn(); } catch { return null; }
  };
  const store = W.__taWorkLog || (W.__taWorkLog = { changes: [], seq: 0, sections: {} });
  const panelLimit = (size) => ({
    width: Math.round(Math.max(240, Math.min(Number(size.width) || 330, W.innerWidth - 20))),
    height: Math.round(Math.max(140, Math.min(Number(size.height) || 0, W.innerHeight - 20)))
  });
  // 패널 크기: 사용자 설정값(job.panelSize)으로 시작하고, 사용자가 조절하면 결과로 돌려줘 설정에 저장한다.
  // 매크로가 끝난 뒤 사람이 바꾼 크기도 남도록 사용자 키(사번 해시)별로 창 쪽에도 기록한다.
  const panelKey = /^[0-9a-f]{8}$/.test(String(job.panelKey || "")) ? `__taWorkLogPanel_${job.panelKey}` : "";
  if (!store.panelSize && panelKey) {
    try {
      const saved = JSON.parse(W.localStorage.getItem(panelKey) || "null");
      if (saved && Number(saved.width) > 0) store.panelSize = panelLimit(saved);
    } catch { /* 저장소를 못 쓰면 설정값을 쓴다 */ }
  }
  if (!store.panelSize && job.panelSize && Number(job.panelSize.width) > 0) store.panelSize = panelLimit(job.panelSize);
  out.panelSize = store.panelSize || null;
  const section = job.title || job.section || "업무일지";
  // AHK JSON은 false를 0으로 보낼 수 있다.
  const isOptional = (step) => step.required === false || step.required === 0;
  const tabNames = job.tabNames || {};

  // --- 프레임 ------------------------------------------------------------------
  const frameWin = (name) => {
    if (!name) return W;
    const frame = D.getElementById(name) || D.querySelector(`iframe[name="${name}"]`);
    try { return frame?.contentWindow || null; } catch { return null; }
  };
  const frameDoc = (name) => { try { return frameWin(name)?.document || null; } catch { return null; } };
  const ajaxIdle = (win) => { try { return !win.jQuery || !win.jQuery.active; } catch { return true; } };
  const frameReady = (name, page) => {
    const win = frameWin(name);
    if (!win) return false;
    const doc = win.document;
    // 최상위 창은 그림·하위 프레임까지 다 받을 때까지 기다리지 않고, 입력칸과 jQuery 준비가 끝나면 시작한다.
    if (!win.jQuery || doc.readyState === "loading") return false;
    if (name ? doc.readyState !== "complete" : win.jQuery.isReady === false) return false;
    if (page && !String(win.location.href).includes(page)) return false;
    if (!ajaxIdle(win)) return false;
    return name ? !!doc.getElementById("EDIT_CHK") : !!doc.getElementById("I_GIJUND");
  };
  const tabDivShown = (index) => {
    const div = D.getElementById(`tab_div${index}`);
    return !!div && W.getComputedStyle(div).display !== "none";
  };
  const editFlag = (name) => { try { return frameDoc(name)?.getElementById("EDIT_CHK")?.value || ""; } catch { return ""; } };

  // --- 확인창·알림창 -------------------------------------------------------------
  const hooked = [];
  const hookDialogs = (win) => {
    if (!win || hooked.some((item) => item.win === win)) return;
    const saved = { win, alert: win.alert, confirm: win.confirm };
    win.alert = (message) => { out.alerts.push(String(message ?? "")); };
    win.confirm = (message) => {
      const text = String(message ?? "");
      const accept = (job.acceptConfirms || []).some((known) => text.includes(known));
      out.confirms.push({ text, answer: accept });
      return accept;
    };
    hooked.push(saved);
  };
  // 저장 대기 중에는 사람이 확인창·알림창을 직접 본다. 알림 문구만 기록하고 그대로 띄운다.
  const watchAlerts = (win) => {
    if (!win || hooked.some((item) => item.win === win)) return;
    const saved = { win, alert: win.alert, confirm: win.confirm };
    win.alert = function (message) {
      out.alerts.push(String(message ?? ""));
      return saved.alert.call(win, message);
    };
    hooked.push(saved);
  };
  const unhookDialogs = () => {
    for (const item of hooked.splice(0)) {
      try { item.win.alert = item.alert; item.win.confirm = item.confirm; } catch { /* 프레임 이동 */ }
    }
  };

  // --- 요소 ------------------------------------------------------------------
  const tableRows = (frame, table) => {
    const element = frameDoc(frame)?.getElementById(table);
    return element ? Array.from(element.rows) : null;
  };
  // 데이터 행: 입력칸(I_*)이 있는 행. 표마다 제목 줄 유무가 달라(운전적합성 tb1은 제목 줄 없음)
  // 행 번호(index)는 제목 줄을 뺀 데이터 행 기준으로 1부터 센다.
  const rowsOf = (frame, table) => {
    const rows = tableRows(frame, table);
    return rows ? rows.filter((tr) => tr.querySelector("[name^='I_']")) : null;
  };
  const fieldIn = (row, name, nth = 0) => row?.querySelectorAll(`[name="${name}"]`)[nth] || null;
  const rowCache = {};
  const claimed = new Set();
  const rowLabel = (key) => job.rows?.[key]?.label || key;

  const markStyle = (element, kind, tip) => {
    if (!element.__taOriginal) {
      element.__taOriginal = {
        outline: element.style.outline, outlineOffset: element.style.outlineOffset,
        background: element.style.backgroundColor, boxShadow: element.style.boxShadow, title: element.title
      };
    }
    if (kind === "row") {
      element.style.boxShadow = "inset 5px 0 0 #2f7de1";
    } else {
      const color = kind === "changed" ? "#ff6a00" : kind === "action" ? "#2f7de1" : "#f2b705";
      const background = kind === "changed" ? "#ffe3cc" : kind === "action" ? "" : "#fff7cc";
      element.style.outline = `2px solid ${color}`;
      // 버튼은 바깥쪽에, 입력칸은 칸 안쪽에 테두리를 그린다.
      element.style.outlineOffset = kind === "action" ? "1px" : "-2px";
      if (background) element.style.backgroundColor = background;
    }
    element.title = tip;
    element.setAttribute("data-ta-mark", kind);
  };
  // 버튼 글자·그림에만 id가 있으면 버튼 모양을 이루는 감싼 요소에 표시한다.
  const markTarget = (element, kind) => {
    if (kind !== "action" || !element) return element;
    const parent = element.parentElement;
    if (parent && parent.children.length === 1 && /^(A|BUTTON|SPAN)$/.test(parent.tagName)) return parent;
    return element;
  };
  const record = (source, step, kind, oldValue, newValue) => {
    const element = markTarget(source, kind);
    const item = {
      id: ++store.seq, section, menu: job.menu ?? null, frame: step.frame || "", label: step.label || step.name || step.id || "",
      kind, old: String(oldValue ?? ""), value: String(newValue ?? ""), element
    };
    const tip = kind === "changed" ? `자동입력 변경 · 이전: ${item.old} → ${item.value}`
      : kind === "row" ? "자동입력으로 추가한 행" : kind === "action" ? `자동입력 실행: ${item.label}` : "자동입력";
    if (element) markStyle(element, kind, tip);
    store.changes.push(item);
    const { element: _omit, ...plain } = item;
    out.changes.push(plain);
  };
  const fire = (element) => {
    const win = element.ownerDocument.defaultView;
    element.dispatchEvent(new win.Event("input", { bubbles: true }));
    element.dispatchEvent(new win.Event("change", { bubbles: true }));
  };
  // 포털이 시간을 13:30:00으로 내려주는 칸에 13:30을 넣는 것은 같은 값으로 본다.
  const sameValue = (a, b) => {
    if (a === b) return true;
    const time = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/;
    const x = String(a).trim().match(time);
    const y = String(b).trim().match(time);
    return !!(x && y && Number(x[1]) === Number(y[1]) && x[2] === y[2] && (x[3] || "00") === (y[3] || "00"));
  };
  const setValue = (element, value, step) => {
    const before = element.value;
    const text = String(value ?? "");
    if (sameValue(before, text)) return false;
    element.value = text;
    fire(element);
    if (element.value !== text) element.value = text; // 마스크 플러그인이 지운 경우 값만 되돌린다.
    record(element, step, String(before).trim() === "" ? "new" : "changed", before, text);
    return true;
  };
  const findOption = (element, step) => Array.from(element.options).find((option) =>
    step.optionValue != null ? option.value === String(step.optionValue) : option.text.trim() === String(step.text ?? "").trim());
  const selectValue = (element, step) => {
    const option = findOption(element, step);
    if (!option) throw new Error(`${step.label}: '${step.text ?? step.optionValue}' 선택지가 없습니다`);
    if (element.value === option.value && element.selectedIndex >= 0 && element.options[element.selectedIndex] === option) return false;
    const before = element.selectedIndex >= 0 ? element.options[element.selectedIndex].text.trim() : "";
    element.value = option.value;
    fire(element);
    record(element, step, before === "" ? "new" : "changed", before, option.text.trim());
    return true;
  };

  const addRow = async (def) => {
    const before = rowsOf(def.frame, def.table)?.length || 0;
    const button = frameDoc(def.frame)?.getElementById(def.addButton);
    if (!button) throw new Error(`${def.label || def.table}: 행 추가 버튼이 없습니다`);
    button.click();
    const added = await until(() => (rowsOf(def.frame, def.table)?.length || 0) > before, 3000);
    if (!added) throw new Error(`${def.label || def.table}: 행을 추가하지 못했습니다`);
    const row = rowsOf(def.frame, def.table).at(-1);
    // 포털의 행 추가는 첫 행 HTML을 복사하므로, 복사되어 온 자동입력 표시를 지운다.
    for (const element of [row, ...row.querySelectorAll("[data-ta-mark]")]) {
      if (!element.hasAttribute("data-ta-mark")) continue;
      element.style.outline = "";
      element.style.outlineOffset = "";
      element.style.backgroundColor = "";
      element.style.boxShadow = "";
      element.removeAttribute("title");
      element.removeAttribute("data-ta-mark");
    }
    record(row,{ label: `${def.label || def.table} 행 추가`, frame: def.frame }, "row", "", "");
    return row;
  };
  const resolveRow = async (key) => {
    if (rowCache[key]) return rowCache[key];
    const def = job.rows?.[key];
    if (!def) throw new Error(`행 정의가 없습니다: ${key}`);
    const rows = () => rowsOf(def.frame, def.table) || [];
    let row = null;
    if (def.index) {
      let guard = 0;
      while (rows().length < def.index && def.addButton && guard++ < 20) await addRow(def);
      row = rows()[def.index - 1] || null;
    } else {
      const data = rows().filter((tr) => !claimed.has(tr));
      if (def.match) {
        row = data.find((tr) => Object.entries(def.match).every(([name, value]) => {
          const field = fieldIn(tr, name);
          return field && norm(value) !== "" && norm(field.value).startsWith(norm(value));
        })) || null;
      }
      if (!row && def.emptyName) row = data.find((tr) => fieldIn(tr, def.emptyName) && String(fieldIn(tr, def.emptyName).value).trim() === "") || null;
      if (!row && def.addButton) row = await addRow(def);
    }
    if (!row) throw new Error(`${def.label || def.table}: 입력할 행을 찾지 못했습니다`);
    claimed.add(row);
    rowCache[key] = row;
    return row;
  };
  const targetOf = async (step, nth = 0) => {
    if (step.row) return fieldIn(await resolveRow(step.row), step.name, nth);
    return frameDoc(step.frame)?.getElementById(step.id) || null;
  };

  // --- 사람 검색(검색 창 SchHelpPa0001/0002와 같은 조회 요청) -----------------------------
  const people = {};
  const lookupPerson = async (name, dept) => {
    const body = new URLSearchParams({ RFC_NAME: "ZPM_RFC_PA0001_LIST", I_STEXT: dept || "", I_SNAME: name, limit: "20", forumId: "7" });
    const response = await fetch("/irj/servlet/prt/portal/prtroot/kr.busan.humetro.cbo.erp.common.SchHelpData", {
      method: "POST", credentials: "same-origin",
      headers: { "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8" }, body
    });
    const text = await response.text();
    let data = null;
    try { data = JSON.parse(text); } catch { try { data = W.Ext?.decode ? W.Ext.decode(text) : null; } catch { data = null; } }
    if (!data || !Array.isArray(data.T_OUTPUT)) throw new Error("사람 검색 응답을 해석하지 못했습니다");
    return data.T_OUTPUT.filter((person) => String(person.SNAME || "").trim() === String(name).trim());
  };
  const deptOf = (step) => {
    const ref = step.dept || {};
    return String(frameDoc(ref.frame)?.getElementById(ref.id || "I_STEXT")?.value || "").trim();
  };

  // --- 변경 목록 패널 --------------------------------------------------------------
  const showMenu = (index) => {
    if (index == null || tabDivShown(index)) return;
    // 페이지의 메뉴 클릭 처리는 미저장 확인창을 띄우므로, 이미 열린 프레임은 표시만 바꾼다.
    for (const div of D.querySelectorAll("[id^='tab_div']")) div.style.display = "none";
    const div = D.getElementById(`tab_div${index}`);
    if (div) div.style.display = "block";
    for (const [prefix, on, off] of [["tabs", "tab_on", "tab_off"], ["tableft", "tab_on_left", "tab_off_left"], ["tabright", "tab_on_right", "tab_off_right"]]) {
      for (const element of D.querySelectorAll(`[id^='${prefix}']`)) {
        const own = element.id === `${prefix}${index}`;
        element.classList.toggle(on, own);
        element.classList.toggle(off, !own);
      }
    }
  };
  const focusItem = (item) => {
    showMenu(item.menu);
    const element = item.element;
    if (!element || !element.isConnected) return;
    element.scrollIntoView({ block: "center", behavior: "smooth" });
    let count = 0;
    const timer = setInterval(() => {
      element.style.outlineWidth = count % 2 ? "2px" : "4px";
      if (++count >= 6) { clearInterval(timer); element.style.outlineWidth = "2px"; }
    }, 200);
  };
  const clearMarks = () => {
    for (const item of store.changes) {
      const element = item.element;
      if (!element?.__taOriginal) continue;
      const original = element.__taOriginal;
      element.style.outline = original.outline;
      element.style.outlineOffset = original.outlineOffset;
      element.style.backgroundColor = original.background;
      element.style.boxShadow = original.boxShadow;
      element.title = original.title;
      element.removeAttribute("data-ta-mark");
      delete element.__taOriginal;
    }
    store.changes = [];
    store.sections = {};
    D.getElementById("__ta_worklog_panel")?.remove();
  };
  const applyPanelSize = (panel) => {
    const size = store.panelSize;
    panel.style.width = `${size ? panelLimit(size).width : 330}px`;
    if (panel.dataset.collapsed !== "1" && size && size.height) {
      panel.style.height = `${panelLimit(size).height}px`;
      panel.style.maxHeight = "none";
    } else {
      panel.style.height = "";
      panel.style.maxHeight = "55vh";
    }
  };
  const renderPanel = () => {
    let panel = D.getElementById("__ta_worklog_panel");
    if (!store.changes.length && !Object.keys(store.sections).length) { panel?.remove(); return; }
    if (!panel) {
      panel = D.createElement("div");
      panel.id = "__ta_worklog_panel";
      panel.style.cssText = "position:fixed;right:10px;bottom:10px;z-index:2147483647;display:flex;flex-direction:column;box-sizing:border-box;"
        + "background:#fff;border:1px solid #9aa4b2;border-radius:8px;box-shadow:0 4px 16px rgba(0,0,0,.25);font:12px/1.45 'Malgun Gothic',sans-serif;color:#1f2933";
      D.body.appendChild(panel);
    }
    applyPanelSize(panel);
    const collapsed = panel.dataset.collapsed === "1";
    const listScroll = panel.querySelector("[data-ta-list]")?.scrollTop || 0;
    const counts = { new: 0, changed: 0, row: 0, action: 0 };
    for (const item of store.changes) counts[item.kind] = (counts[item.kind] || 0) + 1;
    panel.innerHTML = "";
    // 왼쪽 위 모서리를 끌어 크기를 조절한다(패널이 오른쪽 아래에 붙어 있으므로).
    const grip = D.createElement("div");
    grip.title = "끌어서 크기 조절";
    grip.style.cssText = "position:absolute;left:0;top:0;width:16px;height:16px;cursor:nwse-resize;z-index:1;border-top-left-radius:7px;"
      + "background:linear-gradient(135deg,#c9d6e3 0,#c9d6e3 35%,transparent 35%)";
    grip.addEventListener("pointerdown", (event) => {
      event.preventDefault();
      const startX = event.clientX;
      const startY = event.clientY;
      const rect = panel.getBoundingClientRect();
      grip.setPointerCapture(event.pointerId);
      const move = (moveEvent) => {
        store.panelSize = panelLimit({ width: rect.width - (moveEvent.clientX - startX), height: rect.height - (moveEvent.clientY - startY) });
        if (panel.dataset.collapsed === "1") panel.dataset.collapsed = "0";
        applyPanelSize(panel);
      };
      const up = () => {
        grip.removeEventListener("pointermove", move);
        grip.removeEventListener("pointerup", up);
        if (panelKey && store.panelSize) try { W.localStorage.setItem(panelKey, JSON.stringify(store.panelSize)); } catch { /* 보조 기능 */ }
        renderPanel();
      };
      grip.addEventListener("pointermove", move);
      grip.addEventListener("pointerup", up);
    });
    panel.appendChild(grip);
    const header = D.createElement("div");
    header.style.cssText = "display:flex;align-items:center;gap:6px;padding:7px 9px 7px 18px;background:#1f3a5f;color:#fff;border-radius:7px 7px 0 0;";
    header.innerHTML = `<b style="flex:1">자동 입력 내역</b>`;
    const button = (text, onClick) => {
      const element = D.createElement("button");
      element.textContent = text;
      element.style.cssText = "border:0;border-radius:4px;padding:2px 7px;background:#e8eef6;color:#1f3a5f;cursor:pointer;font:inherit";
      element.addEventListener("click", onClick);
      return element;
    };
    header.appendChild(button(collapsed ? "펼치기" : "접기", () => { panel.dataset.collapsed = collapsed ? "0" : "1"; renderPanel(); }));
    header.appendChild(button("표시 지우기", clearMarks));
    panel.appendChild(header);
    const summary = D.createElement("div");
    summary.style.cssText = "padding:6px 9px;border-bottom:1px solid #e3e7ec;";
    summary.innerHTML = `<span style="color:#b38600">■</span> 신규 ${counts.new} &nbsp; <span style="color:#ff6a00">■</span> 변경 ${counts.changed}`
      + ` &nbsp; <span style="color:#2f7de1">■</span> 행추가·불러오기 ${counts.row + counts.action}`;
    panel.appendChild(summary);
    if (collapsed) return;
    const list = D.createElement("div");
    list.setAttribute("data-ta-list", "1");
    list.style.cssText = "flex:1;min-height:0;overflow:auto;padding:4px 0;";
    const order = { changed: 0, new: 1, row: 2, action: 3 };
    const sectionNames = [...new Set([...store.changes.map((item) => item.section), ...Object.keys(store.sections)])];
    for (const name of sectionNames) {
      const title = D.createElement("div");
      const status = store.sections[name] || "";
      title.style.cssText = "padding:5px 9px 2px;font-weight:bold;color:#1f3a5f;";
      title.textContent = status ? `${name} · ${status}` : name;
      list.appendChild(title);
      const items = store.changes.filter((item) => item.section === name).sort((a, b) => (order[a.kind] - order[b.kind]) || (a.id - b.id));
      for (const item of items) {
        const row = D.createElement("div");
        const color = item.kind === "changed" ? "#ff6a00" : item.kind === "new" ? "#b38600" : "#2f7de1";
        const tag = item.kind === "changed" ? "변경" : item.kind === "new" ? "신규" : item.kind === "row" ? "행추가" : "실행";
        row.style.cssText = `padding:3px 9px 3px 12px;border-left:3px solid ${color};margin:2px 6px;cursor:pointer;border-radius:3px;`;
        row.addEventListener("mouseenter", () => { row.style.background = "#f1f5f9"; });
        row.addEventListener("mouseleave", () => { row.style.background = ""; });
        const value = item.kind === "changed" ? `${item.old} → ${item.value}` : item.kind === "new" ? item.value : "";
        row.textContent = `[${tag}] ${item.label}${value ? `: ${value}` : ""}`;
        row.title = "누르면 해당 칸으로 이동합니다";
        row.addEventListener("click", () => focusItem(item));
        list.appendChild(row);
      }
    }
    panel.appendChild(list);
    list.scrollTop = listScroll;
  };
  // 창 위쪽 가운데의 진행 표시. 입력이 한 칸씩 진행되는 것을 보여 준다.
  const statusBar = (text, tone = "") => {
    if (job.passive || !D.body) return;
    let bar = D.getElementById("__ta_worklog_status");
    if (!bar) {
      bar = D.createElement("div");
      bar.id = "__ta_worklog_status";
      bar.style.cssText = "position:fixed;left:50%;top:6px;transform:translateX(-50%);z-index:2147483647;padding:6px 16px;border-radius:16px;"
        + "color:#fff;font:bold 12px/1.4 'Malgun Gothic',sans-serif;box-shadow:0 2px 10px rgba(0,0,0,.3);pointer-events:none;max-width:80vw;white-space:nowrap;overflow:hidden;text-overflow:ellipsis";
      D.body.appendChild(bar);
    }
    clearTimeout(bar.__taTimer);
    bar.style.background = tone === "done" ? "#2e7d32" : tone === "error" ? "#b3261e" : "#1f3a5f";
    bar.textContent = `통합자동화 · ${text}`;
    if (tone) bar.__taTimer = setTimeout(() => bar.remove(), tone === "done" ? 2500 : 6000);
  };

  // --- 실행 ------------------------------------------------------------------
  const finish = (result) => {
    out.panelSize = store.panelSize || null;
    return { ...result, panelSize: out.panelSize };
  };
  let failed = false;
  try {
    out.step = "창 확인";
    statusBar(`${section} · 화면 준비 중…`);
    if (!await until(() => frameReady("", ""), 15000)) return finish({ ...out, state: "not_ready", message: "업무일지 창이 아직 열리는 중입니다." });
    if (job.gijund && norm(D.getElementById("I_GIJUND")?.value) !== norm(job.gijund)) {
      return finish({ ...out, state: "date_mismatch", message: `업무일지 창의 기준일(${D.getElementById("I_GIJUND")?.value || "없음"})이 작업 기준일(${job.gijund})과 다릅니다.` });
    }
    if (D.getElementById("I_SANGTAE")?.value === "90") return finish({ ...out, state: "locked", message: "결재가 끝난 업무일지는 수정할 수 없습니다." });
    if (job.passive) {
      watchAlerts(W);
      for (let index = 0; index < 9; index++) watchAlerts(frameWin(`tab_frame${index}`));
    } else {
      hookDialogs(W);
    }

    if (job.menu != null) {
      out.step = "메뉴 이동";
      statusBar(`${section} 메뉴 여는 중…`);
      if (job.checkUnsaved) {
        for (let index = 0; index < 9; index++) {
          if (index !== job.menu && tabDivShown(index) && editFlag(`tab_frame${index}`) === "Y") {
            return finish({ ...out, state: "unsaved", message: `${tabNames[index] || "현재 메뉴"} 입력이 아직 저장되지 않았습니다.` });
          }
        }
      }
      if (!tabDivShown(job.menu) || !frameReady(job.frame, job.page)) {
        const menu = D.querySelectorAll("#tab table")[job.menu];
        if (!menu) return finish({ ...out, state: "missing", missing: [`메뉴: ${section}`], message: "메뉴를 찾지 못했습니다." });
        menu.click();
      }
      if (!await until(() => tabDivShown(job.menu) && frameReady(job.frame, job.page), 20000)) {
        return finish({ ...out, state: "not_ready", message: `${section} 화면을 불러오지 못했습니다.` });
      }
      await sleep(100);
      hookDialogs(frameWin(job.frame));
    }
    for (const name of job.hookFrames || []) if (frameWin(name)) hookDialogs(frameWin(name));

    // 사전 점검: 입력 전에 모든 필수 항목을 확인한다. 사람 검색은 한꺼번에 동시에 조회한다.
    out.step = "사전 점검";
    statusBar(`${section} · 입력할 칸 확인 중…`);
    const lookups = new Map();
    for (const step of job.steps || []) {
      if (step.kind !== "person" || isOptional(step) || step.deferred || !String(step.person || "").trim()) continue;
      const key = `${step.person}|${deptOf(step)}`;
      if (!(key in people) && !lookups.has(key)) lookups.set(key, { name: step.person, dept: deptOf(step) });
    }
    await Promise.all([...lookups].map(async ([key, item]) => {
      try { people[key] = await lookupPerson(item.name, item.dept); } catch (error) { people[key] = error; }
    }));
    for (const [key, def] of Object.entries(job.rows || {})) {
      const rows = rowsOf(def.frame, def.table);
      if (!rows) { out.missing.push(`${def.label || key}: 표(${def.table})`); continue; }
      if (def.addButton && !frameDoc(def.frame)?.getElementById(def.addButton)) {
        const needs = def.index ? rows.length < def.index : true;
        if (needs) out.missing.push(`${def.label || key}: 행 추가 버튼(${def.addButton})`);
      }
    }
    for (const step of job.steps || []) {
      if (isOptional(step) || step.deferred) continue;
      if (["click", "waitRows", "waitValue", "waitSaved", "markEdited"].includes(step.kind)) {
        if (step.kind === "click" && !frameDoc(step.frame)?.getElementById(step.id)) out.missing.push(`${step.label}: 버튼(${step.id})`);
        if ((step.kind === "waitValue" || (step.kind === "waitSaved" && step.id)) && !frameDoc(step.frame)?.getElementById(step.id)) out.missing.push(`${step.label}: 입력칸(${step.id})`);
        if (step.kind === "waitRows" && !tableRows(step.frame, step.table)) out.missing.push(`${step.label}: 표(${step.table})`);
        continue;
      }
      const names = step.kind === "person" ? [step.codeName || step.codeId, step.textName || step.textId, ...(step.extra || []).map((extra) => extra.name)] : [step.name || step.id];
      for (const name of names) {
        let exists;
        if (step.row) {
          const def = job.rows?.[step.row];
          const rows = def ? rowsOf(def.frame, def.table) : null;
          const template = rows && (rows[(def.index || 1) - 1] || rows[0]);
          exists = !!(template && fieldIn(template, name));
        } else {
          exists = !!frameDoc(step.frame)?.getElementById(name);
        }
        if (!exists) out.missing.push(`${step.label}: 입력칸(${name})`);
      }
      if (step.kind === "select" && !step.row) {
        const element = frameDoc(step.frame)?.getElementById(step.id);
        if (element && !findOption(element, step)) out.missing.push(`${step.label}: 선택지(${step.text ?? step.optionValue})`);
      }
      if (step.kind === "person") {
        if (!String(step.person || "").trim()) { out.missing.push(`${step.label}: 이름이 비어 있습니다`); continue; }
        const textElement = step.textId ? frameDoc(step.frame)?.getElementById(step.textId) : null;
        if (step.skipSameText && textElement && textElement.value.trim() === String(step.person).trim()) continue;
        const found = people[`${step.person}|${deptOf(step)}`];
        if (found instanceof Error) out.missing.push(`${step.label}: ${found.message}`);
        else if (!found || found.length === 0) out.missing.push(`${step.label}: '${step.person}' 검색 결과가 없습니다`);
        else if (found.length > 1) out.missing.push(`${step.label}: '${step.person}' 동명이인이 있습니다`);
      }
    }
    if (out.missing.length) {
      failed = true;
      statusBar(`${section} · 확인이 필요한 항목이 있어 입력하지 않았습니다`, "error");
      return finish({ ...out, state: "missing", message: "필수 항목을 찾지 못해 입력하지 않았습니다." });
    }

    // 입력: 한 칸씩 넣고 화면에 바로 보이도록 잠깐씩 양보한다.
    const steps = job.steps || [];
    const inputCount = steps.filter((step) => !["waitSaved", "markEdited", "waitRows", "waitValue"].includes(step.kind)).length;
    let done = 0;
    const shown = async (element) => {
      done += 1;
      if (job.passive) return;
      statusBar(`${section} 입력 중 · ${done}/${inputCount} · ${out.step}`);
      try { element?.scrollIntoView({ block: "nearest" }); } catch { /* 표시 보조 */ }
      try { renderPanel(); } catch { /* 패널은 보조 기능 */ }
      await sleep(25);
    };
    for (const step of steps) {
      out.step = step.label || step.kind;
      if (step.kind === "click") {
        const element = frameDoc(step.frame)?.getElementById(step.id);
        if (!element) { if (isOptional(step)) continue; throw new Error(`${step.label}: 버튼이 없습니다`); }
        element.click();
        record(element, step, "action", "", "");
        await shown(element);
        await sleep(100);
        await until(() => ajaxIdle(frameWin(step.frame)), 10000);
        continue;
      }
      if (step.kind === "markEdited") {
        const flag = frameDoc(step.frame)?.getElementById("EDIT_CHK");
        if (flag) flag.value = "Y";
        continue;
      }
      if (step.kind === "waitRows") {
        statusBar(`${section} · ${step.label} 불러오는 중…`);
        if (!await until(() => (tableRows(step.frame, step.table)?.length || 0) >= step.minRows, step.timeout || 8000)) {
          if (isOptional(step)) continue;
          throw new Error(`${step.label}: 목록을 불러오지 못했습니다`);
        }
        continue;
      }
      if (step.kind === "waitValue") {
        const pattern = new RegExp(step.pattern || "\\S");
        if (!await until(() => pattern.test(String(frameDoc(step.frame)?.getElementById(step.id)?.value || "").trim()), step.timeout || 15000)) {
          throw new Error(`${step.label}: 처리 결과를 확인하지 못했습니다${out.alerts.length ? ` (${out.alerts.at(-1)})` : ""}`);
        }
        continue;
      }
      if (step.kind === "waitSaved") {
        // 사람이 [저장]·[기본정보저장]을 누를 때까지 기다린다. 확인창은 사람이 직접 본다.
        const pattern = new RegExp(step.pattern || "\\S");
        const saved = () => step.id
          ? pattern.test(String(frameDoc(step.frame)?.getElementById(step.id)?.value || "").trim())
          : editFlag(step.frame) === "N" && ajaxIdle(frameWin(step.frame));
        const failure = () => out.alerts.find((text) => (step.failAlerts || []).some((known) => text.includes(known))) || "";
        const end = Date.now() + (step.timeout || 45000);
        out.saved = false;
        while (Date.now() < end) {
          if (saved()) { out.saved = true; break; }
          if (failure()) return finish({ ...out, state: "save_failed", message: failure() });
          await sleep(200);
        }
        continue;
      }
      if (step.kind === "person") {
        const textElement = await targetOf({ ...step, name: step.textName, id: step.textId });
        const codeElement = await targetOf({ ...step, name: step.codeName, id: step.codeId });
        if (!textElement || !codeElement) throw new Error(`${step.label}: 입력칸이 없습니다`);
        if (step.skipSameText && textElement.value.trim() === String(step.person).trim()) continue;
        if (textElement.value.trim() === String(step.person).trim() && codeElement.value.trim() !== "") continue;
        const key = `${step.person}|${deptOf(step)}`;
        const found = Array.isArray(people[key]) ? people[key] : await lookupPerson(step.person, deptOf(step));
        if (found.length !== 1) throw new Error(`${step.label}: '${step.person}'을(를) 한 명으로 특정하지 못했습니다`);
        const person = found[0];
        const before = textElement.value;
        codeElement.value = String(parseFloat(person.PERNR));
        fire(codeElement);
        textElement.value = String(person.SNAME).trim();
        fire(textElement);
        for (const extra of step.extra || []) {
          const element = step.row ? fieldIn(await resolveRow(step.row), extra.name) : frameDoc(step.frame)?.getElementById(extra.name);
          if (element && person[extra.field] != null) { element.value = String(person[extra.field]); fire(element); }
        }
        record(textElement, step, String(before).trim() === "" ? "new" : "changed", before, textElement.value);
        await shown(textElement);
        continue;
      }
      if (step.all && step.row) {
        const row = await resolveRow(step.row);
        const elements = Array.from(row.querySelectorAll(`[name="${step.name}"]`));
        if (!elements.length && !isOptional(step)) throw new Error(`${step.label}: 입력칸이 없습니다`);
        for (const element of elements) (element.tagName === "SELECT" ? selectValue : setValue)(element, element.tagName === "SELECT" ? step : step.value, step);
        await shown(elements[0]);
        continue;
      }
      const element = await targetOf(step);
      if (!element) { if (isOptional(step)) continue; throw new Error(`${step.label}: 입력칸이 없습니다`); }
      if (step.kind === "select") selectValue(element, step);
      else setValue(element, step.value, step);
      await shown(element);
    }

    // 저장(자동 저장일 때만)
    if (job.save && job.autoSave) {
      out.step = job.save.label || "저장";
      statusBar(`${section} 저장 중…`);
      const button = frameDoc(job.save.frame)?.getElementById(job.save.button);
      if (!button) throw new Error("저장 버튼이 없습니다");
      const alertCount = out.alerts.length;
      button.click();
      const saved = await until(() => editFlag(job.save.frame) === "N" && ajaxIdle(frameWin(job.save.frame)), job.save.timeout || 20000, 150);
      const message = out.alerts.slice(alertCount).join(" / ");
      if (out.confirms.some((item) => !item.answer)) throw new Error(`알 수 없는 확인창이 있어 저장하지 않았습니다: ${out.confirms.filter((item) => !item.answer).map((item) => item.text).join(" / ")}`);
      if (!saved) throw new Error(`저장을 확인하지 못했습니다${message ? `: ${message}` : ""}`);
      out.message = message;
      store.sections[section] = "저장됨";
    } else if (job.save) {
      store.sections[section] = "저장 전 · 확인 후 저장하세요";
    }
    out.ok = true;
    out.state = "done";
    if (!job.passive && inputCount) statusBar(`${section} 입력 완료${job.save && !job.autoSave ? " · 확인 후 저장하세요" : ""}`, "done");
    return finish(out);
  } catch (error) {
    failed = true;
    statusBar(`${section} 입력 중단 · ${String(error?.message || error)}`, "error");
    return finish({ ...out, state: "error", message: String(error?.message || error) });
  } finally {
    unhookDialogs();
    if (!job.passive) try { renderPanel(); } catch { /* 패널은 보조 기능 */ }
    if (!failed && !job.passive && !D.getElementById("__ta_worklog_status")?.__taTimer) D.getElementById("__ta_worklog_status")?.remove();
  }
}

// 열린 업무일지 창의 기준일만 확인할 때 쓴다(창 찾기용).
export function readWorkLogHeader() {
  const value = (id) => document.getElementById(id)?.value || "";
  return {
    gijund: value("I_GIJUND"), iljino: value("I_ILJINO"), mode: value("I_MODE"),
    ready: document.readyState !== "loading" && !!window.jQuery, leaving: !!window.__taLeaving
  };
}
