(() => {
  "use strict";

  const HOST_ID = "humetro-auto-circulation-badge";
  const DEFAULT_FIELD_INDEXES = {
    APPRID: 1,
    APPRSTATUS: 2,
    DRAFTERID: 3,
    APPRTYPE: 4,
    WORDTYPE: 5,
    MENUMASK: 6,
    DOCATTR: 9,
    EXTERNALDOCF: 10,
    DRAFTSRC: 12,
    ORGAPPRID: 13
  };
  const FIELD_NAMES = [
    "APPRID", "APPRSTATUS", "DRAFTERID", "APPRTYPE", "WORDTYPE",
    "MENUMASK", "DOCATTR", "EXTERNALDOCF", "DRAFTSRC", "ORGAPPRID",
    "SIGNERTYPE", "PARTICIPANTID", "ADDOFFUSERID"
  ];
  const IS_WAIT_PAGE = location.hostname === "niw.humetro.busan.kr"
    && location.pathname.endsWith("/retrieveCnrsWaitDocList.act");
  const IS_PORTAL_PAGE = location.hostname === "btcep.humetro.busan.kr"
    && location.pathname.endsWith("/portal/default/main/groupware/gwapproval.page");

  if (IS_PORTAL_PAGE && window === window.top) mountButton();
  if (IS_WAIT_PAGE) installAutomaticCirculationReceiver();

  function mountButton() {
    if (document.getElementById(HOST_ID)) return;
    const host = document.createElement("div");
    host.id = HOST_ID;
    host.style.display = "none";
    const shadow = host.attachShadow({ mode: "closed" });
    shadow.innerHTML = `
      <style>
        :host { all: initial; }
        button {
          all: unset;
          position: fixed;
          right: 6px;
          bottom: 12px;
          z-index: 2147483647;
          width: 56px;
          height: 56px;
          display: grid;
          place-items: center;
          cursor: pointer;
          transition: filter .12s ease, transform .12s ease;
        }
        button:hover { filter: brightness(1.08); transform: translateY(-1px); }
        button:focus-visible { outline: 2px solid #2563eb; outline-offset: 2px; }
        button:active { transform: translateY(0); }
        button:disabled { cursor: wait; filter: grayscale(.35); }
        img { width: 56px; height: 56px; object-fit: contain; pointer-events: none; }
      </style>
      <button type="button" title="자동공람" aria-label="체크한 문서 자동공람">
        <img alt="" src="${chrome.runtime.getURL("icons/document-button.png")}">
      </button>`;
    document.documentElement.append(host);

    const button = shadow.querySelector("button");
    const setVisibility = (visible) => { host.style.display = visible ? "block" : "none"; };
    chrome.runtime.onMessage.addListener((message) => {
      if (message?.type === "badge.setVisibility") setVisibility(Boolean(message.visible));
    });
    call("badge.getVisibility").then((result) => setVisibility(Boolean(result?.visible))).catch(() => setVisibility(false));
    button.addEventListener("click", async () => {
      if (button.disabled) return;
      button.disabled = true;
      try {
        await call("badge.autoCirculation");
      } catch (error) {
        alert(error?.message || String(error));
      } finally {
        button.disabled = false;
      }
    });
  }

  function installAutomaticCirculationReceiver() {
    chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
      if (message?.type !== "badge.collectAutomaticCirculationSelection") return;
      try {
        sendResponse({ ok: true, data: collectAutomaticCirculationSelection() });
      } catch (error) {
        sendResponse({ ok: false, error: { message: error?.message || String(error) } });
      }
    });
  }

  const documentInputs = () => [...document.querySelectorAll('input[name="docinfo"][type="checkbox"]')];

  function pageScriptSource() {
    return [...document.scripts].map((script) => script.textContent || "").join("\n");
  }

  function readFieldIndexes() {
    const source = pageScriptSource();
    const indexes = { ...DEFAULT_FIELD_INDEXES };
    for (const name of FIELD_NAMES) {
      const match = source.match(new RegExp(`\\bvar\\s+${name}\\s*=\\s*(\\d+)\\s*;`, "im"));
      if (match) indexes[name] = Number(match[1]);
    }
    return indexes;
  }

  function readTitle(row) {
    const titleLink = row?.querySelector("td.subj a[title]");
    if (titleLink?.title) return titleLink.title.trim();
    const cells = row ? [...row.querySelectorAll("td")] : [];
    return (cells[2]?.textContent || row?.dataset.apprid || "문서").replace(/\s+/g, " ").trim();
  }

  function buildItem(input, documentIndex, fieldIndexes) {
    const row = input.closest("tr");
    const fields = String(input.value || "").split(",");
    const apprId = fields[(fieldIndexes.APPRID || 1) - 1] || row?.dataset.apprid || "";
    if (!apprId) throw new Error("선택한 문서의 문서 ID를 확인하지 못했습니다.");
    return {
      Kind: "wait",
      Title: readTitle(row),
      ViewData: {
        Fields: fields,
        FieldIndexes: fieldIndexes,
        DocumentIndexId: apprId,
        DocumentIndex: documentIndex,
        MenuId: "1",
        BatchProcess: ""
      }
    };
  }

  async function call(type, payload = {}) {
    const response = await chrome.runtime.sendMessage({ type, ...payload });
    if (!response?.ok) {
      const error = response?.error;
      throw new Error(error?.message || error || "확장 프로그램 서비스 워커 응답이 없습니다.");
    }
    return response.data;
  }

  function collectAutomaticCirculationSelection() {
    const allInputs = documentInputs();
    const checked = allInputs.filter((input) => input.checked && !input.disabled);
    if (!checked.length) {
      throw new Error("자동공람할 문서를 먼저 체크하세요.");
    }

    const fieldIndexes = readFieldIndexes();
    const selected = checked.map((input) => buildItem(input, allInputs.indexOf(input), fieldIndexes));
    return { selectedItems: selected };
  }
})();
