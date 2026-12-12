(async () => {
  const match = location.hash.match(/^#codexMailPopupToken=([^&]+)/);
  if (!match) {
    const messageForm = document.querySelector("form#msgForm");
    const number = messageForm?.querySelector('input[name="number"]')?.value || "";
    const wasUnread = document.querySelector("#view_message_seen")?.value === "false";
    const mid = messageForm?.querySelector('input[name="uniqID"]')?.value || "";
    if (number && wasUnread) chrome.runtime.sendMessage({ type: "mail.messageViewed", number, mid, wasUnread }).catch(() => {});
    return;
  }
  history.replaceState(null, "", location.pathname + location.search);
  try {
    const token = decodeURIComponent(match[1]);
    const response = await chrome.runtime.sendMessage({ type: "mail.popupPayload", token });
    if (!response?.ok) throw new Error(response?.error || "메일 팝업 요청 정보를 가져오지 못했습니다.");
    const { action, fields } = response.data || {};
    if (!action || !fields) throw new Error("메일 팝업 요청 형식이 올바르지 않습니다.");
    const form = document.createElement("form");
    form.method = "POST";
    form.action = action;
    for (const [name, value] of Object.entries(fields)) {
      const input = document.createElement("input");
      input.type = "hidden";
      input.name = name;
      input.value = String(value ?? "");
      form.append(input);
    }
    document.body.append(form);
    form.submit();
  } catch (error) {
    document.body.textContent = error?.message || "메일을 열지 못했습니다.";
  }
})();
