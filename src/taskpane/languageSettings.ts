import { uiText, uiTextForLanguage } from "../i18n";
export function setupLanguageSettings(url: string, flush: () => Promise<boolean>) {
  const container = document.getElementById("language-settings");if (!container) return;
  const label = document.createElement("label"), select = document.createElement("select"), status = document.createElement("div");
  label.htmlFor = "interface-language";label.textContent = uiText("language.label");select.id = "interface-language";
  for (const [value, text] of [["auto", uiText("language.system")], ["de", "Deutsch"], ["en", "English"], ["nl", "Nederlands"]]) {
    const option = document.createElement("option");option.value = value;option.textContent = text;select.append(option);
  }
  status.setAttribute("role", "status");status.className = "info-category-status";container.append(label, select, status);container.hidden = true;
  let saved = "auto";
  void fetch(url + "/language").then(async response => {
    if (!response.ok) return;const state = await response.json();if (!state.selected) return;
    saved = state.selected;select.value = saved;container.hidden = false;
  }).catch(() => { /* Keep older agents usable. */ });
  select.onchange = async () => {
    select.disabled = true;
    try {
      if (!await flush()) throw Error(uiText("language.save-note-first"));
      const response = await fetch(url + "/language", { method: "POST", headers: { "X-MailNotes-Language": "1" }, body: new URLSearchParams({ language: select.value }) });
      if (!response.ok) throw Error(uiText("language.save-failed"));
      const state = await response.json();
      saved = select.value;
      const text = (key: Parameters<typeof uiText>[0]) => uiTextForLanguage(state.language, key);
      status.textContent = text("language.saved-restart");
      if (await askLanguageRestart(state.language)) {
        if (!await flush()) throw Error(text("language.save-note-first"));
        const restart = await fetch(url + "/language/restart", { method: "POST", headers: { "X-MailNotes-Language": "1" } });
        if (!restart.ok) throw Error(text("language.restart-failed"));
        status.textContent = text("language.restarting");
      }
    } catch (e) { select.value = saved;status.textContent = e.message; }
    finally { select.disabled = false; }
  };
}

function askLanguageRestart(language: string): Promise<boolean> {
  const text = (key: Parameters<typeof uiText>[0]) => uiTextForLanguage(language, key);
  return new Promise(resolve => {
    const overlay = document.createElement("div"), dialog = document.createElement("section");
    overlay.id = "language-restart-dialog";
    Object.assign(overlay.style, { position: "fixed", inset: "0", zIndex: "10000", background: "rgba(0,0,0,.25)", display: "flex", alignItems: "center", justifyContent: "center", padding: "16px" });
    Object.assign(dialog.style, { background: "var(--card-bg, #fff)", color: "var(--text-color, #222)", borderRadius: "16px", padding: "24px", maxWidth: "440px", boxShadow: "0 12px 40px #0003" });
    dialog.lang = language;dialog.setAttribute("role", "dialog");dialog.setAttribute("aria-modal", "true");dialog.setAttribute("aria-labelledby", "language-restart-title");
    const title = document.createElement("h2"), message = document.createElement("p"), buttons = document.createElement("div");
    title.id = "language-restart-title";title.textContent = text("language.restart-title");message.textContent = text("language.restart-question");
    Object.assign(buttons.style, { display: "flex", gap: "12px", justifyContent: "flex-end", flexWrap: "wrap" });
    const previous = document.activeElement as HTMLElement;
    const finish = (restart: boolean) => { overlay.remove();previous?.focus();resolve(restart); };
    const no = document.createElement("button"), yes = document.createElement("button");
    no.id = "language-restart-later";yes.id = "language-restart-now";no.type = yes.type = "button";
    no.textContent = text("language.restart-no");yes.textContent = text("language.restart-yes");no.onclick = () => finish(false);yes.onclick = () => finish(true);
    dialog.onkeydown = event => {
      if (event.key === "Escape") { event.preventDefault();finish(false); }
      if (event.key === "Tab") { event.preventDefault();(document.activeElement === no ? yes : no).focus(); }
    };
    buttons.append(no, yes);dialog.append(title, message, buttons);overlay.append(dialog);document.body.append(overlay);no.focus();
  });
}
