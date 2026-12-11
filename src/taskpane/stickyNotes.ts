import { editStickyAppearance } from './stickyAppearance';
import { setupStickyPolicies, refreshStickyPolicies } from "./stickyPolicies";
import { stickyColors, applyStickyColor } from "./stickyPalette";
import { nativeEditorMode, nativeEditorToken, nativeStickyId, nativeEditorInitialState } from "./nativeEditorBridge";
let foldTarget: boolean | null = null, foldDeadline = 0;
export function refreshStickyState(state: any) {
  refreshStickyPolicies(state);
  if (!nativeStickyId || typeof state.collapsed !== "boolean") return;
  if (foldTarget !== null && state.collapsed !== foldTarget && Date.now() < foldDeadline) return;
  foldTarget = null;document.documentElement.classList.toggle("sticky-collapsed", state.collapsed);
}
let supported = false, sourcePolling = false, relayTimer: number | undefined;
let agentUrl = "", openMail: (url: string) => Promise<void>;
export async function stickyRequest(path: string, values?: Record<string, string>, authenticated = true, method = values ? "POST" : "GET") {
  const params = new URLSearchParams({ ...(authenticated && nativeStickyId ? { id: nativeStickyId, token: nativeEditorToken } : {}), ...values });
  const controller = new AbortController(), timer = window.setTimeout(() => controller.abort(), 15000);
  try {
    const response = await fetch(agentUrl + path + (method === "GET" ? "?" + params : ""), {
      method, ...(method !== "GET" ? { body: params } : {}), headers: { "X-MailNotes-Sticky": "1" }, signal: controller.signal
    });
    const data = await response.json();if (!response.ok) throw new Error(data.message || "Haftnotiz nicht verfügbar.");return data;
  } finally { window.clearTimeout(timer); }
}
export function initializeStickyNotes(url: string, openMailLink: (url: string) => Promise<void>) {
  agentUrl = url;openMail = openMailLink;
  document.getElementById("btn-sticky-manager")?.addEventListener("click", async () => {
    try { await stickyRequest("/sticky/manage", {}, false); }
    catch (error) { const status = document.getElementById("sticky-settings-status");if (status) status.textContent = error.message; }
  });
}
export function setStickySupported(value: boolean) {
  supported = value;
  const group = document.getElementById("sticky-settings");if (group) group.hidden = !value;
  if (value && !nativeEditorMode && relayTimer === undefined) relayTimer = window.setInterval(async () => {
    if (!supported || sourcePolling) return;sourcePolling = true;
    try {
      const mailboxAddress = Office.context.mailbox.userProfile?.emailAddress || "";
      if (!mailboxAddress) return;
      const action = await stickyRequest("/sticky/mail/take", { mailboxAddress }, false);
      if (typeof action.url === "string" && action.url.startsWith("mailnotes:")) await openMail(action.url);
    } catch { /* The local agent may be restarting; no repeated UI errors. */ }
    finally { sourcePolling = false; }
  }, 1000);
}
export function setupStickyEditor(options: { flush: () => Promise<boolean>; mailId: () => string; confirmDelete: () => Promise<boolean>; close: () => Promise<unknown> }) {
  const card = document.getElementById("note-card"), title = document.querySelector<HTMLElement>("#note-card .section-title");
  if (!card || !nativeEditorMode || !supported) return;
  const row = document.createElement("div");row.className = "sticky-actions";
  const feedback = document.getElementById("native-editor-feedback");
  const status = (message: string) => { if (feedback) feedback.textContent = message; };
  let color = "white";
  color = applyStickyColor(nativeStickyId ? nativeEditorInitialState.color : color);
  document.documentElement.classList.add(nativeStickyId ? "desktop-sticky" : "sticky-color-preview");
  const palette = document.createElement("div");palette.className = "sticky-palette";palette.hidden = true;palette.setAttribute("role", "menu");
  const colorButton = document.createElement("button");colorButton.type = "button";colorButton.className = "sticky-color-button";colorButton.title = "Hintergrundfarbe";colorButton.setAttribute("aria-label", "Hintergrundfarbe");colorButton.setAttribute("aria-expanded", "false");
  const paintPalette = () => { colorButton.style.background = stickyColors.find(c => c.id === color)?.hex || stickyColors[0].hex;for (const b of Array.from(palette.querySelectorAll("button"))) b.setAttribute("aria-checked", String(b.dataset.color === color)); };
  let paletteRestoreCollapsed = false, paletteBusy = false, paletteRestoreSize = false;
  let paletteClosing: Promise<void> | null = null;
  const setFolded = async (collapsed: boolean) => {
    const before = document.documentElement.classList.contains("sticky-collapsed");
    try {
    foldTarget = collapsed;foldDeadline = Date.now() + 5000;
    document.documentElement.classList.toggle("sticky-collapsed", collapsed);
    const heading = document.querySelector("#note-card .note-title-row");
    const height = Math.min(120, Math.max(32, Math.ceil((heading?.getBoundingClientRect().bottom || 31) + 5)));
    await stickyRequest("/sticky/collapse", { collapsed: collapsed ? "1" : "0", height: String(height) });
    for (let attempt = 0; attempt < 40; attempt++) {
      const state = await stickyRequest("/sticky/session");refreshStickyState(state);
      if (state.collapsed === collapsed) return;
      await new Promise(resolve => window.setTimeout(resolve, 100));
    }
    throw new Error("Die Fenstergröße konnte noch nicht geändert werden.");
    } catch (error) { foldTarget = null;document.documentElement.classList.toggle("sticky-collapsed", before);throw error; }
  };
  const setPopup = async (expanded: boolean) => {
    if (!nativeStickyId || nativeEditorInitialState.supportsPopup !== true) return;
    await stickyRequest('/sticky/popup', { expanded: expanded ? '1' : '0' });
    for (let attempt = 0; attempt < 40; attempt++) {
      const state = await stickyRequest('/sticky/session');refreshStickyState(state);
      if (state.popupExpanded === expanded) return;
      await new Promise(resolve => window.setTimeout(resolve, 75));
    }
    throw new Error('Die Fenstergröße konnte noch nicht geändert werden.');
  };
  const closePalette = (): Promise<void> => {
    if (paletteClosing) return paletteClosing;
    palette.hidden = true;colorButton.setAttribute("aria-expanded", "false");
    if (!paletteRestoreCollapsed && !paletteRestoreSize) return Promise.resolve();
    const restoreFolded = paletteRestoreCollapsed, restoreSize = paletteRestoreSize;paletteRestoreCollapsed = paletteRestoreSize = false;
    const pending = (async () => { if (restoreSize) await setPopup(false);if (restoreFolded) await setFolded(true); })().catch(error => { status(error.message); });
    paletteClosing = pending;void pending.finally(() => { if (paletteClosing === pending) paletteClosing = null; });return pending;
  };
  colorButton.onclick = async () => {
    if (paletteBusy) return;
    if (!palette.hidden) { await closePalette();return; }
    paletteBusy = true;colorButton.disabled = true;
    try {
      if (paletteClosing) await paletteClosing;
      if (nativeStickyId && document.documentElement.classList.contains("sticky-collapsed")) {
        await setFolded(false);paletteRestoreCollapsed = true;
      }
      if (nativeStickyId && nativeEditorInitialState.supportsPopup === true && (window.innerHeight < 220 || window.innerWidth < 300)) {
        await setPopup(true);paletteRestoreSize = true;
      }
      palette.hidden = false;colorButton.setAttribute("aria-expanded", "true");
    } catch (error) { status(error.message); }
    finally { paletteBusy = false;colorButton.disabled = false; }
  };
  for (const candidate of stickyColors) {
    const button = document.createElement("button");button.type = "button";button.title = candidate.name;button.setAttribute("aria-label", candidate.name);button.setAttribute("role", "menuitemradio");button.dataset.color = candidate.id;button.style.background = candidate.hex;
    button.onclick = async () => {
      try {
        if (nativeStickyId) await stickyRequest("/sticky/options", { color: candidate.id });
        color = applyStickyColor(candidate.id);
        paintPalette();await closePalette();
      } catch (error) { status(error.message); }
    };palette.appendChild(button);
  }
  const colorWrap = document.createElement("div");colorWrap.className = "sticky-color-wrap";colorWrap.append(colorButton, palette);row.appendChild(colorWrap);paintPalette();
  const button = (label: string, action: (button: HTMLButtonElement, event: MouseEvent) => Promise<void>, title = label) => {
    const b = document.createElement("button");b.type = "button";b.textContent = label;b.title = title;b.setAttribute("aria-label", title);b.onclick = async event => { if (b.disabled) return;b.disabled = true;try { await closePalette();await action(b, event); } catch (error) { status(error.message); } finally { b.disabled = false; } };row.appendChild(b);return b;
  };
  if (!nativeStickyId) {
    button("Als Haftnotiz kopieren", async () => {
      if (!await options.flush()) throw new Error("Bitte zuerst den Speicherfehler beheben.");
      await stickyRequest("/sticky/create", { mailNotesId: options.mailId(), editorSession: nativeEditorToken, color }, false);
      status("Eigenständige Haftnotiz erstellt.");
    });
  } else {
    if (title) title.textContent = nativeEditorInitialState.identity.subject || "Haftnotiz";
    const saveStatus = document.getElementById("autosave-status"), footer = document.getElementById("native-editor-footer");
    if (saveStatus && footer) footer.prepend(saveStatus);
    if (feedback) feedback.textContent = "";
    let topmost = nativeEditorInitialState.topmost === true;
    const pin = button("↑", async b => { await stickyRequest("/sticky/options", { topmost: topmost ? "0" : "1" });topmost = !topmost;b.setAttribute("aria-pressed", String(topmost)); }, "Immer im Vordergrund");pin.classList.add("sticky-pin");pin.setAttribute("aria-label", "Immer im Vordergrund");pin.setAttribute("aria-pressed", String(topmost));
    const mail = button("Mail öffnen", async () => { await stickyRequest("/sticky/mail", {});status("An Outlook übergeben.");window.setTimeout(() => { if (feedback?.textContent === "An Outlook übergeben.") feedback.textContent = ""; }, 2500); });
    const close = button("×", async (_button, event) => {
      if (event.ctrlKey) {
        // A folded paper is too short for the deletion confirmation.
        if (document.documentElement.classList.contains("sticky-collapsed")) {
          foldTarget = false;foldDeadline = Date.now() + 5000;
          await stickyRequest("/sticky/collapse", { collapsed: "0", height: "36" });
          for (let attempt = 0; attempt < 40; attempt++) {
            const state = await stickyRequest("/sticky/session");refreshStickyState(state);
            if (state.collapsed === false) break;
            if (attempt === 39) throw new Error("Bitte die Haftnotiz zunächst aufklappen.");
            await new Promise(resolve => window.setTimeout(resolve, 100));
          }
        }
        let confirmed = false;
        if (nativeEditorInitialState.supportsPopup === true) await setPopup(true);
        try { confirmed = await options.confirmDelete(); }
        finally { if (nativeEditorInitialState.supportsPopup === true) await setPopup(false); }
        if (!confirmed) return;
        if (!await options.flush()) throw new Error("Bitte zuerst den Speicherfehler beheben.");
        await stickyRequest("/sticky/delete", {});return;
      }
      const closed = await options.close();
      if (closed === false && document.documentElement.classList.contains("sticky-collapsed")) {
        await stickyRequest("/sticky/collapse", { collapsed: "0", height: "36" });
      }
    }, "Schließen");
    const icon = (button: HTMLButtonElement, paths: string) => {
      button.classList.add("sticky-icon-button");button.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + paths + '</svg>';
    };
    icon(pin, '<path d="m15 3 6 6-4 1-3 5-2 1-4-4 1-2 5-3z"/><path d="M10 14l-7 7"/>');
    mail.title = "Mail öffnen (MailNotes-Taskpane im zugehörigen Postfach erforderlich)";
    icon(mail, '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>');
    icon(close, '<path d="m6 6 12 12M18 6 6 18"/>');
    close.title = "Schließen – über das Menü wieder öffnen. Strg+Klick: dauerhaft löschen";close.setAttribute("aria-label", close.title);
    // macOS delivers Control-click as contextmenu rather than a normal click.
    close.addEventListener("contextmenu", event => {
      if (!event.ctrlKey) return;
      event.preventDefault();
      if (!close.disabled) void close.onclick?.call(close, event);
    });
    // Keep the color swatch at the far right of the subject line.
    const expanded = async (action: () => Promise<void>) => {
      await closePalette();const folded = document.documentElement.classList.contains("sticky-collapsed");
      if (folded) await setFolded(false);
      let enlarged = false;
      try {
        if (nativeEditorInitialState.supportsPopup === true) { await setPopup(true);enlarged = true; }
        await action();
      } finally { if (enlarged) await setPopup(false);if (folded) await setFolded(true); }
    };
    const policyButtons = nativeEditorInitialState.supportsPolicies === true ? setupStickyPolicies({
      request: (path, values, method) => stickyRequest(path, values, true, method), button,
      expanded, status, initial: nativeEditorInitialState.policy
    }) : [];
    const appearanceButtons: HTMLButtonElement[] = [];
    if (nativeEditorInitialState.supportsAppearance === true) {
      const ghost = button("Ghostmode", async () => editStickyAppearance({ request: stickyRequest, expanded, flush: options.flush }), "Deckkraft & Ghostmode");
      icon(ghost, '<path d="M5 21V10a7 7 0 0 1 14 0v11l-3-2-4 2-4-2z"/><path d="M9 10h.01M15 10h.01"/>');
      appearanceButtons.push(ghost);
    }
    row.append(...policyButtons, ...appearanceButtons, pin, mail, close, colorWrap);
  }
  const heading = document.querySelector("#note-card .note-title-row");if (heading) {
    if (nativeStickyId) {
      heading.append(row);
      if (title) title.title = title.textContent || "";
      refreshStickyState(nativeEditorInitialState);
      if (nativeEditorInitialState.supportsCollapse === true) {
        heading.addEventListener("dblclick", async e => {
          if ((e.target as Element).closest("button, a, [role=menu]") || foldTarget !== null) return;
          e.preventDefault();
          const before = document.documentElement.classList.contains("sticky-collapsed");
          if (!await options.flush()) { status("Bitte zuerst den Speicherfehler beheben.");return; }
          foldTarget = !before;foldDeadline = Date.now() + 5000;
          document.documentElement.classList.toggle("sticky-collapsed", foldTarget);
          const height = Math.max(32, Math.ceil(heading.getBoundingClientRect().bottom + 5));
          try { await stickyRequest("/sticky/collapse", { collapsed: foldTarget ? "1" : "0", height: String(height) }); }
          catch (error) { foldTarget = null;document.documentElement.classList.toggle("sticky-collapsed", before);status(error.message); }
        });
      }
      if (nativeEditorInitialState.borderless === true) {
        document.documentElement.classList.add("sticky-borderless");
        let origin: { x: number; y: number; id: number } | null = null;
        heading.addEventListener("pointerdown", e => {
          const pointer = e as PointerEvent;
          if (pointer.button !== 0 || (e.target as Element).closest("button, a, [role=menu]")) return;
          origin = { x: pointer.clientX, y: pointer.clientY, id: pointer.pointerId };
        });
        document.addEventListener("pointermove", e => {
          if (!origin || e.pointerId !== origin.id || Math.hypot(e.clientX - origin.x, e.clientY - origin.y) < 4) return;
          origin = null;e.preventDefault();void stickyRequest("/sticky/drag", {}).catch(error => status(error.message));
        });
        const stopDrag = () => { origin = null; };
        document.addEventListener("pointerup", stopDrag);document.addEventListener("pointercancel", stopDrag);
      }
    } else heading.after(row);
  } else card.prepend(row);
  document.addEventListener("pointerdown", e => { if (!colorWrap.contains(e.target as Node) && !paletteBusy) void closePalette(); });
  document.addEventListener("keydown", e => { if (e.key === "Escape" && !palette.hidden) { e.preventDefault();void closePalette();colorButton.focus(); } }, true);
}
