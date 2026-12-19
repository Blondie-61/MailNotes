import { setupStickyToolbar } from './stickyToolbar';
import { playStickyDeleteEffect } from './stickyDeleteEffect';
import { sendDesktopNote, exchangeError } from './exchange';
import { editStickyLinks, stickyLinkIcon } from './stickyLinks';
import { uiText } from "../i18n";
import { editStickyAppearance } from './stickyAppearance';
import { setupStickyPolicies, refreshStickyPolicies } from "./stickyPolicies";
import { stickyColors, applyStickyColor } from "./stickyPalette";
import { nativeEditorMode, nativeEditorToken, nativeStickyId, nativeEditorInitialState, setNativeEditorFeedback } from "./nativeEditorBridge";
let foldTarget: boolean | null = null, foldDeadline = 0;
let attentionRevision = 0;
let attentionAnimation: Animation | undefined;
export function refreshStickyState(state: any) {
  if (nativeStickyId && typeof state.attentionRevision === "number" && state.attentionRevision > attentionRevision) {
    attentionRevision = state.attentionRevision;
    if (!window.matchMedia("(prefers-reduced-motion: reduce)").matches) {
      attentionAnimation?.cancel();
      attentionAnimation = document.getElementById("app")?.animate(
        [0, -6, 6, -5, 5, -3, 3, 0].map(x => ({ transform: `translateX(${x}px)` })),
        { duration: 520, iterations: 3, easing: "ease-in-out" }
      );
    }
  }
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
    const data = await response.json();if (!response.ok) throw new Error(data.message || (path.startsWith('/sticky/exchange/') && data.error ? exchangeError(data.error) : '') || uiText("stickyNotes.haftnotiz-nicht-verfugbar"));return data;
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
type StickyTitleRenderer = (parent: Node, source: string, plainOnly?: boolean) => number;

function setupStickyTitle(title: HTMLElement, heading: HTMLElement, actions: HTMLElement,
  status: (message: string) => void, renderTitle: StickyTitleRenderer) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "sticky-title-button";
  const full = document.createElement("span");
  full.className = "sticky-title-full";
  const first = document.createElement("span");
  first.className = "sticky-title-first";
  const second = document.createElement("span");
  second.className = "sticky-title-second";
  button.append(full, first, second);

  const preference = "mailnotes-title-two-lines:" + nativeStickyId;
  let wrapped = localStorage.getItem(preference) === "1";
  let titleSource = "";
  let legacyHeading = false;
  const layout = () => {
    const reserved = heading.classList.contains('sticky-tools-over-title')
      ? 0 : actions.getBoundingClientRect().width + 6;
    heading.style.setProperty("--sticky-title-reserved", reserved + "px");
    if (!wrapped) return;

    const value = full.textContent || "";
    const width = Math.max(0, title.clientWidth - reserved);
    const walker = document.createTreeWalker(full, NodeFilter.SHOW_TEXT);
    const nodes: Text[] = [];
    while (walker.nextNode()) nodes.push(walker.currentNode as Text);
    const range = document.createRange();
    const setBoundary = (offset: number, end: boolean) => {
      for (const node of nodes) {
        if (offset <= node.length) {
          if (end) range.setEnd(node, offset);
          else range.setStart(node, offset);
          return;
        }
        offset -= node.length;
      }
    };
    range.selectNodeContents(full);
    full.classList.add("sticky-title-measuring");
    let prefix = "";
    for (const character of Array.from(value)) {
      setBoundary(prefix.length + character.length, true);
      if (range.getBoundingClientRect().width > width) break;
      prefix += character;
    }
    full.classList.remove("sticky-title-measuring");
    if (prefix.length < value.length && !/\s/.test(value.charAt(prefix.length))) {
      const lastSpace = prefix.search(/\s+\S*$/);
      if (lastSpace > 0) prefix = prefix.slice(0, lastSpace);
    }
    range.selectNodeContents(full);
    setBoundary(prefix.length, true);
    first.replaceChildren(range.cloneContents());
    range.selectNodeContents(full);
    const remainder = value.slice(prefix.length);
    setBoundary(prefix.length + remainder.length - remainder.trimStart().length, false);
    second.replaceChildren(range.cloneContents());
    second.hidden = !second.textContent;
  };
  const toggle = document.createElement("button");
  toggle.type = "button";
  toggle.className = "sticky-title-toggle";
  toggle.setAttribute("aria-label", uiText("stickyNotes.titel-automatisch-umbrechen"));
  toggle.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 6h13a3 3 0 0 1 0 6h-8m3-3-3 3 3 3M4 17h15"/></svg>';

  const applyWrap = () => {
    heading.classList.toggle("sticky-title-wrapped", wrapped);
    toggle.setAttribute("aria-pressed", String(wrapped));
    toggle.title = wrapped ? uiText("stickyNotes.titel-einzeilig-anzeigen") : uiText("stickyNotes.titel-automatisch-umbrechen");
    layout();
  };
  // Keep the text selection while clicking the display option with a mouse.
  toggle.addEventListener("pointerdown", event => event.preventDefault());
  toggle.addEventListener("click", () => {
    wrapped = !wrapped;
    if (wrapped) localStorage.setItem(preference, "1");
    else localStorage.removeItem(preference);
    applyWrap();
  });
  const observer = new ResizeObserver(layout);
  observer.observe(heading);
  observer.observe(actions);
  new MutationObserver(layout).observe(heading, { attributes: true, attributeFilter: ["class"] });
  const input = document.createElement("input");
  input.className = "sticky-title-input";
  input.type = "text";
  input.maxLength = 200;
  if (nativeEditorInitialState.supportsTitleMarkup) input.title = uiText("stickyNotes.title-format-help");
  input.setAttribute("aria-label", uiText("stickyNotes.titel-der-haftnotiz"));
  const editor = document.createElement("div");
  editor.className = "sticky-title-edit";
  editor.hidden = true;
  editor.append(input, toggle);

  const showTitle = (plain: string, markup = "") => {
    titleSource = markup || plain;
    full.replaceChildren();
    const level = nativeEditorInitialState.supportsTitleMarkup
      ? renderTitle(full, titleSource, !markup)
      : 0;
    if (!nativeEditorInitialState.supportsTitleMarkup) full.textContent = plain;
    legacyHeading = !markup && level > 0;
    for (const line of [full, first, second]) {
      line.className = line.className.replace(/\s+note-markdown-h[123]\b/g, "");
      if (level) line.classList.add("note-markdown-h" + level);
    }
    const displayTitle = legacyHeading ? full.textContent || plain : plain;
    layout();
    button.title = uiText("stickyNotes.rename-tooltip", { title: displayTitle });
    button.setAttribute("aria-label", uiText("stickyNotes.rename-label", { title: displayTitle }));
  };
  showTitle(title.textContent || uiText("stickyNotes.haftnotiz"), nativeEditorInitialState.titleMarkup);
  title.removeAttribute("title");
  title.replaceChildren(button, editor);
  applyWrap();

  const finish = (restoreFocus: boolean) => {
    editor.hidden = true;
    button.hidden = false;
    layout();
    if (restoreFocus) button.focus({ preventScroll: true });
  };

  let pending: Promise<boolean> | undefined;
  const save = (restoreFocus = false): Promise<boolean> => {
    if (pending) return pending;
    if (editor.hidden) return Promise.resolve(true);
    const value = input.value.trim();
    if (value === titleSource && !legacyHeading) {
      finish(restoreFocus);
      return Promise.resolve(true);
    }
    const formatted = document.createDocumentFragment();
    if (nativeEditorInitialState.supportsTitleMarkup) renderTitle(formatted, value);
    else formatted.textContent = value;
    const plain = (formatted.textContent || "").trim();
    if (!plain) {
      status(uiText("stickyNotes.bitte-einen-titel-eingeben"));
      return Promise.resolve(false);
    }
    input.readOnly = true;
    const fields = nativeEditorInitialState.supportsTitleMarkup
      ? { title: plain, titleMarkup: plain === value ? "" : value }
      : { title: value };
    pending = stickyRequest("/sticky/title", fields).then(result => {
      showTitle(result.title, result.titleMarkup);
      status("");
      finish(restoreFocus);
      return true;
    }).catch(error => {
      status(error instanceof Error ? error.message : String(error));
      return false;
    }).finally(() => {
      input.readOnly = document.documentElement.classList.contains("sticky-locked");
      pending = undefined;
    });
    return pending;
  };

  button.addEventListener("click", event => {
    if (event.ctrlKey || document.documentElement.classList.contains("sticky-locked")) return;
    input.value = titleSource;
    editor.hidden = false;
    button.hidden = true;
    input.focus({ preventScroll: true });
    input.select();
  });

  editor.addEventListener("focusout", event => {
    if (event.relatedTarget instanceof Node && editor.contains(event.relatedTarget)) return;
    void save();
  });
  window.addEventListener("blur", () => { void save(); });
  editor.addEventListener("keydown", event => {
    if (event.isComposing) return;
    const marker = ({ b: "**", i: "*", u: "++" } as Record<string, string>)[event.key.toLowerCase()];
    if (event.target === input && !input.readOnly && (event.metaKey || event.ctrlKey) && !event.altKey && marker) {
      event.preventDefault();
      event.stopPropagation();
      const start = input.selectionStart ?? 0, end = input.selectionEnd ?? start;
      if (input.value.length + marker.length * 2 <= input.maxLength) {
        input.setRangeText(marker + input.value.slice(start, end) + marker, start, end, "end");
        input.setSelectionRange(start + marker.length, end + marker.length);
      }
      return;
    }
    if (event.key !== "Enter" && event.key !== "Escape") return;
    if (event.key === "Enter" && event.target === toggle) return;
    event.preventDefault();
    event.stopPropagation();
    if (pending) return;
    if (event.key === "Escape") finish(true);
    else void save(true);
  });
  return save;
}

export function setupStickyEditor(options: { flush: () => Promise<boolean>; mailId: () => string; confirmDelete: () => Promise<boolean>; close: () => Promise<unknown>; insertBufferedLink: () => Promise<void>; renderTitle: StickyTitleRenderer }) {
  const card = document.getElementById("note-card"), title = document.querySelector<HTMLElement>("#note-card .section-title");
  if (!card || !nativeEditorMode || !supported) return;
  let saveTitle: (() => Promise<boolean>) | undefined;
  const row = document.createElement("div");row.className = "sticky-actions";
  const status = setNativeEditorFeedback;
  let color = "white";
  color = applyStickyColor(nativeStickyId ? nativeEditorInitialState.color : color);
  document.documentElement.classList.add(nativeStickyId ? "desktop-sticky" : "sticky-color-preview");
  if (nativeStickyId && !document.getElementById('sticky-link-sections')) {
    const links = document.getElementById('links-list');
    if (links) {
      const footer = document.createElement('div');footer.id = 'sticky-link-sections';footer.className = 'sticky-link-sections';
      links.before(footer);
      for (const id of ['file-links-feedback', 'file-links-warning', 'links-list', 'file-links-list', 'backlinks-section']) {
        const block = document.getElementById(id);if (block) footer.append(block);
      }
    }
  }

  const palette = document.createElement("div");palette.className = "sticky-palette";palette.hidden = true;palette.setAttribute("role", "menu");
  const colorButton = document.createElement("button");colorButton.type = "button";colorButton.className = "sticky-color-button";colorButton.title = uiText("stickyNotes.hintergrundfarbe");colorButton.setAttribute("aria-label", uiText("stickyNotes.hintergrundfarbe"));colorButton.setAttribute("aria-expanded", "false");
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
    throw new Error(uiText("stickyNotes.die-fenstergrosse-konnte-noch-nicht-geandert-werden"));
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
    throw new Error(uiText("stickyNotes.die-fenstergrosse-konnte-noch-nicht-geandert-werden"));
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
    const b = document.createElement("button");b.type = "button";b.textContent = label;b.title = title;b.setAttribute("aria-label", title);b.onclick = async event => { if (b.disabled) return;b.disabled = true;b.setAttribute("aria-busy", "true");try { await closePalette();await action(b, event); } catch (error) { status(error.message); } finally { b.disabled = false;b.removeAttribute("aria-busy"); } };row.appendChild(b);return b;
  };
  if (!nativeStickyId) {
    button(uiText("stickyNotes.als-haftnotiz-kopieren"), async () => {
      if (!await options.flush()) throw new Error(uiText("stickyNotes.bitte-zuerst-den-speicherfehler-beheben"));
      await stickyRequest("/sticky/create", { mailNotesId: options.mailId(), editorSession: nativeEditorToken, color }, false);
      status(uiText("stickyNotes.eigenstandige-haftnotiz-erstellt"), true);
    });
  } else {
    if (title) title.textContent = nativeEditorInitialState.identity.subject || uiText("stickyNotes.haftnotiz");
    const saveStatus = document.getElementById("autosave-status"), footer = document.getElementById("native-editor-footer");
    if (saveStatus && footer) footer.prepend(saveStatus);
    status("");
    let topmost = nativeEditorInitialState.topmost === true;
    const pin = button("↑", async b => { await stickyRequest("/sticky/options", { topmost: topmost ? "0" : "1" });topmost = !topmost;b.setAttribute("aria-pressed", String(topmost)); }, uiText("stickyNotes.immer-im-vordergrund"));pin.classList.add("sticky-pin");pin.setAttribute("aria-label", uiText("stickyNotes.immer-im-vordergrund"));pin.setAttribute("aria-pressed", String(topmost));
    const close = button("×", async (_button, event) => {
      if (event.ctrlKey) {
        // A folded paper is too short for the deletion confirmation.
        if (document.documentElement.classList.contains("sticky-collapsed")) {
          foldTarget = false;foldDeadline = Date.now() + 5000;
          await stickyRequest("/sticky/collapse", { collapsed: "0", height: "36" });
          for (let attempt = 0; attempt < 40; attempt++) {
            const state = await stickyRequest("/sticky/session");refreshStickyState(state);
            if (state.collapsed === false) break;
            if (attempt === 39) throw new Error(uiText("stickyNotes.bitte-die-haftnotiz-zunachst-aufklappen"));
            await new Promise(resolve => window.setTimeout(resolve, 100));
          }
        }
        let confirmed = false;
        if (nativeEditorInitialState.supportsPopup === true) await setPopup(true);
        try { confirmed = await options.confirmDelete(); }
        finally { if (nativeEditorInitialState.supportsPopup === true) await setPopup(false); }
        if (!confirmed) return;
        if (!await options.flush()) throw new Error(uiText("stickyNotes.bitte-zuerst-den-speicherfehler-beheben"));
        let cleanup = () => {};
        let nativeEffect = false;
        try {
          if (!window.matchMedia("(prefers-reduced-motion: reduce)").matches) {
            if (nativeEditorInitialState.supportsDeleteEffect === true) {
              await stickyRequest("/sticky/delete-effect", { enabled: "1" });nativeEffect = true;
              for (let attempt = 0; attempt < 20; attempt++) {
                if ((await stickyRequest("/sticky/session")).deleteEffect === true) break;
                if (attempt === 19) throw new Error(uiText("stickyNotes.haftnotiz-nicht-verfugbar"));
                await new Promise(resolve => setTimeout(resolve, 25));
              }
            }
            cleanup = await playStickyDeleteEffect();
          }
          await stickyRequest("/sticky/delete", {});
        } catch (error) {
          cleanup();
          if (nativeEffect) await stickyRequest("/sticky/delete-effect", { enabled: "0" }).catch(() => {});
          throw error;
        }
        return;
      }
      const closed = await options.close();
      if (closed === false && document.documentElement.classList.contains("sticky-collapsed")) {
        await stickyRequest("/sticky/collapse", { collapsed: "0", height: "36" });
      }
    }, uiText("stickyNotes.schliessen"));
    const icon = (button: HTMLButtonElement, paths: string) => {
      button.classList.add("sticky-icon-button");button.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + paths + '</svg>';
    };
    icon(pin, '<path d="m15 3 6 6-4 1-3 5-2 1-4-4 1-2 5-3z"/><path d="M10 14l-7 7"/>');
    icon(close, '<path d="m6 6 12 12M18 6 6 18"/>');
    close.title = uiText("stickyNotes.schliessen-uber-das-menu-wieder-offnen-strg");close.setAttribute("aria-label", close.title);
    // macOS delivers Control-click as contextmenu rather than a normal click.
    close.addEventListener("contextmenu", event => {
      if (!event.ctrlKey) return;
      event.preventDefault();
      if (!close.disabled) void close.onclick?.call(close, event);
    });
    // Place the paper color next to the close action.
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
      const ghost = button(uiText("stickyNotes.ghostmode"), async () => editStickyAppearance({ request: stickyRequest, expanded, flush: options.flush }), uiText("stickyNotes.deckkraft-ghostmode"));
      icon(ghost, '<path d="M5 21V10a7 7 0 0 1 14 0v11l-3-2-4 2-4-2z"/><path d="M9 10h.01M15 10h.01"/>');
      appearanceButtons.push(ghost);
    }
    pin.dataset.stickyAction = 'pin';
    if (policyButtons[0]) policyButtons[0].dataset.stickyAction = 'context';
    if (policyButtons[1]) policyButtons[1].dataset.stickyAction = 'reminder';
    for (const action of appearanceButtons) action.dataset.stickyAction = 'appearance';
    row.append(pin, ...policyButtons);
    const linkButtons: HTMLButtonElement[] = [];
    if (nativeEditorInitialState.sourceMailId !== "") {
      const mail = button(uiText("stickyNotes.mail-offnen"), async () => { await stickyRequest("/sticky/mail", {});status(uiText("stickyNotes.an-outlook-ubergeben"), true); });
      mail.title = uiText("stickyNotes.mail-offnen-mailnotes-taskpane-im-zugehorigen-postfach");
      mail.dataset.stickyAction = "mail";linkButtons.push(mail);icon(mail, '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>');
    }
    if (nativeEditorInitialState.supportsFileLinkPicker === true) {
      const fileLink = button(uiText("stickyNotes.dateien-verknupfen"), async () => { await stickyRequest("/sticky/file-picker", {}); });
      fileLink.dataset.stickyAction = "file";linkButtons.unshift(fileLink);icon(fileLink, '<path d="M10 13a5 5 0 0 0 7.1 0l2-2a5 5 0 0 0-7.1-7.1l-1.2 1.2"/><path d="M14 11a5 5 0 0 0-7.1 0l-2 2a5 5 0 0 0 7.1 7.1l1.2-1.2"/>');
    }
    if (nativeEditorInitialState.supportsNoteLinks === true) {
      const noteLinks = button(uiText('stickyLinks.actions'), async () => editStickyLinks({
        expanded, prepare: async () => (!saveTitle || await saveTitle()) && await options.flush(), insert: options.insertBufferedLink
      }));
      linkButtons.push(noteLinks);noteLinks.dataset.stickyNoteLinks = 'true';noteLinks.dataset.stickyAction = 'links';icon(noteLinks, stickyLinkIcon);
    }
    if (nativeEditorInitialState.supportsExchange === true) {
      const send = button(uiText('exchange.send'), async () => sendDesktopNote({
        request: (path, values) => stickyRequest(path, values), expanded,
        prepare: async () => (!saveTitle || await saveTitle()) && await options.flush(), feedback: message => status(message, true)
      }));
      linkButtons.push(send);send.dataset.stickySend = 'true';send.dataset.stickyAction = 'send';icon(send, '<path d="m22 2-7 20-4-9-9-4Z"/><path d="m22 2-11 11"/>');
    }
    colorWrap.dataset.stickyAction = 'color';
    row.append(...linkButtons, ...appearanceButtons, colorWrap);
    const lock = document.getElementById("btn-note-lock");
    if (lock) { lock.dataset.stickyAction = "lock";lock.classList.add("sticky-icon-button");row.append(lock); }
    row.append(close);
  }
  const heading = document.querySelector("#note-card .note-title-row");if (heading) {
    if (nativeStickyId) {
      heading.append(row);
      setupStickyToolbar(heading as HTMLElement, row, {
        id: nativeStickyId, pinned: nativeEditorInitialState.toolsPinned,
        save: async pinned => { if (nativeEditorInitialState.supportsToolbarPreference === true) await stickyRequest('/sticky/options', { toolsPinned: pinned ? '1' : '0' }); },
        error: status
      });
      // A folded paper follows its visible header height, including wrapped tools.
      let lastHeaderHeight = 0, resizingHeader = false;
      const resizeHeader = async () => {
        if (resizingHeader || foldTarget !== null || !document.documentElement.classList.contains('sticky-collapsed')) return;
        const floatingBottom = Array.from(heading.querySelectorAll<HTMLElement>('.sticky-tools-more-panel:not([hidden]), .sticky-tools-over-title > .sticky-actions:not([hidden])'))
          .reduce((bottom, element) => Math.max(bottom, element.getBoundingClientRect().bottom), 0);
        const height = Math.min(120, Math.max(32, Math.ceil(Math.max(heading.getBoundingClientRect().bottom, floatingBottom) + 5)));
        if (height === lastHeaderHeight) return;
        lastHeaderHeight = height;resizingHeader = true;
        try { await stickyRequest('/sticky/collapse', { collapsed: '1', height: String(height) }); }
        catch (error) { status(error.message); }
        finally { resizingHeader = false;requestAnimationFrame(() => { void resizeHeader(); }); }
      };
      const headerObserver = new ResizeObserver(() => { void resizeHeader(); });
      headerObserver.observe(heading);
      headerObserver.observe(row);
      const morePanel = heading.querySelector('.sticky-tools-more-panel');
      if (morePanel) headerObserver.observe(morePanel);
      new MutationObserver(() => { void resizeHeader(); }).observe(document.documentElement, { attributes: true, attributeFilter: ['class'] });
      const modifiedTime = document.getElementById("note-modified");
      if (modifiedTime?.parentElement) {
        const modified = modifiedTime.parentElement;
        modified.classList.add("sticky-modified");
        modified.title = uiText("stickyNotes.letzte-anderung");
        const editIcon = document.createElement("span");
        editIcon.setAttribute("role", "img");
        editIcon.setAttribute("aria-label", uiText("stickyNotes.geandert"));
        editIcon.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4H5v16h14v-7M8 9h3M8 13h2M8 17h4M13 14l1-4 6-6 3 3-6 6-4 1zM18 6l3 3"/></svg>';
        modified.replaceChildren(editIcon, modifiedTime);
        const dates = document.createElement("div");
        dates.className = "sticky-dates";
        const reminder = heading.nextElementSibling;
        heading.after(dates);
        dates.append(modified);
        if (reminder?.classList.contains("sticky-policy-status")) dates.append(reminder);
      }

      if (title) {
        if (nativeEditorInitialState.supportsTitleEditing === true)
          saveTitle = setupStickyTitle(title, heading as HTMLElement, row, status, options.renderTitle);
        else title.title = title.textContent || "";
      }
      refreshStickyState(nativeEditorInitialState);
      if (nativeEditorInitialState.supportsCollapse === true) {
        heading.addEventListener("dblclick", async e => {
          if ((e.target as Element).closest("button, input, a, [role=menu]") || foldTarget !== null) return;
          e.preventDefault();
          const before = document.documentElement.classList.contains("sticky-collapsed");
          if (!await options.flush()) { status(uiText("stickyNotes.bitte-zuerst-den-speicherfehler-beheben"));return; }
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
          if (pointer.button !== 0 || (e.target as Element).closest("button, input, a, [role=menu]")) return;
          origin = { x: pointer.clientX, y: pointer.clientY, id: pointer.pointerId };
        });
        document.addEventListener("pointermove", e => {
          if (!origin || e.pointerId !== origin.id || Math.hypot(e.clientX - origin.x, e.clientY - origin.y) < 4) return;
          origin = null;e.preventDefault();void stickyRequest("/sticky/drag", {}).catch(error => status(error.message));
        });
        const stopDrag = () => { origin = null; };
        document.addEventListener("pointerup", stopDrag);document.addEventListener("pointercancel", stopDrag);
      }
    } else {
      const close = heading.querySelector("#btn-note-editor");
      if (close?.parentElement) close.parentElement.append(colorWrap, close);
      heading.after(row);
    }
  } else card.prepend(row);
  document.addEventListener("pointerdown", e => { if (!colorWrap.contains(e.target as Node) && !paletteBusy) void closePalette(); });
  document.addEventListener("keydown", e => { if (e.key === "Escape" && !palette.hidden) { e.preventDefault();void closePalette();colorButton.focus(); } }, true);
  return saveTitle;
}
