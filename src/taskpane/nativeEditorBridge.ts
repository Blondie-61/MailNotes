export const nativeStickyId = new URLSearchParams(window.location.search).get("sticky") || "";
export const nativeEditorToken = new URLSearchParams(window.location.search).get("nativeEditor") || "";
export const nativeEditorMode = window.location.pathname.endsWith("/editor.html");
export let nativeEditorInitialState: any = null;
export async function nativeEditorRequest(path: string, values?: Record<string, string>): Promise<any> {
  if (nativeStickyId) path = path.replace(/^\/editor\//, "/sticky/");
  const parameters = new URLSearchParams({ ...(nativeStickyId ? { id: nativeStickyId } : {}), ...(nativeEditorToken ? { token: nativeEditorToken } : {}), ...values });
  const controller = new AbortController(), timer = window.setTimeout(() => controller.abort(), 10000);
  try {
    const response = await fetch(path + (values ? "" : "?" + parameters), {
      ...(values ? { method: "POST", body: parameters } : {}),
      headers: { "X-MailNotes-Editor": "1" },signal: controller.signal
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.message || "Editor nicht verfügbar (HTTP " + response.status + ").");
    return data;
  } finally { window.clearTimeout(timer); }
}
if (nativeEditorMode) {
  document.documentElement.classList.add("native-note-editor");
  const selectNoteText = () => {
    const active = document.activeElement;
    if (active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement) { active.select();return true; }
    if (active instanceof Element && active.closest("dialog, [role=dialog], [role=menu]")) return false;
    const editor = document.getElementById("note-content"), preview = document.getElementById("note-markdown-view");
    const target = editor && !editor.hidden && getComputedStyle(editor).display !== "none" ? editor : preview;
    if (!target || document.documentElement.classList.contains("sticky-collapsed")) return false;
    target.focus({ preventScroll: true });
    const range = document.createRange();range.selectNodeContents(target);
    const selection = window.getSelection();selection?.removeAllRanges();selection?.addRange(range);return true;
  };
  document.addEventListener("mailnotes-select-all", selectNoteText);
  document.addEventListener("keydown", event => {
    if ((event.metaKey || event.ctrlKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === "a" && selectNoteText()) event.preventDefault();
  }, true);

  const footer = document.getElementById("native-editor-footer");if (footer) footer.hidden = false;
  const originalFetch = window.fetch.bind(window);
  window.fetch = (input, init) => {
    const url = new URL(input instanceof Request ? input.url : String(input), window.location.href);
    if (url.origin !== window.location.origin) return originalFetch(input, init);
    const headers = new Headers(init?.headers ?? (input instanceof Request ? input.headers : undefined));
    headers.set("X-MailNotes-Editor-Session", nativeEditorToken);
    if (nativeStickyId) {
      headers.set("X-MailNotes-Sticky", "1");
      const json = (data: unknown) => Promise.resolve(new Response(JSON.stringify(data), { headers: { "Content-Type": "application/json" } }));
      if (url.pathname === "/version") return originalFetch(input, { ...init, headers }).then(async response => {
        const info = await response.json();return new Response(JSON.stringify({ ...info, debugEnabled: false, capabilities: { noteImages: true, stickyNotes: true, fileLinks: info.capabilities?.stickyFileLinks === true } }), { headers: { "Content-Type": "application/json" } });
      });
      if (["/note/tags", "/note/persons", "/tags", "/persons", "/backlinks"].includes(url.pathname)) return json([]);
      if (url.pathname === "/mail/refresh") return json({ ok: true, mailNotesId: nativeStickyId });
      if (url.pathname === "/filelinks" || url.pathname.startsWith("/filelinks/")) {
        url.pathname = url.pathname.replace("/filelinks", "/sticky/files");
        url.searchParams.set("id", nativeStickyId);url.searchParams.set("token", nativeEditorToken);
        return originalFetch(url.href, { ...init, headers });
      }
      if (url.pathname === "/pendingopen") return json({ found: false });
      if (url.pathname === "/repairqueue/count") return json({ count: 0 });
      if (url.pathname === "/note/lock/settings") return json({ enabled: false });
      if (url.pathname === "/versioning") return json({ enabled: false });
      if (url.pathname === "/note" || url.pathname === "/note/image") {
        url.pathname = url.pathname === "/note" ? "/sticky/note" : "/sticky/image";
        url.searchParams.set("id", nativeStickyId);url.searchParams.set("token", nativeEditorToken);
        return originalFetch(url.href, { ...init, headers });
      }
    }
    return originalFetch(input, { ...init, headers });
  };
  let ready: Promise<any> | null = null;
  const failed = (callback?: (result: any) => void) => callback?.({ status: "failed", error: { message: "Diese Outlook-Aktion steht im Taskpane zur Verfügung." } });
  const shim: any = {
    HostType: { Outlook: "Outlook" }, EventType: { ItemChanged: "itemChanged" }, AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    context: { requirements: { isSetSupported: () => false }, roamingSettings: { get: () => undefined, set: () => {}, saveAsync: failed }, mailbox: {} },
    onReady: (callback: (info: any) => void) => {
      if (!ready) ready = (async () => {
        if (!nativeEditorToken) throw new Error("Die Editor-Sitzung fehlt. Bitte den Editor im Taskpane öffnen.");
        nativeEditorInitialState = await nativeEditorRequest("/editor/session");
        if (nativeEditorInitialState.state !== "open" || !nativeEditorInitialState.identity) throw new Error("Die Editor-Sitzung ist bereits geschlossen.");
        const identity = nativeEditorInitialState.identity;
        shim.context.mailbox = {
          item: { internetMessageId: identity.messageId, itemId: identity.itemId, conversationId: identity.conversationId,
            subject: identity.subject, from: { displayName: identity.senderName, emailAddress: identity.senderAddress },
            dateTimeCreated: new Date(identity.mailDate), dateTimeModified: new Date(identity.mailDate), dateTimeReceived: new Date(identity.mailDate) },
          userProfile: { emailAddress: identity.mailboxAddress },
          addHandlerAsync: (_type: string, _handler: unknown, complete: (result: any) => void) => complete({ status: "succeeded" }),
          displayMessageForm: () => { document.getElementById("native-editor-feedback")!.textContent = "Zum Öffnen einer anderen E-Mail bitte das Outlook-Taskpane verwenden."; },
          displayMessageFormAsync: (_id: string, callback: (result: any) => void) => failed(callback),
          displayNewMessageForm: () => { document.getElementById("native-editor-feedback")!.textContent = "Eine neue E-Mail bitte in Outlook erstellen."; }
        };
        return { host: "Outlook" };
      })();
      return ready.then(callback).catch(error => {
        const status = document.getElementById("native-editor-feedback");if (status) status.textContent = String(error.message || error);
      });
    }
  };
  (window as any).Office = shim;
  window.open = ((url?: string | URL) => {
    if (url) void nativeEditorRequest("/editor/external-open", { url: String(url) });
    return null;
  }) as typeof window.open;
}
