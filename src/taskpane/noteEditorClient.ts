import { uiText } from "../i18n";
export class NoteEditorClient {
  private supported = false;
  private stickySupported = false;
  private token = "";
  private mailId = "";
  private observedMailId = "";
  private busy = false;
  private lastExternalState: string | null = null;
  private timer: number | undefined;
  constructor(private options: {
    url: string; context: () => { key: string; mailNotesId: string } | null;
    prepare: () => Promise<boolean>; beforeOpen: () => Promise<void>;
    hasChanges: () => boolean; transferred: () => void; openMailLink: (url: string) => Promise<void>;
    external: (active: boolean, opening: boolean) => void; reload: () => Promise<void>; notice: (message: string, clearAfterMs?: number) => void;
  }) {}
  initialize() {
    const button = document.getElementById("btn-note-editor");
    // macOS may deliver both click and contextmenu for one Control-click.
    // Keep the gesture claimed even after the asynchronous copy has finished.
    let desktopActivation: "click" | "contextmenu" | null = null;
    const beginGesture = () => { desktopActivation = null; };
    button?.addEventListener("pointerdown", beginGesture);
    button?.addEventListener("mousedown", beginGesture);
    button?.addEventListener("keydown", beginGesture);
    const copyFromGesture = (kind: "click" | "contextmenu") => {
      if (desktopActivation && desktopActivation !== kind) return;
      desktopActivation = kind;void this.toggle(true);
    };
    button?.addEventListener("click", event => {
      if (event.ctrlKey && this.stickySupported) copyFromGesture("click");
      else void this.toggle();
    });
    button?.addEventListener("contextmenu", event => {
      if (!event.ctrlKey || !this.stickySupported) return;event.preventDefault();copyFromGesture("contextmenu");
    });
    this.timer = window.setInterval(() => { void this.poll(); }, 600);
    this.paint();
  }
  setSupported(value: boolean) { this.supported = value;this.paint(); }
  setStickySupported(value: boolean) { this.stickySupported = value;this.paint(); }
  refresh() { this.paint(); }
  observe(mailId: string, active: boolean) { this.observedMailId = active ? mailId : "";this.paint(); }
  get activeForCurrent() { return Boolean(this.options.context()?.mailNotesId && ((this.token && this.mailId === this.options.context()?.mailNotesId) || this.observedMailId === this.options.context()?.mailNotesId)); }
  private paint() {
    const button = document.getElementById("btn-note-editor") as HTMLButtonElement | null;
    const active = this.activeForCurrent;
    if (button) { button.hidden = !this.supported;button.disabled = this.busy || !this.options.context();button.title = active ? (this.token ? uiText("noteEditorClient.grossen-editor-schliessen") : uiText("noteEditorClient.grossen-editor-anzeigen")) : uiText("noteEditorClient.im-grossen-editor-offnen");if (this.stickySupported) button.title += uiText("noteEditorClient.strg-klick-als-haftnotiz-auf-dem-desktop");button.setAttribute("aria-label", button.title); }
    const status = document.getElementById("note-external-editor-status");if (status) status.hidden = !active;
    const externalState = `${active}:${this.busy}`;
    if (externalState !== this.lastExternalState) {
      this.lastExternalState = externalState;
      this.options.external(active, this.busy);
    }
  }
  private async request(path: string, values: Record<string, string>, method = "POST") {
    const parameters = new URLSearchParams(values), controller = new AbortController();
    const timeout = window.setTimeout(() => controller.abort(), 10000);
    try {
      const response = await fetch(this.options.url + path + (method === "GET" ? "?" + parameters : ""), { method,
        headers: { "X-MailNotes-Editor": "1", ...(path.startsWith("/sticky/") ? { "X-MailNotes-Sticky": "1" } : {}) }, ...(method === "GET" ? {} : { body: parameters }), signal: controller.signal });
      const data = await response.json();if (!response.ok) { const error = new Error(data.message || uiText("noteEditorClient.editor-nicht-verfugbar-http", { status: response.status }));Object.assign(error, { status: response.status, code: data.error });throw error; }
      return data;
    } finally { window.clearTimeout(timeout); }
  }
  private async toggle(copyToDesktop = false) {
    if (!this.supported || this.busy) return;
    const initial = this.options.context();if (!initial) return;
    if (copyToDesktop && (!this.stickySupported || this.activeForCurrent)) {
      this.options.notice(uiText("noteEditorClient.bitte-den-grossen-editor-zuerst-schliessen-damit"));return;
    }
    if (!copyToDesktop && this.token && this.mailId === initial.mailNotesId) {
      try { await this.request("/editor/close-request", { token: this.token }); }
      catch (error) { this.options.notice(String(error.message || error)); }
      return;
    }
    this.busy = true;this.paint();
    try {
      if (!await this.options.prepare()) return;
      const current = this.options.context();if (!current || current.key !== initial.key || !current.mailNotesId) return;
      if (copyToDesktop) {
        await this.request("/sticky/create-direct", { mailNotesId: current.mailNotesId, color: "white" });
        this.options.notice(uiText("noteEditorClient.eigenstandige-haftnotiz-auf-dem-desktop-erstellt"), 3000);return;
      }
      const edited = this.options.hasChanges();await this.options.beforeOpen();
      if (this.options.context()?.key !== current.key) return;
      const result = await this.request("/editor/open", { mailNotesId: current.mailNotesId, edited: edited ? "1" : "0" });
      this.token = result.token;this.mailId = current.mailNotesId;if (this.options.context()?.key === current.key) this.options.transferred();
    } catch (error) { this.options.notice(String(error.message || error)); }
    finally { this.busy = false;this.paint(); }
  }
  private async poll() {
    if (!this.supported) return;
    if (!this.token) {
      const current = this.options.context();if (!current?.mailNotesId) return;
      try {
        const state = await this.request("/editor/state", { mailNotesId: current.mailNotesId }, "GET");
        if (this.token || current.key !== this.options.context()?.key) return;
        const wasActive = this.activeForCurrent;
        this.observe(current.mailNotesId, state.externallyEdited === true);
        if (wasActive && !this.activeForCurrent) {
          if (!this.options.hasChanges()) await this.options.reload();
          else this.options.notice(uiText("noteEditorClient.der-grosse-editor-wurde-geschlossen-der-lokale"));
        }
      } catch { /* A missing status response must not silently release a known edit guard. */ }
      return;
    }
    const token = this.token, wasCurrent = this.activeForCurrent;
    try {
      const state = await this.request("/editor/session", { token }, "GET");
      if (token !== this.token) return;
      if (state.state === "closed" || state.state === "error") {
        this.token = "";this.mailId = "";this.paint();
        if (wasCurrent) await this.options.reload();
        if (state.state === "error") this.options.notice(state.feedback || uiText("noteEditorClient.der-grosse-editor-konnte-nicht-geoffnet-werden"));
      } else {
        this.paint();
        if (state.mailLinkPending) {
          const action = await this.request("/editor/mail-link/take", { token });
          if (token === this.token && typeof action.url === "string" && action.url.toLowerCase().startsWith("mailnotes:")) await this.options.openMailLink(action.url);
        }
      }
    } catch (error) {
      if ((error.status === 404 || error.status === 409) && token === this.token) { this.token = "";this.mailId = "";this.paint();if (wasCurrent) await this.options.reload(); }
      this.options.notice(String(error.message || error));
    }
  }
}
