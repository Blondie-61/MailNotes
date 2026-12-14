import { uiText } from "../i18n";
export class NoteAutoLockClient {
  private supported = false;
  private enabled = false;
  private settingBusy = false;
  private sequence = 0;
  private dirtyKey = "";
  private finishing: Promise<boolean> | null = null;
  constructor(private options: {
    url: string; context: () => { key: string; locked: boolean } | null;
    saveAndLock: () => Promise<boolean>; notice: (message: string) => void;
  }) {}
  initialize() {
    document.getElementById("auto-lock-enabled")?.addEventListener("change", () => { void this.toggle(); });
    // Register before the normal pagehide flush, so its final snapshot includes
    // the lock intent. Saving and locking then succeed or roll back together.
    window.addEventListener("pagehide", () => { void this.finish(); });
    this.paint();
  }
  setSupported(value: boolean) {
    if (this.supported === value) return;
    this.supported = value;++this.sequence;
    if (!value) { this.enabled = false;this.dirtyKey = ""; }
    this.paint();if (value) void this.refresh();
  }
  open() { this.dirtyKey = ""; }
  unlocked() { this.changed(); }
  hasPendingEdit() { return Boolean(this.dirtyKey && this.dirtyKey === this.options.context()?.key); }
  changed() {
    const context = this.options.context();
    if (this.supported && context && !context.locked) this.dirtyKey = context.key;
  }
  private paint() {
    const group = document.getElementById("auto-lock-settings");if (group) group.hidden = !this.supported;
    const input = document.getElementById("auto-lock-enabled") as HTMLInputElement | null;
    if (input) { input.checked = this.enabled;input.disabled = !this.supported || this.settingBusy; }
  }
  private status(message: string) { const status = document.getElementById("auto-lock-status");if (status) status.textContent = message; }
  private async request(enabled?: boolean): Promise<boolean> {
    const controller = new AbortController(), timer = window.setTimeout(() => controller.abort(), 5000);
    try {
      const response = await fetch(this.options.url + "/note/lock/settings", { signal: controller.signal, ...(enabled === undefined ? {} : {
        method: "POST", headers: { "X-MailNotes-Lock": "1" },body: new URLSearchParams({ enabled: enabled ? "1" : "0" })
      }) });
      if (!response.ok) throw new Error(uiText("noteAutoLock.automatische-sperre-nicht-verfugbar-http", { status: response.status }));
      const data = await response.json();if (typeof data.enabled !== "boolean") throw new Error(uiText("noteAutoLock.ungultige-antwort-zur-automatischen-sperre"));
      return data.enabled;
    } finally { window.clearTimeout(timer); }
  }
  async refresh() {
    if (!this.supported || this.settingBusy) return;
    const sequence = ++this.sequence;
    try {
      const enabled = await this.request();
      if (sequence !== this.sequence || !this.supported || this.settingBusy) return;
      this.enabled = enabled;if (!enabled) this.dirtyKey = "";this.paint();this.status("");
    } catch { if (sequence === this.sequence) this.status(uiText("noteAutoLock.einstellung-konnte-nicht-geladen-werden")); }
  }
  private async toggle() {
    if (!this.supported || this.settingBusy) return;
    const input = document.getElementById("auto-lock-enabled") as HTMLInputElement | null;
    const wanted = input?.checked === true, sequence = ++this.sequence;
    this.settingBusy = true;this.paint();this.status(uiText("outlook.speichert"));
    try {
      const enabled = await this.request(wanted);
      if (sequence !== this.sequence || !this.supported) return;
      this.enabled = enabled;this.dirtyKey = "";this.status(uiText("extra.saved"));
    } catch { if (sequence === this.sequence) this.status(uiText("noteAutoLock.einstellung-konnte-nicht-gespeichert-werden")); }
    finally { this.settingBusy = false;this.paint(); }
  }
  finish(): Promise<boolean> {
    if (this.finishing) return this.finishing;
    const context = this.options.context();
    if (!this.supported || !this.enabled || !context || context.locked || context.key !== this.dirtyKey) return Promise.resolve(true);
    const key = context.key;
    let complete!: (saved: boolean) => void;
    const pending = new Promise<boolean>(resolve => { complete = resolve; });
    // Publish the shared finish before freezing the editor: changing its
    // editable state can synchronously trigger another blur in Office.
    this.finishing = pending;
    void (async () => {
      try {
        const saved = await this.options.saveAndLock();
        if (saved && this.dirtyKey === key) this.dirtyKey = "";
        complete(saved);
      } catch (error) {
        this.options.notice(error instanceof Error ? error.message : uiText("noteAutoLock.automatisches-sperren-fehlgeschlagen"));complete(false);
      } finally { if (this.finishing === pending) this.finishing = null; }
    })();
    return pending;
  }
}
