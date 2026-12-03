export type HistoryContext = { mailNotesId: string; revision: number; key: string };
type Snapshot = { content: string; links: string; images: { imageId: string }[]; fileLinks: { path: string; platform: string }[] };
type Version = { number?: number; finalizedUtc?: string; id: string; createdUtc: string; provisional: boolean; snapshot?: Snapshot };
// A grouping token, not an authentication credential. Older Office WebViews
// can lack randomUUID even though the rest of the add-in is supported.
function makeHistorySessionId(): string {
  return typeof crypto !== "undefined" && typeof crypto.randomUUID === "function" ? crypto.randomUUID()
    : "edit-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2);
}
export class NoteHistoryClient {
  sessionId = makeHistorySessionId();
  private mailId = "";
  private supported = false;
  private enabled = false;
  private initialized = false;
  private generation = 0;
  private settingBusy = false;
  private number = 0;
  private finalizedUtc = "";
  private draft = false;
  private editSerial = 0;
  private labelSequence = 0;
  changed() {
    if (!this.supported || !this.enabled) return;
    this.editSerial++;this.draft = true;this.paintLabel();
  }
  private paintLabel() {
    const label = document.getElementById("note-version-label");if (!label) return;
    label.hidden = !this.supported || !this.enabled || (!this.number && !this.draft);
    const number = this.number + (this.draft ? 1 : 0);
    const stamp = !this.draft && this.finalizedUtc ? new Date(this.finalizedUtc) : null;
    const date = stamp && Number.isFinite(stamp.getTime()) ? stamp.toLocaleDateString("de-DE") + ", " + stamp.toLocaleTimeString("de-DE", { hour: "2-digit", minute: "2-digit" }) + " Uhr" : "";
    label.textContent = "Version " + number + (date ? " · " + date : "");
    label.title = this.draft ? "Aktuelle Bearbeitung; Zeitpunkt folgt beim Verlassen der Notiz." : "Zuletzt abgeschlossene Bearbeitung";
  }
  private async refreshLabel() {
    const mailId = this.mailId, generation = this.generation, serial = this.editSerial, sequence = ++this.labelSequence;
    if (!this.supported || !this.enabled || !mailId) { this.paintLabel();return; }
    const data = await this.request("/note/versions/current?" + new URLSearchParams({ mailNotesId: mailId }));
    if (generation !== this.generation || sequence !== this.labelSequence || mailId !== this.mailId) return;
    if (typeof data.number !== "number") return;
    this.number = Math.max(0, data.number - (data.pending ? 1 : 0));
    this.finalizedUtc = data.finalizedUtc || "";
    if (serial === this.editSerial) this.draft = data.pending === true;
    this.paintLabel();
  }
  constructor(private options: { url: string; context: () => HistoryContext | null; flush: () => Promise<boolean>; reload: () => Promise<void>; render?: (target: HTMLElement, source: string, imageUrl: (imageId: string) => string | null) => void; notice?: (message: string) => void }) {}
  private async request(path: string, values?: Record<string, string>, keepalive = false): Promise<any> {
    const response = await fetch(this.options.url + path, values ? { method: "POST", body: new URLSearchParams(values), keepalive } : {});
    if (!response.ok) throw new Error(response.status === 409 ? "Die Notiz wurde inzwischen geändert. Bitte neu öffnen und erneut versuchen." : "Versionsverlauf nicht verfügbar (HTTP " + response.status + ").");
    return response.json();
  }
  private status(value: string) { const status = document.getElementById("versioning-status"); if (status) status.textContent = value; }
  initialize() {
    if (this.initialized) return; this.initialized = true;
    document.getElementById("versioning-enabled")?.addEventListener("change", () => { void this.toggle(); });
    document.getElementById("btn-note-history")?.addEventListener("click", () => { void this.show(); });
    window.addEventListener("pagehide", () => {
      // Closing intent is durable server-side, even if an earlier autosave
      // reaches the agent after this keepalive request.
      void this.options.flush().catch(() => false);
      if (this.supported && this.enabled) void this.request("/note/versions/close", { sessionId: this.sessionId }, true).catch(() => {});
    });
    window.setInterval(() => { void this.refresh().then(() => this.touch()).catch(() => {}); }, 30000);
  }
  setSupported(value: boolean) {
    if (this.supported === value) return;this.supported = value;
    const settings = document.getElementById("versioning-settings");if (settings) settings.hidden = !value;
    this.paint();if (value) void this.refresh().catch(error => this.status(String(error.message || error)));
  }
  private paint() {
    this.paintLabel();
    const checkbox = document.getElementById("versioning-enabled") as HTMLInputElement | null;
    if (checkbox) { checkbox.checked = this.enabled;checkbox.disabled = !this.supported || this.settingBusy; }
    const button = document.getElementById("btn-note-history") as HTMLButtonElement | null;
    if (button) { button.hidden = !this.supported;button.disabled = !this.options.context()?.mailNotesId; }
  }
  async refresh() {
    if (!this.supported || this.settingBusy) return;
    const setting = await this.request("/versioning"), was = this.enabled;
    this.enabled = setting.enabled === true;this.paint();
    if (this.enabled && !was && this.mailId) { this.sessionId = makeHistorySessionId();await this.begin(); }
    await this.refreshLabel();
  }
  async open(mailId: string) {
    const generation = ++this.generation;
    await this.leave().catch(error => this.status("Der vorherige Stand bleibt vorläufig gesichert: " + String(error.message || error)));
    if (generation !== this.generation) return;
    this.sessionId = makeHistorySessionId();this.mailId = mailId;this.number = 0;this.finalizedUtc = "";this.draft = false;this.paint();
    await this.begin();await this.refreshLabel();
  }
  async bind(mailId: string) { if (!this.mailId) { this.mailId = mailId;this.paint();await this.begin(); } await this.refreshLabel(); }
  private async begin() {
    if (this.supported && this.enabled && this.mailId) await this.request("/note/versions/begin", { mailNotesId: this.mailId, sessionId: this.sessionId });
  }
  async leave() {
    if (this.supported && this.enabled && this.mailId) await this.request("/note/versions/close", { sessionId: this.sessionId });
  }
  private async touch() {
    if (this.supported && this.enabled && this.mailId) await this.request("/note/versions/touch", { mailNotesId: this.mailId, sessionId: this.sessionId });
  }
  private async toggle() {
    if (this.settingBusy) return;
    const checkbox = document.getElementById("versioning-enabled") as HTMLInputElement;
    const requested = checkbox.checked;this.settingBusy = true;this.paint();this.status("Speichert …");
    try {
      if (!await this.options.flush()) throw new Error("Die aktuelle Notiz konnte noch nicht gespeichert werden.");
      const setting = await this.request("/versioning", { enabled: requested ? "1" : "0" });
      this.enabled = setting.enabled === true;
      if (this.enabled) { this.sessionId = makeHistorySessionId();await this.begin(); }
      await this.refreshLabel();this.status("");
    } catch (error) { this.status(error instanceof Error ? error.message : String(error)); }
    finally { this.settingBusy = false;this.paint(); }
  }
  async show() {
    if (document.getElementById("note-history-dialog")) return;
    try {
      if (!await this.options.flush()) throw new Error("Bitte zuerst den nicht gespeicherten Stand sichern.");
      const current = this.options.context();if (!current) return;
      await this.leave();this.sessionId = makeHistorySessionId();await this.begin();await this.refreshLabel();
      const data = await this.request("/note/versions?" + new URLSearchParams({ mailNotesId: current.mailNotesId }));
      if (this.options.context()?.key !== current.key) return;
      const dialog = document.createElement("dialog");dialog.id = "note-history-dialog";dialog.className = "note-history-dialog";dialog.setAttribute("aria-labelledby", "note-history-title");
      const title = document.createElement("h3");title.id = "note-history-title";title.textContent = "Versionsverlauf";
      const caption = document.createElement("p");caption.textContent = "Frühere Bearbeitungsstände. Beim Wiederherstellen bleibt der aktuelle Stand als Rückfallmöglichkeit erhalten.";
      const select = document.createElement("select");select.setAttribute("aria-label", "Bearbeitungsstand auswählen");
      const preview = document.createElement("div");preview.className = "note-markdown-view note-history-preview";preview.setAttribute("role", "region");preview.tabIndex = 0;preview.setAttribute("aria-label", "Inhalt des früheren Stands");
      const attachments = document.createElement("div");attachments.className = "note-history-attachments";
      const feedback = document.createElement("div");feedback.setAttribute("role", "status");
      const actions = document.createElement("div");actions.className = "note-image-actions";
      const close = document.createElement("button");close.type = "button";close.className = "confirm-button";close.textContent = "Schließen";close.onclick = () => { dialog.close();dialog.remove(); };
      const restore = document.createElement("button");restore.type = "button";restore.className = "confirm-button";restore.textContent = "Diesen Stand wiederherstellen";
      const versions: Version[] = Array.isArray(data.versions) ? data.versions : [];
      for (let index = 0; index < versions.length; index++) {
        const version = versions[index];
        const option = document.createElement("option");option.value = String(index);
        option.textContent = (version.number ? "Version " + version.number : "Früherer Stand") + " · " + new Date(version.finalizedUtc || version.createdUtc).toLocaleString("de-DE", { year: "numeric", month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" }) + " Uhr" + (version.provisional ? version.id.charAt(0) === "B" ? " · Ausgangsstand (vorläufig)" : " · Zwischenstand (vorläufig)" : "");select.appendChild(option);
      }
      let paintSequence = 0;
      const paint = async () => {
        const sequence = ++paintSequence;
        const version = versions[Number(select.value)];attachments.replaceChildren();restore.disabled = true;
        preview.replaceChildren();
        if (!version) { feedback.textContent = "Noch keine früheren Bearbeitungsstände vorhanden.";return; }
        feedback.textContent = "Lädt …";
        if (!version.snapshot) {
          try {
            const item = await this.request("/note/versions/item?" + new URLSearchParams({ mailNotesId: current.mailNotesId, versionId: version.id }));
            if (sequence !== paintSequence || !dialog.isConnected) return;
            version.snapshot = item.snapshot;
          } catch (error) { if (sequence === paintSequence) feedback.textContent = error instanceof Error ? error.message : String(error);return; }
        }
        const snapshot = version.snapshot;
        const historicalImageUrl = (imageId: string) => (snapshot.images || []).some(image => image.imageId.toLowerCase() === imageId.toLowerCase())
          ? this.options.url + "/note/versions/image?" + new URLSearchParams({ mailNotesId: current.mailNotesId, versionId: version.id, imageId }) : null;
        if (this.options.render) this.options.render(preview, snapshot.content, historicalImageUrl);
        else preview.textContent = snapshot.content;
        restore.disabled = false;feedback.textContent = "";
        for (const file of version.snapshot.fileLinks || []) { const line = document.createElement("div");line.textContent = file.path;attachments.appendChild(line); }
        if (snapshot.links && snapshot.links !== "[]") {
          let links: unknown;try { links = JSON.parse(snapshot.links); } catch { links = [snapshot.links]; }
          if (Array.isArray(links)) for (const link of links) {
            const value = typeof link === "string" ? link : link && typeof link.url === "string" ? link.url : "";
            if (value) { const line = document.createElement("div");line.textContent = value;attachments.appendChild(line); }
          }
        }
      };
      select.onchange = () => { void paint(); };
      restore.onclick = async () => {
        const version = versions[Number(select.value)];if (!version) return;
        restore.disabled = true;close.disabled = true;
        try {
          const context = this.options.context();if (!context || context.key !== current.key) throw new Error("Die E-Mail wurde gewechselt. Bitte den Verlauf erneut öffnen.");
          await this.leave();
          await this.request("/note/versions/restore", { mailNotesId: current.mailNotesId, versionId: version.id, expectedRevision: String(current.revision) });
          dialog.close();dialog.remove();
          if (this.options.context()?.key === current.key) await this.options.reload();
        } catch (error) { feedback.textContent = error instanceof Error ? error.message : String(error);restore.disabled = false;close.disabled = false; }
      };
      dialog.addEventListener("cancel", event => { if (close.disabled) event.preventDefault();else dialog.remove(); });
      actions.append(restore, close);dialog.append(title, caption, select, preview, attachments, feedback, actions);document.body.appendChild(dialog);void paint();dialog.showModal();close.focus();
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      this.status(message);this.options.notice?.(message);
    }
  }
}
