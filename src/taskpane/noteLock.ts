import { uiText } from "../i18n";
export type NoteLockContext = { mailNotesId: string; revision: number; key: string };
const LOCK_NOTICE_KEY = "mailnotes-edit-lock-notice-v1";
export class NoteLockClient {
  locked = false;
  busy = false;
  externalEditing = false;
  editorOpening = false;
  private supported = false;
  get readOnly() { return this.locked || this.busy || this.externalEditing || this.editorOpening; }
  constructor(private options: {
    url: string; context: () => NoteLockContext | null;
    flush: () => Promise<boolean>; paint: () => void;
    apply: (locked: boolean, revision: number) => void; notice: (message: string, clearAfterMs?: number) => void;
  }) {}
  initialize() {
    document.getElementById("btn-note-lock")?.addEventListener("click", () => { void this.toggle(); });
    this.paint();
  }
  setSupported(supported: boolean) { this.supported = supported;this.paint(); }
  setLocked(locked: boolean) { this.locked = locked;this.paint(); }
  paint() {
    const button = document.getElementById("btn-note-lock") as HTMLButtonElement | null;
    if (button) {
      button.hidden = !this.supported;button.disabled = this.busy || this.externalEditing || this.editorOpening || !this.options.context();
      button.title = this.locked ? uiText("noteLock.notiz-entsperren") : uiText("noteLock.notiz-sperren");
      button.setAttribute("aria-label", button.title);button.setAttribute("aria-pressed", String(this.locked));
      button.classList.toggle("active", this.locked);
      button.innerHTML = '<svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="5" y="10" width="14" height="11" rx="2"/><path d="' + (this.locked ? 'M8 10V7a4 4 0 0 1 8 0v3' : 'M8 10V7a4 4 0 0 1 7.5-2') + '"/><path d="M12 14v3"/></svg>';
    }
    this.options.paint();
  }
  private async confirmFirstLock(): Promise<boolean> {
    try { if (localStorage.getItem(LOCK_NOTICE_KEY) === "1") return true; } catch {}
    return new Promise(resolve => {
      const dialog = document.createElement("dialog");dialog.className = "note-lock-dialog";
      const title = document.createElement("h3");title.textContent = uiText("noteLock.bearbeitungssperre");
      const text = document.createElement("p");text.textContent = uiText("noteLock.schutzt-vor-versehentlichen-anderungen-die-inhalte-werden");
      const actions = document.createElement("div");actions.className = "note-lock-dialog-actions";
      const cancel = document.createElement("button");cancel.type = "button";cancel.className = "confirm-button";cancel.textContent = uiText("noteLock.abbrechen");
      const confirm = document.createElement("button");confirm.type = "button";confirm.className = "confirm-button confirm-button-primary";confirm.textContent = uiText("noteLock.sperren");
      const finish = (accepted: boolean) => { dialog.close();dialog.remove();resolve(accepted); };
      cancel.onclick = () => finish(false);confirm.onclick = () => finish(true);
      dialog.oncancel = event => { event.preventDefault();finish(false); };
      actions.append(cancel, confirm);dialog.append(title, text, actions);document.body.appendChild(dialog);dialog.showModal();confirm.focus();
    });
  }
  private async toggle() {
    if (!this.supported || this.busy) return;
    const original = this.options.context();if (!original) return;
    const next = !this.locked;
    this.busy = true;this.paint();
    try {
      if (next && !await this.confirmFirstLock()) return;
      if (this.options.context()?.key !== original.key) return;
      // Freeze editing while finishing every pending save, then use its newest revision.
      if (next && !await this.options.flush()) return;
      const context = this.options.context();if (!context || context.key !== original.key) return;
      const response = await fetch(this.options.url + "/note/lock", {
        method: "POST", headers: { "X-MailNotes-Lock": "1" },
        body: new URLSearchParams({ mailNotesId: context.mailNotesId, expectedRevision: String(context.revision), locked: String(next) })
      });
      const result = await response.json();
      if (!response.ok) throw new Error(response.status === 409 ? uiText("noteLock.die-notiz-wurde-inzwischen-geandert-bitte-neu") : uiText("noteLock.die-bearbeitungssperre-konnte-nicht-geandert-werden"));
      if (typeof result.locked !== "boolean" || !Number.isInteger(result.revision)) throw new Error(uiText("noteLock.ungultige-antwort-zur-bearbeitungssperre"));
      if (next) { try { localStorage.setItem(LOCK_NOTICE_KEY, "1"); } catch {} }
      if (this.options.context()?.key !== context.key) return;
      this.locked = result.locked;this.options.apply(result.locked, result.revision);
      this.options.notice(result.locked ? uiText("noteLock.notiz-gesperrt") : uiText("noteLock.notiz-entsperrt"), 3000);
    } catch (error) { if (this.options.context()?.key === original.key) this.options.notice(error instanceof Error ? error.message : String(error)); }
    finally { this.busy = false;this.paint(); }
  }
}
