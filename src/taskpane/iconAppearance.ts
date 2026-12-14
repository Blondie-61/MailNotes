import { uiText } from "../i18n";
export type IconStyle = "monochrome" | "color";
export class IconAppearanceClient {
  private supported = false;
  private busy = false;
  private style: IconStyle = "monochrome";
  private sequence = 0;
  constructor(private url: string) {}
  initialize() {
    this.paint();
    document.getElementById("icon-style")?.addEventListener("change", () => { void this.save(); });
  }
  setSupported(value: boolean) {
    if (this.supported === value) return;
    this.supported = value;++this.sequence;this.paint();
    if (value) void this.refresh();
  }
  private paint() {
    const group = document.getElementById("appearance-settings");if (group) group.hidden = !this.supported;
    const select = document.getElementById("icon-style") as HTMLSelectElement | null;
    if (select) { select.value = this.style;select.disabled = this.busy || !this.supported; }

  }
  private paintUpdate(available: boolean) {
    const badge = document.getElementById("mailnotes-update-badge");
    if (badge) badge.hidden = !available;
  }
  private status(message: string) { const status = document.getElementById("icon-style-status");if (status) status.textContent = message; }
  private async request(style?: IconStyle): Promise<{ iconStyle: IconStyle; updateAvailable: boolean }> {
    const abort = new AbortController(), timer = window.setTimeout(() => abort.abort(), 5000);
    try {
      const response = await fetch(this.url + "/appearance", { signal: abort.signal, ...(style ? {
        method: "POST", headers: { "X-MailNotes-Appearance": "1" },body: new URLSearchParams({ iconStyle: style })
      } : {}) });
      if (!response.ok) throw new Error(uiText("iconAppearance.symbolauswahl-nicht-verfugbar-http", { status: response.status }));
      const data = await response.json();
      if (data.iconStyle !== "monochrome" && data.iconStyle !== "color") throw new Error(uiText("iconAppearance.ungultige-symbolauswahl-vom-agenten"));
      return { iconStyle: data.iconStyle, updateAvailable: data.updateAvailable === true };
    } finally { window.clearTimeout(timer); }
  }
  async refresh() {
    if (!this.supported || this.busy) return;
    const sequence = ++this.sequence;
    try {
      const result = await this.request();
      if (sequence !== this.sequence || this.busy || !this.supported) return;
      this.style = result.iconStyle;this.paintUpdate(result.updateAvailable);this.paint();this.status("");
    } catch { if (sequence === this.sequence) this.status(uiText("iconAppearance.symbolauswahl-konnte-nicht-geladen-werden")); }
  }
  private async save() {
    if (!this.supported || this.busy) return;
    const select = document.getElementById("icon-style") as HTMLSelectElement | null;
    const requested = select?.value;
    if (requested !== "monochrome" && requested !== "color") { this.paint();return; }
    this.busy = true;const sequence = ++this.sequence;this.paint();this.status(uiText("outlook.speichert"));
    try {
      const result = await this.request(requested);
      if (sequence === this.sequence && this.supported) { this.style = result.iconStyle;this.paintUpdate(result.updateAvailable);this.status(uiText("extra.saved")); }
    } catch { if (sequence === this.sequence) this.status(uiText("iconAppearance.symbolauswahl-konnte-nicht-gespeichert-werden-bitte-erneut")); }
    finally { this.busy = false;this.paint(); }
  }
}
