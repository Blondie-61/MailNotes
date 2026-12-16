import { uiText } from '../i18n';
export class ExchangeReceiveSettingsClient {
  private supported = false;
  private enabled = false;
  private busy = false;
  private sequence = 0;
  constructor(private url: string) {}
  initialize() {
    document.getElementById('exchange-receive-enabled')?.addEventListener('change', () => { void this.toggle(); });
    this.paint();
  }
  setSupported(value: boolean) {
    if (this.supported === value) return;
    this.supported = value;++this.sequence;if (!value) this.enabled = false;
    this.paint();if (value) void this.refresh();
  }
  private paint() {
    const group = document.getElementById('exchange-receive-settings');if (group) group.hidden = !this.supported;
    const input = document.getElementById('exchange-receive-enabled') as HTMLInputElement | null;
    if (input) { input.checked = this.enabled;input.disabled = !this.supported || this.busy; }
  }
  private status(text: string) { const status = document.getElementById('exchange-receive-status');if (status) status.textContent = text; }
  private async request(enabled?: boolean): Promise<boolean> {
    const controller = new AbortController(), timer = window.setTimeout(() => controller.abort(), 5000);
    try {
      const response = await fetch(this.url + '/exchange/receive/settings', {
        signal: controller.signal,
        ...(enabled === undefined ? {} : { method: 'POST', headers: { 'X-MailNotes-Exchange': '1' }, body: new URLSearchParams({ enabled: enabled ? '1' : '0' }) })
      });
      if (!response.ok) throw new Error('HTTP ' + response.status);
      const data = await response.json();if (typeof data.enabled !== 'boolean') throw new Error('Invalid settings response');
      return data.enabled;
    } finally { window.clearTimeout(timer); }
  }
  async refresh() {
    if (!this.supported || this.busy) return;const sequence = ++this.sequence;
    try {
      const enabled = await this.request();if (sequence !== this.sequence || !this.supported || this.busy) return;
      this.enabled = enabled;this.paint();this.status('');
    } catch { if (sequence === this.sequence) this.status(uiText('receiveAppearance.load-failed')); }
  }
  private async toggle() {
    if (!this.supported || this.busy) return;
    const wanted = (document.getElementById('exchange-receive-enabled') as HTMLInputElement | null)?.checked === true;
    const sequence = ++this.sequence;this.busy = true;this.paint();this.status(uiText('outlook.speichert'));
    try {
      const enabled = await this.request(wanted);if (sequence !== this.sequence || !this.supported) return;
      this.enabled = enabled;this.status(uiText('extra.saved'));
    } catch { if (sequence === this.sequence) this.status(uiText('receiveAppearance.save-failed')); }
    finally { this.busy = false;this.paint(); }
  }
}
