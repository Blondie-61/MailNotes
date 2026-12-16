import { uiText, uiLocale } from '../i18n';
import { dialog } from './stickyPolicies';
type Request = (path: string, values?: Record<string, string>) => Promise<any>;
const label = (name: string, values?: Record<string, any>) => uiText(('exchange.' + name) as Parameters<typeof uiText>[0], values);
export function exchangeError(code: string): string {
  const known = ['unreachable', 'unauthorized', 'invalid_invitation', 'own_invitation', 'invitation_expired', 'invitation_used', 'invalid_settings', 'package_too_large', 'document_not_found', 'note_changed', 'listener_unavailable', 'untrusted_device', 'already_sending', 'receiver_unavailable', 'certificate_missing', 'invalid_package', 'request_failed'];
  return label(known.includes(code) ? code : 'request_failed');
}
function button(name: string, action: () => void): HTMLButtonElement {
  const b = document.createElement('button');b.type = 'button';b.textContent = label(name);b.onclick = action;return b;
}
function text(parent: HTMLElement, value: string, tag = 'p'): HTMLElement {
  const node = document.createElement(tag);node.textContent = value;if (tag === 'strong') node.title = value;parent.append(node);return node;
}
function field(parent: HTMLElement, name: string, value: string, multiline = false): HTMLInputElement | HTMLTextAreaElement {
  const wrapper = document.createElement('label');wrapper.className = 'exchange-field';wrapper.append(document.createTextNode(label(name)));
  const input = document.createElement(multiline ? 'textarea' : 'input');input.value = value;input.spellcheck = false;wrapper.append(input);parent.append(wrapper);return input;
}
const time = (value: string) => {
  const date = new Date(value);return Number.isFinite(date.getTime()) ? new Intl.DateTimeFormat(uiLocale, { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }).format(date) : '';
};
export async function manageExchange(request: Request, start: 'inbox' | 'contacts' = 'inbox'): Promise<void> {
  await dialog(label('manage'), (body, actions, finish, error) => {
    body.className = 'exchange-panel';
    const summary = text(body, label('loading'));summary.className = 'exchange-connection';
    const tabs = document.createElement('div');tabs.className = 'exchange-tabs';tabs.setAttribute('role', 'tablist');tabs.setAttribute('aria-label', label('manage'));
    const inbox = document.createElement('section'), outbox = document.createElement('section'), devices = document.createElement('section');
    const panels = [inbox, outbox, devices];
    const tabButtons = ['inbox', 'outbox', 'contacts'].map((name, index) => {
      const tab = button('tab-' + name, () => selectTab(index));tab.id = 'exchange-tab-' + name;tab.dataset.exchangeTab = name;tab.setAttribute('role', 'tab');
      panels[index].id = 'exchange-panel-' + name;panels[index].setAttribute('role', 'tabpanel');panels[index].setAttribute('aria-labelledby', tab.id);tab.setAttribute('aria-controls', panels[index].id);
      tab.onkeydown = event => {
        const next = event.key === 'ArrowRight' ? (index + 1) % 3 : event.key === 'ArrowLeft' ? (index + 2) % 3 : event.key === 'Home' ? 0 : event.key === 'End' ? 2 : -1;
        if (next >= 0) { event.preventDefault();selectTab(next);tabButtons[next].focus(); }
      };
      tabs.append(tab);return tab;
    });
    function selectTab(index: number) { panels.forEach((panel, i) => { panel.hidden = i !== index;tabButtons[i].setAttribute('aria-selected', String(i === index));tabButtons[i].tabIndex = i === index ? 0 : -1; }); }
    body.append(tabs, ...panels);selectTab(start === 'contacts' ? 2 : 0);
    const contacts = document.createElement('div'), pairing = document.createElement('section'), device = document.createElement('details');
    device.className = 'exchange-settings';const settingsTitle = document.createElement('summary');settingsTitle.textContent = label('connection-settings');device.append(settingsTitle);
    devices.append(contacts, pairing, device);
    let pending = false, disposed = false, last = '';
    const run = async (control: HTMLButtonElement, action: () => Promise<void>) => {
      if (pending) return;pending = true;control.disabled = true;error('');
      try { await action();await refresh(true); } catch (e) { error(e instanceof Error ? e.message : String(e)); }
      finally { pending = false;control.disabled = false; }
    };
    const renderLists = (state: any) => {
      const serialized = JSON.stringify([state.contacts, state.inbox, state.outbox]);if (serialized === last) return;last = serialized;
      inbox.replaceChildren();outbox.replaceChildren();contacts.replaceChildren();
      const counts = [state.inbox?.length || 0, state.outbox?.length || 0, state.contacts?.length || 0];
      ['inbox', 'outbox', 'contacts'].forEach((name, i) => { tabButtons[i].textContent = label('tab-' + name) + ' (' + counts[i] + ')'; });
      for (const contact of state.contacts || []) {
        const row = document.createElement('div');row.className = 'exchange-contact';text(row, contact.name, 'strong');text(row, label('paired-device'), 'small');contacts.append(row);
      }
      if (!state.contacts?.length) text(contacts, label('no-contacts')).className = 'exchange-empty';
      for (const item of [...(state.inbox || [])].reverse()) {
        const row = document.createElement('div');row.className = 'exchange-item';
        const info = document.createElement('div');info.className = 'exchange-item-info';
        text(info, item.title || label('note'), 'strong');const sender = state.contacts?.find((c: any) => c.id === item.sender);text(info, [sender?.name, time(item.receivedUtc)].filter(Boolean).join(' · '), 'small');row.append(info);
        const open = button('open', () => { void run(open, async () => { await request('/sticky/open', { id: item.noteId }); }); });row.append(open);inbox.append(row);
      }
      if (!state.inbox?.length) text(inbox, label('empty-inbox')).className = 'exchange-empty';
      for (const item of [...(state.outbox || [])].reverse()) {
        const row = document.createElement('div');row.className = 'exchange-item';
        const info = document.createElement('div');info.className = 'exchange-item-info';text(info, item.title || label('note'), 'strong');
        const contact = state.contacts?.find((c: any) => c.id === item.contact);
        if (contact?.name) text(info, contact.name, 'small');
        const stateName = ['queued', 'sending', 'delivered', 'cancelled'].includes(item.status) ? item.status : 'queued';
        const badge = text(info, label(stateName), 'span');badge.className = 'exchange-status exchange-status-' + stateName;
        if (item.error && item.status === 'queued') text(info, exchangeError(item.error), 'small');row.append(info);
        if (item.status === 'queued') {
          const cancel = button('cancel', () => { void run(cancel, async () => { await request('/sticky/exchange/cancel', { transferId: item.id }); }); });row.append(cancel);
        }
        outbox.append(row);
      }
      if (!state.outbox?.length) text(outbox, label('empty-outbox')).className = 'exchange-empty';
    };
    let initialized = false, listenerToggle: HTMLButtonElement | undefined, discoveryInfo: HTMLElement | undefined;
    const refresh = async (force = false) => {
      if (disposed || (pending && !force)) return;
      const state = await request('/sticky/exchange/state');if (disposed) return;
      summary.textContent = label(state.enabled ? 'enabled-short' : 'disabled-short');summary.title = label(state.enabled ? 'enabled' : 'disabled');summary.classList.toggle('exchange-connected', state.enabled === true);if (listenerToggle) listenerToggle.textContent = label(state.enabled ? 'disable' : 'enable');
      if (!initialized) {
        initialized = true;if (!state.contacts?.length) selectTab(2);const name = field(device, 'device-name', state.name), host = field(device, 'address', state.host);
        const save = button('save-settings', () => { void run(save, async () => { await request('/sticky/exchange/configure', { name: name.value.trim(), host: host.value.trim() }); }); });
        const toggle = button(state.enabled ? 'disable' : 'enable', () => { void run(toggle, async () => { const now = await request('/sticky/exchange/state');await request('/sticky/exchange/enable', { enabled: now.enabled ? '0' : '1' });toggle.textContent = label(now.enabled ? 'enable' : 'disable'); }); });listenerToggle = toggle;device.append(save, toggle);discoveryInfo = text(device, '');
        text(pairing, label('add-device'), 'h4');text(pairing, label('pairing-short'));
        const mode = document.createElement('div');mode.className = 'exchange-pair-modes';
        const share = document.createElement('div'), redeem = document.createElement('div');pairing.append(mode, share, redeem);redeem.hidden = true;
        const shareMode = button('share-code', () => switchMode(false)), redeemMode = button('redeem-code', () => switchMode(true));mode.append(shareMode, redeemMode);
        const switchMode = (incoming: boolean) => { share.hidden = incoming;redeem.hidden = !incoming;shareMode.setAttribute('aria-pressed', String(!incoming));redeemMode.setAttribute('aria-pressed', String(incoming)); };switchMode(false);
        const outgoing = field(share, 'outgoing-code', '', true);outgoing.readOnly = true;outgoing.parentElement!.hidden = true;outgoing.dataset.exchangeCode = 'outgoing';const code = field(redeem, 'invitation', '', true);code.dataset.exchangeCode = 'incoming';code.setAttribute('autocomplete', 'off');
        const invite = button('create-code', () => { void run(invite, async () => { await request('/sticky/exchange/configure', { name: name.value.trim(), host: host.value.trim() });const result = await request('/sticky/exchange/invitation', {});const actual = await request('/sticky/exchange/state');host.value = actual.host;outgoing.value = result.code;outgoing.parentElement!.hidden = false;copy.hidden = false;outgoing.focus();outgoing.select(); }); });
        const connect = button('connect', () => { void run(connect, async () => { if (code.value.trim() && code.value.trim() === outgoing.value.trim()) throw new Error(label('own_invitation'));await request('/sticky/exchange/configure', { name: name.value.trim(), host: host.value.trim() });await request('/sticky/exchange/connect', { code: code.value.trim() });code.value = '';pairingNotice.textContent = label('paired'); }); });outgoing.parentElement!.after(invite);code.parentElement!.after(connect);
        const copy = button('copy-code', () => { void run(copy, async () => {
          try { await navigator.clipboard.writeText(outgoing.value); } catch { outgoing.focus();outgoing.select();if (!document.execCommand('copy')) throw new Error(label('copy-manually')); }
          pairingNotice.textContent = label('code-copied');
        }); });copy.hidden = true;share.append(copy);
        const pairingNotice = text(pairing, '', 'p');pairingNotice.setAttribute('role', 'status');
        text(share, label('code-help'));text(redeem, label('redeem-help'));
        const help = document.createElement('details');const caption = document.createElement('summary');caption.textContent = label('how-it-works');help.append(caption);text(help, label('pairing-help'));pairing.append(help);
      }
      if (discoveryInfo) { discoveryInfo.hidden = typeof state.discoveryEnabled !== 'boolean';discoveryInfo.textContent = label(!state.enabled ? 'discovery-off' : state.discoveryEnabled ? 'discovery-on' : 'discovery-unavailable'); }
      renderLists(state);
    };
    actions.append(button('close', finish));void refresh().catch(e => error(e.message));const timer = setInterval(() => { void refresh().catch(e => { if (!disposed) error(e.message); }); }, 2500);
    return () => { disposed = true;clearInterval(timer); };
  });
}
export async function sendDesktopNote(options: { request: Request; expanded: (action: () => Promise<void>) => Promise<void>; prepare: () => Promise<boolean>; feedback: (message: string) => void }): Promise<void> {
  await options.expanded(async () => {
    await dialog(label('send'), (body, actions, finish, error) => {
      body.className = 'exchange-panel exchange-send';text(body, label('send-help'));text(body, label('offline-help')).className = 'exchange-footnote';
      const recipientLabel = document.createElement('label');recipientLabel.className = 'exchange-field';recipientLabel.append(document.createTextNode(label('recipient')));const recipient = document.createElement('select');recipientLabel.append(recipient);body.append(recipientLabel);
      const files = document.createElement('section');body.append(files);let disposed = false, pending = false;
      const send = button('send', () => {
        if (pending || !recipient.value) return;pending = true;send.disabled = true;cancel.disabled = true;contacts.disabled = true;
        void (async () => {
          try {
            if (!await options.prepare()) throw new Error(label('save-first'));
            const documents = Array.from(files.querySelectorAll<HTMLInputElement>('input:checked')).map(input => input.value).join(',');
            await options.request('/sticky/exchange/send', { contact: recipient.value, documents });options.feedback(label('queued-message'));finish();
          } catch (e) { error(e.message); }
          finally { pending = false;send.disabled = !recipient.value;cancel.disabled = false;contacts.disabled = false; }
        })();
      });send.disabled = true;send.classList.add('exchange-primary');
      const cancel = button('back', finish);
      const loadContacts = async () => {
        const state = await options.request('/sticky/exchange/state');if (disposed) return;recipient.replaceChildren();
        for (const contact of state.contacts || []) { const option = document.createElement('option');option.value = contact.id;option.textContent = contact.name;recipient.append(option); }
        if (!recipient.options.length) { const option = document.createElement('option');option.value = '';option.textContent = label('no-contacts');recipient.append(option); }
        send.disabled = !recipient.value;
      };
      const contacts = button('manage-devices', () => { void manageExchange(options.request, 'contacts').then(loadContacts).catch(e => error(e.message)); });actions.append(contacts, cancel, send);
      void loadContacts().catch(e => error(e.message));
      void options.request('/sticky/files').then(result => {
        if (disposed) return;
        text(files, label('documents'), 'h4');
        text(files, label(result.files?.length ? 'documents-help' : 'no-documents'));
        for (const file of result.files || []) {
          const row = document.createElement('label');row.className = 'exchange-document';const input = document.createElement('input');input.type = 'checkbox';input.value = file.id;input.disabled = file.local !== true;const name = document.createElement('span');name.textContent = file.name;name.title = file.name;row.append(input, name);if (file.local !== true) { input.title = label('document-unavailable');text(row, label('document-unavailable'), 'small'); }files.append(row);
        }
      }).catch(e => error(e.message));
      return () => { disposed = true; };
    });
  });
}
