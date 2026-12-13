import { uiText, uiLocale } from "../i18n";
import { buildWindowPicker } from './stickyWindowPicker';
type RequestPolicy = (path: string, values?: Record<string, string>, method?: string) => Promise<any>;
const snoozeLabel = (minutes: number) => minutes >= 60 && minutes % 60 === 0 ? uiText("stickyPolicies.snooze-hours", { count: minutes / 60 })
  : uiText("stickyPolicies.snooze-minutes", { count: minutes });
function icon(paths: string) { return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + paths + '</svg>'; }
const contextIcon = icon('<rect x="3" y="4" width="18" height="14" rx="2"/><path d="M8 22h8M12 18v4M8 9h8M8 13h5"/>');
const reminderIcon = icon('<circle cx="12" cy="12" r="8"/><path d="M12 7v5l3 2M5 3 2 6M19 3l3 3"/>');
function localDate(value: string) {
  const date = value ? new Date(value) : new Date(Date.now() + 5 * 60000);
  return new Date(date.getTime() - date.getTimezoneOffset() * 60000).toISOString().slice(0, 16);
}
export function dialog(title: string, build: (body: HTMLDivElement, actions: HTMLDivElement, finish: () => void, error: (message: string) => void) => void | (() => void)): Promise<void> {
  return new Promise(resolve => {
    const modal = document.createElement('dialog');modal.className = 'sticky-policy-dialog';
    const heading = document.createElement('h3');heading.textContent = title;
    const body = document.createElement('div'), status = document.createElement('div'), actions = document.createElement('div');
    status.className = 'sticky-policy-error';status.hidden = true;status.setAttribute('role', 'status');actions.className = 'sticky-policy-actions';
    let cleanup: void | (() => void);let done = false;const finish = () => { if (done) return;done = true;if (cleanup) cleanup();modal.close();modal.remove();resolve(); };
    cleanup = build(body, actions, finish, message => { status.textContent = message;status.hidden = !message; });
    modal.append(heading, body, status, actions);modal.addEventListener('cancel', event => { event.preventDefault();if (!modal.querySelector('button:disabled')) finish(); });
    document.body.appendChild(modal);if (modal.querySelector('.sticky-window-list')) modal.classList.add('sticky-window-dialog');modal.showModal();(modal.querySelector('input, select, button') as HTMLElement)?.focus();
  });
}
function button(text: string, action: () => void) { const result = document.createElement('button');result.type = 'button';result.textContent = text;result.onclick = action;return result; }
function field(label: string, control: HTMLElement) { const row = document.createElement('label');row.className = 'sticky-policy-field';const text = document.createElement('span');text.textContent = label;row.append(text, control);return row; }
export async function editStickyPolicy(kind: 'context' | 'reminder', request: RequestPolicy, noteId?: string, saved?: (policy: any) => void): Promise<void> {
  const identity = noteId ? { noteId } : {};
  const state = await request('/sticky/policy', identity, 'GET');
  if (kind === 'context') {
    await dialog(uiText("stickyPolicies.fensterzuordnung"), (body, actions, finish, error) => buildWindowPicker(body, actions, finish, error, request, identity, state.context || {}, saved));
  } else {
    let busy = false;
    await dialog(uiText("stickyPolicies.erinnerung"), (body, actions, finish, error) => {
      const date = document.createElement('input');date.type = 'datetime-local';date.value = localDate(state.reminderUtc || '');date.dataset.policy = 'date';
      const caption = document.createElement('p');caption.textContent = uiText("stickyPolicies.schlummern-ab-jetzt");
      const presets = document.createElement('div');presets.className = 'sticky-snooze-presets';
      const submit = async (values: Record<string, string>) => {
        if (busy) return;busy = true;modalButtons(true);
        try { const result = await request('/sticky/reminder', { ...identity, expected: state.reminderUtc || '', ...values });saved?.(result);finish(); }
        catch (e) { error(e.message); } finally { busy = false;modalButtons(false); }
      };
      const modalButtons = (disabled: boolean) => { for (const b of Array.from(body.parentElement?.querySelectorAll('button') || [])) (b as HTMLButtonElement).disabled = disabled; };
      for (const minutes of state.snoozeMinutes || [5, 15, 30, 60, 120, 300, 480, 1440]) {
        const choice = button(snoozeLabel(minutes), () => { void submit({ minutes: String(minutes) }); });choice.dataset.snooze = String(minutes);presets.append(choice);
      }
      body.append(field(uiText("stickyPolicies.datum-und-uhrzeit"), date), caption, presets);
      const save = button(uiText("stickyPolicies.speichern"), () => {
        const parsed = new Date(date.value);if (!date.value || !Number.isFinite(parsed.getTime())) { error(uiText("stickyPolicies.bitte-datum-und-uhrzeit-angeben"));return; }
        void submit({ reminderUtc: parsed.toISOString() });
      });
      actions.append(button(uiText("stickyPolicies.abbrechen"), finish));
      if (state.reminderUtc) actions.append(button(uiText("stickyPolicies.entfernen"), () => { void submit({ reminderUtc: '' }); }));
      actions.append(save);
      date.addEventListener('keydown', event => { if (event.key === 'Enter') { event.preventDefault();save.click(); } });
    });
  }
}
let updateLivePolicy: ((state: any) => void) | null = null;
export function refreshStickyPolicies(state: any) { if (state?.policy) updateLivePolicy?.(state.policy); }
export function setupStickyPolicies(options: {
  request: RequestPolicy; button: (label: string, action: () => Promise<void>, hint?: string) => HTMLButtonElement;
  expanded: (action: () => Promise<void>) => Promise<void>; status: (message: string) => void; initial: any;
}): HTMLButtonElement[] {
  let policy = options.initial || {}, open = false;
  const launch = async (kind: 'context' | 'reminder') => {
    if (open) return;open = true;
    try { await options.expanded(() => editStickyPolicy(kind, options.request, undefined, state => { policy = state;paint(); })); }
    catch (error) { options.status(error.message); } finally { open = false; }
  };
  const context = options.button('', () => launch('context'), uiText("stickyPolicies.fensterzuordnung"));context.classList.add('sticky-icon-button');context.innerHTML = contextIcon;
  const reminder = options.button('', () => launch('reminder'), uiText("stickyPolicies.erinnerung"));reminder.classList.add('sticky-icon-button', 'sticky-policy-clock');reminder.innerHTML = reminderIcon;
  const status = document.createElement('button');status.type = 'button';status.className = 'sticky-policy-status';status.onclick = () => { void launch('reminder'); };
  document.querySelector('#note-card .note-title-row')?.after(status);
  function paint() {
    const attached = policy.context?.enabled === true, target = Date.parse(policy.reminderUtc || ''), exists = Number.isFinite(target), due = exists && target <= Date.now();
    context.setAttribute('aria-pressed', String(attached));context.title = attached ? uiText("stickyPolicies.fensterzuordnung-andern") : uiText("stickyPolicies.an-ein-fenster-koppeln");context.setAttribute('aria-label', context.title);
    reminder.setAttribute('aria-pressed', String(exists));reminder.classList.toggle('scheduled', exists && !due);reminder.classList.toggle('due', due);
    reminder.title = due ? uiText("stickyPolicies.erinnerung-fallig-schlummern-oder-andern") : exists ? uiText("stickyPolicies.erinnerung-andern") : uiText("stickyPolicies.erinnerung-einstellen");reminder.setAttribute('aria-label', reminder.title);
    status.hidden = !exists;status.classList.toggle('due', due);status.textContent = exists ? uiText("stickyPolicies.reminder-time", { date: new Intl.DateTimeFormat(uiLocale, { day: 'numeric', month: 'numeric', year: 'numeric', hour: '2-digit', minute: '2-digit' }).format(new Date(target)) }) : '';status.title = exists ? status.textContent + ' – ' + reminder.title : reminder.title;
  }
  updateLivePolicy = state => { policy = state;paint(); };paint();return [context, reminder];
}
export async function manageStickyPolicy(request: RequestPolicy, noteId: string, saved: () => void): Promise<void> {
  let selected: 'context' | 'reminder' | null = null;
  await dialog(uiText("stickyPolicies.haftnotiz-einstellen"), (_body, actions, finish) => {
    actions.append(button(uiText("stickyPolicies.fensterzuordnung"), () => { selected = 'context';finish(); }), button(uiText("stickyPolicies.erinnerung"), () => { selected = 'reminder';finish(); }), button(uiText("stickyPolicies.schliessen"), finish));
  });
  if (selected) await editStickyPolicy(selected, request, noteId, () => saved());
}
