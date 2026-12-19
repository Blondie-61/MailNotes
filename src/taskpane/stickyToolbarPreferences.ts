import { uiText } from '../i18n';

export const toolbarPreferenceKey = 'mailnotes-desktop-toolbar-preferences';

const labels = {
  pin: 'stickyNotes.immer-im-vordergrund',
  context: 'stickyPolicies.fensterzuordnung',
  reminder: 'stickyPolicies.erinnerung',
  file: 'stickyNotes.dateien-verknupfen',
  mail: 'stickyNotes.mail-offnen',
  links: 'stickyLinks.actions',
  send: 'exchange.send',
  appearance: 'stickyNotes.deckkraft-ghostmode',
  color: 'stickyNotes.hintergrundfarbe',
  lock: 'noteLock.bearbeitungssperre',
} as const;

export type ToolbarAction = keyof typeof labels;
const defaults = Object.keys(labels) as ToolbarAction[];
type Preference = { id: ToolbarAction; more: boolean };

export function readToolbarPreferences(): Preference[] {
  let stored: unknown;
  try { stored = JSON.parse(localStorage.getItem(toolbarPreferenceKey) || 'null'); } catch {}
  const result: Preference[] = [];
  if (Array.isArray(stored)) {
    for (const entry of stored) {
      if (!entry || !defaults.includes(entry.id) || result.some(item => item.id === entry.id)) continue;
      result.push({ id: entry.id, more: entry.more === true });
    }
  }
  for (const id of defaults) {
    if (!result.some(item => item.id === id)) result.push({ id, more: false });
  }
  return result;
}

export function openToolbarPreferences(): void {
  if (document.querySelector('.sticky-toolbar-preferences[open]')) return;
  let preferences = readToolbarPreferences();
  const dialog = document.createElement('dialog');
  dialog.className = 'sticky-toolbar-preferences';
  const heading = document.createElement('h2');
  heading.id = 'sticky-toolbar-preferences-title';
  heading.textContent = uiText('stickyToolbar.settings');
  dialog.setAttribute('aria-labelledby', heading.id);
  const description = document.createElement('p');
  description.textContent = uiText('stickyToolbar.settings-help');
  const list = document.createElement('ol');
  const footer = document.createElement('div');
  footer.className = 'sticky-toolbar-preference-actions';
  const status = document.createElement('div');
  status.setAttribute('role', 'alert');

  function button(label: string, action: () => void): HTMLButtonElement {
    const element = document.createElement('button');
    element.type = 'button';
    element.textContent = label;
    element.onclick = action;
    return element;
  }

  function render(): void {
    list.replaceChildren(...preferences.map((item, index) => {
      const row = document.createElement('li');
      const name = uiText(labels[item.id]);
      const label = document.createElement('span');
      label.textContent = name;
      const more = document.createElement('label');
      const check = document.createElement('input');
      check.type = 'checkbox';
      check.checked = item.more;
      check.setAttribute('aria-label', uiText('stickyToolbar.move-to-more', { name }));
      check.onchange = () => { item.more = check.checked; };
      more.append(check, uiText('stickyToolbar.more'));
      const move = (offset: number) => {
        const target = index + offset;
        [preferences[index], preferences[target]] = [preferences[target], preferences[index]];
        render();
        const buttons = list.children[target].querySelectorAll<HTMLButtonElement>('button');
        const preferred = buttons[offset < 0 ? 0 : 1];
        (preferred.disabled ? buttons[offset < 0 ? 1 : 0] : preferred).focus();
      };
      const up = button('↑', () => move(-1));
      const down = button('↓', () => move(1));
      up.setAttribute('aria-label', uiText('stickyToolbar.move-up', { name }));
      down.setAttribute('aria-label', uiText('stickyToolbar.move-down', { name }));
      up.disabled = index === 0;
      down.disabled = index === preferences.length - 1;
      row.append(label, more, up, down);
      return row;
    }));
  }

  footer.append(
    button(uiText('stickyToolbar.reset'), () => {
      preferences = defaults.map(id => ({ id, more: false }));
      render();
    }),
    button(uiText('stickyPolicies.abbrechen'), () => dialog.close()),
    button(uiText('stickyPolicies.speichern'), () => {
      try { localStorage.setItem(toolbarPreferenceKey, JSON.stringify(preferences)); }
      catch { status.textContent = uiText('stickyToolbar.save-error'); return; }
      dialog.close();
    }),
  );
  const content = document.createElement('div');
  content.className = 'sticky-toolbar-preference-content';
  content.append(heading, description, list, status);
  dialog.append(content, footer);
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog);
  render();
  dialog.showModal();
}
