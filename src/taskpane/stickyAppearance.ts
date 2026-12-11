import { dialog } from './stickyPolicies';

type Appearance = { opacity: number; ghost: boolean };
export async function editStickyAppearance(options: {
  request: (path: string, values?: Record<string, string>) => Promise<any>;
  expanded: (action: () => Promise<void>) => Promise<void>;
  flush: () => Promise<boolean>;
}): Promise<void> {
  let chosen: Appearance | undefined;
  await options.expanded(async () => {
    const state = await options.request('/sticky/session');
    await dialog('Deckkraft & Ghostmode', (body, actions, finish, error) => {
      const label = document.createElement('label');label.className = 'sticky-policy-field';
      const caption = document.createElement('span');caption.textContent = 'Deckkraft';
      const opacity = document.createElement('select');opacity.dataset.appearance = 'opacity';
      for (let value = 100; value >= 10; value -= 10) {
        const item = document.createElement('option');item.value = String(value);item.textContent = value + ' %';opacity.append(item);
      }
      opacity.value = String(state.opacity ?? 100);label.append(caption, opacity);
      const ghostLabel = document.createElement('label');ghostLabel.className = 'sticky-window-check';
      const ghost = document.createElement('input');ghost.type = 'checkbox';ghost.checked = state.ghost === true;ghost.dataset.appearance = 'ghost';
      ghostLabel.append(ghost, document.createTextNode(' Ghostmode – Mausklicks durchlassen'));
      const help = document.createElement('p');help.className = 'sticky-policy-hint';
      help.textContent = 'Zurückholen: Im Menüicon unter „Haftnotizen“ die mit ◇ markierte Notiz auswählen. Die Deckkraft bleibt dabei erhalten.';
      body.append(label, ghostLabel, help);
      const cancel = document.createElement('button');cancel.type = 'button';cancel.textContent = 'Abbrechen';cancel.onclick = finish;
      const save = document.createElement('button');save.type = 'button';save.textContent = 'Übernehmen';
      save.onclick = async () => {
        save.disabled = cancel.disabled = true;
        try {
          if (!await options.flush()) throw Error('Bitte zuerst den Speicherfehler beheben.');
          chosen = { opacity: Number(opacity.value), ghost: ghost.checked };finish();
        } catch (e) { error(e.message); } finally { save.disabled = cancel.disabled = false; }
      };
      actions.append(cancel, save);
    });
  });
  // Restore a temporarily enlarged/folded window before making it click-through.
  if (chosen) await options.request('/sticky/options', { opacity: String(chosen.opacity), ghost: chosen.ghost ? '1' : '0' });
}
