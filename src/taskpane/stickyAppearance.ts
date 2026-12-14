import { uiText } from "../i18n";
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
    await dialog(uiText("stickyNotes.deckkraft-ghostmode"), (body, actions, finish, error) => {
      const label = document.createElement('label');label.className = 'sticky-policy-field';
      const caption = document.createElement('span');caption.textContent = uiText("stickyAppearance.deckkraft");
      const opacity = document.createElement('select');opacity.dataset.appearance = 'opacity';
      for (let value = 100; value >= 10; value -= 10) {
        const item = document.createElement('option');item.value = String(value);item.textContent = value + ' %';opacity.append(item);
      }
      opacity.value = String(state.opacity ?? 100);label.append(caption, opacity);
      const ghostLabel = document.createElement('label');ghostLabel.className = 'sticky-window-check';
      const ghost = document.createElement('input');ghost.type = 'checkbox';ghost.checked = state.ghost === true;ghost.dataset.appearance = 'ghost';
      ghostLabel.append(ghost, document.createTextNode(uiText("stickyAppearance.ghostmode-mausklicks-durchlassen")));
      const help = document.createElement('p');help.className = 'sticky-policy-hint';
      help.textContent = uiText("stickyAppearance.zuruckholen-im-menuicon-unter-haftnotizen-die-mit");
      body.append(label, ghostLabel, help);
      const cancel = document.createElement('button');cancel.type = 'button';cancel.textContent = uiText("stickyAppearance.abbrechen");cancel.onclick = finish;
      const save = document.createElement('button');save.type = 'button';save.textContent = uiText("stickyAppearance.ubernehmen");
      save.onclick = async () => {
        save.disabled = cancel.disabled = true;
        try {
          if (!await options.flush()) throw Error(uiText("stickyAppearance.bitte-zuerst-den-speicherfehler-beheben"));
          chosen = { opacity: Number(opacity.value), ghost: ghost.checked };finish();
        } catch (e) { error(e.message); } finally { save.disabled = cancel.disabled = false; }
      };
      actions.append(cancel, save);
    });
  });
  // Restore a temporarily enlarged/folded window before making it click-through.
  if (chosen) await options.request('/sticky/options', { opacity: String(chosen.opacity), ghost: chosen.ghost ? '1' : '0' });
}
