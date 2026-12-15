import { uiText } from '../i18n';
import { dialog } from './stickyPolicies';
import { nativeEditorRequest, nativeStickyId, nativeEditorInitialState, setNativeEditorFeedback } from './nativeEditorBridge';

export const stickyLinkIcon = '<path d="M6 13V3h9l4 4v14h-7M14 3v5h5M9 11h6"/><path d="M3 21v-3a3 3 0 0 1 3-3h4m-3-3 3 3-3 3"/>';
export function isStickyLink(value: string): boolean { return /^mailnotes-sticky:/i.test(value); }
export function validStickyLink(value: string): boolean {
  return /^mailnotes-sticky:[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(value);
}
export function paintStickyLinkLabel(target: HTMLElement, title: string): void {
  const icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  icon.setAttribute('viewBox', '0 0 24 24');icon.setAttribute('fill', 'none');icon.setAttribute('stroke', 'currentColor');
  icon.setAttribute('stroke-width', '1.7');icon.setAttribute('stroke-linecap', 'round');icon.setAttribute('stroke-linejoin', 'round');
  icon.setAttribute('aria-hidden', 'true');icon.classList.add('note-link-icon');icon.innerHTML = stickyLinkIcon;
  target.replaceChildren(icon, document.createTextNode(title));
}
export async function resolveStickyLink(url: string): Promise<any> {
  if (!nativeStickyId || !validStickyLink(url)) throw new Error(uiText('stickyLinks.desktop-only'));
  return nativeEditorRequest('/editor/note-link/resolve', { url });
}
export async function openStickyLink(url: string): Promise<void> {
  try {
    if (!nativeStickyId || !validStickyLink(url)) throw new Error(uiText('stickyLinks.desktop-only'));
    await nativeEditorRequest('/editor/note-link/open', { url });
    setNativeEditorFeedback('', false);
  } catch (error) { setNativeEditorFeedback(error instanceof Error ? error.message : String(error)); }
}
export async function editStickyLinks(options: {
  expanded: (action: () => Promise<void>) => Promise<void>;
  prepare: () => Promise<boolean>;
  insert: () => Promise<void>;
}): Promise<void> {
  await options.expanded(async () => {
    await dialog(uiText('stickyLinks.actions'), (body, actions, finish, error) => {
      const choices = document.createElement('div');choices.className = 'sticky-link-choices';
      const choice = (label: string, name: string, action: () => Promise<void>) => {
        const b = document.createElement('button');b.type = 'button';b.textContent = label;b.dataset.noteLinkAction = name;
        b.onclick = async () => {
          for (const control of Array.from(body.parentElement?.querySelectorAll('button') || [])) (control as HTMLButtonElement).disabled = true;
          try { if (!await options.prepare()) throw new Error(uiText('stickyNotes.bitte-zuerst-den-speicherfehler-beheben'));await action();finish(); }
          catch (e) { error(e instanceof Error ? e.message : String(e)); }
          finally { for (const control of Array.from(body.parentElement?.querySelectorAll('button') || [])) (control as HTMLButtonElement).disabled = false; }
        };
        choices.append(b);
      };
      choice(uiText('stickyLinks.remember'), 'remember', async () => {
        await nativeEditorRequest('/editor/note-link/remember', {});
        setNativeEditorFeedback(uiText('stickyLinks.remembered'), true);
      });
      choice(uiText('stickyLinks.insert'), 'insert', options.insert);
      body.append(choices);
      const close = document.createElement('button');close.type = 'button';close.textContent = uiText('stickyPolicies.abbrechen');close.onclick = finish;actions.append(close);
    });
  });
}

let renderedBacklinksRevision: number | undefined;
let backlinksBusy = false;
export async function refreshStickyBacklinks(
  copyButton: (url: string, label: string) => HTMLButtonElement,
  revision?: number, force = false
): Promise<void> {
  if (!nativeStickyId || nativeEditorInitialState?.supportsNoteBacklinks !== true || backlinksBusy) return;
  if (!force && revision !== undefined && revision === renderedBacklinksRevision) return;
  const section = document.getElementById('backlinks-section'), list = document.getElementById('backlinks-list');
  if (!section || !list) return;
  backlinksBusy = true;
  try {
    const result = await nativeEditorRequest('/editor/note-link/backlinks');
    const items = (Array.isArray(result.items) ? result.items : []).filter(item =>
      typeof item.url === 'string' && validStickyLink(item.url) && typeof item.title === 'string');
    const fragment = document.createDocumentFragment();
    for (const item of items) {
      const row = document.createElement('div');row.className = 'link-row backlink-row';
      const open = document.createElement('a');open.className = 'link-open';open.href = item.url;
      open.title = item.title || uiText('stickyLinks.linked-note');
      const title = document.createElement('span');title.className = 'link-title';
      paintStickyLinkLabel(title, open.title);open.append(title);
      open.onclick = event => { event.preventDefault();void openStickyLink(item.url); };
      const actions = document.createElement('div');actions.className = 'link-actions';
      actions.append(copyButton(item.url, uiText('outlook.link-kopieren')));
      row.append(open, actions);fragment.append(row);
    }
    list.replaceChildren(fragment);
    const heading = section.querySelector<HTMLElement>('.backlinks-title');
    if (heading) heading.textContent = uiText('stickyLinks.backlinks', { count: items.length });
    section.hidden = items.length === 0;
    if (typeof result.revision === 'number') renderedBacklinksRevision = result.revision;
  } catch (error) {
    // Keep an existing list on transient agent failures instead of claiming no references.
    console.error('Desktop backlinks unavailable', error);
  } finally { backlinksBusy = false; }
}
