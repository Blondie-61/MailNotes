import { uiText } from '../i18n';
export function setupStickyToolbar(heading: HTMLElement, row: HTMLElement, options: {
  id: string; pinned?: boolean; save: (pinned: boolean) => Promise<void>; error: (message: string) => void;
}): HTMLButtonElement {
  const key = 'mailnotes-sticky-toolbar:' + options.id;
  let pinned = options.pinned === true, hovered = false, suppressed = false, busy = false, timer: number | undefined;
  if (typeof options.pinned !== 'boolean') try { pinned = localStorage.getItem(key) === 'open'; } catch {}
  heading.classList.add('sticky-tools-heading');row.id = 'sticky-tools-' + options.id;
  const toggle = document.createElement('button');toggle.type = 'button';toggle.className = 'sticky-tools-toggle';
  toggle.innerHTML = '<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="m6 3 5 5-5 5z"/></svg>';
  toggle.setAttribute('aria-controls', row.id);heading.append(toggle);
  const paint = () => {
    const focused = heading.contains(document.activeElement);
    const working = busy || (!row.hidden && Boolean(row.querySelector('button:disabled, [role=menu]:not([hidden])')));
    const open = pinned || working || (!suppressed && (hovered || focused));
    if (row.hidden !== !open) row.hidden = !open;toggle.setAttribute('aria-expanded', String(open));toggle.setAttribute('aria-pressed', String(pinned));
    toggle.title = uiText(pinned ? 'stickyToolbar.auto' : 'stickyToolbar.keep');toggle.setAttribute('aria-label', toggle.title);
    heading.classList.toggle('sticky-tools-pinned', pinned);
  };
  heading.addEventListener('mouseenter', () => { clearTimeout(timer);hovered = true;suppressed = false;paint(); });
  heading.addEventListener('mouseleave', () => { hovered = false;timer = window.setTimeout(paint, 180); });
  heading.addEventListener('focusin', paint);heading.addEventListener('focusout', () => { queueMicrotask(paint); });
  toggle.onclick = async () => {
    if (busy) return;
    const before = pinned;busy = true;pinned = !pinned;toggle.disabled = true;suppressed = !pinned;paint();
    try {
      await options.save(pinned);
      try { if (pinned) localStorage.setItem(key, 'open');else localStorage.removeItem(key); } catch {}
    } catch (error) { pinned = before;options.error(error.message || String(error)); }
    finally { busy = false;toggle.disabled = false;paint(); }
  };
  toggle.addEventListener('keydown', event => {
    if (event.key === 'ArrowDown') {
      event.preventDefault();suppressed = false;hovered = true;paint();row.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus();
    } else if (event.key === 'Escape' && !pinned) {
      event.preventDefault();event.stopPropagation();suppressed = true;hovered = false;toggle.focus();paint();
    }
  });
  row.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !pinned && !row.querySelector('[role=menu]:not([hidden])')) {
      event.preventDefault();event.stopPropagation();suppressed = true;hovered = false;toggle.focus();paint();
    }
  });
  new MutationObserver(paint).observe(row, { subtree: true, attributes: true, attributeFilter: ['disabled', 'hidden'] });
  paint();return toggle;
}
