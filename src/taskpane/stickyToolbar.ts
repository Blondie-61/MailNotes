import { uiText } from '../i18n';
import { readToolbarPreferences, toolbarPreferenceKey } from './stickyToolbarPreferences';

export function setupStickyToolbar(heading: HTMLElement, row: HTMLElement, options: {
  id: string;
  pinned?: boolean;
  save: (pinned: boolean) => Promise<void>;
  error: (message: string) => void;
}): void {
  const key = 'mailnotes-sticky-toolbar:' + options.id;
  let pinned = options.pinned ?? true;
  if (typeof options.pinned !== 'boolean') try { pinned = localStorage.getItem(key) !== 'auto'; } catch {}

  let hovered = false, suppressed = false, busy = false, timer: number | undefined;
  heading.classList.add('sticky-tools-heading');
  if (heading.tabIndex < 0) heading.tabIndex = 0;
  row.id = 'sticky-tools-' + options.id;

  const toggle = document.createElement('button');
  toggle.type = 'button';
  toggle.className = 'sticky-tools-toggle';
  toggle.innerHTML = '<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="m10 3-5 5 5 5z"/></svg>';
  row.prepend(toggle);
  const actions = new Map(Array.from(row.querySelectorAll<HTMLElement>('[data-sticky-action]'))
    .map(element => [element.dataset.stickyAction, element] as const));
  const closeAction = row.lastElementChild;
  const more = document.createElement('button');
  more.type = 'button';
  more.className = 'sticky-tools-more';
  more.textContent = '⋯';
  more.title = uiText('stickyToolbar.more');
  more.setAttribute('aria-label', more.title);
  more.setAttribute('aria-expanded', 'false');
  const morePanel = document.createElement('div');
  morePanel.className = 'sticky-tools-more-panel';
  morePanel.id = row.id + '-more';
  morePanel.setAttribute('role', 'group');
  morePanel.setAttribute('aria-label', more.title);
  morePanel.hidden = true;
  more.setAttribute('aria-controls', morePanel.id);
  heading.append(morePanel);
  more.onclick = () => {
    morePanel.hidden = !morePanel.hidden;
    more.setAttribute('aria-expanded', String(!morePanel.hidden));
    paint();
  };

  function closeMore() {
    morePanel.hidden = true;
    more.setAttribute('aria-expanded', 'false');
  }

  function applyPreferences() {
    closeMore();
    for (const { id, more: inMore } of readToolbarPreferences()) {
      const action = actions.get(id);
      if (!action) continue;
      if (pinned && inMore) morePanel.append(action);
      else row.insertBefore(action, more.parentElement === row ? more : closeAction);
    }
    if (morePanel.childElementCount) row.insertBefore(more, closeAction);
    else more.remove();
    paint();
  }


  const actionsHidden = () => row.dataset.actionsHidden === 'true';
  const paint = () => {
    const active = document.activeElement;
    const keyboardFocus = active?.matches(':focus-visible') && heading.contains(active) && active !== toggle;
    const working = !morePanel.hidden || (!actionsHidden() && Boolean(row.querySelector('[aria-busy=true], [role=menu]:not([hidden])')));
    const open = pinned || working || (!suppressed && (hovered || keyboardFocus));
    row.dataset.actionsHidden = String(!open);
    const label = uiText(pinned ? 'stickyToolbar.auto' : 'stickyToolbar.keep');
    if (toggle.title !== label) {
      toggle.title = label;
      toggle.setAttribute('aria-label', label);
    }
    toggle.setAttribute('aria-expanded', String(open));
    toggle.setAttribute('aria-pressed', String(pinned));

    heading.classList.toggle('sticky-tools-pinned', pinned);
    if (open && !pinned) {
      const actions = Array.from(row.children).filter(action => !action.hasAttribute('hidden') && getComputedStyle(action).display !== 'none');
      const gap = parseFloat(getComputedStyle(row).columnGap) || 0;
      const width = actions.reduce((sum, action) => sum + action.getBoundingClientRect().width, 0)
        + Math.max(0, actions.length - 1) * gap;
      heading.classList.toggle('sticky-tools-over-title', width + 70 > heading.clientWidth);
    } else {
      heading.classList.remove('sticky-tools-over-title');
    }
  };

  document.addEventListener('pointerdown', event => {
    const target = event.target as Node;
    if (!morePanel.hidden && !morePanel.contains(target) && !more.contains(target)) {
      closeMore();
      paint();
    }
  });

  let toggleHoverTimer: number | undefined;
  function cancelToggleHover() {
    clearTimeout(toggleHoverTimer);
    toggleHoverTimer = undefined;
  }
  function showOnHover(overToggle: boolean) {
    if (overToggle && !hovered && actionsHidden()) {
      // Give a direct click time to open the bar before the triangle moves.
      if (toggleHoverTimer === undefined) toggleHoverTimer = window.setTimeout(() => {
        toggleHoverTimer = undefined;
        hovered = true;
        paint();
      }, 160);
      return;
    }
    cancelToggleHover();
    hovered = true;
    paint();
  }
  heading.addEventListener('mouseenter', () => {
    clearTimeout(timer);
    suppressed = false;
    showOnHover(toggle.matches(':hover'));
  });
  heading.addEventListener('mouseover', event => {
    showOnHover(toggle.contains(event.target as Node));
  });
  heading.addEventListener('mouseleave', () => {
    cancelToggleHover();
    hovered = false;
    timer = window.setTimeout(paint, 180);
  });
  heading.addEventListener('focusin', paint);
  heading.addEventListener('focusout', () => { queueMicrotask(paint); });
  toggle.onclick = async () => {
    cancelToggleHover();
    if (busy) return;
    const before = pinned;
    busy = true;
    pinned = !pinned;
    suppressed = !pinned;
    applyPreferences();
    try {
      await options.save(pinned);
      try {
        localStorage.setItem(key, pinned ? 'open' : 'auto');
      } catch {}
    } catch (error) {
      pinned = before;
      suppressed = false;
      applyPreferences();
      options.error(error instanceof Error ? error.message : String(error));
    } finally { busy = false; paint(); }
  };
  heading.addEventListener('keydown', event => {
    if (event.defaultPrevented || (event.target as Element).closest('input, textarea, [contenteditable]')) return;
    if (event.key === 'ArrowDown' && (event.target === toggle || !row.contains(event.target as Node))) {
      event.preventDefault();
      suppressed = false;
      hovered = true;
      paint();
      row.querySelector<HTMLButtonElement>('button:not(.sticky-tools-toggle):not(:disabled):not([hidden])')?.focus();
    } else if (event.key === 'Escape' && !morePanel.hidden && !morePanel.querySelector('[role=menu]:not([hidden])')) {
      event.preventDefault();
      event.stopPropagation();
      closeMore();
      more.focus({ preventScroll: true });
      paint();
    } else if (event.key === 'Escape' && !pinned && !actionsHidden() && !row.querySelector('[role=menu]:not([hidden])')) {
      event.preventDefault();
      event.stopPropagation();
      suppressed = true;
      hovered = false;
      toggle.focus({ preventScroll: true });
      paint();
    }
  });
  new ResizeObserver(paint).observe(heading);
  new MutationObserver(paint).observe(row, { subtree: true, attributes: true, attributeFilter: ['aria-busy', 'hidden', 'style'] });
  window.addEventListener('storage', event => {
    if (event.key === toolbarPreferenceKey || event.key === null) applyPreferences();
  });
  applyPreferences();
}
