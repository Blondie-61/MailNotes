/** Recover a host activation click only when its normal browser click is missing. */
const installedDocuments = new WeakSet<Document>();

export function installFocusClickRecovery(
  root: Document,
  diagnostic: (phase: string, button: HTMLButtonElement) => void = () => {}
): void {
  const view = root.defaultView;
  if (!view || installedDocuments.has(root)) return;
  installedDocuments.add(root);

  type Pending = {
    button: HTMLButtonElement;
    pointerId: number;
    x: number;
    y: number;
    released: boolean;
    ctrlKey: boolean; altKey: boolean; shiftKey: boolean; metaKey: boolean;
    timer?: number;
  };
  let pending: Pending | null = null;
  let recovered: { button: HTMLButtonElement; at: number } | null = null;

  const buttonFor = (event: Event): HTMLButtonElement | null =>
    (event.target as Element | null)?.closest?.<HTMLButtonElement>("button") ?? null;
  const enabled = (button: HTMLButtonElement): boolean =>
    button.isConnected && !button.hidden && !button.matches(":disabled");
  const clearPending = () => {
    if (pending?.timer !== undefined) view.clearTimeout(pending.timer);
    pending = null;
  };

  root.addEventListener("pointerdown", event => {
    clearPending();
    recovered = null; // A new physical press must always remain a new action.
    if (event.button !== 0 || event.pointerType !== "mouse" || event.defaultPrevented || root.hasFocus()) return;
    const button = buttonFor(event);
    if (!button || !enabled(button)) return;
    pending = { button, pointerId: event.pointerId, x: event.clientX, y: event.clientY, released: false, ctrlKey: event.ctrlKey, altKey: event.altKey, shiftKey: event.shiftKey, metaKey: event.metaKey };
    diagnostic("unfocused pointerdown", button);
  }, true);

  const release = (event: MouseEvent, pointerId?: number) => {
    const press = pending;
    if (!press || press.released || event.button !== 0 ||
        (pointerId !== undefined && pointerId !== press.pointerId)) return;
    const rect = press.button.getBoundingClientRect();
    if (!enabled(press.button) || event.defaultPrevented ||
        Math.hypot(event.clientX - press.x, event.clientY - press.y) > 8 ||
        event.clientX < rect.left || event.clientX > rect.right ||
        event.clientY < rect.top || event.clientY > rect.bottom) {
      clearPending();
      return;
    }
    press.released = true;
    // Native click normally follows pointerup/mouseup in the same turn.
    // Let that click win; supply a click only if the host dropped it.
    press.timer = view.setTimeout(() => {
      if (pending !== press) return;
      pending = null;
      if (!enabled(press.button) || root.hidden) return;
      recovered = { button: press.button, at: view.performance.now() };
      diagnostic("recovered click", press.button);
      press.button.focus({ preventScroll: true });
      press.button.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view,
        ctrlKey: press.ctrlKey, altKey: press.altKey, shiftKey: press.shiftKey, metaKey: press.metaKey }));
    }, 0);
  };
  root.addEventListener("pointerup", event => release(event, event.pointerId), true);
  root.addEventListener("mouseup", event => release(event), true);
  root.addEventListener("pointercancel", clearPending, true);
  view.addEventListener("blur", clearPending);

  root.addEventListener("click", event => {
    const button = buttonFor(event);
    if (pending && button === pending.button) clearPending();
    // A delayed native mouse click must not repeat the recovered action.
    // Keyboard/programmatic clicks (detail=0) and a new press stay untouched.
    if (recovered && button === recovered.button && event.detail > 0 &&
        view.performance.now() - recovered.at < 1000) {
      diagnostic("suppressed delayed click", recovered.button);
      recovered = null;
      event.preventDefault();
      event.stopImmediatePropagation();
    }
  }, true);
}
