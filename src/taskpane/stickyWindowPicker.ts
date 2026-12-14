import { uiText } from "../i18n";
type RequestPolicy = (path: string, values?: Record<string, string>, method?: string) => Promise<any>;
type Target = { appId: string; appName: string; title: string; path: string; windowId: string; titleMatch?: string };
const key = (t: Target) => JSON.stringify([t.appId, t.path || '', t.path ? '' : t.title || '', t.path || t.title ? '' : t.windowId || '', t.titleMatch || 'exact']);
const target = (item: any, names: Map<string, string>): Target => ({ appId: item.appId || '', appName: names.get(item.appId) || item.appName || item.appId || uiText("stickyWindowPicker.app"), title: item.title || '', path: item.path || '', windowId: item.windowId || '', titleMatch: item.titleMatch || 'exact' });
function action(text: string, run: () => void) { const b = document.createElement('button');b.type = 'button';b.textContent = text;b.onclick = run;return b; }
function check(label: string, input: HTMLInputElement) { const row = document.createElement('label');row.className = 'sticky-window-check';row.append(input, document.createTextNode(label));return row; }
export function buildWindowPicker(body: HTMLDivElement, actions: HTMLDivElement, finish: () => void, error: (message: string) => void, request: RequestPolicy, identity: Record<string, string>, rule: any, saved?: (state: any) => void): () => void {
  body.classList.add('sticky-window-body');
  const enabled = document.createElement('input');enabled.type = 'checkbox';enabled.checked = rule.enabled === true;enabled.dataset.policy = 'enabled';
  const foreground = document.createElement('input');foreground.type = 'checkbox';foreground.checked = rule.foregroundOnly !== false;foreground.dataset.policy = 'foreground';
  const query = document.createElement('input');query.type = 'search';query.placeholder = uiText("stickyWindowPicker.app-fenster-oder-pfad-suchen");query.setAttribute('aria-label', uiText("stickyWindowPicker.fenster-suchen"));
  const toolbar = document.createElement('div');toolbar.className = 'sticky-window-tools';
  const status = document.createElement('div');status.className = 'sticky-window-status';status.setAttribute('role', 'status');
  const list = document.createElement('div');list.className = 'sticky-window-list';
  const hint = document.createElement('p');hint.textContent = uiText("stickyWindowPicker.eines-der-ausgewahlten-fenster-muss-passen-pfade");
  const permission = document.createElement('div');permission.className = 'sticky-policy-permission';permission.hidden = true;
  const explanation = document.createElement('p');explanation.textContent = uiText("stickyWindowPicker.fur-die-fensterliste-benotigt-mailnotes-eine-freigabe");
  let permissionNotice = false;
  const reportError = (message: string) => { permissionNotice = false;error(message); };
  const grant = action(uiText("stickyWindowPicker.freigeben"), () => { void request('/sticky/context/access', {}).then(() => { if (!alive) return;permissionNotice = true;error(uiText("stickyWindowPicker.bitte-mailnotesagent-unter-datenschutz-sicherheit-geratesteuerung-und"));void load(true); }).catch(e => { if (alive) reportError(e.message); }); });permission.append(explanation, grant);
  let alive = true, loading = false, saving = false, loadNumber = 0, fingerprint = '', candidates: Target[] = [], names = new Map<string, string>(), total = 0;
  const selected = new Map<string, Target>();
  for (const value of rule.targets || []) { const t = target(value, names);selected.set(key(t), t); }
  if (!Array.isArray(rule.targets) && (rule.appId || rule.titleContains)) {
    const t: Target = { appId: rule.appId || '', appName: rule.appName || rule.appId || uiText("stickyWindowPicker.beliebige-app"), title: rule.titleContains || '', path: '', windowId: '', titleMatch: 'contains' };selected.set(key(t), t);
  }
  function updateCount() { status.textContent = uiText("extra.window-count", { selected: selected.size, total }); }
  function label(t: Target) { return t.title || (t.path ? t.path.split(/[\\/]/).filter(Boolean).pop() || t.path : uiText("stickyWindowPicker.fenster-ohne-titel")); }
  function paint() {
    const filter = query.value.trim().toLocaleLowerCase();list.replaceChildren();
    const groups = new Map<string, { name: string; values: { t: Target; available: boolean }[] }>();
    const present = new Set(candidates.map(key));
    const values = [...candidates.map(t => ({ t, available: true })), ...Array.from(selected.entries()).filter(([k]) => !present.has(k)).map(([, t]) => ({ t, available: false }))];
    for (const value of values) {
      const t = value.t, name = names.get(t.appId) || t.appName;
      if (filter && !`${name} ${t.title} ${t.path}`.toLocaleLowerCase().includes(filter)) continue;
      const id = t.appId || 'legacy-any';let group = groups.get(id);if (!group) { group = { name, values: [] };groups.set(id, group); }group.values.push(value);
    }
    for (const [appId, group] of Array.from(groups.entries()).sort((a, b) => a[1].name.localeCompare(b[1].name, 'de'))) {
      const section = document.createElement('section');section.className = 'sticky-window-group';section.dataset.appId = appId;
      const heading = document.createElement('div');heading.className = 'sticky-window-group-title';
      const all = document.createElement('input');all.type = 'checkbox';all.setAttribute('aria-label', `Alle Fenster von ${group.name}`);
      const picked = group.values.filter(v => selected.has(key(v.t))).length;all.checked = picked === group.values.length;all.indeterminate = picked > 0 && !all.checked;
      all.onchange = () => { for (const { t } of group.values) { if (all.checked) selected.set(key(t), t);else selected.delete(key(t)); }if (selected.size) enabled.checked = true;paint();updateCount(); };
      const name = document.createElement('strong');name.textContent = group.name;const appLabel = document.createElement('label');appLabel.append(all, name);heading.append(appLabel);section.append(heading);
      group.values.forEach(({ t, available }, index) => {
        const row = document.createElement('label');row.className = 'sticky-window-item';
        const box = document.createElement('input');box.type = 'checkbox';box.dataset.windowKey = key(t);box.checked = selected.has(key(t));
        box.onchange = () => { if (box.checked) { selected.set(key(t), t);enabled.checked = true; }else selected.delete(key(t));updateCount();const count = group.values.filter(v => selected.has(key(v.t))).length;all.checked = count === group.values.length;all.indeterminate = count > 0 && !all.checked; };
        const text = document.createElement('span'), title = document.createElement('span'), detail = document.createElement('small');text.className = 'sticky-window-description';title.className = 'sticky-window-name';
        title.textContent = label(t) + (!t.title && !t.path ? ` · ${index + 1}` : '');
        detail.textContent = t.path || (t.titleMatch === 'contains' ? (t.title ? uiText("stickyWindowPicker.bisherige-regel-titel-enthalt-diesen-text") : uiText("stickyWindowPicker.bisherige-regel-app-im-vordergrund")) : t.title ? uiText("stickyWindowPicker.wiedererkennung-uber-app-und-fenstertitel") : uiText("stickyWindowPicker.nur-dieses-geoffnete-fenster"));
        detail.title = t.path;text.append(title, detail);
        if (!available) { const badge = document.createElement('small');badge.className = 'sticky-window-unavailable';badge.textContent = t.titleMatch === 'contains' ? uiText("stickyWindowPicker.bisherige-zuordnung") : uiText("stickyWindowPicker.derzeit-nicht-geoffnet");text.append(badge); }
        row.append(box, text);section.append(row);
      });
      list.append(section);
    }
    if (!groups.size) { const empty = document.createElement('p');empty.className = 'sticky-window-empty';empty.textContent = filter ? uiText("stickyWindowPicker.keine-passenden-fenster") : permission.hidden ? uiText("stickyWindowPicker.keine-fenster-gefunden-offne-das-gewunschte-fenster") : uiText("stickyWindowPicker.nach-der-freigabe-kannst-du-hier-fenster");list.append(empty); }
  }
  async function load(manual = false) {
    if (!alive || loading || saving) return;loading = true;const number = ++loadNumber;refresh.disabled = true;
    if (!total) status.textContent = uiText("stickyWindowPicker.fenster-werden-gelesen");
    try {
      let environment: any;
      for (let attempt = 0; attempt < 8; attempt++) {
        environment = await request('/sticky/context/windows', identity, 'GET');
        if (!alive || number !== loadNumber) return;
        if (environment.windowsReady || environment.titleAccess === false) break;
        await new Promise(resolve => setTimeout(resolve, 300));
      }
      if (!alive) return;
      permission.hidden = environment.titleAccess !== false;
      if (environment.titleAccess === true && permissionNotice) { permissionNotice = false;error(''); }
      names = new Map((environment.apps || []).map((app: any) => [app.id, app.name || app.id]));
      const unique = new Map<string, Target>();for (const value of environment.windows || []) { const t = target(value, names);if (t.appId) unique.set(key(t), t); }
      candidates = Array.from(unique.values());total = (environment.windows || []).length;
      const next = JSON.stringify([candidates, Array.from(names), permission.hidden]);if (next !== fingerprint || manual) { fingerprint = next;paint(); }updateCount();
      if (environment.titleAccess !== false && !environment.windowsReady) status.textContent = uiText("stickyWindowPicker.die-fensterliste-wird-noch-aktualisiert-bitte-gleich");
    } catch (e) { if (alive) reportError(e.message); } finally { loading = false;if (alive) refresh.disabled = false; }
  }
  const refresh = action(uiText("stickyWindowPicker.aktualisieren"), () => { void load(true); });toolbar.append(query, refresh);query.oninput = paint;
  body.append(check(uiText("stickyWindowPicker.nur-bei-passendem-fenster-anzeigen"), enabled), toolbar, status, permission, list, check(uiText("stickyWindowPicker.fenster-muss-im-vordergrund-sein"), foreground), hint);
  const cancel = action(uiText("stickyWindowPicker.abbrechen"), finish), save = action(uiText("stickyWindowPicker.speichern"), () => { void (async () => {
    if (saving) return;if (enabled.checked && !selected.size) { reportError(uiText("stickyWindowPicker.bitte-mindestens-ein-fenster-auswahlen"));return; }
    if (selected.size > 32) { reportError(uiText("stickyWindowPicker.bitte-hochstens-32-fenster-auswahlen"));return; }
    saving = true;save.disabled = cancel.disabled = true;list.inert = true;
    try { const context = { enabled: enabled.checked, foregroundOnly: foreground.checked, targets: Array.from(selected.values()) };const result = await request('/sticky/context', { ...identity, context: JSON.stringify(context) });saved?.(result);finish(); }
    catch (e) { reportError(e.message); } finally { saving = false;save.disabled = cancel.disabled = false;list.inert = false; }
  })(); });
  actions.append(cancel, save);paint();void load();const timer = setInterval(() => { void load(); }, 10000);
  return () => { alive = false;loadNumber++;clearInterval(timer); };
}
