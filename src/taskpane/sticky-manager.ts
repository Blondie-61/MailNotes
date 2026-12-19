import { openToolbarPreferences } from './stickyToolbarPreferences';
import { manageExchange, exchangeError } from './exchange';
import { uiText, uiLocale } from "../i18n";
import { manageStickyPolicy } from "./stickyPolicies";
import { stickyColors } from "./stickyPalette";
const dateFormat = new Intl.DateTimeFormat(uiLocale, {
  day: "numeric", month: "numeric", year: "numeric", hour: "2-digit", minute: "2-digit",
});
const token = new URLSearchParams(location.search).get("token") || "";
let busy = false, previous = "", deleteId = "";
async function request(path: string, values?: Record<string, string>, method = values ? "POST" : "GET") {
  const params = new URLSearchParams({ id: "manager", token, ...values });
  const controller = new AbortController(), timer = setTimeout(() => controller.abort(), 10000);
  try {
    const response = await fetch(path + (method === "GET" ? "?" + params : ""), { method, ...(method !== "GET" ? { body: params } : {}), headers: { "X-MailNotes-Sticky": "1" }, signal: controller.signal });
    const data = await response.json();if (!response.ok) throw new Error(data.message || (data.error ? exchangeError(data.error) : uiText("sticky-manager.haftnotizen-nicht-verfugbar")));return data;
  } finally { clearTimeout(timer); }
}
const status = (error: unknown) => { document.getElementById("feedback")!.textContent = error instanceof Error ? error.message : String(error); };
async function refresh() {
  if (busy) return;busy = true;
  try {
    const state = await request("/sticky/session");if (state.closeRequested) { await request("/sticky/close", {});return; }
    const data = await request("/sticky/list");
    const serialized = JSON.stringify(data.notes.map(note => ({ ...note, reminderDue: Date.parse(note.policy?.reminderUtc || '') <= Date.now() })));
    if (serialized === previous) return;previous = serialized;
    document.getElementById("empty")!.hidden = data.notes.length > 0;
    const fragment = document.createDocumentFragment();
    for (const note of data.notes) {
      const card = document.createElement("article");card.className = "note";card.style.background = stickyColors.find(c => c.id === note.color)?.hex || stickyColors[0].hex;
      const title = document.createElement("h2");title.textContent = note.title || uiText("sticky-manager.haftnotiz");
      const state = document.createElement("div");state.className = "state";const closed = typeof note.closedUtc === "string" ? Date.parse(note.closedUtc) : NaN;
      state.textContent = note.visible
        ? uiText(note.displayed === false ? "sticky-manager.wartet-auf-fenster" : "sticky-manager.geoffnet")
        : Number.isFinite(closed)
          ? uiText("sticky-manager.closed-at", { date: dateFormat.format(new Date(closed)) })
          : uiText("sticky-manager.geschlossen");
      const preview = document.createElement("div");preview.className = "preview";preview.textContent = note.preview || uiText("sticky-manager.leere-haftnotiz");
      const actions = document.createElement("div");actions.className = "actions";
      const open = document.createElement("button");open.type = "button";open.textContent = uiText("sticky-manager.offnen");open.onclick = async () => { try { await request("/sticky/open", { id: note.id }); } catch (e) { status(e); } };
      const remove = document.createElement("button");remove.type = "button";remove.textContent = uiText("sticky-manager.dauerhaft-loschen");remove.onclick = () => { deleteId = note.id;(document.getElementById("confirm") as HTMLDialogElement).showModal(); };
      const settings = document.createElement("button");settings.type = "button";settings.textContent = uiText("sticky-manager.einstellungen");
      settings.onclick = () => { void manageStickyPolicy(request, note.id, () => { previous = "";void refresh(); }).catch(error => status(error)); };
      actions.append(open, settings, remove);card.append(title, state);
      const reminderTime = Date.parse(note.policy?.reminderUtc || '');
      if (Number.isFinite(reminderTime)) {
        const due = reminderTime <= Date.now(), reminder = document.createElement('div');reminder.className = 'reminder' + (due ? ' due' : '');
        reminder.textContent = uiText(due ? "sticky-manager.due-at" : "sticky-manager.reminder-at", {
          date: dateFormat.format(new Date(reminderTime)),
        });
        card.append(reminder);
      }
      card.append(preview, actions);fragment.appendChild(card);
    }
    document.getElementById("notes")!.replaceChildren(fragment);
  } catch (error) { status(error); } finally { busy = false; }
}
document.getElementById("close")!.onclick = async () => { try { await request("/sticky/close", {}); } catch (error) { status(error); } };
document.getElementById("cancel")!.onclick = () => (document.getElementById("confirm") as HTMLDialogElement).close();
document.getElementById("delete")!.onclick = async () => { try { await request("/sticky/delete", { noteId: deleteId });(document.getElementById("confirm") as HTMLDialogElement).close();previous = "";await refresh(); } catch (error) { status(error); } };
void refresh();setInterval(refresh, 1200);

const exchange = document.createElement('button');exchange.type = 'button';exchange.textContent = uiText('exchange.manage');exchange.style.marginBottom = '16px';exchange.onclick = () => { void manageExchange(request).catch(status); };document.getElementById('notes')!.before(exchange);

const preferences = document.createElement('button');
preferences.type = 'button';
preferences.textContent = uiText('stickyToolbar.settings');
preferences.style.marginInlineStart = '6px';
preferences.onclick = openToolbarPreferences;
exchange.after(preferences);
if (new URLSearchParams(location.search).get('settings') === 'toolbar') openToolbarPreferences();
