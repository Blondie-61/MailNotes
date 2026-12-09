import { stickyColors } from "./stickyPalette";
const token = new URLSearchParams(location.search).get("token") || "";
let busy = false, previous = "", deleteId = "";
async function request(path: string, values?: Record<string, string>) {
  const params = new URLSearchParams({ id: "manager", token, ...values });
  const controller = new AbortController(), timer = setTimeout(() => controller.abort(), 10000);
  try {
    const response = await fetch(path + (values ? "" : "?" + params), { ...(values ? { method: "POST", body: params } : {}), headers: { "X-MailNotes-Sticky": "1" }, signal: controller.signal });
    const data = await response.json();if (!response.ok) throw new Error(data.message || "Haftnotizen nicht verfügbar.");return data;
  } finally { clearTimeout(timer); }
}
const status = (error: unknown) => { document.getElementById("feedback")!.textContent = error instanceof Error ? error.message : String(error); };
async function refresh() {
  if (busy) return;busy = true;
  try {
    const state = await request("/sticky/session");if (state.closeRequested) { await request("/sticky/close", {});return; }
    const data = await request("/sticky/list"), serialized = JSON.stringify(data.notes);
    if (serialized === previous) return;previous = serialized;
    document.getElementById("empty")!.hidden = data.notes.length > 0;
    const fragment = document.createDocumentFragment();
    for (const note of data.notes) {
      const card = document.createElement("article");card.className = "note";card.style.background = stickyColors.find(c => c.id === note.color)?.hex || stickyColors[0].hex;
      const title = document.createElement("h2");title.textContent = note.title || "Haftnotiz";
      const state = document.createElement("div");state.className = "state";const closed = typeof note.closedUtc === "string" ? Date.parse(note.closedUtc) : NaN;
      state.textContent = note.visible ? "Geöffnet" : "Geschlossen" + (Number.isFinite(closed) ? " · " + new Intl.DateTimeFormat("de-DE", { day: "numeric", month: "numeric", year: "numeric", hour: "2-digit", minute: "2-digit" }).format(new Date(closed)) + " Uhr" : "");
      const preview = document.createElement("div");preview.className = "preview";preview.textContent = note.preview || "Leere Haftnotiz";
      const actions = document.createElement("div");actions.className = "actions";
      const open = document.createElement("button");open.type = "button";open.textContent = "Öffnen";open.onclick = async () => { try { await request("/sticky/open", { id: note.id }); } catch (e) { status(e); } };
      const remove = document.createElement("button");remove.type = "button";remove.textContent = "Dauerhaft löschen";remove.onclick = () => { deleteId = note.id;(document.getElementById("confirm") as HTMLDialogElement).showModal(); };
      actions.append(open, remove);card.append(title, state, preview, actions);fragment.appendChild(card);
    }
    document.getElementById("notes")!.replaceChildren(fragment);
  } catch (error) { status(error); } finally { busy = false; }
}
document.getElementById("close")!.onclick = async () => { try { await request("/sticky/close", {}); } catch (error) { status(error); } };
document.getElementById("cancel")!.onclick = () => (document.getElementById("confirm") as HTMLDialogElement).close();
document.getElementById("delete")!.onclick = async () => { try { await request("/sticky/delete", { noteId: deleteId });(document.getElementById("confirm") as HTMLDialogElement).close();previous = "";await refresh(); } catch (error) { status(error); } };
void refresh();setInterval(refresh, 1200);
