import { ExchangeReceiveSettingsClient } from './exchangeReceiveSettings';
import { isStickyLink, paintStickyLinkLabel, resolveStickyLink, openStickyLink, refreshStickyBacklinks } from './stickyLinks';
import { setupLanguageSettings } from "./languageSettings";
import { uiText, uiLocale } from "../i18n";
import { initializeStickyNotes, setStickySupported, setupStickyEditor, refreshStickyState } from "./stickyNotes";
import { nativeStickyId, nativeEditorMode, nativeEditorToken, nativeEditorInitialState, nativeEditorRequest, setNativeEditorFeedback } from "./nativeEditorBridge";
import { NoteEditorClient } from "./noteEditorClient";
import { NoteAutoLockClient } from "./noteAutoLock";
import { NoteLockClient } from "./noteLock";
﻿/* global Office, document, window, navigator */

declare const __MAILNOTES_BUILD_TIME__: string;
declare const __MAILNOTES_BUILD_COMMIT__: string;

import { NoteHistoryClient } from "./noteHistory";
import { IconAppearanceClient } from "./iconAppearance";
import { MailNotesConfig } from "../config";
import { installFocusClickRecovery } from "./focusClickRecovery";

const AgentUrl = MailNotesConfig.agentUrl;
const ENABLE_LOGGING = MailNotesConfig.enableLogging;
const iconAppearance = new IconAppearanceClient(AgentUrl);
const exchangeReceiveSettings = new ExchangeReceiveSettingsClient(AgentUrl);

let loadedNoteIdentity: CurrentMailIdentity | null = null;
const noteHistory = new NoteHistoryClient({
  url: AgentUrl,
  context: () => loadedNoteIdentity && currentMailNotesId ? { mailNotesId: currentMailNotesId, revision: noteImageState?.revision ?? 0, key: loadedNoteIdentity.messageId + ":" + itemChangeSequence } : null,
  flush: () => requestAutosave(true),
  locked: () => noteLock.locked || noteLock.externalEditing,
  editorSession: () => nativeEditorToken,
  render: (target, source, imageUrl) => renderNoteMarkdownInto(target, source, { readOnly: true, imageUrl }),
  reload: async () => {
    invalidateNoteAutocompleteCache();
    const sequence = itemChangeSequence;
    await loadNote(sequence);
    if (sequence === itemChangeSequence) {
      await refreshStatisticsCounts();
      await refreshSearchForCurrentState();
    }
  },
  notice: message => setAutosaveStatus(message)
});
const noteLock = new NoteLockClient({
  url: AgentUrl,
  context: () => currentNoteExists && loadedNoteIdentity && currentMailNotesId && noteImageState && !autosaveSuppressed
    ? { mailNotesId: currentMailNotesId, revision: noteImageState.revision, key: loadedNoteIdentity.messageId + ":" + itemChangeSequence } : null,
  flush: () => requestAutosave(true),
  paint: () => paintNoteLock(),
  apply: (locked, revision) => { if (noteImageState) noteImageState.revision = revision;if (locked) noteAutoLock.open(); else noteAutoLock.unlocked(); },
  notice: (message, clearAfterMs) => setAutosaveStatus(message, clearAfterMs)
});
const noteAutoLock = new NoteAutoLockClient({
  url: AgentUrl,
  context: () => loadedNoteIdentity && !autosaveSuppressed
    ? { key: loadedNoteIdentity.messageId + ":" + itemChangeSequence, locked: noteLock.locked } : null,
  saveAndLock: () => saveAndAutoLock(), notice: message => setAutosaveStatus(message)
});
const noteEditor = new NoteEditorClient({
  url: AgentUrl,
  context: () => loadedNoteIdentity && !autosaveSuppressed ? { mailNotesId: currentMailNotesId, key: loadedNoteIdentity.messageId + ":" + itemChangeSequence } : null,
  prepare: async () => {
    if (!currentNoteExists) { autosaveRevision++;autosavePendingSnapshot = createNoteSaveSnapshot(autosaveRevision); }
    return await requestAutosave(true);
  },
  openMailLink: url => openMailNotesLink(url),
  beforeOpen: () => noteHistory.leave(), hasChanges: () => noteAutoLock.hasPendingEdit(), transferred: () => noteAutoLock.open(),
  external: (active, opening) => { noteLock.externalEditing = active;noteLock.editorOpening = opening;noteLock.paint(); },
  reload: () => loadNote(), notice: setAutosaveStatus
});
let autoLockSaveRequested = false;
let autosaveStatusClearTimer: number | undefined;
let itemChangeSequence = 0;
const NOTE_IMAGE_REFERENCE = /!\[((?:\\.|[^\]\\\r\n])*)\]\(mailnotes-image:([a-fA-F0-9]{8}(?:-[a-fA-F0-9]{4}){3}-[a-fA-F0-9]{12})\)/;
const NOTE_IMAGE_LIMIT = 5 * 1024 * 1024;
const NOTE_JSON_LIMIT = 24 * 1024 * 1024;

type NoteImageUpload = { imageId: string; mediaType: string; dataBase64: string };
type NoteImageState = {
  revision: number;
  uploads: Map<string, NoteImageUpload>;
  conflict: boolean;
};

let noteImageState: NoteImageState | null = null;
const unsavedImageDrafts = new Map<string, NoteSaveSnapshot>();

let noteWorkflowSupported = false;
let currentReminderUTC = "";
let currentCompletedUTC = "";
let noteLoadSequence: number | null = null;
let pendingReminderDialog: { sequence: number; messageId: string } | null = null;
let dueFilterActive = false;
let reminderFilterState = "active";
let dueCountRequestSequence = 0;
let dueCount = 0;
let overdueReminderCount = 0;
let futureReminderCount = 0;
let completedReminderCount: number | null = null;

let currentMailNotesId = "";
let shlStatusResetTimer: number | undefined;
let repairQueueCount = 0;
let currentGmlActive = false;
let currentMailKnown = false;
let repairHintDismissed = false;
let repairWatchTimer: number | undefined;
let repairWatchDeadline = 0;
let repairWatchItemIds = new Set<number>();
const REPAIR_WATCH_INTERVAL_MS = 1500;
const REPAIR_WATCH_TIMEOUT_MS = 2 * 60 * 1000;
let searchTimer: number | undefined;
let searchSequence = 0;
let favoritesFilterActive = false;
let activeTags: TagInfo[] = [];
let tagPanelOpen = false;
let activePersons: PersonInfo[] = [];
let personPanelOpen = false;
let currentNoteExists = false;
let currentNoteIsFavorite = false;


const CATEGORY_SETTING_ENABLED = "mailnotes.category.enabled";
const CATEGORY_SETTING_NAME = "mailnotes.category.name";
const CATEGORY_SETTING_COLOR = "mailnotes.category.color";
const DEFAULT_CATEGORY_NAME = "MailNotes";
const DEFAULT_CATEGORY_COLOR = "Preset3"; // Gelb

type MailNotesCategorySettings = {
  enabled: boolean;
  name: string;
  color: string;
};

let mailNotesCategorySettings: MailNotesCategorySettings = {
  enabled: false,
  name: DEFAULT_CATEGORY_NAME,
  color: DEFAULT_CATEGORY_COLOR
};
let categorySyncInProgress = false;
let categorySyncPending = false;
let categoryMasterCacheName = "";
let categoryLastSyncedSequence = 0;
let categoryLastSyncedHasNote: boolean | null = null;

type NoteAutocompleteKind = "tag" | "person";
type NoteAutocompleteItem = {
  name: string;
  normalizedName: string;
  count?: number;
};
type NoteAutocompleteContext = {
  kind: NoteAutocompleteKind;
  start: number;
  end: number;
  query: string;
};

let noteAutocompleteKind: NoteAutocompleteKind | null = null;
let noteAutocompleteItems: NoteAutocompleteItem[] = [];
let noteAutocompleteSelectedIndex = 0;
let noteAutocompleteContext: NoteAutocompleteContext | null = null;
let noteAutocompleteTags: TagInfo[] | null = null;
let noteAutocompletePersons: PersonInfo[] | null = null;
let noteAutocompleteRequestSequence = 0;
let noteAutocompleteCacheGeneration = 0;
let noteAutocompleteTagRequest: Promise<NoteAutocompleteItem[]> | null = null;
let noteAutocompletePersonRequest: Promise<NoteAutocompleteItem[]> | null = null;
const pendingNoteAutocomplete = new Set<{ editor: HTMLElement; sequence: number; span: HTMLSpanElement }>();

const AUTOSAVE_DELAY_MS = 800;

// TEMPORAERE DIAGNOSE: ausschliesslich Zeitmessung, keine Textinhalte.
// In der WebView-Konsole nach [MN-PERF] filtern.
let diagnosticsEnabled = false;
const MN_PERF_SLOW_MS = 25;
let mnPerfLastKeydown = 0;
let mnPerfLastKey = "";
function mnPerfLog(label: string, durationMs: number, extra = ""): void {
  if (!diagnosticsEnabled || durationMs < MN_PERF_SLOW_MS) return;
  mnPerfAppend(`[MN-PERF] ${label}: ${durationMs.toFixed(1)}ms${extra ? " " + extra : ""}`);
}
function mnPerfMeasure<T>(label: string, fn: () => T): T {
  if (!diagnosticsEnabled) return fn();
  const started = performance.now();
  try { return fn(); }
  finally { mnPerfLog(label, performance.now() - started); }
}
function mnPerfInstall(editor: HTMLElement): void {
  if (!diagnosticsEnabled) return;
  mnPerfAppend("[MN-PERF] Diagnose aktiv; keine Notizinhalte werden protokolliert");
  editor.addEventListener("keydown", (event) => {
    mnPerfLastKeydown = performance.now();
    mnPerfLastKey = event.key.length === 1 ? "character" : event.key;
  }, true);
  editor.addEventListener("beforeinput", () => {
    if (mnPerfLastKeydown) mnPerfLog("keydown -> beforeinput", performance.now() - mnPerfLastKeydown, mnPerfLastKey);
  }, true);
  editor.addEventListener("input", () => {
    if (mnPerfLastKeydown) mnPerfLog("keydown -> input", performance.now() - mnPerfLastKeydown, mnPerfLastKey);
  }, true);
  // Event-Loop-Lag misst Blockaden auch ausserhalb der Eingabe-Handler.
  let expected = performance.now() + 250;
  window.setInterval(() => {
    const now = performance.now();
    const lag = now - expected;
    if (lag >= 150) mnPerfAppend(`[MN-PERF] event-loop lag: ${lag.toFixed(1)}ms`);
    expected = now + 250;
  }, 250);
  // Long Tasks werden von WebKit nicht auf allen Plattformen unterstuetzt.
  try {
    const observer = new PerformanceObserver((list) => {
      for (const entry of list.getEntries()) {
        mnPerfAppend(`[MN-PERF] longtask: ${entry.duration.toFixed(1)}ms`);
      }
    });
    observer.observe({ entryTypes: ["longtask"] });
  } catch { /* Browser ohne Long-Task-API */ }
}

let autosaveTimer: number | undefined;
let autosaveRevision = 0;
let autosaveCompletedRevision = 0;
let autosaveInProgress = false;
let autosaveActivePromise: Promise<boolean> | null = null;
let autosaveSuppressed = false;
let autosavePendingSnapshot: NoteSaveSnapshot | null = null;

function log(...args: any[]) {
  if (diagnosticsEnabled && ENABLE_LOGGING) {
    console.log(...args);
  }
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

async function fetchAgentWithStartupRetry(
  path: string,
  attempts: number = 8,
  delayMs: number = 500,
  signal?: AbortSignal
): Promise<Response> {
  let lastError: unknown;

  for (let attempt = 1; attempt <= attempts; attempt++) {
    try {
      const response = await fetch(AgentUrl + path, { signal });
      if (response.ok) {
        return response;
      }

      lastError = new Error("Agent returned HTTP " + response.status);
    } catch (error) {
      if (signal?.aborted) throw error;
      lastError = error;
    }

    if (attempt < attempts) {
      await delay(delayMs);
    }
  }

  throw lastError instanceof Error
    ? lastError
    : new Error(uiText("outlook.mailnotes-agent-ist-nicht-erreichbar"));
}

function fileLog(event: string, data?: unknown, diagnosticEvent = false): void {
  if (!diagnosticsEnabled || (!ENABLE_LOGGING && !diagnosticEvent)) {
    return;
  }

  const body = new URLSearchParams();
  body.append("event", event);

  if (data !== undefined) {
    try {
      body.append("data", JSON.stringify(data));
    } catch {
      body.append("data", String(data));
    }
  }

  void fetch(AgentUrl + "/log", {
    method: "POST",
    body
  }).catch(() => {
    // Diagnose-Logging darf die eigentliche Funktion niemals beeinflussen.
  });
}

Office.onReady((info) => {
  log("Office.onReady", info);

  if (info.host !== Office.HostType.Outlook) {
    return;
  }

  Office.context.mailbox.addHandlerAsync(
    Office.EventType.ItemChanged,
    handleItemChanged,
    (result) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        console.error(
          "ItemChanged konnte nicht registriert werden:",
          result.error
        );

        return;
      }

      log("ItemChanged wurde registriert.");
      setShlStatus("active");
    }
  );

  void runOutlook();
});

async function runOutlook() {
  setupButtons();
  initializeStickyNotes(AgentUrl, url => openMailNotesLink(url));
  noteAutoLock.initialize();
  exchangeReceiveSettings.initialize();
  noteHistory.initialize();
  iconAppearance.initialize();
  noteLock.initialize();
  if (!nativeEditorMode) noteEditor.initialize();
  installFocusClickRecovery(document, (phase, button) => {
    fileLog("focus click recovery", { phase, target: button.id || "button" }, true);
  });
  void initializeDiagnostics();
  const refreshReminders = () => {
    updateNoteWorkflowUI();
    void refreshDueCount();
    void iconAppearance.refresh();
    void noteAutoLock.refresh();
    void exchangeReceiveSettings.refresh();
  };
  window.setInterval(refreshReminders, 30000);
  window.addEventListener("focus", refreshReminders);
  document.addEventListener("visibilitychange", () => {
    if (!document.hidden) refreshReminders();
  });

  const sequence = ++itemChangeSequence;

  clearCurrentMailDisplay();
  showMailInformation();
  await loadNote(sequence);
  if (nativeEditorMode) await initializeNativeEditorRuntime();
  await refreshRepairQueueNotice(false);
  await refreshPendingOpenNotice();
}

async function handleItemChanged() {
  const autoLocked = await noteAutoLock.finish();
  const saved = autoLocked && await requestAutosave(true);
  if (!saved && autosavePendingSnapshot?.imageState) {
    unsavedImageDrafts.set(autosavePendingSnapshot.messageId, autosavePendingSnapshot);
  }
  await noteHistory.leave().catch(error => fileLog("version close error", { message: String(error) }));
  const sequence = ++itemChangeSequence;

  log("ItemChanged", sequence);

  clearCurrentMailDisplay();
  showMailInformation();
  await loadNote(sequence);
  await refreshRepairQueueAfterMailChange();
  await refreshPendingOpenNotice();
}

type CurrentMailIdentity = {
  messageId: string;
  itemId: string;
  conversationId: string;
  mailboxAddress: string;
  subject: string;
  senderName: string;
  senderAddress: string;
  mailDate: string;
};

function normalizeOfficeText(value: unknown): string {
  return (value || "").toString().normalize("NFC");
}

function getCurrentMailSnapshot(): CurrentMailIdentity | null {
  const item = Office.context.mailbox.item;

  if (!item) {
    return null;
  }

  const messageId =
    ((item as any).internetMessageId || "").toString();

  if (!messageId) {
    return null;
  }

  return {
    messageId,
    itemId: ((item as any).itemId || "").toString(),
    conversationId:
      ((item as any).conversationId || "").toString(),
    mailboxAddress:
      (Office.context.mailbox.userProfile?.emailAddress || "").toString(),
    // Outlook can return visually identical Unicode in decomposed form
    // (for example "u" + COMBINING DIAERESIS instead of "ü").
    // Normalize Office text before it crosses the HTTP/SQLite boundary.
    subject: normalizeOfficeText(item.subject),
    senderName:
      normalizeOfficeText((item as any).from?.displayName),
    senderAddress:
      ((item as any).from?.emailAddress || "").toString(),
    mailDate:
      ((item as any).dateTimeCreated || "").toString()
  };
}

async function refreshKnownMailIdentity(
  identity: CurrentMailIdentity,
  showRepairStatus: boolean
): Promise<any> {
  const body = new URLSearchParams();

  if (currentMailNotesId) {
    body.append("mailNotesId", currentMailNotesId);
  }

  body.append("messageId", identity.messageId);
  body.append("itemId", identity.itemId);
  body.append("conversationId", identity.conversationId);
  body.append("mailboxAddress", identity.mailboxAddress);
  body.append("subject", identity.subject);
  body.append("senderName", identity.senderName);
  body.append("senderAddress", identity.senderAddress);
  body.append("mailDate", identity.mailDate);

  const response = await fetch(
    AgentUrl + "/mail/refresh",
    {
      method: "POST",
      body
    }
  );

  if (!response.ok) {
    throw new Error(
      "Agent returned HTTP " + response.status
    );
  }

  const result = await response.json();

  if (result.found && result.mailNotesId) {
    currentMailNotesId = result.mailNotesId.toString();
  }

  if (showRepairStatus && (result.updated || result.repairCompleted)) {
    fileLog("SHL repaired", {
      mailNotesId: result.mailNotesId,
      oldItemId: result.oldItemId,
      itemId: result.itemId,
      messageId: identity.messageId,
      subject: identity.subject,
      updated: !!result.updated,
      repairCompleted: !!result.repairCompleted
    });

    // repairCompleted ist das eindeutige Server-Signal dafür, dass ein
    // offener SHL-Reparaturauftrag durch diese Mail abgeschlossen wurde.
    // Die Queue sofort nachziehen; der Repair-Watch bleibt als Absicherung
    // für Reparaturen in einer anderen Outlook-Fensterinstanz aktiv.
    if (result.repairCompleted) {
      await refreshRepairQueueNotice(false);
    }

    setShlStatus("repaired");
  }

  return result;
}

function currentMailLinkMode(): "GML" | "SRL" {
  return currentGmlActive ? "GML" : "SRL";
}

function setShlStatus(
  state: "active" | "repaired" | "error" | "pending"
) {
  const element = document.getElementById("shl-status");

  if (!element) {
    return;
  }

  if (shlStatusResetTimer !== undefined) {
    window.clearTimeout(shlStatusResetTimer);
    shlStatusResetTimer = undefined;
  }

  element.className = "shl-status " + state;

  if (state === "repaired") {
    element.textContent = "🟢 " + currentMailLinkMode() + uiText("outlook.aktiv-mail-aktualisiert");
    element.title =
      uiText("outlook.die-technische-outlook-id-der-verschobenen-mail");

    shlStatusResetTimer = window.setTimeout(() => {
      setShlStatus(repairQueueCount > 0 ? "pending" : "active");
    }, 3500);

    return;
  }

  if (state === "pending") {
    element.textContent = repairQueueCount === 1
      ? "🟡 " + currentMailLinkMode() + uiText("outlook.aktiv-1-reparatur-offen")
      : "🟡 " + currentMailLinkMode() + " aktiv · " + repairQueueCount + uiText("outlook.reparaturen-offen");
    element.title = repairQueueCount === 1
      ? uiText("outlook.eine-mail-zuordnung-muss-repariert-werden-klicken")
      : repairQueueCount + uiText("outlook.mail-zuordnungen-mussen-repariert-werden");
    return;
  }

  if (state === "error") {
    element.textContent = "🟠 " + currentMailLinkMode() + uiText("outlook.gestort");
    element.title =
      uiText("outlook.die-automatische-aktualisierung-konnte-den-mailnotesagent-nicht");
    return;
  }

  element.textContent = uiText("outlook.active-mail-link-mode", { mode: currentMailLinkMode() });
  element.title = currentGmlActive
    ? uiText("outlook.fur-diese-mail-ist-gml-verfugbar-die")
    : uiText("outlook.fur-diese-mail-ist-srl-aktiv-gml");
}

function clearCurrentMailDisplay() {
  const identity = getCurrentMailSnapshot();
  if (pendingReminderDialog && pendingReminderDialog.messageId === identity?.messageId) {
    pendingReminderDialog.sequence = itemChangeSequence;
  } else {
    pendingReminderDialog = null;
  }
  noteLoadSequence = null;
  autosaveSuppressed = true;
  // Ein Mailwechsel uebernimmt weder den Editormodus noch seine offenen Menues.
  noteMarkdownEditing = false;
  const editor = document.getElementById("note-content");if (editor) editor.hidden = true;
  const preview = document.getElementById("note-markdown-view");if (preview) preview.hidden = false;
  const toolbar = document.getElementById("note-format-toolbar");
  if (toolbar) {
    toolbar.hidden = true;
    toolbar.querySelectorAll<HTMLElement>('[role="menu"]').forEach(menu => { menu.hidden = true; });
    toolbar.querySelectorAll('[aria-expanded="true"]').forEach(toggle => toggle.setAttribute("aria-expanded", "false"));
  }
  closeNoteAutocomplete();
  currentNoteExists = false;
  noteLock.setLocked(false);
  currentNoteIsFavorite = false;
  updateFavoriteButton();
  cancelPendingAutosave();
  currentMailNotesId = "";
  currentReminderUTC = "";
  currentCompletedUTC = "";
  updateNoteWorkflowUI();
  noteImageState = null;
  currentGmlActive = false;
  currentMailKnown = false;

  setText("mail-subject", "");
  setText("mail-from", "");
  setText("mail-date", "");

  setText("mail-message-id", "");
  setText("mail-conversation-id", "");
  setText("mail-item-id", "");

  setEditorText("note-content", "");
  setEditorText("note-links", "");
  document.getElementById("file-links-list")?.replaceChildren();
  for (const id of ["file-links-warning", "file-links-feedback"]) {
    const element = document.getElementById(id);
    if (element) { element.hidden = true; element.textContent = ""; }
  }

  setNoteMeta("", "");
  setText("mail-link-status", "");

  const linkInput =
    document.getElementById("link-input") as HTMLInputElement;

  const btnOpenRepairQueue = document.getElementById("btn-open-repair-queue");
  const btnDismissRepairQueue = document.getElementById("btn-dismiss-repair-queue");
  const btnCloseRepairQueue = document.getElementById("btn-close-repair-queue");

  if (btnOpenRepairQueue) {
    btnOpenRepairQueue.onclick = async () => {
      await showRepairQueue();
      await startRepairWatch();
    };
  }

  if (btnDismissRepairQueue) {
    btnDismissRepairQueue.onclick = () => {
      stopRepairWatch();
      repairHintDismissed = true;
      hideElement("repair-queue-notice");
      setShlStatus(repairQueueCount > 0 ? "pending" : "active");
    };
  }

  if (btnCloseRepairQueue) {
    btnCloseRepairQueue.onclick = () => {
      stopRepairWatch();
      repairHintDismissed = true;
      hideElement("repair-queue-card");
      setShlStatus(repairQueueCount > 0 ? "pending" : "active");
    };
  }

  if (linkInput) {
    linkInput.value = "";
  }

  const linksList =
    document.getElementById("links-list");

  if (linksList) {
    linksList.innerHTML = "";
  }

  clearBacklinks();
  const noteTags = document.getElementById("note-tags");
  if (noteTags) {
    noteTags.innerHTML = "";
    noteTags.hidden = true;
  }
  const notePersons = document.getElementById("note-persons");
  if (notePersons) {
    notePersons.innerHTML = "";
    notePersons.hidden = true;
  }
}


function categoryApiSupported(): boolean {
  try {
    return Boolean(
      Office.context.requirements?.isSetSupported("Mailbox", "1.8") &&
      Office.context.mailbox.masterCategories &&
      (Office.context.mailbox.item as any)?.categories
    );
  } catch {
    return false;
  }
}

function readCategorySettings(): MailNotesCategorySettings {
  const roaming = Office.context.roamingSettings;
  const enabled = roaming.get(CATEGORY_SETTING_ENABLED);
  const name = roaming.get(CATEGORY_SETTING_NAME);
  const color = roaming.get(CATEGORY_SETTING_COLOR);

  return {
    enabled: enabled === true,
    name: typeof name === "string" && name.trim() ? name.trim() : DEFAULT_CATEGORY_NAME,
    color: typeof color === "string" && color ? color : DEFAULT_CATEGORY_COLOR
  };
}

function saveRoamingSettings(): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.roamingSettings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(new Error(result.error?.message || uiText("outlook.einstellungen-konnten-nicht-gespeichert-werden")));
      }
    });
  });
}

function setCategoryStatus(text: string): void {
  setText("category-status", text);
}

function setupCategorySettings(): void {
  mailNotesCategorySettings = readCategorySettings();

  const enabled = document.getElementById("category-enabled") as HTMLInputElement | null;
  const name = document.getElementById("category-name") as HTMLInputElement | null;
  const color = document.getElementById("category-color") as HTMLSelectElement | null;

  if (!enabled || !name || !color) {
    return;
  }

  enabled.checked = mailNotesCategorySettings.enabled;
  name.value = mailNotesCategorySettings.name;
  color.value = mailNotesCategorySettings.color;

  const supported = categoryApiSupported();
  enabled.disabled = !supported;
  name.disabled = !supported || !enabled.checked;
  color.disabled = !supported || !enabled.checked;

  if (!supported) {
    setCategoryStatus(uiText("outlook.outlook-kategorien-werden-von-dieser-umgebung-nicht"));
    return;
  }

  const updateDependentControls = () => {
    name.disabled = !enabled.checked;
    color.disabled = !enabled.checked;
  };

  const persist = async (syncCurrentItem: boolean) => {
    const oldName = mailNotesCategorySettings.name;
    const newName = name.value.trim() || DEFAULT_CATEGORY_NAME;

    name.value = newName;
    mailNotesCategorySettings = {
      enabled: enabled.checked,
      name: newName,
      color: color.value || DEFAULT_CATEGORY_COLOR
    };

    // Einstellungsänderungen erzwingen genau eine neue Synchronisation.
    categoryLastSyncedHasNote = null;
    if (oldName !== newName) {
      categoryMasterCacheName = "";
    }

    Office.context.roamingSettings.set(CATEGORY_SETTING_ENABLED, mailNotesCategorySettings.enabled);
    Office.context.roamingSettings.set(CATEGORY_SETTING_NAME, mailNotesCategorySettings.name);
    Office.context.roamingSettings.set(CATEGORY_SETTING_COLOR, mailNotesCategorySettings.color);

    setCategoryStatus(uiText("outlook.speichert"));

    try {
      await saveRoamingSettings();
      setCategoryStatus("");

      if (mailNotesCategorySettings.enabled) {
        // Kategorie beim Aktivieren/Ändern der Einstellung sofort sicherstellen.
        // Dadurch erhalten wir auch unmittelbar eine aussagekräftige API-Fehlermeldung,
        // falls Outlook das Anlegen der Master-Kategorie verweigert.
        await ensureMasterCategoryExists(mailNotesCategorySettings);
      }

      if (syncCurrentItem) {
        await synchronizeMailNotesCategoryForCurrentItem(oldName !== newName ? oldName : "");
      }
    } catch (error) {
      setCategoryStatus(error instanceof Error ? error.message : String(error));
    }
  };

  enabled.onchange = () => {
    updateDependentControls();
    void persist(true);
  };

  name.onchange = () => {
    void persist(true);
  };

  name.onblur = () => {
    if (name.value.trim() !== mailNotesCategorySettings.name) {
      void persist(true);
    }
  };

  color.onchange = () => {
    void persist(true);
  };
}

function noteHasMailNotesContent(content: string, links: string): boolean {
  return Boolean(content.trim() || links.trim());
}

function getCurrentEditorHasMailNotesContent(): boolean {
  return noteHasMailNotesContent(
    getEditorText("note-content"),
    getEditorText("note-links")
  );
}

function officeAsyncToPromise<T>(
  invoke: (callback: (result: Office.AsyncResult<T>) => void) => void
): Promise<T> {
  return new Promise((resolve, reject) => {
    invoke((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(new Error(result.error?.message || uiText("outlook.outlook-kategorie-konnte-nicht-aktualisiert-werden")));
      }
    });
  });
}

async function ensureMasterCategoryExists(settings: MailNotesCategorySettings): Promise<void> {
  // Die Master-Kategorienliste ist eine relativ teure Outlook-API-Abfrage.
  // Innerhalb einer MailNotes-Sitzung müssen wir sie für denselben Namen nur
  // einmal prüfen. Das verhindert Office.js-Aufrufe bei jedem Autosave.
  if (categoryMasterCacheName === settings.name) {
    return;
  }

  const masterCategories = Office.context.mailbox.masterCategories;
  const categories = await officeAsyncToPromise<Office.CategoryDetails[]>((callback) =>
    masterCategories.getAsync(callback)
  );

  const exists = (categories || []).some(
    (category) => category.displayName.localeCompare(settings.name, undefined, { sensitivity: "accent" }) === 0
  );

  if (exists) {
    categoryMasterCacheName = settings.name;
    return;
  }

  const colorEnum = (Office.MailboxEnums.CategoryColor as any)[settings.color] ||
    Office.MailboxEnums.CategoryColor.Preset3;

  try {
    await officeAsyncToPromise<void>((callback) =>
      masterCategories.addAsync([
        {
          displayName: settings.name,
          color: colorEnum
        }
      ], callback)
    );
  } catch (error) {
    // Parallel geöffnete MailNotes-Fenster können dieselbe Kategorie gleichzeitig
    // anlegen. In diesem Fall reicht es, die Masterliste erneut zu prüfen.
    const after = await officeAsyncToPromise<Office.CategoryDetails[]>((callback) =>
      masterCategories.getAsync(callback)
    );
    const nowExists = (after || []).some(
      (category) => category.displayName.localeCompare(settings.name, undefined, { sensitivity: "accent" }) === 0
    );
    if (!nowExists) {
      throw error;
    }
  }

  categoryMasterCacheName = settings.name;
}

async function synchronizeMailNotesCategoryForCurrentItem(previousCategoryName: string = ""): Promise<void> {
  if (!categoryApiSupported()) {
    return;
  }

  if (categorySyncInProgress) {
    categorySyncPending = true;
    return;
  }

  categorySyncInProgress = true;

  try {
    do {
      categorySyncPending = false;

      const item = Office.context.mailbox.item as any;
      const categories = item?.categories;
      if (!categories) {
        return;
      }

      const settings = mailNotesCategorySettings;
      const hasNote = getCurrentEditorHasMailNotesContent();

      // Für die laufende Mail interessiert nur der Zustandswechsel
      // "keine Notiz" <-> "Notiz vorhanden". Normales Weiterschreiben in
      // einer bereits vorhandenen Notiz darf keinerlei Outlook-Category-API
      // mehr auslösen.
      if (!previousCategoryName &&
          categoryLastSyncedSequence === itemChangeSequence &&
          categoryLastSyncedHasNote === hasNote) {
        return;
      }

      // Ist die Option abgeschaltet, lassen wir vorhandene Kategorien bewusst
      // unangetastet. MailNotes entfernt dann weder alte Zuordnungen noch die
      // Master-Kategorie aus Outlook.
      if (!settings.enabled) {
        return;
      }

      if (hasNote) {
        await ensureMasterCategoryExists(settings);
      }

      const itemCategories = await officeAsyncToPromise<Office.CategoryDetails[]>((callback) =>
        categories.getAsync(callback)
      );
      const assigned = (itemCategories || []).map((category) => category.displayName);

      if (previousCategoryName && previousCategoryName !== settings.name &&
          assigned.some((value) => value === previousCategoryName)) {
        await officeAsyncToPromise<void>((callback) =>
          categories.removeAsync([previousCategoryName], callback)
        );
      }

      const isAssigned = assigned.some((value) => value === settings.name);
      const shouldBeAssigned = hasNote;

      if (shouldBeAssigned && !isAssigned) {
        await officeAsyncToPromise<void>((callback) =>
          categories.addAsync([settings.name], callback)
        );
      } else if (!shouldBeAssigned && isAssigned) {
        await officeAsyncToPromise<void>((callback) =>
          categories.removeAsync([settings.name], callback)
        );
      }

      categoryLastSyncedSequence = itemChangeSequence;
      categoryLastSyncedHasNote = shouldBeAssigned;
      previousCategoryName = "";
    } while (categorySyncPending);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    log("Kategorie konnte nicht synchronisiert werden:", message);
    fileLog("category sync error", { message });
    setCategoryStatus(uiText("outlook.category-error", { detail: message }));
  } finally {
    categorySyncInProgress = false;
  }
}

// Markdown-Prototyp: Die gespeicherte Notiz bleibt unveraenderter Klartext.
// Nur die Ansicht wird aus sicheren DOM-Textknoten aufgebaut (kein innerHTML).
let noteMarkdownEditing = false;
let noteMarkdownLinkDialogOpen = false;
let noteMarkdownImageDialogOpen = false;

// Kleine, sichere Inline-Markdown-Darstellung. Kein HTML-Parsing und keine
// Veraenderung des gespeicherten Texts. Verschachtelung von ** und * ist erlaubt.
// Nur sichere, explizite Web- und Mail-Links. Kein javascript:, data: usw.
function mnSafeNoteLinkUrl(value: string): string | null {
  try {
    const url = new URL(value);
    if (url.protocol !== "https:" && url.protocol !== "http:" && url.protocol !== "mailto:") return null;
    if (url.protocol !== "mailto:" && !url.hostname) return null;
    return url.href;
  } catch { return null; }
}

function noteTextColors(): Record<string, string> {
  return { gray: "#6e6e73", red: "#ba3535", orange: "#a85b00", green: "#218044",
    teal: "#087f83", blue: "#1769aa", violet: "#8051b0" };
}

function isNoteMarkdownEscaped(text: string, offset: number): boolean {
  let slashes = 0;
  while (offset > 0 && text[--offset] === "\\") slashes++;
  return slashes % 2 === 1;
}

function unescapeNoteMarkdown(text: string): string {
  return text.replace(/\\([!-/:-@\[-`{-~])/g, "$1");
}

type NoteColorSpan = { start: number; openEnd: number; closeStart: number; end: number; color: string; attribute: "color" | "size" };

// Normale Zeilen bilden einen Absatz. Leerzeilen, Listen, Ueberschriften,
// Zitate und Code begrenzen ihn; deren Steuerzeichen bleiben ausserhalb
// einer Textformatierung. Vorschau und Editor verwenden dieselben Grenzen.
function noteMarkdownStructuralPrefix(line: string): number {
  const heading = noteMarkdownHeading(line);
  if (heading) return heading[0].length - heading[2].length;
  return line.match(/^((?:[ \t]*(?:[-+*]|\d+[.)])[ \t]+(?:\[[ xX]\](?:[ \t]+|$))?|[ \t]{0,3}>[ \t]?))/)?.[1].length || 0;
}

function noteFormatRanges(source: string, start = 0, end = source.length): { start: number; end: number }[] {
  const blocks: { start: number; end: number; paragraph: boolean }[] = [];
  let position = 0, codeFence = "";
  for (const line of source.split("\n")) {
    const fence = /^```[a-zA-Z0-9_+-]*\s*$/.test(line) ? "```" : line.trim() === "/code" ? "/code" : "";
    if (fence) {
      codeFence = codeFence ? "" : fence;
      position += line.length + 1; continue;
    }
    const prefix = noteMarkdownStructuralPrefix(line);
    if (!codeFence && line.trim() && !/^\s*(?:---|___|\*\*\*)\s*$/.test(line)) {
      const previous = blocks[blocks.length - 1];
      if (!prefix && previous?.paragraph && previous.end + 1 === position) previous.end = position + line.length;
      else blocks.push({ start: position + prefix, end: position + line.length, paragraph: !prefix });
    }
    position += line.length + 1;
  }
  return blocks.flatMap(block => {
    const from = Math.max(start, block.start), to = Math.min(end, block.end);
    if (to <= from) return [];
    const text = source.slice(from, to);
    const leading = text.length - text.trimStart().length, trailing = text.trimEnd().length;
    return trailing > leading ? [{ start: from + leading, end: from + trailing }] : [];
  });
}

function noteColorSpans(source: string, attribute: "color" | "size" = "color"): NoteColorSpan[] {
  const spans: NoteColorSpan[] = [];
  for (const block of noteFormatRanges(source)) {
    const text = source.slice(block.start, block.end);
    const stack: { start: number; openEnd: number; color: string }[] = [];
    const tokens = attribute === "color" ? /`[^`]*`|\[color=(gray|red|orange|green|teal|blue|violet)\]|\[\/color\]/g
      : /`[^`]*`|\[size=(small|tiny)\]|\[\/size\]/g;
    let token: RegExpExecArray | null;
    while ((token = tokens.exec(text))) {
      if (isNoteMarkdownEscaped(text, token.index)) {
        if (token[0][0] === "`") tokens.lastIndex = token.index + 1;
        continue;
      }
      if (token[0][0] === "`") continue;
      if (token[1]) stack.push({ start: block.start + token.index, openEnd: block.start + tokens.lastIndex, color: token[1] });
      else {
        const opening = stack.pop();
        if (opening) spans.push({ ...opening, attribute, closeStart: block.start + token.index, end: block.start + tokens.lastIndex });
      }
    }
  }
  return spans;
}

function applyNoteTextColor(color: string, attribute: "color" | "size" = "color"): void {
  if (noteLock.readOnly) return;
  if (attribute === "size" ? !["default", "small", "tiny"].includes(color)
      : color !== "default" && !Object.prototype.hasOwnProperty.call(noteTextColors(), color)) return;
  const editor = document.getElementById("note-content");
  if (!editor || !noteMarkdownEditing) return;
  const chosen = getNoteEditorSelection(editor);
  if (!chosen || chosen.start === chosen.end) return;
  let source = getEditorText("note-content");
  const lines = noteFormatRanges(source, chosen.start, chosen.end);
  const originalSource = source;
  let selectionStart = chosen.start, selectionEnd = chosen.end, processed = false;
  for (const line of lines.reverse()) {
    const spans = noteColorSpans(source, attribute);
    const tags = spans.flatMap(span => [
      { start: span.start, end: span.openEnd }, { start: span.closeStart, end: span.end }
    ]);
    // Eine halb markierte Steuersequenz unveraendert lassen.
    if (tags.some(tag => (tag.start < line.start && line.start < tag.end) ||
        (tag.start < line.end && line.end < tag.end))) continue;
    const left = spans.filter(span => span.openEnd <= line.start && span.closeStart >= line.start)
      .sort((a, b) => a.start - b.start);
    const right = spans.filter(span => span.openEnd <= line.end && span.closeStart >= line.end)
      .sort((a, b) => a.start - b.start);
    let body = source.slice(line.start, line.end);
    for (const tag of tags.filter(tag => tag.start >= line.start && tag.end <= line.end).sort((a, b) => b.start - a.start)) {
      body = body.slice(0, tag.start - line.start) + body.slice(tag.end - line.start);
    }
    const open = color === "default" ? "" : "[" + attribute + "=" + color + "]";
    const close = color === "default" ? "" : "[/" + attribute + "]";
    const prefix = source.slice(0, line.start) + ("[/" + attribute + "]").repeat(left.length) + open;
    let updated = prefix + body + close + right.map(span => "[" + attribute + "=" + span.color + "]").join("") + source.slice(line.end);
    let from = prefix.length, to = from + body.length;
    // Beim Umfaerben einer ganzen Passage entstehen leere alte Huellen.
    const empty = attribute === "color" ? /\[color=(gray|red|orange|green|teal|blue|violet)\]\[\/color\]/
      : /\[size=(small|tiny)\]\[\/size\]/;
    let match: RegExpExecArray | null;
    while ((match = empty.exec(updated))) {
      const index = match.index, length = match[0].length;
      const adjust = (value: number) => value <= index ? value : Math.max(index, value - length);
      from = adjust(from); to = adjust(to);
      updated = updated.slice(0, index) + updated.slice(index + length);
    }
    const delta = updated.length - source.length;
    selectionEnd = processed ? selectionEnd + delta : to;
    processed = true;
    selectionStart = from;
    source = updated;
  }
  const indicator = document.querySelector<HTMLElement>(".note-format-color-icon");
  if (indicator && attribute === "color") indicator.style.borderBottomColor = color === "default" ? "currentColor" : noteTextColors()[color];
  if (source === originalSource) return;
  renderNotePersonHighlights(editor, undefined, source);
  editor.focus();
  setNoteEditorCaret(editor, Math.min(source.length, selectionStart));
  const selection = window.getSelection();
  const restored = selection?.getRangeAt(0).cloneRange();
  setNoteEditorCaret(editor, Math.min(source.length, Math.max(selectionStart, selectionEnd)));
  if (restored && selection?.rangeCount) {
    const end = selection.getRangeAt(0);
    restored.setEnd(end.startContainer, end.startOffset);
    selection.removeAllRanges(); selection.addRange(restored);
  }
  scheduleAutosave();
}

// Office/MicrosoftAjax ersetzt startsWith durch eine aeltere Variante,
// die das Positionsargument ignoriert. Positionsvergleiche deshalb lokal
// ausfuehren, ohne die von Office verwendeten Prototypen zu veraendern.
function noteTextStartsAt(text: string, value: string, offset: number): boolean {
  return text.slice(offset, offset + value.length) === value;
}

function noteMarkdownMarkerAt(text: string, offset: number): NoteMarkdownMarker | null {
  const followingStars = noteTextStartsAt(text, "***", offset)
    ? /\*+/.exec(text.slice(offset + 3))?.[0].length : 0;
  if (noteTextStartsAt(text, "***", offset) && followingStars === 2) return "*";
  if (noteTextStartsAt(text, "**", offset)) return "**";
  if (noteTextStartsAt(text, "~~", offset)) return "~~";
  if (noteTextStartsAt(text, "++", offset)) return "++";
  return text[offset] === "*" ? "*" : null;
}

// Marker in Code, Bildreferenzen und Link-Adressen sind keine Formatierung.
function noteMarkdownAtomEnd(text: string, offset: number): number {
  if (text[offset] === "`") {
    const closing = text.indexOf("`", offset + 1);
    if (closing > offset + 1) return closing + 1;
  }
  if (text[offset] === "!") {
    const image = NOTE_IMAGE_REFERENCE.exec(text.slice(offset));
    if (image?.index === 0) return offset + image[0].length;
  }
  if (text[offset] === "[") {
    const link = /^\[([^\]\n]+)\]\((https?:\/\/[^\s)]+|mailto:[^\s)]+)\)/i.exec(text.slice(offset));
    if (link && mnSafeNoteLinkUrl(link[2])) return offset + link[0].length;
  }
  return offset;
}

type NoteMarkdownFormatSpan = {
  start: number; openEnd: number; closeStart: number; end: number; marker: NoteMarkdownMarker
};

// Dieselben Marker und Grenzen wie die Vorschau auswerten. Farben und
// andere Formate bleiben dabei eigenstaendige, verschachtelbare Bereiche.
function noteMarkdownFormatSpans(source: string): NoteMarkdownFormatSpan[] {
  const result: NoteMarkdownFormatSpan[] = [];
  const visit = (text: string, base: number): void => {
    const colors = [...noteColorSpans(text), ...noteColorSpans(text, "size")];
    for (let cursor = 0; cursor < text.length;) {
      if (text[cursor] === "\\" && /^[!-/:-@\[-`{-~]$/.test(text[cursor + 1] || "")) { cursor += 2; continue; }
      const color = colors.find(span => span.start === cursor);
      if (color) {
        visit(text.slice(color.openEnd, color.closeStart), base + color.openEnd);
        cursor = color.end; continue;
      }
      const atomEnd = noteMarkdownAtomEnd(text, cursor);
      if (atomEnd > cursor) { cursor = atomEnd; continue; }
      const marker = noteMarkdownMarkerAt(text, cursor);
      if (marker && !(marker === "*" && !noteTextStartsAt(text, "***", cursor) &&
          (text[cursor - 1] === "*" || text[cursor + 1] === "*"))) {
        const closing = noteMarkdownMarkerEnd(text, cursor, marker);
        if (closing > cursor + marker.length) {
          result.push({ start: base + cursor, openEnd: base + cursor + marker.length,
            closeStart: base + closing, end: base + closing + marker.length, marker });
          visit(text.slice(cursor + marker.length, closing), base + cursor + marker.length);
          cursor = closing + marker.length; continue;
        }
      }
      cursor++;
    }
  };
  for (const block of noteFormatRanges(source)) visit(source.slice(block.start, block.end), block.start);
  return result;
}

function noteMarkdownMarkerEnd(text: string, opening: number, marker: NoteMarkdownMarker): number {
  for (let pos = opening + (noteTextStartsAt(text, "***", opening) ? 3 : marker.length); pos < text.length; pos++) {
    if (isNoteMarkdownEscaped(text, pos)) continue;
    const atomEnd = noteMarkdownAtomEnd(text, pos);
    if (atomEnd > pos) { pos = atomEnd - 1; continue; }
    if (!noteTextStartsAt(text, marker, pos)) continue;
    if (marker === "*") {
      if (text[pos + 1] === "*") continue;
      let runStart = pos;
      while (runStart > opening && text[runStart - 1] === "*") runStart--;
      // Zwei Sterne gehören zum inneren Fettdruck. Bei drei Sternen
      // schließen die ersten beiden fett und der letzte kursiv.
      if ((pos - runStart + 1) % 2 === 0) continue;
    }
    if (marker === "**" && text[pos + 2] === "*") continue;
    return pos;
  }
  return -1;
}

type NoteMarkdownRenderOptions = { title?: boolean; readOnly?: boolean; imageUrl?: (imageId: string) => string | null };

function appendNoteMarkdown(parent: Node, text: string, checkboxCounter: { value: number }, options: NoteMarkdownRenderOptions = {}): void {
  let cursor = 0;
  let plainStart = 0;
  const colors = [...noteColorSpans(text), ...noteColorSpans(text, "size")];
  const flushPlain = (end: number) => {
    if (end <= plainStart) return;
    const plain = text.slice(plainStart, end);
    if (options.title) parent.appendChild(document.createTextNode(plain));
    else appendNoteSemanticText(parent, plain);
  };
  while (cursor < text.length) {
    const character = text[cursor];
    if (character === "\\" && /^[!-/:-@\[-`{-~]$/.test(text[cursor + 1] || "")) {
      flushPlain(cursor);
      parent.appendChild(document.createTextNode(text[cursor + 1]));
      cursor += 2; plainStart = cursor;
      continue;
    }
    const color = colors.find(span => span.start === cursor);
    if (color) {
      flushPlain(cursor);
      const span = document.createElement("span");
      if (color.attribute === "size") {
        span.className = "note-text-size";
        span.dataset.noteSize = color.color;
      } else {
        span.className = "note-text-color";
        span.dataset.noteColor = color.color;
        span.style.color = noteTextColors()[color.color];
      }
      appendNoteMarkdown(span, text.slice(color.openEnd, color.closeStart), checkboxCounter, options);
      parent.appendChild(span);
      cursor = color.end; plainStart = cursor;
      continue;
    }
    if (!options.title && (character === "□" || character === "☑")) {
      flushPlain(cursor);
      const box = document.createElement("span");
      box.className = "note-markdown-checkbox";
      box.textContent = character;
      box.dataset.checkboxIndex = String(checkboxCounter.value++);
      parent.appendChild(box);
      cursor++;
      plainStart = cursor;
      continue;
    }
    if (!options.title && character === "!" && (options.imageUrl || noteImageState)) {
      const match = NOTE_IMAGE_REFERENCE.exec(text.slice(cursor));
      if (match?.index === 0) {
        const imageId = match[2].toLowerCase();
        const upload = options.imageUrl ? undefined : noteImageState?.uploads.get(imageId);
        const historicalUrl = options.imageUrl?.(imageId);
        if (options.imageUrl ? historicalUrl : upload || currentMailNotesId) {
          flushPlain(cursor);
          const image = document.createElement("img");
          image.className = "note-markdown-image";
          image.alt = unescapeNoteMarkdown(match[1]);
          image.src = historicalUrl || (upload
            ? "data:" + upload.mediaType + ";base64," + upload.dataBase64
            : typeof nativeStickyId !== "undefined" && nativeStickyId
              ? AgentUrl + "/sticky/image?" + new URLSearchParams({ id: nativeStickyId, token: nativeEditorToken, imageId }).toString()
              : AgentUrl + "/note/image?" + new URLSearchParams({ mailNotesId: currentMailNotesId, imageId }).toString());
          checkboxCounter.value += (match[0].match(/[□☑]/g) || []).length;
          parent.appendChild(image);
          cursor += match[0].length;
          plainStart = cursor;
          continue;
        }
      }
    }
    if (!options.title && character === "[") {
      const match = /^\[([^\]\n]+)\]\((https?:\/\/[^\s)]+|mailto:[^\s)]+)\)/i.exec(text.slice(cursor));
      if (match) {
        const href = mnSafeNoteLinkUrl(match[2]);
        if (href) {
          flushPlain(cursor);
          const anchor = document.createElement("a");
          anchor.className = "note-markdown-link";
          anchor.href = href;
          anchor.target = "_blank";
          anchor.rel = "noopener noreferrer";
          anchor.textContent = unescapeNoteMarkdown(match[1]);
          checkboxCounter.value += (match[1].match(/[□☑]/g) || []).length;
          parent.appendChild(anchor);
          cursor += match[0].length;
          plainStart = cursor;
          continue;
        }
      }
    }
    if (character === "`") {
      const closing = text.indexOf("`", cursor + 1);
      if (closing > cursor + 1) {
        flushPlain(cursor);
        const code = document.createElement("code");
        code.className = "note-markdown-inline-code";
        code.textContent = text.slice(cursor + 1, closing);
        // Auch Code darf Checkbox-Ordinale nicht verschieben.
        checkboxCounter.value += (code.textContent.match(/[□☑]/g) || []).length;
        parent.appendChild(code);
        cursor = closing + 1;
        plainStart = cursor;
        continue;
      }
    }
    // Drei Sterne können äußere Kursivschrift mit innerem Fettdruck
    // oder äußeren Fettdruck mit innerer Kursivschrift eröffnen.
    const marker = noteMarkdownMarkerAt(text, cursor);
    if (marker) {
      // Ein einzelnes * darf nicht Teil eines **-Markers sein.
      if (marker === "*" && !noteTextStartsAt(text, "***", cursor) &&
          (text[cursor - 1] === "*" || text[cursor + 1] === "*")) {
        cursor++;
        continue;
      }
      const closing = noteMarkdownMarkerEnd(text, cursor, marker);
      if (closing > cursor + marker.length) {
        flushPlain(cursor);
        const tag = marker === "**" ? "strong" : marker === "*" ? "em"
          : marker === "~~" ? "del" : "u";
        const element = document.createElement(tag);
        appendNoteMarkdown(element, text.slice(cursor + marker.length, closing), checkboxCounter, options);
        parent.appendChild(element);
        cursor = closing + marker.length;
        plainStart = cursor;
        continue;
      }
    }
    cursor++;
  }
  flushPlain(text.length);
}

function traceNoteMarkdownRender(view: HTMLElement, source: string): void {
  if (!diagnosticsEnabled) return;

  // Nur Fingerabdruecke und Struktur protokollieren, keine Notiztexte.
  const fingerprint = (value: string): string => {
    let hash = 2166136261;
    for (let index = 0; index < value.length; index++) {
      hash = Math.imul(hash ^ value.charCodeAt(index), 16777619);
    }
    return (hash >>> 0).toString(16);
  };
  const sequence = itemChangeSequence;
  const sourceHash = fingerprint(source);
  const report = (phase: string) => {
    if (!diagnosticsEnabled || sequence !== itemChangeSequence ||
        !view.isConnected || noteMarkdownEditing) return;
    mnMarkdownDiag("render-check", {
      phase,
      sequence,
      sourceHash,
      sourceLength: source.length,
      domHash: fingerprint(view.innerHTML),
      textHash: fingerprint(view.textContent || ""),
      textLength: view.textContent?.length ?? 0,
      rows: view.children.length,
      strong: view.querySelectorAll("strong").length,
      italic: view.querySelectorAll("em").length,
      images: view.querySelectorAll("img").length,
      hidden: view.hidden
    });
  };
  report("immediate");
  window.requestAnimationFrame(() => report("frame"));
}

// Aufgaben bleiben als portabler Markdown-Text gespeichert; nur die Ansicht
// verwendet dieselben Kaestchen wie die bisherigen Unicode-Checkboxen.
function setupNoteMarkdownViewEvents(editor: HTMLElement, markdownView: HTMLElement): void {
  markdownView.addEventListener("paste", (event) => pasteNoteImage(event, editor));
  setupNoteImageDrop(markdownView, editor);
  markdownView.addEventListener("click", (event) => {
    const checkbox = event.target instanceof Element
      ? event.target.closest<HTMLElement>(".note-markdown-checkbox") : null;
    if (checkbox) {
      if (checkbox.dataset.taskOffset !== undefined) {
        event.preventDefault();
        // Ein Doppelklick darf die Aufgabe nicht sofort wieder oeffnen.
        if (event.detail <= 1) toggleNotePreviewCheckbox(checkbox);
      }
      return;
    }
    const link = event.target instanceof Element
      ? event.target.closest<HTMLAnchorElement>("a.note-markdown-link") : null;
    if (link) {
      if (nativeEditorMode) {
        // Native WebViews do not all create target=_blank windows. Use the
        // existing host bridge so the URL opens in the system browser.
        event.preventDefault();
        window.open(link.href, "_blank");
      }
      return;
    }
    showNoteMarkdownEditor();
  });
  markdownView.addEventListener("dblclick", (event) => {
    const checkbox = event.target instanceof Element
      ? event.target.closest<HTMLElement>(".note-markdown-checkbox") : null;
    if (!checkbox) return;
    event.preventDefault();
    if (checkbox.dataset.taskOffset === undefined) toggleNotePreviewCheckbox(checkbox);
  });
  markdownView.addEventListener("keydown", (event) => {
    if (nativeEditorMode && event.target === markdownView && !event.isComposing &&
        event.ctrlKey !== event.metaKey && !event.altKey && !event.shiftKey && event.key.toLowerCase() === "v") {
      showNoteMarkdownEditor();
      return;
    }
    const checkbox = event.target instanceof HTMLElement
      ? event.target.closest<HTMLElement>(".note-markdown-task-checkbox") : null;
    if (!checkbox || ![" ", "Enter"].includes(event.key)) return;
    event.preventDefault();
    if (!event.repeat && toggleNotePreviewCheckbox(checkbox)) {
      // Die Vorschau wird nach jedem Toggle neu aufgebaut.
      markdownView.querySelector<HTMLElement>('[data-task-offset="' + checkbox.dataset.taskOffset + '"]')?.focus();
    }
  });
}

function createNoteTaskCheckbox(checked: boolean, sourceOffset: number, readOnly = false): HTMLElement {
  const box = document.createElement("span");
  box.className = "note-markdown-checkbox" + (readOnly ? "" : " note-markdown-task-checkbox");
  box.textContent = checked ? "☑" : "□";
  box.dataset.taskOffset = String(sourceOffset);
  box.dataset.noteSequence = String(itemChangeSequence);
  box.setAttribute("role", "checkbox");
  box.setAttribute("aria-checked", String(checked));
  box.setAttribute("aria-label", checked ? uiText("outlook.aufgabe-wieder-offnen") : uiText("outlook.aufgabe-abhaken"));
  if (readOnly) { box.setAttribute("aria-disabled", "true");box.setAttribute("aria-label", checked ? uiText("outlook.aufgabe-erledigt") : uiText("outlook.aufgabe-offen")); }
  else box.tabIndex = 0;
  return box;
}

function toggleNotePreviewCheckbox(checkbox: HTMLElement): boolean {
  if (noteLock.readOnly || autosaveSuppressed) return false;
  const source = getEditorText("note-content");
  let updated = source;
  if (checkbox.dataset.taskOffset !== undefined) {
    if (checkbox.dataset.noteSequence !== String(itemChangeSequence)) return false;
    const offset = Number(checkbox.dataset.taskOffset);
    if (!Number.isInteger(offset) || offset < 1 ||
        source[offset - 1] !== "[" || source[offset + 1] !== "]" ||
        !/^[ xX]$/.test(source[offset] || "")) return false;
    updated = source.slice(0, offset) + (source[offset] === " " ? "x" : " ") + source.slice(offset + 1);
  } else {
    const ordinal = Number(checkbox.dataset.checkboxIndex);
    if (!Number.isInteger(ordinal) || ordinal < 0) return false;
    let found = -1;
    updated = source.replace(/[□☑]/g, character => {
      found++;
      return found === ordinal ? (character === "□" ? "☑" : "□") : character;
    });
  }
  if (updated === source) return false;
  setEditorText("note-content", updated);
  scheduleAutosave();
  return true;
}

function renderNoteMarkdownView(source = getEditorText("note-content")): void {
  const view = document.getElementById("note-markdown-view");
  if (!view || noteMarkdownEditing) return;
  renderNoteMarkdownInto(view, source, { readOnly: noteLock.readOnly });
  traceNoteMarkdownRender(view, source);
}

function noteMarkdownHeading(line: string): RegExpMatchArray | null {
  const heading = line.match(/^[ \t]{0,3}(#{1,3})[ \t]+(\S.*)$/);
  if (heading) return heading;
  // Accept compact headings when the text starts with matching inline emphasis.
  const compact = line.match(/^[ \t]{0,3}(#{1,3})(\*{1,3}[^*\s].*)$/);
  if (!compact) return null;
  const text = compact[2];
  const marker = noteMarkdownMarkerAt(text, 0);
  return marker && noteMarkdownMarkerEnd(text, 0, marker) > marker.length ? compact : null;
}

function renderStickyTitle(parent: Node, source: string, plainOnly = false): number {
  const heading = noteMarkdownHeading(source);
  if (plainOnly && !heading) parent.textContent = source;
  else appendNoteMarkdown(parent, heading?.[2] ?? source, { value: 0 }, { title: true });
  return heading?.[1].length ?? 0;
}

function renderNoteMarkdownInto(view: HTMLElement, source: string, options: NoteMarkdownRenderOptions = {}): void {
  if (!source) {
    view.textContent = uiText("outlook.fur-diese-e-mail-existiert-noch-keine");
    view.classList.add("note-markdown-empty");
    return;
  }
  view.classList.remove("note-markdown-empty");
  // Erst vollstaendig abseits des sichtbaren WebView-DOM aufbauen.
  // Keine Zwischenzustaende mit teilweise eingefuegten Markdown-Zeilen.
  const rendered = document.createDocumentFragment();
  const checkboxCounter = { value: 0 };
  const lines = source.split("\n");
  let inCode = false;
  let codeLines: string[] = [];
  let codeLanguage = "";
  const appendCode = () => {
    const pre = document.createElement("pre");
    pre.className = "note-markdown-code";
    if (codeLanguage) pre.dataset.language = codeLanguage;
    const code = document.createElement("code");
    const content = codeLines.join("\n");
    code.textContent = content;
    // Checkbox-Indizes muessen auch ueber Codebloecke hinweg stabil bleiben.
    checkboxCounter.value += (content.match(/[□☑]/g) || []).length;
    pre.appendChild(code);
    rendered.appendChild(pre);
    codeLines = [];
    codeLanguage = "";
  };
  let paragraphLines: string[] = [];
  const appendParagraph = () => {
    if (!paragraphLines.length) return;
    const paragraph = document.createElement("div");
    paragraph.className = "note-markdown-line note-markdown-paragraph";
    appendNoteMarkdown(paragraph, paragraphLines.join("\n"), checkboxCounter, options);
    rendered.appendChild(paragraph);
    paragraphLines = [];
  };
  let sourceOffset = 0;
  for (const line of lines) {
    const lineOffset = sourceOffset;
    sourceOffset += line.length + 1;
    const fence = line.match(/^```([a-zA-Z0-9_+-]*)\s*$/);
    const slashFence = line.trim() === "/code";
    if (inCode) {
      if (slashFence || fence) { appendCode(); inCode = false; }
      else codeLines.push(line);
      continue;
    }
    if (slashFence || fence) {
      appendParagraph();
      inCode = true;
      codeLanguage = fence?.[1] || "";
      continue;
    }
    const row = document.createElement("div");
    row.className = "note-markdown-line";
    const task = line.match(/^([ \t]*(?:[-+*]|\d+[.)])[ \t]+)\[([ xX])\](?:[ \t]+(.*)|$)/);
    const heading = noteMarkdownHeading(line);
    const quote = line.match(/^[ \t]{0,3}> ?(.*)$/);
    const unordered = line.match(/^[ \t]*[-+*] (.+)$/);
    const ordered = line.match(/^[ \t]*(\d+)[.)] (.+)$/);
    const rule = /^\s*(?:---|___|\*\*\*)\s*$/.test(line);
    if (line.trim() && !task && !heading && !quote && !unordered && !ordered && !rule) {
      paragraphLines.push(line);
      continue;
    }
    appendParagraph();
    if (task || unordered || ordered) {
      const indent = line.match(/^[ \t]*/)?.[0] || "";
      if (indent) row.style.marginInlineStart = (indent.replace(/\t/g, "  ").length * 0.75) + "em";
    }
    if (task) {
      row.classList.add("note-markdown-task");
      row.appendChild(createNoteTaskCheckbox(task[2] !== " ", lineOffset + task[1].length + 1, options.readOnly));
      row.appendChild(document.createTextNode(" "));
      appendNoteMarkdown(row, task[3] || "", checkboxCounter, options);
    } else if (heading) {
      row.classList.add("note-markdown-heading", `note-markdown-h${heading[1].length}`);
      appendNoteMarkdown(row, heading[2], checkboxCounter, options);
    } else if (rule) {
      row.classList.add("note-markdown-rule");
      row.appendChild(document.createElement("hr"));
    } else if (quote) {
      row.classList.add("note-markdown-quote");
      appendNoteMarkdown(row, quote[1], checkboxCounter, options);
    } else if (unordered || ordered) {
      row.classList.add("note-markdown-list");
      const prefix = document.createElement("span");
      prefix.className = "note-markdown-list-marker";
      prefix.textContent = ordered ? `${ordered[1]}.` : "•";
      row.appendChild(prefix);
      appendNoteMarkdown(row, (ordered || unordered)![2] || unordered![1], checkboxCounter, options);
    } else {
      appendNoteMarkdown(row, line, checkboxCounter, options);
    }
    rendered.appendChild(row);
  }
  appendParagraph();
  // Unvollstaendiger Codeblock bleibt sichtbar, statt Inhalt zu verlieren.
  if (inCode) appendCode();
  // A block's default font creates a minimum line box even if every visible
  // character on a wrapped line is smaller. Lower that strut only for sized
  // blocks, while explicitly retaining the standard size of unsized runs.
  for (const row of Array.from(rendered.querySelectorAll<HTMLElement>(".note-markdown-line"))) {
    if (row.classList.contains("note-markdown-heading") || !row.querySelector("[data-note-size]")) continue;
    row.dataset.noteLineSize = row.querySelector('[data-note-size="tiny"]') ? "tiny" : "small";
    const preserveNormal = (parent: Node): void => {
      for (const node of Array.from(parent.childNodes)) {
        if (node instanceof HTMLElement && node.dataset.noteSize) continue;
        if (node instanceof HTMLElement && node.querySelector("[data-note-size]")) preserveNormal(node);
        else {
          const run = document.createElement("span");
          run.className = "note-normal-text";
          parent.insertBefore(run, node);run.appendChild(node);
        }
      }
    };
    preserveNormal(row);
  }
  view.replaceChildren(rendered);
}

function showNoteMarkdownEditor(): void {
  if (noteLock.readOnly) return;
  if (noteMarkdownEditing) return;
  const editor = document.getElementById("note-content") as HTMLElement | null;
  const view = document.getElementById("note-markdown-view");
  if (!editor || !view) return;
  noteMarkdownEditing = true;
  view.hidden = true;
  editor.hidden = false;
  editor.focus();
  const selection = window.getSelection();
  if (!selection?.rangeCount || !editor.contains(selection.getRangeAt(0).commonAncestorContainer)) {
    setNoteEditorCaret(editor, getEditorText("note-content").length);
  }
}

function showNoteMarkdownView(): void {
  const editor = document.getElementById("note-content");
  const view = document.getElementById("note-markdown-view");
  if (!editor || !view) return;
  // Den Klartext vor dem Ausblenden erfassen und normalisieren. Versteckte
  // contenteditables liefern je nach WebView kein verlaessliches innerText.
  const source = getEditorText("note-content");
  if (!Array.from(pendingNoteAutocomplete).some(job => job.editor === editor && job.sequence === itemChangeSequence)) {
    renderNotePersonHighlights(editor, undefined, source);
  }
  noteMarkdownEditing = false;
  renderNoteMarkdownView(source);
  editor.hidden = true;
  view.hidden = false;
}

type NoteMarkdownMarker = "*" | "**" | "~~" | "++";

function mnMarkdownDiag(stage: string, data: Record<string, unknown>): void {
  // Keine Notizinhalte protokollieren; ausschliesslich Marker und Positionen.
  try { mnPerfAppend(`[MN-MD] ${stage} ${JSON.stringify(data)}`); } catch { /* Diagnose optional */ }
}

function applyNoteMarkdownFormat(marker: NoteMarkdownMarker): void {
  if (noteLock.readOnly) return;
  const editor = document.getElementById("note-content");
  const selection = window.getSelection();
  if (!editor || !selection || !noteMarkdownEditing) return;
  const chosen = getNoteEditorSelection(editor);
  if (!chosen || chosen.start === chosen.end) return;
  let source = getEditorText("note-content");
  const blocks = noteFormatRanges(source, chosen.start, chosen.end);
  const formats = noteMarkdownFormatSpans(source);
  const target = formats.filter(span => span.marker === marker);
  const tokens = target.flatMap(span => [
    { start: span.start, end: span.openEnd }, { start: span.closeStart, end: span.end }
  ]);
  const metadata = new Uint8Array(source.length), covered = new Uint8Array(source.length);
  for (const span of [...formats, ...noteColorSpans(source), ...noteColorSpans(source, "size")]) {
    metadata.fill(1, span.start, span.openEnd); metadata.fill(1, span.closeStart, span.end);
  }
  for (const span of target) covered.fill(1, span.openEnd, span.closeStart);
  let visible = false, remove = true;
  for (const block of blocks) {
    for (let index = block.start; index < block.end; index++) {
      if (metadata[index] || /\s/.test(source[index])) continue;
      visible = true;
      if (!covered[index]) remove = false;
    }
  }
  if (!visible) return;
  const metadataOnly = (start: number, end: number): boolean => {
    for (let index = start; index < end; index++) {
      if (!metadata[index] && !/\s/.test(source[index])) return false;
    }
    return true;
  };
  let restoredStart = chosen.start, restoredEnd = chosen.end, processed = false;
  for (const block of blocks.reverse()) {
    let from = block.start, to = block.end, expanded = true;
    // Ganze formatierte Passagen mitsamt deren Zielmarkern erfassen, auch
    // wenn Farb- oder andere Formatmarker zwischen Text und Zielmarker liegen.
    while (expanded) {
      expanded = false;
      for (const span of target) {
        if (span.openEnd <= from && from <= span.closeStart && metadataOnly(span.openEnd, from)) {
          from = span.start; expanded = true;
        }
        if (span.openEnd <= to && to <= span.closeStart && metadataOnly(to, span.closeStart)) {
          to = span.end; expanded = true;
        }
      }
    }
    if (!remove) {
      // Direkt benachbarte gleich formatierte Bereiche verbinden, statt
      // mehrdeutige Ketten wie **alt****neu** entstehen zu lassen.
      const before = target.find(span => span.end === from);
      const after = target.find(span => span.start === to);
      if (before) from = before.closeStart;
      if (after) to = after.openEnd;
    }
    const tags = formats.flatMap(span => [
      { start: span.start, end: span.openEnd }, { start: span.closeStart, end: span.end }
    ]);
    if (tags.some(tag => (tag.start < from && from < tag.end) || (tag.start < to && to < tag.end))) continue;
    const left = target.filter(span => span.openEnd <= from && span.closeStart >= from);
    const right = target.filter(span => span.openEnd <= to && span.closeStart >= to);
    let body = source.slice(from, to);
    for (const token of tokens.filter(token => token.start >= from && token.end <= to).sort((a, b) => b.start - a.start)) {
      body = body.slice(0, token.start - from) + body.slice(token.end - from);
    }
    const opening = remove ? marker.repeat(left.length) : left.length ? "" : marker;
    const closing = remove ? marker.repeat(right.length) : right.length ? "" : marker;
    const prefix = source.slice(0, from) + opening;
    const updated = prefix + body + closing + source.slice(to);
    const delta = updated.length - source.length;
    restoredStart = prefix.length;
    restoredEnd = processed ? restoredEnd + delta : restoredStart + body.length;
    processed = true;
    source = updated;
  }
  if (!processed || source === getEditorText("note-content")) return;
  renderNotePersonHighlights(editor, undefined, source);
  editor.focus();
  setNoteEditorCaret(editor, restoredStart);
  const range = selection.getRangeAt(0).cloneRange();
  setNoteEditorCaret(editor, restoredEnd);
  const last = selection.getRangeAt(0);
  range.setEnd(last.startContainer, last.startOffset);
  selection.removeAllRanges(); selection.addRange(range);
  mnMarkdownDiag("rewrite", { marker, remove, blocks: blocks.length });
  scheduleAutosave();
}

// Die Toolbar verwendet dieselbe Toggle-Funktion wie die Tastatur.
// Keine Eingriffe in den Editor waehrend des Tippens.
function setNoteToolSelection(editor: HTMLElement, start: number, end = start): void {
  editor.focus();
  setNoteEditorCaret(editor, start);
  const selection = window.getSelection();
  if (!selection?.rangeCount) return;
  const range = selection.getRangeAt(0).cloneRange();
  setNoteEditorCaret(editor, end);
  const last = selection.getRangeAt(0);
  range.setEnd(last.startContainer, last.startOffset);
  selection.removeAllRanges(); selection.addRange(range);
}

function applyNoteTaskList(checked: boolean): void {
  if (noteLock.readOnly) return;
  applyNoteListStyle(checked ? "done" : "open");
}

function applyNoteMarkdownEscape(): void {
  if (noteLock.readOnly) return;
  const editor = document.getElementById("note-content");
  if (!editor || !noteMarkdownEditing) return;
  const selected = getNoteEditorSelection(editor);
  if (!selected || selected.start === selected.end) return;
  const source = getEditorText("note-content"), text = source.slice(selected.start, selected.end);
  const punctuation = /^[!-/:-@\[-`{-~]$/;
  const tokens: { value: string; escaped: boolean; punctuation: boolean }[] = [];
  for (let index = 0; index < text.length; index++) {
    if (text[index] === "\\" && punctuation.test(text[index + 1] || "")) {
      tokens.push({ value: text[++index], escaped: true, punctuation: true });
    } else tokens.push({ value: text[index], escaped: false, punctuation: punctuation.test(text[index]) });
  }
  const marks = tokens.filter(token => token.punctuation);
  if (!marks.length) return;
  const remove = marks.every(token => token.escaped);
  const body = tokens.map(token => (token.punctuation && !remove ? "\\" : "") + token.value).join("");
  renderNotePersonHighlights(editor, undefined, source.slice(0, selected.start) + body + source.slice(selected.end));
  setNoteToolSelection(editor, selected.start, selected.start + body.length);
  scheduleAutosave();
}

function setupNoteFormatToolbar(editor: HTMLElement): void {
  const toolbar = document.getElementById("note-format-toolbar") as HTMLElement | null;
  if (!toolbar) return;
  // Die Leiste wird an body gehaengt, damit overflow der Editor-Huelle
  // weder die Leiste noch das H-Menue abschneiden kann.
  document.body.appendChild(toolbar);
  const headingToggle = document.getElementById("note-format-heading-toggle") as HTMLButtonElement | null;
  const headingMenu = document.getElementById("note-format-heading-menu") as HTMLElement | null;
  const taskToggle = document.getElementById("note-format-task-toggle");
  const taskMenu = document.getElementById("note-format-task-menu");
  const closeTask = (): void => {
    if (taskMenu) taskMenu.hidden = true;
    taskToggle?.setAttribute("aria-expanded", "false");
  };
  const listToggle = document.getElementById("note-format-list-toggle");
  const listMenu = document.getElementById("note-format-list-menu");
  const closeList = (): void => {
    if (listMenu) listMenu.hidden = true;
    listToggle?.setAttribute("aria-expanded", "false");
  };
  const colorToggle = document.getElementById("note-format-color-toggle");
  const colorMenu = document.getElementById("note-format-color-menu");
  const closeColor = (): void => {
    if (colorMenu) colorMenu.hidden = true;
    colorToggle?.setAttribute("aria-expanded", "false");
  };
  const closeHeading = (): void => {
    if (headingMenu) headingMenu.hidden = true;
    if (headingToggle) headingToggle.setAttribute("aria-expanded", "false");
  };
  const positionMenus = (): void => {
    const viewportWidth = document.documentElement.clientWidth;
    const viewportHeight = document.documentElement.clientHeight;
    const toolbarRect = toolbar.getBoundingClientRect();
    for (const [toggle, menu] of [[headingToggle, headingMenu], [listToggle, listMenu], [taskToggle, taskMenu]]) {
      if (!toggle || !menu || menu.hidden) continue;
      const below = Math.max(0, viewportHeight - toolbarRect.bottom - 11);
      const above = Math.max(0, toolbarRect.top - 11);
      menu.style.maxHeight = `${Math.max(28, Math.max(below, above))}px`;
      const rect = menu.getBoundingClientRect();
      const left = Math.max(6, Math.min(toggle.getBoundingClientRect().left, viewportWidth - rect.width - 6));
      const preferredTop = rect.height <= below || below >= above
        ? toolbarRect.bottom + 5 : toolbarRect.top - rect.height - 5;
      const top = Math.max(6, Math.min(preferredTop, viewportHeight - rect.height - 6));
      menu.style.left = `${left}px`;
      menu.style.top = `${top}px`;
    }
  };
  const update = (): void => {
    const selection = window.getSelection();
    if (noteLock.readOnly || !noteMarkdownEditing || !selection || selection.isCollapsed || selection.rangeCount === 0 ||
        !editor.contains(selection.getRangeAt(0).commonAncestorContainer) ||
        selection.toString().length === 0) {
      toolbar.hidden = true;
      closeHeading(); closeColor(); closeList(); closeTask();
      return;
    }
    const range = selection.getRangeAt(0);
    const imageButton = toolbar.querySelector<HTMLButtonElement>("[data-md-image]");
    if (imageButton) imageButton.disabled = noteLock.readOnly || !noteImageState || autosaveSuppressed;
    const rect = range.getBoundingClientRect();
    if (!rect.width && !rect.height) { toolbar.hidden = true; closeHeading(); closeColor(); closeList(); closeTask(); return; }
    toolbar.hidden = false;
    // Viewport statt Editorgrenzen; niemals die Auswahl ueberlagern.
    const gap = 7;
    // Die Taskpane-Breite begrenzt die Leiste, nicht die Editor-Breite.
    // Flex-Wrap darf bei schmaler Taskpane eine zweite Zeile erzeugen.
    const viewportWidth = document.documentElement.clientWidth;
    const viewportHeight = document.documentElement.clientHeight;
    const width = toolbar.getBoundingClientRect().width;
    const height = toolbar.getBoundingClientRect().height;
    const left = Math.max(6, Math.min(viewportWidth - width - 6, rect.left));
    const above = rect.top - height - gap;
    const below = rect.bottom + gap;
    const top = above >= 6 ? above : below + height <= viewportHeight - 6 ? below
      : Math.max(6, Math.min(viewportHeight - height - 6, below));
    toolbar.style.left = `${left}px`;
    toolbar.style.top = `${top}px`;
    positionMenus();
  };
  document.addEventListener("selectionchange", () => window.requestAnimationFrame(update));
  window.addEventListener("resize", update);
  window.addEventListener("scroll", update, true);
  editor.addEventListener("keyup", update);
  editor.addEventListener("mouseup", update);
  editor.addEventListener("blur", () => {
    // Ein Klick auf die Leiste darf die Auswahl nicht verstecken.
    window.requestAnimationFrame(update);
  });
  // Verhindert, dass Button-Mousedown die Auswahl im Editor aufhebt.
  toolbar.addEventListener("mousedown", (event) => event.preventDefault());
  headingToggle?.addEventListener("click", (event) => {
    event.stopPropagation();
    if (!headingMenu) return;
    closeColor(); closeList(); closeTask();
    headingMenu.hidden = !headingMenu.hidden;
    headingToggle.setAttribute("aria-expanded", String(!headingMenu.hidden));
    positionMenus();
  });
  colorToggle?.addEventListener("click", event => {
    event.stopPropagation();
    if (!colorMenu) return;
    closeHeading(); closeList(); closeTask();
    colorMenu.hidden = !colorMenu.hidden;
    colorToggle.setAttribute("aria-expanded", String(!colorMenu.hidden));
  });
  listToggle?.addEventListener("click", event => {
    event.stopPropagation();
    if (!listMenu) return;
    closeHeading(); closeColor(); closeTask();
    listMenu.hidden = !listMenu.hidden;
    listToggle.setAttribute("aria-expanded", String(!listMenu.hidden));
    positionMenus();
  });
  taskToggle?.addEventListener("click", event => {
    event.stopPropagation();
    if (!taskMenu) return;
    closeHeading(); closeColor(); closeList();
    taskMenu.hidden = !taskMenu.hidden;
    taskToggle.setAttribute("aria-expanded", String(!taskMenu.hidden));
    positionMenus();
  });
  toolbar.addEventListener("click", (event) => {
    const button = (event.target as Element).closest("button") as HTMLButtonElement | null;
    if (!button || button === headingToggle || button === colorToggle || button === listToggle || button === taskToggle) return;
    const marker = button.dataset.mdFormat as NoteMarkdownMarker | undefined;
    if (button.disabled) return;
    if (button.dataset.mdTask) applyNoteTaskList(button.dataset.mdTask === "done");
    else if (button.dataset.mdEscape) applyNoteMarkdownEscape();
    else if (button.dataset.mdImage) openNoteImageDialog(editor);
    else if (button.dataset.mdColor) applyNoteTextColor(button.dataset.mdColor);
    else if (button.dataset.mdSize) applyNoteTextColor(button.dataset.mdSize, "size");
    else if (marker) applyNoteMarkdownFormat(marker);
    else if (button.dataset.mdLink) openNoteMarkdownLinkDialog(editor);
    else if (button.dataset.mdCode) applyNoteMarkdownInlineCode();
    else if (button.dataset.mdBlock) applyNoteMarkdownBlock(button.dataset.mdBlock);
    closeHeading(); closeColor(); closeList(); closeTask();
    update();
  });
  document.addEventListener("pointerdown", (event) => {
    if (!toolbar.contains(event.target as Node)) { closeHeading(); closeColor(); closeList(); closeTask(); }
  });
  toolbar.addEventListener("keydown", event => {
    if (event.key === "Escape") {
      event.preventDefault(); closeHeading(); closeColor(); closeList(); closeTask(); editor.focus();
    }
  });
}

// Link-Dialog: Auswahl vor dem Fokuswechsel sichern; der Editor bleibt
// sichtbar, bis der Dialog geschlossen wird. Keine Inhalte in Diagnose-Logs.
function openNoteMarkdownLinkDialog(editor: HTMLElement): void {
  const selection = window.getSelection();
  if (noteLock.readOnly || !noteMarkdownEditing || !selection || selection.isCollapsed || !selection.rangeCount) return;
  const original = selection.getRangeAt(0);
  if (!editor.contains(original.commonAncestorContainer)) return;
  const chosen = original.toString();
  if (!chosen || chosen.includes("\n") || chosen.includes("[") || chosen.includes("]")) return;
  if (document.getElementById("note-md-link-dialog")) return;
  const savedRange = original.cloneRange();
  noteMarkdownLinkDialogOpen = true;
  const backdrop = document.createElement("div");
  backdrop.id = "note-md-link-dialog";
  backdrop.className = "note-md-link-backdrop";
  const panel = document.createElement("div");
  panel.className = "note-md-link-panel";
  panel.setAttribute("role", "dialog");
  panel.setAttribute("aria-modal", "true");
  panel.setAttribute("aria-label", uiText("outlook.link-einfugen"));
  const heading = document.createElement("div");
  heading.className = "note-md-link-title";
  heading.textContent = uiText("outlook.link-einfugen");
  const label = document.createElement("label");
  label.textContent = uiText("outlook.adresse-https-http-oder-mailto");
  const input = document.createElement("input");
  input.type = "url";
  input.placeholder = "https://";
  input.setAttribute("aria-label", uiText("outlook.linkadresse"));
  const error = document.createElement("div");
  error.className = "note-md-link-error";
  error.setAttribute("role", "alert");
  const actions = document.createElement("div");
  actions.className = "note-md-link-actions";
  const cancel = document.createElement("button");
  cancel.type = "button";
  cancel.textContent = uiText("outlook.abbrechen");
  const confirm = document.createElement("button");
  confirm.type = "button";
  confirm.textContent = uiText("outlook.einfugen");
  const close = (): void => {
    backdrop.remove();
    noteMarkdownLinkDialogOpen = false;
    editor.focus();
    const current = window.getSelection();
    current?.removeAllRanges();
    current?.addRange(savedRange);
  };
  cancel.addEventListener("click", close);
  backdrop.addEventListener("click", (event) => { if (event.target === backdrop) close(); });
  backdrop.addEventListener("keydown", (event) => {
    if (event.key === "Escape") { event.preventDefault(); close(); }
    if (event.key === "Enter") { event.preventDefault(); confirm.click(); }
  });
  confirm.addEventListener("click", () => {
    const href = mnSafeNoteLinkUrl(input.value.trim());
    if (!href || /[()\s]/.test(input.value.trim())) {
      error.textContent = uiText("outlook.bitte-eine-gultige-url-ohne-leerzeichen-oder");
      input.focus();
      return;
    }
    // Vor einer Änderung prüfen, ob die Auswahl noch im Editor existiert.
    if (!editor.contains(savedRange.commonAncestorContainer) || savedRange.toString() !== chosen) {
      error.textContent = uiText("outlook.die-textauswahl-hat-sich-geandert-bitte-erneut");
      return;
    }
    const replacement = `[${chosen}](${href})`;
    savedRange.deleteContents();
    const inserted = document.createTextNode(replacement);
    savedRange.insertNode(inserted);
    backdrop.remove();
    noteMarkdownLinkDialogOpen = false;
    editor.focus();
    const restored = document.createRange();
    restored.setStart(inserted, 1);
    restored.setEnd(inserted, 1 + chosen.length);
    const current = window.getSelection();
    current?.removeAllRanges();
    current?.addRange(restored);
    scheduleAutosave();
  });
  label.appendChild(input);
  actions.append(cancel, confirm);
  panel.append(heading, label, error, actions);
  backdrop.appendChild(panel);
  document.body.appendChild(backdrop);
  input.focus();
}

function renumberNoteLists(editor: HTMLElement, insertion?: { source: string; caret: number }): void {
  const source = insertion?.source ?? getEditorText("note-content");
  const selection = insertion ? { start: insertion.caret, end: insertion.caret } : getNoteEditorSelection(editor);
  const counters = new Map<number, number>();
  const edits: { start: number; end: number; number: string }[] = [];
  if (!selection) return;
  let inCode = false, offset = 0, runStart = -1;
  let runEdits: typeof edits = [];
  const finishRun = (end: number) => {
    if (runStart >= 0 && selection.start >= runStart && selection.start <= end) {
      runEdits.forEach(edit => edits.push(edit));
    }
    runStart = -1;
    runEdits = [];
    counters.clear();
  };
  for (const line of source.split("\n")) {
    const start = offset;
    offset += line.length + 1;
    if (/^```[a-zA-Z0-9_+-]*\s*$/.test(line) || line.trim() === "/code") {
      inCode = !inCode;
      finishRun(start);
    }
    if (inCode || !line.trim()) continue;
    const match = line.match(/^([ \t]*)(\d+)[.)][ \t]+/);
    if (!match) {
      finishRun(start);
      continue;
    }
    if (runStart < 0) runStart = start;
    const depth = match[1].replace(/\t/g, "  ").length;
    counters.forEach((_number, indent) => { if (indent > depth) counters.delete(indent); });
    const number = (counters.get(depth) || 0) + 1;
    counters.set(depth, number);
    if (String(number) !== match[2]) {
      runEdits.push({ start: start + match[1].length, end: start + match[1].length + match[2].length, number: String(number) });
    }
  }
  finishRun(source.length);
  if (!edits.length && !insertion) return;

  const mapOffset = (position: number) => {
    let delta = 0;
    for (const edit of edits) {
      if (position <= edit.start) break;
      if (position < edit.end) return edit.start + delta + Math.min(position - edit.start, edit.number.length);
      delta += edit.number.length - (edit.end - edit.start);
    }
    return position + delta;
  };
  let next = 0, replacement = "";
  for (const edit of edits) {
    replacement += source.slice(next, edit.start) + edit.number;
    next = edit.end;
  }
  renderNotePersonHighlights(editor, undefined, replacement + source.slice(next));
  setNoteToolSelection(editor, mapOffset(selection.start), mapOffset(selection.end));
}

function handleNoteListKey(editor: HTMLElement, event: KeyboardEvent): boolean {
  if (event.defaultPrevented || event.isComposing || event.altKey || event.metaKey || event.ctrlKey ||
      noteLock.readOnly || !noteMarkdownEditing || autosaveSuppressed) return false;
  if (event.key !== "Tab" && (event.key !== "Enter" || event.shiftKey)) return false;
  const selection = getNoteEditorSelection(editor);
  if (!selection) return false;
  const source = getEditorText("note-content");
  const start = selection.start === 0 ? 0 : source.lastIndexOf("\n", selection.start - 1) + 1;
  const next = source.indexOf("\n", start);
  const end = next < 0 ? source.length : next;
  const line = source.slice(start, end);
  let inCode = false;
  for (const before of source.slice(0, start).split("\n")) {
    if (/^```[a-zA-Z0-9_+-]*\s*$/.test(before) || before.trim() === "/code") inCode = !inCode;
  }
  if (inCode || /^```/.test(line) || line.trim() === "/code") return false;
  const list = line.match(/^([ \t]*)([-+*]|(\d+)([.)]))[ \t]+(\[[ xX]\](?:[ \t]+|$))?/);

  if (event.key === "Tab") {
    if (!list) return false;
    const indent = list[1];
    const remove = event.shiftKey ? (indent.startsWith("\t") ? 1 : Math.min(2, indent.match(/^ */)?.[0].length || 0)) : 0;
    event.preventDefault();
    if (event.shiftKey && !remove) return true;
    const added = event.shiftKey ? "" : "  ";
    renderNotePersonHighlights(editor, undefined, source.slice(0, start) + added + source.slice(start + remove));
    setNoteToolSelection(editor, Math.max(start, selection.start + added.length - remove),
      Math.max(start, selection.end + added.length - remove));
    scheduleAutosave();
    return true;
  }

  event.preventDefault();
  if (list && !line.slice(list[0].length).trim() && selection.start === selection.end) {
    renderNotePersonHighlights(editor, undefined, source.slice(0, start) + source.slice(end));
    setNoteToolSelection(editor, start);
    if (list[3]) renumberNoteLists(editor);
    scheduleAutosave();
    return true;
  }
  let insertion = "\n\n";
  if (list && selection.start >= start + list[0].length && selection.end <= end) {
    const marker = list[3] ? String(Number(list[3]) + 1) + list[4] : list[2];
    insertion = "\n" + list[1] + marker + " " + (list[5] ? "[ ] " : "");
  }
  if (list?.[3] && insertion !== "\n\n" && end !== source.length) {
    renumberNoteLists(editor, {
      source: source.slice(0, selection.start) + insertion + source.slice(selection.end),
      caret: selection.start + insertion.length,
    });
    scheduleAutosave();
    return true;
  }
  let inserted: boolean;
  if (insertion === "\n\n") {
    const separator = document.queryCommandValue("defaultParagraphSeparator") || "div";
    try {
      inserted = document.execCommand("defaultParagraphSeparator", false, "p") && document.execCommand("insertParagraph");
    } finally {
      document.execCommand("defaultParagraphSeparator", false, separator);
    }
  } else {
    inserted = document.execCommand("insertText", false, insertion);
  }
  if (!inserted) {
    renderNotePersonHighlights(editor, undefined, source.slice(0, selection.start) + insertion + source.slice(selection.end));
    setNoteToolSelection(editor, selection.start + insertion.length);
  }
  scheduleAutosave();
  return true;
}

// Listen verwenden die volle Auswahl; die anderen Blockwerkzeuge arbeiten
// weiterhin konservativ auf einer einzelnen Textzeile.
function applyNoteListStyle(kind: "ul" | "ol" | "open" | "done"): void {
  const editor = document.getElementById("note-content");
  if (noteLock.readOnly || !editor || !noteMarkdownEditing || autosaveSuppressed) return;
  const chosen = getNoteEditorSelection(editor);
  if (!chosen) return;
  const source = getEditorText("note-content");
  const from = chosen.start === 0 ? 0 : source.lastIndexOf("\n", chosen.start - 1) + 1;
  const last = chosen.end > chosen.start && source[chosen.end - 1] === "\n" ? chosen.end - 1 : chosen.end;
  const newline = source.indexOf("\n", last), to = newline < 0 ? source.length : newline;
  type Entry = { text: string; start: number; end: number; selected: boolean; kind: string; prefix: number; indent: string };
  const rows: Entry[] = [];
  let position = 0, inCode = false;
  for (const text of source.split("\n")) {
    const start = position; position += text.length + 1;
    const fence = /^```[a-zA-Z0-9_+-]*\s*$/.test(text) || text.trim() === "/code";
    if (fence) inCode = !inCode;
    const rule = /^\s*(?:---|___|\*\*\*)\s*$/.test(text);
    const selected = start >= from && start <= to && !inCode && !fence && !rule && Boolean(text.trim() || from === to);
    const list = text.match(/^([ \t]*)([-+*]|\d+[.)])[ \t]+(?:\[([ xX])\](?:[ \t]+|$))?/);
    const legacy = text.match(/^([ \t]{0,3})[□☑][ \t]*/);
    const indent = list?.[1] ?? text.match(/^[ \t]{0,3}/)?.[0] ?? "";
    const prefix = list?.[0].length ?? legacy?.[0].length ?? noteMarkdownStructuralPrefix(text);
    const type = list ? list[3] !== undefined ? "task" : /^\d/.test(list[2]) ? "ol" : "ul"
      : legacy ? "legacy" : prefix > indent.length ? "block" : "paragraph";
    const previous = rows[rows.length - 1];
    // Numbering also counts explicit line breaks saved by older editors.
    // Other list tools still group unmarked continuation lines by paragraph.
    if (kind !== "ol" && selected && type === "paragraph" && previous?.selected && previous.kind !== "block" && previous.end + 1 === start) {
      previous.text += "\n" + text; previous.end = start + text.length;
    } else rows.push({ text, start, end: start + text.length, selected, kind: type,
      prefix: prefix || indent.length, indent });
  }
  const selected = rows.filter(row => row.selected);
  if (!selected.length) return;
  const remove = (kind === "ul" || kind === "ol") && selected.every(row => row.kind === kind);
  const spans = [...noteMarkdownFormatSpans(source), ...noteColorSpans(source), ...noteColorSpans(source, "size")].sort((a, b) => a.start - b.start);
  const crossing = (offset: number) => spans.filter(span => span.openEnd <= offset && span.closeStart > offset);
  let number = 0, outputOffset = 0, selectionStart = 0, selectionEnd = 0, seen = false;
  const updated = rows.map((row, index) => {
    const separator = index === 0 ? "" : remove && row.selected && rows[index - 1].selected ? "\n\n" : "\n";
    outputOffset += separator.length;
    const splitLeft = !remove && index > 0 && (row.selected || rows[index - 1].selected);
    const splitRight = !remove && index + 1 < rows.length && (row.selected || rows[index + 1].selected);
    const opening = splitLeft ? crossing(row.start - 1).map(span => source.slice(span.start, span.openEnd)).join("") : "";
    const closing = splitRight ? crossing(row.end).reverse().map(span => source.slice(span.closeStart, span.end)).join("") : "";
    let value = opening + row.text + closing;
    if (row.selected) {
      const body = row.text.slice(row.prefix).replace(/[ \t]*\r?\n[ \t]*/g, " ");
      let prefix = remove ? "" : kind === "ul" ? "- " : kind === "ol" ? String(++number) + ". " : kind === "done" ? "- [x] " : "- [ ] ";
      if ((kind === "open" || kind === "done") && row.kind === "task") {
        prefix = row.text.slice(row.indent.length, row.prefix).replace(/\[[ xX]\]/, kind === "done" ? "[x]" : "[ ]");
      }
      value = row.indent + prefix + opening + body + closing;
      if (!seen) selectionStart = outputOffset;
      selectionEnd = outputOffset + value.length;
      seen = true;
    }
    outputOffset += value.length;
    return separator + value;
  }).join("");
  if (updated === source) return;
  renderNotePersonHighlights(editor, undefined, updated);
  if (chosen.start === chosen.end) setNoteToolSelection(editor, selectionEnd);
  else setNoteToolSelection(editor, selectionStart, selectionEnd);
  scheduleAutosave();
}

function applyNoteMarkdownList(kind: "ul" | "ol"): void {
  applyNoteListStyle(kind);
}

function applyNoteMarkdownRule(): void {
  const editor = document.getElementById("note-content");
  if (!editor || noteLock.readOnly || !noteMarkdownEditing || autosaveSuppressed) return;
  const chosen = getNoteEditorSelection(editor);
  if (!chosen || chosen.start === chosen.end) return;
  const source = getEditorText("note-content");
  const lineStart = chosen.start === 0 ? 0 : source.lastIndexOf("\n", chosen.start - 1) + 1;
  const last = source[chosen.end - 1] === "\n" ? chosen.end - 1 : chosen.end;
  const next = source.indexOf("\n", last), lineEnd = next < 0 ? source.length : next;
  // Leere Zeilen werden zur Trennlinie; vorhandener Text bleibt vollstaendig
  // erhalten und bekommt die Linie darunter. DOM-Knotengrenzen sind egal.
  const from = source.slice(lineStart, lineEnd).trim() ? lineEnd : lineStart;
  const before = source.slice(0, from), after = source.slice(lineEnd);
  const left = !before || before.endsWith("\n\n") ? "" : before.endsWith("\n") ? "\n" : "\n\n";
  const right = after.startsWith("\n\n") ? "" : after.startsWith("\n") ? "\n" : "\n\n";
  const updated = before + left + "---" + right + after;
  renderNotePersonHighlights(editor, undefined, updated);
  const endOfRule = before.length + left.length + 3;
  let caret = endOfRule;
  while (caret < Math.min(updated.length, endOfRule + 2) && updated[caret] === "\n") caret++;
  setNoteToolSelection(editor, caret);
  scheduleAutosave();
}

function applyNoteMarkdownBlock(kind: string): void {
  if (noteLock.readOnly) return;
  if (kind === "ul" || kind === "ol") { applyNoteMarkdownList(kind); return; }
  if (kind === "rule") { applyNoteMarkdownRule(); return; }
  const editor = document.getElementById("note-content") as HTMLElement | null;
  const selection = window.getSelection();
  if (!editor || !selection || selection.isCollapsed || !selection.rangeCount) return;
  const range = selection.getRangeAt(0);
  if (!editor.contains(range.commonAncestorContainer) ||
      range.startContainer !== range.endContainer ||
      range.startContainer.nodeType !== Node.TEXT_NODE) {
    mnMarkdownDiag("block-skip-range", { kind });
    return;
  }
  const node = range.startContainer as Text;
  const original = node.data;
  const start = range.startOffset;
  const end = range.endOffset;
  const lineStart = original.lastIndexOf("\n", Math.max(0, start - 1)) + 1;
  const nextNewline = original.indexOf("\n", end);
  const lineEnd = nextNewline < 0 ? original.length : nextNewline;
  const line = original.slice(lineStart, lineEnd);
  // Keine mehrzeiligen Selektionen in diesem ersten, konservativen Schritt.
  if (original.slice(start, end).includes("\n")) {
    mnMarkdownDiag("block-skip-multiline", { kind });
    return;
  }
  const knownPrefix = /^(?:#{1,3} |[-*] |\d+\. |> ?)/;
  let replacement = line;
  if (kind === "h1" || kind === "h2" || kind === "h3") {
    const prefix = "#".repeat(Number(kind[1])) + " ";
    const heading = noteMarkdownHeading(line);
    const headingText = heading?.[2];
    replacement = heading?.[1].length === Number(kind[1]) ? heading[2]
      : prefix + (headingText ?? line.replace(knownPrefix, ""));
  } else if (kind === "quote") {
    replacement = /^> ?/.test(line) ? line.replace(/^> ?/, "") : "> " + line;
  } else if (kind === "codeblock") {
    // /code ist die bereits unterstuetzte MailNotes-Codeblock-Syntax.
    replacement = `/code\n${line}\n/code`;
  } else return;
  if (replacement === line) return;
  const edit = document.createRange();
  edit.setStart(node, lineStart);
  edit.setEnd(node, lineEnd);
  edit.deleteContents();
  const inserted = document.createTextNode(replacement);
  edit.insertNode(inserted);
  // Auswahl auf den bisherigen Text innerhalb der neuen Zeile zuruecksetzen.
  const relativeStart = start - lineStart;
  const relativeEnd = end - lineStart;
  const heading = noteMarkdownHeading(line);
  const addedPrefix = heading && /^h[123]$/.test(kind)
    ? replacement.length - line.length
    : replacement.endsWith(line) ? replacement.length - line.length
    : replacement.includes(line) ? replacement.indexOf(line) : 0;
  const restored = document.createRange();
  restored.setStart(inserted, Math.max(0, Math.min(replacement.length, addedPrefix + relativeStart)));
  restored.setEnd(inserted, Math.max(0, Math.min(replacement.length, addedPrefix + relativeEnd)));
  selection.removeAllRanges();
  selection.addRange(restored);
  mnMarkdownDiag("block-applied", { kind, lineLength: line.length });
  scheduleAutosave();
}

function applyNoteMarkdownInlineCode(): void {
  if (noteLock.readOnly) return;
  const editor = document.getElementById("note-content") as HTMLElement | null;
  const selection = window.getSelection();
  if (!editor || !selection || selection.isCollapsed || !selection.rangeCount) return;
  const range = selection.getRangeAt(0);
  if (!editor.contains(range.commonAncestorContainer)) return;
  const value = range.toString();
  if (!value || value.includes("\n") || value.includes("`")) return;
  // Inline-Code ist bewusst ein einfacher Wrapper; kein zweiter Markdown-Parser.
  const before = range.cloneRange();
  before.selectNodeContents(editor);
  before.setEnd(range.startContainer, range.startOffset);
  const start = before.toString().length;
  const text = getEditorText("note-content");
  const wrapped = text[start - 1] === "`" && text[start + value.length] === "`";
  // Die vorhandenen Textknoten und ihre Highlights werden hier nicht umgebaut.
  // Stattdessen denselben Bereich wie bei den anderen Markdown-Toggles ersetzen.
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  let node: Node | null;
  while ((node = walker.nextNode())) nodes.push(node as Text);
  const source = nodes.map(item => item.data).join("");
  if (source.slice(start, start + value.length) !== value) return;
  const locate = (offset: number): { node: Text; offset: number } | null => {
    for (const item of nodes) {
      if (offset <= item.length) return { node: item, offset };
      offset -= item.length;
    }
    return null;
  };
  const from = locate(start - (wrapped ? 1 : 0));
  const to = locate(start + value.length + (wrapped ? 1 : 0));
  if (!from || !to) return;
  const replacement = wrapped ? value : `\`${value}\``;
  const edit = document.createRange();
  edit.setStart(from.node, from.offset);
  edit.setEnd(to.node, to.offset);
  edit.deleteContents();
  const inserted = document.createTextNode(replacement);
  edit.insertNode(inserted);
  const restored = document.createRange();
  const shift = wrapped ? 0 : 1;
  restored.setStart(inserted, shift);
  restored.setEnd(inserted, shift + value.length);
  selection.removeAllRanges();
  selection.addRange(restored);
  scheduleAutosave();
}

function setupButtons() {
  setupInfoPanel();
  setupDatabasePathButton();
  setupCategorySettings();

  const shlStatus = document.getElementById("shl-status");
  if (shlStatus) {
    shlStatus.onclick = async () => {
      if (repairQueueCount <= 0) return;
      await showRepairQueue();
      await startRepairWatch();
    };
  }

  const noteContent =
    document.getElementById("note-content") as HTMLElement;

  noteContent?.addEventListener("paste", (event) => pasteNoteImage(event, noteContent));
  if (noteContent) setupNoteImageDrop(noteContent, noteContent);

  const traceReminderInput = (event: Event) => {
    const target = event.target instanceof Element
      ? event.target.closest<HTMLButtonElement>("#btn-note-reminder, #note-reminder-entry, #btn-due") : null;
    if (target) fileLog("reminder input", {
      phase: event.type, target: target.id, loading: autosaveSuppressed,
      disabled: target.disabled, focused: document.hasFocus()
    }, true);
  };
  document.addEventListener("pointerdown", traceReminderInput, true);
  document.addEventListener("pointerup", traceReminderInput, true);
  document.addEventListener("mouseup", traceReminderInput, true);
  document.addEventListener("click", traceReminderInput, true);
  document.getElementById("btn-note-reminder")?.addEventListener("click", showReminderDialog);
  document.getElementById("note-reminder-entry")?.addEventListener("click", showReminderDialog);
  document.getElementById("btn-note-completed")?.addEventListener("click", () => void toggleNoteCompleted());
  document.getElementById("note-completed-entry")?.addEventListener("click", () => void toggleNoteCompleted());
  document.getElementById("btn-due")?.addEventListener("click", () => {
    const panel = document.getElementById("reminder-filter-panel");
    if (!panel) return;
    panel.hidden = !panel.hidden;
    document.getElementById("btn-due")?.setAttribute("aria-expanded", String(!panel.hidden));
  });
  document.addEventListener("keydown", event => {
    if (event.key === "Escape") {
      const panel = document.getElementById("reminder-filter-panel");
      if (panel && !panel.hidden) {
        panel.hidden = true;
        document.getElementById("btn-due")?.setAttribute("aria-expanded", "false");
        document.getElementById("btn-due")?.focus();
      }
    }
  });
  document.querySelectorAll<HTMLButtonElement>("[data-reminder-filter]").forEach(button => {
    button.addEventListener("click", () => selectReminderFilter(button.dataset.reminderFilter || "active"));
  });
  document.getElementById("reminder-due-action")?.addEventListener("click", showAllDueReminders);


  const btnAddLink =
    document.getElementById("btn-add-link");

  const closeLinkMenu = () => {
    const menu = document.getElementById("link-add-menu");
    if (menu) menu.hidden = true;
    btnAddLink?.setAttribute("aria-expanded", "false");
  };
  document.getElementById("btn-link-add-url")?.addEventListener("click", () => { closeLinkMenu(); void addLinkFromInput(); });
  document.getElementById("btn-link-add-file")?.addEventListener("click", () => { closeLinkMenu(); void openFileLinkWindow(); });
  document.addEventListener("click", event => {
    if (event.target instanceof Element && !event.target.closest(".link-add-row, #link-add-menu")) closeLinkMenu();
  });
  document.addEventListener("keydown", event => {
    if (event.key === "Escape") closeLinkMenu();
  });
  // A drop inside Outlook cannot expose the path. Offer the native drop window.
  btnAddLink?.addEventListener("dragover", event => { event.preventDefault(); });
  btnAddLink?.addEventListener("drop", event => { event.preventDefault(); void openFileLinkWindow(); });

  const btnCopyMailLink =
    document.getElementById("btn-copy-mail-link");

  const linkInput =
    document.getElementById("link-input") as HTMLInputElement;

  const searchInput =
    document.getElementById("search-input") as HTMLInputElement;

  const btnClearSearch =
    document.getElementById("btn-clear-search");

  const btnFavorites =
    document.getElementById("btn-favorites");

  const btnTags =
    document.getElementById("btn-tags");

  const btnPersons =
    document.getElementById("btn-persons");

  const btnNoteFavorite =
    document.getElementById("btn-note-favorite");

  const btnNoteDelete =
    document.getElementById("btn-note-delete");

  const searchCard =
    document.querySelector(".search-card");

  if (noteContent) {
    setupNoteFormatToolbar(noteContent);
    const markdownView = document.getElementById("note-markdown-view");
    if (markdownView) {
      setupNoteMarkdownViewEvents(noteContent, markdownView);
    }
    showNoteMarkdownView();
    let autocompleteTimer: number | undefined;
    let finalizePersonOnInput = false;

    const scheduleAutocompleteUpdate = () => {
      if (autocompleteTimer !== undefined) {
        window.clearTimeout(autocompleteTimer);
      }

      mnAutocompleteDiag("schedule", { delayMs: 60 });
      autocompleteTimer = window.setTimeout(() => {
        autocompleteTimer = undefined;
        mnAutocompleteDiag("timer-fired");
        const started = performance.now();
        syncNotePersonHighlights(noteContent, document.activeElement === noteContent);
        void updateNoteAutocomplete(noteContent).finally(() => mnPerfLog("autocomplete async", performance.now() - started));
      }, 60);
    };

    // WebKit verarbeitet die Texteingabe nativ. Hinterlegungen werden nach
    // einer kurzen Tipp-Pause abgeglichen; unveränderte Token bleiben im DOM.
    // Laufende Autocomplete-Ergänzungen behalten dabei ihre Verankerung.

    // Literal brackets stay unchanged. Tasks use explicit Markdown markers
    // (- [ ] / - [x]) or the formatting toolbar.
    noteContent.addEventListener("beforeinput", (event) => {
      if (event.inputType === "insertText" &&
          (event.data === "@" || event.data === "#") && !event.isComposing) {
        finalizePersonOnInput = true;
      }
    });

    noteContent.oninput = event => mnPerfMeasure("input handler", () => {
      const input = event as InputEvent;
      if (!input.isComposing && /^(delete|insertFromPaste)/.test(input.inputType || "")) {
        renumberNoteLists(noteContent);
      }
      mnAutocompleteDiag("input");
      // Im contenteditable sind innerText/DOM-Selection deutlich teurer als
      // textarea.value/selectionStart. Beides deshalb aus dem Tastatur-Hotpath
      // heraushalten und erst nach einer kurzen Tipp-Pause auswerten.
      scheduleAutosave();
      scheduleAutocompleteUpdate();

      // Im synchronen Input-Pfad nur neue Marker abschließen. Der weitere
      // Abgleich der Hinterlegung erfolgt nach der kurzen Tipp-Pause.
      if (finalizePersonOnInput) {
        finalizePersonOnInput = false;
        mnPerfMeasure("input person highlights", () => syncNotePersonHighlights(noteContent));
        void refreshCurrentNotePersons();
      }
    });

    // Outlook für Windows verwendet TAB selbst zur Fokusnavigation.
    // Deshalb behandeln wir TAB zusätzlich in der Capture-Phase, bevor der
    // normale Keydown-Handler und die Host-Navigation zum Zug kommen.
    noteContent.addEventListener(
      "keydown",
      (event) => {
        if (event.key === "Tab" &&
            (handleNoteAutocompleteKeyDown(noteContent, event) || handleNoteListKey(noteContent, event))) {
          event.stopImmediatePropagation();
        }
      },
      true
    );

    noteContent.onkeydown = (event) => {
      if (event.ctrlKey && !event.metaKey && !event.altKey) {
        // Ctrl+K darf in WebKit keine markierte Notiz loeschen.
        if (!event.shiftKey && event.key.toLowerCase() === "k") {
          event.preventDefault();
          openNoteMarkdownLinkDialog(noteContent);
          return;
        }
        const key = event.key.toLowerCase();
        const marker: NoteMarkdownMarker | null =
          !event.shiftKey && key === "b" ? "**" :
          !event.shiftKey && key === "i" ? "*" :
          !event.shiftKey && key === "u" ? "++" :
          event.shiftKey && key === "x" ? "~~" : null;
        if (marker) {
          event.preventDefault();
          applyNoteMarkdownFormat(marker);
          return;
        }
      }
      if (!handleNoteAutocompleteKeyDown(noteContent, event)) handleNoteListKey(noteContent, event);
    };
    noteContent.addEventListener("focus", () => { mnAutocompleteDiag("focus"); warmNoteAutocomplete(); });

    noteContent.onclick = () => {
      void updateNoteAutocomplete(noteContent);
    };

    // Rechtsklick direkt auf einen hervorgehobenen @Person-Token oeffnet
    // dasselbe Personen-Kontextmenue wie der Personen-Chip unter dem Editor.
    noteContent.oncontextmenu = (event) => {
      const target = event.target instanceof Element
        ? event.target.closest(".note-person-token") as HTMLElement | null
        : null;
      if (!target || !noteContent.contains(target)) return;

      const personName = (target.dataset.personName || "").trim();
      if (!personName) return;

      event.preventDefault();
      event.stopPropagation();
      showPersonContextMenu(
        { name: personName, normalizedName: normalizePersonName(personName) },
        event.clientX,
        event.clientY
      );
    };

    // Outlook/Edge unter Windows setzt seine Wortselektion teilweise erst nach
    // dem dblclick-Handler. Deshalb fangen wir bereits den zweiten mousedown in
    // der Capture-Phase ab und markieren @Person selbst.
    const selectPersonToken = (event: MouseEvent): boolean => {
      const path = typeof event.composedPath === "function" ? event.composedPath() : [];
      const pathToken = path.find(
        (entry) => entry instanceof Element && entry.classList.contains("note-person-token")
      ) as HTMLElement | undefined;
      const target = pathToken || (
        event.target instanceof Element
          ? event.target.closest(".note-person-token") as HTMLElement | null
          : null
      );
      if (!target || !noteContent.contains(target)) return false;

      const selection = window.getSelection();
      if (!selection) return false;

      const range = document.createRange();
      range.selectNodeContents(target);
      selection.removeAllRanges();
      selection.addRange(range);
      return true;
    };

    noteContent.addEventListener(
      "mousedown",
      (event) => {
        if (event.button === 0 && event.detail === 2 && selectPersonToken(event)) {
          event.preventDefault();
          event.stopPropagation();
        }
      },
      true
    );

    noteContent.ondblclick = (event) => {
      if (toggleNoteCheckboxAtPoint(noteContent, event)) {
        event.preventDefault();
        event.stopPropagation();
        scheduleAutosave();
        scheduleAutocompleteUpdate();
        return;
      }
      if (selectPersonToken(event)) {
        event.preventDefault();
        event.stopPropagation();
      }
    };

    noteContent.onkeyup = (event) => {
      if (event.key === "Enter" && !event.isComposing) {
        syncNotePersonHighlights(noteContent);
        void refreshCurrentNotePersons();
      }
      if (event.key === "ArrowLeft" || event.key === "ArrowRight" ||
          event.key === "Home" || event.key === "End") {
        void updateNoteAutocomplete(noteContent);
      }
    };

    const finishNoteEditing = (autoLock = true) => {
      if (!noteMarkdownEditing || noteMarkdownLinkDialogOpen || noteMarkdownImageDialogOpen) return;
      mnAutocompleteDiag("blur");
      if (autocompleteTimer !== undefined) {
        window.clearTimeout(autocompleteTimer);
        autocompleteTimer = undefined;
      }
      finalizePersonOnInput = false;
      // Blur: ohne erneutes Fokussieren die Hervorhebung abschliessen.
      syncNotePersonHighlights(noteContent, false);
      void refreshCurrentNotePersons();
      window.setTimeout(closeNoteAutocomplete, 120);
      if (autoLock) void noteAutoLock.finish().then(saved => { if (saved) return requestAutosave(true); });
      else void requestAutosave(true);
      showNoteMarkdownView();
    };
    noteContent.addEventListener("blur", event => {
      if (event.relatedTarget instanceof Node && document.getElementById("note-format-toolbar")?.contains(event.relatedTarget)) return;
      const action = isNoteEditActionTarget(event.relatedTarget);
      finishNoteEditing(!action);
    });
    document.getElementById("note-format-toolbar")?.addEventListener("focusout", event => {
      if (event.relatedTarget === noteContent || (event.relatedTarget instanceof Node &&
          document.getElementById("note-format-toolbar")?.contains(event.relatedTarget))) return;
      finishNoteEditing(!isNoteEditActionTarget(event.relatedTarget));
    });
    const noteEditorWrap = noteContent.closest(".note-editor-wrap");
    // Die schwebende Formatierungsleiste hängt direkt unter document.body.
    const noteFormatToolbar = document.getElementById("note-format-toolbar");
    document.addEventListener("pointerdown", (event) => {
      const target = event.target;
      if (!(target instanceof Node) || noteEditorWrap?.contains(target) ||
          noteFormatToolbar?.contains(target)) return;
      const action = isNoteEditActionTarget(target);
      if (action) { finishNoteEditing(false);return; }
      if (!noteMarkdownEditing && !document.getElementById("note-card")?.contains(target)) void noteAutoLock.finish();
      finishNoteEditing();
    }, true);
  }

  if (btnAddLink) {
    btnAddLink.onclick = showLinkAddMenu;
  }

  if (btnCopyMailLink) {
    btnCopyMailLink.onclick = () => {
      void rememberCurrentMailLink();
    };
  }

  if (linkInput) {
    linkInput.onkeydown = (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        void addLinkFromInput();
      }
    };
  }

  if (searchInput) {
    searchInput.oninput = () => {
      scheduleSearch(searchInput.value);
    };

    searchInput.onkeydown = (event) => {
      if (event.key === "Escape") {
        clearSearch();
      }
    };
  }

  if (btnClearSearch) {
    btnClearSearch.onclick = clearSearch;
  }

  if (btnFavorites) {
    btnFavorites.onclick = () => {
      void toggleFavoritesFilter();
    };
  }

  if (btnTags) {
    btnTags.onclick = () => {
      void toggleTagPanel();
    };
  }

  if (btnPersons) {
    btnPersons.onclick = () => {
      void togglePersonPanel();
    };
  }

  if (btnNoteFavorite) {
    btnNoteFavorite.onclick = () => {
      void toggleCurrentNoteFavorite();
    };
  }

  if (btnNoteDelete) {
    btnNoteDelete.onclick = () => {
      void deleteCurrentNote();
    };
  }

  document.addEventListener("click", (event) => {
    const target = event.target as Node | null;
    const reminderPanel = document.getElementById("reminder-filter-panel");
    const reminderFilterButton = document.getElementById("btn-due");
    if (reminderPanel && target && !reminderPanel.contains(target) && !reminderFilterButton?.contains(target)) {
      reminderPanel.hidden = true;
      reminderFilterButton?.setAttribute("aria-expanded", "false");
    }
    const personContextMenu = document.getElementById("person-context-menu");
    if (personContextMenu && (!target || !personContextMenu.contains(target))) {
      closePersonContextMenu();
    }

    if (!searchCard) return;

    if (target && !searchCard.contains(target)) {
      const hadFilter = favoritesFilterActive || activeTags.length > 0 || activePersons.length > 0;
      setFavoritesFilterActive(false);
      setActiveTags([]);
      setActivePersons([]);
      closeTagPanel();
      closePersonPanel();
      if (hadFilter) void refreshSearchForCurrentState();
    }
  });

  void refreshStatisticsCounts();
}

function updateFavoriteButton(): void {
  const button = document.getElementById("btn-note-favorite") as HTMLButtonElement | null;
  if (!button) return;

  button.disabled = !currentNoteExists || noteLock.readOnly;
  button.textContent = currentNoteIsFavorite ? "♥" : "♡";

  const deleteButton = document.getElementById("btn-note-delete") as HTMLButtonElement | null;
  if (deleteButton) deleteButton.disabled = !currentNoteExists || noteLock.readOnly;
  button.classList.toggle("active", currentNoteIsFavorite);
  button.setAttribute("aria-pressed", currentNoteIsFavorite ? "true" : "false");
  button.title = currentNoteIsFavorite ? uiText("outlook.favorit-entfernen") : uiText("outlook.als-favorit-markieren");
  button.setAttribute("aria-label", button.title);
}

async function toggleCurrentNoteFavorite(): Promise<void> {
  if (!currentNoteExists || noteLock.readOnly) return;
  const identity = getCurrentMailSnapshot();
  if (!identity) return;

  const nextValue = !currentNoteIsFavorite;
  const body = new URLSearchParams();
  if (currentMailNotesId) body.append("mailNotesId", currentMailNotesId);
  body.append("messageId", identity.messageId);
  body.append("favorite", nextValue ? "true" : "false");

  const button = document.getElementById("btn-note-favorite") as HTMLButtonElement | null;
  if (button) button.disabled = true;

  try {
    const response = await fetch(AgentUrl + "/favorite", { method: "POST", body });
    if (!response.ok) throw new Error("Agent returned HTTP " + response.status);

    currentNoteIsFavorite = nextValue;
    updateFavoriteButton();
    await refreshStatisticsCounts();
    if (favoritesFilterActive) await refreshSearchForCurrentState();
  } catch (error) {
    console.error("Favorit konnte nicht geändert werden:", error);
    updateFavoriteButton();
  }
}

const NOTE_DELETION_DESCRIPTION = uiText("outlook.die-notiz-einschliesslich-wiedervorlage-erledigt-status-favorit");

function confirmNoteDeletion(
  titleText = uiText("outlook.notiz-wirklich-loschen"),
  bodyText = NOTE_DELETION_DESCRIPTION
): Promise<boolean> {
  const overlay = document.getElementById("note-delete-confirm");
  const cancelButton = document.getElementById("btn-note-delete-cancel") as HTMLButtonElement | null;
  const confirmButton = document.getElementById("btn-note-delete-confirm") as HTMLButtonElement | null;
  const title = document.getElementById("note-delete-confirm-title");
  const text = document.getElementById("note-delete-confirm-text");

  if (!overlay || !cancelButton || !confirmButton || !title || !text) {
    console.error("Löschdialog ist im Taskpane nicht vorhanden.");
    return Promise.resolve(false);
  }

  title.textContent = titleText;
  text.textContent = bodyText;

  return new Promise<boolean>((resolve) => {
    let finished = false;

    const finish = (result: boolean) => {
      if (finished) return;
      finished = true;
      overlay.hidden = true;
      cancelButton.onclick = null;
      confirmButton.onclick = null;
      overlay.onclick = null;
      document.removeEventListener("keydown", onKeyDown, true);
      resolve(result);
    };

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        finish(false);
      }
    };

    cancelButton.onclick = () => finish(false);
    confirmButton.onclick = () => finish(true);
    overlay.onclick = (event) => {
      if (event.target === overlay) finish(false);
    };
    document.addEventListener("keydown", onKeyDown, true);

    overlay.hidden = false;
    window.setTimeout(() => confirmButton.focus(), 0);
  });
}

async function deleteCurrentNote(): Promise<void> {
  if (!currentNoteExists || noteLock.readOnly) return;

  const identity = getCurrentMailSnapshot();
  if (!identity) return;

  const confirmed = await confirmNoteDeletion();
  if (!confirmed) return;

  // Waehrend der Bestaetigung kann Outlook die ausgewaehlte Mail wechseln.
  // In diesem Fall darf weder die alte Notiz geloescht noch die neue
  // Mailanzeige durch die asynchrone Antwort ueberschrieben werden.
  const deleteSequence = itemChangeSequence;
  if (getCurrentMailSnapshot()?.messageId !== identity.messageId) return;

  // Noch nicht gestartete Autosaves verwerfen und einen bereits laufenden
  // Speichervorgang zuerst sauber beenden. So kann ein verspäteter POST die
  // eben gelöschte Notiz nicht unmittelbar wiederherstellen.
  cancelPendingAutosave();
  if (autosaveActivePromise) {
    await autosaveActivePromise;
  }
  if (deleteSequence !== itemChangeSequence ||
      getCurrentMailSnapshot()?.messageId !== identity.messageId) return;

  const params = new URLSearchParams();
  if (currentMailNotesId) params.append("mailNotesId", currentMailNotesId);
  params.append("messageId", identity.messageId);

  const deleteButton = document.getElementById("btn-note-delete") as HTMLButtonElement | null;
  const favoriteButton = document.getElementById("btn-note-favorite") as HTMLButtonElement | null;
  if (deleteButton) deleteButton.disabled = true;
  if (favoriteButton) favoriteButton.disabled = true;

  try {
    const response = await fetch(AgentUrl + "/note?" + params.toString(), {
      method: "DELETE"
    });

    if (!response.ok) {
      throw new Error("Agent returned HTTP " + response.status);
    }

    unsavedImageDrafts.delete(identity.messageId);
    if (nativeEditorMode) { await nativeEditorRequest("/editor/close", {});return; }
    invalidateNoteAutocompleteCache();

    // Den Zustand nach dem DELETE aus der Datenbank neu einlesen, statt
    // nur einzelne UI-Felder lokal zurueckzusetzen. Das aktualisiert auch
    // Links, Backlinks, Metadaten und die Schaltflaechen konsistent.
    // Ein zwischenzeitlicher Mailwechsel darf dabei nicht ueberschrieben werden.
    if (deleteSequence === itemChangeSequence &&
        getCurrentMailSnapshot()?.messageId === identity.messageId) {
      await loadNote(deleteSequence);
    }
    await refreshAfterNoteDeletion();
  } catch (error) {
    console.error("Notiz konnte nicht gelöscht werden:", error);
    window.alert(uiText("outlook.die-notiz-konnte-nicht-geloscht-werden"));
    updateFavoriteButton();
  }
}

async function refreshAfterNoteDeletion(): Promise<void> {
  await refreshStatisticsCounts();
  await refreshDueCount();
  await refreshSearchForCurrentState();
}

async function refreshStatisticsCounts(): Promise<void> {
  try {
    const response = await fetchAgentWithStartupRetry("/stats");
    const stats = await response.json() as MailNotesStats;
    setInfoText("favorites-count", stats.favorites);
    setInfoText("tags-count", stats.tags);
    setInfoText("persons-count", stats.persons);
  } catch {
    // Komfortinformation: Fehler beeinflussen das Add-in nicht.
  }
}

// Temporäre Diagnose: keine Namen, Notizinhalte oder Suchtexte protokollieren.
let mnAutocompleteDiagStart = Date.now();
const mnAutocompleteDiagLines: string[] = [];
const MN_AUTOCOMPLETE_DIAG_MAX_LINES = 250;

// Performance-Ereignisse in der vorhandenen Diagnose sammeln. Anzeige nur
// zeitversetzt aktualisieren, damit Messungen den Editor nicht ausbremsen.
let mnPerfPanelRefreshTimer: number | undefined;
function mnPerfAppend(message: string): void {
  if (!diagnosticsEnabled) return;
  const line = `${new Date().toLocaleTimeString()} ${message}`;
  console.warn(line);
  mnAutocompleteDiagLines.push(line);
  if (mnAutocompleteDiagLines.length > MN_AUTOCOMPLETE_DIAG_MAX_LINES) {
    mnAutocompleteDiagLines.shift();
  }
  if (mnPerfPanelRefreshTimer !== undefined) return;
  mnPerfPanelRefreshTimer = window.setTimeout(() => {
    mnPerfPanelRefreshTimer = undefined;
    try {
      const output = document.getElementById("mn-auto-diag-output");
      if (output) output.textContent = mnAutocompleteDiagLines.join("\n");
    } catch { /* Diagnose darf Editor nicht beeinflussen. */ }
  }, 250);
}


async function initializeDiagnostics(): Promise<void> {
  try {
    const response = await fetch(AgentUrl + "/version");
    if (!response.ok || (await response.json()).debugEnabled !== true) return;
  } catch {
    return;
  }

  const panel = document.getElementById("mailnotes-diagnostics");
  const editor = document.getElementById("note-content");
  if (!panel || !editor) return;
  diagnosticsEnabled = true;

  const controls = document.createElement("div");
  const copy = document.createElement("button");
  copy.type = "button";
  copy.textContent = uiText("outlook.protokoll-kopieren");
  const clear = document.createElement("button");
  clear.type = "button";
  clear.textContent = uiText("outlook.leeren");
  controls.append(copy, clear);

  const output = document.createElement("pre");
  output.id = "mn-auto-diag-output";
  output.style.cssText = "margin:0;max-height:300px;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;" +
    "font:11px/1.4 monospace;user-select:text;";
  output.textContent = mnAutocompleteDiagLines.join("\n");

  copy.addEventListener("click", async () => {
    const value = mnAutocompleteDiagLines.join("\n");
    try {
      await navigator.clipboard.writeText(value);
      copy.textContent = uiText("outlook.copied");
      window.setTimeout(() => { copy.textContent = uiText("outlook.protokoll-kopieren"); }, 1200);
    } catch {
      // Clipboard kann in Office-WebViews gesperrt sein: Text manuell auswählbar.
      copy.textContent = uiText("outlook.bitte-text-markieren-und-kopieren");
    }
  });
  clear.addEventListener("click", () => {
    mnAutocompleteDiagLines.length = 0;
    output.textContent = "";
  });
  panel.append(controls, output);
  panel.hidden = false;
  mnPerfInstall(editor);
}

function mnAutocompleteDiag(event: string, details: Record<string, unknown> = {}): void {
  if (!diagnosticsEnabled) return;
  // Einzeltasten nicht im Klartext protokollieren; nur Steuertasten bleiben sichtbar.
  const safeDetails = { ...details };
  if (typeof safeDetails.key === "string" && safeDetails.key.length === 1) {
    safeDetails.key = "<Zeichen>";
  }
  const line = `[MN-AutoDiag] ${new Date().toLocaleTimeString()} +${Date.now() - mnAutocompleteDiagStart}ms ` +
    `${event} ${JSON.stringify(safeDetails)}`;
  console.info(line);
  mnAutocompleteDiagLines.push(line);
  if (mnAutocompleteDiagLines.length > MN_AUTOCOMPLETE_DIAG_MAX_LINES) {
    mnAutocompleteDiagLines.shift();
  }
  try {
    const output = document.getElementById("mn-auto-diag-output");
    if (output) {
      output.textContent = mnAutocompleteDiagLines.join("\n");
      if (output.parentElement && !output.parentElement.hidden) {
        output.scrollTop = output.scrollHeight;
      }
    }
  } catch {
    // Diagnose darf den Editor niemals beeinträchtigen.
  }
}

function closeNoteAutocomplete(): void {
  noteAutocompleteContext = null;
  noteAutocompleteKind = null;
  noteAutocompleteItems = [];
  noteAutocompleteSelectedIndex = 0;
  noteAutocompleteRequestSequence++;

  const panel = document.getElementById("note-autocomplete");
  if (panel) {
    panel.hidden = true;
    panel.innerHTML = "";
  }
}

function invalidateNoteAutocompleteCache(): void {
  noteAutocompleteCacheGeneration++;
  noteAutocompleteTagRequest = null;
  noteAutocompletePersonRequest = null;
  noteAutocompleteTags = null;
  noteAutocompletePersons = null;
}

function getNoteEditorSelection(editor: HTMLElement): { start: number; end: number } | null {
  const selection = window.getSelection();
  if (!selection || selection.rangeCount === 0) return null;

  const range = selection.getRangeAt(0);
  if (!editor.contains(range.startContainer) || !editor.contains(range.endContainer)) {
    return null;
  }

  const startRange = range.cloneRange(); startRange.collapse(true);
  const endRange = range.cloneRange(); endRange.collapse(false);
  return { start: getNoteEditorPrefix(editor, startRange).text.length, end: getNoteEditorPrefix(editor, endRange).text.length };
}

function setNoteEditorCaret(editor: HTMLElement, offset: number): void {
  const range = document.createRange();
  const selection = window.getSelection();
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  let remaining = Math.max(0, offset);
  let node: Node | null = walker.nextNode();

  while (node) {
    const length = node.textContent?.length ?? 0;
    if (remaining <= length) {
      range.setStart(node, remaining);
      range.collapse(true);
      selection?.removeAllRanges();
      selection?.addRange(range);
      return;
    }
    remaining -= length;
    node = walker.nextNode();
  }

  range.selectNodeContents(editor);
  range.collapse(false);
  selection?.removeAllRanges();
  selection?.addRange(range);
}

// Checkboxen sind normale Unicode-Zeichen, keine HTML-Controls.
// Nur den getroffenen Textknoten aendern; @Person und Zeilenumbrueche bleiben intakt.
function toggleNoteCheckboxAtPoint(editor: HTMLElement, event: MouseEvent): boolean {
  const doc = document as Document & {
    caretRangeFromPoint?: (x: number, y: number) => Range | null;
    caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
  };
  const hit = doc.caretRangeFromPoint?.(event.clientX, event.clientY);
  const position = hit ? null : doc.caretPositionFromPoint?.(event.clientX, event.clientY);
  const node = hit?.startContainer ?? position?.offsetNode;
  const offset = hit?.startOffset ?? position?.offset;
  if (!(node instanceof Text) || offset === undefined || !editor.contains(node)) return false;
  const value = node.data;
  const index = [offset, offset - 1].find(
    (i) => i >= 0 && i < value.length && (value[i] === "□" || value[i] === "☑")
  );
  let toggleIndex = index;
  if (toggleIndex === undefined) {
    const pattern = /(?:^|\n)([ \t]{0,3}(?:[-+*]|\d+[.)])[ \t]+)\[([ xX])\]/g;
    let match: RegExpExecArray | null;
    while ((match = pattern.exec(value))) {
      const markerStart = match.index + (match[0].startsWith("\n") ? 1 : 0) + match[1].length;
      if (offset >= markerStart && offset <= markerStart + 3) { toggleIndex = markerStart + 1; break; }
    }
  }
  if (toggleIndex === undefined) return false;
  node.replaceData(toggleIndex, 1, value[toggleIndex] === "□" ? "☑" :
    value[toggleIndex] === "☑" ? "□" : value[toggleIndex] === " " ? "x" : " ");
  const selection = window.getSelection();
  if (selection) {
    const caret = document.createRange();
    caret.setStart(node, toggleIndex + 1);
    caret.collapse(true);
    selection.removeAllRanges();
    selection.addRange(caret);
  }
  return true;
}

function replaceNoteEditorRangeInDom(
  editor: HTMLElement, start: number, end: number, replacement: string
): number {
  // Textoffsets auf echte DOM-Positionen abbilden, ohne den gesamten
  // contenteditable-Inhalt zu ersetzen. Bei unerwarteter DOM-Struktur
  // bleibt der bisherige, bewaehrte Fallback erhalten.
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  let node: Node | null;
  while ((node = walker.nextNode())) nodes.push(node as Text);
  const total = nodes.reduce((sum, text) => sum + text.length, 0);
  if (!nodes.length || start < 0 || end < start || end > total) {
    return replaceNoteEditorRange(editor, start, end, replacement);
  }
  const locate = (offset: number): { node: Text; offset: number } => {
    let remaining = offset;
    for (const text of nodes) {
      if (remaining <= text.length) return { node: text, offset: remaining };
      remaining -= text.length;
    }
    const last = nodes[nodes.length - 1];
    return { node: last, offset: last.length };
  };
  const from = locate(start);
  const to = locate(end);
  const range = document.createRange();
  range.setStart(from.node, from.offset);
  range.setEnd(to.node, to.offset);
  range.deleteContents();
  const inserted = document.createTextNode(replacement);
  range.insertNode(inserted);
  const caret = document.createRange();
  caret.setStart(inserted, inserted.length);
  caret.collapse(true);
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(caret);
  return start + replacement.length;
}

function replaceNoteEditorRange(
  editor: HTMLElement,
  start: number,
  end: number,
  replacement: string
): number {
  const text = getEditorText("note-content");
  setEditorText("note-content", text.substring(0, start) + replacement + text.substring(end));
  const caret = start + replacement.length;
  editor.focus();
  setNoteEditorCaret(editor, caret);
  return caret;
}

type NotePersonMatch = {
  start: number;
  end: number;
  text: string;
  name: string;
};

const PERSON_NAME_LETTER = new RegExp("^\\p{L}$", "u");

function isPersonNameLetter(ch: string): boolean {
  return PERSON_NAME_LETTER.test(ch);
}

function findNotePersons(text: string): NotePersonMatch[] {
  const result: NotePersonMatch[] = [];
  let pos = 0;

  while (pos < text.length) {
    if (text[pos] !== "@") {
      pos++;
      continue;
    }

    const previous = pos > 0 ? text[pos - 1] : "";
    if (pos > 0 && previous !== " " && previous !== "\t" && previous !== "\n" && previous !== "\r") {
      pos++;
      continue;
    }

    let scan = pos + 1;
    while (scan < text.length && text[scan] !== "\r" && text[scan] !== "\n") {
      const ch = text[scan];

      // Dieselben Namensregeln wie im Agent: Buchstaben, Leerzeichen,
      // Bindestrich und Apostrophe. TAB beendet einen Personentag explizit.
      if (isPersonNameLetter(ch) || ch === " " || ch === "-" || ch === "'" || ch === "’") {
        scan++;
        continue;
      }

      // Ein Punkt gehoert nur dann zum Namen, wenn direkt danach ein
      // weiterer Buchstabe folgt (z. B. @J.R.Ewing).
      if (ch === "." && scan + 1 < text.length && isPersonNameLetter(text[scan + 1])) {
        scan++;
        continue;
      }

      break;
    }

    const rawName = text.substring(pos + 1, scan);
    const name = rawName.trim();
    const letterCount = Array.from(name).filter(isPersonNameLetter).length;

    if (letterCount >= 2) {
      // Leerzeichen unmittelbar vor dem naechsten Trenner gehoeren nicht
      // zur sichtbaren Hervorhebung, wohl aber weiterhin zum Plaintext.
      const trailingWhitespace = rawName.length - rawName.trimEnd().length;
      const end = scan - trailingWhitespace;
      result.push({ start: pos, end, text: text.substring(pos, end), name });
    }

    pos = Math.max(scan, pos + 1);
  }

  return result;
}

type NoteSemanticToken = NotePersonMatch & { kind: "person" | "tag" };

function findNoteTags(text: string): NoteSemanticToken[] {
  const result: NoteSemanticToken[] = [];
  const pattern = new RegExp("(^|\\s)(#[\\p{L}\\p{Nd}_-]+)", "gu");
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(text))) {
    const value = match[2], start = match.index + match[1].length;
    result.push({ kind: "tag", start, end: start + value.length, text: value, name: value.substring(1) });
  }
  return result;
}

function findNoteSemanticTokens(text: string): NoteSemanticToken[] {
  return [
    ...findNotePersons(text).map(person => ({ ...person, kind: "person" as const })),
    ...findNoteTags(text)
  ].sort((a, b) => a.start - b.start);
}

function appendNoteSemanticText(parent: Node, text: string): void {
  let end = 0;
  for (const token of findNoteSemanticTokens(text)) {
    if (token.start < end) continue;
    if (token.start > end) parent.appendChild(document.createTextNode(text.substring(end, token.start)));
    const span = document.createElement("span");
    span.className = token.kind === "person" ? "note-person-token" : "note-tag-token";
    if (token.kind === "person") span.dataset.personName = token.name;
    span.textContent = token.text;
    parent.appendChild(span);
    end = token.end;
  }
  if (end < text.length) parent.appendChild(document.createTextNode(text.substring(end)));
}

// Paint syntax without inserting editor spans: native text, selection, undo
// and autocomplete retain their existing DOM boundaries.
function findNoteMarkdownMarkers(text: string): { start: number; end: number }[] {
  const ranges = [...noteMarkdownFormatSpans(text), ...noteColorSpans(text), ...noteColorSpans(text, "size")]
    .flatMap(span => [{ start: span.start, end: span.openEnd }, { start: span.closeStart, end: span.end }]);
  let offset = 0, fence = "";
  for (const line of text.split("\n")) {
    const code = line.match(/^[ \t]{0,3}(```[a-zA-Z0-9_+-]*|\/code)\s*$/);
    if (code) {
      ranges.push({ start: offset, end: offset + line.length });fence = fence ? "" : code[1];
    } else if (!fence) {
      const prefix = noteMarkdownStructuralPrefix(line);
      if (prefix) ranges.push({ start: offset, end: offset + prefix });
      if (/^\s*(?:---|___|\*\*\*)\s*$/.test(line)) ranges.push({ start: offset, end: offset + line.length });
      for (let cursor = 0; cursor < line.length;) {
        if (line[cursor] === "\\" && /^[!-/:-@\[-`{-~]$/.test(line[cursor + 1] || "")) {
          ranges.push({ start: offset + cursor, end: offset + cursor + 1 });cursor += 2;continue;
        }
        const end = noteMarkdownAtomEnd(line, cursor);
        if (end > cursor) {
          if (line[cursor] === "`") {
            ranges.push({ start: offset + cursor, end: offset + cursor + 1 }, { start: offset + end - 1, end: offset + end });
          } else {
            const labelEnd = line.indexOf("](", cursor);
            const labelStart = cursor + (line[cursor] === "!" ? 2 : 1);
            if (labelEnd >= labelStart) ranges.push({ start: offset + cursor, end: offset + labelStart }, { start: offset + labelEnd, end: offset + end });
          }
          cursor = end;
        } else cursor++;
      }
    }
    offset += line.length + 1;
  }
  return ranges.sort((a, b) => a.start - b.start || a.end - b.end);
}

function updateNoteMarkdownHighlights(editor: HTMLElement): void {
  type SyntaxHighlight = { add: (range: Range) => void };
  const registry = (CSS as unknown as { highlights?: Map<string, SyntaxHighlight> }).highlights;
  const HighlightType = (window as unknown as { Highlight?: new () => SyntaxHighlight }).Highlight;
  if (!registry || !HighlightType) return;
  const highlight = new HighlightType();
  const end = document.createRange();end.selectNodeContents(editor);end.collapse(false);
  const source = getNoteEditorPrefix(editor, end);
  for (const marker of findNoteMarkdownMarkers(source.text)) {
    const first = source.segments.find(segment => segment.start <= marker.start && segment.start + segment.length > marker.start);
    const last = source.segments.find(segment => segment.start < marker.end && segment.start + segment.length >= marker.end);
    if (!first || !last) continue;
    const range = document.createRange();
    range.setStart(first.node, marker.start - first.start);range.setEnd(last.node, marker.end - last.start);
    highlight.add(range);
  }
  registry.set("mailnotes-format-markers", highlight);
}

function renderNotePersonHighlights(
  editor: HTMLElement, caretOffset?: number, text = getEditorText("note-content")
): void {
  const fragment = document.createDocumentFragment();
  appendNoteSemanticText(fragment, text);

  editor.replaceChildren(fragment);
  updateNoteMarkdownHighlights(editor);

  if (caretOffset !== undefined) {
    editor.focus();
    setNoteEditorCaret(editor, caretOffset);
  }
}

function syncNotePersonHighlights(editor: HTMLElement, restoreCaret = true): void {
  if (Array.from(pendingNoteAutocomplete).some(job => job.editor === editor && job.sequence === itemChangeSequence)) return;
  const text = getEditorText("note-content");
  const expected = findNoteSemanticTokens(text);
  const current = Array.from(editor.querySelectorAll<HTMLElement>(".note-person-token, .note-tag-token"));

  const unchanged =
    expected.length === current.length &&
    expected.every((token, index) => token.text === current[index].textContent &&
      current[index].classList.contains(token.kind === "person" ? "note-person-token" : "note-tag-token"));

  if (unchanged) {
    updateNoteMarkdownHighlights(editor);
    // Native typing can extend an existing span without rebuilding the editor.
    expected.forEach((token, index) => {
      if (token.kind === "person") current[index].dataset.personName = token.name;
    });
    return;
  }

  // Nur geänderte Personen-/Tag-Grenzen benötigen einen DOM-Neuaufbau.
  // Normales Weitertippen in einem bestehenden Token erhält den Caret.
  const selection = getNoteEditorSelection(editor);
  const caret = selection?.end;
  renderNotePersonHighlights(editor, restoreCaret ? caret : undefined);
}

// Read the caret prefix in DOM order, including native BR/DIV/P line breaks.
// The same mapping locates the marker, so rendering and replacement cannot drift.
function getNoteEditorPrefix(editor: HTMLElement, caret: Range): {
  text: string; segments: { node: Text; start: number; length: number }[]
} {
  let text = "", stopped = false;
  const segments: { node: Text; start: number; length: number }[] = [];
  const lineBreak = (count = 1) => {
    if (!text) return;
    let existing = 0;
    while (text.charAt(text.length - existing - 1) === "\n") existing++;
    if (existing < count) text += "\n".repeat(count - existing);
  };
  const visit = (node: Node): void => {
    if (stopped) return;
    if (node instanceof Text) {
      const value = node.data.substring(0, node === caret.startContainer ? caret.startOffset : node.length);
      segments.push({ node, start: text.length, length: value.length });
      text += value;
      if (node === caret.startContainer) stopped = true;
      return;
    }
    if (!(node instanceof HTMLElement)) return;
    if (node.tagName === "BR") { text += "\n"; return; }
    const block = node !== editor && /^(DIV|P|LI|BLOCKQUOTE|PRE|H[1-6])$/.test(node.tagName);
    const breaks = node.tagName === "P" ? 2 : 1;
    if (block) lineBreak(breaks);
    const children = Array.from(node.childNodes);
    for (let index = 0; index <= children.length; index++) {
      if (node === caret.startContainer && index === caret.startOffset) { stopped = true; return; }
      if (index < children.length) visit(children[index]);
      if (stopped) return;
    }
    if (block && node.nextSibling) {
      // Eine leere native Editorzeile (<div><br></div>) besitzt neben
      // dem BR auch den Blockabschluss, wie beim sichtbaren innerText.
      if (node.childNodes.length === 1 && node.firstChild instanceof HTMLElement &&
          node.firstChild.tagName === "BR") text += "\n";
      else lineBreak(breaks);
    }
  };
  visit(editor);
  return { text, segments };
}

function getNoteAutocompleteSnapshot(editor: HTMLElement): { context: NoteAutocompleteContext; range: Range } | null {
  const selection = window.getSelection();
  if (!selection || !selection.isCollapsed || selection.rangeCount !== 1) return null;
  const caret = selection.getRangeAt(0);
  if (!editor.contains(caret.startContainer)) return null;
  const prefix = getNoteEditorPrefix(editor, caret);
  const lineStart = Math.max(prefix.text.lastIndexOf("\n"), prefix.text.lastIndexOf("\r")) + 1;
  const line = prefix.text.substring(lineStart);
  const relative = Math.max(line.lastIndexOf("#"), line.lastIndexOf("@"));
  if (relative < 0) return null;
  const start = lineStart + relative;
  if (start > 0 && !/\s/.test(prefix.text.charAt(start - 1))) return null;
  const marker = prefix.text.charAt(start), query = prefix.text.substring(start + 1);
  const kind: NoteAutocompleteKind = marker === "#" ? "tag" : "person";
  if (kind === "tag" ? /[\s#@]/.test(query) : /[\t#@]/.test(query)) return null;
  const segment = prefix.segments.find(part => start >= part.start && start < part.start + part.length);
  if (!segment) return null;
  const range = document.createRange();
  range.setStart(segment.node, start - segment.start);
  range.setEnd(caret.startContainer, caret.startOffset);
  if (range.toString() !== marker + query) return null;
  return { context: { kind, start, end: prefix.text.length, query }, range };
}

function getNoteAutocompleteContext(editor: HTMLElement): NoteAutocompleteContext | null {
  return getNoteAutocompleteSnapshot(editor)?.context ?? null;
}

function warmNoteAutocomplete(): void {
  void Promise.allSettled([loadNoteAutocompleteItems("tag"), loadNoteAutocompleteItems("person")]);
}

async function loadNoteAutocompleteItems(kind: NoteAutocompleteKind): Promise<NoteAutocompleteItem[]> {
  const cached = kind === "tag" ? noteAutocompleteTags : noteAutocompletePersons;
  if (cached) return cached;
  const pending = kind === "tag" ? noteAutocompleteTagRequest : noteAutocompletePersonRequest;
  if (pending) return pending;
  const generation = noteAutocompleteCacheGeneration;
  let request: Promise<NoteAutocompleteItem[]>;
  request = (async () => {
    const controller = new AbortController();
    const timeout = window.setTimeout(() => controller.abort(), 6000);
    try {
      mnAutocompleteDiag("fetch-start", { kind });
      const response = await fetchAgentWithStartupRetry(kind === "tag" ? "/tags" : "/persons", 8, 500, controller.signal);
      const result = await response.json();
      const items: NoteAutocompleteItem[] = Array.isArray(result.items) ? result.items : [];
      if (generation === noteAutocompleteCacheGeneration) {
        if (kind === "tag") noteAutocompleteTags = items as TagInfo[];
        else noteAutocompletePersons = items as PersonInfo[];
      }
      return items;
    } finally {
      window.clearTimeout(timeout);
      if (kind === "tag" && noteAutocompleteTagRequest === request) noteAutocompleteTagRequest = null;
      if (kind === "person" && noteAutocompletePersonRequest === request) noteAutocompletePersonRequest = null;
    }
  })();
  if (kind === "tag") noteAutocompleteTagRequest = request;
  else noteAutocompletePersonRequest = request;
  return request;
}

function rankNoteAutocompleteItems(
  items: NoteAutocompleteItem[],
  query: string
): NoteAutocompleteItem[] {
  const normalizedQuery = query.trim().toLocaleLowerCase();

  return items
    .filter((item) => {
      if (!normalizedQuery) return true;
      return item.name.toLocaleLowerCase().includes(normalizedQuery);
    })
    .sort((a, b) => {
      const aName = a.name.toLocaleLowerCase();
      const bName = b.name.toLocaleLowerCase();
      const aStarts = normalizedQuery && aName.startsWith(normalizedQuery) ? 0 : 1;
      const bStarts = normalizedQuery && bName.startsWith(normalizedQuery) ? 0 : 1;
      if (aStarts !== bStarts) return aStarts - bStarts;

      const countDiff = (b.count ?? 0) - (a.count ?? 0);
      if (countDiff !== 0) return countDiff;

      return a.name.localeCompare(b.name, "de", { sensitivity: "base" });
    })
    .slice(0, 8);
}

async function updateNoteAutocomplete(editor: HTMLElement): Promise<void> {
  const context = getNoteAutocompleteContext(editor);
  mnAutocompleteDiag("update-start", { kind: context?.kind ?? null, queryLength: context?.query.length ?? 0 });
  if (!context) {
    noteAutocompleteContext = null;
    closeNoteAutocomplete();
    return;
  }
  const requestSequence = ++noteAutocompleteRequestSequence;

  try {
    const allItems = await loadNoteAutocompleteItems(context.kind);
    if (requestSequence !== noteAutocompleteRequestSequence) {
      mnAutocompleteDiag("update-stale", { requestSequence, latest: noteAutocompleteRequestSequence });
      return;
    }

    const currentContext = getNoteAutocompleteContext(editor);
    if (!currentContext || currentContext.kind !== context.kind ||
        currentContext.start !== context.start || currentContext.query !== context.query) {
      return;
    }

    const items = rankNoteAutocompleteItems(allItems, context.query);
    mnAutocompleteDiag("update-results", { kind: context.kind, total: allItems.length, matches: items.length });
    if (items.length === 0) {
      closeNoteAutocomplete();
      return;
    }

    noteAutocompleteContext = context;
    noteAutocompleteKind = context.kind;
    noteAutocompleteItems = items;
    noteAutocompleteSelectedIndex = 0;
    renderNoteAutocomplete(editor);
    mnAutocompleteDiag("panel-shown", { kind: context.kind, count: items.length });
  } catch (error) {
    if (requestSequence !== noteAutocompleteRequestSequence) return;
    mnAutocompleteDiag("update-error", { message: String(error) });
    console.error("Auto-Complete konnte nicht geladen werden:", error);
    closeNoteAutocomplete();
  }
}

function renderNoteAutocomplete(editor: HTMLElement): void {
  const panel = document.getElementById("note-autocomplete");
  if (!panel || !noteAutocompleteKind || noteAutocompleteItems.length === 0) {
    closeNoteAutocomplete();
    return;
  }

  panel.innerHTML = "";
  panel.hidden = false;

  noteAutocompleteItems.forEach((item, index) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "note-autocomplete-item" +
      (index === noteAutocompleteSelectedIndex ? " active" : "");

    const label = document.createElement("span");
    label.textContent = (noteAutocompleteKind === "tag" ? "#" : "@") + item.name;
    button.appendChild(label);

    if ((item.count ?? 0) > 0) {
      const count = document.createElement("span");
      count.className = "note-autocomplete-count";
      count.textContent = String(item.count);
      button.appendChild(count);
    }

    button.onmousedown = (event) => {
      // Fokus und DOM-Selection im Texteditor behalten, damit das
      // aktuelle Token beim Anklicken eines Vorschlags erhalten bleibt.
      event.preventDefault();
    };

    button.onclick = (event) => {
      event.preventDefault();
      event.stopPropagation();
      applyNoteAutocompleteSelection(editor, index);
    };

    panel.appendChild(button);
  });
}

// Beim Uebernehmen niemals einen gespeicherten Offset gegen ein inzwischen
// veraendertes contenteditable-DOM verwenden. Den @/#-Bereich direkt aus
// der aktuellen, kollabierten Browser-Selection bestimmen.
function getLiveAutocompleteRange(editor: HTMLElement, kind: NoteAutocompleteKind): Range | null {
  const snapshot = getNoteAutocompleteSnapshot(editor);
  return snapshot?.context.kind === kind ? snapshot.range : null;
}

function applyNoteAutocompleteSelection(
  editor: HTMLElement,
  index: number
): boolean {
  // Immer den aktuellen Caret-Kontext verwenden. Der zwischengespeicherte
  // Kontext kann durch das 60-ms-Debounce noch den Stand vor dem zuletzt
  // getippten Zeichen enthalten (z. B. @d statt @da).
  const context = getNoteAutocompleteContext(editor);
  const item = noteAutocompleteItems[index];

  mnAutocompleteDiag("selection-context", { kind: context?.kind ?? null,
    queryLength: context?.query.length ?? 0, hasItem: Boolean(item) });
  if (!context || !item || context.kind !== noteAutocompleteKind ||
      (context.query.trim() && !item.name.toLocaleLowerCase().includes(context.query.trim().toLocaleLowerCase()))) {
    closeNoteAutocomplete();
    return false;
  }

  const marker = context.kind === "tag" ? "#" : "@";
  const terminator = context.kind === "person" ? "\t" : " ";
  const replacement = marker + item.name + terminator;

  // Der Kontext wird direkt vor der Uebernahme erneut bestimmt. Die
  // Ersetzung erfolgt im vorhandenen DOM statt ueber setEditorText(),
  // damit kein benachbarter Textknoten/Unicode-Buchstabe versetzt wird.
  const liveRange = getLiveAutocompleteRange(editor, context.kind);
  if (!liveRange) {
    mnAutocompleteDiag("selection-no-live-range");
    // Kein unsicherer Fallback auf alte Offsets: sonst bleibt z. B. @s stehen.
    closeNoteAutocomplete();
    return false;
  }
  mnAutocompleteDiag("selection-apply", { kind: context.kind });
  liveRange.deleteContents();
  const inserted = document.createTextNode(replacement);
  liveRange.insertNode(inserted);
  const caret = document.createRange();
  caret.setStart(inserted, inserted.length);
  caret.collapse(true);
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(caret);
  syncNotePersonHighlights(editor);

  closeNoteAutocomplete();
  scheduleAutosave();
  if (context.kind === "person") {
    void refreshCurrentNotePersons();
  }
  return true;
}

function insertNoteAutocompleteTerminator(editor: HTMLElement, value: string): Text | null {
  const selection = window.getSelection();
  if (!selection || !selection.isCollapsed || selection.rangeCount !== 1) return null;
  const caret = selection.getRangeAt(0);
  if (!editor.contains(caret.startContainer)) return null;
  const inserted = document.createTextNode(value);
  caret.insertNode(inserted);
  caret.setStart(inserted, inserted.length); caret.collapse(true);
  selection.removeAllRanges(); selection.addRange(caret);
  return inserted;
}

function queueNoteAutocompleteSelection(editor: HTMLElement, context: NoteAutocompleteContext, key: string): boolean {
  const range = getLiveAutocompleteRange(editor, context.kind);
  if (!range) return false;
  const original = range.toString();
  const span = document.createElement("span");
  span.dataset.noteAutocompletePending = "true";
  span.appendChild(range.extractContents()); range.insertNode(span);
  const separator = document.createTextNode(context.kind === "person" ? "\t" : " ");
  span.after(separator);
  const caret = document.createRange(); caret.setStart(separator, separator.length); caret.collapse(true);
  const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(caret);
  const job = { editor, sequence: itemChangeSequence, span };
  pendingNoteAutocomplete.add(job);
  closeNoteAutocomplete(); scheduleAutosave();
  void (async () => {
    let changed = false;
    const stillValid = () => job.sequence === itemChangeSequence && editor.contains(span) && span.textContent === original &&
      editor.contains(separator) && separator.data.startsWith(context.kind === "person" ? "\t" : " ");
    const fallbackEnter = () => {
      if (key === "Enter" && stillValid()) { separator.replaceData(0, 1, "\n"); changed = true; }
    };
    try {
      const items = rankNoteAutocompleteItems(await loadNoteAutocompleteItems(context.kind), context.query);
      if (!stillValid()) return;
      if (items.length > 0) {
        span.replaceWith(document.createTextNode((context.kind === "tag" ? "#" : "@") + items[0].name));
        changed = true;
      } else fallbackEnter();
    } catch {
      fallbackEnter();
      mnAutocompleteDiag("deferred-selection-unavailable", { kind: context.kind });
    } finally {
      if (editor.contains(span)) span.replaceWith(...Array.from(span.childNodes));
      pendingNoteAutocomplete.delete(job);
      if (job.sequence === itemChangeSequence) {
        syncNotePersonHighlights(editor, document.activeElement === editor);
        if (changed) {
          scheduleAutosave();
          if (!noteMarkdownEditing) renderNoteMarkdownView(getEditorText("note-content"));
          if (context.kind === "person") void refreshCurrentNotePersons();
        }
      }
    }
  })();
  return true;
}

function completeNoteAutocompleteKey(editor: HTMLElement, context: NoteAutocompleteContext, key: string): boolean {
  const samePanel = noteAutocompleteKind === context.kind && noteAutocompleteContext?.start === context.start &&
    noteAutocompleteContext?.query === context.query;
  const selected = samePanel ? noteAutocompleteItems[noteAutocompleteSelectedIndex] : undefined;
  const cached = context.kind === "tag" ? noteAutocompleteTags : noteAutocompletePersons;
  if (!cached && !selected) return queueNoteAutocompleteSelection(editor, context, key);
  const items = cached ? rankNoteAutocompleteItems(cached, context.query) : noteAutocompleteItems;
  if (items.length === 0) { closeNoteAutocomplete(); return false; }
  const index = selected ? items.findIndex(item => item.name === selected.name) : 0;
  noteAutocompleteKind = context.kind; noteAutocompleteContext = context; noteAutocompleteItems = items;
  return applyNoteAutocompleteSelection(editor, index < 0 ? 0 : index);
}

function insertPersonTerminator(editor: HTMLElement): boolean {
  const context = getNoteAutocompleteContext(editor);
  if (!context || context.kind !== "person" || context.query.trim().length < 2) {
    return false;
  }

  if (!insertNoteAutocompleteTerminator(editor, "\t")) return false;
  syncNotePersonHighlights(editor);
  closeNoteAutocomplete();
  scheduleAutosave();
  void refreshCurrentNotePersons();
  return true;
}

function insertTagTerminator(editor: HTMLElement): boolean {
  const context = getNoteAutocompleteContext(editor);
  if (!context || context.kind !== "tag" || context.query.trim().length < 1) {
    return false;
  }

  if (!insertNoteAutocompleteTerminator(editor, " ")) return false;
  syncNotePersonHighlights(editor);
  closeNoteAutocomplete();
  scheduleAutosave();
  return true;
}

function handleNoteAutocompleteKeyDown(
  editor: HTMLElement,
  event: KeyboardEvent
): boolean {
  if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey || (event.shiftKey && event.key === "Tab")) return false;
  // Fuer normale Editor-Navigation keinerlei DOM-/Range-Arbeit ausfuehren.
  // getNoteAutocompleteContext() ist bei contenteditable vergleichsweise teuer
  // und wurde bisher auch fuer Tasten aufgerufen, die uns gar nicht betreffen.
  const isAutocompleteNavigationKey =
    event.key === "ArrowDown" || event.key === "ArrowUp" ||
    event.key === "Enter" || event.key === "Escape";
  const isTokenTerminatorKey = event.key === "Tab";

  if (!isAutocompleteNavigationKey && !isTokenTerminatorKey) {
    return false;
  }

  const panel = document.getElementById("note-autocomplete");
  const panelVisible = Boolean(
    panel && !panel.hidden && noteAutocompleteItems.length > 0 && noteAutocompleteKind
  );

  if (!panelVisible && event.key !== "Tab" && event.key !== "Enter") return false;

  // Enter and Tab must also work while the first list is still being fetched.
  const currentContext = getNoteAutocompleteContext(editor);
  if ((event.key === "Tab" || event.key === "Enter") && currentContext?.query.trim() &&
      completeNoteAutocompleteKey(editor, currentContext, event.key)) {
    event.preventDefault(); return true;
  }

  // Pfeiltasten/Enter/Escape interessieren nur bei sichtbarer Vorschlagsliste.
  // Insbesondere ArrowUp/ArrowDown im normalen Editor bleiben dadurch komplett
  // auf dem nativen WebKit-Pfad. TAB muss dagegen auch ohne Liste ein Token
  // abschliessen koennen und benoetigt deshalb weiterhin den Caret-Kontext.
  if (!panelVisible && !isTokenTerminatorKey) {
    return false;
  }

  mnAutocompleteDiag("keydown", { key: event.key, panelVisible, kind: currentContext?.kind ?? null,
    queryLength: currentContext?.query.length ?? 0, itemCount: noteAutocompleteItems.length });
  const autocompleteActive = Boolean(
    panelVisible &&
    currentContext &&
    currentContext.kind === noteAutocompleteKind
  );

  // Eine noch kurz sichtbare (debouncte) Liste darf normale Editor-Tasten
  // nicht schlucken, wenn der Caret inzwischen ausserhalb eines aktiven
  // #/@-Tokens steht.
  if (autocompleteActive) {
    if (event.key === "ArrowDown") {
      event.preventDefault();
      noteAutocompleteSelectedIndex =
        (noteAutocompleteSelectedIndex + 1) % noteAutocompleteItems.length;
      renderNoteAutocomplete(editor);
      return true;
    }

    if (event.key === "ArrowUp") {
      event.preventDefault();
      noteAutocompleteSelectedIndex =
        (noteAutocompleteSelectedIndex - 1 + noteAutocompleteItems.length) %
        noteAutocompleteItems.length;
      renderNoteAutocomplete(editor);
      return true;
    }

    if (event.key === "Enter" || event.key === "Tab") {
      event.preventDefault();
      mnAutocompleteDiag("select-attempt", { index: noteAutocompleteSelectedIndex });
      applyNoteAutocompleteSelection(editor, noteAutocompleteSelectedIndex);
      return true;
    }

    if (event.key === "Escape") {
      event.preventDefault();
      closeNoteAutocomplete();
      return true;
    }
  }

  // Auch ohne ausgewählten Vorschlag schließt TAB das aktuelle Token ab:
  // @Person mit echtem TAB als eindeutigem Trenner,
  // #Tag mit einem normalen Leerzeichen.
  if (event.key === "Tab") {
    if (insertPersonTerminator(editor) || insertTagTerminator(editor)) {
      event.preventDefault();
      return true;
    }
  }

  return false;
}

type TagInfo = {
  name: string;
  normalizedName: string;
  count?: number;
};

function isTagActive(normalizedName: string): boolean {
  return activeTags.some((tag) => tag.normalizedName === normalizedName);
}

function setActiveTags(tags: TagInfo[]): void {
  activeTags = tags.filter(
    (tag, index, items) =>
      Boolean(tag.normalizedName) &&
      items.findIndex((item) => item.normalizedName === tag.normalizedName) === index
  );

  const button = document.getElementById("btn-tags");
  const label = document.getElementById("tags-filter-label");
  const count = document.getElementById("tags-count");
  const active = activeTags.length > 0;

  button?.classList.toggle("active", active);
  button?.setAttribute("aria-pressed", active ? "true" : "false");

  if (activeTags.length === 1) {
    const tag = activeTags[0];
    button?.setAttribute("title", "Tagfilter: #" + tag.name);
    if (label) label.textContent = "#" + tag.name;
  } else if (activeTags.length > 1) {
    button?.setAttribute(
      "title",
      "Tagfilter: " + activeTags.map((tag) => "#" + tag.name).join(" + ")
    );
    if (label) label.textContent = "#" + activeTags.length;
  } else {
    button?.setAttribute("title", uiText("outlook.tags-auswahlen"));
    if (label) label.textContent = "#";
  }

  if (count) count.hidden = active;
}

function toggleTagSelection(tag: TagInfo): void {
  if (isTagActive(tag.normalizedName)) {
    setActiveTags(activeTags.filter((item) => item.normalizedName !== tag.normalizedName));
  } else {
    setActiveTags([...activeTags, tag]);
  }
}

function closeTagPanel(): void {
  tagPanelOpen = false;
  closePersonPanel();
  const panel = document.getElementById("tag-filter-panel");
  const button = document.getElementById("btn-tags");
  if (panel) panel.hidden = true;
  button?.setAttribute("aria-expanded", "false");
}

async function toggleTagPanel(): Promise<void> {
  if (tagPanelOpen) {
    closeTagPanel();
    return;
  }

  closePersonPanel();
  const panel = document.getElementById("tag-filter-panel");
  const button = document.getElementById("btn-tags");
  if (!panel) return;

  tagPanelOpen = true;
  panel.hidden = false;
  panel.textContent = uiText("outlook.tags-werden-geladen");
  button?.setAttribute("aria-expanded", "true");

  try {
    const response = await fetch(AgentUrl + "/tags");
    if (!response.ok) throw new Error("Agent returned HTTP " + response.status);
    const result = await response.json();
    const tags: TagInfo[] = Array.isArray(result.items) ? result.items : [];
    setInfoText("tags-count", result.count ?? tags.length);
    renderTagPanel(tags);
  } catch (error) {
    console.error("Tags konnten nicht geladen werden:", error);
    panel.textContent = uiText("outlook.tags-nicht-verfugbar");
  }
}

function renderTagPanel(tags: TagInfo[]): void {
  const panel = document.getElementById("tag-filter-panel");
  if (!panel) return;
  panel.innerHTML = "";

  const allButton = document.createElement("button");
  allButton.type = "button";
  allButton.className = "tag-filter-item" + (activeTags.length === 0 ? " active" : "");
  const allLabel = document.createElement("span");
  allLabel.textContent = uiText("outlook.alle-tags");
  allButton.appendChild(allLabel);
  allButton.onclick = (event) => {
    event.stopPropagation();
    setActiveTags([]);
    renderTagPanel(tags);
    void refreshSearchForCurrentState();
  };
  panel.appendChild(allButton);

  for (const tag of tags) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "tag-filter-item" +
      (isTagActive(tag.normalizedName) ? " active" : "");

    const name = document.createElement("span");
    name.textContent = "#" + tag.name;
    button.appendChild(name);

    const count = document.createElement("span");
    count.className = "tag-filter-item-count";
    count.textContent = String(tag.count ?? 0);
    button.appendChild(count);

    button.onclick = (event) => {
      event.stopPropagation();
      toggleTagSelection(tag);
      renderTagPanel(tags);
      void refreshSearchForCurrentState();
    };

    panel.appendChild(button);
  }
}

async function refreshCurrentNoteTags(): Promise<void> {
  const container = document.getElementById("note-tags");
  if (!container) return;

  if (!currentNoteExists || !currentMailNotesId) {
    if (container.childElementCount > 0 || !container.hidden) {
      container.innerHTML = "";
      container.hidden = true;
    }
    return;
  }

  try {
    const response = await fetch(
      AgentUrl + "/note/tags?mailNotesId=" + encodeURIComponent(currentMailNotesId)
    );
    if (!response.ok) return;

    const result = await response.json();
    const tags: TagInfo[] = Array.isArray(result.items) ? result.items : [];

    // Die Anzeige nur neu aufbauen, wenn sich die Tag-Liste wirklich geändert hat.
    // So bleibt die Höhe unter dem Editor beim Autosave stabil und es ruckelt nicht.
    const newSignature = tags.map((tag) => tag.normalizedName || tag.name).join("\u0001");
    const currentSignature = Array.from(
      container.querySelectorAll<HTMLButtonElement>(".note-tag")
    )
      .map((button) => (button.dataset.normalizedName || button.textContent || "").replace(/^#/, ""))
      .join("\u0001");

    if (newSignature === currentSignature) {
      return;
    }

    if (tags.length === 0) {
      container.innerHTML = "";
      container.hidden = true;
      return;
    }

    const fragment = document.createDocumentFragment();
    for (const tag of tags) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "note-tag";
      button.dataset.normalizedName = tag.normalizedName || tag.name;
      button.textContent = "#" + tag.name;
      button.title = uiText("outlook.filter-by-tag", { tag: tag.name });
      button.onclick = (event) => {
        event.stopPropagation();
        toggleTagSelection(tag);
        void refreshSearchForCurrentState();
        document.querySelector(".search-card")?.scrollIntoView({ block: "nearest" });
      };
      fragment.appendChild(button);
    }

    container.replaceChildren(fragment);
    container.hidden = false;
  } catch {
    // Tag-Anzeige ist Komfortfunktion.
  }
}

type PersonInfo = {
  name: string;
  normalizedName: string;
  count?: number;
};

function normalizePersonName(value: unknown): string {
  return normalizeOfficeText(value).trim().toLocaleLowerCase();
}

function resolveCurrentMailPersonAddress(personName: string): string {
  const item = Office.context.mailbox.item as any;
  if (!item) return "";

  const wantedName = normalizePersonName(personName);
  if (!wantedName) return "";

  const candidates: Array<{ displayName?: string; emailAddress?: string }> = [];
  const addCandidate = (candidate: any) => {
    if (candidate && typeof candidate === "object") {
      candidates.push(candidate);
    }
  };

  addCandidate(item.from);
  for (const candidate of Array.isArray(item.to) ? item.to : []) addCandidate(candidate);
  for (const candidate of Array.isArray(item.cc) ? item.cc : []) addCandidate(candidate);

  const addresses = candidates
    .filter((candidate) => normalizePersonName(candidate.displayName) === wantedName)
    .map((candidate) => (candidate.emailAddress || "").toString().trim())
    .filter(Boolean);

  const uniqueAddresses = Array.from(new Set(addresses.map((address) => address.toLocaleLowerCase())));
  if (uniqueAddresses.length !== 1) return "";

  return addresses.find((address) => address.toLocaleLowerCase() === uniqueAddresses[0]) || "";
}

function composeMailToPerson(person: PersonInfo): void {
  const emailAddress = resolveCurrentMailPersonAddress(person.name);
  const form: any = {};

  // Nur eine eindeutig aus der aktuellen Mail ermittelte SMTP-Adresse
  // vorbelegen. Einen bloßen Anzeigenamen behandelt Outlook hier als
  // ungültige Mailadresse, statt die normale Namensauflösung auszuführen.
  if (emailAddress) {
    form.toRecipients = [emailAddress];
  }

  try {
    Office.context.mailbox.displayNewMessageForm(form);
  } catch (error) {
    console.error("Neue E-Mail konnte nicht geöffnet werden:", error);
  }
}

function filterNotesByPerson(person: PersonInfo): void {
  setActivePersons([person]);
  closePersonContextMenu();
  void refreshSearchForCurrentState();
  document.querySelector(".search-card")?.scrollIntoView({ block: "nearest" });
}

function closePersonContextMenu(): void {
  document.getElementById("person-context-menu")?.remove();
}

function showPersonContextMenu(person: PersonInfo, clientX: number, clientY: number): void {
  closePersonContextMenu();

  const menu = document.createElement("div");
  menu.id = "person-context-menu";
  menu.className = "person-context-menu";
  menu.setAttribute("role", "menu");

  const addItem = (label: string, action: () => void) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "person-context-menu-item";
    button.textContent = label;
    button.onclick = (event) => {
      event.stopPropagation();
      closePersonContextMenu();
      action();
    };
    menu.appendChild(button);
  };

  addItem(uiText("outlook.e-mail-schreiben"), () => composeMailToPerson(person));
  addItem(uiText("outlook.notes-with-person", { name: person.name }), () => filterNotesByPerson(person));

  document.body.appendChild(menu);

  const rect = menu.getBoundingClientRect();
  const margin = 6;
  const left = Math.max(margin, Math.min(clientX, window.innerWidth - rect.width - margin));
  const top = Math.max(margin, Math.min(clientY, window.innerHeight - rect.height - margin));
  menu.style.left = left + "px";
  menu.style.top = top + "px";
}

function isPersonActive(normalizedName: string): boolean {
  return activePersons.some((person) => person.normalizedName === normalizedName);
}

function setActivePersons(persons: PersonInfo[]): void {
  activePersons = persons.filter(
    (person, index, items) =>
      Boolean(person.normalizedName) &&
      items.findIndex((item) => item.normalizedName === person.normalizedName) === index
  );

  const button = document.getElementById("btn-persons");
  const label = document.getElementById("persons-filter-label");
  const count = document.getElementById("persons-count");
  const active = activePersons.length > 0;

  button?.classList.toggle("active", active);
  button?.setAttribute("aria-pressed", active ? "true" : "false");

  if (activePersons.length === 1) {
    const person = activePersons[0];
    button?.setAttribute("title", "Personenfilter: @" + person.name);
    if (label) label.textContent = "@" + person.name;
  } else if (activePersons.length > 1) {
    button?.setAttribute(
      "title",
      "Personenfilter: " + activePersons.map((person) => "@" + person.name).join(" + ")
    );
    if (label) label.textContent = "@" + activePersons.length;
  } else {
    button?.setAttribute("title", uiText("outlook.personen-auswahlen"));
    if (label) label.textContent = "@";
  }

  if (count) count.hidden = active;
}

function togglePersonSelection(person: PersonInfo): void {
  if (isPersonActive(person.normalizedName)) {
    setActivePersons(activePersons.filter((item) => item.normalizedName !== person.normalizedName));
  } else {
    setActivePersons([...activePersons, person]);
  }
}

function closePersonPanel(): void {
  personPanelOpen = false;
  const panel = document.getElementById("person-filter-panel");
  const button = document.getElementById("btn-persons");
  if (panel) panel.hidden = true;
  button?.setAttribute("aria-expanded", "false");
}

async function togglePersonPanel(): Promise<void> {
  if (personPanelOpen) {
    closePersonPanel();
    return;
  }

  closeTagPanel();
  const panel = document.getElementById("person-filter-panel");
  const button = document.getElementById("btn-persons");
  if (!panel) return;

  personPanelOpen = true;
  panel.hidden = false;
  panel.textContent = uiText("outlook.personen-werden-geladen");
  button?.setAttribute("aria-expanded", "true");

  try {
    const response = await fetchAgentWithStartupRetry("/persons");
    if (!personPanelOpen) return;

    const result = await response.json();
    const persons: PersonInfo[] = Array.isArray(result.items) ? result.items : [];
    setInfoText("persons-count", result.count ?? persons.length);
    renderPersonPanel(persons);
  } catch (error) {
    console.error("Personen konnten nicht geladen werden:", error);
    if (personPanelOpen) {
      panel.textContent = uiText("outlook.personen-nicht-verfugbar");
    }
  }
}

function renderPersonPanel(persons: PersonInfo[]): void {
  const panel = document.getElementById("person-filter-panel");
  if (!panel) return;
  panel.innerHTML = "";

  const allButton = document.createElement("button");
  allButton.type = "button";
  allButton.className = "person-filter-item" + (activePersons.length === 0 ? " active" : "");
  const allLabel = document.createElement("span");
  allLabel.textContent = uiText("outlook.alle-personen");
  allButton.appendChild(allLabel);
  allButton.onclick = (event) => {
    event.stopPropagation();
    setActivePersons([]);
    renderPersonPanel(persons);
    void refreshSearchForCurrentState();
  };
  panel.appendChild(allButton);

  for (const person of persons) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "person-filter-item" +
      (isPersonActive(person.normalizedName) ? " active" : "");

    const name = document.createElement("span");
    name.textContent = "@" + person.name;
    button.appendChild(name);

    const count = document.createElement("span");
    count.className = "person-filter-item-count";
    count.textContent = String(person.count ?? 0);
    button.appendChild(count);

    button.onclick = (event) => {
      event.stopPropagation();
      togglePersonSelection(person);
      renderPersonPanel(persons);
      void refreshSearchForCurrentState();
    };

    panel.appendChild(button);
  }
}

function getCurrentNotePersonsFromEditor(): PersonInfo[] {
  const text = getEditorText("note-content");
  const persons: PersonInfo[] = [];
  const seen = new Set<string>();

  for (const match of findNotePersons(text)) {
    const name = match.name;
    const normalizedName = normalizePersonName(name);
    if (!name || !normalizedName || seen.has(normalizedName)) continue;

    seen.add(normalizedName);
    persons.push({ name, normalizedName });
  }

  return persons;
}

function renderCurrentNotePersons(persons: PersonInfo[]): void {
  const container = document.getElementById("note-persons");
  if (!container) return;

  const newSignature = persons.map((person) => person.normalizedName || person.name).join("\u0001");
  const currentSignature = Array.from(
    container.querySelectorAll<HTMLButtonElement>(".note-person")
  )
    .map((button) => (button.dataset.normalizedName || button.textContent || "").replace(/^@/, ""))
    .join("\u0001");

  if (newSignature === currentSignature) return;

  if (persons.length === 0) {
    container.innerHTML = "";
    container.hidden = true;
    return;
  }

  const fragment = document.createDocumentFragment();
  for (const person of persons) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "note-person";
    button.dataset.normalizedName = person.normalizedName || person.name;
    button.textContent = "@" + person.name;
    button.title = uiText("outlook.compose-to-person", { name: person.name });
    button.onclick = (event) => {
      event.stopPropagation();
      closePersonContextMenu();
      composeMailToPerson(person);
    };
    button.oncontextmenu = (event) => {
      event.preventDefault();
      event.stopPropagation();
      showPersonContextMenu(person, event.clientX, event.clientY);
    };
    fragment.appendChild(button);
  }

  container.replaceChildren(fragment);
  container.hidden = false;
}

async function refreshCurrentNotePersons(): Promise<void> {
  // Die Chips unter dem Editor spiegeln bewusst den aktuellen Editorinhalt
  // wider, nicht den zuletzt vom Agent gespeicherten Stand. Dadurch erscheint
  // auch eine manuelle Aenderung innerhalb eines @Person-Tokens sofort.
  renderCurrentNotePersons(getCurrentNotePersonsFromEditor());
}

async function toggleFavoritesFilter(): Promise<void> {
  // Favoriten ist wie Tags/Personen ein eigener Suchfilter.
  // Eine eventuell geöffnete Auswahlliste gehört beim Wechsel hierher geschlossen.
  closeTagPanel();
  closePersonPanel();

  setFavoritesFilterActive(!favoritesFilterActive);
  await refreshSearchForCurrentState();

  const input = document.getElementById("search-input") as HTMLInputElement | null;
  input?.focus();
}

function setFavoritesFilterActive(active: boolean): void {
  favoritesFilterActive = active;
  const button = document.getElementById("btn-favorites");
  button?.classList.toggle("active", favoritesFilterActive);
  button?.setAttribute("aria-pressed", favoritesFilterActive ? "true" : "false");
}

async function refreshSearchForCurrentState(): Promise<void> {
  if (searchTimer !== undefined) {
    window.clearTimeout(searchTimer);
    searchTimer = undefined;
  }

  const input = document.getElementById("search-input") as HTMLInputElement | null;
  const searchText = input?.value.trim() ?? "";

  if (searchText || favoritesFilterActive || dueFilterActive || activeTags.length > 0 || activePersons.length > 0) {
    await searchNotes(
      searchText,
      favoritesFilterActive,
      activeTags.map((tag) => tag.normalizedName),
      activePersons.map((person) => person.normalizedName)
    );
  } else {
    searchSequence++;
    clearSearchResults();
  }
}

async function loadFavorites(): Promise<void> {
  const sequence = ++searchSequence;
  setText("search-status", uiText("extra.favourites-loading"));

  try {
    const response = await fetch(AgentUrl + "/favorites?limit=100");
    if (!response.ok) throw new Error("Agent returned HTTP " + response.status);
    const result = await response.json();
    if (sequence !== searchSequence || !favoritesFilterActive) return;

    const items: SearchResultItem[] = Array.isArray(result.items) ? result.items : [];
    setInfoText("favorites-count", result.count ?? items.length);
    renderSearchResults(items, true);
  } catch (error) {
    console.error("Favoriten konnten nicht geladen werden:", error);
    if (sequence === searchSequence) {
      clearSearchResults();
      setText("search-status", uiText("outlook.favoriten-nicht-verfugbar"));
    }
  }
}

type MailNotesStats = {
  notes: number;
  mailLinks: number;
  favorites: number;
  tags: number;
  persons: number;
  version: string;
};


async function loadDatabasePath(): Promise<string> {
  const response = await fetch(AgentUrl + "/version");
  if (!response.ok) throw new Error("Agent returned HTTP " + response.status);
  const info = await response.json();
  const path = (info.databasePath || "").toString();
  setInfoText("info-database-path", path || "–");
  return path;
}

function setupDatabasePathButton(): void {
  const button = document.getElementById("btn-database-path") as HTMLButtonElement | null;
  if (!button) return;

  button.onclick = async () => {
    try {
      const currentPath = await loadDatabasePath();
      const requestedPath = window.prompt(
        uiText("outlook.neuer-datenbankpfad-oder-zielordner") +
        uiText("outlook.existiert-dort-bereits-eine-mailnotes-sqlite-wird") +
        uiText("outlook.andernfalls-wird-die-aktuelle-datenbank-dorthin-kopiert"),
        currentPath
      );

      if (requestedPath === null || requestedPath.trim() === "") return;

      button.disabled = true;
      setInfoText("info-status", uiText("outlook.datenbank-wird-umgestellt"));

      const body = new URLSearchParams();
      body.append("path", requestedPath.trim());
      const response = await fetch(AgentUrl + "/database/path", { method: "POST", body });
      const result = await response.json();

      if (!response.ok || !result.ok) {
        throw new Error(result.message || uiText("outlook.datenbankpfad-konnte-nicht-geandert-werden"));
      }

      setInfoText("info-database-path", result.databasePath || requestedPath.trim());
      if (result.mode === "adopted") {
        setInfoText("info-status", uiText("outlook.vorhandene-datenbank-ubernommen"));
      } else if (result.mode === "moved") {
        setInfoText("info-status", uiText("outlook.datenbank-verschoben"));
      } else {
        setInfoText("info-status", uiText("outlook.datenbankpfad-unverandert"));
      }

      await loadNote(itemChangeSequence);
      void refreshStatisticsCounts();
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      setInfoText("info-status", message);
    } finally {
      button.disabled = false;
    }
  };
}

function setupInfoPanel(): void {
  setupLanguageSettings(AgentUrl, async () => !currentMailNotesId || await requestAutosave(true));
  const button = document.getElementById("btn-info");
  const card = document.getElementById("info-card");

  if (!button || !card) {
    return;
  }

  const closeInfoPanel = () => {
    card.hidden = true;
    button.setAttribute("aria-expanded", "false");
    button.classList.remove("active");
  };

  button.onclick = () => {
    const opening = card.hidden;

    if (opening) {
      card.hidden = false;
      button.setAttribute("aria-expanded", "true");
      button.classList.add("active");
      void loadStatistics();
      void loadDatabasePath();
      void iconAppearance.refresh();
    void noteAutoLock.refresh();
    void exchangeReceiveSettings.refresh();
    } else {
      closeInfoPanel();
    }
  };

  document.addEventListener("click", (event) => {
    const target = event.target as Node | null;
    if (!target || card.hidden) {
      return;
    }

    if (!card.contains(target) && !button.contains(target)) {
      closeInfoPanel();
    }
  });
}

async function loadStatistics(): Promise<void> {
  setInfoText("info-status", uiText("outlook.wird-aktualisiert"));

  try {
    const response = await fetch(AgentUrl + "/stats");

    if (!response.ok) {
      throw new Error("Agent returned HTTP " + response.status);
    }

    const stats = await response.json() as MailNotesStats;
    setInfoText("info-notes", stats.notes);
    setInfoText("info-mail-links", stats.mailLinks);
    setInfoText("info-favorites", stats.favorites);
    setInfoText("info-tags", stats.tags);
    setInfoText("info-persons", stats.persons);
    setInfoText("favorites-count", stats.favorites);
    setInfoText("tags-count", stats.tags);
    setInfoText("persons-count", stats.persons);
    setInfoText("info-version", stats.version || "–");
    setInfoText("info-build", __MAILNOTES_BUILD_TIME__ || "–");
    setInfoText("info-commit", __MAILNOTES_BUILD_COMMIT__ || "–");
    setInfoText("info-status", "");
  } catch (error) {
    console.error("MailNotes-Statistik konnte nicht geladen werden:", error);
    setInfoText("info-status", uiText("outlook.informationen-nicht-verfugbar"));
  }
}

function setInfoText(id: string, value: unknown): void {
  const element = document.getElementById(id);
  if (!element) {
    return;
  }

  element.textContent = (id === "info-status" && (value === null || value === undefined || value === ""))
    ? ""
    : (value === null || value === undefined || value === "" ? "–" : String(value));
}

type SearchResultItem = {
  mailNotesId: string;
  messageId: string;
  itemId: string;
  subject: string;
  senderName: string;
  senderAddress: string;
  mailDate: string;
  modifiedAt: string;
  snippet: string;
  reminderUtc?: string;
  completedUtc?: string;
  tags: string[];
  persons: string[];
};

function scheduleSearch(searchText: string): void {
  if (searchTimer !== undefined) {
    window.clearTimeout(searchTimer);
  }

  const trimmed = searchText.trim();
  if (!trimmed && !favoritesFilterActive && !dueFilterActive && activeTags.length === 0 && activePersons.length === 0) {
    clearSearchResults();
    return;
  }

  setText(
    "search-status",
    favoritesFilterActive || activeTags.length > 0 || activePersons.length > 0 ? uiText("outlook.gefilterte-suche") : uiText("outlook.suche")
  );
  // Bereits beim Planen wird eine laufende aeltere Suche ungueltig. So kann
  // deren Antwort nicht waehrend der Debounce-Zeit wieder alte Treffer malen.
  searchSequence++;
  searchTimer = window.setTimeout(() => {
    searchTimer = undefined;
    void searchNotes(trimmed, favoritesFilterActive, activeTags.map((tag) => tag.normalizedName), activePersons.map((person) => person.normalizedName));
  }, 250);
}

function selectReminderFilter(state: string): void {
  const options = Array.from(document.querySelectorAll<HTMLButtonElement>("[data-reminder-filter]"));
  const selected = options.find(option => option.dataset.reminderFilter === state);
  if (!selected) return;
  reminderFilterState = state;
  dueFilterActive = state !== "off";
  const panel = document.getElementById("reminder-filter-panel");
  if (panel) panel.hidden = true;
  document.getElementById("btn-due")?.setAttribute("aria-expanded", "false");
  options.forEach(option => option.setAttribute("aria-checked", String(option === selected)));
  const summary = document.getElementById("reminder-filter-summary");
  if (summary) {
    const label = selected.querySelector(".reminder-option-label");
    const icon = selected.querySelector('[aria-hidden="true"]')?.textContent || "";
    summary.textContent = dueFilterActive
      ? (label ? (icon + " " + label.textContent).trim() : selected.textContent!.trim()) : "";
    summary.setAttribute("data-state", state);
  }
  updateNoteWorkflowUI();
  void refreshSearchForCurrentState();
}

function showAllDueReminders(): void {
  clearSearch();
  selectReminderFilter("due");
}

function clearSearch(): void {
  const input = document.getElementById("search-input") as HTMLInputElement;
  if (input) {
    input.value = "";
    input.focus();
  }

  if (searchTimer !== undefined) {
    window.clearTimeout(searchTimer);
    searchTimer = undefined;
  }

  setFavoritesFilterActive(false);
  dueFilterActive = false;
  reminderFilterState = "off";
  const summary = document.getElementById("reminder-filter-summary");
  if (summary) { summary.textContent = ""; summary.setAttribute("data-state", "off"); }
  document.getElementById("reminder-filter-panel")!.hidden = true;
  document.getElementById("btn-due")?.setAttribute("aria-expanded", "false");
  document.querySelectorAll<HTMLButtonElement>("[data-reminder-filter]").forEach(option =>
    option.setAttribute("aria-checked", String(option.dataset.reminderFilter === "off")));
  updateNoteWorkflowUI();
  setActiveTags([]);
  setActivePersons([]);
  closeTagPanel();
  closePersonPanel();
  searchSequence++;
  clearSearchResults();
}

function clearSearchResults(): void {
  const results = document.getElementById("search-results");
  if (results) {
    results.innerHTML = "";
    results.hidden = true;
  }
  const status = document.getElementById("search-status");
  if (status) status.textContent = "";
}

async function searchNotes(
  searchText: string,
  favoriteOnly: boolean = false,
  tagNormalizedNames: string[] = [],
  personNormalizedNames: string[] = []
): Promise<void> {
  const sequence = ++searchSequence;

  try {
    const response = await fetch(
      AgentUrl + "/search?q=" + encodeURIComponent(searchText) + "&limit=50" +
      (favoriteOnly ? "&favorite=1" : "") +
      (dueFilterActive ? "&reminders=1&reminderState=" + encodeURIComponent(reminderFilterState) : "") +
      (tagNormalizedNames.length > 0 ? "&tags=" + encodeURIComponent(tagNormalizedNames.join("|")) : "") +
      (personNormalizedNames.length > 0 ? "&persons=" + encodeURIComponent(personNormalizedNames.join("|")) : "")
    );

    if (!response.ok) {
      throw new Error("Agent returned HTTP " + response.status);
    }

    const result = await response.json();
    if (sequence !== searchSequence) {
      return;
    }

    const items: SearchResultItem[] = Array.isArray(result.items)
      ? result.items
      : [];

    renderSearchResults(
      items,
      favoriteOnly && tagNormalizedNames.length === 0 && personNormalizedNames.length === 0
    );
  } catch (error) {
    console.error("MailNotes-Suche fehlgeschlagen:", error);
    if (sequence === searchSequence) {
      clearSearchResults();
      setText("search-status", uiText("outlook.suche-nicht-verfugbar"));
    }
  }
}

function readableSearchSnippet(value: string): string {
  // FTS markiert Treffer mit eckigen Klammern. Gekürzte Bildreferenzen
  // müssen ebenfalls vollständig aus der Vorschau verschwinden.
  const text = value.replace(/\[color=(?:gray|red|orange|green|teal|blue|violet)\]|\[\/color\]|\[size=(?:small|tiny)\]|\[\/size\]/g,
    (token, offset) => isNoteMarkdownEscaped(value, offset) ? token : "")
    .replace(/[\[\]]/g, (character, offset, original) => isNoteMarkdownEscaped(original, offset) ? character : "")
    .replace(/![^()\n]*\(mailnotes-image:[^)]*(?:\)|$)/g, " 🖼 Bild ")
    .replace(/([^()\n]+)\((?:https?:\/\/|mailto:)[^)]*\)/g, "$1");
  const output = document.createElement("span");
  appendNoteMarkdown(output, text, { value: 0 });
  return (output.textContent || "").replace(/\s+/g, " ").trim();
}

function renderSearchResults(items: SearchResultItem[], favoritesOnly = false): void {
  const results = document.getElementById("search-results");
  if (!results) {
    return;
  }

  results.innerHTML = "";
  results.hidden = false;

  if (items.length === 0) {
    setText("search-status", uiText("outlook.keine-treffer"));
    return;
  }

  setText(
    "search-status",
    items.length === 1
      ? "1 " + uiText(favoritesOnly ? "outlook.favorit" : "outlook.treffer")
      : items.length + " " + uiText(favoritesOnly ? "outlook.favoriten" : "outlook.treffer")
  );

  const fragment = document.createDocumentFragment();

  for (const item of items) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "search-result";

    const subject = document.createElement("span");
    subject.className = "search-result-subject";
    subject.textContent = item.subject || uiText("outlook.ohne-betreff");
    button.appendChild(subject);

    const meta = document.createElement("span");
    meta.className = "search-result-meta";
    const sender = item.senderName || item.senderAddress || uiText("outlook.unbekannter-absender");
    meta.textContent = sender + (item.mailDate ? " · " + formatDate(item.mailDate) : "");
    button.appendChild(meta);

    if (dueFilterActive && item.reminderUtc) {
      const reminder = document.createElement("span");
      reminder.className = "search-result-reminder";
      reminder.textContent = "↺ " + formatWorkflowDate(item.reminderUtc);
      reminder.classList.toggle("overdue", !item.completedUtc && Date.parse(item.reminderUtc) <= Date.now());
      reminder.classList.toggle("scheduled", !item.completedUtc && Date.parse(item.reminderUtc) > Date.now());
      button.appendChild(reminder);
    }

    if (item.snippet) {
      const noteRow = document.createElement("span");
      noteRow.className = "search-result-note";

      const noteIcon = document.createElement("span");
      noteIcon.className = "search-result-note-icon";
      noteIcon.setAttribute("aria-label", uiText("outlook.notiz"));
      noteIcon.setAttribute("title", uiText("outlook.notiz"));
      noteRow.appendChild(noteIcon);

      const snippet = document.createElement("span");
      snippet.className = "search-result-snippet";
      snippet.textContent = readableSearchSnippet(item.snippet);
      noteRow.appendChild(snippet);
      button.appendChild(noteRow);
    }

    const tags = Array.isArray(item.tags) ? item.tags.filter(Boolean) : [];
    const persons = Array.isArray(item.persons) ? item.persons.filter(Boolean) : [];
    if (tags.length > 0 || persons.length > 0) {
      const metadata = document.createElement("span");
      metadata.className = "search-result-metadata";

      for (const tag of tags) {
        const chip = document.createElement("span");
        chip.className = "search-result-tag";
        chip.textContent = "#" + tag;
        metadata.appendChild(chip);
      }

      for (const person of persons) {
        const chip = document.createElement("span");
        chip.className = "search-result-person";
        chip.textContent = "@" + person;
        metadata.appendChild(chip);
      }

      button.appendChild(metadata);
    }

    button.onclick = () => {
      const token = item.mailNotesId || item.messageId;
      if (token) {
        void openMailNotesLink("mailnotes:" + encodeURIComponent(token));
      }
    };

    fragment.appendChild(button);
  }

  results.appendChild(fragment);
}

function showMailInformation() {
  const item =
    Office.context.mailbox.item;

  if (!item) {
    setText("mail-subject", "");
    setText("mail-from", "");
    setText("mail-date", "");

    setText("mail-message-id", "");
    setText("mail-conversation-id", "");
    setText("mail-item-id", "");

    return;
  }

  setText(
    "mail-subject",
    item.subject
  );

  setText(
    "mail-from",
    (item as any).from?.displayName
  );

  setText(
    "mail-date",
    formatDate(
      (item as any).dateTimeCreated
    )
  );

  setText(
    "mail-message-id",
    (item as any).internetMessageId
  );

  setText(
    "mail-conversation-id",
    (item as any).conversationId
  );

  setText(
    "mail-item-id",
    (item as any).itemId
  );
}

function formatWorkflowDate(value: string): string {
  const date = new Intl.DateTimeFormat(uiLocale, {
    weekday: "short", day: "2-digit", month: "2-digit", year: "numeric",
    hour: "2-digit", minute: "2-digit"
  }).format(new Date(value));
  return uiText("outlook.workflow-date", { date });
}

function updateNoteWorkflowUI(): void {
  const completed = Boolean(currentCompletedUTC);
  const due = Boolean(currentReminderUTC && !completed && Date.parse(currentReminderUTC) <= Date.now());
  const supported = noteWorkflowSupported;
  const reminderButton = document.getElementById("btn-note-reminder") as HTMLButtonElement | null;
  const completedButton = document.getElementById("btn-note-completed") as HTMLButtonElement | null;
  const reminder = document.getElementById("note-reminder-entry") as HTMLButtonElement | null;
  const completion = document.getElementById("note-completed-entry") as HTMLButtonElement | null;
  const status = document.getElementById("note-workflow-status");
  if (reminderButton) {
    reminderButton.hidden = !supported;
    reminderButton.disabled = noteLock.readOnly || (autosaveSuppressed && noteLoadSequence !== itemChangeSequence) || !getCurrentMailSnapshot();
    reminderButton.classList.toggle("active", Boolean(currentReminderUTC) && !completed);
    reminderButton.classList.toggle("scheduled", Boolean(currentReminderUTC) && !completed && !due);
    reminderButton.classList.toggle("overdue", due);
    reminderButton.title = currentReminderUTC ? uiText("outlook.wiedervorlage-andern") : uiText("outlook.wiedervorlage-setzen");
    reminderButton.setAttribute("aria-label", reminderButton.title);
    reminderButton.setAttribute("aria-haspopup", "dialog");
  }
  if (completedButton) {
    completedButton.hidden = !supported;
    completedButton.disabled = noteLock.readOnly || autosaveSuppressed || !getCurrentMailSnapshot();
    completedButton.classList.toggle("active", completed);
    completedButton.setAttribute("aria-pressed", String(completed));
    completedButton.title = completed ? uiText("outlook.wieder-offnen") : uiText("outlook.als-erledigt-markieren");
    completedButton.setAttribute("aria-label", completedButton.title);
  }
  if (reminder) {
    reminder.hidden = !supported || !currentReminderUTC;
    reminder.textContent = currentReminderUTC ? "↺ " + formatWorkflowDate(currentReminderUTC) : "";
    reminder.classList.toggle("overdue", due);
    reminder.classList.toggle("scheduled", Boolean(currentReminderUTC) && !completed && !due);
    reminder.title = uiText("outlook.wiedervorlage-andern-oder-entfernen");
    reminder.disabled = noteLock.readOnly;
  }
  if (completion) {
    completion.hidden = !supported || !completed;
    completion.textContent = completed ? "✓ " + formatWorkflowDate(currentCompletedUTC) : "";
    completion.title = uiText("outlook.wieder-offnen");
    completion.disabled = noteLock.readOnly;
  }
  if (status) status.hidden = !supported || (!currentReminderUTC && !completed);
  const dueNotice = document.getElementById("reminder-due-notice");
  if (dueNotice) dueNotice.hidden = !supported || dueFilterActive || overdueReminderCount === 0;
  const dueFilter = document.getElementById("btn-due");
  if (dueFilter) {
    dueFilter.hidden = !supported;
    dueFilter.classList.toggle("active", dueFilterActive);
    dueFilter.setAttribute("aria-pressed", String(dueFilterActive));
    dueFilter.setAttribute("data-filter-state", dueFilterActive ? reminderFilterState : "off");
    setText("due-filter-icon", dueFilterActive && reminderFilterState === "completed" ? "✓" : "↺");
  }
  renderReminderFilterCount();
}

function renderReminderFilterCount(): void {
  const counts: Record<string, number | null> = {
    active: dueCount, future: futureReminderCount, due: overdueReminderCount, completed: completedReminderCount
  };
  document.querySelectorAll<HTMLElement>("[data-reminder-count]").forEach(element => {
    const value = counts[element.dataset.reminderCount || ""];
    element.textContent = "(" + (value ?? "–") + ")";
    element.title = value === null ? uiText("outlook.fur-diese-zahl-bitte-den-agenten-aktualisieren") : "";
  });
  const state = dueFilterActive ? reminderFilterState : "off";
  const count = state === "due" ? overdueReminderCount
    : state === "future" ? futureReminderCount
    : state === "completed" ? completedReminderCount : dueCount;
  setInfoText("due-count", count === null ? "–" : count);
  const filter = document.getElementById("btn-due");
  if (!filter) return;
  filter.classList.toggle("has-due", overdueReminderCount > 0 && ["off", "active", "due"].includes(state));
  filter.classList.toggle("has-reminders", count !== null && count > 0 && state !== "completed");
  let label: string;
  if (count === null) {
    label = uiText("outlook.erledigte-wiedervorlagen-bitte-agent-aktualisieren");
  } else {
    const group = state === "due" || state === "future" || state === "completed" ? state : "active";
    const form = count === 1 ? "one" : "other";
    label = uiText(`outlook.reminder-count-${group}-${form}`, { count });
  }
  if ((state === "off" || state === "active") && overdueReminderCount > 0) label += " · " + overdueReminderCount + uiText("outlook.fallig");
  filter.title = label;
  filter.setAttribute("aria-label", label);
}

async function refreshDueCount(): Promise<void> {
  if (!noteWorkflowSupported) return;
  const sequence = ++dueCountRequestSequence;
  try {
    const response = await fetch(AgentUrl + "/reminders/count", { cache: "no-store" });
    if (!response.ok) return;
    const result = await response.json();
    if (sequence !== dueCountRequestSequence || !noteWorkflowSupported ||
        !Number.isInteger(result.count) || result.count < 0) return;
    const overdue = Number.isInteger(result.dueCount) && result.dueCount >= 0 ? result.dueCount : result.count;
    const future = Number.isInteger(result.futureCount) && result.futureCount >= 0
      ? result.futureCount : Math.max(0, result.count - overdue);
    const completed = Number.isInteger(result.completedCount) && result.completedCount >= 0 ? result.completedCount : null;
    const changed = result.count !== dueCount || overdue !== overdueReminderCount ||
      future !== futureReminderCount || completed !== completedReminderCount;
    overdueReminderCount = overdue;
    futureReminderCount = future;
    completedReminderCount = completed;
    dueCount = result.count;
    const dueNotice = document.getElementById("reminder-due-notice");
    if (dueNotice) {
      dueNotice.hidden = overdue === 0 || dueFilterActive;
      const text = "↺ " + overdue + uiText("outlook.fallig");
      const action = document.getElementById("reminder-due-action");
      if (action) {
        if (action.textContent !== text) action.textContent = text;
        action.setAttribute("aria-label", (overdue === 1 ? uiText("outlook.1-fallige-wiedervorlage") : overdue + uiText("outlook.fallige-wiedervorlagen")) + uiText("outlook.anzeigen-suche-und-andere-filter-zurucksetzen"));
      }
    }
    renderReminderFilterCount();
    if (changed && dueFilterActive) void refreshSearchForCurrentState();
  } catch { /* Beim nächsten Intervall erneut versuchen. */ }
}

async function saveNoteWorkflow(): Promise<boolean> {
  updateNoteWorkflowUI();
  scheduleAutosave();
  return await requestAutosave(true);
}

async function toggleNoteCompleted(): Promise<void> {
  if (noteLock.readOnly || !noteWorkflowSupported || autosaveSuppressed) return;
  currentCompletedUTC = currentCompletedUTC ? "" : new Date().toISOString();
  await saveNoteWorkflow();
}

function openPendingReminderDialog(expectedSequence: number): void {
  const pending = pendingReminderDialog;
  if (!pending || autosaveSuppressed || expectedSequence !== itemChangeSequence ||
      pending.sequence !== expectedSequence) return;
  pendingReminderDialog = null;
  if (pending.messageId === getCurrentMailSnapshot()?.messageId) showReminderDialog();
}

function showReminderDialog(): void {
  fileLog("reminder dialog requested", { loading: autosaveSuppressed, supported: noteWorkflowSupported, dialogExists: Boolean(document.getElementById("note-reminder-dialog")) }, true);
  if (noteLock.readOnly || !noteWorkflowSupported || document.getElementById("note-reminder-dialog")) return;
  const identity = getCurrentMailSnapshot();
  if (!identity) return;
  if (autosaveSuppressed) {
    if (noteLoadSequence === itemChangeSequence) {
      pendingReminderDialog = { sequence: itemChangeSequence, messageId: identity.messageId };
    }
    return;
  }
  pendingReminderDialog = null;
  const sequence = itemChangeSequence;
  const dialog = document.createElement("dialog");
  dialog.id = "note-reminder-dialog";
  dialog.className = "note-reminder-dialog";
  dialog.setAttribute("aria-labelledby", "note-reminder-dialog-title");
  const form = document.createElement("form");
  const title = document.createElement("h2");
  title.id = "note-reminder-dialog-title";
  title.textContent = uiText("outlook.wiedervorlage");
  const label = document.createElement("label");
  label.textContent = uiText("outlook.datum-und-uhrzeit");
  const input = document.createElement("input");
  input.type = "datetime-local";
  input.required = true;
  const date = currentReminderUTC ? new Date(currentReminderUTC) : new Date(Date.now() + 3600000);
  const pad = (value: number) => String(value).padStart(2, "0");
  input.value = date.getFullYear() + "-" + pad(date.getMonth() + 1) + "-" + pad(date.getDate()) +
    "T" + pad(date.getHours()) + ":" + pad(date.getMinutes());
  label.appendChild(input);
  const actions = document.createElement("div");
  actions.className = "note-reminder-actions";
  const button = (text: string, action?: () => void) => {
    const control = document.createElement("button");
    control.type = "button";
    control.textContent = text;
    if (action) control.onclick = action;
    actions.appendChild(control);
    return control;
  };
  const feedback = document.createElement("div");
  feedback.className = "note-reminder-feedback";
  feedback.setAttribute("role", "status");
  let saving = false;
  const close = () => { dialog.close(); dialog.remove(); };
  const apply = async (value: string) => {
    if (saving) return;
    if (sequence !== itemChangeSequence) { close(); return; }
    saving = true;
    input.disabled = true;
    actions.querySelectorAll("button").forEach(control => control.disabled = true);
    feedback.textContent = uiText("outlook.speichert");
    currentReminderUTC = value;
    try {
      const saved = await saveNoteWorkflow();
      if (saved || sequence !== itemChangeSequence) { close(); return; }
      feedback.textContent = uiText("outlook.nicht-gespeichert-bitte-erneut-versuchen-den-speicherhinweis");
    } catch {
      feedback.textContent = uiText("outlook.speichern-fehlgeschlagen-bitte-erneut-versuchen");
    } finally {
      saving = false;
      input.disabled = false;
      actions.querySelectorAll("button").forEach(control => control.disabled = false);
    }
  };
  button(uiText("outlook.abbrechen"), close);
  button(uiText("outlook.entfernen"), () => apply(""));
  const saveButton = button(uiText("outlook.speichern"));
  saveButton.type = "submit";
  saveButton.setAttribute("aria-keyshortcuts", "Enter");
  form.addEventListener("submit", event => {
    event.preventDefault();
    if (!saving && input.reportValidity()) void apply(new Date(input.value).toISOString());
  });
  input.addEventListener("keydown", event => {
    if (event.key === "Enter" && !event.isComposing && !event.defaultPrevented &&
        !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
      event.preventDefault();
      if (!saving) {
        input.blur(); // Commit native date/time segments before submitting.
        form.requestSubmit(saveButton);
      }
    }
  });
  dialog.addEventListener("cancel", event => {
    if (saving) event.preventDefault();
    else dialog.remove();
  });
  form.append(title, label, feedback, actions);
  dialog.appendChild(form);
  document.body.appendChild(dialog);
  dialog.showModal();
  fileLog("reminder dialog opened", { open: dialog.open }, true);
  input.focus();
}

async function supportsNoteImages(): Promise<boolean> {
  try {
    const response = await fetch(AgentUrl + "/version");
    if (!response.ok) return false;
    const info = await response.json();
    setStickySupported(info.capabilities?.stickyNotes === true);
    noteWorkflowSupported = info.capabilities?.noteWorkflow === true;
    fileLinksSupported = info.capabilities?.fileLinks === true;
    noteHistory.setSupported(info.capabilities?.noteVersions === true);
    iconAppearance.setSupported(info.capabilities?.iconAppearance === true);
    noteLock.setSupported(info.capabilities?.noteLock === true);
    noteAutoLock.setSupported(info.capabilities?.noteAutoLock === true);
    exchangeReceiveSettings.setSupported(info.capabilities?.exchangeReceiveSettings === true);
    if (!nativeEditorMode) { noteEditor.setSupported(info.capabilities?.nativeEditor === true);noteEditor.setStickySupported(info.capabilities?.stickyDirectCopy === true); }
    return info.capabilities?.noteImages === true;
  } catch {
    return false;
  }
}

type NoteImageTarget = { state: NoteImageState; sequence: number; source: string; range: Range };

function captureNoteImageTarget(editor: HTMLElement): NoteImageTarget | null {
  if (noteLock.readOnly || !noteImageState || autosaveSuppressed) return null;
  if (!noteMarkdownEditing) showNoteMarkdownEditor();
  const selection = window.getSelection();
  const chosen = selection?.rangeCount ? selection.getRangeAt(0) : null;
  const range = chosen && editor.contains(chosen.commonAncestorContainer) ? chosen.cloneRange() : document.createRange();
  if (!editor.contains(range.commonAncestorContainer)) { range.selectNodeContents(editor); range.collapse(false); }
  return { state: noteImageState, sequence: itemChangeSequence, source: getEditorText("note-content"), range };
}

function noteClipboardImage(clipboard: DataTransfer | null): File | null {
  if (!clipboard) return null;
  const supported = (type: string) => type === "image/png" || type === "image/jpeg";
  return Array.from(clipboard.files).find(file => supported(file.type)) ??
    Array.from(clipboard.items ?? []).find(item => item.kind === "file" && supported(item.type))?.getAsFile() ?? null;
}

async function insertNoteImageFile(image: File, editor: HTMLElement, target: NoteImageTarget, active = () => true): Promise<boolean> {
  if (image.type !== "image/png" && image.type !== "image/jpeg") throw new Error(uiText("outlook.bitte-ein-png-oder-jpeg-bild-auswahlen"));
  if (!image.size || image.size > NOTE_IMAGE_LIMIT) throw new Error(uiText("outlook.das-bild-muss-zwischen-1-byte-und"));
  const data = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error(uiText("outlook.das-bild-konnte-nicht-gelesen-werden")));
    reader.onload = () => resolve(String(reader.result));
    reader.readAsDataURL(image);
  });
  if (!active()) return false;
  if (target.sequence !== itemChangeSequence || target.state !== noteImageState || autosaveSuppressed) {
    throw new Error(uiText("outlook.die-e-mail-wurde-gewechselt-bitte-das"));
  }
  if (getEditorText("note-content") !== target.source || !editor.contains(target.range.commonAncestorContainer)) {
    throw new Error(uiText("outlook.die-notiz-wurde-geandert-bitte-das-bild"));
  }
  const imageId = crypto.randomUUID();
  target.state.uploads.set(imageId, { imageId, mediaType: image.type, dataBase64: data.split(",", 2)[1] });
  const reference = document.createTextNode("![Bild](mailnotes-image:" + imageId + ")");
  target.range.deleteContents(); target.range.insertNode(reference);
  target.range.setStartAfter(reference); target.range.collapse(true);
  const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(target.range);
  editor.dispatchEvent(new Event("input", { bubbles: true }));
  return true;
}

let nativeImageDialogInsert: ((file: File) => Promise<void>) | null = null;
function dropNoteImage(event: DragEvent, editor: HTMLElement): void {
  const image = noteClipboardImage(event.dataTransfer);
  if (!image || noteLock.readOnly || !noteImageState || autosaveSuppressed) return;
  event.preventDefault();event.stopPropagation();
  const target = captureNoteImageTarget(editor);if (!target) return;
  void insertNoteImageFile(image, editor, target).catch(error => setAutosaveStatus(error.message || String(error)));
}
function setupNoteImageDrop(target: HTMLElement, editor: HTMLElement): void {
  target.addEventListener("dragover", event => {
    if (!noteLock.readOnly && noteImageState && Array.from(event.dataTransfer?.items || []).some(item => item.kind === "file" && ["image/png", "image/jpeg"].includes(item.type))) event.preventDefault();
  });
  target.addEventListener("drop", event => dropNoteImage(event, editor));
}
function pasteNoteImage(event: ClipboardEvent, editor: HTMLElement): void {
  if (noteLock.readOnly || !noteImageState || autosaveSuppressed || !event.clipboardData) return;
  const image = noteClipboardImage(event.clipboardData);
  if (!image) {
    if (!event.clipboardData.getData("text/plain")) setAutosaveStatus(uiText("outlook.outlook-hat-kein-png-oder-jpeg-aus"));
    return;
  }
  event.preventDefault();
  const target = captureNoteImageTarget(editor);
  if (!target) return;
  void insertNoteImageFile(image, editor, target).catch(error => {
    if (target.sequence === itemChangeSequence) setAutosaveStatus(error instanceof Error ? error.message : uiText("outlook.das-bild-konnte-nicht-eingefugt-werden"));
  });
}

function openNoteImageDialog(editor: HTMLElement): void {
  if (document.getElementById("note-image-dialog")) return;
  const target = captureNoteImageTarget(editor);
  if (!target) { setAutosaveStatus(uiText("outlook.bilder-konnen-erst-nach-dem-laden-der")); return; }
  noteMarkdownImageDialogOpen = true;
  let active = true, busy = false, inserted = false;
  const dialog = document.createElement("dialog");
  dialog.id = "note-image-dialog"; dialog.className = "note-image-dialog";
  dialog.setAttribute("aria-labelledby", "note-image-dialog-title");
  const title = document.createElement("h3");title.id = "note-image-dialog-title";title.textContent = uiText("outlook.bild-einfugen");
  const hint = document.createElement("p");hint.textContent = uiText("outlook.bilddatei-auswahlen-oder-ein-kopiertes-bild-hier");
  const choose = document.createElement("button");choose.type = "button";choose.className = "confirm-button";choose.textContent = uiText("outlook.bilddatei-auswahlen");
  const file = document.createElement("input");file.type = "file";file.accept = "image/png,image/jpeg";file.hidden = true;
  const paste = document.createElement("div");paste.className = "note-image-paste";paste.contentEditable = "true";paste.tabIndex = 0;
  paste.setAttribute("role", "textbox");paste.setAttribute("aria-label", uiText("outlook.bild-aus-der-zwischenablage-einfugen"));
  paste.textContent = /Mac|iPhone|iPad/.test(navigator.platform) ? uiText("outlook.kopiertes-bild-mit-v-einfugen") : uiText("outlook.kopiertes-bild-mit-strg-v-einfugen");
  paste.addEventListener("beforeinput", event => event.preventDefault());
  const formats = document.createElement("p");formats.className = "note-image-formats";formats.textContent = uiText("outlook.image-formats");
  const feedback = document.createElement("div");feedback.className = "note-image-feedback";feedback.setAttribute("role", "status");
  const actions = document.createElement("div");actions.className = "note-image-actions";
  const cancel = document.createElement("button");cancel.type = "button";cancel.className = "confirm-button";cancel.textContent = uiText("outlook.abbrechen");
  const close = () => {
    active = false;noteMarkdownImageDialogOpen = false;nativeImageDialogInsert = null;dialog.close();dialog.remove();
    if (target.sequence === itemChangeSequence && target.state === noteImageState) {
      editor.focus();
      if ((inserted || getEditorText("note-content") === target.source) && editor.contains(target.range.commonAncestorContainer)) {
        const selected = window.getSelection();selected?.removeAllRanges();selected?.addRange(target.range);
      }
    }
  };
  const insert = async (image: File) => {
    if (busy) return;
    busy = true;choose.disabled = true;feedback.textContent = uiText("outlook.bild-wird-eingefugt");
    try { if (await insertNoteImageFile(image, editor, target, () => active)) { inserted = true;close(); } }
    catch (error) { if (active) feedback.textContent = error instanceof Error ? error.message : uiText("outlook.das-bild-konnte-nicht-eingefugt-werden"); }
    finally { busy = false;choose.disabled = false; }
  };
  nativeImageDialogInsert = insert;
  choose.addEventListener("click", () => {
    if (nativeStickyId && nativeEditorInitialState?.supportsNativeImages === true) {
      void nativeEditorRequest("/editor/image-picker", {}).catch(error => { if (active) feedback.textContent = error.message || String(error); });
    } else file.click();
  });
  file.addEventListener("change", () => { const image = file.files?.[0];file.value = "";if (image) void insert(image); });
  paste.addEventListener("paste", event => {
    event.preventDefault();
    const image = noteClipboardImage(event.clipboardData);
    if (image) void insert(image);
    else feedback.textContent = uiText("outlook.kein-png-oder-jpeg-bild-erhalten-bitte");
  });
  cancel.addEventListener("click", close);
  dialog.addEventListener("cancel", event => { event.preventDefault();close(); });
  actions.appendChild(cancel);dialog.append(title, hint, choose, file, paste, formats, feedback, actions);
  document.body.appendChild(dialog);dialog.showModal();paste.focus();
}

async function loadNote(
  expectedSequence: number = itemChangeSequence
) {
  if (expectedSequence !== itemChangeSequence) return;
  const requestedIdentity = getCurrentMailSnapshot();
  noteLoadSequence = expectedSequence;
  autosaveSuppressed = true;
  updateNoteWorkflowUI();

  const item =
    Office.context.mailbox.item;

  if (!item) {
    clearCurrentMailDisplay();
    return;
  }

  const messageId =
    (item as any).internetMessageId;

  if (!messageId) {
    setEditorText(
      "note-content",
      uiText("outlook.keine-message-id-vorhanden")
    );

    setEditorText(
      "note-links",
      ""
    );

    setNoteMeta("", "");

    await renderLinks(expectedSequence);
    clearBacklinks();

    return;
  }

  try {
    const [note, imageCapability] = await Promise.all([
      getNote(messageId),
      supportsNoteImages()
    ]);

    if (expectedSequence !== itemChangeSequence) {
      log(
        "Veraltete Notizantwort verworfen:",
        messageId
      );

      return;
    }

    const currentItem =
      Office.context.mailbox.item;

        const currentMessageId =
      currentItem
        ? (currentItem as any).internetMessageId
        : "";

    if (currentMessageId !== messageId) {
      log(
        "Mail wurde während des Ladens gewechselt:",
        messageId
      );

      return;
    }

    // Die MailNotesID wird auch für bekannte Mails ohne eigene Notiz
    // vom Agent geliefert. Erst danach darf SHL die technischen IDs
    // aktualisieren.
    currentMailNotesId =
      note.mailNotesId || "";
    currentMailKnown = Boolean(currentMailNotesId);
    currentGmlActive = Boolean(note.gmlActive);
    setShlStatus(repairQueueCount > 0 ? "pending" : "active");

    const identity = getCurrentMailSnapshot();

    // Technische IDs nur fuer bereits in MailNotes bekannte Mails
    // aktualisieren. Die reine Auswahl einer unbekannten Outlook-Mail darf
    // keinen Mail-Datensatz erzeugen.
    if (identity && currentMailKnown) {
      try {
        await refreshKnownMailIdentity(identity, true);
      } catch (refreshError) {
        log("SHL refresh fehlgeschlagen:", refreshError);
        fileLog("mail/refresh error", {
          message: refreshError instanceof Error
            ? refreshError.message
            : String(refreshError)
        });
        setShlStatus("error");
      }
    }

    if (expectedSequence !== itemChangeSequence) return;

    const draft = note.isLocked === true ? undefined : unsavedImageDrafts.get(messageId);
    noteImageState = draft?.imageState ?? (imageCapability && Number.isInteger(note.revision)
      ? { revision: note.revision, uploads: new Map(), conflict: false }
      : null);
    currentReminderUTC = draft?.reminderUtc ?? note.reminderUtc ?? "";
    currentCompletedUTC = draft?.completedUtc ?? note.completedUtc ?? "";
    updateNoteWorkflowUI();
    void refreshDueCount();
    currentNoteExists = Boolean(note.found);
    noteLock.setLocked(note.isLocked === true);
    currentNoteIsFavorite = Boolean(note.isFavorite);
    updateFavoriteButton();

    if (note.found) {
      setEditorText(
        "note-content",
        note.content
      );

      setEditorText(
        "note-links",
        note.links
      );

      setNoteMeta(
        note.createdAt,
        note.modifiedAt
      );
    } else {
      setEditorText(
        "note-content",
        ""
      );

      setEditorText(
        "note-links",
        ""
      );

      setNoteMeta("", "");
    }

    loadedNoteIdentity = requestedIdentity;
    noteAutoLock.open();
    await noteHistory.open(currentMailNotesId).catch(error => fileLog("version begin error", { message: String(error) }));
    if (expectedSequence !== itemChangeSequence) return;
    autosaveCompletedRevision = autosaveRevision;
    autosaveSuppressed = false;
    noteLock.paint();
    if (!nativeEditorMode) noteEditor.observe(currentMailNotesId, note.isExternallyEdited === true);
    updateNoteWorkflowUI();
    setAutosaveStatus("");

    if (draft && !noteLock.locked) {
      setEditorText("note-content", draft.content);
      setEditorText("note-links", draft.links);
      autosaveRevision++;
      setAutosaveStatus(noteImageState?.conflict ? NOTE_CONFLICT_STATUS : uiText("outlook.entwurf-nicht-gespeichert"));
    }

    noteLoadSequence = null;
    openPendingReminderDialog(expectedSequence);
    await renderLinks(expectedSequence);

    if (expectedSequence !== itemChangeSequence) {
      return;
    }

    await renderBacklinks(
      currentMailNotesId || messageId,
      expectedSequence
    );

    await refreshCurrentNoteTags();
    await refreshCurrentNotePersons();
    void synchronizeMailNotesCategoryForCurrentItem();

  } catch (error) {
    if (expectedSequence !== itemChangeSequence) {
      return;
    }

    noteLoadSequence = null;
    pendingReminderDialog = null;
    updateNoteWorkflowUI();
    const errorMessage =
      error instanceof Error
        ? error.message
        : String(error);

    setEditorText(
      "note-content",
      uiText("extra.agent-error") + errorMessage
    );

    setEditorText(
      "note-links",
      ""
    );

    setNoteMeta("", "");
    setAutosaveStatus(uiText("outlook.laden-fehlgeschlagen"));

    await renderLinks(expectedSequence);
    clearBacklinks();

    fileLog("loadNote error", {
      messageId,
      error: errorMessage
    });

    console.error("loadNote fehlgeschlagen:", error);
  }
}

type NoteSaveSnapshot = CurrentMailIdentity & {
  lockAfterSave?: boolean;
  editorSession?: string;
  historySessionId: string;
  mailNotesId: string;
  content: string;
  links: string;
  sequence: number;
  revision: number;
  imageState: NoteImageState | null;
  reminderUtc: string;
  completedUtc: string;
};

function cancelPendingAutosave(): void {
  if (autosaveTimer !== undefined) {
    window.clearTimeout(autosaveTimer);
    autosaveTimer = undefined;
  }

  autosaveRevision++;
  autosaveCompletedRevision = autosaveRevision;
  autosavePendingSnapshot = null;
  setAutosaveStatus("");
}

function scheduleAutosave(): void {
  if (noteLock.readOnly) return;
  if (autosaveSuppressed) {
    return;
  }

  noteHistory.changed();
  noteAutoLock.changed();
  const mnPerfStarted = performance.now();
  autosaveRevision++;
  // Snapshot erst beim tatsächlichen Speichern erzeugen. Insbesondere
  // getEditorText() -> innerText darf bei contenteditable nicht bei jedem
  // Tastendruck synchron einen Layout-/DOM-Lauf erzwingen.
  setAutosaveStatus(noteImageState?.conflict ? NOTE_CONFLICT_STATUS : uiText("outlook.nicht-gespeichert"));

  if (autosaveTimer !== undefined) {
    window.clearTimeout(autosaveTimer);
  }

  autosaveTimer = window.setTimeout(() => {
    autosaveTimer = undefined;
    const started = performance.now();
    void requestAutosave(false).finally(() => mnPerfLog("autosave total async", performance.now() - started));
  }, AUTOSAVE_DELAY_MS);
  mnPerfLog("scheduleAutosave synchronous", performance.now() - mnPerfStarted);
}

async function requestAutosave(immediate: boolean): Promise<boolean> {
  if (noteLock.locked || noteLock.externalEditing) return autosaveRevision <= autosaveCompletedRevision;
  if (autosaveSuppressed) {
    return false;
  }

  if (autosaveRevision > autosaveCompletedRevision &&
      autosavePendingSnapshot?.revision !== autosaveRevision) {
    autosavePendingSnapshot = mnPerfMeasure("createNoteSaveSnapshot", () => createNoteSaveSnapshot(autosaveRevision));
  }

  if (autosaveRevision <= autosaveCompletedRevision) {
    return true;
  }

  if (immediate && autosaveTimer !== undefined) {
    window.clearTimeout(autosaveTimer);
    autosaveTimer = undefined;
  }

  if (autosaveActivePromise) {
    const previousResult = await autosaveActivePromise;

    if (!previousResult) {
      return false;
    }

    if (autosaveRevision <= autosaveCompletedRevision) {
      return true;
    }
  }

  autosaveActivePromise = drainAutosave();

  try {
    return await autosaveActivePromise;
  } finally {
    autosaveActivePromise = null;
  }
}

async function drainAutosave(): Promise<boolean> {
  autosaveInProgress = true;

  try {
    while (autosaveCompletedRevision < autosaveRevision) {
      const revision = autosaveRevision;
      const snapshot = autosavePendingSnapshot;

      if (!snapshot) {
        autosaveCompletedRevision = revision;
        return true;
      }

      if (snapshot.imageState?.conflict) {
        setAutosaveStatus(NOTE_CONFLICT_STATUS);
        return false;
      }

      mnPerfMeasure("autosave status", () => setAutosaveStatus(uiText("outlook.speichert")));

      try {
        const saveStarted = performance.now();
        const result = await saveNoteSnapshot(snapshot);
        mnPerfLog("saveNoteSnapshot async", performance.now() - saveStarted);
        autosaveCompletedRevision = revision;
        unsavedImageDrafts.delete(snapshot.messageId);

        if (autosavePendingSnapshot?.revision === revision) {
          if (autosaveRevision === revision) snapshot.imageState?.uploads.clear();
          autosavePendingSnapshot = null;
        }

        if (snapshot.sequence === itemChangeSequence) {
          if (result.mailNotesId) {
            currentMailNotesId = result.mailNotesId.toString();
            currentMailKnown = true;
            void noteHistory.bind(currentMailNotesId).catch(() => {});
          }

          if (typeof result.gmlActive === "boolean") {
            currentGmlActive = result.gmlActive;
            setShlStatus(repairQueueCount > 0 ? "pending" : "active");
          }

          updateNoteMetaAfterSave(result);
          currentNoteExists = true;
          if (typeof result.isLocked === "boolean") noteLock.setLocked(result.isLocked);
          else noteLock.paint();
          invalidateNoteAutocompleteCache();
          updateFavoriteButton();
          void refreshCurrentNoteTags();
          void refreshCurrentNotePersons();
          void refreshStatisticsCounts();
          void refreshDueCount();
          if (dueFilterActive) void refreshSearchForCurrentState();
          void synchronizeMailNotesCategoryForCurrentItem();
          if (autosaveCompletedRevision < autosaveRevision) setAutosaveStatus(uiText("outlook.speichert"));
          else setAutosaveStatus(uiText("outlook.gespeichert"), 3000);
        }
      } catch (error) {
        if (snapshot.sequence === itemChangeSequence) {
          setAutosaveStatus(error instanceof Error ? error.message : uiText("outlook.speichern-fehlgeschlagen"));
        }

        console.error(error);
        return false;
      }
    }

    return true;
  } finally {
    autosaveInProgress = false;
  }
}

function createNoteSaveSnapshot(revision: number): NoteSaveSnapshot | null {
  const identity = loadedNoteIdentity;

  if (!identity) {
    return null;
  }

  return {
    ...identity,
    historySessionId: noteHistory.sessionId,
    mailNotesId: currentMailNotesId,
    content: getEditorText("note-content"),
    links: getEditorText("note-links"),
    sequence: itemChangeSequence,
    revision,
    imageState: noteImageState,
    reminderUtc: currentReminderUTC,
    completedUtc: currentCompletedUTC,
    ...(autoLockSaveRequested ? { lockAfterSave: true } : {}),
    ...(nativeEditorToken ? { editorSession: nativeEditorToken } : {})
  };
}


function updateNoteMetaAfterSave(result: any): void {
  const createdElement = document.getElementById("note-created");
  const currentCreated = createdElement?.textContent || "";
  const now = new Date().toISOString();

  if (result.createdAt) {
    setText("note-created", formatDate(result.createdAt));
  } else if (!currentCreated || currentCreated === "–") {
    setText("note-created", formatDate(now));
  }

  setText("note-modified", formatDate(result.modifiedAt || now));
  noteHistory.setSavedAt(result.modifiedAt || now);
}

function setAutosaveStatus(text: string, clearAfterMs = 0): void {
  if (autosaveStatusClearTimer !== undefined) {
    window.clearTimeout(autosaveStatusClearTimer);
    autosaveStatusClearTimer = undefined;
  }
  setText("autosave-status", text);
  if (text && clearAfterMs > 0) {
    autosaveStatusClearTimer = window.setTimeout(() => {
      autosaveStatusClearTimer = undefined;
      setText("autosave-status", "");
    }, clearAfterMs);
  }
}

const NOTE_CONFLICT_STATUS = uiText("outlook.speicherkonflikt-der-lokale-entwurf-bleibt-erhalten");

async function saveNoteWithImages(snapshot: NoteSaveSnapshot, state: NoteImageState): Promise<any> {
  const { imageState, sequence, revision, ...note } = snapshot;
  const references = new Set<string>();
  const pattern = new RegExp(NOTE_IMAGE_REFERENCE.source, "g");
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(note.content))) references.add(match[2].toLowerCase());
  const imageUploads = Array.from(state.uploads.values()).filter(({ imageId }) => references.has(imageId));
  const body = JSON.stringify({ ...note, expectedRevision: state.revision, imageUploads });
  if (new Blob([body]).size > NOTE_JSON_LIMIT) {
    throw new Error(uiText("outlook.die-notiz-mit-bildern-uberschreitet-das-speicherlimit"));
  }

  const response = await fetch(AgentUrl + "/note", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body,
    keepalive: new Blob([body]).size < 60000
  });

  if (response.status === 423) throw new Error(uiText("outlook.die-notiz-wurde-gesperrt-der-lokale-entwurf"));
  if (response.status === 409) {
    state.conflict = true;
    throw new Error(NOTE_CONFLICT_STATUS);
  }
  if (!response.ok) throw new Error(uiText("outlook.speichern-fehlgeschlagen-http", { status: response.status }));

  const result = await response.json();
  if (!result.saved || !Number.isInteger(result.revision)) {
    throw new Error(uiText("outlook.der-agent-hat-das-speichern-nicht-bestatigt"));
  }
  state.revision = result.revision;
  for (const { imageId } of imageUploads) state.uploads.delete(imageId);
  return result;
}

async function saveNoteSnapshot(snapshot: NoteSaveSnapshot): Promise<any> {
  if (snapshot.imageState) return saveNoteWithImages(snapshot, snapshot.imageState);

  const body = new URLSearchParams();

  if (snapshot.mailNotesId) {
    body.append("mailNotesId", snapshot.mailNotesId);
  }

  body.append("messageId", snapshot.messageId);
  body.append("historySessionId", snapshot.historySessionId);
  if (snapshot.editorSession) body.append("editorSession", snapshot.editorSession);
  body.append("conversationId", snapshot.conversationId);
  body.append("itemId", snapshot.itemId);
  body.append("subject", snapshot.subject);
  body.append("senderName", snapshot.senderName);
  body.append("senderAddress", snapshot.senderAddress);
  body.append("mailboxAddress", snapshot.mailboxAddress);
  body.append("mailDate", snapshot.mailDate);
  body.append("content", snapshot.content);
  // JSON-escape Unicode as ASCII before Indy parses form parameters.
  // JSON.stringify also preserves newlines, quotes and backslashes.
  const contentJsonAscii = JSON.stringify(snapshot.content).replace(
    /[^\x00-\x7F]/g,
    (character) => "\\u" + character.charCodeAt(0).toString(16).padStart(4, "0")
  );
  body.append("contentJsonAscii", contentJsonAscii);
  body.append("links", snapshot.links);

  // Keine Notizinhalte oder Mail-IDs in die Entwicklerkonsole schreiben.

  const response = await fetch(AgentUrl + "/note", {
    method: "POST",
    body,
    keepalive: new Blob([body.toString()]).size < 60000
  });

  const responseText = await response.text();

  log("SAVE status:", response.status);

  if (!response.ok) {
    throw new Error("Agent returned HTTP " + response.status);
  }

  return JSON.parse(responseText);
}

async function getNote(
  messageId: string
): Promise<any> {
  const url =
    AgentUrl +
    "/note?messageId=" +
    encodeURIComponent(messageId);

  let response: Response;

  try {
    response = await fetch(url, {
      targetAddressSpace: "loopback"
    } as RequestInit);
  } catch (error) {
    const message =
      error instanceof Error
        ? error.message
        : String(error);

    throw new Error(
      "GET /note: Netzwerkfehler – " + message
    );
  }

  const responseText =
    await response.text();

  log(
    "GET status:",
    response.status
  );

  if (!response.ok) {
    throw new Error(
      "GET /note: HTTP " +
      response.status +
      (responseText
        ? " – " + responseText
        : "")
    );
  }

  try {
    return JSON.parse(responseText);
  } catch {
    throw new Error(
      uiText("extra.invalid-json") +
      responseText
    );
  }
}


async function insertBufferedDesktopLink(): Promise<void> {
  const value = await getBufferedMailLink();
  if (!value) throw new Error(uiText('stickyLinks.no-buffer'));
  const links = getLinks();
  if (links.includes(value)) throw new Error(uiText('outlook.dieser-link-ist-bereits-vorhanden'));
  links.push(value);setLinks(links);await renderLinks();
  autosaveRevision++;autosavePendingSnapshot = createNoteSaveSnapshot(autosaveRevision);
  if (!await requestAutosave(true)) throw new Error(uiText('outlook.link-hinzugefugt-speichern-fehlgeschlagen'));
  setNativeEditorFeedback(uiText('outlook.link-hinzugefugt'), true);
}

async function addLinkFromInput() {
  if (noteLock.readOnly) return;
  const input =
    document.getElementById(
      "link-input"
    ) as HTMLInputElement;

  if (!input) {
    return;
  }

  let value =
    input.value.trim();

  if (!value) {
    const bufferedLink =
      await getBufferedMailLink();

    if (!bufferedLink) {
      return;
    }

    value = bufferedLink;
  }

  if (isStickyLink(value) && !nativeStickyId) { setText('mail-link-status', uiText('stickyLinks.desktop-only'));return; }

  const links =
    getLinks();

  if (links.includes(value)) {
    setText(
      "mail-link-status",
      uiText("outlook.dieser-link-ist-bereits-vorhanden")
    );

    return;
  }

  links.push(value);

  setLinks(links);

  input.value = "";

  await renderLinks();

  try {
    autosaveRevision++;
    autosavePendingSnapshot = createNoteSaveSnapshot(autosaveRevision);
    const saved = await requestAutosave(true);

    setText(
      "mail-link-status",
      saved ? uiText("outlook.link-hinzugefugt") : uiText("outlook.link-hinzugefugt-speichern-fehlgeschlagen")
    );

    window.setTimeout(() => {
      setText(
        "mail-link-status",
        ""
      );
    }, 2000);

  } catch (error) {
    setText(
      "mail-link-status",
      uiText("outlook.link-hinzugefugt-speichern-fehlgeschlagen")
    );

    console.error(error);
  }
}

async function rememberCurrentMailLink() {
  const item =
    Office.context.mailbox.item;

  if (!item) {
    setText(
      "mail-link-status",
      uiText("outlook.keine-mail-ausgewahlt")
    );

    return;
  }

  const messageId =
    (item as any).internetMessageId;

  if (!messageId) {
    setText(
      "mail-link-status",
      uiText("outlook.keine-message-id-vorhanden")
    );

    return;
  }

  const itemId =
    (item as any).itemId || "";

  const conversationId =
    (item as any).conversationId || "";

  const subject =
    normalizeOfficeText(item.subject);

  const senderName =
    normalizeOfficeText((item as any).from?.displayName);

  const senderAddress =
    (item as any).from?.emailAddress || "";

  const mailDate =
    (item as any).dateTimeCreated || "";

  try {
    setText(
      "mail-link-status",
      uiText("outlook.mail-link-wird-gemerkt")
    );

    // Der LinkBuffer registriert eine bisher unbekannte Mail selbst
    // in der Mail-Tabelle und erzeugt dabei ihre MailNotesID. Eine
    // sichtbare oder leere Notiz ist dafür ausdrücklich nicht nötig.
    await setLinkBuffer({
      mailNotesId: currentMailNotesId || undefined,
      messageId,
      itemId,
      conversationId,
      subject,
      senderName,
      senderAddress,
      mailDate
    });

    setText(
      "mail-link-status",
      uiText("outlook.mail-link-gemerkt")
    );

    window.setTimeout(() => {
      setText(
        "mail-link-status",
        ""
      );
    }, 2500);

  } catch (error) {
    setText(
      "mail-link-status",
      uiText("outlook.mail-link-konnte-nicht-gemerkt-werden")
    );

    console.error(error);
  }
}

type StoredFileLink = { id: string; name: string; path: string; local: boolean };
let fileLinksSupported = false;
let fileLinksRenderSequence = 0;
let fileLinkWindowActive = false;
let fileLinkWindowMailID = "";

async function fileLinkRequest(path: string, parameters: Record<string, string>, method = "GET"): Promise<any> {
  const query = new URLSearchParams(parameters);
  const controller = new AbortController();
  const timeout = window.setTimeout(() => controller.abort(), 8000);
  try {
    const response = await fetch(AgentUrl + path + "?" + query, {
      method, headers: { "X-MailNotes-FileLinks": "1" }, signal: controller.signal
    });
    const data = await response.json();
    if (!response.ok || !data.ok) throw new Error(data.message || uiText("outlook.dateiverknupfung-fehlgeschlagen"));
    return data;
  } finally { window.clearTimeout(timeout); }
}

function showFileLinkFeedback(message: string): void {
  const status = document.getElementById("file-links-feedback");
  if (status) { status.textContent = message; status.hidden = !message; }
}

async function openFileLinkWindow(): Promise<void> {
  if (noteLock.readOnly) return;
  if (fileLinkWindowActive) {
    if (fileLinkWindowMailID && currentMailNotesId === fileLinkWindowMailID) {
      try { await fileLinkRequest("/filelinks/window", { mailNotesId: fileLinkWindowMailID }, "POST"); }
      catch (error) { showFileLinkFeedback(error instanceof Error ? error.message : uiText("outlook.dateifenster-nicht-erreichbar")); }
    } else showFileLinkFeedback(uiText("outlook.das-dateifenster-gehort-noch-zur-zuvor-ausgewahlten"));
    return;
  }
  if (autosaveSuppressed || !getCurrentMailSnapshot()) return;
  if (!fileLinksSupported) {
    showFileLinkFeedback(uiText("outlook.bitte-den-aktualisierten-agenten-starten-um-dateien")); return;
  }
  const sequence = itemChangeSequence;
  fileLinkWindowActive = true;
  try {
    // Also create an otherwise empty note, so a cancelled/switching UI can never
    // redirect the selection to another mail. The server binds to this note ID.
    if (!currentNoteExists) autosaveRevision++;
    if (!await requestAutosave(true) || sequence !== itemChangeSequence) return;
    const mailID = currentMailNotesId;
    if (!mailID) throw new Error(uiText("outlook.die-notiz-konnte-nicht-zugeordnet-werden"));
    fileLinkWindowMailID = mailID;
    const { token } = await fileLinkRequest("/filelinks/window", { mailNotesId: mailID }, "POST");
    showFileLinkFeedback(uiText("outlook.dateifenster-geoffnet-weitere-dateien-dort-hinzufugen"));
    let savedRevision = 0;
    const deadline = Date.now() + 24 * 60 * 60 * 1000;
    while (Date.now() < deadline) {
      await new Promise(resolve => window.setTimeout(resolve, 750));
      const { state, revision, message } = await fileLinkRequest("/filelinks/session", { token });
      if (Number.isInteger(revision) && revision > savedRevision) {
        savedRevision = revision;
        if (currentMailNotesId === mailID) void renderFileLinks(itemChangeSequence);
      }
      if (state === "error") throw new Error(message || uiText("outlook.dateien-konnten-nicht-verknupft-werden"));
      if (state === "done") {
        if (currentMailNotesId === mailID) {
          showFileLinkFeedback("");
          await renderFileLinks(itemChangeSequence);
        }
        return;
      }
      if (state === "cancelled" || state === "unknown") {
        if (currentMailNotesId === mailID) showFileLinkFeedback("");
        return;
      }
    }
    if (currentMailNotesId === mailID) showFileLinkFeedback(uiText("outlook.dateiauswahl-abgelaufen-bitte-erneut-offnen"));
  } catch (error) {
    if (sequence === itemChangeSequence) showFileLinkFeedback(error instanceof Error ? error.message : uiText("outlook.dateiverknupfung-fehlgeschlagen"));
  } finally { fileLinkWindowActive = false; fileLinkWindowMailID = ""; }
}

function showLinkAddMenu(): void {
  const menu = document.getElementById("link-add-menu");
  if (!menu) return;
  menu.hidden = !menu.hidden;
  document.getElementById("btn-add-link")?.setAttribute("aria-expanded", String(!menu.hidden));
  if (!menu.hidden) menu.querySelector<HTMLButtonElement>("button")?.focus();
}

async function renderFileLinks(expectedSequence: number): Promise<void> {
  const renderSequence = ++fileLinksRenderSequence;
  const list = document.getElementById("file-links-list");
  const warning = document.getElementById("file-links-warning");
  if (!list || !warning) return;
  list.replaceChildren(); warning.hidden = true;
  if (!fileLinksSupported || !currentMailNotesId) return;
  const mailID = currentMailNotesId;
  const current = () => expectedSequence === itemChangeSequence && renderSequence === fileLinksRenderSequence && mailID === currentMailNotesId;
  try {
    const data = await fileLinkRequest("/filelinks", { mailNotesId: mailID });
    if (!current()) return;
    const files: StoredFileLink[] = data.files;
    let unavailable = 0, unchecked = 0;
    const updateWarning = () => {
      if (!current()) return;
      warning.textContent = [unavailable ? uiText("outlook.unavailable-files", { count: unavailable }) : "", unchecked ? uiText("outlook.dateiprufung-nicht-abgeschlossen") : ""].filter(Boolean).join(" · ");
      warning.hidden = !warning.textContent;
    };
    const checks: (() => Promise<void>)[] = [];
    for (const file of files) {
      const row = document.createElement("div"); row.className = "link-row file-link-row";
      const open = document.createElement("a"); open.href = "#"; open.className = "link-open"; open.title = file.path;
      const title = document.createElement("span"); title.className = "link-title";
      title.innerHTML = '<svg class="file-link-icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M10 13a5 5 0 0 0 7.1 0l2-2a5 5 0 0 0-7.1-7.1l-1.2 1.2"/><path d="M14 11a5 5 0 0 0-7.1 0l-2 2a5 5 0 0 0 7.1 7.1l1.2-1.2"/></svg>';
      title.appendChild(document.createTextNode(file.name));
      const subtitle = document.createElement("span"); subtitle.className = "link-subtitle";
      subtitle.textContent = file.local ? uiText("outlook.wird-gepruft") : uiText("outlook.auf-diesem-gerat-nicht-verfugbar");
      open.append(title, subtitle);
      open.onclick = event => {
        event.preventDefault();
        void fileLinkRequest("/filelinks/open", { mailNotesId: mailID, linkId: file.id }, "POST")
          .catch(error => { if (current()) showFileLinkFeedback(error.message); });
      };
      const actions = document.createElement("div"); actions.className = "link-actions";
      const copy = createCopyButton(file.path, uiText("outlook.dateipfad-kopieren"));
      const remove = document.createElement("button"); remove.className = "link-action"; remove.type = "button";
      remove.disabled = noteLock.readOnly;
      remove.title = uiText("outlook.verknupfung-entfernen"); remove.setAttribute("aria-label", uiText("outlook.verknupfung-entfernen"));
      remove.innerHTML = '<span class="icon-delete">×</span>';
      remove.onclick = async () => {
        remove.disabled = true;
        try {
          await fileLinkRequest("/filelinks", { mailNotesId: mailID, linkId: file.id }, "DELETE");
          if (current()) await renderFileLinks(expectedSequence);
        } catch (error) {
          if (current()) showFileLinkFeedback(error instanceof Error ? error.message : uiText("outlook.entfernen-fehlgeschlagen"));
        } finally { remove.disabled = false; }
      };
      actions.append(copy, remove); row.append(open, actions); list.append(row);
      if (!file.local) { unavailable++; row.classList.add("file-link-unavailable"); }
      else checks.push(async () => {
        if (!current()) return;
        try {
          const result = await fileLinkRequest("/filelinks/check", { mailNotesId: mailID, linkId: file.id });
          if (!current()) return;
          subtitle.textContent = result.available ? "" : uiText("outlook.datei-nicht-erreichbar");
          if (!result.available) { unavailable++; row.classList.add("file-link-unavailable"); }
        } catch {
          if (!current()) return;
          unchecked++; subtitle.textContent = uiText("outlook.prufung-nicht-moglich");
        }
        updateWarning();
      });
    }
    updateWarning();
    // Bound concurrent filesystem probes; each has its own timeout, outside DB lock.
    let next = 0;
    await Promise.all(Array.from({ length: Math.min(4, checks.length) }, async () => {
      while (next < checks.length && current()) await checks[next++]();
    }));
  } catch (error) {
    if (current()) {
      warning.textContent = uiText("outlook.dateiverknupfungen-konnten-nicht-geladen-werden"); warning.hidden = false;
    }
  }
}

async function renderLinks(
  expectedSequence: number = itemChangeSequence
) {
  const list =
    document.getElementById(
      "links-list"
    );

  if (!list) {
    return;
  }

  const links =
    getLinks();

  const fragment =
    document.createDocumentFragment();

  for (
    let index = 0;
    index < links.length;
    index++
  ) {
    if (expectedSequence !== itemChangeSequence) {
      return;
    }

    const url =
      links[index];

    const row =
      document.createElement("div");

    row.className =
      "link-row";

    const open =
      document.createElement("a");

    open.className =
      "link-open";

    open.href =
      url;

    open.title =
      url;

    const title =
      document.createElement("span");

    title.className =
      "link-title";

    title.textContent =
      getLinkCaption(url);
    if (isStickyLink(url)) paintStickyLinkLabel(title, uiText('stickyLinks.linked-note'));

    const subtitle =
      document.createElement("span");

    subtitle.className =
      "link-subtitle";

    open.appendChild(title);
    open.appendChild(subtitle);

    open.onclick = (event) => {
      event.preventDefault();
      openLink(url);
    };

    const actions =
      document.createElement("div");

    actions.className =
      "link-actions";

    const copyButton =
      createCopyButton(
        url,
        uiText("outlook.link-kopieren")
      );

    const deleteButton =
      document.createElement("button");

    deleteButton.className =
      "link-action";

    deleteButton.type =
      "button";

    deleteButton.disabled = noteLock.readOnly;
    deleteButton.title =
      uiText("outlook.link-entfernen");

    deleteButton.innerHTML =
      '<span class="icon-delete">×</span>';

    deleteButton.onclick = async () => {
      deleteButton.disabled = true;
      await deleteLink(index);
    };

    actions.appendChild(
      copyButton
    );

    actions.appendChild(
      deleteButton
    );

    row.appendChild(open);
    row.appendChild(actions);

    fragment.appendChild(row);

    if (isStickyLink(url) && nativeStickyId) {
      try {
        const resolved = await resolveStickyLink(url);
        if (expectedSequence !== itemChangeSequence) return;
        paintStickyLinkLabel(title, resolved.found ? resolved.title || uiText('stickyLinks.linked-note') : uiText('stickyLinks.linked-note'));
        open.title = resolved.found ? resolved.title : uiText('stickyLinks.missing');
        subtitle.textContent = uiText(resolved.found ? 'stickyLinks.desktop-note' : 'stickyLinks.missing');
        row.classList.toggle('file-link-unavailable', !resolved.found);
      } catch { subtitle.textContent = uiText('outlook.mailnotesagent-nicht-erreichbar'); }
    } else if (
      url
        .toLowerCase()
        .startsWith("mailnotes:")
    ) {
      await resolveRenderedMailLink(
        url,
        title,
        subtitle,
        expectedSequence
      );
    }
  }

  if (expectedSequence !== itemChangeSequence) {
    return;
  }

  list.replaceChildren(fragment);
  void renderFileLinks(expectedSequence);
}

async function resolveRenderedMailLink(
  url: string,
  title: HTMLElement,
  subtitle: HTMLElement,
  expectedSequence: number
) {
  try {
    const resolved =
      await resolveLink(url);

    if (expectedSequence !== itemChangeSequence) {
      return;
    }

    if (
      resolved.found &&
      resolved.type === "mail"
    ) {
      title.textContent =
        "📧 " +
        (
          resolved.title ||
          uiText("outlook.verknupfte-mail")
        );

      subtitle.textContent =
        formatResolvedSubtitle(
          resolved.subtitle
        );

      return;
    }

    subtitle.textContent =
      uiText("outlook.mail-konnte-nicht-aufgelost-werden");

  } catch (error) {
    subtitle.textContent =
      uiText("outlook.mailnotesagent-nicht-erreichbar");

    console.error(error);
  }
}

function formatResolvedSubtitle(
  value: any
): string {
  if (!value) {
    return "";
  }

  const text =
    value.toString();

  const separatorPosition =
    text.indexOf(" · ");

  if (separatorPosition < 0) {
    return text;
  }

  const senderName =
    text
      .substring(
        0,
        separatorPosition
      )
      .trim();

  const mailDate =
    text
      .substring(
        separatorPosition + 3
      )
      .trim();

  const parts: string[] = [];

  if (senderName) {
    parts.push(senderName);
  }

  if (mailDate) {
    parts.push(
      formatDate(mailDate)
    );
  }

  return parts.join(" · ");
}

async function getBacklinks(
  mailIdentity: string
): Promise<any> {
  const isMailNotesId =
    isMailNotesIdValue(mailIdentity);

  const parameterName =
    isMailNotesId
      ? "mailNotesId"
      : "messageId";

  const url =
    AgentUrl +
    "/backlinks?" +
    parameterName +
    "=" +
    encodeURIComponent(mailIdentity);

  log(
    "GET backlinks URL:",
    url
  );

  const response =
    await fetch(url);

  const responseText =
    await response.text();

  log(
    "BACKLINKS status:",
    response.status
  );

  log(
    "BACKLINKS response:",
    responseText
  );

  if (!response.ok) {
    throw new Error(
      "Agent returned HTTP " +
      response.status
    );
  }

  return JSON.parse(responseText);
}

async function deleteBacklink(
  sourceMailNotesId: string,
  targetMailIdentity: string,
  sourceLink: string
): Promise<void> {
  const url =
    AgentUrl +
    "/backlinks?sourceMailNotesId=" +
    encodeURIComponent(sourceMailNotesId) +
    "&targetMailIdentity=" +
    encodeURIComponent(targetMailIdentity) +
    "&sourceLink=" +
    encodeURIComponent(sourceLink);

  const response =
    await fetch(
      url,
      { method: "DELETE" }
    );

  if (!response.ok) {
    const responseText =
      await response.text();

    throw new Error(
      uiText("outlook.backlink-konnte-nicht-geloscht-werden-http") +
      response.status +
      "): " +
      responseText
    );
  }
}

async function renderBacklinks(
  mailIdentity: string,
  expectedSequence: number = itemChangeSequence
) {
  if (nativeStickyId) {
    await refreshStickyBacklinks(createCopyButton, undefined, true);return;
  }

  const section =
    document.getElementById(
      "backlinks-section"
    );

  const list =
    document.getElementById(
      "backlinks-list"
    );

  if (!section || !list) {
    return;
  }

  try {
    const result =
      await getBacklinks(mailIdentity);

    if (
      expectedSequence !== itemChangeSequence ||
      getCurrentMailIdentity() !== mailIdentity
    ) {
      return;
    }

    const items =
      Array.isArray(result.items)
        ? result.items
        : [];

    const fragment =
      document.createDocumentFragment();

    for (const item of items) {
      const sourceMailIdentity =
        item.mailNotesId ||
        item.messageId ||
        "";

      const mailLink =
        "mailnotes:" +
        encodeURIComponent(
          sourceMailIdentity
        );

      const row =
        document.createElement("div");

      row.className =
        "link-row backlink-row";

      const open =
        document.createElement("a");

      open.className =
        "link-open";

      open.href =
        mailLink;

      open.title =
        item.subject || sourceMailIdentity;

      const title =
        document.createElement("span");

      title.className =
        "link-title";

      title.textContent =
        "📧 " +
        (
          item.subject ||
          uiText("outlook.verknupfte-mail")
        );

      const subtitle =
        document.createElement("span");

      subtitle.className =
        "link-subtitle";

      const subtitleParts: string[] = [];

      if (item.senderName) {
        subtitleParts.push(
          item.senderName
        );
      }

      if (item.mailDate) {
        subtitleParts.push(
          formatDate(item.mailDate)
        );
      }

      subtitle.textContent =
        subtitleParts.join(" · ");

      open.appendChild(title);
      open.appendChild(subtitle);

      open.onclick = (event) => {
        event.preventDefault();
        openLink(mailLink);
      };

      const actions =
        document.createElement("div");

      actions.className =
        "link-actions";

      const copyButton =
        createCopyButton(
          mailLink,
          uiText("outlook.mail-link-kopieren")
        );

      const deleteButton =
        document.createElement("button");

      deleteButton.className =
        "link-action";

      deleteButton.type =
        "button";

      deleteButton.title =
        uiText("outlook.backlink-entfernen");

      deleteButton.innerHTML =
        '<span class="icon-delete">×</span>';

      deleteButton.onclick = async () => {
        deleteButton.disabled = true;

        try {
          await deleteBacklink(
            item.mailNotesId || "",
            mailIdentity,
            item.sourceLink || ""
          );

          if (
            expectedSequence !== itemChangeSequence ||
            getCurrentMailIdentity() !== mailIdentity
          ) {
            return;
          }

          await renderBacklinks(
            mailIdentity,
            expectedSequence
          );

          setText(
            "mail-link-status",
            uiText("outlook.backlink-geloscht")
          );

          window.setTimeout(() => {
            if (
              expectedSequence === itemChangeSequence &&
              getCurrentMailIdentity() === mailIdentity
            ) {
              setText(
                "mail-link-status",
                ""
              );
            }
          }, 2000);
        } catch (error) {
          deleteButton.disabled = false;
          setText(
            "mail-link-status",
            uiText("outlook.backlink-konnte-nicht-geloscht-werden")
          );
          console.error(error);
        }
      };

      actions.appendChild(
        copyButton
      );

      actions.appendChild(
        deleteButton
      );

      row.appendChild(open);
      row.appendChild(actions);

      fragment.appendChild(row);
    }

    if (
      expectedSequence !== itemChangeSequence ||
      getCurrentMailIdentity() !== mailIdentity
    ) {
      return;
    }

    list.replaceChildren(fragment);
    section.hidden = items.length === 0;

  } catch (error) {
    if (expectedSequence !== itemChangeSequence) {
      return;
    }

    clearBacklinks();
    console.error(error);
  }
}

function clearBacklinks() {
  const section =
    document.getElementById(
      "backlinks-section"
    );

  const list =
    document.getElementById(
      "backlinks-list"
    );

  if (list) {
    list.innerHTML = "";
  }

  if (section) {
    section.hidden = true;
  }
}

function createCopyButton(
  value: string,
  title: string
): HTMLButtonElement {
  const button =
    document.createElement("button");

  button.className =
    "link-action";

  button.type =
    "button";

  button.title =
    title;

  button.innerHTML =
    '<span class="icon-copy"></span>';

  button.onclick = () => {
    void copyLink(value);
  };

  return button;
}

function getLinks(): string[] {
  return getEditorText(
    "note-links"
  )
    .split(/\r?\n/)
    .map((value) => value.trim())
    .filter((value) => value.length > 0);
}

function setLinks(
  links: string[]
) {
  setEditorText(
    "note-links",
    links.join("\n")
  );
}

function openLink(
  url: string
) {
  if (isStickyLink(url)) {
    if (!nativeStickyId) { setText('mail-link-status', uiText('stickyLinks.desktop-only'));return; }
    void openStickyLink(url);return;
  }
  if (
    url
      .toLowerCase()
      .startsWith("mailnotes:")
  ) {
    void openMailNotesLink(url);
    return;
  }

  window.open(
    url,
    "_blank"
  );
}

async function openMailNotesLink(
  url: string
) {
  try {
    if (nativeEditorMode) {
      await nativeEditorRequest("/editor/mail-link", { url });
      setNativeEditorFeedback(uiText("outlook.mail-link-wird-an-outlook-ubergeben"), true);
      return;
    }
    setText(
      "mail-link-status",
      uiText("outlook.mail-wird-geoffnet")
    );

    const resolved =
      await resolveLink(url);

    if (
      !resolved.found ||
      resolved.type !== "mail"
    ) {
      await copyMessageIdFallback(
        url,
        uiText("outlook.mail-konnte-nicht-aufgelost-werden")
      );

      return;
    }

    fileLog('OPEN_RESOLVED', {
      mailNotesId: (resolved as any).mailNotesId || '',
      resolvePath: (resolved as any).resolvePath || 'unknown',
      hasGraphWebLink: Boolean((resolved as any).graphWebLink)
    });

    const storedItemId =
      resolved.itemId
        ? resolved.itemId.toString()
        : "";

    const sourceMailboxAddress =
      (Office.context.mailbox.userProfile?.emailAddress || "")
        .toString()
        .trim();
    const targetMailboxAddress =
      ((resolved as any).mailboxAddress || "")
        .toString()
        .trim();
    const sameMailbox =
      sourceMailboxAddress !== "" &&
      targetMailboxAddress !== ""
        ? sourceMailboxAddress.localeCompare(
            targetMailboxAddress,
            undefined,
            { sensitivity: "accent" }
          ) === 0
        : null;

    if (!storedItemId) {
      await copyMessageIdFallback(
        url,
        uiText("outlook.keine-item-id-vorhanden")
      );

      return;
    }

    // Outlooks displayMessageFormAsync öffnet eine EWS-ID immer im
    // Kontext der aktuell aktiven Mailbox. Eine gültige SRL-ID aus einer
    // anderen Mailbox würde deshalb mit ItemNotFound (9049) scheitern.
    // Das ist kein defekter SRL und darf insbesondere nicht in die
    // RepairQueue gelangen.
    if (sameMailbox === false) {
      const graphWebLink =
        ((resolved as any).graphWebLink || "")
          .toString()
          .trim();

      if (graphWebLink) {
        const accountAwareGraphWebLink =
          addOutlookAccountHint(
            graphWebLink,
            targetMailboxAddress
          );

        const crossMailboxAction = await confirmCrossMailboxWebOpen(
          targetMailboxAddress
        );
        if (crossMailboxAction === "browser") {
          window.open(
            accountAwareGraphWebLink,
            "_blank"
          );
        } else if (crossMailboxAction === "switch") {
          await setPendingOpen(
            (resolved as any).mailNotesId || "",
            targetMailboxAddress,
            (resolved as any).title || ""
          );
        }
        return;
      }

      const crossMailboxAction = await confirmCrossMailboxWebOpen(
        targetMailboxAddress,
        false
      );
      if (crossMailboxAction === "switch") {
        await setPendingOpen(
          (resolved as any).mailNotesId || "",
          targetMailboxAddress,
          (resolved as any).title || ""
        );
      }
      return;
    }

    const mailbox =
      Office.context.mailbox as any;

    const candidates: string[] = [storedItemId];

    // displayMessageFormAsync erwartet je nach Outlook-Client eine
    // Exchange-/EWS-ID. Falls im Datensatz eine REST-ID gelandet ist,
    // versuchen wir deshalb zusätzlich die konvertierte EWS-ID.
    if (
      typeof mailbox.convertToEwsId ===
      "function"
    ) {
      try {
        const ewsItemId =
          mailbox.convertToEwsId(
            storedItemId
          );

        if (
          ewsItemId &&
          !candidates.includes(ewsItemId)
        ) {
          candidates.push(ewsItemId);
        }
      } catch (conversionError) {
        log(
          "Item-ID konnte nicht in EWS-ID konvertiert werden:",
          conversionError
        );
      }
    }

    log(
      "Öffne Mail mit Item-ID-Kandidaten:",
      candidates
    );

    if (
      typeof mailbox.displayMessageFormAsync ===
      "function"
    ) {
      const tryCandidate =
        (index: number) => {
          if (index >= candidates.length) {
            setText(
              "mail-link-status",
              uiText("outlook.offnen-fehlgeschlagen-link-wurde-zur-reparatur-vorgemerkt")
            );
            fileLog('OPEN_FALLBACK', {
              mailNotesId: (resolved as any).mailNotesId || '',
              candidatesTried: candidates.length
            });
            void addRepairQueueItem(resolved, storedItemId);
            return;
          }

          const candidate = candidates[index];

          mailbox.displayMessageFormAsync(
            candidate,
            (result: Office.AsyncResult<void>) => {
              log(
                "displayMessageFormAsync:",
                index,
                result
              );

              if (
                result.status ===
                Office.AsyncResultStatus.Failed
              ) {
                console.error(
                  "[MailNotes][Open] displayMessageFormAsync fehlgeschlagen",
                  {
                    candidateIndex: index,
                    candidate,
                    candidateLength: candidate.length,
                    errorCode: result.error?.code,
                    errorName: result.error?.name,
                    errorMessage: result.error?.message,
                    error: result.error
                  }
                );

                fileLog('OPEN_CANDIDATE_FAIL', {
                  mailNotesId: (resolved as any).mailNotesId || '',
                  candidateIndex: index,
                  errorCode: result.error?.code
                });
                tryCandidate(index + 1);
                return;
              }

              setText(
                "mail-link-status",
                ""
              );
            }
          );
        };

      tryCandidate(0);
      return;
    }

    if (
      typeof mailbox.displayMessageForm ===
      "function"
    ) {
      mailbox.displayMessageForm(
        candidates[0]
      );

      setText(
        "mail-link-status",
        ""
      );

      return;
    }

    await copyMessageIdFallback(
      url,
      uiText("outlook.offnen-wird-von-outlook-nicht-unterstutzt")
    );

  } catch (error) {
    console.error(error);

    await copyMessageIdFallback(
      url,
      uiText("outlook.offnen-fehlgeschlagen")
    );
  }
}

type CrossMailboxAction = "cancel" | "switch" | "browser";

function confirmCrossMailboxWebOpen(
  targetMailboxAddress: string,
  allowWebBrowser: boolean = true
): Promise<CrossMailboxAction> {
  const overlay = document.getElementById("cross-mailbox-open-confirm");
  const cancelButton = document.getElementById("btn-cross-mailbox-cancel") as HTMLButtonElement | null;
  const switchButton = document.getElementById("btn-cross-mailbox-switch") as HTMLButtonElement | null;
  const browserButton = document.getElementById("btn-cross-mailbox-browser") as HTMLButtonElement | null;
  const mailbox = document.getElementById("cross-mailbox-target");
  const suffix = document.getElementById("cross-mailbox-open-suffix");

  if (!overlay || !cancelButton || !switchButton || !browserButton || !mailbox || !suffix) {
    console.error("Cross-Mailbox-Dialog ist im Taskpane nicht vorhanden.");
    return Promise.resolve("cancel");
  }

  mailbox.textContent = targetMailboxAddress || uiText("outlook.das-zielpostfach");
  suffix.textContent = allowWebBrowser
    ? uiText("outlook.und-offnen-sie-den-link-erneut-oder")
    : uiText("outlook.und-offnen-sie-den-link-erneut");
  browserButton.hidden = !allowWebBrowser;

  return new Promise<CrossMailboxAction>((resolve) => {
    let finished = false;

    const finish = (result: CrossMailboxAction) => {
      if (finished) return;
      finished = true;
      overlay.hidden = true;
      cancelButton.onclick = null;
      switchButton.onclick = null;
      browserButton.onclick = null;
      overlay.onclick = null;
      document.removeEventListener("keydown", onKeyDown, true);
      resolve(result);
    };

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        finish("cancel");
      }
    };

    cancelButton.onclick = () => finish("cancel");
    switchButton.onclick = () => finish("switch");
    browserButton.onclick = allowWebBrowser
      ? () => finish("browser")
      : null;
    overlay.onclick = (event) => {
      if (event.target === overlay) finish("cancel");
    };
    document.addEventListener("keydown", onKeyDown, true);

    overlay.hidden = false;
    window.setTimeout(
      () => switchButton.focus(),
      0
    );
  });
}

async function setPendingOpen(
  mailNotesId: string,
  mailboxAddress: string,
  subject: string
): Promise<void> {
  if (!mailNotesId || !mailboxAddress) return;

  const body = new URLSearchParams();
  body.append("mailNotesId", mailNotesId);
  body.append("mailboxAddress", mailboxAddress);
  if (subject) body.append("subject", subject);

  try {
    const response = await fetch(AgentUrl + "/pendingopen", {
      method: "POST",
      body
    });
    if (!response.ok) {
      throw new Error("Agent returned HTTP " + response.status);
    }
  } catch (error) {
    console.warn("Pending-Open konnte nicht gespeichert werden:", error);
  }
}

async function clearPendingOpen(): Promise<void> {
  try {
    await fetch(AgentUrl + "/pendingopen", { method: "DELETE" });
  } catch (error) {
    console.warn("Pending-Open konnte nicht verworfen werden:", error);
  }
}

async function refreshPendingOpenNotice(): Promise<void> {
  const notice = document.getElementById("pending-open-notice");
  const text = document.getElementById("pending-open-notice-text");
  const openButton = document.getElementById("btn-pending-open");
  const discardButton = document.getElementById("btn-discard-pending-open");
  if (!notice || !text || !openButton || !discardButton) return;

  notice.hidden = true;

  const mailboxAddress =
    (Office.context.mailbox.userProfile?.emailAddress || "").toString().trim();
  if (!mailboxAddress) return;

  try {
    const params = new URLSearchParams();
    params.append("mailboxAddress", mailboxAddress);
    const response = await fetch(AgentUrl + "/pendingopen?" + params.toString());
    if (!response.ok) return;

    const pending = await response.json();
    if (!pending?.found || !pending.mailNotesId) return;

    const subject = (pending.subject || "").toString().trim();
    text.textContent = subject
      ? "„" + subject + "“"
      : uiText("outlook.die-zuvor-ausgewahlte-mail-kann-jetzt-geoffnet");

    openButton.onclick = async () => {
      const mailNotesId = pending.mailNotesId.toString();
      notice.hidden = true;
      await clearPendingOpen();
      await openMailNotesLink("mailnotes:" + mailNotesId);
    };

    discardButton.onclick = async () => {
      notice.hidden = true;
      await clearPendingOpen();
    };

    notice.hidden = false;
  } catch (error) {
    console.warn("Pending-Open konnte nicht geprüft werden:", error);
  }
}

function addOutlookAccountHint(
  graphWebLink: string,
  targetMailboxAddress: string
): string {
  if (!targetMailboxAddress) {
    return graphWebLink;
  }

  try {
    const url = new URL(graphWebLink);
    url.searchParams.set(
      "login_hint",
      targetMailboxAddress
    );
    return url.toString();
  } catch (error) {
    console.warn(
      "[MailNotes][Open] login_hint konnte nicht ergänzt werden",
      error
    );
    return graphWebLink;
  }
}

async function copyCrossMailboxSearchFallback(
  resolved: any,
  targetMailboxAddress: string
): Promise<void> {
  const queueMeta = parseResolvedRepairMetadata(resolved.subtitle);
  const searchText = buildOutlookSearchText({
    subject: (resolved.title || "").toString(),
    senderName: queueMeta.senderName,
    senderAddress: "",
    mailDate: queueMeta.mailDate
  } as RepairQueueItem);
  const targetLabel = targetMailboxAddress || uiText("outlook.dem-zielkonto");

  if (!searchText) {
    setText(
      "mail-link-status",
      uiText("outlook.mail-liegt-in") + targetLabel +
      uiText("outlook.bitte-dort-in-outlook-suchen")
    );
    return;
  }

  try {
    if (!navigator.clipboard) {
      throw new Error(uiText("outlook.clipboard-api-nicht-verfugbar"));
    }

    await navigator.clipboard.writeText(searchText);
    setText(
      "mail-link-status",
      uiText("outlook.mail-liegt-in") + targetLabel +
      uiText("outlook.outlook-suchbegriff-wurde-kopiert")
    );

  } catch (error) {
    console.warn(
      "[MailNotes][Open] Cross-Mailbox-Suchbegriff konnte nicht kopiert werden",
      error
    );
    setText(
      "mail-link-status",
      uiText("outlook.mail-liegt-in") + targetLabel +
      " – bitte dort nach „" + searchText + "“ suchen."
    );
  }
}

async function copyMessageIdFallback(
  _url: string,
  statusText: string
) {
  setText(
    "mail-link-status",
    statusText.replace(
      uiText("outlook.message-id-wurde-kopiert"),
      "."
    )
  );

  window.setTimeout(() => {
    setText(
      "mail-link-status",
      ""
    );
  }, 5000);
}

function getCurrentMailIdentity(): string {
  return (
    currentMailNotesId ||
    getCurrentMessageId()
  );
}

function isMailNotesIdValue(
  value: string
): boolean {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(
    value
  );
}

function decodeMailNotesMessageId(
  url: string
): string {
  const raw =
    url.substring(
      "mailnotes:".length
    );

  try {
    return decodeURIComponent(raw);
  } catch {
    return raw;
  }
}

async function copyLink(
  url: string
) {
  try {
    await navigator.clipboard.writeText(
      url
    );
  } catch (error) {
    console.error(error);
  }
}

type LinkBufferData = {
  mailNotesId?: string;
  messageId?: string;
  itemId?: string;
  conversationId?: string;
  subject?: string;
  senderName?: string;
  senderAddress?: string;
  mailDate?: string;
};

async function setLinkBuffer(
  data: LinkBufferData
) {
  const body =
    new URLSearchParams();

  if (data.mailNotesId) {
    body.append("mailNotesId", data.mailNotesId);
  }
  body.append("messageId", data.messageId || "");
  body.append("itemId", data.itemId || "");
  body.append("conversationId", data.conversationId || "");
  body.append("subject", data.subject || "");
  body.append("senderName", data.senderName || "");
  body.append("senderAddress", data.senderAddress || "");
  body.append("mailDate", data.mailDate || "");

  const response =
    await fetch(
      AgentUrl + "/linkbuffer",
      {
        method: "POST",
        body
      }
    );

  if (!response.ok) {
    throw new Error(
      "Agent returned HTTP " +
      response.status
    );
  }
}

async function getBufferedMailLink(): Promise<string> {
  if (nativeStickyId && nativeEditorInitialState?.supportsNoteLinks === true) {
    const buffer = await nativeEditorRequest('/editor/note-link/buffer');
    return buffer.found && typeof buffer.url === 'string' ? buffer.url : '';
  }
  try {
    setText(
      "mail-link-status",
      uiText("outlook.gemerkter-mail-link-wird-geladen")
    );

    const response =
      await fetch(
        AgentUrl + "/linkbuffer"
      );

    if (!response.ok) {
      throw new Error(
        "Agent returned HTTP " +
        response.status
      );
    }

    const buffer =
      await response.json();

    if (!buffer.found || !buffer.mailNotesId) {
      setText(
        "mail-link-status",
        uiText("outlook.kein-mail-link-gemerkt")
      );

      return "";
    }

    return (
      "mailnotes:" +
      encodeURIComponent(
        buffer.mailNotesId.toString()
      )
    );
  } catch (error) {
    setText(
      "mail-link-status",
      uiText("outlook.gemerkter-mail-link-konnte-nicht-geladen-werden")
    );

    console.error(error);
    return "";
  }
}

async function resolveLink(
  url: string
): Promise<any> {
  const response =
    await fetch(
      AgentUrl +
      "/resolve?link=" +
      encodeURIComponent(url)
    );

  if (!response.ok) {
    throw new Error(
      "Agent returned HTTP " +
      response.status
    );
  }

  return await response.json();
}

async function deleteLink(
  index: number
) {
  if (noteLock.readOnly) return;
  const expectedSequence =
    itemChangeSequence;

  const links =
    getLinks();

  const deletedLinks =
    links.splice(
      index,
      1
    );

  if (deletedLinks.length === 0) {
    return;
  }

  setLinks(links);

  await renderLinks(
    expectedSequence
  );

  try {
    autosaveRevision++;
    autosavePendingSnapshot = createNoteSaveSnapshot(autosaveRevision);
    const saved = await requestAutosave(true);

    if (!saved) {
      throw new Error(uiText("outlook.link-konnte-nicht-gespeichert-werden"));
    }

    if (
      expectedSequence !==
      itemChangeSequence
    ) {
      return;
    }

    setText(
      "mail-link-status",
      uiText("outlook.link-geloscht")
    );

    window.setTimeout(() => {
      if (
        expectedSequence ===
        itemChangeSequence
      ) {
        setText(
          "mail-link-status",
          ""
        );
      }
    }, 2000);

  } catch (error) {
    if (
      expectedSequence !==
      itemChangeSequence
    ) {
      console.error(error);
      return;
    }

    const restoredLinks =
      getLinks();

    restoredLinks.splice(
      Math.min(
        index,
        restoredLinks.length
      ),
      0,
      deletedLinks[0]
    );

    setLinks(restoredLinks);

    await renderLinks(
      expectedSequence
    );

    setText(
      "mail-link-status",
      uiText("outlook.loschen-konnte-nicht-gespeichert-werden")
    );

    console.error(error);
  }
}

function getLinkCaption(
  url: string
): string {
  try {
    const lower =
      url.toLowerCase();

    if (
      lower.startsWith("mailnotes:")
    ) {
      return uiText("outlook.verknupfte-mail-2");
    }

    if (
      lower.startsWith("hook://")
    ) {
      return "🔗 Hookmark";
    }

    if (
      lower.startsWith("file://")
    ) {
      const parts =
        url.split("/");

      const fileName =
        parts[parts.length - 1];

      return (
        "📄 " +
        decodeURIComponent(
          fileName || url
        )
      );
    }

    if (
      lower.startsWith("http://") ||
      lower.startsWith("https://")
    ) {
      const parsed =
        new URL(url);

      return (
        "🌐 " +
        parsed.hostname
      );
    }

    if (
      lower.startsWith("mailto:")
    ) {
      return (
        "✉️ " +
        url.substring(7)
      );
    }

    return "🔗 " + url;

  } catch {
    return "🔗 " + url;
  }
}

function getCurrentMessageId(): string {
  const item =
    Office.context.mailbox.item;

  return item
    ? (item as any).internetMessageId || ""
    : "";
}

function getEditorText(
  id: string
): string {
  const element = document.getElementById(id);
  if (!element) return "";

  if (element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement) {
    return element.value;
  }

  if (element.hidden && id === "note-content") {
    const end = document.createRange(); end.selectNodeContents(element); end.collapse(false);
    return getNoteEditorPrefix(element, end).text;
  }
  return element.hidden ? (element.textContent ?? "") : (element.innerText ?? "");
}

function setEditorText(
  id: string,
  value: any
) {
  const element = document.getElementById(id);
  if (!element) return;

  const text = value ? value.toString() : "";
  if (element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement) {
    element.value = text;
  } else {
    element.textContent = text;
    if (id === "note-content") {
      renderNotePersonHighlights(element, undefined, text);
      if (!noteMarkdownEditing) renderNoteMarkdownView(text);
    }
  }
}

function setNoteMeta(
  createdAt: any,
  modifiedAt: any
) {
  noteHistory.setSavedAt(modifiedAt);
  setText(
    "note-created",
    formatDate(createdAt)
  );

  setText(
    "note-modified",
    formatDate(modifiedAt)
  );
}

function formatDate(
  value: any
): string {
  if (!value) {
    return "–";
  }

  const date =
    new Date(value);

  if (
    isNaN(date.getTime())
  ) {
    return value.toString();
  }

  return date
    .toLocaleString(
      uiLocale,
      {
        year: "numeric",
        month: "2-digit",
        day: "2-digit",
        hour: "2-digit",
        minute: "2-digit"
      }
    )
    .replace(",", "");
}

function setText(
  id: string,
  value: any
) {
  const element =
    document.getElementById(id);

  if (!element) {
    return;
  }

  element.textContent =
    value
      ? value.toString()
      : id === "mail-link-status" || id === "autosave-status" ? "" : "–";
}

type RepairQueueItem = {
  id: number;
  mailNotesId: string;
  oldItemId: string;
  messageId: string;
  subject: string;
  senderName: string;
  senderAddress: string;
  mailDate: string;
  retryCount: number;
  status: number;
};

async function addRepairQueueItem(resolved: any, oldItemId: string): Promise<void> {
  const body = new URLSearchParams();
  body.append("mailNotesId", (resolved.mailNotesId || "").toString());
  body.append("oldItemId", oldItemId);
  body.append("messageId", (resolved.messageId || "").toString());
  const queueMeta = parseResolvedRepairMetadata(resolved.subtitle);

  body.append("subject", (resolved.title || "").toString());
  body.append("senderName", queueMeta.senderName);
  body.append("mailDate", queueMeta.mailDate);
  body.append("reason", "stored_item_id_invalid");

  const response = await fetch(AgentUrl + "/repairqueue", { method: "POST", body });
  if (!response.ok) {
    throw new Error("Repair queue returned HTTP " + response.status);
  }
  repairHintDismissed = false;
  // Erst beim defekten Link besteht echter Bedarf an Graph.
  // Die SRL-Reparatur bleibt auch bei Ablehnung unverändert nutzbar.
  void offerGraphForBrokenLink((resolved.mailboxAddress || "").toString());
  await refreshRepairQueueNotice(true);
}

async function offerGraphForBrokenLink(targetMailbox: string): Promise<void> {
  const mailbox = (targetMailbox || getCurrentMailSnapshot()?.mailboxAddress || "").trim();
  if (!mailbox) return;
  try {
    const statusResponse = await fetch(
      AgentUrl + "/graph/offer?mailboxAddress=" + encodeURIComponent(mailbox)
    );
    if (!statusResponse.ok) return;
    const status = await statusResponse.json();
    if (status.state !== "unknown") return;

    const accepted = window.confirm(
      uiText("outlook.die-mail-verknupfung-konnte-nicht-geoffnet-werden") +
      uiText("outlook.microsoft-graph-kann-helfen-verschobene-mails-wiederzufinden") +
      uiText("outlook.graph-fur") + mailbox + " einmalig einrichten?\n\n" +
      uiText("outlook.ok-einrichten-abbrechen-nicht-jetzt-dauerhaft")
    );
    const body = new URLSearchParams();
    body.append("mailboxAddress", mailbox);
    body.append("decision", accepted ? "accept" : "decline");
    const response = await fetch(AgentUrl + "/graph/decision", {
      method: "POST", body
    });
    if (!response.ok) return;
    const result = await response.json();
    if (accepted && result.signInStarted) {
      // Der Agent meldet sich unabhängig vom HTTP-Worker an.
      // SRL-Reparatur bleibt sichtbar; nach erfolgreicher Anmeldung
      // wird die Reparaturwarteschlange erneut geladen.
      for (let attempt = 0; attempt < 60; attempt++) {
        await new Promise((resolve) => setTimeout(resolve, 1000));
        const poll = await fetch(
          AgentUrl + "/graph/offer?mailboxAddress=" + encodeURIComponent(mailbox)
        );
        if (!poll.ok) break;
        const updated = await poll.json();
        if (updated.state === "available") {
          await refreshRepairQueueNotice(false);
          break;
        }
      }
    }
  } catch (error) {
    console.warn("Graph-Einrichtungsangebot fehlgeschlagen; SRL bleibt aktiv:", error);
  }
}

function getRepairQueueUrl(path: "" | "/count"): string {
  const mailboxAddress = getCurrentMailSnapshot()?.mailboxAddress.trim() || "";
  const params = new URLSearchParams();

  if (mailboxAddress) {
    params.append("mailboxAddress", mailboxAddress);
  }

  return AgentUrl + "/repairqueue" + path +
    (params.toString() ? "?" + params.toString() : "");
}

async function refreshRepairQueueNotice(forceShow = false): Promise<number> {
  try {
    const response = await fetch(getRepairQueueUrl("/count"));
    if (!response.ok) return -1;

    const result = await response.json();
    const count = Number(result.count || 0);
    repairQueueCount = count;

    // /repairqueue/count meldet die Graph-Verfuegbarkeit des Postfachs,
    // nicht die GML-Identitaet der aktuell angezeigten Mail.
    // currentGmlActive wird ausschliesslich durch /note und /save gesetzt.
    const notice = document.getElementById("repair-queue-notice");

    if (count === 0) {
      finishRepairQueue();
      return 0;
    }

    setShlStatus("pending");

    if (forceShow) {
      repairHintDismissed = false;
    }

    // Der Queue-Zaehler im SHL-Status ist global. Der grosse Hinweis darf
    // deshalb nur unmittelbar nach einer neu erkannten defekten Mail-Zuordnung
    // erscheinen, nicht beim Start oder beim Wechsel auf eine andere Mail.
    if (notice) {
      notice.hidden = !forceShow || repairHintDismissed;
    }

    setText(
      "repair-queue-notice-text",
      uiText("outlook.die-gespeicherte-outlook-zuordnung-dieser-mail-ist") +
      uiText("outlook.das-kann-zum-beispiel-nach-dem-verschieben") +
      uiText("outlook.die-betroffene-mail-suchen-und-in-einem")
    );

    return count;
  } catch {
    // Der Hinweis ist Komfortfunktion; Agentfehler werden über SHL angezeigt.
    return -1;
  }
}

function stopRepairWatch(): void {
  if (repairWatchTimer !== undefined) {
    window.clearTimeout(repairWatchTimer);
    repairWatchTimer = undefined;
  }

  repairWatchDeadline = 0;
  repairWatchItemIds.clear();
}

function scheduleRepairWatch(): void {
  if (repairWatchTimer !== undefined) {
    window.clearTimeout(repairWatchTimer);
  }

  repairWatchTimer = window.setTimeout(() => {
    repairWatchTimer = undefined;
    void pollRepairWatch();
  }, REPAIR_WATCH_INTERVAL_MS);
}

async function startRepairWatch(): Promise<void> {
  stopRepairWatch();

  try {
    const response = await fetch(getRepairQueueUrl(""));
    if (!response.ok) {
      return;
    }

    const result = await response.json();
    const items = (result.items || []) as RepairQueueItem[];

    if (items.length === 0) {
      finishRepairQueue();
      return;
    }

    repairWatchItemIds = new Set(items.map((item) => item.id));
    repairWatchDeadline = Date.now() + REPAIR_WATCH_TIMEOUT_MS;
    scheduleRepairWatch();
  } catch {
    stopRepairWatch();
  }
}

async function pollRepairWatch(): Promise<void> {
  if (repairWatchDeadline === 0) {
    return;
  }

  if (Date.now() >= repairWatchDeadline) {
    stopRepairWatch();
    return;
  }

  try {
    const response = await fetch(getRepairQueueUrl(""));
    if (!response.ok) {
      scheduleRepairWatch();
      return;
    }

    const result = await response.json();
    const items = (result.items || []) as RepairQueueItem[];
    const currentIds = new Set(items.map((item) => item.id));
    const repaired = Array.from(repairWatchItemIds).some((id) => !currentIds.has(id));

    if (repaired) {
      repairQueueCount = items.length;
      setShlStatus("repaired");

      if (items.length === 0) {
        finishRepairQueue();
        return;
      }

      // Eine erfolgreiche Reparatur ist Fortschritt: Für den nächsten
      // Queue-Eintrag beginnt das Sicherheits-Timeout erneut.
      repairWatchItemIds = currentIds;
      repairWatchDeadline = Date.now() + REPAIR_WATCH_TIMEOUT_MS;
      await showRepairQueue();
    }

    scheduleRepairWatch();
  } catch {
    scheduleRepairWatch();
  }
}

async function refreshRepairQueueAfterMailChange(): Promise<void> {
  const card = document.getElementById("repair-queue-card");
  const repairQueueWasOpen = !!card && !card.hidden;
  const count = await refreshRepairQueueNotice(false);

  if (count <= 0) {
    return;
  }

  if (repairQueueWasOpen) {
    await showRepairQueue();
  }
}

function finishRepairQueue(): void {
  stopRepairWatch();
  repairQueueCount = 0;
  repairHintDismissed = false;
  hideElement("repair-queue-notice");
  hideElement("repair-queue-card");

  // Eine gerade gesetzte Erfolgsmeldung darf durch die anschließende
  // Queue-Bereinigung nicht sofort wieder überschrieben werden.
  // Der Timer in setShlStatus("repaired") stellt den normalen Status
  // nach 3,5 Sekunden selbst wieder her.
  if (shlStatusResetTimer === undefined) {
    setShlStatus("active");
  }

  const list = document.getElementById("repair-queue-list");
  if (list) {
    list.innerHTML = "";
  }
}

async function showRepairQueue(): Promise<void> {
  const response = await fetch(getRepairQueueUrl(""));
  if (!response.ok) throw new Error("Repair queue returned HTTP " + response.status);
  const result = await response.json();
  const items = (result.items || []) as RepairQueueItem[];
  const list = document.getElementById("repair-queue-list");
  if (!list) return;

  if (items.length === 0) {
    finishRepairQueue();
    return;
  }

  repairHintDismissed = true;
  hideElement("repair-queue-notice");
  list.innerHTML = "";

  for (const item of items) {
    const row = document.createElement("div");
    row.className = "repair-item";

    const title = document.createElement("div");
    title.className = "repair-item-title";
    title.textContent = item.subject || uiText("outlook.ohne-betreff-2");
    row.appendChild(title);

    const meta = document.createElement("div");
    meta.className = "repair-item-meta";
    meta.textContent = [item.senderName, formatDate(item.mailDate)].filter(Boolean).join(" · ");
    row.appendChild(meta);

    const actions = document.createElement("div");
    actions.className = "repair-item-actions";

    const searchFeedback = document.createElement("div");
    searchFeedback.className = "repair-search-feedback";
    searchFeedback.hidden = true;

    const searchButton = document.createElement("button");
    searchButton.type = "button";
    searchButton.textContent = uiText("outlook.mail-suchen-und-neu-zuordnen");

    const searchText = buildOutlookSearchText(item);
    if (!searchText) {
      searchButton.disabled = true;
      searchButton.title = uiText("outlook.fur-diese-mail-sind-weder-betreff-absender");
      searchFeedback.textContent =
        uiText("outlook.fur-diese-mail-konnte-kein-brauchbarer-outlook") +
        uiText("outlook.bitte-anhand-der-angezeigten-angaben-manuell-suchen");
      searchFeedback.hidden = false;
    } else {
      // Office.js bietet keine API zum Setzen des Outlook-Suchbereichs.
      // Der Suchtext muss auch ohne Zwischenablage (insbesondere Windows)
      // sichtbar und per Tastatur erreichbar sein.
      const searchInput = document.createElement("textarea");
      searchInput.readOnly = true;
      searchInput.rows = 2;
      searchInput.value = searchText;
      searchInput.setAttribute("aria-label", uiText("outlook.outlook-search-query"));
      searchInput.style.width = "100%";
      searchInput.style.boxSizing = "border-box";
      searchInput.style.marginTop = "6px";
      searchInput.style.resize = "vertical";
      searchInput.hidden = true;

      searchButton.onclick = async () => {
        searchInput.hidden = false;
        searchFeedback.hidden = false;
        searchInput.focus();
        searchInput.select();

        let copied = false;
        try {
          if (navigator.clipboard?.writeText) {
            await navigator.clipboard.writeText(searchText);
            copied = true;
          }
        } catch (error) {
          console.info("Outlook-Suchbegriff: Zwischenablage nicht verfügbar", error);
        }

        searchButton.textContent = uiText("outlook.suchbegriff-erneut-anzeigen");
        searchFeedback.textContent =
          (copied ? uiText("outlook.suchbegriff-kopiert") : uiText("outlook.suchbegriff-unten-markiert-mit-strg-c-windows")) +
          uiText("outlook.in-outlook-im-suchfeld-einfugen-und-als") +
          uiText("outlook.die-gefundene-mail-in-einem-eigenen-fenster") +
          uiText("outlook.der-suchbereich-lasst-sich-uber-office-js");
      };
      actions.appendChild(searchInput);
    }
    actions.appendChild(searchButton);

    const deleteButton = document.createElement("button");
    deleteButton.type = "button";
    deleteButton.textContent = uiText("outlook.mailnotes-eintrag-loschen");
    deleteButton.onclick = async () => {
      const confirmed = await confirmNoteDeletion(
        uiText("outlook.mailnotes-eintrag-wirklich-loschen"),
        uiText("outlook.mailnotes-kann-nicht-sicher-feststellen-ob-die") +
        uiText("outlook.losche-den-eintrag-nur-wenn-du-ihn") + NOTE_DELETION_DESCRIPTION
      );
      if (!confirmed) return;

      deleteButton.disabled = true;
      searchButton.disabled = true;

      try {
        stopRepairWatch();
        const params = new URLSearchParams();
        params.append("mailNotesId", item.mailNotesId);
        if (item.messageId) params.append("messageId", item.messageId);

        const deleteResponse = await fetch(AgentUrl + "/note?" + params.toString(), {
          method: "DELETE"
        });
        if (!deleteResponse.ok) {
          throw new Error("Agent returned HTTP " + deleteResponse.status);
        }

        invalidateNoteAutocompleteCache();
        await refreshAfterNoteDeletion();

        if (currentMailNotesId && currentMailNotesId === item.mailNotesId) {
          await loadNote(itemChangeSequence);
        }

        await showRepairQueue();
        await refreshRepairQueueNotice(false);
      } catch (error) {
        console.error("MailNotes-Eintrag konnte nicht gelöscht werden:", error);
        window.alert(uiText("outlook.der-mailnotes-eintrag-konnte-nicht-geloscht-werden"));
        deleteButton.disabled = false;
        searchButton.disabled = false;
      }
    };
    actions.appendChild(deleteButton);

    row.appendChild(actions);
    row.appendChild(searchFeedback);
    list.appendChild(row);
  }

  const card = document.getElementById("repair-queue-card");
  if (card) card.hidden = false;
}


function buildOutlookSearchText(item: RepairQueueItem): string {
  const subject = sanitizeOutlookSearchValue(item.subject || "");
  const sender = sanitizeOutlookSearchValue(
    extractRepairQueueSender(item.senderName || item.senderAddress || "")
  );

  const parts: string[] = [];

  if (subject) {
    parts.push("subject:(" + subject + ")");
  }

  if (sender) {
    parts.push("from:(" + sender + ")");
  }

  // Sind Betreff oder Absender vorhanden, werden ausschließlich diese
  // verwertbaren Parameter verwendet. Das Datum ist nur der letzte Fallback.
  if (parts.length > 0) {
    return parts.join(" ");
  }

  const receivedDate = buildOutlookReceivedDate(
    item.mailDate || extractRepairQueueDate(item.senderName || "")
  );

  return receivedDate
    ? 'received:"' + receivedDate + '"'
    : "";
}

function parseResolvedRepairMetadata(value: any): {
  senderName: string;
  mailDate: string;
} {
  const subtitle = value ? value.toString().trim() : "";
  if (!subtitle) {
    return { senderName: "", mailDate: "" };
  }

  const separatorIndex = subtitle.indexOf(" · ");
  if (separatorIndex < 0) {
    return { senderName: subtitle, mailDate: "" };
  }

  const senderName = subtitle.substring(0, separatorIndex).trim();
  const dateText = subtitle.substring(separatorIndex + 3).trim();
  const parsedDate = new Date(dateText);

  return {
    senderName,
    mailDate: Number.isNaN(parsedDate.getTime()) ? dateText : parsedDate.toISOString()
  };
}

function extractRepairQueueSender(value: string): string {
  const sender = value.trim();
  const separatorIndex = sender.indexOf(" · ");

  return separatorIndex >= 0
    ? sender.substring(0, separatorIndex).trim()
    : sender;
}

function extractRepairQueueDate(value: string): string {
  const separatorIndex = value.indexOf(" · ");
  return separatorIndex >= 0
    ? value.substring(separatorIndex + 3).trim()
    : "";
}

function buildOutlookReceivedDate(value: string): string {
  const trimmed = value.trim();
  if (!trimmed) {
    return "";
  }

  const date = new Date(trimmed);
  if (Number.isNaN(date.getTime())) {
    return sanitizeOutlookSearchValue(trimmed);
  }

  return String(date.getDate()).padStart(2, "0") + "." +
    String(date.getMonth() + 1).padStart(2, "0") + "." +
    date.getFullYear();
}

function sanitizeOutlookSearchValue(value: string): string {
  return value
    .trim()
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\s{2,}/g, " ")
    .replace(/"/g, "");
}

async function setRepairQueueStatus(id: number, status: number): Promise<void> {
  const body = new URLSearchParams();
  body.append("id", id.toString());
  body.append("status", status.toString());
  const response = await fetch(AgentUrl + "/repairqueue/status", { method: "POST", body });
  if (!response.ok) throw new Error("Repair queue returned HTTP " + response.status);
}

function hideElement(id: string): void {
  const element = document.getElementById(id);
  if (element) element.hidden = true;
}

function paintNoteLock(): void {
  const readOnly = noteLock.readOnly;
  const editor = document.getElementById("note-content");
  if (editor && editor.contentEditable !== String(!readOnly)) editor.contentEditable = String(!readOnly);
  if (nativeStickyId) {
    const title = document.querySelector<HTMLInputElement>(".sticky-title-input");if (title) title.readOnly = readOnly;
    document.documentElement.classList.toggle("sticky-locked", readOnly);
  }
  const links = document.getElementById("note-links") as HTMLTextAreaElement | null;
  if (links) links.readOnly = readOnly;
  for (const id of ["link-input", "btn-add-link"]) {
    const control = document.getElementById(id) as HTMLInputElement | HTMLButtonElement | null;
    if (control) control.disabled = readOnly;
  }
  for (const button of Array.from(document.querySelectorAll<HTMLButtonElement>("#links-list button.link-action, #file-links-list button.link-action"))) {
    if (button.querySelector(".icon-delete")) button.disabled = readOnly;
  }
  if (readOnly) {
    const toolbar = document.getElementById("note-format-toolbar");if (toolbar) toolbar.hidden = true;
    for (const menu of Array.from(document.querySelectorAll<HTMLElement>(".note-format-menu"))) menu.hidden = true;
    closeNoteAutocomplete();
  }
  updateFavoriteButton();updateNoteWorkflowUI();
  if (noteLock.locked && noteMarkdownEditing) showNoteMarkdownView();
  else if (!noteMarkdownEditing) renderNoteMarkdownView();
}

async function saveAndAutoLock(): Promise<boolean> {
  if (noteLock.locked) return true;
  if (noteLock.busy || noteLock.externalEditing || noteLock.editorOpening || autosaveSuppressed || !loadedNoteIdentity || !noteImageState) return false;
  noteLock.busy = true;autoLockSaveRequested = true;noteLock.paint();
  try {
    // Even when the last keystroke was already autosaved, a final checked save
    // is required to make the content and automatic lock one transaction.
    autosaveRevision++;
    autosavePendingSnapshot = createNoteSaveSnapshot(autosaveRevision);
    return await requestAutosave(true);
  } finally { autoLockSaveRequested = false;noteLock.busy = false;noteLock.paint(); }
}

function isNoteEditActionTarget(target: EventTarget | null): boolean {
  if (!(target instanceof Element)) return false;
  if (target.closest("dialog, [role=dialog], [role=menu], .confirm-overlay, #link-add-menu")) return true;
  return Boolean(document.getElementById("note-card")?.contains(target) && target.closest("button, a, input, textarea, select"));
}

let nativeEditorClosing = false;
let saveNativeStickyTitle: (() => Promise<boolean>) | undefined;
async function finishNativeEditor(discard = false): Promise<boolean> {
  if (nativeEditorClosing) return false;
  nativeEditorClosing = true;
  const feedback = document.getElementById("native-editor-feedback");
  const discardButton = document.getElementById("native-editor-discard");
  try {
    if (!discard) {
      if (saveNativeStickyTitle && !await saveNativeStickyTitle())
        throw new Error(feedback?.textContent || uiText("outlook.der-titel-konnte-nicht-gespeichert-werden"));
      if (!await noteAutoLock.finish() || !await requestAutosave(true)) throw new Error(uiText("outlook.die-notiz-konnte-noch-nicht-gespeichert-werden"));
      await noteHistory.leave();
    }
    await nativeEditorRequest("/editor/close", {});
    return true;
  } catch (error) {
    if (discard && nativeStickyId) {
      // The window host handles this locally even when the editor API is offline.
      const webKit = (window as Window & {
        webkit?: { messageHandlers?: { mailnotesDiscard?: { postMessage(value: string): void } } };
      }).webkit?.messageHandlers?.mailnotesDiscard;
      if (webKit) webKit.postMessage("discard");
      else window.location.assign("about:blank#mailnotes-discard");
      return true;
    }
    setNativeEditorFeedback(error instanceof Error ? error.message : String(error));
    if (discardButton) discardButton.hidden = false;
    return false;
  } finally { nativeEditorClosing = false; }
}
async function initializeNativeEditorRuntime(): Promise<void> {
  const footer = document.getElementById("native-editor-footer");if (footer) footer.hidden = false;
  const button = document.getElementById("btn-note-editor") as HTMLButtonElement | null;
  if (button) {
    button.hidden = false;button.disabled = false;button.title = uiText("outlook.grossen-editor-schliessen");button.setAttribute("aria-label", button.title);
    button.innerHTML = '<svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 8h5V3M21 8h-5V3M16 21v-5h5M8 21v-5H3"/></svg>';
    button.onclick = () => { void finishNativeEditor(); };
  }
  if (nativeEditorInitialState?.editedBeforeOpen) noteAutoLock.changed();
  document.getElementById("native-editor-discard")?.addEventListener("click", async () => {
    if (await confirmNoteDeletion(uiText("outlook.ungespeicherte-anderungen-verwerfen"), uiText("outlook.die-anderungen-im-grossen-editor-werden-verworfen"))) await finishNativeEditor(true);
  });
  document.addEventListener("keydown", event => {
    if (event.key === "Escape" && !event.defaultPrevented && !document.querySelector("dialog[open], .confirm-overlay:not([hidden])") && !noteMarkdownLinkDialogOpen && !noteMarkdownImageDialogOpen) { event.preventDefault();void finishNativeEditor(); }
  });
  let nativeImageQueue = Promise.resolve();
  document.addEventListener("mailnotes-native-image", (event: CustomEvent) => {
    if (!nativeStickyId) return;
    const image = event.detail;
    nativeImageQueue = nativeImageQueue.then(async () => {
      if (!image || !["image/png", "image/jpeg"].includes(image.mediaType) || typeof image.dataBase64 !== "string") throw new Error(uiText("outlook.kein-png-oder-jpeg-bild-erhalten"));
      const bytes = Uint8Array.from(atob(image.dataBase64), character => character.charCodeAt(0));
      const file = new File([bytes], image.name || "Bild.png", { type: image.mediaType });
      if (nativeImageDialogInsert) { await nativeImageDialogInsert(file);return; }
      const editor = document.getElementById("note-content");if (!editor) return;
      const target = captureNoteImageTarget(editor);if (!target) throw new Error(uiText("outlook.die-notiz-ist-noch-nicht-bereit-fuer"));
      await insertNoteImageFile(file, editor, target);
    }).catch(error => setAutosaveStatus(error.message || String(error)));
  });
  let filesRevision = nativeEditorInitialState?.filesRevision ?? 0, closeRevision = 0, polling = false;
  let lastFeedback: string | undefined;
  window.setInterval(async () => {
    if (polling) return;polling = true;
    try {
      const state = await nativeEditorRequest("/editor/session");
      refreshStickyState(state);
      if (nativeStickyId) void refreshStickyBacklinks(createCopyButton, state.backlinksRevision);
      if (nativeStickyId && typeof state.modifiedAt === "string")
        setText("note-modified", formatDate(state.modifiedAt));
      const filesChanged = state.filesRevision !== filesRevision;
      if (filesChanged) { filesRevision = state.filesRevision;await renderFileLinks(itemChangeSequence); }
      if ((state.feedback !== lastFeedback || filesChanged) &&
          document.getElementById("native-editor-discard")?.hidden !== false) {
        lastFeedback = state.feedback;
        if (state.feedback)
          setNativeEditorFeedback(state.feedback, filesChanged || state.feedback === uiText("extra.files-linked"));
      }
      if (state.closeRequested && state.closeRevision > closeRevision) { closeRevision = state.closeRevision;await finishNativeEditor(); }
    } catch (error) {
      setNativeEditorFeedback(error instanceof Error ? error.message : String(error));
      const discard = document.getElementById("native-editor-discard");if (discard) discard.hidden = false;
    } finally { polling = false; }
  }, 600);
  saveNativeStickyTitle = setupStickyEditor({
    renderTitle: renderStickyTitle,
    insertBufferedLink: insertBufferedDesktopLink, close: () => finishNativeEditor(), flush: () => requestAutosave(true), mailId: () => currentMailNotesId,
    confirmDelete: () => confirmNoteDeletion(uiText("outlook.haftnotiz-wirklich-loschen"),
      nativeEditorInitialState?.sourceMailId === ""
        ? uiText("outlook.diese-haftnotiz-wird-dauerhaft-geloscht")
        : uiText("outlook.diese-eigenstandige-kopie-wird-dauerhaft-geloscht-die")) });
  await nativeEditorRequest("/editor/ready", {});
  if (nativeStickyId) window.addEventListener("focus", () => { void renderLinks();void refreshStickyBacklinks(createCopyButton, undefined, true); });
}
