import { uiText } from "../i18n";
export type HistorySnapshot = {
  content: string;
  links: string;
  images: { imageId: string; hash?: string }[];
  fileLinks: { path: string; platform?: string }[];
};
export type HistoryRender = (target: HTMLElement, source: string, imageUrl: (imageId: string) => string | null) => void;
type Change = "same" | "add" | "remove";
type Unit = { key: string; text?: string; atom?: HTMLElement; marks: HTMLElement[]; markKey: string; block: HTMLElement; blockKey: string; end?: boolean };
type Part<T> = { change: Change; values: T[] };

// Word-based LCS, bounded in both memory and work. Equal ends are removed
// before allocating a matrix, so a small edit in a long note stays small.
// A large changed middle is preserved in full as coarse removal/addition.
export function diffHistorySequence<T>(before: T[], after: T[], key: (value: T) => string, maxCells = 1000000): { parts: Part<T>[]; coarse: boolean } {
  const parts: Part<T>[] = [];
  const push = (change: Change, values: T[]) => {
    if (!values.length) return;
    const last = parts[parts.length - 1];
    if (last?.change === change) { for (const value of values) last.values.push(value); }
    else parts.push({ change, values: values.slice() });
  };
  let first = 0, oldEnd = before.length, newEnd = after.length;
  const oldKeys = before.map(key), newKeys = after.map(key);
  while (first < oldEnd && first < newEnd && oldKeys[first] === newKeys[first]) first++;
  while (oldEnd > first && newEnd > first && oldKeys[oldEnd - 1] === newKeys[newEnd - 1]) { oldEnd--;newEnd--; }
  push("same", after.slice(0, first));
  const n = oldEnd - first, m = newEnd - first;
  const coarse = n > 0 && m > 0 && n * m > maxCells;
  if (!n || !m || coarse) {
    push("remove", before.slice(first, oldEnd));push("add", after.slice(first, newEnd));
  } else {
    const width = m + 1;
    const cells = new Uint32Array((n + 1) * width);
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) {
      cells[i * width + j] = oldKeys[first + i] === newKeys[first + j]
        ? cells[(i + 1) * width + j + 1] + 1
        : Math.max(cells[(i + 1) * width + j], cells[i * width + j + 1]);
    }
    let i = 0, j = 0;
    while (i < n && j < m) {
      if (oldKeys[first + i] === newKeys[first + j]) { push("same", [after[first + j]]);i++;j++; }
      else if (cells[(i + 1) * width + j] >= cells[i * width + j + 1]) { push("remove", [before[first + i++]]); }
      else push("add", [after[first + j++]]);
    }
    push("remove", before.slice(first + i, oldEnd));push("add", after.slice(first + j, newEnd));
  }
  push("same", after.slice(newEnd));
  return { parts, coarse };
}

function elementKey(element: HTMLElement): string {
  // Offset/sequence attributes are editor coordinates, not note content.
  return JSON.stringify([element.tagName, ...["class", "style", "href", "role", "aria-checked", "data-note-color", "data-note-size", "data-language"].map(name => element.getAttribute(name) || "")]);
}
function snapshotUnits(snapshot: HistorySnapshot, render: HistoryRender, imageUrl: (id: string) => string | null, imageKey: (id: string) => string): Unit[] {
  if (!snapshot.content) return [];
  const root = document.createElement("div");render(root, snapshot.content, imageUrl);
  const units: Unit[] = [], words = new RegExp("\\s+|[\\p{L}\\p{M}\\p{N}_]+|[^\\s]", "gu");
  const blocks = Array.from(root.childNodes);
  for (const child of blocks) {
    const block = child instanceof HTMLElement ? child.cloneNode(false) as HTMLElement : document.createElement("div");
    const blockKey = elementKey(block);
    const walk = (node: Node, marks: HTMLElement[]) => {
      const markKey = marks.map(elementKey).join("|");
      if (node.nodeType === Node.TEXT_NODE) {
        for (const text of (node.textContent || "").match(words) || []) units.push({ text, key: JSON.stringify([blockKey, markKey, "text", text]), marks, markKey, block, blockKey });
      } else if (node instanceof HTMLElement) {
        if (node.classList.contains("note-normal-text")) {
          Array.from(node.childNodes).forEach(item => walk(item, marks));return;
        }
        if (node.tagName === "IMG" || node.tagName === "HR" || node.tagName === "BR" || node.getAttribute("role") === "checkbox" || node.classList.contains("note-markdown-checkbox")) {
          let identity = node.textContent || node.tagName;
          if (node.tagName === "IMG") {
            let id = "";try { id = new URL((node as HTMLImageElement).src).searchParams.get("imageId") || ""; } catch {}
            identity = (id ? imageKey(id.toLowerCase()) : (node as HTMLImageElement).src) + ":" + (node as HTMLImageElement).alt;
          }
          units.push({ atom: node, key: JSON.stringify([blockKey, markKey, elementKey(node), identity]), marks, markKey, block, blockKey });
        } else {
          const next = marks.concat(node.cloneNode(false) as HTMLElement);
          Array.from(node.childNodes).forEach(item => walk(item, next));
        }
      }
    };
    if (child instanceof HTMLElement) {
      // A root <pre> keeps its code/whitespace; line divs remain line divs.
      Array.from(child.childNodes).forEach(node => walk(node, []));
    } else walk(child, []);
    units.push({ end: true, key: JSON.stringify([blockKey, "end"]), marks: [], markKey: "", block, blockKey });
  }
  return units;
}
function appendParts(target: HTMLElement, parts: Part<Unit>[]) {
  let row: HTMLElement | null = null, rowKey = "", lastChange: Change | null = null, changeParent: HTMLElement | null = null;
  let textParent: HTMLElement | null = null, lastMarkKey = "";
  const makeMarks = (parent: HTMLElement, marks: HTMLElement[]) => {
    for (const mark of marks) { const clone = mark.cloneNode(false) as HTMLElement;parent.appendChild(clone);parent = clone; }
    return parent;
  };
  for (const part of parts) for (const unit of part.values) {
    if (!row || rowKey !== unit.blockKey) {
      row = unit.block.cloneNode(false) as HTMLElement;target.appendChild(row);rowKey = unit.blockKey;
      lastChange = null;changeParent = null;textParent = null;
    }
    if (unit.end) {
      if (part.change !== "same" && !row.hasChildNodes()) row.classList.add("note-history-empty-" + part.change);
      row = null;rowKey = "";lastChange = null;changeParent = null;textParent = null;continue;
    }
    if (part.change !== lastChange) {
      changeParent = row;
      if (part.change !== "same") {
        const mark = document.createElement(part.change === "add" ? "ins" : "del");
        mark.title = part.change === "add" ? uiText("noteHistoryDiff.hinzugefugt") : uiText("noteHistoryDiff.entfernt");row.appendChild(mark);changeParent = mark;
      }
      lastChange = part.change;textParent = null;
    }
    if (!textParent || lastMarkKey !== unit.markKey || unit.atom) {
      textParent = makeMarks(changeParent!, unit.marks);lastMarkKey = unit.markKey;
    }
    if (unit.atom) {
      if (unit.atom.tagName === "IMG" && part.change !== "same") {
        const label = document.createElement("span");label.className = "note-history-image-change";
        label.textContent = part.change === "add" ? "+ Bild" : "− Bild";textParent.appendChild(label);
      }
      textParent.appendChild(unit.atom.cloneNode(true));textParent = null;
    } else {
      const last = textParent.lastChild;
      if (last?.nodeType === Node.TEXT_NODE) last.textContent += unit.text || "";
      else textParent.appendChild(document.createTextNode(unit.text || ""));
    }
  }
}
function links(raw: string): string[] {
  try {
    const values: unknown = JSON.parse(raw);
    if (Array.isArray(values)) return values.map(value => typeof value === "string" ? value : value && typeof value.url === "string" ? value.url : "").filter(Boolean);
  } catch {}
  return raw.split(/\r?\n/).map(value => value.trim()).filter(Boolean);
}
function appendLinkChanges(target: HTMLElement, title: string, before: string[], after: string[]): boolean {
  if (!before.length && !after.length) return false;
  const heading = document.createElement("h4");heading.textContent = title;target.appendChild(heading);
  const list = document.createElement("ul");list.className = "note-history-diff-links";target.appendChild(list);
  let changed = false;
  for (const part of diffHistorySequence(before, after, value => value).parts) for (const value of part.values) {
    const row = document.createElement("li");list.appendChild(row);
    const change = part.change === "remove" ? "del" : part.change === "add" ? "ins" : "";
    const label = change ? document.createElement(change) : row;
    label.textContent = value;if (change) { row.appendChild(label);changed = true; }
  }
  return changed;
}
export function renderHistoryComparison(target: HTMLElement, before: HistorySnapshot, after: HistorySnapshot,
  render: HistoryRender, beforeImageUrl: (id: string) => string | null, afterImageUrl: (id: string) => string | null): { changed: boolean; coarse: boolean; sourceChanged: boolean } {
  const imageKey = (snapshot: HistorySnapshot, other: HistorySnapshot) => (id: string) => {
    const a = snapshot.images?.find(image => image.imageId.toLowerCase() === id), b = other.images?.find(image => image.imageId.toLowerCase() === id);
    return id + (a?.hash && b?.hash ? ":" + a.hash : "");
  };
  let changed = false, coarse = false;
  target.replaceChildren();
  if (before.content.length + after.content.length > 250000) {
    // Avoid tokenizing exceptionally large notes. Keep the entire content,
    // mark whole old/new sections, and explicitly label the coarse result.
    if (before.content === after.content) render(target, after.content, afterImageUrl);
    else {
      coarse = true;changed = true;
      for (const [snapshot, tag, imageUrl] of [[before, "del", beforeImageUrl], [after, "ins", afterImageUrl]] as [HistorySnapshot, string, (id: string) => string | null][]) {
        if (!snapshot.content) continue;
        const mark = document.createElement(tag);mark.className = "note-history-whole-change";target.appendChild(mark);
        const body = document.createElement("div");mark.appendChild(body);render(body, snapshot.content, imageUrl);
      }
    }
  } else {
    const result = diffHistorySequence(snapshotUnits(before, render, beforeImageUrl, imageKey(before, after)), snapshotUnits(after, render, afterImageUrl, imageKey(after, before)), unit => unit.key);
    appendParts(target, result.parts);changed = result.parts.some(part => part.change !== "same");coarse = result.coarse;
  }
  changed = appendLinkChanges(target, uiText("noteHistoryDiff.links"), links(before.links), links(after.links)) || changed;
  changed = appendLinkChanges(target, uiText("noteHistoryDiff.dateiverknupfungen"), (before.fileLinks || []).map(file => file.path).sort(), (after.fileLinks || []).map(file => file.path).sort()) || changed;
  return { changed, coarse, sourceChanged: before.content !== after.content || before.links !== after.links };
}
