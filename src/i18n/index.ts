import german from "./de.messages.json";
import english from "./en.messages.json";
import dutch from "./nl.messages.json";
import deTemplates from "./de.templates.json";
import enTemplates from "./en.templates.json";
import nlTemplates from "./nl.templates.json";

declare const __MAILNOTES_AGENT_URL__: string;
export type Language = "de" | "en" | "nl";
export let uiLocale = "de-DE";
export let uiLanguage: Language = "de";
const catalogs: Record<Language, Record<string, string>> = { de: german, en: english, nl: dutch };
const templates: Record<Language, Record<string, string>> = { de: deTemplates, en: enTemplates, nl: nlTemplates };
export function uiText(key: keyof typeof german, values: Record<string, string | number> = {}): string {
  return uiTextForLanguage(uiLanguage, key, values);
}
export function uiTextForLanguage(language: string, key: keyof typeof german, values: Record<string, string | number> = {}): string {
  const selected: Language = language === "en" || language === "nl" ? language : "de";
  return (catalogs[selected][key] ?? german[key]).replace(/\{([a-z][a-zA-Z0-9]*)\}/g, (placeholder, name: string) =>
    Object.prototype.hasOwnProperty.call(values, name) ? String(values[name]) : placeholder
  );
}
export function selectLanguage(language: string): void {
  uiLanguage = ["en", "nl"].includes(language) ? language as Language : "de";
  uiLocale = { de: "de-DE", en: "en-GB", nl: "nl-NL" }[uiLanguage];
}
export async function initializeLanguage(): Promise<void> {
  const controller = new AbortController(), timer = setTimeout(() => controller.abort(), 2000);
  try {
    const response = await fetch(__MAILNOTES_AGENT_URL__ + "/language", { signal: controller.signal });
    if (response.ok) { const state = await response.json();selectLanguage(state.language); }
  } catch { /* Older/unavailable agents keep the German fallback. */ }
  finally { clearTimeout(timer); }
}
export function localizeDocument(root: Document = document): void {
  root.documentElement.lang = uiLanguage;
  // Run once before the editor modules load: only static template text exists here.
  const normalize = (value: string) => value.replace(/\s+/g, " ").trim();
  const keys = new Map(Object.entries(deTemplates).map(([key, text]) => [normalize(text), key]));
  const translate = (value: string) => {
    const key = keys.get(normalize(value));if (!key) return value;
    return value.replace(value.trim(), templates[uiLanguage][key] || deTemplates[key]);
  };
  const walker = root.createTreeWalker(root.body, NodeFilter.SHOW_TEXT);
  let node: Node | null;
  while ((node = walker.nextNode())) {
    if (!(node.parentElement?.closest("script,style,textarea,[contenteditable]"))) node.textContent = translate(node.textContent || "");
  }
  for (const element of Array.from(root.querySelectorAll("[title],[aria-label],[placeholder],[alt]"))) {
    for (const attribute of ["title", "aria-label", "placeholder", "alt"]) {
      const value = element.getAttribute(attribute);if (value) element.setAttribute(attribute, translate(value));
    }
  }
}
