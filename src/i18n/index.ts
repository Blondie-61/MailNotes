import german from "./de.messages.json";

export const uiLocale = "de-DE";

export function uiText(key: keyof typeof german, values: Record<string, string | number> = {}): string {
  return german[key].replace(/\{([a-z][a-zA-Z0-9]*)\}/g, (placeholder, name: string) =>
    Object.prototype.hasOwnProperty.call(values, name) ? String(values[name]) : placeholder
  );
}
