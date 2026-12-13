import { uiText } from "../i18n";
export const stickyColors = [
  { id: "white", name: uiText("stickyPalette.weiss"), hex: "#ffffff" },
  { id: "cream", name: uiText("stickyPalette.cremegelb"), hex: "#fff8d9" },
  { id: "gray", name: uiText("stickyPalette.hellgrau"), hex: "#f2f3f5" },
  { id: "mint", name: uiText("stickyPalette.mint"), hex: "#edf7ef" },
  { id: "blue", name: uiText("stickyPalette.himmelblau"), hex: "#edf4fc" },
  { id: "lavender", name: uiText("stickyPalette.lavendel"), hex: "#f3eefb" },
  { id: "rose", name: uiText("stickyPalette.rose"), hex: "#fceff2" },
  { id: "apricot", name: uiText("stickyPalette.apricot"), hex: "#fff1e5" }
];
export function applyStickyColor(id: string) {
  const color = stickyColors.find(color => color.id === id) || stickyColors[0];
  document.documentElement.style.setProperty("--sticky-background", color.hex);
  return color.id;
}
