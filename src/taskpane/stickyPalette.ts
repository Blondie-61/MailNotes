export const stickyColors = [
  { id: "white", name: "Weiß", hex: "#ffffff" },
  { id: "cream", name: "Cremegelb", hex: "#fff8d9" },
  { id: "gray", name: "Hellgrau", hex: "#f2f3f5" },
  { id: "mint", name: "Mint", hex: "#edf7ef" },
  { id: "blue", name: "Himmelblau", hex: "#edf4fc" },
  { id: "lavender", name: "Lavendel", hex: "#f3eefb" },
  { id: "rose", name: "Rosé", hex: "#fceff2" },
  { id: "apricot", name: "Apricot", hex: "#fff1e5" }
];
export function applyStickyColor(id: string) {
  const color = stickyColors.find(color => color.id === id) || stickyColors[0];
  document.documentElement.style.setProperty("--sticky-background", color.hex);
  return color.id;
}
