import { BrandVariants, createLightTheme, Theme } from "@fluentui/react-components";

// Vert BNP Paribas (#00965E) comme key color. Rampe générée avec le Fluent UI
// Theme Designer ; régénérer ici si la couleur de marque évolue.
export const bnpBrand: BrandVariants = {
  10: "#020403",
  20: "#101F18",
  30: "#123528",
  40: "#134534",
  50: "#135640",
  60: "#12684D",
  70: "#0F7A5A",
  80: "#00965e",
  90: "#33A87D",
  100: "#57B892",
  110: "#75C6A6",
  120: "#92D4BB",
  130: "#AFE1CF",
  140: "#CCEEE4",
  150: "#E5F7F0",
  160: "#F3FBF8",
};

/** Thème clair corporate. Un seul thème (mode clair uniquement). */
export const bnpLightTheme: Theme = createLightTheme(bnpBrand);
