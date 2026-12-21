export type HeaderStyle = "camelCase" | "snake_case" | "lowercase" | ((header: string) => string);

export function normalizeHeader(header: string, style?: HeaderStyle): string {
  const trimmed = header.trim();
  if (!style) return trimmed;
  if (typeof style === "function") return style(trimmed);

  switch (style) {
    case "lowercase":
      return trimmed.toLowerCase();
    case "snake_case":
      return trimmed
        .replace(/([a-z0-9])([A-Z])/g, "$1_$2")
        .replace(/[^a-zA-Z0-9]+/g, "_")
        .replace(/^_+|_+$/g, "")
        .toLowerCase();
    case "camelCase":
      return trimmed
        .replace(/[^a-zA-Z0-9]+(.)/g, (_, ch: string) => ch.toUpperCase())
        .replace(/^[A-Z]/, (ch) => ch.toLowerCase())
        .replace(/[^a-zA-Z0-9]/g, "");
  }
}

export function applyColumnAliases(
  header: string,
  aliases?: Record<string, string>,
): string {
  if (!aliases) return header;
  return aliases[header] ?? header;
}
