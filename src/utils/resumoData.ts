import { normalizeArea } from "../services/checklistClient";

export interface GroupedSealsLocationBlock<T> {
  localizacao: string;
  items: T[];
}

export function groupSealsByLocationAlpha<
  T extends { localizacao: string; poligonal: string; numero_selo: string },
>(items: T[]): GroupedSealsLocationBlock<T>[] {
  const byKey = new Map<string, GroupedSealsLocationBlock<T>>();
  for (const item of items) {
    const rawLoc = String(item.localizacao || "").trim() || "Sem localização";
    const key = normalizeArea(rawLoc) || rawLoc.toLowerCase();
    let group = byKey.get(key);
    if (!group) {
      group = { localizacao: rawLoc, items: [] };
      byKey.set(key, group);
    }
    group.items.push(item);
  }

  return Array.from(byKey.values())
    .sort((a, b) =>
      a.localizacao.localeCompare(b.localizacao, "pt-BR", {
        sensitivity: "base",
        numeric: true,
      }),
    )
    .map((group) => ({
      localizacao: group.localizacao,
      items: [...group.items].sort(
        (a, b) =>
          String(a.numero_selo || "").localeCompare(String(b.numero_selo || ""), "pt-BR", {
            numeric: true,
            sensitivity: "base",
          }) ||
          String(a.poligonal || "").localeCompare(String(b.poligonal || ""), "pt-BR", {
            numeric: true,
            sensitivity: "base",
          }),
      ),
    }));
}
