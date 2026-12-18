import { normalizeArea } from "../services/checklistClient";
import type { AreaItem } from "../types/checklist";

export function resolveAreaByLocationName(
  locRaw: string,
  areas: AreaItem[],
  areaByKey: Map<string, AreaItem>,
): AreaItem | undefined {
  const locKey = normalizeArea(locRaw);
  if (!locKey) return undefined;

  const exact = areaByKey.get(locKey);
  if (exact) return exact;

  const segments = String(locRaw || "")
    .split(/[/|\-\u2012\u2013\u2014\u2015\u2212]+/)
    .map((s) => s.trim())
    .filter(Boolean);

  for (let i = segments.length - 1; i >= 0; i -= 1) {
    const segKey = normalizeArea(segments[i]);
    if (!segKey) continue;
    const matched = areaByKey.get(segKey);
    if (matched) return matched;
  }

  let bestArea: AreaItem | undefined;
  let bestScore = 0;
  const candidateKeys = [
    ...segments
      .slice()
      .reverse()
      .map((s) => normalizeArea(s))
      .filter((k) => k.length >= 4),
    ...(locKey.length >= 4 ? [locKey] : []),
  ];

  for (const cand of candidateKeys) {
    for (const area of areas) {
      const aNorm = normalizeArea(area.nome);
      if (!aNorm || aNorm.length < 4) continue;
      if (aNorm === cand) return area;
      if (aNorm.includes(cand) || cand.includes(aNorm)) {
        const ratio = Math.min(aNorm.length, cand.length) / Math.max(aNorm.length, cand.length);
        if (ratio >= 0.45 && ratio > bestScore) {
          bestScore = ratio;
          bestArea = area;
        }
      }
    }
  }

  return bestArea;
}
