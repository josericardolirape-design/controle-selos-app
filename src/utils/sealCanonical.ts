import { normalizeArea, normalizeSeal, normalizeText } from "../services/checklistClient";
import type { SeloItem, ServicoSeloItem } from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";

export type SealCanonicalStyle = "pad2" | "strip0";

export const DEFAULT_SEAL_CANONICAL_STYLE: SealCanonicalStyle = "strip0";

/**
 * Padroniza códigos de selos equivalentes (ex.: "a 02", "A02", "A2" -> "A2" no modelo padrão strip0,
 * ou "A02" no modelo pad2).
 */
export function formatCanonicalSealNumber(
  raw: string,
  style: SealCanonicalStyle = DEFAULT_SEAL_CANONICAL_STYLE,
): string {
  const cleaned = String(raw || "")
    .normalize("NFKC")
    .trim()
    .toUpperCase()
    .replace(/\s+/g, "");
  if (!cleaned) return "";

  return cleaned.replace(/\d+/g, (digits) => {
    const num = Number(digits);
    if (!Number.isFinite(num)) return digits;
    if (style === "strip0") {
      return String(num);
    }
    return num < 10 ? `0${num}` : String(num);
  });
}

export function splitSealPrefixAndNumber(
  raw: string,
  style: SealCanonicalStyle = DEFAULT_SEAL_CANONICAL_STYLE,
): {
  concatenado: string;
  colunaI: string;
  colunaJ: string;
} {
  const canonical = formatCanonicalSealNumber(raw, style);
  if (!canonical) {
    return { concatenado: "", colunaI: "", colunaJ: "" };
  }
  const m = canonical.match(/^([^\d-]+[- ]?)(\d.*)$/);
  if (m) {
    return {
      concatenado: canonical,
      colunaI: m[1].trim(),
      colunaJ: m[2].trim(),
    };
  }
  const mAlpha = canonical.match(/^([A-Z]+)(\d+.*)$/);
  if (mAlpha) {
    return {
      concatenado: canonical,
      colunaI: mAlpha[1],
      colunaJ: mAlpha[2],
    };
  }
  return {
    concatenado: canonical,
    colunaI: canonical,
    colunaJ: "",
  };
}

export interface SealDuplicateGroup {
  key: string;
  localizacao: string;
  poligonal: string;
  normalizedSeal: string;
  targetNumero: string;
  primary: SeloItem;
  duplicates: SeloItem[];
  mergedPayload: {
    numero_selo: string;
    data_inicio: string;
    data_fim: string | null;
    status: "em_andamento" | "finalizado";
    pendencia: string;
    laudo_pdf_url: string | null;
  };
  affectedServicosCount: number;
}

export interface SealFormatFixItem {
  selo: SeloItem;
  currentNumero: string;
  targetNumero: string;
  affectedServicosCount: number;
}

export interface SealAuditSummary {
  style: SealCanonicalStyle;
  duplicateGroups: SealDuplicateGroup[];
  formatFixes: SealFormatFixItem[];
  orphanServicosFormatCount: number;
}

function choosePrimarySeal(selos: SeloItem[], style: SealCanonicalStyle): SeloItem {
  return [...selos].sort((a, b) => {
    // 1. Prioriza finalizado
    if (a.status !== b.status) {
      return a.status === "finalizado" ? -1 : 1;
    }
    // 2. Prioriza quem já tem laudo PDF
    const aPdf = Boolean(String(a.laudo_pdf_url || "").trim());
    const bPdf = Boolean(String(b.laudo_pdf_url || "").trim());
    if (aPdf !== bPdf) return aPdf ? -1 : 1;
    // 3. Prioriza quem já está no padrão canônico escolhido
    const aCan = a.numero_selo.trim() === formatCanonicalSealNumber(a.numero_selo, style);
    const bCan = b.numero_selo.trim() === formatCanonicalSealNumber(b.numero_selo, style);
    if (aCan !== bCan) return aCan ? -1 : 1;
    // 4. Data de início mais antiga
    return String(a.data_inicio || "9999").localeCompare(String(b.data_inicio || "9999"));
  })[0];
}

export function auditSealDuplicatesAndFormatting(params: {
  selos: SeloItem[];
  servicos: ServicoSeloItem[];
  style?: SealCanonicalStyle;
}): SealAuditSummary {
  const style = params.style ?? DEFAULT_SEAL_CANONICAL_STYLE;
  const activeSelos = params.selos.filter((s) => !s.deleted_at);

  const servicosByCompositeKey = new Map<string, ServicoSeloItem[]>();
  const servicosBySeloId = new Map<string, ServicoSeloItem[]>();

  for (const row of params.servicos) {
    const polyCore = extractPolyCore(row.poligonalTratada || "") || normalizeText(row.poligonalTratada || "");
    const k = `${normalizeArea(row.localizacaoTratada || row.colunaG || "")}::${polyCore}::${normalizeSeal(row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`)}`;
    const list = servicosByCompositeKey.get(k) || [];
    list.push(row);
    servicosByCompositeKey.set(k, list);

    if (row.selo_id) {
      const byId = servicosBySeloId.get(row.selo_id) || [];
      byId.push(row);
      servicosBySeloId.set(row.selo_id, byId);
    }
  }

  const groupsMap = new Map<string, SeloItem[]>();
  for (const s of activeSelos) {
    const sealKey = normalizeSeal(s.numero_selo);
    if (!sealKey) continue;
    const polyCore = extractPolyCore(s.poligonal || "") || normalizeText(s.poligonal || "");
    const key = `${normalizeArea(s.localizacao)}::${polyCore}::${sealKey}`;
    const arr = groupsMap.get(key) || [];
    arr.push(s);
    groupsMap.set(key, arr);
  }

  const duplicateGroups: SealDuplicateGroup[] = [];
  const formatFixes: SealFormatFixItem[] = [];

  for (const [key, list] of groupsMap.entries()) {
    const sample = list[0];
    const targetNumero = formatCanonicalSealNumber(sample.numero_selo, style);
    const matchedIds = new Set<string>();
    const byComp = servicosByCompositeKey.get(key) || [];
    for (const r of byComp) if (r.id) matchedIds.add(r.id);
    for (const s of list) {
      for (const r of servicosBySeloId.get(s.id) || []) {
        if (r.id) matchedIds.add(r.id);
      }
    }

    if (list.length > 1) {
      const primary = choosePrimarySeal(list, style);
      const duplicates = list.filter((s) => s.id !== primary.id);
      const starts = list.map((s) => s.data_inicio).filter(Boolean).sort();
      const ends = list
        .filter((s) => s.status === "finalizado" && s.data_fim)
        .map((s) => s.data_fim as string)
        .sort();
      const isFinalizado = list.some((s) => s.status === "finalizado" && s.data_fim);
      const pendencias = Array.from(
        new Set(list.map((s) => String(s.pendencia || "").trim()).filter(Boolean)),
      ).join(" · ");
      const laudoUrl =
        list.map((s) => String(s.laudo_pdf_url || "").trim()).find(Boolean) || null;

      duplicateGroups.push({
        key,
        localizacao: primary.localizacao,
        poligonal: primary.poligonal,
        normalizedSeal: normalizeSeal(primary.numero_selo),
        targetNumero,
        primary,
        duplicates,
        mergedPayload: {
          numero_selo: targetNumero,
          data_inicio: starts[0] || primary.data_inicio,
          data_fim: isFinalizado ? ends[ends.length - 1] || primary.data_fim : null,
          status: isFinalizado ? "finalizado" : "em_andamento",
          pendencia: pendencias,
          laudo_pdf_url: laudoUrl,
        },
        affectedServicosCount: matchedIds.size,
      });
    } else if (sample.numero_selo.trim() !== targetNumero || byComp.some((r) => (r.seloConcatenado || "").trim() !== targetNumero)) {
      formatFixes.push({
        selo: sample,
        currentNumero: sample.numero_selo,
        targetNumero,
        affectedServicosCount: matchedIds.size,
      });
    }
  }

  let orphanServicosFormatCount = 0;
  for (const row of params.servicos) {
    const rawSelo = String(row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`).trim();
    if (!rawSelo) continue;
    const can = formatCanonicalSealNumber(rawSelo, style);
    if (can && rawSelo !== can) {
      orphanServicosFormatCount += 1;
    }
  }

  duplicateGroups.sort((a, b) =>
    a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" }) ||
    a.targetNumero.localeCompare(b.targetNumero, "pt-BR", { numeric: true }),
  );
  formatFixes.sort((a, b) =>
    a.selo.localizacao.localeCompare(b.selo.localizacao, "pt-BR", { sensitivity: "base" }) ||
    a.targetNumero.localeCompare(b.targetNumero, "pt-BR", { numeric: true }),
  );

  return {
    style,
    duplicateGroups,
    formatFixes,
    orphanServicosFormatCount,
  };
}
