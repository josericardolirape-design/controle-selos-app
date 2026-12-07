import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
} from "../services/checklistClient";
import type { AreaItem, SeloItem } from "../types/checklist";

export type MatchConfidence = "exato" | "alias_salvo" | "sugerido" | "nao_encontrado";

export type SeloReconciliationStatus =
  | "igual_app"
  | "complemento_conclusao"
  | "divergente_app_prevalece"
  | "novo_no_app"
  | "ambiguo_poligonal"
  | "sem_comunidade";

export interface AcompanhamentoRawRow {
  sheetName: string;
  sourceRow: number;
  construtora: string;
  comunidadePlanilha: string;
  comunidadeKey: string;
  selo: string;
  poligonalPlanilha: string;
  dataInicioIso: string | null;
  dataFimIso: string | null;
  statusObraPlanilha: string;
  somenteConclusao: boolean;
}

export interface ComunidadeMappingSuggestion {
  comunidadeKey: string;
  comunidadePlanilha: string;
  construtoraPlanilha: string;
  rowCount: number;
  mappedAreaName: string | null;
  confidence: MatchConfidence;
  score: number;
}

export interface ReconciledAcompanhamentoRow extends AcompanhamentoRawRow {
  rowKey: string;
  mappedAreaName: string | null;
  mappedAreaId: string | null;
  mappedConstrutora: string | null;
  poligonalFinal: string;
  poligonalDivergente: boolean;
  appSelo: SeloItem | null;
  candidateSelos: SeloItem[];
  reconciliationStatus: SeloReconciliationStatus;
  selectedForSync: boolean;
  effectiveDataInicio: string;
  effectiveDataFim: string | null;
  effectiveStatus: "em_andamento" | "finalizado";
}

export interface AcompanhamentoParseResult {
  fileName: string;
  sheetsRead: string[];
  rows: AcompanhamentoRawRow[];
  skippedNoDatesCount: number;
  totalScannedRows: number;
}

const STOPWORDS = new Set([
  "de",
  "da",
  "do",
  "das",
  "dos",
  "e",
  "em",
  "res",
  "residencial",
  "ampliacao",
  "comunidade",
  "lote",
  "nucleo",
]);

function cleanCell(raw: unknown): string {
  if (raw === null || raw === undefined) return "";
  return String(raw).replace(/\s+/g, " ").trim();
}

export function extractPolyCore(value: string): string {
  const norm = normalizeArea(value)
    .replace(/^(?:poligonal|polig|pol|ponto|pt)\s*/i, "")
    .replace(/\s+/g, " ")
    .trim();
  if (!norm) return "";
  return norm.replace(/\b0+(?=\d)/g, "");
}

export function formatOfficialPoligonal(
  rawPoly: string,
  knownPoligonais: string[] = [],
): string {
  const clean = cleanCell(rawPoly);
  const core = extractPolyCore(clean);
  if (core && knownPoligonais.length > 0) {
    const matched = knownPoligonais.find(
      (p) => extractPolyCore(p) === core || normalizeText(p) === normalizeText(clean),
    );
    if (matched) return matched;
  }
  if (!clean) {
    return knownPoligonais[0] || "Poligonal 1";
  }
  if (/^\d+[A-Za-z]?$/.test(clean)) {
    return `Poligonal ${clean}`;
  }
  return clean;
}

export function parseExcelDateToIso(raw: unknown): string | null {
  if (raw === null || raw === undefined || raw === "") return null;
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const y = raw.getUTCFullYear();
    const m = String(raw.getUTCMonth() + 1).padStart(2, "0");
    const d = String(raw.getUTCDate()).padStart(2, "0");
    if (y < 2000 || y > 2100) return null;
    return `${y}-${m}-${d}`;
  }
  if (typeof raw === "number" && Number.isFinite(raw) && raw > 36500 && raw < 80000) {
    const utcMs = Math.round((raw - 25569) * 86400 * 1000);
    const dt = new Date(utcMs);
    if (!Number.isNaN(dt.getTime())) {
      const y = dt.getUTCFullYear();
      const m = String(dt.getUTCMonth() + 1).padStart(2, "0");
      const d = String(dt.getUTCDate()).padStart(2, "0");
      return `${y}-${m}-${d}`;
    }
  }
  const str = cleanCell(raw);
  if (!str) return null;
  const isoMatch = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${String(y)}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    }
  }
  const brMatch = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (brMatch) {
    const d = Number(brMatch[1]);
    const m = Number(brMatch[2]);
    let y = Number(brMatch[3]);
    if (y < 100) y += 2000;
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31 && y >= 2000 && y <= 2100) {
      return `${String(y)}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    }
  }
  return null;
}

export function isR2LoteSheetName(name: string): boolean {
  const norm = normalizeArea(name);
  return /^r2\s*lote\s*\d+/.test(norm);
}

interface AcompanhamentoCols {
  construtora: number;
  comunidade: number;
  selo: number;
  poligonal: number;
  quadra: number;
  unidade: number;
  dataInicio: number;
  dataFim: number;
  statusObra: number;
}

function detectAcompanhamentoHeader(matrix: unknown[][]): {
  dataStartIdx: number;
  cols: AcompanhamentoCols;
} {
  const scanLimit = Math.min(matrix.length, 10);
  const kws = [
    "construtor",
    "comunidade",
    "selo",
    "poligonal",
    "data de inicio",
    "data de conclusao",
    "quadra",
    "unidade",
  ];

  let bestRowIdx = 2;
  let bestScore = -1;
  for (let r = 0; r < scanLimit; r += 1) {
    const row = Array.isArray(matrix[r]) ? matrix[r] : [];
    let score = 0;
    for (const cell of row) {
      const n = normalizeArea(cleanCell(cell));
      if (!n) continue;
      if (kws.some((kw) => n === kw || n.includes(kw))) score += 1;
    }
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  const headerRow = (bestScore >= 3 ? matrix[bestRowIdx] : []) || [];
  const normHeaders = headerRow.map((h) => normalizeArea(cleanCell(h)));

  const findCol = (preds: Array<(h: string) => boolean>, fallback: number): number => {
    for (const pred of preds) {
      const idx = normHeaders.findIndex((h) => h && pred(h));
      if (idx >= 0) return idx;
    }
    return fallback;
  };

  const cols: AcompanhamentoCols = {
    construtora: findCol([(h) => h.includes("construtor")], 1),
    comunidade: findCol([(h) => h.includes("comunidade") || h.includes("localizacao")], 2),
    selo: findCol([(h) => h === "selo" || h.includes("numero selo")], 3),
    poligonal: findCol([(h) => h === "poligonal" || h.includes("poligonal")], 4),
    quadra: findCol([(h) => h === "quadra"], 6),
    unidade: findCol([(h) => h === "unidade"], 7),
    dataInicio: findCol([(h) => h.includes("data de inicio") || h === "inicio"], 12),
    dataFim: findCol([(h) => h.includes("data de conclusao") || h.includes("data fim") || h === "conclusao"], 13),
    statusObra: findCol([(h) => h.includes("status") || h === "finalizada"], 15),
  };

  return {
    dataStartIdx: bestScore >= 3 ? bestRowIdx + 1 : 3,
    cols,
  };
}

export function parseAcompanhamentoRowsFromMatrix(
  matrix: unknown[][],
  sheetName: string,
): {
  rows: AcompanhamentoRawRow[];
  skippedNoDatesCount: number;
  totalScannedRows: number;
} {
  if (!Array.isArray(matrix) || matrix.length === 0) {
    return { rows: [], skippedNoDatesCount: 0, totalScannedRows: 0 };
  }

  const { dataStartIdx, cols } = detectAcompanhamentoHeader(matrix);
  const rows: AcompanhamentoRawRow[] = [];
  let skippedNoDatesCount = 0;
  let totalScannedRows = 0;

  for (let r = dataStartIdx; r < matrix.length; r += 1) {
    const rawRow = Array.isArray(matrix[r]) ? matrix[r] : [];
    if (rawRow.length === 0 || rawRow.every((c) => cleanCell(c) === "")) continue;

    const getCell = (idx: number) => (idx >= 0 && idx < rawRow.length ? rawRow[idx] : "");
    const comunidade = cleanCell(getCell(cols.comunidade));
    let selo = cleanCell(getCell(cols.selo));
    if (!selo) {
      const q = cleanCell(getCell(cols.quadra));
      const u = cleanCell(getCell(cols.unidade));
      if (q || u) selo = `${q}${u}`.trim();
    }
    if (!comunidade || !selo) continue;
    const comNorm = normalizeArea(comunidade);
    if (comNorm === "comunidade" || /^(?:total|subtotal)\b/.test(comNorm)) continue;

    totalScannedRows += 1;

    const dataInicioIso = parseExcelDateToIso(getCell(cols.dataInicio));
    const dataFimIso = parseExcelDateToIso(getCell(cols.dataFim));

    // Regra solicitada: considerar apenas selos com data de início, conclusão ou ambas preenchidas
    if (!dataInicioIso && !dataFimIso) {
      skippedNoDatesCount += 1;
      continue;
    }

    rows.push({
      sheetName,
      sourceRow: r + 1,
      construtora: cleanCell(getCell(cols.construtora)),
      comunidadePlanilha: comunidade,
      comunidadeKey: comNorm,
      selo,
      poligonalPlanilha: cleanCell(getCell(cols.poligonal)),
      dataInicioIso,
      dataFimIso,
      statusObraPlanilha: cleanCell(getCell(cols.statusObra)),
      somenteConclusao: !dataInicioIso && Boolean(dataFimIso),
    });
  }

  return { rows, skippedNoDatesCount, totalScannedRows };
}

export async function parseAcompanhamentoWorkbookFile(
  file: File,
): Promise<AcompanhamentoParseResult> {
  const XLSX = await import("xlsx");
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });

  const targetSheets = workbook.SheetNames.filter(isR2LoteSheetName);
  const sheetsToRead =
    targetSheets.length > 0 ? targetSheets : workbook.SheetNames.slice(0, 1);

  const allRows: AcompanhamentoRawRow[] = [];
  let skippedNoDatesCount = 0;
  let totalScannedRows = 0;

  for (const sheetName of sheetsToRead) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: "",
      raw: true,
    });
    const parsed = parseAcompanhamentoRowsFromMatrix(matrix, sheetName);
    allRows.push(...parsed.rows);
    skippedNoDatesCount += parsed.skippedNoDatesCount;
    totalScannedRows += parsed.totalScannedRows;
  }

  return {
    fileName: file.name,
    sheetsRead: sheetsToRead,
    rows: allRows,
    skippedNoDatesCount,
    totalScannedRows,
  };
}

function tokenizeArea(name: string): string[] {
  return normalizeArea(name)
    .split(" ")
    .filter((t) => t.length >= 2 && !STOPWORDS.has(t));
}

function computeCommunityMatchScore(
  comunidadePlanilha: string,
  construtoraPlanilha: string,
  area: AreaItem,
): number {
  const planNorm = normalizeArea(comunidadePlanilha);
  const areaNorm = normalizeArea(area.nome);
  if (!planNorm || !areaNorm) return 0;
  if (planNorm === areaNorm) return 1;

  const planSegments = comunidadePlanilha
    .split(/[/\-–—|]+/)
    .map((s) => normalizeArea(s))
    .filter((s) => s.length >= 4);

  let bestSegScore = 0;
  for (const seg of [planNorm, ...planSegments]) {
    if (seg === areaNorm) {
      bestSegScore = Math.max(bestSegScore, 0.92);
    } else if (areaNorm.includes(seg) || seg.includes(areaNorm)) {
      const ratio = Math.min(seg.length, areaNorm.length) / Math.max(seg.length, areaNorm.length);
      bestSegScore = Math.max(bestSegScore, 0.68 + ratio * 0.2);
    }
  }

  const tokensPlan = new Set(tokenizeArea(comunidadePlanilha));
  const tokensArea = new Set(tokenizeArea(area.nome));
  let overlap = 0;
  for (const t of tokensPlan) {
    if (tokensArea.has(t)) overlap += 1;
  }
  const unionSize = new Set([...tokensPlan, ...tokensArea]).size;
  const jaccard = unionSize > 0 ? overlap / unionSize : 0;

  let score = Math.max(bestSegScore, jaccard * 0.9);

  const compPlan = normalizeText(construtoraPlanilha);
  const compArea = normalizeText(area.construtora || "");
  if (compPlan && compArea && compPlan === compArea && score >= 0.4) {
    score = Math.min(0.98, score + 0.08);
  }

  return Math.round(score * 100) / 100;
}

export function buildCommunityMappings(params: {
  rows: AcompanhamentoRawRow[];
  areas: AreaItem[];
  savedAliases: Record<string, string>;
}): ComunidadeMappingSuggestion[] {
  const areaByNorm = new Map<string, AreaItem>();
  for (const a of params.areas) {
    areaByNorm.set(normalizeArea(a.nome), a);
  }

  const grouped = new Map<
    string,
    { comunidadePlanilha: string; construtoraPlanilha: string; rowCount: number }
  >();

  for (const row of params.rows) {
    const existing = grouped.get(row.comunidadeKey);
    if (existing) {
      existing.rowCount += 1;
      if (!existing.construtoraPlanilha && row.construtora) {
        existing.construtoraPlanilha = row.construtora;
      }
    } else {
      grouped.set(row.comunidadeKey, {
        comunidadePlanilha: row.comunidadePlanilha,
        construtoraPlanilha: row.construtora,
        rowCount: 1,
      });
    }
  }

  const suggestions: ComunidadeMappingSuggestion[] = [];

  for (const [comunidadeKey, info] of grouped.entries()) {
    const savedTarget = params.savedAliases[comunidadeKey];
    if (savedTarget && areaByNorm.has(normalizeArea(savedTarget))) {
      const matchedArea = areaByNorm.get(normalizeArea(savedTarget))!;
      suggestions.push({
        comunidadeKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: matchedArea.nome,
        confidence: "alias_salvo",
        score: 1,
      });
      continue;
    }

    const exact = areaByNorm.get(comunidadeKey);
    if (exact) {
      suggestions.push({
        comunidadeKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: exact.nome,
        confidence: "exato",
        score: 1,
      });
      continue;
    }

    let bestArea: AreaItem | null = null;
    let bestScore = 0;
    for (const area of params.areas) {
      const s = computeCommunityMatchScore(
        info.comunidadePlanilha,
        info.construtoraPlanilha,
        area,
      );
      if (s > bestScore) {
        bestScore = s;
        bestArea = area;
      }
    }

    if (bestArea && bestScore >= 0.62) {
      suggestions.push({
        comunidadeKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: bestArea.nome,
        confidence: "sugerido",
        score: bestScore,
      });
    } else {
      suggestions.push({
        comunidadeKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: null,
        confidence: "nao_encontrado",
        score: bestScore,
      });
    }
  }

  return suggestions.sort((a, b) => {
    const rank = (c: MatchConfidence) =>
      c === "nao_encontrado" ? 0 : c === "sugerido" ? 1 : 2;
    return (
      rank(a.confidence) - rank(b.confidence) ||
      a.comunidadePlanilha.localeCompare(b.comunidadePlanilha, "pt-BR", { sensitivity: "base" })
    );
  });
}

export function reconcileAcompanhamentoSelos(params: {
  rows: AcompanhamentoRawRow[];
  areas: AreaItem[];
  poligonaisPorArea: Record<string, string[]>;
  selos: SeloItem[];
  communityMappingByKey: Record<string, string | null>;
  polyOverrideByRowKey?: Record<string, string>;
}): ReconciledAcompanhamentoRow[] {
  const areaByNorm = new Map<string, AreaItem>();
  for (const a of params.areas) {
    areaByNorm.set(normalizeArea(a.nome), a);
  }

  const selosByLocAndSeal = new Map<string, SeloItem[]>();
  for (const s of params.selos) {
    if (s.deleted_at) continue;
    const locKey = normalizeArea(s.localizacao);
    const sealKey = normalizeSeal(s.numero_selo);
    if (!locKey || !sealKey) continue;
    const key = `${locKey}::${sealKey}`;
    const list = selosByLocAndSeal.get(key) || [];
    list.push(s);
    selosByLocAndSeal.set(key, list);
  }

  const results: ReconciledAcompanhamentoRow[] = [];

  for (let idx = 0; idx < params.rows.length; idx += 1) {
    const row = params.rows[idx];
    const rowKey = `${row.sheetName}:${row.sourceRow}:${idx}`;
    const mappedNameRaw = params.communityMappingByKey[row.comunidadeKey] ?? null;
    const matchedArea = mappedNameRaw ? areaByNorm.get(normalizeArea(mappedNameRaw)) || null : null;

    if (!matchedArea) {
      const fallbackInicio = row.dataInicioIso || row.dataFimIso || "";
      results.push({
        ...row,
        rowKey,
        mappedAreaName: null,
        mappedAreaId: null,
        mappedConstrutora: null,
        poligonalFinal: formatOfficialPoligonal(row.poligonalPlanilha),
        poligonalDivergente: false,
        appSelo: null,
        candidateSelos: [],
        reconciliationStatus: "sem_comunidade",
        selectedForSync: false,
        effectiveDataInicio: fallbackInicio,
        effectiveDataFim: row.dataFimIso,
        effectiveStatus: row.dataFimIso ? "finalizado" : "em_andamento",
      });
      continue;
    }

    const areaNorm = normalizeArea(matchedArea.nome);
    const sealNorm = normalizeSeal(row.selo);
    const candidates = selosByLocAndSeal.get(`${areaNorm}::${sealNorm}`) || [];
    const knownPolys = params.poligonaisPorArea[areaNorm] || [];
    const planPolyCore = extractPolyCore(row.poligonalPlanilha);
    const manualPoly = params.polyOverrideByRowKey?.[rowKey];

    let appSelo: SeloItem | null = null;
    let ambiguous = false;

    if (manualPoly) {
      appSelo =
        candidates.find((c) => normalizeText(c.poligonal) === normalizeText(manualPoly)) || null;
    } else if (candidates.length === 1) {
      // Regra: mesmo se a poligonal da planilha estiver errada, prevalece a entrada do app
      appSelo = candidates[0];
    } else if (candidates.length > 1) {
      const byPoly = candidates.filter(
        (c) => planPolyCore && extractPolyCore(c.poligonal) === planPolyCore,
      );
      if (byPoly.length === 1) {
        appSelo = byPoly[0];
      } else {
        ambiguous = true;
      }
    }

    if (ambiguous) {
      const fallbackInicio = row.dataInicioIso || row.dataFimIso || "";
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        poligonalFinal: formatOfficialPoligonal(row.poligonalPlanilha, knownPolys),
        poligonalDivergente: true,
        appSelo: null,
        candidateSelos: candidates,
        reconciliationStatus: "ambiguo_poligonal",
        selectedForSync: false,
        effectiveDataInicio: fallbackInicio,
        effectiveDataFim: row.dataFimIso,
        effectiveStatus: row.dataFimIso ? "finalizado" : "em_andamento",
      });
      continue;
    }

    if (!appSelo) {
      const finalPoly = manualPoly || formatOfficialPoligonal(row.poligonalPlanilha, knownPolys);
      const effectiveInicio = row.dataInicioIso || row.dataFimIso || "";
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        poligonalFinal: finalPoly,
        poligonalDivergente: false,
        appSelo: null,
        candidateSelos: [],
        reconciliationStatus: "novo_no_app",
        selectedForSync: Boolean(effectiveInicio),
        effectiveDataInicio: effectiveInicio,
        effectiveDataFim: row.dataFimIso,
        effectiveStatus: row.dataFimIso ? "finalizado" : "em_andamento",
      });
      continue;
    }

    const appPolyCore = extractPolyCore(appSelo.poligonal);
    const poligonalDivergente = Boolean(planPolyCore && appPolyCore && planPolyCore !== appPolyCore);

    const appStatus = appSelo.status;
    const planStatus: "em_andamento" | "finalizado" = row.dataFimIso ? "finalizado" : "em_andamento";

    const sameInicio = !row.dataInicioIso || appSelo.data_inicio === row.dataInicioIso;
    const sameFim = (appSelo.data_fim || null) === (row.dataFimIso || null);

    if (appStatus === planStatus && sameInicio && sameFim) {
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        poligonalFinal: appSelo.poligonal,
        poligonalDivergente,
        appSelo,
        candidateSelos: candidates,
        reconciliationStatus: "igual_app",
        selectedForSync: false,
        effectiveDataInicio: appSelo.data_inicio,
        effectiveDataFim: appSelo.data_fim ?? null,
        effectiveStatus: appSelo.status,
      });
      continue;
    }

    // Caso de complemento seguro: no app ainda está em andamento sem data_fim, mas planilha já traz conclusão
    if (appSelo.status === "em_andamento" && !appSelo.data_fim && row.dataFimIso) {
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        poligonalFinal: appSelo.poligonal,
        poligonalDivergente,
        appSelo,
        candidateSelos: candidates,
        reconciliationStatus: "complemento_conclusao",
        selectedForSync: false, // Fica à escolha explícita do usuário (regra: app prevalece por padrão)
        effectiveDataInicio: appSelo.data_inicio,
        effectiveDataFim: row.dataFimIso,
        effectiveStatus: "finalizado",
      });
      continue;
    }

    // Divergente: entrada do aplicativo prevalece por padrão
    results.push({
      ...row,
      rowKey,
      mappedAreaName: matchedArea.nome,
      mappedAreaId: matchedArea.id,
      mappedConstrutora: matchedArea.construtora,
      poligonalFinal: appSelo.poligonal,
      poligonalDivergente,
      appSelo,
      candidateSelos: candidates,
      reconciliationStatus: "divergente_app_prevalece",
      selectedForSync: false,
      effectiveDataInicio: appSelo.data_inicio,
      effectiveDataFim: appSelo.data_fim ?? null,
      effectiveStatus: appSelo.status,
    });
  }

  return results;
}
