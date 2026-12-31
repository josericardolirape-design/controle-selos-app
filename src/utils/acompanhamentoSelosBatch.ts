import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
} from "../services/checklistClient";
import type { AreaItem, SeloItem } from "../types/checklist";
import { locationsAliasMatch } from "./excelServicosBatch";

export type MatchConfidence = "exato" | "alias_salvo" | "sugerido" | "nao_encontrado";

export type SeloReconciliationStatus =
  | "igual_app"
  | "complemento_conclusao"
  | "divergente_app_prevalece"
  | "novo_no_app"
  | "sem_poligonal"
  | "ambiguo_poligonal"
  | "sem_comunidade";

export interface AcompanhamentoRawRow {
  sheetName: string;
  sourceRow: number;
  colunaA: string;
  colunaALabel: string;
  construtora: string;
  construtoraKey: string;
  comunidadePlanilha: string;
  comunidadeKey: string;
  pairKey: string;
  selo: string;
  poligonalPlanilha: string;
  dataInicioIso: string | null;
  dataFimIso: string | null;
  statusObraPlanilha: string;
  somenteConclusao: boolean;
}

export interface ComunidadeMappingSuggestion {
  mappingKey: string;
  comunidadeKey: string;
  pairKey: string;
  comunidadePlanilha: string;
  construtoraPlanilha: string;
  colunaAPlanilha: string;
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
  effectiveColunaA: string;
  poligonalFinal: string;
  poligonalDivergente: boolean;
  poligonalDaAreaImplantada?: boolean;
  appSelo: SeloItem | null;
  candidateSelos: SeloItem[];
  reconciliationStatus: SeloReconciliationStatus;
  selectedForSync: boolean;
  effectiveDataInicio: string;
  effectiveDataFim: string | null;
  effectiveStatus: "em_andamento" | "finalizado";
}

export type Rnl2DateField = "data_inicio" | "data_fim";

export interface Rnl2DateReviewItem {
  key: string;
  seloId: string;
  numeroSelo: string;
  areaName: string;
  poligonal: string;
  field: Rnl2DateField;
  currentDate: string;
  proposedDate: string | null;
  sourceDates: string[];
  sourceRows: string[];
  expectedVersion: number;
  conflictingSourceDates: boolean;
}

export interface AcompanhamentoParseResult {
  fileName: string;
  sheetsRead: string[];
  rows: AcompanhamentoRawRow[];
  aIniciarRows: AcompanhamentoRawRow[];
  colunaAByComunidadeKey: Record<string, { value: string; label: string }>;
  colunaAByPairKey: Record<string, { value: string; label: string }>;
  skippedNoDatesCount: number;
  totalScannedRows: number;
}

export interface Rnl2AIniciarConflictItem {
  conflictKey: string;
  sheetName: string;
  sourceRow: number;
  comunidadePlanilha: string;
  construtoraPlanilha: string;
  poligonalPlanilha: string;
  statusObraPlanilha: string;
  mappedAreaName: string;
  mappedAreaId: string;
  appSelo: SeloItem;
  hasFieldProtection: boolean;
  protectionReason: string;
  selectedForCleanup: boolean;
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

const CONSTRUTORA_STOPWORDS = new Set([
  "construtora",
  "engenharia",
  "empreendimentos",
  "obras",
  "ltda",
  "eireli",
  "sa",
  "me",
  "epp",
  "sem",
]);

function normalizeConstrutoraCore(value: string): string {
  return normalizeText(value)
    .split(/\s+/)
    .filter((t) => t && !CONSTRUTORA_STOPWORDS.has(t))
    .join(" ")
    .trim();
}

export function construtorasMatch(a: string, b: string): boolean {
  const fullA = normalizeText(a);
  const fullB = normalizeText(b);
  if (!fullA || !fullB) return false;
  if (fullA === fullB) return true;
  const coreA = normalizeConstrutoraCore(a) || fullA;
  const coreB = normalizeConstrutoraCore(b) || fullB;
  if (coreA === coreB) return true;
  if (coreA.length >= 3 && coreB.includes(coreA)) return true;
  if (coreB.length >= 3 && coreA.includes(coreB)) return true;
  return false;
}

function makePairKey(comunidadeKey: string, construtoraKey: string): string {
  return construtoraKey ? `${comunidadeKey}::${construtoraKey}` : comunidadeKey;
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
  // Nunca inventa ou preenche poligonal no chute quando estiver vazia na planilha
  if (!clean) {
    return "";
  }
  const core = extractPolyCore(clean);
  if (core && knownPoligonais.length > 0) {
    const matched = knownPoligonais.find(
      (p) => extractPolyCore(p) === core || normalizeText(p) === normalizeText(clean),
    );
    if (matched) return matched;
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
  return /^(?:r2|rnl2)\s*(?:lote|setor)\s*\d+/.test(norm);
}

interface AcompanhamentoCols {
  colunaA: number;
  colunaALabel: string;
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

  const colAHeader = cleanCell(headerRow[0]) || "Coluna A";

  const cols: AcompanhamentoCols = {
    colunaA: 0,
    colunaALabel: colAHeader,
    construtora: findCol([(h) => h.includes("construtor")], 1),
    comunidade: findCol([(h) => h.includes("comunidade") || h.includes("localizacao")], 2),
    selo: findCol([(h) => h === "selo" || h.includes("numero selo")], 3),
    poligonal: 4,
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
  aIniciarRows: AcompanhamentoRawRow[];
  colunaAByComunidadeKey: Record<string, { value: string; label: string }>;
  colunaAByPairKey: Record<string, { value: string; label: string }>;
  skippedNoDatesCount: number;
  totalScannedRows: number;
} {
  if (!Array.isArray(matrix) || matrix.length === 0) {
    return {
      rows: [],
      aIniciarRows: [],
      colunaAByComunidadeKey: {},
      colunaAByPairKey: {},
      skippedNoDatesCount: 0,
      totalScannedRows: 0,
    };
  }

  const { dataStartIdx, cols } = detectAcompanhamentoHeader(matrix);
  const rows: AcompanhamentoRawRow[] = [];
  const aIniciarRows: AcompanhamentoRawRow[] = [];
  const colunaAByComunidadeKey: Record<string, { value: string; label: string }> = {};
  const colunaAByPairKey: Record<string, { value: string; label: string }> = {};
  const lastColAByPair = new Map<string, string>();
  const lastColAByComNorm = new Map<string, string>();
  let skippedNoDatesCount = 0;
  let totalScannedRows = 0;

  for (let r = dataStartIdx; r < matrix.length; r += 1) {
    const rawRow = Array.isArray(matrix[r]) ? matrix[r] : [];
    if (rawRow.length === 0 || rawRow.every((c) => cleanCell(c) === "")) continue;

    const getCell = (idx: number) => (idx >= 0 && idx < rawRow.length ? rawRow[idx] : "");
    const rawColA = cleanCell(getCell(cols.colunaA));
    const construtora = cleanCell(getCell(cols.construtora));
    const construtoraKey = normalizeConstrutoraCore(construtora) || normalizeText(construtora);
    const comunidade = cleanCell(getCell(cols.comunidade));
    const comNorm = normalizeArea(comunidade);
    const pairKey = makePairKey(comNorm, construtoraKey);

    if (comunidade && comNorm && comNorm !== "comunidade" && !/^(?:total|subtotal)\b/.test(comNorm)) {
      if (rawColA) {
        lastColAByPair.set(pairKey, rawColA);
        if (!colunaAByPairKey[pairKey]) {
          colunaAByPairKey[pairKey] = { value: rawColA, label: cols.colunaALabel };
        }
        if (!construtoraKey) {
          lastColAByComNorm.set(comNorm, rawColA);
        }
        if (!colunaAByComunidadeKey[comNorm]) {
          colunaAByComunidadeKey[comNorm] = { value: rawColA, label: cols.colunaALabel };
        }
      }
    }

    let selo = cleanCell(getCell(cols.selo));
    if (!selo) {
      const q = cleanCell(getCell(cols.quadra));
      const u = cleanCell(getCell(cols.unidade));
      if (q || u) selo = `${q}${u}`.trim();
    }
    if (!comunidade || !selo) continue;
    if (comNorm === "comunidade" || /^(?:total|subtotal)\b/.test(comNorm)) continue;

    // Lote definido pelo cruzamento de construtora + localização (fallback para localização só se construtora vier vazia)
    const resolvedColA =
      rawColA ||
      lastColAByPair.get(pairKey) ||
      (!construtoraKey ? lastColAByComNorm.get(comNorm) || "" : "");

    totalScannedRows += 1;

    const dataInicioIso = parseExcelDateToIso(getCell(cols.dataInicio));
    const dataFimIso = parseExcelDateToIso(getCell(cols.dataFim));
    const rowObj: AcompanhamentoRawRow = {
      sheetName,
      sourceRow: r + 1,
      colunaA: resolvedColA,
      colunaALabel: cols.colunaALabel,
      construtora,
      construtoraKey,
      comunidadePlanilha: comunidade,
      comunidadeKey: comNorm,
      pairKey,
      selo,
      poligonalPlanilha: cleanCell(getCell(cols.poligonal)),
      dataInicioIso,
      dataFimIso,
      statusObraPlanilha: cleanCell(getCell(cols.statusObra)),
      somenteConclusao: !dataInicioIso && Boolean(dataFimIso),
    };

    // Mantém em `rows` apenas selos com data de início, conclusão ou ambas preenchidas,
    // mas guarda separadamente as linhas "A iniciar" para auditoria de falsos "Em andamento".
    if (!dataInicioIso && !dataFimIso) {
      skippedNoDatesCount += 1;
      aIniciarRows.push(rowObj);
      continue;
    }

    rows.push(rowObj);
  }

  return {
    rows,
    aIniciarRows,
    colunaAByComunidadeKey,
    colunaAByPairKey,
    skippedNoDatesCount,
    totalScannedRows,
  };
}

export function buildAcompanhamentoFromMatrices(
  fileName: string,
  sheetEntries: Array<{ name: string; matrix: unknown[][] }>,
): AcompanhamentoParseResult {
  const targetEntries = sheetEntries.filter((s) => isR2LoteSheetName(s.name));
  const entriesToRead = targetEntries.length > 0 ? targetEntries : sheetEntries.slice(0, 1);

  const allRows: AcompanhamentoRawRow[] = [];
  const allAIniciarRows: AcompanhamentoRawRow[] = [];
  const colunaAByComunidadeKey: Record<string, { value: string; label: string }> = {};
  const colunaAByPairKey: Record<string, { value: string; label: string }> = {};
  let skippedNoDatesCount = 0;
  let totalScannedRows = 0;

  for (const entry of entriesToRead) {
    const parsed = parseAcompanhamentoRowsFromMatrix(entry.matrix, entry.name);
    allRows.push(...parsed.rows);
    allAIniciarRows.push(...parsed.aIniciarRows);
    for (const [k, info] of Object.entries(parsed.colunaAByComunidadeKey)) {
      if (!colunaAByComunidadeKey[k] && info.value) {
        colunaAByComunidadeKey[k] = info;
      }
    }
    for (const [k, info] of Object.entries(parsed.colunaAByPairKey)) {
      if (!colunaAByPairKey[k] && info.value) {
        colunaAByPairKey[k] = info;
      }
    }
    skippedNoDatesCount += parsed.skippedNoDatesCount;
    totalScannedRows += parsed.totalScannedRows;
  }

  return {
    fileName,
    sheetsRead: entriesToRead.map((s) => s.name),
    rows: allRows,
    aIniciarRows: allAIniciarRows,
    colunaAByComunidadeKey,
    colunaAByPairKey,
    skippedNoDatesCount,
    totalScannedRows,
  };
}

export async function parseAcompanhamentoWorkbookBuffer(
  fileName: string,
  data: ArrayBuffer | Uint8Array | string,
  readType: "array" | "base64" = "array",
): Promise<AcompanhamentoParseResult> {
  const XLSX = await import("xlsx");
  const workbook = XLSX.read(data, { type: readType, cellDates: true });

  const targetSheets = workbook.SheetNames.filter(isR2LoteSheetName);
  const sheetsToRead =
    targetSheets.length > 0 ? targetSheets : workbook.SheetNames.slice(0, 1);

  const sheetEntries = sheetsToRead
    .map((sheetName) => {
      const ws = workbook.Sheets[sheetName];
      if (!ws) return null;
      const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
        header: 1,
        defval: "",
        raw: true,
      });
      return { name: sheetName, matrix };
    })
    .filter((entry): entry is { name: string; matrix: unknown[][] } => entry !== null);

  return buildAcompanhamentoFromMatrices(fileName, sheetEntries);
}

export async function parseAcompanhamentoWorkbookFile(
  file: File,
): Promise<AcompanhamentoParseResult> {
  const buffer = await file.arrayBuffer();
  return parseAcompanhamentoWorkbookBuffer(file.name, buffer, "array");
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

  const hasPlanComp = Boolean(normalizeText(construtoraPlanilha));
  const hasAreaComp =
    Boolean(normalizeText(area.construtora || "")) &&
    normalizeText(area.construtora || "") !== "sem construtora";
  const compMatched =
    hasPlanComp && hasAreaComp && construtorasMatch(construtoraPlanilha, area.construtora || "");
  const compMismatched = hasPlanComp && hasAreaComp && !compMatched;

  if (planNorm === areaNorm) {
    return compMismatched ? 0.93 : 1;
  }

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

  if (bestSegScore < 0.85 && locationsAliasMatch(comunidadePlanilha, area.nome)) {
    bestSegScore = Math.max(bestSegScore, 0.88);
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

  if (compMatched && score >= 0.35) {
    score = Math.min(0.99, score + 0.12);
  } else if (compMismatched && score > 0.25) {
    score = Math.max(0.2, score - 0.1);
  }

  return Math.round(score * 100) / 100;
}

export function buildCommunityMappings(params: {
  rows: AcompanhamentoRawRow[];
  areas: AreaItem[];
  savedAliases: Record<string, string>;
  colunaAByComunidadeKey?: Record<string, { value: string; label: string }>;
  colunaAByPairKey?: Record<string, { value: string; label: string }>;
}): ComunidadeMappingSuggestion[] {
  const areaByNorm = new Map<string, AreaItem[]>();
  for (const a of params.areas) {
    const k = normalizeArea(a.nome);
    const list = areaByNorm.get(k) || [];
    list.push(a);
    areaByNorm.set(k, list);
  }

  // Verifica se a mesma comunidade aparece com mais de uma construtora na planilha
  const construtorasByCom = new Map<string, Set<string>>();
  for (const row of params.rows) {
    if (!construtorasByCom.has(row.comunidadeKey)) {
      construtorasByCom.set(row.comunidadeKey, new Set());
    }
    if (row.construtoraKey) {
      construtorasByCom.get(row.comunidadeKey)!.add(row.construtoraKey);
    }
  }

  const grouped = new Map<
    string,
    {
      mappingKey: string;
      comunidadeKey: string;
      pairKey: string;
      comunidadePlanilha: string;
      construtoraPlanilha: string;
      colunaAPlanilha: string;
      rowCount: number;
    }
  >();

  for (const row of params.rows) {
    const distinctComps = construtorasByCom.get(row.comunidadeKey)?.size || 0;
    const mappingKey = distinctComps > 1 ? row.pairKey : row.comunidadeKey;
    const existing = grouped.get(mappingKey);
    const colAFromRow =
      row.colunaA ||
      params.colunaAByPairKey?.[row.pairKey]?.value ||
      (distinctComps <= 1 ? params.colunaAByComunidadeKey?.[row.comunidadeKey]?.value || "" : "");

    if (existing) {
      existing.rowCount += 1;
      if (!existing.construtoraPlanilha && row.construtora) {
        existing.construtoraPlanilha = row.construtora;
      }
      if (!existing.colunaAPlanilha && colAFromRow) {
        existing.colunaAPlanilha = colAFromRow;
      }
    } else {
      grouped.set(mappingKey, {
        mappingKey,
        comunidadeKey: row.comunidadeKey,
        pairKey: row.pairKey,
        comunidadePlanilha: row.comunidadePlanilha,
        construtoraPlanilha: row.construtora,
        colunaAPlanilha: colAFromRow,
        rowCount: 1,
      });
    }
  }

  const suggestions: ComunidadeMappingSuggestion[] = [];

  for (const info of grouped.values()) {
    const savedTarget =
      params.savedAliases[info.mappingKey] ||
      (info.mappingKey === info.comunidadeKey ? params.savedAliases[info.comunidadeKey] : undefined);
    const savedCandidates = savedTarget ? areaByNorm.get(normalizeArea(savedTarget)) || [] : [];
    if (savedCandidates.length > 0) {
      const matchedArea =
        savedCandidates.find((a) => construtorasMatch(info.construtoraPlanilha, a.construtora)) ||
        savedCandidates[0];
      suggestions.push({
        mappingKey: info.mappingKey,
        comunidadeKey: info.comunidadeKey,
        pairKey: info.pairKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        colunaAPlanilha: info.colunaAPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: matchedArea.nome,
        confidence: "alias_salvo",
        score: 1,
      });
      continue;
    }

    const exactCandidates = areaByNorm.get(info.comunidadeKey) || [];
    if (exactCandidates.length > 0) {
      const exactByComp =
        exactCandidates.find((a) => construtorasMatch(info.construtoraPlanilha, a.construtora)) ||
        exactCandidates[0];
      suggestions.push({
        mappingKey: info.mappingKey,
        comunidadeKey: info.comunidadeKey,
        pairKey: info.pairKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        colunaAPlanilha: info.colunaAPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: exactByComp.nome,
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
        mappingKey: info.mappingKey,
        comunidadeKey: info.comunidadeKey,
        pairKey: info.pairKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        colunaAPlanilha: info.colunaAPlanilha,
        rowCount: info.rowCount,
        mappedAreaName: bestArea.nome,
        confidence: "sugerido",
        score: bestScore,
      });
    } else {
      suggestions.push({
        mappingKey: info.mappingKey,
        comunidadeKey: info.comunidadeKey,
        pairKey: info.pairKey,
        comunidadePlanilha: info.comunidadePlanilha,
        construtoraPlanilha: info.construtoraPlanilha,
        colunaAPlanilha: info.colunaAPlanilha,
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
  candidateOverrideByRowKey?: Record<string, string>;
}): ReconciledAcompanhamentoRow[] {
  const areasByNorm = new Map<string, AreaItem[]>();
  for (const a of params.areas) {
    const k = normalizeArea(a.nome);
    const list = areasByNorm.get(k) || [];
    list.push(a);
    areasByNorm.set(k, list);
  }

  const selosByLocAndSeal = new Map<string, SeloItem[]>();
  const polysFromSelosByArea = new Map<string, string[]>();
  for (const s of params.selos) {
    if (s.deleted_at) continue;
    const locKey = normalizeArea(s.localizacao);
    const sealKey = normalizeSeal(s.numero_selo);
    if (!locKey) continue;
    const polyClean = cleanCell(s.poligonal);
    if (polyClean) {
      const listP = polysFromSelosByArea.get(locKey) || [];
      if (!listP.some((p) => normalizeText(p) === normalizeText(polyClean))) {
        listP.push(polyClean);
        polysFromSelosByArea.set(locKey, listP);
      }
    }
    if (!sealKey) continue;
    const key = `${locKey}::${sealKey}`;
    const list = selosByLocAndSeal.get(key) || [];
    list.push(s);
    selosByLocAndSeal.set(key, list);
  }

  const normalizedPolysByArea = new Map<string, string[]>();
  for (const [rawKey, list] of Object.entries(params.poligonaisPorArea || {})) {
    const normK = normalizeArea(rawKey);
    if (!normK || !Array.isArray(list)) continue;
    const prev = normalizedPolysByArea.get(normK) || [];
    for (const p of list) {
      const clean = cleanCell(p);
      if (clean && !prev.some((x) => normalizeText(x) === normalizeText(clean))) {
        prev.push(clean);
      }
    }
    normalizedPolysByArea.set(normK, prev);
  }

  const results: ReconciledAcompanhamentoRow[] = [];

  for (let idx = 0; idx < params.rows.length; idx += 1) {
    const row = params.rows[idx];
    const rowKey = `${row.sheetName}:${row.sourceRow}:${idx}`;
    const mappedNameRaw =
      params.communityMappingByKey[row.pairKey] ??
      params.communityMappingByKey[row.comunidadeKey] ??
      null;
    const areaCandidates = mappedNameRaw ? areasByNorm.get(normalizeArea(mappedNameRaw)) || [] : [];
    const matchedArea =
      areaCandidates.find((a) => construtorasMatch(row.construtora, a.construtora)) ||
      areaCandidates[0] ||
      null;

    if (!matchedArea) {
      const fallbackInicio = row.dataInicioIso || row.dataFimIso || "";
      results.push({
        ...row,
        rowKey,
        mappedAreaName: null,
        mappedAreaId: null,
        mappedConstrutora: null,
        effectiveColunaA: row.colunaA || "",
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
    const knownPolySet = new Map<string, string>();
    for (const p of normalizedPolysByArea.get(areaNorm) || []) {
      const clean = cleanCell(p);
      if (clean && !knownPolySet.has(normalizeText(clean))) {
        knownPolySet.set(normalizeText(clean), clean);
      }
    }
    for (const p of polysFromSelosByArea.get(areaNorm) || []) {
      if (p && !knownPolySet.has(normalizeText(p))) {
        knownPolySet.set(normalizeText(p), p);
      }
    }
    const knownPolys = Array.from(knownPolySet.values());
    const planPolyCore = extractPolyCore(row.poligonalPlanilha);
    const manualPoly = params.polyOverrideByRowKey?.[rowKey];
    const manualCandidateId = params.candidateOverrideByRowKey?.[rowKey];
    const effectiveColunaA = row.colunaA || matchedArea.rnl2_coluna_a || "";

    let appSelo: SeloItem | null = null;
    let ambiguous = false;

    if (manualCandidateId) {
      appSelo = candidates.find((candidate) => candidate.id === manualCandidateId) || null;
      ambiguous = !appSelo;
    } else if (manualPoly) {
      appSelo =
        candidates.find((c) => normalizeText(c.poligonal) === normalizeText(manualPoly)) || null;
    } else if (candidates.length === 1) {
      // Regra: mesmo se a poligonal da planilha estiver vazia/errada, prevalece a entrada única do app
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
        effectiveColunaA,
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
      let finalPoly = manualPoly
        ? formatOfficialPoligonal(manualPoly, knownPolys) || manualPoly
        : formatOfficialPoligonal(row.poligonalPlanilha, knownPolys);
      let poligonalDaAreaImplantada = false;

      // Quando a poligonal vem vazia na RNL2, a localização associada traz sua única poligonal já implantada (se houver exatamente 1)
      if (!finalPoly && !manualPoly && knownPolys.length === 1) {
        finalPoly = knownPolys[0];
        poligonalDaAreaImplantada = true;
      }

      const effectiveInicio = row.dataInicioIso || row.dataFimIso || "";

      // Área sem poligonal definida (0 ou múltiplas no app e vazia na RNL2) nunca recebe poligonal "no chute"
      if (!finalPoly) {
        results.push({
          ...row,
          rowKey,
          mappedAreaName: matchedArea.nome,
          mappedAreaId: matchedArea.id,
          mappedConstrutora: matchedArea.construtora,
          effectiveColunaA,
          poligonalFinal: "",
          poligonalDivergente: false,
          appSelo: null,
          candidateSelos: [],
          reconciliationStatus: "sem_poligonal",
          selectedForSync: false,
          effectiveDataInicio: effectiveInicio,
          effectiveDataFim: row.dataFimIso,
          effectiveStatus: row.dataFimIso ? "finalizado" : "em_andamento",
        });
        continue;
      }

      // Modo RNL2 apenas referência: novos no app vêm DESMARCADOS para aprovação manual do administrador
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        effectiveColunaA,
        poligonalFinal: finalPoly,
        poligonalDivergente: false,
        poligonalDaAreaImplantada,
        appSelo: null,
        candidateSelos: [],
        reconciliationStatus: "novo_no_app",
        selectedForSync: false,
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

    if (appStatus === planStatus && sameInicio && sameFim && Boolean(appSelo.data_inicio)) {
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        effectiveColunaA,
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

    // Complemento seguro: completa apenas datas vazias no aplicativo (nunca sobrescreve datas existentes)
    const missingInicioInApp = !appSelo.data_inicio && Boolean(row.dataInicioIso);
    const missingFimInApp =
      appSelo.status === "em_andamento" && !appSelo.data_fim && Boolean(row.dataFimIso);

    if (missingInicioInApp || missingFimInApp) {
      const nextInicio = appSelo.data_inicio || row.dataInicioIso || "";
      const nextFim = appSelo.data_fim || row.dataFimIso || null;
      results.push({
        ...row,
        rowKey,
        mappedAreaName: matchedArea.nome,
        mappedAreaId: matchedArea.id,
        mappedConstrutora: matchedArea.construtora,
        effectiveColunaA,
        poligonalFinal: appSelo.poligonal,
        poligonalDivergente,
        appSelo,
        candidateSelos: candidates,
        reconciliationStatus: "complemento_conclusao",
        selectedForSync: false, // Fica à escolha explícita do usuário (regra: app prevalece por padrão)
        effectiveDataInicio: nextInicio,
        effectiveDataFim: nextFim,
        effectiveStatus: nextFim ? "finalizado" : "em_andamento",
      });
      continue;
    }

    // Divergente: entrada do aplicativo prevalece sempre
    results.push({
      ...row,
      rowKey,
      mappedAreaName: matchedArea.nome,
      mappedAreaId: matchedArea.id,
      mappedConstrutora: matchedArea.construtora,
      effectiveColunaA,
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

export function buildRnl2DateReview(
  rows: ReconciledAcompanhamentoRow[],
): Rnl2DateReviewItem[] {
  const grouped = new Map<
    string,
    {
      selo: SeloItem;
      areaName: string;
      field: Rnl2DateField;
      currentDate: string;
      sourceDates: Set<string>;
      sourceRows: Set<string>;
    }
  >();

  for (const row of rows) {
    const selo = row.appSelo;
    if (!selo || !row.mappedAreaId || !row.mappedAreaName || row.poligonalDivergente) continue;

    for (const [field, sourceDate] of [
      ["data_inicio", row.dataInicioIso],
      ["data_fim", row.dataFimIso],
    ] as const) {
      if (!sourceDate) continue;
      const key = `${selo.id}:${field}`;
      const currentDate = String(selo[field] || "").slice(0, 10);
      const entry = grouped.get(key) || {
        selo,
        areaName: row.mappedAreaName,
        field,
        currentDate,
        sourceDates: new Set<string>(),
        sourceRows: new Set<string>(),
      };
      entry.sourceDates.add(sourceDate);
      entry.sourceRows.add(`${row.sheetName} · L${row.sourceRow}`);
      grouped.set(key, entry);
    }
  }

  const review: Rnl2DateReviewItem[] = [];
  for (const [groupKey, entry] of grouped) {
    const sourceDates = Array.from(entry.sourceDates).sort();
    const conflictingSourceDates = sourceDates.length > 1;
    const proposedDate = conflictingSourceDates ? null : sourceDates[0] || null;
    if (!conflictingSourceDates && proposedDate === entry.currentDate) continue;

    review.push({
      key: `${groupKey}:${sourceDates.join(",")}`,
      seloId: entry.selo.id,
      numeroSelo: entry.selo.numero_selo,
      areaName: entry.areaName,
      poligonal: entry.selo.poligonal,
      field: entry.field,
      currentDate: entry.currentDate,
      proposedDate,
      sourceDates,
      sourceRows: Array.from(entry.sourceRows),
      expectedVersion: entry.selo.version ?? 1,
      conflictingSourceDates,
    });
  }

  return review.sort(
    (a, b) =>
      a.areaName.localeCompare(b.areaName, "pt-BR") ||
      a.numeroSelo.localeCompare(b.numeroSelo, "pt-BR", { numeric: true }) ||
      a.field.localeCompare(b.field),
  );
}

export function findRnl2AIniciarConflicts(params: {
  aIniciarRows: AcompanhamentoRawRow[];
  areas: AreaItem[];
  selos: SeloItem[];
  communityMappingByKey?: Record<string, string | null>;
  protectedSeloIds?: Set<string>;
}): Rnl2AIniciarConflictItem[] {
  const {
    aIniciarRows,
    areas,
    selos,
    communityMappingByKey = {},
    protectedSeloIds = new Set<string>(),
  } = params;
  if (!aIniciarRows || aIniciarRows.length === 0) return [];

  const areasByNorm = new Map<string, AreaItem[]>();
  for (const a of areas) {
    const k = normalizeArea(a.nome);
    const list = areasByNorm.get(k) || [];
    list.push(a);
    areasByNorm.set(k, list);
  }

  const selosByLocAndSeal = new Map<string, SeloItem[]>();
  for (const s of selos) {
    if (s.deleted_at) continue;
    if (s.status !== "em_andamento" || Boolean(s.data_fim)) continue;
    const locKey = normalizeArea(s.localizacao);
    const sealKey = normalizeSeal(s.numero_selo);
    if (!locKey || !sealKey) continue;
    const key = `${locKey}::${sealKey}`;
    const list = selosByLocAndSeal.get(key) || [];
    list.push(s);
    selosByLocAndSeal.set(key, list);
  }

  const resolveAreaForRow = (row: AcompanhamentoRawRow): AreaItem | null => {
    const mappedName =
      communityMappingByKey[row.pairKey] ?? communityMappingByKey[row.comunidadeKey];
    if (mappedName === null) return null;
    if (mappedName) {
      const exact = areasByNorm.get(normalizeArea(mappedName)) || [];
      return (
        exact.find((a) => construtorasMatch(row.construtora, a.construtora)) || exact[0] || null
      );
    }

    const exact = areasByNorm.get(row.comunidadeKey) || [];
    if (exact.length > 0) {
      return (
        exact.find((a) => construtorasMatch(row.construtora, a.construtora)) || exact[0]
      );
    }

    let bestArea: AreaItem | null = null;
    let bestScore = 0;
    for (const a of areas) {
      const score = computeCommunityMatchScore(row.comunidadePlanilha, row.construtora, a);
      if (score > bestScore) {
        bestScore = score;
        bestArea = a;
      }
    }
    return bestArea && bestScore >= 0.62 ? bestArea : null;
  };

  const seenSeloIds = new Set<string>();
  const conflicts: Rnl2AIniciarConflictItem[] = [];

  for (let idx = 0; idx < aIniciarRows.length; idx += 1) {
    const row = aIniciarRows[idx];
    const matchedArea = resolveAreaForRow(row);
    if (!matchedArea) continue;

    const areaNorm = normalizeArea(matchedArea.nome);
    const sealNorm = normalizeSeal(row.selo);
    const candidates = (selosByLocAndSeal.get(`${areaNorm}::${sealNorm}`) || []).filter(
      (s) => !seenSeloIds.has(s.id),
    );
    if (candidates.length === 0) continue;

    const planPolyCore = extractPolyCore(row.poligonalPlanilha);
    const matchedSelo =
      (planPolyCore
        ? candidates.find((c) => extractPolyCore(c.poligonal) === planPolyCore)
        : undefined) || (candidates.length === 1 ? candidates[0] : null);

    if (!matchedSelo) continue;
    seenSeloIds.add(matchedSelo.id);

    const reasons: string[] = [];
    if (matchedSelo.legacy_id) reasons.push("Legado (planilha)");
    if (String(matchedSelo.pendencia || "").trim()) reasons.push("Com pendência");
    if (protectedSeloIds.has(matchedSelo.id)) reasons.push("Registro de campo");

    const hasFieldProtection = reasons.length > 0;
    conflicts.push({
      conflictKey: `${row.sheetName}:${row.sourceRow}:${matchedSelo.id}:${idx}`,
      sheetName: row.sheetName,
      sourceRow: row.sourceRow,
      comunidadePlanilha: row.comunidadePlanilha,
      construtoraPlanilha: row.construtora,
      poligonalPlanilha: row.poligonalPlanilha,
      statusObraPlanilha: row.statusObraPlanilha || "A iniciar",
      mappedAreaName: matchedArea.nome,
      mappedAreaId: matchedArea.id,
      appSelo: matchedSelo,
      hasFieldProtection,
      protectionReason: reasons.join(" · "),
      selectedForCleanup: !hasFieldProtection,
    });
  }

  return conflicts.sort((a, b) => {
    if (a.hasFieldProtection !== b.hasFieldProtection) {
      return a.hasFieldProtection ? 1 : -1;
    }
    const byArea = a.mappedAreaName.localeCompare(b.mappedAreaName, "pt-BR", {
      sensitivity: "base",
    });
    if (byArea !== 0) return byArea;
    return a.appSelo.numero_selo.localeCompare(b.appSelo.numero_selo, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
  });
}
