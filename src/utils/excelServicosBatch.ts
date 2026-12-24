import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
} from "../services/checklistClient";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
import {
  compareExcelFileVariants,
  extractExcelFileNamesFromLog,
  parseDocumentFilenameMetadata,
  parseExcelFileVariant,
} from "./documentFilenameParser";

export interface ExcelVersionConflict {
  scope: "lote" | "banco";
  keptFile: string;
  blockedFiles: string[];
  blockedRowCount: number;
  cpfDigits?: string;
  selo?: string;
  reason: string;
}

export type DuplicateStatus = "novo" | "duplicado_banco" | "duplicado_lote";

export interface ExcelParsedServicoRow {
  sourceFile: string;
  sourceRow: number;
  laudo: string;
  dataVisita: string;
  titular: string;
  cpf: string;
  municipio: string;
  nucleo: string;
  colunaG: string;
  poligonalTratada: string;
  localizacaoTratada: string;
  setor: string;
  quadra: string;
  unidade: string;
  seloConcatenado: string;
  lote: string;
  itemNumero: string;
  tipoServico: string;
  codigoSinapi: string;
  servico: string;
  unidadeMedida: string;
  quantidade: number;
  precoUnitario: number;
  valorTotal: number;
  adicao: number;
  supressao: number;
  saldo: number;
  valorFinal: number;
  valorOriginal?: number;
  valorFinalColunaW?: number | null;
  logAlteracao: string;
  baseKey: string;
  fileOccurrenceIndex: number;
  importHash: string;
  duplicateStatus: DuplicateStatus;
  duplicateReason?: string;
}

export interface ParsedExcelFileError {
  fileName: string;
  message: string;
}

export interface ExcelBatchParseResult {
  rows: ExcelParsedServicoRow[];
  filesProcessed: number;
  filesWithRows: number;
  errors: ParsedExcelFileError[];
}

export interface ExistingServicoFingerprintSource {
  id?: string;
  selo_id?: string | null;
  legacy_row_number?: number | null;
  localizacao_tratada?: string | null;
  poligonal_tratada?: string | null;
  selo_concatenado?: string | null;
  coluna_i?: string | null;
  coluna_j?: string | null;
  proprietario_coluna?: string | null;
  col_m_valor?: string | null;
  col_o_valor?: string | null;
  col_p_titulo?: string | null;
  col_p_valor?: string | null;
  col_q_titulo?: string | null;
  col_q_valor?: string | null;
  col_w_valor?: string | null;
  valor_final?: number | null;
  valor_original?: number | null;
  col_s_valor?: string | null;
  preco_unitario?: number | null;
  adicao?: number | null;
  supressao?: number | null;
  data_registro?: string | null;
  log_registro?: string | null;
  laudo?: string | null;
  item_numero?: string | null;
  codigo_sinapi?: string | null;
  import_hash?: string | null;
  version?: number | null;
}

export interface ClassifyBatchOptions {
  /** Quando true (padrão de prioridade Excel), ignora linhas vindas da Planilha Google (legacy_row_number > 0). */
  ignoreLegacySheetRows?: boolean;
  /** Quando true, permite substituir também envios anteriores do Excel para os mesmos selos deste upload. */
  replaceExistingExcelOnUploadedSeals?: boolean;
  /** Lista de áreas oficiais cadastradas para unificar aliases (ex.: "Alto da bica" -> "Alto da bica - Passarinho"). */
  knownAreaNames?: string[];
  /** IDs de selos correspondentes aos arquivos enviados (paridade com syncVerifiedExcelRowsToSupabase). */
  uploadedSeloIds?: Set<string>;
}

export function normalizeLocationFuzzyRoman(locNorm: string): string {
  return locNorm
    .replace(/^\d+\s+/, "")
    .replace(/\biii\b/g, "3")
    .replace(/\bii\b/g, "2")
    .replace(/\biv\b/g, "4")
    .replace(/\bi\b/g, "1")
    .trim();
}

const AREA_STOPWORDS = new Set([
  "de",
  "da",
  "do",
  "das",
  "dos",
  "e",
  "em",
  "na",
  "no",
  "a",
  "o",
]);

export function normalizeAreaAliasTokens(locRaw: string): string {
  const norm = normalizeLocationFuzzyRoman(normalizeArea(locRaw));
  if (!norm) return "";
  return norm
    .split(/\s+/)
    .map((tok) => {
      if (tok === "comunidade") return "favela";
      if (tok === "jenipapo") return "genipapo";
      if (tok === "av") return "avenida";
      if (tok === "r") return "rua";
      return tok;
    })
    .filter((tok) => tok && !AREA_STOPWORDS.has(tok))
    .join(" ")
    .trim();
}

export function locationsAliasMatch(locA: string, locB: string): boolean {
  const normA = normalizeArea(locA);
  const normB = normalizeArea(locB);
  if (!normA || !normB) return false;
  if (normA === normB) return true;
  const fuzzyA = normalizeLocationFuzzyRoman(normA);
  const fuzzyB = normalizeLocationFuzzyRoman(normB);
  if (fuzzyA && fuzzyB && fuzzyA === fuzzyB) return true;

  const aliasA = normalizeAreaAliasTokens(locA);
  const aliasB = normalizeAreaAliasTokens(locB);
  if (!aliasA || !aliasB) return false;
  if (aliasA === aliasB) return true;

  const numsA = (aliasA.match(/\b\d+\b/g) || []).map((n) => n.replace(/^0+(?=\d)/, ""));
  const numsB = (aliasB.match(/\b\d+\b/g) || []).map((n) => n.replace(/^0+(?=\d)/, ""));
  if (numsA.join(",") !== numsB.join(",")) {
    return false;
  }

  if (
    aliasA.length >= 5 &&
    aliasB.length >= 5 &&
    (aliasA.includes(aliasB) || aliasB.includes(aliasA))
  ) {
    const ratio =
      Math.min(aliasA.length, aliasB.length) / Math.max(aliasA.length, aliasB.length);
    if (ratio >= 0.45) return true;
  }
  return false;
}

export function resolveCanonicalAreaName(
  locRaw: string,
  knownAreaNames?: string[],
): string {
  const trimmed = String(locRaw || "").replace(/\s+/g, " ").trim();
  if (!trimmed || !knownAreaNames || knownAreaNames.length === 0) return trimmed;

  const knownMap = new Map<string, string>();
  const knownFuzzyMap = new Map<string, string>();
  const knownAliasMap = new Map<string, string>();
  for (const name of knownAreaNames) {
    const norm = normalizeArea(name);
    if (norm && !knownMap.has(norm)) knownMap.set(norm, name);
    const fuzzy = normalizeLocationFuzzyRoman(norm);
    if (fuzzy && !knownFuzzyMap.has(fuzzy)) knownFuzzyMap.set(fuzzy, name);
    const alias = normalizeAreaAliasTokens(name);
    if (alias && !knownAliasMap.has(alias)) knownAliasMap.set(alias, name);
  }

  const locKey = normalizeArea(trimmed);
  if (!locKey) return trimmed;
  const exact = knownMap.get(locKey);
  if (exact) return exact;
  const exactFuzzy = knownFuzzyMap.get(normalizeLocationFuzzyRoman(locKey));
  if (exactFuzzy) return exactFuzzy;
  const exactAlias = knownAliasMap.get(normalizeAreaAliasTokens(trimmed));
  if (exactAlias) return exactAlias;

  const fullAlias = normalizeAreaAliasTokens(trimmed);
  if (fullAlias.length >= 5) {
    const fullNums = fullAlias.match(/\b\d+\b/g) || [];
    let bestFullMatch: string | undefined;
    let bestFullScore = 0;
    for (const areaName of knownAreaNames) {
      const aAlias = normalizeAreaAliasTokens(areaName);
      if (!aAlias || aAlias.length < 5) continue;
      const aNums = aAlias.match(/\b\d+\b/g) || [];
      if (fullNums.length > 0 && aNums.length > 0 && fullNums[0] !== aNums[0]) {
        continue;
      }
      if (aAlias.includes(fullAlias) || fullAlias.includes(aAlias)) {
        const ratio =
          Math.min(aAlias.length, fullAlias.length) /
          Math.max(aAlias.length, fullAlias.length);
        if (ratio >= 0.45 && ratio > bestFullScore) {
          bestFullScore = ratio;
          bestFullMatch = areaName;
        }
      }
    }
    if (bestFullMatch) return bestFullMatch;
  }

  const segments = trimmed
    .split(/[/|\-\u2012\u2013\u2014\u2015\u2212]+/)
    .map((s) => s.trim())
    .filter(Boolean);

  for (let i = segments.length - 1; i >= 0; i -= 1) {
    const segKey = normalizeArea(segments[i]);
    if (!segKey) continue;
    const matched =
      knownMap.get(segKey) ||
      knownFuzzyMap.get(normalizeLocationFuzzyRoman(segKey)) ||
      knownAliasMap.get(normalizeAreaAliasTokens(segments[i]));
    if (matched) return matched;
  }

  let bestName: string | undefined;
  let bestScore = 0;
  const candidateKeys = segments
    .slice()
    .reverse()
    .map((s) => normalizeAreaAliasTokens(s))
    .filter((k) => k.length >= 4);

  for (const cand of candidateKeys) {
    const candNums = cand.match(/\b\d+\b/g) || [];
    for (const areaName of knownAreaNames) {
      const aNorm = normalizeAreaAliasTokens(areaName);
      if (!aNorm || aNorm.length < 4) continue;
      if (aNorm === cand) return areaName;
      const aNums = aNorm.match(/\b\d+\b/g) || [];
      if (candNums.length > 0 && aNums.length > 0 && candNums[0] !== aNums[0]) {
        continue;
      }
      if (aNorm.includes(cand) || cand.includes(aNorm)) {
        const ratio = Math.min(aNorm.length, cand.length) / Math.max(aNorm.length, cand.length);
        if (ratio >= 0.45 && ratio > bestScore) {
          bestScore = ratio;
          bestName = areaName;
        }
      }
    }
  }

  return bestName || trimmed;
}

export function buildExcelSealMatchKey(
  localizacao: string,
  poligonal: string,
  selo: string,
  knownAreaNames?: string[],
): string {
  const canonicalLoc = resolveCanonicalAreaName(localizacao, knownAreaNames);
  const polyCore = extractPolyCore(poligonal) || normalizeText(poligonal);
  return `${normalizeArea(canonicalLoc)}::${polyCore}::${normalizeSeal(selo)}`;
}

export function isLegacySheetSource(row: { legacy_row_number?: number | null }): boolean {
  return Number(row.legacy_row_number ?? 0) > 0;
}

export function isAppAddedSource(row: {
  proprietario_coluna?: string | null;
  log_registro?: string | null;
}): boolean {
  const prop = String(row.proprietario_coluna || "").trim().toUpperCase();
  const log = String(row.log_registro || "");
  return prop === "APP" || /servi[cç]o inclu[ií]do no app/i.test(log);
}

export const SERVICOS_SELOS_HEADERS = [
  "Laudo",
  "Data visita",
  "Titular",
  "CPF",
  "Município",
  "Núcleo",
  "Poligonal",
  "Setor",
  "Quadra",
  "Unidade",
  "Lote",
  "Item",
  "Tipo de serviço",
  "Código SINAPI",
  "Serviço",
  "Unidade medida",
  "Quantidade",
  "Preço unitário",
  "Valor total",
  "Adição",
  "Supressão",
  "Saldo",
  "Valor final",
  "Log alteração",
] as const;

export function round2(val: number): number {
  return Math.round((Number.isFinite(val) ? val : 0) * 100) / 100;
}

export function round3(val: number): number {
  return Math.round((Number.isFinite(val) ? val : 0) * 1000) / 1000;
}

export function round4(val: number): number {
  return Math.round((Number.isFinite(val) ? val : 0) * 10000) / 10000;
}

export function formatNumberBR(val: number, maxDecimals = 2): string {
  return new Intl.NumberFormat("pt-BR", {
    minimumFractionDigits: Number.isInteger(val) ? 0 : Math.min(2, maxDecimals),
    maximumFractionDigits: maxDecimals,
  }).format(Number.isFinite(val) ? val : 0);
}

export function parseFlexibleExcelNumber(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === "number") {
    return Number.isFinite(raw) ? raw : null;
  }
  const str = String(raw).replace(/R\$/gi, "").replace(/\s+/g, "").trim();
  if (!str || str === "—" || str === "-") return null;

  let cleaned = str;
  const hasComma = cleaned.includes(",");
  const hasDot = cleaned.includes(".");
  if (hasComma && hasDot) {
    if (cleaned.lastIndexOf(",") > cleaned.lastIndexOf(".")) {
      cleaned = cleaned.replace(/\./g, "").replace(",", ".");
    } else {
      cleaned = cleaned.replace(/,/g, "");
    }
  } else if (hasComma) {
    cleaned = cleaned.replace(",", ".");
  } else if (hasDot) {
    const parts = cleaned.split(".");
    if (parts.length > 2) {
      cleaned = cleaned.replace(/\./g, "");
    }
  }

  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : null;
}

function formatExcelCellDate(raw: unknown): string {
  if (raw === null || raw === undefined || raw === "") return "";
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const d = String(raw.getUTCDate()).padStart(2, "0");
    const m = String(raw.getUTCMonth() + 1).padStart(2, "0");
    const y = raw.getUTCFullYear();
    return `${d}/${m}/${y}`;
  }
  if (typeof raw === "number" && Number.isFinite(raw) && raw > 25000 && raw < 80000) {
    // Excel serial date (days since 1899-12-30)
    const utcMs = Math.round((raw - 25569) * 86400 * 1000);
    const dt = new Date(utcMs);
    if (!Number.isNaN(dt.getTime())) {
      const d = String(dt.getUTCDate()).padStart(2, "0");
      const m = String(dt.getUTCMonth() + 1).padStart(2, "0");
      const y = dt.getUTCFullYear();
      return `${d}/${m}/${y}`;
    }
  }
  return String(raw).replace(/\s+/g, " ").trim();
}

function cleanCellString(raw: unknown): string {
  if (raw === null || raw === undefined) return "";
  if (raw instanceof Date) return formatExcelCellDate(raw);
  return String(raw).replace(/\s+/g, " ").trim();
}

export function parseColunaGWithNucleo(
  rawG: string,
  nucleo: string,
  knownAreaNames?: string[],
): {
  rawG: string;
  poligonalTratada: string;
  localizacaoTratada: string;
} {
  const originalTrimmed = String(rawG || "").replace(/\s+/g, " ").trim();
  const cleaned = originalTrimmed.replace(/[\u2012\u2013\u2014\u2015\u2212]/g, "-");
  const nucleoClean = String(nucleo || "").replace(/\s+/g, " ").trim();

  if (!cleaned) {
    return {
      rawG: nucleoClean,
      poligonalTratada: "",
      localizacaoTratada: nucleoClean,
    };
  }

  const dashIdx = cleaned.indexOf("-");
  if (dashIdx >= 0) {
    const parts = cleaned
      .split(/\s*-\s*/)
      .map((p) => p.replace(/\s+/g, " ").trim())
      .filter(Boolean);
    const poligonalG = (parts[0] ?? cleaned.slice(0, dashIdx)).replace(/\s+/g, " ").trim();
    const afterFirstDash = cleaned.slice(dashIdx + 1).replace(/\s+/g, " ").trim();
    const lastPart = parts.length > 1 ? parts[parts.length - 1] : afterFirstDash;

    let localizacaoG = lastPart || afterFirstDash || nucleoClean;
    if (knownAreaNames && knownAreaNames.length > 0) {
      const knownMap = new Map<string, string>();
      for (const name of knownAreaNames) {
        const norm = normalizeArea(name);
        if (norm && !knownMap.has(norm)) knownMap.set(norm, name);
      }
      if (parts.length > 2) {
        const matchLast = knownMap.get(normalizeArea(lastPart));
        const matchAfter = knownMap.get(normalizeArea(afterFirstDash));
        if (matchLast) {
          localizacaoG = matchLast;
        } else if (matchAfter) {
          localizacaoG = matchAfter;
        }
      }
      if (nucleoClean) {
        const combinedA = knownMap.get(normalizeArea(`${localizacaoG} - ${nucleoClean}`));
        const combinedB = knownMap.get(normalizeArea(`${nucleoClean} - ${localizacaoG}`));
        if (combinedA) {
          localizacaoG = combinedA;
        } else if (combinedB) {
          localizacaoG = combinedB;
        }
      }
    }

    return {
      rawG: originalTrimmed,
      poligonalTratada: poligonalG,
      localizacaoTratada: resolveCanonicalAreaName(localizacaoG || nucleoClean, knownAreaNames),
    };
  }

  if (nucleoClean && normalizeArea(cleaned) !== normalizeArea(nucleoClean)) {
    return {
      rawG: `${cleaned} — ${nucleoClean}`,
      poligonalTratada: cleaned,
      localizacaoTratada: resolveCanonicalAreaName(nucleoClean, knownAreaNames),
    };
  }

  return {
    rawG: originalTrimmed,
    poligonalTratada: "",
    localizacaoTratada: resolveCanonicalAreaName(cleaned || nucleoClean, knownAreaNames),
  };
}

export function buildServicoBaseKey(
  params: {
    localizacao: string;
    poligonal: string;
    selo: string;
    tipoServico: string;
    servico: string;
    quantidade?: number | null;
  },
  knownAreaNames?: string[],
): string {
  const canonicalLoc = resolveCanonicalAreaName(params.localizacao, knownAreaNames);
  const locNorm = normalizeArea(canonicalLoc);
  const polyNorm = extractPolyCore(params.poligonal) || normalizeText(params.poligonal);
  const seloNorm = normalizeSeal(params.selo);
  const tipoNorm = normalizeArea(params.tipoServico);
  const servNorm = normalizeArea(params.servico);
  // Quantidade é um atributo revisável do serviço, não sua identidade.
  // Assim, uma planilha corrigida (ex.: 10 -> 12 unidades) encontra o mesmo item.
  return [locNorm, polyNorm, seloNorm, tipoNorm, servNorm].join("|");
}

export function buildServicoIdentitySuffix(params: {
  laudo?: string | null;
  itemNumero?: string | null;
  codigoSinapi?: string | null;
}): string {
  const laudoNorm = normalizeText(String(params.laudo || ""));
  const itemNorm = normalizeText(String(params.itemNumero || ""));
  const sinapiNorm = normalizeText(String(params.codigoSinapi || ""));
  if (!laudoNorm && !itemNorm && !sinapiNorm) return "";
  return `|l:${laudoNorm}|i:${itemNorm}|s:${sinapiNorm}`;
}

export function buildServicoExtendedIdentityKey(
  params: {
    localizacao: string;
    poligonal: string;
    selo: string;
    tipoServico: string;
    servico: string;
    laudo?: string | null;
    itemNumero?: string | null;
    codigoSinapi?: string | null;
  },
  knownAreaNames?: string[],
): string {
  return (
    buildServicoBaseKey(params, knownAreaNames) +
    buildServicoIdentitySuffix({
      laudo: params.laudo,
      itemNumero: params.itemNumero,
      codigoSinapi: params.codigoSinapi,
    })
  );
}

function extractQuantityFromExistingSource(row: ExistingServicoFingerprintSource): number | null {
  const qTitle = normalizeArea(row.col_q_titulo || "");
  const pTitle = normalizeArea(row.col_p_titulo || "");

  if (qTitle.includes("quant") || qTitle.includes("qtd")) {
    return parseFlexibleExcelNumber(row.col_q_valor) ?? parseMoneyValue(row.col_q_valor);
  }
  if (pTitle.includes("quant") || pTitle.includes("qtd")) {
    return parseFlexibleExcelNumber(row.col_p_valor) ?? parseMoneyValue(row.col_p_valor);
  }

  const qNum = parseFlexibleExcelNumber(row.col_q_valor) ?? parseMoneyValue(row.col_q_valor);
  const pNum = parseFlexibleExcelNumber(row.col_p_valor) ?? parseMoneyValue(row.col_p_valor);
  if (pNum === null && qNum !== null) return qNum;
  if (pNum !== null) return pNum;
  return qNum;
}

function extractUnitPriceFromExistingSource(
  row: ExistingServicoFingerprintSource,
): number | null {
  if (
    typeof row.preco_unitario === "number" &&
    Number.isFinite(row.preco_unitario) &&
    row.preco_unitario > 0
  ) {
    return round4(row.preco_unitario);
  }
  const qTitle = normalizeArea(row.col_q_titulo || "");
  const pTitle = normalizeArea(row.col_p_titulo || "");
  const qIsQuantity = qTitle.includes("quant") || qTitle.includes("qtd");
  const pIsUnit = pTitle.includes("unid");
  const qNum = parseFlexibleExcelNumber(row.col_q_valor) ?? parseMoneyValue(row.col_q_valor);
  const pNum = pIsUnit
    ? null
    : (parseFlexibleExcelNumber(row.col_p_valor) ?? parseMoneyValue(row.col_p_valor));

  if (!qIsQuantity && pNum !== null && pNum > 0 && qNum !== null && qNum > 0) {
    return round4(qNum / pNum);
  }

  const qtd = extractQuantityFromExistingSource(row);
  const vfRaw =
    typeof row.valor_final === "number" && Number.isFinite(row.valor_final)
      ? row.valor_final
      : parseFlexibleExcelNumber(row.col_w_valor) ?? parseMoneyValue(row.col_w_valor);
  if (qtd !== null && qtd > 0 && vfRaw !== null && vfRaw > 0) {
    return round4(vfRaw / qtd);
  }
  return null;
}

export function buildExcelTricotomiaKey(
  params: {
    localizacao: string;
    poligonal: string;
    selo: string;
    servico: string;
    quantidade: number;
    precoUnitario: number | null;
  },
  knownAreaNames?: string[],
): string | null {
  const descNorm = normalizeArea(params.servico);
  if (!descNorm) return null;
  if (params.precoUnitario === null || !Number.isFinite(params.precoUnitario) || params.precoUnitario <= 0) {
    return null;
  }
  const sealKey = buildExcelSealMatchKey(
    params.localizacao,
    params.poligonal,
    params.selo,
    knownAreaNames,
  );
  return `${sealKey}|${descNorm}|${round3(params.quantidade).toFixed(3)}|${round4(params.precoUnitario).toFixed(4)}`;
}

export function extractBaseKeyFromExistingRow(
  row: ExistingServicoFingerprintSource,
  knownAreaNames?: string[],
): string {
  const seloMerged =
    String(row.selo_concatenado || "").trim() ||
    `${String(row.coluna_i || "").trim()}${String(row.coluna_j || "").trim()}`;
  return buildServicoBaseKey(
    {
      localizacao: String(row.localizacao_tratada || ""),
      poligonal: String(row.poligonal_tratada || ""),
      selo: seloMerged,
      tipoServico: String(row.col_m_valor || ""),
      servico: String(row.col_o_valor || ""),
      quantidade: extractQuantityFromExistingSource(row),
    },
    knownAreaNames,
  );
}

export function extractExtendedIdentityKeyFromExistingRow(
  row: ExistingServicoFingerprintSource,
  knownAreaNames?: string[],
): string {
  const seloMerged =
    String(row.selo_concatenado || "").trim() ||
    `${String(row.coluna_i || "").trim()}${String(row.coluna_j || "").trim()}`;
  return buildServicoExtendedIdentityKey(
    {
      localizacao: String(row.localizacao_tratada || ""),
      poligonal: String(row.poligonal_tratada || ""),
      selo: seloMerged,
      tipoServico: String(row.col_m_valor || ""),
      servico: String(row.col_o_valor || ""),
      laudo: row.laudo,
      itemNumero: row.item_numero,
      codigoSinapi: row.codigo_sinapi,
    },
    knownAreaNames,
  );
}

interface ColumnMap {
  laudo: number;
  dataVisita: number;
  titular: number;
  cpf: number;
  municipio: number;
  nucleo: number;
  poligonal: number;
  setor: number;
  quadra: number;
  unidade: number;
  selo: number;
  lote: number;
  item: number;
  tipoServico: number;
  codigoSinapi: number;
  servico: number;
  unidadeMedida: number;
  quantidade: number;
  precoUnitario: number;
  valorTotal: number;
  adicao: number;
  supressao: number;
  saldo: number;
  valorFinal: number;
  logAlteracao: number;
}

function detectHeaderAndColumns(matrix: unknown[][]): {
  headerRowIdx: number;
  dataStartIdx: number;
  cols: ColumnMap;
} {
  const scanRows = Math.min(matrix.length, 15);
  const keywords = [
    "laudo",
    "data visita",
    "titular",
    "proprietario",
    "cpf",
    "municipio",
    "nucleo",
    "poligonal",
    "setor",
    "quadra",
    "unidade",
    "selo",
    "lote",
    "item",
    "tipo de servico",
    "sinapi",
    "servico",
    "unidade medida",
    "quantidade",
    "preco unitario",
    "valor total",
  ];

  let bestRowIdx = 0;
  let bestScore = -1;
  for (let r = 0; r < scanRows; r += 1) {
    const row = Array.isArray(matrix[r]) ? matrix[r] : [];
    let score = 0;
    for (const cell of row) {
      const norm = normalizeArea(cleanCellString(cell));
      if (!norm) continue;
      if (keywords.some((kw) => norm === kw || norm.includes(kw))) {
        score += 1;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  const headerRow = (bestScore >= 3 ? matrix[bestRowIdx] : []) || [];
  const normHeaders = headerRow.map((h) => normalizeArea(cleanCellString(h)));

  const findCol = (preds: Array<(h: string) => boolean>, fallbackIdx: number): number => {
    for (const pred of preds) {
      const idx = normHeaders.findIndex((h) => h && pred(h));
      if (idx >= 0) return idx;
    }
    return fallbackIdx;
  };

  const cols: ColumnMap = {
    laudo: findCol([(h) => h === "laudo" || h.includes("laudo")], 0),
    dataVisita: findCol([(h) => h.includes("data visita") || h === "data"], 1),
    titular: findCol(
      [
        (h) => h === "titular" || h === "proprietario" || h.includes("titular") || h.includes("proprietario"),
      ],
      2,
    ),
    cpf: findCol([(h) => h === "cpf" || h.includes("cpf")], 3),
    municipio: findCol([(h) => h.includes("municipio") || h.includes("cidade")], 4),
    nucleo: findCol([(h) => h.includes("nucleo") || h.includes("bairro")], 5),
    poligonal: findCol([(h) => h === "poligonal" || h.includes("poligonal")], 6),
    setor: findCol([(h) => h === "setor" || h.includes("setor")], 7),
    quadra: findCol([(h) => h === "quadra" || h.includes("quadra")], 8),
    unidade: findCol(
      [(h) => h === "unidade", (h) => h.includes("unidade") && !h.includes("medida")],
      9,
    ),
    selo: findCol(
      [(h) => h === "selo" || h === "numero selo" || h.includes("selo concatenado")],
      -1,
    ),
    lote: findCol([(h) => h === "lote" || h.includes("lote")], 10),
    item: findCol([(h) => h === "item"], 11),
    tipoServico: findCol([(h) => h.includes("tipo de servico") || h === "tipo"], 12),
    codigoSinapi: findCol(
      [
        (h) =>
          h.includes("sinapi") ||
          h.includes("codigo") ||
          h.includes("orse") ||
          h.includes("seinfra") ||
          h.includes("sicro") ||
          h.includes("tcpo") ||
          h === "cod" ||
          h.startsWith("cod ") ||
          h.startsWith("cod.") ||
          h === "sbc",
      ],
      13,
    ),
    servico: findCol(
      [
        (h) =>
          h === "servico" ||
          (h.includes("servico") && !h.includes("tipo")) ||
          h.includes("descricao") ||
          h.includes("discriminacao"),
      ],
      14,
    ),
    unidadeMedida: findCol([(h) => h.includes("unidade medida") || h === "unid" || h === "un"], 15),
    quantidade: findCol([(h) => h === "quantidade" || h.includes("quant") || h === "qtd"], 16),
    precoUnitario: findCol([(h) => h.includes("preco unitario") || h.includes("valor unitario")], 17),
    valorTotal: findCol([(h) => h === "valor total" || h.includes("valor total")], 18),
    adicao: findCol([(h) => h === "adicao" || h.includes("adicao")], 19),
    supressao: findCol([(h) => h === "supressao" || h.includes("supressao")], 20),
    saldo: findCol([(h) => h === "saldo" || h.includes("saldo")], 21),
    valorFinal: findCol([(h) => h === "valor final" || h.includes("valor final")], 22),
    logAlteracao: findCol([(h) => h.includes("log")], 23),
  };

  return {
    headerRowIdx: bestScore >= 3 ? bestRowIdx : -1,
    dataStartIdx: bestScore >= 3 ? bestRowIdx + 1 : 0,
    cols,
  };
}

export function parseServicosRowsFromMatrix(
  matrix: unknown[][],
  sourceFile: string,
  knownAreaNames?: string[],
): ExcelParsedServicoRow[] {
  if (!Array.isArray(matrix) || matrix.length === 0) return [];
  const { dataStartIdx, cols } = detectHeaderAndColumns(matrix);
  const rows: ExcelParsedServicoRow[] = [];
  const fileOccurrenceCounters = new Map<string, number>();
  const fileMeta = parseDocumentFilenameMetadata(sourceFile);

  for (let r = dataStartIdx; r < matrix.length; r += 1) {
    const rawRow = Array.isArray(matrix[r]) ? matrix[r] : [];
    if (rawRow.length === 0 || rawRow.every((c) => cleanCellString(c) === "")) continue;

    const getCell = (idx: number) => (idx >= 0 && idx < rawRow.length ? rawRow[idx] : "");

    const servico = cleanCellString(getCell(cols.servico));
    const tipoServico = cleanCellString(getCell(cols.tipoServico));
    const servNorm = normalizeArea(servico);

    // Pula cabeçalhos repetidos ou linhas de total/resumo
    if (!servico) continue;
    if (servNorm === "servico" || /^(?:total|subtotal|resumo)\b/.test(servNorm)) continue;

    const laudo = cleanCellString(getCell(cols.laudo));
    const dataVisita = formatExcelCellDate(getCell(cols.dataVisita));
    const cellTitular = cleanCellString(getCell(cols.titular));
    const titular = cellTitular || fileMeta?.proprietario || "";
    const cellCpf = cleanCellString(getCell(cols.cpf));
    const cellCpfDigits = cellCpf.replace(/\D/g, "");
    const cpf =
      cellCpfDigits.length === 11
        ? cellCpf
        : fileMeta?.cpfFormatted || cellCpf;
    const municipio = cleanCellString(getCell(cols.municipio));
    const nucleo = cleanCellString(getCell(cols.nucleo));
    const rawColG = cleanCellString(getCell(cols.poligonal));
    const setor = cleanCellString(getCell(cols.setor));
    const cellQuadra = cleanCellString(getCell(cols.quadra));
    const cellUnidade = cleanCellString(getCell(cols.unidade));
    const directSelo = cols.selo >= 0 ? cleanCellString(getCell(cols.selo)) : "";
    const quadra = cellQuadra || fileMeta?.quadra || "";
    const unidade = cellUnidade || fileMeta?.unidade || "";
    const lote = cleanCellString(getCell(cols.lote));
    const itemNumero = cleanCellString(getCell(cols.item));
    const codigoSinapi = cleanCellString(getCell(cols.codigoSinapi));
    const unidadeMedida = cleanCellString(getCell(cols.unidadeMedida)) || "UN";

    const parsedG = parseColunaGWithNucleo(rawColG, nucleo, knownAreaNames);
    const seloConcatenado =
      `${cellQuadra}${cellUnidade}`.trim() || directSelo || fileMeta?.selo || "";

    if (!seloConcatenado && !parsedG.localizacaoTratada) continue;

    const quantidade = round3(parseFlexibleExcelNumber(getCell(cols.quantidade)) ?? 0);
    const precoUnitario = round4(parseFlexibleExcelNumber(getCell(cols.precoUnitario)) ?? 0);
    const rawTotal = parseFlexibleExcelNumber(getCell(cols.valorTotal));
    const valorTotal =
      rawTotal !== null ? round2(rawTotal) : round2(quantidade * precoUnitario);

    const adicao = round2(parseFlexibleExcelNumber(getCell(cols.adicao)) ?? 0);
    const supressao = round2(parseFlexibleExcelNumber(getCell(cols.supressao)) ?? 0);
    const saldo = round3(quantidade + adicao - supressao);
    const rawValorFinal = parseFlexibleExcelNumber(getCell(cols.valorFinal));
    const valorFinal =
      rawValorFinal !== null
        ? round2(rawValorFinal)
        : adicao !== 0 || supressao !== 0
          ? precoUnitario > 0
            ? round2(saldo * precoUnitario)
            : valorTotal
          : valorTotal;
    const logAlteracao = cleanCellString(getCell(cols.logAlteracao));

    const baseKey = buildServicoBaseKey(
      {
        localizacao: parsedG.localizacaoTratada,
        poligonal: parsedG.poligonalTratada,
        selo: seloConcatenado,
        tipoServico: tipoServico || "SERVIÇOS",
        servico,
        quantidade,
      },
      knownAreaNames,
    );
    const identityKey = `${baseKey}${buildServicoIdentitySuffix({
      laudo,
      itemNumero,
      codigoSinapi,
    })}`;

    const nextOcc = (fileOccurrenceCounters.get(identityKey) ?? 0) + 1;
    fileOccurrenceCounters.set(identityKey, nextOcc);

    rows.push({
      sourceFile,
      sourceRow: r + 1,
      laudo,
      dataVisita,
      titular,
      cpf,
      municipio,
      nucleo,
      colunaG: parsedG.rawG,
      poligonalTratada: parsedG.poligonalTratada,
      localizacaoTratada: parsedG.localizacaoTratada,
      setor,
      quadra,
      unidade,
      seloConcatenado,
      lote,
      itemNumero,
      tipoServico: tipoServico || "SERVIÇOS",
      codigoSinapi,
      servico,
      unidadeMedida,
      quantidade,
      precoUnitario,
      valorTotal,
      adicao,
      supressao,
      saldo,
      valorFinal,
      valorOriginal: valorTotal,
      valorFinalColunaW: rawValorFinal === null ? null : round2(rawValorFinal),
      logAlteracao,
      baseKey,
      fileOccurrenceIndex: nextOcc,
      importHash: `${identityKey}#${nextOcc}`,
      duplicateStatus: "novo",
    });
  }

  return rows;
}

export function classifyBatchDuplicates(
  parsedRows: ExcelParsedServicoRow[],
  existingRows: ExistingServicoFingerprintSource[],
  options?: ClassifyBatchOptions,
): {
  rows: ExcelParsedServicoRow[];
  novos: ExcelParsedServicoRow[];
  duplicadosBanco: ExcelParsedServicoRow[];
  duplicadosLote: ExcelParsedServicoRow[];
  versionConflicts: ExcelVersionConflict[];
} {
  const ignoreLegacy = Boolean(options?.ignoreLegacySheetRows);
  const replacePrevExcelOnSameSeals = Boolean(options?.replaceExistingExcelOnUploadedSeals);
  const knownAreaNames = options?.knownAreaNames;
  const uploadedSeloIds = options?.uploadedSeloIds;

  // Helpers locais para identificar a planilha-base e o CPF+selo de forma única
  const extractValidCpf11 = (rawCpf: string | null | undefined, fileName: string): string => {
    const fromCell = String(rawCpf || "").replace(/\D/g, "");
    if (fromCell.length === 11) return fromCell;
    const fromFile = parseDocumentFilenameMetadata(fileName)?.cpfDigits || "";
    return fromFile.length === 11 ? fromFile : "";
  };

  // TRAVA DE VERSÃO NO LOTE (sempre ativa, mesmo com "Substituir Excel anterior" ligado):
  // se o usuário selecionar duas ou mais cópias/versões da mesma planilha ou do mesmo CPF+selo,
  // mantém apenas 1 variante vencedora (maior versão explícita ou arquivo original sem "(1)")
  // e bloqueia automaticamente todas as linhas das outras versões.
  const versionConflicts: ExcelVersionConflict[] = [];
  const blockedInBatchByFile = new Map<string, { keptFile: string; conflictKey: string }>();
  const batchFileInfoMap = new Map<
    string,
    {
      fileName: string;
      variant: ReturnType<typeof parseExcelFileVariant>;
      keys: Set<string>;
      cpfDigits: string;
      selo: string;
      rowCount: number;
    }
  >();

  for (const row of parsedRows) {
    const fileName = String(row.sourceFile || "").trim();
    if (!fileName) continue;
    let info = batchFileInfoMap.get(fileName);
    if (!info) {
      info = {
        fileName,
        variant: parseExcelFileVariant(fileName),
        keys: new Set<string>(),
        cpfDigits: "",
        selo: "",
        rowCount: 0,
      };
      if (info.variant.canonicalBaseKey) {
        info.keys.add(`base:${info.variant.canonicalBaseKey}`);
      }
      batchFileInfoMap.set(fileName, info);
    }
    info.rowCount += 1;
    const cpfDigits = extractValidCpf11(row.cpf, fileName);
    const sealKey = normalizeSeal(row.seloConcatenado);
    if (cpfDigits && !info.cpfDigits) info.cpfDigits = cpfDigits;
    if (sealKey && !info.selo) info.selo = String(row.seloConcatenado || "").trim();
    if (cpfDigits && sealKey) {
      info.keys.add(`cpf:${cpfDigits}::selo:${sealKey}`);
    }
  }

  const keyToBatchFiles = new Map<string, string[]>();
  for (const info of batchFileInfoMap.values()) {
    for (const k of info.keys) {
      const list = keyToBatchFiles.get(k) || [];
      list.push(info.fileName);
      keyToBatchFiles.set(k, list);
    }
  }

  // Agrupa arquivos conectados por chave compartilhada (base ou CPF+selo)
  const visitedFiles = new Set<string>();
  for (const fileName of batchFileInfoMap.keys()) {
    if (visitedFiles.has(fileName)) continue;
    const component: string[] = [];
    const queue = [fileName];
    visitedFiles.add(fileName);
    while (queue.length > 0) {
      const current = queue.shift()!;
      component.push(current);
      const info = batchFileInfoMap.get(current);
      if (!info) continue;
      for (const k of info.keys) {
        const neighbors = keyToBatchFiles.get(k) || [];
        for (const n of neighbors) {
          if (!visitedFiles.has(n)) {
            visitedFiles.add(n);
            queue.push(n);
          }
        }
      }
    }
    if (component.length <= 1) continue;

    const sorted = component
      .map((name) => batchFileInfoMap.get(name)!)
      .sort((a, b) => compareExcelFileVariants(a.variant, b.variant));
    const winner = sorted[0];
    const losers = sorted.slice(1);
    const conflictKey = `lote:${winner.fileName}`;
    for (const loser of losers) {
      blockedInBatchByFile.set(loser.fileName, {
        keptFile: winner.fileName,
        conflictKey,
      });
    }
    versionConflicts.push({
      scope: "lote",
      keptFile: winner.fileName,
      blockedFiles: losers.map((l) => l.fileName),
      blockedRowCount: losers.reduce((acc, l) => acc + l.rowCount, 0),
      ...(winner.cpfDigits ? { cpfDigits: winner.cpfDigits } : {}),
      ...(winner.selo ? { selo: winner.selo } : {}),
      reason: `Apenas 1 versão é permitida por planilha/CPF. Mantida "${winner.fileName}".`,
    });
  }

  const uploadedSealKeys = new Set<string>();
  const uploadedSealSpecs: Array<{ seloNorm: string; polyCore: string; loc: string }> = [];
  if (replacePrevExcelOnSameSeals) {
    for (const row of parsedRows) {
      if (row.localizacaoTratada && row.seloConcatenado) {
        uploadedSealKeys.add(
          buildExcelSealMatchKey(
            row.localizacaoTratada,
            row.poligonalTratada,
            row.seloConcatenado,
            knownAreaNames,
          ),
        );
        uploadedSealSpecs.push({
          seloNorm: normalizeSeal(row.seloConcatenado),
          polyCore: extractPolyCore(row.poligonalTratada) || normalizeText(row.poligonalTratada),
          loc: resolveCanonicalAreaName(row.localizacaoTratada, knownAreaNames),
        });
      }
    }
  }

  const existingIdentityCounts = new Map<string, number>();
  const existingNoSinapiCounts = new Map<string, number>();
  const existingLegacyBaseCounts = new Map<string, number>();
  const existingQtyByKey = new Map<string, number[]>();
  const existingHashes = new Set<string>();
  const existingTricotomiaKeys = new Set<string>();
  // Índice para trava de versão contra o banco (quando substituição está desligada)
  const existingFilesByBaseKey = new Map<string, Set<string>>();
  const existingFilesByCpfSeal = new Map<string, Set<string>>();

  const pushQty = (key: string, qty: number | null) => {
    if (qty === null || !Number.isFinite(qty)) return;
    const list = existingQtyByKey.get(key) || [];
    list.push(round3(qty));
    existingQtyByKey.set(key, list);
  };

  for (const row of existingRows) {
    if (ignoreLegacy && isLegacySheetSource(row)) {
      continue;
    }
    if (replacePrevExcelOnSameSeals && !isLegacySheetSource(row) && !isAppAddedSource(row)) {
      if (row.selo_id && uploadedSeloIds?.has(String(row.selo_id))) {
        continue;
      }
      const seloMerged =
        String(row.selo_concatenado || "").trim() ||
        `${String(row.coluna_i || "").trim()}${String(row.coluna_j || "").trim()}`;
      const rKey = buildExcelSealMatchKey(
        String(row.localizacao_tratada || ""),
        String(row.poligonal_tratada || ""),
        seloMerged,
        knownAreaNames,
      );
      const rSeloNorm = normalizeSeal(seloMerged);
      const rPolyCore =
        extractPolyCore(String(row.poligonal_tratada || "")) ||
        normalizeText(String(row.poligonal_tratada || ""));
      const rLocNorm = normalizeArea(
        resolveCanonicalAreaName(String(row.localizacao_tratada || ""), knownAreaNames),
      );
      const matchesFlex =
        uploadedSealKeys.has(rKey) ||
        uploadedSealSpecs.some((u) => {
          if (u.seloNorm !== rSeloNorm) return false;
          if (u.polyCore && rPolyCore && u.polyCore !== rPolyCore) return false;
          const uLocNorm = normalizeArea(u.loc);
          return (
            uLocNorm === rLocNorm ||
            (uLocNorm.length >= 4 && rLocNorm.includes(uLocNorm)) ||
            (rLocNorm.length >= 4 && uLocNorm.includes(rLocNorm))
          );
        });
      if (matchesFlex) {
        continue;
      }
    }
    if (row.import_hash) {
      existingHashes.add(String(row.import_hash));
    }
    if (!isLegacySheetSource(row) && !isAppAddedSource(row)) {
      const logFileNames = extractExcelFileNamesFromLog(String(row.log_registro || ""));
      const seloMergedForVersion =
        String(row.selo_concatenado || "").trim() ||
        `${String(row.coluna_i || "").trim()}${String(row.coluna_j || "").trim()}`;
      const existingSealKey = normalizeSeal(seloMergedForVersion);
      for (const existingFileName of logFileNames) {
        const cleanExistingName = existingFileName.replace(/^.*[\\/]/, "").trim();
        if (!cleanExistingName) continue;
        const exVariant = parseExcelFileVariant(cleanExistingName);
        if (exVariant.canonicalBaseKey) {
          const set = existingFilesByBaseKey.get(exVariant.canonicalBaseKey) || new Set<string>();
          set.add(cleanExistingName);
          existingFilesByBaseKey.set(exVariant.canonicalBaseKey, set);
        }
        const exCpf = extractValidCpf11(undefined, cleanExistingName);
        if (exCpf && existingSealKey) {
          const csKey = `${exCpf}::${existingSealKey}`;
          const set = existingFilesByCpfSeal.get(csKey) || new Set<string>();
          set.add(cleanExistingName);
          existingFilesByCpfSeal.set(csKey, set);
        }
      }
    }
    const baseKey = extractBaseKeyFromExistingRow(row, knownAreaNames);
    const hasLaudo = normalizeText(String(row.laudo || "")) !== "";
    const hasItem = normalizeText(String(row.item_numero || "")) !== "";
    const hasSinapi = normalizeText(String(row.codigo_sinapi || "")) !== "";
    const existingQty = extractQuantityFromExistingSource(row);
    const existingUnitPrice = extractUnitPriceFromExistingSource(row);

    if (!isAppAddedSource(row) && existingQty !== null && existingUnitPrice !== null) {
      const seloMerged =
        String(row.selo_concatenado || "").trim() ||
        `${String(row.coluna_i || "").trim()}${String(row.coluna_j || "").trim()}`;
      const triKey = buildExcelTricotomiaKey(
        {
          localizacao: String(row.localizacao_tratada || ""),
          poligonal: String(row.poligonal_tratada || ""),
          selo: seloMerged,
          servico: String(row.col_o_valor || ""),
          quantidade: existingQty,
          precoUnitario: existingUnitPrice,
        },
        knownAreaNames,
      );
      if (triKey) existingTricotomiaKeys.add(triKey);
    }

    if (hasLaudo || hasItem || hasSinapi) {
      const identityKey = extractExtendedIdentityKeyFromExistingRow(row, knownAreaNames);
      existingIdentityCounts.set(identityKey, (existingIdentityCounts.get(identityKey) ?? 0) + 1);
      pushQty(identityKey, existingQty);
      if ((hasLaudo || hasItem) && !hasSinapi) {
        const noSinapiKey = `${baseKey}${buildServicoIdentitySuffix({
          laudo: row.laudo,
          itemNumero: row.item_numero,
          codigoSinapi: "",
        })}`;
        existingNoSinapiCounts.set(noSinapiKey, (existingNoSinapiCounts.get(noSinapiKey) ?? 0) + 1);
        pushQty(noSinapiKey, existingQty);
      }
    } else {
      existingLegacyBaseCounts.set(baseKey, (existingLegacyBaseCounts.get(baseKey) ?? 0) + 1);
      pushQty(baseKey, existingQty);
    }
  }

  // Rastreia chaves já processadas em arquivos anteriores dentro do mesmo lote
  const seenFileLocalByFile = new Set<string>();
  const seenTricotomiaInBatch = new Set<string>();
  const fileCounterMap = new Map<string, Map<string, number>>();
  const fileNoSinapiCounterMap = new Map<string, Map<string, number>>();
  const fileBaseCounterMap = new Map<string, Map<string, number>>();

  const classified: ExcelParsedServicoRow[] = [];
  const novos: ExcelParsedServicoRow[] = [];
  const duplicadosBanco: ExcelParsedServicoRow[] = [];
  const duplicadosLote: ExcelParsedServicoRow[] = [];

  const dbConflictAggregator = new Map<string, ExcelVersionConflict>();

  for (const row of parsedRows) {
    // 1) Trava de versão dentro do próprio lote (bloqueia cópia/versão duplicada antes da deduplicação por linha)
    const batchBlock = blockedInBatchByFile.get(String(row.sourceFile || "").trim());
    if (batchBlock) {
      const updated: ExcelParsedServicoRow = {
        ...row,
        duplicateStatus: "duplicado_lote",
        duplicateReason: `Trava de versão (mesmo lote): outra versão desta planilha foi mantida (${batchBlock.keptFile}). Apenas 1 versão é permitida por planilha/CPF.`,
      };
      classified.push(updated);
      duplicadosLote.push(updated);
      continue;
    }

    // 2) Trava de versão contra o banco (ativa quando "Substituir Excel anterior" não está marcado)
    if (!replacePrevExcelOnSameSeals) {
      const incomingFile = String(row.sourceFile || "").replace(/^.*[\\/]/, "").trim();
      const incomingFileLower = incomingFile.toLowerCase();
      const incomingVariant = parseExcelFileVariant(incomingFile);
      const incomingCpf = extractValidCpf11(row.cpf, incomingFile);
      const incomingSealKey = normalizeSeal(row.seloConcatenado);
      const matchedActiveFiles = new Set<string>();

      if (incomingVariant.canonicalBaseKey) {
        const byBase = existingFilesByBaseKey.get(incomingVariant.canonicalBaseKey);
        if (byBase) {
          for (const f of byBase) {
            if (f.toLowerCase() !== incomingFileLower) matchedActiveFiles.add(f);
          }
        }
      }
      if (incomingCpf && incomingSealKey) {
        const byCpfSeal = existingFilesByCpfSeal.get(`${incomingCpf}::${incomingSealKey}`);
        if (byCpfSeal) {
          for (const f of byCpfSeal) {
            if (f.toLowerCase() !== incomingFileLower) matchedActiveFiles.add(f);
          }
        }
      }

      if (matchedActiveFiles.size > 0) {
        const existingActiveFile = Array.from(matchedActiveFiles)[0];
        const aggKey = `${existingActiveFile}::${incomingFile}`;
        let agg = dbConflictAggregator.get(aggKey);
        if (!agg) {
          agg = {
            scope: "banco",
            keptFile: existingActiveFile,
            blockedFiles: [incomingFile],
            blockedRowCount: 0,
            ...(incomingCpf ? { cpfDigits: incomingCpf } : {}),
            ...(row.seloConcatenado ? { selo: row.seloConcatenado } : {}),
            reason: `Já existe outra versão ativa no banco ("${existingActiveFile}"). Ative "Substituir Excel anterior" para trocar sem acumular.`,
          };
          dbConflictAggregator.set(aggKey, agg);
        }
        agg.blockedRowCount += 1;
        const updated: ExcelParsedServicoRow = {
          ...row,
          duplicateStatus: "duplicado_banco",
          duplicateReason: `Trava de versão: já existe outra versão desta planilha ativa no banco (${existingActiveFile}). Ative "Substituir Excel anterior" para trocar sem acumular.`,
        };
        classified.push(updated);
        duplicadosBanco.push(updated);
        continue;
      }
    }

    const effectiveBaseKey = buildServicoBaseKey(
      {
        localizacao: row.localizacaoTratada,
        poligonal: row.poligonalTratada,
        selo: row.seloConcatenado,
        tipoServico: row.tipoServico || "SERVIÇOS",
        servico: row.servico,
        quantidade: row.quantidade,
      },
      knownAreaNames,
    );
    const identitySuffix = buildServicoIdentitySuffix({
      laudo: row.laudo,
      itemNumero: row.itemNumero,
      codigoSinapi: row.codigoSinapi,
    });
    const effectiveIdentityKey = `${effectiveBaseKey}${identitySuffix}`;
    const effectiveNoSinapiKey =
      row.laudo || row.itemNumero
        ? `${effectiveBaseKey}${buildServicoIdentitySuffix({
            laudo: row.laudo,
            itemNumero: row.itemNumero,
            codigoSinapi: "",
          })}`
        : "";

    let perFileCounters = fileCounterMap.get(row.sourceFile);
    if (!perFileCounters) {
      perFileCounters = new Map<string, number>();
      fileCounterMap.set(row.sourceFile, perFileCounters);
    }
    const occInFile = (perFileCounters.get(effectiveIdentityKey) ?? 0) + 1;
    perFileCounters.set(effectiveIdentityKey, occInFile);

    let perFileBaseCounters = fileBaseCounterMap.get(row.sourceFile);
    if (!perFileBaseCounters) {
      perFileBaseCounters = new Map<string, number>();
      fileBaseCounterMap.set(row.sourceFile, perFileBaseCounters);
    }
    const occInBase = (perFileBaseCounters.get(effectiveBaseKey) ?? 0) + 1;
    perFileBaseCounters.set(effectiveBaseKey, occInBase);

    let occInNoSinapi = 0;
    if (effectiveNoSinapiKey) {
      let perFileNoSinapi = fileNoSinapiCounterMap.get(row.sourceFile);
      if (!perFileNoSinapi) {
        perFileNoSinapi = new Map<string, number>();
        fileNoSinapiCounterMap.set(row.sourceFile, perFileNoSinapi);
      }
      occInNoSinapi = (perFileNoSinapi.get(effectiveNoSinapiKey) ?? 0) + 1;
      perFileNoSinapi.set(effectiveNoSinapiKey, occInNoSinapi);
    }

    const existingIdentityCount = existingIdentityCounts.get(effectiveIdentityKey) ?? 0;
    const existingNoSinapiCount = effectiveNoSinapiKey
      ? existingNoSinapiCounts.get(effectiveNoSinapiKey) ?? 0
      : 0;
    const existingLegacyBaseCount = existingLegacyBaseCounts.get(effectiveBaseKey) ?? 0;

    const candidateHash = `${effectiveIdentityKey}#${occInFile}`;
    const tricotomiaKey = buildExcelTricotomiaKey(
      {
        localizacao: row.localizacaoTratada,
        poligonal: row.poligonalTratada,
        selo: row.seloConcatenado,
        servico: row.servico,
        quantidade: row.quantidade,
        precoUnitario: row.precoUnitario > 0 ? row.precoUnitario : null,
      },
      knownAreaNames,
    );
    const matchedByTricotomiaDb = Boolean(tricotomiaKey && existingTricotomiaKeys.has(tricotomiaKey));
    const matchedByIdentity = occInFile <= existingIdentityCount;
    const matchedByNoSinapi = effectiveNoSinapiKey !== "" && occInNoSinapi <= existingNoSinapiCount;
    const matchedByLegacyBase = occInBase <= existingLegacyBaseCount;
    const matchedByHash =
      existingHashes.has(candidateHash) ||
      Boolean(row.importHash && existingHashes.has(row.importHash));

    if (
      matchedByTricotomiaDb ||
      matchedByHash ||
      matchedByIdentity ||
      matchedByNoSinapi ||
      matchedByLegacyBase
    ) {
      const incomingQty = round3(row.quantidade);
      const qtyPool = matchedByIdentity
        ? existingQtyByKey.get(effectiveIdentityKey)
        : matchedByNoSinapi
          ? existingQtyByKey.get(effectiveNoSinapiKey)
          : matchedByLegacyBase
            ? existingQtyByKey.get(effectiveBaseKey)
            : existingQtyByKey.get(effectiveIdentityKey) ||
              existingQtyByKey.get(effectiveBaseKey);
      const differingQty = qtyPool?.find((q) => Math.abs(q - incomingQty) > 0.0005);
      const duplicateReason = matchedByTricotomiaDb
        ? "Tricotomia já ativa no mesmo selo (descrição, quantidade e valor unitário iguais)."
        : differingQty !== undefined
          ? `Serviço já ativo com quantidade diferente (${formatNumberBR(differingQty, 3)} vs ${formatNumberBR(incomingQty, 3)}). Ative a substituição de Excel anterior para atualizar sem acumular.`
          : "Já ativo no aplicativo/Supabase";

      const updated: ExcelParsedServicoRow = {
        ...row,
        baseKey: effectiveBaseKey,
        fileOccurrenceIndex: occInFile,
        importHash: candidateHash,
        duplicateStatus: "duplicado_banco",
        duplicateReason,
      };
      classified.push(updated);
      duplicadosBanco.push(updated);
      continue;
    }

    if (
      seenFileLocalByFile.has(candidateHash) ||
      Boolean(tricotomiaKey && seenTricotomiaInBatch.has(tricotomiaKey))
    ) {
      const updated: ExcelParsedServicoRow = {
        ...row,
        baseKey: effectiveBaseKey,
        fileOccurrenceIndex: occInFile,
        importHash: candidateHash,
        duplicateStatus: "duplicado_lote",
        duplicateReason:
          tricotomiaKey && seenTricotomiaInBatch.has(tricotomiaKey)
            ? "Tricotomia duplicada neste envio (mesmo selo, descrição, quantidade e valor unitário)"
            : "Arquivo/serviço repetido neste upload",
      };
      classified.push(updated);
      duplicadosLote.push(updated);
      continue;
    }

    seenFileLocalByFile.add(candidateHash);
    if (tricotomiaKey) seenTricotomiaInBatch.add(tricotomiaKey);
    const updated: ExcelParsedServicoRow = {
      ...row,
      baseKey: effectiveBaseKey,
      fileOccurrenceIndex: occInFile,
      importHash: candidateHash,
      duplicateStatus: "novo",
    };
    classified.push(updated);
    novos.push(updated);
  }

  for (const agg of dbConflictAggregator.values()) {
    versionConflicts.push(agg);
  }

  return {
    rows: classified,
    novos,
    duplicadosBanco,
    duplicadosLote,
    versionConflicts,
  };
}

function yieldToMainThread(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function pickBestWorksheetName(sheetNames: string[]): string | null {
  if (!sheetNames.length) return null;
  const preferred = sheetNames.find((name) => {
    const n = normalizeArea(name);
    return n === "servicos" || n === "servicos selos";
  });
  if (preferred) return preferred;
  const partial = sheetNames.find((name) => normalizeArea(name).includes("servico"));
  return partial || sheetNames[0];
}

export async function parseExcelFilesBatch(
  files: File[],
  onProgress?: (progress: { current: number; total: number; fileName: string }) => void,
  knownAreaNames?: string[],
): Promise<ExcelBatchParseResult> {
  const XLSX = await import("xlsx");
  const allRows: ExcelParsedServicoRow[] = [];
  const errors: ParsedExcelFileError[] = [];
  let filesWithRows = 0;

  for (let i = 0; i < files.length; i += 1) {
    const file = files[i];
    if (i % 10 === 0 || i === files.length - 1) {
      onProgress?.({ current: i + 1, total: files.length, fileName: file.name });
      await yieldToMainThread();
    }

    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, {
        type: "array",
        cellDates: true,
        dense: false,
      });

      const firstSheet = pickBestWorksheetName(workbook.SheetNames);
      if (!firstSheet) {
        errors.push({ fileName: file.name, message: "Arquivo sem abas legíveis." });
        continue;
      }

      const candidateSheets = [
        firstSheet,
        ...workbook.SheetNames.filter((s) => s !== firstSheet),
      ];
      let parsed: ExcelParsedServicoRow[] = [];
      let missingW: { sheet: string; rows: number[] } | null = null;
      for (const candidateSheetName of candidateSheets) {
        const sheet = workbook.Sheets[candidateSheetName];
        if (!sheet) continue;
        const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
          header: 1,
          defval: "",
          raw: true,
        });
        const candidateRows = parseServicosRowsFromMatrix(matrix, file.name, knownAreaNames);
        if (candidateRows.length === 0) continue;
        const missingRows = candidateRows.filter((row) => row.valorFinalColunaW == null);
        if (missingRows.length === 0) {
          parsed = candidateRows;
          missingW = null;
          break;
        }
        if (missingW === null) {
          missingW = { sheet: candidateSheetName, rows: missingRows.map((row) => row.sourceRow) };
        }
      }

      if (missingW) {
        const rowList = missingW.rows.slice(0, 20).join(", ");
        const suffix = missingW.rows.length > 20 ? ` e mais ${missingW.rows.length - 20}` : "";
        errors.push({
          fileName: file.name,
          message: `Coluna W vazia ou não reconhecida na aba "${missingW.sheet}", linha(s): ${rowList}${suffix}. Nenhuma linha deste arquivo foi importada.`,
        });
        continue;
      }

      if (parsed.length === 0) {
        errors.push({
          fileName: file.name,
          message: `Nenhum item de serviço reconhecido na aba "${firstSheet}".`,
        });
        continue;
      }
      filesWithRows += 1;
      allRows.push(...parsed);
    } catch (err) {
      errors.push({
        fileName: file.name,
        message: err instanceof Error ? err.message : "Erro ao ler arquivo Excel.",
      });
    }
  }

  return {
    rows: allRows,
    filesProcessed: files.length,
    filesWithRows,
    errors,
  };
}

export async function buildServicosSelosWorkbookBytes(
  rows: ExcelParsedServicoRow[],
): Promise<Uint8Array> {
  const XLSX = await import("xlsx");
  const aoa: unknown[][] = [Array.from(SERVICOS_SELOS_HEADERS)];

  for (const row of rows) {
    aoa.push([
      row.laudo,
      row.dataVisita,
      row.titular,
      row.cpf,
      row.municipio,
      row.nucleo,
      row.colunaG,
      row.setor,
      row.quadra,
      row.unidade,
      row.lote,
      row.itemNumero,
      row.tipoServico,
      row.codigoSinapi,
      row.servico,
      row.unidadeMedida,
      row.quantidade,
      row.precoUnitario,
      row.valorTotal,
      row.adicao,
      row.supressao,
      row.saldo,
      row.valorFinal,
      row.logAlteracao,
    ]);
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);

  // Injeta fórmulas reais nas colunas S (opcional), V (=Q+T-U) e W (=V*R)
  for (let i = 0; i < rows.length; i += 1) {
    const excelRow = i + 2; // Linha 1 = cabeçalho
    const item = rows[i];

    if (item.precoUnitario > 0) {
      const sAddr = XLSX.utils.encode_cell({ r: i + 1, c: 18 });
      ws[sAddr] = {
        t: "n",
        f: `Q${excelRow}*R${excelRow}`,
        v: round2(item.quantidade * item.precoUnitario),
      };
    }

    const vAddr = XLSX.utils.encode_cell({ r: i + 1, c: 21 });
    ws[vAddr] = {
      t: "n",
      f: `Q${excelRow}+T${excelRow}-U${excelRow}`,
      v: round3(item.quantidade + item.adicao - item.supressao),
    };

    const wAddr = XLSX.utils.encode_cell({ r: i + 1, c: 22 });
    const saldoVal = round3(item.quantidade + item.adicao - item.supressao);
    ws[wAddr] = {
      t: "n",
      f: `V${excelRow}*R${excelRow}`,
      v: item.precoUnitario > 0 ? round4(saldoVal * item.precoUnitario) : item.valorFinal,
    };
  }

  ws["!cols"] = [
    { wch: 10 },
    { wch: 13 },
    { wch: 28 },
    { wch: 16 },
    { wch: 12 },
    { wch: 18 },
    { wch: 22 },
    { wch: 8 },
    { wch: 8 },
    { wch: 9 },
    { wch: 12 },
    { wch: 8 },
    { wch: 26 },
    { wch: 14 },
    { wch: 48 },
    { wch: 14 },
    { wch: 12 },
    { wch: 14 },
    { wch: 14 },
    { wch: 10 },
    { wch: 10 },
    { wch: 12 },
    { wch: 14 },
    { wch: 24 },
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "serviços selos");
  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  return new Uint8Array(out as ArrayBuffer);
}
