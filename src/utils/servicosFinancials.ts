import {
  normalizeArea,
  parseMoneyValue,
} from "../services/checklistClient";
import type { AreaItem, SeloItem, ServicoCatalogoItem, ServicoSeloItem } from "../types/checklist";
import {
  buildServicoIdentitySuffix,
  parseFlexibleExcelNumber,
} from "./excelServicosBatch";
import {
  createCanonicalSealLookupIndex,
  deriveUnitPriceFromRow,
  getItemQtdPrevista,
  getItemValorFinal,
  resolveCanonicalServicoSeal,
} from "./servicosGroup";

export const SELO_TETO_ORCAMENTO = 16200;

export interface CatalogoUnitPriceMap {
  byPair: Map<string, number>;
  byDesc: Map<string, number>;
}

export interface RowFinancialBreakdown {
  qtdOriginal: number;
  adicao: number;
  supressao: number;
  qtdFinal: number;
  unitPrice: number | null;
  valorOriginal: number;
  valorAdicao: number;
  valorSupressao: number;
  impactoLiquido: number;
  valorFinalCalculado: number;
  valorColW: number | null;
  unidadeLabel: string;
  isAppAdded: boolean;
}

export interface SeloItemWithFinance {
  item: ServicoSeloItem;
  fin: RowFinancialBreakdown;
  duplicatasIgnoradas?: number;
}

export interface SeloOrcamentoDetalhado {
  key: string;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  construtora: string;
  proprietario: string;
  status: "em_andamento" | "finalizado" | null;
  qtdItensTotal: number;
  qtdItensOriginais: number;
  qtdItensAdicionadosApp: number;
  qtdItensAlterados: number;
  totalAdicaoQtd: number;
  totalSupressaoQtd: number;
  valorOriginalTotal: number;
  valorAdicoesTotal: number;
  valorSupressoesTotal: number;
  impactoLiquidoTotal: number;
  valorFinalCalculadoTotal: number;
  valorColWTotal: number;
  hasValorFinal: boolean;
  duplicatasIgnoradas: number;
  valorDuplicadoIgnorado: number;
  teto: number;
  diferencaOriginal: number;
  percentualOriginal: number;
  isAcimaOriginal: boolean;
  diferencaCalculada: number;
  percentualCalculado: number;
  isAcimaCalculado: boolean;
  itens: SeloItemWithFinance[];
  itensAlterados: SeloItemWithFinance[];
}

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

function round3(n: number): number {
  return Math.round(n * 1000) / 1000;
}

function round4(n: number): number {
  return Math.round(n * 10000) / 10000;
}

function detectColLayout(item: ServicoSeloItem): {
  qIsQuantity: boolean;
  pVal: number | null;
  qVal: number | null;
  unidadeLabel: string;
} {
  const pRaw = String(item.colP?.valorFormatado || item.colP?.valor || "").trim();
  const pTitle = String(item.colP?.titulo || "").toLowerCase();
  const qTitle = String(item.colQ?.titulo || "").toLowerCase();
  const qLooksLikeQty = qTitle.includes("quant") || qTitle.includes("qtd");
  const pLooksLikeUnit = pTitle.includes("unid");
  const pVal = pLooksLikeUnit
    ? null
    : (parseFlexibleExcelNumber(item.colP?.valor ?? item.colP?.valorFormatado) ??
      parseMoneyValue(item.colP?.valor ?? item.colP?.valorFormatado));
  const qVal = qLooksLikeQty
    ? (parseFlexibleExcelNumber(item.colQ?.valor ?? item.colQ?.valorFormatado) ??
      parseMoneyValue(item.colQ?.valor ?? item.colQ?.valorFormatado))
    : parseMoneyValue(item.colQ?.valor ?? item.colQ?.valorFormatado);
  const qIsQuantity =
    (pLooksLikeUnit && qLooksLikeQty) ||
    (pVal === null &&
      qVal !== null &&
      (qLooksLikeQty || (!qTitle.includes("total") && !qTitle.includes("valor"))));

  const unidadeLabel = qIsQuantity && pRaw && pRaw !== "—" && pRaw !== "-" ? pRaw : "";
  return { qIsQuantity, pVal, qVal, unidadeLabel };
}

export function isRowAppAdded(row: ServicoSeloItem): boolean {
  const propCol = String(row.proprietarioColuna || "").trim().toUpperCase();
  if (propCol === "APP") return true;
  const log = String(row.logRegistro || "");
  if (/(?:servi[cç]o inclu[ií]do|novo servi[cç]o)\s+no\s+app/i.test(log)) {
    return true;
  }
  if ((row.rowNumber ?? 0) <= 0) {
    const pTitle = String(row.colP?.titulo || "").toLowerCase();
    const qTitle = String(itemColQTitle(row)).toLowerCase();
    const hasImportLog = /importado via excel/i.test(log);
    if (
      !hasImportLog &&
      !pTitle.includes("unid") &&
      !qTitle.includes("quant") &&
      !qTitle.includes("qtd") &&
      getItemValorFinal(row) === null
    ) {
      return true;
    }
  }
  return false;
}

function itemColQTitle(row: ServicoSeloItem): string {
  return String(row.colQ?.titulo || "");
}

function hasAppEditLog(row: ServicoSeloItem): boolean {
  return /\|\s*Adi[çc][ãa]o:/i.test(String(row.logRegistro || ""));
}

export interface ServicoOrigemInfo {
  kind: "planilha" | "excel" | "app";
  label: string;
  detail: string;
}

export function getServicoOrigemInfo(item: ServicoSeloItem): ServicoOrigemInfo {
  if (isRowAppAdded(item)) {
    return {
      kind: "app",
      label: "Incluído no app",
      detail: "Incluído no app",
    };
  }
  if ((item.rowNumber ?? 0) > 0) {
    return {
      kind: "planilha",
      label: `Planilha Google · L.${item.rowNumber}`,
      detail: `Planilha Google (L.${item.rowNumber})`,
    };
  }
  const log = String(item.logRegistro || "");
  const importMatch = log.match(/Importado via Excel(?:\s*\(([^)]+)\))?/i);
  const fileTag = importMatch?.[1]?.trim();
  return {
    kind: "excel",
    label: fileTag ? `Excel · ${fileTag}` : "Importado via Excel",
    detail: fileTag ? `Excel (${fileTag})` : "Importado via Excel",
  };
}

export interface SeloOrigemAudit {
  planilhaCount: number;
  planilhaValorOriginal: number;
  excelCount: number;
  excelValorOriginal: number;
  appCount: number;
  duplicateLineKeys: Set<string>;
  duplicateExtraCount: number;
  exactDuplicateGroups: Array<{
    key: string;
    tipo: string;
    descricao: string;
    count: number;
    extraCount: number;
    valorOriginalDuplicado: number;
    valorFinalDuplicado: number;
  }>;
  exactDuplicateExtraCount: number;
  exactDuplicateOriginalValue: number;
  exactDuplicateFinalValue: number;
}

export function getServicoAuditSourceKey(item: ServicoSeloItem): string {
  const origem = getServicoOrigemInfo(item);
  if (origem.kind === "planilha") return "planilha-google";
  if (origem.kind === "excel") return `excel:${origem.label}`;
  return "app";
}

export function buildServicoDuplicateLineKey(
  tipo: string,
  descricao: string,
  quantidade: number,
  identity?: {
    laudo?: string | null;
    itemNumero?: string | null;
    codigoSinapi?: string | null;
  },
): string {
  const suffix = identity ? buildServicoIdentitySuffix(identity) : "";
  return JSON.stringify([
    normalizeArea(tipo),
    normalizeArea(descricao),
    round3(quantidade).toFixed(3),
    suffix,
  ]);
}

export function auditSeloOrigemAndDuplicates(
  orc: Pick<SeloOrcamentoDetalhado, "itens">,
): SeloOrigemAudit {
  let planilhaCount = 0;
  let planilhaValorOriginal = 0;
  let excelCount = 0;
  let excelValorOriginal = 0;
  let appCount = 0;
  const lineGroups = new Map<string, Map<string, number>>();
  const exactLineGroups = new Map<
    string,
    {
      tipo: string;
      descricao: string;
      lineKey: string;
      count: number;
      countsBySource: Map<string, number>;
      valorOriginal: number;
      valorFinal: number;
    }
  >();

  for (const { item, fin } of orc.itens) {
    const origem = getServicoOrigemInfo(item);
    if (origem.kind === "planilha") {
      planilhaCount += 1;
      planilhaValorOriginal = round2(planilhaValorOriginal + fin.valorOriginal);
    } else if (origem.kind === "excel") {
      excelCount += 1;
      excelValorOriginal = round2(excelValorOriginal + fin.valorOriginal);
    } else {
      appCount += 1;
    }
    const descNorm = normalizeArea(item.colO?.valorFormatado || "");
    const tipo = String(item.colM?.valorFormatado || "").trim();
    const descricao = String(item.colO?.valorFormatado || "").trim();
    if (descNorm) {
      const sourceKey = getServicoAuditSourceKey(item);
      const identitySuffix = buildServicoIdentitySuffix({
        laudo: item.laudo,
        itemNumero: item.itemNumero,
        codigoSinapi: item.codigoSinapi,
      });
      const lineKey = buildServicoDuplicateLineKey(tipo, descricao, fin.qtdOriginal, {
        laudo: item.laudo,
        itemNumero: item.itemNumero,
        codigoSinapi: item.codigoSinapi,
      });
      const lineCounts = lineGroups.get(lineKey) || new Map<string, number>();
      lineCounts.set(sourceKey, (lineCounts.get(sourceKey) ?? 0) + 1);
      lineGroups.set(lineKey, lineCounts);
      const fingerprint = JSON.stringify([
        normalizeArea(tipo),
        descNorm,
        identitySuffix,
        round3(fin.qtdOriginal),
        fin.unitPrice === null ? null : round4(fin.unitPrice),
        round2(fin.valorOriginal),
        round3(fin.adicao),
        round3(fin.supressao),
        round2(fin.valorFinalCalculado),
        fin.valorColW === null ? null : round2(fin.valorColW),
      ]);
      const group = exactLineGroups.get(fingerprint);
      if (group) {
        group.count += 1;
        group.countsBySource.set(
          sourceKey,
          (group.countsBySource.get(sourceKey) ?? 0) + 1,
        );
      } else {
        const countsBySource = new Map<string, number>([[sourceKey, 1]]);
        exactLineGroups.set(fingerprint, {
          tipo,
          descricao,
          lineKey,
          count: 1,
          countsBySource,
          valorOriginal: round2(fin.valorOriginal),
          valorFinal: round2(fin.valorFinalCalculado),
        });
      }
    }
  }

  const duplicateLineKeys = new Set<string>();
  let duplicateExtraCount = 0;
  for (const [lineKey, countsBySource] of lineGroups.entries()) {
    const totalCount = Array.from(countsBySource.values()).reduce(
      (sum, count) => sum + count,
      0,
    );
    const largestSameSourceCount = Math.max(...countsBySource.values());
    const extraCount = totalCount - largestSameSourceCount;
    if (extraCount > 0) {
      duplicateLineKeys.add(lineKey);
      duplicateExtraCount += extraCount;
    }
  }

  const exactDuplicateGroups: SeloOrigemAudit["exactDuplicateGroups"] = [];
  let exactDuplicateExtraCount = 0;
  let exactDuplicateOriginalValue = 0;
  let exactDuplicateFinalValue = 0;
  for (const [key, group] of exactLineGroups) {
    const largestSameSourceCount = Math.max(...group.countsBySource.values());
    const extraCount = group.count - largestSameSourceCount;
    if (extraCount <= 0) continue;
    duplicateLineKeys.add(group.lineKey);
    exactDuplicateGroups.push({
      key,
      tipo: group.tipo,
      descricao: group.descricao,
      count: group.count,
      extraCount,
      valorOriginalDuplicado: round2(group.valorOriginal * extraCount),
      valorFinalDuplicado: round2(group.valorFinal * extraCount),
    });
    exactDuplicateExtraCount += extraCount;
    exactDuplicateOriginalValue = round2(
      exactDuplicateOriginalValue + group.valorOriginal * extraCount,
    );
    exactDuplicateFinalValue = round2(
      exactDuplicateFinalValue + group.valorFinal * extraCount,
    );
  }

  return {
    planilhaCount,
    planilhaValorOriginal,
    excelCount,
    excelValorOriginal,
    appCount,
    duplicateLineKeys,
    duplicateExtraCount,
    exactDuplicateGroups,
    exactDuplicateExtraCount,
    exactDuplicateOriginalValue,
    exactDuplicateFinalValue,
  };
}

export function buildCatalogoUnitPriceMap(
  remoteCatalogo: ServicoCatalogoItem[],
  servicosCache: ServicoSeloItem[] = [],
): CatalogoUnitPriceMap {
  const byPair = new Map<string, number>();
  const byDesc = new Map<string, number>();

  for (const item of remoteCatalogo) {
    if (
      typeof item.valorUnitario !== "number" ||
      !Number.isFinite(item.valorUnitario) ||
      item.valorUnitario <= 0
    ) {
      continue;
    }
    const descNorm = normalizeArea(item.descricao || "");
    if (!descNorm) continue;
    const tipoNorm = normalizeArea(item.tipo || "");
    if (tipoNorm && !byPair.has(`${tipoNorm}::${descNorm}`)) {
      byPair.set(`${tipoNorm}::${descNorm}`, item.valorUnitario);
    }
    if (!byDesc.has(descNorm)) {
      byDesc.set(descNorm, item.valorUnitario);
    }
  }

  // Primeiro prioriza linhas originais sem edição (Coluna W / Valor Total é exato para unitário)
  const sortedCache = [...servicosCache].sort((a, b) => {
    const aClean = Number(a.adicao ?? 0) === 0 && Number(a.supressao ?? 0) === 0 ? 0 : 1;
    const bClean = Number(b.adicao ?? 0) === 0 && Number(b.supressao ?? 0) === 0 ? 0 : 1;
    return aClean - bClean;
  });

  // Complementa com linhas sincronizadas (não pendentes e não incluídas no app) para serviços ausentes no catálogo
  for (const row of sortedCache) {
    if (row._pending || isRowAppAdded(row)) continue;
    const descNorm = normalizeArea(row.colO?.valorFormatado || "");
    if (!descNorm) continue;
    const tipoNorm = normalizeArea(row.colM?.valorFormatado || "");
    const { qIsQuantity, pVal, qVal } = detectColLayout(row);
    const adicao = Number(row.adicao ?? 0);
    const supressao = Number(row.supressao ?? 0);
    let unit: number | null = null;
    if (
      typeof row.precoUnitario === "number" &&
      Number.isFinite(row.precoUnitario) &&
      row.precoUnitario > 0
    ) {
      unit = round4(row.precoUnitario);
    } else if (!qIsQuantity && pVal !== null && pVal > 0 && qVal !== null && qVal > 0) {
      unit = round4(qVal / pVal);
    } else if (adicao === 0 && supressao === 0) {
      const vf = getItemValorFinal(row);
      const qty = getItemQtdPrevista(row);
      if (vf !== null && vf > 0 && qty > 0) {
        unit = round4(vf / qty);
      }
    } else if (row.rowNumber > 0 || !hasAppEditLog(row)) {
      unit = deriveUnitPriceFromRow(row);
    }
    if (unit === null || unit <= 0) continue;
    if (tipoNorm && !byPair.has(`${tipoNorm}::${descNorm}`)) {
      byPair.set(`${tipoNorm}::${descNorm}`, unit);
    }
    if (!byDesc.has(descNorm)) {
      byDesc.set(descNorm, unit);
    }
  }

  return { byPair, byDesc };
}

export function resolveSafeUnitPrice(
  row: ServicoSeloItem,
  catalogoUnitPriceMap?: CatalogoUnitPriceMap,
  sameSealUnitPriceMap?: CatalogoUnitPriceMap,
): number | null {
  // 0. Preço unitário gravado diretamente da planilha Excel enviada: máxima prioridade e sem sobrescrita pelo catálogo
  if (
    typeof row.precoUnitario === "number" &&
    Number.isFinite(row.precoUnitario) &&
    row.precoUnitario > 0
  ) {
    return round4(row.precoUnitario);
  }

  const { qIsQuantity, pVal, qVal } = detectColLayout(row);
  const isAppAdded = isRowAppAdded(row);
  const adicao = Math.max(0, round2(Number(row.adicao ?? 0)));
  const supressao = Math.max(0, round2(Number(row.supressao ?? 0)));
  const vf = getItemValorFinal(row);
  const qtdOriginal = isAppAdded ? 0 : Math.max(0, round3(getItemQtdPrevista(row)));

  // 1. Para linhas originais no layout [Col P = Qtd, Col Q = Total Inicial], Q / P é exato da composição original
  if (!isAppAdded && !qIsQuantity && pVal !== null && pVal > 0 && qVal !== null && qVal > 0) {
    return round4(qVal / pVal);
  }

  // 2. Para linhas originais sem edição no layout [Col P = Unid, Col Q = Qtd, Col W = Valor Total], W / Qtd é exato da própria linha (Excel ou Sheets)
  if (
    !isAppAdded &&
    qIsQuantity &&
    adicao === 0 &&
    supressao === 0 &&
    qtdOriginal > 0 &&
    vf !== null &&
    vf > 0
  ) {
    return round4(vf / qtdOriginal);
  }

  // 3. Para linhas importadas via Excel que receberam adição/supressão no app, o valor_final salvo na importação era o total original (antes do aditivo no app)
  if (
    !isAppAdded &&
    qIsQuantity &&
    (row.rowNumber ?? 0) <= 0 &&
    hasAppEditLog(row) &&
    qtdOriginal > 0 &&
    vf !== null &&
    vf > 0
  ) {
    return round4(vf / qtdOriginal);
  }

  // 3.5. Preço unitário vindo de outra linha original do MESMO selo / mesmo proprietário (antes do catálogo global!)
  if (sameSealUnitPriceMap) {
    const descNorm = normalizeArea(row.colO?.valorFormatado || "");
    if (descNorm) {
      const tipoNorm = normalizeArea(row.colM?.valorFormatado || "");
      const fromSameSeal =
        (tipoNorm ? sameSealUnitPriceMap.byPair.get(`${tipoNorm}::${descNorm}`) : undefined) ??
        sameSealUnitPriceMap.byDesc.get(descNorm) ??
        null;
      if (fromSameSeal !== null && fromSameSeal > 0) {
        return fromSameSeal;
      }
    }
  }

  // 4. Catálogo oficial da aba 'serviços' + irmãos sincronizados (não é afetado por edições _pending em fila offline)
  if (catalogoUnitPriceMap) {
    const descNorm = normalizeArea(row.colO?.valorFormatado || "");
    if (descNorm) {
      const tipoNorm = normalizeArea(row.colM?.valorFormatado || "");
      const fromCat =
        (tipoNorm ? catalogoUnitPriceMap.byPair.get(`${tipoNorm}::${descNorm}`) : undefined) ??
        catalogoUnitPriceMap.byDesc.get(descNorm) ??
        null;
      if (fromCat !== null && fromCat > 0) {
        return fromCat;
      }
    }
  }

  // 5. Para linhas incluídas no app que gravaram Qtd (P) e Total (Q) de referência
  if (isAppAdded && !qIsQuantity && pVal !== null && pVal > 0 && qVal !== null && qVal > 0) {
    return round4(qVal / pVal);
  }

  // 6. Fallback pela Coluna W quando a linha do Google Sheets não está pendente ou quando a alteração já veio no Excel
  if (!isAppAdded && (!row._pending || (row.rowNumber ?? 0) <= 0)) {
    const derived = deriveUnitPriceFromRow(row);
    if (derived !== null && derived > 0) {
      return derived;
    }
  }

  // 7. Se a linha está pendente sem catálogo, mas adicao == 0 e supressao == 0, Col W / qtdOriginal continua válida
  if (!isAppAdded && adicao === 0 && supressao === 0) {
    const derived = deriveUnitPriceFromRow(row);
    if (derived !== null && derived > 0) {
      return derived;
    }
  }

  return null;
}

export function computeRowFinancialBreakdown(
  row: ServicoSeloItem,
  catalogoUnitPriceMap?: CatalogoUnitPriceMap,
  sameSealUnitPriceMap?: CatalogoUnitPriceMap,
): RowFinancialBreakdown {
  const isAppAdded = isRowAppAdded(row);
  const { qIsQuantity, qVal, unidadeLabel } = detectColLayout(row);
  const qtdOriginal = isAppAdded ? 0 : Math.max(0, round3(getItemQtdPrevista(row)));
  const adicao = Math.max(0, round3(Number(row.adicao ?? 0)));
  const supressao = Math.max(0, round3(Number(row.supressao ?? 0)));
  const qtdFinal = Math.max(0, round3(qtdOriginal + adicao - supressao));

  const unitPrice = resolveSafeUnitPrice(row, catalogoUnitPriceMap, sameSealUnitPriceMap);
  const vf = getItemValorFinal(row);

  let valorOriginal = 0;
  if (isAppAdded) {
    valorOriginal = 0;
  } else if (!qIsQuantity && qVal !== null) {
    valorOriginal = round2(qVal);
  } else if (adicao === 0 && supressao === 0 && vf !== null) {
    valorOriginal = vf;
  } else if ((row.rowNumber ?? 0) <= 0 && hasAppEditLog(row) && vf !== null) {
    valorOriginal = vf;
  } else if (unitPrice !== null && unitPrice > 0) {
    valorOriginal = round2(qtdOriginal * unitPrice);
  } else if (vf !== null) {
    valorOriginal = vf;
  }

  const valorAdicao = unitPrice !== null && unitPrice > 0 ? round2(adicao * unitPrice) : 0;
  const valorSupressao = unitPrice !== null && unitPrice > 0 ? round2(supressao * unitPrice) : 0;
  const impactoLiquido = round2(valorAdicao - valorSupressao);
  const isUneditedExcelImport =
    !isAppAdded &&
    (row.rowNumber ?? 0) <= 0 &&
    String(row.proprietarioColuna || "").trim().toUpperCase() === "C" &&
    !hasAppEditLog(row);

  let valorFinalCalculado: number;
  if (isUneditedExcelImport && vf !== null) {
    valorFinalCalculado = vf;
  } else if (
    !isAppAdded &&
    adicao === 0 &&
    supressao === 0 &&
    vf !== null &&
    (qIsQuantity || Math.abs(vf - valorOriginal) < 0.05)
  ) {
    valorFinalCalculado = vf;
  } else if (unitPrice !== null && unitPrice > 0) {
    valorFinalCalculado = Math.max(0, round2(valorOriginal + valorAdicao - valorSupressao));
  } else if (vf !== null) {
    valorFinalCalculado = vf;
  } else {
    valorFinalCalculado = valorOriginal;
  }

  return {
    qtdOriginal,
    adicao,
    supressao,
    qtdFinal,
    unitPrice: unitPrice !== null && unitPrice > 0 ? round2(unitPrice) : null,
    valorOriginal,
    valorAdicao,
    valorSupressao,
    impactoLiquido,
    valorFinalCalculado,
    valorColW: vf,
    unidadeLabel,
    isAppAdded,
  };
}

function getRowRevisionTimestamp(row: ServicoSeloItem): number {
  const updatedAt = Date.parse(String(row.updated_at || ""));
  if (Number.isFinite(updatedAt)) return updatedAt;

  const match = String(row.logRegistro || "").match(
    /\[(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{2}):(\d{2}))?\]/,
  );
  if (!match) return 0;

  const [, day, month, year, hour = "0", minute = "0"] = match;
  return Date.UTC(Number(year), Number(month) - 1, Number(day), Number(hour), Number(minute));
}

interface DuplicateServiceRows {
  duplicateIndexes: Set<number>;
  duplicateInfoByIndex: Map<number, { count: number; valueIgnored: number }>;
  consolidatedRows: Map<number, ServicoSeloItem>;
}

export interface ConsolidatedSeloServiceRow {
  item: ServicoSeloItem;
  originalIndex: number;
  duplicatesIgnored: number;
  valueIgnored: number;
}

function findDuplicateServiceRows(
  servicos: ServicoSeloItem[],
  sealIndex: ReturnType<typeof createCanonicalSealLookupIndex>,
  catalogoUnitPriceMap?: CatalogoUnitPriceMap,
): DuplicateServiceRows {
  type IndexedEntry = {
    index: number;
    row: ServicoSeloItem;
    fin: RowFinancialBreakdown;
    sealKey: string;
    tipoNorm: string;
    description: string;
    unitNorm: string;
    qtdRounded: string;
    unitPriceKey: string;
    valOrigRounded: string;
  };
  const groups = new Map<string, IndexedEntry[]>();
  const evaluated: IndexedEntry[] = [];

  servicos.forEach((row, index) => {
    if (row._conflict || isRowAppAdded(row)) return;
    const description = normalizeArea(row.colO?.valorFormatado || "");
    if (!description) return;

    const fin = computeRowFinancialBreakdown(row, catalogoUnitPriceMap);
    const sealKey = resolveCanonicalServicoSeal(row, sealIndex).key;
    const tipoNorm = normalizeArea(row.colM?.valorFormatado || "");
    const unitNorm = normalizeArea(fin.unidadeLabel);
    const qtdRounded = String(round3(fin.qtdOriginal));
    const unitPriceKey = fin.unitPrice === null ? "" : String(round4(fin.unitPrice));
    const valOrigRounded = String(round2(fin.valorOriginal));
    const identitySuffix = buildServicoIdentitySuffix({
      laudo: row.laudo,
      itemNumero: row.itemNumero,
      codigoSinapi: row.codigoSinapi,
    });
    const entry: IndexedEntry = {
      index,
      row,
      fin,
      sealKey,
      tipoNorm,
      description,
      unitNorm,
      qtdRounded,
      unitPriceKey,
      valOrigRounded,
    };
    evaluated.push(entry);
    const key = `${sealKey}\u0001${normalizeArea(row.proprietario || "")}\u0001${tipoNorm}\u0001${description}\u0001${identitySuffix}\u0001${unitNorm}\u0001${qtdRounded}\u0001${unitPriceKey}\u0001${valOrigRounded}`;
    const group = groups.get(key);
    if (group) group.push(entry);
    else groups.set(key, [entry]);
  });

  const duplicateIndexes = new Set<number>();
  const duplicateInfoByIndex = new Map<number, { count: number; valueIgnored: number }>();
  const consolidatedRows = new Map<number, ServicoSeloItem>();

  const hasAnyIdentityMetadata = (row: ServicoSeloItem): boolean =>
    Boolean(
      String(row.laudo || "").trim() ||
        String(row.itemNumero || "").trim() ||
        String(row.codigoSinapi || "").trim(),
    );

  const consolidateCluster = (
    cluster: Array<{ index: number; row: ServicoSeloItem; fin: RowFinancialBreakdown }>,
    preferPopulatedMetadata: boolean,
  ) => {
    if (cluster.length < 2) return;

    const latestExcelTimestamp = (row: ServicoSeloItem) =>
      getServicoOrigemInfo(row).kind === "excel" ? getRowRevisionTimestamp(row) : 0;
    cluster.sort((a, b) => {
      const aEdited = a.fin.adicao > 0 || a.fin.supressao > 0;
      const bEdited = b.fin.adicao > 0 || b.fin.supressao > 0;
      if (aEdited !== bEdited) return aEdited ? -1 : 1;
      if (preferPopulatedMetadata) {
        const aHasMeta = hasAnyIdentityMetadata(a.row);
        const bHasMeta = hasAnyIdentityMetadata(b.row);
        if (aHasMeta !== bHasMeta) return aHasMeta ? -1 : 1;
      }
      if (Boolean(a.row._pending) !== Boolean(b.row._pending)) {
        return a.row._pending ? -1 : 1;
      }
      const aOrigin = getServicoOrigemInfo(a.row).kind;
      const bOrigin = getServicoOrigemInfo(b.row).kind;
      if (aOrigin !== bOrigin) {
        const rank = preferPopulatedMetadata
          ? { excel: 0, planilha: 1, app: 2 }
          : { planilha: 0, excel: 1, app: 2 };
        return rank[aOrigin] - rank[bOrigin];
      }
      const timestampDiff = latestExcelTimestamp(b.row) - latestExcelTimestamp(a.row);
      return timestampDiff || a.index - b.index;
    });

    const winner = cluster[0];
    let mergedAdicao = winner.fin.adicao;
    let mergedSupressao = winner.fin.supressao;
    const absorbed: Array<{ index: number; row: ServicoSeloItem; fin: RowFinancialBreakdown }> = [];

    for (const candidate of cluster.slice(1)) {
      const adicaoConflict =
        candidate.fin.adicao > 0 &&
        mergedAdicao > 0 &&
        Math.abs(candidate.fin.adicao - mergedAdicao) > 0.0005;
      const supressaoConflict =
        candidate.fin.supressao > 0 &&
        mergedSupressao > 0 &&
        Math.abs(candidate.fin.supressao - mergedSupressao) > 0.0005;
      // Não descarta edições independentes conflitantes com Math.max:
      // linhas com adições ou supressões não-zero divergentes permanecem separadas para revisão.
      if (adicaoConflict || supressaoConflict) {
        continue;
      }
      if (candidate.fin.adicao > 0 && mergedAdicao === 0) {
        mergedAdicao = candidate.fin.adicao;
      }
      if (candidate.fin.supressao > 0 && mergedSupressao === 0) {
        mergedSupressao = candidate.fin.supressao;
      }
      absorbed.push(candidate);
    }

    if (absorbed.length === 0) return;

    const needsEditMarker =
      (mergedAdicao > 0 || mergedSupressao > 0) && !hasAppEditLog(winner.row);
    const consolidatedRow =
      mergedAdicao !== winner.fin.adicao ||
      mergedSupressao !== winner.fin.supressao ||
      needsEditMarker
        ? {
            ...winner.row,
            adicao: mergedAdicao,
            supressao: mergedSupressao,
            logRegistro: `${winner.row.logRegistro || ""} | Adição: ${mergedAdicao}; Supressão: ${mergedSupressao} (consolidado de linhas idênticas)`,
          }
        : winner.row;
    const consolidatedFin = computeRowFinancialBreakdown(
      consolidatedRow,
      catalogoUnitPriceMap,
    );
    const prevInfo = duplicateInfoByIndex.get(winner.index);
    const valueIgnored = round2(
      (prevInfo?.valueIgnored ?? 0) +
        winner.fin.valorFinalCalculado +
        absorbed.reduce((sum, item) => sum + item.fin.valorFinalCalculado, 0) -
        consolidatedFin.valorFinalCalculado,
    );

    consolidatedRows.set(winner.index, consolidatedRow);
    duplicateInfoByIndex.set(winner.index, {
      count: (prevInfo?.count ?? 0) + absorbed.length,
      valueIgnored,
    });
    absorbed.forEach(({ index }) => duplicateIndexes.add(index));
  };

  // Passagem 1: correspondência estrita (inclui proprietário e laudo/item/SINAPI).
  for (const group of groups.values()) {
    consolidateCluster(group, false);
  }

  // Passagem 2: concilia linhas legadas sem metadados (ex.: Planilha Google antiga ou Excel pré-SINAPI)
  // reutilizando os campos já calculados na Passagem 1 (sem recomputar milhares de regexes).
  const crossOriginBuckets = new Map<string, IndexedEntry[]>();
  for (const entry of evaluated) {
    if (duplicateIndexes.has(entry.index)) continue;
    const updatedRow = consolidatedRows.get(entry.index);
    const effective =
      updatedRow && updatedRow !== entry.row
        ? {
            ...entry,
            row: updatedRow,
            fin: computeRowFinancialBreakdown(updatedRow, catalogoUnitPriceMap),
          }
        : entry;
    const looseKey = `${effective.sealKey}\u0001${effective.tipoNorm}\u0001${effective.description}\u0001${effective.unitNorm}\u0001${effective.qtdRounded}\u0001${effective.unitPriceKey}\u0001${effective.valOrigRounded}`;
    const list = crossOriginBuckets.get(looseKey);
    if (list) list.push(effective);
    else crossOriginBuckets.set(looseKey, [effective]);
  }

  for (const bucket of crossOriginBuckets.values()) {
    if (bucket.length < 2) continue;
    const populated = bucket.filter((entry) => hasAnyIdentityMetadata(entry.row));
    const blank = bucket.filter((entry) => !hasAnyIdentityMetadata(entry.row));
    // Só concilia automaticamente quando há linhas sem metadados e linhas com metadados preenchidos
    // (ou origens mistas planilha × excel), preservando linhas distintas com metadados próprios.
    if (populated.length > 0 && blank.length > 0) {
      const pairCount = Math.min(populated.length, blank.length);
      for (let i = 0; i < pairCount; i += 1) {
        consolidateCluster([populated[i], blank[i]], true);
      }
      continue;
    }
    const planilhaRows = bucket.filter(
      (entry) => getServicoOrigemInfo(entry.row).kind === "planilha",
    );
    const excelRows = bucket.filter(
      (entry) => getServicoOrigemInfo(entry.row).kind === "excel",
    );
    if (planilhaRows.length > 0 && excelRows.length > 0) {
      const pairCount = Math.min(planilhaRows.length, excelRows.length);
      for (let i = 0; i < pairCount; i += 1) {
        consolidateCluster([excelRows[i], planilhaRows[i]], true);
      }
    }
  }

  return { duplicateIndexes, duplicateInfoByIndex, consolidatedRows };
}

export function consolidateSeloServiceRows(params: {
  servicos: ServicoSeloItem[];
  areas?: AreaItem[];
  selosReferencia?: SeloItem[];
  catalogoUnitPriceMap?: CatalogoUnitPriceMap;
}): ConsolidatedSeloServiceRow[] {
  const sealIndex = createCanonicalSealLookupIndex(
    params.areas ?? [],
    params.selosReferencia ?? [],
  );
  const duplicates = findDuplicateServiceRows(
    params.servicos,
    sealIndex,
    params.catalogoUnitPriceMap,
  );

  return params.servicos.flatMap((row, originalIndex) => {
    if (duplicates.duplicateIndexes.has(originalIndex)) return [];
    const duplicateInfo = duplicates.duplicateInfoByIndex.get(originalIndex);
    return [
      {
        item: duplicates.consolidatedRows.get(originalIndex) || row,
        originalIndex,
        duplicatesIgnored: duplicateInfo?.count ?? 0,
        valueIgnored: duplicateInfo?.valueIgnored ?? 0,
      },
    ];
  });
}

export function buildSelosFinancialSummaries(params: {
  servicos: ServicoSeloItem[];
  catalogoUnitPriceMap?: CatalogoUnitPriceMap;
  areas?: AreaItem[];
  selosReferencia?: SeloItem[];
  teto?: number;
}): SeloOrcamentoDetalhado[] {
  const teto = params.teto ?? SELO_TETO_ORCAMENTO;
  const sealIndex = createCanonicalSealLookupIndex(
    params.areas ?? [],
    params.selosReferencia ?? [],
  );
  const consolidatedRows = consolidateSeloServiceRows(params);

  const map = new Map<
    string,
    {
      key: string;
      numeroSelo: string;
      localizacao: string;
      poligonal: string;
      construtora: string;
      proprietario: string;
      status: "em_andamento" | "finalizado" | null;
      qtdItensOriginais: number;
      qtdItensAdicionadosApp: number;
      qtdItensAlterados: number;
      totalAdicaoQtd: number;
      totalSupressaoQtd: number;
      valorOriginalTotal: number;
      valorAdicoesTotal: number;
      valorSupressoesTotal: number;
      valorFinalCalculadoTotal: number;
      valorColWTotal: number;
      hasValorFinal: boolean;
      duplicatasIgnoradas: number;
      valorDuplicadoIgnorado: number;
      itens: SeloItemWithFinance[];
      itensAlterados: SeloItemWithFinance[];
    }
  >();

  // Pré-constrói mapa de preços unitários exclusivamente das linhas originais de cada selo
  // para garantir que adições/supressões usem o preço do próprio selo antes do catálogo global.
  const sameSealUnitMaps = new Map<string, CatalogoUnitPriceMap>();
  for (const consolidatedRow of consolidatedRows) {
    const { item } = consolidatedRow;
    if (isRowAppAdded(item)) continue;
    const descNorm = normalizeArea(item.colO?.valorFormatado || "");
    if (!descNorm) continue;
    const ownUnit = resolveSafeUnitPrice(item);
    if (ownUnit === null || ownUnit <= 0) continue;
    const resolved = resolveCanonicalServicoSeal(item, sealIndex);
    const key = resolved.key;
    let sealMap = sameSealUnitMaps.get(key);
    if (!sealMap) {
      sealMap = { byPair: new Map(), byDesc: new Map() };
      sameSealUnitMaps.set(key, sealMap);
    }
    const tipoNorm = normalizeArea(item.colM?.valorFormatado || "");
    if (tipoNorm && !sealMap.byPair.has(`${tipoNorm}::${descNorm}`)) {
      sealMap.byPair.set(`${tipoNorm}::${descNorm}`, ownUnit);
    }
    if (!sealMap.byDesc.has(descNorm)) {
      sealMap.byDesc.set(descNorm, ownUnit);
    }
  }

  for (const consolidatedRow of consolidatedRows) {
    const { item, originalIndex: index } = consolidatedRow;
    const resolved = resolveCanonicalServicoSeal(item, sealIndex);
    const key = resolved.key;

    let entry = map.get(key);
    if (!entry) {
      entry = {
        key,
        numeroSelo: resolved.numeroSelo,
        localizacao: resolved.localizacao,
        poligonal: resolved.poligonal,
        construtora: resolved.construtora,
        proprietario: String(item.proprietario || "").trim(),
        status: resolved.matchedSelo?.status ?? null,
        qtdItensOriginais: 0,
        qtdItensAdicionadosApp: 0,
        qtdItensAlterados: 0,
        totalAdicaoQtd: 0,
        totalSupressaoQtd: 0,
        valorOriginalTotal: 0,
        valorAdicoesTotal: 0,
        valorSupressoesTotal: 0,
        valorFinalCalculadoTotal: 0,
        valorColWTotal: 0,
        hasValorFinal: false,
        duplicatasIgnoradas: 0,
        valorDuplicadoIgnorado: 0,
        itens: [],
        itensAlterados: [],
      };
      map.set(key, entry);
    }

    if (!entry.proprietario && item.proprietario) {
      entry.proprietario = String(item.proprietario).trim();
    }

    const fin = computeRowFinancialBreakdown(
      item,
      params.catalogoUnitPriceMap,
      sameSealUnitMaps.get(key),
    );
    const wrapped: SeloItemWithFinance = {
      item,
      fin,
      ...(consolidatedRow.duplicatesIgnored > 0
        ? { duplicatasIgnoradas: consolidatedRow.duplicatesIgnored }
        : {}),
    };
    entry.itens.push(wrapped);
    if (consolidatedRow.duplicatesIgnored > 0) {
      entry.duplicatasIgnoradas += consolidatedRow.duplicatesIgnored;
      entry.valorDuplicadoIgnorado = round2(
        entry.valorDuplicadoIgnorado + consolidatedRow.valueIgnored,
      );
    }

    if (fin.isAppAdded) {
      entry.qtdItensAdicionadosApp += 1;
    } else {
      entry.qtdItensOriginais += 1;
    }

    if (fin.adicao > 0 || fin.supressao > 0) {
      entry.qtdItensAlterados += 1;
      entry.itensAlterados.push(wrapped);
    }

    entry.totalAdicaoQtd = round2(entry.totalAdicaoQtd + fin.adicao);
    entry.totalSupressaoQtd = round2(entry.totalSupressaoQtd + fin.supressao);
    entry.valorOriginalTotal = round2(entry.valorOriginalTotal + fin.valorOriginal);
    entry.valorAdicoesTotal = round2(entry.valorAdicoesTotal + fin.valorAdicao);
    entry.valorSupressoesTotal = round2(entry.valorSupressoesTotal + fin.valorSupressao);
    entry.valorFinalCalculadoTotal = round2(
      entry.valorFinalCalculadoTotal + fin.valorFinalCalculado,
    );
    if (fin.valorColW !== null) {
      entry.valorColWTotal = round2(entry.valorColWTotal + fin.valorColW);
      entry.hasValorFinal = true;
    } else if (fin.valorOriginal > 0 || fin.valorFinalCalculado > 0) {
      entry.hasValorFinal = true;
    }
  }

  return Array.from(map.values())
    .map((g) => {
      const impactoLiquidoTotal = round2(g.valorAdicoesTotal - g.valorSupressoesTotal);
      const diferencaOriginal = round2(g.valorOriginalTotal - teto);
      const percentualOriginal = Math.round((g.valorOriginalTotal / teto) * 1000) / 10;
      const diferencaCalculada = round2(g.valorFinalCalculadoTotal - teto);
      const percentualCalculado = Math.round((g.valorFinalCalculadoTotal / teto) * 1000) / 10;

      return {
        ...g,
        qtdItensTotal: g.itens.length,
        impactoLiquidoTotal,
        teto,
        diferencaOriginal,
        percentualOriginal,
        isAcimaOriginal: g.valorOriginalTotal > teto,
        diferencaCalculada,
        percentualCalculado,
        isAcimaCalculado: g.valorFinalCalculadoTotal > teto,
      };
    })
    .sort((a, b) => {
      const locCmp = a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" });
      if (locCmp !== 0) return locCmp;
      const polyCmp = a.poligonal.localeCompare(b.poligonal, "pt-BR", {
        numeric: true,
        sensitivity: "base",
      });
      if (polyCmp !== 0) return polyCmp;
      return a.numeroSelo.localeCompare(b.numeroSelo, "pt-BR", {
        numeric: true,
        sensitivity: "base",
      });
    });
}
