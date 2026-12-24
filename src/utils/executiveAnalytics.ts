import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
  todayIsoDate,
} from "../services/checklistClient";
import type {
  AreaItem,
  MoradorCpfItem,
  PoligonalItem,
  SeloItem,
  ServicoSeloItem,
} from "../types/checklist";
import { extractDocumentFilenameMetadataFromLog } from "./documentFilenameParser";
import { formatCpfDigits } from "./pdfFirstPageReader";
import { resolveAreaByLocationName } from "./areaResolution";
import {
  type CatalogoUnitPriceMap,
  buildCatalogoUnitPriceMap,
  computeRowFinancialBreakdown,
  consolidateSeloServiceRows,
  getServicoOrigemInfo,
  isRowAppAdded,
  resolveSafeUnitPrice,
} from "./servicosFinancials";

export { resolveAreaByLocationName } from "./areaResolution";

export const SELO_TETO_ORCAMENTO = 16200;

export function getServicoValorFinal(item: ServicoSeloItem): number | null {
  if (typeof item.valorFinal === "number" && Number.isFinite(item.valorFinal)) {
    return Math.round(item.valorFinal * 100) / 100;
  }
  return parseMoneyValue(item.colW?.valor ?? item.colW?.valorFormatado);
}

function daysBetweenIso(start: string, end: string): number {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) return 0;
  const startMs = new Date(`${start}T00:00:00Z`).getTime();
  const endMs = new Date(`${end}T00:00:00Z`).getTime();
  return Math.max(0, Math.round((endMs - startMs) / 86400000));
}

export function addDaysToIso(isoDate: string, days: number): string {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return isoDate;
  const ms = new Date(`${isoDate}T00:00:00Z`).getTime() + Math.round(days) * 86400000;
  const d = new Date(ms);
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

export interface SeloOrcamentoAuditado {
  key: string;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  construtora: string;
  proprietario: string;
  status: "em_andamento" | "finalizado" | null;
  valorFinalTotal: number;
  teto: number;
  excedente: number;
  percentualTeto: number;
  isAcima: boolean;
  qtdItens: number;
  duplicatasIgnoradas?: number;
  valorDuplicadoIgnorado?: number;
  valorCalculadoTotal?: number;
  valorCalculadoComWTotal?: number;
  linhasImportadasSemW?: number;
  valorOriginalTotal?: number;
  valorAdicoesTotal?: number;
  valorSupressoesTotal?: number;
  valorColWTotal?: number;
  divergenciaColW?: boolean;
  planilhaCount?: number;
  excelCount?: number;
  qtdArquivosExcel?: number;
  origensMixtas?: boolean;
  origensResumo?: string;
  servicoIds?: string[];
  cpfDigits?: string;
  cpfDigitsList?: string[];
  cpfFormatted?: string;
  cpfOrigem?: "cadastro" | "excel_log" | "nao_localizado";
}

export interface SelosOrcamentoResumo {
  tetoValor: number;
  totalAuditados: number;
  totalConformes: number;
  totalAcimaTeto: number;
  semValorFinalCount: number;
  totalOrcado: number;
  totalRealizado: number;
  totalExcedente: number;
  totalEconomia: number;
  saldoLiquido: number;
  percentualConsumido: number;
  projetoEstourou: boolean;
  maiorValor: number | null;
  selosAcimaTeto: SeloOrcamentoAuditado[];
  selosConformes: SeloOrcamentoAuditado[];
  todosAuditados: SeloOrcamentoAuditado[];
}

export interface BudgetAuditQualitySummary {
  totalSeals: number;
  sealsWithAlerts: number;
  sealsWithIgnoredDuplicates: number;
  ignoredDuplicateRows: number;
  ignoredDuplicateValue: number;
  sealsWithColWDivergence: number;
  totalColWDifference: number;
  sealsWithMixedSources: number;
  sealsWithoutColW: number;
}

export function summarizeBudgetAuditQuality(
  items: readonly SeloOrcamentoAuditado[],
): BudgetAuditQualitySummary {
  let sealsWithAlerts = 0;
  let sealsWithIgnoredDuplicates = 0;
  let ignoredDuplicateRows = 0;
  let ignoredDuplicateValue = 0;
  let sealsWithColWDivergence = 0;
  let totalColWDifference = 0;
  let sealsWithMixedSources = 0;
  let sealsWithoutColW = 0;

  for (const item of items) {
    const duplicates = Math.max(0, Math.trunc(item.duplicatasIgnoradas ?? 0));
    const duplicateValue = Math.max(0, item.valorDuplicadoIgnorado ?? 0);
    const hasDuplicates = duplicates > 0;
    const hasColWDivergence = Boolean(item.divergenciaColW);
    const hasMixedSources = Boolean(item.origensMixtas);
    const hasColW = typeof item.valorColWTotal === "number" && Number.isFinite(item.valorColWTotal);

    if (hasDuplicates) {
      sealsWithIgnoredDuplicates += 1;
      ignoredDuplicateRows += duplicates;
      ignoredDuplicateValue = Math.round((ignoredDuplicateValue + duplicateValue) * 100) / 100;
    }
    if (hasColWDivergence) {
      sealsWithColWDivergence += 1;
      if (hasColW) {
        const calculated = item.valorCalculadoComWTotal ?? item.valorCalculadoTotal ?? item.valorFinalTotal;
        totalColWDifference = Math.round(
          (totalColWDifference + Math.abs(calculated - (item.valorColWTotal ?? 0))) * 100,
        ) / 100;
      }
    }
    if (hasMixedSources) sealsWithMixedSources += 1;
    const hasMissingImportedW = (item.linhasImportadasSemW ?? 0) > 0;
    if (!hasColW || hasMissingImportedW) sealsWithoutColW += 1;
    if (hasDuplicates || hasColWDivergence || hasMixedSources || !hasColW || hasMissingImportedW) {
      sealsWithAlerts += 1;
    }
  }

  return {
    totalSeals: items.length,
    sealsWithAlerts,
    sealsWithIgnoredDuplicates,
    ignoredDuplicateRows,
    ignoredDuplicateValue,
    sealsWithColWDivergence,
    totalColWDifference,
    sealsWithMixedSources,
    sealsWithoutColW,
  };
}

function extractPolyCore(value: string): string {
  const norm = normalizeArea(value)
    .replace(/^(?:poligonal|polig|pol|ponto|pt)\s*/i, "")
    .replace(/\s+/g, " ")
    .trim();
  if (!norm) return "";
  return norm.replace(/\b0+(?=\d)/g, "");
}

export function computeSelosOrcamentoResumo(params: {
  servicos: ServicoSeloItem[];
  selos: SeloItem[];
  areas: AreaItem[];
  moradoresCpf?: MoradorCpfItem[];
  construtora?: string;
  localizacao?: string;
  teto?: number;
  catalogoUnitPriceMap?: CatalogoUnitPriceMap;
}): SelosOrcamentoResumo {
  const tetoValor =
    typeof params.teto === "number" && Number.isFinite(params.teto) && params.teto > 0
      ? Math.round(params.teto * 100) / 100
      : SELO_TETO_ORCAMENTO;
  const areaByKey = new Map<string, AreaItem>();
  const areaById = new Map<string, AreaItem>();
  for (const a of params.areas) {
    areaByKey.set(normalizeArea(a.nome), a);
    if (a.id) areaById.set(a.id, a);
  }

  const seloById = new Map<string, SeloItem>();
  const seloByKey = new Map<string, SeloItem>();
  const seloByLocAndSeal = new Map<string, SeloItem[]>();
  const seloBySealOnly = new Map<string, SeloItem[]>();

  for (const s of params.selos) {
    if (s.deleted_at) continue;
    if (s.id) seloById.set(s.id, s);
    const resolvedArea =
      (s.area_id ? areaById.get(s.area_id) : undefined) ||
      resolveAreaByLocationName(s.localizacao, params.areas, areaByKey);
    const polyCore = extractPolyCore(s.poligonal) || normalizeText(s.poligonal);
    const sealKey = normalizeSeal(s.numero_selo);
    const locKeys = Array.from(
      new Set(
        [normalizeArea(s.localizacao), resolvedArea ? normalizeArea(resolvedArea.nome) : ""].filter(
          Boolean,
        ),
      ),
    );
    if (sealKey) {
      for (const locKey of locKeys) {
        seloByKey.set(`${locKey}::${polyCore}::${sealKey}`, s);
        const lsKey = `${locKey}::${sealKey}`;
        const list = seloByLocAndSeal.get(lsKey) || [];
        if (!list.includes(s)) list.push(s);
        seloByLocAndSeal.set(lsKey, list);
      }
      const sList = seloBySealOnly.get(sealKey) || [];
      sList.push(s);
      seloBySealOnly.set(sealKey, sList);
    }
  }

  // Cadastro único por CPF (11 dígitos) cruzando moradores_cpf (Excel + PDF).
  // Só ancora automaticamente quando o CPF aponta para um único selo/localização.
  const uniqueMoradorByCpf = new Map<string, MoradorCpfItem>();
  const moradorGroupsByCpf = new Map<string, MoradorCpfItem[]>();
  for (const m of params.moradoresCpf || []) {
    const digits = String(m.cpf_digits || m.cpf || "").replace(/\D/g, "");
    if (digits.length !== 11) continue;
    const list = moradorGroupsByCpf.get(digits) || [];
    list.push(m);
    moradorGroupsByCpf.set(digits, list);
  }
  for (const [digits, list] of moradorGroupsByCpf.entries()) {
    const targetKeys = new Set(
      list.map(
        (m) =>
          `${normalizeArea(m.localizacao)}::${extractPolyCore(m.poligonal || "") || normalizeText(m.poligonal || "")}::${normalizeSeal(m.numero_selo)}`,
      ),
    );
    if (targetKeys.size === 1) {
      const preferred =
        list.find((m) => Boolean(String(m.pdf_url || m.pdf_titulo || "").trim())) ||
        list.find((m) => Boolean(m.selo_id)) ||
        list[0];
      uniqueMoradorByCpf.set(digits, preferred);
    }
  }

  const findAreaForLocOrSelo = (locRaw: string, selo: SeloItem | null): AreaItem | undefined => {
    if (selo?.area_id && areaById.has(selo.area_id)) {
      return areaById.get(selo.area_id);
    }
    const matchedByLoc = resolveAreaByLocationName(locRaw, params.areas, areaByKey);
    if (matchedByLoc) return matchedByLoc;
    if (selo?.localizacao) {
      return resolveAreaByLocationName(selo.localizacao, params.areas, areaByKey);
    }
    return undefined;
  };

  const targetComp = params.construtora ? normalizeText(params.construtora) : "";
  const targetLoc = params.localizacao ? normalizeArea(params.localizacao) : "";

  const groups = new Map<
    string,
    {
      key: string;
      numeroSelo: string;
      localizacao: string;
      poligonal: string;
      construtora: string;
      proprietario: string;
      status: "em_andamento" | "finalizado" | null;
      valorFinalTotal: number;
      valorCalculadoTotal: number;
      valorCalculadoComWTotal: number;
      linhasImportadasSemW: number;
      valorOriginalTotal: number;
      valorAdicoesTotal: number;
      valorSupressoesTotal: number;
      valorColWTotal: number;
      hasValorColW: boolean;
      hasValorFinal: boolean;
      qtdItens: number;
      duplicatasIgnoradas: number;
      valorDuplicadoIgnorado: number;
      planilhaCount: number;
      excelCount: number;
      excelFileLabels: Set<string>;
      servicoIds: string[];
      cpfDigits: string;
      cpfDigitsSet: Set<string>;
      cpfOrigem: "cadastro" | "excel_log" | "nao_localizado";
    }
  >();

  const effectiveCatalogoMap =
    params.catalogoUnitPriceMap ?? buildCatalogoUnitPriceMap([], params.servicos);

  const consolidatedServices = consolidateSeloServiceRows({
    servicos: params.servicos,
    areas: params.areas,
    selosReferencia: params.selos,
    catalogoUnitPriceMap: effectiveCatalogoMap,
  });

  type ResolvedConsolidatedEntry = {
    consolidated: (typeof consolidatedServices)[number];
    key: string;
    resolvedLoc: string;
    polyRaw: string;
    seloRaw: string;
    comp: string;
    matchedSelo: SeloItem | null;
    cpfDigits: string;
    cpfOrigem: "cadastro" | "excel_log" | "nao_localizado";
    cpfOwnerName: string;
  };
  const resolvedEntries: ResolvedConsolidatedEntry[] = [];
  const sameSealUnitMaps = new Map<string, CatalogoUnitPriceMap>();

  for (const consolidated of consolidatedServices) {
    const { item } = consolidated;
    let locRaw = String(item.localizacaoTratada || "").trim();
    let polyRaw = String(item.poligonalTratada || "").trim();

    if (!locRaw && item.colunaG) {
      const colG = String(item.colunaG).trim();
      const directColGArea = resolveAreaByLocationName(colG, params.areas, areaByKey);
      const parts = colG
        .replace(/[\u2012\u2013\u2014\u2015\u2212]/g, "-")
        .split(/\s*-\s*/)
        .map((p) => p.trim())
        .filter(Boolean);
      if (parts.length > 1) {
        if (!polyRaw) polyRaw = parts[0];
        locRaw = directColGArea?.nome || parts[parts.length - 1] || colG;
      } else {
        locRaw = directColGArea?.nome || colG;
      }
    }

    if ((!locRaw || !polyRaw) && item.chaveConcatenada && item.chaveConcatenada.includes("|")) {
      const parts = item.chaveConcatenada.split("|").map((p) => p.trim());
      if (!locRaw) {
        const matchedPart = parts.find((p) => p && resolveAreaByLocationName(p, params.areas, areaByKey));
        locRaw = matchedPart || parts[0] || "";
        if (!polyRaw && parts[0] && matchedPart && matchedPart !== parts[0]) {
          polyRaw = parts[0];
        }
      }
      if (!polyRaw && parts[1]) {
        polyRaw = resolveAreaByLocationName(parts[1], params.areas, areaByKey) ? parts[0] || "" : parts[1];
      }
    }

    const seloRaw = String(
      item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`,
    ).trim();
    let effectiveSeloRaw = seloRaw;
    let sealKey = normalizeSeal(seloRaw);

    const logMeta = extractDocumentFilenameMetadataFromLog(item.logRegistro || "");
    const serviceCpfDigits =
      logMeta?.cpfDigits && logMeta.cpfDigits.length === 11 ? logMeta.cpfDigits : "";
    const moradorFromCpf = serviceCpfDigits
      ? uniqueMoradorByCpf.get(serviceCpfDigits)
      : undefined;
    let cpfDigits = serviceCpfDigits;
    let cpfOrigem: "cadastro" | "excel_log" | "nao_localizado" = moradorFromCpf
      ? "cadastro"
      : serviceCpfDigits
        ? "excel_log"
        : "nao_localizado";
    let cpfOwnerName = moradorFromCpf?.proprietario || logMeta?.proprietario || "";

    // Se o CPF do Excel bate com um registro único no cadastro (Excel + PDF),
    // usa ele como âncora oficial de selo/localização/poligonal quando compatível.
    if (moradorFromCpf) {
      const mSealKey = normalizeSeal(moradorFromCpf.numero_selo);
      if (!sealKey || !mSealKey || sealKey === mSealKey) {
        if (moradorFromCpf.localizacao) locRaw = moradorFromCpf.localizacao;
        if (moradorFromCpf.poligonal) polyRaw = moradorFromCpf.poligonal;
        if (moradorFromCpf.numero_selo) {
          effectiveSeloRaw = moradorFromCpf.numero_selo;
          sealKey = mSealKey;
        }
      }
    }

    const preArea = resolveAreaByLocationName(locRaw, params.areas, areaByKey);
    let locKey = normalizeArea(preArea?.nome || locRaw);
    let polyCore = extractPolyCore(polyRaw) || normalizeText(polyRaw);

    // Resolve o selo correspondente na aba Selos usando CPF único primeiro, depois chave composta
    let matchedSelo: SeloItem | null =
      (moradorFromCpf?.selo_id ? seloById.get(moradorFromCpf.selo_id) : null) ||
      (item.selo_id ? seloById.get(item.selo_id) : null) ||
      item.seloAbaSelos ||
      null;

    if (!matchedSelo && locKey && sealKey) {
      matchedSelo = seloByKey.get(`${locKey}::${polyCore}::${sealKey}`) || null;
      if (!matchedSelo) {
        const candidates = seloByLocAndSeal.get(`${locKey}::${sealKey}`) || [];
        if (candidates.length === 1) matchedSelo = candidates[0];
      }
    }

    if (!matchedSelo && !locKey && sealKey) {
      const uniqueCandidates = seloBySealOnly.get(sealKey) || [];
      if (uniqueCandidates.length === 1) {
        matchedSelo = uniqueCandidates[0];
      }
    }

    if (!locRaw && matchedSelo?.localizacao) {
      locRaw = matchedSelo.localizacao;
      locKey = normalizeArea(locRaw);
    }
    if (!polyRaw && matchedSelo?.poligonal) {
      polyRaw = matchedSelo.poligonal;
      polyCore = extractPolyCore(polyRaw) || normalizeText(polyRaw);
    }

    if (!locKey && !sealKey) continue;

    const area = findAreaForLocOrSelo(locRaw, matchedSelo) || preArea;
    const resolvedLoc = area?.nome || matchedSelo?.localizacao || locRaw;
    const resolvedLocKey = normalizeArea(resolvedLoc);
    const canonicalPolyCore =
      extractPolyCore(polyRaw || matchedSelo?.poligonal || "") ||
      normalizeText(polyRaw || matchedSelo?.poligonal || "");
    const canonicalSealKey = normalizeSeal(matchedSelo?.numero_selo || effectiveSeloRaw);
    const comp = area?.construtora || "Sem construtora";

    if (targetComp && normalizeText(comp) !== targetComp) continue;
    if (targetLoc && resolvedLocKey !== targetLoc) continue;

    const key = `${resolvedLocKey}::${canonicalPolyCore}::${canonicalSealKey}`;
    resolvedEntries.push({
      consolidated,
      key,
      resolvedLoc,
      polyRaw,
      seloRaw: effectiveSeloRaw,
      comp,
      matchedSelo,
      cpfDigits,
      cpfOrigem,
      cpfOwnerName,
    });

    if (!isRowAppAdded(item)) {
      const descNorm = normalizeArea(item.colO?.valorFormatado || "");
      if (descNorm) {
        const ownUnit = resolveSafeUnitPrice(item);
        if (ownUnit !== null && ownUnit > 0) {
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
      }
    }
  }

  for (const resolvedEntry of resolvedEntries) {
    const {
      consolidated,
      key,
      resolvedLoc,
      polyRaw,
      seloRaw,
      comp,
      matchedSelo,
      cpfDigits,
      cpfOrigem,
      cpfOwnerName,
    } = resolvedEntry;
    const { item } = consolidated;

    let entry = groups.get(key);
    if (!entry) {
      entry = {
        key,
        numeroSelo: matchedSelo?.numero_selo || seloRaw || "Selo",
        localizacao: resolvedLoc,
        poligonal: matchedSelo?.poligonal || polyRaw || "",
        construtora: comp,
        proprietario: String(item.proprietario || cpfOwnerName || "").trim(),
        status: matchedSelo?.status ?? null,
        valorFinalTotal: 0,
        valorCalculadoTotal: 0,
        valorCalculadoComWTotal: 0,
        linhasImportadasSemW: 0,
        valorOriginalTotal: 0,
        valorAdicoesTotal: 0,
        valorSupressoesTotal: 0,
        valorColWTotal: 0,
        hasValorColW: false,
        hasValorFinal: false,
        qtdItens: 0,
        duplicatasIgnoradas: 0,
        valorDuplicadoIgnorado: 0,
        planilhaCount: 0,
        excelCount: 0,
        excelFileLabels: new Set<string>(),
        servicoIds: [],
        cpfDigits,
        cpfDigitsSet: new Set(cpfDigits ? [cpfDigits] : []),
        cpfOrigem,
      };
      groups.set(key, entry);
    } else {
      if (cpfDigits) entry.cpfDigitsSet.add(cpfDigits);
      if (!entry.cpfDigits && cpfDigits) {
        entry.cpfDigits = cpfDigits;
        entry.cpfOrigem = cpfOrigem;
      } else if (entry.cpfOrigem === "excel_log" && cpfOrigem === "cadastro") {
        entry.cpfOrigem = "cadastro";
      }
    }

    if (item.id) {
      entry.servicoIds.push(item.id);
    }

    const origem = getServicoOrigemInfo(item);
    if (origem.kind === "planilha") {
      entry.planilhaCount += 1;
    } else if (origem.kind === "excel") {
      entry.excelCount += 1;
      if (origem.label && origem.label !== "Importado via Excel") {
        entry.excelFileLabels.add(origem.label);
      }
    }

    if (!entry.proprietario && item.proprietario) {
      entry.proprietario = String(item.proprietario).trim();
    }
    if (!entry.localizacao && resolvedLoc) {
      entry.localizacao = resolvedLoc;
    }
    if (entry.construtora === "Sem construtora" && comp !== "Sem construtora") {
      entry.construtora = comp;
    }
    if (!entry.status && matchedSelo?.status) {
      entry.status = matchedSelo.status;
    }

    entry.qtdItens += 1;
    entry.duplicatasIgnoradas += consolidated.duplicatesIgnored;
    entry.valorDuplicadoIgnorado =
      Math.round((entry.valorDuplicadoIgnorado + consolidated.valueIgnored) * 100) / 100;
    const val = getServicoValorFinal(item);
    const fin = computeRowFinancialBreakdown(
      item,
      effectiveCatalogoMap,
      sameSealUnitMaps.get(key),
    );
    entry.valorCalculadoTotal =
      Math.round((entry.valorCalculadoTotal + fin.valorFinalCalculado) * 100) / 100;
    entry.valorOriginalTotal = Math.round((entry.valorOriginalTotal + fin.valorOriginal) * 100) / 100;
    entry.valorAdicoesTotal = Math.round((entry.valorAdicoesTotal + fin.valorAdicao) * 100) / 100;
    entry.valorSupressoesTotal = Math.round((entry.valorSupressoesTotal + fin.valorSupressao) * 100) / 100;
    if (val !== null) {
      entry.valorColWTotal = Math.round((entry.valorColWTotal + val) * 100) / 100;
      entry.valorCalculadoComWTotal = Math.round((entry.valorCalculadoComWTotal + fin.valorFinalCalculado) * 100) / 100;
      entry.valorFinalTotal = Math.round((entry.valorFinalTotal + val) * 100) / 100;
      entry.hasValorColW = true;
      entry.hasValorFinal = true;
    } else {
      entry.linhasImportadasSemW += 1;
      entry.hasValorFinal = true;
    }
  }

  let totalAuditados = 0;
  let totalConformes = 0;
  let totalAcimaTeto = 0;
  let semValorFinalCount = 0;
  let totalRealizado = 0;
  let totalExcedente = 0;
  let totalEconomia = 0;
  let maiorValor: number | null = null;
  const selosAcimaTeto: SeloOrcamentoAuditado[] = [];
  const selosConformes: SeloOrcamentoAuditado[] = [];
  const todosAuditados: SeloOrcamentoAuditado[] = [];

  for (const g of groups.values()) {
    if (!g.hasValorFinal) {
      semValorFinalCount += 1;
      continue;
    }
    const isIncomplete = g.linhasImportadasSemW > 0;
    if (isIncomplete) {
      semValorFinalCount += 1;
    } else {
      totalAuditados += 1;
      totalRealizado = Math.round((totalRealizado + g.valorFinalTotal) * 100) / 100;
      if (maiorValor === null || g.valorFinalTotal > maiorValor) {
        maiorValor = g.valorFinalTotal;
      }
    }

    const excedente = isIncomplete ? 0 : Math.round((g.valorFinalTotal - tetoValor) * 100) / 100;
    const percentualTeto = isIncomplete ? 0 : Math.round((g.valorFinalTotal / tetoValor) * 1000) / 10;
    const isAcima = !isIncomplete && g.valorFinalTotal > tetoValor;

    const qtdArquivosExcel = g.excelFileLabels.size;
    const mixedSheetAndExcel = g.planilhaCount > 0 && g.excelCount > 0;
    const mixedMultipleExcels = qtdArquivosExcel > 1;
    const origensMixtas = mixedSheetAndExcel || mixedMultipleExcels;
    const origensResumo = mixedSheetAndExcel
      ? `Mistura: Planilha Google (${g.planilhaCount}) + Excel (${g.excelCount})`
      : mixedMultipleExcels
        ? `Mistura: ${qtdArquivosExcel} arquivos Excel no mesmo selo`
        : undefined;
    const divergenciaColW =
      g.hasValorColW && Math.abs(g.valorColWTotal - g.valorCalculadoComWTotal) >= 0.05;

    const auditItem: SeloOrcamentoAuditado = {
      key: g.key,
      numeroSelo: g.numeroSelo,
      localizacao: g.localizacao,
      poligonal: g.poligonal,
      construtora: g.construtora,
      proprietario: g.proprietario,
      cpfDigits: g.cpfDigits || undefined,
      ...(g.cpfDigitsSet.size > 0 ? { cpfDigitsList: Array.from(g.cpfDigitsSet) } : {}),
      cpfFormatted: g.cpfDigits ? formatCpfDigits(g.cpfDigits) : undefined,
      cpfOrigem: g.cpfOrigem,
      status: g.status,
      valorFinalTotal: g.valorFinalTotal,
      teto: tetoValor,
      valorOriginalTotal: g.valorOriginalTotal,
      valorAdicoesTotal: g.valorAdicoesTotal,
      valorSupressoesTotal: g.valorSupressoesTotal,
      excedente,
      percentualTeto,
      isAcima,
      qtdItens: g.qtdItens,
      duplicatasIgnoradas: g.duplicatasIgnoradas,
      valorDuplicadoIgnorado: g.valorDuplicadoIgnorado,
      valorCalculadoTotal: g.valorCalculadoTotal,
      valorCalculadoComWTotal: g.valorCalculadoComWTotal,
      linhasImportadasSemW: g.linhasImportadasSemW,
      ...(g.hasValorColW ? { valorColWTotal: g.valorColWTotal } : {}),
      divergenciaColW,
      planilhaCount: g.planilhaCount,
      excelCount: g.excelCount,
      qtdArquivosExcel,
      origensMixtas,
      origensResumo,
      servicoIds: g.servicoIds,
    };

    todosAuditados.push(auditItem);

    if (isIncomplete) continue;

    if (isAcima) {
      totalAcimaTeto += 1;
      totalExcedente = Math.round((totalExcedente + excedente) * 100) / 100;
      selosAcimaTeto.push(auditItem);
    } else {
      totalConformes += 1;
      const economia = Math.round((tetoValor - g.valorFinalTotal) * 100) / 100;
      if (economia > 0) {
        totalEconomia = Math.round((totalEconomia + economia) * 100) / 100;
      }
      selosConformes.push(auditItem);
    }
  }

  const totalOrcado = Math.round(totalAuditados * tetoValor * 100) / 100;
  const saldoLiquido = Math.round((totalEconomia - totalExcedente) * 100) / 100;
  const percentualConsumido =
    totalOrcado > 0 ? Math.round((totalRealizado / totalOrcado) * 1000) / 10 : 0;
  const projetoEstourou = saldoLiquido < 0;

  const sortByVal = (a: SeloOrcamentoAuditado, b: SeloOrcamentoAuditado) =>
    b.excedente - a.excedente ||
    b.valorFinalTotal - a.valorFinalTotal ||
    a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" });

  selosAcimaTeto.sort(sortByVal);
  selosConformes.sort(sortByVal);
  todosAuditados.sort(sortByVal);

  return {
    tetoValor,
    totalAuditados,
    totalConformes,
    totalAcimaTeto,
    semValorFinalCount,
    totalOrcado,
    totalRealizado,
    totalExcedente,
    totalEconomia,
    saldoLiquido,
    percentualConsumido,
    projetoEstourou,
    maiorValor,
    selosAcimaTeto,
    selosConformes,
    todosAuditados,
  };
}

export interface PrevisaoAreaItem {
  localizacao: string;
  construtora: string;
  finalizados: number;
  emAndamento: number;
  totalEstimado: number;
  usandoPrevistos: boolean;
  restantes: number;
  percentualConcluido: number;
  tempoMedioExecucaoDias: number | null;
  mediaDiasPorEntrega: number | null;
  usandoRitmoEmpresa: boolean;
  diasRestantes: number | null;
  dataPrevisaoIso: string | null;
  concluida: boolean;
}

export interface PrevisaoConstrutoraItem {
  construtora: string;
  qtdAreas: number;
  finalizados: number;
  emAndamento: number;
  totalEstimado: number;
  restantes: number;
  percentualConcluido: number;
  tempoMedioExecucaoDias: number | null;
  mediaDiasPorEntrega: number | null;
  diasRestantes: number | null;
  dataPrevisaoIso: string | null;
  concluido: boolean;
}

export interface PrevisoesContratoResumo {
  referenciaHojeIso: string;
  porConstrutora: PrevisaoConstrutoraItem[];
  porArea: PrevisaoAreaItem[];
}

export function computePrevisoesContrato(params: {
  areas: AreaItem[];
  poligonais: PoligonalItem[];
  selos: SeloItem[];
  referenciaHojeIso?: string;
  construtora?: string;
  localizacao?: string;
}): PrevisoesContratoResumo {
  const refHoje = params.referenciaHojeIso || todayIsoDate();
  const activeSelos = params.selos.filter((s) => !s.deleted_at);

  const areaByKey = new Map<string, AreaItem>();
  for (const a of params.areas) {
    areaByKey.set(normalizeArea(a.nome), a);
  }

  const companyFor = (loc: string) =>
    resolveAreaByLocationName(loc, params.areas, areaByKey)?.construtora || "Sem construtora";

  // Contagem de selos registrados por poligonal
  const regByPoly = new Map<string, number>();
  const regByAreaExtra = new Map<string, number>();
  const plannedPolyKeys = new Set<string>();

  for (const p of params.poligonais) {
    plannedPolyKeys.add(`${normalizeArea(p.localizacao)}::${normalizeText(p.poligonal)}`);
  }

  for (const s of activeSelos) {
    const locKey = normalizeArea(s.localizacao);
    const polyKey = `${locKey}::${normalizeText(s.poligonal)}`;
    regByPoly.set(polyKey, (regByPoly.get(polyKey) || 0) + 1);
    if (!plannedPolyKeys.has(polyKey)) {
      regByAreaExtra.set(locKey, (regByAreaExtra.get(locKey) || 0) + 1);
    }
  }

  // Agrupa poligonais e totais estimados por área
  interface AreaAcc {
    localizacao: string;
    construtora: string;
    finalizados: number;
    emAndamento: number;
    totalEstimado: number;
    usandoPrevistos: boolean;
    somaDuracaoFinalizados: number;
    earliestStartIso: string | null;
    latestEndIso: string | null;
  }

  const areaAccMap = new Map<string, AreaAcc>();
  const ensureAreaAcc = (locName: string, compName?: string): AreaAcc => {
    const key = normalizeArea(locName);
    let acc = areaAccMap.get(key);
    if (!acc) {
      const matchedArea = areaByKey.get(key);
      acc = {
        localizacao: matchedArea?.nome || locName,
        construtora: compName || matchedArea?.construtora || "Sem construtora",
        finalizados: 0,
        emAndamento: 0,
        totalEstimado: 0,
        usandoPrevistos: false,
        somaDuracaoFinalizados: 0,
        earliestStartIso: null,
        latestEndIso: null,
      };
      areaAccMap.set(key, acc);
    }
    return acc;
  };

  for (const a of params.areas) {
    ensureAreaAcc(a.nome, a.construtora);
  }

  // Soma previstos por poligonal conhecida
  const seenPolys = new Set<string>();
  for (const p of params.poligonais) {
    const locKey = normalizeArea(p.localizacao);
    const polyKey = `${locKey}::${normalizeText(p.poligonal)}`;
    if (seenPolys.has(polyKey)) continue;
    seenPolys.add(polyKey);

    const acc = ensureAreaAcc(p.localizacao);
    const regCount = regByPoly.get(polyKey) || 0;
    const rawPrev = p.qtd_selos_previstos;
    const hasPrev =
      rawPrev !== null &&
      rawPrev !== undefined &&
      Number.isFinite(Number(rawPrev)) &&
      Number(rawPrev) > 0;

    if (hasPrev) {
      acc.usandoPrevistos = true;
      acc.totalEstimado += Math.max(Math.round(Number(rawPrev)), regCount);
    } else {
      acc.totalEstimado += regCount;
    }
  }

  // Soma selos em poligonais ainda não listadas em `poligonais`
  for (const [locKey, extraCount] of regByAreaExtra.entries()) {
    const acc = ensureAreaAcc(areaByKey.get(locKey)?.nome || locKey);
    acc.totalEstimado += extraCount;
  }

  // Processa todos os selos ativos para métricas de execução e datas
  for (const s of activeSelos) {
    const acc = ensureAreaAcc(s.localizacao, companyFor(s.localizacao));
    if (s.data_inicio && /^\d{4}-\d{2}-\d{2}$/.test(s.data_inicio)) {
      if (!acc.earliestStartIso || s.data_inicio < acc.earliestStartIso) {
        acc.earliestStartIso = s.data_inicio;
      }
    }
    if (s.status === "finalizado") {
      acc.finalizados += 1;
      if (s.data_inicio && s.data_fim) {
        acc.somaDuracaoFinalizados += daysBetweenIso(s.data_inicio, s.data_fim);
      }
      if (s.data_fim && /^\d{4}-\d{2}-\d{2}$/.test(s.data_fim)) {
        if (!acc.latestEndIso || s.data_fim > acc.latestEndIso) {
          acc.latestEndIso = s.data_fim;
        }
      }
    } else {
      acc.emAndamento += 1;
    }
  }

  // Primeiro agrega por construtora para obter o ritmo global de cada empresa
  interface CompAcc {
    construtora: string;
    areas: AreaAcc[];
    finalizados: number;
    emAndamento: number;
    totalEstimado: number;
    somaDuracaoFinalizados: number;
    earliestStartIso: string | null;
    latestEndIso: string | null;
  }

  const compAccMap = new Map<string, CompAcc>();
  for (const acc of areaAccMap.values()) {
    if (acc.totalEstimado === 0 && acc.finalizados === 0 && acc.emAndamento === 0) {
      continue;
    }
    let compAcc = compAccMap.get(acc.construtora);
    if (!compAcc) {
      compAcc = {
        construtora: acc.construtora,
        areas: [],
        finalizados: 0,
        emAndamento: 0,
        totalEstimado: 0,
        somaDuracaoFinalizados: 0,
        earliestStartIso: null,
        latestEndIso: null,
      };
      compAccMap.set(acc.construtora, compAcc);
    }
    compAcc.areas.push(acc);
    compAcc.finalizados += acc.finalizados;
    compAcc.emAndamento += acc.emAndamento;
    compAcc.totalEstimado += acc.totalEstimado;
    compAcc.somaDuracaoFinalizados += acc.somaDuracaoFinalizados;
    if (acc.earliestStartIso && (!compAcc.earliestStartIso || acc.earliestStartIso < compAcc.earliestStartIso)) {
      compAcc.earliestStartIso = acc.earliestStartIso;
    }
    if (acc.latestEndIso && (!compAcc.latestEndIso || acc.latestEndIso > compAcc.latestEndIso)) {
      compAcc.latestEndIso = acc.latestEndIso;
    }
  }

  const targetComp = params.construtora ? normalizeText(params.construtora) : "";
  const targetLoc = params.localizacao ? normalizeArea(params.localizacao) : "";

  const porConstrutora: PrevisaoConstrutoraItem[] = [];
  const companyCadenceMap = new Map<string, number | null>();

  for (const comp of Array.from(compAccMap.values()).sort((a, b) =>
    a.construtora.localeCompare(b.construtora, "pt-BR", { sensitivity: "base" }),
  )) {
    const restantes = Math.max(0, comp.totalEstimado - comp.finalizados);
    const concluido = comp.totalEstimado > 0 && restantes === 0;
    const percentualConcluido =
      comp.totalEstimado > 0
        ? Math.min(100, Math.round((comp.finalizados / comp.totalEstimado) * 1000) / 10)
        : 0;
    const tempoMedioExecucaoDias =
      comp.finalizados > 0
        ? Math.round((comp.somaDuracaoFinalizados / comp.finalizados) * 10) / 10
        : null;

    let mediaDiasPorEntrega: number | null = null;
    if (comp.finalizados > 0 && comp.earliestStartIso) {
      const refEnd = concluido && comp.latestEndIso ? comp.latestEndIso : refHoje;
      const diasOp = Math.max(1, daysBetweenIso(comp.earliestStartIso, refEnd));
      mediaDiasPorEntrega = Math.max(0.25, Math.round((diasOp / comp.finalizados) * 100) / 100);
    }
    companyCadenceMap.set(comp.construtora, mediaDiasPorEntrega);

    let diasRestantes: number | null = null;
    let dataPrevisaoIso: string | null = null;
    if (concluido) {
      diasRestantes = 0;
      dataPrevisaoIso = comp.latestEndIso || refHoje;
    } else if (mediaDiasPorEntrega !== null && restantes > 0) {
      diasRestantes = Math.max(1, Math.ceil(restantes * mediaDiasPorEntrega));
      dataPrevisaoIso = addDaysToIso(refHoje, diasRestantes);
    }

    if (!targetComp || normalizeText(comp.construtora) === targetComp) {
      porConstrutora.push({
        construtora: comp.construtora,
        qtdAreas: comp.areas.length,
        finalizados: comp.finalizados,
        emAndamento: comp.emAndamento,
        totalEstimado: comp.totalEstimado,
        restantes,
        percentualConcluido,
        tempoMedioExecucaoDias,
        mediaDiasPorEntrega,
        diasRestantes,
        dataPrevisaoIso,
        concluido,
      });
    }
  }

  const porArea: PrevisaoAreaItem[] = [];
  for (const acc of areaAccMap.values()) {
    if (acc.totalEstimado === 0 && acc.finalizados === 0 && acc.emAndamento === 0) continue;
    if (targetComp && normalizeText(acc.construtora) !== targetComp) continue;
    if (targetLoc && normalizeArea(acc.localizacao) !== targetLoc) continue;

    const restantes = Math.max(0, acc.totalEstimado - acc.finalizados);
    const concluida = acc.totalEstimado > 0 && restantes === 0;
    const percentualConcluido =
      acc.totalEstimado > 0
        ? Math.min(100, Math.round((acc.finalizados / acc.totalEstimado) * 1000) / 10)
        : 0;
    const tempoMedioExecucaoDias =
      acc.finalizados > 0
        ? Math.round((acc.somaDuracaoFinalizados / acc.finalizados) * 10) / 10
        : null;

    let mediaDiasPorEntrega: number | null = null;
    let usandoRitmoEmpresa = false;
    if (acc.finalizados > 0 && acc.earliestStartIso) {
      const refEnd = concluida && acc.latestEndIso ? acc.latestEndIso : refHoje;
      const diasOp = Math.max(1, daysBetweenIso(acc.earliestStartIso, refEnd));
      mediaDiasPorEntrega = Math.max(0.25, Math.round((diasOp / acc.finalizados) * 100) / 100);
    } else {
      const compCadence = companyCadenceMap.get(acc.construtora) ?? null;
      if (compCadence !== null) {
        mediaDiasPorEntrega = compCadence;
        usandoRitmoEmpresa = true;
      }
    }

    let diasRestantes: number | null = null;
    let dataPrevisaoIso: string | null = null;
    if (concluida) {
      diasRestantes = 0;
      dataPrevisaoIso = acc.latestEndIso || refHoje;
    } else if (mediaDiasPorEntrega !== null && restantes > 0) {
      diasRestantes = Math.max(1, Math.ceil(restantes * mediaDiasPorEntrega));
      dataPrevisaoIso = addDaysToIso(refHoje, diasRestantes);
    }

    porArea.push({
      localizacao: acc.localizacao,
      construtora: acc.construtora,
      finalizados: acc.finalizados,
      emAndamento: acc.emAndamento,
      totalEstimado: acc.totalEstimado,
      usandoPrevistos: acc.usandoPrevistos,
      restantes,
      percentualConcluido,
      tempoMedioExecucaoDias,
      mediaDiasPorEntrega,
      usandoRitmoEmpresa,
      diasRestantes,
      dataPrevisaoIso,
      concluida,
    });
  }

  porArea.sort((a, b) => {
    if (a.concluida !== b.concluida) return a.concluida ? 1 : -1;
    return (
      b.restantes - a.restantes ||
      a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" })
    );
  });

  return {
    referenciaHojeIso: refHoje,
    porConstrutora,
    porArea,
  };
}

export type StatusPrazoSelo = "em_atraso" | "dentro_do_prazo" | "sem_referencia";

export interface SeloControlePrazoItem {
  id: string;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  construtora: string;
  dataInicio: string;
  diasEmAndamento: number;
  mediaReferenciaDias: number | null;
  origemMedia: "localizacao" | "construtora" | null;
  diferencaDias: number | null;
  statusPrazo: StatusPrazoSelo;
}

export interface ControlePrazosResumo {
  totalEmAndamento: number;
  emAtrasoCount: number;
  dentroPrazoCount: number;
  semReferenciaCount: number;
  itens: SeloControlePrazoItem[];
}

export function computeControlePrazosSelos(params: {
  areas: AreaItem[];
  selos: SeloItem[];
  referenciaHojeIso?: string;
  construtora?: string;
  localizacao?: string;
}): ControlePrazosResumo {
  const refHoje = params.referenciaHojeIso || todayIsoDate();
  const activeSelos = params.selos.filter((s) => !s.deleted_at);

  const areaByKey = new Map<string, AreaItem>();
  for (const a of params.areas) {
    areaByKey.set(normalizeArea(a.nome), a);
  }
  const companyFor = (loc: string) =>
    resolveAreaByLocationName(loc, params.areas, areaByKey)?.construtora || "Sem construtora";

  const areaStats = new Map<string, { sum: number; count: number }>();
  const compStats = new Map<string, { sum: number; count: number }>();

  for (const s of activeSelos) {
    if (s.status !== "finalizado" || !s.data_inicio || !s.data_fim) continue;
    const dur = daysBetweenIso(s.data_inicio, s.data_fim);
    const locKey = normalizeArea(s.localizacao);
    const aStat = areaStats.get(locKey) || { sum: 0, count: 0 };
    aStat.sum += dur;
    aStat.count += 1;
    areaStats.set(locKey, aStat);

    const compKey = normalizeText(companyFor(s.localizacao));
    const cStat = compStats.get(compKey) || { sum: 0, count: 0 };
    cStat.sum += dur;
    cStat.count += 1;
    compStats.set(compKey, cStat);
  }

  const targetComp = params.construtora ? normalizeText(params.construtora) : "";
  const targetLoc = params.localizacao ? normalizeArea(params.localizacao) : "";

  const itens: SeloControlePrazoItem[] = [];
  let emAtrasoCount = 0;
  let dentroPrazoCount = 0;
  let semReferenciaCount = 0;

  for (const s of activeSelos) {
    if (s.status !== "em_andamento") continue;
    const locKey = normalizeArea(s.localizacao);
    const comp = companyFor(s.localizacao);
    if (targetComp && normalizeText(comp) !== targetComp) continue;
    if (targetLoc && locKey !== targetLoc) continue;

    const areaStat = areaStats.get(locKey);
    const compStat = compStats.get(normalizeText(comp));

    let mediaReferenciaDias: number | null = null;
    let origemMedia: "localizacao" | "construtora" | null = null;
    if (areaStat && areaStat.count > 0) {
      mediaReferenciaDias = Math.round((areaStat.sum / areaStat.count) * 10) / 10;
      origemMedia = "localizacao";
    } else if (compStat && compStat.count > 0) {
      mediaReferenciaDias = Math.round((compStat.sum / compStat.count) * 10) / 10;
      origemMedia = "construtora";
    }

    const diasEmAndamento = daysBetweenIso(s.data_inicio, refHoje);
    let statusPrazo: StatusPrazoSelo = "sem_referencia";
    let diferencaDias: number | null = null;

    if (mediaReferenciaDias !== null) {
      diferencaDias = Math.round((diasEmAndamento - mediaReferenciaDias) * 10) / 10;
      if (diasEmAndamento > mediaReferenciaDias) {
        statusPrazo = "em_atraso";
        emAtrasoCount += 1;
      } else {
        statusPrazo = "dentro_do_prazo";
        dentroPrazoCount += 1;
      }
    } else {
      semReferenciaCount += 1;
    }

    itens.push({
      id: s.id,
      numeroSelo: s.numero_selo,
      localizacao: areaByKey.get(locKey)?.nome || s.localizacao,
      poligonal: s.poligonal,
      construtora: comp,
      dataInicio: s.data_inicio,
      diasEmAndamento,
      mediaReferenciaDias,
      origemMedia,
      diferencaDias,
      statusPrazo,
    });
  }

  const orderWeight: Record<StatusPrazoSelo, number> = {
    em_atraso: 0,
    dentro_do_prazo: 1,
    sem_referencia: 2,
  };

  itens.sort((a, b) => {
    const wDiff = orderWeight[a.statusPrazo] - orderWeight[b.statusPrazo];
    if (wDiff !== 0) return wDiff;
    if (a.statusPrazo === "em_atraso" && b.statusPrazo === "em_atraso") {
      return (b.diferencaDias ?? 0) - (a.diferencaDias ?? 0);
    }
    return b.diasEmAndamento - a.diasEmAndamento;
  });

  return {
    totalEmAndamento: itens.length,
    emAtrasoCount,
    dentroPrazoCount,
    semReferenciaCount,
    itens,
  };
}
