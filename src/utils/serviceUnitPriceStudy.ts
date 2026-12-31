import {
  normalizeArea,
  normalizeText,
  parseMoneyValue,
} from "../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { parseFlexibleExcelNumber } from "./excelServicosBatch";
import {
  consolidateSeloServiceRows,
  getServicoOrigemInfo,
  isRowAppAdded,
} from "./servicosFinancials";
import {
  createCanonicalSealLookupIndex,
  getItemQtdPrevista,
  getItemValorFinal,
  resolveCanonicalServicoSeal,
} from "./servicosGroup";

export type PriceStudyGroupMode = "descricao" | "sinapi";
export type PriceStudyStatus = "iguais" | "divergentes";
export type PriceStudyFilter = "todos" | "iguais" | "divergentes";

/** Diferenças unitárias até este valor (em R$) costumam vir de arredondamento de 2 casas em Valor Final ÷ Qtd. */
export const ROUNDING_TOLERANCE_REAIS = 0.05;

export interface ServicePriceOccurrence {
  id: string;
  key: string;
  localizacao: string;
  poligonal: string;
  numeroSelo: string;
  construtora: string;
  proprietario: string;
  tipo: string;
  descricao: string;
  codigoSinapi: string;
  sinapiExtraidoDaDescricao: boolean;
  unidade: string;
  qtdOriginal: number;
  adicao: number;
  supressao: number;
  qtdFinal: number;
  valorFinal: number | null;
  precoUnitario: number;
  precoUnitarioExato: number;
  precoDerivacao:
    | "coluna_preco_unitario"
    | "col_q_div_p"
    | "valor_final_div_qtd_orig"
    | "valor_final_div_qtd_final";
  origemKind: "planilha" | "excel" | "app";
  origemLabel: string;
  arquivoOrigem: string;
  laudo: string;
  itemNumero: string;
  servicoId?: string;
}

export interface ServicePriceBand {
  precoUnitario: number;
  ocorrencias: number;
  selosUnicos: number;
  locaisResumo: string[];
  origens: Array<"planilha" | "excel" | "app">;
  itens: ServicePriceOccurrence[];
}

export interface ServiceUnitPriceGroup {
  key: string;
  groupMode: PriceStudyGroupMode;
  descricao: string;
  tipoPrincipal: string;
  tipos: string[];
  codigosSinapi: string[];
  unidades: string[];
  hasMultipleSinapi: boolean;
  status: PriceStudyStatus;
  isRoundingOnly: boolean;
  hasRealDivergence: boolean;
  isSingleton: boolean;
  totalOcorrencias: number;
  selosUnicos: number;
  precoMin: number;
  precoMax: number;
  variacaoReais: number;
  variacaoPct: number;
  hasMixedOrigins: boolean;
  origens: Array<"planilha" | "excel" | "app">;
  faixasPreco: ServicePriceBand[];
  itens: ServicePriceOccurrence[];
}

export interface ServiceUnitPriceStudyResult {
  groupMode: PriceStudyGroupMode;
  totalLinhasAvaliadas: number;
  totalOcorrenciasComPreco: number;
  totalIgnoradosSemPreco: number;
  totalServicosUnicos: number;
  totalServicosRepetidos: number;
  totalPrecosIguais: number;
  totalPrecosDivergentes: number;
  totalDivergenciasReais: number;
  totalApenasArredondamento: number;
  totalOcorrenciasIguais: number;
  totalOcorrenciasDivergentes: number;
  totalSelosEnvolvidos: number;
  maiorVariacaoReais: number;
  grupos: ServiceUnitPriceGroup[];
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

function detectRowLayout(item: ServicoSeloItem): {
  qIsQuantity: boolean;
  pVal: number | null;
  qVal: number | null;
  unidade: string;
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

  const unidade = qIsQuantity && pRaw && pRaw !== "—" && pRaw !== "-" ? pRaw : "";
  return { qIsQuantity, pVal, qVal, unidade };
}

function hasAppEditLog(row: ServicoSeloItem): boolean {
  return /\|\s*Adi[çc][ãa]o:/i.test(String(row.logRegistro || ""));
}

/**
 * Calcula o preço unitário EXCLUSIVAMENTE a partir dos dados da própria linha,
 * sem consultar nem sobrescrever pelo catálogo global de serviços.
 */
export function deriveOwnRowUnitPrice(row: ServicoSeloItem): {
  precoUnitario: number;
  precoUnitarioExato: number;
  derivacao: ServicePriceOccurrence["precoDerivacao"];
  unidade: string;
  qtdOriginal: number;
  adicao: number;
  supressao: number;
  qtdFinal: number;
  valorFinal: number | null;
} | null {
  const { qIsQuantity, pVal, qVal, unidade } = detectRowLayout(row);
  const isAppAdded = isRowAppAdded(row);
  const qtdOriginal = isAppAdded ? 0 : Math.max(0, round3(getItemQtdPrevista(row)));
  const adicao = Math.max(0, round3(Number(row.adicao ?? 0)));
  const supressao = Math.max(0, round3(Number(row.supressao ?? 0)));
  const qtdFinal = Math.max(0, round3(qtdOriginal + adicao - supressao));
  const vf = getItemValorFinal(row);

  // 0. Preço unitário gravado diretamente da planilha Excel enviada
  if (
    typeof row.precoUnitario === "number" &&
    Number.isFinite(row.precoUnitario) &&
    row.precoUnitario > 0
  ) {
    const exact = round4(row.precoUnitario);
    return {
      precoUnitario: round2(exact),
      precoUnitarioExato: exact,
      derivacao: "coluna_preco_unitario",
      unidade,
      qtdOriginal,
      adicao,
      supressao,
      qtdFinal,
      valorFinal: vf,
    };
  }

  // Layout legado [Col P = Qtd, Col Q = Total Inicial]
  if (!isAppAdded && !qIsQuantity && pVal !== null && pVal > 0 && qVal !== null && qVal > 0) {
    const exact = round4(qVal / pVal);
    return {
      precoUnitario: round2(exact),
      precoUnitarioExato: exact,
      derivacao: "col_q_div_p",
      unidade,
      qtdOriginal,
      adicao,
      supressao,
      qtdFinal,
      valorFinal: vf,
    };
  }

  // Sem adição/supressão: Col W / Qtd original representa o preço unitário da própria linha
  if (!isAppAdded && adicao === 0 && supressao === 0 && qtdOriginal > 0 && vf !== null && vf > 0) {
    const exact = round4(vf / qtdOriginal);
    return {
      precoUnitario: round2(exact),
      precoUnitarioExato: exact,
      derivacao: "valor_final_div_qtd_orig",
      unidade,
      qtdOriginal,
      adicao,
      supressao,
      qtdFinal,
      valorFinal: vf,
    };
  }

  // Linha do Excel que recebeu edição apenas no app (valor_final salvo permaneceu o original)
  if (
    !isAppAdded &&
    qIsQuantity &&
    (row.rowNumber ?? 0) <= 0 &&
    hasAppEditLog(row) &&
    qtdOriginal > 0 &&
    vf !== null &&
    vf > 0
  ) {
    const exact = round4(vf / qtdOriginal);
    return {
      precoUnitario: round2(exact),
      precoUnitarioExato: exact,
      derivacao: "valor_final_div_qtd_orig",
      unidade,
      qtdOriginal,
      adicao,
      supressao,
      qtdFinal,
      valorFinal: vf,
    };
  }

  // Fallback pela quantidade final (ex.: adição/supressão já consolidada no valor_final)
  if (qtdFinal > 0 && vf !== null && vf > 0) {
    const exact = round4(vf / qtdFinal);
    return {
      precoUnitario: round2(exact),
      precoUnitarioExato: exact,
      derivacao: "valor_final_div_qtd_final",
      unidade,
      qtdOriginal,
      adicao,
      supressao,
      qtdFinal,
      valorFinal: vf,
    };
  }

  return null;
}

export function extractSinapiCodeFromDescription(descricao: string): string {
  const text = String(descricao || "");
  if (!text) return "";
  // Prioriza código explícito (CÓDIGO, SINAPI, ORSE, SEINFRA, SICRO, SBC, TCPO) e usa REF. como fallback.
  const explicit = text.match(
    /(?:c[óo]d(?:igo)?\.?|sinapi|orse|seinfra|sicro|sbc|tcpo)\s*[:\-]?\s*(comp\.?\s*\d+|[a-z]\d{3,6}|\d{3,7})/i,
  );
  if (explicit?.[1]) {
    return explicit[1].replace(/\s+/g, "").toUpperCase();
  }
  const ref = text.match(
    /\bref\.?\s*[:\-]?\s*(comp\.?\s*\d+|[a-z]\d{3,6}|\d{3,7})/i,
  );
  return ref?.[1] ? ref[1].replace(/\s+/g, "").toUpperCase() : "";
}

export function formatPriceDerivacaoLabel(
  derivacao: ServicePriceOccurrence["precoDerivacao"],
  variant: "curto" | "detalhado" = "curto",
): string {
  if (variant === "detalhado") {
    switch (derivacao) {
      case "coluna_preco_unitario":
        return "Excel (gravado)";
      case "col_q_div_p":
        return "Estimado (Col Q ÷ Col P)";
      case "valor_final_div_qtd_orig":
        return "Estimado (Valor Final ÷ Qtd orig.)";
      case "valor_final_div_qtd_final":
        return "Estimado (Valor Final ÷ Qtd final)";
    }
  }
  switch (derivacao) {
    case "coluna_preco_unitario":
      return "Excel";
    case "col_q_div_p":
      return "Calc. Q÷P";
    case "valor_final_div_qtd_orig":
      return "Est. W÷Qtd";
    case "valor_final_div_qtd_final":
      return "Est. W÷Qtd fin.";
  }
}

export function extractExcelFilename(logRegistro: string): string {
  const log = String(logRegistro || "");
  const marker = /Importado via Excel\s*\(/i;
  const hit = marker.exec(log);
  if (!hit) return "";
  const rest = log.slice(hit.index + hit[0].length);
  // Segmento termina antes de " | " ou fim da linha — preserva parênteses internos como "(1).xlsx"
  const segment = rest.split(/\s*\|\s*|\r?\n/)[0] || "";
  const closeIdx = segment.lastIndexOf(")");
  const candidate = (closeIdx >= 0 ? segment.slice(0, closeIdx) : segment).trim();
  return candidate;
}

function formatLocationShort(localizacao: string, poligonal: string, numeroSelo: string): string {
  const parts = [localizacao || "Sem localização"];
  if (poligonal) parts.push(`Pol. ${poligonal.replace(/^poligonal\s*/i, "").replace(/^pol\.?\s*/i, "").trim()}`);
  if (numeroSelo) parts.push(`Selo ${numeroSelo}`);
  return parts.join(" · ");
}

function sortOccurrences(a: ServicePriceOccurrence, b: ServicePriceOccurrence): number {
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
}

function pickMostFrequentString(values: string[]): string {
  if (values.length === 0) return "";
  const counts = new Map<string, number>();
  for (const v of values) {
    const trimmed = v.trim();
    if (!trimmed) continue;
    counts.set(trimmed, (counts.get(trimmed) ?? 0) + 1);
  }
  let best = "";
  let bestCount = -1;
  for (const [value, count] of counts.entries()) {
    if (count > bestCount) {
      best = value;
      bestCount = count;
    }
  }
  return best;
}

export function buildServiceUnitPriceStudy(params: {
  servicos: ServicoSeloItem[];
  areas?: AreaItem[];
  selos?: SeloItem[];
  construtora?: string;
  localizacao?: string;
  groupMode?: PriceStudyGroupMode;
  includeSingletons?: boolean;
}): ServiceUnitPriceStudyResult {
  const groupMode: PriceStudyGroupMode = params.groupMode ?? "descricao";
  const includeSingletons = Boolean(params.includeSingletons);
  const construtoraFilter = normalizeText(params.construtora || "");
  const localizacaoFilter = normalizeArea(params.localizacao || "");

  const sealIndex = createCanonicalSealLookupIndex(params.areas ?? [], params.selos ?? []);
  // Consolida apenas duplicatas estritas dentro do mesmo selo para não inflar contagens,
  // sem passar catalogoUnitPriceMap para preservar o preço unitário real de cada linha.
  const consolidated = consolidateSeloServiceRows({
    servicos: params.servicos,
    areas: params.areas,
    selosReferencia: params.selos,
  });

  const groupMap = new Map<string, ServicePriceOccurrence[]>();
  const uniqueSealsAll = new Set<string>();
  let totalLinhasAvaliadas = 0;
  let totalOcorrenciasComPreco = 0;
  let totalIgnoradosSemPreco = 0;

  for (const { item, originalIndex } of consolidated) {
    if (item._conflict) continue;

    const resolved = resolveCanonicalServicoSeal(item, sealIndex);
    if (construtoraFilter && normalizeText(resolved.construtora) !== construtoraFilter) {
      continue;
    }
    if (localizacaoFilter && normalizeArea(resolved.localizacao) !== localizacaoFilter) {
      continue;
    }

    const descricao = String(item.colO?.valorFormatado || "").replace(/\s+/g, " ").trim();
    if (!descricao) continue;

    totalLinhasAvaliadas += 1;

    const derived = deriveOwnRowUnitPrice(item);
    if (!derived || !Number.isFinite(derived.precoUnitario) || derived.precoUnitario <= 0) {
      totalIgnoradosSemPreco += 1;
      continue;
    }

    const rawSinapi = String(item.codigoSinapi || "").trim();
    const fallbackSinapi = rawSinapi ? "" : extractSinapiCodeFromDescription(descricao);
    const codigoSinapi = rawSinapi || fallbackSinapi;
    const sinapiExtraidoDaDescricao = !rawSinapi && Boolean(fallbackSinapi);
    const sinapiNorm = normalizeText(codigoSinapi);
    const descNorm = normalizeArea(descricao);

    if (groupMode === "sinapi" && !sinapiNorm) {
      continue;
    }

    const groupKey = groupMode === "sinapi" ? `sinapi:${sinapiNorm}` : `desc:${descNorm}`;
    const origemInfo = getServicoOrigemInfo(item);
    const arquivoOrigem =
      origemInfo.kind === "excel"
        ? extractExcelFilename(item.logRegistro || "") || origemInfo.label
        : origemInfo.label;

    const occurrence: ServicePriceOccurrence = {
      id: item.id || `row-${item.rowNumber || originalIndex}-${originalIndex}`,
      key: resolved.key,
      localizacao: resolved.localizacao || "Sem localização",
      poligonal: resolved.poligonal || "",
      numeroSelo: resolved.numeroSelo || "—",
      construtora: resolved.construtora || "",
      proprietario: String(item.proprietario || "").trim(),
      tipo: String(item.colM?.valorFormatado || "").replace(/\s+/g, " ").trim() || "Serviço",
      descricao,
      codigoSinapi,
      sinapiExtraidoDaDescricao,
      unidade: derived.unidade,
      qtdOriginal: derived.qtdOriginal,
      adicao: derived.adicao,
      supressao: derived.supressao,
      qtdFinal: derived.qtdFinal,
      valorFinal: derived.valorFinal,
      precoUnitario: derived.precoUnitario,
      precoUnitarioExato: derived.precoUnitarioExato,
      precoDerivacao: derived.derivacao,
      origemKind: origemInfo.kind,
      origemLabel: origemInfo.label,
      arquivoOrigem,
      laudo: String(item.laudo || "").trim(),
      itemNumero: String(item.itemNumero || "").trim(),
      ...(item.id ? { servicoId: item.id } : {}),
    };

    totalOcorrenciasComPreco += 1;
    uniqueSealsAll.add(resolved.key);

    const list = groupMap.get(groupKey) || [];
    list.push(occurrence);
    groupMap.set(groupKey, list);
  }

  const totalServicosUnicos = groupMap.size;
  const grupos: ServiceUnitPriceGroup[] = [];
  let totalPrecosIguais = 0;
  let totalPrecosDivergentes = 0;
  let totalDivergenciasReais = 0;
  let totalApenasArredondamento = 0;
  let totalOcorrenciasIguais = 0;
  let totalOcorrenciasDivergentes = 0;
  let maiorVariacaoReais = 0;

  for (const [key, rawItems] of groupMap.entries()) {
    const isSingleton = rawItems.length < 2;
    if (isSingleton && !includeSingletons) continue;
    const itens = [...rawItems].sort(sortOccurrences);

    const bandsByPrice = new Map<number, ServicePriceOccurrence[]>();
    const tipoSet = new Set<string>();
    const sinapiSet = new Set<string>();
    const unidadeSet = new Set<string>();
    const origemSet = new Set<"planilha" | "excel" | "app">();
    const seloKeys = new Set<string>();

    for (const occ of itens) {
      const priceKey = round2(occ.precoUnitario);
      const list = bandsByPrice.get(priceKey) || [];
      list.push(occ);
      bandsByPrice.set(priceKey, list);

      if (occ.tipo) tipoSet.add(occ.tipo);
      if (occ.codigoSinapi) sinapiSet.add(occ.codigoSinapi);
      if (occ.unidade) unidadeSet.add(occ.unidade);
      origemSet.add(occ.origemKind);
      seloKeys.add(occ.key);
    }

    const faixasPreco: ServicePriceBand[] = Array.from(bandsByPrice.entries())
      .map(([precoUnitario, bandItems]) => {
        const bandSeals = new Set(bandItems.map((i) => i.key));
        const bandLocais = Array.from(
          new Set(
            bandItems.map((i) =>
              formatLocationShort(i.localizacao, i.poligonal, i.numeroSelo),
            ),
          ),
        );
        const bandOrigens = Array.from(new Set(bandItems.map((i) => i.origemKind)));
        return {
          precoUnitario,
          ocorrencias: bandItems.length,
          selosUnicos: bandSeals.size,
          locaisResumo: bandLocais,
          origens: bandOrigens,
          itens: bandItems,
        };
      })
      .sort(
        (a, b) =>
          b.ocorrencias - a.ocorrencias || a.precoUnitario - b.precoUnitario,
      );

    const prices = faixasPreco.map((f) => f.precoUnitario);
    const precoMin = Math.min(...prices);
    const precoMax = Math.max(...prices);
    const variacaoReais = round2(precoMax - precoMin);
    const variacaoPct = precoMin > 0 ? round2(((precoMax - precoMin) / precoMin) * 100) : 0;
    const status: PriceStudyStatus = faixasPreco.length > 1 ? "divergentes" : "iguais";
    const isRoundingOnly =
      status === "divergentes" && variacaoReais <= ROUNDING_TOLERANCE_REAIS;
    const hasRealDivergence =
      status === "divergentes" && variacaoReais > ROUNDING_TOLERANCE_REAIS;

    if (status === "divergentes") {
      totalPrecosDivergentes += 1;
      totalOcorrenciasDivergentes += itens.length;
      if (isRoundingOnly) totalApenasArredondamento += 1;
      else totalDivergenciasReais += 1;
      if (variacaoReais > maiorVariacaoReais) maiorVariacaoReais = variacaoReais;
    } else if (!isSingleton) {
      totalPrecosIguais += 1;
      totalOcorrenciasIguais += itens.length;
    }

    const origens = Array.from(origemSet);
    const codigosSinapi = Array.from(sinapiSet).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { numeric: true }),
    );
    const tipos = Array.from(tipoSet).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { sensitivity: "base" }),
    );
    const unidades = Array.from(unidadeSet).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { sensitivity: "base" }),
    );

    grupos.push({
      key,
      groupMode,
      descricao: pickMostFrequentString(itens.map((i) => i.descricao)),
      tipoPrincipal: pickMostFrequentString(itens.map((i) => i.tipo)) || "Serviço",
      tipos,
      codigosSinapi,
      unidades,
      hasMultipleSinapi: codigosSinapi.length > 1,
      status,
      isRoundingOnly,
      hasRealDivergence,
      isSingleton,
      totalOcorrencias: itens.length,
      selosUnicos: seloKeys.size,
      precoMin,
      precoMax,
      variacaoReais,
      variacaoPct,
      hasMixedOrigins: origens.length > 1,
      origens,
      faixasPreco,
      itens,
    });
  }

  grupos.sort((a, b) => {
    const rank = (g: ServiceUnitPriceGroup) => {
      if (g.hasRealDivergence) return 0;
      if (g.isRoundingOnly) return 1;
      if (!g.isSingleton) return 2;
      return 3;
    };
    const rDiff = rank(a) - rank(b);
    if (rDiff !== 0) return rDiff;
    if (a.status === "divergentes" && b.variacaoReais !== a.variacaoReais) {
      return b.variacaoReais - a.variacaoReais;
    }
    if (b.totalOcorrencias !== a.totalOcorrencias) {
      return b.totalOcorrencias - a.totalOcorrencias;
    }
    return a.descricao.localeCompare(b.descricao, "pt-BR", { sensitivity: "base" });
  });

  const totalServicosRepetidos = totalPrecosIguais + totalPrecosDivergentes;

  return {
    groupMode,
    totalLinhasAvaliadas,
    totalOcorrenciasComPreco,
    totalIgnoradosSemPreco,
    totalServicosUnicos,
    totalServicosRepetidos,
    totalPrecosIguais,
    totalPrecosDivergentes,
    totalDivergenciasReais,
    totalApenasArredondamento,
    totalOcorrenciasIguais,
    totalOcorrenciasDivergentes,
    totalSelosEnvolvidos: uniqueSealsAll.size,
    maiorVariacaoReais,
    grupos,
  };
}
