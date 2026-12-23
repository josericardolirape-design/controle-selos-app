import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
} from "../services/checklistClient";
import type {
  AreaItem,
  MoradorCpfItem,
  SeloItem,
  ServicoSeloItem,
} from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
import { resolveAreaByLocationName } from "./areaResolution";
import {
  extractDocumentFilenameMetadataFromLog,
  parseDocumentFilenameMetadata,
} from "./documentFilenameParser";
import { locationsAliasMatch } from "./excelServicosBatch";
import { formatCpfDigits } from "./pdfFirstPageReader";
import {
  type CatalogoUnitPriceMap,
  buildCatalogoUnitPriceMap,
  computeRowFinancialBreakdown,
  consolidateSeloServiceRows,
  isRowAppAdded,
  resolveSafeUnitPrice,
} from "./servicosFinancials";

function cleanCpfDigits(value: string | undefined | null): string {
  const digits = String(value || "").replace(/\D/g, "");
  return digits.length === 11 ? digits : "";
}

function polyKey(value: string | undefined | null): string {
  const raw = String(value || "").trim();
  return extractPolyCore(raw) || normalizeText(raw);
}

function round2(value: number): number {
  return Math.round(value * 100) / 100;
}

export type CpfUnifiedOrigin =
  | "excel_pdf"
  | "excel_com_cadastro"
  | "excel_log_only"
  | "pdf_only";

export type CpfUnifiedConflictCode =
  | "pdf_cpf_divergente"
  | "multiplos_selos_mesmo_cpf"
  | "multiplos_cpfs_mesmo_selo";

export type CpfUnifiedSealSource = "cadastro" | "excel";

export interface CpfUnifiedSealOccurrence {
  sealKey: string;
  seloId: string | null;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  sources: CpfUnifiedSealSource[];
}

export interface CpfUnifiedRecord {
  cpfDigits: string;
  cpfFormatted: string;
  proprietario: string;
  seloId: string | null;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  construtora: string;
  pdfUrl: string;
  pdfTitulo: string;
  pdfCpfDigits: string;
  pdfMatchConfirmed: boolean;
  origem: CpfUnifiedOrigin;
  conflitos: CpfUnifiedConflictCode[];
  sealOccurrences: CpfUnifiedSealOccurrence[];
  servicoIds: string[];
  servicos: ServicoSeloItem[];
  qtdItensOriginais: number;
  qtdItensAdicionadosApp: number;
  qtdItensAlterados: number;
  duplicatasIgnoradas: number;
  valorDuplicadoIgnorado: number;
  valorOriginalTotal: number;
  valorAdicoesTotal: number;
  valorSupressoesTotal: number;
  valorFinalTotal: number;
  valorColWTotal: number | null;
  divergenciaColW: boolean;
}

export interface CpfUnifiedRegistryResult {
  byCpf: Map<string, CpfUnifiedRecord>;
  records: CpfUnifiedRecord[];
  unlinkedServicesCount: number;
  conflictsCount: number;
}

/**
 * Constrói o Cadastro Único ancorado exclusivamente no CPF (11 dígitos),
 * cruzando os dados do Excel (`servicos_selos` + log de importação), do PDF
 * (`moradores_cpf.pdf_titulo` / `pdf_url`) e das adições/supressões manuais do app.
 *
 * Regras:
 * 1. O CPF é a chave primária única.
 * 2. Cada linha de serviço do Excel com CPF explícito pertence àquele CPF.
 * 3. Serviços manuais de adição/supressão (`APP`) herdam o CPF do selo somente
 *    quando o selo pertence a um único CPF (evitando contaminação entre titulares).
 * 4. PDFs cujo nome traz outro CPF são sinalizados como `pdf_cpf_divergente` e
 *    nunca confirmados para o CPF do Excel.
 * 5. A composição financeira respeita a tricotomia (via `consolidateSeloServiceRows`)
 *    e soma adições/supressões com `computeRowFinancialBreakdown`.
 */
export function buildCpfUnifiedRegistry(params: {
  servicos: ServicoSeloItem[];
  moradoresCpf: MoradorCpfItem[];
  selos: SeloItem[];
  areas?: AreaItem[];
  catalogoUnitPriceMap?: CatalogoUnitPriceMap;
}): CpfUnifiedRegistryResult {
  const areas = params.areas ?? [];
  const areaByKey = new Map<string, AreaItem>();
  const areaById = new Map<string, AreaItem>();
  for (const area of areas) {
    areaByKey.set(normalizeArea(area.nome), area);
    if (area.id) areaById.set(area.id, area);
  }

  const seloById = new Map<string, SeloItem>();
  const seloByComposite = new Map<string, SeloItem>();
  const polysByLocSeal = new Map<string, Set<string>>();
  for (const selo of params.selos) {
    if (selo.deleted_at) continue;
    if (selo.id) seloById.set(selo.id, selo);
    const area =
      (selo.area_id ? areaById.get(selo.area_id) : undefined) ||
      resolveAreaByLocationName(selo.localizacao, areas, areaByKey);
    const locKey = normalizeArea(area?.nome || selo.localizacao);
    const pKey = polyKey(selo.poligonal);
    const sKey = normalizeSeal(selo.numero_selo);
    if (locKey && sKey) {
      seloByComposite.set(`${locKey}::${pKey}::${sKey}`, selo);
      if (pKey) {
        const set = polysByLocSeal.get(`${locKey}::${sKey}`) || new Set<string>();
        set.add(pKey);
        polysByLocSeal.set(`${locKey}::${sKey}`, set);
      }
    }
  }

  const resolveSealKeyFromParts = (
    seloId: string | null | undefined,
    localizacao: string,
    poligonal: string,
    numeroSelo: string,
  ): string => {
    const matched = seloId ? seloById.get(seloId) : undefined;
    const locRaw = matched?.localizacao || localizacao;
    const area =
      (matched?.area_id ? areaById.get(matched.area_id) : undefined) ||
      resolveAreaByLocationName(locRaw, areas, areaByKey);
    const locKey = normalizeArea(area?.nome || locRaw);
    const pKey = polyKey(matched?.poligonal || poligonal);
    const sKey = normalizeSeal(matched?.numero_selo || numeroSelo);
    if (!locKey && !sKey) return "";
    return `${locKey}::${pKey}::${sKey}`;
  };

  type SealObservation = {
    sealKey: string;
    locKey: string;
    pKey: string;
    sKey: string;
    seloId: string | null;
    numeroSelo: string;
    localizacao: string;
    poligonal: string;
    sources: Set<CpfUnifiedSealSource>;
    rawKeys: Set<string>;
  };

  const splitSealKey = (key: string): { locKey: string; pKey: string; sKey: string } => {
    const [locKey = "", pKey = "", sKey = ""] = key.split("::");
    return { locKey, pKey, sKey };
  };

  const areSealObservationsEquivalent = (a: SealObservation, b: SealObservation): boolean => {
    const aValidId = a.seloId && seloById.has(a.seloId) ? a.seloId : null;
    const bValidId = b.seloId && seloById.has(b.seloId) ? b.seloId : null;
    if (aValidId && bValidId && aValidId !== bValidId) return false;
    if (aValidId && bValidId && aValidId === bValidId) return true;
    if (!a.sKey || !b.sKey || a.sKey !== b.sKey) return false;
    if (!a.locKey || !b.locKey) return false;

    const sameLoc =
      a.locKey === b.locKey ||
      Boolean(
        a.localizacao &&
          b.localizacao &&
          locationsAliasMatch(a.localizacao, b.localizacao),
      );
    if (!sameLoc) return false;

    if (a.pKey && b.pKey) {
      return a.pKey === b.pKey;
    }

    // Se uma das origens veio sem poligonal, só colapsa se não houver mais de uma poligonal
    // cadastrada para aquele mesmo par localização + selo.
    const refLocKey = a.pKey ? a.locKey : b.locKey;
    const polysA = polysByLocSeal.get(`${refLocKey}::${a.sKey}`);
    const polysB = polysByLocSeal.get(`${a.locKey}::${a.sKey}`);
    if ((polysA && polysA.size > 1) || (polysB && polysB.size > 1)) {
      return false;
    }
    return true;
  };

  const collapseSealObservations = (obsMap: Map<string, SealObservation>): SealObservation[] => {
    const ranked = Array.from(obsMap.values()).sort((a, b) => {
      const aScore =
        (a.seloId && seloById.has(a.seloId) ? 100 : 0) +
        (a.pKey ? 20 : 0) +
        (a.locKey ? 10 : 0) +
        (a.sources.has("cadastro") ? 5 : 0);
      const bScore =
        (b.seloId && seloById.has(b.seloId) ? 100 : 0) +
        (b.pKey ? 20 : 0) +
        (b.locKey ? 10 : 0) +
        (b.sources.has("cadastro") ? 5 : 0);
      return bScore - aScore;
    });

    const clusters: SealObservation[] = [];
    for (const obs of ranked) {
      const target = clusters.find((c) => areSealObservationsEquivalent(c, obs));
      if (!target) {
        clusters.push({
          ...obs,
          sources: new Set(obs.sources),
          rawKeys: new Set(obs.rawKeys),
        });
      } else {
        for (const src of obs.sources) target.sources.add(src);
        for (const rk of obs.rawKeys) target.rawKeys.add(rk);
        if ((!target.seloId || !seloById.has(target.seloId)) && obs.seloId && seloById.has(obs.seloId)) {
          target.seloId = obs.seloId;
        }
        if (!target.pKey && obs.pKey) {
          target.pKey = obs.pKey;
          target.poligonal = obs.poligonal;
        }
        if (!target.localizacao && obs.localizacao) {
          target.localizacao = obs.localizacao;
          target.locKey = obs.locKey;
        }
        if (!target.numeroSelo && obs.numeroSelo) {
          target.numeroSelo = obs.numeroSelo;
        }
      }
    }
    return clusters;
  };

  type MutableEntry = {
    cpfDigits: string;
    proprietario: string;
    seloId: string | null;
    numeroSelo: string;
    localizacao: string;
    poligonal: string;
    pdfUrl: string;
    pdfTitulo: string;
    pdfCpfDigits: string;
    pdfMatchConfirmed: boolean;
    hasCadastro: boolean;
    hasExcelServices: boolean;
    hasPdf: boolean;
    sealKeys: Set<string>;
    sealObservations: Map<string, SealObservation>;
    conflitos: Set<CpfUnifiedConflictCode>;
    consolidatedItems: Array<{
      item: ServicoSeloItem;
      duplicatesIgnored: number;
      valueIgnored: number;
    }>;
  };

  const entriesByCpf = new Map<string, MutableEntry>();
  const ensureEntry = (cpfDigits: string): MutableEntry => {
    let entry = entriesByCpf.get(cpfDigits);
    if (!entry) {
      entry = {
        cpfDigits,
        proprietario: "",
        seloId: null,
        numeroSelo: "",
        localizacao: "",
        poligonal: "",
        pdfUrl: "",
        pdfTitulo: "",
        pdfCpfDigits: "",
        pdfMatchConfirmed: false,
        hasCadastro: false,
        hasExcelServices: false,
        hasPdf: false,
        sealKeys: new Set<string>(),
        sealObservations: new Map<string, SealObservation>(),
        conflitos: new Set<CpfUnifiedConflictCode>(),
        consolidatedItems: [],
      };
      entriesByCpf.set(cpfDigits, entry);
    }
    return entry;
  };

  const recordSealObservation = (
    entry: MutableEntry,
    sealKey: string,
    source: CpfUnifiedSealSource,
    details: {
      seloId: string | null;
      numeroSelo: string;
      localizacao: string;
      poligonal: string;
    },
  ) => {
    if (!sealKey) return;
    entry.sealKeys.add(sealKey);
    const existing = entry.sealObservations.get(sealKey);
    if (existing) {
      existing.sources.add(source);
      existing.rawKeys.add(sealKey);
      if ((!existing.seloId || !seloById.has(existing.seloId)) && details.seloId && seloById.has(details.seloId)) {
        existing.seloId = details.seloId;
      }
      if (!existing.localizacao && details.localizacao) existing.localizacao = details.localizacao;
      if (!existing.poligonal && details.poligonal) existing.poligonal = details.poligonal;
      if (!existing.numeroSelo && details.numeroSelo) existing.numeroSelo = details.numeroSelo;
      return;
    }
    const { locKey, pKey, sKey } = splitSealKey(sealKey);
    entry.sealObservations.set(sealKey, {
      sealKey,
      locKey,
      pKey,
      sKey,
      seloId: details.seloId,
      numeroSelo: details.numeroSelo,
      localizacao: details.localizacao,
      poligonal: details.poligonal,
      sources: new Set<CpfUnifiedSealSource>([source]),
      rawKeys: new Set<string>([sealKey]),
    });
  };

  const cpfsBySealKey = new Map<string, Set<string>>();
  const cpfsBySealId = new Map<string, Set<string>>();
  const registerCpfOnSeal = (cpfDigits: string, sealKey: string, seloId?: string | null) => {
    if (sealKey) {
      const list = cpfsBySealKey.get(sealKey) || new Set<string>();
      list.add(cpfDigits);
      cpfsBySealKey.set(sealKey, list);
    }
    if (seloId) {
      const list = cpfsBySealId.get(seloId) || new Set<string>();
      list.add(cpfDigits);
      cpfsBySealId.set(seloId, list);
    }
  };

  // 1) Carrega o cadastro de moradores (Excel + PDF) ancorado em CPF
  for (const morador of params.moradoresCpf) {
    const cpfDigits = cleanCpfDigits(morador.cpf_digits || morador.cpf);
    if (!cpfDigits) continue;
    const entry = ensureEntry(cpfDigits);
    entry.hasCadastro = true;

    const ownerName = String(morador.proprietario || "").trim();
    if (!entry.proprietario && ownerName) {
      entry.proprietario = ownerName;
    }

    const sKey = resolveSealKeyFromParts(
      morador.selo_id,
      morador.localizacao,
      morador.poligonal,
      morador.numero_selo,
    );
    const matchedSelo =
      (morador.selo_id ? seloById.get(morador.selo_id) : undefined) ||
      (sKey ? seloByComposite.get(sKey) : undefined);

    if (sKey) {
      recordSealObservation(entry, sKey, "cadastro", {
        seloId: matchedSelo?.id ?? morador.selo_id ?? null,
        numeroSelo: String(matchedSelo?.numero_selo || morador.numero_selo || "").trim(),
        localizacao: String(matchedSelo?.localizacao || morador.localizacao || "").trim(),
        poligonal: String(matchedSelo?.poligonal || morador.poligonal || "").trim(),
      });
      registerCpfOnSeal(cpfDigits, sKey, matchedSelo?.id ?? morador.selo_id);
    }

    if (!entry.seloId && matchedSelo?.id) entry.seloId = matchedSelo.id;
    if (!entry.numeroSelo && (matchedSelo?.numero_selo || morador.numero_selo)) {
      entry.numeroSelo = String(matchedSelo?.numero_selo || morador.numero_selo || "").trim();
    }
    if (!entry.localizacao && (matchedSelo?.localizacao || morador.localizacao)) {
      entry.localizacao = String(matchedSelo?.localizacao || morador.localizacao || "").trim();
    }
    if (!entry.poligonal && (matchedSelo?.poligonal || morador.poligonal)) {
      entry.poligonal = String(matchedSelo?.poligonal || morador.poligonal || "").trim();
    }

    const pdfTitulo = String(morador.pdf_titulo || morador.pdf_titulo_base || "").trim();
    const pdfUrl = String(morador.pdf_url || "").trim();
    if (pdfTitulo || pdfUrl) {
      entry.hasPdf = true;
      const pdfMeta = pdfTitulo ? parseDocumentFilenameMetadata(pdfTitulo) : null;
      const pdfCpf = cleanCpfDigits(pdfMeta?.cpfDigits);
      if (pdfCpf && pdfCpf !== cpfDigits) {
        entry.conflitos.add("pdf_cpf_divergente");
        if (!entry.pdfTitulo) entry.pdfTitulo = pdfTitulo;
        if (!entry.pdfCpfDigits) entry.pdfCpfDigits = pdfCpf;
      } else {
        if (pdfUrl) entry.pdfUrl = pdfUrl;
        if (pdfTitulo) entry.pdfTitulo = pdfTitulo;
        if (pdfCpf) {
          entry.pdfCpfDigits = pdfCpf;
          entry.pdfMatchConfirmed = true;
        }
      }
    }
  }

  // 2) Consolida serviços (tricotomia ativa; adições/supressões APP preservadas)
  const effectiveCatalogoMap =
    params.catalogoUnitPriceMap ?? buildCatalogoUnitPriceMap([], params.servicos);
  const consolidatedServices = consolidateSeloServiceRows({
    servicos: params.servicos,
    areas,
    selosReferencia: params.selos,
    catalogoUnitPriceMap: effectiveCatalogoMap,
  });

  // 3) Vincula serviços com CPF explícito (log do Excel) diretamente ao seu CPF
  const deferredAppRows: typeof consolidatedServices = [];
  let unlinkedServicesCount = 0;

  for (const consolidated of consolidatedServices) {
    const { item } = consolidated;
    const logMeta = extractDocumentFilenameMetadataFromLog(item.logRegistro || "");
    const serviceCpf = cleanCpfDigits(logMeta?.cpfDigits);

    if (!serviceCpf) {
      if (isRowAppAdded(item)) {
        deferredAppRows.push(consolidated);
      } else {
        // Fallback: se o serviço sem CPF explícito estiver em um selo que pertence
        // a um único CPF no cadastro, associa somente nesse caso inequívoco.
        const fallbackSealKey = resolveSealKeyFromParts(
          item.selo_id ?? "",
          item.localizacaoTratada || "",
          item.poligonalTratada || "",
          item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`,
        );
        const byId = item.selo_id ? cpfsBySealId.get(item.selo_id) : undefined;
        const byKey = fallbackSealKey ? cpfsBySealKey.get(fallbackSealKey) : undefined;
        const candidates = byId && byId.size > 0 ? byId : byKey;
        if (candidates && candidates.size === 1) {
          const onlyCpf = Array.from(candidates)[0];
          const entry = ensureEntry(onlyCpf);
          entry.hasExcelServices = true;
          entry.consolidatedItems.push({
            item,
            duplicatesIgnored: consolidated.duplicatesIgnored,
            valueIgnored: consolidated.valueIgnored,
          });
        } else {
          unlinkedServicesCount += 1;
        }
      }
      continue;
    }

    const entry = ensureEntry(serviceCpf);
    entry.hasExcelServices = true;
    entry.consolidatedItems.push({
      item,
      duplicatesIgnored: consolidated.duplicatesIgnored,
      valueIgnored: consolidated.valueIgnored,
    });

    if (!entry.proprietario) {
      const candidateOwner = String(item.proprietario || logMeta?.proprietario || "").trim();
      if (candidateOwner) entry.proprietario = candidateOwner;
    }

    const rawSeal = String(
      item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`,
    ).trim();
    const sKey = resolveSealKeyFromParts(
      item.selo_id ?? "",
      item.localizacaoTratada || "",
      item.poligonalTratada || "",
      rawSeal,
    );
    if (sKey) {
      const matchedItemSelo =
        (item.selo_id ? seloById.get(item.selo_id) : undefined) ||
        seloByComposite.get(sKey);
      recordSealObservation(entry, sKey, "excel", {
        seloId: matchedItemSelo?.id ?? item.selo_id ?? null,
        numeroSelo: String(matchedItemSelo?.numero_selo || rawSeal || "").trim(),
        localizacao: String(matchedItemSelo?.localizacao || item.localizacaoTratada || "").trim(),
        poligonal: String(matchedItemSelo?.poligonal || item.poligonalTratada || "").trim(),
      });
      registerCpfOnSeal(serviceCpf, sKey, matchedItemSelo?.id ?? item.selo_id);
    }

    if (!entry.seloId && item.selo_id && seloById.has(item.selo_id)) {
      entry.seloId = item.selo_id;
    }
    if (!entry.numeroSelo && rawSeal) entry.numeroSelo = rawSeal;
    if (!entry.localizacao && item.localizacaoTratada) {
      entry.localizacao = item.localizacaoTratada.trim();
    }
    if (!entry.poligonal && item.poligonalTratada) {
      entry.poligonal = item.poligonalTratada.trim();
    }
  }

  // 4) Vincula adições e supressões manuais (APP) ao único CPF daquele selo
  for (const consolidated of deferredAppRows) {
    const { item } = consolidated;
    const rawSeal = String(
      item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`,
    ).trim();
    const sKey = resolveSealKeyFromParts(
      item.selo_id ?? "",
      item.localizacaoTratada || "",
      item.poligonalTratada || "",
      rawSeal,
    );
    const byId = item.selo_id ? cpfsBySealId.get(item.selo_id) : undefined;
    const byKey = sKey ? cpfsBySealKey.get(sKey) : undefined;
    const candidates = byId && byId.size > 0 ? byId : byKey;

    if (candidates && candidates.size === 1) {
      const onlyCpf = Array.from(candidates)[0];
      const entry = ensureEntry(onlyCpf);
      entry.consolidatedItems.push({
        item,
        duplicatesIgnored: consolidated.duplicatesIgnored,
        valueIgnored: consolidated.valueIgnored,
      });
    } else {
      unlinkedServicesCount += 1;
    }
  }

  // 5) Calcula conflitos e totais financeiros exatos por CPF
  const byCpf = new Map<string, CpfUnifiedRecord>();
  const records: CpfUnifiedRecord[] = [];
  let conflictsCount = 0;

  for (const entry of entriesByCpf.values()) {
    const collapsedSeals = collapseSealObservations(entry.sealObservations);
    if (collapsedSeals.length > 1) {
      entry.conflitos.add("multiplos_selos_mesmo_cpf");
    }
    const sealOccurrences: CpfUnifiedSealOccurrence[] = collapsedSeals.map((obs) => ({
      sealKey: obs.sealKey,
      seloId: obs.seloId,
      numeroSelo: obs.numeroSelo,
      localizacao: obs.localizacao,
      poligonal: obs.poligonal,
      sources: Array.from(obs.sources),
    }));
    for (const sKey of entry.sealKeys) {
      const owners = cpfsBySealKey.get(sKey);
      if (owners && owners.size > 1) {
        entry.conflitos.add("multiplos_cpfs_mesmo_selo");
      }
    }

    // Constrói mapa de preços unitários exclusivamente das linhas originais deste CPF
    const ownUnitMap: CatalogoUnitPriceMap = { byPair: new Map(), byDesc: new Map() };
    for (const ci of entry.consolidatedItems) {
      if (isRowAppAdded(ci.item)) continue;
      const descNorm = normalizeArea(ci.item.colO?.valorFormatado || "");
      if (!descNorm) continue;
      const ownUnit = resolveSafeUnitPrice(ci.item);
      if (ownUnit === null || ownUnit <= 0) continue;
      const tipoNorm = normalizeArea(ci.item.colM?.valorFormatado || "");
      if (tipoNorm && !ownUnitMap.byPair.has(`${tipoNorm}::${descNorm}`)) {
        ownUnitMap.byPair.set(`${tipoNorm}::${descNorm}`, ownUnit);
      }
      if (!ownUnitMap.byDesc.has(descNorm)) {
        ownUnitMap.byDesc.set(descNorm, ownUnit);
      }
    }

    let qtdItensOriginais = 0;
    let qtdItensAdicionadosApp = 0;
    let qtdItensAlterados = 0;
    let duplicatasIgnoradas = 0;
    let valorDuplicadoIgnorado = 0;
    let valorOriginalTotal = 0;
    let valorAdicoesTotal = 0;
    let valorSupressoesTotal = 0;
    let valorFinalTotal = 0;
    let valorColWTotal = 0;
    let hasColW = false;
    const servicoIds: string[] = [];
    const servicos: ServicoSeloItem[] = [];

    for (const ci of entry.consolidatedItems) {
      const { item } = ci;
      if (item.id) servicoIds.push(item.id);
      servicos.push(item);

      const fin = computeRowFinancialBreakdown(item, effectiveCatalogoMap, ownUnitMap);
      if (fin.isAppAdded) {
        qtdItensAdicionadosApp += 1;
      } else {
        qtdItensOriginais += 1;
      }
      if (fin.adicao > 0 || fin.supressao > 0 || fin.isAppAdded) {
        qtdItensAlterados += 1;
      }
      duplicatasIgnoradas += ci.duplicatesIgnored;
      valorDuplicadoIgnorado = round2(valorDuplicadoIgnorado + ci.valueIgnored);
      valorOriginalTotal = round2(valorOriginalTotal + fin.valorOriginal);
      valorAdicoesTotal = round2(valorAdicoesTotal + fin.valorAdicao);
      valorSupressoesTotal = round2(valorSupressoesTotal + fin.valorSupressao);
      valorFinalTotal = round2(valorFinalTotal + fin.valorFinalCalculado);
      if (fin.valorColW !== null) {
        valorColWTotal = round2(valorColWTotal + fin.valorColW);
        hasColW = true;
      }
    }

    const matchedSelo = entry.seloId ? seloById.get(entry.seloId) : undefined;
    const area =
      (matchedSelo?.area_id ? areaById.get(matchedSelo.area_id) : undefined) ||
      resolveAreaByLocationName(entry.localizacao, areas, areaByKey);
    const construtora = area?.construtora || "Sem construtora";

    // Preenche URL de PDF apenas do selo vinculado se não houve conflito de CPF
    let pdfUrl = entry.pdfUrl;
    if (!pdfUrl && !entry.conflitos.has("pdf_cpf_divergente") && matchedSelo?.laudo_pdf_url) {
      pdfUrl = matchedSelo.laudo_pdf_url;
    }

    const origem: CpfUnifiedOrigin =
      entry.hasExcelServices && entry.pdfMatchConfirmed
        ? "excel_pdf"
        : entry.hasExcelServices && entry.hasCadastro
          ? "excel_com_cadastro"
          : entry.hasExcelServices
            ? "excel_log_only"
            : "pdf_only";

    const conflitosList = Array.from(entry.conflitos);
    if (conflitosList.length > 0) conflictsCount += 1;

    const record: CpfUnifiedRecord = {
      cpfDigits: entry.cpfDigits,
      cpfFormatted: formatCpfDigits(entry.cpfDigits),
      proprietario: entry.proprietario,
      seloId: entry.seloId,
      numeroSelo: matchedSelo?.numero_selo || entry.numeroSelo,
      localizacao: area?.nome || matchedSelo?.localizacao || entry.localizacao,
      poligonal: matchedSelo?.poligonal || entry.poligonal,
      construtora,
      pdfUrl,
      pdfTitulo: entry.pdfTitulo,
      pdfCpfDigits: entry.pdfCpfDigits,
      pdfMatchConfirmed: entry.pdfMatchConfirmed,
      origem,
      conflitos: conflitosList,
      sealOccurrences,
      servicoIds,
      servicos,
      qtdItensOriginais,
      qtdItensAdicionadosApp,
      qtdItensAlterados,
      duplicatasIgnoradas,
      valorDuplicadoIgnorado,
      valorOriginalTotal,
      valorAdicoesTotal,
      valorSupressoesTotal,
      valorFinalTotal,
      valorColWTotal: hasColW ? valorColWTotal : null,
      divergenciaColW: hasColW && Math.abs(valorColWTotal - valorFinalTotal) >= 0.05,
    };

    byCpf.set(record.cpfDigits, record);
    records.push(record);
  }

  records.sort(
    (a, b) =>
      b.valorFinalTotal - a.valorFinalTotal ||
      a.proprietario.localeCompare(b.proprietario, "pt-BR", { sensitivity: "base" }),
  );

  return {
    byCpf,
    records,
    unlinkedServicesCount,
    conflictsCount,
  };
}
