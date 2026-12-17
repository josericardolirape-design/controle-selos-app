import Dexie, { type Table } from "dexie";
import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
} from "../services/checklistClient";
import type {
  AreaItem,
  LocalCacheState,
  MoradorCpfItem,
  ParRecente,
  PoligonalItem,
  RegionMapsMap,
  ResumoConstrutora,
  ResumoResponse,
  SeloFinalizado,
  SeloItem,
  ServicoSeloBuscaResponse,
  ServicoSeloItem,
  SyncOutboxItem,
  VistoriaItem,
} from "../types/checklist";

export interface AreaRecord extends AreaItem {
  nome_normalizado: string;
  version: number;
  updated_at: string;
}

export interface PoligonalRecord extends PoligonalItem {
  localizacao_normalizada: string;
  poligonal_normalizada: string;
  version: number;
  updated_at: string;
}

export interface SeloRecord extends SeloItem {
  localizacao_normalizada: string;
  poligonal_normalizada: string;
  numero_selo_normalizado: string;
  version: number;
  updated_at: string;
}

export interface VistoriaRecord extends VistoriaItem {
  localizacao_normalizada: string;
  poligonal_normalizada: string;
  version: number;
  updated_at: string;
}

export interface ServicoSeloRecord extends ServicoSeloItem {
  id: string;
  localizacao_normalizada: string;
  poligonal_normalizada: string;
  selo_normalizado: string;
  version: number;
  updated_at: string;
}

export interface MoradorCpfRecord extends MoradorCpfItem {
  localizacao_normalizada: string;
  poligonal_normalizada: string;
  numero_selo_normalizado: string;
}

export interface MetaRecord {
  key: string;
  value: unknown;
}

export class ChecklistDexieDB extends Dexie {
  areas!: Table<AreaRecord, string>;
  poligonais!: Table<PoligonalRecord, string>;
  selos!: Table<SeloRecord, string>;
  visitorias!: Table<VistoriaRecord, string>;
  servicos_selos!: Table<ServicoSeloRecord, string>;
  moradores_cpf!: Table<MoradorCpfRecord, string>;
  fila_operacoes!: Table<SyncOutboxItem, string>;
  meta!: Table<MetaRecord, string>;

  constructor(dbName = "checklist_obras_offline_v1") {
    super(dbName);
    this.version(1).stores({
      areas: "id, nome_normalizado, construtora, updated_at",
      poligonais: "id, area_id, localizacao_normalizada, poligonal_normalizada",
      selos:
        "id, localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado, status, data_fim, deleted_at",
      visitorias: "id, localizacao_normalizada, poligonal_normalizada, data_visitoria, deleted_at",
      servicos_selos:
        "id, legacy_row_number, localizacao_normalizada, poligonal_normalizada, selo_normalizado",
      fila_operacoes: "client_op_id, status, entity_id, created_at, next_retry_at",
      meta: "key",
    });
    this.version(2).stores({
      areas: "id, nome_normalizado, construtora, updated_at",
      poligonais: "id, area_id, localizacao_normalizada, poligonal_normalizada",
      selos:
        "id, localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado, status, data_fim, deleted_at",
      visitorias: "id, localizacao_normalizada, poligonal_normalizada, data_visitoria, deleted_at",
      servicos_selos:
        "id, legacy_row_number, localizacao_normalizada, poligonal_normalizada, selo_normalizado",
      moradores_cpf:
        "id, chave_unica, cpf_digits, selo_id, localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado",
      fila_operacoes: "client_op_id, status, entity_id, created_at, next_retry_at",
      meta: "key",
    });
    this.version(3).stores({
      areas: "id, nome_normalizado, construtora, updated_at",
      poligonais: "id, area_id, localizacao_normalizada, poligonal_normalizada",
      selos:
        "id, localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado, status, data_fim, deleted_at",
      visitorias: "id, localizacao_normalizada, poligonal_normalizada, data_visitoria, deleted_at",
      servicos_selos:
        "id, legacy_row_number, localizacao_normalizada, poligonal_normalizada, selo_normalizado",
      moradores_cpf:
        "id, chave_unica, cpf_digits, selo_id, localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado, pdf_titulo_base",
      fila_operacoes: "client_op_id, status, entity_id, created_at, next_retry_at",
      meta: "key",
    });
  }
}

export function createChecklistDb(dbName?: string): ChecklistDexieDB {
  return new ChecklistDexieDB(dbName);
}

export const db = createChecklistDb();

export function generateUuid(): string {
  if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") {
    return crypto.randomUUID();
  }
  const bytes = new Uint8Array(16);
  if (typeof crypto !== "undefined" && typeof crypto.getRandomValues === "function") {
    crypto.getRandomValues(bytes);
  } else {
    for (let i = 0; i < 16; i += 1) bytes[i] = Math.floor(Math.random() * 256);
  }
  bytes[6] = (bytes[6] & 0x0f) | 0x40;
  bytes[8] = (bytes[8] & 0x3f) | 0x80;
  const hex = Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
}

export function toAreaRecord(item: AreaItem): AreaRecord {
  return {
    id: item.id,
    nome: item.nome,
    construtora: item.construtora || "Sem construtora",
    link_localizacao: item.link_localizacao ? String(item.link_localizacao).trim() : "",
    rnl2_coluna_a: item.rnl2_coluna_a ? String(item.rnl2_coluna_a).trim() : "",
    nome_normalizado: normalizeArea(item.nome),
    legacy_id: item.legacy_id ?? null,
    version: item.version ?? 1,
    updated_at: item.updated_at || new Date().toISOString(),
  };
}

export function toPoligonalRecord(item: PoligonalItem): PoligonalRecord {
  const parsedPrevistos =
    item.qtd_selos_previstos !== undefined &&
    item.qtd_selos_previstos !== null &&
    String(item.qtd_selos_previstos).trim() !== "" &&
    Number.isFinite(Number(item.qtd_selos_previstos))
      ? Math.max(0, Math.round(Number(item.qtd_selos_previstos)))
      : null;

  return {
    id: item.id,
    area_id: item.area_id,
    localizacao: item.localizacao,
    poligonal: item.poligonal,
    qtd_selos_previstos: parsedPrevistos,
    localizacao_normalizada: normalizeArea(item.localizacao),
    poligonal_normalizada: normalizeText(item.poligonal),
    legacy_id: item.legacy_id ?? null,
    version: item.version ?? 1,
    updated_at: item.updated_at || new Date().toISOString(),
  };
}

export function toSeloRecord(item: SeloItem): SeloRecord {
  return {
    id: item.id,
    area_id: item.area_id ?? null,
    numero_selo: String(item.numero_selo || "").trim(),
    localizacao: String(item.localizacao || "").trim(),
    poligonal: String(item.poligonal || "").trim(),
    data_inicio: item.data_inicio,
    data_fim: item.data_fim ?? null,
    status: item.status === "finalizado" ? "finalizado" : "em_andamento",
    pendencia: String(item.pendencia || ""),
    laudo_pdf_url: item.laudo_pdf_url ? String(item.laudo_pdf_url).trim() : null,
    deleted_at: item.deleted_at ?? null,
    legacy_id: item.legacy_id ?? null,
    version: item.version ?? 1,
    updated_at: item.updated_at || new Date().toISOString(),
    ...(item.created_at ? { created_at: item.created_at } : {}),
    localizacao_normalizada: normalizeArea(item.localizacao),
    poligonal_normalizada: normalizeText(item.poligonal),
    numero_selo_normalizado: normalizeSeal(item.numero_selo),
    ...(item._pending ? { _pending: true } : {}),
    ...(item._conflict ? { _conflict: true } : {}),
  };
}

export function toVistoriaRecord(item: VistoriaItem): VistoriaRecord {
  return {
    id: item.id,
    area_id: item.area_id ?? null,
    localizacao: String(item.localizacao || "").trim(),
    poligonal: String(item.poligonal || "").trim(),
    efetivo: Number(item.efetivo),
    data_visitoria: item.data_visitoria,
    deleted_at: item.deleted_at ?? null,
    legacy_id: item.legacy_id ?? null,
    version: item.version ?? 1,
    updated_at: item.updated_at || new Date().toISOString(),
    localizacao_normalizada: normalizeArea(item.localizacao),
    poligonal_normalizada: normalizeText(item.poligonal),
    ...(item._pending ? { _pending: true } : {}),
  };
}

export function toServicoSeloRecord(item: ServicoSeloItem): ServicoSeloRecord {
  const id = item.id || `ss_row_${item.rowNumber}`;
  const seloMerged = item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`;
  const { seloAbaSelos: _omitSeloAbaSelos, ...restItem } = item;
  return {
    ...restItem,
    id,
    localizacao_normalizada: normalizeArea(item.localizacaoTratada || ""),
    poligonal_normalizada: normalizeText(item.poligonalTratada || ""),
    selo_normalizado: normalizeSeal(seloMerged),
    version: item.version ?? 1,
    updated_at: item.updated_at || new Date().toISOString(),
  };
}

export function toMoradorCpfRecord(item: MoradorCpfItem): MoradorCpfRecord {
  return {
    ...item,
    cpf_digits: String(item.cpf_digits || item.cpf || "").replace(/\D/g, ""),
    pdf_titulo: item.pdf_titulo ? String(item.pdf_titulo).trim() : "",
    pdf_titulo_base: item.pdf_titulo_base ? String(item.pdf_titulo_base).trim() : "",
    pdf_url: item.pdf_url ? String(item.pdf_url).trim() : "",
    localizacao_normalizada: normalizeArea(item.localizacao || ""),
    poligonal_normalizada: normalizeText(item.poligonal || ""),
    numero_selo_normalizado: normalizeSeal(item.numero_selo || ""),
    updated_at: item.updated_at || new Date().toISOString(),
  };
}

export async function getMetaValue<T>(targetDb: ChecklistDexieDB, key: string): Promise<T | null> {
  const row = await targetDb.meta.get(key);
  return row ? (row.value as T) : null;
}

export async function setMetaValue(
  targetDb: ChecklistDexieDB,
  key: string,
  value: unknown,
): Promise<void> {
  await targetDb.meta.put({ key, value });
}

export async function loadLocalSnapshot(targetDb: ChecklistDexieDB): Promise<LocalCacheState> {
  const [areas, poligonais, selos, paresMeta, regionMapsMeta, lastSyncedAt] = await Promise.all([
    targetDb.areas.toArray(),
    targetDb.poligonais.toArray(),
    targetDb.selos.filter((s) => !s.deleted_at).toArray(),
    getMetaValue<ParRecente[]>(targetDb, "pares_recentes"),
    getMetaValue<RegionMapsMap>(targetDb, "regiao_mapas_json"),
    getMetaValue<string | null>(targetDb, "last_synced_at"),
  ]);

  const sortedAreas = [...areas].sort((a, b) =>
    a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }),
  );

  const construtoras = Array.from(
    new Set(sortedAreas.map((a) => a.construtora).filter(Boolean)),
  ).sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base" }));

  const poligonaisPorArea: Record<string, string[]> = {};
  for (const poly of poligonais) {
    const key = poly.localizacao_normalizada;
    if (!poligonaisPorArea[key]) poligonaisPorArea[key] = [];
    if (!poligonaisPorArea[key].some((p) => normalizeText(p) === poly.poligonal_normalizada)) {
      poligonaisPorArea[key].push(poly.poligonal);
    }
  }
  for (const key of Object.keys(poligonaisPorArea)) {
    poligonaisPorArea[key].sort((a, b) =>
      a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
    );
  }

  const selosEmAndamento = selos.filter((s) => s.status === "em_andamento");

  return {
    areas: sortedAreas,
    construtoras,
    poligonaisPorArea,
    poligonaisDetalhadas: poligonais,
    pares: Array.isArray(paresMeta) ? paresMeta : [],
    regionMaps: regionMapsMeta && typeof regionMapsMeta === "object" ? regionMapsMeta : {},
    selosEmAndamento,
    selosTodos: selos,
    supportsServicosSelos: true,
    servicosSelosParserVersion: 5,
    lastSyncedAt: lastSyncedAt ?? null,
    supportsBatch: true,
  };
}

function daysBetweenIso(start: string, end: string): number {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) return 0;
  const startMs = new Date(`${start}T00:00:00Z`).getTime();
  const endMs = new Date(`${end}T00:00:00Z`).getTime();
  return Math.max(0, Math.round((endMs - startMs) / 86400000));
}

export async function computeOfflineResumo(
  targetDb: ChecklistDexieDB,
  params: { inicio: string; fim: string; construtora?: string; localizacao?: string },
): Promise<ResumoResponse> {
  const [areas, poligonais, allSelos, allVisitorias] = await Promise.all([
    targetDb.areas.toArray(),
    targetDb.poligonais.toArray(),
    targetDb.selos.filter((s) => !s.deleted_at).toArray(),
    targetDb.visitorias.filter((v) => !v.deleted_at).toArray(),
  ]);

  const companyByAreaKey = new Map<string, string>();
  for (const area of areas) {
    companyByAreaKey.set(area.nome_normalizado, area.construtora || "Sem construtora");
  }
  const companyFor = (localizacao: string) => {
    const exact = companyByAreaKey.get(normalizeArea(localizacao));
    if (exact) return exact;
    const segs = String(localizacao || "")
      .split(/[/|\-\u2012\u2013\u2014\u2015\u2212]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    for (let i = segs.length - 1; i >= 0; i -= 1) {
      const matched = companyByAreaKey.get(normalizeArea(segs[i]));
      if (matched) return matched;
    }
    return "Sem construtora";
  };

  const start = params.inicio <= params.fim ? params.inicio : params.fim;
  const end = params.inicio <= params.fim ? params.fim : params.inicio;

  const finalizadosAll = allSelos
    .filter(
      (s) =>
        s.status === "finalizado" &&
        Boolean(s.data_fim) &&
        (s.data_fim as string) >= start &&
        (s.data_fim as string) <= end,
    )
    .sort(
      (a, b) =>
        String(b.data_fim).localeCompare(String(a.data_fim)) ||
        a.numero_selo.localeCompare(b.numero_selo, "pt-BR", { numeric: true }),
    );

  const visitoriasInRange = allVisitorias.filter(
    (v) => v.data_visitoria >= start && v.data_visitoria <= end,
  );

  const somaEfetivo = visitoriasInRange.reduce((sum, v) => sum + (Number(v.efetivo) || 0), 0);
  const localizacoesSet = new Set(
    finalizadosAll.map((s) => normalizeArea(s.localizacao)).filter(Boolean),
  );

  // Total de selos por poligonal/construtora (considera qtd_selos_previstos quando cadastrada ou selos registrados)
  const registeredByPoly = new Map<string, { comp: string; count: number }>();
  for (const s of allSelos) {
    const key = `${s.localizacao_normalizada}::${s.poligonal_normalizada}`;
    const existing = registeredByPoly.get(key);
    if (existing) {
      existing.count += 1;
    } else {
      registeredByPoly.set(key, {
        comp: companyFor(s.localizacao),
        count: 1,
      });
    }
  }

  const plannedByPoly = new Map<string, { comp: string; previstos: number }>();
  for (const p of poligonais) {
    const rawPrev = p.qtd_selos_previstos;
    if (
      rawPrev === null ||
      rawPrev === undefined ||
      !Number.isFinite(Number(rawPrev)) ||
      Number(rawPrev) <= 0
    ) {
      continue;
    }
    const key = `${p.localizacao_normalizada}::${p.poligonal_normalizada}`;
    plannedByPoly.set(key, {
      comp: companyFor(p.localizacao),
      previstos: Math.round(Number(rawPrev)),
    });
  }

  const allPolyKeys = new Set<string>([
    ...registeredByPoly.keys(),
    ...plannedByPoly.keys(),
  ]);

  // Resumo por construtora (sempre considera o período total)
  const compGroups = new Map<
    string,
    {
      construtora: string;
      seals: number;
      totalSelos: number;
      visitorias: number;
      somaEfetivo: number;
      localizacoes: Set<string>;
    }
  >();
  const ensureCompGroup = (comp: string) => {
    let g = compGroups.get(comp);
    if (!g) {
      g = {
        construtora: comp,
        seals: 0,
        totalSelos: 0,
        visitorias: 0,
        somaEfetivo: 0,
        localizacoes: new Set<string>(),
      };
      compGroups.set(comp, g);
    }
    return g;
  };

  let totalSelosGeral = 0;
  for (const polyKey of allPolyKeys) {
    const reg = registeredByPoly.get(polyKey);
    const plan = plannedByPoly.get(polyKey);
    const polyTotal =
      plan && plan.previstos > 0
        ? Math.max(plan.previstos, reg?.count ?? 0)
        : (reg?.count ?? 0);
    if (polyTotal <= 0) continue;
    const comp = plan?.comp || reg?.comp || "Sem construtora";
    totalSelosGeral += polyTotal;
    ensureCompGroup(comp).totalSelos += polyTotal;
  }

  for (const s of finalizadosAll) {
    const g = ensureCompGroup(companyFor(s.localizacao));
    g.seals += 1;
    g.localizacoes.add(normalizeArea(s.localizacao));
  }
  for (const v of visitoriasInRange) {
    const g = ensureCompGroup(companyFor(v.localizacao));
    g.visitorias += 1;
    g.somaEfetivo += Number(v.efetivo) || 0;
    g.localizacoes.add(normalizeArea(v.localizacao));
  }

  const resumoConstrutoras: ResumoConstrutora[] = Array.from(compGroups.values())
    .sort((a, b) => a.construtora.localeCompare(b.construtora, "pt-BR", { sensitivity: "base" }))
    .map((g) => ({
      construtora: g.construtora,
      finalizados: g.seals,
      total_selos: g.totalSelos,
      percentual_executado:
        g.totalSelos > 0
          ? Math.min(100, Math.round((g.seals / g.totalSelos) * 1000) / 10)
          : null,
      visitorias: g.visitorias,
      media_efetivo: g.visitorias ? g.somaEfetivo / g.visitorias : null,
      soma_efetivo: g.somaEfetivo,
      produtividade: g.somaEfetivo ? g.seals / g.somaEfetivo : null,
      total_localizacoes: g.localizacoes.size,
    }));

  const targetComp = params.construtora ? normalizeText(params.construtora) : "";
  const targetLoc = params.localizacao ? normalizeArea(params.localizacao) : "";
  const finalizadosDetalhados: SeloFinalizado[] = finalizadosAll
    .filter(
      (s) =>
        (!targetComp || normalizeText(companyFor(s.localizacao)) === targetComp) &&
        (!targetLoc || normalizeArea(s.localizacao) === targetLoc),
    )
    .map((s) => ({
      numero_selo: s.numero_selo,
      construtora: companyFor(s.localizacao),
      localizacao: s.localizacao,
      poligonal: s.poligonal,
      data_inicio: s.data_inicio,
      data_fim: s.data_fim as string,
      duracao_dias: daysBetweenIso(s.data_inicio, s.data_fim as string),
    }));

  const somaDuracaoDias = finalizadosAll.reduce(
    (sum, s) => sum + daysBetweenIso(s.data_inicio, s.data_fim as string),
    0,
  );
  const tempoMedioExecucao = finalizadosAll.length ? somaDuracaoDias / finalizadosAll.length : null;
  const percentualExecutadoGeral =
    totalSelosGeral > 0
      ? Math.min(100, Math.round((finalizadosAll.length / totalSelosGeral) * 1000) / 10)
      : null;

  return {
    ok: true,
    resumo: {
      inicio: start,
      fim: end,
      finalizados: finalizadosAll.length,
      total_selos: totalSelosGeral,
      percentual_executado: percentualExecutadoGeral,
      visitorias: visitoriasInRange.length,
      media_efetivo: visitoriasInRange.length ? somaEfetivo / visitoriasInRange.length : null,
      soma_efetivo: somaEfetivo,
      produtividade: somaEfetivo ? finalizadosAll.length / somaEfetivo : null,
      tempo_medio_execucao: tempoMedioExecucao,
      total_localizacoes: localizacoesSet.size,
    },
    resumo_construtoras: resumoConstrutoras,
    finalizados: finalizadosDetalhados,
  };
}

function extractPolyCoreOffline(value: string): string {
  const norm = normalizeArea(value)
    .replace(/^(?:poligonal|polig|pol|ponto|pt)\s*/i, "")
    .replace(/\s+/g, " ")
    .trim();
  if (!norm) return "";
  return norm.replace(/\b0+(?=\d)/g, "");
}

function matchPolyOffline(candidate: string, target: string): boolean {
  const cNorm = normalizeText(candidate);
  const tNorm = normalizeText(target);
  if (!tNorm) return true;
  if (!cNorm) return false;
  if (cNorm === tNorm) return true;
  const cCore = extractPolyCoreOffline(candidate);
  const tCore = extractPolyCoreOffline(target);
  return Boolean(cCore && tCore && cCore === tCore);
}

export async function queryOfflineServicosSelos(
  targetDb: ChecklistDexieDB,
  params: {
    localizacao: string;
    poligonal: string;
    selo: string;
    apenasCruzados?: boolean;
    servicoIds?: string[];
  },
): Promise<ServicoSeloBuscaResponse> {
  const locKey = normalizeArea(params.localizacao);
  const polyRaw = String(params.poligonal || "").trim();
  const sealKey = normalizeSeal(params.selo);
  const apenasCruzados = params.apenasCruzados !== false;
  const selectedServiceIds = new Set((params.servicoIds || []).filter(Boolean));

  const [allSelos, allServicos] = await Promise.all([
    targetDb.selos.filter((s) => !s.deleted_at).toArray(),
    targetDb.servicos_selos.toArray(),
  ]);

  const selosMap = new Map<string, SeloRecord>();
  const selosById = new Map<string, SeloRecord>();
  const matchedSelosAba: SeloItem[] = [];
  for (const s of allSelos) {
    const key = `${s.localizacao_normalizada}::${s.poligonal_normalizada}::${s.numero_selo_normalizado}`;
    selosMap.set(key, s);
    if (s.id) selosById.set(s.id, s);
    const matchLoc = !locKey || s.localizacao_normalizada.includes(locKey);
    const matchPoly = !polyRaw || matchPolyOffline(s.poligonal, polyRaw);
    const matchSeal = !sealKey || s.numero_selo_normalizado === sealKey;
    if (matchLoc && matchPoly && matchSeal) {
      matchedSelosAba.push(s);
    }
  }

  const matchedItems: ServicoSeloItem[] = [];
  for (const row of allServicos) {
    const selectedById = selectedServiceIds.has(row.id);
    if (selectedServiceIds.size > 0 && !selectedById) continue;

    const rLoc = row.localizacao_normalizada;
    const rPoly = row.poligonal_normalizada;
    const rSeal =
      row.selo_normalizado || normalizeSeal(`${row.colunaI || ""}${row.colunaJ || ""}`);

    const matchesLoc =
      !locKey ||
      rLoc.includes(locKey) ||
      normalizeArea(row.colunaG || "").includes(locKey) ||
      (rLoc.length >= 4 && locKey.includes(rLoc));
    if (!selectedById && !matchesLoc) {
      continue;
    }
    if (
      !selectedById &&
      polyRaw &&
      !matchPolyOffline(row.poligonalTratada || rPoly, polyRaw)
    ) {
      continue;
    }
    if (!selectedById && sealKey && rSeal !== sealKey) continue;

    const crossKey = `${rLoc}::${rPoly}::${rSeal}`;
    let matchedSelo =
      (row.selo_id ? selosById.get(row.selo_id) : null) || selosMap.get(crossKey) || null;
    if (!matchedSelo && rSeal && rLoc.length >= 4) {
      matchedSelo =
        allSelos.find(
          (s) =>
            s.numero_selo_normalizado === rSeal &&
            (!rPoly || !s.poligonal_normalizada || matchPolyOffline(s.poligonal, row.poligonalTratada || rPoly)) &&
            (s.localizacao_normalizada.includes(rLoc) ||
              (s.localizacao_normalizada.length >= 4 && rLoc.includes(s.localizacao_normalizada))),
        ) || null;
    }
    const cruzadoComSelos = Boolean(matchedSelo);
    if (apenasCruzados && !cruzadoComSelos && !selectedById) continue;

    matchedItems.push({
      ...row,
      cruzadoComSelos,
      seloAbaSelos: matchedSelo,
    });
  }

  matchedItems.sort((a, b) => {
    const aHasRow = a.rowNumber > 0;
    const bHasRow = b.rowNumber > 0;
    if (aHasRow && bHasRow) return a.rowNumber - b.rowNumber;
    if (aHasRow !== bHasRow) return aHasRow ? -1 : 1;
    return String(b.updated_at || "").localeCompare(String(a.updated_at || ""));
  });

  return {
    ok: true,
    aba: "serviços selos",
    itens: matchedItems.slice(0, 150),
    totalEncontrados: matchedItems.length,
    selosEncontradosNaAbaSelos: matchedSelosAba,
    servicosSelosParserVersion: 4,
    versaoScript: "supabase-offline-v1",
    colunasDetectadas: {
      adicaoCol: "R",
      supressaoCol: "S",
      dataCol: "T",
      logCol: "U",
      proprietarioCol: matchedItems.find((i) => i.proprietarioColuna)?.proprietarioColuna || "H",
    },
  };
}

export async function queryOfflineServicosAlterados(
  targetDb: ChecklistDexieDB,
): Promise<ServicoSeloRecord[]> {
  return targetDb.servicos_selos
    .filter(
      (item) =>
        Math.abs(Number(item.adicao ?? 0)) > 0 || Math.abs(Number(item.supressao ?? 0)) > 0,
    )
    .toArray();
}

export async function migrateLegacyLocalStorageIfNeeded(
  targetDb: ChecklistDexieDB,
): Promise<boolean> {
  if (typeof window === "undefined" || typeof localStorage === "undefined") return false;
  const alreadyMigrated = await getMetaValue<boolean>(targetDb, "legacy_ls_migrated");
  if (alreadyMigrated) return false;

  const existingAreaCount = await targetDb.areas.count();
  if (existingAreaCount > 0) {
    await setMetaValue(targetDb, "legacy_ls_migrated", true);
    return false;
  }

  try {
    const rawCache = localStorage.getItem("checklist_obras_cache_v2");
    if (rawCache) {
      const parsed = JSON.parse(rawCache) as Partial<LocalCacheState>;
      const areas = Array.isArray(parsed.areas) ? parsed.areas : [];
      if (areas.length > 0) {
        await targetDb.areas.bulkPut(areas.map(toAreaRecord));
      }

      const selos = Array.isArray(parsed.selosTodos) && parsed.selosTodos.length > 0
        ? parsed.selosTodos
        : Array.isArray(parsed.selosEmAndamento)
          ? parsed.selosEmAndamento
          : [];
      if (selos.length > 0) {
        await targetDb.selos.bulkPut(selos.map(toSeloRecord));
      }

      if (parsed.poligonaisPorArea && typeof parsed.poligonaisPorArea === "object") {
        const areaByKey = new Map(areas.map((a) => [normalizeArea(a.nome), a]));
        const polyRows: PoligonalRecord[] = [];
        for (const [areaKey, list] of Object.entries(parsed.poligonaisPorArea)) {
          const matchedArea = areaByKey.get(areaKey);
          if (!matchedArea || !Array.isArray(list)) continue;
          for (const poly of list) {
            polyRows.push(
              toPoligonalRecord({
                id: generateUuid(),
                area_id: matchedArea.id,
                localizacao: matchedArea.nome,
                poligonal: String(poly),
              }),
            );
          }
        }
        if (polyRows.length > 0) {
          await targetDb.poligonais.bulkPut(polyRows);
        }
      }

      if (Array.isArray(parsed.pares)) {
        await setMetaValue(targetDb, "pares_recentes", parsed.pares);
      }
    }
    await setMetaValue(targetDb, "legacy_ls_migrated", true);
    return true;
  } catch {
    return false;
  }
}
