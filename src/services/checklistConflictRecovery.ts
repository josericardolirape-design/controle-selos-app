import type { SupabaseClient } from "@supabase/supabase-js";
import { type ChecklistDexieDB, db } from "../db/dexieDb";
import type { AreaItem, PoligonalItem, SeloItem } from "../types/checklist";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import {
  locationsAliasMatch,
  resolveCanonicalAreaName,
} from "../utils/excelServicosBatch";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";

export interface ConflictLinkRef {
  id: string;
  selo_id: string | null;
  localizacao: string;
  poligonal: string;
  numero_selo: string;
  pdf_url?: string | null;
  chave_unica?: string | null;
}

export interface ConflictVistoriaRef {
  id: string;
  area_id: string | null;
  localizacao: string;
  poligonal: string;
}

export interface DetectedBulkDateStat {
  date: string;
  count: number;
  withoutPdfCount: number;
  withPdfCount: number;
}

export interface AutoSeededConflictGroup {
  key: string;
  localizacao: string;
  construtora: string;
  areaIds: string[];
  poligonais: string[];
  dataInicioDates: string[];
  isSemConstrutora: boolean;
  canonicalAreaMatch: string | null;
  hasPoligonalOverlapWithOfficial: boolean;
  existingOfficialCount: number;
  pdfLinkedCount: number;
  candidateSelos: SeloItem[];
  selected: boolean;
}

export interface AutoSeededConflictScanResult {
  source: "supabase" | "local";
  includePdfLinked: boolean;
  totalActiveSelos: number;
  totalFinalizados: number;
  totalEmAndamentoBefore: number;
  totalCandidates: number;
  hiddenPdfLinkedCountOnSelectedDates: number;
  estimatedEmAndamentoAfter: number;
  protectedByFieldLogCount: number;
  semConstrutoraAreasCount: number;
  detectedBulkDateStats: DetectedBulkDateStat[];
  selectedTargetDates: string[];
  groups: AutoSeededConflictGroup[];
  _context: {
    areas: AreaItem[];
    poligonais: PoligonalItem[];
    selos: SeloItem[];
    visitorias: ConflictVistoriaRef[];
    moradoresRefs: ConflictLinkRef[];
    servicosRefs: ConflictLinkRef[];
  };
}

export interface ConflictCleanupSummary {
  softDeletedSelosCount: number;
  preservedPdfUrlsCount: number;
  relinkedMoradoresCount: number;
  unlinkedMoradoresCount: number;
  relinkedServicosCount: number;
  unlinkedServicosCount: number;
  deletedPoligonaisCount: number;
  deletedAreasCount: number;
  errors: string[];
}

function formatIsoDateOnly(raw: string | null | undefined): string {
  return String(raw || "").trim().slice(0, 10);
}

function asRecord(value: unknown): Record<string, unknown> | null {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  return value as Record<string, unknown>;
}

function samePoligonal(polyA: string, polyB: string): boolean {
  const nA = normalizeText(polyA || "");
  const nB = normalizeText(polyB || "");
  if (nA === nB) return true;
  const cA = extractPolyCore(polyA || "");
  const cB = extractPolyCore(polyB || "");
  return Boolean(cA && cB && cA === cB);
}

export function extractProtectedSeloIdsFromLogs(
  logs: Array<{
    op_type?: string;
    entity_id?: string | null;
    request_payload?: Record<string, unknown> | null;
    response_payload?: Record<string, unknown> | null;
  }>,
): Set<string> {
  const ids = new Set<string>();
  for (const log of logs) {
    if (log.op_type !== "criar_selo" && log.op_type !== "atualizar_selo") continue;
    const res = asRecord(log.response_payload);
    if (res && res.ok === false) continue;
    const req = asRecord(log.request_payload);
    const resSelo = asRecord(res?.selo);
    const candidates = [log.entity_id, res?.entity_id, resSelo?.id, req?.id];
    for (const c of candidates) {
      const id = String(c || "").trim();
      if (id) ids.add(id);
    }
  }
  return ids;
}

export function buildAutoSeededConflictScan(params: {
  source: "supabase" | "local";
  areas: AreaItem[];
  poligonais: PoligonalItem[];
  selos: SeloItem[];
  visitorias: ConflictVistoriaRef[];
  protectedSeloIds: Set<string>;
  moradoresRefs: ConflictLinkRef[];
  servicosRefs: ConflictLinkRef[];
  targetDates?: string[];
  todayIso?: string;
  includePdfLinked?: boolean;
}): AutoSeededConflictScanResult {
  const {
    source,
    areas,
    poligonais,
    selos,
    visitorias,
    protectedSeloIds,
    moradoresRefs,
    servicosRefs,
    targetDates,
    includePdfLinked = false,
  } = params;
  const todayIso = params.todayIso || new Date().toISOString().slice(0, 10);
  const activeSelos = selos.filter((s) => !s.deleted_at);

  const areaById = new Map<string, AreaItem>();
  for (const a of areas) {
    areaById.set(a.id, a);
  }

  const resolveConstrutoraForSelo = (s: SeloItem): string => {
    if (s.area_id && areaById.has(s.area_id)) {
      return areaById.get(s.area_id)!.construtora || "Sem construtora";
    }
    const matched = areas.find((a) => locationsAliasMatch(a.nome, s.localizacao));
    return matched?.construtora || "Sem construtora";
  };

  // Structural candidates: never touch legacy_id, finalized, pendencia, or sync_operacoes_log seals.
  // Seals with laudo_pdf_url are tracked separately and included only when includePdfLinked is enabled.
  const nonPdfCandidates: SeloItem[] = [];
  const pdfLinkedCandidates: SeloItem[] = [];
  let protectedCountAll = 0;

  for (const s of activeSelos) {
    if (s.legacy_id) continue;
    if (s.status !== "em_andamento" || Boolean(s.data_fim)) continue;
    if (String(s.pendencia || "").trim()) continue;
    if (protectedSeloIds.has(s.id)) {
      protectedCountAll += 1;
      continue;
    }
    if (String(s.laudo_pdf_url || "").trim()) {
      pdfLinkedCandidates.push(s);
      if (!includePdfLinked) {
        protectedCountAll += 1;
      }
      continue;
    }
    nonPdfCandidates.push(s);
  }

  const structuralCandidates: SeloItem[] = includePdfLinked
    ? [...nonPdfCandidates, ...pdfLinkedCandidates]
    : nonPdfCandidates;

  const dateBuckets = new Map<string, { withoutPdfCount: number; withPdfCount: number }>();
  for (const s of nonPdfCandidates) {
    const d = formatIsoDateOnly(s.data_inicio);
    if (!d) continue;
    const prev = dateBuckets.get(d) || { withoutPdfCount: 0, withPdfCount: 0 };
    prev.withoutPdfCount += 1;
    dateBuckets.set(d, prev);
  }
  for (const s of pdfLinkedCandidates) {
    const d = formatIsoDateOnly(s.data_inicio);
    if (!d) continue;
    const prev = dateBuckets.get(d) || { withoutPdfCount: 0, withPdfCount: 0 };
    prev.withPdfCount += 1;
    dateBuckets.set(d, prev);
  }

  const detectedBulkDateStats: DetectedBulkDateStat[] = Array.from(dateBuckets.entries())
    .map(([date, b]) => ({
      date,
      count: b.withoutPdfCount + b.withPdfCount,
      withoutPdfCount: b.withoutPdfCount,
      withPdfCount: b.withPdfCount,
    }))
    .filter((stat) => stat.count >= 5 || stat.date === todayIso)
    .sort((a, b) => b.date.localeCompare(a.date));

  const selectableCountForDate = (date: string): number => {
    const b = dateBuckets.get(date);
    if (!b) return 0;
    return includePdfLinked ? b.withoutPdfCount + b.withPdfCount : b.withoutPdfCount;
  };

  let selectedTargetDates: string[];
  if (targetDates && targetDates.length > 0) {
    selectedTargetDates = Array.from(
      new Set(targetDates.map((d) => formatIsoDateOnly(d)).filter(Boolean)),
    );
  } else if (selectableCountForDate(todayIso) > 0) {
    selectedTargetDates = [todayIso];
  } else {
    const statsWithCandidates = detectedBulkDateStats.filter(
      (st) => (includePdfLinked ? st.count : st.withoutPdfCount) > 0,
    );
    const pool = statsWithCandidates.length > 0 ? statsWithCandidates : detectedBulkDateStats;
    if (pool.length > 0) {
      const peak = [...pool].sort((a, b) => {
        const ca = includePdfLinked ? a.count : a.withoutPdfCount;
        const cb = includePdfLinked ? b.count : b.withoutPdfCount;
        return cb - ca || b.date.localeCompare(a.date);
      })[0];
      selectedTargetDates = [peak.date];
    } else {
      selectedTargetDates = [];
    }
  }

  const targetDateSet = new Set(selectedTargetDates);
  const candidateSelos = structuralCandidates.filter((s) =>
    targetDateSet.has(formatIsoDateOnly(s.data_inicio)),
  );
  const candidateIdSet = new Set(candidateSelos.map((s) => s.id));
  const hiddenPdfLinkedCountOnSelectedDates = includePdfLinked
    ? 0
    : pdfLinkedCandidates.filter((s) => targetDateSet.has(formatIsoDateOnly(s.data_inicio))).length;

  // Count protected non-legacy em_andamento seals on the target dates specifically (or overall)
  let protectedOnTargetDates = 0;
  for (const s of activeSelos) {
    if (s.legacy_id) continue;
    if (s.status !== "em_andamento" || Boolean(s.data_fim)) continue;
    if (!targetDateSet.has(formatIsoDateOnly(s.data_inicio))) continue;
    if (
      protectedSeloIds.has(s.id) ||
      (!includePdfLinked && Boolean(String(s.laudo_pdf_url || "").trim())) ||
      Boolean(String(s.pendencia || "").trim())
    ) {
      protectedOnTargetDates += 1;
    }
  }

  const survivingSelos = activeSelos.filter((s) => !candidateIdSet.has(s.id));
  const officialAreaNames = areas
    .filter(
      (a) =>
        Boolean(a.legacy_id) ||
        String(a.construtora || "Sem construtora").trim() !== "Sem construtora",
    )
    .map((a) => a.nome);

  // Track official poligonais & surviving seals per area
  const officialPolysByAreaNorm = new Map<string, Set<string>>();
  for (const p of poligonais) {
    if (!p.legacy_id && p.qtd_selos_previstos == null) continue;
    const areaKey = normalizeArea(p.localizacao);
    const set = officialPolysByAreaNorm.get(areaKey) || new Set<string>();
    set.add(extractPolyCore(p.poligonal) || normalizeText(p.poligonal));
    officialPolysByAreaNorm.set(areaKey, set);
  }

  const survivingByAreaNorm = new Map<string, SeloItem[]>();
  for (const s of survivingSelos) {
    const areaKey = normalizeArea(s.localizacao);
    const list = survivingByAreaNorm.get(areaKey) || [];
    list.push(s);
    survivingByAreaNorm.set(areaKey, list);
  }

  const groupMap = new Map<string, AutoSeededConflictGroup>();
  for (const s of candidateSelos) {
    const construtora = resolveConstrutoraForSelo(s);
    const locDisplay = s.localizacao || "(Sem localização)";
    const groupKey = `${normalizeArea(locDisplay)}::${normalizeText(construtora)}`;
    let g = groupMap.get(groupKey);
    if (!g) {
      const isSemConstrutora =
        String(construtora || "Sem construtora").trim() === "Sem construtora";
      let canonicalAreaMatch: string | null = null;
      if (officialAreaNames.length > 0) {
        const resolved = resolveCanonicalAreaName(locDisplay, officialAreaNames);
        if (resolved && normalizeArea(resolved) !== normalizeArea(locDisplay)) {
          canonicalAreaMatch = resolved;
        } else if (
          isSemConstrutora &&
          resolved &&
          officialAreaNames.some((n) => normalizeArea(n) === normalizeArea(resolved))
        ) {
          canonicalAreaMatch = resolved;
        }
      }

      const locNorm = normalizeArea(canonicalAreaMatch || locDisplay);
      const survivingInArea = survivingByAreaNorm.get(locNorm) || [];

      g = {
        key: groupKey,
        localizacao: locDisplay,
        construtora,
        areaIds: [],
        poligonais: [],
        dataInicioDates: [],
        isSemConstrutora,
        canonicalAreaMatch,
        hasPoligonalOverlapWithOfficial: false,
        existingOfficialCount: survivingInArea.length,
        pdfLinkedCount: 0,
        candidateSelos: [],
        selected: true,
      };
      groupMap.set(groupKey, g);
    }

    g.candidateSelos.push(s);
    if (String(s.laudo_pdf_url || "").trim()) {
      g.pdfLinkedCount += 1;
    }
    if (s.area_id && !g.areaIds.includes(s.area_id)) {
      g.areaIds.push(s.area_id);
    }
    const poly = String(s.poligonal || "").trim();
    if (poly && !g.poligonais.includes(poly)) {
      g.poligonais.push(poly);
    }
    const dIni = formatIsoDateOnly(s.data_inicio);
    if (dIni && !g.dataInicioDates.includes(dIni)) {
      g.dataInicioDates.push(dIni);
    }

    // Check if candidate poligonal diverges from official poligonais or shares seal numbers across poligonais
    const areaKey = normalizeArea(g.canonicalAreaMatch || g.localizacao);
    const officialPolys = officialPolysByAreaNorm.get(areaKey);
    const candPolyCore = extractPolyCore(poly) || normalizeText(poly);
    if (officialPolys && officialPolys.size > 0 && candPolyCore && !officialPolys.has(candPolyCore)) {
      g.hasPoligonalOverlapWithOfficial = true;
    } else {
      const survivingInArea = survivingByAreaNorm.get(areaKey) || [];
      const sealNorm = normalizeSeal(s.numero_selo);
      if (
        sealNorm &&
        survivingInArea.some(
          (sv) =>
            normalizeSeal(sv.numero_selo) === sealNorm &&
            !samePoligonal(sv.poligonal, poly),
        )
      ) {
        g.hasPoligonalOverlapWithOfficial = true;
      }
    }
  }

  const groups = Array.from(groupMap.values())
    .map((g) => ({
      ...g,
      poligonais: [...g.poligonais].sort((a, b) =>
        a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
      ),
      dataInicioDates: [...g.dataInicioDates].sort(),
    }))
    .sort((a, b) => {
      if (a.isSemConstrutora !== b.isSemConstrutora) {
        return a.isSemConstrutora ? -1 : 1;
      }
      return b.candidateSelos.length - a.candidateSelos.length;
    });

  const totalFinalizados = activeSelos.filter((s) => s.status === "finalizado").length;
  const totalEmAndamentoBefore = activeSelos.filter((s) => s.status === "em_andamento").length;
  const semConstrutoraAreasCount = groups.filter((g) => g.isSemConstrutora).length;

  return {
    source,
    includePdfLinked,
    totalActiveSelos: activeSelos.length,
    totalFinalizados,
    totalEmAndamentoBefore,
    totalCandidates: candidateSelos.length,
    hiddenPdfLinkedCountOnSelectedDates,
    estimatedEmAndamentoAfter: Math.max(0, totalEmAndamentoBefore - candidateSelos.length),
    protectedByFieldLogCount: protectedOnTargetDates || protectedCountAll,
    semConstrutoraAreasCount,
    detectedBulkDateStats,
    selectedTargetDates,
    groups,
    _context: {
      areas,
      poligonais,
      selos: activeSelos,
      visitorias,
      moradoresRefs,
      servicosRefs,
    },
  };
}

export interface CleanupContextData {
  source: "supabase" | "local";
  areas: AreaItem[];
  poligonais: PoligonalItem[];
  selos: SeloItem[];
  visitorias: ConflictVistoriaRef[];
  moradoresRefs: ConflictLinkRef[];
  servicosRefs: ConflictLinkRef[];
  protectedSeloIds: Set<string>;
}

async function collectLocalOutboxProtected(localDb: ChecklistDexieDB): Promise<Set<string>> {
  const ids = new Set<string>();
  try {
    const outbox = await localDb.fila_operacoes.toArray();
    for (const op of outbox) {
      if (op.op_type === "criar_selo" || op.op_type === "atualizar_selo") {
        const id = String(op.entity_id || "").trim();
        if (id) ids.add(id);
      }
    }
  } catch {
    // ignore
  }
  return ids;
}

export async function fetchProtectedSeloIds(params: {
  supabase: SupabaseClient | null;
  targetDb?: ChecklistDexieDB;
}): Promise<Set<string>> {
  const localDb = params.targetDb || db;
  const outboxIds = await collectLocalOutboxProtected(localDb);
  if (!params.supabase) return outboxIds;

  try {
    const logs: Array<{
      op_type?: string;
      entity_id?: string | null;
      request_payload?: Record<string, unknown> | null;
      response_payload?: Record<string, unknown> | null;
    }> = [];
    const pageSize = 1000;
    for (let offset = 0; offset < 50000; offset += pageSize) {
      const { data, error } = await params.supabase
        .from("sync_operacoes_log")
        .select("op_type, entity_id, request_payload, response_payload")
        .in("op_type", ["criar_selo", "atualizar_selo"])
        .order("created_at", { ascending: false })
        .range(offset, offset + pageSize - 1);
      if (error) break;
      if (!data || data.length === 0) break;
      logs.push(...(data as typeof logs));
      if (data.length < pageSize) break;
    }
    const fromRemote = extractProtectedSeloIdsFromLogs(logs);
    for (const id of outboxIds) fromRemote.add(id);
    return fromRemote;
  } catch {
    return outboxIds;
  }
}

export async function fetchCleanupContext(params: {
  supabase: SupabaseClient | null;
  targetDb?: ChecklistDexieDB;
}): Promise<CleanupContextData> {
  const { supabase } = params;
  const localDb = params.targetDb || db;

  if (!supabase) {
    const [areas, poligonais, selos, visitorias, moradores, servicos, outboxIds] = await Promise.all([
      localDb.areas.toArray(),
      localDb.poligonais.toArray(),
      localDb.selos.filter((s) => !s.deleted_at).toArray(),
      localDb.visitorias.filter((v) => !v.deleted_at).toArray(),
      localDb.moradores_cpf.toArray().catch(() => []),
      localDb.servicos_selos.toArray().catch(() => []),
      collectLocalOutboxProtected(localDb),
    ]);

    return {
      source: "local",
      areas,
      poligonais,
      selos,
      visitorias: visitorias.map((v) => ({
        id: v.id,
        area_id: v.area_id ?? null,
        localizacao: v.localizacao,
        poligonal: v.poligonal,
      })),
      protectedSeloIds: outboxIds,
      moradoresRefs: moradores.map((m) => ({
        id: m.id,
        selo_id: m.selo_id ?? null,
        localizacao: m.localizacao,
        poligonal: m.poligonal,
        numero_selo: m.numero_selo,
        pdf_url: m.pdf_url ?? null,
        chave_unica: m.chave_unica ?? null,
      })),
      servicosRefs: servicos
        .filter((sv) => Boolean(sv.selo_id))
        .map((sv) => ({
          id: sv.id,
          selo_id: sv.selo_id ?? null,
          localizacao: String(sv.localizacaoTratada || ""),
          poligonal: String(sv.poligonalTratada || ""),
          numero_selo: String(
            sv.seloConcatenado || `${sv.colunaI || ""}${sv.colunaJ || ""}`,
          ),
        })),
    };
  }

  const fetchAll = async (
    table: string,
    selectCols: string,
    options?: { filterDeleted?: boolean; onlyWithSeloId?: boolean; maxRows?: number },
  ): Promise<Record<string, unknown>[]> => {
    const collected: Record<string, unknown>[] = [];
    const pageSize = 1000;
    const maxRows = options?.maxRows ?? 50000;
    let offset = 0;
    while (offset < maxRows) {
      let query = supabase
        .from(table)
        .select(selectCols)
        .range(offset, offset + pageSize - 1);
      if (options?.filterDeleted) {
        query = query.is("deleted_at", null);
      }
      if (options?.onlyWithSeloId) {
        query = query.not("selo_id", "is", null);
      }
      const { data, error } = await query;
      if (error) {
        throw new Error(`Erro ao consultar ${table}: ${error.message}`);
      }
      if (!data || data.length === 0) break;
      collected.push(...(data as unknown as Record<string, unknown>[]));
      if (data.length < pageSize) break;
      offset += pageSize;
    }
    return collected;
  };

  const fetchSelosSafe = async (): Promise<SeloItem[]> => {
    const collected: Record<string, unknown>[] = [];
    const pageSize = 1000;
    let offset = 0;
    let hasLaudoPdfCol = true;
    while (true) {
      const cols = hasLaudoPdfCol
        ? "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at"
        : "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, deleted_at, version, updated_at";
      const { data, error } = await supabase
        .from("selos")
        .select(cols)
        .is("deleted_at", null)
        .range(offset, offset + pageSize - 1);
      if (error && hasLaudoPdfCol && /laudo_pdf_url/i.test(error.message)) {
        hasLaudoPdfCol = false;
        continue;
      }
      if (error) throw new Error(`Erro ao consultar selos: ${error.message}`);
      if (!data || data.length === 0) break;
      collected.push(...(data as unknown as Record<string, unknown>[]));
      if (data.length < pageSize) break;
      offset += pageSize;
    }
    return collected.map((r) => ({
      id: String(r.id),
      legacy_id: r.legacy_id ? String(r.legacy_id) : null,
      area_id: r.area_id ? String(r.area_id) : null,
      numero_selo: String(r.numero_selo || ""),
      localizacao: String(r.localizacao || ""),
      poligonal: String(r.poligonal || ""),
      data_inicio: String(r.data_inicio || ""),
      data_fim: r.data_fim ? String(r.data_fim) : null,
      status: r.status === "finalizado" ? "finalizado" : "em_andamento",
      pendencia: String(r.pendencia || ""),
      laudo_pdf_url: r.laudo_pdf_url ? String(r.laudo_pdf_url) : null,
      deleted_at: null,
      version: typeof r.version === "number" ? r.version : 1,
      updated_at: r.updated_at ? String(r.updated_at) : undefined,
    }));
  };

  const fetchMoradoresRefsSafe = async (): Promise<Record<string, unknown>[]> => {
    try {
      return await fetchAll(
        "moradores_cpf",
        "id, selo_id, localizacao, poligonal, numero_selo, pdf_url, chave_unica",
      );
    } catch {
      try {
        return await fetchAll(
          "moradores_cpf",
          "id, selo_id, localizacao, poligonal, numero_selo, chave_unica",
          { onlyWithSeloId: true },
        );
      } catch {
        return [];
      }
    }
  };

  const [areasRaw, polysRaw, selos, visitoriasRaw, protectedSeloIds, moradoresRaw, servicosRaw] =
    await Promise.all([
      fetchAll(
        "areas",
        "id, legacy_id, nome, construtora, link_localizacao, rnl2_coluna_a, version, updated_at",
      ).catch(() =>
        fetchAll("areas", "id, legacy_id, nome, construtora, link_localizacao, version, updated_at"),
      ),
      fetchAll(
        "poligonais",
        "id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at",
      ),
      fetchSelosSafe(),
      fetchAll("visitorias", "id, area_id, localizacao, poligonal", { filterDeleted: true }),
      fetchProtectedSeloIds({ supabase, targetDb: localDb }),
      fetchMoradoresRefsSafe(),
      fetchAll(
        "servicos_selos",
        "id, selo_id, localizacao_tratada, poligonal_tratada, selo_concatenado",
        { onlyWithSeloId: true },
      ).catch(() => []),
    ]);

  const areas: AreaItem[] = areasRaw.map((r) => ({
    id: String(r.id),
    legacy_id: r.legacy_id ? String(r.legacy_id) : null,
    nome: String(r.nome || ""),
    construtora: String(r.construtora || "Sem construtora"),
    link_localizacao: r.link_localizacao ? String(r.link_localizacao) : "",
    ...(typeof r.rnl2_coluna_a === "string"
      ? { rnl2_coluna_a: r.rnl2_coluna_a }
      : {}),
    version: typeof r.version === "number" ? r.version : 1,
    updated_at: r.updated_at ? String(r.updated_at) : undefined,
  }));

  const poligonais: PoligonalItem[] = polysRaw.map((r) => ({
    id: String(r.id),
    legacy_id: r.legacy_id ? String(r.legacy_id) : null,
    area_id: String(r.area_id || ""),
    localizacao: String(r.localizacao || ""),
    poligonal: String(r.poligonal || ""),
    qtd_selos_previstos: r.qtd_selos_previstos != null ? Number(r.qtd_selos_previstos) : null,
    version: typeof r.version === "number" ? r.version : 1,
    updated_at: r.updated_at ? String(r.updated_at) : undefined,
  }));

  const visitorias: ConflictVistoriaRef[] = visitoriasRaw.map((r) => ({
    id: String(r.id),
    area_id: r.area_id ? String(r.area_id) : null,
    localizacao: String(r.localizacao || ""),
    poligonal: String(r.poligonal || ""),
  }));

  const moradoresRefs: ConflictLinkRef[] = moradoresRaw.map((r) => ({
    id: String(r.id),
    selo_id: r.selo_id ? String(r.selo_id) : null,
    localizacao: String(r.localizacao || ""),
    poligonal: String(r.poligonal || ""),
    numero_selo: String(r.numero_selo || ""),
    pdf_url: typeof r.pdf_url === "string" ? r.pdf_url : null,
    chave_unica: typeof r.chave_unica === "string" ? r.chave_unica : null,
  }));

  const servicosRefs: ConflictLinkRef[] = servicosRaw.map((r) => ({
    id: String(r.id),
    selo_id: r.selo_id ? String(r.selo_id) : null,
    localizacao: String(r.localizacao_tratada || ""),
    poligonal: String(r.poligonal_tratada || ""),
    numero_selo: String(r.selo_concatenado || ""),
  }));

  return {
    source: "supabase",
    areas,
    poligonais,
    selos,
    visitorias,
    moradoresRefs,
    servicosRefs,
    protectedSeloIds,
  };
}

export async function scanAutoSeededChecklistConflict(params: {
  supabase: SupabaseClient | null;
  targetDates?: string[];
  todayIso?: string;
  includePdfLinked?: boolean;
  targetDb?: ChecklistDexieDB;
}): Promise<AutoSeededConflictScanResult> {
  const { supabase, targetDates, todayIso, includePdfLinked = false, targetDb } = params;
  const ctx = await fetchCleanupContext({ supabase, targetDb });

  return buildAutoSeededConflictScan({
    source: ctx.source,
    areas: ctx.areas,
    poligonais: ctx.poligonais,
    selos: ctx.selos,
    visitorias: ctx.visitorias,
    protectedSeloIds: ctx.protectedSeloIds,
    moradoresRefs: ctx.moradoresRefs,
    servicosRefs: ctx.servicosRefs,
    targetDates,
    todayIso,
    includePdfLinked,
  });
}

export async function cleanupAutoSeededChecklistConflict(params: {
  supabase: SupabaseClient | null;
  scan: AutoSeededConflictScanResult;
  selectedGroupKeys?: Set<string>;
  onProgress?: (detail: string) => void;
  targetDb?: ChecklistDexieDB;
}): Promise<ConflictCleanupSummary> {
  const { supabase, scan, selectedGroupKeys, onProgress, targetDb } = params;
  const chosenGroups = scan.groups.filter((g) =>
    selectedGroupKeys ? selectedGroupKeys.has(g.key) : g.selected,
  );
  const selosToDelete = chosenGroups.flatMap((g) => g.candidateSelos);
  return executeSafeSelosCleanup({
    supabase,
    selosToDelete,
    context: scan._context,
    onProgress,
    targetDb,
  });
}

export async function executeSafeSelosCleanup(params: {
  supabase: SupabaseClient | null;
  selosToDelete: SeloItem[];
  context: {
    areas: AreaItem[];
    poligonais: PoligonalItem[];
    selos: SeloItem[];
    visitorias: ConflictVistoriaRef[];
    moradoresRefs: ConflictLinkRef[];
    servicosRefs: ConflictLinkRef[];
  };
  onProgress?: (detail: string) => void;
  targetDb?: ChecklistDexieDB;
}): Promise<ConflictCleanupSummary> {
  const { supabase, selosToDelete, context, onProgress } = params;
  const localDb = params.targetDb || db;
  const summary: ConflictCleanupSummary = {
    softDeletedSelosCount: 0,
    preservedPdfUrlsCount: 0,
    relinkedMoradoresCount: 0,
    unlinkedMoradoresCount: 0,
    relinkedServicosCount: 0,
    unlinkedServicosCount: 0,
    deletedPoligonaisCount: 0,
    deletedAreasCount: 0,
    errors: [],
  };

  const deletedSeloById = new Map<string, SeloItem>();
  for (const s of selosToDelete) {
    if (s && s.id) {
      deletedSeloById.set(s.id, s);
    }
  }
  const deletedSelos = Array.from(deletedSeloById.values());
  const seloIdsToDelete = Array.from(deletedSeloById.keys());
  if (seloIdsToDelete.length === 0) {
    return summary;
  }

  const seloIdsToDeleteSet = new Set(seloIdsToDelete);
  const survivingSelos = context.selos.filter(
    (s) => !s.deleted_at && !seloIdsToDeleteSet.has(s.id),
  );

  // Build quick index of surviving seals by normalized seal number
  const survivingBySealNorm = new Map<string, SeloItem[]>();
  for (const s of survivingSelos) {
    const sNorm = normalizeSeal(s.numero_selo);
    if (!sNorm) continue;
    const list = survivingBySealNorm.get(sNorm) || [];
    list.push(s);
    survivingBySealNorm.set(sNorm, list);
  }

  const findSurvivingReplacementId = (
    localizacao: string,
    poligonal: string,
    numeroSelo: string,
  ): string | null => {
    const sNorm = normalizeSeal(numeroSelo);
    if (!sNorm) return null;
    const candidates = (survivingBySealNorm.get(sNorm) || []).filter((s) =>
      locationsAliasMatch(s.localizacao, localizacao),
    );
    if (candidates.length === 0) return null;
    const polyMatch = candidates.find((s) => samePoligonal(s.poligonal, poligonal));
    if (polyMatch) return polyMatch.id;
    return candidates.length === 1 ? candidates[0].id : null;
  };

  // 0. Preserve laudo_pdf_url onto moradores_cpf.pdf_url before unlinking or soft-deleting
  const deletedWithPdf = deletedSelos.filter((s) => Boolean(String(s.laudo_pdf_url || "").trim()));
  const preservedPdfByMoradorId = new Map<string, string>();
  if (deletedWithPdf.length > 0) {
    onProgress?.("Preservando links de PDF (OS) no catálogo de moradores...");
    const moradorRefsBySeloId = new Map<string, ConflictLinkRef[]>();
    const moradorRefsBySealNorm = new Map<string, ConflictLinkRef[]>();
    for (const m of context.moradoresRefs) {
      if (m.selo_id) {
        const list = moradorRefsBySeloId.get(m.selo_id) || [];
        list.push(m);
        moradorRefsBySeloId.set(m.selo_id, list);
      }
      const sNorm = normalizeSeal(m.numero_selo);
      if (sNorm) {
        const list = moradorRefsBySealNorm.get(sNorm) || [];
        list.push(m);
        moradorRefsBySealNorm.set(sNorm, list);
      }
    }

    for (const selo of deletedWithPdf) {
      const pdfUrl = String(selo.laudo_pdf_url || "").trim();
      if (!pdfUrl) continue;
      let targets = moradorRefsBySeloId.get(selo.id) || [];
      if (targets.length === 0) {
        const sNorm = normalizeSeal(selo.numero_selo);
        const candidates = (moradorRefsBySealNorm.get(sNorm) || []).filter((m) =>
          locationsAliasMatch(m.localizacao, selo.localizacao),
        );
        const polyExact = candidates.filter((m) => samePoligonal(m.poligonal, selo.poligonal));
        targets = polyExact.length > 0 ? polyExact : candidates.length === 1 ? candidates : [];
      }
      for (const m of targets) {
        if (!String(m.pdf_url || "").trim() && !preservedPdfByMoradorId.has(m.id)) {
          preservedPdfByMoradorId.set(m.id, pdfUrl);
        }
      }
    }

    if (preservedPdfByMoradorId.size > 0) {
      summary.preservedPdfUrlsCount = preservedPdfByMoradorId.size;
      if (supabase) {
        for (const [moradorId, pdfUrl] of preservedPdfByMoradorId.entries()) {
          const { error } = await supabase
            .from("moradores_cpf")
            .update({ pdf_url: pdfUrl })
            .eq("id", moradorId);
          if (error && /pdf_url/i.test(error.message)) {
            break;
          }
        }
      }
    }
  }

  // 1. Preserve & relink/unlink moradores_cpf
  onProgress?.("Preservando CPFs de moradores vinculados aos selos...");
  const affectedMoradores = context.moradoresRefs.filter(
    (m) => m.selo_id && seloIdsToDeleteSet.has(m.selo_id),
  );
  if (affectedMoradores.length > 0 || preservedPdfByMoradorId.size > 0) {
    const targetBuckets = new Map<string, string[]>();
    const nextById = new Map<string, string | null>();
    for (const m of affectedMoradores) {
      const nextId = findSurvivingReplacementId(m.localizacao, m.poligonal, m.numero_selo);
      nextById.set(m.id, nextId);
      const bucketKey = nextId ?? "__NULL__";
      const ids = targetBuckets.get(bucketKey) || [];
      ids.push(m.id);
      targetBuckets.set(bucketKey, ids);
      if (nextId) summary.relinkedMoradoresCount += 1;
      else summary.unlinkedMoradoresCount += 1;
    }

    if (supabase && affectedMoradores.length > 0) {
      for (const [bucketKey, ids] of targetBuckets.entries()) {
        const nextSeloId = bucketKey === "__NULL__" ? null : bucketKey;
        for (let i = 0; i < ids.length; i += 100) {
          const chunk = ids.slice(i, i + 100);
          const { error } = await supabase
            .from("moradores_cpf")
            .update({ selo_id: nextSeloId })
            .in("id", chunk);
          if (error) {
            summary.errors.push(`moradores_cpf: ${error.message}`);
          }
        }
      }
    }

    const localMoradores = await localDb.moradores_cpf.toArray().catch(() => []);
    const updatedLocalMoradores = localMoradores
      .filter(
        (m) =>
          nextById.has(m.id) ||
          preservedPdfByMoradorId.has(m.id) ||
          (m.selo_id && seloIdsToDeleteSet.has(m.selo_id)),
      )
      .map((m) => {
        const deletedOwner = m.selo_id ? deletedSeloById.get(m.selo_id) : undefined;
        const preservedPdf =
          preservedPdfByMoradorId.get(m.id) ||
          (!String(m.pdf_url || "").trim() ? deletedOwner?.laudo_pdf_url || "" : "");
        const shouldUpdateSeloId =
          nextById.has(m.id) || Boolean(m.selo_id && seloIdsToDeleteSet.has(m.selo_id));
        const nextSeloId = shouldUpdateSeloId
          ? nextById.has(m.id)
            ? (nextById.get(m.id) ?? null)
            : findSurvivingReplacementId(m.localizacao, m.poligonal, m.numero_selo)
          : m.selo_id ?? null;
        return {
          ...m,
          selo_id: nextSeloId,
          ...(preservedPdf && !String(m.pdf_url || "").trim()
            ? { pdf_url: preservedPdf }
            : {}),
        };
      });
    if (updatedLocalMoradores.length > 0) {
      await localDb.moradores_cpf.bulkPut(updatedLocalMoradores).catch(() => {});
    }
  }

  // 2. Preserve & relink/unlink servicos_selos
  onProgress?.("Preservando serviços lançados (servicos_selos)...");
  const affectedServicos = context.servicosRefs.filter(
    (sv) => sv.selo_id && seloIdsToDeleteSet.has(sv.selo_id),
  );
  if (affectedServicos.length > 0) {
    const targetBuckets = new Map<string, string[]>();
    const nextById = new Map<string, string | null>();
    for (const sv of affectedServicos) {
      const nextId = findSurvivingReplacementId(sv.localizacao, sv.poligonal, sv.numero_selo);
      nextById.set(sv.id, nextId);
      const bucketKey = nextId ?? "__NULL__";
      const ids = targetBuckets.get(bucketKey) || [];
      ids.push(sv.id);
      targetBuckets.set(bucketKey, ids);
      if (nextId) summary.relinkedServicosCount += 1;
      else summary.unlinkedServicosCount += 1;
    }

    if (supabase) {
      for (const [bucketKey, ids] of targetBuckets.entries()) {
        const nextSeloId = bucketKey === "__NULL__" ? null : bucketKey;
        for (let i = 0; i < ids.length; i += 100) {
          const chunk = ids.slice(i, i + 100);
          const { error } = await supabase
            .from("servicos_selos")
            .update({ selo_id: nextSeloId })
            .in("id", chunk);
          if (error) {
            summary.errors.push(`servicos_selos: ${error.message}`);
          }
        }
      }
    }

    const localServicos = await localDb.servicos_selos.toArray().catch(() => []);
    const updatedLocalServicos = localServicos
      .filter((sv) => nextById.has(sv.id) || (sv.selo_id && seloIdsToDeleteSet.has(sv.selo_id)))
      .map((sv) => ({
        ...sv,
        selo_id: nextById.has(sv.id)
          ? (nextById.get(sv.id) ?? null)
          : findSurvivingReplacementId(
              String(sv.localizacaoTratada || ""),
              String(sv.poligonalTratada || ""),
              String(sv.seloConcatenado || `${sv.colunaI || ""}${sv.colunaJ || ""}`),
            ),
      }));
    if (updatedLocalServicos.length > 0) {
      await localDb.servicos_selos.bulkPut(updatedLocalServicos).catch(() => {});
    }
  }

  // 3. Soft-delete selected auto-seeded selos
  onProgress?.(`Removendo ${seloIdsToDelete.length} selo(s) indevido(s) do Checklist...`);
  const nowIso = new Date().toISOString();
  if (supabase) {
    for (let i = 0; i < seloIdsToDelete.length; i += 100) {
      const chunk = seloIdsToDelete.slice(i, i + 100);
      const { error } = await supabase
        .from("selos")
        .update({ deleted_at: nowIso })
        .in("id", chunk)
        .is("deleted_at", null);
      if (error) {
        summary.errors.push(`selos: ${error.message}`);
      } else {
        summary.softDeletedSelosCount += chunk.length;
      }
    }
  } else {
    summary.softDeletedSelosCount = seloIdsToDelete.length;
  }

  for (let i = 0; i < seloIdsToDelete.length; i += 200) {
    await localDb.selos.bulkDelete(seloIdsToDelete.slice(i, i + 200)).catch(() => {});
  }

  // 4. Clean empty orphan poligonais created without legacy_id and without qtd_selos_previstos
  onProgress?.("Removendo poligonais e áreas vazias duplicadas...");
  const hasMatchingSeloOrVistoriaForPoly = (p: PoligonalItem): boolean => {
    const hasSelo = survivingSelos.some((s) => {
      const sameArea =
        s.area_id && p.area_id
          ? s.area_id === p.area_id
          : locationsAliasMatch(s.localizacao, p.localizacao);
      return sameArea && samePoligonal(s.poligonal, p.poligonal);
    });
    if (hasSelo) return true;
    return context.visitorias.some((v) => {
      const sameArea =
        v.area_id && p.area_id
          ? v.area_id === p.area_id
          : locationsAliasMatch(v.localizacao, p.localizacao);
      return sameArea && samePoligonal(v.poligonal, p.poligonal);
    });
  };

  const orphanPolyIds = context.poligonais
    .filter(
      (p) =>
        !p.legacy_id &&
        p.qtd_selos_previstos == null &&
        !hasMatchingSeloOrVistoriaForPoly(p),
    )
    .map((p) => p.id);

  if (orphanPolyIds.length > 0) {
    if (supabase) {
      for (let i = 0; i < orphanPolyIds.length; i += 100) {
        const chunk = orphanPolyIds.slice(i, i + 100);
        const { error } = await supabase.from("poligonais").delete().in("id", chunk);
        if (error) {
          summary.errors.push(`poligonais: ${error.message}`);
        } else {
          summary.deletedPoligonaisCount += chunk.length;
        }
      }
    } else {
      summary.deletedPoligonaisCount = orphanPolyIds.length;
    }
    await localDb.poligonais.bulkDelete(orphanPolyIds).catch(() => {});
  }

  // 5. Clean empty orphan "Sem construtora" areas
  const deletedPolyIdSet = new Set(orphanPolyIds);
  const survivingPolys = context.poligonais.filter((p) => !deletedPolyIdSet.has(p.id));

  const orphanAreaIds = context.areas
    .filter((a) => {
      if (a.legacy_id) return false;
      if (String(a.construtora || "Sem construtora").trim() !== "Sem construtora") return false;
      const areaNorm = normalizeArea(a.nome);
      if (survivingPolys.some((p) => p.area_id === a.id || normalizeArea(p.localizacao) === areaNorm)) {
        return false;
      }
      if (survivingSelos.some((s) => s.area_id === a.id || normalizeArea(s.localizacao) === areaNorm)) {
        return false;
      }
      if (
        context.visitorias.some(
          (v) => v.area_id === a.id || normalizeArea(v.localizacao) === areaNorm,
        )
      ) {
        return false;
      }
      return true;
    })
    .map((a) => a.id);

  if (orphanAreaIds.length > 0) {
    if (supabase) {
      for (let i = 0; i < orphanAreaIds.length; i += 100) {
        const chunk = orphanAreaIds.slice(i, i + 100);
        const { error } = await supabase.from("areas").delete().in("id", chunk);
        if (error) {
          summary.errors.push(`areas: ${error.message}`);
        } else {
          summary.deletedAreasCount += chunk.length;
        }
      }
    } else {
      summary.deletedAreasCount = orphanAreaIds.length;
    }
    await localDb.areas.bulkDelete(orphanAreaIds).catch(() => {});
  }

  return summary;
}
