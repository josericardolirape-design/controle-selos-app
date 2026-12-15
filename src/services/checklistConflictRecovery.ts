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
  candidateSelos: SeloItem[];
  selected: boolean;
}

export interface AutoSeededConflictScanResult {
  source: "supabase" | "local";
  totalActiveSelos: number;
  totalFinalizados: number;
  totalEmAndamentoBefore: number;
  totalCandidates: number;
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

  // Structural candidates: never touch legacy_id, finalized, pendencia, laudo_pdf_url, or sync_operacoes_log seals
  const structuralCandidates: SeloItem[] = [];
  let protectedCountAll = 0;

  for (const s of activeSelos) {
    if (s.legacy_id) continue;
    if (s.status !== "em_andamento" || Boolean(s.data_fim)) continue;
    if (String(s.pendencia || "").trim()) continue;
    if (String(s.laudo_pdf_url || "").trim()) {
      protectedCountAll += 1;
      continue;
    }
    if (protectedSeloIds.has(s.id)) {
      protectedCountAll += 1;
      continue;
    }
    structuralCandidates.push(s);
  }

  const dateCounts = new Map<string, number>();
  for (const s of structuralCandidates) {
    const d = formatIsoDateOnly(s.data_inicio);
    if (!d) continue;
    dateCounts.set(d, (dateCounts.get(d) || 0) + 1);
  }

  const detectedBulkDateStats: DetectedBulkDateStat[] = Array.from(dateCounts.entries())
    .filter(([date, count]) => count >= 5 || date === todayIso)
    .map(([date, count]) => ({ date, count }))
    .sort((a, b) => b.date.localeCompare(a.date));

  let selectedTargetDates: string[];
  if (targetDates && targetDates.length > 0) {
    selectedTargetDates = Array.from(
      new Set(targetDates.map((d) => formatIsoDateOnly(d)).filter(Boolean)),
    );
  } else if ((dateCounts.get(todayIso) || 0) > 0) {
    selectedTargetDates = [todayIso];
  } else if (detectedBulkDateStats.length > 0) {
    // Pick date with largest spike (or most recent)
    const peak = [...detectedBulkDateStats].sort(
      (a, b) => b.count - a.count || b.date.localeCompare(a.date),
    )[0];
    selectedTargetDates = [peak.date];
  } else {
    selectedTargetDates = [];
  }

  const targetDateSet = new Set(selectedTargetDates);
  const candidateSelos = structuralCandidates.filter((s) =>
    targetDateSet.has(formatIsoDateOnly(s.data_inicio)),
  );
  const candidateIdSet = new Set(candidateSelos.map((s) => s.id));

  // Count protected non-legacy em_andamento seals on the target dates specifically (or overall)
  let protectedOnTargetDates = 0;
  for (const s of activeSelos) {
    if (s.legacy_id) continue;
    if (s.status !== "em_andamento" || Boolean(s.data_fim)) continue;
    if (!targetDateSet.has(formatIsoDateOnly(s.data_inicio))) continue;
    if (
      protectedSeloIds.has(s.id) ||
      Boolean(String(s.laudo_pdf_url || "").trim()) ||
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
        candidateSelos: [],
        selected: true,
      };
      groupMap.set(groupKey, g);
    }

    g.candidateSelos.push(s);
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
    totalActiveSelos: activeSelos.length,
    totalFinalizados,
    totalEmAndamentoBefore,
    totalCandidates: candidateSelos.length,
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

export async function scanAutoSeededChecklistConflict(params: {
  supabase: SupabaseClient | null;
  targetDates?: string[];
  todayIso?: string;
  targetDb?: ChecklistDexieDB;
}): Promise<AutoSeededConflictScanResult> {
  const { supabase, targetDates, todayIso } = params;
  const localDb = params.targetDb || db;

  if (!supabase) {
    const [areas, poligonais, selos, visitorias, moradores, servicos] = await Promise.all([
      localDb.areas.toArray(),
      localDb.poligonais.toArray(),
      localDb.selos.filter((s) => !s.deleted_at).toArray(),
      localDb.visitorias.filter((v) => !v.deleted_at).toArray(),
      localDb.moradores_cpf.toArray().catch(() => []),
      localDb.servicos_selos.toArray().catch(() => []),
    ]);

    return buildAutoSeededConflictScan({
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
      protectedSeloIds: new Set<string>(),
      moradoresRefs: moradores
        .filter((m) => Boolean(m.selo_id))
        .map((m) => ({
          id: m.id,
          selo_id: m.selo_id ?? null,
          localizacao: m.localizacao,
          poligonal: m.poligonal,
          numero_selo: m.numero_selo,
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
      targetDates,
      todayIso,
    });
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

  const fetchProtectedLogs = async (): Promise<Set<string>> => {
    try {
      const logs: Array<{
        op_type?: string;
        entity_id?: string | null;
        request_payload?: Record<string, unknown> | null;
        response_payload?: Record<string, unknown> | null;
      }> = [];
      const pageSize = 1000;
      for (let offset = 0; offset < 5000; offset += pageSize) {
        const { data, error } = await supabase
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
      return extractProtectedSeloIdsFromLogs(logs);
    } catch {
      return new Set<string>();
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
      fetchProtectedLogs(),
      fetchAll("moradores_cpf", "id, selo_id, localizacao, poligonal, numero_selo", {
        onlyWithSeloId: true,
      }).catch(() => []),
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
  }));

  const servicosRefs: ConflictLinkRef[] = servicosRaw.map((r) => ({
    id: String(r.id),
    selo_id: r.selo_id ? String(r.selo_id) : null,
    localizacao: String(r.localizacao_tratada || ""),
    poligonal: String(r.poligonal_tratada || ""),
    numero_selo: String(r.selo_concatenado || ""),
  }));

  return buildAutoSeededConflictScan({
    source: "supabase",
    areas,
    poligonais,
    selos,
    visitorias,
    protectedSeloIds,
    moradoresRefs,
    servicosRefs,
    targetDates,
    todayIso,
  });
}

export async function cleanupAutoSeededChecklistConflict(params: {
  supabase: SupabaseClient | null;
  scan: AutoSeededConflictScanResult;
  selectedGroupKeys?: Set<string>;
  onProgress?: (detail: string) => void;
  targetDb?: ChecklistDexieDB;
}): Promise<ConflictCleanupSummary> {
  const { supabase, scan, selectedGroupKeys, onProgress } = params;
  const localDb = params.targetDb || db;
  const summary: ConflictCleanupSummary = {
    softDeletedSelosCount: 0,
    relinkedMoradoresCount: 0,
    unlinkedMoradoresCount: 0,
    relinkedServicosCount: 0,
    unlinkedServicosCount: 0,
    deletedPoligonaisCount: 0,
    deletedAreasCount: 0,
    errors: [],
  };

  const chosenGroups = scan.groups.filter((g) =>
    selectedGroupKeys ? selectedGroupKeys.has(g.key) : g.selected,
  );
  const seloIdsToDelete = Array.from(
    new Set(chosenGroups.flatMap((g) => g.candidateSelos.map((s) => s.id))),
  );
  if (seloIdsToDelete.length === 0) {
    return summary;
  }

  const seloIdsToDeleteSet = new Set(seloIdsToDelete);
  const survivingSelos = scan._context.selos.filter(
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

  // 1. Preserve & relink/unlink moradores_cpf
  onProgress?.("Preservando CPFs de moradores vinculados aos selos...");
  const affectedMoradores = scan._context.moradoresRefs.filter(
    (m) => m.selo_id && seloIdsToDeleteSet.has(m.selo_id),
  );
  if (affectedMoradores.length > 0) {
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

    if (supabase) {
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
      .filter((m) => nextById.has(m.id) || (m.selo_id && seloIdsToDeleteSet.has(m.selo_id)))
      .map((m) => ({
        ...m,
        selo_id: nextById.has(m.id)
          ? (nextById.get(m.id) ?? null)
          : findSurvivingReplacementId(m.localizacao, m.poligonal, m.numero_selo),
      }));
    if (updatedLocalMoradores.length > 0) {
      await localDb.moradores_cpf.bulkPut(updatedLocalMoradores).catch(() => {});
    }
  }

  // 2. Preserve & relink/unlink servicos_selos
  onProgress?.("Preservando serviços lançados (servicos_selos)...");
  const affectedServicos = scan._context.servicosRefs.filter(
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
    return scan._context.visitorias.some((v) => {
      const sameArea =
        v.area_id && p.area_id
          ? v.area_id === p.area_id
          : locationsAliasMatch(v.localizacao, p.localizacao);
      return sameArea && samePoligonal(v.poligonal, p.poligonal);
    });
  };

  const orphanPolyIds = scan._context.poligonais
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
  const survivingPolys = scan._context.poligonais.filter((p) => !deletedPolyIdSet.has(p.id));

  const orphanAreaIds = scan._context.areas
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
        scan._context.visitorias.some(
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
