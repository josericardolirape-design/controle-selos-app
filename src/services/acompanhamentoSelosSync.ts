import type { SupabaseClient } from "@supabase/supabase-js";
import {
  type ChecklistDexieDB,
  db,
  generateUuid,
  getMetaValue,
  setMetaValue,
  toAreaRecord,
  toPoligonalRecord,
  toSeloRecord,
} from "../db/dexieDb";
import type { AreaItem, PoligonalItem, SeloItem } from "../types/checklist";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";
import {
  type ConflictCleanupSummary,
  executeSafeSelosCleanup,
  fetchCleanupContext,
  fetchProtectedSeloIds,
} from "./checklistConflictRecovery";
import type {
  ReconciledAcompanhamentoRow,
  Rnl2AIniciarConflictItem,
} from "../utils/acompanhamentoSelosBatch";

const COMMUNITY_ALIAS_META_KEY = "acompanhamento_comunidade_aliases_v1";

export interface AcompanhamentoSyncSummary {
  createdCount: number;
  updatedCount: number;
  areasColunaAUpdatedCount: number;
  skippedDuplicateCount: number;
  failedCount: number;
  colunaAMissingColumn?: boolean;
  errorMessage?: string;
}

export interface Rnl2ColunaAAreaUpdate {
  areaId: string;
  areaName: string;
  colunaA: string;
}

export interface Rnl2ColunaASyncResult {
  updatedLocalCount: number;
  updatedRemoteCount: number;
  missingColumn: boolean;
  warning?: string;
}

export interface ApprovedRnl2DateUpdate {
  seloId: string;
  expectedVersion: number;
  data_inicio?: string;
  data_fim?: string;
}

export interface Rnl2DateUpdateResult {
  updatedCount: number;
  conflictCount: number;
  failedCount: number;
  errors: string[];
}

export async function applyApprovedRnl2DateUpdates(params: {
  supabase: SupabaseClient;
  updates: ApprovedRnl2DateUpdate[];
}): Promise<Rnl2DateUpdateResult> {
  const seenIds = new Set<string>();
  const errors: string[] = [];
  let updatedCount = 0;
  let conflictCount = 0;
  let failedCount = 0;

  for (const update of params.updates) {
    const seloId = String(update.seloId || "").trim();
    const dataInicio = update.data_inicio?.trim();
    const dataFim = update.data_fim?.trim();
    if (!seloId || seenIds.has(seloId)) {
      failedCount += 1;
      errors.push("Atualização inválida: selo ausente ou repetido na autorização.");
      continue;
    }
    seenIds.add(seloId);

    const validDate = (value: string | undefined) => {
      if (!value || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
      const date = new Date(`${value}T00:00:00.000Z`);
      return !Number.isNaN(date.getTime()) && date.toISOString().slice(0, 10) === value;
    };
    if (
      update.expectedVersion < 1 ||
      (!dataInicio && !dataFim) ||
      (dataInicio && !validDate(dataInicio)) ||
      (dataFim && !validDate(dataFim))
    ) {
      failedCount += 1;
      errors.push(`Selo ${seloId}: data aprovada inválida.`);
      continue;
    }

    const patch: Record<string, string> = {};
    if (dataInicio) patch.data_inicio = dataInicio;
    if (dataFim) {
      patch.data_fim = dataFim;
      patch.status = "finalizado";
    }

    try {
      const { data, error } = await params.supabase
        .from("selos")
        .update(patch)
        .eq("id", seloId)
        .eq("version", update.expectedVersion)
        .is("deleted_at", null)
        .select(
          "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at",
        )
        .maybeSingle();

      if (error) {
        failedCount += 1;
        errors.push(`Selo ${seloId}: ${error.message}`);
        continue;
      }
      if (!data) {
        conflictCount += 1;
        continue;
      }

      updatedCount += 1;
      try {
        await db.selos.put(
          toSeloRecord({
            id: String(data.id),
            legacy_id: data.legacy_id ? String(data.legacy_id) : null,
            area_id: data.area_id ? String(data.area_id) : null,
            numero_selo: String(data.numero_selo || ""),
            localizacao: String(data.localizacao || ""),
            poligonal: String(data.poligonal || ""),
            data_inicio: String(data.data_inicio || ""),
            data_fim: data.data_fim ? String(data.data_fim) : null,
            status: data.status === "finalizado" ? "finalizado" : "em_andamento",
            pendencia: String(data.pendencia || ""),
            laudo_pdf_url: data.laudo_pdf_url ? String(data.laudo_pdf_url) : null,
            deleted_at: null,
            version: typeof data.version === "number" ? data.version : update.expectedVersion + 1,
            updated_at: data.updated_at ? String(data.updated_at) : undefined,
          }),
        );
      } catch (err) {
        const detail = err instanceof Error ? err.message : String(err);
        errors.push(`Selo ${seloId} foi atualizado no Supabase, mas o cache local falhou: ${detail}`);
      }
    } catch (err) {
      failedCount += 1;
      errors.push(`Selo ${seloId}: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  return { updatedCount, conflictCount, failedCount, errors };
}

export async function loadCommunityAliases(): Promise<Record<string, string>> {
  try {
    const saved = await getMetaValue<Record<string, string>>(db, COMMUNITY_ALIAS_META_KEY);
    if (saved && typeof saved === "object") return saved;
  } catch {
    // fallback para localStorage
  }
  try {
    const raw = localStorage.getItem(COMMUNITY_ALIAS_META_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Record<string, string>;
      if (parsed && typeof parsed === "object") return parsed;
    }
  } catch {
    // ignore
  }
  return {};
}

export async function saveCommunityAliases(aliases: Record<string, string>): Promise<void> {
  try {
    await setMetaValue(db, COMMUNITY_ALIAS_META_KEY, aliases);
  } catch {
    // ignore
  }
  try {
    localStorage.setItem(COMMUNITY_ALIAS_META_KEY, JSON.stringify(aliases));
  } catch {
    // ignore
  }
}

export async function fetchLiveSelosAndAreasFromSupabase(
  supabase: SupabaseClient,
): Promise<{
  areas: AreaItem[];
  poligonais: PoligonalItem[];
  selos: SeloItem[];
}> {
  const fetchPaged = async (table: string, selectCols: string, filterDeleted = false) => {
    const rows: Record<string, unknown>[] = [];
    const pageSize = 1000;
    let from = 0;
    while (true) {
      let query = supabase.from(table).select(selectCols).range(from, from + pageSize - 1);
      if (filterDeleted) {
        query = query.is("deleted_at", null);
      }
      const { data, error } = await query;
      if (error) throw new Error(error.message);
      if (!data || data.length === 0) break;
      rows.push(...(data as unknown as Record<string, unknown>[]));
      if (data.length < pageSize) break;
      from += pageSize;
    }
    return rows;
  };

  const [areasRaw, polysRaw, selosRaw] = await Promise.all([
    (async () => {
      try {
        return await fetchPaged(
          "areas",
          "id, legacy_id, nome, construtora, link_localizacao, rnl2_coluna_a, version, updated_at",
        );
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        if (/rnl2_coluna_a|link_localizacao/i.test(msg)) {
          try {
            return await fetchPaged(
              "areas",
              "id, legacy_id, nome, construtora, link_localizacao, version, updated_at",
            );
          } catch {
            return fetchPaged("areas", "id, legacy_id, nome, construtora, version, updated_at");
          }
        }
        throw err;
      }
    })(),
    (async () => {
      try {
        return await fetchPaged(
          "poligonais",
          "id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at",
        );
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        if (/qtd_selos_previstos/i.test(msg)) {
          return fetchPaged(
            "poligonais",
            "id, legacy_id, area_id, localizacao, poligonal, version, updated_at",
          );
        }
        throw err;
      }
    })(),
    (async () => {
      try {
        return await fetchPaged(
          "selos",
          "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at",
          true,
        );
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        if (/laudo_pdf_url/i.test(msg)) {
          return fetchPaged(
            "selos",
            "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, deleted_at, version, updated_at",
            true,
          );
        }
        throw err;
      }
    })(),
  ]);

  const areas: AreaItem[] = areasRaw.map((r) => ({
    id: String(r.id),
    legacy_id: r.legacy_id ? String(r.legacy_id) : null,
    nome: String(r.nome || ""),
    construtora: String(r.construtora || "Sem construtora"),
    ...(typeof r.link_localizacao === "string"
      ? { link_localizacao: r.link_localizacao }
      : {}),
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
    qtd_selos_previstos:
      r.qtd_selos_previstos !== null && r.qtd_selos_previstos !== undefined
        ? Number(r.qtd_selos_previstos)
        : null,
    version: typeof r.version === "number" ? r.version : 1,
    updated_at: r.updated_at ? String(r.updated_at) : undefined,
  }));

  const selos: SeloItem[] = selosRaw.map((r) => ({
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

  return { areas, poligonais, selos };
}

export async function fetchProtectedSeloIdsForRnl2(
  supabase: SupabaseClient | null,
  targetDb?: ChecklistDexieDB,
): Promise<Set<string>> {
  return fetchProtectedSeloIds({ supabase, targetDb });
}

export async function cleanupRnl2AIniciarFalseSelos(params: {
  supabase: SupabaseClient | null;
  conflicts: Rnl2AIniciarConflictItem[];
  onProgress?: (detail: string) => void;
  targetDb?: ChecklistDexieDB;
}): Promise<ConflictCleanupSummary> {
  const { supabase, conflicts, onProgress, targetDb } = params;
  const selected = conflicts.filter((c) => c.selectedForCleanup);
  if (selected.length === 0) {
    return {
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
  }

  onProgress?.("Validando selos e vínculos no servidor antes da limpeza...");
  const ctx = await fetchCleanupContext({ supabase, targetDb });
  const liveSeloById = new Map<string, SeloItem>();
  for (const s of ctx.selos) {
    liveSeloById.set(s.id, s);
  }

  const selosToDelete: SeloItem[] = [];
  for (const item of selected) {
    const liveSelo = liveSeloById.get(item.appSelo.id) || item.appSelo;
    if (liveSelo.status === "finalizado" || Boolean(liveSelo.data_fim) || liveSelo.deleted_at) {
      continue;
    }
    selosToDelete.push(liveSelo);
  }

  return executeSafeSelosCleanup({
    supabase,
    selosToDelete,
    context: ctx,
    onProgress,
    targetDb,
  });
}

export async function syncRnl2ColunaAToSupabase(params: {
  supabase: SupabaseClient | null;
  updates: Rnl2ColunaAAreaUpdate[];
}): Promise<Rnl2ColunaASyncResult> {
  const cleanUpdates = params.updates
    .map((u) => ({
      areaId: String(u.areaId || "").trim(),
      areaName: String(u.areaName || "").trim(),
      colunaA: String(u.colunaA || "").replace(/\s+/g, " ").trim(),
    }))
    .filter((u) => u.areaId && u.colunaA);

  if (cleanUpdates.length === 0) {
    return { updatedLocalCount: 0, updatedRemoteCount: 0, missingColumn: false };
  }

  let updatedLocalCount = 0;
  for (const item of cleanUpdates) {
    const existingLocal = await db.areas.get(item.areaId).catch(() => undefined);
    if (existingLocal) {
      await db.areas.put(
        toAreaRecord({
          ...existingLocal,
          rnl2_coluna_a: item.colunaA,
          updated_at: new Date().toISOString(),
        }),
      );
      updatedLocalCount += 1;
    }
  }

  if (!params.supabase) {
    return {
      updatedLocalCount,
      updatedRemoteCount: 0,
      missingColumn: false,
      warning: "Salvo no aplicativo local; conecte ao Supabase para compartilhar com toda a equipe.",
    };
  }

  let updatedRemoteCount = 0;
  let missingColumn = false;

  for (const item of cleanUpdates) {
    const { data, error } = await params.supabase
      .from("areas")
      .update({ rnl2_coluna_a: item.colunaA })
      .eq("id", item.areaId)
      .select("id, legacy_id, nome, construtora, link_localizacao, rnl2_coluna_a, version, updated_at")
      .maybeSingle();

    if (error) {
      if (/rnl2_coluna_a/i.test(error.message)) {
        missingColumn = true;
        break;
      }
      continue;
    }

    if (data) {
      updatedRemoteCount += 1;
      await db.areas.put(
        toAreaRecord({
          id: String(data.id),
          legacy_id: data.legacy_id ? String(data.legacy_id) : null,
          nome: String(data.nome || item.areaName),
          construtora: String(data.construtora || "Sem construtora"),
          link_localizacao: typeof data.link_localizacao === "string" ? data.link_localizacao : "",
          rnl2_coluna_a: typeof data.rnl2_coluna_a === "string" ? data.rnl2_coluna_a : item.colunaA,
          version: typeof data.version === "number" ? data.version : 1,
          updated_at: data.updated_at ? String(data.updated_at) : new Date().toISOString(),
        }),
      );
    }
  }

  return {
    updatedLocalCount,
    updatedRemoteCount,
    missingColumn,
    ...(missingColumn
      ? {
          warning:
            "A coluna rnl2_coluna_a ainda não foi criada no Supabase. Salvo localmente neste dispositivo — execute o SQL atualizado no Supabase para compartilhar com toda a equipe.",
        }
      : {}),
  };
}

export async function syncAcompanhamentoSelosToSupabase(params: {
  supabase: SupabaseClient;
  rows: ReconciledAcompanhamentoRow[];
  colunaAUpdates?: Rnl2ColunaAAreaUpdate[];
  onProgress?: (progress: { current: number; total: number; label: string }) => void;
}): Promise<AcompanhamentoSyncSummary> {
  const { supabase, rows, colunaAUpdates, onProgress } = params;
  const selected = rows.filter(
    (r) =>
      r.selectedForSync &&
      r.mappedAreaName &&
      r.mappedAreaId &&
      Boolean(String(r.poligonalFinal || "").trim()) &&
      r.reconciliationStatus === "complemento_conclusao",
  );

  let areasColunaAUpdatedCount = 0;
  let colunaAMissingColumn = false;
  if (colunaAUpdates && colunaAUpdates.length > 0) {
    const colARes = await syncRnl2ColunaAToSupabase({
      supabase,
      updates: colunaAUpdates,
    });
    areasColunaAUpdatedCount = colARes.updatedRemoteCount || colARes.updatedLocalCount;
    colunaAMissingColumn = colARes.missingColumn;
  }

  if (selected.length === 0) {
    return {
      createdCount: 0,
      updatedCount: 0,
      areasColunaAUpdatedCount,
      colunaAMissingColumn,
      skippedDuplicateCount: 0,
      failedCount: 0,
    };
  }

  onProgress?.({ current: 0, total: selected.length, label: "Validando dados atuais no Supabase..." });

  // Consulta selos e poligonais atuais no Supabase para evitar qualquer duplicidade ou sobrescrita
  const live = await fetchLiveSelosAndAreasFromSupabase(supabase);
  const existingSealKeys = new Set<string>();
  const liveSeloById = new Map<string, SeloItem>();
  for (const s of live.selos) {
    if (s.id) liveSeloById.set(s.id, s);
    existingSealKeys.add(
      `${normalizeArea(s.localizacao)}::${normalizeText(s.poligonal)}::${normalizeSeal(s.numero_selo)}`,
    );
  }

  const existingPolyKeys = new Set<string>();
  for (const p of live.poligonais) {
    existingPolyKeys.add(`${p.area_id}::${normalizeText(p.poligonal)}`);
  }

  const novosToInsert: ReconciledAcompanhamentoRow[] = [];
  const updatesToApply: ReconciledAcompanhamentoRow[] = [];
  const seenBatchKeys = new Set<string>();
  let skippedDuplicateCount = 0;

  for (const r of selected) {
    if (r.reconciliationStatus === "novo_no_app") {
      if (!r.poligonalFinal || !r.effectiveDataInicio) {
        skippedDuplicateCount += 1;
        continue;
      }
      const k = `${normalizeArea(r.mappedAreaName!)}::${normalizeText(r.poligonalFinal)}::${normalizeSeal(r.selo)}`;
      if (existingSealKeys.has(k) || seenBatchKeys.has(k)) {
        skippedDuplicateCount += 1;
        continue;
      }
      seenBatchKeys.add(k);
      novosToInsert.push(r);
    } else if (r.reconciliationStatus === "complemento_conclusao" && r.appSelo?.id) {
      const liveSelo = liveSeloById.get(r.appSelo.id);
      const canFillInicio = Boolean(liveSelo && !liveSelo.data_inicio && r.effectiveDataInicio);
      const canFillFim = Boolean(
        liveSelo && liveSelo.status === "em_andamento" && !liveSelo.data_fim && r.effectiveDataFim,
      );
      if (canFillInicio || canFillFim) {
        updatesToApply.push(r);
      } else {
        skippedDuplicateCount += 1;
      }
    }
  }

  // Garante poligonais cadastradas no Supabase para novos selos se ainda não existirem
  const missingPolysToInsert: Array<{
    id: string;
    area_id: string;
    localizacao: string;
    poligonal: string;
  }> = [];

  for (const r of novosToInsert) {
    const pk = `${r.mappedAreaId}::${normalizeText(r.poligonalFinal)}`;
    if (!existingPolyKeys.has(pk)) {
      existingPolyKeys.add(pk);
      missingPolysToInsert.push({
        id: generateUuid(),
        area_id: r.mappedAreaId!,
        localizacao: r.mappedAreaName!,
        poligonal: r.poligonalFinal,
      });
    }
  }

  if (missingPolysToInsert.length > 0) {
    const { data: insertedPolys } = await supabase
      .from("poligonais")
      .insert(missingPolysToInsert)
      .select("*");
    if (insertedPolys && insertedPolys.length > 0) {
      await db.poligonais.bulkPut(
        insertedPolys.map((p: Record<string, unknown>) =>
          toPoligonalRecord({
            id: String(p.id),
            area_id: String(p.area_id || ""),
            localizacao: String(p.localizacao || ""),
            poligonal: String(p.poligonal || ""),
            qtd_selos_previstos:
              p.qtd_selos_previstos !== null && p.qtd_selos_previstos !== undefined
                ? Number(p.qtd_selos_previstos)
                : null,
            version: typeof p.version === "number" ? p.version : 1,
            updated_at: p.updated_at ? String(p.updated_at) : undefined,
          }),
        ),
      );
    }
  }

  let createdCount = 0;
  let updatedCount = 0;
  let failedCount = 0;
  let lastError: string | undefined;

  // Insere novos selos em lotes de 100
  const chunkSize = 100;
  let processed = 0;

  for (let start = 0; start < novosToInsert.length; start += chunkSize) {
    const chunk = novosToInsert.slice(start, start + chunkSize);
    const payload = chunk.map((r) => ({
      id: generateUuid(),
      area_id: r.mappedAreaId!,
      numero_selo: r.selo,
      localizacao: r.mappedAreaName!,
      poligonal: r.poligonalFinal,
      data_inicio: r.effectiveDataInicio,
      data_fim: r.effectiveDataFim,
      status: r.effectiveStatus,
      pendencia: "",
    }));

    const { data, error } = await supabase.from("selos").insert(payload).select("*");
    if (error) {
      failedCount += chunk.length;
      lastError = error.message;
    } else if (data) {
      createdCount += data.length;
      await db.selos.bulkPut(
        data.map((s: Record<string, unknown>) =>
          toSeloRecord({
            id: String(s.id),
            area_id: s.area_id ? String(s.area_id) : null,
            numero_selo: String(s.numero_selo || ""),
            localizacao: String(s.localizacao || ""),
            poligonal: String(s.poligonal || ""),
            data_inicio: String(s.data_inicio || ""),
            data_fim: s.data_fim ? String(s.data_fim) : null,
            status: s.status === "finalizado" ? "finalizado" : "em_andamento",
            pendencia: String(s.pendencia || ""),
            deleted_at: null,
            version: typeof s.version === "number" ? s.version : 1,
            updated_at: s.updated_at ? String(s.updated_at) : undefined,
          }),
        ),
      );
    }

    processed += chunk.length;
    onProgress?.({
      current: processed,
      total: selected.length,
      label: `Enviando novos selos (${processed} de ${selected.length})...`,
    });
  }

  // Preenche apenas datas que ainda estavam vazias no servidor (nunca altera data existente nem pendência)
  for (const r of updatesToApply) {
    if (!r.appSelo?.id) continue;
    const liveSelo = liveSeloById.get(r.appSelo.id);
    if (!liveSelo) continue;

    const patch: Record<string, string> = {};
    if (!liveSelo.data_inicio && r.effectiveDataInicio) {
      patch.data_inicio = r.effectiveDataInicio;
    }
    if (liveSelo.status === "em_andamento" && !liveSelo.data_fim && r.effectiveDataFim) {
      patch.data_fim = r.effectiveDataFim;
      patch.status = "finalizado";
    }
    if (Object.keys(patch).length === 0) continue;

    let query = supabase.from("selos").update(patch).eq("id", r.appSelo.id);
    if (patch.data_fim) {
      query = query.is("data_fim", null);
    }
    const { data, error } = await query.select("*").maybeSingle();

    if (error) {
      failedCount += 1;
      lastError = error.message;
    } else if (data) {
      updatedCount += 1;
      await db.selos.put(
        toSeloRecord({
          id: String(data.id),
          area_id: data.area_id ? String(data.area_id) : null,
          numero_selo: String(data.numero_selo || ""),
          localizacao: String(data.localizacao || ""),
          poligonal: String(data.poligonal || ""),
          data_inicio: String(data.data_inicio || ""),
          data_fim: data.data_fim ? String(data.data_fim) : null,
          status: data.status === "finalizado" ? "finalizado" : "em_andamento",
          pendencia: String(data.pendencia || ""),
          deleted_at: null,
          version: typeof data.version === "number" ? data.version : 1,
          updated_at: data.updated_at ? String(data.updated_at) : undefined,
        }),
      );
    }

    processed += 1;
    onProgress?.({
      current: processed,
      total: selected.length,
      label: `Atualizando selos (${processed} de ${selected.length})...`,
    });
  }

  return {
    createdCount,
    updatedCount,
    areasColunaAUpdatedCount,
    colunaAMissingColumn,
    skippedDuplicateCount,
    failedCount,
    errorMessage: lastError,
  };
}
