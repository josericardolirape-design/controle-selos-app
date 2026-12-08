import type { SupabaseClient } from "@supabase/supabase-js";
import {
  db,
  generateUuid,
  getMetaValue,
  setMetaValue,
  toPoligonalRecord,
  toSeloRecord,
} from "../db/dexieDb";
import type { AreaItem, PoligonalItem, SeloItem } from "../types/checklist";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";
import type { ReconciledAcompanhamentoRow } from "../utils/acompanhamentoSelosBatch";

const COMMUNITY_ALIAS_META_KEY = "acompanhamento_comunidade_aliases_v1";

export interface AcompanhamentoSyncSummary {
  createdCount: number;
  updatedCount: number;
  skippedDuplicateCount: number;
  failedCount: number;
  errorMessage?: string;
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
    fetchPaged("areas", "id, legacy_id, nome, construtora, version, updated_at"),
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
    fetchPaged(
      "selos",
      "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, deleted_at, version, updated_at",
      true,
    ),
  ]);

  const areas: AreaItem[] = areasRaw.map((r) => ({
    id: String(r.id),
    legacy_id: r.legacy_id ? String(r.legacy_id) : null,
    nome: String(r.nome || ""),
    construtora: String(r.construtora || "Sem construtora"),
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
    deleted_at: null,
    version: typeof r.version === "number" ? r.version : 1,
    updated_at: r.updated_at ? String(r.updated_at) : undefined,
  }));

  return { areas, poligonais, selos };
}

export async function syncAcompanhamentoSelosToSupabase(params: {
  supabase: SupabaseClient;
  rows: ReconciledAcompanhamentoRow[];
  onProgress?: (progress: { current: number; total: number; label: string }) => void;
}): Promise<AcompanhamentoSyncSummary> {
  const { supabase, rows, onProgress } = params;
  const selected = rows.filter(
    (r) =>
      r.selectedForSync &&
      r.mappedAreaName &&
      r.mappedAreaId &&
      (r.reconciliationStatus === "novo_no_app" ||
        r.reconciliationStatus === "complemento_conclusao"),
  );

  if (selected.length === 0) {
    return { createdCount: 0, updatedCount: 0, skippedDuplicateCount: 0, failedCount: 0 };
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
      const k = `${normalizeArea(r.mappedAreaName!)}::${normalizeText(r.poligonalFinal)}::${normalizeSeal(r.selo)}`;
      if (existingSealKeys.has(k) || seenBatchKeys.has(k)) {
        skippedDuplicateCount += 1;
        continue;
      }
      seenBatchKeys.add(k);
      novosToInsert.push(r);
    } else if (r.reconciliationStatus === "complemento_conclusao" && r.appSelo?.id && r.effectiveDataFim) {
      // Só preenche data de conclusão se no servidor o selo AINDA estiver em andamento sem data_fim
      const liveSelo = liveSeloById.get(r.appSelo.id);
      if (liveSelo && liveSelo.status === "em_andamento" && !liveSelo.data_fim) {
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

  // Preenche apenas data de conclusão que ainda estava vazia no aplicativo (nunca altera data_inicio nem pendência)
  for (const r of updatesToApply) {
    if (!r.appSelo?.id || !r.effectiveDataFim) continue;
    const { data, error } = await supabase
      .from("selos")
      .update({
        data_fim: r.effectiveDataFim,
        status: "finalizado",
      })
      .eq("id", r.appSelo.id)
      .is("data_fim", null)
      .select("*")
      .maybeSingle();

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
    skippedDuplicateCount,
    failedCount,
    errorMessage: lastError,
  };
}
