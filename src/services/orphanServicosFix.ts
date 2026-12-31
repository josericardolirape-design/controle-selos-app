import type { SupabaseClient } from "@supabase/supabase-js";
import { type ChecklistDexieDB, db as defaultDb, toServicoSeloRecord } from "../db/dexieDb";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";
import type { SeloItem, ServicoSeloItem } from "../types/checklist";

export interface ReassignOrphanServicosResult {
  updatedCount: number;
  failedCount: number;
  errors: string[];
}

export interface DeleteOrphanServicosResult {
  deletedCount: number;
  failedCount: number;
  errors: string[];
}

function findMatchedSeloId(
  item: ServicoSeloItem,
  localizacao: string,
  poligonal: string,
  selos: SeloItem[],
): string | null {
  const sealKey = normalizeSeal(
    item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`,
  );
  if (!sealKey) return null;
  const locKey = normalizeArea(localizacao);
  const polyKey = normalizeText(poligonal);

  const exact = selos.find(
    (s) =>
      !s.deleted_at &&
      normalizeArea(s.localizacao) === locKey &&
      normalizeText(s.poligonal) === polyKey &&
      normalizeSeal(s.numero_selo) === sealKey,
  );
  if (exact?.id) return exact.id;

  const byLocSeal = selos.filter(
    (s) =>
      !s.deleted_at &&
      normalizeArea(s.localizacao) === locKey &&
      normalizeSeal(s.numero_selo) === sealKey,
  );
  if (byLocSeal.length === 1 && byLocSeal[0].id) return byLocSeal[0].id;
  return null;
}

export async function reassignOrphanServicos(
  params: {
    supabase: SupabaseClient | null;
    items: ServicoSeloItem[];
    localizacao: string;
    poligonal: string;
    proprietario?: string;
    selosReferencia: SeloItem[];
  },
  targetDb: ChecklistDexieDB = defaultDb,
): Promise<ReassignOrphanServicosResult> {
  const cleanLoc = params.localizacao.trim();
  const cleanPoly = params.poligonal.trim();
  const cleanProp = (params.proprietario || "").trim();
  if (!cleanLoc || !cleanPoly) {
    throw new Error("Selecione a localização e a poligonal para vincular os itens.");
  }

  const nextColunaG = `${cleanPoly} - ${cleanLoc}`;
  let updatedCount = 0;
  let failedCount = 0;
  const errors: string[] = [];
  const toCache: ReturnType<typeof toServicoSeloRecord>[] = [];

  for (const item of params.items) {
    if (!item.id) continue;
    const matchedSeloId = findMatchedSeloId(
      item,
      cleanLoc,
      cleanPoly,
      params.selosReferencia,
    );
    const resolvedProp = cleanProp || item.proprietario || "";

    if (params.supabase) {
      const { error } = await params.supabase
        .from("servicos_selos")
        .update({
          localizacao_tratada: cleanLoc,
          poligonal_tratada: cleanPoly,
          coluna_g: nextColunaG,
          selo_id: matchedSeloId,
          ...(cleanProp ? { proprietario: cleanProp } : {}),
        })
        .eq("id", item.id);

      if (error) {
        failedCount += 1;
        errors.push(`Item "${item.colO?.valorFormatado || item.id}": ${error.message}`);
        continue;
      }
    }

    updatedCount += 1;
    toCache.push(
      toServicoSeloRecord({
        ...item,
        selo_id: matchedSeloId ?? item.selo_id ?? null,
        localizacaoTratada: cleanLoc,
        poligonalTratada: cleanPoly,
        colunaG: nextColunaG,
        proprietario: resolvedProp,
        updated_at: new Date().toISOString(),
      }),
    );
  }

  if (toCache.length > 0) {
    await targetDb.servicos_selos.bulkPut(toCache);
  }

  return { updatedCount, failedCount, errors };
}

export async function deleteOrphanServicos(
  params: {
    supabase: SupabaseClient | null;
    items: ServicoSeloItem[];
  },
  targetDb: ChecklistDexieDB = defaultDb,
): Promise<DeleteOrphanServicosResult> {
  const ids = Array.from(
    new Set(params.items.map((i) => i.id).filter((id): id is string => Boolean(id))),
  );
  if (ids.length === 0) {
    return { deletedCount: 0, failedCount: 0, errors: [] };
  }

  const errors: string[] = [];
  const deletedIds: string[] = [];

  if (params.supabase) {
    const chunkSize = 100;
    for (let i = 0; i < ids.length; i += chunkSize) {
      const batch = ids.slice(i, i + chunkSize);
      const { error } = await params.supabase
        .from("servicos_selos")
        .delete()
        .in("id", batch);
      if (error) {
        errors.push(error.message);
      } else {
        deletedIds.push(...batch);
      }
    }
  } else {
    deletedIds.push(...ids);
  }

  if (deletedIds.length > 0) {
    await targetDb.servicos_selos.bulkDelete(deletedIds);
  }

  return {
    deletedCount: deletedIds.length,
    failedCount: ids.length - deletedIds.length,
    errors,
  };
}
