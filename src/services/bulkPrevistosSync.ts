import type { SupabaseClient } from "@supabase/supabase-js";
import {
  type ChecklistDexieDB,
  db,
  generateUuid,
  toAreaRecord,
  toPoligonalRecord,
  toSeloRecord,
} from "../db/dexieDb";
import { normalizeArea, normalizeText } from "./checklistClient";
import type { AreaItem, PoligonalItem } from "../types/checklist";

export interface BulkPrevistoPatchItem {
  poligonalId: string;
  areaId: string;
  localizacao: string;
  poligonal: string;
  qtd_selos_previstos: number | null;
}

export interface BulkPrevistosSaveResult {
  savedCount: number;
  failedCount: number;
  missingColumnWarning: boolean;
  errorMessage?: string;
}

export async function saveBulkPrevistos(params: {
  supabase: SupabaseClient;
  items: BulkPrevistoPatchItem[];
}): Promise<BulkPrevistosSaveResult> {
  const { supabase, items } = params;
  if (items.length === 0) {
    return { savedCount: 0, failedCount: 0, missingColumnWarning: false };
  }

  let savedCount = 0;
  let failedCount = 0;
  let missingColumnWarning = false;
  let lastError: string | undefined;
  const recordsToCache: PoligonalItem[] = [];

  for (const item of items) {
    const cleanVal =
      item.qtd_selos_previstos !== null &&
      item.qtd_selos_previstos !== undefined &&
      Number.isFinite(Number(item.qtd_selos_previstos))
        ? Math.max(0, Math.round(Number(item.qtd_selos_previstos)))
        : null;

    // Verifica se a poligonal já existe no Supabase (por ID ou par area_id + poligonal_normalizada)
    const { data: existingByPair } = await supabase
      .from("poligonais")
      .select("id, area_id, localizacao, poligonal, version, updated_at")
      .eq("area_id", item.areaId)
      .ilike("poligonal", item.poligonal.trim())
      .maybeSingle();

    const targetId = existingByPair?.id ? String(existingByPair.id) : item.poligonalId;

    if (existingByPair?.id || (item.poligonalId && !item.poligonalId.startsWith("virtual-"))) {
      const { data, error } = await supabase
        .from("poligonais")
        .update({ qtd_selos_previstos: cleanVal })
        .eq("id", targetId)
        .select("id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at")
        .single();

      if (error) {
        if (/qtd_selos_previstos/i.test(error.message)) {
          missingColumnWarning = true;
        }
        failedCount += 1;
        lastError = error.message;
        continue;
      }

      if (data) {
        savedCount += 1;
        recordsToCache.push({
          id: String(data.id),
          legacy_id: data.legacy_id ? String(data.legacy_id) : null,
          area_id: String(data.area_id),
          localizacao: String(data.localizacao),
          poligonal: String(data.poligonal),
          qtd_selos_previstos:
            data.qtd_selos_previstos !== null && data.qtd_selos_previstos !== undefined
              ? Number(data.qtd_selos_previstos)
              : null,
          version: Number(data.version ?? 1),
          updated_at: String(data.updated_at || new Date().toISOString()),
        });
      }
    } else {
      const newId = generateUuid();
      const { data, error } = await supabase
        .from("poligonais")
        .upsert(
          {
            id: newId,
            area_id: item.areaId,
            localizacao: item.localizacao.trim(),
            poligonal: item.poligonal.trim(),
            qtd_selos_previstos: cleanVal,
          },
          { onConflict: "area_id,poligonal_normalizada" },
        )
        .select("id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at")
        .single();

      if (error) {
        if (/qtd_selos_previstos/i.test(error.message)) {
          missingColumnWarning = true;
        }
        failedCount += 1;
        lastError = error.message;
        continue;
      }

      if (data) {
        savedCount += 1;
        recordsToCache.push({
          id: String(data.id),
          legacy_id: data.legacy_id ? String(data.legacy_id) : null,
          area_id: String(data.area_id),
          localizacao: String(data.localizacao),
          poligonal: String(data.poligonal),
          qtd_selos_previstos:
            data.qtd_selos_previstos !== null && data.qtd_selos_previstos !== undefined
              ? Number(data.qtd_selos_previstos)
              : null,
          version: Number(data.version ?? 1),
          updated_at: String(data.updated_at || new Date().toISOString()),
        });
      }
    }
  }

  if (recordsToCache.length > 0) {
    await db.poligonais.bulkPut(recordsToCache.map(toPoligonalRecord));
  }

  return {
    savedCount,
    failedCount,
    missingColumnWarning,
    errorMessage: lastError,
  };
}

export async function updateAreaOrPoligonalDirect(params: {
  supabase: SupabaseClient;
  areaId: string;
  poligonalId: string;
  localizacaoOriginal: string;
  poligonalOriginal: string;
  localizacao: string;
  poligonal: string;
  construtora: string;
  qtd_selos_previstos: number | null;
}): Promise<void> {
  const { supabase } = params;
  const cleanLoc = params.localizacao.trim();
  const cleanPoly = params.poligonal.trim();
  const cleanComp = params.construtora.trim() || "Sem construtora";
  const cleanPrev =
    params.qtd_selos_previstos !== null &&
    params.qtd_selos_previstos !== undefined &&
    Number.isFinite(Number(params.qtd_selos_previstos))
      ? Math.max(0, Math.round(Number(params.qtd_selos_previstos)))
      : null;

  if (!cleanLoc || !cleanPoly) {
    throw new Error("Localização e poligonal são obrigatórias.");
  }

  const { data: updatedArea, error: areaErr } = await supabase
    .from("areas")
    .update({ nome: cleanLoc, construtora: cleanComp })
    .eq("id", params.areaId)
    .select("*")
    .single();

  if (areaErr) throw new Error(areaErr.message);

  // Sincroniza localização em todas as poligonais da área e altera o nome/previsto da poligonal alvo
  await supabase
    .from("poligonais")
    .update({ localizacao: updatedArea.nome })
    .eq("area_id", params.areaId);

  let updatedPoly: Record<string, unknown> | null = null;
  if (params.poligonalId && !params.poligonalId.startsWith("virtual-")) {
    const { data, error: polyErr } = await supabase
      .from("poligonais")
      .update({
        localizacao: updatedArea.nome,
        poligonal: cleanPoly,
        qtd_selos_previstos: cleanPrev,
      })
      .eq("id", params.poligonalId)
      .select("*")
      .single();
    if (polyErr) throw new Error(polyErr.message);
    updatedPoly = data;
  } else {
    const { data, error: polyErr } = await supabase
      .from("poligonais")
      .upsert(
        {
          area_id: params.areaId,
          localizacao: updatedArea.nome,
          poligonal: cleanPoly,
          qtd_selos_previstos: cleanPrev,
        },
        { onConflict: "area_id,poligonal_normalizada" },
      )
      .select("*")
      .single();
    if (polyErr) throw new Error(polyErr.message);
    updatedPoly = data;
  }

  // Atualiza também selos da área/poligonal se houve mudança de nome
  const locChanged = normalizeArea(params.localizacaoOriginal) !== normalizeArea(cleanLoc);
  const polyChanged = normalizeText(params.poligonalOriginal) !== normalizeText(cleanPoly);
  if (locChanged || polyChanged) {
    if (locChanged) {
      await supabase
        .from("selos")
        .update({ localizacao: updatedArea.nome })
        .eq("area_id", params.areaId);
    }
    if (polyChanged) {
      await supabase
        .from("selos")
        .update({ localizacao: updatedArea.nome, poligonal: cleanPoly })
        .eq("area_id", params.areaId)
        .ilike("poligonal", params.poligonalOriginal);
    }
  }

  // Atualiza cache local Dexie
  const areaObj: AreaItem = {
    id: String(updatedArea.id),
    legacy_id: updatedArea.legacy_id ? String(updatedArea.legacy_id) : null,
    nome: String(updatedArea.nome),
    construtora: String(updatedArea.construtora || "Sem construtora"),
    version: Number(updatedArea.version ?? 1),
    updated_at: String(updatedArea.updated_at || new Date().toISOString()),
  };
  await db.areas.put(toAreaRecord(areaObj));

  const localPolys = await db.poligonais.where("area_id").equals(params.areaId).toArray();
  for (const p of localPolys) {
    if (p.id === params.poligonalId || p.poligonal_normalizada === normalizeText(params.poligonalOriginal)) {
      await db.poligonais.put(
        toPoligonalRecord({
          ...p,
          id: updatedPoly ? String(updatedPoly.id) : p.id,
          localizacao: areaObj.nome,
          poligonal: cleanPoly,
          qtd_selos_previstos: cleanPrev,
          version: updatedPoly ? Number(updatedPoly.version ?? p.version) : p.version,
        }),
      );
    } else if (locChanged) {
      await db.poligonais.put(toPoligonalRecord({ ...p, localizacao: areaObj.nome }));
    }
  }
  if (updatedPoly && !localPolys.some((p) => p.id === String(updatedPoly!.id))) {
    await db.poligonais.put(
      toPoligonalRecord({
        id: String(updatedPoly.id),
        area_id: String(updatedPoly.area_id),
        localizacao: String(updatedPoly.localizacao),
        poligonal: String(updatedPoly.poligonal),
        qtd_selos_previstos: cleanPrev,
        version: Number(updatedPoly.version ?? 1),
      }),
    );
  }

  if (locChanged || polyChanged) {
    const oldLocKey = normalizeArea(params.localizacaoOriginal);
    const oldPolyKey = normalizeText(params.poligonalOriginal);
    const localSelos = await db.selos.where("localizacao_normalizada").equals(oldLocKey).toArray();
    for (const s of localSelos) {
      await db.selos.put(
        toSeloRecord({
          ...s,
          localizacao: areaObj.nome,
          poligonal: s.poligonal_normalizada === oldPolyKey ? cleanPoly : s.poligonal,
        }),
      );
    }
  }
}

export async function deletePoligonalOrAreaDirect(
  params: {
    supabase: SupabaseClient | null;
    areaId: string;
    poligonalId: string;
    localizacao?: string;
    poligonal?: string;
    deleteEntireAreaIfLast?: boolean;
  },
  targetDb: ChecklistDexieDB = db,
): Promise<{ deletedArea: boolean; deletedSelosCount: number }> {
  const { supabase, areaId, poligonalId, localizacao, poligonal, deleteEntireAreaIfLast } = params;
  const locKey = localizacao ? normalizeArea(localizacao) : "";
  const polyKey = poligonal ? normalizeText(poligonal) : "";
  const nowIso = new Date().toISOString();
  let deletedSelosCount = 0;

  if (supabase) {
    if (poligonalId && !poligonalId.startsWith("virtual-")) {
      const { error } = await supabase.from("poligonais").delete().eq("id", poligonalId);
      if (error) throw new Error(error.message);
    } else if (areaId && poligonal) {
      await supabase
        .from("poligonais")
        .delete()
        .eq("area_id", areaId)
        .ilike("poligonal", poligonal.trim());
    }

    if (localizacao && poligonal) {
      const { data: matchingSelos } = await supabase
        .from("selos")
        .select("id")
        .eq("localizacao_normalizada", locKey)
        .eq("poligonal_normalizada", polyKey)
        .is("deleted_at", null);
      deletedSelosCount = matchingSelos?.length ?? 0;

      if (deletedSelosCount > 0) {
        const { error: seloErr } = await supabase
          .from("selos")
          .update({ deleted_at: nowIso })
          .eq("localizacao_normalizada", locKey)
          .eq("poligonal_normalizada", polyKey)
          .is("deleted_at", null);
        if (seloErr) throw new Error(seloErr.message);
      }

      await supabase
        .from("visitorias")
        .update({ deleted_at: nowIso })
        .eq("localizacao_normalizada", locKey)
        .eq("poligonal_normalizada", polyKey)
        .is("deleted_at", null);
    }
  }

  // Atualiza cache local Dexie imediatamente
  if (poligonalId && !poligonalId.startsWith("virtual-")) {
    await targetDb.poligonais.delete(poligonalId);
  }
  if (areaId && polyKey) {
    const localPolys = await targetDb.poligonais.where("area_id").equals(areaId).toArray();
    for (const lp of localPolys) {
      if (lp.poligonal_normalizada === polyKey) {
        await targetDb.poligonais.delete(lp.id);
      }
    }
  }
  if (locKey && polyKey) {
    const localSelos = await targetDb.selos
      .where("localizacao_normalizada")
      .equals(locKey)
      .filter((s) => s.poligonal_normalizada === polyKey)
      .toArray();
    if (!supabase) deletedSelosCount = localSelos.filter((s) => !s.deleted_at).length;
    for (const s of localSelos) {
      await targetDb.selos.delete(s.id);
    }

    const localVist = await targetDb.visitorias
      .where("localizacao_normalizada")
      .equals(locKey)
      .filter((v) => v.poligonal_normalizada === polyKey)
      .toArray();
    for (const v of localVist) {
      await targetDb.visitorias.delete(v.id);
    }
  }

  let deletedArea = false;
  if (deleteEntireAreaIfLast) {
    let hasRemaining = false;
    if (supabase) {
      const { data: remaining } = await supabase
        .from("poligonais")
        .select("id")
        .eq("area_id", areaId);
      hasRemaining = Boolean(remaining && remaining.length > 0);
      if (!hasRemaining) {
        const { error: areaErr } = await supabase.from("areas").delete().eq("id", areaId);
        if (areaErr) throw new Error(areaErr.message);
      }
    } else {
      const remainingLocal = await targetDb.poligonais.where("area_id").equals(areaId).count();
      hasRemaining = remainingLocal > 0;
    }

    if (!hasRemaining) {
      await targetDb.areas.delete(areaId);
      deletedArea = true;
    }
  }

  return { deletedArea, deletedSelosCount };
}

export async function deleteEntireAreaDirect(
  params: {
    supabase: SupabaseClient | null;
    areaId: string;
    localizacao: string;
  },
  targetDb: ChecklistDexieDB = db,
): Promise<{ deletedPoligonaisCount: number; deletedSelosCount: number }> {
  const { supabase, areaId, localizacao } = params;
  const locKey = normalizeArea(localizacao);
  const nowIso = new Date().toISOString();
  let deletedPoligonaisCount = 0;
  let deletedSelosCount = 0;

  if (supabase) {
    const { data: polys } = await supabase.from("poligonais").select("id").eq("area_id", areaId);
    deletedPoligonaisCount = polys?.length ?? 0;

    const { data: matchingSelos } = await supabase
      .from("selos")
      .select("id")
      .eq("localizacao_normalizada", locKey)
      .is("deleted_at", null);
    deletedSelosCount = matchingSelos?.length ?? 0;

    if (deletedSelosCount > 0) {
      const { error: seloErr } = await supabase
        .from("selos")
        .update({ deleted_at: nowIso })
        .eq("localizacao_normalizada", locKey)
        .is("deleted_at", null);
      if (seloErr) throw new Error(seloErr.message);
    }

    await supabase
      .from("visitorias")
      .update({ deleted_at: nowIso })
      .eq("localizacao_normalizada", locKey)
      .is("deleted_at", null);

    await supabase.from("poligonais").delete().eq("area_id", areaId);

    const { error: areaErr } = await supabase.from("areas").delete().eq("id", areaId);
    if (areaErr) throw new Error(areaErr.message);
  }

  // Limpa cache local Dexie
  const localPolys = await targetDb.poligonais.where("area_id").equals(areaId).toArray();
  if (!supabase) deletedPoligonaisCount = localPolys.length;
  for (const lp of localPolys) {
    await targetDb.poligonais.delete(lp.id);
  }
  const byLocPolys = await targetDb.poligonais
    .where("localizacao_normalizada")
    .equals(locKey)
    .toArray();
  for (const lp of byLocPolys) {
    await targetDb.poligonais.delete(lp.id);
  }

  const localSelos = await targetDb.selos.where("localizacao_normalizada").equals(locKey).toArray();
  if (!supabase) deletedSelosCount = localSelos.filter((s) => !s.deleted_at).length;
  for (const s of localSelos) {
    await targetDb.selos.delete(s.id);
  }

  const localVist = await targetDb.visitorias
    .where("localizacao_normalizada")
    .equals(locKey)
    .toArray();
  for (const v of localVist) {
    await targetDb.visitorias.delete(v.id);
  }

  await targetDb.areas.delete(areaId);

  return { deletedPoligonaisCount, deletedSelosCount };
}
