import type { SupabaseClient } from "@supabase/supabase-js";
import {
  type ChecklistDexieDB,
  db as defaultDb,
  toSeloRecord,
  toServicoSeloRecord,
} from "../db/dexieDb";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";
import type { SeloItem, ServicoSeloItem } from "../types/checklist";
import {
  type SealAuditSummary,
  type SealCanonicalStyle,
  auditSealDuplicatesAndFormatting,
  formatCanonicalSealNumber,
  splitSealPrefixAndNumber,
} from "../utils/sealCanonical";

export interface SealUnificationResult {
  unifiedGroupsCount: number;
  removedDuplicatesCount: number;
  standardizedSelosCount: number;
  updatedServicosCount: number;
  errors: string[];
}

function splitForStyle(raw: string, style: SealCanonicalStyle): {
  concatenado: string;
  colunaI: string;
  colunaJ: string;
} {
  const canonical = formatCanonicalSealNumber(raw, style);
  if (style === "pad2") {
    return splitSealPrefixAndNumber(canonical);
  }
  const mAlpha = canonical.match(/^([^\d-]+[- ]?)(\d.*)$/);
  if (mAlpha) {
    return {
      concatenado: canonical,
      colunaI: mAlpha[1].trim(),
      colunaJ: mAlpha[2].trim(),
    };
  }
  const m = canonical.match(/^([A-Z]+)(\d+.*)$/);
  if (m) {
    return {
      concatenado: canonical,
      colunaI: m[1],
      colunaJ: m[2],
    };
  }
  return {
    concatenado: canonical,
    colunaI: canonical,
    colunaJ: "",
  };
}

async function updateSupabaseSelo(
  supabase: SupabaseClient,
  id: string,
  payload: Record<string, unknown>,
): Promise<{ error: string | null }> {
  const { error } = await supabase.from("selos").update(payload).eq("id", id);
  if (!error) return { error: null };

  // Fallback caso a coluna laudo_pdf_url ainda não exista no schema remoto
  if ("laudo_pdf_url" in payload && error.message.toLowerCase().includes("laudo_pdf_url")) {
    const rest = { ...payload };
    delete rest.laudo_pdf_url;
    const retry = await supabase.from("selos").update(rest).eq("id", id);
    return { error: retry.error ? retry.error.message : null };
  }

  return { error: error.message };
}

export async function unifyAndStandardizeSeals(params: {
  supabase: SupabaseClient | null;
  targetDb?: ChecklistDexieDB;
  audit: SealAuditSummary;
  selectedDuplicateKeys: Set<string>;
  standardizeSingleSeals: boolean;
  servicosPool?: ServicoSeloItem[];
  onProgress?: (msg: string) => void;
}): Promise<SealUnificationResult> {
  const targetDb = params.targetDb ?? defaultDb;
  const { style, duplicateGroups, formatFixes } = params.audit;
  const allServicos = params.servicosPool ?? (await targetDb.servicos_selos.toArray());

  const nowIso = new Date().toISOString();
  let unifiedGroupsCount = 0;
  let removedDuplicatesCount = 0;
  let standardizedSelosCount = 0;
  let updatedServicosCount = 0;
  const errors: string[] = [];

  const updatedServicoIds = new Set<string>();
  const localSelosToPut: ReturnType<typeof toSeloRecord>[] = [];
  const localSelosToDelete: string[] = [];
  const localServicosToPut: ReturnType<typeof toServicoSeloRecord>[] = [];

  const servicosByCompositeKey = new Map<string, ServicoSeloItem[]>();
  const servicosBySeloId = new Map<string, ServicoSeloItem[]>();

  for (const row of allServicos) {
    const k = `${normalizeArea(row.localizacaoTratada || row.colunaG || "")}::${normalizeText(
      row.poligonalTratada || "",
    )}::${normalizeSeal(row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`)}`;
    const list = servicosByCompositeKey.get(k) || [];
    list.push(row);
    servicosByCompositeKey.set(k, list);

    if (row.selo_id) {
      const byId = servicosBySeloId.get(row.selo_id) || [];
      byId.push(row);
      servicosBySeloId.set(row.selo_id, byId);
    }
  }

  const updateMatchedServicos = async (
    matchedRows: ServicoSeloItem[],
    targetSeloId: string | null,
    targetNumero: string,
  ) => {
    const { concatenado, colunaI, colunaJ } = splitForStyle(targetNumero, style);
    for (const row of matchedRows) {
      if (!row.id || updatedServicoIds.has(row.id)) continue;
      const needsUpdate =
        (targetSeloId && row.selo_id !== targetSeloId) ||
        String(row.seloConcatenado || "").trim() !== concatenado ||
        String(row.colunaI || "").trim() !== colunaI ||
        String(row.colunaJ || "").trim() !== colunaJ;
      if (!needsUpdate) continue;

      if (params.supabase) {
        const { error } = await params.supabase
          .from("servicos_selos")
          .update({
            ...(targetSeloId ? { selo_id: targetSeloId } : {}),
            selo_concatenado: concatenado,
            coluna_i: colunaI,
            coluna_j: colunaJ,
            updated_at: nowIso,
          })
          .eq("id", row.id);
        if (error) {
          errors.push(`Serviço ${row.id}: ${error.message}`);
          continue;
        }
      }

      updatedServicoIds.add(row.id);
      updatedServicosCount += 1;
      localServicosToPut.push(
        toServicoSeloRecord({
          ...row,
          selo_id: targetSeloId ?? row.selo_id ?? null,
          seloConcatenado: concatenado,
          colunaI,
          colunaJ,
          updated_at: nowIso,
        }),
      );
    }
  };

  // 1. Unificar grupos duplicados selecionados (ex.: A2 + A02 -> mantém principal A02)
  for (const group of duplicateGroups) {
    if (!params.selectedDuplicateKeys.has(group.key)) continue;
    params.onProgress?.(`Unificando ${group.localizacao} · Selo ${group.targetNumero}...`);

    const primaryNextVersion = (group.primary.version ?? 1) + 1;
    if (params.supabase) {
      const { error } = await updateSupabaseSelo(params.supabase, group.primary.id, {
        numero_selo: group.mergedPayload.numero_selo,
        data_inicio: group.mergedPayload.data_inicio,
        data_fim: group.mergedPayload.data_fim,
        status: group.mergedPayload.status,
        pendencia: group.mergedPayload.pendencia,
        laudo_pdf_url: group.mergedPayload.laudo_pdf_url,
        version: primaryNextVersion,
        updated_at: nowIso,
      });
      if (error) {
        errors.push(`Selo ${group.primary.numero_selo} (${group.localizacao}): ${error}`);
        continue;
      }
    }

    localSelosToPut.push(
      toSeloRecord({
        ...group.primary,
        numero_selo: group.mergedPayload.numero_selo,
        data_inicio: group.mergedPayload.data_inicio,
        data_fim: group.mergedPayload.data_fim,
        status: group.mergedPayload.status,
        pendencia: group.mergedPayload.pendencia,
        laudo_pdf_url: group.mergedPayload.laudo_pdf_url,
        version: primaryNextVersion,
        updated_at: nowIso,
        _pending: false,
      }),
    );

    // Soft-delete duplicados no servidor e remove do Dexie
    for (const dup of group.duplicates) {
      if (params.supabase) {
        const { error } = await updateSupabaseSelo(params.supabase, dup.id, {
          deleted_at: nowIso,
          version: (dup.version ?? 1) + 1,
          updated_at: nowIso,
        });
        if (error) {
          errors.push(`Duplicado ${dup.numero_selo} (${dup.localizacao}): ${error}`);
          continue;
        }
      }
      localSelosToDelete.push(dup.id);
      removedDuplicatesCount += 1;
    }

    // Reaponta e padroniza todos os serviços vinculados ao grupo
    const matchedRowsMap = new Map<string, ServicoSeloItem>();
    for (const r of servicosByCompositeKey.get(group.key) || []) {
      if (r.id) matchedRowsMap.set(r.id, r);
    }
    for (const s of [group.primary, ...group.duplicates]) {
      for (const r of servicosBySeloId.get(s.id) || []) {
        if (r.id) matchedRowsMap.set(r.id, r);
      }
    }
    await updateMatchedServicos(
      Array.from(matchedRowsMap.values()),
      group.primary.id,
      group.targetNumero,
    );

    unifiedGroupsCount += 1;
  }

  // 2. Padronizar selos individuais fora do padrão (ex.: E6 -> E06) e serviços órfãos
  if (params.standardizeSingleSeals) {
    params.onProgress?.("Padronizando códigos de selos individuais...");
    for (const fix of formatFixes) {
      const selo = fix.selo;
      if (selo.numero_selo.trim() !== fix.targetNumero) {
        const nextVersion = (selo.version ?? 1) + 1;
        if (params.supabase) {
          const { error } = await updateSupabaseSelo(params.supabase, selo.id, {
            numero_selo: fix.targetNumero,
            version: nextVersion,
            updated_at: nowIso,
          });
          if (error) {
            errors.push(`Selo ${selo.numero_selo}: ${error}`);
            continue;
          }
        }
        standardizedSelosCount += 1;
        localSelosToPut.push(
          toSeloRecord({
            ...selo,
            numero_selo: fix.targetNumero,
            version: nextVersion,
            updated_at: nowIso,
            _pending: false,
          }),
        );
      }

      const key = `${normalizeArea(selo.localizacao)}::${normalizeText(selo.poligonal)}::${normalizeSeal(selo.numero_selo)}`;
      const matchedRowsMap = new Map<string, ServicoSeloItem>();
      for (const r of servicosByCompositeKey.get(key) || []) {
        if (r.id) matchedRowsMap.set(r.id, r);
      }
      for (const r of servicosBySeloId.get(selo.id) || []) {
        if (r.id) matchedRowsMap.set(r.id, r);
      }
      await updateMatchedServicos(
        Array.from(matchedRowsMap.values()),
        selo.id,
        fix.targetNumero,
      );
    }

    // Demais linhas de servicos_selos que ficaram com código fora do padrão (ex.: A2 -> A02)
    for (const row of allServicos) {
      if (!row.id || updatedServicoIds.has(row.id)) continue;
      const rawSelo = String(row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`).trim();
      if (!rawSelo) continue;
      const canonical = formatCanonicalSealNumber(rawSelo, style);
      if (canonical && canonical !== rawSelo) {
        await updateMatchedServicos([row], row.selo_id ?? null, canonical);
      }
    }
  }

  // Persiste no IndexedDB (Dexie)
  await targetDb.transaction("rw", [targetDb.selos, targetDb.servicos_selos], async () => {
    if (localSelosToDelete.length > 0) {
      await targetDb.selos.bulkDelete(localSelosToDelete);
    }
    if (localSelosToPut.length > 0) {
      await targetDb.selos.bulkPut(localSelosToPut);
    }
    if (localServicosToPut.length > 0) {
      await targetDb.servicos_selos.bulkPut(localServicosToPut);
    }
  });

  return {
    unifiedGroupsCount,
    removedDuplicatesCount,
    standardizedSelosCount,
    updatedServicosCount,
    errors,
  };
}

export async function loadAndAuditSeals(params: {
  targetDb?: ChecklistDexieDB;
  selosFallback?: SeloItem[];
  supabase?: SupabaseClient | null;
  style: SealCanonicalStyle;
}): Promise<{
  audit: SealAuditSummary;
  selosCount: number;
  servicosCount: number;
  selosPool: SeloItem[];
  servicosPool: ServicoSeloItem[];
}> {
  const targetDb = params.targetDb ?? defaultDb;
  const [dbSelos, dbServicos] = await Promise.all([
    targetDb.selos.toArray(),
    targetDb.servicos_selos.toArray(),
  ]);
  const selos = dbSelos.length > 0 ? dbSelos : params.selosFallback || [];

  let servicosPool: ServicoSeloItem[] = dbServicos;
  if (params.supabase) {
    try {
      const remoteRows: ServicoSeloItem[] = [];
      const PAGE_LIMIT = 1000;
      for (let pageIdx = 0; pageIdx < 20; pageIdx += 1) {
        const from = pageIdx * PAGE_LIMIT;
        const to = from + PAGE_LIMIT - 1;
        const { data, error } = await params.supabase
          .from("servicos_selos")
          .select(
            "id, selo_id, legacy_row_number, localizacao_tratada, poligonal_tratada, coluna_g, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, chave_concatenada",
          )
          .range(from, to);
        if (error) break;
        const rows = Array.isArray(data) ? data : [];
        for (const r of rows) {
          remoteRows.push({
            id: String(r.id || ""),
            selo_id: r.selo_id ?? null,
            rowNumber: Number(r.legacy_row_number || 0),
            colunaG: String(r.coluna_g || ""),
            poligonalTratada: String(r.poligonal_tratada || ""),
            localizacaoTratada: String(r.localizacao_tratada || ""),
            proprietario: String(r.proprietario || ""),
            proprietarioColuna: String(r.proprietario_coluna || ""),
            colunaI: String(r.coluna_i || ""),
            colunaJ: String(r.coluna_j || ""),
            seloConcatenado: String(r.selo_concatenado || ""),
            chaveConcatenada: String(r.chave_concatenada || ""),
            colM: { coluna: "M", titulo: "Tipo", valor: "", valorFormatado: "" },
            colO: { coluna: "O", titulo: "Serviço", valor: "", valorFormatado: "" },
            colP: { coluna: "P", titulo: "Qtd", valor: "", valorFormatado: "" },
            colQ: { coluna: "Q", titulo: "Total", valor: "", valorFormatado: "" },
            adicao: 0,
            adicaoTitulo: "Adição",
            supressao: 0,
            supressaoTitulo: "Supressão",
            dataRegistro: "",
            logRegistro: "",
          });
        }
        if (rows.length < PAGE_LIMIT) break;
      }
      if (remoteRows.length > 0) {
        servicosPool = remoteRows;
      }
    } catch {
      // fallback para cache local dbServicos
    }
  }

  const audit = auditSealDuplicatesAndFormatting({
    selos,
    servicos: servicosPool,
    style: params.style,
  });
  return {
    audit,
    selosCount: selos.filter((s) => !s.deleted_at).length,
    servicosCount: servicosPool.length,
    selosPool: selos,
    servicosPool,
  };
}
