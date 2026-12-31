import type { SupabaseClient } from "@supabase/supabase-js";
import { db, toSeloRecord } from "../db/dexieDb";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import type { SeloItem } from "../types/checklist";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";

export interface SyncOperacaoLogRow {
  client_op_id: string;
  user_id?: string;
  op_type: string;
  entity_type?: string;
  entity_id: string | null;
  request_payload: Record<string, unknown> | null;
  response_payload: Record<string, unknown> | null;
  created_at: string;
}

export interface RecoverableSealSnapshot {
  numero_selo: string;
  localizacao: string;
  poligonal: string;
  data_inicio: string;
  data_fim: string | null;
  status: "em_andamento" | "finalizado";
  pendencia: string;
  laudo_pdf_url: string | null;
}

export interface RecoverableSealDiff {
  key: string;
  targetSeloId: string;
  existsOnServer: boolean;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  loggedAt: string;
  opType: string;
  current: RecoverableSealSnapshot | null;
  logged: RecoverableSealSnapshot;
  restored: RecoverableSealSnapshot;
  reasons: string[];
  selected: boolean;
}

export interface FieldRecoveryScanResult {
  totalLogOpsScanned: number;
  distinctSealsInLog: number;
  diffs: RecoverableSealDiff[];
}

export interface FieldRecoveryRestoreSummary {
  restoredCount: number;
  insertedCount: number;
  failedCount: number;
  errors: string[];
}

function formatDateBrShort(iso: string | null | undefined): string {
  const clean = String(iso || "").trim().slice(0, 10);
  const m = clean.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return clean || "—";
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function asRecord(value: unknown): Record<string, unknown> | null {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  return value as Record<string, unknown>;
}

function extractLoggedSealSnapshot(log: SyncOperacaoLogRow): {
  seloId: string;
  snapshot: RecoverableSealSnapshot;
} | null {
  const req = asRecord(log.request_payload) || {};
  const res = asRecord(log.response_payload) || {};
  const resSelo = asRecord(res.selo);

  const seloId = String(
    log.entity_id || res.entity_id || resSelo?.id || req.id || "",
  ).trim();
  if (!seloId) return null;

  const numero_selo = String(resSelo?.numero_selo ?? req.numero_selo ?? "").trim();
  const localizacao = String(resSelo?.localizacao ?? req.localizacao ?? "").trim();
  const poligonal = String(resSelo?.poligonal ?? req.poligonal ?? "").trim();
  const data_inicio = String(resSelo?.data_inicio ?? req.data_inicio ?? "").trim().slice(0, 10);
  const rawFim = resSelo?.data_fim ?? req.data_fim ?? null;
  const data_fim = rawFim ? String(rawFim).trim().slice(0, 10) : null;
  const status: "em_andamento" | "finalizado" =
    data_fim || resSelo?.status === "finalizado" ? "finalizado" : "em_andamento";
  const pendencia = String(resSelo?.pendencia ?? req.pendencia ?? "");
  const rawPdf = resSelo?.laudo_pdf_url ?? req.laudo_pdf_url ?? null;
  const laudo_pdf_url = rawPdf && String(rawPdf).trim() ? String(rawPdf).trim() : null;

  return {
    seloId,
    snapshot: {
      numero_selo,
      localizacao,
      poligonal,
      data_inicio,
      data_fim,
      status,
      pendencia,
      laudo_pdf_url,
    },
  };
}

/**
 * Compara as operações aplicadas em `sync_operacoes_log` com o estado atual de `selos` no Supabase
 * para detectar finalizações, pendências, datas de início ou selos perdidos/sobrescritos.
 */
export function buildRecoverableSealDiffs(
  logs: SyncOperacaoLogRow[],
  currentSelos: SeloItem[],
): FieldRecoveryScanResult {
  const sortedLogs = [...logs].sort((a, b) =>
    String(b.created_at || "").localeCompare(String(a.created_at || "")),
  );

  const currentById = new Map<string, SeloItem>();
  const currentByComposite = new Map<string, SeloItem[]>();
  for (const s of currentSelos) {
    if (s.deleted_at) continue;
    if (s.id) currentById.set(String(s.id), s);
    const polyCore = extractPolyCore(s.poligonal) || normalizeText(s.poligonal);
    const compKey = `${normalizeArea(s.localizacao)}::${polyCore}::${normalizeSeal(s.numero_selo)}`;
    const list = currentByComposite.get(compKey) || [];
    list.push(s);
    currentByComposite.set(compKey, list);
  }

  const latestOpBySeloId = new Map<
    string,
    {
      log: SyncOperacaoLogRow;
      snapshot: RecoverableSealSnapshot;
    }
  >();
  const deletedInLogIds = new Set<string>();

  let totalLogOpsScanned = 0;
  for (const log of sortedLogs) {
    if (
      log.op_type !== "atualizar_selo" &&
      log.op_type !== "criar_selo" &&
      log.op_type !== "excluir_selo"
    ) {
      continue;
    }
    totalLogOpsScanned += 1;

    const res = asRecord(log.response_payload);
    if (res && res.ok === false) continue;

    if (log.op_type === "excluir_selo") {
      const req = asRecord(log.request_payload);
      const delId = String(log.entity_id || res?.entity_id || req?.id || "").trim();
      if (delId && !latestOpBySeloId.has(delId)) {
        deletedInLogIds.add(delId);
      }
      continue;
    }

    const extracted = extractLoggedSealSnapshot(log);
    if (!extracted) continue;
    if (deletedInLogIds.has(extracted.seloId)) continue;
    if (!latestOpBySeloId.has(extracted.seloId)) {
      latestOpBySeloId.set(extracted.seloId, {
        log,
        snapshot: extracted.snapshot,
      });
    }
  }

  const diffs: RecoverableSealDiff[] = [];

  for (const [seloId, entry] of latestOpBySeloId.entries()) {
    const { log, snapshot: loggedRaw } = entry;

    let current = currentById.get(seloId);
    if (!current && loggedRaw.localizacao && loggedRaw.numero_selo) {
      const polyCore = extractPolyCore(loggedRaw.poligonal) || normalizeText(loggedRaw.poligonal);
      const compKey = `${normalizeArea(loggedRaw.localizacao)}::${polyCore}::${normalizeSeal(loggedRaw.numero_selo)}`;
      const candidates = currentByComposite.get(compKey) || [];
      if (candidates.length === 1) {
        current = candidates[0];
      } else if (candidates.length > 1) {
        current =
          candidates.find((c) => c.data_inicio === loggedRaw.data_inicio) || candidates[0];
      }
    }

    const numeroSelo = loggedRaw.numero_selo || current?.numero_selo || "";
    const localizacao = loggedRaw.localizacao || current?.localizacao || "";
    const poligonal = loggedRaw.poligonal || current?.poligonal || "";
    const logged: RecoverableSealSnapshot = {
      ...loggedRaw,
      numero_selo: numeroSelo,
      localizacao,
      poligonal,
    };

    if (!current) {
      if (!numeroSelo || !localizacao || !poligonal || !logged.data_inicio) {
        continue;
      }
      diffs.push({
        key: seloId,
        targetSeloId: seloId,
        existsOnServer: false,
        numeroSelo,
        localizacao,
        poligonal,
        loggedAt: log.created_at,
        opType: log.op_type,
        current: null,
        logged,
        restored: { ...logged },
        reasons: ["Selo salvo em campo não está mais ativo na base atual"],
        selected: true,
      });
      continue;
    }

    const curSnapshot: RecoverableSealSnapshot = {
      numero_selo: current.numero_selo,
      localizacao: current.localizacao,
      poligonal: current.poligonal,
      data_inicio: String(current.data_inicio || "").slice(0, 10),
      data_fim: current.data_fim ? String(current.data_fim).slice(0, 10) : null,
      status: current.status === "finalizado" ? "finalizado" : "em_andamento",
      pendencia: String(current.pendencia || ""),
      laudo_pdf_url: current.laudo_pdf_url ? String(current.laudo_pdf_url) : null,
    };

    const reasons: string[] = [];

    const loggedFinalized = logged.status === "finalizado" && Boolean(logged.data_fim);
    const curFinalized = curSnapshot.status === "finalizado" && Boolean(curSnapshot.data_fim);
    if (loggedFinalized && (!curFinalized || curSnapshot.data_fim !== logged.data_fim)) {
      reasons.push(
        `Finalização perdida (${formatDateBrShort(logged.data_fim)} → voltou para ${
          curFinalized ? formatDateBrShort(curSnapshot.data_fim) : "Em andamento"
        })`,
      );
    }

    const loggedPendTrim = logged.pendencia.trim();
    const curPendTrim = curSnapshot.pendencia.trim();
    if (loggedPendTrim && curPendTrim !== loggedPendTrim) {
      reasons.push(
        curPendTrim === ""
          ? `Pendência apagada ("${loggedPendTrim}")`
          : `Pendência diferente do histórico ("${loggedPendTrim}")`,
      );
    }

    if (logged.data_inicio && curSnapshot.data_inicio !== logged.data_inicio) {
      reasons.push(
        `Data de início divergente (${formatDateBrShort(logged.data_inicio)} vs ${formatDateBrShort(curSnapshot.data_inicio)})`,
      );
    }

    if (logged.laudo_pdf_url && !curSnapshot.laudo_pdf_url) {
      reasons.push("Link do PDF do selo perdido");
    }

    if (reasons.length === 0) continue;

    const restoredStatus: "em_andamento" | "finalizado" =
      loggedFinalized || curFinalized ? "finalizado" : "em_andamento";
    const restoredDataFim = loggedFinalized
      ? logged.data_fim
      : curSnapshot.data_fim;
    const restoredPendencia = loggedPendTrim ? logged.pendencia : curSnapshot.pendencia;
    const restoredDataInicio = logged.data_inicio || curSnapshot.data_inicio;
    const restoredPdf = logged.laudo_pdf_url || curSnapshot.laudo_pdf_url || null;

    diffs.push({
      key: current.id || seloId,
      targetSeloId: current.id || seloId,
      existsOnServer: true,
      numeroSelo: curSnapshot.numero_selo || numeroSelo,
      localizacao: curSnapshot.localizacao || localizacao,
      poligonal: curSnapshot.poligonal || poligonal,
      loggedAt: log.created_at,
      opType: log.op_type,
      current: curSnapshot,
      logged,
      restored: {
        numero_selo: curSnapshot.numero_selo || numeroSelo,
        localizacao: curSnapshot.localizacao || localizacao,
        poligonal: curSnapshot.poligonal || poligonal,
        data_inicio: restoredDataInicio,
        data_fim: restoredDataFim,
        status: restoredStatus,
        pendencia: restoredPendencia,
        laudo_pdf_url: restoredPdf,
      },
      reasons,
      selected: true,
    });
  }

  diffs.sort((a, b) => String(b.loggedAt).localeCompare(String(a.loggedAt)));

  return {
    totalLogOpsScanned,
    distinctSealsInLog: latestOpBySeloId.size,
    diffs,
  };
}

export async function scanRecoverableFieldSealOps(
  supabase: SupabaseClient,
): Promise<FieldRecoveryScanResult> {
  // 1. Lê até 2.000 últimas operações de selos no histórico do Supabase (RLS: próprias ou todas se Admin)
  const logs: SyncOperacaoLogRow[] = [];
  {
    const pageSize = 1000;
    for (let offset = 0; offset < 2000; offset += pageSize) {
      const { data, error } = await supabase
        .from("sync_operacoes_log")
        .select(
          "client_op_id, user_id, op_type, entity_type, entity_id, request_payload, response_payload, created_at",
        )
        .in("op_type", ["atualizar_selo", "criar_selo", "excluir_selo"])
        .order("created_at", { ascending: false })
        .range(offset, offset + pageSize - 1);

      if (error) {
        throw new Error(`Erro ao consultar histórico (sync_operacoes_log): ${error.message}`);
      }
      if (!data || data.length === 0) break;
      logs.push(...(data as SyncOperacaoLogRow[]));
      if (data.length < pageSize) break;
    }
  }

  // 2. Lê todos os selos ativos atuais no Supabase
  const currentSelos: SeloItem[] = [];
  {
    const pageSize = 1000;
    let offset = 0;
    let hasLaudoPdfCol = true;
    while (true) {
      const cols = hasLaudoPdfCol
        ? "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, version, updated_at"
        : "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, version, updated_at";

      const { data, error } = await supabase
        .from("selos")
        .select(cols)
        .is("deleted_at", null)
        .range(offset, offset + pageSize - 1);

      if (error && hasLaudoPdfCol && /laudo_pdf_url/i.test(error.message)) {
        hasLaudoPdfCol = false;
        continue;
      }
      if (error) {
        throw new Error(`Erro ao consultar selos atuais no Supabase: ${error.message}`);
      }
      if (!data || data.length === 0) break;
      for (const raw of data as unknown as Array<Record<string, unknown>>) {
        currentSelos.push({
          id: String(raw.id),
          legacy_id: raw.legacy_id ? String(raw.legacy_id) : null,
          area_id: raw.area_id ? String(raw.area_id) : null,
          numero_selo: String(raw.numero_selo || ""),
          localizacao: String(raw.localizacao || ""),
          poligonal: String(raw.poligonal || ""),
          data_inicio: String(raw.data_inicio || ""),
          data_fim: raw.data_fim ? String(raw.data_fim) : null,
          status: raw.status === "finalizado" ? "finalizado" : "em_andamento",
          pendencia: String(raw.pendencia || ""),
          laudo_pdf_url: raw.laudo_pdf_url ? String(raw.laudo_pdf_url) : null,
          version: typeof raw.version === "number" ? raw.version : 1,
          updated_at: raw.updated_at ? String(raw.updated_at) : undefined,
        });
      }
      if (data.length < pageSize) break;
      offset += pageSize;
    }
  }

  return buildRecoverableSealDiffs(logs, currentSelos);
}

export async function restoreFieldSealOps(
  supabase: SupabaseClient,
  diffs: RecoverableSealDiff[],
): Promise<FieldRecoveryRestoreSummary> {
  const chosen = diffs.filter((d) => d.selected);
  let restoredCount = 0;
  let insertedCount = 0;
  let failedCount = 0;
  const errors: string[] = [];
  const toCache: ReturnType<typeof toSeloRecord>[] = [];

  for (const item of chosen) {
    const baseUpdate: Record<string, unknown> = {
      data_inicio: item.restored.data_inicio,
      data_fim: item.restored.data_fim,
      status: item.restored.status,
      pendencia: item.restored.pendencia,
    };
    if (item.restored.laudo_pdf_url) {
      baseUpdate.laudo_pdf_url = item.restored.laudo_pdf_url;
    }

    if (item.existsOnServer) {
      let { data, error } = await supabase
        .from("selos")
        .update(baseUpdate)
        .eq("id", item.targetSeloId)
        .select("*")
        .single();

      if (error && /laudo_pdf_url/i.test(error.message)) {
        const { laudo_pdf_url: _drop, ...withoutPdf } = baseUpdate;
        const retry = await supabase
          .from("selos")
          .update(withoutPdf)
          .eq("id", item.targetSeloId)
          .select("*")
          .single();
        data = retry.data;
        error = retry.error;
      }

      if (error) {
        failedCount += 1;
        errors.push(`Selo ${item.numeroSelo} (${item.localizacao}): ${error.message}`);
      } else if (data) {
        restoredCount += 1;
        toCache.push(
          toSeloRecord({
            id: String(data.id),
            legacy_id: data.legacy_id ? String(data.legacy_id) : null,
            area_id: data.area_id ? String(data.area_id) : null,
            numero_selo: String(data.numero_selo || item.numeroSelo),
            localizacao: String(data.localizacao || item.localizacao),
            poligonal: String(data.poligonal || item.poligonal),
            data_inicio: String(data.data_inicio || item.restored.data_inicio),
            data_fim: data.data_fim ? String(data.data_fim) : null,
            status: data.status === "finalizado" ? "finalizado" : "em_andamento",
            pendencia: String(data.pendencia || ""),
            laudo_pdf_url: data.laudo_pdf_url ? String(data.laudo_pdf_url) : item.restored.laudo_pdf_url,
            deleted_at: null,
            version: typeof data.version === "number" ? data.version : 1,
            updated_at: data.updated_at ? String(data.updated_at) : undefined,
          }),
        );
      }
    } else {
      const { data: matchedArea } = await supabase
        .from("areas")
        .select("id")
        .eq("nome_normalizado", normalizeArea(item.localizacao))
        .maybeSingle();

      const insertPayload: Record<string, unknown> = {
        id: item.targetSeloId,
        area_id: matchedArea?.id ?? null,
        numero_selo: item.restored.numero_selo,
        localizacao: item.restored.localizacao,
        poligonal: item.restored.poligonal,
        ...baseUpdate,
        deleted_at: null,
      };

      let { data, error } = await supabase
        .from("selos")
        .upsert(insertPayload, { onConflict: "id" })
        .select("*")
        .single();

      if (error && /laudo_pdf_url/i.test(error.message)) {
        const { laudo_pdf_url: _drop, ...withoutPdf } = insertPayload;
        const retry = await supabase
          .from("selos")
          .upsert(withoutPdf, { onConflict: "id" })
          .select("*")
          .single();
        data = retry.data;
        error = retry.error;
      }

      if (error) {
        failedCount += 1;
        errors.push(`Selo ${item.numeroSelo} (${item.localizacao}): ${error.message}`);
      } else if (data) {
        insertedCount += 1;
        toCache.push(
          toSeloRecord({
            id: String(data.id),
            legacy_id: data.legacy_id ? String(data.legacy_id) : null,
            area_id: data.area_id ? String(data.area_id) : null,
            numero_selo: String(data.numero_selo || item.numeroSelo),
            localizacao: String(data.localizacao || item.localizacao),
            poligonal: String(data.poligonal || item.poligonal),
            data_inicio: String(data.data_inicio || item.restored.data_inicio),
            data_fim: data.data_fim ? String(data.data_fim) : null,
            status: data.status === "finalizado" ? "finalizado" : "em_andamento",
            pendencia: String(data.pendencia || ""),
            laudo_pdf_url: data.laudo_pdf_url ? String(data.laudo_pdf_url) : item.restored.laudo_pdf_url,
            deleted_at: null,
            version: typeof data.version === "number" ? data.version : 1,
            updated_at: data.updated_at ? String(data.updated_at) : undefined,
          }),
        );
      }
    }
  }

  if (toCache.length > 0) {
    await db.selos.bulkPut(toCache);
  }

  return {
    restoredCount,
    insertedCount,
    failedCount,
    errors,
  };
}
