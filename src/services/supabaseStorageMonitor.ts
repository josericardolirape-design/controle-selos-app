import type { SupabaseClient } from "@supabase/supabase-js";

export const SUPABASE_FREE_LIMIT_BYTES = 500 * 1024 * 1024; // 500 MB
export const SUPABASE_FREE_LIMIT_MB = 500;
export const STORAGE_WARNING_PERCENT = 75;
export const STORAGE_CRITICAL_PERCENT = 90;
export const AVG_SERVICO_ROW_BYTES_WITH_INDEXES = 1200;

export type StorageCapacityStatus = "ok" | "atencao" | "critico";

export interface SupabaseTableCounts {
  servicos_selos: number;
  selos: number;
  visitorias: number;
  areas: number;
  poligonais: number;
  sync_operacoes_log: number;
}

export interface SupabaseStorageSnapshot {
  usedBytes: number;
  usedMb: number;
  limitBytes: number;
  limitMb: number;
  percentUsed: number;
  status: StorageCapacityStatus;
  source: "exact_rpc" | "estimated_counts";
  counts: SupabaseTableCounts;
  servicosBytes: number;
  estimatedRemainingServicosRows: number;
  checkedAt: string;
}

export function evaluateStorageCapacity(
  usedBytes: number,
  limitBytes = SUPABASE_FREE_LIMIT_BYTES,
): {
  usedMb: number;
  limitMb: number;
  percentUsed: number;
  status: StorageCapacityStatus;
  estimatedRemainingServicosRows: number;
} {
  const safeUsed = Math.max(0, Number.isFinite(usedBytes) ? usedBytes : 0);
  const safeLimit = Math.max(1, Number.isFinite(limitBytes) ? limitBytes : SUPABASE_FREE_LIMIT_BYTES);
  const usedMb = Math.round((safeUsed / (1024 * 1024)) * 100) / 100;
  const limitMb = Math.round((safeLimit / (1024 * 1024)) * 100) / 100;
  const percentUsed = Math.round((safeUsed / safeLimit) * 1000) / 10;

  let status: StorageCapacityStatus = "ok";
  if (percentUsed >= STORAGE_CRITICAL_PERCENT) {
    status = "critico";
  } else if (percentUsed >= STORAGE_WARNING_PERCENT) {
    status = "atencao";
  }

  const remainingBytes = Math.max(0, safeLimit - safeUsed);
  const estimatedRemainingServicosRows = Math.floor(
    remainingBytes / AVG_SERVICO_ROW_BYTES_WITH_INDEXES,
  );

  return {
    usedMb,
    limitMb,
    percentUsed,
    status,
    estimatedRemainingServicosRows,
  };
}

export function estimateAdditionalServicosBytes(rowCount: number): number {
  return Math.max(0, Math.round(rowCount)) * AVG_SERVICO_ROW_BYTES_WITH_INDEXES;
}

async function fetchTableCount(
  supabase: SupabaseClient,
  table: string,
  filterDeleted = false,
): Promise<number> {
  let query = supabase.from(table).select("*", { count: "exact", head: true });
  if (filterDeleted) {
    query = query.is("deleted_at", null);
  }
  const { count, error } = await query;
  if (error) return 0;
  return Number(count ?? 0);
}

export async function fetchSupabaseStorageCapacity(
  supabase: SupabaseClient,
): Promise<SupabaseStorageSnapshot> {
  try {
    const { data, error } = await supabase.rpc("get_supabase_storage_status");
    if (!error && data && typeof data === "object") {
      const payload = data as {
        db_bytes?: number;
        limit_bytes?: number;
        tables?: Record<string, { bytes?: number; count?: number }>;
      };
      const usedBytes = Number(payload.db_bytes ?? 0);
      const limitBytes = Number(payload.limit_bytes ?? SUPABASE_FREE_LIMIT_BYTES);
      const tables = payload.tables || {};
      const counts: SupabaseTableCounts = {
        servicos_selos: Number(tables.servicos_selos?.count ?? 0),
        selos: Number(tables.selos?.count ?? 0),
        visitorias: Number(tables.visitorias?.count ?? 0),
        areas: Number(tables.areas?.count ?? 0),
        poligonais: Number(tables.poligonais?.count ?? 0),
        sync_operacoes_log: Number(tables.sync_operacoes_log?.count ?? 0),
      };
      const evalRes = evaluateStorageCapacity(usedBytes, limitBytes);
      return {
        usedBytes,
        usedMb: evalRes.usedMb,
        limitBytes,
        limitMb: evalRes.limitMb,
        percentUsed: evalRes.percentUsed,
        status: evalRes.status,
        source: "exact_rpc",
        counts,
        servicosBytes: Number(tables.servicos_selos?.bytes ?? 0),
        estimatedRemainingServicosRows: evalRes.estimatedRemainingServicosRows,
        checkedAt: new Date().toISOString(),
      };
    }
  } catch {
    // Fallback para contagem por tabela se a RPC ainda não foi aplicada no Supabase
  }

  const [servicosCount, selosCount, visitoriasCount, areasCount, poligonaisCount, syncLogCount] =
    await Promise.all([
      fetchTableCount(supabase, "servicos_selos", false),
      fetchTableCount(supabase, "selos", true),
      fetchTableCount(supabase, "visitorias", true),
      fetchTableCount(supabase, "areas", false),
      fetchTableCount(supabase, "poligonais", false),
      fetchTableCount(supabase, "sync_operacoes_log", false),
    ]);

  const servicosBytes = servicosCount * AVG_SERVICO_ROW_BYTES_WITH_INDEXES;
  const baseSystemOverheadBytes = 16 * 1024 * 1024; // ~16 MB base Postgres/Auth/Extensões
  const estimatedUsedBytes =
    baseSystemOverheadBytes +
    servicosBytes +
    selosCount * 550 +
    visitoriasCount * 420 +
    areasCount * 350 +
    poligonaisCount * 350 +
    syncLogCount * 850;

  const evalRes = evaluateStorageCapacity(estimatedUsedBytes, SUPABASE_FREE_LIMIT_BYTES);

  return {
    usedBytes: estimatedUsedBytes,
    usedMb: evalRes.usedMb,
    limitBytes: SUPABASE_FREE_LIMIT_BYTES,
    limitMb: evalRes.limitMb,
    percentUsed: evalRes.percentUsed,
    status: evalRes.status,
    source: "estimated_counts",
    counts: {
      servicos_selos: servicosCount,
      selos: selosCount,
      visitorias: visitoriasCount,
      areas: areasCount,
      poligonais: poligonaisCount,
      sync_operacoes_log: syncLogCount,
    },
    servicosBytes,
    estimatedRemainingServicosRows: evalRes.estimatedRemainingServicosRows,
    checkedAt: new Date().toISOString(),
  };
}
