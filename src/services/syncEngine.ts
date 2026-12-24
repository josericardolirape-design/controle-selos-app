import type { SupabaseClient } from "@supabase/supabase-js";
import {
  type AreaRecord,
  type ChecklistDexieDB,
  type PoligonalRecord,
  type SeloRecord,
  type ServicoSeloRecord,
  type VistoriaRecord,
  generateUuid,
  getMetaValue,
  setMetaValue,
  toAreaRecord,
  toPoligonalRecord,
  toSeloRecord,
  toServicoSeloRecord,
  toVistoriaRecord,
} from "../db/dexieDb";
import {
  GasApiError,
  createCadastroSheetRow,
  createSeloSheetRow,
  createServicoSeloRow,
  createVistoriaSheetRow,
  deleteSeloSheetRow,
  editCadastroSheetRow,
  isValidGasUrl,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
  updateSeloSheetRow,
  updateServicoSeloRow,
} from "./checklistClient";
import type {
  AreaItem,
  QueuedOpType,
  SeloItem,
  ServicoSeloItem,
  SyncEntityType,
  SyncOutboxItem,
  SyncStatusState,
} from "../types/checklist";
import { formatCanonicalSealNumber } from "../utils/sealCanonical";
import {
  BUDGET_CEILING_CONFIG_KEY,
  flushPendingBudgetCeilingToSupabase,
  getPendingBudgetCeiling,
  parseBudgetCeilingValue,
  setUniversalBudgetCeiling,
} from "../utils/budgetCeiling";
import {
  REGION_MAPS_CONFIG_KEY,
  REGION_MAPS_DIRTY_META_KEY,
  flushPendingRegionMapsToSupabase,
  parseRegionMapsJson,
} from "./regionMaps";

export interface SyncRpcResponse {
  ok: boolean;
  status: "applied" | "conflict";
  deduplicated?: boolean;
  message?: string;
  entity_type?: string;
  entity_id?: string;
  version?: number;
  server_version?: number | null;
  server_record?: Record<string, unknown> | null;
  area?: Record<string, unknown>;
  poligonal?: Record<string, unknown>;
  selo?: Record<string, unknown>;
  vistoria?: Record<string, unknown>;
  servico_selo?: Record<string, unknown>;
}

export interface RemotePullPayload {
  areas: AreaItem[];
  poligonais: Array<{
    id: string;
    area_id: string;
    localizacao: string;
    poligonal: string;
    qtd_selos_previstos?: number | null;
    version?: number;
    legacy_id?: string | null;
    updated_at?: string;
  }>;
  selos: SeloItem[];
  visitorias: Array<{
    id: string;
    area_id?: string | null;
    localizacao: string;
    poligonal: string;
    efetivo: number;
    data_visitoria: string;
    deleted_at?: string | null;
    version?: number;
    legacy_id?: string | null;
    updated_at?: string;
  }>;
  servicos_selos: ServicoSeloItem[];
  servicosIncremental?: boolean;
  servicosMaxUpdatedAt?: string | null;
  gas_webapp_url?: string | null;
  regiao_mapas_json?: string | null;
}

export interface RemotePullOptions {
  servicosUpdatedAfter?: string | null;
}

export interface SyncTransport {
  applyOperation(params: {
    client_op_id: string;
    op_type: QueuedOpType;
    expected_version: number | null;
    force_overwrite: boolean;
    payload: Record<string, unknown>;
  }): Promise<SyncRpcResponse>;
  pullAll(options?: RemotePullOptions): Promise<RemotePullPayload>;
  flushPendingConfig?(targetDb: ChecklistDexieDB): Promise<void>;
  updateServicoLegacyRowNumber?(id: string, rowNumber: number): Promise<void>;
  updateSeloLegacyId?(id: string, legacyId: string): Promise<void>;
}

export function mapServerServicoSeloRow(raw: Record<string, unknown>): ServicoSeloItem {
  const rowNumber = Number(raw.legacy_row_number ?? raw.row_number ?? 0) || 0;
  const adicao = raw.adicao !== null && raw.adicao !== undefined ? Number(raw.adicao) : 0;
  const supressao =
    raw.supressao !== null && raw.supressao !== undefined ? Number(raw.supressao) : 0;
  return {
    id: String(raw.id || ""),
    selo_id: raw.selo_id ? String(raw.selo_id) : null,
    rowNumber,
    colunaG: String(raw.coluna_g || ""),
    poligonalTratada: String(raw.poligonal_tratada || ""),
    localizacaoTratada: String(raw.localizacao_tratada || ""),
    proprietario: String(raw.proprietario || ""),
    proprietarioColuna: String(raw.proprietario_coluna || ""),
    colunaI: String(raw.coluna_i || ""),
    colunaJ: String(raw.coluna_j || ""),
    seloConcatenado: String(raw.selo_concatenado || ""),
    chaveConcatenada: String(raw.chave_concatenada || ""),
    colM: {
      coluna: "M",
      titulo: String(raw.col_m_titulo || "Tipo de serviço"),
      valor: String(raw.col_m_valor || ""),
      valorFormatado: String(raw.col_m_valor || ""),
    },
    colO: {
      coluna: "O",
      titulo: String(raw.col_o_titulo || "Serviço"),
      valor: String(raw.col_o_valor || ""),
      valorFormatado: String(raw.col_o_valor || ""),
    },
    colP: {
      coluna: "P",
      titulo: String(raw.col_p_titulo || "Qtd"),
      valor: String(raw.col_p_valor || ""),
      valorFormatado: String(raw.col_p_valor || ""),
    },
    colQ: {
      coluna: "Q",
      titulo: String(raw.col_q_titulo || "Total"),
      valor: String(raw.col_q_valor || ""),
      valorFormatado: String(raw.col_q_valor || ""),
    },
    colS: {
      coluna: "S",
      titulo: String(raw.col_s_titulo || "Valor total"),
      valor: String(raw.col_s_valor ?? raw.valor_original ?? ""),
      valorFormatado: String(raw.col_s_valor ?? raw.valor_original ?? ""),
    },
    valorOriginal:
      raw.valor_original !== null && raw.valor_original !== undefined && Number.isFinite(Number(raw.valor_original))
        ? Math.round(Number(raw.valor_original) * 100) / 100
        : parseMoneyValue(raw.col_s_valor),
    ...(raw.col_w_titulo !== undefined || raw.col_w_valor !== undefined || raw.valor_final !== undefined
      ? {
          colW: {
            coluna: "W",
            titulo: String(raw.col_w_titulo || "Valor final"),
            valor:
              raw.col_w_valor !== undefined && raw.col_w_valor !== null && String(raw.col_w_valor) !== ""
                ? String(raw.col_w_valor)
                : raw.valor_final !== null && raw.valor_final !== undefined
                  ? String(raw.valor_final)
                  : "",
            valorFormatado: String(raw.col_w_valor || ""),
          },
          valorFinal:
            raw.valor_final !== null &&
            raw.valor_final !== undefined &&
            Number.isFinite(Number(raw.valor_final))
              ? Math.round(Number(raw.valor_final) * 100) / 100
              : parseMoneyValue(raw.col_w_valor),
        }
      : {}),
    adicao,
    adicaoTitulo: String(raw.adicao_titulo || "Adição"),
    supressao,
    supressaoTitulo: String(raw.supressao_titulo || "Supressão"),
    dataRegistro: String(raw.data_registro || ""),
    logRegistro: String(raw.log_registro || ""),
    ...(raw.laudo !== undefined ? { laudo: raw.laudo ? String(raw.laudo) : null } : {}),
    ...(raw.item_numero !== undefined
      ? { itemNumero: raw.item_numero ? String(raw.item_numero) : null }
      : {}),
    ...(raw.codigo_sinapi !== undefined
      ? { codigoSinapi: raw.codigo_sinapi ? String(raw.codigo_sinapi) : null }
      : {}),
    ...(raw.preco_unitario !== undefined
      ? {
          precoUnitario:
            raw.preco_unitario !== null &&
            Number.isFinite(Number(raw.preco_unitario)) &&
            Number(raw.preco_unitario) > 0
              ? Math.round(Number(raw.preco_unitario) * 10000) / 10000
              : null,
        }
      : {}),
    ...(raw.import_hash !== undefined
      ? { importHash: raw.import_hash ? String(raw.import_hash) : null }
      : {}),
    version: typeof raw.version === "number" ? raw.version : 1,
    updated_at: raw.updated_at ? String(raw.updated_at) : undefined,
  };
}

export function createSupabaseSyncTransport(client: SupabaseClient): SyncTransport {
  return {
    async applyOperation(params) {
      const { data, error } = await client.rpc("sync_aplicar_operacao", {
        p_client_op_id: params.client_op_id,
        p_op_type: params.op_type,
        p_expected_version: params.expected_version,
        p_force_overwrite: params.force_overwrite,
        p_payload: params.payload,
      });
      if (error) {
        const err = new Error(error.message || "Falha ao sincronizar com Supabase.") as Error & {
          code?: string;
        };
        err.code = error.code;
        throw err;
      }
      const rpcRes = data as SyncRpcResponse;
      if (rpcRes.ok && rpcRes.status === "applied" && !rpcRes.deduplicated) {
        if (
          (params.op_type === "criar_cadastro" || params.op_type === "editar_cadastro") &&
          rpcRes.area &&
          rpcRes.area.id
        ) {
          const areaPatch: Record<string, string> = {};
          if (
            params.payload.link_localizacao !== undefined &&
            !("link_localizacao" in rpcRes.area)
          ) {
            areaPatch.link_localizacao = String(params.payload.link_localizacao || "").trim();
          }
          if (
            params.payload.rnl2_coluna_a !== undefined &&
            !("rnl2_coluna_a" in rpcRes.area)
          ) {
            areaPatch.rnl2_coluna_a = String(params.payload.rnl2_coluna_a || "").trim();
          }
          if (Object.keys(areaPatch).length > 0) {
            try {
              await client
                .from("areas")
                .update(areaPatch)
                .eq("id", String(rpcRes.area.id));
              Object.assign(rpcRes.area, areaPatch);
            } catch {
              // coluna opcional ainda pode não existir no schema remoto
            }
          }
        }
        if (
          (params.op_type === "criar_selo" || params.op_type === "atualizar_selo") &&
          params.payload.laudo_pdf_url !== undefined &&
          rpcRes.selo &&
          !("laudo_pdf_url" in rpcRes.selo) &&
          rpcRes.selo.id
        ) {
          try {
            const nextPdf = params.payload.laudo_pdf_url
              ? String(params.payload.laudo_pdf_url).trim()
              : null;
            await client
              .from("selos")
              .update({ laudo_pdf_url: nextPdf })
              .eq("id", String(rpcRes.selo.id));
            rpcRes.selo.laudo_pdf_url = nextPdf;
          } catch {
            // coluna laudo_pdf_url ainda pode não existir no schema remoto
          }
        }
      }
      return rpcRes;
    },

    async pullAll(options?: RemotePullOptions) {
      const fetchTable = async (table: string, selectCols: string) => {
        const rows: Record<string, unknown>[] = [];
        const pageSize = 1000;
        let from = 0;
        while (true) {
          const { data, error } = await client
            .from(table)
            .select(selectCols)
            .range(from, from + pageSize - 1);
          if (error) throw new Error(error.message);
          if (!data || data.length === 0) break;
          rows.push(...(data as unknown as Record<string, unknown>[]));
          if (data.length < pageSize) break;
          from += pageSize;
        }
        return rows;
      };

      const servicosUpdatedAfter =
        typeof options?.servicosUpdatedAfter === "string" &&
        options.servicosUpdatedAfter.trim().length > 0
          ? options.servicosUpdatedAfter.trim()
          : null;

      const fetchServicosIncremental = async (selectCols: string) => {
        const rows: Record<string, unknown>[] = [];
        const pageSize = 1000;
        let from = 0;
        while (true) {
          let query = client.from("servicos_selos").select(selectCols);
          if (servicosUpdatedAfter) {
            query = query.gte("updated_at", servicosUpdatedAfter);
          }
          const { data, error } = await query
            .order("updated_at", { ascending: true })
            .order("id", { ascending: true })
            .range(from, from + pageSize - 1);
          if (error) throw new Error(error.message);
          if (!data || data.length === 0) break;
          rows.push(...(data as unknown as Record<string, unknown>[]));
          if (data.length < pageSize) break;
          from += pageSize;
        }
        return rows;
      };

      const [areasRaw, polysRaw, selosRaw, visitoriasRaw, servicosRaw, appConfigMap] =
        await Promise.all([
          (async () => {
            try {
              return await fetchTable(
                "areas",
                "id, legacy_id, nome, construtora, link_localizacao, rnl2_coluna_a, version, updated_at",
              );
            } catch {
              try {
                return await fetchTable(
                  "areas",
                  "id, legacy_id, nome, construtora, link_localizacao, version, updated_at",
                );
              } catch {
                return await fetchTable(
                  "areas",
                  "id, legacy_id, nome, construtora, version, updated_at",
                );
              }
            }
          })(),
          (async () => {
            try {
              return await fetchTable(
                "poligonais",
                "id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at",
              );
            } catch {
              return await fetchTable(
                "poligonais",
                "id, legacy_id, area_id, localizacao, poligonal, version, updated_at",
              );
            }
          })(),
          (async () => {
            try {
              return await fetchTable(
                "selos",
                "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at",
              );
            } catch {
              return await fetchTable(
                "selos",
                "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, deleted_at, version, updated_at",
              );
            }
          })(),
          fetchTable(
            "visitorias",
            "id, legacy_id, area_id, localizacao, poligonal, efetivo, data_visitoria, deleted_at, version, updated_at",
          ),
          (async () => {
            try {
              return await fetchServicosIncremental(
                "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_s_titulo, col_s_valor, valor_original, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, laudo, item_numero, codigo_sinapi, preco_unitario, import_hash, version, updated_at",
              );
            } catch {
              try {
                return await fetchServicosIncremental(
                  "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, laudo, item_numero, codigo_sinapi, import_hash, version, updated_at",
                );
              } catch {
                try {
                  return await fetchServicosIncremental(
                    "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, laudo, item_numero, import_hash, version, updated_at",
                  );
                } catch {
                  try {
                    return await fetchServicosIncremental(
                      "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, version, updated_at",
                    );
                  } catch {
                    return await fetchServicosIncremental(
                      "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, version, updated_at",
                    );
                  }
                }
              }
            }
          })(),
          (async (): Promise<{
            gasUrl: string | null;
            regionMapsJson: string | null;
            budgetCeiling: number | null;
          }> => {
            try {
              const { data, error } = await client
                .from("configuracoes_app")
                .select("key, value")
                .in("key", [
                  "gas_webapp_url",
                  REGION_MAPS_CONFIG_KEY,
                  BUDGET_CEILING_CONFIG_KEY,
                ]);
              if (error || !Array.isArray(data)) {
                return { gasUrl: null, regionMapsJson: null, budgetCeiling: null };
              }
              let gasUrl: string | null = null;
              let regionMapsJson: string | null = null;
              let budgetCeiling: number | null = null;
              for (const row of data) {
                if (row.key === "gas_webapp_url" && row.value) {
                  gasUrl = String(row.value).trim() || null;
                } else if (row.key === REGION_MAPS_CONFIG_KEY && row.value !== undefined) {
                  regionMapsJson = row.value !== null ? String(row.value) : null;
                } else if (row.key === BUDGET_CEILING_CONFIG_KEY && row.value) {
                  budgetCeiling = parseBudgetCeilingValue(row.value);
                }
              }
              if (budgetCeiling !== null && getPendingBudgetCeiling() === null) {
                setUniversalBudgetCeiling(budgetCeiling);
              }
              return { gasUrl, regionMapsJson, budgetCeiling };
            } catch {
              return { gasUrl: null, regionMapsJson: null, budgetCeiling: null };
            }
          })(),
        ]);

      let servicosMaxUpdatedAt: string | null = servicosUpdatedAfter;
      for (const r of servicosRaw) {
        const u = r.updated_at ? String(r.updated_at) : null;
        if (u && (!servicosMaxUpdatedAt || u > servicosMaxUpdatedAt)) {
          servicosMaxUpdatedAt = u;
        }
      }

      return {
        areas: areasRaw.map((r) => ({
          id: String(r.id),
          legacy_id: r.legacy_id ? String(r.legacy_id) : null,
          nome: String(r.nome),
          construtora: String(r.construtora || "Sem construtora"),
          ...(typeof r.link_localizacao === "string"
            ? { link_localizacao: r.link_localizacao }
            : {}),
          ...(typeof r.rnl2_coluna_a === "string"
            ? { rnl2_coluna_a: r.rnl2_coluna_a }
            : {}),
          version: Number(r.version ?? 1),
          updated_at: String(r.updated_at || ""),
        })),
        poligonais: polysRaw.map((r) => ({
          id: String(r.id),
          legacy_id: r.legacy_id ? String(r.legacy_id) : null,
          area_id: String(r.area_id),
          localizacao: String(r.localizacao),
          poligonal: String(r.poligonal),
          qtd_selos_previstos:
            r.qtd_selos_previstos !== null &&
            r.qtd_selos_previstos !== undefined &&
            Number.isFinite(Number(r.qtd_selos_previstos))
              ? Number(r.qtd_selos_previstos)
              : null,
          version: Number(r.version ?? 1),
          updated_at: String(r.updated_at || ""),
        })),
        selos: selosRaw.map((r) => ({
          id: String(r.id),
          legacy_id: r.legacy_id ? String(r.legacy_id) : null,
          area_id: r.area_id ? String(r.area_id) : null,
          numero_selo: String(r.numero_selo),
          localizacao: String(r.localizacao),
          poligonal: String(r.poligonal),
          data_inicio: String(r.data_inicio),
          data_fim: r.data_fim ? String(r.data_fim) : null,
          status: r.status === "finalizado" ? "finalizado" : "em_andamento",
          pendencia: String(r.pendencia || ""),
          ...("laudo_pdf_url" in r
            ? { laudo_pdf_url: r.laudo_pdf_url ? String(r.laudo_pdf_url).trim() : null }
            : {}),
          deleted_at: r.deleted_at ? String(r.deleted_at) : null,
          version: Number(r.version ?? 1),
          updated_at: String(r.updated_at || ""),
        })),
        visitorias: visitoriasRaw.map((r) => ({
          id: String(r.id),
          legacy_id: r.legacy_id ? String(r.legacy_id) : null,
          area_id: r.area_id ? String(r.area_id) : null,
          localizacao: String(r.localizacao),
          poligonal: String(r.poligonal),
          efetivo: Number(r.efetivo),
          data_visitoria: String(r.data_visitoria),
          deleted_at: r.deleted_at ? String(r.deleted_at) : null,
          version: Number(r.version ?? 1),
          updated_at: String(r.updated_at || ""),
        })),
        servicos_selos: servicosRaw.map(mapServerServicoSeloRow),
        servicosIncremental: Boolean(servicosUpdatedAfter),
        servicosMaxUpdatedAt,
        gas_webapp_url: appConfigMap.gasUrl,
        regiao_mapas_json: appConfigMap.regionMapsJson,
      };
    },

    async flushPendingConfig(targetDb: ChecklistDexieDB) {
      try {
        await flushPendingBudgetCeilingToSupabase(client);
      } catch {
        // mantém teto pendente para tentar novamente no próximo sync
      }
      try {
        await flushPendingRegionMapsToSupabase({
          supabase: client,
          targetDb,
        });
      } catch {
        // mantém flag dirty para tentar novamente no próximo sync
      }
    },

    async updateServicoLegacyRowNumber(id: string, rowNumber: number) {
      if (!rowNumber || rowNumber <= 0) return;
      try {
        await client
          .from("servicos_selos")
          .update({ legacy_row_number: rowNumber })
          .eq("id", id)
          .is("legacy_row_number", null);
      } catch {
        // não bloqueia caso ocorra conflito de concorrência no link da linha
      }
    },

    async updateSeloLegacyId(id: string, legacyId: string) {
      const cleanLegacy = String(legacyId || "").trim();
      if (!id || !cleanLegacy) return;
      try {
        await client
          .from("selos")
          .update({ legacy_id: cleanLegacy })
          .eq("id", id)
          .is("legacy_id", null);
      } catch {
        // não bloqueia caso ocorra falha ao vincular legacy_id
      }
    },
  };
}

export async function saveSharedGasUrlToSupabase(
  client: SupabaseClient | null,
  gasUrl: string,
): Promise<void> {
  if (!client) return;
  const trimmed = gasUrl.trim();
  if (!isValidGasUrl(trimmed)) return;
  try {
    await client.from("configuracoes_app").upsert(
      {
        key: "gas_webapp_url",
        value: trimmed,
      },
      { onConflict: "key" },
    );
  } catch {
    // somente administrador possui RLS de escrita em configuracoes_app
  }
}

export type MirrorCreateServicoFn = typeof createServicoSeloRow;
export type MirrorUpdateServicoFn = typeof updateServicoSeloRow;
export type MirrorCreateSeloFn = typeof createSeloSheetRow;
export type MirrorUpdateSeloFn = typeof updateSeloSheetRow;
export type MirrorDeleteSeloFn = typeof deleteSeloSheetRow;
export type MirrorCreateVistoriaFn = typeof createVistoriaSheetRow;

export class OfflineFirstSyncEngine {
  private readonly targetDb: ChecklistDexieDB;
  private readonly getTransport: () => SyncTransport | null;
  private readonly isOnlineFn: () => boolean;
  private readonly getGasUrl?: () => string;
  private readonly onGasUrlPulled?: (url: string) => void;
  private readonly onMissingRemoteGasUrl?: () => void;
  private readonly mirrorCreateServicoFn: MirrorCreateServicoFn;
  private readonly mirrorUpdateServicoFn: MirrorUpdateServicoFn;
  private readonly mirrorCreateSeloFn: MirrorCreateSeloFn;
  private readonly mirrorUpdateSeloFn: MirrorUpdateSeloFn;
  private readonly mirrorDeleteSeloFn: MirrorDeleteSeloFn;
  private readonly mirrorCreateVistoriaFn: MirrorCreateVistoriaFn;
  private readonly listeners = new Set<() => void>();
  private isSyncing = false;
  private lastError: string | null = null;
  private lastSyncedAt: string | null = null;
  private sheetsMirrorWarning: string | null = null;
  private syncPromise: Promise<SyncStatusState> | null = null;

  constructor(options: {
    db: ChecklistDexieDB;
    getTransport: () => SyncTransport | null;
    isOnline?: () => boolean;
    getGasUrl?: () => string;
    onGasUrlPulled?: (url: string) => void;
    onMissingRemoteGasUrl?: () => void;
    mirrorCreateServicoToSheets?: MirrorCreateServicoFn;
    mirrorUpdateServicoToSheets?: MirrorUpdateServicoFn;
    mirrorCreateSeloToSheets?: MirrorCreateSeloFn;
    mirrorUpdateSeloToSheets?: MirrorUpdateSeloFn;
    mirrorDeleteSeloToSheets?: MirrorDeleteSeloFn;
    mirrorCreateVistoriaToSheets?: MirrorCreateVistoriaFn;
  }) {
    this.targetDb = options.db;
    this.getTransport = options.getTransport;
    this.isOnlineFn =
      options.isOnline ||
      (() => (typeof navigator !== "undefined" ? navigator.onLine : true));
    this.getGasUrl = options.getGasUrl;
    this.onGasUrlPulled = options.onGasUrlPulled;
    this.onMissingRemoteGasUrl = options.onMissingRemoteGasUrl;
    this.mirrorCreateServicoFn = options.mirrorCreateServicoToSheets || createServicoSeloRow;
    this.mirrorUpdateServicoFn = options.mirrorUpdateServicoToSheets || updateServicoSeloRow;
    this.mirrorCreateSeloFn = options.mirrorCreateSeloToSheets || createSeloSheetRow;
    this.mirrorUpdateSeloFn = options.mirrorUpdateSeloToSheets || updateSeloSheetRow;
    this.mirrorDeleteSeloFn = options.mirrorDeleteSeloToSheets || deleteSeloSheetRow;
    this.mirrorCreateVistoriaFn = options.mirrorCreateVistoriaToSheets || createVistoriaSheetRow;
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  private emit(): void {
    for (const listener of this.listeners) {
      listener();
    }
  }

  async getStatus(): Promise<SyncStatusState> {
    const queue = await this.targetDb.fila_operacoes.toArray();
    const pendingCount = queue.filter((q) => q.status === "pendente" || q.status === "enviando").length;
    const conflictCount = queue.filter((q) => q.status === "conflito").length;
    const errorCount = queue.filter((q) => q.status === "erro").length;

    if (!this.lastSyncedAt) {
      const meta = await this.targetDb.meta.get("last_synced_at");
      if (meta && typeof meta.value === "string") {
        this.lastSyncedAt = meta.value;
      }
    }

    return {
      online: this.isOnlineFn(),
      syncing: this.isSyncing,
      pendingCount,
      conflictCount,
      errorCount,
      lastSyncedAt: this.lastSyncedAt,
      lastError: this.lastError,
      sheetsMirrorWarning: this.sheetsMirrorWarning,
    };
  }

  async listOutbox(): Promise<SyncOutboxItem[]> {
    return this.targetDb.fila_operacoes.orderBy("created_at").toArray();
  }

  async enqueueOperation(input: {
    op_type: QueuedOpType;
    entity_type: SyncEntityType;
    entity_id: string;
    label: string;
    payload: Record<string, unknown>;
    expected_version: number | null;
    local_before?: Record<string, unknown> | null;
    client_op_id?: string;
  }): Promise<SyncOutboxItem> {
    const item: SyncOutboxItem = {
      client_op_id: input.client_op_id || generateUuid(),
      op_type: input.op_type,
      entity_type: input.entity_type,
      entity_id: input.entity_id,
      label: input.label,
      payload: input.payload,
      expected_version: input.expected_version,
      local_before: input.local_before ?? null,
      server_snapshot: null,
      server_version: null,
      attempts: 0,
      next_retry_at: 0,
      created_at: new Date().toISOString(),
      status: "pendente",
    };
    await this.targetDb.fila_operacoes.put(item);
    this.emit();
    return item;
  }

  async removeOutboxItem(clientOpId: string): Promise<void> {
    await this.targetDb.fila_operacoes.delete(clientOpId);
    this.emit();
  }

  async resolveConflictKeepServer(clientOpId: string): Promise<void> {
    const op = await this.targetDb.fila_operacoes.get(clientOpId);
    if (!op) return;

    const snap = op.server_snapshot;
    if (op.entity_type === "selo") {
      if (snap && !snap.deleted_at) {
        await this.targetDb.selos.put(
          toSeloRecord({
            id: String(snap.id),
            area_id: snap.area_id ? String(snap.area_id) : null,
            numero_selo: String(snap.numero_selo),
            localizacao: String(snap.localizacao),
            poligonal: String(snap.poligonal),
            data_inicio: String(snap.data_inicio),
            data_fim: snap.data_fim ? String(snap.data_fim) : null,
            status: snap.status === "finalizado" ? "finalizado" : "em_andamento",
            pendencia: String(snap.pendencia || ""),
            laudo_pdf_url: snap.laudo_pdf_url ? String(snap.laudo_pdf_url).trim() : null,
            version: Number(snap.version ?? op.server_version ?? 1),
            updated_at: String(snap.updated_at || new Date().toISOString()),
            _pending: false,
            _conflict: false,
          }),
        );
      } else {
        await this.targetDb.selos.delete(op.entity_id);
      }
    } else if (op.entity_type === "servico_selo" && snap) {
      await this.targetDb.servicos_selos.put(
        toServicoSeloRecord({
          ...mapServerServicoSeloRow(snap),
          _pending: false,
          _conflict: false,
        }),
      );
    } else if (op.entity_type === "area" && snap) {
      await this.targetDb.areas.put(
        toAreaRecord({
          id: String(snap.id),
          nome: String(snap.nome),
          construtora: String(snap.construtora || "Sem construtora"),
          link_localizacao: typeof snap.link_localizacao === "string" ? snap.link_localizacao : "",
          rnl2_coluna_a: typeof snap.rnl2_coluna_a === "string" ? snap.rnl2_coluna_a : "",
          version: Number(snap.version ?? 1),
          updated_at: String(snap.updated_at || new Date().toISOString()),
        }),
      );
    }

    await this.targetDb.fila_operacoes.delete(clientOpId);
    this.emit();
  }

  async resolveConflictApplyMine(clientOpId: string): Promise<SyncStatusState> {
    const op = await this.targetDb.fila_operacoes.get(clientOpId);
    if (!op) return this.getStatus();

    const updatedOp: SyncOutboxItem = {
      ...op,
      status: "pendente",
      expected_version: op.server_version ?? op.expected_version,
      payload: {
        ...op.payload,
        _forceOverwrite: true,
      },
      next_retry_at: 0,
      error_message: undefined,
      error_code: undefined,
    };
    await this.targetDb.fila_operacoes.put(updatedOp);
    this.emit();
    return this.syncNow({ skipPull: false, forceRetryAll: true });
  }

  private async reconcileServerEntity(op: SyncOutboxItem, res: SyncRpcResponse): Promise<void> {
    if (res.selo) {
      const s = res.selo;
      const existingLocalSelo = await this.targetDb.selos.get(String(s.id));
      const nextPdfUrl =
        "laudo_pdf_url" in s
          ? s.laudo_pdf_url
            ? String(s.laudo_pdf_url).trim()
            : null
          : op.payload.laudo_pdf_url !== undefined
            ? op.payload.laudo_pdf_url
              ? String(op.payload.laudo_pdf_url).trim()
              : null
            : existingLocalSelo?.laudo_pdf_url ?? null;
      await this.targetDb.selos.put(
        toSeloRecord({
          id: String(s.id),
          legacy_id:
            "legacy_id" in s
              ? s.legacy_id
                ? String(s.legacy_id)
                : null
              : existingLocalSelo?.legacy_id ?? null,
          area_id: s.area_id ? String(s.area_id) : null,
          numero_selo: String(s.numero_selo),
          localizacao: String(s.localizacao),
          poligonal: String(s.poligonal),
          data_inicio: String(s.data_inicio),
          data_fim: s.data_fim ? String(s.data_fim) : null,
          status: s.status === "finalizado" ? "finalizado" : "em_andamento",
          pendencia: String(s.pendencia || ""),
          laudo_pdf_url: nextPdfUrl,
          deleted_at: s.deleted_at ? String(s.deleted_at) : null,
          version: Number(s.version ?? res.version ?? 1),
          updated_at: String(s.updated_at || new Date().toISOString()),
          _pending: false,
          _conflict: false,
        }),
      );
    }
    if (res.area) {
      const a = res.area;
      const existingLocalArea = await this.targetDb.areas.get(String(a.id));
      const nextLink =
        "link_localizacao" in a
          ? typeof a.link_localizacao === "string"
            ? a.link_localizacao
            : ""
          : op.payload.link_localizacao !== undefined
            ? String(op.payload.link_localizacao || "").trim()
            : existingLocalArea?.link_localizacao ?? "";
      const nextColunaA =
        "rnl2_coluna_a" in a
          ? typeof a.rnl2_coluna_a === "string"
            ? a.rnl2_coluna_a
            : ""
          : op.payload.rnl2_coluna_a !== undefined
            ? String(op.payload.rnl2_coluna_a || "").trim()
            : existingLocalArea?.rnl2_coluna_a ?? "";
      await this.targetDb.areas.put(
        toAreaRecord({
          id: String(a.id),
          nome: String(a.nome),
          construtora: String(a.construtora || "Sem construtora"),
          link_localizacao: nextLink,
          rnl2_coluna_a: nextColunaA,
          version: Number(a.version ?? res.version ?? 1),
          updated_at: String(a.updated_at || new Date().toISOString()),
        }),
      );
    }
    if (res.poligonal) {
      const p = res.poligonal;
      await this.targetDb.poligonais.put(
        toPoligonalRecord({
          id: String(p.id),
          area_id: String(p.area_id),
          localizacao: String(p.localizacao),
          poligonal: String(p.poligonal),
          qtd_selos_previstos:
            p.qtd_selos_previstos !== null &&
            p.qtd_selos_previstos !== undefined &&
            Number.isFinite(Number(p.qtd_selos_previstos))
              ? Number(p.qtd_selos_previstos)
              : null,
          version: Number(p.version ?? 1),
          updated_at: String(p.updated_at || new Date().toISOString()),
        }),
      );
    }
    if (res.vistoria) {
      const v = res.vistoria;
      await this.targetDb.visitorias.put(
        toVistoriaRecord({
          id: String(v.id),
          area_id: v.area_id ? String(v.area_id) : null,
          localizacao: String(v.localizacao),
          poligonal: String(v.poligonal),
          efetivo: Number(v.efetivo),
          data_visitoria: String(v.data_visitoria),
          version: Number(v.version ?? 1),
          updated_at: String(v.updated_at || new Date().toISOString()),
          _pending: false,
        }),
      );
    }
    if (res.servico_selo) {
      await this.targetDb.servicos_selos.put(
        toServicoSeloRecord({
          ...mapServerServicoSeloRow(res.servico_selo),
          _pending: false,
          _conflict: false,
        }),
      );
    }
    if (op.op_type === "excluir_selo") {
      await this.targetDb.selos.delete(op.entity_id);
    }
  }

  async applyPulledData(payload: RemotePullPayload): Promise<void> {
    const remainingOps = await this.targetDb.fila_operacoes.toArray();
    const protectedEntityIds = new Set(
      remainingOps.filter((op) => !op.supabase_applied).map((op) => op.entity_id),
    );

    await this.targetDb.transaction(
      "rw",
      [
        this.targetDb.areas,
        this.targetDb.poligonais,
        this.targetDb.selos,
        this.targetDb.visitorias,
        this.targetDb.servicos_selos,
        this.targetDb.meta,
      ],
      async () => {
        // Areas (preserva link_localizacao e rnl2_coluna_a locais caso colunas ainda não existam no servidor)
        const existingLocalAreas = await this.targetDb.areas.toArray();
        const existingLinkByAreaId = new Map<string, string>();
        const existingColunaAByAreaId = new Map<string, string>();
        for (const a of existingLocalAreas) {
          if (a.link_localizacao) existingLinkByAreaId.set(a.id, a.link_localizacao);
          if (a.rnl2_coluna_a) existingColunaAByAreaId.set(a.id, a.rnl2_coluna_a);
        }
        const areaRows: AreaRecord[] = payload.areas.map((a) =>
          toAreaRecord({
            ...a,
            link_localizacao:
              a.link_localizacao !== undefined
                ? a.link_localizacao
                : existingLinkByAreaId.get(a.id) ?? "",
            rnl2_coluna_a:
              a.rnl2_coluna_a !== undefined
                ? a.rnl2_coluna_a
                : existingColunaAByAreaId.get(a.id) ?? "",
          }),
        );
        const existingPendingAreas = existingLocalAreas.filter((a) => protectedEntityIds.has(a.id));
        await this.targetDb.areas.clear();
        if (areaRows.length > 0) await this.targetDb.areas.bulkPut(areaRows);
        if (existingPendingAreas.length > 0) {
          await this.targetDb.areas.bulkPut(existingPendingAreas);
        }

        // Poligonais
        const polyRows: PoligonalRecord[] = payload.poligonais.map(toPoligonalRecord);
        await this.targetDb.poligonais.clear();
        if (polyRows.length > 0) await this.targetDb.poligonais.bulkPut(polyRows);

        // Selos (preserva alterações pendentes/conflitantes e laudo_pdf_url caso servidor ainda não tenha coluna)
        const existingLocalSelos = await this.targetDb.selos.toArray();
        const existingPdfBySeloId = new Map<string, string | null>();
        for (const s of existingLocalSelos) {
          if (s.laudo_pdf_url) existingPdfBySeloId.set(s.id, s.laudo_pdf_url);
        }
        const pendingSelos = existingLocalSelos.filter(
          (s) => protectedEntityIds.has(s.id) || Boolean(s._pending) || Boolean(s._conflict),
        );
        const seloRows: SeloRecord[] = payload.selos
          .filter((s) => !s.deleted_at && !protectedEntityIds.has(s.id))
          .map((s) =>
            toSeloRecord({
              ...s,
              laudo_pdf_url:
                s.laudo_pdf_url !== undefined
                  ? s.laudo_pdf_url
                  : existingPdfBySeloId.get(s.id) ?? null,
              _pending: false,
              _conflict: false,
            }),
          );
        await this.targetDb.selos.clear();
        if (seloRows.length > 0) await this.targetDb.selos.bulkPut(seloRows);
        if (pendingSelos.length > 0) await this.targetDb.selos.bulkPut(pendingSelos);

        // Visitorias
        const pendingVisitorias = await this.targetDb.visitorias
          .filter((v) => protectedEntityIds.has(v.id) || Boolean(v._pending))
          .toArray();
        const vistRows: VistoriaRecord[] = payload.visitorias
          .filter((v) => !v.deleted_at && !protectedEntityIds.has(v.id))
          .map((v) => toVistoriaRecord({ ...v, _pending: false }));
        await this.targetDb.visitorias.clear();
        if (vistRows.length > 0) await this.targetDb.visitorias.bulkPut(vistRows);
        if (pendingVisitorias.length > 0) await this.targetDb.visitorias.bulkPut(pendingVisitorias);

        // Serviços Selos (incremental sem apagar toda a tabela local quando servicosIncremental=true)
        type LocalEnrichment = {
          colW?: ServicoSeloItem["colW"];
          valorFinal?: number | null;
          precoUnitario?: number | null;
          localizacaoTratada?: string;
          poligonalTratada?: string;
          colunaG?: string;
          proprietario?: string;
          selo_id?: string | null;
          _pending?: boolean;
          _conflict?: boolean;
        };
        const existingMetaById = new Map<string, LocalEnrichment>();
        const existingMetaByRow = new Map<number, LocalEnrichment>();
        const incrementalMode = Boolean(payload.servicosIncremental);

        const buildEnrichment = (locItem: ServicoSeloRecord): LocalEnrichment | null => {
          const hasW =
            (typeof locItem.valorFinal === "number" && Number.isFinite(locItem.valorFinal)) ||
            Boolean(locItem.colW?.valorFormatado && locItem.colW.valorFormatado !== "—");
          const hasPrecoUnit =
            typeof locItem.precoUnitario === "number" &&
            Number.isFinite(locItem.precoUnitario) &&
            locItem.precoUnitario > 0;
          const enrichment: LocalEnrichment = {
            ...(hasW ? { colW: locItem.colW, valorFinal: locItem.valorFinal } : {}),
            ...(hasPrecoUnit ? { precoUnitario: locItem.precoUnitario } : {}),
            ...(locItem.localizacaoTratada ? { localizacaoTratada: locItem.localizacaoTratada } : {}),
            ...(locItem.poligonalTratada ? { poligonalTratada: locItem.poligonalTratada } : {}),
            ...(locItem.colunaG ? { colunaG: locItem.colunaG } : {}),
            ...(locItem.proprietario ? { proprietario: locItem.proprietario } : {}),
            ...(locItem.selo_id ? { selo_id: locItem.selo_id } : {}),
            ...(locItem._pending ? { _pending: true } : {}),
            ...(locItem._conflict ? { _conflict: true } : {}),
          };
          return Object.keys(enrichment).length > 0 ? enrichment : null;
        };

        if (incrementalMode) {
          if (payload.servicos_selos.length > 0) {
            const incomingIds = payload.servicos_selos
              .map((s) => s.id)
              .filter((id): id is string => Boolean(id));
            const existingSubset =
              incomingIds.length > 0
                ? await this.targetDb.servicos_selos.bulkGet(incomingIds)
                : [];
            for (const locItem of existingSubset) {
              if (!locItem) continue;
              const enrichment = buildEnrichment(locItem);
              if (!enrichment) continue;
              if (locItem.id) existingMetaById.set(locItem.id, enrichment);
              if (locItem.rowNumber > 0) existingMetaByRow.set(locItem.rowNumber, enrichment);
            }
          }
        } else {
          const existingLocalServicos = await this.targetDb.servicos_selos.toArray();
          for (const locItem of existingLocalServicos) {
            const enrichment = buildEnrichment(locItem);
            if (!enrichment) continue;
            if (locItem.id) existingMetaById.set(locItem.id, enrichment);
            if (locItem.rowNumber > 0) existingMetaByRow.set(locItem.rowNumber, enrichment);
          }
        }

        const servRows: ServicoSeloRecord[] = payload.servicos_selos
          .filter((s) => {
            if (!s.id || protectedEntityIds.has(s.id)) return false;
            const localMeta = existingMetaById.get(s.id);
            if (localMeta?._pending || localMeta?._conflict) return false;
            return true;
          })
          .map((s) => {
            const remoteHasW =
              (typeof s.valorFinal === "number" && Number.isFinite(s.valorFinal)) ||
              Boolean(s.colW?.valorFormatado && s.colW.valorFormatado !== "—");
            const fallbackMeta =
              (s.id ? existingMetaById.get(s.id) : undefined) ||
              (s.rowNumber > 0 ? existingMetaByRow.get(s.rowNumber) : undefined);
            return toServicoSeloRecord({
              ...s,
              ...(fallbackMeta && !remoteHasW && fallbackMeta.valorFinal !== undefined
                ? { colW: fallbackMeta.colW, valorFinal: fallbackMeta.valorFinal }
                : {}),
              ...(s.precoUnitario === undefined && fallbackMeta?.precoUnitario !== undefined
                ? { precoUnitario: fallbackMeta.precoUnitario }
                : {}),
              localizacaoTratada: s.localizacaoTratada || fallbackMeta?.localizacaoTratada || "",
              poligonalTratada: s.poligonalTratada || fallbackMeta?.poligonalTratada || "",
              colunaG: s.colunaG || fallbackMeta?.colunaG || "",
              proprietario: s.proprietario || fallbackMeta?.proprietario || "",
              selo_id: s.selo_id || fallbackMeta?.selo_id || null,
              _pending: false,
              _conflict: false,
            });
          });

        if (incrementalMode) {
          if (servRows.length > 0) await this.targetDb.servicos_selos.bulkPut(servRows);
        } else {
          const pendingServicos = await this.targetDb.servicos_selos
            .filter((s) => protectedEntityIds.has(s.id) || Boolean(s._pending) || Boolean(s._conflict))
            .toArray();
          await this.targetDb.servicos_selos.clear();
          if (servRows.length > 0) await this.targetDb.servicos_selos.bulkPut(servRows);
          if (pendingServicos.length > 0) await this.targetDb.servicos_selos.bulkPut(pendingServicos);
        }

        const nextServicosCursor =
          payload.servicosMaxUpdatedAt ||
          payload.servicos_selos.reduce<string | null>((max, s) => {
            const u = s.updated_at ? String(s.updated_at) : null;
            return u && (!max || u > max) ? u : max;
          }, null);
        if (nextServicosCursor) {
          await setMetaValue(this.targetDb, "servicos_last_pulled_at", nextServicosCursor);
        }

        if (payload.regiao_mapas_json !== undefined && payload.regiao_mapas_json !== null) {
          const hasPendingMaps = await getMetaValue<boolean>(
            this.targetDb,
            REGION_MAPS_DIRTY_META_KEY,
          );
          if (!hasPendingMaps) {
            await setMetaValue(
              this.targetDb,
              REGION_MAPS_CONFIG_KEY,
              parseRegionMapsJson(payload.regiao_mapas_json),
            );
          }
        }

        const nowIso = new Date().toISOString();
        this.lastSyncedAt = nowIso;
        await setMetaValue(this.targetDb, "last_synced_at", nowIso);
      },
    );
  }

  async syncNow(
    options: { skipPull?: boolean; forceRetryAll?: boolean; forceFullServicosPull?: boolean } = {},
  ): Promise<SyncStatusState> {
    if (this.syncPromise) return this.syncPromise;

    this.syncPromise = this.runSyncInternal(options).finally(() => {
      this.syncPromise = null;
    });
    return this.syncPromise;
  }

  private async runSyncInternal(options: {
    skipPull?: boolean;
    forceRetryAll?: boolean;
    forceFullServicosPull?: boolean;
  }): Promise<SyncStatusState> {
    const transport = this.getTransport();
    if (!this.isOnlineFn() || !transport) {
      this.emit();
      return this.getStatus();
    }

    this.isSyncing = true;
    this.lastError = null;
    this.sheetsMirrorWarning = null;
    this.emit();

    try {
      await transport.flushPendingConfig?.(this.targetDb);
      const nowMs = Date.now();
      const allOps = await this.targetDb.fila_operacoes.orderBy("created_at").toArray();
      const eligibleOps = allOps.filter((op) => {
        if (op.status === "conflito") return false;
        if (options.forceRetryAll) return true;
        if (op.status === "erro" && op.next_retry_at > nowMs) return false;
        return op.status === "pendente" || op.status === "erro" || op.status === "enviando";
      });

      for (const op of eligibleOps) {
        const forceOverwrite = Boolean(op.payload._forceOverwrite);
        const cleanPayload = { ...op.payload };
        delete cleanPayload._forceOverwrite;

        await this.targetDb.fila_operacoes.update(op.client_op_id, {
          status: "enviando",
          attempts: op.attempts + 1,
        });
        this.emit();

        try {
          if (op.supabase_applied) {
            const snapshot = (op.mirror_snapshot || {}) as Record<string, unknown>;
            const resumedRes: SyncRpcResponse = {
              ok: true,
              status: "applied",
              deduplicated: false,
              entity_type: snapshot.entity_type ? String(snapshot.entity_type) : undefined,
              entity_id: snapshot.entity_id ? String(snapshot.entity_id) : op.entity_id,
              version: typeof snapshot.version === "number" ? snapshot.version : undefined,
              selo: (snapshot.selo as Record<string, unknown> | undefined) ?? undefined,
              vistoria: (snapshot.vistoria as Record<string, unknown> | undefined) ?? undefined,
              servico_selo:
                (snapshot.servico_selo as Record<string, unknown> | undefined) ?? undefined,
            };
            const mirrorRes = await this.mirrorServicoToGoogleSheets(op, resumedRes, transport);
            if (mirrorRes.ok) {
              await this.targetDb.fila_operacoes.delete(op.client_op_id);
            } else {
              const backoffMs = Math.min(300_000, 3_000 * Math.pow(2, op.attempts));
              await this.targetDb.fila_operacoes.update(op.client_op_id, {
                status: "erro",
                next_retry_at: Date.now() + backoffMs,
                error_message:
                  mirrorRes.message ||
                  "Gravado no Supabase, mas o espelhamento no Google Sheets falhou.",
                error_code: mirrorRes.code || "sheets_mirror_failed",
              });
            }
            continue;
          }

          const res = await transport.applyOperation({
            client_op_id: op.client_op_id,
            op_type: op.op_type,
            expected_version: op.expected_version,
            force_overwrite: forceOverwrite,
            payload: cleanPayload,
          });

          if (!res.ok && res.status === "conflict") {
            await this.targetDb.fila_operacoes.update(op.client_op_id, {
              status: "conflito",
              server_snapshot: res.server_record ?? null,
              server_version: res.server_version ?? null,
              error_message: res.message || "Conflito detectado com alterações no servidor.",
              error_code: "version_conflict",
            });
            if (op.entity_type === "selo") {
              await this.targetDb.selos.update(op.entity_id, { _conflict: true, _pending: false });
            } else if (op.entity_type === "servico_selo") {
              await this.targetDb.servicos_selos.update(op.entity_id, {
                _conflict: true,
                _pending: false,
              });
            }
          } else {
            await this.reconcileServerEntity(op, res);
            const mirrorRes = await this.mirrorServicoToGoogleSheets(op, res, transport);
            if (mirrorRes.ok) {
              await this.targetDb.fila_operacoes.delete(op.client_op_id);
            } else {
              const backoffMs = Math.min(300_000, 3_000 * Math.pow(2, op.attempts));
              await this.targetDb.fila_operacoes.update(op.client_op_id, {
                supabase_applied: true,
                mirror_snapshot: {
                  entity_type: res.entity_type,
                  entity_id: res.entity_id,
                  version: res.version,
                  ...(res.selo ? { selo: res.selo } : {}),
                  ...(res.vistoria ? { vistoria: res.vistoria } : {}),
                  ...(res.servico_selo ? { servico_selo: res.servico_selo } : {}),
                },
                status: "erro",
                next_retry_at: Date.now() + backoffMs,
                error_message:
                  mirrorRes.message ||
                  "Gravado no Supabase, mas o espelhamento no Google Sheets falhou.",
                error_code: mirrorRes.code || "sheets_mirror_failed",
              });
            }
          }
        } catch (err) {
          const msg = err instanceof Error ? err.message : "Erro ao enviar operação.";
          const errCode = (err as { code?: string })?.code;
          const backoffMs = Math.min(300_000, 3_000 * Math.pow(2, op.attempts));
          await this.targetDb.fila_operacoes.update(op.client_op_id, {
            status: "erro",
            next_retry_at: Date.now() + backoffMs,
            error_message: msg,
            error_code: errCode,
          });
          this.lastError = msg;
        }
      }

      if (!options.skipPull) {
        const existingServicosCount = await this.targetDb.servicos_selos.count();
        const servicosCursor =
          !options.forceFullServicosPull && existingServicosCount > 0
            ? await getMetaValue<string>(this.targetDb, "servicos_last_pulled_at")
            : null;
        const pulled = await transport.pullAll({
          servicosUpdatedAfter: servicosCursor ?? null,
        });
        if (pulled.gas_webapp_url && isValidGasUrl(pulled.gas_webapp_url)) {
          this.onGasUrlPulled?.(pulled.gas_webapp_url);
        } else if (!pulled.gas_webapp_url) {
          this.onMissingRemoteGasUrl?.();
        }
        await this.applyPulledData(pulled);
      }
    } catch (err) {
      this.lastError = err instanceof Error ? err.message : "Falha na sincronização.";
    } finally {
      this.isSyncing = false;
      this.emit();
    }

    return this.getStatus();
  }

  private async ensureAreaInSheet(
    localizacao: string,
    poligonal: string,
    gasUrl: string,
  ): Promise<void> {
    const cleanLoc = localizacao.trim();
    const cleanPoly = poligonal.trim();
    if (!cleanLoc || !cleanPoly) return;
    const area = await this.targetDb.areas
      .where("nome_normalizado")
      .equals(normalizeArea(cleanLoc))
      .first();
    await createCadastroSheetRow(
      {
        localizacao: area?.nome || cleanLoc,
        poligonal: cleanPoly,
        construtora: area?.construtora || "Sem construtora",
      },
      gasUrl,
    );
  }

  private async mirrorServicoToGoogleSheets(
    op: SyncOutboxItem,
    res: SyncRpcResponse,
    transport: SyncTransport,
  ): Promise<{ ok: boolean; message?: string; code?: string }> {
    if (!res.ok || res.status !== "applied" || res.deduplicated || !this.getGasUrl) {
      return { ok: true };
    }

    const gasUrl = (this.getGasUrl() || "").trim();
    if (!gasUrl || !isValidGasUrl(gasUrl)) {
      const msg =
        "Gravado no Supabase, mas o link /exec do Google Sheets não está configurado ou é inválido para atualização automática.";
      this.sheetsMirrorWarning = msg;
      return { ok: false, message: msg, code: "gas_url_invalid" };
    }

    if (op.op_type === "criar_cadastro" || op.op_type === "editar_cadastro") {
      try {
        if (op.op_type === "criar_cadastro") {
          await createCadastroSheetRow(
            {
              localizacao: String(op.payload.localizacao || ""),
              poligonal: String(op.payload.poligonal || ""),
              construtora: String(op.payload.construtora || "Sem construtora"),
              qtd_selos_previstos:
                op.payload.qtd_selos_previstos !== undefined &&
                op.payload.qtd_selos_previstos !== null
                  ? Number(op.payload.qtd_selos_previstos)
                  : null,
            },
            gasUrl,
          );
        } else {
          await editCadastroSheetRow(
            {
              area_id: String(op.payload.area_id || ""),
              localizacao_original: String(op.payload.localizacao_original || ""),
              poligonal_original: String(op.payload.poligonal_original || ""),
              localizacao: String(op.payload.localizacao || ""),
              poligonal: String(op.payload.poligonal || ""),
              construtora: String(op.payload.construtora || "Sem construtora"),
              qtd_selos_previstos:
                op.payload.qtd_selos_previstos !== undefined &&
                op.payload.qtd_selos_previstos !== null
                  ? Number(op.payload.qtd_selos_previstos)
                  : null,
            },
            gasUrl,
          );
        }
        this.sheetsMirrorWarning = null;
        return { ok: true };
      } catch (mirrorErr) {
        const rawMsg =
          mirrorErr instanceof Error
            ? mirrorErr.message
            : "Não foi possível atualizar o cadastro no Google Sheets.";
        const msg = `Salvo no Supabase, mas o Google Sheets retornou: ${rawMsg}`;
        this.sheetsMirrorWarning = msg;
        return {
          ok: false,
          message: msg,
          code: mirrorErr instanceof GasApiError ? mirrorErr.code : "sheets_mirror_failed",
        };
      }
    }

    if (op.op_type === "registrar_vistoria") {
      const vistLoc = String(res.vistoria?.localizacao || op.payload.localizacao || "").trim();
      const vistPoly = String(res.vistoria?.poligonal || op.payload.poligonal || "").trim();
      const vistData = String(res.vistoria?.data_visitoria || op.payload.data_visitoria || "").trim();
      const vistEfetivo = Number(res.vistoria?.efetivo ?? op.payload.efetivo ?? 0);
      if (!vistLoc || !vistPoly || !vistData || !Number.isFinite(vistEfetivo) || vistEfetivo <= 0) {
        return { ok: true };
      }
      try {
        try {
          await this.mirrorCreateVistoriaFn(
            {
              localizacao: vistLoc,
              poligonal: vistPoly,
              data_visitoria: vistData,
              efetivo: Math.round(vistEfetivo),
            },
            gasUrl,
          );
        } catch (err) {
          if (err instanceof GasApiError && err.code === "area_nao_encontrada") {
            await this.ensureAreaInSheet(vistLoc, vistPoly, gasUrl);
            await this.mirrorCreateVistoriaFn(
              {
                localizacao: vistLoc,
                poligonal: vistPoly,
                data_visitoria: vistData,
                efetivo: Math.round(vistEfetivo),
              },
              gasUrl,
            );
          } else {
            throw err;
          }
        }
        this.sheetsMirrorWarning = null;
        return { ok: true };
      } catch (mirrorErr) {
        const rawMsg =
          mirrorErr instanceof Error
            ? mirrorErr.message
            : "Não foi possível espelhar a vistoria no Google Sheets.";
        const msg = `Salvo no Supabase, mas o Google Sheets retornou: ${rawMsg}`;
        this.sheetsMirrorWarning = msg;
        return {
          ok: false,
          message: msg,
          code: mirrorErr instanceof GasApiError ? mirrorErr.code : "sheets_mirror_failed",
        };
      }
    }

    if (op.op_type === "criar_selo" || op.op_type === "atualizar_selo") {
      const rawSelo = res.selo;
      const serverId = String(rawSelo?.id || op.entity_id);
      const localSelo = await this.targetDb.selos.get(serverId);
      const numeroSelo = String(rawSelo?.numero_selo || localSelo?.numero_selo || op.payload.numero_selo || "").trim();
      const localizacao = String(rawSelo?.localizacao || localSelo?.localizacao || op.payload.localizacao || "").trim();
      const poligonal = String(rawSelo?.poligonal || localSelo?.poligonal || op.payload.poligonal || "").trim();
      const dataInicio = String(rawSelo?.data_inicio || localSelo?.data_inicio || op.payload.data_inicio || "").trim();
      const dataFim =
        rawSelo && "data_fim" in rawSelo
          ? rawSelo.data_fim
            ? String(rawSelo.data_fim).trim()
            : null
          : op.payload.data_fim
            ? String(op.payload.data_fim).trim()
            : localSelo?.data_fim ?? null;
      const pendencia = String(rawSelo?.pendencia ?? op.payload.pendencia ?? localSelo?.pendencia ?? "").trim();

      let sheetSeloId =
        (rawSelo?.legacy_id ? String(rawSelo.legacy_id).trim() : "") ||
        (localSelo?.legacy_id ? String(localSelo.legacy_id).trim() : "");

      const resolveOrCreateSheetSelo = async (): Promise<{ id: string; createdFresh: boolean }> => {
        if (!numeroSelo || !localizacao || !poligonal || !dataInicio) {
          throw new Error("Dados insuficientes para localizar o selo na planilha.");
        }
        const createOnSheet = () =>
          this.mirrorCreateSeloFn(
            {
              numero_selo: numeroSelo,
              localizacao,
              poligonal,
              data_inicio: dataInicio,
            },
            gasUrl,
          );
        try {
          const created = await createOnSheet();
          return { id: String(created.id || "").trim(), createdFresh: true };
        } catch (err) {
          if (err instanceof GasApiError && err.code === "area_nao_encontrada") {
            await this.ensureAreaInSheet(localizacao, poligonal, gasUrl);
            try {
              const created = await createOnSheet();
              return { id: String(created.id || "").trim(), createdFresh: true };
            } catch (retryErr) {
              if (retryErr instanceof GasApiError && retryErr.code === "selo_duplicado") {
                const existente = (retryErr.details as { existente?: { id?: string } } | null)?.existente;
                if (existente?.id) return { id: String(existente.id).trim(), createdFresh: false };
              }
              throw retryErr;
            }
          }
          if (err instanceof GasApiError && err.code === "selo_duplicado") {
            const existente = (err.details as { existente?: { id?: string } } | null)?.existente;
            if (existente?.id) return { id: String(existente.id).trim(), createdFresh: false };
          }
          throw err;
        }
      };

      const areaMatch = localizacao
        ? await this.targetDb.areas
            .where("nome_normalizado")
            .equals(normalizeArea(localizacao))
            .first()
        : undefined;
      const construtora = areaMatch?.construtora ? String(areaMatch.construtora).trim() : "";

      const buildPatchPayload = () => ({
        data_inicio: dataInicio,
        data_fim: dataFim,
        pendencia,
        ...(numeroSelo ? { numero_selo: numeroSelo } : {}),
        ...(localizacao ? { localizacao } : {}),
        ...(poligonal ? { poligonal } : {}),
        ...(construtora ? { construtora } : {}),
      });

      try {
        let createdFresh = false;
        if (!sheetSeloId) {
          const resolved = await resolveOrCreateSheetSelo();
          sheetSeloId = resolved.id;
          createdFresh = resolved.createdFresh;
        }

        const shouldPatch =
          op.op_type === "atualizar_selo" || !createdFresh || Boolean(dataFim) || Boolean(pendencia);
        if (sheetSeloId && shouldPatch) {
          try {
            await this.mirrorUpdateSeloFn(sheetSeloId, buildPatchPayload(), gasUrl);
          } catch (patchErr) {
            if (patchErr instanceof GasApiError && patchErr.code === "not_found") {
              const resolved = await resolveOrCreateSheetSelo();
              sheetSeloId = resolved.id;
              if (sheetSeloId && (!resolved.createdFresh || Boolean(dataFim) || Boolean(pendencia))) {
                await this.mirrorUpdateSeloFn(sheetSeloId, buildPatchPayload(), gasUrl);
              }
            } else {
              throw patchErr;
            }
          }
        }

        if (sheetSeloId && sheetSeloId !== localSelo?.legacy_id) {
          await this.targetDb.selos.update(serverId, { legacy_id: sheetSeloId });
          await transport.updateSeloLegacyId?.(serverId, sheetSeloId);
        }
        this.sheetsMirrorWarning = null;
        return { ok: true };
      } catch (mirrorErr) {
        const rawMsg =
          mirrorErr instanceof Error
            ? mirrorErr.message
            : "Não foi possível espelhar o selo no Google Sheets.";
        const msg = `Salvo no Supabase, mas o Google Sheets retornou: ${rawMsg}`;
        this.sheetsMirrorWarning = msg;
        return {
          ok: false,
          message: msg,
          code: mirrorErr instanceof GasApiError ? mirrorErr.code : "sheets_mirror_failed",
        };
      }
    }

    if (op.op_type === "excluir_selo") {
      const sheetSeloId = String(op.payload.legacy_id || "").trim();
      if (!sheetSeloId) return { ok: true };
      try {
        await this.mirrorDeleteSeloFn(sheetSeloId, gasUrl);
        this.sheetsMirrorWarning = null;
        return { ok: true };
      } catch (mirrorErr) {
        if (mirrorErr instanceof GasApiError && mirrorErr.code === "not_found") {
          this.sheetsMirrorWarning = null;
          return { ok: true };
        }
        const rawMsg =
          mirrorErr instanceof Error
            ? mirrorErr.message
            : "Não foi possível excluir o selo no Google Sheets.";
        const msg = `Excluído no Supabase, mas o Google Sheets retornou: ${rawMsg}`;
        this.sheetsMirrorWarning = msg;
        return {
          ok: false,
          message: msg,
          code: mirrorErr instanceof GasApiError ? mirrorErr.code : "sheets_mirror_failed",
        };
      }
    }

    if (op.op_type !== "criar_servico_selo" && op.op_type !== "atualizar_servico_selo") {
      return { ok: true };
    }
    if (!res.servico_selo) {
      return { ok: true };
    }

    const rawServer = res.servico_selo;
    const serverId = String(rawServer.id || op.entity_id);
    const localRecord = await this.targetDb.servicos_selos.get(serverId);
    const rowNumber = Number(rawServer.legacy_row_number ?? localRecord?.rowNumber ?? 0) || 0;
    const responsavel = String(op.payload.responsavel || "App").trim() || "App";

    try {
      if (op.op_type === "criar_servico_selo" || rowNumber <= 0) {
        const createdInSheet = await this.mirrorCreateServicoFn(
          {
            localizacao: String(rawServer.localizacao_tratada || op.payload.localizacao || ""),
            poligonal: String(rawServer.poligonal_tratada || op.payload.poligonal || ""),
            numero_selo: String(rawServer.selo_concatenado || op.payload.numero_selo || ""),
            proprietario: String(rawServer.proprietario || op.payload.proprietario || ""),
            tipo_servico: String(rawServer.col_m_valor || op.payload.tipo_servico || "SERVIÇO EXTRA"),
            servico: String(rawServer.col_o_valor || op.payload.servico || ""),
            quantidade: String(rawServer.col_p_valor || op.payload.quantidade || "0"),
            total: String(rawServer.col_q_valor || op.payload.total || "0"),
            adicao: Number(rawServer.adicao ?? op.payload.adicao ?? 0),
            supressao: Number(rawServer.supressao ?? op.payload.supressao ?? 0),
            responsavel,
          },
          gasUrl,
        );

        const assignedRow = Number(createdInSheet?.rowNumber || 0);
        if (assignedRow > 0) {
          await this.targetDb.servicos_selos.update(serverId, { rowNumber: assignedRow });
          await transport.updateServicoLegacyRowNumber?.(serverId, assignedRow);
        }
      } else {
        await this.mirrorUpdateServicoFn(
          rowNumber,
          {
            modo: "definir",
            adicaoValor: Number(rawServer.adicao ?? 0),
            supressaoValor: Number(rawServer.supressao ?? 0),
            responsavel,
          },
          gasUrl,
        );
      }
      this.sheetsMirrorWarning = null;
      return { ok: true };
    } catch (mirrorErr) {
      const rawMsg =
        mirrorErr instanceof Error
          ? mirrorErr.message
          : "Não foi possível atualizar o Google Sheets automaticamente.";
      const msg = `Salvo no Supabase, mas o Google Sheets retornou: ${rawMsg}`;
      this.sheetsMirrorWarning = msg;
      return {
        ok: false,
        message: msg,
        code: mirrorErr instanceof GasApiError ? mirrorErr.code : "sheets_mirror_failed",
      };
    }
  }
}

export async function recordParRecente(
  targetDb: ChecklistDexieDB,
  localizacao: string,
  poligonal: string,
): Promise<void> {
  const existing = (await targetDb.meta.get("pares_recentes"))?.value;
  const list = Array.isArray(existing) ? existing : [];
  const areaKey = normalizeArea(localizacao);
  const polyKey = normalizeText(poligonal);
  const filtered = list.filter(
    (p: { localizacao?: string; poligonal?: string }) =>
      normalizeArea(p.localizacao || "") !== areaKey ||
      normalizeText(p.poligonal || "") !== polyKey,
  );
  await setMetaValue(
    targetDb,
    "pares_recentes",
    [{ localizacao, poligonal }, ...filtered].slice(0, 12),
  );
}

export async function createLocalCadastroAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
    link_localizacao?: string;
    rnl2_coluna_a?: string;
  },
): Promise<void> {
  const areaKey = normalizeArea(payload.localizacao);
  const existingArea = await targetDb.areas.where("nome_normalizado").equals(areaKey).first();

  if (
    existingArea &&
    existingArea.construtora !== "Sem construtora" &&
    normalizeText(existingArea.construtora) !== normalizeText(payload.construtora)
  ) {
    throw new Error(
      `A localização ${existingArea.nome} já está vinculada à construtora ${existingArea.construtora}.`,
    );
  }

  const normalizedLink =
    payload.link_localizacao !== undefined
      ? String(payload.link_localizacao || "").trim()
      : existingArea?.link_localizacao || "";

  const normalizedColunaA =
    payload.rnl2_coluna_a !== undefined
      ? String(payload.rnl2_coluna_a || "").trim()
      : existingArea?.rnl2_coluna_a || "";

  const areaId = existingArea ? existingArea.id : generateUuid();
  const areaRecord = toAreaRecord({
    id: areaId,
    nome: existingArea ? existingArea.nome : payload.localizacao.trim(),
    construtora: payload.construtora.trim() || "Sem construtora",
    link_localizacao: normalizedLink,
    rnl2_coluna_a: normalizedColunaA,
    version: existingArea?.version ?? 1,
    updated_at: new Date().toISOString(),
  });
  await targetDb.areas.put(areaRecord);

  const normalizedPrevistos =
    payload.qtd_selos_previstos !== undefined &&
    payload.qtd_selos_previstos !== null &&
    Number.isFinite(Number(payload.qtd_selos_previstos))
      ? Math.max(0, Math.round(Number(payload.qtd_selos_previstos)))
      : null;

  const polyKey = normalizeText(payload.poligonal);
  const existingPoly = await targetDb.poligonais
    .where("area_id")
    .equals(areaId)
    .filter((p) => p.poligonal_normalizada === polyKey)
    .first();

  if (!existingPoly) {
    await targetDb.poligonais.put(
      toPoligonalRecord({
        id: generateUuid(),
        area_id: areaId,
        localizacao: areaRecord.nome,
        poligonal: payload.poligonal.trim(),
        qtd_selos_previstos: normalizedPrevistos,
      }),
    );
  } else if (normalizedPrevistos !== null) {
    await targetDb.poligonais.put(
      toPoligonalRecord({
        ...existingPoly,
        qtd_selos_previstos: normalizedPrevistos,
      }),
    );
  }

  await engine.enqueueOperation({
    op_type: "criar_cadastro",
    entity_type: "area",
    entity_id: areaId,
    label: `Cadastro: ${payload.localizacao} · ${payload.poligonal}`,
    payload: {
      ...payload,
      qtd_selos_previstos: normalizedPrevistos,
      ...(payload.link_localizacao !== undefined ? { link_localizacao: normalizedLink } : {}),
    },
    expected_version: existingArea?.version ?? null,
  });
}

export async function editLocalCadastroAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  payload: {
    area_id: string;
    localizacao_original: string;
    poligonal_original: string;
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
    link_localizacao?: string;
    rnl2_coluna_a?: string;
  },
): Promise<void> {
  const oldAreaKey = normalizeArea(payload.localizacao_original);
  const existingArea =
    (await targetDb.areas.get(payload.area_id)) ||
    (await targetDb.areas.where("nome_normalizado").equals(oldAreaKey).first());

  const areaId = existingArea?.id || payload.area_id;
  const normalizedLink =
    payload.link_localizacao !== undefined
      ? String(payload.link_localizacao || "").trim()
      : existingArea?.link_localizacao || "";

  const normalizedColunaA =
    payload.rnl2_coluna_a !== undefined
      ? String(payload.rnl2_coluna_a || "").trim()
      : existingArea?.rnl2_coluna_a || "";

  await targetDb.areas.put(
    toAreaRecord({
      id: areaId,
      nome: payload.localizacao.trim(),
      construtora: payload.construtora.trim() || "Sem construtora",
      link_localizacao: normalizedLink,
      rnl2_coluna_a: normalizedColunaA,
      version: existingArea?.version ?? 1,
      updated_at: new Date().toISOString(),
    }),
  );

  const normalizedPrevistos =
    payload.qtd_selos_previstos !== undefined &&
    payload.qtd_selos_previstos !== null &&
    Number.isFinite(Number(payload.qtd_selos_previstos))
      ? Math.max(0, Math.round(Number(payload.qtd_selos_previstos)))
      : null;

  const polys = await targetDb.poligonais.where("area_id").equals(areaId).toArray();
  const oldPolyKey = normalizeText(payload.poligonal_original);
  let foundTargetPoly = false;
  for (const p of polys) {
    const isTarget = p.poligonal_normalizada === oldPolyKey;
    if (isTarget) foundTargetPoly = true;
    await targetDb.poligonais.put(
      toPoligonalRecord({
        ...p,
        localizacao: payload.localizacao.trim(),
        poligonal: isTarget ? payload.poligonal.trim() : p.poligonal,
        qtd_selos_previstos:
          isTarget && payload.qtd_selos_previstos !== undefined
            ? normalizedPrevistos
            : p.qtd_selos_previstos,
      }),
    );
  }
  if (!foundTargetPoly) {
    await targetDb.poligonais.put(
      toPoligonalRecord({
        id: generateUuid(),
        area_id: areaId,
        localizacao: payload.localizacao.trim(),
        poligonal: payload.poligonal.trim(),
        qtd_selos_previstos: normalizedPrevistos,
      }),
    );
  }

  const selos = await targetDb.selos
    .where("localizacao_normalizada")
    .equals(oldAreaKey)
    .toArray();
  for (const s of selos) {
    await targetDb.selos.put(
      toSeloRecord({
        ...s,
        localizacao: payload.localizacao.trim(),
        poligonal: s.poligonal_normalizada === oldPolyKey ? payload.poligonal.trim() : s.poligonal,
      }),
    );
  }

  await engine.enqueueOperation({
    op_type: "editar_cadastro",
    entity_type: "area",
    entity_id: areaId,
    label: `Editar cadastro: ${payload.localizacao} · ${payload.poligonal}`,
    payload: {
      ...payload,
      qtd_selos_previstos:
        payload.qtd_selos_previstos !== undefined ? normalizedPrevistos : undefined,
      ...(payload.link_localizacao !== undefined ? { link_localizacao: normalizedLink } : {}),
      ...(payload.rnl2_coluna_a !== undefined ? { rnl2_coluna_a: normalizedColunaA } : {}),
    },
    expected_version: existingArea?.version ?? null,
    local_before: existingArea ? { ...existingArea } : null,
  });
}

export async function createLocalVistoriaAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  payload: {
    localizacao: string;
    poligonal: string;
    data_visitoria: string;
    efetivo: number;
  },
): Promise<void> {
  const id = generateUuid();
  const area = await targetDb.areas
    .where("nome_normalizado")
    .equals(normalizeArea(payload.localizacao))
    .first();

  await targetDb.visitorias.put(
    toVistoriaRecord({
      id,
      area_id: area?.id ?? null,
      localizacao: payload.localizacao,
      poligonal: payload.poligonal,
      efetivo: payload.efetivo,
      data_visitoria: payload.data_visitoria,
      version: 1,
      _pending: true,
    }),
  );
  await recordParRecente(targetDb, payload.localizacao, payload.poligonal);

  await engine.enqueueOperation({
    op_type: "registrar_vistoria",
    entity_type: "vistoria",
    entity_id: id,
    label: `Vistoria (${payload.efetivo} p.): ${payload.localizacao} · ${payload.poligonal}`,
    payload: { ...payload, id },
    expected_version: null,
  });
}

export async function createLocalSeloAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  payload: {
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
    laudo_pdf_url?: string | null;
  },
): Promise<SeloItem> {
  const areaKey = normalizeArea(payload.localizacao);
  const polyKey = normalizeText(payload.poligonal);
  const sealKey = normalizeSeal(payload.numero_selo);
  const canonicalNumero =
    formatCanonicalSealNumber(payload.numero_selo, "strip0") || payload.numero_selo.trim();

  const dup = await targetDb.selos
    .where("localizacao_normalizada")
    .equals(areaKey)
    .filter(
      (s) =>
        !s.deleted_at &&
        s.poligonal_normalizada === polyKey &&
        s.numero_selo_normalizado === sealKey,
    )
    .first();

  if (dup) {
    const statusText = dup.status === "finalizado" ? "finalizado" : "em andamento";
    throw new Error(
      `O selo equivalente ${dup.numero_selo} (${statusText}) já está cadastrado em ${dup.localizacao} (${dup.poligonal}).`,
    );
  }

  const area = await targetDb.areas.where("nome_normalizado").equals(areaKey).first();
  const id = generateUuid();
  const nextPdfUrl = payload.laudo_pdf_url ? String(payload.laudo_pdf_url).trim() : null;
  const record = toSeloRecord({
    id,
    area_id: area?.id ?? null,
    numero_selo: canonicalNumero,
    localizacao: payload.localizacao.trim(),
    poligonal: payload.poligonal.trim(),
    data_inicio: payload.data_inicio,
    data_fim: null,
    status: "em_andamento",
    pendencia: "",
    laudo_pdf_url: nextPdfUrl,
    version: 1,
    _pending: true,
  });

  await targetDb.selos.put(record);
  await recordParRecente(targetDb, payload.localizacao, payload.poligonal);

  await engine.enqueueOperation({
    op_type: "criar_selo",
    entity_type: "selo",
    entity_id: id,
    label: `Novo selo ${canonicalNumero} · ${payload.localizacao}`,
    payload: {
      ...payload,
      numero_selo: canonicalNumero,
      id,
      ...(nextPdfUrl ? { laudo_pdf_url: nextPdfUrl } : {}),
    },
    expected_version: null,
  });

  return record;
}

export async function updateLocalSeloAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  selo: SeloItem,
  payload: {
    data_inicio: string;
    data_fim: string | null;
    pendencia: string;
    laudo_pdf_url?: string | null;
  },
): Promise<void> {
  const current = (await targetDb.selos.get(selo.id)) || toSeloRecord(selo);
  const nextStatus = payload.data_fim ? "finalizado" : "em_andamento";
  const nextPdfUrl =
    payload.laudo_pdf_url !== undefined
      ? payload.laudo_pdf_url
        ? String(payload.laudo_pdf_url).trim()
        : null
      : current.laudo_pdf_url ?? null;

  await targetDb.selos.put(
    toSeloRecord({
      ...current,
      data_inicio: payload.data_inicio,
      data_fim: payload.data_fim,
      status: nextStatus,
      pendencia: payload.pendencia,
      laudo_pdf_url: nextPdfUrl,
      _pending: true,
    }),
  );

  await engine.enqueueOperation({
    op_type: "atualizar_selo",
    entity_type: "selo",
    entity_id: current.id,
    label: `${payload.data_fim ? "Finalizar" : "Atualizar"} selo ${current.numero_selo}`,
    payload: {
      id: current.id,
      data_inicio: payload.data_inicio,
      data_fim: payload.data_fim,
      pendencia: payload.pendencia,
      ...(payload.laudo_pdf_url !== undefined ? { laudo_pdf_url: nextPdfUrl } : {}),
    },
    expected_version: current.version ?? 1,
    local_before: {
      id: current.id,
      numero_selo: current.numero_selo,
      data_inicio: current.data_inicio,
      data_fim: current.data_fim,
      status: current.status,
      pendencia: current.pendencia,
      laudo_pdf_url: current.laudo_pdf_url ?? null,
      version: current.version ?? 1,
    },
  });
}

export async function deleteLocalSeloAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  selo: SeloItem,
): Promise<void> {
  const current = await targetDb.selos.get(selo.id);
  const pendingCreate = await targetDb.fila_operacoes
    .filter((op) => op.entity_id === selo.id && op.op_type === "criar_selo")
    .first();

  await targetDb.selos.delete(selo.id);

  // Se o selo nunca chegou ao servidor, basta limpar da fila local
  if (pendingCreate) {
    const related = await targetDb.fila_operacoes
      .filter((op) => op.entity_id === selo.id)
      .toArray();
    for (const r of related) {
      await targetDb.fila_operacoes.delete(r.client_op_id);
    }
    return;
  }

  await engine.enqueueOperation({
    op_type: "excluir_selo",
    entity_type: "selo",
    entity_id: selo.id,
    label: `Excluir selo ${selo.numero_selo}`,
    payload: {
      id: selo.id,
      ...(current?.legacy_id || selo.legacy_id
        ? { legacy_id: current?.legacy_id || selo.legacy_id }
        : {}),
    },
    expected_version: current?.version ?? selo.version ?? 1,
  });
}

export async function updateLocalServicoSeloAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  item: ServicoSeloItem,
  payload: {
    modo: "somar" | "definir";
    adicaoDelta?: number;
    supressaoDelta?: number;
    adicaoValor?: number | null;
    supressaoValor?: number | null;
    responsavel: string;
  },
): Promise<ServicoSeloItem> {
  const itemId = item.id || `ss_row_${item.rowNumber}`;
  const current = (await targetDb.servicos_selos.get(itemId)) || toServicoSeloRecord(item);

  const nextAdicao =
    payload.modo === "somar"
      ? Math.round(((current.adicao ?? 0) + (payload.adicaoDelta ?? 0)) * 100) / 100
      : (payload.adicaoValor ?? current.adicao ?? 0);

  const nextSupressao =
    payload.modo === "somar"
      ? Math.round(((current.supressao ?? 0) + (payload.supressaoDelta ?? 0)) * 100) / 100
      : (payload.supressaoValor ?? current.supressao ?? 0);

  const now = new Date();
  const dateBr = `${String(now.getDate()).padStart(2, "0")}/${String(now.getMonth() + 1).padStart(
    2,
    "0",
  )}/${now.getFullYear()}`;
  const timeBr = `${String(now.getHours()).padStart(2, "0")}:${String(now.getMinutes()).padStart(
    2,
    "0",
  )}`;
  const logLine = `${dateBr} ${timeBr} | ${payload.responsavel} | Adição: ${nextAdicao} | Supressão: ${nextSupressao}`;

  const updated = toServicoSeloRecord({
    ...current,
    adicao: nextAdicao,
    supressao: nextSupressao,
    dataRegistro: dateBr,
    logRegistro: current.logRegistro ? `${logLine}\n${current.logRegistro}` : logLine,
    _pending: true,
  });

  await targetDb.servicos_selos.put(updated);

  await engine.enqueueOperation({
    op_type: "atualizar_servico_selo",
    entity_type: "servico_selo",
    entity_id: updated.id,
    label: `Serviço selo ${updated.seloConcatenado || updated.rowNumber} · ${payload.responsavel}`,
    payload: {
      id: updated.id,
      ...payload,
    },
    expected_version: current.version ?? 1,
    local_before: {
      id: current.id,
      adicao: current.adicao,
      supressao: current.supressao,
      dataRegistro: current.dataRegistro,
      logRegistro: current.logRegistro,
      version: current.version ?? 1,
    },
  });

  return updated;
}

export async function createLocalServicoSeloAndEnqueue(
  targetDb: ChecklistDexieDB,
  engine: OfflineFirstSyncEngine,
  payload: {
    localizacao: string;
    poligonal: string;
    numero_selo: string;
    proprietario: string;
    tipo_servico: string;
    servico: string;
    quantidade?: string;
    total?: string;
    adicao: number;
    supressao: number;
    precoUnitario?: number | null;
    responsavel: string;
    allowDuplicate?: boolean;
  },
): Promise<ServicoSeloItem> {
  const loc = payload.localizacao.trim();
  const poly = payload.poligonal.trim();
  const numeroSelo =
    formatCanonicalSealNumber(payload.numero_selo, "strip0") || payload.numero_selo.trim();
  const servico = payload.servico.trim();
  const tipoServico = payload.tipo_servico.trim() || "SERVIÇO EXTRA";
  const proprietario = payload.proprietario.trim();
  const responsavel = payload.responsavel.trim();
  const quantidade = (payload.quantidade || "").trim() || "0";
  const total = (payload.total || "").trim() || "0";
  const adicao = Math.round((Number(payload.adicao) || 0) * 100) / 100;
  const supressao = Math.round((Number(payload.supressao) || 0) * 100) / 100;
  const precoUnitario =
    typeof payload.precoUnitario === "number" &&
    Number.isFinite(payload.precoUnitario) &&
    payload.precoUnitario > 0
      ? Math.round(payload.precoUnitario * 10000) / 10000
      : null;

  if (!loc || !poly || !numeroSelo || !servico || !responsavel) {
    throw new Error("Preencha localização, poligonal, selo, serviço e responsável.");
  }

  const areaKey = normalizeArea(loc);
  const polyKey = normalizeText(poly);
  const sealKey = normalizeSeal(numeroSelo);
  const tipoNorm = normalizeArea(tipoServico);
  const servNorm = normalizeArea(servico);

  const dupLocalPending = await targetDb.servicos_selos
    .where("localizacao_normalizada")
    .equals(areaKey)
    .filter(
      (r) =>
        Boolean(r._pending) &&
        normalizeSeal(r.seloConcatenado || `${r.colunaI || ""}${r.colunaJ || ""}`) === sealKey &&
        normalizeArea(r.colM?.valorFormatado || "") === tipoNorm &&
        normalizeArea(r.colO?.valorFormatado || "") === servNorm,
    )
    .first();
  if (dupLocalPending && !payload.allowDuplicate) {
    return dupLocalPending;
  }

  const matchedSelo = await targetDb.selos
    .where("localizacao_normalizada")
    .equals(areaKey)
    .filter(
      (s) =>
        !s.deleted_at &&
        (s.poligonal_normalizada === polyKey ||
          s.poligonal_normalizada.replace(/^(?:poligonal|polig|pol)\s*/i, "") ===
            polyKey.replace(/^(?:poligonal|polig|pol)\s*/i, "")) &&
        s.numero_selo_normalizado === sealKey,
    )
    .first();

  const now = new Date();
  const dateBr = `${String(now.getDate()).padStart(2, "0")}/${String(now.getMonth() + 1).padStart(
    2,
    "0",
  )}/${now.getFullYear()}`;
  const timeBr = `${String(now.getHours()).padStart(2, "0")}:${String(now.getMinutes()).padStart(
    2,
    "0",
  )}`;
  const logLine = `${dateBr} ${timeBr} | ${responsavel} | Serviço incluído no app | Adição: ${adicao} | Supressão: ${supressao}`;

  const id = generateUuid();
  const record = toServicoSeloRecord({
    id,
    selo_id: matchedSelo?.id ?? null,
    rowNumber: 0,
    colunaG: `${poly} - ${loc}`,
    poligonalTratada: poly,
    localizacaoTratada: loc,
    proprietario,
    proprietarioColuna: "APP",
    colunaI: numeroSelo,
    colunaJ: "",
    seloConcatenado: numeroSelo,
    chaveConcatenada: `${loc}|${poly}|${numeroSelo}`,
    cruzadoComSelos: Boolean(matchedSelo),
    seloAbaSelos: matchedSelo ?? null,
    colM: {
      coluna: "M",
      titulo: "Tipo de serviço",
      valor: tipoServico,
      valorFormatado: tipoServico,
    },
    colO: {
      coluna: "O",
      titulo: "Serviço",
      valor: servico,
      valorFormatado: servico,
    },
    colP: {
      coluna: "P",
      titulo: "Qtd",
      valor: quantidade,
      valorFormatado: quantidade,
    },
    colQ: {
      coluna: "Q",
      titulo: "Total",
      valor: total,
      valorFormatado: total,
    },
    adicao,
    adicaoTitulo: "Adição",
    supressao,
    supressaoTitulo: "Supressão",
    ...(precoUnitario !== null ? { precoUnitario } : {}),
    dataRegistro: dateBr,
    logRegistro: logLine,
    version: 1,
    updated_at: now.toISOString(),
    _pending: true,
  });

  await targetDb.servicos_selos.put(record);

  await engine.enqueueOperation({
    op_type: "criar_servico_selo",
    entity_type: "servico_selo",
    entity_id: id,
    label: `Novo serviço selo ${numeroSelo} · ${loc}`,
    payload: {
      id,
      localizacao: loc,
      poligonal: poly,
      numero_selo: numeroSelo,
      proprietario,
      tipo_servico: tipoServico,
      servico,
      quantidade,
      total,
      adicao,
      supressao,
      ...(precoUnitario !== null ? { preco_unitario: precoUnitario } : {}),
      responsavel,
    },
    expected_version: null,
  });

  return record;
}

