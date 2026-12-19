import type { SupabaseClient } from "@supabase/supabase-js";
import {
  type ChecklistDexieDB,
  db as defaultDb,
  setMetaValue,
  toServicoSeloRecord,
} from "../db/dexieDb";
import type { AreaItem, SeloItem } from "../types/checklist";
import { auditSealDuplicatesAndFormatting, type SealAuditSummary } from "../utils/sealCanonical";
import {
  type DedupCandidateRow,
  type ServicosDedupPlan,
  buildServicosDedupPlan,
} from "../utils/servicosDedup";
import { mapServerServicoSeloRow } from "./syncEngine";

export interface FullDedupAuditResult {
  source: "supabase" | "local";
  servicosPlan: ServicosDedupPlan;
  sealAudit: SealAuditSummary;
  warning?: string;
}

export interface DedupExecutionResult {
  deletedCount: number;
  updatedSurvivorsCount: number;
  failedChunks: number;
  errors: string[];
}

export async function loadAndAuditDuplicates(params: {
  supabase: SupabaseClient | null;
  targetDb?: ChecklistDexieDB;
  onProgress?: (detail: string) => void;
}): Promise<FullDedupAuditResult> {
  const targetDb = params.targetDb ?? defaultDb;
  let source: "supabase" | "local" = "local";
  let warning: string | undefined;

  let areas: AreaItem[] = [];
  let selos: SeloItem[] = [];
  let servicos: DedupCandidateRow[] = [];

  if (params.supabase) {
    try {
      params.onProgress?.("Consultando áreas e selos no Supabase...");
      const fetchAll = async (table: string, selectCols: string) => {
        const rows: Record<string, unknown>[] = [];
        const pageSize = 1000;
        const maxPages = 250;
        let from = 0;
        for (let page = 0; page < maxPages; page += 1) {
          const { data, error } = await params.supabase!
            .from(table)
            .select(selectCols)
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

      const [areasRaw, selosRaw] = await Promise.all([
        fetchAll("areas", "id, nome, construtora, link_localizacao, version, updated_at"),
        fetchAll(
          "selos",
          "id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at",
        ),
      ]);

      areas = areasRaw.map((a) => ({
        id: String(a.id),
        nome: String(a.nome || ""),
        construtora: String(a.construtora || "Sem construtora"),
        link_localizacao: a.link_localizacao ? String(a.link_localizacao) : "",
        version: Number(a.version ?? 1),
        updated_at: a.updated_at ? String(a.updated_at) : undefined,
      }));

      selos = selosRaw.map((s) => ({
        id: String(s.id),
        area_id: s.area_id ? String(s.area_id) : null,
        numero_selo: String(s.numero_selo || ""),
        localizacao: String(s.localizacao || ""),
        poligonal: String(s.poligonal || ""),
        data_inicio: String(s.data_inicio || ""),
        data_fim: s.data_fim ? String(s.data_fim) : null,
        status: s.status === "finalizado" ? "finalizado" : "em_andamento",
        pendencia: String(s.pendencia || ""),
        laudo_pdf_url: s.laudo_pdf_url ? String(s.laudo_pdf_url) : null,
        deleted_at: s.deleted_at ? String(s.deleted_at) : null,
        version: Number(s.version ?? 1),
        updated_at: s.updated_at ? String(s.updated_at) : undefined,
      }));

      params.onProgress?.("Lendo serviços de selos do Supabase para auditoria...");
      const pageSize = 1000;
      const maxPages = 250;
      let from = 0;
      let pageNumber = 0;
      let includeImportHash = true;
      let includeCodigoSinapi = true;
      const rawServicos: Record<string, unknown>[] = [];
      while (pageNumber < maxPages) {
        const cols = includeImportHash
          ? includeCodigoSinapi
            ? "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, laudo, item_numero, codigo_sinapi, import_hash, version, updated_at"
            : "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, laudo, item_numero, import_hash, version, updated_at"
          : "id, legacy_row_number, selo_id, chave_concatenada, coluna_g, poligonal_tratada, localizacao_tratada, proprietario, proprietario_coluna, coluna_i, coluna_j, selo_concatenado, col_m_titulo, col_m_valor, col_o_titulo, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, col_w_titulo, col_w_valor, valor_final, adicao, adicao_titulo, supressao, supressao_titulo, data_registro, log_registro, version, updated_at";
        const { data, error } = await params.supabase
          .from("servicos_selos")
          .select(cols)
          .order("id", { ascending: true })
          .range(from, from + pageSize - 1);
        if (error) {
          if (includeCodigoSinapi && /codigo_sinapi/i.test(error.message)) {
            includeCodigoSinapi = false;
            continue;
          }
          if (includeImportHash && /import_hash|laudo|item_numero/i.test(error.message)) {
            includeImportHash = false;
            continue;
          }
          throw new Error(error.message);
        }
        const batch = (data || []) as unknown as Record<string, unknown>[];
        if (batch.length === 0) break;
        pageNumber += 1;
        rawServicos.push(...batch);
        params.onProgress?.(
          `Auditando ${rawServicos.length.toLocaleString("pt-BR")} serviço(s) no Supabase (lote ${pageNumber})...`,
        );
        if (batch.length < pageSize) break;
        from += pageSize;
      }
      if (pageNumber >= maxPages) {
        warning = "A leitura atingiu o limite de segurança de 250.000 linhas.";
      }

      servicos = rawServicos.map((raw) => ({
        ...mapServerServicoSeloRow(raw),
        importHash: raw.import_hash ? String(raw.import_hash) : null,
        laudo: raw.laudo ? String(raw.laudo) : null,
        itemNumero: raw.item_numero ? String(raw.item_numero) : null,
        codigoSinapi: raw.codigo_sinapi ? String(raw.codigo_sinapi) : null,
      }));
      source = "supabase";
    } catch (err) {
      warning =
        err instanceof Error
          ? `Auditoria executada no cache local (falha ao consultar Supabase: ${err.message}).`
          : "Auditoria executada no cache local.";
    }
  }

  if (source === "local") {
    const [localAreas, localSelos, localServicos] = await Promise.all([
      targetDb.areas.toArray(),
      targetDb.selos.filter((s) => !s.deleted_at).toArray(),
      targetDb.servicos_selos.toArray(),
    ]);
    areas = localAreas;
    selos = localSelos;
    servicos = localServicos;
  }

  const servicosPlan = buildServicosDedupPlan({
    servicos,
    areas,
    selosReferencia: selos,
  });

  const sealAudit = auditSealDuplicatesAndFormatting({
    selos,
    servicos,
  });

  return {
    source,
    servicosPlan,
    sealAudit,
    warning,
  };
}

export async function executeServicosDeduplication(params: {
  supabase: SupabaseClient | null;
  plan: ServicosDedupPlan;
  targetDb?: ChecklistDexieDB;
  onProgress?: (detail: string) => void;
}): Promise<DedupExecutionResult> {
  const targetDb = params.targetDb ?? defaultDb;
  const errors: string[] = [];
  let updatedSurvivorsCount = 0;
  let deletedCount = 0;
  let failedChunks = 0;

  // 1. Atualiza sobreviventes (migração de medições e normalização de área/poligonal/selo_id)
  if (params.plan.survivorPatches.length > 0) {
    let supportsColW = true;
    const localToPut: ReturnType<typeof toServicoSeloRecord>[] = [];

    for (let i = 0; i < params.plan.survivorPatches.length; i += 1) {
      const patch = params.plan.survivorPatches[i];
      if (i % 50 === 0) {
        params.onProgress?.(
          `Atualizando sobreviventes (${i + 1} de ${params.plan.survivorPatches.length})...`,
        );
      }

      if (params.supabase) {
        const remotePayload: Record<string, unknown> = {};
        if (patch.selo_id !== undefined) remotePayload.selo_id = patch.selo_id;
        if (patch.localizacao_tratada !== undefined) {
          remotePayload.localizacao_tratada = patch.localizacao_tratada;
        }
        if (patch.poligonal_tratada !== undefined) {
          remotePayload.poligonal_tratada = patch.poligonal_tratada;
        }
        if (patch.selo_concatenado !== undefined) {
          remotePayload.selo_concatenado = patch.selo_concatenado;
        }
        if (patch.adicao !== undefined) remotePayload.adicao = patch.adicao;
        if (patch.supressao !== undefined) remotePayload.supressao = patch.supressao;
        if (patch.data_registro !== undefined) remotePayload.data_registro = patch.data_registro;
        if (patch.log_registro !== undefined) remotePayload.log_registro = patch.log_registro;
        if (supportsColW && patch.valor_final !== undefined) {
          remotePayload.valor_final = patch.valor_final;
          if (patch.col_w_titulo !== undefined) remotePayload.col_w_titulo = patch.col_w_titulo;
          if (patch.col_w_valor !== undefined) remotePayload.col_w_valor = patch.col_w_valor;
        }

        if (Object.keys(remotePayload).length > 0) {
          const { data, error } = await params.supabase
            .from("servicos_selos")
            .update(remotePayload)
            .eq("id", patch.id)
            .eq("version", patch.expected_version)
            .select("id")
            .maybeSingle();
          if (error && supportsColW && /col_w_|valor_final/i.test(error.message)) {
            supportsColW = false;
            delete remotePayload.valor_final;
            delete remotePayload.col_w_titulo;
            delete remotePayload.col_w_valor;
            if (Object.keys(remotePayload).length > 0) {
              const retry = await params.supabase
                .from("servicos_selos")
                .update(remotePayload)
                .eq("id", patch.id)
                .eq("version", patch.expected_version)
                .select("id")
                .maybeSingle();
              if (retry.error || !retry.data) {
                errors.push(
                  `Erro ao confirmar atualização do sobrevivente ${patch.id}: ${
                    retry.error?.message || "registro não encontrado ou sem permissão"
                  }`,
                );
                continue;
              }
            } else {
              errors.push(
                `Não foi possível atualizar o sobrevivente ${patch.id} com as colunas disponíveis.`,
              );
              continue;
            }
          } else if (error || !data) {
            errors.push(
              `Erro ao confirmar atualização do sobrevivente ${patch.id}: ${
                error?.message || "registro não encontrado ou sem permissão"
              }`,
            );
            continue;
          }
        }
      }

      const existingLocal = await targetDb.servicos_selos.get(patch.id);
      if (!existingLocal && !params.supabase) {
        errors.push(
          `Sobrevivente ${patch.id} não encontrado no cache local; nenhuma exclusão será feita.`,
        );
        continue;
      }
      if (existingLocal) {
        localToPut.push(
          toServicoSeloRecord({
            ...existingLocal,
            ...patch.localItemPatch,
            updated_at: new Date().toISOString(),
          }),
        );
      }
      updatedSurvivorsCount += 1;
    }

    if (localToPut.length > 0) {
      await targetDb.servicos_selos.bulkPut(localToPut);
    }

    if (errors.length > 0) {
      if (updatedSurvivorsCount > 0) {
        await setMetaValue(targetDb, "servicos_last_pulled_at", null);
      }
      errors.push("Exclusão cancelada porque nem todas as atualizações dos sobreviventes foram confirmadas.");
      return {
        deletedCount,
        updatedSurvivorsCount,
        failedChunks,
        errors,
      };
    }
  }

  // 2. Remove apenas registros que continuam nas versões avaliadas pela auditoria.
  const deleteChunkSize = 50;
  for (let i = 0; i < params.plan.deleteIds.length; i += deleteChunkSize) {
    const ids = params.plan.deleteIds.slice(i, i + deleteChunkSize);
    const versionedRows = ids.map((id) => ({
      id,
      version: params.plan.deleteVersions[id],
    }));
    const invalidVersion = versionedRows.find((row) => !Number.isInteger(row.version));
    if (invalidVersion) {
      failedChunks += 1;
      errors.push(
        `Exclusão cancelada: a auditoria não registrou a versão do item ${invalidVersion.id}.`,
      );
      break;
    }

    params.onProgress?.(
      `Removendo duplicados (${Math.min(i + ids.length, params.plan.deleteIds.length)} de ${params.plan.deleteIds.length})...`,
    );

    if (params.supabase) {
      const versionFilter = versionedRows
        .map((row) => `and(id.eq.${row.id},version.eq.${row.version})`)
        .join(",");
      const { data, error } = await params.supabase
        .from("servicos_selos")
        .delete()
        .or(versionFilter)
        .select("id");
      if (error) {
        failedChunks += 1;
        errors.push(
          `Falha ao excluir duplicados no Supabase (${error.message}). Nenhum outro lote será removido.`,
        );
        break;
      }

      const deletedIds = (data || []).map((row: { id: string }) => String(row.id));
      if (deletedIds.length > 0) {
        await targetDb.servicos_selos.bulkDelete(deletedIds);
        deletedCount += deletedIds.length;
      }
      if (deletedIds.length !== ids.length) {
        failedChunks += 1;
        errors.push(
          "A limpeza foi interrompida porque um ou mais registros mudaram desde a auditoria. Os registros restantes foram mantidos; execute uma nova auditoria.",
        );
        break;
      }
    } else {
      const rowsToRemove: string[] = [];
      for (const row of versionedRows) {
        const currentLocal = await targetDb.servicos_selos.get(row.id);
        if (!currentLocal || Number(currentLocal.version ?? 1) !== row.version) {
          failedChunks += 1;
          errors.push(
            `Exclusão interrompida para o item ${row.id}: o registro mudou desde a auditoria. Execute uma nova auditoria antes de tentar novamente.`,
          );
          break;
        }
        rowsToRemove.push(row.id);
      }
      if (rowsToRemove.length > 0) {
        await targetDb.servicos_selos.bulkDelete(rowsToRemove);
        deletedCount += rowsToRemove.length;
      }
      if (rowsToRemove.length !== ids.length) break;
    }
  }

  // Zera cursor incremental para garantir sincronização limpa e completa em seguida
  if (deletedCount > 0 || updatedSurvivorsCount > 0) {
    await setMetaValue(targetDb, "servicos_last_pulled_at", null);
  }

  return {
    deletedCount,
    updatedSurvivorsCount,
    failedChunks,
    errors,
  };
}
