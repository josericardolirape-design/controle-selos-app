import type { SupabaseClient } from "@supabase/supabase-js";
import { db, generateUuid, toServicoSeloRecord } from "../db/dexieDb";
import type { SeloItem, ServicoSeloItem } from "../types/checklist";
import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
} from "./checklistClient";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import {
  type ExcelParsedServicoRow,
  type ExistingServicoFingerprintSource,
  buildExcelSealMatchKey,
  formatNumberBR,
  isAppAddedSource,
  isLegacySheetSource,
  locationsAliasMatch,
  round2,
  round3,
} from "../utils/excelServicosBatch";

export interface ExistingFingerprintsResult {
  sources: ExistingServicoFingerprintSource[];
  totalActiveCount: number;
  verifiedFromSupabase: boolean;
  warning?: string;
}

export interface BatchSyncExecutionResult {
  insertedCount: number;
  replacedLegacyCount: number;
  preservedMeasurementsCount: number;
  skippedByConstraintCount: number;
  failedChunks: number;
  errorMessage?: string;
  atomicTransactionUsed?: boolean;
  historyRecordedCount?: number;
}

function nowTimestampBR(): string {
  const now = new Date();
  const d = String(now.getDate()).padStart(2, "0");
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const y = now.getFullYear();
  const hh = String(now.getHours()).padStart(2, "0");
  const mm = String(now.getMinutes()).padStart(2, "0");
  return `${d}/${m}/${y} ${hh}:${mm}`;
}

function todayDateBR(): string {
  const now = new Date();
  const d = String(now.getDate()).padStart(2, "0");
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const y = now.getFullYear();
  return `${d}/${m}/${y}`;
}

function matchLocFlexible(locA: string, locB: string): boolean {
  return locationsAliasMatch(locA, locB);
}

function findMatchingSeloId(
  row: ExcelParsedServicoRow,
  selos: SeloItem[],
): string | null {
  const targetSelo = normalizeSeal(row.seloConcatenado);
  if (!targetSelo) return null;
  const targetPolyCore =
    extractPolyCore(row.poligonalTratada) || normalizeText(row.poligonalTratada);

  const exact = selos.find((s) => {
    if (normalizeSeal(s.numero_selo) !== targetSelo) return false;
    const seloPolyCore = extractPolyCore(s.poligonal) || normalizeText(s.poligonal);
    if (targetPolyCore && seloPolyCore && seloPolyCore !== targetPolyCore) return false;
    return (
      matchLocFlexible(row.localizacaoTratada, s.localizacao) ||
      (row.nucleo ? matchLocFlexible(row.nucleo, s.localizacao) : false)
    );
  });
  if (exact) return exact.id;

  const withoutPoly = selos.find((s) => {
    if (normalizeSeal(s.numero_selo) !== targetSelo) return false;
    return (
      matchLocFlexible(row.localizacaoTratada, s.localizacao) ||
      (row.nucleo ? matchLocFlexible(row.nucleo, s.localizacao) : false)
    );
  });
  return withoutPoly?.id ?? null;
}

export async function loadExistingActiveFingerprints(
  supabase: SupabaseClient | null,
  onProgress?: (loadedCount: number) => void,
): Promise<ExistingFingerprintsResult> {
  const byUniqueRecordKey = new Map<string, ExistingServicoFingerprintSource>();
  let verifiedFromSupabase = false;
  let warning: string | undefined;

  if (supabase) {
    try {
      const pageSize = 1000;
      let from = 0;
      let includeImportHash = true;
      let includeExtendedMeta = true;
      let includeCodigoSinapi = true;
      let includeUnitPriceCols = true;

      while (true) {
        const selectParts = [
          "id, selo_id, legacy_row_number, localizacao_tratada, poligonal_tratada, selo_concatenado, coluna_i, coluna_j, proprietario_coluna, col_m_valor, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, adicao, supressao, data_registro, log_registro",
        ];
        if (includeUnitPriceCols) selectParts.push("col_s_valor, valor_original, col_w_valor, valor_final, preco_unitario");
        if (includeExtendedMeta) selectParts.push("laudo, item_numero");
        if (includeCodigoSinapi) selectParts.push("codigo_sinapi");
        if (includeImportHash) selectParts.push("import_hash");
        selectParts.push("version");

        const { data, error } = await supabase
          .from("servicos_selos")
          .select(selectParts.join(", "))
          .range(from, from + pageSize - 1);

        if (error) {
          if (includeUnitPriceCols && /preco_unitario|valor_final|col_w_valor|valor_original|col_s_valor/i.test(error.message)) {
            includeUnitPriceCols = false;
            continue;
          }
          if (includeCodigoSinapi && /codigo_sinapi/i.test(error.message)) {
            includeCodigoSinapi = false;
            continue;
          }
          if (includeExtendedMeta && /laudo|item_numero/i.test(error.message)) {
            includeExtendedMeta = false;
            continue;
          }
          if (includeImportHash && /import_hash/i.test(error.message)) {
            includeImportHash = false;
            continue;
          }
          throw new Error(error.message);
        }

        const batch = (data || []) as unknown as Array<
          ExistingServicoFingerprintSource & { id?: string; legacy_row_number?: number | null }
        >;
        if (batch.length === 0) break;

        for (const item of batch) {
          const recKey = item.id
            ? `id:${item.id}`
            : item.legacy_row_number
              ? `row:${item.legacy_row_number}`
              : `anon:${byUniqueRecordKey.size}`;
          byUniqueRecordKey.set(recKey, item);
        }

        onProgress?.(byUniqueRecordKey.size);
        if (batch.length < pageSize) break;
        from += pageSize;
      }

      verifiedFromSupabase = true;
    } catch (err) {
      warning =
        err instanceof Error
          ? `Verificação feita apenas no cache local (falha ao consultar Supabase: ${err.message}).`
          : "Verificação feita apenas no cache local.";
    }
  } else {
    warning = "Supabase não conectado no momento; verificação feita contra o cache local do aplicativo.";
  }

  // Complementa com registros locais do IndexedDB (Dexie), evitando duplicar o mesmo ID
  const localRows = await db.servicos_selos.toArray();
  for (const local of localRows) {
    const recKey = local.id
      ? `id:${local.id}`
      : local.rowNumber > 0
        ? `row:${local.rowNumber}`
        : `local:${byUniqueRecordKey.size}`;

    if (!byUniqueRecordKey.has(recKey)) {
      byUniqueRecordKey.set(recKey, {
        id: local.id || undefined,
        selo_id: local.selo_id ?? null,
        legacy_row_number: local.rowNumber > 0 ? local.rowNumber : null,
        localizacao_tratada: local.localizacaoTratada || "",
        poligonal_tratada: local.poligonalTratada || "",
        selo_concatenado:
          local.seloConcatenado || `${local.colunaI || ""}${local.colunaJ || ""}`,
        coluna_i: local.colunaI || "",
        coluna_j: local.colunaJ || "",
        proprietario_coluna: local.proprietarioColuna || "",
        col_m_valor: local.colM?.valorFormatado || "",
        col_o_valor: local.colO?.valorFormatado || "",
        col_p_titulo: local.colP?.titulo || "",
        col_p_valor: local.colP?.valorFormatado || "",
        col_q_titulo: local.colQ?.titulo || "",
        col_q_valor: local.colQ?.valorFormatado || "",
        col_s_valor: local.colS?.valorFormatado || "",
        valor_original: local.valorOriginal ?? null,
        col_w_valor: local.colW?.valorFormatado || "",
        valor_final: local.valorFinal ?? null,
        preco_unitario: local.precoUnitario ?? null,
        adicao: local.adicao ?? 0,
        supressao: local.supressao ?? 0,
        data_registro: local.dataRegistro || "",
        log_registro: local.logRegistro || "",
        version: local.version ?? 1,
      });
    }
  }

  const sources = Array.from(byUniqueRecordKey.values());
  return {
    sources,
    totalActiveCount: sources.length,
    verifiedFromSupabase,
    warning,
  };
}

export async function syncVerifiedExcelRowsToSupabase(params: {
  supabase: SupabaseClient;
  rows: ExcelParsedServicoRow[];
  responsavel: string;
  selosReferencia?: SeloItem[];
  replaceLegacySheetRowsForUploadedSeals?: boolean;
  replaceExistingExcelRowsForUploadedSeals?: boolean;
  existingSourcesSnapshot?: ExistingServicoFingerprintSource[];
  onProgress?: (progress: { sent: number; total: number }) => void;
}): Promise<BatchSyncExecutionResult> {
  const { supabase, rows, responsavel, onProgress } = params;
  if (rows.length === 0) {
    return {
      insertedCount: 0,
      replacedLegacyCount: 0,
      preservedMeasurementsCount: 0,
      skippedByConstraintCount: 0,
      failedChunks: 0,
    };
  }
  if (rows.some((row) => !row.importHash.trim())) {
    throw new Error("Importação cancelada: há linhas sem chave estável de deduplicação.");
  }

  const localSelos =
    params.selosReferencia && params.selosReferencia.length > 0
      ? params.selosReferencia
      : await db.selos.filter((s) => !s.deleted_at).toArray();

  const replaceLegacy = params.replaceLegacySheetRowsForUploadedSeals !== false;
  const replacePrevExcel = Boolean(params.replaceExistingExcelRowsForUploadedSeals);

  const uploadedSealKeys = new Set<string>();
  const uploadedSealSpecs: Array<{
    seloNorm: string;
    polyCore: string;
    loc: string;
    nucleo: string;
  }> = [];
  const uploadedSeloIds = new Set<string>();
  const rowMatchedSeloIds = new Map<ExcelParsedServicoRow, string | null>();
  for (const row of rows) {
    const sId = findMatchingSeloId(row, localSelos);
    rowMatchedSeloIds.set(row, sId);
    if (sId) uploadedSeloIds.add(sId);
    if (row.localizacaoTratada && row.seloConcatenado) {
      uploadedSealKeys.add(
        buildExcelSealMatchKey(row.localizacaoTratada, row.poligonalTratada, row.seloConcatenado),
      );
      uploadedSealSpecs.push({
        seloNorm: normalizeSeal(row.seloConcatenado),
        polyCore: extractPolyCore(row.poligonalTratada) || normalizeText(row.poligonalTratada),
        loc: row.localizacaoTratada,
        nucleo: row.nucleo || "",
      });
    }
  }

  // Mapa de medições de campo (Adição/Supressão) para reaproveitar antes de substituir itens antigos
  const workingRows: ExcelParsedServicoRow[] = rows.map((r) => ({ ...r }));
  let replacedLegacyCount = 0;
  let preservedMeasurementsCount = 0;
  const rowsToDelete: Array<{ id: string; expectedVersion: number }> = [];
  const preservedHistoryDrafts: Array<{
    targetRow: ExcelParsedServicoRow;
    oldRowId: string | null;
    seloId: string | null;
    adicaoAnterior: number;
    adicaoNova: number;
    supressaoAnterior: number;
    supressaoNova: number;
    observacao: string;
  }> = [];
  // Se a chave já existe, o upsert de substituição atualizará essa linha.
  // Não a inclua na lista de exclusão, pois isso apagaria o registro recém-atualizado.
  const incomingImportHashes = new Set(workingRows.map((row) => row.importHash));

  const candidateSources =
    params.existingSourcesSnapshot ||
    (await loadExistingActiveFingerprints(supabase)).sources;
  const existingExcelIdByHash = new Map<string, string>();
  if (replacePrevExcel) {
    for (const source of candidateSources) {
      if (
        source.id &&
        source.import_hash &&
        !isLegacySheetSource(source) &&
        !isAppAddedSource(source)
      ) {
        existingExcelIdByHash.set(String(source.import_hash), String(source.id));
      }
    }
  }

  if (replaceLegacy || replacePrevExcel) {
    const existingForUploadedSeals = candidateSources.filter((src) => {
      if (isAppAddedSource(src)) return false;
      const isLegacy = isLegacySheetSource(src);
      if (isLegacy && !replaceLegacy) return false;
      if (!isLegacy && !replacePrevExcel) return false;

      if (src.selo_id && uploadedSeloIds.has(String(src.selo_id))) return true;
      const seloNum =
        String(src.selo_concatenado || "").trim() ||
        `${String(src.coluna_i || "").trim()}${String(src.coluna_j || "").trim()}`;
      if (!src.localizacao_tratada || !seloNum) return false;
      const sKey = buildExcelSealMatchKey(
        String(src.localizacao_tratada || ""),
        String(src.poligonal_tratada || ""),
        seloNum,
      );
      if (uploadedSealKeys.has(sKey)) return true;

      const srcSeloNorm = normalizeSeal(seloNum);
      const srcPolyCore =
        extractPolyCore(String(src.poligonal_tratada || "")) ||
        normalizeText(String(src.poligonal_tratada || ""));
      return uploadedSealSpecs.some((u) => {
        if (u.seloNorm !== srcSeloNorm) return false;
        if (u.polyCore && srcPolyCore && u.polyCore !== srcPolyCore) return false;
        return (
          matchLocFlexible(String(src.localizacao_tratada || ""), u.loc) ||
          (u.nucleo ? matchLocFlexible(String(src.localizacao_tratada || ""), u.nucleo) : false)
        );
      });
    });

    const availableNewRowsBySeloIdAndDesc = new Map<string, ExcelParsedServicoRow[]>();
    const availableNewRowsBySealAndDesc = new Map<string, ExcelParsedServicoRow[]>();
    for (let idx = 0; idx < workingRows.length; idx += 1) {
      const r = workingRows[idx];
      const descNorm = normalizeArea(r.servico);
      const matchedSeloId = rowMatchedSeloIds.get(rows[idx]);
      if (matchedSeloId) {
        const idList = availableNewRowsBySeloIdAndDesc.get(`${matchedSeloId}::${descNorm}`) || [];
        idList.push(r);
        availableNewRowsBySeloIdAndDesc.set(`${matchedSeloId}::${descNorm}`, idList);
      }
      const sealDescKey = `${normalizeSeal(r.seloConcatenado)}::${descNorm}`;
      const list = availableNewRowsBySealAndDesc.get(sealDescKey) || [];
      list.push(r);
      availableNewRowsBySealAndDesc.set(sealDescKey, list);
    }

    for (const oldRow of existingForUploadedSeals) {
      const oldAdicao = round2(Number(oldRow.adicao ?? 0));
      const oldSupressao = round2(Number(oldRow.supressao ?? 0));
      const hasMeasurement = oldAdicao !== 0 || oldSupressao !== 0;

      if (hasMeasurement) {
        const oldSeloNum =
          String(oldRow.selo_concatenado || "").trim() ||
          `${String(oldRow.coluna_i || "").trim()}${String(oldRow.coluna_j || "").trim()}`;
        const descNorm = normalizeArea(String(oldRow.col_o_valor || ""));
        const oldPolyCore =
          extractPolyCore(String(oldRow.poligonal_tratada || "")) ||
          normalizeText(String(oldRow.poligonal_tratada || ""));

        const bySeloIdList = oldRow.selo_id
          ? availableNewRowsBySeloIdAndDesc.get(`${oldRow.selo_id}::${descNorm}`) || []
          : [];
        const bySealList =
          availableNewRowsBySealAndDesc.get(`${normalizeSeal(oldSeloNum)}::${descNorm}`) || [];

        const oldLaudoNorm = normalizeText(String(oldRow.laudo || ""));
        const oldItemNorm = normalizeText(String(oldRow.item_numero || ""));
        const oldSinapiNorm = normalizeText(String(oldRow.codigo_sinapi || ""));
        const hasOldIdentity = Boolean(oldLaudoNorm || oldItemNorm || oldSinapiNorm);

        const matchesOldLocation = (c: ExcelParsedServicoRow) => {
          const cPolyCore =
            extractPolyCore(c.poligonalTratada) || normalizeText(c.poligonalTratada);
          if (oldPolyCore && cPolyCore && oldPolyCore !== cPolyCore) return false;
          return (
            matchLocFlexible(String(oldRow.localizacao_tratada || ""), c.localizacaoTratada) ||
            (c.nucleo
              ? matchLocFlexible(String(oldRow.localizacao_tratada || ""), c.nucleo)
              : false)
          );
        };

        const matchesOldIdentity = (c: ExcelParsedServicoRow) => {
          if (!hasOldIdentity) return false;
          if (oldLaudoNorm && normalizeText(c.laudo || "") !== oldLaudoNorm) return false;
          if (oldItemNorm && normalizeText(c.itemNumero || "") !== oldItemNorm) return false;
          if (oldSinapiNorm && normalizeText(c.codigoSinapi || "") !== oldSinapiNorm) return false;
          return true;
        };

        const targetNew =
          bySeloIdList.find(
            (c) => c.adicao === 0 && c.supressao === 0 && matchesOldIdentity(c),
          ) ||
          bySealList.find(
            (c) =>
              c.adicao === 0 &&
              c.supressao === 0 &&
              matchesOldLocation(c) &&
              matchesOldIdentity(c),
          ) ||
          bySeloIdList.find((c) => c.adicao === 0 && c.supressao === 0) ||
          bySealList.find((c) => c.adicao === 0 && c.supressao === 0 && matchesOldLocation(c));

        if (!targetNew) {
          // Serviço antigo teve medição em campo e não aparece no novo Excel: mantemos para não perder histórico de campo
          continue;
        }

        targetNew.adicao = oldAdicao;
        targetNew.supressao = oldSupressao;
        targetNew.saldo = round3(targetNew.quantidade + oldAdicao - oldSupressao);
        targetNew.valorFinal =
          targetNew.precoUnitario > 0
            ? round2(targetNew.saldo * targetNew.precoUnitario)
            : targetNew.valorFinal;
        const oldLog = String(oldRow.log_registro || "").trim();
        if (oldLog) {
          targetNew.logAlteracao = targetNew.logAlteracao
            ? `${oldLog}\n${targetNew.logAlteracao}`
            : oldLog;
        }
        preservedHistoryDrafts.push({
          targetRow: targetNew,
          oldRowId: oldRow.id ? String(oldRow.id) : null,
          seloId: oldRow.selo_id ? String(oldRow.selo_id) : null,
          adicaoAnterior: 0,
          adicaoNova: oldAdicao,
          supressaoAnterior: 0,
          supressaoNova: oldSupressao,
          observacao: oldRow.id
            ? `Medição preservada do registro ${oldRow.id} (${targetNew.sourceFile})`
            : `Medição preservada na substituição (${targetNew.sourceFile})`,
        });
        preservedMeasurementsCount += 1;
      }

      if (
        oldRow.id &&
        !(
          replacePrevExcel &&
          oldRow.import_hash &&
          incomingImportHashes.has(String(oldRow.import_hash))
        )
      ) {
        rowsToDelete.push({
          id: String(oldRow.id),
          expectedVersion: Number(oldRow.version ?? 1),
        });
      }
    }

  }

  const nowStr = nowTimestampBR();
  const todayStr = todayDateBR();
  const respClean = responsavel.trim() || "Upload PC";

  // Tentativa prioritária: transação SQL atômica única (tudo-ou-nada + histórico de medições)
  const MAX_ATOMIC_RPC_ROWS = 2000;
  if (typeof supabase.rpc === "function" && workingRows.length <= MAX_ATOMIC_RPC_ROWS) {
    const atomicPrepared = workingRows.map((row, idx) => {
      const id =
        (replacePrevExcel ? existingExcelIdByHash.get(row.importHash) : undefined) ||
        generateUuid();
      const matchedSeloId =
        rowMatchedSeloIds.get(rows[idx]) ?? findMatchingSeloId(row, localSelos);
      const dataReg = row.dataVisita || todayStr;
      const logReg =
        row.logAlteracao || `[${nowStr}] ${respClean}: Importado via Excel (${row.sourceFile})`;
      const qtdDisplay = formatNumberBR(row.quantidade, 3);
      const valorFinalDisplay = formatNumberBR(row.valorFinal, 2);
      const payload = {
        id,
        selo_id: matchedSeloId,
        chave_concatenada: row.seloConcatenado || `${row.quadra}${row.unidade}`.trim(),
        coluna_g: row.colunaG,
        poligonal_tratada: row.poligonalTratada,
        localizacao_tratada: row.localizacaoTratada,
        proprietario: row.titular,
        proprietario_coluna: "C",
        coluna_i: row.quadra,
        coluna_j: row.unidade,
        selo_concatenado: row.seloConcatenado,
        col_m_titulo: "Tipo de serviço",
        col_m_valor: row.tipoServico,
        col_o_titulo: "Serviço",
        col_o_valor: row.servico,
        col_p_titulo: "Unidade medida",
        col_p_valor: row.unidadeMedida,
        col_q_titulo: "Quantidade",
        col_q_valor: qtdDisplay,
        col_s_titulo: "Valor total",
        col_s_valor: formatNumberBR(row.valorTotal, 2),
        valor_original: row.valorTotal,
        col_w_titulo: "Valor final",
        col_w_valor: valorFinalDisplay,
        valor_final: row.valorFinal,
        adicao: row.adicao,
        adicao_titulo: "Adição",
        supressao: row.supressao,
        supressao_titulo: "Supressão",
        data_registro: dataReg,
        log_registro: logReg,
        laudo: row.laudo,
        item_numero: row.itemNumero,
        codigo_sinapi: row.codigoSinapi,
        preco_unitario: row.precoUnitario > 0 ? row.precoUnitario : null,
        import_hash: row.importHash,
      };
      return {
        row,
        id,
        matchedSeloId,
        dataReg,
        logReg,
        qtdDisplay,
        valorFinalDisplay,
        payload,
      };
    });

    const idByTargetRow = new Map<ExcelParsedServicoRow, { id: string; seloId: string | null }>();
    for (const p of atomicPrepared) {
      idByTargetRow.set(p.row, { id: p.id, seloId: p.matchedSeloId });
    }

    const rpcHistory = preservedHistoryDrafts.map((h) => {
      const target = idByTargetRow.get(h.targetRow);
      return {
        servico_id: target?.id || null,
        selo_id: target?.seloId || h.seloId || null,
        client_op_id: generateUuid(),
        adicao_anterior: h.adicaoAnterior,
        adicao_nova: h.adicaoNova,
        supressao_anterior: h.supressaoAnterior,
        supressao_nova: h.supressaoNova,
        observacao: h.observacao,
      };
    });

    const { data: rpcData, error: rpcError } = await supabase.rpc(
      "excel_aplicar_lote_servicos",
      {
        p_rows: atomicPrepared.map((p) => p.payload),
        p_delete_items: rowsToDelete.map((r) => ({
          id: r.id,
          expected_version: r.expectedVersion,
        })),
        p_replace_existing: replacePrevExcel,
        p_responsavel: respClean,
        p_history_items: rpcHistory,
      },
    );

    if (!rpcError && rpcData && typeof rpcData === "object") {
      const resObj = rpcData as {
        ok?: boolean;
        inserted_ids?: unknown[];
        upserted_rows?: Array<{ id?: string; import_hash?: string }>;
        deleted_ids?: unknown[];
        history_count?: number;
      };
      const returnedIdByHash = new Map<string, string>();
      if (Array.isArray(resObj.upserted_rows)) {
        for (const item of resObj.upserted_rows) {
          if (item?.import_hash && item?.id) {
            returnedIdByHash.set(String(item.import_hash), String(item.id));
          }
        }
      }
      const insertedIdSet = new Set(
        (Array.isArray(resObj.inserted_ids) ? resObj.inserted_ids : []).map((id) => String(id)),
      );
      const deletedIds = (Array.isArray(resObj.deleted_ids) ? resObj.deleted_ids : []).map((id) =>
        String(id),
      );

      const persistedItems: ServicoSeloItem[] = [];
      let atomicSkipped = 0;
      for (const p of atomicPrepared) {
        const persistedId = returnedIdByHash.get(p.row.importHash) || p.id;
        if (
          !returnedIdByHash.has(p.row.importHash) &&
          !insertedIdSet.has(p.id)
        ) {
          atomicSkipped += 1;
          continue;
        }
        persistedItems.push({
          id: persistedId,
          selo_id: p.matchedSeloId,
          rowNumber: 0,
          colunaG: p.row.colunaG,
          poligonalTratada: p.row.poligonalTratada,
          localizacaoTratada: p.row.localizacaoTratada,
          proprietario: p.row.titular,
          proprietarioColuna: "C",
          colunaI: p.row.quadra,
          colunaJ: p.row.unidade,
          seloConcatenado: p.row.seloConcatenado,
          chaveConcatenada: p.row.seloConcatenado,
          colM: {
            coluna: "M",
            titulo: "Tipo de serviço",
            valor: p.row.tipoServico,
            valorFormatado: p.row.tipoServico,
          },
          colO: {
            coluna: "O",
            titulo: "Serviço",
            valor: p.row.servico,
            valorFormatado: p.row.servico,
          },
          colP: {
            coluna: "P",
            titulo: "Unidade medida",
            valor: p.row.unidadeMedida,
            valorFormatado: p.row.unidadeMedida,
          },
          colQ: {
            coluna: "Q",
            titulo: "Quantidade",
            valor: p.row.quantidade,
            valorFormatado: p.qtdDisplay,
          },
          colS: {
            coluna: "S",
            titulo: "Valor total",
            valor: p.row.valorTotal,
            valorFormatado: formatNumberBR(p.row.valorTotal, 2),
          },
          valorOriginal: p.row.valorTotal,
          colW: {
            coluna: "W",
            titulo: "Valor final",
            valor: p.row.valorFinal,
            valorFormatado: p.valorFinalDisplay,
          },
          valorFinal: parseMoneyValue(p.row.valorFinal),
          adicao: p.row.adicao,
          adicaoTitulo: "Adição",
          supressao: p.row.supressao,
          supressaoTitulo: "Supressão",
          dataRegistro: p.dataReg,
          logRegistro: p.logReg,
          laudo: p.row.laudo || null,
          itemNumero: p.row.itemNumero || null,
          codigoSinapi: p.row.codigoSinapi || null,
          precoUnitario: p.row.precoUnitario > 0 ? p.row.precoUnitario : null,
          importHash: p.row.importHash || null,
          version: 1,
          updated_at: new Date().toISOString(),
        });
      }

      if (persistedItems.length > 0) {
        await db.servicos_selos.bulkPut(persistedItems.map(toServicoSeloRecord));
      }
      if (deletedIds.length > 0) {
        await db.servicos_selos.bulkDelete(deletedIds);
      }

      onProgress?.({ sent: workingRows.length, total: workingRows.length });

      return {
        insertedCount: persistedItems.length,
        replacedLegacyCount: deletedIds.length,
        preservedMeasurementsCount,
        skippedByConstraintCount: atomicSkipped,
        failedChunks: 0,
        atomicTransactionUsed: true,
        historyRecordedCount: Number(resObj.history_count ?? 0),
      };
    }

    if (rpcError) {
      const rpcMsg = String(rpcError.message || "");
      const rpcCode = String((rpcError as { code?: string }).code || "");
      const rpcMissing =
        rpcCode === "PGRST202" ||
        rpcCode === "42883" ||
        /excel_aplicar_lote_servicos|could not find the function/i.test(rpcMsg);
      if (!rpcMissing) {
        // Falha real dentro da transação SQL: rollback automático garantido pelo PostgreSQL
        return {
          insertedCount: 0,
          replacedLegacyCount: 0,
          preservedMeasurementsCount: 0,
          skippedByConstraintCount: 0,
          failedChunks: 1,
          errorMessage: `Importação revertida integralmente (nenhum registro foi alterado): ${rpcMsg}`,
          atomicTransactionUsed: true,
        };
      }
    }
  }

  const chunkSize = 200;

  let insertedCount = 0;
  let skippedByConstraintCount = 0;
  let failedChunks = 0;
  let lastErrorMessage: string | undefined;

  let supportsExtendedCols = true;
  let supportsSinapiCol = true;
  let supportsPrecoUnitarioCol = true;
  let supportsColW = true;

  for (let start = 0; start < workingRows.length; start += chunkSize) {
    const chunk = workingRows.slice(start, start + chunkSize);

    const prepared = chunk.map((row, idx) => {
      // Reutiliza o ID remoto quando a linha corrigida conserva a identidade/hash.
      // Isso mantém o cache local alinhado ao registro atualizado no Supabase.
      const id =
        (replacePrevExcel ? existingExcelIdByHash.get(row.importHash) : undefined) ||
        generateUuid();
      const matchedSeloId =
        rowMatchedSeloIds.get(rows[start + idx]) ?? findMatchingSeloId(row, localSelos);
      const dataReg = row.dataVisita || todayStr;
      const logReg =
        row.logAlteracao || `[${nowStr}] ${respClean}: Importado via Excel (${row.sourceFile})`;
      const qtdDisplay = formatNumberBR(row.quantidade, 3);
      const valorFinalDisplay = formatNumberBR(row.valorFinal, 2);

      const basePayload = {
        id,
        legacy_row_number: null as number | null,
        selo_id: matchedSeloId,
        chave_concatenada: row.seloConcatenado || `${row.quadra}${row.unidade}`.trim(),
        coluna_g: row.colunaG,
        poligonal_tratada: row.poligonalTratada,
        localizacao_tratada: row.localizacaoTratada,
        proprietario: row.titular,
        proprietario_coluna: "C",
        coluna_i: row.quadra,
        coluna_j: row.unidade,
        selo_concatenado: row.seloConcatenado,
        col_m_titulo: "Tipo de serviço",
        col_m_valor: row.tipoServico,
        col_o_titulo: "Serviço",
        col_o_valor: row.servico,
        col_p_titulo: "Unidade medida",
        col_p_valor: row.unidadeMedida,
        col_q_titulo: "Quantidade",
        col_q_valor: qtdDisplay,
        col_s_titulo: "Valor total",
        col_s_valor: formatNumberBR(row.valorTotal, 2),
        valor_original: row.valorTotal,
        adicao: row.adicao,
        adicao_titulo: "Adição",
        supressao: row.supressao,
        supressao_titulo: "Supressão",
        data_registro: dataReg,
        log_registro: logReg,
      };

      const withColW = supportsColW
        ? {
            ...basePayload,
            col_w_titulo: "Valor final",
            col_w_valor: valorFinalDisplay,
            valor_final: row.valorFinal,
          }
        : basePayload;

      return {
        row,
        id,
        matchedSeloId,
        dataReg,
        logReg,
        qtdDisplay,
        valorFinalDisplay,
        basePayload,
        withColW,
      };
    });

    let insertedIds: Set<string> | null = null;
    let chunkError: string | null = null;

    for (let attempt = 0; attempt < 4 && !insertedIds && !chunkError; attempt += 1) {
      const payloadList = prepared.map((p) => {
        const base = supportsColW ? p.withColW : p.basePayload;
        const withHash: Record<string, unknown> = { ...base, import_hash: p.row.importHash };
        if (supportsExtendedCols) {
          withHash.laudo = p.row.laudo;
          withHash.item_numero = p.row.itemNumero;
        }
        if (supportsSinapiCol) {
          withHash.codigo_sinapi = p.row.codigoSinapi;
        }
        if (supportsPrecoUnitarioCol && p.row.precoUnitario > 0) {
          withHash.preco_unitario = p.row.precoUnitario;
        }
        return withHash;
      });
      const { data, error } = await supabase
        .from("servicos_selos")
        .upsert(payloadList, {
          onConflict: "import_hash",
          // Em substituição, atualiza o registro que já possui a mesma identidade.
          // No fluxo normal, mantém a importação idempotente sem sobrescrever dados existentes.
          ignoreDuplicates: !replacePrevExcel,
        })
        .select("id");

      if (!error) {
        insertedIds = new Set((data || []).map((d: { id: string }) => String(d.id)));
        break;
      }

      if (/import_hash|on conflict|constraint/i.test(error.message)) {
        chunkError =
          "Importação cancelada: import_hash precisa existir e ter um índice único (UNIQUE) sem cláusula WHERE. Índices parciais não são compatíveis com o upsert idempotente. Execute a definição atual de supabase/schema.sql no Supabase e tente novamente.";
      } else if (supportsPrecoUnitarioCol && /preco_unitario/i.test(error.message)) {
        supportsPrecoUnitarioCol = false;
      } else if (supportsSinapiCol && /codigo_sinapi/i.test(error.message)) {
        supportsSinapiCol = false;
      } else if (supportsExtendedCols && /laudo|item_numero/i.test(error.message)) {
        supportsExtendedCols = false;
      } else if (supportsColW && /col_w_|valor_final/i.test(error.message)) {
        supportsColW = false;
      } else {
        chunkError = error.message;
      }
    }

    if (!insertedIds && !chunkError) {
      chunkError = "Importação cancelada: não foi possível confirmar a gravação idempotente.";
    }

    if (chunkError) {
      failedChunks += 1;
      lastErrorMessage = chunkError;
    } else if (insertedIds) {
      const persistedItems: ServicoSeloItem[] = [];
      for (const p of prepared) {
        if (!insertedIds.has(p.id)) {
          skippedByConstraintCount += 1;
          continue;
        }
        insertedCount += 1;
        persistedItems.push({
          id: p.id,
          selo_id: p.matchedSeloId,
          rowNumber: 0,
          colunaG: p.row.colunaG,
          poligonalTratada: p.row.poligonalTratada,
          localizacaoTratada: p.row.localizacaoTratada,
          proprietario: p.row.titular,
          proprietarioColuna: "C",
          colunaI: p.row.quadra,
          colunaJ: p.row.unidade,
          seloConcatenado: p.row.seloConcatenado,
          chaveConcatenada: p.row.seloConcatenado,
          colM: {
            coluna: "M",
            titulo: "Tipo de serviço",
            valor: p.row.tipoServico,
            valorFormatado: p.row.tipoServico,
          },
          colO: {
            coluna: "O",
            titulo: "Serviço",
            valor: p.row.servico,
            valorFormatado: p.row.servico,
          },
          colP: {
            coluna: "P",
            titulo: "Unidade medida",
            valor: p.row.unidadeMedida,
            valorFormatado: p.row.unidadeMedida,
          },
          colQ: {
            coluna: "Q",
            titulo: "Quantidade",
            valor: p.row.quantidade,
            valorFormatado: p.qtdDisplay,
          },
          colS: {
            coluna: "S",
            titulo: "Valor total",
            valor: p.row.valorTotal,
            valorFormatado: formatNumberBR(p.row.valorTotal, 2),
          },
          valorOriginal: p.row.valorTotal,
          colW: {
            coluna: "W",
            titulo: "Valor final",
            valor: p.row.valorFinal,
            valorFormatado: p.valorFinalDisplay,
          },
          valorFinal: parseMoneyValue(p.row.valorFinal),
          adicao: p.row.adicao,
          adicaoTitulo: "Adição",
          supressao: p.row.supressao,
          supressaoTitulo: "Supressão",
          dataRegistro: p.dataReg,
          logRegistro: p.logReg,
          laudo: p.row.laudo || null,
          itemNumero: p.row.itemNumero || null,
          codigoSinapi: p.row.codigoSinapi || null,
          precoUnitario: p.row.precoUnitario > 0 ? p.row.precoUnitario : null,
          importHash: p.row.importHash || null,
          version: 1,
          updated_at: new Date().toISOString(),
        });
      }

      if (persistedItems.length > 0) {
        await db.servicos_selos.bulkPut(persistedItems.map(toServicoSeloRecord));
      }
    }

    onProgress?.({
      sent: Math.min(start + chunk.length, workingRows.length),
      total: workingRows.length,
    });
  }

  if (rowsToDelete.length > 0) {
    if (failedChunks > 0) {
      lastErrorMessage = `${lastErrorMessage || "Falha na importação."} Os registros anteriores foram mantidos porque nem todos os novos itens foram gravados.`;
    } else {
      const deleteChunkSize = 50;
      for (let i = 0; i < rowsToDelete.length; i += deleteChunkSize) {
        const chunk = rowsToDelete.slice(i, i + deleteChunkSize);
        const versionFilter = chunk
          .map((row) => `and(id.eq.${row.id},version.eq.${row.expectedVersion})`)
          .join(",");
        const { data: deletedRows, error: delErr } = await supabase
          .from("servicos_selos")
          .delete()
          .or(versionFilter)
          .select("id");
        if (delErr) {
          failedChunks += 1;
          lastErrorMessage = `Substituição interrompida no Supabase (${delErr.message}). Os itens novos foram gravados; os registros antigos restantes foram mantidos.`;
          break;
        }
        const deletedIds = (deletedRows || []).map((row: { id: string }) => String(row.id));
        if (deletedIds.length > 0) {
          await db.servicos_selos.bulkDelete(deletedIds);
          replacedLegacyCount += deletedIds.length;
        }
        if (deletedIds.length !== chunk.length) {
          failedChunks += 1;
          lastErrorMessage =
            "Substituição interrompida porque um ou mais registros antigos mudaram desde a verificação. Os itens novos foram gravados; execute uma nova auditoria/importação para revisar o restante.";
          break;
        }
      }
    }
  }

  return {
    insertedCount,
    replacedLegacyCount,
    preservedMeasurementsCount,
    skippedByConstraintCount,
    failedChunks,
    errorMessage: lastErrorMessage,
  };
}

