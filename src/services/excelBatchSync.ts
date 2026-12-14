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
  extractBaseKeyFromExistingRow,
  formatNumberBR,
  isAppAddedSource,
  isLegacySheetSource,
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

function normalizeLocationFuzzyRoman(locNorm: string): string {
  return locNorm
    .replace(/^\d+\s+/, "")
    .replace(/\biii\b/g, "3")
    .replace(/\bii\b/g, "2")
    .replace(/\biv\b/g, "4")
    .replace(/\bi\b/g, "1")
    .trim();
}

function matchLocFlexible(locA: string, locB: string): boolean {
  const normA = normalizeArea(locA);
  const normB = normalizeArea(locB);
  if (!normA || !normB) return false;
  if (normA === normB) return true;
  const fuzzyA = normalizeLocationFuzzyRoman(normA);
  const fuzzyB = normalizeLocationFuzzyRoman(normB);
  if (fuzzyA && fuzzyB && fuzzyA === fuzzyB) return true;

  const numsA = fuzzyA.match(/\b\d+\b/g) || [];
  const numsB = fuzzyB.match(/\b\d+\b/g) || [];
  if (numsA.length > 0 && numsB.length > 0 && numsA[0] !== numsB[0]) {
    return false;
  }

  if (fuzzyA.length >= 4 && fuzzyB.length >= 4 && (fuzzyA.includes(fuzzyB) || fuzzyB.includes(fuzzyA))) {
    return true;
  }
  return false;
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

      while (true) {
        const selectCols = includeImportHash
          ? "id, selo_id, legacy_row_number, localizacao_tratada, poligonal_tratada, selo_concatenado, coluna_i, coluna_j, proprietario_coluna, col_m_valor, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, adicao, supressao, data_registro, log_registro, import_hash"
          : "id, selo_id, legacy_row_number, localizacao_tratada, poligonal_tratada, selo_concatenado, coluna_i, coluna_j, proprietario_coluna, col_m_valor, col_o_valor, col_p_titulo, col_p_valor, col_q_titulo, col_q_valor, adicao, supressao, data_registro, log_registro";

        const { data, error } = await supabase
          .from("servicos_selos")
          .select(selectCols)
          .range(from, from + pageSize - 1);

        if (error) {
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
        adicao: local.adicao ?? 0,
        supressao: local.supressao ?? 0,
        data_registro: local.dataRegistro || "",
        log_registro: local.logRegistro || "",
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

  const candidateSources =
    params.existingSourcesSnapshot ||
    (await loadExistingActiveFingerprints(supabase)).sources;

  const deletedOldIds = new Set<string>();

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

    const idsToDelete: string[] = [];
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

        const targetNew =
          bySeloIdList.find((c) => c.adicao === 0 && c.supressao === 0) ||
          bySealList.find((c) => {
            if (c.adicao !== 0 || c.supressao !== 0) return false;
            const cPolyCore =
              extractPolyCore(c.poligonalTratada) || normalizeText(c.poligonalTratada);
            if (oldPolyCore && cPolyCore && oldPolyCore !== cPolyCore) return false;
            return (
              matchLocFlexible(String(oldRow.localizacao_tratada || ""), c.localizacaoTratada) ||
              (c.nucleo
                ? matchLocFlexible(String(oldRow.localizacao_tratada || ""), c.nucleo)
                : false)
            );
          });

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
        preservedMeasurementsCount += 1;
      }

      if (oldRow.id) {
        idsToDelete.push(String(oldRow.id));
        deletedOldIds.add(String(oldRow.id));
      }
    }

    if (idsToDelete.length > 0) {
      const delChunkSize = 150;
      for (let i = 0; i < idsToDelete.length; i += delChunkSize) {
        const delChunk = idsToDelete.slice(i, i + delChunkSize);
        const { error: delErr } = await supabase
          .from("servicos_selos")
          .delete()
          .in("id", delChunk);
        if (delErr) {
          throw new Error(
            `Não foi possível substituir os itens antigos da Planilha Google no Supabase (${delErr.message}). Confirme que seu perfil tem papel de administrador.`,
          );
        }
        await db.servicos_selos.bulkDelete(delChunk);
        replacedLegacyCount += delChunk.length;
      }
    }
  }

  // Índice defensivo das chaves já existentes para o fallback caso `import_hash` ainda não exista no Supabase
  const activeBaseCounts = new Map<string, number>();
  const activeImportHashes = new Set<string>();
  for (const src of candidateSources) {
    if (src.id && deletedOldIds.has(String(src.id))) continue;
    if (replaceLegacy && isLegacySheetSource(src)) continue;
    if (src.import_hash) activeImportHashes.add(String(src.import_hash));
    const bKey = extractBaseKeyFromExistingRow(src);
    activeBaseCounts.set(bKey, (activeBaseCounts.get(bKey) ?? 0) + 1);
  }
  const fallbackInsertedCounters = new Map<string, number>();

  const chunkSize = 200;
  const nowStr = nowTimestampBR();
  const todayStr = todayDateBR();
  const respClean = responsavel.trim() || "Upload PC";

  let insertedCount = 0;
  let skippedByConstraintCount = 0;
  let failedChunks = 0;
  let lastErrorMessage: string | undefined;

  let supportsExtendedCols = true;
  let supportsColW = true;

  for (let start = 0; start < workingRows.length; start += chunkSize) {
    const chunk = workingRows.slice(start, start + chunkSize);

    const prepared = chunk.map((row, idx) => {
      const id = generateUuid();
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

      const withExtended = supportsExtendedCols
        ? {
            ...withColW,
            laudo: row.laudo,
            item_numero: row.itemNumero,
            import_hash: row.importHash,
          }
        : withColW;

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
        withExtended,
      };
    });

    let insertedIds: Set<string> | null = null;
    let chunkError: string | null = null;

    if (supportsExtendedCols) {
      const { data, error } = await supabase
        .from("servicos_selos")
        .upsert(
          prepared.map((p) => p.withExtended),
          { onConflict: "import_hash", ignoreDuplicates: true },
        )
        .select("id");

      if (!error) {
        insertedIds = new Set((data || []).map((d: { id: string }) => String(d.id)));
      } else if (/import_hash|laudo|item_numero|on conflict|constraint/i.test(error.message)) {
        supportsExtendedCols = false;
      } else if (/col_w_|valor_final/i.test(error.message)) {
        supportsColW = false;
      } else {
        chunkError = error.message;
      }
    }

    if (!insertedIds && !chunkError) {
      const filteredForFallback = prepared.filter((p) => {
        if (p.row.importHash && activeImportHashes.has(p.row.importHash)) return false;
        const nextOcc = (fallbackInsertedCounters.get(p.row.baseKey) ?? 0) + 1;
        fallbackInsertedCounters.set(p.row.baseKey, nextOcc);
        const existingCount = activeBaseCounts.get(p.row.baseKey) ?? 0;
        return nextOcc > existingCount;
      });
      if (filteredForFallback.length === 0) {
        insertedIds = new Set<string>();
      } else {
        const payloadList = filteredForFallback.map((p) =>
          supportsColW ? p.withColW : p.basePayload,
        );
        const res = await supabase.from("servicos_selos").insert(payloadList).select("id");
        if (res.error && supportsColW && /col_w_|valor_final/i.test(res.error.message)) {
          supportsColW = false;
          const retry = await supabase
            .from("servicos_selos")
            .insert(filteredForFallback.map((p) => p.basePayload))
            .select("id");
          if (retry.error) {
            chunkError = retry.error.message;
          } else {
            insertedIds = new Set((retry.data || []).map((d: { id: string }) => String(d.id)));
          }
        } else if (res.error) {
          chunkError = res.error.message;
        } else {
          insertedIds = new Set((res.data || []).map((d: { id: string }) => String(d.id)));
        }
      }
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

  return {
    insertedCount,
    replacedLegacyCount,
    preservedMeasurementsCount,
    skippedByConstraintCount,
    failedChunks,
    errorMessage: lastErrorMessage,
  };
}

