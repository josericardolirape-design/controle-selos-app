import { normalizeArea, normalizeSeal, normalizeText } from "../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
import { locationsAliasMatch, round2, round3 } from "./excelServicosBatch";
import { getServicoOrigemInfo, isRowAppAdded } from "./servicosFinancials";
import {
  createCanonicalSealLookupIndex,
  getItemQtdPrevista,
  getItemValorFinal,
  resolveCanonicalServicoSeal,
} from "./servicosGroup";

export interface DedupCandidateRow extends ServicoSeloItem {
  importHash?: string | null;
  laudo?: string | null;
  itemNumero?: string | null;
  codigoSinapi?: string | null;
}

export interface DedupSurvivorPatch {
  id: string;
  expected_version: number;
  selo_id?: string | null;
  localizacao_tratada?: string;
  poligonal_tratada?: string;
  selo_concatenado?: string;
  adicao?: number;
  supressao?: number;
  data_registro?: string;
  log_registro?: string;
  valor_final?: number | null;
  col_w_titulo?: string;
  col_w_valor?: string;
  localItemPatch: Partial<ServicoSeloItem>;
}

export interface DedupAffectedSealSummary {
  key: string;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  keptCount: number;
  deleteCount: number;
  reviewCount: number;
  googleVsExcelCount: number;
  repeatedBatchCount: number;
}

export interface ServicosDedupPlan {
  totalScanned: number;
  totalValidSeals: number;
  affectedSealsCount: number;
  duplicateRowsToDelete: number;
  reviewRequiredRowsCount: number;
  googleVsExcelCount: number;
  repeatedBatchCount: number;
  normalizationFixesCount: number;
  deleteIds: string[];
  deleteVersions: Record<string, number>;
  survivorPatches: DedupSurvivorPatch[];
  sealSamples: DedupAffectedSealSummary[];
  sqlPreview: string;
}

export function findPossibleManualServiceDuplicates(params: {
  servicos: ServicoSeloItem[];
  localizacao: string;
  poligonal: string;
  numeroSelo: string;
  tipoServico: string;
  servico: string;
  quantidade: number;
}): ServicoSeloItem[] {
  const targetSeal = normalizeSeal(params.numeroSelo);
  const targetPoly =
    extractPolyCore(params.poligonal) || normalizeText(params.poligonal);
  const targetType = normalizeArea(params.tipoServico);
  const targetDescription = normalizeArea(params.servico);
  const targetQuantity = round3(params.quantidade);

  if (!targetSeal || !targetPoly || !targetType || !targetDescription) return [];

  return params.servicos.filter((row) => {
    const rowPoly =
      extractPolyCore(row.poligonalTratada || "") ||
      normalizeText(row.poligonalTratada || "");
    return (
      locationsAliasMatch(row.localizacaoTratada || "", params.localizacao) &&
      normalizeSeal(row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`) ===
        targetSeal &&
      rowPoly === targetPoly &&
      normalizeArea(row.colM?.valorFormatado || "") === targetType &&
      normalizeArea(row.colO?.valorFormatado || "") === targetDescription &&
      round3(getItemQtdPrevista(row)) === targetQuantity
    );
  });
}

function extractImportFileTag(log: string | undefined): string {
  const m = String(log || "").match(/Importado via Excel(?:\s*\(([^)]+)\))?/i);
  return m?.[1]?.trim().toLowerCase() || "";
}

function extractExplicitImportOccurrence(importHash: string | null | undefined): number | null {
  const m = String(importHash || "").trim().match(/#(\d+)$/);
  if (!m) return null;
  const parsed = Number(m[1]);
  return Number.isFinite(parsed) && parsed > 0 ? parsed : null;
}

function scoreSurvivorPriority(
  row: DedupCandidateRow,
  canonicalLoc: string,
  canonicalPoly: string,
): number {
  let score = 0;
  const origin = getServicoOrigemInfo(row);
  if (origin.kind === "excel") score += 10000;
  else if (origin.kind === "app") score += 5000;
  else score += 1000;

  if (Number(row.adicao ?? 0) !== 0 || Number(row.supressao ?? 0) !== 0) {
    score += 2000;
  }
  if (row.selo_id) score += 500;
  if (getItemValorFinal(row) !== null) score += 300;
  if (String(row.proprietario || "").trim()) score += 100;
  if (row.importHash) score += 50;

  if (normalizeArea(row.localizacaoTratada || "") === normalizeArea(canonicalLoc)) {
    score += 30;
  }
  const rowPolyCore = extractPolyCore(row.poligonalTratada || "") || normalizeText(row.poligonalTratada || "");
  const canPolyCore = extractPolyCore(canonicalPoly) || normalizeText(canonicalPoly);
  if (rowPolyCore && canPolyCore && rowPolyCore === canPolyCore) {
    score += 20;
  }
  return score;
}

function compareCandidatesForSurvivor(
  a: DedupCandidateRow,
  b: DedupCandidateRow,
  canonicalLoc: string,
  canonicalPoly: string,
): number {
  const scoreDiff =
    scoreSurvivorPriority(b, canonicalLoc, canonicalPoly) -
    scoreSurvivorPriority(a, canonicalLoc, canonicalPoly);
  if (scoreDiff !== 0) return scoreDiff;
  return String(b.updated_at || "").localeCompare(String(a.updated_at || ""));
}

function mergeLogsSafely(baseLog: string, incomingLog: string): string {
  const baseLines = String(baseLog || "")
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const existingSet = new Set(baseLines);
  const extraLines = String(incomingLog || "")
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(
      (l) =>
        Boolean(l) &&
        !existingSet.has(l) &&
        (!/importado via excel/i.test(l) || baseLines.length === 0),
    );
  return [...extraLines, ...baseLines].join("\n");
}

function buildRowServiceMatchTuple(row: DedupCandidateRow): {
  tipoNorm: string;
  descNorm: string;
  laudoNorm: string;
  itemNorm: string;
  sinapiNorm: string;
  qtdFixed: string;
  serviceKey: string;
} {
  const tipoNorm = normalizeArea(row.colM?.valorFormatado || "");
  const descNorm = normalizeArea(row.colO?.valorFormatado || "");
  const laudoNorm = normalizeText(row.laudo || "");
  const itemNorm = normalizeText(row.itemNumero || "");
  const sinapiNorm = normalizeText(row.codigoSinapi || "");
  const qtd = isRowAppAdded(row) ? 0 : Math.max(0, round3(getItemQtdPrevista(row)));
  const qtdFixed = qtd.toFixed(3);
  const extSuffix =
    laudoNorm || itemNorm || sinapiNorm
      ? `::l:${laudoNorm}::i:${itemNorm}::s:${sinapiNorm}`
      : "";
  // Identidade unificada com excelServicosBatch: quantidade não separa revisões do mesmo serviço.
  return {
    tipoNorm,
    descNorm,
    laudoNorm,
    itemNorm,
    sinapiNorm,
    qtdFixed,
    serviceKey: `${tipoNorm}::${descNorm}${extSuffix}`,
  };
}

function buildSqlFallbackForPlan(
  deleteIds: string[],
  deleteVersions: Record<string, number>,
  survivorPatches: DedupSurvivorPatch[],
): string {
  if (deleteIds.length === 0) {
    return "-- Nenhum registro duplicado encontrado para remoção.";
  }
  if (survivorPatches.length > 0) {
    return "-- SQL manual indisponível: este plano exige atualizar sobreviventes antes de excluir. Use a execução protegida no aplicativo.";
  }
  const sampleIds = deleteIds.slice(0, 500);
  const versionedIds = sampleIds
    .map((id) => `('${id.replace(/'/g, "")}', ${deleteVersions[id] ?? 1})`)
    .join(", ");
  const truncationNote =
    deleteIds.length > sampleIds.length
      ? `\n-- Mostrando os primeiros ${sampleIds.length} de ${deleteIds.length} IDs duplicados. Use o botão "Remover duplicados agora" no aplicativo para limpar todos automaticamente.`
      : "";
  return `-- Remoção apenas se os registros ainda tiverem as versões verificadas pela auditoria${truncationNote}\nDELETE FROM public.servicos_selos\nWHERE (id, version) IN (${versionedIds});`;
}

export function buildServicosDedupPlan(params: {
  servicos: DedupCandidateRow[];
  areas?: AreaItem[];
  selosReferencia?: SeloItem[];
}): ServicosDedupPlan {
  const sealIndex = createCanonicalSealLookupIndex(
    params.areas ?? [],
    params.selosReferencia ?? [],
  );

  interface BucketGroup {
    key: string;
    numeroSelo: string;
    localizacao: string;
    poligonal: string;
    matchedSeloId: string | null;
    rows: DedupCandidateRow[];
  }

  const sealBuckets = new Map<string, BucketGroup>();

  const emptySealKey = `${normalizeArea("Sem localização")}::-::${normalizeSeal("Sem selo")}`;

  for (const row of params.servicos) {
    if (!row.id) continue;
    const resolved = resolveCanonicalServicoSeal(row, sealIndex);
    if (!resolved.key || resolved.key === emptySealKey) continue;

    let bucket = sealBuckets.get(resolved.key);
    if (!bucket) {
      bucket = {
        key: resolved.key,
        numeroSelo: resolved.numeroSelo,
        localizacao: resolved.localizacao,
        poligonal: resolved.poligonal,
        matchedSeloId: resolved.matchedSelo?.id ?? null,
        rows: [],
      };
      sealBuckets.set(resolved.key, bucket);
    }
    bucket.rows.push(row);
  }

  const deleteIdSet = new Set<string>();
  const deleteVersions: Record<string, number> = {};
  const survivorPatches: DedupSurvivorPatch[] = [];
  const sealSamples: DedupAffectedSealSummary[] = [];
  let googleVsExcelCount = 0;
  let repeatedBatchCount = 0;
  let normalizationFixesCount = 0;

  for (const bucket of sealBuckets.values()) {
    const excelRows: DedupCandidateRow[] = [];
    const planilhaRows: DedupCandidateRow[] = [];
    const appRows: DedupCandidateRow[] = [];

    for (const r of bucket.rows) {
      const origin = getServicoOrigemInfo(r);
      if (origin.kind === "excel") excelRows.push(r);
      else if (origin.kind === "planilha") planilhaRows.push(r);
      else appRows.push(r);
    }

    const activeStateById = new Map<
      string,
      {
        row: DedupCandidateRow;
        adicao: number;
        supressao: number;
        dataRegistro: string;
        logRegistro: string;
        valorFinal: number | null;
        colW: ServicoSeloItem["colW"] | undefined;
        selo_id: string | null;
        modified: boolean;
      }
    >();

    for (const r of bucket.rows) {
      activeStateById.set(r.id!, {
        row: r,
        adicao: round2(Number(r.adicao ?? 0)),
        supressao: round2(Number(r.supressao ?? 0)),
        dataRegistro: String(r.dataRegistro || ""),
        logRegistro: String(r.logRegistro || ""),
        valorFinal: getItemValorFinal(r),
        colW: r.colW,
        selo_id: r.selo_id ?? null,
        modified: false,
      });
    }

    const absorbDuplicateOntoSurvivor = (
      survivorId: string,
      dupId: string,
    ): boolean => {
      const surv = activeStateById.get(survivorId);
      const dup = activeStateById.get(dupId);
      if (!surv || !dup) return false;

      const dupHasMeasure = dup.adicao !== 0 || dup.supressao !== 0;
      const survHasMeasure = surv.adicao !== 0 || surv.supressao !== 0;
      if (dupHasMeasure && survHasMeasure) return false;

      if (dupHasMeasure && !survHasMeasure) {
        surv.adicao = dup.adicao;
        surv.supressao = dup.supressao;
        if (dup.dataRegistro) surv.dataRegistro = dup.dataRegistro;
        surv.modified = true;
      }

      if (dup.logRegistro) {
        const mergedLog = mergeLogsSafely(surv.logRegistro, dup.logRegistro);
        if (mergedLog !== surv.logRegistro) {
          surv.logRegistro = mergedLog;
          surv.modified = true;
        }
      }

      if (!surv.selo_id && (dup.selo_id || bucket.matchedSeloId)) {
        surv.selo_id = dup.selo_id || bucket.matchedSeloId;
        surv.modified = true;
      }

      if (surv.valorFinal === null && dup.valorFinal !== null) {
        surv.valorFinal = dup.valorFinal;
        surv.colW = dup.colW;
        surv.modified = true;
      }

      return true;
    };

    const sealDeletedIds = new Set<string>();
    const sealReviewIds = new Set<string>();
    let sealGoogleVsExcel = 0;
    let sealRepeatedBatch = 0;

    // 1. Prioridade absoluta Excel sobre Planilha Google dentro do mesmo selo
    if (excelRows.length > 0 && planilhaRows.length > 0) {
      const absorbedExcelIds = new Set<string>();
      for (const pRow of planilhaRows) {
        const pTuple = buildRowServiceMatchTuple(pRow);
        if (!pTuple.descNorm) continue;

        const hasCompatibleIdentity = (eTuple: ReturnType<typeof buildRowServiceMatchTuple>) => {
          if (pTuple.laudoNorm && eTuple.laudoNorm && pTuple.laudoNorm !== eTuple.laudoNorm) {
            return false;
          }
          if (pTuple.itemNorm && eTuple.itemNorm && pTuple.itemNorm !== eTuple.itemNorm) {
            return false;
          }
          if (pTuple.sinapiNorm && eTuple.sinapiNorm && pTuple.sinapiNorm !== eTuple.sinapiNorm) {
            return false;
          }
          return true;
        };

        const hasExactIdentity = (eTuple: ReturnType<typeof buildRowServiceMatchTuple>) => {
          if (!pTuple.laudoNorm && !pTuple.itemNorm && !pTuple.sinapiNorm) return false;
          return (
            pTuple.laudoNorm === eTuple.laudoNorm &&
            pTuple.itemNorm === eTuple.itemNorm &&
            pTuple.sinapiNorm === eTuple.sinapiNorm
          );
        };

        const matchingExcel =
          excelRows.find((eRow) => {
            if (absorbedExcelIds.has(eRow.id!)) return false;
            const eTuple = buildRowServiceMatchTuple(eRow);
            return (
              eTuple.tipoNorm === pTuple.tipoNorm &&
              eTuple.descNorm === pTuple.descNorm &&
              hasExactIdentity(eTuple)
            );
          }) ||
          excelRows.find((eRow) => {
            if (absorbedExcelIds.has(eRow.id!)) return false;
            const eTuple = buildRowServiceMatchTuple(eRow);
            return (
              eTuple.tipoNorm === pTuple.tipoNorm &&
              eTuple.descNorm === pTuple.descNorm &&
              hasCompatibleIdentity(eTuple)
            );
          }) ||
          excelRows.find((eRow) => {
            if (absorbedExcelIds.has(eRow.id!)) return false;
            const eTuple = buildRowServiceMatchTuple(eRow);
            return eTuple.descNorm === pTuple.descNorm && hasCompatibleIdentity(eTuple);
          }) ||
          excelRows.find((eRow) => {
            const eTuple = buildRowServiceMatchTuple(eRow);
            return eTuple.descNorm === pTuple.descNorm && hasCompatibleIdentity(eTuple);
          });

        if (matchingExcel && matchingExcel.id && pRow.id) {
          absorbedExcelIds.add(matchingExcel.id);
          if (absorbDuplicateOntoSurvivor(matchingExcel.id, pRow.id)) {
            sealDeletedIds.add(pRow.id);
            deleteIdSet.add(pRow.id);
            deleteVersions[pRow.id] = Number(pRow.version ?? 1);
            sealGoogleVsExcel += 1;
            googleVsExcelCount += 1;
          } else {
            sealReviewIds.add(pRow.id);
          }
        }

      }
    }

    // 2. Deduplicação por serviço + ocorrência dentro do mesmo selo (ex.: variações de área/poligonal ou reenvio)
    const remainingRows = bucket.rows.filter(
      (r) => r.id && !sealDeletedIds.has(r.id) && !sealReviewIds.has(r.id),
    );
    const byServiceKey = new Map<string, DedupCandidateRow[]>();
    for (const r of remainingRows) {
      const tuple = buildRowServiceMatchTuple(r);
      if (!tuple.descNorm) continue;
      const arr = byServiceKey.get(tuple.serviceKey) || [];
      arr.push(r);
      byServiceKey.set(tuple.serviceKey, arr);
    }

    const sealSurvivors: DedupCandidateRow[] = [];
    for (const r of remainingRows) {
      if (!buildRowServiceMatchTuple(r).descNorm) sealSurvivors.push(r);
    }

    for (const groupRows of byServiceKey.values()) {
      if (groupRows.length <= 1) {
        sealSurvivors.push(...groupRows);
        continue;
      }

      // Agrupa por slot de ocorrência dentro de cada lote/origem para não apagar duplicações legítimas do mesmo arquivo
      const bucketCounters = new Map<string, number>();
      const rowsBySlot = new Map<number, DedupCandidateRow[]>();

      const sortedInput = [...groupRows].sort((a, b) =>
        String(a.updated_at || "").localeCompare(String(b.updated_at || "")) ||
        String(a.id || "").localeCompare(String(b.id || "")),
      );

      for (const r of sortedInput) {
        const origin = getServicoOrigemInfo(r);
        const explicitOcc = extractExplicitImportOccurrence(r.importHash);
        let slot: number;
        if (explicitOcc !== null) {
          slot = explicitOcc;
        } else {
          const updatedMs = r.updated_at ? Date.parse(r.updated_at) : NaN;
          const timeBucket = Number.isFinite(updatedMs) ? Math.floor(updatedMs / 5000) : 0;
          const batchKey = [
            origin.kind,
            normalizeArea(r.localizacaoTratada || ""),
            normalizeText(r.poligonalTratada || ""),
            extractImportFileTag(r.logRegistro),
            String(timeBucket),
          ].join("::");
          slot = (bucketCounters.get(batchKey) ?? 0) + 1;
          bucketCounters.set(batchKey, slot);
        }
        const slotList = rowsBySlot.get(slot) || [];
        slotList.push(r);
        rowsBySlot.set(slot, slotList);
      }

      for (const slotRows of rowsBySlot.values()) {
        if (slotRows.length <= 1) {
          sealSurvivors.push(...slotRows);
          continue;
        }
        const ordered = [...slotRows].sort((a, b) =>
          compareCandidatesForSurvivor(a, b, bucket.localizacao, bucket.poligonal),
        );
        const survivor = ordered[0];
        sealSurvivors.push(survivor);
        for (let i = 1; i < ordered.length; i += 1) {
          const dup = ordered[i];
          if (!dup.id || !survivor.id) continue;
          if (absorbDuplicateOntoSurvivor(survivor.id, dup.id)) {
            sealDeletedIds.add(dup.id);
            deleteIdSet.add(dup.id);
            deleteVersions[dup.id] = Number(dup.version ?? 1);
            sealRepeatedBatch += 1;
            repeatedBatchCount += 1;
          } else {
            sealReviewIds.add(dup.id);
          }
        }
      }
    }

    // 3. Verifica normalização dos sobreviventes (selo_id, localização canônica, poligonal canônica, ou merge de campo)
    for (const surv of sealSurvivors) {
      if (!surv.id) continue;
      const st = activeStateById.get(surv.id);
      if (!st) continue;

      const patch: DedupSurvivorPatch = {
        id: surv.id,
        expected_version: Number(surv.version ?? 1),
        localItemPatch: {},
      };
      let hasChange = false;

      if (st.modified) {
        if (st.adicao !== round2(Number(surv.adicao ?? 0))) {
          patch.adicao = st.adicao;
          patch.localItemPatch.adicao = st.adicao;
          hasChange = true;
        }
        if (st.supressao !== round2(Number(surv.supressao ?? 0))) {
          patch.supressao = st.supressao;
          patch.localItemPatch.supressao = st.supressao;
          hasChange = true;
        }
        if (st.dataRegistro && st.dataRegistro !== String(surv.dataRegistro || "")) {
          patch.data_registro = st.dataRegistro;
          patch.localItemPatch.dataRegistro = st.dataRegistro;
          hasChange = true;
        }
        if (st.logRegistro !== String(surv.logRegistro || "")) {
          patch.log_registro = st.logRegistro;
          patch.localItemPatch.logRegistro = st.logRegistro;
          hasChange = true;
        }
        if (st.valorFinal !== null && getItemValorFinal(surv) === null) {
          patch.valor_final = st.valorFinal;
          patch.col_w_titulo = st.colW?.titulo || "Valor final";
          patch.col_w_valor = st.colW?.valorFormatado || String(st.valorFinal);
          patch.localItemPatch.valorFinal = st.valorFinal;
          if (st.colW) patch.localItemPatch.colW = st.colW;
          hasChange = true;
        }
      }

      const targetSeloId = st.selo_id || bucket.matchedSeloId || null;
      if (!surv.selo_id && targetSeloId) {
        patch.selo_id = targetSeloId;
        patch.localItemPatch.selo_id = targetSeloId;
        hasChange = true;
      }

      if (
        bucket.localizacao &&
        bucket.localizacao !== "Sem localização" &&
        normalizeArea(surv.localizacaoTratada || "") !== normalizeArea(bucket.localizacao)
      ) {
        patch.localizacao_tratada = bucket.localizacao;
        patch.localItemPatch.localizacaoTratada = bucket.localizacao;
        hasChange = true;
      }

      const survPolyCore =
        extractPolyCore(surv.poligonalTratada || "") || normalizeText(surv.poligonalTratada || "");
      const canPolyCore =
        extractPolyCore(bucket.poligonal) || normalizeText(bucket.poligonal);
      if (
        bucket.poligonal &&
        bucket.poligonal !== "-" &&
        (!survPolyCore ||
          (survPolyCore === canPolyCore &&
            String(surv.poligonalTratada || "").trim() !== bucket.poligonal.trim()))
      ) {
        patch.poligonal_tratada = bucket.poligonal;
        patch.localItemPatch.poligonalTratada = bucket.poligonal;
        hasChange = true;
      }

      if (
        bucket.numeroSelo &&
        bucket.numeroSelo !== "Sem selo" &&
        normalizeSeal(surv.seloConcatenado || `${surv.colunaI || ""}${surv.colunaJ || ""}`) ===
          normalizeSeal(bucket.numeroSelo) &&
        String(surv.seloConcatenado || "").trim() !== bucket.numeroSelo.trim()
      ) {
        patch.selo_concatenado = bucket.numeroSelo;
        patch.localItemPatch.seloConcatenado = bucket.numeroSelo;
        hasChange = true;
      }

      if (hasChange) {
        survivorPatches.push(patch);
        normalizationFixesCount += 1;
      }
    }

    if (sealDeletedIds.size > 0 || sealReviewIds.size > 0) {
      sealSamples.push({
        key: bucket.key,
        numeroSelo: bucket.numeroSelo,
        localizacao: bucket.localizacao,
        poligonal: bucket.poligonal,
        keptCount: bucket.rows.length - sealDeletedIds.size,
        deleteCount: sealDeletedIds.size,
        reviewCount: sealReviewIds.size,
        googleVsExcelCount: sealGoogleVsExcel,
        repeatedBatchCount: sealRepeatedBatch,
      });
    }
  }

  sealSamples.sort(
    (a, b) =>
      b.deleteCount - a.deleteCount ||
      a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" }) ||
      a.numeroSelo.localeCompare(b.numeroSelo, "pt-BR", { numeric: true }),
  );

  const deleteIds = Array.from(deleteIdSet);
  return {
    totalScanned: params.servicos.length,
    totalValidSeals: sealBuckets.size,
    affectedSealsCount: sealSamples.length,
    duplicateRowsToDelete: deleteIds.length,
    reviewRequiredRowsCount: sealSamples.reduce((sum, sample) => sum + sample.reviewCount, 0),
    deleteVersions,
    googleVsExcelCount,
    repeatedBatchCount,
    normalizationFixesCount,
    deleteIds,
    survivorPatches,
    sealSamples,
    sqlPreview: buildSqlFallbackForPlan(deleteIds, deleteVersions, survivorPatches),
  };
}
