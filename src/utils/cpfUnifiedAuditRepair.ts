import type {
  AreaItem,
  MoradorCpfItem,
  SeloItem,
  ServicoSeloItem,
} from "../types/checklist";
import {
  normalizeSeal,
} from "../services/checklistClient";
import { buildCpfUnifiedRegistry } from "./cpfUnifiedRegistry";
import {
  compareExcelFileVariants,
  extractDocumentFilenameMetadataFromLog,
  extractExcelFileNamesFromLog,
  parseDocumentFilenameMetadata,
  parseExcelFileVariant,
} from "./documentFilenameParser";
import { isRowAppAdded } from "./servicosFinancials";
import { getItemValorFinal } from "./servicosGroup";

function cleanCpf11(value: string | null | undefined): string {
  const digits = String(value || "").replace(/\D/g, "");
  return digits.length === 11 ? digits : "";
}

function normalizeUrlForCompare(url: string | null | undefined): string {
  return String(url || "").trim().toLowerCase().replace(/\/+$/, "");
}

export interface MoradorPdfRepairAction {
  moradorId: string;
  cpfDigits: string;
  proprietario: string;
  seloLabel: string;
  action: "clear_divergent_pdf" | "attach_pdf" | "relink_selo";
  previousPdfUrl?: string;
  previousPdfTitulo?: string;
  nextPdfUrl?: string;
  nextPdfTitulo?: string;
  nextPdfTituloBase?: string;
  nextSeloId?: string | null;
  reason: string;
}

export interface ServicoRelinkAction {
  servicoId: string;
  cpfDigits: string;
  previousSeloId: string | null;
  nextSeloId: string;
  seloLabel: string;
}

export interface SeloPdfClearAction {
  seloId: string;
  seloLabel: string;
  previousPdfUrl: string;
  reason: string;
}

export interface CpfUnifiedAuditIssue {
  code: "pdf_sem_cpf_destino" | "multiplos_cpfs_mesmo_selo" | "multiplos_selos_mesmo_cpf";
  seloLabel: string;
  cpfDigits?: string;
  message: string;
}

export interface DuplicateExcelVersionGroup {
  seloLabel: string;
  cpfDigits?: string;
  keptFile: string;
  keptRowCount: number;
  keptColWTotal: number;
  removedFiles: Array<{
    fileName: string;
    rowCount: number;
    colWTotal: number;
  }>;
  keptByColW: boolean;
  itemsToDelete: ServicoSeloItem[];
}

export interface CpfUnifiedAuditPlan {
  totalCpfs: number;
  totalConfirmadosExcelPdf: number;
  totalExcelComCadastro: number;
  totalExcelLogOnly: number;
  totalPdfOnly: number;
  totalConflitosMultiplosSelos: number;
  totalConflitosMultiplosCpfs: number;
  moradoresToUpdate: MoradorCpfItem[];
  moradorActions: MoradorPdfRepairAction[];
  duplicateGroupsToClean: Array<{
    keep: MoradorCpfItem;
    removeItems: MoradorCpfItem[];
  }>;
  duplicateExcelVersionGroups: DuplicateExcelVersionGroup[];
  servicosExcelDuplicadosToDelete: ServicoSeloItem[];
  servicosToRelink: ServicoRelinkAction[];
  selosToClearPdfUrl: SeloPdfClearAction[];
  totalPdfsDesvinculados: number;
  totalPdfsRevinculados: number;
  totalCadastrosReligados: number;
  totalDuplicadosCpfRemover: number;
  totalPlanilhasExcelDuplicadasRemover: number;
  totalLinhasExcelDuplicadasRemover: number;
  totalServicosReligados: number;
  totalSelosPdfLimpos: number;
  totalAcoes: number;
  issues: CpfUnifiedAuditIssue[];
}

function formatSeloLabel(localizacao?: string, poligonal?: string, numeroSelo?: string): string {
  const parts = [
    String(localizacao || "").trim(),
    poligonal ? `Pol. ${String(poligonal).replace(/^poligonal\s*/i, "").replace(/^pol\.?\s*/i, "").trim()}` : "",
    numeroSelo ? `Selo ${String(numeroSelo).trim()}` : "",
  ].filter(Boolean);
  return parts.join(" · ") || "Selo";
}

function scoreMoradorRecordForKeep(row: MoradorCpfItem): number {
  let score = 0;
  const cpf = cleanCpf11(row.cpf_digits || row.cpf);
  const pdfTitle = String(row.pdf_titulo || row.pdf_titulo_base || "").trim();
  const pdfUrl = String(row.pdf_url || "").trim();
  const pdfCpf = cleanCpf11(parseDocumentFilenameMetadata(pdfTitle)?.cpfDigits);
  if (pdfCpf && cpf && pdfCpf === cpf) score += 100;
  if (pdfUrl && (!pdfCpf || pdfCpf === cpf)) score += 40;
  if (pdfTitle && (!pdfCpf || pdfCpf === cpf)) score += 20;
  if (row.selo_id) score += 10;
  if (String(row.proprietario || "").trim()) score += 5;
  return score;
}

/**
 * Executa a Auditoria Única ancorada no CPF (11 dígitos), gerando um plano seguro e
 * determinístico para:
 * 1. Desvincular PDFs cujo CPF do nome do arquivo diverge do CPF do morador.
 * 2. Transferir esses PDFs para o cadastro correto quando o CPF real do PDF existir.
 * 3. Religar `selo_id` em `moradores_cpf` e em `servicos_selos` com base no CPF único.
 * 4. Remover sobras duplicadas de `moradores_cpf` com o mesmo CPF (preservando PDF válido).
 * 5. Limpar `selo.laudo_pdf_url` que comprovadamente pertence a outro CPF.
 *
 * Nunca apaga linhas de serviço nem adições/supressões manuais.
 */
export function buildCpfUnifiedAuditPlan(params: {
  servicos: ServicoSeloItem[];
  moradoresCpf: MoradorCpfItem[];
  selos: SeloItem[];
  areas?: AreaItem[];
}): CpfUnifiedAuditPlan {
  const { servicos, moradoresCpf, selos, areas = [] } = params;
  const registry = buildCpfUnifiedRegistry({ servicos, moradoresCpf, selos, areas });

  const seloById = new Map<string, SeloItem>();
  for (const s of selos) {
    if (!s.deleted_at && s.id) seloById.set(s.id, s);
  }

  const moradoresByCpf = new Map<string, MoradorCpfItem[]>();
  const moradorDraftById = new Map<string, MoradorCpfItem>();
  for (const m of moradoresCpf) {
    if (!m.id) continue;
    moradorDraftById.set(m.id, { ...m });
    const cpf = cleanCpf11(m.cpf_digits || m.cpf);
    if (!cpf) continue;
    const list = moradoresByCpf.get(cpf) || [];
    list.push(m);
    moradoresByCpf.set(cpf, list);
  }

  const moradorActions: MoradorPdfRepairAction[] = [];
  const detachedPdfs: Array<{
    pdfCpf: string;
    pdfUrl: string;
    pdfTitulo: string;
    pdfTituloBase: string;
    sourceMoradorId: string;
    sourceSeloId: string | null;
    sourceSeloLabel: string;
  }> = [];
  const changedMoradorIds = new Set<string>();
  const duplicateGroupsToClean: Array<{
    keep: MoradorCpfItem;
    removeItems: MoradorCpfItem[];
  }> = [];
  const removedMoradorIds = new Set<string>();
  const badUrlsBySeloId = new Map<string, Set<string>>();
  const validUrlsBySeloId = new Map<string, Set<string>>();

  // 1) Coleta PDFs válidos vs PDFs com CPF divergente em moradores_cpf
  for (const m of moradoresCpf) {
    if (!m.id) continue;
    const draft = moradorDraftById.get(m.id)!;
    const ownerCpf = cleanCpf11(m.cpf_digits || m.cpf);
    const pdfTitulo = String(m.pdf_titulo || "").trim();
    const pdfTituloBase = String(m.pdf_titulo_base || "").trim();
    const pdfUrl = String(m.pdf_url || "").trim();
    const parsedPdf = parseDocumentFilenameMetadata(pdfTitulo || pdfTituloBase);
    const pdfCpf = cleanCpf11(parsedPdf?.cpfDigits);
    const seloLabel = formatSeloLabel(m.localizacao, m.poligonal, m.numero_selo);

    if (pdfCpf && ownerCpf && pdfCpf !== ownerCpf) {
      detachedPdfs.push({
        pdfCpf,
        pdfUrl,
        pdfTitulo,
        pdfTituloBase,
        sourceMoradorId: m.id,
        sourceSeloId: m.selo_id ?? null,
        sourceSeloLabel: seloLabel,
      });

      if (m.selo_id && pdfUrl) {
        const badSet = badUrlsBySeloId.get(m.selo_id) || new Set<string>();
        badSet.add(normalizeUrlForCompare(pdfUrl));
        badUrlsBySeloId.set(m.selo_id, badSet);
      }

      draft.pdf_titulo = "";
      draft.pdf_titulo_base = "";
      draft.pdf_url = "";
      changedMoradorIds.add(m.id);
      moradorActions.push({
        moradorId: m.id,
        cpfDigits: ownerCpf,
        proprietario: m.proprietario,
        seloLabel,
        action: "clear_divergent_pdf",
        previousPdfUrl: pdfUrl,
        previousPdfTitulo: pdfTitulo,
        nextPdfUrl: "",
        nextPdfTitulo: "",
        nextPdfTituloBase: "",
        reason: `PDF pertence a outro CPF (${pdfCpf}) diferente do cadastro (${ownerCpf}).`,
      });
    } else if (m.selo_id && pdfUrl && (!pdfCpf || pdfCpf === ownerCpf)) {
      const okSet = validUrlsBySeloId.get(m.selo_id) || new Set<string>();
      okSet.add(normalizeUrlForCompare(pdfUrl));
      validUrlsBySeloId.set(m.selo_id, okSet);
    }
  }

  // 2) Tenta transferir cada PDF desvinculado para o cadastro do CPF correto
  const issues: CpfUnifiedAuditIssue[] = [];
  for (const detached of detachedPdfs) {
    const targetCandidates = moradoresByCpf.get(detached.pdfCpf) || [];
    if (targetCandidates.length === 0) {
      issues.push({
        code: "pdf_sem_cpf_destino",
        seloLabel: detached.sourceSeloLabel,
        cpfDigits: detached.pdfCpf,
        message: `PDF "${detached.pdfTitulo}" desvinculado de ${detached.sourceSeloLabel}; CPF ${detached.pdfCpf} ainda não existe no cadastro.`,
      });
      continue;
    }

    const bestTarget = [...targetCandidates].sort(
      (a, b) => scoreMoradorRecordForKeep(b) - scoreMoradorRecordForKeep(a),
    )[0];
    const targetDraft = moradorDraftById.get(bestTarget.id);
    if (!targetDraft) continue;

    const currentTargetUrl = String(targetDraft.pdf_url || "").trim();
    const currentTargetTitle = String(targetDraft.pdf_titulo || "").trim();
    if (!currentTargetUrl || !currentTargetTitle) {
      targetDraft.pdf_url = currentTargetUrl || detached.pdfUrl;
      targetDraft.pdf_titulo = currentTargetTitle || detached.pdfTitulo;
      targetDraft.pdf_titulo_base =
        String(targetDraft.pdf_titulo_base || "").trim() || detached.pdfTituloBase;
      changedMoradorIds.add(bestTarget.id);
      moradorActions.push({
        moradorId: bestTarget.id,
        cpfDigits: detached.pdfCpf,
        proprietario: bestTarget.proprietario,
        seloLabel: formatSeloLabel(
          bestTarget.localizacao,
          bestTarget.poligonal,
          bestTarget.numero_selo,
        ),
        action: "attach_pdf",
        nextPdfUrl: targetDraft.pdf_url,
        nextPdfTitulo: targetDraft.pdf_titulo,
        nextPdfTituloBase: targetDraft.pdf_titulo_base,
        reason: `PDF transferido para o CPF correto (${detached.pdfCpf}) vindo de ${detached.sourceSeloLabel}.`,
      });
      if (targetDraft.selo_id && targetDraft.pdf_url) {
        const okSet = validUrlsBySeloId.get(targetDraft.selo_id) || new Set<string>();
        okSet.add(normalizeUrlForCompare(targetDraft.pdf_url));
        validUrlsBySeloId.set(targetDraft.selo_id, okSet);
      }
    }
  }

  // 3) Deduplica registros repetidos em moradores_cpf com o mesmo CPF (preservando PDF válido)
  for (const [cpf, group] of moradoresByCpf.entries()) {
    if (group.length <= 1) continue;
    const sorted = [...group]
      .map((row) => moradorDraftById.get(row.id) || row)
      .sort((a, b) => scoreMoradorRecordForKeep(b) - scoreMoradorRecordForKeep(a));
    const keep = sorted[0];
    const removeItems = sorted.slice(1).filter((r) => r.id && r.id !== keep.id);
    if (removeItems.length > 0) {
      duplicateGroupsToClean.push({ keep, removeItems });
      for (const rem of removeItems) {
        removedMoradorIds.add(rem.id);
      }
      // Garante que keep não fique com conflito falso
      const keepDraft = moradorDraftById.get(keep.id);
      if (keepDraft) {
        const rec = registry.byCpf.get(cpf);
        if (rec?.seloId && !keepDraft.selo_id) {
          keepDraft.selo_id = rec.seloId;
          changedMoradorIds.add(keep.id);
        }
      }
    }
  }

  // 4) Religar selo_id ausente/obsoleto em moradores_cpf com base no CPF único
  for (const m of moradoresCpf) {
    if (!m.id || removedMoradorIds.has(m.id)) continue;
    const cpf = cleanCpf11(m.cpf_digits || m.cpf);
    if (!cpf) continue;
    const rec = registry.byCpf.get(cpf);
    if (!rec?.seloId || !seloById.has(rec.seloId)) continue;
    if (rec.conflitos.includes("multiplos_selos_mesmo_cpf")) continue;

    const draft = moradorDraftById.get(m.id)!;
    const hasStaleSelo = !draft.selo_id || !seloById.has(draft.selo_id);
    if (hasStaleSelo && draft.selo_id !== rec.seloId) {
      draft.selo_id = rec.seloId;
      changedMoradorIds.add(m.id);
      moradorActions.push({
        moradorId: m.id,
        cpfDigits: cpf,
        proprietario: draft.proprietario,
        seloLabel: formatSeloLabel(rec.localizacao, rec.poligonal, rec.numeroSelo),
        action: "relink_selo",
        nextSeloId: rec.seloId,
        reason: `Vínculo de selo atualizado pelo CPF único (${cpf}).`,
      });
    }
  }

  // 5) Detecta planilhas Excel duplicadas/versões diferentes no mesmo CPF/arquivo-base
  //    Regra de segurança: preserva sempre a planilha que possui Col. W real (> 0) sobre
  //    cópias vazias (R$ 0,00). Quando ambas possuem Col. W, mantém a versão original (0)
  //    sem sufixo de cópia e remove todas as demais ((1), (2), _v2, Cópia de...).
  interface ExcelFileBucket {
    fileName: string;
    variant: ReturnType<typeof parseExcelFileVariant>;
    items: ServicoSeloItem[];
    rowsWithColW: number;
    colWTotal: number;
    hasAppEdits: boolean;
    cpfDigits: string;
    seloLabel: string;
    keys: Set<string>;
  }

  const excelBucketsByFile = new Map<string, ExcelFileBucket>();
  for (const srv of servicos) {
    if (!srv.id) continue;
    if (isRowAppAdded(srv) || (srv.rowNumber ?? 0) > 0) continue;
    const names = extractExcelFileNamesFromLog(srv.logRegistro || "");
    if (names.length === 0) continue;
    const fileName = names[names.length - 1].replace(/^.*[\\/]/, "").trim();
    if (!fileName) continue;

    const variant = parseExcelFileVariant(fileName);
    const meta = extractDocumentFilenameMetadataFromLog(srv.logRegistro || "");
    const cpfDigits = cleanCpf11(meta?.cpfDigits);
    const rawSeal = String(
      srv.seloConcatenado || `${srv.colunaI || ""}${srv.colunaJ || ""}`,
    ).trim();
    const sealKey = normalizeSeal(rawSeal);
    const bucketScope = `${fileName}::${cpfDigits || sealKey || srv.selo_id || "global"}`;

    let bucket = excelBucketsByFile.get(bucketScope);
    if (!bucket) {
      const keys = new Set<string>();
      if (variant.canonicalBaseKey) {
        keys.add(`base:${variant.canonicalBaseKey}`);
      }
      if (cpfDigits && sealKey) {
        keys.add(`cpf:${cpfDigits}::selo:${sealKey}`);
      }
      bucket = {
        fileName,
        variant,
        items: [],
        rowsWithColW: 0,
        colWTotal: 0,
        hasAppEdits: false,
        cpfDigits,
        seloLabel: formatSeloLabel(srv.localizacaoTratada, srv.poligonalTratada, rawSeal),
        keys,
      };
      excelBucketsByFile.set(bucketScope, bucket);
    }

    bucket.items.push(srv);
    const vf = getItemValorFinal(srv);
    if (vf !== null && vf > 0) {
      bucket.rowsWithColW += 1;
      bucket.colWTotal = Math.round((bucket.colWTotal + vf) * 100) / 100;
    }
    if (Number(srv.adicao ?? 0) > 0 || Number(srv.supressao ?? 0) > 0) {
      bucket.hasAppEdits = true;
    }
  }

  const keyToExcelBuckets = new Map<string, ExcelFileBucket[]>();
  for (const bucket of excelBucketsByFile.values()) {
    for (const k of bucket.keys) {
      const list = keyToExcelBuckets.get(k) || [];
      list.push(bucket);
      keyToExcelBuckets.set(k, list);
    }
  }

  const duplicateExcelVersionGroups: DuplicateExcelVersionGroup[] = [];
  const servicosExcelDuplicadosToDelete: ServicoSeloItem[] = [];
  const excelIdsMarkedForDelete = new Set<string>();
  const visitedBuckets = new Set<ExcelFileBucket>();

  for (const startBucket of excelBucketsByFile.values()) {
    if (visitedBuckets.has(startBucket)) continue;
    const component: ExcelFileBucket[] = [];
    const queue = [startBucket];
    visitedBuckets.add(startBucket);
    while (queue.length > 0) {
      const current = queue.shift()!;
      component.push(current);
      for (const k of current.keys) {
        for (const neighbor of keyToExcelBuckets.get(k) || []) {
          if (!visitedBuckets.has(neighbor)) {
            visitedBuckets.add(neighbor);
            queue.push(neighbor);
          }
        }
      }
    }

    const distinctFileNames = new Set(component.map((b) => b.fileName.toLowerCase()));
    if (distinctFileNames.size <= 1) continue;

    // Mescla buckets com mesmo nome de arquivo exato dentro do componente
    const mergedByFile = new Map<string, ExcelFileBucket>();
    for (const b of component) {
      const key = b.fileName.toLowerCase();
      const existing = mergedByFile.get(key);
      if (!existing) {
        mergedByFile.set(key, {
          ...b,
          items: [...b.items],
          keys: new Set(b.keys),
        });
      } else {
        existing.items.push(...b.items);
        existing.rowsWithColW += b.rowsWithColW;
        existing.colWTotal = Math.round((existing.colWTotal + b.colWTotal) * 100) / 100;
        existing.hasAppEdits = existing.hasAppEdits || b.hasAppEdits;
      }
    }

    const candidates = Array.from(mergedByFile.values());
    // Ordenação:
    // 1. Primeiro quem tem Col. W real (> 0) — evita apagar os valores reais quando o (0) veio zerado!
    // 2. Depois quem tem adições/supressões manuais lançadas na própria linha
    // 3. Por fim versão original (0) sem sufixo de cópia (e maior versão explícita se houver)
    candidates.sort((a, b) => {
      const aHasColW = a.rowsWithColW > 0 && a.colWTotal > 0;
      const bHasColW = b.rowsWithColW > 0 && b.colWTotal > 0;
      if (aHasColW !== bHasColW) return aHasColW ? -1 : 1;

      if (a.hasAppEdits !== b.hasAppEdits) return a.hasAppEdits ? -1 : 1;

      return compareExcelFileVariants(a.variant, b.variant);
    });

    const winner = candidates[0];
    const losers = candidates.slice(1);
    const itemsToDelete: ServicoSeloItem[] = [];
    for (const loser of losers) {
      for (const item of loser.items) {
        if (item.id && !excelIdsMarkedForDelete.has(item.id)) {
          excelIdsMarkedForDelete.add(item.id);
          itemsToDelete.push(item);
          servicosExcelDuplicadosToDelete.push(item);
        }
      }
    }

    if (itemsToDelete.length > 0) {
      const winnerByColW =
        winner.rowsWithColW > 0 &&
        winner.colWTotal > 0 &&
        losers.some(
          (l) => l.rowsWithColW === 0 && compareExcelFileVariants(l.variant, winner.variant) < 0,
        );
      duplicateExcelVersionGroups.push({
        seloLabel: winner.seloLabel,
        ...(winner.cpfDigits ? { cpfDigits: winner.cpfDigits } : {}),
        keptFile: winner.fileName,
        keptRowCount: winner.items.length,
        keptColWTotal: winner.colWTotal,
        removedFiles: losers.map((l) => ({
          fileName: l.fileName,
          rowCount: l.items.length,
          colWTotal: l.colWTotal,
        })),
        keptByColW: winnerByColW,
        itemsToDelete,
      });
    }
  }

  // 6) Religar selo_id de serviços com CPF explícito quando apontam para selo vazio/errado
  const servicosToRelink: ServicoRelinkAction[] = [];
  for (const srv of servicos) {
    if (!srv.id || excelIdsMarkedForDelete.has(srv.id)) continue;
    const logMeta = extractDocumentFilenameMetadataFromLog(srv.logRegistro || "");
    const srvCpf = cleanCpf11(logMeta?.cpfDigits);
    if (!srvCpf) continue;
    const rec = registry.byCpf.get(srvCpf);
    if (!rec?.seloId || !seloById.has(rec.seloId)) continue;
    if (rec.conflitos.includes("multiplos_selos_mesmo_cpf")) continue;

    const currentSeloId = srv.selo_id || null;
    if (currentSeloId !== rec.seloId) {
      servicosToRelink.push({
        servicoId: srv.id,
        cpfDigits: srvCpf,
        previousSeloId: currentSeloId,
        nextSeloId: rec.seloId,
        seloLabel: formatSeloLabel(rec.localizacao, rec.poligonal, rec.numeroSelo),
      });
    }
  }

  // 6) Limpa selo.laudo_pdf_url somente se ele apontar para um PDF comprovadamente de outro CPF
  //    e nenhum titular válido daquele selo compartilhar a mesma URL.
  const selosToClearPdfUrl: SeloPdfClearAction[] = [];
  for (const [seloId, badUrls] of badUrlsBySeloId.entries()) {
    const selo = seloById.get(seloId);
    if (!selo?.laudo_pdf_url) continue;
    const normSeloUrl = normalizeUrlForCompare(selo.laudo_pdf_url);
    if (!badUrls.has(normSeloUrl)) continue;
    if (validUrlsBySeloId.get(seloId)?.has(normSeloUrl)) continue;

    selosToClearPdfUrl.push({
      seloId,
      seloLabel: formatSeloLabel(selo.localizacao, selo.poligonal, selo.numero_selo),
      previousPdfUrl: selo.laudo_pdf_url,
      reason: "O link de PDF do selo apontava para um arquivo de outro CPF.",
    });
  }

  // 7) Registra conflitos que exigem decisão manual
  for (const rec of registry.records) {
    if (rec.conflitos.includes("multiplos_cpfs_mesmo_selo")) {
      const seloLabel = formatSeloLabel(rec.localizacao, rec.poligonal, rec.numeroSelo);
      issues.push({
        code: "multiplos_cpfs_mesmo_selo",
        seloLabel,
        cpfDigits: rec.cpfDigits,
        message: `${seloLabel} possui serviços misturados envolvendo o CPF ${rec.cpfFormatted}.`,
      });
    }
    if (rec.conflitos.includes("multiplos_selos_mesmo_cpf")) {
      const seloLabel = formatSeloLabel(rec.localizacao, rec.poligonal, rec.numeroSelo);
      const sealDescriptions = (rec.sealOccurrences || []).map((occ) => {
        const label = formatSeloLabel(occ.localizacao, occ.poligonal, occ.numeroSelo);
        const sourceLabel = occ.sources
          .map((s) => (s === "cadastro" ? "cadastro" : "Excel"))
          .join("+");
        return sourceLabel ? `${label} (${sourceLabel})` : label;
      });
      const detail =
        sealDescriptions.length > 1
          ? `: ${sealDescriptions.join(" vs ")}`
          : "";
      issues.push({
        code: "multiplos_selos_mesmo_cpf",
        seloLabel,
        cpfDigits: rec.cpfDigits,
        message: `CPF ${rec.cpfFormatted} aparece em ${Math.max(2, sealDescriptions.length)} selos${detail}.`,
      });
    }
  }

  const moradoresToUpdate = Array.from(changedMoradorIds)
    .filter((id) => !removedMoradorIds.has(id))
    .map((id) => moradorDraftById.get(id)!)
    .filter(Boolean);

  const totalPdfsDesvinculados = moradorActions.filter(
    (a) => a.action === "clear_divergent_pdf",
  ).length;
  const totalPdfsRevinculados = moradorActions.filter((a) => a.action === "attach_pdf").length;
  const totalCadastrosReligados = moradorActions.filter(
    (a) => a.action === "relink_selo",
  ).length;
  const totalDuplicadosCpfRemover = duplicateGroupsToClean.reduce(
    (acc, g) => acc + g.removeItems.length,
    0,
  );
  const totalPlanilhasExcelDuplicadasRemover = duplicateExcelVersionGroups.reduce(
    (acc, g) => acc + g.removedFiles.length,
    0,
  );
  const totalLinhasExcelDuplicadasRemover = servicosExcelDuplicadosToDelete.length;
  const totalServicosReligados = servicosToRelink.length;
  const totalSelosPdfLimpos = selosToClearPdfUrl.length;
  const totalAcoes =
    totalPdfsDesvinculados +
    totalPdfsRevinculados +
    totalCadastrosReligados +
    totalDuplicadosCpfRemover +
    totalLinhasExcelDuplicadasRemover +
    totalServicosReligados +
    totalSelosPdfLimpos;

  const totalExcelComCadastro = registry.records.filter(
    (r) => r.origem === "excel_com_cadastro",
  ).length;
  const totalExcelLogOnly = registry.records.filter(
    (r) => r.origem === "excel_log_only",
  ).length;
  const totalPdfOnly = registry.records.filter((r) => r.origem === "pdf_only").length;
  const totalConflitosMultiplosSelos = issues.filter(
    (i) => i.code === "multiplos_selos_mesmo_cpf",
  ).length;
  const totalConflitosMultiplosCpfs = issues.filter(
    (i) => i.code === "multiplos_cpfs_mesmo_selo",
  ).length;

  return {
    totalCpfs: registry.records.length,
    totalConfirmadosExcelPdf: registry.records.filter(
      (r) => r.origem === "excel_pdf" && r.pdfMatchConfirmed,
    ).length,
    totalExcelComCadastro,
    totalExcelLogOnly,
    totalPdfOnly,
    totalConflitosMultiplosSelos,
    totalConflitosMultiplosCpfs,
    moradoresToUpdate,
    moradorActions,
    duplicateGroupsToClean,
    duplicateExcelVersionGroups,
    servicosExcelDuplicadosToDelete,
    servicosToRelink,
    selosToClearPdfUrl,
    totalPdfsDesvinculados,
    totalPdfsRevinculados,
    totalCadastrosReligados,
    totalDuplicadosCpfRemover,
    totalPlanilhasExcelDuplicadasRemover,
    totalLinhasExcelDuplicadasRemover,
    totalServicosReligados,
    totalSelosPdfLimpos,
    totalAcoes,
    issues,
  };
}
