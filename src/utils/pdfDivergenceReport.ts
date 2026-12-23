import {
  normalizeArea,
  normalizeSeal,
  sanitizeExternalUrl,
} from "../services/checklistClient";
import type { SeloItem, ServicoSeloItem } from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
import {
  type MoradorCpfSource,
  type PdfBatchMatchResult,
  type PdfCodeDivergenceCategory,
  type ServicoTitularSource,
  buildSeloTitularIndex,
  resolveSeloTitular,
} from "./pdfBatchMatcher";
import {
  buildOptimizedPdfOpenUrl,
  extractGoogleDriveFileId,
} from "./pdfLinks";
import {
  DEFAULT_SEAL_CANONICAL_STYLE,
  type SealCanonicalStyle,
  formatCanonicalSealNumber,
} from "./sealCanonical";

export interface PdfAreaDivergenceSummary {
  area: string;
  totalFiles: number;
  exactCount: number;
  padraoQuCount: number;
  codigoDiferenteCount: number;
  somenteTitularCount: number;
  ambiguoCount: number;
  semVinculoCount: number;
  totalDivergentCount: number;
  exemplosCodigos: string[];
}

export interface PdfDivergenceDetailRow {
  area: string;
  poligonal: string;
  pdfCode: string;
  appCode: string;
  titular: string;
  category: PdfCodeDivergenceCategory;
  categoryLabel: string;
  reason: string;
  fileName: string;
  relativePath: string;
}

export interface PdfBatchDivergenceReport {
  totalFiles: number;
  totalDivergent: number;
  totalPadraoQu: number;
  totalCodigoDiferente: number;
  totalSomenteTitular: number;
  totalAmbiguo: number;
  totalSemVinculo: number;
  byArea: PdfAreaDivergenceSummary[];
  items: PdfDivergenceDetailRow[];
}

const CATEGORY_LABELS: Record<PdfCodeDivergenceCategory, string> = {
  exato: "Código idêntico",
  padrao_qu: "Padrão Q_U (Quadra + Unidade)",
  codigo_diferente: "Código diferente (cruzado p/ titular)",
  somente_titular: "Sem código no arquivo (p/ titular)",
  ambiguo: "Ambíguo (múltiplos selos)",
  sem_vinculo: "Sem vínculo encontrado",
};

export function summarizePdfBatchDivergences(
  results: PdfBatchMatchResult[],
): PdfBatchDivergenceReport {
  const areaMap = new Map<string, PdfAreaDivergenceSummary>();
  const items: PdfDivergenceDetailRow[] = [];

  let totalPadraoQu = 0;
  let totalCodigoDiferente = 0;
  let totalSomenteTitular = 0;
  let totalAmbiguo = 0;
  let totalSemVinculo = 0;

  for (const r of results) {
    const div = r.divergence;
    const areaName = (r.matchedSelo?.localizacao || div.area || "Área não identificada").trim();
    const bucket = areaMap.get(areaName) || {
      area: areaName,
      totalFiles: 0,
      exactCount: 0,
      padraoQuCount: 0,
      codigoDiferenteCount: 0,
      somenteTitularCount: 0,
      ambiguoCount: 0,
      semVinculoCount: 0,
      totalDivergentCount: 0,
      exemplosCodigos: [],
    };

    bucket.totalFiles += 1;

    switch (div.category) {
      case "exato":
        bucket.exactCount += 1;
        break;
      case "padrao_qu":
        bucket.padraoQuCount += 1;
        bucket.totalDivergentCount += 1;
        totalPadraoQu += 1;
        break;
      case "codigo_diferente":
        bucket.codigoDiferenteCount += 1;
        bucket.totalDivergentCount += 1;
        totalCodigoDiferente += 1;
        break;
      case "somente_titular":
        bucket.somenteTitularCount += 1;
        bucket.totalDivergentCount += 1;
        totalSomenteTitular += 1;
        break;
      case "ambiguo":
        bucket.ambiguoCount += 1;
        bucket.totalDivergentCount += 1;
        totalAmbiguo += 1;
        break;
      case "sem_vinculo":
        bucket.semVinculoCount += 1;
        bucket.totalDivergentCount += 1;
        totalSemVinculo += 1;
        break;
    }

    if (div.isDivergent) {
      const ex = `${div.pdfCode} -> ${div.appCode}`;
      if (bucket.exemplosCodigos.length < 5 && !bucket.exemplosCodigos.includes(ex)) {
        bucket.exemplosCodigos.push(ex);
      }

      items.push({
        area: areaName,
        poligonal: r.matchedSelo?.poligonal || (r.clues.polyCoreHint ? `Pol. ${r.clues.polyCoreHint}` : "—"),
        pdfCode: div.pdfCode,
        appCode: div.appCode,
        titular: r.matchedTitular || r.candidates[0]?.titular || "—",
        category: div.category,
        categoryLabel: CATEGORY_LABELS[div.category],
        reason: div.reason,
        fileName: r.fileName,
        relativePath: r.relativePath,
      });
    }

    areaMap.set(areaName, bucket);
  }

  const byArea = Array.from(areaMap.values()).sort(
    (a, b) =>
      b.totalDivergentCount - a.totalDivergentCount ||
      a.area.localeCompare(b.area, "pt-BR", { sensitivity: "base" }),
  );

  items.sort(
    (a, b) =>
      a.area.localeCompare(b.area, "pt-BR", { sensitivity: "base" }) ||
      a.appCode.localeCompare(b.appCode, "pt-BR", { numeric: true }),
  );

  return {
    totalFiles: results.length,
    totalDivergent: items.length,
    totalPadraoQu,
    totalCodigoDiferente,
    totalSomenteTitular,
    totalAmbiguo,
    totalSemVinculo,
    byArea,
    items,
  };
}

export async function exportPdfBatchDivergencesExcel(
  results: PdfBatchMatchResult[],
): Promise<string> {
  const report = summarizePdfBatchDivergences(results);
  const XLSX = await import("xlsx");
  const wb = XLSX.utils.book_new();

  const resumoRows = report.byArea.map((a) => ({
    "Área / Localização": a.area,
    "Total de PDFs": a.totalFiles,
    "Código Idêntico": a.exactCount,
    "Padrão Q_U (ex.: QC_U26 → C26)": a.padraoQuCount,
    "Código Diferente (cruzado p/ titular)": a.codigoDiferenteCount,
    "Sem Código no Nome (p/ titular)": a.somenteTitularCount,
    "Ambíguos": a.ambiguoCount,
    "Sem Vínculo": a.semVinculoCount,
    "Total c/ Divergência": a.totalDivergentCount,
    "Exemplos": a.exemplosCodigos.join(" | "),
  }));
  const wsResumo = XLSX.utils.json_to_sheet(resumoRows);
  XLSX.utils.book_append_sheet(wb, wsResumo, "Resumo por Área");

  const detailRows = report.items.map((item) => ({
    "Área / Localização": item.area,
    "Poligonal": item.poligonal,
    "Tipo de Divergência": item.categoryLabel,
    "Código no Nome do PDF": item.pdfCode,
    "Selo no App / Supabase": item.appCode,
    "Titular": item.titular,
    "Arquivo PDF": item.fileName,
    "Caminho / Subpasta": item.relativePath,
    "Motivo / Explicação": item.reason,
  }));
  const wsDetail = XLSX.utils.json_to_sheet(
    detailRows.length > 0
      ? detailRows
      : [{ Mensagem: "Nenhuma divergência detectada neste lote de PDFs." }],
  );
  XLSX.utils.book_append_sheet(wb, wsDetail, "Detalhamento Divergências");

  const explicacaoRows = [
    {
      Causa: "1. Padrão Q<Quadra>_U<Unidade> no nome do PDF (ex.: QC_U26, QB_U06)",
      "O que acontece":
        "O sistema emissor dos laudos exporta o nome do arquivo separando Quadra (QC = Quadra C, QB = Quadra B) e Unidade (U26 = Unidade 26, U06 = Unidade 06). No aplicativo/planilha, Quadra e Unidade ficam juntas (C26, B6).",
      "Como o app resolve":
        "O app agora converte automaticamente Q<Quadra>_U<Unidade> (ex.: QC_U26 → C26, QB_U06 → B6) e confirma pelo nome do titular.",
    },
    {
      Causa: "2. Código diferente entre arquivo PDF e selo cadastrado no app",
      "O que acontece":
        "Quando o fiscal ou a planilha cadastrou o selo com letra de quadra diferente, zero à esquerda ou apenas o número da unidade, o código do PDF não bate literalmente com o do app.",
      "Como o app resolve":
        "O cruzamento prioriza o nome do titular/proprietário no banco de serviços junto com os dígitos da unidade.",
    },
    {
      Causa: "3. Sem vínculo ou ambíguo",
      "O que acontece":
        "Ou o selo/serviço ainda não foi importado para o Supabase naquela área, ou há dois selos possíveis sem área/titular único para desambiguar.",
      "Como o app resolve":
        "Verifique o nome da área na tabela 'Resumo por Área' e vincule manualmente ou importe a planilha Excel da área.",
    },
  ];
  const wsInfo = XLSX.utils.json_to_sheet(explicacaoRows);
  XLSX.utils.book_append_sheet(wb, wsInfo, "Por que acontece");

  const todayIso = new Date().toISOString().slice(0, 10);
  const filename = `relatorio-codigos-divergentes-pdfs-${todayIso}.xlsx`;
  XLSX.writeFile(wb, filename);
  return filename;
}

export type DbDivergenceType =
  | "selo_vs_servico_codigo"
  | "selo_vs_servico_poligonal"
  | "selo_vs_servico_area"
  | "servico_sem_selo_no_app"
  | "duplicidade_ou_formato";

export interface DbCodeDivergenceItem {
  id: string;
  area: string;
  poligonal: string;
  tipo: DbDivergenceType;
  tipoLabel: string;
  codigoApp: string;
  codigoPlanilha: string;
  titular: string;
  qtdLinhas: number;
  motivo: string;
}

export interface DbAreaDivergenceSummary {
  area: string;
  totalOcorrencias: number;
  duplicadosOuFormato: number;
  codigoDivergente: number;
  poligonalOuAreaDivergente: number;
  servicosSemSeloApp: number;
  exemplos: string[];
}

export interface DatabaseCodeDivergenceReport {
  totalOcorrencias: number;
  byArea: DbAreaDivergenceSummary[];
  items: DbCodeDivergenceItem[];
}

const DB_TYPE_LABELS: Record<DbDivergenceType, string> = {
  selo_vs_servico_codigo: "Código do selo diverge (App × Planilha)",
  selo_vs_servico_poligonal: "Poligonal diverge (App × Planilha)",
  selo_vs_servico_area: "Nome da área diverge (App × Planilha)",
  servico_sem_selo_no_app: "Serviço na planilha sem selo correspondente no App",
  duplicidade_ou_formato: "Duplicidade ou formato (ex.: A2 vs A02)",
};

function stripLeadingPolyNum(locNorm: string): string {
  return locNorm.replace(/^\d+\s+/, "").trim();
}

export function auditDatabaseCodeDivergences(params: {
  selos: SeloItem[];
  servicos: ServicoSeloItem[];
  style?: SealCanonicalStyle;
}): DatabaseCodeDivergenceReport {
  const style = params.style ?? DEFAULT_SEAL_CANONICAL_STYLE;
  const activeSelos = params.selos.filter((s) => !s.deleted_at);
  const seloById = new Map<string, SeloItem>();
  const seloByComposite = new Map<string, SeloItem[]>();
  const seloByAreaSeal = new Map<string, SeloItem[]>();

  for (const s of activeSelos) {
    seloById.set(s.id, s);
    const locNorm = stripLeadingPolyNum(normalizeArea(s.localizacao));
    const polyCore = extractPolyCore(s.poligonal) || "";
    const sealNorm = normalizeSeal(s.numero_selo);
    if (!locNorm || !sealNorm) continue;

    const compKey = `${locNorm}::${polyCore}::${sealNorm}`;
    const listComp = seloByComposite.get(compKey) || [];
    listComp.push(s);
    seloByComposite.set(compKey, listComp);

    const areaSealKey = `${locNorm}::${sealNorm}`;
    const listArea = seloByAreaSeal.get(areaSealKey) || [];
    listArea.push(s);
    seloByAreaSeal.set(areaSealKey, listArea);
  }

  const aggregated = new Map<string, DbCodeDivergenceItem>();

  const addIssue = (item: Omit<DbCodeDivergenceItem, "id" | "qtdLinhas"> & { count?: number }) => {
    const dedupeKey = `${item.tipo}::${normalizeArea(item.area)}::${item.poligonal}::${item.codigoApp}::${item.codigoPlanilha}`;
    const existing = aggregated.get(dedupeKey);
    const delta = item.count ?? 1;
    if (existing) {
      existing.qtdLinhas += delta;
      if (existing.titular === "—" && item.titular && item.titular !== "—") {
        existing.titular = item.titular;
      }
      return;
    }
    aggregated.set(dedupeKey, {
      ...item,
      id: dedupeKey,
      qtdLinhas: delta,
    });
  };

  // 1. Duplicidades ou fora de padrão na tabela selos
  for (const [, group] of seloByComposite.entries()) {
    if (group.length > 1) {
      addIssue({
        area: group[0].localizacao,
        poligonal: group[0].poligonal,
        tipo: "duplicidade_ou_formato",
        tipoLabel: DB_TYPE_LABELS.duplicidade_ou_formato,
        codigoApp: group.map((g) => g.numero_selo).join(" / "),
        codigoPlanilha: formatCanonicalSealNumber(group[0].numero_selo, style),
        titular: "—",
        count: group.length,
        motivo: `Mesmo selo cadastrado ${group.length}x com grafias diferentes (${group.map((g) => g.numero_selo).join(" e ")}) na mesma área/poligonal.`,
      });
    } else {
      const s = group[0];
      const canonical = formatCanonicalSealNumber(s.numero_selo, style);
      if (canonical && s.numero_selo.trim() !== canonical) {
        addIssue({
          area: s.localizacao,
          poligonal: s.poligonal,
          tipo: "duplicidade_ou_formato",
          tipoLabel: DB_TYPE_LABELS.duplicidade_ou_formato,
          codigoApp: s.numero_selo,
          codigoPlanilha: canonical,
          titular: "—",
          motivo:
            style === "strip0"
              ? `Código cadastrado com zero à esquerda ou fora do padrão compacto (${s.numero_selo} vs ${canonical}).`
              : `Código cadastrado sem zero à esquerda/padronização (${s.numero_selo} vs ${canonical}).`,
        });
      }
    }
  }

  // 2. Divergências entre servicos_selos e selos
  for (const row of params.servicos) {
    const rawServLoc = String(row.localizacaoTratada || row.colunaG || "").trim();
    const servLocNorm = stripLeadingPolyNum(normalizeArea(rawServLoc));
    const rawServPoly = String(row.poligonalTratada || "").trim();
    const servPolyCore = extractPolyCore(rawServPoly) || "";
    const rawServSeal = String(
      row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`,
    ).trim();
    const servSealNorm = normalizeSeal(rawServSeal);
    const owner = String(row.proprietario || "").trim() || "—";

    if (!rawServSeal) continue;

    if (row.selo_id && seloById.has(row.selo_id)) {
      const target = seloById.get(row.selo_id)!;
      const appSealNorm = normalizeSeal(target.numero_selo);
      const appLocNorm = stripLeadingPolyNum(normalizeArea(target.localizacao));
      const appPolyCore = extractPolyCore(target.poligonal) || "";

      if (servSealNorm && appSealNorm && servSealNorm !== appSealNorm) {
        addIssue({
          area: target.localizacao || rawServLoc || "Área não informada",
          poligonal: target.poligonal || rawServPoly || "—",
          tipo: "selo_vs_servico_codigo",
          tipoLabel: DB_TYPE_LABELS.selo_vs_servico_codigo,
          codigoApp: target.numero_selo,
          codigoPlanilha: rawServSeal,
          titular: owner,
          motivo: `Serviço vinculado ao selo ${target.numero_selo}, mas a planilha/serviço traz ${rawServSeal}.`,
        });
      } else if (servPolyCore && appPolyCore && servPolyCore !== appPolyCore) {
        addIssue({
          area: target.localizacao || rawServLoc || "Área não informada",
          poligonal: `${target.poligonal} (Planilha: ${rawServPoly})`,
          tipo: "selo_vs_servico_poligonal",
          tipoLabel: DB_TYPE_LABELS.selo_vs_servico_poligonal,
          codigoApp: target.numero_selo,
          codigoPlanilha: rawServSeal,
          titular: owner,
          motivo: `Selo ${target.numero_selo} está na Poligonal ${target.poligonal} no app, mas a planilha informa Poligonal ${rawServPoly}.`,
        });
      } else if (servLocNorm && appLocNorm && servLocNorm !== appLocNorm && !appLocNorm.includes(servLocNorm) && !servLocNorm.includes(appLocNorm)) {
        addIssue({
          area: target.localizacao,
          poligonal: target.poligonal,
          tipo: "selo_vs_servico_area",
          tipoLabel: DB_TYPE_LABELS.selo_vs_servico_area,
          codigoApp: target.numero_selo,
          codigoPlanilha: rawServSeal,
          titular: owner,
          motivo: `Área divergente: App "${target.localizacao}" vs Planilha "${rawServLoc}".`,
        });
      }
      continue;
    }

    // Sem selo_id: tenta achar por (loc, poly, seal)
    const exactMatch = seloByComposite.get(`${servLocNorm}::${servPolyCore}::${servSealNorm}`);
    if (exactMatch && exactMatch.length > 0) continue;

    // Achou na mesma área+selo, mas com poligonal diferente?
    const sameAreaDiffPoly = seloByAreaSeal.get(`${servLocNorm}::${servSealNorm}`);
    if (sameAreaDiffPoly && sameAreaDiffPoly.length > 0) {
      addIssue({
        area: sameAreaDiffPoly[0].localizacao,
        poligonal: `${sameAreaDiffPoly[0].poligonal} (Planilha: ${rawServPoly || "vazia"})`,
        tipo: "selo_vs_servico_poligonal",
        tipoLabel: DB_TYPE_LABELS.selo_vs_servico_poligonal,
        codigoApp: sameAreaDiffPoly[0].numero_selo,
        codigoPlanilha: rawServSeal,
        titular: owner,
        motivo: `Selo ${sameAreaDiffPoly[0].numero_selo} encontrado em outra poligonal no app (${sameAreaDiffPoly.map((x) => x.poligonal).join(", ")}) vs planilha (${rawServPoly || "vazia"}).`,
      });
      continue;
    }

    // Serviço não casou com nenhum selo cadastrado na área
    addIssue({
      area: rawServLoc || "Área não informada",
      poligonal: rawServPoly || "—",
      tipo: "servico_sem_selo_no_app",
      tipoLabel: DB_TYPE_LABELS.servico_sem_selo_no_app,
      codigoApp: "Não cadastrado",
      codigoPlanilha: rawServSeal,
      titular: owner,
      motivo: `Serviço importado com selo "${rawServSeal}" na área "${rawServLoc || "—"}", sem selo equivalente no cadastro do Checklist (pode ser nome de área divergente ou selo ainda não iniciado).`,
    });
  }

  const items = Array.from(aggregated.values()).sort(
    (a, b) =>
      a.area.localeCompare(b.area, "pt-BR", { sensitivity: "base" }) ||
      b.qtdLinhas - a.qtdLinhas,
  );

  const areaMap = new Map<string, DbAreaDivergenceSummary>();
  for (const item of items) {
    const bucket = areaMap.get(item.area) || {
      area: item.area,
      totalOcorrencias: 0,
      duplicadosOuFormato: 0,
      codigoDivergente: 0,
      poligonalOuAreaDivergente: 0,
      servicosSemSeloApp: 0,
      exemplos: [],
    };
    bucket.totalOcorrencias += 1;
    if (item.tipo === "duplicidade_ou_formato") bucket.duplicadosOuFormato += 1;
    else if (item.tipo === "selo_vs_servico_codigo") bucket.codigoDivergente += 1;
    else if (item.tipo === "selo_vs_servico_poligonal" || item.tipo === "selo_vs_servico_area") {
      bucket.poligonalOuAreaDivergente += 1;
    } else if (item.tipo === "servico_sem_selo_no_app") {
      bucket.servicosSemSeloApp += 1;
    }

    const ex = `${item.codigoPlanilha} / ${item.codigoApp}`;
    if (bucket.exemplos.length < 4 && !bucket.exemplos.includes(ex)) {
      bucket.exemplos.push(ex);
    }
    areaMap.set(item.area, bucket);
  }

  const byArea = Array.from(areaMap.values()).sort(
    (a, b) =>
      b.totalOcorrencias - a.totalOcorrencias ||
      a.area.localeCompare(b.area, "pt-BR", { sensitivity: "base" }),
  );

  return {
    totalOcorrencias: items.length,
    byArea,
    items,
  };
}

export async function exportDatabaseDivergencesExcel(
  report: DatabaseCodeDivergenceReport,
): Promise<string> {
  const XLSX = await import("xlsx");
  const wb = XLSX.utils.book_new();

  const resumoRows = report.byArea.map((a) => ({
    "Área / Localização": a.area,
    "Ocorrências (Selos/Grupos)": a.totalOcorrencias,
    "Duplicidade ou Formato (A2/A02)": a.duplicadosOuFormato,
    "Código Divergente (App × Planilha)": a.codigoDivergente,
    "Poligonal ou Área Divergente": a.poligonalOuAreaDivergente,
    "Serviço s/ Selo no App": a.servicosSemSeloApp,
    Exemplos: a.exemplos.join(" | "),
  }));
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      resumoRows.length > 0
        ? resumoRows
        : [{ Mensagem: "Nenhuma divergência encontrada no banco de dados." }],
    ),
    "Resumo por Área",
  );

  const detailRows = report.items.map((item) => ({
    "Área / Localização": item.area,
    Poligonal: item.poligonal,
    Tipo: item.tipoLabel,
    "Código no App (selos)": item.codigoApp,
    "Código na Planilha/Serviços": item.codigoPlanilha,
    Titular: item.titular,
    "Qtd. Linhas/Registros": item.qtdLinhas,
    "Motivo / Diagnóstico": item.motivo,
  }));
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      detailRows.length > 0
        ? detailRows
        : [{ Mensagem: "Nenhuma divergência encontrada." }],
    ),
    "Detalhamento Banco",
  );

  const todayIso = new Date().toISOString().slice(0, 10);
  const filename = `relatorio-divergencias-selos-areas-${todayIso}.xlsx`;
  XLSX.writeFile(wb, filename);
  return filename;
}

export type UploadedPdfIssueKind =
  | "pdf_duplicado_entre_selos"
  | "link_invalido"
  | "link_nao_otimizado"
  | "divergencia_com_lote"
  | "sem_titular_para_conferencia"
  | "conforme";

export interface UploadedPdfAuditItem {
  selo: SeloItem;
  titular: string;
  rawUrl: string;
  optimizedUrl: string | null;
  driveFileId: string | null;
  issueKind: UploadedPdfIssueKind;
  issueLabel: string;
  severity: "critico" | "atencao" | "ok";
  detail: string;
  duplicatePeers: string[];
}

export interface UploadedPdfAreaCoverage {
  area: string;
  totalSelos: number;
  comPdf: number;
  semPdf: number;
  duplicados: number;
  linksNaoOtimizados: number;
  semTitular: number;
  divergentesLote: number;
  percentualCobertura: number;
}

export interface UploadedPdfAuditReport {
  totalSelosAtivos: number;
  totalComPdf: number;
  totalSemPdf: number;
  totalDuplicados: number;
  totalLinksNaoOtimizados: number;
  totalLinksInvalidos: number;
  totalSemTitular: number;
  totalDivergentesLote: number;
  totalConformes: number;
  byArea: UploadedPdfAreaCoverage[];
  items: UploadedPdfAuditItem[];
}

const UPLOADED_ISSUE_LABELS: Record<UploadedPdfIssueKind, string> = {
  pdf_duplicado_entre_selos: "PDF repetido em 2+ selos (conflito)",
  link_invalido: "Link de PDF inválido/corrompido",
  link_nao_otimizado: "Link do Drive não otimizado (p/ converter)",
  divergencia_com_lote: "Conflito com PDFs do lote carregado",
  sem_titular_para_conferencia: "Sem titular indexado p/ conferência",
  conforme: "Conforme (link válido + titular)",
};

const SEVERITY_ORDER: Record<UploadedPdfAuditItem["severity"], number> = {
  critico: 0,
  atencao: 1,
  ok: 2,
};

/**
 * Audita todos os selos ativos que já possuem `laudo_pdf_url` no banco/cache:
 * - Detecta se o mesmo link/arquivo do Google Drive foi vinculado por engano a 2+ selos diferentes.
 * - Identifica links inválidos ou ainda no formato antigo (`/open?id=`) passíveis de otimização.
 * - Verifica se o selo possui titular em `servicos_selos` para conferência segura.
 * - Opcionalmente cruza contra um lote local de PDFs carregado na tela para apontar colisões.
 */
export function auditUploadedSealPdfs(params: {
  selos: SeloItem[];
  servicos: ServicoTitularSource[];
  moradoresCpf?: MoradorCpfSource[];
  batchResults?: PdfBatchMatchResult[];
}): UploadedPdfAuditReport {
  const activeSelos = params.selos.filter((s) => !s.deleted_at);
  const titularIndex = buildSeloTitularIndex(
    params.servicos || [],
    params.moradoresCpf || [],
  );

  // Agrupa selos que compartilham o mesmo arquivo (por Drive ID ou URL normalizada)
  const urlKeyToSelos = new Map<string, SeloItem[]>();
  const batchDocumentsBySeloId = new Map<string, Map<string, PdfBatchMatchResult>>();

  for (const r of params.batchResults || []) {
    if (r.matchedSelo) {
      const documents = batchDocumentsBySeloId.get(r.matchedSelo.id) || new Map();
      const current = documents.get(r.documentKey);
      if (!current || (r.isPrimaryVariant && !current.isPrimaryVariant)) {
        documents.set(r.documentKey, r);
      }
      batchDocumentsBySeloId.set(r.matchedSelo.id, documents);
    }
  }

  for (const selo of activeSelos) {
    const rawUrl = String(selo.laudo_pdf_url || "").trim();
    if (!rawUrl) continue;
    const optimized = buildOptimizedPdfOpenUrl(rawUrl);
    const driveId = extractGoogleDriveFileId(rawUrl);
    const dedupeKey = driveId
      ? `gdrive:${driveId}`
      : optimized
        ? `url:${optimized.toLowerCase()}`
        : `raw:${rawUrl.toLowerCase()}`;

    const group = urlKeyToSelos.get(dedupeKey) || [];
    group.push(selo);
    urlKeyToSelos.set(dedupeKey, group);
  }

  const areaCoverageMap = new Map<string, UploadedPdfAreaCoverage>();
  const items: UploadedPdfAuditItem[] = [];

  let totalComPdf = 0;
  let totalSemPdf = 0;
  let totalDuplicados = 0;
  let totalLinksNaoOtimizados = 0;
  let totalLinksInvalidos = 0;
  let totalSemTitular = 0;
  let totalDivergentesLote = 0;
  let totalConformes = 0;

  for (const selo of activeSelos) {
    const areaName = (selo.localizacao || "Área não informada").trim();
    const coverage = areaCoverageMap.get(areaName) || {
      area: areaName,
      totalSelos: 0,
      comPdf: 0,
      semPdf: 0,
      duplicados: 0,
      linksNaoOtimizados: 0,
      semTitular: 0,
      divergentesLote: 0,
      percentualCobertura: 0,
    };

    coverage.totalSelos += 1;

    const rawUrl = String(selo.laudo_pdf_url || "").trim();
    if (!rawUrl) {
      coverage.semPdf += 1;
      totalSemPdf += 1;
      areaCoverageMap.set(areaName, coverage);
      continue;
    }

    coverage.comPdf += 1;
    totalComPdf += 1;

    const cleanRaw = sanitizeExternalUrl(rawUrl);
    const optimizedUrl = buildOptimizedPdfOpenUrl(rawUrl);
    const driveFileId = extractGoogleDriveFileId(rawUrl);
    const titular = resolveSeloTitular(selo, titularIndex) || "";

    const dedupeKey = driveFileId
      ? `gdrive:${driveFileId}`
      : optimizedUrl
        ? `url:${optimizedUrl.toLowerCase()}`
        : `raw:${rawUrl.toLowerCase()}`;
    const sameFileSelos = urlKeyToSelos.get(dedupeKey) || [];
    const duplicatePeers = sameFileSelos
      .filter((other) => other.id !== selo.id)
      .map(
        (other) =>
          `${other.numero_selo} · ${other.localizacao} (Pol. ${other.poligonal})`,
      );

    const batchDocumentsForSelo = Array.from(
      batchDocumentsBySeloId.get(selo.id)?.values() || [],
    );
    const hasBatchMultiTargetConflict = batchDocumentsForSelo.length > 1;
    const isDriveUnoptimized = Boolean(
      cleanRaw && optimizedUrl && cleanRaw !== optimizedUrl && driveFileId,
    );

    let issueKind: UploadedPdfIssueKind = "conforme";
    let severity: UploadedPdfAuditItem["severity"] = "ok";
    let detail = titular
      ? `Link válido atribuído ao selo ${selo.numero_selo} (${titular}).`
      : "Link válido.";

    if (!cleanRaw || !optimizedUrl) {
      issueKind = "link_invalido";
      severity = "critico";
      detail =
        "A URL salva neste selo não é um link web válido ou foi bloqueada por segurança.";
      totalLinksInvalidos += 1;
    } else if (duplicatePeers.length > 0) {
      issueKind = "pdf_duplicado_entre_selos";
      severity = "critico";
      detail = `O mesmo PDF no Drive está vinculado simultaneamente a outro(s) ${duplicatePeers.length} selo(s): ${duplicatePeers.join(" | ")}.`;
      totalDuplicados += 1;
      coverage.duplicados += 1;
    } else if (hasBatchMultiTargetConflict) {
      issueKind = "divergencia_com_lote";
      severity = "critico";
      detail = `${batchDocumentsForSelo.length} documentos diferentes do lote carregado apontam para este selo: ${batchDocumentsForSelo.map((m) => m.fileName).join(", ")}.`;
      totalDivergentesLote += 1;
      coverage.divergentesLote += 1;
    } else if (isDriveUnoptimized) {
      issueKind = "link_nao_otimizado";
      severity = "atencao";
      detail =
        "Link antigo do Google Drive; recomenda-se converter para o padrão leve /file/d/.../view.";
      totalLinksNaoOtimizados += 1;
      coverage.linksNaoOtimizados += 1;
    } else if (!titular) {
      issueKind = "sem_titular_para_conferencia";
      severity = "atencao";
      detail =
        "Este selo possui PDF, mas não tem proprietário cadastrado em servicos_selos nem em moradores_cpf nesta área/poligonal para validar a titularidade.";
      totalSemTitular += 1;
      coverage.semTitular += 1;
    } else {
      totalConformes += 1;
    }

    items.push({
      selo,
      titular: titular || "—",
      rawUrl,
      optimizedUrl,
      driveFileId,
      issueKind,
      issueLabel: UPLOADED_ISSUE_LABELS[issueKind],
      severity,
      detail,
      duplicatePeers,
    });

    areaCoverageMap.set(areaName, coverage);
  }

  const byArea = Array.from(areaCoverageMap.values())
    .map((a) => ({
      ...a,
      percentualCobertura:
        a.totalSelos > 0 ? Math.round((a.comPdf / a.totalSelos) * 1000) / 10 : 0,
    }))
    .sort(
      (a, b) =>
        b.duplicados - a.duplicados ||
        b.comPdf - a.comPdf ||
        a.area.localeCompare(b.area, "pt-BR", { sensitivity: "base" }),
    );

  items.sort(
    (a, b) =>
      SEVERITY_ORDER[a.severity] - SEVERITY_ORDER[b.severity] ||
      a.selo.localizacao.localeCompare(b.selo.localizacao, "pt-BR", {
        sensitivity: "base",
      }) ||
      a.selo.numero_selo.localeCompare(b.selo.numero_selo, "pt-BR", {
        numeric: true,
      }),
  );

  return {
    totalSelosAtivos: activeSelos.length,
    totalComPdf,
    totalSemPdf,
    totalDuplicados,
    totalLinksNaoOtimizados,
    totalLinksInvalidos,
    totalSemTitular,
    totalDivergentesLote,
    totalConformes,
    byArea,
    items,
  };
}

export async function exportUploadedPdfAuditExcel(
  report: UploadedPdfAuditReport,
): Promise<string> {
  const XLSX = await import("xlsx");
  const wb = XLSX.utils.book_new();

  const areaRows = report.byArea.map((a) => ({
    "Área / Localização": a.area,
    "Selos Ativos": a.totalSelos,
    "Com OS (PDF)": a.comPdf,
    "Sem OS (PDF)": a.semPdf,
    "% Cobertura OS": `${a.percentualCobertura.toFixed(1)}%`,
    "PDFs Duplicados (Conflito)": a.duplicados,
    "Links Drive p/ Otimizar": a.linksNaoOtimizados,
    "Sem Titular p/ Conferir": a.semTitular,
    "Conflito com Lote": a.divergentesLote,
  }));
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      areaRows.length > 0
        ? areaRows
        : [{ Mensagem: "Nenhum selo cadastrado encontrado." }],
    ),
    "Cobertura por Área",
  );

  const issueRows = report.items
    .filter((i) => i.severity !== "ok")
    .map((i) => ({
      Gravidade: i.severity === "critico" ? "CRÍTICO" : "ATENÇÃO",
      Diagnóstico: i.issueLabel,
      "Área / Localização": i.selo.localizacao,
      Poligonal: i.selo.poligonal,
      Selo: i.selo.numero_selo,
      Status: i.selo.status === "finalizado" ? "Finalizado" : "Em andamento",
      Titular: i.titular,
      "Outros Selos c/ Mesmo PDF": i.duplicatePeers.join(" | ") || "—",
      "URL Salva": i.rawUrl,
      Detalhe: i.detail,
    }));
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      issueRows.length > 0
        ? issueRows
        : [{ Mensagem: "Nenhum conflito ou alerta encontrado nos PDFs já enviados." }],
    ),
    "Conflitos e Alertas",
  );

  const allPdfRows = report.items.map((i) => ({
    Situação: i.issueLabel,
    "Área / Localização": i.selo.localizacao,
    Poligonal: i.selo.poligonal,
    Selo: i.selo.numero_selo,
    Titular: i.titular,
    "URL Otimizada (OS)": i.optimizedUrl || i.rawUrl,
    "Drive File ID": i.driveFileId || "—",
  }));
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      allPdfRows.length > 0
        ? allPdfRows
        : [{ Mensagem: "Nenhum selo com PDF enviado até o momento." }],
    ),
    "Todos PDFs Enviados",
  );

  const todayIso = new Date().toISOString().slice(0, 10);
  const filename = `auditoria-pdfs-enviados-${todayIso}.xlsx`;
  XLSX.writeFile(wb, filename);
  return filename;
}
