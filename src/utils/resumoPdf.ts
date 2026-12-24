import { jsPDF } from "jspdf";
import type { ResumoResponse } from "../types/checklist";
import {
  formatCurrencyBRL,
  formatDateBR,
  todayIsoDate,
} from "../services/checklistClient";
import { summarizeBudgetAuditQuality } from "./executiveAnalytics";
import type {
  ControlePrazosResumo,
  PrevisoesContratoResumo,
  SeloOrcamentoAuditado,
  SelosOrcamentoResumo,
} from "./executiveAnalytics";
import { groupSealsByLocationAlpha } from "./resumoData";
export { groupSealsByLocationAlpha } from "./resumoData";

export interface ResumoLocalizacaoItem {
  localizacao: string;
  construtora: string;
  finalizados: number;
  previstos?: number | null;
  mediaDias: number | null;
  emAndamento: number;
  poligonais: string[];
}

export interface ResumoSeloEmAndamentoItem {
  numero_selo: string;
  construtora: string;
  localizacao: string;
  poligonal: string;
  data_inicio: string;
  dias_em_andamento: number | null;
}

interface BuildResumoPdfParams {
  data: ResumoResponse;
  localizacoes: ResumoLocalizacaoItem[];
  emAndamento?: ResumoSeloEmAndamentoItem[];
  construtoraFiltro: string;
  localizacaoFiltro?: string;
  totalEmAndamento: number;
}

function formatDecimal(value: number | null | undefined, digits = 2): string {
  if (value === null || value === undefined || Number.isNaN(value)) return "-";
  return value.toLocaleString("pt-BR", {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  });
}

function safeText(text: string): string {
  return String(text || "")
    .replace(/→/g, "->")
    .replace(/·/g, "-")
    .replace(/—/g, "-");
}

function truncateToWidth(doc: jsPDF, text: string, maxWidth: number): string {
  const clean = safeText(text);
  if (doc.getTextWidth(clean) <= maxWidth) return clean;
  let trimmed = clean;
  while (trimmed.length > 3 && doc.getTextWidth(`${trimmed}...`) > maxWidth) {
    trimmed = trimmed.slice(0, -1);
  }
  return `${trimmed}...`;
}

export function buildResumoPdf({
  data,
  localizacoes,
  emAndamento = [],
  construtoraFiltro,
  localizacaoFiltro = "",
  totalEmAndamento,
}: BuildResumoPdfParams): { blob: Blob; filename: string } {
  const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 14;
  const contentWidth = pageWidth - margin * 2;
  let y = 0;

  const ensureSpace = (neededMm: number) => {
    if (y + neededMm > pageHeight - 16) {
      doc.addPage();
      y = 16;
    }
  };

  // Cabeçalho principal
  doc.setFillColor(23, 107, 77); // #176b4d
  doc.rect(0, 0, pageWidth, 28, "F");

  doc.setTextColor(255, 255, 255);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.text("Checklist de Obras - Resumo", margin, 12);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  const hasResumoFilter = Boolean(construtoraFiltro.trim() || localizacaoFiltro.trim());
  const headerSubtitle = hasResumoFilter
    ? `Filtro personalizado: ${[construtoraFiltro ? `Construtora: ${safeText(construtoraFiltro)}` : "", localizacaoFiltro ? `Local: ${safeText(localizacaoFiltro)}` : ""].filter(Boolean).join("   |   ")}`
    : `Periodo: ${formatDateBR(data.resumo.inicio)} a ${formatDateBR(data.resumo.fim)}   |   Construtora: Todas`;
  const generatedLabel = `Gerado em ${new Date().toLocaleDateString("pt-BR")} ${new Date().toLocaleTimeString("pt-BR", {
    hour: "2-digit",
    minute: "2-digit",
  })}`;
  doc.text(truncateToWidth(doc, headerSubtitle, contentWidth), margin, 19);
  doc.setFontSize(8.5);
  doc.setTextColor(216, 240, 229);
  doc.text(generatedLabel, margin, 24);

  y = 36;

  if (!hasResumoFilter) {
    // 1. RESUMO TOTAL CONSTRUTORAS
    doc.setTextColor(15, 23, 42);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(12);
    doc.text("Resumo Total Construtoras", margin, y);
    y += 4;

    const kpis = [
      { label: "Em andamento (atual)", value: String(totalEmAndamento) },
      { label: "Finalizados", value: String(data.resumo.finalizados) },
      { label: "Total de selos", value: String(data.resumo.total_selos ?? 0) },
      {
        label: "% Executado",
        value:
          data.resumo.percentual_executado !== null &&
          data.resumo.percentual_executado !== undefined
            ? `${formatDecimal(data.resumo.percentual_executado, 1)}%`
            : "-",
      },
      { label: "Media de efetivo", value: formatDecimal(data.resumo.media_efetivo, 2) },
      {
        label: "Tempo medio execucao",
        value:
          data.resumo.tempo_medio_execucao !== null &&
          data.resumo.tempo_medio_execucao !== undefined
            ? `${formatDecimal(data.resumo.tempo_medio_execucao, 1)} d`
            : "-",
      },
      { label: "Localizacoes atendidas", value: String(data.resumo.total_localizacoes) },
    ];

    const cols = 4;
    const gap = 3;
    const cardW = (contentWidth - gap * (cols - 1)) / cols;
    const cardH = 15;

    kpis.forEach((kpi, idx) => {
      const row = Math.floor(idx / cols);
      const col = idx % cols;
      const x = margin + col * (cardW + gap);
      const cardY = y + row * (cardH + gap);

      doc.setFillColor(248, 250, 252);
      doc.setDrawColor(226, 232, 240);
      doc.roundedRect(x, cardY, cardW, cardH, 2, 2, "FD");

      doc.setFont("helvetica", "normal");
      doc.setFontSize(7.5);
      doc.setTextColor(100, 116, 139);
      doc.text(kpi.label, x + 2.5, cardY + 5);

      doc.setFont("helvetica", "bold");
      doc.setFontSize(12);
      doc.setTextColor(
        idx === 3 || idx === 5 ? 23 : 15,
        idx === 3 || idx === 5 ? 107 : 23,
        idx === 3 || idx === 5 ? 77 : 42,
      );
      doc.text(kpi.value, x + 2.5, cardY + 12);
    });

    const kpiRows = Math.ceil(kpis.length / cols);
    y += kpiRows * (cardH + gap) + 6;

    // 2. DESEMPENHO POR CONSTRUTORA
    if (data.resumo_construtoras.length > 0) {
      ensureSpace(22);
      doc.setTextColor(15, 23, 42);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(12);
      doc.text("Desempenho por Construtora", margin, y);
      y += 4;

      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.5, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8);
      doc.setTextColor(71, 85, 105);
      doc.text("Construtora", margin + 2, y + 5);
      doc.text("Finaliz.", margin + 84, y + 5, { align: "right" });
      doc.text("Total selos", margin + 108, y + 5, { align: "right" });
      doc.text("% Exec.", margin + 130, y + 5, { align: "right" });
      doc.text("Media", margin + 152, y + 5, { align: "right" });
      doc.text("Produtiv.", margin + contentWidth - 2, y + 5, { align: "right" });
      y += 7.5;

      data.resumo_construtoras.forEach((c) => {
        ensureSpace(8);
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8.5);
        doc.setTextColor(15, 23, 42);
        doc.text(truncateToWidth(doc, c.construtora, 66), margin + 2, y + 4.8);

        doc.setFont("helvetica", "normal");
        doc.text(String(c.finalizados), margin + 84, y + 4.8, { align: "right" });
        doc.text(String(c.total_selos ?? 0), margin + 108, y + 4.8, { align: "right" });

        doc.setFont("helvetica", "bold");
        doc.setTextColor(23, 107, 77);
        doc.text(
          c.percentual_executado !== null && c.percentual_executado !== undefined
            ? `${formatDecimal(c.percentual_executado, 1)}%`
            : "-",
          margin + 130,
          y + 4.8,
          { align: "right" },
        );

        doc.setFont("helvetica", "normal");
        doc.setTextColor(15, 23, 42);
        doc.text(formatDecimal(c.media_efetivo, 2), margin + 152, y + 4.8, { align: "right" });

        doc.setFont("helvetica", "bold");
        doc.setTextColor(23, 107, 77);
        doc.text(formatDecimal(c.produtividade, 4), margin + contentWidth - 2, y + 4.8, {
          align: "right",
        });

        doc.setDrawColor(241, 245, 249);
        doc.line(margin, y + 7, margin + contentWidth, y + 7);
        y += 7;
      });
      y += 7;
    }
  }

  // 3. RESUMO POR LOCALIZAÇÃO
  ensureSpace(22);
  doc.setTextColor(15, 23, 42);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(12);
  const filtroResumoPdf = [construtoraFiltro, localizacaoFiltro].filter(Boolean).map(safeText).join(" - ");
  doc.text(
    filtroResumoPdf
      ? `Resumo por Localizacao (${filtroResumoPdf})`
      : "Resumo por Localizacao",
    margin,
    y,
  );
  y += 4;

  if (localizacoes.length === 0) {
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9.5);
    doc.setTextColor(100, 116, 139);
    doc.text("Nenhuma localizacao com registros neste periodo.", margin, y + 4);
    y += 10;
  } else {
    const hasPrevistos = localizacoes.some(
      (loc) => loc.previstos !== null && loc.previstos !== undefined,
    );
    const drawLocHeader = () => {
      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.5, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8);
      doc.setTextColor(71, 85, 105);
      if (hasPrevistos) {
        doc.text("Localizacao", margin + 2, y + 5);
        doc.text("Construtora", margin + 62, y + 5);
        doc.text("Em and.", margin + 112, y + 5, { align: "right" });
        doc.text("Finaliz.", margin + 132, y + 5, { align: "right" });
        doc.text("Previst.", margin + 154, y + 5, { align: "right" });
        doc.text("Media (dias)", margin + contentWidth - 2, y + 5, { align: "right" });
      } else {
        doc.text("Localizacao", margin + 2, y + 5);
        doc.text("Construtora", margin + 74, y + 5);
        doc.text("Em andam.", margin + 124, y + 5, { align: "right" });
        doc.text("Finalizados", margin + 150, y + 5, { align: "right" });
        doc.text("Media (dias)", margin + contentWidth - 2, y + 5, { align: "right" });
      }
      y += 7.5;
    };

    drawLocHeader();
    localizacoes.forEach((loc, idx) => {
      if (y + 7.5 > pageHeight - 16) {
        doc.addPage();
        y = 16;
        drawLocHeader();
      }
      if (idx % 2 === 1) {
        doc.setFillColor(248, 250, 252);
        doc.rect(margin, y, contentWidth, 7, "F");
      }
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.5);
      doc.setTextColor(15, 23, 42);
      doc.text(truncateToWidth(doc, loc.localizacao, hasPrevistos ? 56 : 68), margin + 2, y + 4.8);

      doc.setFont("helvetica", "normal");
      doc.setTextColor(71, 85, 105);
      doc.text(
        truncateToWidth(doc, loc.construtora, hasPrevistos ? 30 : 34),
        margin + (hasPrevistos ? 62 : 74),
        y + 4.8,
      );

      doc.setFont("helvetica", "bold");
      doc.setTextColor(15, 23, 42);
      doc.text(String(loc.emAndamento), margin + (hasPrevistos ? 112 : 124), y + 4.8, {
        align: "right",
      });

      doc.setFont("helvetica", "bold");
      doc.setTextColor(23, 107, 77);
      doc.text(String(loc.finalizados), margin + (hasPrevistos ? 132 : 150), y + 4.8, {
        align: "right",
      });

      if (hasPrevistos) {
        doc.setFont("helvetica", "normal");
        doc.setTextColor(15, 23, 42);
        doc.text(
          loc.previstos !== null && loc.previstos !== undefined ? String(loc.previstos) : "-",
          margin + 154,
          y + 4.8,
          { align: "right" },
        );
      }

      doc.setFont("helvetica", "normal");
      doc.setTextColor(15, 23, 42);
      doc.text(
        loc.mediaDias !== null ? `${formatDecimal(loc.mediaDias, 1)} d` : "-",
        margin + contentWidth - 2,
        y + 4.8,
        { align: "right" },
      );

      doc.setDrawColor(241, 245, 249);
      doc.line(margin, y + 7, margin + contentWidth, y + 7);
      y += 7;
    });
    y += 7;
  }

  interface SealTableRow {
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
    col5Text: string;
    diasText: string;
  }

  const renderGroupedSealsSection = (options: {
    title: string;
    col5Header: string;
    rows: SealTableRow[];
    groupHeaderRgb: [number, number, number];
    groupTextRgb: [number, number, number];
  }) => {
    if (options.rows.length === 0) return;

    const grouped = groupSealsByLocationAlpha(options.rows);
    ensureSpace(26);
    doc.setTextColor(15, 23, 42);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(12);
    doc.text(safeText(options.title), margin, y);
    y += 4;

    const drawSealsHeader = () => {
      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.5, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8);
      doc.setTextColor(71, 85, 105);
      doc.text("Selo", margin + 2, y + 5);
      doc.text("Localizacao", margin + 28, y + 5);
      doc.text("Polig.", margin + 106, y + 5);
      doc.text("Inicio", margin + 124, y + 5);
      doc.text(safeText(options.col5Header), margin + 148, y + 5);
      doc.text("Dias", margin + contentWidth - 2, y + 5, { align: "right" });
      y += 7.5;
    };

    drawSealsHeader();

    for (const group of grouped) {
      // Garante cabeçalho de localização + ao menos 1 linha juntos na mesma página
      if (y + 13.6 > pageHeight - 16) {
        doc.addPage();
        y = 16;
        drawSealsHeader();
      }

      doc.setFillColor(...options.groupHeaderRgb);
      doc.rect(margin, y, contentWidth, 6.8, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.2);
      doc.setTextColor(...options.groupTextRgb);
      doc.text(
        truncateToWidth(doc, group.localizacao, contentWidth - 36),
        margin + 2,
        y + 4.7,
      );
      doc.setFont("helvetica", "normal");
      doc.setFontSize(7.8);
      doc.text(
        `${group.items.length} ${group.items.length === 1 ? "selo" : "selos"}`,
        margin + contentWidth - 2,
        y + 4.7,
        { align: "right" },
      );
      doc.setDrawColor(226, 232, 240);
      doc.line(margin, y + 6.8, margin + contentWidth, y + 6.8);
      y += 6.8;

      group.items.forEach((s, idx) => {
        if (y + 7 > pageHeight - 16) {
          doc.addPage();
          y = 16;
          drawSealsHeader();
        }
        if (idx % 2 === 1) {
          doc.setFillColor(248, 250, 252);
          doc.rect(margin, y, contentWidth, 6.8, "F");
        }

        doc.setFont("helvetica", "bold");
        doc.setFontSize(8.2);
        doc.setTextColor(15, 23, 42);
        doc.text(truncateToWidth(doc, String(s.numero_selo), 24), margin + 2, y + 4.6);

        doc.setFont("helvetica", "normal");
        doc.text(truncateToWidth(doc, s.localizacao, 74), margin + 28, y + 4.6);
        doc.text(truncateToWidth(doc, String(s.poligonal), 16), margin + 106, y + 4.6);
        doc.text(s.data_inicio ? formatDateBR(s.data_inicio) : "-", margin + 124, y + 4.6);
        doc.text(truncateToWidth(doc, s.col5Text, 24), margin + 148, y + 4.6);
        doc.text(s.diasText, margin + contentWidth - 2, y + 4.6, { align: "right" });

        doc.setDrawColor(241, 245, 249);
        doc.line(margin, y + 6.8, margin + contentWidth, y + 6.8);
        y += 6.8;
      });
    }

    y += 7;
  };

  // 4. SELOS EM ANDAMENTO (antes dos finalizados, agrupados por localização A-Z)
  renderGroupedSealsSection({
    title: `Selos em Andamento (${emAndamento.length})`,
    col5Header: "Situacao",
    groupHeaderRgb: [239, 246, 255],
    groupTextRgb: [30, 64, 175],
    rows: emAndamento.map((s) => ({
      numero_selo: s.numero_selo,
      localizacao: s.localizacao,
      poligonal: s.poligonal,
      data_inicio: s.data_inicio,
      col5Text: "Em and.",
      diasText: s.dias_em_andamento !== null ? String(s.dias_em_andamento) : "-",
    })),
  });

  // 5. SELOS FINALIZADOS NO PERÍODO (agrupados por localização A-Z)
  renderGroupedSealsSection({
    title: `Selos Finalizados (${data.finalizados.length})`,
    col5Header: "Fim",
    groupHeaderRgb: [236, 253, 245],
    groupTextRgb: [23, 107, 77],
    rows: data.finalizados.map((s) => ({
      numero_selo: s.numero_selo,
      localizacao: s.localizacao,
      poligonal: s.poligonal,
      data_inicio: s.data_inicio,
      col5Text: formatDateBR(s.data_fim),
      diasText: String(s.duracao_dias),
    })),
  });

  // Paginação no rodapé
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(148, 163, 184);
    doc.text(
      `Checklist de Obras - Pagina ${p} de ${totalPages}`,
      pageWidth / 2,
      pageHeight - 7,
      { align: "center" },
    );
  }

  const filename = `resumo-checklist-${data.resumo.inicio}-a-${data.resumo.fim}.pdf`;
  const blob = doc.output("blob");
  return { blob, filename };
}

export function triggerPdfDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export async function shareOrDownloadResumoPdf(
  params: BuildResumoPdfParams,
  preferShare: boolean,
): Promise<"shared" | "downloaded" | "cancelled"> {
  const { blob, filename } = buildResumoPdf(params);

  if (preferShare && typeof navigator !== "undefined" && typeof navigator.share === "function") {
    try {
      const file = new File([blob], filename, { type: "application/pdf" });
      if (!navigator.canShare || navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: "Resumo - Checklist de Obras",
          text: `Resumo de ${formatDateBR(params.data.resumo.inicio)} a ${formatDateBR(params.data.resumo.fim)}`,
          files: [file],
        });
        return "shared";
      }
    } catch (err) {
      if (err instanceof Error && err.name === "AbortError") {
        return "cancelled";
      }
      // Fallback to direct download if browser/webview blocks file sharing
    }
  }

  triggerPdfDownload(blob, filename);
  return "downloaded";
}

export type PrazoPrintOption = "todos" | "em_atraso" | "dentro_do_prazo";
export type TetoPrintOption = "todos" | "conformes" | "acima";

export interface BuildPrazosPdfParams {
  controlePrazos: ControlePrazosResumo;
  previsoesContrato?: PrevisoesContratoResumo | null;
  incluirPrevisoes?: boolean;
  filtroPrazo: PrazoPrintOption;
  construtoraFiltro: string;
  localizacaoFiltro?: string;
}

const PRAZO_FILTER_LABELS: Record<PrazoPrintOption, string> = {
  todos: "Todos os selos em andamento",
  em_atraso: "Somente selos em atraso",
  dentro_do_prazo: "Somente selos no prazo",
};

export function buildPrazosPdf({
  controlePrazos,
  previsoesContrato,
  incluirPrevisoes = false,
  filtroPrazo,
  construtoraFiltro,
  localizacaoFiltro = "",
}: BuildPrazosPdfParams): { blob: Blob; filename: string } {
  const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 14;
  const contentWidth = pageWidth - margin * 2;
  let y = 0;

  const ensureSpace = (neededMm: number) => {
    if (y + neededMm > pageHeight - 16) {
      doc.addPage();
      y = 16;
    }
  };

  // Cabeçalho azul institucional
  doc.setFillColor(29, 78, 216); // blue-700
  doc.rect(0, 0, pageWidth, 28, "F");

  doc.setTextColor(255, 255, 255);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.text("Checklist de Obras - Previsao e Controle de Prazos", margin, 12);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(9);
  const filterLabel = `Filtro: ${PRAZO_FILTER_LABELS[filtroPrazo]}`;
  const companyLabel = construtoraFiltro
    ? `Construtora: ${safeText(construtoraFiltro)}`
    : "Construtora: Todas";
  const locLabel = localizacaoFiltro ? ` | Local: ${safeText(localizacaoFiltro)}` : "";
  const generatedLabel = `Gerado em ${new Date().toLocaleDateString("pt-BR")} ${new Date().toLocaleTimeString("pt-BR", {
    hour: "2-digit",
    minute: "2-digit",
  })}`;
  doc.text(truncateToWidth(doc, `${filterLabel} | ${companyLabel}${locLabel}`, contentWidth), margin, 19);
  doc.setFontSize(8.2);
  doc.setTextColor(219, 234, 254);
  doc.text(generatedLabel, margin, 24);

  y = 35;

  // KPIs de prazo
  const kpis = [
    { label: "Em andamento", value: String(controlePrazos.totalEmAndamento), color: [15, 23, 42] as const },
    { label: "Em atraso", value: String(controlePrazos.emAtrasoCount), color: [190, 18, 60] as const },
    { label: "No prazo", value: String(controlePrazos.dentroPrazoCount), color: [23, 107, 77] as const },
    { label: "Sem media", value: String(controlePrazos.semReferenciaCount), color: [71, 85, 105] as const },
  ];
  const kpiGap = 3;
  const kpiW = (contentWidth - kpiGap * 3) / 4;
  kpis.forEach((kpi, idx) => {
    const x = margin + idx * (kpiW + kpiGap);
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
    doc.roundedRect(x, y, kpiW, 15, 2, 2, "FD");
    doc.setFont("helvetica", "normal");
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    doc.text(kpi.label, x + 2.5, y + 5);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(12);
    doc.setTextColor(kpi.color[0], kpi.color[1], kpi.color[2]);
    doc.text(kpi.value, x + 2.5, y + 12);
  });
  y += 22;

  // Seção opcional de Previsão de término (PC)
  const hasPrazosFilter = Boolean(construtoraFiltro.trim() || localizacaoFiltro.trim());
  if (incluirPrevisoes && previsoesContrato) {
    if (!hasPrazosFilter && previsoesContrato.porConstrutora.length > 0) {
      ensureSpace(22);
      doc.setTextColor(15, 23, 42);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(11.5);
      doc.text("Previsao Global de Contrato por Construtora", margin, y);
      y += 4;

      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.5, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8);
      doc.setTextColor(71, 85, 105);
      doc.text("Construtora", margin + 2, y + 5);
      doc.text("Entreg./Est.", margin + 78, y + 5, { align: "right" });
      doc.text("Rest.", margin + 96, y + 5, { align: "right" });
      doc.text("Media exec.", margin + 124, y + 5, { align: "right" });
      doc.text("Ritmo", margin + 150, y + 5, { align: "right" });
      doc.text("Previsao", margin + contentWidth - 2, y + 5, { align: "right" });
      y += 7.5;

      previsoesContrato.porConstrutora.forEach((c) => {
        ensureSpace(7.5);
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8.2);
        doc.setTextColor(15, 23, 42);
        doc.text(truncateToWidth(doc, c.construtora, 54), margin + 2, y + 4.8);
        doc.setFont("helvetica", "normal");
        doc.text(`${c.finalizados}/${c.totalEstimado}`, margin + 78, y + 4.8, { align: "right" });
        doc.text(String(c.restantes), margin + 96, y + 4.8, { align: "right" });
        doc.text(
          c.tempoMedioExecucaoDias !== null ? `${formatDecimal(c.tempoMedioExecucaoDias, 1)} d` : "-",
          margin + 124,
          y + 4.8,
          { align: "right" },
        );
        doc.text(
          c.mediaDiasPorEntrega !== null ? `${formatDecimal(c.mediaDiasPorEntrega, 2)} d/s` : "-",
          margin + 150,
          y + 4.8,
          { align: "right" },
        );
        doc.setFont("helvetica", "bold");
        doc.setTextColor(29, 78, 216);
        const prevTxt = c.concluido
          ? "Concluido"
          : c.dataPrevisaoIso
            ? formatDateBR(c.dataPrevisaoIso)
            : "Sem hist.";
        doc.text(prevTxt, margin + contentWidth - 2, y + 4.8, { align: "right" });
        doc.setDrawColor(241, 245, 249);
        doc.line(margin, y + 7, margin + contentWidth, y + 7);
        y += 7;
      });
      y += 6;
    }

    if (previsoesContrato.porArea.length > 0) {
      ensureSpace(22);
      doc.setTextColor(15, 23, 42);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(11.5);
      doc.text("Previsao de Termino por Area", margin, y);
      y += 4;

      const drawAreaHeader = () => {
        doc.setFillColor(241, 245, 249);
        doc.rect(margin, y, contentWidth, 7.5, "F");
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8);
        doc.setTextColor(71, 85, 105);
        doc.text("Area / Localizacao", margin + 2, y + 5);
        doc.text("Construtora", margin + 62, y + 5);
        doc.text("Entreg./Est.", margin + 108, y + 5, { align: "right" });
        doc.text("Rest.", margin + 126, y + 5, { align: "right" });
        doc.text("Media", margin + 148, y + 5, { align: "right" });
        doc.text("Previsao", margin + contentWidth - 2, y + 5, { align: "right" });
        y += 7.5;
      };

      drawAreaHeader();
      previsoesContrato.porArea.forEach((a, idx) => {
        if (y + 7.5 > pageHeight - 16) {
          doc.addPage();
          y = 16;
          drawAreaHeader();
        }
        if (idx % 2 === 1) {
          doc.setFillColor(248, 250, 252);
          doc.rect(margin, y, contentWidth, 7, "F");
        }
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8.2);
        doc.setTextColor(15, 23, 42);
        doc.text(truncateToWidth(doc, a.localizacao, 56), margin + 2, y + 4.8);
        doc.setFont("helvetica", "normal");
        doc.setTextColor(71, 85, 105);
        doc.text(truncateToWidth(doc, a.construtora, 28), margin + 62, y + 4.8);
        doc.setTextColor(15, 23, 42);
        doc.text(`${a.finalizados}/${a.totalEstimado}`, margin + 108, y + 4.8, { align: "right" });
        doc.text(String(a.restantes), margin + 126, y + 4.8, { align: "right" });
        doc.text(
          a.tempoMedioExecucaoDias !== null ? `${formatDecimal(a.tempoMedioExecucaoDias, 1)} d` : "-",
          margin + 148,
          y + 4.8,
          { align: "right" },
        );
        doc.setFont("helvetica", "bold");
        doc.setTextColor(29, 78, 216);
        const prevTxt = a.concluida
          ? "Concluida"
          : a.dataPrevisaoIso
            ? formatDateBR(a.dataPrevisaoIso)
            : "Aguardando";
        doc.text(prevTxt, margin + contentWidth - 2, y + 4.8, { align: "right" });
        doc.setDrawColor(241, 245, 249);
        doc.line(margin, y + 7, margin + contentWidth, y + 7);
        y += 7;
      });
      y += 7;
    }
  }

  // Tabela de Controle de Prazos (filtrada pela escolha do usuário)
  const itensFiltrados =
    filtroPrazo === "todos"
      ? controlePrazos.itens
      : controlePrazos.itens.filter((i) => i.statusPrazo === filtroPrazo);

  ensureSpace(22);
  doc.setTextColor(15, 23, 42);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11.5);
  doc.text(`Controle de Prazos - ${PRAZO_FILTER_LABELS[filtroPrazo]} (${itensFiltrados.length})`, margin, y);
  y += 4;

  if (itensFiltrados.length === 0) {
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9.5);
    doc.setTextColor(100, 116, 139);
    doc.text("Nenhum selo em andamento para esta selecao.", margin, y + 5);
  } else {
    const drawPrazosHeader = () => {
      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.5, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8);
      doc.setTextColor(71, 85, 105);
      doc.text("Selo", margin + 2, y + 5);
      doc.text("Localizacao", margin + 22, y + 5);
      doc.text("Construtora", margin + 74, y + 5);
      doc.text("Pol.", margin + 105, y + 5);
      doc.text("Inicio", margin + 120, y + 5);
      doc.text("Exec.", margin + 146, y + 5, { align: "right" });
      doc.text("Media", margin + 162, y + 5, { align: "right" });
      doc.text("Situacao", margin + contentWidth - 2, y + 5, { align: "right" });
      y += 7.5;
    };

    drawPrazosHeader();
    itensFiltrados.forEach((item, idx) => {
      if (y + 7.5 > pageHeight - 16) {
        doc.addPage();
        y = 16;
        drawPrazosHeader();
      }
      if (idx % 2 === 1) {
        doc.setFillColor(248, 250, 252);
        doc.rect(margin, y, contentWidth, 7, "F");
      }

      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.2);
      doc.setTextColor(15, 23, 42);
      doc.text(truncateToWidth(doc, String(item.numeroSelo), 18), margin + 2, y + 4.8);

      doc.setFont("helvetica", "normal");
      doc.text(truncateToWidth(doc, item.localizacao, 48), margin + 22, y + 4.8);
      doc.setTextColor(71, 85, 105);
      doc.text(truncateToWidth(doc, item.construtora, 27), margin + 74, y + 4.8);
      doc.text(truncateToWidth(doc, String(item.poligonal), 12), margin + 105, y + 4.8);
      doc.setTextColor(15, 23, 42);
      doc.text(formatDateBR(item.dataInicio), margin + 120, y + 4.8);
      doc.text(`${item.diasEmAndamento} d`, margin + 146, y + 4.8, { align: "right" });
      doc.text(
        item.mediaReferenciaDias !== null ? `${formatDecimal(item.mediaReferenciaDias, 1)} d` : "-",
        margin + 162,
        y + 4.8,
        { align: "right" },
      );

      doc.setFont("helvetica", "bold");
      if (item.statusPrazo === "em_atraso") {
        doc.setTextColor(190, 18, 60);
        doc.text(`+${formatDecimal(item.diferencaDias ?? 0, 1)} d`, margin + contentWidth - 2, y + 4.8, {
          align: "right",
        });
      } else if (item.statusPrazo === "dentro_do_prazo") {
        doc.setTextColor(23, 107, 77);
        doc.text("No prazo", margin + contentWidth - 2, y + 4.8, { align: "right" });
      } else {
        doc.setTextColor(100, 116, 139);
        doc.text("Sem media", margin + contentWidth - 2, y + 4.8, { align: "right" });
      }

      doc.setDrawColor(241, 245, 249);
      doc.line(margin, y + 7, margin + contentWidth, y + 7);
      y += 7;
    });
  }

  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(148, 163, 184);
    doc.text(
      `Checklist de Obras - Prazos - Pagina ${p} de ${totalPages}`,
      pageWidth / 2,
      pageHeight - 7,
      { align: "center" },
    );
  }

  const filename = `prazos-checklist-${filtroPrazo}-${todayIsoDate()}.pdf`;
  return { blob: doc.output("blob"), filename };
}

export async function shareOrDownloadPrazosPdf(
  params: BuildPrazosPdfParams,
  preferShare: boolean,
): Promise<"shared" | "downloaded" | "cancelled"> {
  const { blob, filename } = buildPrazosPdf(params);

  if (preferShare && typeof navigator !== "undefined" && typeof navigator.share === "function") {
    try {
      const file = new File([blob], filename, { type: "application/pdf" });
      if (!navigator.canShare || navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: "Controle de Prazos - Checklist de Obras",
          text: PRAZO_FILTER_LABELS[params.filtroPrazo],
          files: [file],
        });
        return "shared";
      }
    } catch (err) {
      if (err instanceof Error && err.name === "AbortError") {
        return "cancelled";
      }
    }
  }

  triggerPdfDownload(blob, filename);
  return "downloaded";
}

export interface BuildTetoOrcamentoPdfParams {
  orcamentoResumo: SelosOrcamentoResumo;
  itens: SeloOrcamentoAuditado[];
  filtroTeto: TetoPrintOption;
  tetoValor: number;
  construtoraFiltro: string;
  localizacaoFiltro?: string;
}

const TETO_FILTER_LABELS: Record<TetoPrintOption, string> = {
  todos: "Todos os selos auditados",
  conformes: "Somente selos conformes (<= teto)",
  acima: "Somente selos acima do orcado",
};

export function buildTetoOrcamentoPdf({
  orcamentoResumo,
  itens,
  filtroTeto,
  tetoValor,
  construtoraFiltro,
  localizacaoFiltro = "",
}: BuildTetoOrcamentoPdfParams): { blob: Blob; filename: string } {
  const quality = summarizeBudgetAuditQuality(itens);
  const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 14;
  const contentWidth = pageWidth - margin * 2;
  let y = 0;

  // Cabeçalho rose-700 institucional
  doc.setFillColor(190, 18, 60);
  doc.rect(0, 0, pageWidth, 28, "F");

  doc.setTextColor(255, 255, 255);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.text("Checklist de Obras - Auditoria Financeira por Selo", margin, 12);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(9);
  const filterLabel = `${TETO_FILTER_LABELS[filtroTeto]} | Teto: ${formatCurrencyBRL(tetoValor)}`;
  const companyLabel = construtoraFiltro
    ? `Construtora: ${safeText(construtoraFiltro)}`
    : "Construtora: Todas";
  const locLabel = localizacaoFiltro ? ` | Local: ${safeText(localizacaoFiltro)}` : "";
  const generatedLabel = `Gerado em ${new Date().toLocaleDateString("pt-BR")} ${new Date().toLocaleTimeString("pt-BR", {
    hour: "2-digit",
    minute: "2-digit",
  })}`;
  doc.text(truncateToWidth(doc, `${filterLabel} | ${companyLabel}${locLabel}`, contentWidth), margin, 19);
  doc.setFontSize(8.2);
  doc.setTextColor(255, 228, 230);
  doc.text(generatedLabel, margin, 24);

  y = 35;

  const kpis = [
    { label: "Selos auditados", value: String(orcamentoResumo.totalAuditados), color: [15, 23, 42] as const },
    { label: "Conformes (<= teto)", value: String(orcamentoResumo.totalConformes), color: [23, 107, 77] as const },
    { label: "Acima do orcado", value: String(orcamentoResumo.totalAcimaTeto), color: [190, 18, 60] as const },
    {
      label: "Estouro acumulado",
      value: formatCurrencyBRL(orcamentoResumo.totalExcedente),
      color: [190, 18, 60] as const,
    },
  ];
  const kpiGap = 3;
  const kpiW = (contentWidth - kpiGap * 3) / 4;
  kpis.forEach((kpi, idx) => {
    const x = margin + idx * (kpiW + kpiGap);
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
    doc.roundedRect(x, y, kpiW, 15, 2, 2, "FD");
    doc.setFont("helvetica", "normal");
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    doc.text(kpi.label, x + 2.5, y + 5);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(idx === 3 ? 10.5 : 12);
    doc.setTextColor(kpi.color[0], kpi.color[1], kpi.color[2]);
    doc.text(kpi.value, x + 2.5, y + 12);
  });
  y += 19;

  if (quality.sealsWithAlerts > 0) {
    doc.setFillColor(255, 251, 235);
    doc.setDrawColor(245, 158, 11);
    doc.roundedRect(margin, y, contentWidth, 15, 2, 2, "FD");
    doc.setFont("helvetica", "bold");
    doc.setFontSize(7.5);
    doc.setTextColor(120, 53, 15);
    const warningLine =
      "ATENCAO: " +
      quality.sealsWithAlerts +
      " selo(s) deste relatorio exigem conferencia da base.";
    doc.text(truncateToWidth(doc, warningLine, contentWidth - 6), margin + 3, y + 5.5);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(6.8);
    const qualityLine =
      quality.ignoredDuplicateRows +
      " linha(s) repetida(s) consolidadas; " +
      quality.sealsWithColWDivergence +
      " diferenca(s) com Col. W; " +
      quality.sealsWithMixedSources +
      " mistura(s) de fonte(s); " +
      quality.sealsWithoutColW +
      " sem valor original da Col. W.";
    doc.text(truncateToWidth(doc, qualityLine, contentWidth - 6), margin + 3, y + 11);
    y += 18;
  }

  // Análise financeira do projeto (Orçado × Realizado · Economia − Estouro)
  const isOverBudget = orcamentoResumo.saldoLiquido < 0;
  doc.setFillColor(isOverBudget ? 255 : 236, isOverBudget ? 241 : 253, isOverBudget ? 242 : 245);
  doc.setDrawColor(isOverBudget ? 253 : 167, isOverBudget ? 164 : 243, isOverBudget ? 175 : 208);
  doc.roundedRect(margin, y, contentWidth, 16, 2, 2, "FD");
  doc.setFont("helvetica", "bold");
  doc.setFontSize(8.2);
  doc.setTextColor(isOverBudget ? 159 : 23, isOverBudget ? 18 : 107, isOverBudget ? 57 : 77);
  const verdict = isOverBudget
    ? `PROJETO ACIMA DA META: estouro liquido de ${formatCurrencyBRL(Math.abs(orcamentoResumo.saldoLiquido))} (${orcamentoResumo.percentualConsumido.toFixed(1).replace(".", ",")}% consumido)`
    : `PROJETO DENTRO DA META: economia liquida de ${formatCurrencyBRL(orcamentoResumo.saldoLiquido)} (${orcamentoResumo.percentualConsumido.toFixed(1).replace(".", ",")}% consumido)`;
  doc.text(truncateToWidth(doc, verdict, contentWidth - 6), margin + 3, y + 5.5);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(7.4);
  doc.setTextColor(51, 65, 85);
  const eqLine = `Orcado total: ${formatCurrencyBRL(orcamentoResumo.totalOrcado)} | Calculado: ${formatCurrencyBRL(orcamentoResumo.totalRealizado)} | Estouro bruto: -${formatCurrencyBRL(orcamentoResumo.totalExcedente)} | Economia: +${formatCurrencyBRL(orcamentoResumo.totalEconomia)}`;
  doc.text(truncateToWidth(doc, eqLine, contentWidth - 6), margin + 3, y + 11.5);
  y += 21;

  doc.setTextColor(15, 23, 42);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11.5);
  doc.text(`${TETO_FILTER_LABELS[filtroTeto]} (${itens.length})`, margin, y);
  y += 4;

  if (itens.length === 0) {
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9.5);
    doc.setTextColor(100, 116, 139);
    doc.text("Nenhum selo encontrado para esta selecao.", margin, y + 5);
  } else {
    const drawTetoHeader = () => {
      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.5, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(7.8);
      doc.setTextColor(71, 85, 105);
      doc.text("Selo", margin + 2, y + 5);
      doc.text("Localizacao / Polig.", margin + 20, y + 5);
      doc.text("Construtora", margin + 68, y + 5);
      doc.text("Proprietario", margin + 92, y + 5);
      doc.text("Valor final", margin + 146, y + 5, { align: "right" });
      doc.text("Dif. Teto", margin + 170, y + 5, { align: "right" });
      doc.text("%", margin + contentWidth - 2, y + 5, { align: "right" });
      y += 7.5;
    };

    drawTetoHeader();
    itens.forEach((item, idx) => {
      if (y + 7.5 > pageHeight - 16) {
        doc.addPage();
        y = 16;
        drawTetoHeader();
      }
      if (idx % 2 === 1) {
        doc.setFillColor(248, 250, 252);
        doc.rect(margin, y, contentWidth, 7, "F");
      }

      doc.setFont("helvetica", "bold");
      doc.setFontSize(8);
      doc.setTextColor(15, 23, 42);
      doc.text(truncateToWidth(doc, String(item.numeroSelo), 16), margin + 2, y + 4.8);

      doc.setFont("helvetica", "normal");
      const locText = item.localizacao
        ? item.poligonal
          ? `${item.localizacao} (P.${item.poligonal})`
          : item.localizacao
        : "Nao informada";
      doc.text(truncateToWidth(doc, locText, 45), margin + 20, y + 4.8);
      doc.setTextColor(71, 85, 105);
      doc.text(truncateToWidth(doc, item.construtora, 21), margin + 68, y + 4.8);
      doc.text(truncateToWidth(doc, item.proprietario || "-", 31), margin + 92, y + 4.8);

      doc.setFont("helvetica", "bold");
      doc.setTextColor(15, 23, 42);
      doc.text(formatCurrencyBRL(item.valorFinalTotal), margin + 146, y + 4.8, { align: "right" });

      if (item.isAcima) {
        doc.setTextColor(190, 18, 60);
        doc.text(`+${formatCurrencyBRL(item.excedente)}`, margin + 170, y + 4.8, { align: "right" });
      } else {
        doc.setTextColor(23, 107, 77);
        doc.text(`-${formatCurrencyBRL(Math.abs(item.excedente))}`, margin + 170, y + 4.8, {
          align: "right",
        });
      }

      doc.text(`${formatDecimal(item.percentualTeto, 1)}%`, margin + contentWidth - 2, y + 4.8, {
        align: "right",
      });

      doc.setDrawColor(241, 245, 249);
      doc.line(margin, y + 7, margin + contentWidth, y + 7);
      y += 7;
    });
  }

  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(148, 163, 184);
    doc.text(
      `Checklist de Obras - Teto Orcamentario - Pagina ${p} de ${totalPages}`,
      pageWidth / 2,
      pageHeight - 7,
      { align: "center" },
    );
  }

  const filename = `teto-orcamentario-${filtroTeto}-${todayIsoDate()}.pdf`;
  return { blob: doc.output("blob"), filename };
}

export async function shareOrDownloadTetoOrcamentoPdf(
  params: BuildTetoOrcamentoPdfParams,
  preferShare: boolean,
): Promise<"shared" | "downloaded" | "cancelled"> {
  const { blob, filename } = buildTetoOrcamentoPdf(params);

  if (preferShare && typeof navigator !== "undefined" && typeof navigator.share === "function") {
    try {
      const file = new File([blob], filename, { type: "application/pdf" });
      if (!navigator.canShare || navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: "Teto Orçamentário - Checklist de Obras",
          text: TETO_FILTER_LABELS[params.filtroTeto],
          files: [file],
        });
        return "shared";
      }
    } catch (err) {
      if (err instanceof Error && err.name === "AbortError") {
        return "cancelled";
      }
    }
  }

  triggerPdfDownload(blob, filename);
  return "downloaded";
}
