import { jsPDF } from "jspdf";
import type { ResumoResponse } from "../types/checklist";
import { formatDateBR } from "../services/checklistClient";

export interface ResumoLocalizacaoItem {
  localizacao: string;
  construtora: string;
  finalizados: number;
  previstos?: number | null;
  mediaDias: number | null;
  emAndamento: number;
  poligonais: string[];
}

interface BuildResumoPdfParams {
  data: ResumoResponse;
  localizacoes: ResumoLocalizacaoItem[];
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
  const periodLabel = `Periodo: ${formatDateBR(data.resumo.inicio)} a ${formatDateBR(data.resumo.fim)}`;
  const companyLabel = construtoraFiltro
    ? `Construtora: ${safeText(construtoraFiltro)}`
    : "Construtora: Todas";
  const locLabel = localizacaoFiltro ? `   |   Local: ${safeText(localizacaoFiltro)}` : "";
  const generatedLabel = `Gerado em ${new Date().toLocaleDateString("pt-BR")} ${new Date().toLocaleTimeString("pt-BR", {
    hour: "2-digit",
    minute: "2-digit",
  })}`;
  doc.text(truncateToWidth(doc, `${periodLabel}   |   ${companyLabel}${locLabel}`, contentWidth), margin, 19);
  doc.setFontSize(8.5);
  doc.setTextColor(216, 240, 229);
  doc.text(generatedLabel, margin, 24);

  y = 36;

  // 1. RESUMO TOTAL CONSTRUTORAS
  doc.setTextColor(15, 23, 42);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(12);
  doc.text("Resumo Total Construtoras", margin, y);
  y += 4;

  const kpis = [
    { label: "Finalizados", value: String(data.resumo.finalizados) },
    { label: "Em andamento (atual)", value: String(totalEmAndamento) },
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
        doc.text("Finaliz.", margin + 112, y + 5, { align: "right" });
        doc.text("Previst.", margin + 132, y + 5, { align: "right" });
        doc.text("Em and.", margin + 154, y + 5, { align: "right" });
        doc.text("Media (dias)", margin + contentWidth - 2, y + 5, { align: "right" });
      } else {
        doc.text("Localizacao", margin + 2, y + 5);
        doc.text("Construtora", margin + 74, y + 5);
        doc.text("Finalizados", margin + 124, y + 5, { align: "right" });
        doc.text("Em andam.", margin + 150, y + 5, { align: "right" });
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
      doc.setTextColor(23, 107, 77);
      doc.text(String(loc.finalizados), margin + (hasPrevistos ? 112 : 124), y + 4.8, {
        align: "right",
      });

      if (hasPrevistos) {
        doc.setFont("helvetica", "normal");
        doc.setTextColor(15, 23, 42);
        doc.text(
          loc.previstos !== null && loc.previstos !== undefined ? String(loc.previstos) : "-",
          margin + 132,
          y + 4.8,
          { align: "right" },
        );
      }

      doc.setFont("helvetica", "normal");
      doc.setTextColor(15, 23, 42);
      doc.text(String(loc.emAndamento), margin + (hasPrevistos ? 154 : 150), y + 4.8, {
        align: "right",
      });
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

  // 4. SELOS FINALIZADOS NO PERÍODO
  if (data.finalizados.length > 0) {
    ensureSpace(24);
    doc.setTextColor(15, 23, 42);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(12);
    doc.text(`Selos Finalizados (${data.finalizados.length})`, margin, y);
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
      doc.text("Fim", margin + 148, y + 5);
      doc.text("Dias", margin + contentWidth - 2, y + 5, { align: "right" });
      y += 7.5;
    };

    drawSealsHeader();
    data.finalizados.forEach((s, idx) => {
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
      doc.text(formatDateBR(s.data_inicio), margin + 124, y + 4.6);
      doc.text(formatDateBR(s.data_fim), margin + 148, y + 4.6);
      doc.text(String(s.duracao_dias), margin + contentWidth - 2, y + 4.6, { align: "right" });

      doc.setDrawColor(241, 245, 249);
      doc.line(margin, y + 6.8, margin + contentWidth, y + 6.8);
      y += 6.8;
    });
  }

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
