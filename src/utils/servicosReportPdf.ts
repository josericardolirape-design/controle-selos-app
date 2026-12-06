import { jsPDF } from "jspdf";
import { normalizeArea, normalizeSeal, normalizeText } from "../services/checklistClient";
import type { ServicoSeloItem } from "../types/checklist";

export interface ServicoSeloReportGroup {
  key: string;
  localizacao: string;
  poligonal: string;
  numeroSelo: string;
  proprietario: string;
  totalAdicao: number;
  totalSupressao: number;
  itens: ServicoSeloItem[];
}

export function groupServicosComAlteracao(items: ServicoSeloItem[]): ServicoSeloReportGroup[] {
  const map = new Map<string, ServicoSeloReportGroup>();

  for (const item of items) {
    const loc = String(item.localizacaoTratada || item.colunaG || "").trim() || "Sem localização";
    const poly = String(item.poligonalTratada || "").trim() || "-";
    const selo =
      String(item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`).trim() ||
      "Sem selo";
    const prop = String(item.proprietario || "").trim();

    const key = `${normalizeArea(loc)}::${normalizeText(poly)}::${normalizeSeal(selo)}`;
    let group = map.get(key);
    if (!group) {
      group = {
        key,
        localizacao: loc,
        poligonal: poly,
        numeroSelo: selo,
        proprietario: prop,
        totalAdicao: 0,
        totalSupressao: 0,
        itens: [],
      };
      map.set(key, group);
    }

    if (!group.proprietario && prop) {
      group.proprietario = prop;
    }

    group.totalAdicao = Math.round((group.totalAdicao + Number(item.adicao ?? 0)) * 100) / 100;
    group.totalSupressao =
      Math.round((group.totalSupressao + Number(item.supressao ?? 0)) * 100) / 100;
    group.itens.push(item);
  }

  return Array.from(map.values()).sort((a, b) => {
    const locCmp = a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" });
    if (locCmp !== 0) return locCmp;
    const polyCmp = a.poligonal.localeCompare(b.poligonal, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
    if (polyCmp !== 0) return polyCmp;
    return a.numeroSelo.localeCompare(b.numeroSelo, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
  });
}

function formatNumBR(value: number | null | undefined): string {
  const num = Number(value ?? 0);
  if (!Number.isFinite(num)) return "0";
  return num.toLocaleString("pt-BR", {
    minimumFractionDigits: Number.isInteger(num) ? 0 : 2,
    maximumFractionDigits: 2,
  });
}

function safePdfText(text: string): string {
  return String(text || "")
    .replace(/→/g, "->")
    .replace(/·/g, "-")
    .replace(/—/g, "-");
}

export function buildServicosReportPdf(params: {
  groups: ServicoSeloReportGroup[];
  filtroResumo: string;
}): { blob: Blob; filename: string } {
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

  // Cabeçalho
  doc.setFillColor(23, 107, 77);
  doc.rect(0, 0, pageWidth, 28, "F");

  doc.setTextColor(255, 255, 255);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.text("Checklist de Obras - Adicao e Supressao por Selo", margin, 12);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  doc.text(safePdfText(params.filtroResumo || "Todos os selos com alteracao"), margin, 19);
  doc.setFontSize(8.5);
  doc.setTextColor(216, 240, 229);
  const now = new Date();
  doc.text(
    `Gerado em ${now.toLocaleDateString("pt-BR")} ${now.toLocaleTimeString("pt-BR", {
      hour: "2-digit",
      minute: "2-digit",
    })}`,
    margin,
    24,
  );

  y = 35;

  const totalSelos = params.groups.length;
  const totalServicos = params.groups.reduce((acc, g) => acc + g.itens.length, 0);
  const somaAdicao = params.groups.reduce((acc, g) => acc + g.totalAdicao, 0);
  const somaSupressao = params.groups.reduce((acc, g) => acc + g.totalSupressao, 0);

  const kpis = [
    { label: "Selos alterados", value: String(totalSelos) },
    { label: "Servicos alterados", value: String(totalServicos) },
    { label: "Total Adicao", value: formatNumBR(somaAdicao) },
    { label: "Total Supressao", value: formatNumBR(somaSupressao) },
  ];

  const cardGap = 3;
  const cardW = (contentWidth - cardGap * 3) / 4;
  const cardH = 15;
  kpis.forEach((kpi, idx) => {
    const x = margin + idx * (cardW + cardGap);
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
    doc.roundedRect(x, y, cardW, cardH, 2, 2, "FD");
    doc.setFont("helvetica", "normal");
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    doc.text(kpi.label, x + 2.5, y + 5);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(12);
    doc.setTextColor(idx === 2 ? 23 : idx === 3 ? 180 : 15, idx === 2 ? 107 : idx === 3 ? 83 : 23, idx === 2 ? 77 : idx === 3 ? 9 : 42);
    doc.text(kpi.value, x + 2.5, y + 12);
  });

  y += cardH + 7;

  if (params.groups.length === 0) {
    doc.setFont("helvetica", "normal");
    doc.setFontSize(10);
    doc.setTextColor(100, 116, 139);
    doc.text("Nenhum selo com adicao ou supressao registrada para o filtro.", margin, y);
  } else {
    for (const group of params.groups) {
      ensureSpace(24);
      doc.setFillColor(241, 245, 249);
      doc.setDrawColor(203, 213, 225);
      doc.roundedRect(margin, y, contentWidth, 12, 1.5, 1.5, "FD");

      doc.setFont("helvetica", "bold");
      doc.setFontSize(9.5);
      doc.setTextColor(15, 23, 42);
      const titleLine = safePdfText(
        `Selo ${group.numeroSelo} | ${group.localizacao} - Poligonal ${group.poligonal}`,
      );
      doc.text(doc.splitTextToSize(titleLine, contentWidth - 52)[0] || titleLine, margin + 2.5, y + 5);

      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(71, 85, 105);
      const propText = safePdfText(
        group.proprietario ? `Proprietario: ${group.proprietario}` : "Proprietario: Nao informado",
      );
      doc.text(doc.splitTextToSize(propText, contentWidth - 52)[0] || propText, margin + 2.5, y + 9.8);

      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.5);
      doc.setTextColor(23, 107, 77);
      doc.text(
        `Adicao: ${formatNumBR(group.totalAdicao)}  |  Supr.: ${formatNumBR(group.totalSupressao)}`,
        margin + contentWidth - 2.5,
        y + 7.2,
        { align: "right" },
      );

      y += 14;

      for (const item of group.itens) {
        const desc = safePdfText(
          [item.colM.valorFormatado, item.colO.valorFormatado].filter(Boolean).join(" - ") ||
            "Servico sem descricao",
        );
        const descLines = doc.splitTextToSize(desc, contentWidth - 46) as string[];
        const latestLog = safePdfText((item.logRegistro || "").split(/\r?\n/)[0] || "");
        const rowH = Math.max(9, descLines.length * 4 + (latestLog ? 5 : 2.5));

        ensureSpace(rowH + 2);

        doc.setFont("helvetica", "bold");
        doc.setFontSize(8.2);
        doc.setTextColor(15, 23, 42);
        doc.text(descLines, margin + 2, y + 4);

        doc.setFont("helvetica", "bold");
        doc.setFontSize(8.2);
        doc.setTextColor(23, 107, 77);
        doc.text(`+${formatNumBR(item.adicao)}`, margin + contentWidth - 24, y + 4, { align: "right" });
        doc.setTextColor(180, 83, 9);
        doc.text(`-${formatNumBR(item.supressao)}`, margin + contentWidth - 2, y + 4, { align: "right" });

        if (latestLog) {
          doc.setFont("helvetica", "normal");
          doc.setFontSize(7.3);
          doc.setTextColor(100, 116, 139);
          const logClipped = doc.splitTextToSize(latestLog, contentWidth - 6)[0] || "";
          doc.text(logClipped, margin + 2, y + descLines.length * 4 + 3.2);
        }

        doc.setDrawColor(226, 232, 240);
        doc.line(margin, y + rowH, margin + contentWidth, y + rowH);
        y += rowH + 1;
      }

      y += 4;
    }
  }

  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(148, 163, 184);
    doc.text(
      `Checklist de Obras - Relatorio Adicao/Supressao - Pagina ${p} de ${totalPages}`,
      pageWidth / 2,
      pageHeight - 7,
      { align: "center" },
    );
  }

  const todayIso = now.toISOString().slice(0, 10);
  const filename = `relatorio-adicao-supressao-${todayIso}.pdf`;
  const blob = doc.output("blob");
  return { blob, filename };
}

export async function shareOrDownloadServicosReportPdf(
  params: {
    groups: ServicoSeloReportGroup[];
    filtroResumo: string;
  },
  preferShare: boolean,
): Promise<"shared" | "downloaded" | "cancelled"> {
  const { blob, filename } = buildServicosReportPdf(params);

  if (preferShare && typeof navigator !== "undefined" && typeof navigator.share === "function") {
    try {
      const file = new File([blob], filename, { type: "application/pdf" });
      if (!navigator.canShare || navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: "Relatório de Adição e Supressão",
          text: params.filtroResumo || "Relatório de Adição e Supressão por Selo",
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

  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
  return "downloaded";
}

function escapeCsvCell(value: unknown): string {
  const str = String(value ?? "").replace(/\r?\n/g, " | ");
  if (/[;"\n]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

export function downloadServicosReportCsv(
  groups: ServicoSeloReportGroup[],
  options?: { somenteQuantidades?: boolean },
): void {
  const somenteQuantidades = Boolean(options?.somenteQuantidades);
  const headers = somenteQuantidades
    ? [
        "Localizacao",
        "Poligonal",
        "Selo",
        "Proprietario",
        "Tipo de Servico",
        "Servico",
        "Qtd Inicial",
        "Adicao",
        "Supressao",
        "Data Registro",
        "Origem",
        "Log",
      ]
    : [
        "Localizacao",
        "Poligonal",
        "Selo",
        "Proprietario",
        "Tipo de Servico",
        "Servico",
        "Qtd Inicial",
        "Total Inicial",
        "Adicao",
        "Supressao",
        "Data Registro",
        "Origem",
        "Log",
      ];

  const rows: string[] = [headers.map(escapeCsvCell).join(";")];
  for (const group of groups) {
    for (const item of group.itens) {
      const cols = somenteQuantidades
        ? [
            group.localizacao,
            group.poligonal,
            group.numeroSelo,
            item.proprietario || group.proprietario || "",
            item.colM.valorFormatado || "",
            item.colO.valorFormatado || "",
            item.colP.valorFormatado || "",
            formatNumBR(item.adicao),
            formatNumBR(item.supressao),
            item.dataRegistro || "",
            item.rowNumber > 0 ? `Planilha (Linha ${item.rowNumber})` : "Incluido no app",
            item.logRegistro || "",
          ]
        : [
            group.localizacao,
            group.poligonal,
            group.numeroSelo,
            item.proprietario || group.proprietario || "",
            item.colM.valorFormatado || "",
            item.colO.valorFormatado || "",
            item.colP.valorFormatado || "",
            item.colQ.valorFormatado || "",
            formatNumBR(item.adicao),
            formatNumBR(item.supressao),
            item.dataRegistro || "",
            item.rowNumber > 0 ? `Planilha (Linha ${item.rowNumber})` : "Incluido no app",
            item.logRegistro || "",
          ];
      rows.push(cols.map(escapeCsvCell).join(";"));
    }
  }

  const csvContent = `\uFEFF${rows.join("\n")}`;
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = `relatorio-adicao-supressao-${new Date().toISOString().slice(0, 10)}.csv`;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}
