import { jsPDF } from "jspdf";
import { formatCurrencyBRL } from "../services/checklistClient";
import type { SeloOrcamentoDetalhado } from "./servicosFinancials";
import { groupServicosComAlteracao, type ServicoSeloReportGroup } from "./servicosGroup";

export { groupServicosComAlteracao, type ServicoSeloReportGroup };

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

function truncateToWidth(doc: jsPDF, text: string, maxWidth: number): string {
  const clean = safePdfText(text);
  if (doc.getTextWidth(clean) <= maxWidth) return clean;
  let trimmed = clean;
  while (trimmed.length > 3 && doc.getTextWidth(`${trimmed}...`) > maxWidth) {
    trimmed = trimmed.slice(0, -1);
  }
  return `${trimmed}...`;
}

export interface BuildServicosReportPdfParams {
  groups: ServicoSeloReportGroup[];
  filtroResumo: string;
  selosSummaries?: SeloOrcamentoDetalhado[];
  includeFinancials?: boolean;
  includeUnaltered?: boolean;
}

export function buildServicosReportPdf(params: BuildServicosReportPdfParams): {
  blob: Blob;
  filename: string;
} {
  const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 12;
  const contentWidth = pageWidth - margin * 2;
  let y = 0;

  const ensureSpace = (neededMm: number) => {
    if (y + neededMm > pageHeight - 15) {
      doc.addPage();
      y = 14;
    }
  };

  // Cabeçalho institucional
  doc.setFillColor(23, 107, 77);
  doc.rect(0, 0, pageWidth, 27, "F");

  doc.setTextColor(255, 255, 255);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(13.5);
  doc.text(
    params.includeFinancials
      ? "Checklist de Obras - Composicao Analitica, Adicoes/Supressoes e Valor Final"
      : "Checklist de Obras - Adicao e Supressao (Selos Alterados)",
    margin,
    11.5,
  );

  doc.setFont("helvetica", "normal");
  doc.setFontSize(8.8);
  doc.text(
    truncateToWidth(
      doc,
      params.filtroResumo || "Somente selos com adicao e/ou supressao",
      contentWidth,
    ),
    margin,
    18.5,
  );
  doc.setFontSize(8);
  doc.setTextColor(216, 240, 229);
  const now = new Date();
  doc.text(
    `Gerado em ${now.toLocaleDateString("pt-BR")} ${now.toLocaleTimeString("pt-BR", {
      hour: "2-digit",
      minute: "2-digit",
    })}`,
    margin,
    23.5,
  );

  y = 33;

  const allowUnaltered = Boolean(params.includeUnaltered);
  const summaries = (params.selosSummaries || []).filter((s) =>
    allowUnaltered ? s.itens.length > 0 : s.qtdItensAlterados > 0,
  );
  const alteredGroups = params.groups.filter((g) => g.itens.length > 0);
  const showFinancialSection = Boolean(params.includeFinancials && summaries.length > 0);

  if (showFinancialSection) {
    const somaOrig = summaries.reduce((a, s) => a + s.valorOriginalTotal, 0);
    const somaAddR = summaries.reduce((a, s) => a + s.valorAdicoesTotal, 0);
    const somaSupR = summaries.reduce((a, s) => a + s.valorSupressoesTotal, 0);
    const somaFinal = summaries.reduce((a, s) => a + s.valorFinalCalculadoTotal, 0);
    const acimaCount = summaries.filter((s) => s.isAcimaCalculado).length;

    // Cards KPI consolidados
    const kpisFin = [
      { label: "Valor Original (Alterados)", value: formatCurrencyBRL(somaOrig), color: [15, 23, 42] as const },
      { label: "(+) Total Adicoes", value: `+${formatCurrencyBRL(somaAddR)}`, color: [23, 107, 77] as const },
      { label: "(-) Total Supressoes", value: `-${formatCurrencyBRL(somaSupR)}`, color: [180, 83, 9] as const },
      { label: "Valor Final da Obra", value: formatCurrencyBRL(somaFinal), color: [91, 33, 182] as const },
    ];
    const gap = 3;
    const cardW = (contentWidth - gap * 3) / 4;
    const cardH = 14.5;
    kpisFin.forEach((kpi, idx) => {
      const x = margin + idx * (cardW + gap);
      doc.setFillColor(idx === 3 ? 245 : 248, idx === 3 ? 243 : 250, idx === 3 ? 255 : 252);
      doc.setDrawColor(idx === 3 ? 196 : 226, idx === 3 ? 181 : 232, idx === 3 ? 253 : 240);
      doc.roundedRect(x, y, cardW, cardH, 2, 2, "FD");
      doc.setFont("helvetica", "normal");
      doc.setFontSize(7);
      doc.setTextColor(100, 116, 139);
      doc.text(kpi.label, x + 2.5, y + 4.8);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(9.8);
      doc.setTextColor(kpi.color[0], kpi.color[1], kpi.color[2]);
      doc.text(kpi.value, x + 2.5, y + 11.2);
    });
    y += cardH + 6;

    // Resumo 1: Tabela executiva dos selos alterados + Valor Final da Obra
    ensureSpace(22);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(10.5);
    doc.setTextColor(15, 23, 42);
    doc.text(
      allowUnaltered
        ? `Resumo da Obra (${summaries.length} selo(s), ${acimaCount} acima do teto)`
        : `Resumo da Obra - Selos Alterados (${summaries.length} selo(s), ${acimaCount} acima do teto)`,
      margin,
      y,
    );
    y += 4;

    const drawFinHeader = () => {
      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7.2, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(7.3);
      doc.setTextColor(71, 85, 105);
      doc.text("Selo", margin + 1.5, y + 4.8);
      doc.text("Localizacao / Polig. / Prop.", margin + 15, y + 4.8);
      doc.text("Orig. (R$)", margin + 96, y + 4.8, { align: "right" });
      doc.text("+Adic.", margin + 117, y + 4.8, { align: "right" });
      doc.text("-Supr.", margin + 137, y + 4.8, { align: "right" });
      doc.text("Valor Final", margin + 160, y + 4.8, { align: "right" });
      doc.text("Situacao", margin + contentWidth - 1.5, y + 4.8, { align: "right" });
      y += 7.2;
    };

    drawFinHeader();
    summaries.forEach((s, idx) => {
      if (y + 7.5 > pageHeight - 15) {
        doc.addPage();
        y = 14;
        drawFinHeader();
      }
      if (idx % 2 === 1) {
        doc.setFillColor(248, 250, 252);
        doc.rect(margin, y, contentWidth, 6.8, "F");
      }

      doc.setFont("helvetica", "bold");
      doc.setFontSize(7.5);
      doc.setTextColor(15, 23, 42);
      doc.text(truncateToWidth(doc, s.numeroSelo, 12), margin + 1.5, y + 4.6);

      doc.setFont("helvetica", "normal");
      const locStr = `${s.localizacao} (P.${s.poligonal})${s.proprietario ? ` - ${s.proprietario}` : ""}`;
      doc.text(truncateToWidth(doc, locStr, 60), margin + 15, y + 4.6);

      doc.text(formatCurrencyBRL(s.valorOriginalTotal), margin + 96, y + 4.6, { align: "right" });
      doc.setTextColor(23, 107, 77);
      doc.text(`+${formatCurrencyBRL(s.valorAdicoesTotal)}`, margin + 117, y + 4.6, {
        align: "right",
      });
      doc.setTextColor(180, 83, 9);
      doc.text(`-${formatCurrencyBRL(s.valorSupressoesTotal)}`, margin + 137, y + 4.6, {
        align: "right",
      });

      doc.setFont("helvetica", "bold");
      doc.setTextColor(15, 23, 42);
      doc.text(formatCurrencyBRL(s.valorFinalCalculadoTotal), margin + 160, y + 4.6, {
        align: "right",
      });

      if (s.isAcimaCalculado) {
        doc.setTextColor(190, 18, 60);
        doc.text(`+${formatCurrencyBRL(s.diferencaCalculada)}`, margin + contentWidth - 1.5, y + 4.6, {
          align: "right",
        });
      } else {
        doc.setTextColor(23, 107, 77);
        doc.text("Conforme", margin + contentWidth - 1.5, y + 4.6, { align: "right" });
      }

      doc.setDrawColor(226, 232, 240);
      doc.line(margin, y + 6.8, margin + contentWidth, y + 6.8);
      y += 6.8;
    });

    // Linha de Valor Final da Obra
    ensureSpace(8.5);
    doc.setFillColor(237, 233, 254);
    doc.rect(margin, y, contentWidth, 7.6, "F");
    doc.setFont("helvetica", "bold");
    doc.setFontSize(7.8);
    doc.setTextColor(91, 33, 182);
    doc.text(`VALOR FINAL DA OBRA (${summaries.length} selos)`, margin + 1.5, y + 5.1);
    doc.setTextColor(15, 23, 42);
    doc.text(formatCurrencyBRL(somaOrig), margin + 96, y + 5.1, { align: "right" });
    doc.setTextColor(23, 107, 77);
    doc.text(`+${formatCurrencyBRL(somaAddR)}`, margin + 117, y + 5.1, { align: "right" });
    doc.setTextColor(180, 83, 9);
    doc.text(`-${formatCurrencyBRL(somaSupR)}`, margin + 137, y + 5.1, { align: "right" });
    doc.setTextColor(91, 33, 182);
    doc.text(formatCurrencyBRL(somaFinal), margin + 160, y + 5.1, { align: "right" });
    y += 12;

    // =========================================================================
    // SEÇÃO 2 (PC): COMPOSIÇÃO ANALÍTICA COMPLETA DE CADA SELO ALTERADO
    // =========================================================================
    ensureSpace(16);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(10.5);
    doc.setTextColor(15, 23, 42);
    doc.text("Composicao Analitica Completa por Selo (Servicos, Adicoes e Supressoes)", margin, y);
    y += 5;

    for (const s of summaries) {
      ensureSpace(26);
      // Faixa do Selo
      doc.setFillColor(241, 245, 249);
      doc.setDrawColor(203, 213, 225);
      doc.roundedRect(margin, y, contentWidth, 12.5, 1.5, 1.5, "FD");

      doc.setFont("helvetica", "bold");
      doc.setFontSize(9);
      doc.setTextColor(15, 23, 42);
      doc.text(
        truncateToWidth(
          doc,
          `Selo ${s.numeroSelo} | ${s.localizacao} - Poligonal ${s.poligonal}`,
          contentWidth - 58,
        ),
        margin + 2.5,
        y + 5,
      );

      doc.setFont("helvetica", "normal");
      doc.setFontSize(7.5);
      doc.setTextColor(71, 85, 105);
      doc.text(
        truncateToWidth(
          doc,
          `${s.construtora} | Proprietario: ${s.proprietario || "Nao informado"}${
            s.duplicatasIgnoradas > 0
              ? ` | ${s.duplicatasIgnoradas} linha(s) identica(s) ignorada(s)`
              : ""
          }`,
          contentWidth - 58,
        ),
        margin + 2.5,
        y + 9.8,
      );

      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.2);
      if (s.isAcimaCalculado) {
        doc.setTextColor(190, 18, 60);
      } else {
        doc.setTextColor(23, 107, 77);
      }
      doc.text(
        `${s.isAcimaCalculado ? "Acima do teto" : "Conforme"} · ${formatCurrencyBRL(s.valorFinalCalculadoTotal)}`,
        margin + contentWidth - 2.5,
        y + 7.2,
        { align: "right" },
      );
      y += 13.5;

      const drawCompHeader = () => {
        doc.setFillColor(248, 250, 252);
        doc.rect(margin, y, contentWidth, 6.5, "F");
        doc.setFont("helvetica", "bold");
        doc.setFontSize(6.8);
        doc.setTextColor(71, 85, 105);
        doc.text("Servico (Tipo / Descricao)", margin + 1.5, y + 4.3);
        doc.text("Un.", margin + 84, y + 4.3);
        doc.text("Orig.", margin + 102, y + 4.3, { align: "right" });
        doc.text("Unit.", margin + 120, y + 4.3, { align: "right" });
        doc.text("Orig. R$", margin + 139, y + 4.3, { align: "right" });
        doc.text("+Adic.", margin + 151, y + 4.3, { align: "right" });
        doc.text("-Sup.", margin + 163, y + 4.3, { align: "right" });
        doc.text("Final R$", margin + contentWidth - 1.5, y + 4.3, { align: "right" });
        doc.setDrawColor(203, 213, 225);
        doc.line(margin, y + 6.5, margin + contentWidth, y + 6.5);
        y += 6.5;
      };

      drawCompHeader();

      for (const { item, fin } of s.itens) {
        const servicoDesc = safePdfText(
          [item.colM?.valorFormatado, item.colO?.valorFormatado].filter(Boolean).join(" - ") ||
            "Servico",
        );
        const lines = (doc.splitTextToSize(servicoDesc, 79) as string[]).slice(0, 2);
        const rowH = Math.max(6.2, lines.length * 3.5 + 2.4);

        if (y + rowH > pageHeight - 15) {
          doc.addPage();
          y = 14;
          drawCompHeader();
        }

        const isChanged = fin.adicao > 0 || fin.supressao > 0;
        if (isChanged) {
          doc.setFillColor(255, 251, 235); // destaque suave âmbar claro nos serviços alterados
          doc.rect(margin, y, contentWidth, rowH, "F");
        }

        doc.setFont("helvetica", isChanged ? "bold" : "normal");
        doc.setFontSize(7.1);
        doc.setTextColor(15, 23, 42);
        doc.text(lines, margin + 1.5, y + 3.8);

        doc.setFont("helvetica", "normal");
        doc.setTextColor(71, 85, 105);
        doc.text(truncateToWidth(doc, fin.unidadeLabel || "-", 8), margin + 84, y + 3.8);
        doc.setTextColor(15, 23, 42);
        doc.text(formatNumBR(fin.qtdOriginal), margin + 102, y + 3.8, { align: "right" });
        doc.text(
          fin.unitPrice !== null ? formatCurrencyBRL(fin.unitPrice) : "-",
          margin + 120,
          y + 3.8,
          { align: "right" },
        );
        doc.text(formatCurrencyBRL(fin.valorOriginal), margin + 139, y + 3.8, { align: "right" });

        if (fin.adicao > 0) {
          doc.setFont("helvetica", "bold");
          doc.setTextColor(23, 107, 77);
          doc.text(`+${formatNumBR(fin.adicao)}`, margin + 151, y + 3.8, { align: "right" });
        } else {
          doc.setTextColor(148, 163, 184);
          doc.text("0", margin + 151, y + 3.8, { align: "right" });
        }

        if (fin.supressao > 0) {
          doc.setFont("helvetica", "bold");
          doc.setTextColor(180, 83, 9);
          doc.text(`-${formatNumBR(fin.supressao)}`, margin + 163, y + 3.8, { align: "right" });
        } else {
          doc.setTextColor(148, 163, 184);
          doc.text("0", margin + 163, y + 3.8, { align: "right" });
        }

        doc.setFont("helvetica", "bold");
        doc.setTextColor(isChanged ? 91 : 15, isChanged ? 33 : 23, isChanged ? 182 : 42);
        doc.text(formatCurrencyBRL(fin.valorFinalCalculado), margin + contentWidth - 1.5, y + 3.8, {
          align: "right",
        });

        doc.setDrawColor(226, 232, 240);
        doc.line(margin, y + rowH, margin + contentWidth, y + rowH);
        y += rowH;
      }

      // Subtotal do Selo
      ensureSpace(9);
      doc.setFillColor(241, 245, 249);
      doc.rect(margin, y, contentWidth, 7, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(7.4);
      doc.setTextColor(15, 23, 42);
      doc.text(
        `SUBTOTAL SELO ${s.numeroSelo} (${s.qtdItensAlterados} alterado(s))`,
        margin + 1.5,
        y + 4.7,
      );
      doc.text(`Orig. ${formatCurrencyBRL(s.valorOriginalTotal)}`, margin + 108, y + 4.7, {
        align: "right",
      });
      doc.setTextColor(23, 107, 77);
      doc.text(`+${formatCurrencyBRL(s.valorAdicoesTotal)}`, margin + 132, y + 4.7, {
        align: "right",
      });
      doc.setTextColor(180, 83, 9);
      doc.text(`-${formatCurrencyBRL(s.valorSupressoesTotal)}`, margin + 156, y + 4.7, {
        align: "right",
      });
      doc.setTextColor(91, 33, 182);
      doc.text(formatCurrencyBRL(s.valorFinalCalculadoTotal), margin + contentWidth - 1.5, y + 4.7, {
        align: "right",
      });
      y += 11;
    }
  } else {
    // =========================================================================
    // CELULAR (APENAS QUANTIDADES — ZERO VALORES MONETÁRIOS R$)
    // =========================================================================
    const totalSelos = alteredGroups.length;
    const totalServicos = alteredGroups.reduce((acc, g) => acc + g.itens.length, 0);
    const somaAdicao = alteredGroups.reduce((acc, g) => acc + g.totalAdicao, 0);
    const somaSupressao = alteredGroups.reduce((acc, g) => acc + g.totalSupressao, 0);

    const kpis = [
      { label: "Selos alterados", value: String(totalSelos) },
      { label: "Servicos alterados", value: String(totalServicos) },
      { label: "Total Adicao", value: formatNumBR(somaAdicao) },
      { label: "Total Supressao", value: formatNumBR(somaSupressao) },
    ];

    const cardGap = 3;
    const cardW = (contentWidth - cardGap * 3) / 4;
    const cardH = 14.5;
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
      doc.setTextColor(
        idx === 2 ? 23 : idx === 3 ? 180 : 15,
        idx === 2 ? 107 : idx === 3 ? 83 : 23,
        idx === 2 ? 77 : idx === 3 ? 9 : 42,
      );
      doc.text(kpi.value, x + 2.5, y + 12);
    });
    y += cardH + 7;

    if (alteredGroups.length === 0) {
      if (allowUnaltered && summaries.length > 0) {
        for (const s of summaries) {
          ensureSpace(24);
          doc.setFillColor(241, 245, 249);
          doc.setDrawColor(203, 213, 225);
          doc.roundedRect(margin, y, contentWidth, 12.5, 1.5, 1.5, "FD");

          doc.setFont("helvetica", "bold");
          doc.setFontSize(9.2);
          doc.setTextColor(15, 23, 42);
          doc.text(
            truncateToWidth(
              doc,
              `Selo ${s.numeroSelo} | ${s.localizacao} - Poligonal ${s.poligonal}`,
              contentWidth - 52,
            ),
            margin + 2.5,
            y + 5,
          );

          doc.setFont("helvetica", "normal");
          doc.setFontSize(7.8);
          doc.setTextColor(71, 85, 105);
          doc.text(
            truncateToWidth(
              doc,
              `Proprietario: ${s.proprietario || "Nao informado"} (${s.itens.length} itens)`,
              contentWidth - 52,
            ),
            margin + 2.5,
            y + 9.8,
          );
          y += 14;

          for (const { item, fin } of s.itens) {
            const desc = safePdfText(
              [item.colM?.valorFormatado, item.colO?.valorFormatado].filter(Boolean).join(" - ") ||
                "Servico sem descricao",
            );
            const descLines = doc.splitTextToSize(desc, contentWidth - 40) as string[];
            const rowH = Math.max(8, descLines.length * 3.8 + 2.2);
            ensureSpace(rowH + 2);
            doc.setFont("helvetica", "normal");
            doc.setFontSize(7.8);
            doc.setTextColor(15, 23, 42);
            doc.text(descLines, margin + 2, y + 3.8);
            doc.setFont("helvetica", "bold");
            doc.text(
              `${formatNumBR(fin.qtdFinal)} ${fin.unidadeLabel || ""}`.trim(),
              margin + contentWidth - 2,
              y + 3.8,
              { align: "right" },
            );
            doc.setDrawColor(226, 232, 240);
            doc.line(margin, y + rowH, margin + contentWidth, y + rowH);
            y += rowH + 1;
          }
          y += 4;
        }
      } else {
        doc.setFont("helvetica", "normal");
        doc.setFontSize(10);
        doc.setTextColor(100, 116, 139);
        doc.text("Nenhum selo com adicao ou supressao registrada para o filtro.", margin, y);
      }
    } else {
      for (const group of alteredGroups) {
        ensureSpace(24);
        doc.setFillColor(241, 245, 249);
        doc.setDrawColor(203, 213, 225);
        doc.roundedRect(margin, y, contentWidth, 12.5, 1.5, 1.5, "FD");

        doc.setFont("helvetica", "bold");
        doc.setFontSize(9.2);
        doc.setTextColor(15, 23, 42);
        const titleLine = safePdfText(
          `Selo ${group.numeroSelo} | ${group.localizacao} - Poligonal ${group.poligonal}`,
        );
        doc.text(doc.splitTextToSize(titleLine, contentWidth - 62)[0] || titleLine, margin + 2.5, y + 5);

        doc.setFont("helvetica", "normal");
        doc.setFontSize(7.8);
        doc.setTextColor(71, 85, 105);
        const propText = safePdfText(
          group.proprietario ? `Proprietario: ${group.proprietario}` : "Proprietario: Nao informado",
        );
        doc.text(doc.splitTextToSize(propText, contentWidth - 62)[0] || propText, margin + 2.5, y + 9.8);

        doc.setFont("helvetica", "bold");
        doc.setFontSize(8);
        doc.setTextColor(23, 107, 77);
        doc.text(
          `Adicao: +${formatNumBR(group.totalAdicao)} | Supr.: -${formatNumBR(group.totalSupressao)}`,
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
          const descLines = doc.splitTextToSize(desc, contentWidth - 44) as string[];
          const latestLog = safePdfText((item.logRegistro || "").split(/\r?\n/)[0] || "");
          const rowH = Math.max(9, descLines.length * 3.9 + (latestLog ? 4.8 : 2.2));

          ensureSpace(rowH + 2);

          doc.setFont("helvetica", "bold");
          doc.setFontSize(8);
          doc.setTextColor(15, 23, 42);
          doc.text(descLines, margin + 2, y + 3.8);

          doc.setFont("helvetica", "bold");
          doc.setFontSize(8);
          doc.setTextColor(23, 107, 77);
          doc.text(`+${formatNumBR(item.adicao)}`, margin + contentWidth - 22, y + 3.8, {
            align: "right",
          });
          doc.setTextColor(180, 83, 9);
          doc.text(`-${formatNumBR(item.supressao)}`, margin + contentWidth - 2, y + 3.8, {
            align: "right",
          });

          if (latestLog) {
            doc.setFont("helvetica", "normal");
            doc.setFontSize(7.1);
            doc.setTextColor(100, 116, 139);
            const logClipped = doc.splitTextToSize(latestLog, contentWidth - 6)[0] || "";
            doc.text(logClipped, margin + 2, y + descLines.length * 3.9 + 3);
          }

          doc.setDrawColor(226, 232, 240);
          doc.line(margin, y + rowH, margin + contentWidth, y + rowH);
          y += rowH + 1;
        }

        y += 4;
      }
    }
  }

  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(148, 163, 184);
    doc.text(
      `Checklist de Obras - Composicao Analitica e Valor Final - Pagina ${p} de ${totalPages}`,
      pageWidth / 2,
      pageHeight - 7,
      { align: "center" },
    );
  }

  const todayIso = now.toISOString().slice(0, 10);
  const filename = params.includeFinancials
    ? `composicao-selos-adicao-supressao-${todayIso}.pdf`
    : `relatorio-adicao-supressao-${todayIso}.pdf`;
  const blob = doc.output("blob");
  return { blob, filename };
}

export async function shareOrDownloadServicosReportPdf(
  params: BuildServicosReportPdfParams,
  preferShare: boolean,
): Promise<"shared" | "downloaded" | "cancelled"> {
  const { blob, filename } = buildServicosReportPdf(params);

  if (preferShare && typeof navigator !== "undefined" && typeof navigator.share === "function") {
    try {
      const file = new File([blob], filename, { type: "application/pdf" });
      if (!navigator.canShare || navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: "Composição Analítica — Adição, Supressão e Valor Final",
          text: params.filtroResumo || "Relatório Multi-Selos",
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
    if (group.itens.length === 0) continue;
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
