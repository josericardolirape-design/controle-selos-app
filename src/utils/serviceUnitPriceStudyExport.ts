import { jsPDF } from "jspdf";
import * as XLSX from "xlsx";
import { formatCurrencyBRL, todayIsoDate } from "../services/checklistClient";
import { formatChecklistPoligonal } from "./checklistDisplay";
import {
  formatPriceDerivacaoLabel,
  type PriceStudyFilter,
  type ServiceUnitPriceGroup,
  type ServiceUnitPriceStudyResult,
} from "./serviceUnitPriceStudy";

const BRL_NUM_FMT = '"R$" #,##0.00';
const PCT_NUM_FMT = "0.00\"%\"";
const QTY_NUM_FMT = "#,##0.00#";

function safePdfText(text: string): string {
  return String(text || "")
    .replace(/→/g, "->")
    .replace(/·/g, "-")
    .replace(/—/g, "-")
    .replace(/–/g, "-");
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

function formatNumBR(value: number, maxDigits = 3): string {
  return value.toLocaleString("pt-BR", {
    minimumFractionDigits: 0,
    maximumFractionDigits: maxDigits,
  });
}

function statusLabel(group: ServiceUnitPriceGroup): string {
  if (group.hasRealDivergence) return "Diferença real (> R$ 0,05)";
  if (group.isRoundingOnly) return "Arredondamento (≤ R$ 0,05)";
  if (group.isSingleton) return "Ocorrência única";
  return "Preços iguais";
}

function filterLabel(filter: PriceStudyFilter): string {
  if (filter === "iguais") return "Somente preços iguais";
  if (filter === "divergentes") return "Somente preços diferentes";
  return "Todos os serviços (iguais e diferentes)";
}

function formatOrigemCurta(kind: "planilha" | "excel" | "app"): string {
  if (kind === "excel") return "Excel";
  if (kind === "planilha") return "Planilha Google";
  return "App";
}

function formatPoly(raw: string): string {
  const formatted = formatChecklistPoligonal(raw);
  return formatted || "—";
}

function formatLocalSelo(loc: string, pol: string, selo: string): string {
  const parts = [loc || "Sem localização"];
  const polyLabel = formatChecklistPoligonal(pol);
  if (polyLabel) parts.push(polyLabel);
  if (selo && selo !== "—") parts.push(`Selo ${selo}`);
  return parts.join(" · ");
}

export interface ServiceUnitPriceStudyExportParams {
  study: ServiceUnitPriceStudyResult;
  grupos: ServiceUnitPriceGroup[];
  statusFilter: PriceStudyFilter;
  searchTerm?: string;
  construtoraFiltro?: string;
  localizacaoFiltro?: string;
}

export function buildServiceUnitPriceStudyWorkbook({
  study,
  grupos,
  statusFilter,
  searchTerm = "",
  construtoraFiltro = "",
  localizacaoFiltro = "",
}: ServiceUnitPriceStudyExportParams): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const generatedStr = new Date().toLocaleString("pt-BR");
  const modeLabel =
    study.groupMode === "sinapi" ? "Por código SINAPI" : "Por descrição do serviço";

  // Aba 1: Resumo do Estudo
  const resumoAoa: Array<Array<string | number>> = [
    ["Checklist de Obras — Estudo de Preços Unitários (SINAPI / Serviços)"],
    [
      `Agrupamento: ${modeLabel}`,
      `Filtro: ${filterLabel(statusFilter)}`,
      construtoraFiltro ? `Construtora: ${construtoraFiltro}` : "Construtora: Todas",
      localizacaoFiltro ? `Área: ${localizacaoFiltro}` : "Área: Todas",
      searchTerm ? `Busca: ${searchTerm}` : "Busca: —",
      `Gerado em: ${generatedStr}`,
    ],
    [
      "Nota: O estudo lê o preço unitário real de cada linha (sem sobrescrever pelo catálogo global).",
    ],
    [],
    [
      "Serviços repetidos",
      "Com preços iguais",
      "Com preços diferentes",
      "Ocorrências analisadas",
      "Selos envolvidos",
      "Maior diferença (R$)",
    ],
    [
      study.totalServicosRepetidos,
      study.totalPrecosIguais,
      study.totalPrecosDivergentes,
      study.totalOcorrenciasComPreco,
      study.totalSelosEnvolvidos,
      study.maiorVariacaoReais,
    ],
    [],
    [
      "Status",
      "Código(s) SINAPI",
      "Tipo",
      "Serviço (Descrição)",
      "Unid.",
      "Ocorrências",
      "Selos únicos",
      "Qtd. preços distintos",
      "Menor unit. (R$)",
      "Maior unit. (R$)",
      "Diferença (R$)",
      "Variação (%)",
      "Origens",
      "Onde estão (Locais / Selos)",
    ],
  ];

  for (const g of grupos) {
    const locaisLista = Array.from(
      new Set(g.itens.map((i) => formatLocalSelo(i.localizacao, i.poligonal, i.numeroSelo))),
    );
    const locaisTexto =
      locaisLista.length > 25
        ? `${locaisLista.slice(0, 25).join(" | ")} | +${locaisLista.length - 25} outro(s)`
        : locaisLista.join(" | ");

    resumoAoa.push([
      statusLabel(g),
      g.codigosSinapi.join(", ") || "—",
      g.tipoPrincipal,
      g.descricao,
      g.unidades.join(", ") || "—",
      g.totalOcorrencias,
      g.selosUnicos,
      g.faixasPreco.length,
      g.precoMin,
      g.precoMax,
      g.variacaoReais,
      g.variacaoPct,
      g.origens.map(formatOrigemCurta).join(" + "),
      locaisTexto,
    ]);
  }

  const wsResumo = XLSX.utils.aoa_to_sheet(resumoAoa);
  wsResumo["F6"] = { t: "n", v: study.maiorVariacaoReais, z: BRL_NUM_FMT };
  for (let i = 0; i < grupos.length; i += 1) {
    const r = 9 + i;
    wsResumo[`I${r}`] = { t: "n", v: grupos[i].precoMin, z: BRL_NUM_FMT };
    wsResumo[`J${r}`] = { t: "n", v: grupos[i].precoMax, z: BRL_NUM_FMT };
    wsResumo[`K${r}`] = { t: "n", v: grupos[i].variacaoReais, z: BRL_NUM_FMT };
    wsResumo[`L${r}`] = { t: "n", v: grupos[i].variacaoPct, z: PCT_NUM_FMT };
  }
  wsResumo["!cols"] = [
    { wch: 18 },
    { wch: 18 },
    { wch: 22 },
    { wch: 52 },
    { wch: 10 },
    { wch: 12 },
    { wch: 12 },
    { wch: 14 },
    { wch: 15 },
    { wch: 15 },
    { wch: 15 },
    { wch: 12 },
    { wch: 18 },
    { wch: 64 },
  ];
  wsResumo["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 13 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 13 } },
  ];
  XLSX.utils.book_append_sheet(wb, wsResumo, "Resumo do Estudo");

  // Aba 2: Faixas de preço (agrupamento serviço × preço unitário)
  const faixasAoa: Array<Array<string | number>> = [
    [
      "Status",
      "Código(s) SINAPI",
      "Serviço (Descrição)",
      "Preço unitário (R$)",
      "Ocorrências nessa faixa",
      "Selos nessa faixa",
      "Origens",
      "Locais e selos que usam este preço",
    ],
  ];
  for (const g of grupos) {
    for (const faixa of g.faixasPreco) {
      const locais = Array.from(
        new Set(faixa.itens.map((i) => formatLocalSelo(i.localizacao, i.poligonal, i.numeroSelo))),
      );
      faixasAoa.push([
        statusLabel(g),
        g.codigosSinapi.join(", ") || "—",
        g.descricao,
        faixa.precoUnitario,
        faixa.ocorrencias,
        faixa.selosUnicos,
        faixa.origens.map(formatOrigemCurta).join(" + "),
        locais.join(" | "),
      ]);
    }
  }
  const wsFaixas = XLSX.utils.aoa_to_sheet(faixasAoa);
  for (let r = 2; r <= faixasAoa.length; r += 1) {
    const val = Number(faixasAoa[r - 1][3] ?? 0);
    wsFaixas[`D${r}`] = { t: "n", v: val, z: BRL_NUM_FMT };
  }
  wsFaixas["!cols"] = [
    { wch: 18 },
    { wch: 18 },
    { wch: 52 },
    { wch: 16 },
    { wch: 16 },
    { wch: 14 },
    { wch: 18 },
    { wch: 76 },
  ];
  XLSX.utils.book_append_sheet(wb, wsFaixas, "Faixas de Preço");

  // Aba 3: Detalhamento linha a linha (onde cada item está)
  const detAoa: Array<Array<string | number>> = [
    [
      "Status",
      "Código SINAPI",
      "Tipo",
      "Serviço (Descrição)",
      "Unid.",
      "Preço unitário (R$)",
      "Área / Localização",
      "Poligonal",
      "Selo",
      "Construtora",
      "Proprietário",
      "Qtd. orig.",
      "Adição",
      "Supressão",
      "Valor final (R$)",
      "Origem / Arquivo",
      "Laudo",
      "Item",
      "Origem do unit.",
    ],
  ];
  for (const g of grupos) {
    for (const occ of g.itens) {
      detAoa.push([
        statusLabel(g),
        occ.codigoSinapi || "—",
        occ.tipo,
        occ.descricao,
        occ.unidade || "—",
        occ.precoUnitario,
        occ.localizacao,
        formatPoly(occ.poligonal),
        occ.numeroSelo,
        occ.construtora || "—",
        occ.proprietario || "—",
        occ.qtdOriginal,
        occ.adicao,
        occ.supressao,
        occ.valorFinal ?? 0,
        occ.arquivoOrigem || occ.origemLabel,
        occ.laudo || "—",
        occ.itemNumero || "—",
        formatPriceDerivacaoLabel(occ.precoDerivacao, "detalhado"),
      ]);
    }
  }
  const wsDet = XLSX.utils.aoa_to_sheet(detAoa);
  for (let r = 2; r <= detAoa.length; r += 1) {
    wsDet[`F${r}`] = { t: "n", v: Number(detAoa[r - 1][5] ?? 0), z: BRL_NUM_FMT };
    wsDet[`L${r}`] = { t: "n", v: Number(detAoa[r - 1][11] ?? 0), z: QTY_NUM_FMT };
    wsDet[`M${r}`] = { t: "n", v: Number(detAoa[r - 1][12] ?? 0), z: QTY_NUM_FMT };
    wsDet[`N${r}`] = { t: "n", v: Number(detAoa[r - 1][13] ?? 0), z: QTY_NUM_FMT };
    wsDet[`O${r}`] = { t: "n", v: Number(detAoa[r - 1][14] ?? 0), z: BRL_NUM_FMT };
  }
  wsDet["!cols"] = [
    { wch: 24 },
    { wch: 16 },
    { wch: 22 },
    { wch: 50 },
    { wch: 9 },
    { wch: 16 },
    { wch: 26 },
    { wch: 10 },
    { wch: 9 },
    { wch: 14 },
    { wch: 30 },
    { wch: 11 },
    { wch: 10 },
    { wch: 10 },
    { wch: 16 },
    { wch: 40 },
    { wch: 12 },
    { wch: 10 },
    { wch: 28 },
  ];
  XLSX.utils.book_append_sheet(wb, wsDet, "Onde Estão (Detalhe)");

  return wb;
}

export function downloadServiceUnitPriceStudyExcel(
  params: ServiceUnitPriceStudyExportParams,
): { filename: string; totalGrupos: number } {
  const wb = buildServiceUnitPriceStudyWorkbook(params);
  const dateTag = todayIsoDate();
  const statusTag =
    params.statusFilter === "iguais"
      ? "precos-iguais"
      : params.statusFilter === "divergentes"
        ? "precos-diferentes"
        : "todos";
  const filename = `estudo-precos-unitarios-${statusTag}-${dateTag}.xlsx`;
  XLSX.writeFile(wb, filename);
  return { filename, totalGrupos: params.grupos.length };
}

export function buildServiceUnitPriceStudyPdf({
  study,
  grupos,
  statusFilter,
  searchTerm = "",
  construtoraFiltro = "",
  localizacaoFiltro = "",
}: ServiceUnitPriceStudyExportParams): { blob: Blob; filename: string } {
  const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 12;
  const contentWidth = pageWidth - margin * 2;
  let y = 14;

  const ensureSpace = (needed: number) => {
    if (y + needed > pageHeight - 14) {
      doc.addPage();
      y = 14;
    }
  };

  // Cabeçalho
  doc.setFillColor(15, 23, 42);
  doc.rect(margin, y, contentWidth, 16, "F");
  doc.setFont("helvetica", "bold");
  doc.setFontSize(12.5);
  doc.setTextColor(255, 255, 255);
  doc.text("Estudo de Precos Unitarios (SINAPI / Servicos)", margin + 4, y + 6.5);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(7.8);
  doc.setTextColor(203, 213, 225);
  const metaLine = [
    `Agrupamento: ${study.groupMode === "sinapi" ? "Codigo SINAPI" : "Descricao"}`,
    `Filtro: ${filterLabel(statusFilter)}`,
    construtoraFiltro ? `Construtora: ${construtoraFiltro}` : "Construtora: Todas",
    localizacaoFiltro ? `Area: ${localizacaoFiltro}` : "Area: Todas",
    searchTerm ? `Busca: ${searchTerm}` : null,
    `Gerado em ${new Date().toLocaleString("pt-BR")}`,
  ]
    .filter(Boolean)
    .join(" | ");
  doc.text(truncateToWidth(doc, metaLine, contentWidth - 8), margin + 4, y + 12.2);
  y += 20;

  // Nota metodológica
  doc.setFillColor(248, 250, 252);
  doc.setDrawColor(226, 232, 240);
  doc.rect(margin, y, contentWidth, 7.5, "FD");
  doc.setFont("helvetica", "normal");
  doc.setFontSize(7.4);
  doc.setTextColor(71, 85, 105);
  doc.text(
    "Analise feita com o preco unitario proprio de cada linha (sem sobrescrever pelo catalogo global). Nenhum dado foi alterado.",
    margin + 3,
    y + 4.9,
  );
  y += 10.5;

  // Cartões de resumo
  const kpis = [
    { label: "Servicos repetidos", value: String(study.totalServicosRepetidos), color: [15, 23, 42] as const },
    { label: "Precos iguais", value: String(study.totalPrecosIguais), color: [23, 107, 77] as const },
    { label: "Precos diferentes", value: String(study.totalPrecosDivergentes), color: [190, 18, 60] as const },
    { label: "Ocorrencias com preco", value: String(study.totalOcorrenciasComPreco), color: [30, 64, 175] as const },
    { label: "Maior diferenca", value: formatCurrencyBRL(study.maiorVariacaoReais), color: [180, 83, 9] as const },
  ];
  const kpiGap = 3;
  const kpiW = (contentWidth - kpiGap * (kpis.length - 1)) / kpis.length;
  kpis.forEach((kpi, idx) => {
    const x = margin + idx * (kpiW + kpiGap);
    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(203, 213, 225);
    doc.roundedRect(x, y, kpiW, 13, 1.5, 1.5, "FD");
    doc.setFont("helvetica", "normal");
    doc.setFontSize(6.8);
    doc.setTextColor(100, 116, 139);
    doc.text(kpi.label, x + 3, y + 4.5);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(10.5);
    doc.setTextColor(kpi.color[0], kpi.color[1], kpi.color[2]);
    doc.text(safePdfText(kpi.value), x + 3, y + 10.2);
  });
  y += 17;

  if (grupos.length === 0) {
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.setTextColor(100, 116, 139);
    doc.text("Nenhum servico repetido encontrado para os filtros selecionados.", margin, y + 6);
  } else {
    for (const g of grupos) {
      const isDiff = g.status === "divergentes";
      ensureSpace(22);

      // Faixa do grupo de serviço
      doc.setFillColor(isDiff ? 255 : 236, isDiff ? 241 : 253, isDiff ? 242 : 245);
      doc.setDrawColor(isDiff ? 253 : 167, isDiff ? 164 : 243, isDiff ? 175 : 208);
      doc.rect(margin, y, contentWidth, 10.5, "FD");

      doc.setFont("helvetica", "bold");
      doc.setFontSize(6.9);
      const badgeColor: [number, number, number] = g.hasRealDivergence
        ? [190, 18, 60]
        : g.isRoundingOnly
          ? [180, 83, 9]
          : g.isSingleton
            ? [71, 85, 105]
            : [23, 107, 77];
      const badgeText = g.hasRealDivergence
        ? "[DIFERENCA REAL]"
        : g.isRoundingOnly
          ? "[ARREDOND. <= 0,05]"
          : g.isSingleton
            ? "[UNICO (1X)]"
            : "[PRECOS IGUAIS]";
      doc.setTextColor(badgeColor[0], badgeColor[1], badgeColor[2]);
      doc.text(badgeText, margin + 2.5, y + 4.3);

      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.2);
      doc.setTextColor(15, 23, 42);
      doc.text(
        truncateToWidth(doc, g.descricao, contentWidth - 40),
        margin + 36,
        y + 4.3,
      );

      doc.setFont("helvetica", "normal");
      doc.setFontSize(6.9);
      doc.setTextColor(71, 85, 105);
      const subParts = [
        g.codigosSinapi.length > 0 ? `SINAPI: ${g.codigosSinapi.join(", ")}` : "SINAPI: nao informado",
        `Tipo: ${g.tipoPrincipal}`,
        `${g.totalOcorrencias} ocorrencia(s) em ${g.selosUnicos} selo(s)`,
        isDiff
          ? `Faixa: ${formatCurrencyBRL(g.precoMin)} a ${formatCurrencyBRL(g.precoMax)} (dif. ${formatCurrencyBRL(g.variacaoReais)} / ${formatNumBR(g.variacaoPct, 1)}%)`
          : `Unitario unico: ${formatCurrencyBRL(g.precoMin)}`,
      ];
      doc.text(truncateToWidth(doc, subParts.join(" | "), contentWidth - 5), margin + 2.5, y + 8.6);
      y += 10.5;

      // Cabeçalho da tabela de ocorrências por faixa de preço
      const drawTableHeader = () => {
        doc.setFillColor(241, 245, 249);
        doc.rect(margin, y, contentWidth, 5.8, "F");
        doc.setFont("helvetica", "bold");
        doc.setFontSize(6.7);
        doc.setTextColor(71, 85, 105);
        doc.text("Preco Unit.", margin + 2, y + 3.9);
        doc.text("Area / Localizacao", margin + 25, y + 3.9);
        doc.text("Pol.", margin + 84, y + 3.9);
        doc.text("Selo", margin + 98, y + 3.9);
        doc.text("SINAPI", margin + 114, y + 3.9);
        doc.text("Qtd.", margin + 137, y + 3.9, { align: "right" });
        doc.text("Valor Final", margin + 162, y + 3.9, { align: "right" });
        doc.text("Proprietario", margin + 166, y + 3.9);
        doc.text("Origem / Arquivo", margin + 215, y + 3.9);
        y += 5.8;
      };

      drawTableHeader();

      for (const faixa of g.faixasPreco) {
        const MAX_ITEMS_PER_BAND_PDF = 40;
        const shownItems = faixa.itens.slice(0, MAX_ITEMS_PER_BAND_PDF);
        for (const occ of shownItems) {
          if (y + 5.2 > pageHeight - 14) {
            doc.addPage();
            y = 14;
            drawTableHeader();
          }
          doc.setFont("helvetica", "bold");
          doc.setFontSize(6.8);
          doc.setTextColor(isDiff ? 159 : 23, isDiff ? 18 : 107, isDiff ? 57 : 77);
          doc.text(formatCurrencyBRL(occ.precoUnitario), margin + 2, y + 3.6);

          doc.setFont("helvetica", "normal");
          doc.setTextColor(15, 23, 42);
          doc.text(truncateToWidth(doc, occ.localizacao, 56), margin + 25, y + 3.6);
          doc.text(truncateToWidth(doc, formatPoly(occ.poligonal), 12), margin + 84, y + 3.6);
          doc.text(truncateToWidth(doc, occ.numeroSelo, 14), margin + 98, y + 3.6);
          doc.text(truncateToWidth(doc, occ.codigoSinapi || "-", 16), margin + 114, y + 3.6);
          doc.text(formatNumBR(occ.qtdOriginal, 3), margin + 137, y + 3.6, { align: "right" });
          doc.text(
            occ.valorFinal !== null ? formatCurrencyBRL(occ.valorFinal) : "-",
            margin + 162,
            y + 3.6,
            { align: "right" },
          );
          doc.text(truncateToWidth(doc, occ.proprietario || "-", 46), margin + 166, y + 3.6);
          doc.setTextColor(71, 85, 105);
          doc.text(truncateToWidth(doc, occ.arquivoOrigem || occ.origemLabel, 56), margin + 215, y + 3.6);

          doc.setDrawColor(226, 232, 240);
          doc.line(margin, y + 5.1, margin + contentWidth, y + 5.1);
          y += 5.1;
        }
        if (faixa.itens.length > MAX_ITEMS_PER_BAND_PDF) {
          ensureSpace(5);
          doc.setFont("helvetica", "italic");
          doc.setFontSize(6.5);
          doc.setTextColor(100, 116, 139);
          doc.text(
            `+ ${faixa.itens.length - MAX_ITEMS_PER_BAND_PDF} outra(s) ocorrencia(s) nesta faixa de preco (${formatCurrencyBRL(faixa.precoUnitario)}). Use o Excel para a lista completa.`,
            margin + 2,
            y + 3.6,
          );
          y += 5;
        }
      }

      y += 3.5;
    }
  }

  // Rodapé com paginação
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(7);
    doc.setTextColor(100, 116, 139);
    doc.text(
      `Estudo de Precos Unitarios - Checklist de Obras`,
      margin,
      pageHeight - 6,
    );
    doc.text(`Pagina ${p} de ${totalPages}`, pageWidth - margin, pageHeight - 6, {
      align: "right",
    });
  }

  const dateTag = todayIsoDate();
  const statusTag =
    statusFilter === "iguais"
      ? "precos-iguais"
      : statusFilter === "divergentes"
        ? "precos-diferentes"
        : "todos";
  const filename = `estudo-precos-unitarios-${statusTag}-${dateTag}.pdf`;
  return { blob: doc.output("blob"), filename };
}

export async function shareOrDownloadServiceUnitPriceStudyPdf(
  params: ServiceUnitPriceStudyExportParams,
  preferShare = false,
): Promise<{ mode: "shared" | "downloaded"; filename: string }> {
  const { blob, filename } = buildServiceUnitPriceStudyPdf(params);
  if (preferShare && typeof navigator !== "undefined" && typeof File !== "undefined") {
    const file = new File([blob], filename, { type: "application/pdf" });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      await navigator.share({
        title: "Estudo de Preços Unitários (SINAPI / Serviços)",
        text: "Relatório comparativo de preços unitários iguais e diferentes entre selos e planilhas.",
        files: [file],
      });
      return { mode: "shared", filename };
    }
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { mode: "downloaded", filename };
}
