import * as XLSX from "xlsx";
import {
  auditSeloOrigemAndDuplicates,
  buildServicoDuplicateLineKey,
  getServicoOrigemInfo,
  type SeloOrcamentoDetalhado,
} from "./servicosFinancials";

const BRL_NUM_FMT = '"R$" #,##0.00';
const QTY_NUM_FMT = "#,##0.00#";

function setFormulaCell(
  ws: XLSX.WorkSheet,
  addr: string,
  formula: string,
  cachedValue: number | string,
  numFmt?: string,
) {
  if (typeof cachedValue === "string") {
    ws[addr] = { t: "s", f: formula, v: cachedValue };
  } else {
    ws[addr] = {
      t: "n",
      f: formula,
      v: cachedValue,
      ...(numFmt ? { z: numFmt } : {}),
    };
  }
}

function formatNumberCell(ws: XLSX.WorkSheet, addr: string, value: number, numFmt: string) {
  ws[addr] = { t: "n", v: value, z: numFmt };
}

function sumRangeFormula(cells: string[]): string {
  if (cells.length === 0) return "0";
  if (cells.length === 1) return cells[0];
  return `SUM(${cells.join(",")})`;
}

export interface BuildServicosReportExcelParams {
  selosSummaries: SeloOrcamentoDetalhado[];
  somenteQuantidades?: boolean;
  filtroResumo?: string;
  includeUnaltered?: boolean;
}

export function buildServicosReportWorkbook({
  selosSummaries,
  somenteQuantidades = false,
  filtroResumo = "Selos com adição e/ou supressão",
  includeUnaltered = false,
}: BuildServicosReportExcelParams): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const generatedStr = new Date().toLocaleString("pt-BR");

  // Por padrão no relatório multi-selos exibe apenas selos alterados; na pesquisa permite exportar o selo completo
  const alteredSelos = selosSummaries.filter((s) =>
    includeUnaltered ? s.itens.length > 0 : s.qtdItensAlterados > 0,
  );

  if (somenteQuantidades) {
    // Celular: exporta apenas quantidades (sem valores R$)
    const aoa: Array<Array<string | number>> = [
      [
        includeUnaltered
          ? "Checklist de Obras — Composição de Serviços (Quantidades)"
          : "Checklist de Obras — Adições e Supressões (Somente Selos Alterados)",
      ],
      [`Filtro: ${filtroResumo}`, "", "", "", "", `Gerado em: ${generatedStr}`],
      [],
      [
        "Selo",
        "Localização",
        "Poligonal",
        "Construtora",
        "Proprietário",
        "Tipo de Serviço (Col M)",
        "Serviço (Col O)",
        "Unid.",
        "Qtd Original",
        "Adição",
        "Supressão",
        "Qtd Final",
        "Origem",
        "Data",
        "Log",
      ],
    ];

    let rowIdx = 5; // 1-based Excel row for first item
    for (const selo of alteredSelos) {
      const mobileRows = includeUnaltered ? selo.itens : selo.itensAlterados;
      for (const { item, fin } of mobileRows) {
        aoa.push([
          selo.numeroSelo,
          selo.localizacao,
          selo.poligonal,
          selo.construtora,
          item.proprietario || selo.proprietario || "",
          item.colM?.valorFormatado || "",
          item.colO?.valorFormatado || "",
          fin.unidadeLabel || "",
          fin.qtdOriginal,
          fin.adicao,
          fin.supressao,
          0, // fórmula L{rowIdx}
          item.rowNumber > 0 ? `Planilha (Linha ${item.rowNumber})` : "Incluído no app",
          item.dataRegistro || "",
          (item.logRegistro || "").split(/\r?\n/)[0] || "",
        ]);
        rowIdx += 1;
      }
    }

    const lastDataRow = rowIdx - 1;
    const totalRow = rowIdx;
    aoa.push(["TOTAL GERAL", "", "", "", "", "", "", "", 0, 0, 0, 0, "", "", ""]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    for (let r = 5; r <= lastDataRow; r += 1) {
      const valOrig = Number(ws[`I${r}`]?.v ?? 0);
      const valAdd = Number(ws[`J${r}`]?.v ?? 0);
      const valSup = Number(ws[`K${r}`]?.v ?? 0);
      formatNumberCell(ws, `I${r}`, valOrig, QTY_NUM_FMT);
      formatNumberCell(ws, `J${r}`, valAdd, QTY_NUM_FMT);
      formatNumberCell(ws, `K${r}`, valSup, QTY_NUM_FMT);
      setFormulaCell(
        ws,
        `L${r}`,
        `MAX(0,I${r}+J${r}-K${r})`,
        Math.max(0, valOrig + valAdd - valSup),
        QTY_NUM_FMT,
      );
    }

    if (lastDataRow >= 5) {
      for (const col of ["I", "J", "K", "L"]) {
        const sumVal = Array.from({ length: lastDataRow - 4 }, (_, idx) =>
          Number(ws[`${col}${5 + idx}`]?.v ?? 0),
        ).reduce((acc, n) => acc + n, 0);
        setFormulaCell(ws, `${col}${totalRow}`, `SUM(${col}5:${col}${lastDataRow})`, sumVal, QTY_NUM_FMT);
      }
    }

    ws["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 14 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 4 } },
      { s: { r: 1, c: 5 }, e: { r: 1, c: 14 } },
    ];
    ws["!rows"] = [{ hpt: 26 }, { hpt: 20 }, { hpt: 10 }, { hpt: 22 }];
    ws["!cols"] = [
      { wch: 10 },
      { wch: 28 },
      { wch: 11 },
      { wch: 14 },
      { wch: 26 },
      { wch: 24 },
      { wch: 44 },
      { wch: 8 },
      { wch: 13 },
      { wch: 12 },
      { wch: 12 },
      { wch: 13 },
      { wch: 20 },
      { wch: 12 },
      { wch: 36 },
    ];
    XLSX.utils.book_append_sheet(wb, ws, "Adições e Supressões");
    return wb;
  }

  // =========================================================================
  // ABA 2 (PC): COMPOSIÇÃO POR SELO (AGRUPADA POR SELO COM SUBTOTAIS E TOTAL)
  // =========================================================================
  const tetoValor = alteredSelos[0]?.teto ?? selosSummaries[0]?.teto ?? 16200;

  const compAoa: Array<Array<string | number>> = [
    [
      includeUnaltered
        ? "Checklist de Obras — Composição Analítica por Selo"
        : "Checklist de Obras — Composição Analítica por Selo (Somente Selos com Adição/Supressão)",
    ],
    [`Filtro: ${filtroResumo}`, "", "", "", "", "", "", "", `Gerado em: ${generatedStr}`],
    [],
  ];

  const compMerges: XLSX.Range[] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 12 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 7 } },
    { s: { r: 1, c: 8 }, e: { r: 1, c: 12 } },
  ];
  const compRowsMeta: Array<{ hpt?: number }> = [{ hpt: 28 }, { hpt: 20 }, { hpt: 10 }];

  interface CompItemMeta {
    row: number;
    fin: SeloOrcamentoDetalhado["itens"][number]["fin"];
  }
  interface CompSeloBlock {
    selo: SeloOrcamentoDetalhado;
    firstItemRow: number;
    lastItemRow: number;
    subtotalRow: number;
    itemsMeta: CompItemMeta[];
  }

  const seloBlocks: CompSeloBlock[] = [];
  let cursor = 4; // 1-based Excel row

  if (alteredSelos.length === 0) {
    compAoa.push(["Nenhum selo com adição ou supressão encontrada para este filtro."]);
    compMerges.push({ s: { r: cursor - 1, c: 0 }, e: { r: cursor - 1, c: 12 } });
    compRowsMeta.push({ hpt: 24 });
    cursor += 1;
  } else {
    for (const selo of alteredSelos) {
      // Faixa de identificação do Selo
      const duplicateNote =
        selo.duplicatasIgnoradas > 0
          ? `   |   ${selo.duplicatasIgnoradas} linha(s) idêntica(s) ignorada(s)`
          : "";
      const bannerText = `SELO ${selo.numeroSelo}   |   ${selo.localizacao}   |   Poligonal ${selo.poligonal}   |   ${selo.construtora}   |   Proprietário: ${selo.proprietario || "Não informado"}${duplicateNote}`;
      compAoa.push([bannerText]);
      compMerges.push({ s: { r: cursor - 1, c: 0 }, e: { r: cursor - 1, c: 12 } });
      compRowsMeta.push({ hpt: 24 });
      cursor += 1;

      // Cabeçalho limpo da composição do selo (13 colunas)
      compAoa.push([
        "Tipo de Serviço",
        "Serviço (Descrição)",
        "Unid.",
        "Qtd. Orig.",
        "Unit. (R$)",
        "Valor Orig. (R$)",
        "(+) Adição Qtd",
        "(+) Adição (R$)",
        "(-) Supr. Qtd",
        "(-) Supr. (R$)",
        "Qtd. Final",
        "Valor Final (R$)",
        "Situação / Origem",
      ]);
      compRowsMeta.push({ hpt: 22 });
      cursor += 1;

      const firstItemRow = cursor;
      const itemsMeta: CompItemMeta[] = [];
      const origemAudit = auditSeloOrigemAndDuplicates(selo);

      for (const { item, fin, duplicatasIgnoradas = 0 } of selo.itens) {
        const unitForSheet = fin.unitPrice ?? 0;
        const origem = getServicoOrigemInfo(item);
        const duplicateLineKey = buildServicoDuplicateLineKey(
          item.colM?.valorFormatado || "",
          item.colO?.valorFormatado || "",
          fin.qtdOriginal,
        );
        const isDuplicateLine = origemAudit.duplicateLineKeys.has(duplicateLineKey);
        const baseStatus =
          fin.adicao > 0 && fin.supressao > 0
            ? "Adição + Supressão"
            : fin.adicao > 0
              ? fin.isAppAdded
                ? "Incluído no app (+Adição)"
                : "Adição"
              : fin.supressao > 0
                ? "Supressão"
                : "Original";
        const statusTag = `${baseStatus} · ${origem.detail}${
          isDuplicateLine ? " · Serviço e quantidade repetidos em outra origem" : ""
        }${
          duplicatasIgnoradas > 0
            ? ` · ${duplicatasIgnoradas} linha(s) idêntica(s) ignorada(s)`
            : ""
        }`;

        compAoa.push([
          item.colM?.valorFormatado || "Serviço",
          item.colO?.valorFormatado || "-",
          fin.unidadeLabel || "",
          fin.qtdOriginal,
          unitForSheet,
          fin.valorOriginal,
          fin.adicao,
          fin.valorAdicao,
          fin.supressao,
          fin.valorSupressao,
          fin.qtdFinal,
          fin.valorFinalCalculado,
          statusTag,
        ]);
        compRowsMeta.push({ hpt: 19 });
        itemsMeta.push({ row: cursor, fin });
        cursor += 1;
      }

      const lastItemRow = cursor - 1;
      const subtotalRow = cursor;
      compAoa.push([
        `SUBTOTAL SELO ${selo.numeroSelo} (${selo.itens.length} serviços · ${selo.qtdItensAlterados} alterado(s))`,
        "",
        "",
        selo.itens.reduce((a, x) => a + x.fin.qtdOriginal, 0),
        "",
        selo.valorOriginalTotal,
        selo.totalAdicaoQtd,
        selo.valorAdicoesTotal,
        selo.totalSupressaoQtd,
        selo.valorSupressoesTotal,
        selo.itens.reduce((a, x) => a + x.fin.qtdFinal, 0),
        selo.valorFinalCalculadoTotal,
        selo.isAcimaCalculado ? "Acima do orçado" : "Conforme",
      ]);
      compMerges.push({ s: { r: subtotalRow - 1, c: 0 }, e: { r: subtotalRow - 1, c: 2 } });
      compRowsMeta.push({ hpt: 22 });
      cursor += 1;

      // Linha em branco para respiro visual entre selos
      compAoa.push([]);
      compRowsMeta.push({ hpt: 12 });
      cursor += 1;

      seloBlocks.push({
        selo,
        firstItemRow,
        lastItemRow,
        subtotalRow,
        itemsMeta,
      });
    }
  }

  const grandTotalRow = cursor;
  const grandOrig = alteredSelos.reduce((a, s) => a + s.valorOriginalTotal, 0);
  const grandAdd = alteredSelos.reduce((a, s) => a + s.valorAdicoesTotal, 0);
  const grandSup = alteredSelos.reduce((a, s) => a + s.valorSupressoesTotal, 0);
  const grandFinal = alteredSelos.reduce((a, s) => a + s.valorFinalCalculadoTotal, 0);
  const grandQtdOrig = seloBlocks.reduce(
    (a, b) => a + b.itemsMeta.reduce((acc, m) => acc + m.fin.qtdOriginal, 0),
    0,
  );
  const grandQtdAdd = alteredSelos.reduce((a, s) => a + s.totalAdicaoQtd, 0);
  const grandQtdSup = alteredSelos.reduce((a, s) => a + s.totalSupressaoQtd, 0);
  const grandQtdFinal = seloBlocks.reduce(
    (a, b) => a + b.itemsMeta.reduce((acc, m) => acc + m.fin.qtdFinal, 0),
    0,
  );

  if (alteredSelos.length > 0) {
    compAoa.push([
      `VALOR FINAL DA OBRA (${alteredSelos.length} selo(s) com adição/supressão)`,
      "",
      "",
      grandQtdOrig,
      "",
      grandOrig,
      grandQtdAdd,
      grandAdd,
      grandQtdSup,
      grandSup,
      grandQtdFinal,
      grandFinal,
      "Total Consolidado",
    ]);
    compMerges.push({ s: { r: grandTotalRow - 1, c: 0 }, e: { r: grandTotalRow - 1, c: 2 } });
    compRowsMeta.push({ hpt: 26 });
  }

  const wsComp = XLSX.utils.aoa_to_sheet(compAoa);
  wsComp["!merges"] = compMerges;
  wsComp["!rows"] = compRowsMeta;

  for (const block of seloBlocks) {
    for (const { row: r, fin } of block.itemsMeta) {
      formatNumberCell(wsComp, `D${r}`, fin.qtdOriginal, QTY_NUM_FMT);
      formatNumberCell(wsComp, `E${r}`, fin.unitPrice ?? 0, BRL_NUM_FMT);
      formatNumberCell(wsComp, `F${r}`, fin.valorOriginal, BRL_NUM_FMT);
      const hasUnit = (fin.unitPrice ?? 0) > 0;
      formatNumberCell(wsComp, `G${r}`, fin.adicao, QTY_NUM_FMT);
      if (hasUnit) {
        setFormulaCell(wsComp, `H${r}`, `ROUND(G${r}*E${r},2)`, fin.valorAdicao, BRL_NUM_FMT);
      } else {
        formatNumberCell(wsComp, `H${r}`, fin.valorAdicao, BRL_NUM_FMT);
      }
      formatNumberCell(wsComp, `I${r}`, fin.supressao, QTY_NUM_FMT);
      if (hasUnit) {
        setFormulaCell(wsComp, `J${r}`, `ROUND(I${r}*E${r},2)`, fin.valorSupressao, BRL_NUM_FMT);
      } else {
        formatNumberCell(wsComp, `J${r}`, fin.valorSupressao, BRL_NUM_FMT);
      }
      setFormulaCell(wsComp, `K${r}`, `MAX(0,D${r}+G${r}-I${r})`, fin.qtdFinal, QTY_NUM_FMT);
      setFormulaCell(
        wsComp,
        `L${r}`,
        `MAX(0,F${r}+H${r}-J${r})`,
        fin.valorFinalCalculado,
        BRL_NUM_FMT,
      );
    }

    const sub = block.subtotalRow;
    const fRow = block.firstItemRow;
    const lRow = block.lastItemRow;
    if (lRow >= fRow) {
      setFormulaCell(
        wsComp,
        `D${sub}`,
        `SUM(D${fRow}:D${lRow})`,
        block.itemsMeta.reduce((a, m) => a + m.fin.qtdOriginal, 0),
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `F${sub}`,
        `SUM(F${fRow}:F${lRow})`,
        block.selo.valorOriginalTotal,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `G${sub}`,
        `SUM(G${fRow}:G${lRow})`,
        block.selo.totalAdicaoQtd,
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `H${sub}`,
        `SUM(H${fRow}:H${lRow})`,
        block.selo.valorAdicoesTotal,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `I${sub}`,
        `SUM(I${fRow}:I${lRow})`,
        block.selo.totalSupressaoQtd,
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `J${sub}`,
        `SUM(J${fRow}:J${lRow})`,
        block.selo.valorSupressoesTotal,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `K${sub}`,
        `SUM(K${fRow}:K${lRow})`,
        block.itemsMeta.reduce((a, m) => a + m.fin.qtdFinal, 0),
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `L${sub}`,
        `MAX(0,F${sub}+H${sub}-J${sub})`,
        block.selo.valorFinalCalculadoTotal,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `M${sub}`,
        `IF(L${sub}>${tetoValor},"Acima do orçado","Conforme")`,
        block.selo.isAcimaCalculado ? "Acima do orçado" : "Conforme",
      );
    }
  }

  // =========================================================================
  // ABA 1 (PC): RESUMO DA OBRA (SOMENTE SELOS ALTERADOS + VALOR FINAL DA OBRA)
  // =========================================================================
  const resumoAoa: Array<Array<string | number>> = [
    [
      includeUnaltered
        ? "Checklist de Obras — Valor Final da Obra (Selos Pesquisados)"
        : "Checklist de Obras — Valor Final da Obra (Somente Selos com Adição / Supressão)",
    ],
    [`Filtro: ${filtroResumo}`, "", "", "", "", "", `Gerado em: ${generatedStr}`],
    [
      "Teto Orçamentário por Selo (R$):",
      tetoValor,
      "",
      "Fórmula: Valor Final = Valor Original + (+) Adições - (-) Supressões",
    ],
    [],
    [
      "Selo",
      "Localização",
      "Polig.",
      "Construtora",
      "Proprietário",
      "Valor Original (R$)",
      "(+) Adições (R$)",
      "(-) Supressões (R$)",
      "Valor Final (R$)",
      "Saldo / Excedente (R$)",
      "Situação",
    ],
  ];

  for (const block of seloBlocks) {
    const selo = block.selo;
    resumoAoa.push([
      selo.numeroSelo,
      selo.localizacao,
      selo.poligonal,
      selo.construtora,
      selo.proprietario || "-",
      selo.valorOriginalTotal,
      selo.valorAdicoesTotal,
      selo.valorSupressoesTotal,
      selo.valorFinalCalculadoTotal,
      Math.round((selo.teto - selo.valorFinalCalculadoTotal) * 100) / 100,
      selo.isAcimaCalculado ? "Acima do orçado" : "Conforme",
    ]);
  }

  const resumoLastRow = 5 + seloBlocks.length;
  const resumoTotalRow = resumoLastRow + 1;
  const alteredBlocksCount = seloBlocks.filter((b) => b.selo.qtdItensAlterados > 0).length;
  resumoAoa.push([
    includeUnaltered
      ? `VALOR FINAL DA OBRA (${seloBlocks.length} selo(s) · ${alteredBlocksCount} com aditivo)`
      : `VALOR FINAL DA OBRA (${seloBlocks.length} selo(s) alterado(s))`,
    "",
    "",
    "",
    "",
    grandOrig,
    grandAdd,
    grandSup,
    grandFinal,
    Math.round((seloBlocks.length * tetoValor - grandFinal) * 100) / 100,
    "",
  ]);

  const wsResumo = XLSX.utils.aoa_to_sheet(resumoAoa);
  formatNumberCell(wsResumo, "B3", tetoValor, BRL_NUM_FMT);

  const resumoMerges: XLSX.Range[] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 10 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 5 } },
    { s: { r: 1, c: 6 }, e: { r: 1, c: 10 } },
    { s: { r: 2, c: 3 }, e: { r: 2, c: 10 } },
    { s: { r: resumoTotalRow - 1, c: 0 }, e: { r: resumoTotalRow - 1, c: 4 } },
  ];
  wsResumo["!merges"] = resumoMerges;
  wsResumo["!rows"] = [{ hpt: 28 }, { hpt: 20 }, { hpt: 20 }, { hpt: 10 }, { hpt: 24 }];

  seloBlocks.forEach((block, idx) => {
    const r = 6 + idx;
    const sub = block.subtotalRow;
    setFormulaCell(
      wsResumo,
      `F${r}`,
      `'Composição por Selo'!F${sub}`,
      block.selo.valorOriginalTotal,
      BRL_NUM_FMT,
    );
    setFormulaCell(
      wsResumo,
      `G${r}`,
      `'Composição por Selo'!H${sub}`,
      block.selo.valorAdicoesTotal,
      BRL_NUM_FMT,
    );
    setFormulaCell(
      wsResumo,
      `H${r}`,
      `'Composição por Selo'!J${sub}`,
      block.selo.valorSupressoesTotal,
      BRL_NUM_FMT,
    );
    setFormulaCell(
      wsResumo,
      `I${r}`,
      `MAX(0,F${r}+G${r}-H${r})`,
      block.selo.valorFinalCalculadoTotal,
      BRL_NUM_FMT,
    );
    setFormulaCell(
      wsResumo,
      `J${r}`,
      `$B$3-I${r}`,
      Math.round((tetoValor - block.selo.valorFinalCalculadoTotal) * 100) / 100,
      BRL_NUM_FMT,
    );
    setFormulaCell(
      wsResumo,
      `K${r}`,
      `IF(I${r}>$B$3,"Acima do orçado","Conforme")`,
      block.selo.isAcimaCalculado ? "Acima do orçado" : "Conforme",
    );
  });

  if (seloBlocks.length > 0) {
    for (const c of ["F", "G", "H", "I", "J"]) {
      const sum = Array.from({ length: seloBlocks.length }, (_, i) =>
        Number(wsResumo[`${c}${6 + i}`]?.v ?? 0),
      ).reduce((a, b) => a + b, 0);
      setFormulaCell(
        wsResumo,
        `${c}${resumoTotalRow}`,
        `SUM(${c}6:${c}${resumoLastRow})`,
        sum,
        BRL_NUM_FMT,
      );
    }
    const totalAbove = seloBlocks.some((b) => b.selo.isAcimaCalculado);
    setFormulaCell(
      wsResumo,
      `K${resumoTotalRow}`,
      `IF(COUNTIF(K6:K${resumoLastRow},"Acima do orçado")>0,"Há selo acima do teto","Todos conformes")`,
      totalAbove ? "Há selo acima do teto" : "Todos conformes",
    );

    // Conecta Total Geral da Aba Composição por Selo
    if (seloBlocks.length <= 200) {
      setFormulaCell(
        wsComp,
        `D${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `D${b.subtotalRow}`)),
        grandQtdOrig,
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `F${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `F${b.subtotalRow}`)),
        grandOrig,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `G${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `G${b.subtotalRow}`)),
        grandQtdAdd,
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `H${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `H${b.subtotalRow}`)),
        grandAdd,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `I${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `I${b.subtotalRow}`)),
        grandQtdSup,
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `J${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `J${b.subtotalRow}`)),
        grandSup,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `K${grandTotalRow}`,
        sumRangeFormula(seloBlocks.map((b) => `K${b.subtotalRow}`)),
        grandQtdFinal,
        QTY_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `L${grandTotalRow}`,
        `MAX(0,F${grandTotalRow}+H${grandTotalRow}-J${grandTotalRow})`,
        grandFinal,
        BRL_NUM_FMT,
      );
    } else {
      setFormulaCell(
        wsComp,
        `F${grandTotalRow}`,
        `'Resumo da Obra'!F${resumoTotalRow}`,
        grandOrig,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `H${grandTotalRow}`,
        `'Resumo da Obra'!G${resumoTotalRow}`,
        grandAdd,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `J${grandTotalRow}`,
        `'Resumo da Obra'!H${resumoTotalRow}`,
        grandSup,
        BRL_NUM_FMT,
      );
      setFormulaCell(
        wsComp,
        `L${grandTotalRow}`,
        `'Resumo da Obra'!I${resumoTotalRow}`,
        grandFinal,
        BRL_NUM_FMT,
      );
    }
  }

  wsComp["!cols"] = [
    { wch: 24 },
    { wch: 48 },
    { wch: 8 },
    { wch: 12 },
    { wch: 14 },
    { wch: 17 },
    { wch: 14 },
    { wch: 16 },
    { wch: 14 },
    { wch: 16 },
    { wch: 12 },
    { wch: 18 },
    { wch: 22 },
  ];

  wsResumo["!cols"] = [
    { wch: 10 },
    { wch: 28 },
    { wch: 9 },
    { wch: 14 },
    { wch: 28 },
    { wch: 19 },
    { wch: 17 },
    { wch: 17 },
    { wch: 19 },
    { wch: 20 },
    { wch: 21 },
  ];

  // =========================================================================
  // ABA 3 (PC): ITENS COM ADIÇÃO E/OU SUPRESSÃO (VISÃO ENXUTA)
  // =========================================================================
  const addSupAoa: Array<Array<string | number>> = [
    ["Checklist de Obras — Itens com Adição e/ou Supressão (Somente Selos Alterados)"],
    [`Filtro: ${filtroResumo}`, "", "", "", "", "", `Gerado em: ${generatedStr}`],
    [],
    [
      "Selo",
      "Localização",
      "Polig.",
      "Proprietário",
      "Tipo de Serviço",
      "Serviço (Descrição)",
      "Unid.",
      "Qtd. Orig.",
      "Unit. (R$)",
      "Adição Qtd",
      "(+) Adição (R$)",
      "Supr. Qtd",
      "(-) Supr. (R$)",
      "Qtd. Final",
      "Valor Final (R$)",
      "Data / Log",
    ],
  ];

  const addSupRowsData: Array<{
    qtdOriginal: number;
    unitPrice: number;
    adicao: number;
    valorAdicao: number;
    supressao: number;
    valorSupressao: number;
    qtdFinal: number;
    valorOriginal: number;
    valorFinalCalculado: number;
  }> = [];

  for (const selo of alteredSelos) {
    for (const { item, fin } of selo.itensAlterados) {
      const dataLog = [item.dataRegistro, (item.logRegistro || "").split(/\r?\n/)[0]]
        .filter(Boolean)
        .join(" · ");
      addSupAoa.push([
        selo.numeroSelo,
        selo.localizacao,
        selo.poligonal,
        item.proprietario || selo.proprietario || "-",
        item.colM?.valorFormatado || "Serviço",
        item.colO?.valorFormatado || "-",
        fin.unidadeLabel || "",
        fin.qtdOriginal,
        fin.unitPrice ?? 0,
        fin.adicao,
        fin.valorAdicao,
        fin.supressao,
        fin.valorSupressao,
        fin.qtdFinal,
        fin.valorFinalCalculado,
        dataLog,
      ]);
      addSupRowsData.push({
        qtdOriginal: fin.qtdOriginal,
        unitPrice: fin.unitPrice ?? 0,
        adicao: fin.adicao,
        valorAdicao: fin.valorAdicao,
        supressao: fin.supressao,
        valorSupressao: fin.valorSupressao,
        qtdFinal: fin.qtdFinal,
        valorOriginal: fin.valorOriginal,
        valorFinalCalculado: fin.valorFinalCalculado,
      });
    }
  }

  const addSupLastRow = 4 + addSupRowsData.length;
  const addSupTotalRow = addSupLastRow + 1;
  addSupAoa.push([
    "TOTAL DOS ITENS ALTERADOS",
    "",
    "",
    "",
    "",
    "",
    "",
    0,
    "",
    0,
    0,
    0,
    0,
    0,
    0,
    "",
  ]);

  const wsAddSup = XLSX.utils.aoa_to_sheet(addSupAoa);
  wsAddSup["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 15 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 5 } },
    { s: { r: 1, c: 6 }, e: { r: 1, c: 15 } },
    { s: { r: addSupTotalRow - 1, c: 0 }, e: { r: addSupTotalRow - 1, c: 6 } },
  ];
  wsAddSup["!rows"] = [{ hpt: 28 }, { hpt: 20 }, { hpt: 10 }, { hpt: 24 }];

  addSupRowsData.forEach((d, idx) => {
    const r = 5 + idx;
    const hasUnit = d.unitPrice > 0;
    formatNumberCell(wsAddSup, `H${r}`, d.qtdOriginal, QTY_NUM_FMT);
    formatNumberCell(wsAddSup, `I${r}`, d.unitPrice, BRL_NUM_FMT);
    formatNumberCell(wsAddSup, `J${r}`, d.adicao, QTY_NUM_FMT);
    if (hasUnit) {
      setFormulaCell(wsAddSup, `K${r}`, `ROUND(J${r}*I${r},2)`, d.valorAdicao, BRL_NUM_FMT);
    } else {
      formatNumberCell(wsAddSup, `K${r}`, d.valorAdicao, BRL_NUM_FMT);
    }
    formatNumberCell(wsAddSup, `L${r}`, d.supressao, QTY_NUM_FMT);
    if (hasUnit) {
      setFormulaCell(wsAddSup, `M${r}`, `ROUND(L${r}*I${r},2)`, d.valorSupressao, BRL_NUM_FMT);
    } else {
      formatNumberCell(wsAddSup, `M${r}`, d.valorSupressao, BRL_NUM_FMT);
    }
    setFormulaCell(wsAddSup, `N${r}`, `MAX(0,H${r}+J${r}-L${r})`, d.qtdFinal, QTY_NUM_FMT);
    if (hasUnit) {
      setFormulaCell(
        wsAddSup,
        `O${r}`,
        `MAX(0,ROUND(H${r}*I${r},2)+K${r}-M${r})`,
        d.valorFinalCalculado,
        BRL_NUM_FMT,
      );
    } else {
      formatNumberCell(wsAddSup, `O${r}`, d.valorFinalCalculado, BRL_NUM_FMT);
    }
  });

  if (addSupLastRow >= 5) {
    for (const c of ["H", "J", "L", "N"]) {
      const sum = Array.from({ length: addSupRowsData.length }, (_, i) =>
        Number(wsAddSup[`${c}${5 + i}`]?.v ?? 0),
      ).reduce((a, b) => a + b, 0);
      setFormulaCell(
        wsAddSup,
        `${c}${addSupTotalRow}`,
        `SUM(${c}5:${c}${addSupLastRow})`,
        sum,
        QTY_NUM_FMT,
      );
    }
    for (const c of ["K", "M", "O"]) {
      const sum = Array.from({ length: addSupRowsData.length }, (_, i) =>
        Number(wsAddSup[`${c}${5 + i}`]?.v ?? 0),
      ).reduce((a, b) => a + b, 0);
      setFormulaCell(
        wsAddSup,
        `${c}${addSupTotalRow}`,
        `SUM(${c}5:${c}${addSupLastRow})`,
        sum,
        BRL_NUM_FMT,
      );
    }
  }

  wsAddSup["!cols"] = [
    { wch: 10 },
    { wch: 28 },
    { wch: 9 },
    { wch: 24 },
    { wch: 24 },
    { wch: 44 },
    { wch: 8 },
    { wch: 12 },
    { wch: 14 },
    { wch: 12 },
    { wch: 16 },
    { wch: 12 },
    { wch: 16 },
    { wch: 12 },
    { wch: 17 },
    { wch: 34 },
  ];

  XLSX.utils.book_append_sheet(wb, wsResumo, "Resumo da Obra");
  XLSX.utils.book_append_sheet(wb, wsComp, "Composição por Selo");
  XLSX.utils.book_append_sheet(wb, wsAddSup, "Adições e Supressões");

  return wb;
}

export function exportServicosReportExcel(params: BuildServicosReportExcelParams): string {
  const wb = buildServicosReportWorkbook(params);
  const todayIso = new Date().toISOString().slice(0, 10);
  const filename = params.somenteQuantidades
    ? `relatorio-adicao-supressao-qtd-${todayIso}.xlsx`
    : `composicao-selos-adicao-supressao-${todayIso}.xlsx`;
  XLSX.writeFile(wb, filename);
  return filename;
}
