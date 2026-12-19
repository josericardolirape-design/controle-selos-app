import { describe, expect, it } from "vitest";
import type { ServicoSeloItem } from "../types/checklist";
import { buildServicosReportWorkbook } from "../utils/servicosReportExcel";
import {
  auditSeloOrigemAndDuplicates,
  buildSelosFinancialSummaries,
} from "../utils/servicosFinancials";

function service(overrides: Partial<ServicoSeloItem> = {}): ServicoSeloItem {
  return {
    id: "service-1",
    rowNumber: 0,
    localizacaoTratada: "Área A",
    poligonalTratada: "1",
    proprietario: "Proprietário A",
    proprietarioColuna: "C",
    colunaI: "A",
    colunaJ: "01",
    seloConcatenado: "A01",
    chaveConcatenada: "1|Área A|A01",
    colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
    colO: { coluna: "O", titulo: "Serviço", valor: "REVESTIMENTO", valorFormatado: "REVESTIMENTO" },
    colP: { coluna: "P", titulo: "Unidade medida", valor: "M2", valorFormatado: "M2" },
    colQ: { coluna: "Q", titulo: "Quantidade", valor: 5, valorFormatado: "5" },
    colW: { coluna: "W", titulo: "Valor final", valor: 100, valorFormatado: "R$ 100,00" },
    valorFinal: 100,
    adicao: 0,
    adicaoTitulo: "Adição",
    supressao: 0,
    supressaoTitulo: "Supressão",
    dataRegistro: "",
    logRegistro: "[18/12/2026] Admin: Importado via Excel (servicos.xlsx)",
    ...overrides,
  };
}

function summarize(servicos: ServicoSeloItem[]) {
  return buildSelosFinancialSummaries({
    servicos,
    areas: [{ id: "area-a", nome: "Área A", construtora: "Construtora A", version: 1 }],
  })[0];
}

describe("buildSelosFinancialSummaries duplicate service lines", () => {
  it("counts an identical service row once and exposes the ignored amount", () => {
    const summary = summarize([
      service(),
      service({ id: "service-2" }),
    ]);

    expect(summary.itens).toHaveLength(1);
    expect(summary.valorOriginalTotal).toBe(100);
    expect(summary.valorFinalCalculadoTotal).toBe(100);
    expect(summary.duplicatasIgnoradas).toBe(1);
    expect(summary.valorDuplicadoIgnorado).toBe(100);
    expect(summary.itens[0].duplicatasIgnoradas).toBe(1);
  });

  it("keeps services when their description or original amount differs", () => {
    const summary = summarize([
      service(),
      service({ id: "service-2", valorFinal: 120, colW: {
        coluna: "W",
        titulo: "Valor final",
        valor: 120,
        valorFormatado: "R$ 120,00",
      } }),
      service({
        id: "service-3",
        colO: {
          coluna: "O",
          titulo: "Serviço",
          valor: "REJUNTAMENTO",
          valorFormatado: "REJUNTAMENTO",
        },
      }),
    ]);

    expect(summary.itens).toHaveLength(3);
    expect(summary.duplicatasIgnoradas).toBe(0);
    expect(summary.valorOriginalTotal).toBe(320);
  });

  it("merges additions and suppressions from duplicate rows into the retained composition", () => {
    const summary = summarize([
      service({
        id: "service-addition",
        adicao: 5,
        logRegistro: "[18/12/2026] Admin: Importado via Excel (servicos.xlsx) | Adição: 5",
      }),
      service({
        id: "service-suppression",
        supressao: 2,
        logRegistro: "[18/12/2026] Admin: Importado via Excel (servicos.xlsx) | Adição: 0",
      }),
    ]);

    expect(summary.itens).toHaveLength(1);
    expect(summary.itens[0].fin.adicao).toBe(5);
    expect(summary.itens[0].fin.supressao).toBe(2);
    expect(summary.itens[0].fin.qtdFinal).toBe(8);
    expect(summary.valorAdicoesTotal).toBe(100);
    expect(summary.valorSupressoesTotal).toBe(40);
    expect(summary.valorFinalCalculadoTotal).toBe(160);
    expect(summary.duplicatasIgnoradas).toBe(1);

    const workbook = buildServicosReportWorkbook({
      selosSummaries: [summary],
      somenteQuantidades: false,
      includeUnaltered: true,
    });
    const composition = workbook.Sheets["Composição por Selo"];
    expect(composition["G6"]?.v).toBe(5);
    expect(composition["I6"]?.v).toBe(2);
    expect(String(composition["M6"]?.v)).toContain("Adição + Supressão");
    expect(String(composition["M6"]?.v)).toContain("linha(s) idêntica(s) ignorada(s)");
  });

  it("keeps distinct items when laudo, itemNumero, or codigoSinapi differ even with identical amounts", () => {
    const summary = summarize([
      service({
        id: "sinapi-a",
        laudo: "100",
        itemNumero: "1.1",
        codigoSinapi: "88489",
      }),
      service({
        id: "sinapi-b",
        laudo: "100",
        itemNumero: "1.2",
        codigoSinapi: "99999",
      }),
    ]);

    expect(summary.itens).toHaveLength(2);
    expect(summary.duplicatasIgnoradas).toBe(0);
    expect(summary.valorOriginalTotal).toBe(200);

    const audit = auditSeloOrigemAndDuplicates(summary);
    expect(audit.duplicateExtraCount).toBe(0);
    expect(audit.exactDuplicateExtraCount).toBe(0);
  });

  it("does not silently discard conflicting non-zero additions or suppressions via Math.max", () => {
    const summary = summarize([
      service({
        id: "edit-a",
        adicao: 5,
        supressao: 0,
        logRegistro: "[18/12/2026] Campo A: Adição: 5",
      }),
      service({
        id: "edit-b",
        adicao: 3,
        supressao: 0,
        logRegistro: "[18/12/2026] Campo B: Adição: 3",
      }),
    ]);

    expect(summary.itens).toHaveLength(2);
    expect(summary.duplicatasIgnoradas).toBe(0);
    expect(summary.totalAdicaoQtd).toBe(8);
  });

  it("reconciles legacy blank-metadata rows 1-to-1 against matching populated Excel rows without losing distinct items", () => {
    const summary = summarize([
      service({
        id: "legacy-sheet-row",
        rowNumber: 12,
        proprietario: "CARLOS JOSE DA SILVA",
        laudo: "",
        itemNumero: "",
        codigoSinapi: "",
        logRegistro: "[10/12/2026] Sheets: Importado",
      }),
      service({
        id: "excel-populated-row",
        rowNumber: 0,
        proprietario: "Carlos José da Silva",
        laudo: "L02",
        itemNumero: "1.1",
        codigoSinapi: "87775",
        logRegistro: "[18/12/2026] Admin: Importado via Excel (QG_U02_LE_69814473472_Carlos_Jose_da_Silva.xlsx)",
      }),
      service({
        id: "excel-distinct-row",
        rowNumber: 0,
        proprietario: "Carlos José da Silva",
        laudo: "L02",
        itemNumero: "1.2",
        codigoSinapi: "88489",
        colO: { coluna: "O", titulo: "Serviço", valor: "PINTURA", valorFormatado: "PINTURA" },
      }),
    ]);

    expect(summary.itens).toHaveLength(2);
    expect(summary.duplicatasIgnoradas).toBe(1);
    expect(summary.valorDuplicadoIgnorado).toBe(100);
    expect(summary.valorOriginalTotal).toBe(200);
    expect(summary.valorFinalCalculadoTotal).toBe(200);
    expect(summary.itens.map((x) => x.item.id)).toEqual([
      "excel-populated-row",
      "excel-distinct-row",
    ]);
  });
});
