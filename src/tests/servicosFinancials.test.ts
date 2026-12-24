import { describe, expect, it } from "vitest";
import type { ServicoSeloItem } from "../types/checklist";
import { buildServicosReportWorkbook } from "../utils/servicosReportExcel";
import { deriveUnitPriceFromRow } from "../utils/servicosGroup";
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
    colS: { coluna: "S", titulo: "Valor total", valor: 100, valorFormatado: "R$ 100,00" },
    valorOriginal: 100,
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
      service({ id: "service-2", valorFinal: 120, valorOriginal: 120, colS: {
        coluna: "S", titulo: "Valor total", valor: 120, valorFormatado: "R$ 120,00",
      }, colW: {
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

  it("applies strict tricotomia (descrição + quantidade + unitário) even when laudo, itemNumero, codigoSinapi, or proprietario differ", () => {
    const summary = summarize([
      service({
        id: "sinapi-a",
        proprietario: "Titular A",
        laudo: "100",
        itemNumero: "1.1",
        codigoSinapi: "88489",
      }),
      service({
        id: "sinapi-b",
        proprietario: "Titular B",
        laudo: "100",
        itemNumero: "1.2",
        codigoSinapi: "99999",
      }),
    ]);

    // Titulares diferentes ficam separados mesmo com tricotomia idêntica.
    expect(summary.itens).toHaveLength(2);
    expect(summary.duplicatasIgnoradas).toBe(0);
    expect(summary.valorDuplicadoIgnorado).toBe(0);
    expect(summary.valorOriginalTotal).toBe(200);

    const audit = auditSeloOrigemAndDuplicates(summary);
    expect(audit.duplicateExtraCount).toBe(0);
    expect(audit.exactDuplicateExtraCount).toBe(0);
  });

  it("keeps manual app-added additions and suppressions separate even when matching the same tricotomia", () => {
    const summary = summarize([
      service({
        id: "excel-orig-1",
        precoUnitario: 20,
        supressao: 1,
        logRegistro: "[18/12/2026] Admin: Importado via Excel (servicos.xlsx) | Adição: 0; Supressão: 1",
      }),
      service({
        id: "excel-dup-2",
        precoUnitario: 20,
        laudo: "OUTRO",
        itemNumero: "9.9",
        codigoSinapi: "11111",
        logRegistro: "[19/12/2026] Admin: Importado via Excel (outro.xlsx)",
      }),
      service({
        id: "app-manual-add",
        proprietarioColuna: "APP",
        colP: { coluna: "P", titulo: "Qtd", valor: "0", valorFormatado: "0" },
        colQ: { coluna: "Q", titulo: "Total", valor: "0", valorFormatado: "0" },
        colW: undefined,
        valorFinal: null,
        precoUnitario: 20,
        adicao: 2,
        supressao: 0,
        logRegistro: "[20/12/2026] Fiscal: Serviço incluído no app | Adição: 2",
      }),
    ]);

    expect(summary.itens).toHaveLength(2);
    expect(summary.duplicatasIgnoradas).toBe(1);
    expect(summary.valorOriginalTotal).toBe(100);
    expect(summary.valorAdicoesTotal).toBe(40);
    expect(summary.valorSupressoesTotal).toBe(20);
    expect(summary.valorFinalCalculadoTotal).toBe(120);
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

    // A linha antiga não tem CPF; não deve ser fundida automaticamente com uma linha identificada por CPF no Excel.
    expect(summary.itens).toHaveLength(3);
    expect(summary.duplicatasIgnoradas).toBe(0);
    expect(summary.valorDuplicadoIgnorado).toBe(0);
    expect(summary.valorOriginalTotal).toBe(300);
    expect(summary.valorFinalCalculadoTotal).toBe(300);
    expect(summary.itens.map((x) => x.item.id)).toEqual([
      "legacy-sheet-row",
      "excel-populated-row",
      "excel-distinct-row",
    ]);
  });
});

describe("same-seal unit price isolation for additions and suppressions", () => {
  it("deriveUnitPriceFromRow prioritizes explicit precoUnitario from Excel over vf / netQty", () => {
    const row = service({
      precoUnitario: 9.4425,
      colQ: { coluna: "Q", titulo: "Quantidade", valor: 10, valorFormatado: "10" },
      colW: { coluna: "W", titulo: "Valor final", valor: 150, valorFormatado: "R$ 150,00" },
      valorFinal: 150,
    });

    expect(deriveUnitPriceFromRow(row)).toBe(9.4425);
  });

  it("uses each seal/owner's own unit price before the global catalog for app-added rows", () => {
    const globalCatalog = {
      byPair: new Map<string, number>([["PISO::CHAPISCO", 20]]),
      byDesc: new Map<string, number>([["CHAPISCO", 20]]),
    };

    const summaries = buildSelosFinancialSummaries({
      catalogoUnitPriceMap: globalCatalog,
      areas: [{ id: "area-a", nome: "Área A", construtora: "Construtora A", version: 1 }],
      servicos: [
        service({
          id: "owner-a-orig",
          seloConcatenado: "A01",
          colunaI: "A",
          colunaJ: "01",
          proprietario: "Titular A",
          colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
          colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
          colQ: { coluna: "Q", titulo: "Quantidade", valor: 10, valorFormatado: "10" },
          colW: { coluna: "W", titulo: "Valor final", valor: 94.4, valorFormatado: "R$ 94,40" },
          valorFinal: 94.4,
          precoUnitario: 9.44,
        }),
        service({
          id: "owner-a-app-add",
          seloConcatenado: "A01",
          colunaI: "A",
          colunaJ: "01",
          proprietario: "Titular A",
          proprietarioColuna: "APP",
          colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
          colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
          colP: { coluna: "P", titulo: "Qtd", valor: "0", valorFormatado: "0" },
          colQ: { coluna: "Q", titulo: "Total", valor: "0", valorFormatado: "0" },
          colW: undefined,
          valorFinal: null,
          adicao: 5,
          supressao: 0,
          precoUnitario: null,
          logRegistro: "20/12/2026 09:00 | Fiscal | Serviço incluído no app | Adição: 5",
        }),
        service({
          id: "owner-b-orig",
          seloConcatenado: "B02",
          colunaI: "B",
          colunaJ: "02",
          proprietario: "Titular B",
          colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
          colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
          colQ: { coluna: "Q", titulo: "Quantidade", valor: 10, valorFormatado: "10" },
          colW: { coluna: "W", titulo: "Valor final", valor: 120, valorFormatado: "R$ 120,00" },
          valorFinal: 120,
          precoUnitario: 12,
        }),
        service({
          id: "owner-b-app-add",
          seloConcatenado: "B02",
          colunaI: "B",
          colunaJ: "02",
          proprietario: "Titular B",
          proprietarioColuna: "APP",
          colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
          colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
          colP: { coluna: "P", titulo: "Qtd", valor: "0", valorFormatado: "0" },
          colQ: { coluna: "Q", titulo: "Total", valor: "0", valorFormatado: "0" },
          colW: undefined,
          valorFinal: null,
          adicao: 2,
          supressao: 0,
          precoUnitario: null,
          logRegistro: "20/12/2026 09:05 | Fiscal | Serviço incluído no app | Adição: 2",
        }),
      ],
    });

    const seloA = summaries.find((s) => s.numeroSelo.includes("A01") || s.proprietario === "Titular A");
    const seloB = summaries.find((s) => s.numeroSelo.includes("B02") || s.proprietario === "Titular B");

    const addA = seloA?.itens.find((x) => x.item.id === "owner-a-app-add");
    const addB = seloB?.itens.find((x) => x.item.id === "owner-b-app-add");

    expect(addA?.fin.unitPrice).toBe(9.44);
    expect(addA?.fin.valorAdicao).toBe(47.2);
    expect(addB?.fin.unitPrice).toBe(12);
    expect(addB?.fin.valorAdicao).toBe(24);
  });

  it("keeps explicit locked precoUnitario on an app-added row even when global catalog differs", () => {
    const globalCatalog = {
      byPair: new Map<string, number>([["PISO::CHAPISCO", 35]]),
      byDesc: new Map<string, number>([["CHAPISCO", 35]]),
    };

    const summaries = buildSelosFinancialSummaries({
      catalogoUnitPriceMap: globalCatalog,
      areas: [{ id: "area-a", nome: "Área A", construtora: "Construtora A", version: 1 }],
      servicos: [
        service({
          id: "locked-add",
          proprietarioColuna: "APP",
          colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
          colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
          colP: { coluna: "P", titulo: "Qtd", valor: "0", valorFormatado: "0" },
          colQ: { coluna: "Q", titulo: "Total", valor: "0", valorFormatado: "0" },
          colW: undefined,
          valorFinal: null,
          adicao: 4,
          supressao: 0,
          precoUnitario: 11.25,
          logRegistro: "20/12/2026 09:10 | Fiscal | Serviço incluído no app | Adição: 4",
        }),
      ],
    });

    const lockedItem = summaries[0]?.itens.find((x) => x.item.id === "locked-add");
    expect(lockedItem?.fin.unitPrice).toBe(11.25);
    expect(lockedItem?.fin.valorAdicao).toBe(45);
  });
});
