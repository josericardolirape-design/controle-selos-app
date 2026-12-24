import { describe, expect, it } from "vitest";
import type { ServicoSeloItem } from "../types/checklist";
import { computeRowFinancialBreakdown } from "../utils/servicosFinancials";
import { parseServicosRowsFromMatrix } from "../utils/excelServicosBatch";

const headers = [
  "Laudo",
  "Data visita",
  "Titular",
  "CPF",
  "Município",
  "Núcleo",
  "Poligonal",
  "Setor",
  "Quadra",
  "Unidade",
  "Lote",
  "Item",
  "Tipo de serviço",
  "Código SINAPI",
  "Serviço",
  "Unidade medida",
  "Quantidade",
  "Preço unitário",
  "Valor total",
  "Adição",
  "Supressão",
  "Saldo",
  "Valor final",
  "Log",
];

const row = (finalValue: number | string) => [
  "101",
  "01/12/2026",
  "Titular teste",
  "",
  "RECIFE",
  "Área Teste",
  "Poligonal 1",
  "1",
  "A",
  "01",
  "1",
  "1",
  "FACHADA",
  "123",
  "PINTURA",
  "M²",
  10,
  12.345,
  123.45,
  2,
  1,
  11,
  finalValue,
  "",
];

describe("valor final importado do Excel", () => {
  it("preserva a coluna W mesmo quando há adição e supressão e bloqueia o uso de fallback quando W está vazia", () => {
    const parsed = parseServicosRowsFromMatrix(
      [headers, row(120.77), row("")],
      "servicos_teste.xlsx",
    );

    expect(parsed).toHaveLength(2);
    expect(parsed[0].saldo).toBe(11);
    expect(parsed[0].valorFinal).toBe(120.77);
    expect(parsed[1].valorFinal).toBe(135.8);
    expect(parsed[1].valorFinalColunaW).toBeNull();
    expect(parsed[0].valorFinalColunaW).toBe(120.77);
  });

  it("exibe no detalhamento do Excel o mesmo valor final da coluna W sem reaplicar os ajustes", () => {
    const parsed = parseServicosRowsFromMatrix(
      [headers, row(120.77)],
      "servicos_teste.xlsx",
    )[0];
    const item: ServicoSeloItem = {
      id: "service-excel-1",
      rowNumber: 0,
      colunaG: parsed.colunaG,
      poligonalTratada: parsed.poligonalTratada,
      localizacaoTratada: parsed.localizacaoTratada,
      proprietario: parsed.titular,
      proprietarioColuna: "C",
      colunaI: parsed.quadra,
      colunaJ: parsed.unidade,
      seloConcatenado: parsed.seloConcatenado,
      chaveConcatenada: parsed.baseKey,
      colM: {
        coluna: "M",
        titulo: "Tipo de serviço",
        valor: parsed.tipoServico,
        valorFormatado: parsed.tipoServico,
      },
      colO: {
        coluna: "O",
        titulo: "Serviço",
        valor: parsed.servico,
        valorFormatado: parsed.servico,
      },
      colP: {
        coluna: "P",
        titulo: "Unidade medida",
        valor: parsed.unidadeMedida,
        valorFormatado: parsed.unidadeMedida,
      },
      colQ: {
        coluna: "Q",
        titulo: "Quantidade",
        valor: parsed.quantidade,
        valorFormatado: String(parsed.quantidade),
      },
      colW: {
        coluna: "W",
        titulo: "Valor final",
        valor: parsed.valorFinal,
        valorFormatado: String(parsed.valorFinal),
      },
      valorFinal: parsed.valorFinal,
      adicao: parsed.adicao,
      adicaoTitulo: "Adição",
      supressao: parsed.supressao,
      supressaoTitulo: "Supressão",
      dataRegistro: parsed.dataVisita,
      logRegistro: "Importado via Excel (servicos_teste.xlsx)",
    };

    expect(computeRowFinancialBreakdown(item).valorFinalCalculado).toBe(120.77);
  });
});
