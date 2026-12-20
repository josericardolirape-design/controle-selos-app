import { describe, expect, it } from "vitest";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import {
  buildServiceUnitPriceStudy,
  deriveOwnRowUnitPrice,
} from "../utils/serviceUnitPriceStudy";
import {
  buildServiceUnitPriceStudyPdf,
  buildServiceUnitPriceStudyWorkbook,
} from "../utils/serviceUnitPriceStudyExport";

function makeExcelRow(overrides: Partial<ServicoSeloItem>): ServicoSeloItem {
  return {
    id: overrides.id || `id-${Math.random().toString(36).slice(2, 8)}`,
    rowNumber: 0,
    localizacaoTratada: "Alto da bica - Passarinho",
    poligonalTratada: "2",
    seloConcatenado: "A1",
    colunaI: "A",
    colunaJ: "1",
    chaveConcatenada: "A1",
    proprietario: "Titular Teste",
    proprietarioColuna: "C",
    colM: { coluna: "M", titulo: "Tipo de serviço", valor: "PINTURA", valorFormatado: "PINTURA" },
    colO: {
      coluna: "O",
      titulo: "Serviço",
      valor: "PINTURA LÁTEX ACRÍLICA",
      valorFormatado: "PINTURA LÁTEX ACRÍLICA",
    },
    colP: { coluna: "P", titulo: "Unidade medida", valor: "M²", valorFormatado: "M²" },
    colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10,000" },
    colW: { coluna: "W", titulo: "Valor final", valor: "152,90", valorFormatado: "152,90" },
    valorFinal: 152.9,
    adicao: 0,
    adicaoTitulo: "Adição",
    supressao: 0,
    supressaoTitulo: "Supressão",
    dataRegistro: "19/12/2026",
    logRegistro: "[19/12/2026 10:00] Admin: Importado via Excel (planilha_a1.xlsx)",
    codigoSinapi: "88489",
    ...overrides,
  };
}

const sampleAreas: AreaItem[] = [
  { id: "area-1", nome: "Alto da bica - Passarinho", construtora: "Elite" },
  { id: "area-2", nome: "Mustardinha", construtora: "Multiset" },
];

const sampleSelos: SeloItem[] = [
  {
    id: "selo-1",
    numero_selo: "A1",
    localizacao: "Alto da bica - Passarinho",
    poligonal: "2",
    status: "em_andamento",
    data_inicio: "2026-10-01",
    data_fim: "",
    pendencia: "",
    area_id: "area-1",
  },
  {
    id: "selo-2",
    numero_selo: "B2",
    localizacao: "Alto da bica - Passarinho",
    poligonal: "2",
    status: "em_andamento",
    data_inicio: "2026-10-02",
    data_fim: "",
    pendencia: "",
    area_id: "area-1",
  },
  {
    id: "selo-3",
    numero_selo: "H8",
    localizacao: "Mustardinha",
    poligonal: "1",
    status: "em_andamento",
    data_inicio: "2026-10-03",
    data_fim: "",
    pendencia: "",
    area_id: "area-2",
  },
];

describe("buildServiceUnitPriceStudy", () => {
  it("classifica serviços repetidos com preços iguais e lista onde estão", () => {
    const servicos = [
      makeExcelRow({
        id: "r1",
        seloConcatenado: "A1",
        colunaI: "A",
        colunaJ: "1",
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10,000" },
        valorFinal: 152.9,
        logRegistro: "[19/12/2026 10:00] Admin: Importado via Excel (a1.xlsx)",
      }),
      makeExcelRow({
        id: "r2",
        localizacaoTratada: "Mustardinha",
        poligonalTratada: "1",
        seloConcatenado: "H8",
        colunaI: "H",
        colunaJ: "8",
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "5", valorFormatado: "5,000" },
        valorFinal: 76.45,
        logRegistro: "[19/12/2026 10:05] Admin: Importado via Excel (h8.xlsx)",
      }),
    ];

    const study = buildServiceUnitPriceStudy({
      servicos,
      areas: sampleAreas,
      selos: sampleSelos,
    });

    expect(study.totalServicosRepetidos).toBe(1);
    expect(study.totalPrecosIguais).toBe(1);
    expect(study.totalPrecosDivergentes).toBe(0);
    expect(study.grupos[0].status).toBe("iguais");
    expect(study.grupos[0].precoMin).toBe(15.29);
    expect(study.grupos[0].faixasPreco).toHaveLength(1);
    expect(study.grupos[0].itens.map((i) => `${i.localizacao}:${i.numeroSelo}`)).toEqual([
      "Alto da bica - Passarinho:A1",
      "Mustardinha:H8",
    ]);
  });

  it("detecta preços diferentes sem sobrescrever pelo preço do primeiro registro", () => {
    const servicos = [
      makeExcelRow({
        id: "r1",
        seloConcatenado: "A1",
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10,000" },
        valorFinal: 152.9, // R$ 15,29/m²
      }),
      makeExcelRow({
        id: "r2",
        seloConcatenado: "B2",
        colunaI: "B",
        colunaJ: "2",
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10,000" },
        valorFinal: 185.0, // R$ 18,50/m²
        logRegistro: "[19/12/2026 10:10] Admin: Importado via Excel (b2.xlsx)",
      }),
    ];

    const study = buildServiceUnitPriceStudy({
      servicos,
      areas: sampleAreas,
      selos: sampleSelos,
    });

    expect(study.totalPrecosDivergentes).toBe(1);
    expect(study.totalPrecosIguais).toBe(0);
    expect(study.maiorVariacaoReais).toBe(3.21);

    const group = study.grupos[0];
    expect(group.status).toBe("divergentes");
    expect(group.precoMin).toBe(15.29);
    expect(group.precoMax).toBe(18.5);
    expect(group.variacaoReais).toBe(3.21);
    expect(group.faixasPreco).toHaveLength(2);
    expect(group.faixasPreco.map((f) => f.precoUnitario)).toEqual([15.29, 18.5]);
  });

  it("agrupa por código SINAPI mesmo quando a descrição varia ligeiramente", () => {
    const servicos = [
      makeExcelRow({
        id: "r1",
        seloConcatenado: "A1",
        codigoSinapi: "88489",
        colO: {
          coluna: "O",
          titulo: "Serviço",
          valor: "PINTURA LATEX 2 DEMAOS",
          valorFormatado: "PINTURA LATEX 2 DEMAOS",
        },
        valorFinal: 152.9,
      }),
      makeExcelRow({
        id: "r2",
        seloConcatenado: "B2",
        colunaI: "B",
        colunaJ: "2",
        codigoSinapi: "88489",
        colO: {
          coluna: "O",
          titulo: "Serviço",
          valor: "PINTURA LATEX ACRILICA",
          valorFormatado: "PINTURA LATEX ACRILICA",
        },
        valorFinal: 160.0,
      }),
      makeExcelRow({
        id: "r3",
        seloConcatenado: "H8",
        localizacaoTratada: "Mustardinha",
        poligonalTratada: "1",
        codigoSinapi: "",
        colO: {
          coluna: "O",
          titulo: "Serviço",
          valor: "SERVICO SEM CODIGO",
          valorFormatado: "SERVICO SEM CODIGO",
        },
        valorFinal: 50.0,
      }),
    ];

    const study = buildServiceUnitPriceStudy({
      servicos,
      areas: sampleAreas,
      selos: sampleSelos,
      groupMode: "sinapi",
    });

    expect(study.totalServicosRepetidos).toBe(1);
    expect(study.grupos[0].codigosSinapi).toEqual(["88489"]);
    expect(study.grupos[0].status).toBe("divergentes");
    expect(study.grupos[0].precoMin).toBe(15.29);
    expect(study.grupos[0].precoMax).toBe(16.0);
  });

  it("deriva corretamente o unitário quando houve edição em campo (adição/supressão)", () => {
    const appEdited = makeExcelRow({
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10,000" },
      adicao: 2,
      supressao: 0,
      valorFinal: 152.9, // salvo antes da edição no app
      logRegistro: "[19/12/2026 10:00] Admin: Importado via Excel (a1.xlsx) | Adição: 2; Supressão: 0",
    });
    expect(deriveOwnRowUnitPrice(appEdited)?.precoUnitario).toBe(15.29);

    const excelPreEdited = makeExcelRow({
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10,000" },
      adicao: 2,
      supressao: 0,
      valorFinal: 183.48, // já consolidado como 12 * 15.29
      logRegistro: "[19/12/2026 10:00] Admin: Importado via Excel (a1.xlsx)",
    });
    expect(deriveOwnRowUnitPrice(excelPreEdited)?.precoUnitario).toBe(15.29);
  });

  it("gera planilha Excel com 3 abas e PDF não vazio", () => {
    const servicos = [
      makeExcelRow({
        id: "r1",
        seloConcatenado: "A1",
        valorFinal: 152.9,
      }),
      makeExcelRow({
        id: "r2",
        seloConcatenado: "B2",
        colunaI: "B",
        colunaJ: "2",
        valorFinal: 185.0,
      }),
    ];

    const study = buildServiceUnitPriceStudy({
      servicos,
      areas: sampleAreas,
      selos: sampleSelos,
    });

    const wb = buildServiceUnitPriceStudyWorkbook({
      study,
      grupos: study.grupos,
      statusFilter: "todos",
    });
    expect(wb.SheetNames).toEqual([
      "Resumo do Estudo",
      "Faixas de Preço",
      "Onde Estão (Detalhe)",
    ]);
    expect(wb.Sheets["Resumo do Estudo"]["I9"]?.v).toBe(15.29);
    expect(wb.Sheets["Resumo do Estudo"]["J9"]?.v).toBe(18.5);
    expect(wb.Sheets["Onde Estão (Detalhe)"]["F2"]?.v).toBe(15.29);
    expect(wb.Sheets["Onde Estão (Detalhe)"]["F3"]?.v).toBe(18.5);

    const pdf = buildServiceUnitPriceStudyPdf({
      study,
      grupos: study.grupos,
      statusFilter: "todos",
    });
    expect(pdf.filename).toMatch(/^estudo-precos-unitarios-todos-\d{4}-\d{2}-\d{2}\.pdf$/);
    expect(pdf.blob.size).toBeGreaterThan(500);
  });

  it("prioriza precoUnitario gravado da planilha Excel acima do catálogo e da divisão por quantidade", async () => {
    const { buildCatalogoUnitPriceMap, resolveSafeUnitPrice } = await import(
      "../utils/servicosFinancials"
    );
    const catalog = buildCatalogoUnitPriceMap([
      {
        tipo: "PINTURA",
        descricao: "PINTURA LÁTEX ACRÍLICA",
        valorUnitario: 99.99,
      },
    ]);
    const rowWithSavedUnit = makeExcelRow({
      precoUnitario: 15.29,
      adicao: 3,
      supressao: 0,
      valorFinal: 198.77,
    });

    expect(resolveSafeUnitPrice(rowWithSavedUnit, catalog)).toBe(15.29);
    const studyDerived = deriveOwnRowUnitPrice(rowWithSavedUnit);
    expect(studyDerived?.precoUnitario).toBe(15.29);
    expect(studyDerived?.derivacao).toBe("coluna_preco_unitario");
  });
});
