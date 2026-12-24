import { describe, expect, it } from "vitest";
import type { MoradorCpfItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { getBudgetAuditOwnerMatchStatus } from "../utils/budgetAuditOwners";
import { computeSelosOrcamentoResumo, summarizeBudgetAuditQuality } from "../utils/executiveAnalytics";

const area = {
  id: "area-alto",
  nome: "Alto da bica - Passarinho",
  construtora: "Elite",
  version: 1,
};

const seal: SeloItem = {
  id: "seal-e1",
  numero_selo: "E1",
  localizacao: area.nome,
  poligonal: "2",
  data_inicio: "2026-01-01",
  data_fim: "2026-02-01",
  status: "finalizado",
  pendencia: "",
};

function service(
  id: string,
  description: string,
  value: number,
  owner = "Karla Soares da Silva",
): ServicoSeloItem {
  return {
    id,
    selo_id: seal.id,
    rowNumber: 0,
    localizacaoTratada: area.nome,
    poligonalTratada: seal.poligonal,
    proprietario: owner,
    proprietarioColuna: "C",
    colunaI: "E",
    colunaJ: "1",
    seloConcatenado: "E1",
    chaveConcatenada: `${area.nome}|2|E1`,
    colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
    colO: { coluna: "O", titulo: "Serviço", valor: description, valorFormatado: description },
    colP: { coluna: "P", titulo: "Unidade medida", valor: "M2", valorFormatado: "M2" },
    colQ: { coluna: "Q", titulo: "Quantidade", valor: 1, valorFormatado: "1" },
    colS: { coluna: "S", titulo: "Valor total", valor: value, valorFormatado: `R$ ${value.toFixed(2)}` },
    valorOriginal: value,
    colW: {
      coluna: "W",
      titulo: "Valor final",
      valor: value,
      valorFormatado: `R$ ${value.toFixed(2).replace(".", ",")}`,
    },
    valorFinal: value,
    adicao: 0,
    adicaoTitulo: "Adição",
    supressao: 0,
    supressaoTitulo: "Supressão",
    dataRegistro: "",
    logRegistro: "[18/12/2026] Admin: Importado via Excel (OS.xlsx)",
  };
}

describe("budget ceiling audit accuracy", () => {
  it("counts an identical imported service once and preserves the reported OS total", () => {
    const summary = computeSelosOrcamentoResumo({
      servicos: [
        service("service-floor-1", "REBOCO", 9798.04),
        service("service-floor-duplicate", "REBOCO", 9798.04),
        service("service-paint", "PINTURA", 8713.25),
      ],
      selos: [seal],
      areas: [area],
    });

    expect(summary.todosAuditados).toHaveLength(1);
    expect(summary.todosAuditados[0].valorFinalTotal).toBe(18511.29);
    expect(summary.todosAuditados[0].qtdItens).toBe(2);
    expect(summary.todosAuditados[0].duplicatasIgnoradas).toBe(1);
    expect(summary.todosAuditados[0].valorDuplicadoIgnorado).toBe(9798.04);
    expect(summary.todosAuditados[0].servicoIds).toEqual([
      "service-floor-1",
      "service-paint",
    ]);
    expect(summarizeBudgetAuditQuality(summary.todosAuditados)).toEqual({
      totalSeals: 1,
      sealsWithAlerts: 1,
      sealsWithIgnoredDuplicates: 1,
      ignoredDuplicateRows: 1,
      ignoredDuplicateValue: 9798.04,
      sealsWithColWDivergence: 0,
      totalColWDifference: 0,
      sealsWithMixedSources: 0,
      sealsWithoutColW: 0,
    });
  });

  it("reports multiple linked owners instead of a false matching-owner status", () => {
    const owners: MoradorCpfItem[] = [
      {
        id: "owner-erenice",
        selo_id: seal.id,
        localizacao: area.nome,
        poligonal: seal.poligonal,
        numero_selo: seal.numero_selo,
        proprietario: "Erenice Alzira de Andrade",
        cpf: "007.559.274-60",
        cpf_digits: "00755927460",
        chave_unica: "owner-erenice",
      },
      {
        id: "owner-karla",
        selo_id: seal.id,
        localizacao: area.nome,
        poligonal: seal.poligonal,
        numero_selo: seal.numero_selo,
        proprietario: "Karla Soares da Silva",
        cpf: "111.222.333-52",
        cpf_digits: "11122233352",
        chave_unica: "owner-karla",
      },
    ];

    expect(
      getBudgetAuditOwnerMatchStatus(owners, ["Karla Soares da Silva"]),
    ).toBe("Divergência: múltiplos titulares/CPFs");
  });

  it("flags mixed origins when a seal combines legacy Google Sheets rows with Excel rows", () => {
    const summary = computeSelosOrcamentoResumo({
      servicos: [
        {
          ...service("sheet-extra", "SERVICO ANTIGO PLANILHA", 3875.31, "Carlos José da Silva"),
          rowNumber: 15,
          logRegistro: "[10/12/2026] Sheets",
        },
        {
          ...service("excel-main", "REBOCO", 15915.9, "Carlos José da Silva"),
          rowNumber: 0,
          logRegistro: "[18/12/2026] Admin: Importado via Excel (QG_U02_LE_69814473472_Carlos_Jose_da_Silva.xlsx)",
        },
      ],
      selos: [seal],
      areas: [area],
    });

    expect(summary.todosAuditados).toHaveLength(1);
    expect(summary.todosAuditados[0].origensMixtas).toBe(true);
    expect(summary.todosAuditados[0].planilhaCount).toBe(1);
    expect(summary.todosAuditados[0].excelCount).toBe(1);
    expect(summary.todosAuditados[0].origensResumo).toBe(
      "Mistura: Planilha Google (1) + Excel (1)",
    );
    const quality = summarizeBudgetAuditQuality(summary.todosAuditados);
    expect(quality.sealsWithMixedSources).toBe(1);
    expect(quality.sealsWithAlerts).toBe(1);
  });

  it("recalculates overflow, savings and net project balance for a custom universal budget ceiling", async () => {
    const { parseBudgetCeilingValue } = await import("../utils/budgetCeiling");
    expect(parseBudgetCeilingValue("17.500,50")).toBe(17500.5);
    expect(parseBudgetCeilingValue("R$ 16.200")).toBe(16200);
    expect(parseBudgetCeilingValue("0")).toBeNull();

    const seal2: SeloItem = { ...seal, id: "seal-e2", numero_selo: "E2" };
    const servicos = [
      service("s1", "SERVICO A", 18000),
      {
        ...service("s2", "SERVICO B", 13000),
        selo_id: seal2.id,
        colunaI: "E",
        colunaJ: "2",
        seloConcatenado: "E2",
        chaveConcatenada: `${area.nome}|2|E2`,
      },
    ];

    // Com teto 16.200: orçado = 32.400, realizado = 31.000, estouro = 1.800, economia = 3.200, saldo = +1.400
    const at16200 = computeSelosOrcamentoResumo({
      servicos,
      selos: [seal, seal2],
      areas: [area],
      teto: 16200,
    });
    expect(at16200.tetoValor).toBe(16200);
    expect(at16200.totalOrcado).toBe(32400);
    expect(at16200.totalRealizado).toBe(31000);
    expect(at16200.totalExcedente).toBe(1800);
    expect(at16200.totalEconomia).toBe(3200);
    expect(at16200.saldoLiquido).toBe(1400);
    expect(at16200.projetoEstourou).toBe(false);

    // Com teto 15.000: orçado = 30.000, realizado = 31.000, estouro = 3.000, economia = 2.000, saldo = -1.000
    const at15000 = computeSelosOrcamentoResumo({
      servicos,
      selos: [seal, seal2],
      areas: [area],
      teto: 15000,
    });
    expect(at15000.totalOrcado).toBe(30000);
    expect(at15000.totalExcedente).toBe(3000);
    expect(at15000.totalEconomia).toBe(2000);
    expect(at15000.saldoLiquido).toBe(-1000);
    expect(at15000.projetoEstourou).toBe(true);
  });

  it("matches analytical composition total across Checklist/Teto even with manual additions, suppressions and app-added rows", async () => {
    const { buildSelosFinancialSummaries } = await import("../utils/servicosFinancials");
    const servicos: ServicoSeloItem[] = [
      {
        ...service("orig-1", "REBOCO", 1200),
        colQ: { coluna: "Q", titulo: "Quantidade", valor: 10, valorFormatado: "10" },
        precoUnitario: 100,
        adicao: 2, // +200
        supressao: 0,
        logRegistro: "[18/12/2026] Admin: Importado via Excel (OS.xlsx)\n20/12/2026 10:00 | User | Adição: 2 | Supressão: 0",
      },
      {
        ...service("orig-2", "PINTURA", 400),
        colQ: { coluna: "Q", titulo: "Quantidade", valor: 5, valorFormatado: "5" },
        precoUnitario: 100,
        adicao: 0,
        supressao: 1, // -100
        logRegistro: "[18/12/2026] Admin: Importado via Excel (OS.xlsx)\n20/12/2026 10:05 | User | Adição: 0 | Supressão: 1",
      },
      {
        ...service("app-extra", "PINTURA", 0),
        proprietarioColuna: "APP",
        colP: { coluna: "P", titulo: "Qtd", valor: "0", valorFormatado: "0" },
        colQ: { coluna: "Q", titulo: "Total", valor: "0", valorFormatado: "0" },
        colW: undefined,
        valorFinal: null,
        precoUnitario: undefined,
        adicao: 3, // usa unitário R$ 100 do mesmo selo => +300
        supressao: 0,
        logRegistro: "21/12/2026 09:00 | User | Serviço incluído no app | Adição: 3 | Supressão: 0",
      },
    ];

    const tetoResumo = computeSelosOrcamentoResumo({
      servicos,
      selos: [seal],
      areas: [area],
    });
    const composicao = buildSelosFinancialSummaries({
      servicos,
      selosReferencia: [seal],
      areas: [area],
    });

    expect(tetoResumo.todosAuditados).toHaveLength(1);
    expect(composicao).toHaveLength(1);
    // A composição pode divergir; o orçamento soma Col. W (1200 + 400) e o item APP calculado.
    expect(composicao[0].valorFinalCalculadoTotal).toBe(2000);
    expect(tetoResumo.todosAuditados[0].valorFinalTotal).toBe(1600);
    expect(tetoResumo.todosAuditados[0].valorColWTotal).toBe(1600);
    expect(tetoResumo.todosAuditados[0].valorOriginalTotal).toBe(1600);
    expect(tetoResumo.todosAuditados[0].valorAdicoesTotal).toBe(500);
    expect(tetoResumo.todosAuditados[0].valorSupressoesTotal).toBe(100);
    expect(tetoResumo.todosAuditados[0].divergenciaColW).toBe(true);
    const quality = summarizeBudgetAuditQuality(tetoResumo.todosAuditados);
    expect(quality.sealsWithAlerts).toBe(1);
    expect(quality.sealsWithColWDivergence).toBe(1);
    expect(quality.totalColWDifference).toBeGreaterThan(0);
  });
});
