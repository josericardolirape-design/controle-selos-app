import { describe, expect, it } from "vitest";
import type { MoradorCpfItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { getBudgetAuditOwnerMatchStatus } from "../utils/budgetAuditOwners";
import { computeSelosOrcamentoResumo } from "../utils/executiveAnalytics";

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
  });
});
