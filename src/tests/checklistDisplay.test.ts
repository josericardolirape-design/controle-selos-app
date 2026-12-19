import { describe, expect, it } from "vitest";
import {
  buildChecklistBudgetLookup,
  buildChecklistOwnerNamesBySealId,
  formatChecklistLot,
  formatChecklistPoligonal,
} from "../utils/checklistDisplay";
import { matchBudgetAuditOwners } from "../utils/budgetAuditOwners";

describe("formatChecklistLot", () => {
  it("formats numeric lots with the requested label and removes leading zeroes", () => {
    expect(formatChecklistLot("01")).toBe("Lote 1");
    expect(formatChecklistLot("lote 02b")).toBe("Lote 2B");
  });

  it("formats lot values with extra text, preserves unrelated values, and omits blanks", () => {
    expect(formatChecklistLot("LOTE 01 - OS 12")).toBe("Lote 1");
    expect(formatChecklistLot("Coluna A")).toBe("Coluna A");
    expect(formatChecklistLot("  ")).toBe("");
  });

  it("formats common numbered lot prefixes without changing unrelated text", () => {
    expect(formatChecklistLot("02 B")).toBe("Lote 2B");
    expect(formatChecklistLot("Nº 007")).toBe("Lote 7");
  });
});

describe("formatChecklistPoligonal", () => {
  it("formats numeric and prefixed polygons as Pol X while keeping unrelated labels intact", () => {
    expect(formatChecklistPoligonal("2")).toBe("Pol 2");
    expect(formatChecklistPoligonal("02")).toBe("Pol 2");
    expect(formatChecklistPoligonal("Poligonal 03")).toBe("Pol 3");
    expect(formatChecklistPoligonal("Pol. 4b")).toBe("Pol 4B");
    expect(formatChecklistPoligonal("Setor Norte")).toBe("Setor Norte");
    expect(formatChecklistPoligonal("  ")).toBe("");
  });
});

describe("buildChecklistBudgetLookup", () => {
  it("indexes audits and retains only values used by the checklist", () => {
    const lookup = buildChecklistBudgetLookup([
      {
        key: "audit-1",
        numeroSelo: "101",
        localizacao: "Área A",
        poligonal: "Poligonal 01",
        construtora: "Construtora",
        proprietario: "Titular",
        status: "em_andamento",
        valorFinalTotal: 1250,
        teto: 1000,
        excedente: 250,
        percentualTeto: 125,
        isAcima: true,
        qtdItens: 3,
        servicoIds: ["service-1", "service-2"],
      },
    ]);

    expect(lookup.exact.get("area a::1::101")).toEqual({
      isAcima: true,
      valorFinalTotal: 1250,
      teto: 1000,
      excedente: 250,
      percentualTeto: 125,
    });
    expect(lookup.byLocAndSeal.get("area a::101")).toHaveLength(1);
  });
});

describe("buildChecklistOwnerNamesBySealId", () => {
  const seals = [
    { id: "seal-1", localizacao: "Área A", poligonal: "Quadra 1", numero_selo: "A01" },
    { id: "seal-2", localizacao: "Área A", poligonal: "Quadra 1", numero_selo: "A02" },
  ];

  it("uses the seal link and falls back to an unambiguous location, polygon, and number match", () => {
    const names = buildChecklistOwnerNamesBySealId(seals, [
      {
        id: "owner-1",
        selo_id: "seal-1",
        localizacao: "Área A",
        poligonal: "Quadra 1",
        numero_selo: "A99",
        proprietario: "  Ana   Maria Silva ",
      },
      {
        id: "owner-2",
        localizacao: "Área A",
        poligonal: "Quadra 1",
        numero_selo: "A02",
        proprietario: "João Pereira",
      },
    ]);

    expect(names.get("seal-1")).toEqual(["Ana Maria Silva"]);
    expect(names.get("seal-2")).toEqual(["João Pereira"]);
  });

  it("does not attach ambiguous unlinked owners or duplicate names", () => {
    const names = buildChecklistOwnerNamesBySealId(
      [
        ...seals,
        { id: "seal-3", localizacao: "Área A", poligonal: "Quadra 1", numero_selo: "A02" },
      ],
      [
        {
          id: "owner-1",
          localizacao: "Área A",
          poligonal: "Quadra 1",
          numero_selo: "A02",
          proprietario: "João Pereira",
        },
        {
          id: "owner-2",
          selo_id: "seal-1",
          localizacao: "Área A",
          poligonal: "Quadra 1",
          numero_selo: "A01",
          proprietario: "João Pereira",
        },
        {
          id: "owner-3",
          selo_id: "seal-1",
          localizacao: "Área A",
          poligonal: "Quadra 1",
          numero_selo: "A01",
          proprietario: "JOÃO PEREIRA",
        },
      ],
    );

    expect(names.has("seal-2")).toBe(false);
    expect(names.has("seal-3")).toBe(false);
    expect(names.get("seal-1")).toEqual(["João Pereira"]);
  });
});

describe("matchBudgetAuditOwners", () => {
  it("matches CPF registry records by linked seal ID and exact location, polygon, and seal", () => {
    const audit = {
      key: "area a::1::a01",
      numeroSelo: "A01",
      localizacao: "Área A",
      poligonal: "Poligonal 1",
      construtora: "Construtora",
      proprietario: "Ana Maria",
      status: "em_andamento" as const,
      valorFinalTotal: 1250,
      teto: 1000,
      excedente: 250,
      percentualTeto: 125,
      isAcima: true,
      qtdItens: 1,
      servicoIds: ["service-1"],
    };
    const seals = [
      { id: "seal-1", localizacao: "Área A", poligonal: "1", numero_selo: "A01" },
      { id: "seal-2", localizacao: "Área B", poligonal: "1", numero_selo: "A01" },
    ];
    const owners = [
      {
        id: "owner-linked",
        selo_id: "seal-1",
        localizacao: "Área A",
        poligonal: "1",
        numero_selo: "A99",
        proprietario: "Ana Maria",
        cpf: "529.982.247-25",
        cpf_digits: "52998224725",
        chave_unica: "owner-linked",
      },
      {
        id: "owner-exact",
        localizacao: "Área A",
        poligonal: "Poligonal 1",
        numero_selo: "A01",
        proprietario: "Ana Maria",
        cpf: "014.567.890-31",
        cpf_digits: "01456789031",
        chave_unica: "owner-exact",
      },
      {
        id: "owner-wrong-area",
        localizacao: "Área B",
        poligonal: "1",
        numero_selo: "A01",
        proprietario: "Outra pessoa",
        cpf: "555.666.777-88",
        cpf_digits: "55566677788",
        chave_unica: "owner-wrong-area",
      },
    ];

    const matches = matchBudgetAuditOwners(
      audit,
      [{ id: "service-1", selo_id: "seal-1" }],
      seals,
      owners,
    );

    expect(matches.map((owner) => owner.id)).toEqual(["owner-linked", "owner-exact"]);
  });
});
