import { describe, expect, it } from "vitest";
import {
  buildChecklistOwnerNamesBySealId,
  formatChecklistLot,
} from "../utils/checklistDisplay";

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
