import { describe, expect, it } from "vitest";
import type { ReconciledAcompanhamentoRow } from "../utils/acompanhamentoSelosBatch";
import {
  buildRnl2DateReview,
  isR2LoteSheetName,
  parseAcompanhamentoRowsFromMatrix,
} from "../utils/acompanhamentoSelosBatch";

function makeRow(
  overrides: Partial<ReconciledAcompanhamentoRow> = {},
): ReconciledAcompanhamentoRow {
  return {
    sheetName: "RNL2 LOTE 1",
    sourceRow: 8,
    colunaA: "LOTE 1",
    colunaALabel: "LOTE/SETOR",
    construtora: "Construtora A",
    construtoraKey: "a",
    comunidadePlanilha: "Comunidade A",
    comunidadeKey: "comunidade a",
    pairKey: "comunidade a::a",
    selo: "001",
    poligonalPlanilha: "Poligonal 1",
    dataInicioIso: "2026-02-01",
    dataFimIso: "2026-03-01",
    statusObraPlanilha: "Concluído",
    somenteConclusao: false,
    rowKey: "RNL2 LOTE 1:8:0",
    mappedAreaName: "Comunidade A",
    mappedAreaId: "area-1",
    mappedConstrutora: "Construtora A",
    effectiveColunaA: "LOTE 1",
    poligonalFinal: "Poligonal 1",
    poligonalDivergente: false,
    appSelo: {
      id: "selo-1",
      numero_selo: "001",
      localizacao: "Comunidade A",
      poligonal: "Poligonal 1",
      data_inicio: "2026-01-01",
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      version: 3,
    },
    candidateSelos: [],
    reconciliationStatus: "divergente_app_prevalece",
    selectedForSync: false,
    effectiveDataInicio: "2026-02-01",
    effectiveDataFim: "2026-03-01",
    effectiveStatus: "finalizado",
    ...overrides,
  };
}

describe("RNL2 date review and approval candidates", () => {
  it("recognizes RNL2 LOTE/SETOR tabs as well as legacy R2 LOTE tabs", () => {
    expect(isR2LoteSheetName("R2 LOTE 1")).toBe(true);
    expect(isR2LoteSheetName("RNL2 LOTE 2")).toBe(true);
    expect(isR2LoteSheetName("RNL2 SETOR 3")).toBe(true);
    expect(isR2LoteSheetName("RNL2 - CONTROLE GERAL")).toBe(false);
  });

  it("uses column E for the RNL2 poligonal, not the LOTE/SETOR value in column A", () => {
    const header = Array.from({ length: 16 }, () => "");
    header[0] = "LOTE/SETOR";
    header[1] = "CONSTRUTORA";
    header[2] = "COMUNIDADE";
    header[3] = "SELO";
    header[4] = "POLIGONAL";
    header[12] = "DATA DE INÍCIO";
    header[13] = "DATA DE CONCLUSÃO";
    header[15] = "STATUS";
    const data = Array.from({ length: 16 }, () => "");
    data[0] = "LOTE 7";
    data[1] = "Construtora A";
    data[2] = "Comunidade A";
    data[3] = "001";
    data[4] = "Poligonal 12";
    data[12] = "01/02/2026";
    data[15] = "Em andamento";

    const parsed = parseAcompanhamentoRowsFromMatrix([header, data], "RNL2 LOTE 1");
    expect(parsed.rows[0]?.colunaA).toBe("LOTE 7");
    expect(parsed.rows[0]?.poligonalPlanilha).toBe("Poligonal 12");
  });

  it("proposes differing non-empty dates independently and ignores blank source dates", () => {
    const row = makeRow({ dataFimIso: null });
    const review = buildRnl2DateReview([row]);

    expect(review).toHaveLength(1);
    expect(review[0]).toMatchObject({
      field: "data_inicio",
      currentDate: "2026-01-01",
      proposedDate: "2026-02-01",
      expectedVersion: 3,
      conflictingSourceDates: false,
    });
  });

  it("groups repeated identical source dates and blocks conflicting source dates", () => {
    const first = makeRow();
    const duplicate = makeRow({
      sourceRow: 9,
      rowKey: "RNL2 LOTE 1:9:1",
    });
    const identicalReview = buildRnl2DateReview([first, duplicate]);
    expect(identicalReview.find((item) => item.field === "data_inicio")?.sourceRows).toHaveLength(2);

    const conflict = makeRow({
      sourceRow: 10,
      dataInicioIso: "2026-04-01",
      rowKey: "RNL2 LOTE 1:10:2",
    });
    const conflictedReview = buildRnl2DateReview([first, conflict]);
    const startDate = conflictedReview.find((item) => item.field === "data_inicio");
    expect(startDate?.conflictingSourceDates).toBe(true);
    expect(startDate?.proposedDate).toBeNull();
    expect(startDate?.sourceDates).toEqual(["2026-02-01", "2026-04-01"]);
  });

  it("does not offer date updates for mismatched poligonals", () => {
    expect(buildRnl2DateReview([makeRow({ poligonalDivergente: true })])).toEqual([]);
  });
});
