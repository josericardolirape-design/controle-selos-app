// @vitest-environment node
import "fake-indexeddb/auto";
import { describe, expect, it } from "vitest";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import {
  buildServicoBaseKey,
  classifyBatchDuplicates,
  type ExcelParsedServicoRow,
  type ExistingServicoFingerprintSource,
} from "../utils/excelServicosBatch";
import { auditSealDuplicatesAndFormatting } from "../utils/sealCanonical";
import {
  buildServicosDedupPlan,
  findPossibleManualServiceDuplicates,
  type DedupCandidateRow,
} from "../utils/servicosDedup";
import { buildSelosFinancialSummaries } from "../utils/servicosFinancials";
import { groupServicosComAlteracao } from "../utils/servicosGroup";
import { executeServicosDeduplication } from "../services/servicosDedup";

function makeArea(id: string, nome: string, construtora = "Construtora Alfa"): AreaItem {
  return { id, nome, construtora };
}

function makeSelo(
  id: string,
  numero_selo: string,
  localizacao: string,
  poligonal: string,
  area_id?: string,
): SeloItem {
  return {
    id,
    area_id: area_id ?? null,
    numero_selo,
    localizacao,
    poligonal,
    data_inicio: "2026-10-01",
    data_fim: null,
    status: "em_andamento",
    pendencia: "",
  };
}

function makeServicoRow(
  overrides: Partial<DedupCandidateRow> & {
    id: string;
    desc: string;
    qtd?: number;
    valorFinal?: number | null;
  },
): DedupCandidateRow {
  const qtd = overrides.qtd ?? 10;
  const valorFinal = overrides.valorFinal === undefined ? 1000 : overrides.valorFinal;
  return {
    id: overrides.id,
    selo_id: overrides.selo_id ?? null,
    rowNumber: overrides.rowNumber ?? 0,
    colunaG: overrides.colunaG ?? "Poligonal 2 - Alto da bica - Passarinho",
    poligonalTratada: overrides.poligonalTratada ?? "2",
    localizacaoTratada: overrides.localizacaoTratada ?? "Alto da bica - Passarinho",
    proprietario: overrides.proprietario ?? "Ana Clara de Moura Leão",
    proprietarioColuna: overrides.proprietarioColuna ?? "C",
    colunaI: overrides.colunaI ?? "H",
    colunaJ: overrides.colunaJ ?? "6",
    seloConcatenado: overrides.seloConcatenado ?? "H6",
    chaveConcatenada:
      overrides.chaveConcatenada ?? "Alto da bica - Passarinho|Poligonal 2|H6",
    seloAbaSelos: overrides.seloAbaSelos ?? null,
    colM: overrides.colM ?? {
      coluna: "M",
      titulo: "Tipo de serviço",
      valor: "FACHADA",
      valorFormatado: "FACHADA",
    },
    colO: overrides.colO ?? {
      coluna: "O",
      titulo: "Serviço",
      valor: overrides.desc,
      valorFormatado: overrides.desc,
    },
    colP: overrides.colP ?? {
      coluna: "P",
      titulo: "Unidade",
      valor: "m2",
      valorFormatado: "m2",
    },
    colQ: overrides.colQ ?? {
      coluna: "Q",
      titulo: "Quantidade",
      valor: qtd,
      valorFormatado: String(qtd),
    },
    colW:
      valorFinal !== null
        ? {
            coluna: "W",
            titulo: "Valor final",
            valor: valorFinal,
            valorFormatado: String(valorFinal),
          }
        : undefined,
    valorFinal,
    adicao: overrides.adicao ?? 0,
    adicaoTitulo: overrides.adicaoTitulo ?? "Adição",
    supressao: overrides.supressao ?? 0,
    supressaoTitulo: overrides.supressaoTitulo ?? "Supressão",
    dataRegistro: overrides.dataRegistro ?? "",
    logRegistro: overrides.logRegistro ?? "Importado via Excel (lote_1.xlsx)",
    version: overrides.version ?? 1,
    updated_at: overrides.updated_at ?? "2026-12-10T10:00:00.000Z",
    importHash: overrides.importHash ?? null,
  };
}

describe("Agrupamento canônico de selos (Financeiro e Relatórios)", () => {
  const areas = [makeArea("area-1", "Alto da bica - Passarinho", "Construtora Beta")];
  const selos = [makeSelo("selo-h6", "H6", "Alto da bica - Passarinho", "2", "area-1")];

  it("unifica Selo H6 mesmo com grafias diferentes de localização/poligonal e mistura Planilha + Excel", () => {
    const legacyRow = makeServicoRow({
      id: "row-sheet-1",
      rowNumber: 12,
      localizacaoTratada: "Alto da bica",
      poligonalTratada: "Poligonal 2",
      seloConcatenado: "H06",
      colunaI: "H",
      colunaJ: "06",
      desc: "Reboco externo",
      qtd: 12,
      valorFinal: 2400,
      logRegistro: "Importado da Planilha Google",
    });

    const excelRow = makeServicoRow({
      id: "row-excel-1",
      rowNumber: 0,
      selo_id: "selo-h6",
      seloAbaSelos: selos[0],
      localizacaoTratada: "Alto da bica - Passarinho",
      poligonalTratada: "2",
      seloConcatenado: "H6",
      desc: "Pintura acrílica",
      qtd: 20,
      valorFinal: 1600,
    });

    const summaries = buildSelosFinancialSummaries({
      servicos: [legacyRow, excelRow],
      areas,
      selosReferencia: selos,
    });
    const reportGroups = groupServicosComAlteracao([legacyRow, excelRow], {
      areas,
      selosReferencia: selos,
    });

    expect(summaries).toHaveLength(1);
    expect(reportGroups).toHaveLength(1);
    expect(summaries[0].key).toBe(reportGroups[0].key);
    expect(summaries[0].numeroSelo).toBe("H6");
    expect(summaries[0].localizacao).toBe("Alto da bica - Passarinho");
    expect(summaries[0].qtdItensTotal).toBe(2);
  });
});

describe("Prevenção de duplicidade na importação Excel", () => {
  it("mantém a identidade do serviço quando a quantidade é corrigida na planilha", () => {
    const base = {
      localizacao: "Alto da bica - Passarinho",
      poligonal: "2",
      selo: "H6",
      tipoServico: "FACHADA",
      servico: "Chapisco tradicional",
    };
    expect(buildServicoBaseKey({ ...base, quantidade: 10 })).toBe(
      buildServicoBaseKey({ ...base, quantidade: 12 }),
    );
  });

  it("classifica quantidade corrigida como o mesmo serviço, sem acumular uma segunda linha", () => {
    const existingSources: ExistingServicoFingerprintSource[] = [
      {
        id: "db-quantidade",
        legacy_row_number: 0,
        localizacao_tratada: "Alto da bica - Passarinho",
        poligonal_tratada: "2",
        selo_concatenado: "H6",
        col_m_valor: "FACHADA",
        col_o_valor: "Chapisco tradicional",
        col_q_titulo: "Quantidade",
        col_q_valor: "10",
      },
    ];
    const baseKey = buildServicoBaseKey({
      localizacao: "Alto da bica - Passarinho",
      poligonal: "2",
      selo: "H6",
      tipoServico: "FACHADA",
      servico: "Chapisco tradicional",
      quantidade: 12,
    });
    const incoming = {
      sourceFile: "corrigido.xlsx",
      sourceRow: 4,
      laudo: "9206",
      dataVisita: "01/12/2026",
      titular: "Ana Clara",
      cpf: "",
      municipio: "RECIFE",
      nucleo: "Alto da bica - Passarinho",
      colunaG: "2 — Alto da bica - Passarinho",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica - Passarinho",
      setor: "3",
      quadra: "H",
      unidade: "6",
      seloConcatenado: "H6",
      lote: "1",
      itemNumero: "1",
      tipoServico: "FACHADA",
      codigoSinapi: "87878",
      servico: "Chapisco tradicional",
      unidadeMedida: "m2",
      quantidade: 12,
      precoUnitario: 10,
      valorTotal: 120,
      adicao: 0,
      supressao: 0,
      saldo: 12,
      valorFinal: 120,
      logAlteracao: "",
      baseKey,
      fileOccurrenceIndex: 1,
      importHash: `${baseKey}#1`,
      duplicateStatus: "novo" as const,
    };
    const classified = classifyBatchDuplicates([incoming], existingSources, {
      ignoreLegacySheetRows: true,
    });
    expect(classified.novos).toHaveLength(0);
    expect(classified.duplicadosBanco).toHaveLength(1);
  });

  it("reconhece duplicado mesmo quando 'Poligonal 2' vs '2' e 'Alto da bica' vs 'Alto da bica - Passarinho'", () => {
    const knownAreas = ["Alto da bica - Passarinho"];

    const existingSources: ExistingServicoFingerprintSource[] = [
      {
        id: "db-1",
        legacy_row_number: 0,
        localizacao_tratada: "Alto da bica",
        poligonal_tratada: "Poligonal 2",
        selo_concatenado: "H6",
        coluna_i: "H",
        coluna_j: "6",
        col_m_valor: "FACHADA",
        col_o_valor: "Chapisco tradicional",
        col_p_titulo: "Unidade",
        col_p_valor: "m2",
        col_q_titulo: "Quantidade",
        col_q_valor: "15",
        proprietario_coluna: "C",
        import_hash: null,
      },
    ];

    const baseKey = buildServicoBaseKey(
      {
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        selo: "H06",
        tipoServico: "FACHADA",
        servico: "Chapisco tradicional",
        quantidade: 15,
      },
      knownAreas,
    );

    const incoming: ExcelParsedServicoRow = {
      sourceFile: "laudo.xlsx",
      sourceRow: 4,
      laudo: "9206",
      dataVisita: "01/12/2026",
      titular: "Ana Clara",
      cpf: "11122233344",
      municipio: "RECIFE",
      nucleo: "Alto da bica - Passarinho",
      colunaG: "2 — Alto da bica - Passarinho",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica - Passarinho",
      setor: "3",
      quadra: "H",
      unidade: "6",
      seloConcatenado: "H06",
      lote: "1",
      itemNumero: "1",
      tipoServico: "FACHADA",
      codigoSinapi: "87878",
      servico: "Chapisco tradicional",
      unidadeMedida: "m2",
      quantidade: 15,
      precoUnitario: 10,
      valorTotal: 150,
      adicao: 0,
      supressao: 0,
      saldo: 15,
      valorFinal: 150,
      logAlteracao: "",
      baseKey,
      fileOccurrenceIndex: 1,
      importHash: `${baseKey}#1`,
      duplicateStatus: "novo",
    };

    const classified = classifyBatchDuplicates([incoming], existingSources, {
      ignoreLegacySheetRows: true,
      knownAreaNames: knownAreas,
    });

    expect(classified.novos).toHaveLength(0);
    expect(classified.duplicadosBanco).toHaveLength(1);
  });
});

describe("Aviso de possível serviço manual repetido", () => {
  it("reconhece variações normalizadas de selo, localização e poligonal sem bloquear a inclusão", () => {
    const existing = makeServicoRow({
      id: "existing-service",
      rowNumber: 12,
      localizacaoTratada: "Alto da bica",
      poligonalTratada: "Poligonal 2",
      seloConcatenado: "H06",
      desc: "Chapisco tradicional",
      qtd: 15,
      logRegistro: "Importado da Planilha Google",
    });

    const matches = findPossibleManualServiceDuplicates({
      servicos: [existing],
      localizacao: "Alto da bica - Passarinho",
      poligonal: "2",
      numeroSelo: "H6",
      tipoServico: "Fachada",
      servico: "chapisco tradicional",
      quantidade: 15,
    });

    expect(matches.map((row) => row.id)).toEqual(["existing-service"]);
  });
});

describe("Auditoria e plano de deduplicação (buildServicosDedupPlan)", () => {
  const areas = [makeArea("area-1", "Alto da bica - Passarinho")];
  const selos = [makeSelo("selo-h6", "H6", "Alto da bica - Passarinho", "2", "area-1")];

  it("remove linhas legadas do Google Sheets em selos com Excel e preserva medições de Adição/Supressão", () => {
    const planilhaRow = makeServicoRow({
      id: "sheet-1",
      rowNumber: 45,
      localizacaoTratada: "Alto da bica",
      poligonalTratada: "Poligonal 2",
      seloConcatenado: "H6",
      desc: "Emboço interno",
      qtd: 10,
      valorFinal: 1500,
      adicao: 3,
      supressao: 0,
      dataRegistro: "2026-12-01",
      logRegistro: "Operador | Adição: +3",
    });

    const excelRow = makeServicoRow({
      id: "excel-1",
      rowNumber: 0,
      selo_id: null,
      localizacaoTratada: "Alto da bica - Passarinho",
      poligonalTratada: "2",
      seloConcatenado: "H6",
      desc: "Emboço interno",
      qtd: 10,
      valorFinal: 1200,
      adicao: 0,
      supressao: 0,
      logRegistro: "Importado via Excel (base.xlsx)",
    });

    const plan = buildServicosDedupPlan({
      servicos: [planilhaRow, excelRow],
      areas,
      selosReferencia: selos,
    });

    expect(plan.duplicateRowsToDelete).toBe(1);
    expect(plan.googleVsExcelCount).toBe(1);
    expect(plan.deleteIds).toEqual(["sheet-1"]);

    const patch = plan.survivorPatches.find((p) => p.id === "excel-1");
    expect(patch).toBeDefined();
    expect(patch?.adicao).toBe(3);
    expect(patch?.selo_id).toBe("selo-h6");
    expect(patch?.log_registro).toContain("Adição: +3");
    expect(plan.sqlPreview).toContain("SQL manual indisponível");
  });

  it("preserva para revisão duplicados quando os dois registros já têm medições", () => {
    const planilhaRow = makeServicoRow({
      id: "sheet-measured",
      rowNumber: 45,
      desc: "Emboço interno",
      adicao: 3,
      logRegistro: "Importado da Planilha Google",
    });
    const excelRow = makeServicoRow({
      id: "excel-measured",
      rowNumber: 0,
      desc: "Emboço interno",
      adicao: 1,
      logRegistro: "Importado via Excel (base.xlsx)",
    });

    const plan = buildServicosDedupPlan({
      servicos: [planilhaRow, excelRow],
      areas,
      selosReferencia: selos,
    });

    expect(plan.deleteIds).toEqual([]);
    expect(plan.duplicateRowsToDelete).toBe(0);
    expect(plan.reviewRequiredRowsCount).toBe(1);
    expect(plan.sealSamples[0].reviewCount).toBe(1);
  });

  it("não exclui duplicados quando a atualização do sobrevivente falha", async () => {
    const planilhaRow = makeServicoRow({
      id: "sheet-update-failure",
      rowNumber: 45,
      desc: "Emboço interno",
      adicao: 3,
      logRegistro: "Importado da Planilha Google",
    });
    const excelRow = makeServicoRow({
      id: "excel-update-failure",
      rowNumber: 0,
      desc: "Emboço interno",
      logRegistro: "Importado via Excel (base.xlsx)",
    });
    const plan = buildServicosDedupPlan({
      servicos: [planilhaRow, excelRow],
      areas,
      selosReferencia: selos,
    });

    let deleteCalled = false;
    const fakeSupabase = {
      from: () => ({
        update: () => ({
          eq: () => ({
            eq: () => ({
              select: () => ({
                maybeSingle: async () => ({
                  data: null,
                  error: { message: "falha simulada" },
                }),
              }),
            }),
          }),
        }),
        delete: () => ({
          in: async () => {
            deleteCalled = true;
            return { error: null };
          },
        }),
      }),
    };

    const result = await executeServicosDeduplication({
      supabase: fakeSupabase as never,
      plan,
    });

    expect(result.deletedCount).toBe(0);
    expect(deleteCalled).toBe(false);
    expect(result.errors.join(" ")).toContain("Exclusão cancelada");
  });

  it("não exclui uma linha que mudou desde a auditoria", async () => {
    const first = makeServicoRow({
      id: "excel-stale-a",
      selo_id: "selo-h6",
      desc: "Portão metálico",
      logRegistro: "Importado via Excel (a.xlsx)",
      version: 3,
      updated_at: "2026-12-10T10:00:00.000Z",
    });
    const second = makeServicoRow({
      id: "excel-stale-b",
      selo_id: "selo-h6",
      desc: "Portão metálico",
      logRegistro: "Importado via Excel (b.xlsx)",
      version: 4,
      updated_at: "2026-12-11T10:00:00.000Z",
    });
    const plan = buildServicosDedupPlan({
      servicos: [first, second],
      areas,
      selosReferencia: selos,
    });
    let deleteAttempted = false;
    const fakeSupabase = {
      from: () => ({
        delete: () => ({
          or: (filter: string) => ({
            select: async () => {
              const staleId = plan.deleteIds[0];
              expect(filter).toContain(
                `and(id.eq.${staleId},version.eq.${plan.deleteVersions[staleId]})`,
              );
              deleteAttempted = true;
              return { data: [], error: null };
            },
          }),
        }),
      }),
    };

    const result = await executeServicosDeduplication({
      supabase: fakeSupabase as never,
      plan,
    });

    expect(plan.deleteIds).toHaveLength(1);
    expect(plan.sqlPreview).toContain("(id, version)");
    expect(deleteAttempted).toBe(true);
    expect(result.deletedCount).toBe(0);
    expect(result.errors.join(" ")).toContain("mudaram desde a auditoria");
  });

  it("remove duplicados de reimportações Excel com grafias distintas, normaliza sobreviventes e mantém itens duplicados legítimos do mesmo lote", () => {
    // Upload 1 tinha 2 linhas do mesmo serviço (#1 e #2 legitimamente no mesmo arquivo)
    // com localização abreviada e poligonal "Poligonal 2"
    const lote1_item1 = makeServicoRow({
      id: "e1-1",
      desc: "Portão metálico",
      qtd: 1,
      valorFinal: 900,
      localizacaoTratada: "Alto da bica",
      poligonalTratada: "Poligonal 2",
      logRegistro: "Importado via Excel (a.xlsx)",
      updated_at: "2026-12-10T10:00:00.000Z",
      importHash: null,
    });
    const lote1_item2 = makeServicoRow({
      id: "e1-2",
      desc: "Portão metálico",
      qtd: 1,
      valorFinal: 900,
      localizacaoTratada: "Alto da bica",
      poligonalTratada: "Poligonal 2",
      logRegistro: "Importado via Excel (a.xlsx)",
      updated_at: "2026-12-10T10:00:01.000Z",
      importHash: null,
    });

    // Upload 2 reimportou o mesmo selo em outro momento com grafia canônica e uma medição de campo
    const lote2_item1 = makeServicoRow({
      id: "e2-1",
      selo_id: "selo-h6",
      desc: "Portão metálico",
      qtd: 1,
      valorFinal: 900,
      adicao: 1,
      localizacaoTratada: "Alto da bica - Passarinho",
      poligonalTratada: "2",
      logRegistro: "Importado via Excel (b.xlsx)",
      updated_at: "2026-12-11T15:00:00.000Z",
      importHash: null,
    });
    const lote2_item2 = makeServicoRow({
      id: "e2-2",
      selo_id: "selo-h6",
      desc: "Portão metálico",
      qtd: 1,
      valorFinal: 900,
      localizacaoTratada: "Alto da bica - Passarinho",
      poligonalTratada: "2",
      logRegistro: "Importado via Excel (b.xlsx)",
      updated_at: "2026-12-11T15:00:01.000Z",
      importHash: null,
    });

    const plan = buildServicosDedupPlan({
      servicos: [lote1_item1, lote1_item2, lote2_item1, lote2_item2],
      areas,
      selosReferencia: selos,
    });

    // 4 linhas viram exatamente 2 (os 2 itens legítimos do selo, sem duplicar 2x2)
    expect(plan.duplicateRowsToDelete).toBe(2);
    expect(plan.repeatedBatchCount).toBe(2);
    expect(plan.deleteIds).toEqual(expect.arrayContaining(["e1-1", "e1-2"]));
    expect(plan.deleteIds).not.toContain("e2-1");
    expect(plan.deleteIds).not.toContain("e2-2");
  });

  it("detecta selos duplicados na aba Selos quando poligonal difere entre '2' e 'Poligonal 2'", () => {
    const seloA = makeSelo("s1", "H6", "Alto da bica - Passarinho", "2", "area-1");
    const seloB = makeSelo("s2", "H06", "Alto da bica - Passarinho", "Poligonal 2", "area-1");

    const audit = auditSealDuplicatesAndFormatting({
      selos: [seloA, seloB],
      servicos: [],
    });

    expect(audit.duplicateGroups).toHaveLength(1);
    expect(audit.duplicateGroups[0].duplicates).toHaveLength(1);
  });

  it("evita acumulação quando apenas a quantidade muda no Excel revisado e diferencia itens por item/laudo/SINAPI", () => {
    const knownAreas = ["Alto da bica - Passarinho"];
    const existingRow: ExistingServicoFingerprintSource = {
      id: "old-qty-10",
      legacy_row_number: 0,
      localizacao_tratada: "Alto da bica - Passarinho",
      poligonal_tratada: "2",
      selo_concatenado: "H6",
      coluna_i: "H",
      coluna_j: "6",
      col_m_valor: "FACHADA",
      col_o_valor: "Pintura acrílica",
      col_p_titulo: "Unidade medida",
      col_p_valor: "m2",
      col_q_titulo: "Quantidade",
      col_q_valor: "10",
      proprietario_coluna: "C",
      import_hash: null,
    };

    const revisedQty12: ExcelParsedServicoRow = {
      sourceFile: "revisado.xlsx",
      sourceRow: 2,
      laudo: "100",
      dataVisita: "10/12/2026",
      titular: "Ana Clara",
      cpf: "11122233344",
      municipio: "RECIFE",
      nucleo: "Alto da bica - Passarinho",
      colunaG: "2 - Alto da bica - Passarinho",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica - Passarinho",
      setor: "1",
      quadra: "H",
      unidade: "6",
      seloConcatenado: "H6",
      lote: "2",
      itemNumero: "1.1",
      tipoServico: "FACHADA",
      codigoSinapi: "88489",
      servico: "Pintura acrílica",
      unidadeMedida: "m2",
      quantidade: 12,
      precoUnitario: 100,
      valorTotal: 1200,
      adicao: 0,
      supressao: 0,
      saldo: 12,
      valorFinal: 1200,
      logAlteracao: "",
      baseKey: "",
      fileOccurrenceIndex: 1,
      importHash: "",
      duplicateStatus: "novo",
    };

    // Sem substituição ativada, não acumula (10 + 12) como novo serviço
    const blocked = classifyBatchDuplicates([revisedQty12], [existingRow], {
      knownAreaNames: knownAreas,
      replaceExistingExcelOnUploadedSeals: false,
    });
    expect(blocked.novos).toHaveLength(0);
    expect(blocked.duplicadosBanco).toHaveLength(1);
    expect(blocked.duplicadosBanco[0].duplicateReason).toMatch(/quantidade diferente/i);

    // Pela regra de tricotomia (mesmo selo + descrição + quantidade + unitário),
    // uma das linhas repetidas no lote é descartada mesmo com item/SINAPI diferentes.
    const secondSameTricotomia: ExcelParsedServicoRow = {
      ...revisedQty12,
      sourceRow: 3,
      itemNumero: "1.2",
      codigoSinapi: "99999",
    };
    const sameTricotomiaInBatch = classifyBatchDuplicates(
      [revisedQty12, secondSameTricotomia],
      [],
      { knownAreaNames: knownAreas },
    );
    expect(sameTricotomiaInBatch.novos).toHaveLength(1);
    expect(sameTricotomiaInBatch.duplicadosLote).toHaveLength(1);

    // Quando quantidade ou valor unitário mudam, ambos os itens são mantidos
    const distinctQtyInBatch = classifyBatchDuplicates(
      [revisedQty12, { ...secondSameTricotomia, quantidade: 15, valorTotal: 1500, saldo: 15, valorFinal: 1500 }],
      [],
      { knownAreaNames: knownAreas },
    );
    expect(distinctQtyInBatch.novos).toHaveLength(2);
    expect(distinctQtyInBatch.duplicadosLote).toHaveLength(0);

    // buildServicosDedupPlan aplica tricotomia e descarta 1 duplicado de planilha,
    // preservando adições/supressões manuais feitas no app (PC/celular).
    const dedupPlan = buildServicosDedupPlan({
      servicos: [
        makeServicoRow({
          id: "d-1",
          desc: "Pintura acrílica",
          qtd: 10,
          laudo: "100",
          itemNumero: "1.1",
          codigoSinapi: "88489",
        }),
        makeServicoRow({
          id: "d-2",
          desc: "Pintura acrílica",
          qtd: 10,
          laudo: "100",
          itemNumero: "1.2",
          codigoSinapi: "99999",
        }),
        makeServicoRow({
          id: "app-manual-1",
          proprietarioColuna: "APP",
          desc: "Pintura acrílica",
          qtd: 0,
          valorFinal: null,
          adicao: 2,
          logRegistro: "20/12/2026 | Fiscal | Serviço incluído no app | Adição: 2",
        }),
      ],
      areas,
      selosReferencia: selos,
    });
    expect(dedupPlan.duplicateRowsToDelete).toBe(1);
    expect(dedupPlan.tricotomiaCount).toBe(1);
    expect(dedupPlan.deleteIds).not.toContain("app-manual-1");
  });

  it("não exclui registros antigos quando o upsert falha durante a substituição Excel e reutiliza o ID no mesmo hash", async () => {
    const { syncVerifiedExcelRowsToSupabase } = await import("../services/excelBatchSync");
    const baseRow: ExcelParsedServicoRow = {
      sourceFile: "revisado.xlsx",
      sourceRow: 2,
      laudo: "100",
      dataVisita: "10/12/2026",
      titular: "Ana Clara",
      cpf: "11122233344",
      municipio: "RECIFE",
      nucleo: "Alto da bica - Passarinho",
      colunaG: "2 - Alto da bica - Passarinho",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica - Passarinho",
      setor: "1",
      quadra: "H",
      unidade: "6",
      seloConcatenado: "H6",
      lote: "2",
      itemNumero: "1.1",
      tipoServico: "FACHADA",
      codigoSinapi: "88489",
      servico: "Pintura acrílica",
      unidadeMedida: "m2",
      quantidade: 12,
      precoUnitario: 100,
      valorTotal: 1200,
      adicao: 0,
      supressao: 0,
      saldo: 12,
      valorFinal: 1200,
      logAlteracao: "",
      baseKey: "alto da bica passarinho|2|h6|fachada|pintura acrilica",
      fileOccurrenceIndex: 1,
      importHash: "alto da bica passarinho|2|h6|fachada|pintura acrilica|l:100|i:1.1|s:88489#1",
      duplicateStatus: "novo",
    };
    const oldExcel: ExistingServicoFingerprintSource = {
      id: "old-excel-1",
      legacy_row_number: null,
      localizacao_tratada: "Alto da bica - Passarinho",
      poligonal_tratada: "2",
      selo_concatenado: "H6",
      coluna_i: "H",
      coluna_j: "6",
      proprietario_coluna: "C",
      col_m_valor: "FACHADA",
      col_o_valor: "Pintura acrílica",
      col_p_titulo: "Unidade medida",
      col_p_valor: "m2",
      col_q_titulo: "Quantidade",
      col_q_valor: "10",
      laudo: "100",
      item_numero: "1.1",
      import_hash: baseRow.importHash,
    };

    const deletedIdsOnFail: string[] = [];
    const failingSupabase = {
      from: () => ({
        upsert: () => ({
          select: async () => ({ data: null, error: { message: "falha simulada de rede" } }),
        }),
        delete: () => ({
          in: async (_col: string, ids: string[]) => {
            deletedIdsOnFail.push(...ids);
            return { error: null };
          },
        }),
      }),
    };

    const failRes = await syncVerifiedExcelRowsToSupabase({
      supabase: failingSupabase as never,
      rows: [baseRow],
      responsavel: "Admin",
      replaceExistingExcelRowsForUploadedSeals: true,
      existingSourcesSnapshot: [oldExcel],
    });
    expect(failRes.failedChunks).toBe(1);
    expect(deletedIdsOnFail).toEqual([]);

    const deletedIdsOnSameHash: string[] = [];
    let upsertOptionsSeen: { onConflict?: string; ignoreDuplicates?: boolean } | undefined;
    let upsertIdSeen: unknown;
    const okSameHashSupabase = {
      from: () => ({
        upsert: (rows: Array<Record<string, unknown>>, opts: { onConflict?: string; ignoreDuplicates?: boolean }) => {
          upsertOptionsSeen = opts;
          upsertIdSeen = rows[0]?.id;
          return {
            select: async () => ({ data: rows.map((r) => ({ id: r.id })), error: null }),
          };
        },
        delete: () => ({
          in: async (_col: string, ids: string[]) => {
            deletedIdsOnSameHash.push(...ids);
            return { error: null };
          },
        }),
      }),
    };

    const okRes = await syncVerifiedExcelRowsToSupabase({
      supabase: okSameHashSupabase as never,
      rows: [baseRow],
      responsavel: "Admin",
      replaceExistingExcelRowsForUploadedSeals: true,
      existingSourcesSnapshot: [oldExcel],
    });
    expect(upsertOptionsSeen?.ignoreDuplicates).toBe(false);
    expect(upsertIdSeen).toBe("old-excel-1");
    expect(deletedIdsOnSameHash).toEqual([]);
    expect(okRes.insertedCount).toBe(1);
    expect(okRes.failedChunks).toBe(0);
  });

  it("usa a RPC transacional atômica excel_aplicar_lote_servicos, envia histórico de medições e faz rollback em conflito", async () => {
    const { syncVerifiedExcelRowsToSupabase } = await import("../services/excelBatchSync");
    const newRow: ExcelParsedServicoRow = {
      sourceFile: "revisado.xlsx",
      sourceRow: 2,
      laudo: "200",
      dataVisita: "12/12/2026",
      titular: "Ana Clara",
      cpf: "11122233344",
      municipio: "RECIFE",
      nucleo: "Alto da bica - Passarinho",
      colunaG: "2 - Alto da bica - Passarinho",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica - Passarinho",
      setor: "1",
      quadra: "H",
      unidade: "6",
      seloConcatenado: "H6",
      lote: "2",
      itemNumero: "1.1",
      tipoServico: "FACHADA",
      codigoSinapi: "88489",
      servico: "Pintura acrílica",
      unidadeMedida: "m2",
      quantidade: 12,
      precoUnitario: 100,
      valorTotal: 1200,
      adicao: 0,
      supressao: 0,
      saldo: 12,
      valorFinal: 1200,
      logAlteracao: "",
      baseKey: "alto da bica passarinho|2|h6|fachada|pintura acrilica",
      fileOccurrenceIndex: 1,
      importHash: "alto da bica passarinho|2|h6|fachada|pintura acrilica|l:200|i:1.1|s:88489#1",
      duplicateStatus: "novo",
    };

    const oldRowWithMeasurement: ExistingServicoFingerprintSource = {
      id: "old-meas-1",
      legacy_row_number: null,
      localizacao_tratada: "Alto da bica - Passarinho",
      poligonal_tratada: "2",
      selo_concatenado: "H6",
      coluna_i: "H",
      coluna_j: "6",
      proprietario_coluna: "C",
      col_m_valor: "FACHADA",
      col_o_valor: "Pintura acrílica",
      col_p_titulo: "Unidade medida",
      col_p_valor: "m2",
      col_q_titulo: "Quantidade",
      col_q_valor: "10",
      adicao: 3,
      supressao: 1,
      laudo: "200",
      item_numero: "1.1",
      codigo_sinapi: "88489",
      import_hash: "old-hash-different",
      version: 2,
    };

    let capturedRpcName = "";
    let capturedArgs: Record<string, unknown> | undefined;
    let fallbackFromCalled = false;

    const atomicSupabase = {
      rpc: async (fnName: string, args: Record<string, unknown>) => {
        capturedRpcName = fnName;
        capturedArgs = args;
        return {
          data: {
            ok: true,
            inserted_ids: ["server-kept-id"],
            upserted_rows: [{ id: "server-kept-id", import_hash: newRow.importHash }],
            deleted_ids: ["old-meas-1"],
            history_count: 1,
          },
          error: null,
        };
      },
      from: () => {
        fallbackFromCalled = true;
        throw new Error("Não deveria usar fallback quando a RPC funciona");
      },
    };

    const atomicRes = await syncVerifiedExcelRowsToSupabase({
      supabase: atomicSupabase as never,
      rows: [newRow],
      responsavel: "Jose Ricardo",
      replaceExistingExcelRowsForUploadedSeals: true,
      existingSourcesSnapshot: [oldRowWithMeasurement],
    });

    expect(capturedRpcName).toBe("excel_aplicar_lote_servicos");
    expect(fallbackFromCalled).toBe(false);
    expect(atomicRes.atomicTransactionUsed).toBe(true);
    expect(atomicRes.insertedCount).toBe(1);
    expect(atomicRes.replacedLegacyCount).toBe(1);
    expect(atomicRes.preservedMeasurementsCount).toBe(1);
    expect(atomicRes.historyRecordedCount).toBe(1);
    expect(Array.isArray(capturedArgs?.p_history_items)).toBe(true);
    const historyItems = capturedArgs?.p_history_items as Array<Record<string, unknown>>;
    expect(historyItems).toHaveLength(1);
    expect(historyItems[0].adicao_nova).toBe(3);
    expect(historyItems[0].supressao_nova).toBe(1);

    // Conflito de versão na RPC aborta sem cair no fallback parcial
    let conflictFallbackCalled = false;
    const conflictSupabase = {
      rpc: async () => ({
        data: null,
        error: { code: "40001", message: "Conflito de versão" },
      }),
      from: () => {
        conflictFallbackCalled = true;
        throw new Error("Não deve usar fallback em erro de conflito");
      },
    };

    const conflictRes = await syncVerifiedExcelRowsToSupabase({
      supabase: conflictSupabase as never,
      rows: [newRow],
      responsavel: "Jose Ricardo",
      replaceExistingExcelRowsForUploadedSeals: true,
      existingSourcesSnapshot: [oldRowWithMeasurement],
    });
    expect(conflictFallbackCalled).toBe(false);
    expect(conflictRes.atomicTransactionUsed).toBe(true);
    expect(conflictRes.failedChunks).toBe(1);
    expect(conflictRes.insertedCount).toBe(0);
    expect(conflictRes.errorMessage).toMatch(/revertida integralmente/i);

    // Quando a RPC ainda não foi instalada (PGRST202), cai no fallback seguro
    let fallbackUpsertUsed = false;
    const missingRpcSupabase = {
      rpc: async () => ({
        data: null,
        error: { code: "PGRST202", message: "Could not find the function excel_aplicar_lote_servicos" },
      }),
      from: () => ({
        upsert: (rows: Array<Record<string, unknown>>) => {
          fallbackUpsertUsed = true;
          return {
            select: async () => ({ data: rows.map((r) => ({ id: r.id })), error: null }),
          };
        },
        delete: () => ({
          or: () => ({
            select: async () => ({ data: [{ id: "old-meas-1" }], error: null }),
          }),
        }),
      }),
    };

    const fallbackRes = await syncVerifiedExcelRowsToSupabase({
      supabase: missingRpcSupabase as never,
      rows: [newRow],
      responsavel: "Jose Ricardo",
      replaceExistingExcelRowsForUploadedSeals: true,
      existingSourcesSnapshot: [oldRowWithMeasurement],
    });
    expect(fallbackUpsertUsed).toBe(true);
    expect(fallbackRes.insertedCount).toBe(1);
    expect(fallbackRes.failedChunks).toBe(0);
  });
});
