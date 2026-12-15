// @vitest-environment node
import "fake-indexeddb/auto";
import { beforeEach, describe, expect, it } from "vitest";
import {
  createChecklistDb,
  db,
  toAreaRecord,
  toMoradorCpfRecord,
  toPoligonalRecord,
  toSeloRecord,
  toServicoSeloRecord,
} from "../db/dexieDb";
import {
  buildAutoSeededConflictScan,
  cleanupAutoSeededChecklistConflict,
  extractProtectedSeloIdsFromLogs,
  scanAutoSeededChecklistConflict,
} from "../services/checklistConflictRecovery";
import {
  ensureChecklistSelosExist,
  parseFlexibleDateToIso,
} from "../services/moradoresCpfSync";
import type { AreaItem, PoligonalItem, SeloItem } from "../types/checklist";
import {
  locationsAliasMatch,
  resolveCanonicalAreaName,
} from "../utils/excelServicosBatch";

describe("Alias de áreas, datas Excel e recuperação do conflito de selos auto-criados", () => {
  it("retorna contagem de PDFs zero sem seleção e bloqueia limpeza de proprietário de PDF", async () => {
    const selo: SeloItem = {
      id: "pdf-owner", numero_selo: "A1", localizacao: "Alto da Bica", poligonal: "1",
      data_inicio: "2026-12-14", data_fim: null, status: "em_andamento", pendencia: "",
      laudo_pdf_url: "https://example.com/document.pdf",
    };
    const scan = buildAutoSeededConflictScan({ source: "local", areas: [], poligonais: [],
      selos: [selo], visitorias: [], protectedSeloIds: new Set(), moradoresRefs: [], servicosRefs: [] });
    const empty = await cleanupAutoSeededChecklistConflict({ supabase: null, scan });
    expect(empty.relinkedPdfsCount).toBe(0);
    scan.groups = [{ key: "pdf", localizacao: selo.localizacao, construtora: "", areaIds: [],
      poligonais: ["1"], dataInicioDates: [selo.data_inicio], isSemConstrutora: false,
      canonicalAreaMatch: null, hasPoligonalOverlapWithOfficial: false, existingOfficialCount: 0,
      createdTodayDuplicateCount: 0, candidateSelos: [selo], selected: true }];
    const blocked = await cleanupAutoSeededChecklistConflict({ supabase: null, scan });
    expect(blocked.softDeletedSelosCount).toBe(0);
    expect(blocked.errors[0]).toContain("Limpeza bloqueada");
    expect(selo.laudo_pdf_url).toBe("https://example.com/document.pdf");
  });
  beforeEach(async () => {
    await db.areas.clear();
    await db.poligonais.clear();
    await db.selos.clear();
    await db.visitorias.clear();
    await db.moradores_cpf.clear();
    await db.servicos_selos.clear();
  });

  it("reconhece aliases de localização entre Excel e Checklist sem fundir áreas ou numerais distintos", () => {
    const known = [
      "Favela de plástico - Corrego Genipapo",
      "Rua Avenca- Alto José Pinho",
      "Ampliação Maes Atipicas /Roda de fogo",
      "Dois unidos I",
      "Dois Unidos II",
    ];

    expect(
      resolveCanonicalAreaName("Comunidade do Plástico / Córrego do Jenipapo", known),
    ).toBe("Favela de plástico - Corrego Genipapo");
    expect(
      resolveCanonicalAreaName("Rua Avenca / Alto José do Pinho e Mangabeira", known),
    ).toBe("Rua Avenca- Alto José Pinho");

    expect(
      locationsAliasMatch(
        "Comunidade do Plástico / Córrego do Jenipapo",
        "Favela de plástico - Corrego Genipapo",
      ),
    ).toBe(true);
    expect(
      locationsAliasMatch(
        "Rua Avenca / Alto José do Pinho e Mangabeira",
        "Rua Avenca- Alto José Pinho",
      ),
    ).toBe(true);

    // Nunca deve confundir "Dois Unidos 1" com "Dois Unidos II" nem misturar subáreas distintas de Roda de Fogo
    expect(resolveCanonicalAreaName("Dois Unidos 1", known)).toBe("Dois unidos I");
    expect(
      locationsAliasMatch("Dois Unidos 1", "Dois Unidos II"),
    ).toBe(false);
    expect(
      locationsAliasMatch(
        "Rua Itaú / Roda de Fogo",
        "Ampliação Maes Atipicas /Roda de fogo",
      ),
    ).toBe(false);
    expect(
      resolveCanonicalAreaName("Rua Itaú / Roda de Fogo", known),
    ).toBe("Rua Itaú / Roda de Fogo");
  });

  it("ensureChecklistSelosExist usa a data do Excel e reutiliza a área oficial equivalente", async () => {
    await db.areas.put(
      toAreaRecord({
        id: "area-favela-plastico",
        legacy_id: "leg-area-1",
        nome: "Favela de plástico - Corrego Genipapo",
        construtora: "Construtora A",
        link_localizacao: "",
      }),
    );
    await db.poligonais.put(
      toPoligonalRecord({
        id: "poly-favela-1",
        legacy_id: "leg-poly-1",
        area_id: "area-favela-plastico",
        localizacao: "Favela de plástico - Corrego Genipapo",
        poligonal: "1",
        qtd_selos_previstos: 55,
      }),
    );

    expect(parseFlexibleDateToIso("10/11/2026")).toBe("2026-11-10");
    expect(parseFlexibleDateToIso("2026-10-23")).toBe("2026-10-23");

    const res = await ensureChecklistSelosExist({
      supabase: null,
      items: [
        {
          localizacao: "Comunidade do Plástico / Córrego do Jenipapo",
          poligonal: "1",
          numero_selo: "A01",
          data_inicio: "10/11/2026",
        },
      ],
      skipMoradoresLink: true,
    });

    expect(res.createdSelosCount).toBe(1);
    const areasAfter = await db.areas.toArray();
    expect(areasAfter).toHaveLength(1);
    expect(areasAfter[0].construtora).toBe("Construtora A");

    const selosAfter = await db.selos.toArray();
    expect(selosAfter).toHaveLength(1);
    expect(selosAfter[0].area_id).toBe("area-favela-plastico");
    expect(selosAfter[0].localizacao).toBe("Favela de plástico - Corrego Genipapo");
    expect(selosAfter[0].data_inicio).toBe("2026-11-10");
  });

  it("detecta apenas selos auto-criados pelo Excel e protege campo, legado, PDF e finalizados", () => {
    const areas: AreaItem[] = [
      {
        id: "area-primavera",
        legacy_id: "leg-a1",
        nome: "Primavera",
        construtora: "CONSTRUTORA X",
      },
      {
        id: "area-sem-1",
        legacy_id: null,
        nome: "Comunidade do Plástico / Córrego do Jenipapo",
        construtora: "Sem construtora",
      },
    ];
    const poligonais: PoligonalItem[] = [
      {
        id: "poly-prim-3",
        legacy_id: "leg-p3",
        area_id: "area-primavera",
        localizacao: "Primavera",
        poligonal: "Pol. 3",
        qtd_selos_previstos: 40,
      },
      {
        id: "poly-prim-4-excel",
        legacy_id: null,
        area_id: "area-primavera",
        localizacao: "Primavera",
        poligonal: "Pol. 4",
        qtd_selos_previstos: null,
      },
    ];

    const protectedSeloIds = extractProtectedSeloIdsFromLogs([
      {
        op_type: "criar_selo",
        entity_id: "selo-campo-hoje",
        request_payload: { numero_selo: "C09" },
        response_payload: { ok: true },
      },
    ]);

    const selos: SeloItem[] = [
      {
        id: "selo-legacy-antigo",
        legacy_id: "leg-s1",
        area_id: "area-primavera",
        numero_selo: "A01",
        localizacao: "Primavera",
        poligonal: "Pol. 3",
        data_inicio: "2026-10-23",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
      {
        id: "selo-finalizado-hoje",
        legacy_id: null,
        area_id: "area-primavera",
        numero_selo: "E02",
        localizacao: "Primavera",
        poligonal: "Pol. 3",
        data_inicio: "2026-12-14",
        data_fim: "2026-12-14",
        status: "finalizado",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
      {
        id: "selo-campo-hoje",
        legacy_id: null,
        area_id: "area-primavera",
        numero_selo: "C09",
        localizacao: "Primavera",
        poligonal: "Pol. 3",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
      {
        id: "selo-com-pdf-hoje",
        legacy_id: null,
        area_id: "area-primavera",
        numero_selo: "C10",
        localizacao: "Primavera",
        poligonal: "Pol. 3",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: "https://drive.google.com/file/d/abc/view",
        deleted_at: null,
      },
      {
        id: "selo-excel-dup-prim",
        legacy_id: null,
        area_id: "area-primavera",
        numero_selo: "A1",
        localizacao: "Primavera",
        poligonal: "Pol. 4",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
      {
        id: "selo-excel-sem-construtora",
        legacy_id: null,
        area_id: "area-sem-1",
        numero_selo: "A1",
        localizacao: "Comunidade do Plástico / Córrego do Jenipapo",
        poligonal: "1",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
    ];

    const scan = buildAutoSeededConflictScan({
      source: "local",
      areas,
      poligonais,
      selos,
      visitorias: [],
      protectedSeloIds,
      moradoresRefs: [],
      servicosRefs: [],
      todayIso: "2026-12-14",
    });

    expect(scan.selectedTargetDates).toEqual(["2026-12-14"]);
    expect(scan.totalCandidates).toBe(2);
    expect(scan.semConstrutoraAreasCount).toBe(1);
    expect(scan.protectedByFieldLogCount).toBe(2);

    const candidateIds = scan.groups.flatMap((g) => g.candidateSelos.map((s) => s.id));
    expect(candidateIds).toContain("selo-excel-dup-prim");
    expect(candidateIds).toContain("selo-excel-sem-construtora");
    expect(candidateIds).not.toContain("selo-legacy-antigo");
    expect(candidateIds).not.toContain("selo-finalizado-hoje");
    expect(candidateIds).not.toContain("selo-campo-hoje");
    expect(candidateIds).not.toContain("selo-com-pdf-hoje");

    const primGroup = scan.groups.find((g) => g.localizacao === "Primavera");
    expect(primGroup?.hasPoligonalOverlapWithOfficial).toBe(true);
  });

  it("limpa selos indevidos e áreas/poligonais órfãs preservando e revinculando CPFs e serviços", async () => {
    const testDb = createChecklistDb("test-conflict-recovery-db");
    await testDb.areas.bulkPut([
      toAreaRecord({
        id: "area-oficial-plastico",
        legacy_id: "leg-plastico",
        nome: "Favela de plástico - Corrego Genipapo",
        construtora: "CONSTRUTORA X",
      }),
      toAreaRecord({
        id: "area-orphan-sem",
        legacy_id: null,
        nome: "Comunidade do Plástico / Córrego do Jenipapo",
        construtora: "Sem construtora",
      }),
      toAreaRecord({
        id: "area-orphan-itau",
        legacy_id: null,
        nome: "Rua Itaú / Roda de Fogo",
        construtora: "Sem construtora",
      }),
    ]);

    await testDb.poligonais.bulkPut([
      toPoligonalRecord({
        id: "poly-oficial-plastico",
        legacy_id: "leg-poly-p",
        area_id: "area-oficial-plastico",
        localizacao: "Favela de plástico - Corrego Genipapo",
        poligonal: "1",
        qtd_selos_previstos: 50,
      }),
      toPoligonalRecord({
        id: "poly-orphan-plastico",
        legacy_id: null,
        area_id: "area-orphan-sem",
        localizacao: "Comunidade do Plástico / Córrego do Jenipapo",
        poligonal: "1",
        qtd_selos_previstos: null,
      }),
      toPoligonalRecord({
        id: "poly-orphan-itau",
        legacy_id: null,
        area_id: "area-orphan-itau",
        localizacao: "Rua Itaú / Roda de Fogo",
        poligonal: "1",
        qtd_selos_previstos: null,
      }),
    ]);

    await testDb.selos.bulkPut([
      toSeloRecord({
        id: "selo-oficial-a01",
        legacy_id: "leg-selo-a01",
        area_id: "area-oficial-plastico",
        numero_selo: "A01",
        localizacao: "Favela de plástico - Corrego Genipapo",
        poligonal: "1",
        data_inicio: "2026-10-23",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
      toSeloRecord({
        id: "selo-excel-plastico-a1",
        legacy_id: null,
        area_id: "area-orphan-sem",
        numero_selo: "A1",
        localizacao: "Comunidade do Plástico / Córrego do Jenipapo",
        poligonal: "1",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
      toSeloRecord({
        id: "selo-excel-itau-a1",
        legacy_id: null,
        area_id: "area-orphan-itau",
        numero_selo: "A1",
        localizacao: "Rua Itaú / Roda de Fogo",
        poligonal: "1",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
    ]);

    await testDb.moradores_cpf.bulkPut([
      toMoradorCpfRecord({
        id: "cpf-plastico",
        selo_id: "selo-excel-plastico-a1",
        localizacao: "Comunidade do Plástico / Córrego do Jenipapo",
        poligonal: "1",
        numero_selo: "A1",
        proprietario: "Maria Silva",
        cpf: "111.222.333-44",
        cpf_digits: "11122233344",
        chave_unica: "comunidade do plastico::1::A1",
      }),
      toMoradorCpfRecord({
        id: "cpf-itau",
        selo_id: "selo-excel-itau-a1",
        localizacao: "Rua Itaú / Roda de Fogo",
        poligonal: "1",
        numero_selo: "A1",
        proprietario: "João Souza",
        cpf: "555.666.777-88",
        cpf_digits: "55566677788",
        chave_unica: "rua itau::1::A1",
      }),
    ]);

    await testDb.servicos_selos.bulkPut([
      toServicoSeloRecord({
        id: "serv-plastico",
        selo_id: "selo-excel-plastico-a1",
        rowNumber: 0,
        localizacaoTratada: "Comunidade do Plástico / Córrego do Jenipapo",
        poligonalTratada: "1",
        colunaI: "A",
        colunaJ: "1",
        seloConcatenado: "A1",
        chaveConcatenada: "plastico::1::A1",
        colM: { coluna: "M", titulo: "M", valor: 10, valorFormatado: "10" },
        colO: { coluna: "O", titulo: "O", valor: 100, valorFormatado: "R$ 100,00" },
        colP: { coluna: "P", titulo: "P", valor: "", valorFormatado: "" },
        colQ: { coluna: "Q", titulo: "Q", valor: "", valorFormatado: "" },
        adicao: null,
        adicaoTitulo: "",
        supressao: null,
        supressaoTitulo: "",
        dataRegistro: "14/12/2026",
        logRegistro: "Importado Excel",
      }),
    ]);

    const scan = await scanAutoSeededChecklistConflict({
      supabase: null,
      todayIso: "2026-12-14",
      targetDb: testDb,
    });
    expect(scan.totalCandidates).toBe(2);
    expect(scan.semConstrutoraAreasCount).toBe(2);

    const cleanup = await cleanupAutoSeededChecklistConflict({
      supabase: null,
      scan,
      targetDb: testDb,
    });

    expect(cleanup.softDeletedSelosCount).toBe(2);
    expect(cleanup.relinkedMoradoresCount).toBe(1);
    expect(cleanup.unlinkedMoradoresCount).toBe(1);
    expect(cleanup.relinkedServicosCount).toBe(1);
    expect(cleanup.deletedPoligonaisCount).toBe(2);
    expect(cleanup.deletedAreasCount).toBe(2);
    expect(cleanup.errors).toEqual([]);

    // Verifica que selo oficial, CPFs e serviços foram preservados
    const selosLeft = await testDb.selos.toArray();
    expect(selosLeft.map((s) => s.id)).toEqual(["selo-oficial-a01"]);

    const areasLeft = await testDb.areas.toArray();
    expect(areasLeft.map((a) => a.id)).toEqual(["area-oficial-plastico"]);

    const polysLeft = await testDb.poligonais.toArray();
    expect(polysLeft.map((p) => p.id)).toEqual(["poly-oficial-plastico"]);

    const cpfsLeft = await testDb.moradores_cpf.toArray();
    expect(cpfsLeft).toHaveLength(2);
    expect(cpfsLeft.find((c) => c.id === "cpf-plastico")?.selo_id).toBe("selo-oficial-a01");
    expect(cpfsLeft.find((c) => c.id === "cpf-itau")?.selo_id).toBeNull();

    const servicosLeft = await testDb.servicos_selos.toArray();
    expect(servicosLeft).toHaveLength(1);
    expect(servicosLeft[0].selo_id).toBe("selo-oficial-a01");

    await testDb.delete();
  });
});
