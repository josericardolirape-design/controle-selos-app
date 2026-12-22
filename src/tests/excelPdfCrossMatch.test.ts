// @vitest-environment node
import { describe, expect, it } from "vitest";
import { buildMoradoresCpfFromExcelRows } from "../services/moradoresCpfSync";
import type { MoradorCpfItem, SeloItem } from "../types/checklist";
import {
  parseServicosRowsFromMatrix,
  resolveCanonicalAreaName,
} from "../utils/excelServicosBatch";
import { matchPdfBatchToSelos } from "../utils/pdfBatchMatcher";

function makeSelo(
  id: string,
  numero_selo: string,
  localizacao: string,
  poligonal: string,
): SeloItem {
  return {
    id,
    area_id: `area-${id}`,
    numero_selo,
    localizacao,
    poligonal,
    data_inicio: "2026-10-01",
    data_fim: null,
    status: "em_andamento",
    pendencia: "",
    laudo_pdf_url: null,
    deleted_at: null,
  };
}

describe("Normalização de áreas romanas, coluna Selo combinada e vínculo moradores_cpf", () => {
  it("normaliza equivalência romana/numérica em resolveCanonicalAreaName sem confundir números distintos", () => {
    const known = ["Dois unidos I", "Dois Unidos II", "Vila Arraes"];
    expect(resolveCanonicalAreaName("Dois Unidos 1", known)).toBe("Dois unidos I");
    expect(resolveCanonicalAreaName("2 — Dois Unidos 1", known)).toBe("Dois unidos I");
    expect(resolveCanonicalAreaName("Dois Unidos 2", known)).toBe("Dois Unidos II");
  });

  it("lê coluna combinada 'Selo' quando Quadra e Unidade não existem separadas e 'Descrição'", () => {
    const matrix = [
      ["Laudo", "Titular", "CPF", "Núcleo", "Poligonal", "Selo", "Descrição", "Quantidade"],
      ["9206", "Ednete Pedrosa da Silva", "096.414.074-81", "Dois Unidos 1", "1", "A01", "Reboco", "10"],
    ];

    const rows = parseServicosRowsFromMatrix(matrix, "planilha.xlsx", ["Dois unidos I", "Vila Arraes"]);
    expect(rows).toHaveLength(1);
    expect(rows[0].seloConcatenado).toBe("A01");
    expect(rows[0].localizacaoTratada).toBe("Dois unidos I");
    expect(rows[0].servico).toBe("Reboco");
  });

  it("gera moradores_cpf vinculando selo_id mesmo quando o Excel usa numeral arábico e o Checklist usa romano", () => {
    const selos = [
      makeSelo("selo-du1-a01", "A01", "Dois unidos I", "1"),
      makeSelo("selo-va-a01", "A01", "Vila Arraes", "2"),
    ];
    const matrix = [
      ["Laudo", "Data visita", "Titular", "CPF", "Município", "Núcleo", "Poligonal", "Setor", "Quadra", "Unidade", "Lote", "Item", "Tipo de serviço", "Código SINAPI", "Serviço", "Unidade medida", "Quantidade"],
      ["9206", "01/12/2026", "Ednete Pedrosa da Silva", "096.414.074-81", "RECIFE", "Dois Unidos 1", "Poligonal 1", "1", "A", "01", "10", "1", "FACHADA", "123", "Pintura", "m2", "12"],
    ];

    const rows = parseServicosRowsFromMatrix(matrix, "dois_unidos.xlsx", selos.map((s) => s.localizacao));
    const moradores = buildMoradoresCpfFromExcelRows(rows, selos, "excel", selos.map((s) => s.localizacao));

    expect(moradores).toHaveLength(1);
    expect(moradores[0].selo_id).toBe("selo-du1-a01");
    expect(moradores[0].cpf_digits).toBe("09641407481");
    expect(moradores[0].numero_selo).toBe("A01");
  });
});

describe("Desambiguação de PDFs repetidos por CPF único (moradores_cpf)", () => {
  const selos = [
    makeSelo("selo-du1-a01", "A01", "Dois unidos I", "1"),
    makeSelo("selo-va-a01", "A01", "Vila Arraes", "2"),
  ];

  const pdfFiles = [
    {
      id: "pdf-ednete",
      fileName: "QA_U01_LE_09641407481_Ednete_Pedrosa_da_Silva.pdf",
    },
  ];

  it("permanece ambíguo quando o selo não possui titular/CPF indexado", () => {
    const result = matchPdfBatchToSelos({
      files: pdfFiles,
      selos,
      servicos: [],
      moradoresCpf: [],
    });

    expect(result).toHaveLength(1);
    expect(result[0].status).toBe("ambiguous");
    expect(result[0].candidates.map((c) => c.selo.id)).toEqual(["selo-du1-a01", "selo-va-a01"]);
  });

  it("vincula 100% automático pelo CPF único assim que moradores_cpf indexa o titular da planilha", () => {
    const moradores: MoradorCpfItem[] = [
      {
        id: "m-1",
        selo_id: null,
        localizacao: "Dois Unidos 1",
        poligonal: "1",
        numero_selo: "A01",
        proprietario: "Ednete Pedrosa da Silva",
        cpf: "096.414.074-81",
        cpf_digits: "09641407481",
        chave_unica: "dois unidos 1::1::a01",
        origem: "excel",
      },
    ];

    const result = matchPdfBatchToSelos({
      files: pdfFiles,
      selos,
      servicos: [],
      moradoresCpf: moradores,
    });

    expect(result).toHaveLength(1);
    expect(result[0].status).toBe("matched");
    expect(result[0].isAutoMatch100).toBe(true);
    expect(result[0].matchedSelo?.id).toBe("selo-du1-a01");
    expect(result[0].matchedCpf).toBe("096.414.074-81");
  });

  it("bloqueia falso positivo entre homônimas parciais com prenome composto diferente (Maria do Carmo da Penha != Maria do Carmo Alves Adriano)", () => {
    const e01 = makeSelo("selo-mus-e01", "E01", "Mustardinha", "1");
    const moradores: MoradorCpfItem[] = [
      {
        id: "m-e01",
        selo_id: e01.id,
        localizacao: "Mustardinha",
        poligonal: "1",
        numero_selo: "E01",
        proprietario: "Maria do Carmo Alves Adriano",
        cpf: "",
        cpf_digits: "",
        chave_unica: "mustardinha::1::e01",
        origem: "excel",
      },
    ];

    const result = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-penha",
          fileName: "QA_U02_LE_83549137400_Maria_do_Carmo_da_Penha.pdf",
        },
      ],
      selos: [e01],
      servicos: [],
      moradoresCpf: moradores,
    });

    expect(result).toHaveLength(1);
    expect(result[0].status).toBe("unmatched");
    expect(result[0].matchedSelo).toBeNull();
  });
});

describe("Apps Script v2.15 e diagnóstico real de gravação e RNL2 no Google Drive", () => {
  it("gera código JS sintaticamente válido na versão 2.15 com rotas de Drive e leitura direta RNL2", async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../data/optimizedAppsScript");
    expect(() => new Function(OPTIMIZED_APPS_SCRIPT_CODE)).not.toThrow();
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("2.15-supabase-local-sync");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("supportsTestDrive: true");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("supportsRnl2Drive: true");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("/api/selos/test-drive");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("/api/rnl2/list-files");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("/api/rnl2/read-file");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("function autorizarDrive()");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("rootFolder.createFolder");
    expect(OPTIMIZED_APPS_SCRIPT_CODE).toContain("rootFolder.createFile");
  });

  it("não sobrescreve a coluna 'Data visita' ao resolver colunas de escrita em serviços selos", async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../data/optimizedAppsScript");
    const factory = new Function(
      `${OPTIMIZED_APPS_SCRIPT_CODE}; return { resolveServicosSelosColumns_ };`,
    ) as () => {
      resolveServicosSelosColumns_: (headers: string[]) => {
        adicaoIdx: number;
        supressaoIdx: number;
        dataIdx: number;
        logIdx: number;
      };
    };
    const { resolveServicosSelosColumns_ } = factory();

    const headersSemDataRegistro = [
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
      "Adição ",
      "Supressão",
      "Saldo ",
      "Valor final ",
      "Log alteração",
    ];
    const cols = resolveServicosSelosColumns_(headersSemDataRegistro);
    expect(cols.dataIdx).toBe(-1);
    expect(cols.adicaoIdx).toBe(19);
    expect(cols.supressaoIdx).toBe(20);
    expect(cols.logIdx).toBe(23);

    const headersComDataRegistro = [...headersSemDataRegistro, "Data registro"];
    const colsComRegistro = resolveServicosSelosColumns_(headersComDataRegistro);
    expect(colsComRegistro.dataIdx).toBe(24);
  });

  it("não retorna falso positivo quando a implantação (ex.: 2.13) responde apenas leitura em list-pdfs sem /api/selos/test-drive", async () => {
    const { testGasDriveAccess } = await import("../services/checklistClient");
    const originalFetch = globalThis.fetch;
    globalThis.fetch = (async (_url: unknown, init?: RequestInit) => {
      const parsedBody = JSON.parse(String(init?.body || "{}"));
      if (parsedBody.route === "/api/selos/test-drive") {
        return new Response(
          JSON.stringify({
            ok: false,
            error: { message: "Rota não encontrada", code: "route_not_found" },
          }),
          { status: 200, headers: { "Content-Type": "application/json" } },
        );
      }
      return new Response(
        JSON.stringify({
          ok: true,
          folderFound: false,
          folderName: "Checklist de Obras - Laudos PDF",
          folderUrl: null,
          files: [],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } },
      );
    }) as typeof fetch;

    try {
      const res = await testGasDriveAccess(
        "https://script.google.com/macros/s/AKfycbzTest/exec",
        true,
      );
      expect(res.ok).toBe(false);
      expect(res.readOnlyVerified).toBe(true);
      expect(res.needsScriptUpdate).toBe(true);
      expect(res.needsDriveAuth).toBe(true);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });
});
