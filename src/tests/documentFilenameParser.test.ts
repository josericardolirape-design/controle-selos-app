import { describe, expect, it } from "vitest";
import {
  extractDocumentFilenameMetadataFromLog,
  parseDocumentFilenameMetadata,
} from "../utils/documentFilenameParser";
import { parseServicosRowsFromMatrix } from "../utils/excelServicosBatch";
import {
  extractBudgetAuditLogOwners,
  findBudgetAuditPdfUrls,
  matchBudgetAuditOwners,
} from "../utils/budgetAuditOwners";
import type { MoradorCpfItem, SeloItem } from "../types/checklist";
import type { SeloOrcamentoAuditado } from "../utils/executiveAnalytics";

describe("documentFilenameParser", () => {
  it("parses QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx using underscores", () => {
    const meta = parseDocumentFilenameMetadata(
      "QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx",
    );
    expect(meta).toEqual({
      fileName: "QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx",
      quadra: "H",
      unidade: "8",
      selo: "H8",
      tipoDocumento: "LE",
      cpfDigits: "41686772491",
      cpfFormatted: "416.867.724-91",
      proprietario: "Rejane da Silva Lima",
    });
  });

  it("parses hyphen-separated filenames and ignores extra Drive prefixes/suffixes", () => {
    const meta = parseDocumentFilenameMetadata(
      "Cópia de H8 - Poligonal 2 - QH-U08-LE-41686772491-Rejane-da-Silva-Lima (01).xlsx",
    );
    expect(meta).toMatchObject({
      quadra: "H",
      unidade: "8",
      selo: "H8",
      cpfDigits: "41686772491",
      cpfFormatted: "416.867.724-91",
      proprietario: "Rejane da Silva Lima",
    });
  });

  it("recovers CPF, owner, and seal metadata from legacy Excel logRegistro entries", () => {
    const meta = extractDocumentFilenameMetadataFromLog(
      "[14/12/2026] Jose Ricardo: Importado via Excel (QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx)",
    );
    expect(meta).toMatchObject({
      selo: "H8",
      cpfDigits: "41686772491",
      cpfFormatted: "416.867.724-91",
      proprietario: "Rejane da Silva Lima",
    });
  });
});

describe("parseServicosRowsFromMatrix filename fallback", () => {
  it("fills missing titular, CPF, quadra, unidade, and selo from the Excel filename", () => {
    const matrix = [
      [
        "Laudo",
        "Data",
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
        "Tipo",
        "SINAPI",
        "Serviço",
        "Unidade Medida",
        "Quantidade",
        "Preço Unitário",
        "Valor Total",
      ],
      [
        "L01",
        "2026-12-10",
        "",
        "",
        "Recife",
        "Passarinho",
        "Alto da bica - Poligonal 2",
        "S1",
        "",
        "",
        "01",
        "1.1",
        "FACHADA",
        "88489",
        "PINTURA LÁTEX ACRÍLICA",
        "M2",
        10,
        25,
        250,
      ],
    ];

    const rows = parseServicosRowsFromMatrix(
      matrix,
      "QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx",
      ["Alto da bica - Passarinho"],
    );

    expect(rows).toHaveLength(1);
    expect(rows[0].titular).toBe("Rejane da Silva Lima");
    expect(rows[0].cpf).toBe("416.867.724-91");
    expect(rows[0].quadra).toBe("H");
    expect(rows[0].unidade).toBe("8");
    expect(rows[0].seloConcatenado).toBe("H8");
  });

  it("preserves explicit valid cell values over filename fallback", () => {
    const matrix = [
      ["Titular", "CPF", "Poligonal", "Quadra", "Unidade", "Serviço", "Quantidade", "Valor Total"],
      ["Maria Oliveira", "529.982.247-25", "Alto da bica - Poligonal 2", "E", "3", "REBOCO", 5, 500],
    ];

    const rows = parseServicosRowsFromMatrix(
      matrix,
      "QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx",
    );

    expect(rows).toHaveLength(1);
    expect(rows[0].titular).toBe("Maria Oliveira");
    expect(rows[0].cpf).toBe("529.982.247-25");
    expect(rows[0].seloConcatenado).toBe("E3");
  });
});

describe("budgetAuditOwners alias matching and log recovery", () => {
  const audit: SeloOrcamentoAuditado = {
    key: "alto da bica - passarinho::2::h8",
    numeroSelo: "H8",
    localizacao: "Alto da bica - Passarinho",
    poligonal: "Poligonal 2",
    construtora: "Elite",
    proprietario: "Rejane da Silva Lima",
    status: "em_andamento",
    valorFinalTotal: 17000,
    teto: 16200,
    excedente: 800,
    percentualTeto: 104.9,
    isAcima: true,
    qtdItens: 1,
    servicoIds: ["srv-1"],
  };

  it("matches owners and PDFs across canonical location aliases and stale selo_id links", () => {
    const seals: SeloItem[] = [
      {
        id: "seal-active",
        numero_selo: "H8",
        localizacao: "Alto da bica",
        poligonal: "2",
        data_inicio: "2026-01-01",
        data_fim: "2026-02-01",
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: "https://drive.google.com/file/d/pdf-h8/view",
      },
    ];
    const owners: MoradorCpfItem[] = [
      {
        id: "owner-stale-link",
        selo_id: "seal-removed-old",
        localizacao: "Alto da bica",
        poligonal: "2",
        numero_selo: "H08",
        proprietario: "Rejane da Silva Lima",
        cpf: "416.867.724-91",
        cpf_digits: "41686772491",
        chave_unica: "owner-stale-link",
        pdf_url: "https://drive.google.com/file/d/pdf-owner-h8/view",
      },
      {
        id: "owner-other-area",
        localizacao: "Primavera",
        poligonal: "2",
        numero_selo: "H8",
        proprietario: "Outra Pessoa",
        cpf: "111.222.333-44",
        cpf_digits: "11122233344",
        chave_unica: "owner-other-area",
      },
    ];
    const services = [{ id: "srv-1", selo_id: "" }];

    const matched = matchBudgetAuditOwners(audit, services, seals, owners);
    expect(matched.map((o) => o.id)).toEqual(["owner-stale-link"]);

    const pdfUrls = findBudgetAuditPdfUrls(audit, services, seals, owners);
    expect(pdfUrls).toEqual([
      "https://drive.google.com/file/d/pdf-owner-h8/view",
      "https://drive.google.com/file/d/pdf-h8/view",
    ]);
  });

  it("extracts fallback owner and CPF from service logRegistro when moradores_cpf is empty", () => {
    const recovered = extractBudgetAuditLogOwners([
      {
        logRegistro:
          "[18/12/2026] Jose Ricardo: Importado via Excel (QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx)",
      },
    ]);
    expect(recovered).toEqual([
      {
        cpfDigits: "41686772491",
        cpfFormatted: "416.867.724-91",
        proprietario: "Rejane da Silva Lima",
        fileName: "QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx",
      },
    ]);
  });
});
