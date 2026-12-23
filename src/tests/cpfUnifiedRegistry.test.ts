import { describe, expect, it } from "vitest";
import type { AreaItem, MoradorCpfItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { buildCpfUnifiedRegistry } from "../utils/cpfUnifiedRegistry";
import {
  createBudgetAuditLookupIndex,
  findBudgetAuditPdfUrls,
  getBudgetAuditOwnerMatchStatus,
} from "../utils/budgetAuditOwners";
import { computeSelosOrcamentoResumo } from "../utils/executiveAnalytics";
import { matchPdfBatchToSelos } from "../utils/pdfBatchMatcher";

const areas: AreaItem[] = [
  { id: "area-primavera", nome: "Primavera", construtora: "Multiset" },
  { id: "area-primavera-2", nome: "Primavera 2", construtora: "Multiset" },
  { id: "area-curado", nome: "Curado V", construtora: "2MS" },
];

const selos: SeloItem[] = [
  {
    id: "selo-primavera-p3-a10",
    numero_selo: "A10",
    localizacao: "Primavera",
    poligonal: "3",
    data_inicio: "2026-01-01",
    data_fim: "2026-02-01",
    status: "finalizado",
    pendencia: "",
    laudo_pdf_url: "https://drive.google.com/file/d/pdf-etiene-errado/view",
  },
  {
    id: "selo-primavera2-p4-a10",
    numero_selo: "A10",
    localizacao: "Primavera 2",
    poligonal: "4",
    data_inicio: "2026-01-01",
    data_fim: "2026-02-01",
    status: "finalizado",
    pendencia: "",
  },
  {
    id: "selo-curado-p1-d2",
    numero_selo: "D2",
    localizacao: "Curado V",
    poligonal: "1",
    data_inicio: "2026-01-01",
    data_fim: "2026-02-01",
    status: "finalizado",
    pendencia: "",
  },
];

function makeServico(overrides: Partial<ServicoSeloItem>): ServicoSeloItem {
  return {
    id: overrides.id || "srv-1",
    rowNumber: overrides.rowNumber ?? 0,
    selo_id: overrides.selo_id ?? null,
    chaveConcatenada: overrides.chaveConcatenada ?? "",
    colunaG: overrides.colunaG ?? "",
    poligonalTratada: overrides.poligonalTratada ?? "1",
    localizacaoTratada: overrides.localizacaoTratada ?? "Curado V",
    proprietario: overrides.proprietario ?? "",
    proprietarioColuna: overrides.proprietarioColuna ?? "C",
    colunaI: overrides.colunaI ?? "D",
    colunaJ: overrides.colunaJ ?? "2",
    seloConcatenado: overrides.seloConcatenado ?? "D2",
    colM: overrides.colM ?? { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
    colO: overrides.colO ?? { coluna: "O", titulo: "Serviço", valor: "Pintura", valorFormatado: "Pintura" },
    colP: overrides.colP ?? { coluna: "P", titulo: "Unidade", valor: "M²", valorFormatado: "M²" },
    colQ: overrides.colQ ?? { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10" },
    colW: overrides.colW ?? { coluna: "W", titulo: "Valor final", valor: 1000, valorFormatado: "1.000,00" },
    valorFinal: overrides.valorFinal ?? 1000,
    precoUnitario: overrides.precoUnitario ?? 100,
    adicao: overrides.adicao ?? 0,
    adicaoTitulo: "Adição",
    supressao: overrides.supressao ?? 0,
    supressaoTitulo: "Supressão",
    dataRegistro: "22/12/2026",
    logRegistro: overrides.logRegistro ?? "",
    cruzadoComSelos: true,
    seloAbaSelos: overrides.seloAbaSelos ?? null,
  };
}

describe("Travas Primavera vs Primavera 2 e poligonal divergente no vínculo de PDF", () => {
  it("nunca vincula PDF de Primavera 02 (Pol. 4, Etiene) ao selo A10 de Primavera (Pol. 3, Maria Telma)", () => {
    const res = matchPdfBatchToSelos({
      selos,
      areas,
      files: [
        {
          id: "pdf-etiene",
          fileName: "QA_U10_LE_06808269475_Etiene_Barbosa_da_Silva.pdf",
          relativePath: "4 - PRIMAVERA 02/QA_U10_LE_06808269475_Etiene_Barbosa_da_Silva.pdf",
        },
      ],
    });

    expect(res[0].matchedSelo?.id).not.toBe("selo-primavera-p3-a10");
  });

  it("bloqueia URL antiga de PDF e sinaliza divergência quando CPF do PDF ≠ CPF do Excel", () => {
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-telma",
        selo_id: "selo-primavera-p3-a10",
        localizacaoTratada: "Primavera",
        poligonalTratada: "3",
        seloConcatenado: "A10",
        proprietario: "MARIA TELMA BARBOSA DO NASCIMENTO",
        logRegistro:
          "[20/12/2026] Jose Ricardo: Importado via Excel (QA_U10_LE_12345678926_Maria_Telma_Barbosa_do_Nascimento.xlsx)",
      }),
    ];
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-telma-bad-pdf",
        selo_id: "selo-primavera-p3-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "MARIA TELMA BARBOSA DO NASCIMENTO",
        cpf: "123.456.789-26",
        cpf_digits: "12345678926",
        chave_unica: "mor-telma",
        pdf_titulo: "QA_U10_LE_06808269475_Etiene_Barbosa_da_Silva.pdf",
        pdf_url: "https://drive.google.com/file/d/pdf-etiene-errado/view",
      },
    ];

    const resumo = computeSelosOrcamentoResumo({
      servicos,
      selos,
      areas,
      moradoresCpf,
    });
    const audit = resumo.todosAuditados[0];
    const idx = createBudgetAuditLookupIndex(servicos, selos, moradoresCpf);
    const urls = findBudgetAuditPdfUrls(audit, servicos, selos, moradoresCpf, idx);

    expect(urls).toEqual([]);
    expect(
      getBudgetAuditOwnerMatchStatus(moradoresCpf, ["MARIA TELMA BARBOSA DO NASCIMENTO"], {
        source: "cadastro",
        linkedPdfCpfDigits: "06808269475",
        serviceCpfDigits: ["12345678926"],
      }),
    ).toBe("Divergência CPF: PDF ≠ Excel");
  });
});

describe("buildCpfUnifiedRegistry — cadastro único por CPF (Excel + PDF + adição/supressão)", () => {
  it("cruza CPF do Excel e PDF, agrega adições/supressões manuais e bate com computeSelosOrcamentoResumo", () => {
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-g1",
        selo_id: "selo-curado-p1-d2",
        proprietario: "Gracilene Pereira de Lima",
        colO: { coluna: "O", titulo: "Serviço", valor: "Telhamento", valorFormatado: "Telhamento" },
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10" },
        precoUnitario: 100,
        colW: { coluna: "W", titulo: "Valor final", valor: 1000, valorFormatado: "1.000,00" },
        valorFinal: 1000,
        adicao: 2,
        supressao: 1,
        logRegistro:
          "[17/12/2026] Jose Ricardo: Importado via Excel (QD_U02_LE_07326966400_Gracilene_Pereira_de_Lima.xlsx) | Adição: 2 | Supressão: 1",
      }),
      // Duplicata exata da linha do Excel (mesma tricotomia): deve ser descartada
      makeServico({
        id: "srv-g1-dup",
        selo_id: "selo-curado-p1-d2",
        proprietario: "Gracilene Pereira de Lima",
        colO: { coluna: "O", titulo: "Serviço", valor: "Telhamento", valorFormatado: "Telhamento" },
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10" },
        precoUnitario: 100,
        colW: { coluna: "W", titulo: "Valor final", valor: 1000, valorFormatado: "1.000,00" },
        valorFinal: 1000,
        adicao: 0,
        supressao: 0,
        logRegistro:
          "[18/12/2026] Jose Ricardo: Importado via Excel (QD_U02_LE_07326966400_Gracilene_Pereira_de_Lima.xlsx)",
      }),
      // Adição manual feita pelo app (sem CPF no logRegistro): deve herdar o único CPF do selo D2
      makeServico({
        id: "srv-g-app",
        selo_id: "selo-curado-p1-d2",
        proprietario: "Gracilene Pereira de Lima",
        proprietarioColuna: "APP",
        colO: { coluna: "O", titulo: "Serviço", valor: "Serviço extra", valorFormatado: "Serviço extra" },
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "0", valorFormatado: "0" },
        precoUnitario: 50,
        colW: { coluna: "W", titulo: "Valor final", valor: 200, valorFormatado: "200,00" },
        valorFinal: 200,
        adicao: 4,
        supressao: 0,
        logRegistro: "[22/12/2026] App: Serviço incluído no app | Adição: 4 | Supressão: 0",
      }),
    ];

    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-gracilene",
        selo_id: "selo-curado-p1-d2",
        localizacao: "Curado V",
        poligonal: "1",
        numero_selo: "D2",
        proprietario: "Gracilene Pereira de Lima",
        cpf: "073.269.664-00",
        cpf_digits: "07326966400",
        chave_unica: "mor-gracilene",
        pdf_titulo: "QD_U02_LE_07326966400_Gracilene_Pereira_de_Lima.pdf",
        pdf_url: "https://drive.google.com/file/d/pdf-gracilene/view",
      },
    ];

    const registry = buildCpfUnifiedRegistry({ servicos, moradoresCpf, selos, areas });
    const rec = registry.byCpf.get("07326966400");
    expect(rec).toBeDefined();
    expect(rec?.origem).toBe("excel_pdf");
    expect(rec?.pdfMatchConfirmed).toBe(true);
    expect(rec?.conflitos).toEqual([]);
    expect(rec?.duplicatasIgnoradas).toBe(1);
    expect(rec?.qtdItensOriginais).toBe(1);
    expect(rec?.qtdItensAdicionadosApp).toBe(1);
    // Original: 1000 + Adição (2*100) - Supressão (1*100) = 1100; APP extra: 4*50 = 200 => Total: 1300
    expect(rec?.valorFinalTotal).toBe(1300);
    expect(rec?.valorAdicoesTotal).toBe(400);
    expect(rec?.valorSupressoesTotal).toBe(100);
    expect(registry.unlinkedServicesCount).toBe(0);

    const resumo = computeSelosOrcamentoResumo({ servicos, selos, areas, moradoresCpf });
    expect(resumo.todosAuditados[0].valorFinalTotal).toBe(rec?.valorFinalTotal);
  });

  it("não vincula serviço manual APP quando dois CPFs estão misturados no mesmo selo", () => {
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-a",
        selo_id: "selo-primavera-p3-a10",
        localizacaoTratada: "Primavera",
        poligonalTratada: "3",
        seloConcatenado: "A10",
        proprietario: "Pessoa A",
        logRegistro:
          "[20/12/2026] Admin: Importado via Excel (QA_U10_LE_11111111111_Pessoa_A.xlsx)",
      }),
      makeServico({
        id: "srv-b",
        selo_id: "selo-primavera-p3-a10",
        localizacaoTratada: "Primavera",
        poligonalTratada: "3",
        seloConcatenado: "A10",
        proprietario: "Pessoa B",
        colO: { coluna: "O", titulo: "Serviço", valor: "Outro serviço", valorFormatado: "Outro serviço" },
        logRegistro:
          "[20/12/2026] Admin: Importado via Excel (QA_U10_LE_22222222222_Pessoa_B.xlsx)",
      }),
      makeServico({
        id: "srv-app-ambig",
        selo_id: "selo-primavera-p3-a10",
        localizacaoTratada: "Primavera",
        poligonalTratada: "3",
        seloConcatenado: "A10",
        proprietarioColuna: "APP",
        colO: { coluna: "O", titulo: "Serviço", valor: "Extra", valorFormatado: "Extra" },
        colQ: { coluna: "Q", titulo: "Quantidade", valor: "0", valorFormatado: "0" },
        precoUnitario: 100,
        adicao: 1,
        logRegistro: "[22/12/2026] App: Serviço incluído no app | Adição: 1 | Supressão: 0",
      }),
    ];

    const registry = buildCpfUnifiedRegistry({ servicos, moradoresCpf: [], selos, areas });
    expect(registry.unlinkedServicesCount).toBe(1);
    expect(registry.byCpf.get("11111111111")?.conflitos).toContain("multiplos_cpfs_mesmo_selo");
    expect(registry.byCpf.get("22222222222")?.conflitos).toContain("multiplos_cpfs_mesmo_selo");
  });

  it("nunca marca PDF divergente como confirmado no cadastro único por CPF", () => {
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-telma",
        selo_id: "selo-primavera-p3-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "MARIA TELMA BARBOSA DO NASCIMENTO",
        cpf: "123.456.789-26",
        cpf_digits: "12345678926",
        chave_unica: "mor-telma",
        pdf_titulo: "QA_U10_LE_06808269475_Etiene_Barbosa_da_Silva.pdf",
        pdf_url: "https://drive.google.com/file/d/pdf-etiene/view",
      },
    ];

    const registry = buildCpfUnifiedRegistry({ servicos: [], moradoresCpf, selos, areas });
    const rec = registry.byCpf.get("12345678926");
    expect(rec?.pdfMatchConfirmed).toBe(false);
    expect(rec?.pdfUrl).toBe("");
    expect(rec?.conflitos).toContain("pdf_cpf_divergente");
    expect(registry.conflictsCount).toBe(1);
  });

  it("não gera falso conflito multiplos_selos_mesmo_cpf quando só falta poligonal no Excel ou o nome da área varia", () => {
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-ana",
        selo_id: null,
        localizacao: "Rua Avenca / Alto José do Pinho e Mangabeira",
        poligonal: "1",
        numero_selo: "E2",
        proprietario: "Ana Carolina",
        cpf: "154.219.354-00",
        cpf_digits: "15421935400",
        chave_unica: "mor-ana",
        pdf_titulo: "",
        pdf_url: "",
      },
    ];
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-ana",
        selo_id: null,
        localizacaoTratada: "Rua Avenca- Alto José Pinho",
        poligonalTratada: "",
        seloConcatenado: "E2",
        colunaI: "E",
        colunaJ: "2",
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QE_U02_LE_15421935400_Ana_Carolina.xlsx)",
      }),
    ];

    const registry = buildCpfUnifiedRegistry({ servicos, moradoresCpf, selos, areas });
    const rec = registry.byCpf.get("15421935400");
    expect(rec?.conflitos).not.toContain("multiplos_selos_mesmo_cpf");
    expect(rec?.sealOccurrences).toHaveLength(1);
    expect(rec?.sealOccurrences[0].sources).toEqual(expect.arrayContaining(["cadastro", "excel"]));
  });

  it("mantém conflito multiplos_selos_mesmo_cpf quando o CPF realmente aparece em duas áreas distintas (Primavera vs Primavera 2)", () => {
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-real-conflict",
        selo_id: "selo-primavera-p3-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "Pessoa Conflito",
        cpf: "717.507.114-00",
        cpf_digits: "71750711400",
        chave_unica: "mor-real-conflict",
      },
    ];
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-real-conflict",
        selo_id: "selo-primavera2-p4-a10",
        localizacaoTratada: "Primavera 2",
        poligonalTratada: "4",
        seloConcatenado: "A10",
        colunaI: "A",
        colunaJ: "10",
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QA_U10_LE_71750711400_Pessoa_Conflito.xlsx)",
      }),
    ];

    const registry = buildCpfUnifiedRegistry({ servicos, moradoresCpf, selos, areas });
    const rec = registry.byCpf.get("71750711400");
    expect(rec?.conflitos).toContain("multiplos_selos_mesmo_cpf");
    expect(rec?.sealOccurrences).toHaveLength(2);
  });
});

