import { describe, expect, it } from "vitest";
import type { AreaItem, MoradorCpfItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { buildCpfUnifiedAuditPlan } from "../utils/cpfUnifiedAuditRepair";

const areas: AreaItem[] = [
  { id: "area-p1", nome: "Primavera", construtora: "Multiset" },
  { id: "area-p2", nome: "Primavera 2", construtora: "Multiset" },
];

const selos: SeloItem[] = [
  {
    id: "selo-p1-a10",
    numero_selo: "A10",
    localizacao: "Primavera",
    poligonal: "3",
    data_inicio: "2026-01-01",
    data_fim: "2026-02-01",
    status: "finalizado",
    pendencia: "",
    laudo_pdf_url: "https://drive.google.com/file/d/pdf-etiene/view",
  },
  {
    id: "selo-p2-a10",
    numero_selo: "A10",
    localizacao: "Primavera 2",
    poligonal: "4",
    data_inicio: "2026-01-01",
    data_fim: "2026-02-01",
    status: "finalizado",
    pendencia: "",
    laudo_pdf_url: "",
  },
];

function makeServico(overrides: Partial<ServicoSeloItem>): ServicoSeloItem {
  return {
    id: overrides.id || "srv-1",
    rowNumber: overrides.rowNumber ?? 0,
    selo_id: overrides.selo_id ?? null,
    chaveConcatenada: "",
    colunaG: "",
    poligonalTratada: overrides.poligonalTratada ?? "3",
    localizacaoTratada: overrides.localizacaoTratada ?? "Primavera",
    proprietario: overrides.proprietario ?? "",
    proprietarioColuna: "C",
    colunaI: "A",
    colunaJ: "10",
    seloConcatenado: overrides.seloConcatenado ?? "A10",
    colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
    colO: { coluna: "O", titulo: "Serviço", valor: "Pintura", valorFormatado: "Pintura" },
    colP: { coluna: "P", titulo: "Unidade", valor: "M²", valorFormatado: "M²" },
    colQ: { coluna: "Q", titulo: "Quantidade", valor: "10", valorFormatado: "10" },
    colW: overrides.colW ?? { coluna: "W", titulo: "Valor final", valor: 1000, valorFormatado: "1.000,00" },
    valorFinal: "valorFinal" in overrides ? overrides.valorFinal : 1000,
    precoUnitario: 100,
    adicao: 0,
    adicaoTitulo: "Adição",
    supressao: 0,
    supressaoTitulo: "Supressão",
    dataRegistro: "22/12/2026",
    logRegistro: overrides.logRegistro ?? "",
    cruzadoComSelos: true,
    seloAbaSelos: null,
  };
}

describe("buildCpfUnifiedAuditPlan — auditoria única CPF (Excel + PDF)", () => {
  it("desvincula PDF com CPF errado, transfere para o CPF correto, limpa selo e religa serviço", () => {
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-telma",
        selo_id: "selo-p1-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "MARIA TELMA BARBOSA DO NASCIMENTO",
        cpf: "123.456.789-26",
        cpf_digits: "12345678926",
        chave_unica: "chave-telma",
        pdf_titulo: "QA_U10_LE_06808269475_Etiene_Barbosa_da_Silva.pdf",
        pdf_titulo_base: "QA_U10_LE_06808269475_Etiene_Barbosa_da_Silva.pdf",
        pdf_url: "https://drive.google.com/file/d/pdf-etiene/view",
      },
      {
        id: "mor-etiene",
        selo_id: null,
        localizacao: "Primavera 2",
        poligonal: "4",
        numero_selo: "A10",
        proprietario: "ETIENE BARBOSA DA SILVA",
        cpf: "068.082.694-75",
        cpf_digits: "06808269475",
        chave_unica: "chave-etiene",
        pdf_titulo: "",
        pdf_url: "",
      },
    ];

    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-telma",
        selo_id: null,
        localizacaoTratada: "Primavera",
        poligonalTratada: "3",
        seloConcatenado: "A10",
        proprietario: "MARIA TELMA BARBOSA DO NASCIMENTO",
        logRegistro:
          "[20/12/2026] Admin: Importado via Excel (QA_U10_LE_12345678926_Maria_Telma_Barbosa_do_Nascimento.xlsx)",
      }),
    ];

    const plan = buildCpfUnifiedAuditPlan({ servicos, moradoresCpf, selos, areas });

    expect(plan.totalPdfsDesvinculados).toBe(1);
    expect(plan.totalPdfsRevinculados).toBe(1);
    expect(plan.totalCadastrosReligados).toBe(1);
    expect(plan.totalServicosReligados).toBe(1);
    expect(plan.totalSelosPdfLimpos).toBe(1);

    const updatedTelma = plan.moradoresToUpdate.find((m) => m.id === "mor-telma");
    expect(updatedTelma?.pdf_url).toBe("");
    expect(updatedTelma?.pdf_titulo).toBe("");

    const updatedEtiene = plan.moradoresToUpdate.find((m) => m.id === "mor-etiene");
    expect(updatedEtiene?.pdf_url).toBe("https://drive.google.com/file/d/pdf-etiene/view");
    expect(updatedEtiene?.selo_id).toBe("selo-p2-a10");

    expect(plan.servicosToRelink[0]).toMatchObject({
      servicoId: "srv-telma",
      nextSeloId: "selo-p1-a10",
    });
    expect(plan.selosToClearPdfUrl[0].seloId).toBe("selo-p1-a10");
  });

  it("remove registro duplicado de moradores_cpf com mesmo CPF mantendo o que possui PDF válido", () => {
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-dup-sem-pdf",
        selo_id: "selo-p1-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "JOSEFA MARIA DA SILVA",
        cpf: "111.222.333-68",
        cpf_digits: "11122233368",
        chave_unica: "dup-1",
        pdf_titulo: "",
        pdf_url: "",
      },
      {
        id: "mor-com-pdf",
        selo_id: "selo-p1-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "JOSEFA MARIA DA SILVA",
        cpf: "111.222.333-68",
        cpf_digits: "11122233368",
        chave_unica: "dup-2",
        pdf_titulo: "QA_U10_LE_11122233368_Josefa_Maria_da_Silva.pdf",
        pdf_url: "https://drive.google.com/file/d/pdf-josefa/view",
      },
    ];

    const plan = buildCpfUnifiedAuditPlan({ servicos: [], moradoresCpf, selos, areas });
    expect(plan.totalDuplicadosCpfRemover).toBe(1);
    expect(plan.duplicateGroupsToClean[0].keep.id).toBe("mor-com-pdf");
    expect(plan.duplicateGroupsToClean[0].removeItems[0].id).toBe("mor-dup-sem-pdf");
    expect(plan.totalConfirmadosExcelPdf).toBe(0);
  });

  it("remove versões duplicadas de Excel mantendo a versão (0) quando ambas têm Col. W preenchida", () => {
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-m-orig",
        seloConcatenado: "F2",
        localizacaoTratada: "Alto da telha - Passarinho",
        poligonalTratada: "1",
        valorFinal: 18012.39,
        colW: { coluna: "W", titulo: "Valor final", valor: 18012.39, valorFormatado: "18.012,39" },
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx)",
      }),
      makeServico({
        id: "srv-m-copy1",
        seloConcatenado: "F2",
        localizacaoTratada: "Alto da telha - Passarinho",
        poligonalTratada: "1",
        valorFinal: 18012.39,
        colW: { coluna: "W", titulo: "Valor final", valor: 18012.39, valorFormatado: "18.012,39" },
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx)",
      }),
    ];

    const plan = buildCpfUnifiedAuditPlan({ servicos, moradoresCpf: [], selos, areas });
    expect(plan.totalPlanilhasExcelDuplicadasRemover).toBe(1);
    expect(plan.totalLinhasExcelDuplicadasRemover).toBe(1);
    expect(plan.duplicateExcelVersionGroups[0].keptFile).toBe(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx",
    );
    expect(plan.duplicateExcelVersionGroups[0].keptByColW).toBe(false);
    expect(plan.servicosExcelDuplicadosToDelete.map((s) => s.id)).toEqual(["srv-m-copy1"]);
  });

  it("preserva a versão (1) quando a versão (0) veio com Col. W zerada (R$ 0,00) — caso Ana Carolina", () => {
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-ana-zero",
        seloConcatenado: "E2",
        localizacaoTratada: "Rua Avenca / Alto José do Pinho e Mangabeira",
        poligonalTratada: "1",
        valorFinal: null,
        colW: { coluna: "W", titulo: "Valor final", valor: "", valorFormatado: "" },
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QE_U02_LE_15421935400_Ana_Carolina_de_Franca_da_Silva.xlsx)",
      }),
      makeServico({
        id: "srv-ana-colw",
        seloConcatenado: "E2",
        localizacaoTratada: "Rua Avenca / Alto José do Pinho e Mangabeira",
        poligonalTratada: "1",
        valorFinal: 14726.07,
        colW: { coluna: "W", titulo: "Valor final", valor: 14726.07, valorFormatado: "14.726,07" },
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QE_U02_LE_15421935400_Ana_Carolina_de_Franca_da_Silva (1).xlsx)",
      }),
    ];

    const plan = buildCpfUnifiedAuditPlan({ servicos, moradoresCpf: [], selos, areas });
    expect(plan.totalPlanilhasExcelDuplicadasRemover).toBe(1);
    expect(plan.duplicateExcelVersionGroups[0].keptFile).toBe(
      "QE_U02_LE_15421935400_Ana_Carolina_de_Franca_da_Silva (1).xlsx",
    );
    expect(plan.duplicateExcelVersionGroups[0].keptByColW).toBe(true);
    expect(plan.duplicateExcelVersionGroups[0].keptColWTotal).toBe(14726.07);
    expect(plan.servicosExcelDuplicadosToDelete.map((s) => s.id)).toEqual(["srv-ana-zero"]);
  });

  it("detalha exatamente quais selos e origens colidem em multiplos_selos_mesmo_cpf e conta as origens dos CPFs", () => {
    const moradoresCpf: MoradorCpfItem[] = [
      {
        id: "mor-dup-selo",
        selo_id: "selo-p1-a10",
        localizacao: "Primavera",
        poligonal: "3",
        numero_selo: "A10",
        proprietario: "Pessoa Dupla",
        cpf: "717.507.114-00",
        cpf_digits: "71750711400",
        chave_unica: "chave-dupla",
      },
    ];
    const servicos: ServicoSeloItem[] = [
      makeServico({
        id: "srv-dup-selo",
        selo_id: "selo-p2-a10",
        localizacaoTratada: "Primavera 2",
        poligonalTratada: "4",
        seloConcatenado: "A10",
        logRegistro:
          "[18/12/2026] Admin: Importado via Excel (QA_U10_LE_71750711400_Pessoa_Dupla.xlsx)",
      }),
    ];

    const plan = buildCpfUnifiedAuditPlan({ servicos, moradoresCpf, selos, areas });
    expect(plan.totalConflitosMultiplosSelos).toBe(1);
    expect(plan.totalExcelComCadastro).toBe(1);
    const issue = plan.issues.find((i) => i.code === "multiplos_selos_mesmo_cpf");
    expect(issue?.message).toContain("Primavera · Pol. 3 · Selo A10 (cadastro)");
    expect(issue?.message).toContain("Primavera 2 · Pol. 4 · Selo A10 (Excel)");
  });
});

