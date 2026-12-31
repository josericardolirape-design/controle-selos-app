import { describe, expect, it } from "vitest";
import type { MoradorCpfItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import type { SeloOrcamentoAuditado } from "../utils/executiveAnalytics";
import { findBudgetAuditPdfUrls } from "../utils/budgetAuditOwners";

const audit: SeloOrcamentoAuditado = {
  key: "area-a::1::a01",
  numeroSelo: "A01",
  localizacao: "Área A",
  poligonal: "1",
  construtora: "Construtora",
  proprietario: "Titular correto",
  status: "em_andamento",
  valorFinalTotal: 12000,
  teto: 16200,
  excedente: -4200,
  percentualTeto: 74.1,
  isAcima: false,
  qtdItens: 1,
  servicoIds: ["service-1"],
};

describe("findBudgetAuditPdfUrls", () => {
  it("uses only the OS PDF linked to the Excel service and its matched owner", () => {
    const services: Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos">[] = [
      { id: "service-1", selo_id: "seal-1" },
      { id: "service-other", selo_id: "seal-2" },
    ];
    const seals: Pick<
      SeloItem,
      "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url"
    >[] = [
      {
        id: "seal-1",
        numero_selo: "A01",
        localizacao: "Área A",
        poligonal: "1",
        laudo_pdf_url: "https://drive.google.com/file/d/os-1/view",
      },
      {
        id: "seal-2",
        numero_selo: "A01",
        localizacao: "Área A",
        poligonal: "2",
        laudo_pdf_url: "https://drive.google.com/file/d/os-2/view",
      },
    ];
    const owners: MoradorCpfItem[] = [
      {
        id: "owner-1",
        selo_id: "seal-1",
        numero_selo: "A01",
        localizacao: "Área A",
        poligonal: "1",
        proprietario: "Titular correto",
        cpf: "",
        cpf_digits: "",
        chave_unica: "area-a::1::a01",
        pdf_url: "https://drive.google.com/file/d/os-1/view",
      },
      {
        id: "owner-2",
        selo_id: "seal-2",
        numero_selo: "A01",
        localizacao: "Área A",
        poligonal: "2",
        proprietario: "Outro titular",
        cpf: "",
        cpf_digits: "",
        chave_unica: "area-a::2::a01",
        pdf_url: "https://drive.google.com/file/d/os-2/view",
      },
    ];

    expect(findBudgetAuditPdfUrls(audit, services, seals, owners)).toEqual([
      "https://drive.google.com/file/d/os-1/view",
    ]);
  });
});
