// @vitest-environment node
import { describe, expect, it } from "vitest";
import type { SeloItem } from "../types/checklist";
import { matchPdfBatchToSelos, parsePdfFilenameClues } from "../utils/pdfBatchMatcher";
import { auditUploadedSealPdfs } from "../utils/pdfDivergenceReport";
import {
  buildPdfDocumentKey,
  groupPdfFilesByDocument,
  parsePdfFileVariant,
} from "../utils/pdfDocumentVersions";

function selo(id: string, numero: string, localizacao: string, poligonal: string, pdf = ""): SeloItem {
  return {
    id,
    numero_selo: numero,
    localizacao,
    poligonal,
    data_inicio: "2026-09-10",
    data_fim: null,
    status: "em_andamento",
    pendencia: "",
    laudo_pdf_url: pdf,
  } as unknown as SeloItem;
}

const BASE = "QB_U04_LE_09835129495_Simone_Santos_da_Silva";

describe("Sufixos de cópia (1) x versão real (01)", () => {
  it("trata (1) e (2) como cópias automáticas do mesmo arquivo", () => {
    const v1 = parsePdfFileVariant(`${BASE} (1).pdf`);
    expect(v1.kind).toBe("copia");
    expect(v1.copyIndex).toBe(1);
    expect(v1.versionNumber).toBeNull();
    expect(v1.baseFileName).toBe(`${BASE}.pdf`);
    expect(parsePdfFileVariant(`${BASE}(2).pdf`).kind).toBe("copia");
  });

  it("trata (01) e (02) como versões reais do documento", () => {
    const v = parsePdfFileVariant(`${BASE} (02).pdf`);
    expect(v.kind).toBe("versao");
    expect(v.versionNumber).toBe(2);
    expect(v.versionLabel).toBe("02");
    expect(v.copyIndex).toBeNull();
    expect(v.baseFileName).toBe(`${BASE}.pdf`);
  });

  it("arquivo sem sufixo é o original e cópia de uma versão mantém a versão", () => {
    expect(parsePdfFileVariant(`${BASE}.pdf`).kind).toBe("original");
    const both = parsePdfFileVariant(`${BASE} (02) (1).pdf`);
    expect(both.versionNumber).toBe(2);
    expect(both.copyIndex).toBe(1);
    expect(both.kind).toBe("copia");
  });

  it("o sufixo não vira número de selo nem muda QUADRA + UNIDADE", () => {
    const plain = parsePdfFilenameClues(`${BASE}.pdf`);
    for (const name of [`${BASE} (1).pdf`, `${BASE} (2).pdf`, `${BASE} (01).pdf`, `${BASE} (02).pdf`]) {
      const clues = parsePdfFilenameClues(name);
      expect(clues.quadraUnidadeTag?.combinedNorm).toBe("b4");
      expect(clues.primarySealCodesNorm).toEqual(plain.primarySealCodesNorm);
      expect(clues.secondarySealCodesNorm).toEqual(plain.secondarySealCodesNorm);
    }
  });
});

describe("Agrupamento de laudos e conflitos de associação", () => {
  const selos = [
    selo("b4-passarinho", "B4", "Passarinho", "1"),
    selo("b4-brejo", "B4", "Brejo da Guabiraba", "2"),
    selo("c26-passarinho", "C26", "Passarinho", "1"),
  ];

  it("versões e cópias do mesmo laudo NÃO são conflito e formam um único documento", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [`${BASE}.pdf`, `${BASE} (1).pdf`, `${BASE} (01).pdf`, `${BASE} (02).pdf`].map(
        (fileName, i) => ({
          id: `f${i}`,
          fileName,
          relativePath: `Passarinho/${fileName}`,
        }),
      ),
    });

    expect(res.every((r) => r.matchedSelo?.id === "b4-passarinho")).toBe(true);
    expect(res.every((r) => r.duplicateTargetInBatch === false)).toBe(true);
    expect(new Set(res.map((r) => r.documentKey)).size).toBe(1);
    expect(res.every((r) => r.documentGroupSize === 4)).toBe(true);

    // A versão mais recente representa o laudo; as demais continuam acessíveis no grupo
    const primaries = res.filter((r) => r.isPrimaryVariant);
    expect(primaries).toHaveLength(1);
    expect(primaries[0].fileName).toBe(`${BASE} (02).pdf`);

    const groups = groupPdfFilesByDocument(res, (r) => r.documentKey, (r) => r.variant);
    expect(groups).toHaveLength(1);
    expect(groups[0].items).toHaveLength(4);
    expect(groups[0].versionCount).toBe(3);
    expect(groups[0].copyCount).toBe(1);
  });

  it("documentos diferentes para o mesmo selo continuam marcados como conflito", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [
        { id: "a", fileName: `${BASE}.pdf`, relativePath: `Passarinho/${BASE}.pdf` },
        {
          id: "b",
          fileName: "QB_U04_LE_11122233344_Joao_Pereira_Lima.pdf",
          relativePath: "Passarinho/QB_U04_LE_11122233344_Joao_Pereira_Lima.pdf",
        },
      ],
    });
    expect(res.map((r) => r.matchedSelo?.id)).toEqual(["b4-passarinho", "b4-passarinho"]);
    expect(res.every((r) => r.duplicateTargetInBatch)).toBe(true);
    expect(new Set(res.map((r) => r.documentKey)).size).toBe(2);
  });

  it("auditoria não conta cópias do mesmo laudo como documentos diferentes", () => {
    const target = selo(
      "b4-passarinho",
      "B4",
      "Passarinho",
      "1",
      "https://drive.google.com/file/d/drive-pdf-1/view",
    );
    const res = matchPdfBatchToSelos({
      selos: [target],
      files: [
        { id: "copy", fileName: `${BASE} (1).pdf` },
        { id: "original", fileName: `${BASE}.pdf` },
        { id: "duplicate-original", fileName: `${BASE}.pdf` },
      ],
    });

    const report = auditUploadedSealPdfs({
      selos: [target],
      servicos: [],
      batchResults: res,
    });

    expect(report.totalDivergentesLote).toBe(0);
    expect(report.items[0].issueKind).not.toBe("divergencia_com_lote");

    const differentDocuments = matchPdfBatchToSelos({
      selos: [target],
      files: [
        { id: "document-1", fileName: `${BASE}.pdf` },
        { id: "document-2", fileName: "QB_U04_LE_11122233344_Joao_Pereira_Lima.pdf" },
      ],
    });
    const conflictReport = auditUploadedSealPdfs({
      selos: [target],
      servicos: [],
      batchResults: differentDocuments,
    });

    expect(conflictReport.totalDivergentesLote).toBe(1);
    expect(conflictReport.items[0].issueKind).toBe("divergencia_com_lote");
  });

  it("identifica o selo por QUADRA + UNIDADE e a localização pela pasta/poligonal, sem CPF nem OCR", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [
        {
          id: "x",
          fileName: "QB_U04_LE (01).pdf",
          relativePath: "Brejo da Guabiraba/Poligonal 2/QB_U04_LE (01).pdf",
        },
      ],
    });
    expect(res[0].status).toBe("matched");
    expect(res[0].matchedSelo?.id).toBe("b4-brejo");
    expect(res[0].effectiveCpfDigits).toBeUndefined();
  });

  it("sem localização, o mesmo código em dois núcleos fica para revisão (não associa sozinho)", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [{ id: "y", fileName: "QB_U04_LE (1).pdf" }],
    });
    expect(res[0].status).toBe("ambiguous");
    expect(res[0].matchedSelo).toBeNull();
  });

  it("mesmo nome em pastas diferentes sem selo definido são documentos distintos", () => {
    const a = buildPdfDocumentKey({ fileName: "Laudo (1).pdf", relativePath: "Nucleo A/Laudo (1).pdf" });
    const b = buildPdfDocumentKey({ fileName: "Laudo.pdf", relativePath: "Nucleo B/Laudo.pdf" });
    const c = buildPdfDocumentKey({ fileName: "Laudo (02).pdf", relativePath: "Nucleo A/Laudo (02).pdf" });
    expect(a).not.toBe(b);
    expect(a).toBe(c);
  });
});

describe("Núcleo + Poligonal informados para o lote", () => {
  const selos = [
    selo("b4-passarinho-1", "B4", "Passarinho", "1"),
    selo("b4-passarinho-2", "B4", "Passarinho", "2"),
    selo("b4-brejo", "B4", "Brejo da Guabiraba", "2"),
  ];
  const file = { id: "f", fileName: "QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf" };

  it("sem localização, o PDF solto fica ambíguo (mesmo código em vários núcleos)", () => {
    const res = matchPdfBatchToSelos({ selos, files: [file] });
    expect(res[0].status).toBe("ambiguous");
  });

  it("com núcleo e poligonal, QUADRA + UNIDADE basta — sem CPF, titular ou OCR cadastrados", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [file],
      locationScope: { localizacao: "Passarinho", poligonal: "2" },
    });
    expect(res[0].status).toBe("matched");
    expect(res[0].matchedSelo?.id).toBe("b4-passarinho-2");
  });

  it("só com o núcleo, o mesmo código em duas poligonais continua para revisão", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [file],
      locationScope: { localizacao: "Passarinho" },
    });
    expect(res[0].status).toBe("ambiguous");
    expect(res[0].candidates.map((c) => c.selo.id).sort()).toEqual([
      "b4-passarinho-1",
      "b4-passarinho-2",
    ]);
  });

  it("nunca associa a um selo de outro núcleo", () => {
    const res = matchPdfBatchToSelos({
      selos,
      files: [{ id: "g", fileName: "QC_U26_LE_08957836497_Maria.pdf" }],
      locationScope: { localizacao: "Brejo da Guabiraba" },
    });
    expect(res[0].matchedSelo).toBeNull();
  });

  it("auditUploadedSealPdfs reconhece titular vindo de moradores_cpf e evita falso alerta de sem titular", () => {
    const target = {
      ...selo("a4-favela", "A4", "Favela de plástico - Corrego Genipapo", "1"),
      laudo_pdf_url: "https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUvWxYz/view",
    };

    const reportWithoutMoradores = auditUploadedSealPdfs({
      selos: [target],
      servicos: [],
    });
    expect(reportWithoutMoradores.totalSemTitular).toBe(1);

    const reportWithMoradores = auditUploadedSealPdfs({
      selos: [target],
      servicos: [],
      moradoresCpf: [
        {
          selo_id: "a4-favela",
          localizacao: "Favela de plástico - Corrego Genipapo",
          poligonal: "1",
          numero_selo: "A4",
          proprietario: "Maria da Silva",
          cpf: "123.456.789-01",
          cpf_digits: "12345678901",
        },
      ],
    });
    expect(reportWithMoradores.totalSemTitular).toBe(0);
    expect(reportWithMoradores.totalConformes).toBe(1);
    expect(reportWithMoradores.items[0].titular).toBe("Maria da Silva");
  });
});

