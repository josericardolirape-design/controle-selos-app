import { describe, expect, it } from "vitest";
import type { ServicoSeloItem } from "../types/checklist";
import {
  extractDocumentFilenameMetadataFromLog,
  extractExcelFileNamesFromLog,
  parseExcelFileVariant,
} from "../utils/documentFilenameParser";
import {
  type ExcelParsedServicoRow,
  type ExistingServicoFingerprintSource,
  classifyBatchDuplicates,
} from "../utils/excelServicosBatch";
import { getServicoOrigemInfo } from "../utils/servicosFinancials";

function makeParsedRow(overrides: Partial<ExcelParsedServicoRow>): ExcelParsedServicoRow {
  return {
    sourceFile: overrides.sourceFile ?? "QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx",
    sourceRow: overrides.sourceRow ?? 2,
    laudo: overrides.laudo ?? "",
    dataVisita: overrides.dataVisita ?? "15/12/2026",
    titular: overrides.titular ?? "Michelle Maria de Melo",
    cpf: overrides.cpf ?? "705.716.994-99",
    municipio: overrides.municipio ?? "Recife",
    nucleo: overrides.nucleo ?? "Alto da telha - Passarinho",
    colunaG: overrides.colunaG ?? "Poligonal 1 - Alto da telha - Passarinho",
    poligonalTratada: overrides.poligonalTratada ?? "1",
    localizacaoTratada: overrides.localizacaoTratada ?? "Alto da telha - Passarinho",
    setor: overrides.setor ?? "",
    quadra: overrides.quadra ?? "F",
    unidade: overrides.unidade ?? "2",
    seloConcatenado: overrides.seloConcatenado ?? "F2",
    lote: overrides.lote ?? "",
    itemNumero: overrides.itemNumero ?? "1",
    tipoServico: overrides.tipoServico ?? "TELHAMENTO",
    codigoSinapi: overrides.codigoSinapi ?? "94449",
    servico: overrides.servico ?? "Cobertura com telha cerâmica",
    unidadeMedida: overrides.unidadeMedida ?? "M²",
    quantidade: overrides.quantidade ?? 10,
    precoUnitario: overrides.precoUnitario ?? 100,
    valorTotal: overrides.valorTotal ?? 1000,
    adicao: overrides.adicao ?? 0,
    supressao: overrides.supressao ?? 0,
    saldo: overrides.saldo ?? 10,
    valorFinal: overrides.valorFinal ?? 1000,
    logAlteracao: overrides.logAlteracao ?? "",
    baseKey: overrides.baseKey ?? "",
    fileOccurrenceIndex: overrides.fileOccurrenceIndex ?? 1,
    importHash: overrides.importHash ?? "",
    duplicateStatus: "novo",
  };
}

describe("Nomes de arquivo Excel com (1), (02) e versões", () => {
  it("preserva o nome completo com (1).xlsx ao ler logRegistro e exibir origem", () => {
    const log =
      "[18/12/2026 14:20] Jose Ricardo: Importado via Excel (QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx)";

    expect(extractExcelFileNamesFromLog(log)).toEqual([
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx",
    ]);

    const meta = extractDocumentFilenameMetadataFromLog(log);
    expect(meta?.cpfDigits).toBe("70571699499");
    expect(meta?.selo).toBe("F2");
    expect(meta?.proprietario).toBe("Michelle Maria de Melo");

    const origem = getServicoOrigemInfo({
      id: "srv-michelle-1",
      rowNumber: 0,
      logRegistro: log,
    } as ServicoSeloItem);
    expect(origem.label).toBe(
      "Excel · QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx",
    );
  });

  it("normaliza variantes de cópia e versão para a mesma chave-base", () => {
    const orig = parseExcelFileVariant(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx",
    );
    const copy1 = parseExcelFileVariant(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx",
    );
    const ver02 = parseExcelFileVariant(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (02).xlsx",
    );
    const v3 = parseExcelFileVariant(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo_v3.xlsx",
    );
    const copyWord = parseExcelFileVariant(
      "Cópia de QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx",
    );

    expect(orig.canonicalBaseKey).toBe(copy1.canonicalBaseKey);
    expect(orig.canonicalBaseKey).toBe(ver02.canonicalBaseKey);
    expect(orig.canonicalBaseKey).toBe(v3.canonicalBaseKey);
    expect(orig.canonicalBaseKey).toBe(copyWord.canonicalBaseKey);
    expect(copy1.kind).toBe("copia");
    expect(ver02.versionNumber).toBe(2);
    expect(v3.versionNumber).toBe(3);
  });
});

describe("Trava de versão para planilhas Excel", () => {
  it("bloqueia cópia (1) no mesmo lote mesmo com substituição ligada e quantidades diferentes", () => {
    const rows = [
      makeParsedRow({
        sourceFile: "QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx",
        itemNumero: "1",
        servico: "Cobertura cerâmica",
        quantidade: 10,
      }),
      makeParsedRow({
        sourceFile: "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx",
        itemNumero: "1",
        servico: "Cobertura cerâmica",
        // Mesmo com quantidade alterada, a segunda versão do mesmo arquivo/CPF é bloqueada
        quantidade: 12,
      }),
    ];

    const res = classifyBatchDuplicates(rows, [], {
      replaceExistingExcelOnUploadedSeals: true,
    });

    expect(res.novos).toHaveLength(1);
    expect(res.novos[0].sourceFile).toBe(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx",
    );
    expect(res.duplicadosLote).toHaveLength(1);
    expect(res.duplicadosLote[0].sourceFile).toBe(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx",
    );
    expect(res.duplicadosLote[0].duplicateReason).toContain("Trava de versão");
    expect(res.versionConflicts).toHaveLength(1);
    expect(res.versionConflicts[0].scope).toBe("lote");
  });

  it("no mesmo lote entre (01) e (02), mantém a versão mais recente (02) e bloqueia (01)", () => {
    const rows = [
      makeParsedRow({
        sourceFile: "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (01).xlsx",
        quantidade: 10,
      }),
      makeParsedRow({
        sourceFile: "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (02).xlsx",
        quantidade: 11,
      }),
    ];

    const res = classifyBatchDuplicates(rows, []);
    expect(res.novos).toHaveLength(1);
    expect(res.novos[0].sourceFile).toBe(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (02).xlsx",
    );
    expect(res.duplicadosLote).toHaveLength(1);
    expect(res.versionConflicts[0].keptFile).toBe(
      "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (02).xlsx",
    );
  });

  it("bloqueia versão diferente quando já existe outra versão ativa no banco e substituição está desligada", () => {
    const existing: ExistingServicoFingerprintSource[] = [
      {
        id: "db-1",
        selo_id: "selo-f2",
        legacy_row_number: null,
        localizacao_tratada: "Alto da telha - Passarinho",
        poligonal_tratada: "1",
        selo_concatenado: "F2",
        col_o_valor: "Cobertura cerâmica",
        col_p_valor: "10",
        col_q_valor: "100",
        preco_unitario: 100,
        log_registro:
          "[18/12/2026 10:00] Jose Ricardo: Importado via Excel (QF_U02_LE_70571699499_Michelle_Maria_de_Melo.xlsx)",
      },
    ];

    const incoming = [
      makeParsedRow({
        sourceFile: "QF_U02_LE_70571699499_Michelle_Maria_de_Melo (1).xlsx",
        servico: "Item totalmente novo na versão 1",
        quantidade: 5,
      }),
    ];

    const blocked = classifyBatchDuplicates(incoming, existing, {
      replaceExistingExcelOnUploadedSeals: false,
    });
    expect(blocked.novos).toHaveLength(0);
    expect(blocked.duplicadosBanco).toHaveLength(1);
    expect(blocked.duplicadosBanco[0].duplicateReason).toContain("Trava de versão");
    expect(blocked.versionConflicts).toHaveLength(1);
    expect(blocked.versionConflicts[0].scope).toBe("banco");

    // Quando o admin ativa explicitamente "Substituir Excel anterior", permite trocar
    const replaced = classifyBatchDuplicates(incoming, existing, {
      replaceExistingExcelOnUploadedSeals: true,
    });
    expect(replaced.novos).toHaveLength(1);
    expect(replaced.versionConflicts).toHaveLength(0);
  });
});
