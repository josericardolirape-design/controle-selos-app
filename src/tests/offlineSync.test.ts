// @vitest-environment node
import "fake-indexeddb/auto";
import { beforeEach, describe, expect, it } from "vitest";
import {
  ChecklistDexieDB,
  computeOfflineResumo,
  createChecklistDb,
  db,
  getMetaValue,
  loadLocalSnapshot,
  queryOfflineServicosAlterados,
  queryOfflineServicosSelos,
  toAreaRecord,
  toMoradorCpfRecord,
  toPoligonalRecord,
  toSeloRecord,
  toServicoSeloRecord,
} from "../db/dexieDb";
import {
  OfflineFirstSyncEngine,
  type RemotePullOptions,
  type RemotePullPayload,
  type SyncRpcResponse,
  type SyncTransport,
  createLocalCadastroAndEnqueue,
  createLocalSeloAndEnqueue,
  createLocalServicoSeloAndEnqueue,
  createLocalVistoriaAndEnqueue,
  deleteLocalSeloAndEnqueue,
  editLocalCadastroAndEnqueue,
  updateLocalSeloAndEnqueue,
  updateLocalServicoSeloAndEnqueue,
} from "../services/syncEngine";
import {
  deriveUnitPriceFromRow,
  getItemQtdPrevista,
  groupServicosComAlteracao,
} from "../utils/servicosGroup";
import {
  SELO_TETO_ORCAMENTO,
  computeControlePrazosSelos,
  computePrevisoesContrato,
  computeSelosOrcamentoResumo,
} from "../utils/executiveAnalytics";
import {
  buildPrazosPdf,
  buildResumoPdf,
  buildTetoOrcamentoPdf,
  groupSealsByLocationAlpha,
} from "../utils/resumoPdf";
import { searchGlobalSelos } from "../utils/globalSealSearch";
import {
  buildServicosSelosWorkbookBytes,
  classifyBatchDuplicates,
  parseColunaGWithNucleo,
  parseServicosRowsFromMatrix,
} from "../utils/excelServicosBatch";
import {
  SUPABASE_FREE_LIMIT_BYTES,
  evaluateStorageCapacity,
} from "../services/supabaseStorageMonitor";
import {
  buildAcompanhamentoFromMatrices,
  buildCommunityMappings,
  findRnl2AIniciarConflicts,
  isR2LoteSheetName,
  parseAcompanhamentoRowsFromMatrix,
  reconcileAcompanhamentoSelos,
} from "../utils/acompanhamentoSelosBatch";
import { cleanupRnl2AIniciarFalseSelos } from "../services/acompanhamentoSelosSync";
import {
  buildLocationActionHref,
  extractGoogleDriveFileId as extractRnl2DriveFileId,
  isAppsScriptVersionAtLeast,
  parseAppsScriptSemver,
  sanitizeExternalUrl,
} from "../services/checklistClient";
import {
  auditSeloOrigemAndDuplicates,
  buildCatalogoUnitPriceMap,
  buildSelosFinancialSummaries,
  computeRowFinancialBreakdown,
  getServicoOrigemInfo,
  isRowAppAdded,
} from "../utils/servicosFinancials";
import { buildServicosReportWorkbook } from "../utils/servicosReportExcel";
import { buildServicosReportPdf } from "../utils/servicosReportPdf";
import {
  auditSealDuplicatesAndFormatting,
  formatCanonicalSealNumber,
} from "../utils/sealCanonical";
import { unifyAndStandardizeSeals } from "../services/sealUnification";
import {
  deleteEntireAreaDirect,
  deletePoligonalOrAreaDirect,
} from "../services/bulkPrevistosSync";
import {
  buildSupabaseReconcilePayload,
  mergeOfficialSheetSeloWithServer,
  pushSupabaseAuthorityToGoogleSheets,
} from "../services/sheetsImporter";
import { syncVerifiedExcelRowsToSupabase } from "../services/excelBatchSync";
import { buildRecoverableSealDiffs } from "../services/fieldRecovery";
import { deleteOrphanServicos, reassignOrphanServicos } from "../services/orphanServicosFix";
import {
  computeDurationDays,
  filterAndSortFinalizedSelos,
  subtractDaysIso,
} from "../utils/sealListFilter";
import { buildOptimizedPdfOpenUrl, extractGoogleDriveFileId } from "../utils/pdfLinks";
import {
  buildRegionMapKey,
  isSupportedRegionMapFile,
  parseRegionMapsJson,
  removeRegionMapEntry,
  resolveRegionMap,
  saveRegionMapLink,
} from "../services/regionMaps";
import { matchPdfBatchToSelos, parsePdfFilenameClues } from "../utils/pdfBatchMatcher";
import {
  auditDatabaseCodeDivergences,
  auditUploadedSealPdfs,
  summarizePdfBatchDivergences,
} from "../utils/pdfDivergenceReport";
import {
  buildMoradoresCpfFromExcelRows,
  catalogPdfTitleInMoradoresCpf,
  ensureChecklistSelosExist,
  syncMoradoresCpfRegistry,
} from "../services/moradoresCpfSync";
import {
  extractCpfAndOwnerFromFirstPageText,
  formatCpfDigits,
  isValidCpfDigits,
  normalizeCpfDigitsWithPad,
} from "../utils/pdfFirstPageReader";
import type { AreaItem, MoradorCpfItem, SeloItem, ServicoSeloItem, VistoriaItem } from "../types/checklist";

class InMemoryServerMock implements SyncTransport {
  areas: AreaItem[] = [];
  poligonais: RemotePullPayload["poligonais"] = [];
  selos: SeloItem[] = [];
  visitorias: VistoriaItem[] = [];
  servicos_selos: ServicoSeloItem[] = [];
  processedOps = new Map<string, SyncRpcResponse>();
  failNextApplyCalls = 0;
  dropAckAfterWriteOnce = false;
  pullHistory: Array<RemotePullOptions | undefined> = [];

  async applyOperation(params: {
    client_op_id: string;
    op_type: string;
    expected_version: number | null;
    force_overwrite: boolean;
    payload: Record<string, unknown>;
  }): Promise<SyncRpcResponse> {
    if (this.failNextApplyCalls > 0) {
      this.failNextApplyCalls -= 1;
      throw new Error("Sem conexão com o servidor (erro simulado).");
    }

    const existingAck = this.processedOps.get(params.client_op_id);
    if (existingAck) {
      return { ...existingAck, deduplicated: true };
    }

    let response: SyncRpcResponse;

    if (params.op_type === "criar_cadastro") {
      const loc = String(params.payload.localizacao || "").trim();
      const poly = String(params.payload.poligonal || "").trim();
      const comp = String(params.payload.construtora || "Sem construtora").trim();
      const linkLoc =
        typeof params.payload.link_localizacao === "string" && params.payload.link_localizacao.trim()
          ? params.payload.link_localizacao.trim()
          : null;
      let area = this.areas.find((a) => a.nome.toLowerCase() === loc.toLowerCase());
      if (!area) {
        area = {
          id: `srv-area-${this.areas.length + 1}`,
          nome: loc,
          construtora: comp,
          link_localizacao: linkLoc,
          version: 1,
          updated_at: new Date().toISOString(),
        };
        this.areas.push(area);
      } else if (params.payload.link_localizacao !== undefined) {
        area.link_localizacao = linkLoc;
      }
      const qtdPrev =
        params.payload.qtd_selos_previstos !== undefined &&
        params.payload.qtd_selos_previstos !== null
          ? Number(params.payload.qtd_selos_previstos)
          : null;
      const polyObj = {
        id: `srv-poly-${this.poligonais.length + 1}`,
        area_id: area.id,
        localizacao: area.nome,
        poligonal: poly,
        qtd_selos_previstos: qtdPrev,
        version: 1,
        updated_at: new Date().toISOString(),
      };
      const existingPolyIdx = this.poligonais.findIndex(
        (p) => p.area_id === area!.id && p.poligonal.toLowerCase() === poly.toLowerCase(),
      );
      if (existingPolyIdx === -1) {
        this.poligonais.push(polyObj);
      } else if (qtdPrev !== null) {
        this.poligonais[existingPolyIdx] = {
          ...this.poligonais[existingPolyIdx],
          qtd_selos_previstos: qtdPrev,
        };
      }
      response = {
        ok: true,
        status: "applied",
        entity_type: "area",
        entity_id: area.id,
        area: { ...area },
        poligonal: { ...polyObj },
        version: area.version,
      };
    } else if (params.op_type === "registrar_vistoria") {
      const vist: VistoriaItem = {
        id: String(params.payload.id),
        localizacao: String(params.payload.localizacao),
        poligonal: String(params.payload.poligonal),
        efetivo: Number(params.payload.efetivo),
        data_visitoria: String(params.payload.data_visitoria),
        version: 1,
        updated_at: new Date().toISOString(),
      };
      this.visitorias.push(vist);
      response = {
        ok: true,
        status: "applied",
        entity_type: "vistoria",
        entity_id: vist.id,
        vistoria: { ...vist },
        version: 1,
      };
    } else if (params.op_type === "criar_selo") {
      const selo: SeloItem = {
        id: String(params.payload.id),
        numero_selo: String(params.payload.numero_selo),
        localizacao: String(params.payload.localizacao),
        poligonal: String(params.payload.poligonal),
        data_inicio: String(params.payload.data_inicio),
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url:
          typeof params.payload.laudo_pdf_url === "string" && params.payload.laudo_pdf_url.trim()
            ? params.payload.laudo_pdf_url.trim()
            : null,
        version: 1,
        updated_at: new Date().toISOString(),
      };
      this.selos.push(selo);
      response = {
        ok: true,
        status: "applied",
        entity_type: "selo",
        entity_id: selo.id,
        selo: { ...selo },
        version: 1,
      };
    } else if (params.op_type === "atualizar_selo") {
      const targetId = String(params.payload.id);
      const idx = this.selos.findIndex((s) => s.id === targetId);
      if (idx === -1) {
        return {
          ok: false,
          status: "conflict",
          message: "Selo não encontrado no servidor.",
          server_record: null,
          server_version: null,
        };
      }
      const cur = this.selos[idx];
      const curVer = cur.version ?? 1;
      if (
        params.expected_version !== null &&
        curVer !== params.expected_version &&
        !params.force_overwrite
      ) {
        return {
          ok: false,
          status: "conflict",
          message: `Selo alterado no servidor (v${curVer} vs v${params.expected_version}).`,
          server_record: { ...cur },
          server_version: curVer,
        };
      }
      const next: SeloItem = {
        ...cur,
        data_inicio: String(params.payload.data_inicio ?? cur.data_inicio),
        data_fim: params.payload.data_fim ? String(params.payload.data_fim) : null,
        status: params.payload.data_fim ? "finalizado" : "em_andamento",
        pendencia: String(params.payload.pendencia ?? cur.pendencia),
        laudo_pdf_url:
          params.payload.laudo_pdf_url !== undefined
            ? params.payload.laudo_pdf_url
              ? String(params.payload.laudo_pdf_url)
              : null
            : (cur.laudo_pdf_url ?? null),
        version: curVer + 1,
        updated_at: new Date().toISOString(),
      };
      this.selos[idx] = next;
      response = {
        ok: true,
        status: "applied",
        entity_type: "selo",
        entity_id: next.id,
        selo: { ...next },
        version: next.version,
      };
    } else if (params.op_type === "atualizar_servico_selo") {
      const targetId = String(params.payload.id);
      const idx = this.servicos_selos.findIndex((s) => s.id === targetId);
      if (idx === -1) {
        return {
          ok: false,
          status: "conflict",
          message: "Serviço não encontrado.",
          server_record: null,
          server_version: null,
        };
      }
      const cur = this.servicos_selos[idx];
      const curVer = cur.version ?? 1;
      if (
        params.expected_version !== null &&
        curVer !== params.expected_version &&
        !params.force_overwrite
      ) {
        return {
          ok: false,
          status: "conflict",
          message: "Serviço alterado no servidor.",
          server_record: {
            id: cur.id,
            legacy_row_number: cur.rowNumber,
            adicao: cur.adicao,
            supressao: cur.supressao,
            data_registro: cur.dataRegistro,
            log_registro: cur.logRegistro,
            version: curVer,
            coluna_g: cur.colunaG,
            poligonal_tratada: cur.poligonalTratada,
            localizacao_tratada: cur.localizacaoTratada,
            proprietario: cur.proprietario,
            coluna_i: cur.colunaI,
            coluna_j: cur.colunaJ,
            selo_concatenado: cur.seloConcatenado,
            chave_concatenada: cur.chaveConcatenada,
            col_m_titulo: cur.colM.titulo,
            col_m_valor: cur.colM.valorFormatado,
            col_o_titulo: cur.colO.titulo,
            col_o_valor: cur.colO.valorFormatado,
            col_p_titulo: cur.colP.titulo,
            col_p_valor: cur.colP.valorFormatado,
            col_q_titulo: cur.colQ.titulo,
            col_q_valor: cur.colQ.valorFormatado,
          },
          server_version: curVer,
        };
      }
      const modo = params.payload.modo;
      const nextAdd =
        modo === "somar"
          ? Number(cur.adicao ?? 0) + Number(params.payload.adicaoDelta ?? 0)
          : Number(params.payload.adicaoValor ?? cur.adicao ?? 0);
      const nextSup =
        modo === "somar"
          ? Number(cur.supressao ?? 0) + Number(params.payload.supressaoDelta ?? 0)
          : Number(params.payload.supressaoValor ?? cur.supressao ?? 0);

      const next: ServicoSeloItem = {
        ...cur,
        adicao: nextAdd,
        supressao: nextSup,
        dataRegistro: "04/12/2026",
        logRegistro: `${String(params.payload.responsavel)} | Adição: ${nextAdd}`,
        version: curVer + 1,
      };
      this.servicos_selos[idx] = next;
      response = {
        ok: true,
        status: "applied",
        entity_type: "servico_selo",
        entity_id: next.id,
        servico_selo: {
          id: next.id,
          legacy_row_number: next.rowNumber,
          adicao: next.adicao,
          supressao: next.supressao,
          data_registro: next.dataRegistro,
          log_registro: next.logRegistro,
          version: next.version,
          coluna_g: next.colunaG,
          poligonal_tratada: next.poligonalTratada,
          localizacao_tratada: next.localizacaoTratada,
          proprietario: next.proprietario,
          coluna_i: next.colunaI,
          coluna_j: next.colunaJ,
          selo_concatenado: next.seloConcatenado,
          chave_concatenada: next.chaveConcatenada,
          col_m_titulo: next.colM.titulo,
          col_m_valor: next.colM.valorFormatado,
          col_o_titulo: next.colO.titulo,
          col_o_valor: next.colO.valorFormatado,
          col_p_titulo: next.colP.titulo,
          col_p_valor: next.colP.valorFormatado,
          col_q_titulo: next.colQ.titulo,
          col_q_valor: next.colQ.valorFormatado,
        },
        version: next.version,
      };
    } else if (params.op_type === "criar_servico_selo") {
      const id = String(params.payload.id || `srv-ss-${this.servicos_selos.length + 1}`);
      const loc = String(params.payload.localizacao || "").trim();
      const poly = String(params.payload.poligonal || "").trim();
      const seloNum = String(params.payload.numero_selo || "").trim();
      const prop = String(params.payload.proprietario || "").trim();
      const tipo = String(params.payload.tipo_servico || "SERVIÇO EXTRA").trim();
      const servico = String(params.payload.servico || "").trim();
      const qtd = String(params.payload.quantidade || "0").trim();
      const total = String(params.payload.total || "0").trim();
      const adicao = Number(params.payload.adicao ?? 0);
      const supressao = Number(params.payload.supressao ?? 0);
      const responsavel = String(params.payload.responsavel || "App").trim();

      const item: ServicoSeloItem = {
        id,
        rowNumber: 0,
        colunaG: `${poly} - ${loc}`,
        poligonalTratada: poly,
        localizacaoTratada: loc,
        proprietario: prop,
        proprietarioColuna: "APP",
        colunaI: seloNum,
        colunaJ: "",
        seloConcatenado: seloNum,
        chaveConcatenada: `${loc}|${poly}|${seloNum}`,
        colM: { coluna: "M", titulo: "Tipo de serviço", valor: tipo, valorFormatado: tipo },
        colO: { coluna: "O", titulo: "Serviço", valor: servico, valorFormatado: servico },
        colP: { coluna: "P", titulo: "Qtd", valor: qtd, valorFormatado: qtd },
        colQ: { coluna: "Q", titulo: "Total", valor: total, valorFormatado: total },
        adicao,
        adicaoTitulo: "Adição",
        supressao,
        supressaoTitulo: "Supressão",
        dataRegistro: "04/12/2026",
        logRegistro: `04/12/2026 | ${responsavel} | Serviço incluído no app`,
        version: 1,
      };
      this.servicos_selos.push(item);

      response = {
        ok: true,
        status: "applied",
        entity_type: "servico_selo",
        entity_id: item.id,
        servico_selo: {
          id: item.id,
          legacy_row_number: null,
          adicao: item.adicao,
          supressao: item.supressao,
          data_registro: item.dataRegistro,
          log_registro: item.logRegistro,
          version: 1,
          coluna_g: item.colunaG,
          poligonal_tratada: item.poligonalTratada,
          localizacao_tratada: item.localizacaoTratada,
          proprietario: item.proprietario,
          proprietario_coluna: item.proprietarioColuna,
          coluna_i: item.colunaI,
          coluna_j: item.colunaJ,
          selo_concatenado: item.seloConcatenado,
          chave_concatenada: item.chaveConcatenada,
          col_m_titulo: item.colM.titulo,
          col_m_valor: item.colM.valorFormatado,
          col_o_titulo: item.colO.titulo,
          col_o_valor: item.colO.valorFormatado,
          col_p_titulo: item.colP.titulo,
          col_p_valor: item.colP.valorFormatado,
          col_q_titulo: item.colQ.titulo,
          col_q_valor: item.colQ.valorFormatado,
        },
        version: 1,
      };
    } else if (params.op_type === "excluir_selo") {
      const targetId = String(params.payload.id || "");
      this.selos = this.selos.filter((s) => s.id !== targetId);
      response = {
        ok: true,
        status: "applied",
        entity_type: "selo",
        entity_id: targetId,
        version: 1,
      };
    } else {
      throw new Error(`Operação não suportada no mock: ${params.op_type}`);
    }

    this.processedOps.set(params.client_op_id, response);

    if (this.dropAckAfterWriteOnce) {
      this.dropAckAfterWriteOnce = false;
      throw new Error("Queda de rede após gravação no servidor (ACK perdido).");
    }

    return response;
  }

  async pullAll(options?: RemotePullOptions): Promise<RemotePullPayload> {
    this.pullHistory.push(options);
    const after = options?.servicosUpdatedAfter?.trim() || null;
    const servList = after
      ? this.servicos_selos.filter((s) => (s.updated_at || "") >= after)
      : [...this.servicos_selos];
    let maxUpdated: string | null = after;
    for (const s of servList) {
      if (s.updated_at && (!maxUpdated || s.updated_at > maxUpdated)) {
        maxUpdated = s.updated_at;
      }
    }
    return {
      areas: [...this.areas],
      poligonais: [...this.poligonais],
      selos: [...this.selos],
      visitorias: [...this.visitorias],
      servicos_selos: servList,
      servicosIncremental: Boolean(after),
      servicosMaxUpdatedAt: maxUpdated,
    };
  }

  async updateServicoLegacyRowNumber(id: string, rowNumber: number): Promise<void> {
    const idx = this.servicos_selos.findIndex((s) => s.id === id);
    if (idx >= 0 && !this.servicos_selos[idx].rowNumber) {
      this.servicos_selos[idx] = { ...this.servicos_selos[idx], rowNumber };
    }
  }
}

let testDbCounter = 0;

function makeTestHarness() {
  testDbCounter += 1;
  const testDb: ChecklistDexieDB = createChecklistDb(`test_checklist_${testDbCounter}`);
  const server = new InMemoryServerMock();
  let online = true;
  const engine = new OfflineFirstSyncEngine({
    db: testDb,
    getTransport: () => server,
    isOnline: () => online,
  });
  return {
    db: testDb,
    server,
    engine,
    setOnline: (v: boolean) => {
      online = v;
    },
  };
}

describe("Arquitetura Offline-First: Dexie.js + Fila UUID + Conflitos", () => {
  beforeEach(() => {
    // cada teste usa banco isolado via makeTestHarness()
  });

  it("1. Funcionamento online: grava localmente, sincroniza com o servidor e limpa a fila", async () => {
    const { db, server, engine } = makeTestHarness();

    await createLocalCadastroAndEnqueue(db, engine, {
      localizacao: "Campina do Barreto",
      poligonal: "1",
      construtora: "Construtora Alfa",
    });
    await createLocalSeloAndEnqueue(db, engine, {
      numero_selo: "O1",
      localizacao: "Campina do Barreto",
      poligonal: "1",
      data_inicio: "2026-12-01",
    });
    await createLocalVistoriaAndEnqueue(db, engine, {
      localizacao: "Campina do Barreto",
      poligonal: "1",
      data_visitoria: "2026-12-04",
      efetivo: 6,
    });

    const status = await engine.syncNow();
    expect(status.pendingCount).toBe(0);
    expect(status.errorCount).toBe(0);
    expect(server.areas).toHaveLength(1);
    expect(server.selos).toHaveLength(1);
    expect(server.visitorias).toHaveLength(1);

    const snapshot = await loadLocalSnapshot(db);
    expect(snapshot.areas[0].nome).toBe("Campina do Barreto");
    expect(snapshot.selosEmAndamento[0]._pending).toBeFalsy();
  });

  it("2. Funcionamento offline: consultas, cadastros, Resumo e Serviços Selos funcionam sem internet", async () => {
    const { db, engine, setOnline } = makeTestHarness();

    // Seed inicial previamente sincronizado
    await db.areas.put(
      toAreaRecord({ id: "area-1", nome: "Mustardinha", construtora: "Construtora Beta", version: 1 }),
    );
    await db.selos.put(
      toSeloRecord({
        id: "selo-j2",
        numero_selo: "J2",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-12-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        version: 1,
      }),
    );
    await db.servicos_selos.put(
      toServicoSeloRecord({
        id: "ss-1",
        rowNumber: 118,
        colunaG: "1 - Mustardinha",
        poligonalTratada: "1",
        localizacaoTratada: "Mustardinha",
        proprietario: "Maria das Graças",
        proprietarioColuna: "H",
        colunaI: "J",
        colunaJ: "2",
        seloConcatenado: "J2",
        chaveConcatenada: "1|mustardinha|j2",
        colM: { coluna: "M", titulo: "Tipo de serviço", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
        colP: { coluna: "P", titulo: "Qtd", valor: 10, valorFormatado: "10,00" },
        colQ: { coluna: "Q", titulo: "Total", valor: 500, valorFormatado: "R$ 500,00" },
        adicao: 2,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "01/12/2026",
        logRegistro: "",
        version: 1,
      }),
    );

    // Entra em modo offline
    setOnline(false);

    // Finaliza selo offline e lança vistoria + adição em serviço selo
    const seloExistente = (await db.selos.get("selo-j2"))!;
    await updateLocalSeloAndEnqueue(db, engine, seloExistente, {
      data_inicio: "2026-12-01",
      data_fim: "2026-12-04",
      pendencia: "Concluído offline",
    });
    await createLocalVistoriaAndEnqueue(db, engine, {
      localizacao: "Mustardinha",
      poligonal: "1",
      data_visitoria: "2026-12-04",
      efetivo: 5,
    });

    const servicosOffline = await queryOfflineServicosSelos(db, {
      localizacao: "Mustardinha",
      poligonal: "1",
      selo: "J2",
      apenasCruzados: true,
    });
    expect(servicosOffline.itens).toHaveLength(1);
    expect(servicosOffline.itens[0].proprietario).toBe("Maria das Graças");

    const updatedServico = await updateLocalServicoSeloAndEnqueue(db, engine, servicosOffline.itens[0], {
      modo: "somar",
      adicaoDelta: 3.5,
      supressaoDelta: 1,
      responsavel: "José Ricardo",
    });
    expect(updatedServico.adicao).toBe(5.5);
    expect(updatedServico.supressao).toBe(1);
    expect(updatedServico._pending).toBe(true);

    // Resumo calculado 100% offline a partir do IndexedDB
    const resumoOffline = await computeOfflineResumo(db, {
      inicio: "2026-12-01",
      fim: "2026-12-31",
    });
    expect(resumoOffline.resumo.finalizados).toBe(1);
    expect(resumoOffline.resumo.visitorias).toBe(1);
    expect(resumoOffline.resumo.soma_efetivo).toBe(5);
    expect(resumoOffline.resumo.produtividade).toBeCloseTo(1 / 5);
    expect(resumoOffline.resumo.tempo_medio_execucao).toBe(3);
    expect(resumoOffline.finalizados[0].duracao_dias).toBe(3);

    const outbox = await engine.listOutbox();
    expect(outbox).toHaveLength(3);
    expect(outbox.every((o) => o.status === "pendente" && Boolean(o.client_op_id))).toBe(true);
  });

  it("3. Sincronização automática ao recuperar conexão e proteção contra duplicidade (idempotência UUID)", async () => {
    const { db, server, engine, setOnline } = makeTestHarness();

    setOnline(false);
    await createLocalVistoriaAndEnqueue(db, engine, {
      localizacao: "Bairro Novo",
      poligonal: "2",
      data_visitoria: "2026-12-04",
      efetivo: 8,
    });

    // Simula perda de ACK após o servidor já ter gravado o registro na primeira tentativa
    setOnline(true);
    server.dropAckAfterWriteOnce = true;

    const firstAttempt = await engine.syncNow({ skipPull: true });
    expect(firstAttempt.errorCount).toBe(1);
    expect(server.visitorias).toHaveLength(1);

    // Reenvio forçado com o MESMO client_op_id não pode criar duplicata no servidor
    const retryAttempt = await engine.syncNow({ forceRetryAll: true });
    expect(retryAttempt.pendingCount).toBe(0);
    expect(retryAttempt.errorCount).toBe(0);
    expect(server.visitorias).toHaveLength(1);
  });

  it("4. Controle de conflito em alterações simultâneas: mantém servidor ou aplica alteração do usuário", async () => {
    const { db, server, engine, setOnline } = makeTestHarness();

    // Servidor possui selo na versão 1
    server.selos.push({
      id: "selo-conflito-1",
      numero_selo: "A10",
      localizacao: "Centro",
      poligonal: "P1",
      data_inicio: "2026-12-01",
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      version: 1,
    });
    await engine.syncNow();

    // Dispositivo fica offline e altera o selo (baseado na v1)
    setOnline(false);
    const localSelo = (await db.selos.get("selo-conflito-1"))!;
    await updateLocalSeloAndEnqueue(db, engine, localSelo, {
      data_inicio: "2026-12-01",
      data_fim: null,
      pendencia: "Pendência digitada offline",
    });

    // Enquanto isso, outro usuário atualiza o mesmo selo no servidor para v2
    server.selos[0] = {
      ...server.selos[0],
      pendencia: "Pendência do outro fiscal no servidor",
      version: 2,
    };

    // Ao reconectar, o servidor detecta v2 != expected_version(1) e NÃO sobrescreve
    setOnline(true);
    const syncRes = await engine.syncNow();
    expect(syncRes.conflictCount).toBe(1);
    expect(server.selos[0].pendencia).toBe("Pendência do outro fiscal no servidor");

    const conflicts = (await engine.listOutbox()).filter((o) => o.status === "conflito");
    expect(conflicts).toHaveLength(1);

    // Escolha A: Aplicar minha alteração explicitamente -> atualiza servidor para v3
    const afterApply = await engine.resolveConflictApplyMine(conflicts[0].client_op_id);
    expect(afterApply.conflictCount).toBe(0);
    expect(server.selos[0].pendencia).toBe("Pendência digitada offline");
    expect(server.selos[0].version).toBe(3);

    // Escolha B: Novo conflito e usuário escolhe Manter versão do servidor
    setOnline(false);
    const seloV3 = (await db.selos.get("selo-conflito-1"))!;
    await updateLocalSeloAndEnqueue(db, engine, seloV3, {
      data_inicio: "2026-12-01",
      data_fim: null,
      pendencia: "Outra alteração local descartável",
    });
    server.selos[0] = {
      ...server.selos[0],
      pendencia: "Versão oficial do servidor v4",
      version: 4,
    };
    setOnline(true);
    await engine.syncNow();

    const conflicts2 = (await engine.listOutbox()).filter((o) => o.status === "conflito");
    expect(conflicts2).toHaveLength(1);

    await engine.resolveConflictKeepServer(conflicts2[0].client_op_id);
    const syncedLocal = await db.selos.get("selo-conflito-1");
    expect(syncedLocal?.pendencia).toBe("Versão oficial do servidor v4");
    expect(syncedLocal?._conflict).toBeFalsy();
  });

  it("permite serviço manual semelhante somente após confirmação explícita", async () => {
    const { db: testDb, engine } = makeTestHarness();
    const payload = {
      localizacao: "Mustardinha",
      poligonal: "1",
      numero_selo: "J2",
      proprietario: "Maria",
      tipo_servico: "SERVIÇO EXTRA",
      servico: "PINTURA EXTERNA",
      quantidade: "12",
      total: "360",
      adicao: 0,
      supressao: 0,
      responsavel: "Alécio",
    };

    const first = await createLocalServicoSeloAndEnqueue(testDb, engine, payload);
    const repeatedWithoutConfirmation = await createLocalServicoSeloAndEnqueue(
      testDb,
      engine,
      payload,
    );
    const repeatedWithConfirmation = await createLocalServicoSeloAndEnqueue(testDb, engine, {
      ...payload,
      allowDuplicate: true,
    });

    expect(repeatedWithoutConfirmation.id).toBe(first.id);
    expect(repeatedWithConfirmation.id).not.toBe(first.id);
    expect(await engine.listOutbox()).toHaveLength(2);
  });

  it("5. Inclusão de novo serviço no selo, relatório agrupado e espelho automático no Google Sheets", async () => {
    testDbCounter += 1;
    const testDb = createChecklistDb(`test_checklist_${testDbCounter}`);
    const server = new InMemoryServerMock();
    const createdInSheetsCalls: Array<{ payload: Record<string, unknown>; gasUrl?: string }> = [];
    const updatedInSheetsCalls: Array<{ rowNumber: number; payload: Record<string, unknown> }> = [];

    const engine = new OfflineFirstSyncEngine({
      db: testDb,
      getTransport: () => server,
      isOnline: () => true,
      getGasUrl: () => "https://script.google.com/macros/s/AKfycbTestScript/exec",
      mirrorCreateServicoToSheets: async (payload, gasUrl) => {
        createdInSheetsCalls.push({ payload, gasUrl });
        return {
          id: "sheet-row-350",
          rowNumber: 350,
          colunaI: "J",
          colunaJ: "2",
          seloConcatenado: "J2",
          chaveConcatenada: "Mustardinha|1|J2",
          colM: { coluna: "M", titulo: "Tipo de serviço", valor: payload.tipo_servico, valorFormatado: payload.tipo_servico },
          colO: { coluna: "O", titulo: "Serviço", valor: payload.servico, valorFormatado: payload.servico },
          colP: { coluna: "P", titulo: "Qtd", valor: payload.quantidade || "0", valorFormatado: payload.quantidade || "0" },
          colQ: { coluna: "Q", titulo: "Total", valor: payload.total || "0", valorFormatado: payload.total || "0" },
          adicao: payload.adicao,
          adicaoTitulo: "Adição",
          supressao: payload.supressao,
          supressaoTitulo: "Supressão",
          dataRegistro: "05/12/2026",
          logRegistro: "ok",
        };
      },
      mirrorUpdateServicoToSheets: async (rowNumber, payload) => {
        updatedInSheetsCalls.push({ rowNumber, payload });
        return server.servicos_selos[0];
      },
    });

    const created = await createLocalServicoSeloAndEnqueue(testDb, engine, {
      localizacao: "Mustardinha",
      poligonal: "1",
      numero_selo: "J2",
      proprietario: "Maria das Graças",
      tipo_servico: "SERVIÇO EXTRA",
      servico: "PINTURA EXTERNA",
      quantidade: "12",
      total: "360",
      adicao: 4.5,
      supressao: 0,
      responsavel: "Alécio",
    });

    expect(created.adicao).toBe(4.5);
    expect(created.colO.valorFormatado).toBe("PINTURA EXTERNA");

    const syncRes1 = await engine.syncNow();
    expect(syncRes1.pendingCount).toBe(0);
    expect(syncRes1.sheetsMirrorWarning).toBeNull();
    expect(createdInSheetsCalls).toHaveLength(1);
    expect(server.servicos_selos[0].rowNumber).toBe(350);

    // Edita adição/supressão do mesmo serviço e verifica PATCH automático para a linha 350 do Google Sheets
    const savedRow = (await testDb.servicos_selos.get(created.id!))!;
    await updateLocalServicoSeloAndEnqueue(testDb, engine, savedRow, {
      modo: "somar",
      adicaoDelta: 1.5,
      supressaoDelta: 2,
      responsavel: "Alécio",
    });

    const syncRes2 = await engine.syncNow();
    expect(syncRes2.pendingCount).toBe(0);
    expect(updatedInSheetsCalls).toHaveLength(1);
    expect(updatedInSheetsCalls[0].rowNumber).toBe(350);
    expect(updatedInSheetsCalls[0].payload.modo).toBe("definir");
    expect(updatedInSheetsCalls[0].payload.adicaoValor).toBe(6);
    expect(updatedInSheetsCalls[0].payload.supressaoValor).toBe(2);

    // Verifica agrupamento do relatório por selo
    const allChanged = (await testDb.servicos_selos.toArray()).filter(
      (i) => (i.adicao ?? 0) !== 0 || (i.supressao ?? 0) !== 0,
    );
    const groups = groupServicosComAlteracao(allChanged);
    expect(groups).toHaveLength(1);
    expect(groups[0].numeroSelo).toBe("J2");
    expect(groups[0].totalAdicao).toBe(6);
    expect(groups[0].totalSupressao).toBe(2);
  });

  it("6. Filtro opcional de localização no Resumo filtra selos finalizados mantendo Resumo Total e Construtoras intactos", async () => {
    const { db } = makeTestHarness();

    await db.areas.bulkPut([
      toAreaRecord({ id: "a1", nome: "Mustardinha", construtora: "Elite", version: 1 }),
      toAreaRecord({ id: "a2", nome: "San Martin", construtora: "Elite", version: 1 }),
    ]);

    await db.selos.bulkPut([
      toSeloRecord({
        id: "s1",
        numero_selo: "A1",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-12-01",
        data_fim: "2026-12-04",
        status: "finalizado",
        pendencia: "",
        version: 1,
      }),
      toSeloRecord({
        id: "s2",
        numero_selo: "B1",
        localizacao: "San Martin",
        poligonal: "1",
        data_inicio: "2026-12-02",
        data_fim: "2026-12-05",
        status: "finalizado",
        pendencia: "",
        version: 1,
      }),
    ]);

    const resumoFiltrado = await computeOfflineResumo(db, {
      inicio: "2026-12-01",
      fim: "2026-12-10",
      construtora: "Elite",
      localizacao: "Mustardinha",
    });

    expect(resumoFiltrado.resumo.finalizados).toBe(2);
    expect(resumoFiltrado.resumo.total_selos).toBe(2);
    expect(resumoFiltrado.resumo.percentual_executado).toBe(100);
    expect(resumoFiltrado.resumo_construtoras).toHaveLength(1);
    expect(resumoFiltrado.resumo_construtoras[0].finalizados).toBe(2);
    expect(resumoFiltrado.resumo_construtoras[0].total_selos).toBe(2);
    expect(resumoFiltrado.resumo_construtoras[0].percentual_executado).toBe(100);
    expect(resumoFiltrado.finalizados).toHaveLength(1);
    expect(resumoFiltrado.finalizados[0].numero_selo).toBe("A1");
    expect(resumoFiltrado.finalizados[0].localizacao).toBe("Mustardinha");
  });

  it("7. Cadastro e edição de poligonal preservam quantidade prevista de selos no Dexie e na sincronização", async () => {
    const { db, server, engine } = makeTestHarness();

    await createLocalCadastroAndEnqueue(db, engine, {
      localizacao: "Ibura",
      poligonal: "Poligonal 1",
      construtora: "Construtora Gama",
      qtd_selos_previstos: 42,
    });

    await engine.syncNow();
    expect(server.poligonais).toHaveLength(1);
    expect(server.poligonais[0].qtd_selos_previstos).toBe(42);

    const snapshot1 = await loadLocalSnapshot(db);
    expect(snapshot1.poligonaisDetalhadas?.[0].qtd_selos_previstos).toBe(42);

    const area = snapshot1.areas[0];
    await editLocalCadastroAndEnqueue(db, engine, {
      area_id: area.id,
      localizacao_original: area.nome,
      poligonal_original: "Poligonal 1",
      localizacao: area.nome,
      poligonal: "Poligonal 1A",
      construtora: area.construtora,
      qtd_selos_previstos: 55,
    });

    const snapshot2 = await loadLocalSnapshot(db);
    expect(snapshot2.poligonaisDetalhadas?.[0].poligonal).toBe("Poligonal 1A");
    expect(snapshot2.poligonaisDetalhadas?.[0].qtd_selos_previstos).toBe(55);
  });

  it("8. Auditoria de teto (R$ 16.200), previsão de término por área/empresa e controle de prazos no celular", () => {
    const areas: AreaItem[] = [
      { id: "a1", nome: "Mustardinha", construtora: "Elite", version: 1 },
      { id: "a2", nome: "Campina do Barreto", construtora: "Multiset", version: 1 },
    ];
    const poligonais = [
      {
        id: "p1",
        area_id: "a1",
        localizacao: "Mustardinha",
        poligonal: "1",
        qtd_selos_previstos: 10,
      },
      {
        id: "p2",
        area_id: "a2",
        localizacao: "Campina do Barreto",
        poligonal: "1",
        qtd_selos_previstos: 4,
      },
    ];
    const selos: SeloItem[] = [
      // Mustardinha: 2 finalizados (duração 10d e 20d -> média 15d), início mais antigo 2026-11-01
      {
        id: "s1",
        numero_selo: "A1",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-01",
        data_fim: "2026-11-11",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "s2",
        numero_selo: "A2",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-05",
        data_fim: "2026-11-25",
        status: "finalizado",
        pendencia: "",
      },
      // Em andamento em Mustardinha: A3 (25 dias em 2026-12-01 -> Em atraso vs média 15d) e A4 (5 dias -> Dentro do prazo)
      {
        id: "s3",
        numero_selo: "A3",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-06",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s4",
        numero_selo: "A4",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-26",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const servicos: ServicoSeloItem[] = [
      {
        id: "ss-a3-1",
        rowNumber: 10,
        colunaG: "1 - Mustardinha",
        poligonalTratada: "1",
        localizacaoTratada: "Mustardinha",
        proprietario: "João Silva",
        proprietarioColuna: "H",
        colunaI: "A",
        colunaJ: "3",
        seloConcatenado: "A3",
        chaveConcatenada: "Mustardinha|1|A3",
        colM: { coluna: "M", titulo: "Tipo", valor: "COBERTURA", valorFormatado: "COBERTURA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "TELHA", valorFormatado: "TELHA" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "10000", valorFormatado: "R$ 10.000,00" },
        colW: { coluna: "W", titulo: "Valor final", valor: 12000, valorFormatado: "R$ 12.000,00" },
        valorFinal: 12000,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "01/12/2026",
        logRegistro: "",
      },
      {
        id: "ss-a3-2",
        rowNumber: 11,
        colunaG: "1 - Mustardinha",
        poligonalTratada: "1",
        localizacaoTratada: "Mustardinha",
        proprietario: "João Silva",
        proprietarioColuna: "H",
        colunaI: "A",
        colunaJ: "3",
        seloConcatenado: "A3",
        chaveConcatenada: "Mustardinha|1|A3",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "REBOCO", valorFormatado: "REBOCO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "5000", valorFormatado: "R$ 5.000,00" },
        colW: { coluna: "W", titulo: "Valor final", valor: 6500, valorFormatado: "R$ 6.500,00" },
        valorFinal: 6500,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "01/12/2026",
        logRegistro: "",
      },
      {
        id: "ss-a4-1",
        rowNumber: 12,
        colunaG: "1 - Mustardinha",
        poligonalTratada: "1",
        localizacaoTratada: "Mustardinha",
        proprietario: "Ana Costa",
        proprietarioColuna: "H",
        colunaI: "A",
        colunaJ: "4",
        seloConcatenado: "A4",
        chaveConcatenada: "Mustardinha|1|A4",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "PINTURA", valorFormatado: "PINTURA" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "8000", valorFormatado: "R$ 8.000,00" },
        colW: { coluna: "W", titulo: "Valor final", valor: 14000, valorFormatado: "R$ 14.000,00" },
        valorFinal: 14000,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "01/12/2026",
        logRegistro: "",
      },
    ];

    // 1. Auditoria do teto (R$ 16.200,00)
    const orc = computeSelosOrcamentoResumo({ servicos, selos, areas });
    expect(orc.totalAuditados).toBe(2);
    expect(orc.todosAuditados).toHaveLength(2);
    expect(orc.totalConformes).toBe(1);
    expect(orc.totalAcimaTeto).toBe(1);
    expect(orc.totalExcedente).toBe(2300);
    expect(orc.selosAcimaTeto[0].numeroSelo).toBe("A3");
    expect(orc.selosAcimaTeto[0].valorFinalTotal).toBe(18500);
    expect(orc.selosAcimaTeto[0].construtora).toBe("Elite");
    expect(orc.todosAuditados[1].numeroSelo).toBe("A4");
    expect(orc.todosAuditados[1].isAcima).toBe(false);

    // 2. Previsões de área e contrato por empresa (referência 2026-12-01: 30 dias desde 2026-11-01, 2 entregues => 15 d/selo; faltam 8 => 120 dias)
    const prev = computePrevisoesContrato({
      areas,
      poligonais,
      selos,
      referenciaHojeIso: "2026-12-01",
    });
    const elitePrev = prev.porConstrutora.find((c) => c.construtora === "Elite")!;
    expect(elitePrev.totalEstimado).toBe(10);
    expect(elitePrev.finalizados).toBe(2);
    expect(elitePrev.restantes).toBe(8);
    expect(elitePrev.tempoMedioExecucaoDias).toBe(15);
    expect(elitePrev.mediaDiasPorEntrega).toBe(15);
    expect(elitePrev.diasRestantes).toBe(120);
    expect(elitePrev.dataPrevisaoIso).toBe("2027-03-31");

    const multisetPrev = prev.porConstrutora.find((c) => c.construtora === "Multiset")!;
    expect(multisetPrev.totalEstimado).toBe(4);
    expect(multisetPrev.dataPrevisaoIso).toBeNull();

    // 3. Controle de prazos no celular (média Mustardinha = 15d)
    const prazos = computeControlePrazosSelos({
      areas,
      selos,
      referenciaHojeIso: "2026-12-01",
    });
    expect(prazos.totalEmAndamento).toBe(2);
    expect(prazos.emAtrasoCount).toBe(1);
    expect(prazos.dentroPrazoCount).toBe(1);
    expect(prazos.itens[0].numeroSelo).toBe("A3");
    expect(prazos.itens[0].statusPrazo).toBe("em_atraso");
    expect(prazos.itens[0].diferencaDias).toBe(10);
    expect(prazos.itens[1].numeroSelo).toBe("A4");
    expect(prazos.itens[1].statusPrazo).toBe("dentro_do_prazo");
  });

  it("9. Pull remoto preserva Coluna W em cache local quando servidor ainda não possui col_w_*", async () => {
    const { db, server, engine } = makeTestHarness();

    server.servicos_selos.push({
      id: "ss-remoto-1",
      rowNumber: 3116,
      colunaG: "1 - Mustardinha",
      poligonalTratada: "1",
      localizacaoTratada: "Mustardinha",
      proprietario: "Maria",
      proprietarioColuna: "H",
      colunaI: "E",
      colunaJ: "1",
      seloConcatenado: "E1",
      chaveConcatenada: "Mustardinha|1|E1",
      colM: { coluna: "M", titulo: "Tipo", valor: "HIDRÁULICAS", valorFormatado: "HIDRÁULICAS" },
      colO: { coluna: "O", titulo: "Serviço", valor: "DEMOLIÇÃO", valorFormatado: "DEMOLIÇÃO" },
      colP: { coluna: "P", titulo: "Unidade", valor: "M²", valorFormatado: "M²" },
      colQ: { coluna: "Q", titulo: "Qtd", valor: 14.35, valorFormatado: "14,35" },
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
      version: 1,
    });

    // Enriquece localmente com Coluna W (vinda da Google Sheet)
    await db.servicos_selos.put(
      toServicoSeloRecord({
        ...server.servicos_selos[0],
        colW: { coluna: "W", titulo: "Valor final", valor: 194.73, valorFormatado: "R$ 194,73" },
        valorFinal: 194.73,
      }),
    );

    // Mesmo quando o pull do servidor vem sem colW/valorFinal, o cache local preserva a Coluna W
    await engine.syncNow();
    const saved = await db.servicos_selos.get("ss-remoto-1");
    expect(saved?.valorFinal).toBe(194.73);
    expect(saved?.colW?.valorFormatado).toBe("R$ 194,73");
  });

  it("10. Teto Orçamentário resolve construtora e status mesmo com poligonal 'Poligonal 1' vs '1', selo_id ou colunaG", () => {
    const areas: AreaItem[] = [
      { id: "a-cb", nome: "Campina do Barreto", construtora: "Multiset", version: 1 },
      { id: "a-mu", nome: "Mustardinha", construtora: "Elite", version: 1 },
    ];
    const selos: SeloItem[] = [
      {
        id: "s-cb-12",
        area_id: "a-cb",
        numero_selo: "012",
        localizacao: "Campina do Barreto",
        poligonal: "Poligonal 1",
        data_inicio: "2026-11-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-mu-h6",
        area_id: "a-mu",
        numero_selo: "H6",
        localizacao: "Mustardinha",
        poligonal: "Poligonal 1",
        data_inicio: "2026-11-16",
        data_fim: "2026-12-02",
        status: "finalizado",
        pendencia: "",
      },
    ];

    const servicos: ServicoSeloItem[] = [
      // Caso 1: poligonalTratada = "1" vs Selo.poligonal = "Poligonal 1" + colunaG = "1 - Campina do Barreto" sem localizacaoTratada
      {
        id: "ss-1",
        rowNumber: 50,
        colunaG: "1 - Campina do Barreto",
        poligonalTratada: "1",
        localizacaoTratada: "",
        proprietario: "Alcione Mário",
        colunaI: "0",
        colunaJ: "12",
        seloConcatenado: "012",
        chaveConcatenada: "Campina do Barreto|1|012",
        colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
        colO: { coluna: "O", titulo: "Serviço", valor: "CERÂMICA", valorFormatado: "CERÂMICA" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "15000", valorFormatado: "15000" },
        valorFinal: 15894.38,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      },
      // Caso 2: sem localizacaoTratada e sem colunaG, mas com selo_id vinculado ao selo H6
      {
        id: "ss-2",
        selo_id: "s-mu-h6",
        rowNumber: 51,
        colunaG: "",
        poligonalTratada: "",
        localizacaoTratada: "",
        proprietario: "",
        colunaI: "H",
        colunaJ: "6",
        seloConcatenado: "H6",
        chaveConcatenada: "",
        colM: { coluna: "M", titulo: "Tipo", valor: "COBERTURA", valorFormatado: "COBERTURA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "TELHADO", valorFormatado: "TELHADO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "19005", valorFormatado: "19005" },
        valorFinal: 19005.02,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      },
    ];

    const res = computeSelosOrcamentoResumo({ servicos, selos, areas });
    expect(res.totalAuditados).toBe(2);

    const itemH6 = res.todosAuditados.find((x) => x.numeroSelo === "H6")!;
    expect(itemH6.localizacao).toBe("Mustardinha");
    expect(itemH6.construtora).toBe("Elite");
    expect(itemH6.status).toBe("finalizado");

    const item012 = res.todosAuditados.find((x) => x.numeroSelo === "012")!;
    expect(item012.localizacao).toBe("Campina do Barreto");
    expect(item012.construtora).toBe("Multiset");
    expect(item012.status).toBe("em_andamento");
  });

  it("11. Geração de PDFs de Previsões & Prazos (todos/atraso/no prazo) e Teto Orçamentário (auditados/conformes/acima)", () => {
    const areas: AreaItem[] = [
      { id: "a1", nome: "Mustardinha", construtora: "Elite", version: 1 },
    ];
    const selos: SeloItem[] = [
      {
        id: "s-fin",
        numero_selo: "A1",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-01",
        data_fim: "2026-11-11",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "s-atraso",
        numero_selo: "A2",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-ok",
        numero_selo: "A3",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-11-28",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];
    const servicos: ServicoSeloItem[] = [
      {
        id: "ss-ok",
        rowNumber: 1,
        localizacaoTratada: "Mustardinha",
        poligonalTratada: "1",
        proprietario: "Maria",
        colunaI: "A",
        colunaJ: "3",
        seloConcatenado: "A3",
        chaveConcatenada: "Mustardinha|1|A3",
        colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
        colO: { coluna: "O", titulo: "Serviço", valor: "PISO", valorFormatado: "PISO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "12000", valorFormatado: "12000" },
        valorFinal: 12000,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      },
      {
        id: "ss-acima",
        rowNumber: 2,
        localizacaoTratada: "Mustardinha",
        poligonalTratada: "1",
        proprietario: "João",
        colunaI: "A",
        colunaJ: "2",
        seloConcatenado: "A2",
        chaveConcatenada: "Mustardinha|1|A2",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "REBOCO", valorFormatado: "REBOCO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "19500", valorFormatado: "19500" },
        valorFinal: 19500,
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      },
    ];

    const prazos = computeControlePrazosSelos({
      areas,
      selos,
      referenciaHojeIso: "2026-12-01",
    });
    const previsoes = computePrevisoesContrato({
      areas,
      poligonais: [],
      selos,
      referenciaHojeIso: "2026-12-01",
    });
    const orcamento = computeSelosOrcamentoResumo({ servicos, selos, areas });

    expect(orcamento.selosConformes).toHaveLength(1);
    expect(orcamento.selosConformes[0].numeroSelo).toBe("A3");
    expect(orcamento.selosAcimaTeto).toHaveLength(1);
    expect(orcamento.selosAcimaTeto[0].numeroSelo).toBe("A2");

    for (const opt of ["todos", "em_atraso", "dentro_do_prazo"] as const) {
      const pdf = buildPrazosPdf({
        controlePrazos: prazos,
        previsoesContrato: previsoes,
        incluirPrevisoes: true,
        filtroPrazo: opt,
        construtoraFiltro: "",
      });
      expect(pdf.blob.size).toBeGreaterThan(500);
      expect(pdf.filename).toContain(opt);
    }

    const tetoOpts = [
      { opt: "todos" as const, itens: orcamento.todosAuditados },
      { opt: "conformes" as const, itens: orcamento.selosConformes },
      { opt: "acima" as const, itens: orcamento.selosAcimaTeto },
    ];
    for (const entry of tetoOpts) {
      const pdf = buildTetoOrcamentoPdf({
        orcamentoResumo: orcamento,
        itens: entry.itens,
        filtroTeto: entry.opt,
        tetoValor: SELO_TETO_ORCAMENTO,
        construtoraFiltro: "",
      });
      expect(pdf.blob.size).toBeGreaterThan(500);
      expect(pdf.filename).toContain(entry.opt);
    }
  });

  it("12. toServicoSeloRecord não grava seloAbaSelos aninhado e queryOfflineServicosAlterados retorna apenas serviços alterados", async () => {
    const db = createChecklistDb(`test-opt-${Date.now()}-${Math.random()}`);
    await db.selos.put(
      toSeloRecord({
        id: "s-opt-1",
        numero_selo: "B10",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-12-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
    );

    const recSemAlteracao = toServicoSeloRecord({
      id: "ss-sem-alt",
      rowNumber: 10,
      localizacaoTratada: "Mustardinha",
      poligonalTratada: "1",
      proprietario: "João",
      colunaI: "B",
      colunaJ: "10",
      seloConcatenado: "B10",
      chaveConcatenada: "Mustardinha|1|B10",
      colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
      colO: { coluna: "O", titulo: "Serviço", valor: "CERÂMICA", valorFormatado: "CERÂMICA" },
      colP: { coluna: "P", titulo: "Qtd", valor: "10", valorFormatado: "10" },
      colQ: { coluna: "Q", titulo: "Total", valor: "500", valorFormatado: "500" },
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
      seloAbaSelos: {
        id: "s-opt-1",
        numero_selo: "B10",
        localizacao: "Mustardinha",
        poligonal: "1",
        data_inicio: "2026-12-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    });

    expect("seloAbaSelos" in recSemAlteracao).toBe(false);

    const recComAlteracao = toServicoSeloRecord({
      ...recSemAlteracao,
      id: "ss-com-alt",
      rowNumber: 11,
      adicao: 2.5,
      supressao: 0,
    });

    await db.servicos_selos.bulkPut([recSemAlteracao, recComAlteracao]);

    const alterados = await queryOfflineServicosAlterados(db);
    expect(alterados).toHaveLength(1);
    expect(alterados[0].id).toBe("ss-com-alt");

    const buscados = await queryOfflineServicosSelos(db, {
      localizacao: "Mustardinha",
      poligonal: "1",
      selo: "B10",
    });
    expect(buscados.itens).toHaveLength(2);
    expect(buscados.itens[0].seloAbaSelos?.numero_selo).toBe("B10");

    const grouped = groupServicosComAlteracao(alterados);
    expect(grouped).toHaveLength(1);
    expect(grouped[0].itens).toHaveLength(1);
  });

  it("13. searchGlobalSelos lista todas as áreas com mesmo número de selo para desambiguação e prioriza em andamento", () => {
    const areas: AreaItem[] = [
      { id: "a1", nome: "Campina do Barreto", construtora: "Multiset", version: 1 },
      { id: "a2", nome: "Mustardinha", construtora: "Elite", version: 1 },
      { id: "a3", nome: "Dois Unidos I", construtora: "Multiset", version: 1 },
    ];
    const selos: SeloItem[] = [
      {
        id: "s-fin",
        numero_selo: "012",
        localizacao: "Mustardinha",
        poligonal: "Poligonal 2",
        data_inicio: "2026-10-01",
        data_fim: "2026-10-20",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "s-open",
        numero_selo: "012",
        localizacao: "Campina do Barreto",
        poligonal: "Poligonal 1",
        data_inicio: "2026-11-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-prefix",
        numero_selo: "012A",
        localizacao: "Dois Unidos I",
        poligonal: "Poligonal 1",
        data_inicio: "2026-11-15",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-del",
        numero_selo: "012",
        localizacao: "Dois Unidos I",
        poligonal: "Poligonal 3",
        data_inicio: "2026-11-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        deleted_at: "2026-11-20T00:00:00Z",
      },
    ];

    const matches = searchGlobalSelos({ query: "012", selos, areas });
    expect(matches).toHaveLength(3);
    // Exato + em andamento primeiro
    expect(matches[0].selo.id).toBe("s-open");
    expect(matches[0].construtora).toBe("Multiset");
    // Exato + finalizado antes de prefixo parcial
    expect(matches[1].selo.id).toBe("s-fin");
    expect(matches[1].construtora).toBe("Elite");
    // Prefixo parcial por último
    expect(matches[2].selo.id).toBe("s-prefix");
  });

  it("converte planilha Excel (modelo Laudo) para serviços selos com colunas T-X, fórmulas e evita duplicidade", async () => {
    const matrix: unknown[][] = [
      ["Planilha de serviços — Laudo 6027"],
      [],
      [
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
      ],
      [
        "6027",
        "04/11/2025",
        "Adriana Laurentino Pereira",
        "033.797.734-84",
        "RECIFE",
        "Passarinho",
        "2 — Alto da Bica",
        "2",
        "I",
        "18",
        "448415996",
        "1",
        "FACHADA",
        "COMP.11",
        "PLACA DE IDENTIFICAÇÃO",
        "UN",
        "1,000",
        "26,49",
        "26,49",
      ],
      [
        "6027",
        "04/11/2025",
        "Adriana Laurentino Pereira",
        "033.797.734-84",
        "RECIFE",
        "Passarinho",
        "2 — Alto da Bica",
        "2",
        "I",
        "18",
        "448415996",
        "2",
        "PINTURA EM PAREDES EXTERNAS",
        "88489",
        "PINTURA LÁTEX ACRÍLICA PREMIUM",
        "M²",
        "15,000",
        "16,43",
        "246,45",
      ],
    ];

    const parsedFile1 = parseServicosRowsFromMatrix(matrix, "laudo_6027.xlsx");
    expect(parsedFile1).toHaveLength(2);
    expect(parsedFile1[0].poligonalTratada).toBe("2");
    expect(parsedFile1[0].localizacaoTratada).toBe("Alto da Bica");
    expect(parsedFile1[0].seloConcatenado).toBe("I18");
    expect(parsedFile1[0].adicao).toBe(0);
    expect(parsedFile1[0].supressao).toBe(0);
    expect(parsedFile1[0].saldo).toBe(1);
    expect(parsedFile1[0].valorFinal).toBe(26.49);
    expect(parsedFile1[1].saldo).toBe(15);
    expect(parsedFile1[1].valorFinal).toBe(246.45);

    // Simula que o item 1 já está ativo no Supabase/app e que o mesmo arquivo foi selecionado 2x no lote
    const parsedFile2 = parseServicosRowsFromMatrix(matrix, "laudo_6027_copia.xlsx");
    const classified = classifyBatchDuplicates(
      [...parsedFile1, ...parsedFile2],
      [
        {
          localizacao_tratada: "Alto da Bica",
          poligonal_tratada: "2",
          selo_concatenado: "I18",
          col_m_valor: "FACHADA",
          col_o_valor: "PLACA DE IDENTIFICAÇÃO",
          col_p_titulo: "Unidade medida",
          col_p_valor: "UN",
          col_q_titulo: "Quantidade",
          col_q_valor: "1",
        },
      ],
    );

    // Com a trava de versão ativa no lote, toda a cópia `laudo_6027_copia.xlsx` é bloqueada como duplicado no lote:
    // Item 1 (arquivo 1) -> duplicado no banco; Item 2 (arquivo 1) -> novo; Itens 1 e 2 (cópia) -> duplicados no lote
    expect(classified.novos).toHaveLength(1);
    expect(classified.novos[0].servico).toBe("PINTURA LÁTEX ACRÍLICA PREMIUM");
    expect(classified.duplicadosBanco).toHaveLength(1);
    expect(classified.duplicadosLote).toHaveLength(2);
    expect(classified.versionConflicts).toHaveLength(1);

    // Verifica que a exportação .xlsx gera aba 'serviços selos' com colunas T-X e fórmulas reais nas colunas V e W
    const bytes = await buildServicosSelosWorkbookBytes(classified.novos);
    const XLSX = await import("xlsx");
    const wb = XLSX.read(bytes, { type: "array" });
    expect(wb.SheetNames).toContain("serviços selos");
    const ws = wb.Sheets["serviços selos"];
    expect(ws.T1.v).toBe("Adição");
    expect(ws.U1.v).toBe("Supressão");
    expect(ws.V1.v).toBe("Saldo");
    expect(ws.W1.v).toBe("Valor final");
    expect(ws.X1.v).toBe("Log alteração");
    expect(ws.V2.f).toBe("Q2+T2-U2");
    expect(ws.W2.f).toBe("V2*R2");
    expect(ws.W2.v).toBeCloseTo(246.45, 2);
  });

  it("sinaliza corretamente os limites de capacidade de 500 MB do Supabase", () => {
    const ok = evaluateStorageCapacity(120 * 1024 * 1024, SUPABASE_FREE_LIMIT_BYTES);
    expect(ok.status).toBe("ok");
    expect(ok.percentUsed).toBeCloseTo(24, 1);

    const warn = evaluateStorageCapacity(390 * 1024 * 1024, SUPABASE_FREE_LIMIT_BYTES);
    expect(warn.status).toBe("atencao");
    expect(warn.percentUsed).toBeCloseTo(78, 1);

    const crit = evaluateStorageCapacity(465 * 1024 * 1024, SUPABASE_FREE_LIMIT_BYTES);
    expect(crit.status).toBe("critico");
    expect(crit.percentUsed).toBeCloseTo(93, 1);
    expect(crit.estimatedRemainingServicosRows).toBeGreaterThan(0);
  });

  it("concilia planilha RNL2 (abas R2 LOTE): filtra datas, faz De-Para de comunidades, ignora poligonal errada e preserva regra do app", () => {
    expect(isR2LoteSheetName("R2 LOTE 1")).toBe(true);
    expect(isR2LoteSheetName("R2 LOTE 2")).toBe(true);
    expect(isR2LoteSheetName("RNL2 - CONTROLE GERAL")).toBe(false);

    // Simula matriz da aba R2 LOTE 2 com colunas ocultas I..L entre H (UNIDADE) e M (DATA DE INÍCIO)
    const matrix: unknown[][] = [
      ["REFORMA NO LAR II - LOTE 02"],
      ["DADOS", "", "", "", "", "", "", "", "", "", "", "", "STATUS OBRA"],
      [
        "LOTE / SETOR",
        "CONSTRUTOR",
        "COMUNIDADE",
        "SELO",
        "POLIGONAL",
        "SETOR",
        "QUADRA",
        "UNIDADE",
        "",
        "",
        "",
        "",
        "DATA DE INÍCIO",
        "DATA DE CONCLUSÃO",
        "PRAZO",
        "STATUS",
      ],
      // 1. Igual ao app (A1 na Favela de Plástico, mas planilha com poligonal errada "9")
      ["2", "ELITE", "Favela de Plástico / Res. Dois Irmãos", "A1", "9", "5", "A", "1", "", "", "", "", "10/06/2026", "23/07/2026", "", "Finalizada"],
      // 2. Complemento de conclusão (A3 no app está em_andamento sem data_fim)
      ["2", "ELITE", "Favela de Plástico / Res. Dois Irmãos", "A3", "1", "5", "A", "3", "", "", "", "", "26/05/2026", "23/07/2026", "", "Finalizada"],
      // 3. Divergente (O1 no app tem outra data_inicio -> app prevalece por padrão)
      ["2", "ELITE", "Alto da Telha", "O1", "1", "5", "O", "1", "", "", "", "", "01/08/2026", "", "", "Em execução"],
      // 4. Novo selo com apenas data de conclusão preenchida
      ["2", "ELITE", "Alto da Telha", "F9", "2", "5", "F", "9", "", "", "", "", "", "15/10/2026", "", "Finalizada"],
      // 5. Sem data de início nem conclusão -> deve ser descartado
      ["2", "ELITE", "Alto da Telha", "F10", "2", "5", "F", "10", "", "", "", "", "", "", "", "Não iniciada"],
      // 6. Selo repetido em 2 poligonais da mesma área (ambíguo se poligonal da planilha não bater)
      ["2", "ELITE", "Alto da Telha", "B1", "8", "5", "B", "1", "", "", "", "", "12/09/2026", "", "", "Em execução"],
    ];

    const parsed = parseAcompanhamentoRowsFromMatrix(matrix, "R2 LOTE 2");
    expect(parsed.totalScannedRows).toBe(6);
    expect(parsed.skippedNoDatesCount).toBe(1);
    expect(parsed.rows).toHaveLength(5);
    expect(parsed.rows.find((r) => r.selo === "F9")?.somenteConclusao).toBe(true);

    const areas: AreaItem[] = [
      { id: "area-fp", nome: "Favela de plástico - Corrego Genipapo", construtora: "Elite", version: 1 },
      { id: "area-at", nome: "Alto da Telha", construtora: "Elite", version: 1 },
    ];
    const poligonaisPorArea: Record<string, string[]> = {
      "favela de plastico - corrego genipapo": ["Poligonal 1"],
      "alto da telha": ["Poligonal 1", "Poligonal 2"],
    };
    const selos: SeloItem[] = [
      {
        id: "s-a1",
        area_id: "area-fp",
        numero_selo: "A1",
        localizacao: "Favela de plástico - Corrego Genipapo",
        poligonal: "Poligonal 1",
        data_inicio: "2026-06-10",
        data_fim: "2026-07-23",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "s-a3",
        area_id: "area-fp",
        numero_selo: "A3",
        localizacao: "Favela de plástico - Corrego Genipapo",
        poligonal: "Poligonal 1",
        data_inicio: "2026-05-26",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-o1",
        area_id: "area-at",
        numero_selo: "O1",
        localizacao: "Alto da Telha",
        poligonal: "Poligonal 1",
        data_inicio: "2026-07-15",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-b1-p1",
        area_id: "area-at",
        numero_selo: "B1",
        localizacao: "Alto da Telha",
        poligonal: "Poligonal 1",
        data_inicio: "2026-09-12",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "s-b1-p2",
        area_id: "area-at",
        numero_selo: "B1",
        localizacao: "Alto da Telha",
        poligonal: "Poligonal 2",
        data_inicio: "2026-09-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const mappings = buildCommunityMappings({
      rows: parsed.rows,
      areas,
      savedAliases: {},
    });
    const fpMap = mappings.find((m) => m.comunidadePlanilha.includes("Favela de Plástico"))!;
    expect(fpMap.mappedAreaName).toBe("Favela de plástico - Corrego Genipapo");
    expect(fpMap.confidence).toBe("sugerido");

    const mapDict: Record<string, string | null> = {};
    for (const m of mappings) mapDict[m.comunidadeKey] = m.mappedAreaName;

    const reconciled = reconcileAcompanhamentoSelos({
      rows: parsed.rows,
      areas,
      poligonaisPorArea,
      selos,
      communityMappingByKey: mapDict,
    });

    const rowA1 = reconciled.find((r) => r.selo === "A1")!;
    expect(rowA1.reconciliationStatus).toBe("igual_app");
    expect(rowA1.poligonalFinal).toBe("Poligonal 1");
    expect(rowA1.poligonalDivergente).toBe(true);
    expect(rowA1.selectedForSync).toBe(false);
    expect(rowA1.colunaA).toBe("2");
    expect(parsed.colunaAByComunidadeKey[rowA1.comunidadeKey]?.value).toBe("2");

    const rowA3 = reconciled.find((r) => r.selo === "A3")!;
    expect(rowA3.reconciliationStatus).toBe("complemento_conclusao");
    expect(rowA3.effectiveDataFim).toBe("2026-07-23");
    expect(rowA3.selectedForSync).toBe(false);

    const rowO1 = reconciled.find((r) => r.selo === "O1")!;
    expect(rowO1.reconciliationStatus).toBe("divergente_app_prevalece");
    expect(rowO1.effectiveDataInicio).toBe("2026-07-15");
    expect(rowO1.selectedForSync).toBe(false);

    const rowF9 = reconciled.find((r) => r.selo === "F9")!;
    expect(rowF9.reconciliationStatus).toBe("novo_no_app");
    expect(rowF9.poligonalFinal).toBe("Poligonal 2");
    expect(rowF9.effectiveDataInicio).toBe("2026-10-15");
    expect(rowF9.effectiveDataFim).toBe("2026-10-15");
    // RNL2 opera apenas como referência por padrão: novos selos nunca vêm pré-marcados
    expect(rowF9.selectedForSync).toBe(false);

    const rowB1 = reconciled.find((r) => r.selo === "B1")!;
    expect(rowB1.reconciliationStatus).toBe("ambiguo_poligonal");
    expect(rowB1.candidateSelos).toHaveLength(2);
    expect(rowB1.selectedForSync).toBe(false);

    // Após escolher manualmente a Poligonal 1 para B1, desambigua e reconhece igual_app
    const resolvedB1 = reconcileAcompanhamentoSelos({
      rows: parsed.rows,
      areas,
      poligonaisPorArea,
      selos,
      communityMappingByKey: mapDict,
      polyOverrideByRowKey: { [rowB1.rowKey]: "Poligonal 1" },
    }).find((r) => r.selo === "B1")!;
    expect(resolvedB1.reconciliationStatus).toBe("igual_app");
    expect(resolvedB1.poligonalFinal).toBe("Poligonal 1");
  });

  it("RNL2: bloqueia área sem poligonal definida (sem inventar Poligonal 1), propaga Coluna A mesclada e lê Drive IDs", () => {
    const sheets = buildAcompanhamentoFromMatrices("RNL2 - LOTES.xlsx", [
      { name: "RESUMO GERAL", matrix: [["IGNORAR"]] },
      {
        name: "R2 LOTE 1",
        matrix: [
          ["LOTE / SETOR", "CONSTRUTOR", "COMUNIDADE", "SELO", "POLIGONAL", "DATA DE INÍCIO", "DATA DE CONCLUSÃO"],
          ["LOTE 01 - OS 12", "ELITE", "Alto da Bica", "A10", "", "10/08/2026", ""],
          ["", "ELITE", "Alto da Bica", "A11", "", "11/08/2026", "20/08/2026"],
        ],
      },
    ]);
    expect(sheets.sheetsRead).toEqual(["R2 LOTE 1"]);
    expect(sheets.rows).toHaveLength(2);
    expect(sheets.rows[1].colunaA).toBe("LOTE 01 - OS 12");
    expect(sheets.colunaAByComunidadeKey["alto da bica"]?.value).toBe("LOTE 01 - OS 12");

    const areas: AreaItem[] = [
      { id: "area-ab", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1, rnl2_coluna_a: "LOTE 01 - OS 12" },
    ];
    expect(toAreaRecord(areas[0]).rnl2_coluna_a).toBe("LOTE 01 - OS 12");

    const selos: SeloItem[] = [
      {
        id: "s-a11",
        area_id: "area-ab",
        numero_selo: "A11",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "Poligonal 2",
        data_inicio: "",
        data_fim: "2026-08-20",
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const mappings = buildCommunityMappings({ rows: sheets.rows, areas, savedAliases: {} });
    const mapDict: Record<string, string | null> = {};
    for (const m of mappings) mapDict[m.comunidadeKey] = m.mappedAreaName;
    expect(mapDict["alto da bica"]).toBe("Alto da bica - Passarinho");

    const reconciled = reconcileAcompanhamentoSelos({
      rows: sheets.rows,
      areas,
      poligonaisPorArea: { "alto da bica - passarinho": ["Poligonal 1", "Poligonal 2"] },
      selos,
      communityMappingByKey: mapDict,
    });

    // A10 não existe no app e está sem poligonal na RNL2 -> nunca inventa "Poligonal 1"
    const rowA10 = reconciled.find((r) => r.selo === "A10")!;
    expect(rowA10.reconciliationStatus).toBe("sem_poligonal");
    expect(rowA10.poligonalFinal).toBe("");
    expect(rowA10.selectedForSync).toBe(false);

    // A11 já existe como único selo da área com data_inicio vazia -> permite complementar apenas início vazio
    const rowA11 = reconciled.find((r) => r.selo === "A11")!;
    expect(rowA11.reconciliationStatus).toBe("complemento_conclusao");
    expect(rowA11.effectiveDataInicio).toBe("2026-08-11");
    expect(rowA11.effectiveDataFim).toBe("2026-08-20");

    // Após o usuário definir manualmente a poligonal para A10, destrava como novo_no_app (ainda desmarcado)
    const resolvedA10 = reconcileAcompanhamentoSelos({
      rows: sheets.rows,
      areas,
      poligonaisPorArea: { "alto da bica - passarinho": ["Poligonal 1", "Poligonal 2"] },
      selos,
      communityMappingByKey: mapDict,
      polyOverrideByRowKey: { [rowA10.rowKey]: "Poligonal 2" },
    }).find((r) => r.selo === "A10")!;
    expect(resolvedA10.reconciliationStatus).toBe("novo_no_app");
    expect(resolvedA10.poligonalFinal).toBe("Poligonal 2");
    expect(resolvedA10.selectedForSync).toBe(false);

    expect(extractRnl2DriveFileId("https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz123456/edit#gid=0")).toBe(
      "1AbCdEfGhIjKlMnOpQrStUvWxYz123456",
    );
    expect(extractRnl2DriveFileId("https://drive.google.com/file/d/9ZyXwVuTsRqPoNmLkJiHgFeDcBa654321/view")).toBe(
      "9ZyXwVuTsRqPoNmLkJiHgFeDcBa654321",
    );
  });

  it("RNL2: define Lote pelo cruzamento Construtora + Localização e herda poligonal única já implantada na área", () => {
    const sheets = buildAcompanhamentoFromMatrices("RNL2 - LOTES.xlsx", [
      {
        name: "R2 LOTE 1",
        matrix: [
          ["LOTE / SETOR", "CONSTRUTOR", "COMUNIDADE", "SELO", "POLIGONAL", "DATA DE INÍCIO", "DATA DE CONCLUSÃO"],
          ["1", "ELITE", "Comunidade Norte", "A1", "", "05/09/2026", ""],
          ["2", "ELITE", "Comunidade Sul", "B2", "", "06/09/2026", ""],
          ["", "ELITE", "Comunidade Sul", "B3", "", "07/09/2026", ""],
          ["5", "OUTRA", "Comunidade Sul", "C1", "", "08/09/2026", ""],
        ],
      },
    ]);

    const areas: AreaItem[] = [
      { id: "area-norte", nome: "Comunidade Norte", construtora: "Elite Engenharia", version: 1 },
      { id: "area-sul-elite", nome: "Comunidade Sul", construtora: "Elite Engenharia", version: 1, rnl2_coluna_a: "2" },
    ];

    const mappings = buildCommunityMappings({
      rows: sheets.rows,
      areas,
      savedAliases: {},
      colunaAByComunidadeKey: sheets.colunaAByComunidadeKey,
      colunaAByPairKey: sheets.colunaAByPairKey,
    });

    const sulEliteMap = mappings.find(
      (m) => m.comunidadeKey === "comunidade sul" && m.construtoraPlanilha === "ELITE",
    )!;
    const sulOutraMap = mappings.find(
      (m) => m.comunidadeKey === "comunidade sul" && m.construtoraPlanilha === "OUTRA",
    )!;
    expect(sulEliteMap.colunaAPlanilha).toBe("1".replace("1", "2"));
    expect(sulOutraMap.colunaAPlanilha).toBe("5");
    expect(sheets.rows.find((r) => r.selo === "B3")?.colunaA).toBe("2");

    const mapDict: Record<string, string | null> = {};
    for (const m of mappings) mapDict[m.mappingKey] = m.mappedAreaName;

    const reconciled = reconcileAcompanhamentoSelos({
      rows: sheets.rows.filter((r) => r.construtora === "ELITE"),
      areas,
      poligonaisPorArea: {
        "comunidade norte": ["Poligonal 3"], // 1 poligonal já implantada -> localização associada traz ela
        "comunidade sul": [], // 0 poligonais implantadas -> nunca inventa "Poligonal 1"
      },
      selos: [],
      communityMappingByKey: mapDict,
    });

    const rowNorte = reconciled.find((r) => r.selo === "A1")!;
    expect(rowNorte.effectiveColunaA).toBe("1");
    expect(rowNorte.poligonalFinal).toBe("Poligonal 3");
    expect(rowNorte.poligonalDaAreaImplantada).toBe(true);
    expect(rowNorte.reconciliationStatus).toBe("novo_no_app");
    expect(rowNorte.selectedForSync).toBe(false);

    const rowSul = reconciled.find((r) => r.selo === "B2")!;
    expect(rowSul.effectiveColunaA).toBe("2");
    expect(rowSul.poligonalFinal).toBe("");
    expect(rowSul.reconciliationStatus).toBe("sem_poligonal");
  });

  it("RNL2: resolves ambiguous seal matches only after explicit candidate confirmation", () => {
    const parsed = buildAcompanhamentoFromMatrices("RNL2.xlsx", [
      {
        name: "R2 LOTE 2",
        matrix: [
          ["LOTE / SETOR", "CONSTRUTORA", "COMUNIDADE", "SELO", "POLIGONAL", "DATA DE INÍCIO", "DATA DE CONCLUSÃO"],
          ["2", "ELITE", "Alto da Bica", "A14", "", "12/08/2026", ""],
        ],
      },
    ]);
    const row = parsed.rows[0];
    const areas: AreaItem[] = [
      { id: "area-bica", nome: "Alto da Bica", construtora: "Elite" },
    ];
    const selos: SeloItem[] = [
      {
        id: "selo-bica-1",
        numero_selo: "A14",
        localizacao: "Alto da Bica",
        poligonal: "Poligonal 1",
        data_inicio: "2026-08-12",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-bica-2",
        numero_selo: "A14",
        localizacao: "Alto da Bica",
        poligonal: "Poligonal 2",
        data_inicio: "2026-08-12",
        data_fim: "2026-11-20",
        status: "finalizado",
        pendencia: "",
      },
    ];
    const baseParams = {
      rows: parsed.rows,
      areas,
      poligonaisPorArea: { "alto da bica": ["Poligonal 1", "Poligonal 2"] },
      selos,
      communityMappingByKey: { [row.pairKey]: "Alto da Bica" },
    };

    const ambiguous = reconcileAcompanhamentoSelos(baseParams);
    expect(ambiguous[0].reconciliationStatus).toBe("ambiguo_poligonal");
    expect(ambiguous[0].selectedForSync).toBe(false);

    const confirmed = reconcileAcompanhamentoSelos({
      ...baseParams,
      candidateOverrideByRowKey: { [ambiguous[0].rowKey]: "selo-bica-2" },
    });
    expect(confirmed[0].appSelo?.id).toBe("selo-bica-2");
    expect(confirmed[0].reconciliationStatus).toBe("divergente_app_prevalece");
    expect(confirmed[0].selectedForSync).toBe(false);
  });

  it("queryOfflineServicosSelos cruza corretamente '1' com 'Poligonal 1' e variações de hífen", async () => {
    const { db } = makeTestHarness();
    await db.selos.put(
      toSeloRecord({
        id: "s-avenca-a2",
        numero_selo: "A2",
        localizacao: "Avenca - Alto José Pinho",
        poligonal: "Poligonal 1",
        data_inicio: "2026-11-20",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
    );
    await db.servicos_selos.put(
      toServicoSeloRecord({
        id: "ss-avenca-1",
        rowNumber: 20,
        colunaG: "1 — Avenca - Alto José Pinho",
        poligonalTratada: "Poligonal 1",
        localizacaoTratada: "Avenca - Alto José Pinho",
        proprietario: "José",
        colunaI: "A",
        colunaJ: "2",
        seloConcatenado: "A2",
        chaveConcatenada: "Avenca - Alto José Pinho|1|A2",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "PINTURA", valorFormatado: "PINTURA" },
        colP: { coluna: "P", titulo: "Qtd", valor: "10", valorFormatado: "10" },
        colQ: { coluna: "Q", titulo: "Total", valor: "500", valorFormatado: "500" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      }),
    );

    const res = await queryOfflineServicosSelos(db, {
      localizacao: "Avenca- Alto José Pinho",
      poligonal: "1",
      selo: "A2",
      apenasCruzados: true,
    });
    expect(res.itens).toHaveLength(1);
    expect(res.itens[0].id).toBe("ss-avenca-1");

    const selectedByAudit = await queryOfflineServicosSelos(db, {
      localizacao: "Outra localização",
      poligonal: "9",
      selo: "B99",
      apenasCruzados: true,
      servicoIds: ["ss-avenca-1"],
    });
    expect(selectedByAudit.itens).toHaveLength(1);
    expect(selectedByAudit.itens[0].id).toBe("ss-avenca-1");
    expect(selectedByAudit.itens[0].cruzadoComSelos).toBe(true);
  });

  it("extrai último texto após hífens da Coluna G (Poligonal) preservando áreas oficiais com hífen", () => {
    const known = ["Rua Vasco da Gama", "Vila Um Por Todos", "Alto da bica - Passarinho"];

    const vasco = parseColunaGWithNucleo("2 — Vasco da Gama II - Rua Vasco da Gama", "", known);
    expect(vasco.poligonalTratada).toBe("2");
    expect(vasco.localizacaoTratada).toBe("Rua Vasco da Gama");

    const umPorTodos = parseColunaGWithNucleo("1 - Vasco da Gama I - Vila Um Por Todos", "", known);
    expect(umPorTodos.poligonalTratada).toBe("1");
    expect(umPorTodos.localizacaoTratada).toBe("Vila Um Por Todos");

    const unknownThreeParts = parseColunaGWithNucleo("3 — Núcleo Sul - Comunidade Nova", "");
    expect(unknownThreeParts.poligonalTratada).toBe("3");
    expect(unknownThreeParts.localizacaoTratada).toBe("Comunidade Nova");

    const hyphenatedOfficial = parseColunaGWithNucleo("2 — Alto da bica - Passarinho", "", known);
    expect(hyphenatedOfficial.poligonalTratada).toBe("2");
    expect(hyphenatedOfficial.localizacaoTratada).toBe("Alto da bica - Passarinho");
  });

  it("resolve construtora e status de selos com nomes compostos no Teto Orçamentário", () => {
    const areas: AreaItem[] = [
      { id: "a1", nome: "Dois Carneiros", construtora: "Construtora Alpha", version: 1 },
      { id: "a2", nome: "Rua Vasco da Gama", construtora: "Construtora Beta", version: 1 },
    ];
    const selos: SeloItem[] = [
      {
        id: "s1",
        area_id: "a1",
        numero_selo: "D54",
        localizacao: "Dois Carneiros",
        poligonal: "Poligonal 2",
        data_inicio: "2026-10-01",
        data_fim: "2026-11-05",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "s2",
        area_id: "a2",
        numero_selo: "B12",
        localizacao: "Rua Vasco da Gama",
        poligonal: "Poligonal 2",
        data_inicio: "2026-10-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];
    const servicos: ServicoSeloItem[] = [
      {
        id: "ss-1",
        rowNumber: 1,
        colunaG: "2 - Morro do Pilar / Dois Carneiros",
        poligonalTratada: "2",
        localizacaoTratada: "Morro do Pilar / Dois Carneiros",
        proprietario: "João",
        colunaI: "D",
        colunaJ: "54",
        seloConcatenado: "D54",
        chaveConcatenada: "Morro do Pilar / Dois Carneiros|2|D54",
        colM: { coluna: "M", titulo: "Tipo", valor: "COBERTA", valorFormatado: "COBERTA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "TELHADO", valorFormatado: "TELHADO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "10000", valorFormatado: "10000" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
        valorFinal: 10000,
      },
      {
        id: "ss-2",
        rowNumber: 2,
        colunaG: "2 — Vasco da Gama II - Rua Vasco da Gama",
        poligonalTratada: "2",
        localizacaoTratada: "Vasco da Gama II - Rua Vasco da Gama",
        proprietario: "Maria",
        colunaI: "B",
        colunaJ: "12",
        seloConcatenado: "B12",
        chaveConcatenada: "Vasco da Gama II - Rua Vasco da Gama|2|B12",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "REBOCO", valorFormatado: "REBOCO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "12000", valorFormatado: "12000" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
        valorFinal: 12000,
      },
    ];

    const resumo = computeSelosOrcamentoResumo({
      areas,
      selos,
      servicos,
    });
    const dc = resumo.todosAuditados.find((s) => s.numeroSelo === "D54")!;
    expect(dc.construtora).toBe("Construtora Alpha");
    expect(dc.status).toBe("finalizado");

    const vg = resumo.todosAuditados.find((s) => s.numeroSelo === "B12")!;
    expect(vg.construtora).toBe("Construtora Beta");
    expect(vg.status).toBe("em_andamento");
  });

  it("usa pull incremental em servicos_selos sem apagar os registros locais já em cache", async () => {
    const { db, server, engine } = makeTestHarness();
    server.servicos_selos.push(
      {
        id: "ss-inc-1",
        rowNumber: 1,
        colunaG: "1 - Área A",
        poligonalTratada: "1",
        localizacaoTratada: "Área A",
        proprietario: "Pedro",
        colunaI: "A",
        colunaJ: "1",
        seloConcatenado: "A1",
        chaveConcatenada: "Área A|1|A1",
        colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
        colO: { coluna: "O", titulo: "Serviço", valor: "CONTRAPISO", valorFormatado: "CONTRAPISO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "10", valorFormatado: "10" },
        colQ: { coluna: "Q", titulo: "Total", valor: "1000", valorFormatado: "1000" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
        updated_at: "2026-12-01T10:00:00.000Z",
      },
      {
        id: "ss-inc-2",
        rowNumber: 2,
        colunaG: "1 - Área A",
        poligonalTratada: "1",
        localizacaoTratada: "Área A",
        proprietario: "Ana",
        colunaI: "A",
        colunaJ: "2",
        seloConcatenado: "A2",
        chaveConcatenada: "Área A|1|A2",
        colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
        colO: { coluna: "O", titulo: "Serviço", valor: "CERÂMICA", valorFormatado: "CERÂMICA" },
        colP: { coluna: "P", titulo: "Qtd", valor: "10", valorFormatado: "10" },
        colQ: { coluna: "Q", titulo: "Total", valor: "2000", valorFormatado: "2000" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
        updated_at: "2026-12-01T11:00:00.000Z",
      },
    );

    // Primeira sincronização: pull completo (sem cursor)
    await engine.syncNow();
    expect(server.pullHistory[0]?.servicosUpdatedAfter).toBeNull();
    expect(await db.servicos_selos.count()).toBe(2);
    expect(await getMetaValue<string>(db, "servicos_last_pulled_at")).toBe(
      "2026-12-01T11:00:00.000Z",
    );

    // Servidor recebe um 3º item mais recente
    server.servicos_selos.push({
      id: "ss-inc-3",
      rowNumber: 3,
      colunaG: "1 - Área A",
      poligonalTratada: "1",
      localizacaoTratada: "Área A",
      proprietario: "Lucas",
      colunaI: "A",
      colunaJ: "3",
      seloConcatenado: "A3",
      chaveConcatenada: "Área A|1|A3",
      colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
      colO: { coluna: "O", titulo: "Serviço", valor: "REJUNTE", valorFormatado: "REJUNTE" },
      colP: { coluna: "P", titulo: "Qtd", valor: "5", valorFormatado: "5" },
      colQ: { coluna: "Q", titulo: "Total", valor: "300", valorFormatado: "300" },
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
      updated_at: "2026-12-02T09:30:00.000Z",
    });

    // Segunda sincronização: envia cursor e mantém os 2 registros locais anteriores intactos + adiciona o 3º
    await engine.syncNow();
    expect(server.pullHistory[1]?.servicosUpdatedAfter).toBe("2026-12-01T11:00:00.000Z");
    expect(await db.servicos_selos.count()).toBe(3);
    expect(await db.servicos_selos.get("ss-inc-1")).toBeDefined();
    expect(await db.servicos_selos.get("ss-inc-3")).toBeDefined();
    expect(await getMetaValue<string>(db, "servicos_last_pulled_at")).toBe(
      "2026-12-02T09:30:00.000Z",
    );
  });

  it("valida URLs externas seguras e monta link de Google Maps para endereços de localização", () => {
    expect(sanitizeExternalUrl("https://drive.google.com/file/d/abc123/view")).toBe(
      "https://drive.google.com/file/d/abc123/view",
    );
    expect(sanitizeExternalUrl("http://maps.google.com/?q=-8.05,-34.9")).toBe(
      "http://maps.google.com/?q=-8.05,-34.9",
    );
    expect(sanitizeExternalUrl("javascript:alert(1)")).toBeNull();
    expect(sanitizeExternalUrl("data:text/html,<h1>x</h1>")).toBeNull();
    expect(sanitizeExternalUrl("   ")).toBeNull();

    expect(buildLocationActionHref("https://maps.app.goo.gl/xyz")).toBe(
      "https://maps.app.goo.gl/xyz",
    );
    expect(buildLocationActionHref("Rua Monte Rrey, 53 - Vasco da Gama")).toBe(
      "https://www.google.com/maps/search/?api=1&query=Rua%20Monte%20Rrey%2C%2053%20-%20Vasco%20da%20Gama",
    );
    expect(buildLocationActionHref("javascript:alert(1)")).toBeNull();
  });

  it("persiste e sincroniza link_localizacao na área e laudo_pdf_url no selo sem perder valores se pull omitir colunas", async () => {
    const { db, server, engine } = makeTestHarness();

    await createLocalCadastroAndEnqueue(db, engine, {
      localizacao: "Rua Monte Rrey",
      poligonal: "Poligonal 3",
      construtora: "RM Construções",
      link_localizacao: "https://maps.app.goo.gl/recife-vasco",
      qtd_selos_previstos: 20,
    });

    await createLocalSeloAndEnqueue(db, engine, {
      localizacao: "Rua Monte Rrey",
      poligonal: "Poligonal 3",
      numero_selo: "B6",
      data_inicio: "2026-12-07",
      laudo_pdf_url: "https://drive.google.com/file/d/laudo-b6/view",
    });

    await engine.syncNow();

    expect(server.areas[0]?.link_localizacao).toBe("https://maps.app.goo.gl/recife-vasco");
    expect(server.selos[0]?.laudo_pdf_url).toBe("https://drive.google.com/file/d/laudo-b6/view");

    // Simula pull onde o schema remoto antigo ainda omitiu link_localizacao / laudo_pdf_url (undefined)
    server.areas[0] = {
      id: server.areas[0].id,
      nome: server.areas[0].nome,
      construtora: server.areas[0].construtora,
      version: 2,
      updated_at: "2026-12-08T10:00:00.000Z",
    };
    server.selos[0] = {
      ...server.selos[0],
      laudo_pdf_url: undefined,
      version: 2,
      updated_at: "2026-12-08T10:00:00.000Z",
    };

    await engine.syncNow();

    const localArea = await db.areas.get(server.areas[0].id);
    const localSelo = await db.selos.get(server.selos[0].id);
    expect(localArea?.link_localizacao).toBe("https://maps.app.goo.gl/recife-vasco");
    expect(localSelo?.laudo_pdf_url).toBe("https://drive.google.com/file/d/laudo-b6/view");

    // Atualiza link_localizacao localmente via editLocalCadastroAndEnqueue
    await editLocalCadastroAndEnqueue(db, engine, {
      area_id: localArea!.id,
      localizacao_original: localArea!.nome,
      poligonal_original: "Poligonal 3",
      localizacao: "Rua Monte Rrey",
      poligonal: "Poligonal 3",
      construtora: "RM Construções",
      link_localizacao: "Rua Monte Rrey 53, Vasco da Gama - Recife",
      qtd_selos_previstos: 25,
    });
    const editedArea = await db.areas.get(localArea!.id);
    expect(editedArea?.link_localizacao).toBe("Rua Monte Rrey 53, Vasco da Gama - Recife");
  });

  it("exclui apenas uma poligonal (e sua área apenas se for a última) ou toda a localização no Dexie", async () => {
    const { db } = makeTestHarness();

    await db.areas.put(
      toAreaRecord({
        id: "area-del-1",
        nome: "Alto do Eucalipto",
        construtora: "Elite",
        link_localizacao: "https://maps.google.com/?q=Alto+do+Eucalipto",
        version: 1,
      }),
    );
    await db.poligonais.bulkPut([
      {
        id: "poly-1",
        area_id: "area-del-1",
        localizacao: "Alto do Eucalipto",
        localizacao_normalizada: "alto do eucalipto",
        poligonal: "Poligonal 1",
        poligonal_normalizada: "poligonal 1",
        qtd_selos_previstos: 10,
        version: 1,
        updated_at: "2026-12-07T10:00:00.000Z",
      },
      {
        id: "poly-2",
        area_id: "area-del-1",
        localizacao: "Alto do Eucalipto",
        localizacao_normalizada: "alto do eucalipto",
        poligonal: "Poligonal 2",
        poligonal_normalizada: "poligonal 2",
        qtd_selos_previstos: 15,
        version: 1,
        updated_at: "2026-12-07T10:00:00.000Z",
      },
    ]);
    await db.selos.bulkPut([
      toSeloRecord({
        id: "s-p1",
        area_id: "area-del-1",
        numero_selo: "A1",
        localizacao: "Alto do Eucalipto",
        poligonal: "Poligonal 1",
        data_inicio: "2026-12-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
      toSeloRecord({
        id: "s-p2",
        area_id: "area-del-1",
        numero_selo: "B2",
        localizacao: "Alto do Eucalipto",
        poligonal: "Poligonal 2",
        data_inicio: "2026-12-02",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      }),
    ]);

    // Exclui apenas Poligonal 1 -> área e Poligonal 2 permanecem intactas
    const res1 = await deletePoligonalOrAreaDirect(
      {
        supabase: null,
        areaId: "area-del-1",
        poligonalId: "poly-1",
        localizacao: "Alto do Eucalipto",
        poligonal: "Poligonal 1",
        deleteEntireAreaIfLast: true,
      },
      db,
    );
    expect(res1.deletedArea).toBe(false);
    expect(res1.deletedSelosCount).toBe(1);
    expect(await db.poligonais.get("poly-1")).toBeUndefined();
    expect(await db.selos.get("s-p1")).toBeUndefined();
    expect(await db.poligonais.get("poly-2")).toBeDefined();
    expect(await db.selos.get("s-p2")).toBeDefined();
    expect(await db.areas.get("area-del-1")).toBeDefined();

    // Agora exclui toda a localização -> remove área, poligonais restantes e selos restantes
    const resAll = await deleteEntireAreaDirect(
      {
        supabase: null,
        areaId: "area-del-1",
        localizacao: "Alto do Eucalipto",
      },
      db,
    );
    expect(resAll.deletedPoligonaisCount).toBeGreaterThanOrEqual(1);
    expect(resAll.deletedSelosCount).toBeGreaterThanOrEqual(1);
    expect(await db.areas.get("area-del-1")).toBeUndefined();
    expect(await db.poligonais.get("poly-2")).toBeUndefined();
    expect(await db.selos.get("s-p2")).toBeUndefined();
  });

  it("preserva finalização, data_inicio e pendência do App/Supabase quando Planilha Oficial Google está desatualizada", () => {
    const sheetE6: SeloItem = {
      id: "legacy-e6",
      numero_selo: "E6",
      localizacao: "Rua Vasco da gama",
      poligonal: "2",
      data_inicio: "2026-10-23",
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
    };
    const serverE6 = {
      id: "uuid-e6",
      legacy_id: "legacy-e6",
      area_id: "area-vasco",
      numero_selo: "E6",
      localizacao: "Rua Vasco da gama",
      poligonal: "2",
      data_inicio: "2026-10-23",
      data_fim: "2026-12-07",
      status: "finalizado",
      pendencia: "Concluído em campo",
    };

    const mergedE6 = mergeOfficialSheetSeloWithServer(sheetE6, serverE6, "area-vasco");
    expect(mergedE6.unchanged).toBe(true);
    expect(mergedE6.rowPayload.status).toBe("finalizado");
    expect(mergedE6.rowPayload.data_fim).toBe("2026-12-07");
    expect(mergedE6.rowPayload.pendencia).toBe("Concluído em campo");

    // Se faltava apenas legacy_id no servidor, preenche legacy_id preservando a pendência de campo
    const serverE2 = {
      id: "uuid-e2",
      legacy_id: null,
      area_id: "area-vasco",
      numero_selo: "E2",
      localizacao: "Rua Vasco da gama",
      poligonal: "2",
      data_inicio: "2026-10-28",
      data_fim: null,
      status: "em_andamento",
      pendencia: "Aditivo cerâmica cozinha , coberta da casa",
    };
    const mergedE2 = mergeOfficialSheetSeloWithServer(
      { ...sheetE6, id: "legacy-e2", numero_selo: "E2", data_inicio: "2026-10-28" },
      serverE2,
      "area-vasco",
    );
    expect(mergedE2.unchanged).toBe(false);
    expect(mergedE2.rowPayload.legacy_id).toBe("legacy-e2");
    expect(mergedE2.rowPayload.pendencia).toBe("Aditivo cerâmica cozinha , coberta da casa");
  });

  it("detecta finalizações e pendências perdidas comparando sync_operacoes_log com o estado atual dos selos", () => {
    const currentSelos: SeloItem[] = [
      {
        id: "uuid-e6",
        numero_selo: "E6",
        localizacao: "Rua Vasco da gama",
        poligonal: "2",
        data_inicio: "2026-10-23",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "uuid-e2",
        numero_selo: "E2",
        localizacao: "Rua Vasco da gama",
        poligonal: "2",
        data_inicio: "2026-10-28",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "uuid-e01",
        numero_selo: "E01",
        localizacao: "Rua Vasco da gama",
        poligonal: "2",
        data_inicio: "2026-10-05",
        data_fim: "2026-11-10",
        status: "finalizado",
        pendencia: "",
      },
    ];

    const scan = buildRecoverableSealDiffs(
      [
        {
          client_op_id: "op-e6-fin",
          op_type: "atualizar_selo",
          entity_id: "uuid-e6",
          created_at: "2026-12-07T15:31:00.000Z",
          request_payload: {
            id: "uuid-e6",
            data_inicio: "2026-10-23",
            data_fim: "2026-12-07",
            pendencia: "",
          },
          response_payload: {
            ok: true,
            status: "applied",
            entity_id: "uuid-e6",
            selo: {
              id: "uuid-e6",
              numero_selo: "E6",
              localizacao: "Rua Vasco da gama",
              poligonal: "2",
              data_inicio: "2026-10-23",
              data_fim: "2026-12-07",
              status: "finalizado",
              pendencia: "",
            },
          },
        },
        {
          client_op_id: "op-e2-pend",
          op_type: "atualizar_selo",
          entity_id: "uuid-e2",
          created_at: "2026-12-07T15:23:00.000Z",
          request_payload: {
            id: "uuid-e2",
            data_inicio: "2026-10-28",
            data_fim: null,
            pendencia: "Aditivo cerâmica cozinha , coberta da casa",
          },
          response_payload: {
            ok: true,
            status: "applied",
            entity_id: "uuid-e2",
            selo: {
              id: "uuid-e2",
              numero_selo: "E2",
              localizacao: "Rua Vasco da gama",
              poligonal: "2",
              data_inicio: "2026-10-28",
              data_fim: null,
              status: "em_andamento",
              pendencia: "Aditivo cerâmica cozinha , coberta da casa",
            },
          },
        },
        {
          client_op_id: "op-e01-ok",
          op_type: "atualizar_selo",
          entity_id: "uuid-e01",
          created_at: "2026-11-10T14:00:00.000Z",
          request_payload: { id: "uuid-e01", data_inicio: "2026-10-05", data_fim: "2026-11-10", pendencia: "" },
          response_payload: {
            ok: true,
            status: "applied",
            entity_id: "uuid-e01",
            selo: {
              id: "uuid-e01",
              numero_selo: "E01",
              localizacao: "Rua Vasco da gama",
              poligonal: "2",
              data_inicio: "2026-10-05",
              data_fim: "2026-11-10",
              status: "finalizado",
              pendencia: "",
            },
          },
        },
        // Selo excluído intencionalmente depois -> não deve aparecer como perdido
        {
          client_op_id: "op-del-new",
          op_type: "excluir_selo",
          entity_id: "uuid-deleted",
          created_at: "2026-12-07T16:00:00.000Z",
          request_payload: { id: "uuid-deleted" },
          response_payload: { ok: true, status: "applied", entity_id: "uuid-deleted" },
        },
        {
          client_op_id: "op-del-old",
          op_type: "criar_selo",
          entity_id: "uuid-deleted",
          created_at: "2026-12-07T12:00:00.000Z",
          request_payload: {
            id: "uuid-deleted",
            numero_selo: "X9",
            localizacao: "Rua Vasco da gama",
            poligonal: "2",
            data_inicio: "2026-12-07",
          },
          response_payload: { ok: true, status: "applied", entity_id: "uuid-deleted" },
        },
      ],
      currentSelos,
    );

    expect(scan.diffs).toHaveLength(2);
    const e6Diff = scan.diffs.find((d) => d.numeroSelo === "E6")!;
    expect(e6Diff.restored.status).toBe("finalizado");
    expect(e6Diff.restored.data_fim).toBe("2026-12-07");

    const e2Diff = scan.diffs.find((d) => d.numeroSelo === "E2")!;
    expect(e2Diff.restored.pendencia).toBe("Aditivo cerâmica cozinha , coberta da casa");
  });

  it("coleta servicoIds para itens sem localização e permite reatribuir ou excluir no Dexie", async () => {
    const { db } = makeTestHarness();

    const areas: AreaItem[] = [
      { id: "area-alto", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 },
    ];
    const selos: SeloItem[] = [
      {
        id: "selo-alto-a1",
        area_id: "area-alto",
        numero_selo: "A1",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        data_inicio: "2026-10-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-vasco-a1",
        area_id: "area-vasco",
        numero_selo: "A1",
        localizacao: "Rua Vasco da gama",
        poligonal: "2",
        data_inicio: "2026-10-01",
        data_fim: "2026-10-20",
        status: "finalizado",
        pendencia: "",
      },
    ];

    const servico1: ServicoSeloItem = {
      id: "orphan-a1-1",
      rowNumber: 410,
      colunaG: "",
      poligonalTratada: "",
      localizacaoTratada: "",
      proprietario: "",
      colunaI: "A",
      colunaJ: "1",
      seloConcatenado: "A1",
      chaveConcatenada: "",
      colM: { coluna: "M", titulo: "Tipo", valor: "COBERTURA", valorFormatado: "COBERTURA" },
      colO: { coluna: "O", titulo: "Serviço", valor: "TELHADO", valorFormatado: "TELHADO" },
      colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
      colQ: { coluna: "Q", titulo: "Total", valor: "12000", valorFormatado: "12000" },
      valorFinal: 12000,
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
    };
    const servico2: ServicoSeloItem = {
      ...servico1,
      id: "orphan-a1-2",
      rowNumber: 411,
      colO: { coluna: "O", titulo: "Serviço", valor: "DUPLICADO", valorFormatado: "DUPLICADO" },
      valorFinal: 6000,
    };

    await db.servicos_selos.bulkPut([
      toServicoSeloRecord(servico1),
      toServicoSeloRecord(servico2),
    ]);

    const initialResumo = computeSelosOrcamentoResumo({
      servicos: await db.servicos_selos.toArray(),
      selos,
      areas,
    });
    expect(initialResumo.todosAuditados).toHaveLength(1);
    const orphanGroup = initialResumo.todosAuditados[0];
    expect(orphanGroup.localizacao).toBe("");
    expect(orphanGroup.construtora).toBe("Sem construtora");
    expect(orphanGroup.isAcima).toBe(true);
    expect(orphanGroup.servicoIds).toEqual(["orphan-a1-1", "orphan-a1-2"]);

    // Exclui o item duplicado e reatribui o restante para Alto da bica - Passarinho (Poligonal 2)
    const delRes = await deleteOrphanServicos({ supabase: null, items: [servico2] }, db);
    expect(delRes.deletedCount).toBe(1);

    const fixRes = await reassignOrphanServicos(
      {
        supabase: null,
        items: [servico1],
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        proprietario: "Maria José",
        selosReferencia: selos,
      },
      db,
    );
    expect(fixRes.updatedCount).toBe(1);

    const fixedResumo = computeSelosOrcamentoResumo({
      servicos: await db.servicos_selos.toArray(),
      selos,
      areas,
    });
    expect(fixedResumo.todosAuditados).toHaveLength(1);
    expect(fixedResumo.todosAuditados[0].localizacao).toBe("Alto da bica - Passarinho");
    expect(fixedResumo.todosAuditados[0].construtora).toBe("Elite");
    expect(fixedResumo.todosAuditados[0].proprietario).toBe("Maria José");
    expect(fixedResumo.todosAuditados[0].isAcima).toBe(false);
    expect(fixedResumo.todosAuditados[0].valorFinalTotal).toBe(12000);
  });

  it("calcula preço unitário e quantidade prevista no modo PC para Unidade+Quantidade+Col W e Qtd+Total", () => {
    const baseItem = {
      id: "unit-test-1",
      rowNumber: 15,
      colunaG: "2 - Rua Vasco da gama",
      poligonalTratada: "2",
      localizacaoTratada: "Rua Vasco da gama",
      proprietario: "Ana Clara",
      colunaI: "H",
      colunaJ: "6",
      seloConcatenado: "H6",
      chaveConcatenada: "Rua Vasco da gama|2|H6",
      colM: { coluna: "M", titulo: "Tipo de serviço", valor: "FACHADA", valorFormatado: "FACHADA" },
      colO: {
        coluna: "O",
        titulo: "Serviço",
        valor: "PLACA DE IDENTIFICAÇÃO",
        valorFormatado: "PLACA DE IDENTIFICAÇÃO",
      },
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
    };

    const rowUnidade: ServicoSeloItem = {
      ...baseItem,
      colP: { coluna: "P", titulo: "Unidade medida", valor: "UN", valorFormatado: "UN" },
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "1", valorFormatado: "1" },
      colW: { coluna: "W", titulo: "Valor final", valor: 26.49, valorFormatado: "R$ 26,49" },
      valorFinal: 26.49,
    };
    expect(getItemQtdPrevista(rowUnidade)).toBe(1);
    expect(deriveUnitPriceFromRow(rowUnidade)).toBe(26.49);

    const rowM2ComAdicao: ServicoSeloItem = {
      ...baseItem,
      id: "unit-test-2",
      colP: { coluna: "P", titulo: "Unidade medida", valor: "M²", valorFormatado: "M²" },
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "35", valorFormatado: "35" },
      adicao: 5,
      supressao: 0,
      colW: { coluna: "W", titulo: "Valor final", valor: 281.6, valorFormatado: "R$ 281,60" },
      valorFinal: 281.6,
    };
    expect(getItemQtdPrevista(rowM2ComAdicao)).toBe(35);
    expect(deriveUnitPriceFromRow(rowM2ComAdicao)).toBe(7.04);

    const rowClassica: ServicoSeloItem = {
      ...baseItem,
      id: "unit-test-3",
      colP: { coluna: "P", titulo: "Qtd", valor: 10, valorFormatado: "10,00" },
      colQ: { coluna: "Q", titulo: "Total", valor: 500, valorFormatado: "R$ 500,00" },
      valorFinal: 500,
    };
    expect(getItemQtdPrevista(rowClassica)).toBe(10);
    expect(deriveUnitPriceFromRow(rowClassica)).toBe(50);
  });

  it("calcula Valor Original vs Valor c/ Adição/Supressão, Excel com fórmulas e PDF multi-selos", () => {
    const catalogoMap = buildCatalogoUnitPriceMap(
      [
        { tipo: "FACHADA", descricao: "CHAPISCO", unidade: "M²", valorUnitario: 25 },
        { tipo: "ELÉTRICA", descricao: "TOMADA DUPLA", unidade: "UN", valorUnitario: 80 },
      ],
      [],
    );

    const rows: ServicoSeloItem[] = [
      {
        id: "r1",
        rowNumber: 10,
        colunaG: "2 - Alto da bica",
        poligonalTratada: "2",
        localizacaoTratada: "Alto da bica",
        proprietario: "João Silva",
        colunaI: "A",
        colunaJ: "02",
        seloConcatenado: "A02",
        chaveConcatenada: "2|Alto da bica|A02",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
        colP: { coluna: "P", titulo: "Qtd", valor: 100, valorFormatado: "100" },
        colQ: { coluna: "Q", titulo: "Total", valor: 2500, valorFormatado: "R$ 2.500,00" },
        colW: { coluna: "W", titulo: "Valor final", valor: 2500, valorFormatado: "R$ 2.500,00" },
        valorFinal: 2500,
        adicao: 10,
        adicaoTitulo: "Adição",
        supressao: 4,
        supressaoTitulo: "Supressão",
        dataRegistro: "09/12/2026",
        logRegistro: "Adição +10 / Supressão -4",
        _pending: true,
      },
      {
        id: "r2",
        rowNumber: 0,
        colunaG: "2 - Alto da bica",
        poligonalTratada: "2",
        localizacaoTratada: "Alto da bica",
        proprietario: "João Silva",
        colunaI: "A",
        colunaJ: "02",
        seloConcatenado: "A02",
        chaveConcatenada: "2|Alto da bica|A02",
        colM: { coluna: "M", titulo: "Tipo", valor: "ELÉTRICA", valorFormatado: "ELÉTRICA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "TOMADA DUPLA", valorFormatado: "TOMADA DUPLA" },
        colP: { coluna: "P", titulo: "Qtd", valor: 0, valorFormatado: "0" },
        colQ: { coluna: "Q", titulo: "Total", valor: 0, valorFormatado: "R$ 0,00" },
        adicao: 3,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "09/12/2026",
        logRegistro: "Novo serviço no app",
        _pending: true,
      },
    ];

    const bd = computeRowFinancialBreakdown(rows[0], catalogoMap);
    expect(bd.valorOriginal).toBe(2500);
    expect(bd.valorAdicao).toBe(250);
    expect(bd.valorSupressao).toBe(100);
    expect(bd.valorFinalCalculado).toBe(2650);

    const rowUnchanged: ServicoSeloItem = {
      id: "r3-unchanged",
      rowNumber: 25,
      colunaG: "2 - Alto da bica",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica",
      proprietario: "Maria Sem Alteração",
      colunaI: "B",
      colunaJ: "01",
      seloConcatenado: "B01",
      chaveConcatenada: "2|Alto da bica|B01",
      colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
      colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
      colP: { coluna: "P", titulo: "Qtd", valor: 10, valorFormatado: "10" },
      colQ: { coluna: "Q", titulo: "Total", valor: 250, valorFormatado: "R$ 250,00" },
      colW: { coluna: "W", titulo: "Valor final", valor: 250, valorFormatado: "R$ 250,00" },
      valorFinal: 250,
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
    };

    const summaries = buildSelosFinancialSummaries({
      servicos: [...rows, rowUnchanged],
      catalogoUnitPriceMap: catalogoMap,
      areas: [{ id: "a1", nome: "Alto da bica", construtora: "Elite", version: 1 }],
    });
    expect(summaries).toHaveLength(2);
    const seloAlterado = summaries.find((s) => s.numeroSelo === "A02")!;
    expect(seloAlterado.valorOriginalTotal).toBe(2500);
    expect(seloAlterado.valorAdicoesTotal).toBe(490);
    expect(seloAlterado.valorSupressoesTotal).toBe(100);
    expect(seloAlterado.valorFinalCalculadoTotal).toBe(2890);

    const wbPc = buildServicosReportWorkbook({
      selosSummaries: summaries,
      somenteQuantidades: false,
    });
    expect(wbPc.SheetNames).toEqual([
      "Resumo da Obra",
      "Composição por Selo",
      "Adições e Supressões",
    ]);
    const wsResumo = wbPc.Sheets["Resumo da Obra"];
    // Apenas A02 deve constar; B01 (sem alteração) fica fora e a linha 7 é o total da obra
    expect(wsResumo["A6"]?.v).toBe("A02");
    expect(String(wsResumo["A7"]?.v)).toContain("VALOR FINAL DA OBRA");
    expect(wsResumo["F6"]?.f).toContain("'Composição por Selo'!");
    expect(wsResumo["I6"]?.f).toBe("MAX(0,F6+G6-H6)");
    expect(wsResumo["K6"]?.f).toBe('IF(I6>$B$3,"Acima do orçado","Conforme")');
    expect(wsResumo["I7"]?.f).toBe("SUM(I6:I6)");

    const wsComp = wbPc.Sheets["Composição por Selo"];
    expect(String(wsComp["A4"]?.v)).toContain("SELO A02");
    expect(wsComp["L8"]?.f).toBe("MAX(0,F8+H8-J8)");

    const wbMob = buildServicosReportWorkbook({
      selosSummaries: summaries,
      somenteQuantidades: true,
    });
    expect(wbMob.SheetNames).toEqual(["Adições e Supressões"]);
    expect(wbMob.Sheets["Adições e Supressões"]["L5"]?.f).toBe("MAX(0,I5+J5-K5)");

    const pdf = buildServicosReportPdf({
      groups: groupServicosComAlteracao([...rows, rowUnchanged]),
      filtroResumo: "Multi-selos",
      selosSummaries: summaries,
      includeFinancials: true,
    });
    expect(pdf.blob.size).toBeGreaterThan(500);
  });

  it("padroniza selos sem zero à esquerda (A02 -> A2), bloqueia duplicados mesmo finalizados e unifica registros existentes", async () => {
    expect(formatCanonicalSealNumber("a 02")).toBe("A2");
    expect(formatCanonicalSealNumber("E06")).toBe("E6");
    expect(formatCanonicalSealNumber("a 2", "pad2")).toBe("A02");
    expect(formatCanonicalSealNumber("E6", "pad2")).toBe("E06");
    expect(formatCanonicalSealNumber("A02", "strip0")).toBe("A2");

    const { db, engine } = makeTestHarness();
    await db.areas.put(toAreaRecord({ id: "area-el", nome: "Alto da bica", construtora: "Elite", version: 1 }));

    const created = await createLocalSeloAndEnqueue(db, engine, {
      numero_selo: "A02",
      localizacao: "Alto da bica",
      poligonal: "1",
      data_inicio: "2026-12-01",
    });
    expect(created.numero_selo).toBe("A2");

    await updateLocalSeloAndEnqueue(db, engine, created, {
      data_inicio: "2026-12-01",
      data_fim: "2026-12-05",
      pendencia: "",
    });
    await expect(
      createLocalSeloAndEnqueue(db, engine, {
        numero_selo: "a 2",
        localizacao: "Alto da bica",
        poligonal: "1",
        data_inicio: "2026-12-08",
      }),
    ).rejects.toThrow(/já está cadastrado/i);

    const testDb = createChecklistDb(`unify_test_${Math.random()}`);
    await testDb.selos.bulkPut([
      toSeloRecord({
        id: "dup-a2",
        numero_selo: "A2",
        localizacao: "Vasco da Gama",
        poligonal: "2",
        data_inicio: "2026-10-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "Calha",
        version: 1,
      }),
      toSeloRecord({
        id: "prim-a02",
        numero_selo: "A02",
        localizacao: "Vasco da Gama",
        poligonal: "2",
        data_inicio: "2026-10-05",
        data_fim: "2026-11-10",
        status: "finalizado",
        pendencia: "",
        laudo_pdf_url: "https://drive.google.com/file/d/laudo/view",
        version: 2,
      }),
      toSeloRecord({
        id: "single-e06",
        numero_selo: "E06",
        localizacao: "Vasco da Gama",
        poligonal: "2",
        data_inicio: "2026-10-23",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        version: 1,
      }),
    ]);
    await testDb.servicos_selos.put(
      toServicoSeloRecord({
        id: "srv-a2",
        selo_id: "dup-a2",
        rowNumber: 20,
        colunaG: "2 - Vasco da Gama",
        poligonalTratada: "2",
        localizacaoTratada: "Vasco da Gama",
        proprietario: "Carlos",
        colunaI: "A",
        colunaJ: "02",
        seloConcatenado: "A02",
        chaveConcatenada: "2|Vasco da Gama|A02",
        colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
        colO: { coluna: "O", titulo: "Serviço", valor: "PINTURA", valorFormatado: "PINTURA" },
        colP: { coluna: "P", titulo: "Qtd", valor: 10, valorFormatado: "10" },
        colQ: { coluna: "Q", titulo: "Total", valor: 100, valorFormatado: "100" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      }),
    );

    const selosAll = await testDb.selos.toArray();
    const servsAll = await testDb.servicos_selos.toArray();
    const audit = auditSealDuplicatesAndFormatting({
      selos: selosAll,
      servicos: servsAll,
    });
    expect(audit.style).toBe("strip0");
    expect(audit.duplicateGroups).toHaveLength(1);
    expect(audit.duplicateGroups[0].primary.id).toBe("prim-a02");
    expect(audit.duplicateGroups[0].targetNumero).toBe("A2");
    expect(audit.duplicateGroups[0].mergedPayload.data_inicio).toBe("2026-10-01");
    expect(audit.duplicateGroups[0].mergedPayload.pendencia).toBe("Calha");
    expect(audit.formatFixes).toHaveLength(1);
    expect(audit.formatFixes[0].targetNumero).toBe("E6");

    const unified = await unifyAndStandardizeSeals({
      supabase: null,
      targetDb: testDb,
      audit,
      selectedDuplicateKeys: new Set(audit.duplicateGroups.map((g) => g.key)),
      standardizeSingleSeals: true,
      servicosPool: servsAll,
    });
    expect(unified.unifiedGroupsCount).toBe(1);
    expect(unified.removedDuplicatesCount).toBe(1);
    expect(unified.standardizedSelosCount).toBe(1);
    expect(unified.updatedServicosCount).toBe(1);

    const remainingSelos = await testDb.selos.toArray();
    expect(remainingSelos.map((s) => s.numero_selo).sort()).toEqual(["A2", "E6"]);
    const updatedSrv = await testDb.servicos_selos.get("srv-a2");
    expect(updatedSrv?.selo_id).toBe("prim-a02");
    expect(updatedSrv?.seloConcatenado).toBe("A2");
    expect(updatedSrv?.colunaJ).toBe("2");
  });

  it("filtra e ordena selos finalizados na janela de 60 dias e sinaliza resultados mais antigos", () => {
    expect(subtractDaysIso("2026-12-10", 60)).toBe("2026-10-11");
    expect(computeDurationDays("2026-11-01", "2026-11-10")).toBe(9);

    const selos: SeloItem[] = [
      {
        id: "f-recente",
        numero_selo: "A10",
        localizacao: "Alto da bica",
        poligonal: "1",
        data_inicio: "2026-11-10",
        data_fim: "2026-12-01",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "f-limite",
        numero_selo: "A02",
        localizacao: "Alto da bica",
        poligonal: "1",
        data_inicio: "2026-09-20",
        data_fim: "2026-10-11",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "f-antigo",
        numero_selo: "B55",
        localizacao: "Alto da bica",
        poligonal: "1",
        data_inicio: "2026-08-01",
        data_fim: "2026-09-15",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "aberto",
        numero_selo: "B55",
        localizacao: "Alto da bica",
        poligonal: "1",
        data_inicio: "2026-12-05",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const res60 = filterAndSortFinalizedSelos({
      selos,
      localizacao: "Alto da bica",
      poligonal: "1",
      period: "60d",
      sort: "fim-desc",
      referenceDateIso: "2026-12-10",
      daysWindow: 60,
    });
    expect(res60.totalInPoligonal).toBe(3);
    expect(res60.withinWindowCount).toBe(2);
    expect(res60.items.map((s) => s.id)).toEqual(["f-recente", "f-limite"]);

    const buscaAntigo = filterAndSortFinalizedSelos({
      selos,
      localizacao: "Alto da bica",
      poligonal: "1",
      seloFilter: "B55",
      period: "60d",
      sort: "fim-desc",
      referenceDateIso: "2026-12-10",
      daysWindow: 60,
    });
    expect(buscaAntigo.items).toHaveLength(0);
    expect(buscaAntigo.olderMatchedCount).toBe(1);

    const resTodos = filterAndSortFinalizedSelos({
      selos,
      localizacao: "Alto da bica",
      poligonal: "1",
      period: "todos",
      sort: "alfabetica",
      referenceDateIso: "2026-12-10",
    });
    expect(resTodos.items.map((s) => s.numero_selo)).toEqual(["A02", "A10", "B55"]);
  });

  it("espelha criar_selo, atualizar_selo, excluir_selo e registrar_vistoria para o Google Sheets e preserva legacy_id", async () => {
    const db = createChecklistDb(`mirror_sheets_${Math.random()}`);
    const server = new InMemoryServerMock();
    const legacyUpdates: Array<{ id: string; legacyId: string }> = [];
    const transportWithLegacy: SyncTransport = {
      applyOperation: (params) => server.applyOperation(params),
      pullAll: (options) => server.pullAll(options),
      async updateSeloLegacyId(id, legacyId) {
        legacyUpdates.push({ id, legacyId });
        const target = server.selos.find((s) => s.id === id);
        if (target) target.legacy_id = legacyId;
      },
    };

    const calls: string[] = [];
    const engine = new OfflineFirstSyncEngine({
      db,
      getTransport: () => transportWithLegacy,
      isOnline: () => true,
      getGasUrl: () => "https://script.google.com/macros/s/fake-deployment-id/exec",
      mirrorCreateSeloToSheets: async (payload) => {
        calls.push(`createSelo:${payload.numero_selo}`);
        return {
          id: "sheet-row-77",
          numero_selo: payload.numero_selo,
          localizacao: payload.localizacao,
          poligonal: payload.poligonal,
          data_inicio: payload.data_inicio,
          data_fim: null,
          status: "em_andamento",
          pendencia: "",
        };
      },
      mirrorUpdateSeloToSheets: async (sheetId, payload) => {
        calls.push(`updateSelo:${sheetId}:${payload.data_fim ?? ""}`);
        return {
          id: sheetId,
          numero_selo: "A05",
          localizacao: "Alto da bica",
          poligonal: "2",
          data_inicio: payload.data_inicio,
          data_fim: payload.data_fim,
          status: payload.data_fim ? "finalizado" : "em_andamento",
          pendencia: payload.pendencia,
        };
      },
      mirrorDeleteSeloToSheets: async (sheetId) => {
        calls.push(`deleteSelo:${sheetId}`);
      },
      mirrorCreateVistoriaToSheets: async (payload) => {
        calls.push(`createVistoria:${payload.localizacao}:${payload.efetivo}`);
      },
    });

    await db.areas.put(toAreaRecord({ id: "a1", nome: "Alto da bica", construtora: "Elite", version: 1 }));
    server.areas.push({ id: "a1", nome: "Alto da bica", construtora: "Elite", version: 1 });

    const selo = await createLocalSeloAndEnqueue(db, engine, {
      numero_selo: "A5",
      localizacao: "Alto da bica",
      poligonal: "2",
      data_inicio: "2026-12-01",
    });
    await engine.syncNow({ skipPull: true });

    const storedAfterCreate = await db.selos.get(selo.id);
    expect(storedAfterCreate?.legacy_id).toBe("sheet-row-77");
    expect(legacyUpdates).toEqual([{ id: selo.id, legacyId: "sheet-row-77" }]);

    await updateLocalSeloAndEnqueue(db, engine, storedAfterCreate!, {
      data_inicio: "2026-12-01",
      data_fim: "2026-12-09",
      pendencia: "Conferido",
    });
    await engine.syncNow({ skipPull: true });
    await createLocalVistoriaAndEnqueue(db, engine, {
      localizacao: "Alto da bica",
      poligonal: "2",
      data_visitoria: "2026-12-09",
      efetivo: 6,
    });
    await engine.syncNow({ skipPull: true });

    const storedAfterFinish = await db.selos.get(selo.id);
    await deleteLocalSeloAndEnqueue(db, engine, storedAfterFinish!);
    await engine.syncNow({ skipPull: true });

    expect(calls).toEqual([
      "createSelo:A5",
      "updateSelo:sheet-row-77:2026-12-09",
      "createVistoria:Alto da bica:6",
      "deleteSelo:sheet-row-77",
    ]);
    const finalStatus = await engine.getStatus();
    expect(finalStatus.sheetsMirrorWarning).toBeNull();
  });

  it("classifica itens importados via Excel no Box 1 original e exporta selo pesquisado mesmo sem aditivo", () => {
    const excelRow: ServicoSeloItem = {
      id: "excel-h11-1",
      rowNumber: 0,
      colunaG: "4 - Ninho das cobras",
      poligonalTratada: "4",
      localizacaoTratada: "Ninho das cobras",
      proprietario: "Maria das Dores Ramos",
      proprietarioColuna: "C",
      colunaI: "H",
      colunaJ: "11",
      seloConcatenado: "H11",
      chaveConcatenada: "4|Ninho das cobras|H11",
      colM: { coluna: "M", titulo: "Tipo", valor: "COBERTURA", valorFormatado: "COBERTURA" },
      colO: { coluna: "O", titulo: "Serviço", valor: "TELHAMENTO CERÂMICO", valorFormatado: "TELHAMENTO CERÂMICO" },
      colP: { coluna: "P", titulo: "Unidade medida", valor: "M2", valorFormatado: "M2" },
      colQ: { coluna: "Q", titulo: "Quantidade", valor: 10, valorFormatado: "10" },
      colS: { coluna: "S", titulo: "Valor total", valor: 1500, valorFormatado: "R$ 1.500,00" },
      valorOriginal: 1500,
      colW: { coluna: "W", titulo: "Valor final", valor: 1500, valorFormatado: "R$ 1.500,00" },
      valorFinal: 1500,
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "[10/12/2026] Admin: Importado via Excel (H11.xlsx)",
    };

    expect(isRowAppAdded(excelRow)).toBe(false);

    const appAddedRow: ServicoSeloItem = {
      id: "app-h11-2",
      rowNumber: 0,
      colunaG: "4 - Ninho das cobras",
      poligonalTratada: "4",
      localizacaoTratada: "Ninho das cobras",
      proprietario: "Maria das Dores Ramos",
      proprietarioColuna: "APP",
      colunaI: "H",
      colunaJ: "11",
      seloConcatenado: "H11",
      chaveConcatenada: "4|Ninho das cobras|H11",
      colM: { coluna: "M", titulo: "Tipo", valor: "COBERTURA", valorFormatado: "COBERTURA" },
      colO: { coluna: "O", titulo: "Serviço", valor: "TELHAMENTO CERÂMICO", valorFormatado: "TELHAMENTO CERÂMICO" },
      colP: { coluna: "P", titulo: "Unidade medida", valor: "M2", valorFormatado: "M2" },
      colQ: { coluna: "Q", titulo: "Quantidade", valor: 0, valorFormatado: "0" },
      adicao: 2,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "10/12/2026",
      logRegistro: "10/12/2026 14:00 | Jose | Serviço incluído no app | Adição: 2",
    };

    expect(isRowAppAdded(appAddedRow)).toBe(true);

    // Sem aditivos: Box 1 = Box 2 = R$ 1.500,00 e item contado como original
    const catFromExcel = buildCatalogoUnitPriceMap([], [excelRow]);
    const unalteredSummaries = buildSelosFinancialSummaries({
      servicos: [excelRow],
      catalogoUnitPriceMap: catFromExcel,
      areas: [{ id: "a-nc", nome: "Ninho das cobras", construtora: "Elite", version: 1 }],
    });
    expect(unalteredSummaries).toHaveLength(1);
    expect(unalteredSummaries[0].qtdItensOriginais).toBe(1);
    expect(unalteredSummaries[0].valorOriginalTotal).toBe(1500);
    expect(unalteredSummaries[0].valorFinalCalculadoTotal).toBe(1500);
    expect(unalteredSummaries[0].qtdItensAlterados).toBe(0);

    // Exportação da pesquisa com selo sem aditivos funciona quando includeUnaltered = true
    const wbSearch = buildServicosReportWorkbook({
      selosSummaries: unalteredSummaries,
      somenteQuantidades: false,
      includeUnaltered: true,
    });
    expect(wbSearch.Sheets["Resumo da Obra"]["A6"]?.v).toBe("H11");
    expect(wbSearch.Sheets["Resumo da Obra"]["F6"]?.v).toBe(1500);

    const pdfSearchPc = buildServicosReportPdf({
      groups: [],
      filtroResumo: "Selo H11",
      selosSummaries: unalteredSummaries,
      includeFinancials: true,
      includeUnaltered: true,
    });
    expect(pdfSearchPc.blob.size).toBeGreaterThan(500);

    const pdfSearchMob = buildServicosReportPdf({
      groups: [],
      filtroResumo: "Selo H11",
      selosSummaries: unalteredSummaries,
      includeFinancials: false,
      includeUnaltered: true,
    });
    expect(pdfSearchMob.blob.size).toBeGreaterThan(500);

    // Com aditivo no item importado via Excel: Box 1 segue 1500 e Box 2 soma +300 (= 1800)
    const editedExcelRow: ServicoSeloItem = {
      ...excelRow,
      adicao: 2,
      logRegistro: `10/12/2026 14:00 | Jose | Adição: 2 | Supressão: 0\n${excelRow.logRegistro}`,
    };
    const editedSummaries = buildSelosFinancialSummaries({
      servicos: [editedExcelRow, appAddedRow],
      catalogoUnitPriceMap: catFromExcel,
      areas: [{ id: "a-nc", nome: "Ninho das cobras", construtora: "Elite", version: 1 }],
    });
    expect(editedSummaries).toHaveLength(1);
    expect(editedSummaries[0].qtdItensOriginais).toBe(1);
    expect(editedSummaries[0].qtdItensAdicionadosApp).toBe(1);
    expect(editedSummaries[0].valorOriginalTotal).toBe(1500);
    expect(editedSummaries[0].valorAdicoesTotal).toBe(600);
    expect(editedSummaries[0].valorFinalCalculadoTotal).toBe(2100);
    expect(editedSummaries[0].itensAlterados).toHaveLength(2);
  });

  it("audita origem mista (Planilha Google + Excel), preserva 3 casas decimais e evita desvio de centavos no Excel", () => {
    const resolvedArea = parseColunaGWithNucleo("2 — Alto da Bica", "Passarinho", [
      "Alto da bica - Passarinho",
    ]);
    expect(resolvedArea.poligonalTratada).toBe("2");
    expect(resolvedArea.localizacaoTratada).toBe("Alto da bica - Passarinho");

    const sheetRow: ServicoSeloItem = {
      id: "sheet-h11-1",
      rowNumber: 14,
      colunaG: "2 - Alto da bica - Passarinho",
      poligonalTratada: "2",
      localizacaoTratada: "Alto da bica - Passarinho",
      proprietario: "Maria das Dores Ramos",
      colunaI: "H",
      colunaJ: "11",
      seloConcatenado: "H11",
      chaveConcatenada: "2|Alto da bica - Passarinho|H11",
      colM: { coluna: "M", titulo: "Tipo", valor: "FACHADA", valorFormatado: "FACHADA" },
      colO: { coluna: "O", titulo: "Serviço", valor: "CHAPISCO", valorFormatado: "CHAPISCO" },
      colP: { coluna: "P", titulo: "Unidade medida", valor: "M2", valorFormatado: "M2" },
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "1.625", valorFormatado: "1.625" },
      colW: { coluna: "W", titulo: "Valor final", valor: 15.34, valorFormatado: "R$ 15,34" },
      valorFinal: 15.34,
      adicao: 0,
      adicaoTitulo: "Adição",
      supressao: 0,
      supressaoTitulo: "Supressão",
      dataRegistro: "",
      logRegistro: "",
    };

    const excelDupRow: ServicoSeloItem = {
      ...sheetRow,
      id: "excel-h11-dup",
      rowNumber: 0,
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "7,930", valorFormatado: "7,93" },
      colW: { coluna: "W", titulo: "Valor final", valor: 74.86, valorFormatado: "R$ 74,86" },
      valorFinal: 74.86,
      logRegistro: "[10/12/2026] Admin: Importado via Excel (Laudo_7314.xlsx)",
    };

    expect(getServicoOrigemInfo(sheetRow).kind).toBe("planilha");
    expect(getServicoOrigemInfo(excelDupRow).kind).toBe("excel");

    const bdSheet = computeRowFinancialBreakdown(sheetRow);
    expect(bdSheet.qtdOriginal).toBe(1.625);
    expect(bdSheet.valorOriginal).toBe(15.34);

    const summaries = buildSelosFinancialSummaries({
      servicos: [sheetRow, excelDupRow],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    expect(summaries).toHaveLength(1);
    expect(summaries[0].valorOriginalTotal).toBe(90.2);

    const audit = auditSeloOrigemAndDuplicates(summaries[0]);
    expect(audit.planilhaCount).toBe(1);
    expect(audit.planilhaValorOriginal).toBe(15.34);
    expect(audit.excelCount).toBe(1);
    expect(audit.excelValorOriginal).toBe(74.86);
    expect(audit.duplicateExtraCount).toBe(0);
    expect(audit.exactDuplicateExtraCount).toBe(0);

    const sameQuantityExcelRow: ServicoSeloItem = {
      ...sheetRow,
      id: "excel-h11-same-quantity",
      rowNumber: 0,
      logRegistro: "[10/12/2026] Admin: Importado via Excel (Laudo_7314.xlsx)",
    };
    const sameQuantitySummary = buildSelosFinancialSummaries({
      servicos: [sheetRow, sameQuantityExcelRow],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    expect(sameQuantitySummary[0].itens).toHaveLength(1);
    expect(sameQuantitySummary[0].duplicatasIgnoradas).toBe(1);
    const sameQuantityAudit = auditSeloOrigemAndDuplicates(sameQuantitySummary[0]);
    expect(sameQuantityAudit.duplicateExtraCount).toBe(0);
    expect(sameQuantityAudit.exactDuplicateExtraCount).toBe(0);

    const firstUploadRow: ServicoSeloItem = {
      ...sameQuantityExcelRow,
      id: "excel-h11-first-upload",
      logRegistro:
        "[14/12/2026 11:22] Jose Ricardo: Importado via Excel (QE_U01_LE_09885518452_Karla_Soares_da_Silva.xlsx)",
    };
    const reimportedRow: ServicoSeloItem = {
      ...firstUploadRow,
      id: "excel-h11-reimport",
      logRegistro:
        "[17/12/2026 16:14] Jose Ricardo: Importado via Excel (QE_U01_LE_09885518452_Karla_Soares_da_Silva.xlsx)",
    };
    const reimportSummary = buildSelosFinancialSummaries({
      servicos: [firstUploadRow, reimportedRow],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    expect(reimportSummary[0].itens).toHaveLength(1);
    expect(reimportSummary[0].valorFinalCalculadoTotal).toBe(15.34);

    const sameUploadDuplicate = {
      ...firstUploadRow,
      id: "excel-h11-same-upload-duplicate",
    };
    const sameUploadSummary = buildSelosFinancialSummaries({
      servicos: [firstUploadRow, sameUploadDuplicate],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    expect(sameUploadSummary[0].itens).toHaveLength(1);
    expect(sameUploadSummary[0].valorFinalCalculadoTotal).toBe(15.34);
    expect(sameUploadSummary[0].duplicatasIgnoradas).toBe(1);

    const duplicatedExcelRow = { ...excelDupRow, id: "excel-h11-dup-copy" };
    const exactDuplicateSummary = buildSelosFinancialSummaries({
      servicos: [excelDupRow, duplicatedExcelRow],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    expect(exactDuplicateSummary[0].itens).toHaveLength(1);
    expect(exactDuplicateSummary[0].duplicatasIgnoradas).toBe(1);
    const exactDuplicateAudit = auditSeloOrigemAndDuplicates(exactDuplicateSummary[0]);
    expect(exactDuplicateAudit.exactDuplicateExtraCount).toBe(0);

    const repeatedUploadRow = {
      ...excelDupRow,
      id: "excel-h11-reimport",
      logRegistro: "[11/12/2026] Admin: Importado via Excel (Laudo_7315.xlsx)",
    };
    const repeatedUploadSummary = buildSelosFinancialSummaries({
      servicos: [excelDupRow, repeatedUploadRow],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    const repeatedUploadAudit = auditSeloOrigemAndDuplicates(repeatedUploadSummary[0]);
    expect(repeatedUploadAudit.exactDuplicateExtraCount).toBe(0);
    expect(repeatedUploadSummary[0].itens).toHaveLength(1);
    expect(repeatedUploadSummary[0].duplicatasIgnoradas).toBe(1);
    expect(repeatedUploadSummary[0].valorFinalCalculadoTotal).toBe(74.86);

    const differentQuantityRow = {
      ...excelDupRow,
      id: "excel-h11-different-quantity",
      colQ: { coluna: "Q", titulo: "Quantidade", valor: "8,000", valorFormatado: "8,00" },
      colW: { coluna: "W", titulo: "Valor final", valor: 75.6, valorFormatado: "R$ 75,60" },
      valorFinal: 75.6,
    };
    const differentQuantitySummary = buildSelosFinancialSummaries({
      servicos: [excelDupRow, differentQuantityRow],
      areas: [{ id: "a1", nome: "Alto da bica - Passarinho", construtora: "Elite", version: 1 }],
    });
    const differentQuantityAudit = auditSeloOrigemAndDuplicates(differentQuantitySummary[0]);
    expect(differentQuantityAudit.exactDuplicateExtraCount).toBe(0);

    const wb = buildServicosReportWorkbook({
      selosSummaries: summaries,
      somenteQuantidades: false,
      includeUnaltered: true,
    });
    const wsComp = wb.Sheets["Composição por Selo"];
    // F6 é valor exato sem fórmula ROUND(D*E,2) para evitar desvio de centavos
    expect(wsComp["F6"]?.v).toBe(15.34);
    expect(wsComp["F6"]?.f).toBeUndefined();
    expect(String(wsComp["M6"]?.v)).toContain("Planilha Google (L.14)");
    expect(String(wsComp["M6"]?.v)).not.toContain("repetidos em outra origem");
    expect(String(wb.Sheets["Resumo da Obra"]["A7"]?.v)).toContain("0 com aditivo");
  });

  it("faz Supabase prevalecer sobre Planilha Google em divergências e gera payload de correção + abas Local", async () => {
    // Caso 1: Supabase tem selo em andamento (ou reaberto), enquanto Google diz finalizado -> Supabase prevalece
    const sheetClosed = {
      id: "leg-c26",
      numero_selo: "C26",
      localizacao: "Alto da bica - Passarinho",
      poligonal: "4",
      data_inicio: "2026-11-27",
      data_fim: "2026-12-01",
      status: "finalizado" as const,
      pendencia: "Texto antigo da planilha",
    };
    const supabaseOpen = {
      id: "sup-c26",
      legacy_id: "leg-c26",
      area_id: "area-ab",
      numero_selo: "C26",
      localizacao: "Alto da bica - Passarinho",
      poligonal: "4",
      data_inicio: "2026-11-27",
      data_fim: null,
      status: "em_andamento",
      pendencia: "Pendência atualizada no app",
    };
    const mergedOpenWins = mergeOfficialSheetSeloWithServer(sheetClosed, supabaseOpen, "area-ab");
    expect(mergedOpenWins.unchanged).toBe(true);
    expect(mergedOpenWins.rowPayload.status).toBe("em_andamento");
    expect(mergedOpenWins.rowPayload.data_fim).toBeNull();
    expect(mergedOpenWins.rowPayload.pendencia).toBe("Pendência atualizada no app");

    // Payload de reconciliação separa ativos e excluídos corretamente
    const reconcilePayload = buildSupabaseReconcilePayload({
      areas: [{ id: "area-1", legacy_id: null, nome: "Nova Vila", construtora: "Elite" }],
      poligonais: [
        { id: "poly-1", legacy_id: null, localizacao: "Nova Vila", poligonal: "2", qtd_selos_previstos: 40 },
      ],
      selos: [
        supabaseOpen,
        {
          id: "sup-del",
          legacy_id: "leg-del",
          numero_selo: "Z9",
          localizacao: "Nova Vila",
          poligonal: "2",
          data_inicio: "2026-10-01",
          data_fim: null,
          status: "em_andamento",
          pendencia: "",
          deleted_at: "2026-12-10T10:00:00Z",
        },
      ],
      visitorias: [
        { id: "v-1", legacy_id: null, localizacao: "Nova Vila", poligonal: "2", efetivo: 5, data_visitoria: "2026-12-10", deleted_at: null },
        { id: "v-del", legacy_id: "leg-vdel", localizacao: "Nova Vila", poligonal: "2", efetivo: 2, data_visitoria: "2026-12-09", deleted_at: "2026-12-10T10:00:00Z" },
      ],
    });
    expect(reconcilePayload.areas).toHaveLength(1);
    expect(reconcilePayload.selos).toHaveLength(1);
    expect(reconcilePayload.deletedSeloLegacyIds).toEqual(["leg-del"]);
    expect(reconcilePayload.visitorias).toHaveLength(1);
    expect(reconcilePayload.deletedVistoriaLegacyIds).toEqual(["leg-vdel"]);

    // pushSupabaseAuthorityToGoogleSheets envia para GAS e recebe métricas das abas Local
    const fakeSupabase = {
      from: (table: string) => ({
        select: () => ({
          range: async (from: number) => {
            if (from > 0) return { data: [], error: null };
            if (table === "areas") {
              return { data: [{ id: "area-1", legacy_id: null, nome: "Nova Vila", construtora: "Elite" }], error: null };
            }
            if (table === "poligonais") {
              return { data: [{ id: "poly-1", legacy_id: null, localizacao: "Nova Vila", poligonal: "2", qtd_selos_previstos: 40 }], error: null };
            }
            if (table === "selos") {
              return { data: [supabaseOpen], error: null };
            }
            return { data: [], error: null };
          },
        }),
        update: () => ({
          eq: () => ({
            is: async () => ({ error: null }),
          }),
        }),
      }),
    };

    const res = await pushSupabaseAuthorityToGoogleSheets({
      supabase: fakeSupabase as never,
      reconcileFn: async (payload) => {
        expect(payload.selos[0].numero_selo).toBe("C26");
        expect(payload.areas[0].nome).toBe("Nova Vila");
        return {
          ok: true,
          versaoScript: "2.11-supabase-local-sync",
          stats: {
            areasCreated: 1,
            areasUpdated: 0,
            poligonaisCreated: 1,
            poligonaisUpdated: 0,
            selosCreated: 0,
            selosUpdated: 1,
            selosDeleted: 0,
            visitoriasCreated: 0,
            visitoriasUpdated: 0,
            locationTabsSynced: 5,
            locationTabsCreated: 1,
            companyTabsSynced: 1,
          },
          legacyMappings: {
            areas: [{ supabaseId: "area-1", legacyId: "gas-area-1" }],
            selos: [],
          },
        };
      },
    });
    expect(res.stats.locationTabsCreated).toBe(1);
    expect(res.stats.selosUpdated).toBe(1);
  });

  it("prioriza Excel enviado pelo admin: ignora duplicidade da Planilha Google e substitui itens antigos mantendo medições de campo", async () => {
    const matrix: unknown[][] = [
      ["Laudo", "Data visita", "Titular", "CPF", "Município", "Núcleo", "Poligonal", "Setor", "Quadra", "Unidade", "Lote", "Item", "Tipo de serviço", "Código SINAPI", "Serviço", "Unidade medida", "Quantidade", "Preço unitário", "Valor total"],
      ["7314", "09/09/2026", "Maria das Dores", "649.555.244-00", "RECIFE", "Passarinho", "2 — Alto da Bica", "2", "H", "11", "13978", "1", "FACHADA", "87905", "CHAPISCO APLICADO EM ALVENARIA", "M²", 7.93, 9.44, 74.86],
    ];
    const parsedRows = parseServicosRowsFromMatrix(matrix, "Laudo_7314.xlsx", ["Alto da bica - Passarinho"]);
    expect(parsedRows).toHaveLength(1);

    const legacySheetRow = {
      id: "old-sheet-row-id",
      selo_id: "selo-h11",
      legacy_row_number: 55,
      localizacao_tratada: "Alto da bica - Passarinho",
      poligonal_tratada: "2",
      selo_concatenado: "H11",
      coluna_i: "H",
      coluna_j: "11",
      proprietario_coluna: "C",
      col_m_valor: "FACHADA",
      col_o_valor: "CHAPISCO APLICADO EM ALVENARIA",
      col_p_titulo: "Unidade medida",
      col_p_valor: "M²",
      col_q_titulo: "Quantidade",
      col_q_valor: "7.93",
      adicao: 2,
      supressao: 0,
      log_registro: "10/12/2026 09:00 | Joao | Adição: 2 | Supressão: 0",
    };

    // Sem prioridade Excel: bloquearia como duplicado_banco; com ignoreLegacySheetRows: true: entra como novo
    const withoutPriority = classifyBatchDuplicates(parsedRows, [legacySheetRow], {
      ignoreLegacySheetRows: false,
    });
    expect(withoutPriority.novos).toHaveLength(0);
    expect(withoutPriority.duplicadosBanco).toHaveLength(1);

    const withPriority = classifyBatchDuplicates(parsedRows, [legacySheetRow], {
      ignoreLegacySheetRows: true,
    });
    expect(withPriority.novos).toHaveLength(1);

    // Ao sincronizar, exclui o registro legado da Planilha Google e preserva Adição = 2 no novo registro Excel
    const deletedIds: string[] = [];
    const upsertedPayloads: Array<Record<string, unknown>> = [];
    const fakeSupabase = {
      from: () => ({
        delete: () => ({
          or: () => ({
            select: async () => {
              deletedIds.push("old-sheet-row-id");
              return { data: [{ id: "old-sheet-row-id" }], error: null };
            },
          }),
        }),
        upsert: (rows: Array<Record<string, unknown>>) => {
          upsertedPayloads.push(...rows);
          return {
            select: async () => ({
              data: rows.map((r) => ({ id: r.id })),
              error: null,
            }),
          };
        },
      }),
    };

    const syncRes = await syncVerifiedExcelRowsToSupabase({
      supabase: fakeSupabase as never,
      rows: withPriority.novos,
      responsavel: "Admin",
      selosReferencia: [
        {
          id: "selo-h11",
          numero_selo: "H11",
          localizacao: "Alto da bica - Passarinho",
          poligonal: "2",
          data_inicio: "2026-10-01",
          data_fim: null,
          status: "em_andamento",
          pendencia: "",
        },
      ],
      replaceLegacySheetRowsForUploadedSeals: true,
      existingSourcesSnapshot: [legacySheetRow],
    });

    expect(syncRes.replacedLegacyCount).toBe(1);
    expect(syncRes.preservedMeasurementsCount).toBe(1);
    expect(syncRes.insertedCount).toBe(1);
    expect(deletedIds).toEqual(["old-sheet-row-id"]);
    expect(upsertedPayloads[0].adicao).toBe(2);
    // Saldo = 7.93 + 2 = 9.93 * 9.44 = 93.74
    expect(upsertedPayloads[0].valor_final).toBe(93.74);

    let unsafeInsertCalled = false;
    let oldRowsDeletedBeforeSafeInsert = false;
    const missingUniqueIndexSupabase = {
      from: () => ({
        delete: () => ({
          or: () => ({
            select: async () => {
            oldRowsDeletedBeforeSafeInsert = true;
              return { data: [{ id: "old-sheet-row-id" }], error: null };
            },
          }),
        }),
        upsert: () => ({
          select: async () => ({
            data: null,
            error: {
              message:
                "there is no unique or exclusion constraint matching the ON CONFLICT specification",
            },
          }),
        }),
        insert: () => {
          unsafeInsertCalled = true;
          return {
            select: async () => ({ data: [], error: null }),
          };
        },
      }),
    };
    const rejectedWithoutUniqueIndex = await syncVerifiedExcelRowsToSupabase({
      supabase: missingUniqueIndexSupabase as never,
      rows: withPriority.novos,
      responsavel: "Admin",
      selosReferencia: [
        {
          id: "selo-h11",
          numero_selo: "H11",
          localizacao: "Alto da bica - Passarinho",
          poligonal: "2",
          data_inicio: "2026-10-01",
          data_fim: null,
          status: "em_andamento",
          pendencia: "",
        },
      ],
      replaceLegacySheetRowsForUploadedSeals: true,
      replaceExistingExcelRowsForUploadedSeals: false,
      existingSourcesSnapshot: [legacySheetRow],
    });

    expect(rejectedWithoutUniqueIndex.insertedCount).toBe(0);
    expect(rejectedWithoutUniqueIndex.failedChunks).toBe(1);
    expect(rejectedWithoutUniqueIndex.errorMessage).toContain("índice único");
    expect(unsafeInsertCalled).toBe(false);
    expect(oldRowsDeletedBeforeSafeInsert).toBe(false);
  });

  it("normaliza links do Google Drive para abertura leve no celular e bloqueia URLs inseguras", () => {
    expect(
      extractGoogleDriveFileId("https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUv/view?usp=drivesdk"),
    ).toBe("1AbCdEfGhIjKlMnOpQrStUv");
    expect(
      buildOptimizedPdfOpenUrl("https://drive.google.com/open?id=1AbCdEfGhIjKlMnOpQrStUv"),
    ).toBe("https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUv/view");
    expect(
      buildOptimizedPdfOpenUrl("https://drive.google.com/uc?export=download&id=1AbCdEfGhIjKlMnOpQrStUv"),
    ).toBe("https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUv/view");
    expect(buildOptimizedPdfOpenUrl("https://exemplo.com/laudos/a14.pdf")).toBe(
      "https://exemplo.com/laudos/a14.pdf",
    );
    expect(buildOptimizedPdfOpenUrl("javascript:alert(1)")).toBeNull();
  });

  it("cruza PDFs em lote pelo código Q_U/selo, subpasta, poligonal e titular ignorando CPF", () => {
    const clues = parsePdfFilenameClues(
      "QC_U26_LE_08957836497_Maria_dos_Dores_da_Silva.pdf",
      "Passarinho/QC_U26_LE_08957836497_Maria_dos_Dores_da_Silva.pdf",
    );
    expect(clues.primarySealCodesNorm).toContain("c26");
    expect(clues.secondarySealCodesNorm).toContain("u26");
    expect(clues.quadraUnidadeTag?.combinedNorm).toBe("c26");
    expect(clues.secondarySealCodesNorm).not.toContain("08957836497");
    expect(clues.textTokens).toContain("maria");
    expect(clues.textTokens).toContain("silva");

    const cluesB06 = parsePdfFilenameClues(
      "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda.pdf",
    );
    expect(cluesB06.primarySealCodesNorm).toContain("b6");
    expect(cluesB06.quadraUnidadeTag?.rawPair).toBe("QB_U06");

    const selos: SeloItem[] = [
      {
        id: "selo-u26-passarinho",
        numero_selo: "U26",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        data_inicio: "2026-09-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-u26-brejo",
        numero_selo: "U26",
        localizacao: "Brejo da Guabiraba",
        poligonal: "1",
        data_inicio: "2026-09-05",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-b06-vasco",
        numero_selo: "B06",
        localizacao: "Rua alto do eucalipto - Vasco da Gama",
        poligonal: "3",
        data_inicio: "2026-09-06",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-a14",
        numero_selo: "A14",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        data_inicio: "2026-08-12",
        data_fim: null,
        status: "em_andamento",
        pendencia: "Forro PVC",
        laudo_pdf_url: "https://drive.google.com/file/d/1ExistingPdfId12345/view",
      },
      {
        id: "selo-104",
        numero_selo: "104",
        localizacao: "Singapura",
        poligonal: "3",
        data_inicio: "2026-09-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const servicosTitulares = [
      {
        selo_id: "selo-u26-passarinho",
        localizacaoTratada: "Alto da bica - Passarinho",
        poligonalTratada: "2",
        chaveConcatenada: "alto da bica passarinho::2::u26",
        proprietario: "Maria dos Dores da Silva",
        colunaI: "U",
        colunaJ: "26",
      },
      {
        selo_id: "selo-u26-brejo",
        localizacaoTratada: "Brejo da Guabiraba",
        poligonalTratada: "1",
        chaveConcatenada: "brejo da guabiraba::1::u26",
        proprietario: "Jose Carlos Pereira",
        colunaI: "U",
        colunaJ: "26",
      },
      {
        selo_id: "selo-b06-vasco",
        localizacaoTratada: "Rua alto do eucalipto - Vasco da Gama",
        poligonalTratada: "3",
        chaveConcatenada: "vasco da gama::3::b06",
        proprietario: "Rita de Cassia Silva de Arruda",
        colunaI: "B",
        colunaJ: "06",
      },
    ];

    const matched = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-1",
          fileName: "QC_U26_LE_08957836497_Maria_dos_Dores_da_Silva.pdf",
        },
        {
          id: "pdf-2",
          fileName: "U26.pdf",
        },
        {
          id: "pdf-3",
          fileName: "Selo A14.pdf",
        },
        {
          id: "pdf-4",
          fileName: "Poligonal 3 - 104 - Joao.pdf",
          relativePath: "Singapura/Poligonal 3 - 104 - Joao.pdf",
        },
        {
          id: "pdf-5",
          fileName: "documento_aleatorio.pdf",
        },
        {
          id: "pdf-6",
          fileName: "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda.pdf",
        },
      ],
      selos,
      servicos: servicosTitulares,
    });

    // pdf-1 desambiguado pelo titular Maria dos Dores da Silva -> Alto da bica - Passarinho
    expect(matched[0].status).toBe("matched");
    expect(matched[0].matchedSelo?.id).toBe("selo-u26-passarinho");
    expect(matched[0].matchedTitular).toBe("Maria dos Dores da Silva");

    // pdf-2 ("U26.pdf" sem pista de área ou titular) fica ambíguo entre as 2 áreas
    expect(matched[1].status).toBe("ambiguous");
    expect(matched[1].matchedSelo).toBeNull();
    expect(matched[1].candidates).toHaveLength(2);

    // pdf-3 detecta que Selo A14 já possui PDF salvo
    expect(matched[2].status).toBe("matched");
    expect(matched[2].matchedSelo?.id).toBe("selo-a14");
    expect(matched[2].alreadyHasPdf).toBe(true);

    // pdf-4 cruza selo numérico 104 pela pasta Singapura + Poligonal 3
    expect(matched[3].status).toBe("matched");
    expect(matched[3].matchedSelo?.id).toBe("selo-104");

    // pdf-5 sem vínculo fica como unmatched
    expect(matched[4].status).toBe("unmatched");

    // pdf-6 (QB_U06) casa diretamente com B06 via Q<Quadra>_U<Unidade> + Titular
    expect(matched[5].status).toBe("matched");
    expect(matched[5].matchedSelo?.id).toBe("selo-b06-vasco");
    expect(matched[5].divergence.category).toBe("padrao_qu");
    expect(matched[5].divergence.pdfCode).toBe("QB_U06");
    expect(matched[5].divergence.appCode).toBe("B06");
  });

  it("prioriza cruzamento pelo nome do titular e gera relatório de divergências por área (PDFs e Banco)", () => {
    const selos: SeloItem[] = [
      {
        id: "selo-c26-varzea",
        numero_selo: "C26",
        localizacao: "Várzea - Ninho das Cobras",
        poligonal: "Poligonal 4",
        data_inicio: "2026-09-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-u26-outro",
        numero_selo: "U26",
        localizacao: "Brejo da Guabiraba",
        poligonal: "Poligonal 1",
        data_inicio: "2026-09-02",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-h11-passarinho",
        numero_selo: "H11",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "Poligonal 2",
        data_inicio: "2026-09-03",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const servicosTitulares = [
      {
        selo_id: null,
        localizacaoTratada: "4 - Várzea - Ninho das Cobras",
        poligonalTratada: "4",
        seloConcatenado: "C26",
        chaveConcatenada: "Várzea - Ninho das Cobras|4|C26",
        proprietario: "Maria dos Dores da Silva",
        colunaI: "C",
        colunaJ: "26",
      },
      {
        selo_id: "selo-u26-outro",
        localizacaoTratada: "Brejo da Guabiraba",
        poligonalTratada: "1",
        seloConcatenado: "U26",
        chaveConcatenada: "Brejo da Guabiraba|1|U26",
        proprietario: "Jose Carlos Pereira",
        colunaI: "U",
        colunaJ: "26",
      },
      {
        selo_id: null,
        localizacaoTratada: "Alto da Bica",
        poligonalTratada: "2",
        seloConcatenado: "H11",
        chaveConcatenada: "Alto da Bica|2|H11",
        proprietario: "Ana Paula Menezes",
        colunaI: "H",
        colunaJ: "11",
      },
    ];

    const results = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-u26-maria",
          fileName: "QC_U26_LE_08957836497_Maria_dos_Dores_da_Silva.pdf",
        },
        {
          id: "pdf-somente-nome",
          fileName: "Ana Menezes.pdf",
        },
      ],
      selos,
      servicos: servicosTitulares,
    });

    // Mesmo existindo um selo U26 em outra área (Jose Carlos Pereira), QC_U26 -> C26 + titular casa exatamente com C26!
    expect(results[0].status).toBe("matched");
    expect(results[0].matchedSelo?.id).toBe("selo-c26-varzea");
    expect(results[0].matchedTitular).toBe("Maria dos Dores da Silva");
    expect(results[0].divergence.category).toBe("padrao_qu");

    // Arquivo contendo apenas primeiro e último nome do titular cruza mesmo com localização resumida ("Alto da Bica" vs "Alto da bica - Passarinho")
    expect(results[1].status).toBe("matched");
    expect(results[1].matchedSelo?.id).toBe("selo-h11-passarinho");
    expect(results[1].matchedTitular).toBe("Ana Paula Menezes");
    expect(results[1].divergence.category).toBe("somente_titular");

    // Relatório consolidado por área para os PDFs
    const pdfReport = summarizePdfBatchDivergences(results);
    expect(pdfReport.totalDivergent).toBe(2);
    expect(pdfReport.totalPadraoQu).toBe(1);
    expect(pdfReport.totalSomenteTitular).toBe(1);
    expect(pdfReport.byArea.map((a) => a.area)).toContain("Várzea - Ninho das Cobras");
    expect(pdfReport.byArea.map((a) => a.area)).toContain("Alto da bica - Passarinho");

    // Auditoria de divergências no banco (ex.: serviço em "Alto da Bica" sem casa exata com "Alto da bica - Passarinho", e código divergente por selo_id)
    const servicosDb: ServicoSeloItem[] = [
      {
        id: "srv-1",
        selo_id: "selo-u26-outro",
        rowNumber: 1,
        colunaG: "Brejo da Guabiraba",
        poligonalTratada: "1",
        localizacaoTratada: "Brejo da Guabiraba",
        proprietario: "Jose Carlos Pereira",
        colunaI: "C",
        colunaJ: "26",
        seloConcatenado: "C26",
        chaveConcatenada: "Brejo da Guabiraba|1|C26",
        colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
        colO: { coluna: "O", titulo: "Serviço", valor: "PISO", valorFormatado: "PISO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "100", valorFormatado: "100" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      },
      {
        id: "srv-2",
        selo_id: null,
        rowNumber: 2,
        colunaG: "Alto da Bica",
        poligonalTratada: "2",
        localizacaoTratada: "Alto da Bica",
        proprietario: "Ana Paula Menezes",
        colunaI: "H",
        colunaJ: "11",
        seloConcatenado: "H11",
        chaveConcatenada: "Alto da Bica|2|H11",
        colM: { coluna: "M", titulo: "Tipo", valor: "PISO", valorFormatado: "PISO" },
        colO: { coluna: "O", titulo: "Serviço", valor: "PISO", valorFormatado: "PISO" },
        colP: { coluna: "P", titulo: "Qtd", valor: "1", valorFormatado: "1" },
        colQ: { coluna: "Q", titulo: "Total", valor: "100", valorFormatado: "100" },
        adicao: 0,
        adicaoTitulo: "Adição",
        supressao: 0,
        supressaoTitulo: "Supressão",
        dataRegistro: "",
        logRegistro: "",
      },
    ];
    const dbReport = auditDatabaseCodeDivergences({ selos, servicos: servicosDb });
    expect(dbReport.totalOcorrencias).toBe(2);
    expect(dbReport.byArea.find((a) => a.area === "Brejo da Guabiraba")?.codigoDivergente).toBe(1);
    expect(dbReport.byArea.find((a) => a.area === "Alto da Bica")?.servicosSemSeloApp).toBe(1);
  });

  it("resolve, persiste e sincroniza Mapa da Região por poligonal ou mapa geral da área", async () => {
    expect(isSupportedRegionMapFile(new File(["pdf"], "mapa.pdf", { type: "application/pdf" }))).toBe("pdf");
    expect(isSupportedRegionMapFile(new File(["png"], "mapa.png", { type: "image/png" }))).toBe("image");
    expect(isSupportedRegionMapFile(new File(["jpg"], "foto.jpg", { type: "image/jpeg" }))).toBe("image");
    expect(isSupportedRegionMapFile(new File(["txt"], "virus.exe", { type: "application/octet-stream" }))).toBeNull();

    const db = createChecklistDb(`region_maps_${Math.random()}`);
    const saveRes1 = await saveRegionMapLink({
      url: "https://drive.google.com/open?id=1AbCdEfGhIjKlMnOpQrStUv",
      localizacao: "Alto da bica - Passarinho",
      poligonal: "Poligonal 2",
      fileName: "mapa_poly2.pdf",
      supabase: null,
      isOnline: false,
      targetDb: db,
    });
    expect(saveRes1.entry.url).toBe("https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUv/view");

    const saveResGeral = await saveRegionMapLink({
      url: "https://drive.google.com/file/d/1GeralMapaArea12345/view?usp=sharing",
      localizacao: "Alto da bica - Passarinho",
      poligonal: "*",
      fileName: "mapa_geral.png",
      supabase: null,
      isOnline: false,
      targetDb: db,
    });
    expect(saveResGeral.entry.key).toBe(buildRegionMapKey("Alto da bica - Passarinho", "*"));

    const snapshot = await loadLocalSnapshot(db);
    // Match por poligonal numérica equivalente ("2" encontra "Poligonal 2")
    const matchedPoly2 = resolveRegionMap(
      snapshot.regionMaps,
      "Alto da bica - Passarinho",
      "2",
    );
    expect(matchedPoly2?.url).toBe("https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUv/view");

    // Fallback para Mapa Geral quando a poligonal não tem mapa próprio
    const matchedFallback = resolveRegionMap(
      snapshot.regionMaps,
      "Alto da bica - Passarinho",
      "3",
    );
    expect(matchedFallback?.url).toBe("https://drive.google.com/file/d/1GeralMapaArea12345/view");

    // Remoção funciona e pull remoto atualiza mapas no Dexie quando não há alteração pendente
    await removeRegionMapEntry({
      key: saveRes1.entry.key,
      supabase: null,
      isOnline: false,
      targetDb: db,
    });
    const afterRemove = await loadLocalSnapshot(db);
    expect(
      resolveRegionMap(afterRemove.regionMaps, "Alto da bica - Passarinho", "2")?.url,
    ).toBe("https://drive.google.com/file/d/1GeralMapaArea12345/view");

    const parsed = parseRegionMapsJson(
      JSON.stringify({
        [buildRegionMapKey("Vasco da Gama", "1")]: {
          key: buildRegionMapKey("Vasco da Gama", "1"),
          localizacao: "Vasco da Gama",
          poligonal: "1",
          url: "https://drive.google.com/open?id=1VascoPoly1Mapa98765",
          fileName: "vasco_p1.pdf",
          fileType: "pdf",
          updatedAt: "2026-12-11T10:00:00.000Z",
        },
      }),
    );
    expect(resolveRegionMap(parsed, "Vasco da Gama", "1")?.url).toBe(
      "https://drive.google.com/file/d/1VascoPoly1Mapa98765/view",
    );
  });

  it("extrai selo posicional (2ª letra + dígitos após 3ª letra) e proprietário após 4º separador, descobre localização sem conflitos e audita PDFs enviados", () => {
    // 1. Nomenclatura com underscore e com hífen: QB_U04_LE_09835129495_Simone_Santos_da_Silva -> B4 + Simone Santos da Silva
    const cluesUnderscore = parsePdfFilenameClues(
      "QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
    );
    expect(cluesUnderscore.quadraUnidadeTag?.quadra).toBe("B");
    expect(cluesUnderscore.quadraUnidadeTag?.unidade).toBe("4");
    expect(cluesUnderscore.quadraUnidadeTag?.combinedNorm).toBe("b4");
    expect(cluesUnderscore.primarySealCodesNorm[0]).toBe("b4");
    expect(cluesUnderscore.extractedCpf).toBe("09835129495");
    expect(cluesUnderscore.extractedOwnerName).toBe("Simone Santos da Silva");
    expect(cluesUnderscore.extractedOwnerTokens).toEqual(["simone", "santos", "silva"]);

    const cluesHyphen = parsePdfFilenameClues(
      "QB-U04-LE-09835129495-Simone-Santos-da-Silva.pdf",
    );
    expect(cluesHyphen.quadraUnidadeTag?.combinedNorm).toBe("b4");
    expect(cluesHyphen.extractedOwnerName).toBe("Simone Santos da Silva");

    // 2. Descoberta exata de localização quando múltiplas obras possuem o mesmo selo B4 / B04
    const selos: SeloItem[] = [
      {
        id: "selo-b4-vasco-sem-titular",
        numero_selo: "B4",
        localizacao: "Vasco da Gama",
        poligonal: "1",
        data_inicio: "2026-10-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: "https://drive.google.com/open?id=1DriveFileDuplicadoXYZ",
      },
      {
        id: "selo-b4-alto-joao",
        numero_selo: "B4",
        localizacao: "Alto da Bica",
        poligonal: "2",
        data_inicio: "2026-10-02",
        data_fim: "2026-11-10",
        status: "finalizado",
        pendencia: "",
        laudo_pdf_url: "https://drive.google.com/file/d/1DriveFileDuplicadoXYZ/view",
      },
      {
        id: "selo-b4-gameleira-simone",
        numero_selo: "B4",
        localizacao: "Gameleira/Bezerros",
        poligonal: "3",
        data_inicio: "2026-10-05",
        data_fim: "2026-11-20",
        status: "finalizado",
        pendencia: "",
      },
      {
        id: "selo-c9-sem-pdf",
        numero_selo: "C9",
        localizacao: "Gameleira/Bezerros",
        poligonal: "3",
        data_inicio: "2026-10-08",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const servicosTitulares = [
      {
        selo_id: "selo-b4-alto-joao",
        localizacaoTratada: "Alto da Bica",
        poligonalTratada: "2",
        seloConcatenado: "B4",
        chaveConcatenada: "alto da bica::2::b4",
        proprietario: "João Santos",
        colunaI: "B",
        colunaJ: "4",
      },
      {
        selo_id: "selo-b4-gameleira-simone",
        localizacaoTratada: "Gameleira/Bezerros",
        poligonalTratada: "3",
        seloConcatenado: "B4",
        chaveConcatenada: "gameleira bezerros::3::b4",
        proprietario: "Simone Santos da Silva",
        colunaI: "B",
        colunaJ: "4",
      },
    ];

    const matchOk = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-simone",
          fileName: "QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
        },
        {
          // PDF de outro proprietário com o mesmo sobrenome "Santos" não deve ser vinculado a João Santos nem ao selo sem titular
          id: "pdf-desconhecido",
          fileName: "QB_U04_LE_11122233344_Carlos_Eduardo_Santos.pdf",
        },
      ],
      selos,
      servicos: servicosTitulares,
    });

    expect(matchOk[0].status).toBe("matched");
    expect(matchOk[0].matchedSelo?.id).toBe("selo-b4-gameleira-simone");
    expect(matchOk[0].matchedSelo?.localizacao).toBe("Gameleira/Bezerros");
    expect(matchOk[0].matchedTitular).toBe("Simone Santos da Silva");

    // Trava anticonflito impede envio automático de "Carlos Eduardo Santos" para João Santos ou Vasco sem titular
    expect(matchOk[1].status).not.toBe("matched");
    expect(matchOk[1].matchedSelo).toBeNull();

    // 3. Auditoria dos PDFs já enviados detecta o mesmo Drive ID compartilhado entre Vasco e Alto da Bica
    const audit = auditUploadedSealPdfs({
      selos,
      servicos: servicosTitulares,
    });
    expect(audit.totalSelosAtivos).toBe(4);
    expect(audit.totalComPdf).toBe(2);
    expect(audit.totalSemPdf).toBe(2);
    expect(audit.totalDuplicados).toBe(2);

    const itemVasco = audit.items.find(
      (i) => i.selo.id === "selo-b4-vasco-sem-titular",
    );
    expect(itemVasco?.issueKind).toBe("pdf_duplicado_entre_selos");
    expect(itemVasco?.severity).toBe("critico");
    expect(itemVasco?.optimizedUrl).toBe(
      "https://drive.google.com/file/d/1DriveFileDuplicadoXYZ/view",
    );
    expect(itemVasco?.duplicatePeers[0]).toContain("Alto da Bica");

    const gameleiraCoverage = audit.byArea.find(
      (a) => a.area === "Gameleira/Bezerros",
    );
    expect(gameleiraCoverage?.totalSelos).toBe(2);
    expect(gameleiraCoverage?.comPdf).toBe(0);
    expect(gameleiraCoverage?.semPdf).toBe(2);

    // 4. Arquivo já renomeado pelo Apps Script dentro do Google Drive (ex: "<Selo> - Poligonal <N> - QB_U04_LE_...")
    const drivePrefixedClues = parsePdfFilenameClues(
      "B4 - Poligonal 3 - QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
      "Gameleira/Bezerros/B4 - Poligonal 3 - QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
    );
    expect(drivePrefixedClues.quadraUnidadeTag?.combinedNorm).toBe("b4");
    expect(drivePrefixedClues.primarySealCodesNorm[0]).toBe("b4");
    expect(drivePrefixedClues.extractedOwnerName).toBe("Simone Santos da Silva");
    expect(drivePrefixedClues.polyCoreHint).toBe("3");

    const driveMatch = matchPdfBatchToSelos({
      files: [
        {
          id: "drive-file-1",
          fileName: "B4 - Poligonal 3 - QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
          relativePath:
            "Gameleira/Bezerros/B4 - Poligonal 3 - QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
        },
      ],
      selos,
      servicos: servicosTitulares,
    });
    expect(driveMatch[0].status).toBe("matched");
    expect(driveMatch[0].matchedSelo?.id).toBe("selo-b4-gameleira-simone");
  });

  it("extrai e valida CPF da 1ª página do PDF, consolida cadastro moradores_cpf do Excel e cruza sem conflitos", () => {
    // 1. Validação Mod-11 e recuperação de zero à esquerda do Excel
    expect(isValidCpfDigits("52998224725")).toBe(true);
    expect(isValidCpfDigits("01456789031")).toBe(true);
    expect(isValidCpfDigits("11111111111")).toBe(false);
    expect(isValidCpfDigits("52998224720")).toBe(false);
    expect(normalizeCpfDigitsWithPad("1456789031")).toBe("01456789031");
    expect(formatCpfDigits("01456789031")).toBe("014.567.890-31");

    // 2. Extração de CPF e nome na 1ª página ignorando telefone de 11 dígitos
    const page1Sample = `
      LAUDO DE SERVIÇO HABITACIONAL - ORDEM DE SERVIÇO
      Telefone: (81) 99876-5432
      Proprietária: Simone Santos da Silva
      CPF: 014.567.890-31
      Localização: Gameleira/Bezerros - Poligonal 3
    `;
    const extracted = extractCpfAndOwnerFromFirstPageText(page1Sample);
    expect(extracted.cpfDigits).toBe("01456789031");
    expect(extracted.cpfFormatted).toBe("014.567.890-31");
    expect(extracted.ownerName).toBe("Simone Santos da Silva");

    // 3. Consolidação enxuta de moradores_cpf a partir de múltiplas linhas do Excel para o mesmo selo
    const selos: SeloItem[] = [
      {
        id: "selo-b4-gameleira",
        numero_selo: "B4",
        localizacao: "Gameleira/Bezerros",
        poligonal: "3",
        data_inicio: "2026-10-05",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-b4-vasco",
        numero_selo: "B4",
        localizacao: "Vasco da Gama",
        poligonal: "1",
        data_inicio: "2026-10-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const excelRows = [
      {
        sourceFile: "gameleira_b4.xlsx",
        sourceRow: 2,
        laudo: "1001",
        dataVisita: "10/10/2026",
        titular: "Simone",
        cpf: "",
        municipio: "Bezerros",
        nucleo: "Gameleira/Bezerros",
        colunaG: "3 - Gameleira/Bezerros",
        poligonalTratada: "3",
        localizacaoTratada: "Gameleira/Bezerros",
        setor: "Q",
        quadra: "B",
        unidade: "4",
        seloConcatenado: "B4",
        lote: "1",
        itemNumero: "1",
        tipoServico: "PISO",
        codigoSinapi: "100",
        servico: "PISO CERÂMICO",
        unidadeMedida: "M2",
        quantidade: 10,
        precoUnitario: 50,
        valorTotal: 500,
        adicao: 0,
        supressao: 0,
        saldo: 10,
        valorFinal: 500,
        logAlteracao: "",
        baseKey: "k1",
        fileOccurrenceIndex: 1,
        importHash: "h1",
        duplicateStatus: "novo" as const,
      },
      {
        sourceFile: "gameleira_b4.xlsx",
        sourceRow: 3,
        laudo: "1001",
        dataVisita: "10/10/2026",
        titular: "Simone Santos da Silva",
        cpf: "1456789031",
        municipio: "Bezerros",
        nucleo: "Gameleira/Bezerros",
        colunaG: "3 - Gameleira/Bezerros",
        poligonalTratada: "3",
        localizacaoTratada: "Gameleira/Bezerros",
        setor: "Q",
        quadra: "B",
        unidade: "4",
        seloConcatenado: "B4",
        lote: "1",
        itemNumero: "2",
        tipoServico: "PINTURA",
        codigoSinapi: "101",
        servico: "PINTURA LÁTEX",
        unidadeMedida: "M2",
        quantidade: 20,
        precoUnitario: 25,
        valorTotal: 500,
        adicao: 0,
        supressao: 0,
        saldo: 20,
        valorFinal: 500,
        logAlteracao: "",
        baseKey: "k2",
        fileOccurrenceIndex: 1,
        importHash: "h2",
        duplicateStatus: "novo" as const,
      },
    ];

    const moradores = buildMoradoresCpfFromExcelRows(excelRows, selos);
    expect(moradores).toHaveLength(1);
    expect(moradores[0].selo_id).toBe("selo-b4-gameleira");
    expect(moradores[0].cpf_digits).toBe("01456789031");
    expect(moradores[0].cpf).toBe("014.567.890-31");
    expect(moradores[0].proprietario).toBe("Simone Santos da Silva");

    const extraMoradores: MoradorCpfItem[] = [
      ...moradores,
      {
        id: "morador-vasco-b4",
        selo_id: "selo-b4-vasco",
        localizacao: "Vasco da Gama",
        poligonal: "1",
        numero_selo: "B4",
        proprietario: "João Carlos Ferreira",
        cpf: "529.982.247-25",
        cpf_digits: "52998224725",
        chave_unica: "vasco da gama::1::b4",
      },
    ];

    // 4. PDF genérico sem código de selo no nome cruza exato pelo CPF extraído da 1ª página
    //    e PDF com CPF diferente do cadastrado é bloqueado pela trava anticonflito por CPF
    const matchByCpf = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-generico-simone",
          fileName: "ordem_servico_digitalizada_01.pdf",
          pdfContentCpf: extracted.cpfDigits,
          pdfContentOwner: extracted.ownerName,
          pdfPage1Status: "cpf_encontrado",
        },
        {
          id: "pdf-conflito-cpf",
          fileName: "B4 - Vasco da Gama.pdf",
          pdfContentCpf: "01456789031",
          pdfPage1Status: "cpf_encontrado",
        },
      ],
      selos,
      moradoresCpf: extraMoradores,
    });

    expect(matchByCpf[0].status).toBe("matched");
    expect(matchByCpf[0].matchedSelo?.id).toBe("selo-b4-gameleira");
    expect(matchByCpf[0].matchedCpf).toBe("014.567.890-31");
    expect(matchByCpf[0].effectiveCpfOrigin).toBe("primeira_pagina");

    // "B4 - Vasco da Gama.pdf" traz CPF de Simone (Gameleira), não do Vasco:
    // trava anticonflito rejeita Vasco (CPF diverge) e vincula/protege contra envio errado
    expect(matchByCpf[1].matchedSelo?.id).not.toBe("selo-b4-vasco");

    // 5. Trava anticonflito contra falso positivo por sobrenomes comuns ("Silva", "Santos")
    const selosComSobrenomeComum: SeloItem[] = [
      {
        id: "selo-b19-vila-arraes",
        numero_selo: "B19",
        localizacao: "Vila Arraes",
        poligonal: "2",
        data_inicio: "2026-10-01",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];
    const moradoresComSobrenomeComum: MoradorCpfItem[] = [
      {
        id: "morador-maria-jose-b19",
        selo_id: "selo-b19-vila-arraes",
        localizacao: "Vila Arraes",
        poligonal: "2",
        numero_selo: "B19",
        proprietario: "Maria José da Silva Santos",
        cpf: "",
        cpf_digits: "",
        chave_unica: "vila arraes::2::b19",
      },
    ];
    const falseMatchCheck = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-simone-b4",
          fileName: "QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf",
        },
      ],
      selos: selosComSobrenomeComum,
      moradoresCpf: moradoresComSobrenomeComum,
    });
    expect(falseMatchCheck[0].status).toBe("unmatched");
    expect(falseMatchCheck[0].matchedSelo).toBeNull();

    // 6. Selo único no app (ex.: A52 sem titular/CPF cadastrado ainda) vincula automaticamente sem ficar preso em "1 selo possível"
    const selosUnicoA52: SeloItem[] = [
      {
        id: "selo-a52-favela",
        numero_selo: "A52",
        localizacao: "Favela de plástico - Corrego Genipapo",
        poligonal: "1",
        data_inicio: "2026-10-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-b06-dois-unidos",
        numero_selo: "B06",
        localizacao: "Dois unidos I",
        poligonal: "1",
        data_inicio: "2026-10-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-b06-eucalipto",
        numero_selo: "B06",
        localizacao: "Rua alto do eucalipto",
        poligonal: "1",
        data_inicio: "2026-10-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const moradoresDivergenciaNomeArea: MoradorCpfItem[] = [
      {
        id: "morador-rita-b06",
        selo_id: null, // Mesmo sem selo_id pré-vinculado e com "Dois Unidos 1" vs "Dois unidos I"
        localizacao: "Dois Unidos 1",
        poligonal: "1",
        numero_selo: "B6",
        proprietario: "Rita de Cassia Silva de Arruda",
        cpf: "093.869.674-21",
        cpf_digits: "09386967421",
        chave_unica: "dois unidos 1::1::b6",
      },
    ];

    const resUnicoEFuzzy = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-a52-unico",
          fileName: "QA_U52_LE_09893708443_Jaqueline_Walmeri_Pereira_da_Silva.pdf",
          pdfContentCpf: "09893708443",
          pdfPage1Status: "cpf_encontrado",
        },
        {
          id: "pdf-b06-rita",
          fileName: "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda.pdf",
          pdfContentCpf: "09386967421",
          pdfPage1Status: "cpf_encontrado",
        },
      ],
      selos: selosUnicoA52,
      moradoresCpf: moradoresDivergenciaNomeArea,
    });

    expect(resUnicoEFuzzy[0].status).toBe("matched");
    expect(resUnicoEFuzzy[0].matchedSelo?.id).toBe("selo-a52-favela");

    expect(resUnicoEFuzzy[1].status).toBe("matched");
    expect(resUnicoEFuzzy[1].matchedSelo?.id).toBe("selo-b06-dois-unidos");
    expect(resUnicoEFuzzy[1].matchedCpf).toBe("093.869.674-21");
  });

  it("prioriza motor de CPF sem seletor de localização e evita duplicidade pelo pdf_titulo em moradores_cpf", async () => {
    const selos: SeloItem[] = [
      {
        id: "selo-b6-dois-unidos",
        numero_selo: "B06",
        localizacao: "Dois unidos I",
        poligonal: "1",
        data_inicio: "2026-10-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
      {
        id: "selo-b6-eucalipto",
        numero_selo: "B06",
        localizacao: "Rua alto do eucalipto",
        poligonal: "1",
        data_inicio: "2026-10-10",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
      },
    ];

    const catalogTitle = "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda.pdf";
    const moradoresCatalogados: MoradorCpfItem[] = [
      {
        id: "morador-rita-catalogado",
        selo_id: "selo-b6-dois-unidos",
        localizacao: "Dois unidos I",
        poligonal: "1",
        numero_selo: "B06",
        proprietario: "Rita de Cassia Silva de Arruda",
        cpf: "093.869.674-21",
        cpf_digits: "09386967421",
        chave_unica: "dois unidos i::1::b6",
        pdf_titulo: catalogTitle,
        pdf_titulo_base: catalogTitle,
        pdf_url: "https://drive.google.com/file/d/abc123/view",
      },
    ];

    // 1. Cópia "(1)" do mesmo arquivo já catalogado é identificada como duplicada e marcada para pular
    const copyVsVersionRes = matchPdfBatchToSelos({
      files: [
        {
          id: "f-copia",
          fileName: "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda (1).pdf",
        },
        {
          id: "f-v02",
          fileName: "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda (02).pdf",
        },
      ],
      selos,
      moradoresCpf: moradoresCatalogados,
    });

    expect(copyVsVersionRes[0].status).toBe("matched");
    expect(copyVsVersionRes[0].matchedSelo?.id).toBe("selo-b6-dois-unidos");
    expect(copyVsVersionRes[0].catalogMatch?.relation).toBe("mesma_versao_ou_copia");
    expect(copyVsVersionRes[0].alreadyHasPdf).toBe(true);

    // 2. Versão real "(02)" é detectada como nova versão e liberada para atualizar selo e catálogo
    expect(copyVsVersionRes[1].status).toBe("matched");
    expect(copyVsVersionRes[1].matchedSelo?.id).toBe("selo-b6-dois-unidos");
    expect(copyVsVersionRes[1].catalogMatch?.relation).toBe("nova_versao");
    expect(copyVsVersionRes[1].alreadyHasPdf).toBe(false);

    // 3. Reimportar Excel em syncMoradoresCpfRegistry preserva pdf_titulo e pdf_url já catalogados no banco CPF
    await db.moradores_cpf.clear();
    await catalogPdfTitleInMoradoresCpf({
      supabase: null,
      selo: selos[0],
      fileName: "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda (02).pdf",
      fileUrl: "https://drive.google.com/file/d/v02link/view",
      cpfDigits: "09386967421",
      proprietario: "Rita de Cassia Silva de Arruda",
    });

    const beforeExcelSync = await db.moradores_cpf.toArray();
    expect(beforeExcelSync).toHaveLength(1);
    expect(beforeExcelSync[0].pdf_titulo).toBe(
      "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda (02).pdf",
    );
    expect(beforeExcelSync[0].pdf_titulo_base).toBe(
      "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda.pdf",
    );

    const reimportedFromExcel = buildMoradoresCpfFromExcelRows(
      [
        {
          sourceFile: "Planilha_Dois_Unidos.xlsx",
          sourceRow: 12,
          laudo: "LAUDO 01",
          dataVisita: "10/10/2026",
          titular: "Rita de Cassia Silva de Arruda",
          cpf: "09386967421",
          municipio: "Recife",
          nucleo: "Dois unidos I",
          colunaG: "Dois unidos I",
          poligonalTratada: "1",
          localizacaoTratada: "Dois unidos I",
          setor: "1",
          quadra: "B",
          unidade: "6",
          seloConcatenado: "B6",
          lote: "06",
          itemNumero: "1",
          tipoServico: "Piso",
          codigoSinapi: "1001",
          servico: "Regularizacao",
          unidadeMedida: "m2",
          quantidade: 10,
          precoUnitario: 20,
          valorTotal: 200,
          adicao: 0,
          supressao: 0,
          saldo: 200,
          valorFinal: 200,
          logAlteracao: "",
          baseKey: "dois unidos i::1::b6::1001",
          fileOccurrenceIndex: 0,
          importHash: "hash-test-rita",
          duplicateStatus: "novo",
        },
      ],
      selos,
    );

    const syncRes = await syncMoradoresCpfRegistry({
      supabase: null,
      items: reimportedFromExcel,
    });
    expect(syncRes.withPdfTitleCount).toBe(1);

    const afterExcelSync = await db.moradores_cpf.toArray();
    expect(afterExcelSync).toHaveLength(1);
    expect(afterExcelSync[0].pdf_titulo).toBe(
      "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda (02).pdf",
    );
    expect(afterExcelSync[0].pdf_url).toBe("https://drive.google.com/file/d/v02link/view");
  });

  it("extrai CPF do nome sem abrir PDF, reconhece selos exclusivos do Excel (pending-excel) para envio 100% automático e cria apenas selos ausentes sem duplicar áreas", async () => {
    await db.areas.clear();
    await db.poligonais.clear();
    await db.selos.clear();
    await db.moradores_cpf.clear();

    // Área/Poligonal/Selo já existente com escrita romana ("Dois unidos I")
    const areaExistente = {
      id: "area-dois-unidos",
      nome: "Dois unidos I",
      construtora: "Construtora Teste",
      link_localizacao: "",
    };
    const polyExistente = {
      id: "poly-dois-unidos-1",
      area_id: "area-dois-unidos",
      localizacao: "Dois unidos I",
      poligonal: "Poligonal 1",
    };
    const seloExistente = {
      id: "selo-b6-existente",
      area_id: "area-dois-unidos",
      numero_selo: "B6",
      localizacao: "Dois unidos I",
      poligonal: "Poligonal 1",
      data_inicio: "2026-01-10",
      data_fim: null,
      status: "em_andamento" as const,
      pendencia: "",
      laudo_pdf_url: null,
      deleted_at: null,
    };

    await db.areas.put(toAreaRecord(areaExistente));
    await db.poligonais.put(toPoligonalRecord(polyExistente));
    await db.selos.put(toSeloRecord(seloExistente));

    // Registro vindo do Excel com selo A52 ainda não cadastrado na página inicial (public.selos)
    const moradorExcelNovo = {
      id: "morador-jaqueline-a52",
      selo_id: null,
      localizacao: "Mustardinha",
      poligonal: "1",
      numero_selo: "A52",
      proprietario: "Jaqueline Walmeri Pereira da Silva",
      cpf: "098.937.084-43",
      cpf_digits: "09893708443",
      chave_unica: "mustardinha::1::a52",
      origem: "excel",
    };
    await db.moradores_cpf.put(toMoradorCpfRecord(moradorExcelNovo));

    // 1. Leitura instantânea apenas pelo nome do arquivo (sem abrir PDF binário)
    const clues = parsePdfFilenameClues(
      "QA_U52_LE_09893708443_Jaqueline_Walmeri_Pereira_da_Silva.pdf",
    );
    expect(clues.extractedCpf).toBe("09893708443");
    expect(clues.quadraUnidadeTag?.combinedNorm).toBe("a52");

    // 2. Cruzamento gera candidato virtual pending-excel:: e marca isAutoMatch100 + willCreateSeloInChecklist
    const matchRes = matchPdfBatchToSelos({
      files: [
        {
          id: "pdf-jaqueline",
          fileName: "QA_U52_LE_09893708443_Jaqueline_Walmeri_Pereira_da_Silva.pdf",
        },
        {
          id: "pdf-rita",
          fileName: "QB_U06_LE_09386967421_Rita_de_Cassia_Silva_de_Arruda.pdf",
        },
      ],
      selos: [seloExistente],
      moradoresCpf: [
        moradorExcelNovo,
        {
          selo_id: "selo-b6-existente",
          localizacao: "Dois unidos I",
          poligonal: "Poligonal 1",
          numero_selo: "B6",
          proprietario: "Rita de Cassia Silva de Arruda",
          cpf: "093.869.674-21",
          cpf_digits: "09386967421",
        },
      ],
    });

    expect(matchRes).toHaveLength(2);
    expect(matchRes[0].status).toBe("matched");
    expect(matchRes[0].matchedSelo?.id).toBe("pending-excel::mustardinha::1::a52");
    expect(matchRes[0].willCreateSeloInChecklist).toBe(true);
    expect(matchRes[0].isAutoMatch100).toBe(true);
    expect(matchRes[0].matchedSelo?.data_inicio).toBe("");

    expect(matchRes[1].status).toBe("matched");
    expect(matchRes[1].matchedSelo?.id).toBe("selo-b6-existente");
    expect(matchRes[1].willCreateSeloInChecklist).toBeFalsy();
    expect(matchRes[1].isAutoMatch100).toBe(true);

    // 3. ensureChecklistSelosExist cria A52 + área Mustardinha, reutiliza B6 com "Dois Unidos 1" (romano vs arábico) e atualiza selo_id no moradores_cpf
    const seedRes = await ensureChecklistSelosExist({
      supabase: null,
      items: [
        {
          localizacao: "Dois Unidos 1",
          poligonal: "Pol. 1",
          numero_selo: "B6",
          chave_unica: "dois unidos 1::1::b6",
        },
        {
          localizacao: "Mustardinha",
          poligonal: "1",
          numero_selo: "A52",
          chave_unica: "mustardinha::1::a52",
          cpf_digits: "09893708443",
          data_inicio: "2026-01-15",
        },
      ],
    });

    expect(seedRes.reusedSelosCount).toBe(1);
    expect(seedRes.createdSelosCount).toBe(0);
    expect(seedRes.blockedImportCreationCount).toBe(1);
    expect(seedRes.resolvedByChave.get("dois unidos 1::1::b6")?.id).toBe("selo-b6-existente");
    expect(seedRes.resolvedByChave.has("mustardinha::1::a52")).toBe(false);

    const allAreas = await db.areas.toArray();
    const allSelos = await db.selos.toArray();
    expect(allAreas).toHaveLength(1); // Apenas a área já existente pode permanecer
    expect(allSelos).toHaveLength(1); // Apenas o selo já existente permanece

    const updatedMorador = await db.moradores_cpf.get("morador-jaqueline-a52");
    expect(updatedMorador?.selo_id).toBeNull();
  });

  it("não inventa a data de hoje e preserva finalização de selo antigo ao cruzar importações", async () => {
    await db.areas.clear();
    await db.poligonais.clear();
    await db.selos.clear();

    const finalizado = {
      id: "selo-antigo-finalizado",
      area_id: "area-antiga",
      numero_selo: "H8",
      localizacao: "Mustardinha",
      poligonal: "1",
      data_inicio: "2025-08-10",
      data_fim: "2025-09-20",
      status: "finalizado" as const,
      pendencia: "Registro histórico preservado",
      laudo_pdf_url: null,
      deleted_at: null,
    };
    await db.selos.put(toSeloRecord(finalizado));

    const result = await ensureChecklistSelosExist({
      supabase: null,
      items: [
        {
          localizacao: "Mustardinha",
          poligonal: "1",
          numero_selo: "H8",
          chave_unica: "mustardinha::1::h8",
        },
        {
          localizacao: "Mustardinha",
          poligonal: "1",
          numero_selo: "H9",
          chave_unica: "mustardinha::1::h9",
        },
      ],
    });

    expect(result.reusedSelosCount).toBe(1);
    expect(result.createdSelosCount).toBe(0);
    expect(result.skippedWithoutDateCount).toBe(0);
    expect(result.blockedImportCreationCount).toBe(1);
    expect(result.resolvedByChave.get("mustardinha::1::h8")?.data_fim).toBe("2025-09-20");
    expect(result.resolvedByChave.has("mustardinha::1::h9")).toBe(false);

    const selosDepois = await db.selos.toArray();
    expect(selosDepois).toHaveLength(1);
    expect(selosDepois[0].data_inicio).toBe("2025-08-10");
    expect(selosDepois[0].data_fim).toBe("2025-09-20");
    expect(selosDepois[0].status).toBe("finalizado");
  });

  it("reconhece versões do Apps Script iguais ou superiores a v2.11 (como 2.13-supabase-local-sync) sem gerar conflito", () => {
    expect(parseAppsScriptSemver("2.13-supabase-local-sync")).toEqual({ major: 2, minor: 13 });
    expect(parseAppsScriptSemver("v2.11")).toEqual({ major: 2, minor: 11 });
    expect(isAppsScriptVersionAtLeast("2.13-supabase-local-sync", 2, 11)).toBe(true);
    expect(isAppsScriptVersionAtLeast("2.11-supabase-local-sync", 2, 11)).toBe(true);
    expect(isAppsScriptVersionAtLeast("3.0", 2, 11)).toBe(true);
    expect(isAppsScriptVersionAtLeast("2.10-legacy", 2, 11)).toBe(false);
    expect(isAppsScriptVersionAtLeast("2.8", 2, 11)).toBe(false);
    expect(isAppsScriptVersionAtLeast("", 2, 11)).toBe(false);
  });

  it("agrupa selos por localização em ordem alfabética A-Z e gera PDF com Selos em Andamento antes dos Finalizados", async () => {
    const grouped = groupSealsByLocationAlpha([
      { localizacao: "Vila Arraes", poligonal: "2", numero_selo: "C12" },
      { localizacao: "Alto da bica - Passarinho", poligonal: "2", numero_selo: "H11" },
      { localizacao: "Vila Arraes", poligonal: "2", numero_selo: "A01" },
      { localizacao: "Mustardinha", poligonal: "1", numero_selo: "H06" },
      { localizacao: "alto da bica - passarinho", poligonal: "2", numero_selo: "A13" },
    ]);

    expect(grouped.map((g) => g.localizacao)).toEqual([
      "Alto da bica - Passarinho",
      "Mustardinha",
      "Vila Arraes",
    ]);
    expect(grouped[0].items.map((i) => i.numero_selo)).toEqual(["A13", "H11"]);
    expect(grouped[2].items.map((i) => i.numero_selo)).toEqual(["A01", "C12"]);

    const { blob, filename } = buildResumoPdf({
      data: {
        ok: true,
        resumo: {
          inicio: "2026-11-01",
          fim: "2026-12-13",
          finalizados: 2,
          total_selos: 4,
          percentual_executado: 50,
          visitorias: 10,
          media_efetivo: 8,
          soma_efetivo: 80,
          produtividade: 0.2,
          tempo_medio_execucao: 20,
          total_localizacoes: 2,
        },
        resumo_construtoras: [],
        finalizados: [
          {
            numero_selo: "C12",
            construtora: "Elite",
            localizacao: "Vila Arraes",
            poligonal: "2",
            data_inicio: "2026-11-19",
            data_fim: "2026-11-30",
            duracao_dias: 11,
          },
          {
            numero_selo: "H11",
            construtora: "Elite",
            localizacao: "Alto da bica - Passarinho",
            poligonal: "2",
            data_inicio: "2026-10-16",
            data_fim: "2026-12-07",
            duracao_dias: 52,
          },
        ],
      },
      localizacoes: [
        {
          localizacao: "Alto da bica - Passarinho",
          construtora: "Elite",
          finalizados: 1,
          emAndamento: 1,
          mediaDias: 52,
          poligonais: ["2"],
        },
      ],
      emAndamento: [
        {
          numero_selo: "B04",
          construtora: "Elite",
          localizacao: "Vila Arraes",
          poligonal: "2",
          data_inicio: "2026-12-01",
          dias_em_andamento: 12,
        },
        {
          numero_selo: "A02",
          construtora: "Elite",
          localizacao: "Alto da bica - Passarinho",
          poligonal: "2",
          data_inicio: "2026-12-05",
          dias_em_andamento: 8,
        },
      ],
      construtoraFiltro: "",
      totalEmAndamento: 2,
    });

    expect(filename).toBe("resumo-checklist-2026-11-01-a-2026-12-13.pdf");
    expect(blob.size).toBeGreaterThan(1000);
    const pdfBuffer = await blob.arrayBuffer();
    const pdfRawText = new TextDecoder("latin1").decode(pdfBuffer);
    const emAndamentoIdx = pdfRawText.indexOf("Selos em Andamento");
    const finalizadosIdx = pdfRawText.indexOf("Selos Finalizados");
    expect(emAndamentoIdx).toBeGreaterThan(-1);
    expect(finalizadosIdx).toBeGreaterThan(emAndamentoIdx);
  });

  it("RNL2: audita selos 'Em andamento' marcados como 'A iniciar', protege pendência/campo e limpa preservando PDF (OS)", async () => {
    const testDb = createChecklistDb("test-rnl2-a-iniciar-cleanup");
    await testDb.areas.bulkPut([
      toAreaRecord({
        id: "area-ab",
        legacy_id: "leg-ab",
        nome: "Alto da bica - Passarinho",
        construtora: "Elite",
      }),
      toAreaRecord({
        id: "area-va",
        legacy_id: "leg-va",
        nome: "Vila Arraes",
        construtora: "Elite",
      }),
    ]);

    const selosSeed: SeloItem[] = [
      {
        id: "s-a20",
        legacy_id: null,
        area_id: "area-ab",
        numero_selo: "A20",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: "https://drive.google.com/file/d/os-a20/view",
        deleted_at: null,
      },
      {
        id: "s-a38",
        legacy_id: null,
        area_id: "area-ab",
        numero_selo: "A38",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        data_inicio: "2026-11-17",
        data_fim: null,
        status: "em_andamento",
        pendencia: "Falta eletrica",
        laudo_pdf_url: "https://drive.google.com/file/d/os-a38/view",
        deleted_at: null,
      },
      {
        id: "s-b04",
        legacy_id: null,
        area_id: "area-va",
        numero_selo: "B04",
        localizacao: "Vila Arraes",
        poligonal: "1",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
      {
        id: "s-campo",
        legacy_id: null,
        area_id: "area-va",
        numero_selo: "B05",
        localizacao: "Vila Arraes",
        poligonal: "1",
        data_inicio: "2026-12-14",
        data_fim: null,
        status: "em_andamento",
        pendencia: "",
        laudo_pdf_url: null,
        deleted_at: null,
      },
    ];
    await testDb.selos.bulkPut(selosSeed.map((s) => toSeloRecord(s)));
    await testDb.moradores_cpf.put(
      toMoradorCpfRecord({
        id: "m-a20",
        selo_id: "s-a20",
        localizacao: "Alto da bica - Passarinho",
        poligonal: "2",
        numero_selo: "A20",
        proprietario: "Morador A20",
        cpf: "111.222.333-44",
        cpf_digits: "11122233344",
        chave_unica: "alto da bica - passarinho::2::a20",
      }),
    );

    const parsed = buildAcompanhamentoFromMatrices("RNL2 - LOTES.xlsx", [
      {
        name: "R2 LOTE 2",
        matrix: [
          ["LOTE / SETOR", "CONSTRUTORA", "COMUNIDADE", "SELO", "POLIGONAL", "DATA DE INÍCIO", "DATA DE CONCLUSÃO", "Finalizada"],
          ["2", "ELITE", "Alto da Bica", "A14", "2", "12/08/2026", "", "Em andamento"],
          ["2", "ELITE", "Alto da Bica", "A20", "2", "", "", "A iniciar"],
          ["2", "ELITE", "Alto da Bica", "A38", "2", "", "", "A iniciar"],
          ["2", "ELITE", "Vila Arraes", "B04", "1", "", "", "A iniciar"],
          ["2", "ELITE", "Vila Arraes", "B05", "1", "", "", "A iniciar"],
        ],
      },
    ]);

    expect(parsed.rows).toHaveLength(1);
    expect(parsed.aIniciarRows).toHaveLength(4);

    const conflicts = findRnl2AIniciarConflicts({
      aIniciarRows: parsed.aIniciarRows,
      areas: await testDb.areas.toArray(),
      selos: await testDb.selos.toArray(),
      protectedSeloIds: new Set(["s-campo"]),
    });

    expect(conflicts).toHaveLength(4);
    const a20 = conflicts.find((c) => c.appSelo.id === "s-a20")!;
    const a38 = conflicts.find((c) => c.appSelo.id === "s-a38")!;
    const b04 = conflicts.find((c) => c.appSelo.id === "s-b04")!;
    const b05 = conflicts.find((c) => c.appSelo.id === "s-campo")!;

    expect(a20.hasFieldProtection).toBe(false);
    expect(a20.selectedForCleanup).toBe(true);
    expect(b04.hasFieldProtection).toBe(false);
    expect(b04.selectedForCleanup).toBe(true);

    expect(a38.hasFieldProtection).toBe(true);
    expect(a38.protectionReason).toContain("Com pendência");
    expect(a38.selectedForCleanup).toBe(false);

    expect(b05.hasFieldProtection).toBe(true);
    expect(b05.protectionReason).toContain("Registro de campo");
    expect(b05.selectedForCleanup).toBe(false);

    const cleanup = await cleanupRnl2AIniciarFalseSelos({
      supabase: null,
      conflicts,
      targetDb: testDb,
    });
    expect(cleanup.softDeletedSelosCount).toBe(2);
    expect(cleanup.preservedPdfUrlsCount).toBe(1);

    const remainingIds = (await testDb.selos.toArray()).map((s) => s.id).sort();
    expect(remainingIds).toEqual(["s-a38", "s-campo"]);

    const moradorA20 = await testDb.moradores_cpf.get("m-a20");
    expect(moradorA20?.selo_id).toBeNull();
    expect(moradorA20?.pdf_url).toBe("https://drive.google.com/file/d/os-a20/view");

    await testDb.delete();
  });
});




