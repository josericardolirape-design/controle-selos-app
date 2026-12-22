// @vitest-environment node
import "fake-indexeddb/auto";
import type { SupabaseClient } from "@supabase/supabase-js";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { createChecklistDb, generateUuid } from "../db/dexieDb";
import {
  OfflineFirstSyncEngine,
  createLocalServicoSeloAndEnqueue,
  createSupabaseSyncTransport,
  type SyncTransport,
} from "../services/syncEngine";
import {
  BUDGET_CEILING_CONFIG_KEY,
  clearPendingBudgetCeiling,
  flushPendingBudgetCeilingToSupabase,
  getPendingBudgetCeiling,
  getUniversalBudgetCeiling,
  saveSharedBudgetCeilingToSupabase,
  setPendingBudgetCeiling,
  setUniversalBudgetCeiling,
} from "../utils/budgetCeiling";

class MemoryStorage {
  private map = new Map<string, string>();
  getItem(key: string): string | null {
    return this.map.has(key) ? (this.map.get(key) as string) : null;
  }
  setItem(key: string, value: string): void {
    this.map.set(key, String(value));
  }
  removeItem(key: string): void {
    this.map.delete(key);
  }
  clear(): void {
    this.map.clear();
  }
}

function createMockSupabase(options: {
  upsertResult?: { error: { code?: string; message?: string } | null };
  configRows?: Array<{ key: string; value: string }>;
}) {
  const upserts: Array<{ table: string; payload: Record<string, unknown> }> = [];
  const client = {
    from(table: string) {
      return {
        upsert: async (payload: Record<string, unknown>) => {
          upserts.push({ table, payload });
          return options.upsertResult ?? { error: null };
        },
        select: () => ({
          in: async () => ({ data: options.configRows ?? [], error: null }),
          range: async () => ({ data: [], error: null }),
          order: () => ({
            order: () => ({
              range: async () => ({ data: [], error: null }),
            }),
          }),
        }),
      };
    },
  } as unknown as SupabaseClient;
  return { client, upserts };
}

describe("financial sync reliability", () => {
  const originalLocalStorage = globalThis.localStorage;

  beforeEach(() => {
    Object.defineProperty(globalThis, "localStorage", {
      value: new MemoryStorage(),
      configurable: true,
      writable: true,
    });
  });

  afterEach(() => {
    clearPendingBudgetCeiling();
    Object.defineProperty(globalThis, "localStorage", {
      value: originalLocalStorage,
      configurable: true,
      writable: true,
    });
  });

  it("queues budget ceiling locally when offline or transient error, and clears on confirmation", async () => {
    const offlineRes = await saveSharedBudgetCeilingToSupabase(null, 17500);
    expect(offlineRes.ok).toBe(false);
    expect(offlineRes.reason).toBe("offline");
    expect(offlineRes.pending).toBe(true);
    expect(getPendingBudgetCeiling()).toBe(17500);

    const errMock = createMockSupabase({
      upsertResult: { error: { code: "57014", message: "timeout" } },
    });
    const errRes = await saveSharedBudgetCeilingToSupabase(errMock.client, 18100.5);
    expect(errRes.ok).toBe(false);
    expect(errRes.reason).toBe("error");
    expect(errRes.pending).toBe(true);
    expect(getPendingBudgetCeiling()).toBe(18100.5);

    const okMock = createMockSupabase({ upsertResult: { error: null } });
    const flushed = await flushPendingBudgetCeilingToSupabase(okMock.client);
    expect(flushed).toBe("flushed");
    expect(getPendingBudgetCeiling()).toBeNull();
    expect(okMock.upserts).toEqual([
      {
        table: "configuracoes_app",
        payload: { key: BUDGET_CEILING_CONFIG_KEY, value: "18100.5" },
      },
    ]);
  });

  it("does not queue endless retries when Supabase rejects budget ceiling with RLS 42501", async () => {
    setPendingBudgetCeiling(17000);
    const forbiddenMock = createMockSupabase({
      upsertResult: {
        error: { code: "42501", message: "new row violates row-level security policy" },
      },
    });
    const res = await saveSharedBudgetCeilingToSupabase(forbiddenMock.client, 17200);
    expect(res.ok).toBe(false);
    expect(res.reason).toBe("forbidden");
    expect(res.pending).toBe(false);
    expect(getPendingBudgetCeiling()).toBeNull();
  });

  it("prevents remote pull from overwriting an unsynced local budget ceiling until flushed", async () => {
    setUniversalBudgetCeiling(19000);
    setPendingBudgetCeiling(19000);

    const { client } = createMockSupabase({
      configRows: [{ key: BUDGET_CEILING_CONFIG_KEY, value: "16200" }],
    });
    const transport = createSupabaseSyncTransport(client);
    await transport.pullAll();

    expect(getUniversalBudgetCeiling()).toBe(19000);

    // Após limpar pendência, o valor remoto volta a ser aplicado normalmente
    clearPendingBudgetCeiling();
    await transport.pullAll();
    expect(getUniversalBudgetCeiling()).toBe(16200);
  });

  it("keeps outbox item queued when Supabase succeeds and Google Sheets mirror fails, retrying only Sheets", async () => {
    const testDb = createChecklistDb(`fin_sync_${generateUuid()}`);
    let applyOpCalls = 0;
    let mirrorCalls = 0;
    let failMirror = true;

    const transport: SyncTransport = {
      async applyOperation(params) {
        applyOpCalls += 1;
        return {
          ok: true,
          status: "applied",
          deduplicated: false,
          entity_type: "servico_selo",
          entity_id: String(params.payload.id),
          version: 1,
          servico_selo: {
            id: String(params.payload.id),
            legacy_row_number: 0,
            localizacao_tratada: String(params.payload.localizacao),
            poligonal_tratada: String(params.payload.poligonal),
            selo_concatenado: String(params.payload.numero_selo),
            proprietario: String(params.payload.proprietario),
            col_m_valor: String(params.payload.tipo_servico),
            col_o_valor: String(params.payload.servico),
            col_p_valor: String(params.payload.quantidade),
            col_q_valor: String(params.payload.total),
            adicao: Number(params.payload.adicao),
            supressao: Number(params.payload.supressao),
            version: 1,
          },
        };
      },
      async pullAll() {
        return {
          areas: [],
          poligonais: [],
          selos: [],
          visitorias: [],
          servicos_selos: [],
        };
      },
    };

    const engine = new OfflineFirstSyncEngine({
      db: testDb,
      getTransport: () => transport,
      isOnline: () => true,
      getGasUrl: () => "https://script.google.com/macros/s/AKfycbTestScript/exec",
      mirrorCreateServicoToSheets: async (payload) => {
        mirrorCalls += 1;
        if (failMirror) {
          throw new Error("Sheets indisponível");
        }
        return {
          id: "sheet-900",
          rowNumber: 900,
          colunaI: "G",
          colunaJ: "2",
          seloConcatenado: "G2",
          chaveConcatenada: "Alto da bica|2|G2",
          colM: { coluna: "M", titulo: "Tipo", valor: payload.tipo_servico, valorFormatado: payload.tipo_servico },
          colO: { coluna: "O", titulo: "Serviço", valor: payload.servico, valorFormatado: payload.servico },
          colP: { coluna: "P", titulo: "Qtd", valor: payload.quantidade || "0", valorFormatado: payload.quantidade || "0" },
          colQ: { coluna: "Q", titulo: "Total", valor: payload.total || "0", valorFormatado: payload.total || "0" },
          adicao: payload.adicao,
          adicaoTitulo: "Adição",
          supressao: payload.supressao,
          supressaoTitulo: "Supressão",
          dataRegistro: "22/12/2026",
          logRegistro: "ok",
        };
      },
    });

    await createLocalServicoSeloAndEnqueue(testDb, engine, {
      localizacao: "Alto da bica",
      poligonal: "2",
      numero_selo: "G2",
      proprietario: "Carlos José da Silva",
      tipo_servico: "SERVIÇO EXTRA",
      servico: "REPARO DE CALHA",
      quantidade: "1",
      total: "100",
      adicao: 1,
      supressao: 0,
      responsavel: "Ricardo",
    });

    const firstStatus = await engine.syncNow({ skipPull: true });
    expect(applyOpCalls).toBe(1);
    expect(mirrorCalls).toBe(1);
    expect(firstStatus.errorCount).toBe(1);
    expect(firstStatus.sheetsMirrorWarning).toContain("Sheets indisponível");

    const queuedAfterFail = await engine.listOutbox();
    expect(queuedAfterFail).toHaveLength(1);
    expect(queuedAfterFail[0].supabase_applied).toBe(true);
    expect(queuedAfterFail[0].status).toBe("erro");

    // Na segunda tentativa, Supabase NÃO deve ser chamado de novo; apenas o espelho Sheets roda
    failMirror = false;
    const secondStatus = await engine.syncNow({ skipPull: true, forceRetryAll: true });
    expect(applyOpCalls).toBe(1);
    expect(mirrorCalls).toBe(2);
    expect(secondStatus.errorCount).toBe(0);
    expect(secondStatus.pendingCount).toBe(0);
    expect(secondStatus.sheetsMirrorWarning).toBeNull();
    expect(await engine.listOutbox()).toHaveLength(0);

    await testDb.delete();
  });

  it("keeps outbox item queued with gas_url_invalid when Google Sheets /exec URL is missing or invalid", async () => {
    const testDb = createChecklistDb(`fin_sync_url_${generateUuid()}`);
    let applyOpCalls = 0;

    const transport: SyncTransport = {
      async applyOperation(params) {
        applyOpCalls += 1;
        return {
          ok: true,
          status: "applied",
          deduplicated: false,
          entity_type: "servico_selo",
          entity_id: String(params.payload.id),
          version: 1,
          servico_selo: {
            id: String(params.payload.id),
            legacy_row_number: 0,
            localizacao_tratada: String(params.payload.localizacao),
            poligonal_tratada: String(params.payload.poligonal),
            selo_concatenado: String(params.payload.numero_selo),
            proprietario: String(params.payload.proprietario),
            col_m_valor: String(params.payload.tipo_servico),
            col_o_valor: String(params.payload.servico),
            col_p_valor: String(params.payload.quantidade),
            col_q_valor: String(params.payload.total),
            adicao: Number(params.payload.adicao),
            supressao: Number(params.payload.supressao),
            version: 1,
          },
        };
      },
      async pullAll() {
        return {
          areas: [],
          poligonais: [],
          selos: [],
          visitorias: [],
          servicos_selos: [],
        };
      },
    };

    const engine = new OfflineFirstSyncEngine({
      db: testDb,
      getTransport: () => transport,
      isOnline: () => true,
      getGasUrl: () => "https://exemplo-invalido.com/nao-exec",
    });

    await createLocalServicoSeloAndEnqueue(testDb, engine, {
      localizacao: "Alto da bica",
      poligonal: "2",
      numero_selo: "G2",
      proprietario: "Carlos José da Silva",
      tipo_servico: "SERVIÇO EXTRA",
      servico: "LIMPEZA",
      quantidade: "1",
      total: "50",
      adicao: 1,
      supressao: 0,
      responsavel: "Ricardo",
    });

    const status = await engine.syncNow({ skipPull: true });
    expect(applyOpCalls).toBe(1);
    expect(status.errorCount).toBe(1);
    const outbox = await engine.listOutbox();
    expect(outbox).toHaveLength(1);
    expect(outbox[0].supabase_applied).toBe(true);
    expect(outbox[0].error_code).toBe("gas_url_invalid");

    await testDb.delete();
  });
});
