import type { SupabaseClient } from "@supabase/supabase-js";
import { db, toAreaRecord, toPoligonalRecord, toSeloRecord, toServicoSeloRecord, toVistoriaRecord } from "../db/dexieDb";
import {
  DEFAULT_GAS_URL,
  gasGet,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
  searchServicosSelos,
} from "./checklistClient";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import type { AreaItem, ParRecente, SeloItem, ServicoSeloItem, VistoriaItem } from "../types/checklist";

export interface SheetsMigrationSummary {
  areasImported: number;
  poligonaisImported: number;
  selosImported: number;
  visitoriasImported: number;
  servicosSelosImported: number;
  warnings: string[];
}

export interface SheetsMigrationProgress {
  stage: string;
  detail: string;
}

export interface ExistingServerSeloShape {
  id: string;
  legacy_id: string | null;
  area_id: string | null;
  numero_selo: string;
  localizacao: string;
  poligonal: string;
  data_inicio: string;
  data_fim: string | null;
  status: string;
  pendencia: string;
  version?: number;
  updated_at?: string;
}

export function mergeOfficialSheetSeloWithServer(
  selo: SeloItem,
  matchedExisting: ExistingServerSeloShape | undefined,
  areaId: string | null,
): {
  rowPayload: {
    legacy_id: string | null;
    area_id: string | null;
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
    data_fim: string | null;
    status: "em_andamento" | "finalizado";
    pendencia: string;
  };
  unchanged: boolean;
} {
  const sheetStatus: "em_andamento" | "finalizado" =
    selo.status === "finalizado" ? "finalizado" : "em_andamento";
  const sheetDataFim = selo.data_fim || null;
  const sheetPendencia = String(selo.pendencia || "");

  if (!matchedExisting) {
    return {
      rowPayload: {
        legacy_id: selo.id || null,
        area_id: areaId,
        numero_selo: String(selo.numero_selo).trim(),
        localizacao: String(selo.localizacao).trim(),
        poligonal: String(selo.poligonal).trim(),
        data_inicio: selo.data_inicio,
        data_fim: sheetDataFim,
        status: sheetStatus,
        pendencia: sheetPendencia,
      },
      unchanged: false,
    };
  }

  // Regra de autoridade: Aplicativo + Supabase prevalecem sobre a planilha Google.
  // Nunca reverte um selo finalizado em campo para "em_andamento", nunca apaga pendência de campo
  // e nunca sobrescreve data_inicio já registrada no app.
  const existingFinalized =
    matchedExisting.status === "finalizado" || Boolean(matchedExisting.data_fim);
  const resolvedStatus: "em_andamento" | "finalizado" = existingFinalized
    ? "finalizado"
    : sheetStatus === "finalizado" && sheetDataFim
      ? "finalizado"
      : "em_andamento";
  const resolvedDataFim = existingFinalized
    ? matchedExisting.data_fim || sheetDataFim
    : resolvedStatus === "finalizado"
      ? sheetDataFim
      : null;
  const existingPendencia = String(matchedExisting.pendencia || "");
  const resolvedPendencia = existingPendencia.trim() ? existingPendencia : sheetPendencia;
  const resolvedDataInicio = matchedExisting.data_inicio || selo.data_inicio;
  const resolvedLegacyId = matchedExisting.legacy_id || selo.id || null;
  const resolvedAreaId = matchedExisting.area_id || areaId;

  const rowPayload = {
    legacy_id: resolvedLegacyId,
    area_id: resolvedAreaId,
    numero_selo: String(matchedExisting.numero_selo || selo.numero_selo).trim(),
    localizacao: String(matchedExisting.localizacao || selo.localizacao).trim(),
    poligonal: String(matchedExisting.poligonal || selo.poligonal).trim(),
    data_inicio: resolvedDataInicio,
    data_fim: resolvedDataFim,
    status: resolvedStatus,
    pendencia: resolvedPendencia,
  };

  const unchanged =
    matchedExisting.data_inicio === rowPayload.data_inicio &&
    (matchedExisting.data_fim || null) === rowPayload.data_fim &&
    matchedExisting.status === rowPayload.status &&
    (matchedExisting.pendencia || "") === rowPayload.pendencia &&
    (matchedExisting.legacy_id || null) === rowPayload.legacy_id &&
    (matchedExisting.area_id || null) === rowPayload.area_id;

  return { rowPayload, unchanged };
}

/**
 * Lê SOMENTE por GET o Google Apps Script (mantendo a planilha original intacta como backup)
 * e importa áreas, poligonais, selos, visitorias (quando disponíveis) e serviços selos para o Supabase PostgreSQL e Dexie.js.
 */
export async function importFromGoogleSheetsBackup(params: {
  supabase: SupabaseClient;
  gasUrl?: string;
  skipServicosSelos?: boolean;
  onProgress?: (progress: SheetsMigrationProgress) => void;
}): Promise<SheetsMigrationSummary> {
  const effectiveUrl = (params.gasUrl || DEFAULT_GAS_URL).trim();
  const warnings: string[] = [];

  params.onProgress?.({
    stage: "Lendo Google Planilhas (somente leitura)",
    detail: "Buscando áreas, poligonais e selos...",
  });

  const boot = await gasGet<{
    ok: true;
    areas: AreaItem[];
    poligonaisPorArea: Record<string, string[]>;
    poligonaisDetalhadas?: Array<{
      localizacao: string;
      poligonal: string;
      qtd_selos_previstos?: number | null;
    }>;
    pares?: ParRecente[];
    selosEmAndamento: SeloItem[];
    selosTodos?: SeloItem[];
  }>("/api/bootstrap", {}, effectiveUrl);

  const areas = Array.isArray(boot.areas) ? boot.areas : [];
  const allSelosMap = new Map<string, SeloItem>();
  for (const s of boot.selosTodos || boot.selosEmAndamento || []) {
    const key = `${normalizeArea(s.localizacao)}::${normalizeText(s.poligonal)}::${normalizeSeal(
      s.numero_selo,
    )}::${s.status}`;
    allSelosMap.set(key, s);
  }

  // 1. Upsert Áreas preservando legacy_id
  params.onProgress?.({
    stage: "Importando Localizações",
    detail: `${areas.length} localizações encontradas`,
  });

  const areaIdByNorm = new Map<string, string>();
  const importedAreas: AreaItem[] = [];

  for (const area of areas) {
    const { data, error } = await params.supabase
      .from("areas")
      .upsert(
        {
          legacy_id: area.id || null,
          nome: area.nome.trim(),
          construtora: area.construtora?.trim() || "Sem construtora",
        },
        { onConflict: "nome_normalizado" },
      )
      .select("id, legacy_id, nome, construtora, version, updated_at")
      .single();

    if (error) {
      warnings.push(`Área "${area.nome}": ${error.message}`);
      continue;
    }
    if (data) {
      areaIdByNorm.set(normalizeArea(data.nome), String(data.id));
      importedAreas.push({
        id: String(data.id),
        legacy_id: data.legacy_id ? String(data.legacy_id) : null,
        nome: String(data.nome),
        construtora: String(data.construtora),
        version: Number(data.version ?? 1),
        updated_at: String(data.updated_at || ""),
      });
    }
  }

  // 2. Upsert Poligonais vinculadas ao area_id
  const previstosLookup = new Map<string, number | null>();
  for (const item of boot.poligonaisDetalhadas || []) {
    const aKey = normalizeArea(item.localizacao || "");
    const pKey = normalizeText(item.poligonal || "");
    if (!aKey || !pKey) continue;
    const num =
      item.qtd_selos_previstos !== null &&
      item.qtd_selos_previstos !== undefined &&
      Number.isFinite(Number(item.qtd_selos_previstos))
        ? Math.max(0, Math.round(Number(item.qtd_selos_previstos)))
        : null;
    previstosLookup.set(`${aKey}::${pKey}`, num);
  }

  let poligonaisImported = 0;
  const polyRowsToCache = [];
  for (const [areaKey, polyList] of Object.entries(boot.poligonaisPorArea || {})) {
    const areaId = areaIdByNorm.get(areaKey);
    const matchedArea = importedAreas.find((a) => normalizeArea(a.nome) === areaKey);
    if (!areaId || !matchedArea || !Array.isArray(polyList)) continue;

    for (const polyName of polyList) {
      const cleanPoly = String(polyName || "").trim();
      if (!cleanPoly) continue;
      const previstos = previstosLookup.get(`${areaKey}::${normalizeText(cleanPoly)}`) ?? null;
      const upsertRow: Record<string, unknown> = {
        area_id: areaId,
        localizacao: matchedArea.nome,
        poligonal: cleanPoly,
      };
      if (previstos !== null) {
        upsertRow.qtd_selos_previstos = previstos;
      }

      let { data, error } = await params.supabase
        .from("poligonais")
        .upsert(upsertRow, { onConflict: "area_id,poligonal_normalizada" })
        .select("id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at")
        .single();

      if (error && /qtd_selos_previstos/i.test(error.message)) {
        const retry = await params.supabase
          .from("poligonais")
          .upsert(
            {
              area_id: areaId,
              localizacao: matchedArea.nome,
              poligonal: cleanPoly,
            },
            { onConflict: "area_id,poligonal_normalizada" },
          )
          .select("id, area_id, localizacao, poligonal, version, updated_at")
          .single();
        data = retry.data ? { ...retry.data, qtd_selos_previstos: null } : null;
        error = retry.error;
      }

      if (error) {
        warnings.push(`Poligonal "${cleanPoly}" (${matchedArea.nome}): ${error.message}`);
      } else if (data) {
        poligonaisImported += 1;
        polyRowsToCache.push({
          id: String(data.id),
          area_id: String(data.area_id),
          localizacao: String(data.localizacao),
          poligonal: String(data.poligonal),
          qtd_selos_previstos:
            data.qtd_selos_previstos !== null && data.qtd_selos_previstos !== undefined
              ? Number(data.qtd_selos_previstos)
              : null,
          version: Number(data.version ?? 1),
          updated_at: String(data.updated_at || ""),
        });
      }
    }
  }

  // 3. Reconcilia Selos (App + Supabase têm autoridade sobre finalizações, datas e pendências; planilha só insere novos ou complementa conclusões faltantes)
  const allSelos = Array.from(allSelosMap.values());
  params.onProgress?.({
    stage: "Reconciliando Selos com a Planilha Oficial",
    detail: `${allSelos.length} selos encontrados (preservando dados de campo do App/Supabase)`,
  });

  // Carrega todos os selos ativos atuais do Supabase de uma só vez para evitar duplicidades e preservar dados de campo
  const existingSupabaseSelos: ExistingServerSeloShape[] = [];
  {
    const pageSize = 1000;
    let from = 0;
    while (true) {
      const { data: sPage, error: sErr } = await params.supabase
        .from("selos")
        .select("id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, version, updated_at")
        .is("deleted_at", null)
        .range(from, from + pageSize - 1);
      if (sErr) {
        warnings.push(`Leitura de selos existentes: ${sErr.message}`);
        break;
      }
      if (!sPage || sPage.length === 0) break;
      existingSupabaseSelos.push(...(sPage as ExistingServerSeloShape[]));
      if (sPage.length < pageSize) break;
      from += pageSize;
    }
  }

  const existingByLegacyId = new Map<string, ExistingServerSeloShape>();
  const existingByComposite = new Map<string, ExistingServerSeloShape[]>();
  for (const ex of existingSupabaseSelos) {
    if (ex.legacy_id) existingByLegacyId.set(String(ex.legacy_id), ex);
    const polyCore = extractPolyCore(ex.poligonal) || normalizeText(ex.poligonal);
    const compKey = `${normalizeArea(ex.localizacao)}::${polyCore}::${normalizeSeal(ex.numero_selo)}`;
    const list = existingByComposite.get(compKey) || [];
    list.push(ex);
    existingByComposite.set(compKey, list);
  }

  let selosImported = 0;
  const importedSelos: SeloItem[] = [];
  const consumedExistingIds = new Set<string>();

  for (const selo of allSelos) {
    const areaId = areaIdByNorm.get(normalizeArea(selo.localizacao)) ?? null;
    if (!selo.data_inicio) continue;

    const polyCore = extractPolyCore(selo.poligonal) || normalizeText(selo.poligonal);
    const compKey = `${normalizeArea(selo.localizacao)}::${polyCore}::${normalizeSeal(selo.numero_selo)}`;

    let matchedExisting = selo.id ? existingByLegacyId.get(selo.id) : undefined;
    if (!matchedExisting) {
      const candidates = (existingByComposite.get(compKey) || []).filter(
        (c) => !consumedExistingIds.has(c.id),
      );
      if (candidates.length === 1) {
        matchedExisting = candidates[0];
      } else if (candidates.length > 1) {
        const wantedStatus = selo.status === "finalizado" ? "finalizado" : "em_andamento";
        matchedExisting =
          candidates.find((c) => c.status === wantedStatus) ||
          candidates.find((c) => c.data_inicio === selo.data_inicio) ||
          candidates[0];
      }
    }

    if (matchedExisting) {
      consumedExistingIds.add(matchedExisting.id);
    }

    const { rowPayload, unchanged } = mergeOfficialSheetSeloWithServer(selo, matchedExisting, areaId);

    // Se já existe e está preservado/idêntico no servidor, evita UPDATE desnecessário e bump de versão
    if (matchedExisting && unchanged) {
      selosImported += 1;
      importedSelos.push({
        id: String(matchedExisting.id),
        legacy_id: matchedExisting.legacy_id,
        area_id: matchedExisting.area_id,
        numero_selo: String(matchedExisting.numero_selo),
        localizacao: String(matchedExisting.localizacao),
        poligonal: String(matchedExisting.poligonal),
        data_inicio: String(matchedExisting.data_inicio),
        data_fim: matchedExisting.data_fim ? String(matchedExisting.data_fim) : null,
        status: matchedExisting.status === "finalizado" ? "finalizado" : "em_andamento",
        pendencia: String(matchedExisting.pendencia || ""),
        version: Number(matchedExisting.version ?? 1),
        updated_at: String(matchedExisting.updated_at || ""),
      });
      continue;
    }

    const { data, error } = matchedExisting
      ? await params.supabase
          .from("selos")
          .update(rowPayload)
          .eq("id", matchedExisting.id)
          .select("*")
          .single()
      : await params.supabase.from("selos").insert(rowPayload).select("*").single();

    if (error) {
      if (!error.message.toLowerCase().includes("duplicate")) {
        warnings.push(`Selo "${selo.numero_selo}" (${selo.localizacao}): ${error.message}`);
      }
    } else if (data) {
      selosImported += 1;
      importedSelos.push({
        id: String(data.id),
        legacy_id: data.legacy_id ? String(data.legacy_id) : null,
        area_id: data.area_id ? String(data.area_id) : null,
        numero_selo: String(data.numero_selo),
        localizacao: String(data.localizacao),
        poligonal: String(data.poligonal),
        data_inicio: String(data.data_inicio),
        data_fim: data.data_fim ? String(data.data_fim) : null,
        status: data.status === "finalizado" ? "finalizado" : "em_andamento",
        pendencia: String(data.pendencia || ""),
        laudo_pdf_url: data.laudo_pdf_url ? String(data.laudo_pdf_url) : null,
        version: Number(data.version ?? 1),
        updated_at: String(data.updated_at || ""),
      });
    }
  }

  // 4. Importa Visitorias (se o Apps Script estiver com GET /api/visitorias)
  let visitoriasImported = 0;
  const importedVisitorias: VistoriaItem[] = [];
  params.onProgress?.({
    stage: "Verificando histórico de Visitorias",
    detail: "Consultando aba Visitorias no Google Apps Script...",
  });
  try {
    const vistRes = await gasGet<{ ok: true; visitorias: VistoriaItem[] }>(
      "/api/visitorias",
      {},
      effectiveUrl,
    );
    const vistList = Array.isArray(vistRes.visitorias) ? vistRes.visitorias : [];
    for (const v of vistList) {
      const areaId = areaIdByNorm.get(normalizeArea(v.localizacao)) ?? null;
      const { data, error } = await params.supabase
        .from("visitorias")
        .upsert(
          {
            legacy_id: v.id || null,
            area_id: areaId,
            localizacao: v.localizacao,
            poligonal: v.poligonal,
            efetivo: Number(v.efetivo),
            data_visitoria: v.data_visitoria,
          },
          { onConflict: "legacy_id" },
        )
        .select("*")
        .single();
      if (!error && data) {
        visitoriasImported += 1;
        importedVisitorias.push({
          id: String(data.id),
          legacy_id: data.legacy_id ? String(data.legacy_id) : null,
          area_id: data.area_id ? String(data.area_id) : null,
          localizacao: String(data.localizacao),
          poligonal: String(data.poligonal),
          efetivo: Number(data.efetivo),
          data_visitoria: String(data.data_visitoria),
          version: Number(data.version ?? 1),
          updated_at: String(data.updated_at || ""),
        });
      }
    }
  } catch {
    warnings.push(
      "A URL atual do Apps Script ainda não expõe GET /api/visitorias; novas vistorias já serão gravadas diretamente no Supabase.",
    );
  }

  // 5. Importa registros da aba serviços selos por localização (quando não estiver em modo rápido)
  let servicosSelosImported = 0;
  const importedServicos: ServicoSeloItem[] = [];
  if (!params.skipServicosSelos) {
    const distinctLocs = Array.from(
      new Set(importedAreas.map((a) => a.nome).filter(Boolean)),
    );
    const seenRowNumbers = new Set<number>();

    for (let i = 0; i < distinctLocs.length; i += 1) {
      const loc = distinctLocs[i];
      params.onProgress?.({
        stage: "Importando Serviços Selos",
        detail: `Localização ${i + 1} de ${distinctLocs.length}: ${loc}`,
      });

      try {
        const ssRes = await searchServicosSelos(
          { localizacao: loc, poligonal: "", selo: "", apenasCruzados: false },
          effectiveUrl,
        );
        for (const item of ssRes.itens || []) {
          if (seenRowNumbers.has(item.rowNumber)) continue;
          seenRowNumbers.add(item.rowNumber);

          const matchedSelo = importedSelos.find(
            (s) =>
              normalizeArea(s.localizacao) === normalizeArea(item.localizacaoTratada || "") &&
              normalizeText(s.poligonal) === normalizeText(item.poligonalTratada || "") &&
              normalizeSeal(s.numero_selo) ===
                normalizeSeal(item.seloConcatenado || `${item.colunaI}${item.colunaJ}`),
          );

          const parsedValorFinal =
            typeof item.valorFinal === "number" && Number.isFinite(item.valorFinal)
              ? item.valorFinal
              : parseMoneyValue(item.colW?.valor ?? item.colW?.valorFormatado);

          const baseServicoPayload = {
            legacy_row_number: item.rowNumber,
            selo_id: matchedSelo?.id ?? null,
            chave_concatenada: item.chaveConcatenada || "",
            coluna_g: item.colunaG || "",
            poligonal_tratada: item.poligonalTratada || "",
            localizacao_tratada: item.localizacaoTratada || "",
            proprietario: item.proprietario || "",
            proprietario_coluna: item.proprietarioColuna || "",
            coluna_i: item.colunaI || "",
            coluna_j: item.colunaJ || "",
            selo_concatenado:
              item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`,
            col_m_titulo: item.colM.titulo || "Tipo de serviço",
            col_m_valor: item.colM.valorFormatado || "",
            col_o_titulo: item.colO.titulo || "Serviço",
            col_o_valor: item.colO.valorFormatado || "",
            col_p_titulo: item.colP.titulo || "Qtd",
            col_p_valor: item.colP.valorFormatado || "",
            col_q_titulo: item.colQ.titulo || "Total",
            col_q_valor: item.colQ.valorFormatado || "",
            adicao: item.adicao ?? 0,
            adicao_titulo: item.adicaoTitulo || "Adição",
            supressao: item.supressao ?? 0,
            supressao_titulo: item.supressaoTitulo || "Supressão",
            data_registro: item.dataRegistro || "",
            log_registro: item.logRegistro || "",
          };

          let { data, error } = await params.supabase
            .from("servicos_selos")
            .upsert(
              {
                ...baseServicoPayload,
                col_w_titulo: item.colW?.titulo || "Valor final",
                col_w_valor: item.colW?.valorFormatado || "",
                valor_final: parsedValorFinal,
              },
              { onConflict: "legacy_row_number" },
            )
            .select("*")
            .single();

          if (error && /col_w_|valor_final/i.test(error.message)) {
            const retry = await params.supabase
              .from("servicos_selos")
              .upsert(baseServicoPayload, { onConflict: "legacy_row_number" })
              .select("*")
              .single();
            data = retry.data;
            error = retry.error;
          }

          if (!error && data) {
            servicosSelosImported += 1;
            importedServicos.push({
              ...item,
              id: String(data.id),
              selo_id: data.selo_id ? String(data.selo_id) : null,
              version: Number(data.version ?? 1),
            });
          }
        }
      } catch {
        // ignora caso a aba serviços selos não exista ou não tenha registros nessa localização
      }
    }
  }

  // Atualiza cache local IndexedDB imediatamente após importação
  if (importedAreas.length > 0) {
    await db.areas.bulkPut(importedAreas.map(toAreaRecord));
  }
  if (polyRowsToCache.length > 0) {
    await db.poligonais.bulkPut(polyRowsToCache.map(toPoligonalRecord));
  }
  if (importedSelos.length > 0) {
    await db.selos.bulkPut(importedSelos.map(toSeloRecord));
  }
  if (importedVisitorias.length > 0) {
    await db.visitorias.bulkPut(importedVisitorias.map(toVistoriaRecord));
  }
  if (importedServicos.length > 0) {
    await db.servicos_selos.bulkPut(importedServicos.map(toServicoSeloRecord));
  }

  return {
    areasImported: importedAreas.length,
    poligonaisImported,
    selosImported,
    visitoriasImported,
    servicosSelosImported,
    warnings,
  };
}

export interface SyncColunaWSummary {
  sealsQueried: number;
  skippedAlreadySyncedCount: number;
  totalTargets: number;
  rowsUpdated: number;
  rowsInserted: number;
  needsScriptUpdate: boolean;
  scriptVersion: string | null;
}

export async function syncColunaWFromGoogleSheets(params: {
  gasUrl?: string;
  supabase?: SupabaseClient | null;
  onlyMissing?: boolean;
  onProgress?: (detail: string) => void;
}): Promise<SyncColunaWSummary> {
  const effectiveUrl = (params.gasUrl || DEFAULT_GAS_URL).trim();
  const [allSelos, allServicos] = await Promise.all([
    db.selos.filter((s) => !s.deleted_at).toArray(),
    db.servicos_selos.toArray(),
  ]);

  const selosById = new Map<string, (typeof allSelos)[number]>();
  const targetMap = new Map<
    string,
    { localizacao: string; poligonal: string; selo: string; seloId?: string | null }
  >();
  for (const s of allSelos) {
    if (s.id) selosById.set(s.id, s);
    if (!s.localizacao.trim() || !s.numero_selo.trim()) continue;
    const key = `${s.localizacao_normalizada}::${s.poligonal_normalizada}::${s.numero_selo_normalizado}`;
    if (!targetMap.has(key)) {
      targetMap.set(key, {
        localizacao: s.localizacao,
        poligonal: s.poligonal,
        selo: s.numero_selo,
        seloId: s.id,
      });
    }
  }
  for (const row of allServicos) {
    const seloNum = row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`;
    if (!seloNum.trim()) continue;
    const linkedSelo = row.selo_id ? selosById.get(row.selo_id) : undefined;
    const loc = (row.localizacaoTratada || linkedSelo?.localizacao || "").trim();
    if (!loc) continue;
    const poly = (row.poligonalTratada || linkedSelo?.poligonal || "").trim();
    const key = `${row.localizacao_normalizada || normalizeArea(loc)}::${row.poligonal_normalizada || normalizeText(poly)}::${row.selo_normalizado || normalizeSeal(seloNum)}`;
    if (!targetMap.has(key)) {
      targetMap.set(key, {
        localizacao: loc,
        poligonal: poly,
        selo: seloNum.trim(),
        seloId: row.selo_id || linkedSelo?.id || null,
      });
    }
  }

  const byRowNumber = new Map<number, (typeof allServicos)[number]>();
  const syncedBySeloId = new Set<string>();
  const syncedByCompositeKey = new Set<string>();
  for (const row of allServicos) {
    if (row.rowNumber > 0) {
      byRowNumber.set(row.rowNumber, row);
    }
    const hasValorFinal =
      typeof row.valorFinal === "number" &&
      Number.isFinite(row.valorFinal);
    const hasLoc = Boolean((row.localizacaoTratada || row.colunaG || "").trim());
    if (hasValorFinal && hasLoc) {
      if (row.selo_id) syncedBySeloId.add(row.selo_id);
      const rKey = `${row.localizacao_normalizada}::${row.poligonal_normalizada}::${row.selo_normalizado}`;
      syncedByCompositeKey.add(rKey);
    }
  }

  const allTargets = Array.from(targetMap.values());
  const targets = params.onlyMissing
    ? allTargets.filter((target) => {
        if (target.seloId && syncedBySeloId.has(target.seloId)) return false;
        const tKey = `${normalizeArea(target.localizacao)}::${normalizeText(target.poligonal)}::${normalizeSeal(target.selo)}`;
        return !syncedByCompositeKey.has(tKey);
      })
    : allTargets;
  const skippedAlreadySyncedCount = allTargets.length - targets.length;

  let sealsQueried = 0;
  let rowsUpdated = 0;
  let rowsInserted = 0;
  let needsScriptUpdate = false;
  let scriptVersion: string | null = null;
  const recordsToPut = new Map<string, ReturnType<typeof toServicoSeloRecord>>();

  const batchSize = 4;
  for (let i = 0; i < targets.length; i += batchSize) {
    const batch = targets.slice(i, i + batchSize);
    params.onProgress?.(
      `Consultando Coluna W na planilha (${Math.min(i + batch.length, targets.length)} de ${targets.length} selos)...`,
    );

    const results = await Promise.all(
      batch.map(async (target) => {
        try {
          const res = await searchServicosSelos(
            {
              localizacao: target.localizacao,
              poligonal: target.poligonal,
              selo: target.selo,
              apenasCruzados: false,
            },
            effectiveUrl,
          );
          return { target, res };
        } catch {
          return { target, res: null };
        }
      }),
    );

    for (const { target, res } of results) {
      if (!res) continue;
      sealsQueried += 1;
      if (res.versaoScript && !scriptVersion) {
        scriptVersion = res.versaoScript;
      }
      if ((res.servicosSelosParserVersion ?? 0) < 5) {
        needsScriptUpdate = true;
      }

      for (const gi of res.itens || []) {
        const parsedValorFinal =
          typeof gi.valorFinal === "number" && Number.isFinite(gi.valorFinal)
            ? Math.round(gi.valorFinal * 100) / 100
            : parseMoneyValue(gi.colW?.valor ?? gi.colW?.valorFormatado);
        const hasColW =
          parsedValorFinal !== null ||
          Boolean(gi.colW?.valorFormatado && gi.colW.valorFormatado !== "—");

        if (!hasColW) continue;

        const existing = gi.rowNumber > 0 ? byRowNumber.get(gi.rowNumber) : undefined;
        const resolvedLoc =
          existing?.localizacaoTratada ||
          gi.localizacaoTratada ||
          gi.seloAbaSelos?.localizacao ||
          target.localizacao;
        const resolvedPoly =
          existing?.poligonalTratada ||
          gi.poligonalTratada ||
          gi.seloAbaSelos?.poligonal ||
          target.poligonal;
        const resolvedColunaG =
          existing?.colunaG ||
          gi.colunaG ||
          (resolvedPoly ? `${resolvedPoly} - ${resolvedLoc}` : resolvedLoc);
        const resolvedProprietario = existing?.proprietario || gi.proprietario || "";
        const resolvedProprietarioColuna =
          existing?.proprietarioColuna || gi.proprietarioColuna || "";
        const resolvedSeloConcatenado =
          existing?.seloConcatenado || gi.seloConcatenado || target.selo;
        const resolvedSeloId =
          existing?.selo_id || gi.selo_id || gi.seloAbaSelos?.id || target.seloId || null;

        if (existing) {
          const updated = toServicoSeloRecord({
            ...existing,
            selo_id: resolvedSeloId,
            colunaG: resolvedColunaG,
            localizacaoTratada: resolvedLoc,
            poligonalTratada: resolvedPoly,
            proprietario: resolvedProprietario,
            proprietarioColuna: resolvedProprietarioColuna,
            seloConcatenado: resolvedSeloConcatenado,
            colW: gi.colW || {
              coluna: "W",
              titulo: "Valor final",
              valor: parsedValorFinal ?? "",
              valorFormatado: parsedValorFinal !== null ? String(parsedValorFinal) : "",
            },
            valorFinal: parsedValorFinal,
          });
          recordsToPut.set(updated.id, updated);
          rowsUpdated += 1;
        } else if (gi.rowNumber > 0) {
          const inserted = toServicoSeloRecord({
            ...gi,
            id: gi.id || `ss_row_${gi.rowNumber}`,
            selo_id: resolvedSeloId,
            colunaG: resolvedColunaG,
            localizacaoTratada: resolvedLoc,
            poligonalTratada: resolvedPoly,
            proprietario: resolvedProprietario,
            proprietarioColuna: resolvedProprietarioColuna,
            seloConcatenado: resolvedSeloConcatenado,
            valorFinal: parsedValorFinal,
          });
          recordsToPut.set(inserted.id, inserted);
          rowsInserted += 1;
        }
      }
    }
  }

  const putList = Array.from(recordsToPut.values());
  if (putList.length > 0) {
    await db.servicos_selos.bulkPut(putList);

    // Espelha também no Supabase caso as colunas col_w_* já existam no banco
    if (params.supabase) {
      let supabaseSupportsColW = true;
      for (const rec of putList) {
        if (!supabaseSupportsColW || rec.rowNumber <= 0) break;
        const { error } = await params.supabase
          .from("servicos_selos")
          .update({
            col_w_titulo: rec.colW?.titulo || "Valor final",
            col_w_valor: rec.colW?.valorFormatado || "",
            valor_final: rec.valorFinal ?? null,
          })
          .eq("legacy_row_number", rec.rowNumber);
        if (error && /col_w_|valor_final/i.test(error.message)) {
          supabaseSupportsColW = false;
        }
      }
    }
  }

  return {
    sealsQueried,
    skippedAlreadySyncedCount,
    totalTargets: allTargets.length,
    rowsUpdated,
    rowsInserted,
    needsScriptUpdate,
    scriptVersion,
  };
}

