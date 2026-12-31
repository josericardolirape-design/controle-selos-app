import type { SupabaseClient } from "@supabase/supabase-js";
import { db, toAreaRecord, toPoligonalRecord, toSeloRecord, toServicoSeloRecord, toVistoriaRecord } from "../db/dexieDb";
import {
  DEFAULT_GAS_URL,
  GasApiError,
  gasGet,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
  reconcileSupabaseToGoogleSheets,
  searchServicosSelos,
  type ReconcileSupabasePayload,
  type ReconcileSupabaseResponse,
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

function normalizeSeloCompositeKey(localizacao: string, poligonal: string, numeroSelo: string): string {
  const polyCore = extractPolyCore(poligonal) || normalizeText(poligonal);
  return `${normalizeArea(localizacao)}::${polyCore}::${normalizeSeal(numeroSelo)}`;
}

function matchLocFlexibleSheet(locA: string, locB: string): boolean {
  const a = normalizeArea(locA);
  const b = normalizeArea(locB);
  if (!a || !b) return false;
  if (a === b) return true;
  if (a.length >= 4 && b.includes(a)) return true;
  if (b.length >= 4 && a.includes(b)) return true;
  return false;
}

interface SealSpec {
  loc: string;
  polyCore: string;
  sealNorm: string;
}

function matchesAnyExcelSealSpec(
  loc: string,
  poligonal: string,
  numeroSelo: string,
  specs: SealSpec[],
): boolean {
  const sealNorm = normalizeSeal(numeroSelo);
  if (!sealNorm) return false;
  const polyCore = extractPolyCore(poligonal) || normalizeText(poligonal);
  return specs.some((sp) => {
    if (sp.sealNorm !== sealNorm) return false;
    if (sp.polyCore && polyCore && sp.polyCore !== polyCore) return false;
    return matchLocFlexibleSheet(loc, sp.loc);
  });
}

function isExcelPriorityDbRow(row: {
  legacy_row_number?: number | null;
  proprietario_coluna?: string | null;
  log_registro?: string | null;
  import_hash?: string | null;
}): boolean {
  const legacyRow = Number(row.legacy_row_number ?? 0);
  if (legacyRow > 0) return false;
  const propCol = String(row.proprietario_coluna || "").trim().toUpperCase();
  const log = String(row.log_registro || "");
  if (propCol === "APP" && /servi[cç]o inclu[ií]do no app/i.test(log)) return false;
  return Boolean(row.import_hash) || /importado via excel/i.test(log) || legacyRow === 0;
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

  // Regra estrita de autoridade: se o selo já existe no Supabase, o Supabase prevalece integralmente
  // (status, datas, pendência, localização, poligonal, número). Apenas vinculamos legacy_id/area_id se ainda estiverem vazios.
  const resolvedStatus: "em_andamento" | "finalizado" =
    matchedExisting.status === "finalizado" || Boolean(matchedExisting.data_fim)
      ? "finalizado"
      : "em_andamento";
  const resolvedDataFim =
    resolvedStatus === "finalizado"
      ? matchedExisting.data_fim || sheetDataFim
      : null;
  const resolvedPendencia = String(matchedExisting.pendencia || "");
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
 * e importa apenas registros ausentes no Supabase. Quando houver divergência entre Supabase e Google Sheets,
 * o Supabase e os envios do Excel prevalecem integralmente.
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

  // 1. Áreas: Supabase prevalece. Carrega áreas existentes (ativas e excluídas) para não sobrescrever construtora/nome nem ressuscitar excluídas.
  params.onProgress?.({
    stage: "Verificando Localizações (Supabase prevalece)",
    detail: `${areas.length} localizações encontradas no Google Planilhas`,
  });

  const existingAreasRes = await params.supabase
    .from("areas")
    .select("id, legacy_id, nome, nome_normalizado, construtora, link_localizacao, version, updated_at");
  const existingAreasByNorm = new Map<string, Record<string, unknown>>();
  for (const row of existingAreasRes.data || []) {
    const norm = String(row.nome_normalizado || normalizeArea(String(row.nome || "")));
    if (!norm) continue;
    existingAreasByNorm.set(norm, row as Record<string, unknown>);
  }

  const areaIdByNorm = new Map<string, string>();
  const importedAreas: AreaItem[] = [];

  for (const [norm, ex] of existingAreasByNorm.entries()) {
    areaIdByNorm.set(norm, String(ex.id));
  }

  for (const area of areas) {
    const norm = normalizeArea(area.nome);
    if (!norm) continue;
    const existingArea = existingAreasByNorm.get(norm);
    const sheetConstrutora = area.construtora?.trim() || "Sem construtora";

    if (existingArea) {
      const needsLegacyLink = !existingArea.legacy_id && Boolean(area.id);
      const shouldFillMissingCompany =
        String(existingArea.construtora || "Sem construtora") === "Sem construtora" &&
        sheetConstrutora !== "Sem construtora";

      if (needsLegacyLink || shouldFillMissingCompany) {
        const patch: Record<string, unknown> = {};
        if (needsLegacyLink) patch.legacy_id = area.id;
        if (shouldFillMissingCompany) patch.construtora = sheetConstrutora;
        await params.supabase.from("areas").update(patch).eq("id", String(existingArea.id));
      }

      areaIdByNorm.set(norm, String(existingArea.id));
      importedAreas.push({
        id: String(existingArea.id),
        legacy_id: (existingArea.legacy_id ? String(existingArea.legacy_id) : area.id || null),
        nome: String(existingArea.nome),
        construtora: shouldFillMissingCompany ? sheetConstrutora : String(existingArea.construtora || "Sem construtora"),
        link_localizacao: String(existingArea.link_localizacao || ""),
        version: Number(existingArea.version ?? 1),
        updated_at: String(existingArea.updated_at || ""),
      });
      continue;
    }

    const { data, error } = await params.supabase
      .from("areas")
      .insert({
        legacy_id: area.id || null,
        nome: area.nome.trim(),
        construtora: sheetConstrutora,
      })
      .select("id, legacy_id, nome, construtora, link_localizacao, version, updated_at")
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
        link_localizacao: String(data.link_localizacao || ""),
        version: Number(data.version ?? 1),
        updated_at: String(data.updated_at || ""),
      });
    }
  }

  // 2. Poligonais vinculadas ao area_id (Supabase prevalece quando já existe)
  const existingPolysRes = await params.supabase
    .from("poligonais")
    .select("id, legacy_id, area_id, localizacao, poligonal, poligonal_normalizada, qtd_selos_previstos, version, updated_at");
  const existingPolyByKey = new Map<string, Record<string, unknown>>();
  for (const row of existingPolysRes.data || []) {
    const aId = String(row.area_id || "");
    const pCore = extractPolyCore(String(row.poligonal || "")) || normalizeText(String(row.poligonal || ""));
    const pNorm = normalizeText(String(row.poligonal_normalizada || row.poligonal || ""));
    if (!aId) continue;
    if (pNorm) existingPolyByKey.set(`${aId}::${pNorm}`, row as Record<string, unknown>);
    if (pCore) existingPolyByKey.set(`${aId}::core::${pCore}`, row as Record<string, unknown>);
  }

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
      const pNorm = normalizeText(cleanPoly);
      const pCore = extractPolyCore(cleanPoly) || pNorm;

      const existingPoly =
        existingPolyByKey.get(`${areaId}::${pNorm}`) ||
        existingPolyByKey.get(`${areaId}::core::${pCore}`);
      const previstos = previstosLookup.get(`${areaKey}::${pNorm}`) ?? null;

      if (existingPoly) {
        const shouldFillPrevistos =
          (existingPoly.qtd_selos_previstos === null || existingPoly.qtd_selos_previstos === undefined) &&
          previstos !== null;
        if (shouldFillPrevistos) {
          await params.supabase
            .from("poligonais")
            .update({ qtd_selos_previstos: previstos })
            .eq("id", String(existingPoly.id));
        }
        poligonaisImported += 1;
        polyRowsToCache.push({
          id: String(existingPoly.id),
          area_id: String(existingPoly.area_id),
          localizacao: String(existingPoly.localizacao),
          poligonal: String(existingPoly.poligonal),
          qtd_selos_previstos: shouldFillPrevistos
            ? previstos
            : existingPoly.qtd_selos_previstos !== null && existingPoly.qtd_selos_previstos !== undefined
              ? Number(existingPoly.qtd_selos_previstos)
              : null,
          version: Number(existingPoly.version ?? 1),
          updated_at: String(existingPoly.updated_at || ""),
        });
        continue;
      }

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

  // 3. Reconcilia Selos (Supabase prevalece; nunca ressuscita selos excluídos no Supabase)
  const allSelos = Array.from(allSelosMap.values());
  params.onProgress?.({
    stage: "Reconciliando Selos com a Planilha Oficial",
    detail: `${allSelos.length} selos encontrados (Supabase prevalece em divergências)`,
  });

  const existingSupabaseSelos: ExistingServerSeloShape[] = [];
  const deletedSeloLegacyIds = new Set<string>();
  const deletedSeloCompKeys = new Set<string>();
  {
    const pageSize = 1000;
    let from = 0;
    while (true) {
      const { data: sPage, error: sErr } = await params.supabase
        .from("selos")
        .select("id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, version, updated_at, deleted_at")
        .range(from, from + pageSize - 1);
      if (sErr) {
        warnings.push(`Leitura de selos existentes: ${sErr.message}`);
        break;
      }
      if (!sPage || sPage.length === 0) break;
      for (const row of sPage as Array<ExistingServerSeloShape & { deleted_at?: string | null }>) {
        if (row.deleted_at) {
          if (row.legacy_id) deletedSeloLegacyIds.add(String(row.legacy_id));
          deletedSeloCompKeys.add(normalizeSeloCompositeKey(row.localizacao, row.poligonal, row.numero_selo));
        } else {
          existingSupabaseSelos.push(row);
        }
      }
      if (sPage.length < pageSize) break;
      from += pageSize;
    }
  }

  const existingByLegacyId = new Map<string, ExistingServerSeloShape>();
  const existingByComposite = new Map<string, ExistingServerSeloShape[]>();
  for (const ex of existingSupabaseSelos) {
    if (ex.legacy_id) existingByLegacyId.set(String(ex.legacy_id), ex);
    const compKey = normalizeSeloCompositeKey(ex.localizacao, ex.poligonal, ex.numero_selo);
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

    const compKey = normalizeSeloCompositeKey(selo.localizacao, selo.poligonal, selo.numero_selo);
    if ((selo.id && deletedSeloLegacyIds.has(String(selo.id))) || deletedSeloCompKeys.has(compKey)) {
      continue;
    }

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

  // 4. Importa Visitorias ausentes no Supabase (Supabase prevalece se já existir ou foi excluída)
  let visitoriasImported = 0;
  const importedVisitorias: VistoriaItem[] = [];
  params.onProgress?.({
    stage: "Verificando histórico de Visitorias",
    detail: "Consultando aba Visitorias no Google Apps Script...",
  });
  try {
    const existingVistRes = await params.supabase
      .from("visitorias")
      .select("id, legacy_id, area_id, localizacao, poligonal, efetivo, data_visitoria, version, updated_at, deleted_at");
    const existingVistByLegacy = new Set<string>();
    const existingVistByComp = new Set<string>();
    for (const ev of existingVistRes.data || []) {
      if (ev.legacy_id) existingVistByLegacy.add(String(ev.legacy_id));
      const pCore = extractPolyCore(String(ev.poligonal || "")) || normalizeText(String(ev.poligonal || ""));
      existingVistByComp.add(`${normalizeArea(String(ev.localizacao || ""))}::${pCore}::${String(ev.data_visitoria || "")}`);
    }

    const vistRes = await gasGet<{ ok: true; visitorias: VistoriaItem[] }>(
      "/api/visitorias",
      {},
      effectiveUrl,
    );
    const vistList = Array.isArray(vistRes.visitorias) ? vistRes.visitorias : [];
    for (const v of vistList) {
      const pCore = extractPolyCore(v.poligonal) || normalizeText(v.poligonal);
      const compKey = `${normalizeArea(v.localizacao)}::${pCore}::${v.data_visitoria}`;
      if ((v.id && existingVistByLegacy.has(String(v.id))) || existingVistByComp.has(compKey)) {
        continue;
      }

      const areaId = areaIdByNorm.get(normalizeArea(v.localizacao)) ?? null;
      const { data, error } = await params.supabase
        .from("visitorias")
        .insert({
          legacy_id: v.id || null,
          area_id: areaId,
          localizacao: v.localizacao,
          poligonal: v.poligonal,
          efetivo: Number(v.efetivo),
          data_visitoria: v.data_visitoria,
        })
        .select("*")
        .single();
      if (!error && data) {
        existingVistByComp.add(compKey);
        if (data.legacy_id) existingVistByLegacy.add(String(data.legacy_id));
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

  // 5. Importa serviços selos apenas para selos que NÃO utilizam Excel prioritário
  // e nunca sobrescreve linhas já editadas no App (adição/supressão > 0).
  let servicosSelosImported = 0;
  const importedServicos: ServicoSeloItem[] = [];
  if (!params.skipServicosSelos) {
    const excelManagedSealKeys = new Set<string>();
    const excelManagedSealSpecs: SealSpec[] = [];
    const excelManagedSeloIds = new Set<string>();
    const existingByLegacyRow = new Map<number, { adicao: number; supressao: number; id: string }>();

    {
      const pageSize = 1000;
      let from = 0;
      while (true) {
        const { data: ssPage, error: ssErr } = await params.supabase
          .from("servicos_selos")
          .select("id, selo_id, legacy_row_number, localizacao_tratada, poligonal_tratada, selo_concatenado, coluna_i, coluna_j, proprietario_coluna, log_registro, import_hash, adicao, supressao")
          .range(from, from + pageSize - 1);
        if (ssErr || !ssPage || ssPage.length === 0) break;

        for (const r of ssPage as Array<Record<string, unknown>>) {
          const rowNum = Number(r.legacy_row_number ?? 0);
          if (rowNum > 0) {
            existingByLegacyRow.set(rowNum, {
              id: String(r.id),
              adicao: Number(r.adicao ?? 0),
              supressao: Number(r.supressao ?? 0),
            });
          }
          if (
            isExcelPriorityDbRow({
              legacy_row_number: rowNum,
              proprietario_coluna: String(r.proprietario_coluna || ""),
              log_registro: String(r.log_registro || ""),
              import_hash: r.import_hash ? String(r.import_hash) : null,
            })
          ) {
            if (r.selo_id) excelManagedSeloIds.add(String(r.selo_id));
            const sNum = String(r.selo_concatenado || `${r.coluna_i || ""}${r.coluna_j || ""}`);
            const loc = String(r.localizacao_tratada || "");
            const poly = String(r.poligonal_tratada || "");
            if (loc && sNum) {
              excelManagedSealKeys.add(normalizeSeloCompositeKey(loc, poly, sNum));
              excelManagedSealSpecs.push({
                loc,
                polyCore: extractPolyCore(poly) || normalizeText(poly),
                sealNorm: normalizeSeal(sNum),
              });
            }
          }
        }
        if (ssPage.length < pageSize) break;
        from += pageSize;
      }
    }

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

          const sealNum = item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`;
          const itemLoc = item.localizacaoTratada || loc;
          const itemPoly = item.poligonalTratada || "";
          const itemCompKey = normalizeSeloCompositeKey(itemLoc, itemPoly, sealNum);

          const matchedSelo =
            importedSelos.find(
              (s) => normalizeSeloCompositeKey(s.localizacao, s.poligonal, s.numero_selo) === itemCompKey,
            ) ||
            importedSelos.find((s) => {
              if (normalizeSeal(s.numero_selo) !== normalizeSeal(sealNum)) return false;
              const sPoly = extractPolyCore(s.poligonal) || normalizeText(s.poligonal);
              const iPoly = extractPolyCore(itemPoly) || normalizeText(itemPoly);
              if (sPoly && iPoly && sPoly !== iPoly) return false;
              return matchLocFlexibleSheet(s.localizacao, itemLoc);
            });

          // Excel enviado pelo administrador tem prioridade absoluta sobre a Planilha Google
          if (
            (matchedSelo?.id && excelManagedSeloIds.has(matchedSelo.id)) ||
            excelManagedSealKeys.has(itemCompKey) ||
            matchesAnyExcelSealSpec(itemLoc, itemPoly, sealNum, excelManagedSealSpecs)
          ) {
            continue;
          }

          // Se o item já existe no Supabase com medição de campo (adição/supressão), preserva o Supabase
          const existingLegacy = item.rowNumber > 0 ? existingByLegacyRow.get(item.rowNumber) : undefined;
          if (existingLegacy && (existingLegacy.adicao !== 0 || existingLegacy.supressao !== 0)) {
            continue;
          }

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

  // Selos que já possuem itens importados via Excel (rowNumber === 0 e não é item extra manual do app)
  // mantêm prioridade total do Excel: não consultamos nem misturamos linhas antigas da Planilha Google.
  const excelPrioritySeloIds = new Set<string>();
  const excelPriorityCompKeys = new Set<string>();
  const excelPrioritySpecs: SealSpec[] = [];
  for (const row of allServicos) {
    if (
      isExcelPriorityDbRow({
        legacy_row_number: row.rowNumber,
        proprietario_coluna: row.proprietarioColuna,
        log_registro: row.logRegistro,
      })
    ) {
      if (row.selo_id) excelPrioritySeloIds.add(row.selo_id);
      const seloNum = row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`;
      if (row.localizacaoTratada && seloNum) {
        excelPriorityCompKeys.add(
          normalizeSeloCompositeKey(row.localizacaoTratada, row.poligonalTratada || "", seloNum),
        );
        excelPrioritySpecs.push({
          loc: row.localizacaoTratada,
          polyCore:
            extractPolyCore(row.poligonalTratada || "") || normalizeText(row.poligonalTratada || ""),
          sealNorm: normalizeSeal(seloNum),
        });
      }
    }
  }

  const selosById = new Map<string, (typeof allSelos)[number]>();
  const targetMap = new Map<
    string,
    { localizacao: string; poligonal: string; selo: string; seloId?: string | null }
  >();
  for (const s of allSelos) {
    if (s.id) selosById.set(s.id, s);
    if (!s.localizacao.trim() || !s.numero_selo.trim()) continue;
    const compKey = normalizeSeloCompositeKey(s.localizacao, s.poligonal, s.numero_selo);
    if (
      excelPrioritySeloIds.has(s.id) ||
      excelPriorityCompKeys.has(compKey) ||
      matchesAnyExcelSealSpec(s.localizacao, s.poligonal, s.numero_selo, excelPrioritySpecs)
    ) {
      continue;
    }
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
    const compKey = normalizeSeloCompositeKey(loc, poly, seloNum);
    if (
      (row.selo_id && excelPrioritySeloIds.has(row.selo_id)) ||
      excelPriorityCompKeys.has(compKey) ||
      matchesAnyExcelSealSpec(loc, poly, seloNum, excelPrioritySpecs)
    ) {
      continue;
    }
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

    if (params.supabase) {
      let supabaseSupportsColW = true;
      for (const rec of putList) {
        if (!supabaseSupportsColW) break;

        const payload = {
          col_w_titulo: rec.colW?.titulo || "Valor final",
          col_w_valor: rec.colW?.valorFormatado || "",
          valor_final: rec.valorFinal ?? null,
        };

        // Linhas da planilha: atualiza por legacy_row_number. Linhas de Excel/app: atualiza por id.
        const query = rec.rowNumber > 0
          ? params.supabase.from("servicos_selos").update(payload).eq("legacy_row_number", rec.rowNumber)
          : rec.id
            ? params.supabase.from("servicos_selos").update(payload).eq("id", rec.id)
            : null;

        if (!query) continue;
        const { error } = await query;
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

export function buildSupabaseReconcilePayload(input: {
  areas: Array<Record<string, unknown>>;
  poligonais: Array<Record<string, unknown>>;
  selos: Array<Record<string, unknown>>;
  visitorias: Array<Record<string, unknown>>;
}): ReconcileSupabasePayload {
  const areas: ReconcileSupabasePayload["areas"] = [];
  for (const row of input.areas) {
    if (row.deleted_at) continue;
    const nome = String(row.nome || "").trim();
    if (!nome) continue;
    areas.push({
      id: String(row.id || ""),
      legacy_id: row.legacy_id ? String(row.legacy_id) : null,
      nome,
      construtora: String(row.construtora || "Sem construtora").trim() || "Sem construtora",
    });
  }

  const poligonais: ReconcileSupabasePayload["poligonais"] = [];
  for (const row of input.poligonais) {
    if (row.deleted_at) continue;
    const localizacao = String(row.localizacao || "").trim();
    const poligonal = String(row.poligonal || "").trim();
    if (!localizacao || !poligonal) continue;
    const prevRaw = row.qtd_selos_previstos;
    poligonais.push({
      id: String(row.id || ""),
      legacy_id: row.legacy_id ? String(row.legacy_id) : null,
      localizacao,
      poligonal,
      qtd_selos_previstos:
        prevRaw !== null && prevRaw !== undefined && Number.isFinite(Number(prevRaw))
          ? Math.max(0, Math.round(Number(prevRaw)))
          : null,
    });
  }

  const selos: ReconcileSupabasePayload["selos"] = [];
  const deletedSeloIds: string[] = [];
  const deletedSeloLegacyIds: string[] = [];
  for (const row of input.selos) {
    if (row.deleted_at) {
      if (row.id) deletedSeloIds.push(String(row.id));
      if (row.legacy_id) deletedSeloLegacyIds.push(String(row.legacy_id));
      continue;
    }
    const numero_selo = String(row.numero_selo || "").trim();
    const localizacao = String(row.localizacao || "").trim();
    const poligonal = String(row.poligonal || "").trim();
    const data_inicio = String(row.data_inicio || "").trim();
    if (!numero_selo || !localizacao || !data_inicio) continue;
    const data_fim = row.data_fim ? String(row.data_fim).trim() : null;
    const status: "em_andamento" | "finalizado" =
      data_fim || row.status === "finalizado" ? "finalizado" : "em_andamento";
    selos.push({
      id: String(row.id || ""),
      legacy_id: row.legacy_id ? String(row.legacy_id) : null,
      numero_selo,
      localizacao,
      poligonal,
      data_inicio,
      data_fim,
      status,
      pendencia: String(row.pendencia || "").trim(),
    });
  }

  const visitorias: ReconcileSupabasePayload["visitorias"] = [];
  const deletedVistoriaIds: string[] = [];
  const deletedVistoriaLegacyIds: string[] = [];
  for (const row of input.visitorias) {
    if (row.deleted_at) {
      if (row.id) deletedVistoriaIds.push(String(row.id));
      if (row.legacy_id) deletedVistoriaLegacyIds.push(String(row.legacy_id));
      continue;
    }
    const localizacao = String(row.localizacao || "").trim();
    const poligonal = String(row.poligonal || "").trim();
    const data_visitoria = String(row.data_visitoria || "").trim();
    const efetivo = Number(row.efetivo ?? 0);
    if (!localizacao || !data_visitoria || !Number.isFinite(efetivo) || efetivo < 1) continue;
    visitorias.push({
      id: String(row.id || ""),
      legacy_id: row.legacy_id ? String(row.legacy_id) : null,
      localizacao,
      poligonal,
      efetivo: Math.round(efetivo),
      data_visitoria,
    });
  }

  return {
    areas,
    poligonais,
    selos,
    visitorias,
    deletedSeloIds,
    deletedSeloLegacyIds,
    deletedVistoriaIds,
    deletedVistoriaLegacyIds,
  };
}

async function fetchAllTableRows(
  supabase: SupabaseClient,
  table: "areas" | "poligonais" | "selos" | "visitorias",
  columns: string,
): Promise<Array<Record<string, unknown>>> {
  const rows: Array<Record<string, unknown>> = [];
  const pageSize = 1000;
  let from = 0;
  while (true) {
    const { data, error } = await supabase
      .from(table)
      .select(columns)
      .range(from, from + pageSize - 1);
    if (error) {
      throw new Error(`Erro ao ler ${table} no Supabase: ${error.message}`);
    }
    if (!data || data.length === 0) break;
    rows.push(...(data as unknown as Array<Record<string, unknown>>));
    if (data.length < pageSize) break;
    from += pageSize;
  }
  return rows;
}

/**
 * Envia o estado autoritativo do Supabase para a Planilha Google (/api/reconcile-supabase),
 * corrigindo divergências na aba Selos/Áreas/Poligonais/Visitorias e recriando/atualizando
 * todas as abas "Local - <Localização>" automaticamente.
 */
export async function pushSupabaseAuthorityToGoogleSheets(params: {
  supabase: SupabaseClient;
  gasUrl?: string;
  onProgress?: (detail: string) => void;
  reconcileFn?: (
    payload: ReconcileSupabasePayload,
    gasUrl?: string,
  ) => Promise<ReconcileSupabaseResponse>;
}): Promise<ReconcileSupabaseResponse> {
  const effectiveUrl = (params.gasUrl || DEFAULT_GAS_URL).trim();
  params.onProgress?.("Lendo registros oficiais do Supabase...");

  const [areas, poligonais, selos, visitorias] = await Promise.all([
    fetchAllTableRows(params.supabase, "areas", "id, legacy_id, nome, construtora"),
    fetchAllTableRows(
      params.supabase,
      "poligonais",
      "id, legacy_id, localizacao, poligonal, qtd_selos_previstos",
    ),
    fetchAllTableRows(
      params.supabase,
      "selos",
      "id, legacy_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, deleted_at",
    ),
    fetchAllTableRows(
      params.supabase,
      "visitorias",
      "id, legacy_id, localizacao, poligonal, efetivo, data_visitoria, deleted_at",
    ),
  ]);

  const payload = buildSupabaseReconcilePayload({ areas, poligonais, selos, visitorias });

  params.onProgress?.(
    `Corrigindo Planilha Google com ${payload.selos.length} selos e ${payload.areas.length} localizações (atualizando abas "Local - ...")...`,
  );

  const sendFn = params.reconcileFn || reconcileSupabaseToGoogleSheets;
  let response: ReconcileSupabaseResponse;
  try {
    response = await sendFn(payload, effectiveUrl);
  } catch (err) {
    if (err instanceof GasApiError && err.code === "not_found") {
      throw new Error(
        'O Google Apps Script publicado ainda está em uma versão antiga. Copie o Script Otimizado (v2.11), cole no Apps Script da planilha e publique em Implantar > Gerenciar implantações > Editar > Nova versão.',
      );
    }
    throw err;
  }

  // Vincula os legacy_id retornados pela planilha de volta no Supabase e no cache Dexie
  const mappings = response.legacyMappings;
  if (mappings) {
    params.onProgress?.("Atualizando vínculos legacy_id entre Planilha Google e Supabase...");
    const applyTableMappings = async (
      table: "areas" | "poligonais" | "selos" | "visitorias",
      items: Array<{ supabaseId: string; legacyId: string }> | undefined,
    ) => {
      if (!items || items.length === 0) return;
      for (const m of items) {
        if (!m.supabaseId || !m.legacyId) continue;
        await params.supabase
          .from(table)
          .update({ legacy_id: m.legacyId })
          .eq("id", m.supabaseId)
          .is("legacy_id", null);
        if (table === "selos") {
          await db.selos.update(m.supabaseId, { legacy_id: m.legacyId }).catch(() => undefined);
        } else if (table === "areas") {
          await db.areas.update(m.supabaseId, { legacy_id: m.legacyId }).catch(() => undefined);
        } else if (table === "poligonais") {
          await db.poligonais.update(m.supabaseId, { legacy_id: m.legacyId }).catch(() => undefined);
        } else if (table === "visitorias") {
          await db.visitorias.update(m.supabaseId, { legacy_id: m.legacyId }).catch(() => undefined);
        }
      }
    };

    await applyTableMappings("areas", mappings.areas);
    await applyTableMappings("poligonais", mappings.poligonais);
    await applyTableMappings("selos", mappings.selos);
    await applyTableMappings("visitorias", mappings.visitorias);
  }

  return response;
}


