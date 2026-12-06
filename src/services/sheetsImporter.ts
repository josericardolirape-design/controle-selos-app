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

/**
 * Lê SOMENTE por GET o Google Apps Script (mantendo a planilha original intacta como backup)
 * e importa áreas, poligonais, selos, visitorias (quando disponíveis) e serviços selos para o Supabase PostgreSQL e Dexie.js.
 */
export async function importFromGoogleSheetsBackup(params: {
  supabase: SupabaseClient;
  gasUrl?: string;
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

  // 3. Upsert Selos preservando legacy_id e datas originais
  const allSelos = Array.from(allSelosMap.values());
  params.onProgress?.({
    stage: "Importando Selos",
    detail: `${allSelos.length} selos encontrados (em andamento e finalizados)`,
  });

  let selosImported = 0;
  const importedSelos: SeloItem[] = [];
  for (const selo of allSelos) {
    const areaId = areaIdByNorm.get(normalizeArea(selo.localizacao)) ?? null;
    if (!selo.data_inicio) continue;

    const existingQuery = selo.id
      ? await params.supabase
          .from("selos")
          .select("id")
          .eq("legacy_id", selo.id)
          .maybeSingle()
      : { data: null };

    const rowPayload = {
      legacy_id: selo.id || null,
      area_id: areaId,
      numero_selo: String(selo.numero_selo).trim(),
      localizacao: String(selo.localizacao).trim(),
      poligonal: String(selo.poligonal).trim(),
      data_inicio: selo.data_inicio,
      data_fim: selo.data_fim || null,
      status: selo.status === "finalizado" ? "finalizado" : "em_andamento",
      pendencia: selo.pendencia || "",
    };

    const { data, error } = existingQuery.data
      ? await params.supabase
          .from("selos")
          .update(rowPayload)
          .eq("id", existingQuery.data.id)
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

  // 5. Importa registros da aba serviços selos por localização
  let servicosSelosImported = 0;
  const importedServicos: ServicoSeloItem[] = [];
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
