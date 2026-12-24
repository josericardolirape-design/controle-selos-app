import type { SupabaseClient } from "@supabase/supabase-js";
import { db } from "../db/dexieDb";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";
import { mapServerServicoSeloRow } from "./syncEngine";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import { computeSelosOrcamentoResumo } from "../utils/executiveAnalytics";
import { buildSelosFinancialSummaries } from "../utils/servicosFinancials";
import { getItemValorFinal } from "../utils/servicosGroup";

function key(local: string, poly: string, selo: string): string {
  return `${normalizeArea(local)}::${extractPolyCore(poly) || normalizeText(poly)}::${normalizeSeal(selo)}`;
}
export interface ChecklistReviewRow {
  key: string;
  localizacao: string;
  poligonal: string;
  numeroSelo: string;
  selos: SeloItem[];
  checklistValor: number | null;
  servicosValor: number | null;
  planilhaValor: number | null;
  problemas: string[];
  proposta: string;
}
export interface ChecklistReviewResult {
  source: "supabase" | "local";
  rows: ChecklistReviewRow[];
  totalSelos: number;
  totalServicos: number;
  generatedAt: string;
}

// A report only: never writes records, enqueues operations, or infers completion from upload.
export function buildChecklistReview(params: {
  selos: SeloItem[]; servicos: ServicoSeloItem[]; areas: AreaItem[];
  source?: "supabase" | "local";
}): ChecklistReviewResult {
  const selos = params.selos.filter((s) => !s.deleted_at);
  const groups = new Map<string, ChecklistReviewRow>();
  const ensure = (localizacao: string, poligonal: string, numeroSelo: string) => {
    const k = key(localizacao, poligonal, numeroSelo);
    let row = groups.get(k);
    if (!row) {
      row = { key: k, localizacao, poligonal, numeroSelo, selos: [], checklistValor: null,
        servicosValor: null, planilhaValor: null, problemas: [], proposta: "Somente revisar; nenhuma alteração autorizada." };
      groups.set(k, row);
    }
    return row;
  };
  for (const selo of selos) ensure(selo.localizacao, selo.poligonal, selo.numero_selo).selos.push(selo);
  const raw = computeSelosOrcamentoResumo({ ...params, selos }).todosAuditados;
  const calculated = buildSelosFinancialSummaries({ servicos: params.servicos, areas: params.areas, selosReferencia: selos });
  const officialTotalsBySeal = new Map(raw.map((item) => [key(item.localizacao, item.poligonal, item.numeroSelo), item.valorFinalTotal]));
  for (const item of raw) ensure(item.localizacao, item.poligonal, item.numeroSelo).checklistValor = item.valorFinalTotal;
  for (const item of calculated) {
    const row = ensure(item.localizacao, item.poligonal, item.numeroSelo);
    row.servicosValor = officialTotalsBySeal.get(row.key) ?? item.valorColWTotal;
    // A partial sum is not an authoritative total. Pending/app-added rows need review.
    const complete = item.itens.length > 0 && item.itens.every(({ item: service }) =>
      !service._pending && !service._conflict && service.proprietarioColuna !== "APP" &&
      getItemValorFinal(service) !== null);
    row.planilhaValor = complete ? item.valorColWTotal : null;
  }
  for (const row of groups.values()) {
    if (row.selos.length > 1) row.problemas.push("Mais de um registro para o mesmo local, poligonal e selo");
    if (row.selos.some((s) => s.status === "em_andamento" && Boolean(s.data_fim)))
      row.problemas.push("Em andamento com data de finalização preenchida");
    if (row.selos.some((s) => s.status === "em_andamento" && !s.data_inicio))
      row.problemas.push("Em andamento sem data de início");
    if (row.checklistValor !== null && row.servicosValor !== null &&
        Math.abs(Math.round(row.checklistValor * 100) - Math.round(row.servicosValor * 100)) >= 1) {
      row.problemas.push("Valor do Checklist diferente do cálculo de Serviços");
      row.proposta = row.planilhaValor === null
        ? "Conferir a planilha original: valor completo indisponível. Não alterar dados."
        : "Usar o valor da planilha após sua conferência; não alterar datas, status nem registros finalizados.";
    }
    if (row.selos.some((s) => s.status === "em_andamento"))
      row.problemas.push("Conferir andamento com histórico de campo; upload não comprova início");
  }
  const rows = [...groups.values()].sort((a, b) => {
    const priority = Number(normalizeArea(b.localizacao).includes("alto da bica")) - Number(normalizeArea(a.localizacao).includes("alto da bica"));
    return priority || a.localizacao.localeCompare(b.localizacao, "pt-BR") || a.numeroSelo.localeCompare(b.numeroSelo, "pt-BR", { numeric: true });
  });
  return { source: params.source || "local", rows, totalSelos: selos.length,
    totalServicos: params.servicos.length, generatedAt: new Date().toISOString() };
}

export async function loadChecklistReview(supabase: SupabaseClient | null): Promise<ChecklistReviewResult> {
  if (!supabase) {
    const [selos, servicos, areas] = await Promise.all([db.selos.toArray(), db.servicos_selos.toArray(), db.areas.toArray()]);
    return buildChecklistReview({ selos, servicos, areas });
  }
  const read = async (table: string): Promise<Record<string, unknown>[]> => {
    const rows: Record<string, unknown>[] = [];
    for (let offset = 0; ; offset += 1000) {
      const { data, error } = await supabase.from(table).select("*").order("id").range(offset, offset + 999);
      if (error) throw new Error(`Não foi possível consultar ${table}: ${error.message}`);
      rows.push(...(data || []));
      if (!data || data.length < 1000) return rows;
    }
  };
  const [rawSelos, rawServicos, rawAreas] = await Promise.all([read("selos"), read("servicos_selos"), read("areas")]);
  const selos: SeloItem[] = rawSelos.map((s) => ({ id: String(s.id), numero_selo: String(s.numero_selo || ""),
    area_id: s.area_id ? String(s.area_id) : null, localizacao: String(s.localizacao || ""), poligonal: String(s.poligonal || ""),
    data_inicio: String(s.data_inicio || ""), data_fim: s.data_fim ? String(s.data_fim) : null,
    status: s.status === "finalizado" ? "finalizado" : "em_andamento", pendencia: String(s.pendencia || ""),
    deleted_at: s.deleted_at ? String(s.deleted_at) : null, created_at: String(s.created_at || ""),
    laudo_pdf_url: s.laudo_pdf_url ? String(s.laudo_pdf_url) : null }));
  const areas: AreaItem[] = rawAreas.map((a) => ({ id: String(a.id), nome: String(a.nome || ""), construtora: String(a.construtora || "") }));
  return buildChecklistReview({ selos, servicos: rawServicos.filter((s) => !s.deleted_at).map(mapServerServicoSeloRow), areas, source: "supabase" });
}
