import type { SupabaseClient } from "@supabase/supabase-js";
import { db, generateUuid, toMoradorCpfRecord } from "../db/dexieDb";
import type { MoradorCpfItem, SeloItem } from "../types/checklist";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import { type ExcelParsedServicoRow, buildExcelSealMatchKey } from "../utils/excelServicosBatch";
import {
  formatCpfDigits,
  isValidCpfDigits,
  normalizeCpfDigitsWithPad,
} from "../utils/pdfFirstPageReader";
import { normalizeArea, normalizeSeal } from "./checklistClient";

export const MORADORES_CPF_SCHEMA_SQL = `CREATE TABLE IF NOT EXISTS public.moradores_cpf (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  selo_id uuid REFERENCES public.selos(id) ON DELETE SET NULL,
  localizacao text NOT NULL,
  localizacao_normalizada text GENERATED ALWAYS AS (public.normalize_area(localizacao)) STORED,
  poligonal text NOT NULL DEFAULT '',
  poligonal_normalizada text GENERATED ALWAYS AS (public.normalize_text(poligonal)) STORED,
  numero_selo text NOT NULL,
  numero_selo_normalizado text GENERATED ALWAYS AS (public.normalize_seal(numero_selo)) STORED,
  proprietario text NOT NULL DEFAULT '',
  cpf text NOT NULL DEFAULT '',
  cpf_digits text NOT NULL DEFAULT '',
  chave_unica text NOT NULL UNIQUE,
  origem text NOT NULL DEFAULT 'excel',
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_digits
  ON public.moradores_cpf (cpf_digits) WHERE cpf_digits <> '';

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_busca
  ON public.moradores_cpf (localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado);

ALTER TABLE public.moradores_cpf ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS moradores_cpf_select_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_select_operator ON public.moradores_cpf
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_insert_admin ON public.moradores_cpf;
CREATE POLICY moradores_cpf_insert_admin ON public.moradores_cpf
  FOR INSERT WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS moradores_cpf_update_admin ON public.moradores_cpf;
CREATE POLICY moradores_cpf_update_admin ON public.moradores_cpf
  FOR UPDATE USING (public.is_admin())
  WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS moradores_cpf_delete_admin ON public.moradores_cpf;
CREATE POLICY moradores_cpf_delete_admin ON public.moradores_cpf
  FOR DELETE USING (public.is_admin());

GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.moradores_cpf TO authenticated;`;

export interface MoradoresCpfSyncResult {
  totalPrepared: number;
  withCpfCount: number;
  localSavedCount: number;
  remoteSavedCount: number;
  missingTable: boolean;
  warning?: string;
}

export interface MoradoresCpfLoadResult {
  items: MoradorCpfItem[];
  origin: "supabase" | "local";
  missingTable: boolean;
}

function matchLocFlexible(locA: string, locB: string): boolean {
  const normA = normalizeArea(locA);
  const normB = normalizeArea(locB);
  if (!normA || !normB) return false;
  if (normA === normB) return true;
  if (normA.length >= 4 && normB.includes(normA)) return true;
  if (normB.length >= 4 && normA.includes(normB)) return true;
  return false;
}

function findBestSeloId(
  row: ExcelParsedServicoRow,
  selos: SeloItem[],
): string | null {
  const targetSelo = normalizeSeal(row.seloConcatenado);
  if (!targetSelo) return null;
  const targetPolyCore = extractPolyCore(row.poligonalTratada || "");

  const exact = selos.find((s) => {
    if (s.deleted_at) return false;
    if (normalizeSeal(s.numero_selo) !== targetSelo) return false;
    const seloPolyCore = extractPolyCore(s.poligonal || "");
    if (targetPolyCore && seloPolyCore && targetPolyCore !== seloPolyCore) return false;
    return (
      matchLocFlexible(row.localizacaoTratada, s.localizacao) ||
      (row.nucleo ? matchLocFlexible(row.nucleo, s.localizacao) : false)
    );
  });
  if (exact) return exact.id;

  const withoutPoly = selos.find((s) => {
    if (s.deleted_at) return false;
    if (normalizeSeal(s.numero_selo) !== targetSelo) return false;
    return (
      matchLocFlexible(row.localizacaoTratada, s.localizacao) ||
      (row.nucleo ? matchLocFlexible(row.nucleo, s.localizacao) : false)
    );
  });
  return withoutPoly?.id ?? null;
}

function isMissingMoradoresCpfTableError(errMsg: string, errCode?: string): boolean {
  const code = String(errCode || "").toUpperCase();
  if (code === "PGRST205" || code === "42P01") return true;
  const lower = errMsg.toLowerCase();
  return (
    lower.includes("moradores_cpf") &&
    (lower.includes("does not exist") ||
      lower.includes("não existe") ||
      lower.includes("relation") ||
      lower.includes("schema cache") ||
      lower.includes("could not find the table"))
  );
}

/**
 * Consolida um cadastro enxuto de Morador + CPF por selo (1 registro por chave única)
 * a partir das linhas extraídas das planilhas Excel.
 */
export function buildMoradoresCpfFromExcelRows(
  rows: ExcelParsedServicoRow[],
  selos: SeloItem[],
  origem = "excel",
): MoradorCpfItem[] {
  const byKey = new Map<string, MoradorCpfItem>();
  const nowIso = new Date().toISOString();

  for (const row of rows) {
    const localizacao = String(row.localizacaoTratada || row.nucleo || "").trim();
    const poligonal = String(row.poligonalTratada || "").trim();
    const numeroSelo = String(row.seloConcatenado || `${row.quadra}${row.unidade}`).trim();
    if (!localizacao || !numeroSelo) continue;

    const proprietario = String(row.titular || "").replace(/\s+/g, " ").trim();
    const cpfDigits = normalizeCpfDigitsWithPad(row.cpf || "");
    if (!proprietario && !cpfDigits) continue;

    const cpfFormatted = cpfDigits
      ? formatCpfDigits(cpfDigits)
      : String(row.cpf || "").trim();
    const chaveUnica = buildExcelSealMatchKey(localizacao, poligonal, numeroSelo);
    if (!chaveUnica) continue;

    const seloId = findBestSeloId(row, selos);
    const existing = byKey.get(chaveUnica);

    if (!existing) {
      byKey.set(chaveUnica, {
        id: generateUuid(),
        selo_id: seloId,
        localizacao,
        poligonal,
        numero_selo: numeroSelo,
        proprietario,
        cpf: cpfFormatted,
        cpf_digits: cpfDigits,
        chave_unica: chaveUnica,
        origem,
        updated_at: nowIso,
      });
      continue;
    }

    const existingHasValidCpf = isValidCpfDigits(existing.cpf_digits);
    const incomingHasValidCpf = isValidCpfDigits(cpfDigits);
    const preferIncomingCpf =
      (incomingHasValidCpf && !existingHasValidCpf) ||
      (!existing.cpf_digits && Boolean(cpfDigits));
    const preferIncomingOwner =
      proprietario.length > existing.proprietario.length;

    byKey.set(chaveUnica, {
      ...existing,
      selo_id: existing.selo_id || seloId,
      proprietario: preferIncomingOwner ? proprietario : existing.proprietario,
      cpf: preferIncomingCpf ? cpfFormatted : existing.cpf,
      cpf_digits: preferIncomingCpf ? cpfDigits : existing.cpf_digits,
      updated_at: nowIso,
    });
  }

  return Array.from(byKey.values());
}

/**
 * Grava o cadastro de Moradores + CPF no cache local (Dexie) e sincroniza na tabela
 * `public.moradores_cpf` do Supabase usando upsert por `chave_unica`.
 */
export async function syncMoradoresCpfRegistry(params: {
  supabase: SupabaseClient | null;
  items: MoradorCpfItem[];
}): Promise<MoradoresCpfSyncResult> {
  const { supabase, items } = params;
  if (items.length === 0) {
    return {
      totalPrepared: 0,
      withCpfCount: 0,
      localSavedCount: 0,
      remoteSavedCount: 0,
      missingTable: false,
    };
  }

  // Reaproveita UUIDs locais existentes para evitar troca de IDs em uploads sucessivos
  const existingLocal = await db.moradores_cpf.toArray().catch(() => []);
  const idByKey = new Map(existingLocal.map((r) => [r.chave_unica, r.id]));

  const normalizedItems: MoradorCpfItem[] = items.map((item) => ({
    ...item,
    id: idByKey.get(item.chave_unica) || item.id || generateUuid(),
    updated_at: item.updated_at || new Date().toISOString(),
  }));

  await db.moradores_cpf.bulkPut(normalizedItems.map(toMoradorCpfRecord));

  const withCpfCount = normalizedItems.filter((i) => i.cpf_digits.length >= 11).length;
  if (!supabase) {
    return {
      totalPrepared: normalizedItems.length,
      withCpfCount,
      localSavedCount: normalizedItems.length,
      remoteSavedCount: 0,
      missingTable: false,
      warning: "Supabase não conectado; cadastro salvo apenas no cache local deste navegador.",
    };
  }

  const chunkSize = 200;
  let remoteSavedCount = 0;

  for (let start = 0; start < normalizedItems.length; start += chunkSize) {
    const chunk = normalizedItems.slice(start, start + chunkSize);
    const payload = chunk.map((item) => ({
      id: item.id,
      selo_id: item.selo_id ?? null,
      localizacao: item.localizacao,
      poligonal: item.poligonal,
      numero_selo: item.numero_selo,
      proprietario: item.proprietario,
      cpf: item.cpf,
      cpf_digits: item.cpf_digits,
      chave_unica: item.chave_unica,
      origem: item.origem || "excel",
    }));

    const { data, error } = await supabase
      .from("moradores_cpf")
      .upsert(payload, { onConflict: "chave_unica" })
      .select("id, chave_unica");

    if (error) {
      if (isMissingMoradoresCpfTableError(error.message, error.code)) {
        return {
          totalPrepared: normalizedItems.length,
          withCpfCount,
          localSavedCount: normalizedItems.length,
          remoteSavedCount: 0,
          missingTable: true,
          warning:
            "Os CPFs foram salvos no cache local deste PC, mas a tabela moradores_cpf ainda não foi criada no Supabase.",
        };
      }
      return {
        totalPrepared: normalizedItems.length,
        withCpfCount,
        localSavedCount: normalizedItems.length,
        remoteSavedCount,
        missingTable: false,
        warning: `CPFs salvos localmente, mas houve erro ao enviar para o Supabase: ${error.message}`,
      };
    }

    if (Array.isArray(data) && data.length > 0) {
      const serverIdByKey = new Map(
        data.map((d: { id: string; chave_unica: string }) => [
          String(d.chave_unica),
          String(d.id),
        ]),
      );
      const updatedChunk = chunk.map((item) => {
        const srvId = serverIdByKey.get(item.chave_unica);
        return srvId ? { ...item, id: srvId } : item;
      });
      await db.moradores_cpf.bulkPut(updatedChunk.map(toMoradorCpfRecord));
      remoteSavedCount += data.length;
    } else {
      remoteSavedCount += chunk.length;
    }
  }

  return {
    totalPrepared: normalizedItems.length,
    withCpfCount,
    localSavedCount: normalizedItems.length,
    remoteSavedCount,
    missingTable: false,
  };
}

/**
 * Carrega o cadastro de Moradores + CPF (Supabase + fallback local Dexie)
 * para cruzamento rápido no Upload de PDFs em lote.
 */
export async function loadMoradoresCpfRegistry(params: {
  supabase: SupabaseClient | null;
  preferRemote: boolean;
}): Promise<MoradoresCpfLoadResult> {
  const { supabase, preferRemote } = params;
  const localRows = await db.moradores_cpf.toArray().catch(() => []);
  const byKey = new Map<string, MoradorCpfItem>();

  let origin: "supabase" | "local" = "local";
  let missingTable = false;

  if (supabase && preferRemote) {
    try {
      const pageSize = 1000;
      const remoteCollected: MoradorCpfItem[] = [];
      for (let pageIdx = 0; pageIdx < 30; pageIdx += 1) {
        const from = pageIdx * pageSize;
        const to = from + pageSize - 1;
        const { data, error } = await supabase
          .from("moradores_cpf")
          .select(
            "id, selo_id, localizacao, poligonal, numero_selo, proprietario, cpf, cpf_digits, chave_unica, origem, updated_at",
          )
          .order("id", { ascending: true })
          .range(from, to);

        if (error) {
          if (isMissingMoradoresCpfTableError(error.message, error.code)) {
            missingTable = true;
          }
          break;
        }

        origin = "supabase";
        const rows = Array.isArray(data) ? data : [];
        for (const r of rows) {
          const item: MoradorCpfItem = {
            id: String(r.id),
            selo_id: r.selo_id ? String(r.selo_id) : null,
            localizacao: String(r.localizacao || ""),
            poligonal: String(r.poligonal || ""),
            numero_selo: String(r.numero_selo || ""),
            proprietario: String(r.proprietario || ""),
            cpf: String(r.cpf || ""),
            cpf_digits: String(r.cpf_digits || ""),
            chave_unica: String(r.chave_unica || ""),
            origem: r.origem ? String(r.origem) : "excel",
            updated_at: r.updated_at ? String(r.updated_at) : undefined,
          };
          if (item.chave_unica) {
            byKey.set(item.chave_unica, item);
            remoteCollected.push(item);
          }
        }
        if (rows.length < pageSize) break;
      }

      if (remoteCollected.length > 0) {
        await db.moradores_cpf.bulkPut(remoteCollected.map(toMoradorCpfRecord)).catch(() => {});
      }
    } catch {
      // mantém fallback Dexie
    }
  }

  for (const r of localRows) {
    if (r.chave_unica && !byKey.has(r.chave_unica)) {
      byKey.set(r.chave_unica, r);
    }
  }

  return {
    items: Array.from(byKey.values()),
    origin,
    missingTable,
  };
}
