import type { SupabaseClient } from "@supabase/supabase-js";
import {
  db,
  generateUuid,
  toAreaRecord,
  toMoradorCpfRecord,
  toPoligonalRecord,
  toSeloRecord,
} from "../db/dexieDb";
import type { AreaItem, MoradorCpfItem, PoligonalItem, SeloItem } from "../types/checklist";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import {
  type ExcelParsedServicoRow,
  buildExcelSealMatchKey,
  locationsAliasMatch,
  normalizeLocationFuzzyRoman,
  resolveCanonicalAreaName,
} from "../utils/excelServicosBatch";
import { parsePdfFileVariant } from "../utils/pdfDocumentVersions";
import {
  formatCpfDigits,
  isValidCpfDigits,
  normalizeCpfDigitsWithPad,
} from "../utils/pdfFirstPageReader";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";

export const MORADORES_CPF_SCHEMA_SQL = `-- Script idempotente para atualizar Áreas (Coluna A RNL2) + Selos + Moradores/CPF + Catálogo de Títulos PDF
ALTER TABLE public.areas
  ADD COLUMN IF NOT EXISTS rnl2_coluna_a text NOT NULL DEFAULT '';

ALTER TABLE public.selos
  ADD COLUMN IF NOT EXISTS laudo_pdf_url text;

CREATE TABLE IF NOT EXISTS public.moradores_cpf (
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
  pdf_titulo text NOT NULL DEFAULT '',
  pdf_titulo_base text NOT NULL DEFAULT '',
  pdf_url text NOT NULL DEFAULT '',
  origem text NOT NULL DEFAULT 'excel',
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

ALTER TABLE public.moradores_cpf
  ADD COLUMN IF NOT EXISTS pdf_titulo text NOT NULL DEFAULT '';
ALTER TABLE public.moradores_cpf
  ADD COLUMN IF NOT EXISTS pdf_titulo_base text NOT NULL DEFAULT '';
ALTER TABLE public.moradores_cpf
  ADD COLUMN IF NOT EXISTS pdf_url text NOT NULL DEFAULT '';

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_digits
  ON public.moradores_cpf (cpf_digits) WHERE cpf_digits <> '';

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_busca
  ON public.moradores_cpf (localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado);

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_pdf_titulo_base
  ON public.moradores_cpf (pdf_titulo_base) WHERE pdf_titulo_base <> '';

ALTER TABLE public.moradores_cpf ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS moradores_cpf_select_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_select_operator ON public.moradores_cpf
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_insert_admin ON public.moradores_cpf;
DROP POLICY IF EXISTS moradores_cpf_insert_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_insert_operator ON public.moradores_cpf
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_update_admin ON public.moradores_cpf;
DROP POLICY IF EXISTS moradores_cpf_update_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_update_operator ON public.moradores_cpf
  FOR UPDATE USING (public.is_active_operator())
  WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_delete_admin ON public.moradores_cpf;
CREATE POLICY moradores_cpf_delete_admin ON public.moradores_cpf
  FOR DELETE USING (public.is_admin());

GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.moradores_cpf TO authenticated;

NOTIFY pgrst, 'reload schema';`;

export interface MoradoresCpfSyncResult {
  totalPrepared: number;
  withCpfCount: number;
  withPdfTitleCount: number;
  localSavedCount: number;
  remoteSavedCount: number;
  missingTable: boolean;
  missingPdfTitleColumns?: boolean;
  warning?: string;
}

export interface MoradoresCpfLoadResult {
  items: MoradorCpfItem[];
  origin: "supabase" | "local";
  missingTable: boolean;
  missingPdfTitleColumns?: boolean;
  errorMessage?: string;
}

function matchLocFlexible(locA: string, locB: string): boolean {
  return locationsAliasMatch(locA, locB);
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

function isMissingPdfTitleColumnsError(errMsg: string, errCode?: string): boolean {
  const lower = errMsg.toLowerCase();
  const mentionsCol =
    lower.includes("pdf_titulo") ||
    lower.includes("pdf_titulo_base") ||
    lower.includes("pdf_url");
  if (!mentionsCol) return false;
  const code = String(errCode || "").toUpperCase();
  return (
    code === "42703" ||
    code === "PGRST204" ||
    lower.includes("does not exist") ||
    lower.includes("não existe") ||
    lower.includes("schema cache") ||
    lower.includes("could not find")
  );
}

function formatSupabaseWriteWarning(errMsg: string, errCode?: string): string {
  const lower = errMsg.toLowerCase();
  if (
    String(errCode || "") === "42501" ||
    lower.includes("row-level security") ||
    lower.includes("permission denied")
  ) {
    return "Permissão RLS bloqueou gravação em moradores_cpf no Supabase. Execute o SQL atualizado (libera operadores ativos) no SQL Editor do Supabase.";
  }
  return `CPFs salvos localmente, mas houve erro ao enviar para o Supabase: ${errMsg}`;
}

/**
 * Consolida um cadastro enxuto de Morador + CPF por selo (1 registro por chave única)
 * a partir das linhas extraídas das planilhas Excel.
 */
export function buildMoradoresCpfFromExcelRows(
  rows: ExcelParsedServicoRow[],
  selos: SeloItem[],
  origem = "excel",
  knownAreaNames?: string[],
): MoradorCpfItem[] {
  const byKey = new Map<string, MoradorCpfItem>();
  const nowIso = new Date().toISOString();

  for (const row of rows) {
    const rawLoc = String(row.localizacaoTratada || row.nucleo || "").trim();
    const localizacao = knownAreaNames?.length
      ? resolveCanonicalAreaName(rawLoc, knownAreaNames)
      : rawLoc;
    const poligonal = String(row.poligonalTratada || "").trim();
    const numeroSelo = String(row.seloConcatenado || `${row.quadra}${row.unidade}`).trim();
    if (!localizacao || !numeroSelo) continue;

    const proprietario = String(row.titular || "").replace(/\s+/g, " ").trim();
    const cpfDigits = normalizeCpfDigitsWithPad(row.cpf || "");
    if (!proprietario && !cpfDigits) continue;

    const cpfFormatted = cpfDigits
      ? formatCpfDigits(cpfDigits)
      : String(row.cpf || "").trim();
    const chaveUnica = buildExcelSealMatchKey(
      localizacao,
      poligonal,
      numeroSelo,
      knownAreaNames,
    );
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
 * `public.moradores_cpf` do Supabase usando upsert por `chave_unica`, preservando
 * títulos de PDF já catalogados (`pdf_titulo`, `pdf_titulo_base`, `pdf_url`).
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
      withPdfTitleCount: 0,
      localSavedCount: 0,
      remoteSavedCount: 0,
      missingTable: false,
    };
  }

  // Reaproveita UUIDs e títulos PDF locais existentes para nunca apagar títulos catalogados ao reimportar Excel
  const existingLocal = await db.moradores_cpf.toArray().catch(() => []);
  const localByKey = new Map(existingLocal.map((r) => [r.chave_unica, r]));

  // Se estiver conectado ao Supabase, também consulta os títulos PDF já catalogados no servidor
  const remoteMetaByKey = new Map<
    string,
    { id: string; pdf_titulo?: string; pdf_titulo_base?: string; pdf_url?: string }
  >();
  let includePdfTitleColumns = true;

  if (supabase) {
    const uniqueKeys = Array.from(new Set(items.map((i) => i.chave_unica).filter(Boolean)));
    for (let start = 0; start < uniqueKeys.length; start += 200) {
      const keyChunk = uniqueKeys.slice(start, start + 200);
      const { data, error } = await supabase
        .from("moradores_cpf")
        .select("id, chave_unica, pdf_titulo, pdf_titulo_base, pdf_url")
        .in("chave_unica", keyChunk);

      if (error) {
        if (isMissingPdfTitleColumnsError(error.message, error.code)) {
          includePdfTitleColumns = false;
        }
        break;
      }

      for (const r of Array.isArray(data) ? data : []) {
        const k = String(r.chave_unica || "");
        if (!k) continue;
        remoteMetaByKey.set(k, {
          id: String(r.id),
          pdf_titulo: r.pdf_titulo ? String(r.pdf_titulo) : undefined,
          pdf_titulo_base: r.pdf_titulo_base ? String(r.pdf_titulo_base) : undefined,
          pdf_url: r.pdf_url ? String(r.pdf_url) : undefined,
        });
      }
    }
  }

  const normalizedItems: MoradorCpfItem[] = items.map((item) => {
    const localPrev = localByKey.get(item.chave_unica);
    const remotePrev = remoteMetaByKey.get(item.chave_unica);
    const pdfTitulo =
      item.pdf_titulo?.trim() ||
      remotePrev?.pdf_titulo?.trim() ||
      localPrev?.pdf_titulo?.trim() ||
      "";
    const pdfTituloBase =
      item.pdf_titulo_base?.trim() ||
      remotePrev?.pdf_titulo_base?.trim() ||
      localPrev?.pdf_titulo_base?.trim() ||
      (pdfTitulo ? parsePdfFileVariant(pdfTitulo).baseFileName : "");
    const pdfUrl =
      item.pdf_url?.trim() ||
      remotePrev?.pdf_url?.trim() ||
      localPrev?.pdf_url?.trim() ||
      "";

    return {
      ...item,
      id: remotePrev?.id || localPrev?.id || item.id || generateUuid(),
      pdf_titulo: pdfTitulo,
      pdf_titulo_base: pdfTituloBase,
      pdf_url: pdfUrl,
      updated_at: item.updated_at || new Date().toISOString(),
    };
  });

  await db.moradores_cpf.bulkPut(normalizedItems.map(toMoradorCpfRecord));

  const withCpfCount = normalizedItems.filter((i) => i.cpf_digits.length >= 11).length;
  const withPdfTitleCount = normalizedItems.filter((i) =>
    Boolean((i.pdf_titulo || "").trim()),
  ).length;

  if (!supabase) {
    return {
      totalPrepared: normalizedItems.length,
      withCpfCount,
      withPdfTitleCount,
      localSavedCount: normalizedItems.length,
      remoteSavedCount: 0,
      missingTable: false,
      warning: "Supabase não conectado; cadastro salvo apenas no cache local deste navegador.",
    };
  }

  const chunkSize = 200;
  let remoteSavedCount = 0;
  let missingPdfTitleColumns = !includePdfTitleColumns;

  for (let start = 0; start < normalizedItems.length; start += chunkSize) {
    const chunk = normalizedItems.slice(start, start + chunkSize);
    const buildPayload = (withPdfCols: boolean) =>
      chunk.map((item) => ({
        id: item.id,
        selo_id: item.selo_id ?? null,
        localizacao: item.localizacao,
        poligonal: item.poligonal,
        numero_selo: item.numero_selo,
        proprietario: item.proprietario,
        cpf: item.cpf,
        cpf_digits: item.cpf_digits,
        chave_unica: item.chave_unica,
        ...(withPdfCols
          ? {
              pdf_titulo: item.pdf_titulo || "",
              pdf_titulo_base: item.pdf_titulo_base || "",
              pdf_url: item.pdf_url || "",
            }
          : {}),
        origem: item.origem || "excel",
      }));

    let { data, error } = await supabase
      .from("moradores_cpf")
      .upsert(buildPayload(includePdfTitleColumns), { onConflict: "chave_unica" })
      .select("id, chave_unica");

    if (
      error &&
      includePdfTitleColumns &&
      isMissingPdfTitleColumnsError(error.message, error.code)
    ) {
      includePdfTitleColumns = false;
      missingPdfTitleColumns = true;
      const retry = await supabase
        .from("moradores_cpf")
        .upsert(buildPayload(false), { onConflict: "chave_unica" })
        .select("id, chave_unica");
      data = retry.data;
      error = retry.error;
    }

    if (error) {
      if (isMissingMoradoresCpfTableError(error.message, error.code)) {
        return {
          totalPrepared: normalizedItems.length,
          withCpfCount,
          withPdfTitleCount,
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
        withPdfTitleCount,
        localSavedCount: normalizedItems.length,
        remoteSavedCount,
        missingTable: false,
        missingPdfTitleColumns,
        warning: formatSupabaseWriteWarning(error.message, error.code),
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

  // Limpa automaticamente registros antigos de moradores_cpf com chave_unica divergente
  // que pertencem ao mesmo selo_id (quando o lote atual traz exatamente 1 titular/chave para esse selo)
  try {
    const incomingBySeloId = new Map<string, MoradorCpfItem[]>();
    for (const item of normalizedItems) {
      if (!item.selo_id) continue;
      const list = incomingBySeloId.get(item.selo_id) || [];
      list.push(item);
      incomingBySeloId.set(item.selo_id, list);
    }

    const unambiguousKeepBySeloId = new Map<string, MoradorCpfItem>();
    for (const [seloId, list] of incomingBySeloId.entries()) {
      const uniqueKeysForSeal = new Set(list.map((i) => i.chave_unica));
      if (uniqueKeysForSeal.size === 1) {
        unambiguousKeepBySeloId.set(seloId, list[0]);
      }
    }

    if (unambiguousKeepBySeloId.size > 0) {
      const localAfter = await db.moradores_cpf.toArray().catch(() => []);
      const staleCandidatesByKey = new Map<string, { keep: MoradorCpfItem; stale: MoradorCpfItem }>();

      const inspectRow = (row: MoradorCpfItem) => {
        if (!row.selo_id) return;
        const keep = unambiguousKeepBySeloId.get(row.selo_id);
        if (!keep) return;
        if (row.chave_unica === keep.chave_unica || row.id === keep.id) return;
        const kSeal = normalizeSeal(keep.numero_selo);
        const rSeal = normalizeSeal(row.numero_selo);
        if (kSeal && rSeal && kSeal !== rSeal) return;
        const kPoly = extractPolyCore(keep.poligonal) || normalizeText(keep.poligonal);
        const rPoly = extractPolyCore(row.poligonal) || normalizeText(row.poligonal);
        if (kPoly && rPoly && kPoly !== rPoly) return;
        if (!locationsAliasMatch(row.localizacao, keep.localizacao)) return;
        staleCandidatesByKey.set(row.id, { keep, stale: row });
      };

      for (const row of localAfter) inspectRow(row);

      if (supabase) {
        const seloIds = Array.from(unambiguousKeepBySeloId.keys());
        for (let start = 0; start < seloIds.length; start += 200) {
          const idChunk = seloIds.slice(start, start + 200);
          const { data: sameSealRows } = await supabase
            .from("moradores_cpf")
            .select("id, selo_id, localizacao, poligonal, numero_selo, proprietario, cpf, cpf_digits, chave_unica, pdf_titulo, pdf_titulo_base, pdf_url, origem")
            .in("selo_id", idChunk);
          for (const raw of Array.isArray(sameSealRows) ? sameSealRows : []) {
            inspectRow({
              id: String(raw.id),
              selo_id: raw.selo_id ? String(raw.selo_id) : null,
              localizacao: String(raw.localizacao || ""),
              poligonal: String(raw.poligonal || ""),
              numero_selo: String(raw.numero_selo || ""),
              proprietario: String(raw.proprietario || ""),
              cpf: String(raw.cpf || ""),
              cpf_digits: String(raw.cpf_digits || ""),
              chave_unica: String(raw.chave_unica || ""),
              pdf_titulo: raw.pdf_titulo ? String(raw.pdf_titulo) : undefined,
              pdf_titulo_base: raw.pdf_titulo_base ? String(raw.pdf_titulo_base) : undefined,
              pdf_url: raw.pdf_url ? String(raw.pdf_url) : undefined,
              origem: raw.origem ? String(raw.origem) : undefined,
            });
          }
        }
      }

      if (staleCandidatesByKey.size > 0) {
        const grouped = new Map<string, { keep: MoradorCpfItem; removeItems: MoradorCpfItem[] }>();
        for (const { keep, stale } of staleCandidatesByKey.values()) {
          const existingGroup = grouped.get(keep.id);
          if (existingGroup) {
            existingGroup.removeItems.push(stale);
          } else {
            grouped.set(keep.id, { keep, removeItems: [stale] });
          }
        }
        await cleanupStaleMoradoresCpfDuplicates({
          supabase,
          groups: Array.from(grouped.values()),
        });
      }
    }
  } catch {
    // Limpeza automática é best-effort e não impede o resultado do upsert principal
  }

  return {
    totalPrepared: normalizedItems.length,
    withCpfCount,
    withPdfTitleCount,
    localSavedCount: normalizedItems.length,
    remoteSavedCount,
    missingTable: false,
    missingPdfTitleColumns,
    ...(missingPdfTitleColumns
      ? {
          warning:
            "CPFs sincronizados com sucesso, mas a coluna pdf_titulo ainda não existe no Supabase. Rode o SQL atualizado para armazenar os títulos dos PDFs na nuvem.",
        }
      : {}),
  };
}

export async function cleanupStaleMoradoresCpfDuplicates(params: {
  supabase: SupabaseClient | null;
  groups: Array<{ keep: MoradorCpfItem; removeItems: MoradorCpfItem[] }>;
}): Promise<{
  deletedIds: string[];
  updatedKeepItems: MoradorCpfItem[];
  error?: string;
}> {
  const { supabase, groups } = params;
  const idsToDelete = new Set<string>();
  const updatedKeepItems: MoradorCpfItem[] = [];

  for (const { keep, removeItems } of groups) {
    if (!keep.id || removeItems.length === 0) continue;
    let pdfTitulo = (keep.pdf_titulo || "").trim();
    let pdfTituloBase = (keep.pdf_titulo_base || "").trim();
    let pdfUrl = (keep.pdf_url || "").trim();
    let changedKeep = false;

    for (const stale of removeItems) {
      if (!stale.id || stale.id === keep.id) continue;
      idsToDelete.add(stale.id);
      if (!pdfUrl && (stale.pdf_url || "").trim()) {
        pdfUrl = String(stale.pdf_url).trim();
        changedKeep = true;
      }
      if (!pdfTitulo && (stale.pdf_titulo || "").trim()) {
        pdfTitulo = String(stale.pdf_titulo).trim();
        changedKeep = true;
      }
      if (!pdfTituloBase && (stale.pdf_titulo_base || "").trim()) {
        pdfTituloBase = String(stale.pdf_titulo_base).trim();
        changedKeep = true;
      }
    }

    if (changedKeep) {
      const updatedKeep: MoradorCpfItem = {
        ...keep,
        pdf_titulo: pdfTitulo,
        pdf_titulo_base: pdfTituloBase,
        pdf_url: pdfUrl,
        updated_at: new Date().toISOString(),
      };
      updatedKeepItems.push(updatedKeep);
    }
  }

  const deletedIds = Array.from(idsToDelete);
  if (deletedIds.length === 0) {
    return { deletedIds: [], updatedKeepItems: [] };
  }

  let remoteError: string | undefined;

  if (supabase) {
    for (const updated of updatedKeepItems) {
      await supabase
        .from("moradores_cpf")
        .update({
          pdf_titulo: updated.pdf_titulo || "",
          pdf_titulo_base: updated.pdf_titulo_base || "",
          pdf_url: updated.pdf_url || "",
        })
        .eq("id", updated.id);
    }

    for (let start = 0; start < deletedIds.length; start += 200) {
      const chunk = deletedIds.slice(start, start + 200);
      const { error } = await supabase
        .from("moradores_cpf")
        .delete()
        .in("id", chunk);
      if (error) {
        remoteError = formatSupabaseWriteWarning(error.message, error.code);
        break;
      }
    }
  }

  if (remoteError) {
    return { deletedIds: [], updatedKeepItems: [], error: remoteError };
  }

  if (updatedKeepItems.length > 0) {
    await db.moradores_cpf.bulkPut(updatedKeepItems.map(toMoradorCpfRecord)).catch(() => {});
  }
  await db.moradores_cpf.bulkDelete(deletedIds).catch(() => {});

  return { deletedIds, updatedKeepItems };
}

/**
 * Grava/atualiza o título do PDF enviado (`pdf_titulo` e `pdf_titulo_base`) e o link (`pdf_url`)
 * no catálogo `moradores_cpf` (Dexie local + Supabase) vinculado ao CPF/selo.
 */
export async function catalogPdfTitleInMoradoresCpf(params: {
  supabase: SupabaseClient | null;
  selo: SeloItem;
  fileName: string;
  fileUrl: string;
  cpfDigits?: string;
  proprietario?: string;
}): Promise<{ savedLocal: boolean; savedRemote: boolean; warning?: string }> {
  const { supabase, selo, fileName, fileUrl } = params;
  const cleanName = String(fileName || "").trim();
  const cleanUrl = String(fileUrl || "").trim();
  if (!cleanName) {
    return { savedLocal: false, savedRemote: false };
  }

  const variant = parsePdfFileVariant(cleanName);
  const baseName = variant.baseFileName || cleanName;
  const normalizedCpf = normalizeCpfDigitsWithPad(params.cpfDigits || "");
  const formattedCpf = normalizedCpf ? formatCpfDigits(normalizedCpf) : "";
  const cleanOwner = String(params.proprietario || "").replace(/\s+/g, " ").trim();
  const fallbackKey =
    buildExcelSealMatchKey(selo.localizacao, selo.poligonal, selo.numero_selo) ||
    `selo::${selo.id}`;
  const nowIso = new Date().toISOString();

  const localAll = await db.moradores_cpf.toArray().catch(() => []);
  const localMatch =
    localAll.find((r) => r.selo_id === selo.id) ||
    (normalizedCpf.length === 11
      ? localAll.find((r) => r.cpf_digits === normalizedCpf)
      : undefined) ||
    localAll.find((r) => r.chave_unica === fallbackKey);

  let recordToSave: MoradorCpfItem = {
    id: localMatch?.id || generateUuid(),
    selo_id: selo.id,
    localizacao: localMatch?.localizacao || selo.localizacao,
    poligonal: localMatch?.poligonal || selo.poligonal || "",
    numero_selo: localMatch?.numero_selo || selo.numero_selo,
    proprietario: localMatch?.proprietario || cleanOwner,
    cpf: localMatch?.cpf || formattedCpf,
    cpf_digits: localMatch?.cpf_digits || normalizedCpf,
    chave_unica: localMatch?.chave_unica || fallbackKey,
    pdf_titulo: cleanName,
    pdf_titulo_base: baseName,
    pdf_url: cleanUrl || localMatch?.pdf_url || "",
    origem: localMatch?.origem || "pdf_upload",
    updated_at: nowIso,
  };

  await db.moradores_cpf.put(toMoradorCpfRecord(recordToSave)).catch(() => {});

  if (!supabase) {
    return { savedLocal: true, savedRemote: false };
  }

  try {
    // Tenta localizar no Supabase caso o registro exista na nuvem mas não no cache local
    if (!localMatch) {
      const { data: existingRemote } = await supabase
        .from("moradores_cpf")
        .select("id, chave_unica, proprietario, cpf, cpf_digits, localizacao, poligonal, numero_selo, origem")
        .or(
          [
            `selo_id.eq.${selo.id}`,
            normalizedCpf.length === 11 ? `cpf_digits.eq.${normalizedCpf}` : "",
            `chave_unica.eq.${fallbackKey}`,
          ]
            .filter(Boolean)
            .join(","),
        )
        .limit(1);

      const srv = Array.isArray(existingRemote) ? existingRemote[0] : null;
      if (srv) {
        recordToSave = {
          ...recordToSave,
          id: String(srv.id),
          chave_unica: String(srv.chave_unica || recordToSave.chave_unica),
          proprietario: String(srv.proprietario || recordToSave.proprietario),
          cpf: String(srv.cpf || recordToSave.cpf),
          cpf_digits: String(srv.cpf_digits || recordToSave.cpf_digits),
          localizacao: String(srv.localizacao || recordToSave.localizacao),
          poligonal: String(srv.poligonal || recordToSave.poligonal),
          numero_selo: String(srv.numero_selo || recordToSave.numero_selo),
          origem: String(srv.origem || recordToSave.origem),
        };
      }
    }

    const { error } = await supabase.from("moradores_cpf").upsert(
      {
        id: recordToSave.id,
        selo_id: recordToSave.selo_id,
        localizacao: recordToSave.localizacao,
        poligonal: recordToSave.poligonal,
        numero_selo: recordToSave.numero_selo,
        proprietario: recordToSave.proprietario,
        cpf: recordToSave.cpf,
        cpf_digits: recordToSave.cpf_digits,
        chave_unica: recordToSave.chave_unica,
        pdf_titulo: recordToSave.pdf_titulo || "",
        pdf_titulo_base: recordToSave.pdf_titulo_base || "",
        pdf_url: recordToSave.pdf_url || "",
        origem: recordToSave.origem || "pdf_upload",
      },
      { onConflict: "chave_unica" },
    );

    if (error) {
      return {
        savedLocal: true,
        savedRemote: false,
        warning: isMissingPdfTitleColumnsError(error.message, error.code)
          ? "Título do PDF salvo localmente, mas falta executar o SQL para criar a coluna pdf_titulo em moradores_cpf no Supabase."
          : isMissingMoradoresCpfTableError(error.message, error.code)
            ? "Tabela moradores_cpf ainda não criada no Supabase."
            : error.message,
      };
    }

    await db.moradores_cpf.put(toMoradorCpfRecord(recordToSave)).catch(() => {});
    return { savedLocal: true, savedRemote: true };
  } catch (err) {
    return {
      savedLocal: true,
      savedRemote: false,
      warning: err instanceof Error ? err.message : "Falha ao catalogar título do PDF.",
    };
  }
}

/**
 * Carrega o cadastro de Moradores + CPF + Títulos PDF (Supabase + fallback local Dexie)
 * para cruzamento rápido e antiduplicidade no Upload de PDFs em lote.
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
  let missingPdfTitleColumns = false;
  let errorMessage: string | undefined;

  if (supabase && preferRemote) {
    try {
      const pageSize = 1000;
      const remoteCollected: MoradorCpfItem[] = [];
      let selectPdfCols = true;

      for (let pageIdx = 0; pageIdx < 30; pageIdx += 1) {
        const from = pageIdx * pageSize;
        const to = from + pageSize - 1;
        const selectStr = selectPdfCols
          ? "id, selo_id, localizacao, poligonal, numero_selo, proprietario, cpf, cpf_digits, chave_unica, pdf_titulo, pdf_titulo_base, pdf_url, origem, updated_at"
          : "id, selo_id, localizacao, poligonal, numero_selo, proprietario, cpf, cpf_digits, chave_unica, origem, updated_at";

        const { data, error } = await supabase
          .from("moradores_cpf")
          .select(selectStr)
          .order("id", { ascending: true })
          .range(from, to);

        if (error) {
          if (selectPdfCols && isMissingPdfTitleColumnsError(error.message, error.code)) {
            selectPdfCols = false;
            missingPdfTitleColumns = true;
            pageIdx -= 1;
            continue;
          }
          if (isMissingMoradoresCpfTableError(error.message, error.code)) {
            missingTable = true;
          } else {
            errorMessage = error.message;
          }
          break;
        }

        origin = "supabase";
        const rows = (Array.isArray(data) ? data : []) as unknown as Array<
          Record<string, unknown>
        >;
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
            pdf_titulo: r.pdf_titulo ? String(r.pdf_titulo) : "",
            pdf_titulo_base: r.pdf_titulo_base ? String(r.pdf_titulo_base) : "",
            pdf_url: r.pdf_url ? String(r.pdf_url) : "",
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
        // Preserva títulos locais se o servidor ainda não tem as colunas pdf_titulo
        const localByKey = new Map(localRows.map((l) => [l.chave_unica, l]));
        const mergedForDexie = remoteCollected.map((rem) => {
          const loc = localByKey.get(rem.chave_unica);
          if (!rem.pdf_titulo && loc?.pdf_titulo) {
            const mergedItem: MoradorCpfItem = {
              ...rem,
              pdf_titulo: loc.pdf_titulo,
              pdf_titulo_base: loc.pdf_titulo_base || rem.pdf_titulo_base,
              pdf_url: loc.pdf_url || rem.pdf_url,
            };
            byKey.set(rem.chave_unica, mergedItem);
            return mergedItem;
          }
          return rem;
        });
        await db.moradores_cpf.bulkPut(mergedForDexie.map(toMoradorCpfRecord)).catch(() => {});
      }
    } catch (err) {
      errorMessage = err instanceof Error ? err.message : "Erro ao consultar moradores_cpf.";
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
    missingPdfTitleColumns,
    errorMessage,
  };
}

export function parseFlexibleDateToIso(raw?: string | null): string | null {
  const s = String(raw || "").trim();
  if (!s) return null;
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (y >= 2020 && y <= 2035 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${iso[1]}-${iso[2]}-${iso[3]}`;
    }
  }
  const br = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (br) {
    const y = Number(br[3]);
    const m = Number(br[2]);
    const d = Number(br[1]);
    if (y >= 2020 && y <= 2035 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${br[3]}-${br[2]}-${br[1]}`;
    }
  }
  return null;
}

function locationsMatchForChecklistSeed(locA: string, locB: string): boolean {
  return locationsAliasMatch(locA, locB);
}

export interface EnsureChecklistSelosResult {
  createdSelosCount: number;
  reusedSelosCount: number;
  skippedWithoutDateCount: number;
  blockedImportCreationCount: number;
  resolvedByChave: Map<string, SeloItem>;
  errorMessage?: string;
}

function isUniqueConstraintError(errMsg: string, errCode?: string): boolean {
  if (String(errCode || "") === "23505") return true;
  const lower = errMsg.toLowerCase();
  return (
    lower.includes("duplicate key") ||
    lower.includes("unique constraint") ||
    lower.includes("uq_")
  );
}

function yieldBatchThread(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function mapRemoteSeloRow(
  r: Record<string, unknown>,
  fallback: Partial<SeloItem> = {},
): SeloItem {
  return {
    id: String(r.id),
    legacy_id: r.legacy_id ? String(r.legacy_id) : null,
    area_id: r.area_id ? String(r.area_id) : (fallback.area_id ?? null),
    numero_selo: String(r.numero_selo || fallback.numero_selo || ""),
    localizacao: String(r.localizacao || fallback.localizacao || ""),
    poligonal: String(r.poligonal || fallback.poligonal || ""),
    data_inicio: String(r.data_inicio || fallback.data_inicio || ""),
    data_fim: r.data_fim ? String(r.data_fim) : null,
    status: r.status === "finalizado" ? "finalizado" : "em_andamento",
    pendencia: String(r.pendencia || ""),
    laudo_pdf_url: r.laudo_pdf_url
      ? String(r.laudo_pdf_url)
      : (fallback.laudo_pdf_url ?? null),
    deleted_at: null,
    version: typeof r.version === "number" ? r.version : 1,
    updated_at: r.updated_at ? String(r.updated_at) : undefined,
  };
}

/**
 * Garante em lotes rápidos que selos extraídos das planilhas Excel (ou vinculados via PDF)
 * existam na tabela `public.selos` (página inicial do checklist), criando áreas/poligonais apenas
 * quando ausentes e evitando duplicidades com selos já existentes.
 */
export async function ensureChecklistSelosExist(params: {
  supabase: SupabaseClient | null;
  items: Array<{
    localizacao: string;
    poligonal?: string;
    numero_selo: string;
    chave_unica?: string;
    cpf_digits?: string;
    laudo_pdf_url?: string | null;
    data_inicio?: string | null;
  }>;
  defaultDataInicio?: string | null;
  onProgress?: (progress: { current: number; total: number; detail: string }) => void;
  skipMoradoresLink?: boolean;
  allowCreateFromImport?: boolean;
}): Promise<EnsureChecklistSelosResult> {
  const { supabase, items, defaultDataInicio, onProgress, skipMoradoresLink } =
    params;
  const allowCreateFromImport = params.allowCreateFromImport === true;
  const resolvedByChave = new Map<string, SeloItem>();
  if (items.length === 0) {
    return {
      createdSelosCount: 0,
      reusedSelosCount: 0,
      skippedWithoutDateCount: 0,
      blockedImportCreationCount: 0,
      resolvedByChave,
    };
  }

  onProgress?.({
    current: 0,
    total: items.length,
    detail: "Consultando áreas, poligonais e selos existentes no Checklist...",
  });

  let areasList: AreaItem[] = [];
  let polysList: PoligonalItem[] = [];
  let selosList: SeloItem[] = [];

  if (supabase) {
    const fetchAll = async (table: string, selectCols: string, filterDeleted = false) => {
      const collected: Record<string, unknown>[] = [];
      const pageSize = 1000;
      let from = 0;
      while (true) {
        let q = supabase.from(table).select(selectCols).range(from, from + pageSize - 1);
        if (filterDeleted) q = q.is("deleted_at", null);
        const { data, error } = await q;
        if (error) throw new Error(error.message);
        if (!data || data.length === 0) break;
        collected.push(...(data as unknown as Record<string, unknown>[]));
        if (data.length < pageSize) break;
        from += pageSize;
      }
      return collected;
    };

    try {
      const [areasRaw, polysRaw, selosRaw] = await Promise.all([
        fetchAll(
          "areas",
          "id, legacy_id, nome, construtora, link_localizacao, rnl2_coluna_a, version, updated_at",
        ).catch(() =>
          fetchAll(
            "areas",
            "id, legacy_id, nome, construtora, link_localizacao, version, updated_at",
          ),
        ),
        fetchAll(
          "poligonais",
          "id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at",
        ),
        fetchAll(
          "selos",
          "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at",
          true,
        ),
      ]);
      areasList = areasRaw.map((r) => ({
        id: String(r.id),
        legacy_id: r.legacy_id ? String(r.legacy_id) : null,
        nome: String(r.nome || ""),
        construtora: String(r.construtora || "Sem construtora"),
        link_localizacao: r.link_localizacao ? String(r.link_localizacao) : "",
        ...(typeof r.rnl2_coluna_a === "string"
          ? { rnl2_coluna_a: r.rnl2_coluna_a }
          : {}),
        version: typeof r.version === "number" ? r.version : 1,
        updated_at: r.updated_at ? String(r.updated_at) : undefined,
      }));
      polysList = polysRaw.map((r) => ({
        id: String(r.id),
        legacy_id: r.legacy_id ? String(r.legacy_id) : null,
        area_id: String(r.area_id || ""),
        localizacao: String(r.localizacao || ""),
        poligonal: String(r.poligonal || ""),
        qtd_selos_previstos: r.qtd_selos_previstos != null ? Number(r.qtd_selos_previstos) : null,
        version: typeof r.version === "number" ? r.version : 1,
        updated_at: r.updated_at ? String(r.updated_at) : undefined,
      }));
      selosList = selosRaw.map((r) => mapRemoteSeloRow(r));
    } catch {
      areasList = await db.areas.toArray().catch(() => []);
      polysList = await db.poligonais.toArray().catch(() => []);
      selosList = (await db.selos.toArray().catch(() => [])).filter((s) => !s.deleted_at);
    }
  } else {
    areasList = await db.areas.toArray().catch(() => []);
    polysList = await db.poligonais.toArray().catch(() => []);
    selosList = (await db.selos.toArray().catch(() => [])).filter((s) => !s.deleted_at);
  }

  let createdSelosCount = 0;
  let reusedSelosCount = 0;
  let skippedWithoutDateCount = 0;
  let blockedImportCreationCount = 0;
  let lastError: string | undefined;
  const nowIso = new Date().toISOString();

  // Índices rápidos em memória para evitar varredura O(N*M)
  const selosBySealNorm = new Map<string, SeloItem[]>();
  const registerSeloInIndex = (selo: SeloItem) => {
    const sNorm = normalizeSeal(selo.numero_selo);
    if (!sNorm) return;
    const list = selosBySealNorm.get(sNorm) || [];
    if (!list.some((x) => x.id === selo.id)) {
      list.push(selo);
      selosBySealNorm.set(sNorm, list);
    }
  };
  for (const s of selosList) {
    if (!s.deleted_at) registerSeloInIndex(s);
  }

  const findExistingSelo = (
    loc: string,
    poly: string,
    numeroSelo: string,
    areaIdHint?: string | null,
  ): SeloItem | undefined => {
    const targetSeal = normalizeSeal(numeroSelo);
    if (!targetSeal) return undefined;
    const candidates = selosBySealNorm.get(targetSeal) || [];
    const targetPolyCore = extractPolyCore(poly || "");
    return candidates.find((s) => {
      if (s.deleted_at) return false;
      const sameArea =
        (areaIdHint && s.area_id === areaIdHint) ||
        locationsMatchForChecklistSeed(s.localizacao, loc);
      if (!sameArea) return false;
      const sPolyCore = extractPolyCore(s.poligonal || "");
      if (targetPolyCore && sPolyCore && targetPolyCore !== sPolyCore) return false;
      return true;
    });
  };

  interface PendingSealItem {
    itemKey: string;
    cleanLoc: string;
    cleanPoly: string;
    cleanSeal: string;
    dataInicioIso: string;
    laudoPdfUrl: string | null;
    sealBatchKey: string;
    area?: AreaItem;
    polyText?: string;
  }

  const pendingItems: PendingSealItem[] = [];
  const plannedAreasByKey = new Map<string, AreaItem>();
  const knownAreaNamesFromList = areasList.map((a) => a.nome);
  const findAreaForLoc = (loc: string): AreaItem | undefined => {
    const canonical =
      knownAreaNamesFromList.length > 0
        ? resolveCanonicalAreaName(loc, knownAreaNamesFromList)
        : loc;
    const exact = areasList.find(
      (a) =>
        locationsMatchForChecklistSeed(a.nome, canonical) ||
        locationsMatchForChecklistSeed(a.nome, loc),
    );
    if (exact) return exact;
    const locNorm = normalizeArea(canonical);
    const fuzzy = normalizeLocationFuzzyRoman(locNorm);
    const fromPlanned =
      plannedAreasByKey.get(fuzzy) || plannedAreasByKey.get(locNorm);
    if (fromPlanned) return fromPlanned;
    for (const a of plannedAreasByKey.values()) {
      if (
        locationsMatchForChecklistSeed(a.nome, canonical) ||
        locationsMatchForChecklistSeed(a.nome, loc)
      ) {
        return a;
      }
    }
    return undefined;
  };

  const pendingSealByBatchKey = new Map<string, PendingSealItem>();
  const duplicatePendingAliases: Array<{ itemKey: string; batchKey: string }> = [];

  for (const item of items) {
    const rawLoc = String(item.localizacao || "").trim();
    const cleanLoc =
      knownAreaNamesFromList.length > 0
        ? resolveCanonicalAreaName(rawLoc, knownAreaNamesFromList)
        : rawLoc;
    const cleanPoly = String(item.poligonal || "").trim() || "1";
    const cleanSeal = String(item.numero_selo || "").trim().toUpperCase();
    if (!cleanLoc || !cleanSeal) continue;

    const itemKey =
      item.chave_unica || buildExcelSealMatchKey(cleanLoc, cleanPoly, cleanSeal);

    let area = findAreaForLoc(cleanLoc);
    const existing = findExistingSelo(cleanLoc, cleanPoly, cleanSeal, area?.id);
    if (existing) {
      reusedSelosCount += 1;
      resolvedByChave.set(itemKey, existing);
      continue;
    }

    if (!allowCreateFromImport) {
      blockedImportCreationCount += 1;
      continue;
    }

    const resolvedStartDate =
      parseFlexibleDateToIso(item.data_inicio) ||
      parseFlexibleDateToIso(defaultDataInicio);
    if (!resolvedStartDate) {
      skippedWithoutDateCount += 1;
      continue;
    }

    if (!area) {
      const locNorm = normalizeArea(cleanLoc);
      const fuzzy = normalizeLocationFuzzyRoman(locNorm) || locNorm;
      area = {
        id: generateUuid(),
        nome: cleanLoc,
        construtora: "Sem construtora",
        link_localizacao: "",
        version: 1,
        updated_at: nowIso,
      };
      plannedAreasByKey.set(fuzzy, area);
    }

    const canonicalLocNorm = normalizeArea(area.nome);
    const polyCore = extractPolyCore(cleanPoly) || normalizeText(cleanPoly);
    const sealBatchKey = `${canonicalLocNorm}::${polyCore}::${normalizeSeal(cleanSeal)}`;

    if (pendingSealByBatchKey.has(sealBatchKey)) {
      duplicatePendingAliases.push({ itemKey, batchKey: sealBatchKey });
      continue;
    }

    const entry: PendingSealItem = {
      itemKey,
      cleanLoc,
      cleanPoly,
      cleanSeal,
      dataInicioIso: resolvedStartDate,
      laudoPdfUrl: item.laudo_pdf_url || null,
      sealBatchKey,
      area,
    };
    pendingSealByBatchKey.set(sealBatchKey, entry);
    pendingItems.push(entry);
  }

  // 1. Cria Áreas ausentes em lote
  const missingAreas = Array.from(plannedAreasByKey.values());
  const areaIdRemap = new Map<string, AreaItem>();
  if (missingAreas.length > 0) {
    onProgress?.({
      current: 0,
      total: items.length,
      detail: `Cadastrando ${missingAreas.length} área(s) nova(s)...`,
    });

    const resolvedAreas: AreaItem[] = [];
    if (supabase) {
      const insertAreasChunk = async (chunk: AreaItem[]): Promise<void> => {
        if (chunk.length === 0) return;
        const { data, error } = await supabase
          .from("areas")
          .insert(
            chunk.map((a) => ({
              id: a.id,
              nome: a.nome,
              construtora: a.construtora,
            })),
          )
          .select("*");

        if (!error && Array.isArray(data)) {
          for (const row of data) {
            const mapped: AreaItem = {
              id: String(row.id),
              nome: String(row.nome || ""),
              construtora: String(row.construtora || "Sem construtora"),
              link_localizacao: String(row.link_localizacao || ""),
              version: typeof row.version === "number" ? row.version : 1,
              updated_at: row.updated_at ? String(row.updated_at) : nowIso,
            };
            resolvedAreas.push(mapped);
            const draft = chunk.find(
              (c) =>
                c.id === mapped.id ||
                locationsMatchForChecklistSeed(c.nome, mapped.nome),
            );
            if (draft) areaIdRemap.set(draft.id, mapped);
          }
          return;
        }

        if (error && isUniqueConstraintError(error.message, error.code) && chunk.length > 1) {
          const mid = Math.ceil(chunk.length / 2);
          await insertAreasChunk(chunk.slice(0, mid));
          await insertAreasChunk(chunk.slice(mid));
          return;
        }

        if (error && isUniqueConstraintError(error.message, error.code) && chunk.length === 1) {
          const single = chunk[0];
          const retry = await supabase
            .from("areas")
            .select("*")
            .eq("nome_normalizado", normalizeArea(single.nome))
            .maybeSingle();
          if (retry.data) {
            const mapped: AreaItem = {
              id: String(retry.data.id),
              nome: String(retry.data.nome || single.nome),
              construtora: String(retry.data.construtora || "Sem construtora"),
              link_localizacao: String(retry.data.link_localizacao || ""),
              version: typeof retry.data.version === "number" ? retry.data.version : 1,
              updated_at: retry.data.updated_at ? String(retry.data.updated_at) : nowIso,
            };
            resolvedAreas.push(mapped);
            areaIdRemap.set(single.id, mapped);
            return;
          }
        }

        if (error) {
          lastError = error.message;
        }
      };

      for (let start = 0; start < missingAreas.length; start += 100) {
        await insertAreasChunk(missingAreas.slice(start, start + 100));
        await yieldBatchThread();
      }
    } else {
      for (const a of missingAreas) {
        resolvedAreas.push(a);
        areaIdRemap.set(a.id, a);
      }
    }

    if (resolvedAreas.length > 0) {
      for (const a of resolvedAreas) {
        if (!areasList.some((x) => x.id === a.id)) {
          areasList.push(a);
        }
      }
      await db.areas.bulkPut(resolvedAreas.map(toAreaRecord)).catch(() => {});
    }
  }

  // Atualiza referência real das áreas nos itens pendentes e planeja Poligonais ausentes
  const polysByKey = new Map<string, PoligonalItem>();
  for (const p of polysList) {
    polysByKey.set(`${p.area_id}::${normalizeText(p.poligonal)}`, p);
  }

  const missingPolysMap = new Map<string, PoligonalItem>();
  const activePendingItems: PendingSealItem[] = [];

  for (const pItem of pendingItems) {
    const resolvedArea = pItem.area
      ? areaIdRemap.get(pItem.area.id) ||
        areasList.find((a) => a.id === pItem.area!.id || locationsMatchForChecklistSeed(a.nome, pItem.cleanLoc))
      : undefined;
    if (!resolvedArea) continue;
    pItem.area = resolvedArea;

    const targetPolyNorm = normalizeText(pItem.cleanPoly);
    const targetPolyCore = extractPolyCore(pItem.cleanPoly);
    const existingPoly =
      polysByKey.get(`${resolvedArea.id}::${targetPolyNorm}`) ||
      polysList.find(
        (p) =>
          p.area_id === resolvedArea.id &&
          (normalizeText(p.poligonal) === targetPolyNorm ||
            (targetPolyCore && extractPolyCore(p.poligonal) === targetPolyCore)),
      );

    if (existingPoly) {
      pItem.polyText = existingPoly.poligonal || pItem.cleanPoly;
    } else {
      const missingKey = `${resolvedArea.id}::${targetPolyNorm}`;
      let plannedPoly = missingPolysMap.get(missingKey);
      if (!plannedPoly) {
        plannedPoly = {
          id: generateUuid(),
          area_id: resolvedArea.id,
          localizacao: resolvedArea.nome,
          poligonal: pItem.cleanPoly,
          version: 1,
          updated_at: nowIso,
        };
        missingPolysMap.set(missingKey, plannedPoly);
      }
      pItem.polyText = plannedPoly.poligonal;
    }

    activePendingItems.push(pItem);
  }

  // 2. Cria Poligonais ausentes em lote
  const missingPolys = Array.from(missingPolysMap.values());
  if (missingPolys.length > 0) {
    onProgress?.({
      current: 0,
      total: items.length,
      detail: `Cadastrando ${missingPolys.length} poligonal(is) nova(s)...`,
    });

    const resolvedPolys: PoligonalItem[] = [];
    if (supabase) {
      const insertPolysChunk = async (chunk: PoligonalItem[]): Promise<void> => {
        if (chunk.length === 0) return;
        const { data, error } = await supabase
          .from("poligonais")
          .insert(
            chunk.map((p) => ({
              id: p.id,
              area_id: p.area_id,
              localizacao: p.localizacao,
              poligonal: p.poligonal,
            })),
          )
          .select("*");

        if (!error && Array.isArray(data)) {
          for (const row of data) {
            resolvedPolys.push({
              id: String(row.id),
              area_id: String(row.area_id),
              localizacao: String(row.localizacao || ""),
              poligonal: String(row.poligonal || ""),
              version: typeof row.version === "number" ? row.version : 1,
              updated_at: row.updated_at ? String(row.updated_at) : nowIso,
            });
          }
          return;
        }

        if (error && isUniqueConstraintError(error.message, error.code) && chunk.length > 1) {
          const mid = Math.ceil(chunk.length / 2);
          await insertPolysChunk(chunk.slice(0, mid));
          await insertPolysChunk(chunk.slice(mid));
          return;
        }

        if (error && isUniqueConstraintError(error.message, error.code) && chunk.length === 1) {
          const single = chunk[0];
          const retry = await supabase
            .from("poligonais")
            .select("*")
            .eq("area_id", single.area_id)
            .eq("poligonal_normalizada", normalizeText(single.poligonal))
            .maybeSingle();
          if (retry.data) {
            resolvedPolys.push({
              id: String(retry.data.id),
              area_id: String(retry.data.area_id),
              localizacao: String(retry.data.localizacao || single.localizacao),
              poligonal: String(retry.data.poligonal || single.poligonal),
              version: typeof retry.data.version === "number" ? retry.data.version : 1,
              updated_at: retry.data.updated_at ? String(retry.data.updated_at) : nowIso,
            });
            return;
          }
        }

        if (error) {
          lastError = error.message;
        }
      };

      for (let start = 0; start < missingPolys.length; start += 100) {
        await insertPolysChunk(missingPolys.slice(start, start + 100));
        await yieldBatchThread();
      }
    } else {
      resolvedPolys.push(...missingPolys);
    }

    if (resolvedPolys.length > 0) {
      for (const p of resolvedPolys) {
        if (!polysList.some((x) => x.id === p.id)) polysList.push(p);
        polysByKey.set(`${p.area_id}::${normalizeText(p.poligonal)}`, p);
      }
      await db.poligonais.bulkPut(resolvedPolys.map(toPoligonalRecord)).catch(() => {});
    }
  }

  // 3. Revalida quais selos realmente faltam (caso a área oficial tenha mudado de apelido para nome canônico)
  const sealsToCreate: Array<{ item: PendingSealItem; draftSelo: SeloItem }> = [];
  const createdByBatchKey = new Map<string, SeloItem>();

  for (const pItem of activePendingItems) {
    const area = pItem.area!;
    const polyMatch = polysList.find(
      (p) =>
        p.area_id === area.id &&
        (normalizeText(p.poligonal) === normalizeText(pItem.cleanPoly) ||
          (extractPolyCore(pItem.cleanPoly) &&
            extractPolyCore(p.poligonal) === extractPolyCore(pItem.cleanPoly))),
    );
    const finalPolyText = polyMatch?.poligonal || pItem.polyText || pItem.cleanPoly;

    const existing = findExistingSelo(area.nome, finalPolyText, pItem.cleanSeal, area.id);
    if (existing) {
      reusedSelosCount += 1;
      resolvedByChave.set(pItem.itemKey, existing);
      createdByBatchKey.set(pItem.sealBatchKey, existing);
      continue;
    }

    const draftSelo: SeloItem = {
      id: generateUuid(),
      area_id: area.id,
      numero_selo: pItem.cleanSeal,
      localizacao: area.nome,
      poligonal: finalPolyText,
      data_inicio: pItem.dataInicioIso,
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      laudo_pdf_url: pItem.laudoPdfUrl,
      deleted_at: null,
      version: 1,
      updated_at: nowIso,
    };

    sealsToCreate.push({ item: pItem, draftSelo });
  }

  // 4. Insere selos faltantes em lotes de 100
  const selosToPersistLocal: SeloItem[] = [];
  if (sealsToCreate.length > 0) {
    let processedSeals = 0;

    const handleResolvedCreatedSelo = (
      entry: { item: PendingSealItem; draftSelo: SeloItem },
      resolved: SeloItem,
      wasNewlyInserted: boolean,
    ) => {
      if (wasNewlyInserted) {
        createdSelosCount += 1;
      } else {
        reusedSelosCount += 1;
      }
      selosList.push(resolved);
      registerSeloInIndex(resolved);
      selosToPersistLocal.push(resolved);
      resolvedByChave.set(entry.item.itemKey, resolved);
      createdByBatchKey.set(entry.item.sealBatchKey, resolved);
    };

    if (supabase) {
      const insertSealsChunk = async (
        chunk: Array<{ item: PendingSealItem; draftSelo: SeloItem }>,
      ): Promise<void> => {
        if (chunk.length === 0) return;
        const payloads = chunk.map(({ item, draftSelo }) => ({
          id: draftSelo.id,
          area_id: draftSelo.area_id,
          numero_selo: draftSelo.numero_selo,
          localizacao: draftSelo.localizacao,
          poligonal: draftSelo.poligonal,
          data_inicio: draftSelo.data_inicio,
          data_fim: null,
          status: "em_andamento",
          pendencia: "",
          ...(item.laudoPdfUrl ? { laudo_pdf_url: item.laudoPdfUrl } : {}),
        }));

        const { data, error } = await supabase.from("selos").insert(payloads).select("*");
        if (!error && Array.isArray(data)) {
          const byId = new Map<string, Record<string, unknown>>(
            data.map((r) => [String(r.id), r as unknown as Record<string, unknown>]),
          );
          for (const entry of chunk) {
            const srv = byId.get(entry.draftSelo.id);
            const mapped = srv ? mapRemoteSeloRow(srv, entry.draftSelo) : entry.draftSelo;
            handleResolvedCreatedSelo(entry, mapped, true);
          }
          return;
        }

        if (error && isUniqueConstraintError(error.message, error.code) && chunk.length > 1) {
          const mid = Math.ceil(chunk.length / 2);
          await insertSealsChunk(chunk.slice(0, mid));
          await insertSealsChunk(chunk.slice(mid));
          return;
        }

        if (error && isUniqueConstraintError(error.message, error.code) && chunk.length === 1) {
          const entry = chunk[0];
          const retry = await supabase
            .from("selos")
            .select("*")
            .eq("localizacao_normalizada", normalizeArea(entry.draftSelo.localizacao))
            .eq("numero_selo_normalizado", normalizeSeal(entry.draftSelo.numero_selo))
            .is("deleted_at", null)
            .limit(20);
          const rows = (Array.isArray(retry.data) ? retry.data : []) as Array<
            Record<string, unknown>
          >;
          const draftPolyNorm = normalizeText(entry.draftSelo.poligonal);
          const draftPolyCore = extractPolyCore(entry.draftSelo.poligonal);
          const matchedRow =
            rows.find(
              (r) => normalizeText(String(r.poligonal || "")) === draftPolyNorm,
            ) ||
            rows.find(
              (r) =>
                Boolean(draftPolyCore) &&
                extractPolyCore(String(r.poligonal || "")) === draftPolyCore,
            ) ||
            rows[0];
          if (matchedRow) {
            const mapped = mapRemoteSeloRow(matchedRow, entry.draftSelo);
            handleResolvedCreatedSelo(entry, mapped, false);
            return;
          }
        }

        if (error) {
          lastError = error.message;
        }
      };

      for (let start = 0; start < sealsToCreate.length; start += 100) {
        const chunk = sealsToCreate.slice(start, start + 100);
        await insertSealsChunk(chunk);
        processedSeals += chunk.length;
        onProgress?.({
          current: processedSeals,
          total: sealsToCreate.length,
          detail: `Incluindo selos novos no Checklist (${Math.min(processedSeals, sealsToCreate.length).toLocaleString("pt-BR")}/${sealsToCreate.length.toLocaleString("pt-BR")})...`,
        });
        await yieldBatchThread();
      }
    } else {
      for (const entry of sealsToCreate) {
        handleResolvedCreatedSelo(entry, entry.draftSelo, true);
      }
    }
  }

  for (const alias of duplicatePendingAliases) {
    const resolved = createdByBatchKey.get(alias.batchKey);
    if (resolved) {
      reusedSelosCount += 1;
      resolvedByChave.set(alias.itemKey, resolved);
    }
  }

  if (selosToPersistLocal.length > 0) {
    await db.selos.bulkPut(selosToPersistLocal.map(toSeloRecord)).catch(() => {});
  }

  // 5. Atualiza selo_id em moradores_cpf (local em lote e remoto apenas para os que ainda estão sem selo_id)
  if (!skipMoradoresLink && resolvedByChave.size > 0) {
    const localMoradores = await db.moradores_cpf.toArray().catch(() => []);
    const localUpdates: MoradorCpfItem[] = [];
    const keysNeedingRemoteLink: Array<{ itemKey: string; seloId: string }> = [];

    for (const m of localMoradores) {
      const target = resolvedByChave.get(m.chave_unica);
      if (target && m.selo_id !== target.id) {
        localUpdates.push({ ...m, selo_id: target.id });
        if (!m.selo_id) {
          keysNeedingRemoteLink.push({ itemKey: m.chave_unica, seloId: target.id });
        }
      }
    }

    if (localUpdates.length > 0) {
      await db.moradores_cpf
        .bulkPut(localUpdates.map(toMoradorCpfRecord))
        .catch(() => {});
    }

    if (supabase && keysNeedingRemoteLink.length > 0) {
      const concurrency = 12;
      for (let i = 0; i < keysNeedingRemoteLink.length; i += concurrency) {
        const batch = keysNeedingRemoteLink.slice(i, i + concurrency);
        await Promise.all(
          batch.map(({ itemKey, seloId }) =>
            supabase
              .from("moradores_cpf")
              .update({ selo_id: seloId })
              .eq("chave_unica", itemKey)
              .is("selo_id", null),
          ),
        );
      }
    }
  }

  onProgress?.({
    current: items.length,
    total: items.length,
    detail: "Checklist atualizado.",
  });

  return {
    createdSelosCount,
    reusedSelosCount,
    skippedWithoutDateCount,
    blockedImportCreationCount,
    resolvedByChave,
    errorMessage: lastError,
  };
}


