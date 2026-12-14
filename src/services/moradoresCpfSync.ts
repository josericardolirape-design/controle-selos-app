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
  resolveCanonicalAreaName,
} from "../utils/excelServicosBatch";
import { parsePdfFileVariant } from "../utils/pdfDocumentVersions";
import {
  formatCpfDigits,
  isValidCpfDigits,
  normalizeCpfDigitsWithPad,
} from "../utils/pdfFirstPageReader";
import { normalizeArea, normalizeSeal, normalizeText } from "./checklistClient";

export const MORADORES_CPF_SCHEMA_SQL = `-- Script idempotente para atualizar Selos + Moradores/CPF + Catálogo de Títulos PDF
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

function normalizeLocationFuzzyRoman(locNorm: string): string {
  return locNorm
    .replace(/^\d+\s+/, "")
    .replace(/\biii\b/g, "3")
    .replace(/\bii\b/g, "2")
    .replace(/\biv\b/g, "4")
    .replace(/\bi\b/g, "1")
    .trim();
}

function locationsMatchForChecklistSeed(locA: string, locB: string): boolean {
  const normA = normalizeArea(locA);
  const normB = normalizeArea(locB);
  if (!normA || !normB) return false;
  if (normA === normB) return true;
  const fuzzyA = normalizeLocationFuzzyRoman(normA);
  const fuzzyB = normalizeLocationFuzzyRoman(normB);
  if (fuzzyA && fuzzyB && fuzzyA === fuzzyB) return true;

  const numsA = fuzzyA.match(/\b\d+\b/g) || [];
  const numsB = fuzzyB.match(/\b\d+\b/g) || [];
  if (numsA.length > 0 && numsB.length > 0 && numsA[0] !== numsB[0]) {
    return false;
  }
  if (fuzzyA.length >= 5 && fuzzyB.length >= 5 && (fuzzyA.includes(fuzzyB) || fuzzyB.includes(fuzzyA))) {
    return true;
  }
  return false;
}

export interface EnsureChecklistSelosResult {
  createdSelosCount: number;
  reusedSelosCount: number;
  resolvedByChave: Map<string, SeloItem>;
  errorMessage?: string;
}

/**
 * Garante que selos extraídos das planilhas Excel (ou vinculados via PDF) existam na tabela
 * `public.selos` (página inicial do checklist), criando áreas/poligonais apenas quando ausentes
 * e evitando duplicidades com selos já existentes.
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
  }>;
}): Promise<EnsureChecklistSelosResult> {
  const { supabase, items } = params;
  const resolvedByChave = new Map<string, SeloItem>();
  if (items.length === 0) {
    return { createdSelosCount: 0, reusedSelosCount: 0, resolvedByChave };
  }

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
        fetchAll("areas", "id, legacy_id, nome, construtora, link_localizacao, version, updated_at"),
        fetchAll("poligonais", "id, legacy_id, area_id, localizacao, poligonal, qtd_selos_previstos, version, updated_at"),
        fetchAll("selos", "id, legacy_id, area_id, numero_selo, localizacao, poligonal, data_inicio, data_fim, status, pendencia, laudo_pdf_url, deleted_at, version, updated_at", true),
      ]);
      areasList = areasRaw.map((r) => ({
        id: String(r.id),
        legacy_id: r.legacy_id ? String(r.legacy_id) : null,
        nome: String(r.nome || ""),
        construtora: String(r.construtora || "Sem construtora"),
        link_localizacao: r.link_localizacao ? String(r.link_localizacao) : "",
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
      selosList = selosRaw.map((r) => ({
        id: String(r.id),
        legacy_id: r.legacy_id ? String(r.legacy_id) : null,
        area_id: r.area_id ? String(r.area_id) : null,
        numero_selo: String(r.numero_selo || ""),
        localizacao: String(r.localizacao || ""),
        poligonal: String(r.poligonal || ""),
        data_inicio: String(r.data_inicio || ""),
        data_fim: r.data_fim ? String(r.data_fim) : null,
        status: r.status === "finalizado" ? "finalizado" : "em_andamento",
        pendencia: String(r.pendencia || ""),
        laudo_pdf_url: r.laudo_pdf_url ? String(r.laudo_pdf_url) : null,
        deleted_at: null,
        version: typeof r.version === "number" ? r.version : 1,
        updated_at: r.updated_at ? String(r.updated_at) : undefined,
      }));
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
  let lastError: string | undefined;
  const todayIso = new Date().toISOString().slice(0, 10);

  const findExistingSelo = (loc: string, poly: string, numeroSelo: string): SeloItem | undefined => {
    const targetSeal = normalizeSeal(numeroSelo);
    if (!targetSeal) return undefined;
    const targetPolyCore = extractPolyCore(poly || "");
    return selosList.find((s) => {
      if (s.deleted_at) return false;
      if (normalizeSeal(s.numero_selo) !== targetSeal) return false;
      if (!locationsMatchForChecklistSeed(s.localizacao, loc)) return false;
      const sPolyCore = extractPolyCore(s.poligonal || "");
      if (targetPolyCore && sPolyCore && targetPolyCore !== sPolyCore) return false;
      return true;
    });
  };

  for (const item of items) {
    const cleanLoc = String(item.localizacao || "").trim();
    const cleanPoly = String(item.poligonal || "").trim() || "1";
    const cleanSeal = String(item.numero_selo || "").trim().toUpperCase();
    if (!cleanLoc || !cleanSeal) continue;

    const itemKey =
      item.chave_unica || buildExcelSealMatchKey(cleanLoc, cleanPoly, cleanSeal);
    const existing = findExistingSelo(cleanLoc, cleanPoly, cleanSeal);
    if (existing) {
      reusedSelosCount += 1;
      resolvedByChave.set(itemKey, existing);
      continue;
    }

    // 1. Garante Área
    let area = areasList.find((a) => locationsMatchForChecklistSeed(a.nome, cleanLoc));
    if (!area) {
      const draftArea: AreaItem = {
        id: generateUuid(),
        nome: cleanLoc,
        construtora: "Sem construtora",
        link_localizacao: "",
        version: 1,
        updated_at: new Date().toISOString(),
      };
      if (supabase) {
        const { data: areaData, error: areaErr } = await supabase
          .from("areas")
          .insert({
            id: draftArea.id,
            nome: draftArea.nome,
            construtora: draftArea.construtora,
          })
          .select("*")
          .maybeSingle();
        if (areaErr) {
          const retryArea = await supabase
            .from("areas")
            .select("*")
            .eq("nome_normalizado", normalizeArea(cleanLoc))
            .maybeSingle();
          if (retryArea.data) {
            area = {
              id: String(retryArea.data.id),
              nome: String(retryArea.data.nome || cleanLoc),
              construtora: String(retryArea.data.construtora || "Sem construtora"),
              link_localizacao: String(retryArea.data.link_localizacao || ""),
            };
          } else {
            lastError = areaErr.message;
            continue;
          }
        } else if (areaData) {
          area = {
            id: String(areaData.id),
            nome: String(areaData.nome || cleanLoc),
            construtora: String(areaData.construtora || "Sem construtora"),
            link_localizacao: String(areaData.link_localizacao || ""),
          };
        }
      } else {
        area = draftArea;
      }
      if (area) {
        areasList.push(area);
        await db.areas.put(toAreaRecord(area)).catch(() => {});
      }
    }
    if (!area) continue;

    // 2. Garante Poligonal
    const targetPolyNorm = normalizeText(cleanPoly);
    const targetPolyCore = extractPolyCore(cleanPoly);
    let poly = polysList.find(
      (p) =>
        p.area_id === area!.id &&
        (normalizeText(p.poligonal) === targetPolyNorm ||
          (targetPolyCore && extractPolyCore(p.poligonal) === targetPolyCore)),
    );
    if (!poly) {
      const draftPoly: PoligonalItem = {
        id: generateUuid(),
        area_id: area.id,
        localizacao: area.nome,
        poligonal: cleanPoly,
        version: 1,
        updated_at: new Date().toISOString(),
      };
      if (supabase) {
        const { data: polyData, error: polyErr } = await supabase
          .from("poligonais")
          .insert({
            id: draftPoly.id,
            area_id: draftPoly.area_id,
            localizacao: draftPoly.localizacao,
            poligonal: draftPoly.poligonal,
          })
          .select("*")
          .maybeSingle();
        if (polyErr) {
          const retryPoly = await supabase
            .from("poligonais")
            .select("*")
            .eq("area_id", area.id)
            .eq("poligonal_normalizada", targetPolyNorm)
            .maybeSingle();
          if (retryPoly.data) {
            poly = {
              id: String(retryPoly.data.id),
              area_id: String(retryPoly.data.area_id),
              localizacao: String(retryPoly.data.localizacao || area.nome),
              poligonal: String(retryPoly.data.poligonal || cleanPoly),
            };
          } else {
            lastError = polyErr.message;
            continue;
          }
        } else if (polyData) {
          poly = {
            id: String(polyData.id),
            area_id: String(polyData.area_id),
            localizacao: String(polyData.localizacao || area.nome),
            poligonal: String(polyData.poligonal || cleanPoly),
          };
        }
      } else {
        poly = draftPoly;
      }
      if (poly) {
        polysList.push(poly);
        await db.poligonais.put(toPoligonalRecord(poly)).catch(() => {});
      }
    }
    const finalPolyText = poly?.poligonal || cleanPoly;

    // 3. Insere Selo na página inicial do checklist (public.selos)
    const draftSelo: SeloItem = {
      id: generateUuid(),
      area_id: area.id,
      numero_selo: cleanSeal,
      localizacao: area.nome,
      poligonal: finalPolyText,
      data_inicio: todayIso,
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      laudo_pdf_url: item.laudo_pdf_url || null,
      deleted_at: null,
      version: 1,
      updated_at: new Date().toISOString(),
    };

    let createdSelo: SeloItem | undefined;
    if (supabase) {
      const { data: seloData, error: seloErr } = await supabase
        .from("selos")
        .insert({
          id: draftSelo.id,
          area_id: draftSelo.area_id,
          numero_selo: draftSelo.numero_selo,
          localizacao: draftSelo.localizacao,
          poligonal: draftSelo.poligonal,
          data_inicio: draftSelo.data_inicio,
          data_fim: null,
          status: "em_andamento",
          pendencia: "",
          ...(item.laudo_pdf_url ? { laudo_pdf_url: item.laudo_pdf_url } : {}),
        })
        .select("*")
        .maybeSingle();

      if (seloErr) {
        const retrySelo = await supabase
          .from("selos")
          .select("*")
          .eq("localizacao_normalizada", normalizeArea(draftSelo.localizacao))
          .eq("poligonal_normalizada", normalizeText(draftSelo.poligonal))
          .eq("numero_selo_normalizado", normalizeSeal(draftSelo.numero_selo))
          .is("deleted_at", null)
          .limit(1)
          .maybeSingle();
        if (retrySelo.data) {
          createdSelo = {
            id: String(retrySelo.data.id),
            area_id: retrySelo.data.area_id ? String(retrySelo.data.area_id) : area.id,
            numero_selo: String(retrySelo.data.numero_selo || draftSelo.numero_selo),
            localizacao: String(retrySelo.data.localizacao || draftSelo.localizacao),
            poligonal: String(retrySelo.data.poligonal || draftSelo.poligonal),
            data_inicio: String(retrySelo.data.data_inicio || todayIso),
            data_fim: retrySelo.data.data_fim ? String(retrySelo.data.data_fim) : null,
            status: retrySelo.data.status === "finalizado" ? "finalizado" : "em_andamento",
            pendencia: String(retrySelo.data.pendencia || ""),
            laudo_pdf_url: retrySelo.data.laudo_pdf_url ? String(retrySelo.data.laudo_pdf_url) : null,
            deleted_at: null,
            version: typeof retrySelo.data.version === "number" ? retrySelo.data.version : 1,
            updated_at: retrySelo.data.updated_at ? String(retrySelo.data.updated_at) : undefined,
          };
        } else {
          lastError = seloErr.message;
          continue;
        }
      } else if (seloData) {
        createdSelosCount += 1;
        createdSelo = {
          id: String(seloData.id),
          area_id: seloData.area_id ? String(seloData.area_id) : area.id,
          numero_selo: String(seloData.numero_selo || draftSelo.numero_selo),
          localizacao: String(seloData.localizacao || draftSelo.localizacao),
          poligonal: String(seloData.poligonal || draftSelo.poligonal),
          data_inicio: String(seloData.data_inicio || todayIso),
          data_fim: seloData.data_fim ? String(seloData.data_fim) : null,
          status: seloData.status === "finalizado" ? "finalizado" : "em_andamento",
          pendencia: String(seloData.pendencia || ""),
          laudo_pdf_url: seloData.laudo_pdf_url ? String(seloData.laudo_pdf_url) : null,
          deleted_at: null,
          version: typeof seloData.version === "number" ? seloData.version : 1,
          updated_at: seloData.updated_at ? String(seloData.updated_at) : undefined,
        };
      }
    } else {
      createdSelosCount += 1;
      createdSelo = draftSelo;
    }

    if (createdSelo) {
      selosList.push(createdSelo);
      await db.selos.put(toSeloRecord(createdSelo)).catch(() => {});
      resolvedByChave.set(itemKey, createdSelo);

      // Atualiza selo_id no moradores_cpf local e remoto
      const localMoradores = await db.moradores_cpf
        .where("chave_unica")
        .equals(itemKey)
        .toArray()
        .catch(() => []);
      if (localMoradores.length > 0) {
        await db.moradores_cpf
          .bulkPut(localMoradores.map((m) => toMoradorCpfRecord({ ...m, selo_id: createdSelo!.id })))
          .catch(() => {});
      }
      if (supabase) {
        await supabase
          .from("moradores_cpf")
          .update({ selo_id: createdSelo.id })
          .eq("chave_unica", itemKey)
          .is("selo_id", null);
      }
    }
  }

  return {
    createdSelosCount,
    reusedSelosCount,
    resolvedByChave,
    errorMessage: lastError,
  };
}

