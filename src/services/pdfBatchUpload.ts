import type { SupabaseClient } from "@supabase/supabase-js";
import { db } from "../db/dexieDb";
import type { MoradorCpfItem, SeloItem } from "../types/checklist";
import {
  buildExcelSealMatchKey,
  locationsAliasMatch,
} from "../utils/excelServicosBatch";
import { buildOptimizedPdfOpenUrl } from "../utils/pdfLinks";
import {
  normalizeSeal,
  todayDateBR,
  todayIsoDate,
  uploadSeloPdfToDrive,
} from "./checklistClient";
import {
  catalogPdfTitleInMoradoresCpf,
  ensureChecklistSelosExist,
  parseFlexibleDateToIso,
} from "./moradoresCpfSync";

function extractLogImportDateIso(logRegistro: string | null | undefined): string | null {
  const m = String(logRegistro || "").match(/\[(\d{2}\/\d{2}\/\d{4})/);
  if (!m) return null;
  return parseFlexibleDateToIso(m[1]);
}

export async function lookupExcelDataInicioForSeal(
  localizacao: string,
  numeroSelo: string,
): Promise<string | null> {
  try {
    const targetSeal = normalizeSeal(numeroSelo);
    if (!targetSeal) return null;
    const todayIso = todayIsoDate();
    const todayBr = todayDateBR();
    const rows = await db.servicos_selos
      .filter(
        (r) =>
          normalizeSeal(r.seloConcatenado || `${r.colunaI || ""}${r.colunaJ || ""}`) ===
          targetSeal,
      )
      .toArray();
    for (const r of rows) {
      const rawDate = String(r.dataRegistro || "").trim();
      if (!rawDate || rawDate === todayBr) continue;
      const iso = parseFlexibleDateToIso(rawDate);
      if (!iso || iso >= todayIso) continue;
      const logImportIso = extractLogImportDateIso(r.logRegistro);
      // Rejeita data igual à data do próprio log de importação (evita fallback todayStr ou =HOJE() do Excel)
      if (logImportIso && iso === logImportIso) continue;
      if (
        locationsAliasMatch(r.localizacaoTratada || r.colunaG || "", localizacao)
      ) {
        return iso;
      }
    }
  } catch {
    // fallback to default
  }
  return null;
}

export interface PdfBatchUploadItem {
  id: string;
  file: File;
  targetSelo: SeloItem;
  cpfDigits?: string;
  proprietario?: string;
}

export type PdfBatchUploadItemStatus =
  | "pendente"
  | "enviando"
  | "enviado"
  | "ignorado_existente"
  | "erro"
  | "cancelado";

export interface PdfBatchItemProgress {
  id: string;
  status: PdfBatchUploadItemStatus;
  fileUrl?: string;
  errorMessage?: string;
}

export interface PdfBatchUploadSummary {
  total: number;
  uploadedCount: number;
  skippedExistingCount: number;
  createdSelosCount?: number;
  errorCount: number;
  aborted: boolean;
  needsDriveAuth: boolean;
  driveErrorDetail?: string;
}

function formatDriveUploadError(err: unknown): {
  message: string;
  needsDriveAuth: boolean;
  rawDetail?: string;
} {
  const raw = err instanceof Error ? err.message : String(err || "Erro ao enviar PDF.");
  const lower = raw.toLowerCase();
  const errCode = String((err as { code?: unknown })?.code || "");

  if (errCode === "gas_auth_required") {
    return {
      message:
        "A implantação do Apps Script pediu login. Configure 'Executar como: Eu' e 'Quem pode acessar: Qualquer pessoa' em Gerenciar implantações > Editar > Nova versão.",
      needsDriveAuth: true,
      rawDetail: raw,
    };
  }

  if (
    lower.includes("driveapp") ||
    lower.includes("permission") ||
    lower.includes("permiss") ||
    lower.includes("authorization") ||
    lower.includes("autoriza")
  ) {
    return {
      message:
        `Apps Script sem permissão de gravação no Google Drive (${raw}). Confirme 'Executar como: Eu', execute 'autorizarDrive' com a conta dona da planilha e republique em Gerenciar implantações > Editar > Nova versão (ou atualize a URL /exec se gerou uma Nova implantação).`,
      needsDriveAuth: true,
      rawDetail: raw,
    };
  }
  return {
    message: raw,
    needsDriveAuth: false,
  };
}

/**
 * Envia os laudos PDF estritamente 1 por vez para o Google Drive via GAS,
 * liberando a memória do buffer base64 após cada arquivo e gravando apenas a URL
 * otimizada (`laudo_pdf_url`) no Supabase e no IndexedDB local.
 */
export async function executeSequentialPdfBatchUpload(params: {
  items: PdfBatchUploadItem[];
  gasUrl: string;
  supabase: SupabaseClient | null;
  skipExisting?: boolean;
  replaceDriveDuplicate?: boolean;
  shouldAbort?: () => boolean;
  onProgress?: (progress: PdfBatchItemProgress, index: number, total: number) => void;
}): Promise<PdfBatchUploadSummary> {
  const {
    items,
    gasUrl,
    supabase,
    skipExisting = true,
    replaceDriveDuplicate = true,
    shouldAbort,
    onProgress,
  } = params;

  let uploadedCount = 0;
  let skippedExistingCount = 0;
  let createdSelosCount = 0;
  let errorCount = 0;
  let aborted = false;
  let needsDriveAuth = false;
  let driveErrorDetail: string | undefined;
  let consecutiveDriveAuthErrors = 0;
  const processedTargetSeloIds = new Set<string>();
  const resolvedSeloByTempId = new Map<string, SeloItem>();

  for (let i = 0; i < items.length; i += 1) {
    const item = items[i];
    if ((shouldAbort && shouldAbort()) || (consecutiveDriveAuthErrors >= 3 && uploadedCount === 0)) {
      aborted = true;
      onProgress?.({ id: item.id, status: "cancelado" }, i, items.length);
      continue;
    }

    let resolvedSelo = item.targetSelo;
    if (resolvedSelo.id.startsWith("pending-excel::")) {
      const cached = resolvedSeloByTempId.get(resolvedSelo.id);
      if (cached) {
        resolvedSelo = cached;
      } else {
        onProgress?.({ id: item.id, status: "enviando" }, i, items.length);
        try {
          const tempKey =
            resolvedSelo.id.replace(/^pending-excel::/, "") ||
            buildExcelSealMatchKey(
              resolvedSelo.localizacao,
              resolvedSelo.poligonal || "1",
              resolvedSelo.numero_selo,
            );
          const visitDateIso = await lookupExcelDataInicioForSeal(
            resolvedSelo.localizacao,
            resolvedSelo.numero_selo,
          );
          const seedRes = await ensureChecklistSelosExist({
            supabase,
            items: [
              {
                localizacao: resolvedSelo.localizacao,
                poligonal: resolvedSelo.poligonal || "1",
                numero_selo: resolvedSelo.numero_selo,
                chave_unica: tempKey,
                cpf_digits: item.cpfDigits,
                data_inicio: visitDateIso,
              },
            ],
          });
          createdSelosCount += seedRes.createdSelosCount;
          const createdOrFound =
            seedRes.resolvedByChave.get(tempKey) ||
            Array.from(seedRes.resolvedByChave.values())[0];
          if (!createdOrFound) {
            throw new Error(
              seedRes.errorMessage ||
                (seedRes.skippedWithoutDateCount > 0
                  ? `O selo ${resolvedSelo.numero_selo} não foi criado porque a planilha não informa uma data de visita válida.`
                  : `Não foi possível criar o selo ${resolvedSelo.numero_selo} (${resolvedSelo.localizacao}) na página inicial.`),
            );
          }
          resolvedSeloByTempId.set(item.targetSelo.id, createdOrFound);
          resolvedSelo = createdOrFound;
        } catch (err) {
          errorCount += 1;
          onProgress?.(
            {
              id: item.id,
              status: "erro",
              errorMessage:
                err instanceof Error ? err.message : "Erro ao criar selo no Checklist.",
            },
            i,
            items.length,
          );
          continue;
        }
      }
    }

    if (processedTargetSeloIds.has(resolvedSelo.id)) {
      errorCount += 1;
      onProgress?.(
        {
          id: item.id,
          status: "erro",
          errorMessage: `Conflito no lote: outro PDF já foi vinculado ao selo ${resolvedSelo.numero_selo} (${resolvedSelo.localizacao}) nesta execução.`,
        },
        i,
        items.length,
      );
      continue;
    }

    const existingUrl = String(resolvedSelo.laudo_pdf_url || "").trim();
    if (skipExisting && existingUrl) {
      skippedExistingCount += 1;
      onProgress?.(
        {
          id: item.id,
          status: "ignorado_existente",
          fileUrl: existingUrl,
        },
        i,
        items.length,
      );
      continue;
    }

    processedTargetSeloIds.add(resolvedSelo.id);
    onProgress?.({ id: item.id, status: "enviando" }, i, items.length);

    try {
      const uploaded = await uploadSeloPdfToDrive(
        {
          file: item.file,
          localizacao: resolvedSelo.localizacao,
          poligonal: resolvedSelo.poligonal,
          numeroSelo: resolvedSelo.numero_selo,
          replaceExisting: replaceDriveDuplicate,
        },
        gasUrl,
      );

      const optimizedUrl =
        buildOptimizedPdfOpenUrl(uploaded.fileUrl) || uploaded.fileUrl;

      let updatedVersion = (resolvedSelo.version ?? 1) + 1;
      let updatedAt = new Date().toISOString();

      if (supabase) {
        const { data: updatedRow, error: supErr } = await supabase
          .from("selos")
          .update({ laudo_pdf_url: optimizedUrl })
          .eq("id", resolvedSelo.id)
          .select("id, laudo_pdf_url, version, updated_at")
          .single();

        if (supErr) {
          throw new Error(
            supErr.message.includes("laudo_pdf_url")
              ? "Coluna laudo_pdf_url não encontrada no Supabase. Execute a atualização de schema."
              : `PDF enviado ao Drive, mas falhou ao salvar no Supabase: ${supErr.message}`,
          );
        }

        if (updatedRow) {
          if (typeof updatedRow.version === "number") {
            updatedVersion = updatedRow.version;
          }
          if (typeof updatedRow.updated_at === "string") {
            updatedAt = updatedRow.updated_at;
          }
        }
      }

      await db.selos.update(resolvedSelo.id, {
        laudo_pdf_url: optimizedUrl,
        version: updatedVersion,
        updated_at: updatedAt,
      });

      await catalogPdfTitleInMoradoresCpf({
        supabase,
        selo: resolvedSelo,
        fileName: item.file.name,
        fileUrl: optimizedUrl,
        cpfDigits: item.cpfDigits,
        proprietario: item.proprietario,
      }).catch(() => {});

      uploadedCount += 1;
      consecutiveDriveAuthErrors = 0;
      onProgress?.(
        {
          id: item.id,
          status: "enviado",
          fileUrl: optimizedUrl,
        },
        i,
        items.length,
      );
    } catch (err) {
      errorCount += 1;
      const formatted = formatDriveUploadError(err);
      if (formatted.needsDriveAuth) {
        needsDriveAuth = true;
        consecutiveDriveAuthErrors += 1;
        if (!driveErrorDetail && formatted.rawDetail) {
          driveErrorDetail = formatted.rawDetail;
        }
      } else {
        consecutiveDriveAuthErrors = 0;
      }
      onProgress?.(
        {
          id: item.id,
          status: "erro",
          errorMessage: formatted.message,
        },
        i,
        items.length,
      );
    }
  }

  return {
    total: items.length,
    uploadedCount,
    skippedExistingCount,
    createdSelosCount,
    errorCount,
    aborted,
    needsDriveAuth,
    driveErrorDetail,
  };
}

function normalizePdfUrlKey(url: string | null | undefined): string {
  return String(url || "").trim().toLowerCase().replace(/\/+$/, "");
}

/**
 * Remove o vínculo `laudo_pdf_url` de um selo no Supabase e no cache local Dexie
 * e, opcionalmente, limpa `pdf_url`/`pdf_titulo` correspondentes em `moradores_cpf`
 * para o mesmo selo (evitando sobras órfãs após desvincular).
 */
export async function unlinkSeloPdfUrl(params: {
  selo: SeloItem;
  supabase: SupabaseClient | null;
  moradoresCpf?: MoradorCpfItem[];
  clearAllMoradoresOnSeal?: boolean;
}): Promise<{ clearedMoradoresCount: number }> {
  const { selo, supabase, moradoresCpf = [], clearAllMoradoresOnSeal = false } = params;
  const previousUrlNorm = normalizePdfUrlKey(selo.laudo_pdf_url);
  let updatedVersion = (selo.version ?? 1) + 1;
  let updatedAt = new Date().toISOString();

  if (supabase) {
    const { data, error } = await supabase
      .from("selos")
      .update({ laudo_pdf_url: null })
      .eq("id", selo.id)
      .select("id, version, updated_at")
      .single();

    if (error) {
      throw new Error(`Falha ao desvincular PDF no Supabase: ${error.message}`);
    }
    if (data) {
      if (typeof data.version === "number") updatedVersion = data.version;
      if (typeof data.updated_at === "string") updatedAt = data.updated_at;
    }
  }

  await db.selos.update(selo.id, {
    laudo_pdf_url: null,
    version: updatedVersion,
    updated_at: updatedAt,
  });

  const moradoresToClear = moradoresCpf.filter((m) => {
    if (!m.id || m.selo_id !== selo.id) return false;
    const hasPdfData = Boolean(
      (m.pdf_url || "").trim() ||
        (m.pdf_titulo || "").trim() ||
        (m.pdf_titulo_base || "").trim(),
    );
    if (!hasPdfData) return false;
    if (clearAllMoradoresOnSeal) return true;
    if (!previousUrlNorm) return false;
    return normalizePdfUrlKey(m.pdf_url) === previousUrlNorm;
  });

  let clearedMoradoresCount = 0;
  for (const m of moradoresToClear) {
    if (supabase) {
      const { error } = await supabase
        .from("moradores_cpf")
        .update({
          pdf_url: "",
          pdf_titulo: "",
          pdf_titulo_base: "",
        })
        .eq("id", m.id);
      if (error) {
        console.warn(`Aviso ao limpar PDF em moradores_cpf (${m.id}): ${error.message}`);
      }
    }
    await db.moradores_cpf
      .update(m.id, {
        pdf_url: "",
        pdf_titulo: "",
        pdf_titulo_base: "",
        updated_at: updatedAt,
      })
      .catch(() => {});
    clearedMoradoresCount += 1;
  }

  return { clearedMoradoresCount };
}

export interface BatchUnlinkPdfResult {
  unlinkedSelosCount: number;
  clearedMoradoresCount: number;
  errors: Array<{ seloId: string; numeroSelo: string; message: string }>;
}

/**
 * Desvincula PDFs em lote de uma lista de selos (com concorrência controlada)
 * no Supabase e no cache local Dexie, preparando o app para reenvio limpo.
 * Nunca apaga selos, serviços, adições/supressões ou cadastros de moradores.
 */
export async function unlinkSeloPdfUrlsBatch(params: {
  selos: SeloItem[];
  supabase: SupabaseClient | null;
  moradoresCpf?: MoradorCpfItem[];
  clearAllMoradoresOnSeal?: boolean;
  concurrency?: number;
  onProgress?: (done: number, total: number, currentSelo: SeloItem) => void;
}): Promise<BatchUnlinkPdfResult> {
  const {
    selos,
    supabase,
    moradoresCpf = [],
    clearAllMoradoresOnSeal = false,
    concurrency = 6,
    onProgress,
  } = params;

  const uniqueSelos = Array.from(
    new Map(selos.filter((s) => Boolean(s?.id)).map((s) => [s.id, s])).values(),
  );
  const total = uniqueSelos.length;
  let unlinkedSelosCount = 0;
  let clearedMoradoresCount = 0;
  const errors: Array<{ seloId: string; numeroSelo: string; message: string }> = [];

  if (total === 0) {
    return { unlinkedSelosCount, clearedMoradoresCount, errors };
  }

  let nextIndex = 0;
  let completed = 0;
  const workerCount = Math.max(1, Math.min(concurrency, total));

  const workers = Array.from({ length: workerCount }, async () => {
    while (nextIndex < total) {
      const currentIdx = nextIndex++;
      const selo = uniqueSelos[currentIdx];
      try {
        const res = await unlinkSeloPdfUrl({
          selo,
          supabase,
          moradoresCpf,
          clearAllMoradoresOnSeal,
        });
        unlinkedSelosCount += 1;
        clearedMoradoresCount += res.clearedMoradoresCount;
      } catch (err) {
        errors.push({
          seloId: selo.id,
          numeroSelo: selo.numero_selo,
          message: err instanceof Error ? err.message : "Erro ao desvincular PDF.",
        });
      } finally {
        completed += 1;
        onProgress?.(completed, total, selo);
      }
    }
  });

  await Promise.all(workers);
  return { unlinkedSelosCount, clearedMoradoresCount, errors };
}

/**
 * Converte em lote links antigos do Google Drive para o formato leve `/file/d/<ID>/view`
 * no Supabase e no IndexedDB local.
 */
export async function optimizeSeloPdfUrlsBatch(params: {
  items: Array<{ selo: SeloItem; optimizedUrl: string }>;
  supabase: SupabaseClient | null;
}): Promise<number> {
  const { items, supabase } = params;
  let updatedCount = 0;

  for (const { selo, optimizedUrl } of items) {
    if (!optimizedUrl) continue;
    let updatedVersion = (selo.version ?? 1) + 1;
    let updatedAt = new Date().toISOString();

    if (supabase) {
      const { data, error } = await supabase
        .from("selos")
        .update({ laudo_pdf_url: optimizedUrl })
        .eq("id", selo.id)
        .select("id, version, updated_at")
        .single();

      if (error) {
        throw new Error(
          `Erro ao otimizar link do selo ${selo.numero_selo}: ${error.message}`,
        );
      }
      if (data) {
        if (typeof data.version === "number") updatedVersion = data.version;
        if (typeof data.updated_at === "string") updatedAt = data.updated_at;
      }
    }

    await db.selos.update(selo.id, {
      laudo_pdf_url: optimizedUrl,
      version: updatedVersion,
      updated_at: updatedAt,
    });
    updatedCount += 1;
  }

  return updatedCount;
}

export interface SupabaseSeloPdfDiagnostic {
  checkedAt: string;
  supabaseConfigured: boolean;
  hasLaudoPdfColumn: boolean;
  totalSelosRemote: number;
  remoteWithPdfCount: number;
  localWithPdfCount: number;
  errorMessage?: string;
  sampleRemoteLinked: Array<{
    id: string;
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    laudo_pdf_url: string;
  }>;
}

/**
 * Consulta diretamente o Supabase para responder:
 * 1) A coluna `laudo_pdf_url` existe na tabela `selos`?
 * 2) Quantos selos no servidor realmente possuem PDF salvo (`remoteWithPdfCount`) vs local?
 */
export async function diagnoseSupabaseSeloPdfLinks(params: {
  supabase: SupabaseClient | null;
  localSelos: SeloItem[];
}): Promise<SupabaseSeloPdfDiagnostic> {
  const { supabase, localSelos } = params;
  const localWithPdfCount = localSelos.filter(
    (s) => !s.deleted_at && Boolean(String(s.laudo_pdf_url || "").trim()),
  ).length;

  const base: SupabaseSeloPdfDiagnostic = {
    checkedAt: new Date().toISOString(),
    supabaseConfigured: Boolean(supabase),
    hasLaudoPdfColumn: true,
    totalSelosRemote: 0,
    remoteWithPdfCount: 0,
    localWithPdfCount,
    sampleRemoteLinked: [],
  };

  if (!supabase) {
    return {
      ...base,
      hasLaudoPdfColumn: false,
      errorMessage: "Supabase não configurado neste dispositivo.",
    };
  }

  try {
    const totalRes = await supabase
      .from("selos")
      .select("id", { count: "exact", head: true })
      .is("deleted_at", null);

    if (totalRes.error) {
      return {
        ...base,
        errorMessage: `Falha ao consultar tabela selos no Supabase: ${totalRes.error.message}`,
      };
    }

    const totalSelosRemote = Number(totalRes.count ?? 0);

    const pdfRes = await supabase
      .from("selos")
      .select("id, numero_selo, localizacao, poligonal, laudo_pdf_url", {
        count: "exact",
      })
      .is("deleted_at", null)
      .not("laudo_pdf_url", "is", null)
      .neq("laudo_pdf_url", "")
      .limit(25);

    if (pdfRes.error) {
      const msg = String(pdfRes.error.message || "");
      const missingCol =
        /laudo_pdf_url/i.test(msg) &&
        (/does not exist/i.test(msg) ||
          /não existe/i.test(msg) ||
          /schema cache/i.test(msg) ||
          /42703/.test(String(pdfRes.error.code || "")));
      return {
        ...base,
        totalSelosRemote,
        hasLaudoPdfColumn: !missingCol,
        errorMessage: missingCol
          ? "A coluna 'laudo_pdf_url' não existe na tabela 'public.selos' do Supabase."
          : `Erro ao consultar laudo_pdf_url: ${msg}`,
      };
    }

    const rows = Array.isArray(pdfRes.data) ? pdfRes.data : [];
    const remoteWithPdfCount =
      typeof pdfRes.count === "number" ? pdfRes.count : rows.length;

    return {
      ...base,
      totalSelosRemote,
      remoteWithPdfCount,
      hasLaudoPdfColumn: true,
      sampleRemoteLinked: rows.map((r) => ({
        id: String(r.id),
        numero_selo: String(r.numero_selo || ""),
        localizacao: String(r.localizacao || ""),
        poligonal: String(r.poligonal || ""),
        laudo_pdf_url: String(r.laudo_pdf_url || ""),
      })),
    };
  } catch (err) {
    return {
      ...base,
      errorMessage:
        err instanceof Error ? err.message : "Erro ao verificar Supabase.",
    };
  }
}

/**
 * Grava no Supabase e no IndexedDB local os links de PDFs que já foram
 * enviados ao Google Drive em outra sessão/PC, sem precisar reenviar o arquivo.
 */
export async function linkExistingDrivePdfsToSelosBatch(params: {
  items: Array<{
    selo: SeloItem;
    fileUrl: string;
    fileName?: string;
    cpfDigits?: string;
    proprietario?: string;
  }>;
  supabase: SupabaseClient | null;
}): Promise<{
  updatedCount: number;
  createdSelosCount: number;
  errorCount: number;
  errors: string[];
}> {
  const { items, supabase } = params;
  let updatedCount = 0;
  let createdSelosCount = 0;
  let errorCount = 0;
  const errors: string[] = [];
  const seenSeloIds = new Set<string>();
  const resolvedSeloByTempId = new Map<string, SeloItem>();

  for (const { selo, fileUrl, fileName, cpfDigits, proprietario } of items) {
    const optimizedUrl = buildOptimizedPdfOpenUrl(fileUrl) || String(fileUrl || "").trim();
    if (!optimizedUrl) continue;

    try {
      let resolvedSelo = selo;
      if (resolvedSelo.id.startsWith("pending-excel::")) {
        const cached = resolvedSeloByTempId.get(resolvedSelo.id);
        if (cached) {
          resolvedSelo = cached;
        } else {
          const tempKey =
            resolvedSelo.id.replace(/^pending-excel::/, "") ||
            buildExcelSealMatchKey(
              resolvedSelo.localizacao,
              resolvedSelo.poligonal || "1",
              resolvedSelo.numero_selo,
            );
          const visitDateIso = await lookupExcelDataInicioForSeal(
            resolvedSelo.localizacao,
            resolvedSelo.numero_selo,
          );
          const seedRes = await ensureChecklistSelosExist({
            supabase,
            items: [
              {
                localizacao: resolvedSelo.localizacao,
                poligonal: resolvedSelo.poligonal || "1",
                numero_selo: resolvedSelo.numero_selo,
                chave_unica: tempKey,
                cpf_digits: cpfDigits,
                data_inicio: visitDateIso,
              },
            ],
          });
          createdSelosCount += seedRes.createdSelosCount;
          const createdOrFound =
            seedRes.resolvedByChave.get(tempKey) ||
            Array.from(seedRes.resolvedByChave.values())[0];
          if (!createdOrFound) {
            throw new Error(
              seedRes.errorMessage ||
                (seedRes.skippedWithoutDateCount > 0
                  ? `O selo ${resolvedSelo.numero_selo} não foi vinculado porque a planilha não informa uma data de visita válida.`
                  : `Não foi possível criar o selo ${resolvedSelo.numero_selo} (${resolvedSelo.localizacao}).`),
            );
          }
          resolvedSeloByTempId.set(selo.id, createdOrFound);
          resolvedSelo = createdOrFound;
        }
      }

      if (seenSeloIds.has(resolvedSelo.id)) continue;
      seenSeloIds.add(resolvedSelo.id);

      let updatedVersion = (resolvedSelo.version ?? 1) + 1;
      let updatedAt = new Date().toISOString();

      if (supabase) {
        const { data, error } = await supabase
          .from("selos")
          .update({ laudo_pdf_url: optimizedUrl })
          .eq("id", resolvedSelo.id)
          .select("id, version, updated_at")
          .single();

        if (error) {
          throw new Error(
            /laudo_pdf_url/i.test(error.message)
              ? "Coluna 'laudo_pdf_url' ausente no Supabase. Execute o comando SQL antes de vincular."
              : error.message,
          );
        }
        if (data) {
          if (typeof data.version === "number") updatedVersion = data.version;
          if (typeof data.updated_at === "string") updatedAt = data.updated_at;
        }
      }

      await db.selos.update(resolvedSelo.id, {
        laudo_pdf_url: optimizedUrl,
        version: updatedVersion,
        updated_at: updatedAt,
      });

      if (fileName) {
        await catalogPdfTitleInMoradoresCpf({
          supabase,
          selo: resolvedSelo,
          fileName,
          fileUrl: optimizedUrl,
          cpfDigits,
          proprietario,
        }).catch(() => {});
      }

      updatedCount += 1;
    } catch (err) {
      errorCount += 1;
      errors.push(
        `${selo.numero_selo} (${selo.localizacao}): ${
          err instanceof Error ? err.message : "Falha ao vincular"
        }`,
      );
    }
  }

  return { updatedCount, createdSelosCount, errorCount, errors };
}

