import type { SupabaseClient } from "@supabase/supabase-js";
import { db } from "../db/dexieDb";
import type { SeloItem } from "../types/checklist";
import { buildOptimizedPdfOpenUrl } from "../utils/pdfLinks";
import { uploadSeloPdfToDrive } from "./checklistClient";

export interface PdfBatchUploadItem {
  id: string;
  file: File;
  targetSelo: SeloItem;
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
  errorCount: number;
  aborted: boolean;
  needsDriveAuth: boolean;
}

function formatDriveUploadError(err: unknown): { message: string; needsDriveAuth: boolean } {
  const raw = err instanceof Error ? err.message : String(err || "Erro ao enviar PDF.");
  const lower = raw.toLowerCase();
  if (
    lower.includes("driveapp") ||
    lower.includes("permission") ||
    lower.includes("permiss") ||
    lower.includes("authorization") ||
    lower.includes("autoriza")
  ) {
    return {
      message:
        "Apps Script sem permissão para o Google Drive. Execute a função 'autorizarDrive' no editor do Apps Script e publique uma nova versão.",
      needsDriveAuth: true,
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
  let errorCount = 0;
  let aborted = false;
  let needsDriveAuth = false;
  const processedTargetSeloIds = new Set<string>();

  for (let i = 0; i < items.length; i += 1) {
    const item = items[i];
    if (shouldAbort && shouldAbort()) {
      aborted = true;
      onProgress?.({ id: item.id, status: "cancelado" }, i, items.length);
      continue;
    }

    if (processedTargetSeloIds.has(item.targetSelo.id)) {
      errorCount += 1;
      onProgress?.(
        {
          id: item.id,
          status: "erro",
          errorMessage: `Conflito no lote: outro PDF já foi vinculado ao selo ${item.targetSelo.numero_selo} (${item.targetSelo.localizacao}) nesta execução.`,
        },
        i,
        items.length,
      );
      continue;
    }

    const existingUrl = String(item.targetSelo.laudo_pdf_url || "").trim();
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

    processedTargetSeloIds.add(item.targetSelo.id);
    onProgress?.({ id: item.id, status: "enviando" }, i, items.length);

    try {
      const uploaded = await uploadSeloPdfToDrive(
        {
          file: item.file,
          localizacao: item.targetSelo.localizacao,
          poligonal: item.targetSelo.poligonal,
          numeroSelo: item.targetSelo.numero_selo,
          replaceExisting: replaceDriveDuplicate,
        },
        gasUrl,
      );

      const optimizedUrl =
        buildOptimizedPdfOpenUrl(uploaded.fileUrl) || uploaded.fileUrl;

      let updatedVersion = (item.targetSelo.version ?? 1) + 1;
      let updatedAt = new Date().toISOString();

      if (supabase) {
        const { data: updatedRow, error: supErr } = await supabase
          .from("selos")
          .update({ laudo_pdf_url: optimizedUrl })
          .eq("id", item.targetSelo.id)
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

      await db.selos.update(item.targetSelo.id, {
        laudo_pdf_url: optimizedUrl,
        version: updatedVersion,
        updated_at: updatedAt,
      });

      uploadedCount += 1;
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
    errorCount,
    aborted,
    needsDriveAuth,
  };
}

/**
 * Remove o vínculo `laudo_pdf_url` de um selo no Supabase e no cache local Dexie
 * (usado na Auditoria dos PDFs já enviados para limpar atribuições duplicadas ou erradas).
 */
export async function unlinkSeloPdfUrl(params: {
  selo: SeloItem;
  supabase: SupabaseClient | null;
}): Promise<void> {
  const { selo, supabase } = params;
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
