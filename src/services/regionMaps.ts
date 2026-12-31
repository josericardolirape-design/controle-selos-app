import type { SupabaseClient } from "@supabase/supabase-js";
import {
  type ChecklistDexieDB,
  db as defaultDb,
  getMetaValue,
  setMetaValue,
} from "../db/dexieDb";
import type { RegionMapEntry, RegionMapsMap } from "../types/checklist";
import { buildOptimizedPdfOpenUrl } from "../utils/pdfLinks";
import {
  normalizeArea,
  normalizeText,
  sanitizeExternalUrl,
  uploadSeloPdfToDrive,
} from "./checklistClient";

export const REGION_MAPS_CONFIG_KEY = "regiao_mapas_json";
export const REGION_MAPS_DIRTY_META_KEY = "regiao_mapas_dirty";

const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;
const MAX_IMAGE_CANVAS_SIDE = 2000;

function extractPolyCore(poly: string | null | undefined): string {
  const norm = normalizeText(poly || "");
  if (!norm || norm === "*") return "*";
  const withoutWord = norm.replace(/\bpoligonal\b/gi, "").trim();
  const numMatch = withoutWord.match(/^\d+[a-z0-9-]*$/i);
  if (numMatch) return numMatch[0];
  return withoutWord || norm;
}

export function buildRegionMapKey(
  localizacao: string,
  poligonal?: string | null,
): string {
  const areaNorm = normalizeArea(localizacao);
  const rawPoly = String(poligonal || "").trim();
  if (!rawPoly || rawPoly === "*") {
    return `${areaNorm}::*`;
  }
  return `${areaNorm}::${normalizeText(rawPoly)}`;
}

export function normalizeRegionMapOpenUrl(rawUrl: string | null | undefined): string | null {
  return buildOptimizedPdfOpenUrl(rawUrl) || sanitizeExternalUrl(rawUrl);
}

export function parseRegionMapsJson(raw: unknown): RegionMapsMap {
  if (!raw) return {};
  let parsed: unknown = raw;
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) return {};
    try {
      parsed = JSON.parse(trimmed);
    } catch {
      return {};
    }
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    return {};
  }

  const out: RegionMapsMap = {};
  for (const [rawKey, rawVal] of Object.entries(parsed as Record<string, unknown>)) {
    if (!rawVal || typeof rawVal !== "object") continue;
    const item = rawVal as Partial<RegionMapEntry>;
    const cleanUrl = normalizeRegionMapOpenUrl(item.url);
    const loc = String(item.localizacao || "").trim();
    if (!cleanUrl || !loc) continue;

    const poly = String(item.poligonal || "*").trim() || "*";
    const key = buildRegionMapKey(loc, poly) || rawKey;
    const fileType: RegionMapEntry["fileType"] =
      item.fileType === "image" || item.fileType === "link" ? item.fileType : "pdf";

    out[key] = {
      key,
      localizacao: loc,
      poligonal: poly,
      url: cleanUrl,
      fileName: String(item.fileName || "Mapa da Região").trim(),
      fileType,
      updatedAt: String(item.updatedAt || new Date().toISOString()),
    };
  }
  return out;
}

export function resolveRegionMap(
  maps: RegionMapsMap | undefined,
  localizacao: string,
  poligonal?: string | null,
): RegionMapEntry | null {
  if (!maps) return null;
  const areaNorm = normalizeArea(localizacao);
  if (!areaNorm) return null;

  const exactKey = buildRegionMapKey(localizacao, poligonal);
  if (maps[exactKey]) {
    return maps[exactKey];
  }

  const targetCore = extractPolyCore(poligonal);
  const entries = Object.values(maps);

  if (targetCore && targetCore !== "*") {
    const coreMatch = entries.find(
      (entry) =>
        normalizeArea(entry.localizacao) === areaNorm &&
        entry.poligonal !== "*" &&
        extractPolyCore(entry.poligonal) === targetCore,
    );
    if (coreMatch) return coreMatch;
  }

  const areaWideKey = `${areaNorm}::*`;
  if (maps[areaWideKey]) {
    return maps[areaWideKey];
  }

  return null;
}

export function isSupportedRegionMapFile(file: File): "pdf" | "image" | null {
  const mime = String(file.type || "").toLowerCase();
  const name = String(file.name || "").toLowerCase();

  if (mime === "application/pdf" || name.endsWith(".pdf")) {
    return "pdf";
  }
  if (
    mime.startsWith("image/") ||
    /\.(png|jpe?g|webp|gif|bmp)$/i.test(name)
  ) {
    return "image";
  }
  return null;
}

async function convertImageFileToLightweightPdf(file: File): Promise<File> {
  if (typeof document === "undefined" || typeof URL === "undefined") {
    throw new Error("Conversão de imagem indisponível neste ambiente.");
  }

  const objectUrl = URL.createObjectURL(file);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("Não foi possível decodificar a imagem selecionada."));
      el.src = objectUrl;
    });

    const srcW = Math.max(1, img.naturalWidth || img.width || 1);
    const srcH = Math.max(1, img.naturalHeight || img.height || 1);
    const scale = Math.min(1, MAX_IMAGE_CANVAS_SIDE / Math.max(srcW, srcH));
    const targetW = Math.max(1, Math.round(srcW * scale));
    const targetH = Math.max(1, Math.round(srcH * scale));

    const canvas = document.createElement("canvas");
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      throw new Error("Não foi possível preparar a imagem para envio.");
    }
    // Fundo branco evita transparência preta em PNG ao exportar para JPEG
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, targetW, targetH);
    ctx.drawImage(img, 0, 0, targetW, targetH);

    const jpegDataUrl = canvas.toDataURL("image/jpeg", 0.88);
    const { jsPDF } = await import("jspdf");

    const orientation = targetW >= targetH ? "landscape" : "portrait";
    const pxToMm = 0.264583;
    const pageW = Math.max(60, Math.round(targetW * pxToMm * 10) / 10);
    const pageH = Math.max(60, Math.round(targetH * pxToMm * 10) / 10);

    const doc = new jsPDF({
      orientation,
      unit: "mm",
      format: [pageW, pageH],
      compress: true,
    });
    doc.addImage(jpegDataUrl, "JPEG", 0, 0, pageW, pageH, undefined, "MEDIUM");

    const pdfBlob = doc.output("blob");
    const baseName =
      file.name.replace(/\.[^.]+$/, "").trim() || "mapa_regiao";
    return new File([pdfBlob], `${baseName}_mapa.pdf`, {
      type: "application/pdf",
      lastModified: Date.now(),
    });
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

export async function prepareRegionMapFileForDriveUpload(file: File): Promise<{
  uploadFile: File;
  originalType: "pdf" | "image";
  convertedToPdf: boolean;
}> {
  const kind = isSupportedRegionMapFile(file);
  if (!kind) {
    throw new Error("Formato inválido. Selecione uma imagem (PNG, JPG, WEBP) ou arquivo PDF.");
  }
  if (file.size > MAX_UPLOAD_BYTES) {
    throw new Error("O arquivo excede o limite de 25 MB.");
  }
  if (kind === "pdf") {
    return { uploadFile: file, originalType: "pdf", convertedToPdf: false };
  }
  const pdfFile = await convertImageFileToLightweightPdf(file);
  return { uploadFile: pdfFile, originalType: "image", convertedToPdf: true };
}

export async function loadRegionMapsFromDb(
  targetDb: ChecklistDexieDB = defaultDb,
): Promise<RegionMapsMap> {
  const stored = await getMetaValue<unknown>(targetDb, REGION_MAPS_CONFIG_KEY);
  return parseRegionMapsJson(stored);
}

async function persistRegionMapsLocalAndRemote(params: {
  nextMaps: RegionMapsMap;
  supabase: SupabaseClient | null;
  isOnline: boolean;
  targetDb?: ChecklistDexieDB;
}): Promise<{ syncedToSupabase: boolean; warningMessage: string | null }> {
  const targetDb = params.targetDb ?? defaultDb;
  await setMetaValue(targetDb, REGION_MAPS_CONFIG_KEY, params.nextMaps);

  if (!params.supabase || !params.isOnline) {
    await setMetaValue(targetDb, REGION_MAPS_DIRTY_META_KEY, true);
    return {
      syncedToSupabase: false,
      warningMessage:
        "Salvo localmente neste PC e marcado como pendente para sincronizar com o Supabase quando houver conexão.",
    };
  }

  try {
    const { error } = await params.supabase.from("configuracoes_app").upsert(
      {
        key: REGION_MAPS_CONFIG_KEY,
        value: JSON.stringify(params.nextMaps),
      },
      { onConflict: "key" },
    );

    if (error) {
      await setMetaValue(targetDb, REGION_MAPS_DIRTY_META_KEY, true);
      return {
        syncedToSupabase: false,
        warningMessage: `Salvo localmente, mas o Supabase retornou: ${error.message}`,
      };
    }

    await setMetaValue(targetDb, REGION_MAPS_DIRTY_META_KEY, false);
    return { syncedToSupabase: true, warningMessage: null };
  } catch (err) {
    await setMetaValue(targetDb, REGION_MAPS_DIRTY_META_KEY, true);
    return {
      syncedToSupabase: false,
      warningMessage:
        err instanceof Error
          ? `Salvo localmente; falha ao sincronizar: ${err.message}`
          : "Salvo localmente; falha ao sincronizar.",
    };
  }
}

export async function flushPendingRegionMapsToSupabase(params: {
  supabase: SupabaseClient;
  targetDb?: ChecklistDexieDB;
}): Promise<boolean> {
  const targetDb = params.targetDb ?? defaultDb;
  const isDirty = await getMetaValue<boolean>(targetDb, REGION_MAPS_DIRTY_META_KEY);
  if (!isDirty) return false;

  const localMaps = await loadRegionMapsFromDb(targetDb);
  const { error } = await params.supabase.from("configuracoes_app").upsert(
    {
      key: REGION_MAPS_CONFIG_KEY,
      value: JSON.stringify(localMaps),
    },
    { onConflict: "key" },
  );
  if (error) {
    throw new Error(error.message);
  }
  await setMetaValue(targetDb, REGION_MAPS_DIRTY_META_KEY, false);
  return true;
}

export async function uploadAndSaveRegionMap(params: {
  file: File;
  localizacao: string;
  poligonal: string; // "*" para geral ou nome específico
  gasUrl: string;
  supabase: SupabaseClient | null;
  isOnline: boolean;
  targetDb?: ChecklistDexieDB;
}): Promise<{
  entry: RegionMapEntry;
  convertedToPdf: boolean;
  syncedToSupabase: boolean;
  warningMessage: string | null;
}> {
  const locClean = params.localizacao.trim();
  const polyClean = params.poligonal.trim() || "*";
  if (!locClean) {
    throw new Error("Selecione a localização / região antes de enviar o mapa.");
  }

  const prepared = await prepareRegionMapFileForDriveUpload(params.file);
  const uploaded = await uploadSeloPdfToDrive(
    {
      file: prepared.uploadFile,
      localizacao: locClean,
      poligonal: polyClean === "*" ? "Mapa Geral" : polyClean,
      numeroSelo: "MAPA_REGIAO",
      replaceExisting: true,
    },
    params.gasUrl,
  );

  const optimizedUrl =
    normalizeRegionMapOpenUrl(uploaded.fileUrl) || uploaded.fileUrl;
  const key = buildRegionMapKey(locClean, polyClean);
  const entry: RegionMapEntry = {
    key,
    localizacao: locClean,
    poligonal: polyClean,
    url: optimizedUrl,
    fileName: params.file.name,
    fileType: prepared.originalType,
    updatedAt: new Date().toISOString(),
  };

  const targetDb = params.targetDb ?? defaultDb;
  const currentMaps = await loadRegionMapsFromDb(targetDb);
  const nextMaps: RegionMapsMap = {
    ...currentMaps,
    [key]: entry,
  };

  const syncRes = await persistRegionMapsLocalAndRemote({
    nextMaps,
    supabase: params.supabase,
    isOnline: params.isOnline,
    targetDb,
  });

  return {
    entry,
    convertedToPdf: prepared.convertedToPdf,
    syncedToSupabase: syncRes.syncedToSupabase,
    warningMessage: syncRes.warningMessage,
  };
}

export async function saveRegionMapLink(params: {
  url: string;
  localizacao: string;
  poligonal: string;
  fileName?: string;
  supabase: SupabaseClient | null;
  isOnline: boolean;
  targetDb?: ChecklistDexieDB;
}): Promise<{
  entry: RegionMapEntry;
  syncedToSupabase: boolean;
  warningMessage: string | null;
}> {
  const locClean = params.localizacao.trim();
  const polyClean = params.poligonal.trim() || "*";
  if (!locClean) {
    throw new Error("Selecione a localização / região.");
  }
  const cleanUrl = normalizeRegionMapOpenUrl(params.url);
  if (!cleanUrl) {
    throw new Error("Informe um link válido (https://...).");
  }

  const key = buildRegionMapKey(locClean, polyClean);
  const isImgUrl = /\.(png|jpe?g|webp|gif|bmp)(\?|$)/i.test(cleanUrl);
  const isPdfUrl = /\.pdf(\?|$)/i.test(cleanUrl);
  const entry: RegionMapEntry = {
    key,
    localizacao: locClean,
    poligonal: polyClean,
    url: cleanUrl,
    fileName: (params.fileName || "").trim() || "Link do Mapa",
    fileType: isImgUrl ? "image" : isPdfUrl ? "pdf" : "link",
    updatedAt: new Date().toISOString(),
  };

  const targetDb = params.targetDb ?? defaultDb;
  const currentMaps = await loadRegionMapsFromDb(targetDb);
  const nextMaps: RegionMapsMap = {
    ...currentMaps,
    [key]: entry,
  };

  const syncRes = await persistRegionMapsLocalAndRemote({
    nextMaps,
    supabase: params.supabase,
    isOnline: params.isOnline,
    targetDb,
  });

  return {
    entry,
    syncedToSupabase: syncRes.syncedToSupabase,
    warningMessage: syncRes.warningMessage,
  };
}

export async function removeRegionMapEntry(params: {
  key: string;
  supabase: SupabaseClient | null;
  isOnline: boolean;
  targetDb?: ChecklistDexieDB;
}): Promise<{ syncedToSupabase: boolean; warningMessage: string | null }> {
  const targetDb = params.targetDb ?? defaultDb;
  const currentMaps = await loadRegionMapsFromDb(targetDb);
  const nextMaps: RegionMapsMap = { ...currentMaps };
  delete nextMaps[params.key];

  return persistRegionMapsLocalAndRemote({
    nextMaps,
    supabase: params.supabase,
    isOnline: params.isOnline,
    targetDb,
  });
}
