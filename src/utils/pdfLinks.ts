import { sanitizeExternalUrl } from "../services/checklistClient";

/**
 * Extrai o File ID do Google Drive a partir dos formatos mais comuns de URL:
 * - https://drive.google.com/file/d/<ID>/view?usp=sharing
 * - https://drive.google.com/open?id=<ID>
 * - https://drive.google.com/uc?export=download&id=<ID>
 * - https://docs.google.com/document/d/<ID>/edit
 */
export function extractGoogleDriveFileId(rawUrl: string | null | undefined): string | null {
  const clean = sanitizeExternalUrl(rawUrl);
  if (!clean) return null;

  try {
    const parsed = new URL(clean);
    const host = parsed.hostname.toLowerCase();
    if (host !== "drive.google.com" && host !== "docs.google.com") {
      return null;
    }

    const pathMatch = parsed.pathname.match(/\/d\/([A-Za-z0-9_-]{10,})(?:\/|$)/);
    if (pathMatch?.[1]) {
      return pathMatch[1];
    }

    const idParam = parsed.searchParams.get("id");
    if (idParam && /^[A-Za-z0-9_-]{10,}$/.test(idParam.trim())) {
      return idParam.trim();
    }

    return null;
  } catch {
    return null;
  }
}

/**
 * Normaliza a URL do PDF para abertura externa leve em PC e celular:
 * - No celular, `https://drive.google.com/file/d/<ID>/view` aciona o app nativo do Drive
 *   (Android App Links / iOS Universal Links) ou abre em aba isolada do navegador sem
 *   carregar visualizador PDF em memória (iframe/canvas) dentro do PWA.
 */
export function buildOptimizedPdfOpenUrl(rawUrl: string | null | undefined): string | null {
  const clean = sanitizeExternalUrl(rawUrl);
  if (!clean) return null;

  const driveFileId = extractGoogleDriveFileId(clean);
  if (driveFileId) {
    return `https://drive.google.com/file/d/${driveFileId}/view`;
  }

  return clean;
}
