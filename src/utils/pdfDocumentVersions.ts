/**
 * Identifica variantes do MESMO laudo PDF pelo nome do arquivo:
 *
 * - Cópia automática: sufixo sem zero à esquerda, ex.: `Laudo (1).pdf`, `Laudo (2).pdf`
 *   (gerado pelo navegador/Google Drive ao baixar ou enviar o mesmo arquivo de novo),
 *   ou prefixo `Cópia de ` / `Copy of ` criado pelo Google Drive.
 * - Versão real: sufixo com zero à esquerda, ex.: `Laudo (01).pdf`, `Laudo (02).pdf`
 *   (revisões do documento emitidas de propósito).
 *
 * Só o nome do arquivo é usado — nada de CPF ou leitura do conteúdo (OCR).
 */

export type PdfFileVariantKind = "original" | "copia" | "versao";

export interface PdfFileVariantInfo {
  /** Nome do arquivo sem os sufixos de cópia/versão (mantém a extensão .pdf). */
  baseFileName: string;
  kind: PdfFileVariantKind;
  /** Número da versão real: `(02)` -> 2. `null` quando o nome não traz versão. */
  versionNumber: number | null;
  /** Texto da versão como está no nome, ex.: "02". */
  versionLabel: string | null;
  /** Índice da cópia automática: `(1)` -> 1. `null` quando não é cópia. */
  copyIndex: number | null;
  /** Rótulo curto para a tela, ex.: "Original", "Versão 02", "Cópia (1)". */
  label: string;
}

const TRAILING_PAREN_NUMBER = /^(.*?)[\s_-]*\((\d{1,3})\)[\s_-]*$/;
const COPY_PREFIX = /^(?:c[oó]pia\s+de|copy\s+of)\s+/i;

function normalizeKeyPart(value: string): string {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^\p{L}\p{N}\s]/gu, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

export function parsePdfFileVariant(fileName: string): PdfFileVariantInfo {
  const raw = String(fileName || "").trim();
  const extMatch = raw.match(/\.pdf$/i);
  const ext = extMatch ? extMatch[0] : "";
  let stem = ext ? raw.slice(0, -ext.length).trim() : raw;

  let versionNumber: number | null = null;
  let versionLabel: string | null = null;
  let copyIndex: number | null = null;

  // Aceita combinações como "Laudo (02) (1).pdf" (cópia automática da versão 02)
  for (let guard = 0; guard < 4; guard += 1) {
    const m = stem.match(TRAILING_PAREN_NUMBER);
    if (!m || !m[1].trim()) break;
    const digits = m[2];
    const isRealVersion = /^0\d+$/.test(digits);
    if (isRealVersion) {
      if (versionNumber !== null) break;
      versionNumber = Number(digits);
      versionLabel = digits;
    } else {
      if (copyIndex !== null) break;
      copyIndex = Number(digits);
    }
    stem = m[1].trim();
  }

  if (COPY_PREFIX.test(stem)) {
    const withoutPrefix = stem.replace(COPY_PREFIX, "").trim();
    if (withoutPrefix) {
      stem = withoutPrefix;
      if (copyIndex === null) copyIndex = 1;
    }
  }

  const kind: PdfFileVariantKind =
    copyIndex !== null ? "copia" : versionNumber !== null ? "versao" : "original";

  const parts: string[] = [];
  if (versionLabel !== null) parts.push(`Versão ${versionLabel}`);
  if (copyIndex !== null) parts.push(versionLabel !== null ? `cópia (${copyIndex})` : `Cópia (${copyIndex})`);
  const label = parts.length > 0 ? parts.join(" · ") : "Original";

  return {
    baseFileName: `${stem}${ext}`,
    kind,
    versionNumber,
    versionLabel,
    copyIndex,
    label,
  };
}

/** Remove sufixos de cópia/versão do nome (ex.: "X (1).pdf" -> "X.pdf"). */
export function stripPdfVariantSuffix(fileName: string): string {
  return parsePdfFileVariant(fileName).baseFileName;
}

/** Remove o sufixo de cópia/versão do último trecho de um caminho relativo. */
export function stripPdfVariantSuffixFromPath(relativePath: string): string {
  const raw = String(relativePath || "");
  const idx = Math.max(raw.lastIndexOf("/"), raw.lastIndexOf("\\"));
  if (idx < 0) return stripPdfVariantSuffix(raw);
  return `${raw.slice(0, idx + 1)}${stripPdfVariantSuffix(raw.slice(idx + 1))}`;
}

function folderOfPath(relativePath: string | undefined): string {
  const raw = String(relativePath || "");
  const idx = Math.max(raw.lastIndexOf("/"), raw.lastIndexOf("\\"));
  return idx < 0 ? "" : raw.slice(0, idx);
}

/**
 * Chave do DOCUMENTO (laudo). Dois arquivos com a mesma chave são o mesmo laudo
 * (cópias ou versões); chaves diferentes = documentos diferentes.
 *
 * - Com selo de destino: mesmo selo + mesmo nome-base.
 * - Sem selo: mesma pasta (localização/núcleo/poligonal) + mesmo nome-base.
 */
export function buildPdfDocumentKey(params: {
  fileName: string;
  relativePath?: string;
  targetSeloId?: string | null;
}): string {
  const base = normalizeKeyPart(
    parsePdfFileVariant(params.fileName).baseFileName.replace(/\.pdf$/i, ""),
  );
  const scope = params.targetSeloId
    ? `selo:${params.targetSeloId}`
    : `pasta:${normalizeKeyPart(folderOfPath(params.relativePath))}`;
  return `${scope}::${base}`;
}

/**
 * Ordena variantes do mesmo laudo: a primeira é a "principal" (a que deve ser vinculada).
 * Regra: maior versão real primeiro; em empate, o arquivo sem sufixo de cópia;
 * depois a cópia de menor índice.
 */
export function comparePdfVariantsForPrimary(a: PdfFileVariantInfo, b: PdfFileVariantInfo): number {
  const va = a.versionNumber ?? 0;
  const vb = b.versionNumber ?? 0;
  if (va !== vb) return vb - va;
  const ca = a.copyIndex ?? 0;
  const cb = b.copyIndex ?? 0;
  return ca - cb;
}

export interface PdfDocumentGroup<T> {
  key: string;
  /** Variante principal (versão mais recente, sem sufixo de cópia quando existir). */
  primary: T;
  /** Todas as variantes, a principal primeiro. */
  items: T[];
  /** Quantidade de versões reais distintas (o arquivo sem sufixo conta como uma). */
  versionCount: number;
  /** Quantidade de arquivos que são apenas cópias automáticas repetidas. */
  copyCount: number;
}

/** Agrupa arquivos por documento, preservando a ordem em que os documentos aparecem. */
export function groupPdfFilesByDocument<T>(
  items: T[],
  getKey: (item: T) => string,
  getVariant: (item: T) => PdfFileVariantInfo,
): PdfDocumentGroup<T>[] {
  const map = new Map<string, T[]>();
  const order: string[] = [];
  for (const item of items) {
    const key = getKey(item);
    const list = map.get(key);
    if (list) {
      list.push(item);
    } else {
      map.set(key, [item]);
      order.push(key);
    }
  }
  return order.map((key) => {
    const sorted = [...(map.get(key) || [])].sort((x, y) =>
      comparePdfVariantsForPrimary(getVariant(x), getVariant(y)),
    );
    const versions = new Set(sorted.map((x) => getVariant(x).versionNumber ?? 0));
    return {
      key,
      primary: sorted[0],
      items: sorted,
      versionCount: versions.size,
      copyCount: sorted.length - versions.size,
    };
  });
}
