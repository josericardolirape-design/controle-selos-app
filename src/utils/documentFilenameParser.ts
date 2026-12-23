import { formatCpfDigits, isValidCpfDigits } from "./pdfFirstPageReader";

export interface DocumentFilenameMetadata {
  /** Nome original limpo (sem caminho) */
  fileName: string;
  /** Segunda letra do segmento Q<Quadra> (ex.: QH -> H) */
  quadra: string;
  /** Dígitos após a letra inicial do 2º segmento, sem zeros à esquerda (ex.: U08 -> 8) */
  unidade: string;
  /** Código de selo combinado (ex.: H8) */
  selo: string;
  /** Tipo de documento do 3º segmento (ex.: LE) */
  tipoDocumento: string;
  /** CPF com 11 dígitos, se localizado */
  cpfDigits: string;
  /** CPF formatado (000.000.000-00), se localizado */
  cpfFormatted: string;
  /** Nome do proprietário extraído após o 4º separador (_ ou -) */
  proprietario: string;
}

const DOC_EXTENSIONS = /\.(?:xlsx?|xlsm|csv|pdf)$/i;
const COPY_PREFIX = /^(?:c[oó]pia\s+de|copy\s+of)\s+/i;
const TRAILING_PAREN_NUMBER = /^(.*?)[\s_-]*\((\d{1,3})\)[\s_-]*$/;

function stripDocumentExtensionAndVariant(rawFileName: string): string {
  const onlyName = String(rawFileName || "")
    .replace(/^.*[\\/]/, "")
    .trim();
  if (!onlyName) return "";

  let stem = onlyName.replace(DOC_EXTENSIONS, "").trim();
  stem = stem.replace(COPY_PREFIX, "").trim();
  for (let guard = 0; guard < 4; guard += 1) {
    const match = stem.match(TRAILING_PAREN_NUMBER);
    if (!match || !match[1].trim()) break;
    stem = match[1].trim();
  }
  return stem;
}

function cleanOwnerTokens(rawTokens: string[]): string {
  const filtered = rawTokens
    .map((tok) => tok.trim())
    .filter((tok, idx, arr) => {
      if (!tok) return false;
      // Remove hash hexadecimal curto no fim (ex.: _3b715357)
      if (
        idx === arr.length - 1 &&
        /^(?=.*[a-f])(?=.*\d)[a-f0-9]{6,10}$/i.test(tok)
      ) {
        return false;
      }
      if (/^\d{8,}$/.test(tok)) return false;
      return true;
    });
  return filtered.join(" ").replace(/\s+/g, " ").trim();
}

/**
 * Extrai selo, CPF e proprietário da nomenclatura oficial de planilhas Excel e PDFs:
 * `QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx`
 * (aceita tanto `_` quanto `-` como separador e ignora separadores no nome do proprietário).
 */
export function parseDocumentFilenameMetadata(
  fileName: string,
): DocumentFilenameMetadata | null {
  const cleanFileName = String(fileName || "")
    .replace(/^.*[\\/]/, "")
    .trim();
  const stem = stripDocumentExtensionAndVariant(cleanFileName);
  if (!stem) return null;

  const delimitedParts = stem
    .split(/[_-]+/)
    .map((part) => part.trim())
    .filter(Boolean);

  let quadra = "";
  let unidade = "";
  let selo = "";
  let tipoDocumento = "";
  let cpfDigits = "";
  let proprietario = "";

  if (delimitedParts.length >= 2) {
    let tagStartIdx = -1;
    const maxStart = Math.min(3, delimitedParts.length - 2);
    for (let idx = 0; idx <= maxStart; idx += 1) {
      if (
        /^q([a-z]{1,2})$/i.test(delimitedParts[idx]) &&
        /^([a-z])0*(\d{1,4}[a-z]{0,2})$/i.test(delimitedParts[idx + 1])
      ) {
        tagStartIdx = idx;
        break;
      }
    }

    if (tagStartIdx >= 0) {
      const seg0Match = delimitedParts[tagStartIdx].match(/^q([a-z]{1,2})$/i);
      const seg1Match = delimitedParts[tagStartIdx + 1].match(
        /^([a-z])0*(\d{1,4}[a-z]{0,2})$/i,
      );
      if (seg0Match && seg1Match) {
        quadra = seg0Match[1].toUpperCase();
        unidade = seg1Match[2].toUpperCase().replace(/^0+(?=\d)/, "");
        selo = `${quadra}${unidade}`;
        tipoDocumento = String(delimitedParts[tagStartIdx + 2] || "").trim();

        const cpfSlot = String(delimitedParts[tagStartIdx + 3] || "").replace(/\D/g, "");
        if (/^\d{11}$/.test(cpfSlot)) {
          cpfDigits = cpfSlot;
        }

        if (delimitedParts.length >= tagStartIdx + 5) {
          const ownerCandidate = cleanOwnerTokens(delimitedParts.slice(tagStartIdx + 4));
          if (ownerCandidate && /[a-zÀ-ÿ]/i.test(ownerCandidate)) {
            proprietario = ownerCandidate;
          }
        }
      }
    }
  }

  // Fallback para CPF válido em qualquer trecho do nome do arquivo (caso falte o prefixo Q<x>_U<y>)
  if (!cpfDigits) {
    const cpfRegex = /(?:^|[_\-\s])(\d{3}\.?\d{3}\.?\d{3}-?\d{2})(?=[_\-\s.]|$)/g;
    for (const match of stem.matchAll(cpfRegex)) {
      const digits = match[1].replace(/\D/g, "");
      if (isValidCpfDigits(digits)) {
        cpfDigits = digits;
        break;
      }
    }
  }

  if (!selo && !cpfDigits && !proprietario) return null;

  return {
    fileName: cleanFileName,
    quadra,
    unidade,
    selo,
    tipoDocumento,
    cpfDigits,
    cpfFormatted: cpfDigits ? formatCpfDigits(cpfDigits) : "",
    proprietario,
  };
}

export type ExcelFileVariantKind = "original" | "copia" | "versao";

export interface ExcelFileVariantInfo {
  /** Nome original do arquivo (sem caminho de pasta). */
  originalFileName: string;
  /** Nome-base sem sufixos de cópia/versão (preserva extensão). */
  baseFileName: string;
  /** Chave normalizada do nome-base (sem extensão nem sufixos de cópia/versão). */
  canonicalBaseKey: string;
  kind: ExcelFileVariantKind;
  /** Versão explícita, ex.: `(02)` -> 2, `_v3` -> 3, `-rev2` -> 2. */
  versionNumber: number | null;
  /** Índice de cópia automática, ex.: `(1)` -> 1, `Cópia de` -> 1. */
  copyIndex: number | null;
  label: string;
}

const EXCEL_VERSION_TOKEN_SUFFIX =
  /^(.*?)[\s_-]+(?:v|ver|vers[aã]o|rev|revis[aã]o)[\s._-]*0*(\d{1,3})$/i;
const EXCEL_COPY_WORD_SUFFIX =
  /^(.*?)[\s_-]+(?:c[oó]pia|copy)(?:[\s_-]*0*(\d{1,3}))?$/i;

function normalizeBaseKeyPart(value: string): string {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^\p{L}\p{N}\s]/gu, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

/**
 * Identifica cópias e versões de uma mesma planilha Excel pelo nome do arquivo:
 * - Cópias: `(1)`, `(2)`, `Cópia de ...`, `Copy of ...`, `- copia`, `_copy2`
 * - Versões: `(01)`, `(02)`, `_v2`, `-v03`, ` rev2`, `versao 2`
 */
export function parseExcelFileVariant(rawFileName: string): ExcelFileVariantInfo {
  const originalFileName = String(rawFileName || "")
    .replace(/^.*[\\/]/, "")
    .trim();
  const extMatch = originalFileName.match(DOC_EXTENSIONS);
  const ext = extMatch ? extMatch[0] : "";
  let stem = ext ? originalFileName.slice(0, -ext.length).trim() : originalFileName;

  let versionNumber: number | null = null;
  let versionLabel: string | null = null;
  let copyIndex: number | null = null;

  for (let guard = 0; guard < 5; guard += 1) {
    const parenMatch = stem.match(TRAILING_PAREN_NUMBER);
    if (parenMatch && parenMatch[1].trim()) {
      const digits = parenMatch[2];
      if (/^0\d+$/.test(digits)) {
        if (versionNumber === null) {
          versionNumber = Number(digits);
          versionLabel = digits;
        }
      } else if (copyIndex === null) {
        copyIndex = Number(digits);
      }
      stem = parenMatch[1].trim();
      continue;
    }

    const versionMatch = stem.match(EXCEL_VERSION_TOKEN_SUFFIX);
    if (versionMatch && versionMatch[1].trim()) {
      const digits = versionMatch[2];
      if (versionNumber === null) {
        versionNumber = Number(digits);
        versionLabel = digits;
      }
      stem = versionMatch[1].trim();
      continue;
    }

    const copyWordMatch = stem.match(EXCEL_COPY_WORD_SUFFIX);
    if (copyWordMatch && copyWordMatch[1].trim()) {
      if (copyIndex === null) {
        copyIndex = copyWordMatch[2] ? Math.max(1, Number(copyWordMatch[2])) : 1;
      }
      stem = copyWordMatch[1].trim();
      continue;
    }

    break;
  }

  if (COPY_PREFIX.test(stem)) {
    const withoutPrefix = stem.replace(COPY_PREFIX, "").trim();
    if (withoutPrefix) {
      stem = withoutPrefix;
      if (copyIndex === null) copyIndex = 1;
    }
  }

  const kind: ExcelFileVariantKind =
    copyIndex !== null ? "copia" : versionNumber !== null ? "versao" : "original";
  const parts: string[] = [];
  if (versionLabel !== null) parts.push(`Versão ${versionLabel}`);
  if (copyIndex !== null) {
    parts.push(versionLabel !== null ? `cópia (${copyIndex})` : `Cópia (${copyIndex})`);
  }

  return {
    originalFileName,
    baseFileName: `${stem}${ext}`,
    canonicalBaseKey: normalizeBaseKeyPart(stem),
    kind,
    versionNumber,
    copyIndex,
    label: parts.length > 0 ? parts.join(" · ") : "Original",
  };
}

/**
 * Ordena duas variantes da mesma planilha Excel colocando primeiro a versão que deve ser mantida:
 * maior versão explícita primeiro; em empate, o arquivo original sem sufixo de cópia;
 * depois a cópia de menor índice; por fim ordem estável pelo nome.
 */
export function compareExcelFileVariants(
  a: ExcelFileVariantInfo,
  b: ExcelFileVariantInfo,
): number {
  const va = a.versionNumber ?? 0;
  const vb = b.versionNumber ?? 0;
  if (va !== vb) return vb - va;

  const aIsCopy = a.copyIndex !== null;
  const bIsCopy = b.copyIndex !== null;
  if (aIsCopy !== bIsCopy) return aIsCopy ? 1 : -1;

  if (aIsCopy && bIsCopy && a.copyIndex !== b.copyIndex) {
    return (a.copyIndex ?? 0) - (b.copyIndex ?? 0);
  }

  return a.originalFileName.localeCompare(b.originalFileName, "pt-BR", {
    numeric: true,
    sensitivity: "base",
  });
}

/**
 * Extrai todos os nomes de arquivo Excel citados em `Importado via Excel (...)`
 * preservando parênteses internos como `(1).xlsx` ou `(02).xlsx`.
 */
export function extractExcelFileNamesFromLog(logRegistro: string): string[] {
  const raw = String(logRegistro || "");
  if (!raw) return [];

  const results: string[] = [];
  const markerRegex = /Importado\s+via\s+Excel\s*\(/gi;
  let hit: RegExpExecArray | null;
  while ((hit = markerRegex.exec(raw)) !== null) {
    const rest = raw.slice(hit.index + hit[0].length);
    const segment = rest.split(/\s*\|\s*|\r?\n/)[0] || "";
    const closeIdx = segment.lastIndexOf(")");
    const candidate = (closeIdx >= 0 ? segment.slice(0, closeIdx) : segment).trim();
    if (candidate) results.push(candidate);
  }
  return results;
}

/**
 * Recupera metadados (selo, CPF e titular) de registros antigos cujo `logRegistro`
 * gravou o nome do arquivo Excel, ex.:
 * `[14/12/2026] Jose Ricardo: Importado via Excel (QH_U08_LE_41686772491_Rejane_da_Silva_Lima.xlsx)`.
 */
export function extractDocumentFilenameMetadataFromLog(
  logRegistro: string,
): DocumentFilenameMetadata | null {
  const raw = String(logRegistro || "").trim();
  if (!raw) return null;

  const candidates = extractExcelFileNamesFromLog(raw);

  // Prefere a ocorrência mais recente (final do log)
  for (let i = candidates.length - 1; i >= 0; i -= 1) {
    const parsed = parseDocumentFilenameMetadata(candidates[i]);
    if (parsed && (parsed.cpfDigits || parsed.proprietario)) {
      return parsed;
    }
  }

  // Fallback: busca direta do padrão Q<x>_U<y>_<tipo>_<cpf>_<nome> dentro do log
  const directPattern =
    /\b(q[a-z]{1,2}[_-][a-z]\d{1,4}[a-z]{0,2}[_-][a-z0-9]+[_-]\d{11}[_-][^\n|;,]+)/gi;
  const directMatches = Array.from(raw.matchAll(directPattern));
  for (let i = directMatches.length - 1; i >= 0; i -= 1) {
    const cleaned = directMatches[i][1].replace(/\)\s*$/, "").trim();
    const parsed = parseDocumentFilenameMetadata(cleaned);
    if (parsed && (parsed.cpfDigits || parsed.proprietario)) {
      return parsed;
    }
  }

  return null;
}
