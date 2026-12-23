import { normalizeArea, normalizeSeal } from "../services/checklistClient";
import type { AreaItem, MoradorCpfItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
import {
  formatCpfDigits,
  isValidCpfDigits,
  normalizeCpfDigitsWithPad,
  type PdfFirstPageReadStatus,
} from "./pdfFirstPageReader";
import {
  buildPdfDocumentKey,
  comparePdfVariantsForPrimary,
  parsePdfFileVariant,
  stripPdfVariantSuffix,
  stripPdfVariantSuffixFromPath,
  type PdfFileVariantInfo,
} from "./pdfDocumentVersions";
import { extractDocumentFilenameMetadataFromLog } from "./documentFilenameParser";

export interface PdfBatchInputFile {
  id: string;
  fileName: string;
  relativePath?: string;
  sizeBytes?: number;
  file?: File;
  pdfContentCpf?: string;
  pdfContentOwner?: string;
  pdfPage1Status?: PdfFirstPageReadStatus;
}

export interface QuadraUnidadeTag {
  quadra: string;
  unidade: string;
  combinedNorm: string;
  rawPair: string;
}

export interface ParsedPdfFilenameClues {
  /** Códigos de selo normalizados por prioridade (ex.: "c26", "b4", "a14", "104") */
  primarySealCodesNorm: string[];
  /** Códigos numéricos secundários encontrados no nome */
  secondarySealCodesNorm: string[];
  /** Dígitos finais de unidade/selo extraídos dos códigos (ex.: "c26" / "u26" -> "26") */
  unitNumberTokens: string[];
  /** Par Q<Quadra>_U<Unidade> detectado no nome do arquivo (ex.: QB_U04 -> B4) */
  quadraUnidadeTag?: QuadraUnidadeTag;
  /** Nome explícito do proprietário extraído após o 4º separador (_ ou -) */
  extractedOwnerName?: string;
  /** Tokens normalizados do nome explícito do proprietário */
  extractedOwnerTokens: string[];
  /** CPF (11 dígitos) detectado no prefixo do arquivo, se houver */
  extractedCpf?: string;
  /** Rótulo bruto do código identificado no nome do arquivo */
  rawCodeLabel: string;
  /** Núcleo da poligonal se encontrado no nome ou pasta (ex.: "2") */
  polyCoreHint: string;
  /** Tokens de texto normalizados do nome/caminho (úteis para área e proprietário) */
  textTokens: string[];
  /** Texto normalizado completo (caminho + nome sem extensão) */
  normalizedFullPath: string;
}

export interface PdfMatchCandidate {
  selo: SeloItem;
  score: number;
  reasons: string[];
  titular?: string;
}

export type PdfBatchMatchStatus = "matched" | "ambiguous" | "unmatched";

export type PdfCodeDivergenceCategory =
  | "exato"
  | "padrao_qu"
  | "codigo_diferente"
  | "somente_titular"
  | "ambiguo"
  | "sem_vinculo";

export interface PdfCodeDivergenceInfo {
  isDivergent: boolean;
  category: PdfCodeDivergenceCategory;
  pdfCode: string;
  appCode: string;
  area: string;
  reason: string;
}

export interface PdfCatalogTitleMatch {
  catalogedFileName: string;
  catalogedBaseName: string;
  relation: "mesma_versao_ou_copia" | "nova_versao" | "versao_mais_antiga" | "outro_arquivo";
  catalogedUrl?: string;
}

export interface PdfBatchMatchResult {
  id: string;
  fileName: string;
  relativePath: string;
  sizeBytes: number;
  file?: File;
  clues: ParsedPdfFilenameClues;
  effectiveCpfDigits?: string;
  effectiveCpfOrigin?: "nome_arquivo" | "primeira_pagina";
  pdfPage1Status?: PdfFirstPageReadStatus;
  status: PdfBatchMatchStatus;
  matchedSelo: SeloItem | null;
  matchedTitular?: string;
  matchedCpf?: string;
  candidates: PdfMatchCandidate[];
  score: number;
  matchReasons: string[];
  alreadyHasPdf: boolean;
  /** Relação com o título de PDF já catalogado no banco moradores_cpf para este CPF/selo. */
  catalogMatch?: PdfCatalogTitleMatch;
  /** true somente quando DOCUMENTOS DIFERENTES do lote apontam para o mesmo selo. */
  duplicateTargetInBatch: boolean;
  divergence: PdfCodeDivergenceInfo;
  /** Cópia automática `(1)`, versão real `(01)` ou original, lido do nome do arquivo. */
  variant: PdfFileVariantInfo;
  /** true quando o selo veio da planilha Excel e ainda não está cadastrado na página inicial (public.selos). */
  willCreateSeloInChecklist?: boolean;
  /** true quando o cruzamento tem 100% de confiança (CPF exato ou Selo+Titular forte) para envio automático. */
  isAutoMatch100?: boolean;
  /** Arquivos com a mesma chave são o mesmo laudo (cópias/versões). */
  documentKey: string;
  /** Quantos arquivos do lote pertencem a este mesmo laudo. */
  documentGroupSize: number;
  /** true na variante que representa o laudo (versão mais recente, sem sufixo de cópia). */
  isPrimaryVariant: boolean;
}

export interface PdfLocationScope {
  /** NÚCLEO / localização do lote (nome como cadastrado nos selos). */
  localizacao?: string;
  /** POLIGONAL do lote. */
  poligonal?: string;
}

export type ServicoTitularSource = Pick<
  ServicoSeloItem,
  | "selo_id"
  | "localizacaoTratada"
  | "poligonalTratada"
  | "seloConcatenado"
  | "chaveConcatenada"
  | "proprietario"
  | "colunaI"
  | "colunaJ"
> & {
  colunaG?: string;
  localizacao_normalizada?: string;
  poligonal_normalizada?: string;
  selo_normalizado?: string;
  cpf?: string;
  logRegistro?: string;
};

export type MoradorCpfSource = Pick<
  MoradorCpfItem,
  | "selo_id"
  | "localizacao"
  | "poligonal"
  | "numero_selo"
  | "proprietario"
  | "cpf"
  | "cpf_digits"
> &
  Partial<Pick<MoradorCpfItem, "chave_unica" | "pdf_titulo" | "pdf_titulo_base" | "pdf_url">>;

const STOPWORDS = new Set([
  "qc",
  "le",
  "pdf",
  "laudo",
  "selo",
  "selos",
  "poligonal",
  "pol",
  "autorizacao",
  "vistoria",
  "checklist",
  "obras",
  "da",
  "de",
  "do",
  "dos",
  "das",
  "e",
  "em",
  "para",
  "com",
  "por",
  "cpf",
  "rg",
  "cnpj",
  "doc",
  "documento",
  "pasta",
  "arquivos",
  "laudos",
]);

const GENERIC_AREA_WORDS = new Set([
  "alto",
  "rua",
  "av",
  "avenida",
  "vila",
  "local",
  "localizacao",
  "area",
  "setor",
  "lote",
  "quadra",
  "brejo",
  "santo",
]);

const COMMON_SURNAMES = new Set([
  "silva",
  "santos",
  "souza",
  "sousa",
  "oliveira",
  "pereira",
  "costa",
  "ferreira",
  "rodrigues",
  "almeida",
  "nascimento",
  "lima",
  "araujo",
  "fernandes",
  "carvalho",
  "gomes",
  "martins",
  "rocha",
  "ribeiro",
  "alves",
  "monteiro",
  "mendes",
  "barros",
  "freitas",
  "barbosa",
  "pinto",
  "moura",
  "cavalcanti",
  "dias",
  "castro",
  "campos",
  "cardoso",
  "teixeira",
  "vieira",
  "moreira",
  "nunes",
  "marques",
  "machado",
  "lopes",
  "andrade",
  "soares",
  "ramos",
  "medeiros",
  "batista",
  "fonseca",
  "santana",
  "correia",
  "correa",
  "bezerra",
]);

function stripPdfExtension(name: string): string {
  return String(name || "").replace(/\.pdf$/i, "").trim();
}

function addUnique(list: string[], value: string) {
  const clean = value.trim();
  if (clean && !list.includes(clean)) {
    list.push(clean);
  }
}

function stripLeadingNumberPrefix(locNorm: string): string {
  return locNorm.replace(/^\d+\s+/, "").trim();
}

function normalizeLocationForFuzzy(locNorm: string): string {
  return locNorm
    .replace(/\biii\b/g, "3")
    .replace(/\bii\b/g, "2")
    .replace(/\biv\b/g, "4")
    .replace(/\bi\b/g, "1")
    .replace(/j/g, "g");
}

function extractNormalizedLocationNumbers(locNorm: string): string[] {
  const fuzzy = normalizeLocationForFuzzy(stripLeadingNumberPrefix(locNorm) || locNorm);
  return (fuzzy.match(/\b\d+\b/g) || []).map((n) => n.replace(/^0+(?=\d)/, ""));
}

function pathMatchesLocationStrict(normalizedFullPath: string, locNorm: string): boolean {
  if (!normalizedFullPath || !locNorm) return false;
  const targets = Array.from(
    new Set([locNorm, stripLeadingNumberPrefix(locNorm)].filter(Boolean)),
  );
  for (const target of targets) {
    const escaped = target.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const targetNums = extractNormalizedLocationNumbers(target);
    const re = new RegExp(`(?:^|[^a-z0-9])${escaped}(?:$|[^a-z0-9])`, "gi");
    for (const match of normalizedFullPath.matchAll(re)) {
      const startIdx = match.index ?? 0;
      const endIdx = startIdx + match[0].length;
      const trailing = normalizedFullPath.slice(endIdx).trim();
      // Se a área esperada não tem número (ex.: "primavera"), rejeita quando o caminho
      // traz um sufixo numérico/romano logo em seguida (ex.: "primavera 02" / "primavera ii").
      if (targetNums.length === 0 && /^(?:0?\d+|ii|iii|iv)\b/i.test(trailing)) {
        continue;
      }
      return true;
    }
  }
  return false;
}

function locationsLooselyMatch(locA: string, locB: string): boolean {
  const normA = normalizeArea(locA);
  const normB = normalizeArea(locB);
  if (!normA || !normB) return false;

  const noPrefixA = stripLeadingNumberPrefix(normA);
  const noPrefixB = stripLeadingNumberPrefix(normB);

  const numsA = extractNormalizedLocationNumbers(normA);
  const numsB = extractNormalizedLocationNumbers(normB);
  if (numsA.join(",") !== numsB.join(",")) {
    return false;
  }

  if (
    normA === normB ||
    normA.includes(normB) ||
    normB.includes(normA) ||
    (noPrefixA && noPrefixB && (noPrefixA.includes(noPrefixB) || noPrefixB.includes(noPrefixA)))
  ) {
    return true;
  }

  const fuzzyA = normalizeLocationForFuzzy(noPrefixA || normA);
  const fuzzyB = normalizeLocationForFuzzy(noPrefixB || normB);
  if (fuzzyA === fuzzyB || fuzzyA.includes(fuzzyB) || fuzzyB.includes(fuzzyA)) {
    return true;
  }

  const tokensA = fuzzyA
    .split(" ")
    .filter((w) => w.length >= 3 && !STOPWORDS.has(w) && !GENERIC_AREA_WORDS.has(w));
  const tokensB = fuzzyB
    .split(" ")
    .filter((w) => w.length >= 3 && !STOPWORDS.has(w) && !GENERIC_AREA_WORDS.has(w));
  if (tokensA.length === 0 || tokensB.length === 0) return false;

  const setB = new Set(tokensB);
  const shared = tokensA.filter((w) => setB.has(w));
  if (shared.some((w) => w.length >= 5) || shared.length >= 2) {
    return true;
  }

  return false;
}

function extractTrailingDigits(codeNorm: string): string {
  const match = String(codeNorm || "").match(/(\d{1,4})[a-z]{0,2}$/i);
  if (!match?.[1]) return "";
  return match[1].replace(/^0+(?=\d)/, "");
}

function isLikelyCpfOrCnpjOrYear(rawDigits: string): boolean {
  if (/^\d{11}$/.test(rawDigits) || /^\d{14}$/.test(rawDigits)) return true;
  if (/^\d{8}$/.test(rawDigits)) return true;
  if (/^\d{4}$/.test(rawDigits)) {
    const num = Number(rawDigits);
    if (num >= 2018 && num <= 2039) return true;
  }
  return false;
}

function isIgnoredAlphaToken(tokenNorm: string): boolean {
  if (!tokenNorm) return true;
  if (
    tokenNorm === "qc" ||
    tokenNorm === "le" ||
    tokenNorm === "pdf" ||
    tokenNorm === "rg" ||
    tokenNorm === "cpf" ||
    tokenNorm === "cnpj" ||
    tokenNorm === "pvc" ||
    tokenNorm === "wc" ||
    tokenNorm === "r2"
  ) {
    return true;
  }
  if (/^pol\d*$/.test(tokenNorm)) return true;
  return false;
}

function extractNameTokens(name: string | undefined): string[] {
  if (!name) return [];
  return normalizeArea(name)
    .split(" ")
    .filter((tok) => tok.length >= 2 && !STOPWORDS.has(tok) && !/^\d+$/.test(tok));
}

function formatReadableOwnerSegment(rawTokens: string[]): string {
  const cleaned = rawTokens.filter((tok, idx) => {
    const trimmed = tok.trim();
    if (!trimmed) return false;
    // Ignora hash hexadecimal curto ao final (ex.: _3b715357) ou numeração isolada de cópia
    if (
      idx === rawTokens.length - 1 &&
      /^(?=.*[a-f])(?=.*\d)[a-f0-9]{6,10}$/i.test(trimmed)
    ) {
      return false;
    }
    if (/^\d{8,}$/.test(trimmed)) return false;
    return true;
  });
  return cleaned.join(" ").replace(/\s+/g, " ").trim();
}

function editDistanceAtMostOne(a: string, b: string): boolean {
  if (a === b) return true;
  const la = a.length;
  const lb = b.length;
  if (Math.abs(la - lb) > 1 || Math.min(la, lb) < 4) return false;
  let i = 0;
  let j = 0;
  let edits = 0;
  while (i < la && j < lb) {
    if (a[i] === b[j]) {
      i += 1;
      j += 1;
      continue;
    }
    edits += 1;
    if (edits > 1) return false;
    if (la > lb) {
      i += 1;
    } else if (lb > la) {
      j += 1;
    } else {
      i += 1;
      j += 1;
    }
  }
  if (i < la || j < lb) edits += 1;
  return edits <= 1;
}

function ownerTokenMatches(titularTok: string, clueTokens: string[]): boolean {
  if (clueTokens.includes(titularTok)) return true;
  return clueTokens.some((ct) => editDistanceAtMostOne(titularTok, ct));
}

/**
 * Extrai pistas estruturadas de nomes reais de PDFs e subpastas, como:
 * - `QB_U04_LE_09835129495_Simone_Santos_da_Silva.pdf`
 *   -> 2ª letra (`B`) + dígitos após a 3ª letra entre os 2 primeiros separadores (`04` -> `4` => `B4`)
 *   -> após o 4º separador inicia o nome do proprietário (`Simone Santos da Silva`)
 * - `QC_U26_LE_08957836497_Maria_dos_Dores_da_Silva.pdf`
 * - `Selo A14 - Alto da Bica.pdf`
 * - `Passarinho/Poligonal 2/H11_Maria_das_Dores.pdf`
 */
export function parsePdfFilenameClues(
  fileName: string,
  relativePath = "",
): ParsedPdfFilenameClues {
  // Sufixos de cópia `(1)` e de versão `(01)` não fazem parte da identificação do selo:
  // são removidos antes da leitura para não virarem um falso "número de selo".
  const baseName = stripPdfExtension(stripPdfVariantSuffix(fileName));
  const fullDisplay = relativePath
    ? stripPdfExtension(stripPdfVariantSuffixFromPath(relativePath))
    : baseName;
  const normBase = normalizeArea(baseName);
  const normFull = normalizeArea(fullDisplay);

  const primarySealCodesNorm: string[] = [];
  const secondarySealCodesNorm: string[] = [];

  // 1. Extrai pista explícita de poligonal do nome ou caminho relativo
  let polyCoreHint = "";
  const polyRegex = /\b(?:poligonal|pol)\s*[-_:]?\s*([a-z0-9]+)/i;
  const polyMatch = fullDisplay.match(polyRegex);
  if (polyMatch?.[1]) {
    polyCoreHint = extractPolyCore(polyMatch[1]) || polyMatch[1].toLowerCase();
  }

  // 2. Regra posicional oficial do emissor:
  //    Segmento 0: `Q<Quadra>` (ex.: `QB` -> 2ª letra `B`)
  //    Segmento 1: `<Letra><Unidade>` entre o 1º e o 2º separador (ex.: `U04` -> dígitos após `U` = `4` -> selo `B4`)
  //    Segmento 2: tipo do documento (ex.: `LE`)
  //    Segmento 3: CPF (11 dígitos)
  //    Segmento 4+: nome do proprietário após o 4º separador (_ ou -)
  //    (Também aceita prefixo do Google Drive, ex.: `B4 - Poligonal 1 - QB_U04_LE_...`)
  let quadraUnidadeTag: QuadraUnidadeTag | undefined;
  let extractedOwnerName: string | undefined;
  let extractedCpf: string | undefined;

  const delimitedParts = baseName
    .split(/[_-]+/)
    .map((p) => p.trim())
    .filter(Boolean);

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
      const seg1Match = delimitedParts[tagStartIdx + 1].match(/^([a-z])0*(\d{1,4}[a-z]{0,2})$/i);
      if (seg0Match && seg1Match) {
        const quadra = seg0Match[1].toUpperCase();
        const thirdLetter = seg1Match[1].toUpperCase();
        const unidade = seg1Match[2].toUpperCase().replace(/^0+(?=\d)/, "");
        const combinedNorm = normalizeSeal(`${quadra}${unidade}`);
        const rawPair = `${delimitedParts[tagStartIdx]}_${delimitedParts[tagStartIdx + 1]}`;

        if (combinedNorm) {
          addUnique(primarySealCodesNorm, combinedNorm);
          quadraUnidadeTag = { quadra, unidade, combinedNorm, rawPair };
          const unitWithLetter = normalizeSeal(`${thirdLetter}${unidade}`);
          if (unitWithLetter && unitWithLetter !== combinedNorm) {
            addUnique(secondarySealCodesNorm, unitWithLetter);
          }
          const digitsOnly = normalizeSeal(unidade);
          if (digitsOnly) {
            addUnique(secondarySealCodesNorm, digitsOnly);
          }
        }

        if (delimitedParts[tagStartIdx + 3] && /^\d{11}$/.test(delimitedParts[tagStartIdx + 3])) {
          extractedCpf = delimitedParts[tagStartIdx + 3];
        }

        if (delimitedParts.length >= tagStartIdx + 5) {
          const ownerCandidate = formatReadableOwnerSegment(
            delimitedParts.slice(tagStartIdx + 4),
          );
          if (ownerCandidate && extractNameTokens(ownerCandidate).length >= 1) {
            extractedOwnerName = ownerCandidate;
          }
        }
      }
    }
  }

  // Fallback para CPF em qualquer parte do nome do arquivo (com ou sem pontuação), sem abrir o PDF
  if (!extractedCpf) {
    const cpfRegex = /(?:^|[_\-\s])(\d{3}\.?\d{3}\.?\d{3}-?\d{2})(?=[_\-\s.]|$)/g;
    for (const m of baseName.matchAll(cpfRegex)) {
      const digits = m[1].replace(/\D/g, "");
      if (isValidCpfDigits(digits)) {
        extractedCpf = digits;
        break;
      }
    }
  }

  //    2a) Fallback regex Q<Quadra>_U<Unidade> em qualquer posição do nome
  const qUnitMatches = baseName.matchAll(
    /(?:^|[_\-\s/])(q([a-z]{1,2})[_\-\s]+u0*(\d{1,4}[a-z]{0,2}))(?=[_\-\s.]|$)/gi,
  );
  for (const m of qUnitMatches) {
    const quadra = m[2].toUpperCase();
    const unidade = m[3].toUpperCase().replace(/^0+(?=\d)/, "");
    const combinedNorm = normalizeSeal(`${quadra}${unidade}`);
    const rawPair = m[1].trim();
    if (combinedNorm) {
      addUnique(primarySealCodesNorm, combinedNorm);
      if (!quadraUnidadeTag) {
        quadraUnidadeTag = { quadra, unidade, combinedNorm, rawPair };
      }
      const unitWithU = normalizeSeal(`U${unidade}`);
      if (unitWithU && unitWithU !== combinedNorm) {
        addUnique(secondarySealCodesNorm, unitWithU);
      }
      const digitsOnly = normalizeSeal(unidade);
      if (digitsOnly) {
        addUnique(secondarySealCodesNorm, digitsOnly);
      }
    }
  }

  //    2b) Outros prefixos explícitos QC_<codigo> quando NÃO seguem o padrão Q<Quadra>_U<Unidade>
  if (!quadraUnidadeTag) {
    const qcMatches = baseName.matchAll(/(?:^|[_\-\s/])qc[_\-\s]+([a-z0-9]{1,8})(?=[_\-\s.]|$)/gi);
    for (const m of qcMatches) {
      const codeNorm = normalizeSeal(m[1]);
      if (codeNorm && !isIgnoredAlphaToken(codeNorm) && !isLikelyCpfOrCnpjOrYear(codeNorm)) {
        addUnique(primarySealCodesNorm, codeNorm);
      }
    }
  }

  const seloWordMatches = baseName.matchAll(
    /(?:^|[_\-\s/])selo[_\-\s:]*([a-z]{0,4}\d{1,4}[a-z]{0,2}|\d{1,4}[a-z]{1,2})(?=[_\-\s.]|$)/gi,
  );
  for (const m of seloWordMatches) {
    const codeNorm = normalizeSeal(m[1]);
    if (codeNorm && !isIgnoredAlphaToken(codeNorm) && !isLikelyCpfOrCnpjOrYear(codeNorm)) {
      addUnique(primarySealCodesNorm, codeNorm);
    }
  }

  // 3. Códigos alfanuméricos de selo (letra+dígito ou dígito+letra, ex: U26, A14, H11, C26, A02, 12B)
  const rawBaseTokens = baseName
    .replace(/\.pdf$/i, "")
    .split(/[^A-Za-zÀ-ÿ0-9]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  for (let i = 0; i < rawBaseTokens.length; i += 1) {
    const rawTok = rawBaseTokens[i];
    const prevRaw = i > 0 ? rawBaseTokens[i - 1] : "";
    const prevNorm = normalizeArea(prevRaw);
    const tokNorm = normalizeSeal(rawTok);
    if (!tokNorm || isIgnoredAlphaToken(tokNorm) || isLikelyCpfOrCnpjOrYear(rawTok)) {
      continue;
    }

    // Se faz parte de Q<Quadra>_U<Unidade>, não promove U04/U26 para código primário
    if (
      quadraUnidadeTag &&
      /^q[a-z]{1,2}$/i.test(prevRaw) &&
      /^[a-z]\d{1,4}[a-z]{0,2}$/i.test(rawTok)
    ) {
      continue;
    }

    const isAlphaNumSeal =
      /^[a-z]{1,3}\d{1,4}[a-z]{0,2}$/.test(tokNorm) ||
      /^\d{1,4}[a-z]{1,2}$/.test(tokNorm);

    if (isAlphaNumSeal) {
      if (prevNorm === "pol" || prevNorm === "poligonal" || prevNorm === "lote") {
        continue;
      }
      addUnique(primarySealCodesNorm, tokNorm);
      continue;
    }

    // Tokens puramente numéricos curtos (1..4 dígitos) fora de contextos de CPF/poligonal/laudo/ano
    if (/^\d{1,4}$/.test(rawTok)) {
      if (
        prevNorm === "pol" ||
        prevNorm === "poligonal" ||
        prevNorm === "quadra" ||
        prevNorm === "lote" ||
        prevNorm === "laudo" ||
        prevNorm === "cpf" ||
        prevNorm === "rg" ||
        prevNorm === "dia" ||
        prevNorm === "mes"
      ) {
        continue;
      }
      if (polyCoreHint && tokNorm === polyCoreHint && i > 0) {
        continue;
      }
      addUnique(secondarySealCodesNorm, tokNorm);
    }
  }

  // Também aceita código de selo na pasta imediata se nada foi encontrado no nome do arquivo
  if (primarySealCodesNorm.length === 0 && relativePath) {
    const pathParts = stripPdfExtension(relativePath).split(/[/\\]+/);
    for (const part of pathParts) {
      const partTokens = part.split(/[^A-Za-zÀ-ÿ0-9]+/).filter(Boolean);
      for (let i = 0; i < partTokens.length; i += 1) {
        const prevNorm = i > 0 ? normalizeArea(partTokens[i - 1]) : "";
        const tokNorm = normalizeSeal(partTokens[i]);
        if (
          tokNorm &&
          !isIgnoredAlphaToken(tokNorm) &&
          prevNorm !== "pol" &&
          prevNorm !== "poligonal" &&
          (/^[a-z]{1,3}\d{1,4}$/.test(tokNorm) || /^\d{1,4}[a-z]{1,2}$/.test(tokNorm))
        ) {
          addUnique(primarySealCodesNorm, tokNorm);
        }
      }
    }
  }

  const unitNumberTokens: string[] = [];
  for (const code of [...primarySealCodesNorm, ...secondarySealCodesNorm]) {
    const digits = extractTrailingDigits(code);
    if (digits) {
      addUnique(unitNumberTokens, digits);
    }
  }

  const rawCodeLabel = quadraUnidadeTag
    ? `${quadraUnidadeTag.rawPair} → ${quadraUnidadeTag.quadra}${quadraUnidadeTag.unidade}`
    : primarySealCodesNorm[0]?.toUpperCase() ||
      secondarySealCodesNorm[0]?.toUpperCase() ||
      "Sem código";

  const extractedOwnerTokens = extractNameTokens(extractedOwnerName);

  // 4. Tokens de texto para cruzar localização e proprietário
  const textTokens: string[] = [];
  for (const tok of normFull.split(" ")) {
    if (!tok || tok.length < 2) continue;
    if (STOPWORDS.has(tok)) continue;
    if (/^\d+$/.test(tok)) continue;
    if (quadraUnidadeTag && /^q[a-z]{1,2}$/i.test(tok)) continue;
    const tokSeal = normalizeSeal(tok);
    if (
      primarySealCodesNorm.includes(tokSeal) ||
      secondarySealCodesNorm.includes(tokSeal)
    ) {
      continue;
    }
    addUnique(textTokens, tok);
  }

  return {
    primarySealCodesNorm,
    secondarySealCodesNorm,
    unitNumberTokens,
    quadraUnidadeTag,
    extractedOwnerName,
    extractedOwnerTokens,
    extractedCpf,
    rawCodeLabel,
    polyCoreHint,
    textTokens,
    normalizedFullPath: normFull || normBase,
  };
}

export interface SeloTitularIndex {
  bySeloId: Map<string, string>;
  byComposite: Map<string, string>;
  byPolySealFuzzy: Map<string, Array<{ locNorm: string; owner: string }>>;
  bySeloIdCpf: Map<string, string>;
  byCompositeCpf: Map<string, string>;
  byPolySealFuzzyCpf: Map<string, Array<{ locNorm: string; cpf: string }>>;
  byCpfDigits: Map<string, MoradorCpfSource[]>;
  bySeloIdCatalog: Map<string, MoradorCpfSource>;
  byCpfCatalog: Map<string, MoradorCpfSource>;
}

function isPlaceholderOwner(owner: string): boolean {
  const norm = normalizeArea(owner);
  return !norm || norm === "nao informado" || norm === "sem titular" || norm === "na";
}

function normalizeBasePdfTitle(title: string): string {
  const base = parsePdfFileVariant(title).baseFileName.replace(/\.pdf$/i, "");
  return normalizeArea(base).replace(/\s+/g, " ").trim();
}

/**
 * Indexa nome do proprietário (titular), CPF e título do PDF por `selo_id`, CPF
 * e chave composta `(localizacao, poligonal, numero_selo)` a partir de `servicos_selos` e `moradores_cpf`.
 */
export function buildSeloTitularIndex(
  servicos: ServicoTitularSource[],
  moradoresCpf: MoradorCpfSource[] = [],
): SeloTitularIndex {
  const bySeloId = new Map<string, string>();
  const byComposite = new Map<string, string>();
  const byPolySealFuzzy = new Map<string, Array<{ locNorm: string; owner: string }>>();
  const bySeloIdCpf = new Map<string, string>();
  const byCompositeCpf = new Map<string, string>();
  const byPolySealFuzzyCpf = new Map<string, Array<{ locNorm: string; cpf: string }>>();
  const byCpfDigits = new Map<string, MoradorCpfSource[]>();
  const bySeloIdCatalog = new Map<string, MoradorCpfSource>();
  const byCpfCatalog = new Map<string, MoradorCpfSource>();

  const indexRecord = (params: {
    seloId?: string | null;
    rawLocs: string[];
    rawPoly: string;
    sealCandidate: string;
    rawOwner: string;
    rawCpf?: string;
  }) => {
    const owner = String(params.rawOwner || "").replace(/\s+/g, " ").trim();
    const validOwner = owner && !isPlaceholderOwner(owner) ? owner : "";
    const cpfDigits = normalizeCpfDigitsWithPad(params.rawCpf || "");

    if (!validOwner && !cpfDigits) return;

    if (params.seloId) {
      if (validOwner && !bySeloId.has(params.seloId)) {
        bySeloId.set(params.seloId, validOwner);
      }
      if (cpfDigits && !bySeloIdCpf.has(params.seloId)) {
        bySeloIdCpf.set(params.seloId, cpfDigits);
      }
    }

    const polyCore = extractPolyCore(params.rawPoly || "") || "";
    const sealNorm = normalizeSeal(params.sealCandidate || "");
    if (!sealNorm) return;

    const locVariants: string[] = [];
    for (const rawLoc of params.rawLocs) {
      const locNorm = normalizeArea(rawLoc);
      if (locNorm) {
        addUnique(locVariants, locNorm);
        const withoutPrefix = stripLeadingNumberPrefix(locNorm);
        if (withoutPrefix) {
          addUnique(locVariants, withoutPrefix);
        }
      }
    }

    for (const locVariant of locVariants) {
      const compKey = `${locVariant}::${polyCore}::${sealNorm}`;
      const noPolyKey = `${locVariant}::::${sealNorm}`;
      const polySealKey = `${polyCore}::${sealNorm}`;
      const anyPolyKey = `::${sealNorm}`;

      if (validOwner) {
        if (!byComposite.has(compKey)) byComposite.set(compKey, validOwner);
        if (!byComposite.has(noPolyKey)) byComposite.set(noPolyKey, validOwner);

        const listPoly = byPolySealFuzzy.get(polySealKey) || [];
        if (!listPoly.some((x) => x.locNorm === locVariant && x.owner === validOwner)) {
          listPoly.push({ locNorm: locVariant, owner: validOwner });
          byPolySealFuzzy.set(polySealKey, listPoly);
        }

        const listAny = byPolySealFuzzy.get(anyPolyKey) || [];
        if (!listAny.some((x) => x.locNorm === locVariant && x.owner === validOwner)) {
          listAny.push({ locNorm: locVariant, owner: validOwner });
          byPolySealFuzzy.set(anyPolyKey, listAny);
        }
      }

      if (cpfDigits) {
        if (!byCompositeCpf.has(compKey)) byCompositeCpf.set(compKey, cpfDigits);
        if (!byCompositeCpf.has(noPolyKey)) byCompositeCpf.set(noPolyKey, cpfDigits);

        const listPolyCpf = byPolySealFuzzyCpf.get(polySealKey) || [];
        if (!listPolyCpf.some((x) => x.locNorm === locVariant && x.cpf === cpfDigits)) {
          listPolyCpf.push({ locNorm: locVariant, cpf: cpfDigits });
          byPolySealFuzzyCpf.set(polySealKey, listPolyCpf);
        }

        const listAnyCpf = byPolySealFuzzyCpf.get(anyPolyKey) || [];
        if (!listAnyCpf.some((x) => x.locNorm === locVariant && x.cpf === cpfDigits)) {
          listAnyCpf.push({ locNorm: locVariant, cpf: cpfDigits });
          byPolySealFuzzyCpf.set(anyPolyKey, listAnyCpf);
        }
      }
    }
  };

  for (const m of moradoresCpf) {
    const mCpfDigits = normalizeCpfDigitsWithPad(m.cpf_digits || m.cpf || "");
    if (mCpfDigits.length === 11) {
      const list = byCpfDigits.get(mCpfDigits) || [];
      list.push(m);
      byCpfDigits.set(mCpfDigits, list);
    }
    const catalogTitle = String(m.pdf_titulo || m.pdf_titulo_base || "").trim();
    if (catalogTitle) {
      if (m.selo_id && !bySeloIdCatalog.has(m.selo_id)) {
        bySeloIdCatalog.set(m.selo_id, m);
      }
      if (mCpfDigits.length === 11 && !byCpfCatalog.has(mCpfDigits)) {
        byCpfCatalog.set(mCpfDigits, m);
      }
    }
    indexRecord({
      seloId: m.selo_id ?? null,
      rawLocs: [m.localizacao || ""],
      rawPoly: m.poligonal || "",
      sealCandidate: m.numero_selo || "",
      rawOwner: m.proprietario || "",
      rawCpf: m.cpf_digits || m.cpf || "",
    });
  }

  for (const row of servicos) {
    const sealCandidate =
      row.selo_normalizado ||
      row.seloConcatenado ||
      `${row.colunaI || ""}${row.colunaJ || ""}` ||
      (row.chaveConcatenada ? String(row.chaveConcatenada).split(/::|\|/).pop() : "") ||
      "";
    const logMeta = extractDocumentFilenameMetadataFromLog(row.logRegistro || "");
    indexRecord({
      seloId: row.selo_id ?? null,
      rawLocs: [
        row.localizacao_normalizada || row.localizacaoTratada || "",
        row.colunaG || "",
      ],
      rawPoly: row.poligonal_normalizada || row.poligonalTratada || "",
      sealCandidate,
      rawOwner: row.proprietario || logMeta?.proprietario || "",
      rawCpf: row.cpf || logMeta?.cpfDigits || "",
    });
  }

  return {
    bySeloId,
    byComposite,
    byPolySealFuzzy,
    bySeloIdCpf,
    byCompositeCpf,
    byPolySealFuzzyCpf,
    byCpfDigits,
    bySeloIdCatalog,
    byCpfCatalog,
  };
}

export function resolveSeloTitular(
  selo: SeloItem,
  index: SeloTitularIndex,
): string | undefined {
  const direct = index.bySeloId.get(selo.id);
  if (direct) return direct;

  const locNorm = normalizeArea(selo.localizacao);
  const locNoPrefix = stripLeadingNumberPrefix(locNorm);
  const polyCore = extractPolyCore(selo.poligonal) || "";
  const sealNorm = normalizeSeal(selo.numero_selo);
  if (!sealNorm) return undefined;

  for (const locKey of locNoPrefix && locNoPrefix !== locNorm ? [locNorm, locNoPrefix] : [locNorm]) {
    const exact =
      index.byComposite.get(`${locKey}::${polyCore}::${sealNorm}`) ||
      index.byComposite.get(`${locKey}::::${sealNorm}`);
    if (exact) return exact;
  }

  const candidateLists = polyCore
    ? [index.byPolySealFuzzy.get(`${polyCore}::${sealNorm}`) || []]
    : [index.byPolySealFuzzy.get(`::${sealNorm}`) || []];

  for (const fuzzyList of candidateLists) {
    for (const entry of fuzzyList) {
      if (locationsLooselyMatch(selo.localizacao, entry.locNorm)) {
        return entry.owner;
      }
    }
  }

  return undefined;
}

export function resolveSeloCpf(
  selo: SeloItem,
  index: SeloTitularIndex,
): string | undefined {
  const direct = index.bySeloIdCpf.get(selo.id);
  if (direct) return direct;

  const locNorm = normalizeArea(selo.localizacao);
  const locNoPrefix = stripLeadingNumberPrefix(locNorm);
  const polyCore = extractPolyCore(selo.poligonal) || "";
  const sealNorm = normalizeSeal(selo.numero_selo);
  if (!sealNorm) return undefined;

  for (const locKey of locNoPrefix && locNoPrefix !== locNorm ? [locNorm, locNoPrefix] : [locNorm]) {
    const exact =
      index.byCompositeCpf.get(`${locKey}::${polyCore}::${sealNorm}`) ||
      index.byCompositeCpf.get(`${locKey}::::${sealNorm}`);
    if (exact) return exact;
  }

  const candidateLists = polyCore
    ? [index.byPolySealFuzzyCpf.get(`${polyCore}::${sealNorm}`) || []]
    : [index.byPolySealFuzzyCpf.get(`::${sealNorm}`) || []];

  for (const fuzzyList of candidateLists) {
    for (const entry of fuzzyList) {
      if (locationsLooselyMatch(selo.localizacao, entry.locNorm)) {
        return entry.cpf;
      }
    }
  }

  return undefined;
}

function scoreSeloForPdf(
  selo: SeloItem,
  clues: ParsedPdfFilenameClues,
  titular: string | undefined,
  seloCpf: string | undefined,
  extra?: {
    effectiveCpfDigits?: string;
    effectiveCpfOrigin?: "nome_arquivo" | "primeira_pagina";
    effectiveOwnerName?: string;
    effectiveOwnerTokens?: string[];
    totalSelosWithSameCode?: number;
    /** O usuário escolheu o NÚCLEO (localização) do lote e este selo pertence a ele. */
    scopeLocationConfirmed?: boolean;
    /** O usuário escolheu a POLIGONAL do lote e este selo pertence a ela. */
    scopePoligonalConfirmed?: boolean;
  },
): PdfMatchCandidate | null {
  const seloNorm = normalizeSeal(selo.numero_selo);
  if (!seloNorm) return null;

  const pdfCpf = extra?.effectiveCpfDigits || "";
  // Trava anticonflito rigorosa por CPF: se PDF e selo têm CPFs distintos, nunca vincula
  if (pdfCpf.length === 11 && seloCpf && seloCpf.length === 11 && pdfCpf !== seloCpf) {
    return null;
  }

  const exactCpfMatch = Boolean(
    pdfCpf.length === 11 && seloCpf && seloCpf.length === 11 && pdfCpf === seloCpf,
  );

  let score = 0;
  const reasons: string[] = [];

  if (exactCpfMatch) {
    score += 260;
    reasons.push(
      extra?.effectiveCpfOrigin === "primeira_pagina"
        ? `CPF 1ª página (${formatCpfDigits(pdfCpf)})`
        : `CPF exato (${formatCpfDigits(pdfCpf)})`,
    );
  }

  const isPrimarySealMatch = clues.primarySealCodesNorm.includes(seloNorm);
  const isSecondarySealMatch =
    !isPrimarySealMatch && clues.secondarySealCodesNorm.includes(seloNorm);

  if (isPrimarySealMatch) {
    score += 100;
    reasons.push(`Selo ${selo.numero_selo}`);
  } else if (isSecondarySealMatch) {
    score += 75;
    reasons.push(`Número ${selo.numero_selo}`);
  }

  // Cruzamento de localização para separar tokens geográficos de tokens de nome de pessoa
  const locNorm = normalizeArea(selo.localizacao);
  const locNoPrefix = stripLeadingNumberPrefix(locNorm);
  const areaWordSet = new Set(
    locNorm
      .split(" ")
      .filter((w) => w.length >= 2 && !STOPWORDS.has(w)),
  );
  const clueSet = new Set(clues.textTokens);

  let areaConfirmed = false;
  let strictAreaConfirmed = false;
  if (locNorm) {
    if (pathMatchesLocationStrict(clues.normalizedFullPath, locNorm)) {
      score += 45;
      areaConfirmed = true;
      strictAreaConfirmed = true;
      reasons.push(`Área ${selo.localizacao}`);
    } else {
      const areaWords = locNorm
        .split(" ")
        .filter((w) => w.length >= 3 && !GENERIC_AREA_WORDS.has(w) && !STOPWORDS.has(w));
      const locNums = extractNormalizedLocationNumbers(locNorm);
      const pathHasNumericConflict =
        locNums.length === 0 &&
        areaWords.some((w) => {
          const escaped = w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          return new RegExp(`(?:^|[^a-z0-9])${escaped}\\s+(?:0?\\d+|ii|iii|iv)\\b`, "i").test(
            clues.normalizedFullPath,
          );
        });
      if (areaWords.length > 0 && !pathHasNumericConflict) {
        const matchedAreaWords = areaWords.filter((w) => clueSet.has(w));
        if (matchedAreaWords.length > 0) {
          const areaBonus = Math.min(35, matchedAreaWords.length * 18);
          score += areaBonus;
          areaConfirmed = true;
          reasons.push(`Local (${matchedAreaWords.join(" ")})`);
        }
      }
    }
  }

  // Núcleo informado pelo usuário para o lote: a localização fica confirmada sem depender
  // de CPF, titular ou do nome da pasta.
  if (extra?.scopeLocationConfirmed && !areaConfirmed) {
    score += 45;
    areaConfirmed = true;
    strictAreaConfirmed = true;
    reasons.push(`Núcleo selecionado: ${selo.localizacao}`);
  }

  // Cruzamento de titular/proprietário (prioriza o trecho após o 4º separador ou extraído da 1ª página)
  const ownerTokensInput =
    extra?.effectiveOwnerTokens && extra.effectiveOwnerTokens.length > 0
      ? extra.effectiveOwnerTokens
      : clues.extractedOwnerTokens;
  const hasExplicitOwner = ownerTokensInput.length >= 2;
  const ownerCompareTokens = hasExplicitOwner ? ownerTokensInput : clues.textTokens;
  const titularTokens = extractNameTokens(titular);

  const matchedTitularTokens = titularTokens.filter((tok) =>
    ownerTokenMatches(tok, ownerCompareTokens),
  );
  const titularMatchedCount = matchedTitularTokens.length;
  const nonCommonSurnameMatches = matchedTitularTokens.filter(
    (tok) => !COMMON_SURNAMES.has(tok),
  ).length;

  const maxTokenLen = Math.max(
    titularTokens.length,
    hasExplicitOwner ? ownerTokensInput.length : titularTokens.length,
  );
  const ratio = maxTokenLen > 0 ? titularMatchedCount / maxTokenLen : 0;
  const firstMatches =
    titularTokens.length >= 1 &&
    ownerCompareTokens.length >= 1 &&
    ownerTokenMatches(titularTokens[0], [ownerCompareTokens[0]]);
  const firstNamePresent =
    titularTokens.length >= 1 &&
    ownerCompareTokens.length >= 1 &&
    (ownerTokenMatches(titularTokens[0], ownerCompareTokens) ||
      ownerTokenMatches(ownerCompareTokens[0], titularTokens));
  const firstAndLastMatch =
    titularTokens.length >= 2 &&
    ownerTokenMatches(titularTokens[0], ownerCompareTokens) &&
    ownerTokenMatches(titularTokens[titularTokens.length - 1], ownerCompareTokens);

  const strongTitularMatch =
    titularTokens.length >= 2 &&
    (exactCpfMatch || firstNamePresent) &&
    (titularMatchedCount >= 3 || ratio >= 0.75);
  const goodTitularMatch =
    !strongTitularMatch &&
    titularTokens.length >= 2 &&
    (exactCpfMatch || firstNamePresent) &&
    titularMatchedCount >= 2 &&
    (ratio >= 0.45 || firstAndLastMatch || nonCommonSurnameMatches >= 2);
  const exactFullTitularPhrase =
    titularTokens.length >= 2 &&
    titularMatchedCount === titularTokens.length &&
    (!hasExplicitOwner || ownerTokensInput.length === titularTokens.length);

  // Trava anticonflito rigorosa quando o PDF traz nome explícito do proprietário (>= 2 palavras) e NÃO houve confirmação por CPF exato
  if (!exactCpfMatch && hasExplicitOwner && titularTokens.length >= 2) {
    const pdfLastTok = ownerCompareTokens[ownerCompareTokens.length - 1];
    const titularLastTok = titularTokens[titularTokens.length - 1];
    const sharesSurnameEdge =
      ownerCompareTokens.length >= 2 &&
      (ownerTokenMatches(pdfLastTok, titularTokens) ||
        ownerTokenMatches(titularLastTok, ownerCompareTokens));
    const matchesAlmostFullTitular =
      titularMatchedCount >= 3 &&
      titularMatchedCount >= titularTokens.length - 1 &&
      ownerCompareTokens.length >= titularTokens.length - 1;
    const isIncompatibleOwner =
      !firstNamePresent ||
      titularMatchedCount === 0 ||
      (titularMatchedCount === 1 && !firstAndLastMatch && !firstMatches) ||
      (ownerCompareTokens.length >= 2 && !sharesSurnameEdge && !matchesAlmostFullTitular);
    if (isIncompatibleOwner) {
      // Nunca vincula PDF de um proprietário a outro selo apenas por prenome composto ou sobrenomes comuns (ex.: Maria do Carmo da Penha vs Maria do Carmo Alves Adriano)
      return null;
    }
  }

  if (strongTitularMatch) {
    score += 120;
    if (exactFullTitularPhrase) {
      score += 20;
    }
    reasons.push(`Titular (${titular})`);
    if ((hasExplicitOwner || exactCpfMatch) && isPrimarySealMatch) {
      reasons.push(`Localização identificada: ${selo.localizacao} (Pol. ${selo.poligonal})`);
    }
  } else if (goodTitularMatch) {
    score += 100;
    reasons.push(`Titular (${titular})`);
    if ((hasExplicitOwner || exactCpfMatch) && isPrimarySealMatch) {
      reasons.push(`Localização identificada: ${selo.localizacao} (Pol. ${selo.poligonal})`);
    }
  } else if (
    titularTokens.length === 1 &&
    titularMatchedCount === 1 &&
    titularTokens[0].length >= 4
  ) {
    score += 55;
    reasons.push(`Titular (${titular})`);
  } else if (
    titularMatchedCount === 1 &&
    titularTokens[0] &&
    ownerTokenMatches(titularTokens[0], ownerCompareTokens)
  ) {
    score += 20;
    reasons.push(`Nome parcial (${titular})`);
  } else if (!exactCpfMatch && titularTokens.length >= 2 && titularMatchedCount === 0) {
    const nonAreaClueTokens = clues.textTokens.filter((t) => !areaWordSet.has(t));
    if (nonAreaClueTokens.length >= 2) {
      return null;
    }
  }

  // Se o PDF trouxe nome explícito do proprietário (>= 2 palavras) sem confirmação por CPF e sem titular no selo:
  // - Se houver apenas 1 selo com esse código no app inteiro e o código principal coincidiu, vincula como selo único;
  // - Se existirem 2+ selos com o mesmo código em obras diferentes, mantém em revisão (score 62) para evitar envio errado.
  const isUniqueSealInApp = (extra?.totalSelosWithSameCode ?? 2) === 1;
  if (!exactCpfMatch && hasExplicitOwner && titularTokens.length === 0 && !strictAreaConfirmed) {
    if (isPrimarySealMatch && isUniqueSealInApp && !seloCpf) {
      score = Math.max(score, 92);
      reasons.push("Selo único no app (sem titular/CPF cadastrado p/ conferir)");
    } else {
      score = Math.min(score, 62);
      reasons.push("Sem titular indexado neste selo para confirmar");
    }
  }

  // Pista complementar de unidade numérica quando o código do arquivo difere na letra da quadra (ex.: U26 <-> C26)
  const seloTrailingDigits = extractTrailingDigits(seloNorm);
  const hasTitularSupport = strongTitularMatch || goodTitularMatch;
  if (
    !isPrimarySealMatch &&
    !isSecondarySealMatch &&
    (hasTitularSupport || exactCpfMatch) &&
    seloTrailingDigits &&
    clues.unitNumberTokens.includes(seloTrailingDigits)
  ) {
    score += 28;
    reasons.push(`Unidade ${seloTrailingDigits} (${selo.numero_selo})`);
  }

  // Sem código exato de selo e sem CPF exato: exige apoio suficiente de titular (evita falso positivo só por nome de área)
  if (!exactCpfMatch && !isPrimarySealMatch && !isSecondarySealMatch) {
    const allowedSingleWordOwner =
      titularTokens.length === 1 && titularMatchedCount === 1 && titularTokens[0].length >= 4;
    if (!hasTitularSupport && !allowedSingleWordOwner) {
      return null;
    }
  }

  // Cruzamento por poligonal (trava rígida quando PDF e selo informam poligonais diferentes sem CPF exato)
  const seloPolyCore = extractPolyCore(selo.poligonal) || "";
  if (clues.polyCoreHint && seloPolyCore && clues.polyCoreHint !== seloPolyCore) {
    if (!exactCpfMatch) {
      return null;
    }
    reasons.push(`Atenção: poligonal diverge (PDF ${clues.polyCoreHint} vs selo ${seloPolyCore})`);
  } else if (clues.polyCoreHint && seloPolyCore && clues.polyCoreHint === seloPolyCore) {
    score += 25;
    reasons.push(`Poligonal ${selo.poligonal}`);
  } else if (extra?.scopePoligonalConfirmed) {
    score += 25;
    reasons.push(`Poligonal selecionada: ${selo.poligonal}`);
  }

  // Permite que candidatos de mesmo código sem titular (score 62) apareçam na lista de revisão quando não houver titular confirmado
  if (score < 60) return null;
  if (score < 70 && !hasExplicitOwner && !exactCpfMatch) return null;

  return {
    selo,
    score,
    reasons,
    titular,
  };
}

/**
 * Cruza um lote de arquivos PDF com os selos cadastrados no sistema.
 * Disambigua selos repetidos entre obras distintas usando CPF (nome do arquivo ou 1ª página),
 * nome do titular/proprietário (`moradores_cpf` e `servicos_selos`), unidade numérica, área, poligonal e subpasta.
 */
export function matchPdfBatchToSelos(params: {
  files: PdfBatchInputFile[];
  selos: SeloItem[];
  areas?: AreaItem[];
  servicos?: ServicoTitularSource[];
  moradoresCpf?: MoradorCpfSource[];
  /**
   * Localização do lote informada pelo usuário. Quando presente, só os selos desse
   * NÚCLEO (e dessa POLIGONAL, se informada) são considerados, e QUADRA + UNIDADE
   * basta para identificar o selo — sem exigir CPF, titular ou leitura do PDF.
   */
  locationScope?: PdfLocationScope;
}): PdfBatchMatchResult[] {
  const scopeLocNorm = normalizeArea(params.locationScope?.localizacao || "");
  const scopePolyCore = extractPolyCore(params.locationScope?.poligonal || "");
  const baseActiveSelos = params.selos.filter((s) => !s.deleted_at);
  const titularIndex = buildSeloTitularIndex(
    params.servicos || [],
    params.moradoresCpf || [],
  );

  // Inclui selos vindos das planilhas Excel (moradores_cpf / servicos_selos) que ainda não foram
  // cadastrados na página inicial do checklist (public.selos), evitando "Nenhum selo encontrado".
  const areaByNorm = new Map<string, AreaItem>();
  for (const a of params.areas || []) {
    const k = normalizeArea(a.nome);
    if (k && !areaByNorm.has(k)) areaByNorm.set(k, a);
  }

  const pendingExcelSeloIds = new Set<string>();
  const virtualExcelSelos: SeloItem[] = [];
  const virtualKeySet = new Set<string>();

  const existsInBaseSelos = (loc: string, poly: string, numeroSelo: string): boolean => {
    const sNorm = normalizeSeal(numeroSelo);
    if (!sNorm) return false;
    const pCore = extractPolyCore(poly || "");
    return baseActiveSelos.some((s) => {
      if (normalizeSeal(s.numero_selo) !== sNorm) return false;
      if (!locationsLooselyMatch(s.localizacao, loc)) return false;
      const sPoly = extractPolyCore(s.poligonal || "");
      if (pCore && sPoly && pCore !== sPoly) return false;
      return true;
    });
  };

  const addPendingExcelSeal = (loc: string, poly: string, numeroSelo: string, keyHint?: string) => {
    const cleanLoc = String(loc || "").trim();
    const cleanSeal = String(numeroSelo || "").trim();
    if (!cleanLoc || !cleanSeal) return;
    const sNorm = normalizeSeal(cleanSeal);
    const pCore = extractPolyCore(poly || "") || "";
    const lNorm = normalizeArea(cleanLoc);
    if (!sNorm || !lNorm) return;
    if (existsInBaseSelos(cleanLoc, poly, cleanSeal)) return;
    const vKey = `${lNorm}::${pCore}::${sNorm}`;
    if (virtualKeySet.has(vKey)) return;
    virtualKeySet.add(vKey);

    const matchedArea = areaByNorm.get(lNorm);
    const id = `pending-excel::${keyHint || vKey}`;
    pendingExcelSeloIds.add(id);
    virtualExcelSelos.push({
      id,
      area_id: matchedArea?.id || null,
      numero_selo: cleanSeal.toUpperCase(),
      localizacao: matchedArea?.nome || cleanLoc,
      poligonal: String(poly || "").trim() || "1",
      // Um PDF/planilha sem data não comprova início de obra. A data real é buscada
      // somente se o administrador autorizar explicitamente a criação do selo.
      data_inicio: "",
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      laudo_pdf_url: null,
      deleted_at: null,
    });
  };

  for (const m of params.moradoresCpf || []) {
    if (m.selo_id && baseActiveSelos.some((s) => s.id === m.selo_id)) continue;
    addPendingExcelSeal(m.localizacao, m.poligonal || "", m.numero_selo, m.chave_unica);
  }

  for (const row of params.servicos || []) {
    if (row.selo_id && baseActiveSelos.some((s) => s.id === row.selo_id)) continue;
    const seloCode =
      String(row.seloConcatenado || "").trim() ||
      `${String(row.colunaI || "").trim()}${String(row.colunaJ || "").trim()}`.trim();
    const loc = String(row.localizacaoTratada || row.colunaG || "").trim();
    const poly = String(row.poligonalTratada || "").trim();
    if (loc && seloCode) {
      addPendingExcelSeal(loc, poly, seloCode);
    }
  }

  const activeSelos = [...baseActiveSelos, ...virtualExcelSelos].filter((s) => {
    if (scopeLocNorm && normalizeArea(s.localizacao) !== scopeLocNorm) return false;
    if (scopePolyCore && extractPolyCore(s.poligonal) !== scopePolyCore) return false;
    return true;
  });

  // Pré-computa titular, CPF e índices invertidos uma única vez
  const titularBySeloId = new Map<string, string | undefined>();
  const cpfBySeloId = new Map<string, string | undefined>();
  const selosByTitularToken = new Map<string, SeloItem[]>();
  const selosByNorm = new Map<string, SeloItem[]>();
  const selosByCpfDigits = new Map<string, SeloItem[]>();

  for (const s of activeSelos) {
    const owner = resolveSeloTitular(s, titularIndex);
    const seloCpf = resolveSeloCpf(s, titularIndex);
    titularBySeloId.set(s.id, owner);
    cpfBySeloId.set(s.id, seloCpf);

    const key = normalizeSeal(s.numero_selo);
    if (key) {
      const list = selosByNorm.get(key) || [];
      list.push(s);
      selosByNorm.set(key, list);
    }

    if (seloCpf) {
      const listCpf = selosByCpfDigits.get(seloCpf) || [];
      listCpf.push(s);
      selosByCpfDigits.set(seloCpf, listCpf);
    }

    if (owner) {
      const seenTokens = new Set<string>();
      for (const tok of extractNameTokens(owner)) {
        if (seenTokens.has(tok)) continue;
        seenTokens.add(tok);
        const list = selosByTitularToken.get(tok) || [];
        list.push(s);
        selosByTitularToken.set(tok, list);
      }
    }
  }

  type MatchResultBase = Omit<
    PdfBatchMatchResult,
    "variant" | "documentKey" | "documentGroupSize" | "isPrimaryVariant"
  >;

  const initialResults: MatchResultBase[] = params.files.map((input) => {
    const relativePath = input.relativePath || input.fileName;
    const baseClues = parsePdfFilenameClues(input.fileName, relativePath);

    const contentCpfDigits = normalizeCpfDigitsWithPad(input.pdfContentCpf || "");
    const filenameCpfDigits = normalizeCpfDigitsWithPad(baseClues.extractedCpf || "");
    const effectiveCpfDigits = contentCpfDigits || filenameCpfDigits || undefined;
    const effectiveCpfOrigin: "nome_arquivo" | "primeira_pagina" | undefined = contentCpfDigits
      ? "primeira_pagina"
      : filenameCpfDigits
        ? "nome_arquivo"
        : undefined;

    const effectiveOwnerName = baseClues.extractedOwnerName || input.pdfContentOwner;
    const effectiveOwnerTokens =
      baseClues.extractedOwnerTokens.length > 0
        ? baseClues.extractedOwnerTokens
        : extractNameTokens(input.pdfContentOwner);

    const clues: ParsedPdfFilenameClues = {
      ...baseClues,
      extractedOwnerName: effectiveOwnerName,
      extractedOwnerTokens: effectiveOwnerTokens,
      extractedCpf: effectiveCpfDigits || baseClues.extractedCpf,
    };

    // Pool candidato: união de selos por CPF exato, código coincidente E tokens do titular
    const candidateSealIds = new Set<string>();
    const candidatePool: SeloItem[] = [];

    const directMoradorHits = effectiveCpfDigits
      ? titularIndex.byCpfDigits.get(effectiveCpfDigits) || []
      : [];

    if (effectiveCpfDigits) {
      for (const s of selosByCpfDigits.get(effectiveCpfDigits) || []) {
        if (!candidateSealIds.has(s.id)) {
          candidateSealIds.add(s.id);
          candidatePool.push(s);
        }
      }
      // Fallback direto em moradores_cpf caso o nome da comunidade no Excel difira do nome na planilha RNL2 Lotes
      for (const mHit of directMoradorHits) {
        if (mHit.selo_id) {
          const directSelo = activeSelos.find((s) => s.id === mHit.selo_id);
          if (directSelo && !candidateSealIds.has(directSelo.id)) {
            candidateSealIds.add(directSelo.id);
            candidatePool.push(directSelo);
          }
        }
        const mSealNorm = normalizeSeal(mHit.numero_selo || "");
        const mPolyCore = extractPolyCore(mHit.poligonal || "");
        if (mSealNorm) {
          const sameSealSelos = selosByNorm.get(mSealNorm) || [];
          let addedForHit = false;
          for (const s of sameSealSelos) {
            if (
              locationsLooselyMatch(s.localizacao, mHit.localizacao || "") &&
              !candidateSealIds.has(s.id)
            ) {
              candidateSealIds.add(s.id);
              candidatePool.push(s);
              addedForHit = true;
            }
          }
          // Se Excel e RNL2 divergirem na escrita da localização, tenta match único por selo + poligonal
          if (!addedForHit && sameSealSelos.length > 0) {
            const polyFiltered = mPolyCore
              ? sameSealSelos.filter((s) => extractPolyCore(s.poligonal || "") === mPolyCore)
              : sameSealSelos;
            if (polyFiltered.length === 1 && !candidateSealIds.has(polyFiltered[0].id)) {
              candidateSealIds.add(polyFiltered[0].id);
              candidatePool.push(polyFiltered[0]);
            }
          }
        }
      }
    }

    for (const code of [...clues.primarySealCodesNorm, ...clues.secondarySealCodesNorm]) {
      const matched = selosByNorm.get(code) || [];
      for (const s of matched) {
        if (!candidateSealIds.has(s.id)) {
          candidateSealIds.add(s.id);
          candidatePool.push(s);
        }
      }
    }

    for (const tok of [...clues.extractedOwnerTokens, ...clues.textTokens]) {
      const matchedByOwner = selosByTitularToken.get(tok) || [];
      for (const s of matchedByOwner) {
        if (!candidateSealIds.has(s.id)) {
          candidateSealIds.add(s.id);
          candidatePool.push(s);
        }
      }
    }

    const scored: PdfMatchCandidate[] = [];
    for (const s of candidatePool) {
      const sNorm = normalizeSeal(s.numero_selo);
      const sPolyCore = extractPolyCore(s.poligonal || "");
      let resolvedTitularForSelo = titularBySeloId.get(s.id);
      let resolvedCpfForSelo = cpfBySeloId.get(s.id);
      if (!resolvedCpfForSelo && effectiveCpfDigits && directMoradorHits.length > 0) {
        const sameNormList = sNorm ? selosByNorm.get(sNorm) || [] : [];
        const matchedMorador = directMoradorHits.find((mHit) => {
          if (mHit.selo_id === s.id) return true;
          if (normalizeSeal(mHit.numero_selo || "") !== sNorm) return false;
          if (locationsLooselyMatch(s.localizacao, mHit.localizacao || "")) return true;
          const mPolyCore = extractPolyCore(mHit.poligonal || "");
          if (mPolyCore && sPolyCore && mPolyCore === sPolyCore) {
            const polyMatches = sameNormList.filter(
              (c) => extractPolyCore(c.poligonal || "") === mPolyCore,
            );
            if (polyMatches.length === 1) return true;
          }
          return false;
        });
        if (matchedMorador) {
          resolvedCpfForSelo = effectiveCpfDigits;
          if (!resolvedTitularForSelo && matchedMorador.proprietario) {
            resolvedTitularForSelo = matchedMorador.proprietario;
          }
        }
      }

      const cand = scoreSeloForPdf(s, clues, resolvedTitularForSelo, resolvedCpfForSelo, {
        effectiveCpfDigits,
        effectiveCpfOrigin,
        effectiveOwnerName,
        effectiveOwnerTokens,
        totalSelosWithSameCode: sNorm ? (selosByNorm.get(sNorm) || []).length : 0,
        scopeLocationConfirmed: Boolean(scopeLocNorm),
        scopePoligonalConfirmed: Boolean(scopePolyCore),
      });
      if (cand) scored.push(cand);
    }

    scored.sort((a, b) => {
      if (b.score !== a.score) return b.score - a.score;
      const aNoPdf = a.selo.laudo_pdf_url ? 1 : 0;
      const bNoPdf = b.selo.laudo_pdf_url ? 1 : 0;
      if (aNoPdf !== bNoPdf) return aNoPdf - bNoPdf;
      return a.selo.localizacao.localeCompare(b.selo.localizacao, "pt-BR", {
        sensitivity: "base",
      });
    });

    const inferFolderArea = (): string => {
      if (!relativePath || !relativePath.includes("/")) return "Área não identificada";
      const parts = relativePath.split(/[/\\]+/).filter(Boolean);
      return parts.length > 1 ? parts[0] : "Área não identificada";
    };

    if (scored.length === 0) {
      const pdfCode = clues.rawCodeLabel || "Sem código";
      return {
        id: input.id,
        fileName: input.fileName,
        relativePath,
        sizeBytes: input.sizeBytes ?? input.file?.size ?? 0,
        file: input.file,
        clues,
        effectiveCpfDigits,
        effectiveCpfOrigin,
        pdfPage1Status: input.pdfPage1Status,
        status: "unmatched",
        matchedSelo: null,
        candidates: [],
        score: 0,
        matchReasons: [],
        alreadyHasPdf: false,
        duplicateTargetInBatch: false,
        divergence: {
          isDivergent: true,
          category: "sem_vinculo",
          pdfCode,
          appCode: "Não encontrado",
          area: inferFolderArea(),
          reason:
            effectiveCpfDigits
              ? `CPF ${formatCpfDigits(effectiveCpfDigits)} (${effectiveCpfOrigin === "primeira_pagina" ? "lido na 1ª página" : "no nome do arquivo"})${clues.extractedOwnerName ? ` · ${clues.extractedOwnerName}` : ""} não localizado sem conflito nos selos cadastrados.`
              : clues.quadraUnidadeTag
                ? `PDF usa ${clues.quadraUnidadeTag.rawPair} (selo ${clues.quadraUnidadeTag.quadra}${clues.quadraUnidadeTag.unidade}${clues.extractedOwnerName ? ` · Titular: ${clues.extractedOwnerName}` : ""}), não encontrado com segurança em nenhuma área sem conflito.`
                : "PDF sem selo correspondente cadastrado (verificar área, código, CPF ou titular).",
        },
      };
    }

    const top = scored[0];
    const second = scored[1];
    const isDisambiguated =
      top.score >= 70 && (!second || top.score - second.score >= 15);

    if (isDisambiguated) {
      const seloNorm = normalizeSeal(top.selo.numero_selo);
      const isDirectSealMatch =
        clues.primarySealCodesNorm.includes(seloNorm) ||
        clues.secondarySealCodesNorm.includes(seloNorm);
      const matchedCpfDigits = cpfBySeloId.get(top.selo.id) || (effectiveCpfDigits && top.score >= 260 ? effectiveCpfDigits : undefined);
      const matchedCpfFormatted = matchedCpfDigits ? formatCpfDigits(matchedCpfDigits) : undefined;

      // Verifica se já existe título de PDF catalogado no banco moradores_cpf para este selo ou CPF
      const catalogSource =
        titularIndex.bySeloIdCatalog.get(top.selo.id) ||
        (matchedCpfDigits ? titularIndex.byCpfCatalog.get(matchedCpfDigits) : undefined) ||
        (effectiveCpfDigits ? titularIndex.byCpfCatalog.get(effectiveCpfDigits) : undefined);

      let catalogMatch: PdfCatalogTitleMatch | undefined;
      if (catalogSource && (catalogSource.pdf_titulo || catalogSource.pdf_titulo_base)) {
        const catFileName = String(
          catalogSource.pdf_titulo || catalogSource.pdf_titulo_base || "",
        ).trim();
        const catVariant = parsePdfFileVariant(catFileName);
        const catBase = String(catalogSource.pdf_titulo_base || catVariant.baseFileName).trim();
        const inVariant = parsePdfFileVariant(input.fileName);

        const sameBase =
          normalizeBasePdfTitle(inVariant.baseFileName) === normalizeBasePdfTitle(catBase);
        let relation: PdfCatalogTitleMatch["relation"] = "outro_arquivo";
        if (sameBase) {
          const inVer = inVariant.versionNumber ?? 0;
          const catVer = catVariant.versionNumber ?? 0;
          if (inVer > catVer) {
            relation = "nova_versao";
          } else if (inVer < catVer) {
            relation = "versao_mais_antiga";
          } else {
            relation = "mesma_versao_ou_copia";
          }
        }
        catalogMatch = {
          catalogedFileName: catFileName,
          catalogedBaseName: catBase,
          relation,
          catalogedUrl: catalogSource.pdf_url || top.selo.laudo_pdf_url || undefined,
        };
      }

      let divergence: PdfCodeDivergenceInfo;
      if (
        clues.quadraUnidadeTag &&
        clues.quadraUnidadeTag.combinedNorm === seloNorm
      ) {
        divergence = {
          isDivergent: true,
          category: "padrao_qu",
          pdfCode: clues.quadraUnidadeTag.rawPair,
          appCode: top.selo.numero_selo,
          area: top.selo.localizacao,
          reason: `Sistema emissor separou Quadra (${clues.quadraUnidadeTag.quadra}) e Unidade (${clues.quadraUnidadeTag.unidade}) como ${clues.quadraUnidadeTag.rawPair}; no app é ${top.selo.numero_selo}.`,
        };
      } else if (!isDirectSealMatch) {
        const hadNoCode =
          clues.primarySealCodesNorm.length === 0 &&
          clues.secondarySealCodesNorm.length === 0;
        const viaCpfHint =
          effectiveCpfOrigin === "primeira_pagina" && matchedCpfFormatted
            ? `CPF da 1ª página (${matchedCpfFormatted})`
            : matchedCpfFormatted
              ? `CPF (${matchedCpfFormatted})`
              : null;
        divergence = {
          isDivergent: true,
          category: hadNoCode ? "somente_titular" : "codigo_diferente",
          pdfCode: clues.rawCodeLabel,
          appCode: top.selo.numero_selo,
          area: top.selo.localizacao,
          reason: hadNoCode
            ? `Nome do PDF sem código de selo; vinculado pelo ${viaCpfHint ? `${viaCpfHint} · ` : ""}titular (${top.titular || "—"}).`
            : `Código do arquivo (${clues.rawCodeLabel}) diverge do selo no app (${top.selo.numero_selo}); vinculado pelo ${viaCpfHint ? `${viaCpfHint} · ` : ""}titular (${top.titular || "—"}).`,
        };
      } else {
        divergence = {
          isDivergent: false,
          category: "exato",
          pdfCode: clues.rawCodeLabel,
          appCode: top.selo.numero_selo,
          area: top.selo.localizacao,
          reason: "Código compatível com o app.",
        };
      }

      const seloAlreadyHasPdf = Boolean(
        (top.selo.laudo_pdf_url && top.selo.laudo_pdf_url.trim()) ||
          (catalogMatch &&
            (catalogMatch.relation === "mesma_versao_ou_copia" ||
              catalogMatch.relation === "versao_mais_antiga")),
      );

      const isPendingChecklistSeal = pendingExcelSeloIds.has(top.selo.id);
      const isUniqueSealMatch = top.reasons.some((r) => r.startsWith("Selo único no app"));
      const isAutoMatch100 =
        top.score >= 260 ||
        top.score >= 175 ||
        (isUniqueSealMatch && top.score >= 92);

      return {
        id: input.id,
        fileName: input.fileName,
        relativePath,
        sizeBytes: input.sizeBytes ?? input.file?.size ?? 0,
        file: input.file,
        clues,
        effectiveCpfDigits,
        effectiveCpfOrigin,
        pdfPage1Status: input.pdfPage1Status,
        status: "matched",
        matchedSelo: top.selo,
        matchedTitular: top.titular,
        matchedCpf: matchedCpfFormatted,
        candidates: scored.slice(0, 6),
        score: top.score,
        matchReasons: top.reasons,
        alreadyHasPdf:
          catalogMatch?.relation === "nova_versao" ? false : seloAlreadyHasPdf,
        catalogMatch,
        duplicateTargetInBatch: false,
        divergence,
        willCreateSeloInChecklist: isPendingChecklistSeal,
        isAutoMatch100,
      };
    }

    const candidateAreas = Array.from(
      new Set(scored.slice(0, 4).map((c) => c.selo.localizacao).filter(Boolean)),
    );
    const missingOwnerConfirm = top.score < 70 && Boolean(clues.extractedOwnerName);
    return {
      id: input.id,
      fileName: input.fileName,
      relativePath,
      sizeBytes: input.sizeBytes ?? input.file?.size ?? 0,
      file: input.file,
      clues,
      effectiveCpfDigits,
      effectiveCpfOrigin,
      pdfPage1Status: input.pdfPage1Status,
      status: "ambiguous",
      matchedSelo: null,
      candidates: scored.slice(0, 8),
      score: top.score,
      matchReasons: top.reasons,
      alreadyHasPdf: false,
      duplicateTargetInBatch: false,
      divergence: {
        isDivergent: true,
        category: "ambiguo",
        pdfCode: clues.rawCodeLabel,
        appCode: scored.slice(0, 3).map((c) => c.selo.numero_selo).join(" / "),
        area: candidateAreas.join(" · ") || inferFolderArea(),
        reason: missingOwnerConfirm
          ? `Selo candidato sem titular '${clues.extractedOwnerName}' indexado em servicos_selos/moradores_cpf; bloqueado para evitar envio à localização errada.`
          : `Múltiplos selos possíveis (${scored.length}): falta área/poligonal/CPF/titular único para desambiguar.`,
      },
    };
  });

  // Agrupa cópias `(1)` e versões `(01)` do mesmo laudo e marca colisão somente quando
  // DOCUMENTOS DIFERENTES do lote apontam para o mesmo selo.id.
  const withDocs = initialResults.map((r) => ({
    result: r,
    variant: parsePdfFileVariant(r.fileName),
    documentKey: buildPdfDocumentKey({
      fileName: r.fileName,
      relativePath: r.relativePath,
      targetSeloId: r.matchedSelo?.id ?? null,
    }),
  }));

  const docKeysBySelo = new Map<string, Set<string>>();
  const membersByDoc = new Map<string, typeof withDocs>();
  for (const entry of withDocs) {
    const members = membersByDoc.get(entry.documentKey) || [];
    members.push(entry);
    membersByDoc.set(entry.documentKey, members);
    const seloId = entry.result.matchedSelo?.id;
    if (seloId) {
      const keys = docKeysBySelo.get(seloId) || new Set<string>();
      keys.add(entry.documentKey);
      docKeysBySelo.set(seloId, keys);
    }
  }

  const primaryIdByDoc = new Map<string, string>();
  for (const [key, members] of membersByDoc) {
    const sorted = [...members].sort((a, b) => comparePdfVariantsForPrimary(a.variant, b.variant));
    primaryIdByDoc.set(key, sorted[0].result.id);
  }

  return withDocs.map(({ result, variant, documentKey }) => {
    const duplicateTargetInBatch = Boolean(
      result.matchedSelo && (docKeysBySelo.get(result.matchedSelo.id)?.size || 0) > 1,
    );
    const isPrimaryVariant = primaryIdByDoc.get(documentKey) === result.id;
    return {
      ...result,
      duplicateTargetInBatch,
      isAutoMatch100: Boolean(
        result.isAutoMatch100 && !duplicateTargetInBatch && isPrimaryVariant,
      ),
      variant,
      documentKey,
      documentGroupSize: (membersByDoc.get(documentKey) || []).length,
      isPrimaryVariant,
    };
  });
}
