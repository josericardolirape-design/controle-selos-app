import { normalizeArea, normalizeSeal } from "../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";

export interface PdfBatchInputFile {
  id: string;
  fileName: string;
  relativePath?: string;
  sizeBytes?: number;
  file?: File;
}

export interface ParsedPdfFilenameClues {
  /** Códigos de selo normalizados por prioridade (ex.: "u26", "a14", "104") */
  primarySealCodesNorm: string[];
  /** Códigos numéricos secundários encontrados no nome */
  secondarySealCodesNorm: string[];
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

export interface PdfBatchMatchResult {
  id: string;
  fileName: string;
  relativePath: string;
  sizeBytes: number;
  file?: File;
  clues: ParsedPdfFilenameClues;
  status: PdfBatchMatchStatus;
  matchedSelo: SeloItem | null;
  matchedTitular?: string;
  candidates: PdfMatchCandidate[];
  score: number;
  matchReasons: string[];
  alreadyHasPdf: boolean;
  duplicateTargetInBatch: boolean;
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
  localizacao_normalizada?: string;
  poligonal_normalizada?: string;
  selo_normalizado?: string;
};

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

function stripPdfExtension(name: string): string {
  return String(name || "").replace(/\.pdf$/i, "").trim();
}

function addUnique(list: string[], value: string) {
  const clean = value.trim();
  if (clean && !list.includes(clean)) {
    list.push(clean);
  }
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

/**
 * Extrai pistas estruturadas de nomes reais de PDFs e subpastas, como:
 * - `QC_U26_LE_08957836497_Maria_dos_Dores_da_Silva.pdf`
 * - `Selo A14 - Alto da Bica.pdf`
 * - `Passarinho/Poligonal 2/H11_Maria_das_Dores.pdf`
 */
export function parsePdfFilenameClues(
  fileName: string,
  relativePath = "",
): ParsedPdfFilenameClues {
  const baseName = stripPdfExtension(fileName);
  const fullDisplay = relativePath ? stripPdfExtension(relativePath) : baseName;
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

  // 2. Padrões explícitos de selo no nome do arquivo: QC_U26_..., Selo A14, Selo_02
  const qcMatches = baseName.matchAll(/(?:^|[_\-\s/])qc[_\-\s]+([a-z0-9]{1,8})(?=[_\-\s.]|$)/gi);
  for (const m of qcMatches) {
    const codeNorm = normalizeSeal(m[1]);
    if (codeNorm && !isIgnoredAlphaToken(codeNorm) && !isLikelyCpfOrCnpjOrYear(codeNorm)) {
      addUnique(primarySealCodesNorm, codeNorm);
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
    const prevNorm = i > 0 ? normalizeArea(rawBaseTokens[i - 1]) : "";
    const tokNorm = normalizeSeal(rawTok);
    if (!tokNorm || isIgnoredAlphaToken(tokNorm) || isLikelyCpfOrCnpjOrYear(rawTok)) {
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

  // 4. Tokens de texto para cruzar localização e proprietário
  const textTokens: string[] = [];
  for (const tok of normFull.split(" ")) {
    if (!tok || tok.length < 2) continue;
    if (STOPWORDS.has(tok)) continue;
    if (/^\d+$/.test(tok)) continue;
    if (primarySealCodesNorm.includes(normalizeSeal(tok))) continue;
    addUnique(textTokens, tok);
  }

  return {
    primarySealCodesNorm,
    secondarySealCodesNorm,
    polyCoreHint,
    textTokens,
    normalizedFullPath: normFull || normBase,
  };
}

export interface SeloTitularIndex {
  bySeloId: Map<string, string>;
  byComposite: Map<string, string>;
}

/**
 * Indexa o nome do proprietário (titular) por `selo_id` e por chave composta
 * `(localizacao, poligonal, numero_selo)` a partir de `servicos_selos`.
 */
export function buildSeloTitularIndex(
  servicos: ServicoTitularSource[],
): SeloTitularIndex {
  const bySeloId = new Map<string, string>();
  const byComposite = new Map<string, string>();

  for (const row of servicos) {
    const owner = String(row.proprietario || "").replace(/\s+/g, " ").trim();
    if (!owner) continue;

    if (row.selo_id && !bySeloId.has(row.selo_id)) {
      bySeloId.set(row.selo_id, owner);
    }

    const locNorm = normalizeArea(row.localizacao_normalizada || row.localizacaoTratada || "");
    const polyCore =
      extractPolyCore(row.poligonal_normalizada || row.poligonalTratada || "") || "";
    const sealCandidate =
      row.selo_normalizado ||
      row.seloConcatenado ||
      (row.chaveConcatenada ? String(row.chaveConcatenada).split("::").pop() : "") ||
      `${row.colunaI || ""}${row.colunaJ || ""}`;
    const sealNorm = normalizeSeal(sealCandidate || "");

    if (locNorm && sealNorm) {
      const compKey = `${locNorm}::${polyCore}::${sealNorm}`;
      if (!byComposite.has(compKey)) {
        byComposite.set(compKey, owner);
      }
      const noPolyKey = `${locNorm}::::${sealNorm}`;
      if (!byComposite.has(noPolyKey)) {
        byComposite.set(noPolyKey, owner);
      }
    }
  }

  return { bySeloId, byComposite };
}

export function resolveSeloTitular(
  selo: SeloItem,
  index: SeloTitularIndex,
): string | undefined {
  const direct = index.bySeloId.get(selo.id);
  if (direct) return direct;

  const locNorm = normalizeArea(selo.localizacao);
  const polyCore = extractPolyCore(selo.poligonal) || "";
  const sealNorm = normalizeSeal(selo.numero_selo);

  return (
    index.byComposite.get(`${locNorm}::${polyCore}::${sealNorm}`) ||
    index.byComposite.get(`${locNorm}::::${sealNorm}`)
  );
}

function extractNameTokens(name: string | undefined): string[] {
  if (!name) return [];
  return normalizeArea(name)
    .split(" ")
    .filter((tok) => tok.length >= 2 && !STOPWORDS.has(tok) && !/^\d+$/.test(tok));
}

function scoreSeloForPdf(
  selo: SeloItem,
  clues: ParsedPdfFilenameClues,
  titular: string | undefined,
): PdfMatchCandidate | null {
  const seloNorm = normalizeSeal(selo.numero_selo);
  if (!seloNorm) return null;

  let score = 0;
  const reasons: string[] = [];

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

  // Cruzamento de titular/proprietário
  const titularTokens = extractNameTokens(titular);
  let titularMatchedCount = 0;
  if (titularTokens.length > 0 && clues.textTokens.length > 0) {
    const clueSet = new Set(clues.textTokens);
    for (const tok of titularTokens) {
      if (clueSet.has(tok)) {
        titularMatchedCount += 1;
      }
    }
    if (titularMatchedCount >= 2) {
      score += 55;
      reasons.push(`Titular (${titular})`);
    } else if (titularMatchedCount === 1 && titularTokens[0] && clueSet.has(titularTokens[0])) {
      score += 20;
      reasons.push(`Nome parcial (${titular})`);
    }
  }

  // Fallback somente quando não há código de selo no nome, mas titular é inequívoco
  if (!isPrimarySealMatch && !isSecondarySealMatch) {
    const ratio = titularTokens.length > 0 ? titularMatchedCount / titularTokens.length : 0;
    if (titularMatchedCount < 2 || ratio < 0.6) {
      return null;
    }
    score += 35; // garante mínimo para competir caso localização/poligonal confirme
  }

  // Cruzamento por localização (nome completo ou palavras significativas no caminho/arquivo)
  const locNorm = normalizeArea(selo.localizacao);
  if (locNorm) {
    if (clues.normalizedFullPath.includes(locNorm)) {
      score += 45;
      reasons.push(`Área ${selo.localizacao}`);
    } else {
      const areaWords = locNorm
        .split(" ")
        .filter((w) => w.length >= 3 && !GENERIC_AREA_WORDS.has(w) && !STOPWORDS.has(w));
      if (areaWords.length > 0) {
        const matchedAreaWords = areaWords.filter((w) => clues.textTokens.includes(w));
        if (matchedAreaWords.length > 0) {
          const areaBonus = Math.min(35, matchedAreaWords.length * 18);
          score += areaBonus;
          reasons.push(`Local (${matchedAreaWords.join(" ")})`);
        }
      }
    }
  }

  // Cruzamento por poligonal
  const seloPolyCore = extractPolyCore(selo.poligonal) || "";
  if (clues.polyCoreHint && seloPolyCore && clues.polyCoreHint === seloPolyCore) {
    score += 25;
    reasons.push(`Poligonal ${selo.poligonal}`);
  }

  if (score < 70) return null;

  return {
    selo,
    score,
    reasons,
    titular,
  };
}

/**
 * Cruza um lote de arquivos PDF com os selos cadastrados no sistema.
 * Disambigua selos repetidos entre obras distintas usando área, poligonal,
 * subpasta (`webkitRelativePath`) e nome do proprietário (`servicos_selos`).
 */
export function matchPdfBatchToSelos(params: {
  files: PdfBatchInputFile[];
  selos: SeloItem[];
  areas?: AreaItem[];
  servicos?: ServicoTitularSource[];
}): PdfBatchMatchResult[] {
  const activeSelos = params.selos.filter((s) => !s.deleted_at);
  const titularIndex = buildSeloTitularIndex(params.servicos || []);

  // Pré-computa titular por selo uma única vez
  const titularBySeloId = new Map<string, string | undefined>();
  for (const s of activeSelos) {
    titularBySeloId.set(s.id, resolveSeloTitular(s, titularIndex));
  }

  // Índice rápido por selo normalizado para evitar varredura O(F*S) completa quando há código
  const selosByNorm = new Map<string, SeloItem[]>();
  for (const s of activeSelos) {
    const key = normalizeSeal(s.numero_selo);
    if (!key) continue;
    const list = selosByNorm.get(key) || [];
    list.push(s);
    selosByNorm.set(key, list);
  }

  const initialResults: PdfBatchMatchResult[] = params.files.map((input) => {
    const relativePath = input.relativePath || input.fileName;
    const clues = parsePdfFilenameClues(input.fileName, relativePath);

    // Pool candidato: se achou códigos no nome, testa esses selos primeiro; caso contrário, testa todos (fallback titular)
    const candidateSealIds = new Set<string>();
    const candidatePool: SeloItem[] = [];

    for (const code of [...clues.primarySealCodesNorm, ...clues.secondarySealCodesNorm]) {
      const matched = selosByNorm.get(code) || [];
      for (const s of matched) {
        if (!candidateSealIds.has(s.id)) {
          candidateSealIds.add(s.id);
          candidatePool.push(s);
        }
      }
    }

    const poolToScore = candidatePool.length > 0 ? candidatePool : activeSelos;
    const scored: PdfMatchCandidate[] = [];

    for (const s of poolToScore) {
      const cand = scoreSeloForPdf(s, clues, titularBySeloId.get(s.id));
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

    if (scored.length === 0) {
      return {
        id: input.id,
        fileName: input.fileName,
        relativePath,
        sizeBytes: input.sizeBytes ?? input.file?.size ?? 0,
        file: input.file,
        clues,
        status: "unmatched",
        matchedSelo: null,
        candidates: [],
        score: 0,
        matchReasons: [],
        alreadyHasPdf: false,
        duplicateTargetInBatch: false,
      };
    }

    const top = scored[0];
    const second = scored[1];
    const isDisambiguated = !second || top.score - second.score >= 15;

    if (isDisambiguated) {
      return {
        id: input.id,
        fileName: input.fileName,
        relativePath,
        sizeBytes: input.sizeBytes ?? input.file?.size ?? 0,
        file: input.file,
        clues,
        status: "matched",
        matchedSelo: top.selo,
        matchedTitular: top.titular,
        candidates: scored.slice(0, 6),
        score: top.score,
        matchReasons: top.reasons,
        alreadyHasPdf: Boolean(top.selo.laudo_pdf_url && top.selo.laudo_pdf_url.trim()),
        duplicateTargetInBatch: false,
      };
    }

    return {
      id: input.id,
      fileName: input.fileName,
      relativePath,
      sizeBytes: input.sizeBytes ?? input.file?.size ?? 0,
      file: input.file,
      clues,
      status: "ambiguous",
      matchedSelo: null,
      candidates: scored.slice(0, 8),
      score: top.score,
      matchReasons: top.reasons,
      alreadyHasPdf: false,
      duplicateTargetInBatch: false,
    };
  });

  // Marca colisões dentro do próprio lote (dois PDFs apontando para o mesmo selo.id)
  const targetCounts = new Map<string, number>();
  for (const r of initialResults) {
    if (r.matchedSelo) {
      targetCounts.set(r.matchedSelo.id, (targetCounts.get(r.matchedSelo.id) || 0) + 1);
    }
  }

  return initialResults.map((r) =>
    r.matchedSelo && (targetCounts.get(r.matchedSelo.id) || 0) > 1
      ? { ...r, duplicateTargetInBatch: true }
      : r,
  );
}
