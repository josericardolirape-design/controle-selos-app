export interface ExtractedFirstPageIdentity {
  cpfDigits?: string;
  cpfFormatted?: string;
  ownerName?: string;
  cpfSourceLabel?: string;
}

export type PdfFirstPageReadStatus =
  | "cpf_encontrado"
  | "texto_sem_cpf"
  | "sem_texto_imagem"
  | "erro";

export interface PdfFirstPageReadResult {
  status: PdfFirstPageReadStatus;
  cpfDigits?: string;
  cpfFormatted?: string;
  ownerName?: string;
  textLength: number;
  errorMessage?: string;
}

export function formatCpfDigits(digitsOrRaw: string): string {
  const digits = String(digitsOrRaw || "").replace(/\D/g, "");
  if (digits.length !== 11) return String(digitsOrRaw || "").trim();
  return `${digits.slice(0, 3)}.${digits.slice(3, 6)}.${digits.slice(6, 9)}-${digits.slice(9, 11)}`;
}

export function isValidCpfDigits(digitsOrRaw: string): boolean {
  const digits = String(digitsOrRaw || "").replace(/\D/g, "");
  if (!/^\d{11}$/.test(digits)) return false;
  if (/^(\d)\1{10}$/.test(digits)) return false;

  let sum1 = 0;
  for (let i = 0; i < 9; i += 1) {
    sum1 += Number(digits[i]) * (10 - i);
  }
  const rem1 = (sum1 * 10) % 11;
  const check1 = rem1 >= 10 ? 0 : rem1;
  if (check1 !== Number(digits[9])) return false;

  let sum2 = 0;
  for (let i = 0; i < 10; i += 1) {
    sum2 += Number(digits[i]) * (11 - i);
  }
  const rem2 = (sum2 * 10) % 11;
  const check2 = rem2 >= 10 ? 0 : rem2;
  return check2 === Number(digits[10]);
}

/**
 * Normaliza CPF vindo de planilha Excel ou texto livre.
 * Quando o Excel converte o CPF para número e remove zeros à esquerda (9 ou 10 dígitos),
 * recupera o prefixo com zero somente se os 11 dígitos formarem um CPF válido no dígito verificador.
 */
export function normalizeCpfDigitsWithPad(raw: string): string {
  const digits = String(raw || "").replace(/\D/g, "");
  if (!digits) return "";
  if (digits.length === 11) return digits;
  if (digits.length === 9 || digits.length === 10) {
    const padded = digits.padStart(11, "0");
    if (isValidCpfDigits(padded)) {
      return padded;
    }
  }
  return digits.length >= 11 ? digits.slice(0, 11) : "";
}

function isPhoneOrDocContext(beforeText: string): boolean {
  return /(?:tel|telefone|fone|cel|celular|whatsapp|whats|contato|cnpj|cep|protocolo|matricula|inscricao|processo)\s*[:.\-#º°]*\s*$/i.test(
    beforeText,
  );
}

function extractOwnerNameFromPageText(rawText: string): string | undefined {
  const cleanLines = String(rawText || "")
    .replace(/\r/g, "\n")
    .split(/\n+/)
    .map((line) => line.replace(/\s+/g, " ").trim())
    .filter(Boolean);

  const labelRegex =
    /^(?:titular|propriet[áa]ri[oa]|benefici[áa]ri[oa]|morador(?:a)?|nome\s+do\s+(?:morador|propriet[áa]rio|benefici[áa]rio|titular)|cliente|requerente|nome)\s*[:\-]\s*(.+)$/i;

  for (const line of cleanLines) {
    const m = line.match(labelRegex);
    if (!m?.[1]) continue;
    const candidate = m[1]
      .split(/\b(?:cpf|rg|c\.p\.f|telefone|fone|endere[çc]o|poligonal|selo|quadra|lote|munic[íi]pio|bairro|data)\b/i)[0]
      .replace(/[\d./\-:;]+$/g, "")
      .replace(/\s+/g, " ")
      .trim();
    const words = candidate.split(" ").filter((w) => w.length >= 2);
    if (words.length >= 2 && candidate.length >= 5 && candidate.length <= 80) {
      return candidate;
    }
  }

  // Fallback para layout tabular na mesma linha: "... Titular: NOME COMPLETO CPF: 000.000.000-00"
  const flat = cleanLines.join(" ");
  const inlineMatch = flat.match(
    /(?:titular|propriet[áa]ri[oa]|benefici[áa]ri[oa]|morador(?:a)?)\s*[:\-]\s*([A-ZÀ-Ÿ][A-Za-zÀ-ÿ]+(?:\s+[A-Za-zÀ-ÿ]{1,20}){1,6}?)(?=\s+(?:cpf|rg|c\.p\.f|selo|poligonal|endere[çc]o|\d{3}\.\d{3})|$)/i,
  );
  if (inlineMatch?.[1]) {
    const clean = inlineMatch[1].replace(/\s+/g, " ").trim();
    if (clean.split(" ").length >= 2) return clean;
  }

  return undefined;
}

/**
 * Extrai CPF (validado pelo dígito verificador) e nome de proprietário do texto da 1ª página do PDF.
 */
export function extractCpfAndOwnerFromFirstPageText(
  rawText: string,
): ExtractedFirstPageIdentity {
  const normalized = String(rawText || "").replace(/\s+/g, " ").trim();
  const ownerName = extractOwnerNameFromPageText(rawText);
  if (!normalized) {
    return ownerName ? { ownerName } : {};
  }

  // 1. Prioridade máxima: CPF explícito após o rótulo "CPF"
  const labeledRegex =
    /(?:c\.?\s*p\.?\s*f\.?)(?:\s*n[º°o\.]*)?\s*[:\-]?\s*(\d{3}[\s.]?\d{3}[\s.]?\d{3}[\s.\-/]?\d{2})/gi;
  let fallbackLabeledDigits: string | undefined;

  for (const match of normalized.matchAll(labeledRegex)) {
    const digits = (match[1] || "").replace(/\D/g, "");
    if (digits.length !== 11) continue;
    if (isValidCpfDigits(digits)) {
      return {
        cpfDigits: digits,
        cpfFormatted: formatCpfDigits(digits),
        ownerName,
        cpfSourceLabel: "Rótulo CPF (1ª página)",
      };
    }
    if (!fallbackLabeledDigits && !/^(\d)\1{10}$/.test(digits)) {
      fallbackLabeledDigits = digits;
    }
  }

  // 2. CPF com máscara padrão XXX.XXX.XXX-XX em qualquer ponto da 1ª página
  const formattedRegex = /\b(\d{3}\.\d{3}\.\d{3}[-\s]\d{2})\b/g;
  for (const match of normalized.matchAll(formattedRegex)) {
    const idx = match.index ?? 0;
    const before = normalized.slice(Math.max(0, idx - 32), idx);
    if (isPhoneOrDocContext(before)) continue;
    const digits = (match[1] || "").replace(/\D/g, "");
    if (isValidCpfDigits(digits)) {
      return {
        cpfDigits: digits,
        cpfFormatted: formatCpfDigits(digits),
        ownerName,
        cpfSourceLabel: "CPF formatado (1ª página)",
      };
    }
  }

  // 3. Sequência de 11 dígitos sem máscara, exigindo dígito verificador válido
  const bareRegex = /(?<!\d)(\d{11})(?!\d)/g;
  for (const match of normalized.matchAll(bareRegex)) {
    const idx = match.index ?? 0;
    const before = normalized.slice(Math.max(0, idx - 32), idx);
    if (isPhoneOrDocContext(before)) continue;
    const digits = match[1];
    if (isValidCpfDigits(digits)) {
      return {
        cpfDigits: digits,
        cpfFormatted: formatCpfDigits(digits),
        ownerName,
        cpfSourceLabel: "CPF 11 dígitos (1ª página)",
      };
    }
  }

  if (fallbackLabeledDigits) {
    return {
      cpfDigits: fallbackLabeledDigits,
      cpfFormatted: formatCpfDigits(fallbackLabeledDigits),
      ownerName,
      cpfSourceLabel: "Rótulo CPF (1ª página)",
    };
  }

  return ownerName ? { ownerName } : {};
}

let workerConfigured = false;

/**
 * Lê EXCLUSIVAMENTE o texto da 1ª página de um PDF (sem renderizar imagens/canvas)
 * e libera memória imediatamente após extrair o CPF.
 */
export async function readPdfFirstPageCpf(file: File): Promise<PdfFirstPageReadResult> {
  let pdfDoc: {
    numPages: number;
    getPage: (pageNumber: number) => Promise<{
      getTextContent: () => Promise<{ items: Array<Record<string, unknown>> }>;
      cleanup?: () => void;
    }>;
    destroy?: () => Promise<void> | void;
  } | null = null;
  let firstPage: {
    getTextContent: () => Promise<{ items: Array<Record<string, unknown>> }>;
    cleanup?: () => void;
  } | null = null;

  try {
    const [pdfjsLib, workerModule] = await Promise.all([
      import("pdfjs-dist"),
      import("pdfjs-dist/build/pdf.worker.min.mjs?url"),
    ]);

    if (!workerConfigured) {
      pdfjsLib.GlobalWorkerOptions.workerSrc = workerModule.default;
      workerConfigured = true;
    }

    const buffer = await file.arrayBuffer();
    const loadingTask = pdfjsLib.getDocument({
      data: new Uint8Array(buffer),
      useSystemFonts: false,
      disableFontFace: true,
      verbosity: 0,
    });

    pdfDoc = await loadingTask.promise;
    if (!pdfDoc || pdfDoc.numPages < 1) {
      return {
        status: "sem_texto_imagem",
        textLength: 0,
      };
    }

    firstPage = await pdfDoc.getPage(1);
    const textContent = await firstPage.getTextContent();

    const chunks: string[] = [];
    for (const rawItem of textContent.items || []) {
      const str = typeof rawItem.str === "string" ? rawItem.str : "";
      if (!str) continue;
      chunks.push(str);
      if (rawItem.hasEOL) {
        chunks.push("\n");
      } else {
        chunks.push(" ");
      }
    }

    const pageText = chunks.join("").replace(/[ \t]+/g, " ").trim();
    if (pageText.length < 15) {
      return {
        status: "sem_texto_imagem",
        textLength: pageText.length,
      };
    }

    const extracted = extractCpfAndOwnerFromFirstPageText(pageText);
    if (extracted.cpfDigits) {
      return {
        status: "cpf_encontrado",
        cpfDigits: extracted.cpfDigits,
        cpfFormatted: extracted.cpfFormatted,
        ownerName: extracted.ownerName,
        textLength: pageText.length,
      };
    }

    return {
      status: "texto_sem_cpf",
      ownerName: extracted.ownerName,
      textLength: pageText.length,
    };
  } catch (err) {
    return {
      status: "erro",
      textLength: 0,
      errorMessage:
        err instanceof Error ? err.message : "Erro ao ler primeira página do PDF.",
    };
  } finally {
    try {
      firstPage?.cleanup?.();
    } catch {
      // ignora erro de limpeza
    }
    try {
      await pdfDoc?.destroy?.();
    } catch {
      // ignora erro de encerramento
    }
  }
}
