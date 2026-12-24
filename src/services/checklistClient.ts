import type {
  AreaItem,
  LocalCacheState,
  ParRecente,
  QueuedOperation,
  ResumoResponse,
  SeloItem,
  ServicoCatalogoItem,
  ServicoSeloBuscaResponse,
  ServicoSeloItem,
} from "../types/checklist";

const STORAGE_GAS_URL_KEY = "checklist_obras_gas_url_v3";
const STORAGE_CACHE_KEY = "checklist_obras_cache_v2";
const STORAGE_QUEUE_KEY = "checklist_obras_queue_v2";
const STORAGE_RESPONSAVEL_KEY = "checklist_obras_responsavel_log_v1";

export const DEFAULT_GAS_URL =
  "https://script.google.com/macros/s/AKfycbwQnVLo9kPxs1f_q2sSVx2jwFT0EdmjCobXFNOkDYAUuzgEQkcEgIWSCWnSuglXuPEB/exec";

export function normalizeArea(value: string): string {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^\p{L}\p{N}\s]/gu, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

export function normalizeText(value: string): string {
  return String(value || "").replace(/\s+/g, " ").trim().toLowerCase();
}

export function normalizeSeal(value: string): string {
  return String(value || "")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]/gu, "")
    .replace(/\d+/g, (digits) => digits.replace(/^0+(?=\d)/, ""));
}

export function parseMoneyValue(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === "number") {
    return Number.isFinite(raw) ? Math.round(raw * 100) / 100 : null;
  }
  const str = String(raw).replace(/R\$/gi, "").replace(/\s+/g, "").trim();
  if (!str || str === "—" || str === "-") return null;

  let cleaned = str;
  const hasComma = cleaned.includes(",");
  const hasDot = cleaned.includes(".");
  if (hasComma && hasDot) {
    if (cleaned.lastIndexOf(",") > cleaned.lastIndexOf(".")) {
      cleaned = cleaned.replace(/\./g, "").replace(",", ".");
    } else {
      cleaned = cleaned.replace(/,/g, "");
    }
  } else if (hasComma) {
    cleaned = cleaned.replace(",", ".");
  } else if (hasDot) {
    const parts = cleaned.split(".");
    if (parts.length > 2 || (parts.length === 2 && parts[1].length === 3)) {
      cleaned = cleaned.replace(/\./g, "");
    }
  }

  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? Math.round(parsed * 100) / 100 : null;
}

export function formatCurrencyBRL(value: number): string {
  return new Intl.NumberFormat("pt-BR", {
    style: "currency",
    currency: "BRL",
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(Number.isFinite(value) ? value : 0);
}

export function todayIsoDate(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const d = String(now.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

export function firstDayOfMonthIso(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  return `${y}-${m}-01`;
}

export function formatDateBR(iso: string | null | undefined): string {
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return "—";
  return `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}`;
}

export function todayDateBR(): string {
  return formatDateBR(todayIsoDate());
}

export function daysElapsedLabel(dataInicio: string): string {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dataInicio)) return "";
  const today = todayIsoDate();
  const startMs = new Date(`${dataInicio}T00:00:00Z`).getTime();
  const endMs = new Date(`${today}T00:00:00Z`).getTime();
  const days = Math.max(0, Math.round((endMs - startMs) / 86400000));
  if (days === 0) return "Iniciado hoje";
  if (days === 1) return "1 dia em andamento";
  return `${days} dias em andamento`;
}

export function isValidGasUrl(url: string): boolean {
  try {
    const parsed = new URL(url.trim());
    if (parsed.protocol !== "https:") return false;
    if (parsed.hostname !== "script.google.com") return false;
    return (
      /^\/macros\/s\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(parsed.pathname) ||
      /^\/a\/macros\/[^/]+\/s\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(parsed.pathname)
    );
  } catch {
    return false;
  }
}

export function getStoredGasUrl(): string {
  try {
    const stored = localStorage.getItem(STORAGE_GAS_URL_KEY);
    if (!stored || !stored.trim() || !isValidGasUrl(stored)) {
      return DEFAULT_GAS_URL;
    }
    return stored.trim();
  } catch {
    return DEFAULT_GAS_URL;
  }
}

export function setStoredGasUrl(url: string): void {
  try {
    const trimmed = url.trim();
    localStorage.setItem(STORAGE_GAS_URL_KEY, trimmed);
  } catch {
    // ignore storage errors
  }
}

export function getStoredResponsavelLog(): string {
  try {
    return localStorage.getItem(STORAGE_RESPONSAVEL_KEY) || "";
  } catch {
    return "";
  }
}

export function setStoredResponsavelLog(name: string): void {
  try {
    localStorage.setItem(STORAGE_RESPONSAVEL_KEY, name.trim());
  } catch {
    // ignore storage errors
  }
}

const DEFAULT_CACHE: LocalCacheState = {
  areas: [],
  construtoras: [],
  poligonaisPorArea: {},
  pares: [],
  selosEmAndamento: [],
  selosTodos: [],
  supportsServicosSelos: null,
  servicosSelosParserVersion: null,
  lastSyncedAt: null,
  supportsBatch: null,
};

function toCleanString(value: unknown, fallback = ""): string {
  if (value === null || value === undefined) return fallback;
  return String(value).trim();
}

function normalizeSeloItem(raw: Partial<SeloItem> | null | undefined): SeloItem {
  const item = raw && typeof raw === "object" ? raw : {};
  const pdfUrl = toCleanString(item.laudo_pdf_url);
  return {
    id: toCleanString(item.id),
    numero_selo: toCleanString(item.numero_selo),
    localizacao: toCleanString(item.localizacao),
    poligonal: toCleanString(item.poligonal),
    data_inicio: toCleanString(item.data_inicio),
    data_fim: item.data_fim ? toCleanString(item.data_fim) : null,
    status: item.status === "finalizado" ? "finalizado" : "em_andamento",
    pendencia: toCleanString(item.pendencia),
    ...(pdfUrl ? { laudo_pdf_url: pdfUrl } : {}),
    ...(item._pending ? { _pending: true } : {}),
  };
}

function normalizeAreaItem(raw: Partial<AreaItem> | null | undefined): AreaItem {
  const item = raw && typeof raw === "object" ? raw : {};
  const linkLoc = toCleanString(item.link_localizacao);
  return {
    id: toCleanString(item.id),
    nome: toCleanString(item.nome),
    construtora: toCleanString(item.construtora, "Sem construtora") || "Sem construtora",
    ...(linkLoc ? { link_localizacao: linkLoc } : {}),
  };
}

function normalizeParRecente(raw: Partial<ParRecente> | null | undefined): ParRecente {
  const item = raw && typeof raw === "object" ? raw : {};
  return {
    localizacao: toCleanString(item.localizacao),
    poligonal: toCleanString(item.poligonal),
  };
}

function normalizePoligonaisMap(raw: unknown): Record<string, string[]> {
  if (!raw || typeof raw !== "object") return {};
  const result: Record<string, string[]> = {};
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (Array.isArray(v)) {
      result[k] = v.map((p) => toCleanString(p)).filter(Boolean);
    }
  }
  return result;
}

export function loadCache(): LocalCacheState {
  try {
    const raw = localStorage.getItem(STORAGE_CACHE_KEY);
    if (!raw) return { ...DEFAULT_CACHE };
    const parsed = JSON.parse(raw) as Partial<LocalCacheState>;
    return {
      areas: Array.isArray(parsed.areas) ? parsed.areas.map(normalizeAreaItem) : [],
      construtoras: Array.isArray(parsed.construtoras)
        ? parsed.construtoras.map((c) => toCleanString(c)).filter(Boolean)
        : [],
      poligonaisPorArea: normalizePoligonaisMap(parsed.poligonaisPorArea),
      pares: Array.isArray(parsed.pares) ? parsed.pares.map(normalizeParRecente) : [],
      selosEmAndamento: Array.isArray(parsed.selosEmAndamento)
        ? parsed.selosEmAndamento.map(normalizeSeloItem)
        : [],
      selosTodos: Array.isArray(parsed.selosTodos)
        ? parsed.selosTodos.map(normalizeSeloItem)
        : [],
      supportsServicosSelos:
        typeof parsed.supportsServicosSelos === "boolean"
          ? parsed.supportsServicosSelos
          : null,
      servicosSelosParserVersion:
        typeof parsed.servicosSelosParserVersion === "number"
          ? parsed.servicosSelosParserVersion
          : null,
      lastSyncedAt: typeof parsed.lastSyncedAt === "string" ? parsed.lastSyncedAt : null,
      supportsBatch: typeof parsed.supportsBatch === "boolean" ? parsed.supportsBatch : null,
    };
  } catch {
    return { ...DEFAULT_CACHE };
  }
}

export function saveCache(cache: LocalCacheState): void {
  try {
    localStorage.setItem(STORAGE_CACHE_KEY, JSON.stringify(cache));
  } catch {
    // ignore quota errors
  }
}

export function loadQueue(): QueuedOperation[] {
  try {
    const raw = localStorage.getItem(STORAGE_QUEUE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveQueue(queue: QueuedOperation[]): void {
  try {
    localStorage.setItem(STORAGE_QUEUE_KEY, JSON.stringify(queue));
  } catch {
    // ignore quota errors
  }
}

export class GasApiError extends Error {
  code: string;
  details: unknown;
  constructor(message: string, code = "storage_error", details: unknown = null) {
    super(message);
    this.code = code;
    this.details = details;
  }
}

const GAS_TIMEOUT_MS = 55_000;
const GAS_PDF_UPLOAD_TIMEOUT_MS = 180_000;

function parseJsonSafe(text: string): Record<string, unknown> | null {
  try {
    const parsed = JSON.parse(text);
    return parsed && typeof parsed === "object" ? (parsed as Record<string, unknown>) : null;
  } catch {
    return null;
  }
}

function throwGasPayloadError(
  data: Record<string, unknown> | null,
  fallbackMessage: string,
  rawText?: string,
): never {
  if (data) {
    const errObj =
      data.error && typeof data.error === "object"
        ? (data.error as Record<string, unknown>)
        : null;
    throw new GasApiError(
      (typeof errObj?.message === "string" && errObj.message) || fallbackMessage,
      (typeof errObj?.code === "string" && errObj.code) || "storage_error",
      errObj?.details ?? null,
    );
  }
  const text = rawText || "";
  const isHtmlAuth =
    text.includes("accounts.google.com") ||
    text.includes("<!DOCTYPE html") ||
    text.includes("<html");
  throw new GasApiError(
    isHtmlAuth
      ? "O Google Apps Script pediu login ou não está publicado com acesso 'Qualquer pessoa' (Anyone)."
      : fallbackMessage,
    isHtmlAuth ? "gas_auth_required" : "gas_invalid_response",
  );
}

async function fetchDirectGas(
  url: string,
  init: RequestInit,
  fallbackMessage: string,
  timeoutMs = GAS_TIMEOUT_MS,
): Promise<Record<string, unknown>> {
  const controller = new AbortController();
  const timeoutId = globalThis.setTimeout(() => controller.abort(), timeoutMs);

  try {
    const res = await fetch(url, {
      ...init,
      redirect: "follow",
      signal: controller.signal,
    });
    const text = await res.text();
    const data = parseJsonSafe(text);
    if (!data || !data.ok) {
      throwGasPayloadError(data, fallbackMessage, text);
    }
    return data;
  } catch (err) {
    if (err instanceof GasApiError) throw err;
    const isTimeout = err instanceof Error && err.name === "AbortError";
    throw new GasApiError(
      isTimeout
        ? "O Google Apps Script demorou demais para responder. Os dados permanecem salvos na fila local para reenvio."
        : "Não foi possível conectar ao Google Apps Script. Verifique sua conexão e se a implantação está publicada para 'Qualquer pessoa'.",
      isTimeout ? "gas_timeout" : "gas_network_error",
    );
  } finally {
    globalThis.clearTimeout(timeoutId);
  }
}

export async function gasGet<T>(
  route: string,
  params: Record<string, string> = {},
  gasUrl?: string,
): Promise<T> {
  const effectiveUrl = (gasUrl ?? getStoredGasUrl()).trim() || DEFAULT_GAS_URL;
  const targetUrl = new URL(effectiveUrl);
  targetUrl.searchParams.set("route", route);
  for (const [key, value] of Object.entries(params)) {
    targetUrl.searchParams.set(key, value);
  }

  const data = await fetchDirectGas(
    targetUrl.toString(),
    { method: "GET" },
    "Erro ao consultar a planilha.",
  );
  return data as T;
}

export async function gasPost<T>(
  route: string,
  method: "POST" | "PATCH" | "DELETE",
  payload: Record<string, unknown>,
  gasUrl?: string,
  timeoutMs = GAS_TIMEOUT_MS,
): Promise<T> {
  const effectiveUrl = (gasUrl ?? getStoredGasUrl()).trim() || DEFAULT_GAS_URL;
  const serialized = JSON.stringify({ route, method, payload });

  const data = await fetchDirectGas(
    effectiveUrl,
    {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: serialized,
    },
    "Erro ao gravar na planilha.",
    timeoutMs,
  );
  return data as T;
}

export function parseAppsScriptSemver(
  versionStr?: string | null,
): { major: number; minor: number } | null {
  const raw = String(versionStr || "").trim();
  const match = raw.match(/v?(\d+)\.(\d+)/i);
  if (!match) return null;
  const major = Number(match[1]);
  const minor = Number(match[2]);
  if (!Number.isFinite(major) || !Number.isFinite(minor)) return null;
  return { major, minor };
}

export function isAppsScriptVersionAtLeast(
  versionStr?: string | null,
  minMajor = 2,
  minMinor = 11,
): boolean {
  const parsed = parseAppsScriptSemver(versionStr);
  if (!parsed) return false;
  if (parsed.major !== minMajor) return parsed.major > minMajor;
  return parsed.minor >= minMinor;
}

export async function testGasConnection(
  gasUrl?: string,
): Promise<{
  version: string;
  supportsCreateServicoSelo?: boolean;
  supportsDrivePdfUpload?: boolean;
  supportsTestDrive?: boolean;
  supportsDriveUsage?: boolean;
  supportsRnl2Drive?: boolean;
  supportsReconcileSupabase?: boolean;
}> {
  const res = await gasGet<{
    ok: true;
    mode: string;
    version?: string;
    supportsCreateServicoSelo?: boolean;
    supportsDrivePdfUpload?: boolean;
    supportsTestDrive?: boolean;
    supportsDriveUsage?: boolean;
    supportsRnl2Drive?: boolean;
    supportsReconcileSupabase?: boolean;
  }>("/api/health", {}, gasUrl);
  return {
    version: res.version || "1.0",
    supportsCreateServicoSelo: Boolean(res.supportsCreateServicoSelo),
    supportsDrivePdfUpload: Boolean(res.supportsDrivePdfUpload),
    supportsTestDrive: Boolean(res.supportsTestDrive),
    supportsDriveUsage: Boolean(res.supportsDriveUsage),
    supportsRnl2Drive: Boolean(res.supportsRnl2Drive),
    supportsReconcileSupabase: Boolean(res.supportsReconcileSupabase),
  };
}

export async function fetchBootstrapOrLegacy(
  currentCache: LocalCacheState,
  gasUrl?: string,
): Promise<LocalCacheState> {
  try {
    const boot = await gasGet<{
      ok: true;
      areas: AreaItem[];
      construtoras: string[];
      poligonaisPorArea: Record<string, string[]>;
      pares: ParRecente[];
      selosEmAndamento: SeloItem[];
      selosTodos?: SeloItem[];
      supportsServicosSelos?: boolean;
      servicosSelosParserVersion?: number;
    }>("/api/bootstrap", {}, gasUrl);

    const normalizedAndamento = Array.isArray(boot.selosEmAndamento)
      ? boot.selosEmAndamento.map(normalizeSeloItem)
      : [];
    const normalizedTodos = Array.isArray(boot.selosTodos)
      ? boot.selosTodos.map(normalizeSeloItem)
      : normalizedAndamento;

    return {
      areas: Array.isArray(boot.areas) ? boot.areas.map(normalizeAreaItem) : [],
      construtoras: Array.isArray(boot.construtoras)
        ? boot.construtoras.map((c) => toCleanString(c)).filter(Boolean)
        : [],
      poligonaisPorArea: normalizePoligonaisMap(boot.poligonaisPorArea),
      pares: Array.isArray(boot.pares) ? boot.pares.map(normalizeParRecente) : [],
      selosEmAndamento: normalizedAndamento,
      selosTodos: normalizedTodos,
      supportsServicosSelos: Boolean(boot.supportsServicosSelos),
      servicosSelosParserVersion:
        typeof boot.servicosSelosParserVersion === "number"
          ? boot.servicosSelosParserVersion
          : null,
      lastSyncedAt: new Date().toISOString(),
      supportsBatch: true,
    };
  } catch (err) {
    // Backend v1 (sem /api/bootstrap): busca nas rotas originais
    if (err instanceof GasApiError && err.code === "not_found") {
      const [areasRes, construtorasRes, paresRes] = await Promise.all([
        gasGet<{ ok: true; areas: AreaItem[] }>("/api/areas", {}, gasUrl),
        gasGet<{ ok: true; construtoras: string[] }>("/api/construtoras", {}, gasUrl),
        gasGet<{ ok: true; pares: ParRecente[] }>("/api/pares", {}, gasUrl),
      ]);
      return {
        ...currentCache,
        areas: Array.isArray(areasRes.areas) ? areasRes.areas.map(normalizeAreaItem) : [],
        construtoras: Array.isArray(construtorasRes.construtoras)
          ? construtorasRes.construtoras.map((c) => toCleanString(c)).filter(Boolean)
          : [],
        pares: Array.isArray(paresRes.pares) ? paresRes.pares.map(normalizeParRecente) : [],
        supportsServicosSelos: false,
        servicosSelosParserVersion: null,
        lastSyncedAt: new Date().toISOString(),
        supportsBatch: false,
      };
    }
    throw err;
  }
}

export async function fetchPoligonais(localizacao: string, gasUrl?: string): Promise<string[]> {
  const res = await gasGet<{ ok: true; poligonais: unknown[] }>(
    "/api/poligonais",
    { localizacao },
    gasUrl,
  );
  return Array.isArray(res.poligonais)
    ? res.poligonais.map((p) => toCleanString(p)).filter(Boolean)
    : [];
}

export async function fetchSelos(
  localizacao: string,
  poligonal: string,
  selo?: string,
  gasUrl?: string,
): Promise<SeloItem[]> {
  const params: Record<string, string> = { localizacao, poligonal };
  if (selo) params.selo = selo;
  const res = await gasGet<{ ok: true; selos: SeloItem[] }>("/api/selos", params, gasUrl);
  return Array.isArray(res.selos) ? res.selos.map(normalizeSeloItem) : [];
}

export async function fetchResumo(
  inicio: string,
  fim: string,
  construtora?: string,
  gasUrl?: string,
): Promise<ResumoResponse> {
  const params: Record<string, string> = { inicio, fim };
  if (construtora) params.construtora = construtora;
  return gasGet<ResumoResponse>("/api/resumo", params, gasUrl);
}

export async function searchServicosSelos(
  params: {
    localizacao: string;
    poligonal: string;
    selo: string;
    apenasCruzados?: boolean;
  },
  gasUrl?: string,
): Promise<ServicoSeloBuscaResponse> {
  const res = await gasGet<ServicoSeloBuscaResponse>(
    "/api/servicos-selos/buscar",
    {
      localizacao: params.localizacao.trim(),
      poligonal: params.poligonal.trim(),
      selo: params.selo.trim(),
      apenasCruzados: params.apenasCruzados ? "1" : "0",
    },
    gasUrl,
  );
  return {
    ...res,
    selosEncontradosNaAbaSelos: Array.isArray(res.selosEncontradosNaAbaSelos)
      ? res.selosEncontradosNaAbaSelos.map(normalizeSeloItem)
      : [],
    itens: Array.isArray(res.itens)
      ? res.itens.map((item) => {
          const parsedValorFinal =
            typeof item.valorFinal === "number" && Number.isFinite(item.valorFinal)
              ? Math.round(item.valorFinal * 100) / 100
              : parseMoneyValue(item.colW?.valor ?? item.colW?.valorFormatado);
          const parsedValorOriginal =
            typeof item.valorOriginal === "number" && Number.isFinite(item.valorOriginal)
              ? Math.round(item.valorOriginal * 100) / 100
              : parseMoneyValue(item.colS?.valor ?? item.colS?.valorFormatado);
          return {
            ...item,
            poligonalTratada: toCleanString(item.poligonalTratada),
            localizacaoTratada: toCleanString(item.localizacaoTratada),
            seloConcatenado: toCleanString(item.seloConcatenado),
            proprietario: toCleanString(item.proprietario),
            proprietarioColuna: toCleanString(item.proprietarioColuna),
            valorFinal: parsedValorFinal,
            valorOriginal: parsedValorOriginal,
            seloAbaSelos: item.seloAbaSelos ? normalizeSeloItem(item.seloAbaSelos) : null,
          };
        })
      : [],
  };
}

export async function updateServicoSeloRow(
  rowNumber: number,
  payload: {
    modo: "somar" | "definir";
    adicaoDelta?: number;
    supressaoDelta?: number;
    adicaoValor?: number | null;
    supressaoValor?: number | null;
    responsavel: string;
  },
  gasUrl?: string,
): Promise<ServicoSeloItem> {
  const res = await gasPost<{ ok: true; item: ServicoSeloItem }>(
    `/api/servicos-selos/${rowNumber}`,
    "PATCH",
    payload,
    gasUrl,
  );
  return res.item;
}

export async function createServicoSeloRow(
  payload: {
    localizacao: string;
    poligonal: string;
    numero_selo: string;
    proprietario: string;
    tipo_servico: string;
    servico: string;
    quantidade?: string;
    total?: string;
    adicao: number;
    supressao: number;
    responsavel: string;
  },
  gasUrl?: string,
): Promise<ServicoSeloItem> {
  const res = await gasPost<{ ok: true; item: ServicoSeloItem }>(
    "/api/servicos-selos",
    "POST",
    payload,
    gasUrl,
  );
  return res.item;
}

export async function fetchServicosCatalogo(
  gasUrl?: string,
): Promise<ServicoCatalogoItem[]> {
  try {
    const res = await gasGet<{ ok: true; itens?: ServicoCatalogoItem[] }>(
      "/api/servicos-catalogo",
      {},
      gasUrl,
    );
    if (!Array.isArray(res.itens)) return [];
    return res.itens
      .map((item) => ({
        tipo: String(item.tipo || "").replace(/\s+/g, " ").trim(),
        descricao: String(item.descricao || "").replace(/\s+/g, " ").trim(),
        ...(item.unidade ? { unidade: String(item.unidade).trim() } : {}),
        qtdPrevista: parseMoneyValue(item.qtdPrevista),
        valorUnitario: parseMoneyValue(item.valorUnitario),
        totalPrevisto: parseMoneyValue(item.totalPrevisto),
      }))
      .filter((item) => item.descricao && item.descricao !== "—");
  } catch {
    return [];
  }
}

export async function createCadastroSheetRow(
  payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  },
  gasUrl?: string,
): Promise<void> {
  await gasPost<{ ok: true }>("/api/cadastros", "POST", payload, gasUrl);
}

export async function editCadastroSheetRow(
  payload: {
    area_id: string;
    localizacao_original: string;
    poligonal_original: string;
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  },
  gasUrl?: string,
): Promise<void> {
  await gasPost<{ ok: true }>("/api/cadastros", "PATCH", payload, gasUrl);
}

export async function createSeloSheetRow(
  payload: {
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
  },
  gasUrl?: string,
): Promise<SeloItem> {
  const res = await gasPost<{ ok: true; selo: SeloItem }>("/api/selos", "POST", payload, gasUrl);
  return normalizeSeloItem(res.selo);
}

export async function updateSeloSheetRow(
  sheetSeloId: string,
  payload: {
    data_inicio: string;
    data_fim: string | null;
    pendencia: string;
    numero_selo?: string;
    localizacao?: string;
    poligonal?: string;
    construtora?: string;
  },
  gasUrl?: string,
): Promise<SeloItem> {
  const res = await gasPost<{ ok: true; selo: SeloItem }>(
    `/api/selos/${encodeURIComponent(sheetSeloId)}`,
    "PATCH",
    payload,
    gasUrl,
  );
  return normalizeSeloItem(res.selo);
}

export async function deleteSeloSheetRow(sheetSeloId: string, gasUrl?: string): Promise<void> {
  await gasPost<{ ok: true }>(`/api/selos/${encodeURIComponent(sheetSeloId)}`, "DELETE", {}, gasUrl);
}

export interface ReconcileSupabasePayload {
  areas: Array<{
    id: string;
    legacy_id?: string | null;
    nome: string;
    construtora: string;
  }>;
  poligonais: Array<{
    id: string;
    legacy_id?: string | null;
    localizacao: string;
    poligonal: string;
    qtd_selos_previstos?: number | null;
  }>;
  selos: Array<{
    id: string;
    legacy_id?: string | null;
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
    data_fim: string | null;
    status: "em_andamento" | "finalizado";
    pendencia: string;
  }>;
  visitorias: Array<{
    id: string;
    legacy_id?: string | null;
    localizacao: string;
    poligonal: string;
    efetivo: number;
    data_visitoria: string;
  }>;
  deletedSeloIds: string[];
  deletedSeloLegacyIds: string[];
  deletedVistoriaIds: string[];
  deletedVistoriaLegacyIds: string[];
}

export interface ReconcileLegacyMapping {
  supabaseId: string;
  legacyId: string;
}

export interface ReconcileSupabaseResponse {
  ok: true;
  versaoScript?: string;
  stats: {
    areasCreated: number;
    areasUpdated: number;
    poligonaisCreated: number;
    poligonaisUpdated: number;
    selosCreated: number;
    selosUpdated: number;
    selosDeleted: number;
    visitoriasCreated: number;
    visitoriasUpdated: number;
    locationTabsSynced: number;
    locationTabsCreated: number;
    companyTabsSynced: number;
  };
  legacyMappings?: {
    areas?: ReconcileLegacyMapping[];
    poligonais?: ReconcileLegacyMapping[];
    selos?: ReconcileLegacyMapping[];
    visitorias?: ReconcileLegacyMapping[];
  };
}

export async function reconcileSupabaseToGoogleSheets(
  payload: ReconcileSupabasePayload,
  gasUrl?: string,
): Promise<ReconcileSupabaseResponse> {
  return gasPost<ReconcileSupabaseResponse>(
    "/api/reconcile-supabase",
    "POST",
    { ...payload },
    gasUrl,
  );
}

export async function createVistoriaSheetRow(
  payload: {
    localizacao: string;
    poligonal: string;
    data_visitoria: string;
    efetivo: number;
  },
  gasUrl?: string,
): Promise<void> {
  await gasPost<{ ok: true }>("/api/visitorias", "POST", payload, gasUrl);
}

export function sanitizeExternalUrl(raw: string | null | undefined): string | null {
  const trimmed = String(raw || "").trim();
  if (!trimmed) return null;
  if (!/^https?:\/\//i.test(trimmed)) return null;
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol !== "https:" && parsed.protocol !== "http:") return null;
    return parsed.toString();
  } catch {
    return null;
  }
}

export function buildLocationActionHref(raw: string | null | undefined): string | null {
  const trimmed = String(raw || "").trim();
  if (!trimmed) return null;
  if (/^(javascript|data|vbscript):/i.test(trimmed)) return null;
  const direct = sanitizeExternalUrl(trimmed);
  if (direct) return direct;
  return `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(trimmed)}`;
}

function readFileAsBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = typeof reader.result === "string" ? reader.result : "";
      const commaIdx = result.indexOf(",");
      resolve(commaIdx >= 0 ? result.slice(commaIdx + 1) : result);
    };
    reader.onerror = () => reject(new Error("Não foi possível ler o arquivo PDF selecionado."));
    reader.readAsDataURL(file);
  });
}

export async function uploadSeloPdfToDrive(
  params: {
    file: File;
    localizacao: string;
    poligonal: string;
    numeroSelo: string;
    replaceExisting?: boolean;
  },
  gasUrl?: string,
): Promise<{ fileId: string; fileUrl: string; fileName: string }> {
  if (params.file.size > 25 * 1024 * 1024) {
    throw new GasApiError(
      "O arquivo PDF excede 25 MB para envio direto pelo Apps Script. Compacte ou envie ao Drive e cole o link.",
      "file_too_large",
    );
  }
  const base64Data = await readFileAsBase64(params.file);
  const bodyPayload = {
    fileName: params.file.name,
    base64Data,
    localizacao: params.localizacao,
    poligonal: params.poligonal,
    numeroSelo: params.numeroSelo,
    replaceExisting: params.replaceExisting !== false,
  };

  let lastErr: unknown = null;
  for (let attempt = 0; attempt < 2; attempt += 1) {
    try {
      const res = await gasPost<{
        ok: true;
        fileId: string;
        fileUrl: string;
        fileName: string;
      }>(
        "/api/selos/upload-pdf",
        "POST",
        bodyPayload,
        gasUrl,
        GAS_PDF_UPLOAD_TIMEOUT_MS,
      );
      return {
        fileId: res.fileId,
        fileUrl: res.fileUrl,
        fileName: res.fileName,
      };
    } catch (err) {
      lastErr = err;
      const code = err instanceof GasApiError ? err.code : "";
      const transient = code === "gas_timeout" || code === "gas_network_error";
      if (!transient || attempt >= 1) {
        throw err;
      }
      await new Promise((resolve) => globalThis.setTimeout(resolve, 1500));
    }
  }
  throw lastErr;
}

export interface DriveSeloPdfEntry {
  fileId: string;
  fileName: string;
  fileUrl: string;
  folderName: string;
  sizeBytes: number;
  updatedAt: string;
}

export interface DriveSeloPdfListResponse {
  ok: true;
  folderFound: boolean;
  folderName: string;
  folderUrl: string | null;
  totalFiles?: number;
  files: DriveSeloPdfEntry[];
}

export async function listDriveSeloPdfs(
  gasUrl?: string,
): Promise<DriveSeloPdfListResponse> {
  return gasPost<DriveSeloPdfListResponse>(
    "/api/selos/list-pdfs",
    "POST",
    {},
    gasUrl,
  );
}

export interface GasDriveTestResult {
  ok: boolean;
  needsDriveAuth?: boolean;
  needsWebAppConfig?: boolean;
  needsScriptUpdate?: boolean;
  readOnlyVerified?: boolean;
  folderFound?: boolean;
  totalFiles?: number;
  rawError?: string;
  message: string;
}

function isDrivePermissionErrorMessage(msg: string): boolean {
  const lower = msg.toLowerCase();
  return (
    lower.includes("driveapp") ||
    lower.includes("createfolder") ||
    lower.includes("createfile") ||
    lower.includes("auth/drive") ||
    lower.includes("permission") ||
    lower.includes("permiss") ||
    lower.includes("authorization") ||
    lower.includes("autoriza") ||
    lower.includes("troubleshooting#authorization")
  );
}

export async function testGasDriveAccess(
  gasUrl?: string,
  checkWrite = true,
): Promise<GasDriveTestResult> {
  try {
    const res = await gasPost<{
      ok: true;
      writable?: boolean;
      folderFound?: boolean;
      folderName?: string;
      message?: string;
    }>(
      "/api/selos/test-drive",
      "POST",
      { checkWrite },
      gasUrl,
    );
    return {
      ok: true,
      folderFound: Boolean(res.folderFound),
      message:
        res.message ||
        "Google Drive autorizado com leitura, criação de pastas e gravação de PDFs nesta implantação!",
    };
  } catch (err) {
    const code = err instanceof GasApiError ? err.code : "";
    const msg = err instanceof Error ? err.message : String(err || "");

    // Fallback para scripts anteriores (v2.11–v2.13) sem a rota /api/selos/test-drive:
    // list-pdfs testa apenas LEITURA; se checkWrite = true, nunca devolve falso positivo de gravação!
    if (code === "not_found" || code === "route_not_found") {
      try {
        const listRes = await listDriveSeloPdfs(gasUrl);
        if (!checkWrite) {
          return {
            ok: true,
            readOnlyVerified: true,
            folderFound: listRes.folderFound,
            totalFiles: listRes.totalFiles ?? listRes.files.length,
            message: listRes.folderFound
              ? `Leitura do Google Drive ativa! Pasta encontrada com ${listRes.totalFiles ?? listRes.files.length} PDF(s).`
              : "Leitura do Google Drive ativa nesta URL.",
          };
        }
        return {
          ok: false,
          readOnlyVerified: true,
          needsScriptUpdate: true,
          needsDriveAuth: true,
          folderFound: listRes.folderFound,
          totalFiles: listRes.totalFiles ?? listRes.files.length,
          message:
            "Este Apps Script só confirmou LEITURA do Google Drive, mas ainda não tem o teste real de GRAVAÇÃO (v2.14) e pode estar sem o escopo completo https://www.googleapis.com/auth/drive (por isso o upload falha em DriveApp.createFolder). Copie a v2.14, execute 'autorizarDrive' marcando acesso total ao Drive e publique uma Nova versão.",
        };
      } catch (listErr) {
        const listMsg =
          listErr instanceof Error ? listErr.message : String(listErr || "");
        const listCode = listErr instanceof GasApiError ? listErr.code : "";
        const isAuthHtml = listCode === "gas_auth_required";
        const isDrivePerm = isDrivePermissionErrorMessage(listMsg);
        return {
          ok: false,
          needsWebAppConfig: isAuthHtml,
          needsDriveAuth: isDrivePerm,
          rawError: listMsg,
          message: isAuthHtml
            ? "A URL conectada pediu login do Google. Na implantação do Apps Script, configure 'Executar como: Eu' e 'Quem pode acessar: Qualquer pessoa'."
            : isDrivePerm
              ? `A implantação atual nesta URL está sem permissão do Drive (${listMsg}). Atualize para a v2.14, execute 'autorizarDrive' marcando acesso total ao Drive e publique em 'Gerenciar implantações > Editar > Nova versão'.`
              : `Falha ao testar o Google Drive nesta URL: ${listMsg}`,
        };
      }
    }

    const isAuthHtml = code === "gas_auth_required";
    const isDrivePerm = isDrivePermissionErrorMessage(msg);
    return {
      ok: false,
      needsWebAppConfig: isAuthHtml,
      needsDriveAuth: isDrivePerm,
      rawError: msg,
      message: isAuthHtml
        ? "A URL conectada pediu login do Google. Na implantação do Apps Script, configure 'Executar como: Eu' e 'Quem pode acessar: Qualquer pessoa'."
        : isDrivePerm
          ? `Sem permissão de gravação no Google Drive (${msg}). Execute 'autorizarDrive' com a conta dona da planilha (marcando acesso total ao Drive na tela de permissão) e republique em 'Gerenciar implantações > Editar > Nova versão'.`
          : `Falha ao testar o Google Drive nesta URL: ${msg}`,
    };
  }
}

export function extractGoogleDriveFileId(input: string): string | null {
  const str = String(input || "").trim();
  if (!str) return null;
  const urlMatch = str.match(/\/(?:d|file\/d|spreadsheets\/d)\/([A-Za-z0-9_-]{15,})/);
  if (urlMatch?.[1]) return urlMatch[1];
  const paramMatch = str.match(/[?&]id=([A-Za-z0-9_-]{15,})/);
  if (paramMatch?.[1]) return paramMatch[1];
  if (/^[A-Za-z0-9_-]{15,}$/.test(str)) return str;
  return null;
}

export interface DriveRnl2FileEntry {
  fileId: string;
  fileName: string;
  fileUrl: string;
  mimeType: string;
  isGoogleSheet: boolean;
  sizeBytes: number;
  updatedAt: string;
}

export interface DriveRnl2ReadResponse {
  ok: true;
  kind: "sheets_matrix" | "excel_base64";
  fileId: string;
  fileName: string;
  fileUrl: string;
  mimeType: string;
  sheets?: Array<{ name: string; matrix: unknown[][] }>;
  base64Data?: string;
}

export async function listDriveRnl2Files(
  query?: string,
  gasUrl?: string,
): Promise<{ ok: true; files: DriveRnl2FileEntry[] }> {
  return gasPost<{ ok: true; files: DriveRnl2FileEntry[] }>(
    "/api/rnl2/list-files",
    "POST",
    { query: query || "" },
    gasUrl,
  );
}

export async function readRnl2FromDrive(
  fileIdOrUrl: string,
  gasUrl?: string,
): Promise<DriveRnl2ReadResponse> {
  return gasPost<DriveRnl2ReadResponse>(
    "/api/rnl2/read-file",
    "POST",
    { fileIdOrUrl },
    gasUrl,
    GAS_PDF_UPLOAD_TIMEOUT_MS,
  );
}

export interface DriveAccountUsageSnapshot {
  source: "drive_quota" | "folder_fallback";
  accountEmail: string | null;
  storageUsedBytes: number | null;
  storageLimitBytes: number | null;
  unlimitedStorage: boolean;
  percentUsed: number | null;
  status: "ok" | "atencao" | "critico" | "indisponivel";
  folderFound: boolean;
  folderName: string;
  folderUrl: string | null;
  pdfFilesCount: number;
  pdfFilesBytes: number;
  folderScanTruncated: boolean;
  checkedAt: string;
}

export async function fetchDriveAccountUsage(
  gasUrl?: string,
): Promise<DriveAccountUsageSnapshot> {
  try {
    const res = await gasPost<{
      ok: true;
      accountEmail?: string | null;
      storageUsedBytes?: number | null;
      storageLimitBytes?: number | null;
      unlimitedStorage?: boolean;
      folderFound?: boolean;
      folderName?: string;
      folderUrl?: string | null;
      pdfFilesCount?: number;
      pdfFilesBytes?: number;
      folderScanTruncated?: boolean;
      checkedAt?: string;
    }>("/api/drive/usage", "POST", {}, gasUrl);

    const used =
      typeof res.storageUsedBytes === "number" && Number.isFinite(res.storageUsedBytes)
        ? Math.max(0, res.storageUsedBytes)
        : null;
    const limit =
      typeof res.storageLimitBytes === "number" &&
      Number.isFinite(res.storageLimitBytes) &&
      res.storageLimitBytes > 0
        ? res.storageLimitBytes
        : null;
    const unlimited = Boolean(res.unlimitedStorage);
    const percentUsed =
      !unlimited && used !== null && limit !== null
        ? Math.round((used / limit) * 1000) / 10
        : null;
    const status: DriveAccountUsageSnapshot["status"] =
      percentUsed === null
        ? used !== null || res.folderFound
          ? "ok"
          : "indisponivel"
        : percentUsed >= 90
          ? "critico"
          : percentUsed >= 75
            ? "atencao"
            : "ok";

    return {
      source: "drive_quota",
      accountEmail: res.accountEmail || null,
      storageUsedBytes: used,
      storageLimitBytes: limit,
      unlimitedStorage: unlimited,
      percentUsed,
      status,
      folderFound: Boolean(res.folderFound),
      folderName: res.folderName || "Checklist de Obras - Laudos PDF",
      folderUrl: res.folderUrl || null,
      pdfFilesCount: Number(res.pdfFilesCount ?? 0),
      pdfFilesBytes: Number(res.pdfFilesBytes ?? 0),
      folderScanTruncated: Boolean(res.folderScanTruncated),
      checkedAt: res.checkedAt || new Date().toISOString(),
    };
  } catch (err) {
    const code = err instanceof GasApiError ? err.code : "";
    if (code === "not_found" || code === "route_not_found") {
      const listRes = await listDriveSeloPdfs(gasUrl);
      const totalBytes = listRes.files.reduce(
        (acc, f) => acc + Math.max(0, Number(f.sizeBytes || 0)),
        0,
      );
      return {
        source: "folder_fallback",
        accountEmail: null,
        storageUsedBytes: null,
        storageLimitBytes: null,
        unlimitedStorage: false,
        percentUsed: null,
        status: listRes.folderFound ? "ok" : "indisponivel",
        folderFound: listRes.folderFound,
        folderName: listRes.folderName || "Checklist de Obras - Laudos PDF",
        folderUrl: listRes.folderUrl || null,
        pdfFilesCount: Number(listRes.totalFiles ?? listRes.files.length),
        pdfFilesBytes: totalBytes,
        folderScanTruncated: (listRes.totalFiles ?? listRes.files.length) >= 1500,
        checkedAt: new Date().toISOString(),
      };
    }
    throw err;
  }
}


