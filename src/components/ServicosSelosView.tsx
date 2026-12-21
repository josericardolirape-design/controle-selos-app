import React, { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Calculator,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Clock,
  FileBarChart2,
  FileSpreadsheet,
  FileText,
  GitCompareArrows,
  History,
  Layers,
  MapPin,
  Plus,
  PlusCircle,
  Search,
  ShieldCheck,
  Tag,
  Trash2,
  TrendingUp,
  User,
  UserCheck,
  X,
} from "lucide-react";
import {
  db,
  getMetaValue,
  queryOfflineServicosAlterados,
  queryOfflineServicosSelos,
  setMetaValue,
} from "../db/dexieDb";
import { useIsDesktop } from "../hooks/useIsDesktop";
import { getConstrutoraTheme } from "../utils/construtoraTheme";
import {
  GasApiError,
  createServicoSeloRow,
  fetchServicosCatalogo,
  formatCurrencyBRL,
  getStoredResponsavelLog,
  isValidGasUrl,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  parseMoneyValue,
  sanitizeExternalUrl,
  searchServicosSelos,
  setStoredResponsavelLog,
  updateServicoSeloRow,
} from "../services/checklistClient";
import {
  deriveUnitPriceFromRow,
  getItemQtdPrevista,
  getItemValorFinal,
  groupServicosComAlteracao,
  hasColWData,
  isColQQuantityLayout,
} from "../utils/servicosGroup";
import {
  auditSeloOrigemAndDuplicates,
  buildServicoDuplicateLineKey,
  buildCatalogoUnitPriceMap,
  buildSelosFinancialSummaries,
  computeRowFinancialBreakdown,
  getServicoAuditSourceKey,
  getServicoOrigemInfo,
  isRowAppAdded,
  resolveSafeUnitPrice,
} from "../utils/servicosFinancials";
import { getSupabaseClient } from "../lib/supabaseClient";
import { deleteOrphanServicos } from "../services/orphanServicosFix";
import { formatCanonicalSealNumber } from "../utils/sealCanonical";
import { extractPolyCore } from "../utils/acompanhamentoSelosBatch";
import { findPossibleManualServiceDuplicates } from "../utils/servicosDedup";
import { formatChecklistLot } from "../utils/checklistDisplay";
import { useUniversalBudgetCeiling } from "../utils/budgetCeiling";
import type {
  AreaItem,
  SeloItem,
  ServicoCatalogoItem,
  ServicoSeloItem,
} from "../types/checklist";

const ServicosReportTab = lazy(() =>
  import("./servicos/ServicosReportTab").then((m) => ({
    default: m.ServicosReportTab,
  })),
);

const SERVICOS_CATALOGO_META_KEY = "servicos_catalogo_v2";

interface ServicosSelosViewProps {
  gasUrl: string;
  areas: AreaItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  isConnected: boolean;
  isOnline?: boolean;
  defaultResponsavel?: string;
  supportsServicosSelos?: boolean | null;
  servicosSelosParserVersion?: number | null;
  onMarkSupportsServicosSelos?: (supported: boolean, parserVersion?: number | null) => void;
  onOpenAppsScriptInSync?: () => void;
  onUpdateServicoSelo?: (
    item: ServicoSeloItem,
    payload: {
      modo: "somar" | "definir";
      adicaoDelta?: number;
      supressaoDelta?: number;
      adicaoValor?: number | null;
      supressaoValor?: number | null;
      responsavel: string;
    },
  ) => Promise<ServicoSeloItem>;
  onCreateServicoSelo?: (payload: {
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
    precoUnitario?: number | null;
    responsavel: string;
    allowDuplicate?: boolean;
  }) => Promise<ServicoSeloItem>;
  syncVersion?: number;
  onSearchFocusChange?: (focused: boolean) => void;
  initialLookup?: {
    localizacao: string;
    poligonal: string;
    numeroSelo: string;
    servicoIds: string[];
    requestId: number;
  } | null;
}

function formatNumInputDisplay(value: number | null): string {
  if (value === null || !Number.isFinite(value)) return "0";
  return new Intl.NumberFormat("pt-BR", {
    minimumFractionDigits: Number.isInteger(value) ? 0 : 2,
    maximumFractionDigits: 3,
  }).format(value);
}

function formatEditableDecimal(value: number | null | undefined): string {
  if (value === null || value === undefined || !Number.isFinite(value)) return "0";
  const rounded = Math.round(value * 100) / 100;
  if (Number.isInteger(rounded)) return String(rounded);
  return rounded.toFixed(2).replace(".", ",");
}

function parseDecimalInput(raw: string): number | null {
  const cleaned = raw.replace(/\s+/g, "").replace(",", ".").trim();
  if (!cleaned) return null;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? Math.round(parsed * 100) / 100 : Number.NaN;
}

function buildManualServiceDuplicateKey(params: {
  localizacao: string;
  poligonal: string;
  numeroSelo: string;
  tipoServico: string;
  servico: string;
  quantidade: string;
}): string {
  return JSON.stringify([
    normalizeArea(params.localizacao),
    extractPolyCore(params.poligonal) || normalizeText(params.poligonal),
    normalizeSeal(params.numeroSelo),
    normalizeArea(params.tipoServico || "SERVIÇO EXTRA"),
    normalizeArea(params.servico),
    parseMoneyValue(params.quantidade) ?? normalizeText(params.quantidade),
  ]);
}

export const ServicosSelosView: React.FC<ServicosSelosViewProps> = ({
  gasUrl,
  areas,
  poligonaisPorArea,
  selosEmAndamento,
  selosTodos = [],
  isConnected,
  isOnline = true,
  defaultResponsavel = "",
  servicosSelosParserVersion,
  onMarkSupportsServicosSelos,
  onOpenAppsScriptInSync,
  onUpdateServicoSelo,
  onCreateServicoSelo,
  syncVersion = 0,
  onSearchFocusChange,
  initialLookup = null,
}) => {
  const isDesktop = useIsDesktop();
  const [budgetCeiling] = useUniversalBudgetCeiling();
  const [viewTab, setViewTab] = useState<"pesquisa" | "relatorio">("pesquisa");
  const [responsavel, setResponsavel] = useState<string>(
    () => getStoredResponsavelLog() || defaultResponsavel,
  );
  const [localizacaoQuery, setLocalizacaoQuery] = useState("");
  const [showLocSuggestions, setShowLocSuggestions] = useState(false);
  const [poligonal, setPoligonal] = useState("");
  const [selo, setSelo] = useState("");
  const [expandedTipos, setExpandedTipos] = useState<Record<string, boolean>>({});

  const [searching, setSearching] = useState(false);
  const [searchError, setSearchError] = useState<string | null>(null);
  const [hasSearched, setHasSearched] = useState(false);
  const [results, setResults] = useState<ServicoSeloItem[]>([]);
  const [totalEncontrados, setTotalEncontrados] = useState<number>(0);
  const [selosCruzadosAba, setSelosCruzadosAba] = useState<SeloItem[]>([]);
  const [sheetNameFound, setSheetNameFound] = useState<string>("serviços selos");
  const [detectedCols, setDetectedCols] = useState<{
    adicaoCol: string;
    supressaoCol: string;
    dataCol: string;
    logCol: string;
    proprietarioCol?: string;
  } | null>(null);

  const [successNotice, setSuccessNotice] = useState<string | null>(null);
  const [exportingSearchPdf, setExportingSearchPdf] = useState(false);
  const [exportingSearchExcel, setExportingSearchExcel] = useState(false);
  const [confirmDeleteItemId, setConfirmDeleteItemId] = useState<string | null>(null);
  const [deletingItemId, setDeletingItemId] = useState<string | null>(null);

  // Bottom-sheet modal for editing Adição / Supressão
  const [activeItem, setActiveItem] = useState<ServicoSeloItem | null>(null);
  const [editMode, setEditMode] = useState<"somar" | "definir">("somar");
  const [adicaoInput, setAdicaoInput] = useState("");
  const [supressaoInput, setSupressaoInput] = useState("");
  const [modalError, setModalError] = useState<string | null>(null);
  const [savingRow, setSavingRow] = useState(false);

  // Modal para incluir novo serviço não listado inicialmente na planilha
  const [showCreateModal, setShowCreateModal] = useState(false);
  const [newLocalizacao, setNewLocalizacao] = useState("");
  const [showCreateLocSuggestions, setShowCreateLocSuggestions] = useState(false);
  const [newPoligonal, setNewPoligonal] = useState("");
  const [newNumeroSelo, setNewNumeroSelo] = useState("");
  const [newProprietario, setNewProprietario] = useState("");
  const [propManuallyEdited, setPropManuallyEdited] = useState(false);
  const [newTipoServico, setNewTipoServico] = useState("");
  const [newServico, setNewServico] = useState("");
  const [newQuantidade, setNewQuantidade] = useState("0");
  const [newTotal, setNewTotal] = useState("0");
  const [qtdManuallyEdited, setQtdManuallyEdited] = useState(false);
  const [totalManuallyEdited, setTotalManuallyEdited] = useState(false);
  const [createUnitPrice, setCreateUnitPrice] = useState<number | null>(null);
  const [createServiceSource, setCreateServiceSource] = useState<"selo" | "planilha" | null>(null);
  const [createExistingRow, setCreateExistingRow] = useState<ServicoSeloItem | null>(null);
  const [liveCreateSealRows, setLiveCreateSealRows] = useState<ServicoSeloItem[]>([]);
  const [loadingCreateSealData, setLoadingCreateSealData] = useState(false);
  const [newAdicao, setNewAdicao] = useState("");
  const [createError, setCreateError] = useState<string | null>(null);
  const [creatingService, setCreatingService] = useState(false);
  const [createDuplicatePrompt, setCreateDuplicatePrompt] = useState<{
    key: string;
    rows: ServicoSeloItem[];
  } | null>(null);

  // Catálogo dependente Tipo de serviço (Col M) -> Descrição do serviço (Col O)
  const [allCachedServicos, setAllCachedServicos] = useState<ServicoSeloItem[]>([]);
  const [remoteCatalogo, setRemoteCatalogo] = useState<ServicoCatalogoItem[]>([]);
  const [showTipoDropdown, setShowTipoDropdown] = useState(false);
  const [showServicoDropdown, setShowServicoDropdown] = useState(false);
  const createLocBoxRef = useRef<HTMLDivElement>(null);
  const tipoBoxRef = useRef<HTMLDivElement>(null);
  const servicoBoxRef = useRef<HTMLDivElement>(null);

  // Relatório Adição / Supressão + Composição Analítica por selo (offline-first Dexie)
  const [reportItems, setReportItems] = useState<ServicoSeloItem[]>([]);
  const [allReportServicos, setAllReportServicos] = useState<ServicoSeloItem[]>([]);
  const [reportLoading, setReportLoading] = useState(false);
  const [reportSearch, setReportSearch] = useState("");
  const [reportTypeFilter, setReportTypeFilter] = useState<"todos" | "adicao" | "supressao">("todos");

  const locBoxRef = useRef<HTMLDivElement>(null);
  const lastHandledLookupIdRef = useRef<number | null>(null);

  const selosBase = useMemo(
    () => (selosTodos.length > 0 ? selosTodos : selosEmAndamento),
    [selosTodos, selosEmAndamento],
  );

  const loadReportItems = useCallback(async () => {
    setReportLoading(true);
    try {
      const changed = await queryOfflineServicosAlterados(db);
      setReportItems(changed);
      if (viewTab === "relatorio") {
        const allRows = await db.servicos_selos.toArray();
        setAllReportServicos(allRows);
      }
    } finally {
      setReportLoading(false);
    }
  }, [viewTab]);

  useEffect(() => {
    void loadReportItems();
  }, [loadReportItems, syncVersion, viewTab]);

  // Carrega o histórico completo de serviços em memória somente enquanto o modal de criação estiver aberto
  useEffect(() => {
    if (!showCreateModal) {
      setAllCachedServicos([]);
      return;
    }
    let active = true;
    void db.servicos_selos.toArray().then((rows) => {
      if (active) setAllCachedServicos(rows);
    });
    return () => {
      active = false;
    };
  }, [showCreateModal]);

  useEffect(() => {
    let active = true;
    void (async () => {
      const cached = await getMetaValue<ServicoCatalogoItem[]>(db, SERVICOS_CATALOGO_META_KEY);
      if (active && Array.isArray(cached) && cached.length > 0) {
        setRemoteCatalogo(cached);
      }
      if (isOnline && isValidGasUrl(gasUrl)) {
        const fetched = await fetchServicosCatalogo(gasUrl);
        if (active && fetched.length > 0) {
          setRemoteCatalogo(fetched);
          await setMetaValue(db, SERVICOS_CATALOGO_META_KEY, fetched);
        }
      }
    })();
    return () => {
      active = false;
    };
  }, [gasUrl, isOnline]);

  useEffect(() => {
    setStoredResponsavelLog(responsavel);
  }, [responsavel]);

  useEffect(() => {
    onSearchFocusChange?.(showLocSuggestions);
    return () => onSearchFocusChange?.(false);
  }, [showLocSuggestions, onSearchFocusChange]);

  useEffect(() => {
    if (
      !showLocSuggestions &&
      !showCreateLocSuggestions &&
      !showTipoDropdown &&
      !showServicoDropdown
    ) {
      return;
    }
    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (showLocSuggestions && locBoxRef.current && !locBoxRef.current.contains(target)) {
        setShowLocSuggestions(false);
      }
      if (
        showCreateLocSuggestions &&
        createLocBoxRef.current &&
        !createLocBoxRef.current.contains(target)
      ) {
        setShowCreateLocSuggestions(false);
      }
      if (showTipoDropdown && tipoBoxRef.current && !tipoBoxRef.current.contains(target)) {
        setShowTipoDropdown(false);
      }
      if (showServicoDropdown && servicoBoxRef.current && !servicoBoxRef.current.contains(target)) {
        setShowServicoDropdown(false);
      }
    };
    document.addEventListener("pointerdown", handlePointerDown);
    return () => document.removeEventListener("pointerdown", handlePointerDown);
  }, [showLocSuggestions, showCreateLocSuggestions, showTipoDropdown, showServicoDropdown]);

  const getAreaSuggestionsForQuery = useCallback(
    (queryStr: string) => {
      const mergedMap = new Map<string, AreaItem>();
      for (const a of areas) {
        const k = normalizeArea(a.nome);
        if (k && !mergedMap.has(k)) mergedMap.set(k, a);
      }
      for (const s of selosBase) {
        const k = normalizeArea(s.localizacao);
        if (k && !mergedMap.has(k)) {
          mergedMap.set(k, {
            id: `selo_loc_${k}`,
            nome: s.localizacao,
            construtora: "Aba Selos",
          });
        }
      }
      const allAreas = Array.from(mergedMap.values());

      const q = normalizeArea(queryStr);
      if (!q) {
        return allAreas
          .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }))
          .slice(0, 12);
      }
      const tokens = q.split(" ").filter(Boolean);
      return allAreas
        .map((a) => {
          const nameKey = normalizeArea(a.nome);
          const words = nameKey.split(" ");
          let score = 99;
          if (nameKey === q) score = 0;
          else if (nameKey.startsWith(q)) score = 1;
          else if (words.some((w) => w.startsWith(q))) score = 2;
          else if (nameKey.includes(q)) score = 3;
          else if (tokens.length > 1 && tokens.every((t) => nameKey.includes(t))) score = 4;
          return { area: a, score };
        })
        .filter((entry) => entry.score < 99)
        .sort(
          (a, b) =>
            a.score - b.score ||
            a.area.nome.localeCompare(b.area.nome, "pt-BR", { sensitivity: "base" }),
        )
        .slice(0, 12)
        .map((entry) => entry.area);
    },
    [areas, selosBase],
  );

  const getAvailablePoligonaisForLoc = useCallback(
    (locQueryStr: string) => {
      const areaKey = normalizeArea(locQueryStr);
      if (!areaKey) return [];
      const seen = new Map<string, string>();
      for (const p of poligonaisPorArea[areaKey] || []) {
        const clean = String(p || "").trim();
        const pk = normalizeText(clean);
        if (clean && !seen.has(pk)) seen.set(pk, clean);
      }
      for (const s of selosBase) {
        if (normalizeArea(s.localizacao) !== areaKey) continue;
        const clean = String(s.poligonal || "").trim();
        const pk = normalizeText(clean);
        if (clean && !seen.has(pk)) seen.set(pk, clean);
      }
      return Array.from(seen.values()).sort((a, b) =>
        a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
      );
    },
    [poligonaisPorArea, selosBase],
  );

  const getQuickSelosForQuery = useCallback(
    (locQueryStr: string, polyQueryStr: string) => {
      const areaKey = normalizeArea(locQueryStr);
      const polyKey = normalizeText(String(polyQueryStr ?? ""));
      if (!areaKey) return [];
      const matched = selosBase.filter((item) => {
        if (normalizeArea(item.localizacao) !== areaKey) return false;
        if (polyKey && normalizeText(String(item.poligonal ?? "")) !== polyKey) return false;
        return true;
      });
      const seen = new Set<string>();
      const list: SeloItem[] = [];
      for (const item of matched) {
        const numSelo = String(item.numero_selo ?? "").trim();
        const polyStr = String(item.poligonal ?? "").trim();
        const k = `${normalizeText(polyStr)}::${normalizeSeal(numSelo)}`;
        if (seen.has(k)) continue;
        seen.add(k);
        list.push({
          ...item,
          numero_selo: numSelo,
          poligonal: polyStr,
        });
      }
      return list
        .sort((a, b) =>
          String(a.numero_selo ?? "").localeCompare(String(b.numero_selo ?? ""), "pt-BR", {
            numeric: true,
            sensitivity: "base",
          }),
        )
        .slice(0, 24);
    },
    [selosBase],
  );

  // Progressive location autocomplete from cached areas + seals
  const areaSuggestions = useMemo(
    () => getAreaSuggestionsForQuery(localizacaoQuery),
    [getAreaSuggestionsForQuery, localizacaoQuery],
  );

  // Known polygons for typed/selected location
  const availablePoligonais = useMemo(
    () => getAvailablePoligonaisForLoc(localizacaoQuery),
    [getAvailablePoligonaisForLoc, localizacaoQuery],
  );

  // Quick seal suggestions from "Selos" sheet matching current location (+ optional poligonal)
  const quickSelos = useMemo(
    () => getQuickSelosForQuery(localizacaoQuery, poligonal),
    [getQuickSelosForQuery, localizacaoQuery, poligonal],
  );

  // Mesmas sugestões dentro do modal "Incluir Novo Serviço"
  const createAreaSuggestions = useMemo(
    () => getAreaSuggestionsForQuery(newLocalizacao),
    [getAreaSuggestionsForQuery, newLocalizacao],
  );

  const createAvailablePoligonais = useMemo(
    () => getAvailablePoligonaisForLoc(newLocalizacao),
    [getAvailablePoligonaisForLoc, newLocalizacao],
  );

  const createQuickSelos = useMemo(
    () => getQuickSelosForQuery(newLocalizacao, newPoligonal),
    [getQuickSelosForQuery, newLocalizacao, newPoligonal],
  );

  const proprietariosResumo = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    for (const item of results) {
      const name = String(item.proprietario || "").trim();
      if (!name) continue;
      const key = normalizeArea(name);
      if (!seen.has(key)) {
        seen.add(key);
        list.push(name);
      }
    }
    return list;
  }, [results]);

  const catalogoUnitPriceMap = useMemo(
    () =>
      buildCatalogoUnitPriceMap(
        remoteCatalogo,
        allReportServicos.length > 0 ? allReportServicos : results,
      ),
    [remoteCatalogo, allReportServicos, results],
  );

  const orcamentoPorSelo = useMemo(
    () =>
      buildSelosFinancialSummaries({
        servicos: results,
        catalogoUnitPriceMap,
        areas,
        selosReferencia: selosCruzadosAba.length > 0 ? selosCruzadosAba : selosBase,
        teto: budgetCeiling,
      }),
    [results, catalogoUnitPriceMap, areas, selosCruzadosAba, selosBase, budgetCeiling],
  );

  const compositionItems = useMemo(
    () => orcamentoPorSelo.flatMap((selo) => selo.itens.map(({ item }) => item)),
    [orcamentoPorSelo],
  );

  const duplicateCountByItem = useMemo(() => {
    const duplicateCounts = new Map<ServicoSeloItem, number>();
    for (const selo of orcamentoPorSelo) {
      for (const { item, duplicatasIgnoradas } of selo.itens) {
        if (duplicatasIgnoradas) duplicateCounts.set(item, duplicatasIgnoradas);
      }
    }
    return duplicateCounts;
  }, [orcamentoPorSelo]);

  const alteredSearchSelos = useMemo(
    () => orcamentoPorSelo.filter((s) => s.qtdItensAlterados > 0),
    [orcamentoPorSelo],
  );

  const alteredSearchGroups = useMemo(
    () =>
      groupServicosComAlteracao(
        alteredSearchSelos.flatMap((s) => s.itensAlterados.map((x) => x.item)),
        {
          areas,
          selosReferencia: selosCruzadosAba.length > 0 ? selosCruzadosAba : selosBase,
        },
      ),
    [alteredSearchSelos, areas, selosCruzadosAba, selosBase],
  );

  const buildSearchExportFilterLabel = () => {
    const parts: string[] = [];
    if (localizacaoQuery.trim()) parts.push(`Área: ${localizacaoQuery.trim()}`);
    if (poligonal.trim()) parts.push(`Poligonal: ${poligonal.trim()}`);
    if (selo.trim()) parts.push(`Selo: ${selo.trim()}`);
    if (alteredSearchSelos.length > 0) {
      parts.push(`${alteredSearchSelos.length} selo(s) com aditivo/supressão`);
    } else if (orcamentoPorSelo.length > 0) {
      parts.push(`${orcamentoPorSelo.length} selo(s) pesquisado(s)`);
    }
    return parts.join(" | ");
  };

  const handleExportSearchPdf = async () => {
    if (orcamentoPorSelo.length === 0) return;
    setExportingSearchPdf(true);
    setSearchError(null);
    try {
      const { shareOrDownloadServicosReportPdf } = await import("../utils/servicosReportPdf");
      const outcome = await shareOrDownloadServicosReportPdf(
        {
          groups: alteredSearchGroups,
          filtroResumo: buildSearchExportFilterLabel(),
          selosSummaries: orcamentoPorSelo,
          includeFinancials: isDesktop,
          includeUnaltered: true,
        },
        !isDesktop,
      );
      if (outcome === "shared" || outcome === "downloaded") {
        setSuccessNotice(
          outcome === "shared"
            ? "PDF da composição analítica compartilhado com sucesso."
            : "PDF da composição analítica e orçamento baixado com sucesso.",
        );
        window.setTimeout(() => setSuccessNotice(null), 5000);
      }
    } catch (err) {
      setSearchError(
        err instanceof Error ? `Erro ao gerar PDF: ${err.message}` : "Não foi possível gerar o PDF.",
      );
    } finally {
      setExportingSearchPdf(false);
    }
  };

  const handleExportSearchExcel = async () => {
    if (orcamentoPorSelo.length === 0) return;
    setExportingSearchExcel(true);
    setSearchError(null);
    try {
      const { exportServicosReportExcel } = await import("../utils/servicosReportExcel");
      const filename = exportServicosReportExcel({
        selosSummaries: orcamentoPorSelo,
        somenteQuantidades: !isDesktop,
        filtroResumo: buildSearchExportFilterLabel(),
        includeUnaltered: true,
      });
      setSuccessNotice(
        isDesktop
          ? `Planilha "${filename}" exportada com composição analítica e Valor Final.`
          : `Planilha "${filename}" exportada com quantidades.`,
      );
      window.setTimeout(() => setSuccessNotice(null), 5000);
    } catch (err) {
      setSearchError(
        err instanceof Error
          ? `Erro ao gerar Excel: ${err.message}`
          : "Não foi possível gerar a planilha Excel.",
      );
    } finally {
      setExportingSearchExcel(false);
    }
  };

  const handleDeleteServiceItem = async (item: ServicoSeloItem) => {
    if (!item.id) return;
    setDeletingItemId(item.id);
    setSearchError(null);
    try {
      const supabase = isOnline ? getSupabaseClient() : null;
      const res = await deleteOrphanServicos({ supabase, items: [item] }, db);
      if (res.failedCount > 0) {
        setSearchError(
          res.errors[0] || "Não foi possível excluir este serviço do Supabase (verifique se você é administrador).",
        );
        return;
      }
      setResults((prev) => prev.filter((r) => r.id !== item.id));
      setTotalEncontrados((prev) => Math.max(0, prev - 1));
      setAllReportServicos((prev) => prev.filter((r) => r.id !== item.id));
      setConfirmDeleteItemId(null);
      setSuccessNotice(
        `Serviço "${item.colO?.valorFormatado || "item"}" excluído. Os totais do selo foram recalculados.`,
      );
      window.setTimeout(() => setSuccessNotice(null), 5000);
    } catch (err) {
      setSearchError(
        err instanceof Error ? err.message : "Erro ao excluir serviço.",
      );
    } finally {
      setDeletingItemId(null);
    }
  };

  const duplicateLineKeysInResults = useMemo(() => {
    const sourcesByLine = new Map<string, Set<string>>();
    for (const r of results) {
      const fin = computeRowFinancialBreakdown(r, catalogoUnitPriceMap);
      const key = buildServicoDuplicateLineKey(
        r.colM?.valorFormatado || "",
        r.colO?.valorFormatado || "",
        fin.qtdOriginal,
      );
      const sources = sourcesByLine.get(key) || new Set<string>();
      sources.add(getServicoAuditSourceKey(r));
      sourcesByLine.set(key, sources);
    }
    return new Set(
      Array.from(sourcesByLine.entries())
        .filter(([, sources]) => sources.size > 1)
        .map(([key]) => key),
    );
  }, [catalogoUnitPriceMap, results]);

  const groupedResults = useMemo(() => {
    const groups = new Map<
      string,
      {
        tipoKey: string;
        tipoLabel: string;
        itens: ServicoSeloItem[];
        totalValorOriginal: number;
        totalValorFinal: number;
        hasValorFinal: boolean;
        totalQtdPrevista: number;
        totalQtdFinal: number;
        totalAdicao: number;
        totalSupressao: number;
        pendingCount: number;
      }
    >();

    for (const item of compositionItems) {
      const rawTipo = String(item.colM?.valorFormatado || "").replace(/\s+/g, " ").trim();
      const tipoLabel = rawTipo && rawTipo !== "—" && rawTipo !== "-" ? rawTipo : "OUTROS SERVIÇOS";
      const tipoKey = normalizeArea(tipoLabel) || "__outros__";

      let group = groups.get(tipoKey);
      if (!group) {
        group = {
          tipoKey,
          tipoLabel,
          itens: [],
          totalValorOriginal: 0,
          totalValorFinal: 0,
          hasValorFinal: false,
          totalQtdPrevista: 0,
          totalQtdFinal: 0,
          totalAdicao: 0,
          totalSupressao: 0,
          pendingCount: 0,
        };
        groups.set(tipoKey, group);
      }

      group.itens.push(item);
      const fin = computeRowFinancialBreakdown(item, catalogoUnitPriceMap);
      group.totalValorOriginal =
        Math.round((group.totalValorOriginal + fin.valorOriginal) * 100) / 100;
      group.totalValorFinal =
        Math.round((group.totalValorFinal + fin.valorFinalCalculado) * 100) / 100;
      if (fin.valorOriginal > 0 || fin.valorFinalCalculado > 0 || fin.valorColW !== null) {
        group.hasValorFinal = true;
      }
      group.totalQtdPrevista = Math.round((group.totalQtdPrevista + fin.qtdOriginal) * 100) / 100;
      group.totalQtdFinal = Math.round((group.totalQtdFinal + fin.qtdFinal) * 100) / 100;
      group.totalAdicao = Math.round((group.totalAdicao + fin.adicao) * 100) / 100;
      group.totalSupressao = Math.round((group.totalSupressao + fin.supressao) * 100) / 100;
      if (item._pending || item._conflict) {
        group.pendingCount += 1;
      }
    }

    return Array.from(groups.values());
  }, [compositionItems, catalogoUnitPriceMap]);

  const allGroupsExpanded =
    groupedResults.length > 0 && groupedResults.every((g) => Boolean(expandedTipos[g.tipoKey]));

  const toggleTipoGroup = (tipoKey: string) => {
    setExpandedTipos((prev) => ({
      ...prev,
      [tipoKey]: !prev[tipoKey],
    }));
  };

  const toggleAllGroups = () => {
    if (allGroupsExpanded) {
      setExpandedTipos({});
    } else {
      const next: Record<string, boolean> = {};
      for (const g of groupedResults) next[g.tipoKey] = true;
      setExpandedTipos(next);
    }
  };

  const openSeloOrder = () => {
    setExpandedTipos(Object.fromEntries(groupedResults.map((group) => [group.tipoKey, true])));
    document.getElementById("servicos-selo-os")?.scrollIntoView({
      behavior: "smooth",
      block: "start",
    });
  };

  const executeSearch = useCallback(
    async (rawLoc: string, rawPoly: string, rawSelo: string, servicoIds?: string[]) => {
      setSearchError(null);
      setSuccessNotice(null);
      setShowLocSuggestions(false);
      setExpandedTipos({});

      const locTrim = String(rawLoc ?? "").trim();
      const polyTrim = String(rawPoly ?? "").trim();
      const seloTrim = String(rawSelo ?? "").trim();

      if (!locTrim && !seloTrim && !polyTrim) {
        setSearchError("Informe a localização, a poligonal ou o número do selo para pesquisar.");
        return;
      }

      setSearching(true);
      try {
      // 1. Consulta offline-first diretamente no IndexedDB (Dexie.js)
      const localRes = await queryOfflineServicosSelos(db, {
        localizacao: locTrim,
        poligonal: polyTrim,
        selo: seloTrim,
        apenasCruzados: true,
        servicoIds,
      });

      const localTableHasData = (await db.servicos_selos.count()) > 0;

      if (localRes.itens.length > 0 || !isOnline || (localTableHasData && !isConnected)) {
        let finalItens = localRes.itens;
        // Se os itens locais ainda não tiverem a Coluna W (Valor final) sincronizada e estivermos online com Apps Script conectado, enriquece via GAS sem perder pendências locais
        if (
          finalItens.length > 0 &&
          !finalItens.some((it) => hasColWData(it)) &&
          isOnline &&
          isConnected
        ) {
          try {
            const gasRes = await searchServicosSelos(
              {
                localizacao: locTrim,
                poligonal: polyTrim,
                selo: seloTrim,
                apenasCruzados: true,
              },
              gasUrl,
            );
            const parserVer = gasRes.servicosSelosParserVersion ?? servicosSelosParserVersion ?? 4;
            onMarkSupportsServicosSelos?.(true, parserVer);
            const byRow = new Map<number, ServicoSeloItem>();
            for (const gi of gasRes.itens) {
              if (gi.rowNumber > 0) byRow.set(gi.rowNumber, gi);
            }
            const enrichedToPersist: ServicoSeloItem[] = [];
            finalItens = finalItens.map((li) => {
              const matched = li.rowNumber > 0 ? byRow.get(li.rowNumber) : undefined;
              if (!matched || !hasColWData(matched)) return li;
              const updated = {
                ...li,
                colW: matched.colW,
                valorFinal: matched.valorFinal,
              };
              if (li.id) enrichedToPersist.push(updated);
              return updated;
            });
            if (enrichedToPersist.length > 0) {
              void Promise.all(
                enrichedToPersist.map((row) =>
                  db.servicos_selos.update(row.id!, {
                    colW: row.colW,
                    valorFinal: row.valorFinal,
                  }),
                ),
              );
            }
          } catch {
            // mantém os dados offline já carregados
          }
        }

        setResults(finalItens);
        setTotalEncontrados(localRes.totalEncontrados ?? finalItens.length);
        setSelosCruzadosAba(localRes.selosEncontradosNaAbaSelos || []);
        setSheetNameFound(localRes.aba || "serviços selos");
        setDetectedCols(localRes.colunasDetectadas);
        setHasSearched(true);
        return;
      }

      // 2. Se ainda não houver itens no Dexie e houver URL GAS conectada online, consulta backup GAS
      if (!isConnected) {
        setResults(localRes.itens);
        setTotalEncontrados(localRes.totalEncontrados ?? 0);
        setSelosCruzadosAba(localRes.selosEncontradosNaAbaSelos || []);
        setSheetNameFound("serviços selos");
        setDetectedCols(localRes.colunasDetectadas);
        setHasSearched(true);
        return;
      }

      try {
        const res = await searchServicosSelos(
          {
            localizacao: locTrim,
            poligonal: polyTrim,
            selo: seloTrim,
            apenasCruzados: true,
          },
          gasUrl,
        );
        setResults(res.itens);
        setTotalEncontrados(res.totalEncontrados ?? res.itens.length);
        setSelosCruzadosAba(res.selosEncontradosNaAbaSelos || []);
        setSheetNameFound(res.aba || "serviços selos");
        setDetectedCols(res.colunasDetectadas);
        setHasSearched(true);

        const parserVer = res.servicosSelosParserVersion ?? servicosSelosParserVersion ?? 4;
        onMarkSupportsServicosSelos?.(true, parserVer);
      } catch (gasErr) {
        // Se a base local/Supabase já está carregada, não bloqueia a pesquisa por erro de cabeçalho no backup do Google Sheets
        if (localTableHasData) {
          setResults(localRes.itens);
          setTotalEncontrados(localRes.totalEncontrados ?? 0);
          setSelosCruzadosAba(localRes.selosEncontradosNaAbaSelos || []);
          setSheetNameFound("serviços selos");
          setDetectedCols(localRes.colunasDetectadas);
          setHasSearched(true);
          return;
        }
        throw gasErr;
      }
    } catch (err) {
      if (err instanceof GasApiError && err.code === "not_found") {
        const msg = err.message || "";
        const isMissingTab = msg.toLowerCase().includes("serviços selos");
        if (isMissingTab) {
          setSearchError(
            "A aba 'serviços selos' ainda não existe na planilha. Crie a aba com esse nome e insira seus dados manualmente.",
          );
          onMarkSupportsServicosSelos?.(true, servicosSelosParserVersion ?? 5);
        } else {
          onMarkSupportsServicosSelos?.(false, null);
          setSearchError(
            "Sua planilha está com uma versão anterior do Apps Script. Abra a aba Sync > Conexão com Google Sheets para verificar ou atualizar.",
          );
        }
      } else {
        setSearchError(
          err instanceof Error ? err.message : "Erro ao buscar registros na aba 'serviços selos'.",
        );
      }
      setResults([]);
      setTotalEncontrados(0);
      setSelosCruzadosAba([]);
      } finally {
        setSearching(false);
      }
    },
    [gasUrl, isConnected, isOnline, onMarkSupportsServicosSelos, servicosSelosParserVersion],
  );

  const handleSearch = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    await executeSearch(localizacaoQuery, poligonal, selo);
  };

  useEffect(() => {
    if (!initialLookup) return;
    if (lastHandledLookupIdRef.current === initialLookup.requestId) return;
    lastHandledLookupIdRef.current = initialLookup.requestId;
    setViewTab("pesquisa");
    setLocalizacaoQuery(initialLookup.localizacao);
    setPoligonal(initialLookup.poligonal);
    setSelo(initialLookup.numeroSelo);
    setShowLocSuggestions(false);
    void executeSearch(
      initialLookup.localizacao,
      initialLookup.poligonal,
      initialLookup.numeroSelo,
      initialLookup.servicoIds,
    );
  }, [initialLookup, executeSearch]);

  const openEditModal = (item: ServicoSeloItem) => {
    setActiveItem(item);
    setEditMode("somar");
    setAdicaoInput("");
    setSupressaoInput("");
    setModalError(null);
  };

  const closeEditModal = () => {
    if (savingRow) return;
    setActiveItem(null);
    setModalError(null);
  };

  // Registros do selo atualmente selecionado no modal "Incluir Novo Serviço"
  const activeCreateSealRows = useMemo(() => {
    const locNorm = normalizeArea(newLocalizacao);
    const polyCore = extractPolyCore(newPoligonal) || normalizeText(newPoligonal);
    const seloNorm = normalizeSeal(newNumeroSelo);
    const propNorm = normalizeArea(newProprietario);
    if (!locNorm || !seloNorm) return [] as ServicoSeloItem[];

    const matchRow = (row: ServicoSeloItem) => {
      const rLoc = normalizeArea(row.localizacaoTratada || row.colunaG || "");
      const rPolyCore =
        extractPolyCore(row.poligonalTratada || "") ||
        normalizeText(row.poligonalTratada || "");
      const rSelo = normalizeSeal(
        row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`,
      );
      if (rLoc !== locNorm) return false;
      if (polyCore && rPolyCore && rPolyCore !== polyCore) return false;
      if (rSelo !== seloNorm) return false;
      const rProp = normalizeArea(row.proprietario || "");
      if (propNorm && rProp && rProp !== propNorm) return false;
      return true;
    };

    const byKey = new Map<string, ServicoSeloItem>();
    const addCandidate = (row: ServicoSeloItem) => {
      if (!matchRow(row)) return;
      const key =
        row.rowNumber > 0
          ? `row:${row.rowNumber}`
          : row.id
            ? `id:${row.id}`
            : `${normalizeArea(row.colM?.valorFormatado || "")}::${normalizeArea(row.colO?.valorFormatado || "")}`;
      const existing = byKey.get(key);
      if (!existing || (!existing.proprietario && row.proprietario)) {
        byKey.set(key, row);
      }
    };

    for (const r of liveCreateSealRows) addCandidate(r);
    for (const r of results) addCandidate(r);
    for (const r of allCachedServicos) addCandidate(r);

    return Array.from(byKey.values());
  }, [
    allCachedServicos,
    liveCreateSealRows,
    newLocalizacao,
    newNumeroSelo,
    newPoligonal,
    newProprietario,
    results,
  ]);

  // Busca na planilha dados do selo selecionado no modal (proprietário + itens existentes)
  useEffect(() => {
    if (!showCreateModal) return;
    const locTrim = newLocalizacao.trim();
    const polyTrim = newPoligonal.trim();
    const seloTrim = newNumeroSelo.trim();
    if (!locTrim || !seloTrim) {
      setLiveCreateSealRows([]);
      setLoadingCreateSealData(false);
      return;
    }

    if (!isOnline || !isConnected || !isValidGasUrl(gasUrl)) {
      setLoadingCreateSealData(false);
      return;
    }

    let cancelled = false;
    const timer = window.setTimeout(() => {
      setLoadingCreateSealData(true);
      void searchServicosSelos(
        {
          localizacao: locTrim,
          poligonal: polyTrim,
          selo: seloTrim,
          apenasCruzados: false,
        },
        gasUrl,
      )
        .then((res) => {
          if (!cancelled) {
            setLiveCreateSealRows(Array.isArray(res.itens) ? res.itens : []);
          }
        })
        .catch(() => {
          // mantém os dados em cache local
        })
        .finally(() => {
          if (!cancelled) setLoadingCreateSealData(false);
        });
    }, 220);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [gasUrl, isConnected, isOnline, newLocalizacao, newNumeroSelo, newPoligonal, showCreateModal]);

  // Preenche automaticamente o nome do proprietário ao selecionar localização + poligonal + selo
  const resolvedCreateOwner = useMemo(() => {
    for (const row of activeCreateSealRows) {
      const prop = String(row.proprietario || "").trim();
      if (prop) return prop;
    }
    return "";
  }, [activeCreateSealRows]);

  useEffect(() => {
    if (!showCreateModal || propManuallyEdited) return;
    setNewProprietario(resolvedCreateOwner);
  }, [propManuallyEdited, resolvedCreateOwner, showCreateModal]);

  // Catálogo consolidado (aba serviços + serviços selos em cache local e selo atual)
  const catalogoLookup = useMemo(() => {
    const byTipo = new Map<
      string,
      { tipo: string; descMap: Map<string, ServicoCatalogoItem> }
    >();
    const allDescMap = new Map<string, ServicoCatalogoItem>();

    const mergeEntry = (existing: ServicoCatalogoItem, incoming: ServicoCatalogoItem): ServicoCatalogoItem => {
      const nextQtd =
        existing.qtdPrevista !== null && existing.qtdPrevista !== undefined && existing.qtdPrevista > 0
          ? existing.qtdPrevista
          : incoming.qtdPrevista ?? existing.qtdPrevista ?? null;
      const nextTotal =
        existing.totalPrevisto !== null && existing.totalPrevisto !== undefined && existing.totalPrevisto > 0
          ? existing.totalPrevisto
          : incoming.totalPrevisto ?? existing.totalPrevisto ?? null;
      const nextUnit =
        existing.valorUnitario !== null && existing.valorUnitario !== undefined && existing.valorUnitario > 0
          ? existing.valorUnitario
          : incoming.valorUnitario ?? existing.valorUnitario ?? null;
      return {
        tipo: existing.tipo || incoming.tipo,
        descricao: existing.descricao,
        unidade: existing.unidade || incoming.unidade,
        qtdPrevista: nextQtd,
        valorUnitario: nextUnit,
        totalPrevisto: nextTotal,
      };
    };

    const addItem = (item: ServicoCatalogoItem) => {
      const desc = String(item.descricao || "").replace(/\s+/g, " ").trim();
      if (!desc || desc === "—" || desc === "-") return;
      const tipo = String(item.tipo || "").replace(/\s+/g, " ").trim();
      const tipoClean = tipo && tipo !== "—" && tipo !== "-" ? tipo : "";
      const tipoNorm = normalizeArea(tipoClean);
      const descNorm = normalizeArea(desc);
      const cleanItem: ServicoCatalogoItem = {
        tipo: tipoClean,
        descricao: desc,
        unidade: item.unidade ? String(item.unidade).trim() : undefined,
        qtdPrevista: item.qtdPrevista ?? null,
        valorUnitario: item.valorUnitario ?? null,
        totalPrevisto: item.totalPrevisto ?? null,
      };

      const pairKey = `${tipoNorm}::${descNorm}`;
      const prevAll = allDescMap.get(pairKey);
      allDescMap.set(pairKey, prevAll ? mergeEntry(prevAll, cleanItem) : cleanItem);

      if (tipoNorm) {
        let bucket = byTipo.get(tipoNorm);
        if (!bucket) {
          bucket = { tipo: tipoClean, descMap: new Map() };
          byTipo.set(tipoNorm, bucket);
        }
        const prevBucketItem = bucket.descMap.get(descNorm);
        const scopedItem = { ...cleanItem, tipo: bucket.tipo };
        bucket.descMap.set(
          descNorm,
          prevBucketItem ? mergeEntry(prevBucketItem, scopedItem) : scopedItem,
        );
      }
    };

    for (const item of remoteCatalogo) addItem(item);
    for (const row of allCachedServicos) {
      const rawTipo = String(row.colM?.valorFormatado || "").replace(/\s+/g, " ").trim();
      const rawDesc = String(row.colO?.valorFormatado || "").replace(/\s+/g, " ").trim();
      if (!rawDesc || rawDesc === "—" || rawDesc === "-") continue;
      const qtd = parseMoneyValue(row.colP?.valor ?? row.colP?.valorFormatado);
      const total = parseMoneyValue(row.colQ?.valor ?? row.colQ?.valorFormatado);
      addItem({
        tipo: rawTipo && rawTipo !== "—" && rawTipo !== "-" ? rawTipo : "",
        descricao: rawDesc,
        qtdPrevista: qtd,
        totalPrevisto: total,
        valorUnitario: deriveUnitPriceFromRow(row),
      });
    }
    for (const row of activeCreateSealRows) {
      const rawTipo = String(row.colM?.valorFormatado || "").replace(/\s+/g, " ").trim();
      const rawDesc = String(row.colO?.valorFormatado || "").replace(/\s+/g, " ").trim();
      if (!rawDesc || rawDesc === "—" || rawDesc === "-") continue;
      const qtd = parseMoneyValue(row.colP?.valor ?? row.colP?.valorFormatado);
      const total = parseMoneyValue(row.colQ?.valor ?? row.colQ?.valorFormatado);
      addItem({
        tipo: rawTipo && rawTipo !== "—" && rawTipo !== "-" ? rawTipo : "",
        descricao: rawDesc,
        qtdPrevista: qtd,
        totalPrevisto: total,
        valorUnitario: deriveUnitPriceFromRow(row),
      });
    }

    const tipos = Array.from(byTipo.entries())
      .map(([tipoNorm, entry]) => ({
        tipo: entry.tipo,
        tipoNorm,
        count: entry.descMap.size,
        descricoes: Array.from(entry.descMap.values()).sort((a, b) =>
          a.descricao.localeCompare(b.descricao, "pt-BR", { sensitivity: "base" }),
        ),
      }))
      .sort((a, b) => a.tipo.localeCompare(b.tipo, "pt-BR", { sensitivity: "base" }));

    const todasDescricoes = Array.from(allDescMap.values()).sort((a, b) =>
      a.descricao.localeCompare(b.descricao, "pt-BR", { sensitivity: "base" }),
    );

    return { byTipo, tipos, todasDescricoes };
  }, [activeCreateSealRows, allCachedServicos, remoteCatalogo]);

  const tipoQueryNorm = normalizeArea(newTipoServico);
  const selectedTipoBucket = useMemo(
    () => catalogoLookup.tipos.find((t) => t.tipoNorm === tipoQueryNorm) || null,
    [catalogoLookup.tipos, tipoQueryNorm],
  );

  const sealRowsByDescNorm = useMemo(() => {
    const map = new Map<string, ServicoSeloItem>();
    for (const row of activeCreateSealRows) {
      const dNorm = normalizeArea(row.colO?.valorFormatado || "");
      if (dNorm && !map.has(dNorm)) {
        map.set(dNorm, row);
      }
    }
    return map;
  }, [activeCreateSealRows]);

  const sealCountByTipoNorm = useMemo(() => {
    const counts = new Map<string, number>();
    for (const row of activeCreateSealRows) {
      const tNorm = normalizeArea(row.colM?.valorFormatado || "");
      if (tNorm) counts.set(tNorm, (counts.get(tNorm) ?? 0) + 1);
    }
    return counts;
  }, [activeCreateSealRows]);

  const resolveCreateServiceValues = useCallback(
    (tipoStr: string, descStr: string) => {
      const descNorm = normalizeArea(descStr);
      const tipoNorm = normalizeArea(tipoStr);
      if (!descNorm) {
        return {
          source: null as "selo" | "planilha" | null,
          existingRow: null as ServicoSeloItem | null,
          qtdPrevista: 0,
          totalPrevisto: 0,
          valorUnitario: null as number | null,
        };
      }

      const catItem =
        (tipoNorm
          ? catalogoLookup.byTipo.get(tipoNorm)?.descMap.get(descNorm)
          : undefined) ||
        catalogoLookup.todasDescricoes.find((it) => normalizeArea(it.descricao) === descNorm) ||
        null;

      // 1. Primeiro verifica se já existe no próprio selo/proprietário selecionado
      const sealMatch =
        activeCreateSealRows.find((r) => {
          const rDesc = normalizeArea(r.colO?.valorFormatado || "");
          if (rDesc !== descNorm) return false;
          if (!tipoNorm) return true;
          const rTipo = normalizeArea(r.colM?.valorFormatado || "");
          return !rTipo || rTipo === tipoNorm;
        }) ||
        sealRowsByDescNorm.get(descNorm) ||
        null;

      if (sealMatch) {
        const { qIsQuantity, qVal } = isColQQuantityLayout(sealMatch);
        const qtd = getItemQtdPrevista(sealMatch);
        const ownUnit = deriveUnitPriceFromRow(sealMatch);
        const total = qIsQuantity
          ? (getItemValorFinal(sealMatch) ?? 0)
          : (qVal ?? 0);
        const hasOwnUnit = ownUnit !== null && ownUnit > 0;
        const resolvedUnit = hasOwnUnit ? ownUnit : (catItem?.valorUnitario ?? null);
        return {
          source: (hasOwnUnit ? "selo" : "planilha") as "selo" | "planilha",
          existingRow: sealMatch,
          qtdPrevista: qtd,
          totalPrevisto:
            total > 0
              ? total
              : qtd > 0 && resolvedUnit
                ? Math.round(qtd * resolvedUnit * 100) / 100
                : 0,
          valorUnitario: resolvedUnit,
        };
      }

      // 2. Não consta neste selo: usa referência externa apenas como sugestão inicial
      const locNorm = normalizeArea(newLocalizacao);
      const refRow =
        allCachedServicos.find((r) => {
          if (isRowAppAdded(r)) return false;
          const rDesc = normalizeArea(r.colO?.valorFormatado || "");
          if (rDesc !== descNorm) return false;
          if (locNorm && normalizeArea(r.localizacaoTratada || r.colunaG || "") !== locNorm) {
            return false;
          }
          const q = getItemQtdPrevista(r);
          const u = deriveUnitPriceFromRow(r);
          return q > 0 || (u !== null && u > 0);
        }) || null;

      const qtdFromPlanilha =
        (catItem?.qtdPrevista !== null && catItem?.qtdPrevista !== undefined
          ? catItem.qtdPrevista
          : null) ??
        (refRow ? getItemQtdPrevista(refRow) : null) ??
        0;
      const unitFromPlanilha =
        (catItem?.valorUnitario !== null && catItem?.valorUnitario !== undefined && catItem.valorUnitario > 0
          ? catItem.valorUnitario
          : null) ??
        (refRow ? deriveUnitPriceFromRow(refRow) : null) ??
        null;
      const totalFromPlanilha =
        (catItem?.totalPrevisto !== null && catItem?.totalPrevisto !== undefined && catItem.totalPrevisto > 0
          ? catItem.totalPrevisto
          : null) ??
        (refRow
          ? isColQQuantityLayout(refRow).qIsQuantity
            ? getItemValorFinal(refRow)
            : isColQQuantityLayout(refRow).qVal
          : null) ??
        (qtdFromPlanilha > 0 && unitFromPlanilha
          ? Math.round(qtdFromPlanilha * unitFromPlanilha * 100) / 100
          : 0);

      return {
        source: "planilha" as const,
        existingRow: null,
        qtdPrevista: qtdFromPlanilha,
        totalPrevisto: totalFromPlanilha,
        valorUnitario: unitFromPlanilha,
      };
    },
    [activeCreateSealRows, allCachedServicos, catalogoLookup, newLocalizacao, sealRowsByDescNorm],
  );

  const applyCreateServiceSelection = useCallback(
    (tipoStr: string, descStr: string) => {
      const resolved = resolveCreateServiceValues(tipoStr, descStr);
      setCreateExistingRow(resolved.existingRow);
      setCreateServiceSource(resolved.source);
      setCreateUnitPrice(resolved.valorUnitario);
      setQtdManuallyEdited(false);
      setTotalManuallyEdited(false);
      setNewQuantidade(formatEditableDecimal(resolved.qtdPrevista));
      setNewTotal(formatEditableDecimal(resolved.totalPrevisto));
    },
    [resolveCreateServiceValues],
  );

  // Atualiza valores automaticamente se os dados do selo chegarem da planilha após escolher o serviço
  useEffect(() => {
    if (!showCreateModal || !newServico.trim()) return;
    if (qtdManuallyEdited || totalManuallyEdited) return;
    const resolved = resolveCreateServiceValues(newTipoServico, newServico);
    if (!resolved.source) return;
    setCreateExistingRow(resolved.existingRow);
    setCreateServiceSource(resolved.source);
    setCreateUnitPrice(resolved.valorUnitario);
    setNewQuantidade(formatEditableDecimal(resolved.qtdPrevista));
    setNewTotal(formatEditableDecimal(resolved.totalPrevisto));
  }, [
    activeCreateSealRows,
    newServico,
    newTipoServico,
    qtdManuallyEdited,
    resolveCreateServiceValues,
    showCreateModal,
    totalManuallyEdited,
  ]);

  const filteredTipoSuggestions = useMemo(() => {
    const q = tipoQueryNorm;
    if (!q || (selectedTipoBucket && selectedTipoBucket.tipoNorm === q)) {
      return catalogoLookup.tipos.slice(0, 60);
    }
    return catalogoLookup.tipos
      .map((t) => {
        const score = t.tipoNorm.startsWith(q) ? 0 : t.tipoNorm.includes(q) ? 1 : 99;
        return { t, score };
      })
      .filter((x) => x.score < 99)
      .sort((a, b) => a.score - b.score || a.t.tipo.localeCompare(b.t.tipo, "pt-BR"))
      .slice(0, 40)
      .map((x) => x.t);
  }, [catalogoLookup.tipos, tipoQueryNorm, selectedTipoBucket]);

  const filteredServicoSuggestions = useMemo(() => {
    const basePool: ServicoCatalogoItem[] = selectedTipoBucket
      ? selectedTipoBucket.descricoes
      : tipoQueryNorm
        ? catalogoLookup.tipos
            .filter((t) => t.tipoNorm.includes(tipoQueryNorm))
            .flatMap((t) => t.descricoes)
        : catalogoLookup.todasDescricoes;

    const q = normalizeArea(newServico);
    if (!q) return basePool.slice(0, 80);
    return basePool
      .map((item) => {
        const dNorm = normalizeArea(item.descricao);
        const score = dNorm === q ? 0 : dNorm.startsWith(q) ? 1 : dNorm.includes(q) ? 2 : 99;
        return { item, score };
      })
      .filter((x) => x.score < 99)
      .sort(
        (a, b) =>
          a.score - b.score ||
          a.item.descricao.localeCompare(b.item.descricao, "pt-BR", { sensitivity: "base" }),
      )
      .slice(0, 80)
      .map((x) => x.item);
  }, [catalogoLookup.tipos, catalogoLookup.todasDescricoes, selectedTipoBucket, tipoQueryNorm, newServico]);

  const createCalculationPreview = useMemo(() => {
    const qtdBase = parseMoneyValue(newQuantidade) ?? 0;
    const totalBase = parseMoneyValue(newTotal) ?? 0;
    const addRaw = newAdicao.trim() ? parseDecimalInput(newAdicao) : 0;
    const addNum = addRaw !== null && Number.isFinite(addRaw) ? addRaw : 0;
    const qtdAposAdicao = Math.round((qtdBase + addNum) * 100) / 100;
    const effectiveUnit =
      createUnitPrice && createUnitPrice > 0
        ? Math.round(createUnitPrice * 10000) / 10000
        : qtdBase > 0 && totalBase > 0
          ? Math.round((totalBase / qtdBase) * 10000) / 10000
          : null;
    const totalAposAdicaoValor =
      effectiveUnit !== null && effectiveUnit > 0
        ? Math.round((totalBase + addNum * effectiveUnit) * 100) / 100
        : null;
    return {
      qtdBase,
      totalBase,
      addNum,
      qtdAposAdicao,
      effectiveUnit,
      totalAposAdicaoValor,
    };
  }, [createUnitPrice, newAdicao, newQuantidade, newTotal]);

  const activeItemUnitInfo = useMemo(() => {
    if (!activeItem) return null;
    const seloLabel =
      formatCanonicalSealNumber(
        activeItem.seloConcatenado || `${activeItem.colunaI || ""}${activeItem.colunaJ || ""}`,
        "strip0",
      ) ||
      activeItem.seloConcatenado ||
      "";
    const ownerLabel = String(activeItem.proprietario || "").trim();

    if (
      typeof activeItem.precoUnitario === "number" &&
      Number.isFinite(activeItem.precoUnitario) &&
      activeItem.precoUnitario > 0
    ) {
      return {
        unitPrice: Math.round(activeItem.precoUnitario * 10000) / 10000,
        origin: "selo" as const,
        label: "Excel deste selo",
        seloLabel,
        ownerLabel,
      };
    }

    const ownUnit = resolveSafeUnitPrice(activeItem);
    if (ownUnit !== null && ownUnit > 0) {
      return {
        unitPrice: ownUnit,
        origin: "selo" as const,
        label: "Do próprio selo",
        seloLabel,
        ownerLabel,
      };
    }

    const locNorm = normalizeArea(activeItem.localizacaoTratada || activeItem.colunaG || "");
    const polyCore =
      extractPolyCore(activeItem.poligonalTratada || "") ||
      normalizeText(activeItem.poligonalTratada || "");
    const seloNorm = normalizeSeal(
      activeItem.seloConcatenado || `${activeItem.colunaI || ""}${activeItem.colunaJ || ""}`,
    );
    const propNorm = normalizeArea(ownerLabel);
    const sameSealMap = {
      byPair: new Map<string, number>(),
      byDesc: new Map<string, number>(),
    };

    const pool = [...allCachedServicos, ...allReportServicos, ...results];
    for (const row of pool) {
      if (isRowAppAdded(row)) continue;
      if (row.id && activeItem.id && row.id === activeItem.id) continue;
      const rLoc = normalizeArea(row.localizacaoTratada || row.colunaG || "");
      const rPolyCore =
        extractPolyCore(row.poligonalTratada || "") ||
        normalizeText(row.poligonalTratada || "");
      const rSelo = normalizeSeal(
        row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`,
      );
      if (rLoc !== locNorm || rSelo !== seloNorm) continue;
      if (polyCore && rPolyCore && rPolyCore !== polyCore) continue;
      const rProp = normalizeArea(row.proprietario || "");
      if (propNorm && rProp && rProp !== propNorm) continue;

      const u = resolveSafeUnitPrice(row);
      if (u === null || u <= 0) continue;
      const dNorm = normalizeArea(row.colO?.valorFormatado || "");
      if (!dNorm) continue;
      const tNorm = normalizeArea(row.colM?.valorFormatado || "");
      if (tNorm && !sameSealMap.byPair.has(`${tNorm}::${dNorm}`)) {
        sameSealMap.byPair.set(`${tNorm}::${dNorm}`, u);
      }
      if (!sameSealMap.byDesc.has(dNorm)) {
        sameSealMap.byDesc.set(dNorm, u);
      }
    }

    const fromSameSeal = resolveSafeUnitPrice(activeItem, undefined, sameSealMap);
    if (fromSameSeal !== null && fromSameSeal > 0) {
      return {
        unitPrice: fromSameSeal,
        origin: "selo" as const,
        label: "Outra linha deste selo",
        seloLabel,
        ownerLabel,
      };
    }

    const fromExternal = resolveSafeUnitPrice(activeItem, catalogoUnitPriceMap);
    if (fromExternal !== null && fromExternal > 0) {
      return {
        unitPrice: fromExternal,
        origin: "externo" as const,
        label: "Ref. externa (não consta neste selo)",
        seloLabel,
        ownerLabel,
      };
    }

    return {
      unitPrice: null,
      origin: null,
      label: "Sem preço unitário",
      seloLabel,
      ownerLabel,
    };
  }, [activeItem, allCachedServicos, allReportServicos, catalogoUnitPriceMap, results]);
  const currentCreateDuplicateKey = buildManualServiceDuplicateKey({
    localizacao: newLocalizacao.trim(),
    poligonal: newPoligonal.trim(),
    numeroSelo: formatCanonicalSealNumber(newNumeroSelo.trim(), "strip0") || newNumeroSelo.trim(),
    tipoServico: newTipoServico.trim(),
    servico: newServico.trim(),
    quantidade: newQuantidade,
  });
  const activeCreateDuplicatePrompt =
    createDuplicatePrompt?.key === currentCreateDuplicateKey ? createDuplicatePrompt : null;

  const openCreateModal = () => {
    setNewLocalizacao(localizacaoQuery.trim());
    setShowCreateLocSuggestions(false);
    setNewPoligonal(poligonal.trim());
    setNewNumeroSelo(selo.trim());
    setPropManuallyEdited(false);
    setNewProprietario(proprietariosResumo[0] || "");
    setNewTipoServico("");
    setNewServico("");
    setShowTipoDropdown(false);
    setShowServicoDropdown(false);
    setNewQuantidade("0");
    setNewTotal("0");
    setQtdManuallyEdited(false);
    setTotalManuallyEdited(false);
    setCreateUnitPrice(null);
    setCreateServiceSource(null);
    setCreateExistingRow(null);
    setLiveCreateSealRows([]);
    setNewAdicao("");
    setCreateError(null);
    setCreateDuplicatePrompt(null);
    setShowCreateModal(true);
  };

  const closeCreateModal = () => {
    if (creatingService) return;
    setShowCreateLocSuggestions(false);
    setShowTipoDropdown(false);
    setShowServicoDropdown(false);
    setShowCreateModal(false);
    setCreateError(null);
    setCreateDuplicatePrompt(null);
  };

  const handleCreateService = async (
    e?: React.FormEvent,
    allowPossibleDuplicate = false,
  ) => {
    e?.preventDefault();
    setCreateError(null);

    const locTrim = newLocalizacao.trim();
    const polyTrim = newPoligonal.trim();
    const seloTrim =
      formatCanonicalSealNumber(newNumeroSelo.trim(), "strip0") || newNumeroSelo.trim();
    const servicoTrim = newServico.trim();
    const respTrim = responsavel.trim();

    if (!locTrim || !polyTrim || !seloTrim || !servicoTrim) {
      setCreateError("Informe localização, poligonal, número do selo e descrição do serviço.");
      return;
    }
    if (!respTrim) {
      setCreateError("Informe o responsável pelo lançamento no topo da tela.");
      return;
    }

    const addParsed = newAdicao.trim() ? parseDecimalInput(newAdicao) : 0;

    if (addParsed === null || Number.isNaN(addParsed)) {
      setCreateError("Informe um valor numérico válido para Adição inicial.");
      return;
    }

    const qtdParsed = parseMoneyValue(newQuantidade);
    const totalParsed = parseMoneyValue(newTotal);
    const duplicateKey = buildManualServiceDuplicateKey({
      localizacao: locTrim,
      poligonal: polyTrim,
      numeroSelo: seloTrim,
      tipoServico: newTipoServico.trim() || "SERVIÇO EXTRA",
      servico: servicoTrim,
      quantidade: newQuantidade,
    });
    const uniqueServiceRows = new Map<string, ServicoSeloItem>();
    for (const row of [...allCachedServicos, ...liveCreateSealRows, ...results]) {
      const key = row.id
        ? `id:${row.id}`
        : row.rowNumber > 0
          ? `row:${row.rowNumber}`
          : `row:${row.localizacaoTratada}:${row.poligonalTratada}:${row.seloConcatenado}:${row.colO?.valorFormatado}`;
      uniqueServiceRows.set(key, row);
    }
    const possibleDuplicates = findPossibleManualServiceDuplicates({
      servicos: Array.from(uniqueServiceRows.values()),
      localizacao: locTrim,
      poligonal: polyTrim,
      numeroSelo: seloTrim,
      tipoServico: newTipoServico.trim() || "SERVIÇO EXTRA",
      servico: servicoTrim,
      quantidade: qtdParsed ?? 0,
    });
    if (
      possibleDuplicates.length > 0 &&
      (!allowPossibleDuplicate || createDuplicatePrompt?.key !== duplicateKey)
    ) {
      setCreateDuplicatePrompt({ key: duplicateKey, rows: possibleDuplicates });
      return;
    }
    setCreateDuplicatePrompt(null);

    setCreatingService(true);
    try {
      const servicePayload = {
        localizacao: locTrim,
        poligonal: polyTrim,
        numero_selo: seloTrim,
        proprietario: newProprietario.trim(),
        tipo_servico: newTipoServico.trim() || "SERVIÇO EXTRA",
        servico: servicoTrim,
        quantidade: qtdParsed !== null ? String(qtdParsed) : newQuantidade.trim() || "0",
        total: totalParsed !== null ? String(totalParsed) : newTotal.trim() || "0",
        adicao: addParsed,
        supressao: 0,
        responsavel: respTrim,
      };

      const resolvedUnitForSave =
        createCalculationPreview.effectiveUnit !== null &&
        createCalculationPreview.effectiveUnit > 0
          ? Math.round(createCalculationPreview.effectiveUnit * 10000) / 10000
          : null;

      const created = onCreateServicoSelo
        ? await onCreateServicoSelo({
            ...servicePayload,
            ...(resolvedUnitForSave !== null ? { precoUnitario: resolvedUnitForSave } : {}),
            allowDuplicate: allowPossibleDuplicate,
          })
        : await createServicoSeloRow(servicePayload, gasUrl);

      setLocalizacaoQuery(locTrim);
      setPoligonal(polyTrim);
      setSelo(seloTrim);
      setResults((prev) => [created, ...prev]);
      setHasSearched(true);
      setShowCreateModal(false);
      setCreateDuplicatePrompt(null);
      await loadReportItems();
      setSuccessNotice(
        onCreateServicoSelo
          ? `Serviço incluído no selo ${seloTrim}${isOnline ? ", sincronizado no Supabase e espelhado na planilha" : " na fila offline para envio automático"}.`
          : `Serviço incluído na linha ${created.rowNumber} da planilha.`,
      );
      window.setTimeout(() => setSuccessNotice(null), 6000);
    } catch (err) {
      setCreateError(
        err instanceof Error ? err.message : "Não foi possível incluir o novo serviço.",
      );
    } finally {
      setCreatingService(false);
    }
  };

  const handleSaveRowUpdate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeItem) return;
    setModalError(null);

    const respTrim = responsavel.trim();
    if (!respTrim) {
      setModalError("Informe quem está fazendo a alteração para gravar o log na planilha.");
      return;
    }

    const addNum = parseDecimalInput(adicaoInput);
    const supNum = parseDecimalInput(supressaoInput);

    if (Number.isNaN(addNum) || Number.isNaN(supNum)) {
      setModalError("Informe valores numéricos válidos (ex.: 10 ou 2,50).");
      return;
    }

    if (editMode === "somar") {
      if ((addNum === null || addNum === 0) && (supNum === null || supNum === 0)) {
        setModalError("Informe um valor para somar na adição ou na supressão.");
        return;
      }
    } else if (addNum === null && supNum === null) {
      setModalError("Preencha ao menos um valor para definir adição ou supressão.");
      return;
    }

    setSavingRow(true);
    try {
      const updatePayload = {
        modo: editMode,
        ...(editMode === "somar"
          ? {
              adicaoDelta: addNum ?? 0,
              supressaoDelta: supNum ?? 0,
            }
          : {
              adicaoValor: addNum,
              supressaoValor: supNum,
            }),
        responsavel: respTrim,
      };

      const updated =
        onUpdateServicoSelo && activeItem.id
          ? await onUpdateServicoSelo(activeItem, updatePayload)
          : await updateServicoSeloRow(activeItem.rowNumber, updatePayload, gasUrl);

      setResults((prev) =>
        prev.map((row) =>
          (row.id && updated.id ? row.id === updated.id : row.rowNumber === updated.rowNumber)
            ? updated
            : row,
        ),
      );
      await loadReportItems();
      setActiveItem(null);
      setSuccessNotice(
        onUpdateServicoSelo && activeItem.id
          ? `Lançamento salvo localmente${isOnline ? ", sincronizado no Supabase e espelhado no Google Sheets" : " na fila offline"} com log.`
          : `Linha ${updated.rowNumber} atualizada. Fórmulas da planilha recalculadas e log gravado.`,
      );
      window.setTimeout(() => setSuccessNotice(null), 5000);
    } catch (err) {
      setModalError(
        err instanceof Error
          ? err.message
          : "Não foi possível gravar adição/supressão.",
      );
    } finally {
      setSavingRow(false);
    }
  };

  const previewAdd = useMemo(() => {
    if (!activeItem) return null;
    const parsed = parseDecimalInput(adicaoInput);
    if (parsed === null || Number.isNaN(parsed)) return null;
    return editMode === "somar"
      ? Math.round(((activeItem.adicao ?? 0) + parsed) * 100) / 100
      : parsed;
  }, [activeItem, adicaoInput, editMode]);

  const previewSup = useMemo(() => {
    if (!activeItem) return null;
    const parsed = parseDecimalInput(supressaoInput);
    if (parsed === null || Number.isNaN(parsed)) return null;
    return editMode === "somar"
      ? Math.round(((activeItem.supressao ?? 0) + parsed) * 100) / 100
      : parsed;
  }, [activeItem, supressaoInput, editMode]);

  const filteredReportItems = useMemo(() => {
    const q = normalizeArea(reportSearch);
    return reportItems.filter((item) => {
      const addVal = Number(item.adicao ?? 0);
      const supVal = Number(item.supressao ?? 0);
      if (reportTypeFilter === "adicao" && addVal <= 0) return false;
      if (reportTypeFilter === "supressao" && supVal <= 0) return false;
      if (!q) return true;
      const hay = normalizeArea(
        [
          item.localizacaoTratada || "",
          item.poligonalTratada || "",
          item.seloConcatenado || "",
          item.proprietario || "",
          item.colM.valorFormatado || "",
          item.colO.valorFormatado || "",
          item.logRegistro || "",
        ].join(" "),
      );
      return hay.includes(q);
    });
  }, [reportItems, reportSearch, reportTypeFilter]);

  const filteredReportGroups = useMemo(
    () =>
      groupServicosComAlteracao(filteredReportItems, {
        areas,
        selosReferencia: selosCruzadosAba.length > 0 ? selosCruzadosAba : selosBase,
      }),
    [filteredReportItems, areas, selosCruzadosAba, selosBase],
  );

  const reportTotals = useMemo(() => {
    let somaAdicao = 0;
    let somaSupressao = 0;
    for (const g of filteredReportGroups) {
      somaAdicao += g.totalAdicao;
      somaSupressao += g.totalSupressao;
    }
    return {
      selos: filteredReportGroups.length,
      servicos: filteredReportItems.length,
      adicao: Math.round(somaAdicao * 100) / 100,
      supressao: Math.round(somaSupressao * 100) / 100,
    };
  }, [filteredReportGroups, filteredReportItems.length]);

  return (
    <div className="space-y-4">
      {/* Navegação interna: Pesquisa/Lançamentos e Relatório */}
      <div className="grid grid-cols-2 gap-1.5 p-1 rounded-2xl bg-slate-200/70">
        <button
          type="button"
          onClick={() => setViewTab("pesquisa")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
            viewTab === "pesquisa"
              ? "bg-white text-[#5b21b6] shadow-sm"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <Search className="w-4 h-4 text-[#5b21b6]" />
          <span>Pesquisa e Lançamentos</span>
        </button>

        <button
          type="button"
          onClick={() => setViewTab("relatorio")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
            viewTab === "relatorio"
              ? "bg-white text-[#5b21b6] shadow-sm"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <FileBarChart2 className="w-4 h-4 text-[#5b21b6]" />
          <span>Relatório Adição / Supressão</span>
          {reportItems.length > 0 && (
            <span className="font-mono-tabular text-[11px] px-1.5 py-0.5 rounded-md bg-violet-100 text-[#5b21b6]">
              {reportItems.length}
            </span>
          )}
        </button>
      </div>
      {/* Identificação do responsável para registro automático do Log */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
        <div className="flex flex-col sm:flex-row sm:items-center gap-3 justify-between">
          <div className="flex items-start gap-2.5">
            <span className="w-9 h-9 rounded-xl bg-violet-50 text-[#5b21b6] flex items-center justify-center shrink-0 mt-0.5">
              <UserCheck className="w-4 h-4" />
            </span>
            <div>
              <h2 className="text-sm font-bold text-slate-900">
                Responsável pelo lançamento (Log)
              </h2>
              <p className="text-xs text-slate-500">
                Gravado automaticamente com data e hora ao lançar adição ou supressão.
              </p>
            </div>
          </div>

          <input
            type="text"
            value={responsavel}
            onChange={(e) => setResponsavel(e.target.value)}
            placeholder="Seu nome ou matrícula..."
            className="w-full sm:w-64 min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-sm font-medium text-slate-900"
          />
        </div>
      </section>

      {viewTab === "pesquisa" && (
        <>
          {/* Modo de pesquisa cruzando aba Selos com aba serviços selos */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2.5">
              <div>
                <h1 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
                  <FileSpreadsheet className="w-5 h-5 text-[#5b21b6] shrink-0" />
                  <span>Pesquisa — Serviços Selos</span>
                </h1>
                <p className="text-[11px] font-medium text-slate-500 mt-0.5 pl-7">
                  {isDesktop
                    ? "Visualização PC · Orçamento, valores e quantidades"
                    : "Visualização Celular · Somente quantidades (sem valores)"}
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={openCreateModal}
                  className="min-h-[40px] px-3.5 py-2 rounded-xl bg-violet-50 hover:bg-violet-100 text-[#5b21b6] border border-violet-200 text-xs font-bold flex items-center gap-1.5 transition-colors"
                >
                  <Plus className="w-4 h-4" />
                  <span>Incluir novo serviço</span>
                </button>
                {onOpenAppsScriptInSync && (
                  <button
                    type="button"
                    onClick={onOpenAppsScriptInSync}
                    className="text-[11px] font-semibold text-slate-500 hover:text-slate-800 underline shrink-0 py-1"
                  >
                    Configurar no Sync
                  </button>
                )}
              </div>
            </div>

        <form onSubmit={(e) => void handleSearch(e)} className="space-y-3.5">
          {/* Localização com sugestões progressivas */}
          <div ref={locBoxRef} className="relative">
            <label
              htmlFor="ss-localizacao"
              className="block text-xs font-semibold text-slate-700 mb-1"
            >
              Localização (aba Selos ↔ Coluna G após &quot;-&quot;)
            </label>
            <div className="relative">
              <MapPin className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                id="ss-localizacao"
                type="text"
                value={localizacaoQuery}
                onFocus={() => setShowLocSuggestions(true)}
                onChange={(e) => {
                  setLocalizacaoQuery(e.target.value);
                  setShowLocSuggestions(true);
                }}
                placeholder="Digite o bairro, obra ou localização..."
                autoComplete="off"
                className="w-full min-h-[48px] pl-10 pr-10 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
              />
              {localizacaoQuery && (
                <button
                  type="button"
                  onClick={() => {
                    setLocalizacaoQuery("");
                    setPoligonal("");
                    setSelo("");
                    setShowLocSuggestions(true);
                  }}
                  aria-label="Limpar localização"
                  className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              )}
            </div>

            {showLocSuggestions && areaSuggestions.length > 0 && (
              <div className="absolute z-20 left-0 right-0 mt-1.5 bg-white border border-slate-200 rounded-xl shadow-lg max-h-60 overflow-y-auto divide-y divide-slate-100">
                {areaSuggestions.map((area) => {
                  const compTheme = getConstrutoraTheme(area.construtora);
                  const lotLabel = formatChecklistLot(area.rnl2_coluna_a);
                  return (
                    <button
                      key={area.id}
                      type="button"
                      onClick={() => {
                        setLocalizacaoQuery(area.nome);
                        setShowLocSuggestions(false);
                      }}
                      className="w-full text-left px-3.5 py-3 min-h-[44px] hover:bg-slate-50 active:bg-slate-100 flex items-center justify-between gap-2"
                    >
                      <span className="text-sm font-medium text-slate-900 truncate">
                        {area.nome}
                      </span>
                      <span className="flex items-center gap-1.5 shrink-0">
                        <span
                          className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                        >
                          <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                          <span>{area.construtora}</span>
                        </span>
                        {lotLabel ? (
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                          >
                            {lotLabel}
                          </span>
                        ) : null}
                      </span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          {/* Poligonal + Selo */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label
                htmlFor="ss-poligonal"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Poligonal (aba Selos ↔ Coluna G antes de &quot;-&quot;)
              </label>
              <input
                id="ss-poligonal"
                type="text"
                value={poligonal}
                onChange={(e) => setPoligonal(e.target.value)}
                placeholder="Ex.: 1, Pol 1, Poligonal 2..."
                className="w-full min-h-[48px] px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
              />
              {availablePoligonais.length > 0 && (
                <div className="flex flex-wrap gap-1.5 mt-2">
                  {availablePoligonais.map((poly) => {
                    const active = normalizeText(poligonal) === normalizeText(poly);
                    return (
                      <button
                        key={poly}
                        type="button"
                        onClick={() => setPoligonal(active ? "" : poly)}
                        className={`min-h-[34px] px-2.5 py-1 rounded-lg text-xs font-semibold border transition-colors ${
                          active
                            ? "bg-[#5b21b6] text-white border-[#5b21b6]"
                            : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                        }`}
                      >
                        {poly}
                      </button>
                    );
                  })}
                </div>
              )}
            </div>

            <div>
              <label
                htmlFor="ss-selo"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Selo (aba Selos ↔ Colunas I + J concatenadas)
              </label>
              <div className="relative">
                <Tag className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  id="ss-selo"
                  type="text"
                  value={selo}
                  onChange={(e) => setSelo(e.target.value)}
                  placeholder="Ex.: A1, 104, SEL-012..."
                  className="w-full min-h-[48px] pl-10 pr-3.5 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                />
              </div>
              {quickSelos.length > 0 && (
                <div className="flex flex-wrap gap-1.5 mt-2">
                  {quickSelos.map((s) => {
                    const polyStr = String(s.poligonal ?? "").trim();
                    const seloStr = String(s.numero_selo ?? "").trim();
                    const currentPolyStr = String(poligonal ?? "").trim();
                    const active =
                      normalizeSeal(selo) === normalizeSeal(seloStr) &&
                      (!currentPolyStr || normalizeText(currentPolyStr) === normalizeText(polyStr));
                    return (
                      <button
                        key={s.id}
                        type="button"
                        onClick={() => {
                          setSelo(active ? "" : seloStr);
                          if (!currentPolyStr && polyStr) {
                            setPoligonal(polyStr);
                          }
                        }}
                        className={`min-h-[34px] px-2.5 py-1 rounded-lg text-xs font-semibold border transition-colors flex items-center gap-1 ${
                          active
                            ? "bg-[#5b21b6] text-white border-[#5b21b6]"
                            : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                        }`}
                      >
                        <span>
                          {seloStr}
                          {!currentPolyStr && polyStr ? ` · ${polyStr}` : ""}
                        </span>
                        <span
                          className={`text-[10px] ${
                            active
                              ? "text-white/80"
                              : s.status === "finalizado"
                                ? "text-emerald-700"
                                : "text-amber-700"
                          }`}
                        >
                          {s.status === "finalizado" ? "Fin." : "And."}
                        </span>
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
          </div>

          <button
            type="submit"
            disabled={searching}
            className="w-full min-h-[48px] px-4 py-3 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-70 text-white text-sm font-semibold flex items-center justify-center gap-2 transition-colors"
          >
            <Search className={`w-4 h-4 ${searching ? "animate-pulse" : ""}`} />
            <span>
              {searching ? "Cruzando dados da planilha..." : "Pesquisar e cruzar dados"}
            </span>
          </button>
        </form>

        {searchError && (
          <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-900">
            {searchError}
          </div>
        )}

        {successNotice && (
          <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2.5 text-xs text-emerald-900 font-medium flex items-center gap-2">
            <Check className="w-4 h-4 text-emerald-700 shrink-0" />
            <span>{successNotice}</span>
          </div>
        )}
      </section>

      {/* Resumo do cruzamento com aba Selos + Indicador de Orçamento + Composição por Tipo de Serviço */}
      {hasSearched && (
        <section className="space-y-3">
          {selosCruzadosAba.length > 0 && (
            <div className="bg-emerald-50/70 border border-emerald-200 rounded-2xl p-3.5 space-y-2">
              <div className="flex items-center gap-2 text-xs font-bold text-emerald-900">
                <GitCompareArrows className="w-4 h-4 text-emerald-700 shrink-0" />
                <span>
                  Aba Selos: {selosCruzadosAba.length}{" "}
                  {selosCruzadosAba.length === 1 ? "selo correspondente" : "selos correspondentes"}
                </span>
              </div>
              <div className="flex flex-wrap gap-1.5">
                {selosCruzadosAba.slice(0, 12).map((s) => {
                  const safePdf = sanitizeExternalUrl(s.laudo_pdf_url);
                  return (
                    <span
                      key={s.id}
                      className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white border border-emerald-200 text-[11px] font-semibold text-slate-800"
                    >
                      <span>Selo {s.numero_selo}</span>
                      <span className="text-slate-400">·</span>
                      <span className="text-slate-600">{s.poligonal}</span>
                      <span className="text-slate-400">·</span>
                      <span
                        className={
                          s.status === "finalizado" ? "text-emerald-700" : "text-amber-700"
                        }
                      >
                        {s.status === "finalizado" ? "Finalizado" : "Em andamento"}
                      </span>
                      {safePdf && (
                        <>
                          <span className="text-slate-300">·</span>
                          <a
                            href={safePdf}
                            target="_blank"
                            rel="noopener noreferrer"
                            title={`Abrir PDF do Selo ${s.numero_selo}`}
                            className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-red-50 hover:bg-red-100 border border-red-200 text-red-700 font-bold transition-colors"
                          >
                            <FileText className="w-3 h-3 shrink-0" />
                            <span>PDF</span>
                          </a>
                        </>
                      )}
                    </span>
                  );
                })}
              </div>
            </div>
          )}

          {/* Indicador padrão de teto orçamentário por selo (somente visualização PC) — Box Valor Original vs Valor com Adição/Supressão */}
          {isDesktop && orcamentoPorSelo.length === 1 && (() => {
            const orc = orcamentoPorSelo[0];
            if (!orc.hasValorFinal && orc.valorOriginalTotal <= 0 && orc.valorFinalCalculadoTotal <= 0) {
              return (
                <div className="rounded-2xl border border-slate-200 bg-slate-50 p-4 space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2.5">
                      <span className="w-9 h-9 rounded-xl bg-slate-200 text-slate-700 flex items-center justify-center shrink-0">
                        <Calculator className="w-4 h-4" />
                      </span>
                      <div>
                        <p className="text-xs font-bold text-slate-800">
                          Orçamento do Selo {orc.numeroSelo} · Teto {formatCurrencyBRL(orc.teto)}
                        </p>
                        <p className="text-[11px] text-slate-600">
                          Coluna W (Valor final) ainda não sincronizada para os itens deste selo.
                        </p>
                      </div>
                    </div>
                  </div>
                </div>
              );
            }

            const barPct = Math.min(100, Math.max(0, orc.percentualCalculado));
            const colWDiffers =
              orc.hasValorFinal && Math.abs(orc.valorColWTotal - orc.valorFinalCalculadoTotal) >= 0.05;
            const origemAudit = auditSeloOrigemAndDuplicates(orc);
            const hasMixedOrigins =
              origemAudit.planilhaCount > 0 && origemAudit.excelCount > 0;
            const hasDuplicatesOrMixed =
              hasMixedOrigins ||
              origemAudit.duplicateExtraCount > 0 ||
              orc.duplicatasIgnoradas > 0;
            return (
              <div
                className={`rounded-2xl border-2 p-4 shadow-sm space-y-3.5 ${
                  orc.isAcimaCalculado
                    ? "border-red-300 bg-red-50/90"
                    : "border-emerald-300 bg-emerald-50/85"
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2.5">
                  <div className="flex items-center gap-3">
                    <span
                      className={`w-10 h-10 rounded-xl text-white flex items-center justify-center shrink-0 ${
                        orc.isAcimaCalculado ? "bg-red-600" : "bg-emerald-600"
                      }`}
                    >
                      {orc.isAcimaCalculado ? (
                        <AlertTriangle className="w-5 h-5" />
                      ) : (
                        <ShieldCheck className="w-5 h-5" />
                      )}
                    </span>
                    <div>
                      <div className="flex items-center gap-2 flex-wrap">
                        <h3
                          className={`text-base font-extrabold ${
                            orc.isAcimaCalculado ? "text-red-950" : "text-emerald-950"
                          }`}
                        >
                          {orc.isAcimaCalculado ? "Acima do orçado" : "Conforme"}
                        </h3>
                        <span
                          className={`text-[11px] font-bold px-2 py-0.5 rounded-md text-white uppercase tracking-wide ${
                            orc.isAcimaCalculado ? "bg-red-600" : "bg-emerald-600"
                          }`}
                        >
                          {orc.isAcimaCalculado
                            ? `Estouro no selo ${orc.numeroSelo}`
                            : `Dentro do orçamento · Selo ${orc.numeroSelo}`}
                        </span>
                      </div>
                      <p
                        className={`text-xs mt-0.5 ${
                          orc.isAcimaCalculado ? "text-red-800" : "text-emerald-800"
                        }`}
                      >
                        Comparativo entre o <strong>Orçamento Inicial (Excel / Planilha)</strong> e o{" "}
                        <strong>Valor Atualizado c/ Adição/Supressão</strong> (teto de{" "}
                        {formatCurrencyBRL(orc.teto)}).
                      </p>
                    </div>
                  </div>
                  <span
                    className={`text-xs font-extrabold font-mono-tabular bg-white/85 border rounded-lg px-2.5 py-1 ${
                      orc.isAcimaCalculado
                        ? "text-red-900 border-red-200"
                        : "text-emerald-900 border-emerald-200"
                    }`}
                  >
                    {orc.percentualCalculado.toFixed(1).replace(".", ",")}% do teto
                  </span>
                </div>

                <div
                  className={`h-2.5 w-full rounded-full overflow-hidden ${
                    orc.isAcimaCalculado ? "bg-red-200/80" : "bg-emerald-200/75"
                  }`}
                >
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${
                      orc.isAcimaCalculado ? "bg-red-600" : "bg-emerald-600"
                    }`}
                    style={{ width: `${barPct}%` }}
                  />
                </div>

                {/* BOX DUPLO: 1. Orçamento Inicial (Excel / Planilha) | 2. Valor Atualizado c/ Adição e Supressão */}
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
                  <div className="rounded-xl bg-white border border-slate-200 p-3.5 space-y-2 shadow-xs">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold uppercase tracking-wide text-slate-600">
                        Box 1 · Orçamento Inicial (Excel / Planilha)
                      </span>
                      <span
                        className={`text-[11px] font-bold px-2 py-0.5 rounded-md font-mono-tabular ${
                          orc.isAcimaOriginal
                            ? "bg-red-50 text-red-700 border border-red-200"
                            : "bg-slate-100 text-slate-700 border border-slate-200"
                        }`}
                      >
                        {orc.percentualOriginal.toFixed(1).replace(".", ",")}% do teto
                      </span>
                    </div>
                    <div className="text-xl font-extrabold text-slate-900 font-mono-tabular">
                      {formatCurrencyBRL(orc.valorOriginalTotal)}
                    </div>
                    <div className="pt-1.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
                      <span>
                        {orc.qtdItensOriginais}{" "}
                        {orc.qtdItensOriginais === 1 ? "item original" : "itens originais"}
                      </span>
                      <span className="font-mono-tabular font-semibold">
                        {orc.isAcimaOriginal
                          ? `Excedia +${formatCurrencyBRL(orc.diferencaOriginal)}`
                          : `Saldo original ${formatCurrencyBRL(Math.max(0, orc.teto - orc.valorOriginalTotal))}`}
                      </span>
                    </div>
                  </div>

                  <div
                    className={`rounded-xl bg-white border p-3.5 space-y-2 shadow-xs ${
                      orc.isAcimaCalculado ? "border-red-300" : "border-emerald-300"
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span
                        className={`text-[11px] font-bold uppercase tracking-wide ${
                          orc.isAcimaCalculado ? "text-red-700" : "text-emerald-800"
                        }`}
                      >
                        Box 2 · Valor Atualizado (c/ Adição e Supressão)
                      </span>
                      <span
                        className={`text-[11px] font-bold px-2 py-0.5 rounded-md font-mono-tabular ${
                          orc.qtdItensAlterados === 0
                            ? "bg-slate-100 text-slate-700 border border-slate-200"
                            : orc.isAcimaCalculado
                              ? "bg-red-100 text-red-800 border border-red-200"
                              : "bg-emerald-100 text-emerald-800 border border-emerald-200"
                        }`}
                      >
                        {orc.qtdItensAlterados === 0
                          ? "Igual ao Box 1"
                          : `${orc.impactoLiquidoTotal >= 0 ? "+" : "-"}${formatCurrencyBRL(Math.abs(orc.impactoLiquidoTotal))} líq.`}
                      </span>
                    </div>
                    <div
                      className={`text-xl font-extrabold font-mono-tabular ${
                        orc.isAcimaCalculado ? "text-red-950" : "text-emerald-950"
                      }`}
                    >
                      {formatCurrencyBRL(orc.valorFinalCalculadoTotal)}
                    </div>
                    <div className="pt-1.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-[11px] font-mono-tabular">
                      <span className="text-emerald-700 font-semibold">
                        + Adições: {formatCurrencyBRL(orc.valorAdicoesTotal)}
                      </span>
                      <span className="text-amber-700 font-semibold">
                        - Supressões: {formatCurrencyBRL(orc.valorSupressoesTotal)}
                      </span>
                    </div>
                    {colWDiffers && (
                      <div className="text-[10px] text-amber-700 font-medium">
                        Planilha (Col. W): {formatCurrencyBRL(orc.valorColWTotal)} (aguardando recálculo)
                      </div>
                    )}
                  </div>
                </div>

                {hasDuplicatesOrMixed && (
                  <div
                    className={`rounded-xl border px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs ${
                      origemAudit.exactDuplicateExtraCount > 0
                        ? "bg-amber-50 border-amber-300 text-amber-950"
                        : "bg-sky-50 border-sky-200 text-sky-950"
                    }`}
                  >
                    <div className="space-y-0.5 min-w-0">
                      <p className="font-bold">
                        {orc.duplicatasIgnoradas > 0
                          ? `Composição consolidada — ${orc.duplicatasIgnoradas} linha(s) duplicada(s) ignorada(s) no cálculo (${orc.itens.length} linhas consideradas):`
                          : `Verificação de origem (${orc.itens.length} linhas de serviço consideradas neste selo):`}
                      </p>
                      <p className="text-[11px] font-mono-tabular">
                        {orc.duplicatasIgnoradas > 0 && (
                          <span>
                            Valor que seria somado em duplicidade:{" "}
                            {formatCurrencyBRL(orc.valorDuplicadoIgnorado)}
                          </span>
                        )}
                        {orc.duplicatasIgnoradas > 0 &&
                          (origemAudit.planilhaCount > 0 || origemAudit.excelCount > 0) &&
                          " · "}
                        {origemAudit.planilhaCount > 0 && (
                          <span>
                            Planilha Google: {origemAudit.planilhaCount} linhas · soma original{" "}
                            {formatCurrencyBRL(origemAudit.planilhaValorOriginal)}
                          </span>
                        )}
                        {origemAudit.planilhaCount > 0 && origemAudit.excelCount > 0 && " · "}
                        {origemAudit.excelCount > 0 && (
                          <span>
                            Importado do Excel: {origemAudit.excelCount} linhas · soma original{" "}
                            {formatCurrencyBRL(origemAudit.excelValorOriginal)}
                          </span>
                        )}
                        {origemAudit.duplicateExtraCount > 0 && (
                          <span>
                            {" "}
                            · {origemAudit.duplicateExtraCount}{" "}
                            {origemAudit.duplicateExtraCount === 1
                              ? "linha com mesmo serviço e quantidade em outra origem"
                              : "linhas com mesmo serviço e quantidade em outra origem"}
                          </span>
                        )}
                      </p>
                      <p className="text-[11px]">
                        {orc.duplicatasIgnoradas > 0
                          ? "Cada linha-base idêntica no mesmo selo é contada uma vez. Adições e supressões das cópias são consolidadas; alterações diferentes não são descartadas."
                          : origemAudit.exactDuplicateExtraCount > 0
                          ? `${origemAudit.exactDuplicateExtraCount} linha(s) de origens diferentes são iguais em tipo, descrição, quantidade e valores. É apenas um candidato a duplicidade: confira a OS antes de corrigir. Valor dessas linhas: ${formatCurrencyBRL(origemAudit.exactDuplicateFinalValue)}.`
                          : origemAudit.duplicateExtraCount > 0
                            ? "Descrição repetida sozinha não indica duplicidade. O alerta considera também tipo, quantidade e origem; não exclua serviços sem conferir a OS."
                            : "Este selo reúne itens de mais de uma origem. É apenas um resumo de procedência, não um erro."}
                      </p>
                      {origemAudit.exactDuplicateGroups.length > 0 && (
                        <ul className="max-h-28 overflow-y-auto space-y-0.5 text-[10px]">
                          {origemAudit.exactDuplicateGroups.map((group) => (
                            <li key={group.key}>
                              {group.tipo && `${group.tipo} · `}
                              {group.descricao} · {group.count} linhas · possível excesso{" "}
                              {formatCurrencyBRL(group.valorFinalDuplicado)}
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                    {groupedResults.length > 0 && (
                      <button
                        type="button"
                        onClick={openSeloOrder}
                        className="min-h-[38px] px-3 py-1.5 rounded-lg bg-amber-900/10 hover:bg-amber-900/20 text-amber-950 border border-amber-400/70 text-[11px] font-bold shrink-0 transition-colors"
                      >
                        Abrir OS do selo
                      </button>
                    )}
                  </div>
                )}

                {/* Resumo simples dos serviços aditivados / suprimidos neste selo */}
                {orc.itensAlterados.length > 0 && (
                  <div className="rounded-xl bg-white border border-slate-200 p-3 space-y-2 shadow-xs">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold uppercase tracking-wide text-slate-700">
                        Serviços aditivados / suprimidos ({orc.itensAlterados.length})
                      </span>
                      <span className="text-[11px] font-semibold font-mono-tabular text-slate-500">
                        {orc.impactoLiquidoTotal >= 0 ? "+" : "-"}
                        {formatCurrencyBRL(Math.abs(orc.impactoLiquidoTotal))}
                      </span>
                    </div>
                    <div className="overflow-x-auto app-scrollbar">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead>
                          <tr className="border-b border-slate-200 text-[10px] font-bold uppercase text-slate-500">
                            <th className="py-1.5 pr-3">Serviço</th>
                            <th className="py-1.5 px-2 text-right">Quant.</th>
                            <th className="py-1.5 px-2 text-right">Unit.</th>
                            <th className="py-1.5 pl-2 text-right">Valor</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {orc.itensAlterados.map(({ item, fin }) => {
                            const desc =
                              item.colO?.valorFormatado ||
                              item.colM?.valorFormatado ||
                              "Serviço sem descrição";
                            const unitStr =
                              fin.unitPrice !== null && fin.unitPrice > 0
                                ? formatCurrencyBRL(fin.unitPrice)
                                : "—";
                            const unLabel = fin.unidadeLabel ? ` ${fin.unidadeLabel}` : "";
                            const qtyParts: string[] = [];
                            if (fin.adicao > 0) {
                              qtyParts.push(`+${formatNumInputDisplay(fin.adicao)}${unLabel}`);
                            }
                            if (fin.supressao > 0) {
                              qtyParts.push(`-${formatNumInputDisplay(fin.supressao)}${unLabel}`);
                            }
                            const netVal = fin.impactoLiquido;
                            return (
                              <tr key={item.id || item.rowNumber}>
                                <td className="py-1.5 pr-3 font-medium text-slate-800 max-w-[320px]">
                                  <span className="block truncate" title={desc}>
                                    {desc}
                                  </span>
                                </td>
                                <td className="py-1.5 px-2 text-right font-mono-tabular whitespace-nowrap text-slate-700 font-semibold">
                                  {qtyParts.join(" / ")}
                                </td>
                                <td className="py-1.5 px-2 text-right font-mono-tabular whitespace-nowrap text-slate-600">
                                  {unitStr}
                                </td>
                                <td
                                  className={`py-1.5 pl-2 text-right font-mono-tabular whitespace-nowrap font-bold ${
                                    netVal > 0
                                      ? "text-emerald-700"
                                      : netVal < 0
                                        ? "text-amber-700"
                                        : "text-slate-700"
                                  }`}
                                >
                                  {netVal > 0
                                    ? `+${formatCurrencyBRL(netVal)}`
                                    : netVal < 0
                                      ? `-${formatCurrencyBRL(Math.abs(netVal))}`
                                      : formatCurrencyBRL(0)}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  <div className="rounded-xl bg-white/90 border border-slate-200 px-3.5 py-2.5">
                    <span className="text-[11px] font-semibold text-slate-500 block">
                      Teto do selo
                    </span>
                    <span className="text-sm font-bold text-slate-900 font-mono-tabular">
                      {formatCurrencyBRL(orc.teto)}
                    </span>
                  </div>
                  <div
                    className={`rounded-xl px-3.5 py-2.5 border ${
                      orc.isAcimaCalculado
                        ? "bg-red-100/80 border-red-300"
                        : "bg-emerald-100/75 border-emerald-300"
                    }`}
                  >
                    <span
                      className={`text-[11px] font-semibold flex items-center gap-1 ${
                        orc.isAcimaCalculado ? "text-red-800" : "text-emerald-800"
                      }`}
                    >
                      {orc.isAcimaCalculado && <TrendingUp className="w-3.5 h-3.5" />}
                      <span>{orc.isAcimaCalculado ? "Excedente" : "Saldo disponível"}</span>
                    </span>
                    <span
                      className={`text-sm font-extrabold font-mono-tabular ${
                        orc.isAcimaCalculado ? "text-red-800" : "text-emerald-800"
                      }`}
                    >
                      {orc.isAcimaCalculado
                        ? `+${formatCurrencyBRL(orc.diferencaCalculada)}`
                        : formatCurrencyBRL(Math.max(0, orc.teto - orc.valorFinalCalculadoTotal))}
                    </span>
                  </div>
                </div>
              </div>
            );
          })()}

          {isDesktop && orcamentoPorSelo.length > 1 && (
            <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-sm space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <h3 className="text-xs font-bold uppercase tracking-wide text-slate-600">
                  Orçamento por selo — Original vs Calculado (Teto {formatCurrencyBRL(budgetCeiling)})
                </h3>
                <div className="flex items-center gap-2 text-xs font-bold">
                  <span className="px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800">
                    {orcamentoPorSelo.filter((o) => !o.isAcimaCalculado).length} Conforme
                  </span>
                  <span className="px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800">
                    {orcamentoPorSelo.filter((o) => o.isAcimaCalculado).length} Acima do orçado
                  </span>
                </div>
              </div>
              <div className="divide-y divide-slate-100">
                {orcamentoPorSelo.map((orc) => (
                  <div
                    key={orc.key}
                    className="py-2.5 first:pt-0 last:pb-0 flex flex-wrap items-center justify-between gap-2 text-xs"
                  >
                    <div className="min-w-0">
                      <span className="font-bold text-slate-900">Selo {orc.numeroSelo}</span>
                      {orc.poligonal && (
                        <span className="text-slate-500"> · Pol. {orc.poligonal}</span>
                      )}
                      {orc.proprietario && (
                        <span className="text-slate-500"> · {orc.proprietario}</span>
                      )}
                    </div>
                    <div className="flex flex-wrap items-center gap-3 shrink-0 font-mono-tabular">
                      <span className="text-slate-600">
                        Orig: <strong className="text-slate-800">{formatCurrencyBRL(orc.valorOriginalTotal)}</strong>
                      </span>
                      <span className="text-slate-600">
                        Calc: <strong className="text-slate-900">{formatCurrencyBRL(orc.valorFinalCalculadoTotal)}</strong>
                      </span>
                      <span
                        className={`px-2 py-0.5 rounded-md text-[11px] font-bold ${
                          orc.isAcimaCalculado
                            ? "bg-red-100 text-red-800 border border-red-200"
                            : "bg-emerald-100 text-emerald-800 border border-emerald-200"
                        }`}
                      >
                        {orc.isAcimaCalculado ? "Acima do orçado" : "Conforme"}
                      </span>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Totais de ajuste (visualização Celular — apenas Adição e Supressão) */}
          {!isDesktop && compositionItems.length > 0 && (
            <div className="grid grid-cols-2 gap-2">
              <div className="rounded-xl bg-white border border-emerald-200 px-3 py-2.5 shadow-xs">
                <span className="text-[11px] font-semibold text-emerald-700 block">
                  Adição
                </span>
                <span className="text-sm font-extrabold text-emerald-800 font-mono-tabular">
                  +
                  {formatNumInputDisplay(
                    groupedResults.reduce((acc, g) => acc + g.totalAdicao, 0),
                  )}
                </span>
              </div>
              <div className="rounded-xl bg-white border border-amber-200 px-3 py-2.5 shadow-xs">
                <span className="text-[11px] font-semibold text-amber-700 block">
                  Supressão
                </span>
                <span className="text-sm font-extrabold text-amber-800 font-mono-tabular">
                  -
                  {formatNumInputDisplay(
                    groupedResults.reduce((acc, g) => acc + g.totalSupressao, 0),
                  )}
                </span>
              </div>
            </div>
          )}

          {compositionItems.length > 0 && (
            <div className="bg-white border border-slate-200 rounded-2xl p-3.5 shadow-sm flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <span className="w-9 h-9 rounded-xl bg-violet-50 text-[#5b21b6] flex items-center justify-center shrink-0">
                  <User className="w-4 h-4" />
                </span>
                <div className="min-w-0">
                  <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500 block">
                    {proprietariosResumo.length > 1 ? "Proprietários" : "Proprietário"}
                  </span>
                  <h2 className="text-sm sm:text-base font-bold text-slate-900 break-words">
                    {proprietariosResumo.length > 0
                      ? proprietariosResumo.join(" · ")
                      : "Não informado na aba serviços selos"}
                  </h2>
                </div>
              </div>
              {detectedCols?.proprietarioCol && (
                <span className="text-[10px] font-bold text-[#5b21b6] bg-violet-50 border border-violet-200 rounded px-2 py-0.5 font-mono-tabular shrink-0">
                  Col {detectedCols.proprietarioCol}
                </span>
              )}
            </div>
          )}

          <div
            id="servicos-selo-os"
            className="flex flex-wrap items-center justify-between gap-2 px-1 scroll-mt-4"
          >
            <div>
              <h2 className="text-sm font-bold text-slate-800">
                {compositionItems.length === 0
                  ? `Nenhum item encontrado em "${sheetNameFound}"`
                  : totalEncontrados > compositionItems.length
                    ? `Exibindo ${compositionItems.length} de ${totalEncontrados} itens · ${groupedResults.length} grupos`
                    : `${compositionItems.length} ${
                        compositionItems.length === 1 ? "item encontrado" : "itens encontrados"
                      } · ${groupedResults.length} ${
                        groupedResults.length === 1 ? "grupo de serviço" : "grupos de serviço"
                      }`}
              </h2>
              {detectedCols && (
                <span className="text-[11px] text-slate-500 font-mono-tabular block mt-0.5">
                  Escrita: Adição {detectedCols.adicaoCol} · Supressão{" "}
                  {detectedCols.supressaoCol} · Data {detectedCols.dataCol} · Log{" "}
                  {detectedCols.logCol}
                  {isDesktop ? " · Valor final W" : ""}
                </span>
              )}
            </div>

            {groupedResults.length > 0 && (
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => void handleExportSearchPdf()}
                  disabled={exportingSearchPdf || orcamentoPorSelo.length === 0}
                  title="Exportar PDF da composição analítica e orçamento do selo"
                  className="min-h-[36px] px-3 py-1.5 rounded-lg bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-semibold inline-flex items-center gap-1.5 transition-colors"
                >
                  <FileText className="w-3.5 h-3.5" />
                  <span>{exportingSearchPdf ? "Gerando PDF..." : "Exportar PDF"}</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportSearchExcel()}
                  disabled={exportingSearchExcel || orcamentoPorSelo.length === 0}
                  title="Exportar Excel da composição analítica e orçamento do selo"
                  className="min-h-[36px] px-3 py-1.5 rounded-lg bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-semibold inline-flex items-center gap-1.5 transition-colors"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>{exportingSearchExcel ? "Gerando Excel..." : "Exportar Excel"}</span>
                </button>
                <button
                  type="button"
                  onClick={toggleAllGroups}
                  className="min-h-[36px] px-3 py-1.5 rounded-lg border border-violet-200 bg-violet-50/70 hover:bg-violet-100 text-[#5b21b6] text-xs font-semibold shrink-0 transition-colors"
                >
                  {allGroupsExpanded ? "Recolher grupos" : "Expandir todos"}
                </button>
              </div>
            )}
          </div>

          {compositionItems.length === 0 ? (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-3">
              <div className="space-y-1.5">
                <p className="text-sm font-semibold text-slate-800">
                  Nenhum serviço encontrado na planilha para este filtro
                </p>
                <p className="text-xs text-slate-500 leading-relaxed">
                  Se este serviço não consta inicialmente na planilha, você pode incluí-lo agora com adição inicial.
                </p>
              </div>
              <button
                type="button"
                onClick={openCreateModal}
                className="min-h-[44px] px-4 py-2 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] text-white text-xs font-bold inline-flex items-center gap-2 transition-colors"
              >
                <Plus className="w-4 h-4" />
                <span>Incluir serviço neste selo</span>
              </button>
            </div>
          ) : (
            <div className="space-y-3">
              {groupedResults.map((group) => {
                const isExpanded = Boolean(expandedTipos[group.tipoKey]);
                return (
                  <article
                    key={group.tipoKey}
                    className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden"
                  >
                    {/* Cabeçalho clicável do grupo de serviço (Coluna M) */}
                    <button
                      type="button"
                      aria-expanded={isExpanded}
                      onClick={() => toggleTipoGroup(group.tipoKey)}
                      className={`w-full text-left px-4 py-3.5 min-h-[60px] flex items-center justify-between gap-3 transition-colors ${
                        isExpanded
                          ? "bg-violet-50/70 border-b border-violet-200/80"
                          : "bg-white hover:bg-slate-50"
                      }`}
                    >
                      <div className="flex items-start gap-3 min-w-0">
                        <span
                          className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 mt-0.5 ${
                            isExpanded
                              ? "bg-[#5b21b6] text-white"
                              : "bg-violet-50 text-[#5b21b6] border border-violet-200"
                          }`}
                        >
                          <Layers className="w-4 h-4" />
                        </span>
                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
                              Tipo de serviço · Col M
                            </span>
                            {group.pendingCount > 0 && (
                              <span className="text-[10px] font-semibold text-amber-700">
                                · {group.pendingCount} na fila
                              </span>
                            )}
                          </div>
                          <h3 className="text-sm sm:text-base font-bold text-slate-900 break-words">
                            {group.tipoLabel}
                          </h3>
                          <p className="text-xs text-slate-500 mt-0.5">
                            {group.itens.length}{" "}
                            {group.itens.length === 1 ? "serviço na composição" : "serviços na composição"}
                            {group.totalAdicao > 0 && (
                              <span className="text-emerald-700 font-semibold font-mono-tabular">
                                {" "}· Adição +{formatNumInputDisplay(group.totalAdicao)}
                              </span>
                            )}
                            {group.totalSupressao > 0 && (
                              <span className="text-amber-700 font-semibold font-mono-tabular">
                                {" "}· Supressão -{formatNumInputDisplay(group.totalSupressao)}
                              </span>
                            )}
                          </p>
                        </div>
                      </div>

                      <div className="flex items-center gap-2.5 shrink-0">
                        <div className="text-right">
                          {isDesktop ? (
                            group.hasValorFinal && (
                              <span className="text-xs sm:text-sm font-extrabold text-slate-900 font-mono-tabular block">
                                {formatCurrencyBRL(group.totalValorFinal)}
                              </span>
                            )
                          ) : (
                            <span className="text-xs font-extrabold text-slate-900 font-mono-tabular block">
                              Qtd: {formatNumInputDisplay(group.totalQtdFinal)}
                            </span>
                          )}
                          <span className="text-[11px] font-semibold text-[#5b21b6] block">
                            {isExpanded ? "Ocultar" : "Composição analítica"}
                          </span>
                        </div>
                        {isExpanded ? (
                          <ChevronDown className="w-5 h-5 text-[#5b21b6]" />
                        ) : (
                          <ChevronRight className="w-5 h-5 text-slate-400" />
                        )}
                      </div>
                    </button>

                    {/* Composição analítica do grupo */}
                    {isExpanded && (
                      <div className="divide-y divide-slate-200 bg-slate-50/40">
                        <div className="px-4 py-2 bg-slate-100/80 flex flex-wrap items-center justify-between gap-2 text-[11px] font-bold uppercase tracking-wide text-slate-600">
                          <span>Composição analítica — {group.tipoLabel}</span>
                          {isDesktop ? (
                            group.hasValorFinal && (
                              <span className="font-mono-tabular text-slate-800">
                                Subtotal: {formatCurrencyBRL(group.totalValorFinal)}
                              </span>
                            )
                          ) : (
                            <span className="font-mono-tabular text-slate-800">
                              Qtd prev.: {formatNumInputDisplay(group.totalQtdPrevista)} · Qtd final:{" "}
                              {formatNumInputDisplay(group.totalQtdFinal)}
                            </span>
                          )}
                        </div>

                        {group.itens.map((item) => {
                          const fin = computeRowFinancialBreakdown(item, catalogoUnitPriceMap);
                          const valorFinalDisplay = isDesktop
                            ? formatCurrencyBRL(fin.valorFinalCalculado)
                            : "";
                          const qtdPrevNum = fin.qtdOriginal;
                          const qtdFinalItem = fin.qtdFinal;
                          const unitPriceDisplay =
                            isDesktop && fin.unitPrice !== null && fin.unitPrice > 0
                              ? formatCurrencyBRL(fin.unitPrice)
                              : "—";
                          const origemInfo = getServicoOrigemInfo(item);
                          const duplicateLineKey = buildServicoDuplicateLineKey(
                            item.colM?.valorFormatado || "",
                            item.colO?.valorFormatado || "",
                            fin.qtdOriginal,
                          );
                          const isDuplicateLine = duplicateLineKeysInResults.has(duplicateLineKey);
                          const ignoredDuplicateCount = duplicateCountByItem.get(item) || 0;
                          const isConfirmingDelete = Boolean(item.id && confirmDeleteItemId === item.id);
                          const isDeletingThis = Boolean(item.id && deletingItemId === item.id);

                          return (
                            <div key={item.id || item.rowNumber} className="p-4 space-y-3 bg-white">
                              {/* Status do cruzamento com a aba Selos e origem */}
                              <div className="flex flex-wrap items-center justify-between gap-2">
                                <div className="flex flex-wrap items-center gap-1.5">
                                  {item.cruzadoComSelos ? (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-[11px] font-semibold text-emerald-800">
                                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" />
                                      <span>
                                        Cruzado com aba Selos
                                        {item.seloAbaSelos?.status === "finalizado"
                                          ? " · Finalizado"
                                          : " · Em andamento"}
                                      </span>
                                    </span>
                                  ) : (
                                    <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 text-[11px] font-medium text-slate-600">
                                      Não cadastrado na aba Selos
                                    </span>
                                  )}
                                  <span
                                    className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-semibold ${
                                      origemInfo.kind === "planilha"
                                        ? "bg-sky-50 border-sky-200 text-sky-800"
                                        : origemInfo.kind === "excel"
                                          ? "bg-violet-50 border-violet-200 text-violet-800"
                                          : "bg-slate-100 border-slate-200 text-slate-700"
                                    }`}
                                  >
                                    {origemInfo.label}
                                  </span>
                                  {isDuplicateLine && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-50 border border-amber-300 text-[11px] font-bold text-amber-800">
                                      <AlertTriangle className="w-3 h-3" />
                                      <span>Mesmo serviço e quantidade em outra origem</span>
                                    </span>
                                  )}
                                  {ignoredDuplicateCount > 0 && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-100 border border-amber-300 text-[11px] font-bold text-amber-900">
                                      <Check className="w-3 h-3" />
                                      <span>
                                        {ignoredDuplicateCount} linha(s) idêntica(s) ignorada(s)
                                      </span>
                                    </span>
                                  )}
                                </div>

                                {item._conflict ? (
                                  <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-red-700">
                                    <AlertTriangle className="w-3.5 h-3.5" />
                                    <span>Conflito de versão</span>
                                  </span>
                                ) : item._pending ? (
                                  <span className="inline-flex items-center gap-1 text-[11px] font-medium text-amber-700">
                                    <Clock className="w-3.5 h-3.5" />
                                    <span>Na fila</span>
                                  </span>
                                ) : null}
                              </div>

                              {/* Descrição do serviço (Coluna O) */}
                              <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3">
                                <div className="flex items-center justify-between gap-1.5 mb-1">
                                  <span className="text-[11px] font-semibold text-slate-500">
                                    {item.colO.titulo || "Serviço"}
                                  </span>
                                  <span className="text-[10px] font-bold text-slate-500 bg-white border border-slate-200 rounded px-1.5 py-0.5 font-mono-tabular shrink-0">
                                    Col {item.colO.coluna}
                                  </span>
                                </div>
                                <p className="text-sm font-bold text-slate-900 break-words leading-snug">
                                  {item.colO.valorFormatado || "—"}
                                </p>
                              </div>

                              {/* PC: Unidade/Qtd (Col P), Quantidade/Total (Col Q), Preço unitário e Valor final (Col W) | Celular: Somente quantidades */}
                              {isDesktop ? (
                                <div className="grid grid-cols-2 lg:grid-cols-4 gap-2">
                                  <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-2.5 min-w-0">
                                    <div className="flex items-center justify-between gap-1 mb-0.5">
                                      <span className="text-[10px] font-semibold text-slate-500 truncate">
                                        {item.colP.titulo || "Qtd"}
                                      </span>
                                      <span className="text-[9px] font-bold text-slate-500 font-mono-tabular">
                                        P
                                      </span>
                                    </div>
                                    <p className="text-xs sm:text-sm font-bold text-slate-900 font-mono-tabular break-words">
                                      {item.colP.valorFormatado || "—"}
                                    </p>
                                  </div>

                                  <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-2.5 min-w-0">
                                    <div className="flex items-center justify-between gap-1 mb-0.5">
                                      <span className="text-[10px] font-semibold text-slate-500 truncate">
                                        {item.colQ.titulo || "Total"}
                                      </span>
                                      <span className="text-[9px] font-bold text-slate-500 font-mono-tabular">
                                        Q
                                      </span>
                                    </div>
                                    <p className="text-xs sm:text-sm font-bold text-slate-900 font-mono-tabular break-words">
                                      {item.colQ.valorFormatado || "—"}
                                    </p>
                                  </div>

                                  <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-2.5 min-w-0">
                                    <div className="flex items-center justify-between gap-1 mb-0.5">
                                      <span className="text-[10px] font-semibold text-slate-500 truncate">
                                        Preço unitário
                                      </span>
                                      <span className="text-[9px] font-bold text-slate-500 font-mono-tabular">
                                        Unit.
                                      </span>
                                    </div>
                                    <p className="text-xs sm:text-sm font-bold text-slate-900 font-mono-tabular break-words">
                                      {unitPriceDisplay}
                                    </p>
                                  </div>

                                  <div className="rounded-xl bg-violet-50/70 border border-violet-200 p-2.5 min-w-0">
                                    <div className="flex items-center justify-between gap-1 mb-0.5">
                                      <span className="text-[10px] font-semibold text-[#5b21b6] truncate">
                                        {item.colW?.titulo || "Valor final"}
                                      </span>
                                      <span className="text-[9px] font-bold text-[#5b21b6] font-mono-tabular">
                                        W
                                      </span>
                                    </div>
                                    <p className="text-xs sm:text-sm font-extrabold text-slate-900 font-mono-tabular break-words">
                                      {valorFinalDisplay}
                                    </p>
                                  </div>
                                </div>
                              ) : (
                                <div className="grid grid-cols-2 gap-2">
                                  <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-2.5 min-w-0">
                                    <div className="flex items-center justify-between gap-1 mb-0.5">
                                      <span className="text-[10px] font-semibold text-slate-500 truncate">
                                        Qtd prevista
                                      </span>
                                      <span className="text-[9px] font-bold text-slate-500 font-mono-tabular">
                                        {parseMoneyValue(item.colP?.valor ?? item.colP?.valorFormatado) === null &&
                                        parseMoneyValue(item.colQ?.valor ?? item.colQ?.valorFormatado) !== null
                                          ? "Q"
                                          : "P"}
                                      </span>
                                    </div>
                                    <p className="text-sm font-bold text-slate-900 font-mono-tabular break-words">
                                      {formatNumInputDisplay(qtdPrevNum)}
                                    </p>
                                  </div>

                                  <div className="rounded-xl bg-violet-50/70 border border-violet-200 p-2.5 min-w-0">
                                    <span className="text-[10px] font-semibold text-[#5b21b6] block mb-0.5">
                                      Qtd final
                                    </span>
                                    <p className="text-sm font-extrabold text-slate-900 font-mono-tabular break-words">
                                      {formatNumInputDisplay(qtdFinalItem)}
                                    </p>
                                  </div>
                                </div>
                              )}

                              {/* Adição, Supressão, Data e Log */}
                              <div className="rounded-xl bg-[#f4f6f5] border border-slate-200/80 p-3 space-y-2">
                                {(fin.adicao > 0 || fin.supressao > 0) && (
                                  <div className="flex flex-wrap gap-1.5">
                                    {fin.adicao > 0 && (
                                      <span className="rounded-md border border-emerald-200 bg-emerald-50 px-2 py-1 text-[11px] font-bold text-emerald-800">
                                        ADIÇÃO +{formatNumInputDisplay(fin.adicao)} ·{" "}
                                        {formatCurrencyBRL(fin.valorAdicao)}
                                      </span>
                                    )}
                                    {fin.supressao > 0 && (
                                      <span className="rounded-md border border-amber-200 bg-amber-50 px-2 py-1 text-[11px] font-bold text-amber-800">
                                        SUPRESSÃO -{formatNumInputDisplay(fin.supressao)} ·{" "}
                                        {formatCurrencyBRL(fin.valorSupressao)}
                                      </span>
                                    )}
                                  </div>
                                )}
                                <div className="grid grid-cols-2 gap-3 text-xs">
                                  <div>
                                    <span className="text-slate-500 block">{item.adicaoTitulo}</span>
                                    <span className="text-sm font-bold text-emerald-800 font-mono-tabular">
                                      {item.adicao !== null ? formatNumInputDisplay(item.adicao) : "0"}
                                    </span>
                                  </div>
                                  <div>
                                    <span className="text-slate-500 block">{item.supressaoTitulo}</span>
                                    <span className="text-sm font-bold text-amber-800 font-mono-tabular">
                                      {item.supressao !== null
                                        ? formatNumInputDisplay(item.supressao)
                                        : "0"}
                                    </span>
                                  </div>
                                </div>

                                <div className="pt-2 border-t border-slate-200/80 space-y-1 text-xs text-slate-600">
                                  <div className="flex items-center gap-1.5">
                                    <Clock className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                                    <span className="font-medium text-slate-700">Última data:</span>
                                    <span className="font-mono-tabular">
                                      {item.dataRegistro || "Sem registro"}
                                    </span>
                                  </div>
                                  <div className="flex items-start gap-1.5">
                                    <History className="w-3.5 h-3.5 text-slate-400 shrink-0 mt-0.5" />
                                    <div className="min-w-0">
                                      <span className="font-medium text-slate-700">Log: </span>
                                      <span className="break-words text-slate-600">
                                        {item.logRegistro || "Nenhuma alteração registrada ainda."}
                                      </span>
                                    </div>
                                  </div>
                                </div>
                              </div>

                              {/* Botões de lançamento e exclusão segura (PC) */}
                              <div className="flex flex-wrap items-center gap-2">
                                <button
                                  type="button"
                                  onClick={() => openEditModal(item)}
                                  className="flex-1 min-h-[46px] px-4 py-2.5 rounded-xl bg-violet-50 hover:bg-violet-100 active:bg-violet-200/70 text-[#5b21b6] border border-violet-200 text-sm font-bold flex items-center justify-center gap-2 transition-colors"
                                >
                                  <PlusCircle className="w-4 h-4" />
                                  <span>Lançar adição / supressão</span>
                                </button>
                                {isDesktop && item.id && !item._pending && (
                                  isConfirmingDelete ? (
                                    <div className="flex items-center gap-1.5 shrink-0">
                                      <button
                                        type="button"
                                        disabled={isDeletingThis}
                                        onClick={() => void handleDeleteServiceItem(item)}
                                        className="min-h-[46px] px-3 py-2 rounded-xl bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-xs font-bold transition-colors"
                                      >
                                        {isDeletingThis ? "Excluindo..." : "Confirmar exclusão"}
                                      </button>
                                      <button
                                        type="button"
                                        disabled={isDeletingThis}
                                        onClick={() => setConfirmDeleteItemId(null)}
                                        className="min-h-[46px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-semibold transition-colors"
                                      >
                                        Cancelar
                                      </button>
                                    </div>
                                  ) : (
                                    <button
                                      type="button"
                                      onClick={() => setConfirmDeleteItemId(item.id!)}
                                      title="Excluir este item duplicado ou antigo do selo"
                                      className="min-h-[46px] px-3 py-2.5 rounded-xl bg-red-50 hover:bg-red-100 text-red-700 border border-red-200 text-xs font-bold inline-flex items-center gap-1.5 shrink-0 transition-colors"
                                    >
                                      <Trash2 className="w-4 h-4" />
                                      <span>Excluir</span>
                                    </button>
                                  )
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </article>
                );
              })}
            </div>
          )}
        </section>
      )}
        </>
      )}

      {viewTab === "relatorio" && (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando relatório...
            </div>
          }
        >
          <ServicosReportTab
            isDesktop={isDesktop}
            reportLoading={reportLoading}
            reportSearch={reportSearch}
            onReportSearchChange={setReportSearch}
            reportTypeFilter={reportTypeFilter}
            onReportTypeFilterChange={setReportTypeFilter}
            filteredReportGroups={filteredReportGroups}
            reportTotals={reportTotals}
            allServicos={allReportServicos}
            catalogoUnitPriceMap={catalogoUnitPriceMap}
            areas={areas}
            selosReferencia={selosBase}
            onEditItem={openEditModal}
            formatNumInputDisplay={formatNumInputDisplay}
          />
        </Suspense>
      )}

      {/* Modal / Bottom Sheet para Adição e Supressão */}
      {activeItem && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/50 backdrop-blur-[1px] flex items-end sm:items-center justify-center p-0 sm:p-4"
          onClick={closeEditModal}
        >
          <div
            className="w-full sm:max-w-lg bg-white rounded-t-3xl sm:rounded-2xl shadow-2xl border border-slate-200 max-h-[92vh] overflow-y-auto p-5 space-y-4"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-3">
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  Lançar Adição e Supressão
                </h3>
                {(activeItem.colO.valorFormatado || activeItem.colM.valorFormatado) && (
                  <p className="text-xs text-slate-500 mt-0.5 break-words">
                    {[activeItem.colM.valorFormatado, activeItem.colO.valorFormatado]
                      .filter(Boolean)
                      .join(" · ")}
                  </p>
                )}
              </div>
              <button
                type="button"
                onClick={closeEditModal}
                disabled={savingRow}
                aria-label="Fechar"
                className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl text-slate-500 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {activeItemUnitInfo && (
              <div
                className={`rounded-xl border px-3 py-2 text-[11px] flex flex-wrap items-center justify-between gap-2 ${
                  activeItemUnitInfo.origin === "selo"
                    ? "bg-emerald-50/80 border-emerald-200 text-emerald-950"
                    : activeItemUnitInfo.origin === "externo"
                      ? "bg-amber-50/90 border-amber-200 text-amber-950"
                      : "bg-slate-50 border-slate-200 text-slate-700"
                }`}
              >
                <div className="min-w-0">
                  <span className="font-semibold">
                    Selo {activeItemUnitInfo.seloLabel || "-"}
                  </span>
                  {activeItemUnitInfo.ownerLabel && (
                    <span className="text-slate-600">
                      {" "}
                      · {activeItemUnitInfo.ownerLabel}
                    </span>
                  )}
                </div>
                <div className="flex items-center gap-2 font-mono-tabular">
                  <span className="font-bold">
                    {activeItemUnitInfo.unitPrice !== null
                      ? `Unit.: ${formatCurrencyBRL(activeItemUnitInfo.unitPrice)}`
                      : "Unit.: —"}
                  </span>
                  <span
                    className={`font-sans text-[10px] font-bold px-2 py-0.5 rounded-md border ${
                      activeItemUnitInfo.origin === "selo"
                        ? "bg-white border-emerald-300 text-emerald-800"
                        : activeItemUnitInfo.origin === "externo"
                          ? "bg-white border-amber-300 text-amber-800"
                          : "bg-white border-slate-300 text-slate-600"
                    }`}
                  >
                    {activeItemUnitInfo.label}
                  </span>
                </div>
              </div>
            )}

            <form onSubmit={(e) => void handleSaveRowUpdate(e)} className="space-y-4">
              {/* Modo de lançamento */}
              <div className="grid grid-cols-2 gap-2 p-1 rounded-xl bg-slate-100">
                <button
                  type="button"
                  onClick={() => setEditMode("somar")}
                  className={`min-h-[42px] rounded-lg text-xs font-bold transition-colors ${
                    editMode === "somar"
                      ? "bg-white text-slate-900 shadow-sm"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  Somar ao valor atual
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setEditMode("definir");
                    setAdicaoInput(
                      activeItem.adicao !== null ? String(activeItem.adicao) : "",
                    );
                    setSupressaoInput(
                      activeItem.supressao !== null ? String(activeItem.supressao) : "",
                    );
                  }}
                  className={`min-h-[42px] rounded-lg text-xs font-bold transition-colors ${
                    editMode === "definir"
                      ? "bg-white text-slate-900 shadow-sm"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  Definir valor exato
                </button>
              </div>

              {/* Adição e Supressão */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label
                    htmlFor="modal-adicao"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    {activeItem.adicaoTitulo}{" "}
                    <span className="text-slate-400 font-normal">
                      (atual: {formatNumInputDisplay(activeItem.adicao)})
                    </span>
                  </label>
                  <input
                    id="modal-adicao"
                    type="text"
                    inputMode="decimal"
                    value={adicaoInput}
                    onChange={(e) => setAdicaoInput(e.target.value)}
                    placeholder={editMode === "somar" ? "Ex.: +5 ou 2,5" : "Novo valor..."}
                    className="w-full min-h-[48px] px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
                  {previewAdd !== null && (
                    <p className="text-[11px] text-emerald-700 font-medium mt-1 font-mono-tabular">
                      Ficará na planilha: {formatNumInputDisplay(previewAdd)}
                    </p>
                  )}
                </div>

                <div>
                  <label
                    htmlFor="modal-supressao"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    {activeItem.supressaoTitulo}{" "}
                    <span className="text-slate-400 font-normal">
                      (atual: {formatNumInputDisplay(activeItem.supressao)})
                    </span>
                  </label>
                  <input
                    id="modal-supressao"
                    type="text"
                    inputMode="decimal"
                    value={supressaoInput}
                    onChange={(e) => setSupressaoInput(e.target.value)}
                    placeholder={editMode === "somar" ? "Ex.: 3 ou 1,5" : "Novo valor..."}
                    className="w-full min-h-[48px] px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
                  {previewSup !== null && (
                    <p className="text-[11px] text-amber-700 font-medium mt-1 font-mono-tabular">
                      Ficará na planilha: {formatNumInputDisplay(previewSup)}
                    </p>
                  )}
                </div>
              </div>

              {/* Responsável */}
              <div>
                <label
                  htmlFor="modal-responsavel"
                  className="block text-xs font-semibold text-slate-700 mb-1"
                >
                  Responsável pelo registro (Log obrigatório)
                </label>
                <input
                  id="modal-responsavel"
                  type="text"
                  value={responsavel}
                  onChange={(e) => setResponsavel(e.target.value)}
                  placeholder="Nome de quem está lançando..."
                  className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                />
              </div>

              <div className="rounded-xl bg-slate-50 border border-slate-200 px-3 py-2.5 text-[11px] text-slate-600 flex items-start gap-2">
                <Calculator className="w-4 h-4 text-[#176b4d] shrink-0 mt-0.5" />
                <span>
                  As fórmulas da planilha não são alteradas: ao gravar, o Google Sheets
                  recalcula automaticamente as colunas <strong>M, O, P e Q</strong> e registra
                  data/hora + log.
                </span>
              </div>

              {modalError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-900">
                  {modalError}
                </div>
              )}

              <div className="grid grid-cols-2 gap-2.5 pt-1">
                <button
                  type="button"
                  onClick={closeEditModal}
                  disabled={savingRow}
                  className="min-h-[48px] px-4 py-2.5 rounded-xl border border-slate-300 text-slate-700 text-sm font-semibold hover:bg-slate-50"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  disabled={savingRow}
                  className="min-h-[48px] px-4 py-2.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-70 text-white text-sm font-semibold flex items-center justify-center gap-2"
                >
                  <Check className="w-4 h-4" />
                  <span>{savingRow ? "Gravando..." : "Salvar na planilha"}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      {/* Modal / Bottom Sheet para Incluir Novo Serviço */}
      {showCreateModal && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/50 backdrop-blur-[1px] flex items-end sm:items-center justify-center p-0 sm:p-4"
          onClick={closeCreateModal}
        >
          <div
            className="w-full sm:max-w-lg bg-white rounded-t-3xl sm:rounded-2xl shadow-2xl border border-slate-200 max-h-[92vh] overflow-y-auto p-5 space-y-4"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-3">
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  Incluir Novo Serviço (Não listado inicialmente)
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Salva no dispositivo, envia para o Supabase e cria automaticamente a linha na aba{" "}
                  <strong>serviços selos</strong> do Google Sheets.
                </p>
              </div>
              <button
                type="button"
                onClick={closeCreateModal}
                disabled={creatingService}
                aria-label="Fechar"
                className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl text-slate-500 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={(e) => void handleCreateService(e)} className="space-y-3.5">
              {/* Localização com sugestões progressivas (igual à aba Serviços) */}
              <div ref={createLocBoxRef} className="relative">
                <label
                  htmlFor="create-loc"
                  className="block text-xs font-semibold text-slate-700 mb-1"
                >
                  Localização *
                </label>
                <div className="relative">
                  <MapPin className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    id="create-loc"
                    type="text"
                    autoComplete="off"
                    value={newLocalizacao}
                    onFocus={() => setShowCreateLocSuggestions(true)}
                    onChange={(e) => {
                      setNewLocalizacao(e.target.value);
                      setPropManuallyEdited(false);
                      setShowCreateLocSuggestions(true);
                    }}
                    placeholder="Digite o bairro, obra ou localização..."
                    className="w-full min-h-[46px] pl-10 pr-10 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                  />
                  {newLocalizacao && (
                    <button
                      type="button"
                      aria-label="Limpar localização"
                      onClick={() => {
                        setNewLocalizacao("");
                        setNewPoligonal("");
                        setNewNumeroSelo("");
                        setPropManuallyEdited(false);
                        setLiveCreateSealRows([]);
                        setShowCreateLocSuggestions(true);
                      }}
                      className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  )}
                </div>

                {showCreateLocSuggestions && createAreaSuggestions.length > 0 && (
                  <div className="absolute z-40 left-0 right-0 mt-1.5 bg-white border border-slate-200 rounded-xl shadow-lg max-h-56 overflow-y-auto divide-y divide-slate-100">
                    {createAreaSuggestions.map((area) => {
                      const compTheme = getConstrutoraTheme(area.construtora);
                      const lotLabel = formatChecklistLot(area.rnl2_coluna_a);
                      return (
                        <button
                          key={area.id}
                          type="button"
                          onClick={() => {
                            setNewLocalizacao(area.nome);
                            setNewPoligonal("");
                            setNewNumeroSelo("");
                            setPropManuallyEdited(false);
                            setShowCreateLocSuggestions(false);
                          }}
                          className="w-full text-left px-3.5 py-2.5 min-h-[42px] hover:bg-violet-50/70 active:bg-violet-100 flex items-center justify-between gap-2"
                        >
                          <span className="text-sm font-medium text-slate-900 truncate">
                            {area.nome}
                          </span>
                          <span className="flex items-center gap-1.5 shrink-0">
                            <span
                              className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                            >
                              <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                              <span>{area.construtora}</span>
                            </span>
                            {lotLabel ? (
                              <span
                                className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                              >
                                {lotLabel}
                              </span>
                            ) : null}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                )}
              </div>

              {/* Poligonal + Selo com sugestões clicáveis (igual à aba Serviços) */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label
                    htmlFor="create-poly"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    Poligonal *
                  </label>
                  <input
                    id="create-poly"
                    type="text"
                    value={newPoligonal}
                    onChange={(e) => {
                      setNewPoligonal(e.target.value);
                      setPropManuallyEdited(false);
                    }}
                    placeholder="Ex.: 1"
                    className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                  />
                  {createAvailablePoligonais.length > 0 && (
                    <div className="flex flex-wrap gap-1.5 mt-2">
                      {createAvailablePoligonais.map((poly) => {
                        const active = normalizeText(newPoligonal) === normalizeText(poly);
                        return (
                          <button
                            key={poly}
                            type="button"
                            onClick={() => {
                              setNewPoligonal(active ? "" : poly);
                              setPropManuallyEdited(false);
                            }}
                            className={`min-h-[32px] px-2.5 py-1 rounded-lg text-xs font-semibold border transition-colors ${
                              active
                                ? "bg-[#5b21b6] text-white border-[#5b21b6]"
                                : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                            }`}
                          >
                            {poly}
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>

                <div>
                  <label
                    htmlFor="create-selo"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    Número do selo *
                  </label>
                  <div className="relative">
                    <Tag className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      id="create-selo"
                      type="text"
                      value={newNumeroSelo}
                      onChange={(e) => {
                        setNewNumeroSelo(e.target.value);
                        setPropManuallyEdited(false);
                      }}
                      placeholder="Ex.: E02"
                      className="w-full min-h-[46px] pl-10 pr-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                    />
                  </div>
                  {createQuickSelos.length > 0 && (
                    <div className="flex flex-wrap gap-1.5 mt-2 max-h-28 overflow-y-auto">
                      {createQuickSelos.map((s) => {
                        const polyStr = String(s.poligonal ?? "").trim();
                        const seloStr = String(s.numero_selo ?? "").trim();
                        const currentPolyStr = String(newPoligonal ?? "").trim();
                        const active =
                          normalizeSeal(newNumeroSelo) === normalizeSeal(seloStr) &&
                          (!currentPolyStr ||
                            normalizeText(currentPolyStr) === normalizeText(polyStr));
                        return (
                          <button
                            key={s.id}
                            type="button"
                            onClick={() => {
                              setNewNumeroSelo(active ? "" : seloStr);
                              if (!currentPolyStr && polyStr) {
                                setNewPoligonal(polyStr);
                              }
                              setPropManuallyEdited(false);
                            }}
                            className={`min-h-[32px] px-2.5 py-1 rounded-lg text-xs font-semibold border transition-colors flex items-center gap-1 ${
                              active
                                ? "bg-[#5b21b6] text-white border-[#5b21b6]"
                                : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                            }`}
                          >
                            <span>
                              {seloStr}
                              {!currentPolyStr && polyStr ? ` · ${polyStr}` : ""}
                            </span>
                            <span
                              className={`text-[10px] ${
                                active
                                  ? "text-white/80"
                                  : s.status === "finalizado"
                                    ? "text-emerald-700"
                                    : "text-amber-700"
                              }`}
                            >
                              {s.status === "finalizado" ? "Fin." : "And."}
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>
              </div>

              {/* Proprietário automático pelo selo */}
              <div>
                <div className="flex items-center justify-between gap-2 mb-1">
                  <label
                    htmlFor="create-prop"
                    className="block text-xs font-semibold text-slate-700"
                  >
                    Proprietário (opcional)
                  </label>
                  {loadingCreateSealData ? (
                    <span className="text-[11px] font-medium text-[#5b21b6]">
                      Buscando na planilha...
                    </span>
                  ) : resolvedCreateOwner ? (
                    <span className="text-[11px] font-medium text-emerald-700">
                      Preenchido do selo
                    </span>
                  ) : null}
                </div>
                <input
                  id="create-prop"
                  type="text"
                  value={newProprietario}
                  onChange={(e) => {
                    setNewProprietario(e.target.value);
                    setPropManuallyEdited(true);
                  }}
                  placeholder="Nome do morador/proprietário..."
                  className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                />
              </div>

              {/* Tipo de serviço (Col M) -> Descrição do serviço (Col O) dependentes com valores da planilha */}
              <div className="space-y-3">
                <div ref={tipoBoxRef} className="relative">
                  <div className="flex items-center justify-between gap-2 mb-1">
                    <label
                      htmlFor="create-tipo"
                      className="block text-xs font-semibold text-slate-700"
                    >
                      Tipo de serviço (Coluna M)
                    </label>
                    {catalogoLookup.tipos.length > 0 && (
                      <span className="text-[11px] text-slate-500">
                        {catalogoLookup.tipos.length} tipos da planilha
                      </span>
                    )}
                  </div>
                  <div className="relative">
                    <input
                      id="create-tipo"
                      type="text"
                      autoComplete="off"
                      value={newTipoServico}
                      onFocus={() => setShowTipoDropdown(true)}
                      onChange={(e) => {
                        setNewTipoServico(e.target.value);
                        setShowTipoDropdown(true);
                      }}
                      placeholder="Selecione ou digite (ex.: FACHADA, COBERTURA...)"
                      className="w-full min-h-[46px] pl-3.5 pr-10 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                    />
                    {newTipoServico && (
                      <button
                        type="button"
                        aria-label="Limpar tipo de serviço"
                        onClick={() => {
                          setNewTipoServico("");
                          setShowTipoDropdown(true);
                        }}
                        className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    )}
                  </div>

                  {showTipoDropdown && filteredTipoSuggestions.length > 0 && (
                    <div className="mt-1.5 bg-white border border-violet-200 rounded-xl shadow-md max-h-52 overflow-y-auto divide-y divide-slate-100">
                      {filteredTipoSuggestions.map((entry) => {
                        const countInSeal = sealCountByTipoNorm.get(entry.tipoNorm) ?? 0;
                        return (
                          <button
                            key={entry.tipoNorm}
                            type="button"
                            onClick={() => {
                              setNewTipoServico(entry.tipo);
                              setShowTipoDropdown(false);
                              if (entry.descricoes.length === 1) {
                                const only = entry.descricoes[0];
                                setNewServico(only.descricao);
                                setShowServicoDropdown(false);
                                applyCreateServiceSelection(entry.tipo, only.descricao);
                              } else {
                                const currentDescNorm = normalizeArea(newServico);
                                const matchedDesc = currentDescNorm
                                  ? entry.descricoes.find(
                                      (d) => normalizeArea(d.descricao) === currentDescNorm,
                                    )
                                  : undefined;
                                if (matchedDesc) {
                                  applyCreateServiceSelection(entry.tipo, matchedDesc.descricao);
                                } else {
                                  setNewServico("");
                                  setCreateExistingRow(null);
                                  setCreateServiceSource(null);
                                  setCreateUnitPrice(null);
                                  setQtdManuallyEdited(false);
                                  setTotalManuallyEdited(false);
                                  setNewQuantidade("0");
                                  setNewTotal("0");
                                }
                                setShowServicoDropdown(true);
                              }
                            }}
                            className="w-full text-left px-3.5 py-2.5 min-h-[42px] hover:bg-violet-50/70 active:bg-violet-100 flex items-center justify-between gap-2"
                          >
                            <span className="text-sm font-medium text-slate-900 truncate">
                              {entry.tipo}
                            </span>
                            <div className="flex items-center gap-1.5 shrink-0">
                              {countInSeal > 0 && (
                                <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800">
                                  {countInSeal} no selo
                                </span>
                              )}
                              <span className="text-[11px] text-slate-500 font-mono-tabular">
                                {entry.count} {entry.count === 1 ? "serviço" : "serviços"}
                              </span>
                            </div>
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>

                <div ref={servicoBoxRef} className="relative">
                  <div className="flex items-center justify-between gap-2 mb-1">
                    <label
                      htmlFor="create-servico"
                      className="block text-xs font-semibold text-slate-700"
                    >
                      Descrição do serviço (Coluna O) *
                    </label>
                    {selectedTipoBucket ? (
                      <span className="text-[11px] font-medium text-[#5b21b6]">
                        {selectedTipoBucket.descricoes.length} de {selectedTipoBucket.tipo}
                      </span>
                    ) : (
                      catalogoLookup.todasDescricoes.length > 0 && (
                        <span className="text-[11px] text-slate-500">
                          {catalogoLookup.todasDescricoes.length} serviços na planilha
                        </span>
                      )
                    )}
                  </div>
                  <div className="relative">
                    <input
                      id="create-servico"
                      type="text"
                      autoComplete="off"
                      value={newServico}
                      onFocus={() => setShowServicoDropdown(true)}
                      onChange={(e) => {
                        setNewServico(e.target.value);
                        setShowServicoDropdown(true);
                      }}
                      placeholder={
                        selectedTipoBucket
                          ? `Escolha um serviço de ${selectedTipoBucket.tipo}...`
                          : "Selecione ou digite a descrição do serviço..."
                      }
                      className="w-full min-h-[46px] pl-3.5 pr-10 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                    />
                    {newServico && (
                      <button
                        type="button"
                        aria-label="Limpar descrição do serviço"
                        onClick={() => {
                          setNewServico("");
                          setCreateExistingRow(null);
                          setCreateServiceSource(null);
                          setCreateUnitPrice(null);
                          setQtdManuallyEdited(false);
                          setTotalManuallyEdited(false);
                          setNewQuantidade("0");
                          setNewTotal("0");
                          setShowServicoDropdown(true);
                        }}
                        className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    )}
                  </div>

                  {showServicoDropdown && filteredServicoSuggestions.length > 0 && (
                    <div className="mt-1.5 bg-white border border-violet-200 rounded-xl shadow-md max-h-60 overflow-y-auto divide-y divide-slate-100">
                      {filteredServicoSuggestions.map((item, idx) => {
                        const sealRow = sealRowsByDescNorm.get(normalizeArea(item.descricao));
                        const previewQtd = sealRow
                          ? parseMoneyValue(sealRow.colP?.valor ?? sealRow.colP?.valorFormatado)
                          : item.qtdPrevista ?? null;
                        const previewTotal = sealRow
                          ? parseMoneyValue(sealRow.colQ?.valor ?? sealRow.colQ?.valorFormatado)
                          : item.totalPrevisto ?? null;
                        const previewUnit =
                          (sealRow ? deriveUnitPriceFromRow(sealRow) : null) ??
                          item.valorUnitario ??
                          null;

                        return (
                          <button
                            key={`${item.tipo}-${item.descricao}-${idx}`}
                            type="button"
                            onClick={() => {
                              const nextTipo = item.tipo || newTipoServico;
                              setNewServico(item.descricao);
                              if (item.tipo) {
                                setNewTipoServico(item.tipo);
                              }
                              setShowServicoDropdown(false);
                              applyCreateServiceSelection(nextTipo, item.descricao);
                            }}
                            className="w-full text-left px-3.5 py-2.5 min-h-[44px] hover:bg-violet-50/70 active:bg-violet-100 space-y-1"
                          >
                            <div className="flex items-start justify-between gap-2">
                              <span className="text-sm font-medium text-slate-900 leading-snug">
                                {item.descricao}
                              </span>
                              <div className="flex items-center gap-1 shrink-0">
                                {sealRow && (
                                  <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800">
                                    No selo
                                  </span>
                                )}
                                {!selectedTipoBucket && item.tipo && (
                                  <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-slate-100 text-slate-600">
                                    {item.tipo}
                                  </span>
                                )}
                              </div>
                            </div>
                            {(previewQtd !== null || (isDesktop && (previewTotal !== null || previewUnit !== null))) && (
                              <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-500 font-mono-tabular">
                                {previewQtd !== null && (
                                  <span>Qtd prev.: {formatNumInputDisplay(previewQtd)}</span>
                                )}
                                {isDesktop && previewUnit !== null && previewUnit > 0 && (
                                  <span>· Unit.: {formatCurrencyBRL(previewUnit)}</span>
                                )}
                                {isDesktop && previewTotal !== null && previewTotal > 0 && (
                                  <span>· Total: {formatCurrencyBRL(previewTotal)}</span>
                                )}
                              </div>
                            )}
                          </button>
                        );
                      })}
                    </div>
                  )}

                  {createExistingRow && (
                    <div className="mt-2 rounded-xl bg-amber-50 border border-amber-200 px-3 py-2 flex flex-wrap items-center justify-between gap-2">
                      <span className="text-[11px] text-amber-900 font-medium">
                        Este serviço já consta no selo (Qtd prev.:{" "}
                        {createExistingRow.colP.valorFormatado || "0"} · Adição atual:{" "}
                        {formatNumInputDisplay(createExistingRow.adicao ?? 0)}).
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          const target = createExistingRow;
                          closeCreateModal();
                          openEditModal(target);
                        }}
                        className="text-[11px] font-bold text-amber-950 underline hover:text-amber-800"
                      >
                        Editar item existente
                      </button>
                    </div>
                  )}
                </div>
              </div>

              <div className={isDesktop ? "grid grid-cols-2 gap-3" : "grid grid-cols-1 gap-3"}>
                <div>
                  <div className="flex items-center justify-between gap-1 mb-1">
                    <label
                      htmlFor="create-qtd"
                      className="block text-xs font-semibold text-slate-700"
                    >
                      Qtd prevista (Col P)
                    </label>
                    {createServiceSource && !qtdManuallyEdited && (
                      <span
                        className={`text-[10px] font-semibold ${
                          createServiceSource === "selo"
                            ? "text-emerald-700"
                            : "text-amber-700"
                        }`}
                      >
                        {createServiceSource === "selo" ? "do próprio selo" : "ref. externa"}
                      </span>
                    )}
                  </div>
                  <input
                    id="create-qtd"
                    type="text"
                    inputMode="decimal"
                    value={newQuantidade}
                    onChange={(e) => {
                      const nextVal = e.target.value;
                      setNewQuantidade(nextVal);
                      setQtdManuallyEdited(true);
                      if (
                        createUnitPrice !== null &&
                        createUnitPrice > 0 &&
                        !totalManuallyEdited
                      ) {
                        const parsedQtd = parseMoneyValue(nextVal);
                        if (parsedQtd !== null) {
                          setNewTotal(
                            formatEditableDecimal(
                              Math.round(parsedQtd * createUnitPrice * 100) / 100,
                            ),
                          );
                        }
                      }
                    }}
                    className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
                </div>
                {isDesktop && (
                  <div>
                    <div className="flex items-center justify-between gap-1 mb-1">
                      <label
                        htmlFor="create-total"
                        className="block text-xs font-semibold text-slate-700"
                      >
                        Total previsto (Col Q)
                      </label>
                      {createServiceSource && !totalManuallyEdited && (
                        <span
                          className={`text-[10px] font-semibold ${
                            createServiceSource === "selo"
                              ? "text-emerald-700"
                              : "text-amber-700"
                          }`}
                        >
                          {createServiceSource === "selo" ? "do próprio selo" : "ref. externa"}
                        </span>
                      )}
                    </div>
                    <input
                      id="create-total"
                      type="text"
                      inputMode="decimal"
                      value={newTotal}
                      onChange={(e) => {
                        setNewTotal(e.target.value);
                        setTotalManuallyEdited(true);
                      }}
                      className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm font-mono-tabular text-slate-900"
                    />
                  </div>
                )}
              </div>

              {/* Caixa verde: Adição inicial + Qtd (e Total no PC) após a adição */}
              <div className="rounded-2xl border-2 border-emerald-300 bg-emerald-50/75 p-3.5 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <label
                    htmlFor="create-adicao"
                    className="block text-xs font-bold text-emerald-900"
                  >
                    Adição inicial
                  </label>
                  {isDesktop && createCalculationPreview.effectiveUnit !== null && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span className="text-[11px] font-semibold text-emerald-800 bg-white/90 border border-emerald-200 rounded-md px-2 py-0.5 font-mono-tabular">
                        Unitário: {formatCurrencyBRL(createCalculationPreview.effectiveUnit)}
                      </span>
                      {createServiceSource === "selo" && (
                        <span className="text-[10px] font-bold text-emerald-800 bg-emerald-100 border border-emerald-300 rounded-md px-2 py-0.5">
                          Do próprio selo
                        </span>
                      )}
                      {createServiceSource === "planilha" && (
                        <span className="text-[10px] font-bold text-amber-800 bg-amber-50 border border-amber-300 rounded-md px-2 py-0.5">
                          Ref. externa (não existe neste selo)
                        </span>
                      )}
                    </div>
                  )}
                </div>

                <input
                  id="create-adicao"
                  type="text"
                  inputMode="decimal"
                  value={newAdicao}
                  onChange={(e) => setNewAdicao(e.target.value)}
                  placeholder="0"
                  className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-emerald-400 bg-white focus:border-[#176b4d] focus:outline-none text-sm font-bold font-mono-tabular text-slate-900"
                />

                <div
                  className={`rounded-xl bg-white/90 border border-emerald-200 px-3 py-2.5 grid gap-2.5 ${
                    isDesktop ? "grid-cols-2" : "grid-cols-1"
                  }`}
                >
                  <div>
                    <span className="text-[10px] font-semibold uppercase tracking-wide text-emerald-800 block">
                      Qtd após adição
                    </span>
                    <span className="text-sm font-extrabold text-emerald-950 font-mono-tabular">
                      {formatNumInputDisplay(createCalculationPreview.qtdAposAdicao)}
                    </span>
                    <span className="text-[10px] text-slate-500 block font-mono-tabular">
                      Prevista: {formatNumInputDisplay(createCalculationPreview.qtdBase)} + Adição:{" "}
                      {formatNumInputDisplay(createCalculationPreview.addNum)}
                    </span>
                  </div>

                  {isDesktop && (
                    <div>
                      <span className="text-[10px] font-semibold uppercase tracking-wide text-emerald-800 block">
                        Total após a adição
                      </span>
                      <span className="text-sm font-extrabold text-emerald-950 font-mono-tabular">
                        {createCalculationPreview.totalAposAdicaoValor !== null
                          ? formatCurrencyBRL(createCalculationPreview.totalAposAdicaoValor)
                          : createCalculationPreview.totalBase > 0
                            ? formatCurrencyBRL(createCalculationPreview.totalBase)
                            : formatNumInputDisplay(createCalculationPreview.qtdAposAdicao)}
                      </span>
                      {createCalculationPreview.totalAposAdicaoValor !== null && (
                        <span className="text-[10px] text-slate-500 block font-mono-tabular">
                          Previsto: {formatCurrencyBRL(createCalculationPreview.totalBase)}
                        </span>
                      )}
                    </div>
                  )}
                </div>
              </div>

              <div>
                <label
                  htmlFor="create-responsavel"
                  className="block text-xs font-semibold text-slate-700 mb-1"
                >
                  Responsável pelo lançamento (Log obrigatório) *
                </label>
                <input
                  id="create-responsavel"
                  type="text"
                  value={responsavel}
                  onChange={(e) => setResponsavel(e.target.value)}
                  placeholder="Nome de quem está incluindo..."
                  className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#5b21b6] focus:outline-none text-sm text-slate-900"
                />
              </div>

              {createError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-900">
                  {createError}
                </div>
              )}

              {activeCreateDuplicatePrompt && (
                <div
                  role="alert"
                  className="rounded-xl border border-amber-300 bg-amber-50 p-3.5 space-y-2.5"
                >
                  <div className="text-xs text-amber-950">
                    Encontramos {activeCreateDuplicatePrompt.rows.length} serviço(s) com os mesmos
                    dados principais no cache. Confira antes de incluir; repetições legítimas ainda
                    podem ser confirmadas.
                  </div>
                  <ul className="space-y-1.5 text-[11px] text-amber-950">
                    {activeCreateDuplicatePrompt.rows.slice(0, 3).map((row, index) => (
                      <li key={row.id || row.rowNumber || index}>
                        {row.localizacaoTratada} · Pol. {row.poligonalTratada} · Selo{" "}
                        {row.seloConcatenado} · {row.colO?.valorFormatado || "Serviço"} · Qtd{" "}
                        {row.colQ?.valorFormatado || "—"} · Adição {formatNumInputDisplay(row.adicao)} /
                        Supressão {formatNumInputDisplay(row.supressao)}
                      </li>
                    ))}
                  </ul>
                  <button
                    type="button"
                    disabled={creatingService}
                    onClick={() => void handleCreateService(undefined, true)}
                    className="min-h-[38px] px-3.5 rounded-lg bg-amber-800 hover:bg-amber-900 disabled:opacity-60 text-white text-xs font-bold"
                  >
                    Incluir mesmo assim
                  </button>
                </div>
              )}

              <div className="grid grid-cols-2 gap-2.5 pt-1">
                <button
                  type="button"
                  onClick={closeCreateModal}
                  disabled={creatingService}
                  className="min-h-[48px] px-4 py-2.5 rounded-xl border border-slate-300 text-slate-700 text-sm font-semibold hover:bg-slate-50"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  disabled={creatingService || Boolean(activeCreateDuplicatePrompt)}
                  className="min-h-[48px] px-4 py-2.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-70 text-white text-sm font-semibold flex items-center justify-center gap-2"
                >
                  <Plus className="w-4 h-4" />
                  <span>
                    {creatingService
                      ? "Salvando..."
                      : activeCreateDuplicatePrompt
                        ? "Revise a possível repetição"
                        : "Incluir serviço"}
                  </span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
