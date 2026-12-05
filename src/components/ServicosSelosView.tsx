import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Calculator,
  Check,
  CheckCircle2,
  Clock,
  Copy,
  FileBarChart2,
  FileDown,
  FileSpreadsheet,
  GitCompareArrows,
  History,
  Link2,
  MapPin,
  Pencil,
  Plus,
  PlusCircle,
  RefreshCw,
  Search,
  Share2,
  Tag,
  User,
  UserCheck,
  X,
} from "lucide-react";
import { db, getMetaValue, queryOfflineServicosSelos, setMetaValue } from "../db/dexieDb";
import { OPTIMIZED_APPS_SCRIPT_CODE } from "../data/optimizedAppsScript";
import {
  GasApiError,
  createServicoSeloRow,
  fetchServicosCatalogo,
  getStoredResponsavelLog,
  isValidGasUrl,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  searchServicosSelos,
  setStoredResponsavelLog,
  testGasConnection,
  updateServicoSeloRow,
} from "../services/checklistClient";
import {
  downloadServicosReportCsv,
  groupServicosComAlteracao,
  shareOrDownloadServicosReportPdf,
} from "../utils/servicosReportPdf";
import type {
  AreaItem,
  SeloItem,
  ServicoCatalogoItem,
  ServicoSeloItem,
} from "../types/checklist";

const SERVICOS_CATALOGO_META_KEY = "servicos_catalogo_v1";

interface ServicosSelosViewProps {
  gasUrl: string;
  areas: AreaItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  isConnected: boolean;
  isOnline?: boolean;
  defaultResponsavel?: string;
  supportsServicosSelos: boolean | null;
  servicosSelosParserVersion?: number | null;
  onMarkSupportsServicosSelos: (supported: boolean, parserVersion?: number | null) => void;
  onUpdateGasUrl: (nextUrl: string) => Promise<void>;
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
    responsavel: string;
  }) => Promise<ServicoSeloItem>;
  canManageScript?: boolean;
  syncVersion?: number;
  onSearchFocusChange?: (focused: boolean) => void;
}

function formatNumInputDisplay(value: number | null): string {
  if (value === null || !Number.isFinite(value)) return "0";
  return new Intl.NumberFormat("pt-BR", {
    minimumFractionDigits: Number.isInteger(value) ? 0 : 2,
    maximumFractionDigits: 2,
  }).format(value);
}

function parseDecimalInput(raw: string): number | null {
  const cleaned = raw.replace(/\s+/g, "").replace(",", ".").trim();
  if (!cleaned) return null;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? Math.round(parsed * 100) / 100 : Number.NaN;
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
  supportsServicosSelos,
  servicosSelosParserVersion,
  onMarkSupportsServicosSelos,
  onUpdateGasUrl,
  onUpdateServicoSelo,
  onCreateServicoSelo,
  canManageScript = true,
  syncVersion = 0,
  onSearchFocusChange,
}) => {
  const [viewTab, setViewTab] = useState<"pesquisa" | "relatorio">("pesquisa");
  const [responsavel, setResponsavel] = useState<string>(
    () => getStoredResponsavelLog() || defaultResponsavel,
  );
  const [localizacaoQuery, setLocalizacaoQuery] = useState("");
  const [showLocSuggestions, setShowLocSuggestions] = useState(false);
  const [poligonal, setPoligonal] = useState("");
  const [selo, setSelo] = useState("");
  const [resultFilter, setResultFilter] = useState("");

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

  const scriptOutdated =
    supportsServicosSelos === false ||
    (supportsServicosSelos === true && (servicosSelosParserVersion ?? 0) < 4);
  const [needsScriptUpdate, setNeedsScriptUpdate] = useState(scriptOutdated);
  const [showScriptHelper, setShowScriptHelper] = useState(false);
  const [copiedCode, setCopiedCode] = useState(false);
  const [successNotice, setSuccessNotice] = useState<string | null>(null);

  // Teste e troca rápida da URL /exec do Apps Script
  const [customGasUrl, setCustomGasUrl] = useState(gasUrl);
  const [testingUrl, setTestingUrl] = useState(false);
  const [urlStatusMsg, setUrlStatusMsg] = useState<{
    ok: boolean;
    text: string;
  } | null>(null);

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
  const [newPoligonal, setNewPoligonal] = useState("");
  const [newNumeroSelo, setNewNumeroSelo] = useState("");
  const [newProprietario, setNewProprietario] = useState("");
  const [newTipoServico, setNewTipoServico] = useState("");
  const [newServico, setNewServico] = useState("");
  const [newQuantidade, setNewQuantidade] = useState("0");
  const [newTotal, setNewTotal] = useState("0");
  const [newAdicao, setNewAdicao] = useState("");
  const [newSupressao, setNewSupressao] = useState("");
  const [createError, setCreateError] = useState<string | null>(null);
  const [creatingService, setCreatingService] = useState(false);

  // Catálogo dependente Tipo de serviço (Col M) -> Descrição do serviço (Col O)
  const [localCatalogo, setLocalCatalogo] = useState<ServicoCatalogoItem[]>([]);
  const [remoteCatalogo, setRemoteCatalogo] = useState<ServicoCatalogoItem[]>([]);
  const [showTipoDropdown, setShowTipoDropdown] = useState(false);
  const [showServicoDropdown, setShowServicoDropdown] = useState(false);
  const tipoBoxRef = useRef<HTMLDivElement>(null);
  const servicoBoxRef = useRef<HTMLDivElement>(null);

  // Relatório Adição / Supressão por selo (offline-first Dexie)
  const [reportItems, setReportItems] = useState<ServicoSeloItem[]>([]);
  const [reportLoading, setReportLoading] = useState(false);
  const [reportSearch, setReportSearch] = useState("");
  const [reportTypeFilter, setReportTypeFilter] = useState<"todos" | "adicao" | "supressao">("todos");
  const [exportingPdf, setExportingPdf] = useState(false);
  const [reportActionMsg, setReportActionMsg] = useState<string | null>(null);

  const locBoxRef = useRef<HTMLDivElement>(null);

  const selosBase = useMemo(
    () => (selosTodos.length > 0 ? selosTodos : selosEmAndamento),
    [selosTodos, selosEmAndamento],
  );

  const loadReportItems = useCallback(async () => {
    setReportLoading(true);
    try {
      const all = await db.servicos_selos.toArray();
      const changed = all.filter(
        (item) =>
          Math.abs(Number(item.adicao ?? 0)) > 0 || Math.abs(Number(item.supressao ?? 0)) > 0,
      );
      setReportItems(changed);

      const seenPairs = new Set<string>();
      const extracted: ServicoCatalogoItem[] = [];
      for (const row of all) {
        const rawTipo = String(row.colM?.valorFormatado || "").replace(/\s+/g, " ").trim();
        const rawDesc = String(row.colO?.valorFormatado || "").replace(/\s+/g, " ").trim();
        if (!rawDesc || rawDesc === "—" || rawDesc === "-") continue;
        const cleanTipo = rawTipo && rawTipo !== "—" && rawTipo !== "-" ? rawTipo : "";
        const pairKey = `${normalizeArea(cleanTipo)}::${normalizeArea(rawDesc)}`;
        if (seenPairs.has(pairKey)) continue;
        seenPairs.add(pairKey);
        extracted.push({ tipo: cleanTipo, descricao: rawDesc });
      }
      setLocalCatalogo(extracted);
    } finally {
      setReportLoading(false);
    }
  }, []);

  useEffect(() => {
    void loadReportItems();
  }, [loadReportItems, syncVersion, viewTab]);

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
    setNeedsScriptUpdate(scriptOutdated);
  }, [scriptOutdated]);

  useEffect(() => {
    setCustomGasUrl(gasUrl);
  }, [gasUrl]);

  useEffect(() => {
    onSearchFocusChange?.(showLocSuggestions);
    return () => onSearchFocusChange?.(false);
  }, [showLocSuggestions, onSearchFocusChange]);

  useEffect(() => {
    if (!showLocSuggestions && !showTipoDropdown && !showServicoDropdown) return;
    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (showLocSuggestions && locBoxRef.current && !locBoxRef.current.contains(target)) {
        setShowLocSuggestions(false);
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
  }, [showLocSuggestions, showTipoDropdown, showServicoDropdown]);

  // Progressive location autocomplete from cached areas + seals
  const areaSuggestions = useMemo(() => {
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

    const q = normalizeArea(localizacaoQuery);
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
  }, [areas, selosBase, localizacaoQuery]);

  // Known polygons for typed/selected location
  const availablePoligonais = useMemo(() => {
    const areaKey = normalizeArea(localizacaoQuery);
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
  }, [localizacaoQuery, poligonaisPorArea, selosBase]);

  // Quick seal suggestions from "Selos" sheet matching current location (+ optional poligonal)
  const quickSelos = useMemo(() => {
    const areaKey = normalizeArea(localizacaoQuery);
    const polyKey = normalizeText(String(poligonal ?? ""));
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
  }, [localizacaoQuery, poligonal, selosBase]);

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

  const filteredResults = useMemo(() => {
    const q = normalizeArea(resultFilter);
    if (!q) return results;
    return results.filter((item) => {
      const hay = normalizeArea(
        [
          item.proprietario || "",
          item.poligonalTratada || "",
          item.localizacaoTratada || "",
          item.seloConcatenado || "",
          item.colM.valorFormatado,
          item.colO.valorFormatado,
        ].join(" "),
      );
      return hay.includes(q);
    });
  }, [results, resultFilter]);

  const handleSearch = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    setSearchError(null);
    setSuccessNotice(null);
    setShowLocSuggestions(false);
    setResultFilter("");

    const locTrim = String(localizacaoQuery ?? "").trim();
    const polyTrim = String(poligonal ?? "").trim();
    const seloTrim = String(selo ?? "").trim();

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
      });

      const localTableHasData = (await db.servicos_selos.count()) > 0;

      if (localRes.itens.length > 0 || !isOnline || (localTableHasData && !isConnected)) {
        setResults(localRes.itens);
        setTotalEncontrados(localRes.totalEncontrados ?? localRes.itens.length);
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

      const parserVer = res.servicosSelosParserVersion ?? 1;
      onMarkSupportsServicosSelos(true, parserVer);
      if (parserVer < 3) {
        setNeedsScriptUpdate(true);
        setShowScriptHelper(true);
      } else {
        setNeedsScriptUpdate(false);
      }
    } catch (err) {
      if (err instanceof GasApiError && err.code === "not_found") {
        const msg = err.message || "";
        const isMissingTab = msg.toLowerCase().includes("serviços selos");
        if (isMissingTab) {
          setSearchError(
            "A aba 'serviços selos' ainda não existe na planilha. Crie a aba com esse nome e insira seus dados manualmente.",
          );
          onMarkSupportsServicosSelos(true, servicosSelosParserVersion ?? 3);
        } else {
          setNeedsScriptUpdate(true);
          setShowScriptHelper(true);
          onMarkSupportsServicosSelos(false, null);
          setSearchError(
            "Sua planilha ainda está com uma versão anterior do Apps Script. Copie e implante o Apps Script atualizado abaixo.",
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
  };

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

  const handleCopyScript = async () => {
    try {
      await navigator.clipboard.writeText(OPTIMIZED_APPS_SCRIPT_CODE);
      setCopiedCode(true);
      window.setTimeout(() => setCopiedCode(false), 2500);
    } catch {
      try {
        const ta = document.createElement("textarea");
        ta.value = OPTIMIZED_APPS_SCRIPT_CODE;
        ta.setAttribute("readonly", "");
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const copied = document.execCommand("copy");
        document.body.removeChild(ta);
        setCopiedCode(copied);
        if (copied) {
          window.setTimeout(() => setCopiedCode(false), 2500);
        }
      } catch {
        setCopiedCode(false);
      }
    }
  };

  const handleDownloadScript = () => {
    const blob = new Blob([OPTIMIZED_APPS_SCRIPT_CODE], {
      type: "text/plain;charset=utf-8",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "checklist-obras-apps-script-v2.5.gs";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleTestOrSwitchUrl = async (overrideTarget?: string) => {
    const candidate = String(overrideTarget ?? customGasUrl).trim();
    if (!isValidGasUrl(candidate)) {
      setUrlStatusMsg({
        ok: false,
        text: "URL inválida. Cole o link completo https://script.google.com/macros/s/.../exec",
      });
      return;
    }
    setTestingUrl(true);
    setUrlStatusMsg(null);
    try {
      const health = await testGasConnection(candidate);
      const isNewUrl = candidate !== gasUrl;
      if (isNewUrl) {
        await onUpdateGasUrl(candidate);
      }
      const isV25 =
        health.version.startsWith("2.5") || Boolean(health.supportsCreateServicoSelo);
      setUrlStatusMsg({
        ok: isV25,
        text: isV25
          ? `Conectado com sucesso na versão ${health.version}${isNewUrl ? " (nova URL salva e compartilhada)" : ""}.`
          : `Esta URL está respondendo na versão "${health.version}". Para incluir novos serviços automaticamente na planilha, atualize para a versão 2.5 (Implantar > Gerenciar implantações > Editar > Nova versão > Implantar).`,
      });
      if (isV25) {
        onMarkSupportsServicosSelos(true, 4);
        setNeedsScriptUpdate(false);
      }
    } catch (err) {
      setUrlStatusMsg({
        ok: false,
        text:
          err instanceof Error
            ? err.message
            : "Não foi possível validar a versão nesta URL do Apps Script.",
      });
    } finally {
      setTestingUrl(false);
    }
  };

  // Catálogo consolidado (aba serviços + serviços selos em cache local)
  const catalogoLookup = useMemo(() => {
    const byTipo = new Map<
      string,
      { tipo: string; descMap: Map<string, ServicoCatalogoItem> }
    >();
    const allDescMap = new Map<string, ServicoCatalogoItem>();

    const addItem = (item: ServicoCatalogoItem) => {
      const desc = String(item.descricao || "").replace(/\s+/g, " ").trim();
      if (!desc || desc === "—" || desc === "-") return;
      const tipo = String(item.tipo || "").replace(/\s+/g, " ").trim();
      const tipoClean = tipo && tipo !== "—" && tipo !== "-" ? tipo : "";
      const tipoNorm = normalizeArea(tipoClean);
      const descNorm = normalizeArea(desc);

      if (!allDescMap.has(`${tipoNorm}::${descNorm}`)) {
        allDescMap.set(`${tipoNorm}::${descNorm}`, { tipo: tipoClean, descricao: desc });
      }
      if (tipoNorm) {
        let bucket = byTipo.get(tipoNorm);
        if (!bucket) {
          bucket = { tipo: tipoClean, descMap: new Map() };
          byTipo.set(tipoNorm, bucket);
        }
        if (!bucket.descMap.has(descNorm)) {
          bucket.descMap.set(descNorm, { tipo: bucket.tipo, descricao: desc });
        }
      }
    };

    for (const item of remoteCatalogo) addItem(item);
    for (const item of localCatalogo) addItem(item);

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
  }, [localCatalogo, remoteCatalogo]);

  const tipoQueryNorm = normalizeArea(newTipoServico);
  const selectedTipoBucket = useMemo(
    () => catalogoLookup.tipos.find((t) => t.tipoNorm === tipoQueryNorm) || null,
    [catalogoLookup.tipos, tipoQueryNorm],
  );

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
    if (!q) return basePool.slice(0, 60);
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
      .slice(0, 60)
      .map((x) => x.item);
  }, [catalogoLookup.tipos, catalogoLookup.todasDescricoes, selectedTipoBucket, tipoQueryNorm, newServico]);

  const openCreateModal = () => {
    setNewLocalizacao(localizacaoQuery.trim());
    setNewPoligonal(poligonal.trim());
    setNewNumeroSelo(selo.trim());
    setNewProprietario(proprietariosResumo[0] || "");
    setNewTipoServico("");
    setNewServico("");
    setShowTipoDropdown(false);
    setShowServicoDropdown(false);
    setNewQuantidade("0");
    setNewTotal("0");
    setNewAdicao("");
    setNewSupressao("");
    setCreateError(null);
    setShowCreateModal(true);
  };

  const closeCreateModal = () => {
    if (creatingService) return;
    setShowTipoDropdown(false);
    setShowServicoDropdown(false);
    setShowCreateModal(false);
    setCreateError(null);
  };

  const handleCreateService = async (e: React.FormEvent) => {
    e.preventDefault();
    setCreateError(null);

    const locTrim = newLocalizacao.trim();
    const polyTrim = newPoligonal.trim();
    const seloTrim = newNumeroSelo.trim();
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
    const supParsed = newSupressao.trim() ? parseDecimalInput(newSupressao) : 0;

    if (
      addParsed === null ||
      supParsed === null ||
      Number.isNaN(addParsed) ||
      Number.isNaN(supParsed)
    ) {
      setCreateError("Informe valores numéricos válidos para Adição e Supressão.");
      return;
    }

    setCreatingService(true);
    try {
      const servicePayload = {
        localizacao: locTrim,
        poligonal: polyTrim,
        numero_selo: seloTrim,
        proprietario: newProprietario.trim(),
        tipo_servico: newTipoServico.trim() || "SERVIÇO EXTRA",
        servico: servicoTrim,
        quantidade: newQuantidade.trim() || "0",
        total: newTotal.trim() || "0",
        adicao: addParsed,
        supressao: supParsed,
        responsavel: respTrim,
      };

      const created = onCreateServicoSelo
        ? await onCreateServicoSelo(servicePayload)
        : await createServicoSeloRow(servicePayload, gasUrl);

      setLocalizacaoQuery(locTrim);
      setPoligonal(polyTrim);
      setSelo(seloTrim);
      setResults((prev) => [created, ...prev]);
      setHasSearched(true);
      setShowCreateModal(false);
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
    () => groupServicosComAlteracao(filteredReportItems),
    [filteredReportItems],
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

  const handleExportPdf = async () => {
    setExportingPdf(true);
    setReportActionMsg(null);
    try {
      const filterDescParts: string[] = [];
      if (reportTypeFilter === "adicao") filterDescParts.push("Somente Adição");
      if (reportTypeFilter === "supressao") filterDescParts.push("Somente Supressão");
      if (reportSearch.trim()) filterDescParts.push(`Busca: "${reportSearch.trim()}"`);

      const outcome = await shareOrDownloadServicosReportPdf(
        {
          groups: filteredReportGroups,
          filtroResumo:
            filterDescParts.length > 0
              ? filterDescParts.join(" | ")
              : "Todos os selos com adição ou supressão",
        },
        true,
      );
      if (outcome === "shared") setReportActionMsg("PDF compartilhado com sucesso.");
      else if (outcome === "downloaded") setReportActionMsg("PDF gerado e baixado.");
    } finally {
      setExportingPdf(false);
    }
  };

  const handleExportCsv = () => {
    downloadServicosReportCsv(filteredReportGroups);
    setReportActionMsg("Planilha CSV exportada com sucesso.");
  };

  return (
    <div className="space-y-4">
      {/* Navegação interna: Pesquisa/Lançamentos vs Relatório */}
      <div className="grid grid-cols-2 gap-1.5 p-1 rounded-2xl bg-slate-200/70">
        <button
          type="button"
          onClick={() => setViewTab("pesquisa")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
            viewTab === "pesquisa"
              ? "bg-white text-slate-900 shadow-sm"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <Search className="w-4 h-4 text-[#176b4d]" />
          <span>Pesquisa e Lançamentos</span>
        </button>

        <button
          type="button"
          onClick={() => setViewTab("relatorio")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
            viewTab === "relatorio"
              ? "bg-white text-slate-900 shadow-sm"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <FileBarChart2 className="w-4 h-4 text-[#176b4d]" />
          <span>Relatório Adição / Supressão</span>
          {reportItems.length > 0 && (
            <span className="font-mono-tabular text-[11px] px-1.5 py-0.5 rounded-md bg-[#176b4d]/10 text-[#176b4d]">
              {reportItems.length}
            </span>
          )}
        </button>
      </div>
      {/* Identificação do responsável para registro automático do Log */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
        <div className="flex flex-col sm:flex-row sm:items-center gap-3 justify-between">
          <div className="flex items-start gap-2.5">
            <span className="w-9 h-9 rounded-xl bg-[#176b4d]/10 text-[#176b4d] flex items-center justify-center shrink-0 mt-0.5">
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

      {/* Banner de atualização do Apps Script (v2.5) — visível apenas para Administrador */}
      {canManageScript && (needsScriptUpdate || showScriptHelper) && (
        <section className="bg-amber-50 border border-amber-200 rounded-2xl p-4 space-y-3">
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
              <div className="space-y-1.5">
                <h3 className="text-sm font-bold text-amber-950">
                  Apps Script v2.5 (inclusão de novos serviços e espelho automático)
                </h3>
                <p className="text-xs text-amber-900 leading-relaxed">
                  A versão <strong>v2.5</strong> permite que novos serviços criados no aplicativo
                  sejam gravados automaticamente como novas linhas na aba{" "}
                  <strong>serviços selos</strong> do Google Sheets, além de sincronizar Adição,
                  Supressão, Data e Log sem sobrescrever fórmulas.
                </p>
                <ol className="text-[11px] text-amber-950/90 list-decimal pl-4 space-y-0.5">
                  <li>
                    Copie o código abaixo, abra <strong>Extensões &gt; Apps Script</strong> na
                    planilha, substitua tudo e salve.
                  </li>
                  <li>
                    Para manter a mesma URL: <strong>Implantar &gt; Gerenciar implantações &gt;
                    Editar (lápis) &gt; Versão: Nova versão &gt; Implantar</strong>.
                  </li>
                  <li>
                    Se você clicou em <em>Nova implantação</em>, cole a nova URL{" "}
                    <code className="font-mono-tabular">/exec</code> abaixo.
                  </li>
                </ol>
              </div>
            </div>
            {!needsScriptUpdate && (
              <button
                type="button"
                onClick={() => setShowScriptHelper(false)}
                aria-label="Fechar aviso"
                className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-amber-800 hover:bg-amber-100"
              >
                <X className="w-4 h-4" />
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void handleCopyScript()}
              className="min-h-[44px] px-4 py-2 rounded-xl bg-amber-900 hover:bg-amber-950 text-white text-xs font-semibold flex items-center gap-2 transition-colors"
            >
              {copiedCode ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
              <span>{copiedCode ? "Código v2.5 copiado!" : "Copiar Apps Script v2.5"}</span>
            </button>

            <button
              type="button"
              onClick={handleDownloadScript}
              className="min-h-[44px] px-3.5 py-2 rounded-xl bg-white border border-amber-300 hover:bg-amber-100/70 text-amber-950 text-xs font-semibold flex items-center gap-2 transition-colors"
            >
              <FileDown className="w-4 h-4" />
              <span>Baixar arquivo .gs</span>
            </button>

            <button
              type="button"
              onClick={() => void handleTestOrSwitchUrl(gasUrl)}
              disabled={testingUrl}
              className="min-h-[44px] px-3.5 py-2 rounded-xl bg-white border border-amber-300 hover:bg-amber-100/70 disabled:opacity-60 text-amber-950 text-xs font-semibold flex items-center gap-2 transition-colors"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${testingUrl ? "animate-spin" : ""}`} />
              <span>{testingUrl ? "Verificando..." : "Verificar versão atual"}</span>
            </button>
          </div>

          <div className="pt-2 border-t border-amber-200/80 space-y-2">
            <label
              htmlFor="ss-gas-url"
              className="flex items-center gap-1.5 text-[11px] font-semibold text-amber-950"
            >
              <Link2 className="w-3.5 h-3.5 text-amber-800" />
              <span>URL /exec conectada (cole aqui se criou uma Nova implantação)</span>
            </label>
            <div className="flex flex-col sm:flex-row gap-2">
              <input
                id="ss-gas-url"
                type="url"
                value={customGasUrl}
                onChange={(e) => setCustomGasUrl(e.target.value)}
                placeholder="https://script.google.com/macros/s/.../exec"
                className="flex-1 min-h-[44px] px-3 py-2 rounded-xl border border-amber-300 bg-white text-xs font-mono-tabular text-slate-900 focus:border-[#176b4d] focus:outline-none"
              />
              <button
                type="button"
                onClick={() => void handleTestOrSwitchUrl()}
                disabled={testingUrl}
                className="min-h-[44px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs font-semibold shrink-0"
              >
                {customGasUrl.trim() !== gasUrl ? "Testar e conectar URL" : "Testar URL"}
              </button>
            </div>
            {urlStatusMsg && (
              <p
                className={`text-xs font-medium rounded-lg px-3 py-2 border ${
                  urlStatusMsg.ok
                    ? "bg-emerald-50 border-emerald-200 text-emerald-900"
                    : "bg-red-50 border-red-200 text-red-900"
                }`}
              >
                {urlStatusMsg.text}
              </p>
            )}
          </div>
        </section>
      )}

      {viewTab === "pesquisa" && (
        <>
          {/* Modo de pesquisa cruzando aba Selos com aba serviços selos */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2.5">
              <h1 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
                <FileSpreadsheet className="w-5 h-5 text-[#176b4d] shrink-0" />
                <span>Pesquisa — Serviços Selos</span>
              </h1>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={openCreateModal}
                  className="min-h-[40px] px-3.5 py-2 rounded-xl bg-[#176b4d]/10 hover:bg-[#176b4d]/15 text-[#176b4d] text-xs font-bold flex items-center gap-1.5 transition-colors"
                >
                  <Plus className="w-4 h-4" />
                  <span>Incluir novo serviço</span>
                </button>
                {canManageScript && !showScriptHelper && !needsScriptUpdate && (
                  <button
                    type="button"
                    onClick={() => setShowScriptHelper(true)}
                    className="text-[11px] font-semibold text-slate-500 hover:text-slate-800 underline shrink-0 py-1"
                  >
                    Apps Script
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
                {areaSuggestions.map((area) => (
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
                    <span className="text-[11px] text-slate-500 shrink-0">
                      {area.construtora}
                    </span>
                  </button>
                ))}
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
                className="w-full min-h-[48px] px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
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
                            ? "bg-[#176b4d] text-white border-[#176b4d]"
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
                  className="w-full min-h-[48px] pl-10 pr-3.5 py-2.5 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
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
                            ? "bg-[#176b4d] text-white border-[#176b4d]"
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
            className="w-full min-h-[48px] px-4 py-3 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-70 text-white text-sm font-semibold flex items-center justify-center gap-2 transition-colors"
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

      {/* Resumo do cruzamento com aba Selos + Resultados */}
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
                {selosCruzadosAba.slice(0, 12).map((s) => (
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
                  </span>
                ))}
              </div>
            </div>
          )}

          {results.length > 0 && (
            <div className="bg-white border border-slate-200 rounded-2xl p-3.5 shadow-sm flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <span className="w-9 h-9 rounded-xl bg-[#176b4d]/10 text-[#176b4d] flex items-center justify-center shrink-0">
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
                <span className="text-[10px] font-bold text-[#176b4d] bg-[#176b4d]/5 border border-[#176b4d]/20 rounded px-2 py-0.5 font-mono-tabular shrink-0">
                  Col {detectedCols.proprietarioCol}
                </span>
              )}
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 px-1">
            <h2 className="text-sm font-bold text-slate-800">
              {results.length === 0
                ? `Nenhum item encontrado em "${sheetNameFound}"`
                : resultFilter.trim()
                  ? `${filteredResults.length} de ${results.length} itens filtrados`
                  : totalEncontrados > results.length
                    ? `Exibindo ${results.length} de ${totalEncontrados} itens`
                    : `${results.length} ${
                        results.length === 1 ? "item encontrado" : "itens encontrados"
                      }`}
            </h2>
            {detectedCols && (
              <span className="text-[11px] text-slate-500 font-mono-tabular">
                Escrita: Adição {detectedCols.adicaoCol} · Supressão{" "}
                {detectedCols.supressaoCol} · Data {detectedCols.dataCol} · Log{" "}
                {detectedCols.logCol}
              </span>
            )}
          </div>

          {results.length > 1 && (
            <div className="relative">
              <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={resultFilter}
                onChange={(e) => setResultFilter(e.target.value)}
                placeholder="Filtrar resultados por proprietário, selo ou descrição..."
                className="w-full min-h-[44px] pl-10 pr-9 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#176b4d] focus:outline-none text-xs text-slate-900"
              />
              {resultFilter && (
                <button
                  type="button"
                  onClick={() => setResultFilter("")}
                  aria-label="Limpar filtro"
                  className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[32px] min-w-[32px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          )}

          {filteredResults.length === 0 ? (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-3">
              <div className="space-y-1.5">
                <p className="text-sm font-semibold text-slate-800">
                  {results.length > 0
                    ? "Nenhum item corresponde ao filtro digitado"
                    : "Nenhum serviço encontrado na planilha para este filtro"}
                </p>
                <p className="text-xs text-slate-500 leading-relaxed">
                  {results.length > 0
                    ? "Limpe o campo de filtro acima para voltar a ver todos os itens encontrados."
                    : "Se este serviço não consta inicialmente na planilha, você pode incluí-lo agora com adição/supressão."}
                </p>
              </div>
              {results.length === 0 && (
                <button
                  type="button"
                  onClick={openCreateModal}
                  className="min-h-[44px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold inline-flex items-center gap-2 transition-colors"
                >
                  <Plus className="w-4 h-4" />
                  <span>Incluir serviço neste selo</span>
                </button>
              )}
            </div>
          ) : (
            <div className="space-y-3">
              {filteredResults.map((item) => {
                const campos = [item.colM, item.colO, item.colP, item.colQ];
                return (
                  <article
                    key={item.id || item.rowNumber}
                    className="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm space-y-3.5"
                  >
                    {/* Status do cruzamento com a aba Selos */}
                    <div className="flex flex-wrap items-center justify-between gap-2">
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

                    {/* Grid 2x2 com colunas M, O, P, Q */}
                    <div className="grid grid-cols-2 gap-2.5">
                      {campos.map((campo) => (
                        <div
                          key={campo.coluna}
                          className="rounded-xl bg-slate-50 border border-slate-200/80 p-3 min-w-0"
                        >
                          <div className="flex items-center justify-between gap-1.5 mb-1">
                            <span className="text-[11px] font-semibold text-slate-500 truncate">
                              {campo.titulo}
                            </span>
                            <span className="text-[10px] font-bold text-slate-500 bg-white border border-slate-200 rounded px-1.5 py-0.5 font-mono-tabular shrink-0">
                              {campo.coluna}
                            </span>
                          </div>
                          <p className="text-sm font-bold text-slate-900 font-mono-tabular break-words">
                            {campo.valorFormatado || "—"}
                          </p>
                        </div>
                      ))}
                    </div>

                    {/* Adição, Supressão, Data e Log */}
                    <div className="rounded-xl bg-[#f4f6f5] border border-slate-200/80 p-3 space-y-2">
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

                    {/* Botão de lançamento */}
                    <button
                      type="button"
                      onClick={() => openEditModal(item)}
                      className="w-full min-h-[46px] px-4 py-2.5 rounded-xl bg-[#176b4d]/10 hover:bg-[#176b4d]/15 active:bg-[#176b4d]/20 text-[#176b4d] text-sm font-bold flex items-center justify-center gap-2 transition-colors"
                    >
                      <PlusCircle className="w-4 h-4" />
                      <span>Lançar adição / supressão</span>
                    </button>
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
        <section className="space-y-4">
          {/* Cabeçalho e Ações do Relatório */}
          <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div>
                <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
                  <FileBarChart2 className="w-5 h-5 text-[#176b4d]" />
                  <span>Relatório de Adição e Supressão por Selo</span>
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Lista todos os selos que tiveram adição ou supressão (incluindo serviços lançados pelo app offline/online).
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => void handleExportPdf()}
                  disabled={exportingPdf || filteredReportGroups.length === 0}
                  className="min-h-[42px] px-3.5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5"
                >
                  <Share2 className="w-3.5 h-3.5" />
                  <span>{exportingPdf ? "Gerando PDF..." : "Compartilhar / PDF"}</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportCsv}
                  disabled={filteredReportGroups.length === 0}
                  className="min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5"
                >
                  <FileDown className="w-3.5 h-3.5 text-[#176b4d]" />
                  <span>Exportar CSV</span>
                </button>
              </div>
            </div>

            {/* Filtros */}
            <div className="flex flex-col sm:flex-row gap-2.5">
              <div className="relative flex-1">
                <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={reportSearch}
                  onChange={(e) => setReportSearch(e.target.value)}
                  placeholder="Filtrar por selo, localização, poligonal, proprietário ou serviço..."
                  className="w-full min-h-[44px] pl-10 pr-9 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-xs text-slate-900"
                />
                {reportSearch && (
                  <button
                    type="button"
                    onClick={() => setReportSearch("")}
                    aria-label="Limpar busca do relatório"
                    className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[32px] min-w-[32px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>

              <div className="grid grid-cols-3 gap-1 p-1 rounded-xl bg-slate-100 shrink-0">
                {(
                  [
                    { id: "todos", label: "Todos" },
                    { id: "adicao", label: "Adição" },
                    { id: "supressao", label: "Supressão" },
                  ] as const
                ).map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setReportTypeFilter(opt.id)}
                    className={`min-h-[36px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                      reportTypeFilter === opt.id
                        ? "bg-white text-slate-900 shadow-sm"
                        : "text-slate-600 hover:text-slate-900"
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            {reportActionMsg && (
              <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2 text-xs text-emerald-900 font-medium flex items-center gap-2">
                <Check className="w-4 h-4 text-emerald-700 shrink-0" />
                <span>{reportActionMsg}</span>
              </div>
            )}
          </div>

          {/* KPIs */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <div className="bg-white rounded-2xl border border-slate-200 p-3.5">
              <span className="text-[11px] font-semibold text-slate-500 block">
                Selos alterados
              </span>
              <span className="text-xl font-bold text-slate-900 font-mono-tabular">
                {reportTotals.selos}
              </span>
            </div>
            <div className="bg-white rounded-2xl border border-slate-200 p-3.5">
              <span className="text-[11px] font-semibold text-slate-500 block">
                Serviços alterados
              </span>
              <span className="text-xl font-bold text-slate-900 font-mono-tabular">
                {reportTotals.servicos}
              </span>
            </div>
            <div className="bg-white rounded-2xl border border-emerald-200 p-3.5">
              <span className="text-[11px] font-semibold text-emerald-700 block">
                Total Adição
              </span>
              <span className="text-xl font-bold text-emerald-800 font-mono-tabular">
                +{formatNumInputDisplay(reportTotals.adicao)}
              </span>
            </div>
            <div className="bg-white rounded-2xl border border-amber-200 p-3.5">
              <span className="text-[11px] font-semibold text-amber-700 block">
                Total Supressão
              </span>
              <span className="text-xl font-bold text-amber-800 font-mono-tabular">
                -{formatNumInputDisplay(reportTotals.supressao)}
              </span>
            </div>
          </div>

          {/* Lista agrupada por selo */}
          {reportLoading ? (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando alterações registradas...
            </div>
          ) : filteredReportGroups.length === 0 ? (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-2">
              <p className="text-sm font-semibold text-slate-800">
                Nenhum selo com adição ou supressão encontrada
              </p>
              <p className="text-xs text-slate-500">
                Lance uma adição ou supressão na aba de pesquisa ou inclua um novo serviço para aparecer neste relatório.
              </p>
            </div>
          ) : (
            <div className="space-y-3">
              {filteredReportGroups.map((group) => (
                <article
                  key={group.key}
                  className="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm space-y-3"
                >
                  <div className="flex flex-wrap items-start justify-between gap-2 pb-2.5 border-b border-slate-100">
                    <div>
                      <div className="flex items-center gap-2 flex-wrap">
                        <span className="px-2.5 py-0.5 rounded-lg bg-[#176b4d]/10 text-[#176b4d] text-xs font-bold font-mono-tabular">
                          Selo {group.numeroSelo}
                        </span>
                        <h3 className="text-sm font-bold text-slate-900">
                          {group.localizacao} · Poligonal {group.poligonal}
                        </h3>
                      </div>
                      <p className="text-xs text-slate-500 mt-1">
                        Proprietário: {group.proprietario || "Não informado"}
                      </p>
                    </div>
                    <div className="flex items-center gap-2 text-xs font-bold font-mono-tabular">
                      <span className="px-2 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800">
                        Adição: +{formatNumInputDisplay(group.totalAdicao)}
                      </span>
                      <span className="px-2 py-1 rounded-lg bg-amber-50 border border-amber-200 text-amber-800">
                        Supressão: -{formatNumInputDisplay(group.totalSupressao)}
                      </span>
                    </div>
                  </div>

                  <div className="divide-y divide-slate-100">
                    {group.itens.map((item) => (
                      <div
                        key={item.id || item.rowNumber}
                        className="py-2.5 first:pt-0 last:pb-0 flex flex-col sm:flex-row sm:items-center justify-between gap-2"
                      >
                        <div className="min-w-0 space-y-1">
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <span className="text-xs font-bold text-slate-900">
                              {[item.colM.valorFormatado, item.colO.valorFormatado]
                                .filter(Boolean)
                                .join(" · ") || "Serviço"}
                            </span>
                            <span
                              className={`text-[10px] font-semibold px-1.5 py-0.5 rounded border ${
                                item.rowNumber > 0
                                  ? "bg-slate-50 border-slate-200 text-slate-600"
                                  : "bg-emerald-50 border-emerald-200 text-emerald-800"
                              }`}
                            >
                              {item.rowNumber > 0
                                ? `Planilha · Linha ${item.rowNumber}`
                                : "Incluído no app"}
                            </span>
                            {item._pending && (
                              <span className="text-[10px] font-semibold text-amber-700">
                                · Na fila
                              </span>
                            )}
                          </div>
                          {item.logRegistro && (
                            <p className="text-[11px] text-slate-500 break-words">
                              {item.logRegistro.split(/\r?\n/)[0]}
                            </p>
                          )}
                        </div>

                        <div className="flex items-center gap-2 shrink-0">
                          <span className="text-xs font-bold text-emerald-800 font-mono-tabular">
                            +{formatNumInputDisplay(item.adicao)}
                          </span>
                          <span className="text-xs font-bold text-amber-800 font-mono-tabular">
                            -{formatNumInputDisplay(item.supressao)}
                          </span>
                          <button
                            type="button"
                            onClick={() => openEditModal(item)}
                            className="min-h-[36px] px-2.5 py-1 rounded-lg border border-slate-200 hover:bg-slate-50 text-slate-700 text-xs font-semibold flex items-center gap-1"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                            <span>Editar</span>
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                </article>
              ))}
            </div>
          )}
        </section>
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

            <form onSubmit={(e) => void handleCreateService(e)} className="space-y-3">
              <div>
                <label
                  htmlFor="create-loc"
                  className="block text-xs font-semibold text-slate-700 mb-1"
                >
                  Localização *
                </label>
                <input
                  id="create-loc"
                  type="text"
                  list="create-loc-options"
                  value={newLocalizacao}
                  onChange={(e) => setNewLocalizacao(e.target.value)}
                  placeholder="Ex.: Mustardinha"
                  className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                />
                <datalist id="create-loc-options">
                  {areas.map((a) => (
                    <option key={a.id} value={a.nome} />
                  ))}
                </datalist>
              </div>

              <div className="grid grid-cols-2 gap-3">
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
                    onChange={(e) => setNewPoligonal(e.target.value)}
                    placeholder="Ex.: 1"
                    className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                  />
                </div>
                <div>
                  <label
                    htmlFor="create-selo"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    Número do selo *
                  </label>
                  <input
                    id="create-selo"
                    type="text"
                    value={newNumeroSelo}
                    onChange={(e) => setNewNumeroSelo(e.target.value)}
                    placeholder="Ex.: J2"
                    className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                  />
                </div>
              </div>

              <div>
                <label
                  htmlFor="create-prop"
                  className="block text-xs font-semibold text-slate-700 mb-1"
                >
                  Proprietário (opcional)
                </label>
                <input
                  id="create-prop"
                  type="text"
                  value={newProprietario}
                  onChange={(e) => setNewProprietario(e.target.value)}
                  placeholder="Nome do morador/proprietário..."
                  className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                />
              </div>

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
                      className="w-full min-h-[46px] pl-3.5 pr-10 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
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
                    <div className="absolute z-30 left-0 right-0 mt-1 bg-white border border-slate-200 rounded-xl shadow-lg max-h-52 overflow-y-auto divide-y divide-slate-100">
                      {filteredTipoSuggestions.map((entry) => (
                        <button
                          key={entry.tipoNorm}
                          type="button"
                          onClick={() => {
                            setNewTipoServico(entry.tipo);
                            setShowTipoDropdown(false);
                            const currentDescNorm = normalizeArea(newServico);
                            const stillMatches =
                              currentDescNorm &&
                              entry.descricoes.some(
                                (d) => normalizeArea(d.descricao) === currentDescNorm,
                              );
                            if (!stillMatches) {
                              setNewServico("");
                            }
                            setShowServicoDropdown(true);
                          }}
                          className="w-full text-left px-3.5 py-2.5 min-h-[42px] hover:bg-emerald-50/60 active:bg-emerald-100 flex items-center justify-between gap-2"
                        >
                          <span className="text-sm font-medium text-slate-900 truncate">
                            {entry.tipo}
                          </span>
                          <span className="text-[11px] text-slate-500 shrink-0 font-mono-tabular">
                            {entry.count} {entry.count === 1 ? "serviço" : "serviços"}
                          </span>
                        </button>
                      ))}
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
                      <span className="text-[11px] font-medium text-[#176b4d]">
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
                      className="w-full min-h-[46px] pl-3.5 pr-10 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                    />
                    {newServico && (
                      <button
                        type="button"
                        aria-label="Limpar descrição do serviço"
                        onClick={() => {
                          setNewServico("");
                          setShowServicoDropdown(true);
                        }}
                        className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    )}
                  </div>

                  {showServicoDropdown && filteredServicoSuggestions.length > 0 && (
                    <div className="absolute z-30 left-0 right-0 mt-1 bg-white border border-slate-200 rounded-xl shadow-lg max-h-56 overflow-y-auto divide-y divide-slate-100">
                      {filteredServicoSuggestions.map((item, idx) => (
                        <button
                          key={`${item.tipo}-${item.descricao}-${idx}`}
                          type="button"
                          onClick={() => {
                            setNewServico(item.descricao);
                            if (!newTipoServico.trim() && item.tipo) {
                              setNewTipoServico(item.tipo);
                            }
                            setShowServicoDropdown(false);
                          }}
                          className="w-full text-left px-3.5 py-2.5 min-h-[42px] hover:bg-emerald-50/60 active:bg-emerald-100 flex items-center justify-between gap-2"
                        >
                          <span className="text-sm font-medium text-slate-900">
                            {item.descricao}
                          </span>
                          {!selectedTipoBucket && item.tipo && (
                            <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 shrink-0">
                              {item.tipo}
                            </span>
                          )}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label
                    htmlFor="create-qtd"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    Qtd prevista (Col P)
                  </label>
                  <input
                    id="create-qtd"
                    type="text"
                    inputMode="decimal"
                    value={newQuantidade}
                    onChange={(e) => setNewQuantidade(e.target.value)}
                    className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
                </div>
                <div>
                  <label
                    htmlFor="create-total"
                    className="block text-xs font-semibold text-slate-700 mb-1"
                  >
                    Total previsto (Col Q)
                  </label>
                  <input
                    id="create-total"
                    type="text"
                    inputMode="decimal"
                    value={newTotal}
                    onChange={(e) => setNewTotal(e.target.value)}
                    className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label
                    htmlFor="create-adicao"
                    className="block text-xs font-semibold text-emerald-800 mb-1"
                  >
                    Adição inicial
                  </label>
                  <input
                    id="create-adicao"
                    type="text"
                    inputMode="decimal"
                    value={newAdicao}
                    onChange={(e) => setNewAdicao(e.target.value)}
                    placeholder="0"
                    className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-emerald-300 bg-emerald-50/40 focus:bg-white focus:border-[#176b4d] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
                </div>
                <div>
                  <label
                    htmlFor="create-supressao"
                    className="block text-xs font-semibold text-amber-800 mb-1"
                  >
                    Supressão inicial
                  </label>
                  <input
                    id="create-supressao"
                    type="text"
                    inputMode="decimal"
                    value={newSupressao}
                    onChange={(e) => setNewSupressao(e.target.value)}
                    placeholder="0"
                    className="w-full min-h-[46px] px-3.5 py-2 rounded-xl border border-amber-300 bg-amber-50/40 focus:bg-white focus:border-[#176b4d] focus:outline-none text-sm font-mono-tabular text-slate-900"
                  />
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
                  className="w-full min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                />
              </div>

              {createError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-900">
                  {createError}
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
                  disabled={creatingService}
                  className="min-h-[48px] px-4 py-2.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-70 text-white text-sm font-semibold flex items-center justify-center gap-2"
                >
                  <Plus className="w-4 h-4" />
                  <span>{creatingService ? "Salvando..." : "Incluir serviço"}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
