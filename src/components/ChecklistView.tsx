import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Building2,
  Check,
  CheckCircle2,
  ChevronRight,
  Clock,
  Edit3,
  MapPin,
  Minus,
  Plus,
  Search,
  Tag,
  Trash2,
  Users,
  X,
} from "lucide-react";
import type { AreaItem, PoligonalItem, SeloItem } from "../types/checklist";
import {
  daysElapsedLabel,
  formatDateBR,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  todayIsoDate,
} from "../services/checklistClient";
import { getConstrutoraTheme } from "../utils/construtoraTheme";
import { searchGlobalSelos } from "../utils/globalSealSearch";

interface ChecklistViewProps {
  areas: AreaItem[];
  construtoras: string[];
  poligonaisPorArea: Record<string, string[]>;
  poligonaisDetalhadas?: PoligonalItem[];
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  isConnected: boolean;
  onRefreshPoligonais: (localizacao: string) => Promise<void>;
  onRefreshSelos: (localizacao: string, poligonal: string) => Promise<void>;
  onCreateCadastro: (payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => Promise<void>;
  onEditCadastro: (payload: {
    area_id: string;
    localizacao_original: string;
    poligonal_original: string;
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => Promise<void>;
  onRegistrarVistoria: (payload: {
    localizacao: string;
    poligonal: string;
    data_visitoria: string;
    efetivo: number;
  }) => Promise<void>;
  onCriarSelo: (payload: {
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
  }) => Promise<void>;
  onAtualizarSelo: (
    selo: SeloItem,
    payload: { data_inicio: string; data_fim: string | null; pendencia: string },
  ) => Promise<void>;
  onExcluirSelo: (selo: SeloItem) => Promise<void>;
  onSearchFocusChange?: (active: boolean) => void;
  canManageCadastrosAndDeletes?: boolean;
}

export const ChecklistView: React.FC<ChecklistViewProps> = ({
  areas,
  construtoras,
  poligonaisPorArea,
  poligonaisDetalhadas = [],
  selosEmAndamento,
  selosTodos,
  isConnected,
  onRefreshPoligonais,
  onRefreshSelos,
  onCreateCadastro,
  onEditCadastro,
  onRegistrarVistoria,
  onCriarSelo,
  onAtualizarSelo,
  onExcluirSelo,
  onSearchFocusChange,
  canManageCadastrosAndDeletes = true,
}) => {
  const [mode, setMode] = useState<"pesquisar" | "cadastrar">("pesquisar");

  // Search / selection state
  const [locQuery, setLocQuery] = useState("");
  const [showSuggestions, setShowSuggestions] = useState(false);
  const searchBoxRef = useRef<HTMLDivElement>(null);
  const [globalSealQuery, setGlobalSealQuery] = useState("");
  const [showGlobalSealSuggestions, setShowGlobalSealSuggestions] = useState(false);
  const [globalSealHint, setGlobalSealHint] = useState<string | null>(null);
  const globalSealBoxRef = useRef<HTMLDivElement>(null);
  const [selectedLocalizacao, setSelectedLocalizacao] = useState("");
  const [selectedPoligonal, setSelectedPoligonal] = useState("");

  // Cadastrar novo local/poligonal state
  const [cadLocalizacao, setCadLocalizacao] = useState("");
  const [cadPoligonal, setCadPoligonal] = useState("");
  const [cadConstrutora, setCadConstrutora] = useState("");
  const [cadQtdPrevistos, setCadQtdPrevistos] = useState("");
  const [cadFeedback, setCadFeedback] = useState<{ type: "ok" | "err"; text: string } | null>(null);

  // Edit cadastro modal state
  const [editingCadastro, setEditingCadastro] = useState(false);
  const [editLoc, setEditLoc] = useState("");
  const [editPoly, setEditPoly] = useState("");
  const [editComp, setEditComp] = useState("");
  const [editQtdPrevistos, setEditQtdPrevistos] = useState("");
  const [editError, setEditError] = useState("");

  // Vistoria state
  const [dataVistoria, setDataVistoria] = useState(todayIsoDate);
  const [efetivo, setEfetivo] = useState<string>("4");
  const [vistoriaMsg, setVistoriaMsg] = useState<string | null>(null);

  // Novo selo state
  const [novoSeloNumero, setNovoSeloNumero] = useState("");
  const [novoSeloInicio, setNovoSeloInicio] = useState(todayIsoDate);
  const [seloFilter, setSeloFilter] = useState("");
  const [sealSort, setSealSort] = useState<"tempo-desc" | "tempo-asc" | "alfabetica">("tempo-desc");
  const [visibleSealCount, setVisibleSealCount] = useState(10);
  const [seloMsg, setSeloMsg] = useState<{ type: "ok" | "err"; text: string } | null>(null);

  // Edit / Finish selo drawer state
  const [activeSeal, setActiveSeal] = useState<SeloItem | null>(null);
  const [sealInicio, setSealInicio] = useState("");
  const [sealFim, setSealFim] = useState("");
  const [sealPendencia, setSealPendencia] = useState("");
  const [sealModalError, setSealModalError] = useState("");
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [deletingSeloId, setDeletingSeloId] = useState<string | null>(null);

  // Instant 0ms local filtering of areas with prefix, word-boundary, and multi-token ranking
  const areaSuggestions = useMemo(() => {
    const q = normalizeArea(locQuery);
    const isShowingAllOnFocus =
      !q || (selectedLocalizacao && q === normalizeArea(selectedLocalizacao));
    if (isShowingAllOnFocus) {
      return [...areas]
        .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }))
        .slice(0, 15);
    }
    const tokens = q.split(" ").filter(Boolean);
    return areas
      .map((a) => {
        const nameKey = normalizeArea(a.nome);
        const compKey = normalizeArea(a.construtora);
        const words = nameKey.split(" ");
        let score = 99;
        if (nameKey === q) score = 0;
        else if (nameKey.startsWith(q)) score = 1;
        else if (words.some((w) => w.startsWith(q))) score = 2;
        else if (nameKey.includes(q)) score = 3;
        else if (tokens.length > 1 && tokens.every((t) => nameKey.includes(t))) score = 4;
        else if (compKey.includes(q)) score = 5;
        return { area: a, score };
      })
      .filter((item) => item.score < 99)
      .sort(
        (a, b) =>
          a.score - b.score ||
          a.area.nome.localeCompare(b.area.nome, "pt-BR", { sensitivity: "base" }),
      )
      .slice(0, 15)
      .map((item) => item.area);
  }, [areas, locQuery, selectedLocalizacao]);

  const allSelosForGlobalSearch = useMemo(
    () => (selosTodos && selosTodos.length > 0 ? selosTodos : selosEmAndamento),
    [selosTodos, selosEmAndamento],
  );

  const globalSealMatches = useMemo(
    () =>
      searchGlobalSelos({
        query: globalSealQuery,
        selos: allSelosForGlobalSearch,
        areas,
        limit: 20,
      }),
    [globalSealQuery, allSelosForGlobalSearch, areas],
  );

  const hasExactAreaMatch = useMemo(() => {
    const q = normalizeArea(locQuery);
    if (!q) return true;
    return areas.some((a) => normalizeArea(a.nome) === q);
  }, [areas, locQuery]);

  const selectedArea = useMemo(() => {
    const key = normalizeArea(selectedLocalizacao);
    if (!key) return null;
    return areas.find((a) => normalizeArea(a.nome) === key) || null;
  }, [areas, selectedLocalizacao]);

  const selectedAreaTheme = useMemo(
    () => getConstrutoraTheme(selectedArea?.construtora),
    [selectedArea?.construtora],
  );

  const availablePoligonais = useMemo(() => {
    const key = normalizeArea(selectedLocalizacao);
    if (!key) return [];
    const fromArea = poligonaisPorArea[key] || [];
    const seen = new Map<string, string>();
    for (const p of fromArea) {
      const clean = String(p || "").trim();
      const pk = normalizeText(clean);
      if (clean && !seen.has(pk)) seen.set(pk, clean);
    }
    for (const s of selosEmAndamento) {
      if (normalizeArea(s.localizacao) !== key) continue;
      const clean = String(s.poligonal || "").trim();
      const pk = normalizeText(clean);
      if (clean && !seen.has(pk)) seen.set(pk, clean);
    }
    return Array.from(seen.values()).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
    );
  }, [poligonaisPorArea, selosEmAndamento, selectedLocalizacao]);

  const openCountByPoligonal = useMemo(() => {
    const counts = new Map<string, number>();
    const areaKey = normalizeArea(selectedLocalizacao);
    if (!areaKey) return counts;
    for (const s of selosEmAndamento) {
      if (s.status !== "em_andamento") continue;
      if (normalizeArea(s.localizacao) !== areaKey) continue;
      const pk = normalizeText(s.poligonal);
      counts.set(pk, (counts.get(pk) || 0) + 1);
    }
    return counts;
  }, [selosEmAndamento, selectedLocalizacao]);

  const filteredSelos = useMemo(() => {
    if (!selectedLocalizacao || !selectedPoligonal) return [];
    const areaKey = normalizeArea(selectedLocalizacao);
    const polyKey = normalizeText(selectedPoligonal);
    const sealQuery = normalizeSeal(seloFilter);
    const matched = selosEmAndamento.filter((s) => {
      if (s.status !== "em_andamento") return false;
      if (normalizeArea(s.localizacao) !== areaKey) return false;
      if (normalizeText(s.poligonal) !== polyKey) return false;
      if (sealQuery && !normalizeSeal(s.numero_selo).includes(sealQuery)) return false;
      return true;
    });
    return [...matched].sort((a, b) => {
      const byNumber = a.numero_selo.localeCompare(b.numero_selo, "pt-BR", {
        numeric: true,
        sensitivity: "base",
      });
      if (sealSort === "alfabetica") return byNumber;
      const byStart = a.data_inicio.localeCompare(b.data_inicio);
      return (sealSort === "tempo-asc" ? -byStart : byStart) || byNumber;
    });
  }, [selosEmAndamento, selectedLocalizacao, selectedPoligonal, seloFilter, sealSort]);

  const qtdPrevistosByPoligonal = useMemo(() => {
    const map = new Map<string, number | null>();
    const areaKey = normalizeArea(selectedLocalizacao);
    if (!areaKey) return map;
    for (const p of poligonaisDetalhadas) {
      if (normalizeArea(p.localizacao) !== areaKey) continue;
      const pk = normalizeText(p.poligonal);
      const val =
        p.qtd_selos_previstos !== null &&
        p.qtd_selos_previstos !== undefined &&
        Number.isFinite(Number(p.qtd_selos_previstos))
          ? Math.max(0, Math.round(Number(p.qtd_selos_previstos)))
          : null;
      map.set(pk, val);
    }
    return map;
  }, [poligonaisDetalhadas, selectedLocalizacao]);

  const selectedPoligonalPrevistos = useMemo(() => {
    if (!selectedPoligonal) return null;
    return qtdPrevistosByPoligonal.get(normalizeText(selectedPoligonal)) ?? null;
  }, [qtdPrevistosByPoligonal, selectedPoligonal]);

  const totalOpenSelosCount = useMemo(() => {
    if (!selectedLocalizacao || !selectedPoligonal) return 0;
    const areaKey = normalizeArea(selectedLocalizacao);
    const polyKey = normalizeText(selectedPoligonal);
    return selosEmAndamento.filter(
      (s) =>
        s.status === "em_andamento" &&
        normalizeArea(s.localizacao) === areaKey &&
        normalizeText(s.poligonal) === polyKey,
    ).length;
  }, [selosEmAndamento, selectedLocalizacao, selectedPoligonal]);

  const totalFinalizadosPoligonalCount = useMemo(() => {
    if (!selectedLocalizacao || !selectedPoligonal) return 0;
    const areaKey = normalizeArea(selectedLocalizacao);
    const polyKey = normalizeText(selectedPoligonal);
    const list = selosTodos || selosEmAndamento;
    return list.filter(
      (s) =>
        s.status === "finalizado" &&
        normalizeArea(s.localizacao) === areaKey &&
        normalizeText(s.poligonal) === polyKey,
    ).length;
  }, [selosTodos, selosEmAndamento, selectedLocalizacao, selectedPoligonal]);

  // Background refresh when location or polygon changes (non-blocking)
  useEffect(() => {
    if (!selectedLocalizacao || !isConnected) return;
    void onRefreshPoligonais(selectedLocalizacao);
  }, [selectedLocalizacao, isConnected, onRefreshPoligonais]);

  useEffect(() => {
    setConfirmDeleteId(null);
    if (!selectedLocalizacao || !selectedPoligonal || !isConnected) return;
    void onRefreshSelos(selectedLocalizacao, selectedPoligonal);
  }, [selectedLocalizacao, selectedPoligonal, isConnected, onRefreshSelos]);

  useEffect(() => {
    onSearchFocusChange?.(showSuggestions || showGlobalSealSuggestions);
    return () => onSearchFocusChange?.(false);
  }, [showSuggestions, showGlobalSealSuggestions, onSearchFocusChange]);

  useEffect(() => {
    if (!showSuggestions) return;
    const handlePointerDown = (event: PointerEvent) => {
      if (searchBoxRef.current && !searchBoxRef.current.contains(event.target as Node)) {
        setShowSuggestions(false);
      }
    };
    document.addEventListener("pointerdown", handlePointerDown);
    return () => document.removeEventListener("pointerdown", handlePointerDown);
  }, [showSuggestions]);

  useEffect(() => {
    if (!showGlobalSealSuggestions) return;
    const handlePointerDown = (event: PointerEvent) => {
      if (globalSealBoxRef.current && !globalSealBoxRef.current.contains(event.target as Node)) {
        setShowGlobalSealSuggestions(false);
      }
    };
    document.addEventListener("pointerdown", handlePointerDown);
    return () => document.removeEventListener("pointerdown", handlePointerDown);
  }, [showGlobalSealSuggestions]);

  const handleSelectArea = (area: AreaItem) => {
    const areaKey = normalizeArea(area.nome);
    setSelectedLocalizacao(area.nome);
    setLocQuery(area.nome);
    setShowSuggestions(false);
    setSeloFilter("");
    const knownPolys = new Set<string>();
    (poligonaisPorArea[areaKey] || []).forEach((p) => {
      const c = String(p || "").trim();
      if (c) knownPolys.add(c);
    });
    selosEmAndamento.forEach((s) => {
      if (normalizeArea(s.localizacao) === areaKey && String(s.poligonal || "").trim()) {
        knownPolys.add(String(s.poligonal).trim());
      }
    });
    const polys = Array.from(knownPolys);
    if (polys.length === 1) {
      setSelectedPoligonal(polys[0]);
    } else if (!polys.some((p) => normalizeText(p) === normalizeText(selectedPoligonal))) {
      setSelectedPoligonal("");
    }
  };

  const handleSelectGlobalSelo = (selo: SeloItem) => {
    const areaKey = normalizeArea(selo.localizacao);
    const matchedArea = areas.find((a) => normalizeArea(a.nome) === areaKey);
    const resolvedLoc = matchedArea?.nome || selo.localizacao;

    const knownPolys = poligonaisPorArea[areaKey] || [];
    const matchedPoly = knownPolys.find(
      (p) => normalizeText(p) === normalizeText(selo.poligonal),
    );
    const resolvedPoly = matchedPoly || selo.poligonal;

    setSelectedLocalizacao(resolvedLoc);
    setLocQuery(resolvedLoc);
    setSelectedPoligonal(resolvedPoly);
    setShowSuggestions(false);
    setShowGlobalSealSuggestions(false);
    setGlobalSealHint(null);
    setGlobalSealQuery("");
    setVisibleSealCount(10);

    if (selo.status === "em_andamento") {
      setSeloFilter(selo.numero_selo);
    } else {
      setSeloFilter("");
      openSealModal(selo, false);
    }
  };

  const handleCreateCadastroSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setCadFeedback(null);
    const loc = cadLocalizacao.trim();
    const poly = cadPoligonal.trim();
    const comp = cadConstrutora.trim();
    const rawPrev = cadQtdPrevistos.trim();
    let parsedPrev: number | null = null;
    if (rawPrev !== "") {
      const num = Number(rawPrev);
      if (!Number.isInteger(num) || num < 0) {
        setCadFeedback({
          type: "err",
          text: "Informe um número inteiro maior ou igual a zero na quantidade prevista.",
        });
        return;
      }
      parsedPrev = num;
    }
    if (!loc || !poly || !comp) {
      setCadFeedback({ type: "err", text: "Preencha localização, poligonal e construtora." });
      return;
    }
    try {
      await onCreateCadastro({
        localizacao: loc,
        poligonal: poly,
        construtora: comp,
        qtd_selos_previstos: parsedPrev,
      });
      setSelectedLocalizacao(loc);
      setLocQuery(loc);
      setSelectedPoligonal(poly);
      setCadPoligonal("");
      setCadQtdPrevistos("");
      setCadFeedback({ type: "ok", text: `${loc} · ${poly} salvo e pronto para lançamento.` });
      setMode("pesquisar");
    } catch (err) {
      setCadFeedback({
        type: "err",
        text: err instanceof Error ? err.message : "Não foi possível salvar o cadastro.",
      });
    }
  };

  const openEditCadastro = () => {
    if (!selectedArea || !selectedPoligonal) return;
    setEditLoc(selectedArea.nome);
    setEditPoly(selectedPoligonal);
    setEditComp(selectedArea.construtora);
    const curPrev = qtdPrevistosByPoligonal.get(normalizeText(selectedPoligonal));
    setEditQtdPrevistos(curPrev !== null && curPrev !== undefined ? String(curPrev) : "");
    setEditError("");
    setEditingCadastro(true);
  };

  const handleEditCadastroSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedArea) return;
    if (!editLoc.trim() || !editPoly.trim() || !editComp.trim()) {
      setEditError("Preencha todos os campos.");
      return;
    }
    const rawPrev = editQtdPrevistos.trim();
    let parsedPrev: number | null = null;
    if (rawPrev !== "") {
      const num = Number(rawPrev);
      if (!Number.isInteger(num) || num < 0) {
        setEditError("A quantidade prevista de selos deve ser um número inteiro maior ou igual a zero.");
        return;
      }
      parsedPrev = num;
    }
    try {
      await onEditCadastro({
        area_id: selectedArea.id,
        localizacao_original: selectedArea.nome,
        poligonal_original: selectedPoligonal,
        localizacao: editLoc.trim(),
        poligonal: editPoly.trim(),
        construtora: editComp.trim(),
        qtd_selos_previstos: parsedPrev,
      });
      setSelectedLocalizacao(editLoc.trim());
      setLocQuery(editLoc.trim());
      setSelectedPoligonal(editPoly.trim());
      setEditingCadastro(false);
    } catch (err) {
      setEditError(err instanceof Error ? err.message : "Erro ao atualizar cadastro.");
    }
  };

  const stepEfetivo = (delta: number) => {
    const current = parseInt(efetivo, 10);
    const base = Number.isFinite(current) ? current : 0;
    const next = Math.max(1, Math.min(999, base + delta));
    setEfetivo(String(next));
  };

  const handleVistoriaSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setVistoriaMsg(null);
    if (!selectedLocalizacao || !selectedPoligonal) return;
    const parsedEfetivo = Number(efetivo);
    if (!Number.isInteger(parsedEfetivo) || parsedEfetivo < 1 || parsedEfetivo > 999) {
      setVistoriaMsg("Informe um efetivo entre 1 e 999.");
      return;
    }
    await onRegistrarVistoria({
      localizacao: selectedLocalizacao,
      poligonal: selectedPoligonal,
      data_visitoria: dataVistoria,
      efetivo: parsedEfetivo,
    });
    setVistoriaMsg(
      `Vistoria registrada (${parsedEfetivo} pessoas em ${formatDateBR(dataVistoria)}).`,
    );
    window.setTimeout(() => setVistoriaMsg(null), 4000);
  };

  const handleCriarSeloSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setSeloMsg(null);
    if (!selectedLocalizacao || !selectedPoligonal) return;
    const num = novoSeloNumero.trim();
    if (!num) {
      setSeloMsg({ type: "err", text: "Informe o número do selo." });
      return;
    }
    try {
      await onCriarSelo({
        numero_selo: num,
        localizacao: selectedLocalizacao,
        poligonal: selectedPoligonal,
        data_inicio: novoSeloInicio,
      });
      setNovoSeloNumero("");
      setSeloMsg({ type: "ok", text: `Selo ${num} adicionado.` });
      window.setTimeout(() => setSeloMsg(null), 3500);
    } catch (err) {
      setSeloMsg({
        type: "err",
        text: err instanceof Error ? err.message : "Não foi possível criar o selo.",
      });
    }
  };

  const openSealModal = (selo: SeloItem, prefillFinish: boolean) => {
    setActiveSeal(selo);
    setSealInicio(selo.data_inicio);
    setSealFim(prefillFinish ? todayIsoDate() : selo.data_fim || "");
    setSealPendencia(selo.pendencia || "");
    setSealModalError("");
  };

  const handleSaveSealModal = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeSeal) return;
    if (sealFim && sealFim < sealInicio) {
      setSealModalError("A data de fim não pode ser anterior à data de início.");
      return;
    }
    await onAtualizarSelo(activeSeal, {
      data_inicio: sealInicio,
      data_fim: sealFim.trim() ? sealFim.trim() : null,
      pendencia: sealPendencia.trim(),
    });
    setActiveSeal(null);
  };

  return (
    <div className="space-y-4 sm:space-y-6">
      {/* Cabeçalho compacto da seção para liberar mais área útil no celular */}
      <div className="space-y-1">
        <h1 className="text-xl sm:text-3xl font-bold tracking-tight text-slate-900 text-balance">
          Checklist de obras
        </h1>
        <p className="hidden sm:block text-sm text-slate-600 max-w-2xl">
          Lançamento instantâneo no celular com sincronização automática em segundo plano para a planilha.
        </p>
      </div>

      {/* Layout responsivo: coluna única no celular, 2 colunas equilibradas no desktop */}
      <div className="grid grid-cols-1 lg:grid-cols-[400px_1fr] gap-4 sm:gap-6 items-start">
        {/* Coluna Esquerda: Seleção / Cadastro de Local e Poligonal */}
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
          <div className="space-y-0.5">
            <h2 className="text-base font-bold text-slate-900">Localização e poligonal</h2>
            <p className="text-xs text-slate-500">
              Digite para buscar a localização e selecione a poligonal desejada.
            </p>
          </div>

          {/* Controle segmentado: Pesquisar | Cadastrar */}
          <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-xl">
            <button
              type="button"
              onClick={() => {
                setMode("pesquisar");
                setCadFeedback(null);
              }}
              className={`min-h-[44px] px-3 py-2 rounded-lg text-sm font-semibold flex items-center justify-center gap-2 transition-colors whitespace-nowrap ${
                mode === "pesquisar"
                  ? "bg-white text-[#176b4d] shadow-sm ring-1 ring-[#176b4d]/20"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <Search className="w-4 h-4 shrink-0" />
              <span>Pesquisar</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setMode("cadastrar");
                setCadFeedback(null);
              }}
              className={`min-h-[44px] px-3 py-2 rounded-lg text-sm font-semibold flex items-center justify-center gap-2 transition-colors whitespace-nowrap ${
                mode === "cadastrar"
                  ? "bg-white text-[#176b4d] shadow-sm ring-1 ring-[#176b4d]/20"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <Plus className="w-4 h-4 shrink-0" />
              <span>Cadastrar</span>
            </button>
          </div>

          {mode === "pesquisar" ? (
            <div className="space-y-4">
              {/* Busca Global por Número do Selo (com desambiguação por área/poligonal) */}
              <div ref={globalSealBoxRef} className="relative">
                <label
                  htmlFor="global-seal-search"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Buscar selo direto (todas as áreas)
                </label>
                <div className="relative">
                  <Tag className="w-4 h-4 text-[#176b4d] absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    id="global-seal-search"
                    type="text"
                    value={globalSealQuery}
                    onFocus={() => setShowGlobalSealSuggestions(true)}
                    onChange={(e) => {
                      setGlobalSealQuery(e.target.value);
                      setShowGlobalSealSuggestions(true);
                      setGlobalSealHint(null);
                    }}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" && globalSealQuery.trim()) {
                        e.preventDefault();
                        if (globalSealMatches.length === 1) {
                          handleSelectGlobalSelo(globalSealMatches[0].selo);
                        } else if (globalSealMatches.length > 1) {
                          setShowGlobalSealSuggestions(true);
                          setGlobalSealHint(
                            `Encontrado em ${globalSealMatches.length} locais — escolha a área abaixo.`,
                          );
                        }
                      }
                    }}
                    placeholder="Digite o nº do selo (ex.: 104, H6)..."
                    autoComplete="off"
                    className="w-full min-h-[48px] rounded-xl border border-emerald-200 bg-emerald-50/40 pl-10 pr-10 text-base font-mono-tabular text-slate-900 placeholder:font-sans placeholder:text-slate-400 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20 transition-colors"
                  />
                  {globalSealQuery && (
                    <button
                      type="button"
                      aria-label="Limpar busca global de selo"
                      onClick={() => {
                        setGlobalSealQuery("");
                        setGlobalSealHint(null);
                        setShowGlobalSealSuggestions(false);
                      }}
                      className="absolute right-1.5 top-1/2 -translate-y-1/2 min-h-[40px] min-w-[40px] flex items-center justify-center text-slate-400 hover:text-slate-700"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  )}
                </div>

                {globalSealHint && (
                  <p className="mt-1.5 text-xs font-semibold text-amber-800">{globalSealHint}</p>
                )}

                {showGlobalSealSuggestions && globalSealQuery.trim() && (
                  <div className="mt-1.5 max-h-72 overflow-y-auto rounded-xl border border-slate-200 bg-white shadow-lg divide-y divide-slate-100 z-30 relative">
                    {globalSealMatches.length === 0 ? (
                      <div className="px-3.5 py-3 text-xs text-slate-500">
                        Nenhum selo encontrado com &ldquo;{globalSealQuery.trim()}&rdquo;.
                      </div>
                    ) : (
                      <>
                        <div className="px-3.5 py-2 bg-slate-50 text-[11px] font-semibold text-slate-600">
                          {globalSealMatches.length === 1
                            ? "1 selo encontrado — toque para abrir"
                            : `${globalSealMatches.length} selos encontrados — escolha a área e poligonal:`}
                        </div>
                        {globalSealMatches.map(({ selo, construtora }) => {
                          const compTheme = getConstrutoraTheme(construtora);
                          const isOpen = selo.status === "em_andamento";
                          return (
                            <button
                              key={selo.id}
                              type="button"
                              onClick={() => handleSelectGlobalSelo(selo)}
                              className="w-full min-h-[54px] px-3.5 py-2.5 text-left flex items-center justify-between gap-3 hover:bg-emerald-50/50 active:bg-emerald-50 transition-colors"
                            >
                              <div className="min-w-0 space-y-1">
                                <div className="flex items-center gap-2 flex-wrap">
                                  <span className="text-sm font-bold font-mono-tabular text-slate-900">
                                    Selo {selo.numero_selo}
                                  </span>
                                  <span
                                    className={`inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                      isOpen
                                        ? "bg-amber-50 text-amber-800 border border-amber-200"
                                        : "bg-slate-100 text-slate-600"
                                    }`}
                                  >
                                    {isOpen ? "Em andamento" : "Finalizado"}
                                  </span>
                                </div>
                                <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-600">
                                  <span
                                    className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[10px] font-bold ${compTheme.badgeClass}`}
                                  >
                                    <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                    <span>{construtora}</span>
                                  </span>
                                  <span className="font-semibold text-slate-800 truncate">
                                    {selo.localizacao}
                                  </span>
                                  <span aria-hidden="true">·</span>
                                  <span className="font-mono-tabular">
                                    Poligonal {selo.poligonal}
                                  </span>
                                </div>
                                <div className="text-[11px] text-slate-500 font-mono-tabular">
                                  Início {formatDateBR(selo.data_inicio)}
                                  {selo.data_fim ? ` · Fim ${formatDateBR(selo.data_fim)}` : ""}
                                  {selo.pendencia ? ` · Pendência: ${selo.pendencia}` : ""}
                                </div>
                              </div>
                              <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                            </button>
                          );
                        })}
                      </>
                    )}
                  </div>
                )}
              </div>

              <div className="relative flex items-center gap-2">
                <div className="flex-1 h-px bg-slate-100" />
                <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                  ou selecione por localização
                </span>
                <div className="flex-1 h-px bg-slate-100" />
              </div>

              {/* Campo de Localização com autocomplete instantâneo local */}
              <div ref={searchBoxRef} className="relative">
                <label
                  htmlFor="localizacao-search"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Localização
                </label>
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    id="localizacao-search"
                    type="text"
                    value={locQuery}
                    onFocus={() => setShowSuggestions(true)}
                    onChange={(e) => {
                      const val = e.target.value;
                      setLocQuery(val);
                      setShowSuggestions(true);
                      if (!val.trim()) {
                        setSelectedLocalizacao("");
                        setSelectedPoligonal("");
                      }
                    }}
                    placeholder="Digite o nome da localização..."
                    autoComplete="off"
                    className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 pl-10 pr-10 text-base text-slate-900 placeholder:text-slate-400 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20 transition-colors"
                  />
                  {locQuery && (
                    <button
                      type="button"
                      aria-label="Limpar localização"
                      onClick={() => {
                        setLocQuery("");
                        setSelectedLocalizacao("");
                        setSelectedPoligonal("");
                        setShowSuggestions(true);
                      }}
                      className="absolute right-1.5 top-1/2 -translate-y-1/2 min-h-[40px] min-w-[40px] flex items-center justify-center text-slate-400 hover:text-slate-700"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  )}
                </div>

                {showSuggestions && areaSuggestions.length > 0 && (
                  <div className="mt-1.5 max-h-64 overflow-y-auto rounded-xl border border-slate-200 bg-white shadow-lg divide-y divide-slate-100 z-20 relative">
                    {areaSuggestions.map((area) => {
                      const polyCount = (poligonaisPorArea[normalizeArea(area.nome)] || []).length;
                      const compTheme = getConstrutoraTheme(area.construtora);
                      return (
                        <button
                          key={area.id}
                          type="button"
                          onClick={() => handleSelectArea(area)}
                          className="w-full min-h-[48px] px-3.5 py-2.5 text-left flex items-center justify-between gap-3 hover:bg-slate-50 active:bg-slate-100 transition-colors"
                        >
                          <div className="min-w-0 space-y-1">
                            <div className="text-sm font-semibold text-slate-900 truncate">
                              {area.nome}
                            </div>
                            <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500">
                              <span
                                className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                              >
                                <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                <span>{area.construtora}</span>
                              </span>
                              {polyCount > 0 ? (
                                <span className="font-mono-tabular text-[11px]">
                                  · {polyCount} {polyCount === 1 ? "poligonal" : "poligonais"}
                                </span>
                              ) : null}
                            </div>
                          </div>
                          <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                        </button>
                      );
                    })}
                  </div>
                )}

                {locQuery.trim() && !hasExactAreaMatch && (
                  <button
                    type="button"
                    onClick={() => {
                      setCadLocalizacao(locQuery.trim());
                      setMode("cadastrar");
                    }}
                    className="mt-2 text-xs font-semibold text-[#176b4d] hover:underline flex items-center gap-1"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Cadastrar &ldquo;{locQuery.trim()}&rdquo; como nova localização</span>
                  </button>
                )}
              </div>

              {/* Seleção de Poligonal */}
              {selectedLocalizacao && (
                <div className="pt-3 border-t border-slate-100 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-sm font-semibold text-slate-800">
                      Escolha a poligonal
                    </span>
                    {selectedArea && (
                      <span
                        className={`inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-lg border text-xs font-bold shrink-0 ${selectedAreaTheme.badgeClass}`}
                      >
                        <span className={`w-2 h-2 rounded-full ${selectedAreaTheme.dotClass}`} />
                        <span>{selectedArea.construtora}</span>
                      </span>
                    )}
                  </div>

                  {availablePoligonais.length > 0 ? (
                    <div className="grid grid-cols-2 gap-2">
                      {availablePoligonais.map((poly) => {
                        const active = normalizeText(poly) === normalizeText(selectedPoligonal);
                        const openCount = openCountByPoligonal.get(normalizeText(poly)) || 0;
                        const prevCount = qtdPrevistosByPoligonal.get(normalizeText(poly));
                        return (
                          <button
                            key={poly}
                            type="button"
                            onClick={() => setSelectedPoligonal(poly)}
                            className={`min-h-[44px] px-3 py-2 rounded-xl text-sm font-medium border flex items-center justify-between gap-2 transition-colors ${
                              active
                                ? "bg-[#176b4d] text-white border-[#176b4d]"
                                : "bg-slate-50 text-slate-800 border-slate-200 hover:border-slate-300"
                            }`}
                          >
                            <span className="truncate">{poly}</span>
                            {(openCount > 0 || (prevCount !== null && prevCount !== undefined)) && (
                              <span
                                className={`text-[11px] font-mono-tabular shrink-0 ${
                                  active ? "text-emerald-100" : "text-slate-500"
                                }`}
                              >
                                {openCount > 0 ? `(${openCount})` : ""}
                                {prevCount !== null && prevCount !== undefined
                                  ? `${openCount > 0 ? " · " : ""}Prev.${prevCount}`
                                  : ""}
                              </span>
                            )}
                          </button>
                        );
                      })}
                    </div>
                  ) : (
                    <div className="rounded-xl bg-slate-50 border border-slate-200 p-3 text-xs text-slate-600 space-y-2">
                      <p>Nenhuma poligonal cadastrada ainda para {selectedLocalizacao}.</p>
                      <button
                        type="button"
                        onClick={() => {
                          setCadLocalizacao(selectedLocalizacao);
                          setCadConstrutora(selectedArea?.construtora || "");
                          setMode("cadastrar");
                        }}
                        className="text-xs font-semibold text-[#176b4d] hover:underline"
                      >
                        Cadastrar poligonal agora
                      </button>
                    </div>
                  )}

                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        setCadLocalizacao(selectedLocalizacao);
                        setCadConstrutora(selectedArea?.construtora || "");
                        setCadPoligonal("");
                        setMode("cadastrar");
                      }}
                      className="min-h-[44px] flex-1 px-3 py-2 rounded-xl border border-slate-200 text-xs font-semibold text-[#176b4d] hover:bg-slate-50 flex items-center justify-center gap-1.5 transition-colors"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Nova poligonal</span>
                    </button>

                    {canManageCadastrosAndDeletes && selectedArea && selectedPoligonal && (
                      <button
                        type="button"
                        onClick={openEditCadastro}
                        className="min-h-[44px] flex-1 px-3 py-2 rounded-xl border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50 flex items-center justify-center gap-1.5 transition-colors"
                      >
                        <Edit3 className="w-3.5 h-3.5" />
                        <span>Editar cadastro</span>
                      </button>
                    )}
                  </div>
                </div>
              )}
            </div>
          ) : (
            /* Formulário Cadastrar Novo Local e Poligonal */
            <form onSubmit={handleCreateCadastroSubmit} className="space-y-4">
              <div>
                <label
                  htmlFor="cad-localizacao"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Localização
                </label>
                <input
                  id="cad-localizacao"
                  type="text"
                  list="areas-datalist"
                  value={cadLocalizacao}
                  onChange={(e) => {
                    const v = e.target.value;
                    setCadLocalizacao(v);
                    const matched = areas.find((a) => normalizeArea(a.nome) === normalizeArea(v));
                    if (matched && matched.construtora !== "Sem construtora") {
                      setCadConstrutora(matched.construtora);
                    }
                  }}
                  placeholder="Ex.: Mustinha / Residencial..."
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-base text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                />
                <datalist id="areas-datalist">
                  {areas.map((a) => (
                    <option key={a.id} value={a.nome} />
                  ))}
                </datalist>
              </div>

              <div>
                <label
                  htmlFor="cad-poligonal"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Poligonal
                </label>
                <input
                  id="cad-poligonal"
                  type="text"
                  value={cadPoligonal}
                  onChange={(e) => setCadPoligonal(e.target.value)}
                  placeholder="Ex.: Poligonal 01 / Quadra A"
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-base text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                />
              </div>

              <div>
                <label
                  htmlFor="cad-construtora"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Construtora
                </label>
                <input
                  id="cad-construtora"
                  type="text"
                  list="construtoras-datalist"
                  value={cadConstrutora}
                  onChange={(e) => setCadConstrutora(e.target.value)}
                  placeholder="Nome da construtora"
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-base text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                />
                <datalist id="construtoras-datalist">
                  {construtoras.map((c) => (
                    <option key={c} value={c} />
                  ))}
                </datalist>
              </div>

              <div>
                <label
                  htmlFor="cad-qtd-previstos"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Qtd prevista de selos a executar (opcional)
                </label>
                <input
                  id="cad-qtd-previstos"
                  type="number"
                  min={0}
                  step={1}
                  inputMode="numeric"
                  value={cadQtdPrevistos}
                  onChange={(e) => setCadQtdPrevistos(e.target.value)}
                  placeholder="Ex.: 45"
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-base font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                />
              </div>

              {cadFeedback && (
                <div
                  className={`rounded-xl px-3.5 py-2.5 text-xs font-medium flex items-start gap-2 ${
                    cadFeedback.type === "ok"
                      ? "bg-emerald-50 text-emerald-800 border border-emerald-200"
                      : "bg-red-50 text-red-800 border border-red-200"
                  }`}
                >
                  {cadFeedback.type === "ok" ? (
                    <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
                  ) : (
                    <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
                  )}
                  <span>{cadFeedback.text}</span>
                </div>
              )}

              <button
                type="submit"
                className="w-full h-12 rounded-xl bg-[#176b4d] hover:bg-[#13583f] active:scale-[0.99] text-white font-semibold text-sm transition-all"
              >
                Salvar local e poligonal
              </button>
            </form>
          )}
        </section>

        {/* Coluna Direita: Selos em Andamento + Vistoria do Dia (ao final) */}
        <div className="space-y-6">
          {!selectedLocalizacao || !selectedPoligonal ? (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 sm:p-8 text-center space-y-2">
              <MapPin className="w-8 h-8 text-slate-400 mx-auto" />
              <h3 className="text-base font-bold text-slate-900">
                {selectedLocalizacao
                  ? "Agora escolha a poligonal"
                  : "Selecione uma localização e poligonal"}
              </h3>
              <p className="text-sm text-slate-500 max-w-md mx-auto">
                {selectedLocalizacao
                  ? `Selecione uma poligonal de ${selectedLocalizacao} para visualizar os selos e lançar a vistoria do dia.`
                  : "Digite o nome da localização na busca e selecione a poligonal para acompanhar os selos em andamento e lançar a vistoria do dia."}
              </p>
            </div>
          ) : (
            <>
              {/* Faixa de contexto ativo com destaque colorido da construtora */}
              <div
                className={`rounded-2xl border px-4 py-3.5 flex flex-wrap items-center justify-between gap-3 shadow-xs ${selectedAreaTheme.accentBorderClass} ${selectedAreaTheme.cardTintClass} bg-white`}
              >
                <div className="min-w-0 space-y-1.5">
                  <div className="flex items-center gap-2 flex-wrap">
                    <span
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs font-extrabold tracking-wide ${selectedAreaTheme.badgeClass}`}
                    >
                      <Building2 className={`w-3.5 h-3.5 ${selectedAreaTheme.iconClass}`} />
                      <span>{selectedArea?.construtora || "Construtora não definida"}</span>
                    </span>
                  </div>
                  <div className="text-base sm:text-lg font-bold text-slate-900 truncate">
                    {selectedLocalizacao} <span className="text-slate-400 font-normal">/</span>{" "}
                    {selectedPoligonal}
                  </div>
                </div>
                <div className="text-xs font-medium text-slate-600 font-mono-tabular text-right">
                  <div>
                    {totalOpenSelosCount} {totalOpenSelosCount === 1 ? "selo aberto" : "selos abertos"}
                  </div>
                  {selectedPoligonalPrevistos !== null && (
                    <div className="text-[11px] font-semibold text-[#176b4d]">
                      Previsto: {selectedPoligonalPrevistos} selos
                      {selectedPoligonalPrevistos > 0
                        ? ` (${totalFinalizadosPoligonalCount} fin. · ${Math.min(
                            100,
                            Math.round((totalFinalizadosPoligonalCount / selectedPoligonalPrevistos) * 100),
                          )}%)`
                        : ""}
                    </div>
                  )}
                </div>
              </div>

              {/* Card 1: Selos em Andamento */}
              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
                <div className="space-y-1">
                  <div className="flex items-center gap-2.5">
                    <h2 className="text-base font-bold text-slate-900">Selos em andamento</h2>
                    <span
                      aria-label={`${totalOpenSelosCount} selos em andamento`}
                      className="inline-flex items-center justify-center min-w-[28px] h-7 px-2 rounded-full bg-[#176b4d]/12 text-[#176b4d] text-xs font-bold font-mono-tabular"
                    >
                      {totalOpenSelosCount}
                    </span>
                  </div>
                  <p className="text-xs text-slate-500">
                    Toque em um selo abaixo para finalizar, editar ou anotar pendência.
                  </p>
                </div>

                {/* Filtros da lista (busca por número + ordenação) */}
                {(totalOpenSelosCount > 0 || seloFilter) && (
                  <div className="grid grid-cols-1 sm:grid-cols-[1fr_220px] gap-2.5">
                    <div className="relative">
                      <input
                        type="text"
                        aria-label="Filtrar número do selo em andamento"
                        value={seloFilter}
                        onChange={(e) => setSeloFilter(e.target.value)}
                        placeholder="Filtrar número do selo em andamento..."
                        className="w-full min-h-[44px] rounded-xl border border-slate-200 bg-slate-50 pl-3.5 pr-10 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                      />
                      {seloFilter && (
                        <button
                          type="button"
                          aria-label="Limpar filtro do selo"
                          onClick={() => setSeloFilter("")}
                          className="absolute right-1 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center text-slate-400 hover:text-slate-700"
                        >
                          <X className="w-4 h-4" />
                        </button>
                      )}
                    </div>
                    <select
                      aria-label="Ordenar selos em andamento"
                      value={sealSort}
                      onChange={(e) =>
                        setSealSort(e.target.value as "tempo-desc" | "tempo-asc" | "alfabetica")
                      }
                      className="w-full min-h-[44px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-xs font-semibold text-slate-700 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                    >
                      <option value="tempo-desc">Maior tempo em andamento</option>
                      <option value="tempo-asc">Menor tempo em andamento</option>
                      <option value="alfabetica">Ordem numérica / alfabética</option>
                    </select>
                  </div>
                )}

                {/* Lista de selos em andamento */}
                {filteredSelos.length === 0 ? (
                  <div className="py-6 text-center text-sm text-slate-500">
                    Nenhum selo em andamento nesta poligonal.
                  </div>
                ) : (
                  <div className="divide-y divide-slate-100">
                    {filteredSelos.slice(0, visibleSealCount).map((selo) => {
                      const elapsed = daysElapsedLabel(selo.data_inicio);
                      return (
                        <div key={selo.id} className="py-3.5 first:pt-0 last:pb-0 space-y-2.5">
                          <div className="flex items-start justify-between gap-3">
                            <div className="min-w-0 space-y-1">
                              <div className="flex items-center gap-2 flex-wrap">
                                <span className="text-base font-bold font-mono-tabular text-slate-900">
                                  Selo {selo.numero_selo}
                                </span>
                                {selo._conflict && (
                                  <span className="text-xs font-semibold text-red-700 flex items-center gap-1">
                                    <AlertTriangle className="w-3 h-3" />
                                    Conflito
                                  </span>
                                )}
                                {selo._pending && !selo._conflict && (
                                  <span className="text-xs font-medium text-amber-700 flex items-center gap-1">
                                    <Clock className="w-3 h-3" />
                                    Na fila
                                  </span>
                                )}
                              </div>
                              <div className="text-xs text-slate-500 font-mono-tabular">
                                Início: {formatDateBR(selo.data_inicio)}
                                {elapsed ? (
                                  <>
                                    {" "}
                                    <span aria-hidden="true">·</span>{" "}
                                    <span className="font-sans">{elapsed}</span>
                                  </>
                                ) : null}
                                {selo.pendencia ? (
                                  <>
                                    {" "}
                                    <span aria-hidden="true">·</span>{" "}
                                    <span className="text-amber-700 font-sans font-medium">
                                      Pendência: {selo.pendencia}
                                    </span>
                                  </>
                                ) : null}
                              </div>
                            </div>

                            <div className="flex items-center gap-1.5 shrink-0">
                              <button
                                type="button"
                                onClick={() => openSealModal(selo, true)}
                                className="min-h-[44px] px-3.5 rounded-xl bg-[#176b4d]/10 hover:bg-[#176b4d]/15 text-[#176b4d] text-xs font-bold whitespace-nowrap transition-colors"
                              >
                                Finalizar
                              </button>
                              <button
                                type="button"
                                aria-label={`Editar selo ${selo.numero_selo}`}
                                onClick={() => openSealModal(selo, false)}
                                className="min-h-[44px] min-w-[44px] rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-600 flex items-center justify-center transition-colors"
                              >
                                <Edit3 className="w-4 h-4" />
                              </button>
                              {canManageCadastrosAndDeletes &&
                                (confirmDeleteId === selo.id ? (
                                  <div className="flex items-center gap-1.5">
                                    <button
                                      type="button"
                                      disabled={deletingSeloId === selo.id}
                                      onClick={() => setConfirmDeleteId(null)}
                                      className="min-h-[44px] px-2.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold whitespace-nowrap transition-colors"
                                    >
                                      Cancelar
                                    </button>
                                    <button
                                      type="button"
                                      disabled={deletingSeloId === selo.id}
                                      onClick={async () => {
                                        setDeletingSeloId(selo.id);
                                        try {
                                          await onExcluirSelo(selo);
                                          setConfirmDeleteId(null);
                                        } finally {
                                          setDeletingSeloId(null);
                                        }
                                      }}
                                      className="min-h-[44px] px-3 rounded-xl bg-red-600 hover:bg-red-700 disabled:opacity-60 text-white text-xs font-bold whitespace-nowrap transition-colors"
                                    >
                                      {deletingSeloId === selo.id ? "Excluindo..." : "Confirmar"}
                                    </button>
                                  </div>
                                ) : (
                                  <button
                                    type="button"
                                    aria-label={`Excluir selo ${selo.numero_selo}`}
                                    onClick={() => setConfirmDeleteId(selo.id)}
                                    className="min-h-[44px] min-w-[44px] rounded-xl border border-slate-200 hover:bg-red-50 hover:text-red-600 text-slate-500 flex items-center justify-center transition-colors"
                                  >
                                    <Trash2 className="w-4 h-4" />
                                  </button>
                                ))}
                            </div>
                          </div>
                        </div>
                      );
                    })}

                    {filteredSelos.length > visibleSealCount && (
                      <div className="pt-3 flex items-center justify-between gap-3">
                        <span className="text-xs text-slate-500 font-mono-tabular">
                          Mostrando {visibleSealCount} de {filteredSelos.length}
                        </span>
                        <button
                          type="button"
                          onClick={() => setVisibleSealCount((c) => c + 10)}
                          className="min-h-[44px] px-4 rounded-xl border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                        >
                          Mostrar mais
                        </button>
                      </div>
                    )}
                  </div>
                )}
              </section>

              {/* Card 2: Adicionar Selos */}
              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
                <div className="space-y-1">
                  <h2 className="text-base font-bold text-slate-900">Adicionar selos</h2>
                  <p className="text-xs text-slate-500">
                    Cadastre um novo selo em andamento para esta poligonal.
                  </p>
                </div>

                <form
                  onSubmit={handleCriarSeloSubmit}
                  className="grid grid-cols-1 sm:grid-cols-[1fr_170px_auto] gap-3 items-end"
                >
                  <div>
                    <label
                      htmlFor="novo-selo-numero"
                      className="block text-xs font-semibold text-slate-700 mb-1"
                    >
                      Número do selo
                    </label>
                    <input
                      id="novo-selo-numero"
                      type="text"
                      value={novoSeloNumero}
                      onChange={(e) => setNovoSeloNumero(e.target.value)}
                      placeholder="Ex.: 104 ou SEL-012"
                      className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-base font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                    />
                  </div>
                  <div>
                    <label
                      htmlFor="novo-selo-inicio"
                      className="block text-xs font-semibold text-slate-700 mb-1"
                    >
                      Data de início
                    </label>
                    <input
                      id="novo-selo-inicio"
                      type="date"
                      value={novoSeloInicio}
                      onChange={(e) => setNovoSeloInicio(e.target.value)}
                      required
                      className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                    />
                  </div>
                  <button
                    type="submit"
                    className="h-12 px-5 rounded-xl bg-slate-900 hover:bg-slate-800 active:scale-[0.99] text-white font-semibold text-sm whitespace-nowrap flex items-center justify-center gap-2 transition-all"
                  >
                    <Plus className="w-4 h-4" />
                    <span>Adicionar selo</span>
                  </button>
                </form>

                {seloMsg && (
                  <div
                    className={`rounded-xl px-3.5 py-2.5 text-xs font-medium flex items-center gap-2 ${
                      seloMsg.type === "ok"
                        ? "bg-emerald-50 text-emerald-800 border border-emerald-200"
                        : "bg-red-50 text-red-800 border border-red-200"
                    }`}
                  >
                    {seloMsg.type === "ok" ? (
                      <CheckCircle2 className="w-4 h-4 shrink-0" />
                    ) : (
                      <AlertTriangle className="w-4 h-4 shrink-0" />
                    )}
                    <span>{seloMsg.text}</span>
                  </div>
                )}
              </section>

              {/* Card 3: Vistoria do Dia (no final do checklist) */}
              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
                <div className="flex items-center justify-between gap-2">
                  <div>
                    <h2 className="text-base font-bold text-slate-900">Vistoria do dia</h2>
                    <p className="text-xs text-slate-500">
                      Registre ou atualize o efetivo presente na poligonal.
                    </p>
                  </div>
                  <Users className="w-5 h-5 text-[#176b4d] shrink-0" />
                </div>

                <form onSubmit={handleVistoriaSubmit} className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label
                      htmlFor="vistoria-data"
                      className="block text-sm font-semibold text-slate-800 mb-1.5"
                    >
                      Data da vistoria
                    </label>
                    <input
                      id="vistoria-data"
                      type="date"
                      value={dataVistoria}
                      onChange={(e) => setDataVistoria(e.target.value)}
                      required
                      className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-base font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                    />
                  </div>

                  <div>
                    <label
                      htmlFor="vistoria-efetivo"
                      className="block text-sm font-semibold text-slate-800 mb-1.5"
                    >
                      Efetivo (pessoas)
                    </label>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        aria-label="Diminuir efetivo"
                        onClick={() => stepEfetivo(-1)}
                        className="min-h-[48px] min-w-[48px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 active:scale-95 flex items-center justify-center text-slate-700"
                      >
                        <Minus className="w-4 h-4" />
                      </button>
                      <input
                        id="vistoria-efetivo"
                        type="number"
                        inputMode="numeric"
                        min={1}
                        max={999}
                        value={efetivo}
                        onChange={(e) => setEfetivo(e.target.value)}
                        required
                        className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-center text-lg font-bold font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
                      />
                      <button
                        type="button"
                        aria-label="Aumentar efetivo"
                        onClick={() => stepEfetivo(1)}
                        className="min-h-[48px] min-w-[48px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 active:scale-95 flex items-center justify-center text-slate-700"
                      >
                        <Plus className="w-4 h-4" />
                      </button>
                    </div>
                  </div>

                  <div className="sm:col-span-2 space-y-2">
                    {vistoriaMsg && (
                      <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2 text-xs font-medium text-emerald-800 flex items-center gap-2">
                        <Check className="w-4 h-4 shrink-0" />
                        <span>{vistoriaMsg}</span>
                      </div>
                    )}
                    <button
                      type="submit"
                      className="w-full h-12 rounded-xl bg-[#176b4d] hover:bg-[#13583f] active:scale-[0.99] text-white font-semibold text-sm transition-all"
                    >
                      Registrar vistoria
                    </button>
                  </div>
                </form>
              </section>
            </>
          )}
        </div>
      </div>

      {/* Modal / Bottom Sheet: Finalizar ou Editar Selo */}
      {activeSeal && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-end sm:items-center justify-center p-0 sm:p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white w-full sm:max-w-md rounded-t-3xl sm:rounded-2xl p-5 space-y-4 shadow-xl">
            <div className="w-10 h-1.5 bg-slate-300 rounded-full mx-auto sm:hidden" />
            <div className="flex items-center justify-between">
              <div>
                <p className="text-xs font-semibold text-[#176b4d]">Atualizar selo</p>
                <h3 className="text-lg font-bold font-mono-tabular text-slate-900">
                  Selo {activeSeal.numero_selo}
                </h3>
              </div>
              <button
                type="button"
                aria-label="Fechar"
                onClick={() => setActiveSeal(null)}
                className="min-h-[44px] min-w-[44px] rounded-xl flex items-center justify-center text-slate-500 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveSealModal} className="space-y-4">
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Data de início
                  </label>
                  <input
                    type="date"
                    value={sealInicio}
                    onChange={(e) => setSealInicio(e.target.value)}
                    required
                    className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Data de fim (opcional)
                  </label>
                  <input
                    type="date"
                    value={sealFim}
                    onChange={(e) => setSealFim(e.target.value)}
                    className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Pendência / observação
                </label>
                <textarea
                  rows={3}
                  maxLength={500}
                  value={sealPendencia}
                  onChange={(e) => setSealPendencia(e.target.value)}
                  placeholder="Descreva qualquer pendência encontrada na vistoria..."
                  className="w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>

              {sealModalError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3 py-2 text-xs text-red-700">
                  {sealModalError}
                </div>
              )}

              <div className="flex items-center gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => setActiveSeal(null)}
                  className="flex-1 h-12 rounded-xl border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  className="flex-1 h-12 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-sm font-semibold"
                >
                  {sealFim ? "Salvar e finalizar" : "Salvar alterações"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal: Editar Cadastro (Localização, Poligonal, Construtora) */}
      {editingCadastro && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-end sm:items-center justify-center p-0 sm:p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white w-full sm:max-w-md rounded-t-3xl sm:rounded-2xl p-5 space-y-4 shadow-xl">
            <div className="w-10 h-1.5 bg-slate-300 rounded-full mx-auto sm:hidden" />
            <div className="flex items-center justify-between">
              <h3 className="text-lg font-bold text-slate-900">Editar cadastro</h3>
              <button
                type="button"
                aria-label="Fechar"
                onClick={() => setEditingCadastro(false)}
                className="min-h-[44px] min-w-[44px] rounded-xl flex items-center justify-center text-slate-500 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <form onSubmit={handleEditCadastroSubmit} className="space-y-4">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Localização
                </label>
                <input
                  type="text"
                  value={editLoc}
                  onChange={(e) => setEditLoc(e.target.value)}
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Poligonal
                </label>
                <input
                  type="text"
                  value={editPoly}
                  onChange={(e) => setEditPoly(e.target.value)}
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Construtora
                </label>
                <input
                  type="text"
                  list="construtoras-datalist"
                  value={editComp}
                  onChange={(e) => setEditComp(e.target.value)}
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Qtd prevista de selos na poligonal (opcional)
                </label>
                <input
                  type="number"
                  min={0}
                  step={1}
                  inputMode="numeric"
                  value={editQtdPrevistos}
                  onChange={(e) => setEditQtdPrevistos(e.target.value)}
                  placeholder="Ex.: 45 (deixe vazio para limpar)"
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>
              {editError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3 py-2 text-xs text-red-700">
                  {editError}
                </div>
              )}
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setEditingCadastro(false)}
                  className="flex-1 h-12 rounded-xl border border-slate-200 text-sm font-semibold text-slate-700"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  className="flex-1 h-12 rounded-xl bg-[#176b4d] text-white text-sm font-semibold"
                >
                  Salvar cadastro
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
