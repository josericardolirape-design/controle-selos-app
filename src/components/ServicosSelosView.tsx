import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Calculator,
  Check,
  CheckCircle2,
  Clock,
  Copy,
  FileSpreadsheet,
  GitCompareArrows,
  History,
  MapPin,
  PlusCircle,
  Search,
  Tag,
  UserCheck,
  X,
} from "lucide-react";
import { OPTIMIZED_APPS_SCRIPT_CODE } from "../data/optimizedAppsScript";
import {
  GasApiError,
  getStoredResponsavelLog,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  searchServicosSelos,
  setStoredResponsavelLog,
  updateServicoSeloRow,
} from "../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";

interface ServicosSelosViewProps {
  areas: AreaItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  isConnected: boolean;
  supportsServicosSelos: boolean | null;
  servicosSelosParserVersion?: number | null;
  onMarkSupportsServicosSelos: (supported: boolean, parserVersion?: number | null) => void;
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
  areas,
  poligonaisPorArea,
  selosEmAndamento,
  selosTodos = [],
  isConnected,
  supportsServicosSelos,
  servicosSelosParserVersion,
  onMarkSupportsServicosSelos,
  onSearchFocusChange,
}) => {
  const [responsavel, setResponsavel] = useState<string>(() => getStoredResponsavelLog());
  const [localizacaoQuery, setLocalizacaoQuery] = useState("");
  const [showLocSuggestions, setShowLocSuggestions] = useState(false);
  const [poligonal, setPoligonal] = useState("");
  const [selo, setSelo] = useState("");
  const [apenasCruzados, setApenasCruzados] = useState(false);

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
  } | null>(null);

  const scriptOutdated =
    supportsServicosSelos === false ||
    (supportsServicosSelos === true && (servicosSelosParserVersion ?? 0) < 2);
  const [needsScriptUpdate, setNeedsScriptUpdate] = useState(scriptOutdated);
  const [showScriptHelper, setShowScriptHelper] = useState(false);
  const [copiedCode, setCopiedCode] = useState(false);
  const [successNotice, setSuccessNotice] = useState<string | null>(null);

  // Bottom-sheet modal for editing Adição / Supressão
  const [activeItem, setActiveItem] = useState<ServicoSeloItem | null>(null);
  const [editMode, setEditMode] = useState<"somar" | "definir">("somar");
  const [adicaoInput, setAdicaoInput] = useState("");
  const [supressaoInput, setSupressaoInput] = useState("");
  const [modalError, setModalError] = useState<string | null>(null);
  const [savingRow, setSavingRow] = useState(false);

  const locBoxRef = useRef<HTMLDivElement>(null);

  const selosBase = useMemo(
    () => (selosTodos.length > 0 ? selosTodos : selosEmAndamento),
    [selosTodos, selosEmAndamento],
  );

  useEffect(() => {
    setStoredResponsavelLog(responsavel);
  }, [responsavel]);

  useEffect(() => {
    setNeedsScriptUpdate(scriptOutdated);
  }, [scriptOutdated]);

  useEffect(() => {
    onSearchFocusChange?.(showLocSuggestions);
    return () => onSearchFocusChange?.(false);
  }, [showLocSuggestions, onSearchFocusChange]);

  useEffect(() => {
    if (!showLocSuggestions) return;
    const handlePointerDown = (event: PointerEvent) => {
      if (locBoxRef.current && !locBoxRef.current.contains(event.target as Node)) {
        setShowLocSuggestions(false);
      }
    };
    document.addEventListener("pointerdown", handlePointerDown);
    return () => document.removeEventListener("pointerdown", handlePointerDown);
  }, [showLocSuggestions]);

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
    const polyKey = normalizeText(poligonal);
    if (!areaKey) return [];
    const matched = selosBase.filter((item) => {
      if (normalizeArea(item.localizacao) !== areaKey) return false;
      if (polyKey && normalizeText(item.poligonal) !== polyKey) return false;
      return true;
    });
    const seen = new Set<string>();
    const list: SeloItem[] = [];
    for (const item of matched) {
      const k = `${normalizeText(item.poligonal)}::${normalizeSeal(item.numero_selo)}`;
      if (seen.has(k)) continue;
      seen.add(k);
      list.push(item);
    }
    return list
      .sort((a, b) =>
        a.numero_selo.localeCompare(b.numero_selo, "pt-BR", {
          numeric: true,
          sensitivity: "base",
        }),
      )
      .slice(0, 24);
  }, [localizacaoQuery, poligonal, selosBase]);

  const handleSearch = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    setSearchError(null);
    setSuccessNotice(null);
    setShowLocSuggestions(false);

    if (!isConnected) {
      setSearchError("Conecte uma planilha do Google para pesquisar na aba 'serviços selos'.");
      return;
    }

    const locTrim = localizacaoQuery.trim();
    const polyTrim = poligonal.trim();
    const seloTrim = selo.trim();

    if (!locTrim && !seloTrim && !polyTrim) {
      setSearchError("Informe a localização, a poligonal ou o número do selo para pesquisar.");
      return;
    }

    setSearching(true);
    try {
      const res = await searchServicosSelos({
        localizacao: locTrim,
        poligonal: polyTrim,
        selo: seloTrim,
        apenasCruzados,
      });
      setResults(res.itens);
      setTotalEncontrados(res.totalEncontrados ?? res.itens.length);
      setSelosCruzadosAba(res.selosEncontradosNaAbaSelos || []);
      setSheetNameFound(res.aba || "serviços selos");
      setDetectedCols(res.colunasDetectadas);
      setHasSearched(true);

      const parserVer = res.servicosSelosParserVersion ?? 1;
      onMarkSupportsServicosSelos(true, parserVer);
      if (parserVer < 2) {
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
          onMarkSupportsServicosSelos(true, servicosSelosParserVersion ?? 2);
        } else {
          setNeedsScriptUpdate(true);
          setShowScriptHelper(true);
          onMarkSupportsServicosSelos(false, null);
          setSearchError(
            "Sua planilha ainda está com o Apps Script anterior. Copie e implante o Apps Script v2.3 abaixo para habilitar o tratamento da Coluna G e o cruzamento com a aba Selos.",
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
      setCopiedCode(false);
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
      const updated = await updateServicoSeloRow(activeItem.rowNumber, {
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
      });

      setResults((prev) =>
        prev.map((row) => (row.rowNumber === updated.rowNumber ? updated : row)),
      );
      setActiveItem(null);
      setSuccessNotice(
        `Linha ${updated.rowNumber} atualizada. Fórmulas da planilha recalculadas e log gravado.`,
      );
      window.setTimeout(() => setSuccessNotice(null), 5000);
    } catch (err) {
      setModalError(
        err instanceof Error
          ? err.message
          : "Não foi possível gravar adição/supressão na planilha.",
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

  return (
    <div className="space-y-4">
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

      {/* Banner de atualização do Apps Script (v2.3) */}
      {(needsScriptUpdate || showScriptHelper) && (
        <section className="bg-amber-50 border border-amber-200 rounded-2xl p-4 space-y-3">
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <h3 className="text-sm font-bold text-amber-950">
                  Atualize o Apps Script da planilha para v2.3
                </h3>
                <p className="text-xs text-amber-900 leading-relaxed">
                  A versão <strong>v2.3</strong> separa automaticamente a{" "}
                  <strong>Coluna G</strong> pelo hífen (<em>Poligonal - Localização</em>),
                  concatena as colunas <strong>I e J</strong> para identificar o selo e cruza
                  com os registros da aba <strong>Selos</strong>.
                </p>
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
              <span>{copiedCode ? "Código v2.3 copiado!" : "Copiar Apps Script v2.3"}</span>
            </button>
          </div>
        </section>
      )}

      {/* Modo de pesquisa cruzando aba Selos com aba serviços selos */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex items-start justify-between gap-2">
          <div>
            <h1 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <FileSpreadsheet className="w-5 h-5 text-[#176b4d]" />
              <span>Pesquisa — Serviços Selos</span>
            </h1>
            <p className="text-xs text-slate-500 mt-0.5 leading-relaxed">
              Cruza a aba <strong className="text-slate-700">Selos</strong> (Localização,
              Poligonal e Selo) com a aba{" "}
              <strong className="text-slate-700">serviços selos</strong>: trata a{" "}
              <strong className="text-slate-700">Coluna G</strong> (<em>Poligonal - Localização</em>),
              concatena <strong className="text-slate-700">I + J</strong> e retorna{" "}
              <strong className="text-slate-700">M, O, P e Q</strong>.
            </p>
          </div>
          {!showScriptHelper && !needsScriptUpdate && (
            <button
              type="button"
              onClick={() => setShowScriptHelper(true)}
              className="text-[11px] font-semibold text-slate-500 hover:text-slate-800 underline shrink-0 py-1"
            >
              Apps Script
            </button>
          )}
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
                    const active =
                      normalizeSeal(selo) === normalizeSeal(s.numero_selo) &&
                      (!poligonal ||
                        normalizeText(poligonal) === normalizeText(s.poligonal));
                    return (
                      <button
                        key={s.id}
                        type="button"
                        onClick={() => {
                          setSelo(active ? "" : s.numero_selo);
                          if (!poligonal.trim() && s.poligonal) {
                            setPoligonal(s.poligonal);
                          }
                        }}
                        className={`min-h-[34px] px-2.5 py-1 rounded-lg text-xs font-semibold border transition-colors flex items-center gap-1 ${
                          active
                            ? "bg-[#176b4d] text-white border-[#176b4d]"
                            : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                        }`}
                      >
                        <span>
                          {s.numero_selo}
                          {!poligonal.trim() && s.poligonal ? ` · ${s.poligonal}` : ""}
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

          <label className="flex items-center gap-2.5 min-h-[40px] px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={apenasCruzados}
              onChange={(e) => setApenasCruzados(e.target.checked)}
              className="w-4 h-4 accent-[#176b4d] rounded"
            />
            <span className="text-xs font-medium text-slate-700">
              Mostrar somente itens que cruzam exatamente com selos da aba{" "}
              <strong>Selos</strong>
            </span>
          </label>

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

          <div className="flex flex-wrap items-center justify-between gap-2 px-1">
            <h2 className="text-sm font-bold text-slate-800">
              {results.length === 0
                ? `Nenhum item encontrado em "${sheetNameFound}"`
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

          {results.length === 0 ? (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-1.5">
              <p className="text-sm font-semibold text-slate-800">
                Nenhuma linha combinou com o cruzamento
              </p>
              <p className="text-xs text-slate-500 leading-relaxed">
                Confira se a <strong>Coluna G</strong> da aba{" "}
                <strong>&quot;{sheetNameFound}&quot;</strong> está no formato{" "}
                <em>Poligonal - Localização</em> e se a concatenação das colunas{" "}
                <strong>I e J</strong> corresponde ao selo pesquisado.
              </p>
            </div>
          ) : (
            <div className="space-y-3">
              {results.map((item) => {
                const campos = [item.colM, item.colO, item.colP, item.colQ];
                const seloDisplay =
                  item.seloConcatenado || item.chaveConcatenada || "—";
                return (
                  <article
                    key={item.rowNumber}
                    className="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm space-y-3.5"
                  >
                    {/* Cabeçalho da linha, status do cruzamento e dados tratados (Col G + I+J) */}
                    <div className="space-y-2 border-b border-slate-100 pb-3">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="text-xs font-bold text-[#176b4d] font-mono-tabular">
                          Linha {item.rowNumber}
                        </span>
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
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 text-xs bg-slate-50 rounded-xl p-2.5 border border-slate-200/70">
                        <div className="min-w-0">
                          <span className="text-[11px] text-slate-500 block">
                            Poligonal (Col G)
                          </span>
                          <span className="font-bold text-slate-900 break-words">
                            {item.poligonalTratada || "—"}
                          </span>
                        </div>
                        <div className="min-w-0">
                          <span className="text-[11px] text-slate-500 block">
                            Localização (Col G)
                          </span>
                          <span className="font-bold text-slate-900 break-words">
                            {item.localizacaoTratada || "—"}
                          </span>
                        </div>
                        <div className="min-w-0">
                          <span className="text-[11px] text-slate-500 block">
                            Selo (Col I + J)
                          </span>
                          <span className="font-bold text-[#176b4d] font-mono-tabular break-words">
                            {seloDisplay}
                          </span>
                          {(item.colunaI || item.colunaJ) && (
                            <span className="text-[10px] text-slate-400 block font-mono-tabular">
                              I: {item.colunaI || "∅"} · J: {item.colunaJ || "∅"}
                            </span>
                          )}
                        </div>
                      </div>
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
                <p className="text-xs font-bold text-[#176b4d] font-mono-tabular">
                  Linha {activeItem.rowNumber} · aba &quot;{sheetNameFound}&quot;
                </p>
                <h3 className="text-base font-bold text-slate-900 mt-0.5">
                  Lançar Adição e Supressão
                </h3>
                <p className="text-xs text-slate-500 mt-0.5 break-words">
                  {[
                    activeItem.poligonalTratada,
                    activeItem.localizacaoTratada,
                    activeItem.seloConcatenado || activeItem.chaveConcatenada,
                  ]
                    .filter(Boolean)
                    .join(" · ")}
                </p>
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
    </div>
  );
};
