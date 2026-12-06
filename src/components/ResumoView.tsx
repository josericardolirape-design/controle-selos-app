import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertCircle,
  AlertTriangle,
  BarChart3,
  CalendarClock,
  CheckCircle2,
  Clock,
  Download,
  MapPin,
  RefreshCw,
  Search,
  Share2,
  TrendingUp,
} from "lucide-react";
import { computeOfflineResumo, db } from "../db/dexieDb";
import { useIsDesktop } from "../hooks/useIsDesktop";
import { getSupabaseClient } from "../lib/supabaseClient";
import { syncColunaWFromGoogleSheets } from "../services/sheetsImporter";
import type {
  AreaItem,
  PoligonalItem,
  ResumoResponse,
  SeloItem,
  ServicoSeloItem,
} from "../types/checklist";
import {
  firstDayOfMonthIso,
  formatCurrencyBRL,
  formatDateBR,
  normalizeArea,
  normalizeText,
  todayIsoDate,
} from "../services/checklistClient";
import {
  computeControlePrazosSelos,
  computePrevisoesContrato,
  computeSelosOrcamentoResumo,
  SELO_TETO_ORCAMENTO,
} from "../utils/executiveAnalytics";
import {
  shareOrDownloadResumoPdf,
  type ResumoLocalizacaoItem,
} from "../utils/resumoPdf";
import { getConstrutoraTheme } from "../utils/construtoraTheme";

interface ResumoViewProps {
  construtoras: string[];
  areas: AreaItem[];
  poligonaisDetalhadas?: PoligonalItem[];
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  gasUrl?: string;
  isOnline?: boolean;
  isConnected: boolean;
  syncVersion?: number;
  onOpenSetup: () => void;
}

type ResumoSubTab = "geral" | "prazos" | "teto";
type PrazoFilter = "todos" | "em_atraso" | "dentro_do_prazo";
type TetoListFilter = "acima" | "todos";

function formatDurationEstimate(days: number): string {
  if (days <= 0) return "Concluído";
  if (days === 1) return "~1 dia";
  if (days < 45) return `~${days} dias`;
  const months = (days / 30).toLocaleString("pt-BR", {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  });
  return `~${days} dias (${months} meses)`;
}

export const ResumoView: React.FC<ResumoViewProps> = ({
  construtoras,
  areas,
  poligonaisDetalhadas = [],
  selosEmAndamento,
  selosTodos,
  gasUrl,
  isOnline = true,
  isConnected,
  syncVersion = 0,
  onOpenSetup,
}) => {
  const isDesktop = useIsDesktop();
  const [inicio, setInicio] = useState(firstDayOfMonthIso);
  const [fim, setFim] = useState(todayIsoDate);
  const [construtora, setConstrutora] = useState("");
  const [localizacao, setLocalizacao] = useState("");
  const [data, setData] = useState<ResumoResponse | null>(null);
  const [allSelosCache, setAllSelosCache] = useState<SeloItem[]>([]);
  const [allServicosCache, setAllServicosCache] = useState<ServicoSeloItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [pdfFeedback, setPdfFeedback] = useState<string | null>(null);
  const [exportingPdf, setExportingPdf] = useState(false);

  // Navegação em sub-abas limpas (2 no celular, 3 no PC)
  const [subTab, setSubTab] = useState<ResumoSubTab>("geral");
  const [prazoFilter, setPrazoFilter] = useState<PrazoFilter>("todos");
  const [tetoListFilter, setTetoListFilter] = useState<TetoListFilter>("acima");
  const [searchTeto, setSearchTeto] = useState("");

  // Sincronização direta da Coluna W da planilha (PC apenas)
  const [syncingColW, setSyncingColW] = useState(false);
  const [colWProgress, setColWProgress] = useState("");
  const [colWMessage, setColWMessage] = useState<{
    type: "success" | "warning" | "error";
    text: string;
  } | null>(null);
  const autoSyncedColWRef = useRef(false);

  // Garante que no celular a aba de valores nunca seja exibida
  const activeSubTab: ResumoSubTab = !isDesktop && subTab === "teto" ? "geral" : subTab;

  const localizacoesDisponiveis = useMemo(() => {
    const targetComp = construtora ? normalizeText(construtora) : "";
    const seen = new Map<string, string>();
    for (const a of areas) {
      if (targetComp && normalizeText(a.construtora) !== targetComp) continue;
      const key = normalizeArea(a.nome);
      if (key && !seen.has(key)) seen.set(key, a.nome);
    }
    return Array.from(seen.values()).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { sensitivity: "base" }),
    );
  }, [areas, construtora]);

  useEffect(() => {
    if (!localizacao) return;
    const stillValid = localizacoesDisponiveis.some(
      (loc) => normalizeArea(loc) === normalizeArea(localizacao),
    );
    if (!stillValid) {
      setLocalizacao("");
    }
  }, [localizacoesDisponiveis, localizacao]);

  const loadResumo = useCallback(async () => {
    setLoading(true);
    setError("");
    try {
      const [res, selosDexie, servicosDexie] = await Promise.all([
        computeOfflineResumo(db, {
          inicio,
          fim,
          construtora: construtora || undefined,
          localizacao: localizacao || undefined,
        }),
        db.selos.filter((s) => !s.deleted_at).toArray(),
        db.servicos_selos.toArray(),
      ]);
      setData(res);
      setAllSelosCache(selosDexie);
      setAllServicosCache(servicosDexie);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Erro ao calcular resumo local.");
    } finally {
      setLoading(false);
    }
  }, [inicio, fim, construtora, localizacao]);

  useEffect(() => {
    void loadResumo();
  }, [loadResumo, areas, selosEmAndamento, syncVersion]);

  const selosAtivos = useMemo(
    () => (allSelosCache.length > 0 ? allSelosCache : selosTodos || selosEmAndamento),
    [allSelosCache, selosTodos, selosEmAndamento],
  );

  const formatDecimal = (value: number | null | undefined, digits = 2) => {
    if (value === null || value === undefined || Number.isNaN(value)) return "—";
    return value.toLocaleString("pt-BR", {
      minimumFractionDigits: digits,
      maximumFractionDigits: digits,
    });
  };

  const totalEmAndamento = useMemo(() => {
    if (!construtora) {
      return selosEmAndamento.filter((s) => s.status === "em_andamento").length;
    }
    const targetComp = normalizeText(construtora);
    const compByArea = new Map<string, string>();
    areas.forEach((a) => compByArea.set(normalizeArea(a.nome), normalizeText(a.construtora)));
    return selosEmAndamento.filter(
      (s) =>
        s.status === "em_andamento" &&
        compByArea.get(normalizeArea(s.localizacao)) === targetComp,
    ).length;
  }, [selosEmAndamento, areas, construtora]);

  const resumoPorLocalizacao = useMemo<ResumoLocalizacaoItem[]>(() => {
    if (!data) return [];

    const areaByKey = new Map<string, AreaItem>();
    areas.forEach((a) => areaByKey.set(normalizeArea(a.nome), a));

    const groups = new Map<
      string,
      {
        localizacao: string;
        construtora: string;
        finalizados: number;
        somaDias: number;
        emAndamento: number;
        poligonais: Set<string>;
      }
    >();

    const ensureGroup = (locName: string, compName: string) => {
      const key = normalizeArea(locName);
      let entry = groups.get(key);
      if (!entry) {
        const matchedArea = areaByKey.get(key);
        entry = {
          localizacao: matchedArea?.nome || locName,
          construtora: compName || matchedArea?.construtora || "Sem construtora",
          finalizados: 0,
          somaDias: 0,
          emAndamento: 0,
          poligonais: new Set<string>(),
        };
        groups.set(key, entry);
      }
      return entry;
    };

    data.finalizados.forEach((item) => {
      const entry = ensureGroup(item.localizacao, item.construtora);
      entry.finalizados += 1;
      entry.somaDias += Number(item.duracao_dias) || 0;
      if (item.poligonal !== undefined && item.poligonal !== null && String(item.poligonal).trim()) {
        entry.poligonais.add(String(item.poligonal).trim());
      }
    });

    const targetComp = construtora ? normalizeText(construtora) : "";
    const targetLoc = localizacao ? normalizeArea(localizacao) : "";
    selosEmAndamento.forEach((selo) => {
      if (selo.status !== "em_andamento") return;
      const area = areaByKey.get(normalizeArea(selo.localizacao));
      const compName = area?.construtora || "Sem construtora";
      if (targetComp && normalizeText(compName) !== targetComp) return;
      if (targetLoc && normalizeArea(selo.localizacao) !== targetLoc) return;
      const entry = ensureGroup(selo.localizacao, compName);
      entry.emAndamento += 1;
      if (selo.poligonal) {
        entry.poligonais.add(String(selo.poligonal).trim());
      }
    });

    const previstosByArea = new Map<string, number>();
    for (const p of poligonaisDetalhadas) {
      if (
        p.qtd_selos_previstos === null ||
        p.qtd_selos_previstos === undefined ||
        !Number.isFinite(Number(p.qtd_selos_previstos))
      ) {
        continue;
      }
      const key = normalizeArea(p.localizacao);
      previstosByArea.set(
        key,
        (previstosByArea.get(key) || 0) + Math.max(0, Math.round(Number(p.qtd_selos_previstos))),
      );
    }

    return Array.from(groups.values())
      .map((g) => {
        const key = normalizeArea(g.localizacao);
        const previstos = previstosByArea.has(key) ? previstosByArea.get(key)! : null;
        return {
          localizacao: g.localizacao,
          construtora: g.construtora,
          finalizados: g.finalizados,
          previstos,
          mediaDias: g.finalizados > 0 ? g.somaDias / g.finalizados : null,
          emAndamento: g.emAndamento,
          poligonais: Array.from(g.poligonais).sort((a, b) =>
            a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
          ),
        };
      })
      .sort(
        (a, b) =>
          b.finalizados - a.finalizados ||
          b.emAndamento - a.emAndamento ||
          a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" }),
      );
  }, [data, areas, poligonaisDetalhadas, selosEmAndamento, construtora, localizacao]);

  // Auditoria de teto orçamentário (exclusivo PC)
  const orcamentoResumo = useMemo(() => {
    if (!isDesktop) return null;
    return computeSelosOrcamentoResumo({
      servicos: allServicosCache,
      selos: selosAtivos,
      areas,
      construtora: construtora || undefined,
      localizacao: localizacao || undefined,
    });
  }, [isDesktop, allServicosCache, selosAtivos, areas, construtora, localizacao]);

  const selosOrcamentoFiltrados = useMemo(() => {
    if (!orcamentoResumo) return [];
    const baseList =
      tetoListFilter === "acima"
        ? orcamentoResumo.selosAcimaTeto
        : orcamentoResumo.todosAuditados;
    const term = normalizeText(searchTeto);
    if (!term) return baseList;
    return baseList.filter(
      (item) =>
        normalizeText(item.numeroSelo).includes(term) ||
        normalizeArea(item.localizacao).includes(normalizeArea(term)) ||
        normalizeText(item.poligonal).includes(term) ||
        normalizeText(item.proprietario).includes(term) ||
        normalizeText(item.construtora).includes(term),
    );
  }, [orcamentoResumo, tetoListFilter, searchTeto]);

  const previsoesContrato = useMemo(() => {
    if (!isDesktop) return null;
    return computePrevisoesContrato({
      areas,
      poligonais: poligonaisDetalhadas,
      selos: selosAtivos,
      construtora: construtora || undefined,
      localizacao: localizacao || undefined,
    });
  }, [isDesktop, areas, poligonaisDetalhadas, selosAtivos, construtora, localizacao]);

  const controlePrazos = useMemo(
    () =>
      computeControlePrazosSelos({
        areas,
        selos: selosAtivos,
        construtora: construtora || undefined,
        localizacao: localizacao || undefined,
      }),
    [areas, selosAtivos, construtora, localizacao],
  );

  const prazosFiltrados = useMemo(() => {
    if (prazoFilter === "todos") return controlePrazos.itens;
    return controlePrazos.itens.filter((i) => i.statusPrazo === prazoFilter);
  }, [controlePrazos.itens, prazoFilter]);

  const handleSyncColunaW = useCallback(async () => {
    if (syncingColW || !isOnline) return;
    setSyncingColW(true);
    setColWMessage(null);
    setColWProgress("Iniciando leitura da Coluna W na Google Planilha...");
    try {
      const summary = await syncColunaWFromGoogleSheets({
        gasUrl,
        supabase: getSupabaseClient(),
        onProgress: setColWProgress,
      });
      await loadResumo();
      if (summary.needsScriptUpdate && summary.rowsUpdated === 0 && summary.rowsInserted === 0) {
        setColWMessage({
          type: "warning",
          text: `O Apps Script conectado (${summary.scriptVersion || "versão antiga"}) ainda não envia a Coluna W. Atualize o código na planilha para a versão v2.8 (aba Fila & Sync) e clique aqui novamente.`,
        });
      } else if (summary.rowsUpdated === 0 && summary.rowsInserted === 0) {
        setColWMessage({
          type: "warning",
          text: `Consultados ${summary.sealsQueried} selos na planilha, mas nenhuma linha retornou valor numérico na Coluna W. Verifique se a fórmula da Coluna W está preenchida na aba 'serviços selos'.`,
        });
      } else {
        setColWMessage({
          type: "success",
          text: `Coluna W atualizada diretamente da planilha em ${summary.rowsUpdated + summary.rowsInserted} serviços (${summary.sealsQueried} selos verificados).`,
        });
      }
    } catch (err) {
      setColWMessage({
        type: "error",
        text: err instanceof Error ? err.message : "Não foi possível ler a Coluna W da planilha.",
      });
    } finally {
      setSyncingColW(false);
      setColWProgress("");
    }
  }, [syncingColW, isOnline, gasUrl, loadResumo]);

  // Ao abrir Teto Orçamentário no PC pela primeira vez, busca Coluna W automaticamente se ainda faltar
  useEffect(() => {
    if (
      isDesktop &&
      activeSubTab === "teto" &&
      isOnline &&
      Boolean(gasUrl?.trim()) &&
      orcamentoResumo &&
      orcamentoResumo.totalAuditados === 0 &&
      !autoSyncedColWRef.current &&
      !syncingColW
    ) {
      autoSyncedColWRef.current = true;
      void handleSyncColunaW();
    }
  }, [isDesktop, activeSubTab, isOnline, gasUrl, orcamentoResumo, syncingColW, handleSyncColunaW]);

  const filtroSubtitulo = [construtora, localizacao].filter(Boolean).join(" · ");

  const handleExportPdf = async (preferShare: boolean) => {
    if (!data || exportingPdf) return;
    setExportingPdf(true);
    setPdfFeedback(null);
    try {
      const result = await shareOrDownloadResumoPdf(
        {
          data,
          localizacoes: resumoPorLocalizacao,
          construtoraFiltro: construtora,
          localizacaoFiltro: localizacao,
          totalEmAndamento,
        },
        preferShare,
      );
      if (result === "shared") {
        setPdfFeedback("Resumo em PDF pronto para envio.");
      } else if (result === "downloaded") {
        setPdfFeedback("Arquivo PDF baixado com sucesso.");
      }
      if (result !== "cancelled") {
        window.setTimeout(() => setPdfFeedback(null), 4000);
      }
    } catch {
      setPdfFeedback("Não foi possível gerar o PDF neste dispositivo.");
    } finally {
      setExportingPdf(false);
    }
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div className="space-y-1.5">
          <p className="text-xs font-semibold tracking-wider text-blue-700 uppercase">
            Desempenho da equipe
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Resumo
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            {isDesktop
              ? "Escolha a visualização abaixo para acompanhar indicadores, previsões de término e teto orçamentário."
              : "Resumo de campo e controle de prazos das obras em andamento (funciona offline)."}
          </p>
        </div>

        {data && activeSubTab === "geral" && (
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => void handleExportPdf(true)}
              disabled={exportingPdf}
              className="min-h-[44px] px-4 rounded-xl bg-blue-700 hover:bg-blue-800 active:scale-[0.99] disabled:opacity-60 text-white text-sm font-semibold whitespace-nowrap flex items-center gap-2 transition-all"
            >
              <Share2 className="w-4 h-4" />
              <span>{exportingPdf ? "Gerando PDF..." : "Enviar resumo (PDF)"}</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportPdf(false)}
              disabled={exportingPdf}
              aria-label="Baixar resumo em PDF"
              className="min-h-[44px] px-3.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-60 text-slate-700 text-xs font-semibold whitespace-nowrap flex items-center gap-1.5 transition-colors"
            >
              <Download className="w-4 h-4" />
              <span>Baixar PDF</span>
            </button>
          </div>
        )}
      </div>

      {/* Sub-abas limpas e acessíveis (2 no Celular, 3 no PC) */}
      <div
        role="tablist"
        aria-label="Seções do Resumo"
        className={`grid ${isDesktop ? "grid-cols-3" : "grid-cols-2"} gap-1.5 rounded-2xl bg-slate-200/75 p-1.5`}
      >
        <button
          type="button"
          role="tab"
          aria-selected={activeSubTab === "geral"}
          onClick={() => setSubTab("geral")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-1.5 transition-all ${
            activeSubTab === "geral"
              ? "bg-white text-blue-700 shadow-xs"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <BarChart3 className="w-4 h-4 shrink-0" />
          <span>Visão Geral</span>
        </button>

        <button
          type="button"
          role="tab"
          aria-selected={activeSubTab === "prazos"}
          onClick={() => setSubTab("prazos")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-1.5 transition-all ${
            activeSubTab === "prazos"
              ? "bg-white text-blue-700 shadow-xs"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <Clock className="w-4 h-4 shrink-0" />
          <span>{isDesktop ? "Previsões & Prazos" : "Prazos"}</span>
          {controlePrazos.emAtrasoCount > 0 && (
            <span className="inline-flex items-center justify-center min-w-[20px] h-5 px-1.5 rounded-full bg-rose-600 text-white text-[10px] font-bold font-mono-tabular">
              {controlePrazos.emAtrasoCount}
            </span>
          )}
        </button>

        {isDesktop && (
          <button
            type="button"
            role="tab"
            aria-selected={activeSubTab === "teto"}
            onClick={() => setSubTab("teto")}
            className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-1.5 transition-all ${
              activeSubTab === "teto"
                ? "bg-white text-rose-700 shadow-xs"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <TrendingUp className="w-4 h-4 shrink-0" />
            <span>Teto Orçamentário</span>
            {orcamentoResumo && orcamentoResumo.totalAcimaTeto > 0 && (
              <span className="inline-flex items-center justify-center min-w-[20px] h-5 px-1.5 rounded-full bg-rose-600 text-white text-[10px] font-bold font-mono-tabular">
                {orcamentoResumo.totalAcimaTeto}
              </span>
            )}
          </button>
        )}
      </div>

      {pdfFeedback && (
        <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-4 py-2.5 text-xs font-medium text-emerald-900">
          {pdfFeedback}
        </div>
      )}

      {/* Filtros */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex items-center justify-between gap-3">
          <div>
            <p className="text-xs font-semibold tracking-wider text-blue-700 uppercase">
              {activeSubTab === "prazos"
                ? "Filtro de obras e previsões"
                : activeSubTab === "teto"
                  ? "Filtro de auditoria (Coluna W)"
                  : "Filtro de selos finalizados"}
            </p>
            <h2 className="text-base font-bold text-slate-900">
              {activeSubTab === "geral" ? "Período" : "Localização e construtora"}
            </h2>
          </div>
          <button
            type="button"
            onClick={() => {
              if (isConnected) onOpenSetup();
              void loadResumo();
            }}
            disabled={loading}
            className="min-h-[44px] px-3.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-2 disabled:opacity-60"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} />
            <span>{loading ? "Atualizando..." : "Atualizar"}</span>
          </button>
        </div>

        <div
          className={`grid grid-cols-1 sm:grid-cols-2 ${
            activeSubTab === "geral" ? "lg:grid-cols-4" : "lg:grid-cols-2"
          } gap-4`}
        >
          {activeSubTab === "geral" && (
            <>
              <div>
                <label htmlFor="resumo-inicio" className="block text-xs font-semibold text-slate-700 mb-1.5">
                  Data de início
                </label>
                <input
                  id="resumo-inicio"
                  type="date"
                  value={inicio}
                  onChange={(e) => setInicio(e.target.value)}
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>
              <div>
                <label htmlFor="resumo-fim" className="block text-xs font-semibold text-slate-700 mb-1.5">
                  Data de fim
                </label>
                <input
                  id="resumo-fim"
                  type="date"
                  value={fim}
                  onChange={(e) => setFim(e.target.value)}
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
              </div>
            </>
          )}
          <div>
            <label
              htmlFor="resumo-construtora"
              className="block text-xs font-semibold text-slate-700 mb-1.5"
            >
              Estratificar detalhamento por construtora
            </label>
            <select
              id="resumo-construtora"
              value={construtora}
              onChange={(e) => setConstrutora(e.target.value)}
              className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
            >
              <option value="">Todas as construtoras</option>
              {construtoras.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label
              htmlFor="resumo-localizacao"
              className="block text-xs font-semibold text-slate-700 mb-1.5"
            >
              Filtrar por localização (opcional)
            </label>
            <select
              id="resumo-localizacao"
              value={localizacao}
              onChange={(e) => setLocalizacao(e.target.value)}
              className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
            >
              <option value="">Todas as localizações</option>
              {localizacoesDisponiveis.map((loc) => (
                <option key={loc} value={loc}>
                  {loc}
                </option>
              ))}
            </select>
          </div>
        </div>

        {activeSubTab === "geral" && (
          <p className="text-xs text-slate-500">
            O período considera a data de fim dos selos e a data das visitorias. O resumo total construtoras soma
            todas as construtoras; o filtro altera o detalhamento por localização e selos abaixo.
          </p>
        )}

        {error && (
          <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-700 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{error}</span>
          </div>
        )}
      </section>

      {/* ABA: VISÃO GERAL (PC e Celular) */}
      {data && activeSubTab === "geral" && (
        <>
          {/* 1. Resumo Total */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h2 className="text-base font-bold text-slate-900">Resumo total construtoras</h2>
                <p className="text-xs text-slate-500 font-mono-tabular">
                  {formatDateBR(data.resumo.inicio)} a {formatDateBR(data.resumo.fim)}
                </p>
              </div>
              <div className="text-xs font-semibold text-[#176b4d] font-mono-tabular">
                {totalEmAndamento} em andamento atualmente
              </div>
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">Finalizados</div>
                <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                  {data.resumo.finalizados}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">Total de selos</div>
                <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                  {data.resumo.total_selos ?? 0}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">% Executado</div>
                <div className="text-2xl font-bold font-mono-tabular text-[#176b4d]">
                  {data.resumo.percentual_executado !== null &&
                  data.resumo.percentual_executado !== undefined
                    ? `${formatDecimal(data.resumo.percentual_executado, 1)}%`
                    : "—"}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">Média de efetivo</div>
                <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                  {formatDecimal(data.resumo.media_efetivo, 2)}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">Tempo médio de execução</div>
                <div className="text-2xl font-bold font-mono-tabular text-[#176b4d]">
                  {data.resumo.tempo_medio_execucao !== null &&
                  data.resumo.tempo_medio_execucao !== undefined
                    ? `${formatDecimal(data.resumo.tempo_medio_execucao, 1)} d`
                    : "—"}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">Localizações</div>
                <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                  {data.resumo.total_localizacoes}
                </div>
              </div>
            </div>
          </section>

          {/* 2. Desempenho por Construtora (diretamente abaixo do Resumo total) */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h2 className="text-base font-bold text-slate-900">Desempenho por construtora</h2>
              <BarChart3 className="w-4 h-4 text-slate-400" />
            </div>

            {data.resumo_construtoras.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhum registro encontrado neste período.
              </p>
            ) : (
              <div className="overflow-x-auto -mx-4 sm:mx-0">
                <table className="w-full text-left border-collapse min-w-[540px]">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500">
                      <th className="py-2.5 px-4 sm:px-3">Construtora</th>
                      <th className="py-2.5 px-3 text-right">Finalizados</th>
                      <th className="py-2.5 px-3 text-right">Total de selos</th>
                      <th className="py-2.5 px-3 text-right">% Executado</th>
                      <th className="py-2.5 px-3 text-right">Média efetivo</th>
                      <th className="py-2.5 px-4 sm:px-3 text-right">Produtividade</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {data.resumo_construtoras.map((item) => {
                      const compTheme = getConstrutoraTheme(item.construtora);
                      return (
                        <tr key={item.construtora} className="hover:bg-slate-50/70">
                          <td className="py-3 px-4 sm:px-3">
                            <span
                              className={`inline-flex items-center gap-2 px-2.5 py-1 rounded-lg border text-xs font-bold ${compTheme.badgeClass}`}
                            >
                              <span className={`w-2 h-2 rounded-full ${compTheme.dotClass}`} />
                              <span>{item.construtora}</span>
                            </span>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-tabular text-slate-800">
                            {item.finalizados}
                          </td>
                          <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                            {item.total_selos ?? 0}
                          </td>
                          <td className="py-3 px-3 text-right font-mono-tabular font-semibold text-[#176b4d]">
                            {item.percentual_executado !== null &&
                            item.percentual_executado !== undefined
                              ? `${formatDecimal(item.percentual_executado, 1)}%`
                              : "—"}
                          </td>
                          <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                            {formatDecimal(item.media_efetivo, 2)}
                          </td>
                          <td className="py-3 px-4 sm:px-3 text-right font-mono-tabular font-semibold text-[#176b4d]">
                            {formatDecimal(item.produtividade, 4)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </section>

          {/* 3. Resumo por Localização */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2.5">
                <h2 className="text-base font-bold text-slate-900">
                  Resumo por localização {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
                </h2>
                <span className="inline-flex items-center justify-center min-w-[26px] h-6 px-2 rounded-full bg-[#176b4d]/12 text-[#176b4d] text-xs font-bold font-mono-tabular">
                  {resumoPorLocalizacao.length}
                </span>
              </div>
              <MapPin className="w-4 h-4 text-[#176b4d] shrink-0" />
            </div>

            {resumoPorLocalizacao.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhuma localização com registros neste período.
              </p>
            ) : (
              <div className="divide-y divide-slate-100">
                {resumoPorLocalizacao.map((loc) => {
                  const compTheme = getConstrutoraTheme(loc.construtora);
                  return (
                    <div
                      key={loc.localizacao}
                      className="py-3.5 first:pt-0 last:pb-0 flex flex-col sm:flex-row sm:items-center justify-between gap-3"
                    >
                      <div className="min-w-0 space-y-1">
                        <div className="text-sm font-bold text-slate-900 truncate">
                          {loc.localizacao}
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500">
                          <span
                            className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                          >
                            <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                            <span>{loc.construtora}</span>
                          </span>
                          {loc.poligonais.length > 0 && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono-tabular">
                                Poligonal {loc.poligonais.join(", ")}
                              </span>
                            </>
                          )}
                        </div>
                      </div>

                      <div
                        className={`grid ${
                          loc.previstos !== null && loc.previstos !== undefined
                            ? "grid-cols-2 sm:flex"
                            : "grid-cols-3 sm:flex"
                        } gap-3 sm:items-center sm:gap-6 shrink-0`}
                      >
                        <div>
                          <div className="text-[11px] text-slate-500">Finalizados</div>
                          <div className="text-base font-bold font-mono-tabular text-[#176b4d]">
                            {loc.finalizados}
                          </div>
                        </div>
                        {loc.previstos !== null && loc.previstos !== undefined && (
                          <div>
                            <div className="text-[11px] text-slate-500">Previstos</div>
                            <div className="text-base font-bold font-mono-tabular text-slate-900">
                              {loc.previstos}
                              {loc.previstos > 0 && (
                                <span className="ml-1 text-[11px] font-semibold text-[#176b4d]">
                                  ({Math.min(100, Math.round((loc.finalizados / loc.previstos) * 100))}%)
                                </span>
                              )}
                            </div>
                          </div>
                        )}
                        <div>
                          <div className="text-[11px] text-slate-500">Em andamento</div>
                          <div className="text-base font-bold font-mono-tabular text-slate-900">
                            {loc.emAndamento}
                          </div>
                        </div>
                        <div>
                          <div className="text-[11px] text-slate-500">Média (dias)</div>
                          <div className="text-base font-bold font-mono-tabular text-slate-800">
                            {loc.mediaDias !== null ? formatDecimal(loc.mediaDias, 1) : "—"}
                          </div>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </section>

          {/* 4. Detalhamento de Selos Finalizados */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h2 className="text-base font-bold text-slate-900">
                Selos finalizados {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
              </h2>
              <span className="text-xs font-mono-tabular text-slate-500">
                {data.finalizados.length} itens
              </span>
            </div>

            {data.finalizados.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhum selo finalizado para o filtro selecionado.
              </p>
            ) : (
              <div className="divide-y divide-slate-100">
                {data.finalizados.map((selo, idx) => {
                  const compTheme = getConstrutoraTheme(selo.construtora);
                  return (
                    <div
                      key={`${selo.localizacao}-${selo.poligonal}-${selo.numero_selo}-${idx}`}
                      className="py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2"
                    >
                      <div className="min-w-0 space-y-1">
                        <div className="text-sm font-bold text-slate-900">
                          <span className="font-mono-tabular">Selo {selo.numero_selo}</span>{" "}
                          <span className="text-slate-400 font-normal">·</span>{" "}
                          <span>{selo.localizacao}</span>
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500">
                          <span
                            className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                          >
                            <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                            <span>{selo.construtora}</span>
                          </span>
                          <span aria-hidden="true">·</span>
                          <span>{selo.poligonal}</span>
                        </div>
                      </div>
                      <div className="text-xs text-slate-600 font-mono-tabular shrink-0">
                        {formatDateBR(selo.data_inicio)} → {formatDateBR(selo.data_fim)}{" "}
                        <span aria-hidden="true">·</span> {selo.duracao_dias}{" "}
                        {selo.duracao_dias === 1 ? "dia" : "dias"}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </section>
        </>
      )}

      {/* ABA: PREVISÕES & PRAZOS (No PC mostra previsões + controle de prazos; no Celular mostra controle de prazos limpo) */}
      {activeSubTab === "prazos" && (
        <div className="space-y-5">
          {isDesktop && previsoesContrato && (
            <section className="bg-white rounded-2xl border border-slate-200 p-5 space-y-5">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-semibold tracking-wider text-blue-700 uppercase">
                    Projeção gerencial
                  </p>
                  <h2 className="text-base font-bold text-slate-900">
                    Previsão de término — áreas e contrato global da empresa
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Calculada sobre todo o histórico de selos finalizados, ritmo real de entregas (dias por selo) e quantidade estimada/prevista de selos.
                  </p>
                </div>
                <CalendarClock className="w-5 h-5 text-blue-700 shrink-0" />
              </div>

              {previsoesContrato.porConstrutora.length > 0 && (
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  {previsoesContrato.porConstrutora.map((comp) => {
                    const compTheme = getConstrutoraTheme(comp.construtora);
                    return (
                      <div
                        key={comp.construtora}
                        className={`rounded-2xl border p-4 space-y-3 ${compTheme.accentBorderClass} ${compTheme.cardTintClass}`}
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span
                            className={`inline-flex items-center gap-2 px-2.5 py-1 rounded-lg border text-xs font-bold ${compTheme.badgeClass}`}
                          >
                            <span className={`w-2 h-2 rounded-full ${compTheme.dotClass}`} />
                            <span>{comp.construtora}</span>
                          </span>
                          <span className="text-xs text-slate-500 font-mono-tabular">
                            {comp.qtdAreas} {comp.qtdAreas === 1 ? "área" : "áreas"}
                          </span>
                        </div>

                        <div className="space-y-1.5">
                          <div className="flex items-center justify-between text-xs">
                            <span className="font-semibold text-slate-700 font-mono-tabular">
                              {comp.finalizados} / {comp.totalEstimado} selos entregues (
                              {formatDecimal(comp.percentualConcluido, 1)}%)
                            </span>
                            <span className="font-semibold text-slate-600 font-mono-tabular">
                              {comp.restantes} restantes
                            </span>
                          </div>
                          <div className="h-2 rounded-full bg-slate-200 overflow-hidden">
                            <div
                              className={`h-full rounded-full ${compTheme.dotClass} transition-all`}
                              style={{ width: `${Math.min(100, comp.percentualConcluido)}%` }}
                            />
                          </div>
                        </div>

                        <div className="grid grid-cols-3 gap-3 pt-1 text-xs">
                          <div>
                            <div className="text-slate-500">Tempo médio exec.</div>
                            <div className="font-bold font-mono-tabular text-slate-900">
                              {comp.tempoMedioExecucaoDias !== null
                                ? `${formatDecimal(comp.tempoMedioExecucaoDias, 1)} d`
                                : "—"}
                            </div>
                          </div>
                          <div>
                            <div className="text-slate-500">Ritmo entregas</div>
                            <div className="font-bold font-mono-tabular text-slate-900">
                              {comp.mediaDiasPorEntrega !== null
                                ? `${formatDecimal(comp.mediaDiasPorEntrega, 2)} d/selo`
                                : "—"}
                            </div>
                          </div>
                          <div>
                            <div className="text-slate-500">Previsão contrato</div>
                            <div className="font-bold font-mono-tabular text-blue-800">
                              {comp.concluido
                                ? "Concluído"
                                : comp.dataPrevisaoIso
                                  ? formatDateBR(comp.dataPrevisaoIso)
                                  : "Sem histórico"}
                            </div>
                            {comp.diasRestantes !== null && comp.diasRestantes > 0 && (
                              <div className="text-[11px] text-slate-500 font-mono-tabular">
                                {formatDurationEstimate(comp.diasRestantes)}
                              </div>
                            )}
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}

              {previsoesContrato.porArea.length === 0 ? (
                <p className="text-sm text-slate-500 py-3 text-center">
                  Nenhuma área encontrada para o filtro selecionado.
                </p>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse min-w-[740px]">
                    <thead>
                      <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500">
                        <th className="py-2.5 px-3">Área / Localização</th>
                        <th className="py-2.5 px-3 text-right">Entregues / Estimado</th>
                        <th className="py-2.5 px-3 text-right">Em andam.</th>
                        <th className="py-2.5 px-3 text-right">Restantes</th>
                        <th className="py-2.5 px-3 text-right">Tempo médio</th>
                        <th className="py-2.5 px-3 text-right">Ritmo entrega</th>
                        <th className="py-2.5 px-3 text-right">Previsão de término</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-sm">
                      {previsoesContrato.porArea.map((area) => {
                        const compTheme = getConstrutoraTheme(area.construtora);
                        return (
                          <tr key={area.localizacao} className="hover:bg-slate-50/70">
                            <td className="py-3 px-3">
                              <div className="font-bold text-slate-900">{area.localizacao}</div>
                              <div className="flex items-center gap-1.5 mt-0.5">
                                <span
                                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                                >
                                  <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                  <span>{area.construtora}</span>
                                </span>
                                {!area.usandoPrevistos && area.totalEstimado > 0 && (
                                  <span className="text-[11px] text-slate-400">
                                    (base: selos cadastrados)
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular">
                              <span className="font-bold text-slate-900">{area.finalizados}</span>
                              <span className="text-slate-400"> / {area.totalEstimado}</span>
                              <span className="ml-1.5 text-xs font-semibold text-[#176b4d]">
                                ({formatDecimal(area.percentualConcluido, 0)}%)
                              </span>
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                              {area.emAndamento}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular font-semibold text-slate-900">
                              {area.restantes}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                              {area.tempoMedioExecucaoDias !== null
                                ? `${formatDecimal(area.tempoMedioExecucaoDias, 1)} d`
                                : "—"}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                              {area.mediaDiasPorEntrega !== null ? (
                                <span>
                                  {formatDecimal(area.mediaDiasPorEntrega, 2)} d/selo
                                  {area.usandoRitmoEmpresa && (
                                    <span className="block text-[10px] text-slate-400">
                                      ritmo empresa
                                    </span>
                                  )}
                                </span>
                              ) : (
                                "—"
                              )}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular">
                              {area.concluida ? (
                                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-bold">
                                  <CheckCircle2 className="w-3.5 h-3.5" />
                                  <span>Concluída</span>
                                </span>
                              ) : area.dataPrevisaoIso ? (
                                <div>
                                  <div className="font-bold text-blue-800">
                                    {formatDateBR(area.dataPrevisaoIso)}
                                  </div>
                                  {area.diasRestantes !== null && (
                                    <div className="text-[11px] text-slate-500">
                                      {formatDurationEstimate(area.diasRestantes)}
                                    </div>
                                  )}
                                </div>
                              ) : (
                                <span className="text-xs text-slate-400">Aguardando entregas</span>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </section>
          )}

          {/* Controle de prazos das obras em andamento (PC e Celular, sem valores em R$) */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="space-y-1">
              <div className="flex items-center justify-between gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Controle de prazos {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
                </h2>
                <Clock className="w-4 h-4 text-blue-700 shrink-0" />
              </div>
              <p className="text-xs text-slate-500">
                Compara o tempo em andamento de cada selo com a média histórica de execução da sua localização.
              </p>
            </div>

            <div className="grid grid-cols-3 gap-2.5 sm:gap-3">
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3 sm:p-3.5 space-y-0.5">
                <div className="text-[11px] sm:text-xs font-medium text-slate-500">Em andam.</div>
                <div className="text-xl sm:text-2xl font-bold font-mono-tabular text-slate-900">
                  {controlePrazos.totalEmAndamento}
                </div>
              </div>
              <div className="rounded-xl border border-rose-200 bg-rose-50/70 p-3 sm:p-3.5 space-y-0.5">
                <div className="text-[11px] sm:text-xs font-semibold text-rose-700">Em atraso</div>
                <div className="text-xl sm:text-2xl font-bold font-mono-tabular text-rose-700">
                  {controlePrazos.emAtrasoCount}
                </div>
              </div>
              <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-3 sm:p-3.5 space-y-0.5">
                <div className="text-[11px] sm:text-xs font-semibold text-emerald-700">No prazo</div>
                <div className="text-xl sm:text-2xl font-bold font-mono-tabular text-emerald-700">
                  {controlePrazos.dentroPrazoCount}
                </div>
              </div>
            </div>

            <div className="grid grid-cols-3 gap-1.5 rounded-xl bg-slate-100 p-1 max-w-md">
              <button
                type="button"
                onClick={() => setPrazoFilter("todos")}
                className={`min-h-[38px] rounded-lg text-xs font-bold transition-colors ${
                  prazoFilter === "todos" ? "bg-white text-slate-900 shadow-xs" : "text-slate-600"
                }`}
              >
                Todos ({controlePrazos.totalEmAndamento})
              </button>
              <button
                type="button"
                onClick={() => setPrazoFilter("em_atraso")}
                className={`min-h-[38px] rounded-lg text-xs font-bold transition-colors ${
                  prazoFilter === "em_atraso"
                    ? "bg-rose-600 text-white shadow-xs"
                    : "text-rose-700"
                }`}
              >
                Atraso ({controlePrazos.emAtrasoCount})
              </button>
              <button
                type="button"
                onClick={() => setPrazoFilter("dentro_do_prazo")}
                className={`min-h-[38px] rounded-lg text-xs font-bold transition-colors ${
                  prazoFilter === "dentro_do_prazo"
                    ? "bg-[#176b4d] text-white shadow-xs"
                    : "text-[#176b4d]"
                }`}
              >
                No prazo ({controlePrazos.dentroPrazoCount})
              </button>
            </div>

            {prazosFiltrados.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhum selo em andamento para o filtro selecionado.
              </p>
            ) : (
              <div className={isDesktop ? "grid grid-cols-1 md:grid-cols-2 gap-3" : "space-y-2.5"}>
                {prazosFiltrados.map((item) => {
                  const compTheme = getConstrutoraTheme(item.construtora);
                  const isAtraso = item.statusPrazo === "em_atraso";
                  const isNoPrazo = item.statusPrazo === "dentro_do_prazo";
                  return (
                    <article
                      key={item.id}
                      className={`rounded-2xl border bg-white p-4 space-y-3 border-l-4 ${
                        isAtraso
                          ? "border-rose-200 border-l-rose-600"
                          : isNoPrazo
                            ? "border-emerald-200 border-l-[#176b4d]"
                            : "border-slate-200 border-l-slate-400"
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="min-w-0 space-y-1">
                          <div className="text-sm font-bold text-slate-900">
                            <span className="font-mono-tabular">Selo {item.numeroSelo}</span>{" "}
                            <span className="text-slate-400 font-normal">·</span>{" "}
                            <span>{item.localizacao}</span>
                          </div>
                          <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500">
                            <span
                              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                            >
                              <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                              <span>{item.construtora}</span>
                            </span>
                            <span>·</span>
                            <span>Poligonal {item.poligonal}</span>
                          </div>
                        </div>

                        {isAtraso ? (
                          <span className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-[11px] font-bold">
                            <AlertTriangle className="w-3.5 h-3.5" />
                            <span>
                              Em atraso (+{formatDecimal(item.diferencaDias ?? 0, 1)} d)
                            </span>
                          </span>
                        ) : isNoPrazo ? (
                          <span className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] font-bold">
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            <span>Dentro do prazo</span>
                          </span>
                        ) : (
                          <span className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-200 text-slate-600 text-[11px] font-semibold">
                            <span>Sem média</span>
                          </span>
                        )}
                      </div>

                      <div className="grid grid-cols-2 gap-3 pt-2 border-t border-slate-100 text-xs">
                        <div>
                          <div className="text-[11px] text-slate-500">Em execução</div>
                          <div className="font-bold font-mono-tabular text-slate-900">
                            {item.diasEmAndamento} {item.diasEmAndamento === 1 ? "dia" : "dias"}{" "}
                            <span className="font-normal text-slate-500">
                              (desde {formatDateBR(item.dataInicio)})
                            </span>
                          </div>
                        </div>
                        <div>
                          <div className="text-[11px] text-slate-500">
                            {item.origemMedia === "construtora"
                              ? "Média da construtora"
                              : "Média da localização"}
                          </div>
                          <div className="font-bold font-mono-tabular text-slate-800">
                            {item.mediaReferenciaDias !== null
                              ? `${formatDecimal(item.mediaReferenciaDias, 1)} dias`
                              : "Sem histórico"}
                          </div>
                        </div>
                      </div>
                    </article>
                  );
                })}
              </div>
            )}
          </section>
        </div>
      )}

      {/* ABA EXCLUSIVA PC: TETO ORÇAMENTÁRIO (COLUNA W DA PLANILHA) */}
      {isDesktop && activeSubTab === "teto" && orcamentoResumo && (
        <section className="bg-white rounded-2xl border border-slate-200 p-5 space-y-4">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div>
              <p className="text-xs font-semibold tracking-wider text-rose-700 uppercase">
                Auditoria financeira (PC · Coluna W)
              </p>
              <h2 className="text-base font-bold text-slate-900">
                Selos acima do teto orçamentário ({formatCurrencyBRL(SELO_TETO_ORCAMENTO)})
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Soma a fórmula da Coluna W (Valor final = Saldo × Preço unitário) de todos os serviços de cada selo na Google Planilha.
              </p>
            </div>

            <button
              type="button"
              onClick={() => void handleSyncColunaW()}
              disabled={syncingColW || !isOnline}
              className="min-h-[42px] px-4 rounded-xl bg-rose-700 hover:bg-rose-800 disabled:opacity-60 text-white text-xs font-semibold flex items-center gap-2 shrink-0 transition-colors"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${syncingColW ? "animate-spin" : ""}`} />
              <span>
                {syncingColW ? "Lendo Coluna W..." : "Buscar Col. W da Planilha"}
              </span>
            </button>
          </div>

          {colWProgress && (
            <div className="rounded-xl border border-blue-200 bg-blue-50/70 px-4 py-2.5 text-xs font-medium text-blue-900 flex items-center gap-2">
              <RefreshCw className="w-3.5 h-3.5 animate-spin shrink-0" />
              <span>{colWProgress}</span>
            </div>
          )}

          {colWMessage && (
            <div
              className={`rounded-xl border px-4 py-3 text-xs font-medium ${
                colWMessage.type === "success"
                  ? "border-emerald-200 bg-emerald-50 text-emerald-900"
                  : colWMessage.type === "warning"
                    ? "border-amber-200 bg-amber-50 text-amber-900"
                    : "border-red-200 bg-red-50 text-red-900"
              }`}
            >
              {colWMessage.text}
            </div>
          )}

          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
              <div className="text-xs font-medium text-slate-500">Selos auditados (Col. W)</div>
              <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                {orcamentoResumo.totalAuditados}
              </div>
            </div>
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/60 p-3.5 space-y-1">
              <div className="text-xs font-semibold text-emerald-700">Conformes (≤ teto)</div>
              <div className="text-2xl font-bold font-mono-tabular text-emerald-700">
                {orcamentoResumo.totalConformes}
              </div>
            </div>
            <div
              className={`rounded-xl border p-3.5 space-y-1 ${
                orcamentoResumo.totalAcimaTeto > 0
                  ? "border-rose-200 bg-rose-50/70"
                  : "border-slate-200 bg-slate-50/70"
              }`}
            >
              <div
                className={`text-xs font-semibold ${
                  orcamentoResumo.totalAcimaTeto > 0 ? "text-rose-700" : "text-slate-500"
                }`}
              >
                Acima do orçado
              </div>
              <div
                className={`text-2xl font-bold font-mono-tabular ${
                  orcamentoResumo.totalAcimaTeto > 0 ? "text-rose-700" : "text-slate-900"
                }`}
              >
                {orcamentoResumo.totalAcimaTeto}
              </div>
            </div>
            <div
              className={`rounded-xl border p-3.5 space-y-1 ${
                orcamentoResumo.totalExcedente > 0
                  ? "border-rose-200 bg-rose-50/70"
                  : "border-slate-200 bg-slate-50/70"
              }`}
            >
              <div
                className={`text-xs font-semibold ${
                  orcamentoResumo.totalExcedente > 0 ? "text-rose-700" : "text-slate-500"
                }`}
              >
                Estouro acumulado
              </div>
              <div
                className={`text-xl font-bold font-mono-tabular ${
                  orcamentoResumo.totalExcedente > 0 ? "text-rose-700" : "text-slate-900"
                }`}
              >
                {formatCurrencyBRL(orcamentoResumo.totalExcedente)}
              </div>
            </div>
          </div>

          {orcamentoResumo.totalAuditados === 0 ? (
            <div className="rounded-xl border border-amber-200 bg-amber-50/70 px-4 py-3 text-xs text-amber-900">
              {orcamentoResumo.semValorFinalCount > 0
                ? `Existem ${orcamentoResumo.semValorFinalCount} selos aguardando leitura da Coluna W. Clique em "Buscar Col. W da Planilha" acima (com o Apps Script v2.8 implantado na planilha) para carregar os valores.`
                : "Nenhum registro de serviços selos sincronizado no cache local ainda. Clique em 'Buscar Col. W da Planilha' para carregar da Google Planilha."}
            </div>
          ) : (
            <div className="space-y-3">
              {orcamentoResumo.totalAcimaTeto === 0 && (
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 px-4 py-3 text-xs font-semibold text-emerald-900 flex items-center gap-2">
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                  <span>
                    Todos os {orcamentoResumo.totalAuditados} selos auditados estão Conforme (dentro do teto de{" "}
                    {formatCurrencyBRL(SELO_TETO_ORCAMENTO)}).
                  </span>
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="grid grid-cols-2 gap-1.5 rounded-xl bg-slate-100 p-1">
                  <button
                    type="button"
                    onClick={() => setTetoListFilter("acima")}
                    className={`min-h-[38px] px-3 rounded-lg text-xs font-bold transition-colors ${
                      tetoListFilter === "acima"
                        ? "bg-rose-600 text-white shadow-xs"
                        : "text-rose-700"
                    }`}
                  >
                    Acima do orçado ({orcamentoResumo.totalAcimaTeto})
                  </button>
                  <button
                    type="button"
                    onClick={() => setTetoListFilter("todos")}
                    className={`min-h-[38px] px-3 rounded-lg text-xs font-bold transition-colors ${
                      tetoListFilter === "todos"
                        ? "bg-white text-slate-900 shadow-xs"
                        : "text-slate-600"
                    }`}
                  >
                    Todos auditados ({orcamentoResumo.totalAuditados})
                  </button>
                </div>

                <div className="relative flex-1 min-w-[260px] max-w-md">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={searchTeto}
                    onChange={(e) => setSearchTeto(e.target.value)}
                    placeholder="Filtrar por selo, localização ou proprietário..."
                    className="w-full min-h-[40px] pl-9 pr-3 rounded-xl border border-slate-200 bg-slate-50 text-xs text-slate-900 focus:bg-white focus:border-rose-400 focus:outline-none"
                  />
                </div>
              </div>

              {selosOrcamentoFiltrados.length === 0 ? (
                <p className="text-xs text-slate-500 py-4 text-center">
                  {tetoListFilter === "acima" && orcamentoResumo.totalAcimaTeto === 0
                    ? "Nenhum selo acima do teto. Selecione 'Todos auditados' para ver os selos conformes."
                    : "Nenhum selo corresponde ao filtro informado."}
                </p>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse min-w-[780px]">
                    <thead>
                      <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500">
                        <th className="py-2.5 px-3">Selo</th>
                        <th className="py-2.5 px-3">Localização / Poligonal</th>
                        <th className="py-2.5 px-3">Proprietário</th>
                        <th className="py-2.5 px-3 text-right">Valor final (Col. W)</th>
                        <th className="py-2.5 px-3 text-right">Situação vs Teto</th>
                        <th className="py-2.5 px-3 text-right">% do teto</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-sm">
                      {selosOrcamentoFiltrados.map((item) => {
                        const compTheme = getConstrutoraTheme(item.construtora);
                        return (
                          <tr
                            key={item.key}
                            className={item.isAcima ? "hover:bg-rose-50/40" : "hover:bg-slate-50/70"}
                          >
                            <td className="py-3 px-3">
                              <div className="font-bold font-mono-tabular text-slate-900">
                                Selo {item.numeroSelo}
                              </div>
                              <span
                                className={`inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold mt-0.5 ${
                                  item.status === "finalizado"
                                    ? "bg-slate-100 text-slate-700"
                                    : item.status === "em_andamento"
                                      ? "bg-amber-50 text-amber-800 border border-amber-200"
                                      : "bg-slate-100 text-slate-500"
                                }`}
                              >
                                {item.status === "finalizado"
                                  ? "Finalizado"
                                  : item.status === "em_andamento"
                                    ? "Em andamento"
                                    : `${item.qtdItens} itens`}
                              </span>
                            </td>
                            <td className="py-3 px-3">
                              <div className="font-semibold text-slate-900">{item.localizacao}</div>
                              <div className="flex items-center gap-1.5 mt-0.5 text-xs text-slate-500">
                                <span
                                  className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[10px] font-bold ${compTheme.badgeClass}`}
                                >
                                  <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                  <span>{item.construtora}</span>
                                </span>
                                {item.poligonal && <span>· Poligonal {item.poligonal}</span>}
                              </div>
                            </td>
                            <td className="py-3 px-3 text-xs text-slate-700">
                              {item.proprietario || "—"}
                            </td>
                            <td className="py-3 px-3 text-right font-bold font-mono-tabular text-slate-900">
                              {formatCurrencyBRL(item.valorFinalTotal)}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular">
                              {item.isAcima ? (
                                <span className="font-bold text-rose-700">
                                  Acima +{formatCurrencyBRL(item.excedente)}
                                </span>
                              ) : (
                                <span className="font-semibold text-emerald-700">
                                  Conforme (folga {formatCurrencyBRL(Math.abs(item.excedente))})
                                </span>
                              )}
                            </td>
                            <td className="py-3 px-3 text-right">
                              <span
                                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-xs font-bold font-mono-tabular ${
                                  item.isAcima
                                    ? "bg-rose-50 border-rose-200 text-rose-800"
                                    : "bg-emerald-50 border-emerald-200 text-emerald-800"
                                }`}
                              >
                                {formatDecimal(item.percentualTeto, 1)}%
                              </span>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}
        </section>
      )}
    </div>
  );
};
