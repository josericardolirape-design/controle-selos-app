import React, { useMemo, useState } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  FileText,
  Printer,
  Search,
  Wrench,
  X,
} from "lucide-react";
import {
  formatCurrencyBRL,
  normalizeArea,
  normalizeText,
} from "../../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../../types/checklist";
import { formatChecklistPoligonal } from "../../utils/checklistDisplay";
import {
  ROUNDING_TOLERANCE_REAIS,
  buildServiceUnitPriceStudy,
  formatPriceDerivacaoLabel,
  type PriceStudyFilter,
  type PriceStudyGroupMode,
  type ServiceUnitPriceGroup,
  type ServiceUnitPriceStudyResult,
} from "../../utils/serviceUnitPriceStudy";

interface ServiceUnitPriceStudyPanelProps {
  servicos: ServicoSeloItem[];
  areas: AreaItem[];
  selos: SeloItem[];
  construtora?: string;
  localizacao?: string;
  onPrintStudy?: (payload: {
    study: ServiceUnitPriceStudyResult;
    grupos: ServiceUnitPriceGroup[];
    statusFilter: PriceStudyFilter;
    searchTerm: string;
  }) => void;
  onInspectSeloServicos?: (target: {
    localizacao: string;
    poligonal: string;
    numeroSelo: string;
    servicoIds: string[];
  }) => void;
}

const STUDY_PAGE_SIZE = 20;

function formatNumBR(value: number, maxDigits = 3): string {
  return value.toLocaleString("pt-BR", {
    minimumFractionDigits: 0,
    maximumFractionDigits: maxDigits,
  });
}

function origemBadgeClass(kind: "planilha" | "excel" | "app"): string {
  if (kind === "excel") return "bg-violet-50 border-violet-200 text-violet-800";
  if (kind === "planilha") return "bg-sky-50 border-sky-200 text-sky-800";
  return "bg-slate-100 border-slate-200 text-slate-700";
}

function origemLabelShort(kind: "planilha" | "excel" | "app"): string {
  if (kind === "excel") return "Excel";
  if (kind === "planilha") return "Planilha Google";
  return "App";
}

export const ServiceUnitPriceStudyPanel: React.FC<ServiceUnitPriceStudyPanelProps> = ({
  servicos,
  areas,
  selos,
  construtora,
  localizacao,
  onPrintStudy,
  onInspectSeloServicos,
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const [groupMode, setGroupMode] = useState<PriceStudyGroupMode>("descricao");
  const [statusFilter, setStatusFilter] = useState<PriceStudyFilter>("todos");
  const [hideRoundingOnly, setHideRoundingOnly] = useState(false);
  const [includeSingletons, setIncludeSingletons] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [expandedKeys, setExpandedKeys] = useState<Set<string>>(() => new Set());
  const [visibleCount, setVisibleCount] = useState(STUDY_PAGE_SIZE);
  const [exportingExcel, setExportingExcel] = useState(false);
  const [exportingPdf, setExportingPdf] = useState(false);
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; text: string } | null>(
    null,
  );

  const study = useMemo(
    () =>
      isOpen
        ? buildServiceUnitPriceStudy({
            servicos,
            areas,
            selos,
            construtora: construtora || undefined,
            localizacao: localizacao || undefined,
            groupMode,
            includeSingletons,
          })
        : null,
    [isOpen, servicos, areas, selos, construtora, localizacao, groupMode, includeSingletons],
  );

  const filteredGroups = useMemo(() => {
    if (!study) return [];
    let list =
      statusFilter === "todos"
        ? study.grupos
        : study.grupos.filter((g) => g.status === statusFilter);
    if (hideRoundingOnly) {
      list = list.filter((g) => !g.isRoundingOnly);
    }
    const raw = searchTerm.trim();
    if (!raw) return list;
    const qText = normalizeText(raw);
    const qArea = normalizeArea(raw);
    return list.filter((g) => {
      if (normalizeArea(g.descricao).includes(qArea)) return true;
      if (normalizeArea(g.tipoPrincipal).includes(qArea)) return true;
      if (g.codigosSinapi.some((c) => normalizeText(c).includes(qText))) return true;
      return g.itens.some(
        (i) =>
          normalizeArea(i.localizacao).includes(qArea) ||
          normalizeText(i.numeroSelo).includes(qText) ||
          normalizeText(i.poligonal).includes(qText) ||
          normalizeArea(i.proprietario).includes(qArea) ||
          normalizeArea(i.arquivoOrigem).includes(qArea),
      );
    });
  }, [study, statusFilter, hideRoundingOnly, searchTerm]);

  const searchSummary = useMemo(() => {
    if (!searchTerm.trim() || filteredGroups.length === 0) return null;
    let min = Infinity;
    let max = -Infinity;
    let totalOcc = 0;
    const sinapis = new Set<string>();
    for (const g of filteredGroups) {
      if (g.precoMin < min) min = g.precoMin;
      if (g.precoMax > max) max = g.precoMax;
      totalOcc += g.totalOcorrencias;
      for (const s of g.codigosSinapi) sinapis.add(s);
    }
    if (!Number.isFinite(min) || !Number.isFinite(max)) return null;
    return {
      variantes: filteredGroups.length,
      totalOcc,
      min,
      max,
      diff: Math.round((max - min) * 100) / 100,
      sinapis: Array.from(sinapis).sort((a, b) => a.localeCompare(b, "pt-BR", { numeric: true })),
    };
  }, [searchTerm, filteredGroups]);

  const visibleGroups = filteredGroups.slice(0, visibleCount);

  const toggleExpanded = (key: string) => {
    setExpandedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const handleFilterChange = (next: PriceStudyFilter) => {
    setStatusFilter(next);
    setVisibleCount(STUDY_PAGE_SIZE);
  };

  const handleGroupModeChange = (next: PriceStudyGroupMode) => {
    setGroupMode(next);
    setExpandedKeys(new Set());
    setVisibleCount(STUDY_PAGE_SIZE);
  };

  const handleExportExcel = async () => {
    if (!study) return;
    setExportingExcel(true);
    setFeedback(null);
    try {
      const { downloadServiceUnitPriceStudyExcel } = await import(
        "../../utils/serviceUnitPriceStudyExport"
      );
      const { filename, totalGrupos } = downloadServiceUnitPriceStudyExcel({
        study,
        grupos: filteredGroups,
        statusFilter,
        searchTerm,
        construtoraFiltro: construtora || "",
        localizacaoFiltro: localizacao || "",
      });
      setFeedback({
        type: "success",
        text: `Planilha "${filename}" baixada com ${totalGrupos} serviço(s) e 3 abas (Resumo, Faixas de Preço e Onde Estão).`,
      });
    } catch {
      setFeedback({
        type: "error",
        text: "Não foi possível gerar a planilha Excel deste estudo.",
      });
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportPdf = async () => {
    if (!study) return;
    setExportingPdf(true);
    setFeedback(null);
    try {
      const { shareOrDownloadServiceUnitPriceStudyPdf } = await import(
        "../../utils/serviceUnitPriceStudyExport"
      );
      const { filename } = await shareOrDownloadServiceUnitPriceStudyPdf(
        {
          study,
          grupos: filteredGroups,
          statusFilter,
          searchTerm,
          construtoraFiltro: construtora || "",
          localizacaoFiltro: localizacao || "",
        },
        false,
      );
      setFeedback({
        type: "success",
        text: `PDF "${filename}" baixado com sucesso.`,
      });
    } catch {
      setFeedback({
        type: "error",
        text: "Não foi possível gerar o PDF deste estudo.",
      });
    } finally {
      setExportingPdf(false);
    }
  };

  const handlePrint = () => {
    if (!study) return;
    if (onPrintStudy) {
      onPrintStudy({
        study,
        grupos: filteredGroups,
        statusFilter,
        searchTerm,
      });
      return;
    }
    window.print();
  };

  if (!isOpen || !study) {
    return (
      <section
        id="estudo-precos-unitarios"
        className="bg-white rounded-2xl border border-slate-200 p-5 print:hidden"
      >
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="space-y-0.5 max-w-3xl">
            <p className="text-[11px] font-semibold tracking-wider text-indigo-700 uppercase">
              Estudo de preços unitários · Somente leitura
            </p>
            <h2 className="text-base font-bold text-slate-900">
              Comparativo de preços unitários por serviço (SINAPI / Descrição)
            </h2>
            <p className="text-xs text-slate-500">
              Carregado sob demanda para manter o Teto Orçamentário rápido. Mostra onde o mesmo serviço aparece com preços iguais ou diferentes, com exportação em Excel e PDF.
            </p>
          </div>
          <button
            type="button"
            onClick={() => setIsOpen(true)}
            className="min-h-[40px] px-4 rounded-xl bg-indigo-700 hover:bg-indigo-800 text-white text-xs font-bold flex items-center gap-2 transition-colors shrink-0"
          >
            <ChevronDown className="w-4 h-4" />
            <span>Abrir estudo de preços</span>
          </button>
        </div>
      </section>
    );
  }

  return (
    <section
      id="estudo-precos-unitarios"
      className="bg-white rounded-2xl border border-slate-200 p-5 space-y-4 print:hidden"
    >
      {/* Cabeçalho */}
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div className="space-y-1 max-w-3xl">
          <p className="text-[11px] font-semibold tracking-wider text-indigo-700 uppercase">
            Estudo de preços unitários · Somente leitura
          </p>
          <h2 className="text-base font-bold text-slate-900">
            Comparativo de preços unitários por serviço (SINAPI / Descrição)
          </h2>
          <p className="text-xs text-slate-600">
            Lê o preço unitário real de cada linha (sem substituir pelo catálogo global) e mostra onde o mesmo serviço aparece com <strong>preços iguais</strong> ou <strong>preços diferentes</strong>. Nenhum registro do banco é alterado.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => void handleExportExcel()}
            disabled={exportingExcel || filteredGroups.length === 0}
            className="min-h-[38px] px-3.5 rounded-xl bg-[#176b4d] hover:bg-[#135940] disabled:opacity-50 text-white text-xs font-bold flex items-center gap-1.5 transition-colors"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>{exportingExcel ? "Gerando Excel..." : "Baixar Excel"}</span>
          </button>
          <button
            type="button"
            onClick={() => void handleExportPdf()}
            disabled={exportingPdf || filteredGroups.length === 0}
            className="min-h-[38px] px-3.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5 transition-colors"
          >
            <Download className="w-3.5 h-3.5" />
            <span>{exportingPdf ? "Gerando PDF..." : "Baixar PDF"}</span>
          </button>
          <button
            type="button"
            onClick={handlePrint}
            disabled={filteredGroups.length === 0}
            className="min-h-[38px] px-3.5 rounded-xl border border-indigo-200 bg-indigo-50/70 hover:bg-indigo-100 disabled:opacity-50 text-indigo-900 text-xs font-semibold flex items-center gap-1.5 transition-colors"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>Imprimir</span>
          </button>
          <button
            type="button"
            onClick={() => setIsOpen(false)}
            className="min-h-[38px] px-3 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-600 text-xs font-semibold flex items-center gap-1 transition-colors"
          >
            <ChevronUp className="w-3.5 h-3.5" />
            <span>Recolher</span>
          </button>
        </div>
      </div>

      {feedback && (
        <div
          className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium flex items-center justify-between gap-2 ${
            feedback.type === "success"
              ? "border-emerald-200 bg-emerald-50 text-emerald-900"
              : "border-red-200 bg-red-50 text-red-900"
          }`}
        >
          <span>{feedback.text}</span>
          <button
            type="button"
            onClick={() => setFeedback(null)}
            className="text-current opacity-70 hover:opacity-100"
            aria-label="Fechar aviso"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* KPIs clicáveis */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <button
          type="button"
          onClick={() => handleFilterChange("todos")}
          className={`text-left rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1 transition-all hover:bg-slate-100/70 ${
            statusFilter === "todos" ? "ring-2 ring-slate-400/70" : ""
          }`}
        >
          <span className="text-[11px] font-semibold text-slate-600">
            Serviços repetidos
          </span>
          <p className="text-xl font-bold text-slate-900 font-mono-tabular">
            {study.totalServicosRepetidos}
          </p>
          <span className="text-[11px] text-slate-500">
            {study.totalOcorrenciasComPreco} linha(s) com preço · {study.totalSelosEnvolvidos} selo(s)
          </span>
        </button>

        <button
          type="button"
          onClick={() => handleFilterChange("iguais")}
          className={`text-left rounded-xl border border-emerald-200 bg-emerald-50/60 p-3.5 space-y-1 transition-all hover:bg-emerald-50 ${
            statusFilter === "iguais" ? "ring-2 ring-emerald-500/60" : ""
          }`}
        >
          <span className="text-[11px] font-semibold text-emerald-800">
            Com preços iguais
          </span>
          <p className="text-xl font-bold text-[#176b4d] font-mono-tabular">
            {study.totalPrecosIguais}
          </p>
          <span className="text-[11px] text-emerald-700/90">
            {study.totalOcorrenciasIguais} ocorrência(s) padronizada(s)
          </span>
        </button>

        <button
          type="button"
          onClick={() => handleFilterChange("divergentes")}
          className={`text-left rounded-xl border border-rose-200 bg-rose-50/60 p-3.5 space-y-1 transition-all hover:bg-rose-50 ${
            statusFilter === "divergentes" ? "ring-2 ring-rose-500/60" : ""
          }`}
        >
          <span className="text-[11px] font-semibold text-rose-800">
            Com preços diferentes
          </span>
          <p className="text-xl font-bold text-rose-700 font-mono-tabular">
            {study.totalPrecosDivergentes}
          </p>
          <span className="text-[11px] text-rose-700/90">
            {study.totalDivergenciasReais} real(&gt; R$ {ROUNDING_TOLERANCE_REAIS.toFixed(2).replace(".", ",")}) · {study.totalApenasArredondamento} arredond.
          </span>
        </button>

        <div className="rounded-xl border border-amber-200 bg-amber-50/55 p-3.5 space-y-1">
          <span className="text-[11px] font-semibold text-amber-900">
            Maior diferença unitária
          </span>
          <p className="text-xl font-bold text-amber-900 font-mono-tabular">
            {formatCurrencyBRL(study.maiorVariacaoReais)}
          </p>
          <span className="text-[11px] text-amber-800/90">
            {study.totalIgnoradosSemPreco > 0
              ? `${study.totalIgnoradosSemPreco} linha(s) sem unitário calculável`
              : "Todas as linhas avaliadas têm preço"}
          </span>
        </div>
      </div>

      {/* Filtros e busca */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5">
        <div className="flex flex-wrap items-center gap-2">
          <div
            role="tablist"
            aria-label="Agrupamento do estudo de preços"
            className="inline-flex rounded-xl bg-slate-100 p-1 border border-slate-200"
          >
            <button
              type="button"
              role="tab"
              aria-selected={groupMode === "descricao"}
              onClick={() => handleGroupModeChange("descricao")}
              className={`min-h-[32px] px-3 rounded-lg text-xs font-bold transition-colors ${
                groupMode === "descricao"
                  ? "bg-white text-slate-900 shadow-xs"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              Por descrição
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={groupMode === "sinapi"}
              onClick={() => handleGroupModeChange("sinapi")}
              className={`min-h-[32px] px-3 rounded-lg text-xs font-bold transition-colors ${
                groupMode === "sinapi"
                  ? "bg-white text-slate-900 shadow-xs"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              Por cód. SINAPI
            </button>
          </div>

          <label className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-700 bg-slate-50 border border-slate-200 rounded-xl px-2.5 min-h-[34px] cursor-pointer select-none hover:bg-slate-100">
            <input
              type="checkbox"
              checked={hideRoundingOnly}
              onChange={(e) => {
                setHideRoundingOnly(e.target.checked);
                setVisibleCount(STUDY_PAGE_SIZE);
              }}
              className="rounded border-slate-300 text-indigo-700 focus:ring-indigo-500"
            />
            <span>Ocultar arredond. (≤ R$ 0,05)</span>
          </label>

          <label className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-700 bg-slate-50 border border-slate-200 rounded-xl px-2.5 min-h-[34px] cursor-pointer select-none hover:bg-slate-100">
            <input
              type="checkbox"
              checked={includeSingletons}
              onChange={(e) => {
                setIncludeSingletons(e.target.checked);
                setVisibleCount(STUDY_PAGE_SIZE);
              }}
              className="rounded border-slate-300 text-indigo-700 focus:ring-indigo-500"
            />
            <span>Incluir únicos (1x)</span>
          </label>

          <span className="text-[11px] font-medium text-slate-500">
            Exibindo {filteredGroups.length} serviço(s)
          </span>
        </div>

        <div className="relative w-full lg:w-80">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={searchTerm}
            onChange={(e) => {
              setSearchTerm(e.target.value);
              setVisibleCount(STUDY_PAGE_SIZE);
            }}
            placeholder="Buscar serviço, SINAPI, área, selo..."
            className="w-full min-h-[36px] pl-8 pr-8 rounded-xl border border-slate-200 bg-slate-50/70 focus:bg-white focus:border-indigo-400 focus:outline-none text-xs text-slate-800"
          />
          {searchTerm && (
            <button
              type="button"
              onClick={() => {
                setSearchTerm("");
                setVisibleCount(STUDY_PAGE_SIZE);
              }}
              aria-label="Limpar busca do estudo"
              className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>

      {searchSummary && (
        <div className="rounded-xl border border-indigo-200 bg-indigo-50/60 px-3.5 py-2.5 text-xs text-indigo-950 flex flex-wrap items-center justify-between gap-2">
          <span>
            Varredura para <strong>"{searchTerm.trim()}"</strong>:{" "}
            <strong>{searchSummary.variantes}</strong> variante(s) / grupo(s) ·{" "}
            <strong>{searchSummary.totalOcc}</strong> ocorrência(s)
            {searchSummary.sinapis.length > 0
              ? ` · Códigos: ${searchSummary.sinapis.join(", ")}`
              : ""}
          </span>
          <span className="font-mono-tabular font-bold">
            Faixa geral: {formatCurrencyBRL(searchSummary.min)} → {formatCurrencyBRL(searchSummary.max)}
            {searchSummary.diff > 0
              ? ` (dif. ${formatCurrencyBRL(searchSummary.diff)})`
              : " (mesmo preço)"}
          </span>
        </div>
      )}

      {/* Lista de serviços agrupados */}
      {filteredGroups.length === 0 ? (
        <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50/70 p-6 text-center space-y-1">
          <FileText className="w-5 h-5 text-slate-400 mx-auto" />
          <p className="text-xs font-semibold text-slate-700">
            Nenhum serviço repetido encontrado para este filtro.
          </p>
          <p className="text-[11px] text-slate-500">
            {groupMode === "sinapi"
              ? "Tente alternar para 'Por descrição' caso as planilhas antigas não tenham o código SINAPI preenchido."
              : "Verifique se há serviços carregados na aba Teto Orçamentário ou ajuste a busca."}
          </p>
        </div>
      ) : (
        <div className="space-y-2.5">
          {visibleGroups.map((group) => {
            const isExpanded = expandedKeys.has(group.key);
            const isDiff = group.status === "divergentes";
            const isReal = group.hasRealDivergence;
            const isRounding = group.isRoundingOnly;
            const isSingle = group.isSingleton;

            return (
              <div
                key={group.key}
                className={`rounded-xl border transition-colors overflow-hidden ${
                  isReal
                    ? "border-rose-200 bg-white"
                    : isRounding
                      ? "border-amber-200 bg-white"
                      : isSingle
                        ? "border-slate-200 bg-white"
                        : "border-emerald-200/90 bg-white"
                }`}
              >
                <button
                  type="button"
                  onClick={() => toggleExpanded(group.key)}
                  aria-expanded={isExpanded}
                  className={`w-full text-left px-4 py-3 flex flex-col lg:flex-row lg:items-center justify-between gap-2.5 transition-colors ${
                    isReal
                      ? "hover:bg-rose-50/40"
                      : isRounding
                        ? "hover:bg-amber-50/40"
                        : isSingle
                          ? "hover:bg-slate-50/80"
                          : "hover:bg-emerald-50/40"
                  }`}
                >
                  <div className="space-y-1 min-w-0 flex-1">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span
                        className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-bold ${
                          isReal
                            ? "bg-rose-50 border-rose-200 text-rose-800"
                            : isRounding
                              ? "bg-amber-50 border-amber-200 text-amber-900"
                              : isSingle
                                ? "bg-slate-100 border-slate-200 text-slate-700"
                                : "bg-emerald-50 border-emerald-200 text-emerald-800"
                        }`}
                      >
                        {isReal || isRounding ? (
                          <AlertTriangle className="w-3 h-3" />
                        ) : (
                          <CheckCircle2 className="w-3 h-3" />
                        )}
                        <span>
                          {isReal
                            ? "Diferença real"
                            : isRounding
                              ? "Arredond. (≤ R$ 0,05)"
                              : isSingle
                                ? "Ocorrência única"
                                : "Preços iguais"}
                        </span>
                      </span>

                      <span className="text-[11px] font-semibold text-slate-600 bg-slate-100 px-2 py-0.5 rounded-md">
                        {group.tipoPrincipal}
                      </span>

                      {group.codigosSinapi.length > 0 && (
                        <span
                          className={`text-[11px] font-mono font-semibold px-2 py-0.5 rounded-md border ${
                            group.hasMultipleSinapi
                              ? "bg-amber-50 border-amber-200 text-amber-900"
                              : "bg-slate-50 border-slate-200 text-slate-700"
                          }`}
                        >
                          SINAPI: {group.codigosSinapi.join(", ")}
                        </span>
                      )}

                      {group.origens.map((orig) => (
                        <span
                          key={orig}
                          className={`text-[10px] font-semibold px-1.5 py-0.5 rounded border ${origemBadgeClass(orig)}`}
                        >
                          {origemLabelShort(orig)}
                        </span>
                      ))}
                    </div>

                    <p className="text-xs font-bold text-slate-900 leading-snug">
                      {group.descricao}
                    </p>

                    <p className="text-[11px] text-slate-500">
                      {group.totalOcorrencias} ocorrência(s) em {group.selosUnicos} selo(s)
                      {group.unidades.length > 0 ? ` · Unid.: ${group.unidades.join(", ")}` : ""}
                    </p>
                  </div>

                  <div className="flex items-center gap-3 shrink-0">
                    <div className="text-right">
                      {isDiff ? (
                        <>
                          <p
                            className={`text-xs font-bold font-mono-tabular ${
                              isReal ? "text-rose-700" : "text-amber-800"
                            }`}
                          >
                            {formatCurrencyBRL(group.precoMin)} → {formatCurrencyBRL(group.precoMax)}
                          </p>
                          <p
                            className={`text-[11px] font-semibold font-mono-tabular ${
                              isReal ? "text-rose-600" : "text-amber-700"
                            }`}
                          >
                            {group.faixasPreco.length} preços · dif. {formatCurrencyBRL(group.variacaoReais)} ({formatNumBR(group.variacaoPct, 1)}%)
                          </p>
                        </>
                      ) : (
                        <>
                          <p
                            className={`text-sm font-bold font-mono-tabular ${
                              isSingle ? "text-slate-800" : "text-[#176b4d]"
                            }`}
                          >
                            {formatCurrencyBRL(group.precoMin)}
                          </p>
                          <p
                            className={`text-[11px] ${
                              isSingle ? "text-slate-500" : "text-emerald-700"
                            }`}
                          >
                            {isSingle ? "Registro único" : "Mesmo unitário em todas"}
                          </p>
                        </>
                      )}
                    </div>

                    <span className="w-7 h-7 rounded-lg bg-slate-100 text-slate-600 flex items-center justify-center shrink-0">
                      {isExpanded ? (
                        <ChevronUp className="w-4 h-4" />
                      ) : (
                        <ChevronDown className="w-4 h-4" />
                      )}
                    </span>
                  </div>
                </button>

                {isExpanded && (
                  <div className="border-t border-slate-200 bg-slate-50/55 p-3.5 space-y-3">
                    {group.faixasPreco.map((faixa) => (
                      <div
                        key={faixa.precoUnitario}
                        className="rounded-xl border border-slate-200 bg-white overflow-hidden"
                      >
                        <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                          <div className="flex flex-wrap items-center gap-2">
                            <span
                              className={`text-xs font-bold font-mono-tabular ${
                                isDiff ? "text-rose-800" : "text-[#176b4d]"
                              }`}
                            >
                              Unitário: {formatCurrencyBRL(faixa.precoUnitario)}
                            </span>
                            <span className="text-[11px] text-slate-600">
                              {faixa.ocorrencias} ocorrência(s) · {faixa.selosUnicos} selo(s)
                            </span>
                          </div>
                          <div className="flex flex-wrap items-center gap-1">
                            {faixa.origens.map((orig) => (
                              <span
                                key={orig}
                                className={`text-[10px] font-semibold px-1.5 py-0.5 rounded border ${origemBadgeClass(orig)}`}
                              >
                                {origemLabelShort(orig)}
                              </span>
                            ))}
                          </div>
                        </div>

                        <div className="overflow-x-auto app-scrollbar">
                          <table className="w-full text-left border-collapse text-xs">
                            <thead>
                              <tr className="border-b border-slate-200 text-[10px] font-bold uppercase tracking-wider text-slate-500 bg-slate-50/40">
                                <th className="py-2 px-3">Área / Poligonal</th>
                                <th className="py-2 px-2">Selo</th>
                                <th className="py-2 px-2">Proprietário</th>
                                <th className="py-2 px-2">SINAPI</th>
                                <th className="py-2 px-2 text-right">Valor unit.</th>
                                <th className="py-2 px-2 text-right">Qtd.</th>
                                <th className="py-2 px-2 text-right">Valor final</th>
                                <th className="py-2 px-2">Origem / Arquivo</th>
                                {onInspectSeloServicos && (
                                  <th className="py-2 px-3 text-right">Ação</th>
                                )}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-100">
                              {faixa.itens.map((occ) => {
                                const poly = formatChecklistPoligonal(occ.poligonal);
                                return (
                                  <tr key={occ.id} className="hover:bg-slate-50/70">
                                    <td className="py-2 px-3 text-slate-800">
                                      <p className="font-semibold leading-tight">
                                        {occ.localizacao}
                                      </p>
                                      {poly && (
                                        <p className="text-[11px] text-slate-500">{poly}</p>
                                      )}
                                    </td>
                                    <td className="py-2 px-2 font-bold text-slate-900 whitespace-nowrap">
                                      {occ.numeroSelo}
                                    </td>
                                    <td className="py-2 px-2 text-slate-700 max-w-[200px] truncate" title={occ.proprietario}>
                                      {occ.proprietario || "—"}
                                    </td>
                                    <td
                                      className="py-2 px-2 font-mono text-[11px] text-slate-700 whitespace-nowrap"
                                      title={
                                        occ.sinapiExtraidoDaDescricao
                                          ? "Extraído da descrição do serviço"
                                          : undefined
                                      }
                                    >
                                      {occ.codigoSinapi || "—"}
                                      {occ.sinapiExtraidoDaDescricao && (
                                        <span className="block text-[9px] font-sans text-slate-400">
                                          da descr.
                                        </span>
                                      )}
                                    </td>
                                    <td
                                      className={`py-2 px-2 text-right font-mono-tabular whitespace-nowrap ${
                                        isReal
                                          ? "font-bold text-rose-700"
                                          : isRounding
                                            ? "font-bold text-amber-800"
                                            : isSingle
                                              ? "font-bold text-slate-800"
                                              : "font-bold text-[#176b4d]"
                                      }`}
                                      title={`${formatPriceDerivacaoLabel(occ.precoDerivacao, "detalhado")} · Exato: R$ ${occ.precoUnitarioExato.toFixed(4).replace(".", ",")}`}
                                    >
                                      {formatCurrencyBRL(occ.precoUnitario)}
                                      <span className="block text-[9px] font-sans font-normal text-slate-400">
                                        {formatPriceDerivacaoLabel(occ.precoDerivacao, "curto")}
                                      </span>
                                    </td>
                                    <td className="py-2 px-2 text-right font-mono-tabular text-slate-700 whitespace-nowrap">
                                      {formatNumBR(occ.qtdOriginal, 3)}
                                      {(occ.adicao > 0 || occ.supressao > 0) && (
                                        <span className="block text-[10px] text-amber-700">
                                          +{formatNumBR(occ.adicao, 2)} / -{formatNumBR(occ.supressao, 2)}
                                        </span>
                                      )}
                                    </td>
                                    <td className="py-2 px-2 text-right font-mono-tabular font-semibold text-slate-900 whitespace-nowrap">
                                      {occ.valorFinal !== null
                                        ? formatCurrencyBRL(occ.valorFinal)
                                        : "—"}
                                    </td>
                                    <td className="py-2 px-2 text-[11px] text-slate-600 max-w-[220px] truncate" title={occ.arquivoOrigem || occ.origemLabel}>
                                      {occ.arquivoOrigem || occ.origemLabel}
                                    </td>
                                    {onInspectSeloServicos && (
                                      <td className="py-2 px-3 text-right whitespace-nowrap">
                                        <button
                                          type="button"
                                          onClick={() =>
                                            onInspectSeloServicos({
                                              localizacao: occ.localizacao,
                                              poligonal: occ.poligonal,
                                              numeroSelo: occ.numeroSelo,
                                              servicoIds: occ.servicoId ? [occ.servicoId] : [],
                                            })
                                          }
                                          className="min-h-[28px] px-2 rounded-lg border border-violet-200 bg-violet-50 hover:bg-violet-100 text-[#5b21b6] text-[11px] font-semibold inline-flex items-center gap-1 transition-colors"
                                        >
                                          <Wrench className="w-3 h-3" />
                                          <span>Ver</span>
                                        </button>
                                      </td>
                                    )}
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            );
          })}

          {filteredGroups.length > visibleCount && (
            <button
              type="button"
              onClick={() => setVisibleCount((c) => c + STUDY_PAGE_SIZE)}
              className="w-full min-h-[40px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700"
            >
              Mostrar mais ({filteredGroups.length - visibleCount} restantes)
            </button>
          )}
        </div>
      )}
    </section>
  );
};
