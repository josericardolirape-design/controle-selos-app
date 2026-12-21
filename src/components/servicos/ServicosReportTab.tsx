import React, { useEffect, useMemo, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  FileBarChart2,
  FileDown,
  FileSpreadsheet,
  Pencil,
  Printer,
  Search,
  Share2,
  X,
} from "lucide-react";
import {
  formatCurrencyBRL,
  normalizeArea,
} from "../../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../../types/checklist";
import { resolveAreaByLocationName } from "../../utils/executiveAnalytics";
import { useUniversalBudgetCeiling } from "../../utils/budgetCeiling";
import {
  buildSelosFinancialSummaries,
  type CatalogoUnitPriceMap,
  type SeloOrcamentoDetalhado,
} from "../../utils/servicosFinancials";
import type { ServicoSeloReportGroup } from "../../utils/servicosGroup";

interface ServicosReportTabProps {
  isDesktop: boolean;
  reportLoading: boolean;
  reportSearch: string;
  onReportSearchChange: (val: string) => void;
  reportTypeFilter: "todos" | "adicao" | "supressao";
  onReportTypeFilterChange: (val: "todos" | "adicao" | "supressao") => void;
  filteredReportGroups: ServicoSeloReportGroup[];
  reportTotals: {
    selos: number;
    servicos: number;
    adicao: number;
    supressao: number;
  };
  allServicos: ServicoSeloItem[];
  catalogoUnitPriceMap: CatalogoUnitPriceMap;
  areas: AreaItem[];
  selosReferencia: SeloItem[];
  onEditItem: (item: ServicoSeloItem) => void;
  formatNumInputDisplay: (value: number | null) => string;
}

const PAGE_SIZE = 25;

export const ServicosReportTab: React.FC<ServicosReportTabProps> = ({
  isDesktop,
  reportLoading,
  reportSearch,
  onReportSearchChange,
  reportTypeFilter,
  onReportTypeFilterChange,
  filteredReportGroups,
  allServicos,
  catalogoUnitPriceMap,
  areas,
  selosReferencia,
  onEditItem,
  formatNumInputDisplay,
}) => {
  const [construtoraFilter, setConstrutoraFilter] = useState("");
  const [localizacaoFilter, setLocalizacaoFilter] = useState("");
  const [reportSectionMode, setReportSectionMode] = useState<
    "ambos" | "adicao_supressao" | "valor_final"
  >("ambos");
  const [selectedSeloKeys, setSelectedSeloKeys] = useState<Set<string> | null>(null);
  const [expandedComposicaoKeys, setExpandedComposicaoKeys] = useState<Set<string>>(
    () => new Set(),
  );
  const [exportingPdf, setExportingPdf] = useState(false);
  const [exportingExcel, setExportingExcel] = useState(false);
  const [reportActionMsg, setReportActionMsg] = useState<string | null>(null);
  const [visibleCount, setVisibleCount] = useState(PAGE_SIZE);

  const [budgetCeiling] = useUniversalBudgetCeiling();

  // Todos os selos com cálculo completo a partir da composição analítica original
  const allSeloSummaries = useMemo(
    () =>
      buildSelosFinancialSummaries({
        servicos: allServicos,
        catalogoUnitPriceMap,
        areas,
        selosReferencia,
        teto: budgetCeiling,
      }),
    [allServicos, catalogoUnitPriceMap, areas, selosReferencia, budgetCeiling],
  );

  const areaByKey = useMemo(() => {
    const map = new Map<string, AreaItem>();
    for (const a of areas) {
      map.set(normalizeArea(a.nome), a);
    }
    return map;
  }, [areas]);

  const construtoraOptions = useMemo(() => {
    const set = new Set<string>();
    for (const s of allSeloSummaries) {
      if (s.construtora && s.construtora !== "Sem construtora") set.add(s.construtora);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, "pt-BR"));
  }, [allSeloSummaries]);

  const localizacaoOptions = useMemo(() => {
    const set = new Set<string>();
    for (const s of allSeloSummaries) {
      if (construtoraFilter && s.construtora !== construtoraFilter) continue;
      set.add(s.localizacao);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, "pt-BR"));
  }, [allSeloSummaries, construtoraFilter]);

  useEffect(() => {
    if (localizacaoFilter && !localizacaoOptions.includes(localizacaoFilter)) {
      setLocalizacaoFilter("");
    }
  }, [localizacaoOptions, localizacaoFilter]);

  // Filtra grupos de Adição/Supressão por construtora/localização além da busca/tipo
  const matchingReportGroups = useMemo(() => {
    return filteredReportGroups.filter((group) => {
      const area = resolveAreaByLocationName(group.localizacao, areas, areaByKey);
      const construtora = area?.construtora || "Sem construtora";
      if (construtoraFilter && construtora !== construtoraFilter) return false;
      if (localizacaoFilter && normalizeArea(group.localizacao) !== normalizeArea(localizacaoFilter)) {
        return false;
      }
      return true;
    });
  }, [filteredReportGroups, areas, areaByKey, construtoraFilter, localizacaoFilter]);

  const matchingGroupKeys = useMemo(
    () => new Set(matchingReportGroups.map((g) => g.key)),
    [matchingReportGroups],
  );

  // Selos elegíveis conforme filtros ativos (apenas selos com adição e/ou supressão)
  const filteredSeloSummaries = useMemo(() => {
    return allSeloSummaries.filter((s) => {
      if (s.qtdItensAlterados <= 0) return false;
      if (construtoraFilter && s.construtora !== construtoraFilter) return false;
      if (localizacaoFilter && normalizeArea(s.localizacao) !== normalizeArea(localizacaoFilter)) {
        return false;
      }
      if (!matchingGroupKeys.has(s.key)) return false;
      return true;
    });
  }, [allSeloSummaries, construtoraFilter, localizacaoFilter, matchingGroupKeys]);

  // Reseta seleção explícita quando filtros mudam para selecionar automaticamente todos os visíveis
  useEffect(() => {
    setSelectedSeloKeys(null);
    setVisibleCount(PAGE_SIZE);
  }, [reportSearch, reportTypeFilter, construtoraFilter, localizacaoFilter]);

  const effectiveSelectedKeys = useMemo(() => {
    if (selectedSeloKeys === null) {
      return new Set(filteredSeloSummaries.map((s) => s.key));
    }
    const valid = new Set(filteredSeloSummaries.map((s) => s.key));
    const next = new Set<string>();
    for (const k of selectedSeloKeys) {
      if (valid.has(k)) next.add(k);
    }
    return next;
  }, [selectedSeloKeys, filteredSeloSummaries]);

  const selectedSeloSummaries = useMemo(
    () => filteredSeloSummaries.filter((s) => effectiveSelectedKeys.has(s.key)),
    [filteredSeloSummaries, effectiveSelectedKeys],
  );

  const selectedReportGroups = useMemo(() => {
    const baseByKey = new Map(matchingReportGroups.map((g) => [g.key, g]));
    const result: ServicoSeloReportGroup[] = [];
    for (const s of selectedSeloSummaries) {
      const existing = baseByKey.get(s.key);
      if (existing) {
        result.push(existing);
      } else if (s.itensAlterados.length > 0) {
        result.push({
          key: s.key,
          numeroSelo: s.numeroSelo,
          localizacao: s.localizacao,
          poligonal: s.poligonal,
          proprietario: s.proprietario,
          totalAdicao: s.totalAdicaoQtd,
          totalSupressao: s.totalSupressaoQtd,
          itens: s.itensAlterados.map((x) => x.item),
        });
      }
    }
    return result;
  }, [matchingReportGroups, selectedSeloSummaries]);

  const financialTotals = useMemo(() => {
    let valorOriginal = 0;
    let valorAdicoes = 0;
    let valorSupressoes = 0;
    let valorFinalCalculado = 0;
    let acimaCount = 0;
    let conformeCount = 0;
    let totalAdicaoQtd = 0;
    let totalSupressaoQtd = 0;
    let servicosAlterados = 0;

    for (const s of selectedSeloSummaries) {
      valorOriginal += s.valorOriginalTotal;
      valorAdicoes += s.valorAdicoesTotal;
      valorSupressoes += s.valorSupressoesTotal;
      valorFinalCalculado += s.valorFinalCalculadoTotal;
      totalAdicaoQtd += s.totalAdicaoQtd;
      totalSupressaoQtd += s.totalSupressaoQtd;
      servicosAlterados += s.qtdItensAlterados;
      if (s.isAcimaCalculado) acimaCount += 1;
      else conformeCount += 1;
    }

    return {
      selos: selectedSeloSummaries.length,
      servicosAlterados,
      totalAdicaoQtd,
      totalSupressaoQtd,
      valorOriginal,
      valorAdicoes,
      valorSupressoes,
      impactoLiquido: valorAdicoes - valorSupressoes,
      valorFinalCalculado,
      acimaCount,
      conformeCount,
    };
  }, [selectedSeloSummaries]);

  const summaryByKey = useMemo(() => {
    const m = new Map<string, SeloOrcamentoDetalhado>();
    for (const s of selectedSeloSummaries) {
      m.set(s.key, s);
    }
    return m;
  }, [selectedSeloSummaries]);

  const buildFilterSummaryText = () => {
    const parts: string[] = [];
    if (construtoraFilter) parts.push(`Construtora: ${construtoraFilter}`);
    if (localizacaoFilter) parts.push(`Área: ${localizacaoFilter}`);
    if (reportTypeFilter === "adicao") parts.push("Somente Adição");
    if (reportTypeFilter === "supressao") parts.push("Somente Supressão");
    if (reportSearch.trim()) parts.push(`Busca: "${reportSearch.trim()}"`);
    parts.push(`${selectedSeloSummaries.length} selo(s) alterado(s)`);
    return parts.join(" | ");
  };

  const toggleSeloSelection = (key: string) => {
    const current = new Set(effectiveSelectedKeys);
    if (current.has(key)) current.delete(key);
    else current.add(key);
    setSelectedSeloKeys(current);
  };

  const toggleExpandComposicao = (key: string) => {
    setExpandedComposicaoKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const handleExportPdf = async () => {
    setExportingPdf(true);
    setReportActionMsg(null);
    try {
      const { shareOrDownloadServicosReportPdf } = await import("../../utils/servicosReportPdf");
      const outcome = await shareOrDownloadServicosReportPdf(
        {
          groups: selectedReportGroups,
          filtroResumo: buildFilterSummaryText(),
          selosSummaries: selectedSeloSummaries,
          includeFinancials: isDesktop,
        },
        !isDesktop,
      );
      if (outcome === "shared") setReportActionMsg("PDF multi-selos compartilhado com sucesso.");
      else if (outcome === "downloaded") setReportActionMsg("PDF multi-selos gerado e baixado.");
    } catch (err) {
      setReportActionMsg(
        err instanceof Error ? `Erro ao gerar PDF: ${err.message}` : "Não foi possível gerar o PDF.",
      );
    } finally {
      setExportingPdf(false);
    }
  };

  const handleExportExcel = async () => {
    setExportingExcel(true);
    setReportActionMsg(null);
    try {
      const { exportServicosReportExcel } = await import("../../utils/servicosReportExcel");
      const filename = exportServicosReportExcel({
        selosSummaries: selectedSeloSummaries,
        somenteQuantidades: !isDesktop,
        filtroResumo: buildFilterSummaryText(),
      });
      setReportActionMsg(
        isDesktop
          ? `Planilha Excel "${filename}" exportada com 3 abas e fórmulas dinâmicas.`
          : `Planilha Excel "${filename}" exportada com quantidades e fórmulas.`,
      );
    } catch (err) {
      setReportActionMsg(
        err instanceof Error
          ? `Erro ao gerar Excel: ${err.message}`
          : "Não foi possível gerar a planilha Excel.",
      );
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportCsv = async () => {
    const { downloadServicosReportCsv } = await import("../../utils/servicosReportPdf");
    downloadServicosReportCsv(selectedReportGroups, {
      somenteQuantidades: !isDesktop,
    });
    setReportActionMsg("Planilha CSV exportada com sucesso.");
  };

  const showValorFinalSection =
    isDesktop && (reportSectionMode === "ambos" || reportSectionMode === "valor_final");
  const showAddSupSection =
    !isDesktop || reportSectionMode === "ambos" || reportSectionMode === "adicao_supressao";

  const visibleGroups = selectedReportGroups.slice(0, visibleCount);
  const remainingGroups = Math.max(0, selectedReportGroups.length - visibleGroups.length);

  return (
    <section className="space-y-4">
      {/* Cabeçalho, Ações de Exportação e Filtros (oculto na impressão) */}
      <div className="print:hidden bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <FileBarChart2 className="w-5 h-5 text-[#176b4d]" />
              <span>
                {isDesktop
                  ? "Relatório Executivo Multi-Selos · Adições, Supressões e Valor Final"
                  : "Relatório de Adição e Supressão por Selo"}
              </span>
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              {isDesktop
                ? "Disponibiliza apenas selos que tiveram adição e/ou supressão, com composição analítica completa, valor final por selo e Valor Final da Obra em PDF e Excel."
                : "Lista apenas os selos com adição ou supressão registrada em quantidades (offline e online)."}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => window.print()}
              disabled={selectedSeloSummaries.length === 0}
              className="min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5"
            >
              <Printer className="w-3.5 h-3.5 text-slate-700" />
              <span>Imprimir</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportPdf()}
              disabled={exportingPdf || selectedSeloSummaries.length === 0}
              className="min-h-[42px] px-3.5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5"
            >
              <Share2 className="w-3.5 h-3.5" />
              <span>{exportingPdf ? "Gerando PDF..." : "Exportar PDF"}</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportExcel()}
              disabled={exportingExcel || selectedSeloSummaries.length === 0}
              className="min-h-[42px] px-3.5 py-2 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>{exportingExcel ? "Gerando Excel..." : "Excel (.xlsx c/ fórmulas)"}</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportCsv()}
              disabled={selectedReportGroups.length === 0}
              className="min-h-[42px] px-3 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-600 text-xs font-semibold flex items-center gap-1.5"
            >
              <FileDown className="w-3.5 h-3.5" />
              <span>CSV</span>
            </button>
          </div>
        </div>

        {/* Filtros de pesquisa, construtora, área e tipo */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
          <div className="relative sm:col-span-2">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={reportSearch}
              onChange={(e) => onReportSearchChange(e.target.value)}
              placeholder="Buscar selo (ex.: H06, A13), localização, proprietário ou serviço..."
              className="w-full min-h-[44px] pl-10 pr-9 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-xs text-slate-900"
            />
            {reportSearch && (
              <button
                type="button"
                onClick={() => onReportSearchChange("")}
                aria-label="Limpar busca do relatório"
                className="absolute right-2 top-1/2 -translate-y-1/2 min-h-[32px] min-w-[32px] flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <select
            aria-label="Filtrar por construtora no relatório"
            value={construtoraFilter}
            onChange={(e) => setConstrutoraFilter(e.target.value)}
            className="min-h-[44px] px-3 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-xs font-semibold text-slate-800"
          >
            <option value="">Todas as construtoras</option>
            {construtoraOptions.map((c) => (
              <option key={c} value={c}>
                {c}
              </option>
            ))}
          </select>

          <select
            aria-label="Filtrar por localização no relatório"
            value={localizacaoFilter}
            onChange={(e) => setLocalizacaoFilter(e.target.value)}
            className="min-h-[44px] px-3 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-xs font-semibold text-slate-800"
          >
            <option value="">Todas as localizações</option>
            {localizacaoOptions.map((loc) => (
              <option key={loc} value={loc}>
                {loc}
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 pt-1">
          <div className="flex flex-wrap items-center gap-3">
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
                  onClick={() => onReportTypeFilterChange(opt.id)}
                  className={`min-h-[36px] px-3 rounded-lg text-xs font-bold transition-colors ${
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

          {isDesktop && (
            <div className="grid grid-cols-3 gap-1 p-1 rounded-xl bg-slate-100 shrink-0">
              {(
                [
                  { id: "ambos", label: "Ambos os resumos" },
                  { id: "valor_final", label: "1. Valor Final" },
                  { id: "adicao_supressao", label: "2. Adições / Sup." },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setReportSectionMode(opt.id)}
                  className={`min-h-[36px] px-2.5 rounded-lg text-xs font-bold transition-colors whitespace-nowrap ${
                    reportSectionMode === opt.id
                      ? "bg-white text-[#5b21b6] shadow-sm"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          )}
        </div>

        {/* Seleção multi-selos */}
        {!reportLoading && filteredSeloSummaries.length > 0 && (
          <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-800">
                Seleção Multi-Selos ({selectedSeloSummaries.length} de {filteredSeloSummaries.length}{" "}
                selecionado{selectedSeloSummaries.length === 1 ? "" : "s"})
              </span>
              <div className="flex items-center gap-3 text-xs">
                <button
                  type="button"
                  onClick={() => setSelectedSeloKeys(null)}
                  className="font-semibold text-[#176b4d] hover:underline"
                >
                  Selecionar todos
                </button>
                <span className="text-slate-300">|</span>
                <button
                  type="button"
                  onClick={() => setSelectedSeloKeys(new Set())}
                  className="font-semibold text-slate-600 hover:underline"
                >
                  Limpar seleção
                </button>
              </div>
            </div>

            <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto pr-1">
              {filteredSeloSummaries.map((s) => {
                const checked = effectiveSelectedKeys.has(s.key);
                return (
                  <button
                    key={s.key}
                    type="button"
                    onClick={() => toggleSeloSelection(s.key)}
                    className={`min-h-[32px] px-2.5 py-1 rounded-lg border text-xs font-semibold flex items-center gap-1.5 transition-colors ${
                      checked
                        ? "bg-white border-[#176b4d] text-slate-900 shadow-2xs"
                        : "bg-slate-100/80 border-slate-200 text-slate-500 hover:text-slate-800"
                    }`}
                  >
                    <span
                      className={`w-3.5 h-3.5 rounded flex items-center justify-center border ${
                        checked
                          ? "bg-[#176b4d] border-[#176b4d] text-white"
                          : "bg-white border-slate-300"
                      }`}
                    >
                      {checked && <Check className="w-2.5 h-2.5" />}
                    </span>
                    <span className="font-mono-tabular font-bold">{s.numeroSelo}</span>
                    <span className="text-[11px] text-slate-500 truncate max-w-[140px]">
                      {s.localizacao} · P.{s.poligonal}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {reportActionMsg && (
          <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2 text-xs text-emerald-900 font-medium flex items-center gap-2">
            <Check className="w-4 h-4 text-emerald-700 shrink-0" />
            <span>{reportActionMsg}</span>
          </div>
        )}
      </div>

      {/* Cabeçalho visível exclusivamente na impressão A4 */}
      <div className="hidden print:block border-b-2 border-[#176b4d] pb-3 mb-4">
        <div className="flex items-start justify-between gap-4">
          <div>
            <p className="text-[11px] font-bold uppercase tracking-wider text-[#176b4d]">
              Checklist de Obras · Relatório Executivo Multi-Selos
            </p>
            <h1 className="text-xl font-bold text-slate-900">
              {isDesktop
                ? "Adições, Supressões e Valor Final pela Composição Analítica Original"
                : "Adições e Supressões de Serviços"}
            </h1>
            <p className="text-xs text-slate-600 mt-0.5">{buildFilterSummaryText()}</p>
          </div>
          <div className="text-right text-xs text-slate-500 font-mono-tabular">
            Gerado em {new Date().toLocaleDateString("pt-BR")}
          </div>
        </div>
      </div>

      {reportLoading ? (
        <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
          Carregando composição e alterações registradas...
        </div>
      ) : selectedSeloSummaries.length === 0 ? (
        <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-2">
          <p className="text-sm font-semibold text-slate-800">
            Nenhum selo com adição ou supressão selecionado para os filtros ativos
          </p>
          <p className="text-xs text-slate-500">
            Ajuste os filtros acima ou marque os selos alterados desejados na seleção multi-selos.
          </p>
        </div>
      ) : (
        <>
          {/* ===================================================================== */}
          {/* RESUMO 1 (PC): VALOR FINAL DO SELO PELA COMPOSIÇÃO ANALÍTICA ORIGINAL */}
          {/* ===================================================================== */}
          {showValorFinalSection && (
            <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4 break-inside-avoid">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 pb-3 border-b border-slate-100">
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    Resumo 1 · Valor Final por Selo (Composição Analítica Original)
                  </h3>
                  <p className="text-xs text-slate-500">
                    Fórmula: <span className="font-semibold text-slate-700">Valor Final Calculado = Valor Original + (+) Adições − (-) Supressões</span> · Teto unitário por selo: {formatCurrencyBRL(budgetCeiling)}.
                  </p>
                </div>
                <div className="flex items-center gap-2 text-xs font-bold font-mono-tabular">
                  <span className="px-2.5 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800">
                    {financialTotals.conformeCount} conforme(s)
                  </span>
                  {financialTotals.acimaCount > 0 && (
                    <span className="px-2.5 py-1 rounded-lg bg-rose-50 border border-rose-200 text-rose-800">
                      {financialTotals.acimaCount} acima do teto
                    </span>
                  )}
                </div>
              </div>

              {/* KPIs Financeiros Consolidados (PC only) */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-3.5">
                  <span className="text-[11px] font-semibold text-slate-500 block">
                    Valor Original (Planilha)
                  </span>
                  <span className="text-lg sm:text-xl font-bold text-slate-900 font-mono-tabular">
                    {formatCurrencyBRL(financialTotals.valorOriginal)}
                  </span>
                </div>
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-3.5">
                  <span className="text-[11px] font-semibold text-emerald-800 block">
                    (+) Total Adições (R$)
                  </span>
                  <span className="text-lg sm:text-xl font-bold text-emerald-800 font-mono-tabular">
                    +{formatCurrencyBRL(financialTotals.valorAdicoes)}
                  </span>
                </div>
                <div className="rounded-xl border border-amber-200 bg-amber-50/70 p-3.5">
                  <span className="text-[11px] font-semibold text-amber-800 block">
                    (-) Total Supressões (R$)
                  </span>
                  <span className="text-lg sm:text-xl font-bold text-amber-800 font-mono-tabular">
                    -{formatCurrencyBRL(financialTotals.valorSupressoes)}
                  </span>
                </div>
                <div className="rounded-xl border border-[#5b21b6]/30 bg-[#5b21b6]/5 p-3.5">
                  <span className="text-[11px] font-semibold text-[#5b21b6] block">
                    Valor Final da Obra (Selos Alterados)
                  </span>
                  <span className="text-lg sm:text-xl font-bold text-[#5b21b6] font-mono-tabular">
                    {formatCurrencyBRL(financialTotals.valorFinalCalculado)}
                  </span>
                </div>
              </div>

              {/* Tabela Multi-Selos com Fórmula + Expansão Analítica */}
              <div className="overflow-auto max-h-[72vh] app-scrollbar rounded-xl border border-slate-200">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="sticky top-0 z-10">
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-3 font-bold">Selo</th>
                      <th className="py-2.5 px-3 font-bold">Localização · Poligonal</th>
                      <th className="py-2.5 px-3 font-bold text-right">Valor Orig.</th>
                      <th className="py-2.5 px-3 font-bold text-right">(+) Adições</th>
                      <th className="py-2.5 px-3 font-bold text-right">(-) Supressões</th>
                      <th className="py-2.5 px-3 font-bold text-right">Valor Final Calc.</th>
                      <th className="py-2.5 px-3 font-bold text-right">Saldo / Excedente</th>
                      <th className="py-2.5 px-3 font-bold text-right">Situação</th>
                      <th className="py-2.5 px-2 print:hidden"></th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {selectedSeloSummaries.map((s) => {
                      const isExpanded = expandedComposicaoKeys.has(s.key);
                      return (
                        <React.Fragment key={s.key}>
                          <tr className="hover:bg-slate-50/70">
                            <td className="py-2.5 px-3 font-bold font-mono-tabular text-slate-900 whitespace-nowrap">
                              {s.numeroSelo}
                              <span className="block text-[10px] font-normal text-slate-500">
                                {s.qtdItensOriginais} orig.
                                {s.qtdItensAdicionadosApp > 0
                                  ? ` · +${s.qtdItensAdicionadosApp} app`
                                  : ""}
                              </span>
                            </td>
                            <td className="py-2.5 px-3">
                              <span className="font-semibold text-slate-900 block">
                                {s.localizacao} · P.{s.poligonal}
                              </span>
                              <span className="text-[11px] text-slate-500">
                                {s.construtora}
                                {s.proprietario ? ` · ${s.proprietario}` : ""}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-tabular font-semibold text-slate-800 whitespace-nowrap">
                              {formatCurrencyBRL(s.valorOriginalTotal)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-tabular font-semibold text-emerald-700 whitespace-nowrap">
                              +{formatCurrencyBRL(s.valorAdicoesTotal)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-tabular font-semibold text-amber-700 whitespace-nowrap">
                              -{formatCurrencyBRL(s.valorSupressoesTotal)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-tabular font-bold text-[#5b21b6] whitespace-nowrap">
                              {formatCurrencyBRL(s.valorFinalCalculadoTotal)}
                            </td>
                            <td
                              className={`py-2.5 px-3 text-right font-mono-tabular font-semibold whitespace-nowrap ${
                                s.isAcimaCalculado ? "text-rose-700" : "text-emerald-700"
                              }`}
                            >
                              {s.isAcimaCalculado
                                ? `+${formatCurrencyBRL(s.diferencaCalculada)} exced.`
                                : `${formatCurrencyBRL(Math.abs(s.diferencaCalculada))} disp.`}
                            </td>
                            <td className="py-2.5 px-3 text-right whitespace-nowrap">
                              {s.isAcimaCalculado ? (
                                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-rose-50 border border-rose-200 text-rose-800 text-[11px] font-bold">
                                  <AlertTriangle className="w-3 h-3" />
                                  <span>Acima ({s.percentualCalculado.toFixed(1)}%)</span>
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] font-bold">
                                  <CheckCircle2 className="w-3 h-3" />
                                  <span>Conforme ({s.percentualCalculado.toFixed(1)}%)</span>
                                </span>
                              )}
                            </td>
                            <td className="py-2.5 px-2 text-right print:hidden">
                              <button
                                type="button"
                                onClick={() => toggleExpandComposicao(s.key)}
                                title="Ver composição analítica original linha a linha"
                                className="min-h-[32px] px-2 rounded-lg border border-slate-200 hover:bg-slate-100 text-[11px] font-semibold text-slate-700 inline-flex items-center gap-1"
                              >
                                {isExpanded ? (
                                  <ChevronDown className="w-3.5 h-3.5" />
                                ) : (
                                  <ChevronRight className="w-3.5 h-3.5" />
                                )}
                                <span>Analítica</span>
                              </button>
                            </td>
                          </tr>

                          {isExpanded && (
                            <tr className="bg-slate-50/90 print:hidden">
                              <td colSpan={9} className="p-3">
                                <div className="rounded-xl border border-slate-200 bg-white overflow-x-auto app-scrollbar">
                                  <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between text-[11px] font-bold text-slate-700">
                                    <span>
                                      Composição Analítica Original — Selo {s.numeroSelo} ({s.itens.length} itens)
                                    </span>
                                    <span className="font-mono-tabular text-[#5b21b6]">
                                      Orig. {formatCurrencyBRL(s.valorOriginalTotal)} + Adições{" "}
                                      {formatCurrencyBRL(s.valorAdicoesTotal)} − Sup.{" "}
                                      {formatCurrencyBRL(s.valorSupressoesTotal)} ={" "}
                                      {formatCurrencyBRL(s.valorFinalCalculadoTotal)}
                                    </span>
                                  </div>
                                  <table className="w-full text-[11px] text-left border-collapse">
                                    <thead>
                                      <tr className="border-b border-slate-200 text-slate-500">
                                        <th className="py-1.5 px-2.5">Serviço (Col M · Col O)</th>
                                        <th className="py-1.5 px-2 text-right">Qtd Orig.</th>
                                        <th className="py-1.5 px-2 text-right">Preço Unit.</th>
                                        <th className="py-1.5 px-2 text-right">Valor Orig.</th>
                                        <th className="py-1.5 px-2 text-right">+Adição</th>
                                        <th className="py-1.5 px-2 text-right">-Supressão</th>
                                        <th className="py-1.5 px-2 text-right">Qtd Final</th>
                                        <th className="py-1.5 px-2.5 text-right">Valor Final</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-100">
                                      {s.itens.map(({ item, fin }) => (
                                        <tr
                                          key={item.id || item.rowNumber}
                                          className={
                                            fin.adicao > 0 || fin.supressao > 0
                                              ? "bg-amber-50/40"
                                              : ""
                                          }
                                        >
                                          <td className="py-1.5 px-2.5 text-slate-800 max-w-[320px]">
                                            <span className="font-semibold">
                                              {item.colM.valorFormatado || "Serviço"}
                                            </span>
                                            {item.colO.valorFormatado && (
                                              <span className="text-slate-500">
                                                {" · "}
                                                {item.colO.valorFormatado}
                                              </span>
                                            )}
                                          </td>
                                          <td className="py-1.5 px-2 text-right font-mono-tabular">
                                            {formatNumInputDisplay(fin.qtdOriginal)}
                                            {fin.unidadeLabel ? ` ${fin.unidadeLabel}` : ""}
                                          </td>
                                          <td className="py-1.5 px-2 text-right font-mono-tabular text-slate-600">
                                            {fin.unitPrice !== null
                                              ? formatCurrencyBRL(fin.unitPrice)
                                              : "—"}
                                          </td>
                                          <td className="py-1.5 px-2 text-right font-mono-tabular">
                                            {formatCurrencyBRL(fin.valorOriginal)}
                                          </td>
                                          <td className="py-1.5 px-2 text-right font-mono-tabular text-emerald-700 font-semibold">
                                            {fin.adicao > 0
                                              ? `+${formatNumInputDisplay(fin.adicao)} (${formatCurrencyBRL(fin.valorAdicao)})`
                                              : "0"}
                                          </td>
                                          <td className="py-1.5 px-2 text-right font-mono-tabular text-amber-700 font-semibold">
                                            {fin.supressao > 0
                                              ? `-${formatNumInputDisplay(fin.supressao)} (${formatCurrencyBRL(fin.valorSupressao)})`
                                              : "0"}
                                          </td>
                                          <td className="py-1.5 px-2 text-right font-mono-tabular font-semibold">
                                            {formatNumInputDisplay(fin.qtdFinal)}
                                          </td>
                                          <td className="py-1.5 px-2.5 text-right font-mono-tabular font-bold text-slate-900">
                                            {formatCurrencyBRL(fin.valorFinalCalculado)}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })}
                  </tbody>
                  <tfoot>
                    <tr className="bg-slate-100 border-t-2 border-slate-300 font-bold text-xs">
                      <td className="py-2.5 px-3 text-slate-900" colSpan={2}>
                        TOTAL CONSOLIDADO ({selectedSeloSummaries.length} selos)
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-tabular text-slate-900 whitespace-nowrap">
                        {formatCurrencyBRL(financialTotals.valorOriginal)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-tabular text-emerald-800 whitespace-nowrap">
                        +{formatCurrencyBRL(financialTotals.valorAdicoes)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-tabular text-amber-800 whitespace-nowrap">
                        -{formatCurrencyBRL(financialTotals.valorSupressoes)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-tabular text-[#5b21b6] whitespace-nowrap">
                        {formatCurrencyBRL(financialTotals.valorFinalCalculado)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-tabular text-slate-700 whitespace-nowrap" colSpan={2}>
                        Impacto líq.:{" "}
                        {financialTotals.impactoLiquido >= 0 ? "+" : "-"}
                        {formatCurrencyBRL(Math.abs(financialTotals.impactoLiquido))}
                      </td>
                      <td className="print:hidden"></td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </section>
          )}

          {/* ===================================================================== */}
          {/* RESUMO 2: TODAS AS ADIÇÕES E SUPRESSÕES (MULTI-SELOS)                 */}
          {/* ===================================================================== */}
          {showAddSupSection && (
            <section className="space-y-3">
              {/* KPIs de Adição / Supressão */}
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <div className="bg-white rounded-2xl border border-slate-200 p-3.5">
                  <span className="text-[11px] font-semibold text-slate-500 block">
                    Selos c/ alterações
                  </span>
                  <span className="text-xl font-bold text-slate-900 font-mono-tabular">
                    {selectedReportGroups.length}
                  </span>
                </div>
                <div className="bg-white rounded-2xl border border-slate-200 p-3.5">
                  <span className="text-[11px] font-semibold text-slate-500 block">
                    Serviços alterados
                  </span>
                  <span className="text-xl font-bold text-slate-900 font-mono-tabular">
                    {selectedReportGroups.reduce((a, g) => a + g.itens.length, 0)}
                  </span>
                </div>
                <div className="bg-white rounded-2xl border border-emerald-200 p-3.5">
                  <span className="text-[11px] font-semibold text-emerald-700 block">
                    Total Adição (Qtd)
                  </span>
                  <span className="text-xl font-bold text-emerald-800 font-mono-tabular">
                    +
                    {formatNumInputDisplay(
                      selectedReportGroups.reduce((a, g) => a + g.totalAdicao, 0),
                    )}
                  </span>
                </div>
                <div className="bg-white rounded-2xl border border-amber-200 p-3.5">
                  <span className="text-[11px] font-semibold text-amber-700 block">
                    Total Supressão (Qtd)
                  </span>
                  <span className="text-xl font-bold text-amber-800 font-mono-tabular">
                    -
                    {formatNumInputDisplay(
                      selectedReportGroups.reduce((a, g) => a + g.totalSupressao, 0),
                    )}
                  </span>
                </div>
              </div>

              {selectedReportGroups.length === 0 ? (
                <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-1.5">
                  <p className="text-sm font-semibold text-slate-800">
                    Nenhuma adição ou supressão lançada nos selos selecionados
                  </p>
                  <p className="text-xs text-slate-500">
                    Os selos selecionados estão exatamente conforme a planilha original.
                  </p>
                </div>
              ) : (
                <div className="space-y-3">
                  {selectedReportGroups.map((group, groupIdx) => {
                      const seloFin = summaryByKey.get(group.key);
                      const finByRowKey = new Map(
                        (seloFin?.itens || []).map((x) => [
                          x.item.id || String(x.item.rowNumber),
                          x.fin,
                        ]),
                      );

                      return (
                        <article
                          key={group.key}
                          className={`bg-white rounded-2xl border border-slate-200 p-4 shadow-sm space-y-3 break-inside-avoid ${
                            groupIdx >= visibleCount ? "hidden print:block" : ""
                          }`}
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
                                {isDesktop && seloFin
                                  ? ` · Valor Orig.: ${formatCurrencyBRL(seloFin.valorOriginalTotal)} → Final: ${formatCurrencyBRL(seloFin.valorFinalCalculadoTotal)}`
                                  : ""}
                              </p>
                            </div>
                            <div className="flex flex-wrap items-center gap-2 text-xs font-bold font-mono-tabular">
                              <span className="px-2 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800">
                                Adição: +{formatNumInputDisplay(group.totalAdicao)}
                                {isDesktop && seloFin
                                  ? ` (${formatCurrencyBRL(seloFin.valorAdicoesTotal)})`
                                  : ""}
                              </span>
                              <span className="px-2 py-1 rounded-lg bg-amber-50 border border-amber-200 text-amber-800">
                                Supressão: -{formatNumInputDisplay(group.totalSupressao)}
                                {isDesktop && seloFin
                                  ? ` (${formatCurrencyBRL(seloFin.valorSupressoesTotal)})`
                                  : ""}
                              </span>
                            </div>
                          </div>

                          <div className="divide-y divide-slate-100">
                            {group.itens.map((item) => {
                              const fin = finByRowKey.get(item.id || String(item.rowNumber));
                              return (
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
                                    {fin && (
                                      <p className="text-[11px] text-slate-600 font-mono-tabular">
                                        Qtd Orig.: {formatNumInputDisplay(fin.qtdOriginal)} → Final:{" "}
                                        {formatNumInputDisplay(fin.qtdFinal)}
                                        {isDesktop && fin.unitPrice !== null
                                          ? ` · Unit.: ${formatCurrencyBRL(fin.unitPrice)} · Impacto: ${fin.impactoLiquido >= 0 ? "+" : "-"}${formatCurrencyBRL(Math.abs(fin.impactoLiquido))}`
                                          : ""}
                                      </p>
                                    )}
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
                                      onClick={() => onEditItem(item)}
                                      className="print:hidden min-h-[36px] px-2.5 py-1 rounded-lg border border-slate-200 hover:bg-slate-50 text-slate-700 text-xs font-semibold flex items-center gap-1"
                                    >
                                      <Pencil className="w-3.5 h-3.5" />
                                      <span>Editar</span>
                                    </button>
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        </article>
                      );
                    },
                  )}

                  {remainingGroups > 0 && (
                    <div className="print:hidden flex justify-center pt-1">
                      <button
                        type="button"
                        onClick={() => setVisibleCount((prev) => prev + PAGE_SIZE)}
                        className="min-h-[42px] px-5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-bold text-slate-700 shadow-xs transition-colors"
                      >
                        Mostrar mais ({Math.min(PAGE_SIZE, remainingGroups)} de {remainingGroups}{" "}
                        restantes)
                      </button>
                    </div>
                  )}
                </div>
              )}
            </section>
          )}
        </>
      )}
    </section>
  );
};
