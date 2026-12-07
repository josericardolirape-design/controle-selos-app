import React, { useEffect, useState } from "react";
import { Check, FileBarChart2, FileDown, Pencil, Search, Share2, X } from "lucide-react";
import type { ServicoSeloItem } from "../../types/checklist";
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
  reportTotals,
  onEditItem,
  formatNumInputDisplay,
}) => {
  const [exportingPdf, setExportingPdf] = useState(false);
  const [reportActionMsg, setReportActionMsg] = useState<string | null>(null);
  const [visibleCount, setVisibleCount] = useState(PAGE_SIZE);

  useEffect(() => {
    setVisibleCount(PAGE_SIZE);
  }, [reportSearch, reportTypeFilter, filteredReportGroups.length]);

  const handleExportPdf = async () => {
    setExportingPdf(true);
    setReportActionMsg(null);
    try {
      const { shareOrDownloadServicosReportPdf } = await import("../../utils/servicosReportPdf");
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

  const handleExportCsv = async () => {
    const { downloadServicosReportCsv } = await import("../../utils/servicosReportPdf");
    downloadServicosReportCsv(filteredReportGroups, {
      somenteQuantidades: !isDesktop,
    });
    setReportActionMsg("Planilha CSV exportada com sucesso.");
  };

  const visibleGroups = filteredReportGroups.slice(0, visibleCount);
  const remainingGroups = Math.max(0, filteredReportGroups.length - visibleGroups.length);

  return (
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
              onClick={() => void handleExportCsv()}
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
              onChange={(e) => onReportSearchChange(e.target.value)}
              placeholder="Filtrar por selo, localização, poligonal, proprietário ou serviço..."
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
          {visibleGroups.map((group) => (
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
                        onClick={() => onEditItem(item)}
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

          {remainingGroups > 0 && (
            <div className="flex justify-center pt-1">
              <button
                type="button"
                onClick={() => setVisibleCount((prev) => prev + PAGE_SIZE)}
                className="min-h-[42px] px-5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-bold text-slate-700 shadow-xs transition-colors"
              >
                Mostrar mais ({Math.min(PAGE_SIZE, remainingGroups)} de {remainingGroups} restantes)
              </button>
            </div>
          )}
        </div>
      )}
    </section>
  );
};
