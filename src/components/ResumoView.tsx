import React, { useCallback, useEffect, useMemo, useState } from "react";
import {
  AlertCircle,
  BarChart3,
  Download,
  MapPin,
  RefreshCw,
  Share2,
} from "lucide-react";
import { computeOfflineResumo, db } from "../db/dexieDb";
import type { AreaItem, PoligonalItem, ResumoResponse, SeloItem } from "../types/checklist";
import {
  firstDayOfMonthIso,
  formatDateBR,
  normalizeArea,
  normalizeText,
  todayIsoDate,
} from "../services/checklistClient";
import {
  shareOrDownloadResumoPdf,
  type ResumoLocalizacaoItem,
} from "../utils/resumoPdf";

interface ResumoViewProps {
  construtoras: string[];
  areas: AreaItem[];
  poligonaisDetalhadas?: PoligonalItem[];
  selosEmAndamento: SeloItem[];
  isConnected: boolean;
  syncVersion?: number;
  onOpenSetup: () => void;
}

export const ResumoView: React.FC<ResumoViewProps> = ({
  construtoras,
  areas,
  poligonaisDetalhadas = [],
  selosEmAndamento,
  isConnected,
  syncVersion = 0,
  onOpenSetup,
}) => {
  const [inicio, setInicio] = useState(firstDayOfMonthIso);
  const [fim, setFim] = useState(todayIsoDate);
  const [construtora, setConstrutora] = useState("");
  const [localizacao, setLocalizacao] = useState("");
  const [data, setData] = useState<ResumoResponse | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [pdfFeedback, setPdfFeedback] = useState<string | null>(null);
  const [exportingPdf, setExportingPdf] = useState(false);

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
      const res = await computeOfflineResumo(db, {
        inicio,
        fim,
        construtora: construtora || undefined,
        localizacao: localizacao || undefined,
      });
      setData(res);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Erro ao calcular resumo local.");
    } finally {
      setLoading(false);
    }
  }, [inicio, fim, construtora, localizacao]);

  useEffect(() => {
    void loadResumo();
  }, [loadResumo, areas, selosEmAndamento, syncVersion]);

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
      previstosByArea.set(key, (previstosByArea.get(key) || 0) + Math.max(0, Math.round(Number(p.qtd_selos_previstos))));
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
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div className="space-y-1.5">
          <p className="text-xs font-semibold tracking-wider text-[#176b4d] uppercase">
            Desempenho da equipe
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Resumo
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            Resumo total do período e detalhamento por localização, calculado localmente (funciona offline) e pronto para envio em PDF.
          </p>
        </div>

        {data && (
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => void handleExportPdf(true)}
              disabled={exportingPdf}
              className="min-h-[44px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#13583f] active:scale-[0.99] disabled:opacity-60 text-white text-sm font-semibold whitespace-nowrap flex items-center gap-2 transition-all"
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

      {pdfFeedback && (
        <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-4 py-2.5 text-xs font-medium text-emerald-900">
          {pdfFeedback}
        </div>
      )}

      {/* Filtros */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex items-center justify-between gap-3">
          <div>
            <p className="text-xs font-semibold tracking-wider text-[#176b4d] uppercase">
              Filtro de selos finalizados
            </p>
            <h2 className="text-base font-bold text-slate-900">Período</h2>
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

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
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

        <p className="text-xs text-slate-500">
          O período considera a data de fim dos selos e a data das visitorias. O resumo total construtoras soma
          todas as construtoras; o filtro altera o detalhamento por localização e selos abaixo.
        </p>

        {error && (
          <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-700 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{error}</span>
          </div>
        )}
      </section>

      {data && (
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
                <div className="text-xs font-medium text-slate-500">Visitorias</div>
                <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                  {data.resumo.visitorias}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                <div className="text-xs font-medium text-slate-500">Soma de efetivo</div>
                <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                  {data.resumo.soma_efetivo}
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

          {/* 2. Resumo por Localização */}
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
                {resumoPorLocalizacao.map((loc) => (
                  <div
                    key={loc.localizacao}
                    className="py-3.5 first:pt-0 last:pb-0 flex flex-col sm:flex-row sm:items-center justify-between gap-3"
                  >
                    <div className="min-w-0 space-y-0.5">
                      <div className="text-sm font-bold text-slate-900 truncate">
                        {loc.localizacao}
                      </div>
                      <div className="text-xs text-slate-500">
                        {loc.construtora}
                        {loc.poligonais.length > 0 && (
                          <>
                            {" "}
                            <span aria-hidden="true">·</span>{" "}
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
                ))}
              </div>
            )}
          </section>

          {/* 3. Desempenho por Construtora */}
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
                      <th className="py-2.5 px-3 text-right">Visitorias</th>
                      <th className="py-2.5 px-3 text-right">Efetivo total</th>
                      <th className="py-2.5 px-3 text-right">Média efetivo</th>
                      <th className="py-2.5 px-4 sm:px-3 text-right">Produtividade</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {data.resumo_construtoras.map((item) => (
                      <tr key={item.construtora} className="hover:bg-slate-50/70">
                        <td className="py-3 px-4 sm:px-3 font-semibold text-slate-900">
                          {item.construtora}
                        </td>
                        <td className="py-3 px-3 text-right font-mono-tabular text-slate-800">
                          {item.finalizados}
                        </td>
                        <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                          {item.visitorias}
                        </td>
                        <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                          {item.soma_efetivo}
                        </td>
                        <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                          {formatDecimal(item.media_efetivo, 2)}
                        </td>
                        <td className="py-3 px-4 sm:px-3 text-right font-mono-tabular font-semibold text-[#176b4d]">
                          {formatDecimal(item.produtividade, 4)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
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
                {data.finalizados.map((selo, idx) => (
                  <div
                    key={`${selo.localizacao}-${selo.poligonal}-${selo.numero_selo}-${idx}`}
                    className="py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2"
                  >
                    <div className="min-w-0 space-y-0.5">
                      <div className="text-sm font-bold text-slate-900">
                        <span className="font-mono-tabular">Selo {selo.numero_selo}</span>{" "}
                        <span className="text-slate-400 font-normal">·</span>{" "}
                        <span>{selo.localizacao}</span>
                      </div>
                      <div className="text-xs text-slate-500">
                        {selo.construtora} <span aria-hidden="true">·</span> {selo.poligonal}
                      </div>
                    </div>
                    <div className="text-xs text-slate-600 font-mono-tabular shrink-0">
                      {formatDateBR(selo.data_inicio)} → {formatDateBR(selo.data_fim)}{" "}
                      <span aria-hidden="true">·</span> {selo.duracao_dias}{" "}
                      {selo.duracao_dias === 1 ? "dia" : "dias"}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>
        </>
      )}
    </div>
  );
};
