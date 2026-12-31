import React, { useCallback, useEffect, useMemo, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  FileSpreadsheet,
  GitMerge,
  RefreshCw,
  Sparkles,
} from "lucide-react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import {
  type SealUnificationResult,
  loadAndAuditSeals,
  unifyAndStandardizeSeals,
} from "../../services/sealUnification";
import type { SeloItem, ServicoSeloItem } from "../../types/checklist";
import {
  auditDatabaseCodeDivergences,
  exportDatabaseDivergencesExcel,
} from "../../utils/pdfDivergenceReport";
import type { SealAuditSummary, SealCanonicalStyle } from "../../utils/sealCanonical";

interface SealUnificationTabProps {
  selosReferencia: SeloItem[];
  isOnline: boolean;
  onRefreshData: () => Promise<void>;
}

export const SealUnificationTab: React.FC<SealUnificationTabProps> = ({
  selosReferencia,
  isOnline,
  onRefreshData,
}) => {
  const [style, setStyle] = useState<SealCanonicalStyle>("strip0");
  const [loading, setLoading] = useState(true);
  const [audit, setAudit] = useState<SealAuditSummary | null>(null);
  const [selosCount, setSelosCount] = useState(0);
  const [servicosCount, setServicosCount] = useState(0);
  const [selosPool, setSelosPool] = useState<SeloItem[]>([]);
  const [servicosPool, setServicosPool] = useState<ServicoSeloItem[]>([]);
  const [exportingDbReport, setExportingDbReport] = useState(false);
  const [selectedDupKeys, setSelectedDupKeys] = useState<Set<string>>(() => new Set());
  const [standardizeSingleSeals, setStandardizeSingleSeals] = useState(true);
  const [applying, setApplying] = useState(false);
  const [progressMsg, setProgressMsg] = useState<string | null>(null);
  const [result, setResult] = useState<SealUnificationResult | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const runAudit = useCallback(
    async (targetStyle: SealCanonicalStyle) => {
      setLoading(true);
      setErrorMsg(null);
      try {
        const res = await loadAndAuditSeals({
          selosFallback: selosReferencia,
          supabase: isOnline ? getSupabaseClient() : null,
          style: targetStyle,
        });
        setAudit(res.audit);
        setSelosCount(res.selosCount);
        setServicosCount(res.servicosCount);
        setSelosPool(res.selosPool);
        setServicosPool(res.servicosPool);
        setSelectedDupKeys(new Set(res.audit.duplicateGroups.map((g) => g.key)));
      } catch (err) {
        setErrorMsg(
          err instanceof Error ? err.message : "Não foi possível auditar os selos locais.",
        );
      } finally {
        setLoading(false);
      }
    },
    [isOnline, selosReferencia],
  );

  useEffect(() => {
    void runAudit(style);
  }, [style, runAudit]);

  const dbDivergenceReport = useMemo(
    () =>
      auditDatabaseCodeDivergences({
        selos: selosPool.length > 0 ? selosPool : selosReferencia,
        servicos: servicosPool,
        style,
      }),
    [selosPool, selosReferencia, servicosPool, style],
  );

  const handleExportDbDivergences = async () => {
    if (exportingDbReport) return;
    setExportingDbReport(true);
    try {
      await exportDatabaseDivergencesExcel(dbDivergenceReport);
    } finally {
      setExportingDbReport(false);
    }
  };

  const toggleGroup = (key: string) => {
    setSelectedDupKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const handleApply = async () => {
    if (!audit) return;
    setApplying(true);
    setErrorMsg(null);
    setResult(null);
    setProgressMsg("Iniciando unificação e padronização...");
    try {
      const supabase = isOnline ? getSupabaseClient() : null;
      if (!isOnline && supabase === null) {
        // Permite executar localmente apenas se offline? Melhor exigir conexão quando Supabase está configurado
      }
      const client = getSupabaseClient();
      if (client && !isOnline) {
        throw new Error("Conecte-se à internet para unificar e padronizar os selos no Supabase.");
      }

      const res = await unifyAndStandardizeSeals({
        supabase: client,
        audit,
        selectedDuplicateKeys: selectedDupKeys,
        standardizeSingleSeals,
        servicosPool,
        onProgress: setProgressMsg,
      });
      setResult(res);
      await onRefreshData();
      await runAudit(style);
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : "Erro ao executar unificação de selos.",
      );
    } finally {
      setApplying(false);
      setProgressMsg(null);
    }
  };

  const totalPendingFixes =
    (audit?.duplicateGroups.length || 0) +
    (audit?.formatFixes.length || 0) +
    (audit?.orphanServicosFormatCount || 0);

  return (
    <div className="space-y-5">
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <GitMerge className="w-5 h-5 text-[#176b4d]" />
              <span>Unificar e Padronizar Selos (ex.: A2 ↔ A02)</span>
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Detecta selos equivalentes na mesma localização e poligonal, mescla históricos/laudos em um único selo principal, atualiza os serviços vinculados e padroniza o formato de entrada.
            </p>
          </div>

          <button
            type="button"
            disabled={loading || applying}
            onClick={() => void runAudit(style)}
            className="min-h-[42px] px-4 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5 self-start"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} />
            <span>Reauditar base</span>
          </button>
        </div>

        {/* Seleção do modelo padrão */}
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <button
            type="button"
            onClick={() => setStyle("strip0")}
            className={`p-3.5 rounded-xl border text-left transition-colors ${
              style === "strip0"
                ? "bg-emerald-50/70 border-[#176b4d] text-slate-900"
                : "bg-slate-50 border-slate-200 text-slate-600 hover:bg-white"
            }`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-900">
                Modelo compacto · A2, E6, H5 (Padrão · Sem zero)
              </span>
              {style === "strip0" && <Check className="w-4 h-4 text-[#176b4d]" />}
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              Remove zeros à esquerda (A02 → A2, a 02 → A2) para unificar no mesmo padrão das planilhas Excel, RNL2 e laudos.
            </p>
          </button>

          <button
            type="button"
            onClick={() => setStyle("pad2")}
            className={`p-3.5 rounded-xl border text-left transition-colors ${
              style === "pad2"
                ? "bg-emerald-50/70 border-[#176b4d] text-slate-900"
                : "bg-slate-50 border-slate-200 text-slate-600 hover:bg-white"
            }`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-900">
                Modelo 2 dígitos · A02, E06, H05 (Com zero à esquerda)
              </span>
              {style === "pad2" && <Check className="w-4 h-4 text-[#176b4d]" />}
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              Adiciona zero à esquerda até 09 (A2 → A02, E6 → E06) caso deseje manter 2 dígitos.
            </p>
          </button>
        </div>

        {/* KPIs da Auditoria */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-3">
            <span className="text-[11px] font-semibold text-slate-500 block">
              Base auditada
            </span>
            <span className="text-lg font-bold text-slate-900 font-mono-tabular">
              {selosCount} selos · {servicosCount} serv.
            </span>
          </div>
          <div className="rounded-xl border border-amber-200 bg-amber-50/70 p-3">
            <span className="text-[11px] font-semibold text-amber-800 block">
              Grupos duplicados (A2/A02)
            </span>
            <span className="text-lg font-bold text-amber-900 font-mono-tabular">
              {audit?.duplicateGroups.length ?? 0}
            </span>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-3">
            <span className="text-[11px] font-semibold text-slate-500 block">
              Selos fora do padrão
            </span>
            <span className="text-lg font-bold text-slate-900 font-mono-tabular">
              {audit?.formatFixes.length ?? 0}
            </span>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-3">
            <span className="text-[11px] font-semibold text-slate-500 block">
              Serviços c/ código fora do padrão
            </span>
            <span className="text-lg font-bold text-slate-900 font-mono-tabular">
              {audit?.orphanServicosFormatCount ?? 0}
            </span>
          </div>
        </div>

        {errorMsg && (
          <div className="rounded-xl bg-red-50 border border-red-200 p-3 text-xs text-red-900 flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-red-700 shrink-0" />
            <span>{errorMsg}</span>
          </div>
        )}

        {result && (
          <div className="rounded-xl bg-emerald-50 border border-emerald-200 p-3.5 text-xs text-emerald-950 space-y-1">
            <div className="font-bold flex items-center gap-1.5">
              <CheckCircle2 className="w-4 h-4 text-emerald-700" />
              <span>Unificação e padronização concluídas</span>
            </div>
            <p className="font-mono-tabular">
              {result.unifiedGroupsCount} grupo(s) mesclado(s) · {result.removedDuplicatesCount}{" "}
              duplicado(s) removido(s) · {result.standardizedSelosCount} selo(s) padronizado(s) ·{" "}
              {result.updatedServicosCount} serviço(s) atualizado(s).
            </p>
            {result.errors.length > 0 && (
              <p className="text-red-700 font-semibold">
                Avisos: {result.errors.slice(0, 3).join(" | ")}
              </p>
            )}
          </div>
        )}
      </section>

      {loading ? (
        <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
          Auditando duplicidades e padronização de códigos...
        </div>
      ) : totalPendingFixes === 0 ? (
        <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center space-y-2">
          <CheckCircle2 className="w-8 h-8 text-[#176b4d] mx-auto" />
          <p className="text-sm font-bold text-slate-900">
            Todos os selos já estão únicos e padronizados neste modelo!
          </p>
          <p className="text-xs text-slate-500">
            Novos cadastros agora convertem automaticamente entradas como A02 para A2 (sem zero à esquerda) e bloqueiam duplicidades tanto em selos em andamento quanto finalizados.
          </p>
        </div>
      ) : (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
          {/* Ação em lote */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-3 border-b border-slate-100">
            <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-800 cursor-pointer">
              <input
                type="checkbox"
                checked={standardizeSingleSeals}
                onChange={(e) => setStandardizeSingleSeals(e.target.checked)}
                className="h-4 w-4 rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
              />
              <span>
                Padronizar também os {audit?.formatFixes.length ?? 0} selo(s) individuais e{" "}
                {audit?.orphanServicosFormatCount ?? 0} serviço(s) fora do padrão
              </span>
            </label>

            <button
              type="button"
              disabled={
                applying ||
                (selectedDupKeys.size === 0 &&
                  (!standardizeSingleSeals ||
                    ((audit?.formatFixes.length ?? 0) === 0 &&
                      (audit?.orphanServicosFormatCount ?? 0) === 0)))
              }
              onClick={() => void handleApply()}
              className="min-h-[44px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-bold flex items-center justify-center gap-2 shrink-0"
            >
              <Sparkles className="w-4 h-4" />
              <span>
                {applying
                  ? progressMsg || "Aplicando..."
                  : `Unificar (${selectedDupKeys.size}) e Padronizar`}
              </span>
            </button>
          </div>

          {/* Lista de grupos duplicados */}
          {audit && audit.duplicateGroups.length > 0 && (
            <div className="space-y-2.5">
              <div className="flex items-center justify-between">
                <h3 className="text-xs font-bold uppercase tracking-wider text-slate-600">
                  Duplicidades equivalentes detectadas ({audit.duplicateGroups.length})
                </h3>
                <div className="flex items-center gap-2 text-xs">
                  <button
                    type="button"
                    onClick={() =>
                      setSelectedDupKeys(new Set(audit.duplicateGroups.map((g) => g.key)))
                    }
                    className="font-semibold text-[#176b4d] hover:underline"
                  >
                    Marcar todos
                  </button>
                  <span className="text-slate-300">|</span>
                  <button
                    type="button"
                    onClick={() => setSelectedDupKeys(new Set())}
                    className="font-semibold text-slate-600 hover:underline"
                  >
                    Desmarcar
                  </button>
                </div>
              </div>

              <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden">
                {audit.duplicateGroups.map((g) => {
                  const checked = selectedDupKeys.has(g.key);
                  return (
                    <label
                      key={g.key}
                      className="flex items-start gap-3 p-3.5 hover:bg-slate-50 cursor-pointer"
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleGroup(g.key)}
                        className="mt-1 h-4 w-4 rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
                      />
                      <div className="min-w-0 flex-1 space-y-1">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="text-sm font-bold text-slate-900">
                            {g.localizacao} · Poligonal {g.poligonal}
                          </div>
                          <span className="px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-bold font-mono-tabular">
                            Unificar → {g.targetNumero}
                          </span>
                        </div>
                        <p className="text-xs text-slate-600">
                          Mantém registro principal{" "}
                          <strong className="font-mono-tabular">{g.primary.numero_selo}</strong> (
                          {g.mergedPayload.status === "finalizado"
                            ? `Finalizado ${g.mergedPayload.data_fim || ""}`
                            : "Em andamento"}
                          ) e remove {g.duplicates.length} duplicado(s):{" "}
                          <span className="font-mono-tabular font-semibold">
                            {g.duplicates.map((d) => `${d.numero_selo} (${d.status})`).join(", ")}
                          </span>
                          .
                        </p>
                        <p className="text-[11px] text-slate-500">
                          Serviços vinculados que serão unificados para {g.targetNumero}:{" "}
                          <strong className="font-mono-tabular">{g.affectedServicosCount}</strong>
                        </p>
                      </div>
                    </label>
                  );
                })}
              </div>
            </div>
          )}

          {/* Lista resumida dos selos fora do padrão */}
          {audit && audit.formatFixes.length > 0 && (
            <div className="space-y-2">
              <h3 className="text-xs font-bold uppercase tracking-wider text-slate-600">
                Prévia de padronização individual ({audit.formatFixes.length} selos)
              </h3>
              <div className="flex flex-wrap gap-1.5 max-h-44 overflow-y-auto p-2.5 rounded-xl border border-slate-200 bg-slate-50">
                {audit.formatFixes.slice(0, 80).map((f) => (
                  <span
                    key={f.selo.id}
                    className="px-2 py-1 rounded-lg bg-white border border-slate-200 text-[11px] font-mono-tabular text-slate-800"
                  >
                    {f.selo.localizacao} (P.{f.selo.poligonal}):{" "}
                    <span className="text-amber-700 font-semibold">{f.currentNumero}</span> →{" "}
                    <span className="text-[#176b4d] font-bold">{f.targetNumero}</span>
                  </span>
                ))}
                {audit.formatFixes.length > 80 && (
                  <span className="text-[11px] text-slate-500 px-2 py-1">
                    ...e mais {audit.formatFixes.length - 80} selo(s)
                  </span>
                )}
              </div>
            </div>
          )}
        </section>
      )}

      {/* Relatório completo de Códigos Divergentes por Área (Banco Supabase + Planilha) */}
      {!loading && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div>
              <h3 className="text-sm sm:text-base font-bold text-slate-900">
                Relatório de Códigos Divergentes e Áreas (Banco de Dados)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Cruza todos os selos cadastrados com a tabela de serviços ({servicosCount} linhas) e identifica diferenças de código, poligonal, área ou serviços sem selo equivalente.
              </p>
            </div>
            <button
              type="button"
              disabled={exportingDbReport}
              onClick={() => void handleExportDbDivergences()}
              className="min-h-[40px] px-3.5 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-2 shrink-0 self-start"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>
                {exportingDbReport
                  ? "Gerando Excel..."
                  : `Exportar Relatório (.xlsx · ${dbDivergenceReport.totalOcorrencias})`}
              </span>
            </button>
          </div>

          {dbDivergenceReport.byArea.length === 0 ? (
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-3 text-xs font-semibold text-emerald-900">
              Nenhuma divergência entre selos e serviços encontrada nas áreas auditadas.
            </div>
          ) : (
            <div className="overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full text-left text-xs">
                <thead className="bg-slate-50 text-slate-700 font-bold border-b border-slate-200">
                  <tr>
                    <th className="px-3 py-2.5">Área / Localização</th>
                    <th className="px-3 py-2.5 text-right">Total Ocorr.</th>
                    <th className="px-3 py-2.5 text-right">Dupl./Formato</th>
                    <th className="px-3 py-2.5 text-right">Cód. Diverg.</th>
                    <th className="px-3 py-2.5 text-right">Polig./Área</th>
                    <th className="px-3 py-2.5 text-right">Serv. s/ Selo</th>
                    <th className="px-3 py-2.5">Exemplos (Planilha / App)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {dbDivergenceReport.byArea.map((a) => (
                    <tr key={a.area} className="hover:bg-slate-50">
                      <td className="px-3 py-2 font-semibold text-slate-900">{a.area}</td>
                      <td className="px-3 py-2 text-right font-mono-tabular font-bold">
                        {a.totalOcorrencias}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-tabular text-amber-800">
                        {a.duplicadosOuFormato}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-tabular text-rose-800">
                        {a.codigoDivergente}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-tabular text-sky-800">
                        {a.poligonalOuAreaDivergente}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-tabular text-slate-700">
                        {a.servicosSemSeloApp}
                      </td>
                      <td className="px-3 py-2 font-mono-tabular text-[11px] text-slate-600">
                        {a.exemplos.join(" · ") || "—"}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}
    </div>
  );
};
