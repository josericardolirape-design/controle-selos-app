import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Database,
  FileSpreadsheet,
  GitCompareArrows,
  RefreshCw,
  ShieldCheck,
  Trash2,
  UploadCloud,
} from "lucide-react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import {
  type AcompanhamentoSyncSummary,
  fetchLiveSelosAndAreasFromSupabase,
  loadCommunityAliases,
  saveCommunityAliases,
  syncAcompanhamentoSelosToSupabase,
} from "../../services/acompanhamentoSelosSync";
import { formatDateBR, normalizeArea } from "../../services/checklistClient";
import type { AreaItem, SeloItem } from "../../types/checklist";
import {
  type AcompanhamentoParseResult,
  type ComunidadeMappingSuggestion,
  type ReconciledAcompanhamentoRow,
  type SeloReconciliationStatus,
  buildCommunityMappings,
  parseAcompanhamentoWorkbookFile,
  reconcileAcompanhamentoSelos,
} from "../../utils/acompanhamentoSelosBatch";

const PAGE_SIZE = 25;

interface AcompanhamentoSelosImportTabProps {
  areas: AreaItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosReferencia: SeloItem[];
  isOnline: boolean;
  onBatchSyncComplete?: () => Promise<void> | void;
}

export const AcompanhamentoSelosImportTab: React.FC<AcompanhamentoSelosImportTabProps> = ({
  areas,
  poligonaisPorArea,
  selosReferencia,
  isOnline,
  onBatchSyncComplete,
}) => {
  const supabase = useMemo(() => getSupabaseClient(), []);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [isDragging, setIsDragging] = useState(false);
  const [loadingFile, setLoadingFile] = useState(false);
  const [parseError, setParseError] = useState<string | null>(null);
  const [parsedWorkbook, setParsedWorkbook] = useState<AcompanhamentoParseResult | null>(null);

  const [liveAreas, setLiveAreas] = useState<AreaItem[]>(areas);
  const [livePolysPorArea, setLivePolysPorArea] =
    useState<Record<string, string[]>>(poligonaisPorArea);
  const [liveSelos, setLiveSelos] = useState<SeloItem[]>(selosReferencia);
  const [usingLiveServer, setUsingLiveServer] = useState(false);

  const [savedAliases, setSavedAliases] = useState<Record<string, string>>({});
  const [communityMap, setCommunityMap] = useState<Record<string, string | null>>({});
  const [polyOverrideByRowKey, setPolyOverrideByRowKey] = useState<Record<string, string>>({});
  const [selectionOverrides, setSelectionOverrides] = useState<Record<string, boolean>>({});

  const [statusFilter, setStatusFilter] = useState<
    "para_enviar" | "novo_no_app" | "complemento_conclusao" | "revisar" | "divergente" | "igual_app" | "todos"
  >("para_enviar");
  const [searchText, setSearchText] = useState("");
  const [page, setPage] = useState(1);

  const [syncing, setSyncing] = useState(false);
  const [syncProgressText, setSyncProgressText] = useState("");
  const [syncSummary, setSyncSummary] = useState<AcompanhamentoSyncSummary | null>(null);
  const [syncError, setSyncError] = useState<string | null>(null);

  useEffect(() => {
    setLiveAreas(areas);
    setLivePolysPorArea(poligonaisPorArea);
    setLiveSelos(selosReferencia);
  }, [areas, poligonaisPorArea, selosReferencia]);

  useEffect(() => {
    void loadCommunityAliases().then(setSavedAliases);
  }, []);

  const refreshLiveBase = useCallback(async () => {
    if (!supabase || !isOnline) {
      setUsingLiveServer(false);
      return {
        areas,
        poligonaisPorArea,
        selos: selosReferencia,
      };
    }
    try {
      const live = await fetchLiveSelosAndAreasFromSupabase(supabase);
      const polyMap: Record<string, string[]> = {};
      for (const p of live.poligonais) {
        const k = normalizeArea(p.localizacao);
        if (!k) continue;
        if (!polyMap[k]) polyMap[k] = [];
        if (!polyMap[k].includes(p.poligonal)) {
          polyMap[k].push(p.poligonal);
        }
      }
      setLiveAreas(live.areas);
      setLivePolysPorArea(polyMap);
      setLiveSelos(live.selos);
      setUsingLiveServer(true);
      return {
        areas: live.areas,
        poligonaisPorArea: polyMap,
        selos: live.selos,
      };
    } catch {
      setUsingLiveServer(false);
      return {
        areas,
        poligonaisPorArea,
        selos: selosReferencia,
      };
    }
  }, [areas, isOnline, poligonaisPorArea, selosReferencia, supabase]);

  const handleFileSelected = useCallback(
    async (file: File) => {
      const lower = file.name.toLowerCase();
      if (!lower.endsWith(".xlsx") && !lower.endsWith(".xls")) {
        setParseError("Selecione uma planilha Excel (.xlsx ou .xls) no modelo RNL2 - LOTES.");
        return;
      }

      setLoadingFile(true);
      setParseError(null);
      setSyncSummary(null);
      setSyncError(null);
      setSelectionOverrides({});
      setPolyOverrideByRowKey({});
      setPage(1);

      try {
        const [parsed, aliases, liveBase] = await Promise.all([
          parseAcompanhamentoWorkbookFile(file),
          loadCommunityAliases(),
          refreshLiveBase(),
        ]);

        setSavedAliases(aliases);

        if (parsed.rows.length === 0) {
          setParsedWorkbook(parsed);
          setParseError(
            "Nenhum selo com Data de Início ou Data de Conclusão preenchida foi encontrado nas abas R2 LOTE.",
          );
          return;
        }

        const mappings = buildCommunityMappings({
          rows: parsed.rows,
          areas: liveBase.areas,
          savedAliases: aliases,
        });

        const nextMap: Record<string, string | null> = {};
        for (const m of mappings) {
          nextMap[m.comunidadeKey] = m.mappedAreaName;
        }

        setCommunityMap(nextMap);
        setParsedWorkbook(parsed);
      } catch (err) {
        setParseError(
          err instanceof Error ? err.message : "Não foi possível ler a planilha de acompanhamento.",
        );
      } finally {
        setLoadingFile(false);
      }
    },
    [refreshLiveBase],
  );

  const communitySuggestions: ComunidadeMappingSuggestion[] = useMemo(() => {
    if (!parsedWorkbook) return [];
    const base = buildCommunityMappings({
      rows: parsedWorkbook.rows,
      areas: liveAreas,
      savedAliases,
    });
    return base.map((item) => ({
      ...item,
      mappedAreaName:
        item.comunidadeKey in communityMap ? communityMap[item.comunidadeKey] : item.mappedAreaName,
    }));
  }, [communityMap, liveAreas, parsedWorkbook, savedAliases]);

  const reconciledRows: ReconciledAcompanhamentoRow[] = useMemo(() => {
    if (!parsedWorkbook) return [];
    const base = reconcileAcompanhamentoSelos({
      rows: parsedWorkbook.rows,
      areas: liveAreas,
      poligonaisPorArea: livePolysPorArea,
      selos: liveSelos,
      communityMappingByKey: communityMap,
      polyOverrideByRowKey,
    });
    return base.map((row) => ({
      ...row,
      selectedForSync:
        row.reconciliationStatus === "divergente_app_prevalece" ||
        row.reconciliationStatus === "igual_app" ||
        row.reconciliationStatus === "ambiguo_poligonal" ||
        row.reconciliationStatus === "sem_comunidade"
          ? false
          : row.rowKey in selectionOverrides
            ? selectionOverrides[row.rowKey]
            : row.selectedForSync,
    }));
  }, [communityMap, liveAreas, livePolysPorArea, liveSelos, parsedWorkbook, polyOverrideByRowKey, selectionOverrides]);

  const counts = useMemo(() => {
    let paraEnviar = 0;
    let novos = 0;
    let complementos = 0;
    let divergentes = 0;
    let iguais = 0;
    let revisar = 0;
    let poligonalCorrigida = 0;

    for (const r of reconciledRows) {
      if (r.selectedForSync) paraEnviar += 1;
      if (r.poligonalDivergente) poligonalCorrigida += 1;
      if (r.reconciliationStatus === "novo_no_app") novos += 1;
      else if (r.reconciliationStatus === "complemento_conclusao") complementos += 1;
      else if (r.reconciliationStatus === "divergente_app_prevalece") divergentes += 1;
      else if (r.reconciliationStatus === "igual_app") iguais += 1;
      else revisar += 1;
    }

    return { paraEnviar, novos, complementos, divergentes, iguais, revisar, poligonalCorrigida };
  }, [reconciledRows]);

  const handleChangeCommunityAlias = async (comunidadeKey: string, areaName: string) => {
    const chosen = areaName || null;
    setCommunityMap((prev) => ({
      ...prev,
      [comunidadeKey]: chosen,
    }));

    const nextAliases = { ...savedAliases };
    if (chosen) {
      nextAliases[comunidadeKey] = chosen;
    } else {
      delete nextAliases[comunidadeKey];
    }
    setSavedAliases(nextAliases);
    await saveCommunityAliases(nextAliases);
    setPage(1);
  };

  const handleToggleBulkComplementos = (checked: boolean) => {
    setSelectionOverrides((prev) => {
      const next = { ...prev };
      for (const r of reconciledRows) {
        if (r.reconciliationStatus === "complemento_conclusao") {
          next[r.rowKey] = checked;
        }
      }
      return next;
    });
  };

  const handleSyncSelected = async () => {
    if (!supabase) {
      setSyncError("Supabase não está configurado neste ambiente.");
      return;
    }
    if (!isOnline) {
      setSyncError("Conecte-se à internet para sincronizar os selos no Supabase.");
      return;
    }
    if (counts.paraEnviar === 0) return;

    setSyncing(true);
    setSyncError(null);
    setSyncSummary(null);
    setSyncProgressText("Iniciando sincronização...");

    try {
      const result = await syncAcompanhamentoSelosToSupabase({
        supabase,
        rows: reconciledRows,
        onProgress: ({ label }) => setSyncProgressText(label),
      });
      setSyncSummary(result);
      if (result.failedCount > 0 && result.errorMessage) {
        setSyncError(`Alguns itens falharam: ${result.errorMessage}`);
      }
      await Promise.all([refreshLiveBase(), Promise.resolve(onBatchSyncComplete?.())]);
      setSelectionOverrides({});
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Erro ao sincronizar selos no Supabase.",
      );
    } finally {
      setSyncing(false);
      setSyncProgressText("");
    }
  };

  const handleReset = () => {
    setParsedWorkbook(null);
    setParseError(null);
    setSyncSummary(null);
    setSyncError(null);
    setCommunityMap({});
    setPolyOverrideByRowKey({});
    setSelectionOverrides({});
    setSearchText("");
    setPage(1);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const filteredRows = useMemo(() => {
    const q = normalizeArea(searchText);
    return reconciledRows.filter((r) => {
      if (statusFilter === "para_enviar" && !r.selectedForSync) return false;
      if (statusFilter === "novo_no_app" && r.reconciliationStatus !== "novo_no_app") return false;
      if (
        statusFilter === "complemento_conclusao" &&
        r.reconciliationStatus !== "complemento_conclusao"
      ) {
        return false;
      }
      if (
        statusFilter === "revisar" &&
        r.reconciliationStatus !== "ambiguo_poligonal" &&
        r.reconciliationStatus !== "sem_comunidade"
      ) {
        return false;
      }
      if (statusFilter === "divergente" && r.reconciliationStatus !== "divergente_app_prevalece") {
        return false;
      }
      if (statusFilter === "igual_app" && r.reconciliationStatus !== "igual_app") return false;

      if (!q) return true;
      const hay = normalizeArea(
        [
          r.selo,
          r.comunidadePlanilha,
          r.mappedAreaName || "",
          r.construtora,
          r.poligonalFinal,
          r.sheetName,
        ].join(" "),
      );
      return hay.includes(q);
    });
  }, [reconciledRows, searchText, statusFilter]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pagedRows = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredRows.slice(start, start + PAGE_SIZE);
  }, [filteredRows, safePage]);

  const sortedAreas = useMemo(
    () =>
      [...liveAreas].sort((a, b) =>
        a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }),
      ),
    [liveAreas],
  );

  const statusBadge = (status: SeloReconciliationStatus) => {
    switch (status) {
      case "novo_no_app":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 font-bold text-[11px]">
            Novo no app
          </span>
        );
      case "complemento_conclusao":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-violet-50 border border-violet-200 text-[#5b21b6] font-bold text-[11px]">
            Complemento conclusão
          </span>
        );
      case "divergente_app_prevalece":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-900 font-bold text-[11px]">
            App prevalece
          </span>
        );
      case "igual_app":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 text-slate-600 font-bold text-[11px]">
            Já idêntico
          </span>
        );
      case "ambiguo_poligonal":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800 font-bold text-[11px]">
            Escolher poligonal
          </span>
        );
      case "sem_comunidade":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800 font-bold text-[11px]">
            Vincular comunidade
          </span>
        );
    }
  };

  return (
    <div className="space-y-4">
      {/* 1. Card de Upload */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <GitCompareArrows className="w-5 h-5 text-[#5b21b6] shrink-0" />
              <span>Acompanhamento de Selos (RNL2 · Abas R2 LOTE)</span>
            </h2>
            <p className="text-xs text-slate-600 mt-1">
              Modo <strong>Descoberta e Complemento</strong>: lê as abas{" "}
              <strong>R2 LOTE 1, R2 LOTE 2...</strong> para localizar novos selos com datas e
              preencher conclusões vazias. Os dados e datas do{" "}
              <strong>Aplicativo (campo), Supabase e Planilha Google oficial sempre prevalecem</strong>{" "}
              — selos com datas conflitantes são bloqueados automaticamente contra sobrescrita.
            </p>
          </div>
          {parsedWorkbook && (
            <button
              type="button"
              onClick={handleReset}
              disabled={syncing || loadingFile}
              className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Trocar planilha</span>
            </button>
          )}
        </div>

        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls"
          className="hidden"
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) void handleFileSelected(file);
          }}
        />

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            const file = e.dataTransfer.files?.[0];
            if (file) void handleFileSelected(file);
          }}
          className={`rounded-2xl border-2 border-dashed p-6 text-center transition-colors space-y-3 ${
            isDragging
              ? "border-[#5b21b6] bg-violet-50/70"
              : "border-slate-300 bg-slate-50/60 hover:border-slate-400"
          }`}
        >
          <div className="w-12 h-12 rounded-2xl bg-violet-100 text-[#5b21b6] flex items-center justify-center mx-auto">
            <UploadCloud className="w-6 h-6" />
          </div>
          <div className="space-y-1">
            <p className="text-sm font-bold text-slate-900">
              {loadingFile
                ? "Lendo abas R2 LOTE e comparando com o aplicativo..."
                : "Selecione ou arraste a planilha RNL2 - LOTES - ACOMPANHAMENTO SELOS (.xlsx)"}
            </p>
            <p className="text-xs text-slate-500">
              Funciona com qualquer número de versão no nome do arquivo: (1), (2), (4), (5)...
            </p>
          </div>
          <div className="pt-1">
            <button
              type="button"
              disabled={loadingFile || syncing}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[42px] px-4 py-2 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-60 text-white text-xs font-bold inline-flex items-center gap-2"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>{loadingFile ? "Processando..." : "Selecionar planilha (.xlsx)"}</span>
            </button>
          </div>
        </div>

        {parseError && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-900 font-medium">
            {parseError}
          </div>
        )}

        {syncError && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-900 font-medium">
            {syncError}
          </div>
        )}

        {syncSummary && (
          <div className="rounded-2xl border border-emerald-300 bg-emerald-50/85 p-4 flex items-start gap-3">
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
            <div className="text-xs text-emerald-950 space-y-1">
              <p className="font-bold text-sm">
                Sincronização concluída! Todas as áreas vinculadas foram atualizadas.
              </p>
              <p>
                <strong>{syncSummary.createdCount}</strong> novos selos gravados ·{" "}
                <strong>{syncSummary.updatedCount}</strong> selos atualizados
                {syncSummary.skippedDuplicateCount > 0 &&
                  ` · ${syncSummary.skippedDuplicateCount} duplicados ignorados`}
                .
              </p>
            </div>
          </div>
        )}
      </section>

      {/* 2. Vínculo de Comunidades ("De-Para") */}
      {parsedWorkbook && parsedWorkbook.rows.length > 0 && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Vínculo de Comunidades (Planilha ↔ Área oficial do Aplicativo)
              </h3>
              <p className="text-xs text-slate-500">
                Os vínculos escolhidos ficam salvos para as próximas planilhas. Quem prevalece é
                sempre o nome oficial do aplicativo.
              </p>
            </div>
            <span className="text-[11px] font-semibold text-slate-500">
              Abas lidas: {parsedWorkbook.sheetsRead.join(", ")} ·{" "}
              {parsedWorkbook.skippedNoDatesCount} sem datas ignorados
            </span>
          </div>

          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                  <th className="px-3 py-2">Comunidade na Planilha</th>
                  <th className="px-3 py-2">Construtora</th>
                  <th className="px-3 py-2 text-right">Selos c/ data</th>
                  <th className="px-3 py-2">Correspondência</th>
                  <th className="px-3 py-2">Área oficial no Aplicativo</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {communitySuggestions.map((item) => (
                  <tr key={item.comunidadeKey} className="hover:bg-slate-50/70">
                    <td className="px-3 py-2 font-semibold text-slate-900">
                      {item.comunidadePlanilha}
                    </td>
                    <td className="px-3 py-2 text-slate-600">{item.construtoraPlanilha || "—"}</td>
                    <td className="px-3 py-2 text-right font-mono-tabular font-bold text-slate-800">
                      {item.rowCount}
                    </td>
                    <td className="px-3 py-2 whitespace-nowrap">
                      {item.mappedAreaName ? (
                        item.confidence === "exato" ? (
                          <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] font-bold">
                            Exato
                          </span>
                        ) : item.confidence === "alias_salvo" ? (
                          <span className="px-2 py-0.5 rounded bg-violet-50 border border-violet-200 text-[#5b21b6] text-[11px] font-bold">
                            Salvo
                          </span>
                        ) : (
                          <span className="px-2 py-0.5 rounded bg-blue-50 border border-blue-200 text-blue-800 text-[11px] font-bold">
                            Sugerido ({Math.round(item.score * 100)}%)
                          </span>
                        )
                      ) : (
                        <span className="px-2 py-0.5 rounded bg-red-50 border border-red-200 text-red-800 text-[11px] font-bold">
                          Escolher área
                        </span>
                      )}
                    </td>
                    <td className="px-3 py-2 min-w-[240px]">
                      <select
                        value={item.mappedAreaName || ""}
                        onChange={(e) =>
                          void handleChangeCommunityAlias(item.comunidadeKey, e.target.value)
                        }
                        className={`w-full min-h-[36px] px-2.5 py-1 rounded-lg border text-xs font-medium ${
                          item.mappedAreaName
                            ? "border-slate-300 bg-white text-slate-900"
                            : "border-red-300 bg-red-50 text-red-900"
                        }`}
                      >
                        <option value="">-- Ignorar / Não vincular --</option>
                        {sortedAreas.map((area) => (
                          <option key={area.id} value={area.nome}>
                            {area.nome} ({area.construtora})
                          </option>
                        ))}
                      </select>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* 3. Cruzamento detalhado, regras e sincronização */}
      {parsedWorkbook && reconciledRows.length > 0 && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Conferência com os Selos do Aplicativo
              </h3>
              <p className="text-xs text-slate-500">
                {usingLiveServer
                  ? "Comparado ao vivo com a base atual do Supabase."
                  : "Comparado com o cache local do aplicativo."}
                {counts.poligonalCorrigida > 0 &&
                  ` · ${counts.poligonalCorrigida} selos com poligonal divergente na planilha (mantida a do app).`}
              </p>
            </div>
            <button
              type="button"
              onClick={() => void refreshLiveBase()}
              disabled={!isOnline || !supabase || syncing}
              className="min-h-[36px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>Recarregar base</span>
            </button>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-emerald-800 block">
                Novos no app
              </span>
              <span className="text-base font-extrabold text-emerald-950 font-mono-tabular">
                {counts.novos}
              </span>
            </div>
            <div className="rounded-xl border border-violet-200 bg-violet-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-[#5b21b6] block">
                Complementos fim
              </span>
              <span className="text-base font-extrabold text-slate-900 font-mono-tabular">
                {counts.complementos}
              </span>
            </div>
            <div className="rounded-xl border border-amber-200 bg-amber-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-amber-800 block">
                App prevalece
              </span>
              <span className="text-base font-extrabold text-amber-950 font-mono-tabular">
                {counts.divergentes}
              </span>
            </div>
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2">
              <span className="text-[11px] font-semibold text-slate-500 block">
                Já idênticos
              </span>
              <span className="text-base font-extrabold text-slate-800 font-mono-tabular">
                {counts.iguais}
              </span>
            </div>
            <div className="rounded-xl border border-red-200 bg-red-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-red-800 block">
                Para revisar
              </span>
              <span className="text-base font-extrabold text-red-950 font-mono-tabular">
                {counts.revisar}
              </span>
            </div>
            <div className="rounded-xl border border-emerald-300 bg-emerald-100/70 px-3 py-2">
              <span className="text-[11px] font-bold text-emerald-900 block">
                Marcados p/ envio
              </span>
              <span className="text-base font-extrabold text-emerald-950 font-mono-tabular">
                {counts.paraEnviar}
              </span>
            </div>
          </div>

          {counts.complementos > 0 && (
            <div className="rounded-xl border border-violet-200 bg-violet-50/70 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-800">
              <div className="flex items-start gap-2">
                <ShieldCheck className="w-4 h-4 text-[#5b21b6] shrink-0 mt-0.5" />
                <span>
                  Existem <strong>{counts.complementos}</strong> selos em andamento no app que já
                  possuem <strong>Data de Conclusão</strong> na planilha. Por segurança (app
                  prevalece), eles vêm desmarcados.
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleToggleBulkComplementos(true)}
                  className="px-2.5 py-1 rounded-lg bg-[#5b21b6] text-white font-bold"
                >
                  Marcar complementos
                </button>
                <button
                  type="button"
                  onClick={() => handleToggleBulkComplementos(false)}
                  className="px-2.5 py-1 rounded-lg border border-slate-300 bg-white text-slate-700 font-semibold"
                >
                  Desmarcar
                </button>
              </div>
            </div>
          )}

          {/* Barra de filtro e envio */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-1 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={searchText}
                onChange={(e) => {
                  setSearchText(e.target.value);
                  setPage(1);
                }}
                placeholder="Filtrar selo, comunidade ou aba..."
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 text-xs text-slate-900 focus:border-[#5b21b6] focus:outline-none w-56"
              />
              <select
                value={statusFilter}
                onChange={(e) => {
                  setStatusFilter(e.target.value as typeof statusFilter);
                  setPage(1);
                }}
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-800"
              >
                <option value="para_enviar">Marcados p/ envio ({counts.paraEnviar})</option>
                <option value="novo_no_app">Novos no app ({counts.novos})</option>
                <option value="complemento_conclusao">
                  Complementos conclusão ({counts.complementos})
                </option>
                <option value="revisar">Para revisar ({counts.revisar})</option>
                <option value="divergente">Divergentes · App prevalece ({counts.divergentes})</option>
                <option value="igual_app">Já idênticos ({counts.iguais})</option>
                <option value="todos">Todos ({reconciledRows.length})</option>
              </select>
            </div>

            <button
              type="button"
              disabled={counts.paraEnviar === 0 || !isOnline || !supabase || syncing}
              onClick={() => void handleSyncSelected()}
              className="min-h-[44px] px-5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs sm:text-sm font-bold flex items-center gap-2 shadow-sm"
            >
              <Database className="w-4 h-4" />
              <span>
                {syncing
                  ? syncProgressText || "Sincronizando..."
                  : `Sincronizar ${counts.paraEnviar} selos no Supabase`}
              </span>
            </button>
          </div>

          {/* Tabela paginada */}
          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                  <th className="px-3 py-2 w-8">Enviar</th>
                  <th className="px-3 py-2">Selo / Aba</th>
                  <th className="px-3 py-2">Área oficial ↔ Planilha</th>
                  <th className="px-3 py-2">Poligonal</th>
                  <th className="px-3 py-2">Datas Planilha</th>
                  <th className="px-3 py-2">No Aplicativo</th>
                  <th className="px-3 py-2">Resultado</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {pagedRows.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-4 py-8 text-center text-slate-500">
                      Nenhum registro encontrado neste filtro.
                    </td>
                  </tr>
                ) : (
                  pagedRows.map((row) => {
                    const canSelect =
                      Boolean(row.mappedAreaId) &&
                      (row.reconciliationStatus === "novo_no_app" ||
                        row.reconciliationStatus === "complemento_conclusao");
                    return (
                      <tr key={row.rowKey} className="hover:bg-slate-50/70">
                        <td className="px-3 py-2 align-top">
                          <input
                            type="checkbox"
                            disabled={!canSelect}
                            checked={row.selectedForSync}
                            title={
                              row.reconciliationStatus === "divergente_app_prevalece"
                                ? "Bloqueado: as datas do aplicativo/Supabase/Google prevalecem"
                                : undefined
                            }
                            onChange={(e) =>
                              setSelectionOverrides((prev) => ({
                                ...prev,
                                [row.rowKey]: e.target.checked,
                              }))
                            }
                            className="rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
                          />
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          <div className="font-bold text-slate-900">{row.selo}</div>
                          <div className="text-[11px] text-slate-500">
                            {row.sheetName} · L{row.sourceRow}
                          </div>
                        </td>
                        <td className="px-3 py-2 align-top">
                          <div className="font-semibold text-slate-900">
                            {row.mappedAreaName || "Sem vínculo"}
                          </div>
                          <div className="text-[11px] text-slate-500">
                            Planilha: {row.comunidadePlanilha}
                            {row.construtora ? ` (${row.construtora})` : ""}
                          </div>
                        </td>
                        <td className="px-3 py-2 align-top">
                          {row.reconciliationStatus === "ambiguo_poligonal" ? (
                            <select
                              value=""
                              onChange={(e) => {
                                const val = e.target.value;
                                if (!val) return;
                                setPolyOverrideByRowKey((prev) => ({
                                  ...prev,
                                  [row.rowKey]: val,
                                }));
                              }}
                              className="px-2 py-1 rounded border border-red-300 bg-red-50 text-xs font-semibold text-red-900"
                            >
                              <option value="">Escolher poligonal...</option>
                              {row.candidateSelos.map((c) => (
                                <option key={c.id} value={c.poligonal}>
                                  {c.poligonal} ({c.status === "finalizado" ? "Fin." : "And."})
                                </option>
                              ))}
                            </select>
                          ) : (
                            <div>
                              <span className="font-semibold text-slate-800">
                                {row.poligonalFinal}
                              </span>
                              {row.poligonalDivergente && (
                                <div className="text-[10px] text-amber-700 font-medium flex items-center gap-1">
                                  <AlertTriangle className="w-3 h-3 shrink-0" />
                                  <span>Planilha: {row.poligonalPlanilha}</span>
                                </div>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap font-mono-tabular">
                          <div>Início: {formatDateBR(row.dataInicioIso)}</div>
                          <div>Fim: {formatDateBR(row.dataFimIso)}</div>
                          {row.somenteConclusao && (
                            <span className="text-[10px] text-amber-700 font-sans font-semibold">
                              Só conclusão
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap font-mono-tabular">
                          {row.appSelo ? (
                            <>
                              <div>Início: {formatDateBR(row.appSelo.data_inicio)}</div>
                              <div>Fim: {formatDateBR(row.appSelo.data_fim)}</div>
                            </>
                          ) : (
                            <span className="text-slate-400 font-sans">Não cadastrado</span>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          {statusBadge(row.reconciliationStatus)}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {filteredRows.length > PAGE_SIZE && (
            <div className="flex items-center justify-end gap-2 text-xs text-slate-600">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-50 disabled:opacity-40"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="font-mono-tabular font-semibold">
                Página {safePage} de {totalPages}
              </span>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-50 disabled:opacity-40"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          )}
        </section>
      )}
    </div>
  );
};
