import React, { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  ArrowRight,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Copy,
  Database,
  Download,
  FileSpreadsheet,
  FolderUp,
  GitCompareArrows,
  HardDrive,
  RefreshCw,
  ShieldCheck,
  Trash2,
  UploadCloud,
  UserCheck,
} from "lucide-react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import { formatCurrencyBRL, normalizeSeal, normalizeText } from "../../services/checklistClient";
import { extractPolyCore } from "../../utils/acompanhamentoSelosBatch";
import {
  type BatchSyncExecutionResult,
  loadExistingActiveFingerprints,
  syncVerifiedExcelRowsToSupabase,
} from "../../services/excelBatchSync";
import {
  MORADORES_CPF_SCHEMA_SQL,
  type MoradoresCpfSyncResult,
  buildMoradoresCpfFromExcelRows,
  parseFlexibleDateToIso,
  syncMoradoresCpfRegistry,
} from "../../services/moradoresCpfSync";
import {
  type SupabaseStorageSnapshot,
  estimateAdditionalServicosBytes,
  evaluateStorageCapacity,
  fetchSupabaseStorageCapacity,
} from "../../services/supabaseStorageMonitor";
import type { AreaItem, SeloItem } from "../../types/checklist";
import {
  type ExcelParsedServicoRow,
  type ExcelVersionConflict,
  type ExistingServicoFingerprintSource,
  type ParsedExcelFileError,
  buildExcelSealMatchKey,
  buildServicosSelosWorkbookBytes,
  classifyBatchDuplicates,
  formatNumberBR,
  locationsAliasMatch,
  parseExcelFilesBatch,
} from "../../utils/excelServicosBatch";

function resolveUploadedSeloIds(
  rows: ExcelParsedServicoRow[],
  selosReferencia: SeloItem[],
): Set<string> | undefined {
  if (selosReferencia.length === 0) return undefined;
  const ids = new Set<string>();
  for (const r of rows) {
    const targetSelo = normalizeSeal(r.seloConcatenado);
    if (!targetSelo) continue;
    const targetPoly = extractPolyCore(r.poligonalTratada) || normalizeText(r.poligonalTratada);
    const match = selosReferencia.find((s) => {
      if (normalizeSeal(s.numero_selo) !== targetSelo) return false;
      const sPoly = extractPolyCore(s.poligonal) || normalizeText(s.poligonal);
      if (targetPoly && sPoly && targetPoly !== sPoly) return false;
      return locationsAliasMatch(r.localizacaoTratada, s.localizacao);
    });
    if (match?.id) ids.add(match.id);
  }
  return ids;
}

const AcompanhamentoSelosImportTab = lazy(() =>
  import("./AcompanhamentoSelosImportTab").then((m) => ({
    default: m.AcompanhamentoSelosImportTab,
  })),
);

const PREVIEW_PAGE_SIZE = 25;

interface ExcelBatchImportTabProps {
  responsavel: string;
  isOnline: boolean;
  selosReferencia: SeloItem[];
  areas?: AreaItem[];
  poligonaisPorArea?: Record<string, string[]>;
  onBatchSyncComplete?: (forceFullServicosPull?: boolean) => Promise<void> | void;
  onBusyChange?: (busy: boolean, label?: string) => void;
  onGoToPdfUpload?: () => void;
  onGoToConflictRecovery?: () => void;
  /** Alinha controles de substituição/exclusão com a política RLS servicos_selos_delete_admin. */
  isAdmin?: boolean;
}

export const ExcelBatchImportTab: React.FC<ExcelBatchImportTabProps> = ({
  responsavel,
  isOnline,
  selosReferencia,
  areas = [],
  poligonaisPorArea = {},
  onBatchSyncComplete,
  onBusyChange,
  onGoToPdfUpload,
  onGoToConflictRecovery,
  isAdmin = false,
}) => {
  const supabase = useMemo(() => getSupabaseClient(), []);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const folderInputRef = useRef<HTMLInputElement>(null);
  const [importMode, setImportMode] = useState<"servicos_laudo" | "acompanhamento_selos">(
    "servicos_laudo",
  );

  const [storageInfo, setStorageInfo] = useState<SupabaseStorageSnapshot | null>(null);
  const [storageLoading, setStorageLoading] = useState(false);
  const [storageError, setStorageError] = useState<string | null>(null);

  const [isDragging, setIsDragging] = useState(false);
  const [phase, setPhase] = useState<"idle" | "parsing" | "verifying" | "ready" | "syncing" | "done">(
    "idle",
  );
  const [progressText, setProgressText] = useState("");
  const [progressPct, setProgressPct] = useState(0);

  const [filesProcessed, setFilesProcessed] = useState(0);
  const [filesWithRows, setFilesWithRows] = useState(0);
  const [parseErrors, setParseErrors] = useState<ParsedExcelFileError[]>([]);
  const [showErrorsList, setShowErrorsList] = useState(false);
  const [verifyWarning, setVerifyWarning] = useState<string | null>(null);
  const [verifiedOnline, setVerifiedOnline] = useState(false);

  const [rawParsedRows, setRawParsedRows] = useState<ExcelParsedServicoRow[]>([]);
  const [existingSources, setExistingSources] = useState<ExistingServicoFingerprintSource[]>([]);
  const [priorizarExcel, setPriorizarExcel] = useState(isAdmin);
  const [substituirExcelAnterior, setSubstituirExcelAnterior] = useState(isAdmin);

  const [allRows, setAllRows] = useState<ExcelParsedServicoRow[]>([]);
  const [novosRows, setNovosRows] = useState<ExcelParsedServicoRow[]>([]);
  const [dupBancoRows, setDupBancoRows] = useState<ExcelParsedServicoRow[]>([]);
  const [dupLoteRows, setDupLoteRows] = useState<ExcelParsedServicoRow[]>([]);
  const [versionConflicts, setVersionConflicts] = useState<ExcelVersionConflict[]>([]);

  const [previewFilter, setPreviewFilter] = useState<"novos" | "duplicados" | "todos">("novos");
  const [previewPage, setPreviewPage] = useState(1);
  const [exportOnlyNew, setExportOnlyNew] = useState(false);
  const [exportingXlsx, setExportingXlsx] = useState(false);

  const [syncResult, setSyncResult] = useState<BatchSyncExecutionResult | null>(null);
  const [syncError, setSyncError] = useState<string | null>(null);
  const [cpfSyncBusy, setCpfSyncBusy] = useState(false);
  const [cpfSyncResult, setCpfSyncResult] = useState<MoradoresCpfSyncResult | null>(null);
  const [copiedCpfSql, setCopiedCpfSql] = useState(false);
  const [showCpfSqlPreview, setShowCpfSqlPreview] = useState(false);
  const [autoSyncOnDrop, setAutoSyncOnDrop] = useState(false);
  const [createdChecklistSelosCount, setCreatedChecklistSelosCount] = useState<number>(0);

  const priorizarExcelRef = useRef(isAdmin);
  const substituirExcelAnteriorRef = useRef(isAdmin);
  const autoSyncOnDropRef = useRef(false);

  useEffect(() => {
    priorizarExcelRef.current = isAdmin && priorizarExcel;
  }, [isAdmin, priorizarExcel]);

  useEffect(() => {
    substituirExcelAnteriorRef.current = isAdmin && substituirExcelAnterior;
  }, [isAdmin, substituirExcelAnterior]);

  useEffect(() => {
    autoSyncOnDropRef.current = autoSyncOnDrop;
  }, [autoSyncOnDrop]);

  useEffect(() => {
    if (!isAdmin) {
      setPriorizarExcel(false);
      setSubstituirExcelAnterior(false);
    }
  }, [isAdmin]);

  useEffect(() => {
    if (rawParsedRows.length === 0) {
      setAllRows([]);
      setNovosRows([]);
      setDupBancoRows([]);
      setDupLoteRows([]);
      setVersionConflicts([]);
      return;
    }
    const uploadedSeloIds =
      isAdmin && substituirExcelAnterior
        ? resolveUploadedSeloIds(rawParsedRows, selosReferencia)
        : undefined;
    const classified = classifyBatchDuplicates(rawParsedRows, existingSources, {
      ignoreLegacySheetRows: isAdmin && priorizarExcel,
      replaceExistingExcelOnUploadedSeals: isAdmin && substituirExcelAnterior,
      knownAreaNames: areas.map((a) => a.nome),
      uploadedSeloIds,
    });
    setAllRows(classified.rows);
    setNovosRows(classified.novos);
    setDupBancoRows(classified.duplicadosBanco);
    setDupLoteRows(classified.duplicadosLote);
    setVersionConflicts(classified.versionConflicts);
    setPreviewFilter(classified.novos.length > 0 ? "novos" : "duplicados");
    setPreviewPage(1);
  }, [areas, existingSources, isAdmin, priorizarExcel, rawParsedRows, selosReferencia, substituirExcelAnterior]);

  const [rnl2BusyState, setRnl2BusyState] = useState<{ busy: boolean; label?: string }>({
    busy: false,
  });

  useEffect(() => {
    const excelBusy =
      phase === "parsing" || phase === "verifying" || phase === "syncing" || cpfSyncBusy;
    const busy = excelBusy || rnl2BusyState.busy;
    const label = excelBusy
      ? progressText || "Importando planilhas Excel..."
      : rnl2BusyState.label;
    onBusyChange?.(busy, label);
    return () => {
      onBusyChange?.(false);
    };
  }, [cpfSyncBusy, onBusyChange, phase, progressText, rnl2BusyState.busy, rnl2BusyState.label]);

  useEffect(() => {
    if (folderInputRef.current) {
      folderInputRef.current.setAttribute("webkitdirectory", "");
      folderInputRef.current.setAttribute("directory", "");
    }
  }, []);

  const refreshStorageCapacity = useCallback(async () => {
    if (!supabase || !isOnline) return;
    setStorageLoading(true);
    setStorageError(null);
    try {
      const snapshot = await fetchSupabaseStorageCapacity(supabase);
      setStorageInfo(snapshot);
    } catch (err) {
      setStorageError(
        err instanceof Error ? err.message : "Não foi possível consultar a capacidade do Supabase.",
      );
    } finally {
      setStorageLoading(false);
    }
  }, [isOnline, supabase]);

  useEffect(() => {
    void refreshStorageCapacity();
  }, [refreshStorageCapacity]);

  const handleFilesSelected = useCallback(
    async (rawList: FileList | File[]) => {
      const excelFiles = Array.from(rawList).filter((file) => {
        const lower = file.name.toLowerCase();
        return (
          (lower.endsWith(".xlsx") || lower.endsWith(".xls")) &&
          !file.name.startsWith("~$")
        );
      });

      if (excelFiles.length === 0) {
        setSyncError("Nenhum arquivo Excel (.xlsx ou .xls) válido foi selecionado.");
        return;
      }

      setSyncError(null);
      setSyncResult(null);
      setCpfSyncResult(null);
      setCreatedChecklistSelosCount(0);
      setVerifyWarning(null);
      setShowErrorsList(false);
      setPreviewPage(1);
      setPhase("parsing");
      setProgressPct(5);
      setProgressText(`Preparando leitura de ${excelFiles.length} arquivos...`);

      const parsed = await parseExcelFilesBatch(
        excelFiles,
        ({ current, total, fileName }) => {
          const pct = Math.min(55, Math.round((current / Math.max(1, total)) * 55));
          setProgressPct(pct);
          setProgressText(`Lendo arquivo ${current} de ${total}: ${fileName}`);
        },
        areas.map((a) => a.nome),
      );

      setFilesProcessed(parsed.filesProcessed);
      setFilesWithRows(parsed.filesWithRows);
      setParseErrors(parsed.errors);

      if (parsed.errors.length > 0) {
        setRawParsedRows([]);
        setExistingSources([]);
        setSyncError(`Importação cancelada: ${parsed.errors.length} arquivo(s) precisa(m) de correção. Verifique os detalhes antes de reenviar.`);
        setPhase("ready");
        setProgressPct(100);
        setProgressText("");
        return;
      }

      if (parsed.rows.length === 0) {
        setRawParsedRows([]);
        setExistingSources([]);
        setPhase("ready");
        setProgressPct(100);
        setProgressText("");
        return;
      }

      setPhase("verifying");
      setProgressPct(60);
      setProgressText("Verificando registros já ativos no aplicativo e no Supabase...");

      const existing = await loadExistingActiveFingerprints(supabase, (loaded) => {
        setProgressText(`Verificando duplicidade (${loaded.toLocaleString("pt-BR")} registros ativos)...`);
      });
      setVerifiedOnline(existing.verifiedFromSupabase);
      if (existing.warning) {
        setVerifyWarning(existing.warning);
      }

      setExistingSources(existing.sources);
      setRawParsedRows(parsed.rows);

      // Grava automaticamente Selos do Checklist + Moradores/CPF + Serviços novos sem travar
      const knownAreaNamesList = areas.map((a) => a.nome);
      const builtMoradores = buildMoradoresCpfFromExcelRows(
        parsed.rows,
        selosReferencia,
        "excel",
        knownAreaNamesList,
      );
      let shouldRefreshApp = false;
      let finishedAutoSync = false;
      let forceFullPull = false;
      let pendingCpfRes: MoradoresCpfSyncResult | null = null;
      let pendingCreatedSelosCount = 0;
      let effectiveSelosRef = selosReferencia;
      let enrichedMoradores = builtMoradores;

      const visitDateByChave = new Map<string, string>();
      const todayIso = new Date().toISOString().slice(0, 10);
      for (const r of parsed.rows) {
        const iso = parseFlexibleDateToIso(r.dataVisita);
        if (!iso || iso >= todayIso) continue;
        const loc = r.localizacaoTratada || r.nucleo || "";
        const seal = r.seloConcatenado || `${r.quadra}${r.unidade}`;
        if (!loc || !seal) continue;
        const k = buildExcelSealMatchKey(loc, r.poligonalTratada || "", seal, knownAreaNamesList);
        if (k && !visitDateByChave.has(k)) visitDateByChave.set(k, iso);
      }

      if (autoSyncOnDropRef.current && enrichedMoradores.length > 0) {
        setProgressPct(76);
        setProgressText(
          `Salvando ${enrichedMoradores.length.toLocaleString("pt-BR")} morador(es) e CPF para cruzamento com OS...`,
        );
        try {
          const autoCpfRes = await syncMoradoresCpfRegistry({
            supabase: isOnline ? supabase : null,
            items: enrichedMoradores,
          });
          pendingCpfRes = autoCpfRes;
          if (autoCpfRes.remoteSavedCount > 0) {
            shouldRefreshApp = true;
          }
        } catch (err) {
          pendingCpfRes = {
            totalPrepared: enrichedMoradores.length,
            withCpfCount: enrichedMoradores.filter((m) => m.cpf_digits.length >= 11).length,
            withPdfTitleCount: 0,
            localSavedCount: 0,
            remoteSavedCount: 0,
            missingTable: false,
            warning:
              err instanceof Error
                ? `Falha na gravação automática de moradores_cpf: ${err.message}`
                : "Falha ao gravar moradores_cpf automaticamente.",
          };
        }
      }

      if (autoSyncOnDropRef.current) {
        const usePriorizarExcel = isAdmin && priorizarExcelRef.current;
        const useSubstituirExcel = isAdmin && substituirExcelAnteriorRef.current;
        const autoUploadedSeloIds = useSubstituirExcel
          ? resolveUploadedSeloIds(parsed.rows, effectiveSelosRef)
          : undefined;
        const classified = classifyBatchDuplicates(parsed.rows, existing.sources, {
          ignoreLegacySheetRows: usePriorizarExcel,
          replaceExistingExcelOnUploadedSeals: useSubstituirExcel,
          knownAreaNames: areas.map((a) => a.nome),
          uploadedSeloIds: autoUploadedSeloIds,
        });

        if (isOnline && supabase && classified.novos.length > 0) {
          setPhase("syncing");
          setProgressPct(81);
          setProgressText(
            `Sincronizando ${classified.novos.length.toLocaleString("pt-BR")} serviços novos no Supabase...`,
          );
          try {
            const autoSyncRes = await syncVerifiedExcelRowsToSupabase({
              supabase,
              rows: classified.novos,
              responsavel,
              selosReferencia: effectiveSelosRef,
              replaceLegacySheetRowsForUploadedSeals: usePriorizarExcel,
              replaceExistingExcelRowsForUploadedSeals: useSubstituirExcel,
              existingSourcesSnapshot: existing.sources,
              onProgress: ({ sent, total }) => {
                const pct = 81 + Math.round((sent / Math.max(1, total)) * 15);
                setProgressPct(Math.min(96, pct));
                setProgressText(
                  `Sincronizando ${sent.toLocaleString("pt-BR")} de ${total.toLocaleString("pt-BR")} serviços no Supabase...`,
                );
              },
            });
            setSyncResult(autoSyncRes);
            if (autoSyncRes.failedChunks > 0 && autoSyncRes.errorMessage) {
              setSyncError(`Alguns lotes falharam: ${autoSyncRes.errorMessage}`);
            } else {
              finishedAutoSync = true;
            }
            if (autoSyncRes.replacedLegacyCount > 0 || useSubstituirExcel) {
              forceFullPull = true;
            }
            if (
              autoSyncRes.insertedCount > 0 ||
              autoSyncRes.replacedLegacyCount > 0 ||
              autoSyncRes.preservedMeasurementsCount > 0
            ) {
              shouldRefreshApp = true;
            }
          } catch (err) {
            setSyncError(
              err instanceof Error ? err.message : "Falha ao enviar serviços automaticamente.",
            );
          }
        }
      }

      if (shouldRefreshApp) {
        setProgressPct(98);
        setProgressText("Atualizando painel do aplicativo...");
        await Promise.all([
          refreshStorageCapacity(),
          Promise.resolve(onBatchSyncComplete?.(forceFullPull)),
        ]);
      }

      setCreatedChecklistSelosCount(pendingCreatedSelosCount);
      if (pendingCpfRes) setCpfSyncResult(pendingCpfRes);
      setPhase(finishedAutoSync ? "done" : "ready");
      setProgressPct(100);
      setProgressText("");
    },
    [
      areas,
      isAdmin,
      isOnline,
      onBatchSyncComplete,
      refreshStorageCapacity,
      responsavel,
      selosReferencia,
      supabase,
    ],
  );

  const handleReset = () => {
    setPhase("idle");
    setRawParsedRows([]);
    setExistingSources([]);
    setAllRows([]);
    setNovosRows([]);
    setDupBancoRows([]);
    setDupLoteRows([]);
    setVersionConflicts([]);
    setParseErrors([]);
    setFilesProcessed(0);
    setFilesWithRows(0);
    setSyncResult(null);
    setCpfSyncResult(null);
    setCreatedChecklistSelosCount(0);
    setSyncError(null);
    setVerifyWarning(null);
    setProgressText("");
    setProgressPct(0);
    if (fileInputRef.current) fileInputRef.current.value = "";
    if (folderInputRef.current) folderInputRef.current.value = "";
  };

  const handleDownloadConvertedXlsx = async () => {
    const targetRows = exportOnlyNew ? novosRows : allRows;
    if (targetRows.length === 0) return;

    setExportingXlsx(true);
    try {
      const bytes = await buildServicosSelosWorkbookBytes(targetRows);
      const safeBytes = new Uint8Array(bytes.byteLength);
      safeBytes.set(bytes);
      const blob = new Blob([safeBytes.buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      const dateSuffix = new Date().toISOString().slice(0, 10);
      link.href = url;
      link.download = `servicos_selos_padronizado_${dateSuffix}.xlsx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } finally {
      setExportingXlsx(false);
    }
  };

  const moradoresCpfItems = useMemo(
    () =>
      buildMoradoresCpfFromExcelRows(
        allRows,
        selosReferencia,
        "excel",
        areas.map((a) => a.nome),
      ),
    [allRows, areas, selosReferencia],
  );

  const moradoresWithCpfCount = useMemo(
    () => moradoresCpfItems.filter((m) => m.cpf_digits.length >= 11).length,
    [moradoresCpfItems],
  );

  const handleCopyMoradoresCpfSql = async () => {
    try {
      await navigator.clipboard.writeText(MORADORES_CPF_SCHEMA_SQL);
      setCopiedCpfSql(true);
      window.setTimeout(() => setCopiedCpfSql(false), 3000);
    } catch {
      setCopiedCpfSql(false);
    }
  };

  const handleSyncMoradoresCpfOnly = async () => {
    if (moradoresCpfItems.length === 0 || cpfSyncBusy) return;
    setCpfSyncBusy(true);
    setSyncError(null);
    try {
      const cpfRes = await syncMoradoresCpfRegistry({
        supabase: isOnline ? supabase : null,
        items: moradoresCpfItems,
      });
      setCpfSyncResult(cpfRes);
      if (cpfRes.remoteSavedCount > 0) {
        await Promise.all([refreshStorageCapacity(), Promise.resolve(onBatchSyncComplete?.())]);
      }
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Falha ao gravar o cadastro de Moradores e CPF.",
      );
    } finally {
      setCpfSyncBusy(false);
    }
  };

  const handleSyncToSupabase = async () => {
    if (!supabase) {
      setSyncError("Supabase não está configurado neste ambiente.");
      return;
    }
    if (!isOnline) {
      setSyncError("Conecte-se à internet para sincronizar os novos serviços no Supabase.");
      return;
    }
    if (novosRows.length === 0 && !(isAdmin && (priorizarExcel || substituirExcelAnterior) && rawParsedRows.length > 0)) {
      return;
    }

    setSyncError(null);
    setPhase("syncing");
    setProgressPct(0);
    setProgressText(`Preparando envio de ${novosRows.length} serviços para o Supabase...`);

    try {
      let effectiveExistingSources = existingSources;
      let rowsToSend = novosRows;

      if (isAdmin && (priorizarExcel || substituirExcelAnterior) && (syncResult || rowsToSend.length === 0)) {
        setProgressText("Atualizando registros ativos no Supabase antes de substituir...");
        const refreshed = await loadExistingActiveFingerprints(supabase);
        effectiveExistingSources = refreshed.sources;
        setExistingSources(refreshed.sources);
        const uploadedSeloIds = substituirExcelAnterior
          ? resolveUploadedSeloIds(rawParsedRows, selosReferencia)
          : undefined;
        const reclassified = classifyBatchDuplicates(rawParsedRows, refreshed.sources, {
          ignoreLegacySheetRows: isAdmin && priorizarExcel,
          replaceExistingExcelOnUploadedSeals: isAdmin && substituirExcelAnterior,
          knownAreaNames: areas.map((a) => a.nome),
          uploadedSeloIds,
        });
        rowsToSend = reclassified.novos;
      }

      if (rowsToSend.length === 0) {
        setPhase("ready");
        setProgressPct(100);
        setProgressText("");
        return;
      }

      setProgressText(`Enviando 0 de ${rowsToSend.length} serviços para o Supabase...`);

      const res = await syncVerifiedExcelRowsToSupabase({
        supabase,
        rows: rowsToSend,
        responsavel,
        selosReferencia,
        replaceLegacySheetRowsForUploadedSeals: isAdmin && priorizarExcel,
        replaceExistingExcelRowsForUploadedSeals: isAdmin && substituirExcelAnterior,
        existingSourcesSnapshot: effectiveExistingSources,
        onProgress: ({ sent, total }) => {
          const pct = Math.min(95, Math.round((sent / Math.max(1, total)) * 95));
          setProgressPct(pct);
          setProgressText(`Sincronizando ${sent} de ${total} serviços no Supabase...`);
        },
      });

      if (moradoresCpfItems.length > 0) {
        let enrichedItems = moradoresCpfItems;
        setProgressPct(98);
        setProgressText(
          `Gravando cadastro de ${enrichedItems.length} morador(es) e CPF para cruzamento com OS...`,
        );
        const cpfRes = await syncMoradoresCpfRegistry({
          supabase,
          items: enrichedItems,
        });
        setCpfSyncResult(cpfRes);
      }

      setSyncResult(res);
      if (res.failedChunks > 0 && res.errorMessage) {
        setSyncError(`Alguns lotes falharam: ${res.errorMessage}`);
      }
      setPhase("done");
      setProgressPct(100);
      setProgressText("");
      await Promise.all([
        refreshStorageCapacity(),
        Promise.resolve(
          onBatchSyncComplete?.(
            res.replacedLegacyCount > 0 || (isAdmin && substituirExcelAnterior),
          ),
        ),
      ]);
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Falha ao enviar serviços para o Supabase.",
      );
      setPhase("ready");
      setProgressText("");
    }
  };

  const totalDuplicados = dupBancoRows.length + dupLoteRows.length;

  const totalValorNovos = useMemo(
    () =>
      Math.round(
        novosRows.reduce((sum, r) => sum + (Number.isFinite(r.valorFinal) ? r.valorFinal : 0), 0) *
          100,
      ) / 100,
    [novosRows],
  );

  const filteredPreviewRows = useMemo(() => {
    if (previewFilter === "novos") return novosRows;
    if (previewFilter === "duplicados") return [...dupBancoRows, ...dupLoteRows];
    return allRows;
  }, [allRows, dupBancoRows, dupLoteRows, novosRows, previewFilter]);

  const totalPreviewPages = Math.max(1, Math.ceil(filteredPreviewRows.length / PREVIEW_PAGE_SIZE));
  const safePage = Math.min(previewPage, totalPreviewPages);
  const pagedPreviewRows = useMemo(() => {
    const start = (safePage - 1) * PREVIEW_PAGE_SIZE;
    return filteredPreviewRows.slice(start, start + PREVIEW_PAGE_SIZE);
  }, [filteredPreviewRows, safePage]);

  const projectedCapacity = useMemo(() => {
    if (!storageInfo || novosRows.length === 0) return null;
    const addBytes = estimateAdditionalServicosBytes(novosRows.length);
    return evaluateStorageCapacity(storageInfo.usedBytes + addBytes, storageInfo.limitBytes);
  }, [novosRows.length, storageInfo]);

  const capacityBarColor =
    storageInfo?.status === "critico"
      ? "bg-red-600"
      : storageInfo?.status === "atencao"
        ? "bg-amber-500"
        : "bg-emerald-600";

  const capacityBoxStyle =
    storageInfo?.status === "critico"
      ? "border-red-300 bg-red-50/80"
      : storageInfo?.status === "atencao"
        ? "border-amber-300 bg-amber-50/80"
        : "border-slate-200 bg-white";

  return (
    <div className="space-y-4">
      {/* 1. Barra compacta de capacidade do Supabase */}
      <section className={`rounded-2xl border px-4 py-3 shadow-xs space-y-2 ${capacityBoxStyle}`}>
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2 text-xs text-slate-700">
            <HardDrive className="w-4 h-4 text-[#176b4d] shrink-0" />
            <span>
              <strong>Banco Supabase:</strong>{" "}
              {storageInfo
                ? `${storageInfo.usedMb.toFixed(1).replace(".", ",")} / ${storageInfo.limitMb} MB (${storageInfo.percentUsed.toFixed(1).replace(".", ",")}%) · ${storageInfo.counts.servicos_selos.toLocaleString("pt-BR")} serviços`
                : isOnline
                  ? "Verificando armazenamento..."
                  : "Offline"}
            </span>
          </div>
          <button
            type="button"
            onClick={() => void refreshStorageCapacity()}
            disabled={storageLoading || !isOnline || !supabase}
            className="min-h-[30px] px-2.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-60 text-[11px] font-semibold text-slate-700 flex items-center gap-1"
          >
            <RefreshCw className={`w-3 h-3 ${storageLoading ? "animate-spin" : ""}`} />
            <span>Atualizar</span>
          </button>
        </div>

        {storageInfo && storageInfo.status !== "ok" && (
          <div
            className={`rounded-xl border px-3 py-2 text-xs font-medium flex items-start gap-2 ${
              storageInfo.status === "critico"
                ? "bg-red-100/80 border-red-300 text-red-950"
                : "bg-amber-100/80 border-amber-300 text-amber-950"
            }`}
          >
            <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
            <span>
              {storageInfo.status === "critico"
                ? "Seu plano gratuito do Supabase (500 MB) está muito próximo do limite."
                : "Seu banco Supabase ultrapassou 75% do limite de 500 MB."}
            </span>
          </div>
        )}

        {projectedCapacity && projectedCapacity.status !== "ok" && (
          <div className="rounded-xl border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-950 flex items-start gap-2">
            <Database className="w-4 h-4 shrink-0 mt-0.5 text-amber-700" />
            <span>
              Projeção após este lote ({novosRows.length.toLocaleString("pt-BR")} linhas):{" "}
              <strong>
                ~{projectedCapacity.usedMb.toFixed(1).replace(".", ",")} MB (
                {projectedCapacity.percentUsed.toFixed(1).replace(".", ",")}%)
              </strong>
              .
            </span>
          </div>
        )}

        {storageError && <p className="text-xs text-red-700 font-medium">{storageError}</p>}
      </section>

      {/* Seletor do modelo de planilha Excel para importação no PC */}
      <div className="bg-white rounded-2xl border border-slate-200 p-1.5 shadow-sm grid grid-cols-2 gap-1.5">
        <button
          type="button"
          onClick={() => setImportMode("servicos_laudo")}
          className={`min-h-[42px] px-3 py-2 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
            importMode === "servicos_laudo"
              ? "bg-[#5b21b6] text-white shadow-xs"
              : "text-slate-600 hover:bg-slate-50"
          }`}
        >
          <FileSpreadsheet className="w-4 h-4 shrink-0" />
          <span className="truncate">Passo 1 · Planilhas Excel (Serviços &amp; CPF)</span>
        </button>
        <button
          type="button"
          onClick={() => setImportMode("acompanhamento_selos")}
          className={`min-h-[42px] px-3 py-2 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
            importMode === "acompanhamento_selos"
              ? "bg-[#176b4d] text-white shadow-xs"
              : "text-slate-600 hover:bg-slate-50"
          }`}
        >
          <GitCompareArrows className="w-4 h-4 shrink-0" />
          <span className="truncate">Referência RNL2 Lotes (Datas / Poligonais)</span>
        </button>
      </div>

      {importMode === "acompanhamento_selos" ? (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando conciliador RNL2 (R2 LOTE)...
            </div>
          }
        >
          <AcompanhamentoSelosImportTab
            areas={areas}
            poligonaisPorArea={poligonaisPorArea}
            selosReferencia={selosReferencia}
            isOnline={isOnline}
            onBusyChange={(busy, label) => setRnl2BusyState({ busy, label })}
            onBatchSyncComplete={async () => {
              await Promise.all([refreshStorageCapacity(), Promise.resolve(onBatchSyncComplete?.())]);
            }}
          />
        </Suspense>
      ) : (
        <>
          {/* 2. Área de Upload em Lote (Milhares de arquivos Excel) */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h1 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <FileSpreadsheet className="w-5 h-5 text-[#5b21b6] shrink-0" />
              <span>Passo 1 · Inserir Planilhas Excel</span>
            </h1>
            <p className="text-xs text-slate-600 mt-1">
              O sistema extrai automaticamente <strong>Titular + CPF + Selo (Coluna I + J)</strong> e os serviços, grava tudo sem duplicidade e <strong>preserva o Checklist inicial</strong> sem criar selos &quot;Em andamento&quot; com data de hoje.
            </p>
            {onGoToConflictRecovery && (
              <div className="mt-2">
                <button
                  type="button"
                  onClick={onGoToConflictRecovery}
                  className="px-3 py-1 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-950 text-[11px] font-bold inline-flex items-center gap-1.5"
                >
                  <AlertTriangle className="w-3.5 h-3.5 text-amber-700" />
                  <span>Limpar selos criados pelo Excel com data de hoje no Checklist</span>
                </button>
              </div>
            )}
            {(cpfSyncResult?.missingTable || cpfSyncResult?.missingPdfTitleColumns) && (
              <div className="mt-2 flex flex-wrap items-center gap-2 text-[11px]">
                <button
                  type="button"
                  onClick={() => void handleCopyMoradoresCpfSql()}
                  className="px-2.5 py-1 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 font-bold inline-flex items-center gap-1"
                >
                  {copiedCpfSql ? (
                    <Check className="w-3 h-3 text-emerald-700" />
                  ) : (
                    <Copy className="w-3 h-3" />
                  )}
                  <span>
                    {copiedCpfSql
                      ? "SQL moradores_cpf copiado!"
                      : "Copiar SQL pendente (Supabase)"}
                  </span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowCpfSqlPreview((v) => !v)}
                  className="px-2.5 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 font-semibold inline-flex items-center gap-1"
                >
                  <Database className="w-3 h-3 text-slate-600" />
                  <span>{showCpfSqlPreview ? "Ocultar SQL" : "Ver SQL"}</span>
                </button>
              </div>
            )}
          </div>
          {allRows.length > 0 && (
            <button
              type="button"
              onClick={handleReset}
              disabled={phase === "parsing" || phase === "verifying" || phase === "syncing"}
              className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Limpar lote</span>
            </button>
          )}
        </div>

        {showCpfSqlPreview && (
          <div className="rounded-xl border border-slate-200 bg-slate-900 text-slate-100 p-3 space-y-2">
            <div className="flex items-center justify-between gap-2 text-[11px]">
              <span className="font-bold text-amber-300">
                Cole no SQL Editor do Supabase para atualizar moradores_cpf:
              </span>
              <button
                type="button"
                onClick={() => void handleCopyMoradoresCpfSql()}
                className="px-2 py-0.5 rounded bg-amber-600 hover:bg-amber-500 text-white font-bold inline-flex items-center gap-1"
              >
                {copiedCpfSql ? <Check className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
                <span>{copiedCpfSql ? "Copiado!" : "Copiar tudo"}</span>
              </button>
            </div>
            <pre className="text-[10px] leading-relaxed overflow-x-auto max-h-48 whitespace-pre-wrap select-all font-mono">
              {MORADORES_CPF_SCHEMA_SQL}
            </pre>
          </div>
        )}

        <input
          ref={fileInputRef}
          type="file"
          multiple
          accept=".xlsx,.xls"
          className="hidden"
          onChange={(e) => {
            if (e.target.files && e.target.files.length > 0) {
              void handleFilesSelected(e.target.files);
            }
          }}
        />
        <input
          ref={folderInputRef}
          type="file"
          multiple
          accept=".xlsx,.xls"
          className="hidden"
          onChange={(e) => {
            if (e.target.files && e.target.files.length > 0) {
              void handleFilesSelected(e.target.files);
            }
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
            if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
              void handleFilesSelected(e.dataTransfer.files);
            }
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
              Arraste aqui suas planilhas .xlsx / .xls ou selecione a pasta inteira
            </p>
            <p className="text-xs text-slate-500">
              Pode enviar arquivos de várias obras juntos; o sistema organiza e evita duplicidades sozinho.
            </p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2.5 pt-1">
            <button
              type="button"
              disabled={phase === "parsing" || phase === "verifying" || phase === "syncing"}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[42px] px-4 py-2 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-60 text-white text-xs font-bold flex items-center gap-2"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>Selecionar arquivos (.xlsx)</span>
            </button>
            <button
              type="button"
              disabled={phase === "parsing" || phase === "verifying" || phase === "syncing"}
              onClick={() => folderInputRef.current?.click()}
              className="min-h-[42px] px-4 py-2 rounded-xl border border-violet-300 bg-white hover:bg-violet-50 disabled:opacity-60 text-[#5b21b6] text-xs font-bold flex items-center gap-2"
            >
              <FolderUp className="w-4 h-4" />
              <span>Selecionar pasta inteira</span>
            </button>
          </div>

          <div className="flex flex-col items-center gap-1.5 pt-1">
            <label className="inline-flex items-center justify-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={autoSyncOnDrop}
                disabled={phase === "syncing"}
                onChange={(e) => {
                  const checked = e.target.checked;
                  autoSyncOnDropRef.current = checked;
                  setAutoSyncOnDrop(checked);
                }}
                className="rounded border-slate-300 text-[#5b21b6] focus:ring-[#5b21b6]"
              />
              <span>
                Sincronizar automaticamente serviços novos e CPFs ao carregar (desmarcado para revisar antes)
              </span>
            </label>

            <label className="inline-flex items-center justify-center gap-2 text-[11px] text-slate-500 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={false}
                disabled
                className="rounded border-slate-300 text-amber-600 focus:ring-amber-600"
              />
              <span>
                Criação de selos inéditos pelo Excel bloqueada; cadastre novos selos pelo aplicativo
              </span>
            </label>
          </div>
        </div>

        {/* Opções de substituição sempre visíveis e clicáveis no Passo 1 (exceto durante envio ativo) */}
        <div className="rounded-xl border border-violet-200 bg-violet-50/70 px-3.5 py-3 space-y-2">
          <label className="flex items-start gap-2.5 text-xs text-slate-900 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={isAdmin && priorizarExcel}
              onChange={(e) => {
                const checked = isAdmin && e.target.checked;
                priorizarExcelRef.current = checked;
                setPriorizarExcel(checked);
                if (phase === "done") setPhase("ready");
              }}
              disabled={!isAdmin || phase === "syncing"}
              className="mt-0.5 rounded border-violet-300 text-[#5b21b6] focus:ring-[#5b21b6]"
            />
            <span>
              <strong className="text-[#5b21b6]">Prioridade do Excel (Admin):</strong> substituir
              automaticamente quaisquer itens antigos vindos da Planilha Google nos selos deste
              envio, preservando adições/supressões já lançadas em campo.
            </span>
          </label>

          <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={isAdmin && substituirExcelAnterior}
              onChange={(e) => {
                const checked = isAdmin && e.target.checked;
                substituirExcelAnteriorRef.current = checked;
                setSubstituirExcelAnterior(checked);
                if (phase === "done") setPhase("ready");
              }}
              disabled={!isAdmin || phase === "syncing"}
              className="mt-0.5 rounded border-slate-300 text-[#5b21b6] focus:ring-[#5b21b6]"
            />
            <span>
              Substituir também itens de <strong>Excel enviados anteriormente</strong> para estes
              mesmos selos (grava e valida os novos antes de remover os antigos).
            </span>
          </label>
          {!isAdmin && (
            <p className="text-[11px] text-amber-800 font-medium">
              Substituição/exclusão de registros anteriores exige perfil de administrador no Supabase.
            </p>
          )}
        </div>

        {(phase === "parsing" || phase === "verifying" || phase === "syncing") && (
          <div className="rounded-xl border border-violet-200 bg-violet-50/70 p-3.5 space-y-2">
            <div className="flex items-center justify-between gap-2 text-xs font-bold text-[#5b21b6]">
              <span>{progressText || "Processando..."}</span>
              <span className="font-mono-tabular">{progressPct}%</span>
            </div>
            <div className="h-2 w-full rounded-full bg-violet-200 overflow-hidden">
              <div
                className="h-full bg-[#5b21b6] transition-all duration-200"
                style={{ width: `${progressPct}%` }}
              />
            </div>
          </div>
        )}

        {verifyWarning && (
          <div className="rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-900">
            {verifyWarning}
          </div>
        )}

        {syncError && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-900 font-medium">
            {syncError}
          </div>
        )}

        {phase !== "parsing" &&
          phase !== "verifying" &&
          phase !== "syncing" &&
          (syncResult ||
            createdChecklistSelosCount > 0 ||
            (cpfSyncResult && cpfSyncResult.remoteSavedCount > 0)) && (
          <div className="rounded-2xl border border-emerald-300 bg-emerald-50/85 p-4 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-start gap-3">
              <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
              <div className="text-xs text-emerald-950 space-y-1">
                <p className="font-bold text-sm">
                  Passo 1 concluído no Supabase!
                </p>
                <p>
                  {syncResult && (
                    <>
                      <strong>{syncResult.insertedCount.toLocaleString("pt-BR")}</strong> serviços novos gravados ·{" "}
                    </>
                  )}
                  {cpfSyncResult && (
                    <>
                      <strong>{cpfSyncResult.withCpfCount.toLocaleString("pt-BR")}</strong> morador(es) com CPF salvo(s) ·{" "}
                    </>
                  )}
                  {createdChecklistSelosCount > 0 ? (
                    <>
                      <strong>{createdChecklistSelosCount}</strong> selo(s) novo(s) incluído(s) na página inicial do Checklist.
                    </>
                  ) : (
                    <span>Checklist inicial preservado (sem selos extras em andamento).</span>
                  )}
                </p>
              </div>
            </div>
            {onGoToPdfUpload && (
              <button
                type="button"
                onClick={onGoToPdfUpload}
                className="min-h-[40px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold inline-flex items-center gap-1.5 shrink-0 shadow-xs"
              >
                <span>Passo 2: Enviar OS (PDFs)</span>
                <ArrowRight className="w-4 h-4" />
              </button>
            )}
          </div>
        )}

        {cpfSyncResult && (cpfSyncResult.missingTable || cpfSyncResult.warning) && (
          <div className="rounded-2xl border border-amber-300 bg-amber-50/90 text-amber-950 p-4 flex items-start gap-3">
            <UserCheck className="w-5 h-5 shrink-0 mt-0.5" />
            <div className="text-xs space-y-2 flex-1">
              <p className="font-bold text-sm">
                Moradores &amp; CPF:{" "}
                {cpfSyncResult.remoteSavedCount > 0
                  ? `${cpfSyncResult.remoteSavedCount} registro(s) no Supabase (${cpfSyncResult.withCpfCount} com CPF)`
                  : `${cpfSyncResult.localSavedCount} registro(s) salvos localmente (${cpfSyncResult.withCpfCount} com CPF)`}
              </p>
              {cpfSyncResult.warning && <p>{cpfSyncResult.warning}</p>}
              {cpfSyncResult.missingTable && (
                <div className="space-y-2 pt-1">
                  <button
                    type="button"
                    onClick={() => void handleCopyMoradoresCpfSql()}
                    className="min-h-[34px] px-3 rounded-lg bg-amber-800 hover:bg-amber-900 text-white text-xs font-bold inline-flex items-center gap-1.5"
                  >
                    {copiedCpfSql ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                    <span>{copiedCpfSql ? "SQL copiado!" : "Copiar SQL da tabela moradores_cpf"}</span>
                  </button>
                </div>
              )}
            </div>
          </div>
        )}
      </section>

      {/* 3. Resultado da leitura, prevenção de duplicidade, exportação .xlsx e envio */}
      {filesProcessed > 0 && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="text-sm font-bold text-slate-900">
                Pré-verificação e Padronização (serviços selos)
              </h2>
              <p className="text-xs text-slate-500">
                {verifiedOnline
                  ? "Duplicidade conferida diretamente contra os registros ativos do Supabase e cache local."
                  : "Duplicidade conferida contra os registros locais do aplicativo."}
              </p>
            </div>

            {parseErrors.length > 0 && (
              <button
                type="button"
                onClick={() => setShowErrorsList((v) => !v)}
                className="text-xs font-bold text-amber-800 bg-amber-50 border border-amber-200 rounded-lg px-2.5 py-1"
              >
                {parseErrors.length}{" "}
                {parseErrors.length === 1 ? "arquivo ignorado" : "arquivos ignorados"}
              </button>
            )}
          </div>

          {showErrorsList && parseErrors.length > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50/70 p-3 max-h-40 overflow-y-auto text-xs text-amber-950 space-y-1">
              {parseErrors.map((err, idx) => (
                <div key={`${err.fileName}-${idx}`}>
                  <strong>{err.fileName}:</strong> {err.message}
                </div>
              ))}
            </div>
          )}

          {/* KPIs do lote */}
          <div className="grid grid-cols-2 lg:grid-cols-5 gap-2.5">
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2.5">
              <span className="text-[11px] font-semibold text-slate-500 block">
                Arquivos processados
              </span>
              <span className="text-base font-extrabold text-slate-900 font-mono-tabular">
                {filesWithRows.toLocaleString("pt-BR")} / {filesProcessed.toLocaleString("pt-BR")}
              </span>
            </div>

            <div className="rounded-xl border border-emerald-200 bg-emerald-50/80 px-3 py-2.5">
              <span className="text-[11px] font-semibold text-emerald-700 block">
                Novos para enviar
              </span>
              <span className="text-base font-extrabold text-emerald-900 font-mono-tabular">
                {novosRows.length.toLocaleString("pt-BR")}
              </span>
            </div>

            <div className="rounded-xl border border-amber-200 bg-amber-50/80 px-3 py-2.5">
              <span className="text-[11px] font-semibold text-amber-800 block">
                Já ativos / duplicados
              </span>
              <span className="text-base font-extrabold text-amber-950 font-mono-tabular">
                {totalDuplicados.toLocaleString("pt-BR")}
              </span>
            </div>

            <div className="rounded-xl border border-sky-200 bg-sky-50/80 px-3 py-2.5">
              <span className="text-[11px] font-semibold text-sky-800 block">
                Moradores &amp; CPF
              </span>
              <span className="text-base font-extrabold text-sky-950 font-mono-tabular">
                {moradoresWithCpfCount.toLocaleString("pt-BR")} /{" "}
                {moradoresCpfItems.length.toLocaleString("pt-BR")}
              </span>
            </div>

            <div className="rounded-xl border border-violet-200 bg-violet-50/70 px-3 py-2.5 col-span-2 lg:col-span-1">
              <span className="text-[11px] font-semibold text-[#5b21b6] block">
                Valor final novos (Col W)
              </span>
              <span className="text-base font-extrabold text-slate-900 font-mono-tabular">
                {formatCurrencyBRL(totalValorNovos)}
              </span>
            </div>
          </div>

          {/* Resumo do modo de substituição selecionado no Passo 1 */}
          <div className="rounded-xl border border-violet-200 bg-violet-50/70 px-3.5 py-2.5 text-xs text-slate-800 flex flex-wrap items-center justify-between gap-2">
            <span>
              <strong>Modo selecionado acima:</strong>{" "}
              {isAdmin && substituirExcelAnterior
                ? "Substituir Excel anterior e Planilha Google nos selos deste lote"
                : isAdmin && priorizarExcel
                  ? "Somente novos + substituir Planilha Google antiga"
                  : "Enviar somente serviços novos (sem substituir anteriores)"}
            </span>
          </div>

          {versionConflicts.length > 0 && (
            <div className="rounded-xl border border-rose-300 bg-rose-50 px-3.5 py-3 text-xs text-rose-950 space-y-2">
              <div className="flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0 mt-0.5" />
                <div>
                  <p className="font-bold text-rose-900">
                    Trava de versão ativada: {versionConflicts.length}{" "}
                    {versionConflicts.length === 1
                      ? "planilha com versão/cópia duplicada foi bloqueada"
                      : "planilhas com versão/cópia duplicada foram bloqueadas"}
                  </p>
                  <p className="text-[11px] text-rose-800 mt-0.5">
                    Apenas uma versão por arquivo/CPF pode entrar no sistema para evitar soma dobrada.
                  </p>
                </div>
              </div>
              <ul className="space-y-1 pl-6 list-disc text-[11px] text-rose-900">
                {versionConflicts.slice(0, 12).map((conflict, idx) => (
                  <li key={`${conflict.scope}-${conflict.keptFile}-${idx}`}>
                    <span className="font-semibold">
                      {conflict.scope === "lote" ? "Mesmo lote" : "Já ativa no banco"}:
                    </span>{" "}
                    mantida <span className="font-mono">{conflict.keptFile}</span> · bloqueada(s){" "}
                    <span className="font-mono">{conflict.blockedFiles.join(", ")}</span> (
                    {conflict.blockedRowCount.toLocaleString("pt-BR")} linha(s)).
                  </li>
                ))}
                {versionConflicts.length > 12 && (
                  <li className="font-semibold">
                    ... e mais {versionConflicts.length - 12} conflito(s) de versão bloqueado(s).
                  </li>
                )}
              </ul>
            </div>
          )}

          {totalDuplicados > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-950 flex items-start gap-2">
              <ShieldCheck className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <span>
                <strong>Prevenção de duplicidade ativa:</strong> {dupBancoRows.length.toLocaleString("pt-BR")}{" "}
                {dupBancoRows.length === 1 ? "item já existe" : "itens já existem"} no Supabase/aplicativo
                {dupLoteRows.length > 0
                  ? ` e ${dupLoteRows.length.toLocaleString("pt-BR")} estavam repetidos dentro deste lote`
                  : ""}
                . Eles serão ignorados automaticamente no envio.
              </span>
            </div>
          )}

          {/* Barra de ações: Baixar Excel convertido + Sincronizar no Supabase */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-1 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                disabled={allRows.length === 0 || exportingXlsx || (exportOnlyNew && novosRows.length === 0)}
                onClick={() => void handleDownloadConvertedXlsx()}
                className="min-h-[44px] px-4 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-60 text-slate-800 text-xs font-bold flex items-center gap-2"
              >
                <Download className="w-4 h-4 text-[#5b21b6]" />
                <span>
                  {exportingXlsx
                    ? "Gerando Excel..."
                    : "Baixar Excel convertido (.xlsx com T–X e fórmulas)"}
                </span>
              </button>

              <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={exportOnlyNew}
                  onChange={(e) => setExportOnlyNew(e.target.checked)}
                  className="rounded border-slate-300 text-[#5b21b6] focus:ring-[#5b21b6]"
                />
                <span>Exportar somente novos</span>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              {moradoresCpfItems.length > 0 && (
                <button
                  type="button"
                  disabled={cpfSyncBusy || phase === "syncing"}
                  onClick={() => void handleSyncMoradoresCpfOnly()}
                  className="min-h-[46px] px-4 py-2.5 rounded-xl border border-sky-300 bg-sky-50 hover:bg-sky-100 disabled:opacity-60 text-sky-950 text-xs font-bold flex items-center gap-2"
                >
                  <UserCheck className="w-4 h-4 text-sky-700" />
                  <span>
                    {cpfSyncBusy
                      ? "Salvando CPFs..."
                      : `Salvar Moradores & CPF (${moradoresCpfItems.length.toLocaleString("pt-BR")})`}
                  </span>
                </button>
              )}

              <button
                type="button"
                disabled={
                  novosRows.length === 0 ||
                  !isOnline ||
                  !supabase ||
                  phase === "syncing" ||
                  phase === "done"
                }
                onClick={() => void handleSyncToSupabase()}
                className="min-h-[46px] px-5 py-2.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs sm:text-sm font-bold flex items-center gap-2 shadow-sm"
              >
                <Database className="w-4 h-4" />
                <span>
                  {phase === "syncing"
                    ? "Sincronizando..."
                    : phase === "done"
                      ? "Sincronizado no Supabase"
                      : isAdmin && substituirExcelAnterior
                        ? `Substituir e sincronizar ${novosRows.length.toLocaleString("pt-BR")} no Supabase`
                        : `Sincronizar ${novosRows.length.toLocaleString("pt-BR")} novos no Supabase`}
                </span>
              </button>
            </div>
          </div>

          {/* Filtros e pré-visualização paginada (25 itens/página) */}
          {allRows.length > 0 && (
            <div className="space-y-3 pt-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="inline-flex rounded-xl bg-slate-100 p-1 gap-1">
                  <button
                    type="button"
                    onClick={() => {
                      setPreviewFilter("novos");
                      setPreviewPage(1);
                    }}
                    className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-colors ${
                      previewFilter === "novos"
                        ? "bg-white text-emerald-800 shadow-xs"
                        : "text-slate-600 hover:text-slate-900"
                    }`}
                  >
                    Novos ({novosRows.length.toLocaleString("pt-BR")})
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setPreviewFilter("duplicados");
                      setPreviewPage(1);
                    }}
                    className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-colors ${
                      previewFilter === "duplicados"
                        ? "bg-white text-amber-800 shadow-xs"
                        : "text-slate-600 hover:text-slate-900"
                    }`}
                  >
                    Duplicados ({totalDuplicados.toLocaleString("pt-BR")})
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setPreviewFilter("todos");
                      setPreviewPage(1);
                    }}
                    className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-colors ${
                      previewFilter === "todos"
                        ? "bg-white text-slate-900 shadow-xs"
                        : "text-slate-600 hover:text-slate-900"
                    }`}
                  >
                    Todos ({allRows.length.toLocaleString("pt-BR")})
                  </button>
                </div>

                {filteredPreviewRows.length > PREVIEW_PAGE_SIZE && (
                  <div className="flex items-center gap-2 text-xs text-slate-600">
                    <button
                      type="button"
                      disabled={safePage <= 1}
                      onClick={() => setPreviewPage((p) => Math.max(1, p - 1))}
                      className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-50 disabled:opacity-40"
                    >
                      <ChevronLeft className="w-4 h-4" />
                    </button>
                    <span className="font-mono-tabular font-semibold">
                      Página {safePage} de {totalPreviewPages}
                    </span>
                    <button
                      type="button"
                      disabled={safePage >= totalPreviewPages}
                      onClick={() => setPreviewPage((p) => Math.min(totalPreviewPages, p + 1))}
                      className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-50 disabled:opacity-40"
                    >
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>
                )}
              </div>

              <div className="overflow-auto max-h-[70vh] app-scrollbar rounded-xl border border-slate-200">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="sticky top-0 z-10">
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                      <th className="px-3 py-2">Selo / Laudo</th>
                      <th className="px-3 py-2">Localização / Pol.</th>
                      <th className="px-3 py-2">Serviço (Col O)</th>
                      <th className="px-3 py-2 text-right">Qtd (Q)</th>
                      <th className="px-3 py-2 text-right">Preço unit. (R)</th>
                      <th className="px-3 py-2 text-right">Saldo (V)</th>
                      <th className="px-3 py-2 text-right">Valor final (W)</th>
                      <th className="px-3 py-2">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {pagedPreviewRows.map((row, idx) => (
                      <tr key={`${row.sourceFile}-${row.sourceRow}-${idx}`} className="hover:bg-slate-50/70">
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          <div className="font-bold text-slate-900">
                            {row.seloConcatenado || "—"}
                          </div>
                          <div className="text-[11px] text-slate-500">
                            {row.laudo ? `Laudo ${row.laudo}` : row.sourceFile}
                          </div>
                        </td>
                        <td className="px-3 py-2 align-top">
                          <div className="font-semibold text-slate-800">
                            {row.localizacaoTratada || "—"}
                          </div>
                          <div className="text-[11px] text-slate-500">
                            {row.poligonalTratada ? `Pol. ${row.poligonalTratada}` : ""}
                            {row.titular ? ` · ${row.titular}` : ""}
                          </div>
                        </td>
                        <td className="px-3 py-2 align-top max-w-xs">
                          <div className="text-[10px] font-bold text-[#5b21b6] uppercase">
                            {row.tipoServico}
                          </div>
                          <div className="text-slate-800 line-clamp-2">{row.servico}</div>
                        </td>
                        <td className="px-3 py-2 align-top text-right font-mono-tabular whitespace-nowrap">
                          {formatNumberBR(row.quantidade, 3)} {row.unidadeMedida}
                        </td>
                        <td className="px-3 py-2 align-top text-right font-mono-tabular font-semibold text-indigo-800 whitespace-nowrap">
                          {row.precoUnitario > 0
                            ? formatCurrencyBRL(row.precoUnitario)
                            : "—"}
                        </td>
                        <td className="px-3 py-2 align-top text-right font-mono-tabular whitespace-nowrap">
                          {formatNumberBR(row.saldo, 3)}
                        </td>
                        <td className="px-3 py-2 align-top text-right font-mono-tabular font-bold text-slate-900 whitespace-nowrap">
                          {formatCurrencyBRL(row.valorFinal)}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          {row.duplicateStatus === "novo" ? (
                            <span className="inline-flex px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 font-bold text-[11px]">
                              Novo
                            </span>
                          ) : row.duplicateStatus === "duplicado_banco" ? (
                            <span className="inline-flex px-2 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-800 font-bold text-[11px]">
                              Já ativo
                            </span>
                          ) : (
                            <span className="inline-flex px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 text-slate-600 font-bold text-[11px]">
                              Repetido lote
                            </span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </section>
      )}
        </>
      )}
    </div>
  );
};
