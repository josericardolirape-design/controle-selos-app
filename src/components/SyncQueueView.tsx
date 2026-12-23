import React, { Suspense, lazy, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  ChevronDown,
  Clock,
  CloudOff,
  Copy,
  Database,
  FileSpreadsheet,
  FileText,
  GitMerge,
  History,
  Layers,
  LogOut,
  Map as MapIcon,
  RefreshCw,
  RotateCcw,
  ShieldCheck,
  Trash2,
  UploadCloud,
  Wifi,
} from "lucide-react";
import { useIsDesktop } from "../hooks/useIsDesktop";
import { getSupabaseClient, isSupabaseConfigured } from "../lib/supabaseClient";
import {
  DEFAULT_GAS_URL,
  getStoredResponsavelLog,
  isValidGasUrl,
} from "../services/checklistClient";
import {
  restoreFieldSealOps,
  scanRecoverableFieldSealOps,
  type FieldRecoveryRestoreSummary,
  type FieldRecoveryScanResult,
  type RecoverableSealDiff,
} from "../services/fieldRecovery";
import {
  importFromGoogleSheetsBackup,
  pushSupabaseAuthorityToGoogleSheets,
  type SheetsMigrationProgress,
  type SheetsMigrationSummary,
} from "../services/sheetsImporter";
import { MORADORES_CPF_SCHEMA_SQL } from "../services/moradoresCpfSync";
import {
  runSystemUpdateHealthCheck,
  type SystemUpdateHealthSnapshot,
} from "../services/systemUpdateMonitor";
import {
  executeServicosDeduplication,
  loadAndAuditDuplicates,
  type DedupExecutionResult,
  type FullDedupAuditResult,
} from "../services/servicosDedup";
import {
  cleanupAutoSeededChecklistConflict,
  scanAutoSeededChecklistConflict,
  type AutoSeededConflictScanResult,
  type ConflictCleanupSummary,
} from "../services/checklistConflictRecovery";
import type { ReconcileSupabaseResponse } from "../services/checklistClient";
import type {
  AreaItem,
  PoligonalItem,
  RegionMapsMap,
  SeloItem,
  SyncOutboxItem,
  SyncStatusState,
  UserProfile,
} from "../types/checklist";
import { PWAInstallButton } from "./PWAInstallButton";
import { AppsScriptHelperCard } from "./sync/AppsScriptHelperCard";
import { ActionClockBanner } from "./ActionClockBanner";

const ExcelBatchImportTab = lazy(() =>
  import("./servicos/ExcelBatchImportTab").then((m) => ({
    default: m.ExcelBatchImportTab,
  })),
);

const BulkPrevistosManagerTab = lazy(() =>
  import("./sync/BulkPrevistosManagerTab").then((m) => ({
    default: m.BulkPrevistosManagerTab,
  })),
);

const SealUnificationTab = lazy(() =>
  import("./sync/SealUnificationTab").then((m) => ({
    default: m.SealUnificationTab,
  })),
);

const PdfBatchUploadTab = lazy(() =>
  import("./sync/PdfBatchUploadTab").then((m) => ({
    default: m.PdfBatchUploadTab,
  })),
);

const RegionMapManagerTab = lazy(() =>
  import("./sync/RegionMapManagerTab").then((m) => ({
    default: m.RegionMapManagerTab,
  })),
);

export type SyncSubTabId =
  | "fila"
  | "previstos"
  | "importar_excel"
  | "upload_pdfs"
  | "padronizar_selos"
  | "mapa_regiao";

interface SyncQueueViewProps {
  outbox: SyncOutboxItem[];
  syncStatus: SyncStatusState;
  userProfile: UserProfile | null;
  gasBackupUrl: string;
  areas?: AreaItem[];
  poligonaisDetalhadas?: PoligonalItem[];
  poligonaisPorArea?: Record<string, string[]>;
  selosReferencia?: SeloItem[];
  regionMaps?: RegionMapsMap;
  initialSubTab?: SyncSubTabId | null;
  initialRegionMapTarget?: { localizacao: string; poligonal: string; nonce?: number } | null;
  initialOpenAppsScriptNonce?: number | null;
  onSyncNow: () => Promise<void>;
  onRemoveItem: (clientOpId: string) => Promise<void>;
  onOpenConflictModal: () => void;
  onUpdateGasBackupUrl: (nextUrl: string) => void;
  onAppsScriptValidated?: (parserVersion: number) => void;
  onCreateCadastro?: (payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => Promise<void>;
  onMigrationComplete: (forceFullServicosPull?: boolean) => Promise<void>;
  onBusyChange?: (label: string | null) => void;
  onSignOut: () => Promise<void>;
}

export const SyncQueueView: React.FC<SyncQueueViewProps> = ({
  outbox,
  syncStatus,
  userProfile,
  gasBackupUrl,
  areas = [],
  poligonaisDetalhadas = [],
  poligonaisPorArea = {},
  selosReferencia = [],
  regionMaps = {},
  initialSubTab = null,
  initialRegionMapTarget = null,
  initialOpenAppsScriptNonce = null,
  onSyncNow,
  onRemoveItem,
  onOpenConflictModal,
  onUpdateGasBackupUrl,
  onAppsScriptValidated,
  onCreateCadastro,
  onMigrationComplete,
  onBusyChange,
  onSignOut,
}) => {
  const isDesktop = useIsDesktop();
  const [syncSubTab, setSyncSubTab] = useState<SyncSubTabId>(initialSubTab || "fila");
  const [detectedAppsScriptVersion, setDetectedAppsScriptVersion] = useState<string | null>(null);
  const [migrating, setMigrating] = useState(false);
  const [migrationProgress, setMigrationProgress] = useState<SheetsMigrationProgress | null>(null);
  const [migrationSummary, setMigrationSummary] = useState<SheetsMigrationSummary | null>(null);
  const [migrationError, setMigrationError] = useState<string | null>(null);
  const [pushingToSheets, setPushingToSheets] = useState(false);
  const [pushSheetsProgress, setPushSheetsProgress] = useState<string | null>(null);
  const [pushSheetsSummary, setPushSheetsSummary] = useState<ReconcileSupabaseResponse | null>(null);
  const [pushSheetsError, setPushSheetsError] = useState<string | null>(null);
  const [scanningRecovery, setScanningRecovery] = useState(false);
  const [restoringRecovery, setRestoringRecovery] = useState(false);
  const [recoveryResult, setRecoveryResult] = useState<FieldRecoveryScanResult | null>(null);
  const [recoveryError, setRecoveryError] = useState<string | null>(null);
  const [recoveryRestoreSummary, setRecoveryRestoreSummary] =
    useState<FieldRecoveryRestoreSummary | null>(null);
  const [healthLoading, setHealthLoading] = useState(false);
  const [healthSnapshot, setHealthSnapshot] = useState<SystemUpdateHealthSnapshot | null>(null);
  const [copiedHealthSql, setCopiedHealthSql] = useState(false);
  const [showMonitorDetails, setShowMonitorDetails] = useState(false);
  const [showSheetsSection, setShowSheetsSection] = useState(Boolean(initialOpenAppsScriptNonce));
  const [showRecoverySection, setShowRecoverySection] = useState(false);
  const [showMaintenanceTools, setShowMaintenanceTools] = useState(false);
  const [showIntegrationTools, setShowIntegrationTools] = useState(false);
  const [showChecklistTools, setShowChecklistTools] = useState(false);
  const [dedupScanning, setDedupScanning] = useState(false);
  const [dedupExecuting, setDedupExecuting] = useState(false);
  const [dedupProgress, setDedupProgress] = useState<string | null>(null);
  const [dedupAudit, setDedupAudit] = useState<FullDedupAuditResult | null>(null);
  const [dedupExecResult, setDedupExecResult] = useState<DedupExecutionResult | null>(null);
  const [dedupError, setDedupError] = useState<string | null>(null);
  const [dedupConfirming, setDedupConfirming] = useState(false);
  const [showDedupSql, setShowDedupSql] = useState(false);
  const [copiedDedupSql, setCopiedDedupSql] = useState(false);
  const conflictRecoveryRef = useRef<HTMLElement | null>(null);
  const fieldRecoveryRef = useRef<HTMLElement | null>(null);
  const [conflictScan, setConflictScan] = useState<AutoSeededConflictScanResult | null>(null);
  const [conflictScanning, setConflictScanning] = useState(false);
  const [conflictCleaning, setConflictCleaning] = useState(false);
  const [conflictProgress, setConflictProgress] = useState<string | null>(null);
  const [conflictCleanupSummary, setConflictCleanupSummary] =
    useState<ConflictCleanupSummary | null>(null);
  const [conflictError, setConflictError] = useState<string | null>(null);
  const [conflictConfirming, setConflictConfirming] = useState(false);

  useEffect(() => {
    if (initialSubTab) {
      setSyncSubTab(initialSubTab);
    }
  }, [initialSubTab, initialRegionMapTarget?.nonce]);

  useEffect(() => {
    if (initialOpenAppsScriptNonce) {
      setSyncSubTab("fila");
      setShowSheetsSection(true);
      setShowMaintenanceTools(true);
      setShowIntegrationTools(true);
    }
  }, [initialOpenAppsScriptNonce]);

  const supabaseReady = isSupabaseConfigured();
  const isAdmin = !supabaseReady || userProfile?.role === "administrador";
  const conflictItems = outbox.filter((o) => o.status === "conflito");
  const pendingOrErrorItems = outbox.filter((o) => o.status !== "conflito");

  const activeAction = useMemo<{ label: string; detail?: string | null } | null>(() => {
    if (syncStatus.syncing) {
      return { label: "Sincronizando fila com Supabase..." };
    }
    if (dedupExecuting) {
      return { label: "Removendo duplicados com segurança...", detail: dedupProgress };
    }
    if (dedupScanning) {
      return { label: "Auditando duplicados no banco...", detail: dedupProgress };
    }
    if (conflictCleaning) {
      return { label: "Limpando selos selecionados...", detail: conflictProgress };
    }
    if (conflictScanning) {
      return { label: "Analisando selos auto-criados...", detail: conflictProgress };
    }
    if (restoringRecovery) {
      return { label: "Restaurando registros de campo..." };
    }
    if (scanningRecovery) {
      return { label: "Verificando histórico de campo..." };
    }
    if (pushingToSheets) {
      return {
        label: "Atualizando backup no Google Sheets...",
        detail: pushSheetsProgress,
      };
    }
    if (migrating) {
      return {
        label: migrationProgress?.stage || "Lendo backup Google Sheets...",
        detail: migrationProgress?.detail || null,
      };
    }
    if (healthLoading) {
      return { label: "Verificando saúde do Supabase e Vercel..." };
    }
    return null;
  }, [
    syncStatus.syncing,
    dedupExecuting,
    dedupProgress,
    dedupScanning,
    conflictCleaning,
    conflictProgress,
    conflictScanning,
    restoringRecovery,
    scanningRecovery,
    pushingToSheets,
    pushSheetsProgress,
    migrating,
    migrationProgress,
    healthLoading,
  ]);

  useEffect(() => {
    onBusyChange?.(activeAction?.label || null);
  }, [activeAction?.label, onBusyChange]);

  useEffect(() => {
    return () => {
      onBusyChange?.(null);
    };
  }, [onBusyChange]);

  useEffect(() => {
    if (
      (!isDesktop || !isAdmin) &&
      (syncSubTab === "importar_excel" ||
        syncSubTab === "previstos" ||
        syncSubTab === "upload_pdfs" ||
        syncSubTab === "padronizar_selos")
    ) {
      setSyncSubTab("fila");
    }
  }, [isDesktop, isAdmin, syncSubTab]);

  const handleRunHealthCheck = async () => {
    setHealthLoading(true);
    try {
      const supabase = syncStatus.online ? getSupabaseClient() : null;
      const snap = await runSystemUpdateHealthCheck(supabase);
      setHealthSnapshot(snap);
    } finally {
      setHealthLoading(false);
    }
  };

  useEffect(() => {
    if (syncSubTab !== "fila") return;
    void handleRunHealthCheck();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [syncSubTab, syncStatus.online]);

  const handleApplyVercelUpdate = async () => {
    try {
      if ("serviceWorker" in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(
          regs.map(async (r) => {
            await r.update().catch(() => {});
            r.waiting?.postMessage({ type: "SKIP_WAITING" });
          }),
        );
      }
      if ("caches" in window) {
        const names = await caches.keys();
        await Promise.all(names.map((n) => caches.delete(n)));
      }
    } finally {
      window.location.reload();
    }
  };

  const handleCopyHealthSql = async () => {
    try {
      await navigator.clipboard.writeText(MORADORES_CPF_SCHEMA_SQL);
      setCopiedHealthSql(true);
      window.setTimeout(() => setCopiedHealthSql(false), 3000);
    } catch {
      setCopiedHealthSql(false);
    }
  };

  const handleAuditDuplicates = async () => {
    setDedupError(null);
    setDedupExecResult(null);
    setDedupConfirming(false);
    setDedupScanning(true);
    setDedupProgress("Iniciando auditoria na base...");
    try {
      const supabase = syncStatus.online ? getSupabaseClient() : null;
      const result = await loadAndAuditDuplicates({
        supabase,
        onProgress: setDedupProgress,
      });
      setDedupAudit(result);
    } catch (err) {
      setDedupError(
        err instanceof Error ? err.message : "Erro ao auditar registros duplicados.",
      );
    } finally {
      setDedupScanning(false);
      setDedupProgress(null);
    }
  };

  const handleExecuteDeduplication = async () => {
    if (!dedupAudit) return;
    setDedupError(null);
    setDedupConfirming(false);
    setDedupExecuting(true);
    setDedupProgress("Iniciando remoção segura dos duplicados...");
    try {
      const supabase = syncStatus.online ? getSupabaseClient() : null;
      if (dedupAudit.source === "supabase" && (!supabase || !syncStatus.online)) {
        throw new Error("Conecte-se à internet para remover os duplicados do Supabase.");
      }
      const exec = await executeServicosDeduplication({
        supabase,
        plan: dedupAudit.servicosPlan,
        onProgress: setDedupProgress,
      });
      setDedupExecResult(exec);
      const changed = exec.deletedCount > 0 || exec.updatedSurvivorsCount > 0;
      if (changed || exec.errors.length === 0) {
        setDedupAudit(null);
      }
      if (changed) {
        setDedupProgress("Recarregando base limpa do Supabase para o dispositivo...");
        await onMigrationComplete(true);
      }
      if (changed && exec.errors.length === 0) {
        setDedupProgress("Conferindo base limpa recarregada no dispositivo...");
        const refreshedLocal = await loadAndAuditDuplicates({
          supabase: null,
          onProgress: setDedupProgress,
        });
        setDedupAudit(
          dedupAudit.source === "supabase"
            ? { ...refreshedLocal, source: "supabase" }
            : refreshedLocal,
        );
      } else {
        const refreshed = await loadAndAuditDuplicates({
          supabase,
          onProgress: setDedupProgress,
        });
        setDedupAudit(refreshed);
      }
    } catch (err) {
      setDedupError(
        err instanceof Error ? err.message : "Erro ao executar limpeza de duplicados.",
      );
    } finally {
      setDedupExecuting(false);
      setDedupProgress(null);
    }
  };

  const handleCopyDedupSql = async () => {
    if (!dedupAudit) return;
    try {
      await navigator.clipboard.writeText(dedupAudit.servicosPlan.sqlPreview);
      setCopiedDedupSql(true);
      window.setTimeout(() => setCopiedDedupSql(false), 3000);
    } catch {
      setCopiedDedupSql(false);
    }
  };

  const handlePushSupabaseToGoogleSheets = async () => {
    setPushSheetsError(null);
    setPushSheetsSummary(null);

    const supabase = getSupabaseClient();
    if (!supabase) {
      setPushSheetsError("Configure VITE_SUPABASE_URL e VITE_SUPABASE_ANON_KEY para conciliar com o Supabase.");
      return;
    }

    const url = (gasBackupUrl || DEFAULT_GAS_URL).trim();
    if (!isValidGasUrl(url)) {
      setPushSheetsError("Informe uma URL válida do Google Apps Script terminando em /exec no painel Apps Script abaixo.");
      return;
    }

    if (!syncStatus.online) {
      setPushSheetsError("Conecte-se à internet para corrigir a Planilha Google pelo Supabase.");
      return;
    }

    onUpdateGasBackupUrl(url);
    setPushingToSheets(true);
    setPushSheetsProgress("Iniciando conciliação Supabase -> Planilha Google...");
    try {
      const result = await pushSupabaseAuthorityToGoogleSheets({
        supabase,
        gasUrl: url,
        onProgress: setPushSheetsProgress,
      });
      setPushSheetsSummary(result);
      await onMigrationComplete();
    } catch (err) {
      setPushSheetsError(
        err instanceof Error ? err.message : "Erro ao atualizar a Planilha Google pelo Supabase.",
      );
    } finally {
      setPushingToSheets(false);
      setPushSheetsProgress(null);
    }
  };

  const runGoogleSheetsImport = async (skipServicosSelos: boolean) => {
    setMigrationError(null);
    setMigrationSummary(null);

    const supabase = getSupabaseClient();
    if (!supabase) {
      setMigrationError("Configure VITE_SUPABASE_URL e VITE_SUPABASE_ANON_KEY para importar para o PostgreSQL.");
      return;
    }

    const url = (gasBackupUrl || DEFAULT_GAS_URL).trim();
    if (!isValidGasUrl(url)) {
      setMigrationError("Informe uma URL válida do Google Apps Script terminando em /exec no painel Apps Script abaixo.");
      return;
    }

    if (!syncStatus.online) {
      setMigrationError("Conecte-se à internet para ler o Google Sheets e gravar no Supabase.");
      return;
    }

    onUpdateGasBackupUrl(url);
    setMigrating(true);
    try {
      const summary = await importFromGoogleSheetsBackup({
        supabase,
        gasUrl: url,
        skipServicosSelos,
        onProgress: setMigrationProgress,
      });
      setMigrationSummary(summary);
      await onMigrationComplete();
    } catch (err) {
      setMigrationError(
        err instanceof Error ? err.message : "Erro ao importar dados da planilha de backup.",
      );
    } finally {
      setMigrating(false);
      setMigrationProgress(null);
    }
  };

  const handleScanFieldRecovery = async () => {
    setRecoveryError(null);
    setRecoveryRestoreSummary(null);

    const supabase = getSupabaseClient();
    if (!supabase) {
      setRecoveryError("Conecte o Supabase para consultar o histórico de operações.");
      return;
    }
    if (!syncStatus.online) {
      setRecoveryError("Conecte-se à internet para consultar o histórico no Supabase.");
      return;
    }

    setScanningRecovery(true);
    try {
      const scan = await scanRecoverableFieldSealOps(supabase);
      setRecoveryResult(scan);
    } catch (err) {
      setRecoveryError(
        err instanceof Error ? err.message : "Erro ao consultar histórico de campo.",
      );
    } finally {
      setScanningRecovery(false);
    }
  };

  const handleToggleRecoveryDiff = (key: string) => {
    setRecoveryResult((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        diffs: prev.diffs.map((d: RecoverableSealDiff) =>
          d.key === key ? { ...d, selected: !d.selected } : d,
        ),
      };
    });
  };

  const handleSelectAllRecoveryDiffs = (selected: boolean) => {
    setRecoveryResult((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        diffs: prev.diffs.map((d) => ({ ...d, selected })),
      };
    });
  };

  const handleRestoreFieldRecovery = async () => {
    if (!recoveryResult) return;
    const supabase = getSupabaseClient();
    if (!supabase) {
      setRecoveryError("Conecte o Supabase para restaurar os selos.");
      return;
    }
    if (!syncStatus.online) {
      setRecoveryError("Conecte-se à internet para restaurar no Supabase.");
      return;
    }

    setRecoveryError(null);
    setRestoringRecovery(true);
    try {
      const summary = await restoreFieldSealOps(supabase, recoveryResult.diffs);
      setRecoveryRestoreSummary(summary);
      await onMigrationComplete();
      const rescanned = await scanRecoverableFieldSealOps(supabase);
      setRecoveryResult(rescanned);
    } catch (err) {
      setRecoveryError(
        err instanceof Error ? err.message : "Erro ao restaurar alterações no Supabase.",
      );
    } finally {
      setRestoringRecovery(false);
    }
  };

  const formatIsoBrShort = (iso: string): string => {
    const m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}/${m[2]}/${m[1]}` : iso;
  };

  const handleScanConflictRecovery = async (explicitTargetDates?: string[]) => {
    setConflictError(null);
    setConflictCleanupSummary(null);
    setConflictConfirming(false);
    setConflictScanning(true);
    setConflictProgress("Analisando selos, áreas, histórico de campo e CPFs...");
    try {
      const supabase = syncStatus.online ? getSupabaseClient() : null;
      const result = await scanAutoSeededChecklistConflict({
        supabase,
        targetDates: explicitTargetDates,
      });
      setConflictScan(result);
    } catch (err) {
      setConflictError(
        err instanceof Error
          ? err.message
          : "Erro ao analisar selos gerados pelo Excel.",
      );
    } finally {
      setConflictScanning(false);
      setConflictProgress(null);
    }
  };

  const handleToggleConflictTargetDate = (dateIso: string) => {
    if (!conflictScan) return;
    const current = conflictScan.selectedTargetDates;
    const next = current.includes(dateIso)
      ? current.filter((d) => d !== dateIso)
      : [...current, dateIso];
    if (next.length === 0) return;
    void handleScanConflictRecovery(next);
  };

  const handleToggleConflictGroup = (key: string) => {
    setConflictScan((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        groups: prev.groups.map((g) =>
          g.key === key ? { ...g, selected: !g.selected } : g,
        ),
      };
    });
  };

  const handleSelectAllConflictGroups = (selected: boolean) => {
    setConflictScan((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        groups: prev.groups.map((g) => ({ ...g, selected })),
      };
    });
  };

  const handleCleanupConflictRecovery = async () => {
    if (!conflictScan) return;
    const supabase = syncStatus.online ? getSupabaseClient() : null;
    if (conflictScan.source === "supabase" && (!supabase || !syncStatus.online)) {
      setConflictError(
        "Conecte-se à internet para limpar os registros do Supabase e atualizar o Resumo.",
      );
      return;
    }

    setConflictError(null);
    setConflictConfirming(false);
    setConflictCleaning(true);
    setConflictProgress("Iniciando limpeza segura e preservação de CPFs...");
    try {
      const summary = await cleanupAutoSeededChecklistConflict({
        supabase,
        scan: conflictScan,
        onProgress: setConflictProgress,
      });
      setConflictCleanupSummary(summary);
      setConflictProgress("Atualizando base do aplicativo e Resumo...");
      await onMigrationComplete(true);
      const rescanned = await scanAutoSeededChecklistConflict({
        supabase,
        targetDates: conflictScan.selectedTargetDates,
      });
      setConflictScan(rescanned);
    } catch (err) {
      setConflictError(
        err instanceof Error
          ? err.message
          : "Erro ao limpar selos indevidos do Checklist.",
      );
    } finally {
      setConflictCleaning(false);
      setConflictProgress(null);
    }
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="space-y-1">
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Central de Sincronização
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            {isAdmin && isDesktop
              ? "Importe planilhas, confira os PDFs e envie somente depois de revisar. Selos existentes mantêm suas datas."
              : "Sincronização offline-first e fila de envio do dispositivo."}
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <PWAInstallButton />
          {userProfile && (
            <button
              type="button"
              onClick={() => void onSignOut()}
              className="min-h-[40px] px-3.5 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold flex items-center gap-1.5"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>Sair</span>
            </button>
          )}
        </div>
      </div>

      {/* Navegação em fluxo limpo (Desktop Admin) */}
      {isAdmin && isDesktop && (
        <div className="space-y-2.5">
          <div className="grid grid-cols-3 gap-1.5 p-1 rounded-2xl bg-slate-200/70">
            <button
              type="button"
              onClick={() => setSyncSubTab("fila")}
              className={`min-h-[40px] px-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-1.5 transition-colors ${
                syncSubTab === "fila"
                  ? "bg-white text-slate-900 shadow-sm"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <RefreshCw className="w-4 h-4 text-[#176b4d] shrink-0" />
              <span className="truncate">Fila &amp; Saúde</span>
              {pendingOrErrorItems.length > 0 && (
                <span className="font-mono-tabular text-[11px] px-1.5 py-0.5 rounded-md bg-amber-100 text-amber-800">
                  {pendingOrErrorItems.length}
                </span>
              )}
            </button>

            <button
              type="button"
              onClick={() => setSyncSubTab("importar_excel")}
              className={`min-h-[40px] px-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-1.5 transition-colors ${
                syncSubTab === "importar_excel"
                  ? "bg-white text-[#5b21b6] shadow-sm"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <FileSpreadsheet className="w-4 h-4 text-[#5b21b6] shrink-0" />
              <span className="truncate">1. Planilhas Excel</span>
            </button>

            <button
              type="button"
              onClick={() => setSyncSubTab("upload_pdfs")}
              className={`min-h-[40px] px-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-1.5 transition-colors ${
                syncSubTab === "upload_pdfs"
                  ? "bg-white text-red-700 shadow-sm"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <FileText className="w-4 h-4 text-red-600 shrink-0" />
              <span className="truncate">2. Enviar OS (PDFs)</span>
            </button>
          </div>

          <details
            open={
              syncSubTab === "previstos" ||
              syncSubTab === "padronizar_selos" ||
              syncSubTab === "mapa_regiao"
            }
            className="rounded-2xl border border-slate-200 bg-white p-1.5"
          >
            <summary className="cursor-pointer px-3 py-2 text-xs font-bold text-slate-600">
              Ferramentas administrativas
            </summary>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-1.5 pt-1">
            <button
              type="button"
              onClick={() => setSyncSubTab("previstos")}
              className={`min-h-[40px] px-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-1.5 transition-colors ${
                syncSubTab === "previstos"
                  ? "bg-white text-blue-800 shadow-sm"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <Layers className="w-4 h-4 text-blue-700 shrink-0" />
              <span className="truncate">Qtd. Prevista</span>
            </button>

            <button
              type="button"
              onClick={() => setSyncSubTab("padronizar_selos")}
              className={`min-h-[40px] px-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-1.5 transition-colors ${
                syncSubTab === "padronizar_selos"
                  ? "bg-white text-[#176b4d] shadow-sm"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <GitMerge className="w-4 h-4 text-[#176b4d] shrink-0" />
              <span className="truncate">Padronizar Selos</span>
            </button>

            <button
              type="button"
              onClick={() => setSyncSubTab("mapa_regiao")}
              className={`min-h-[40px] px-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-1.5 transition-colors ${
                syncSubTab === "mapa_regiao"
                  ? "bg-white text-[#176b4d] shadow-sm"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <MapIcon className="w-4 h-4 text-[#176b4d] shrink-0" />
              <span className="truncate">Mapa da Região</span>
            </button>
            </div>
          </details>
        </div>
      )}

      {isAdmin && isDesktop && syncSubTab === "previstos" ? (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando editor de quantidades previstas em bloco...
            </div>
          }
        >
          <BulkPrevistosManagerTab
            areas={areas}
            poligonaisDetalhadas={poligonaisDetalhadas}
            poligonaisPorArea={poligonaisPorArea}
            selosReferencia={selosReferencia}
            isOnline={syncStatus.online}
            onCreateCadastro={
              onCreateCadastro ||
              (async () => {
                throw new Error("Cadastro direto indisponível nesta sessão.");
              })
            }
            onRefreshData={onMigrationComplete}
          />
        </Suspense>
      ) : isAdmin && isDesktop && syncSubTab === "importar_excel" ? (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando importador Excel (Administrador)...
            </div>
          }
        >
          <ExcelBatchImportTab
            responsavel={userProfile?.nome || getStoredResponsavelLog() || "Administrador"}
            isOnline={syncStatus.online}
            isAdmin={isAdmin}
            selosReferencia={selosReferencia}
            areas={areas}
            poligonaisPorArea={poligonaisPorArea}
            onBatchSyncComplete={onMigrationComplete}
            onGoToPdfUpload={() => setSyncSubTab("upload_pdfs")}
            onGoToConflictRecovery={() => {
              setSyncSubTab("fila");
              setShowMaintenanceTools(true);
              setShowChecklistTools(true);
              window.setTimeout(() => {
                conflictRecoveryRef.current?.scrollIntoView({
                  behavior: "smooth",
                  block: "start",
                });
              }, 80);
            }}
          />
        </Suspense>
      ) : isAdmin && isDesktop && syncSubTab === "upload_pdfs" ? (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando importador em lote de laudos PDF...
            </div>
          }
        >
          <PdfBatchUploadTab
            gasUrl={gasBackupUrl || DEFAULT_GAS_URL}
            areas={areas}
            selosReferencia={selosReferencia}
            isOnline={syncStatus.online}
            onRefreshData={onMigrationComplete}
          />
        </Suspense>
      ) : isAdmin && isDesktop && syncSubTab === "padronizar_selos" ? (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando auditoria de selos equivalentes...
            </div>
          }
        >
          <SealUnificationTab
            selosReferencia={selosReferencia}
            isOnline={syncStatus.online}
            onRefreshData={onMigrationComplete}
          />
        </Suspense>
      ) : isAdmin && isDesktop && syncSubTab === "mapa_regiao" ? (
        <Suspense
          fallback={
            <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
              Carregando gerenciador de Mapa da Região...
            </div>
          }
        >
          <RegionMapManagerTab
            gasUrl={gasBackupUrl || DEFAULT_GAS_URL}
            areas={areas}
            poligonaisDetalhadas={poligonaisDetalhadas}
            poligonaisPorArea={poligonaisPorArea}
            selosReferencia={selosReferencia}
            regionMaps={regionMaps}
            isOnline={syncStatus.online}
            initialTarget={initialRegionMapTarget}
            onRefreshData={onMigrationComplete}
          />
        </Suspense>
      ) : (
        <>
      <ActionClockBanner
        active={Boolean(activeAction)}
        label={activeAction?.label || ""}
        detail={activeAction?.detail}
      />
      {/* Resumo de Status + Conta */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div className="bg-white rounded-2xl border border-slate-200 p-4 space-y-1">
          <div className="flex items-center justify-between text-xs text-slate-500">
            <span>Conectividade</span>
            {syncStatus.online ? (
              <Wifi className="w-4 h-4 text-[#176b4d]" />
            ) : (
              <CloudOff className="w-4 h-4 text-amber-600" />
            )}
          </div>
          <div className="text-base font-bold text-slate-900">
            {syncStatus.online ? "Online" : "Offline (Modo local ativo)"}
          </div>
          <div className="text-xs text-slate-500 font-mono-tabular">
            {syncStatus.lastSyncedAt
              ? `Última sync: ${new Date(syncStatus.lastSyncedAt).toLocaleString("pt-BR")}`
              : "Aguardando primeira sincronização"}
          </div>
        </div>

        <div className="bg-white rounded-2xl border border-slate-200 p-4 space-y-1">
          <div className="flex items-center justify-between text-xs text-slate-500">
            <span>Fila persistente (Outbox)</span>
            <Database className="w-4 h-4 text-slate-400" />
          </div>
          <div className="text-base font-bold text-slate-900 font-mono-tabular">
            {syncStatus.pendingCount} pendente(s) · {syncStatus.errorCount} erro(s)
          </div>
          <div className="text-xs text-amber-700 font-semibold font-mono-tabular">
            {syncStatus.conflictCount} conflito(s) aguardando decisão
          </div>
        </div>

        <div className="bg-white rounded-2xl border border-slate-200 p-4 space-y-1">
          <div className="flex items-center justify-between text-xs text-slate-500">
            <span>Sessão e Permissão (RLS)</span>
            <ShieldCheck className="w-4 h-4 text-[#176b4d]" />
          </div>
          <div className="text-base font-bold text-slate-900 truncate">
            {userProfile ? userProfile.nome : "Modo Local (Sem login)"}
          </div>
          <div className="text-xs text-slate-500 truncate">
            {userProfile
              ? `${userProfile.email} · ${
                  userProfile.role === "administrador" ? "Administrador" : "Operador de campo"
                }`
              : "Defina VITE_SUPABASE_URL e VITE_SUPABASE_ANON_KEY para RLS"}
          </div>
        </div>
      </div>

      {/* Recuperação de Checklist & Limpeza do Conflito do Excel (Administrador) */}
      {isAdmin && (
        <details
          open={showMaintenanceTools}
          onToggle={(event) => setShowMaintenanceTools(event.currentTarget.open)}
          className="rounded-2xl border border-slate-200 bg-white"
        >
          <summary className="cursor-pointer list-none px-4 py-3.5 flex flex-wrap items-center justify-between gap-2">
            <span className="text-sm font-bold text-slate-800">Manutenção avançada</span>
            <span className="text-xs text-slate-500">Saúde do sistema, limpeza de duplicados e diagnósticos legados</span>
            {healthSnapshot && (
              <span
                className={`px-2 py-0.5 rounded-md text-[11px] font-bold ${
                  healthSnapshot.vercel.status === "desatualizado" ||
                  healthSnapshot.supabase.pendingActions.length > 0 ||
                  healthSnapshot.supabase.errorMessage
                    ? "bg-amber-100 text-amber-900"
                    : "bg-emerald-100 text-emerald-900"
                }`}
              >
                {healthSnapshot.vercel.status === "desatualizado" ||
                healthSnapshot.supabase.pendingActions.length > 0 ||
                healthSnapshot.supabase.errorMessage
                  ? "Verificação necessária"
                  : "Sem pendências"}
              </span>
            )}
            <ChevronDown
              className={`w-4 h-4 text-slate-500 transition-transform ${
                showMaintenanceTools ? "rotate-180" : ""
              }`}
            />
          </summary>
          <div className="space-y-3 p-3 sm:p-4 pt-0">
        {/* Recuperação legada do Checklist (selos antigos auto-criados antes da trava) */}
        <details
          open={showChecklistTools}
          onToggle={(event) => setShowChecklistTools(event.currentTarget.open)}
          className="rounded-2xl border border-slate-200 bg-white"
        >
          <summary className="cursor-pointer px-4 py-3.5 text-sm font-bold text-slate-800">
            Ferramentas legadas do Checklist
            <span className="ml-2 text-xs font-normal text-slate-500">
              Apenas para desfazer importações antigas ou restaurar histórico de campo
            </span>
          </summary>
          <div className="space-y-3 p-3 sm:p-4 pt-0">
            <p className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-600">
              A criação automática de selos pelo Excel já está bloqueada e a conferência de valores/vínculos agora é centralizada em{" "}
              <strong>Resumo → Teto Orçamentário → Auditoria única CPF</strong>. Use as opções abaixo apenas para limpar selos antigos ou recuperar alterações de campo.
            </p>
            <section
              ref={conflictRecoveryRef}
              className="bg-white rounded-2xl border border-amber-300 p-4 sm:p-5 space-y-3"
            >
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div className="space-y-1 min-w-0">
              <h2 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2 flex-wrap">
                <RotateCcw className="w-4 h-4 text-amber-700 shrink-0" />
                <span>Recuperar Checklist e Limpar Selos do Excel</span>
                {conflictScan && (
                  <span
                    className={`px-2 py-0.5 rounded text-[11px] font-bold ${
                      conflictScan.totalCandidates > 0
                        ? "bg-amber-100 text-amber-900"
                        : "bg-emerald-100 text-emerald-900"
                    }`}
                  >
                    {conflictScan.totalCandidates > 0
                      ? `${conflictScan.totalCandidates.toLocaleString("pt-BR")} selo(s) auto-criado(s)`
                      : "Nenhum selo pendente de limpeza"}
                  </span>
                )}
              </h2>
              <p className="text-xs text-slate-600 max-w-3xl">
                A análise aponta candidatos para conferência, não comprova que sejam indevidos. Confira a lista antes de qualquer limpeza. Finalizações e registros de campo devem ser preservados; uma seleção com PDF terá a limpeza bloqueada.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                disabled={conflictScanning || conflictCleaning}
                onClick={() => void handleScanConflictRecovery()}
                className="min-h-[38px] px-3.5 rounded-xl bg-amber-800 hover:bg-amber-900 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${conflictScanning ? "animate-spin" : ""}`} />
                <span>
                  {conflictScanning ? "Analisando..." : "Analisar selos auto-criados agora"}
                </span>
              </button>
              <button
                type="button"
                disabled={scanningRecovery || restoringRecovery || !supabaseReady || !syncStatus.online}
                onClick={() => {
                  setShowMaintenanceTools(true);
                  setShowIntegrationTools(true);
                  setShowRecoverySection(true);
                  void handleScanFieldRecovery();
                  window.setTimeout(() => {
                    fieldRecoveryRef.current?.scrollIntoView({
                      behavior: "smooth",
                      block: "start",
                    });
                  }, 80);
                }}
                className="min-h-[38px] px-3 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-700 text-xs font-semibold inline-flex items-center gap-1.5"
              >
                <History className="w-3.5 h-3.5 text-blue-700" />
                <span>Verificar histórico de campo</span>
              </button>
            </div>
          </div>

          {conflictProgress && (
            <div className="rounded-xl bg-amber-50 border border-amber-200 px-3.5 py-2.5 text-xs text-amber-950 flex items-center gap-2">
              <RefreshCw className="w-4 h-4 animate-spin text-amber-800 shrink-0" />
              <span>{conflictProgress}</span>
            </div>
          )}

          {conflictError && (
            <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800">
              {conflictError}
            </div>
          )}

          {conflictCleanupSummary && (
            <div
              className={`rounded-xl border p-3.5 space-y-1 text-xs ${
                conflictCleanupSummary.errors.length > 0
                  ? "bg-amber-50 border-amber-200 text-amber-950"
                  : "bg-emerald-50 border-emerald-200 text-emerald-950"
              }`}
            >
              <div className="font-bold">
                Limpeza concluída: {conflictCleanupSummary.softDeletedSelosCount.toLocaleString("pt-BR")} selo(s) indevido(s) removido(s),{" "}
                {conflictCleanupSummary.deletedAreasCount} área(s) &quot;Sem construtora&quot; e{" "}
                {conflictCleanupSummary.deletedPoligonaisCount} poligonal(is) vazia(s) removida(s).
              </div>
              <div className="text-[11px] font-mono-tabular">
                CPFs preservados ({conflictCleanupSummary.relinkedMoradoresCount} revinculado(s) à área oficial, {conflictCleanupSummary.unlinkedMoradoresCount} mantido(s) no catálogo) · Serviços preservados ({conflictCleanupSummary.relinkedServicosCount} revinculado(s), {conflictCleanupSummary.unlinkedServicosCount} desvinculado(s) do selo).
              </div>
              {conflictCleanupSummary.errors.length > 0 && (
                <ul className="list-disc pl-4 text-red-800 space-y-0.5 pt-1">
                  {conflictCleanupSummary.errors.slice(0, 5).map((errMsg, idx) => (
                    <li key={idx}>{errMsg}</li>
                  ))}
                </ul>
              )}
            </div>
          )}

          {conflictScan && (
            <div className="space-y-3 pt-1">
              {conflictScan.detectedBulkDateStats.length > 0 && (
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <span className="font-semibold text-slate-700">Datas com lotes em massa:</span>
                  {conflictScan.detectedBulkDateStats.map((stat) => {
                    const active = conflictScan.selectedTargetDates.includes(stat.date);
                    return (
                      <button
                        key={stat.date}
                        type="button"
                        disabled={conflictScanning || conflictCleaning}
                        onClick={() => handleToggleConflictTargetDate(stat.date)}
                        className={`min-h-[30px] px-2.5 rounded-lg border text-xs font-mono-tabular font-semibold transition-colors ${
                          active
                            ? "border-amber-700 bg-amber-100 text-amber-950"
                            : "border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100"
                        }`}
                      >
                        {formatIsoBrShort(stat.date)} ({stat.count})
                      </button>
                    );
                  })}
                </div>
              )}

              {(() => {
                const selectedSelosCount = conflictScan.groups
                  .filter((g) => g.selected)
                  .reduce((sum, g) => sum + g.candidateSelos.length, 0);
                const estimatedAfter = Math.max(
                  0,
                  conflictScan.totalEmAndamentoBefore - selectedSelosCount,
                );
                return (
                  <>
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs font-mono-tabular">
                      <div className="rounded-xl border border-amber-200 bg-amber-50/70 p-2.5">
                        <div className="text-[11px] text-amber-900 font-sans">Selos Excel detectados</div>
                        <div className="text-sm font-bold text-amber-950">
                          {conflictScan.totalCandidates.toLocaleString("pt-BR")}
                        </div>
                      </div>
                      <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5">
                        <div className="text-[11px] text-slate-500 font-sans">Áreas &quot;Sem construtora&quot;</div>
                        <div className="text-sm font-bold text-slate-900">
                          {conflictScan.semConstrutoraAreasCount}
                        </div>
                      </div>
                      <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5">
                        <div className="text-[11px] text-slate-500 font-sans">Em andamento (antes → depois)</div>
                        <div className="text-sm font-bold text-slate-900">
                          {conflictScan.totalEmAndamentoBefore.toLocaleString("pt-BR")} →{" "}
                          {estimatedAfter.toLocaleString("pt-BR")}
                        </div>
                      </div>
                      <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-2.5">
                        <div className="text-[11px] text-emerald-900 font-sans">Protegidos (campo / PDF / legado)</div>
                        <div className="text-sm font-bold text-[#176b4d]">
                          {(
                            conflictScan.totalActiveSelos - conflictScan.totalCandidates
                          ).toLocaleString("pt-BR")}
                        </div>
                      </div>
                    </div>

                    {conflictScan.groups.length > 0 && (
                      <div className="space-y-2.5">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2 text-xs">
                            <button
                              type="button"
                              onClick={() => handleSelectAllConflictGroups(true)}
                              className="font-semibold text-amber-900 hover:underline"
                            >
                              Selecionar todos ({conflictScan.groups.length})
                            </button>
                            <span className="text-slate-300">|</span>
                            <button
                              type="button"
                              onClick={() => handleSelectAllConflictGroups(false)}
                              className="font-semibold text-slate-600 hover:underline"
                            >
                              Desmarcar todos
                            </button>
                          </div>

                          {!conflictConfirming ? (
                            <button
                              type="button"
                              disabled={
                                conflictCleaning ||
                                conflictScanning ||
                                selectedSelosCount === 0 ||
                                (conflictScan.source === "supabase" && !syncStatus.online)
                              }
                              onClick={() => setConflictConfirming(true)}
                              className="min-h-[40px] px-4 rounded-xl bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              <span>
                                Limpar {selectedSelosCount.toLocaleString("pt-BR")} selo(s) selecionado(s) e restaurar Resumo
                              </span>
                            </button>
                          ) : (
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="text-xs font-semibold text-red-800">
                                Confirmar remoção de {selectedSelosCount.toLocaleString("pt-BR")} selo(s)?
                              </span>
                              <button
                                type="button"
                                disabled={conflictCleaning}
                                onClick={() => setConflictConfirming(false)}
                                className="min-h-[36px] px-3 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-700"
                              >
                                Cancelar
                              </button>
                              <button
                                type="button"
                                disabled={conflictCleaning}
                                onClick={() => void handleCleanupConflictRecovery()}
                                className="min-h-[36px] px-4 rounded-xl bg-red-700 hover:bg-red-800 text-white text-xs font-bold inline-flex items-center gap-1.5"
                              >
                                <Check className="w-3.5 h-3.5" />
                                <span>{conflictCleaning ? "Limpando..." : "Sim, restaurar agora"}</span>
                              </button>
                            </div>
                          )}
                        </div>

                        <div className="rounded-xl border border-slate-200 overflow-hidden">
                          <div className="divide-y divide-slate-100 max-h-72 overflow-y-auto text-xs">
                            {conflictScan.groups.map((g) => (
                              <label
                                key={g.key}
                                className="px-3.5 py-2.5 flex items-start gap-3 hover:bg-slate-50/70 cursor-pointer"
                              >
                                <input
                                  type="checkbox"
                                  checked={g.selected}
                                  onChange={() => handleToggleConflictGroup(g.key)}
                                  className="mt-0.5 h-4 w-4 rounded border-slate-300 text-amber-700 focus:ring-amber-700"
                                />
                                <div className="min-w-0 flex-1 space-y-1">
                                  <div className="flex flex-wrap items-center justify-between gap-2">
                                    <div className="font-bold text-slate-900">
                                      {g.localizacao}{" "}
                                      <span className="font-normal text-slate-500">
                                        · {g.construtora}
                                      </span>
                                    </div>
                                    <div className="font-mono-tabular font-bold text-red-700 shrink-0">
                                      -{g.candidateSelos.length} selo(s)
                                    </div>
                                  </div>
                                  <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                                    {g.isSemConstrutora && (
                                      <span className="px-1.5 py-0.5 rounded bg-red-50 border border-red-200 text-red-800 font-semibold">
                                        {g.canonicalAreaMatch
                                          ? `Sem construtora · Duplicata de "${g.canonicalAreaMatch}"`
                                          : "Sem construtora (nova área do Excel)"}
                                      </span>
                                    )}
                                    {!g.isSemConstrutora && g.hasPoligonalOverlapWithOfficial && (
                                      <span className="px-1.5 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-900 font-semibold">
                                        Duplicado de Poligonal
                                      </span>
                                    )}
                                    <span className="text-slate-500 font-mono-tabular">
                                      Pol.: {g.poligonais.join(", ") || "1"} · Início:{" "}
                                      {g.dataInicioDates.map(formatIsoBrShort).join(", ")} · Base oficial mantida: {g.existingOfficialCount} selo(s)
                                    </span>
                                  </div>
                                </div>
                              </label>
                            ))}
                          </div>
                        </div>
                      </div>
                    )}
                  </>
                );
              })()}
            </div>
          )}
            </section>
          </div>
        </details>

      {/* Monitor compacto: Atualizações Vercel + Saúde do Supabase */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="space-y-1">
            <h2 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2 flex-wrap">
              <ShieldCheck className="w-4 h-4 text-[#176b4d] shrink-0" />
              <span>Monitor de Atualizações (Vercel + Supabase)</span>
              {healthSnapshot && (
                <span
                  className={`px-2 py-0.5 rounded text-[11px] font-bold ${
                    healthSnapshot.vercel.status === "desatualizado" ||
                    healthSnapshot.supabase.pendingActions.length > 0 ||
                    healthSnapshot.supabase.errorMessage
                      ? "bg-amber-100 text-amber-900"
                      : "bg-emerald-100 text-emerald-900"
                  }`}
                >
                  {healthSnapshot.vercel.status === "desatualizado"
                    ? "Nova versão no Vercel"
                    : healthSnapshot.supabase.pendingActions.length > 0
                      ? "Ação pendente no Supabase"
                      : "Tudo atualizado"}
                </span>
              )}
            </h2>
            {healthSnapshot && (
              <p className="text-xs text-slate-500 font-mono-tabular">
                {healthSnapshot.supabase.selosWithPdfCount}/{healthSnapshot.supabase.selosCount} selos c/ PDF ·{" "}
                {healthSnapshot.supabase.moradoresWithCpfCount} moradores c/ CPF ·{" "}
                {healthSnapshot.supabase.moradoresWithPdfTitleCount} OS catalogadas
              </p>
            )}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setShowMonitorDetails((v) => !v)}
              className="min-h-[36px] px-3 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
            >
              {showMonitorDetails ? "Ocultar detalhes" : "Ver detalhes"}
            </button>
            <button
              type="button"
              disabled={healthLoading}
              onClick={() => void handleRunHealthCheck()}
              className="min-h-[36px] px-3.5 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 disabled:opacity-50 text-xs font-bold text-slate-700 inline-flex items-center gap-1.5"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${healthLoading ? "animate-spin" : ""}`} />
              <span>{healthLoading ? "Verificando..." : "Verificar"}</span>
            </button>
          </div>
        </div>

        {healthSnapshot &&
          (showMonitorDetails ||
            healthSnapshot.vercel.status === "desatualizado" ||
            healthSnapshot.supabase.pendingActions.length > 0 ||
            Boolean(healthSnapshot.supabase.errorMessage)) && (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-3 text-xs">
            {/* Cartão Vercel / Build */}
            <div
              className={`rounded-xl border p-3.5 space-y-2 ${
                healthSnapshot.vercel.status === "desatualizado"
                  ? "border-amber-300 bg-amber-50/80"
                  : healthSnapshot.vercel.status === "erro_verificacao"
                    ? "border-slate-200 bg-slate-50"
                    : "border-emerald-200 bg-emerald-50/60"
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold text-slate-900">Frontend / Vercel (PWA)</span>
                <span
                  className={`px-2 py-0.5 rounded text-[11px] font-bold ${
                    healthSnapshot.vercel.status === "desatualizado"
                      ? "bg-amber-200 text-amber-950"
                      : healthSnapshot.vercel.status === "erro_verificacao"
                        ? "bg-slate-200 text-slate-700"
                        : "bg-emerald-200 text-emerald-950"
                  }`}
                >
                  {healthSnapshot.vercel.status === "desatualizado"
                    ? "Nova versão disponível!"
                    : healthSnapshot.vercel.status === "erro_verificacao"
                      ? "Não verificado"
                      : "Atualizado"}
                </span>
              </div>
              <div className="text-[11px] text-slate-700 space-y-0.5 font-mono-tabular">
                <div>
                  Build em uso:{" "}
                  <strong>
                    {healthSnapshot.vercel.currentBuiltAt
                      ? new Date(healthSnapshot.vercel.currentBuiltAt).toLocaleString("pt-BR")
                      : "—"}
                  </strong>
                  {healthSnapshot.vercel.currentCommitSha
                    ? ` (${healthSnapshot.vercel.currentCommitSha})`
                    : ""}
                </div>
                {healthSnapshot.vercel.remoteBuiltAt && (
                  <div>
                    Build no servidor:{" "}
                    <strong>
                      {new Date(healthSnapshot.vercel.remoteBuiltAt).toLocaleString("pt-BR")}
                    </strong>
                    {healthSnapshot.vercel.remoteCommitSha
                      ? ` (${healthSnapshot.vercel.remoteCommitSha})`
                      : ""}
                  </div>
                )}
              </div>
              <p className="text-[11px] text-slate-600">
                Para conferir a conexão GitHub ↔ Vercel: acesse{" "}
                <strong>Vercel Dashboard &gt; Projeto &gt; Settings &gt; Git</strong> (deve mostrar o repositório e branch <code>main</code> conectados com Auto-Deploy).
              </p>
              {healthSnapshot.vercel.status === "desatualizado" && (
                <button
                  type="button"
                  onClick={() => void handleApplyVercelUpdate()}
                  className="min-h-[34px] px-3 rounded-lg bg-amber-800 hover:bg-amber-900 text-white text-xs font-bold inline-flex items-center gap-1.5"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  <span>Aplicar nova versão do Vercel agora</span>
                </button>
              )}
            </div>

            {/* Cartão Supabase */}
            <div
              className={`rounded-xl border p-3.5 space-y-2 ${
                healthSnapshot.supabase.pendingActions.length > 0 ||
                healthSnapshot.supabase.errorMessage
                  ? "border-amber-300 bg-amber-50/80"
                  : "border-emerald-200 bg-emerald-50/60"
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold text-slate-900">Banco Supabase (Schema &amp; Dados)</span>
                <span
                  className={`px-2 py-0.5 rounded text-[11px] font-bold ${
                    healthSnapshot.supabase.pendingActions.length > 0 ||
                    healthSnapshot.supabase.errorMessage
                      ? "bg-amber-200 text-amber-950"
                      : "bg-emerald-200 text-emerald-950"
                  }`}
                >
                  {healthSnapshot.supabase.pendingActions.length > 0 ||
                  healthSnapshot.supabase.errorMessage
                    ? "Ação pendente"
                    : "Esquema em dia"}
                </span>
              </div>
              <div className="grid grid-cols-2 gap-1.5 text-[11px] text-slate-700 font-mono-tabular">
                <div>
                  selos.laudo_pdf_url:{" "}
                  <strong>{healthSnapshot.supabase.hasLaudoPdfUrlColumn ? "OK" : "Falta"}</strong>
                </div>
                <div>
                  moradores_cpf:{" "}
                  <strong>{healthSnapshot.supabase.hasMoradoresCpfTable ? "OK" : "Falta"}</strong>
                </div>
                <div>
                  pdf_titulo / pdf_url:{" "}
                  <strong>
                    {healthSnapshot.supabase.hasMoradoresPdfTitleColumns ? "OK" : "Falta"}
                  </strong>
                </div>
                <div>
                  Selos c/ PDF:{" "}
                  <strong>
                    {healthSnapshot.supabase.selosWithPdfCount}/{healthSnapshot.supabase.selosCount}
                  </strong>
                </div>
                <div>
                  Moradores c/ CPF:{" "}
                  <strong>{healthSnapshot.supabase.moradoresWithCpfCount}</strong>
                </div>
                <div>
                  PDFs catalogados:{" "}
                  <strong>{healthSnapshot.supabase.moradoresWithPdfTitleCount}</strong>
                </div>
              </div>
              {healthSnapshot.supabase.lastMoradorUpdatedAt && (
                <div className="text-[11px] text-slate-600 font-mono-tabular">
                  Última gravação moradores_cpf:{" "}
                  {new Date(healthSnapshot.supabase.lastMoradorUpdatedAt).toLocaleString("pt-BR")}
                </div>
              )}
              {healthSnapshot.supabase.pendingActions.length > 0 && (
                <div className="space-y-2 pt-1">
                  <ul className="list-disc pl-4 text-[11px] text-amber-950 space-y-0.5">
                    {healthSnapshot.supabase.pendingActions.map((act, i) => (
                      <li key={i}>{act}</li>
                    ))}
                  </ul>
                  <button
                    type="button"
                    onClick={() => void handleCopyHealthSql()}
                    className="min-h-[34px] px-3 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold inline-flex items-center gap-1.5"
                  >
                    {copiedHealthSql ? (
                      <Check className="w-3.5 h-3.5" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" />
                    )}
                    <span>
                      {copiedHealthSql
                        ? "SQL completo copiado!"
                        : "Copiar SQL completo (Supabase)"}
                    </span>
                  </button>
                </div>
              )}
            </div>
          </div>
        )}
      </section>

      {/* Auditoria e Limpeza Automática de Duplicados (Administrador) */}
      {isAdmin && (
        <details className="rounded-2xl border border-slate-200 bg-white">
          <summary className="cursor-pointer px-4 py-3.5 text-sm font-bold text-slate-800">
            Auditoria e limpeza de duplicados
            <span className="ml-2 text-xs font-normal text-slate-500">
              Ferramenta administrativa opcional
            </span>
          </summary>
          <section className="bg-white rounded-2xl p-4 sm:p-5 pt-0 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="space-y-1 min-w-0">
              <h2 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2 flex-wrap">
                <Database className="w-4 h-4 text-[#176b4d] shrink-0" />
                <span>Auditoria e Limpeza de Duplicados</span>
                {dedupAudit && (
                  <span
                    className={`px-2 py-0.5 rounded text-[11px] font-bold ${
                      dedupAudit.servicosPlan.duplicateRowsToDelete > 0 ||
                      dedupAudit.servicosPlan.reviewRequiredRowsCount > 0 ||
                      dedupAudit.sealAudit.duplicateGroups.length > 0
                        ? "bg-amber-100 text-amber-900"
                        : "bg-emerald-100 text-emerald-900"
                    }`}
                  >
                    {dedupAudit.servicosPlan.duplicateRowsToDelete > 0
                      ? `${dedupAudit.servicosPlan.duplicateRowsToDelete.toLocaleString("pt-BR")} duplicado(s)`
                      : dedupAudit.servicosPlan.reviewRequiredRowsCount > 0
                        ? `${dedupAudit.servicosPlan.reviewRequiredRowsCount.toLocaleString("pt-BR")} p/ revisão`
                        : dedupAudit.sealAudit.duplicateGroups.length > 0
                          ? `${dedupAudit.sealAudit.duplicateGroups.length.toLocaleString("pt-BR")} selo(s) repetido(s)`
                          : "Base limpa (0 duplicados)"}
                  </span>
                )}
              </h2>
              <p className="text-xs text-slate-500">
                Detecta linhas repetidas entre origens e reenvios. Registros com medições em ambos os candidatos ficam preservados para revisão; a limpeza não os apaga automaticamente.
              </p>
              <p className="text-[11px] font-medium text-violet-900 bg-violet-50 border border-violet-200 rounded-lg px-2.5 py-1.5">
                Para evitar conflito: execute primeiro a <strong>Auditoria única CPF</strong> (em Resumo → Teto Orçamentário) para remover versões duplicadas de Excel ((1), _v2, Col. W zerada) e corrigir vínculos de PDF/CPF. Use esta ferramenta apenas depois, se ainda sobrar linha repetida.
              </p>
            </div>

            <button
              type="button"
              disabled={dedupScanning || dedupExecuting}
              onClick={() => void handleAuditDuplicates()}
              className="min-h-[38px] px-3.5 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5 shrink-0"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${dedupScanning ? "animate-spin" : ""}`} />
              <span>{dedupScanning ? "Auditando..." : "Auditar duplicados agora"}</span>
            </button>
          </div>

          {dedupProgress && (
            <ActionClockBanner
              active={Boolean(dedupScanning || dedupExecuting)}
              label={dedupProgress}
            />
          )}

          {dedupError && (
            <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800">
              {dedupError}
            </div>
          )}

          {dedupExecResult && (
            <div
              className={`rounded-xl border p-3.5 space-y-1 text-xs ${
                dedupExecResult.errors.length > 0
                  ? "bg-amber-50 border-amber-200 text-amber-950"
                  : "bg-emerald-50 border-emerald-200 text-emerald-950"
              }`}
            >
              <div className="font-bold">
                Limpeza concluída: {dedupExecResult.deletedCount.toLocaleString("pt-BR")} registro(s) duplicado(s) removido(s) e{" "}
                {dedupExecResult.updatedSurvivorsCount.toLocaleString("pt-BR")} item(ns) normalizado(s)/preservado(s).
              </div>
              {dedupExecResult.errors.length > 0 && (
                <ul className="list-disc pl-4 text-red-800 space-y-0.5 pt-1">
                  {dedupExecResult.errors.slice(0, 5).map((errMsg, idx) => (
                    <li key={idx}>{errMsg}</li>
                  ))}
                </ul>
              )}
            </div>
          )}

          {dedupAudit && (
            <div className="space-y-3 pt-1">
              {dedupAudit.warning && (
                <div className="rounded-xl bg-amber-50 border border-amber-200 px-3.5 py-2 text-xs text-amber-900">
                  {dedupAudit.warning}
                </div>
              )}

              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 text-xs font-mono-tabular">
                <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5">
                  <div className="text-[11px] text-slate-500 font-sans">Total analisado</div>
                  <div className="text-sm font-bold text-slate-900">
                    {dedupAudit.servicosPlan.totalScanned.toLocaleString("pt-BR")}
                  </div>
                </div>
                <div className="rounded-xl border border-amber-200 bg-amber-50/70 p-2.5">
                  <div className="text-[11px] text-amber-900 font-sans">Duplicados p/ remover</div>
                  <div className="text-sm font-bold text-amber-950">
                    {dedupAudit.servicosPlan.duplicateRowsToDelete.toLocaleString("pt-BR")}
                  </div>
                </div>
                <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5">
                  <div className="text-[11px] text-slate-500 font-sans">Google Sheets × Excel / Reenvios</div>
                  <div className="text-sm font-bold text-slate-900">
                    {dedupAudit.servicosPlan.googleVsExcelCount.toLocaleString("pt-BR")} /{" "}
                    {dedupAudit.servicosPlan.repeatedBatchCount.toLocaleString("pt-BR")}
                  </div>
                </div>
                <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5">
                  <div className="text-[11px] text-slate-500 font-sans">Sobreviventes padronizados</div>
                  <div className="text-sm font-bold text-slate-900">
                    {dedupAudit.servicosPlan.normalizationFixesCount.toLocaleString("pt-BR")}
                  </div>
                </div>
                <div className="rounded-xl border border-amber-200 bg-amber-50/70 p-2.5">
                  <div className="text-[11px] text-amber-900 font-sans">Medições p/ revisão</div>
                  <div className="text-sm font-bold text-amber-950">
                    {dedupAudit.servicosPlan.reviewRequiredRowsCount.toLocaleString("pt-BR")}
                  </div>
                </div>
              </div>

              {dedupAudit.servicosPlan.reviewRequiredRowsCount > 0 && (
                <div className="rounded-xl border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-950">
                  Esses candidatos têm Adição ou Supressão nos dois registros. Eles foram excluídos
                  da remoção automática para evitar sobrescrever medições; confira-os antes de corrigir.
                </div>
              )}

              {dedupAudit.sealAudit.duplicateGroups.length > 0 && (
                <div className="rounded-xl border border-amber-200 bg-amber-50/70 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
                  <span>
                    Encontrados também{" "}
                    <strong>{dedupAudit.sealAudit.duplicateGroups.length}</strong> selo(s) repetido(s) no cadastro da aba Selos.
                  </span>
                  {isDesktop && (
                    <button
                      type="button"
                      onClick={() => setSyncSubTab("padronizar_selos")}
                      className="min-h-[32px] px-3 rounded-lg bg-amber-900 hover:bg-amber-950 text-white text-xs font-bold shrink-0"
                    >
                      Abrir Padronizar Selos
                    </button>
                  )}
                </div>
              )}

              {dedupAudit.servicosPlan.sealSamples.length > 0 && (
                <div className="rounded-xl border border-slate-200 overflow-hidden">
                  <div className="bg-slate-50 px-3.5 py-2 text-[11px] font-bold text-slate-600 flex items-center justify-between">
                    <span>
                      Selos afetados ({dedupAudit.servicosPlan.affectedSealsCount})
                    </span>
                    <span>Mostrando até 15 principais</span>
                  </div>
                  <div className="divide-y divide-slate-100 max-h-60 overflow-y-auto text-xs">
                    {dedupAudit.servicosPlan.sealSamples.slice(0, 15).map((sample) => (
                      <div
                        key={sample.key}
                        className="px-3.5 py-2 flex flex-wrap items-center justify-between gap-2"
                      >
                        <div className="min-w-0">
                          <span className="font-bold text-slate-900">Selo {sample.numeroSelo}</span>{" "}
                          <span className="text-slate-600">
                            · {sample.localizacao} · Pol. {sample.poligonal}
                          </span>
                        </div>
                        <div className="font-mono-tabular text-[11px] shrink-0">
                          <span className="text-[#176b4d] font-bold">mantém {sample.keptCount}</span>
                          {sample.deleteCount > 0 && (
                            <>
                              {" · "}
                              <span className="text-red-700 font-bold">remove {sample.deleteCount}</span>
                            </>
                          )}
                          {sample.reviewCount > 0 && (
                            <>
                              {" · "}
                              <span className="text-amber-800 font-bold">revisar {sample.reviewCount}</span>
                            </>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {(dedupAudit.servicosPlan.duplicateRowsToDelete > 0 ||
                dedupAudit.servicosPlan.normalizationFixesCount > 0) && (
                <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                  {dedupAudit.servicosPlan.survivorPatches.length === 0 ? (
                    <button
                      type="button"
                      onClick={() => setShowDedupSql((v) => !v)}
                      className="min-h-[36px] px-3 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
                    >
                      {showDedupSql ? "Ocultar SQL" : "Ver SQL de limpeza (Supabase)"}
                    </button>
                  ) : (
                    <span className="text-[11px] text-amber-900">
                      SQL manual desativado: este plano precisa atualizar sobreviventes primeiro.
                    </span>
                  )}

                  {!dedupConfirming ? (
                    <button
                      type="button"
                      disabled={
                        dedupExecuting ||
                        dedupScanning ||
                        (dedupAudit.source === "supabase" && !syncStatus.online)
                      }
                      onClick={() => setDedupConfirming(true)}
                      className="min-h-[40px] px-4 rounded-xl bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>
                        Remover duplicados agora (
                        {dedupAudit.servicosPlan.duplicateRowsToDelete.toLocaleString("pt-BR")})
                      </span>
                    </button>
                  ) : (
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-xs font-semibold text-red-800">
                        Confirmar exclusão definitiva de{" "}
                        {dedupAudit.servicosPlan.duplicateRowsToDelete.toLocaleString("pt-BR")} duplicado(s)?
                      </span>
                      <button
                        type="button"
                        disabled={dedupExecuting}
                        onClick={() => setDedupConfirming(false)}
                        className="min-h-[36px] px-3 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-700"
                      >
                        Cancelar
                      </button>
                      <button
                        type="button"
                        disabled={dedupExecuting}
                        onClick={() => void handleExecuteDeduplication()}
                        className="min-h-[36px] px-4 rounded-xl bg-red-700 hover:bg-red-800 text-white text-xs font-bold inline-flex items-center gap-1.5"
                      >
                        <Check className="w-3.5 h-3.5" />
                        <span>{dedupExecuting ? "Limpando..." : "Sim, remover agora"}</span>
                      </button>
                    </div>
                  )}
                </div>
              )}

              {showDedupSql &&
                dedupAudit.servicosPlan.survivorPatches.length === 0 && (
                <div className="rounded-xl border border-slate-200 bg-slate-900 text-slate-100 p-3 space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-semibold text-slate-300">
                      SQL alternativo (caso prefira executar manualmente no SQL Editor do Supabase)
                    </span>
                    <button
                      type="button"
                      onClick={() => void handleCopyDedupSql()}
                      className="min-h-[30px] px-2.5 rounded-lg bg-slate-700 hover:bg-slate-600 text-white text-[11px] font-bold inline-flex items-center gap-1"
                    >
                      {copiedDedupSql ? (
                        <Check className="w-3 h-3" />
                      ) : (
                        <Copy className="w-3 h-3" />
                      )}
                      <span>{copiedDedupSql ? "Copiado!" : "Copiar SQL"}</span>
                    </button>
                  </div>
                  <pre className="text-[11px] font-mono-tabular overflow-x-auto max-h-40 text-emerald-300">
                    {dedupAudit.servicosPlan.sqlPreview}
                  </pre>
                </div>
                )}
            </div>
          )}
          </section>
        </details>
      )}
          </div>
        </details>
      )}

      {syncStatus.sheetsMirrorWarning && (
        <section className="bg-amber-50 border border-amber-200 rounded-2xl p-4 flex items-start gap-2.5 text-xs text-amber-950">
          <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
          <div>
            <p className="font-bold">Aviso do espelho automático no Google Sheets</p>
            <p className="mt-0.5 text-amber-900">{syncStatus.sheetsMirrorWarning}</p>
          </div>
        </section>
      )}

      {/* Alerta de conflitos */}
      {conflictItems.length > 0 && (
        <section className="bg-amber-50 border border-amber-200 rounded-2xl p-4 sm:p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-start gap-2.5">
            <GitMerge className="w-5 h-5 text-amber-800 shrink-0 mt-0.5" />
            <div>
              <h2 className="text-sm font-bold text-amber-950">
                {conflictItems.length}{" "}
                {conflictItems.length === 1
                  ? "conflito de edição simultânea"
                  : "conflitos de edição simultânea"}
              </h2>
              <p className="text-xs text-amber-900">
                Nenhum dado foi sobrescrito silenciosamente. Compare sua alteração com a do servidor e escolha qual manter.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onOpenConflictModal}
            className="min-h-[44px] px-4 rounded-xl bg-amber-900 hover:bg-amber-950 text-white text-xs font-semibold whitespace-nowrap shrink-0"
          >
            Resolver conflitos
          </button>
        </section>
      )}

      {/* Lista de Operações na Fila */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-bold text-slate-900">
              Operações na fila ({outbox.length})
            </h2>
            <p className="text-xs text-slate-500">
              Sincroniza automaticamente ao abrir, recuperar internet e voltar ao primeiro plano.
            </p>
          </div>
          <button
            type="button"
            disabled={!syncStatus.online || syncStatus.syncing || !supabaseReady}
            onClick={() => void onSyncNow()}
            className="min-h-[44px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-2"
          >
            {syncStatus.syncing ? (
              <RefreshCw className="w-4 h-4 animate-spin" />
            ) : (
              <UploadCloud className="w-4 h-4" />
            )}
            <span>
              {syncStatus.syncing
                ? "Sincronizando..."
                : pendingOrErrorItems.length > 0
                  ? `Sincronizar agora (${pendingOrErrorItems.length})`
                  : "Sincronizar agora"}
            </span>
          </button>
        </div>

        {outbox.length === 0 ? (
          <div className="py-8 text-center space-y-2">
            <CheckCircle2 className="w-8 h-8 text-[#176b4d] mx-auto" />
            <p className="text-sm font-medium text-slate-700">
              Tudo sincronizado. Nenhuma operação pendente no dispositivo.
            </p>
          </div>
        ) : (
          <div className="divide-y divide-slate-100">
            {outbox.map((item) => (
              <div
                key={item.client_op_id}
                className="py-3.5 flex items-start justify-between gap-3"
              >
                <div className="min-w-0 space-y-1">
                  <div className="flex items-center gap-2 flex-wrap">
                    {item.status === "conflito" ? (
                      <GitMerge className="w-4 h-4 text-amber-700 shrink-0" />
                    ) : item.status === "erro" ? (
                      <AlertTriangle className="w-4 h-4 text-red-600 shrink-0" />
                    ) : item.status === "enviando" ? (
                      <RefreshCw className="w-4 h-4 text-[#176b4d] animate-spin shrink-0" />
                    ) : (
                      <Clock className="w-4 h-4 text-amber-600 shrink-0" />
                    )}
                    <span className="text-sm font-semibold text-slate-900 truncate">
                      {item.label}
                    </span>
                    <span
                      className={`text-[10px] font-bold uppercase px-1.5 py-0.5 rounded border ${
                        item.supabase_applied
                          ? "bg-amber-50 border-amber-300 text-amber-900"
                          : item.status === "conflito"
                            ? "bg-amber-50 border-amber-200 text-amber-800"
                            : item.status === "erro"
                              ? "bg-red-50 border-red-200 text-red-800"
                              : "bg-slate-50 border-slate-200 text-slate-600"
                      }`}
                    >
                      {item.supabase_applied ? "Supabase OK · Pendente Sheets" : item.status}
                    </span>
                  </div>
                  <div className="text-xs text-slate-500 font-mono-tabular">
                    UUID {item.client_op_id.slice(0, 8)} · {item.attempts} tentativa(s) ·{" "}
                    {new Date(item.created_at).toLocaleTimeString("pt-BR")}
                  </div>
                  {item.error_message && (
                    <div className="text-xs text-red-700 font-medium">{item.error_message}</div>
                  )}
                </div>

                {item.status === "conflito" ? (
                  <button
                    type="button"
                    onClick={onOpenConflictModal}
                    className="min-h-[40px] px-3 rounded-xl bg-amber-100 text-amber-900 text-xs font-semibold shrink-0"
                  >
                    Resolver
                  </button>
                ) : (
                  <button
                    type="button"
                    aria-label="Remover da fila"
                    onClick={() => void onRemoveItem(item.client_op_id)}
                    className="min-h-[44px] min-w-[44px] rounded-xl border border-slate-200 hover:bg-red-50 hover:text-red-600 text-slate-500 flex items-center justify-center shrink-0"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                )}
              </div>
            ))}
          </div>
        )}
      </section>

      {/* Integração Google Sheets & Apps Script (centralizado no Sync; visível apenas para Administrador) */}
      {isAdmin && (
        <details
          open={showIntegrationTools}
          onToggle={(event) => setShowIntegrationTools(event.currentTarget.open)}
          className="rounded-2xl border border-slate-200 bg-white"
        >
          <summary className="cursor-pointer list-none px-4 py-3.5 flex flex-wrap items-center justify-between gap-2">
            <span className="text-sm font-bold text-slate-800">Integrações e histórico de campo</span>
            <span className="text-xs text-slate-500">Google Sheets, Apps Script e recuperação de campo</span>
            <ChevronDown
              className={`w-4 h-4 text-slate-500 transition-transform ${
                showIntegrationTools ? "rotate-180" : ""
              }`}
            />
          </summary>
          <div className="space-y-3 p-3 sm:p-4 pt-0">
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-start gap-2.5 min-w-0">
              <FileSpreadsheet className="w-5 h-5 text-[#176b4d] shrink-0 mt-0.5" />
              <div className="space-y-0.5 min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h2 className="text-sm sm:text-base font-bold text-slate-900">
                    Google Sheets &amp; Apps Script (Backup)
                  </h2>
                  {detectedAppsScriptVersion && (
                    <span className="text-[11px] font-mono-tabular font-semibold px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-[#176b4d]">
                      {detectedAppsScriptVersion}
                    </span>
                  )}
                </div>
                <p className="text-xs text-slate-500">
                  {isValidGasUrl(gasBackupUrl || DEFAULT_GAS_URL)
                    ? "Backup/espelho conectado. O Supabase é a fonte oficial dos dados."
                    : "Configure a URL /exec do Apps Script para usar a planilha como backup e Drive."}
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setShowSheetsSection((prev) => !prev)}
              className="min-h-[36px] px-3.5 rounded-xl border border-slate-300 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-800 shrink-0"
            >
              {showSheetsSection ? "Recolher" : "Gerenciar Apps Script & Sheets"}
            </button>
          </div>

          {showSheetsSection && (
            <div className="space-y-4 pt-1">
              <AppsScriptHelperCard
                gasUrl={gasBackupUrl || DEFAULT_GAS_URL}
                isOnline={syncStatus.online}
                onUpdateGasUrl={(nextUrl) => onUpdateGasBackupUrl(nextUrl)}
                onScriptValidated={(parserVersion, detectedVer) => {
                  if (detectedVer) setDetectedAppsScriptVersion(detectedVer);
                  onAppsScriptValidated?.(parserVersion);
                }}
              />

              <div className="space-y-2.5">
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    disabled={pushingToSheets || migrating || !supabaseReady || !syncStatus.online}
                    onClick={() => void handlePushSupabaseToGoogleSheets()}
                    className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5 text-left"
                  >
                    <UploadCloud className={`w-3.5 h-3.5 shrink-0 ${pushingToSheets ? "animate-pulse" : ""}`} />
                    <span>
                      {pushingToSheets
                        ? "Atualizando backup..."
                        : "Atualizar backup no Google Sheets (Supabase prevalece)"}
                    </span>
                  </button>
                </div>

                <details className="rounded-xl border border-slate-200 bg-slate-50/70">
                  <summary className="cursor-pointer px-3 py-2 text-xs font-semibold text-slate-700">
                    Restaurar / importar do backup Google (uso avançado)
                  </summary>
                  <div className="flex flex-wrap items-center gap-2 px-3 pb-3 pt-1">
                    <button
                      type="button"
                      disabled={migrating || pushingToSheets || !supabaseReady || !syncStatus.online}
                      onClick={() => void runGoogleSheetsImport(true)}
                      className="min-h-[36px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5 text-left"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 shrink-0 ${migrating ? "animate-spin" : ""}`} />
                      <span>
                        {migrating
                          ? "Restaurando backup..."
                          : "Restaurar do Google Sheets (Oficial)"}
                      </span>
                    </button>
                    <button
                      type="button"
                      disabled={migrating || pushingToSheets || !supabaseReady || !syncStatus.online}
                      onClick={() => void runGoogleSheetsImport(false)}
                      className="min-h-[36px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5"
                    >
                      <Database className="w-3.5 h-3.5 text-slate-600" />
                      <span>
                        {migrating ? "Importando..." : "Importar tudo (inclui Serviços Selos)"}
                      </span>
                    </button>
                  </div>
                </details>
              </div>

              <p className="text-[11px] text-slate-600 leading-relaxed bg-emerald-50/70 border border-emerald-200/80 rounded-xl px-3 py-2">
                <strong>Modo backup:</strong> o Google Sheets serve apenas como cópia de segurança e espelho. O <strong>Supabase</strong> e os uploads em Excel têm prioridade total; use <strong>Atualizar backup no Google Sheets</strong> apenas quando quiser alinhar a planilha ao banco oficial.
              </p>

              {pushSheetsProgress && (
                <div className="rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2.5 text-xs text-slate-700 flex items-center gap-2">
                  <RefreshCw className="w-4 h-4 animate-spin text-slate-900 shrink-0" />
                  <span>{pushSheetsProgress}</span>
                </div>
              )}

              {pushSheetsError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800">
                  {pushSheetsError}
                </div>
              )}

              {pushSheetsSummary && (
                <div className="rounded-xl bg-emerald-50 border border-emerald-200 p-3.5 space-y-2 text-xs text-emerald-950">
                  <div className="font-bold">
                    Planilha Google corrigida pelo Supabase ({pushSheetsSummary.versaoScript || "v2.11+"}):
                  </div>
                  <div className="font-mono-tabular grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2">
                    <div>Selos corrigidos: {pushSheetsSummary.stats.selosUpdated}</div>
                    <div>Selos criados: {pushSheetsSummary.stats.selosCreated}</div>
                    <div>Selos removidos: {pushSheetsSummary.stats.selosDeleted}</div>
                    <div>Áreas atualizadas: {pushSheetsSummary.stats.areasUpdated + pushSheetsSummary.stats.areasCreated}</div>
                    <div>Abas Local atualizadas: {pushSheetsSummary.stats.locationTabsSynced}</div>
                    <div>Novas abas Local criadas: {pushSheetsSummary.stats.locationTabsCreated}</div>
                  </div>
                </div>
              )}

              {migrationProgress && (
                <div className="rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2.5 text-xs text-slate-700 flex items-center gap-2">
                  <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d] shrink-0" />
                  <span>
                    <strong>{migrationProgress.stage}:</strong> {migrationProgress.detail}
                  </span>
                </div>
              )}

              {migrationError && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800">
                  {migrationError}
                </div>
              )}

              {migrationSummary && (
                <div className="rounded-xl bg-emerald-50 border border-emerald-200 p-3.5 space-y-2 text-xs text-emerald-950">
                  <div className="font-bold">Reconciliação com a Planilha Oficial concluída:</div>
                  <div className="font-mono-tabular grid grid-cols-2 sm:grid-cols-5 gap-2">
                    <div>Localizações: {migrationSummary.areasImported}</div>
                    <div>Poligonais: {migrationSummary.poligonaisImported}</div>
                    <div>Selos: {migrationSummary.selosImported}</div>
                    <div>Visitorias: {migrationSummary.visitoriasImported}</div>
                    <div>Serviços: {migrationSummary.servicosSelosImported}</div>
                  </div>
                  {migrationSummary.warnings.length > 0 && (
                    <ul className="list-disc pl-4 text-amber-900 space-y-0.5 pt-1">
                      {migrationSummary.warnings.slice(0, 6).map((w, idx) => (
                        <li key={idx}>{w}</li>
                      ))}
                    </ul>
                  )}
                </div>
              )}
            </div>
          )}
        </section>

      {/* Recuperação de alterações de campo no histórico do Supabase (Administrador) */}
      {isAdmin && (
        <section
          ref={fieldRecoveryRef}
          className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4"
        >
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-start gap-2.5 min-w-0">
              <History className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
              <div className="space-y-0.5 min-w-0">
                <h2 className="text-sm sm:text-base font-bold text-slate-900">
                  Recuperar alterações de campo (Histórico Supabase)
                </h2>
                <p className="text-xs text-slate-500">
                  Ferramenta opcional para restaurar finalizações ou pendências antigas do histórico.
                </p>
              </div>
            </div>

            <button
              type="button"
              onClick={() => setShowRecoverySection((prev) => !prev)}
              className="min-h-[36px] px-3.5 rounded-xl border border-slate-300 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-800 shrink-0"
            >
              {showRecoverySection ? "Recolher" : "Expandir recuperação"}
            </button>
          </div>

          {showRecoverySection && (
            <>
          <div>
            <button
              type="button"
              disabled={scanningRecovery || restoringRecovery || !supabaseReady || !syncStatus.online}
              onClick={() => void handleScanFieldRecovery()}
              className="min-h-[40px] px-4 py-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-2 shrink-0"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${scanningRecovery ? "animate-spin" : ""}`} />
              <span>
                {scanningRecovery ? "Consultando histórico..." : "Buscar alterações no histórico"}
              </span>
            </button>
          </div>

          {recoveryError && (
            <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800">
              {recoveryError}
            </div>
          )}

          {recoveryRestoreSummary && (
            <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-3 text-xs text-emerald-950 space-y-1">
              <p className="font-bold">
                Restauração concluída: {recoveryRestoreSummary.restoredCount} atualizado(s) e{" "}
                {recoveryRestoreSummary.insertedCount} reinserido(s) no Supabase e no aplicativo.
              </p>
              {recoveryRestoreSummary.errors.length > 0 && (
                <ul className="list-disc pl-4 text-red-800">
                  {recoveryRestoreSummary.errors.map((err, idx) => (
                    <li key={idx}>{err}</li>
                  ))}
                </ul>
              )}
            </div>
          )}

          {recoveryResult && (
            <div className="space-y-3">
              <div className="rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2.5 text-xs text-slate-700 flex flex-wrap items-center justify-between gap-2">
                <span>
                  Analisadas <strong>{recoveryResult.totalLogOpsScanned}</strong> operação(ões) de selo em{" "}
                  <strong>{recoveryResult.distinctSealsInLog}</strong> selo(s) distinto(s) no histórico do Supabase.
                </span>
                {recoveryResult.diffs.length > 0 && (
                  <span className="font-bold text-amber-800">
                    {recoveryResult.diffs.length} selo(s) com dados recuperáveis
                  </span>
                )}
              </div>

              {recoveryResult.diffs.length === 0 ? (
                <div className="rounded-xl bg-blue-50/70 border border-blue-200 px-3.5 py-3 text-xs text-blue-950 space-y-1">
                  <p className="font-semibold">
                    Nenhuma alteração de selo sobrescrita foi encontrada no histórico já enviado ao Supabase.
                  </p>
                  <p className="text-blue-900/90">
                    Se as edições foram feitas no celular sem internet ou deram erro antes de sincronizar, abra a aba <strong>Fila &amp; Sync no próprio celular</strong> — a atualização do app não apaga os dados locais nem a fila pendente/em conflito daquele aparelho.
                  </p>
                </div>
              ) : (
                <div className="space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => handleSelectAllRecoveryDiffs(true)}
                        className="text-xs font-semibold text-blue-700 hover:underline"
                      >
                        Selecionar todos
                      </button>
                      <span className="text-slate-300">|</span>
                      <button
                        type="button"
                        onClick={() => handleSelectAllRecoveryDiffs(false)}
                        className="text-xs font-semibold text-slate-600 hover:underline"
                      >
                        Desmarcar todos
                      </button>
                    </div>

                    <button
                      type="button"
                      disabled={
                        restoringRecovery ||
                        !recoveryResult.diffs.some((d) => d.selected) ||
                        !syncStatus.online
                      }
                      onClick={() => void handleRestoreFieldRecovery()}
                      className="min-h-[40px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5"
                    >
                      <RotateCcw className={`w-3.5 h-3.5 ${restoringRecovery ? "animate-spin" : ""}`} />
                      <span>
                        {restoringRecovery
                          ? "Restaurando..."
                          : `Restaurar selecionados (${recoveryResult.diffs.filter((d) => d.selected).length})`}
                      </span>
                    </button>
                  </div>

                  <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden">
                    {recoveryResult.diffs.map((diff) => (
                      <label
                        key={diff.key}
                        className="flex items-start gap-3 p-3.5 bg-white hover:bg-slate-50/70 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={diff.selected}
                          onChange={() => handleToggleRecoveryDiff(diff.key)}
                          className="mt-1 h-4 w-4 rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
                        />
                        <div className="min-w-0 flex-1 space-y-1">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <div className="text-sm font-bold text-slate-900">
                              Selo {diff.numeroSelo}{" "}
                              <span className="font-normal text-slate-500">
                                · {diff.localizacao} · {diff.poligonal}
                              </span>
                            </div>
                            <span className="text-[11px] font-mono-tabular text-slate-500">
                              Salvo em {new Date(diff.loggedAt).toLocaleString("pt-BR")}
                            </span>
                          </div>

                          <div className="flex flex-wrap gap-1.5">
                            {diff.reasons.map((reason, idx) => (
                              <span
                                key={idx}
                                className="inline-flex items-center px-2 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-[11px] font-semibold text-amber-900"
                              >
                                {reason}
                              </span>
                            ))}
                          </div>

                          <div className="text-xs text-slate-600 grid grid-cols-1 sm:grid-cols-2 gap-1 pt-0.5">
                            <div>
                              <span className="font-semibold text-slate-700">Vai restaurar: </span>
                              {diff.restored.status === "finalizado"
                                ? `Finalizado (${diff.restored.data_fim || "—"})`
                                : "Em andamento"}
                              {diff.restored.pendencia.trim()
                                ? ` · Pendência: "${diff.restored.pendencia}"`
                                : ""}
                            </div>
                            <div className="text-slate-500">
                              <span className="font-semibold">Estado atual: </span>
                              {diff.current
                                ? diff.current.status === "finalizado"
                                  ? `Finalizado (${diff.current.data_fim || "—"})`
                                  : "Em andamento"
                                : "Ausente na base"}
                              {diff.current?.pendencia?.trim()
                                ? ` · "${diff.current.pendencia}"`
                                : " · Sem pendência"}
                            </div>
                          </div>
                        </div>
                      </label>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
            </>
          )}
        </section>
      )}
          </div>
        </details>
      )}
        </>
      )}
    </div>
  );
};
