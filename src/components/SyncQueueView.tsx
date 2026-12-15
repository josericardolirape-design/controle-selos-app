import React, { Suspense, lazy, useEffect, useRef, useState } from "react";
import {
  AlertTriangle,
  ArrowRight,
  Check,
  CheckCircle2,
  Clock,
  CloudOff,
  Copy,
  Database,
  ExternalLink,
  FileSpreadsheet,
  GitMerge,
  HardDrive,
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
  type DriveAccountUsageSnapshot,
  fetchDriveAccountUsage,
  getStoredResponsavelLog,
  isAppsScriptVersionAtLeast,
  isValidGasUrl,
  testGasConnection,
  type ReconcileSupabaseResponse,
} from "../services/checklistClient";
import {
  fetchSupabaseStorageCapacity,
  type SupabaseStorageSnapshot,
} from "../services/supabaseStorageMonitor";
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
  | "mapa_regiao"
  | "saneamento"
  | "espelho_google";

type PriorityStepId =
  | "fila"
  | "importar_excel"
  | "upload_pdfs"
  | "saneamento"
  | "espelho_google";

type SanitationToolId = "limpeza" | "padronizar_selos" | "previstos" | "mapa_regiao";

interface CompletedStepRecord {
  completedAt: string;
  detail: string;
  skipped?: boolean;
}

interface SyncCycleState {
  startedAt: string;
  finalizedAt: string | null;
  finalSummary: string | null;
  steps: Partial<Record<PriorityStepId, CompletedStepRecord>>;
}

const SYNC_CYCLE_STORAGE_KEY = "checklist_sync_cycle_v1";

function loadSyncCycleState(): SyncCycleState {
  const empty: SyncCycleState = {
    startedAt: new Date().toISOString(),
    finalizedAt: null,
    finalSummary: null,
    steps: {},
  };
  if (typeof window === "undefined") return empty;
  try {
    const raw = window.localStorage.getItem(SYNC_CYCLE_STORAGE_KEY);
    if (!raw) return empty;
    const parsed = JSON.parse(raw) as Partial<SyncCycleState>;
    return {
      startedAt: typeof parsed.startedAt === "string" ? parsed.startedAt : empty.startedAt,
      finalizedAt: typeof parsed.finalizedAt === "string" ? parsed.finalizedAt : null,
      finalSummary: typeof parsed.finalSummary === "string" ? parsed.finalSummary : null,
      steps: parsed.steps && typeof parsed.steps === "object" ? parsed.steps : {},
    };
  } catch {
    return empty;
  }
}

function formatStorageBytes(bytes: number | null | undefined): string {
  const safe = Math.max(0, Number(bytes ?? 0));
  if (!Number.isFinite(safe) || safe <= 0) return "0 MB";
  const gb = safe / (1024 * 1024 * 1024);
  if (gb >= 1) return `${gb.toFixed(2).replace(".", ",")} GB`;
  const mb = safe / (1024 * 1024);
  if (mb >= 0.1) return `${mb.toFixed(1).replace(".", ",")} MB`;
  const kb = Math.max(1, Math.round(safe / 1024));
  return `${kb} KB`;
}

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
  onSignOut,
}) => {
  const isDesktop = useIsDesktop();
  const [syncSubTab, setSyncSubTab] = useState<SyncSubTabId>(initialSubTab || "fila");
  const [sanitationTool, setSanitationTool] = useState<SanitationToolId>("limpeza");
  const [detectedAppsScriptVersion, setDetectedAppsScriptVersion] = useState<string | null>(null);
  const [appsScriptSupportsRnl2Drive, setAppsScriptSupportsRnl2Drive] = useState<boolean | null>(
    null,
  );
  const [appsScriptCheckError, setAppsScriptCheckError] = useState<string | null>(null);
  const [preparingStep1, setPreparingStep1] = useState(false);
  const [prepareStep1Summary, setPrepareStep1Summary] = useState<string | null>(null);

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
  const [showRecoverySection, setShowRecoverySection] = useState(false);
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
  const [conflictScan, setConflictScan] = useState<AutoSeededConflictScanResult | null>(null);
  const [conflictScanning, setConflictScanning] = useState(false);
  const [conflictCleaning, setConflictCleaning] = useState(false);
  const [conflictProgress, setConflictProgress] = useState<string | null>(null);
  const [conflictCleanupSummary, setConflictCleanupSummary] =
    useState<ConflictCleanupSummary | null>(null);
  const [conflictError, setConflictError] = useState<string | null>(null);
  const [conflictConfirming, setConflictConfirming] = useState(false);
  const [conflictIncludePdfLinked, setConflictIncludePdfLinked] = useState(true);
  const [cycleState, setCycleState] = useState<SyncCycleState>(() => loadSyncCycleState());
  const [justFinalizedInSession, setJustFinalizedInSession] = useState(false);
  const [manualSyncFinishedAt, setManualSyncFinishedAt] = useState<string | null>(null);
  const completionBannerRef = useRef<HTMLElement | null>(null);
  const [visitedSteps, setVisitedSteps] = useState<Partial<Record<PriorityStepId, boolean>>>(() => ({
    fila: true,
    ...(initialSubTab === "importar_excel"
      ? { importar_excel: true }
      : initialSubTab === "upload_pdfs"
        ? { upload_pdfs: true }
        : initialSubTab === "espelho_google"
          ? { espelho_google: true }
          : initialSubTab === "saneamento" ||
              initialSubTab === "previstos" ||
              initialSubTab === "padronizar_selos" ||
              initialSubTab === "mapa_regiao"
            ? { saneamento: true }
            : {}),
  }));
  const [step2Busy, setStep2Busy] = useState<{ busy: boolean; label?: string }>({ busy: false });
  const [step3Busy, setStep3Busy] = useState<{ busy: boolean; label?: string }>({ busy: false });
  const [supabaseStorage, setSupabaseStorage] = useState<SupabaseStorageSnapshot | null>(null);
  const [driveUsage, setDriveUsage] = useState<DriveAccountUsageSnapshot | null>(null);
  const [driveUsageLoading, setDriveUsageLoading] = useState(false);
  const [driveUsageError, setDriveUsageError] = useState<string | null>(null);

  const supabaseReady = isSupabaseConfigured();
  const isAdmin = !supabaseReady || userProfile?.role === "administrador";
  const conflictItems = outbox.filter((o) => o.status === "conflito");
  const pendingOrErrorItems = outbox.filter((o) => o.status !== "conflito");

  useEffect(() => {
    if (typeof window === "undefined") return;
    try {
      window.localStorage.setItem(SYNC_CYCLE_STORAGE_KEY, JSON.stringify(cycleState));
    } catch {
      // ignora erro de quota do localStorage
    }
  }, [cycleState]);

  const markStepCompleted = (
    stepId: PriorityStepId,
    detail: string,
    skipped = false,
  ) => {
    const nowIso = new Date().toISOString();
    setCycleState((prev) => {
      const restartingAfterFinal = Boolean(prev.finalizedAt) && stepId !== "espelho_google";
      const baseSteps = restartingAfterFinal ? {} : prev.steps;
      return {
        startedAt: restartingAfterFinal ? nowIso : prev.startedAt,
        finalizedAt: restartingAfterFinal ? null : prev.finalizedAt,
        finalSummary: restartingAfterFinal ? null : prev.finalSummary,
        steps: {
          ...baseSteps,
          [stepId]: {
            completedAt: nowIso,
            detail,
            skipped,
          },
        },
      };
    });
    if (stepId !== "espelho_google") {
      setJustFinalizedInSession(false);
    }
  };

  const finalizeSyncCycle = (summaryText: string) => {
    const nowIso = new Date().toISOString();
    setCycleState((prev) => ({
      ...prev,
      finalizedAt: nowIso,
      finalSummary: summaryText,
      steps: {
        ...prev.steps,
        espelho_google: prev.steps.espelho_google ?? {
          completedAt: nowIso,
          detail: summaryText,
        },
      },
    }));
    setJustFinalizedInSession(true);
    window.setTimeout(() => {
      completionBannerRef.current?.scrollIntoView({
        behavior: "smooth",
        block: "nearest",
      });
    }, 100);
  };

  const handleResetSyncCycle = () => {
    setJustFinalizedInSession(false);
    setPrepareStep1Summary(null);
    setPushSheetsSummary(null);
    setMigrationSummary(null);
    setCycleState({
      startedAt: new Date().toISOString(),
      finalizedAt: null,
      finalSummary: null,
      steps: {},
    });
  };

  const handleToggleSkipStep = (stepId: PriorityStepId) => {
    setCycleState((prev) => {
      const existing = prev.steps[stepId];
      if (existing?.skipped) {
        const nextSteps = { ...prev.steps };
        delete nextSteps[stepId];
        return {
          ...prev,
          finalizedAt: null,
          finalSummary: null,
          steps: nextSteps,
        };
      }
      return {
        ...prev,
        steps: {
          ...prev.steps,
          [stepId]: {
            completedAt: new Date().toISOString(),
            detail: "Marcada sem pendências neste ciclo",
            skipped: true,
          },
        },
      };
    });
  };

  const handleManualOutboxSync = async () => {
    setManualSyncFinishedAt(null);
    await onSyncNow();
    if (conflictItems.length === 0) {
      const finishedIso = new Date().toISOString();
      setManualSyncFinishedAt(finishedIso);
      if (isAdmin && isDesktop) {
        markStepCompleted("fila", "Fila do aparelho sincronizada sem conflitos");
      }
    }
  };

  const handleStep2BatchComplete = async (forceFullServicosPull?: boolean) => {
    await onMigrationComplete(forceFullServicosPull);
    markStepCompleted("importar_excel", "Planilhas / RNL2 importadas e sincronizadas");
  };

  const handleStep3PdfRefresh = async () => {
    await onMigrationComplete();
    markStepCompleted("upload_pdfs", "Laudos PDF vinculados ao Drive e Supabase");
  };

  const handleStep4SanitationRefresh = async (detail: string) => {
    await onMigrationComplete();
    markStepCompleted("saneamento", detail);
  };

  useEffect(() => {
    if (!initialSubTab) return;
    setSyncSubTab(initialSubTab);
    if (initialSubTab === "previstos") setSanitationTool("previstos");
    else if (initialSubTab === "padronizar_selos") setSanitationTool("padronizar_selos");
    else if (initialSubTab === "mapa_regiao") setSanitationTool("mapa_regiao");
    else if (initialSubTab === "saneamento") setSanitationTool("limpeza");
  }, [initialSubTab, initialRegionMapTarget?.nonce]);

  useEffect(() => {
    if (initialOpenAppsScriptNonce) {
      setSyncSubTab("espelho_google");
    }
  }, [initialOpenAppsScriptNonce]);

  useEffect(() => {
    if (
      (!isDesktop || !isAdmin) &&
      syncSubTab !== "fila"
    ) {
      setSyncSubTab("fila");
    }
  }, [isDesktop, isAdmin, syncSubTab]);

  const activeStep: PriorityStepId =
    syncSubTab === "importar_excel"
      ? "importar_excel"
      : syncSubTab === "upload_pdfs"
        ? "upload_pdfs"
        : syncSubTab === "espelho_google"
          ? "espelho_google"
          : syncSubTab === "saneamento" ||
              syncSubTab === "previstos" ||
              syncSubTab === "padronizar_selos" ||
              syncSubTab === "mapa_regiao"
            ? "saneamento"
            : "fila";

  useEffect(() => {
    if (!isAdmin || !isDesktop) return;
    setVisitedSteps((prev) => (prev[activeStep] ? prev : { ...prev, [activeStep]: true }));
  }, [activeStep, isAdmin, isDesktop]);

  const goToPriorityStep = (step: PriorityStepId) => {
    setVisitedSteps((prev) => (prev[step] ? prev : { ...prev, [step]: true }));
    if (step === "saneamento") {
      setSyncSubTab("saneamento");
      return;
    }
    setSyncSubTab(step);
  };

  const handleRefreshDriveUsage = async () => {
    const url = (gasBackupUrl || DEFAULT_GAS_URL).trim();
    if (!syncStatus.online || !isValidGasUrl(url)) return null;
    setDriveUsageLoading(true);
    setDriveUsageError(null);
    try {
      const snap = await fetchDriveAccountUsage(url);
      setDriveUsage(snap);
      return snap;
    } catch (err) {
      setDriveUsageError(
        err instanceof Error ? err.message : "Não foi possível consultar o uso do Google Drive.",
      );
      return null;
    } finally {
      setDriveUsageLoading(false);
    }
  };

  const handleRunHealthCheck = async () => {
    setHealthLoading(true);
    try {
      const supabase = syncStatus.online ? getSupabaseClient() : null;
      const url = (gasBackupUrl || DEFAULT_GAS_URL).trim();
      const [snap, storageSnap, driveSnap] = await Promise.all([
        runSystemUpdateHealthCheck(supabase),
        supabase ? fetchSupabaseStorageCapacity(supabase).catch(() => null) : Promise.resolve(null),
        isAdmin && syncStatus.online && isValidGasUrl(url)
          ? handleRefreshDriveUsage()
          : Promise.resolve(null),
      ]);
      setHealthSnapshot(snap);
      if (storageSnap) setSupabaseStorage(storageSnap);
      if (driveSnap) setDriveUsage(driveSnap);
      return snap;
    } finally {
      setHealthLoading(false);
    }
  };

  useEffect(() => {
    if (syncSubTab !== "fila" && syncSubTab !== "upload_pdfs") return;
    void handleRunHealthCheck();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [syncSubTab, syncStatus.online]);

  // Preparação unificada (Passo 1): envia fila offline, confere Supabase/Vercel e testa Apps Script/Drive em 1 clique
  const handlePrepareAllStep1 = async () => {
    setPreparingStep1(true);
    setPrepareStep1Summary(null);
    setAppsScriptCheckError(null);
    try {
      if (syncStatus.online && supabaseReady && pendingOrErrorItems.length > 0 && conflictItems.length === 0) {
        await onSyncNow();
      }

      const supabase = syncStatus.online ? getSupabaseClient() : null;
      const healthTask = runSystemUpdateHealthCheck(supabase);
      const storageTask = supabase
        ? fetchSupabaseStorageCapacity(supabase).catch(() => null)
        : Promise.resolve(null);

      const url = (gasBackupUrl || DEFAULT_GAS_URL).trim();
      const gasTask =
        isAdmin && syncStatus.online && isValidGasUrl(url)
          ? testGasConnection(url)
              .then((res) => ({ ok: true as const, res }))
              .catch((err) => ({
                ok: false as const,
                err: err instanceof Error ? err.message : "Erro ao verificar Apps Script.",
              }))
          : Promise.resolve(null);
      const driveTask =
        isAdmin && syncStatus.online && isValidGasUrl(url)
          ? handleRefreshDriveUsage()
          : Promise.resolve(null);

      const [snap, storageSnap, gasCheck] = await Promise.all([
        healthTask,
        storageTask,
        gasTask,
        driveTask,
      ]);
      setHealthSnapshot(snap);
      if (storageSnap) setSupabaseStorage(storageSnap);

      if (gasCheck) {
        if (gasCheck.ok) {
          setDetectedAppsScriptVersion(gasCheck.res.version);
          setAppsScriptSupportsRnl2Drive(Boolean(gasCheck.res.supportsRnl2Drive));
          setAppsScriptCheckError(null);
          onAppsScriptValidated?.(gasCheck.res.supportsCreateServicoSelo ? 2 : 1);
        } else {
          setAppsScriptCheckError(gasCheck.err);
        }
      }

      const pendingNotes: string[] = [];
      if (conflictItems.length > 0) {
        pendingNotes.push(`${conflictItems.length} conflito(s) de edição aguardando decisão`);
      }
      if (snap.supabase.pendingActions.length > 0) {
        pendingNotes.push(`${snap.supabase.pendingActions.length} ajuste(s) pendente(s) no SQL do Supabase`);
      }
      if (snap.vercel.status === "desatualizado") {
        pendingNotes.push("nova versão disponível no Vercel");
      }
      if (gasCheck && !gasCheck.ok) {
        pendingNotes.push("falha na conexão com Apps Script");
      }

      setPrepareStep1Summary(
        pendingNotes.length === 0
          ? "Tudo pronto: dispositivo sincronizado, Supabase em dia e Apps Script verificado."
          : `Verificação concluída com atenção: ${pendingNotes.join("; ")}.`,
      );
      if (pendingNotes.length === 0) {
        markStepCompleted(
          "fila",
          "Dispositivo sincronizado, Supabase em dia e Apps Script verificado",
        );
      }
    } finally {
      setPreparingStep1(false);
    }
  };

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
      if (
        result.servicosPlan.duplicateRowsToDelete === 0 &&
        result.sealAudit.duplicateGroups.length === 0
      ) {
        markStepCompleted("saneamento", "Auditoria concluída: base sem duplicados");
      }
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
      if (exec.deletedCount > 0 || exec.updatedSurvivorsCount > 0) {
        setDedupProgress("Recarregando base limpa do Supabase para o dispositivo...");
        await onMigrationComplete(true);
      }
      const refreshed = await loadAndAuditDuplicates({
        supabase,
        onProgress: setDedupProgress,
      });
      setDedupAudit(refreshed);
      if (exec.errors.length === 0) {
        markStepCompleted(
          "saneamento",
          `Limpeza de duplicados concluída (${exec.deletedCount} removido(s))`,
        );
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
      const summaryText = `Planilha Google atualizada pelo Supabase (${result.stats.selosUpdated} selos corrigidos, ${result.stats.selosCreated} criados, ${result.stats.locationTabsSynced} abas Local sincronizadas).`;
      markStepCompleted("espelho_google", summaryText);
      finalizeSyncCycle(summaryText);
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
      const summaryText = `Planilha Google conciliada com o Supabase (${summary.selosImported} selo(s), ${summary.areasImported} área(s)).`;
      markStepCompleted("espelho_google", summaryText);
      finalizeSyncCycle(summaryText);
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
      if (summary.errors.length === 0) {
        markStepCompleted(
          "saneamento",
          `Histórico de campo restaurado (${summary.restoredCount + summary.insertedCount} selo(s))`,
        );
      }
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

  const handleScanConflictRecovery = async (
    explicitTargetDates?: string[],
    overrideIncludePdfLinked?: boolean,
  ) => {
    setConflictError(null);
    setConflictCleanupSummary(null);
    setConflictConfirming(false);
    setConflictScanning(true);
    setConflictProgress("Analisando selos, áreas, histórico de campo e CPFs...");
    const useIncludePdf = overrideIncludePdfLinked ?? conflictIncludePdfLinked;
    try {
      const supabase = syncStatus.online ? getSupabaseClient() : null;
      const result = await scanAutoSeededChecklistConflict({
        supabase,
        targetDates: explicitTargetDates,
        includePdfLinked: useIncludePdf,
      });
      setConflictScan(result);
      if (result.totalCandidates === 0 && result.hiddenPdfLinkedCountOnSelectedDates === 0) {
        markStepCompleted("saneamento", "Nenhum selo auto-criado pendente de limpeza");
      }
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

  const handleToggleConflictIncludePdfLinked = (checked: boolean) => {
    setConflictIncludePdfLinked(checked);
    void handleScanConflictRecovery(conflictScan?.selectedTargetDates, checked);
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
    setConflictProgress("Iniciando limpeza segura e preservação de CPFs e PDFs...");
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
        includePdfLinked: conflictIncludePdfLinked,
      });
      setConflictScan(rescanned);
      if (summary.errors.length === 0) {
        markStepCompleted(
          "saneamento",
          `Limpeza de selos auto-criados concluída (${summary.softDeletedSelosCount} removido(s))`,
        );
      }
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

  const completedStepsCount = (
    ["fila", "importar_excel", "upload_pdfs", "saneamento", "espelho_google"] as PriorityStepId[]
  ).filter((id) => Boolean(cycleState.steps[id])).length;

  const hasStep1Blockers = conflictItems.length > 0 || pendingOrErrorItems.length > 0;
  const supabaseSchemaPending =
    Boolean(healthSnapshot?.supabase) &&
    (healthSnapshot!.supabase.pendingActions.length > 0 ||
      Boolean(healthSnapshot!.supabase.errorMessage));
  const appsScriptNeedsUpdate =
    detectedAppsScriptVersion !== null &&
    (!isAppsScriptVersionAtLeast(detectedAppsScriptVersion, 2, 15) ||
      appsScriptSupportsRnl2Drive === false);

  const prioritySteps: Array<{
    id: PriorityStepId;
    num: string;
    title: string;
    subtitle: string;
    hasAlert?: boolean;
  }> = [
    {
      id: "fila",
      num: "01",
      title: "Fila & Saúde",
      subtitle: "Sincronizar aparelho",
      hasAlert: hasStep1Blockers || supabaseSchemaPending,
    },
    {
      id: "importar_excel",
      num: "02",
      title: "Planilhas",
      subtitle: "Excel + RNL2",
    },
    {
      id: "upload_pdfs",
      num: "03",
      title: "Laudos PDF",
      subtitle: "Enviar OS ao Drive",
    },
    {
      id: "saneamento",
      num: "04",
      title: "Saneamento",
      subtitle: "Duplicados e ajustes",
      hasAlert:
        Boolean(dedupAudit && dedupAudit.servicosPlan.duplicateRowsToDelete > 0) ||
        Boolean(conflictScan && conflictScan.totalCandidates > 0),
    },
    {
      id: "espelho_google",
      num: "05",
      title: "Planilha Google",
      subtitle: "Espelho final",
      hasAlert: appsScriptNeedsUpdate,
    },
  ];

  const renderPriorityGuardrailBanner = (targetStep: PriorityStepId) => {
    if (!isAdmin || !isDesktop) return null;

    if (hasStep1Blockers && targetStep !== "fila") {
      return (
        <div className="rounded-xl border border-amber-300 bg-amber-50/90 px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs text-amber-950">
          <div className="flex items-start gap-2 min-w-0">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
            <div>
              <span className="font-bold">Recomendado concluir o Passo 01 antes: </span>
              <span>
                existem{" "}
                <strong className="font-mono-tabular">
                  {pendingOrErrorItems.length} operação(ões) pendente(s)
                </strong>
                {conflictItems.length > 0
                  ? ` e ${conflictItems.length} conflito(s) de edição`
                  : ""}{" "}
                neste aparelho. Enviar ou resolver antes evita sobrepor registros.
              </span>
            </div>
          </div>
          <button
            type="button"
            onClick={() => goToPriorityStep("fila")}
            className="min-h-[34px] px-3 py-1.5 rounded-lg bg-amber-900 hover:bg-amber-950 text-white font-bold whitespace-nowrap shrink-0"
          >
            Ir para 01. Fila &amp; Saúde
          </button>
        </div>
      );
    }

    if (targetStep === "upload_pdfs" && (supabaseSchemaPending || appsScriptNeedsUpdate)) {
      return (
        <div className="rounded-xl border border-amber-300 bg-amber-50/90 px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs text-amber-950">
          <div className="flex items-start gap-2 min-w-0">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
            <div>
              <span className="font-bold">Verificação prévia antes dos PDFs: </span>
              <span>
                {supabaseSchemaPending
                  ? "há tabela/coluna pendente no SQL do Supabase. "
                  : ""}
                {appsScriptNeedsUpdate
                  ? `o Apps Script está na versão ${detectedAppsScriptVersion} (recomendado v2.15).`
                  : ""}
              </span>
            </div>
          </div>
          <button
            type="button"
            onClick={() =>
              goToPriorityStep(supabaseSchemaPending ? "fila" : "espelho_google")
            }
            className="min-h-[34px] px-3 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white font-bold whitespace-nowrap shrink-0"
          >
            {supabaseSchemaPending ? "Corrigir no Passo 01" : "Atualizar no Passo 05"}
          </button>
        </div>
      );
    }

    return null;
  };

  return (
    <div className="space-y-5">
      <header className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="space-y-1">
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Central de Sincronização
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            {isAdmin && isDesktop
              ? "Siga os passos em ordem de prioridade (01 a 05) para importar planilhas, enviar PDFs e espelhar na Planilha Google sem conflitos."
              : "Sincronização offline-first e fila de envio do dispositivo."}
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <PWAInstallButton />
          {userProfile && (
            <button
              type="button"
              onClick={() => void onSignOut()}
              className="min-h-[40px] px-3.5 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>Sair</span>
            </button>
          )}
        </div>
      </header>

      {/* Navegação sequencial por ordem de prioridade (Desktop Admin) */}
      {isAdmin && isDesktop && (
        <div className="space-y-3">
          <nav aria-label="Ordem de prioridade da sincronização">
            <div className="grid grid-cols-5 gap-1.5 p-1.5 rounded-2xl bg-slate-200/75 border border-slate-200">
              {prioritySteps.map((step) => {
                const isActive = activeStep === step.id;
                const doneRecord = cycleState.steps[step.id];
                const isDone = Boolean(doneRecord) && !step.hasAlert;
                const isRunning =
                  (step.id === "importar_excel" && step2Busy.busy) ||
                  (step.id === "upload_pdfs" && step3Busy.busy);
                return (
                  <button
                    key={step.id}
                    type="button"
                    onClick={() => goToPriorityStep(step.id)}
                    className={`min-h-[54px] px-3 py-2 rounded-xl text-left transition-colors flex items-center gap-2.5 ${
                      isActive
                        ? "bg-white text-slate-900 shadow-sm"
                        : "text-slate-600 hover:text-slate-900 hover:bg-white/50"
                    }`}
                  >
                    <span
                      className={`font-mono-tabular text-xs font-bold px-2 py-1 rounded-lg shrink-0 ${
                        isActive
                          ? "bg-[#176b4d] text-white"
                          : step.hasAlert
                            ? "bg-amber-200 text-amber-950"
                            : isDone
                              ? "bg-emerald-100 text-[#176b4d]"
                              : "bg-slate-200 text-slate-700"
                      }`}
                    >
                      {step.num}
                    </span>
                    <div className="min-w-0 flex-1">
                      <div className="text-xs font-bold truncate flex items-center gap-1.5">
                        <span className="truncate">{step.title}</span>
                        {isRunning ? (
                          <RefreshCw className="w-3.5 h-3.5 text-[#176b4d] animate-spin shrink-0" />
                        ) : step.hasAlert && !isActive ? (
                          <AlertTriangle className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                        ) : isDone ? (
                          <CheckCircle2 className="w-3.5 h-3.5 text-[#176b4d] shrink-0" />
                        ) : null}
                      </div>
                      <div className="text-[11px] text-slate-500 truncate">
                        {isRunning
                          ? "Em execução em 2º plano..."
                          : doneRecord?.skipped
                            ? "Sem uso neste ciclo"
                            : doneRecord && !step.hasAlert
                              ? `Concluído às ${new Date(doneRecord.completedAt).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })}`
                              : step.subtitle}
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          </nav>

          {/* Sinalização do ciclo / Finalização do processo */}
          {cycleState.finalizedAt ? (
            <section
              ref={completionBannerRef}
              aria-live="polite"
              className="rounded-2xl border border-emerald-300 bg-emerald-50 px-4 py-3.5 flex flex-wrap items-center justify-between gap-3"
            >
              <div className="flex items-start gap-3 min-w-0">
                <CheckCircle2 className="w-6 h-6 text-[#176b4d] shrink-0 mt-0.5" />
                <div className="space-y-0.5 min-w-0">
                  <div className="text-sm font-bold text-emerald-950 flex flex-wrap items-center gap-2">
                    <span>
                      {justFinalizedInSession
                        ? "Processo de Sincronização Finalizado!"
                        : "Último Processo de Sincronização Finalizado"}
                    </span>
                    <span className="text-xs font-mono-tabular font-semibold text-[#176b4d]">
                      · {new Date(cycleState.finalizedAt).toLocaleString("pt-BR")}
                    </span>
                  </div>
                  <p className="text-xs text-emerald-900">
                    {cycleState.finalSummary ||
                      "Todas as etapas necessárias do ciclo foram concluídas com sucesso."}
                  </p>
                  <p className="text-[11px] font-mono-tabular text-emerald-800/90">
                    Etapas:{" "}
                    {prioritySteps
                      .map((st) => {
                        const rec = cycleState.steps[st.id];
                        if (!rec) return `${st.num} pendente`;
                        return rec.skipped ? `${st.num} sem uso` : `${st.num} OK`;
                      })
                      .join(" · ")}
                  </p>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {activeStep !== "fila" && (
                  <button
                    type="button"
                    onClick={() => goToPriorityStep("fila")}
                    className="min-h-[36px] px-3 py-1.5 rounded-xl border border-emerald-300 bg-white hover:bg-emerald-100/60 text-xs font-bold text-emerald-950 whitespace-nowrap"
                  >
                    Voltar ao Passo 01
                  </button>
                )}
                <button
                  type="button"
                  onClick={handleResetSyncCycle}
                  className="min-h-[36px] px-3.5 py-1.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold whitespace-nowrap"
                >
                  Iniciar novo ciclo
                </button>
              </div>
            </section>
          ) : (
            <div className="rounded-2xl border border-slate-200 bg-white px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-2 text-slate-700 min-w-0">
                <span className="font-bold font-mono-tabular text-slate-900">
                  Ciclo atual: {completedStepsCount}/5 etapa(s)
                </span>
                <span className="text-slate-400">·</span>
                <span className="text-slate-600">
                  {activeStep === "espelho_google"
                    ? "Execute o espelho na Planilha Google para finalizar o processo completo."
                    : "O sinal de conclusão aparece automaticamente ao finalizar o Passo 05 (Planilha Google)."}
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {(activeStep === "importar_excel" ||
                  activeStep === "upload_pdfs" ||
                  activeStep === "saneamento") && (
                  <button
                    type="button"
                    onClick={() => handleToggleSkipStep(activeStep)}
                    className="min-h-[32px] px-3 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-[11px] font-semibold text-slate-700 whitespace-nowrap"
                  >
                    {cycleState.steps[activeStep]?.skipped
                      ? "Desmarcar etapa sem uso"
                      : "Sem arquivos/ajustes nesta etapa"}
                  </button>
                )}
                {completedStepsCount >= 1 && !hasStep1Blockers && (
                  <button
                    type="button"
                    onClick={() =>
                      finalizeSyncCycle(
                        "Ciclo finalizado manualmente pelo administrador sem pendências abertas.",
                      )
                    }
                    className="min-h-[32px] px-3 rounded-lg border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-[11px] font-bold text-[#176b4d] whitespace-nowrap"
                  >
                    Finalizar processo agora
                  </button>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* PASSO 02: Importação Excel & RNL2 (mantido montado quando visitado para não interromper execução em segundo plano) */}
      {isAdmin && isDesktop && visitedSteps.importar_excel && (
        <div className={activeStep === "importar_excel" ? "space-y-4" : "hidden"}>
          {renderPriorityGuardrailBanner("importar_excel")}
          <Suspense
            fallback={
              <div className="bg-white rounded-2xl border border-slate-200 p-6 text-center text-xs text-slate-500">
                Carregando importador Excel e RNL2...
              </div>
            }
          >
            <ExcelBatchImportTab
              responsavel={userProfile?.nome || getStoredResponsavelLog() || "Administrador"}
              isOnline={syncStatus.online}
              selosReferencia={selosReferencia}
              areas={areas}
              poligonaisPorArea={poligonaisPorArea}
              onBusyChange={(busy, label) => setStep2Busy({ busy, label })}
              onBatchSyncComplete={handleStep2BatchComplete}
              onGoToPdfUpload={() => goToPriorityStep("upload_pdfs")}
              onGoToConflictRecovery={() => {
                setSanitationTool("limpeza");
                setSyncSubTab("saneamento");
                window.setTimeout(() => {
                  conflictRecoveryRef.current?.scrollIntoView({
                    behavior: "smooth",
                    block: "start",
                  });
                }, 80);
              }}
            />
          </Suspense>
        </div>
      )}

      {/* PASSO 03: Envio em lote de Laudos PDF */}
      {isAdmin && isDesktop && visitedSteps.upload_pdfs && (
        <div className={activeStep === "upload_pdfs" ? "space-y-4" : "hidden"}>
          {renderPriorityGuardrailBanner("upload_pdfs")}

          {step2Busy.busy && (
            <div className="rounded-xl border border-amber-300 bg-amber-50/90 px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs text-amber-950">
              <div className="flex items-start gap-2 min-w-0">
                <RefreshCw className="w-4 h-4 text-amber-700 animate-spin shrink-0 mt-0.5" />
                <div>
                  <span className="font-bold">Etapa 02 em andamento em segundo plano: </span>
                  <span>
                    {step2Busy.label || "Importando planilhas Excel/RNL2."} Você pode selecionar a pasta de PDFs aqui sem cancelar a Etapa 02, mas aguarde ela concluir antes de iniciar o cruzamento/envio dos PDFs para não faltar CPFs ou selos.
                  </span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => goToPriorityStep("importar_excel")}
                className="min-h-[34px] px-3 py-1.5 rounded-lg bg-amber-900 hover:bg-amber-950 text-white font-bold whitespace-nowrap shrink-0"
              >
                Ver progresso da 02
              </button>
            </div>
          )}

          {/* Barra compacta de uso do Google Drive associado à conta */}
          <div className="rounded-2xl border border-slate-200 bg-white px-4 py-3 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 text-slate-700 min-w-0 flex-wrap">
                <HardDrive className="w-4 h-4 text-[#176b4d] shrink-0" />
                <span>
                  <strong>Google Drive{driveUsage?.accountEmail ? ` (${driveUsage.accountEmail})` : ""}:</strong>{" "}
                  {driveUsage
                    ? driveUsage.unlimitedStorage
                      ? `${formatStorageBytes(driveUsage.storageUsedBytes)} usados (Workspace ilimitado) · Pasta de laudos: ${driveUsage.pdfFilesCount.toLocaleString("pt-BR")} arquivo(s) (${formatStorageBytes(driveUsage.pdfFilesBytes)})`
                      : driveUsage.storageLimitBytes
                        ? `${formatStorageBytes(driveUsage.storageUsedBytes)} / ${formatStorageBytes(driveUsage.storageLimitBytes)} (${(driveUsage.percentUsed ?? 0).toFixed(1).replace(".", ",")}%) · Pasta de laudos: ${driveUsage.pdfFilesCount.toLocaleString("pt-BR")} arquivo(s) (${formatStorageBytes(driveUsage.pdfFilesBytes)})`
                        : `Pasta de laudos: ${driveUsage.pdfFilesCount.toLocaleString("pt-BR")} arquivo(s) (${formatStorageBytes(driveUsage.pdfFilesBytes)})`
                    : syncStatus.online
                      ? driveUsageLoading
                        ? "Consultando espaço no Google Drive..."
                        : driveUsageError || "Clique em Atualizar para consultar o uso do Drive."
                      : "Offline"}
                </span>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {driveUsage?.folderUrl && (
                  <a
                    href={driveUsage.folderUrl}
                    target="_blank"
                    rel="noreferrer"
                    className="min-h-[30px] px-2.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-[11px] font-semibold text-slate-700 inline-flex items-center gap-1"
                  >
                    <ExternalLink className="w-3 h-3" />
                    <span>Abrir pasta</span>
                  </a>
                )}
                <button
                  type="button"
                  disabled={driveUsageLoading || !syncStatus.online}
                  onClick={() => void handleRefreshDriveUsage()}
                  className="min-h-[30px] px-2.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-60 text-[11px] font-semibold text-slate-700 inline-flex items-center gap-1"
                >
                  <RefreshCw className={`w-3 h-3 ${driveUsageLoading ? "animate-spin" : ""}`} />
                  <span>Atualizar Drive</span>
                </button>
              </div>
            </div>
            {driveUsage?.percentUsed !== null && driveUsage?.percentUsed !== undefined && (
              <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                <div
                  className={`h-full rounded-full transition-all ${
                    driveUsage.status === "critico"
                      ? "bg-red-600"
                      : driveUsage.status === "atencao"
                        ? "bg-amber-500"
                        : "bg-[#176b4d]"
                  }`}
                  style={{ width: `${Math.min(100, Math.max(2, driveUsage.percentUsed))}%` }}
                />
              </div>
            )}
          </div>

          <div className="bg-white rounded-2xl border border-slate-200 px-4 py-3 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="text-sm sm:text-base font-bold text-slate-900">
                03. Envio de Laudos PDF (após Planilhas Excel &amp; CPFs)
              </h2>
              <p className="text-xs text-slate-500">
                Cruza os PDFs das OS com os CPFs e selos importados no Passo 02 e grava os links no Drive e Supabase.
              </p>
            </div>
            <button
              type="button"
              onClick={() => goToPriorityStep("saneamento")}
              className="min-h-[36px] px-3.5 py-1.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <span>Avançar para 04. Saneamento</span>
              <ArrowRight className="w-3.5 h-3.5" />
            </button>
          </div>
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
              onBusyChange={(busy, label) => setStep3Busy({ busy, label })}
              onRefreshData={handleStep3PdfRefresh}
            />
          </Suspense>
        </div>
      )}

      {/* PASSO 04: Saneamento & Ajustes pós-importação */}
      {isAdmin && isDesktop && visitedSteps.saneamento && (
        <div className={activeStep === "saneamento" ? "space-y-4" : "hidden"}>
          {renderPriorityGuardrailBanner("saneamento")}

          <div className="bg-white rounded-2xl border border-slate-200 p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h2 className="text-sm sm:text-base font-bold text-slate-900">
                  04. Saneamento e Ajustes (após Excel e PDFs)
                </h2>
                <p className="text-xs text-slate-500">
                  Audite duplicados, limpe selos criados indevidamente, padronize numerações e ajuste metas antes de espelhar no Google Sheets.
                </p>
              </div>
              <button
                type="button"
                onClick={() => goToPriorityStep("espelho_google")}
                className="min-h-[36px] px-3.5 py-1.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
              >
                <span>Avançar para 05. Planilha Google</span>
                <ArrowRight className="w-3.5 h-3.5" />
              </button>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-1.5 p-1 rounded-xl bg-slate-100">
              <button
                type="button"
                onClick={() => setSanitationTool("limpeza")}
                className={`min-h-[38px] px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-colors whitespace-nowrap ${
                  sanitationTool === "limpeza"
                    ? "bg-white text-slate-900 shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                <Database className="w-3.5 h-3.5 text-[#176b4d] shrink-0" />
                <span>Duplicados &amp; Limpeza</span>
              </button>
              <button
                type="button"
                onClick={() => setSanitationTool("padronizar_selos")}
                className={`min-h-[38px] px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-colors whitespace-nowrap ${
                  sanitationTool === "padronizar_selos"
                    ? "bg-white text-[#176b4d] shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                <GitMerge className="w-3.5 h-3.5 text-[#176b4d] shrink-0" />
                <span>Padronizar Selos</span>
              </button>
              <button
                type="button"
                onClick={() => setSanitationTool("previstos")}
                className={`min-h-[38px] px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-colors whitespace-nowrap ${
                  sanitationTool === "previstos"
                    ? "bg-white text-blue-800 shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                <Layers className="w-3.5 h-3.5 text-blue-700 shrink-0" />
                <span>Qtd. Prevista</span>
              </button>
              <button
                type="button"
                onClick={() => setSanitationTool("mapa_regiao")}
                className={`min-h-[38px] px-3 rounded-lg text-xs font-bold flex items-center justify-center gap-1.5 transition-colors whitespace-nowrap ${
                  sanitationTool === "mapa_regiao"
                    ? "bg-white text-[#176b4d] shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                <MapIcon className="w-3.5 h-3.5 text-[#176b4d] shrink-0" />
                <span>Mapa da Região</span>
              </button>
            </div>
          </div>

          {sanitationTool === "previstos" ? (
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
                onRefreshData={() =>
                  handleStep4SanitationRefresh("Quantidades previstas atualizadas")
                }
              />
            </Suspense>
          ) : sanitationTool === "padronizar_selos" ? (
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
                onRefreshData={() =>
                  handleStep4SanitationRefresh("Padronização de selos concluída")
                }
              />
            </Suspense>
          ) : sanitationTool === "mapa_regiao" ? (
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
                onRefreshData={() =>
                  handleStep4SanitationRefresh("Mapa da Região atualizado")
                }
              />
            </Suspense>
          ) : (
            <div className="space-y-4">
              {/* Auditoria e Limpeza Automática de Duplicados */}
              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="space-y-1 min-w-0">
                    <h3 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2 flex-wrap">
                      <Database className="w-4 h-4 text-[#176b4d] shrink-0" />
                      <span>Auditoria e Limpeza de Duplicados (Serviços)</span>
                      {dedupAudit && (
                        <span className="text-xs font-mono-tabular font-semibold text-slate-600">
                          {dedupAudit.servicosPlan.duplicateRowsToDelete > 0
                            ? `· ${dedupAudit.servicosPlan.duplicateRowsToDelete.toLocaleString("pt-BR")} duplicado(s)`
                            : "· Base limpa (0 duplicados)"}
                        </span>
                      )}
                    </h3>
                    <p className="text-xs text-slate-500">
                      Detecta e remove serviços duplicados (Planilha Google × Excel ou reenvios) preservando todas as medições de Adição e Supressão.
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
                  <div className="rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2.5 text-xs text-slate-700 flex items-center gap-2">
                    <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d] shrink-0" />
                    <span>{dedupProgress}</span>
                  </div>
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

                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs font-mono-tabular">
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
                    </div>

                    {dedupAudit.sealAudit.duplicateGroups.length > 0 && (
                      <div className="rounded-xl border border-amber-200 bg-amber-50/70 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
                        <span>
                          Encontrados também{" "}
                          <strong>{dedupAudit.sealAudit.duplicateGroups.length}</strong> selo(s) repetido(s) no cadastro da aba Selos.
                        </span>
                        <button
                          type="button"
                          onClick={() => setSanitationTool("padronizar_selos")}
                          className="min-h-[32px] px-3 rounded-lg bg-amber-900 hover:bg-amber-950 text-white text-xs font-bold shrink-0"
                        >
                          Abrir Padronizar Selos
                        </button>
                      </div>
                    )}

                    {dedupAudit.servicosPlan.sealSamples.length > 0 && (
                      <div className="rounded-xl border border-slate-200 overflow-hidden">
                        <div className="bg-slate-50 px-3.5 py-2 text-[11px] font-bold text-slate-600 flex items-center justify-between">
                          <span>Selos afetados ({dedupAudit.servicosPlan.affectedSealsCount})</span>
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
                                {" · "}
                                <span className="text-red-700 font-bold">remove {sample.deleteCount}</span>
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    )}

                    {(dedupAudit.servicosPlan.duplicateRowsToDelete > 0 ||
                      dedupAudit.servicosPlan.normalizationFixesCount > 0) && (
                      <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => setShowDedupSql((v) => !v)}
                          className="min-h-[36px] px-3 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
                        >
                          {showDedupSql ? "Ocultar SQL" : "Ver SQL de limpeza (Supabase)"}
                        </button>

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

                    {showDedupSql && (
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

              {/* Recuperação de Checklist & Limpeza de Selos criados por Excel */}
              <section
                ref={conflictRecoveryRef}
                className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3"
              >
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div className="space-y-1 min-w-0">
                    <h3 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2 flex-wrap">
                      <RotateCcw className="w-4 h-4 text-amber-700 shrink-0" />
                      <span>Limpar Selos Auto-Criados do Excel</span>
                      {conflictScan && (
                        <span className="text-xs font-mono-tabular font-semibold text-slate-600">
                          {conflictScan.totalCandidates > 0
                            ? `· ${conflictScan.totalCandidates.toLocaleString("pt-BR")} selo(s) detectado(s)`
                            : "· Nenhum pendente de limpeza"}
                        </span>
                      )}
                    </h3>
                    <p className="text-xs text-slate-600 max-w-3xl">
                      Detecta selos em andamento gerados em lote por planilhas ou vínculos de OS sem histórico de campo (e áreas &quot;Sem construtora&quot;) preservando CPFs, serviços, selos finalizados, links de PDF no catálogo e registros de campo.
                    </p>
                  </div>

                  <button
                    type="button"
                    disabled={conflictScanning || conflictCleaning}
                    onClick={() => void handleScanConflictRecovery()}
                    className="min-h-[38px] px-3.5 rounded-xl bg-amber-800 hover:bg-amber-900 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5 shrink-0"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${conflictScanning ? "animate-spin" : ""}`} />
                    <span>
                      {conflictScanning ? "Analisando..." : "Analisar selos auto-criados"}
                    </span>
                  </button>
                </div>

                <label className="inline-flex items-start gap-2 text-xs text-slate-700 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    disabled={conflictScanning || conflictCleaning}
                    checked={conflictIncludePdfLinked}
                    onChange={(e) => handleToggleConflictIncludePdfLinked(e.target.checked)}
                    className="mt-0.5 h-4 w-4 rounded border-slate-300 text-amber-700 focus:ring-amber-700"
                  />
                  <span>
                    Incluir selos de lote em massa com <strong>PDF (OS)</strong> vinculado, mas{" "}
                    <strong>sem registro de campo</strong> (preserva o link do PDF em{" "}
                    <span className="font-mono-tabular">moradores_cpf</span>; nunca remove selos com pendência, legado ou histórico de campo).
                  </span>
                </label>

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
                      Limpeza concluída:{" "}
                      {conflictCleanupSummary.softDeletedSelosCount.toLocaleString("pt-BR")} selo(s) indevido(s) removido(s),{" "}
                      {conflictCleanupSummary.deletedAreasCount} área(s) &quot;Sem construtora&quot; e{" "}
                      {conflictCleanupSummary.deletedPoligonaisCount} poligonal(is) vazia(s) removida(s).
                    </div>
                    <div className="text-[11px] font-mono-tabular">
                      CPFs preservados ({conflictCleanupSummary.relinkedMoradoresCount} revinculado(s), {conflictCleanupSummary.unlinkedMoradoresCount} no catálogo) · PDFs OS preservados ({conflictCleanupSummary.preservedPdfUrlsCount}) · Serviços preservados ({conflictCleanupSummary.relinkedServicosCount} revinculado(s), {conflictCleanupSummary.unlinkedServicosCount} desvinculado(s)).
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
                    {conflictScan.hiddenPdfLinkedCountOnSelectedDates > 0 && !conflictScan.includePdfLinked && (
                      <div className="rounded-xl border border-amber-200 bg-amber-50/85 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
                        <span>
                          Existem ainda{" "}
                          <strong className="font-mono-tabular">
                            {conflictScan.hiddenPdfLinkedCountOnSelectedDates.toLocaleString("pt-BR")}
                          </strong>{" "}
                          selo(s) em andamento nesta data com PDF (OS) vinculado e sem histórico de campo.
                        </span>
                        <button
                          type="button"
                          onClick={() => handleToggleConflictIncludePdfLinked(true)}
                          className="min-h-[32px] px-3 rounded-lg bg-amber-900 hover:bg-amber-950 text-white text-xs font-bold shrink-0"
                        >
                          Incluir selos c/ PDF OS
                        </button>
                      </div>
                    )}

                    {conflictScan.detectedBulkDateStats.length > 0 && (
                      <div className="flex flex-wrap items-center gap-2 text-xs">
                        <span className="font-semibold text-slate-700">Datas com lotes em massa:</span>
                        {conflictScan.detectedBulkDateStats.map((stat) => {
                          const active = conflictScan.selectedTargetDates.includes(stat.date);
                          const displayCount = conflictScan.includePdfLinked
                            ? stat.count
                            : stat.withoutPdfCount;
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
                              {formatIsoBrShort(stat.date)} ({displayCount}
                              {stat.withPdfCount > 0 ? ` · ${stat.withPdfCount} c/ OS` : ""})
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
                              <div className="text-[11px] text-amber-900 font-sans">Selos em lote detectados</div>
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
                              <div className="text-[11px] text-emerald-900 font-sans">
                                {conflictScan.includePdfLinked
                                  ? "Protegidos (campo / pendência)"
                                  : "Protegidos (campo / PDF / legado)"}
                              </div>
                              <div className="text-sm font-bold text-[#176b4d]">
                                {(conflictScan.totalActiveSelos - conflictScan.totalCandidates).toLocaleString("pt-BR")}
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
                                      Limpar {selectedSelosCount.toLocaleString("pt-BR")} selo(s) selecionado(s)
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
                                        <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-500 font-mono-tabular">
                                          {g.isSemConstrutora && (
                                            <span className="font-sans font-semibold text-red-800">
                                              {g.canonicalAreaMatch
                                                ? `Sem construtora (duplicata de "${g.canonicalAreaMatch}")`
                                                : "Sem construtora"}
                                            </span>
                                          )}
                                          {!g.isSemConstrutora && g.hasPoligonalOverlapWithOfficial && (
                                            <span className="font-sans font-semibold text-amber-900">
                                              Duplicado de poligonal
                                            </span>
                                          )}
                                          <span>
                                            Pol.: {g.poligonais.join(", ") || "1"} · Início:{" "}
                                            {g.dataInicioDates.map(formatIsoBrShort).join(", ")} · Base mantida: {g.existingOfficialCount}
                                            {g.pdfLinkedCount > 0
                                              ? ` · ${g.pdfLinkedCount} c/ PDF OS (salvo no catálogo)`
                                              : ""}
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

              {/* Recuperação de alterações de campo no histórico do Supabase */}
              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="flex items-start gap-2.5 min-w-0">
                    <History className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
                    <div className="space-y-0.5 min-w-0">
                      <h3 className="text-sm sm:text-base font-bold text-slate-900">
                        Recuperar alterações de campo (Histórico Supabase)
                      </h3>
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
                    {showRecoverySection ? "Recolher" : "Expandir histórico"}
                  </button>
                </div>

                {showRecoverySection && (
                  <div className="space-y-3 pt-1">
                    <div>
                      <button
                        type="button"
                        disabled={
                          scanningRecovery ||
                          restoringRecovery ||
                          !supabaseReady ||
                          !syncStatus.online
                        }
                        onClick={() => void handleScanFieldRecovery()}
                        className="min-h-[40px] px-4 py-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-2 shrink-0"
                      >
                        <RefreshCw
                          className={`w-3.5 h-3.5 ${scanningRecovery ? "animate-spin" : ""}`}
                        />
                        <span>
                          {scanningRecovery
                            ? "Consultando histórico..."
                            : "Buscar alterações no histórico"}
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
                              Se as edições foram feitas no celular sem internet ou deram erro antes de sincronizar, abra a aba <strong>Sync no próprio celular</strong>.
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
                                <RotateCcw
                                  className={`w-3.5 h-3.5 ${restoringRecovery ? "animate-spin" : ""}`}
                                />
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

                                    <div className="text-xs text-amber-900 font-medium">
                                      {diff.reasons.join(" · ")}
                                    </div>

                                    <div className="text-xs text-slate-600 grid grid-cols-1 sm:grid-cols-2 gap-1 pt-0.5">
                                      <div>
                                        <span className="font-semibold text-slate-700">
                                          Vai restaurar:{" "}
                                        </span>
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
                  </div>
                )}
              </section>
            </div>
          )}
        </div>
      )}

      {/* PASSO 05: Espelho Final na Planilha Google & Apps Script */}
      {isAdmin && isDesktop && visitedSteps.espelho_google && (
        <div className={activeStep === "espelho_google" ? "space-y-4" : "hidden"}>
          {renderPriorityGuardrailBanner("espelho_google")}

          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex flex-wrap items-start justify-between gap-3">
              <div className="space-y-1 min-w-0">
                <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
                  <FileSpreadsheet className="w-5 h-5 text-[#176b4d] shrink-0" />
                  <span>05. Planilha Google Oficial (Passo Final)</span>
                </h2>
                <p className="text-xs text-slate-600 max-w-3xl">
                  Execute este passo <strong>por último</strong>, depois de importar Excel/RNL2, enviar PDFs e concluir o saneamento. O <strong>Supabase prevalece sempre</strong> e atualiza a aba Selos/Áreas e todas as abas <strong>&quot;Local - ...&quot;</strong>.
                </p>
              </div>

              <button
                type="button"
                disabled={pushingToSheets || migrating || !supabaseReady || !syncStatus.online}
                onClick={() => void handlePushSupabaseToGoogleSheets()}
                className="min-h-[42px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs sm:text-sm font-bold inline-flex items-center gap-2 shrink-0"
              >
                <UploadCloud
                  className={`w-4 h-4 shrink-0 ${pushingToSheets ? "animate-pulse" : ""}`}
                />
                <span>
                  {pushingToSheets
                    ? "Atualizando Planilha Google..."
                    : "Corrigir Planilha Google (Supabase prevalece)"}
                </span>
              </button>
            </div>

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
                <div className="font-bold flex items-center gap-1.5">
                  <CheckCircle2 className="w-4 h-4 text-[#176b4d] shrink-0" />
                  <span>
                    Planilha Google corrigida pelo Supabase ({pushSheetsSummary.versaoScript || "v2.15+"}) — Processo finalizado!
                  </span>
                </div>
                <div className="font-mono-tabular grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2">
                  <div>Selos corrigidos: {pushSheetsSummary.stats.selosUpdated}</div>
                  <div>Selos criados: {pushSheetsSummary.stats.selosCreated}</div>
                  <div>Selos removidos: {pushSheetsSummary.stats.selosDeleted}</div>
                  <div>
                    Áreas atualizadas:{" "}
                    {pushSheetsSummary.stats.areasUpdated + pushSheetsSummary.stats.areasCreated}
                  </div>
                  <div>Abas Local atualizadas: {pushSheetsSummary.stats.locationTabsSynced}</div>
                  <div>Novas abas Local criadas: {pushSheetsSummary.stats.locationTabsCreated}</div>
                </div>
                <p className="text-[11px] font-medium text-[#176b4d] pt-1">
                  Sinalização concluída: todas as alterações do Supabase e das abas &quot;Local - ...&quot; já estão gravadas.
                </p>
              </div>
            )}

            <details className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-3">
              <summary className="cursor-pointer text-xs font-bold text-slate-700 select-none">
                Contingência: puxar dados da Planilha Google para o App (use apenas se a planilha estiver mais atualizada que o Supabase)
              </summary>
              <div className="space-y-3 pt-2">
                <p className="text-[11px] text-amber-950 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">
                  Atenção: não execute esta importação antes de limpar selos antigos ou se houver dados mais novos no Excel/RNL2, pois a Planilha Google pode conter registros desatualizados.
                </p>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    disabled={migrating || pushingToSheets || !supabaseReady || !syncStatus.online}
                    onClick={() => void runGoogleSheetsImport(true)}
                    className="min-h-[38px] px-3.5 py-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 shrink-0 ${migrating ? "animate-spin" : ""}`} />
                    <span>
                      {migrating
                        ? "Atualizando da planilha..."
                        : "Atualizar App pela Planilha Google (Oficial)"}
                    </span>
                  </button>
                  <button
                    type="button"
                    disabled={migrating || pushingToSheets || !supabaseReady || !syncStatus.online}
                    onClick={() => void runGoogleSheetsImport(false)}
                    className="min-h-[38px] px-3.5 py-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5"
                  >
                    <Database className="w-3.5 h-3.5 text-slate-600" />
                    <span>
                      {migrating ? "Importando..." : "Importar tudo (inclui Serviços Selos)"}
                    </span>
                  </button>
                </div>

                {migrationProgress && (
                  <div className="rounded-xl bg-white border border-slate-200 px-3.5 py-2.5 text-xs text-slate-700 flex items-center gap-2">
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
            </details>

            <AppsScriptHelperCard
              gasUrl={gasBackupUrl || DEFAULT_GAS_URL}
              isOnline={syncStatus.online}
              needsScriptUpdate={appsScriptNeedsUpdate}
              onUpdateGasUrl={(nextUrl) => onUpdateGasBackupUrl(nextUrl)}
              onScriptValidated={(parserVersion, detectedVer) => {
                if (detectedVer) setDetectedAppsScriptVersion(detectedVer);
                onAppsScriptValidated?.(parserVersion);
              }}
            />
          </section>
        </div>
      )}

      {/* PASSO 01 (ou visualização única Mobile / Operador): Fila, Conflitos e Saúde */}
      {(activeStep === "fila" || !isAdmin || !isDesktop) && (
        <div className="space-y-4">
          {/* Painel de Prontidão & Ação Única (Passo 01) */}
          {isAdmin && isDesktop && (
            <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="space-y-0.5 min-w-0">
                  <h2 className="text-sm sm:text-base font-bold text-slate-900">
                    01. Preparar Base antes de Importar
                  </h2>
                  <p className="text-xs text-slate-500">
                    Envia a fila pendente deste aparelho, confere o banco Supabase/Vercel e testa a conexão do Apps Script &amp; Drive em uma única etapa.
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  <button
                    type="button"
                    disabled={preparingStep1 || syncStatus.syncing || healthLoading}
                    onClick={() => void handlePrepareAllStep1()}
                    className="min-h-[40px] px-4 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-2 whitespace-nowrap"
                  >
                    <RefreshCw
                      className={`w-3.5 h-3.5 ${preparingStep1 ? "animate-spin" : ""}`}
                    />
                    <span>
                      {preparingStep1
                        ? "Sincronizando e verificando..."
                        : "Sincronizar e Verificar Tudo"}
                    </span>
                  </button>
                  <button
                    type="button"
                    onClick={() => goToPriorityStep("importar_excel")}
                    className="min-h-[40px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold inline-flex items-center gap-1.5 whitespace-nowrap"
                  >
                    <span>Ir para 02. Planilhas</span>
                    <ArrowRight className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>

              {prepareStep1Summary && (
                <div
                  className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium ${
                    hasStep1Blockers || supabaseSchemaPending || Boolean(appsScriptCheckError)
                      ? "border-amber-200 bg-amber-50 text-amber-950"
                      : "border-emerald-200 bg-emerald-50 text-emerald-950"
                  }`}
                >
                  {prepareStep1Summary}
                  {appsScriptCheckError ? ` (${appsScriptCheckError})` : ""}
                </div>
              )}
            </section>
          )}

          {/* Barra única de Status + Conta (grid estruturado sem cards duplicados) */}
          <div className="bg-white rounded-2xl border border-slate-200 grid grid-cols-1 md:grid-cols-3 divide-y md:divide-y-0 md:divide-x divide-slate-100">
            <div className="p-4 space-y-1">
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

            <div className="p-4 space-y-1">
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

            <div className="p-4 space-y-1">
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
                      userProfile.role === "administrador"
                        ? "Administrador"
                        : "Operador de campo"
                    }`
                  : "Defina VITE_SUPABASE_URL e VITE_SUPABASE_ANON_KEY para RLS"}
              </div>
            </div>
          </div>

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
                onClick={() => void handleManualOutboxSync()}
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

            {manualSyncFinishedAt && outbox.length === 0 && conflictItems.length === 0 && (
              <div className="rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs font-semibold text-emerald-950 flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 text-[#176b4d] shrink-0" />
                <span>
                  Sincronização da fila finalizada às{" "}
                  <span className="font-mono-tabular">
                    {new Date(manualSyncFinishedAt).toLocaleTimeString("pt-BR")}
                  </span>
                  . Nenhuma pendência restante.
                </span>
              </div>
            )}

            {outbox.length === 0 ? (
              <div className="py-6 text-center space-y-2">
                <CheckCircle2 className="w-7 h-7 text-[#176b4d] mx-auto" />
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
                        <span className="text-[11px] font-mono-tabular text-slate-500">
                          · {item.status}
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

          {/* Monitor compacto: Atualizações Vercel + Saúde do Supabase + Google Drive */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="space-y-1">
                <h2 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2 flex-wrap">
                  <ShieldCheck className="w-4 h-4 text-[#176b4d] shrink-0" />
                  <span>Saúde do Sistema (Vercel + Supabase + Google Drive{detectedAppsScriptVersion ? ` · ${detectedAppsScriptVersion}` : ""})</span>
                  {healthSnapshot && (
                    <span
                      className={`text-xs font-bold ${
                        healthSnapshot.vercel.status === "desatualizado" ||
                        healthSnapshot.supabase.pendingActions.length > 0 ||
                        healthSnapshot.supabase.errorMessage ||
                        driveUsage?.status === "critico"
                          ? "text-amber-800"
                          : "text-[#176b4d]"
                      }`}
                    >
                      ·{" "}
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
                    Supabase:{" "}
                    {supabaseStorage
                      ? `${supabaseStorage.usedMb.toFixed(1).replace(".", ",")}/${supabaseStorage.limitMb} MB (${supabaseStorage.percentUsed.toFixed(1).replace(".", ",")}%)`
                      : `${healthSnapshot.supabase.selosWithPdfCount}/${healthSnapshot.supabase.selosCount} selos c/ PDF`}{" "}
                    ·{" "}
                    {healthSnapshot.supabase.moradoresWithCpfCount} moradores c/ CPF
                    {driveUsage
                      ? driveUsage.storageLimitBytes
                        ? ` · Drive: ${formatStorageBytes(driveUsage.storageUsedBytes)}/${formatStorageBytes(driveUsage.storageLimitBytes)} (${(driveUsage.percentUsed ?? 0).toFixed(1).replace(".", ",")}%) · ${driveUsage.pdfFilesCount} PDF(s)`
                        : ` · Drive: ${driveUsage.pdfFilesCount} PDF(s) (${formatStorageBytes(driveUsage.pdfFilesBytes)})`
                      : ""}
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
                  disabled={healthLoading || driveUsageLoading}
                  onClick={() => void handleRunHealthCheck()}
                  className="min-h-[36px] px-3.5 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 disabled:opacity-50 text-xs font-bold text-slate-700 inline-flex items-center gap-1.5"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${healthLoading || driveUsageLoading ? "animate-spin" : ""}`} />
                  <span>{healthLoading || driveUsageLoading ? "Verificando..." : "Verificar"}</span>
                </button>
              </div>
            </div>

            {healthSnapshot &&
              (showMonitorDetails ||
                healthSnapshot.vercel.status === "desatualizado" ||
                healthSnapshot.supabase.pendingActions.length > 0 ||
                Boolean(healthSnapshot.supabase.errorMessage) ||
                driveUsage?.status === "atencao" ||
                driveUsage?.status === "critico") && (
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-3 text-xs pt-1">
                  {/* Vercel / Build */}
                  <div
                    className={`rounded-xl border p-3.5 space-y-2 ${
                      healthSnapshot.vercel.status === "desatualizado"
                        ? "border-amber-300 bg-amber-50/80"
                        : "border-slate-200 bg-slate-50/60"
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-900">Frontend / Vercel (PWA)</span>
                      <span
                        className={`text-[11px] font-bold ${
                          healthSnapshot.vercel.status === "desatualizado"
                            ? "text-amber-900"
                            : healthSnapshot.vercel.status === "erro_verificacao"
                              ? "text-slate-600"
                              : "text-[#176b4d]"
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

                  {/* Supabase */}
                  <div
                    className={`rounded-xl border p-3.5 space-y-2 ${
                      healthSnapshot.supabase.pendingActions.length > 0 ||
                      healthSnapshot.supabase.errorMessage
                        ? "border-amber-300 bg-amber-50/80"
                        : "border-slate-200 bg-slate-50/60"
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-900">Banco Supabase (Schema &amp; Uso)</span>
                      <span
                        className={`text-[11px] font-bold ${
                          healthSnapshot.supabase.pendingActions.length > 0 ||
                          healthSnapshot.supabase.errorMessage
                            ? "text-amber-900"
                            : "text-[#176b4d]"
                        }`}
                      >
                        {healthSnapshot.supabase.pendingActions.length > 0 ||
                        healthSnapshot.supabase.errorMessage
                          ? "Ação pendente"
                          : "Esquema em dia"}
                      </span>
                    </div>
                    {supabaseStorage && (
                      <div className="space-y-1">
                        <div className="flex items-center justify-between text-[11px] font-mono-tabular text-slate-700">
                          <span>
                            {supabaseStorage.usedMb.toFixed(1).replace(".", ",")} /{" "}
                            {supabaseStorage.limitMb} MB
                          </span>
                          <strong>
                            {supabaseStorage.percentUsed.toFixed(1).replace(".", ",")}%
                          </strong>
                        </div>
                        <div className="h-1.5 w-full rounded-full bg-slate-200 overflow-hidden">
                          <div
                            className={`h-full rounded-full ${
                              supabaseStorage.status === "critico"
                                ? "bg-red-600"
                                : supabaseStorage.status === "atencao"
                                  ? "bg-amber-500"
                                  : "bg-[#176b4d]"
                            }`}
                            style={{
                              width: `${Math.min(100, Math.max(2, supabaseStorage.percentUsed))}%`,
                            }}
                          />
                        </div>
                      </div>
                    )}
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
                        areas.rnl2_coluna_a:{" "}
                        <strong>
                          {healthSnapshot.supabase.hasRnl2ColunaAColumn ? "OK" : "Falta"}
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

                  {/* Google Drive da conta associada */}
                  <div
                    className={`rounded-xl border p-3.5 space-y-2 ${
                      driveUsage?.status === "critico"
                        ? "border-red-300 bg-red-50/80"
                        : driveUsage?.status === "atencao"
                          ? "border-amber-300 bg-amber-50/80"
                          : "border-slate-200 bg-slate-50/60"
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-900">Google Drive da Conta</span>
                      <span
                        className={`text-[11px] font-bold ${
                          driveUsage?.status === "critico"
                            ? "text-red-800"
                            : driveUsage?.status === "atencao"
                              ? "text-amber-900"
                              : driveUsage
                                ? "text-[#176b4d]"
                                : "text-slate-500"
                        }`}
                      >
                        {driveUsageLoading
                          ? "Verificando..."
                          : driveUsage?.unlimitedStorage
                            ? "Ilimitado"
                            : driveUsage?.percentUsed !== null && driveUsage?.percentUsed !== undefined
                              ? `${driveUsage.percentUsed.toFixed(1).replace(".", ",")}% usado`
                              : driveUsage
                                ? "Pasta ativa"
                                : "Não consultado"}
                      </span>
                    </div>

                    {driveUsage ? (
                      <>
                        {driveUsage.percentUsed !== null && (
                          <div className="space-y-1">
                            <div className="flex items-center justify-between text-[11px] font-mono-tabular text-slate-700">
                              <span>
                                {formatStorageBytes(driveUsage.storageUsedBytes)} /{" "}
                                {formatStorageBytes(driveUsage.storageLimitBytes)}
                              </span>
                              <span>
                                Livre:{" "}
                                {formatStorageBytes(
                                  Math.max(
                                    0,
                                    (driveUsage.storageLimitBytes ?? 0) -
                                      (driveUsage.storageUsedBytes ?? 0),
                                  ),
                                )}
                              </span>
                            </div>
                            <div className="h-1.5 w-full rounded-full bg-slate-200 overflow-hidden">
                              <div
                                className={`h-full rounded-full ${
                                  driveUsage.status === "critico"
                                    ? "bg-red-600"
                                    : driveUsage.status === "atencao"
                                      ? "bg-amber-500"
                                      : "bg-[#176b4d]"
                                }`}
                                style={{
                                  width: `${Math.min(100, Math.max(2, driveUsage.percentUsed))}%`,
                                }}
                              />
                            </div>
                          </div>
                        )}

                        <div className="grid grid-cols-1 gap-1 text-[11px] text-slate-700 font-mono-tabular">
                          {driveUsage.accountEmail && (
                            <div className="truncate font-sans">
                              Conta: <strong>{driveUsage.accountEmail}</strong>
                            </div>
                          )}
                          <div>
                            Laudos na pasta:{" "}
                            <strong>
                              {driveUsage.pdfFilesCount.toLocaleString("pt-BR")}
                              {driveUsage.folderScanTruncated ? "+" : ""} PDF(s) ·{" "}
                              {formatStorageBytes(driveUsage.pdfFilesBytes)}
                            </strong>
                          </div>
                          {driveUsage.unlimitedStorage && (
                            <div>
                              Uso total na conta:{" "}
                              <strong>{formatStorageBytes(driveUsage.storageUsedBytes)}</strong>
                            </div>
                          )}
                        </div>

                        {driveUsage.source === "folder_fallback" && (
                          <p className="text-[11px] text-amber-900">
                            Mostrando apenas a pasta de laudos. Para exibir também a cota total (GB usados/limite) da conta Google, copie o Apps Script atualizado no Passo 05 e publique Nova versão.
                          </p>
                        )}

                        {driveUsage.folderUrl && (
                          <a
                            href={driveUsage.folderUrl}
                            target="_blank"
                            rel="noreferrer"
                            className="min-h-[32px] px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-[11px] font-bold text-slate-800 inline-flex items-center gap-1.5"
                          >
                            <ExternalLink className="w-3.5 h-3.5" />
                            <span>Abrir pasta no Google Drive</span>
                          </a>
                        )}
                      </>
                    ) : (
                      <div className="text-[11px] text-slate-600 space-y-2">
                        <p>
                          {driveUsageError ||
                            "Consulte o espaço total da conta Google e o tamanho acumulado dos PDFs."}
                        </p>
                        <button
                          type="button"
                          disabled={driveUsageLoading || !syncStatus.online}
                          onClick={() => void handleRefreshDriveUsage()}
                          className="min-h-[32px] px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-[11px] font-bold text-slate-800 inline-flex items-center gap-1.5"
                        >
                          <RefreshCw className={`w-3 h-3 ${driveUsageLoading ? "animate-spin" : ""}`} />
                          <span>Consultar Drive agora</span>
                        </button>
                      </div>
                    )}
                  </div>
                </div>
              )}
          </section>
        </div>
      )}
    </div>
  );
};
