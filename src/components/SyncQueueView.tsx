import React, { Suspense, lazy, useEffect, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Clock,
  CloudOff,
  Copy,
  Database,
  FileDown,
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
  testGasConnection,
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
  onSyncNow: () => Promise<void>;
  onRemoveItem: (clientOpId: string) => Promise<void>;
  onOpenConflictModal: () => void;
  onUpdateGasBackupUrl: (nextUrl: string) => void;
  onCreateCadastro?: (payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => Promise<void>;
  onMigrationComplete: () => Promise<void>;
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
  onSyncNow,
  onRemoveItem,
  onOpenConflictModal,
  onUpdateGasBackupUrl,
  onCreateCadastro,
  onMigrationComplete,
  onSignOut,
}) => {
  const isDesktop = useIsDesktop();
  const [syncSubTab, setSyncSubTab] = useState<SyncSubTabId>(initialSubTab || "fila");
  const [backupUrlInput, setBackupUrlInput] = useState(gasBackupUrl || DEFAULT_GAS_URL);
  const [showSheetsConfig, setShowSheetsConfig] = useState(false);
  const [copiedScript, setCopiedScript] = useState(false);
  const [showRawScript, setShowRawScript] = useState(false);
  const [rawScriptCode, setRawScriptCode] = useState("");
  const [urlSavedNotice, setUrlSavedNotice] = useState<string | null>(null);
  const [testingGas, setTestingGas] = useState(false);
  const [gasCheckResult, setGasCheckResult] = useState<{
    type: "ok" | "err";
    text: string;
  } | null>(null);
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
  const [showSheetsSection, setShowSheetsSection] = useState(false);
  const [showRecoverySection, setShowRecoverySection] = useState(false);

  useEffect(() => {
    if (initialSubTab) {
      setSyncSubTab(initialSubTab);
    }
  }, [initialSubTab, initialRegionMapTarget?.nonce]);

  useEffect(() => {
    if (gasBackupUrl && isValidGasUrl(gasBackupUrl)) {
      setBackupUrlInput(gasBackupUrl);
    }
  }, [gasBackupUrl]);

  const supabaseReady = isSupabaseConfigured();
  const isAdmin = !supabaseReady || userProfile?.role === "administrador";
  const conflictItems = outbox.filter((o) => o.status === "conflito");
  const pendingOrErrorItems = outbox.filter((o) => o.status !== "conflito");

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

  useEffect(() => {
    if (!showRawScript || rawScriptCode) return;
    let active = true;
    void import("../data/optimizedAppsScript").then((m) => {
      if (active) setRawScriptCode(m.OPTIMIZED_APPS_SCRIPT_CODE);
    });
    return () => {
      active = false;
    };
  }, [showRawScript, rawScriptCode]);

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

  const handleCopyScript = async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../data/optimizedAppsScript");
    try {
      await navigator.clipboard.writeText(OPTIMIZED_APPS_SCRIPT_CODE);
      setCopiedScript(true);
      window.setTimeout(() => setCopiedScript(false), 2500);
    } catch {
      try {
        const ta = document.createElement("textarea");
        ta.value = OPTIMIZED_APPS_SCRIPT_CODE;
        ta.setAttribute("readonly", "");
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const ok = document.execCommand("copy");
        document.body.removeChild(ta);
        setCopiedScript(ok);
        if (ok) window.setTimeout(() => setCopiedScript(false), 2500);
      } catch {
        setCopiedScript(false);
      }
    }
  };

  const handleDownloadScript = async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../data/optimizedAppsScript");
    const blob = new Blob([OPTIMIZED_APPS_SCRIPT_CODE], {
      type: "text/plain;charset=utf-8",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "checklist-obras-apps-script-v2.11.gs";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.setTimeout(() => URL.revokeObjectURL(url), 1500);
  };

  const handleSaveGasUrlOnly = () => {
    setMigrationError(null);
    setUrlSavedNotice(null);
    const url = backupUrlInput.trim();
    if (!isValidGasUrl(url)) {
      setMigrationError("Informe uma URL válida do Google Apps Script terminando em /exec.");
      return;
    }
    onUpdateGasBackupUrl(url);
    setUrlSavedNotice("URL salva e compartilhada com toda a equipe via Supabase.");
    window.setTimeout(() => setUrlSavedNotice(null), 5000);
  };

  const handleTestGasConnection = async () => {
    setGasCheckResult(null);
    const targetUrl = (backupUrlInput || gasBackupUrl || DEFAULT_GAS_URL).trim();
    if (!isValidGasUrl(targetUrl)) {
      setGasCheckResult({
        type: "err",
        text: "A URL /exec do Apps Script é inválida. Abra 'Configurar / Importar planilha' e cole a URL terminando em /exec.",
      });
      return;
    }
    if (!syncStatus.online) {
      setGasCheckResult({
        type: "err",
        text: "Sem internet no dispositivo no momento para testar o Google Sheets.",
      });
      return;
    }
    setTestingGas(true);
    try {
      const res = await testGasConnection(targetUrl);
      setGasCheckResult({
        type: "ok",
        text: res.supportsReconcileSupabase
          ? `Planilha Google conectada (Apps Script ${res.version}). Autoridade do Supabase e atualização/criação automática das abas "Local - ..." ativas.`
          : `Planilha conectada (Apps Script ${res.version}), mas em versão anterior: copie o Script v2.11 e publique em Gerenciar implantações > Editar > Nova versão para ativar a correção pela autoridade do Supabase e atualização das abas "Local - ...".`,
      });
    } catch (err) {
      setGasCheckResult({
        type: "err",
        text:
          err instanceof Error
            ? err.message
            : "Não foi possível comunicar com o Google Apps Script.",
      });
    } finally {
      setTestingGas(false);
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

    const url = (backupUrlInput || gasBackupUrl || DEFAULT_GAS_URL).trim();
    if (!isValidGasUrl(url)) {
      setPushSheetsError("Informe uma URL válida do Google Apps Script terminando em /exec.");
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

    const url = backupUrlInput.trim();
    if (!isValidGasUrl(url)) {
      setMigrationError("Informe uma URL válida do Google Apps Script terminando em /exec.");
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

  const handleRunMigration = async (e: React.FormEvent) => {
    e.preventDefault();
    await runGoogleSheetsImport(false);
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

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="space-y-1">
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Central de Sincronização
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            {isAdmin && isDesktop
              ? "Fluxo automático: 1. Insira as planilhas Excel → 2. Envie todas as OS (PDFs) → 3. O Checklist inicial é atualizado."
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
          <div className="grid grid-cols-3 gap-2">
            <button
              type="button"
              onClick={() => setSyncSubTab("importar_excel")}
              className={`rounded-xl border px-3 py-2.5 text-left transition-colors ${
                syncSubTab === "importar_excel"
                  ? "border-[#5b21b6] bg-violet-50/80 ring-1 ring-[#5b21b6]/30"
                  : "border-slate-200 bg-white hover:bg-slate-50"
              }`}
            >
              <div className="text-[11px] font-bold uppercase text-[#5b21b6]">Passo 1</div>
              <div className="text-xs sm:text-sm font-bold text-slate-900 truncate">
                Inserir Planilhas Excel
              </div>
              <div className="text-[11px] text-slate-500 truncate">
                Extrai Titular, CPF e Selo (I+J)
              </div>
            </button>

            <button
              type="button"
              onClick={() => setSyncSubTab("upload_pdfs")}
              className={`rounded-xl border px-3 py-2.5 text-left transition-colors ${
                syncSubTab === "upload_pdfs"
                  ? "border-red-600 bg-red-50/70 ring-1 ring-red-600/30"
                  : "border-slate-200 bg-white hover:bg-slate-50"
              }`}
            >
              <div className="text-[11px] font-bold uppercase text-red-700">Passo 2</div>
              <div className="text-xs sm:text-sm font-bold text-slate-900 truncate">
                Enviar Todas as OS (PDFs)
              </div>
              <div className="text-[11px] text-slate-500 truncate">
                Envio automático nos 100% match
              </div>
            </button>

            <div className="rounded-xl border border-emerald-200 bg-emerald-50/60 px-3 py-2.5 text-left">
              <div className="text-[11px] font-bold uppercase text-[#176b4d]">Passo 3 (Automático)</div>
              <div className="text-xs sm:text-sm font-bold text-slate-900 truncate">
                Checklist Atualizado
              </div>
              <div className="text-[11px] text-slate-600 truncate">
                {selosReferencia.filter((s) => !s.deleted_at).length} selos ativos na base
              </div>
            </div>
          </div>

          <div className="grid grid-cols-3 lg:grid-cols-6 gap-1.5 p-1 rounded-2xl bg-slate-200/70">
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
            selosReferencia={selosReferencia}
            areas={areas}
            poligonaisPorArea={poligonaisPorArea}
            onBatchSyncComplete={onMigrationComplete}
            onGoToPdfUpload={() => setSyncSubTab("upload_pdfs")}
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
                        item.status === "conflito"
                          ? "bg-amber-50 border-amber-200 text-amber-800"
                          : item.status === "erro"
                            ? "bg-red-50 border-red-200 text-red-800"
                            : "bg-slate-50 border-slate-200 text-slate-600"
                      }`}
                    >
                      {item.status}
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

      {/* Integração / Migração do Google Sheets (recolhível para manter a tela limpa; visível apenas para Administrador) */}
      {isAdmin && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-start gap-2.5 min-w-0">
              <FileSpreadsheet className="w-5 h-5 text-[#176b4d] shrink-0 mt-0.5" />
              <div className="space-y-0.5 min-w-0">
                <h2 className="text-sm sm:text-base font-bold text-slate-900">
                  Conexão com Google Sheets (Administrador)
                </h2>
                <p className="text-xs text-slate-500">
                  {isValidGasUrl(gasBackupUrl)
                    ? "Link /exec conectado e espelhando dados automaticamente."
                    : "Configure o link /exec para espelhar dados na planilha."}
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setShowSheetsSection((prev) => !prev)}
              className="min-h-[36px] px-3.5 rounded-xl border border-slate-300 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-800 shrink-0"
            >
              {showSheetsSection ? "Recolher" : "Expandir ferramentas Sheets"}
            </button>
          </div>

          {showSheetsSection && (
            <>
          <div className="flex flex-wrap items-center gap-2 pt-1">
              <button
                type="button"
                disabled={testingGas || migrating || pushingToSheets || !syncStatus.online}
                onClick={() => void handleTestGasConnection()}
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 disabled:opacity-50 text-[#176b4d] text-xs font-semibold flex items-center gap-1.5"
              >
                <Wifi className={`w-3.5 h-3.5 ${testingGas ? "animate-pulse" : ""}`} />
                <span>{testingGas ? "Testando..." : "Testar conexão"}</span>
              </button>
              <button
                type="button"
                disabled={pushingToSheets || migrating || !supabaseReady || !syncStatus.online}
                onClick={() => void handlePushSupabaseToGoogleSheets()}
                className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5 text-left"
              >
                <UploadCloud className={`w-3.5 h-3.5 shrink-0 ${pushingToSheets ? "animate-pulse" : ""}`} />
                <span>
                  {pushingToSheets
                    ? "Corrigindo Planilha..."
                    : "Corrigir Planilha Google (Supabase prevalece)"}
                </span>
              </button>
              <button
                type="button"
                disabled={migrating || pushingToSheets || !supabaseReady || !syncStatus.online}
                onClick={() => void runGoogleSheetsImport(true)}
                className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5 text-left"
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
                onClick={() => void handleCopyScript()}
                className="min-h-[38px] px-3 py-1.5 rounded-xl bg-[#176b4d]/10 hover:bg-[#176b4d]/15 text-[#176b4d] text-xs font-semibold flex items-center gap-1.5"
              >
                {copiedScript ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                <span>{copiedScript ? "Copiado!" : "Copiar Script v2.11"}</span>
              </button>
              <button
                type="button"
                onClick={() => void handleDownloadScript()}
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
              >
                <FileDown className="w-3.5 h-3.5 text-[#176b4d]" />
                <span>Baixar .gs (v2.11)</span>
              </button>
              <button
                type="button"
                onClick={() => setShowSheetsConfig((prev) => !prev)}
                className="min-h-[38px] px-3.5 py-1.5 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700"
              >
                {showSheetsConfig ? "Ocultar configurações" : "Configurar / Importar planilha"}
              </button>
          </div>

          {gasCheckResult && (
            <div
              className={`rounded-xl px-3.5 py-2.5 text-xs font-medium flex items-start gap-2 ${
                gasCheckResult.type === "ok"
                  ? "bg-emerald-50 border border-emerald-200 text-emerald-900"
                  : "bg-red-50 border border-red-200 text-red-900"
              }`}
            >
              {gasCheckResult.type === "ok" ? (
                <CheckCircle2 className="w-4 h-4 text-[#176b4d] shrink-0 mt-0.5" />
              ) : (
                <AlertTriangle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
              )}
              <span>{gasCheckResult.text}</span>
            </div>
          )}

          <p className="text-[11px] text-slate-600 leading-relaxed bg-emerald-50/70 border border-emerald-200/80 rounded-xl px-3 py-2">
            <strong>Regra de autoridade:</strong> O Supabase e os uploads em Excel têm prioridade total sobre a Planilha Google. Em divergências, o <strong>Supabase prevalece</strong>; clique em <strong>Corrigir Planilha Google (Supabase prevalece)</strong> para alinhar a aba Selos/Áreas e atualizar/criar automaticamente todas as abas <strong>&quot;Local - ...&quot;</strong>.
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
                Planilha Google corrigida pelo Supabase ({pushSheetsSummary.versaoScript || "v2.11"}):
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

          {!showSheetsConfig && migrationProgress && (
            <div className="rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2.5 text-xs text-slate-700 flex items-center gap-2">
              <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d] shrink-0" />
              <span>
                <strong>{migrationProgress.stage}:</strong> {migrationProgress.detail}
              </span>
            </div>
          )}

          {!showSheetsConfig && migrationError && (
            <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800">
              {migrationError}
            </div>
          )}

          {!showSheetsConfig && migrationSummary && (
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

          {showSheetsConfig && (
            <form onSubmit={(e) => void handleRunMigration(e)} className="space-y-3 pt-2 border-t border-slate-100">
              <div>
                <label
                  htmlFor="backup-gas-url"
                  className="block text-xs font-semibold text-slate-700 mb-1.5"
                >
                  URL do Web App do Google Apps Script (/exec)
                </label>
                <input
                  id="backup-gas-url"
                  type="url"
                  value={backupUrlInput}
                  onChange={(e) => setBackupUrlInput(e.target.value)}
                  placeholder="https://script.google.com/macros/s/.../exec"
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                />
                <p className="text-[11px] text-slate-500 mt-1">
                  Se você atualizar o código no Apps Script usando <strong>Gerenciar implantações &gt; Editar &gt; Nova versão</strong>, essa URL não muda.
                </p>
              </div>

              {urlSavedNotice && (
                <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2.5 text-xs text-emerald-900 font-medium">
                  {urlSavedNotice}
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
                  <div className="font-bold">Reconciliação concluída com a planilha original intacta:</div>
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

              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={handleSaveGasUrlOnly}
                  disabled={migrating}
                  className="min-h-[44px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold"
                >
                  Salvar URL compartilhada
                </button>
                <button
                  type="submit"
                  disabled={migrating || !supabaseReady || !syncStatus.online}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-2"
                >
                  <Database className="w-4 h-4" />
                  <span>
                    {migrating ? "Importando tudo..." : "Importar tudo (inclui Serviços Selos)"}
                  </span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowRawScript((prev) => !prev)}
                  className="min-h-[44px] px-3.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold"
                >
                  {showRawScript ? "Ocultar código v2.11" : "Ver e selecionar código v2.11"}
                </button>
              </div>

              {showRawScript && (
                <div className="space-y-1.5 pt-1">
                  <p className="text-[11px] font-semibold text-slate-700">
                    Clique dentro da caixa para selecionar tudo e copiar (Ctrl+C):
                  </p>
                  <textarea
                    readOnly
                    value={rawScriptCode || "Carregando código v2.11..."}
                    onFocus={(e) => e.currentTarget.select()}
                    onClick={(e) => e.currentTarget.select()}
                    rows={8}
                    className="w-full rounded-xl border border-slate-300 bg-slate-50 p-3 text-[11px] font-mono text-slate-800 focus:bg-white focus:outline-none focus:border-[#176b4d]"
                  />
                </div>
              )}
            </form>
          )}
            </>
          )}
        </section>
      )}

      {/* Recuperação de alterações de campo no histórico do Supabase (Administrador) */}
      {isAdmin && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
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
        </>
      )}
    </div>
  );
};
