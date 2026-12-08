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
  GitMerge,
  Layers,
  LogOut,
  RefreshCw,
  ShieldCheck,
  Trash2,
  UploadCloud,
  Wifi,
} from "lucide-react";
import { useIsDesktop } from "../hooks/useIsDesktop";
import { getSupabaseClient, isSupabaseConfigured } from "../lib/supabaseClient";
import { DEFAULT_GAS_URL, getStoredResponsavelLog, isValidGasUrl } from "../services/checklistClient";
import {
  importFromGoogleSheetsBackup,
  type SheetsMigrationProgress,
  type SheetsMigrationSummary,
} from "../services/sheetsImporter";
import type {
  AreaItem,
  PoligonalItem,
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

interface SyncQueueViewProps {
  outbox: SyncOutboxItem[];
  syncStatus: SyncStatusState;
  userProfile: UserProfile | null;
  gasBackupUrl: string;
  areas?: AreaItem[];
  poligonaisDetalhadas?: PoligonalItem[];
  poligonaisPorArea?: Record<string, string[]>;
  selosReferencia?: SeloItem[];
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
  onSyncNow,
  onRemoveItem,
  onOpenConflictModal,
  onUpdateGasBackupUrl,
  onCreateCadastro,
  onMigrationComplete,
  onSignOut,
}) => {
  const isDesktop = useIsDesktop();
  const [syncSubTab, setSyncSubTab] = useState<"fila" | "previstos" | "importar_excel">("fila");
  const [backupUrlInput, setBackupUrlInput] = useState(gasBackupUrl || DEFAULT_GAS_URL);
  const [showSheetsConfig, setShowSheetsConfig] = useState(false);
  const [copiedScript, setCopiedScript] = useState(false);
  const [showRawScript, setShowRawScript] = useState(false);
  const [rawScriptCode, setRawScriptCode] = useState("");
  const [urlSavedNotice, setUrlSavedNotice] = useState<string | null>(null);
  const [migrating, setMigrating] = useState(false);
  const [migrationProgress, setMigrationProgress] = useState<SheetsMigrationProgress | null>(null);
  const [migrationSummary, setMigrationSummary] = useState<SheetsMigrationSummary | null>(null);
  const [migrationError, setMigrationError] = useState<string | null>(null);

  const supabaseReady = isSupabaseConfigured();
  const isAdmin = !supabaseReady || userProfile?.role === "administrador";
  const conflictItems = outbox.filter((o) => o.status === "conflito");
  const pendingOrErrorItems = outbox.filter((o) => o.status !== "conflito");

  useEffect(() => {
    if ((!isDesktop || !isAdmin) && (syncSubTab === "importar_excel" || syncSubTab === "previstos")) {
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
    a.download = "checklist-obras-apps-script-v2.8.gs";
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

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="space-y-1">
          <p className="text-xs font-semibold tracking-wider text-[#176b4d] uppercase">
            Arquitetura Offline-First
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Sincronização e Fila
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            Todos os registros são gravados primeiro no IndexedDB (Dexie) do dispositivo com UUID único e enviados ao Supabase PostgreSQL sem perda ou duplicidade.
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

      {/* Navegação interna exclusiva do Administrador no PC: Fila & Conexões | Qtd. Prevista | Importar Excel */}
      {isAdmin && isDesktop && (
        <div className="grid grid-cols-3 gap-1.5 p-1 rounded-2xl bg-slate-200/70">
          <button
            type="button"
            onClick={() => setSyncSubTab("fila")}
            className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
              syncSubTab === "fila"
                ? "bg-white text-slate-900 shadow-sm"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <RefreshCw className="w-4 h-4 text-[#176b4d]" />
            <span>Fila &amp; Conexões</span>
            {pendingOrErrorItems.length > 0 && (
              <span className="font-mono-tabular text-[11px] px-1.5 py-0.5 rounded-md bg-amber-100 text-amber-800">
                {pendingOrErrorItems.length}
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => setSyncSubTab("previstos")}
            className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
              syncSubTab === "previstos"
                ? "bg-white text-blue-800 shadow-sm"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <Layers className="w-4 h-4 text-blue-700" />
            <span>Qtd. Prevista por Área (PC)</span>
          </button>

          <button
            type="button"
            onClick={() => setSyncSubTab("importar_excel")}
            className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-2 transition-colors ${
              syncSubTab === "importar_excel"
                ? "bg-white text-[#5b21b6] shadow-sm"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <FileSpreadsheet className="w-4 h-4 text-[#5b21b6]" />
            <span>Importar Excel (PC · Administrador)</span>
          </button>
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
                    ? "Link /exec já conectado e compartilhado automaticamente com toda a equipe."
                    : "Configure o link /exec uma única vez para espelhar serviços automaticamente."}
                </p>
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                disabled={migrating || !supabaseReady || !syncStatus.online}
                onClick={() => void runGoogleSheetsImport(true)}
                className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5 shrink-0"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${migrating ? "animate-spin" : ""}`} />
                <span>
                  {migrating
                    ? "Atualizando da planilha..."
                    : "Atualizar App pela Planilha Google (Oficial)"}
                </span>
              </button>
              <button
                type="button"
                onClick={() => void handleCopyScript()}
                className="min-h-[38px] px-3 py-1.5 rounded-xl bg-[#176b4d]/10 hover:bg-[#176b4d]/15 text-[#176b4d] text-xs font-semibold flex items-center gap-1.5 shrink-0"
              >
                {copiedScript ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                <span>{copiedScript ? "Copiado!" : "Copiar Script v2.8"}</span>
              </button>
              <button
                type="button"
                onClick={() => void handleDownloadScript()}
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5 shrink-0"
              >
                <FileDown className="w-3.5 h-3.5 text-[#176b4d]" />
                <span>Baixar .gs (v2.8)</span>
              </button>
              <button
                type="button"
                onClick={() => setShowSheetsConfig((prev) => !prev)}
                className="min-h-[38px] px-3.5 py-1.5 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 shrink-0"
              >
                {showSheetsConfig ? "Ocultar configurações" : "Configurar / Importar planilha"}
              </button>
            </div>
          </div>

          <p className="text-[11px] text-slate-600 leading-relaxed bg-emerald-50/70 border border-emerald-200/80 rounded-xl px-3 py-2">
            <strong>Regra de autoridade:</strong> O Aplicativo, o Supabase e sua Planilha Oficial do Google Sheets prevalecem sobre qualquer planilha externa. Clique em <strong>Atualizar App pela Planilha Google (Oficial)</strong> para puxar áreas, poligonais e selos da planilha oficial para o Supabase sem baixar novamente todos os Serviços Selos.
          </p>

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
                  {showRawScript ? "Ocultar código v2.8" : "Ver e selecionar código v2.8"}
                </button>
              </div>

              {showRawScript && (
                <div className="space-y-1.5 pt-1">
                  <p className="text-[11px] font-semibold text-slate-700">
                    Clique dentro da caixa para selecionar tudo e copiar (Ctrl+C):
                  </p>
                  <textarea
                    readOnly
                    value={rawScriptCode || "Carregando código v2.8..."}
                    onFocus={(e) => e.currentTarget.select()}
                    onClick={(e) => e.currentTarget.select()}
                    rows={8}
                    className="w-full rounded-xl border border-slate-300 bg-slate-50 p-3 text-[11px] font-mono text-slate-800 focus:bg-white focus:outline-none focus:border-[#176b4d]"
                  />
                </div>
              )}
            </form>
          )}
        </section>
      )}
        </>
      )}
    </div>
  );
};
