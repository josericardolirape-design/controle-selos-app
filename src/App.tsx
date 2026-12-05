import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CheckSquare,
  CloudOff,
  ListChecks,
  LogOut,
  PieChart,
  RefreshCw,
  Wifi,
  Wrench,
} from "lucide-react";
import { AuthLoginView } from "./components/AuthLoginView";
import { ChecklistView } from "./components/ChecklistView";
import { ConflictResolutionModal } from "./components/ConflictResolutionModal";
import { PWAInstallButton } from "./components/PWAInstallButton";
import { ResumoView } from "./components/ResumoView";
import { ServicosSelosView } from "./components/ServicosSelosView";
import { SyncQueueView } from "./components/SyncQueueView";
import {
  db,
  loadLocalSnapshot,
  migrateLegacyLocalStorageIfNeeded,
} from "./db/dexieDb";
import { getSupabaseClient, isSupabaseConfigured } from "./lib/supabaseClient";
import {
  fetchAndCacheProfile,
  restorePersistedAuth,
  signOutUser,
} from "./services/authService";
import {
  getStoredGasUrl,
  setStoredGasUrl,
} from "./services/checklistClient";
import {
  OfflineFirstSyncEngine,
  createLocalCadastroAndEnqueue,
  createLocalSeloAndEnqueue,
  createLocalServicoSeloAndEnqueue,
  createLocalVistoriaAndEnqueue,
  createSupabaseSyncTransport,
  deleteLocalSeloAndEnqueue,
  editLocalCadastroAndEnqueue,
  saveSharedGasUrlToSupabase,
  updateLocalSeloAndEnqueue,
  updateLocalServicoSeloAndEnqueue,
} from "./services/syncEngine";
import type {
  LocalCacheState,
  SeloItem,
  ServicoSeloItem,
  SyncOutboxItem,
  SyncStatusState,
  UserProfile,
} from "./types/checklist";

type ActiveTab = "checklist" | "resumo" | "servicos_selos" | "sync";

const INITIAL_CACHE: LocalCacheState = {
  areas: [],
  construtoras: [],
  poligonaisPorArea: {},
  pares: [],
  selosEmAndamento: [],
  selosTodos: [],
  supportsServicosSelos: true,
  servicosSelosParserVersion: 4,
  lastSyncedAt: null,
  supportsBatch: true,
};

export default function App() {
  const supabaseReady = isSupabaseConfigured();
  const [activeTab, setActiveTab] = useState<ActiveTab>("checklist");
  const [authChecking, setAuthChecking] = useState(true);
  const [userProfile, setUserProfile] = useState<UserProfile | null>(null);
  const [localDemoMode, setLocalDemoMode] = useState(false);

  const [gasUrl, setGasUrl] = useState<string>(() => {
    const envBackup = (import.meta.env.VITE_GAS_BACKUP_URL as string | undefined)?.trim();
    return envBackup || getStoredGasUrl();
  });

  const [cache, setCache] = useState<LocalCacheState>(INITIAL_CACHE);
  const [outbox, setOutbox] = useState<SyncOutboxItem[]>([]);
  const [syncVersion, setSyncVersion] = useState(0);
  const [isOnline, setIsOnline] = useState(() =>
    typeof navigator !== "undefined" ? navigator.onLine : true,
  );
  const [syncStatus, setSyncStatus] = useState<SyncStatusState>({
    online: typeof navigator !== "undefined" ? navigator.onLine : true,
    syncing: false,
    pendingCount: 0,
    conflictCount: 0,
    errorCount: 0,
    lastSyncedAt: null,
    lastError: null,
  });
  const [showConflictModal, setShowConflictModal] = useState(false);

  const [isLocationSearching, setIsLocationSearching] = useState(false);
  const [isInputFocused, setIsInputFocused] = useState(false);
  const [isKeyboardOpen, setIsKeyboardOpen] = useState(false);
  const blurTimerRef = useRef<number | null>(null);

  const hideMobileNav = isLocationSearching || isInputFocused || isKeyboardOpen;

  const gasUrlRef = useRef(gasUrl);
  useEffect(() => {
    gasUrlRef.current = gasUrl;
  }, [gasUrl]);

  const userProfileRef = useRef(userProfile);
  useEffect(() => {
    userProfileRef.current = userProfile;
  }, [userProfile]);

  const syncEngine = useMemo(
    () =>
      new OfflineFirstSyncEngine({
        db,
        getTransport: () => {
          const client = getSupabaseClient();
          return client ? createSupabaseSyncTransport(client) : null;
        },
        isOnline: () => (typeof navigator !== "undefined" ? navigator.onLine : true),
        getGasUrl: () => gasUrlRef.current,
        onGasUrlPulled: (pulledUrl) => {
          const cleaned = pulledUrl.trim();
          if (cleaned && cleaned !== gasUrlRef.current) {
            setStoredGasUrl(cleaned);
            setGasUrl(cleaned);
          }
        },
        onMissingRemoteGasUrl: () => {
          const client = getSupabaseClient();
          if (client && userProfileRef.current?.role === "administrador" && gasUrlRef.current) {
            void saveSharedGasUrlToSupabase(client, gasUrlRef.current);
          }
        },
      }),
    [],
  );

  const refreshFromDexie = useCallback(async () => {
    const [snapshot, items, status] = await Promise.all([
      loadLocalSnapshot(db),
      syncEngine.listOutbox(),
      syncEngine.getStatus(),
    ]);
    setCache(snapshot);
    setOutbox(items);
    setSyncStatus(status);
    setSyncVersion((v) => v + 1);
  }, [syncEngine]);

  // Monitora conectividade real do navegador
  useEffect(() => {
    const handleOnline = () => {
      setIsOnline(true);
      void syncEngine.syncNow().then(() => refreshFromDexie());
    };
    const handleOffline = () => {
      setIsOnline(false);
      void syncEngine.getStatus().then(setSyncStatus);
    };

    window.addEventListener("online", handleOnline);
    window.addEventListener("offline", handleOffline);
    return () => {
      window.removeEventListener("online", handleOnline);
      window.removeEventListener("offline", handleOffline);
    };
  }, [syncEngine, refreshFromDexie]);

  // Inscreve atualizações de status da fila / motor de sincronização
  useEffect(() => {
    return syncEngine.subscribe(() => {
      void Promise.all([syncEngine.listOutbox(), syncEngine.getStatus()]).then(
        ([items, status]) => {
          setOutbox(items);
          setSyncStatus(status);
        },
      );
    });
  }, [syncEngine]);

  // Restaura sessão offline-first + migra eventual cache legado do localStorage para Dexie
  useEffect(() => {
    let active = true;
    void (async () => {
      try {
        await migrateLegacyLocalStorageIfNeeded(db);
        await refreshFromDexie();
        const { profile } = await restorePersistedAuth();
        if (!active) return;
        setUserProfile(profile);

        if (profile && navigator.onLine && supabaseReady) {
          await syncEngine.syncNow();
          if (active) await refreshFromDexie();
        }
      } catch (err) {
        console.error("Erro na inicialização local:", err);
      } finally {
        if (active) {
          setAuthChecking(false);
        }
      }
    })();

    const client = getSupabaseClient();
    if (!client) return;
    const { data: subscription } = client.auth.onAuthStateChange((event, session) => {
      if (event === "SIGNED_OUT" || !session) {
        setUserProfile(null);
      } else if (session) {
        void fetchAndCacheProfile(session).then((prof) => {
          setUserProfile(prof);
        });
      }
    });

    return () => {
      active = false;
      subscription.subscription.unsubscribe();
    };
  }, [refreshFromDexie, syncEngine, supabaseReady]);

  // Sincronização automática ao retornar ao primeiro plano (foreground) e retry periódico
  useEffect(() => {
    const canSync = supabaseReady && Boolean(userProfile);
    if (!canSync) return;

    const onVisibilityChange = () => {
      if (document.visibilityState === "visible" && navigator.onLine) {
        void syncEngine.syncNow().then(() => refreshFromDexie());
      }
    };

    const intervalId = window.setInterval(() => {
      if (navigator.onLine && (syncStatus.pendingCount > 0 || syncStatus.errorCount > 0)) {
        void syncEngine.syncNow().then(() => refreshFromDexie());
      }
    }, 30_000);

    document.addEventListener("visibilitychange", onVisibilityChange);
    return () => {
      document.removeEventListener("visibilitychange", onVisibilityChange);
      window.clearInterval(intervalId);
    };
  }, [supabaseReady, userProfile, syncEngine, refreshFromDexie, syncStatus.pendingCount, syncStatus.errorCount]);

  // Recolhe barra inferior móvel quando teclado abre
  useEffect(() => {
    const isEditableElement = (el: EventTarget | null): el is HTMLElement => {
      if (!(el instanceof HTMLElement)) return false;
      const tag = el.tagName;
      if (tag === "TEXTAREA") return true;
      if (tag === "INPUT") {
        const type = (el as HTMLInputElement).type;
        return !["checkbox", "radio", "button", "submit", "reset"].includes(type);
      }
      return false;
    };

    const handleFocusIn = (e: FocusEvent) => {
      if (blurTimerRef.current !== null) {
        window.clearTimeout(blurTimerRef.current);
        blurTimerRef.current = null;
      }
      if (isEditableElement(e.target)) {
        setIsInputFocused(true);
      }
    };

    const handleFocusOut = () => {
      if (blurTimerRef.current !== null) {
        window.clearTimeout(blurTimerRef.current);
      }
      blurTimerRef.current = window.setTimeout(() => {
        setIsInputFocused(isEditableElement(document.activeElement));
      }, 150);
    };

    document.addEventListener("focusin", handleFocusIn);
    document.addEventListener("focusout", handleFocusOut);
    return () => {
      document.removeEventListener("focusin", handleFocusIn);
      document.removeEventListener("focusout", handleFocusOut);
      if (blurTimerRef.current !== null) {
        window.clearTimeout(blurTimerRef.current);
      }
    };
  }, []);

  useEffect(() => {
    const vv = window.visualViewport;
    if (!vv) return;
    let maxHeight = vv.height;
    const handleResize = () => {
      if (vv.height > maxHeight) maxHeight = vv.height;
      setIsKeyboardOpen(maxHeight - vv.height > 140);
    };
    vv.addEventListener("resize", handleResize);
    return () => vv.removeEventListener("resize", handleResize);
  }, []);

  const triggerSync = useCallback(
    async (forceRetryAll = false) => {
      await syncEngine.syncNow({ forceRetryAll });
      await refreshFromDexie();
    },
    [syncEngine, refreshFromDexie],
  );

  const handleUpdateGasBackupUrl = useCallback(
    (nextUrl: string) => {
      const cleaned = nextUrl.trim();
      setStoredGasUrl(cleaned);
      setGasUrl(cleaned);
      const client = getSupabaseClient();
      if (client && (!userProfile || userProfile.role === "administrador")) {
        void saveSharedGasUrlToSupabase(client, cleaned);
      }
    },
    [userProfile],
  );

  // Handlers CRUD offline-first (Dexie + Fila Outbox + Sync em segundo plano)
  const handleCreateCadastro = async (payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => {
    await createLocalCadastroAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleEditCadastro = async (payload: {
    area_id: string;
    localizacao_original: string;
    poligonal_original: string;
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => {
    await editLocalCadastroAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleRegistrarVistoria = async (payload: {
    localizacao: string;
    poligonal: string;
    data_visitoria: string;
    efetivo: number;
  }) => {
    await createLocalVistoriaAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleCriarSelo = async (payload: {
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
  }) => {
    await createLocalSeloAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleAtualizarSelo = async (
    selo: SeloItem,
    payload: { data_inicio: string; data_fim: string | null; pendencia: string },
  ) => {
    await updateLocalSeloAndEnqueue(db, syncEngine, selo, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleExcluirSelo = async (selo: SeloItem) => {
    await deleteLocalSeloAndEnqueue(db, syncEngine, selo);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleUpdateServicoSelo = async (
    item: ServicoSeloItem,
    payload: {
      modo: "somar" | "definir";
      adicaoDelta?: number;
      supressaoDelta?: number;
      adicaoValor?: number | null;
      supressaoValor?: number | null;
      responsavel: string;
    },
  ): Promise<ServicoSeloItem> => {
    const updated = await updateLocalServicoSeloAndEnqueue(db, syncEngine, item, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
    return updated;
  };

  const handleCreateServicoSelo = async (payload: {
    localizacao: string;
    poligonal: string;
    numero_selo: string;
    proprietario: string;
    tipo_servico: string;
    servico: string;
    quantidade?: string;
    total?: string;
    adicao: number;
    supressao: number;
    responsavel: string;
  }): Promise<ServicoSeloItem> => {
    const created = await createLocalServicoSeloAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
    return created;
  };

  const handleSignOut = async () => {
    await signOutUser();
    setUserProfile(null);
    setLocalDemoMode(false);
  };

  const canManageAdmin = !supabaseReady || userProfile?.role === "administrador";

  useEffect(() => {
    if (!canManageAdmin && activeTab === "sync") {
      setActiveTab("checklist");
    }
  }, [canManageAdmin, activeTab]);

  if (authChecking) {
    return (
      <div className="min-h-screen bg-[#f4f6f5] flex items-center justify-center p-4">
        <div className="flex items-center gap-2.5 text-sm font-semibold text-slate-600">
          <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d]" />
          <span>Carregando base local...</span>
        </div>
      </div>
    );
  }

  // Exige autenticação Supabase quando configurado; permite modo local somente se env vars ainda não estiverem preenchidas
  if ((supabaseReady && !userProfile) || (!supabaseReady && !localDemoMode)) {
    return (
      <AuthLoginView
        supabaseConfigured={supabaseReady}
        isOnline={isOnline}
        onAuthenticated={(prof) => {
          setUserProfile(prof);
          if (navigator.onLine) {
            void triggerSync();
          }
        }}
        onContinueLocalOfflineDemo={!supabaseReady ? () => setLocalDemoMode(true) : undefined}
      />
    );
  }

  const totalPendingAttention = syncStatus.pendingCount + syncStatus.errorCount;
  const conflicts = outbox.filter((o) => o.status === "conflito");

  return (
    <div className="min-h-screen flex flex-col bg-[#f4f6f5] text-slate-900">
      {/* Top Bar */}
      <header className="sticky top-0 z-30 h-14 bg-white/95 backdrop-blur-md border-b border-slate-200">
        <div className="max-w-6xl mx-auto h-full px-3 sm:px-6 flex items-center justify-between gap-3">
          <button
            type="button"
            onClick={() => setActiveTab("checklist")}
            className="text-sm sm:text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 flex items-center gap-2"
          >
            <span className="w-7 h-7 rounded-lg bg-[#176b4d] text-white flex items-center justify-center">
              <CheckSquare className="w-4 h-4" />
            </span>
            <span className="truncate max-w-[140px] sm:max-w-none">Checklist de Obras</span>
          </button>

          <nav className="hidden md:flex items-center gap-5 text-sm font-medium text-slate-600">
            <button
              type="button"
              onClick={() => setActiveTab("checklist")}
              className={`whitespace-nowrap shrink-0 py-1 border-b-2 transition-colors ${
                activeTab === "checklist"
                  ? "border-[#176b4d] text-slate-900 font-semibold"
                  : "border-transparent hover:text-slate-900"
              }`}
            >
              Checklist
            </button>
            <button
              type="button"
              onClick={() => setActiveTab("resumo")}
              className={`whitespace-nowrap shrink-0 py-1 border-b-2 transition-colors ${
                activeTab === "resumo"
                  ? "border-[#176b4d] text-slate-900 font-semibold"
                  : "border-transparent hover:text-slate-900"
              }`}
            >
              Resumo
            </button>
            <button
              type="button"
              onClick={() => setActiveTab("servicos_selos")}
              className={`whitespace-nowrap shrink-0 py-1 border-b-2 transition-colors ${
                activeTab === "servicos_selos"
                  ? "border-[#176b4d] text-slate-900 font-semibold"
                  : "border-transparent hover:text-slate-900"
              }`}
            >
              Serviços Selos
            </button>
            {canManageAdmin && (
              <button
                type="button"
                onClick={() => setActiveTab("sync")}
                className={`whitespace-nowrap shrink-0 py-1 border-b-2 transition-colors flex items-center gap-1.5 ${
                  activeTab === "sync"
                    ? "border-[#176b4d] text-slate-900 font-semibold"
                    : "border-transparent hover:text-slate-900"
                }`}
              >
                <span>Fila &amp; Sync</span>
                {(totalPendingAttention > 0 || conflicts.length > 0) && (
                  <span className="font-mono-tabular text-[11px] font-bold text-amber-800">
                    ({totalPendingAttention + conflicts.length})
                  </span>
                )}
              </button>
            )}
          </nav>

          <div className="flex items-center gap-2 shrink-0">
            {canManageAdmin ? (
              <button
                type="button"
                onClick={() => setActiveTab("sync")}
                title={isOnline ? "Conectado à internet" : "Modo offline"}
                className={`min-h-[36px] px-2.5 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1.5 ${
                  isOnline
                    ? "border-emerald-200 bg-emerald-50/70 text-[#176b4d]"
                    : "border-amber-200 bg-amber-50 text-amber-800"
                }`}
              >
                {isOnline ? <Wifi className="w-3.5 h-3.5" /> : <CloudOff className="w-3.5 h-3.5" />}
                <span className="hidden sm:inline">{isOnline ? "Online" : "Offline"}</span>
              </button>
            ) : (
              <div
                title={isOnline ? "Conectado à internet" : "Modo offline"}
                className={`min-h-[36px] px-2.5 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1.5 ${
                  isOnline
                    ? "border-emerald-200 bg-emerald-50/70 text-[#176b4d]"
                    : "border-amber-200 bg-amber-50 text-amber-800"
                }`}
              >
                {isOnline ? <Wifi className="w-3.5 h-3.5" /> : <CloudOff className="w-3.5 h-3.5" />}
                <span className="hidden sm:inline">{isOnline ? "Online" : "Offline"}</span>
              </div>
            )}

            <PWAInstallButton />

            {canManageAdmin ? (
              <button
                type="button"
                onClick={() => void triggerSync(true)}
                disabled={syncStatus.syncing || !isOnline || !supabaseReady}
                className="min-h-[40px] px-3 sm:px-3.5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs font-semibold whitespace-nowrap shrink-0 flex items-center gap-1.5 transition-colors"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${syncStatus.syncing ? "animate-spin" : ""}`} />
                <span>
                  {syncStatus.syncing
                    ? "Sincronizando..."
                    : totalPendingAttention > 0
                      ? `Enviar (${totalPendingAttention})`
                      : "Sincronizar"}
                </span>
              </button>
            ) : (
              userProfile && (
                <button
                  type="button"
                  onClick={() => void handleSignOut()}
                  className="min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold whitespace-nowrap shrink-0 flex items-center gap-1.5 transition-colors"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  <span>Sair</span>
                </button>
              )
            )}
          </div>
        </div>
      </header>

      {/* Banner discreto de conflito ou erro de sincronização */}
      {conflicts.length > 0 && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-2 text-xs text-amber-950">
          <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-2">
            <span className="flex items-center gap-1.5 font-medium">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
              <span>
                {conflicts.length}{" "}
                {conflicts.length === 1
                  ? "conflito de edição aguardando sua decisão."
                  : "conflitos de edição aguardando sua decisão."}
              </span>
            </span>
            <button
              type="button"
              onClick={() => setShowConflictModal(true)}
              className="px-3 py-1 rounded-lg bg-amber-900 text-white font-semibold"
            >
              Resolver conflito
            </button>
          </div>
        </div>
      )}

      {canManageAdmin && syncStatus.errorCount > 0 && conflicts.length === 0 && (
        <div className="bg-red-50 border-b border-red-200 px-4 py-2 text-xs text-red-900">
          <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-2">
            <span>
              {syncStatus.errorCount}{" "}
              {syncStatus.errorCount === 1
                ? "operação aguarda reenvio na fila."
                : "operações aguardam reenvio na fila."}{" "}
              {syncStatus.lastError ? `(${syncStatus.lastError})` : ""}
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => void triggerSync(true)}
                disabled={syncStatus.syncing || !isOnline}
                className="px-2.5 py-1 rounded-lg bg-red-700 text-white font-semibold"
              >
                Tentar agora
              </button>
              <button
                type="button"
                onClick={() => setActiveTab("sync")}
                className="px-2.5 py-1 rounded-lg border border-red-300 text-red-800 font-semibold"
              >
                Ver fila
              </button>
            </div>
          </div>
        </div>
      )}

      {canManageAdmin && syncStatus.sheetsMirrorWarning && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-2 text-xs text-amber-950">
          <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-2">
            <span className="flex items-center gap-1.5 font-medium">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
              <span>{syncStatus.sheetsMirrorWarning}</span>
            </span>
            <button
              type="button"
              onClick={() => setActiveTab("servicos_selos")}
              className="px-2.5 py-1 rounded-lg border border-amber-300 text-amber-900 font-semibold"
            >
              Verificar Apps Script
            </button>
          </div>
        </div>
      )}

      {/* Conteúdo Principal */}
      <main
        className={`flex-1 w-full max-w-6xl mx-auto px-4 sm:px-6 pt-5 md:pb-10 ${
          hideMobileNav ? "pb-6" : "pb-24"
        }`}
      >
        {activeTab === "checklist" && (
          <ChecklistView
            areas={cache.areas}
            construtoras={cache.construtoras}
            poligonaisPorArea={cache.poligonaisPorArea}
            poligonaisDetalhadas={cache.poligonaisDetalhadas}
            selosEmAndamento={cache.selosEmAndamento}
            selosTodos={cache.selosTodos}
            isConnected={isOnline && supabaseReady}
            canManageCadastrosAndDeletes={canManageAdmin}
            onRefreshPoligonais={async () => {}}
            onRefreshSelos={async () => {}}
            onCreateCadastro={handleCreateCadastro}
            onEditCadastro={handleEditCadastro}
            onRegistrarVistoria={handleRegistrarVistoria}
            onCriarSelo={handleCriarSelo}
            onAtualizarSelo={handleAtualizarSelo}
            onExcluirSelo={handleExcluirSelo}
            onSearchFocusChange={setIsLocationSearching}
          />
        )}

        {activeTab === "resumo" && (
          <ResumoView
            construtoras={cache.construtoras}
            areas={cache.areas}
            poligonaisDetalhadas={cache.poligonaisDetalhadas}
            selosEmAndamento={cache.selosEmAndamento}
            isConnected={isOnline && supabaseReady}
            syncVersion={syncVersion}
            onOpenSetup={() => void triggerSync(true)}
          />
        )}

        {activeTab === "servicos_selos" && (
          <ServicosSelosView
            gasUrl={gasUrl}
            areas={cache.areas}
            poligonaisPorArea={cache.poligonaisPorArea}
            selosEmAndamento={cache.selosEmAndamento}
            selosTodos={cache.selosTodos}
            isConnected={Boolean(gasUrl.trim())}
            isOnline={isOnline}
            defaultResponsavel={userProfile?.nome || ""}
            supportsServicosSelos={cache.supportsServicosSelos}
            servicosSelosParserVersion={cache.servicosSelosParserVersion}
            onMarkSupportsServicosSelos={(supported, parserVersion) =>
              setCache((prev) => ({
                ...prev,
                supportsServicosSelos: supported,
                servicosSelosParserVersion:
                  parserVersion !== undefined ? parserVersion : prev.servicosSelosParserVersion,
              }))
            }
            onUpdateGasUrl={async (next) => handleUpdateGasBackupUrl(next)}
            onUpdateServicoSelo={handleUpdateServicoSelo}
            onCreateServicoSelo={handleCreateServicoSelo}
            canManageScript={canManageAdmin}
            syncVersion={syncVersion}
            onSearchFocusChange={setIsLocationSearching}
          />
        )}

        {activeTab === "sync" && canManageAdmin && (
          <SyncQueueView
            outbox={outbox}
            syncStatus={syncStatus}
            userProfile={userProfile}
            gasBackupUrl={gasUrl}
            onSyncNow={() => triggerSync(true)}
            onRemoveItem={async (clientOpId) => {
              await syncEngine.removeOutboxItem(clientOpId);
              await refreshFromDexie();
            }}
            onOpenConflictModal={() => setShowConflictModal(true)}
            onUpdateGasBackupUrl={handleUpdateGasBackupUrl}
            onMigrationComplete={refreshFromDexie}
            onSignOut={handleSignOut}
          />
        )}
      </main>

      {/* Modal de resolução de conflitos */}
      {showConflictModal && (
        <ConflictResolutionModal
          conflicts={conflicts}
          onKeepServer={async (clientOpId) => {
            await syncEngine.resolveConflictKeepServer(clientOpId);
            await refreshFromDexie();
          }}
          onApplyMine={async (clientOpId) => {
            await syncEngine.resolveConflictApplyMine(clientOpId);
            await refreshFromDexie();
          }}
          onClose={() => setShowConflictModal(false)}
        />
      )}

      {/* Navegação Inferior Fixa no Celular */}
      <nav
        aria-label="Navegação principal"
        aria-hidden={hideMobileNav}
        className={`md:hidden fixed bottom-0 left-0 right-0 z-40 bg-white/95 backdrop-blur-md border-t border-slate-200 pb-safe transition-all duration-150 ${
          hideMobileNav ? "translate-y-full opacity-0 pointer-events-none" : "translate-y-0 opacity-100"
        }`}
      >
        <div className={`grid ${canManageAdmin ? "grid-cols-4" : "grid-cols-3"} h-16 items-center`}>
          <button
            type="button"
            onClick={() => setActiveTab("checklist")}
            className={`min-h-[44px] flex flex-col items-center justify-center gap-0.5 ${
              activeTab === "checklist" ? "text-[#176b4d] font-bold" : "text-slate-500 font-medium"
            }`}
          >
            <ListChecks className="w-5 h-5" />
            <span className="text-[11px] whitespace-nowrap">Checklist</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab("resumo")}
            className={`min-h-[44px] flex flex-col items-center justify-center gap-0.5 ${
              activeTab === "resumo" ? "text-[#176b4d] font-bold" : "text-slate-500 font-medium"
            }`}
          >
            <PieChart className="w-5 h-5" />
            <span className="text-[11px] whitespace-nowrap">Resumo</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab("servicos_selos")}
            className={`min-h-[44px] flex flex-col items-center justify-center gap-0.5 ${
              activeTab === "servicos_selos"
                ? "text-[#176b4d] font-bold"
                : "text-slate-500 font-medium"
            }`}
          >
            <Wrench className="w-5 h-5" />
            <span className="text-[11px] whitespace-nowrap">Serviços</span>
          </button>

          {canManageAdmin && (
            <button
              type="button"
              onClick={() => setActiveTab("sync")}
              className={`min-h-[44px] flex flex-col items-center justify-center gap-0.5 relative ${
                activeTab === "sync" ? "text-[#176b4d] font-bold" : "text-slate-500 font-medium"
              }`}
            >
              <div className="relative">
                <RefreshCw className={`w-5 h-5 ${syncStatus.syncing ? "animate-spin" : ""}`} />
                {(totalPendingAttention > 0 || conflicts.length > 0) && (
                  <span className="absolute -top-1 -right-2 min-w-[16px] h-4 px-1 rounded-full bg-amber-600 text-white text-[10px] font-bold flex items-center justify-center font-mono-tabular">
                    {totalPendingAttention + conflicts.length}
                  </span>
                )}
              </div>
              <span className="text-[11px] whitespace-nowrap">Sync</span>
            </button>
          )}
        </div>
      </nav>
    </div>
  );
}
