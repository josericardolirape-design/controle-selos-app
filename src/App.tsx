import React, { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CheckSquare,
  Clock,
  CloudOff,
  ListChecks,
  LogOut,
  PieChart,
  RefreshCw,
  Wifi,
  Wrench,
} from "lucide-react";
import { AuthLoginView } from "./components/AuthLoginView";
import { formatElapsedClock, useElapsedClock } from "./components/ActionClockBanner";
import { ChecklistView } from "./components/ChecklistView";
import { ConflictResolutionModal } from "./components/ConflictResolutionModal";
import { PWAInstallButton } from "./components/PWAInstallButton";
import { useIsDesktop } from "./hooks/useIsDesktop";

const ResumoView = lazy(() =>
  import("./components/ResumoView").then((m) => ({ default: m.ResumoView })),
);
const ServicosSelosView = lazy(() =>
  import("./components/ServicosSelosView").then((m) => ({
    default: m.ServicosSelosView,
  })),
);
const SyncQueueView = lazy(() =>
  import("./components/SyncQueueView").then((m) => ({ default: m.SyncQueueView })),
);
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
  deleteEntireAreaDirect,
  deletePoligonalOrAreaDirect,
} from "./services/bulkPrevistosSync";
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

const TAB_THEMES: Record<
  ActiveTab,
  {
    label: string;
    shortLabel: string;
    subtitle: string;
    pageBg: string;
    headerBorder: string;
    desktopActive: string;
    desktopInactive: string;
    mobileActive: string;
    mobileTopBar: string;
    stripBg: string;
    stripText: string;
    dotBg: string;
  }
> = {
  checklist: {
    label: "Checklist",
    shortLabel: "Checklist",
    subtitle: "Vistorias e selos em campo",
    pageBg: "bg-[#f3f7f5]",
    headerBorder: "border-b-2 border-[#176b4d]",
    desktopActive: "bg-emerald-50 text-[#176b4d] border-emerald-300 font-bold shadow-xs",
    desktopInactive: "border-transparent text-slate-600 hover:bg-emerald-50/60 hover:text-[#176b4d]",
    mobileActive: "bg-emerald-50/90 text-[#176b4d] font-bold",
    mobileTopBar: "bg-[#176b4d]",
    stripBg: "bg-emerald-50/90 border-b border-emerald-200/80",
    stripText: "text-[#176b4d]",
    dotBg: "bg-[#176b4d]",
  },
  resumo: {
    label: "Resumo",
    shortLabel: "Resumo",
    subtitle: "Indicadores e relatórios em PDF",
    pageBg: "bg-[#f3f6fb]",
    headerBorder: "border-b-2 border-blue-700",
    desktopActive: "bg-blue-50 text-blue-700 border-blue-300 font-bold shadow-xs",
    desktopInactive: "border-transparent text-slate-600 hover:bg-blue-50/60 hover:text-blue-700",
    mobileActive: "bg-blue-50/90 text-blue-700 font-bold",
    mobileTopBar: "bg-blue-700",
    stripBg: "bg-blue-50/90 border-b border-blue-200/80",
    stripText: "text-blue-800",
    dotBg: "bg-blue-700",
  },
  servicos_selos: {
    label: "Serviços Selos",
    shortLabel: "Serviços",
    subtitle: "Orçamento, adições e supressões",
    pageBg: "bg-[#f6f4fb]",
    headerBorder: "border-b-2 border-[#5b21b6]",
    desktopActive: "bg-violet-50 text-[#5b21b6] border-violet-300 font-bold shadow-xs",
    desktopInactive: "border-transparent text-slate-600 hover:bg-violet-50/60 hover:text-[#5b21b6]",
    mobileActive: "bg-violet-50/90 text-[#5b21b6] font-bold",
    mobileTopBar: "bg-[#5b21b6]",
    stripBg: "bg-violet-50/90 border-b border-violet-200/80",
    stripText: "text-[#5b21b6]",
    dotBg: "bg-[#5b21b6]",
  },
  sync: {
    label: "Fila & Sync",
    shortLabel: "Sync",
    subtitle: "Sincronização e configurações",
    pageBg: "bg-[#faf7f2]",
    headerBorder: "border-b-2 border-amber-600",
    desktopActive: "bg-amber-50 text-amber-800 border-amber-300 font-bold shadow-xs",
    desktopInactive: "border-transparent text-slate-600 hover:bg-amber-50/60 hover:text-amber-800",
    mobileActive: "bg-amber-50/90 text-amber-800 font-bold",
    mobileTopBar: "bg-amber-600",
    stripBg: "bg-amber-50/90 border-b border-amber-200/80",
    stripText: "text-amber-900",
    dotBg: "bg-amber-600",
  },
};

const INITIAL_CACHE: LocalCacheState = {
  areas: [],
  construtoras: [],
  poligonaisPorArea: {},
  pares: [],
  regionMaps: {},
  selosEmAndamento: [],
  selosTodos: [],
  supportsServicosSelos: true,
  servicosSelosParserVersion: 5,
  lastSyncedAt: null,
  supportsBatch: true,
};

export default function App() {
  const isDesktop = useIsDesktop();
  const supabaseReady = isSupabaseConfigured();
  const [activeTab, setActiveTab] = useState<ActiveTab>("checklist");
  const [syncRegionMapTarget, setSyncRegionMapTarget] = useState<{
    localizacao: string;
    poligonal: string;
    nonce: number;
  } | null>(null);
  const [syncOpenAppsScriptNonce, setSyncOpenAppsScriptNonce] = useState<number | null>(null);
  const [visitedTabs, setVisitedTabs] = useState<Record<ActiveTab, boolean>>({
    checklist: true,
    resumo: false,
    servicos_selos: false,
    sync: false,
  });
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
  const [syncTabBusyLabel, setSyncTabBusyLabel] = useState<string | null>(null);
  const [servicosLookupTarget, setServicosLookupTarget] = useState<{
    localizacao: string;
    poligonal: string;
    numeroSelo: string;
    servicoIds: string[];
    requestId: number;
  } | null>(null);
  const lookupRequestCounterRef = useRef(0);

  const lastAutoSyncMsRef = useRef<number>(0);

  const switchTab = useCallback((nextTab: ActiveTab) => {
    const active = document.activeElement;
    if (active instanceof HTMLElement && active.tagName !== "BODY") {
      active.blur();
    }
    setActiveTab(nextTab);
    window.scrollTo({ top: 0, behavior: "auto" });
  }, []);

  const selosEmAndamento = useMemo(
    () =>
      cache.selosTodos && cache.selosTodos.length > 0
        ? cache.selosTodos.filter((s) => s.status === "em_andamento")
        : cache.selosEmAndamento,
    [cache.selosTodos, cache.selosEmAndamento],
  );

  const handleInspectSeloServicos = useCallback(
    (target: {
      localizacao: string;
      poligonal: string;
      numeroSelo: string;
      servicoIds: string[];
    }) => {
      lookupRequestCounterRef.current += 1;
      setServicosLookupTarget({
        ...target,
        requestId: lookupRequestCounterRef.current,
      });
      setActiveTab("servicos_selos");
    },
    [],
  );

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
        setAuthChecking(false);

        if (profile && navigator.onLine && supabaseReady) {
          lastAutoSyncMsRef.current = Date.now();
          void syncEngine.syncNow().then(() => {
            if (active) void refreshFromDexie();
          });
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
      if (document.visibilityState !== "visible" || !navigator.onLine || syncStatus.syncing) {
        return;
      }
      const hasPendingWork = syncStatus.pendingCount > 0 || syncStatus.errorCount > 0;
      const elapsed = Date.now() - lastAutoSyncMsRef.current;
      if (hasPendingWork) {
        lastAutoSyncMsRef.current = Date.now();
        // Há pendências: prioriza enviar/retry sem puxar tudo de novo
        void syncEngine.syncNow({ skipPull: true }).then(() => refreshFromDexie());
      } else if (elapsed > 60_000) {
        lastAutoSyncMsRef.current = Date.now();
        // Sem pendências: atualiza dados do servidor periodicamente
        void syncEngine.syncNow({ skipPull: false }).then(() => refreshFromDexie());
      }
    };

    const intervalId = window.setInterval(() => {
      if (navigator.onLine && (syncStatus.pendingCount > 0 || syncStatus.errorCount > 0)) {
        lastAutoSyncMsRef.current = Date.now();
        // Retry de fila no intervalo: não faz pull completo para evitar lentidão no celular
        void syncEngine.syncNow({ skipPull: true }).then(() => refreshFromDexie());
      }
    }, 45_000);

    document.addEventListener("visibilitychange", onVisibilityChange);
    return () => {
      document.removeEventListener("visibilitychange", onVisibilityChange);
      window.clearInterval(intervalId);
    };
  }, [
    supabaseReady,
    userProfile,
    syncEngine,
    refreshFromDexie,
    syncStatus.pendingCount,
    syncStatus.errorCount,
    syncStatus.syncing,
  ]);

  const triggerSync = useCallback(
    async (forceRetryAll = false, forceFullServicosPull = false) => {
      lastAutoSyncMsRef.current = Date.now();
      await syncEngine.syncNow({ forceRetryAll, forceFullServicosPull });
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
    link_localizacao?: string;
    rnl2_coluna_a?: string;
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
    link_localizacao?: string;
    rnl2_coluna_a?: string;
  }) => {
    await editLocalCadastroAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleDeletePoligonal = async (payload: {
    areaId: string;
    poligonalId: string;
    localizacao: string;
    poligonal: string;
    deleteEntireAreaIfLast?: boolean;
  }) => {
    if (supabaseReady && !navigator.onLine) {
      throw new Error("Conecte-se à internet para excluir a poligonal no servidor.");
    }
    const res = await deletePoligonalOrAreaDirect({
      supabase: supabaseReady ? getSupabaseClient() : null,
      areaId: payload.areaId,
      poligonalId: payload.poligonalId,
      localizacao: payload.localizacao,
      poligonal: payload.poligonal,
      deleteEntireAreaIfLast: payload.deleteEntireAreaIfLast,
    });
    await refreshFromDexie();
    return res;
  };

  const handleDeleteArea = async (payload: {
    areaId: string;
    localizacao: string;
  }) => {
    if (supabaseReady && !navigator.onLine) {
      throw new Error("Conecte-se à internet para excluir a localização no servidor.");
    }
    const res = await deleteEntireAreaDirect({
      supabase: supabaseReady ? getSupabaseClient() : null,
      areaId: payload.areaId,
      localizacao: payload.localizacao,
    });
    await refreshFromDexie();
    return res;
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
    laudo_pdf_url?: string | null;
  }) => {
    await createLocalSeloAndEnqueue(db, syncEngine, payload);
    await refreshFromDexie();
    if (navigator.onLine && supabaseReady) {
      void triggerSync();
    }
  };

  const handleAtualizarSelo = async (
    selo: SeloItem,
    payload: {
      data_inicio: string;
      data_fim: string | null;
      pendencia: string;
      laudo_pdf_url?: string | null;
    },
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
    precoUnitario?: number | null;
    responsavel: string;
    allowDuplicate?: boolean;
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
    setVisitedTabs((prev) => (prev[activeTab] ? prev : { ...prev, [activeTab]: true }));
  }, [activeTab]);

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
  const isSyncActivityRunning = syncStatus.syncing || Boolean(syncTabBusyLabel);
  const conflicts = outbox.filter((o) => o.status === "conflito");
  const currentTabTheme = TAB_THEMES[activeTab];

  return (
    <>
    <div className={`min-h-dvh flex flex-col ${currentTabTheme.pageBg} text-slate-900 transition-colors duration-200`}>
      {/* Top Bar */}
      <header className={`sticky top-0 z-30 h-14 bg-white/95 backdrop-blur-md ${currentTabTheme.headerBorder} print:hidden`}>
        <div className="max-w-6xl mx-auto h-full px-3 sm:px-5 flex items-center justify-between gap-2 lg:gap-3 overflow-x-auto app-scrollbar">
          <button
            type="button"
            onClick={() => switchTab("checklist")}
            className="text-sm lg:text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 flex items-center gap-2"
          >
            <span className={`w-7 h-7 rounded-lg ${currentTabTheme.dotBg} text-white flex items-center justify-center transition-colors`}>
              <CheckSquare className="w-4 h-4" />
            </span>
            <span className="truncate max-w-[140px] lg:max-w-none">Checklist de Obras</span>
          </button>

          <nav aria-label="Abas principais" className="hidden md:flex items-center gap-1 lg:gap-1.5 text-xs lg:text-sm shrink-0">
            <button
              type="button"
              onClick={() => switchTab("checklist")}
              className={`whitespace-nowrap shrink-0 px-2.5 lg:px-3 py-1.5 rounded-xl border transition-all flex items-center gap-1.5 ${
                activeTab === "checklist"
                  ? TAB_THEMES.checklist.desktopActive
                  : TAB_THEMES.checklist.desktopInactive
              }`}
            >
              <ListChecks className="w-4 h-4 text-[#176b4d]" />
              <span>Checklist</span>
            </button>
            <button
              type="button"
              onClick={() => switchTab("resumo")}
              className={`whitespace-nowrap shrink-0 px-2.5 lg:px-3 py-1.5 rounded-xl border transition-all flex items-center gap-1.5 ${
                activeTab === "resumo"
                  ? TAB_THEMES.resumo.desktopActive
                  : TAB_THEMES.resumo.desktopInactive
              }`}
            >
              <PieChart className="w-4 h-4 text-blue-700" />
              <span>Resumo</span>
            </button>
            <button
              type="button"
              onClick={() => switchTab("servicos_selos")}
              className={`whitespace-nowrap shrink-0 px-2.5 lg:px-3 py-1.5 rounded-xl border transition-all flex items-center gap-1.5 ${
                activeTab === "servicos_selos"
                  ? TAB_THEMES.servicos_selos.desktopActive
                  : TAB_THEMES.servicos_selos.desktopInactive
              }`}
            >
              <Wrench className="w-4 h-4 text-[#5b21b6]" />
              <span>Serviços Selos</span>
            </button>
            {canManageAdmin && (
              <FilaSyncTabButton
                active={activeTab === "sync"}
                busy={isSyncActivityRunning}
                busyLabel={syncTabBusyLabel || (syncStatus.syncing ? "Sincronizando..." : null)}
                pendingCount={totalPendingAttention + conflicts.length}
                onClick={() => switchTab("sync")}
              />
            )}
          </nav>

          <div className="flex items-center gap-2 shrink-0">
            {canManageAdmin ? (
              <button
                type="button"
                onClick={() => switchTab("sync")}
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
              <HeaderSyncButton
                syncing={syncStatus.syncing}
                disabled={syncStatus.syncing || !isOnline || !supabaseReady}
                totalPendingAttention={totalPendingAttention}
                onClick={() => void triggerSync(true)}
              />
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

      {/* Faixa indicadora da aba ativa (identificação imediata no celular e desktop) */}
      <div className={`${currentTabTheme.stripBg} px-4 py-1.5 text-xs transition-colors print:hidden`}>
        <div className="max-w-6xl mx-auto flex items-center justify-between gap-2">
          <div className={`flex items-center gap-2 font-bold ${currentTabTheme.stripText}`}>
            <span className={`w-2.5 h-2.5 rounded-full ${currentTabTheme.dotBg} shrink-0`} />
            <span>Aba ativa: {currentTabTheme.label}</span>
          </div>
          <span className="text-[11px] text-slate-600 hidden sm:inline">
            {activeTab === "servicos_selos" && !isDesktop
              ? "Quantidades, adições e supressões"
              : currentTabTheme.subtitle}
          </span>
        </div>
      </div>

      {/* Banner discreto de conflito ou erro de sincronização */}
      {conflicts.length > 0 && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-2 text-xs text-amber-950 print:hidden">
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
        <div className="bg-red-50 border-b border-red-200 px-4 py-2 text-xs text-red-900 print:hidden">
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
                onClick={() => switchTab("sync")}
                className="px-2.5 py-1 rounded-lg border border-red-300 text-red-800 font-semibold"
              >
                Ver fila
              </button>
            </div>
          </div>
        </div>
      )}

      {canManageAdmin && syncStatus.sheetsMirrorWarning && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-2 text-xs text-amber-950 print:hidden">
          <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-2">
            <span className="flex items-center gap-1.5 font-medium">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
              <span>{syncStatus.sheetsMirrorWarning}</span>
            </span>
            <button
              type="button"
              onClick={() => {
                setSyncOpenAppsScriptNonce(Date.now());
                switchTab("sync");
              }}
              className="px-2.5 py-1 rounded-lg border border-amber-300 text-amber-900 font-semibold"
            >
              Verificar Apps Script no Sync
            </button>
          </div>
        </div>
      )}

      {/* Conteúdo Principal */}
      <main className="flex-1 w-full min-w-0 max-w-6xl mx-auto px-3 sm:px-5 lg:px-6 pt-5 pb-24 md:pb-10 print:p-0 print:max-w-none">
        {visitedTabs.checklist && (
          <div className={activeTab === "checklist" ? "block" : "hidden print:hidden"}>
            <ChecklistView
              areas={cache.areas}
              construtoras={cache.construtoras}
              poligonaisPorArea={cache.poligonaisPorArea}
              poligonaisDetalhadas={cache.poligonaisDetalhadas}
              selosEmAndamento={selosEmAndamento}
              selosTodos={cache.selosTodos}
              gasUrl={gasUrl}
              isConnected={isOnline && supabaseReady}
              syncVersion={syncVersion}
              canManageCadastrosAndDeletes={canManageAdmin}
              regionMaps={cache.regionMaps}
              onOpenRegionMapUpload={
                canManageAdmin && isDesktop
                  ? (target) => {
                      setSyncRegionMapTarget({
                        localizacao: target.localizacao,
                        poligonal: target.poligonal,
                        nonce: Date.now(),
                      });
                      setVisitedTabs((prev) => ({ ...prev, sync: true }));
                      setActiveTab("sync");
                    }
                  : undefined
              }
              onRefreshPoligonais={async () => {}}
              onRefreshSelos={async () => {}}
              onCreateCadastro={handleCreateCadastro}
              onEditCadastro={handleEditCadastro}
              onDeletePoligonal={handleDeletePoligonal}
              onDeleteArea={handleDeleteArea}
              onRegistrarVistoria={handleRegistrarVistoria}
              onCriarSelo={handleCriarSelo}
              onAtualizarSelo={handleAtualizarSelo}
              onExcluirSelo={handleExcluirSelo}
            />
          </div>
        )}

        {visitedTabs.resumo && (
          <div className={activeTab === "resumo" ? "block" : "hidden print:hidden"}>
            <Suspense
              fallback={
                <div className="py-12 flex items-center justify-center gap-2 text-sm font-semibold text-slate-500">
                  <RefreshCw className="w-4 h-4 animate-spin text-blue-700" />
                  <span>Carregando resumo...</span>
                </div>
              }
            >
              <ResumoView
                construtoras={cache.construtoras}
                areas={cache.areas}
                poligonaisPorArea={cache.poligonaisPorArea}
                poligonaisDetalhadas={cache.poligonaisDetalhadas}
                selosEmAndamento={selosEmAndamento}
                selosTodos={cache.selosTodos}
                gasUrl={gasUrl}
                isOnline={isOnline}
                isConnected={isOnline && supabaseReady}
                canManageDeletes={canManageAdmin}
                syncVersion={syncVersion}
                onOpenSetup={() => void triggerSync(true)}
                onInspectSeloServicos={handleInspectSeloServicos}
              />
            </Suspense>
          </div>
        )}

        {visitedTabs.servicos_selos && (
          <div className={activeTab === "servicos_selos" ? "block" : "hidden print:hidden"}>
            <Suspense
              fallback={
                <div className="py-12 flex items-center justify-center gap-2 text-sm font-semibold text-slate-500">
                  <RefreshCw className="w-4 h-4 animate-spin text-[#5b21b6]" />
                  <span>Carregando serviços...</span>
                </div>
              }
            >
              <ServicosSelosView
                gasUrl={gasUrl}
                areas={cache.areas}
                poligonaisPorArea={cache.poligonaisPorArea}
                selosEmAndamento={selosEmAndamento}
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
                onOpenAppsScriptInSync={
                  canManageAdmin
                    ? () => {
                        setSyncOpenAppsScriptNonce(Date.now());
                        switchTab("sync");
                      }
                    : undefined
                }
                onUpdateServicoSelo={handleUpdateServicoSelo}
                onCreateServicoSelo={handleCreateServicoSelo}
                syncVersion={syncVersion}
                initialLookup={servicosLookupTarget}
              />
            </Suspense>
          </div>
        )}

        {visitedTabs.sync && canManageAdmin && (
          <div className={activeTab === "sync" ? "block" : "hidden print:hidden"}>
            <Suspense
              fallback={
                <div className="py-12 flex items-center justify-center gap-2 text-sm font-semibold text-slate-500">
                  <RefreshCw className="w-4 h-4 animate-spin text-amber-700" />
                  <span>Carregando fila e sincronização...</span>
                </div>
              }
            >
              <SyncQueueView
                outbox={outbox}
                syncStatus={syncStatus}
                userProfile={userProfile}
                gasBackupUrl={gasUrl}
                areas={cache.areas}
                poligonaisDetalhadas={cache.poligonaisDetalhadas}
                poligonaisPorArea={cache.poligonaisPorArea}
                selosReferencia={
                  cache.selosTodos && cache.selosTodos.length > 0 ? cache.selosTodos : selosEmAndamento
                }
                regionMaps={cache.regionMaps}
                initialSubTab={syncRegionMapTarget ? "mapa_regiao" : null}
                initialRegionMapTarget={syncRegionMapTarget}
                initialOpenAppsScriptNonce={syncOpenAppsScriptNonce}
                onSyncNow={() => triggerSync(true)}
                onRemoveItem={async (clientOpId) => {
                  await syncEngine.removeOutboxItem(clientOpId);
                  await refreshFromDexie();
                }}
                onOpenConflictModal={() => setShowConflictModal(true)}
                onUpdateGasBackupUrl={handleUpdateGasBackupUrl}
                onAppsScriptValidated={(parserVersion) =>
                  setCache((prev) => ({
                    ...prev,
                    supportsServicosSelos: true,
                    servicosSelosParserVersion: parserVersion,
                  }))
                }
                onCreateCadastro={handleCreateCadastro}
                onMigrationComplete={(forceFullServicosPull) =>
                  triggerSync(false, Boolean(forceFullServicosPull))
                }
                onBusyChange={setSyncTabBusyLabel}
                onSignOut={handleSignOut}
              />
            </Suspense>
          </div>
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

    </div>

    {/* Navegação Inferior Fixa no Celular */}
    <nav
      aria-label="Navegação principal"
      className="md:hidden fixed bottom-0 left-0 right-0 z-40 bg-white border-t border-slate-200 shadow-[0_-4px_16px_rgba(15,23,42,0.08)] pb-safe print:hidden"
    >
      <div className={`grid ${canManageAdmin ? "grid-cols-4" : "grid-cols-3"} h-16 items-stretch`}>
        <button
          type="button"
          onClick={() => switchTab("checklist")}
          className={`relative min-h-[44px] flex flex-col items-center justify-center gap-0.5 transition-colors ${
            activeTab === "checklist"
              ? TAB_THEMES.checklist.mobileActive
              : "text-slate-500 font-medium"
          }`}
        >
          {activeTab === "checklist" && (
            <span className={`absolute top-0 left-2 right-2 h-[3px] rounded-b-full ${TAB_THEMES.checklist.mobileTopBar}`} />
          )}
          <ListChecks className={`w-5 h-5 ${activeTab === "checklist" ? "text-[#176b4d]" : "text-emerald-700/60"}`} />
          <span className="text-[11px] whitespace-nowrap">Checklist</span>
        </button>

        <button
          type="button"
          onClick={() => switchTab("resumo")}
          className={`relative min-h-[44px] flex flex-col items-center justify-center gap-0.5 transition-colors ${
            activeTab === "resumo"
              ? TAB_THEMES.resumo.mobileActive
              : "text-slate-500 font-medium"
          }`}
        >
          {activeTab === "resumo" && (
            <span className={`absolute top-0 left-2 right-2 h-[3px] rounded-b-full ${TAB_THEMES.resumo.mobileTopBar}`} />
          )}
          <PieChart className={`w-5 h-5 ${activeTab === "resumo" ? "text-blue-700" : "text-blue-700/60"}`} />
          <span className="text-[11px] whitespace-nowrap">Resumo</span>
        </button>

        <button
          type="button"
          onClick={() => switchTab("servicos_selos")}
          className={`relative min-h-[44px] flex flex-col items-center justify-center gap-0.5 transition-colors ${
            activeTab === "servicos_selos"
              ? TAB_THEMES.servicos_selos.mobileActive
              : "text-slate-500 font-medium"
          }`}
        >
          {activeTab === "servicos_selos" && (
            <span className={`absolute top-0 left-2 right-2 h-[3px] rounded-b-full ${TAB_THEMES.servicos_selos.mobileTopBar}`} />
          )}
          <Wrench className={`w-5 h-5 ${activeTab === "servicos_selos" ? "text-[#5b21b6]" : "text-violet-700/60"}`} />
          <span className="text-[11px] whitespace-nowrap">Serviços</span>
        </button>

        {canManageAdmin && (
          <button
            type="button"
            onClick={() => switchTab("sync")}
            className={`relative min-h-[44px] flex flex-col items-center justify-center gap-0.5 transition-colors ${
              activeTab === "sync"
                ? TAB_THEMES.sync.mobileActive
                : "text-slate-500 font-medium"
            }`}
          >
            {activeTab === "sync" && (
              <span className={`absolute top-0 left-2 right-2 h-[3px] rounded-b-full ${TAB_THEMES.sync.mobileTopBar}`} />
            )}
            <div className="relative">
              <RefreshCw className={`w-5 h-5 ${isSyncActivityRunning ? "animate-spin" : ""} ${activeTab === "sync" ? "text-amber-700" : "text-amber-700/60"}`} />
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
    </>
  );
}

const HeaderSyncButton: React.FC<{
  syncing: boolean;
  disabled: boolean;
  totalPendingAttention: number;
  onClick: () => void;
}> = ({ syncing, disabled, totalPendingAttention, onClick }) => {
  const elapsedSeconds = useElapsedClock(syncing);
  return (
    <button
      type="button"
      onClick={onClick}
      disabled={disabled}
      className="min-h-[40px] px-3 sm:px-3.5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs font-semibold whitespace-nowrap shrink-0 flex items-center gap-1.5 transition-colors"
    >
      <RefreshCw className={`w-3.5 h-3.5 ${syncing ? "animate-spin" : ""}`} />
      <span>
        {syncing
          ? "Sincronizando..."
          : totalPendingAttention > 0
            ? `Enviar (${totalPendingAttention})`
            : "Sincronizar"}
      </span>
      {syncing && (
        <span className="inline-flex items-center gap-1 pl-1 ml-0.5 border-l border-white/25 font-mono-tabular text-[11px]">
          <Clock className="w-3 h-3 shrink-0" />
          <span>{formatElapsedClock(elapsedSeconds)}</span>
        </span>
      )}
    </button>
  );
};

const FilaSyncTabButton: React.FC<{
  active: boolean;
  busy: boolean;
  busyLabel: string | null;
  pendingCount: number;
  onClick: () => void;
}> = ({ active, busy, busyLabel, pendingCount, onClick }) => {
  const elapsedSeconds = useElapsedClock(busy);
  return (
    <button
      type="button"
      onClick={onClick}
      title={busy && busyLabel ? busyLabel : "Fila e sincronização"}
      className={`whitespace-nowrap shrink-0 px-3 py-1.5 rounded-xl border transition-all flex items-center gap-1.5 ${
        active ? TAB_THEMES.sync.desktopActive : TAB_THEMES.sync.desktopInactive
      }`}
    >
      <RefreshCw
        className={`w-4 h-4 text-amber-700 ${busy ? "animate-spin" : ""}`}
      />
      <span>Fila &amp; Sync</span>
      {busy ? (
        <span className="inline-flex items-center gap-1 rounded-md bg-amber-100 border border-amber-300 px-1.5 py-0.5 font-mono-tabular text-[10px] font-bold text-amber-900">
          <Clock className="w-2.5 h-2.5 shrink-0" />
          <span>{formatElapsedClock(elapsedSeconds)}</span>
        </span>
      ) : (
        pendingCount > 0 && (
          <span className="font-mono-tabular text-[11px] font-bold text-amber-800">
            ({pendingCount})
          </span>
        )
      )}
    </button>
  );
};
