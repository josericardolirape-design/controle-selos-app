import React, { useCallback, useEffect, useRef, useState } from "react";
import {
  CheckSquare,
  ListChecks,
  PieChart,
  RefreshCw,
  Wrench,
} from "lucide-react";
import { ChecklistView } from "./components/ChecklistView";
import { ResumoView } from "./components/ResumoView";
import { ServicosSelosView } from "./components/ServicosSelosView";
import {
  GasApiError,
  fetchBootstrapOrLegacy,
  fetchPoligonais,
  fetchSelos,
  gasPost,
  getStoredGasUrl,
  loadCache,
  loadQueue,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  saveCache,
  saveQueue,
  setStoredGasUrl,
} from "./services/checklistClient";
import type {
  AreaItem,
  LocalCacheState,
  QueuedOperation,
  SeloItem,
} from "./types/checklist";

type ActiveTab = "checklist" | "resumo" | "servicos_selos";

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>("checklist");
  const [gasUrl, setGasUrl] = useState<string>(() => getStoredGasUrl());
  const [cache, setCache] = useState<LocalCacheState>(() => loadCache());
  const [queue, setQueue] = useState<QueuedOperation[]>(() => loadQueue());
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncNotice, setSyncNotice] = useState<string | null>(null);
  const [isLocationSearching, setIsLocationSearching] = useState(false);
  const [isInputFocused, setIsInputFocused] = useState(false);
  const [isKeyboardOpen, setIsKeyboardOpen] = useState(false);

  const syncingRef = useRef(false);
  const blurTimerRef = useRef<number | null>(null);
  const isConnected = Boolean(gasUrl.trim());
  const hideMobileNav = isLocationSearching || isInputFocused || isKeyboardOpen;

  // Retract mobile bottom nav when typing or when virtual keyboard opens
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

  // Persist cache & queue automatically
  useEffect(() => {
    saveCache(cache);
  }, [cache]);

  useEffect(() => {
    saveQueue(queue);
  }, [queue]);

  const refreshAllFromSheet = useCallback(
    async (overrideUrl?: string) => {
      const effectiveConnected = Boolean((overrideUrl ?? gasUrl).trim());
      if (!effectiveConnected) return;
      setIsSyncing(true);
      try {
        const nextCache = await fetchBootstrapOrLegacy(cache, overrideUrl);
        setCache(nextCache);
      } catch (err) {
        setSyncNotice(err instanceof Error ? err.message : "Erro ao atualizar dados da planilha.");
        window.setTimeout(() => setSyncNotice(null), 5000);
      } finally {
        setIsSyncing(false);
      }
    },
    [gasUrl, cache],
  );

  const handleUpdateGasUrl = useCallback(
    async (nextUrl: string) => {
      const cleaned = nextUrl.trim();
      setStoredGasUrl(cleaned);
      setGasUrl(cleaned);
      await refreshAllFromSheet(cleaned);
    },
    [refreshAllFromSheet],
  );

  // Initial load on mount when connected
  useEffect(() => {
    if (!isConnected) return;
    void fetchBootstrapOrLegacy(loadCache())
      .then((next) => setCache(next))
      .catch(() => {
        // silent background load failure keeps local cache usable
      });
  }, [isConnected]);

  // Background queue flusher (supports v2 /api/batch and automatic v1 fallback)
  const flushQueue = useCallback(
    async (explicitQueue?: QueuedOperation[]) => {
      if (!isConnected || syncingRef.current) return;
      const currentQueue = explicitQueue ?? loadQueue();
      const pending = currentQueue.filter((q) => q.status === "pendente" || q.status === "erro");
      if (pending.length === 0) return;

      syncingRef.current = true;
      setIsSyncing(true);

      const idMap = new Map<string, string>();
      const rewriteRoute = (route: string) => {
        for (const [tempId, realId] of idMap.entries()) {
          if (route.includes(tempId)) {
            return route.replace(tempId, realId);
          }
        }
        return route;
      };

      const remaining: QueuedOperation[] = [];
      let usedBatch = cache.supportsBatch === true;

      try {
        if (usedBatch && pending.length > 1) {
          const ops = pending.map((op) => ({
            route: rewriteRoute(op.route),
            method: op.method,
            payload: op.payload,
          }));
          try {
            const batchRes = await gasPost<{
              ok: true;
              results: Array<{
                index: number;
                ok: boolean;
                result?: { selo?: SeloItem; area?: AreaItem };
                error?: { message: string; code: string };
              }>;
            }>("/api/batch", "POST", { operacoes: ops });

            batchRes.results.forEach((entry, idx) => {
              const op = pending[idx];
              if (!entry.ok) {
                remaining.push({
                  ...op,
                  status: "erro",
                  errorMessage: entry.error?.message || "Erro ao sincronizar.",
                  errorCode: entry.error?.code,
                });
              } else if (op.type === "criar_selo" && entry.result?.selo) {
                const realSelo = entry.result.selo;
                setCache((prev) => ({
                  ...prev,
                  selosEmAndamento: prev.selosEmAndamento.map((s) =>
                    normalizeArea(s.localizacao) === normalizeArea(realSelo.localizacao) &&
                    normalizeText(s.poligonal) === normalizeText(realSelo.poligonal) &&
                    normalizeSeal(s.numero_selo) === normalizeSeal(realSelo.numero_selo)
                      ? { ...realSelo, _pending: false }
                      : s,
                  ),
                }));
              }
            });
            setQueue(remaining);
            return;
          } catch (err) {
            if (err instanceof GasApiError && err.code === "not_found") {
              usedBatch = false;
              setCache((prev) => ({ ...prev, supportsBatch: false }));
            } else {
              throw err;
            }
          }
        }

        // Sequential execution (for single item or v1 backend)
        for (let i = 0; i < pending.length; i += 1) {
          const op = pending[i];
          const targetRoute = rewriteRoute(op.route);
          try {
            const res = await gasPost<{
              ok: true;
              selo?: SeloItem;
              area?: AreaItem;
            }>(targetRoute, op.method, op.payload);

            if (op.type === "criar_selo" && res.selo) {
              const realSelo = res.selo;
              const tempId = (op.payload._tempId as string | undefined) || "";
              if (tempId) idMap.set(tempId, realSelo.id);
              setCache((prev) => ({
                ...prev,
                selosEmAndamento: prev.selosEmAndamento.map((s) =>
                  s.id === tempId ||
                  (normalizeArea(s.localizacao) === normalizeArea(realSelo.localizacao) &&
                    normalizeText(s.poligonal) === normalizeText(realSelo.poligonal) &&
                    normalizeSeal(s.numero_selo) === normalizeSeal(realSelo.numero_selo))
                    ? { ...realSelo, _pending: false }
                    : s,
                ),
              }));
            } else if (op.type === "atualizar_selo" && res.selo) {
              const updated = res.selo;
              setCache((prev) => ({
                ...prev,
                selosEmAndamento:
                  updated.status === "finalizado"
                    ? prev.selosEmAndamento.filter((s) => s.id !== updated.id)
                    : prev.selosEmAndamento.map((s) =>
                        s.id === updated.id ? { ...updated, _pending: false } : s,
                      ),
              }));
            } else if (op.type === "criar_cadastro" && res.area) {
              const savedArea = res.area;
              setCache((prev) => {
                const filtered = prev.areas.filter(
                  (a) => normalizeArea(a.nome) !== normalizeArea(savedArea.nome),
                );
                return {
                  ...prev,
                  areas: [...filtered, savedArea].sort((a, b) =>
                    a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }),
                  ),
                };
              });
            }
          } catch (err) {
            const msg = err instanceof Error ? err.message : "Falha ao enviar para a planilha.";
            const code = err instanceof GasApiError ? err.code : "storage_error";
            remaining.push({
              ...op,
              route: targetRoute,
              status: "erro",
              errorMessage: msg,
              errorCode: code,
            });
          }
        }
        setQueue(remaining);
      } catch (err) {
        const msg = err instanceof Error ? err.message : "Erro de conexão ao sincronizar.";
        setQueue(
          pending.map((op) => ({
            ...op,
            status: "erro",
            errorMessage: msg,
          })),
        );
      } finally {
        syncingRef.current = false;
        setIsSyncing(false);
      }
    },
    [isConnected, cache.supportsBatch],
  );

  // Auto-flush queue when coming back online
  useEffect(() => {
    const onOnline = () => {
      if (isConnected) void flushQueue();
    };
    window.addEventListener("online", onOnline);
    return () => window.removeEventListener("online", onOnline);
  }, [isConnected, flushQueue]);

  const enqueueAndFlush = useCallback(
    (op: Omit<QueuedOperation, "localId" | "createdAt" | "status">) => {
      const fullOp: QueuedOperation = {
        ...op,
        localId: crypto.randomUUID ? crypto.randomUUID() : `op_${Date.now()}_${Math.random()}`,
        createdAt: new Date().toISOString(),
        status: "pendente",
      };
      const nextQueue = [...loadQueue(), fullOp];
      saveQueue(nextQueue);
      setQueue(nextQueue);
      if (isConnected && navigator.onLine) {
        void flushQueue(nextQueue);
      }
    },
    [isConnected, flushQueue],
  );

  const handleRefreshPoligonais = useCallback(
    async (localizacao: string) => {
      if (!isConnected) return;
      try {
        const polys = await fetchPoligonais(localizacao);
        const areaKey = normalizeArea(localizacao);
        setCache((prev) => ({
          ...prev,
          poligonaisPorArea: {
            ...prev.poligonaisPorArea,
            [areaKey]: polys,
          },
        }));
      } catch {
        // ignore background refresh errors
      }
    },
    [isConnected],
  );

  const handleRefreshSelos = useCallback(
    async (localizacao: string, poligonal: string) => {
      if (!isConnected) return;
      try {
        const remoteSelos = await fetchSelos(localizacao, poligonal);
        const areaKey = normalizeArea(localizacao);
        const polyKey = normalizeText(poligonal);
        setCache((prev) => {
          const others = prev.selosEmAndamento.filter(
            (s) =>
              normalizeArea(s.localizacao) !== areaKey || normalizeText(s.poligonal) !== polyKey,
          );
          const pendingLocal = prev.selosEmAndamento.filter(
            (s) =>
              s._pending &&
              normalizeArea(s.localizacao) === areaKey &&
              normalizeText(s.poligonal) === polyKey &&
              !remoteSelos.some(
                (r) => normalizeSeal(r.numero_selo) === normalizeSeal(s.numero_selo),
              ),
          );
          return {
            ...prev,
            selosEmAndamento: [...others, ...remoteSelos, ...pendingLocal],
          };
        });
      } catch {
        // ignore background refresh errors
      }
    },
    [isConnected],
  );

  const handleCreateCadastro = async (payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
  }) => {
    const areaKey = normalizeArea(payload.localizacao);
    const existing = cache.areas.find((a) => normalizeArea(a.nome) === areaKey);
    if (
      existing &&
      existing.construtora !== "Sem construtora" &&
      normalizeText(existing.construtora) !== normalizeText(payload.construtora)
    ) {
      throw new Error(
        `A localização ${existing.nome} já está vinculada à construtora ${existing.construtora}.`,
      );
    }

    setCache((prev) => {
      const nextAreas = existing
        ? prev.areas.map((a) =>
            normalizeArea(a.nome) === areaKey
              ? { ...a, construtora: payload.construtora }
              : a,
          )
        : [
            ...prev.areas,
            {
              id: `temp_area_${Date.now()}`,
              nome: payload.localizacao,
              construtora: payload.construtora,
            },
          ].sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }));

      const currentPolys = prev.poligonaisPorArea[areaKey] || [];
      const hasPoly = currentPolys.some(
        (p) => normalizeText(p) === normalizeText(payload.poligonal),
      );
      const nextPolys = hasPoly
        ? currentPolys
        : [...currentPolys, payload.poligonal].sort((a, b) =>
            a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
          );

      const nextCompanies = Array.from(
        new Set([...prev.construtoras, payload.construtora]),
      ).sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base" }));

      return {
        ...prev,
        areas: nextAreas,
        construtoras: nextCompanies,
        poligonaisPorArea: { ...prev.poligonaisPorArea, [areaKey]: nextPolys },
      };
    });

    enqueueAndFlush({
      type: "criar_cadastro",
      label: `Cadastro: ${payload.localizacao} · ${payload.poligonal}`,
      route: "/api/cadastros",
      method: "POST",
      payload,
    });
  };

  const handleEditCadastro = async (payload: {
    area_id: string;
    localizacao_original: string;
    poligonal_original: string;
    localizacao: string;
    poligonal: string;
    construtora: string;
  }) => {
    const oldAreaKey = normalizeArea(payload.localizacao_original);
    const newAreaKey = normalizeArea(payload.localizacao);

    setCache((prev) => {
      const nextAreas = prev.areas.map((a) =>
        a.id === payload.area_id || normalizeArea(a.nome) === oldAreaKey
          ? { ...a, nome: payload.localizacao, construtora: payload.construtora }
          : a,
      );
      const oldPolys = prev.poligonaisPorArea[oldAreaKey] || [];
      const updatedPolys = oldPolys.map((p) =>
        normalizeText(p) === normalizeText(payload.poligonal_original) ? payload.poligonal : p,
      );
      const nextMap = { ...prev.poligonaisPorArea };
      if (oldAreaKey !== newAreaKey) delete nextMap[oldAreaKey];
      nextMap[newAreaKey] = updatedPolys;

      const nextSelos = prev.selosEmAndamento.map((s) =>
        normalizeArea(s.localizacao) === oldAreaKey
          ? {
              ...s,
              localizacao: payload.localizacao,
              poligonal:
                normalizeText(s.poligonal) === normalizeText(payload.poligonal_original)
                  ? payload.poligonal
                  : s.poligonal,
            }
          : s,
      );
      return {
        ...prev,
        areas: nextAreas,
        poligonaisPorArea: nextMap,
        selosEmAndamento: nextSelos,
      };
    });

    enqueueAndFlush({
      type: "editar_cadastro",
      label: `Editar cadastro: ${payload.localizacao} · ${payload.poligonal}`,
      route: "/api/cadastros",
      method: "PATCH",
      payload,
    });
  };

  const handleRegistrarVistoria = async (payload: {
    localizacao: string;
    poligonal: string;
    data_visitoria: string;
    efetivo: number;
  }) => {
    setCache((prev) => {
      const filteredPares = prev.pares.filter(
        (p) =>
          normalizeArea(p.localizacao) !== normalizeArea(payload.localizacao) ||
          normalizeText(p.poligonal) !== normalizeText(payload.poligonal),
      );
      return {
        ...prev,
        pares: [
          { localizacao: payload.localizacao, poligonal: payload.poligonal },
          ...filteredPares,
        ].slice(0, 12),
      };
    });

    enqueueAndFlush({
      type: "registrar_vistoria",
      label: `Vistoria (${payload.efetivo} p.): ${payload.localizacao} · ${payload.poligonal}`,
      route: "/api/visitorias",
      method: "POST",
      payload,
    });
  };

  const handleCriarSelo = async (payload: {
    numero_selo: string;
    localizacao: string;
    poligonal: string;
    data_inicio: string;
  }) => {
    const areaKey = normalizeArea(payload.localizacao);
    const polyKey = normalizeText(payload.poligonal);
    const sealKey = normalizeSeal(payload.numero_selo);

    const dup = cache.selosEmAndamento.find(
      (s) =>
        normalizeArea(s.localizacao) === areaKey &&
        normalizeText(s.poligonal) === polyKey &&
        normalizeSeal(s.numero_selo) === sealKey,
    );
    if (dup) {
      throw new Error(
        `O selo ${dup.numero_selo} já está em andamento em ${dup.localizacao} (${dup.poligonal}).`,
      );
    }

    const tempId = `temp_selo_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const newSeal: SeloItem = {
      id: tempId,
      numero_selo: payload.numero_selo,
      localizacao: payload.localizacao,
      poligonal: payload.poligonal,
      data_inicio: payload.data_inicio,
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      _pending: true,
    };

    setCache((prev) => {
      const filteredPares = prev.pares.filter(
        (p) => normalizeArea(p.localizacao) !== areaKey || normalizeText(p.poligonal) !== polyKey,
      );
      return {
        ...prev,
        selosEmAndamento: [...prev.selosEmAndamento, newSeal],
        pares: [
          { localizacao: payload.localizacao, poligonal: payload.poligonal },
          ...filteredPares,
        ].slice(0, 12),
      };
    });

    enqueueAndFlush({
      type: "criar_selo",
      label: `Novo selo ${payload.numero_selo} · ${payload.localizacao}`,
      route: "/api/selos",
      method: "POST",
      payload: { ...payload, _tempId: tempId },
    });
  };

  const handleAtualizarSelo = async (
    selo: SeloItem,
    payload: { data_inicio: string; data_fim: string | null; pendencia: string },
  ) => {
    const nextStatus = payload.data_fim ? "finalizado" : "em_andamento";

    setCache((prev) => ({
      ...prev,
      selosEmAndamento:
        nextStatus === "finalizado"
          ? prev.selosEmAndamento.filter((s) => s.id !== selo.id)
          : prev.selosEmAndamento.map((s) =>
              s.id === selo.id
                ? {
                    ...s,
                    data_inicio: payload.data_inicio,
                    data_fim: payload.data_fim,
                    pendencia: payload.pendencia,
                    _pending: true,
                  }
                : s,
            ),
    }));

    enqueueAndFlush({
      type: "atualizar_selo",
      label: `${payload.data_fim ? "Finalizar" : "Atualizar"} selo ${selo.numero_selo}`,
      route: `/api/selos/${encodeURIComponent(selo.id)}`,
      method: "PATCH",
      payload,
    });
  };

  const handleExcluirSelo = async (selo: SeloItem) => {
    setCache((prev) => ({
      ...prev,
      selosEmAndamento: prev.selosEmAndamento.filter((s) => s.id !== selo.id),
    }));

    // Se o selo ainda nem foi enviado para o servidor, apenas remova da fila local!
    if (selo.id.startsWith("temp_selo_")) {
      const nextQueue = loadQueue().filter(
        (op) => op.payload._tempId !== selo.id && !op.route.includes(selo.id),
      );
      setQueue(nextQueue);
      return;
    }

    enqueueAndFlush({
      type: "excluir_selo",
      label: `Excluir selo ${selo.numero_selo}`,
      route: `/api/selos/${encodeURIComponent(selo.id)}`,
      method: "DELETE",
      payload: {},
    });
  };

  const pendingCount = queue.length;
  const errorItems = queue.filter((q) => q.status === "erro");

  return (
    <div className="min-h-screen flex flex-col bg-[#f4f6f5] text-slate-900">
      {/* Top Bar Contract: 3 zonas (Brand — 2 links desktop — 1 ação primária) */}
      <header className="sticky top-0 z-30 h-14 bg-white/95 backdrop-blur-md border-b border-slate-200">
        <div className="max-w-6xl mx-auto h-full px-4 sm:px-6 flex items-center justify-between gap-8">
          <button
            type="button"
            onClick={() => setActiveTab("checklist")}
            className="text-base sm:text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 flex items-center gap-2"
          >
            <span className="w-7 h-7 rounded-lg bg-[#176b4d] text-white flex items-center justify-center">
              <CheckSquare className="w-4 h-4" />
            </span>
            <span>Checklist de Obras</span>
          </button>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600">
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
          </nav>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => {
                if (pendingCount > 0) {
                  void flushQueue();
                } else {
                  void refreshAllFromSheet();
                }
              }}
              disabled={isSyncing}
              className="min-h-[40px] px-3.5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-70 text-white text-xs font-semibold whitespace-nowrap shrink-0 flex items-center gap-1.5 transition-colors"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${isSyncing ? "animate-spin" : ""}`} />
              <span>
                {isSyncing
                  ? "Sincronizando..."
                  : pendingCount > 0
                    ? `Enviar (${pendingCount})`
                    : "Sincronizar"}
              </span>
            </button>
          </div>
        </div>
      </header>

      {/* Aviso não bloqueante caso haja erro de sincronização */}
      {syncNotice && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-2 text-xs text-amber-900 text-center">
          {syncNotice}
        </div>
      )}

      {errorItems.length > 0 && (
        <div className="bg-red-50 border-b border-red-200 px-4 py-2 text-xs text-red-900">
          <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-2">
            <span>
              {errorItems.length}{" "}
              {errorItems.length === 1 ? "registro aguarda reenvio" : "registros aguardam reenvio"}:{" "}
              {errorItems[0].errorMessage || "erro ao gravar na planilha."}
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => void flushQueue()}
                disabled={isSyncing}
                className="px-2.5 py-1 rounded-lg bg-red-700 text-white font-semibold"
              >
                Reenviar
              </button>
              <button
                type="button"
                onClick={() => setQueue((prev) => prev.filter((q) => q.status !== "erro"))}
                className="px-2.5 py-1 rounded-lg border border-red-300 text-red-800 font-semibold"
              >
                Descartar
              </button>
            </div>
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
            selosEmAndamento={cache.selosEmAndamento}
            isConnected={isConnected}
            onRefreshPoligonais={handleRefreshPoligonais}
            onRefreshSelos={handleRefreshSelos}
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
            selosEmAndamento={cache.selosEmAndamento}
            isConnected={isConnected}
            onOpenSetup={() => void refreshAllFromSheet()}
          />
        )}

        {activeTab === "servicos_selos" && (
          <ServicosSelosView
            gasUrl={gasUrl}
            areas={cache.areas}
            poligonaisPorArea={cache.poligonaisPorArea}
            selosEmAndamento={cache.selosEmAndamento}
            selosTodos={cache.selosTodos}
            isConnected={isConnected}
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
            onUpdateGasUrl={handleUpdateGasUrl}
            onSearchFocusChange={setIsLocationSearching}
          />
        )}
      </main>

      {/* Navegação Inferior Fixa no Celular (se recolhe ao buscar localização ou digitar) */}
      <nav
        aria-label="Navegação principal"
        aria-hidden={hideMobileNav}
        className={`md:hidden fixed bottom-0 left-0 right-0 z-40 bg-white/95 backdrop-blur-md border-t border-slate-200 pb-safe transition-all duration-150 ${
          hideMobileNav ? "translate-y-full opacity-0 pointer-events-none" : "translate-y-0 opacity-100"
        }`}
      >
        <div className="grid grid-cols-3 h-16 items-center">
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
            <span className="text-[11px] whitespace-nowrap">Serviços Selos</span>
          </button>
        </div>
      </nav>
    </div>
  );
}
