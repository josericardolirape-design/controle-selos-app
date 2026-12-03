import React from "react";
import { AlertTriangle, CheckCircle2, Clock, RefreshCw, Trash2, UploadCloud } from "lucide-react";
import type { QueuedOperation } from "../types/checklist";

interface SyncQueueViewProps {
  queue: QueuedOperation[];
  isConnected: boolean;
  isSyncing: boolean;
  onFlushQueue: () => Promise<void>;
  onRemoveItem: (localId: string) => void;
  onClearErrors: () => void;
  onOpenSetup: () => void;
}

export const SyncQueueView: React.FC<SyncQueueViewProps> = ({
  queue,
  isConnected,
  isSyncing,
  onFlushQueue,
  onRemoveItem,
  onClearErrors,
  onOpenSetup,
}) => {
  const errorCount = queue.filter((q) => q.status === "erro").length;

  return (
    <div className="space-y-6">
      <div className="space-y-1.5">
        <p className="text-xs font-semibold tracking-wider text-[#176b4d] uppercase">
          Sincronização rápida
        </p>
        <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
          Fila de envio
        </h1>
        <p className="text-sm text-slate-600 max-w-2xl">
          Todos os lançamentos feitos no celular são salvos localmente primeiro e enviados em
          segundo plano para o Google Planilhas sem travar a tela.
        </p>
      </div>

      {!isConnected && (
        <div className="bg-amber-50 border border-amber-200 rounded-2xl p-4 sm:p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="space-y-1">
            <h2 className="text-sm font-bold text-amber-950">
              Modo local ativo (aguardando URL da planilha)
            </h2>
            <p className="text-xs text-amber-800">
              Seus registros ficam guardados com segurança neste aparelho até você conectar o link
              do Google Apps Script.
            </p>
          </div>
          <button
            type="button"
            onClick={onOpenSetup}
            className="h-11 px-4 rounded-xl bg-amber-900 text-white text-xs font-semibold whitespace-nowrap shrink-0"
          >
            Conectar planilha
          </button>
        </div>
      )}

      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-bold text-slate-900">
              Operações pendentes ({queue.length})
            </h2>
            <p className="text-xs text-slate-500">
              {queue.length === 0
                ? "Tudo sincronizado com a planilha."
                : "Clique em enviar para sincronizar agora."}
            </p>
          </div>
          <div className="flex items-center gap-2">
            {errorCount > 0 && (
              <button
                type="button"
                onClick={onClearErrors}
                className="min-h-[44px] px-3.5 rounded-xl border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                Limpar erros
              </button>
            )}
            <button
              type="button"
              disabled={!isConnected || isSyncing || queue.length === 0}
              onClick={() => void onFlushQueue()}
              className="min-h-[44px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-2"
            >
              {isSyncing ? (
                <RefreshCw className="w-4 h-4 animate-spin" />
              ) : (
                <UploadCloud className="w-4 h-4" />
              )}
              <span>{isSyncing ? "Enviando..." : "Enviar agora"}</span>
            </button>
          </div>
        </div>

        {queue.length === 0 ? (
          <div className="py-8 text-center space-y-2">
            <CheckCircle2 className="w-8 h-8 text-[#176b4d] mx-auto" />
            <p className="text-sm font-medium text-slate-700">
              Nenhuma operação aguardando envio.
            </p>
          </div>
        ) : (
          <div className="divide-y divide-slate-100">
            {queue.map((item) => (
              <div
                key={item.localId}
                className="py-3.5 flex items-start justify-between gap-3"
              >
                <div className="min-w-0 space-y-1">
                  <div className="flex items-center gap-2">
                    {item.status === "erro" ? (
                      <AlertTriangle className="w-4 h-4 text-red-600 shrink-0" />
                    ) : item.status === "enviando" ? (
                      <RefreshCw className="w-4 h-4 text-[#176b4d] animate-spin shrink-0" />
                    ) : (
                      <Clock className="w-4 h-4 text-amber-600 shrink-0" />
                    )}
                    <span className="text-sm font-semibold text-slate-900 truncate">
                      {item.label}
                    </span>
                  </div>
                  <div className="text-xs text-slate-500 font-mono-tabular">
                    {item.method} {item.route} <span aria-hidden="true">·</span>{" "}
                    {new Date(item.createdAt).toLocaleTimeString("pt-BR")}
                  </div>
                  {item.errorMessage && (
                    <div className="text-xs text-red-700 font-medium">{item.errorMessage}</div>
                  )}
                </div>

                <button
                  type="button"
                  aria-label="Remover da fila"
                  onClick={() => onRemoveItem(item.localId)}
                  className="min-h-[44px] min-w-[44px] rounded-xl border border-slate-200 hover:bg-red-50 hover:text-red-600 text-slate-500 flex items-center justify-center shrink-0"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            ))}
          </div>
        )}
      </section>
    </div>
  );
};
