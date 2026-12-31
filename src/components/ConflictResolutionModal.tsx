import React, { useState } from "react";
import { AlertTriangle, Check, RotateCcw, X } from "lucide-react";
import { formatDateBR } from "../services/checklistClient";
import type { SyncOutboxItem } from "../types/checklist";

interface ConflictResolutionModalProps {
  conflicts: SyncOutboxItem[];
  onKeepServer: (clientOpId: string) => Promise<void>;
  onApplyMine: (clientOpId: string) => Promise<void>;
  onClose: () => void;
}

function summarizeLocalChanges(op: SyncOutboxItem): string {
  const p = op.payload;
  if (op.op_type === "atualizar_selo") {
    return `Início: ${formatDateBR(String(p.data_inicio || ""))} · Fim: ${
      p.data_fim ? formatDateBR(String(p.data_fim)) : "Em andamento"
    }${p.pendencia ? ` · Pendência: ${String(p.pendencia)}` : ""}`;
  }
  if (op.op_type === "atualizar_servico_selo") {
    if (p.modo === "somar") {
      return `Somar Adição: ${String(p.adicaoDelta ?? 0)} · Supressão: ${String(
        p.supressaoDelta ?? 0,
      )} (${String(p.responsavel || "")})`;
    }
    return `Definir Adição: ${String(p.adicaoValor ?? "—")} · Supressão: ${String(
      p.supressaoValor ?? "—",
    )} (${String(p.responsavel || "")})`;
  }
  if (op.op_type === "editar_cadastro") {
    return `${String(p.localizacao || "")} · ${String(p.poligonal || "")} · ${String(
      p.construtora || "",
    )}`;
  }
  return op.label;
}

function summarizeServerSnapshot(op: SyncOutboxItem): string {
  const s = op.server_snapshot;
  if (!s) return "Registro removido ou indisponível no servidor.";
  if (op.entity_type === "selo") {
    return `Início: ${formatDateBR(String(s.data_inicio || ""))} · Fim: ${
      s.data_fim ? formatDateBR(String(s.data_fim)) : "Em andamento"
    }${s.pendencia ? ` · Pendência: ${String(s.pendencia)}` : ""} (v${String(
      s.version ?? op.server_version ?? "?",
    )})`;
  }
  if (op.entity_type === "servico_selo") {
    return `Adição: ${String(s.adicao ?? 0)} · Supressão: ${String(s.supressao ?? 0)} · Data: ${String(
      s.data_registro || "—",
    )} (v${String(s.version ?? op.server_version ?? "?")})`;
  }
  if (op.entity_type === "area") {
    return `${String(s.nome || "")} · ${String(s.construtora || "")} (v${String(
      s.version ?? op.server_version ?? "?",
    )})`;
  }
  return `Versão servidor ${String(op.server_version ?? "?")}`;
}

export const ConflictResolutionModal: React.FC<ConflictResolutionModalProps> = ({
  conflicts,
  onKeepServer,
  onApplyMine,
  onClose,
}) => {
  const [busyId, setBusyId] = useState<string | null>(null);

  if (conflicts.length === 0) return null;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-950/55 backdrop-blur-xs flex items-end sm:items-center justify-center p-0 sm:p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="w-full sm:max-w-xl bg-white rounded-t-3xl sm:rounded-2xl shadow-2xl border border-slate-200 max-h-[90vh] overflow-y-auto p-5 space-y-4">
        <div className="w-10 h-1.5 bg-slate-300 rounded-full mx-auto sm:hidden" />
        <div className="flex items-start justify-between gap-3">
          <div className="flex items-start gap-2.5">
            <span className="w-9 h-9 rounded-xl bg-amber-100 text-amber-800 flex items-center justify-center shrink-0">
              <AlertTriangle className="w-5 h-5" />
            </span>
            <div>
              <h2 className="text-base font-bold text-slate-900">
                Conflito de sincronização ({conflicts.length})
              </h2>
              <p className="text-xs text-slate-600 mt-0.5">
                Outro usuário atualizou estes dados enquanto você estava offline. Escolha qual versão manter.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Fechar"
            className="min-h-[40px] min-w-[40px] rounded-xl flex items-center justify-center text-slate-500 hover:bg-slate-100"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="space-y-3">
          {conflicts.map((conflict) => {
            const isBusy = busyId === conflict.client_op_id;
            return (
              <div
                key={conflict.client_op_id}
                className="rounded-2xl border border-amber-200 bg-amber-50/40 p-4 space-y-3"
              >
                <div>
                  <div className="text-sm font-bold text-slate-900">{conflict.label}</div>
                  {conflict.error_message && (
                    <p className="text-xs text-amber-900 mt-0.5">{conflict.error_message}</p>
                  )}
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs">
                  <div className="rounded-xl bg-white border border-slate-200 p-3 space-y-1">
                    <span className="font-bold text-slate-700 uppercase tracking-wide text-[10px]">
                      Sua alteração offline
                    </span>
                    <p className="text-slate-800 leading-relaxed">
                      {summarizeLocalChanges(conflict)}
                    </p>
                  </div>
                  <div className="rounded-xl bg-white border border-emerald-200 p-3 space-y-1">
                    <span className="font-bold text-[#176b4d] uppercase tracking-wide text-[10px]">
                      Versão atual no servidor
                    </span>
                    <p className="text-slate-800 leading-relaxed">
                      {summarizeServerSnapshot(conflict)}
                    </p>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={async () => {
                      setBusyId(conflict.client_op_id);
                      try {
                        await onKeepServer(conflict.client_op_id);
                      } finally {
                        setBusyId(null);
                      }
                    }}
                    className="min-h-[44px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-800 flex items-center justify-center gap-1.5"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>Manter versão do servidor</span>
                  </button>
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={async () => {
                      setBusyId(conflict.client_op_id);
                      try {
                        await onApplyMine(conflict.client_op_id);
                      } finally {
                        setBusyId(null);
                      }
                    }}
                    className="min-h-[44px] px-3.5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs font-semibold flex items-center justify-center gap-1.5"
                  >
                    <Check className="w-3.5 h-3.5" />
                    <span>Aplicar minha alteração</span>
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
};
