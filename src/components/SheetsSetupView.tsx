import React, { useState } from "react";
import {
  Check,
  CheckCircle2,
  Copy,
  FileSpreadsheet,
  RefreshCw,
  ShieldCheck,
  Zap,
} from "lucide-react";
import { OPTIMIZED_APPS_SCRIPT_CODE } from "../data/optimizedAppsScript";
import { isValidGasUrl, testGasConnection } from "../services/checklistClient";

interface SheetsSetupViewProps {
  gasUrl: string;
  hasServerUrl: boolean;
  supportsBatch: boolean | null;
  lastSyncedAt: string | null;
  onSaveGasUrl: (url: string) => Promise<void>;
  onFullSync: () => Promise<void>;
  onRebuildMirrors: () => Promise<void>;
}

export const SheetsSetupView: React.FC<SheetsSetupViewProps> = ({
  gasUrl,
  hasServerUrl,
  supportsBatch,
  lastSyncedAt,
  onSaveGasUrl,
  onFullSync,
  onRebuildMirrors,
}) => {
  const [urlInput, setUrlInput] = useState(gasUrl);
  const [testing, setTesting] = useState(false);
  const [statusMsg, setStatusMsg] = useState<{ type: "ok" | "err"; text: string } | null>(null);
  const [copied, setCopied] = useState(false);
  const [showScript, setShowScript] = useState(false);
  const [rebuilding, setRebuilding] = useState(false);

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    setStatusMsg(null);
    const trimmed = urlInput.trim();
    if (!trimmed && !hasServerUrl) {
      await onSaveGasUrl("");
      setStatusMsg({
        type: "ok",
        text: "Conexão removida. O app continua funcionando em modo local neste aparelho.",
      });
      return;
    }
    if (trimmed && !isValidGasUrl(trimmed)) {
      setStatusMsg({
        type: "err",
        text: "Informe uma URL válida terminando em /exec (ex.: https://script.google.com/macros/s/.../exec).",
      });
      return;
    }
    setTesting(true);
    try {
      const info = await testGasConnection(trimmed || undefined);
      await onSaveGasUrl(trimmed);
      setStatusMsg({
        type: "ok",
        text: `Conectado ao Google Planilhas (versão do script: ${info.version}).`,
      });
    } catch (err) {
      setStatusMsg({
        type: "err",
        text: err instanceof Error ? err.message : "Falha ao testar conexão com o Google Apps Script.",
      });
    } finally {
      setTesting(false);
    }
  };

  const handleCopyCode = async () => {
    try {
      await navigator.clipboard.writeText(OPTIMIZED_APPS_SCRIPT_CODE);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 3000);
    } catch {
      setShowScript(true);
    }
  };

  const handleRebuild = async () => {
    setRebuilding(true);
    setStatusMsg(null);
    try {
      await onRebuildMirrors();
      setStatusMsg({
        type: "ok",
        text: "Abas 'Local - ...' e 'Construtora - ...' atualizadas na planilha.",
      });
    } catch (err) {
      setStatusMsg({
        type: "err",
        text: err instanceof Error ? err.message : "Não foi possível atualizar as abas espelho.",
      });
    } finally {
      setRebuilding(false);
    }
  };

  return (
    <div className="space-y-6">
      <div className="space-y-1.5">
        <p className="text-xs font-semibold tracking-wider text-[#176b4d] uppercase">
          Integração Google Planilhas
        </p>
        <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
          Conexão e otimização
        </h1>
        <p className="text-sm text-slate-600 max-w-2xl">
          Conecte este novo link à sua planilha existente sem conflitar com o aplicativo antigo.
        </p>
      </div>

      {/* Formulário da URL do Google Apps Script */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex items-start justify-between gap-3">
          <div className="space-y-1">
            <h2 className="text-base font-bold text-slate-900">
              Endereço do Web App (Google Apps Script)
            </h2>
            <p className="text-xs text-slate-500">
              Cole a URL publicada (/exec) do seu Apps Script. Você pode usar a URL atual ou criar
              uma nova implantação com o código otimizado abaixo.
            </p>
          </div>
          <FileSpreadsheet className="w-5 h-5 text-[#176b4d] shrink-0" />
        </div>

        <form onSubmit={handleSave} className="space-y-3">
          <div>
            <label htmlFor="gas-url-input" className="block text-xs font-semibold text-slate-700 mb-1.5">
              URL do Web App (/exec)
            </label>
            <input
              id="gas-url-input"
              type="url"
              value={urlInput}
              onChange={(e) => setUrlInput(e.target.value)}
              placeholder="https://script.google.com/macros/s/.../exec"
              className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none focus:ring-2 focus:ring-[#176b4d]/20"
            />
          </div>

          {hasServerUrl && !urlInput.trim() && (
            <p className="text-xs text-emerald-700 font-medium">
              O servidor já possui uma URL padrão configurada no ambiente.
            </p>
          )}

          {statusMsg && (
            <div
              className={`rounded-xl px-3.5 py-2.5 text-xs font-medium flex items-center gap-2 ${
                statusMsg.type === "ok"
                  ? "bg-emerald-50 text-emerald-800 border border-emerald-200"
                  : "bg-red-50 text-red-800 border border-red-200"
              }`}
            >
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>{statusMsg.text}</span>
            </div>
          )}

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="submit"
              disabled={testing}
              className="h-12 px-5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-sm font-semibold whitespace-nowrap"
            >
              {testing ? "Testando conexão..." : "Testar e salvar conexão"}
            </button>
            {(gasUrl || hasServerUrl) && (
              <button
                type="button"
                onClick={() => void onFullSync()}
                className="h-12 px-4 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-700 text-sm font-semibold flex items-center gap-2"
              >
                <RefreshCw className="w-4 h-4" />
                <span>Recarregar dados</span>
              </button>
            )}
            {supportsBatch && (
              <button
                type="button"
                disabled={rebuilding}
                onClick={() => void handleRebuild()}
                className="h-12 px-4 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-700 text-sm font-semibold"
              >
                {rebuilding ? "Atualizando abas..." : "Atualizar abas espelho"}
              </button>
            )}
          </div>
        </form>

        <div className="pt-3 border-t border-slate-100 text-xs text-slate-500 flex flex-wrap items-center gap-x-3 gap-y-1">
          <span>
            Modo de API:{" "}
            <strong className="text-slate-700">
              {supportsBatch === true
                ? "Otimizado v2 (lote + bootstrap)"
                : supportsBatch === false
                  ? "Compatível v1 (rotas originais)"
                  : "Não verificado"}
            </strong>
          </span>
          {lastSyncedAt && (
            <>
              <span aria-hidden="true">·</span>
              <span className="font-mono-tabular">
                Última leitura: {new Date(lastSyncedAt).toLocaleString("pt-BR")}
              </span>
            </>
          )}
        </div>
      </section>

      {/* Código Apps Script Otimizado (opcional, para eliminar o delay na planilha também) */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex items-start justify-between gap-3">
          <div className="space-y-1">
            <h2 className="text-base font-bold text-slate-900">
              Apps Script otimizado (elimina o delay na planilha)
            </h2>
            <p className="text-xs text-slate-600">
              O script antigo reescrevia todas as abas <code className="font-mono">Local - ...</code>{" "}
              e <code className="font-mono">Construtora - ...</code> a cada lançamento. Esta versão
              v2 mantém 100% das mesmas abas, adiciona envio em lote (<code className="font-mono">/api/batch</code>),
              atualiza só a aba alterada e corrige fuso horário e proteção de editores.
            </p>
          </div>
          <Zap className="w-5 h-5 text-[#176b4d] shrink-0" />
        </div>

        <ol className="text-xs text-slate-700 space-y-1.5 list-decimal list-inside">
          <li>
            Na sua planilha do Google, abra <strong>Extensões → Apps Script</strong> (ou crie uma
            nova implantação em outro projeto vinculado à mesma planilha para não alterar o link antigo).
          </li>
          <li>
            Copie o código v2 abaixo, cole no editor e clique em <strong>Implantar → Nova implantação → App da Web</strong>.
          </li>
          <li>
            Defina <strong>Executar como: Eu</strong> e <strong>Quem pode acessar: Qualquer pessoa</strong>.
          </li>
          <li>Cole a nova URL <code className="font-mono">/exec</code> no campo acima e clique em salvar.</li>
        </ol>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={() => void handleCopyCode()}
            className="h-11 px-4 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold flex items-center gap-2"
          >
            {copied ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
            <span>{copied ? "Código copiado" : "Copiar código Apps Script v2"}</span>
          </button>
          <button
            type="button"
            onClick={() => setShowScript((prev) => !prev)}
            className="h-11 px-4 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-700 text-xs font-semibold"
          >
            {showScript ? "Ocultar código" : "Visualizar código"}
          </button>
        </div>

        {showScript && (
          <pre className="max-h-80 overflow-auto rounded-xl bg-slate-900 text-slate-100 p-4 text-xs font-mono-tabular leading-relaxed">
            {OPTIMIZED_APPS_SCRIPT_CODE}
          </pre>
        )}

        <div className="pt-2 flex items-center gap-2 text-xs text-slate-500">
          <ShieldCheck className="w-4 h-4 text-[#176b4d] shrink-0" />
          <span>
            O link antigo no Qoder continua funcionando normalmente porque as colunas e abas da
            planilha permanecem idênticas.
          </span>
        </div>
      </section>
    </div>
  );
};
