import React, { useEffect, useState } from "react";
import { AlertTriangle, Check, Copy, FileDown, Link2, RefreshCw, X } from "lucide-react";
import { isValidGasUrl, testGasConnection } from "../../services/checklistClient";

interface AppsScriptHelperCardProps {
  isDesktop: boolean;
  gasUrl: string;
  needsScriptUpdate: boolean;
  onClose: () => void;
  onUpdateGasUrl: (nextUrl: string) => Promise<void>;
  onScriptValidated: (parserVersion: number) => void;
}

export const AppsScriptHelperCard: React.FC<AppsScriptHelperCardProps> = ({
  isDesktop,
  gasUrl,
  needsScriptUpdate,
  onClose,
  onUpdateGasUrl,
  onScriptValidated,
}) => {
  const [copiedCode, setCopiedCode] = useState(false);
  const [customGasUrl, setCustomGasUrl] = useState(gasUrl);
  const [testingUrl, setTestingUrl] = useState(false);
  const [urlStatusMsg, setUrlStatusMsg] = useState<{
    ok: boolean;
    text: string;
  } | null>(null);

  useEffect(() => {
    setCustomGasUrl(gasUrl);
  }, [gasUrl]);

  const handleCopyScript = async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../../data/optimizedAppsScript");
    try {
      await navigator.clipboard.writeText(OPTIMIZED_APPS_SCRIPT_CODE);
      setCopiedCode(true);
      window.setTimeout(() => setCopiedCode(false), 2500);
    } catch {
      try {
        const ta = document.createElement("textarea");
        ta.value = OPTIMIZED_APPS_SCRIPT_CODE;
        ta.setAttribute("readonly", "");
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const copied = document.execCommand("copy");
        document.body.removeChild(ta);
        setCopiedCode(copied);
        if (copied) {
          window.setTimeout(() => setCopiedCode(false), 2500);
        }
      } catch {
        setCopiedCode(false);
      }
    }
  };

  const handleDownloadScript = async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../../data/optimizedAppsScript");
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
    URL.revokeObjectURL(url);
  };

  const handleTestOrSwitchUrl = async (overrideTarget?: string) => {
    const candidate = String(overrideTarget ?? customGasUrl).trim();
    if (!isValidGasUrl(candidate)) {
      setUrlStatusMsg({
        ok: false,
        text: "URL inválida. Cole o link completo https://script.google.com/macros/s/.../exec",
      });
      return;
    }
    setTestingUrl(true);
    setUrlStatusMsg(null);
    try {
      const health = await testGasConnection(candidate);
      const isNewUrl = candidate !== gasUrl;
      if (isNewUrl) {
        await onUpdateGasUrl(candidate);
      }
      const isV211 =
        health.version.startsWith("2.11") || Boolean(health.supportsReconcileSupabase);
      const isCompatible =
        isV211 ||
        health.version.startsWith("2.10") ||
        health.version.startsWith("2.9") ||
        health.version.startsWith("2.8") ||
        health.version.startsWith("2.7") ||
        health.version.startsWith("2.6") ||
        health.version.startsWith("2.5") ||
        Boolean(health.supportsCreateServicoSelo);
      setUrlStatusMsg({
        ok: isCompatible,
        text: isV211
          ? `Conectado com sucesso na versão ${health.version}${isNewUrl ? " (nova URL salva e compartilhada)" : ""}.`
          : isCompatible
            ? `Conectado na versão anterior (${health.version}). Copie o Apps Script v2.11 acima e publique uma Nova versão para ativar a atualização das abas "Local - ..." e substituição automática de PDFs em lote.`
            : `Esta URL está respondendo na versão "${health.version}". Atualize para a versão 2.11 (Implantar > Gerenciar implantações > Editar > Nova versão > Implantar).`,
      });
      if (isCompatible) {
        onScriptValidated(
          isV211 ||
            health.version.startsWith("2.10") ||
            health.version.startsWith("2.9") ||
            health.version.startsWith("2.8") ||
            health.version.startsWith("2.7")
            ? 5
            : 4,
        );
      }
    } catch (err) {
      setUrlStatusMsg({
        ok: false,
        text:
          err instanceof Error
            ? err.message
            : "Não foi possível validar a versão nesta URL do Apps Script.",
      });
    } finally {
      setTestingUrl(false);
    }
  };

  return (
    <section className="bg-amber-50 border border-amber-200 rounded-2xl p-4 space-y-3">
      <div className="flex items-start justify-between gap-3">
        <div className="flex items-start gap-2.5">
          <AlertTriangle className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
          <div className="space-y-1.5">
            <h3 className="text-sm font-bold text-amber-950">
              Apps Script v2.11 (laudos PDF no Drive em lote, abas Local - ..., Coluna W e previstos)
            </h3>
            <p className="text-xs text-amber-900 leading-relaxed">
              A versão <strong>v2.11</strong> envia e substitui laudos PDF no Google Drive (sem
              sobrecarregar o Supabase), atualiza e cria automaticamente as abas{" "}
              <strong>Local - ...</strong> pela autoridade do Supabase, traz as quantidades e
              catálogo da aba <strong>serviços</strong>, lê os dados completos da aba{" "}
              <strong>serviços selos</strong>{" "}
              {isDesktop
                ? `(incluindo Coluna W para conferir o teto de R$ 16.200,00 por selo)`
                : `(no celular exibe somente quantidades)`}
              , grava a quantidade prevista na aba <strong>Poligonais</strong> e inclui novos
              serviços sem sobrescrever fórmulas.
            </p>
            <ol className="text-[11px] text-amber-950/90 list-decimal pl-4 space-y-0.5">
              <li>
                Copie o código abaixo, abra <strong>Extensões &gt; Apps Script</strong> na
                planilha, substitua tudo e salve.
              </li>
              <li>
                Para manter a mesma URL: <strong>Implantar &gt; Gerenciar implantações &gt;
                Editar (lápis) &gt; Versão: Nova versão &gt; Implantar</strong>.
              </li>
              <li>
                Se você clicou em <em>Nova implantação</em>, cole a nova URL{" "}
                <code className="font-mono-tabular">/exec</code> abaixo.
              </li>
            </ol>
          </div>
        </div>
        <button
          type="button"
          onClick={onClose}
          aria-label="Fechar aviso"
          className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-amber-800 hover:bg-amber-100"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="flex flex-wrap items-center gap-2">
        <button
          type="button"
          onClick={() => void handleCopyScript()}
          className="min-h-[44px] px-4 py-2 rounded-xl bg-amber-900 hover:bg-amber-950 text-white text-xs font-semibold flex items-center gap-2 transition-colors"
        >
          {copiedCode ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
          <span>{copiedCode ? "Código v2.11 copiado!" : "Copiar Apps Script v2.11"}</span>
        </button>

        <button
          type="button"
          onClick={() => void handleDownloadScript()}
          className="min-h-[44px] px-3.5 py-2 rounded-xl bg-white border border-amber-300 hover:bg-amber-100/70 text-amber-950 text-xs font-semibold flex items-center gap-2 transition-colors"
        >
          <FileDown className="w-4 h-4" />
          <span>Baixar arquivo .gs (v2.11)</span>
        </button>

        <button
          type="button"
          onClick={() => void handleTestOrSwitchUrl(gasUrl)}
          disabled={testingUrl}
          className="min-h-[44px] px-3.5 py-2 rounded-xl bg-white border border-amber-300 hover:bg-amber-100/70 disabled:opacity-60 text-amber-950 text-xs font-semibold flex items-center gap-2 transition-colors"
        >
          <RefreshCw className={`w-3.5 h-3.5 ${testingUrl ? "animate-spin" : ""}`} />
          <span>{testingUrl ? "Verificando..." : "Verificar versão atual"}</span>
        </button>
      </div>

      <div className="pt-2 border-t border-amber-200/80 space-y-2">
        <label
          htmlFor="ss-gas-url"
          className="flex items-center gap-1.5 text-[11px] font-semibold text-amber-950"
        >
          <Link2 className="w-3.5 h-3.5 text-amber-800" />
          <span>URL /exec conectada (cole aqui se criou uma Nova implantação)</span>
        </label>
        <div className="flex flex-col sm:flex-row gap-2">
          <input
            id="ss-gas-url"
            type="url"
            value={customGasUrl}
            onChange={(e) => setCustomGasUrl(e.target.value)}
            placeholder="https://script.google.com/macros/s/.../exec"
            className="flex-1 min-h-[44px] px-3 py-2 rounded-xl border border-amber-300 bg-white text-xs font-mono-tabular text-slate-900 focus:border-[#5b21b6] focus:outline-none"
          />
          <button
            type="button"
            onClick={() => void handleTestOrSwitchUrl()}
            disabled={testingUrl}
            className="min-h-[44px] px-4 py-2 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-60 text-white text-xs font-semibold shrink-0"
          >
            {customGasUrl.trim() !== gasUrl ? "Testar e conectar URL" : "Testar URL"}
          </button>
        </div>
        {urlStatusMsg && (
          <p
            className={`text-xs font-medium rounded-lg px-3 py-2 border ${
              urlStatusMsg.ok
                ? "bg-emerald-50 border-emerald-200 text-emerald-900"
                : "bg-red-50 border-red-200 text-red-900"
            }`}
          >
            {urlStatusMsg.text}
          </p>
        )}
      </div>
    </section>
  );
};
