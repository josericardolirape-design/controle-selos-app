import React, { useCallback, useEffect, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Code2,
  Copy,
  FileDown,
  Link2,
  RefreshCw,
  X,
} from "lucide-react";
import {
  type GasDriveTestResult,
  isAppsScriptVersionAtLeast,
  isValidGasUrl,
  parseAppsScriptSemver,
  testGasConnection,
  testGasDriveAccess,
} from "../../services/checklistClient";

interface AppsScriptHelperCardProps {
  gasUrl: string;
  isOnline?: boolean;
  needsScriptUpdate?: boolean;
  onClose?: () => void;
  onUpdateGasUrl: (nextUrl: string) => Promise<void> | void;
  onScriptValidated?: (parserVersion: number, detectedVersion?: string) => void;
}

const APPS_SCRIPT_MANIFEST_JSON = `{
  "timeZone": "America/Recife",
  "dependencies": {},
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8",
  "oauthScopes": [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
  ],
  "webapp": {
    "executeAs": "USER_DEPLOYING",
    "access": "ANYONE_ANONYMOUS"
  }
}`;

export const AppsScriptHelperCard: React.FC<AppsScriptHelperCardProps> = ({
  gasUrl,
  isOnline = true,
  needsScriptUpdate = false,
  onClose,
  onUpdateGasUrl,
  onScriptValidated,
}) => {
  const [copiedCode, setCopiedCode] = useState(false);
  const [copiedManifest, setCopiedManifest] = useState(false);
  const [customGasUrl, setCustomGasUrl] = useState(gasUrl);
  const [testingUrl, setTestingUrl] = useState(false);
  const [testingDrive, setTestingDrive] = useState(false);
  const [driveTestResult, setDriveTestResult] = useState<GasDriveTestResult | null>(null);
  const [detectedVersion, setDetectedVersion] = useState<string | null>(null);
  const [detectedIsUpToDate, setDetectedIsUpToDate] = useState<boolean | null>(null);
  const [showRawScript, setShowRawScript] = useState(false);
  const [rawScriptCode, setRawScriptCode] = useState("");
  const [urlStatusMsg, setUrlStatusMsg] = useState<{
    ok: boolean;
    text: string;
  } | null>(null);

  useEffect(() => {
    setCustomGasUrl(gasUrl);
  }, [gasUrl]);

  useEffect(() => {
    if (!showRawScript || rawScriptCode) return;
    let active = true;
    void import("../../data/optimizedAppsScript").then(({ OPTIMIZED_APPS_SCRIPT_CODE }) => {
      if (active) setRawScriptCode(OPTIMIZED_APPS_SCRIPT_CODE);
    });
    return () => {
      active = false;
    };
  }, [showRawScript, rawScriptCode]);

  const handleTestOrSwitchUrl = useCallback(
    async (overrideTarget?: string, silentOnError = false) => {
      const candidate = String(overrideTarget ?? customGasUrl).trim();
      if (!isValidGasUrl(candidate)) {
        if (!silentOnError) {
          setUrlStatusMsg({
            ok: false,
            text: "URL inválida. Cole o link completo https://script.google.com/macros/s/.../exec",
          });
        }
        return;
      }
      if (!isOnline) {
        if (!silentOnError) {
          setUrlStatusMsg({
            ok: false,
            text: "Dispositivo offline no momento. Conecte-se à internet para verificar a versão.",
          });
        }
        return;
      }

      setTestingUrl(true);
      if (!silentOnError) setUrlStatusMsg(null);

      try {
        const health = await testGasConnection(candidate);
        const isNewUrl = candidate !== gasUrl;
        if (isNewUrl) {
          await onUpdateGasUrl(candidate);
        }

        const semver = parseAppsScriptSemver(health.version);
        const isLatestV215 = Boolean(
          health.supportsRnl2Drive ||
            (semver && (semver.major > 2 || (semver.major === 2 && semver.minor >= 15))),
        );
        const hasV214Drive = Boolean(
          isLatestV215 ||
            health.supportsTestDrive ||
            (semver && (semver.major > 2 || (semver.major === 2 && semver.minor >= 14))),
        );
        const isCompatible =
          hasV214Drive ||
          isAppsScriptVersionAtLeast(health.version, 2, 11) ||
          Boolean(health.supportsReconcileSupabase) ||
          isAppsScriptVersionAtLeast(health.version, 2, 5) ||
          Boolean(health.supportsCreateServicoSelo);

        setDetectedVersion(health.version);
        setDetectedIsUpToDate(isLatestV215);

        setUrlStatusMsg({
          ok: isCompatible,
          text: isLatestV215
            ? `Conectado com sucesso na versão ${health.version} (gravação no Drive e leitura direta da RNL2 ativos${isNewUrl ? "; nova URL salva e compartilhada" : ""}).`
            : hasV214Drive
              ? `Conectado na versão ${health.version}. Atualize para a v2.15 abaixo para liberar a leitura direta da planilha RNL2 pelo Google Drive.`
              : isCompatible
                ? `Conectado na versão ${health.version}. Falta atualizar para a v2.15 abaixo para liberar o teste real de gravação no Drive (createFolder) e leitura direta da RNL2.`
                : `Esta URL está respondendo na versão "${health.version}". Atualize para a v2.15 (Implantar > Gerenciar implantações > Editar > Nova versão > Implantar).`,
        });

        if (isCompatible) {
          const parserVer =
            hasV214Drive || isAppsScriptVersionAtLeast(health.version, 2, 7) ? 5 : 4;
          onScriptValidated?.(parserVer, health.version);
        }
      } catch (err) {
        if (!silentOnError) {
          setUrlStatusMsg({
            ok: false,
            text:
              err instanceof Error
                ? err.message
                : "Não foi possível validar a versão nesta URL do Apps Script.",
          });
        }
      } finally {
        setTestingUrl(false);
      }
    },
    [customGasUrl, gasUrl, isOnline, onScriptValidated, onUpdateGasUrl],
  );

  // Detecta automaticamente a versão publicada na URL atual ao abrir o painel no Sync
  useEffect(() => {
    if (!isOnline || !isValidGasUrl(gasUrl)) return;
    void handleTestOrSwitchUrl(gasUrl, true);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [gasUrl]);

  const handleTestDriveAccess = async () => {
    const candidate = String(customGasUrl || gasUrl).trim();
    if (!isValidGasUrl(candidate)) {
      setDriveTestResult({
        ok: false,
        message: "URL /exec inválida. Cole a URL completa da implantação antes de testar.",
      });
      return;
    }
    if (!isOnline) {
      setDriveTestResult({
        ok: false,
        message: "Conecte-se à internet para testar o acesso ao Google Drive.",
      });
      return;
    }
    setTestingDrive(true);
    setDriveTestResult(null);
    try {
      const res = await testGasDriveAccess(candidate, true);
      setDriveTestResult(res);
    } finally {
      setTestingDrive(false);
    }
  };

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

  const handleCopyManifest = async () => {
    try {
      await navigator.clipboard.writeText(APPS_SCRIPT_MANIFEST_JSON);
      setCopiedManifest(true);
      window.setTimeout(() => setCopiedManifest(false), 2500);
    } catch {
      setCopiedManifest(false);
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
    a.download = "checklist-obras-apps-script-v2.15.gs";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.setTimeout(() => URL.revokeObjectURL(url), 1500);
  };

  const showOutdatedWarning =
    detectedIsUpToDate === false || (detectedIsUpToDate === null && needsScriptUpdate);
  const isConfirmedCurrent = detectedIsUpToDate === true;

  const containerStyle = showOutdatedWarning
    ? "bg-amber-50 border-amber-200"
    : isConfirmedCurrent
      ? "bg-emerald-50/60 border-emerald-200"
      : "bg-slate-50 border-slate-200";

  const titleColor = showOutdatedWarning
    ? "text-amber-950"
    : isConfirmedCurrent
      ? "text-emerald-950"
      : "text-slate-900";

  const bodyColor = showOutdatedWarning
    ? "text-amber-900"
    : isConfirmedCurrent
      ? "text-emerald-900"
      : "text-slate-600";

  return (
    <section className={`rounded-2xl border p-4 space-y-3 ${containerStyle}`}>
      <div className="flex items-start justify-between gap-3">
        <div className="flex items-start gap-2.5">
          {showOutdatedWarning ? (
            <AlertTriangle className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
          ) : isConfirmedCurrent ? (
            <CheckCircle2 className="w-5 h-5 text-[#176b4d] shrink-0 mt-0.5" />
          ) : (
            <Code2 className="w-5 h-5 text-slate-700 shrink-0 mt-0.5" />
          )}
          <div className="space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <h3 className={`text-sm font-bold ${titleColor}`}>
                Apps Script (Planilha Google &amp; Drive)
              </h3>
              {detectedVersion && (
                <span
                  className={`text-[11px] font-mono-tabular font-semibold px-2 py-0.5 rounded-md border ${
                    isConfirmedCurrent
                      ? "bg-white border-emerald-200 text-[#176b4d]"
                      : "bg-white border-amber-300 text-amber-900"
                  }`}
                >
                  Ativo: {detectedVersion}
                </span>
              )}
            </div>
            <p className={`text-xs leading-relaxed ${bodyColor}`}>
              {isConfirmedCurrent
                ? `Conexão ativa e atualizada na versão ${detectedVersion} com gravação de PDFs e leitura direta da RNL2 no Google Drive.`
                : "Gerencie aqui a URL /exec do Apps Script (envio de PDFs no Drive, leitura direta da RNL2, Coluna W e abas Local - ...) ou copie a versão v2.15 atualizada para colar na planilha."}
            </p>
            {showOutdatedWarning && (
              <ol className="text-[11px] text-amber-950/90 list-decimal pl-4 space-y-0.5 pt-0.5">
                <li>
                  Clique em <strong>Copiar script v2.15</strong> abaixo, abra{" "}
                  <strong>Extensões &gt; Apps Script</strong> na planilha, substitua tudo e salve.
                </li>
                <li>
                  No editor, selecione a função <strong>autorizarDrive</strong>, clique em{" "}
                  <strong>Executar</strong> e marque a caixa{" "}
                  <strong>&ldquo;Ver, editar, criar e excluir todos os seus arquivos do Google Drive&rdquo;</strong>.
                </li>
                <li>
                  Para manter a mesma URL: <strong>Implantar &gt; Gerenciar implantações &gt;
                  Editar (lápis) &gt; Versão: Nova versão &gt; Implantar</strong>. (Se criar{" "}
                  <em>Nova implantação</em>, cole a nova URL <code className="font-mono-tabular">/exec</code> abaixo.)
                </li>
              </ol>
            )}
          </div>
        </div>
        {onClose && (
          <button
            type="button"
            onClick={onClose}
            aria-label="Fechar painel do Apps Script"
            className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-slate-600 hover:bg-white/70"
          >
            <X className="w-4 h-4" />
          </button>
        )}
      </div>

      <div className="flex flex-wrap items-center gap-2">
        <button
          type="button"
          onClick={() => void handleTestOrSwitchUrl(customGasUrl || gasUrl)}
          disabled={testingUrl}
          className="min-h-[40px] px-3.5 py-1.5 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs font-semibold flex items-center gap-1.5 transition-colors"
        >
          <RefreshCw className={`w-3.5 h-3.5 ${testingUrl ? "animate-spin" : ""}`} />
          <span>{testingUrl ? "Verificando..." : "Verificar versão atual"}</span>
        </button>

        <button
          type="button"
          onClick={() => void handleTestDriveAccess()}
          disabled={testingDrive || !isOnline}
          className="min-h-[40px] px-3.5 py-1.5 rounded-xl bg-amber-700 hover:bg-amber-800 disabled:opacity-60 text-white text-xs font-semibold flex items-center gap-1.5 transition-colors"
        >
          <RefreshCw className={`w-3.5 h-3.5 ${testingDrive ? "animate-spin" : ""}`} />
          <span>{testingDrive ? "Testando Drive..." : "Testar permissão do Drive"}</span>
        </button>

        <button
          type="button"
          onClick={() => void handleCopyScript()}
          className="min-h-[40px] px-3.5 py-1.5 rounded-xl bg-white border border-slate-300 hover:bg-slate-100 text-slate-800 text-xs font-semibold flex items-center gap-1.5 transition-colors"
        >
          {copiedCode ? <Check className="w-3.5 h-3.5 text-[#176b4d]" /> : <Copy className="w-3.5 h-3.5" />}
          <span>{copiedCode ? "Script v2.15 copiado!" : "Copiar script v2.15"}</span>
        </button>

        <button
          type="button"
          onClick={() => void handleDownloadScript()}
          className="min-h-[40px] px-3.5 py-1.5 rounded-xl bg-white border border-slate-300 hover:bg-slate-100 text-slate-800 text-xs font-semibold flex items-center gap-1.5 transition-colors"
        >
          <FileDown className="w-3.5 h-3.5 text-[#176b4d]" />
          <span>Baixar .gs (v2.15)</span>
        </button>

        <button
          type="button"
          onClick={() => void handleCopyManifest()}
          className="min-h-[40px] px-3.5 py-1.5 rounded-xl bg-white border border-slate-300 hover:bg-slate-100 text-slate-800 text-xs font-semibold flex items-center gap-1.5 transition-colors"
        >
          {copiedManifest ? <Check className="w-3.5 h-3.5 text-[#176b4d]" /> : <Copy className="w-3.5 h-3.5" />}
          <span>{copiedManifest ? "appsscript.json copiado!" : "Copiar appsscript.json"}</span>
        </button>

        <button
          type="button"
          onClick={() => setShowRawScript((prev) => !prev)}
          className="min-h-[40px] px-3.5 py-1.5 rounded-xl bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 text-xs font-semibold transition-colors"
        >
          {showRawScript ? "Ocultar código" : "Ver código modelo"}
        </button>
      </div>

      {driveTestResult && (
        <div
          className={`rounded-xl border px-3.5 py-2.5 text-xs space-y-1.5 ${
            driveTestResult.ok
              ? "bg-emerald-50 border-emerald-200 text-emerald-950"
              : "bg-red-50 border-red-200 text-red-950"
          }`}
        >
          <p className="font-bold">{driveTestResult.message}</p>
          {driveTestResult.rawError && !driveTestResult.ok && (
            <p className="font-mono text-[11px] bg-white/80 border border-red-200 rounded px-2 py-1 break-words">
              Detalhe: {driveTestResult.rawError}
            </p>
          )}
          {!driveTestResult.ok && (
            <div className="space-y-2 pt-1">
              <ul className="list-disc pl-4 text-[11px] space-y-1 text-red-900">
                <li>
                  Se <strong>autorizarDrive</strong> deu erro direto no editor sem abrir a janela de permissão do Google, o acesso anterior está salvo sem a caixa do Drive marcada (ou há outro arquivo <code>.gs</code> no projeto com <code>@OnlyCurrentDoc</code> / <code>oauthScopes</code> limitado).
                </li>
                <li>
                  No editor do Apps Script, vá em <strong>Configurações do projeto (engrenagem)</strong> &gt; marque{" "}
                  <strong>&ldquo;Mostrar o arquivo de manifesto appsscript.json no editor&rdquo;</strong>, abra o arquivo{" "}
                  <code>appsscript.json</code>, substitua pelo conteúdo abaixo e salve (<code>Ctrl+S</code>).
                </li>
                <li>
                  Se ainda não pedir permissão, acesse{" "}
                  <a
                    href="https://myaccount.google.com/connections"
                    target="_blank"
                    rel="noopener noreferrer"
                    referrerPolicy="no-referrer"
                    className="underline font-bold"
                  >
                    myaccount.google.com/connections
                  </a>
                  , remova o acesso deste projeto do Apps Script, volte ao editor e execute{" "}
                  <strong>autorizarDrive</strong> marcando <strong>Selecionar tudo</strong> (incluindo Drive).
                </li>
                <li>
                  Depois publique em <strong>Implantar &gt; Gerenciar implantações &gt; Editar (lápis) &gt; Versão: Nova versão &gt; Implantar</strong>.
                </li>
              </ul>
              <button
                type="button"
                onClick={() => void handleCopyManifest()}
                className="min-h-[32px] px-3 py-1 rounded-lg bg-white border border-red-300 hover:bg-red-100 text-red-900 text-[11px] font-bold inline-flex items-center gap-1.5"
              >
                {copiedManifest ? <Check className="w-3.5 h-3.5 text-[#176b4d]" /> : <Copy className="w-3.5 h-3.5" />}
                <span>{copiedManifest ? "appsscript.json copiado!" : "Copiar appsscript.json (permissão total Drive)"}</span>
              </button>
            </div>
          )}
        </div>
      )}

      {showRawScript && (
        <div className="space-y-1.5 pt-1">
          <p className="text-[11px] font-semibold text-slate-700">
            Clique dentro da caixa para selecionar tudo e copiar (Ctrl+C):
          </p>
          <textarea
            readOnly
            value={rawScriptCode || "Carregando código do Apps Script..."}
            onFocus={(e) => e.currentTarget.select()}
            onClick={(e) => e.currentTarget.select()}
            rows={8}
            className="w-full rounded-xl border border-slate-300 bg-white p-3 text-[11px] font-mono text-slate-800 focus:outline-none focus:border-[#176b4d]"
          />
        </div>
      )}

      <div className="pt-2 border-t border-slate-200/80 space-y-2">
        <label
          htmlFor="sync-gas-url"
          className="flex items-center gap-1.5 text-[11px] font-semibold text-slate-800"
        >
          <Link2 className="w-3.5 h-3.5 text-[#176b4d]" />
          <span>URL /exec conectada (compartilhada com toda a equipe)</span>
        </label>
        <div className="flex flex-col sm:flex-row gap-2">
          <input
            id="sync-gas-url"
            type="url"
            value={customGasUrl}
            onChange={(e) => setCustomGasUrl(e.target.value)}
            placeholder="https://script.google.com/macros/s/.../exec"
            className="flex-1 min-h-[42px] px-3 py-2 rounded-xl border border-slate-300 bg-white text-xs font-mono-tabular text-slate-900 focus:border-[#176b4d] focus:outline-none"
          />
          <button
            type="button"
            onClick={() => void handleTestOrSwitchUrl()}
            disabled={testingUrl}
            className="min-h-[42px] px-4 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-60 text-white text-xs font-semibold shrink-0"
          >
            {customGasUrl.trim() !== gasUrl ? "Testar, salvar e compartilhar" : "Testar URL"}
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
