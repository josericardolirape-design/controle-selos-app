import React, { useState } from "react";
import { AlertTriangle, CheckSquare, Database, Eye, EyeOff, Lock, Mail, User, WifiOff } from "lucide-react";
import { signInWithEmailPassword, signUpWithEmailPassword } from "../services/authService";
import type { UserProfile } from "../types/checklist";
import { PWAInstallButton } from "./PWAInstallButton";

interface AuthLoginViewProps {
  supabaseConfigured: boolean;
  isOnline: boolean;
  onAuthenticated: (profile: UserProfile) => void;
  onContinueLocalOfflineDemo?: () => void;
}

export const AuthLoginView: React.FC<AuthLoginViewProps> = ({
  supabaseConfigured,
  isOnline,
  onAuthenticated,
  onContinueLocalOfflineDemo,
}) => {
  const [mode, setMode] = useState<"login" | "signup">("login");
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [nome, setNome] = useState("");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [infoMsg, setInfoMsg] = useState<string | null>(null);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setInfoMsg(null);

    if (!isOnline) {
      setError("Sem internet para o primeiro acesso. Conecte-se uma vez para autenticar e liberar o uso offline.");
      return;
    }

    if (!email.trim() || !password) {
      setError("Informe seu e-mail e senha.");
      return;
    }

    if (mode === "signup" && password.length < 6) {
      setError("A senha deve ter pelo menos 6 caracteres.");
      return;
    }

    setLoading(true);
    try {
      if (mode === "login") {
        const res = await signInWithEmailPassword(email, password);
        onAuthenticated(res.profile);
      } else {
        const res = await signUpWithEmailPassword({
          email,
          password,
          nome: nome.trim() || email.split("@")[0],
        });
        if (res.needsConfirmation) {
          setInfoMsg(
            "Conta criada! Confira seu e-mail para confirmar o cadastro e depois faça login.",
          );
          setMode("login");
        } else if (res.profile) {
          onAuthenticated(res.profile);
        }
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : "Falha ao autenticar.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-[#f4f6f5] flex flex-col items-center justify-center p-4">
      <div className="w-full max-w-md space-y-5">
        <div className="flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <span className="w-10 h-10 rounded-xl bg-[#176b4d] text-white flex items-center justify-center shadow-sm">
              <CheckSquare className="w-5 h-5" />
            </span>
            <div>
              <h1 className="text-lg font-bold tracking-tight text-slate-900">
                Checklist de Obras
              </h1>
              <p className="text-xs text-slate-500">Vistorias, Selos e Serviços Offline-First</p>
            </div>
          </div>
          <PWAInstallButton />
        </div>

        {!supabaseConfigured ? (
          <div className="bg-white rounded-2xl border border-slate-200 p-5 sm:p-6 shadow-sm space-y-4">
            <div className="flex items-start gap-3">
              <span className="w-10 h-10 rounded-xl bg-amber-50 border border-amber-200 text-amber-700 flex items-center justify-center shrink-0">
                <Database className="w-5 h-5" />
              </span>
              <div className="space-y-1">
                <h2 className="text-base font-bold text-slate-900">
                  Configure o Supabase para sincronização em nuvem
                </h2>
                <p className="text-xs text-slate-600 leading-relaxed">
                  Defina <code className="font-mono-tabular">VITE_SUPABASE_URL</code> e{" "}
                  <code className="font-mono-tabular">VITE_SUPABASE_ANON_KEY</code> no arquivo{" "}
                  <code className="font-mono-tabular">.env</code> ou na Vercel, e execute{" "}
                  <code className="font-mono-tabular">supabase/schema.sql</code> no SQL Editor.
                </p>
              </div>
            </div>

            {onContinueLocalOfflineDemo && (
              <button
                type="button"
                onClick={onContinueLocalOfflineDemo}
                className="w-full min-h-[48px] rounded-xl bg-[#176b4d] hover:bg-[#13583f] text-white text-sm font-semibold transition-colors"
              >
                Continuar em modo local (IndexedDB)
              </button>
            )}
          </div>
        ) : (
          <div className="bg-white rounded-2xl border border-slate-200 p-5 sm:p-6 shadow-sm space-y-5">
            {!isOnline && (
              <div className="rounded-xl bg-amber-50 border border-amber-200 px-3.5 py-2.5 text-xs text-amber-900 flex items-center gap-2">
                <WifiOff className="w-4 h-4 shrink-0 text-amber-700" />
                <span>
                  Você está offline. Após entrar uma vez com internet, o acesso offline fica liberado automaticamente.
                </span>
              </div>
            )}

            <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-xl">
              <button
                type="button"
                onClick={() => {
                  setMode("login");
                  setError(null);
                }}
                className={`min-h-[42px] rounded-lg text-sm font-semibold transition-colors ${
                  mode === "login"
                    ? "bg-white text-[#176b4d] shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Entrar
              </button>
              <button
                type="button"
                onClick={() => {
                  setMode("signup");
                  setError(null);
                }}
                className={`min-h-[42px] rounded-lg text-sm font-semibold transition-colors ${
                  mode === "signup"
                    ? "bg-white text-[#176b4d] shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Criar conta
              </button>
            </div>

            <form onSubmit={(e) => void handleSubmit(e)} className="space-y-4">
              {mode === "signup" && (
                <div>
                  <label htmlFor="auth-nome" className="block text-xs font-semibold text-slate-700 mb-1">
                    Nome completo
                  </label>
                  <div className="relative">
                    <User className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                    <input
                      id="auth-nome"
                      type="text"
                      value={nome}
                      onChange={(e) => setNome(e.target.value)}
                      placeholder="Ex.: João Silva"
                      required
                      className="w-full min-h-[48px] pl-10 pr-3.5 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                    />
                  </div>
                </div>
              )}

              <div>
                <label htmlFor="auth-email" className="block text-xs font-semibold text-slate-700 mb-1">
                  E-mail
                </label>
                <div className="relative">
                  <Mail className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                  <input
                    id="auth-email"
                    type="email"
                    autoComplete="email"
                    value={email}
                    onChange={(e) => setEmail(e.target.value)}
                    placeholder="usuario@empresa.com"
                    required
                    className="w-full min-h-[48px] pl-10 pr-3.5 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                  />
                </div>
              </div>

              <div>
                <label htmlFor="auth-password" className="block text-xs font-semibold text-slate-700 mb-1">
                  Senha
                </label>
                <div className="relative">
                  <Lock className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                  <input
                    id="auth-password"
                    type={showPassword ? "text" : "password"}
                    autoComplete={mode === "login" ? "current-password" : "new-password"}
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="Mínimo 6 caracteres"
                    required
                    className="w-full min-h-[48px] pl-10 pr-12 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-[#176b4d] focus:outline-none text-sm text-slate-900"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((prev) => !prev)}
                    aria-label={showPassword ? "Ocultar senha" : "Visualizar senha"}
                    title={showPassword ? "Ocultar senha" : "Visualizar senha"}
                    className="absolute right-1 top-1/2 -translate-y-1/2 min-w-[40px] min-h-[40px] rounded-lg text-slate-500 hover:text-slate-800 hover:bg-slate-200/60 flex items-center justify-center transition-colors"
                  >
                    {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>

              {error && (
                <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-800 flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-red-600" />
                  <span>{error}</span>
                </div>
              )}

              {infoMsg && (
                <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2.5 text-xs text-emerald-900">
                  {infoMsg}
                </div>
              )}

              <button
                type="submit"
                disabled={loading}
                className="w-full min-h-[48px] rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-sm font-semibold transition-colors"
              >
                {loading
                  ? "Autenticando..."
                  : mode === "login"
                    ? "Entrar no Checklist"
                    : "Criar conta e entrar"}
              </button>
            </form>
          </div>
        )}
      </div>
    </div>
  );
};
