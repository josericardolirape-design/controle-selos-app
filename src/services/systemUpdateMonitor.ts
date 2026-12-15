import type { SupabaseClient } from "@supabase/supabase-js";

export interface AppVersionCheckResult {
  status: "atualizado" | "desatualizado" | "erro_verificacao";
  currentBuiltAt: string;
  currentVersion: string;
  currentCommitSha: string;
  remoteBuiltAt?: string;
  remoteVersion?: string;
  remoteCommitSha?: string;
  serviceWorkerWaiting: boolean;
  errorMessage?: string;
}

export interface SupabaseHealthCheckResult {
  checkedAt: string;
  connected: boolean;
  userEmail?: string;
  userRole?: string;
  hasLaudoPdfUrlColumn: boolean;
  hasMoradoresCpfTable: boolean;
  hasMoradoresPdfTitleColumns: boolean;
  hasRnl2ColunaAColumn: boolean;
  selosCount: number;
  selosWithPdfCount: number;
  servicosCount: number;
  moradoresTotalCount: number;
  moradoresWithCpfCount: number;
  moradoresWithPdfTitleCount: number;
  lastMoradorUpdatedAt?: string;
  lastSeloUpdatedAt?: string;
  rlsWriteError?: string;
  pendingActions: string[];
  errorMessage?: string;
}

export interface SystemUpdateHealthSnapshot {
  checkedAt: string;
  vercel: AppVersionCheckResult;
  supabase: SupabaseHealthCheckResult;
}

function getCompiledBuildInfo(): {
  builtAt: string;
  version: string;
  commitSha: string;
} {
  try {
    return {
      builtAt: typeof __APP_BUILD_TIME__ !== "undefined" ? __APP_BUILD_TIME__ : "",
      version: typeof __APP_VERSION__ !== "undefined" ? __APP_VERSION__ : "0.0.0",
      commitSha: typeof __APP_COMMIT_SHA__ !== "undefined" ? __APP_COMMIT_SHA__ : "",
    };
  } catch {
    return { builtAt: "", version: "0.0.0", commitSha: "" };
  }
}

export async function checkVercelBuildStatus(): Promise<AppVersionCheckResult> {
  const local = getCompiledBuildInfo();
  let swWaiting = false;

  if (typeof navigator !== "undefined" && "serviceWorker" in navigator) {
    try {
      const reg = await navigator.serviceWorker.getRegistration();
      if (reg) {
        await reg.update().catch(() => {});
        swWaiting = Boolean(reg.waiting || reg.installing);
      }
    } catch {
      // ignora erro de SW
    }
  }

  try {
    const resp = await fetch(`/version.json?t=${Date.now()}`, {
      cache: "no-store",
      headers: { "Cache-Control": "no-cache" },
    });
    if (!resp.ok) {
      return {
        status: "erro_verificacao",
        currentBuiltAt: local.builtAt,
        currentVersion: local.version,
        currentCommitSha: local.commitSha,
        serviceWorkerWaiting: swWaiting,
        errorMessage: `HTTP ${resp.status} ao consultar /version.json.`,
      };
    }
    const remote = (await resp.json()) as {
      builtAt?: string;
      version?: string;
      commitSha?: string;
    };
    const remoteBuiltAt = String(remote.builtAt || "");
    const isNewer =
      swWaiting ||
      (Boolean(remoteBuiltAt) &&
        Boolean(local.builtAt) &&
        remoteBuiltAt !== local.builtAt);

    return {
      status: isNewer ? "desatualizado" : "atualizado",
      currentBuiltAt: local.builtAt,
      currentVersion: local.version,
      currentCommitSha: local.commitSha,
      remoteBuiltAt,
      remoteVersion: String(remote.version || ""),
      remoteCommitSha: String(remote.commitSha || ""),
      serviceWorkerWaiting: swWaiting,
    };
  } catch (err) {
    return {
      status: swWaiting ? "desatualizado" : "erro_verificacao",
      currentBuiltAt: local.builtAt,
      currentVersion: local.version,
      currentCommitSha: local.commitSha,
      serviceWorkerWaiting: swWaiting,
      errorMessage:
        err instanceof Error ? err.message : "Não foi possível consultar a versão no servidor.",
    };
  }
}

export async function checkSupabaseHealthStatus(
  supabase: SupabaseClient | null,
): Promise<SupabaseHealthCheckResult> {
  const checkedAt = new Date().toISOString();
  const base: SupabaseHealthCheckResult = {
    checkedAt,
    connected: Boolean(supabase),
    hasLaudoPdfUrlColumn: false,
    hasMoradoresCpfTable: false,
    hasMoradoresPdfTitleColumns: false,
    hasRnl2ColunaAColumn: false,
    selosCount: 0,
    selosWithPdfCount: 0,
    servicosCount: 0,
    moradoresTotalCount: 0,
    moradoresWithCpfCount: 0,
    moradoresWithPdfTitleCount: 0,
    pendingActions: [],
  };

  if (!supabase) {
    return {
      ...base,
      errorMessage: "Supabase não configurado (VITE_SUPABASE_URL / VITE_SUPABASE_ANON_KEY).",
      pendingActions: ["Configurar variáveis do Supabase no Vercel e recarregar o app."],
    };
  }

  try {
    const authRes = await supabase.auth.getUser().catch(() => null);
    const user = authRes?.data?.user;
    if (user) {
      base.userEmail = user.email || undefined;
      const perfilRes = await supabase
        .from("perfis_usuarios")
        .select("role, ativo")
        .eq("id", user.id)
        .maybeSingle();
      if (perfilRes.data) {
        base.userRole = `${String(perfilRes.data.role || "")}${perfilRes.data.ativo === false ? " (inativo)" : ""}`;
      }
    }

    // 1. Verifica selos e coluna laudo_pdf_url
    const [selosTotalRes, selosWithPdfRes, latestSeloRes, servicosTotalRes] = await Promise.all([
      supabase.from("selos").select("id", { count: "exact", head: true }).is("deleted_at", null),
      supabase
        .from("selos")
        .select("id", { count: "exact", head: true })
        .is("deleted_at", null)
        .not("laudo_pdf_url", "is", null)
        .neq("laudo_pdf_url", ""),
      supabase
        .from("selos")
        .select("updated_at")
        .is("deleted_at", null)
        .order("updated_at", { ascending: false })
        .limit(1)
        .maybeSingle(),
      supabase.from("servicos_selos").select("id", { count: "exact", head: true }),
    ]);

    if (selosTotalRes.error) {
      base.errorMessage = selosTotalRes.error.message;
      base.pendingActions.push(`Erro ao consultar selos: ${selosTotalRes.error.message}`);
    } else {
      base.selosCount = Number(selosTotalRes.count ?? 0);
    }

    if (!selosWithPdfRes.error) {
      base.hasLaudoPdfUrlColumn = true;
      base.selosWithPdfCount = Number(selosWithPdfRes.count ?? 0);
    } else if (/laudo_pdf_url/i.test(selosWithPdfRes.error.message)) {
      base.hasLaudoPdfUrlColumn = false;
      base.pendingActions.push(
        "Coluna laudo_pdf_url não existe em public.selos no Supabase. Execute o SQL completo no SQL Editor.",
      );
    }

    if (latestSeloRes.data?.updated_at) {
      base.lastSeloUpdatedAt = String(latestSeloRes.data.updated_at);
    }
    if (!servicosTotalRes.error) {
      base.servicosCount = Number(servicosTotalRes.count ?? 0);
    }

    // 2. Verifica moradores_cpf + colunas pdf_titulo / pdf_titulo_base / pdf_url
    const moradoresTotalRes = await supabase
      .from("moradores_cpf")
      .select("id", { count: "exact", head: true });

    if (moradoresTotalRes.error) {
      base.hasMoradoresCpfTable = false;
      base.pendingActions.push(
        "Tabela public.moradores_cpf ainda não foi criada no Supabase. Copie e execute o SQL completo no SQL Editor.",
      );
    } else {
      base.hasMoradoresCpfTable = true;
      base.moradoresTotalCount = Number(moradoresTotalRes.count ?? 0);

      const [withCpfRes, withPdfTitleRes, latestMoradorRes] = await Promise.all([
        supabase
          .from("moradores_cpf")
          .select("id", { count: "exact", head: true })
          .neq("cpf_digits", ""),
        supabase
          .from("moradores_cpf")
          .select("id", { count: "exact", head: true })
          .neq("pdf_titulo", ""),
        supabase
          .from("moradores_cpf")
          .select("updated_at")
          .order("updated_at", { ascending: false })
          .limit(1)
          .maybeSingle(),
      ]);

      if (!withCpfRes.error) {
        base.moradoresWithCpfCount = Number(withCpfRes.count ?? 0);
      }

      if (withPdfTitleRes.error && /pdf_titulo/i.test(withPdfTitleRes.error.message)) {
        base.hasMoradoresPdfTitleColumns = false;
        base.pendingActions.push(
          "Faltam as colunas pdf_titulo, pdf_titulo_base e pdf_url em public.moradores_cpf. Execute o SQL completo no SQL Editor.",
        );
      } else if (!withPdfTitleRes.error) {
        base.hasMoradoresPdfTitleColumns = true;
        base.moradoresWithPdfTitleCount = Number(withPdfTitleRes.count ?? 0);
      }

      if (latestMoradorRes.data?.updated_at) {
        base.lastMoradorUpdatedAt = String(latestMoradorRes.data.updated_at);
      }

      if (base.moradoresWithCpfCount === 0) {
        base.pendingActions.push(
          "Tabela moradores_cpf criada, mas com 0 CPFs cadastrados. Importe as planilhas Excel na aba Importar Excel para alimentar o motor de CPF.",
        );
      }
    }

    // 3. Verifica coluna rnl2_coluna_a em public.areas
    const areasColARes = await supabase
      .from("areas")
      .select("rnl2_coluna_a")
      .limit(1);
    if (areasColARes.error && /rnl2_coluna_a/i.test(areasColARes.error.message)) {
      base.hasRnl2ColunaAColumn = false;
      base.pendingActions.push(
        "Coluna rnl2_coluna_a ainda não existe em public.areas no Supabase. Execute o SQL atualizado no SQL Editor.",
      );
    } else if (!areasColARes.error) {
      base.hasRnl2ColunaAColumn = true;
    }

    return base;
  } catch (err) {
    return {
      ...base,
      errorMessage:
        err instanceof Error ? err.message : "Erro ao verificar saúde do Supabase.",
    };
  }
}

export async function runSystemUpdateHealthCheck(
  supabase: SupabaseClient | null,
): Promise<SystemUpdateHealthSnapshot> {
  const [vercel, supabaseHealth] = await Promise.all([
    checkVercelBuildStatus(),
    checkSupabaseHealthStatus(supabase),
  ]);
  return {
    checkedAt: new Date().toISOString(),
    vercel,
    supabase: supabaseHealth,
  };
}
