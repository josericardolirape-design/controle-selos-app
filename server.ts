import "dotenv/config";
import express from "express";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT) || 3000;
const REQUEST_TIMEOUT_MS = 55_000;

function validateAppsScriptUrl(rawUrl: string | undefined): URL | null {
  if (!rawUrl || typeof rawUrl !== "string") return null;
  const trimmed = rawUrl.trim();
  if (!trimmed) return null;
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol !== "https:") return null;
    if (parsed.hostname !== "script.google.com") return null;
    const validPath =
      /^\/macros\/s\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(parsed.pathname) ||
      /^\/a\/macros\/[^/]+\/s\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(parsed.pathname);
    if (!validPath) return null;
    return parsed;
  } catch {
    return null;
  }
}

function resolveTargetUrl(req: express.Request): URL | null {
  const headerUrl = req.header("x-gas-url");
  const fromHeader = validateAppsScriptUrl(headerUrl);
  if (fromHeader) return fromHeader;
  return validateAppsScriptUrl(process.env.APPS_SCRIPT_URL);
}

async function forwardToAppsScript(target: URL, init?: RequestInit) {
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);

  try {
    const response = await fetch(target.toString(), {
      ...init,
      redirect: "follow",
      signal: controller.signal,
    });
    const text = await response.text();
    try {
      const json = JSON.parse(text);
      return { status: response.ok ? 200 : response.status, body: json };
    } catch {
      const isHtmlAuth =
        text.includes("accounts.google.com") ||
        text.includes("<!DOCTYPE html") ||
        text.includes("<html");
      return {
        status: 502,
        body: {
          ok: false,
          error: {
            code: isHtmlAuth ? "gas_auth_required" : "gas_invalid_response",
            message: isHtmlAuth
              ? "O Google Apps Script pediu login ou não está publicado com acesso 'Qualquer pessoa' (Anyone)."
              : "Resposta inesperada do Google Apps Script. Verifique se a URL /exec está correta.",
          },
        },
      };
    }
  } catch (error) {
    const isTimeout = error instanceof Error && error.name === "AbortError";
    return {
      status: isTimeout ? 504 : 502,
      body: {
        ok: false,
        error: {
          code: isTimeout ? "gas_timeout" : "gas_network_error",
          message: isTimeout
            ? "O Google Apps Script demorou demais para responder. Os dados permanecem salvos na fila local para reenvio."
            : "Não foi possível conectar ao Google Apps Script. Verifique sua conexão e a URL configurada.",
        },
      },
    };
  } finally {
    clearTimeout(timeoutId);
  }
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: "2mb" }));

  app.get("/api/config/status", (_req, res) => {
    const envUrl = validateAppsScriptUrl(process.env.APPS_SCRIPT_URL);
    res.json({ ok: true, hasServerUrl: Boolean(envUrl) });
  });

  app.get("/api/gas", async (req, res) => {
    const target = resolveTargetUrl(req);
    if (!target) {
      res.status(400).json({
        ok: false,
        error: {
          code: "gas_not_configured",
          message: "Configure uma URL válida do Google Apps Script (https://script.google.com/macros/s/.../exec).",
        },
      });
      return;
    }

    const forwardUrl = new URL(target.toString());
    for (const [key, value] of Object.entries(req.query)) {
      if (typeof value === "string") {
        forwardUrl.searchParams.set(key, value);
      }
    }

    const result = await forwardToAppsScript(forwardUrl, { method: "GET" });
    res.status(result.status).json(result.body);
  });

  app.post("/api/gas", async (req, res) => {
    const target = resolveTargetUrl(req);
    if (!target) {
      res.status(400).json({
        ok: false,
        error: {
          code: "gas_not_configured",
          message: "Configure uma URL válida do Google Apps Script (https://script.google.com/macros/s/.../exec).",
        },
      });
      return;
    }

    const body = req.body;
    if (!body || typeof body !== "object" || typeof body.route !== "string") {
      res.status(400).json({
        ok: false,
        error: {
          code: "invalid_input",
          message: "Payload inválido para encaminhamento ao Google Apps Script.",
        },
      });
      return;
    }

    const result = await forwardToAppsScript(target, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(body),
    });
    res.status(result.status).json(result.body);
  });

  if (process.env.NODE_ENV !== "production") {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, "dist");
    app.use(express.static(distDir));
    app.get("*all", (_req, res) => {
      const indexFile = path.join(distDir, "index.html");
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send("Build not found");
      }
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Checklist de Obras running at http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error("Failed to start server:", err);
  process.exit(1);
});
