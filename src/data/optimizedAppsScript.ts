// Código otimizado do Google Apps Script (v2.15) — compatível 100% com a planilha atual
// com reconciliação Supabase -> Planilha Google, atualização/criação automática das abas "Local - ...",
// laudos PDF no Drive com teste real de gravação, leitura direta da planilha RNL2 no Drive, Coluna W, catálogo e quantidades previstas na aba Poligonais.

export const OPTIMIZED_APPS_SCRIPT_CODE = `const SELOS_HEADERS = [
  "id",
  "numero_selo",
  "localizacao",
  "poligonal",
  "data_inicio",
  "data_fim",
  "status",
  "pendencia",
  "criado_em",
  "atualizado_em",
];

const LEGACY_SELOS_HEADERS = [
  "id",
  "numero_selo",
  "localizacao",
  "poligonal",
  "data_inicio",
  "data_fim",
  "status",
  "criado_em",
  "atualizado_em",
];

const VISITORIAS_HEADERS = [
  "id",
  "localizacao",
  "poligonal",
  "efetivo",
  "data_visitoria",
  "criado_em",
  "atualizado_em",
];

const LEGACY_POLIGONAIS_HEADERS = [
  "id",
  "localizacao",
  "poligonal",
  "criado_em",
  "atualizado_em",
];

const POLIGONAIS_HEADERS = [
  "id",
  "localizacao",
  "poligonal",
  "qtd_selos_previstos",
  "criado_em",
  "atualizado_em",
];

const LEGACY_VISITORIAS_HEADERS = [
  "id",
  "localizacao",
  "poligonal",
  "selo",
  "efetivo",
  "data_visitoria",
  "criado_em",
  "atualizado_em",
];

const LEGACY_AREAS_HEADERS = [
  "id",
  "nome",
  "nome_normalizado",
  "criado_em",
  "atualizado_em",
];

const AREAS_HEADERS = [
  "id",
  "nome",
  "construtora",
  "nome_normalizado",
  "criado_em",
  "atualizado_em",
];

const SERVICOS_SELOS_SHEET_NAME = "serviços selos";
const SERVICOS_SELOS_DEFAULT_HEADERS = [
  "", "", "", "", "", "", "Poligonal - Localização", "Proprietário",
  "Selo (Parte I)", "Selo (Parte J)", "", "",
  "Coluna M", "", "Coluna O", "Coluna P", "Coluna Q",
  "Supressão", "Adição", "Data registro", "Log alteração", "", "Valor final",
];

const DEFAULT_COMPANY = "Sem construtora";
const LOCATION_SHEET_PREFIX = "Local - ";
const COMPANY_SHEET_PREFIX = "Construtora - ";
const PROTECTION_DESCRIPTION = "Checklist de Obras - edição controlada pelo aplicativo";

const LOCATION_VIEW_HEADERS = [
  "Mês",
  "Data",
  "Selo",
  "Poligonal",
  "Status",
  "Data de início",
  "Data de fim",
];

const COMPANY_VIEW_TITLE = "Desempenho da construtora";
const COMPANY_SUMMARY_HEADERS = ["Indicador", "Resultado"];
const COMPANY_LOCATION_HEADERS = [
  "Localização",
  "Poligonais",
  "Selos",
  "Finalizados",
  "Em andamento",
  "Com pendência",
  "Visitorias",
  "Soma de efetivo",
  "Média de efetivo",
  "Produtividade",
];
const COMPANY_SEAL_HEADERS = [
  "Mês",
  "Construtora",
  "Localização",
  "Poligonal",
  "Selo",
  "Status",
  "Data de início",
  "Data de fim",
  "Pendência",
];
const LEGACY_LOCATION_VIEW_HEADERS = [
  "Mês",
  "Data",
  "Tipo",
  "Selo",
  "Poligonal",
  "Status",
  "Efetivo",
  "Data de início",
  "Data de fim",
];

function setupChecklist() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) throw apiError_("Abra este código a partir da planilha do checklist.", "invalid_setup");
    const tz = spreadsheet.getSpreadsheetTimeZone();
    ensureSheets_(spreadsheet, tz);
    const data = loadAllData_(spreadsheet, tz);
    ensureAreasFromRecords_(spreadsheet, data);
    ensurePolygonsFromRecords_(spreadsheet, data);
    sortVisitorias_(data.visitorias);
    configureSheetProtections_(spreadsheet, data);
    const visitoriasSheet = spreadsheet.getSheetByName("Visitorias");
    writeRows_(visitoriasSheet, VISITORIAS_HEADERS, data.visitorias);
    formatVisitoriasSheet_(visitoriasSheet, data.visitorias.length);
    syncLocationSheets_(spreadsheet, data);
    syncCompanySheets_(spreadsheet, data);
    return { ok: true, message: "Abas centrais, visitorias, localizações e construtoras prontas." };
  } finally {
    lock.releaseLock();
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Checklist de Obras")
    .addItem("Atualizar abas por localização e construtora", "atualizarAbasLocalizacoes")
    .addToUi();
}

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (!sheet) return;
    const name = sheet.getName();
    if (name !== "Selos" && name !== "Áreas" && name !== "Poligonais") return;
    if (e.range.getRow() < 2) return;

    const spreadsheet = e.source || SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) return;
    const tz = spreadsheet.getSpreadsheetTimeZone();
    const data = loadAllData_(spreadsheet, tz);
    ensureAreasFromRecords_(spreadsheet, data);

    const existing = buildSheetMap_(spreadsheet);
    const assigned = new Set();
    const row = e.range.getRow();

    if (name === "Selos") {
      const locVal = String(sheet.getRange(row, 3).getValue() || "").replace(/\\s+/g, " ").trim();
      const areaKey = normalizeArea_(locVal);
      const dataFim = isoDate_(sheet.getRange(row, 6).getValue(), tz);
      const statusCell = sheet.getRange(row, 7);
      const expectedStatus = dataFim ? "finalizado" : "em_andamento";
      if (String(statusCell.getValue() || "").trim() !== expectedStatus) {
        statusCell.setValue(expectedStatus);
      }
      const targetKey = areaKey || normalizeArea_(locVal);
      if (targetKey) {
        const area = data.areas.find((a) => normalizeArea_(a.nome) === targetKey);
        const areaName = (area && area.nome) || locVal;
        const locSheet = locationViewSheet_(spreadsheet, areaName, existing, assigned);
        writeLocationView_(locSheet, locationViewRows_(targetKey, data), true);
      }
    } else if (name === "Áreas") {
      const nomeVal = String(sheet.getRange(row, 2).getValue() || "").replace(/\\s+/g, " ").trim();
      const areaKey = normalizeArea_(nomeVal);
      if (areaKey) {
        const locSheet = locationViewSheet_(spreadsheet, nomeVal, existing, assigned);
        writeLocationView_(locSheet, locationViewRows_(areaKey, data), true);
      }
    }
  } catch (_err) {
    // Trigger simples onEdit não pode bloquear edição manual caso falte permissão de proteção
  }
}

function atualizarAbasLocalizacoes() {
  const result = setupChecklist();
  SpreadsheetApp.getUi().alert(result.message);
}

function doGet(event) {
  const params = (event && event.parameter) || {};
  return handleRequest_(params.route || "/api/health", "GET", params, {});
}

function doPost(event) {
  let body;
  try {
    body = JSON.parse(event && event.postData ? event.postData.contents : "");
  } catch {
    return jsonResponse_({ ok: false, error: { message: "Dados inválidos.", code: "invalid_input" } });
  }
  if (!body || typeof body !== "object" || Array.isArray(body)) {
    return jsonResponse_({ ok: false, error: { message: "Dados inválidos.", code: "invalid_input" } });
  }
  const payload = body.payload && typeof body.payload === "object" ? body.payload : {};
  return handleRequest_(body.route, body.method || "POST", {}, payload);
}

function handleRequest_(route, method, params, payload) {
  if (route === "/api/selos/upload-pdf" && method === "POST") {
    try {
      return jsonResponse_(uploadSeloPdfToDrive_(payload));
    } catch (error) {
      return jsonResponse_({
        ok: false,
        error: {
          message: error.message || "Falha ao salvar o PDF no Google Drive.",
          code: error.code || "drive_upload_error",
          details: error.details || null,
        },
      });
    }
  }

  if (route === "/api/selos/list-pdfs") {
    try {
      return jsonResponse_(listSeloPdfsInDrive_());
    } catch (error) {
      return jsonResponse_({
        ok: false,
        error: {
          message: error.message || "Falha ao listar PDFs no Google Drive.",
          code: error.code || "drive_list_error",
          details: error.details || null,
        },
      });
    }
  }

  if (route === "/api/selos/test-drive") {
    try {
      return jsonResponse_(testDriveAccess_(Boolean(payload && payload.checkWrite)));
    } catch (error) {
      return jsonResponse_({
        ok: false,
        error: {
          message: error.message || "Sem permissão para acessar o Google Drive.",
          code: error.code || "drive_auth_error",
          details: error.details || null,
        },
      });
    }
  }

  if (route === "/api/drive/usage") {
    try {
      return jsonResponse_(getDriveAccountUsage_());
    } catch (error) {
      return jsonResponse_({
        ok: false,
        error: {
          message: error.message || "Falha ao consultar uso do Google Drive.",
          code: error.code || "drive_usage_error",
          details: error.details || null,
        },
      });
    }
  }

  if (route === "/api/rnl2/list-files") {
    try {
      return jsonResponse_(listRnl2FilesInDrive_(payload && payload.query));
    } catch (error) {
      return jsonResponse_({
        ok: false,
        error: {
          message: error.message || "Falha ao listar planilhas RNL2 no Google Drive.",
          code: error.code || "drive_list_error",
          details: error.details || null,
        },
      });
    }
  }

  if (route === "/api/rnl2/read-file") {
    try {
      return jsonResponse_(readRnl2FromDrive_(payload && (payload.fileIdOrUrl || payload.fileId || payload.fileUrl)));
    } catch (error) {
      return jsonResponse_({
        ok: false,
        error: {
          message: error.message || "Falha ao ler a planilha RNL2 no Google Drive.",
          code: error.code || "drive_read_error",
          details: error.details || null,
        },
      });
    }
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch {
    return jsonResponse_({
      ok: false,
      error: { message: "A planilha está ocupada. Tente novamente em instantes.", code: "storage_busy" },
    });
  }

  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) throw apiError_("A planilha do checklist não está vinculada ao aplicativo.", "invalid_setup");
    const tz = spreadsheet.getSpreadsheetTimeZone();
    ensureSheets_(spreadsheet, tz);
    const data = loadAllData_(spreadsheet, tz);
    ensureAreasFromRecords_(spreadsheet, data);
    ensurePolygonsFromRecords_(spreadsheet, data);

    if (route === "/api/batch" && method === "POST") {
      return jsonResponse_(executeBatch_(payload, spreadsheet, data));
    }

    if (route === "/api/sync" && method === "POST") {
      sortVisitorias_(data.visitorias);
      configureSheetProtections_(spreadsheet, data);
      const locStats = syncLocationSheets_(spreadsheet, data);
      const compStats = syncCompanySheets_(spreadsheet, data);
      return jsonResponse_({
        ok: true,
        message: "Abas espelho sincronizadas.",
        locationTabsSynced: locStats.syncedTabs,
        locationTabsCreated: locStats.createdTabs,
        companyTabsSynced: compStats.syncedTabs,
      });
    }

    if (route === "/api/reconcile-supabase" && method === "POST") {
      return jsonResponse_(reconcileSupabaseAuthority_(spreadsheet, data, payload, tz));
    }

    const result = executeRoute_(route, method, params, payload, spreadsheet, data, { deferMirrorSync: false });
    return jsonResponse_(result);
  } catch (error) {
    console.error(error);
    return jsonResponse_({
      ok: false,
      error: {
        message: error.message || "Não foi possível concluir a operação na planilha.",
        code: error.code || "storage_error",
        details: error.details || null,
      },
    });
  } finally {
    lock.releaseLock();
  }
}

function loadAllData_(spreadsheet, tz) {
  return {
    selos: readRows_(spreadsheet.getSheetByName("Selos"), SELOS_HEADERS, tz),
    visitorias: readRows_(spreadsheet.getSheetByName("Visitorias"), VISITORIAS_HEADERS, tz),
    areas: readRows_(spreadsheet.getSheetByName("Áreas"), AREAS_HEADERS, tz),
    poligonais: readRows_(spreadsheet.getSheetByName("Poligonais"), POLIGONAIS_HEADERS, tz),
  };
}

function executeBatch_(payload, spreadsheet, data) {
  const ops = Array.isArray(payload.operacoes) ? payload.operacoes : [];
  if (!ops.length) throw apiError_("Nenhuma operação informada no lote.", "invalid_input");

  const dirty = {
    selos: false,
    visitorias: false,
    areas: false,
    poligonais: false,
    locations: new Set(),
    companies: new Set(),
    fullMirror: false,
  };

  const results = [];
  for (let i = 0; i < ops.length; i += 1) {
    const op = ops[i] || {};
    const opRoute = op.route;
    const opMethod = op.method || "POST";
    const opPayload = op.payload || {};
    try {
      const res = executeRoute_(opRoute, opMethod, {}, opPayload, spreadsheet, data, {
        deferWrite: true,
        dirty,
      });
      results.push({ index: i, ok: true, result: res });
    } catch (err) {
      results.push({
        index: i,
        ok: false,
        error: {
          message: err.message || "Falha na operação.",
          code: err.code || "storage_error",
          details: err.details || null,
        },
      });
    }
  }

  flushChanges_(spreadsheet, data, dirty);
  return { ok: true, results };
}

function executeRoute_(route, method, params, payload, spreadsheet, data, opts) {
  const deferWrite = Boolean(opts && opts.deferWrite);
  const dirty = (opts && opts.dirty) || {
    selos: false,
    visitorias: false,
    areas: false,
    poligonais: false,
    locations: new Set(),
    companies: new Set(),
    fullMirror: false,
  };

  if (route === "/api/health" && method === "GET") {
    return {
      ok: true,
      mode: "google-sheets",
      version: "2.15-supabase-local-sync",
      supportsServicosSelos: true,
      supportsCreateServicoSelo: true,
      supportsDrivePdfUpload: true,
      supportsTestDrive: true,
      supportsDriveUsage: true,
      supportsRnl2Drive: true,
      supportsReconcileSupabase: true,
      servicosSelosParserVersion: 6,
    };
  }

  if (route === "/api/bootstrap" && method === "GET") {
    const areas = data.areas
      .slice()
      .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }))
      .map(areaView_);
    const construtoras = Array.from(new Set(data.areas.map(companyForArea_)))
      .sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base" }));
    const poligonaisPorArea = {};
    for (const row of data.poligonais) {
      const areaKey = normalizeArea_(row.localizacao);
      if (!areaKey) continue;
      if (!poligonaisPorArea[areaKey]) poligonaisPorArea[areaKey] = [];
      const poly = String(row.poligonal || "").replace(/\\s+/g, " ").trim();
      if (poly && !poligonaisPorArea[areaKey].some((p) => normalizeText_(p) === normalizeText_(poly))) {
        poligonaisPorArea[areaKey].push(poly);
      }
    }
    Object.keys(poligonaisPorArea).forEach((k) => {
      poligonaisPorArea[k].sort((a, b) => a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }));
    });
    const openSelos = data.selos
      .filter((row) => row.status === "em_andamento")
      .sort((a, b) => String(a.data_inicio || "").localeCompare(String(b.data_inicio || ""))
        || String(a.numero_selo || "").localeCompare(String(b.numero_selo || ""), "pt-BR", { numeric: true }))
      .map(sealView_);
    const allSelos = data.selos
      .slice()
      .sort((a, b) => String(a.localizacao || "").localeCompare(String(b.localizacao || ""), "pt-BR", { sensitivity: "base" })
        || String(a.poligonal || "").localeCompare(String(b.poligonal || ""), "pt-BR", { numeric: true, sensitivity: "base" })
        || String(a.numero_selo || "").localeCompare(String(b.numero_selo || ""), "pt-BR", { numeric: true, sensitivity: "base" }))
      .map(sealView_);
    const poligonaisDetalhadas = data.poligonais.map((row) => ({
      id: row.id,
      localizacao: row.localizacao,
      poligonal: row.poligonal,
      qtd_selos_previstos:
        row.qtd_selos_previstos !== null &&
        row.qtd_selos_previstos !== undefined &&
        row.qtd_selos_previstos !== "" &&
        Number.isFinite(Number(row.qtd_selos_previstos))
          ? Math.max(0, Math.round(Number(row.qtd_selos_previstos)))
          : null,
    }));
    return {
      ok: true,
      areas,
      construtoras,
      poligonaisPorArea,
      poligonaisDetalhadas,
      pares: recentPairs_(data),
      selosEmAndamento: openSelos,
      selosTodos: allSelos,
      supportsServicosSelos: true,
      supportsTestDrive: true,
      supportsRnl2Drive: true,
      supportsReconcileSupabase: true,
      servicosSelosParserVersion: 6,
      versaoScript: "2.15-supabase-local-sync",
    };
  }

  if (route === "/api/areas" && method === "GET") {
    const query = normalizeArea_(params.q);
    const areas = data.areas
      .filter((area) => !query || normalizeArea_(area.nome).includes(query))
      .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }));
    return { ok: true, areas: areas.map(areaView_) };
  }

  if (route === "/api/construtoras" && method === "GET") {
    const construtoras = Array.from(new Set(data.areas.map(companyForArea_)))
      .sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base" }));
    return { ok: true, construtoras };
  }

  if (route === "/api/areas" && method === "POST") {
    const nome = cleanText_(payload.nome, "o nome da área", 120);
    const construtora = payload.construtora === undefined || payload.construtora === null || payload.construtora === ""
      ? DEFAULT_COMPANY
      : cleanText_(payload.construtora, "a construtora", 120);
    const areaKey = normalizeArea_(nome);
    if (!areaKey) throw apiError_("Informe o nome da área corretamente.", "invalid_input");
    const existing = data.areas.find((area) => normalizeArea_(area.nome) === areaKey);
    if (existing) {
      throw apiError_(
        \`A área \${existing.nome} já está cadastrada.\`,
        "area_duplicada",
        { existente: areaView_(existing) },
      );
    }
    const semelhantes = findSimilarAreas_(data.areas, areaKey);
    if (semelhantes.length) {
      throw apiError_(
        \`Existe uma área com nome muito parecido: \${semelhantes[0].nome}. Confira antes de cadastrar outra.\`,
        "area_semelhante",
        { semelhantes: semelhantes.map(areaView_) },
      );
    }
    const now = new Date().toISOString();
    const area = {
      id: Utilities.getUuid(),
      nome,
      construtora,
      nome_normalizado: areaKey,
      criado_em: now,
      atualizado_em: now,
    };
    data.areas.push(area);
    dirty.areas = true;
    dirty.locations.add(areaKey);
    dirty.companies.add(companyForArea_(area));
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true, area: areaView_(area) };
  }

  if (route === "/api/poligonais" && method === "GET") {
    const localizacao = cleanText_(params.localizacao, "a localização", 120);
    const areaKey = normalizeArea_(localizacao);
    const seen = new Set();
    const poligonais = [];
    for (const row of data.poligonais) {
      if (normalizeArea_(row.localizacao) !== areaKey) continue;
      const poligonal = String(row.poligonal || "").replace(/\\s+/g, " ").trim();
      const key = normalizeText_(poligonal);
      if (!key || seen.has(key)) continue;
      seen.add(key);
      poligonais.push(poligonal);
    }
    poligonais.sort((a, b) => a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }));
    return { ok: true, poligonais };
  }

  if (route === "/api/cadastros" && method === "POST") {
    const localizacaoInformada = cleanText_(payload.localizacao, "a localização", 120);
    const poligonal = cleanText_(payload.poligonal, "a poligonal", 60);
    const construtora = cleanText_(payload.construtora, "a construtora", 120);
    const areaKey = normalizeArea_(localizacaoInformada);
    if (!areaKey) throw apiError_("Informe o nome da localização corretamente.", "invalid_input");
    let area = data.areas.find((item) => normalizeArea_(item.nome) === areaKey);
    let construtoraAtualizada = false;
    if (!area) {
      const semelhantes = findSimilarAreas_(data.areas, areaKey);
      if (semelhantes.length) {
        throw apiError_(
          \`Existe uma localização com nome muito parecido: \${semelhantes[0].nome}. Confira antes de cadastrar outra.\`,
          "area_semelhante",
          { semelhantes: semelhantes.map(areaView_) },
        );
      }
      const now = new Date().toISOString();
      area = {
        id: Utilities.getUuid(),
        nome: localizacaoInformada,
        construtora,
        nome_normalizado: areaKey,
        criado_em: now,
        atualizado_em: now,
      };
      data.areas.push(area);
      dirty.areas = true;
    } else {
      const construtoraAtual = String(area.construtora || "").trim() || DEFAULT_COMPANY;
      if (construtoraAtual === DEFAULT_COMPANY) {
        area.construtora = construtora;
        area.atualizado_em = new Date().toISOString();
        construtoraAtualizada = true;
        dirty.areas = true;
        dirty.companies.add(DEFAULT_COMPANY);
      } else if (normalizeText_(construtoraAtual) !== normalizeText_(construtora)) {
        throw apiError_(
          \`A localização \${area.nome} já está vinculada à construtora \${construtoraAtual}.\`,
          "area_construtora_divergente",
          { existente: areaView_(area) },
        );
      }
    }
    const rawPrevistos = payload.qtd_selos_previstos;
    let qtdSelosPrevistos = null;
    if (rawPrevistos !== undefined && rawPrevistos !== null && String(rawPrevistos).trim() !== "") {
      const parsedPrev = Number(rawPrevistos);
      if (!Number.isFinite(parsedPrev) || parsedPrev < 0) {
        throw apiError_("Informe a quantidade prevista de selos corretamente.", "invalid_input");
      }
      qtdSelosPrevistos = Math.round(parsedPrev);
    }

    const polygonKey = normalizeText_(poligonal);
    const existing = data.poligonais.find((item) => normalizeArea_(item.localizacao) === areaKey
      && normalizeText_(item.poligonal) === polygonKey);
    if (existing) {
      if (qtdSelosPrevistos !== null) {
        existing.qtd_selos_previstos = qtdSelosPrevistos;
        existing.atualizado_em = new Date().toISOString();
        dirty.poligonais = true;
      }
      if (construtoraAtualizada || dirty.poligonais) {
        dirty.locations.add(areaKey);
        dirty.companies.add(companyForArea_(area));
        if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
      }
      return { ok: true, area: areaView_(area), poligonal, qtd_selos_previstos: existing.qtd_selos_previstos ?? null, criado: false };
    }
    const now = new Date().toISOString();
    data.poligonais.push({
      id: Utilities.getUuid(),
      localizacao: area.nome,
      poligonal,
      qtd_selos_previstos: qtdSelosPrevistos === null ? "" : qtdSelosPrevistos,
      criado_em: now,
      atualizado_em: now,
    });
    dirty.poligonais = true;
    dirty.locations.add(areaKey);
    dirty.companies.add(companyForArea_(area));
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true, area: areaView_(area), poligonal, qtd_selos_previstos: qtdSelosPrevistos, criado: true };
  }

  if (route === "/api/cadastros" && method === "PATCH") {
    const areaId = cleanText_(payload.area_id, "o identificador da localização", 120);
    const localizacaoOriginal = cleanText_(payload.localizacao_original, "a localização original", 120);
    const poligonalOriginal = cleanText_(payload.poligonal_original, "a poligonal original", 60);
    const localizacao = cleanText_(payload.localizacao, "a localização", 120);
    const poligonal = cleanText_(payload.poligonal, "a poligonal", 60);
    const construtora = cleanText_(payload.construtora, "a construtora", 120);
    const originalAreaKey = normalizeArea_(localizacaoOriginal);
    const areaKey = normalizeArea_(localizacao);
    const originalPolygonKey = normalizeText_(poligonalOriginal);
    const polygonKey = normalizeText_(poligonal);
    const area = data.areas.find((item) => item.id === areaId)
      || data.areas.find((item) => normalizeArea_(item.nome) === originalAreaKey);
    if (!area || normalizeArea_(area.nome) !== originalAreaKey) {
      throw apiError_("O cadastro selecionado não foi encontrado. Atualize a pesquisa e tente novamente.", "cadastro_nao_encontrado");
    }
    const poligonalSelecionada = data.poligonais.find((item) => normalizeArea_(item.localizacao) === originalAreaKey
      && normalizeText_(item.poligonal) === originalPolygonKey);
    if (!poligonalSelecionada) {
      throw apiError_("A poligonal selecionada não foi encontrada. Atualize a pesquisa e tente novamente.", "cadastro_nao_encontrado");
    }
    const areaExistente = data.areas.find((item) => item.id !== area.id && normalizeArea_(item.nome) === areaKey);
    if (areaExistente) {
      throw apiError_(
        \`A localização \${areaExistente.nome} já está cadastrada. Escolha outro nome.\`,
        "area_ja_existente",
        { existente: areaView_(areaExistente) },
      );
    }
    const semelhantes = findSimilarAreas_(data.areas, areaKey).filter((item) => item.id !== area.id);
    if (areaKey !== originalAreaKey && semelhantes.length) {
      throw apiError_(
        \`Existe uma localização com nome muito parecido: \${semelhantes[0].nome}. Confira antes de renomear.\`,
        "area_semelhante",
        { semelhantes: semelhantes.map(areaView_) },
      );
    }
    const poligonalExistente = data.poligonais.find((item) => item.id !== poligonalSelecionada.id
      && normalizeArea_(item.localizacao) === areaKey && normalizeText_(item.poligonal) === polygonKey);
    if (poligonalExistente) {
      throw apiError_(
        \`A poligonal \${poligonalExistente.poligonal} já está cadastrada nesta localização.\`,
        "poligonal_ja_existente",
      );
    }

    const now = new Date().toISOString();
    if (area.nome !== localizacao) {
      area.nome = localizacao;
      area.nome_normalizado = areaKey;
      for (const item of data.poligonais) {
        if (normalizeArea_(item.localizacao) !== originalAreaKey) continue;
        item.localizacao = localizacao;
        item.atualizado_em = now;
      }
      for (const item of data.selos) {
        if (normalizeArea_(item.localizacao) !== originalAreaKey) continue;
        item.localizacao = localizacao;
        item.atualizado_em = now;
        dirty.selos = true;
      }
      for (const item of data.visitorias) {
        if (normalizeArea_(item.localizacao) !== originalAreaKey) continue;
        item.localizacao = localizacao;
        item.atualizado_em = now;
        dirty.visitorias = true;
      }
    }
    const rawPrevistosPatch = payload.qtd_selos_previstos;
    if (rawPrevistosPatch !== undefined) {
      if (rawPrevistosPatch === null || String(rawPrevistosPatch).trim() === "") {
        poligonalSelecionada.qtd_selos_previstos = "";
      } else {
        const parsedPrev = Number(rawPrevistosPatch);
        if (!Number.isFinite(parsedPrev) || parsedPrev < 0) {
          throw apiError_("Informe a quantidade prevista de selos corretamente.", "invalid_input");
        }
        poligonalSelecionada.qtd_selos_previstos = Math.round(parsedPrev);
      }
    }
    area.construtora = construtora;
    area.atualizado_em = now;
    poligonalSelecionada.localizacao = localizacao;
    poligonalSelecionada.poligonal = poligonal;
    poligonalSelecionada.atualizado_em = now;
    if (poligonalOriginal !== poligonal) {
      for (const item of data.selos) {
        if (normalizeArea_(item.localizacao) !== areaKey || normalizeText_(item.poligonal) !== originalPolygonKey) continue;
        item.poligonal = poligonal;
        item.atualizado_em = now;
        dirty.selos = true;
      }
      for (const item of data.visitorias) {
        if (normalizeArea_(item.localizacao) !== areaKey || normalizeText_(item.poligonal) !== originalPolygonKey) continue;
        item.poligonal = poligonal;
        item.atualizado_em = now;
        dirty.visitorias = true;
      }
    }
    dirty.areas = true;
    dirty.poligonais = true;
    dirty.fullMirror = true;
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true, area: areaView_(area), poligonal, criado: false, atualizado: true };
  }

  if (route === "/api/pares" && method === "GET") {
    return { ok: true, pares: recentPairs_(data) };
  }

  if (route === "/api/selos" && method === "GET") {
    const localizacao = cleanText_(params.localizacao, "a localização", 120);
    const poligonal = cleanText_(params.poligonal, "a poligonal", 60);
    const seloParam = String(params.selo || "").trim();
    const selo = seloParam ? cleanText_(seloParam, "o selo", 40) : "";
    const selos = data.selos
      .filter((row) => row.status === "em_andamento"
        && normalizeArea_(row.localizacao) === normalizeArea_(localizacao)
        && normalizeText_(row.poligonal) === normalizeText_(poligonal)
        && (!selo || normalizeSeal_(row.numero_selo) === normalizeSeal_(selo)))
      .sort((a, b) => a.data_inicio.localeCompare(b.data_inicio)
        || a.numero_selo.localeCompare(b.numero_selo, "pt-BR", { numeric: true }));
    return { ok: true, selos: selos.map(sealView_) };
  }

  if (route === "/api/selos" && method === "POST") {
    const numero = cleanText_(payload.numero_selo, "o número do selo", 40);
    const localizacaoInformada = cleanText_(payload.localizacao, "a localização", 120);
    const area = requireArea_(data.areas, localizacaoInformada);
    const localizacao = area.nome;
    const poligonal = cleanText_(payload.poligonal, "a poligonal", 60);
    const inicio = cleanDate_(payload.data_inicio, "a data de início");
    const sealKey = normalizeSeal_(numero);
    if (!sealKey) throw apiError_("Informe o número do selo corretamente.", "invalid_input");
    const poligonalKey = normalizeText_(poligonal);
    const areaKey = normalizeArea_(localizacao);
    const existing = data.selos.find((row) => normalizeArea_(row.localizacao) === areaKey
      && normalizeSeal_(row.numero_selo) === sealKey
      && normalizeText_(row.poligonal) === poligonalKey);
    if (existing) {
      throw apiError_(
        \`O selo \${existing.numero_selo} já está cadastrado na poligonal \${existing.poligonal}, em \${existing.localizacao}.\`,
        "selo_duplicado",
        { existente: sealView_(existing) },
      );
    }
    const now = new Date().toISOString();
    const selo = {
      id: Utilities.getUuid(),
      numero_selo: numero,
      localizacao,
      poligonal,
      data_inicio: inicio,
      data_fim: null,
      status: "em_andamento",
      pendencia: "",
      criado_em: now,
      atualizado_em: now,
    };
    data.selos.push(selo);
    dirty.selos = true;
    if (ensureSinglePolygon_(data, localizacao, poligonal, now)) dirty.poligonais = true;
    dirty.locations.add(areaKey);
    dirty.companies.add(companyForArea_(area));
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true, selo: sealView_(selo) };
  }

  const sealMatch = String(route || "").match(/^\\/api\\/selos\\/(.+)$/);
  if (sealMatch && method === "PATCH") {
    const id = decodeURIComponent(sealMatch[1]);
    let selo = data.selos.find((row) => row.id === id);
    if (!selo && payload.localizacao && payload.numero_selo) {
      const fallbackAreaKey = normalizeArea_(payload.localizacao);
      const fallbackSealKey = normalizeSeal_(payload.numero_selo);
      const fallbackPoly = String(payload.poligonal || "");
      selo = data.selos.find((row) =>
        normalizeArea_(row.localizacao) === fallbackAreaKey
        && normalizeSeal_(row.numero_selo) === fallbackSealKey
        && (!fallbackPoly || matchPoligonal_(row.poligonal, fallbackPoly)));
    }
    const inicio = cleanDate_(payload.data_inicio, "a data de início");
    const fim = payload.data_fim === null || payload.data_fim === ""
      ? null : cleanDate_(payload.data_fim, "a data de fim");
    if (fim && fim < inicio) throw apiError_("A data de fim não pode ser anterior à data de início.", "invalid_date_range");
    const now = new Date().toISOString();

    if (!selo) {
      if (payload.localizacao && payload.poligonal && payload.numero_selo) {
        const localizacaoInf = cleanText_(payload.localizacao, "a localização", 120);
        const poligonalInf = cleanText_(payload.poligonal, "a poligonal", 60);
        const numeroInf = cleanText_(payload.numero_selo, "o número do selo", 40);
        const areaInf = ensureAreaExists_(data, localizacaoInf, payload.construtora, now, dirty);
        selo = {
          id: id || Utilities.getUuid(),
          numero_selo: numeroInf,
          localizacao: areaInf.nome,
          poligonal: poligonalInf,
          data_inicio: inicio,
          data_fim: fim,
          status: fim ? "finalizado" : "em_andamento",
          pendencia: payload.pendencia === undefined ? "" : cleanPendencia_(payload.pendencia),
          criado_em: now,
          atualizado_em: now,
        };
        data.selos.push(selo);
        if (ensureSinglePolygon_(data, areaInf.nome, poligonalInf, now)) dirty.poligonais = true;
      } else {
        throw apiError_("Selo não encontrado.", "not_found");
      }
    } else {
      if (payload.numero_selo) selo.numero_selo = cleanText_(payload.numero_selo, "o número do selo", 40);
      if (payload.localizacao) {
        const areaInf = ensureAreaExists_(data, cleanText_(payload.localizacao, "a localização", 120), payload.construtora, now, dirty);
        if (normalizeArea_(selo.localizacao) !== normalizeArea_(areaInf.nome)) {
          dirty.locations.add(normalizeArea_(selo.localizacao));
        }
        selo.localizacao = areaInf.nome;
      }
      if (payload.poligonal) selo.poligonal = cleanText_(payload.poligonal, "a poligonal", 60);
      const pendencia = payload.pendencia === undefined
        ? String(selo.pendencia || "").replace(/\\s+/g, " ").trim()
        : cleanPendencia_(payload.pendencia);
      selo.data_inicio = inicio;
      selo.data_fim = fim;
      selo.status = fim ? "finalizado" : "em_andamento";
      selo.pendencia = pendencia;
      selo.atualizado_em = now;
    }

    dirty.selos = true;
    dirty.locations.add(normalizeArea_(selo.localizacao));
    dirty.companies.add(companyForLocation_(data.areas, selo.localizacao));
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true, selo: sealView_(selo) };
  }

  if (sealMatch && method === "DELETE") {
    const id = decodeURIComponent(sealMatch[1]);
    const index = data.selos.findIndex((row) => row.id === id);
    if (index < 0) throw apiError_("Selo não encontrado.", "not_found");
    const [removed] = data.selos.splice(index, 1);
    dirty.selos = true;
    dirty.locations.add(normalizeArea_(removed.localizacao));
    dirty.companies.add(companyForLocation_(data.areas, removed.localizacao));
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true };
  }

  if (route === "/api/visitorias" && method === "GET") {
    return {
      ok: true,
      visitorias: data.visitorias.map(visitoriaView_),
    };
  }

  if (route === "/api/visitorias" && method === "POST") {
    const localizacaoInformada = cleanText_(payload.localizacao, "a localização", 120);
    const area = requireArea_(data.areas, localizacaoInformada);
    const localizacao = area.nome;
    const poligonal = cleanText_(payload.poligonal, "a poligonal", 60);
    const dataVisita = cleanDate_(payload.data_visitoria, "a data da visitoria");
    const efetivo = Number(payload.efetivo);
    if (!Number.isInteger(efetivo) || efetivo < 1 || efetivo > 999) {
      throw apiError_("Informe o efetivo corretamente.", "invalid_input");
    }
    const existing = data.visitorias.find((row) => row.data_visitoria === dataVisita
      && normalizeArea_(row.localizacao) === normalizeArea_(localizacao)
      && normalizeText_(row.poligonal) === normalizeText_(poligonal));
    const now = new Date().toISOString();
    const visitoria = existing || { id: Utilities.getUuid(), criado_em: now };
    visitoria.localizacao = localizacao;
    visitoria.poligonal = poligonal;
    visitoria.efetivo = efetivo;
    visitoria.data_visitoria = dataVisita;
    visitoria.atualizado_em = now;
    if (!existing) data.visitorias.push(visitoria);
    dirty.visitorias = true;
    if (ensureSinglePolygon_(data, localizacao, poligonal, now)) dirty.poligonais = true;
    dirty.companies.add(companyForArea_(area));
    if (!deferWrite) flushChanges_(spreadsheet, data, dirty);
    return { ok: true, visitoria: visitoriaView_(visitoria) };
  }

  if (route === "/api/resumo" && method === "GET") {
    const { start, end } = dateRange_(params.inicio, params.fim);
    const finalizados = data.selos
      .filter((row) => row.status === "finalizado" && row.data_fim >= start && row.data_fim <= end)
      .sort((a, b) => b.data_fim.localeCompare(a.data_fim)
        || a.numero_selo.localeCompare(b.numero_selo, "pt-BR", { numeric: true }));
    const visitorias = data.visitorias.filter((row) => row.data_visitoria >= start && row.data_visitoria <= end);
    const construtoraSelecionada = String(params.construtora || "").trim();
    const finalizadosDetalhados = construtoraSelecionada
      ? finalizados.filter((row) => normalizeText_(companyForLocation_(data.areas, row.localizacao)) === normalizeText_(construtoraSelecionada))
      : finalizados;
    const localizacoes = new Set(finalizados.map((row) => normalizeArea_(row.localizacao)).filter(Boolean));
    const resumoGeral = summaryMetrics_(finalizados.length, visitorias);
    return {
      ok: true,
      resumo: {
        inicio: start,
        fim: end,
        ...resumoGeral,
        total_localizacoes: localizacoes.size,
      },
      resumo_construtoras: companySummaries_(data.areas, finalizados, visitorias),
      finalizados: finalizadosDetalhados.map((row) => ({
        numero_selo: row.numero_selo,
        construtora: companyForLocation_(data.areas, row.localizacao),
        localizacao: row.localizacao,
        poligonal: row.poligonal,
        data_inicio: row.data_inicio,
        data_fim: row.data_fim,
        duracao_dias: daysBetween_(row.data_inicio, row.data_fim),
      })),
    };
  }

  if (route === "/api/servicos-selos/buscar" && method === "GET") {
    return searchServicosSelos_(
      spreadsheet,
      data.selos,
      params.localizacao,
      params.poligonal,
      params.selo,
      params.apenasCruzados === "1" || params.apenasCruzados === "true",
    );
  }

  if (route === "/api/servicos-catalogo" && method === "GET") {
    return readServicosCatalogo_(spreadsheet);
  }

  if (route === "/api/servicos-selos" && method === "POST") {
    return createServicoSeloRow_(spreadsheet, payload, data.selos);
  }

  const servicoSeloMatch = String(route || "").match(/^\\/api\\/servicos-selos\\/(\\d+)$/);
  if (servicoSeloMatch && method === "PATCH") {
    const rowNumber = Number(servicoSeloMatch[1]);
    return updateServicoSeloRow_(spreadsheet, rowNumber, payload, data.selos);
  }

  throw apiError_("Operação não disponível.", "not_found");
}

function flushChanges_(spreadsheet, data, dirty) {
  if (dirty.selos) {
    const sheet = spreadsheet.getSheetByName("Selos");
    writeRows_(sheet, SELOS_HEADERS, data.selos);
    updateControlledProtectionRange_(sheet, data.selos.length, [2, 5, 6, 8]);
  }
  if (dirty.visitorias) {
    sortVisitorias_(data.visitorias);
    const sheet = spreadsheet.getSheetByName("Visitorias");
    writeRows_(sheet, VISITORIAS_HEADERS, data.visitorias);
    formatVisitoriasSheet_(sheet, data.visitorias.length);
    updateControlledProtectionRange_(sheet, data.visitorias.length, [4, 5]);
  }
  if (dirty.areas) {
    const sheet = spreadsheet.getSheetByName("Áreas");
    writeRows_(sheet, AREAS_HEADERS, data.areas);
    updateControlledProtectionRange_(sheet, data.areas.length, [3]);
  }
  if (dirty.poligonais) {
    const sheet = spreadsheet.getSheetByName("Poligonais");
    writeRows_(sheet, POLIGONAIS_HEADERS, data.poligonais);
    updateControlledProtectionRange_(sheet, data.poligonais.length, []);
  }

  if (dirty.fullMirror) {
    syncLocationSheets_(spreadsheet, data);
    syncCompanySheets_(spreadsheet, data);
    return;
  }

  if (dirty.locations.size > 0) {
    const existing = buildSheetMap_(spreadsheet);
    const assigned = new Set();
    for (const areaKey of dirty.locations) {
      if (!areaKey) continue;
      const area = data.areas.find((item) => normalizeArea_(item.nome) === areaKey);
      const fallbackSelo = !area
        ? data.selos.find((s) => normalizeArea_(s.localizacao) === areaKey)
        : null;
      const areaName = (area && area.nome) || (fallbackSelo && fallbackSelo.localizacao) || "";
      if (!areaName) continue;
      const sheet = locationViewSheet_(spreadsheet, areaName, existing, assigned);
      writeLocationView_(sheet, locationViewRows_(areaKey, data));
    }
  }

  if (dirty.companies.size > 0) {
    const existing = buildSheetMap_(spreadsheet);
    const assigned = new Set();
    for (const company of dirty.companies) {
      if (!company) continue;
      const sheet = companyViewSheet_(spreadsheet, company, existing, assigned);
      writeCompanyView_(sheet, companyViewRows_(company, data));
    }
  }
}

function updateControlledProtectionRange_(sheet, rowCount, editableColumns) {
  if (!sheet) return;
  const protection = ensureSheetProtection_(sheet);
  if (!protection) return;
  try {
    protection.setWarningOnly(false);
    const ranges = rowCount > 0
      ? editableColumns.map((column) => sheet.getRange(2, column, rowCount, 1))
      : [];
    protection.setUnprotectedRanges(ranges);
  } catch (_e) {}
}

function ensureSinglePolygon_(data, localizacao, poligonal, now) {
  const key = polygonKey_(localizacao, poligonal);
  if (!key) return false;
  const exists = data.poligonais.some((row) => polygonKey_(row.localizacao, row.poligonal) === key);
  if (exists) return false;
  data.poligonais.push({
    id: Utilities.getUuid(),
    localizacao,
    poligonal,
    qtd_selos_previstos: "",
    criado_em: now,
    atualizado_em: now,
  });
  return true;
}

function recentPairs_(data) {
  const merged = [
    ...data.selos.map((row) => ({ ...row, recent: row.atualizado_em || row.criado_em || "" })),
    ...data.visitorias.map((row) => ({ ...row, recent: row.atualizado_em || row.criado_em || row.data_visitoria })),
  ].sort((a, b) => String(b.recent).localeCompare(String(a.recent)));
  const seen = new Set();
  const pairs = [];
  for (const row of merged) {
    const key = \`\${normalizeArea_(row.localizacao)}\\u0000\${normalizeText_(row.poligonal)}\`;
    if (seen.has(key)) continue;
    seen.add(key);
    pairs.push({ localizacao: row.localizacao, poligonal: row.poligonal });
    if (pairs.length === 12) break;
  }
  return pairs;
}

function sortVisitorias_(list) {
  list.sort((a, b) => String(b.data_visitoria).localeCompare(String(a.data_visitoria))
    || String(a.localizacao).localeCompare(String(b.localizacao), "pt-BR", { sensitivity: "base" }));
}

function ensureSheets_(spreadsheet, tz) {
  ensureSealsSheet_(spreadsheet, tz);
  ensureVisitoriasSheet_(spreadsheet, tz);
  ensureAreasSheet_(spreadsheet);
  ensurePoligonaisSheet_(spreadsheet, tz);
  ensureServicosSelosSheet_(spreadsheet);
}

function findServicosSelosSheet_(spreadsheet) {
  const sheets = spreadsheet.getSheets();
  for (const sheet of sheets) {
    if (normalizeArea_(sheet.getName()) === "servicos selos") {
      return sheet;
    }
  }
  return null;
}

function ensureServicosSelosSheet_(spreadsheet) {
  let sheet = findServicosSelosSheet_(spreadsheet);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SERVICOS_SELOS_SHEET_NAME);
    sheet.getRange(1, 1, 1, SERVICOS_SELOS_DEFAULT_HEADERS.length).setValues([SERVICOS_SELOS_DEFAULT_HEADERS]);
    try { sheet.setFrozenRows(1); } catch (_e) {}
    sheet.setTabColor("#0f766e");
    return sheet;
  }
  try {
    if (sheet.getFrozenRows() < 1) {
      sheet.setFrozenRows(1);
    }
  } catch (_e) {}
  return sheet;
}

function ensureSealsSheet_(spreadsheet, tz) {
  let sheet = spreadsheet.getSheetByName("Selos");
  if (!sheet) return ensureSheet_(spreadsheet, "Selos", SELOS_HEADERS);

  const width = Math.max(SELOS_HEADERS.length, LEGACY_SELOS_HEADERS.length);
  const current = sheet.getRange(1, 1, 1, width).getValues()[0].map((v) => String(v).trim());
  const expectedPrefix = SELOS_HEADERS.every((header, index) => current[index] === header)
    && current.slice(SELOS_HEADERS.length).every((v) => !v);
  if (expectedPrefix) {
    sheet.setFrozenRows(1);
    return sheet;
  }

  const isLegacy = LEGACY_SELOS_HEADERS.every((header, index) => current[index] === header)
    && current.slice(LEGACY_SELOS_HEADERS.length).every((v) => !v);
  if (isLegacy) {
    const selos = readRows_(sheet, LEGACY_SELOS_HEADERS, tz);
    for (const selo of selos) selo.pendencia = "";
    writeRows_(sheet, SELOS_HEADERS, selos);
    sheet.setFrozenRows(1);
    return sheet;
  }

  return ensureSheet_(spreadsheet, "Selos", SELOS_HEADERS);
}

function ensureAreasSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName("Áreas");
  if (!sheet) return ensureSheet_(spreadsheet, "Áreas", AREAS_HEADERS);

  const width = Math.max(AREAS_HEADERS.length, LEGACY_AREAS_HEADERS.length, sheet.getLastColumn());
  const current = sheet.getRange(1, 1, 1, width).getValues()[0].map((v) => String(v).trim());
  if (current.every((v) => v === "")) return ensureSheet_(spreadsheet, "Áreas", AREAS_HEADERS);

  const expectedPrefix = AREAS_HEADERS.every((header, index) => current[index] === header);
  if (expectedPrefix && current.slice(AREAS_HEADERS.length).every((v) => !v)) {
    sheet.setFrozenRows(1);
    return sheet;
  }

  const headerIndex = new Map();
  current.forEach((header, index) => {
    if (header && !headerIndex.has(header)) headerIndex.set(header, index);
  });
  const knownHeaders = new Set([...AREAS_HEADERS, ...LEGACY_AREAS_HEADERS]);
  const unknownHeaders = current.filter((header) => header && !knownHeaders.has(header));
  if (unknownHeaders.length) {
    throw apiError_(\`A aba Áreas possui colunas desconhecidas: \${unknownHeaders.join(", ")}.\`, "invalid_setup", { colunas_desconhecidas: unknownHeaders });
  }
  if (!headerIndex.has("id") || !headerIndex.has("nome")) {
    return ensureSheet_(spreadsheet, "Áreas", AREAS_HEADERS);
  }

  const lastRow = sheet.getLastRow();
  const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, width).getValues() : [];
  const now = new Date().toISOString();
  const areas = [];
  for (const cells of values) {
    if (cells.every((v) => v === "")) continue;
    const valueFor = (header) => {
      const index = headerIndex.get(header);
      return index === undefined ? "" : cells[index];
    };
    const id = String(valueFor("id")).trim();
    const nome = String(valueFor("nome")).replace(/\\s+/g, " ").trim();
    if (!id || !nome) continue;
    areas.push({
      id,
      nome,
      construtora: String(valueFor("construtora")).trim() || DEFAULT_COMPANY,
      nome_normalizado: String(valueFor("nome_normalizado")).trim() || normalizeArea_(nome),
      criado_em: valueFor("criado_em") || now,
      atualizado_em: valueFor("atualizado_em") || valueFor("criado_em") || now,
    });
  }
  writeRows_(sheet, AREAS_HEADERS, areas);
  sheet.setFrozenRows(1);
  return sheet;
}

function ensureVisitoriasSheet_(spreadsheet, tz) {
  let sheet = spreadsheet.getSheetByName("Visitorias");
  if (!sheet) {
    sheet = ensureSheet_(spreadsheet, "Visitorias", VISITORIAS_HEADERS);
    return formatVisitoriasSheet_(sheet, 0);
  }
  const width = Math.max(VISITORIAS_HEADERS.length, LEGACY_VISITORIAS_HEADERS.length);
  const current = sheet.getRange(1, 1, 1, width).getValues()[0].map((v) => String(v).trim());
  const isLegacy = LEGACY_VISITORIAS_HEADERS.every((header, index) => current[index] === header)
    && current.slice(LEGACY_VISITORIAS_HEADERS.length).every((v) => !v);
  if (isLegacy) {
    const visitorias = readRows_(sheet, LEGACY_VISITORIAS_HEADERS, tz).map((row) => {
      const { selo, ...visitoria } = row;
      return visitoria;
    });
    writeRows_(sheet, VISITORIAS_HEADERS, visitorias);
    return formatVisitoriasSheet_(sheet, visitorias.length);
  }
  return ensureSheet_(spreadsheet, "Visitorias", VISITORIAS_HEADERS);
}

function ensurePoligonaisSheet_(spreadsheet, tz) {
  let sheet = spreadsheet.getSheetByName("Poligonais");
  if (!sheet) return ensureSheet_(spreadsheet, "Poligonais", POLIGONAIS_HEADERS);

  const lastRow = sheet.getLastRow();
  const width = Math.max(POLIGONAIS_HEADERS.length, LEGACY_POLIGONAIS_HEADERS.length, sheet.getLastColumn());
  const current = sheet.getRange(1, 1, 1, width).getValues()[0].map((v) => String(v).trim());
  if (current.every((v) => v === "")) return ensureSheet_(spreadsheet, "Poligonais", POLIGONAIS_HEADERS);

  const normCurrent = current.map((h) => normalizeArea_(h).replace(/\\s+/g, "_"));
  const expectedPrefix = POLIGONAIS_HEADERS.every(
    (header, index) => normCurrent[index] === normalizeArea_(header).replace(/\\s+/g, "_"),
  ) && normCurrent.slice(POLIGONAIS_HEADERS.length).every((v) => !v);
  if (expectedPrefix) {
    sheet.setFrozenRows(1);
    return sheet;
  }

  const isLegacy = LEGACY_POLIGONAIS_HEADERS.every(
    (header, index) => normCurrent[index] === normalizeArea_(header).replace(/\\s+/g, "_"),
  ) && normCurrent.slice(LEGACY_POLIGONAIS_HEADERS.length).every((v) => !v);
  if (isLegacy) {
    const polys = readRows_(sheet, LEGACY_POLIGONAIS_HEADERS, tz);
    for (const poly of polys) poly.qtd_selos_previstos = "";
    writeRows_(sheet, POLIGONAIS_HEADERS, polys);
    sheet.setFrozenRows(1);
    return sheet;
  }

  const headerIndex = new Map();
  normCurrent.forEach((h, idx) => {
    if (h && !headerIndex.has(h)) headerIndex.set(h, idx);
  });
  const locKeys = ["localizacao", "local", "area", "obra"];
  const polyKeys = ["poligonal", "poligonais", "quadra", "trecho"];
  const hasLocCol = locKeys.some((k) => headerIndex.has(k));
  const hasPolyCol = polyKeys.some((k) => headerIndex.has(k));

  if (hasLocCol && hasPolyCol) {
    const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, width).getValues() : [];
    const now = new Date().toISOString();
    const polys = [];
    for (const cells of values) {
      if (cells.every((v) => v === "")) continue;
      const getVal = (keys) => {
        for (const k of keys) {
          const idx = headerIndex.get(k);
          if (idx !== undefined) return cells[idx];
        }
        return "";
      };
      const loc = String(getVal(locKeys)).replace(/\\s+/g, " ").trim();
      const poly = String(getVal(polyKeys)).replace(/\\s+/g, " ").trim();
      if (!loc || !poly) continue;
      const id = String(getVal(["id"])).trim() || Utilities.getUuid();
      const prevRaw = getVal([
        "qtd_selos_previstos",
        "selos_previstos",
        "previstos",
        "qtd_previstos",
        "qtd_selos",
        "quantidade_prevista",
      ]);
      polys.push({
        id,
        localizacao: loc,
        poligonal: poly,
        qtd_selos_previstos: prevRaw === null || prevRaw === undefined ? "" : prevRaw,
        criado_em: getVal(["criado_em", "created_at"]) || now,
        atualizado_em: getVal(["atualizado_em", "updated_at", "criado_em", "created_at"]) || now,
      });
    }
    writeRows_(sheet, POLIGONAIS_HEADERS, polys);
    sheet.setFrozenRows(1);
    return sheet;
  }

  if (lastRow <= 1) {
    sheet.getRange(1, 1, 1, width).clearContent();
    sheet.getRange(1, 1, 1, POLIGONAIS_HEADERS.length).setValues([POLIGONAIS_HEADERS]);
    sheet.setFrozenRows(1);
    return sheet;
  }

  return ensureSheet_(spreadsheet, "Poligonais", POLIGONAIS_HEADERS);
}

function formatVisitoriasSheet_(sheet, rowCount) {
  sheet.setFrozenRows(1);
  sheet.setTabColor("#b45309");
  if (rowCount > 0) sheet.getRange(2, 5, rowCount, 1).setNumberFormat("dd/mm/yyyy");
  const filter = sheet.getFilter();
  if (filter) filter.remove();
  sheet.getRange(1, 1, rowCount + 1, VISITORIAS_HEADERS.length).createFilter();
  return sheet;
}

function ensureSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    const current = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    if (current.every((v) => v === "")) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else if (headers.some((header, index) => String(current[index]).trim() !== header)) {
      throw apiError_(\`A aba \${name} tem cabeçalhos incompatíveis.\`, "invalid_setup");
    }
  }
  sheet.setFrozenRows(1);
  return sheet;
}

function readRows_(sheet, headers, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const rows = [];
  for (const cells of values) {
    if (cells.every((v) => v === "")) continue;
    const row = {};
    headers.forEach((header, index) => {
      row[header] = cells[index];
    });
    if (!row.id) continue;
    if ("numero_selo" in row) row.numero_selo = String(row.numero_selo ?? "").replace(/\\s+/g, " ").trim();
    if ("localizacao" in row) row.localizacao = String(row.localizacao ?? "").replace(/\\s+/g, " ").trim();
    if ("poligonal" in row) row.poligonal = String(row.poligonal ?? "").replace(/\\s+/g, " ").trim();
    if ("nome" in row) row.nome = String(row.nome ?? "").replace(/\\s+/g, " ").trim();
    if ("construtora" in row) row.construtora = String(row.construtora ?? "").replace(/\\s+/g, " ").trim();
    if ("data_inicio" in row) row.data_inicio = isoDate_(row.data_inicio, tz);
    if ("data_fim" in row) row.data_fim = isoDate_(row.data_fim, tz) || null;
    if ("data_visitoria" in row) row.data_visitoria = isoDate_(row.data_visitoria, tz);
    if ("status" in row && "data_fim" in row) {
      row.status = row.data_fim ? "finalizado" : "em_andamento";
    }
    if ("efetivo" in row) {
      const n = Number(row.efetivo);
      row.efetivo = Number.isFinite(n) && n > 0 ? Math.round(n) : 0;
    }
    if ("qtd_selos_previstos" in row) {
      const rawPrev = String(row.qtd_selos_previstos ?? "").trim();
      if (rawPrev === "") {
        row.qtd_selos_previstos = "";
      } else {
        const qp = Number(rawPrev);
        row.qtd_selos_previstos = Number.isFinite(qp) && qp >= 0 ? Math.round(qp) : "";
      }
    }
    if ("pendencia" in row) row.pendencia = String(row.pendencia || "").replace(/\\s+/g, " ").trim();
    if ("preco_unitario" in row) {
      const p = Number(String(row.preco_unitario || 0).replace(",", "."));
      row.preco_unitario = Number.isFinite(p) && p >= 0 ? Math.round(p * 100) / 100 : 0;
    }
    if ("ocorrencias" in row) {
      const o = Number(row.ocorrencias);
      row.ocorrencias = Number.isFinite(o) && o >= 0 ? Math.round(o) : 0;
    }
    if ("laudos_total" in row) {
      const l = Number(row.laudos_total);
      row.laudos_total = Number.isFinite(l) && l >= 0 ? Math.round(l) : 0;
    }
    if ("divergencia_preco" in row) {
      const dv = String(row.divergencia_preco || "").trim().toLowerCase();
      row.divergencia_preco = row.divergencia_preco === true || dv === "sim" || dv === "true" ? "Sim" : "Não";
    }
    rows.push(row);
  }
  return rows;
}

function writeRows_(sheet, headers, rows) {
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (!rows.length) return;
  const values = rows.map((row) => headers.map((header) => {
    const value = row[header];
    return value === null || value === undefined ? "" : value;
  }));
  sheet.getRange(2, 1, values.length, headers.length).setValues(values);
}

function configureSheetProtections_(spreadsheet, data) {
  configureControlledSheet_(spreadsheet.getSheetByName("Selos"), SELOS_HEADERS.length, data.selos.length, [2, 5, 6, 8], "B, E, F e H");
  configureControlledSheet_(spreadsheet.getSheetByName("Visitorias"), VISITORIAS_HEADERS.length, data.visitorias.length, [4, 5], "D e E");
  configureControlledSheet_(spreadsheet.getSheetByName("Áreas"), AREAS_HEADERS.length, data.areas.length, [3], "C");
  configureControlledSheet_(spreadsheet.getSheetByName("Poligonais"), POLIGONAIS_HEADERS.length, data.poligonais.length, [], "nenhuma");

  for (const sheet of spreadsheet.getSheets()) {
    if (sheet.getName().startsWith(COMPANY_SHEET_PREFIX) && isCompanyViewSheet_(sheet)) {
      protectCompanySheet_(sheet);
    } else if (sheet.getName().startsWith(LOCATION_SHEET_PREFIX)) {
      protectReadOnlySheet_(sheet);
    }
  }
}

function configureControlledSheet_(sheet, headerCount, rowCount, editableColumns, editableLabel) {
  if (!sheet) return;
  const protection = ensureSheetProtection_(sheet);
  if (protection) {
    try {
      const ranges = rowCount > 0 ? editableColumns.map((column) => sheet.getRange(2, column, rowCount, 1)) : [];
      protection.setWarningOnly(false);
      protection.setUnprotectedRanges(ranges);
    } catch (_e) {}
  }

  const editable = new Set(editableColumns);
  for (let column = 1; column <= headerCount; column += 1) {
    const cell = sheet.getRange(1, column);
    const allowed = editable.has(column);
    cell.setBackground(allowed ? "#dcfce7" : "#e5e7eb");
    cell.setFontColor(allowed ? "#166534" : "#374151");
    cell.setFontWeight("bold");
    cell.setNote(allowed
      ? \`Edição manual permitida somente nas linhas já cadastradas. Colunas liberadas nesta aba: \${editableLabel}.\`
      : "Célula bloqueada pelo Checklist de Obras. Use o aplicativo para alterar este campo.");
  }
}

function protectReadOnlySheet_(sheet) {
  const protection = ensureSheetProtection_(sheet);
  if (protection) {
    try {
      protection.setWarningOnly(false);
      protection.setUnprotectedRanges([]);
    } catch (_e) {}
  }
  sheet.getRange(1, 1, 1, LOCATION_VIEW_HEADERS.length)
    .setBackground("#e5e7eb")
    .setFontColor("#374151")
    .setFontWeight("bold");
}

function protectCompanySheet_(sheet) {
  const protection = ensureSheetProtection_(sheet);
  if (protection) {
    try {
      protection.setWarningOnly(false);
      protection.setUnprotectedRanges([]);
    } catch (_e) {}
  }
}

function ensureSheetProtection_(sheet) {
  if (!sheet) return null;
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  const existing = protections.find((p) => p.getDescription() === PROTECTION_DESCRIPTION);
  if (existing) {
    try {
      existing.removeEditors(existing.getEditors());
      if (existing.canDomainEdit()) existing.setDomainEdit(false);
    } catch (_e) {}
    return existing;
  }
  for (const p of protections) {
    if (p.canEdit()) {
      try {
        p.setDescription(PROTECTION_DESCRIPTION);
        p.removeEditors(p.getEditors());
        if (p.canDomainEdit()) p.setDomainEdit(false);
        return p;
      } catch (_e) {}
    }
  }
  if (protections.length) {
    return null;
  }
  try {
    const created = sheet.protect().setDescription(PROTECTION_DESCRIPTION);
    created.removeEditors(created.getEditors());
    if (created.canDomainEdit()) created.setDomainEdit(false);
    return created;
  } catch (_e) {
    return null;
  }
}

function buildSheetMap_(spreadsheet) {
  return new Map(spreadsheet.getSheets().map((sheet) => [sheet.getName(), sheet]));
}

function ensureAreaExists_(data, nomeInformado, construtora, now, dirty) {
  const areaKey = normalizeArea_(nomeInformado);
  let area = data.areas.find((item) => normalizeArea_(item.nome) === areaKey);
  if (!area) {
    area = {
      id: Utilities.getUuid(),
      nome: nomeInformado,
      construtora: String(construtora || "").trim() || DEFAULT_COMPANY,
      nome_normalizado: areaKey,
      criado_em: now,
      atualizado_em: now,
    };
    data.areas.push(area);
    if (dirty) dirty.areas = true;
  }
  return area;
}

function syncLocationSheets_(spreadsheet, data) {
  const areaNamesByKey = new Map();
  for (const area of data.areas) {
    const k = normalizeArea_(area.nome);
    if (k && !areaNamesByKey.has(k)) areaNamesByKey.set(k, area.nome);
  }
  for (const selo of data.selos) {
    const k = normalizeArea_(selo.localizacao);
    if (k && !areaNamesByKey.has(k)) areaNamesByKey.set(k, selo.localizacao);
  }

  const orderedEntries = Array.from(areaNamesByKey.entries())
    .sort((a, b) => a[1].localeCompare(b[1], "pt-BR", { sensitivity: "base" }));
  const existing = buildSheetMap_(spreadsheet);
  const assigned = new Set();
  let syncedTabs = 0;
  let createdTabs = 0;
  let deletedTabs = 0;

  for (const [areaKey, areaName] of orderedEntries) {
    const existedBefore = Boolean(findMatchingLocationSheet_(areaName, existing, assigned));
    const sheet = locationViewSheet_(spreadsheet, areaName, existing, assigned);
    if (!existedBefore) createdTabs += 1;
    writeLocationView_(sheet, locationViewRows_(areaKey, data));
    syncedTabs += 1;
  }
  for (const sheet of spreadsheet.getSheets()) {
    if (!sheet.getName().startsWith(LOCATION_SHEET_PREFIX) || assigned.has(sheet.getName())) continue;
    if (isLocationViewSheet_(sheet)) {
      try {
        spreadsheet.deleteSheet(sheet);
        deletedTabs += 1;
      } catch (_e) {}
    }
  }
  return { syncedTabs, createdTabs, deletedTabs };
}

function findMatchingLocationSheet_(areaName, existing, assigned) {
  const base = locationSheetBase_(areaName);
  const direct = existing.get(base);
  if (direct && !assigned.has(base) && isLocationViewSheet_(direct)) {
    return direct;
  }
  const targetNorm = normalizeArea_(areaName);
  if (!targetNorm) return null;
  for (const [name, sheet] of existing.entries()) {
    if (!name.startsWith(LOCATION_SHEET_PREFIX) || assigned.has(name)) continue;
    if (!isLocationViewSheet_(sheet)) continue;
    const suffixNorm = normalizeArea_(name.slice(LOCATION_SHEET_PREFIX.length));
    if (!suffixNorm) continue;
    if (suffixNorm === targetNorm) return sheet;
    if (name.length >= 90 && targetNorm.startsWith(suffixNorm)) return sheet;
  }
  return null;
}

function locationViewSheet_(spreadsheet, areaName, existing, assigned) {
  const base = locationSheetBase_(areaName);
  const matched = findMatchingLocationSheet_(areaName, existing, assigned);
  if (matched) {
    let finalName = matched.getName();
    if (finalName !== base && !existing.has(base)) {
      try {
        matched.setName(base);
        existing.delete(finalName);
        existing.set(base, matched);
        finalName = base;
      } catch (_e) {}
    }
    assigned.add(finalName);
    return matched;
  }

  let name = base;
  let sheet = existing.get(name);
  if (sheet && (assigned.has(name) || !isLocationViewSheet_(sheet))) {
    let index = 2;
    do {
      const suffix = \` (\${index})\`;
      name = \`\${base.slice(0, 100 - suffix.length)}\${suffix}\`;
      sheet = existing.get(name);
      index += 1;
    } while (sheet && (assigned.has(name) || !isLocationViewSheet_(sheet)));
  }
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    existing.set(name, sheet);
  }
  assigned.add(name);
  return sheet;
}

function locationSheetBase_(areaName) {
  const clean = String(areaName || "").replace(/[\\\\/?*\\[\\]:]/g, " ").replace(/\\s+/g, " ").trim();
  return \`\${LOCATION_SHEET_PREFIX}\${clean || "Sem localização"}\`.slice(0, 100);
}

function isLocationViewSheet_(sheet) {
  const width = Math.max(LOCATION_VIEW_HEADERS.length, LEGACY_LOCATION_VIEW_HEADERS.length);
  const current = sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map((v) => String(v || "").trim());
  if (current.every((v) => v === "")) return true;
  const note = String(sheet.getRange(1, 1).getNote() || "");
  if (note.includes("Espelho automático")) return true;

  const normCurrent = current.map((v) => normalizeArea_(v));
  const normExpected = [LOCATION_VIEW_HEADERS, LEGACY_LOCATION_VIEW_HEADERS].map((headers) =>
    headers.map((h) => normalizeArea_(h)),
  );
  return normExpected.some((headers) =>
    headers.every((header, index) => normCurrent[index] === header)
    && normCurrent.slice(headers.length).every((v) => !v));
}

function locationViewRows_(areaKey, data) {
  const rows = [];
  for (const row of data.selos) {
    if (normalizeArea_(row.localizacao) !== areaKey) continue;
    const reference = row.data_fim || row.data_inicio;
    rows.push({
      month: reference,
      date: reference,
      seal: row.numero_selo,
      polygon: String(row.poligonal || ""),
      status: row.status === "finalizado" ? "Finalizado" : "Em andamento",
      start: row.data_inicio,
      end: row.data_fim || "",
    });
  }
  return rows.sort((a, b) => String(b.month).localeCompare(String(a.month))
    || String(b.date).localeCompare(String(a.date))
    || String(a.seal).localeCompare(String(b.seal), "pt-BR", { numeric: true }));
}

function writeLocationView_(sheet, rows, skipProtection) {
  const filter = sheet.getFilter();
  if (filter) filter.remove();
  sheet.clear();
  if (!skipProtection) {
    protectReadOnlySheet_(sheet);
  }
  const values = rows.map((row) => [
    locationMonth_(row.month),
    locationDate_(row.date),
    row.seal,
    row.polygon,
    row.status,
    locationDate_(row.start),
    locationDate_(row.end),
  ]);
  sheet.getRange(1, 1, 1, LOCATION_VIEW_HEADERS.length).setValues([LOCATION_VIEW_HEADERS]);
  if (skipProtection) {
    sheet.getRange(1, 1, 1, LOCATION_VIEW_HEADERS.length)
      .setBackground("#e5e7eb")
      .setFontColor("#374151")
      .setFontWeight("bold");
  }
  if (values.length) {
    sheet.getRange(2, 1, values.length, LOCATION_VIEW_HEADERS.length).setValues(values);
    sheet.getRange(2, 1, values.length, 1).setNumberFormat("mmm/yyyy");
    sheet.getRange(2, 2, values.length, 1).setNumberFormat("dd/mm/yyyy");
    sheet.getRange(2, 6, values.length, 2).setNumberFormat("dd/mm/yyyy");
  }
  sheet.setFrozenRows(1);
  sheet.setTabColor("#176b4d");
  sheet.getRange(1, 1).setNote("Espelho automático somente de selos. Visitorias ficam na aba Visitorias.");
  sheet.getRange(1, 1, values.length + 1, LOCATION_VIEW_HEADERS.length).createFilter();
}

function syncCompanySheets_(spreadsheet, data) {
  const companies = Array.from(new Set(data.areas.map(companyForArea_)))
    .sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base" }));
  const existing = buildSheetMap_(spreadsheet);
  const assigned = new Set();
  let syncedTabs = 0;
  for (const company of companies) {
    const sheet = companyViewSheet_(spreadsheet, company, existing, assigned);
    writeCompanyView_(sheet, companyViewRows_(company, data));
    syncedTabs += 1;
  }
  for (const sheet of spreadsheet.getSheets()) {
    if (!sheet.getName().startsWith(COMPANY_SHEET_PREFIX) || assigned.has(sheet.getName())) continue;
    if (isCompanyViewSheet_(sheet)) {
      try { spreadsheet.deleteSheet(sheet); } catch (_e) {}
    }
  }
  return { syncedTabs };
}

function companyViewSheet_(spreadsheet, company, existing, assigned) {
  const base = companySheetBase_(company);
  let name = base;
  let sheet = existing.get(name);
  if (sheet && (assigned.has(name) || !isCompanyViewSheet_(sheet))) {
    let index = 2;
    do {
      const suffix = \` (\${index})\`;
      name = \`\${base.slice(0, 100 - suffix.length)}\${suffix}\`;
      sheet = existing.get(name);
      index += 1;
    } while (sheet && (assigned.has(name) || !isCompanyViewSheet_(sheet)));
  }
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    existing.set(name, sheet);
  }
  assigned.add(name);
  return sheet;
}

function companySheetBase_(company) {
  const clean = String(company || "").replace(/[\\\\/?*\\[\\]:]/g, " ").replace(/\\s+/g, " ").trim();
  return \`\${COMPANY_SHEET_PREFIX}\${clean || DEFAULT_COMPANY}\`.slice(0, 100);
}

function isCompanyViewSheet_(sheet) {
  const current = sheet.getRange(1, 1, 1, 2).getValues()[0].map(String);
  return current[0] === COMPANY_VIEW_TITLE && Boolean(current[1].trim());
}

function companyViewRows_(company, data) {
  const companyKey = normalizeText_(company);
  const areas = data.areas
    .filter((area) => normalizeText_(companyForArea_(area)) === companyKey)
    .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }));
  const seals = data.selos.filter((row) => normalizeText_(companyForLocation_(data.areas, row.localizacao)) === companyKey);
  const visitorias = data.visitorias.filter((row) => normalizeText_(companyForLocation_(data.areas, row.localizacao)) === companyKey);
  const metrics = summaryMetrics_(seals.filter((row) => row.status === "finalizado").length, visitorias);

  const summary = [
    ["Localizações cadastradas", areas.length],
    ["Selos cadastrados", seals.length],
    ["Selos finalizados", metrics.finalizados],
    ["Selos em andamento", seals.length - metrics.finalizados],
    ["Selos com pendência", seals.filter((row) => String(row.pendencia || "").trim()).length],
    ["Visitorias", metrics.visitorias],
    ["Soma de efetivo", metrics.soma_efetivo],
    ["Média de efetivo", metrics.media_efetivo ?? ""],
    ["Produtividade (finalizados ÷ soma de efetivo)", metrics.produtividade ?? ""],
  ];

  const locations = areas.map((area) => {
    const areaKey = normalizeArea_(area.nome);
    const areaSeals = seals.filter((row) => normalizeArea_(row.localizacao) === areaKey);
    const areaVisitorias = visitorias.filter((row) => normalizeArea_(row.localizacao) === areaKey);
    const areaMetrics = summaryMetrics_(areaSeals.filter((row) => row.status === "finalizado").length, areaVisitorias);
    const polygons = new Set(data.poligonais
      .filter((row) => normalizeArea_(row.localizacao) === areaKey)
      .map((row) => normalizeText_(row.poligonal))
      .filter(Boolean));
    return [
      area.nome,
      polygons.size,
      areaSeals.length,
      areaMetrics.finalizados,
      areaSeals.length - areaMetrics.finalizados,
      areaSeals.filter((row) => String(row.pendencia || "").trim()).length,
      areaMetrics.visitorias,
      areaMetrics.soma_efetivo,
      areaMetrics.media_efetivo ?? "",
      areaMetrics.produtividade ?? "",
    ];
  });

  const sealRows = seals.map((row) => {
    const reference = row.data_fim || row.data_inicio;
    return [
      reference,
      company,
      row.localizacao,
      String(row.poligonal || ""),
      row.numero_selo,
      row.status === "finalizado" ? "Finalizado" : "Em andamento",
      row.data_inicio,
      row.data_fim || "",
      String(row.pendencia || ""),
    ];
  }).sort((a, b) => String(b[0]).localeCompare(String(a[0]))
    || String(a[4]).localeCompare(String(b[4]), "pt-BR", { numeric: true }));

  return { company, summary, locations, seals: sealRows };
}

function writeCompanyView_(sheet, model) {
  const filter = sheet.getFilter();
  if (filter) filter.remove();
  sheet.clear();
  protectCompanySheet_(sheet);

  const summaryHeaderRow = 4;
  const summaryStartRow = 5;
  const locationTitleRow = summaryStartRow + model.summary.length + 1;
  const locationHeaderRow = locationTitleRow + 1;
  const locationStartRow = locationHeaderRow + 1;
  const sealTitleRow = locationStartRow + model.locations.length + 1;
  const sealHeaderRow = sealTitleRow + 1;
  const sealStartRow = sealHeaderRow + 1;
  const lastRow = sealHeaderRow + model.seals.length;
  const width = Math.max(COMPANY_LOCATION_HEADERS.length, COMPANY_SEAL_HEADERS.length, 2);
  const values = Array.from({ length: lastRow }, () => Array(width).fill(""));

  values[0][0] = COMPANY_VIEW_TITLE;
  values[0][1] = model.company;
  values[2][0] = "Resumo geral - todo o histórico";
  values[summaryHeaderRow - 1].splice(0, COMPANY_SUMMARY_HEADERS.length, ...COMPANY_SUMMARY_HEADERS);
  model.summary.forEach((row, index) => {
    values[summaryStartRow - 1 + index].splice(0, row.length, ...row);
  });
  values[locationTitleRow - 1][0] = "Desempenho por localização";
  values[locationHeaderRow - 1].splice(0, COMPANY_LOCATION_HEADERS.length, ...COMPANY_LOCATION_HEADERS);
  model.locations.forEach((row, index) => {
    values[locationStartRow - 1 + index].splice(0, row.length, ...row);
  });
  values[sealTitleRow - 1][0] = "Base de selos";
  values[sealHeaderRow - 1].splice(0, COMPANY_SEAL_HEADERS.length, ...COMPANY_SEAL_HEADERS);
  model.seals.forEach((row, index) => {
    values[sealStartRow - 1 + index].splice(0, COMPANY_SEAL_HEADERS.length, ...row.map((value, column) => {
      if (column === 0 && value) return locationMonth_(value);
      if ((column === 6 || column === 7) && value) return locationDate_(value);
      return value;
    }));
  });

  sheet.getRange(1, 1, lastRow, width).setValues(values);
  sheet.getRange(1, 1, 1, width).setBackground("#1e3a8a").setFontColor("#ffffff").setFontWeight("bold");
  sheet.getRange(3, 1).setFontColor("#1e3a8a").setFontWeight("bold");
  sheet.getRange(summaryHeaderRow, 1, 1, COMPANY_SUMMARY_HEADERS.length).setBackground("#dbeafe").setFontColor("#1e3a8a").setFontWeight("bold");
  sheet.getRange(locationTitleRow, 1).setFontColor("#1e3a8a").setFontWeight("bold");
  sheet.getRange(locationHeaderRow, 1, 1, COMPANY_LOCATION_HEADERS.length).setBackground("#dbeafe").setFontColor("#1e3a8a").setFontWeight("bold");
  sheet.getRange(sealTitleRow, 1).setFontColor("#1e3a8a").setFontWeight("bold");
  sheet.getRange(sealHeaderRow, 1, 1, COMPANY_SEAL_HEADERS.length).setBackground("#dbeafe").setFontColor("#1e3a8a").setFontWeight("bold");

  sheet.getRange(summaryStartRow, 2, 7, 1).setNumberFormat("#,##0");
  sheet.getRange(summaryStartRow + 7, 2).setNumberFormat("0.00");
  sheet.getRange(summaryStartRow + 8, 2).setNumberFormat("0.0000");
  if (model.locations.length) {
    sheet.getRange(locationStartRow, 2, model.locations.length, 6).setNumberFormat("#,##0");
    sheet.getRange(locationStartRow, 8, model.locations.length, 1).setNumberFormat("#,##0");
    sheet.getRange(locationStartRow, 9, model.locations.length, 1).setNumberFormat("0.00");
    sheet.getRange(locationStartRow, 10, model.locations.length, 1).setNumberFormat("0.0000");
  }
  if (model.seals.length) {
    sheet.getRange(sealStartRow, 1, model.seals.length, 1).setNumberFormat("mmm/yyyy");
    sheet.getRange(sealStartRow, 7, model.seals.length, 2).setNumberFormat("dd/mm/yyyy");
  }
  sheet.setFrozenRows(1);
  sheet.setTabColor("#1d4ed8");
  sheet.getRange(1, 1).setNote("Aba automática e bloqueada. Visitorias permanecem na aba Visitorias.");
  sheet.getRange(sealHeaderRow, 1, model.seals.length + 1, COMPANY_SEAL_HEADERS.length).createFilter();
}

function locationMonth_(value) {
  if (!/^\\d{4}-\\d{2}-\\d{2}$/.test(value || "")) return "";
  return new Date(Number(value.slice(0, 4)), Number(value.slice(5, 7)) - 1, 1, 12);
}

function locationDate_(value) {
  if (!/^\\d{4}-\\d{2}-\\d{2}$/.test(value || "")) return "";
  return new Date(Number(value.slice(0, 4)), Number(value.slice(5, 7)) - 1, Number(value.slice(8, 10)), 12);
}

function normalizeText_(value) {
  return String(value || "").replace(/\\s+/g, " ").trim().toLowerCase();
}

function normalizeArea_(value) {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\\u0300-\\u036f]/g, "")
    .replace(/[^\\p{L}\\p{N}\\s]/gu, " ")
    .replace(/\\s+/g, " ")
    .trim()
    .toLowerCase();
}

function areaView_(row) {
  return { id: row.id, nome: row.nome, construtora: companyForArea_(row) };
}

function companyForArea_(area) {
  return String((area && area.construtora) || "").trim() || DEFAULT_COMPANY;
}

function companyForLocation_(areas, localizacao) {
  const areaKey = normalizeArea_(localizacao);
  const area = areas.find((item) => normalizeArea_(item.nome) === areaKey);
  return companyForArea_(area);
}

function summaryMetrics_(finalizados, visitorias) {
  const somaEfetivo = visitorias.reduce((total, row) => total + Number(row.efetivo || 0), 0);
  return {
    finalizados,
    visitorias: visitorias.length,
    media_efetivo: visitorias.length ? somaEfetivo / visitorias.length : null,
    soma_efetivo: somaEfetivo,
    produtividade: somaEfetivo ? finalizados / somaEfetivo : null,
  };
}

function companySummaries_(areas, finalizados, visitorias) {
  const groups = new Map();
  const groupFor = (construtora) => {
    if (!groups.has(construtora)) {
      groups.set(construtora, { construtora, seals: 0, visitorias: 0, somaEfetivo: 0, localizacoes: new Set() });
    }
    return groups.get(construtora);
  };
  for (const row of finalizados) {
    const construtora = companyForLocation_(areas, row.localizacao);
    const group = groupFor(construtora);
    group.seals += 1;
    group.localizacoes.add(normalizeArea_(row.localizacao));
  }
  for (const row of visitorias) {
    const construtora = companyForLocation_(areas, row.localizacao);
    const group = groupFor(construtora);
    group.visitorias += 1;
    group.somaEfetivo += Number(row.efetivo || 0);
    group.localizacoes.add(normalizeArea_(row.localizacao));
  }
  return Array.from(groups.values())
    .sort((a, b) => a.construtora.localeCompare(b.construtora, "pt-BR", { sensitivity: "base" }))
    .map((group) => ({
      construtora: group.construtora,
      finalizados: group.seals,
      visitorias: group.visitorias,
      media_efetivo: group.visitorias ? group.somaEfetivo / group.visitorias : null,
      soma_efetivo: group.somaEfetivo,
      produtividade: group.somaEfetivo ? group.seals / group.somaEfetivo : null,
      total_localizacoes: group.localizacoes.size,
    }));
}

function requireArea_(areas, value) {
  const areaKey = normalizeArea_(value);
  const area = areas.find((item) => normalizeArea_(item.nome) === areaKey);
  if (area) return area;
  throw apiError_("Selecione uma localização cadastrada na lista de áreas.", "area_nao_encontrada", {
    semelhantes: findSimilarAreas_(areas, areaKey).map(areaView_),
  });
}

function findSimilarAreas_(areas, areaKey) {
  return areas
    .filter((area) => isSimilarArea_(normalizeArea_(area.nome), areaKey))
    .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }))
    .slice(0, 5);
}

function isSimilarArea_(left, right) {
  if (!left || !right || left === right) return false;
  const leftTokens = left.split(" ");
  const rightTokens = right.split(" ");
  if (leftTokens.length !== rightTokens.length) return false;
  let differences = 0;
  for (let index = 0; index < leftTokens.length; index += 1) {
    const a = leftTokens[index];
    const b = rightTokens[index];
    if (a === b) continue;
    if (/^\\d+$/.test(a) || /^\\d+$/.test(b)) return false;
    if (Math.max(a.length, b.length) < 5 || levenshtein_(a, b) > 1) return false;
    differences += 1;
  }
  return differences > 0;
}

function levenshtein_(left, right) {
  const previous = Array.from({ length: right.length + 1 }, (_, index) => index);
  for (let i = 1; i <= left.length; i += 1) {
    const current = [i];
    for (let j = 1; j <= right.length; j += 1) {
      current[j] = Math.min(current[j - 1] + 1, previous[j] + 1, previous[j - 1] + (left[i - 1] === right[i - 1] ? 0 : 1));
    }
    previous.splice(0, previous.length, ...current);
  }
  return previous[right.length];
}

function ensureAreasFromRecords_(spreadsheet, data) {
  const seen = new Set(data.areas.map((area) => normalizeArea_(area.nome)));
  const now = new Date().toISOString();
  const missing = [];
  let changed = false;
  for (const area of data.areas) {
    if (!String(area.construtora || "").trim()) {
      area.construtora = DEFAULT_COMPANY;
      area.atualizado_em = now;
      changed = true;
    }
  }
  for (const row of [...data.selos, ...data.visitorias, ...data.poligonais]) {
    const nome = String(row.localizacao || "").replace(/\\s+/g, " ").trim();
    const areaKey = normalizeArea_(nome);
    if (!nome || !areaKey || seen.has(areaKey)) continue;
    seen.add(areaKey);
    missing.push({ id: Utilities.getUuid(), nome, construtora: DEFAULT_COMPANY, nome_normalizado: areaKey, criado_em: now, atualizado_em: now });
  }
  if (missing.length) {
    data.areas.push(...missing);
    changed = true;
  }
  if (changed) writeRows_(spreadsheet.getSheetByName("Áreas"), AREAS_HEADERS, data.areas);
}

function ensurePolygonsFromRecords_(spreadsheet, data) {
  const seen = new Set(data.poligonais.map((row) => polygonKey_(row.localizacao, row.poligonal)));
  const now = new Date().toISOString();
  const missing = [];
  for (const row of [...data.selos, ...data.visitorias]) {
    const localizacao = String(row.localizacao || "").replace(/\\s+/g, " ").trim();
    const poligonal = String(row.poligonal || "").replace(/\\s+/g, " ").trim();
    const key = polygonKey_(localizacao, poligonal);
    if (!key || seen.has(key)) continue;
    seen.add(key);
    missing.push({ id: Utilities.getUuid(), localizacao, poligonal, qtd_selos_previstos: "", criado_em: row.criado_em || now, atualizado_em: row.atualizado_em || row.criado_em || now });
  }
  if (missing.length) {
    data.poligonais.push(...missing);
    writeRows_(spreadsheet.getSheetByName("Poligonais"), POLIGONAIS_HEADERS, data.poligonais);
  }
}

function polygonKey_(localizacao, poligonal) {
  const areaKey = normalizeArea_(localizacao);
  const polygon = normalizeText_(poligonal);
  return areaKey && polygon ? \`\${areaKey}\\u0000\${polygon}\` : "";
}

function normalizeSeal_(value) {
  return String(value || "").toLowerCase()
    .replace(/[^\\p{L}\\p{N}]/gu, "")
    .replace(/\\d+/g, (digits) => digits.replace(/^0+(?=\\d)/, ""));
}

function cleanText_(value, label, limit) {
  if (typeof value !== "string") throw apiError_(\`Informe \${label}.\`, "invalid_input");
  const text = value.replace(/\\s+/g, " ").trim();
  if (!text || text.length > limit) throw apiError_(\`Informe \${label} corretamente.\`, "invalid_input");
  return text;
}

function cleanPendencia_(value) {
  if (value !== null && value !== undefined && typeof value !== "string") {
    throw apiError_("Informe a pendência corretamente.", "invalid_input");
  }
  const text = String(value || "").replace(/\\s+/g, " ").trim();
  if (text.length > 500) throw apiError_("A pendência deve ter no máximo 500 caracteres.", "invalid_input");
  return text;
}

function cleanDate_(value, label) {
  if (typeof value !== "string" || !/^\\d{4}-\\d{2}-\\d{2}$/.test(value)) {
    throw apiError_(\`Informe \${label} válida.\`, "invalid_input");
  }
  const parsed = new Date(\`\${value}T00:00:00Z\`);
  if (Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== value || value < "2016-01-01" || value > "2036-12-31") {
    throw apiError_(\`\${label} fora do período permitido.\`, "invalid_input");
  }
  return value;
}

function dateRange_(startValue, endValue) {
  const start = cleanDate_(startValue, "a data de início");
  const end = cleanDate_(endValue, "a data de fim");
  if (end < start) throw apiError_("A data de fim não pode ser anterior à data de início.", "invalid_date_range");
  return { start, end };
}

function isoDate_(value, tz) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, tz || Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(value || "").trim();
}

function sealView_(row) {
  return {
    id: String(row.id || ""),
    numero_selo: String(row.numero_selo ?? "").replace(/\\s+/g, " ").trim(),
    localizacao: String(row.localizacao ?? "").replace(/\\s+/g, " ").trim(),
    poligonal: String(row.poligonal ?? "").replace(/\\s+/g, " ").trim(),
    data_inicio: row.data_inicio,
    data_fim: row.data_fim,
    status: row.status,
    pendencia: String(row.pendencia || "").replace(/\\s+/g, " ").trim(),
  };
}

function visitoriaView_(row) {
  return {
    id: row.id,
    localizacao: row.localizacao,
    poligonal: row.poligonal,
    efetivo: row.efetivo,
    data_visitoria: row.data_visitoria,
  };
}

function columnLetter_(colIndexZeroBased) {
  let index = colIndexZeroBased + 1;
  let letter = "";
  while (index > 0) {
    const rem = (index - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    index = Math.floor((index - 1) / 26);
  }
  return letter;
}

function normalizeCompact_(value) {
  return normalizeArea_(value).replace(/\\s+/g, "");
}

function hasTokenMatch_(haystackNorm, needleNorm) {
  if (!needleNorm) return true;
  if (!haystackNorm) return false;
  const escaped = needleNorm.replace(/[.*+?^\${}()|[\\]\\\\]/g, "\\\\$&");
  const re = new RegExp(\`(?:^|\\\\s)\${escaped}(?:$|\\\\s)\`);
  if (re.test(haystackNorm)) return true;
  const tokens = needleNorm.split(" ").filter(Boolean);
  if (tokens.length > 1 && tokens.every((t) => new RegExp(\`(?:^|\\\\s)\${t.replace(/[.*+?^\${}()|[\\]\\\\]/g, "\\\\$&")}(?:$|\\\\s)\`).test(haystackNorm))) {
    return true;
  }
  return false;
}

function parseColunaG_(rawG) {
  const cleaned = String(rawG || "")
    .replace(/[\\u2012\\u2013\\u2014\\u2015\\u2212]/g, "-")
    .replace(/\\s+/g, " ")
    .trim();
  if (!cleaned) {
    return { rawG: "", poligonalG: "", localizacaoG: "" };
  }
  const dashIdx = cleaned.indexOf("-");
  if (dashIdx >= 0) {
    const poligonalG = cleaned.slice(0, dashIdx).replace(/\\s+/g, " ").trim();
    const localizacaoG = cleaned.slice(dashIdx + 1).replace(/\\s+/g, " ").trim();
    return { rawG: cleaned, poligonalG, localizacaoG };
  }
  return { rawG: cleaned, poligonalG: "", localizacaoG: cleaned };
}

function extractPolyCore_(value) {
  const norm = normalizeArea_(value)
    .replace(/^(?:poligonal|polig|pol|ponto|pt)\\s*/i, "")
    .replace(/\\s+/g, " ")
    .trim();
  if (!norm) return "";
  return norm.replace(/\\b0+(?=\\d)/g, "");
}

function matchPoligonal_(candidatePoly, targetPoly) {
  const targetNorm = normalizeArea_(targetPoly);
  if (!targetNorm) return true;
  const candNorm = normalizeArea_(candidatePoly);
  if (!candNorm) return false;
  if (candNorm === targetNorm) return true;

  const targetCore = extractPolyCore_(targetPoly);
  const candCore = extractPolyCore_(candidatePoly);
  if (targetCore && candCore && candCore === targetCore) return true;

  return false;
}

function matchLocalizacao_(candidateLoc, targetLoc) {
  const targetNorm = normalizeArea_(targetLoc);
  if (!targetNorm) return true;
  const candNorm = normalizeArea_(candidateLoc);
  if (!candNorm) return false;
  if (candNorm === targetNorm) return true;
  if (hasTokenMatch_(candNorm, targetNorm) || hasTokenMatch_(targetNorm, candNorm)) return true;

  const targetCompact = normalizeCompact_(targetLoc);
  const candCompact = normalizeCompact_(candidateLoc);
  if (targetCompact.length >= 4 && candCompact.length >= 4) {
    if (candCompact.includes(targetCompact) || targetCompact.includes(candCompact)) return true;
  }
  return false;
}

function concatSeloIJ_(rawI, rawJ) {
  const partI = String(rawI || "").replace(/\\s+/g, " ").trim();
  const partJ = String(rawJ || "").replace(/\\s+/g, " ").trim();
  return \`\${partI}\${partJ}\`.trim();
}

function splitSeloIJ_(numeroSelo) {
  const clean = String(numeroSelo || "").replace(/\\s+/g, " ").trim();
  const match = clean.match(/^([A-Za-zÀ-ÿ_-]+)(\\d+.*)$/);
  if (match) {
    return { colI: match[1].trim(), colJ: match[2].trim() };
  }
  return { colI: clean, colJ: "" };
}

function matchSealInIJ_(rawI, rawJ, selo) {
  const sealClean = normalizeSeal_(selo);
  if (!sealClean) return true;
  const concatClean = normalizeSeal_(concatSeloIJ_(rawI, rawJ));
  if (concatClean && concatClean === sealClean) return true;
  const withSpaceClean = normalizeSeal_(\`\${rawI || ""} \${rawJ || ""}\`);
  if (withSpaceClean && withSpaceClean === sealClean) return true;
  return false;
}

function findSeloCruzado_(selosList, localizacao, poligonal, rawI, rawJ) {
  if (!Array.isArray(selosList) || !selosList.length) return null;
  const concatNorm = normalizeSeal_(concatSeloIJ_(rawI, rawJ));
  if (!concatNorm) return null;

  return selosList.find((s) => {
    if (normalizeSeal_(s.numero_selo) !== concatNorm) return false;
    if (localizacao && !matchLocalizacao_(localizacao, s.localizacao)) return false;
    if (poligonal && !matchPoligonal_(poligonal, s.poligonal)) return false;
    return true;
  }) || null;
}

function resolveServicosSelosColumns_(headers) {
  const normHeaders = headers.map((h) => normalizeArea_(h));
  const findCol = (predicates) => {
    for (const pred of predicates) {
      const idx = normHeaders.findIndex((h) => h && pred(h));
      if (idx >= 0) return idx;
    }
    return -1;
  };

  const adicaoIdx = findCol([
    (h) => h === "adicao" || h === "acrescimo",
    (h) => h.includes("adicao") || h.includes("adicionar") || h.includes("acrescimo"),
  ]);
  const supressaoIdx = findCol([
    (h) => h === "supressao" || h === "glosa" || h === "reducao",
    (h) => h.includes("supressao") || h.includes("suprimir") || h.includes("glosa") || h.includes("reducao"),
  ]);
  const dataIdx = findCol([
    (h) =>
      h === "data registro" ||
      h === "data do registro" ||
      h === "data alteracao" ||
      h === "data da alteracao" ||
      h === "data lancamento" ||
      h === "data do lancamento" ||
      h === "data atualizacao" ||
      h === "data da atualizacao" ||
      h === "data",
    (h) =>
      h.includes("data") &&
      (h.includes("registro") ||
        h.includes("alteracao") ||
        h.includes("lancamento") ||
        h.includes("atualizacao") ||
        h.includes("modificacao")),
  ]);
  const logIdx = findCol([
    (h) => h === "log" || h === "log alteracao" || h === "log registro" || h === "responsavel",
    (h) => h.includes("log") || h.includes("responsavel") || h.includes("usuario") || h.includes("alterado por") || h.includes("quem"),
  ]);
  const proprietarioIdx = findCol([
    (h) => h === "proprietario" || h === "nome proprietario" || h === "nome do proprietario" || h === "beneficiario" || h === "morador" || h === "titular",
    (h) => h.includes("proprietario") || h.includes("beneficiario") || h.includes("morador") || h.includes("titular") || h.includes("cliente"),
  ]);
  const locIdx = findCol([(h) => h === "localizacao" || h.includes("localizacao") || h === "obra" || h === "area"]);
  const polyIdx = findCol([(h) => h === "poligonal" || h.includes("poligonal")]);
  const seloIdx = findCol([(h) => h === "selo" || h === "numero selo" || h.includes("numero selo")]);
  const valorFinalIdx = findCol([
    (h) => h === "valor final" || h === "valor final r",
    (h) => h.includes("valor final"),
  ]);
  const valorOriginalIdx = findCol([
    (h) => h === "valor total" || h === "valor original",
    (h) => h.includes("valor total") || h.includes("valor original"),
  ]);

  return {
    adicaoIdx,
    supressaoIdx,
    dataIdx,
    logIdx,
    proprietarioIdx,
    locIdx,
    polyIdx,
    seloIdx,
    valorOriginalIdx: valorOriginalIdx >= 0 ? valorOriginalIdx : 18,
    valorFinalIdx: valorFinalIdx >= 0 ? valorFinalIdx : 22,
  };
}

function resolveServicosSelosHeaderContext_(sheet, minCols) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), minCols || 23);
  if (lastRow < 1) {
    return {
      headerRowNumber: 1,
      dataStartRow: 2,
      headers: Array(lastCol).fill(""),
      cols: resolveServicosSelosColumns_(Array(lastCol).fill("")),
    };
  }

  const scanCount = Math.min(lastRow, 5);
  const topRows = sheet.getRange(1, 1, scanCount, lastCol).getDisplayValues();
  const keywords = [
    "proprietario", "beneficiario", "morador", "titular",
    "localizacao", "poligonal", "selo", "servico", "descricao",
    "etapa", "unidade", "quantidade", "qtd", "adicao", "supressao",
    "data", "log", "item", "codigo", "grupo", "valor",
  ];

  let bestRowIdx = 0;
  let bestScore = -1;
  for (let r = 0; r < topRows.length; r += 1) {
    let score = 0;
    for (const cell of topRows[r]) {
      const norm = normalizeArea_(cell);
      if (!norm) continue;
      if (keywords.some((kw) => norm === kw || norm.includes(kw))) {
        score += 1;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  const headerIdx = bestScore >= 2 ? bestRowIdx : 0;
  const headers = topRows[headerIdx].map((v) => String(v || "").trim());
  const dataStartRow = bestScore >= 2 ? headerIdx + 2 : 2;
  return {
    headerRowNumber: headerIdx + 1,
    dataStartRow,
    headers,
    cols: resolveServicosSelosColumns_(headers),
  };
}

function ensureServicosSelosWriteColumns_(sheet) {
  const ctx = resolveServicosSelosHeaderContext_(sheet, 21);
  const { headerRowNumber, dataStartRow, headers, cols } = ctx;

  let nextCol = Math.max(sheet.getLastColumn(), 17); // Após coluna Q (17)
  const allocCol = (label) => {
    while (nextCol < headers.length && String(headers[nextCol] || "").trim() !== "") {
      nextCol += 1;
    }
    const assigned = nextCol;
    headers[assigned] = label;
    sheet.getRange(headerRowNumber, assigned + 1).setValue(label).setFontWeight("bold");
    nextCol += 1;
    return assigned;
  };

  if (cols.supressaoIdx < 0) cols.supressaoIdx = allocCol("Supressão");
  if (cols.adicaoIdx < 0) cols.adicaoIdx = allocCol("Adição");
  if (cols.dataIdx < 0) cols.dataIdx = allocCol("Data registro");
  if (cols.logIdx < 0) cols.logIdx = allocCol("Log alteração");

  return { headerRowNumber, dataStartRow, headers, cols };
}

function parseSheetNumber_(rawVal, displayVal) {
  if (typeof rawVal === "number" && Number.isFinite(rawVal)) return rawVal;
  const txt = String(displayVal ?? rawVal ?? "").replace(/R\\$/gi, "").replace(/\\s+/g, "").trim();
  if (!txt) return null;
  let cleaned = txt;
  if (cleaned.includes(",") && cleaned.includes(".")) {
    cleaned = cleaned.replace(/\\./g, "").replace(",", ".");
  } else if (cleaned.includes(",")) {
    cleaned = cleaned.replace(",", ".");
  }
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function looksLikeOwnerName_(text) {
  const clean = String(text || "").replace(/\\s+/g, " ").trim();
  if (clean.length < 3) return false;
  if (/^[\\d.,/%R$\\s-]+$/i.test(clean)) return false;
  if (/^(?:un|m2|m3|m²|m³|m|kg|vb|cj|und|sim|nao|não)$/i.test(clean)) return false;
  return /[A-Za-zÀ-ÿ]{2,}/.test(clean);
}

function extractProprietario_(valRow, dispRow, cols) {
  if (cols.proprietarioIdx >= 0) {
    const val = String(dispRow[cols.proprietarioIdx] ?? valRow[cols.proprietarioIdx] ?? "")
      .replace(/\\s+/g, " ")
      .trim();
    return { nome: val, coluna: columnLetter_(cols.proprietarioIdx) };
  }

  // Fallback quando a aba não tem cabeçalho explícito para Proprietário
  const candidateCols = [7, 10, 11, 5, 4, 3, 2, 1, 0];
  for (const idx of candidateCols) {
    if (idx >= dispRow.length) continue;
    const val = String(dispRow[idx] ?? valRow[idx] ?? "").replace(/\\s+/g, " ").trim();
    if (looksLikeOwnerName_(val)) {
      return { nome: val, coluna: columnLetter_(idx) };
    }
  }
  return { nome: "", coluna: "" };
}

function buildServicoSeloRow_(rowNumber, valuesRow, displayRow, headers, cols, selosList) {
  const makeCampo = (idx) => {
    const colLetter = columnLetter_(idx);
    const title = String(headers[idx] || "").trim() || \`Coluna \${colLetter}\`;
    const raw = valuesRow[idx];
    const disp = displayRow[idx];
    return {
      coluna: colLetter,
      titulo: title,
      valor: raw === null || raw === undefined ? "" : (raw instanceof Date ? disp : raw),
      valorFormatado: String(disp ?? raw ?? "").trim() || "—",
    };
  };

  const parsedG = parseColunaG_(displayRow[6] ?? valuesRow[6] ?? "");
  const fallbackLoc = cols.locIdx >= 0 ? String(displayRow[cols.locIdx] ?? valuesRow[cols.locIdx] ?? "").trim() : "";
  const fallbackPoly = cols.polyIdx >= 0 ? String(displayRow[cols.polyIdx] ?? valuesRow[cols.polyIdx] ?? "").trim() : "";
  const localizacaoTratada = parsedG.localizacaoG || fallbackLoc;
  const poligonalTratada = parsedG.poligonalG || fallbackPoly;

  const rawI = String(displayRow[8] ?? valuesRow[8] ?? "").trim();
  const rawJ = String(displayRow[9] ?? valuesRow[9] ?? "").trim();
  const seloConcatenado = concatSeloIJ_(rawI, rawJ);
  const seloCruzado = findSeloCruzado_(selosList, localizacaoTratada, poligonalTratada, rawI, rawJ);
  const propInfo = extractProprietario_(valuesRow, displayRow, cols);

  const adicaoVal = cols.adicaoIdx >= 0 ? parseSheetNumber_(valuesRow[cols.adicaoIdx], displayRow[cols.adicaoIdx]) : null;
  const supressaoVal = cols.supressaoIdx >= 0 ? parseSheetNumber_(valuesRow[cols.supressaoIdx], displayRow[cols.supressaoIdx]) : null;
  const valorFinalColIdx = cols.valorFinalIdx >= 0 ? cols.valorFinalIdx : 22;
  const valorFinalNum = parseSheetNumber_(valuesRow[valorFinalColIdx], displayRow[valorFinalColIdx]);
  const valorOriginalColIdx = cols.valorOriginalIdx >= 0 ? cols.valorOriginalIdx : 18;
  const valorOriginalNum = parseSheetNumber_(valuesRow[valorOriginalColIdx], displayRow[valorOriginalColIdx]);

  return {
    rowNumber,
    colunaG: parsedG.rawG,
    poligonalTratada,
    localizacaoTratada,
    proprietario: propInfo.nome,
    proprietarioColuna: propInfo.coluna,
    colunaI: rawI,
    colunaJ: rawJ,
    seloConcatenado,
    chaveConcatenada: seloConcatenado || [rawI, rawJ].filter(Boolean).join(" · "),
    cruzadoComSelos: Boolean(seloCruzado),
    seloAbaSelos: seloCruzado ? sealView_(seloCruzado) : null,
    colM: makeCampo(12),
    colO: makeCampo(14),
    colP: makeCampo(15),
    colQ: makeCampo(16),
    colS: makeCampo(valorOriginalColIdx),
    valorOriginal: valorOriginalNum,
    colW: makeCampo(valorFinalColIdx),
    valorFinal: valorFinalNum,
    adicao: adicaoVal,
    adicaoTitulo: cols.adicaoIdx >= 0 ? (String(headers[cols.adicaoIdx] || "").trim() || \`Coluna \${columnLetter_(cols.adicaoIdx)}\`) : "Adição",
    supressao: supressaoVal,
    supressaoTitulo: cols.supressaoIdx >= 0 ? (String(headers[cols.supressaoIdx] || "").trim() || \`Coluna \${columnLetter_(cols.supressaoIdx)}\`) : "Supressão",
    dataRegistro: cols.dataIdx >= 0 ? String(displayRow[cols.dataIdx] ?? valuesRow[cols.dataIdx] ?? "").trim() : "",
    logRegistro: cols.logIdx >= 0 ? String(displayRow[cols.logIdx] ?? valuesRow[cols.logIdx] ?? "").trim() : "",
  };
}

function searchServicosSelos_(spreadsheet, selosList, localizacaoParam, poligonalParam, seloParam, apenasCruzados) {
  const sheet = findServicosSelosSheet_(spreadsheet);
  if (!sheet) {
    throw apiError_("A aba 'serviços selos' não foi encontrada na planilha.", "not_found");
  }

  const localizacao = String(localizacaoParam || "").replace(/\\s+/g, " ").trim();
  const poligonal = String(poligonalParam || "").replace(/\\s+/g, " ").trim();
  const selo = String(seloParam || "").replace(/\\s+/g, " ").trim();
  if (!localizacao && !selo && !poligonal) {
    throw apiError_("Informe a localização, a poligonal ou o número do selo para pesquisar.", "invalid_input");
  }

  const selosEncontradosNaAbaSelos = (selosList || [])
    .filter((s) =>
      (!localizacao || matchLocalizacao_(s.localizacao, localizacao))
      && (!poligonal || matchPoligonal_(s.poligonal, poligonal))
      && (!selo || normalizeSeal_(s.numero_selo) === normalizeSeal_(selo)))
    .map(sealView_);

  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 23);
  const ctx = resolveServicosSelosHeaderContext_(sheet, lastCol);
  const { dataStartRow, headers, cols } = ctx;

  if (lastRow < dataStartRow) {
    return {
      ok: true,
      aba: sheet.getName(),
      itens: [],
      totalEncontrados: 0,
      selosEncontradosNaAbaSelos,
      servicosSelosParserVersion: 6,
      versaoScript: "2.15-supabase-local-sync",
      colunasDetectadas: {
        adicaoCol: cols.adicaoIdx >= 0 ? columnLetter_(cols.adicaoIdx) : "S",
        supressaoCol: cols.supressaoIdx >= 0 ? columnLetter_(cols.supressaoIdx) : "R",
        dataCol: cols.dataIdx >= 0 ? columnLetter_(cols.dataIdx) : "T",
        logCol: cols.logIdx >= 0 ? columnLetter_(cols.logIdx) : "U",
        proprietarioCol: cols.proprietarioIdx >= 0 ? columnLetter_(cols.proprietarioIdx) : "H",
      },
    };
  }

  const range = sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastCol);
  const values = range.getValues();
  const displayValues = range.getDisplayValues();

  const matches = [];
  for (let r = 0; r < values.length; r += 1) {
    const valRow = values[r];
    const dispRow = displayValues[r];
    if (dispRow.every((cell) => String(cell || "").trim() === "")) continue;

    const parsedG = parseColunaG_(dispRow[6] ?? valRow[6] ?? "");
    const fallbackLoc = cols.locIdx >= 0 ? String(dispRow[cols.locIdx] ?? valRow[cols.locIdx] ?? "").trim() : "";
    const fallbackPoly = cols.polyIdx >= 0 ? String(dispRow[cols.polyIdx] ?? valRow[cols.polyIdx] ?? "").trim() : "";
    const effLoc = parsedG.localizacaoG || fallbackLoc;
    const effPoly = parsedG.poligonalG || fallbackPoly;

    const rawI = String(dispRow[8] ?? valRow[8] ?? "").trim();
    const rawJ = String(dispRow[9] ?? valRow[9] ?? "").trim();

    if (localizacao && !matchLocalizacao_(effLoc, localizacao)) continue;
    if (poligonal && !matchPoligonal_(effPoly, poligonal)) continue;
    if (selo && !matchSealInIJ_(rawI, rawJ, selo)) continue;

    const item = buildServicoSeloRow_(dataStartRow + r, valRow, dispRow, headers, cols, selosList);
    if (apenasCruzados && !item.cruzadoComSelos) continue;

    const exactLocScore = localizacao && normalizeArea_(effLoc) === normalizeArea_(localizacao) ? 2 : 0;
    const crossScore = item.cruzadoComSelos ? 4 : 0;
    matches.push({
      score: crossScore + exactLocScore,
      item,
    });
  }

  matches.sort((a, b) => b.score - a.score || a.item.rowNumber - b.item.rowNumber);

  return {
    ok: true,
    aba: sheet.getName(),
    itens: matches.slice(0, 200).map((m) => m.item),
    totalEncontrados: matches.length,
    selosEncontradosNaAbaSelos,
    servicosSelosParserVersion: 6,
    versaoScript: "2.15-supabase-local-sync",
    colunasDetectadas: {
      adicaoCol: cols.adicaoIdx >= 0 ? columnLetter_(cols.adicaoIdx) : "S",
      supressaoCol: cols.supressaoIdx >= 0 ? columnLetter_(cols.supressaoIdx) : "R",
      dataCol: cols.dataIdx >= 0 ? columnLetter_(cols.dataIdx) : "T",
      logCol: cols.logIdx >= 0 ? columnLetter_(cols.logIdx) : "U",
      proprietarioCol: cols.proprietarioIdx >= 0 ? columnLetter_(cols.proprietarioIdx) : "H",
    },
  };
}

function updateServicoSeloRow_(spreadsheet, rowNumber, payload, selosList) {
  const sheet = findServicosSelosSheet_(spreadsheet);
  if (!sheet) {
    throw apiError_("A aba 'serviços selos' não foi encontrada na planilha.", "not_found");
  }
  const lastRow = sheet.getLastRow();
  if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > lastRow) {
    throw apiError_("Linha não encontrada na aba 'serviços selos'.", "not_found");
  }

  const responsavel = cleanText_(String(payload.responsavel || ""), "o nome do responsável pelo registro", 80);
  const modo = payload.modo === "definir" ? "definir" : "somar";

  const { headerRowNumber, headers, cols } = ensureServicosSelosWriteColumns_(sheet);
  const width = Math.max(sheet.getLastColumn(), headers.length, 23);
  const rowRange = sheet.getRange(rowNumber, 1, 1, width);
  const curValues = rowRange.getValues()[0];
  const curDisplay = rowRange.getDisplayValues()[0];

  const adicaoCell = sheet.getRange(rowNumber, cols.adicaoIdx + 1);
  const supressaoCell = sheet.getRange(rowNumber, cols.supressaoIdx + 1);
  const dataCell = sheet.getRange(rowNumber, cols.dataIdx + 1);
  const logCell = sheet.getRange(rowNumber, cols.logIdx + 1);

  if (adicaoCell.getFormula()) {
    throw apiError_(\`A célula de Adição (\${columnLetter_(cols.adicaoIdx)}\${rowNumber}) possui fórmula e não deve ser sobrescrita.\`, "formula_protected");
  }
  if (supressaoCell.getFormula()) {
    throw apiError_(\`A célula de Supressão (\${columnLetter_(cols.supressaoIdx)}\${rowNumber}) possui fórmula e não deve ser sobrescrita.\`, "formula_protected");
  }

  const curAdicao = parseSheetNumber_(curValues[cols.adicaoIdx], curDisplay[cols.adicaoIdx]) || 0;
  const curSupressao = parseSheetNumber_(curValues[cols.supressaoIdx], curDisplay[cols.supressaoIdx]) || 0;

  const parseInputNum = (v) => {
    if (v === null || v === undefined || v === "") return null;
    const n = Number(String(v).replace(",", "."));
    if (!Number.isFinite(n)) throw apiError_("Informe valores numéricos válidos para adição/supressão.", "invalid_input");
    return Math.round(n * 100) / 100;
  };

  let nextAdicao = curAdicao;
  let nextSupressao = curSupressao;
  let changedAdicao = false;
  let changedSupressao = false;
  const parts = [];

  if (modo === "somar") {
    const addDelta = parseInputNum(payload.adicaoDelta) || 0;
    const supDelta = parseInputNum(payload.supressaoDelta) || 0;
    if (addDelta === 0 && supDelta === 0) {
      throw apiError_("Informe um valor para adição ou supressão.", "invalid_input");
    }
    if (addDelta !== 0) {
      nextAdicao = Math.round((curAdicao + addDelta) * 100) / 100;
      adicaoCell.setValue(nextAdicao);
      changedAdicao = true;
      parts.push(\`Adição \${addDelta >= 0 ? "+" : ""}\${addDelta} (total \${nextAdicao})\`);
    }
    if (supDelta !== 0) {
      nextSupressao = Math.round((curSupressao + supDelta) * 100) / 100;
      supressaoCell.setValue(nextSupressao);
      changedSupressao = true;
      parts.push(\`Supressão \${supDelta >= 0 ? "+" : ""}\${supDelta} (total \${nextSupressao})\`);
    }
  } else {
    const exactAdd = parseInputNum(payload.adicaoValor);
    const exactSup = parseInputNum(payload.supressaoValor);
    if (exactAdd === null && exactSup === null) {
      throw apiError_("Informe um valor para adição ou supressão.", "invalid_input");
    }
    if (exactAdd !== null) {
      nextAdicao = exactAdd;
      adicaoCell.setValue(nextAdicao);
      changedAdicao = true;
      parts.push(\`Adição ajustada para \${nextAdicao}\`);
    }
    if (exactSup !== null) {
      nextSupressao = exactSup;
      supressaoCell.setValue(nextSupressao);
      changedSupressao = true;
      parts.push(\`Supressão ajustada para \${nextSupressao}\`);
    }
  }

  const tz = spreadsheet.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const nowDate = new Date();
  const timestampStr = Utilities.formatDate(nowDate, tz, "dd/MM/yyyy HH:mm");

  if (changedAdicao || changedSupressao) {
    if (!dataCell.getFormula()) {
      dataCell.setValue(nowDate).setNumberFormat("dd/mm/yyyy hh:mm");
    }
    if (!logCell.getFormula()) {
      const prevLog = String(curDisplay[cols.logIdx] ?? curValues[cols.logIdx] ?? "").trim();
      const entry = \`[\${timestampStr}] \${responsavel}: \${parts.join(" · ")}\`;
      const combinedLog = prevLog ? \`\${entry} | \${prevLog}\`.slice(0, 1200) : entry;
      logCell.setValue(combinedLog);
    }
  }

  SpreadsheetApp.flush();

  const updatedRange = sheet.getRange(rowNumber, 1, 1, width);
  const updatedValues = updatedRange.getValues()[0];
  const updatedDisplay = updatedRange.getDisplayValues()[0];
  const updatedHeaders = sheet.getRange(headerRowNumber, 1, 1, width).getDisplayValues()[0].map((v) => String(v || "").trim());
  const updatedCols = resolveServicosSelosColumns_(updatedHeaders);

  return {
    ok: true,
    item: buildServicoSeloRow_(rowNumber, updatedValues, updatedDisplay, updatedHeaders, updatedCols, selosList),
  };
}

function createServicoSeloRow_(spreadsheet, payload, selosList) {
  const sheet = ensureServicosSelosSheet_(spreadsheet);
  const localizacao = cleanText_(String(payload.localizacao || ""), "a localização", 120);
  const poligonal = cleanText_(String(payload.poligonal || ""), "a poligonal", 60);
  const numeroSelo = cleanText_(String(payload.numero_selo || payload.selo || ""), "o número do selo", 40);
  const servico = cleanText_(String(payload.servico || ""), "a descrição do serviço", 300);
  const responsavel = cleanText_(String(payload.responsavel || ""), "o responsável pelo registro", 80);
  const proprietario = String(payload.proprietario || "").replace(/\\s+/g, " ").trim().slice(0, 120);
  const tipoServico = String(payload.tipo_servico || "").replace(/\\s+/g, " ").trim().slice(0, 120) || "SERVIÇO EXTRA";

  const parseNumOrZero = (v, label) => {
    if (v === null || v === undefined || v === "") return 0;
    const n = Number(String(v).replace(",", "."));
    if (!Number.isFinite(n)) throw apiError_(\`Informe um valor numérico válido para \${label}.\`, "invalid_input");
    return Math.round(n * 100) / 100;
  };

  const adicaoVal = parseNumOrZero(payload.adicao, "adição");
  const supressaoVal = parseNumOrZero(payload.supressao, "supressão");
  const qtdRaw = String(payload.quantidade ?? "").trim();
  const totalRaw = String(payload.total ?? "").trim();
  const qtdParsed = qtdRaw !== "" ? parseSheetNumber_(payload.quantidade, qtdRaw) : null;
  const totalParsed = totalRaw !== "" ? parseSheetNumber_(payload.total, totalRaw) : null;
  const qtdNum = qtdParsed !== null
    ? Math.round(qtdParsed * 100) / 100
    : (qtdRaw || 0);
  const totalNum = totalParsed !== null
    ? Math.round(totalParsed * 100) / 100
    : (totalRaw || 0);

  const { headerRowNumber, dataStartRow, headers, cols } = ensureServicosSelosWriteColumns_(sheet);
  const width = Math.max(sheet.getLastColumn(), headers.length, 23);
  const rowNumber = Math.max(sheet.getLastRow() + 1, dataStartRow || (headerRowNumber + 1));

  const rowValues = Array(width).fill("");
  const seloParts = splitSeloIJ_(numeroSelo);
  const propIdx = cols.proprietarioIdx >= 0 ? cols.proprietarioIdx : 7;

  rowValues[6] = \`\${poligonal} - \${localizacao}\`;
  if (cols.locIdx >= 0 && cols.locIdx !== 6) rowValues[cols.locIdx] = localizacao;
  if (cols.polyIdx >= 0 && cols.polyIdx !== 6) rowValues[cols.polyIdx] = poligonal;
  rowValues[propIdx] = proprietario;
  rowValues[8] = seloParts.colI;
  rowValues[9] = seloParts.colJ;
  rowValues[12] = tipoServico;
  rowValues[14] = servico;
  rowValues[15] = qtdNum;
  rowValues[16] = totalNum;
  rowValues[cols.adicaoIdx] = adicaoVal;
  rowValues[cols.supressaoIdx] = supressaoVal;

  const tz = spreadsheet.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const nowDate = new Date();
  const timestampStr = Utilities.formatDate(nowDate, tz, "dd/MM/yyyy HH:mm");
  rowValues[cols.dataIdx] = nowDate;
  rowValues[cols.logIdx] = \`[\${timestampStr}] \${responsavel}: Serviço incluído no app | Adição: \${adicaoVal} | Supressão: \${supressaoVal}\`;

  sheet.getRange(rowNumber, 1, 1, width).setValues([rowValues]);
  sheet.getRange(rowNumber, cols.dataIdx + 1).setNumberFormat("dd/mm/yyyy hh:mm");
  SpreadsheetApp.flush();

  const updatedRange = sheet.getRange(rowNumber, 1, 1, width);
  const updatedValues = updatedRange.getValues()[0];
  const updatedDisplay = updatedRange.getDisplayValues()[0];
  const updatedHeaders = sheet.getRange(headerRowNumber, 1, 1, width).getDisplayValues()[0].map((v) => String(v || "").trim());
  const updatedCols = resolveServicosSelosColumns_(updatedHeaders);

  return {
    ok: true,
    item: buildServicoSeloRow_(rowNumber, updatedValues, updatedDisplay, updatedHeaders, updatedCols, selosList),
  };
}

function findServicosCatalogoSheet_(spreadsheet) {
  const names = ["servicos", "catalogo servicos", "catalogo de servicos", "lista servicos"];
  const sheets = spreadsheet.getSheets();
  for (const target of names) {
    for (const sheet of sheets) {
      if (normalizeArea_(sheet.getName()) === target) return sheet;
    }
  }
  return null;
}

function readServicosCatalogo_(spreadsheet) {
  const seenMap = {};
  const itens = [];
  const round2 = (v) => (v !== null && Number.isFinite(v) ? Math.round(v * 100) / 100 : null);
  const pushPair = (rawTipo, rawDesc, meta) => {
    const tipo = String(rawTipo || "").replace(/\\s+/g, " ").trim();
    const desc = String(rawDesc || "").replace(/\\s+/g, " ").trim();
    if (!desc || desc === "—" || desc === "-") return;
    const cleanTipo = tipo && tipo !== "—" && tipo !== "-" ? tipo : "";
    const key = \`\${normalizeArea_(cleanTipo)}::\${normalizeArea_(desc)}\`;
    const m = meta || {};
    const nextUnid = String(m.unidade || "").replace(/\\s+/g, " ").trim();
    const nextQtd = round2(m.qtdPrevista);
    const nextTotal = round2(m.totalPrevisto);
    let nextUnit = round2(m.valorUnitario);
    if ((nextUnit === null || nextUnit <= 0) && nextQtd !== null && nextQtd > 0 && nextTotal !== null && nextTotal > 0) {
      nextUnit = round2(nextTotal / nextQtd);
    }

    if (seenMap[key]) {
      const existing = seenMap[key];
      if (!existing.unidade && nextUnid) existing.unidade = nextUnid;
      if ((existing.qtdPrevista === null || existing.qtdPrevista === 0) && nextQtd !== null && nextQtd > 0) {
        existing.qtdPrevista = nextQtd;
      }
      if ((existing.totalPrevisto === null || existing.totalPrevisto === 0) && nextTotal !== null && nextTotal > 0) {
        existing.totalPrevisto = nextTotal;
      }
      if ((existing.valorUnitario === null || existing.valorUnitario === 0) && nextUnit !== null && nextUnit > 0) {
        existing.valorUnitario = nextUnit;
      }
      return;
    }

    const entry = {
      tipo: cleanTipo,
      descricao: desc,
      unidade: nextUnid || "",
      qtdPrevista: nextQtd,
      valorUnitario: nextUnit,
      totalPrevisto: nextTotal,
    };
    seenMap[key] = entry;
    itens.push(entry);
  };

  // 1. Lê aba dedicada "serviços" (se existir na planilha)
  const catSheet = findServicosCatalogoSheet_(spreadsheet);
  if (catSheet && catSheet.getLastRow() >= 1 && catSheet.getLastColumn() >= 1) {
    const lastRow = catSheet.getLastRow();
    const lastCol = Math.max(catSheet.getLastColumn(), 2);
    const vals = catSheet.getRange(1, 1, lastRow, lastCol).getValues();
    const disp = catSheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();

    const scanLimit = Math.min(lastRow, 5);
    let headerRowIdx = 0;
    let bestScore = -1;
    const catKeywords = ["tipo", "grupo", "etapa", "categoria", "descricao", "servico", "item", "qtd", "quant", "valor", "preco", "total", "unidade", "unid"];
    for (let r = 0; r < scanLimit; r += 1) {
      let score = 0;
      for (let c = 0; c < disp[r].length; c += 1) {
        const hn = normalizeArea_(disp[r][c]);
        if (hn && catKeywords.some((kw) => hn === kw || hn.includes(kw))) score += 1;
      }
      if (score > bestScore) {
        bestScore = score;
        headerRowIdx = r;
      }
    }

    const headers = disp[headerRowIdx].map((h) => normalizeArea_(h));
    const findHeader = (preds) => {
      for (const pred of preds) {
        const idx = headers.findIndex((h) => h && pred(h));
        if (idx >= 0) return idx;
      }
      return -1;
    };

    let tipoIdx = findHeader([
      (h) => h === "tipo" || h === "tipo de servico" || h === "grupo" || h === "etapa" || h === "categoria",
      (h) => h.includes("tipo") || h.includes("grupo") || h.includes("etapa") || h.includes("categoria"),
    ]);
    let descIdx = findHeader([
      (h) => h === "descricao" || h === "descricao do servico" || h === "servico" || h === "item",
      (h) => h.includes("descricao") || h.includes("servico") || h.includes("item"),
    ]);
    const unidIdx = findHeader([
      (h) => h === "un" || h === "und" || h === "unid" || h === "unidade",
      (h) => h.includes("unidade") || h.includes("unid"),
    ]);
    let qtdIdx = findHeader([
      (h) => h === "qtd" || h === "quant" || h === "quantidade" || h === "qtd prevista" || h === "quant prevista",
      (h) => h.includes("qtd") || h.includes("quant"),
    ]);
    const unitPriceIdx = findHeader([
      (h) => h === "valor unitario" || h === "preco unitario" || h === "vl unit" || h === "vlr unit" || h === "unitario" || h === "preco",
      (h) => (h.includes("unitario") || h.includes("preco") || h.includes("custo") || h === "valor") && !h.includes("total") && !h.includes("final"),
    ]);
    let totalIdx = findHeader([
      (h) => h === "total" || h === "total previsto" || h === "valor total" || h === "vl total",
      (h) => (h.includes("total") || h.includes("previsto")) && !h.includes("qtd") && !h.includes("quant") && !h.includes("final"),
    ]);

    let startRow = bestScore >= 1 ? headerRowIdx + 1 : 0;
    if (tipoIdx < 0 && descIdx < 0) {
      if (lastCol >= 15) {
        tipoIdx = 12; // Coluna M
        descIdx = 14; // Coluna O
        if (qtdIdx < 0 && lastCol >= 16) qtdIdx = 15;
        if (totalIdx < 0 && lastCol >= 17) totalIdx = 16;
      } else {
        tipoIdx = 0;
        descIdx = 1;
      }
      const firstA = normalizeArea_(disp[0][tipoIdx] || "");
      if (firstA.includes("tipo") || firstA.includes("grupo")) {
        startRow = 1;
      }
    } else {
      if (tipoIdx < 0) tipoIdx = 0;
      if (descIdx < 0) descIdx = tipoIdx === 0 ? 1 : 0;
    }

    for (let r = startRow; r < disp.length; r += 1) {
      const qtdVal = qtdIdx >= 0 ? parseSheetNumber_(vals[r][qtdIdx], disp[r][qtdIdx]) : null;
      const unitVal = unitPriceIdx >= 0 ? parseSheetNumber_(vals[r][unitPriceIdx], disp[r][unitPriceIdx]) : null;
      const totalVal = totalIdx >= 0 ? parseSheetNumber_(vals[r][totalIdx], disp[r][totalIdx]) : null;
      const unidVal = unidIdx >= 0 ? disp[r][unidIdx] : "";
      pushPair(disp[r][tipoIdx], disp[r][descIdx], {
        unidade: unidVal,
        qtdPrevista: qtdVal,
        valorUnitario: unitVal,
        totalPrevisto: totalVal,
      });
    }
  }

  // 2. Complementa com pares distintos (Colunas M, O, P, Q e W) da aba "serviços selos"
  const ssSheet = findServicosSelosSheet_(spreadsheet);
  if (ssSheet && ssSheet.getLastRow() >= 2 && ssSheet.getLastColumn() >= 15) {
    const lastCol = Math.max(ssSheet.getLastColumn(), 23);
    const ctx = resolveServicosSelosHeaderContext_(ssSheet, lastCol);
    const startRow = ctx.dataStartRow || 2;
    const cols = ctx.cols;
    if (ssSheet.getLastRow() >= startRow) {
      const numRows = ssSheet.getLastRow() - startRow + 1;
      const vals = ssSheet.getRange(startRow, 1, numRows, lastCol).getValues();
      const disp = ssSheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
      const vfIdx = cols.valorFinalIdx >= 0 ? cols.valorFinalIdx : 22;
      for (let r = 0; r < disp.length; r += 1) {
        const qtdVal = lastCol >= 16 ? parseSheetNumber_(vals[r][15], disp[r][15]) : null;
        const totalVal = lastCol >= 17 ? parseSheetNumber_(vals[r][16], disp[r][16]) : null;
        const addVal = cols.adicaoIdx >= 0 ? (parseSheetNumber_(vals[r][cols.adicaoIdx], disp[r][cols.adicaoIdx]) || 0) : 0;
        const supVal = cols.supressaoIdx >= 0 ? (parseSheetNumber_(vals[r][cols.supressaoIdx], disp[r][cols.supressaoIdx]) || 0) : 0;
        const vfVal = vfIdx < lastCol ? parseSheetNumber_(vals[r][vfIdx], disp[r][vfIdx]) : null;
        let unitVal = null;
        if (qtdVal !== null && qtdVal > 0 && totalVal !== null && totalVal > 0) {
          unitVal = totalVal / qtdVal;
        } else if (vfVal !== null && vfVal > 0) {
          const netQty = (qtdVal || 0) + addVal - supVal;
          if (netQty > 0) unitVal = vfVal / netQty;
        }
        pushPair(disp[r][12], disp[r][14], {
          unidade: lastCol >= 14 ? disp[r][13] : "",
          qtdPrevista: qtdVal,
          valorUnitario: unitVal,
          totalPrevisto: totalVal,
        });
      }
    }
  }

  return { ok: true, itens };
}

function findActiveChildFolder_(parent, folderName) {
  const iter = parent ? parent.getFoldersByName(folderName) : DriveApp.getFoldersByName(folderName);
  while (iter.hasNext()) {
    const f = iter.next();
    try {
      if (!f.isTrashed()) return f;
    } catch (_e) {
      return f;
    }
  }
  return null;
}

function getOrCreateRootPdfFolder_() {
  const ROOT_FOLDER_NAME = "Checklist de Obras - Laudos PDF";
  const existing = findActiveChildFolder_(null, ROOT_FOLDER_NAME);
  if (existing) return existing;
  return DriveApp.createFolder(ROOT_FOLDER_NAME);
}

function isDriveAuthScopeError_(err) {
  const msg = String((err && err.message) || err || "").toLowerCase();
  return (
    msg.indexOf("auth/drive") >= 0 ||
    msg.indexOf("permissões necessárias") >= 0 ||
    msg.indexOf("permissoes necessarias") >= 0 ||
    msg.indexOf("authorization") >= 0 ||
    msg.indexOf("autorização") >= 0 ||
    msg.indexOf("autorizacao") >= 0 ||
    msg.indexOf("createfolder") >= 0
  );
}

function testDriveAccess_(checkWrite) {
  const ROOT_FOLDER_NAME = "Checklist de Obras - Laudos PDF";
  const existing = findActiveChildFolder_(null, ROOT_FOLDER_NAME);
  if (!checkWrite) {
    return {
      ok: true,
      writable: Boolean(existing),
      folderFound: Boolean(existing),
      folderName: ROOT_FOLDER_NAME,
      versaoScript: "2.15-supabase-local-sync",
      message: existing
        ? "Leitura do Google Drive autorizada!"
        : "Leitura do Google Drive autorizada (pasta raiz será criada no primeiro envio).",
    };
  }

  let rootFolder = existing;
  if (!rootFolder) {
    try {
      rootFolder = DriveApp.createFolder(ROOT_FOLDER_NAME);
    } catch (createErr) {
      throw apiError_(
        (createErr && createErr.message) || "Sem permissão para criar pasta no Google Drive.",
        "drive_auth_error",
      );
    }
  }

  try {
    const probeFolder = rootFolder.createFolder("_teste_permissao_drive");
    probeFolder.setTrashed(true);
    const probe = rootFolder.createFile(
      Utilities.newBlob("ok", "text/plain", "_teste_permissao_drive.txt"),
    );
    probe.setTrashed(true);
  } catch (writeErr) {
    // Se a pasta encontrada for somente leitura de outro usuário (não erro global de escopo OAuth), cria pasta própria gravável
    if (existing && !isDriveAuthScopeError_(writeErr)) {
      try {
        rootFolder = DriveApp.createFolder(ROOT_FOLDER_NAME);
        const probeFolder = rootFolder.createFolder("_teste_permissao_drive");
        probeFolder.setTrashed(true);
        const probe = rootFolder.createFile(
          Utilities.newBlob("ok", "text/plain", "_teste_permissao_drive.txt"),
        );
        probe.setTrashed(true);
      } catch (retryErr) {
        throw apiError_(
          (retryErr && retryErr.message) || "Sem permissão de gravação no Google Drive.",
          "drive_auth_error",
        );
      }
    } else {
      throw apiError_(
        (writeErr && writeErr.message) || "Sem permissão de gravação no Google Drive.",
        "drive_auth_error",
      );
    }
  }

  return {
    ok: true,
    writable: true,
    folderFound: true,
    folderName: ROOT_FOLDER_NAME,
    versaoScript: "2.15-supabase-local-sync",
    message: "Google Drive autorizado com leitura, criação de pastas e gravação de PDFs!",
  };
}

function getDriveAccountUsage_() {
  const ROOT_FOLDER_NAME = "Checklist de Obras - Laudos PDF";
  let storageUsedBytes = null;
  let storageLimitBytes = null;
  try {
    const used = Number(DriveApp.getStorageUsed());
    if (Number.isFinite(used) && used >= 0) storageUsedBytes = used;
  } catch (_usedErr) {}
  try {
    const limit = Number(DriveApp.getStorageLimit());
    if (Number.isFinite(limit)) storageLimitBytes = limit;
  } catch (_limitErr) {}

  const rootFolder = findActiveChildFolder_(null, ROOT_FOLDER_NAME);
  let accountEmail = "";
  try {
    const owner = rootFolder
      ? rootFolder.getOwner()
      : SpreadsheetApp.getActiveSpreadsheet().getOwner();
    if (owner && owner.getEmail) {
      accountEmail = String(owner.getEmail() || "").trim();
    }
  } catch (_ownerErr) {}

  let pdfFilesCount = 0;
  let pdfFilesBytes = 0;
  let folderScanTruncated = false;

  if (rootFolder) {
    const MAX_SCAN = 1500;
    const scanFolder_ = (folder, depth) => {
      if (pdfFilesCount >= MAX_SCAN) {
        folderScanTruncated = true;
        return;
      }
      const filesIter = folder.getFiles();
      while (filesIter.hasNext()) {
        if (pdfFilesCount >= MAX_SCAN) {
          folderScanTruncated = true;
          break;
        }
        const f = filesIter.next();
        try {
          if (f.isTrashed()) continue;
          pdfFilesCount += 1;
          pdfFilesBytes += Number(f.getSize() || 0);
        } catch (_fileErr) {}
      }
      if (depth >= 2 || pdfFilesCount >= MAX_SCAN) return;
      const subIter = folder.getFolders();
      while (subIter.hasNext()) {
        scanFolder_(subIter.next(), depth + 1);
        if (folderScanTruncated) break;
      }
    };
    scanFolder_(rootFolder, 0);
  }

  return {
    ok: true,
    versaoScript: "2.15-supabase-local-sync",
    accountEmail: accountEmail || null,
    storageUsedBytes,
    storageLimitBytes: storageLimitBytes !== null && storageLimitBytes > 0 ? storageLimitBytes : null,
    unlimitedStorage: storageLimitBytes === -1,
    folderFound: Boolean(rootFolder),
    folderName: ROOT_FOLDER_NAME,
    folderUrl: rootFolder ? rootFolder.getUrl() : null,
    pdfFilesCount,
    pdfFilesBytes,
    folderScanTruncated,
    checkedAt: new Date().toISOString(),
  };
}

function uploadSeloPdfToDrive_(payload) {
  const rawBase64 = String((payload && payload.base64Data) || "")
    .replace(/^data:[^;]+;base64,/i, "")
    .trim();
  if (!rawBase64) {
    throw apiError_("Arquivo PDF vazio ou inválido.", "invalid_input");
  }
  const bytes = Utilities.base64Decode(rawBase64);
  if (!bytes || !bytes.length) {
    throw apiError_("Não foi possível decodificar o arquivo PDF.", "invalid_input");
  }

  const loc = String((payload && payload.localizacao) || "Localizacao")
    .replace(/[\\\\/:*?"<>|]/g, " ")
    .replace(/\\s+/g, " ")
    .trim()
    .slice(0, 60) || "Localizacao";
  const poly = String((payload && payload.poligonal) || "")
    .replace(/[\\\\/:*?"<>|]/g, " ")
    .replace(/\\s+/g, " ")
    .trim()
    .slice(0, 30);
  const selo = String((payload && payload.numeroSelo) || "Selo")
    .replace(/[\\\\/:*?"<>|]/g, "_")
    .replace(/\\s+/g, " ")
    .trim()
    .slice(0, 40) || "Selo";
  const origName = String((payload && payload.fileName) || "laudo.pdf")
    .replace(/[\\\\/:*?"<>|]/g, "_")
    .trim();
  const safeName = origName.toLowerCase().endsWith(".pdf") ? origName : \`\${origName}.pdf\`;

  let rootFolder = getOrCreateRootPdfFolder_();
  let targetFolder = findActiveChildFolder_(rootFolder, loc);
  if (!targetFolder) {
    try {
      targetFolder = rootFolder.createFolder(loc);
    } catch (_folderErr) {
      // Se a pasta encontrada for somente leitura de outro usuário, cria uma pasta própria gravável
      rootFolder = DriveApp.createFolder("Checklist de Obras - Laudos PDF");
      targetFolder = rootFolder.createFolder(loc);
    }
  }

  const finalName = [selo, poly ? \`Poligonal \${poly}\` : "", safeName]
    .filter(Boolean)
    .join(" - ")
    .slice(0, 140);
  const replaceExisting = !payload || payload.replaceExisting !== false;
  if (replaceExisting) {
    const existingFiles = targetFolder.getFilesByName(finalName);
    while (existingFiles.hasNext()) {
      try {
        existingFiles.next().setTrashed(true);
      } catch (trashErr) {
        console.warn("Não foi possível substituir PDF anterior na pasta:", trashErr);
      }
    }
  }
  const blob = Utilities.newBlob(bytes, "application/pdf", finalName);
  const file = targetFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    console.warn("Não foi possível alterar compartilhamento público do PDF:", shareErr);
  }

  return {
    ok: true,
    fileId: file.getId(),
    fileUrl: file.getUrl(),
    fileName: file.getName(),
  };
}

function listSeloPdfsInDrive_() {
  const ROOT_FOLDER_NAME = "Checklist de Obras - Laudos PDF";
  const rootFolder = findActiveChildFolder_(null, ROOT_FOLDER_NAME);
  if (!rootFolder) {
    return {
      ok: true,
      folderFound: false,
      folderName: ROOT_FOLDER_NAME,
      folderUrl: null,
      files: [],
    };
  }

  const collected = [];
  const seenIds = new Set();
  const MAX_FILES = 1500;

  const collectFromFolder_ = (folder, relPath, depth) => {
    if (collected.length >= MAX_FILES) return;
    const filesIter = folder.getFiles();
    while (filesIter.hasNext() && collected.length < MAX_FILES) {
      const f = filesIter.next();
      try {
        if (f.isTrashed()) continue;
        const name = String(f.getName() || "");
        const mime = String(f.getMimeType() || "").toLowerCase();
        const isPdf = name.toLowerCase().endsWith(".pdf") || mime === "application/pdf";
        if (!isPdf) continue;
        const fid = f.getId();
        if (seenIds.has(fid)) continue;
        seenIds.add(fid);
        collected.push({
          fileId: fid,
          fileName: name,
          fileUrl: f.getUrl(),
          folderName: relPath || "",
          sizeBytes: Number(f.getSize() || 0),
          updatedAt: f.getLastUpdated() ? f.getLastUpdated().toISOString() : "",
        });
      } catch (_fileErr) {
        // Ignora arquivo inacessível
      }
    }

    if (depth >= 2 || collected.length >= MAX_FILES) return;
    const subIter = folder.getFolders();
    while (subIter.hasNext() && collected.length < MAX_FILES) {
      const sub = subIter.next();
      const subName = String(sub.getName() || "").trim();
      const nextRel = relPath ? \`\${relPath}/\${subName}\` : subName;
      collectFromFolder_(sub, nextRel, depth + 1);
    }
  };

  collectFromFolder_(rootFolder, "", 0);

  return {
    ok: true,
    folderFound: true,
    folderName: ROOT_FOLDER_NAME,
    folderUrl: rootFolder.getUrl(),
    totalFiles: collected.length,
    files: collected,
  };
}

function extractDriveFileId_(rawInput) {
  const str = String(rawInput || "").trim();
  if (!str) return "";
  const urlMatch = str.match(/\\/(?:d|file\\/d|spreadsheets\\/d)\\/([A-Za-z0-9_-]{15,})/);
  if (urlMatch && urlMatch[1]) return urlMatch[1];
  const paramMatch = str.match(/[?&]id=([A-Za-z0-9_-]{15,})/);
  if (paramMatch && paramMatch[1]) return paramMatch[1];
  if (/^[A-Za-z0-9_-]{15,}$/.test(str)) return str;
  return "";
}

function listRnl2FilesInDrive_(rawQuery) {
  const customQuery = String(rawQuery || "").replace(/['\\\\]/g, " ").trim();
  const terms = customQuery
    ? [customQuery]
    : ["RNL2", "ACOMPANHAMENTO SELOS", "LOTES"];

  const collected = [];
  const seenIds = new Set();
  const MAX_FILES = 30;
  const ALLOWED_MIMES = new Set([
    "application/vnd.google-apps.spreadsheet",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "application/vnd.ms-excel",
  ]);

  for (const term of terms) {
    if (collected.length >= MAX_FILES) break;
    const escaped = term.replace(/'/g, "");
    if (!escaped) continue;
    const q = \`trashed = false and title contains '\${escaped}'\`;
    let iter;
    try {
      iter = DriveApp.searchFiles(q);
    } catch (_searchErr) {
      continue;
    }
    while (iter.hasNext() && collected.length < MAX_FILES) {
      const f = iter.next();
      try {
        if (f.isTrashed()) continue;
        const fid = f.getId();
        if (seenIds.has(fid)) continue;
        const mime = String(f.getMimeType() || "").toLowerCase();
        const name = String(f.getName() || "");
        const lowerName = name.toLowerCase();
        const isSheetOrExcel =
          ALLOWED_MIMES.has(mime) ||
          lowerName.endsWith(".xlsx") ||
          lowerName.endsWith(".xls");
        if (!isSheetOrExcel) continue;
        seenIds.add(fid);
        collected.push({
          fileId: fid,
          fileName: name,
          fileUrl: f.getUrl(),
          mimeType: mime,
          isGoogleSheet: mime === "application/vnd.google-apps.spreadsheet",
          sizeBytes: Number(f.getSize() || 0),
          updatedAt: f.getLastUpdated() ? f.getLastUpdated().toISOString() : "",
        });
      } catch (_err) {
        // Ignora arquivo inacessível
      }
    }
  }

  collected.sort((a, b) => String(b.updatedAt || "").localeCompare(String(a.updatedAt || "")));
  return {
    ok: true,
    versaoScript: "2.15-supabase-local-sync",
    files: collected,
  };
}

function readRnl2FromDrive_(fileIdOrUrl) {
  const fileId = extractDriveFileId_(fileIdOrUrl);
  if (!fileId) {
    throw apiError_("Informe um link válido ou ID de arquivo do Google Drive.", "invalid_input");
  }

  let file;
  try {
    file = DriveApp.getFileById(fileId);
  } catch (err) {
    throw apiError_(
      (err && err.message) || "Arquivo não encontrado ou sem permissão de acesso no Google Drive.",
      "drive_read_error",
    );
  }

  const mime = String(file.getMimeType() || "").toLowerCase();
  const fileName = String(file.getName() || "RNL2");
  const fileUrl = String(file.getUrl() || "");

  if (mime === "application/vnd.google-apps.spreadsheet") {
    const ss = SpreadsheetApp.openById(fileId);
    const tz = ss.getSpreadsheetTimeZone() || "America/Recife";
    const allSheets = ss.getSheets();
    const r2Sheets = allSheets.filter((s) => /^r2\\s*lote\\s*\\d+/i.test(String(s.getName() || "").trim()));
    const targetSheets = r2Sheets.length > 0 ? r2Sheets : allSheets.slice(0, 5);

    const sheetsPayload = targetSheets.map((sheet) => {
      const range = sheet.getDataRange();
      const rawValues = range ? range.getValues() : [];
      const matrix = rawValues.map((row) =>
        row.map((cell) => {
          if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
            return Utilities.formatDate(cell, tz, "yyyy-MM-dd");
          }
          return cell === null || cell === undefined ? "" : cell;
        }),
      );
      return {
        name: sheet.getName(),
        matrix,
      };
    });

    return {
      ok: true,
      kind: "sheets_matrix",
      fileId,
      fileName,
      fileUrl,
      mimeType: mime,
      versaoScript: "2.15-supabase-local-sync",
      sheets: sheetsPayload,
    };
  }

  const sizeBytes = Number(file.getSize() || 0);
  if (sizeBytes > 16 * 1024 * 1024) {
    throw apiError_(
      "O arquivo Excel no Drive excede 16 MB para leitura via Apps Script. Abra-o no Google Planilhas ou selecione o arquivo .xlsx localmente.",
      "file_too_large",
    );
  }

  const bytes = file.getBlob().getBytes();
  const base64Data = Utilities.base64Encode(bytes);
  return {
    ok: true,
    kind: "excel_base64",
    fileId,
    fileName,
    fileUrl,
    mimeType: mime,
    versaoScript: "2.15-supabase-local-sync",
    base64Data,
  };
}

function reconcileSupabaseAuthority_(spreadsheet, data, payload, _tz) {
  const now = new Date().toISOString();
  const supAreas = Array.isArray(payload && payload.areas) ? payload.areas : [];
  const supPolys = Array.isArray(payload && payload.poligonais) ? payload.poligonais : [];
  const supSelos = Array.isArray(payload && payload.selos) ? payload.selos : [];
  const supVists = Array.isArray(payload && payload.visitorias) ? payload.visitorias : [];
  const deletedSeloSet = new Set(
    [
      ...(Array.isArray(payload && payload.deletedSeloLegacyIds) ? payload.deletedSeloLegacyIds : []),
      ...(Array.isArray(payload && payload.deletedSeloIds) ? payload.deletedSeloIds : []),
    ].map((v) => String(v || "").trim()).filter(Boolean),
  );
  const deletedVistSet = new Set(
    [
      ...(Array.isArray(payload && payload.deletedVistoriaLegacyIds) ? payload.deletedVistoriaLegacyIds : []),
      ...(Array.isArray(payload && payload.deletedVistoriaIds) ? payload.deletedVistoriaIds : []),
    ].map((v) => String(v || "").trim()).filter(Boolean),
  );

  let areasCreated = 0;
  let areasUpdated = 0;
  let poligonaisCreated = 0;
  let poligonaisUpdated = 0;
  let selosCreated = 0;
  let selosUpdated = 0;
  let selosDeleted = 0;
  let visitoriasCreated = 0;
  let visitoriasUpdated = 0;
  const legacyMappings = { areas: [], poligonais: [], selos: [], visitorias: [] };

  // 1. Áreas (Supabase prevalece)
  for (const sa of supAreas) {
    const nome = String((sa && sa.nome) || "").replace(/\\s+/g, " ").trim();
    const areaKey = normalizeArea_(nome);
    if (!nome || !areaKey) continue;
    const construtora = String((sa && sa.construtora) || "").replace(/\\s+/g, " ").trim() || DEFAULT_COMPANY;
    const legId = String((sa && sa.legacy_id) || "").trim();
    const supId = String((sa && sa.id) || "").trim();

    let existing = (legId && data.areas.find((a) => String(a.id) === legId))
      || (supId && data.areas.find((a) => String(a.id) === supId))
      || data.areas.find((a) => normalizeArea_(a.nome) === areaKey);

    if (existing) {
      if (existing.nome !== nome || companyForArea_(existing) !== construtora) {
        existing.nome = nome;
        existing.construtora = construtora;
        existing.nome_normalizado = areaKey;
        existing.atualizado_em = now;
        areasUpdated += 1;
      }
    } else {
      existing = {
        id: legId || supId || Utilities.getUuid(),
        nome,
        construtora,
        nome_normalizado: areaKey,
        criado_em: now,
        atualizado_em: now,
      };
      data.areas.push(existing);
      areasCreated += 1;
    }
    if (supId && String(existing.id) !== legId) {
      legacyMappings.areas.push({ supabaseId: supId, legacyId: String(existing.id) });
    }
  }

  // 2. Poligonais (Supabase prevalece)
  for (const sp of supPolys) {
    const loc = String((sp && sp.localizacao) || "").replace(/\\s+/g, " ").trim();
    const poly = String((sp && sp.poligonal) || "").replace(/\\s+/g, " ").trim();
    const areaKey = normalizeArea_(loc);
    const polyCore = extractPolyCore_(poly) || normalizeText_(poly);
    if (!areaKey || !polyCore) continue;
    const legId = String((sp && sp.legacy_id) || "").trim();
    const supId = String((sp && sp.id) || "").trim();
    const prevRaw = sp && sp.qtd_selos_previstos;
    const prevVal = (prevRaw !== null && prevRaw !== undefined && prevRaw !== "" && Number.isFinite(Number(prevRaw)))
      ? Math.max(0, Math.round(Number(prevRaw)))
      : "";

    let existing = (legId && data.poligonais.find((p) => String(p.id) === legId))
      || (supId && data.poligonais.find((p) => String(p.id) === supId))
      || data.poligonais.find((p) =>
        normalizeArea_(p.localizacao) === areaKey
        && (extractPolyCore_(p.poligonal) || normalizeText_(p.poligonal)) === polyCore);

    if (existing) {
      const curPrev = existing.qtd_selos_previstos === null || existing.qtd_selos_previstos === undefined ? "" : existing.qtd_selos_previstos;
      const nextPrev = prevVal !== "" ? prevVal : curPrev;
      if (existing.localizacao !== loc || existing.poligonal !== poly || curPrev !== nextPrev) {
        existing.localizacao = loc;
        existing.poligonal = poly;
        existing.qtd_selos_previstos = nextPrev;
        existing.atualizado_em = now;
        poligonaisUpdated += 1;
      }
    } else {
      existing = {
        id: legId || supId || Utilities.getUuid(),
        localizacao: loc,
        poligonal: poly,
        qtd_selos_previstos: prevVal,
        criado_em: now,
        atualizado_em: now,
      };
      data.poligonais.push(existing);
      poligonaisCreated += 1;
    }
    if (supId && String(existing.id) !== legId) {
      legacyMappings.poligonais.push({ supabaseId: supId, legacyId: String(existing.id) });
    }
  }

  // 3. Selos (remove excluídos do Supabase e aplica autoridade Supabase)
  if (deletedSeloSet.size > 0) {
    const beforeLen = data.selos.length;
    data.selos = data.selos.filter((row) => !deletedSeloSet.has(String(row.id || "").trim()));
    selosDeleted = beforeLen - data.selos.length;
  }

  const sheetById = new Map();
  const sheetByComp = new Map();
  for (const row of data.selos) {
    const rid = String(row.id || "").trim();
    if (rid) sheetById.set(rid, row);
    const polyCore = extractPolyCore_(row.poligonal) || normalizeText_(row.poligonal);
    const compKey = \`\${normalizeArea_(row.localizacao)}::\${polyCore}::\${normalizeSeal_(row.numero_selo)}\`;
    if (!sheetByComp.has(compKey)) sheetByComp.set(compKey, []);
    sheetByComp.get(compKey).push(row);
  }
  const consumedIds = new Set();

  for (const ss of supSelos) {
    const loc = String((ss && ss.localizacao) || "").replace(/\\s+/g, " ").trim();
    const poly = String((ss && ss.poligonal) || "").replace(/\\s+/g, " ").trim();
    const num = String((ss && ss.numero_selo) || "").replace(/\\s+/g, " ").trim();
    const inicio = String((ss && ss.data_inicio) || "").trim();
    if (!loc || !num || !inicio) continue;
    const fim = ss && ss.data_fim ? String(ss.data_fim).trim() : null;
    const status = fim || (ss && ss.status === "finalizado") ? "finalizado" : "em_andamento";
    const pend = String((ss && ss.pendencia) || "").replace(/\\s+/g, " ").trim();
    const legId = String((ss && ss.legacy_id) || "").trim();
    const supId = String((ss && ss.id) || "").trim();

    let matched = (legId && sheetById.get(legId)) || (supId && sheetById.get(supId)) || null;
    if (matched && consumedIds.has(String(matched.id))) {
      matched = null;
    }
    if (!matched) {
      const polyCore = extractPolyCore_(poly) || normalizeText_(poly);
      const compKey = \`\${normalizeArea_(loc)}::\${polyCore}::\${normalizeSeal_(num)}\`;
      const candidates = (sheetByComp.get(compKey) || []).filter((c) => !consumedIds.has(String(c.id)));
      if (candidates.length === 1) {
        matched = candidates[0];
      } else if (candidates.length > 1) {
        matched = candidates.find((c) => c.status === status)
          || candidates.find((c) => c.data_inicio === inicio)
          || candidates[0];
      }
    }

    if (matched) {
      consumedIds.add(String(matched.id));
      const changed = matched.numero_selo !== num
        || normalizeArea_(matched.localizacao) !== normalizeArea_(loc)
        || matched.localizacao !== loc
        || matched.poligonal !== poly
        || matched.data_inicio !== inicio
        || (matched.data_fim || null) !== fim
        || matched.status !== status
        || String(matched.pendencia || "") !== pend;
      if (changed) {
        matched.numero_selo = num;
        matched.localizacao = loc;
        matched.poligonal = poly;
        matched.data_inicio = inicio;
        matched.data_fim = fim;
        matched.status = status;
        matched.pendencia = pend;
        matched.atualizado_em = now;
        selosUpdated += 1;
      }
      if (supId && String(matched.id) !== legId) {
        legacyMappings.selos.push({ supabaseId: supId, legacyId: String(matched.id) });
      }
    } else {
      const newSelo = {
        id: legId || supId || Utilities.getUuid(),
        numero_selo: num,
        localizacao: loc,
        poligonal: poly,
        data_inicio: inicio,
        data_fim: fim,
        status,
        pendencia: pend,
        criado_em: now,
        atualizado_em: now,
      };
      data.selos.push(newSelo);
      consumedIds.add(String(newSelo.id));
      selosCreated += 1;
      if (supId && String(newSelo.id) !== legId) {
        legacyMappings.selos.push({ supabaseId: supId, legacyId: String(newSelo.id) });
      }
    }
  }

  // 4. Visitorias (Supabase prevalece)
  if (deletedVistSet.size > 0) {
    data.visitorias = data.visitorias.filter((row) => !deletedVistSet.has(String(row.id || "").trim()));
  }
  for (const sv of supVists) {
    const loc = String((sv && sv.localizacao) || "").replace(/\\s+/g, " ").trim();
    const poly = String((sv && sv.poligonal) || "").replace(/\\s+/g, " ").trim();
    const dt = String((sv && sv.data_visitoria) || "").trim();
    const efetivo = Number((sv && sv.efetivo) || 0);
    if (!loc || !dt || !Number.isFinite(efetivo) || efetivo < 1) continue;
    const legId = String((sv && sv.legacy_id) || "").trim();
    const supId = String((sv && sv.id) || "").trim();

    let existing = (legId && data.visitorias.find((v) => String(v.id) === legId))
      || (supId && data.visitorias.find((v) => String(v.id) === supId))
      || data.visitorias.find((v) =>
        v.data_visitoria === dt
        && normalizeArea_(v.localizacao) === normalizeArea_(loc)
        && matchPoligonal_(v.poligonal, poly));

    if (existing) {
      if (existing.localizacao !== loc || existing.poligonal !== poly || Number(existing.efetivo) !== Math.round(efetivo)) {
        existing.localizacao = loc;
        existing.poligonal = poly;
        existing.efetivo = Math.round(efetivo);
        existing.atualizado_em = now;
        visitoriasUpdated += 1;
      }
    } else {
      existing = {
        id: legId || supId || Utilities.getUuid(),
        localizacao: loc,
        poligonal: poly,
        efetivo: Math.round(efetivo),
        data_visitoria: dt,
        criado_em: now,
        atualizado_em: now,
      };
      data.visitorias.push(existing);
      visitoriasCreated += 1;
    }
    if (supId && String(existing.id) !== legId) {
      legacyMappings.visitorias.push({ supabaseId: supId, legacyId: String(existing.id) });
    }
  }

  ensureAreasFromRecords_(spreadsheet, data);
  ensurePolygonsFromRecords_(spreadsheet, data);
  sortVisitorias_(data.visitorias);

  writeRows_(spreadsheet.getSheetByName("Áreas"), AREAS_HEADERS, data.areas);
  writeRows_(spreadsheet.getSheetByName("Poligonais"), POLIGONAIS_HEADERS, data.poligonais);
  writeRows_(spreadsheet.getSheetByName("Selos"), SELOS_HEADERS, data.selos);
  const vistSheet = spreadsheet.getSheetByName("Visitorias");
  writeRows_(vistSheet, VISITORIAS_HEADERS, data.visitorias);
  formatVisitoriasSheet_(vistSheet, data.visitorias.length);
  configureSheetProtections_(spreadsheet, data);

  const locStats = syncLocationSheets_(spreadsheet, data);
  const compStats = syncCompanySheets_(spreadsheet, data);

  return {
    ok: true,
    versaoScript: "2.15-supabase-local-sync",
    stats: {
      areasCreated,
      areasUpdated,
      poligonaisCreated,
      poligonaisUpdated,
      selosCreated,
      selosUpdated,
      selosDeleted,
      visitoriasCreated,
      visitoriasUpdated,
      locationTabsSynced: locStats.syncedTabs,
      locationTabsCreated: locStats.createdTabs,
      companyTabsSynced: compStats.syncedTabs,
    },
    legacyMappings,
  };
}

function daysBetween_(start, end) {
  const startDate = new Date(\`\${start}T00:00:00Z\`).getTime();
  const endDate = new Date(\`\${end}T00:00:00Z\`).getTime();
  return Math.round((endDate - startDate) / 86400000);
}

function apiError_(message, code, details) {
  const error = new Error(message);
  error.code = code;
  if (details) error.details = details;
  return error;
}

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function myFunction() {
  setupChecklist();
}

function autorizarDrive() {
  const res = testDriveAccess_(true);
  Logger.log(res.message + " Agora publique em Implantar > Gerenciar implantações > Editar > Versão: Nova versão > Implantar.");
  return res;
}`;
