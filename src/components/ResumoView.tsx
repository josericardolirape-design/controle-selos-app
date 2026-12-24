import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertCircle,
  AlertTriangle,
  BarChart3,
  Building2,
  CalendarClock,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  Download,
  ExternalLink,
  Filter,
  FileText,
  Link2,
  MapPin,
  Printer,
  RefreshCw,
  Search,
  Share2,
  SlidersHorizontal,
  Trash2,
  TrendingUp,
  Wrench,
  X,
} from "lucide-react";
import { computeOfflineResumo, db } from "../db/dexieDb";
import { useIsDesktop } from "../hooks/useIsDesktop";
import { getSupabaseClient } from "../lib/supabaseClient";
import { syncColunaWFromGoogleSheets } from "../services/sheetsImporter";
import { deleteOrphanServicos, reassignOrphanServicos } from "../services/orphanServicosFix";
import type {
  AreaItem,
  MoradorCpfItem,
  PoligonalItem,
  ResumoResponse,
  SeloItem,
  ServicoSeloItem,
} from "../types/checklist";
import {
  firstDayOfMonthIso,
  formatCurrencyBRL,
  formatDateBR,
  normalizeArea,
  normalizeSeal,
  normalizeText,
  todayIsoDate,
} from "../services/checklistClient";
import {
  computeControlePrazosSelos,
  computePrevisoesContrato,
  computeSelosOrcamentoResumo,
  summarizeBudgetAuditQuality,
  type SeloOrcamentoAuditado,
} from "../utils/executiveAnalytics";
import {
  DEFAULT_SELO_TETO_ORCAMENTO,
  parseBudgetCeilingValue,
  saveSharedBudgetCeilingToSupabase,
  useUniversalBudgetCeiling,
} from "../utils/budgetCeiling";
import {
  cleanupStaleMoradoresCpfDuplicates,
  loadMoradoresCpfRegistry,
} from "../services/moradoresCpfSync";
import { applyCpfUnifiedAuditPlan } from "../services/cpfUnifiedAuditService";
import {
  buildCpfUnifiedAuditPlan,
  type CpfUnifiedAuditPlan,
} from "../utils/cpfUnifiedAuditRepair";
import {
  createBudgetAuditLookupIndex,
  extractBudgetAuditLogOwners,
  extractBudgetAuditServiceCpfDigits,
  findLinkedPdfMetadata,
  getBudgetAuditOwnerMatchStatus,
  findBudgetAuditPdfUrls,
  matchBudgetAuditOwners,
} from "../utils/budgetAuditOwners";
import { buildOptimizedPdfOpenUrl } from "../utils/pdfLinks";
import {
  type PrazoPrintOption,
  type ResumoLocalizacaoItem,
  type ResumoSeloEmAndamentoItem,
  type TetoPrintOption,
} from "../utils/resumoPdf";
import { groupSealsByLocationAlpha } from "../utils/resumoData";
import { computeDurationDays } from "../utils/sealListFilter";
import { getConstrutoraTheme } from "../utils/construtoraTheme";
import { formatChecklistPoligonal } from "../utils/checklistDisplay";
import { getServicoOrigemInfo } from "../utils/servicosFinancials";
import { getItemValorFinal } from "../utils/servicosGroup";
import { ServiceUnitPriceStudyPanel } from "./resumo/ServiceUnitPriceStudyPanel";
import {
  formatPriceDerivacaoLabel,
  type PriceStudyFilter,
  type ServiceUnitPriceGroup,
  type ServiceUnitPriceStudyResult,
} from "../utils/serviceUnitPriceStudy";

interface ResumoViewProps {
  construtoras: string[];
  areas: AreaItem[];
  poligonaisPorArea?: Record<string, string[]>;
  poligonaisDetalhadas?: PoligonalItem[];
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  gasUrl?: string;
  isOnline?: boolean;
  isConnected: boolean;
  canManageDeletes?: boolean;
  syncVersion?: number;
  onOpenSetup: () => void;
  onInspectSeloServicos?: (target: {
    localizacao: string;
    poligonal: string;
    numeroSelo: string;
    servicoIds: string[];
  }) => void;
}

type ResumoSubTab = "geral" | "prazos" | "teto";
type PrazoFilter = "todos" | "em_atraso" | "dentro_do_prazo";
type TetoListFilter = "todos" | "conformes" | "acima" | "revisar";
type TetoColumnKey = "selo" | "localizacao" | "titular" | "valor" | "situacao" | "percentual" | "pdf";
type TetoColumnFilters = Partial<Record<TetoColumnKey, string[]>>;
type TetoColumnSort = { key: TetoColumnKey; direction: "asc" | "desc" } | null;

const LIST_PAGE_SIZE = 25;

function formatDurationEstimate(days: number): string {
  if (days <= 0) return "Concluído";
  if (days === 1) return "~1 dia";
  if (days < 45) return `~${days} dias`;
  const months = (days / 30).toLocaleString("pt-BR", {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  });
  return `~${days} dias (${months} meses)`;
}

function maskCpf(value: string): string {
  const digits = String(value || "").replace(/\D/g, "");
  return digits.length === 11 ? `***.***.***-${digits.slice(-2)}` : "CPF incompleto";
}

export const ResumoView: React.FC<ResumoViewProps> = ({
  construtoras,
  areas,
  poligonaisPorArea = {},
  poligonaisDetalhadas = [],
  selosEmAndamento,
  selosTodos,
  gasUrl,
  isOnline = true,
  isConnected,
  canManageDeletes = true,
  syncVersion = 0,
  onOpenSetup,
  onInspectSeloServicos,
}) => {
  const isDesktop = useIsDesktop();
  const [inicio, setInicio] = useState(firstDayOfMonthIso);
  const [fim, setFim] = useState(todayIsoDate);
  const [construtora, setConstrutora] = useState("");
  const [localizacao, setLocalizacao] = useState("");
  const [data, setData] = useState<ResumoResponse | null>(null);
  const [allSelosCache, setAllSelosCache] = useState<SeloItem[]>([]);
  const [allServicosCache, setAllServicosCache] = useState<ServicoSeloItem[]>([]);
  const [allMoradoresCpfCache, setAllMoradoresCpfCache] = useState<MoradorCpfItem[]>([]);
  const [servicosTetoLoaded, setServicosTetoLoaded] = useState(false);
  const [loadingServicosTeto, setLoadingServicosTeto] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [pdfFeedback, setPdfFeedback] = useState<string | null>(null);
  const [exportingPdf, setExportingPdf] = useState(false);
  const [cleaningDuplicateCpfs, setCleaningDuplicateCpfs] = useState(false);
  const [confirmRemoveServiceOwner, setConfirmRemoveServiceOwner] = useState<{
    auditKey: string;
    ownerNorm: string;
  } | null>(null);
  const [removingServiceOwnerKey, setRemovingServiceOwnerKey] = useState<string | null>(null);
  const [cpfAuditPlan, setCpfAuditPlan] = useState<CpfUnifiedAuditPlan | null>(null);
  const [applyingCpfAudit, setApplyingCpfAudit] = useState(false);

  // Filtros recolhíveis no celular para liberar visão imediata dos KPIs
  const [filtersExpanded, setFiltersExpanded] = useState(false);
  const showFilterBody = isDesktop || filtersExpanded;

  // Paginação progressiva para listas longas
  const [visibleEmAndamentoGroupsCount, setVisibleEmAndamentoGroupsCount] = useState(12);
  const [visibleFinalizadosGroupsCount, setVisibleFinalizadosGroupsCount] = useState(12);
  const [visiblePrazosCount, setVisiblePrazosCount] = useState(LIST_PAGE_SIZE);
  const [visibleTetoCount, setVisibleTetoCount] = useState(LIST_PAGE_SIZE);

  // Navegação em sub-abas limpas (2 no celular, 3 no PC)
  const [subTab, setSubTab] = useState<ResumoSubTab>("geral");
  const [prazoFilter, setPrazoFilter] = useState<PrazoFilter>("todos");
  const [printPrazoOption, setPrintPrazoOption] = useState<PrazoPrintOption>("todos");
  const [printIncluirPrevisoes, setPrintIncluirPrevisoes] = useState(true);
  const [tetoListFilter, setTetoListFilter] = useState<TetoListFilter>("acima");
  const [printTetoOption, setPrintTetoOption] = useState<TetoPrintOption>("todos");
  const [searchTeto, setSearchTeto] = useState("");
  const [tetoColumnFilters, setTetoColumnFilters] = useState<TetoColumnFilters>({});
  const [tetoColumnSort, setTetoColumnSort] = useState<TetoColumnSort>(null);
  const [openTetoColumnFilter, setOpenTetoColumnFilter] = useState<TetoColumnKey | null>(null);
  const [tetoColumnFilterSearch, setTetoColumnFilterSearch] = useState("");
  const [priceStudyPrintPayload, setPriceStudyPrintPayload] = useState<{
    study: ServiceUnitPriceStudyResult;
    grupos: ServiceUnitPriceGroup[];
    statusFilter: PriceStudyFilter;
    searchTerm: string;
  } | null>(null);

  const [budgetCeiling, setBudgetCeiling] = useUniversalBudgetCeiling();
  const [ceilingInput, setCeilingInput] = useState(() =>
    String(budgetCeiling).replace(".", ","),
  );
  const [savingCeiling, setSavingCeiling] = useState(false);
  const [ceilingFeedback, setCeilingFeedback] = useState<{
    type: "success" | "warning" | "error";
    text: string;
  } | null>(null);

  useEffect(() => {
    setCeilingInput(
      budgetCeiling.toLocaleString("pt-BR", {
        minimumFractionDigits: Number.isInteger(budgetCeiling) ? 0 : 2,
        maximumFractionDigits: 2,
      }),
    );
  }, [budgetCeiling]);

  const handleApplyBudgetCeiling = async (targetRaw?: number) => {
    const parsed =
      typeof targetRaw === "number" ? targetRaw : parseBudgetCeilingValue(ceilingInput);
    if (parsed === null || parsed <= 0) {
      setCeilingFeedback({
        type: "error",
        text: "Informe um valor válido maior que zero (ex.: 16.200 ou 17.500,00).",
      });
      return;
    }
    const saved = setBudgetCeiling(parsed);
    setSavingCeiling(true);
    setCeilingFeedback(null);
    try {
      const client = isOnline ? getSupabaseClient() : null;
      const remote = await saveSharedBudgetCeilingToSupabase(client, saved);
      if (remote.ok) {
        setCeilingFeedback({
          type: "success",
          text: `Teto universal atualizado para ${formatCurrencyBRL(saved)} em todo o aplicativo e salvo no Supabase.`,
        });
      } else if (remote.reason === "forbidden") {
        setCeilingFeedback({
          type: "warning",
          text: `Teto aplicado apenas neste dispositivo (${formatCurrencyBRL(saved)}). Somente administradores podem alterar o teto compartilhado no Supabase.`,
        });
      } else if (remote.reason === "offline") {
        setCeilingFeedback({
          type: "warning",
          text: `Teto salvo localmente (${formatCurrencyBRL(saved)}) e colocado na fila pendente. Ele será enviado ao Supabase automaticamente na próxima sincronização.`,
        });
      } else {
        setCeilingFeedback({
          type: "warning",
          text: `Teto salvo localmente (${formatCurrencyBRL(saved)}) e mantido como pendente para reenvio automático ao Supabase${remote.errorMessage ? ` (${remote.errorMessage})` : ""}.`,
        });
      }
    } finally {
      setSavingCeiling(false);
    }
  };

  // Sincronização direta da Coluna W da planilha (PC apenas)
  const [syncingColW, setSyncingColW] = useState(false);
  const [colWProgress, setColWProgress] = useState("");
  const [colWMessage, setColWMessage] = useState<{
    type: "success" | "warning" | "error";
    text: string;
  } | null>(null);
  const autoSyncedColWRef = useRef(false);

  // Inspetor e correção de itens sem localização no Teto Orçamentário
  const [inspectingAuditGroup, setInspectingAuditGroup] = useState<SeloOrcamentoAuditado | null>(
    null,
  );
  const [selectedOrphanIds, setSelectedOrphanIds] = useState<Set<string>>(new Set());
  const [fixLocalizacao, setFixLocalizacao] = useState("");
  const [fixPoligonal, setFixPoligonal] = useState("");
  const [fixProprietario, setFixProprietario] = useState("");
  const [fixingOrphans, setFixingOrphans] = useState(false);
  const [confirmDeleteOrphans, setConfirmDeleteOrphans] = useState(false);
  const [orphanActionMsg, setOrphanActionMsg] = useState<{
    type: "success" | "warning" | "error";
    text: string;
  } | null>(null);

  // Garante que no celular a aba de valores nunca seja exibida
  const activeSubTab: ResumoSubTab = !isDesktop && subTab === "teto" ? "geral" : subTab;
  const hasResumoFilter = Boolean(construtora.trim() || localizacao.trim());

  const localizacoesDisponiveis = useMemo(() => {
    const targetComp = construtora ? normalizeText(construtora) : "";
    const seen = new Map<string, string>();
    for (const a of areas) {
      if (targetComp && normalizeText(a.construtora) !== targetComp) continue;
      const key = normalizeArea(a.nome);
      if (key && !seen.has(key)) seen.set(key, a.nome);
    }
    return Array.from(seen.values()).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { sensitivity: "base" }),
    );
  }, [areas, construtora]);

  useEffect(() => {
    if (!localizacao) return;
    const stillValid = localizacoesDisponiveis.some(
      (loc) => normalizeArea(loc) === normalizeArea(localizacao),
    );
    if (!stillValid) {
      setLocalizacao("");
    }
  }, [localizacoesDisponiveis, localizacao]);

  useEffect(() => {
    setVisibleEmAndamentoGroupsCount(12);
    setVisibleFinalizadosGroupsCount(12);
  }, [inicio, fim, construtora, localizacao, syncVersion]);

  useEffect(() => {
    setVisiblePrazosCount(LIST_PAGE_SIZE);
  }, [prazoFilter, construtora, localizacao, syncVersion]);

  useEffect(() => {
    setVisibleTetoCount(LIST_PAGE_SIZE);
  }, [tetoListFilter, searchTeto, tetoColumnFilters, tetoColumnSort, construtora, localizacao, syncVersion]);

  const loadResumo = useCallback(async () => {
    setLoading(true);
    setError("");
    try {
      const [res, selosDexie] = await Promise.all([
        computeOfflineResumo(db, {
          inicio: hasResumoFilter ? "2000-01-01" : inicio,
          fim: hasResumoFilter ? todayIsoDate() : fim,
          construtora: construtora || undefined,
          localizacao: localizacao || undefined,
        }),
        db.selos.filter((s) => !s.deleted_at).toArray(),
      ]);
      setData(res);
      setAllSelosCache(selosDexie);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Erro ao calcular resumo local.");
    } finally {
      setLoading(false);
    }
  }, [inicio, fim, construtora, localizacao, hasResumoFilter]);

  const loadServicosTeto = useCallback(async () => {
    if (!isDesktop || activeSubTab !== "teto") {
      setAllServicosCache([]);
      setAllMoradoresCpfCache([]);
      setServicosTetoLoaded(false);
      return;
    }
    setLoadingServicosTeto(true);
    try {
      const [servicosDexie, moradoresDexie] = await Promise.all([
        db.servicos_selos.toArray(),
        db.moradores_cpf.toArray(),
      ]);
      setAllServicosCache(servicosDexie);
      setAllMoradoresCpfCache(moradoresDexie);
      setServicosTetoLoaded(true);
      const supabase = getSupabaseClient();
      if (isOnline && supabase) {
        loadMoradoresCpfRegistry({ supabase, preferRemote: true })
          .then((res) => {
            if (Array.isArray(res.items) && res.items.length > 0) {
              setAllMoradoresCpfCache(res.items);
            }
          })
          .catch(() => {
            // Mantém cache local de Dexie em caso de falha de rede
          });
      }
    } finally {
      setLoadingServicosTeto(false);
    }
  }, [isDesktop, activeSubTab, isOnline]);

  useEffect(() => {
    void loadResumo();
  }, [loadResumo, areas, selosEmAndamento, syncVersion]);

  useEffect(() => {
    void loadServicosTeto();
  }, [loadServicosTeto, syncVersion]);

  const selosAtivos = useMemo(
    () => (allSelosCache.length > 0 ? allSelosCache : selosTodos || selosEmAndamento),
    [allSelosCache, selosTodos, selosEmAndamento],
  );
  const formatDecimal = (value: number | null | undefined, digits = 2) => {
    if (value === null || value === undefined || Number.isNaN(value)) return "—";
    return value.toLocaleString("pt-BR", {
      minimumFractionDigits: digits,
      maximumFractionDigits: digits,
    });
  };

  const totalEmAndamento = useMemo(() => {
    if (!construtora) {
      return selosEmAndamento.filter((s) => s.status === "em_andamento").length;
    }
    const targetComp = normalizeText(construtora);
    const compByArea = new Map<string, string>();
    areas.forEach((a) => compByArea.set(normalizeArea(a.nome), normalizeText(a.construtora)));
    return selosEmAndamento.filter(
      (s) =>
        s.status === "em_andamento" &&
        compByArea.get(normalizeArea(s.localizacao)) === targetComp,
    ).length;
  }, [selosEmAndamento, areas, construtora]);

  const resumoPorLocalizacao = useMemo<ResumoLocalizacaoItem[]>(() => {
    if (!data) return [];

    const areaByKey = new Map<string, AreaItem>();
    areas.forEach((a) => areaByKey.set(normalizeArea(a.nome), a));

    const groups = new Map<
      string,
      {
        localizacao: string;
        construtora: string;
        finalizados: number;
        somaDias: number;
        emAndamento: number;
        poligonais: Set<string>;
      }
    >();

    const ensureGroup = (locName: string, compName: string) => {
      const key = normalizeArea(locName);
      let entry = groups.get(key);
      if (!entry) {
        const matchedArea = areaByKey.get(key);
        entry = {
          localizacao: matchedArea?.nome || locName,
          construtora: compName || matchedArea?.construtora || "Sem construtora",
          finalizados: 0,
          somaDias: 0,
          emAndamento: 0,
          poligonais: new Set<string>(),
        };
        groups.set(key, entry);
      }
      return entry;
    };

    data.finalizados.forEach((item) => {
      const entry = ensureGroup(item.localizacao, item.construtora);
      entry.finalizados += 1;
      entry.somaDias += Number(item.duracao_dias) || 0;
      if (item.poligonal !== undefined && item.poligonal !== null && String(item.poligonal).trim()) {
        entry.poligonais.add(String(item.poligonal).trim());
      }
    });

    const targetComp = construtora ? normalizeText(construtora) : "";
    const targetLoc = localizacao ? normalizeArea(localizacao) : "";
    selosEmAndamento.forEach((selo) => {
      if (selo.status !== "em_andamento") return;
      const area = areaByKey.get(normalizeArea(selo.localizacao));
      const compName = area?.construtora || "Sem construtora";
      if (targetComp && normalizeText(compName) !== targetComp) return;
      if (targetLoc && normalizeArea(selo.localizacao) !== targetLoc) return;
      const entry = ensureGroup(selo.localizacao, compName);
      entry.emAndamento += 1;
      if (selo.poligonal) {
        entry.poligonais.add(String(selo.poligonal).trim());
      }
    });

    const previstosByArea = new Map<string, number>();
    for (const p of poligonaisDetalhadas) {
      if (
        p.qtd_selos_previstos === null ||
        p.qtd_selos_previstos === undefined ||
        !Number.isFinite(Number(p.qtd_selos_previstos))
      ) {
        continue;
      }
      const key = normalizeArea(p.localizacao);
      previstosByArea.set(
        key,
        (previstosByArea.get(key) || 0) + Math.max(0, Math.round(Number(p.qtd_selos_previstos))),
      );
    }

    return Array.from(groups.values())
      .map((g) => {
        const key = normalizeArea(g.localizacao);
        const previstos = previstosByArea.has(key) ? previstosByArea.get(key)! : null;
        return {
          localizacao: g.localizacao,
          construtora: g.construtora,
          finalizados: g.finalizados,
          previstos,
          mediaDias: g.finalizados > 0 ? g.somaDias / g.finalizados : null,
          emAndamento: g.emAndamento,
          poligonais: Array.from(g.poligonais).sort((a, b) =>
            a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
          ),
        };
      })
      .sort(
        (a, b) =>
          b.finalizados - a.finalizados ||
          b.emAndamento - a.emAndamento ||
          a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" }),
      );
  }, [data, areas, poligonaisDetalhadas, selosEmAndamento, construtora, localizacao]);

  const emAndamentoDetalhados = useMemo<ResumoSeloEmAndamentoItem[]>(() => {
    const areaByKey = new Map<string, AreaItem>();
    areas.forEach((a) => areaByKey.set(normalizeArea(a.nome), a));
    const targetComp = construtora ? normalizeText(construtora) : "";
    const targetLoc = localizacao ? normalizeArea(localizacao) : "";
    const todayIso = todayIsoDate();

    const list: ResumoSeloEmAndamentoItem[] = [];
    for (const selo of selosEmAndamento) {
      if (selo.status !== "em_andamento" || selo.deleted_at) continue;
      const area = areaByKey.get(normalizeArea(selo.localizacao));
      const compName = area?.construtora || "Sem construtora";
      const locName = area?.nome || selo.localizacao;
      if (targetComp && normalizeText(compName) !== targetComp) continue;
      if (targetLoc && normalizeArea(locName) !== targetLoc) continue;

      list.push({
        numero_selo: selo.numero_selo,
        construtora: compName,
        localizacao: locName,
        poligonal: selo.poligonal,
        data_inicio: selo.data_inicio,
        dias_em_andamento: computeDurationDays(selo.data_inicio, todayIso),
      });
    }
    return list;
  }, [selosEmAndamento, areas, construtora, localizacao]);

  const emAndamentoAgrupados = useMemo(
    () => groupSealsByLocationAlpha(emAndamentoDetalhados),
    [emAndamentoDetalhados],
  );

  const finalizadosAgrupados = useMemo(
    () => groupSealsByLocationAlpha(data?.finalizados || []),
    [data],
  );

  // Auditoria de teto orçamentário (exclusivo PC)
  const orcamentoResumo = useMemo(() => {
    if (!isDesktop) return null;
    return computeSelosOrcamentoResumo({
      servicos: allServicosCache,
      selos: selosAtivos,
      areas,
      moradoresCpf: allMoradoresCpfCache,
      construtora: construtora || undefined,
      localizacao: localizacao || undefined,
      teto: budgetCeiling,
    });
  }, [
    isDesktop,
    allServicosCache,
    selosAtivos,
    areas,
    allMoradoresCpfCache,
    construtora,
    localizacao,
    budgetCeiling,
  ]);

  const budgetAuditQuality = useMemo(
    () => summarizeBudgetAuditQuality(orcamentoResumo?.todosAuditados || []),
    [orcamentoResumo],
  );

  const budgetAuditIndex = useMemo(
    () =>
      isDesktop
        ? createBudgetAuditLookupIndex(
            allServicosCache,
            selosAtivos,
            allMoradoresCpfCache,
          )
        : undefined,
    [isDesktop, allServicosCache, selosAtivos, allMoradoresCpfCache],
  );

  const auditPdfUrlByKey = useMemo(() => {
    const urls = new Map<string, string>();
    if (!budgetAuditIndex) return urls;
    for (const item of orcamentoResumo?.todosAuditados || []) {
      const pdfUrl = findBudgetAuditPdfUrls(
        item,
        allServicosCache,
        selosAtivos,
        allMoradoresCpfCache,
        budgetAuditIndex,
      )[0];
      if (pdfUrl) urls.set(item.key, pdfUrl);
    }
    return urls;
  }, [allMoradoresCpfCache, allServicosCache, budgetAuditIndex, orcamentoResumo, selosAtivos]);

  const staleOwnerCleanupTargets = useMemo(() => {
    const targets: Array<{
      auditKey: string;
      numeroSelo: string;
      localizacao: string;
      keep: MoradorCpfItem;
      removeItems: MoradorCpfItem[];
    }> = [];
    if (!orcamentoResumo || !budgetAuditIndex || allMoradoresCpfCache.length === 0) return targets;

    for (const item of orcamentoResumo.todosAuditados) {
      const auditServices = (item.servicoIds || [])
        .map((id) => budgetAuditIndex.serviceById.get(id))
        .filter((service): service is ServicoSeloItem => Boolean(service));
      const serviceOwners = Array.from(
        new Set(
          [
            ...auditServices.map((s) => normalizeArea(String(s.proprietario || ""))),
            normalizeArea(String(item.proprietario || "")),
          ].filter(Boolean),
        ),
      );
      if (serviceOwners.length !== 1) continue;

      const auditOwners = matchBudgetAuditOwners(
        item,
        auditServices,
        selosAtivos,
        allMoradoresCpfCache,
        budgetAuditIndex,
      );
      if (auditOwners.length <= 1) continue;

      const matching = auditOwners.filter(
        (owner) => normalizeArea(owner.proprietario) === serviceOwners[0],
      );
      const nonMatching = auditOwners.filter(
        (owner) => normalizeArea(owner.proprietario) !== serviceOwners[0],
      );
      if (matching.length >= 1 && nonMatching.length >= 1) {
        const keep =
          matching.sort(
            (a, b) =>
              String(b.pdf_url || "").length - String(a.pdf_url || "").length ||
              String(b.cpf_digits || "").length - String(a.cpf_digits || "").length,
          )[0];
        targets.push({
          auditKey: item.key,
          numeroSelo: item.numeroSelo,
          localizacao: item.localizacao,
          keep,
          removeItems: nonMatching,
        });
      }
    }
    return targets;
  }, [allMoradoresCpfCache, budgetAuditIndex, orcamentoResumo, selosAtivos]);

  const staleOwnerCleanupByKey = useMemo(() => {
    const map = new Map<string, (typeof staleOwnerCleanupTargets)[number]>();
    for (const t of staleOwnerCleanupTargets) map.set(t.auditKey, t);
    return map;
  }, [staleOwnerCleanupTargets]);

  const handleCleanupDuplicateCpfs = useCallback(
    async (targetsToClean: typeof staleOwnerCleanupTargets) => {
      if (targetsToClean.length === 0 || cleaningDuplicateCpfs) return;
      setCleaningDuplicateCpfs(true);
      setError("");
      setPdfFeedback(null);
      try {
        const supabase = isOnline ? getSupabaseClient() : null;
        const res = await cleanupStaleMoradoresCpfDuplicates({
          supabase,
          groups: targetsToClean.map((t) => ({ keep: t.keep, removeItems: t.removeItems })),
        });
        if (res.error) {
          setError(`Não foi possível limpar CPFs duplicados: ${res.error}`);
          return;
        }
        const deletedSet = new Set(res.deletedIds);
        const updatedMap = new Map(res.updatedKeepItems.map((u) => [u.id, u]));
        setAllMoradoresCpfCache((prev) =>
          prev
            .filter((row) => !deletedSet.has(row.id))
            .map((row) => updatedMap.get(row.id) || row),
        );
        setPdfFeedback(
          `${res.deletedIds.length} registro(s) duplicado(s) de CPF removido(s) mantendo o titular correto dos serviços.`,
        );
        window.setTimeout(() => setPdfFeedback(null), 6000);
      } catch (err) {
        setError(
          err instanceof Error ? err.message : "Falha ao limpar CPFs duplicados.",
        );
      } finally {
        setCleaningDuplicateCpfs(false);
      }
    },
    [cleaningDuplicateCpfs, isOnline],
  );

  const handleRunUnifiedCpfAudit = useCallback(() => {
    setError("");
    setPdfFeedback(null);
    const plan = buildCpfUnifiedAuditPlan({
      servicos: allServicosCache,
      moradoresCpf: allMoradoresCpfCache,
      selos: selosAtivos,
      areas,
    });
    setCpfAuditPlan(plan);
  }, [allMoradoresCpfCache, allServicosCache, areas, selosAtivos]);

  const handleApplyUnifiedCpfAudit = useCallback(async () => {
    if (!cpfAuditPlan || cpfAuditPlan.totalAcoes === 0 || applyingCpfAudit) return;
    setApplyingCpfAudit(true);
    setError("");
    setPdfFeedback(null);
    try {
      const supabase = isOnline ? getSupabaseClient() : null;
      const res = await applyCpfUnifiedAuditPlan({
        supabase,
        plan: cpfAuditPlan,
        canDeleteServices: canManageDeletes,
      });
      if (res.updatedMoradores.length > 0 || res.deletedMoradorIds.length > 0) {
        const deletedSet = new Set(res.deletedMoradorIds);
        const updatedMap = new Map(res.updatedMoradores.map((m) => [m.id, m]));
        setAllMoradoresCpfCache((prev) =>
          prev
            .filter((row) => !deletedSet.has(row.id))
            .map((row) => updatedMap.get(row.id) || row),
        );
      }
      if (res.deletedServicoIds.length > 0 || res.relinkedServicosMap.size > 0) {
        const deletedServicosSet = new Set(res.deletedServicoIds);
        setAllServicosCache((prev) =>
          prev
            .filter((srv) => !srv.id || !deletedServicosSet.has(srv.id))
            .map((srv) => {
              const nextSeloId = srv.id ? res.relinkedServicosMap.get(srv.id) : undefined;
              return nextSeloId ? { ...srv, selo_id: nextSeloId } : srv;
            }),
        );
      }
      if (res.clearedSeloPdfIds.length > 0) {
        const clearedSet = new Set(res.clearedSeloPdfIds);
        setAllSelosCache((prev) =>
          prev.map((s) => (clearedSet.has(s.id) ? { ...s, laudo_pdf_url: "" } : s)),
        );
      }
      const totalApplied =
        res.updatedMoradores.length +
        res.deletedMoradorIds.length +
        res.deletedServicoIds.length +
        res.relinkedServicosMap.size +
        res.clearedSeloPdfIds.length;
      if (res.warnings.length > 0) {
        setError(res.warnings[0]);
      } else {
        setPdfFeedback(
          `Auditoria única CPF aplicada (${totalApplied} ajuste(s)): vínculos de PDF, Excel e CPF atualizados${res.remoteSynced ? " no Supabase." : " localmente."}`,
        );
        window.setTimeout(() => setPdfFeedback(null), 7000);
      }
      setCpfAuditPlan(null);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "Falha ao aplicar a auditoria única de CPF.",
      );
    } finally {
      setApplyingCpfAudit(false);
    }
  }, [applyingCpfAudit, canManageDeletes, cpfAuditPlan, isOnline]);

  const handleRemoveServiceOwnerItems = useCallback(
    async (auditKey: string, ownerNorm: string, ownerLabel: string, itemsToDelete: ServicoSeloItem[]) => {
      if (itemsToDelete.length === 0 || removingServiceOwnerKey) return;
      const opKey = `${auditKey}::${ownerNorm}`;
      setRemovingServiceOwnerKey(opKey);
      setError("");
      setPdfFeedback(null);
      try {
        const supabase = isOnline ? getSupabaseClient() : null;
        const res = await deleteOrphanServicos({ supabase, items: itemsToDelete }, db);
        if (res.failedCount > 0) {
          setError(
            res.errors[0] ||
              "Não foi possível remover os serviços deste titular no Supabase (verifique se você é administrador).",
          );
          return;
        }
        const removedIds = new Set(
          itemsToDelete.map((i) => i.id).filter((id): id is string => Boolean(id)),
        );
        setAllServicosCache((prev) => prev.filter((s) => !s.id || !removedIds.has(s.id)));
        setConfirmRemoveServiceOwner(null);
        setPdfFeedback(
          `${res.deletedCount} item(ns) de "${ownerLabel}" removido(s). Totais e divergência do selo recalculados.`,
        );
        window.setTimeout(() => setPdfFeedback(null), 6000);
      } catch (err) {
        setError(
          err instanceof Error ? err.message : "Falha ao remover serviços do titular duplicado.",
        );
      } finally {
        setRemovingServiceOwnerKey(null);
      }
    },
    [isOnline, removingServiceOwnerKey],
  );

  const filterOrcamentoList = useCallback(
    (mode: TetoListFilter) => {
      if (!orcamentoResumo) return [];
      const baseList =
        mode === "acima"
          ? orcamentoResumo.selosAcimaTeto
          : mode === "conformes"
            ? orcamentoResumo.selosConformes
            : mode === "revisar"
              ? orcamentoResumo.todosAuditados.filter(
                  (item) =>
                    (item.duplicatasIgnoradas ?? 0) > 0 ||
                    Boolean(item.divergenciaColW) ||
                    Boolean(item.origensMixtas) ||
                    typeof item.valorColWTotal !== "number" ||
                    (item.linhasImportadasSemW ?? 0) > 0,
                )
              : orcamentoResumo.todosAuditados;
      const term = normalizeText(searchTeto);
      if (!term) return baseList;
      return baseList.filter(
        (item) =>
          normalizeText(item.numeroSelo).includes(term) ||
          normalizeArea(item.localizacao).includes(normalizeArea(term)) ||
          normalizeText(item.poligonal).includes(term) ||
          normalizeText(item.proprietario).includes(term) ||
          normalizeText(item.construtora).includes(term),
      );
    },
    [orcamentoResumo, searchTeto],
  );

  const selosOrcamentoBase = useMemo(
    () => filterOrcamentoList(tetoListFilter),
    [filterOrcamentoList, tetoListFilter],
  );

  const getTetoColumnValue = useCallback(
    (item: SeloOrcamentoAuditado, key: TetoColumnKey): string => {
      switch (key) {
        case "selo":
          return item.numeroSelo || "—";
        case "localizacao":
          return `${item.localizacao || "Localização não informada"} · Poligonal ${item.poligonal || "—"}`;
        case "titular":
          return item.proprietario || "Titular não informado";
        case "valor":
          return formatCurrencyBRL(item.valorFinalTotal);
        case "situacao":
          return (item.linhasImportadasSemW ?? 0) > 0
            ? "W pendente"
            : item.isAcima
              ? "Acima do teto"
              : "Conforme";
        case "percentual":
          return (item.linhasImportadasSemW ?? 0) > 0
            ? "W pendente"
            : `${formatDecimal(item.percentualTeto, 1)}%`;
        case "pdf":
          return auditPdfUrlByKey.get(item.key) ? "PDF vinculado" : "PDF não vinculado";
      }
    },
    [auditPdfUrlByKey],
  );

  const selosOrcamentoFiltrados = useMemo(() => {
    let result = selosOrcamentoBase.filter((item) =>
      (Object.entries(tetoColumnFilters) as Array<[TetoColumnKey, string[] | undefined]>).every(
        ([key, selected]) => !selected || selected.includes(getTetoColumnValue(item, key)),
      ),
    );
    if (tetoColumnSort) {
      const { key, direction } = tetoColumnSort;
      result = [...result].sort((a, b) => {
        const aValue = getTetoColumnValue(a, key);
        const bValue = getTetoColumnValue(b, key);
        let compared = 0;
        if (key === "valor") compared = a.valorFinalTotal - b.valorFinalTotal;
        else if (key === "percentual") compared = a.percentualTeto - b.percentualTeto;
        else {
          compared = aValue.localeCompare(bValue, "pt-BR", {
            numeric: true,
            sensitivity: "base",
          });
        }
        return direction === "asc" ? compared : -compared;
      });
    }
    return result;
  }, [selosOrcamentoBase, tetoColumnFilters, tetoColumnSort, getTetoColumnValue]);

  const toggleTetoColumnFilterValue = useCallback(
    (key: TetoColumnKey, value: string, allValues: string[]) => {
      setTetoColumnFilters((current) => {
        const currentSelected = current[key];
        const nextSelected = new Set(currentSelected ?? allValues);
        if (nextSelected.has(value)) nextSelected.delete(value);
        else nextSelected.add(value);
        const next = { ...current };
        if (nextSelected.size === 0 || nextSelected.size === allValues.length) delete next[key];
        else next[key] = Array.from(nextSelected);
        return next;
      });
    },
    [],
  );

  const renderTetoColumnHeader = (
    key: TetoColumnKey,
    label: string,
    alignRight = false,
  ) => {
    const allValues = Array.from(new Set(selosOrcamentoBase.map((item) => getTetoColumnValue(item, key))))
      .sort((a, b) => a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }));
    const selected = tetoColumnFilters[key];
    const checkedCount = selected?.length ?? allValues.length;
    const visibleValues = allValues.filter((value) =>
      normalizeText(value).includes(normalizeText(tetoColumnFilterSearch)),
    );
    const isOpen = openTetoColumnFilter === key;
    return (
      <th
        key={key}
        className={`relative py-2.5 px-3 ${alignRight ? "text-right" : "text-left"}`}
      >
        <div className={`flex items-center gap-1.5 ${alignRight ? "justify-end" : "justify-start"}`}>
          <span>{label}</span>
          <button
            type="button"
            onClick={() => {
              setTetoColumnFilterSearch("");
              setOpenTetoColumnFilter((current) => (current === key ? null : key));
            }}
            className={`inline-flex h-6 w-6 items-center justify-center rounded hover:bg-slate-100 ${selected ? "text-rose-700" : "text-slate-400"}`}
            aria-label={`Filtrar coluna ${label}`}
            aria-expanded={isOpen}
            title={selected ? `${checkedCount} valor(es) selecionado(s)` : `Filtrar ${label}`}
          >
            <Filter className="h-3.5 w-3.5" />
          </button>
        </div>
        {isOpen && (
          <div className="absolute left-1 top-full z-30 mt-1 w-64 rounded-xl border border-slate-200 bg-white p-2.5 text-left text-xs font-normal text-slate-700 shadow-xl">
            <div className="mb-2 flex items-center justify-between gap-2">
              <span className="font-bold text-slate-900">Filtrar {label}</span>
              <button
                type="button"
                onClick={() => setOpenTetoColumnFilter(null)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
                aria-label="Fechar filtro"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
            <div className="mb-2 grid grid-cols-2 gap-1">
              <button
                type="button"
                onClick={() => setTetoColumnSort({ key, direction: "asc" })}
                className={`rounded-md border px-2 py-1.5 text-left hover:bg-slate-50 ${tetoColumnSort?.key === key && tetoColumnSort.direction === "asc" ? "border-rose-300 bg-rose-50 text-rose-800" : "border-slate-200"}`}
              >
                A → Z / Menor
              </button>
              <button
                type="button"
                onClick={() => setTetoColumnSort({ key, direction: "desc" })}
                className={`rounded-md border px-2 py-1.5 text-left hover:bg-slate-50 ${tetoColumnSort?.key === key && tetoColumnSort.direction === "desc" ? "border-rose-300 bg-rose-50 text-rose-800" : "border-slate-200"}`}
              >
                Z → A / Maior
              </button>
            </div>
            <input
              type="search"
              value={tetoColumnFilterSearch}
              onChange={(event) => setTetoColumnFilterSearch(event.target.value)}
              placeholder="Pesquisar valores..."
              className="mb-2 min-h-8 w-full rounded-md border border-slate-200 px-2.5 text-xs outline-none focus:border-rose-400"
            />
            <div className="mb-1 flex items-center justify-between border-b border-slate-100 pb-1.5">
              <span className="text-[10px] text-slate-500">{checkedCount} de {allValues.length} marcados</span>
              <button
                type="button"
                onClick={() => setTetoColumnFilters((current) => {
                  const next = { ...current };
                  delete next[key];
                  return next;
                })}
                className="text-[10px] font-semibold text-rose-700 hover:underline"
              >
                Selecionar todos
              </button>
            </div>
            <div className="max-h-52 overflow-y-auto py-1">
              {visibleValues.map((value) => {
                const checked = !selected || selected.includes(value);
                return (
                  <label key={value} className="flex cursor-pointer items-center gap-2 rounded px-1.5 py-1 hover:bg-slate-50">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleTetoColumnFilterValue(key, value, allValues)}
                      className="h-3.5 w-3.5 accent-rose-600"
                    />
                    <span className="truncate" title={value}>{value}</span>
                  </label>
                );
              })}
              {visibleValues.length === 0 && <p className="px-1.5 py-2 text-slate-500">Nenhum valor encontrado.</p>}
            </div>
          </div>
        )}
      </th>
    );
  };

  const activeTetoColumnFilterCount = Object.keys(tetoColumnFilters).length;

  const selosOrcamentoParaImpressao = useMemo(
    () => filterOrcamentoList(printTetoOption),
    [filterOrcamentoList, printTetoOption],
  );

  const previsoesContrato = useMemo(() => {
    if (!isDesktop) return null;
    return computePrevisoesContrato({
      areas,
      poligonais: poligonaisDetalhadas,
      selos: selosAtivos,
      construtora: construtora || undefined,
      localizacao: localizacao || undefined,
    });
  }, [isDesktop, areas, poligonaisDetalhadas, selosAtivos, construtora, localizacao]);

  const controlePrazos = useMemo(
    () =>
      computeControlePrazosSelos({
        areas,
        selos: selosAtivos,
        construtora: construtora || undefined,
        localizacao: localizacao || undefined,
      }),
    [areas, selosAtivos, construtora, localizacao],
  );

  const prazosFiltrados = useMemo(() => {
    if (prazoFilter === "todos") return controlePrazos.itens;
    return controlePrazos.itens.filter((i) => i.statusPrazo === prazoFilter);
  }, [controlePrazos.itens, prazoFilter]);

  const prazosParaImpressao = useMemo(() => {
    if (printPrazoOption === "todos") return controlePrazos.itens;
    return controlePrazos.itens.filter((i) => i.statusPrazo === printPrazoOption);
  }, [controlePrazos.itens, printPrazoOption]);

  const handleSyncColunaW = useCallback(
    async (onlyMissing = true) => {
      if (syncingColW || !isOnline) return;
      setSyncingColW(true);
      setColWMessage(null);
      setColWProgress(
        onlyMissing
          ? "Conferindo e atualizando a Coluna W linha por linha na Google Planilha..."
          : "Iniciando leitura completa da Coluna W na Google Planilha...",
      );
      try {
        const summary = await syncColunaWFromGoogleSheets({
          gasUrl,
          supabase: getSupabaseClient(),
          onlyMissing,
          onProgress: setColWProgress,
        });
        await loadServicosTeto();
        if (onlyMissing && summary.sealsQueried === 0 && summary.skippedAlreadySyncedCount > 0) {
          setColWMessage({
            type: "success",
            text: `Todos os ${summary.skippedAlreadySyncedCount} selos já possuem Coluna W sincronizada localmente. Use "Reatualizar tudo" se houve alteração de preços na planilha.`,
          });
        } else if (summary.needsScriptUpdate && summary.rowsUpdated === 0 && summary.rowsInserted === 0) {
          setColWMessage({
            type: "warning",
            text: `O Apps Script conectado (${summary.scriptVersion || "versão antiga"}) ainda não envia a Coluna W. Verifique na aba Sync > Google Sheets & Apps Script (versão mínima v2.11+) e clique aqui novamente.`,
          });
        } else if (summary.sealsQueried > 0 && summary.rowsUpdated === 0 && summary.rowsInserted === 0) {
          setColWMessage({
            type: "success",
            text: `Coluna W conferida em ${summary.sealsQueried} selos; nenhum valor precisou ser alterado.`,
          });
        } else {
          const skippedInfo =
            summary.skippedAlreadySyncedCount > 0
              ? ` · ${summary.skippedAlreadySyncedCount} já sincronizados ignorados`
              : "";
          setColWMessage({
            type: "success",
            text: `Coluna W atualizada em ${summary.rowsUpdated + summary.rowsInserted} serviços (${summary.sealsQueried} selos consultados${skippedInfo}).`,
          });
        }
      } catch (err) {
        setColWMessage({
          type: "error",
          text: err instanceof Error ? err.message : "Não foi possível ler a Coluna W da planilha.",
        });
      } finally {
        setSyncingColW(false);
        setColWProgress("");
      }
    },
    [syncingColW, isOnline, gasUrl, loadServicosTeto],
  );

  // Ao abrir Teto Orçamentário no PC pela primeira vez, busca Coluna W pendente automaticamente
  useEffect(() => {
    if (
      isDesktop &&
      activeSubTab === "teto" &&
      servicosTetoLoaded &&
      !loadingServicosTeto &&
      isOnline &&
      Boolean(gasUrl?.trim()) &&
      orcamentoResumo &&
      orcamentoResumo.totalAuditados === 0 &&
      !autoSyncedColWRef.current &&
      !syncingColW
    ) {
      autoSyncedColWRef.current = true;
      void handleSyncColunaW(true);
    }
  }, [
    isDesktop,
    activeSubTab,
    servicosTetoLoaded,
    loadingServicosTeto,
    isOnline,
    gasUrl,
    orcamentoResumo,
    syncingColW,
    handleSyncColunaW,
  ]);

  const filtroSubtitulo = [construtora, localizacao].filter(Boolean).join(" · ");

  const handleExportPdf = async (preferShare: boolean) => {
    if (!data || exportingPdf) return;
    setExportingPdf(true);
    setPdfFeedback(null);
    try {
      const { shareOrDownloadResumoPdf } = await import("../utils/resumoPdf");
      const result = await shareOrDownloadResumoPdf(
        {
          data,
          localizacoes: resumoPorLocalizacao,
          emAndamento: emAndamentoDetalhados,
          construtoraFiltro: construtora,
          localizacaoFiltro: localizacao,
          totalEmAndamento,
        },
        preferShare,
      );
      if (result === "shared") {
        setPdfFeedback("Resumo em PDF pronto para envio.");
      } else if (result === "downloaded") {
        setPdfFeedback("Arquivo PDF baixado com sucesso.");
      }
      if (result !== "cancelled") {
        window.setTimeout(() => setPdfFeedback(null), 4000);
      }
    } catch {
      setPdfFeedback("Não foi possível gerar o PDF neste dispositivo.");
    } finally {
      setExportingPdf(false);
    }
  };

  const handleExportPrazosPdf = async (preferShare: boolean) => {
    if (exportingPdf) return;
    setExportingPdf(true);
    setPdfFeedback(null);
    try {
      const { shareOrDownloadPrazosPdf } = await import("../utils/resumoPdf");
      const result = await shareOrDownloadPrazosPdf(
        {
          controlePrazos,
          previsoesContrato: isDesktop ? previsoesContrato : null,
          incluirPrevisoes: isDesktop && printIncluirPrevisoes,
          filtroPrazo: printPrazoOption,
          construtoraFiltro: construtora,
          localizacaoFiltro: localizacao,
        },
        preferShare,
      );
      if (result === "shared") {
        setPdfFeedback("Relatório de prazos em PDF pronto para envio.");
      } else if (result === "downloaded") {
        setPdfFeedback("PDF de previsão e prazos baixado com sucesso.");
      }
      if (result !== "cancelled") {
        window.setTimeout(() => setPdfFeedback(null), 4000);
      }
    } catch {
      setPdfFeedback("Não foi possível gerar o PDF de prazos neste dispositivo.");
    } finally {
      setExportingPdf(false);
    }
  };

  const handleExportTetoPdf = async (preferShare: boolean) => {
    if (!isDesktop || !orcamentoResumo || exportingPdf) return;
    setExportingPdf(true);
    setPdfFeedback(null);
    try {
      const { shareOrDownloadTetoOrcamentoPdf } = await import("../utils/resumoPdf");
      const result = await shareOrDownloadTetoOrcamentoPdf(
        {
          orcamentoResumo,
          itens: selosOrcamentoParaImpressao,
          filtroTeto: printTetoOption,
          tetoValor: budgetCeiling,
          construtoraFiltro: construtora,
          localizacaoFiltro: localizacao,
        },
        preferShare,
      );
      if (result === "shared") {
        setPdfFeedback("Relatório do teto orçamentário pronto para envio.");
      } else if (result === "downloaded") {
        setPdfFeedback("PDF do teto orçamentário baixado com sucesso.");
      }
      if (result !== "cancelled") {
        window.setTimeout(() => setPdfFeedback(null), 4000);
      }
    } catch {
      setPdfFeedback("Não foi possível gerar o PDF do teto orçamentário.");
    } finally {
      setExportingPdf(false);
    }
  };

  const handlePrintPage = () => {
    setPriceStudyPrintPayload(null);
    window.print();
  };

  const handlePrintPriceStudy = (payload: {
    study: ServiceUnitPriceStudyResult;
    grupos: ServiceUnitPriceGroup[];
    statusFilter: PriceStudyFilter;
    searchTerm: string;
  }) => {
    setPriceStudyPrintPayload(payload);
    window.setTimeout(() => {
      const clear = () => {
        setPriceStudyPrintPayload(null);
        window.removeEventListener("afterprint", clear);
      };
      window.addEventListener("afterprint", clear);
      window.print();
      window.setTimeout(clear, 1500);
    }, 60);
  };

  const locMissingCount = useMemo(
    () => (orcamentoResumo ? orcamentoResumo.todosAuditados.filter((x) => !x.localizacao).length : 0),
    [orcamentoResumo],
  );

  const inspectingServicos = useMemo(() => {
    if (!inspectingAuditGroup) return [];
    const idSet = new Set(inspectingAuditGroup.servicoIds || []);
    if (idSet.size > 0) {
      return allServicosCache.filter((s) => s.id && idSet.has(s.id));
    }
    const targetSeal = normalizeSeal(inspectingAuditGroup.numeroSelo);
    return allServicosCache.filter((s) => {
      const hasLoc = Boolean(String(s.localizacaoTratada || "").trim());
      if (hasLoc) return false;
      const seal = normalizeSeal(s.seloConcatenado || `${s.colunaI || ""}${s.colunaJ || ""}`);
      return seal === targetSeal;
    });
  }, [inspectingAuditGroup, allServicosCache]);

  const allAreasSorted = useMemo(() => {
    const seen = new Map<string, AreaItem>();
    for (const a of areas) {
      const key = normalizeArea(a.nome);
      if (key && !seen.has(key)) seen.set(key, a);
    }
    return Array.from(seen.values()).sort((a, b) =>
      a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }),
    );
  }, [areas]);

  const poligonaisForFixArea = useMemo(() => {
    if (!fixLocalizacao) return [];
    const targetLoc = normalizeArea(fixLocalizacao);
    const set = new Set<string>();
    for (const p of poligonaisDetalhadas) {
      if (normalizeArea(p.localizacao) === targetLoc && p.poligonal?.trim()) {
        set.add(p.poligonal.trim());
      }
    }
    for (const [areaName, polys] of Object.entries(poligonaisPorArea)) {
      if (normalizeArea(areaName) === targetLoc && Array.isArray(polys)) {
        for (const poly of polys) {
          if (poly?.trim()) set.add(poly.trim());
        }
      }
    }
    return Array.from(set).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
    );
  }, [fixLocalizacao, poligonaisDetalhadas, poligonaisPorArea]);

  useEffect(() => {
    if (!fixLocalizacao) {
      setFixPoligonal("");
      return;
    }
    if (poligonaisForFixArea.length === 1) {
      setFixPoligonal(poligonaisForFixArea[0]);
    } else if (!poligonaisForFixArea.includes(fixPoligonal)) {
      setFixPoligonal(poligonaisForFixArea[0] || "1");
    }
  }, [fixLocalizacao, poligonaisForFixArea, fixPoligonal]);

  const openOrphanInspector = (item: SeloOrcamentoAuditado) => {
    const idSet = new Set(item.servicoIds || []);
    const matched =
      idSet.size > 0
        ? allServicosCache.filter((s) => s.id && idSet.has(s.id))
        : allServicosCache.filter(
            (s) =>
              !String(s.localizacaoTratada || "").trim() &&
              normalizeSeal(s.seloConcatenado || `${s.colunaI || ""}${s.colunaJ || ""}`) ===
                normalizeSeal(item.numeroSelo),
          );
    setInspectingAuditGroup(item);
    setSelectedOrphanIds(
      new Set(matched.map((s) => s.id).filter((id): id is string => Boolean(id))),
    );
    setFixLocalizacao(localizacao || "");
    setFixPoligonal("");
    setFixProprietario("");
    setConfirmDeleteOrphans(false);
    setOrphanActionMsg(null);
  };

  const toggleOrphanSelection = (id: string) => {
    setSelectedOrphanIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const handleToggleAllOrphans = () => {
    const allIds = inspectingServicos.map((s) => s.id).filter((id): id is string => Boolean(id));
    if (selectedOrphanIds.size === allIds.length) {
      setSelectedOrphanIds(new Set());
    } else {
      setSelectedOrphanIds(new Set(allIds));
    }
  };

  const handleReassignOrphans = async () => {
    if (fixingOrphans) return;
    const targets = inspectingServicos.filter((s) => s.id && selectedOrphanIds.has(s.id));
    if (targets.length === 0) {
      setOrphanActionMsg({ type: "warning", text: "Selecione ao menos 1 item para vincular." });
      return;
    }
    if (!fixLocalizacao.trim() || !fixPoligonal.trim()) {
      setOrphanActionMsg({
        type: "warning",
        text: "Escolha a localização e a poligonal de destino.",
      });
      return;
    }
    setFixingOrphans(true);
    setOrphanActionMsg(null);
    try {
      const res = await reassignOrphanServicos({
        supabase: getSupabaseClient(),
        items: targets,
        localizacao: fixLocalizacao,
        poligonal: fixPoligonal,
        proprietario: fixProprietario,
        selosReferencia: selosAtivos,
      });
      await loadServicosTeto();
      const remainingIds = inspectingServicos
        .filter((s) => s.id && !selectedOrphanIds.has(s.id))
        .map((s) => s.id!);
      if (res.failedCount > 0) {
        setOrphanActionMsg({
          type: "warning",
          text: `${res.updatedCount} vinculados, ${res.failedCount} falharam (${res.errors[0] || ""}).`,
        });
      } else if (remainingIds.length === 0) {
        setInspectingAuditGroup(null);
        setColWMessage({
          type: "success",
          text: `${res.updatedCount} itens do Selo ${inspectingAuditGroup?.numeroSelo} vinculados a ${fixLocalizacao} (Pol. ${fixPoligonal}).`,
        });
      } else {
        setInspectingAuditGroup((prev) =>
          prev ? { ...prev, servicoIds: remainingIds, qtdItens: remainingIds.length } : null,
        );
        setSelectedOrphanIds(new Set(remainingIds));
        setOrphanActionMsg({
          type: "success",
          text: `${res.updatedCount} itens vinculados a ${fixLocalizacao} (Pol. ${fixPoligonal}).`,
        });
      }
    } catch (err) {
      setOrphanActionMsg({
        type: "error",
        text: err instanceof Error ? err.message : "Erro ao vincular itens.",
      });
    } finally {
      setFixingOrphans(false);
    }
  };

  const handleDeleteOrphans = async () => {
    if (fixingOrphans || !canManageDeletes) return;
    const targets = inspectingServicos.filter((s) => s.id && selectedOrphanIds.has(s.id));
    if (targets.length === 0) return;
    setFixingOrphans(true);
    setOrphanActionMsg(null);
    try {
      const res = await deleteOrphanServicos({
        supabase: getSupabaseClient(),
        items: targets,
      });
      await loadServicosTeto();
      setConfirmDeleteOrphans(false);
      const remainingIds = inspectingServicos
        .filter((s) => s.id && !selectedOrphanIds.has(s.id))
        .map((s) => s.id!);
      if (res.failedCount > 0) {
        setOrphanActionMsg({
          type: "warning",
          text: `${res.deletedCount} excluídos, ${res.failedCount} falharam (${res.errors[0] || "Permissão de administrador necessária"}).`,
        });
      } else if (remainingIds.length === 0) {
        setInspectingAuditGroup(null);
        setColWMessage({
          type: "success",
          text: `${res.deletedCount} itens órfãos removidos do Selo ${inspectingAuditGroup?.numeroSelo}.`,
        });
      } else {
        setInspectingAuditGroup((prev) =>
          prev ? { ...prev, servicoIds: remainingIds, qtdItens: remainingIds.length } : null,
        );
        setSelectedOrphanIds(new Set(remainingIds));
        setOrphanActionMsg({
          type: "success",
          text: `${res.deletedCount} itens excluídos com sucesso.`,
        });
      }
    } catch (err) {
      setOrphanActionMsg({
        type: "error",
        text: err instanceof Error ? err.message : "Erro ao excluir itens.",
      });
    } finally {
      setFixingOrphans(false);
    }
  };

  return (
    <>
      <div className="space-y-5 print:hidden">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div className="space-y-1.5">
          <p className="text-xs font-semibold tracking-wider text-blue-700 uppercase">
            Desempenho da equipe
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900">
            Resumo
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            {isDesktop
              ? "Escolha a visualização abaixo para acompanhar indicadores, previsões de término e teto orçamentário."
              : "Resumo de campo e controle de prazos das obras em andamento (funciona offline)."}
          </p>
        </div>

        {data && activeSubTab === "geral" && (
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handlePrintPage}
              className="min-h-[44px] px-3.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold whitespace-nowrap flex items-center gap-1.5 transition-colors"
            >
              <Printer className="w-4 h-4" />
              <span>Imprimir</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportPdf(true)}
              disabled={exportingPdf}
              className="min-h-[44px] px-4 rounded-xl bg-blue-700 hover:bg-blue-800 active:scale-[0.99] disabled:opacity-60 text-white text-sm font-semibold whitespace-nowrap flex items-center gap-2 transition-all"
            >
              <Share2 className="w-4 h-4" />
              <span>{exportingPdf ? "Gerando PDF..." : "Enviar resumo (PDF)"}</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportPdf(false)}
              disabled={exportingPdf}
              aria-label="Baixar resumo em PDF"
              className="min-h-[44px] px-3.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-60 text-slate-700 text-xs font-semibold whitespace-nowrap flex items-center gap-1.5 transition-colors"
            >
              <Download className="w-4 h-4" />
              <span>Baixar PDF</span>
            </button>
          </div>
        )}
      </div>

      {/* Sub-abas limpas e acessíveis (2 no Celular, 3 no PC) */}
      <div
        role="tablist"
        aria-label="Seções do Resumo"
        className={`grid ${isDesktop ? "grid-cols-3" : "grid-cols-2"} gap-1.5 rounded-2xl bg-slate-200/75 p-1.5`}
      >
        <button
          type="button"
          role="tab"
          aria-selected={activeSubTab === "geral"}
          onClick={() => setSubTab("geral")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-1.5 transition-all ${
            activeSubTab === "geral"
              ? "bg-white text-blue-700 shadow-xs"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <BarChart3 className="w-4 h-4 shrink-0" />
          <span>Visão Geral</span>
        </button>

        <button
          type="button"
          role="tab"
          aria-selected={activeSubTab === "prazos"}
          onClick={() => setSubTab("prazos")}
          className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-1.5 transition-all ${
            activeSubTab === "prazos"
              ? "bg-white text-blue-700 shadow-xs"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          <Clock className="w-4 h-4 shrink-0" />
          <span>{isDesktop ? "Previsões & Prazos" : "Prazos"}</span>
          {controlePrazos.emAtrasoCount > 0 && (
            <span className="inline-flex items-center justify-center min-w-[20px] h-5 px-1.5 rounded-full bg-rose-600 text-white text-[10px] font-bold font-mono-tabular">
              {controlePrazos.emAtrasoCount}
            </span>
          )}
        </button>

        {isDesktop && (
          <button
            type="button"
            role="tab"
            aria-selected={activeSubTab === "teto"}
            onClick={() => setSubTab("teto")}
            className={`min-h-[44px] px-3 rounded-xl text-xs sm:text-sm font-bold flex items-center justify-center gap-1.5 transition-all ${
              activeSubTab === "teto"
                ? "bg-white text-rose-700 shadow-xs"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <TrendingUp className="w-4 h-4 shrink-0" />
            <span>Teto Orçamentário</span>
            {orcamentoResumo && orcamentoResumo.totalAcimaTeto > 0 && (
              <span className="inline-flex items-center justify-center min-w-[20px] h-5 px-1.5 rounded-full bg-rose-600 text-white text-[10px] font-bold font-mono-tabular">
                {orcamentoResumo.totalAcimaTeto}
              </span>
            )}
          </button>
        )}
      </div>

      {pdfFeedback && (
        <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-4 py-2.5 text-xs font-medium text-emerald-900">
          {pdfFeedback}
        </div>
      )}

      {/* Filtros (recolhidos por padrão no celular para mostrar os KPIs imediatamente) */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="min-w-0">
            <p className="text-xs font-semibold tracking-wider text-blue-700 uppercase">
              {activeSubTab === "prazos"
                ? "Filtro de obras e previsões"
                : activeSubTab === "teto"
                  ? "Filtro de auditoria (Coluna W)"
                  : "Filtro de selos finalizados"}
            </p>
            <h2 className="text-base font-bold text-slate-900">
              {activeSubTab === "geral"
                ? hasResumoFilter
                  ? "Filtros personalizados"
                  : "Período"
                : "Localização e construtora"}
            </h2>
            {!showFilterBody && (
              <p className="text-xs text-slate-500 font-mono-tabular truncate mt-0.5">
                {activeSubTab === "geral"
                  ? hasResumoFilter
                    ? filtroSubtitulo
                    : `${formatDateBR(inicio)} – ${formatDateBR(fim)}`
                  : filtroSubtitulo || "Todas as obras"}
              </p>
            )}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {!isDesktop && activeSubTab === "geral" && !hasResumoFilter && (
              <button
                type="button"
                onClick={() => setFiltersExpanded((prev) => !prev)}
                className="min-h-[40px] px-3 rounded-xl border border-blue-200 bg-blue-50/70 hover:bg-blue-100/70 text-xs font-semibold text-blue-800 flex items-center gap-1.5"
              >
                <SlidersHorizontal className="w-3.5 h-3.5" />
                <span>{filtersExpanded ? "Ocultar datas" : "Período"}</span>
                {filtersExpanded ? (
                  <ChevronUp className="w-3.5 h-3.5" />
                ) : (
                  <ChevronDown className="w-3.5 h-3.5" />
                )}
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                if (isConnected) onOpenSetup();
                void loadResumo();
                if (isDesktop && activeSubTab === "teto") {
                  void loadServicosTeto();
                }
              }}
              disabled={loading || loadingServicosTeto}
              className="min-h-[40px] sm:min-h-[44px] px-3 sm:px-3.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5 sm:gap-2 disabled:opacity-60"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${loading || loadingServicosTeto ? "animate-spin" : ""}`}
              />
              <span>{loading || loadingServicosTeto ? "Atualizando..." : "Atualizar"}</span>
            </button>
          </div>
        </div>

        {/* Pré-filtro por construtora (1 toque, sempre visível) */}
        {construtoras.length > 0 && (
          <div className="space-y-1.5 pt-1 border-t border-slate-100">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-700 flex items-center gap-1.5">
                <Building2 className="w-3.5 h-3.5 text-[#176b4d]" />
                <span>Pré-filtro por construtora</span>
              </span>
              {construtora && (
                <button
                  type="button"
                  onClick={() => setConstrutora("")}
                  className="text-[11px] font-semibold text-slate-500 hover:text-slate-800"
                >
                  Limpar
                </button>
              )}
            </div>
            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => setConstrutora("")}
                className={`min-h-[34px] px-2.5 py-1 rounded-lg border text-xs font-semibold transition-colors ${
                  construtora === ""
                    ? "bg-[#176b4d] text-white border-[#176b4d]"
                    : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                }`}
              >
                Todas ({areas.length})
              </button>
              {construtoras.map((comp) => {
                const active = normalizeText(construtora) === normalizeText(comp);
                const compTheme = getConstrutoraTheme(comp);
                const count = areas.filter(
                  (a) => normalizeText(a.construtora) === normalizeText(comp),
                ).length;
                return (
                  <button
                    key={comp}
                    type="button"
                    onClick={() => setConstrutora(active ? "" : comp)}
                    className={`min-h-[34px] px-2.5 py-1 rounded-lg border text-xs font-semibold inline-flex items-center gap-1.5 transition-colors ${
                      active
                        ? `${compTheme.badgeClass} ring-2 ring-[#176b4d]/30`
                        : "bg-white text-slate-700 border-slate-200 hover:bg-slate-50"
                    }`}
                  >
                    <span className={`w-2 h-2 rounded-full shrink-0 ${compTheme.dotClass}`} />
                    <span>{comp}</span>
                    {count > 0 && (
                      <span className="text-[10px] font-mono-tabular opacity-75">({count})</span>
                    )}
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* Filtro por área / localização (sempre visível no celular e PC) */}
        <div className="space-y-1.5 pt-1 border-t border-slate-100">
          <div className="flex items-center justify-between gap-2">
            <label
              htmlFor="resumo-localizacao"
              className="text-xs font-bold text-slate-700 flex items-center gap-1.5"
            >
              <MapPin className="w-3.5 h-3.5 text-blue-700" />
              <span>Filtrar por área / localização</span>
            </label>
            {localizacao && (
              <button
                type="button"
                onClick={() => setLocalizacao("")}
                className="text-[11px] font-semibold text-slate-500 hover:text-slate-800"
              >
                Limpar
              </button>
            )}
          </div>
          <select
            id="resumo-localizacao"
            value={localizacao}
            onChange={(e) => setLocalizacao(e.target.value)}
            className="w-full min-h-[46px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
          >
            <option value="">
              Todas as áreas ({localizacoesDisponiveis.length})
            </option>
            {localizacoesDisponiveis.map((loc) => (
              <option key={loc} value={loc}>
                {loc}
              </option>
            ))}
          </select>
        </div>

        {showFilterBody &&
          ((activeSubTab === "geral" && !hasResumoFilter) ||
            (isDesktop && activeSubTab !== "geral")) && (
          <>
            <div
              className={`grid grid-cols-1 sm:grid-cols-2 ${
                activeSubTab === "geral" ? "lg:grid-cols-3" : "lg:grid-cols-1"
              } gap-4`}
            >
              {activeSubTab === "geral" && !hasResumoFilter && (
                <>
                  <div>
                    <label
                      htmlFor="resumo-inicio"
                      className="block text-xs font-semibold text-slate-700 mb-1.5"
                    >
                      Data de início
                    </label>
                    <input
                      id="resumo-inicio"
                      type="date"
                      value={inicio}
                      onChange={(e) => setInicio(e.target.value)}
                      className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label
                      htmlFor="resumo-fim"
                      className="block text-xs font-semibold text-slate-700 mb-1.5"
                    >
                      Data de fim
                    </label>
                    <input
                      id="resumo-fim"
                      type="date"
                      value={fim}
                      onChange={(e) => setFim(e.target.value)}
                      className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm font-mono-tabular text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                    />
                  </div>
                </>
              )}
              <div>
                <label
                  htmlFor="resumo-construtora"
                  className="block text-xs font-semibold text-slate-700 mb-1.5"
                >
                  Estratificar detalhamento por construtora
                </label>
                <select
                  id="resumo-construtora"
                  value={construtora}
                  onChange={(e) => setConstrutora(e.target.value)}
                  className="w-full min-h-[48px] rounded-xl border border-slate-200 bg-slate-50 px-3.5 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                >
                  <option value="">Todas as construtoras</option>
                  {construtoras.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            {activeSubTab === "geral" && !hasResumoFilter && (
              <p className="text-xs text-slate-500">
                O período considera a data de fim dos selos e a data das vistorias. O{" "}
                <strong>Resumo total construtoras</strong> e o{" "}
                <strong>Desempenho por construtora</strong> aparecem apenas quando{" "}
                <strong>Todas as construtoras</strong> estão selecionadas (sem filtro de área).
              </p>
            )}
          </>
        )}

        {error && (
          <div className="rounded-xl bg-red-50 border border-red-200 px-3.5 py-2.5 text-xs text-red-700 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{error}</span>
          </div>
        )}
      </section>

      {/* ABA: VISÃO GERAL (PC e Celular) */}
      {data && activeSubTab === "geral" && (
        <>
          {/* 1. Resumo Total e 2. Desempenho por Construtora (somente quando "Todas as construtoras" e sem filtro de área) */}
          {!hasResumoFilter && (
            <>
              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h2 className="text-base font-bold text-slate-900">Resumo total construtoras</h2>
                    <p className="text-xs text-slate-500 font-mono-tabular">
                      {formatDateBR(data.resumo.inicio)} a {formatDateBR(data.resumo.fim)}
                    </p>
                  </div>
                  <div className="text-xs font-semibold text-[#176b4d] font-mono-tabular">
                    {totalEmAndamento} em andamento atualmente
                  </div>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
                  <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                    <div className="text-xs font-medium text-slate-500">Finalizados</div>
                    <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                      {data.resumo.finalizados}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                    <div className="text-xs font-medium text-slate-500">Total de selos</div>
                    <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                      {data.resumo.total_selos ?? 0}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                    <div className="text-xs font-medium text-slate-500">% Executado</div>
                    <div className="text-2xl font-bold font-mono-tabular text-[#176b4d]">
                      {data.resumo.percentual_executado !== null &&
                      data.resumo.percentual_executado !== undefined
                        ? `${formatDecimal(data.resumo.percentual_executado, 1)}%`
                        : "—"}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                    <div className="text-xs font-medium text-slate-500">Média de efetivo</div>
                    <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                      {formatDecimal(data.resumo.media_efetivo, 2)}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                    <div className="text-xs font-medium text-slate-500">Tempo médio de execução</div>
                    <div className="text-2xl font-bold font-mono-tabular text-[#176b4d]">
                      {data.resumo.tempo_medio_execucao !== null &&
                      data.resumo.tempo_medio_execucao !== undefined
                        ? `${formatDecimal(data.resumo.tempo_medio_execucao, 1)} d`
                        : "—"}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1">
                    <div className="text-xs font-medium text-slate-500">Localizações</div>
                    <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                      {data.resumo.total_localizacoes}
                    </div>
                  </div>
                </div>
              </section>

              <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
                <div className="flex items-center justify-between">
                  <h2 className="text-base font-bold text-slate-900">Desempenho por construtora</h2>
                  <BarChart3 className="w-4 h-4 text-slate-400" />
                </div>

                {data.resumo_construtoras.length === 0 ? (
                  <p className="text-sm text-slate-500 py-4 text-center">
                    Nenhum registro encontrado neste período.
                  </p>
                ) : (
                  <div className="overflow-x-auto app-scrollbar -mx-4 sm:mx-0">
                    <table className="w-full text-left border-collapse min-w-[540px]">
                      <thead>
                        <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500">
                          <th className="py-2.5 px-4 sm:px-3">Construtora</th>
                          <th className="py-2.5 px-3 text-right">Finalizados</th>
                          <th className="py-2.5 px-3 text-right">Total de selos</th>
                          <th className="py-2.5 px-3 text-right">% Executado</th>
                          <th className="py-2.5 px-3 text-right">Média efetivo</th>
                          <th className="py-2.5 px-4 sm:px-3 text-right">Produtividade</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-sm">
                        {data.resumo_construtoras.map((item) => {
                          const compTheme = getConstrutoraTheme(item.construtora);
                          return (
                            <tr key={item.construtora} className="hover:bg-slate-50/70">
                              <td className="py-3 px-4 sm:px-3">
                                <span
                                  className={`inline-flex items-center gap-2 px-2.5 py-1 rounded-lg border text-xs font-bold ${compTheme.badgeClass}`}
                                >
                                  <span className={`w-2 h-2 rounded-full ${compTheme.dotClass}`} />
                                  <span>{item.construtora}</span>
                                </span>
                              </td>
                              <td className="py-3 px-3 text-right font-mono-tabular text-slate-800">
                                {item.finalizados}
                              </td>
                              <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                                {item.total_selos ?? 0}
                              </td>
                              <td className="py-3 px-3 text-right font-mono-tabular font-semibold text-[#176b4d]">
                                {item.percentual_executado !== null &&
                                item.percentual_executado !== undefined
                                  ? `${formatDecimal(item.percentual_executado, 1)}%`
                                  : "—"}
                              </td>
                              <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                                {formatDecimal(item.media_efetivo, 2)}
                              </td>
                              <td className="py-3 px-4 sm:px-3 text-right font-mono-tabular font-semibold text-[#176b4d]">
                                {formatDecimal(item.produtividade, 4)}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}
              </section>
            </>
          )}

          {/* 3. Resumo por Localização */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2.5">
                <h2 className="text-base font-bold text-slate-900">
                  Resumo por localização {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
                </h2>
                <span className="inline-flex items-center justify-center min-w-[26px] h-6 px-2 rounded-full bg-[#176b4d]/12 text-[#176b4d] text-xs font-bold font-mono-tabular">
                  {resumoPorLocalizacao.length}
                </span>
              </div>
              <MapPin className="w-4 h-4 text-[#176b4d] shrink-0" />
            </div>

            {resumoPorLocalizacao.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhuma localização com registros neste período.
              </p>
            ) : (
              <div className="divide-y divide-slate-100">
                {resumoPorLocalizacao.map((loc) => {
                  const compTheme = getConstrutoraTheme(loc.construtora);
                  return (
                    <div
                      key={loc.localizacao}
                      className="py-3.5 first:pt-0 last:pb-0 flex flex-col sm:flex-row sm:items-center justify-between gap-3"
                    >
                      <div className="min-w-0 space-y-1">
                        <div className="text-sm font-bold text-slate-900 truncate">
                          {loc.localizacao}
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500">
                          <span
                            className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                          >
                            <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                            <span>{loc.construtora}</span>
                          </span>
                          {loc.poligonais.length > 0 && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono-tabular">
                                Poligonal {loc.poligonais.join(", ")}
                              </span>
                            </>
                          )}
                        </div>
                      </div>

                      <div
                        className={`grid ${
                          loc.previstos !== null && loc.previstos !== undefined
                            ? "grid-cols-2 sm:flex"
                            : "grid-cols-3 sm:flex"
                        } gap-3 sm:items-center sm:gap-6 shrink-0`}
                      >
                        <div>
                          <div className="text-[11px] text-slate-500">Em andamento</div>
                          <div className="text-base font-bold font-mono-tabular text-slate-900">
                            {loc.emAndamento}
                          </div>
                        </div>
                        <div>
                          <div className="text-[11px] text-slate-500">Finalizados</div>
                          <div className="text-base font-bold font-mono-tabular text-[#176b4d]">
                            {loc.finalizados}
                          </div>
                        </div>
                        {loc.previstos !== null && loc.previstos !== undefined && (
                          <div>
                            <div className="text-[11px] text-slate-500">Previstos</div>
                            <div className="text-base font-bold font-mono-tabular text-slate-900">
                              {loc.previstos}
                              {loc.previstos > 0 && (
                                <span className="ml-1 text-[11px] font-semibold text-[#176b4d]">
                                  ({Math.min(100, Math.round((loc.finalizados / loc.previstos) * 100))}%)
                                </span>
                              )}
                            </div>
                          </div>
                        )}
                        <div>
                          <div className="text-[11px] text-slate-500">Média (dias)</div>
                          <div className="text-base font-bold font-mono-tabular text-slate-800">
                            {loc.mediaDias !== null ? formatDecimal(loc.mediaDias, 1) : "—"}
                          </div>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </section>

          {/* 4. Detalhamento de Selos em Andamento (antes dos finalizados, agrupados por localização A-Z) */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h2 className="text-base font-bold text-slate-900">
                Selos em andamento {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
              </h2>
              <span className="text-xs font-mono-tabular text-slate-500">
                {emAndamentoDetalhados.length} itens · {emAndamentoAgrupados.length} locais (A–Z)
              </span>
            </div>

            {emAndamentoAgrupados.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhum selo em andamento para o filtro selecionado.
              </p>
            ) : (
              <div className="space-y-3">
                {emAndamentoAgrupados
                  .slice(0, visibleEmAndamentoGroupsCount)
                  .map((group) => (
                    <div
                      key={group.localizacao}
                      className="rounded-xl border border-slate-200 overflow-hidden"
                    >
                      <div className="bg-blue-50/70 border-b border-slate-200 px-3.5 py-2 flex items-center justify-between gap-2">
                        <span className="text-xs sm:text-sm font-bold text-blue-950 truncate">
                          {group.localizacao}
                        </span>
                        <span className="text-[11px] font-mono-tabular font-semibold text-blue-800 shrink-0">
                          {group.items.length} {group.items.length === 1 ? "selo" : "selos"}
                        </span>
                      </div>
                      <div className="divide-y divide-slate-100 px-3.5">
                        {group.items.map((selo, idx) => {
                          const compTheme = getConstrutoraTheme(selo.construtora);
                          return (
                            <div
                              key={`${selo.localizacao}-${selo.poligonal}-${selo.numero_selo}-${idx}`}
                              className="py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2"
                            >
                              <div className="min-w-0 flex flex-wrap items-center gap-2">
                                <span className="text-sm font-bold font-mono-tabular text-slate-900">
                                  Selo {selo.numero_selo}
                                </span>
                                <span
                                  className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                                >
                                  <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                  <span>{selo.construtora}</span>
                                </span>
                                <span className="text-xs text-slate-500">
                                  Polig. {selo.poligonal}
                                </span>
                              </div>
                              <div className="text-xs text-slate-600 font-mono-tabular shrink-0">
                                Início: {selo.data_inicio ? formatDateBR(selo.data_inicio) : "—"}{" "}
                                <span aria-hidden="true">·</span> Em andamento
                                {selo.dias_em_andamento !== null && (
                                  <>
                                    {" "}
                                    <span aria-hidden="true">·</span> {selo.dias_em_andamento}{" "}
                                    {selo.dias_em_andamento === 1 ? "dia" : "dias"}
                                  </>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  ))}
                {emAndamentoAgrupados.length > visibleEmAndamentoGroupsCount && (
                  <button
                    type="button"
                    onClick={() => setVisibleEmAndamentoGroupsCount((c) => c + 12)}
                    className="w-full min-h-[40px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700"
                  >
                    Mostrar mais localizações ({emAndamentoAgrupados.length - visibleEmAndamentoGroupsCount} restantes)
                  </button>
                )}
              </div>
            )}
          </section>

          {/* 5. Detalhamento de Selos Finalizados (agrupados por localização A-Z) */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h2 className="text-base font-bold text-slate-900">
                Selos finalizados {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
              </h2>
              <span className="text-xs font-mono-tabular text-slate-500">
                {data.finalizados.length} itens · {finalizadosAgrupados.length} locais (A–Z)
              </span>
            </div>

            {finalizadosAgrupados.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhum selo finalizado para o filtro selecionado.
              </p>
            ) : (
              <div className="space-y-3">
                {finalizadosAgrupados
                  .slice(0, visibleFinalizadosGroupsCount)
                  .map((group) => (
                    <div
                      key={group.localizacao}
                      className="rounded-xl border border-slate-200 overflow-hidden"
                    >
                      <div className="bg-emerald-50/70 border-b border-slate-200 px-3.5 py-2 flex items-center justify-between gap-2">
                        <span className="text-xs sm:text-sm font-bold text-[#176b4d] truncate">
                          {group.localizacao}
                        </span>
                        <span className="text-[11px] font-mono-tabular font-semibold text-[#176b4d] shrink-0">
                          {group.items.length} {group.items.length === 1 ? "selo" : "selos"}
                        </span>
                      </div>
                      <div className="divide-y divide-slate-100 px-3.5">
                        {group.items.map((selo, idx) => {
                          const compTheme = getConstrutoraTheme(selo.construtora);
                          return (
                            <div
                              key={`${selo.localizacao}-${selo.poligonal}-${selo.numero_selo}-${idx}`}
                              className="py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2"
                            >
                              <div className="min-w-0 flex flex-wrap items-center gap-2">
                                <span className="text-sm font-bold font-mono-tabular text-slate-900">
                                  Selo {selo.numero_selo}
                                </span>
                                <span
                                  className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                                >
                                  <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                  <span>{selo.construtora}</span>
                                </span>
                                <span className="text-xs text-slate-500">
                                  Polig. {selo.poligonal}
                                </span>
                              </div>
                              <div className="text-xs text-slate-600 font-mono-tabular shrink-0">
                                {formatDateBR(selo.data_inicio)} → {formatDateBR(selo.data_fim)}{" "}
                                <span aria-hidden="true">·</span> {selo.duracao_dias}{" "}
                                {selo.duracao_dias === 1 ? "dia" : "dias"}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  ))}
                {finalizadosAgrupados.length > visibleFinalizadosGroupsCount && (
                  <button
                    type="button"
                    onClick={() => setVisibleFinalizadosGroupsCount((c) => c + 12)}
                    className="w-full min-h-[40px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700"
                  >
                    Mostrar mais localizações ({finalizadosAgrupados.length - visibleFinalizadosGroupsCount} restantes)
                  </button>
                )}
              </div>
            )}
          </section>
        </>
      )}

      {/* ABA: PREVISÕES & PRAZOS (No PC mostra previsões + controle de prazos; no Celular mostra controle de prazos limpo) */}
      {activeSubTab === "prazos" && (
        <div className="space-y-5">
          {/* Barra de Impressão e PDF — Previsão & Prazos */}
          <section className="bg-white rounded-2xl border border-blue-200 p-4 sm:p-5 space-y-3">
            <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
              <div>
                <p className="text-[11px] font-bold tracking-wider text-blue-700 uppercase">
                  Impressão e PDF · Previsão de prazo
                </p>
                <p className="text-xs text-slate-600 mt-0.5">
                  Escolha os selos que deseja imprimir ou exportar em PDF.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handlePrintPage}
                  className="min-h-[40px] px-3.5 rounded-xl bg-blue-700 hover:bg-blue-800 text-white text-xs font-bold flex items-center gap-1.5 transition-colors"
                >
                  <Printer className="w-4 h-4" />
                  <span>Imprimir</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportPrazosPdf(false)}
                  disabled={exportingPdf}
                  className="min-h-[40px] px-3.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-60 text-slate-700 text-xs font-semibold flex items-center gap-1.5 transition-colors"
                >
                  <Download className="w-4 h-4" />
                  <span>{exportingPdf ? "Gerando..." : "Baixar PDF"}</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportPrazosPdf(true)}
                  disabled={exportingPdf}
                  className="min-h-[40px] px-3.5 rounded-xl border border-blue-200 bg-blue-50/70 hover:bg-blue-100/70 disabled:opacity-60 text-blue-800 text-xs font-semibold flex items-center gap-1.5 transition-colors"
                >
                  <Share2 className="w-4 h-4" />
                  <span>Enviar PDF</span>
                </button>
              </div>
            </div>

            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pt-1 border-t border-slate-100">
              <div
                role="radiogroup"
                aria-label="Seleção de impressão de prazos"
                className="grid grid-cols-3 gap-1.5 rounded-xl bg-slate-100 p-1 w-full sm:w-auto sm:min-w-[340px]"
              >
                <button
                  type="button"
                  role="radio"
                  aria-checked={printPrazoOption === "todos"}
                  onClick={() => setPrintPrazoOption("todos")}
                  className={`min-h-[36px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                    printPrazoOption === "todos"
                      ? "bg-white text-slate-900 shadow-xs"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  Todos ({controlePrazos.totalEmAndamento})
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={printPrazoOption === "em_atraso"}
                  onClick={() => setPrintPrazoOption("em_atraso")}
                  className={`min-h-[36px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                    printPrazoOption === "em_atraso"
                      ? "bg-rose-600 text-white shadow-xs"
                      : "text-rose-700 hover:bg-rose-50"
                  }`}
                >
                  Em atraso ({controlePrazos.emAtrasoCount})
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={printPrazoOption === "dentro_do_prazo"}
                  onClick={() => setPrintPrazoOption("dentro_do_prazo")}
                  className={`min-h-[36px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                    printPrazoOption === "dentro_do_prazo"
                      ? "bg-[#176b4d] text-white shadow-xs"
                      : "text-[#176b4d] hover:bg-emerald-50"
                  }`}
                >
                  No prazo ({controlePrazos.dentroPrazoCount})
                </button>
              </div>

              {isDesktop && previsoesContrato && (
                <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={printIncluirPrevisoes}
                    onChange={(e) => setPrintIncluirPrevisoes(e.target.checked)}
                    className="w-4 h-4 rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                  />
                  <span>Incluir tabela de previsão de término (áreas e empresa)</span>
                </label>
              )}
            </div>
          </section>

          {isDesktop && previsoesContrato && (
            <section className="bg-white rounded-2xl border border-slate-200 p-5 space-y-5">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-semibold tracking-wider text-blue-700 uppercase">
                    Projeção gerencial
                  </p>
                  <h2 className="text-base font-bold text-slate-900">
                    Previsão de término — áreas e contrato global da empresa
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Calculada sobre todo o histórico de selos finalizados, ritmo real de entregas (dias por selo) e quantidade estimada/prevista de selos.
                  </p>
                </div>
                <CalendarClock className="w-5 h-5 text-blue-700 shrink-0" />
              </div>

              {!construtora.trim() && !localizacao.trim() && previsoesContrato.porConstrutora.length > 0 && (
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  {previsoesContrato.porConstrutora.map((comp) => {
                    const compTheme = getConstrutoraTheme(comp.construtora);
                    return (
                      <div
                        key={comp.construtora}
                        className={`rounded-2xl border p-4 space-y-3 ${compTheme.accentBorderClass} ${compTheme.cardTintClass}`}
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span
                            className={`inline-flex items-center gap-2 px-2.5 py-1 rounded-lg border text-xs font-bold ${compTheme.badgeClass}`}
                          >
                            <span className={`w-2 h-2 rounded-full ${compTheme.dotClass}`} />
                            <span>{comp.construtora}</span>
                          </span>
                          <span className="text-xs text-slate-500 font-mono-tabular">
                            {comp.qtdAreas} {comp.qtdAreas === 1 ? "área" : "áreas"}
                          </span>
                        </div>

                        <div className="space-y-1.5">
                          <div className="flex items-center justify-between text-xs">
                            <span className="font-semibold text-slate-700 font-mono-tabular">
                              {comp.finalizados} / {comp.totalEstimado} selos entregues (
                              {formatDecimal(comp.percentualConcluido, 1)}%)
                            </span>
                            <span className="font-semibold text-slate-600 font-mono-tabular">
                              {comp.restantes} restantes
                            </span>
                          </div>
                          <div className="h-2 rounded-full bg-slate-200 overflow-hidden">
                            <div
                              className={`h-full rounded-full ${compTheme.dotClass} transition-all`}
                              style={{ width: `${Math.min(100, comp.percentualConcluido)}%` }}
                            />
                          </div>
                        </div>

                        <div className="grid grid-cols-3 gap-3 pt-1 text-xs">
                          <div>
                            <div className="text-slate-500">Tempo médio exec.</div>
                            <div className="font-bold font-mono-tabular text-slate-900">
                              {comp.tempoMedioExecucaoDias !== null
                                ? `${formatDecimal(comp.tempoMedioExecucaoDias, 1)} d`
                                : "—"}
                            </div>
                          </div>
                          <div>
                            <div className="text-slate-500">Ritmo entregas</div>
                            <div className="font-bold font-mono-tabular text-slate-900">
                              {comp.mediaDiasPorEntrega !== null
                                ? `${formatDecimal(comp.mediaDiasPorEntrega, 2)} d/selo`
                                : "—"}
                            </div>
                          </div>
                          <div>
                            <div className="text-slate-500">Previsão contrato</div>
                            <div className="font-bold font-mono-tabular text-blue-800">
                              {comp.concluido
                                ? "Concluído"
                                : comp.dataPrevisaoIso
                                  ? formatDateBR(comp.dataPrevisaoIso)
                                  : "Sem histórico"}
                            </div>
                            {comp.diasRestantes !== null && comp.diasRestantes > 0 && (
                              <div className="text-[11px] text-slate-500 font-mono-tabular">
                                {formatDurationEstimate(comp.diasRestantes)}
                              </div>
                            )}
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}

              {previsoesContrato.porArea.length === 0 ? (
                <p className="text-sm text-slate-500 py-3 text-center">
                  Nenhuma área encontrada para o filtro selecionado.
                </p>
              ) : (
                <div className="overflow-x-auto app-scrollbar">
                  <table className="w-full text-left border-collapse min-w-[740px]">
                    <thead>
                      <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500">
                        <th className="py-2.5 px-3">Área / Localização</th>
                        <th className="py-2.5 px-3 text-right">Entregues / Estimado</th>
                        <th className="py-2.5 px-3 text-right">Em andam.</th>
                        <th className="py-2.5 px-3 text-right">Restantes</th>
                        <th className="py-2.5 px-3 text-right">Tempo médio</th>
                        <th className="py-2.5 px-3 text-right">Ritmo entrega</th>
                        <th className="py-2.5 px-3 text-right">Previsão de término</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-sm">
                      {previsoesContrato.porArea.map((area) => {
                        const compTheme = getConstrutoraTheme(area.construtora);
                        return (
                          <tr key={area.localizacao} className="hover:bg-slate-50/70">
                            <td className="py-3 px-3">
                              <div className="font-bold text-slate-900">{area.localizacao}</div>
                              <div className="flex items-center gap-1.5 mt-0.5">
                                <span
                                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                                >
                                  <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                  <span>{area.construtora}</span>
                                </span>
                                {!area.usandoPrevistos && area.totalEstimado > 0 && (
                                  <span className="text-[11px] text-slate-400">
                                    (base: selos cadastrados)
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular">
                              <span className="font-bold text-slate-900">{area.finalizados}</span>
                              <span className="text-slate-400"> / {area.totalEstimado}</span>
                              <span className="ml-1.5 text-xs font-semibold text-[#176b4d]">
                                ({formatDecimal(area.percentualConcluido, 0)}%)
                              </span>
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                              {area.emAndamento}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular font-semibold text-slate-900">
                              {area.restantes}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                              {area.tempoMedioExecucaoDias !== null
                                ? `${formatDecimal(area.tempoMedioExecucaoDias, 1)} d`
                                : "—"}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular text-slate-700">
                              {area.mediaDiasPorEntrega !== null ? (
                                <span>
                                  {formatDecimal(area.mediaDiasPorEntrega, 2)} d/selo
                                  {area.usandoRitmoEmpresa && (
                                    <span className="block text-[10px] text-slate-400">
                                      ritmo empresa
                                    </span>
                                  )}
                                </span>
                              ) : (
                                "—"
                              )}
                            </td>
                            <td className="py-3 px-3 text-right font-mono-tabular">
                              {area.concluida ? (
                                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-bold">
                                  <CheckCircle2 className="w-3.5 h-3.5" />
                                  <span>Concluída</span>
                                </span>
                              ) : area.dataPrevisaoIso ? (
                                <div>
                                  <div className="font-bold text-blue-800">
                                    {formatDateBR(area.dataPrevisaoIso)}
                                  </div>
                                  {area.diasRestantes !== null && (
                                    <div className="text-[11px] text-slate-500">
                                      {formatDurationEstimate(area.diasRestantes)}
                                    </div>
                                  )}
                                </div>
                              ) : (
                                <span className="text-xs text-slate-400">Aguardando entregas</span>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </section>
          )}

          {/* Controle de prazos das obras em andamento (PC e Celular, sem valores em R$) */}
          <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
            <div className="space-y-1">
              <div className="flex items-center justify-between gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Controle de prazos {filtroSubtitulo ? `· ${filtroSubtitulo}` : ""}
                </h2>
                <Clock className="w-4 h-4 text-blue-700 shrink-0" />
              </div>
              <p className="text-xs text-slate-500">
                Compara o tempo em andamento de cada selo com a média histórica de execução da sua localização.
              </p>
            </div>

            {construtoras.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setConstrutora("")}
                  className={`min-h-[32px] px-2.5 py-1 rounded-lg border text-[11px] font-semibold transition-colors ${
                    construtora === ""
                      ? "bg-[#176b4d] text-white border-[#176b4d]"
                      : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
                  }`}
                >
                  Todas
                </button>
                {construtoras.map((comp) => {
                  const active = normalizeText(construtora) === normalizeText(comp);
                  const compTheme = getConstrutoraTheme(comp);
                  return (
                    <button
                      key={comp}
                      type="button"
                      onClick={() => setConstrutora(active ? "" : comp)}
                      className={`min-h-[32px] px-2.5 py-1 rounded-lg border text-[11px] font-semibold inline-flex items-center gap-1.5 transition-colors ${
                        active
                          ? `${compTheme.badgeClass} ring-2 ring-[#176b4d]/30`
                          : "bg-white text-slate-700 border-slate-200 hover:bg-slate-50"
                      }`}
                    >
                      <span className={`w-2 h-2 rounded-full shrink-0 ${compTheme.dotClass}`} />
                      <span>{comp}</span>
                    </button>
                  );
                })}
              </div>
            )}

            <div className="grid grid-cols-3 gap-2.5 sm:gap-3">
              <button
                type="button"
                onClick={() => setPrazoFilter("todos")}
                className={`text-left rounded-xl border border-slate-200 bg-slate-50/70 p-3 sm:p-3.5 space-y-0.5 transition-all hover:bg-slate-100/70 ${
                  prazoFilter === "todos" ? "ring-2 ring-slate-400/70" : ""
                }`}
              >
                <div className="text-[11px] sm:text-xs font-medium text-slate-500">Em andam.</div>
                <div className="text-xl sm:text-2xl font-bold font-mono-tabular text-slate-900">
                  {controlePrazos.totalEmAndamento}
                </div>
              </button>
              <button
                type="button"
                onClick={() => setPrazoFilter("em_atraso")}
                className={`text-left rounded-xl border border-rose-200 bg-rose-50/70 p-3 sm:p-3.5 space-y-0.5 transition-all hover:bg-rose-100/60 ${
                  prazoFilter === "em_atraso" ? "ring-2 ring-rose-500/70" : ""
                }`}
              >
                <div className="text-[11px] sm:text-xs font-semibold text-rose-700">Em atraso</div>
                <div className="text-xl sm:text-2xl font-bold font-mono-tabular text-rose-700">
                  {controlePrazos.emAtrasoCount}
                </div>
              </button>
              <button
                type="button"
                onClick={() => setPrazoFilter("dentro_do_prazo")}
                className={`text-left rounded-xl border border-emerald-200 bg-emerald-50/70 p-3 sm:p-3.5 space-y-0.5 transition-all hover:bg-emerald-100/60 ${
                  prazoFilter === "dentro_do_prazo" ? "ring-2 ring-emerald-600/70" : ""
                }`}
              >
                <div className="text-[11px] sm:text-xs font-semibold text-emerald-700">No prazo</div>
                <div className="text-xl sm:text-2xl font-bold font-mono-tabular text-emerald-700">
                  {controlePrazos.dentroPrazoCount}
                </div>
              </button>
            </div>

            <div className="grid grid-cols-3 gap-1.5 rounded-xl bg-slate-100 p-1 max-w-md">
              <button
                type="button"
                onClick={() => setPrazoFilter("todos")}
                className={`min-h-[38px] rounded-lg text-xs font-bold transition-colors ${
                  prazoFilter === "todos" ? "bg-white text-slate-900 shadow-xs" : "text-slate-600"
                }`}
              >
                Todos ({controlePrazos.totalEmAndamento})
              </button>
              <button
                type="button"
                onClick={() => setPrazoFilter("em_atraso")}
                className={`min-h-[38px] rounded-lg text-xs font-bold transition-colors ${
                  prazoFilter === "em_atraso"
                    ? "bg-rose-600 text-white shadow-xs"
                    : "text-rose-700"
                }`}
              >
                Atraso ({controlePrazos.emAtrasoCount})
              </button>
              <button
                type="button"
                onClick={() => setPrazoFilter("dentro_do_prazo")}
                className={`min-h-[38px] rounded-lg text-xs font-bold transition-colors ${
                  prazoFilter === "dentro_do_prazo"
                    ? "bg-[#176b4d] text-white shadow-xs"
                    : "text-[#176b4d]"
                }`}
              >
                No prazo ({controlePrazos.dentroPrazoCount})
              </button>
            </div>

            {prazosFiltrados.length === 0 ? (
              <p className="text-sm text-slate-500 py-4 text-center">
                Nenhum selo em andamento para o filtro selecionado.
              </p>
            ) : (
              <div className="space-y-3">
                <div className={isDesktop ? "grid grid-cols-1 md:grid-cols-2 gap-3" : "space-y-2.5"}>
                  {prazosFiltrados.slice(0, visiblePrazosCount).map((item) => {
                    const compTheme = getConstrutoraTheme(item.construtora);
                    const isAtraso = item.statusPrazo === "em_atraso";
                    const isNoPrazo = item.statusPrazo === "dentro_do_prazo";
                    return (
                      <article
                        key={item.id}
                        className={`rounded-2xl border bg-white p-4 space-y-3 border-l-4 ${
                          isAtraso
                            ? "border-rose-200 border-l-rose-600"
                            : isNoPrazo
                              ? "border-emerald-200 border-l-[#176b4d]"
                              : "border-slate-200 border-l-slate-400"
                        }`}
                      >
                        <div className="flex items-start justify-between gap-2">
                          <div className="min-w-0 space-y-1">
                            <div className="text-sm font-bold text-slate-900">
                              <span className="font-mono-tabular">Selo {item.numeroSelo}</span>{" "}
                              <span className="text-slate-400 font-normal">·</span>{" "}
                              <span>{item.localizacao}</span>
                            </div>
                            <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500">
                              <span
                                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-bold ${compTheme.badgeClass}`}
                              >
                                <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                <span>{item.construtora}</span>
                              </span>
                              <span>·</span>
                              <span>Poligonal {item.poligonal}</span>
                            </div>
                          </div>

                          {isAtraso ? (
                            <span className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-[11px] font-bold">
                              <AlertTriangle className="w-3.5 h-3.5" />
                              <span>
                                Em atraso (+{formatDecimal(item.diferencaDias ?? 0, 1)} d)
                              </span>
                            </span>
                          ) : isNoPrazo ? (
                            <span className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] font-bold">
                              <CheckCircle2 className="w-3.5 h-3.5" />
                              <span>Dentro do prazo</span>
                            </span>
                          ) : (
                            <span className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-200 text-slate-600 text-[11px] font-semibold">
                              <span>Sem média</span>
                            </span>
                          )}
                        </div>

                        <div className="grid grid-cols-2 gap-3 pt-2 border-t border-slate-100 text-xs">
                          <div>
                            <div className="text-[11px] text-slate-500">Em execução</div>
                            <div className="font-bold font-mono-tabular text-slate-900">
                              {item.diasEmAndamento} {item.diasEmAndamento === 1 ? "dia" : "dias"}{" "}
                              <span className="font-normal text-slate-500">
                                (desde {formatDateBR(item.dataInicio)})
                              </span>
                            </div>
                          </div>
                          <div>
                            <div className="text-[11px] text-slate-500">
                              {item.origemMedia === "construtora"
                                ? "Média da construtora"
                                : "Média da localização"}
                            </div>
                            <div className="font-bold font-mono-tabular text-slate-800">
                              {item.mediaReferenciaDias !== null
                                ? `${formatDecimal(item.mediaReferenciaDias, 1)} dias`
                                : "Sem histórico"}
                            </div>
                          </div>
                        </div>
                      </article>
                    );
                  })}
                </div>
                {prazosFiltrados.length > visiblePrazosCount && (
                  <button
                    type="button"
                    onClick={() => setVisiblePrazosCount((c) => c + LIST_PAGE_SIZE)}
                    className="w-full min-h-[42px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700"
                  >
                    Mostrar mais ({prazosFiltrados.length - visiblePrazosCount} restantes)
                  </button>
                )}
              </div>
            )}
          </section>
        </div>
      )}

      {/* ABA EXCLUSIVA PC: TETO ORÇAMENTÁRIO (COLUNA W DA PLANILHA) */}
      {isDesktop && activeSubTab === "teto" && orcamentoResumo && (
        <>
        <section className="bg-white rounded-2xl border border-slate-200 p-5 space-y-4">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div>
              <p className="text-xs font-semibold tracking-wider text-rose-700 uppercase">
                Auditoria financeira (PC · cálculo por selo)
              </p>
              <h2 className="text-base font-bold text-slate-900">
                Selos acima do teto orçamentário ({formatCurrencyBRL(budgetCeiling)})
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Soma a Col. W por linha e selo. Exibe valor original, adicoes e supressoes; compara W ao teto. Servicos criados no app entram pelo valor registrado no app.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => void handleSyncColunaW(true)}
                disabled={syncingColW || !isOnline}
                className="min-h-[42px] px-4 rounded-xl bg-rose-700 hover:bg-rose-800 disabled:opacity-60 text-white text-xs font-semibold flex items-center gap-2 transition-colors"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${syncingColW ? "animate-spin" : ""}`} />
                <span>
                  {syncingColW ? "Lendo Coluna W..." : "Conferir e atualizar (Col. W)"}
                </span>
              </button>
              <button
                type="button"
                onClick={() => void handleSyncColunaW(false)}
                disabled={syncingColW || !isOnline}
                title="Reconsulta todos os selos na Google Planilha mesmo os que já têm Coluna W local"
                className="min-h-[42px] px-3.5 rounded-xl border border-rose-200 bg-white hover:bg-rose-50 disabled:opacity-60 text-rose-800 text-xs font-semibold transition-colors"
              >
                Reatualizar tudo
              </button>
            </div>
          </div>

          {colWProgress && (
            <div className="rounded-xl border border-blue-200 bg-blue-50/70 px-4 py-2.5 text-xs font-medium text-blue-900 flex items-center gap-2">
              <RefreshCw className="w-3.5 h-3.5 animate-spin shrink-0" />
              <span>{colWProgress}</span>
            </div>
          )}

          {colWMessage && (
            <div
              className={`rounded-xl border px-4 py-3 text-xs font-medium ${
                colWMessage.type === "success"
                  ? "border-emerald-200 bg-emerald-50 text-emerald-900"
                  : colWMessage.type === "warning"
                    ? "border-amber-200 bg-amber-50 text-amber-900"
                    : "border-red-200 bg-red-50 text-red-900"
              }`}
            >
              {colWMessage.text}
            </div>
          )}

          {/* Controle Dinâmico do Teto Orçamentário Universal */}
          <div className="rounded-xl border border-indigo-200 bg-indigo-50/45 p-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div className="space-y-0.5 min-w-0">
              <p className="text-xs font-bold text-indigo-950">
                Teto orçamentário universal por selo
              </p>
              <p className="text-[11px] text-indigo-800/90">
                Alterar este valor recalcula automaticamente o Teto Orçamentário, Checklist, Serviços Selos, Relatórios e PDFs.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <div className="flex items-center rounded-xl border border-indigo-300 bg-white overflow-hidden focus-within:ring-2 focus-within:ring-indigo-400">
                <span className="px-2.5 text-xs font-bold text-slate-500 bg-slate-50 border-r border-slate-200 h-[36px] flex items-center">
                  R$
                </span>
                <input
                  type="text"
                  inputMode="decimal"
                  aria-label="Teto orçamentário universal por selo"
                  value={ceilingInput}
                  onChange={(e) => setCeilingInput(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") {
                      e.preventDefault();
                      void handleApplyBudgetCeiling();
                    }
                  }}
                  placeholder="16.200,00"
                  className="w-32 h-[36px] px-2.5 text-xs font-bold font-mono-tabular text-slate-900 focus:outline-none"
                />
              </div>
              <button
                type="button"
                onClick={() => void handleApplyBudgetCeiling()}
                disabled={savingCeiling}
                className="min-h-[36px] px-3.5 rounded-xl bg-indigo-700 hover:bg-indigo-800 disabled:opacity-60 text-white text-xs font-bold transition-colors"
              >
                {savingCeiling ? "Aplicando..." : "Aplicar teto"}
              </button>
              {Math.abs(budgetCeiling - DEFAULT_SELO_TETO_ORCAMENTO) >= 0.01 && (
                <button
                  type="button"
                  onClick={() => void handleApplyBudgetCeiling(DEFAULT_SELO_TETO_ORCAMENTO)}
                  disabled={savingCeiling}
                  className="min-h-[36px] px-3 rounded-xl border border-indigo-200 bg-white hover:bg-indigo-50 text-indigo-800 text-xs font-semibold transition-colors"
                >
                  Restaurar {formatCurrencyBRL(DEFAULT_SELO_TETO_ORCAMENTO)}
                </button>
              )}
            </div>
          </div>

          {ceilingFeedback && (
            <div
              className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium flex items-center justify-between gap-2 ${
                ceilingFeedback.type === "success"
                  ? "border-emerald-200 bg-emerald-50 text-emerald-900"
                  : ceilingFeedback.type === "warning"
                    ? "border-amber-200 bg-amber-50 text-amber-900"
                    : "border-red-200 bg-red-50 text-red-900"
              }`}
            >
              <span>{ceilingFeedback.text}</span>
              <button
                type="button"
                onClick={() => setCeilingFeedback(null)}
                className="text-current opacity-70 hover:opacity-100"
                aria-label="Fechar aviso"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          {/* Barra de Impressão e PDF — Teto Orçamentário */}
          <div className="rounded-xl border border-rose-200 bg-rose-50/35 p-3.5 flex flex-col xl:flex-row xl:items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2.5">
              <span className="text-xs font-bold text-rose-900 whitespace-nowrap">
                Impressão e PDF:
              </span>
              <div
                role="radiogroup"
                aria-label="Seleção de impressão do teto orçamentário"
                className="grid grid-cols-3 gap-1 rounded-xl bg-white border border-rose-200/80 p-1"
              >
                <button
                  type="button"
                  role="radio"
                  aria-checked={printTetoOption === "todos"}
                  onClick={() => setPrintTetoOption("todos")}
                  className={`min-h-[34px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                    printTetoOption === "todos"
                      ? "bg-slate-900 text-white shadow-xs"
                      : "text-slate-700 hover:bg-slate-100"
                  }`}
                >
                  Auditados ({orcamentoResumo.totalAuditados})
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={printTetoOption === "conformes"}
                  onClick={() => setPrintTetoOption("conformes")}
                  className={`min-h-[34px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                    printTetoOption === "conformes"
                      ? "bg-[#176b4d] text-white shadow-xs"
                      : "text-[#176b4d] hover:bg-emerald-50"
                  }`}
                >
                  Conformes ({orcamentoResumo.totalConformes})
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={printTetoOption === "acima"}
                  onClick={() => setPrintTetoOption("acima")}
                  className={`min-h-[34px] px-2.5 rounded-lg text-xs font-bold transition-colors ${
                    printTetoOption === "acima"
                      ? "bg-rose-600 text-white shadow-xs"
                      : "text-rose-700 hover:bg-rose-50"
                  }`}
                >
                  Acima do orçado ({orcamentoResumo.totalAcimaTeto})
                </button>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handlePrintPage}
                disabled={orcamentoResumo.totalAuditados === 0}
                className="min-h-[38px] px-3.5 rounded-xl bg-rose-700 hover:bg-rose-800 disabled:opacity-50 text-white text-xs font-bold flex items-center gap-1.5 transition-colors"
              >
                <Printer className="w-3.5 h-3.5" />
                <span>Imprimir</span>
              </button>
              <button
                type="button"
                onClick={() => void handleExportTetoPdf(false)}
                disabled={exportingPdf || orcamentoResumo.totalAuditados === 0}
                className="min-h-[38px] px-3.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-700 text-xs font-semibold flex items-center gap-1.5 transition-colors"
              >
                <Download className="w-3.5 h-3.5" />
                <span>{exportingPdf ? "Gerando..." : "Baixar PDF"}</span>
              </button>
              <button
                type="button"
                onClick={() => void handleExportTetoPdf(true)}
                disabled={exportingPdf || orcamentoResumo.totalAuditados === 0}
                className="min-h-[38px] px-3.5 rounded-xl border border-rose-200 bg-white hover:bg-rose-50 disabled:opacity-50 text-rose-800 text-xs font-semibold flex items-center gap-1.5 transition-colors"
              >
                <Share2 className="w-3.5 h-3.5" />
                <span>Enviar PDF</span>
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <button
              type="button"
              onClick={() => setTetoListFilter("todos")}
              className={`text-left rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-1 transition-all hover:bg-slate-100/70 ${
                tetoListFilter === "todos" ? "ring-2 ring-slate-400/70" : ""
              }`}
            >
              <div className="text-xs font-medium text-slate-500">Selos auditados</div>
              <div className="text-2xl font-bold font-mono-tabular text-slate-900">
                {orcamentoResumo.totalAuditados}
              </div>
            </button>
            <button
              type="button"
              onClick={() => setTetoListFilter("conformes")}
              className={`text-left rounded-xl border border-emerald-200 bg-emerald-50/60 p-3.5 space-y-1 transition-all hover:bg-emerald-100/60 ${
                tetoListFilter === "conformes" ? "ring-2 ring-emerald-600/70" : ""
              }`}
            >
              <div className="text-xs font-semibold text-emerald-700">Conformes (≤ teto)</div>
              <div className="text-2xl font-bold font-mono-tabular text-emerald-700">
                {orcamentoResumo.totalConformes}
              </div>
            </button>
            <button
              type="button"
              onClick={() => setTetoListFilter("acima")}
              className={`text-left rounded-xl border p-3.5 space-y-1 transition-all ${
                orcamentoResumo.totalAcimaTeto > 0
                  ? "border-rose-200 bg-rose-50/70 hover:bg-rose-100/60"
                  : "border-slate-200 bg-slate-50/70 hover:bg-slate-100/70"
              } ${tetoListFilter === "acima" ? "ring-2 ring-rose-500/70" : ""}`}
            >
              <div
                className={`text-xs font-semibold ${
                  orcamentoResumo.totalAcimaTeto > 0 ? "text-rose-700" : "text-slate-500"
                }`}
              >
                Acima do orçado
              </div>
              <div
                className={`text-2xl font-bold font-mono-tabular ${
                  orcamentoResumo.totalAcimaTeto > 0 ? "text-rose-700" : "text-slate-900"
                }`}
              >
                {orcamentoResumo.totalAcimaTeto}
              </div>
            </button>
            <div
              className={`rounded-xl border p-3.5 space-y-1 ${
                orcamentoResumo.totalExcedente > 0
                  ? "border-rose-200 bg-rose-50/70"
                  : "border-slate-200 bg-slate-50/70"
              }`}
            >
              <div
                className={`text-xs font-semibold ${
                  orcamentoResumo.totalExcedente > 0 ? "text-rose-700" : "text-slate-500"
                }`}
              >
                Estouro acumulado
              </div>
              <div
                className={`text-xl font-bold font-mono-tabular ${
                  orcamentoResumo.totalExcedente > 0 ? "text-rose-700" : "text-slate-900"
                }`}
              >
                {formatCurrencyBRL(orcamentoResumo.totalExcedente)}
              </div>
            </div>
          </div>

          {/* Caixa de Análise Financeira do Projeto (Orçado × Realizado · Economia − Estouro) */}
          {orcamentoResumo.totalAuditados > 0 && (() => {
            const isOver = orcamentoResumo.projetoEstourou;
            const absSaldo = Math.abs(orcamentoResumo.saldoLiquido);
            const barWidth = Math.min(100, Math.max(0, orcamentoResumo.percentualConsumido));
            const barColor = isOver
              ? "bg-rose-600"
              : orcamentoResumo.percentualConsumido >= 90
                ? "bg-amber-500"
                : "bg-[#176b4d]";
            return (
              <div
                className={`rounded-2xl border p-4 space-y-3.5 ${
                  isOver
                    ? "border-rose-300 bg-rose-50/60"
                    : "border-emerald-300 bg-emerald-50/60"
                }`}
              >
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div className="space-y-0.5">
                    <p
                      className={`text-[11px] font-bold uppercase tracking-wider ${
                        isOver ? "text-rose-800" : "text-emerald-800"
                      }`}
                    >
                      Análise financeira do projeto · Teto {formatCurrencyBRL(budgetCeiling)}/selo
                    </p>
                    <h3
                      className={`text-base font-extrabold ${
                        isOver ? "text-rose-900" : "text-[#135940]"
                      }`}
                    >
                      {isOver
                        ? `Projeto acima da meta — estouro líquido de ${formatCurrencyBRL(absSaldo)}`
                        : `Projeto dentro da meta — economia líquida de ${formatCurrencyBRL(absSaldo)}`}
                    </h3>
                    <p className="text-xs text-slate-700">
                      Cálculo: <strong>Economia ({formatCurrencyBRL(orcamentoResumo.totalEconomia)})</strong>{" "}
                      − <strong>Estouro bruto ({formatCurrencyBRL(orcamentoResumo.totalExcedente)})</strong>{" "}
                      ={" "}
                      <strong className={isOver ? "text-rose-700" : "text-[#176b4d]"}>
                        {isOver ? "-" : "+"}
                        {formatCurrencyBRL(absSaldo)}
                      </strong>{" "}
                      ({orcamentoResumo.totalAuditados} selo(s) auditado(s)).
                    </p>
                  </div>
                  <span
                    className={`px-3 py-1.5 rounded-xl border text-xs font-extrabold font-mono-tabular shrink-0 ${
                      isOver
                        ? "bg-white border-rose-300 text-rose-700"
                        : "bg-white border-emerald-300 text-[#176b4d]"
                    }`}
                  >
                    {orcamentoResumo.percentualConsumido.toFixed(1).replace(".", ",")}% do teto total
                  </span>
                </div>

                {/* Barra de consumo do orçamento total */}
                <div className="h-2.5 w-full rounded-full bg-white/90 border border-slate-200 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${barColor}`}
                    style={{ width: `${barWidth}%` }}
                  />
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-2.5">
                  <div className="rounded-xl bg-white border border-slate-200 p-2.5">
                    <p className="text-[10px] font-semibold text-slate-500 uppercase">
                      Orçamento total
                    </p>
                    <p className="text-sm font-bold font-mono-tabular text-slate-900 mt-0.5">
                      {formatCurrencyBRL(orcamentoResumo.totalOrcado)}
                    </p>
                    <p className="text-[10px] text-slate-500">
                      {orcamentoResumo.totalAuditados} × {formatCurrencyBRL(budgetCeiling)}
                    </p>
                  </div>

                  <div className="rounded-xl bg-white border border-slate-200 p-2.5">
                    <p className="text-[10px] font-semibold text-slate-500 uppercase">
                      Realizado (Col. W + itens do app)
                    </p>
                    <p className="text-sm font-bold font-mono-tabular text-slate-900 mt-0.5">
                      {formatCurrencyBRL(orcamentoResumo.totalRealizado)}
                    </p>
                    <p className="text-[10px] text-slate-500">
                      Soma dos selos auditados
                    </p>
                  </div>

                  <div className="rounded-xl bg-white border border-rose-200 p-2.5">
                    <p className="text-[10px] font-semibold text-rose-700 uppercase">
                      (−) Estouro bruto
                    </p>
                    <p className="text-sm font-bold font-mono-tabular text-rose-700 mt-0.5">
                      -{formatCurrencyBRL(orcamentoResumo.totalExcedente)}
                    </p>
                    <p className="text-[10px] text-rose-600">
                      {orcamentoResumo.totalAcimaTeto} selo(s) acima do teto
                    </p>
                  </div>

                  <div className="rounded-xl bg-white border border-emerald-200 p-2.5">
                    <p className="text-[10px] font-semibold text-emerald-700 uppercase">
                      (+) Economia
                    </p>
                    <p className="text-sm font-bold font-mono-tabular text-[#176b4d] mt-0.5">
                      +{formatCurrencyBRL(orcamentoResumo.totalEconomia)}
                    </p>
                    <p className="text-[10px] text-emerald-700">
                      {orcamentoResumo.totalConformes} selo(s) ≤ teto
                    </p>
                  </div>

                  <div
                    className={`rounded-xl border p-2.5 col-span-2 sm:col-span-1 ${
                      isOver
                        ? "bg-rose-700 border-rose-800 text-white"
                        : "bg-[#176b4d] border-[#135940] text-white"
                    }`}
                  >
                    <p className="text-[10px] font-semibold uppercase opacity-90">
                      (=) Saldo líquido
                    </p>
                    <p className="text-sm font-extrabold font-mono-tabular mt-0.5">
                      {isOver ? "-" : "+"}
                      {formatCurrencyBRL(absSaldo)}
                    </p>
                    <p className="text-[10px] opacity-90">
                      {isOver ? "Acima da meta" : "Dentro da meta"}
                    </p>
                  </div>
                </div>
              </div>
            );
          })()}

          {budgetAuditQuality.sealsWithAlerts > 0 && (
            <section
              role="status"
              aria-label="Alertas de integridade financeira"
              className="rounded-xl border border-amber-300 bg-amber-50/80 px-4 py-3 text-xs text-amber-950 space-y-2"
            >
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div className="space-y-1">
                  <p className="font-bold text-amber-950">
                    A base tem {budgetAuditQuality.sealsWithAlerts} selo(s) que precisam de conferência
                  </p>
                  <p className="text-amber-900">
                    O resultado abaixo é calculado com os registros disponíveis. Confira estes sinais antes de usar o total como fechamento financeiro.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setTetoListFilter("revisar")}
                  className="min-h-[36px] px-3 rounded-lg border border-amber-400 bg-white hover:bg-amber-100 text-amber-950 text-xs font-bold shrink-0"
                >
                  Ver selos para revisar
                </button>
              </div>
              <ul className="flex flex-wrap gap-x-5 gap-y-1 text-[11px]">
                {budgetAuditQuality.sealsWithIgnoredDuplicates > 0 && (
                  <li>
                    {budgetAuditQuality.ignoredDuplicateRows} linha(s) repetida(s) consolidadas ·{" "}
                    {formatCurrencyBRL(budgetAuditQuality.ignoredDuplicateValue)} ignorados no total
                  </li>
                )}
                {budgetAuditQuality.sealsWithColWDivergence > 0 && (
                  <li>
                    {budgetAuditQuality.sealsWithColWDivergence} selo(s) com diferença entre cálculo e Col. W ·{" "}
                    diferença absoluta somada {formatCurrencyBRL(budgetAuditQuality.totalColWDifference)}
                  </li>
                )}
                {budgetAuditQuality.sealsWithMixedSources > 0 && (
                  <li>{budgetAuditQuality.sealsWithMixedSources} selo(s) misturam fontes ou arquivos Excel</li>
                )}
                {budgetAuditQuality.sealsWithoutColW > 0 && (
                  <li>{budgetAuditQuality.sealsWithoutColW} selo(s) sem valor original da Col. W</li>
                )}
              </ul>
            </section>
          )}

          {loadingServicosTeto && !servicosTetoLoaded ? (
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-4 py-4 text-xs text-slate-600 flex items-center gap-2">
              <RefreshCw className="w-4 h-4 animate-spin text-rose-700 shrink-0" />
              <span>Carregando base local de serviços dos selos...</span>
            </div>
          ) : orcamentoResumo.totalAuditados === 0 ? (
            <div className="rounded-xl border border-amber-200 bg-amber-50/70 px-4 py-3 text-xs text-amber-900">
              {orcamentoResumo.semValorFinalCount > 0
                ? `Existem ${orcamentoResumo.semValorFinalCount} selos aguardando leitura da Coluna W. Clique em "Conferir e atualizar (Col. W)" acima (com o Apps Script v2.11+ implantado na planilha) para carregar os valores.`
                : "Nenhum registro de serviços selos sincronizado no cache local ainda. Clique em 'Conferir e atualizar (Col. W)' para carregar da Google Planilha."}
            </div>
          ) : (
            <div className="space-y-3">
              {orcamentoResumo.totalAcimaTeto === 0 && budgetAuditQuality.sealsWithAlerts === 0 && (
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 px-4 py-3 text-xs font-semibold text-emerald-900 flex items-center gap-2">
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                  <span>
                    Todos os {orcamentoResumo.totalAuditados} selos auditados estão Conforme (dentro do teto de{" "}
                    {formatCurrencyBRL(budgetCeiling)}).
                  </span>
                </div>
              )}

              {locMissingCount > 0 && (
                <div className="rounded-xl border border-amber-200 bg-amber-50/80 px-4 py-3 text-xs text-amber-950 flex items-start gap-2.5">
                  <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
                  <div className="space-y-0.5">
                    <p className="font-semibold">
                      {locMissingCount} {locMissingCount === 1 ? "selo está" : "selos estão"} com "Localização não informada"
                    </p>
                    <p className="text-amber-900">
                      Esses registros vieram da aba de serviços/Excel com número do selo e Coluna W preenchidos, mas sem localização/Coluna G — por isso linhas de áreas diferentes com o mesmo selo acabam somadas juntas. Clique em <strong>Ajustar</strong> na coluna Serviços para ver a origem, vincular à área correta ou excluir duplicados.
                    </p>
                  </div>
                </div>
              )}

              {canManageDeletes && staleOwnerCleanupTargets.length > 0 && (
                <div className="rounded-xl border border-rose-200 bg-rose-50/80 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2.5 text-xs text-rose-950">
                  <div>
                    <p className="font-bold">
                      {staleOwnerCleanupTargets.length}{" "}
                      {staleOwnerCleanupTargets.length === 1
                        ? "selo possui CPF antigo duplicado no cadastro"
                        : "selos possuem CPFs antigos duplicados no cadastro"}
                    </p>
                    <p className="text-rose-800 text-[11px]">
                      Os serviços pertencem a um único titular, mas há registros antigos extras em <strong>moradores_cpf</strong>. Clique para remover apenas as sobras (links de PDF são preservados).
                    </p>
                  </div>
                  <button
                    type="button"
                    disabled={cleaningDuplicateCpfs}
                    onClick={() => void handleCleanupDuplicateCpfs(staleOwnerCleanupTargets)}
                    className="min-h-[36px] px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 disabled:opacity-60 text-white text-xs font-bold shrink-0"
                  >
                    {cleaningDuplicateCpfs
                      ? "Limpando..."
                      : `Limpar CPFs duplicados (${staleOwnerCleanupTargets.length})`}
                  </button>
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5 rounded-xl bg-slate-100 p-1">
                  <button
                    type="button"
                    onClick={() => setTetoListFilter("todos")}
                    className={`min-h-[38px] px-3 rounded-lg text-xs font-bold transition-colors ${
                      tetoListFilter === "todos"
                        ? "bg-white text-slate-900 shadow-xs"
                        : "text-slate-600"
                    }`}
                  >
                    Auditados ({orcamentoResumo.totalAuditados})
                  </button>
                  <button
                    type="button"
                    onClick={() => setTetoListFilter("conformes")}
                    className={`min-h-[38px] px-3 rounded-lg text-xs font-bold transition-colors ${
                      tetoListFilter === "conformes"
                        ? "bg-[#176b4d] text-white shadow-xs"
                        : "text-[#176b4d]"
                    }`}
                  >
                    Conformes ({orcamentoResumo.totalConformes})
                  </button>
                  <button
                    type="button"
                    onClick={() => setTetoListFilter("revisar")}
                    className="min-h-[38px] px-3 rounded-lg text-xs font-bold transition-colors text-amber-800"
                  >
                    Revisar base ({budgetAuditQuality.sealsWithAlerts})
                  </button>
                  <button
                    type="button"
                    onClick={() => setTetoListFilter("acima")}
                    className={`min-h-[38px] px-3 rounded-lg text-xs font-bold transition-colors ${
                      tetoListFilter === "acima"
                        ? "bg-rose-600 text-white shadow-xs"
                        : "text-rose-700"
                    }`}
                  >
                    Acima do orçado ({orcamentoResumo.totalAcimaTeto})
                  </button>
                </div>

                <div className="relative flex-1 min-w-[260px] max-w-md">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={searchTeto}
                    onChange={(e) => setSearchTeto(e.target.value)}
                    placeholder="Filtrar por selo, localização ou proprietário..."
                    className="w-full min-h-[40px] pl-9 pr-3 rounded-xl border border-slate-200 bg-slate-50 text-xs text-slate-900 focus:bg-white focus:border-rose-400 focus:outline-none"
                  />
                </div>

                {(activeTetoColumnFilterCount > 0 || tetoColumnSort) && (
                  <button
                    type="button"
                    onClick={() => {
                      setTetoColumnFilters({});
                      setTetoColumnSort(null);
                      setOpenTetoColumnFilter(null);
                    }}
                    className="min-h-[40px] px-3 rounded-xl border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-800 text-xs font-bold shrink-0"
                  >
                    Limpar filtros da tabela ({activeTetoColumnFilterCount}{tetoColumnSort ? " + ordem" : ""})
                  </button>
                )}

                <button
                  type="button"
                  onClick={handleRunUnifiedCpfAudit}
                  disabled={applyingCpfAudit}
                  className="min-h-[40px] px-3.5 rounded-xl border border-violet-300 bg-violet-50 hover:bg-violet-100 disabled:opacity-60 text-[#5b21b6] text-xs font-bold inline-flex items-center gap-1.5 shrink-0"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${applyingCpfAudit ? "animate-spin" : ""}`} />
                  <span>Auditoria única CPF</span>
                </button>
              </div>

              {cpfAuditPlan && (
                <div className="rounded-xl border border-violet-200 bg-violet-50/75 px-4 py-3 text-xs text-slate-900 space-y-2.5">
                  <div className="flex flex-wrap items-start justify-between gap-2.5">
                    <div className="space-y-0.5">
                      <p className="font-bold text-[#4c1d95]">
                        Resultado da Auditoria Única CPF (Excel + PDF)
                      </p>
                      <p className="text-[11px] text-slate-700">
                        <strong>{cpfAuditPlan.totalCpfs}</strong> CPF(s) analisado(s) ·{" "}
                        <strong className="text-emerald-800">
                          {cpfAuditPlan.totalConfirmadosExcelPdf} Excel + PDF confirmado(s)
                        </strong>{" "}
                        · {cpfAuditPlan.totalExcelComCadastro} Excel + cadastro (sem CPF no PDF) ·{" "}
                        {cpfAuditPlan.totalExcelLogOnly} só no nome do Excel ·{" "}
                        {cpfAuditPlan.totalPdfOnly} só cadastro/PDF · Nenhum serviço ou
                        adição/supressão manual será excluído.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => setCpfAuditPlan(null)}
                      className="text-slate-500 hover:text-slate-800 p-1"
                      aria-label="Fechar auditoria CPF"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>

                  {cpfAuditPlan.totalAcoes > 0 ? (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg bg-white/90 border border-violet-200 px-3 py-2">
                      <div className="flex flex-wrap gap-x-4 gap-y-1 text-[11px] text-slate-800">
                        {cpfAuditPlan.totalPlanilhasExcelDuplicadasRemover > 0 && (
                          <span className="text-rose-800">
                            <strong>{cpfAuditPlan.totalPlanilhasExcelDuplicadasRemover}</strong>{" "}
                            planilha(s) Excel duplicada(s) ({cpfAuditPlan.totalLinhasExcelDuplicadasRemover} linha(s)) a remover
                          </span>
                        )}
                        {cpfAuditPlan.totalPdfsDesvinculados > 0 && (
                          <span>
                            <strong>{cpfAuditPlan.totalPdfsDesvinculados}</strong> PDF(s) divergente(s) a desvincular
                          </span>
                        )}
                        {cpfAuditPlan.totalPdfsRevinculados > 0 && (
                          <span>
                            <strong>{cpfAuditPlan.totalPdfsRevinculados}</strong> PDF(s) ao CPF correto
                          </span>
                        )}
                        {cpfAuditPlan.totalCadastrosReligados > 0 && (
                          <span>
                            <strong>{cpfAuditPlan.totalCadastrosReligados}</strong> cadastro(s) a religar
                          </span>
                        )}
                        {cpfAuditPlan.totalServicosReligados > 0 && (
                          <span>
                            <strong>{cpfAuditPlan.totalServicosReligados}</strong> serviço(s) a religar ao selo
                          </span>
                        )}
                        {cpfAuditPlan.totalDuplicadosCpfRemover > 0 && (
                          <span>
                            <strong>{cpfAuditPlan.totalDuplicadosCpfRemover}</strong> CPF(s) duplicado(s) a mesclar
                          </span>
                        )}
                        {cpfAuditPlan.totalSelosPdfLimpos > 0 && (
                          <span>
                            <strong>{cpfAuditPlan.totalSelosPdfLimpos}</strong> link(s) errado(s) de selo a limpar
                          </span>
                        )}
                      </div>
                      <button
                        type="button"
                        disabled={applyingCpfAudit}
                        onClick={() => void handleApplyUnifiedCpfAudit()}
                        className="min-h-[36px] px-3.5 py-1.5 rounded-lg bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-60 text-white text-xs font-bold shrink-0"
                      >
                        {applyingCpfAudit
                          ? "Aplicando..."
                          : `Aplicar correções (${cpfAuditPlan.totalAcoes})`}
                      </button>
                    </div>
                  ) : (
                    <div className="flex items-center gap-2 text-emerald-800 font-semibold text-[11px]">
                      <CheckCircle2 className="w-4 h-4 shrink-0" />
                      <span>Nenhum vínculo divergente ou pendente encontrado entre Excel, PDF e CPF.</span>
                    </div>
                  )}

                  {cpfAuditPlan.duplicateExcelVersionGroups.length > 0 && (
                    <div className="rounded-lg border border-rose-200 bg-rose-50/90 px-3 py-2 text-[11px] text-rose-950 space-y-1">
                      <p className="font-bold">
                        Planilhas Excel com versão duplicada (mantém apenas 1 por CPF, sempre preservando a que tem Col. W real):
                      </p>
                      <ul className="list-disc pl-4 space-y-0.5 max-h-36 overflow-y-auto">
                        {cpfAuditPlan.duplicateExcelVersionGroups.slice(0, 20).map((g, idx) => (
                          <li key={`${g.seloLabel}-${g.keptFile}-${idx}`}>
                            <strong>{g.seloLabel}:</strong> mantida{" "}
                            <span className="font-mono">{g.keptFile}</span> ({g.keptRowCount} itens · Col. W{" "}
                            {formatCurrencyBRL(g.keptColWTotal)})
                            {g.keptByColW ? " [preservada por ter Col. W]" : ""} · removida(s){" "}
                            <span className="font-mono">
                              {g.removedFiles
                                .map(
                                  (f) =>
                                    `${f.fileName} (${f.rowCount} itens · Col. W ${formatCurrencyBRL(f.colWTotal)})`,
                                )
                                .join(", ")}
                            </span>
                          </li>
                        ))}
                        {cpfAuditPlan.duplicateExcelVersionGroups.length > 20 && (
                          <li className="font-semibold">
                            ... e mais {cpfAuditPlan.duplicateExcelVersionGroups.length - 20} grupo(s).
                          </li>
                        )}
                      </ul>
                    </div>
                  )}

                  {cpfAuditPlan.issues.length > 0 && (
                    <div className="rounded-lg border border-amber-200 bg-amber-50/90 px-3 py-2 text-[11px] text-amber-950 space-y-1">
                      <p className="font-bold">
                        {cpfAuditPlan.issues.length} ponto(s) para conferência manual:
                      </p>
                      <ul className="list-disc pl-4 space-y-0.5 max-h-48 overflow-y-auto">
                        {cpfAuditPlan.issues.slice(0, 50).map((issue, idx) => (
                          <li key={`${issue.code}-${issue.seloLabel}-${idx}`}>{issue.message}</li>
                        ))}
                        {cpfAuditPlan.issues.length > 50 && (
                          <li className="font-semibold">
                            ... e mais {cpfAuditPlan.issues.length - 50} ponto(s).
                          </li>
                        )}
                      </ul>
                    </div>
                  )}
                </div>
              )}

              {selosOrcamentoFiltrados.length === 0 ? (
                <p className="text-xs text-slate-500 py-4 text-center">
                  {tetoListFilter === "acima" && orcamentoResumo.totalAcimaTeto === 0
                    ? "Nenhum selo acima do teto. Selecione 'Auditados' ou 'Conformes' para ver os selos dentro do orçamento."
                    : "Nenhum selo corresponde ao filtro informado."}
                </p>
              ) : (
                <div className="space-y-3">
                  {allMoradoresCpfCache.length === 0 && (
                    <div className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                      O cadastro local de titulares/CPFs está vazio. Importe ou sincronize a planilha
                      de CPFs para habilitar o cruzamento nesta auditoria.
                    </div>
                  )}
                  <div className="overflow-auto max-h-[70vh] app-scrollbar rounded-xl border border-slate-100">
                    <table className="w-full text-left border-collapse min-w-[820px]">
                      <thead className="sticky top-0 z-10 bg-white shadow-[0_1px_0_rgba(226,232,240,1)]">
                        <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500">
                          {renderTetoColumnHeader("selo", "Selo")}
                          {renderTetoColumnHeader("localizacao", "Localização / Poligonal")}
                          {renderTetoColumnHeader("titular", "Titular / CPF")}
                          {renderTetoColumnHeader("valor", "Valor final (Col. W)", true)}
                          {renderTetoColumnHeader("situacao", "Situação vs Teto", true)}
                          {renderTetoColumnHeader("percentual", "% do teto", true)}
                          {onInspectSeloServicos && (
                            renderTetoColumnHeader("pdf", "OS / Serviços", true)
                          )}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-sm">
                        {selosOrcamentoFiltrados.slice(0, visibleTetoCount).map((item) => {
                          const compTheme = getConstrutoraTheme(item.construtora);
                          const auditServices = (item.servicoIds || [])
                            .map((id) => budgetAuditIndex?.serviceById.get(id))
                            .filter((service): service is ServicoSeloItem => Boolean(service));
                          const auditOwners = matchBudgetAuditOwners(
                            item,
                            auditServices,
                            selosAtivos,
                            allMoradoresCpfCache,
                            budgetAuditIndex,
                          );
                          const logOwners =
                            auditOwners.length === 0
                              ? extractBudgetAuditLogOwners(auditServices)
                              : [];
                          const serviceOwners = Array.from(
                            new Map(
                              [
                                ...auditServices.map((service) =>
                                  String(service.proprietario || "").trim(),
                                ),
                                item.proprietario,
                              ]
                                .filter(Boolean)
                                .map((name) => [normalizeText(name), name]),
                            ).values(),
                          );
                          const effectiveOwners: MoradorCpfItem[] =
                            auditOwners.length > 0
                              ? auditOwners
                              : logOwners.map((lo, idx) => ({
                                  id: `log-owner-${idx}-${lo.cpfDigits || lo.proprietario}`,
                                  localizacao: item.localizacao,
                                  poligonal: item.poligonal,
                                  numero_selo: item.numeroSelo,
                                  proprietario: lo.proprietario || item.proprietario,
                                  cpf: lo.cpfFormatted,
                                  cpf_digits: lo.cpfDigits,
                                  chave_unica: `log-${lo.cpfDigits || lo.proprietario}`,
                                }));
                          const serviceCpfDigits = Array.from(
                            new Set(
                              [
                                ...(item.cpfDigitsList || []),
                                ...(item.cpfDigits ? [item.cpfDigits] : []),
                                ...auditServices.map((s) =>
                                  extractBudgetAuditServiceCpfDigits(s),
                                ),
                              ].filter(Boolean),
                            ),
                          );
                          const linkedPdfMeta = findLinkedPdfMetadata(auditOwners);
                          const ownerMatchStatus = getBudgetAuditOwnerMatchStatus(
                            effectiveOwners,
                            serviceOwners,
                            {
                              source: auditOwners.length > 0 ? "cadastro" : "excel_log_only",
                              linkedPdfCpfDigits: linkedPdfMeta?.cpfDigits,
                              serviceCpfDigits,
                            },
                          );
                          const pdfConfirmedForCpf = Boolean(
                            linkedPdfMeta?.cpfDigits &&
                              ownerMatchStatus === "Titular confere" &&
                              (serviceCpfDigits.length === 0 ||
                                serviceCpfDigits.includes(linkedPdfMeta.cpfDigits)),
                          );
                          const ownerStatusClass =
                            ownerMatchStatus === "CPF não localizado" ||
                            ownerMatchStatus === "Titular não informado na OS" ||
                            ownerMatchStatus === "CPF só no nome do Excel (sem cadastro/PDF)"
                              ? "text-amber-700"
                              : ownerMatchStatus === "Titular confere"
                                ? "text-emerald-700"
                                : "text-rose-700";
                          const canInspect =
                            Boolean(onInspectSeloServicos) &&
                            Boolean(item.localizacao) &&
                            Boolean(item.numeroSelo);
                          const auditPdfHref = buildOptimizedPdfOpenUrl(
                            auditPdfUrlByKey.get(item.key),
                          );
                          return (
                            <React.Fragment key={item.key}>
                              <tr
                                className={item.isAcima ? "hover:bg-rose-50/40" : "hover:bg-slate-50/70"}
                              >
                              <td className="py-3 px-3">
                                <div className="font-bold font-mono-tabular text-slate-900">
                                  Selo {item.numeroSelo}
                                </div>
                                <span
                                  className={`inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold mt-0.5 ${
                                    item.status === "finalizado"
                                      ? "bg-slate-100 text-slate-700"
                                      : item.status === "em_andamento"
                                        ? "bg-amber-50 text-amber-800 border border-amber-200"
                                        : "bg-slate-100 text-slate-500"
                                  }`}
                                >
                                  {item.status === "finalizado"
                                    ? "Finalizado"
                                    : item.status === "em_andamento"
                                      ? "Em andamento"
                                      : `${item.qtdItens} itens`}
                                </span>
                              </td>
                              <td className="py-3 px-3">
                                {item.localizacao ? (
                                  <div className="font-semibold text-slate-900">{item.localizacao}</div>
                                ) : (
                                  <div className="font-medium text-slate-500">Localização não informada</div>
                                )}
                                <div className="flex items-center gap-1.5 mt-0.5 text-xs text-slate-500">
                                  <span
                                    className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[10px] font-bold ${compTheme.badgeClass}`}
                                  >
                                    <span className={`w-1.5 h-1.5 rounded-full ${compTheme.dotClass}`} />
                                    <span>{item.construtora}</span>
                                  </span>
                                  {item.poligonal && <span>· Poligonal {item.poligonal}</span>}
                                </div>
                              </td>
                              <td className="py-3 px-3 text-xs text-slate-700">
                                <div className="font-medium">{item.proprietario || "—"}</div>
                                {auditOwners.length > 0 ? (
                                  <div className="mt-1 space-y-0.5 text-[10px] text-slate-500">
                                    {auditOwners.map((owner) => (
                                      <div key={owner.id}>
                                        {owner.proprietario || "Titular sem nome"} ·{" "}
                                        {maskCpf(owner.cpf_digits || owner.cpf)}
                                        {owner.origem && (auditOwners.length > 1 || ownerMatchStatus !== "Titular confere") && (
                                          <span className="ml-1 text-[9px] uppercase text-slate-400">
                                            ({owner.origem})
                                          </span>
                                        )}
                                      </div>
                                    ))}
                                  </div>
                                ) : logOwners.length > 0 ? (
                                  <div className="mt-1 space-y-0.5 text-[10px] text-slate-500">
                                    {logOwners.map((lo) => (
                                      <div key={lo.cpfDigits || lo.proprietario}>
                                        {lo.proprietario || "Titular sem nome"} ·{" "}
                                        {maskCpf(lo.cpfDigits || lo.cpfFormatted)}
                                      </div>
                                    ))}
                                    <div className="text-[10px] text-sky-700">
                                      Recuperado do nome do arquivo Excel
                                    </div>
                                  </div>
                                ) : null}
                                <div className={`mt-1 text-[10px] font-semibold ${ownerStatusClass}`}>
                                  {ownerMatchStatus}
                                </div>
                                {ownerMatchStatus === "Divergência CPF: PDF ≠ Excel" && linkedPdfMeta && (
                                  <div className="mt-0.5 text-[10px] text-rose-700">
                                    PDF: {linkedPdfMeta.proprietario || "Arquivo divergente"} ·{" "}
                                    {maskCpf(linkedPdfMeta.cpfDigits)}
                                  </div>
                                )}
                                {pdfConfirmedForCpf && (
                                  <div className="mt-0.5 text-[10px] text-emerald-700/90">
                                    CPF único Excel + PDF confirmado
                                  </div>
                                )}
                                {canManageDeletes && staleOwnerCleanupByKey.has(item.key) && (
                                  <button
                                    type="button"
                                    disabled={cleaningDuplicateCpfs}
                                    onClick={() => {
                                      const target = staleOwnerCleanupByKey.get(item.key);
                                      if (target) void handleCleanupDuplicateCpfs([target]);
                                    }}
                                    className="mt-1.5 inline-flex items-center px-2 py-0.5 rounded-md border border-rose-300 bg-rose-50 hover:bg-rose-100 disabled:opacity-60 text-[10px] font-bold text-rose-800"
                                  >
                                    Manter só {staleOwnerCleanupByKey.get(item.key)?.keep.proprietario.split(/\s+/).slice(0, 2).join(" ")}
                                  </button>
                                )}
                                {serviceOwners.length > 1 && (() => {
                                  const groups = new Map<
                                    string,
                                    {
                                      ownerNorm: string;
                                      label: string;
                                      items: ServicoSeloItem[];
                                      total: number;
                                      files: Set<string>;
                                    }
                                  >();
                                  for (const srv of auditServices) {
                                    const label = String(srv.proprietario || "").trim() || "Sem titular";
                                    const ownerNorm = normalizeArea(label);
                                    let grp = groups.get(ownerNorm);
                                    if (!grp) {
                                      grp = {
                                        ownerNorm,
                                        label,
                                        items: [],
                                        total: 0,
                                        files: new Set<string>(),
                                      };
                                      groups.set(ownerNorm, grp);
                                    }
                                    grp.items.push(srv);
                                    const vf = getItemValorFinal(srv);
                                    if (vf !== null) grp.total = Math.round((grp.total + vf) * 100) / 100;
                                    const orig = getServicoOrigemInfo(srv);
                                    if (orig.label) grp.files.add(orig.label);
                                  }
                                  if (groups.size <= 1) return null;
                                  return (
                                    <div className="mt-1.5 rounded-lg border border-rose-200 bg-rose-50/60 p-2 space-y-1.5">
                                      <div className="text-[10px] font-bold text-rose-900">
                                        {groups.size} titulares misturados nos serviços:
                                      </div>
                                      {Array.from(groups.values()).map((grp) => {
                                        const isConfirming =
                                          confirmRemoveServiceOwner?.auditKey === item.key &&
                                          confirmRemoveServiceOwner?.ownerNorm === grp.ownerNorm;
                                        const isRemoving =
                                          removingServiceOwnerKey === `${item.key}::${grp.ownerNorm}`;
                                        return (
                                          <div
                                            key={grp.ownerNorm}
                                            className="rounded border border-rose-100 bg-white px-2 py-1 text-[10px] space-y-0.5"
                                          >
                                            <div className="font-semibold text-slate-900">
                                              {grp.label}
                                            </div>
                                            <div className="text-slate-600 font-mono-tabular">
                                              {grp.items.length} itens · {formatCurrencyBRL(grp.total)}
                                            </div>
                                            {grp.files.size > 0 && (
                                              <div className="text-[9px] text-slate-400 break-all">
                                                {Array.from(grp.files).slice(0, 2).join(" | ")}
                                              </div>
                                            )}
                                            {canManageDeletes && (
                                              <div className="pt-0.5 flex flex-wrap items-center gap-1.5">
                                                {isConfirming ? (
                                                  <>
                                                    <button
                                                      type="button"
                                                      disabled={isRemoving}
                                                      onClick={() =>
                                                        void handleRemoveServiceOwnerItems(
                                                          item.key,
                                                          grp.ownerNorm,
                                                          grp.label,
                                                          grp.items,
                                                        )
                                                      }
                                                      className="px-1.5 py-0.5 rounded bg-rose-700 hover:bg-rose-800 text-white font-bold disabled:opacity-60"
                                                    >
                                                      {isRemoving ? "Removendo..." : `Confirmar excluir ${grp.items.length}`}
                                                    </button>
                                                    <button
                                                      type="button"
                                                      disabled={isRemoving}
                                                      onClick={() => setConfirmRemoveServiceOwner(null)}
                                                      className="px-1.5 py-0.5 rounded border border-slate-300 bg-white text-slate-600"
                                                    >
                                                      Cancelar
                                                    </button>
                                                  </>
                                                ) : (
                                                  <button
                                                    type="button"
                                                    disabled={Boolean(removingServiceOwnerKey)}
                                                    onClick={() =>
                                                      setConfirmRemoveServiceOwner({
                                                        auditKey: item.key,
                                                        ownerNorm: grp.ownerNorm,
                                                      })
                                                    }
                                                    className="text-rose-700 hover:text-rose-900 font-bold underline"
                                                  >
                                                    Remover estes {grp.items.length} itens
                                                  </button>
                                                )}
                                              </div>
                                            )}
                                          </div>
                                        );
                                      })}
                                    </div>
                                  );
                                })()}
                              </td>
                              <td className="py-3 px-3 text-right font-bold font-mono-tabular text-slate-900">
                                {formatCurrencyBRL(item.valorFinalTotal)}
                                <div className="mt-1 text-[10px] font-medium leading-tight text-slate-600">
                                  Original: {formatCurrencyBRL(item.valorOriginalTotal ?? 0)}
                                  · Adições: +{formatCurrencyBRL(item.valorAdicoesTotal ?? 0)}
                                  · Supressões: −{formatCurrencyBRL(item.valorSupressoesTotal ?? 0)}
                                </div>
                                {item.divergenciaColW && item.valorColWTotal !== undefined && (
                                  <div className="mt-1 text-[10px] font-medium leading-tight text-amber-800">
                                    Conferência do cálculo · diferença:{" "}
                                    {formatCurrencyBRL(Math.abs((item.valorCalculadoComWTotal ?? item.valorCalculadoTotal ?? item.valorFinalTotal) - item.valorColWTotal))}
                                  </div>
                                )}
                                {(item.linhasImportadasSemW ?? 0) > 0 && (
                                  <div className="mt-1 text-[10px] font-bold leading-tight text-rose-700">
                                    {item.linhasImportadasSemW} linha(s) importada(s) sem Col. W; total do selo incompleto.
                                  </div>
                                )}
                                {(item.duplicatasIgnoradas ?? 0) > 0 && (
                                  <div className="mt-1 text-[10px] font-bold leading-tight text-amber-800">
                                    {item.duplicatasIgnoradas} linha(s) repetida(s) consolidadas ·{" "}
                                    {formatCurrencyBRL(item.valorDuplicadoIgnorado ?? 0)} fora do total calculado
                                  </div>
                                )}
                                {typeof item.valorColWTotal !== "number" && (
                                  <div className="mt-1 text-[10px] font-semibold leading-tight text-amber-800">
                                    Sem valor original da Col. W; total baseado em dados calculados
                                  </div>
                                )}
                                {item.origensMixtas && item.origensResumo && (
                                  <div className="mt-1 text-[10px] font-semibold leading-tight text-amber-800">
                                    {item.origensResumo}
                                  </div>
                                )}
                                {(() => {
                                  const originGroups = new Map<
                                    string,
                                    {
                                      key: string;
                                      kind: "planilha" | "excel" | "app";
                                      label: string;
                                      items: ServicoSeloItem[];
                                      total: number;
                                    }
                                  >();
                                  for (const srv of auditServices) {
                                    const orig = getServicoOrigemInfo(srv);
                                    const groupKey =
                                      orig.kind === "planilha"
                                        ? "planilha-google"
                                        : orig.kind === "app"
                                          ? "incluido-app"
                                          : `excel::${orig.label}`;
                                    const groupLabel =
                                      orig.kind === "planilha"
                                        ? "Planilha Google"
                                        : orig.kind === "app"
                                          ? "Incluído no app"
                                          : orig.label;
                                    let grp = originGroups.get(groupKey);
                                    if (!grp) {
                                      grp = {
                                        key: groupKey,
                                        kind: orig.kind,
                                        label: groupLabel,
                                        items: [],
                                        total: 0,
                                      };
                                      originGroups.set(groupKey, grp);
                                    }
                                    grp.items.push(srv);
                                    const vf = getItemValorFinal(srv);
                                    if (vf !== null) {
                                      grp.total = Math.round((grp.total + vf) * 100) / 100;
                                    }
                                  }
                                  const removableOrigins = Array.from(originGroups.values()).filter(
                                    (g) => g.kind !== "app",
                                  );
                                  if (removableOrigins.length <= 1) return null;
                                  return (
                                    <div className="mt-2 rounded-lg border border-amber-200 bg-amber-50/70 p-2 text-left space-y-1.5 font-normal">
                                      <div className="text-[10px] font-bold text-amber-900">
                                        {removableOrigins.length} origens misturadas neste selo:
                                      </div>
                                      {Array.from(originGroups.values()).map((grp) => {
                                        const confirmKey = `origin::${grp.key}`;
                                        const isConfirming =
                                          confirmRemoveServiceOwner?.auditKey === item.key &&
                                          confirmRemoveServiceOwner?.ownerNorm === confirmKey;
                                        const isRemoving =
                                          removingServiceOwnerKey === `${item.key}::${confirmKey}`;
                                        return (
                                          <div
                                            key={grp.key}
                                            className="rounded border border-amber-100 bg-white px-2 py-1 text-[10px] space-y-0.5"
                                          >
                                            <div className="font-semibold text-slate-900 break-all">
                                              {grp.label}
                                            </div>
                                            <div className="text-slate-600 font-mono-tabular">
                                              {grp.items.length} itens · {formatCurrencyBRL(grp.total)}
                                            </div>
                                            {canManageDeletes && grp.kind !== "app" && (
                                              <div className="pt-0.5 flex flex-wrap items-center gap-1.5">
                                                {isConfirming ? (
                                                  <>
                                                    <button
                                                      type="button"
                                                      disabled={isRemoving}
                                                      onClick={() =>
                                                        void handleRemoveServiceOwnerItems(
                                                          item.key,
                                                          confirmKey,
                                                          grp.label,
                                                          grp.items,
                                                        )
                                                      }
                                                      className="px-1.5 py-0.5 rounded bg-rose-700 hover:bg-rose-800 text-white font-bold disabled:opacity-60"
                                                    >
                                                      {isRemoving ? "Removendo..." : `Confirmar excluir ${grp.items.length}`}
                                                    </button>
                                                    <button
                                                      type="button"
                                                      disabled={isRemoving}
                                                      onClick={() => setConfirmRemoveServiceOwner(null)}
                                                      className="px-1.5 py-0.5 rounded border border-slate-300 bg-white text-slate-600"
                                                    >
                                                      Cancelar
                                                    </button>
                                                  </>
                                                ) : (
                                                  <button
                                                    type="button"
                                                    disabled={Boolean(removingServiceOwnerKey)}
                                                    onClick={() =>
                                                      setConfirmRemoveServiceOwner({
                                                        auditKey: item.key,
                                                        ownerNorm: confirmKey,
                                                      })
                                                    }
                                                    className="text-rose-700 hover:text-rose-900 font-bold underline"
                                                  >
                                                    Remover estes {grp.items.length} itens
                                                  </button>
                                                )}
                                              </div>
                                            )}
                                          </div>
                                        );
                                      })}
                                    </div>
                                  );
                                })()}
                              </td>
                              <td className="py-3 px-3 text-right font-mono-tabular">
                                {(item.linhasImportadasSemW ?? 0) > 0 ? (
                                  <span className="font-semibold text-rose-700">W pendente</span>
                                ) : item.isAcima ? (
                                  <span className="font-bold text-rose-700">
                                    Acima +{formatCurrencyBRL(item.excedente)}
                                  </span>
                                ) : (
                                  <span className="font-semibold text-emerald-700">
                                    Conforme (folga {formatCurrencyBRL(Math.abs(item.excedente))})
                                  </span>
                                )}
                              </td>
                              <td className="py-3 px-3 text-right">
                                <span
                                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-xs font-bold font-mono-tabular ${
                                    item.isAcima
                                      ? "bg-rose-50 border-rose-200 text-rose-800"
                                      : "bg-emerald-50 border-emerald-200 text-emerald-800"
                                  }`}
                                >
                                  {(item.linhasImportadasSemW ?? 0) > 0 ? "—" : `${formatDecimal(item.percentualTeto, 1)}%`}
                                </span>
                              </td>
                              {(onInspectSeloServicos || !item.localizacao) && (
                                <td className="py-3 px-3">
                                  <div className="flex flex-col items-end gap-1">
                                    {auditPdfHref ? (
                                      <a
                                        href={auditPdfHref}
                                        target="_blank"
                                        rel="noopener noreferrer"
                                        aria-label={`Abrir OS em PDF do selo ${item.numeroSelo}`}
                                        className="min-h-[34px] px-2.5 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap transition-colors"
                                      >
                                        <FileText className="w-3.5 h-3.5" />
                                        <span>Abrir OS (PDF)</span>
                                        <ExternalLink className="w-3 h-3" />
                                      </a>
                                    ) : (
                                      <button
                                        type="button"
                                        disabled
                                        title="Nenhum PDF de OS está vinculado a este selo."
                                        aria-label={`PDF da OS não vinculado ao selo ${item.numeroSelo}`}
                                        className="min-h-[34px] px-2.5 rounded-lg border border-slate-200 bg-slate-100 text-slate-500 text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap cursor-not-allowed"
                                      >
                                        <FileText className="w-3.5 h-3.5" />
                                        <span>PDF não vinculado</span>
                                      </button>
                                    )}
                                  {item.localizacao ? (
                                    <button
                                      type="button"
                                      disabled={!canInspect}
                                      onClick={() =>
                                        onInspectSeloServicos?.({
                                          localizacao: item.localizacao,
                                          poligonal: item.poligonal,
                                          numeroSelo: item.numeroSelo,
                                          servicoIds: item.servicoIds || [],
                                        })
                                      }
                                      className="min-h-[34px] px-2.5 rounded-lg border border-violet-200 bg-violet-50/80 hover:bg-violet-100 disabled:opacity-40 text-[#5b21b6] text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap transition-colors"
                                    >
                                      <Wrench className="w-3 h-3" />
                                      <span>Ver serviços</span>
                                    </button>
                                  ) : (
                                    <button
                                      type="button"
                                      onClick={() => openOrphanInspector(item)}
                                      className="min-h-[34px] px-2.5 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-950 text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap transition-colors"
                                    >
                                      <AlertTriangle className="w-3 h-3 text-amber-700" />
                                      <span>Ajustar ({item.qtdItens})</span>
                                    </button>
                                  )}
                                  </div>
                                </td>
                              )}
                              </tr>
                            </React.Fragment>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  {selosOrcamentoFiltrados.length > visibleTetoCount && (
                    <button
                      type="button"
                      onClick={() => setVisibleTetoCount((c) => c + LIST_PAGE_SIZE)}
                      className="w-full min-h-[42px] rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700"
                    >
                      Mostrar mais ({selosOrcamentoFiltrados.length - visibleTetoCount} restantes)
                    </button>
                  )}
                </div>
              )}
            </div>
          )}
        </section>

        <ServiceUnitPriceStudyPanel
          servicos={allServicosCache}
          areas={areas}
          selos={selosAtivos}
          construtora={construtora || undefined}
          localizacao={localizacao || undefined}
          onPrintStudy={handlePrintPriceStudy}
          onInspectSeloServicos={onInspectSeloServicos}
        />
        </>
      )}
      </div>

      {/* VERSÃO FORMATADA EXCLUSIVA PARA IMPRESSÃO (window.print) */}
      <div className="hidden print:block space-y-4 text-slate-900 bg-white">
        {activeSubTab === "geral" && data && (
          <div className="space-y-4">
            <div className="border-b-2 border-[#176b4d] pb-3 flex items-end justify-between">
              <div>
                <h1 className="text-xl font-bold text-[#176b4d]">Checklist de Obras — Resumo Geral</h1>
                <p className="text-xs text-slate-600">
                  {hasResumoFilter
                    ? `Filtro personalizado: ${[construtora, localizacao].filter(Boolean).join(" · ")}`
                    : `Período: ${formatDateBR(data.resumo.inicio)} a ${formatDateBR(data.resumo.fim)} · Todas as construtoras`}
                </p>
              </div>
              <span className="text-[11px] text-slate-500">
                Gerado em {new Date().toLocaleDateString("pt-BR")}
              </span>
            </div>

            {!construtora.trim() && !localizacao.trim() && (
              <div className="grid grid-cols-6 gap-2 text-center">
                <div className="border border-slate-300 rounded-lg p-2">
                  <div className="text-[10px] text-slate-500">Em andam.</div>
                  <div className="text-base font-bold font-mono-tabular">{totalEmAndamento}</div>
                </div>
                <div className="border border-slate-300 rounded-lg p-2">
                  <div className="text-[10px] text-slate-500">Finalizados</div>
                  <div className="text-base font-bold font-mono-tabular">{data.resumo.finalizados}</div>
                </div>
                <div className="border border-slate-300 rounded-lg p-2">
                  <div className="text-[10px] text-slate-500">Total selos</div>
                  <div className="text-base font-bold font-mono-tabular">{data.resumo.total_selos ?? 0}</div>
                </div>
                <div className="border border-slate-300 rounded-lg p-2">
                  <div className="text-[10px] text-slate-500">% Executado</div>
                  <div className="text-base font-bold font-mono-tabular text-[#176b4d]">
                    {data.resumo.percentual_executado !== null && data.resumo.percentual_executado !== undefined
                      ? `${formatDecimal(data.resumo.percentual_executado, 1)}%`
                      : "—"}
                  </div>
                </div>
                <div className="border border-slate-300 rounded-lg p-2">
                  <div className="text-[10px] text-slate-500">Média efetivo</div>
                  <div className="text-base font-bold font-mono-tabular">
                    {formatDecimal(data.resumo.media_efetivo, 2)}
                  </div>
                </div>
                <div className="border border-slate-300 rounded-lg p-2">
                  <div className="text-[10px] text-slate-500">Tempo médio</div>
                  <div className="text-base font-bold font-mono-tabular">
                    {data.resumo.tempo_medio_execucao !== null && data.resumo.tempo_medio_execucao !== undefined
                      ? `${formatDecimal(data.resumo.tempo_medio_execucao, 1)} d`
                      : "—"}
                  </div>
                </div>
              </div>
            )}

            {resumoPorLocalizacao.length > 0 && (
              <div>
                <h2 className="text-sm font-bold mb-1.5">Resumo por Localização</h2>
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-300 bg-slate-100">
                      <th className="py-1.5 px-2">Localização</th>
                      <th className="py-1.5 px-2">Construtora</th>
                      <th className="py-1.5 px-2 text-right">Em andam.</th>
                      <th className="py-1.5 px-2 text-right">Finaliz.</th>
                      <th className="py-1.5 px-2 text-right">Média (d)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {resumoPorLocalizacao.map((loc) => (
                      <tr key={loc.localizacao}>
                        <td className="py-1 px-2 font-semibold">{loc.localizacao}</td>
                        <td className="py-1 px-2">{loc.construtora}</td>
                        <td className="py-1 px-2 text-right font-mono-tabular">{loc.emAndamento}</td>
                        <td className="py-1 px-2 text-right font-mono-tabular">{loc.finalizados}</td>
                        <td className="py-1 px-2 text-right font-mono-tabular">
                          {loc.mediaDias !== null ? formatDecimal(loc.mediaDias, 1) : "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {emAndamentoAgrupados.length > 0 && (
              <div>
                <h2 className="text-sm font-bold mb-1.5">
                  Selos em Andamento ({emAndamentoDetalhados.length})
                </h2>
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-300 bg-slate-100">
                      <th className="py-1.5 px-2">Selo</th>
                      <th className="py-1.5 px-2">Localização</th>
                      <th className="py-1.5 px-2">Polig.</th>
                      <th className="py-1.5 px-2">Início</th>
                      <th className="py-1.5 px-2">Situação</th>
                      <th className="py-1.5 px-2 text-right">Dias</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {emAndamentoAgrupados.map((group) => (
                      <React.Fragment key={group.localizacao}>
                        <tr className="bg-blue-50 border-y border-slate-300">
                          <td colSpan={5} className="py-1 px-2 font-bold text-blue-950">
                            {group.localizacao}
                          </td>
                          <td className="py-1 px-2 text-right font-mono-tabular font-semibold text-blue-900">
                            {group.items.length} {group.items.length === 1 ? "selo" : "selos"}
                          </td>
                        </tr>
                        {group.items.map((selo, idx) => (
                          <tr key={`${selo.localizacao}-${selo.poligonal}-${selo.numero_selo}-${idx}`}>
                            <td className="py-1 px-2 font-bold font-mono-tabular">{selo.numero_selo}</td>
                            <td className="py-1 px-2">{selo.localizacao}</td>
                            <td className="py-1 px-2">{selo.poligonal}</td>
                            <td className="py-1 px-2 font-mono-tabular">
                              {selo.data_inicio ? formatDateBR(selo.data_inicio) : "—"}
                            </td>
                            <td className="py-1 px-2">Em and.</td>
                            <td className="py-1 px-2 text-right font-mono-tabular">
                              {selo.dias_em_andamento !== null ? selo.dias_em_andamento : "—"}
                            </td>
                          </tr>
                        ))}
                      </React.Fragment>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {finalizadosAgrupados.length > 0 && (
              <div>
                <h2 className="text-sm font-bold mb-1.5">
                  Selos Finalizados ({data.finalizados.length})
                </h2>
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-300 bg-slate-100">
                      <th className="py-1.5 px-2">Selo</th>
                      <th className="py-1.5 px-2">Localização</th>
                      <th className="py-1.5 px-2">Polig.</th>
                      <th className="py-1.5 px-2">Início</th>
                      <th className="py-1.5 px-2">Fim</th>
                      <th className="py-1.5 px-2 text-right">Dias</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {finalizadosAgrupados.map((group) => (
                      <React.Fragment key={group.localizacao}>
                        <tr className="bg-emerald-50 border-y border-slate-300">
                          <td colSpan={5} className="py-1 px-2 font-bold text-[#176b4d]">
                            {group.localizacao}
                          </td>
                          <td className="py-1 px-2 text-right font-mono-tabular font-semibold text-[#176b4d]">
                            {group.items.length} {group.items.length === 1 ? "selo" : "selos"}
                          </td>
                        </tr>
                        {group.items.map((selo, idx) => (
                          <tr key={`${selo.localizacao}-${selo.poligonal}-${selo.numero_selo}-${idx}`}>
                            <td className="py-1 px-2 font-bold font-mono-tabular">{selo.numero_selo}</td>
                            <td className="py-1 px-2">{selo.localizacao}</td>
                            <td className="py-1 px-2">{selo.poligonal}</td>
                            <td className="py-1 px-2 font-mono-tabular">{formatDateBR(selo.data_inicio)}</td>
                            <td className="py-1 px-2 font-mono-tabular">{formatDateBR(selo.data_fim)}</td>
                            <td className="py-1 px-2 text-right font-mono-tabular">{selo.duracao_dias}</td>
                          </tr>
                        ))}
                      </React.Fragment>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {activeSubTab === "prazos" && (
          <div className="space-y-4">
            <div className="border-b-2 border-blue-700 pb-3 flex items-end justify-between">
              <div>
                <h1 className="text-xl font-bold text-blue-800">
                  Checklist de Obras — Previsão e Controle de Prazos
                </h1>
                <p className="text-xs text-slate-600">
                  Seleção:{" "}
                  {printPrazoOption === "todos"
                    ? "Todos os selos em andamento"
                    : printPrazoOption === "em_atraso"
                      ? "Somente selos em atraso"
                      : "Somente selos no prazo"}{" "}
                  · {construtora || "Todas as construtoras"}
                  {localizacao ? ` · ${localizacao}` : ""}
                </p>
              </div>
              <span className="text-[11px] text-slate-500">
                Gerado em {new Date().toLocaleDateString("pt-BR")}
              </span>
            </div>

            <div className="grid grid-cols-4 gap-2 text-center">
              <div className="border border-slate-300 rounded-lg p-2">
                <div className="text-[10px] text-slate-500">Em andamento</div>
                <div className="text-base font-bold font-mono-tabular">{controlePrazos.totalEmAndamento}</div>
              </div>
              <div className="border border-rose-300 rounded-lg p-2">
                <div className="text-[10px] text-rose-700">Em atraso</div>
                <div className="text-base font-bold font-mono-tabular text-rose-700">
                  {controlePrazos.emAtrasoCount}
                </div>
              </div>
              <div className="border border-emerald-300 rounded-lg p-2">
                <div className="text-[10px] text-[#176b4d]">No prazo</div>
                <div className="text-base font-bold font-mono-tabular text-[#176b4d]">
                  {controlePrazos.dentroPrazoCount}
                </div>
              </div>
              <div className="border border-slate-300 rounded-lg p-2">
                <div className="text-[10px] text-slate-500">Sem média</div>
                <div className="text-base font-bold font-mono-tabular">{controlePrazos.semReferenciaCount}</div>
              </div>
            </div>

            {isDesktop && printIncluirPrevisoes && previsoesContrato && (
              <>
                {!construtora.trim() &&
                  !localizacao.trim() &&
                  previsoesContrato.porConstrutora.length > 0 && (
                  <div>
                    <h2 className="text-sm font-bold mb-1.5">Previsão Global de Contrato por Construtora</h2>
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="border-b border-slate-300 bg-slate-100">
                          <th className="py-1.5 px-2">Construtora</th>
                          <th className="py-1.5 px-2 text-right">Entregues / Est.</th>
                          <th className="py-1.5 px-2 text-right">Restantes</th>
                          <th className="py-1.5 px-2 text-right">Tempo médio</th>
                          <th className="py-1.5 px-2 text-right">Ritmo</th>
                          <th className="py-1.5 px-2 text-right">Previsão</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {previsoesContrato.porConstrutora.map((c) => (
                          <tr key={c.construtora}>
                            <td className="py-1 px-2 font-semibold">{c.construtora}</td>
                            <td className="py-1 px-2 text-right font-mono-tabular">
                              {c.finalizados}/{c.totalEstimado}
                            </td>
                            <td className="py-1 px-2 text-right font-mono-tabular">{c.restantes}</td>
                            <td className="py-1 px-2 text-right font-mono-tabular">
                              {c.tempoMedioExecucaoDias !== null
                                ? `${formatDecimal(c.tempoMedioExecucaoDias, 1)} d`
                                : "—"}
                            </td>
                            <td className="py-1 px-2 text-right font-mono-tabular">
                              {c.mediaDiasPorEntrega !== null
                                ? `${formatDecimal(c.mediaDiasPorEntrega, 2)} d/s`
                                : "—"}
                            </td>
                            <td className="py-1 px-2 text-right font-bold text-blue-800">
                              {c.concluido
                                ? "Concluído"
                                : c.dataPrevisaoIso
                                  ? formatDateBR(c.dataPrevisaoIso)
                                  : "Sem histórico"}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                {previsoesContrato.porArea.length > 0 && (
                  <div>
                    <h2 className="text-sm font-bold mb-1.5">Previsão de Término por Área</h2>
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="border-b border-slate-300 bg-slate-100">
                          <th className="py-1.5 px-2">Área / Localização</th>
                          <th className="py-1.5 px-2">Construtora</th>
                          <th className="py-1.5 px-2 text-right">Entreg. / Est.</th>
                          <th className="py-1.5 px-2 text-right">Rest.</th>
                          <th className="py-1.5 px-2 text-right">Média</th>
                          <th className="py-1.5 px-2 text-right">Previsão</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {previsoesContrato.porArea.map((a) => (
                          <tr key={a.localizacao}>
                            <td className="py-1 px-2 font-semibold">{a.localizacao}</td>
                            <td className="py-1 px-2">{a.construtora}</td>
                            <td className="py-1 px-2 text-right font-mono-tabular">
                              {a.finalizados}/{a.totalEstimado}
                            </td>
                            <td className="py-1 px-2 text-right font-mono-tabular">{a.restantes}</td>
                            <td className="py-1 px-2 text-right font-mono-tabular">
                              {a.tempoMedioExecucaoDias !== null
                                ? `${formatDecimal(a.tempoMedioExecucaoDias, 1)} d`
                                : "—"}
                            </td>
                            <td className="py-1 px-2 text-right font-bold text-blue-800">
                              {a.concluida
                                ? "Concluída"
                                : a.dataPrevisaoIso
                                  ? formatDateBR(a.dataPrevisaoIso)
                                  : "Aguardando"}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </>
            )}

            <div>
              <h2 className="text-sm font-bold mb-1.5">
                Controle de Prazos ({prazosParaImpressao.length} selos)
              </h2>
              {prazosParaImpressao.length === 0 ? (
                <p className="text-xs text-slate-500">Nenhum selo encontrado para esta seleção.</p>
              ) : (
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-300 bg-slate-100">
                      <th className="py-1.5 px-2">Selo</th>
                      <th className="py-1.5 px-2">Localização</th>
                      <th className="py-1.5 px-2">Construtora</th>
                      <th className="py-1.5 px-2">Polig.</th>
                      <th className="py-1.5 px-2">Início</th>
                      <th className="py-1.5 px-2 text-right">Em exec.</th>
                      <th className="py-1.5 px-2 text-right">Média</th>
                      <th className="py-1.5 px-2 text-right">Situação</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {prazosParaImpressao.map((item) => (
                      <tr key={item.id}>
                        <td className="py-1 px-2 font-bold font-mono-tabular">Selo {item.numeroSelo}</td>
                        <td className="py-1 px-2">{item.localizacao}</td>
                        <td className="py-1 px-2">{item.construtora}</td>
                        <td className="py-1 px-2">{item.poligonal}</td>
                        <td className="py-1 px-2 font-mono-tabular">{formatDateBR(item.dataInicio)}</td>
                        <td className="py-1 px-2 text-right font-mono-tabular">{item.diasEmAndamento} d</td>
                        <td className="py-1 px-2 text-right font-mono-tabular">
                          {item.mediaReferenciaDias !== null
                            ? `${formatDecimal(item.mediaReferenciaDias, 1)} d`
                            : "—"}
                        </td>
                        <td className="py-1 px-2 text-right font-bold">
                          {item.statusPrazo === "em_atraso" ? (
                            <span className="text-rose-700">
                              Em atraso (+{formatDecimal(item.diferencaDias ?? 0, 1)} d)
                            </span>
                          ) : item.statusPrazo === "dentro_do_prazo" ? (
                            <span className="text-[#176b4d]">No prazo</span>
                          ) : (
                            <span className="text-slate-500">Sem média</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        )}

        {isDesktop && activeSubTab === "teto" && priceStudyPrintPayload && (
          <div className="space-y-4">
            <div className="border-b-2 border-indigo-700 pb-3 flex items-end justify-between">
              <div>
                <h1 className="text-xl font-bold text-indigo-900">
                  Estudo de Preços Unitários (SINAPI / Serviços)
                </h1>
                <p className="text-xs text-slate-600">
                  Agrupamento:{" "}
                  {priceStudyPrintPayload.study.groupMode === "sinapi"
                    ? "Código SINAPI"
                    : "Descrição do serviço"}{" "}
                  · Filtro:{" "}
                  {priceStudyPrintPayload.statusFilter === "iguais"
                    ? "Somente preços iguais"
                    : priceStudyPrintPayload.statusFilter === "divergentes"
                      ? "Somente preços diferentes"
                      : "Todos (iguais e diferentes)"}
                  {construtora ? ` · ${construtora}` : " · Todas as construtoras"}
                  {localizacao ? ` · ${localizacao}` : ""}
                  {priceStudyPrintPayload.searchTerm
                    ? ` · Busca: "${priceStudyPrintPayload.searchTerm}"`
                    : ""}
                </p>
              </div>
              <span className="text-[11px] text-slate-500">
                Gerado em {new Date().toLocaleDateString("pt-BR")}
              </span>
            </div>

            <div className="grid grid-cols-4 gap-2 text-center">
              <div className="border border-slate-300 rounded-lg p-2">
                <p className="text-[10px] text-slate-500">Serviços repetidos</p>
                <p className="text-sm font-bold text-slate-900">
                  {priceStudyPrintPayload.study.totalServicosRepetidos}
                </p>
              </div>
              <div className="border border-emerald-300 rounded-lg p-2">
                <p className="text-[10px] text-emerald-700">Preços iguais</p>
                <p className="text-sm font-bold text-[#176b4d]">
                  {priceStudyPrintPayload.study.totalPrecosIguais}
                </p>
              </div>
              <div className="border border-rose-300 rounded-lg p-2">
                <p className="text-[10px] text-rose-700">Preços diferentes</p>
                <p className="text-sm font-bold text-rose-700">
                  {priceStudyPrintPayload.study.totalPrecosDivergentes}
                </p>
              </div>
              <div className="border border-amber-300 rounded-lg p-2">
                <p className="text-[10px] text-amber-800">Maior diferença</p>
                <p className="text-sm font-bold text-amber-900">
                  {formatCurrencyBRL(priceStudyPrintPayload.study.maiorVariacaoReais)}
                </p>
              </div>
            </div>

            <div className="space-y-3">
              {priceStudyPrintPayload.grupos.map((g) => (
                <div
                  key={g.key}
                  className="border border-slate-300 rounded-lg overflow-hidden break-inside-avoid"
                >
                  <div
                    className={`px-3 py-1.5 border-b border-slate-300 flex items-center justify-between gap-2 ${
                      g.hasRealDivergence
                        ? "bg-rose-50"
                        : g.isRoundingOnly
                          ? "bg-amber-50"
                          : g.isSingleton
                            ? "bg-slate-50"
                            : "bg-emerald-50"
                    }`}
                  >
                    <div className="min-w-0">
                      <span className="text-[10px] font-bold uppercase mr-2">
                        {g.hasRealDivergence
                          ? "[Diferença real]"
                          : g.isRoundingOnly
                            ? "[Arredond. ≤ R$ 0,05]"
                            : g.isSingleton
                              ? "[Ocorrência única]"
                              : "[Preços iguais]"}
                      </span>
                      <span className="text-xs font-bold text-slate-900">{g.descricao}</span>
                      {g.codigosSinapi.length > 0 && (
                        <span className="text-[10px] text-slate-600 ml-2">
                          (SINAPI: {g.codigosSinapi.join(", ")})
                        </span>
                      )}
                    </div>
                    <span className="text-[11px] font-bold font-mono-tabular whitespace-nowrap">
                      {g.status === "divergentes"
                        ? `${formatCurrencyBRL(g.precoMin)} a ${formatCurrencyBRL(g.precoMax)}`
                        : formatCurrencyBRL(g.precoMin)}
                    </span>
                  </div>
                  <table className="w-full text-[10px] border-collapse">
                    <thead>
                      <tr className="bg-slate-100 text-slate-600 text-left border-b border-slate-200">
                        <th className="py-1 px-2">Valor Unit.</th>
                        <th className="py-1 px-2">Área / Pol.</th>
                        <th className="py-1 px-2">Selo</th>
                        <th className="py-1 px-2">SINAPI</th>
                        <th className="py-1 px-2 text-right">Qtd.</th>
                        <th className="py-1 px-2 text-right">Valor Final</th>
                        <th className="py-1 px-2">Proprietário</th>
                        <th className="py-1 px-2">Origem</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {g.itens.map((occ) => (
                        <tr key={occ.id}>
                          <td className="py-1 px-2 font-bold font-mono-tabular whitespace-nowrap">
                            {formatCurrencyBRL(occ.precoUnitario)}
                            <span className="block text-[8.5px] font-normal text-slate-500">
                              {formatPriceDerivacaoLabel(occ.precoDerivacao, "curto")}
                            </span>
                          </td>
                          <td className="py-1 px-2">
                            {occ.localizacao}
                            {formatChecklistPoligonal(occ.poligonal)
                              ? ` · ${formatChecklistPoligonal(occ.poligonal)}`
                              : ""}
                          </td>
                          <td className="py-1 px-2 font-semibold">{occ.numeroSelo}</td>
                          <td className="py-1 px-2">{occ.codigoSinapi || "—"}</td>
                          <td className="py-1 px-2 text-right font-mono-tabular">
                            {formatDecimal(occ.qtdOriginal, 3)}
                          </td>
                          <td className="py-1 px-2 text-right font-mono-tabular">
                            {occ.valorFinal !== null ? formatCurrencyBRL(occ.valorFinal) : "—"}
                          </td>
                          <td className="py-1 px-2">{occ.proprietario || "—"}</td>
                          <td className="py-1 px-2">{occ.arquivoOrigem || occ.origemLabel}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ))}
            </div>
          </div>
        )}

        {isDesktop && activeSubTab === "teto" && orcamentoResumo && !priceStudyPrintPayload && (
          <div className="space-y-4">
            <div className="border-b-2 border-rose-700 pb-3 flex items-end justify-between">
              <div>
                <h1 className="text-xl font-bold text-rose-800">
                  Checklist de Obras — Auditoria Financeira por Selo
                </h1>
                <p className="text-xs text-slate-600">
                  Seleção:{" "}
                  {printTetoOption === "todos"
                    ? "Todos os selos auditados"
                    : printTetoOption === "conformes"
                      ? "Somente selos conformes (≤ teto)"
                      : "Somente selos acima do orçado"}{" "}
                  · Teto: {formatCurrencyBRL(budgetCeiling)} ·{" "}
                  {construtora || "Todas as construtoras"}
                  {localizacao ? ` · ${localizacao}` : ""}
                </p>
              </div>
              <span className="text-[11px] text-slate-500">
                Gerado em {new Date().toLocaleDateString("pt-BR")}
              </span>
            </div>

            <div className="grid grid-cols-4 gap-2 text-center">
              <div className="border border-slate-300 rounded-lg p-2">
                <div className="text-[10px] text-slate-500">Selos auditados</div>
                <div className="text-base font-bold font-mono-tabular">{orcamentoResumo.totalAuditados}</div>
              </div>
              <div className="border border-emerald-300 rounded-lg p-2">
                <div className="text-[10px] text-[#176b4d]">Conformes (≤ teto)</div>
                <div className="text-base font-bold font-mono-tabular text-[#176b4d]">
                  {orcamentoResumo.totalConformes}
                </div>
              </div>
              <div className="border border-rose-300 rounded-lg p-2">
                <div className="text-[10px] text-rose-700">Acima do orçado</div>
                <div className="text-base font-bold font-mono-tabular text-rose-700">
                  {orcamentoResumo.totalAcimaTeto}
                </div>
              </div>
              <div className="border border-rose-300 rounded-lg p-2">
                <div className="text-[10px] text-rose-700">Estouro acumulado</div>
                <div className="text-sm font-bold font-mono-tabular text-rose-700">
                  {formatCurrencyBRL(orcamentoResumo.totalExcedente)}
                </div>
              </div>
            </div>

            <div
              className={`border rounded-lg p-2.5 text-[11px] flex items-center justify-between gap-2 ${
                orcamentoResumo.projetoEstourou
                  ? "border-rose-300 bg-rose-50 text-rose-900"
                  : "border-emerald-300 bg-emerald-50 text-emerald-900"
              }`}
            >
              <div>
                <strong>
                  {orcamentoResumo.projetoEstourou
                    ? `Projeto acima da meta: estouro líquido de ${formatCurrencyBRL(Math.abs(orcamentoResumo.saldoLiquido))}`
                    : `Projeto dentro da meta: economia líquida de ${formatCurrencyBRL(orcamentoResumo.saldoLiquido)}`}
                </strong>
                <span className="ml-2 text-[10px] text-slate-700">
                  Orçado: {formatCurrencyBRL(orcamentoResumo.totalOrcado)} · Calculado:{" "}
                  {formatCurrencyBRL(orcamentoResumo.totalRealizado)} · Estouro: -
                  {formatCurrencyBRL(orcamentoResumo.totalExcedente)} · Economia: +
                  {formatCurrencyBRL(orcamentoResumo.totalEconomia)}
                </span>
              </div>
              <span className="font-bold font-mono-tabular shrink-0">
                {orcamentoResumo.percentualConsumido.toFixed(1).replace(".", ",")}%
              </span>
            </div>

            <div>
              <h2 className="text-sm font-bold mb-1.5">
                {printTetoOption === "todos"
                  ? "Todos os selos auditados"
                  : printTetoOption === "conformes"
                    ? "Selos conformes (≤ teto)"
                    : "Selos acima do orçado"}{" "}
                ({selosOrcamentoParaImpressao.length})
              </h2>
              {selosOrcamentoParaImpressao.length === 0 ? (
                <p className="text-xs text-slate-500">Nenhum selo encontrado para esta seleção.</p>
              ) : (
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-300 bg-slate-100">
                      <th className="py-1.5 px-2">Selo</th>
                      <th className="py-1.5 px-2">Localização / Polig.</th>
                      <th className="py-1.5 px-2">Construtora</th>
                      <th className="py-1.5 px-2">Proprietário</th>
                      <th className="py-1.5 px-2 text-right">Valor final</th>
                      <th className="py-1.5 px-2 text-right">Situação vs Teto</th>
                      <th className="py-1.5 px-2 text-right">% Teto</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {selosOrcamentoParaImpressao.map((item) => (
                      <tr key={item.key}>
                        <td className="py-1 px-2 font-bold font-mono-tabular">Selo {item.numeroSelo}</td>
                        <td className="py-1 px-2">
                          {item.localizacao || "Não informada"}
                          {item.poligonal ? ` · Pol. ${item.poligonal}` : ""}
                        </td>
                        <td className="py-1 px-2">{item.construtora}</td>
                        <td className="py-1 px-2">{item.proprietario || "—"}</td>
                        <td className="py-1 px-2 text-right font-bold font-mono-tabular">
                          {formatCurrencyBRL(item.valorFinalTotal)}
                        </td>
                        <td className="py-1 px-2 text-right font-mono-tabular">
                          {item.isAcima ? (
                            <span className="font-bold text-rose-700">
                              +{formatCurrencyBRL(item.excedente)}
                            </span>
                          ) : (
                            <span className="font-semibold text-[#176b4d]">
                              Folga {formatCurrencyBRL(Math.abs(item.excedente))}
                            </span>
                          )}
                        </td>
                        <td className="py-1 px-2 text-right font-bold font-mono-tabular">
                          {(item.linhasImportadasSemW ?? 0) > 0 ? "—" : `${formatDecimal(item.percentualTeto, 1)}%`}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        )}
      </div>

      {/* MODAL DE INSPEÇÃO E CORREÇÃO DE SELOS SEM LOCALIZAÇÃO */}
      {inspectingAuditGroup && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[2px] flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl border border-slate-200 shadow-xl w-full max-w-3xl max-h-[90vh] flex flex-col overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-3 bg-amber-50/60">
              <div className="space-y-1 min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-100 border border-amber-300 text-amber-950 text-xs font-bold">
                    <AlertTriangle className="w-3.5 h-3.5" />
                    <span>Sem localização / Coluna G</span>
                  </span>
                  <h3 className="text-base sm:text-lg font-bold text-slate-900 font-mono-tabular">
                    Selo {inspectingAuditGroup.numeroSelo}
                  </h3>
                </div>
                <p className="text-xs text-slate-600">
                  {inspectingServicos.length}{" "}
                  {inspectingServicos.length === 1 ? "linha encontrada" : "linhas encontradas"} no
                  banco de serviços sem área preenchida (soma atual:{" "}
                  <strong className="font-mono-tabular text-slate-900">
                    {formatCurrencyBRL(
                      inspectingServicos.reduce((sum, s) => {
                        const raw = s.valorFinal ?? s.colW?.valor;
                        const n =
                          typeof raw === "number"
                            ? raw
                            : Number(String(raw ?? "").replace(/[^\d.,-]/g, "").replace(",", "."));
                        return Number.isFinite(n) ? sum + n : sum;
                      }, 0),
                    )}
                  </strong>
                  ).
                </p>
              </div>
              <button
                type="button"
                onClick={() => setInspectingAuditGroup(null)}
                aria-label="Fechar"
                className="min-h-[36px] min-w-[36px] rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-600 flex items-center justify-center shrink-0"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-4">
              {orphanActionMsg && (
                <div
                  className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium ${
                    orphanActionMsg.type === "success"
                      ? "bg-emerald-50 border-emerald-200 text-emerald-900"
                      : orphanActionMsg.type === "warning"
                        ? "bg-amber-50 border-amber-200 text-amber-900"
                        : "bg-rose-50 border-rose-200 text-rose-900"
                  }`}
                >
                  {orphanActionMsg.text}
                </div>
              )}

              {/* Formulário para vincular selecionados a Área + Poligonal */}
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-4 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <p className="text-xs font-bold text-slate-900">
                    Vincular itens selecionados ({selectedOrphanIds.size} de {inspectingServicos.length})
                  </p>
                  <button
                    type="button"
                    onClick={handleToggleAllOrphans}
                    className="text-xs font-semibold text-blue-700 hover:text-blue-800"
                  >
                    {selectedOrphanIds.size === inspectingServicos.length
                      ? "Desmarcar todos"
                      : "Selecionar todos"}
                  </button>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                  <div className="space-y-1">
                    <label className="block text-[11px] font-semibold text-slate-600">
                      Localização (Área)
                    </label>
                    <select
                      value={fixLocalizacao}
                      onChange={(e) => setFixLocalizacao(e.target.value)}
                      className="w-full min-h-[40px] px-3 rounded-xl border border-slate-200 bg-white text-xs text-slate-900"
                    >
                      <option value="">Selecione a área...</option>
                      {allAreasSorted.map((a) => (
                        <option key={a.id || a.nome} value={a.nome}>
                          {a.nome} ({a.construtora})
                        </option>
                      ))}
                    </select>
                  </div>

                  <div className="space-y-1">
                    <label className="block text-[11px] font-semibold text-slate-600">
                      Poligonal
                    </label>
                    {poligonaisForFixArea.length > 0 ? (
                      <select
                        value={fixPoligonal}
                        onChange={(e) => setFixPoligonal(e.target.value)}
                        className="w-full min-h-[40px] px-3 rounded-xl border border-slate-200 bg-white text-xs text-slate-900"
                      >
                        {poligonaisForFixArea.map((poly) => (
                          <option key={poly} value={poly}>
                            Poligonal {poly}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type="text"
                        value={fixPoligonal}
                        onChange={(e) => setFixPoligonal(e.target.value)}
                        placeholder="Ex: 1, 2..."
                        className="w-full min-h-[40px] px-3 rounded-xl border border-slate-200 bg-white text-xs text-slate-900"
                      />
                    )}
                  </div>

                  <div className="space-y-1">
                    <label className="block text-[11px] font-semibold text-slate-600">
                      Proprietário (opcional)
                    </label>
                    <input
                      type="text"
                      value={fixProprietario}
                      onChange={(e) => setFixProprietario(e.target.value)}
                      placeholder="Manter atual se vazio"
                      className="w-full min-h-[40px] px-3 rounded-xl border border-slate-200 bg-white text-xs text-slate-900"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                  <button
                    type="button"
                    disabled={fixingOrphans || selectedOrphanIds.size === 0 || !fixLocalizacao}
                    onClick={() => void handleReassignOrphans()}
                    className="min-h-[40px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#12553d] disabled:opacity-50 text-white text-xs font-semibold inline-flex items-center gap-1.5"
                  >
                    <Link2 className="w-3.5 h-3.5" />
                    <span>
                      {fixingOrphans
                        ? "Salvando..."
                        : `Vincular selecionados (${selectedOrphanIds.size})`}
                    </span>
                  </button>

                  {canManageDeletes && (
                    <div className="flex items-center gap-2">
                      {!confirmDeleteOrphans ? (
                        <button
                          type="button"
                          disabled={fixingOrphans || selectedOrphanIds.size === 0}
                          onClick={() => setConfirmDeleteOrphans(true)}
                          className="min-h-[40px] px-3.5 rounded-xl border border-rose-200 bg-rose-50 hover:bg-rose-100 disabled:opacity-50 text-rose-700 text-xs font-semibold inline-flex items-center gap-1.5"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                          <span>Excluir selecionados</span>
                        </button>
                      ) : (
                        <>
                          <button
                            type="button"
                            disabled={fixingOrphans}
                            onClick={() => void handleDeleteOrphans()}
                            className="min-h-[40px] px-3.5 rounded-xl bg-rose-600 hover:bg-rose-700 disabled:opacity-50 text-white text-xs font-semibold"
                          >
                            Confirmar exclusão ({selectedOrphanIds.size})
                          </button>
                          <button
                            type="button"
                            disabled={fixingOrphans}
                            onClick={() => setConfirmDeleteOrphans(false)}
                            className="min-h-[40px] px-3 rounded-xl border border-slate-200 bg-white text-slate-700 text-xs font-semibold"
                          >
                            Cancelar
                          </button>
                        </>
                      )}
                    </div>
                  )}
                </div>
              </div>

              {/* Lista detalhada das linhas encontradas */}
              {inspectingServicos.length === 0 ? (
                <p className="text-xs text-slate-500 text-center py-6">
                  Nenhum item pendente encontrado para este selo.
                </p>
              ) : (
                <div className="border border-slate-200 rounded-xl overflow-hidden divide-y divide-slate-100">
                  {inspectingServicos.map((s) => {
                    const checked = Boolean(s.id && selectedOrphanIds.has(s.id));
                    const rawVal = s.valorFinal ?? s.colW?.valor;
                    const numericVal =
                      typeof rawVal === "number"
                        ? rawVal
                        : Number(
                            String(rawVal ?? "")
                              .replace(/[^\d.,-]/g, "")
                              .replace(",", "."),
                          );
                    return (
                      <label
                        key={s.id || `${s.rowNumber}-${s.colO?.valorFormatado}`}
                        className={`flex items-start gap-3 p-3 cursor-pointer transition-colors ${
                          checked ? "bg-blue-50/40" : "hover:bg-slate-50"
                        }`}
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => s.id && toggleOrphanSelection(s.id)}
                          className="mt-1 h-4 w-4 rounded border-slate-300 text-blue-700"
                        />
                        <div className="flex-1 min-w-0 space-y-1">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <span className="text-xs font-bold text-slate-900 truncate">
                              {s.colO?.valorFormatado || "Serviço sem descrição"}
                            </span>
                            <span className="text-xs font-bold font-mono-tabular text-slate-900 shrink-0">
                              {Number.isFinite(numericVal)
                                ? formatCurrencyBRL(numericVal)
                                : s.colW?.valorFormatado || "—"}
                            </span>
                          </div>
                          <div className="flex flex-wrap items-center gap-x-3 gap-y-0.5 text-[11px] text-slate-500">
                            <span>Tipo: {s.colM?.valorFormatado || "—"}</span>
                            <span>Proprietário: {s.proprietario || "—"}</span>
                            <span>
                              Origem:{" "}
                              {s.rowNumber && s.rowNumber > 0
                                ? `Planilha linha ${s.rowNumber}`
                                : "Importado / Excel"}
                            </span>
                            {s.colunaG && <span>Coluna G: {s.colunaG}</span>}
                            {s.chaveConcatenada && <span>Chave: {s.chaveConcatenada}</span>}
                          </div>
                        </div>
                      </label>
                    );
                  })}
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </>
  );
};
