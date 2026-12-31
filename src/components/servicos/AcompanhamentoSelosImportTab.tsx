import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CalendarDays,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Copy,
  Database,
  FileSpreadsheet,
  FolderSearch,
  GitCompareArrows,
  Link2,
  RefreshCw,
  ShieldCheck,
  Trash2,
  UploadCloud,
} from "lucide-react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import {
  type AcompanhamentoSyncSummary,
  type Rnl2DateUpdateResult,
  type Rnl2ColunaAAreaUpdate,
  type Rnl2ColunaASyncResult,
  applyApprovedRnl2DateUpdates,
  cleanupRnl2AIniciarFalseSelos,
  fetchLiveSelosAndAreasFromSupabase,
  fetchProtectedSeloIdsForRnl2,
  loadCommunityAliases,
  saveCommunityAliases,
  syncAcompanhamentoSelosToSupabase,
  syncRnl2ColunaAToSupabase,
} from "../../services/acompanhamentoSelosSync";
import type { ConflictCleanupSummary } from "../../services/checklistConflictRecovery";
import {
  type DriveRnl2FileEntry,
  formatDateBR,
  getStoredGasUrl,
  listDriveRnl2Files,
  normalizeArea,
  readRnl2FromDrive,
} from "../../services/checklistClient";
import type { AreaItem, SeloItem } from "../../types/checklist";
import {
  type AcompanhamentoParseResult,
  type ComunidadeMappingSuggestion,
  type ReconciledAcompanhamentoRow,
  type Rnl2DateReviewItem,
  type SeloReconciliationStatus,
  buildRnl2DateReview,
  buildAcompanhamentoFromMatrices,
  buildCommunityMappings,
  construtorasMatch,
  findRnl2AIniciarConflicts,
  parseAcompanhamentoWorkbookBuffer,
  parseAcompanhamentoWorkbookFile,
  reconcileAcompanhamentoSelos,
} from "../../utils/acompanhamentoSelosBatch";

const PAGE_SIZE = 25;
const RNL2_DRIVE_LINK_STORAGE_KEY = "rnl2_drive_file_link_v1";
const RNL2_COLUNA_A_SQL = `ALTER TABLE public.areas\n  ADD COLUMN IF NOT EXISTS rnl2_coluna_a text NOT NULL DEFAULT '';\nNOTIFY pgrst, 'reload schema';`;

interface AcompanhamentoSelosImportTabProps {
  areas: AreaItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosReferencia: SeloItem[];
  isOnline: boolean;
  gasUrl?: string;
  onBatchSyncComplete?: () => Promise<void> | void;
  onBusyChange?: (busy: boolean, label?: string) => void;
}

export const AcompanhamentoSelosImportTab: React.FC<AcompanhamentoSelosImportTabProps> = ({
  areas,
  poligonaisPorArea,
  selosReferencia,
  isOnline,
  gasUrl,
  onBatchSyncComplete,
  onBusyChange,
}) => {
  const supabase = useMemo(() => getSupabaseClient(), []);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const activeGasUrl = gasUrl || getStoredGasUrl();

  const [isDragging, setIsDragging] = useState(false);
  const [loadingFile, setLoadingFile] = useState(false);
  const [parseError, setParseError] = useState<string | null>(null);
  const [parsedWorkbook, setParsedWorkbook] = useState<AcompanhamentoParseResult | null>(null);

  const [driveLinkInput, setDriveLinkInput] = useState<string>(() => {
    try {
      return localStorage.getItem(RNL2_DRIVE_LINK_STORAGE_KEY) || "";
    } catch {
      return "";
    }
  });
  const [searchingDrive, setSearchingDrive] = useState(false);
  const [loadingFromDrive, setLoadingFromDrive] = useState(false);
  const [driveFiles, setDriveFiles] = useState<DriveRnl2FileEntry[]>([]);
  const [driveError, setDriveError] = useState<string | null>(null);
  const [loadedSourceLabel, setLoadedSourceLabel] = useState<string | null>(null);

  const [liveAreas, setLiveAreas] = useState<AreaItem[]>(areas);
  const [livePolysPorArea, setLivePolysPorArea] =
    useState<Record<string, string[]>>(poligonaisPorArea);
  const [liveSelos, setLiveSelos] = useState<SeloItem[]>(selosReferencia);
  const [usingLiveServer, setUsingLiveServer] = useState(false);

  const [savedAliases, setSavedAliases] = useState<Record<string, string>>({});
  const [communityMap, setCommunityMap] = useState<Record<string, string | null>>({});
  const [polyOverrideByRowKey, setPolyOverrideByRowKey] = useState<Record<string, string>>({});
  const [candidateOverrideByRowKey, setCandidateOverrideByRowKey] = useState<Record<string, string>>({});
  const [ambiguityDialogRowKey, setAmbiguityDialogRowKey] = useState<string | null>(null);
  const [selectionOverrides, setSelectionOverrides] = useState<Record<string, boolean>>({});
  const [dateApprovalOverrides, setDateApprovalOverrides] = useState<Record<string, boolean>>({});

  const [statusFilter, setStatusFilter] = useState<
    | "todos"
    | "para_enviar"
    | "novo_no_app"
    | "complemento_conclusao"
    | "sem_poligonal"
    | "revisar"
    | "divergente"
    | "igual_app"
  >("todos");
  const [searchText, setSearchText] = useState("");
  const [page, setPage] = useState(1);

  const [syncing, setSyncing] = useState(false);
  const [savingColunaA, setSavingColunaA] = useState(false);
  const [syncProgressText, setSyncProgressText] = useState("");
  const [syncSummary, setSyncSummary] = useState<AcompanhamentoSyncSummary | null>(null);
  const [dateUpdateSummary, setDateUpdateSummary] = useState<Rnl2DateUpdateResult | null>(null);
  const [applyingApprovedDates, setApplyingApprovedDates] = useState(false);
  const [colunaASyncResult, setColunaASyncResult] = useState<Rnl2ColunaASyncResult | null>(null);
  const [copiedColASql, setCopiedColASql] = useState(false);
  const [syncError, setSyncError] = useState<string | null>(null);

  const [protectedSeloIds, setProtectedSeloIds] = useState<Set<string>>(() => new Set());
  const [cleanupSelectionOverrides, setCleanupSelectionOverrides] = useState<Record<string, boolean>>({});
  const [cleaningAIniciar, setCleaningAIniciar] = useState(false);
  const [cleanupAIniciarProgress, setCleanupAIniciarProgress] = useState("");
  const [cleanupAIniciarSummary, setCleanupAIniciarSummary] = useState<ConflictCleanupSummary | null>(null);
  const [confirmCleanupAIniciar, setConfirmCleanupAIniciar] = useState(false);
  const [aIniciarAreaFilter, setAIniciarAreaFilter] = useState<string>("__ALL__");

  useEffect(() => {
    setLiveAreas(areas);
    setLivePolysPorArea(poligonaisPorArea);
    setLiveSelos(selosReferencia);
  }, [areas, poligonaisPorArea, selosReferencia]);

  useEffect(() => {
    void loadCommunityAliases().then(setSavedAliases);
  }, []);

  useEffect(() => {
    const busy =
      syncing ||
      applyingApprovedDates ||
      savingColunaA ||
      loadingFromDrive ||
      loadingFile ||
      cleaningAIniciar;
    const label = cleaningAIniciar
      ? cleanupAIniciarProgress || "Limpando selos 'A iniciar' do Checklist..."
      : applyingApprovedDates
        ? "Aplicando datas RNL2 autorizadas..."
      : syncing
        ? syncProgressText || "Conciliando RNL2..."
        : savingColunaA
          ? "Salvando Coluna A da RNL2..."
          : loadingFromDrive || loadingFile
            ? "Lendo planilha RNL2..."
            : undefined;
    onBusyChange?.(busy, label);
    return () => {
      onBusyChange?.(false);
    };
  }, [
    cleaningAIniciar,
    cleanupAIniciarProgress,
    applyingApprovedDates,
    loadingFile,
    loadingFromDrive,
    onBusyChange,
    savingColunaA,
    syncProgressText,
    syncing,
  ]);

  const refreshLiveBase = useCallback(async () => {
    if (!supabase || !isOnline) {
      setUsingLiveServer(false);
      const localProtected = await fetchProtectedSeloIdsForRnl2(null).catch(() => new Set<string>());
      setProtectedSeloIds(localProtected);
      return {
        areas,
        poligonaisPorArea,
        selos: selosReferencia,
      };
    }
    try {
      const [live, remoteProtected] = await Promise.all([
        fetchLiveSelosAndAreasFromSupabase(supabase),
        fetchProtectedSeloIdsForRnl2(supabase).catch(() => new Set<string>()),
      ]);
      const polyMap: Record<string, string[]> = {};
      for (const p of live.poligonais) {
        const k = normalizeArea(p.localizacao);
        if (!k) continue;
        if (!polyMap[k]) polyMap[k] = [];
        if (!polyMap[k].includes(p.poligonal)) {
          polyMap[k].push(p.poligonal);
        }
      }
      setLiveAreas(live.areas);
      setLivePolysPorArea(polyMap);
      setLiveSelos(live.selos);
      setProtectedSeloIds(remoteProtected);
      setUsingLiveServer(true);
      return {
        areas: live.areas,
        poligonaisPorArea: polyMap,
        selos: live.selos,
      };
    } catch {
      setUsingLiveServer(false);
      return {
        areas,
        poligonaisPorArea,
        selos: selosReferencia,
      };
    }
  }, [areas, isOnline, poligonaisPorArea, selosReferencia, supabase]);

  const applyParsedWorkbook = useCallback(
    async (
      parsed: AcompanhamentoParseResult,
      aliases: Record<string, string>,
      liveBase: { areas: AreaItem[]; poligonaisPorArea: Record<string, string[]>; selos: SeloItem[] },
      sourceLabel: string,
    ) => {
      setSavedAliases(aliases);
      setLoadedSourceLabel(sourceLabel);

      if (parsed.rows.length === 0 && parsed.aIniciarRows.length === 0) {
        setParsedWorkbook(parsed);
        setParseError(
          "Nenhum selo com Data de Início ou Data de Conclusão preenchida foi encontrado nas abas R2 LOTE.",
        );
        return;
      }

      const mappings = buildCommunityMappings({
        rows: parsed.rows.length > 0 ? parsed.rows : parsed.aIniciarRows,
        areas: liveBase.areas,
        savedAliases: aliases,
        colunaAByComunidadeKey: parsed.colunaAByComunidadeKey,
        colunaAByPairKey: parsed.colunaAByPairKey,
      });

      const nextMap: Record<string, string | null> = {};
      for (const m of mappings) {
        nextMap[m.mappingKey] = m.mappedAreaName;
        if (m.mappingKey === m.comunidadeKey) {
          nextMap[m.comunidadeKey] = m.mappedAreaName;
        }
      }

      setCommunityMap(nextMap);
      setParsedWorkbook(parsed);
    },
    [],
  );

  const handleFileSelected = useCallback(
    async (file: File) => {
      const lower = file.name.toLowerCase();
      if (!lower.endsWith(".xlsx") && !lower.endsWith(".xls")) {
        setParseError("Selecione uma planilha Excel (.xlsx ou .xls) no modelo RNL2 - LOTES.");
        return;
      }

      setLoadingFile(true);
      setParseError(null);
      setDriveError(null);
      setSyncSummary(null);
      setDateUpdateSummary(null);
      setColunaASyncResult(null);
      setSyncError(null);
      setSelectionOverrides({});
      setDateApprovalOverrides({});
      setCleanupSelectionOverrides({});
      setCleanupAIniciarSummary(null);
      setConfirmCleanupAIniciar(false);
      setAIniciarAreaFilter("__ALL__");
      setPolyOverrideByRowKey({});
      setCandidateOverrideByRowKey({});
      setAmbiguityDialogRowKey(null);
      setPage(1);

      try {
        const [parsed, aliases, liveBase] = await Promise.all([
          parseAcompanhamentoWorkbookFile(file),
          loadCommunityAliases(),
          refreshLiveBase(),
        ]);
        await applyParsedWorkbook(parsed, aliases, liveBase, `Arquivo local: ${file.name}`);
      } catch (err) {
        setParseError(
          err instanceof Error ? err.message : "Não foi possível ler a planilha de acompanhamento.",
        );
      } finally {
        setLoadingFile(false);
      }
    },
    [applyParsedWorkbook, refreshLiveBase],
  );

  const handleSearchDriveRnl2 = async () => {
    if (!isOnline) {
      setDriveError("Conecte-se à internet para buscar arquivos no Google Drive.");
      return;
    }
    setSearchingDrive(true);
    setDriveError(null);
    try {
      const res = await listDriveRnl2Files("", activeGasUrl);
      setDriveFiles(res.files || []);
      if (!res.files || res.files.length === 0) {
        setDriveError(
          "Nenhuma planilha com 'RNL2', 'ACOMPANHAMENTO SELOS' ou 'LOTES' foi encontrada no seu Google Drive. Cole o link direto do arquivo acima.",
        );
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err || "");
      if (/opera[çc][aã]o n[aã]o dispon[ií]vel|not_found|route_not_found/i.test(msg)) {
        setDriveError(
          "A URL atual do Apps Script ainda não tem a leitura da RNL2 no Drive (v2.15). Atualize o script na aba Sync > Google Sheets & Apps Script e publique uma Nova versão.",
        );
      } else {
        setDriveError(msg || "Falha ao listar planilhas RNL2 no Google Drive.");
      }
    } finally {
      setSearchingDrive(false);
    }
  };

  const handleLoadFromDrive = async (targetLinkOrId?: string) => {
    const target = String(targetLinkOrId ?? driveLinkInput).trim();
    if (!target) {
      setDriveError("Cole o link ou ID da planilha RNL2 no Google Drive ou selecione na busca.");
      return;
    }
    if (!isOnline) {
      setDriveError("Conecte-se à internet para ler a planilha do Google Drive.");
      return;
    }

    setLoadingFromDrive(true);
    setParseError(null);
    setDriveError(null);
    setSyncSummary(null);
    setDateUpdateSummary(null);
    setColunaASyncResult(null);
    setSyncError(null);
    setSelectionOverrides({});
    setDateApprovalOverrides({});
    setCleanupSelectionOverrides({});
    setCleanupAIniciarSummary(null);
    setConfirmCleanupAIniciar(false);
    setAIniciarAreaFilter("__ALL__");
    setPolyOverrideByRowKey({});
    setCandidateOverrideByRowKey({});
    setAmbiguityDialogRowKey(null);
    setPage(1);

    try {
      const cleanUrlToSave = target;
      setDriveLinkInput(cleanUrlToSave);
      try {
        localStorage.setItem(RNL2_DRIVE_LINK_STORAGE_KEY, cleanUrlToSave);
      } catch {
        // ignore storage errors
      }

      const [driveRes, aliases, liveBase] = await Promise.all([
        readRnl2FromDrive(target, activeGasUrl),
        loadCommunityAliases(),
        refreshLiveBase(),
      ]);

      if (driveRes.fileUrl) {
        setDriveLinkInput(driveRes.fileUrl);
        try {
          localStorage.setItem(RNL2_DRIVE_LINK_STORAGE_KEY, driveRes.fileUrl);
        } catch {
          // ignore
        }
      }

      const parsed =
        driveRes.kind === "sheets_matrix"
          ? buildAcompanhamentoFromMatrices(driveRes.fileName, driveRes.sheets || [])
          : await parseAcompanhamentoWorkbookBuffer(
              driveRes.fileName,
              driveRes.base64Data || "",
              "base64",
            );

      await applyParsedWorkbook(
        parsed,
        aliases,
        liveBase,
        `Google Drive: ${driveRes.fileName}`,
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err || "");
      if (/opera[çc][aã]o n[aã]o dispon[ií]vel|not_found|route_not_found/i.test(msg)) {
        setDriveError(
          "O Apps Script implantado ainda não suporta leitura direta da RNL2 (v2.15). Vá na aba Sync > Google Sheets & Apps Script, copie a v2.15 e publique uma Nova versão.",
        );
      } else {
        setDriveError(msg || "Não foi possível ler a planilha RNL2 do Google Drive.");
      }
    } finally {
      setLoadingFromDrive(false);
    }
  };

  const communitySuggestions: ComunidadeMappingSuggestion[] = useMemo(() => {
    if (!parsedWorkbook) return [];
    const base = buildCommunityMappings({
      rows: parsedWorkbook.rows,
      areas: liveAreas,
      savedAliases,
      colunaAByComunidadeKey: parsedWorkbook.colunaAByComunidadeKey,
      colunaAByPairKey: parsedWorkbook.colunaAByPairKey,
    });
    return base.map((item) => ({
      ...item,
      mappedAreaName:
        item.mappingKey in communityMap
          ? communityMap[item.mappingKey]
          : item.comunidadeKey in communityMap
            ? communityMap[item.comunidadeKey]
            : item.mappedAreaName,
    }));
  }, [communityMap, liveAreas, parsedWorkbook, savedAliases]);

  const pendingColunaAUpdates: Rnl2ColunaAAreaUpdate[] = useMemo(() => {
    if (!parsedWorkbook) return [];
    const areasByNorm = new Map<string, AreaItem[]>();
    for (const a of liveAreas) {
      const k = normalizeArea(a.nome);
      const list = areasByNorm.get(k) || [];
      list.push(a);
      areasByNorm.set(k, list);
    }

    // Cruzamento Construtora + Localização define o Lote (Coluna A) de cada área oficial
    const chosenByAreaId = new Map<
      string,
      { area: AreaItem; colunaA: string; compMatched: boolean }
    >();

    for (const item of communitySuggestions) {
      if (!item.mappedAreaName || !item.colunaAPlanilha) continue;
      const candidates = areasByNorm.get(normalizeArea(item.mappedAreaName)) || [];
      if (candidates.length === 0) continue;
      const matchedByComp = candidates.find((a) =>
        construtorasMatch(item.construtoraPlanilha, a.construtora),
      );
      const area = matchedByComp || candidates[0];
      const compMatched = Boolean(matchedByComp);

      const prev = chosenByAreaId.get(area.id);
      if (!prev || (!prev.compMatched && compMatched)) {
        chosenByAreaId.set(area.id, { area, colunaA: item.colunaAPlanilha, compMatched });
      }
    }

    return Array.from(chosenByAreaId.values()).map(({ area, colunaA }) => ({
      areaId: area.id,
      areaName: area.nome,
      colunaA,
    }));
  }, [communitySuggestions, liveAreas, parsedWorkbook]);

  const reconciledRows: ReconciledAcompanhamentoRow[] = useMemo(() => {
    if (!parsedWorkbook) return [];
    const base = reconcileAcompanhamentoSelos({
      rows: parsedWorkbook.rows,
      areas: liveAreas,
      poligonaisPorArea: livePolysPorArea,
      selos: liveSelos,
      communityMappingByKey: communityMap,
      polyOverrideByRowKey,
      candidateOverrideByRowKey,
    });
    return base.map((row) => ({
      ...row,
      selectedForSync:
        row.reconciliationStatus === "divergente_app_prevalece" ||
        row.reconciliationStatus === "igual_app" ||
        row.reconciliationStatus === "ambiguo_poligonal" ||
        row.reconciliationStatus === "sem_comunidade" ||
        row.reconciliationStatus === "sem_poligonal"
          ? false
          : row.rowKey in selectionOverrides
            ? selectionOverrides[row.rowKey]
            : row.selectedForSync,
    }));
  }, [
    communityMap,
    candidateOverrideByRowKey,
    liveAreas,
    livePolysPorArea,
    liveSelos,
    parsedWorkbook,
    polyOverrideByRowKey,
    selectionOverrides,
  ]);
  const dateReviewItems: Rnl2DateReviewItem[] = useMemo(
    () => buildRnl2DateReview(reconciledRows),
    [reconciledRows],
  );
  const selectedDateReviewItems = dateReviewItems.filter(
    (item) => !item.conflictingSourceDates && item.proposedDate && dateApprovalOverrides[item.key],
  );
  const ambiguityDialogRow = reconciledRows.find(
    (row) => row.rowKey === ambiguityDialogRowKey && row.reconciliationStatus === "ambiguo_poligonal",
  );

  const counts = useMemo(() => {
    let paraEnviar = 0;
    let novos = 0;
    let complementos = 0;
    let divergentes = 0;
    let iguais = 0;
    let semPoligonal = 0;
    let revisar = 0;
    let poligonalCorrigida = 0;

    for (const r of reconciledRows) {
      if (r.selectedForSync) paraEnviar += 1;
      if (r.poligonalDivergente) poligonalCorrigida += 1;
      if (r.reconciliationStatus === "novo_no_app") novos += 1;
      else if (r.reconciliationStatus === "complemento_conclusao") complementos += 1;
      else if (r.reconciliationStatus === "divergente_app_prevalece") divergentes += 1;
      else if (r.reconciliationStatus === "igual_app") iguais += 1;
      else if (r.reconciliationStatus === "sem_poligonal") {
        semPoligonal += 1;
        revisar += 1;
      } else {
        revisar += 1;
      }
    }

    return {
      paraEnviar,
      novos,
      complementos,
      divergentes,
      iguais,
      semPoligonal,
      revisar,
      poligonalCorrigida,
    };
  }, [reconciledRows]);

  const aIniciarConflicts = useMemo(() => {
    if (!parsedWorkbook || parsedWorkbook.aIniciarRows.length === 0) return [];
    const base = findRnl2AIniciarConflicts({
      aIniciarRows: parsedWorkbook.aIniciarRows,
      areas: liveAreas,
      selos: liveSelos,
      communityMappingByKey: communityMap,
      protectedSeloIds,
    });
    return base.map((item) => ({
      ...item,
      selectedForCleanup:
        item.conflictKey in cleanupSelectionOverrides
          ? cleanupSelectionOverrides[item.conflictKey]
          : item.selectedForCleanup,
    }));
  }, [cleanupSelectionOverrides, communityMap, liveAreas, liveSelos, parsedWorkbook, protectedSeloIds]);

  const aIniciarStats = useMemo(() => {
    let selectedCount = 0;
    let protectedCount = 0;
    const byArea = new Map<
      string,
      { areaName: string; removable: number; protectedCount: number; selected: number }
    >();
    for (const c of aIniciarConflicts) {
      if (c.selectedForCleanup) selectedCount += 1;
      if (c.hasFieldProtection) protectedCount += 1;
      const entry = byArea.get(c.mappedAreaName) || {
        areaName: c.mappedAreaName,
        removable: 0,
        protectedCount: 0,
        selected: 0,
      };
      if (c.hasFieldProtection) entry.protectedCount += 1;
      else entry.removable += 1;
      if (c.selectedForCleanup) entry.selected += 1;
      byArea.set(c.mappedAreaName, entry);
    }
    return {
      total: aIniciarConflicts.length,
      selectedCount,
      protectedCount,
      removableCount: aIniciarConflicts.length - protectedCount,
      areas: Array.from(byArea.values()).sort(
        (a, b) => b.removable + b.protectedCount - (a.removable + a.protectedCount),
      ),
    };
  }, [aIniciarConflicts]);

  const visibleAIniciarConflicts = useMemo(() => {
    if (aIniciarAreaFilter === "__ALL__") return aIniciarConflicts;
    return aIniciarConflicts.filter((c) => c.mappedAreaName === aIniciarAreaFilter);
  }, [aIniciarAreaFilter, aIniciarConflicts]);

  const handleChangeCommunityAlias = async (mappingKey: string, areaName: string) => {
    const chosen = areaName || null;
    setCommunityMap((prev) => ({
      ...prev,
      [mappingKey]: chosen,
    }));

    const nextAliases = { ...savedAliases };
    if (chosen) {
      nextAliases[mappingKey] = chosen;
    } else {
      delete nextAliases[mappingKey];
    }
    setSavedAliases(nextAliases);
    await saveCommunityAliases(nextAliases);
    setPage(1);
  };

  const handleToggleBulkComplementos = (checked: boolean) => {
    setSelectionOverrides((prev) => {
      const next = { ...prev };
      for (const r of reconciledRows) {
        if (r.reconciliationStatus === "complemento_conclusao") {
          next[r.rowKey] = checked;
        }
      }
      return next;
    });
  };

  const handleToggleBulkNovos = (checked: boolean) => {
    // RNL2 é somente referência: selos novos só podem ser criados no aplicativo.
    void checked;
    setSelectionOverrides((prev) => {
      const next = { ...prev };
      for (const r of reconciledRows) {
        if (r.reconciliationStatus === "novo_no_app") next[r.rowKey] = false;
      }
      return next;
    });
  };

  const handleSaveColunaAOnly = async () => {
    if (pendingColunaAUpdates.length === 0) return;
    setSavingColunaA(true);
    setSyncError(null);
    setColunaASyncResult(null);
    try {
      const res = await syncRnl2ColunaAToSupabase({
        supabase: isOnline ? supabase : null,
        updates: pendingColunaAUpdates,
      });
      setColunaASyncResult(res);
      await Promise.all([refreshLiveBase(), Promise.resolve(onBatchSyncComplete?.())]);
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Erro ao salvar Coluna A das áreas.",
      );
    } finally {
      setSavingColunaA(false);
    }
  };

  const handleSyncSelected = async () => {
    if (!supabase) {
      setSyncError("Supabase não está configurado neste ambiente.");
      return;
    }
    if (!isOnline) {
      setSyncError("Conecte-se à internet para sincronizar os selos no Supabase.");
      return;
    }
    if (counts.paraEnviar === 0 && pendingColunaAUpdates.length === 0) return;

    setSyncing(true);
    setSyncError(null);
    setSyncSummary(null);
    setDateUpdateSummary(null);
    setColunaASyncResult(null);
    setSyncProgressText("Iniciando sincronização...");

    try {
      const result = await syncAcompanhamentoSelosToSupabase({
        supabase,
        rows: reconciledRows,
        colunaAUpdates: pendingColunaAUpdates,
        onProgress: ({ label }) => setSyncProgressText(label),
      });
      setSyncSummary(result);
      if (result.failedCount > 0 && result.errorMessage) {
        setSyncError(`Alguns itens falharam: ${result.errorMessage}`);
      }
      await Promise.all([refreshLiveBase(), Promise.resolve(onBatchSyncComplete?.())]);
      setSelectionOverrides({});
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Erro ao sincronizar selos no Supabase.",
      );
    } finally {
      setSyncing(false);
      setSyncProgressText("");
    }
  };

  const handleToggleAllDateApprovals = (approve: boolean) => {
    setDateApprovalOverrides((previous) => {
      const next = { ...previous };
      for (const item of dateReviewItems) {
        if (!item.conflictingSourceDates && item.proposedDate) {
          next[item.key] = approve;
        }
      }
      return next;
    });
  };

  const handleApplyApprovedDates = async () => {
    if (selectedDateReviewItems.length === 0) return;
    if (!supabase || !isOnline) {
      setSyncError("Conecte-se ao Supabase para gravar as datas autorizadas.");
      return;
    }
    if (!usingLiveServer) {
      setSyncError("Recarregue a base do Supabase antes de autorizar datas.");
      return;
    }

    const updatesBySelo = new Map<
      string,
      { seloId: string; expectedVersion: number; data_inicio?: string; data_fim?: string }
    >();
    for (const item of selectedDateReviewItems) {
      if (!item.proposedDate) continue;
      const update = updatesBySelo.get(item.seloId) || {
        seloId: item.seloId,
        expectedVersion: item.expectedVersion,
      };
      update[item.field] = item.proposedDate;
      updatesBySelo.set(item.seloId, update);
    }

    setApplyingApprovedDates(true);
    setSyncError(null);
    setDateUpdateSummary(null);
    try {
      const result = await applyApprovedRnl2DateUpdates({
        supabase,
        updates: Array.from(updatesBySelo.values()),
      });
      setDateUpdateSummary(result);
      setDateApprovalOverrides({});
      if (result.errors.length > 0) {
        setSyncError(result.errors.slice(0, 3).join(" · "));
      } else if (result.conflictCount > 0) {
        setSyncError(
          `${result.conflictCount} selo(s) mudaram desde a conferência. Recarregue a base e revise as datas novamente.`,
        );
      }
      await Promise.all([refreshLiveBase(), Promise.resolve(onBatchSyncComplete?.())]);
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Erro ao aplicar as datas RNL2 autorizadas.",
      );
    } finally {
      setApplyingApprovedDates(false);
    }
  };

  const handleCopyColASql = async () => {
    try {
      await navigator.clipboard.writeText(RNL2_COLUNA_A_SQL);
      setCopiedColASql(true);
      window.setTimeout(() => setCopiedColASql(false), 2500);
    } catch {
      setCopiedColASql(false);
    }
  };

  const handleToggleAIniciarSelection = (onlyUnprotected: boolean) => {
    setConfirmCleanupAIniciar(false);
    setCleanupSelectionOverrides((prev) => {
      const next = { ...prev };
      for (const c of aIniciarConflicts) {
        next[c.conflictKey] = onlyUnprotected ? !c.hasFieldProtection : false;
      }
      return next;
    });
  };

  const handleCleanupAIniciar = async () => {
    if (aIniciarStats.selectedCount === 0) return;
    if (isOnline && !supabase) {
      setSyncError("Supabase não está configurado neste ambiente.");
      return;
    }

    setCleaningAIniciar(true);
    setSyncError(null);
    setCleanupAIniciarSummary(null);
    setCleanupAIniciarProgress("Preparando limpeza segura dos selos 'A iniciar'...");
    setConfirmCleanupAIniciar(false);

    try {
      const summary = await cleanupRnl2AIniciarFalseSelos({
        supabase: isOnline ? supabase : null,
        conflicts: aIniciarConflicts,
        onProgress: (detail) => setCleanupAIniciarProgress(detail),
      });
      setCleanupAIniciarSummary(summary);
      if (summary.errors.length > 0) {
        setSyncError(`Alguns registros retornaram aviso: ${summary.errors[0]}`);
      }
      setCleanupSelectionOverrides({});
      await Promise.all([refreshLiveBase(), Promise.resolve(onBatchSyncComplete?.())]);
    } catch (err) {
      setSyncError(
        err instanceof Error ? err.message : "Falha ao limpar selos 'A iniciar' do Checklist.",
      );
    } finally {
      setCleaningAIniciar(false);
      setCleanupAIniciarProgress("");
    }
  };

  const handleReset = () => {
    setParsedWorkbook(null);
    setLoadedSourceLabel(null);
    setParseError(null);
    setSyncSummary(null);
    setDateUpdateSummary(null);
    setColunaASyncResult(null);
    setSyncError(null);
    setCommunityMap({});
    setPolyOverrideByRowKey({});
    setCandidateOverrideByRowKey({});
    setAmbiguityDialogRowKey(null);
    setSelectionOverrides({});
    setDateApprovalOverrides({});
    setCleanupSelectionOverrides({});
    setCleanupAIniciarSummary(null);
    setConfirmCleanupAIniciar(false);
    setAIniciarAreaFilter("__ALL__");
    setSearchText("");
    setPage(1);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const filteredRows = useMemo(() => {
    const q = normalizeArea(searchText);
    return reconciledRows.filter((r) => {
      if (statusFilter === "para_enviar" && !r.selectedForSync) return false;
      if (statusFilter === "novo_no_app" && r.reconciliationStatus !== "novo_no_app") return false;
      if (
        statusFilter === "complemento_conclusao" &&
        r.reconciliationStatus !== "complemento_conclusao"
      ) {
        return false;
      }
      if (statusFilter === "sem_poligonal" && r.reconciliationStatus !== "sem_poligonal") {
        return false;
      }
      if (
        statusFilter === "revisar" &&
        r.reconciliationStatus !== "ambiguo_poligonal" &&
        r.reconciliationStatus !== "sem_comunidade" &&
        r.reconciliationStatus !== "sem_poligonal"
      ) {
        return false;
      }
      if (statusFilter === "divergente" && r.reconciliationStatus !== "divergente_app_prevalece") {
        return false;
      }
      if (statusFilter === "igual_app" && r.reconciliationStatus !== "igual_app") return false;

      if (!q) return true;
      const hay = normalizeArea(
        [
          r.selo,
          r.colunaA,
          r.comunidadePlanilha,
          r.mappedAreaName || "",
          r.construtora,
          r.poligonalFinal,
          r.sheetName,
        ].join(" "),
      );
      return hay.includes(q);
    });
  }, [reconciledRows, searchText, statusFilter]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pagedRows = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredRows.slice(start, start + PAGE_SIZE);
  }, [filteredRows, safePage]);

  const sortedAreas = useMemo(
    () =>
      [...liveAreas].sort((a, b) =>
        a.nome.localeCompare(b.nome, "pt-BR", { sensitivity: "base" }),
      ),
    [liveAreas],
  );

  const statusBadge = (status: SeloReconciliationStatus) => {
    switch (status) {
      case "novo_no_app":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800 font-bold text-[11px]">
            Criação bloqueada — use o aplicativo
          </span>
        );
      case "complemento_conclusao":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-violet-50 border border-violet-200 text-[#5b21b6] font-bold text-[11px]">
            Completa data vazia
          </span>
        );
      case "divergente_app_prevalece":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-900 font-bold text-[11px]">
            App prevalece
          </span>
        );
      case "igual_app":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 text-slate-600 font-bold text-[11px]">
            Já idêntico
          </span>
        );
      case "sem_poligonal":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800 font-bold text-[11px]">
            Sem poligonal
          </span>
        );
      case "ambiguo_poligonal":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800 font-bold text-[11px]">
            Escolher poligonal
          </span>
        );
      case "sem_comunidade":
        return (
          <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-800 font-bold text-[11px]">
            Vincular comunidade
          </span>
        );
    }
  };

  return (
    <div className="space-y-4">
      {/* 1. Card de Leitura (Google Drive direto ou Upload local) */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <GitCompareArrows className="w-5 h-5 text-[#5b21b6] shrink-0" />
              <span>Acompanhamento de Selos (RNL2 · Referência e Complemento)</span>
            </h2>
            <p className="text-xs text-slate-600 mt-1 leading-relaxed">
              Modo <strong>Referência Segura</strong>: lê as abas{" "}
              <strong>R2 LOTE 1, R2 LOTE 2...</strong> (direto do{" "}
              <strong>Google Drive</strong> ou arquivo local), captura a{" "}
              <strong>Coluna A</strong> das áreas e compara com o aplicativo.{" "}
              <strong>Nenhum selo novo é criado sozinho</strong>,{" "}
              <strong>nenhuma poligonal vazia é preenchida no chute</strong> e as datas do{" "}
              <strong>Aplicativo / Supabase sempre prevalecem</strong>.
            </p>
          </div>
          {parsedWorkbook && (
            <button
              type="button"
              onClick={handleReset}
              disabled={syncing || loadingFile || loadingFromDrive}
              className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 hover:bg-slate-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Limpar / trocar</span>
            </button>
          )}
        </div>

        {/* Leitura direta do Google Drive */}
        <div className="rounded-2xl border border-slate-200 bg-slate-50/70 p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-800">
              <Link2 className="w-4 h-4 text-[#176b4d] shrink-0" />
              <span>Ler RNL2 direto do Google Drive (sem baixar arquivo)</span>
            </div>
            {loadedSourceLabel && (
              <span className="text-[11px] font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded-md">
                {loadedSourceLabel}
              </span>
            )}
          </div>

          <div className="flex flex-col sm:flex-row gap-2">
            <input
              type="text"
              value={driveLinkInput}
              onChange={(e) => setDriveLinkInput(e.target.value)}
              placeholder="Cole o link da RNL2 no Google Drive / Sheets ou ID do arquivo..."
              className="flex-1 min-h-[42px] px-3 py-2 rounded-xl border border-slate-300 bg-white text-xs text-slate-900 focus:border-[#176b4d] focus:outline-none"
            />
            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                disabled={loadingFromDrive || !isOnline || !driveLinkInput.trim()}
                onClick={() => void handleLoadFromDrive()}
                className="min-h-[42px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-55 text-white text-xs font-bold inline-flex items-center gap-1.5"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${loadingFromDrive ? "animate-spin" : ""}`} />
                <span>{loadingFromDrive ? "Lendo Drive..." : "Carregar do Drive"}</span>
              </button>
              <button
                type="button"
                disabled={searchingDrive || loadingFromDrive || !isOnline}
                onClick={() => void handleSearchDriveRnl2()}
                className="min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-55 text-slate-800 text-xs font-semibold inline-flex items-center gap-1.5"
              >
                <FolderSearch className="w-3.5 h-3.5 text-[#5b21b6]" />
                <span>{searchingDrive ? "Buscando..." : "Buscar RNL2 no Drive"}</span>
              </button>
            </div>
          </div>

          {driveFiles.length > 0 && (
            <div className="rounded-xl border border-slate-200 bg-white divide-y divide-slate-100 max-h-48 overflow-y-auto">
              {driveFiles.map((f) => (
                <div
                  key={f.fileId}
                  className="px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs hover:bg-slate-50"
                >
                  <div className="min-w-0">
                    <div className="font-semibold text-slate-900 truncate">{f.fileName}</div>
                    <div className="text-[11px] text-slate-500">
                      {f.isGoogleSheet ? "Google Planilhas" : "Excel (.xlsx)"}
                      {f.updatedAt
                        ? ` · Atualizado ${new Date(f.updatedAt).toLocaleDateString("pt-BR")}`
                        : ""}
                    </div>
                  </div>
                  <button
                    type="button"
                    disabled={loadingFromDrive}
                    onClick={() => void handleLoadFromDrive(f.fileUrl || f.fileId)}
                    className="min-h-[32px] px-3 py-1 rounded-lg bg-[#5b21b6] hover:bg-[#4c1d95] text-white text-[11px] font-bold shrink-0"
                  >
                    Carregar esta
                  </button>
                </div>
              ))}
            </div>
          )}

          {driveError && (
            <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-900 font-medium">
              {driveError}
            </div>
          )}
        </div>

        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls"
          className="hidden"
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) void handleFileSelected(file);
          }}
        />

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            const file = e.dataTransfer.files?.[0];
            if (file) void handleFileSelected(file);
          }}
          className={`rounded-2xl border-2 border-dashed p-5 text-center transition-colors space-y-2.5 ${
            isDragging
              ? "border-[#5b21b6] bg-violet-50/70"
              : "border-slate-300 bg-slate-50/60 hover:border-slate-400"
          }`}
        >
          <div className="w-10 h-10 rounded-xl bg-violet-100 text-[#5b21b6] flex items-center justify-center mx-auto">
            <UploadCloud className="w-5 h-5" />
          </div>
          <div className="space-y-0.5">
            <p className="text-sm font-bold text-slate-900">
              {loadingFile
                ? "Lendo abas R2 LOTE e comparando com o aplicativo..."
                : "Ou selecione/arraste a planilha RNL2 - LOTES (.xlsx) do computador"}
            </p>
            <p className="text-xs text-slate-500">
              Funciona com qualquer número de versão no nome do arquivo: (1), (2), (4), (5)...
            </p>
          </div>
          <div className="pt-1">
            <button
              type="button"
              disabled={loadingFile || loadingFromDrive || syncing}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[40px] px-4 py-2 rounded-xl bg-[#5b21b6] hover:bg-[#4c1d95] disabled:opacity-60 text-white text-xs font-bold inline-flex items-center gap-2"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>{loadingFile ? "Processando..." : "Selecionar arquivo (.xlsx)"}</span>
            </button>
          </div>
        </div>

        {parseError && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-900 font-medium">
            {parseError}
          </div>
        )}

        {syncError && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-900 font-medium">
            {syncError}
          </div>
        )}

        {colunaASyncResult && (
          <div
            className={`rounded-2xl border p-3.5 text-xs space-y-2 ${
              colunaASyncResult.missingColumn
                ? "border-amber-300 bg-amber-50 text-amber-950"
                : "border-emerald-300 bg-emerald-50/85 text-emerald-950"
            }`}
          >
            <p className="font-bold">
              {colunaASyncResult.missingColumn
                ? `Coluna A salva localmente em ${colunaASyncResult.updatedLocalCount} área(s), mas falta criar a coluna no Supabase.`
                : `Coluna A salva no Supabase para ${colunaASyncResult.updatedRemoteCount} área(s)!`}
            </p>
            {colunaASyncResult.warning && <p>{colunaASyncResult.warning}</p>}
            {colunaASyncResult.missingColumn && (
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => void handleCopyColASql()}
                  className="min-h-[32px] px-3 py-1 rounded-lg bg-slate-900 text-white text-[11px] font-bold inline-flex items-center gap-1.5"
                >
                  {copiedColASql ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                  <span>{copiedColASql ? "SQL copiado!" : "Copiar SQL da Coluna A"}</span>
                </button>
              </div>
            )}
          </div>
        )}

        {syncSummary && (
          <div className="rounded-2xl border border-emerald-300 bg-emerald-50/85 p-4 flex items-start gap-3">
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
            <div className="text-xs text-emerald-950 space-y-1">
              <p className="font-bold text-sm">
                Sincronização concluída! Todas as áreas vinculadas foram atualizadas.
              </p>
              <p>
                <strong>{syncSummary.createdCount}</strong> novos selos gravados ·{" "}
                <strong>{syncSummary.updatedCount}</strong> selos atualizados ·{" "}
                <strong>{syncSummary.areasColunaAUpdatedCount}</strong> áreas com Coluna A salva
                {syncSummary.skippedDuplicateCount > 0 &&
                  ` · ${syncSummary.skippedDuplicateCount} duplicados ignorados`}
                .
              </p>
            </div>
          </div>
        )}
      </section>

      {/* 2. Vínculo de Comunidades ("De-Para") + Coluna A */}
      {parsedWorkbook && parsedWorkbook.rows.length > 0 && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Vínculo de Comunidades e Coluna A (Planilha ↔ Área oficial)
              </h3>
              <p className="text-xs text-slate-500">
                A Coluna A da RNL2 é guardada na área e exibida discretamente ao lado da empresa no
                Checklist.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-[11px] font-semibold text-slate-500">
                Abas lidas: {parsedWorkbook.sheetsRead.join(", ")} ·{" "}
                {parsedWorkbook.skippedNoDatesCount} sem datas ignorados
              </span>
              {pendingColunaAUpdates.length > 0 && (
                <button
                  type="button"
                  disabled={savingColunaA || syncing}
                  onClick={() => void handleSaveColunaAOnly()}
                  className="min-h-[36px] px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-55 text-white text-xs font-bold inline-flex items-center gap-1.5"
                >
                  <Database className="w-3.5 h-3.5" />
                  <span>
                    {savingColunaA
                      ? "Salvando Coluna A..."
                      : `Salvar Coluna A (${pendingColunaAUpdates.length} áreas)`}
                  </span>
                </button>
              )}
            </div>
          </div>

          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                  <th className="px-3 py-2">Coluna A</th>
                  <th className="px-3 py-2">Comunidade na Planilha</th>
                  <th className="px-3 py-2">Construtora</th>
                  <th className="px-3 py-2 text-right">Selos c/ data</th>
                  <th className="px-3 py-2">Correspondência</th>
                  <th className="px-3 py-2">Área oficial no Aplicativo</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {communitySuggestions.map((item) => {
                  const mappedNorm = item.mappedAreaName ? normalizeArea(item.mappedAreaName) : "";
                  const mappedPolys = mappedNorm ? livePolysPorArea[mappedNorm] || [] : [];
                  return (
                    <tr key={item.mappingKey} className="hover:bg-slate-50/70">
                      <td className="px-3 py-2 font-mono-tabular font-semibold text-slate-700 whitespace-nowrap">
                        {item.colunaAPlanilha || "—"}
                      </td>
                      <td className="px-3 py-2 font-semibold text-slate-900">
                        {item.comunidadePlanilha}
                      </td>
                      <td className="px-3 py-2 text-slate-600">{item.construtoraPlanilha || "—"}</td>
                      <td className="px-3 py-2 text-right font-mono-tabular font-bold text-slate-800">
                        {item.rowCount}
                      </td>
                      <td className="px-3 py-2 whitespace-nowrap">
                        {item.mappedAreaName ? (
                          item.confidence === "exato" ? (
                            <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] font-bold">
                              Exato
                            </span>
                          ) : item.confidence === "alias_salvo" ? (
                            <span className="px-2 py-0.5 rounded bg-violet-50 border border-violet-200 text-[#5b21b6] text-[11px] font-bold">
                              Salvo
                            </span>
                          ) : (
                            <span className="px-2 py-0.5 rounded bg-blue-50 border border-blue-200 text-blue-800 text-[11px] font-bold">
                              Sugerido ({Math.round(item.score * 100)}%)
                            </span>
                          )
                        ) : (
                          <span className="px-2 py-0.5 rounded bg-red-50 border border-red-200 text-red-800 text-[11px] font-bold">
                            Escolher área
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2 min-w-[240px] space-y-1">
                        <select
                          value={item.mappedAreaName || ""}
                          onChange={(e) =>
                            void handleChangeCommunityAlias(item.mappingKey, e.target.value)
                          }
                          className={`w-full min-h-[36px] px-2.5 py-1 rounded-lg border text-xs font-medium ${
                            item.mappedAreaName
                              ? "border-slate-300 bg-white text-slate-900"
                              : "border-red-300 bg-red-50 text-red-900"
                          }`}
                        >
                          <option value="">-- Ignorar / Não vincular --</option>
                          {sortedAreas.map((area) => (
                            <option key={area.id} value={area.nome}>
                              {area.nome} ({area.construtora})
                            </option>
                          ))}
                        </select>
                        {mappedPolys.length > 0 && (
                          <div className="text-[10px] text-slate-500 truncate">
                            Implantada: {mappedPolys.join(", ")}
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* 2B. Auditoria RNL2 ("A iniciar") vs Selos "Em andamento" no Checklist */}
      {parsedWorkbook && (aIniciarConflicts.length > 0 || cleanupAIniciarSummary) && (
        <section className="bg-white rounded-2xl border border-amber-300 p-4 sm:p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div className="space-y-1">
              <h3 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                <span>
                  Divergência: {aIniciarStats.total} selo(s) &ldquo;Em andamento&rdquo; no App marcados como &ldquo;A iniciar&rdquo; na RNL2
                </span>
              </h3>
              <p className="text-xs text-slate-600 leading-relaxed">
                Unidades listadas como <strong>A iniciar</strong> (sem data de início/conclusão) na RNL2 aparecem abertas no Checklist (comum após importações antigas com data do dia).{" "}
                <strong>CPFs, orçamentos e links de PDF (OS) são preservados</strong> antes de remover. Itens com pendência, legado ou edição de campo vêm desmarcados por proteção.
              </p>
            </div>
            {aIniciarConflicts.length > 0 && (
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={cleaningAIniciar || aIniciarStats.removableCount === 0}
                  onClick={() => handleToggleAIniciarSelection(true)}
                  className="min-h-[34px] px-3 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-xs font-semibold text-slate-800"
                >
                  Marcar sem proteção ({aIniciarStats.removableCount})
                </button>
                <button
                  type="button"
                  disabled={cleaningAIniciar || aIniciarStats.selectedCount === 0}
                  onClick={() => handleToggleAIniciarSelection(false)}
                  className="min-h-[34px] px-3 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-xs font-semibold text-slate-700"
                >
                  Desmarcar todos
                </button>
              </div>
            )}
          </div>

          {cleanupAIniciarSummary && (
            <div className="rounded-xl border border-emerald-300 bg-emerald-50/85 p-3.5 flex items-start gap-2.5 text-xs text-emerald-950">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <div className="space-y-0.5">
                <p className="font-bold">
                  Limpeza concluída: {cleanupAIniciarSummary.softDeletedSelosCount} selo(s) removido(s) do Checklist.
                </p>
                <p>
                  {cleanupAIniciarSummary.preservedPdfUrlsCount} link(s) de PDF (OS) salvos no cadastro do morador ·{" "}
                  {cleanupAIniciarSummary.relinkedMoradoresCount + cleanupAIniciarSummary.unlinkedMoradoresCount} CPF(s) preservados ·{" "}
                  {cleanupAIniciarSummary.relinkedServicosCount + cleanupAIniciarSummary.unlinkedServicosCount} orçamento(s) preservados
                  {cleanupAIniciarSummary.deletedPoligonaisCount > 0 &&
                    ` · ${cleanupAIniciarSummary.deletedPoligonaisCount} poligonal(is) órfã(s) removida(s)`}.
                </p>
              </div>
            </div>
          )}

          {aIniciarConflicts.length > 0 && (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
                {aIniciarStats.areas.map((area) => {
                  const isActive = aIniciarAreaFilter === area.areaName;
                  return (
                    <button
                      key={area.areaName}
                      type="button"
                      onClick={() =>
                        setAIniciarAreaFilter((prev) =>
                          prev === area.areaName ? "__ALL__" : area.areaName,
                        )
                      }
                      className={`text-left rounded-xl border px-3 py-2 text-xs transition-colors ${
                        isActive
                          ? "border-amber-500 bg-amber-50 text-amber-950"
                          : "border-slate-200 bg-slate-50/70 hover:bg-slate-100/70 text-slate-800"
                      }`}
                    >
                      <div className="font-bold truncate">{area.areaName}</div>
                      <div className="text-[11px] text-slate-600 font-mono-tabular mt-0.5">
                        {area.removable} removível(is)
                        {area.protectedCount > 0 ? ` · ${area.protectedCount} protegido(s)` : ""}
                      </div>
                    </button>
                  );
                })}
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                <div className="flex items-center gap-2 text-xs text-slate-600">
                  {aIniciarStats.areas.length > 1 && (
                    <select
                      value={aIniciarAreaFilter}
                      onChange={(e) => setAIniciarAreaFilter(e.target.value)}
                      className="min-h-[36px] px-2.5 py-1 rounded-lg border border-slate-300 bg-white text-xs font-semibold text-slate-800"
                    >
                      <option value="__ALL__">
                        Todas as localizações ({aIniciarConflicts.length})
                      </option>
                      {aIniciarStats.areas.map((area) => (
                        <option key={area.areaName} value={area.areaName}>
                          {area.areaName} ({area.removable + area.protectedCount})
                        </option>
                      ))}
                    </select>
                  )}
                  <span className="font-mono-tabular">
                    Selecionados para limpeza: <strong>{aIniciarStats.selectedCount}</strong>
                    {aIniciarStats.protectedCount > 0 &&
                      ` · ${aIniciarStats.protectedCount} protegido(s)`}
                  </span>
                </div>

                {!confirmCleanupAIniciar ? (
                  <button
                    type="button"
                    disabled={aIniciarStats.selectedCount === 0 || cleaningAIniciar}
                    onClick={() => setConfirmCleanupAIniciar(true)}
                    className="min-h-[40px] px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 disabled:opacity-55 text-white text-xs font-bold inline-flex items-center gap-2"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>
                      {cleaningAIniciar
                        ? cleanupAIniciarProgress || "Limpando..."
                        : `Limpar ${aIniciarStats.selectedCount} selo(s) 'A iniciar' do Checklist`}
                    </span>
                  </button>
                ) : (
                  <div className="flex flex-wrap items-center gap-2 rounded-xl border border-red-300 bg-red-50 px-3 py-1.5 text-xs">
                    <span className="font-semibold text-red-950">
                      Remover {aIniciarStats.selectedCount} selo(s) mantendo CPFs, orçamentos e PDFs (OS)?
                    </span>
                    <button
                      type="button"
                      disabled={cleaningAIniciar}
                      onClick={() => void handleCleanupAIniciar()}
                      className="min-h-[32px] px-3 py-1 rounded-lg bg-red-700 hover:bg-red-800 text-white font-bold"
                    >
                      Confirmar limpeza
                    </button>
                    <button
                      type="button"
                      disabled={cleaningAIniciar}
                      onClick={() => setConfirmCleanupAIniciar(false)}
                      className="min-h-[32px] px-2.5 py-1 rounded-lg border border-slate-300 bg-white text-slate-700 font-semibold"
                    >
                      Cancelar
                    </button>
                  </div>
                )}
              </div>

              <div className="overflow-x-auto max-h-96 overflow-y-auto rounded-xl border border-slate-200">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="sticky top-0 z-10">
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                      <th className="px-3 py-2 w-8">Limpar</th>
                      <th className="px-3 py-2">Selo / Poligonal</th>
                      <th className="px-3 py-2">Área no App ↔ Planilha</th>
                      <th className="px-3 py-2">Início no App</th>
                      <th className="px-3 py-2">OS (PDF)</th>
                      <th className="px-3 py-2">Proteção / Pendência</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {visibleAIniciarConflicts.map((item) => (
                      <tr
                        key={item.conflictKey}
                        className={item.hasFieldProtection ? "bg-slate-50/70" : "hover:bg-amber-50/40"}
                      >
                        <td className="px-3 py-2 align-top">
                          <input
                            type="checkbox"
                            checked={item.selectedForCleanup}
                            onChange={(e) => {
                              setConfirmCleanupAIniciar(false);
                              setCleanupSelectionOverrides((prev) => ({
                                ...prev,
                                [item.conflictKey]: e.target.checked,
                              }));
                            }}
                            className="rounded border-slate-300 text-amber-600 focus:ring-amber-600"
                          />
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          <div className="font-bold text-slate-900">{item.appSelo.numero_selo}</div>
                          <div className="text-[11px] text-slate-500">{item.appSelo.poligonal}</div>
                        </td>
                        <td className="px-3 py-2 align-top">
                          <div className="font-semibold text-slate-900">{item.mappedAreaName}</div>
                          <div className="text-[11px] text-slate-500">
                            RNL2 ({item.sheetName} · L{item.sourceRow}): {item.statusObraPlanilha}
                          </div>
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap font-mono-tabular text-slate-800">
                          {formatDateBR(item.appSelo.data_inicio) || "—"}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap text-[11px]">
                          {item.appSelo.laudo_pdf_url ? (
                            <span className="font-semibold text-emerald-800">Com OS (salva no CPF)</span>
                          ) : (
                            <span className="text-slate-400">Sem OS</span>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top">
                          {item.hasFieldProtection ? (
                            <div className="space-y-0.5">
                              <span className="inline-flex px-2 py-0.5 rounded-md bg-slate-200 text-slate-800 font-bold text-[11px]">
                                Protegido: {item.protectionReason}
                              </span>
                              {item.appSelo.pendencia && (
                                <div className="text-[11px] text-amber-800">
                                  Pendência: {item.appSelo.pendencia}
                                </div>
                              )}
                            </div>
                          ) : (
                            <span className="inline-flex px-2 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-900 font-semibold text-[11px]">
                              Sem proteção · seguro p/ limpar
                            </span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </section>
      )}

      {parsedWorkbook && (dateReviewItems.length > 0 || dateUpdateSummary) && (
        <section className="bg-white rounded-2xl border border-blue-200 p-4 sm:p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div className="space-y-1">
              <h3 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2">
                <CalendarDays className="w-4 h-4 text-blue-700" />
                Autorizar datas da RNL2
              </h3>
              <p className="text-xs text-slate-600">
                Só compara selos já existentes com correspondência segura. Cada data fica
                desmarcada até sua autorização; campos vazios, outros dados e registros sem
                correspondência não serão alterados nem apagados.
              </p>
            </div>
            {dateReviewItems.length > 0 && (
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleToggleAllDateApprovals(true)}
                  disabled={applyingApprovedDates}
                  className="min-h-[36px] px-3 py-1.5 rounded-lg bg-blue-700 text-white text-xs font-bold disabled:opacity-50"
                >
                  Autorizar datas seguras
                </button>
                <button
                  type="button"
                  onClick={() => handleToggleAllDateApprovals(false)}
                  disabled={applyingApprovedDates}
                  className="min-h-[36px] px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-semibold disabled:opacity-50"
                >
                  Rejeitar todas
                </button>
              </div>
            )}
          </div>

          {dateReviewItems.length > 0 ? (
            <>
              <div className="overflow-x-auto rounded-xl border border-slate-200">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                      <th className="px-3 py-2">Autorizar</th>
                      <th className="px-3 py-2">Selo</th>
                      <th className="px-3 py-2">Área / Poligonal</th>
                      <th className="px-3 py-2">Campo</th>
                      <th className="px-3 py-2">Data atual</th>
                      <th className="px-3 py-2">Data RNL2</th>
                      <th className="px-3 py-2">Origem / Conferência</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {dateReviewItems.map((item) => (
                      <tr
                        key={item.key}
                        className={
                          item.conflictingSourceDates ? "bg-amber-50/70" : "hover:bg-blue-50/40"
                        }
                      >
                        <td className="px-3 py-2">
                          <input
                            type="checkbox"
                            checked={Boolean(dateApprovalOverrides[item.key])}
                            disabled={item.conflictingSourceDates || applyingApprovedDates}
                            aria-label={`Autorizar ${item.field === "data_inicio" ? "início" : "conclusão"} do selo ${item.numeroSelo}`}
                            onChange={(event) =>
                              setDateApprovalOverrides((previous) => ({
                                ...previous,
                                [item.key]: event.target.checked,
                              }))
                            }
                            className="rounded border-slate-300 text-blue-700 focus:ring-blue-700"
                          />
                        </td>
                        <td className="px-3 py-2 font-bold text-slate-900">{item.numeroSelo}</td>
                        <td className="px-3 py-2">
                          <div className="font-semibold text-slate-900">{item.areaName}</div>
                          <div className="text-[11px] text-slate-500">{item.poligonal || "—"}</div>
                        </td>
                        <td className="px-3 py-2 whitespace-nowrap">
                          {item.field === "data_inicio" ? "Data de início" : "Data de conclusão"}
                        </td>
                        <td className="px-3 py-2 whitespace-nowrap font-mono-tabular">
                          {formatDateBR(item.currentDate) || "Vazia"}
                        </td>
                        <td className="px-3 py-2 whitespace-nowrap font-mono-tabular font-bold">
                          {item.conflictingSourceDates
                            ? item.sourceDates.map((value) => formatDateBR(value)).join(" / ")
                            : formatDateBR(item.proposedDate || "")}
                        </td>
                        <td className="px-3 py-2 text-[11px]">
                          {item.conflictingSourceDates ? (
                            <span className="font-semibold text-amber-900">
                              Datas diferentes entre linhas da RNL2; requer revisão manual.
                            </span>
                          ) : (
                            <span className="text-slate-600">{item.sourceRows.join(", ")}</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div className="flex flex-wrap items-center justify-between gap-3">
                <p className="text-xs text-slate-600">
                  {selectedDateReviewItems.length} data(s) autorizada(s) para gravação ·{" "}
                  {dateReviewItems.filter((item) => item.conflictingSourceDates).length} conflito(s)
                  entre datas da planilha bloqueado(s).
                </p>
                <button
                  type="button"
                  disabled={
                    selectedDateReviewItems.length === 0 ||
                    !isOnline ||
                    !supabase ||
                    !usingLiveServer ||
                    applyingApprovedDates
                  }
                  onClick={() => void handleApplyApprovedDates()}
                  className="min-h-[42px] px-4 py-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-2"
                >
                  <ShieldCheck className="w-4 h-4" />
                  {applyingApprovedDates
                    ? "Aplicando datas autorizadas..."
                    : `Autorizar e gravar ${selectedDateReviewItems.length} data(s)`}
                </button>
              </div>
              {(!isOnline || !supabase || !usingLiveServer) && (
                <p className="text-xs font-medium text-amber-800">
                  Para autorizar, conecte ao Supabase e recarregue a base ao vivo.
                </p>
              )}
            </>
          ) : null}

          {dateUpdateSummary && (
            <div
              className={`rounded-xl border p-3 text-xs ${
                dateUpdateSummary.failedCount > 0 || dateUpdateSummary.conflictCount > 0
                  ? "border-amber-300 bg-amber-50 text-amber-950"
                  : "border-emerald-300 bg-emerald-50 text-emerald-950"
              }`}
              role="status"
            >
              <strong>{dateUpdateSummary.updatedCount} selo(s) atualizado(s)</strong>
              {dateUpdateSummary.conflictCount > 0 &&
                ` · ${dateUpdateSummary.conflictCount} conflito(s) por edição concorrente`}
              {dateUpdateSummary.failedCount > 0 &&
                ` · ${dateUpdateSummary.failedCount} falha(s)`}
              {dateUpdateSummary.errors.length > 0 && (
                <ul className="mt-1 list-disc pl-5">
                  {dateUpdateSummary.errors.slice(0, 3).map((error) => (
                    <li key={error}>{error}</li>
                  ))}
                </ul>
              )}
            </div>
          )}
        </section>
      )}

      {/* 3. Cruzamento detalhado, regras e sincronização */}
      {parsedWorkbook && reconciledRows.length > 0 && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Conferência com os Selos do Aplicativo
              </h3>
              <p className="text-xs text-slate-500">
                {usingLiveServer
                  ? "Comparado ao vivo com a base atual do Supabase."
                  : "Comparado com o cache local do aplicativo."}
                {counts.poligonalCorrigida > 0 &&
                  ` · ${counts.poligonalCorrigida} selos com poligonal divergente na planilha (mantida a do app).`}
              </p>
            </div>
            <button
              type="button"
              onClick={() => void refreshLiveBase()}
              disabled={!isOnline || !supabase || syncing}
              className="min-h-[36px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>Recarregar base</span>
            </button>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-emerald-800 block">
                Novos (referência)
              </span>
              <span className="text-base font-extrabold text-emerald-950 font-mono-tabular">
                {counts.novos}
              </span>
            </div>
            <div className="rounded-xl border border-violet-200 bg-violet-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-[#5b21b6] block">
                Completam datas
              </span>
              <span className="text-base font-extrabold text-slate-900 font-mono-tabular">
                {counts.complementos}
              </span>
            </div>
            <div className="rounded-xl border border-amber-200 bg-amber-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-amber-800 block">
                App prevalece
              </span>
              <span className="text-base font-extrabold text-amber-950 font-mono-tabular">
                {counts.divergentes}
              </span>
            </div>
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2">
              <span className="text-[11px] font-semibold text-slate-500 block">
                Já idênticos
              </span>
              <span className="text-base font-extrabold text-slate-800 font-mono-tabular">
                {counts.iguais}
              </span>
            </div>
            <div className="rounded-xl border border-red-200 bg-red-50/75 px-3 py-2">
              <span className="text-[11px] font-semibold text-red-800 block">
                Sem poligonal / revisar
              </span>
              <span className="text-base font-extrabold text-red-950 font-mono-tabular">
                {counts.revisar}
              </span>
            </div>
            <div className="rounded-xl border border-emerald-300 bg-emerald-100/70 px-3 py-2">
              <span className="text-[11px] font-bold text-emerald-900 block">
                Aprovados p/ envio
              </span>
              <span className="text-base font-extrabold text-emerald-950 font-mono-tabular">
                {counts.paraEnviar}
              </span>
            </div>
          </div>

          {counts.semPoligonal > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50/80 px-3.5 py-2.5 flex items-start gap-2 text-xs text-amber-950">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <span>
                <strong>{counts.semPoligonal}</strong> linha(s) da RNL2 estão{" "}
                <strong>sem poligonal</strong> definida e não existiam no aplicativo. Por segurança,
                nenhuma poligonal foi inventada — filtre por <strong>Sem poligonal</strong> para
                definir manualmente se precisar importar.
              </span>
            </div>
          )}

          {counts.novos > 0 && (
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-800">
              <div className="flex items-start gap-2">
                <ShieldCheck className="w-4 h-4 text-[#176b4d] shrink-0 mt-0.5" />
                <span>
                  A RNL2 está em modo <strong>Referência Segura</strong>: os{" "}
                  <strong>{counts.novos}</strong> selos que ainda não existem no app vêm{" "}
                  <strong>desmarcados</strong> para você revisar e aprovar só o que desejar.
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleToggleBulkNovos(true)}
                  className="px-2.5 py-1 rounded-lg bg-[#176b4d] text-white font-bold"
                >
                  Aprovar novos ({counts.novos})
                </button>
                <button
                  type="button"
                  onClick={() => handleToggleBulkNovos(false)}
                  className="px-2.5 py-1 rounded-lg border border-slate-300 bg-white text-slate-700 font-semibold"
                >
                  Desmarcar
                </button>
              </div>
            </div>
          )}

          {counts.complementos > 0 && (
            <div className="rounded-xl border border-violet-200 bg-violet-50/70 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-800">
              <div className="flex items-start gap-2">
                <ShieldCheck className="w-4 h-4 text-[#5b21b6] shrink-0 mt-0.5" />
                <span>
                  Existem <strong>{counts.complementos}</strong> selos no app com{" "}
                  <strong>data vazia</strong> (início ou conclusão) que já está preenchida na
                  planilha. Por segurança (app prevalece), eles vêm desmarcados.
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleToggleBulkComplementos(true)}
                  className="px-2.5 py-1 rounded-lg bg-[#5b21b6] text-white font-bold"
                >
                  Marcar complementos
                </button>
                <button
                  type="button"
                  onClick={() => handleToggleBulkComplementos(false)}
                  className="px-2.5 py-1 rounded-lg border border-slate-300 bg-white text-slate-700 font-semibold"
                >
                  Desmarcar
                </button>
              </div>
            </div>
          )}

          {/* Barra de filtro e envio */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-1 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={searchText}
                onChange={(e) => {
                  setSearchText(e.target.value);
                  setPage(1);
                }}
                placeholder="Filtrar selo, coluna A, comunidade ou aba..."
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 text-xs text-slate-900 focus:border-[#5b21b6] focus:outline-none w-60"
              />
              <select
                value={statusFilter}
                onChange={(e) => {
                  setStatusFilter(e.target.value as typeof statusFilter);
                  setPage(1);
                }}
                className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-800"
              >
                <option value="todos">Todos ({reconciledRows.length})</option>
                <option value="para_enviar">Aprovados p/ envio ({counts.paraEnviar})</option>
                <option value="novo_no_app">Novos na RNL2 ({counts.novos})</option>
                <option value="complemento_conclusao">
                  Completam datas ({counts.complementos})
                </option>
                <option value="sem_poligonal">Sem poligonal ({counts.semPoligonal})</option>
                <option value="revisar">Para revisar ({counts.revisar})</option>
                <option value="divergente">Divergentes · App prevalece ({counts.divergentes})</option>
                <option value="igual_app">Já idênticos ({counts.iguais})</option>
              </select>
            </div>

            <button
              type="button"
              disabled={
                (counts.paraEnviar === 0 && pendingColunaAUpdates.length === 0) ||
                !isOnline ||
                !supabase ||
                syncing
              }
              onClick={() => void handleSyncSelected()}
              className="min-h-[44px] px-5 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-60 text-white text-xs sm:text-sm font-bold flex items-center gap-2 shadow-sm"
            >
              <Database className="w-4 h-4" />
              <span>
                {syncing
                  ? syncProgressText || "Sincronizando..."
                  : counts.paraEnviar > 0
                    ? `Enviar ${counts.paraEnviar} selos aprovados`
                    : `Salvar Coluna A (${pendingColunaAUpdates.length} áreas)`}
              </span>
            </button>
          </div>

          {/* Tabela paginada */}
          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                  <th className="px-3 py-2 w-8">Enviar</th>
                  <th className="px-3 py-2">Selo / Aba</th>
                  <th className="px-3 py-2">Área oficial ↔ Planilha</th>
                  <th className="px-3 py-2">Poligonal</th>
                  <th className="px-3 py-2">Datas Planilha</th>
                  <th className="px-3 py-2">No Aplicativo</th>
                  <th className="px-3 py-2">Resultado</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {pagedRows.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-4 py-8 text-center text-slate-500">
                      Nenhum registro encontrado neste filtro.
                    </td>
                  </tr>
                ) : (
                  pagedRows.map((row) => {
                    const canSelect =
                      Boolean(row.mappedAreaId) &&
                      Boolean(row.poligonalFinal) &&
                      row.reconciliationStatus === "complemento_conclusao";
                    const areaNorm = row.mappedAreaName ? normalizeArea(row.mappedAreaName) : "";
                    const areaPolys = areaNorm ? livePolysPorArea[areaNorm] || [] : [];
                    return (
                      <tr key={row.rowKey} className="hover:bg-slate-50/70">
                        <td className="px-3 py-2 align-top">
                          <input
                            type="checkbox"
                            disabled={!canSelect}
                            checked={row.selectedForSync}
                            title={
                              row.reconciliationStatus === "divergente_app_prevalece"
                                ? "Bloqueado: as datas do aplicativo/Supabase/Google prevalecem"
                                : row.reconciliationStatus === "sem_poligonal"
                                  ? "Defina a poligonal primeiro antes de aprovar"
                                  : undefined
                            }
                            onChange={(e) =>
                              setSelectionOverrides((prev) => ({
                                ...prev,
                                [row.rowKey]: e.target.checked,
                              }))
                            }
                            className="rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
                          />
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          <div className="font-bold text-slate-900">{row.selo}</div>
                          <div className="text-[11px] text-slate-500">
                            {row.sheetName} · L{row.sourceRow}
                          </div>
                        </td>
                        <td className="px-3 py-2 align-top">
                          <div className="font-semibold text-slate-900">
                            {row.mappedAreaName || "Sem vínculo"}
                          </div>
                          <div className="text-[11px] text-slate-500">
                            Planilha: {row.comunidadePlanilha}
                            {row.construtora ? ` (${row.construtora})` : ""}
                          </div>
                          {row.effectiveColunaA && (
                            <div className="text-[10px] font-mono-tabular font-semibold text-slate-600 mt-0.5">
                              {row.colunaALabel || "Lote / Coluna A"}: {row.effectiveColunaA}
                            </div>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top">
                          {row.reconciliationStatus === "ambiguo_poligonal" ? (
                            <button
                              type="button"
                              onClick={() => setAmbiguityDialogRowKey(row.rowKey)}
                              className="min-h-[36px] px-2.5 py-1 rounded-lg border border-red-300 bg-red-50 text-xs font-semibold text-red-900 hover:bg-red-100"
                            >
                              Revisar correspondência
                            </button>
                          ) : row.reconciliationStatus === "sem_poligonal" ? (
                            <div className="space-y-1">
                              <span className="text-[11px] font-bold text-red-700 block">
                                Sem poligonal na planilha
                              </span>
                              <select
                                value=""
                                onChange={(e) => {
                                  const val = e.target.value;
                                  if (!val) return;
                                  setPolyOverrideByRowKey((prev) => ({
                                    ...prev,
                                    [row.rowKey]: val,
                                  }));
                                }}
                                className="px-2 py-1 rounded border border-red-300 bg-red-50 text-[11px] font-semibold text-red-900"
                              >
                                <option value="">Definir poligonal...</option>
                                {(areaPolys.length > 0
                                  ? areaPolys
                                  : ["Poligonal 1", "Poligonal 2", "Poligonal 3"]
                                ).map((p) => (
                                  <option key={p} value={p}>
                                    {p}
                                  </option>
                                ))}
                              </select>
                            </div>
                          ) : (
                            <div>
                              <span className="font-semibold text-slate-800">
                                {row.poligonalFinal}
                              </span>
                              {row.poligonalDaAreaImplantada && (
                                <div className="text-[10px] text-[#176b4d] font-medium">
                                  Implantada na área
                                </div>
                              )}
                              {row.poligonalDivergente && (
                                <div className="text-[10px] text-amber-700 font-medium flex items-center gap-1">
                                  <AlertTriangle className="w-3 h-3 shrink-0" />
                                  <span>Planilha: {row.poligonalPlanilha}</span>
                                </div>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap font-mono-tabular">
                          <div>Início: {formatDateBR(row.dataInicioIso)}</div>
                          <div>Fim: {formatDateBR(row.dataFimIso)}</div>
                          {row.somenteConclusao && (
                            <span className="text-[10px] text-amber-700 font-sans font-semibold">
                              Só conclusão
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap font-mono-tabular">
                          {row.appSelo ? (
                            <>
                              <div>Início: {formatDateBR(row.appSelo.data_inicio)}</div>
                              <div>Fim: {formatDateBR(row.appSelo.data_fim)}</div>
                            </>
                          ) : (
                            <span className="text-slate-400 font-sans">Não cadastrado</span>
                          )}
                        </td>
                        <td className="px-3 py-2 align-top whitespace-nowrap">
                          {statusBadge(row.reconciliationStatus)}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {filteredRows.length > PAGE_SIZE && (
            <div className="flex items-center justify-end gap-2 text-xs text-slate-600">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-50 disabled:opacity-40"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="font-mono-tabular font-semibold">
                Página {safePage} de {totalPages}
              </span>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-50 disabled:opacity-40"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          )}
        </section>
      )}

      {ambiguityDialogRow && (
        <div
          className="fixed inset-0 z-[70] bg-slate-950/55 backdrop-blur-xs flex items-end sm:items-center justify-center p-0 sm:p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="rnl2-ambiguity-title"
        >
          <section className="w-full sm:max-w-2xl bg-white rounded-t-3xl sm:rounded-2xl shadow-2xl border border-slate-200 max-h-[90vh] overflow-y-auto p-5 space-y-4">
            <div className="space-y-1">
              <h2 id="rnl2-ambiguity-title" className="text-base font-bold text-slate-900">
                Confirmar correspondência do selo
              </h2>
              <p className="text-xs text-slate-600">
                Há mais de um selo com este número nesta área. Escolha o cadastro correto; esta decisão
                só resolve a correspondência e não grava nem altera dados.
              </p>
            </div>

            <div className="rounded-xl border border-violet-200 bg-violet-50/60 p-3 text-xs text-violet-950 space-y-1">
              <div className="font-bold">RNL2 · {ambiguityDialogRow.sheetName} · linha {ambiguityDialogRow.sourceRow}</div>
              <div>
                {ambiguityDialogRow.mappedAreaName} · Selo {ambiguityDialogRow.selo} · Poligonal{" "}
                {ambiguityDialogRow.poligonalPlanilha || "não informada"}
              </div>
              <div>
                Início: {formatDateBR(ambiguityDialogRow.dataInicioIso)} · Fim:{" "}
                {formatDateBR(ambiguityDialogRow.dataFimIso)}
              </div>
            </div>

            <div className="space-y-2">
              {ambiguityDialogRow.candidateSelos.map((candidate) => (
                <button
                  key={candidate.id}
                  type="button"
                  onClick={() => {
                    setCandidateOverrideByRowKey((prev) => ({
                      ...prev,
                      [ambiguityDialogRow.rowKey]: candidate.id,
                    }));
                    setAmbiguityDialogRowKey(null);
                  }}
                  className="w-full rounded-xl border border-slate-200 bg-white hover:bg-emerald-50 hover:border-emerald-300 p-3 text-left transition-colors"
                >
                  <span className="block text-sm font-bold text-slate-900">
                    Cadastro do app · Poligonal {candidate.poligonal}
                  </span>
                  <span className="mt-1 block text-xs text-slate-600">
                    {candidate.status === "finalizado" ? "Finalizado" : "Em andamento"} · Início:{" "}
                    {formatDateBR(candidate.data_inicio)} · Fim: {formatDateBR(candidate.data_fim)}
                  </span>
                  <span className="mt-1 block text-[11px] text-slate-500">
                    Versão {candidate.version ?? 1}
                    {candidate.updated_at
                      ? ` · Atualizado ${new Date(candidate.updated_at).toLocaleString("pt-BR")}`
                      : ""}
                  </span>
                </button>
              ))}
            </div>

            <div className="flex justify-end">
              <button
                type="button"
                onClick={() => setAmbiguityDialogRowKey(null)}
                className="min-h-[40px] px-4 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
              >
                Fechar sem escolher
              </button>
            </div>
          </section>
        </div>
      )}
    </div>
  );
};
