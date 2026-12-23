import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Copy,
  Database,
  ExternalLink,
  FileDown,
  FileSpreadsheet,
  FileText,
  FolderSearch,
  FolderUp,
  Link2,
  RefreshCw,
  Search,
  ShieldAlert,
  Sparkles,
  Trash2,
  Unlink,
  UploadCloud,
  X,
} from "lucide-react";
import { db } from "../../db/dexieDb";
import { getSupabaseClient } from "../../lib/supabaseClient";
import {
  DEFAULT_GAS_URL,
  type DriveSeloPdfEntry,
  type GasDriveTestResult,
  isValidGasUrl,
  listDriveSeloPdfs,
  testGasDriveAccess,
} from "../../services/checklistClient";
import {
  MORADORES_CPF_SCHEMA_SQL,
  loadMoradoresCpfRegistry,
} from "../../services/moradoresCpfSync";
import {
  type PdfBatchUploadItem,
  type PdfBatchUploadItemStatus,
  type PdfBatchUploadSummary,
  type SupabaseSeloPdfDiagnostic,
  diagnoseSupabaseSeloPdfLinks,
  executeSequentialPdfBatchUpload,
  linkExistingDrivePdfsToSelosBatch,
  optimizeSeloPdfUrlsBatch,
  unlinkSeloPdfUrl,
  unlinkSeloPdfUrlsBatch,
} from "../../services/pdfBatchUpload";
import type { AreaItem, MoradorCpfItem, SeloItem } from "../../types/checklist";
import {
  type PdfBatchInputFile,
  type PdfBatchMatchResult,
  type PdfLocationScope,
  type ServicoTitularSource,
  buildSeloTitularIndex,
  matchPdfBatchToSelos,
  resolveSeloCpf,
  resolveSeloTitular,
} from "../../utils/pdfBatchMatcher";
import {
  buildPdfDocumentKey,
  comparePdfVariantsForPrimary,
  groupPdfFilesByDocument,
} from "../../utils/pdfDocumentVersions";
import {
  auditUploadedSealPdfs,
  exportPdfBatchDivergencesExcel,
  exportUploadedPdfAuditExcel,
  summarizePdfBatchDivergences,
} from "../../utils/pdfDivergenceReport";
import { extractDocumentFilenameMetadataFromLog } from "../../utils/documentFilenameParser";
import { formatCpfDigits, readPdfFirstPageCpf } from "../../utils/pdfFirstPageReader";
import { buildOptimizedPdfOpenUrl, extractGoogleDriveFileId } from "../../utils/pdfLinks";

const PAGE_SIZE = 25;
const MAX_PDF_BYTES = 25 * 1024 * 1024;

interface PdfBatchUploadTabProps {
  gasUrl: string;
  areas: AreaItem[];
  selosReferencia: SeloItem[];
  isOnline: boolean;
  onRefreshData: () => Promise<void>;
  onBusyChange?: (busy: boolean, label?: string) => void;
}

interface RowUploadState {
  status: PdfBatchUploadItemStatus;
  fileUrl?: string;
  errorMessage?: string;
}

type ListFilter = "todos" | "vinculados" | "ambiguous" | "sem_vinculo" | "erro";
type UploadedAuditFilter =
  | "problemas"
  | "duplicados"
  | "nao_otimizados"
  | "sem_titular"
  | "todos";

interface FileWithRelPath {
  file: File;
  relativePath: string;
}

function formatFileSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return "0 KB";
  if (bytes >= 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(1).replace(".", ",")} MB`;
  }
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

async function readDroppedEntries(dataTransfer: DataTransfer): Promise<FileWithRelPath[]> {
  const items = Array.from(dataTransfer.items || []);
  const entries = items
    .map((item) => {
      const webkitItem = item as DataTransferItem & {
        webkitGetAsEntry?: () => FileSystemEntry | null;
      };
      return typeof webkitItem.webkitGetAsEntry === "function"
        ? webkitItem.webkitGetAsEntry()
        : null;
    })
    .filter((entry): entry is FileSystemEntry => entry !== null);

  if (entries.length === 0) {
    return Array.from(dataTransfer.files || []).map((file) => ({
      file,
      relativePath:
        (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name,
    }));
  }

  const collected: FileWithRelPath[] = [];

  const traverseEntry = async (entry: FileSystemEntry, parentPath: string): Promise<void> => {
    if (entry.isFile) {
      const fileEntry = entry as FileSystemFileEntry;
      const file = await new Promise<File>((resolve, reject) => {
        fileEntry.file(resolve, reject);
      });
      const rel = parentPath ? `${parentPath}/${file.name}` : file.name;
      collected.push({ file, relativePath: rel });
      return;
    }

    if (entry.isDirectory) {
      const dirEntry = entry as FileSystemDirectoryEntry;
      const reader = dirEntry.createReader();
      const nextParent = parentPath ? `${parentPath}/${entry.name}` : entry.name;
      const readBatch = (): Promise<FileSystemEntry[]> =>
        new Promise((resolve, reject) => {
          reader.readEntries(resolve, reject);
        });

      let batch = await readBatch();
      while (batch.length > 0) {
        for (const child of batch) {
          await traverseEntry(child, nextParent);
        }
        batch = await readBatch();
      }
    }
  };

  for (const entry of entries) {
    await traverseEntry(entry, "");
  }

  return collected;
}

export const PdfBatchUploadTab: React.FC<PdfBatchUploadTabProps> = ({
  gasUrl,
  areas,
  selosReferencia,
  isOnline,
  onRefreshData,
  onBusyChange,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const folderInputRef = useRef<HTMLInputElement>(null);
  const abortRef = useRef(false);
  const inFlightTitularLoadRef = useRef<Promise<{
    servicos: ServicoTitularSource[];
    moradores: MoradorCpfItem[];
  }> | null>(null);

  const [isDragging, setIsDragging] = useState(false);
  const [matchingBusy, setMatchingBusy] = useState(false);
  const [firstPageScanProgress, setFirstPageScanProgress] = useState<{
    done: number;
    total: number;
  } | null>(null);
  const [ignoredNonPdfCount, setIgnoredNonPdfCount] = useState(0);

  const [servicosSnapshot, setServicosSnapshot] = useState<ServicoTitularSource[]>([]);
  const [moradoresSnapshot, setMoradoresSnapshot] = useState<MoradorCpfItem[]>([]);
  const [missingMoradoresTable, setMissingMoradoresTable] = useState(false);
  const [missingMoradoresPdfCols, setMissingMoradoresPdfCols] = useState(false);
  const [moradoresErrorMsg, setMoradoresErrorMsg] = useState<string | null>(null);
  const [moradoresOriginSupabase, setMoradoresOriginSupabase] = useState(false);
  const [copiedMoradoresSql, setCopiedMoradoresSql] = useState(false);
  const [showMoradoresSqlPreview, setShowMoradoresSqlPreview] = useState(false);
  const [titularesLoading, setTitularesLoading] = useState(false);
  const [titularOrigin, setTitularOrigin] = useState<"local" | "supabase">("local");
  const [matches, setMatches] = useState<PdfBatchMatchResult[]>([]);
  const [manualOverrides, setManualOverrides] = useState<Record<string, SeloItem | null>>({});
  const [rowStates, setRowStates] = useState<Record<string, RowUploadState>>({});

  const [autoUploadExactMatches, setAutoUploadExactMatches] = useState(false);
  const [includeNewSealsInChecklist] = useState(false);
  const [scopeLocalizacao, setScopeLocalizacao] = useState("");
  const [scopePoligonal, setScopePoligonal] = useState("");
  const locationScopeRef = useRef<PdfLocationScope>({});
  const [skipExisting, setSkipExisting] = useState(true);
  const [replaceDriveDuplicate, setReplaceDriveDuplicate] = useState(true);
  const [listFilter, setListFilter] = useState<ListFilter>("todos");
  const [searchFilter, setSearchFilter] = useState("");
  const [page, setPage] = useState(1);

  const [assigningRowId, setAssigningRowId] = useState<string | null>(null);
  const [assignSearch, setAssignSearch] = useState("");

  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState<{
    done: number;
    total: number;
    currentFile: string;
  } | null>(null);
  const [uploadSummary, setUploadSummary] = useState<PdfBatchUploadSummary | null>(null);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [showDivergencePanel, setShowDivergencePanel] = useState(false);
  const [exportingDivergences, setExportingDivergences] = useState(false);

  // Auditoria de PDFs já enviados (recolhida por padrão para manter a tela limpa)
  const [showUploadedAudit, setShowUploadedAudit] = useState(false);
  const [auditFilter, setAuditFilter] = useState<UploadedAuditFilter>("problemas");
  const [auditAreaFilter, setAuditAreaFilter] = useState("");
  const [auditSearch, setAuditSearch] = useState("");
  const [auditBusyId, setAuditBusyId] = useState<string | null>(null);
  const [confirmUnlinkId, setConfirmUnlinkId] = useState<string | null>(null);
  const [confirmBulkUnlink, setConfirmBulkUnlink] = useState(false);
  const [bulkUnlinkBusy, setBulkUnlinkBusy] = useState(false);
  const [bulkUnlinkProgress, setBulkUnlinkProgress] = useState<{
    done: number;
    total: number;
  } | null>(null);
  const [optimizingLinksBusy, setOptimizingLinksBusy] = useState(false);
  const [exportingAudit, setExportingAudit] = useState(false);
  const [auditMessage, setAuditMessage] = useState<{
    type: "ok" | "erro";
    text: string;
  } | null>(null);

  // Diagnóstico Supabase + Descoberta/Revinculação de PDFs já salvos no Google Drive
  const [diagLoading, setDiagLoading] = useState(false);
  const [supabaseDiag, setSupabaseDiag] = useState<SupabaseSeloPdfDiagnostic | null>(null);
  const [copiedSql, setCopiedSql] = useState(false);
  const [syncingFromSupabaseBusy, setSyncingFromSupabaseBusy] = useState(false);
  const autoDiagRanRef = useRef(false);

  const [driveScanLoading, setDriveScanLoading] = useState(false);
  const [driveScanError, setDriveScanError] = useState<string | null>(null);
  const [driveScanNeedsScriptUpdate, setDriveScanNeedsScriptUpdate] = useState(false);
  const [copiedGasScript, setCopiedGasScript] = useState(false);
  const [driveFolderUrl, setDriveFolderUrl] = useState<string | null>(null);
  const [driveQuickTestBusy, setDriveQuickTestBusy] = useState(false);
  const [driveQuickTestResult, setDriveQuickTestResult] = useState<GasDriveTestResult | null>(null);
  const [driveFilesFound, setDriveFilesFound] = useState<DriveSeloPdfEntry[]>([]);

  useEffect(() => {
    const busy =
      uploading || matchingBusy || optimizingLinksBusy || driveScanLoading || syncingFromSupabaseBusy;
    const label = uploading
      ? uploadProgress
        ? `Enviando PDFs (${uploadProgress.done}/${uploadProgress.total})...`
        : "Enviando PDFs ao Drive..."
      : matchingBusy
        ? "Cruzando PDFs com CPFs e selos..."
        : optimizingLinksBusy
          ? "Otimizando links de PDF..."
          : driveScanLoading
            ? "Buscando PDFs no Google Drive..."
            : syncingFromSupabaseBusy
              ? "Sincronizando vínculos do Supabase..."
              : undefined;
    onBusyChange?.(busy, label);
    return () => {
      onBusyChange?.(false);
    };
  }, [
    driveScanLoading,
    matchingBusy,
    onBusyChange,
    optimizingLinksBusy,
    syncingFromSupabaseBusy,
    uploadProgress,
    uploading,
  ]);
  const [driveMatchResults, setDriveMatchResults] = useState<PdfBatchMatchResult[]>([]);
  const [linkingDriveBusy, setLinkingDriveBusy] = useState(false);

  useEffect(() => {
    if (folderInputRef.current) {
      folderInputRef.current.setAttribute("webkitdirectory", "");
      folderInputRef.current.setAttribute("directory", "");
    }
  }, []);

  const loadTitularIndexRows = useCallback(
    async (
      preferRemote: boolean,
      forceReload = false,
    ): Promise<{ servicos: ServicoTitularSource[]; moradores: MoradorCpfItem[] }> => {
      if (!forceReload && inFlightTitularLoadRef.current) {
        return inFlightTitularLoadRef.current;
      }

      const promise = (async () => {
        setTitularesLoading(true);
        try {
          const supabase = getSupabaseClient();
          const [localRows, moradoresRes] = await Promise.all([
            db.servicos_selos.toArray().catch(() => []),
            loadMoradoresCpfRegistry({
              supabase,
              preferRemote: Boolean(preferRemote && isOnline),
            }),
          ]);
          const deduped = new Map<string, ServicoTitularSource>();

          const addEntry = (entry: ServicoTitularSource) => {
            const logMeta = entry.logRegistro
              ? extractDocumentFilenameMetadataFromLog(entry.logRegistro)
              : null;
            const owner = String(entry.proprietario || logMeta?.proprietario || "").trim();
            const cpfDigits = String(entry.cpf || logMeta?.cpfDigits || "")
              .replace(/\D/g, "")
              .trim();
            if (!owner && cpfDigits.length < 11) return;
            const dedupeKey = [
              entry.selo_id || "",
              entry.localizacao_normalizada || entry.localizacaoTratada || "",
              entry.poligonal_normalizada || entry.poligonalTratada || "",
              entry.selo_normalizado || entry.seloConcatenado || "",
              cpfDigits || owner.toLowerCase(),
            ].join("::");
            const existing = deduped.get(dedupeKey);
            if (!existing) {
              deduped.set(dedupeKey, {
                ...entry,
                ...(owner && !entry.proprietario ? { proprietario: owner } : {}),
                ...(cpfDigits && !entry.cpf ? { cpf: cpfDigits } : {}),
              });
            } else {
              if (!existing.proprietario && owner) existing.proprietario = owner;
              if (!existing.cpf && cpfDigits) existing.cpf = cpfDigits;
              if (!existing.logRegistro && entry.logRegistro) {
                existing.logRegistro = entry.logRegistro;
              }
            }
          };

          let fetchedFromSupabase = false;
          if (preferRemote && isOnline) {
            try {
              if (supabase) {
                const PAGE_LIMIT = 1000;
                let includeNormCols = true;
                let includeLogCol = true;
                for (let pageIdx = 0; pageIdx < 120; pageIdx += 1) {
                  const from = pageIdx * PAGE_LIMIT;
                  const to = from + PAGE_LIMIT - 1;
                  const selectCols = includeNormCols
                    ? includeLogCol
                      ? "id, selo_id, localizacao_tratada, localizacao_normalizada, poligonal_tratada, poligonal_normalizada, coluna_g, selo_concatenado, selo_normalizado, chave_concatenada, proprietario, coluna_i, coluna_j, log_registro"
                      : "id, selo_id, localizacao_tratada, localizacao_normalizada, poligonal_tratada, poligonal_normalizada, coluna_g, selo_concatenado, selo_normalizado, chave_concatenada, proprietario, coluna_i, coluna_j"
                    : includeLogCol
                      ? "id, selo_id, localizacao_tratada, poligonal_tratada, coluna_g, selo_concatenado, chave_concatenada, proprietario, coluna_i, coluna_j, log_registro"
                      : "id, selo_id, localizacao_tratada, poligonal_tratada, coluna_g, selo_concatenado, chave_concatenada, proprietario, coluna_i, coluna_j";
                  const query = supabase
                    .from("servicos_selos")
                    .select(selectCols)
                    .order("id", { ascending: true })
                    .range(from, to);
                  const { data, error } = includeLogCol
                    ? await query
                    : await query.neq("proprietario", "");

                  if (error) {
                    if (
                      includeNormCols &&
                      /(localizacao_normalizada|poligonal_normalizada|selo_normalizado)/i.test(
                        error.message,
                      )
                    ) {
                      includeNormCols = false;
                      pageIdx -= 1;
                      continue;
                    }
                    if (includeLogCol && /log_registro/i.test(error.message)) {
                      includeLogCol = false;
                      pageIdx -= 1;
                      continue;
                    }
                    break;
                  }
                  const rows = (Array.isArray(data) ? data : []) as unknown as Array<
                    Record<string, unknown>
                  >;
                  fetchedFromSupabase = true;
                  for (const row of rows) {
                    addEntry({
                      selo_id: row.selo_id ? String(row.selo_id) : null,
                      localizacaoTratada: String(row.localizacao_tratada || ""),
                      localizacao_normalizada: String(row.localizacao_normalizada || ""),
                      poligonalTratada: String(row.poligonal_tratada || ""),
                      poligonal_normalizada: String(row.poligonal_normalizada || ""),
                      colunaG: String(row.coluna_g || ""),
                      seloConcatenado: String(row.selo_concatenado || ""),
                      selo_normalizado: String(row.selo_normalizado || ""),
                      chaveConcatenada: String(row.chave_concatenada || ""),
                      proprietario: String(row.proprietario || ""),
                      colunaI: String(row.coluna_i || ""),
                      colunaJ: String(row.coluna_j || ""),
                      logRegistro: String(row.log_registro || ""),
                    });
                  }
                  if (rows.length < PAGE_LIMIT) break;
                }
              }
            } catch {
              // Mantém fallback local Dexie
            }
          }

          for (const r of localRows) {
            addEntry(r);
          }

          const merged = Array.from(deduped.values());
          setServicosSnapshot(merged);
          setMoradoresSnapshot(moradoresRes.items);
          setMissingMoradoresTable(moradoresRes.missingTable);
          setMissingMoradoresPdfCols(Boolean(moradoresRes.missingPdfTitleColumns));
          setMoradoresErrorMsg(moradoresRes.errorMessage || null);
          setMoradoresOriginSupabase(moradoresRes.origin === "supabase");
          setTitularOrigin(
            fetchedFromSupabase || moradoresRes.origin === "supabase" ? "supabase" : "local",
          );
          return { servicos: merged, moradores: moradoresRes.items };
        } finally {
          setTitularesLoading(false);
          inFlightTitularLoadRef.current = null;
        }
      })();

      inFlightTitularLoadRef.current = promise;
      return promise;
    },
    [isOnline],
  );

  useEffect(() => {
    void loadTitularIndexRows(isOnline);
  }, [isOnline, loadTitularIndexRows, selosReferencia.length]);

  const activeSelos = useMemo(
    () => selosReferencia.filter((s) => !s.deleted_at),
    [selosReferencia],
  );

  const scopeLocalizacaoOptions = useMemo(
    () => Array.from(new Set(activeSelos.map((s) => String(s.localizacao || "").trim()).filter(Boolean))).sort(
      (a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base", numeric: true }),
    ),
    [activeSelos],
  );

  const scopePoligonalOptions = useMemo(() => {
    if (!scopeLocalizacao) return [];
    return Array.from(new Set(
      activeSelos
        .filter((s) => String(s.localizacao || "").trim() === scopeLocalizacao)
        .map((s) => String(s.poligonal || "").trim())
        .filter(Boolean),
    )).sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base", numeric: true }));
  }, [activeSelos, scopeLocalizacao]);

  const { titularBySeloId, cpfBySeloId } = useMemo(() => {
    const idx = buildSeloTitularIndex(servicosSnapshot, moradoresSnapshot);
    const tMap = new Map<string, string>();
    const cMap = new Map<string, string>();
    for (const s of activeSelos) {
      const owner = resolveSeloTitular(s, idx);
      if (owner) tMap.set(s.id, owner);
      const cpf = resolveSeloCpf(s, idx);
      if (cpf) cMap.set(s.id, cpf);
    }
    return { titularBySeloId: tMap, cpfBySeloId: cMap };
  }, [activeSelos, moradoresSnapshot, servicosSnapshot]);

  const executeUploadQueue = useCallback(
    async (queue: PdfBatchUploadItem[], onlyFailedRows: boolean) => {
      const targetGasUrl = (gasUrl || DEFAULT_GAS_URL).trim();
      if (!isValidGasUrl(targetGasUrl)) {
        setUploadError(
          "URL do Google Apps Script (/exec) inválida. Configure na aba 'Fila & Saúde'.",
        );
        return;
      }

      if (!isOnline) {
        setUploadError(
          "Conecte-se à internet para enviar os PDFs ao Google Drive e gravar os links no Supabase.",
        );
        return;
      }

      abortRef.current = false;
      setUploading(true);
      setUploadProgress({
        done: 0,
        total: queue.length,
        currentFile: queue[0].file.name,
      });

      try {
        const supabase = getSupabaseClient();
        const summary = await executeSequentialPdfBatchUpload({
          items: queue,
          gasUrl: targetGasUrl,
          supabase,
          skipExisting: onlyFailedRows ? false : skipExisting,
          replaceDriveDuplicate,
          shouldAbort: () => abortRef.current,
          onProgress: (progress, index, total) => {
            setRowStates((prev) => ({
              ...prev,
              [progress.id]: {
                status: progress.status,
                fileUrl: progress.fileUrl,
                errorMessage: progress.errorMessage,
              },
            }));
            const itemName = queue[index]?.file.name || "";
            const completed =
              progress.status === "enviando" ? index : Math.min(total, index + 1);
            setUploadProgress({
              done: completed,
              total,
              currentFile: itemName,
            });
          },
        });

        setUploadSummary(summary);
        if (summary.uploadedCount > 0 || (summary.createdSelosCount || 0) > 0) {
          await onRefreshData();
        }
      } catch (err) {
        setUploadError(
          err instanceof Error ? err.message : "Falha inesperada durante o envio em lote.",
        );
      } finally {
        setUploading(false);
        setUploadProgress(null);
      }
    },
    [gasUrl, isOnline, onRefreshData, replaceDriveDuplicate, skipExisting],
  );

  const processIncomingFiles = useCallback(
    async (incoming: FileWithRelPath[]) => {
      setUploadError(null);
      setUploadSummary(null);
      setAssigningRowId(null);

      const pdfInputs: PdfBatchInputFile[] = [];
      let nonPdf = 0;

      for (let i = 0; i < incoming.length; i += 1) {
        const { file, relativePath } = incoming[i];
        const isPdf =
          file.name.toLowerCase().endsWith(".pdf") ||
          file.type.toLowerCase() === "application/pdf";
        if (!isPdf) {
          nonPdf += 1;
          continue;
        }
        pdfInputs.push({
          id: `${Date.now()}-${i}-${file.name}`,
          fileName: file.name,
          relativePath,
          sizeBytes: file.size,
          file,
        });
      }

      setIgnoredNonPdfCount(nonPdf);
      if (pdfInputs.length === 0) {
        setMatches([]);
        setManualOverrides({});
        setRowStates({});
        if (nonPdf > 0) {
          setUploadError("Nenhum arquivo .pdf encontrado na seleção.");
        }
        return;
      }

      let currentServicos = servicosSnapshot;
      let currentMoradores = moradoresSnapshot;
      let initialResults: PdfBatchMatchResult[] = [];

      setMatchingBusy(true);
      try {
        if (
          inFlightTitularLoadRef.current ||
          servicosSnapshot.length === 0 ||
          (isOnline && titularOrigin !== "supabase")
        ) {
          const loaded = await loadTitularIndexRows(isOnline);
          currentServicos = loaded.servicos;
          currentMoradores = loaded.moradores;
        } else if (isOnline) {
          // Sempre atualiza moradores_cpf do Supabase (consulta leve) para refletir Excel recém-enviado
          const supabase = getSupabaseClient();
          const freshMoradores = await loadMoradoresCpfRegistry({
            supabase,
            preferRemote: true,
          });
          currentMoradores = freshMoradores.items;
          setMoradoresSnapshot(freshMoradores.items);
          setMissingMoradoresTable(freshMoradores.missingTable);
          setMissingMoradoresPdfCols(Boolean(freshMoradores.missingPdfTitleColumns));
          setMoradoresErrorMsg(freshMoradores.errorMessage || null);
          setMoradoresOriginSupabase(freshMoradores.origin === "supabase");
        } else if (moradoresSnapshot.length === 0) {
          const loaded = await loadTitularIndexRows(false);
          currentServicos = loaded.servicos;
          currentMoradores = loaded.moradores;
        }

        initialResults = matchPdfBatchToSelos({
          files: pdfInputs,
          selos: activeSelos,
          areas,
          servicos: currentServicos,
          moradoresCpf: currentMoradores,
          locationScope: locationScopeRef.current,
        });

        // Se algum PDF não trouxe CPF no nome ou não fechou vínculo único (ex.: lote misto sem separar por núcleo),
        // lê apenas o texto da 1ª página desses PDFs para extrair o CPF e cruzar automaticamente.
        const filesToReadFirstPage = pdfInputs.filter((input, idx) => {
          const res = initialResults[idx];
          if (!input.file || (input.sizeBytes ?? 0) > MAX_PDF_BYTES) return false;
          if (!res) return false;
          return !res.effectiveCpfDigits || res.status !== "matched";
        });

        if (filesToReadFirstPage.length > 0) {
          setFirstPageScanProgress({ done: 0, total: filesToReadFirstPage.length });
          let nextIdx = 0;
          let completed = 0;
          let enrichedCount = 0;
          const workerCount = Math.min(4, filesToReadFirstPage.length);

          await Promise.all(
            Array.from({ length: workerCount }, async () => {
              while (nextIdx < filesToReadFirstPage.length) {
                const target = filesToReadFirstPage[nextIdx++];
                try {
                  if (target.file) {
                    const extracted = await readPdfFirstPageCpf(target.file);
                    if (extracted.cpfDigits) {
                      target.pdfContentCpf = extracted.cpfDigits;
                      enrichedCount += 1;
                    }
                    if (extracted.ownerName) {
                      target.pdfContentOwner = extracted.ownerName;
                      enrichedCount += 1;
                    }
                  }
                } finally {
                  completed += 1;
                  setFirstPageScanProgress({
                    done: completed,
                    total: filesToReadFirstPage.length,
                  });
                }
              }
            }),
          );

          if (enrichedCount > 0) {
            initialResults = matchPdfBatchToSelos({
              files: pdfInputs,
              selos: activeSelos,
              areas,
              servicos: currentServicos,
              moradoresCpf: currentMoradores,
              locationScope: locationScopeRef.current,
            });
          }
        }

        setMatches(initialResults);
        setManualOverrides({});
        setRowStates({});
        setPage(1);
        setListFilter("todos");
      } finally {
        setFirstPageScanProgress(null);
        setMatchingBusy(false);
      }

      const targetGasUrl = (gasUrl || DEFAULT_GAS_URL).trim();
      if (
        autoUploadExactMatches &&
        isOnline &&
        isValidGasUrl(targetGasUrl) &&
        initialResults.length > 0
      ) {
        const autoQueue: PdfBatchUploadItem[] = [];
        for (const row of initialResults) {
          if (
            !row.isAutoMatch100 ||
            !row.matchedSelo ||
            (!includeNewSealsInChecklist && row.matchedSelo.id.startsWith("pending-excel::")) ||
            !row.file ||
            row.sizeBytes > MAX_PDF_BYTES ||
            !row.isPrimaryVariant ||
            row.duplicateTargetInBatch ||
            row.catalogMatch?.relation === "mesma_versao_ou_copia"
          ) {
            continue;
          }
          if (skipExisting && row.alreadyHasPdf) continue;
          autoQueue.push({
            id: row.id,
            file: row.file,
            targetSelo: row.matchedSelo,
            cpfDigits: row.effectiveCpfDigits || row.matchedCpf?.replace(/\D/g, ""),
            proprietario: row.matchedTitular || row.clues.extractedOwnerName,
          });
        }
        if (autoQueue.length > 0) {
          await executeUploadQueue(autoQueue, false);
        }
      }
    },
    [
      activeSelos,
      areas,
      autoUploadExactMatches,
      executeUploadQueue,
      gasUrl,
      includeNewSealsInChecklist,
      isOnline,
      loadTitularIndexRows,
      moradoresOriginSupabase,
      moradoresSnapshot,
      servicosSnapshot,
      skipExisting,
      titularOrigin,
    ],
  );

  const applyLocationScope = (nextLocalizacao: string, nextPoligonal: string) => {
    setScopeLocalizacao(nextLocalizacao);
    setScopePoligonal(nextPoligonal);
    const scope: PdfLocationScope = {};
    if (nextLocalizacao) scope.localizacao = nextLocalizacao;
    if (nextPoligonal) scope.poligonal = nextPoligonal;
    locationScopeRef.current = scope;
    if (matches.length === 0) return;

    const inputs: PdfBatchInputFile[] = matches.map((m) => ({
      id: m.id,
      fileName: m.fileName,
      relativePath: m.relativePath,
      sizeBytes: m.sizeBytes,
      file: m.file,
      pdfContentCpf: m.effectiveCpfOrigin === "primeira_pagina" ? m.effectiveCpfDigits : undefined,
      pdfContentOwner: m.clues.extractedOwnerName,
      pdfPage1Status: m.pdfPage1Status,
    }));
    setMatches(matchPdfBatchToSelos({
      files: inputs,
      selos: activeSelos,
      areas,
      servicos: servicosSnapshot,
      moradoresCpf: moradoresSnapshot,
      locationScope: scope,
    }));
    setManualOverrides({});
    setPage(1);
  };

  const handleFileListSelected = async (fileList: FileList) => {
    const items: FileWithRelPath[] = Array.from(fileList).map((file) => ({
      file,
      relativePath:
        (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name,
    }));
    await processIncomingFiles(items);
  };

  const handleDrop = async (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const items = await readDroppedEntries(e.dataTransfer);
    if (items.length > 0) {
      await processIncomingFiles(items);
    }
  };

  const resolvedRows = useMemo(() => {
    // Recalcula colisões considerando alterações manuais.
    // Cópias `(1)` e versões `(01)` do mesmo laudo contam como UM documento:
    // só há conflito quando documentos diferentes apontam para o mesmo selo.
    const docKeysBySelo = new Map<string, Set<string>>();
    const rowsByDocKey = new Map<string, PdfBatchMatchResult[]>();
    const interim = matches.map((row) => {
      const hasOverride = Object.prototype.hasOwnProperty.call(manualOverrides, row.id);
      const effectiveSelo = hasOverride ? manualOverrides[row.id] : row.matchedSelo;
      const documentKey = buildPdfDocumentKey({
        fileName: row.fileName,
        relativePath: row.relativePath,
        targetSeloId: effectiveSelo?.id ?? null,
      });
      const docRows = rowsByDocKey.get(documentKey) || [];
      docRows.push(row);
      rowsByDocKey.set(documentKey, docRows);
      if (effectiveSelo) {
        const keys = docKeysBySelo.get(effectiveSelo.id) || new Set<string>();
        keys.add(documentKey);
        docKeysBySelo.set(effectiveSelo.id, keys);
      }
      const effectiveStatus: PdfBatchMatchResult["status"] = effectiveSelo
        ? "matched"
        : row.status === "ambiguous" && !hasOverride
          ? "ambiguous"
          : "unmatched";
      const effectiveTitular = effectiveSelo
        ? titularBySeloId.get(effectiveSelo.id) || row.matchedTitular
        : undefined;
      const alreadyHasPdf = Boolean(
        effectiveSelo?.laudo_pdf_url && effectiveSelo.laudo_pdf_url.trim(),
      );
      const uploadState = rowStates[row.id];
      const oversize = row.sizeBytes > MAX_PDF_BYTES;
      return {
        row,
        effectiveSelo,
        effectiveStatus,
        effectiveTitular,
        alreadyHasPdf,
        uploadState,
        oversize,
        hasOverride,
        documentKey,
      };
    });

    const primaryRowIdByDocKey = new Map<string, string>();
    for (const [key, docRows] of rowsByDocKey) {
      const sorted = [...docRows].sort((a, b) =>
        comparePdfVariantsForPrimary(a.variant, b.variant),
      );
      primaryRowIdByDocKey.set(key, sorted[0].id);
    }

    return interim.map((item) => {
      const documentGroupSize = (rowsByDocKey.get(item.documentKey) || []).length;
      return {
        ...item,
        documentGroupSize,
        // Cópia/versão anterior de um laudo cujo arquivo principal já está no lote
        isSecondaryVariant:
          documentGroupSize > 1 && primaryRowIdByDocKey.get(item.documentKey) !== item.row.id,
        duplicateTargetInBatch: Boolean(
          item.effectiveSelo && (docKeysBySelo.get(item.effectiveSelo.id)?.size || 0) > 1,
        ),
      };
    });
  }, [manualOverrides, matches, rowStates, titularBySeloId]);

  const stats = useMemo(() => {
    let matchedCount = 0;
    let ambiguousCount = 0;
    let unmatchedCount = 0;
    let alreadyHasPdfCount = 0;
    let readyToUploadCount = 0;
    let errorCount = 0;
    let uploadedCount = 0;

    for (const item of resolvedRows) {
      if (item.effectiveStatus === "matched") matchedCount += 1;
      else if (item.effectiveStatus === "ambiguous") ambiguousCount += 1;
      else unmatchedCount += 1;

      if (item.alreadyHasPdf) alreadyHasPdfCount += 1;
      if (item.uploadState?.status === "erro") errorCount += 1;
      if (item.uploadState?.status === "enviado") uploadedCount += 1;

      if (
        item.effectiveSelo &&
        (includeNewSealsInChecklist || !item.effectiveSelo.id.startsWith("pending-excel::")) &&
        item.row.file &&
        !item.oversize &&
        !item.isSecondaryVariant &&
        !item.duplicateTargetInBatch &&
        item.row.catalogMatch?.relation !== "mesma_versao_ou_copia" &&
        (!skipExisting || !item.alreadyHasPdf) &&
        item.uploadState?.status !== "enviado"
      ) {
        readyToUploadCount += 1;
      }
    }

    return {
      total: resolvedRows.length,
      matchedCount,
      ambiguousCount,
      unmatchedCount,
      alreadyHasPdfCount,
      readyToUploadCount,
      errorCount,
      uploadedCount,
    };
  }, [includeNewSealsInChecklist, resolvedRows, skipExisting]);

  const divergenceReport = useMemo(
    () => summarizePdfBatchDivergences(matches),
    [matches],
  );

  const uploadedAuditReport = useMemo(
    () =>
      auditUploadedSealPdfs({
        selos: activeSelos,
        servicos: servicosSnapshot,
        moradoresCpf: moradoresSnapshot,
        batchResults: matches.length > 0 ? matches : undefined,
      }),
    [activeSelos, matches, moradoresSnapshot, servicosSnapshot],
  );

  const filteredAuditItems = useMemo(() => {
    const q = auditSearch.trim().toLowerCase();
    return uploadedAuditReport.items.filter((item) => {
      if (auditFilter === "problemas" && item.severity === "ok") return false;
      if (
        auditFilter === "duplicados" &&
        item.issueKind !== "pdf_duplicado_entre_selos" &&
        item.issueKind !== "divergencia_com_lote"
      ) {
        return false;
      }
      if (
        auditFilter === "nao_otimizados" &&
        item.issueKind !== "link_nao_otimizado" &&
        item.issueKind !== "link_invalido"
      ) {
        return false;
      }
      if (
        auditFilter === "sem_titular" &&
        item.issueKind !== "sem_titular_para_conferencia"
      ) {
        return false;
      }
      if (auditAreaFilter && item.selo.localizacao !== auditAreaFilter) {
        return false;
      }
      if (!q) return true;
      return (
        item.selo.numero_selo.toLowerCase().includes(q) ||
        item.selo.localizacao.toLowerCase().includes(q) ||
        item.titular.toLowerCase().includes(q) ||
        item.selo.poligonal.toLowerCase().includes(q)
      );
    });
  }, [auditAreaFilter, auditFilter, auditSearch, uploadedAuditReport.items]);

  useEffect(() => {
    setConfirmBulkUnlink(false);
  }, [auditFilter, auditAreaFilter, auditSearch]);

  const handleExportDivergenceExcel = async () => {
    if (matches.length === 0 || exportingDivergences) return;
    setExportingDivergences(true);
    try {
      await exportPdfBatchDivergencesExcel(matches);
    } finally {
      setExportingDivergences(false);
    }
  };

  const handleExportUploadedAuditExcel = async () => {
    if (exportingAudit) return;
    setExportingAudit(true);
    try {
      const file = await exportUploadedPdfAuditExcel(uploadedAuditReport);
      setAuditMessage({
        type: "ok",
        text: `Planilha de auditoria "${file}" exportada com sucesso.`,
      });
    } catch (err) {
      setAuditMessage({
        type: "erro",
        text:
          err instanceof Error
            ? err.message
            : "Falha ao exportar planilha de auditoria.",
      });
    } finally {
      setExportingAudit(false);
    }
  };

  const handleOptimizeAllDriveLinks = async () => {
    const candidates = uploadedAuditReport.items.filter(
      (i) => i.issueKind === "link_nao_otimizado" && i.optimizedUrl,
    );
    if (candidates.length === 0 || optimizingLinksBusy) return;
    if (!isOnline) {
      setAuditMessage({
        type: "erro",
        text: "Conecte-se à internet para atualizar os links no Supabase.",
      });
      return;
    }

    setOptimizingLinksBusy(true);
    setAuditMessage(null);
    try {
      const supabase = getSupabaseClient();
      const count = await optimizeSeloPdfUrlsBatch({
        items: candidates.map((c) => ({
          selo: c.selo,
          optimizedUrl: c.optimizedUrl!,
        })),
        supabase,
      });
      await onRefreshData();
      setAuditMessage({
        type: "ok",
        text: `${count} link(s) do Google Drive convertido(s) para o padrão leve.`,
      });
    } catch (err) {
      setAuditMessage({
        type: "erro",
        text: err instanceof Error ? err.message : "Erro ao otimizar links.",
      });
    } finally {
      setOptimizingLinksBusy(false);
    }
  };

  const handleUnlinkConflictingPdf = async (selo: SeloItem) => {
    if (auditBusyId || bulkUnlinkBusy) return;
    if (!isOnline) {
      setAuditMessage({
        type: "erro",
        text: "Conecte-se à internet para desvincular o PDF no Supabase.",
      });
      return;
    }

    setAuditBusyId(selo.id);
    setAuditMessage(null);
    try {
      const supabase = getSupabaseClient();
      const res = await unlinkSeloPdfUrl({
        selo,
        supabase,
        moradoresCpf: moradoresSnapshot,
      });
      setConfirmUnlinkId(null);
      if (res.clearedMoradoresCount > 0) {
        const refreshed = await loadMoradoresCpfRegistry({ supabase, preferRemote: true });
        setMoradoresSnapshot(refreshed.items);
      }
      await onRefreshData();
      setAuditMessage({
        type: "ok",
        text: `PDF desvinculado do selo ${selo.numero_selo} (${selo.localizacao}). Agora você pode reenviar o arquivo correto.`,
      });
    } catch (err) {
      setAuditMessage({
        type: "erro",
        text: err instanceof Error ? err.message : "Erro ao desvincular PDF.",
      });
    } finally {
      setAuditBusyId(null);
    }
  };

  const handleBulkUnlinkFiltered = async () => {
    if (bulkUnlinkBusy || auditBusyId) return;
    if (!isOnline) {
      setAuditMessage({
        type: "erro",
        text: "Conecte-se à internet para desvincular os PDFs em lote no Supabase.",
      });
      return;
    }

    const targets = filteredAuditItems.map((i) => i.selo);
    if (targets.length === 0) return;

    setBulkUnlinkBusy(true);
    setBulkUnlinkProgress({ done: 0, total: targets.length });
    setAuditMessage(null);
    try {
      const supabase = getSupabaseClient();
      const result = await unlinkSeloPdfUrlsBatch({
        selos: targets,
        supabase,
        moradoresCpf: moradoresSnapshot,
        clearAllMoradoresOnSeal: true,
        concurrency: 6,
        onProgress: (done, total) => setBulkUnlinkProgress({ done, total }),
      });
      setConfirmBulkUnlink(false);
      if (result.clearedMoradoresCount > 0) {
        const refreshed = await loadMoradoresCpfRegistry({ supabase, preferRemote: true });
        setMoradoresSnapshot(refreshed.items);
      }
      await onRefreshData();
      if (result.errors.length > 0) {
        setAuditMessage({
          type: "erro",
          text: `${result.unlinkedSelosCount} PDF(s) desvinculado(s), mas ${result.errors.length} falharam (ex.: Selo ${result.errors[0].numeroSelo}: ${result.errors[0].message}).`,
        });
      } else {
        const moradorInfo =
          result.clearedMoradoresCount > 0
            ? ` e ${result.clearedMoradoresCount} vínculo(s) antigo(s) em moradores_cpf limpo(s)`
            : "";
        setAuditMessage({
          type: "ok",
          text: `${result.unlinkedSelosCount} PDF(s) desvinculado(s)${moradorInfo}. Nenhum serviço, valor ou cadastro foi apagado — agora você pode reenviar os PDFs corretos.`,
        });
      }
    } catch (err) {
      setAuditMessage({
        type: "erro",
        text: err instanceof Error ? err.message : "Erro ao desvincular PDFs em lote.",
      });
    } finally {
      setBulkUnlinkBusy(false);
      setBulkUnlinkProgress(null);
    }
  };

  const SQL_ADD_LAUDO_PDF_COL =
    "ALTER TABLE public.selos\n  ADD COLUMN IF NOT EXISTS laudo_pdf_url text;";

  const handleRunSupabaseDiagnostic = useCallback(async () => {
    if (diagLoading) return;
    setDiagLoading(true);
    try {
      const supabase = getSupabaseClient();
      const diag = await diagnoseSupabaseSeloPdfLinks({
        supabase,
        localSelos: activeSelos,
      });
      setSupabaseDiag(diag);
    } finally {
      setDiagLoading(false);
    }
  }, [activeSelos, diagLoading]);

  useEffect(() => {
    if (
      !autoDiagRanRef.current &&
      isOnline &&
      activeSelos.length > 0 &&
      uploadedAuditReport.totalComPdf === 0
    ) {
      autoDiagRanRef.current = true;
      void handleRunSupabaseDiagnostic();
    }
  }, [activeSelos.length, handleRunSupabaseDiagnostic, isOnline, uploadedAuditReport.totalComPdf]);

  const handleCopySqlSnippet = async () => {
    try {
      await navigator.clipboard.writeText(SQL_ADD_LAUDO_PDF_COL);
      setCopiedSql(true);
      window.setTimeout(() => setCopiedSql(false), 2500);
    } catch {
      setCopiedSql(false);
    }
  };

  const handleSyncLinksFromSupabase = async () => {
    if (syncingFromSupabaseBusy || !isOnline) return;
    setSyncingFromSupabaseBusy(true);
    setAuditMessage(null);
    try {
      await onRefreshData();
      await handleRunSupabaseDiagnostic();
      setAuditMessage({
        type: "ok",
        text: "Sincronização com o Supabase concluída. A auditoria foi atualizada com os dados mais recentes.",
      });
    } catch (err) {
      setAuditMessage({
        type: "erro",
        text: err instanceof Error ? err.message : "Erro ao sincronizar dados com o Supabase.",
      });
    } finally {
      setSyncingFromSupabaseBusy(false);
    }
  };

  const driveEntryById = useMemo(() => {
    const map = new Map<string, DriveSeloPdfEntry>();
    for (const f of driveFilesFound) {
      map.set(f.fileId, f);
    }
    return map;
  }, [driveFilesFound]);

  const moradoresWithCpfCount = useMemo(
    () => moradoresSnapshot.filter((m) => (m.cpf_digits || "").length >= 11).length,
    [moradoresSnapshot],
  );

  const moradoresWithPdfTitleCount = useMemo(
    () => moradoresSnapshot.filter((m) => Boolean((m.pdf_titulo || "").trim())).length,
    [moradoresSnapshot],
  );

  const handleRefreshTitularBaseAndRematch = useCallback(async () => {
    if (titularesLoading || uploading) return;
    await onRefreshData().catch(() => {});
    const loaded = await loadTitularIndexRows(isOnline, true);
    if (matches.length > 0) {
      const inputs: PdfBatchInputFile[] = matches.map((m) => ({
        id: m.id,
        fileName: m.fileName,
        relativePath: m.relativePath,
        sizeBytes: m.sizeBytes,
        file: m.file,
        pdfContentCpf: m.effectiveCpfOrigin === "primeira_pagina" ? m.effectiveCpfDigits : undefined,
        pdfContentOwner:
          m.effectiveCpfOrigin === "primeira_pagina" ? m.clues.extractedOwnerName : undefined,
        pdfPage1Status: m.pdfPage1Status,
      }));
      const freshSelos = (await db.selos.toArray().catch(() => [])).filter((s) => !s.deleted_at);
      const selosPool = freshSelos.length >= activeSelos.length && freshSelos.length > 0 ? freshSelos : activeSelos;
      const rematched = matchPdfBatchToSelos({
        files: inputs,
        selos: selosPool,
        areas,
        servicos: loaded.servicos,
        moradoresCpf: loaded.moradores,
        locationScope: locationScopeRef.current,
      });
      setMatches(rematched);
    }
  }, [
    activeSelos,
    areas,
    isOnline,
    loadTitularIndexRows,
    matches,
    onRefreshData,
    titularesLoading,
    uploading,
  ]);

  const driveLinkableItems = useMemo(() => {
    const list: Array<{
      selo: SeloItem;
      fileUrl: string;
      fileName: string;
      folderName: string;
      cpfDigits?: string;
      proprietario?: string;
    }> = [];
    const seenSeloIds = new Set<string>();
    for (const r of driveMatchResults) {
      if (r.status !== "matched" || !r.matchedSelo) continue;
      if (!includeNewSealsInChecklist && r.matchedSelo.id.startsWith("pending-excel::")) continue;
      // Documentos diferentes no mesmo selo: nunca vincula automaticamente
      if (r.duplicateTargetInBatch || seenSeloIds.has(r.matchedSelo.id)) continue;
      // Do mesmo laudo (cópias/versões), só a variante principal é vinculada
      if (!r.isPrimaryVariant) continue;
      // Nunca sobrescreve um PDF já associado ao selo (exceto se for versão mais nova no catálogo)
      const existingUrl = String(r.matchedSelo.laudo_pdf_url || "").trim();
      if (existingUrl && r.catalogMatch?.relation !== "nova_versao") continue;
      const driveFile = driveEntryById.get(r.id);
      if (!driveFile?.fileUrl) continue;
      seenSeloIds.add(r.matchedSelo.id);
      list.push({
        selo: r.matchedSelo,
        fileUrl: driveFile.fileUrl,
        fileName: driveFile.fileName,
        folderName: driveFile.folderName,
        cpfDigits: r.effectiveCpfDigits || r.matchedCpf?.replace(/\D/g, ""),
        proprietario: r.matchedTitular || r.clues.extractedOwnerName,
      });
    }
    return list;
  }, [driveEntryById, driveMatchResults, includeNewSealsInChecklist]);

  // Um item por laudo: cópias `(1)` e versões `(01)` ficam agrupadas no mesmo documento
  const driveDocumentGroups = useMemo(
    () =>
      groupPdfFilesByDocument(
        driveMatchResults,
        (r) => r.documentKey,
        (r) => r.variant,
      ),
    [driveMatchResults],
  );

  const driveDocumentStats = useMemo(() => {
    let alreadyLinked = 0;
    let conflicts = 0;
    let unidentified = 0;
    let withVersions = 0;
    for (const g of driveDocumentGroups) {
      if (g.items.length > 1) withVersions += 1;
      const p = g.primary;
      if (p.status !== "matched" || !p.matchedSelo) unidentified += 1;
      else if (p.duplicateTargetInBatch) conflicts += 1;
      else if (String(p.matchedSelo.laudo_pdf_url || "").trim()) alreadyLinked += 1;
    }
    return { alreadyLinked, conflicts, unidentified, withVersions };
  }, [driveDocumentGroups]);

  const handleQuickTestDrive = useCallback(async () => {
    if (driveQuickTestBusy) return;
    setDriveQuickTestBusy(true);
    setDriveQuickTestResult(null);
    try {
      const targetGasUrl = (gasUrl || DEFAULT_GAS_URL).trim();
      const res = await testGasDriveAccess(targetGasUrl, true);
      setDriveQuickTestResult(res);
    } finally {
      setDriveQuickTestBusy(false);
    }
  }, [driveQuickTestBusy, gasUrl]);

  const handleScanGoogleDrivePdfs = async () => {
    if (driveScanLoading) return;
    setDriveScanError(null);
    setDriveScanNeedsScriptUpdate(false);

    if (!isOnline) {
      setDriveScanError("Conecte-se à internet para consultar os PDFs no Google Drive.");
      return;
    }

    const targetGasUrl = (gasUrl || DEFAULT_GAS_URL).trim();
    if (!isValidGasUrl(targetGasUrl)) {
      setDriveScanError(
        "URL do Google Apps Script (/exec) inválida. Configure na aba 'Fila & Conexões'.",
      );
      return;
    }

    setDriveScanLoading(true);
    try {
      const needsFullLoad =
        servicosSnapshot.length === 0 ||
        titularOrigin !== "supabase" ||
        !moradoresOriginSupabase;
      let currentServicos = servicosSnapshot;
      let currentMoradores = moradoresSnapshot;
      if (needsFullLoad) {
        const loaded = await loadTitularIndexRows(true);
        currentServicos = loaded.servicos;
        currentMoradores = loaded.moradores;
      } else {
        const supabase = getSupabaseClient();
        const freshMoradores = await loadMoradoresCpfRegistry({
          supabase,
          preferRemote: true,
        });
        currentMoradores = freshMoradores.items;
        setMoradoresSnapshot(freshMoradores.items);
        setMissingMoradoresTable(freshMoradores.missingTable);
        setMissingMoradoresPdfCols(Boolean(freshMoradores.missingPdfTitleColumns));
        setMoradoresErrorMsg(freshMoradores.errorMessage || null);
        setMoradoresOriginSupabase(freshMoradores.origin === "supabase");
      }

      const res = await listDriveSeloPdfs(targetGasUrl);
      setDriveFolderUrl(res.folderUrl || null);
      const files = Array.isArray(res.files) ? res.files : [];
      setDriveFilesFound(files);

      if (files.length === 0) {
        setDriveMatchResults([]);
      } else {
        const inputs: PdfBatchInputFile[] = files.map((f) => ({
          id: f.fileId,
          fileName: f.fileName,
          relativePath: f.folderName ? `${f.folderName}/${f.fileName}` : f.fileName,
          sizeBytes: f.sizeBytes,
        }));
        const matched = matchPdfBatchToSelos({
          files: inputs,
          selos: activeSelos,
          areas,
          servicos: currentServicos,
          moradoresCpf: currentMoradores,
          locationScope: locationScopeRef.current,
        });
        setDriveMatchResults(matched);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Erro ao consultar Google Drive.";
      const errCode = String((err as { code?: unknown })?.code || "").toLowerCase();
      const lower = msg.toLowerCase();
      if (
        errCode === "not_found" ||
        errCode === "route_not_found" ||
        lower.includes("operação não disponível") ||
        lower.includes("operacao nao disponivel") ||
        lower.includes("rota não encontrada") ||
        lower.includes("not found")
      ) {
        setDriveScanNeedsScriptUpdate(true);
        setDriveScanError(
          "O Google Apps Script publicado na sua planilha ainda está em uma versão anterior (sem o comando de listar os PDFs do Google Drive).",
        );
      } else {
        setDriveScanError(msg);
      }
    } finally {
      setDriveScanLoading(false);
    }
  };

  const handleCopyUpdatedGasScript = async () => {
    const { OPTIMIZED_APPS_SCRIPT_CODE } = await import("../../data/optimizedAppsScript");
    try {
      await navigator.clipboard.writeText(OPTIMIZED_APPS_SCRIPT_CODE);
      setCopiedGasScript(true);
      window.setTimeout(() => setCopiedGasScript(false), 3000);
    } catch {
      try {
        const ta = document.createElement("textarea");
        ta.value = OPTIMIZED_APPS_SCRIPT_CODE;
        ta.setAttribute("readonly", "");
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const ok = document.execCommand("copy");
        document.body.removeChild(ta);
        setCopiedGasScript(ok);
        if (ok) window.setTimeout(() => setCopiedGasScript(false), 3000);
      } catch {
        setCopiedGasScript(false);
      }
    }
  };

  const handleDownloadUpdatedGasScript = async () => {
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

  const handleLinkAllDrivePdfsToSupabase = async () => {
    if (linkingDriveBusy || driveLinkableItems.length === 0 || !isOnline) return;
    setLinkingDriveBusy(true);
    setAuditMessage(null);
    try {
      const supabase = getSupabaseClient();
      const res = await linkExistingDrivePdfsToSelosBatch({
        items: driveLinkableItems.map((i) => ({
          selo: i.selo,
          fileUrl: i.fileUrl,
          fileName: i.fileName,
          cpfDigits: i.cpfDigits,
          proprietario: i.proprietario,
        })),
        supabase,
      });
      await onRefreshData();
      await handleRunSupabaseDiagnostic();
      setAuditMessage({
        type: res.errorCount > 0 ? "erro" : "ok",
        text:
          res.errorCount > 0
            ? `${res.updatedCount} PDF(s) vinculado(s), ${res.errorCount} erro(s): ${res.errors[0] || ""}`
            : `${res.updatedCount} PDF(s) do Drive vinculado(s) com sucesso${
                res.createdSelosCount > 0
                  ? ` (${res.createdSelosCount} novo(s) selo(s) incluído(s) no Checklist)`
                  : ""
              }.`,
      });
    } catch (err) {
      setAuditMessage({
        type: "erro",
        text: err instanceof Error ? err.message : "Erro ao vincular PDFs do Drive.",
      });
    } finally {
      setLinkingDriveBusy(false);
    }
  };

  const filteredRows = useMemo(() => {
    const q = searchFilter.trim().toLowerCase();
    return resolvedRows.filter((item) => {
      if (listFilter === "vinculados" && item.effectiveStatus !== "matched") return false;
      if (listFilter === "ambiguous" && item.effectiveStatus !== "ambiguous") return false;
      if (listFilter === "sem_vinculo" && item.effectiveStatus !== "unmatched") return false;
      if (listFilter === "erro" && item.uploadState?.status !== "erro") return false;

      if (!q) return true;
      const haystack = [
        item.row.fileName,
        item.row.relativePath,
        item.effectiveSelo?.numero_selo || "",
        item.effectiveSelo?.localizacao || "",
        item.effectiveSelo?.poligonal || "",
        item.effectiveTitular || "",
      ]
        .join(" ")
        .toLowerCase();
      return haystack.includes(q);
    });
  }, [listFilter, resolvedRows, searchFilter]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const paginatedRows = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredRows.slice(start, start + PAGE_SIZE);
  }, [filteredRows, safePage]);

  const assignPickerSelos = useMemo(() => {
    if (!assigningRowId) return [];
    const q = assignSearch.trim().toLowerCase();
    const list = activeSelos.filter((s) => {
      if (!q) return true;
      const owner = titularBySeloId.get(s.id) || "";
      return (
        s.numero_selo.toLowerCase().includes(q) ||
        s.localizacao.toLowerCase().includes(q) ||
        s.poligonal.toLowerCase().includes(q) ||
        owner.toLowerCase().includes(q)
      );
    });
    return list.slice(0, 30);
  }, [activeSelos, assignSearch, assigningRowId, titularBySeloId]);

  const handleAssignSelo = (rowId: string, selo: SeloItem | null) => {
    setManualOverrides((prev) => ({
      ...prev,
      [rowId]: selo,
    }));
    setAssigningRowId(null);
    setAssignSearch("");
  };

  const handleClearBatch = () => {
    if (uploading) return;
    setMatches([]);
    setManualOverrides({});
    setRowStates({});
    setUploadSummary(null);
    setUploadError(null);
    setIgnoredNonPdfCount(0);
    setAssigningRowId(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
    if (folderInputRef.current) folderInputRef.current.value = "";
  };

  const runBatchUpload = async (onlyFailedRows: boolean) => {
    setUploadError(null);
    setUploadSummary(null);

    const queue: PdfBatchUploadItem[] = [];
    const conflictingDuplicateSeals = new Set<string>();
    const alreadyCatalogedFiles = new Set<string>();
    for (const item of resolvedRows) {
      if (!item.effectiveSelo || !item.row.file || item.oversize) continue;
      if (!includeNewSealsInChecklist && item.effectiveSelo.id.startsWith("pending-excel::")) continue;
      if (item.row.catalogMatch?.relation === "mesma_versao_ou_copia") {
        alreadyCatalogedFiles.add(item.row.fileName);
        continue;
      }
      // Do mesmo laudo, só o arquivo principal (versão mais recente) é enviado
      if (item.isSecondaryVariant) continue;
      if (onlyFailedRows) {
        if (item.uploadState?.status !== "erro") continue;
      } else {
        if (item.uploadState?.status === "enviado") continue;
        if (skipExisting && item.alreadyHasPdf) continue;
      }
      if (item.duplicateTargetInBatch) {
        conflictingDuplicateSeals.add(
          `${item.effectiveSelo.numero_selo} (${item.effectiveSelo.localizacao})`,
        );
        continue;
      }
      queue.push({
        id: item.row.id,
        file: item.row.file,
        targetSelo: item.effectiveSelo,
        cpfDigits: item.row.effectiveCpfDigits || item.row.matchedCpf?.replace(/\D/g, ""),
        proprietario: item.effectiveTitular || item.row.clues.extractedOwnerName,
      });
    }

    if (conflictingDuplicateSeals.size > 0 && queue.length === 0) {
      setUploadError(
        `Existem documentos diferentes apontando para o mesmo selo (${Array.from(conflictingDuplicateSeals).join(", ")}). Desvincule o arquivo excedente antes de enviar para evitar conflito.`,
      );
      return;
    }

    if (conflictingDuplicateSeals.size > 0) {
      setUploadError(
        `Atenção: ${conflictingDuplicateSeals.size} selo(s) com documentos diferentes no mesmo lote (${Array.from(conflictingDuplicateSeals).join(", ")}) ficaram de fora até você revisar.`,
      );
    }

    if (queue.length === 0) {
      setUploadError(
        alreadyCatalogedFiles.size > 0
          ? `Nenhum PDF enviado: ${Array.from(alreadyCatalogedFiles).join(", ")} já está(ão) catalogado(s) para este CPF/selo. Duplicatas não podem ser reenviadas.`
          : onlyFailedRows
            ? "Não há itens com erro para reenviar."
            : "Nenhum PDF elegível para envio (verifique os selos vinculados ou desmarque 'Pular selos que já têm PDF').",
      );
      return;
    }

    await executeUploadQueue(queue, onlyFailedRows);
  };

  return (
    <div className="space-y-4">
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <FileText className="w-5 h-5 text-red-600 shrink-0" />
              <span>Passo 2 · Enviar Todas as OS (PDFs)</span>
            </h2>
            <p className="text-xs text-slate-600 mt-1 max-w-3xl">
              Arraste os PDFs para cruzar com os selos já cadastrados. A seleção apenas analisa os arquivos; o envio e a criação de selos novos exigem sua confirmação.
            </p>
            <div className="mt-2 flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
              <span className="px-2 py-0.5 rounded-lg border border-slate-200 bg-slate-50 font-semibold">
                {titularesLoading
                  ? "Carregando base de CPFs e titulares..."
                  : `${moradoresWithCpfCount.toLocaleString("pt-BR")} CPF(s) salvos · ${titularBySeloId.size.toLocaleString("pt-BR")} selo(s) c/ titular (${cpfBySeloId.size.toLocaleString("pt-BR")} c/ CPF) · ${moradoresWithPdfTitleCount.toLocaleString("pt-BR")} OS catalogada(s)`}
              </span>
              {isOnline && (
                <button
                  type="button"
                  disabled={titularesLoading || uploading}
                  onClick={() => void handleRefreshTitularBaseAndRematch()}
                  className="px-2 py-0.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-50 font-semibold text-slate-700 inline-flex items-center gap-1"
                >
                  <RefreshCw className={`w-3 h-3 ${titularesLoading ? "animate-spin" : ""}`} />
                  <span>Atualizar base</span>
                </button>
              )}
              {(missingMoradoresTable || missingMoradoresPdfCols) && (
                <>
                  <button
                    type="button"
                    onClick={async () => {
                      try {
                        await navigator.clipboard.writeText(MORADORES_CPF_SCHEMA_SQL);
                        setCopiedMoradoresSql(true);
                        window.setTimeout(() => setCopiedMoradoresSql(false), 3000);
                      } catch {
                        setShowMoradoresSqlPreview(true);
                      }
                    }}
                    className="px-2 py-0.5 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 font-semibold text-amber-900 inline-flex items-center gap-1"
                  >
                    {copiedMoradoresSql ? (
                      <Check className="w-3 h-3 text-emerald-700" />
                    ) : (
                      <Copy className="w-3 h-3" />
                    )}
                    <span>
                      {copiedMoradoresSql
                        ? "SQL copiado!"
                        : "Copiar SQL pendente (Supabase)"}
                    </span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowMoradoresSqlPreview((v) => !v)}
                    className="px-2 py-0.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 font-semibold text-slate-700 inline-flex items-center gap-1"
                  >
                    <Database className="w-3 h-3 text-slate-600" />
                    <span>{showMoradoresSqlPreview ? "Ocultar SQL" : "Ver SQL"}</span>
                  </button>
                </>
              )}
            </div>
            {moradoresErrorMsg && (
              <div className="mt-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-[11px] text-rose-900">
                <strong>Erro ao consultar moradores_cpf no Supabase:</strong> {moradoresErrorMsg}
              </div>
            )}
            {!titularesLoading && !missingMoradoresTable && missingMoradoresPdfCols && (
              <div className="mt-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-[11px] text-amber-950">
                <strong>Atualização pendente no Supabase:</strong> rode o SQL acima no SQL Editor para ativar as colunas de catálogo de PDFs.
              </div>
            )}
            {!titularesLoading && !missingMoradoresTable && cpfBySeloId.size === 0 && moradoresSnapshot.length === 0 && (
              <div className="mt-2 rounded-lg border border-sky-200 bg-sky-50 px-3 py-2 text-[11px] text-sky-950">
                <strong>Dica:</strong> passe suas planilhas Excel no <strong>Passo 1 (Planilhas Excel)</strong> primeiro para preencher os CPFs e eliminar ambíguos automaticamente.
              </div>
            )}
            {missingMoradoresTable && (
              <div className="mt-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-[11px] text-amber-950 flex flex-wrap items-center justify-between gap-2">
                <span>
                  A tabela <code className="bg-amber-100 px-1 rounded">public.moradores_cpf</code> ainda não foi criada no Supabase; usando cache local e <code className="bg-amber-100 px-1 rounded">servicos_selos</code>.
                </span>
                <button
                  type="button"
                  onClick={async () => {
                    try {
                      await navigator.clipboard.writeText(MORADORES_CPF_SCHEMA_SQL);
                      setCopiedMoradoresSql(true);
                      window.setTimeout(() => setCopiedMoradoresSql(false), 3000);
                    } catch {
                      setShowMoradoresSqlPreview(true);
                    }
                  }}
                  className="px-2.5 py-1 rounded bg-amber-800 hover:bg-amber-900 text-white font-bold inline-flex items-center gap-1"
                >
                  {copiedMoradoresSql ? (
                    <Check className="w-3 h-3" />
                  ) : (
                    <Copy className="w-3 h-3" />
                  )}
                  <span>{copiedMoradoresSql ? "SQL copiado!" : "Copiar SQL completo"}</span>
                </button>
              </div>
            )}
            {showMoradoresSqlPreview && (
              <div className="mt-2 rounded-xl border border-slate-200 bg-slate-900 text-slate-100 p-3 space-y-2">
                <div className="flex items-center justify-between gap-2 text-[11px]">
                  <span className="font-bold text-amber-300">
                    Cole no SQL Editor do Supabase e clique em Run:
                  </span>
                  <button
                    type="button"
                    onClick={async () => {
                      try {
                        await navigator.clipboard.writeText(MORADORES_CPF_SCHEMA_SQL);
                        setCopiedMoradoresSql(true);
                        window.setTimeout(() => setCopiedMoradoresSql(false), 3000);
                      } catch {
                        setCopiedMoradoresSql(false);
                      }
                    }}
                    className="px-2 py-0.5 rounded bg-amber-600 hover:bg-amber-500 text-white font-bold inline-flex items-center gap-1"
                  >
                    {copiedMoradoresSql ? <Check className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
                    <span>{copiedMoradoresSql ? "Copiado!" : "Copiar tudo"}</span>
                  </button>
                </div>
                <pre className="text-[10px] leading-relaxed overflow-x-auto max-h-48 whitespace-pre-wrap select-all font-mono">
                  {MORADORES_CPF_SCHEMA_SQL}
                </pre>
              </div>
            )}
          </div>
          {matches.length > 0 && (
            <button
              type="button"
              onClick={handleClearBatch}
              disabled={uploading}
              className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 hover:bg-slate-50 disabled:opacity-50 text-xs font-semibold text-slate-700 flex items-center gap-1.5"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Limpar lote</span>
            </button>
          )}
        </div>

        <input
          ref={fileInputRef}
          type="file"
          multiple
          accept=".pdf,application/pdf"
          className="hidden"
          onChange={(e) => {
            if (e.target.files && e.target.files.length > 0) {
              void handleFileListSelected(e.target.files);
            }
          }}
        />
        <input
          ref={folderInputRef}
          type="file"
          multiple
          accept=".pdf,application/pdf"
          className="hidden"
          onChange={(e) => {
            if (e.target.files && e.target.files.length > 0) {
              void handleFileListSelected(e.target.files);
            }
          }}
        />

        <div className="rounded-xl border border-emerald-200 bg-emerald-50/60 p-3.5 space-y-2.5">
          <div className="space-y-0.5">
            <p className="text-xs font-bold text-emerald-950">Localização deste lote (opcional)</p>
            <p className="text-[11px] text-emerald-900">
              Pode enviar todos os PDFs juntos deixando em <strong>Todos os núcleos</strong>: o sistema cruza automaticamente pelo CPF do nome do arquivo e lê a 1ª página dos PDFs sem CPF/vínculo único. Selecione Núcleo/Poligonal apenas se quiser restringir um lote específico.
            </p>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-[minmax(0,2fr)_minmax(0,1fr)_auto] gap-2 items-end">
            <label className="space-y-1 min-w-0">
              <span className="block text-[11px] font-semibold text-slate-700">Núcleo (localização)</span>
              <select
                aria-label="Núcleo (localização) do lote"
                value={scopeLocalizacao}
                disabled={uploading || matchingBusy}
                onChange={(e) => applyLocationScope(e.target.value, "")}
                className="w-full min-h-[38px] px-2.5 rounded-lg border border-slate-300 bg-white text-xs font-semibold text-slate-900"
              >
                <option value="">Todos os núcleos (identificação automática)</option>
                {scopeLocalizacaoOptions.map((loc) => <option key={loc} value={loc}>{loc}</option>)}
              </select>
            </label>
            <label className="space-y-1 min-w-0">
              <span className="block text-[11px] font-semibold text-slate-700">Poligonal</span>
              <select
                aria-label="Poligonal do lote"
                value={scopePoligonal}
                disabled={!scopeLocalizacao || uploading || matchingBusy}
                onChange={(e) => applyLocationScope(scopeLocalizacao, e.target.value)}
                className="w-full min-h-[38px] px-2.5 rounded-lg border border-slate-300 bg-white text-xs font-semibold text-slate-900 disabled:opacity-50"
              >
                <option value="">Todas</option>
                {scopePoligonalOptions.map((pol) => <option key={pol} value={pol}>{pol}</option>)}
              </select>
            </label>
            {scopeLocalizacao && (
              <button
                type="button"
                disabled={uploading || matchingBusy}
                onClick={() => applyLocationScope("", "")}
                className="min-h-[38px] px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-bold text-slate-800"
              >
                Limpar
              </button>
            )}
          </div>
        </div>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => void handleDrop(e)}
          className={`rounded-2xl border-2 border-dashed p-6 text-center transition-colors space-y-3 ${
            isDragging
              ? "border-red-500 bg-red-50/70"
              : "border-slate-300 bg-slate-50/60 hover:border-slate-400"
          }`}
        >
          <div className="w-12 h-12 rounded-2xl bg-red-100 text-red-700 flex items-center justify-center mx-auto">
            <UploadCloud className="w-6 h-6" />
          </div>
          <div className="space-y-1">
            <p className="text-sm font-bold text-slate-900">
              Arraste aqui sua pasta de laudos PDF ou clique para selecionar
            </p>
            <p className="text-xs text-slate-500">
              Aceita múltiplos arquivos <code>.pdf</code> ou pastas misturadas. Limite individual de 25 MB.
            </p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2.5 pt-1">
            <button
              type="button"
              disabled={uploading || matchingBusy}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[42px] px-4 py-2 rounded-xl bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-2 shadow-xs"
            >
              <FileText className="w-4 h-4" />
              <span>Selecionar arquivos (.pdf)</span>
            </button>
            <button
              type="button"
              disabled={uploading || matchingBusy}
              onClick={() => folderInputRef.current?.click()}
              className="min-h-[42px] px-4 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-bold inline-flex items-center gap-2"
            >
              <FolderUp className="w-4 h-4 text-red-600" />
              <span>Selecionar pasta inteira</span>
            </button>
          </div>

          <div className="flex flex-col items-center gap-2 pt-1">
            <label className="inline-flex items-center justify-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={autoUploadExactMatches}
                disabled={uploading}
                onChange={(e) => setAutoUploadExactMatches(e.target.checked)}
                className="rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
              />
              <span>Enviar automaticamente os PDFs 100% confirmados ao selecionar (opcional)</span>
            </label>
            <label className="inline-flex items-center justify-center gap-2 text-xs font-semibold text-amber-900 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={includeNewSealsInChecklist}
                disabled
                className="rounded border-slate-300 text-amber-600 focus:ring-amber-600"
              />
              <span>Criação de selos inéditos pelo PDF bloqueada; cadastre novos selos pelo aplicativo</span>
            </label>
          </div>
        </div>

        {ignoredNonPdfCount > 0 && (
          <p className="text-xs text-slate-500">
            {ignoredNonPdfCount} arquivo(s) não-PDF ignorado(s) automaticamente na seleção.
          </p>
        )}

        {matchingBusy && (
          <div className="rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 text-xs font-semibold text-slate-700 flex items-center gap-2">
            <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d]" />
            <span>
              {firstPageScanProgress
                ? `Lendo CPF da 1ª página (${firstPageScanProgress.done}/${firstPageScanProgress.total}) para cruzar PDFs sem separação por área...`
                : `Cruzando PDFs pelo CPF e selo com ${activeSelos.length} selos cadastrados...`}
            </span>
          </div>
        )}
      </section>

      {matches.length > 0 && (
        <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
          {/* KPIs do cruzamento */}
          <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5">
            <div className="rounded-xl border border-slate-200 bg-slate-50 p-3">
              <p className="text-[11px] font-semibold text-slate-500 uppercase">Total de PDFs</p>
              <p className="text-lg font-bold font-mono-tabular text-slate-900">{stats.total}</p>
            </div>
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-3">
              <p className="text-[11px] font-semibold text-emerald-800 uppercase">
                Cruzados com selo
              </p>
              <p className="text-lg font-bold font-mono-tabular text-emerald-900">
                {stats.matchedCount}
              </p>
            </div>
            <div className="rounded-xl border border-amber-200 bg-amber-50/80 p-3">
              <p className="text-[11px] font-semibold text-amber-800 uppercase">
                Ambíguos (revisar)
              </p>
              <p className="text-lg font-bold font-mono-tabular text-amber-900">
                {stats.ambiguousCount}
              </p>
            </div>
            <div className="rounded-xl border border-rose-200 bg-rose-50/70 p-3">
              <p className="text-[11px] font-semibold text-rose-800 uppercase">Sem vínculo</p>
              <p className="text-lg font-bold font-mono-tabular text-rose-900">
                {stats.unmatchedCount}
              </p>
            </div>
            <div className="rounded-xl border border-blue-200 bg-blue-50/70 p-3 col-span-2 sm:col-span-1">
              <p className="text-[11px] font-semibold text-blue-800 uppercase">Já possuem PDF</p>
              <p className="text-lg font-bold font-mono-tabular text-blue-900">
                {stats.alreadyHasPdfCount}
              </p>
            </div>
          </div>

          {/* Relatório de Códigos Divergentes por Área */}
          {divergenceReport.totalDivergent > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50/60 p-3.5 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div className="space-y-0.5">
                  <div className="text-xs font-bold text-amber-950 flex items-center gap-1.5">
                    <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
                    <span>
                      Relatório de Códigos Divergentes e Áreas ({divergenceReport.totalDivergent} arquivo(s) em{" "}
                      {divergenceReport.byArea.filter((a) => a.totalDivergentCount > 0).length} área(s))
                    </span>
                  </div>
                  <p className="text-[11px] text-amber-900">
                    {divergenceReport.totalPadraoQu} padrão Q_U convertido(s) (ex.: QC_U26 → C26) ·{" "}
                    {divergenceReport.totalCodigoDiferente} código diferente (cruzado p/ titular) ·{" "}
                    {divergenceReport.totalSomenteTitular} sem código no nome ·{" "}
                    {divergenceReport.totalAmbiguo + divergenceReport.totalSemVinculo} pendente(s).
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setShowDivergencePanel((prev) => !prev)}
                    className="min-h-[34px] px-3 rounded-lg border border-amber-300 bg-white hover:bg-amber-100/60 text-amber-950 text-xs font-bold"
                  >
                    {showDivergencePanel ? "Ocultar resumo por área" : "Ver resumo por área"}
                  </button>
                  <button
                    type="button"
                    disabled={exportingDivergences}
                    onClick={() => void handleExportDivergenceExcel()}
                    className="min-h-[34px] px-3 rounded-lg bg-amber-700 hover:bg-amber-800 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    <span>
                      {exportingDivergences
                        ? "Gerando Excel..."
                        : "Exportar Divergências (.xlsx)"}
                    </span>
                  </button>
                </div>
              </div>

              {showDivergencePanel && (
                <div className="space-y-2.5 pt-1 border-t border-amber-200/80">
                  <div className="rounded-lg bg-white/90 border border-amber-200 p-2.5 text-[11px] text-slate-700 space-y-1">
                    <p className="font-bold text-slate-900">Por que os códigos divergem?</p>
                    <p>
                      • <strong>Padrão Q_U (ex.: QC_U26, QB_U06):</strong> o sistema gerador do PDF grava{" "}
                      <code>Q[Quadra]_U[Unidade]</code> separado, enquanto no app/planilha o selo fica junto (<code>C26</code>, <code>B6</code>). O app já converte automaticamente e confirma pelo titular.
                    </p>
                    <p>
                      • <strong>Código diferente / Somente titular:</strong> quando a quadra ou zero à esquerda divergem do cadastro no app, ou o arquivo só traz o nome do morador; o cruzamento pelo titular garante o vínculo correto.
                    </p>
                  </div>
                  <div className="overflow-x-auto rounded-lg border border-amber-200 bg-white">
                    <table className="w-full text-left text-[11px]">
                      <thead className="bg-amber-100/60 text-amber-950 font-bold">
                        <tr>
                          <th className="px-2.5 py-2">Área / Localização</th>
                          <th className="px-2 py-2 text-right">PDFs</th>
                          <th className="px-2 py-2 text-right">Q_U → Selo</th>
                          <th className="px-2 py-2 text-right">Cód. Diverg.</th>
                          <th className="px-2 py-2 text-right">Só Titular</th>
                          <th className="px-2 py-2 text-right">Pend.</th>
                          <th className="px-2.5 py-2">Exemplos (PDF → App)</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {divergenceReport.byArea
                          .filter((a) => a.totalDivergentCount > 0)
                          .map((areaRow) => (
                            <tr key={areaRow.area} className="hover:bg-slate-50">
                              <td className="px-2.5 py-1.5 font-semibold text-slate-900">
                                {areaRow.area}
                              </td>
                              <td className="px-2 py-1.5 text-right font-mono-tabular">
                                {areaRow.totalFiles}
                              </td>
                              <td className="px-2 py-1.5 text-right font-mono-tabular text-sky-800">
                                {areaRow.padraoQuCount}
                              </td>
                              <td className="px-2 py-1.5 text-right font-mono-tabular text-amber-800">
                                {areaRow.codigoDiferenteCount}
                              </td>
                              <td className="px-2 py-1.5 text-right font-mono-tabular text-indigo-800">
                                {areaRow.somenteTitularCount}
                              </td>
                              <td className="px-2 py-1.5 text-right font-mono-tabular text-rose-800">
                                {areaRow.ambiguoCount + areaRow.semVinculoCount}
                              </td>
                              <td className="px-2.5 py-1.5 font-mono-tabular text-slate-600">
                                {areaRow.exemplosCodigos.join(" · ") || "—"}
                              </td>
                            </tr>
                          ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Opções e ações principais */}
          <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-3.5 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="space-y-1.5">
                <label className="flex items-center gap-2 text-xs font-semibold text-slate-800 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={skipExisting}
                    disabled={uploading}
                    onChange={(e) => setSkipExisting(e.target.checked)}
                    className="rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
                  />
                  <span>Pular selos que já possuem PDF salvo (evita reenvio desnecessário)</span>
                </label>
                <label className="flex items-center gap-2 text-xs font-semibold text-slate-800 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={replaceDriveDuplicate}
                    disabled={uploading}
                    onChange={(e) => setReplaceDriveDuplicate(e.target.checked)}
                    className="rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
                  />
                  <span>
                    Substituir arquivo com mesmo nome na pasta do Google Drive (requer Apps Script
                    v2.11+)
                  </span>
                </label>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {uploading ? (
                  <button
                    type="button"
                    onClick={() => {
                      abortRef.current = true;
                    }}
                    className="min-h-[42px] px-4 rounded-xl bg-red-600 hover:bg-red-700 text-white text-xs font-bold inline-flex items-center gap-2"
                  >
                    <X className="w-4 h-4" />
                    <span>Cancelar envio</span>
                  </button>
                ) : (
                  <>
                    {stats.errorCount > 0 && (
                      <button
                        type="button"
                        onClick={() => void runBatchUpload(true)}
                        disabled={!isOnline}
                        className="min-h-[42px] px-4 rounded-xl border border-red-300 bg-red-50 hover:bg-red-100 disabled:opacity-50 text-red-800 text-xs font-bold inline-flex items-center gap-2"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        <span>Reenviar {stats.errorCount} com erro</span>
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => void runBatchUpload(false)}
                      disabled={!isOnline || stats.readyToUploadCount === 0}
                      className="min-h-[42px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-2 shadow-xs"
                    >
                      <UploadCloud className="w-4 h-4" />
                      <span>Enviar {stats.readyToUploadCount} PDF(s) pendentes</span>
                    </button>
                  </>
                )}
              </div>
            </div>

            {uploadProgress && (
              <div className="space-y-1.5 pt-1">
                <div className="flex items-center justify-between text-xs font-semibold text-slate-700">
                  <span className="truncate pr-3">
                    Enviando (1 por vez para economizar memória): {uploadProgress.currentFile}
                  </span>
                  <span className="font-mono-tabular shrink-0">
                    {uploadProgress.done}/{uploadProgress.total}
                  </span>
                </div>
                <div className="h-2 w-full rounded-full bg-slate-200 overflow-hidden">
                  <div
                    className="h-full rounded-full bg-[#176b4d] transition-all duration-300"
                    style={{
                      width: `${Math.min(
                        100,
                        Math.max(3, Math.round((uploadProgress.done / uploadProgress.total) * 100)),
                      )}%`,
                    }}
                  />
                </div>
              </div>
            )}

            {uploadSummary && (
              <div
                className={`rounded-xl border px-3.5 py-2.5 text-xs space-y-1 ${
                  uploadSummary.errorCount > 0
                    ? "border-amber-300 bg-amber-50 text-amber-950"
                    : "border-emerald-300 bg-emerald-50 text-emerald-950"
                }`}
              >
                <div className="font-bold flex items-center gap-1.5">
                  <CheckCircle2 className="w-4 h-4 shrink-0" />
                  <span>
                    Lote concluído{uploadSummary.aborted ? " (interrompido pelo administrador)" : ""}:{" "}
                    {uploadSummary.uploadedCount} enviado(s) e vinculado(s),{" "}
                    {(uploadSummary.createdSelosCount || 0) > 0
                      ? `${uploadSummary.createdSelosCount} selo(s) incluído(s) na página inicial, `
                      : ""}
                    {uploadSummary.skippedExistingCount} já tinham PDF, {uploadSummary.errorCount}{" "}
                    erro(s).
                  </span>
                </div>
                {uploadSummary.needsDriveAuth && (
                  <div className="mt-2 rounded-lg border border-red-200 bg-white/80 p-3 text-xs text-red-900 space-y-2">
                    <div className="font-bold flex flex-wrap items-center justify-between gap-2">
                      <span>Por que o Drive ainda bloqueou o envio:</span>
                      <div className="flex flex-wrap items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => void handleCopyUpdatedGasScript()}
                          className="px-2.5 py-1 rounded-lg bg-[#176b4d] hover:bg-[#13583f] text-white text-[11px] font-bold inline-flex items-center gap-1.5"
                        >
                          {copiedGasScript ? (
                            <Check className="w-3 h-3" />
                          ) : (
                            <Copy className="w-3 h-3" />
                          )}
                          <span>
                            {copiedGasScript ? "Script v2.15 copiado!" : "Copiar Script v2.15"}
                          </span>
                        </button>
                        <button
                          type="button"
                          onClick={() => void handleQuickTestDrive()}
                          disabled={driveQuickTestBusy || !isOnline}
                          className="px-2.5 py-1 rounded-lg border border-red-300 bg-red-50 hover:bg-red-100 disabled:opacity-50 text-red-800 text-[11px] font-bold inline-flex items-center gap-1.5"
                        >
                          <RefreshCw
                            className={`w-3 h-3 ${driveQuickTestBusy ? "animate-spin" : ""}`}
                          />
                          <span>
                            {driveQuickTestBusy
                              ? "Testando Drive..."
                              : "Testar permissão do Drive nesta URL"}
                          </span>
                        </button>
                      </div>
                    </div>
                    {uploadSummary.driveErrorDetail && (
                      <p className="text-[11px] font-mono bg-red-50 border border-red-200 rounded px-2 py-1 text-red-900 break-words">
                        Detalhe do Apps Script: {uploadSummary.driveErrorDetail}
                      </p>
                    )}
                    <ul className="list-disc pl-4 space-y-1 text-[11px] text-slate-700 leading-relaxed">
                      <li>
                        Se <code>autorizarDrive</code> der erro de permissão direto no editor sem abrir a
                        janela de consentimento do Google: ative <strong>Configurações do projeto &gt;
                        Mostrar &ldquo;appsscript.json&rdquo;</strong> e confira se{" "}
                        <code>oauthScopes</code> inclui{" "}
                        <code>https://www.googleapis.com/auth/drive</code> (e confirme que nenhum
                        outro arquivo <code>.gs</code> no projeto tem <code>@OnlyCurrentDoc</code>).
                      </li>
                      <li>
                        Se você já autorizou antes sem marcar a caixa do Drive, remova o acesso antigo
                        do script em{" "}
                        <a
                          href="https://myaccount.google.com/connections"
                          target="_blank"
                          rel="noopener noreferrer"
                          referrerPolicy="no-referrer"
                          className="underline font-bold text-red-800"
                        >
                          myaccount.google.com/connections
                        </a>
                        , execute <code>autorizarDrive</code> novamente e marque{" "}
                        <strong>Selecionar tudo</strong> (acesso completo ao Drive).
                      </li>
                      <li>
                        Por fim, publique em{" "}
                        <strong>Implantar &gt; Gerenciar implantações &gt; Editar (lápis)</strong>{" "}
                        com <strong>Executar como: Eu</strong>,{" "}
                        <strong>Quem pode acessar: Qualquer pessoa</strong> e{" "}
                        <strong>Versão: Nova versão</strong>.
                      </li>
                    </ul>
                    {driveQuickTestResult && (
                      <div
                        className={`rounded-lg border px-2.5 py-2 text-[11px] font-medium ${
                          driveQuickTestResult.ok
                            ? "border-emerald-300 bg-emerald-50 text-emerald-900"
                            : "border-red-300 bg-red-50 text-red-900"
                        }`}
                      >
                        <div>{driveQuickTestResult.message}</div>
                        {driveQuickTestResult.rawError && !driveQuickTestResult.ok && (
                          <div className="mt-1 font-mono text-[10px] opacity-90 break-words">
                            {driveQuickTestResult.rawError}
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}

            {uploadError && (
              <div className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-800 flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{uploadError}</span>
              </div>
            )}
          </div>

          {/* Filtros de inspeção do lote */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              {(
                [
                  { id: "todos", label: `Todos (${stats.total})` },
                  { id: "vinculados", label: `Vinculados (${stats.matchedCount})` },
                  { id: "ambiguous", label: `Ambíguos (${stats.ambiguousCount})` },
                  { id: "sem_vinculo", label: `Sem vínculo (${stats.unmatchedCount})` },
                  ...(stats.errorCount > 0
                    ? [{ id: "erro" as const, label: `Com erro (${stats.errorCount})` }]
                    : []),
                ] as Array<{ id: ListFilter; label: string }>
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => {
                    setListFilter(tab.id);
                    setPage(1);
                  }}
                  className={`min-h-[34px] px-3 rounded-lg text-xs font-bold border transition-colors ${
                    listFilter === tab.id
                      ? "border-[#176b4d] bg-[#176b4d] text-white"
                      : "border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            <div className="relative w-full sm:w-72">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchFilter}
                onChange={(e) => {
                  setSearchFilter(e.target.value);
                  setPage(1);
                }}
                placeholder="Filtrar arquivo, selo, área ou titular..."
                className="w-full min-h-[36px] rounded-lg border border-slate-200 bg-slate-50 pl-8 pr-8 text-xs text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
              />
              {searchFilter && (
                <button
                  type="button"
                  onClick={() => {
                    setSearchFilter("");
                    setPage(1);
                  }}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          </div>

          {/* Lista paginada */}
          <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden">
            {paginatedRows.length === 0 ? (
              <div className="p-6 text-center text-xs text-slate-500">
                Nenhum PDF encontrado neste filtro.
              </div>
            ) : (
              paginatedRows.map((item) => {
                const { row, effectiveSelo, effectiveStatus, effectiveTitular, uploadState } = item;
                const openHref = buildOptimizedPdfOpenUrl(
                  uploadState?.fileUrl || effectiveSelo?.laudo_pdf_url,
                );
                const isAssigning = assigningRowId === row.id;

                return (
                  <div key={row.id} className="p-3 bg-white space-y-2">
                    <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5">
                      {/* Arquivo selecionado */}
                      <div className="min-w-0 flex-1 space-y-0.5">
                        <div className="flex items-center gap-2 flex-wrap">
                          <FileText className="w-4 h-4 text-red-600 shrink-0" />
                          <span className="text-xs font-bold text-slate-900 break-all">
                            {row.fileName}
                          </span>
                          <span className="text-[11px] font-mono-tabular text-slate-500">
                            {formatFileSize(row.sizeBytes)}
                          </span>
                          {item.oversize && (
                            <span className="px-1.5 py-0.5 rounded bg-red-100 text-red-800 text-[10px] font-bold">
                              Acima de 25 MB
                            </span>
                          )}
                          {item.duplicateTargetInBatch && (
                            <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-bold">
                              Documentos diferentes no mesmo selo
                            </span>
                          )}
                          {(row.variant.kind !== "original" || item.documentGroupSize > 1) && (
                            <span className="px-1.5 py-0.5 rounded bg-indigo-100 text-indigo-900 text-[10px] font-bold">
                              {row.variant.label}
                              {item.documentGroupSize > 1
                                ? ` · mesmo laudo (${item.documentGroupSize} arquivos)`
                                : ""}
                            </span>
                          )}
                          {item.isSecondaryVariant && (
                            <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 text-[10px] font-bold">
                              Não será enviado (o arquivo principal deste laudo já está no lote)
                            </span>
                          )}
                          {!item.hasOverride && row.divergence.category === "padrao_qu" && (
                            <span className="px-1.5 py-0.5 rounded bg-sky-100 text-sky-900 text-[10px] font-bold font-mono-tabular">
                              {row.divergence.pdfCode} → {row.divergence.appCode}
                            </span>
                          )}
                          {!item.hasOverride &&
                            (row.divergence.category === "codigo_diferente" ||
                              row.divergence.category === "somente_titular") && (
                              <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-bold">
                                {row.divergence.category === "somente_titular"
                                  ? "Cruzado p/ CPF/titular"
                                  : `Cód. PDF: ${row.divergence.pdfCode}`}
                              </span>
                            )}
                          {row.effectiveCpfDigits && (
                            <span className="px-1.5 py-0.5 rounded bg-sky-100 text-sky-900 text-[10px] font-bold font-mono-tabular">
                              CPF: {formatCpfDigits(row.effectiveCpfDigits)}
                            </span>
                          )}
                          {(row.willCreateSeloInChecklist ||
                            effectiveSelo?.id.startsWith("pending-excel::")) && (
                            <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-900 text-[10px] font-bold">
                              {includeNewSealsInChecklist ? "Novo selo autorizado p/ Checklist" : "Selo novo: não será criado nem enviado"}
                            </span>
                          )}
                          {row.catalogMatch && (
                            <span
                              className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                row.catalogMatch.relation === "nova_versao"
                                  ? "bg-emerald-100 text-emerald-900"
                                  : row.catalogMatch.relation === "mesma_versao_ou_copia"
                                    ? "bg-blue-100 text-blue-900"
                                    : "bg-amber-100 text-amber-900"
                              }`}
                              title={`PDF já catalogado: ${row.catalogMatch.catalogedFileName}`}
                            >
                              {row.catalogMatch.relation === "nova_versao"
                                ? `Nova versão de ${row.catalogMatch.catalogedFileName}`
                                : row.catalogMatch.relation === "mesma_versao_ou_copia"
                                  ? `Duplicado já catalogado (${row.catalogMatch.catalogedFileName})`
                                  : row.catalogMatch.relation === "versao_mais_antiga"
                                    ? `Versão anterior à catalogada (${row.catalogMatch.catalogedFileName})`
                                    : `Catálogo atual: ${row.catalogMatch.catalogedFileName}`}
                            </span>
                          )}
                        </div>
                        {row.clues.extractedOwnerName && (
                          <p className="text-[11px] text-emerald-800 font-medium pl-6">
                            Proprietário extraído: {row.clues.extractedOwnerName}
                            {row.clues.quadraUnidadeTag
                              ? ` · Selo esperado: ${row.clues.quadraUnidadeTag.quadra}${row.clues.quadraUnidadeTag.unidade}`
                              : ""}
                          </p>
                        )}
                        {row.matchReasons.length > 0 && !item.hasOverride && (
                          <p className="text-[11px] text-slate-500 pl-6">
                            Pistas: {row.matchReasons.join(" · ")}
                          </p>
                        )}
                      </div>

                      {/* Selo vinculado / seletor */}
                      <div className="flex flex-wrap items-center gap-2 shrink-0">
                        {effectiveStatus === "matched" && effectiveSelo ? (
                          <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 px-2.5 py-1.5 text-xs space-y-0.5">
                            <div className="flex items-center gap-1.5 flex-wrap">
                              <span className="font-bold font-mono-tabular text-emerald-950">
                                Selo {effectiveSelo.numero_selo}
                              </span>
                              <span className="text-slate-400">·</span>
                              <span className="font-semibold text-emerald-900">
                                {effectiveSelo.localizacao}
                              </span>
                              <span className="text-slate-400">·</span>
                              <span className="font-mono-tabular text-emerald-800">
                                Pol. {effectiveSelo.poligonal}
                              </span>
                              {item.alreadyHasPdf && uploadState?.status !== "enviado" && (
                                <span className="px-1.5 py-0.5 rounded bg-blue-100 text-blue-800 text-[10px] font-bold">
                                  Já tem PDF
                                </span>
                              )}
                            </div>
                            {effectiveTitular && (
                              <div className="text-[11px] text-emerald-800">
                                Titular: {effectiveTitular}
                              </div>
                            )}
                          </div>
                        ) : effectiveStatus === "ambiguous" ? (
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="px-2 py-1 rounded-lg border border-amber-200 bg-amber-50 text-amber-900 text-[11px] font-bold">
                              {row.candidates.length}{" "}
                              {row.candidates.length === 1 ? "selo possível" : "selos possíveis"}
                            </span>
                            {row.candidates.slice(0, 3).map((cand) => (
                              <button
                                key={cand.selo.id}
                                type="button"
                                disabled={uploading}
                                onClick={() => handleAssignSelo(row.id, cand.selo)}
                                className="px-2.5 py-1 rounded-lg border border-amber-300 bg-white hover:bg-amber-50 text-[11px] font-bold text-slate-800 text-left"
                              >
                                {cand.selo.numero_selo} · {cand.selo.localizacao} (Pol.{" "}
                                {cand.selo.poligonal})
                                {cand.titular ? ` · ${cand.titular}` : ""}
                              </button>
                            ))}
                          </div>
                        ) : (
                          <span className="px-2.5 py-1 rounded-lg border border-rose-200 bg-rose-50 text-rose-800 text-[11px] font-bold">
                            Nenhum selo encontrado
                          </span>
                        )}

                        <button
                          type="button"
                          disabled={uploading}
                          onClick={() => {
                            setAssigningRowId(isAssigning ? null : row.id);
                            setAssignSearch(
                              row.clues.textTokens[0] ||
                                row.clues.primarySealCodesNorm[0]?.toUpperCase() ||
                                "",
                            );
                          }}
                          className="min-h-[34px] px-2.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 inline-flex items-center gap-1"
                        >
                          <Link2 className="w-3.5 h-3.5" />
                          <span>{effectiveSelo ? "Alterar" : "Vincular selo"}</span>
                        </button>

                        {openHref && (
                          <a
                            href={openHref}
                            target="_blank"
                            rel="noopener noreferrer"
                            referrerPolicy="no-referrer"
                            className="min-h-[34px] px-2.5 rounded-lg border border-red-200 bg-red-50 hover:bg-red-100 text-red-700 text-xs font-bold inline-flex items-center gap-1"
                          >
                            <ExternalLink className="w-3 h-3" />
                            <span>Abrir</span>
                          </a>
                        )}

                        {uploadState && (
                          <span
                            className={`px-2 py-1 rounded-lg text-[11px] font-bold ${
                              uploadState.status === "enviado"
                                ? "bg-emerald-100 text-emerald-800"
                                : uploadState.status === "enviando"
                                  ? "bg-amber-100 text-amber-800"
                                  : uploadState.status === "ignorado_existente"
                                    ? "bg-blue-100 text-blue-800"
                                    : uploadState.status === "erro"
                                      ? "bg-red-100 text-red-800"
                                      : "bg-slate-100 text-slate-600"
                            }`}
                          >
                            {uploadState.status === "enviado"
                              ? "Enviado"
                              : uploadState.status === "enviando"
                                ? "Enviando..."
                                : uploadState.status === "ignorado_existente"
                                  ? "Pulado (já tinha PDF)"
                                  : uploadState.status === "erro"
                                    ? "Erro"
                                    : "Cancelado"}
                          </span>
                        )}
                      </div>
                    </div>

                    {uploadState?.status === "erro" && uploadState.errorMessage && (
                      <p className="text-[11px] text-red-700 font-medium pl-6">
                        {uploadState.errorMessage}
                      </p>
                    )}

                    {/* Seletor manual inline para este PDF */}
                    {isAssigning && (
                      <div className="rounded-xl border border-slate-200 bg-slate-50 p-3 space-y-2">
                        <div className="flex items-center gap-2">
                          <input
                            type="text"
                            value={assignSearch}
                            onChange={(e) => setAssignSearch(e.target.value)}
                            placeholder="Buscar por número do selo, localização, poligonal ou titular..."
                            className="flex-1 min-h-[36px] rounded-lg border border-slate-300 bg-white px-3 text-xs text-slate-900 focus:border-[#176b4d] focus:outline-none"
                          />
                          {effectiveSelo && (
                            <button
                              type="button"
                              onClick={() => handleAssignSelo(row.id, null)}
                              className="min-h-[36px] px-2.5 rounded-lg border border-rose-200 bg-rose-50 text-rose-700 text-xs font-semibold"
                            >
                              Desvincular
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => setAssigningRowId(null)}
                            className="min-h-[36px] px-2.5 rounded-lg border border-slate-200 bg-white text-slate-600 text-xs font-semibold"
                          >
                            Fechar
                          </button>
                        </div>

                        <div className="max-h-48 overflow-y-auto divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white">
                          {assignPickerSelos.length === 0 ? (
                            <p className="p-3 text-xs text-slate-500">
                              Nenhum selo cadastrado encontrado para esta busca.
                            </p>
                          ) : (
                            assignPickerSelos.map((cand) => {
                              const owner = titularBySeloId.get(cand.id);
                              return (
                                <button
                                  key={cand.id}
                                  type="button"
                                  onClick={() => handleAssignSelo(row.id, cand)}
                                  className="w-full px-3 py-2 text-left hover:bg-emerald-50 text-xs flex items-center justify-between gap-2"
                                >
                                  <div className="min-w-0">
                                    <span className="font-bold font-mono-tabular text-slate-900">
                                      Selo {cand.numero_selo}
                                    </span>{" "}
                                    <span className="text-slate-600">
                                      · {cand.localizacao} · Pol. {cand.poligonal}
                                    </span>
                                    {owner && (
                                      <span className="text-emerald-700 font-medium">
                                        {" "}
                                        · {owner}
                                      </span>
                                    )}
                                  </div>
                                  <span className="text-[11px] font-bold text-[#176b4d] shrink-0">
                                    Vincular
                                  </span>
                                </button>
                              );
                            })
                          )}
                        </div>
                      </div>
                    )}
                  </div>
                );
              })
            )}
          </div>

          {/* Paginação */}
          {totalPages > 1 && (
            <div className="flex items-center justify-between text-xs text-slate-600 pt-1">
              <span>
                Mostrando {(safePage - 1) * PAGE_SIZE + 1}–
                {Math.min(safePage * PAGE_SIZE, filteredRows.length)} de {filteredRows.length}
              </span>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="min-h-[34px] px-2.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 inline-flex items-center gap-1"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                  <span>Anterior</span>
                </button>
                <span className="font-mono-tabular px-2 font-semibold">
                  {safePage} / {totalPages}
                </span>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="min-h-[34px] px-2.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 inline-flex items-center gap-1"
                >
                  <span>Próxima</span>
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          )}
        </section>
      )}

      {/* Auditoria dos PDFs já enviados na base atual */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="text-sm sm:text-base font-bold text-slate-900 flex items-center gap-2">
              <ShieldAlert className="w-4 h-4 text-amber-700 shrink-0" />
              <span>
                Auditoria dos PDFs e Google Drive ({uploadedAuditReport.totalComPdf} OS vinculadas)
              </span>
            </h3>
            <p className="text-xs text-slate-600 mt-0.5">
              Ferramenta opcional para buscar PDFs antigos no Drive ou revisar conflitos.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setShowUploadedAudit((prev) => !prev)}
              className="min-h-[36px] px-3.5 rounded-xl border border-slate-300 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-800"
            >
              {showUploadedAudit ? "Recolher auditoria / Drive" : "Ver auditoria / Drive"}
            </button>
          </div>
        </div>

        {(showUploadedAudit ||
          (supabaseDiag && !supabaseDiag.hasLaudoPdfColumn && supabaseDiag.supabaseConfigured) ||
          (supabaseDiag &&
            supabaseDiag.hasLaudoPdfColumn &&
            supabaseDiag.remoteWithPdfCount > 0 &&
            supabaseDiag.localWithPdfCount === 0)) && (
          <div className="space-y-3 pt-1">
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                disabled={!isOnline || diagLoading}
                onClick={() => void handleRunSupabaseDiagnostic()}
                className="min-h-[36px] px-3 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-bold inline-flex items-center gap-1.5"
              >
                <Database className={`w-3.5 h-3.5 ${diagLoading ? "animate-pulse" : ""}`} />
                <span>{diagLoading ? "Verificando..." : "Verificar no Supabase"}</span>
              </button>
              <button
                type="button"
                disabled={!isOnline || driveScanLoading}
                onClick={() => void handleScanGoogleDrivePdfs()}
                className="min-h-[36px] px-3 rounded-xl border border-amber-300 bg-amber-50 hover:bg-amber-100 disabled:opacity-50 text-amber-950 text-xs font-bold inline-flex items-center gap-1.5"
              >
                <FolderSearch className={`w-3.5 h-3.5 ${driveScanLoading ? "animate-spin" : ""}`} />
                <span>
                  {driveScanLoading ? "Buscando no Drive..." : "Buscar PDFs no Google Drive"}
                </span>
              </button>
              {uploadedAuditReport.totalLinksNaoOtimizados > 0 && (
                <button
                  type="button"
                  disabled={!isOnline || optimizingLinksBusy}
                  onClick={() => void handleOptimizeAllDriveLinks()}
                  className="min-h-[36px] px-3 rounded-xl border border-sky-300 bg-sky-50 hover:bg-sky-100 disabled:opacity-50 text-sky-900 text-xs font-bold inline-flex items-center gap-1.5"
                >
                  <Sparkles className="w-3.5 h-3.5" />
                  <span>
                    {optimizingLinksBusy
                      ? "Otimizando..."
                      : `Otimizar ${uploadedAuditReport.totalLinksNaoOtimizados} link(s) Drive`}
                  </span>
                </button>
              )}
              <button
                type="button"
                disabled={exportingAudit}
                onClick={() => void handleExportUploadedAuditExcel()}
                className="min-h-[36px] px-3 rounded-xl bg-slate-800 hover:bg-slate-900 disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>{exportingAudit ? "Exportando..." : "Exportar Auditoria (.xlsx)"}</span>
              </button>
            </div>

            {supabaseDiag && (
              <div className="rounded-xl border border-slate-200 bg-slate-50/90 p-3.5 text-xs space-y-2.5">
                {!supabaseDiag.hasLaudoPdfColumn && supabaseDiag.supabaseConfigured ? (
                  <div className="space-y-2 text-rose-900">
                    <div className="font-bold flex items-center gap-1.5">
                      <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0" />
                      <span>
                        Atenção: falta criar a coluna <code className="bg-rose-100 px-1 rounded">laudo_pdf_url</code> no seu Supabase!
                      </span>
                    </div>
                    <div className="flex flex-wrap items-center gap-2">
                      <code className="bg-white border border-rose-200 rounded-lg px-2.5 py-1.5 text-[11px] font-mono text-slate-900 whitespace-pre-wrap">
                        {SQL_ADD_LAUDO_PDF_COL}
                      </code>
                      <button
                        type="button"
                        onClick={() => void handleCopySqlSnippet()}
                        className="min-h-[32px] px-2.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white text-[11px] font-bold inline-flex items-center gap-1"
                      >
                        {copiedSql ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                        <span>{copiedSql ? "SQL copiado!" : "Copiar comando SQL"}</span>
                      </button>
                    </div>
                  </div>
                ) : supabaseDiag.hasLaudoPdfColumn &&
                  supabaseDiag.remoteWithPdfCount > 0 &&
                  supabaseDiag.localWithPdfCount === 0 ? (
                  <div className="flex flex-wrap items-center justify-between gap-2 text-amber-950">
                    <p className="font-bold flex items-center gap-1.5">
                      <Database className="w-4 h-4 text-amber-700 shrink-0" />
                      <span>
                        O Supabase já tem {supabaseDiag.remoteWithPdfCount} selo(s) com PDF salvo, mas o cache local deste PC está com 0.
                      </span>
                    </p>
                    <button
                      type="button"
                      disabled={!isOnline || syncingFromSupabaseBusy}
                      onClick={() => void handleSyncLinksFromSupabase()}
                      className="min-h-[34px] px-3 rounded-lg bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${syncingFromSupabaseBusy ? "animate-spin" : ""}`} />
                      <span>
                        {syncingFromSupabaseBusy
                          ? "Sincronizando..."
                          : `Sincronizar ${supabaseDiag.remoteWithPdfCount} link(s) do Supabase`}
                      </span>
                    </button>
                  </div>
                ) : (
                  <p className="font-bold text-slate-900 flex items-center gap-1.5">
                    <Database className="w-4 h-4 text-slate-600 shrink-0" />
                    <span>
                      Supabase verificado: {supabaseDiag.remoteWithPdfCount} selo(s) com PDF vinculado (de {supabaseDiag.totalSelosRemote} selos ativos no banco).
                    </span>
                  </p>
                )}
              </div>
            )}
          </div>
        )}

        {/* Resultado da busca direta no Google Drive */}
        {(driveScanError || driveFilesFound.length > 0 || driveFolderUrl) && (
          <div className="rounded-xl border border-amber-200 bg-amber-50/60 p-3.5 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="space-y-0.5">
                <p className="text-xs font-bold text-amber-950 flex items-center gap-1.5">
                  <FolderSearch className="w-4 h-4 text-amber-700 shrink-0" />
                  <span>
                    {driveScanError
                      ? "Consulta ao Google Drive"
                      : `Google Drive ("Checklist de Obras - Laudos PDF"): ${driveFilesFound.length} PDF(s) encontrado(s)`}
                  </span>
                </p>
                {!driveScanError && driveFilesFound.length > 0 && (
                  <p className="text-[11px] text-amber-900">
                    {driveDocumentGroups.length} laudo(s) distinto(s)
                    {driveDocumentStats.withVersions > 0
                      ? ` (${driveDocumentStats.withVersions} com cópias/versões agrupadas)`
                      : ""}{" "}
                    · {driveLinkableItems.length} pronto(s) para vincular agora a selos ainda sem
                    OS no Supabase · {driveDocumentStats.alreadyLinked} já vinculado(s) ·{" "}
                    {driveDocumentStats.conflicts} com documentos diferentes no mesmo selo ·{" "}
                    {driveDocumentStats.unidentified} sem vínculo automático.
                  </p>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {driveFolderUrl && (
                  <a
                    href={driveFolderUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    referrerPolicy="no-referrer"
                    className="min-h-[34px] px-3 rounded-lg border border-amber-300 bg-white hover:bg-amber-100/60 text-amber-950 text-xs font-bold inline-flex items-center gap-1.5"
                  >
                    <ExternalLink className="w-3.5 h-3.5" />
                    <span>Abrir pasta no Google Drive</span>
                  </a>
                )}
                {driveLinkableItems.length > 0 && (
                  <button
                    type="button"
                    disabled={!isOnline || linkingDriveBusy}
                    onClick={() => void handleLinkAllDrivePdfsToSupabase()}
                    className="min-h-[34px] px-3 rounded-lg bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-1.5"
                  >
                    <Link2 className="w-3.5 h-3.5" />
                    <span>
                      {linkingDriveBusy
                        ? "Vinculando..."
                        : `Vincular ${driveLinkableItems.length} PDF(s) do Drive no Supabase`}
                    </span>
                  </button>
                )}
              </div>
            </div>

            {driveScanError && (
              <div className="rounded-lg border border-amber-300 bg-white p-3.5 text-[11px] text-slate-700 space-y-2.5">
                <p className="font-bold text-rose-800">{driveScanError}</p>
                {driveScanNeedsScriptUpdate && (
                  <div className="space-y-2.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => void handleCopyUpdatedGasScript()}
                        className="min-h-[34px] px-3 rounded-lg bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold inline-flex items-center gap-1.5"
                      >
                        {copiedGasScript ? (
                          <Check className="w-3.5 h-3.5" />
                        ) : (
                          <Copy className="w-3.5 h-3.5" />
                        )}
                        <span>
                          {copiedGasScript
                            ? "Código v2.15 copiado!"
                            : "Copiar Script Atualizado (v2.15)"}
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleDownloadUpdatedGasScript()}
                        className="min-h-[34px] px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-xs font-bold inline-flex items-center gap-1.5"
                      >
                        <FileDown className="w-3.5 h-3.5" />
                        <span>Baixar .gs</span>
                      </button>
                      <a
                        href="https://drive.google.com/drive/search?q=Checklist%20de%20Obras%20-%20Laudos%20PDF"
                        target="_blank"
                        rel="noopener noreferrer"
                        referrerPolicy="no-referrer"
                        className="min-h-[34px] px-3 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-950 text-xs font-bold inline-flex items-center gap-1.5"
                      >
                        <ExternalLink className="w-3.5 h-3.5" />
                        <span>Abrir busca no Google Drive</span>
                      </a>
                    </div>
                    <ol className="list-decimal list-inside space-y-1 text-slate-600">
                      <li>
                        Clique em <strong>Copiar Script Atualizado (v2.15)</strong> acima.
                      </li>
                      <li>
                        Abra sua planilha no Google Sheets &gt;{" "}
                        <strong>Extensões &gt; Apps Script</strong>, apague o código atual, cole o
                        novo e salve (<kbd className="px-1 bg-slate-100 rounded">Ctrl+S</kbd>).
                      </li>
                      <li>
                        Clique em{" "}
                        <strong>
                          Implantar &gt; Gerenciar implantações &gt; Editar (lápis) &gt; Versão: Nova
                          versão &gt; Implantar
                        </strong>
                        .
                      </li>
                      <li>
                        Volte aqui e clique em <strong>Buscar PDFs no Google Drive</strong> para
                        listar e vincular todos os uploads automaticamente no Supabase.
                      </li>
                    </ol>
                  </div>
                )}
              </div>
            )}

            {!driveScanError && driveFilesFound.length > 0 && (
              <div className="max-h-64 overflow-y-auto divide-y divide-amber-200/60 rounded-lg border border-amber-200 bg-white">
                {driveDocumentGroups.slice(0, 80).map((group) => {
                  const r = group.primary;
                  const driveEntry = driveEntryById.get(r.id);
                  const matched = r.matchedSelo;
                  const linkedUrl = String(matched?.laudo_pdf_url || "").trim();
                  const alreadyInSupabase = Boolean(linkedUrl);
                  const linkedFileId = extractGoogleDriveFileId(linkedUrl);
                  const hasVariants = group.items.length > 1;
                  const isConflict = Boolean(matched && r.duplicateTargetInBatch);
                  return (
                    <div
                      key={group.key}
                      data-testid="drive-laudo-group"
                      className="px-3 py-2 space-y-1.5 text-[11px]"
                    >
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                        <div className="min-w-0 space-y-0.5">
                          <div className="font-bold text-slate-900 break-all">
                            {hasVariants ? r.variant.baseFileName : r.fileName}
                            {hasVariants && (
                              <span className="ml-1.5 px-1.5 py-0.5 rounded bg-indigo-100 text-indigo-900 text-[10px] font-bold whitespace-nowrap">
                                {group.versionCount > 1
                                  ? `${group.versionCount} versões`
                                  : "mesmo laudo"}
                                {group.copyCount > 0
                                  ? ` · ${group.copyCount} cópia(s) repetida(s)`
                                  : ""}
                              </span>
                            )}
                          </div>
                          <div className="text-slate-500">
                            Pasta Drive:{" "}
                            <strong>{driveEntry?.folderName || "(Raiz de Laudos PDF)"}</strong>
                            {matched ? (
                              <>
                                {" · "}
                                <span className="text-emerald-800 font-semibold">
                                  → Selo {matched.numero_selo} ({matched.localizacao} · Pol.{" "}
                                  {matched.poligonal})
                                  {r.matchedTitular ? ` · ${r.matchedTitular}` : ""}
                                </span>
                              </>
                            ) : (
                              <span className="text-rose-700 font-semibold">
                                {" · "}Não identificado automaticamente
                              </span>
                            )}
                          </div>
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {isConflict ? (
                            <span className="px-2 py-0.5 rounded bg-rose-100 text-rose-800 font-bold">
                              Outro documento no mesmo selo — revisar
                            </span>
                          ) : alreadyInSupabase ? (
                            <span className="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold">
                              Já no Supabase
                            </span>
                          ) : matched ? (
                            <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-900 font-bold">
                              Pronto p/ vincular
                            </span>
                          ) : null}
                          {!hasVariants && driveEntry?.fileUrl && (
                            <a
                              href={driveEntry.fileUrl}
                              target="_blank"
                              rel="noopener noreferrer"
                              referrerPolicy="no-referrer"
                              className="min-h-[28px] px-2 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-800 font-bold inline-flex items-center gap-1"
                            >
                              <ExternalLink className="w-3 h-3" />
                              <span>Drive</span>
                            </a>
                          )}
                        </div>
                      </div>

                      {hasVariants && (
                        <ul className="rounded-lg border border-indigo-100 bg-indigo-50/50 divide-y divide-indigo-100">
                          {group.items.map((v) => {
                            const vEntry = driveEntryById.get(v.id);
                            const isLinkedHere = Boolean(linkedFileId && linkedFileId === v.id);
                            const willBeLinked =
                              !alreadyInSupabase && !isConflict && Boolean(matched) && v.id === r.id;
                            return (
                              <li
                                key={v.id}
                                className="px-2.5 py-1.5 flex flex-wrap items-center justify-between gap-2"
                              >
                                <div className="min-w-0 flex flex-wrap items-center gap-1.5">
                                  <span
                                    className={`px-1.5 py-0.5 rounded text-[10px] font-bold whitespace-nowrap ${
                                      v.variant.kind === "copia"
                                        ? "bg-slate-200 text-slate-700"
                                        : "bg-indigo-100 text-indigo-900"
                                    }`}
                                  >
                                    {v.variant.label}
                                  </span>
                                  <span className="text-slate-700 break-all">{v.fileName}</span>
                                  {isLinkedHere && (
                                    <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[10px] font-bold whitespace-nowrap">
                                      Vinculada ao selo
                                    </span>
                                  )}
                                  {willBeLinked && (
                                    <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-bold whitespace-nowrap">
                                      Será vinculada
                                    </span>
                                  )}
                                </div>
                                {vEntry?.fileUrl && (
                                  <a
                                    href={vEntry.fileUrl}
                                    target="_blank"
                                    rel="noopener noreferrer"
                                    referrerPolicy="no-referrer"
                                    aria-label={`Abrir ${v.fileName} no Drive`}
                                    className="min-h-[26px] px-2 rounded border border-slate-200 bg-white hover:bg-slate-100 text-slate-800 font-bold inline-flex items-center gap-1 shrink-0"
                                  >
                                    <ExternalLink className="w-3 h-3" />
                                    <span>Abrir</span>
                                  </a>
                                )}
                              </li>
                            );
                          })}
                        </ul>
                      )}
                    </div>
                  );
                })}
                {driveDocumentGroups.length > 80 && (
                  <div className="p-2 text-center text-[11px] text-slate-500 bg-slate-50">
                    Exibindo 80 de {driveDocumentGroups.length} laudos encontrados no Google Drive.
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {auditMessage && (
          <div
            className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium ${
              auditMessage.type === "ok"
                ? "border-emerald-200 bg-emerald-50 text-emerald-900"
                : "border-rose-200 bg-rose-50 text-rose-800"
            }`}
          >
            {auditMessage.text}
          </div>
        )}

        {showUploadedAudit && (
          <div className="space-y-3 pt-1">
            {/* KPIs da Auditoria */}
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5">
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-3">
                <p className="text-[11px] font-semibold text-slate-500 uppercase">Com OS (PDF)</p>
                <p className="text-lg font-bold font-mono-tabular text-slate-900">
                  {uploadedAuditReport.totalComPdf}{" "}
                  <span className="text-xs font-normal text-slate-500">
                    / {uploadedAuditReport.totalSelosAtivos}
                  </span>
                </p>
              </div>
              <div
                className={`rounded-xl border p-3 ${
                  uploadedAuditReport.totalDuplicados + uploadedAuditReport.totalDivergentesLote > 0
                    ? "border-rose-300 bg-rose-50"
                    : "border-emerald-200 bg-emerald-50/70"
                }`}
              >
                <p className="text-[11px] font-semibold uppercase text-rose-900">
                  PDFs Duplicados/Conflito
                </p>
                <p className="text-lg font-bold font-mono-tabular text-rose-900">
                  {uploadedAuditReport.totalDuplicados +
                    uploadedAuditReport.totalDivergentesLote +
                    uploadedAuditReport.totalLinksInvalidos}
                </p>
              </div>
              <div className="rounded-xl border border-amber-200 bg-amber-50/80 p-3">
                <p className="text-[11px] font-semibold text-amber-900 uppercase">
                  Sem Titular p/ Conferir
                </p>
                <p className="text-lg font-bold font-mono-tabular text-amber-900">
                  {uploadedAuditReport.totalSemTitular}
                </p>
              </div>
              <div className="rounded-xl border border-sky-200 bg-sky-50/70 p-3">
                <p className="text-[11px] font-semibold text-sky-900 uppercase">
                  Links p/ Otimizar
                </p>
                <p className="text-lg font-bold font-mono-tabular text-sky-900">
                  {uploadedAuditReport.totalLinksNaoOtimizados}
                </p>
              </div>
              <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-3 col-span-2 sm:col-span-1">
                <p className="text-[11px] font-semibold text-emerald-800 uppercase">Conformes</p>
                <p className="text-lg font-bold font-mono-tabular text-emerald-900">
                  {uploadedAuditReport.totalConformes}
                </p>
              </div>
            </div>
            {/* Cobertura por Área */}
            {uploadedAuditReport.byArea.length > 0 && (
              <div className="overflow-x-auto app-scrollbar rounded-xl border border-slate-200">
                <table className="w-full text-left text-[11px]">
                  <thead className="bg-slate-50 text-slate-700 font-bold border-b border-slate-200">
                    <tr>
                      <th className="px-3 py-2">Área / Localização</th>
                      <th className="px-2 py-2 text-right">Selos</th>
                      <th className="px-2 py-2 text-right">Com OS</th>
                      <th className="px-2 py-2 text-right">Faltam</th>
                      <th className="px-2 py-2 text-right">Duplicados</th>
                      <th className="px-2 py-2 text-right">Sem Titular</th>
                      <th className="px-3 py-2 text-right">Cobertura</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {uploadedAuditReport.byArea.map((a) => (
                      <tr key={a.area} className="hover:bg-slate-50">
                        <td className="px-3 py-1.5 font-semibold text-slate-900">{a.area}</td>
                        <td className="px-2 py-1.5 text-right font-mono-tabular">
                          {a.totalSelos}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-tabular text-emerald-800 font-semibold">
                          {a.comPdf}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-tabular text-slate-600">
                          {a.semPdf}
                        </td>
                        <td
                          className={`px-2 py-1.5 text-right font-mono-tabular font-bold ${
                            a.duplicados > 0 ? "text-rose-700" : "text-slate-400"
                          }`}
                        >
                          {a.duplicados}
                        </td>
                        <td
                          className={`px-2 py-1.5 text-right font-mono-tabular ${
                            a.semTitular > 0 ? "text-amber-800 font-semibold" : "text-slate-400"
                          }`}
                        >
                          {a.semTitular}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-tabular font-semibold text-slate-800">
                          {a.percentualCobertura.toFixed(1)}%
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {/* Filtros da lista auditada */}
            <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5">
              <div className="flex flex-wrap items-center gap-1.5">
                {(
                  [
                    {
                      id: "problemas",
                      label: `Conflitos e Alertas (${uploadedAuditReport.items.filter((i) => i.severity !== "ok").length})`,
                    },
                    {
                      id: "duplicados",
                      label: `Duplicados (${uploadedAuditReport.totalDuplicados + uploadedAuditReport.totalDivergentesLote})`,
                    },
                    {
                      id: "sem_titular",
                      label: `Sem titular (${uploadedAuditReport.totalSemTitular})`,
                    },
                    {
                      id: "nao_otimizados",
                      label: `Links p/ otimizar (${uploadedAuditReport.totalLinksNaoOtimizados + uploadedAuditReport.totalLinksInvalidos})`,
                    },
                    {
                      id: "todos",
                      label: `Todos c/ PDF (${uploadedAuditReport.totalComPdf})`,
                    },
                  ] as Array<{ id: UploadedAuditFilter; label: string }>
                ).map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setAuditFilter(tab.id)}
                    className={`min-h-[32px] px-2.5 rounded-lg text-[11px] font-bold border transition-colors ${
                      auditFilter === tab.id
                        ? "border-slate-900 bg-slate-900 text-white"
                        : "border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
                    }`}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <select
                  value={auditAreaFilter}
                  onChange={(e) => setAuditAreaFilter(e.target.value)}
                  className="min-h-[34px] rounded-lg border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-800 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                >
                  <option value="">Todas as áreas</option>
                  {uploadedAuditReport.byArea
                    .filter((a) => a.comPdf > 0)
                    .map((a) => (
                      <option key={a.area} value={a.area}>
                        {a.area} ({a.comPdf})
                      </option>
                    ))}
                </select>
                <div className="relative w-full sm:w-56">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={auditSearch}
                    onChange={(e) => setAuditSearch(e.target.value)}
                    placeholder="Buscar selo ou titular..."
                    className="w-full min-h-[34px] rounded-lg border border-slate-200 bg-slate-50 pl-8 pr-7 text-xs text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
                  />
                  {auditSearch && (
                    <button
                      type="button"
                      onClick={() => setAuditSearch("")}
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>
                {filteredAuditItems.length > 0 && (
                  confirmBulkUnlink ? (
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        disabled={!isOnline || bulkUnlinkBusy}
                        onClick={() => void handleBulkUnlinkFiltered()}
                        className="min-h-[34px] px-3 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:opacity-60 text-white text-[11px] font-bold whitespace-nowrap"
                      >
                        {bulkUnlinkBusy && bulkUnlinkProgress
                          ? `Desvinculando ${bulkUnlinkProgress.done}/${bulkUnlinkProgress.total}...`
                          : `Confirmar desvincular ${filteredAuditItems.length}`}
                      </button>
                      <button
                        type="button"
                        disabled={bulkUnlinkBusy}
                        onClick={() => setConfirmBulkUnlink(false)}
                        className="min-h-[34px] px-2.5 rounded-lg border border-slate-200 bg-white text-slate-700 text-[11px] font-semibold"
                      >
                        Cancelar
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      disabled={!isOnline || bulkUnlinkBusy || Boolean(auditBusyId)}
                      onClick={() => setConfirmBulkUnlink(true)}
                      className="min-h-[34px] px-3 rounded-lg border border-rose-300 bg-rose-50 hover:bg-rose-100 disabled:opacity-50 text-rose-900 text-[11px] font-bold inline-flex items-center gap-1.5 whitespace-nowrap"
                      title="Remove apenas o vínculo de PDF dos selos exibidos no filtro atual para permitir reenvio limpo"
                    >
                      <Unlink className="w-3.5 h-3.5" />
                      <span>Desvincular filtrados ({filteredAuditItems.length})</span>
                    </button>
                  )
                )}
              </div>
            </div>

            {/* Itens da auditoria */}
            <div className="max-h-96 overflow-y-auto divide-y divide-slate-100 rounded-xl border border-slate-200">
              {filteredAuditItems.length === 0 ? (
                <div className="p-5 text-center text-xs text-slate-500">
                  {uploadedAuditReport.totalComPdf === 0
                    ? "Nenhum selo possui PDF vinculado até o momento."
                    : "Nenhum item encontrado neste filtro."}
                </div>
              ) : (
                filteredAuditItems.slice(0, 60).map((item) => {
                  const isConfirming = confirmUnlinkId === item.selo.id;
                  const isBusy = auditBusyId === item.selo.id;
                  return (
                    <div
                      key={item.selo.id}
                      className="p-3 bg-white flex flex-col md:flex-row md:items-center justify-between gap-2.5"
                    >
                      <div className="min-w-0 space-y-1">
                        <div className="flex items-center gap-2 flex-wrap">
                          <span
                            className={`px-1.5 py-0.5 rounded text-[10px] font-bold border ${
                              item.severity === "critico"
                                ? "border-rose-200 bg-rose-50 text-rose-800"
                                : item.severity === "atencao"
                                  ? "border-amber-200 bg-amber-50 text-amber-900"
                                  : "border-emerald-200 bg-emerald-50 text-emerald-800"
                            }`}
                          >
                            {item.issueLabel}
                          </span>
                          <span className="text-xs font-bold font-mono-tabular text-slate-900">
                            Selo {item.selo.numero_selo}
                          </span>
                          <span className="text-xs font-semibold text-slate-700">
                            · {item.selo.localizacao} · Pol. {item.selo.poligonal}
                          </span>
                        </div>
                        <p className="text-[11px] text-slate-600">
                          Titular: <strong>{item.titular}</strong> · {item.detail}
                        </p>
                      </div>

                      <div className="flex items-center gap-1.5 shrink-0">
                        {item.optimizedUrl && (
                          <a
                            href={item.optimizedUrl}
                            target="_blank"
                            rel="noopener noreferrer"
                            referrerPolicy="no-referrer"
                            className="min-h-[32px] px-2.5 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-[11px] font-bold uppercase inline-flex items-center gap-1"
                          >
                            <FileText className="w-3 h-3" />
                            <span>OS</span>
                            <ExternalLink className="w-2.5 h-2.5 opacity-75" />
                          </a>
                        )}
                        {isConfirming ? (
                          <div className="flex items-center gap-1">
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => void handleUnlinkConflictingPdf(item.selo)}
                              className="min-h-[32px] px-2.5 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:opacity-50 text-white text-[11px] font-bold"
                            >
                              {isBusy ? "Removendo..." : "Confirmar desvincular"}
                            </button>
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => setConfirmUnlinkId(null)}
                              className="min-h-[32px] px-2 rounded-lg border border-slate-200 bg-white text-slate-600 text-[11px] font-semibold"
                            >
                              Cancelar
                            </button>
                          </div>
                        ) : (
                          <button
                            type="button"
                            disabled={!isOnline || isBusy}
                            onClick={() => setConfirmUnlinkId(item.selo.id)}
                            className="min-h-[32px] px-2.5 rounded-lg border border-rose-200 bg-rose-50 hover:bg-rose-100 disabled:opacity-50 text-rose-800 text-[11px] font-bold inline-flex items-center gap-1"
                            title="Remove apenas o link salvo neste selo para permitir novo envio correto"
                          >
                            <Unlink className="w-3 h-3" />
                            <span>Desvincular</span>
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })
              )}
              {filteredAuditItems.length > 60 && (
                <div className="p-2.5 text-center text-[11px] text-slate-500 bg-slate-50">
                  Exibindo 60 de {filteredAuditItems.length} registros. Use os filtros ou exporte
                  para Excel para visualizar tudo.
                </div>
              )}
            </div>
          </div>
        )}
      </section>
    </div>
  );
};
