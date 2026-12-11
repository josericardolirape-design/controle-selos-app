import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FolderUp,
  Link2,
  RefreshCw,
  Search,
  Trash2,
  UploadCloud,
  X,
} from "lucide-react";
import { db } from "../../db/dexieDb";
import { getSupabaseClient } from "../../lib/supabaseClient";
import { DEFAULT_GAS_URL, isValidGasUrl } from "../../services/checklistClient";
import {
  type PdfBatchUploadItem,
  type PdfBatchUploadItemStatus,
  type PdfBatchUploadSummary,
  executeSequentialPdfBatchUpload,
} from "../../services/pdfBatchUpload";
import type { AreaItem, SeloItem } from "../../types/checklist";
import {
  type PdfBatchInputFile,
  type PdfBatchMatchResult,
  type ServicoTitularSource,
  buildSeloTitularIndex,
  matchPdfBatchToSelos,
  resolveSeloTitular,
} from "../../utils/pdfBatchMatcher";
import {
  exportPdfBatchDivergencesExcel,
  summarizePdfBatchDivergences,
} from "../../utils/pdfDivergenceReport";
import { buildOptimizedPdfOpenUrl } from "../../utils/pdfLinks";

const PAGE_SIZE = 25;
const MAX_PDF_BYTES = 25 * 1024 * 1024;

interface PdfBatchUploadTabProps {
  gasUrl: string;
  areas: AreaItem[];
  selosReferencia: SeloItem[];
  isOnline: boolean;
  onRefreshData: () => Promise<void>;
}

interface RowUploadState {
  status: PdfBatchUploadItemStatus;
  fileUrl?: string;
  errorMessage?: string;
}

type ListFilter = "todos" | "vinculados" | "ambiguous" | "sem_vinculo" | "erro";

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
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const folderInputRef = useRef<HTMLInputElement>(null);
  const abortRef = useRef(false);

  const [isDragging, setIsDragging] = useState(false);
  const [matchingBusy, setMatchingBusy] = useState(false);
  const [ignoredNonPdfCount, setIgnoredNonPdfCount] = useState(0);

  const [servicosSnapshot, setServicosSnapshot] = useState<ServicoTitularSource[]>([]);
  const [titularesLoading, setTitularesLoading] = useState(false);
  const [titularOrigin, setTitularOrigin] = useState<"local" | "supabase">("local");
  const [matches, setMatches] = useState<PdfBatchMatchResult[]>([]);
  const [manualOverrides, setManualOverrides] = useState<Record<string, SeloItem | null>>({});
  const [rowStates, setRowStates] = useState<Record<string, RowUploadState>>({});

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

  useEffect(() => {
    if (folderInputRef.current) {
      folderInputRef.current.setAttribute("webkitdirectory", "");
      folderInputRef.current.setAttribute("directory", "");
    }
  }, []);

  const loadTitularIndexRows = useCallback(
    async (preferRemote: boolean): Promise<ServicoTitularSource[]> => {
      setTitularesLoading(true);
      try {
        const localRows = await db.servicos_selos.toArray().catch(() => []);
        const deduped = new Map<string, ServicoTitularSource>();

        const addEntry = (entry: ServicoTitularSource) => {
          const owner = String(entry.proprietario || "").trim();
          if (!owner) return;
          const dedupeKey = [
            entry.selo_id || "",
            entry.localizacao_normalizada || entry.localizacaoTratada || "",
            entry.poligonal_normalizada || entry.poligonalTratada || "",
            entry.selo_normalizado || entry.seloConcatenado || "",
            owner.toLowerCase(),
          ].join("::");
          if (!deduped.has(dedupeKey)) {
            deduped.set(dedupeKey, entry);
          }
        };

        let fetchedFromSupabase = false;
        if (preferRemote && isOnline) {
          try {
            const supabase = getSupabaseClient();
            if (supabase) {
              const PAGE_LIMIT = 1000;
              for (let pageIdx = 0; pageIdx < 20; pageIdx += 1) {
                const from = pageIdx * PAGE_LIMIT;
                const to = from + PAGE_LIMIT - 1;
                const { data, error } = await supabase
                  .from("servicos_selos")
                  .select(
                    "selo_id, localizacao_tratada, localizacao_normalizada, poligonal_tratada, poligonal_normalizada, coluna_g, selo_concatenado, selo_normalizado, chave_concatenada, proprietario, coluna_i, coluna_j",
                  )
                  .neq("proprietario", "")
                  .range(from, to);

                if (error) break;
                const rows = Array.isArray(data) ? data : [];
                fetchedFromSupabase = true;
                for (const row of rows) {
                  addEntry({
                    selo_id: row.selo_id ?? null,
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
        setTitularOrigin(fetchedFromSupabase ? "supabase" : "local");
        return merged;
      } finally {
        setTitularesLoading(false);
      }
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

  const titularBySeloId = useMemo(() => {
    const idx = buildSeloTitularIndex(servicosSnapshot);
    const map = new Map<string, string>();
    for (const s of activeSelos) {
      const owner = resolveSeloTitular(s, idx);
      if (owner) map.set(s.id, owner);
    }
    return map;
  }, [activeSelos, servicosSnapshot]);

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

      setMatchingBusy(true);
      try {
        const currentServicos =
          servicosSnapshot.length > 0 && (!isOnline || titularOrigin === "supabase")
            ? servicosSnapshot
            : await loadTitularIndexRows(isOnline);

        const results = matchPdfBatchToSelos({
          files: pdfInputs,
          selos: activeSelos,
          areas,
          servicos: currentServicos,
        });

        setMatches(results);
        setManualOverrides({});
        setRowStates({});
        setPage(1);
        setListFilter("todos");
      } finally {
        setMatchingBusy(false);
      }
    },
    [activeSelos, areas, isOnline, loadTitularIndexRows, servicosSnapshot, titularOrigin],
  );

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
    // Recalcula colisões considerando alterações manuais
    const targetCounts = new Map<string, number>();
    const interim = matches.map((row) => {
      const hasOverride = Object.prototype.hasOwnProperty.call(manualOverrides, row.id);
      const effectiveSelo = hasOverride ? manualOverrides[row.id] : row.matchedSelo;
      if (effectiveSelo) {
        targetCounts.set(effectiveSelo.id, (targetCounts.get(effectiveSelo.id) || 0) + 1);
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
      };
    });

    return interim.map((item) => ({
      ...item,
      duplicateTargetInBatch: Boolean(
        item.effectiveSelo && (targetCounts.get(item.effectiveSelo.id) || 0) > 1,
      ),
    }));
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
        item.row.file &&
        !item.oversize &&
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
  }, [resolvedRows, skipExisting]);

  const divergenceReport = useMemo(
    () => summarizePdfBatchDivergences(matches),
    [matches],
  );

  const handleExportDivergenceExcel = async () => {
    if (matches.length === 0 || exportingDivergences) return;
    setExportingDivergences(true);
    try {
      await exportPdfBatchDivergencesExcel(matches);
    } finally {
      setExportingDivergences(false);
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

    const targetGasUrl = (gasUrl || DEFAULT_GAS_URL).trim();
    if (!isValidGasUrl(targetGasUrl)) {
      setUploadError(
        "URL do Google Apps Script (/exec) inválida. Configure na aba 'Fila & Conexões'.",
      );
      return;
    }

    if (!isOnline) {
      setUploadError(
        "Conecte-se à internet para enviar os PDFs ao Google Drive e gravar os links no Supabase.",
      );
      return;
    }

    const queue: PdfBatchUploadItem[] = [];
    for (const item of resolvedRows) {
      if (!item.effectiveSelo || !item.row.file || item.oversize) continue;
      if (onlyFailedRows) {
        if (item.uploadState?.status !== "erro") continue;
      } else {
        if (item.uploadState?.status === "enviado") continue;
        if (skipExisting && item.alreadyHasPdf) continue;
      }
      queue.push({
        id: item.row.id,
        file: item.row.file,
        targetSelo: item.effectiveSelo,
      });
    }

    if (queue.length === 0) {
      setUploadError(
        onlyFailedRows
          ? "Não há itens com erro para reenviar."
          : "Nenhum PDF elegível para envio (verifique os selos vinculados ou desmarque 'Pular selos que já têm PDF').",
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
      if (summary.uploadedCount > 0) {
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
  };

  return (
    <div className="space-y-4">
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <FileText className="w-5 h-5 text-red-600 shrink-0" />
              <span>Upload em Lote de Laudos PDF (PC · Administrador)</span>
            </h2>
            <p className="text-xs text-slate-600 mt-1 max-w-3xl">
              Selecione uma pasta inteira ou dezenas de PDFs de uma vez. O sistema prioriza o{" "}
              <strong>nome do titular/proprietário</strong> no banco de serviços junto com{" "}
              <strong>código do selo / unidade</strong> (inclusive quando o arquivo usa{" "}
              <code className="bg-slate-100 px-1 rounded">U26</code> no lugar de{" "}
              <code className="bg-slate-100 px-1 rounded">C26</code>),{" "}
              <strong>área</strong> e <strong>poligonal</strong>, envia 1 arquivo por vez para o
              Google Drive e salva apenas o link leve no Supabase.
            </p>
            <div className="mt-2 flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
              <span className="px-2 py-0.5 rounded-lg border border-slate-200 bg-slate-50 font-semibold">
                {titularesLoading
                  ? "Carregando titulares do Supabase..."
                  : `${titularBySeloId.size} selo(s) com titular indexado (${
                      titularOrigin === "supabase" ? "Supabase + local" : "cache local"
                    })`}
              </span>
              {isOnline && (
                <button
                  type="button"
                  disabled={titularesLoading || uploading}
                  onClick={() => void loadTitularIndexRows(true)}
                  className="px-2 py-0.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-50 font-semibold text-slate-700 inline-flex items-center gap-1"
                >
                  <RefreshCw className={`w-3 h-3 ${titularesLoading ? "animate-spin" : ""}`} />
                  <span>Atualizar titulares</span>
                </button>
              )}
            </div>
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
              Aceita múltiplos arquivos <code>.pdf</code> ou pastas inteiras (incluindo subpastas por
              obra/poligonal). Limite individual de 25 MB por PDF (Apps Script).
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
        </div>

        {ignoredNonPdfCount > 0 && (
          <p className="text-xs text-slate-500">
            {ignoredNonPdfCount} arquivo(s) não-PDF ignorado(s) automaticamente na seleção.
          </p>
        )}

        {matchingBusy && (
          <div className="rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 text-xs font-semibold text-slate-700 flex items-center gap-2">
            <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d]" />
            <span>Cruzando PDFs com {activeSelos.length} selos cadastrados...</span>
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
                    v2.11)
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
                      <span>Enviar {stats.readyToUploadCount} PDF(s) e vincular selos</span>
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
                    {uploadSummary.skippedExistingCount} já tinham PDF, {uploadSummary.errorCount}{" "}
                    erro(s).
                  </span>
                </div>
                {uploadSummary.needsDriveAuth && (
                  <p className="text-xs font-medium text-red-800">
                    Para liberar o Google Drive no Apps Script: abra o editor do Script, selecione a
                    função <strong>autorizarDrive</strong> e clique em <strong>Executar</strong>,
                    depois republique em <em>Gerenciar implantações &gt; Nova versão</em>.
                  </p>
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
                              2+ PDFs no mesmo selo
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
                                  ? "Cruzado p/ titular"
                                  : `Cód. PDF: ${row.divergence.pdfCode}`}
                              </span>
                            )}
                        </div>
                        {row.relativePath !== row.fileName && (
                          <p className="text-[11px] text-slate-500 truncate pl-6">
                            Pasta: {row.relativePath}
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
                              {row.candidates.length} selos possíveis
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
    </div>
  );
};
