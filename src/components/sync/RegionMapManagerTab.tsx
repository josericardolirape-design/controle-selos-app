import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  ExternalLink,
  FileImage,
  FileText,
  Link2,
  Map as MapIcon,
  RefreshCw,
  Search,
  Trash2,
  UploadCloud,
} from "lucide-react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import { normalizeArea, normalizeText } from "../../services/checklistClient";
import {
  loadRegionMapsFromDb,
  removeRegionMapEntry,
  resolveRegionMap,
  saveRegionMapLink,
  uploadAndSaveRegionMap,
} from "../../services/regionMaps";
import type {
  AreaItem,
  PoligonalItem,
  RegionMapEntry,
  RegionMapsMap,
  SeloItem,
} from "../../types/checklist";

interface RegionMapManagerTabProps {
  gasUrl: string;
  areas: AreaItem[];
  poligonaisDetalhadas?: PoligonalItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosReferencia: SeloItem[];
  regionMaps?: RegionMapsMap;
  isOnline: boolean;
  initialTarget?: { localizacao: string; poligonal: string; nonce?: number } | null;
  onRefreshData: () => Promise<void>;
}

export const RegionMapManagerTab: React.FC<RegionMapManagerTabProps> = ({
  gasUrl,
  areas,
  poligonaisDetalhadas = [],
  poligonaisPorArea,
  selosReferencia,
  regionMaps: regionMapsProp,
  isOnline,
  initialTarget,
  onRefreshData,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [localMaps, setLocalMaps] = useState<RegionMapsMap>(regionMapsProp || {});
  const [selectedLoc, setSelectedLoc] = useState<string>("");
  const [selectedPoly, setSelectedPoly] = useState<string>("*");
  const [directLinkInput, setDirectLinkInput] = useState("");
  const [searchFilter, setSearchFilter] = useState("");

  const [uploading, setUploading] = useState(false);
  const [savingLink, setSavingLink] = useState(false);
  const [removingKey, setRemovingKey] = useState<string | null>(null);
  const [confirmRemoveKey, setConfirmRemoveKey] = useState<string | null>(null);

  const [feedback, setFeedback] = useState<{
    type: "ok" | "warn" | "err";
    text: string;
  } | null>(null);

  useEffect(() => {
    if (regionMapsProp && Object.keys(regionMapsProp).length > 0) {
      setLocalMaps(regionMapsProp);
      return;
    }
    void loadRegionMapsFromDb().then((loaded) => {
      setLocalMaps(loaded);
    });
  }, [regionMapsProp]);

  const allLocalizacoes = useMemo(() => {
    const mapByNorm = new Map<string, string>();
    for (const a of areas) {
      const n = normalizeArea(a.nome);
      if (n && !mapByNorm.has(n)) mapByNorm.set(n, a.nome);
    }
    for (const p of poligonaisDetalhadas) {
      const n = normalizeArea(p.localizacao);
      if (n && !mapByNorm.has(n)) mapByNorm.set(n, p.localizacao);
    }
    for (const s of selosReferencia) {
      if (s.deleted_at) continue;
      const n = normalizeArea(s.localizacao);
      if (n && !mapByNorm.has(n)) mapByNorm.set(n, s.localizacao);
    }
    return Array.from(mapByNorm.values()).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { sensitivity: "base" }),
    );
  }, [areas, poligonaisDetalhadas, selosReferencia]);

  useEffect(() => {
    if (initialTarget?.localizacao) {
      setSelectedLoc(initialTarget.localizacao);
      setSelectedPoly(initialTarget.poligonal || "*");
      return;
    }
    if (!selectedLoc && allLocalizacoes.length > 0) {
      setSelectedLoc(allLocalizacoes[0]);
    }
  }, [initialTarget, allLocalizacoes, selectedLoc]);

  const availablePoligonais = useMemo(() => {
    if (!selectedLoc) return [] as string[];
    const areaNorm = normalizeArea(selectedLoc);
    const seen = new Map<string, string>();

    for (const p of poligonaisPorArea[areaNorm] || []) {
      const k = normalizeText(p);
      if (k && !seen.has(k)) seen.set(k, p);
    }
    for (const p of poligonaisDetalhadas) {
      if (normalizeArea(p.localizacao) !== areaNorm) continue;
      const k = normalizeText(p.poligonal);
      if (k && !seen.has(k)) seen.set(k, p.poligonal);
    }
    for (const s of selosReferencia) {
      if (s.deleted_at || normalizeArea(s.localizacao) !== areaNorm) continue;
      const k = normalizeText(s.poligonal);
      if (k && !seen.has(k)) seen.set(k, s.poligonal);
    }

    return Array.from(seen.values()).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { numeric: true, sensitivity: "base" }),
    );
  }, [selectedLoc, poligonaisPorArea, poligonaisDetalhadas, selosReferencia]);

  const currentSelectionMap = useMemo(
    () =>
      selectedLoc
        ? resolveRegionMap(localMaps, selectedLoc, selectedPoly === "*" ? null : selectedPoly)
        : null,
    [localMaps, selectedLoc, selectedPoly],
  );

  const configuredEntries = useMemo(() => {
    const q = normalizeArea(searchFilter);
    return Object.values(localMaps)
      .filter((entry) => {
        if (!q) return true;
        return normalizeArea(
          `${entry.localizacao} ${entry.poligonal} ${entry.fileName}`,
        ).includes(q);
      })
      .sort(
        (a, b) =>
          a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" }) ||
          a.poligonal.localeCompare(b.poligonal, "pt-BR", { numeric: true, sensitivity: "base" }),
      );
  }, [localMaps, searchFilter]);

  const areasSemMapa = useMemo(() => {
    return allLocalizacoes.filter((loc) => !resolveRegionMap(localMaps, loc, null));
  }, [allLocalizacoes, localMaps]);

  const handleFileSelected = async (file: File | undefined) => {
    if (!file) return;
    if (!selectedLoc) {
      setFeedback({ type: "err", text: "Selecione a área / região antes de enviar o arquivo." });
      return;
    }

    setUploading(true);
    setFeedback(null);
    try {
      const res = await uploadAndSaveRegionMap({
        file,
        localizacao: selectedLoc,
        poligonal: selectedPoly,
        gasUrl,
        supabase: getSupabaseClient(),
        isOnline,
      });

      const refreshed = await loadRegionMapsFromDb();
      setLocalMaps(refreshed);
      await onRefreshData();

      setFeedback({
        type: res.warningMessage ? "warn" : "ok",
        text: res.warningMessage
          ? `${res.entry.fileName} enviado ao Drive. ${res.warningMessage}`
          : `Mapa "${res.entry.fileName}" vinculado a ${res.entry.localizacao}${
              res.entry.poligonal === "*" ? " (Mapa Geral)" : ` · ${res.entry.poligonal}`
            }${
              res.convertedToPdf
                ? " (imagem convertida em PDF leve para abrir rápido no celular e PC)."
                : "."
            }`,
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Erro ao enviar o Mapa da Região.";
      setFeedback({ type: "err", text: msg });
    } finally {
      setUploading(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handleSaveDirectLink = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedLoc) {
      setFeedback({ type: "err", text: "Selecione a localização / região." });
      return;
    }
    if (!directLinkInput.trim()) {
      setFeedback({ type: "err", text: "Cole o link da imagem, PDF ou mapa no campo acima." });
      return;
    }

    setSavingLink(true);
    setFeedback(null);
    try {
      const res = await saveRegionMapLink({
        url: directLinkInput,
        localizacao: selectedLoc,
        poligonal: selectedPoly,
        supabase: getSupabaseClient(),
        isOnline,
      });
      const refreshed = await loadRegionMapsFromDb();
      setLocalMaps(refreshed);
      setDirectLinkInput("");
      await onRefreshData();

      setFeedback({
        type: res.warningMessage ? "warn" : "ok",
        text: res.warningMessage
          ? `Link salvo localmente. ${res.warningMessage}`
          : `Link do Mapa da Região salvo e sincronizado para ${res.entry.localizacao}${
              res.entry.poligonal === "*" ? " (Mapa Geral)" : ` · ${res.entry.poligonal}`
            }.`,
      });
    } catch (err) {
      setFeedback({
        type: "err",
        text: err instanceof Error ? err.message : "Não foi possível salvar o link do mapa.",
      });
    } finally {
      setSavingLink(false);
    }
  };

  const handleRemoveEntry = async (entry: RegionMapEntry) => {
    setRemovingKey(entry.key);
    setFeedback(null);
    try {
      const res = await removeRegionMapEntry({
        key: entry.key,
        supabase: getSupabaseClient(),
        isOnline,
      });
      const refreshed = await loadRegionMapsFromDb();
      setLocalMaps(refreshed);
      setConfirmRemoveKey(null);
      await onRefreshData();
      setFeedback({
        type: res.warningMessage ? "warn" : "ok",
        text: res.warningMessage || `Mapa de ${entry.localizacao} removido.`,
      });
    } catch (err) {
      setFeedback({
        type: "err",
        text: err instanceof Error ? err.message : "Erro ao remover mapa.",
      });
    } finally {
      setRemovingKey(null);
    }
  };

  return (
    <div className="space-y-5">
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900 flex items-center gap-2">
              <MapIcon className="w-5 h-5 text-[#176b4d]" />
              <span>Mapa da Região (Upload de Imagem ou PDF · Administrador PC)</span>
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Envie a imagem (PNG, JPG, WEBP) ou PDF do mapa de cada região/poligonal. O arquivo é enviado ao Google Drive, sincronizado com todos os aparelhos via Supabase e fica acessível pelo botão <strong>MAPA DA REGIÃO</strong> no Checklist.
            </p>
          </div>
          <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-50 border border-emerald-200 text-xs font-bold text-[#176b4d] shrink-0">
            <MapIcon className="w-3.5 h-3.5" />
            <span className="font-mono-tabular">{Object.keys(localMaps).length} mapa(s) ativo(s)</span>
          </span>
        </div>

        {/* Seleção de Área e Poligonal */}
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div>
            <label
              htmlFor="region-map-area-select"
              className="block text-xs font-bold text-slate-700 mb-1"
            >
              Área / Localização
            </label>
            <select
              id="region-map-area-select"
              value={selectedLoc}
              onChange={(e) => {
                setSelectedLoc(e.target.value);
                setSelectedPoly("*");
              }}
              className="w-full min-h-[42px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
            >
              {allLocalizacoes.length === 0 ? (
                <option value="">Nenhuma região sincronizada</option>
              ) : (
                allLocalizacoes.map((loc) => (
                  <option key={loc} value={loc}>
                    {loc}
                  </option>
                ))
              )}
            </select>
          </div>

          <div>
            <label
              htmlFor="region-map-poly-select"
              className="block text-xs font-bold text-slate-700 mb-1"
            >
              Poligonal (Opcional — ou Mapa Geral da Região)
            </label>
            <select
              id="region-map-poly-select"
              value={selectedPoly}
              onChange={(e) => setSelectedPoly(e.target.value)}
              className="w-full min-h-[42px] rounded-xl border border-slate-200 bg-slate-50 px-3 text-sm text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
            >
              <option value="*">Mapa Geral da Região (todas as poligonais)</option>
              {availablePoligonais.map((poly) => (
                <option key={poly} value={poly}>
                  Poligonal: {poly}
                </option>
              ))}
            </select>
          </div>
        </div>

        {/* Status atual do destino selecionado */}
        {selectedLoc && (
          <div className="rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-slate-700">
              Destino:{" "}
              <strong>
                {selectedLoc}
                {selectedPoly === "*" ? " · Mapa Geral" : ` · ${selectedPoly}`}
              </strong>
              {currentSelectionMap ? (
                <span className="ml-2 inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-100 text-[#176b4d] font-bold text-[11px]">
                  Mapa já vinculado ({currentSelectionMap.fileName})
                </span>
              ) : (
                <span className="ml-2 text-amber-700 font-semibold">
                  Ainda sem mapa cadastrado
                </span>
              )}
            </div>
            {currentSelectionMap && (
              <a
                href={currentSelectionMap.url}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 font-bold text-[#176b4d] hover:underline"
              >
                <ExternalLink className="w-3.5 h-3.5" />
                <span>Abrir mapa atual</span>
              </a>
            )}
          </div>
        )}

        {/* Área de Upload de Imagem ou PDF */}
        <div className="rounded-2xl border-2 border-dashed border-emerald-300 bg-emerald-50/40 p-4 sm:p-5 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4">
          <div className="space-y-1">
            <div className="text-sm font-bold text-slate-900 flex items-center gap-2">
              <FileImage className="w-4 h-4 text-[#176b4d]" />
              <span>Enviar arquivo do mapa (Imagem ou PDF)</span>
            </div>
            <p className="text-xs text-slate-600">
              Aceita <strong>PNG, JPG, WEBP</strong> ou <strong>PDF</strong> (até 25 MB). Imagens são otimizadas automaticamente em PDF leve para zoom rápido e sem travar a memória do celular.
            </p>
          </div>

          <div className="shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              accept=".pdf,application/pdf,image/png,image/jpeg,image/webp,image/*"
              className="hidden"
              onChange={(e) => void handleFileSelected(e.target.files?.[0])}
            />
            <button
              type="button"
              disabled={uploading || !selectedLoc}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[44px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-bold inline-flex items-center gap-2 shadow-xs"
            >
              {uploading ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin" />
                  <span>Enviando ao Drive e sincronizando...</span>
                </>
              ) : (
                <>
                  <UploadCloud className="w-4 h-4" />
                  <span>Selecionar Imagem ou PDF</span>
                </>
              )}
            </button>
          </div>
        </div>

        {/* Alternativa: colar link direto */}
        <form onSubmit={(e) => void handleSaveDirectLink(e)} className="space-y-1.5">
          <label
            htmlFor="region-map-direct-url"
            className="block text-xs font-semibold text-slate-600"
          >
            Ou cole um link direto já hospedado (Google Drive, PDF ou Imagem):
          </label>
          <div className="flex flex-col sm:flex-row gap-2">
            <div className="relative flex-1">
              <Link2 className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                id="region-map-direct-url"
                type="url"
                value={directLinkInput}
                onChange={(e) => setDirectLinkInput(e.target.value)}
                placeholder="https://drive.google.com/file/d/.../view"
                className="w-full min-h-[42px] pl-9 pr-3 rounded-xl border border-slate-200 bg-slate-50 text-xs text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
              />
            </div>
            <button
              type="submit"
              disabled={savingLink || !selectedLoc || !directLinkInput.trim()}
              className="min-h-[42px] px-4 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 text-slate-800 text-xs font-bold shrink-0"
            >
              {savingLink ? "Salvando..." : "Salvar link"}
            </button>
          </div>
        </form>

        {feedback && (
          <div
            className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium flex items-start gap-2 ${
              feedback.type === "ok"
                ? "bg-emerald-50 border-emerald-200 text-emerald-900"
                : feedback.type === "warn"
                  ? "bg-amber-50 border-amber-200 text-amber-900"
                  : "bg-red-50 border-red-200 text-red-900"
            }`}
          >
            {feedback.type === "ok" ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
            ) : (
              <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
            )}
            <span>{feedback.text}</span>
          </div>
        )}
      </section>

      {/* Lista dos mapas cadastrados */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div>
            <h3 className="text-sm sm:text-base font-bold text-slate-900">
              Mapas da Região Cadastrados ({configuredEntries.length})
            </h3>
            <p className="text-xs text-slate-500">
              Qualquer usuário no PC ou celular abre o mapa correspondente ao clicar em <strong>MAPA DA REGIÃO</strong> ao lado de Em andamento / Finalizados.
            </p>
          </div>

          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchFilter}
              onChange={(e) => setSearchFilter(e.target.value)}
              placeholder="Filtrar área ou arquivo..."
              className="w-full min-h-[38px] pl-8 pr-3 rounded-xl border border-slate-200 bg-slate-50 text-xs text-slate-900 focus:bg-white focus:border-[#176b4d] focus:outline-none"
            />
          </div>
        </div>

        {configuredEntries.length === 0 ? (
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-5 text-center text-xs text-slate-500">
            Nenhum Mapa da Região vinculado ainda. Selecione uma localização acima e envie uma imagem ou PDF.
          </div>
        ) : (
          <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden">
            {configuredEntries.map((entry) => {
              const isConfirming = confirmRemoveKey === entry.key;
              return (
                <div
                  key={entry.key}
                  className="p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 hover:bg-slate-50"
                >
                  <div className="min-w-0 space-y-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-sm font-bold text-slate-900">
                        {entry.localizacao}
                      </span>
                      <span className="px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 text-[11px] font-semibold text-slate-700">
                        {entry.poligonal === "*" ? "Mapa Geral" : `Poligonal ${entry.poligonal}`}
                      </span>
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-[11px] font-bold text-[#176b4d]">
                        {entry.fileType === "image" ? (
                          <>
                            <FileImage className="w-3 h-3" />
                            <span>Imagem → PDF</span>
                          </>
                        ) : entry.fileType === "pdf" ? (
                          <>
                            <FileText className="w-3 h-3" />
                            <span>PDF</span>
                          </>
                        ) : (
                          <>
                            <Link2 className="w-3 h-3" />
                            <span>Link</span>
                          </>
                        )}
                      </span>
                    </div>
                    <div className="text-xs text-slate-500 truncate">
                      {entry.fileName} · Atualizado em{" "}
                      {new Date(entry.updatedAt).toLocaleString("pt-BR")}
                    </div>
                  </div>

                  <div className="flex items-center gap-2 shrink-0">
                    <a
                      href={entry.url}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="min-h-[36px] px-3 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-[#176b4d] text-xs font-bold inline-flex items-center gap-1.5"
                    >
                      <ExternalLink className="w-3.5 h-3.5" />
                      <span>Abrir</span>
                    </a>

                    <button
                      type="button"
                      onClick={() => {
                        setSelectedLoc(entry.localizacao);
                        setSelectedPoly(entry.poligonal || "*");
                      }}
                      className="min-h-[36px] px-3 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold"
                    >
                      Substituir
                    </button>

                    {isConfirming ? (
                      <div className="flex items-center gap-1">
                        <button
                          type="button"
                          disabled={removingKey === entry.key}
                          onClick={() => void handleRemoveEntry(entry)}
                          className="min-h-[36px] px-2.5 rounded-lg bg-red-600 hover:bg-red-700 text-white text-xs font-bold"
                        >
                          {removingKey === entry.key ? "..." : "Confirmar"}
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmRemoveKey(null)}
                          className="min-h-[36px] px-2.5 rounded-lg border border-slate-200 text-slate-600 text-xs font-semibold"
                        >
                          Cancelar
                        </button>
                      </div>
                    ) : (
                      <button
                        type="button"
                        aria-label={`Remover mapa de ${entry.localizacao}`}
                        onClick={() => setConfirmRemoveKey(entry.key)}
                        className="min-h-[36px] w-9 rounded-lg border border-slate-200 text-slate-500 hover:text-red-700 hover:border-red-200 hover:bg-red-50 flex items-center justify-center"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        )}

        {areasSemMapa.length > 0 && (
          <div className="pt-2 space-y-2">
            <div className="text-xs font-bold text-slate-600">
              Regiões ainda sem mapa ({areasSemMapa.length}):
            </div>
            <div className="flex flex-wrap gap-1.5">
              {areasSemMapa.map((loc) => (
                <button
                  key={loc}
                  type="button"
                  onClick={() => {
                    setSelectedLoc(loc);
                    setSelectedPoly("*");
                  }}
                  className="px-2.5 py-1 rounded-lg border border-slate-200 bg-slate-50 hover:bg-emerald-50 hover:border-emerald-300 text-xs text-slate-700 font-medium transition-colors"
                >
                  + {loc}
                </button>
              ))}
            </div>
          </div>
        )}
      </section>
    </div>
  );
};
