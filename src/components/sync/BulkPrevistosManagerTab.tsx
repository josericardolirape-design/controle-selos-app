import React, { useMemo, useState } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  Edit3,
  Eraser,
  Plus,
  Save,
  Search,
  Trash2,
} from "lucide-react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import { normalizeArea, normalizeText } from "../../services/checklistClient";
import {
  type BulkPrevistoPatchItem,
  deletePoligonalOrAreaDirect,
  saveBulkPrevistos,
  updateAreaOrPoligonalDirect,
} from "../../services/bulkPrevistosSync";
import type { AreaItem, PoligonalItem, SeloItem } from "../../types/checklist";

interface BulkPrevistosManagerTabProps {
  areas: AreaItem[];
  poligonaisDetalhadas?: PoligonalItem[];
  poligonaisPorArea: Record<string, string[]>;
  selosReferencia: SeloItem[];
  isOnline: boolean;
  onCreateCadastro: (payload: {
    localizacao: string;
    poligonal: string;
    construtora: string;
    qtd_selos_previstos?: number | null;
  }) => Promise<void>;
  onRefreshData: () => Promise<void>;
}

interface ManagerRow {
  rowKey: string;
  areaId: string;
  poligonalId: string;
  localizacao: string;
  construtora: string;
  poligonal: string;
  currentPrevistos: number | null;
  selosRegistrados: number;
  selosFinalizados: number;
  isVirtual: boolean;
}

export const BulkPrevistosManagerTab: React.FC<BulkPrevistosManagerTabProps> = ({
  areas,
  poligonaisDetalhadas = [],
  poligonaisPorArea,
  selosReferencia,
  isOnline,
  onCreateCadastro,
  onRefreshData,
}) => {
  const supabase = useMemo(() => getSupabaseClient(), []);

  const [searchText, setSearchText] = useState("");
  const [construtoraFilter, setConstrutoraFilter] = useState("");
  const [onlyMissingFilter, setOnlyMissingFilter] = useState(false);

  // Rascunho de edição em bloco por rowKey -> texto do input numérico
  const [draftValues, setDraftValues] = useState<Record<string, string>>({});

  const [savingBulk, setSavingBulk] = useState(false);
  const [feedback, setFeedback] = useState<{
    type: "success" | "warning" | "error";
    text: string;
  } | null>(null);

  // Modal/linha de edição completa (Alterar nome/construtora/poligonal/previsto)
  const [editingRow, setEditingRow] = useState<ManagerRow | null>(null);
  const [editLoc, setEditLoc] = useState("");
  const [editComp, setEditComp] = useState("");
  const [editPoly, setEditPoly] = useState("");
  const [editPrev, setEditPrev] = useState("");
  const [savingEdit, setSavingEdit] = useState(false);

  // Confirmação de exclusão inline
  const [confirmDeleteRow, setConfirmDeleteRow] = useState<ManagerRow | null>(null);
  const [deleting, setDeleting] = useState(false);

  // Inclusão rápida de nova poligonal/previsão para área cadastrada
  const [showAddForm, setShowAddForm] = useState(false);
  const [addAreaId, setAddAreaId] = useState("");
  const [addPolyName, setAddPolyName] = useState("");
  const [addPrevistos, setAddPrevistos] = useState("");
  const [addingPoly, setAddingPoly] = useState(false);

  const rows: ManagerRow[] = useMemo(() => {
    const areaById = new Map<string, AreaItem>();
    const areaByNorm = new Map<string, AreaItem>();
    for (const a of areas) {
      areaById.set(a.id, a);
      areaByNorm.set(normalizeArea(a.nome), a);
    }

    // Contagem de selos ativos por área + poligonal
    const sealCounts = new Map<string, { total: number; fin: number }>();
    for (const s of selosReferencia) {
      if (s.deleted_at) continue;
      const k = `${normalizeArea(s.localizacao)}::${normalizeText(s.poligonal)}`;
      const cur = sealCounts.get(k) || { total: 0, fin: 0 };
      cur.total += 1;
      if (s.status === "finalizado") cur.fin += 1;
      sealCounts.set(k, cur);
    }

    const result: ManagerRow[] = [];
    const seenAreaPoly = new Set<string>();

    // 1. Todas as poligonais detalhadas já existentes no banco
    for (const p of poligonaisDetalhadas) {
      const area = areaById.get(p.area_id) || areaByNorm.get(normalizeArea(p.localizacao));
      const locName = area?.nome || p.localizacao;
      const compName = area?.construtora || "Sem construtora";
      const key = `${normalizeArea(locName)}::${normalizeText(p.poligonal)}`;
      if (seenAreaPoly.has(key)) continue;
      seenAreaPoly.add(key);

      const counts = sealCounts.get(key) || { total: 0, fin: 0 };
      result.push({
        rowKey: `poly:${p.id}`,
        areaId: area?.id || p.area_id,
        poligonalId: p.id,
        localizacao: locName,
        construtora: compName,
        poligonal: p.poligonal,
        currentPrevistos:
          p.qtd_selos_previstos !== null &&
          p.qtd_selos_previstos !== undefined &&
          Number.isFinite(Number(p.qtd_selos_previstos))
            ? Number(p.qtd_selos_previstos)
            : null,
        selosRegistrados: counts.total,
        selosFinalizados: counts.fin,
        isVirtual: false,
      });
    }

    // 2. Fallback para áreas ou poligonais presentes em poligonaisPorArea ou apenas em areas
    for (const a of areas) {
      const aNorm = normalizeArea(a.nome);
      const polyList = poligonaisPorArea[aNorm] || [];
      let hasAnyForArea = result.some((r) => normalizeArea(r.localizacao) === aNorm);

      for (const polyName of polyList) {
        const key = `${aNorm}::${normalizeText(polyName)}`;
        if (seenAreaPoly.has(key)) continue;
        seenAreaPoly.add(key);
        hasAnyForArea = true;
        const counts = sealCounts.get(key) || { total: 0, fin: 0 };
        result.push({
          rowKey: `virtual:${a.id}:${normalizeText(polyName)}`,
          areaId: a.id,
          poligonalId: `virtual-${a.id}-${normalizeText(polyName)}`,
          localizacao: a.nome,
          construtora: a.construtora || "Sem construtora",
          poligonal: polyName,
          currentPrevistos: null,
          selosRegistrados: counts.total,
          selosFinalizados: counts.fin,
          isVirtual: true,
        });
      }

      if (!hasAnyForArea) {
        const defaultPoly = "Poligonal 1";
        const key = `${aNorm}::${normalizeText(defaultPoly)}`;
        const counts = sealCounts.get(key) || { total: 0, fin: 0 };
        result.push({
          rowKey: `virtual:${a.id}:default`,
          areaId: a.id,
          poligonalId: `virtual-${a.id}-default`,
          localizacao: a.nome,
          construtora: a.construtora || "Sem construtora",
          poligonal: defaultPoly,
          currentPrevistos: null,
          selosRegistrados: counts.total,
          selosFinalizados: counts.fin,
          isVirtual: true,
        });
      }
    }

    return result.sort(
      (a, b) =>
        a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" }) ||
        a.poligonal.localeCompare(b.poligonal, "pt-BR", { numeric: true, sensitivity: "base" }),
    );
  }, [areas, poligonaisDetalhadas, poligonaisPorArea, selosReferencia]);

  const construtoraOptions = useMemo(() => {
    return Array.from(new Set(rows.map((r) => r.construtora).filter(Boolean))).sort((a, b) =>
      a.localeCompare(b, "pt-BR", { sensitivity: "base" }),
    );
  }, [rows]);

  const filteredRows = useMemo(() => {
    const q = normalizeArea(searchText);
    return rows.filter((r) => {
      if (construtoraFilter && r.construtora !== construtoraFilter) return false;
      if (onlyMissingFilter && r.currentPrevistos !== null && r.currentPrevistos > 0) return false;
      if (!q) return true;
      return normalizeArea(`${r.localizacao} ${r.poligonal} ${r.construtora}`).includes(q);
    });
  }, [construtoraFilter, onlyMissingFilter, rows, searchText]);

  const dirtyPatches: BulkPrevistoPatchItem[] = useMemo(() => {
    const patches: BulkPrevistoPatchItem[] = [];
    for (const r of rows) {
      if (!(r.rowKey in draftValues)) continue;
      const raw = draftValues[r.rowKey].trim();
      const parsed = raw === "" ? null : Math.max(0, Math.round(Number(raw)));
      if (raw !== "" && !Number.isFinite(Number(raw))) continue;
      if (parsed === r.currentPrevistos) continue;
      patches.push({
        poligonalId: r.poligonalId,
        areaId: r.areaId,
        localizacao: r.localizacao,
        poligonal: r.poligonal,
        qtd_selos_previstos: parsed,
      });
    }
    return patches;
  }, [draftValues, rows]);

  const totalPrevistoSoma = useMemo(() => {
    return rows.reduce((sum, r) => sum + (r.currentPrevistos ?? 0), 0);
  }, [rows]);

  const comPrevisaoCount = useMemo(
    () => rows.filter((r) => r.currentPrevistos !== null && r.currentPrevistos > 0).length,
    [rows],
  );

  const handleSaveBulk = async () => {
    if (!supabase) {
      setFeedback({ type: "error", text: "Supabase não está configurado neste ambiente." });
      return;
    }
    if (!isOnline) {
      setFeedback({ type: "error", text: "Conecte-se à internet para salvar em bloco no Supabase." });
      return;
    }
    if (dirtyPatches.length === 0) return;

    setSavingBulk(true);
    setFeedback(null);
    try {
      const res = await saveBulkPrevistos({ supabase, items: dirtyPatches });
      await onRefreshData();

      if (res.missingColumnWarning) {
        setFeedback({
          type: "error",
          text: "A coluna qtd_selos_previstos ainda não existe na tabela poligonais do Supabase. Execute o supabase/schema.sql atualizado no SQL Editor do Supabase.",
        });
      } else if (res.failedCount > 0) {
        setFeedback({
          type: "warning",
          text: `${res.savedCount} área(s)/poligonal(is) salvas, mas ${res.failedCount} falharam (${res.errorMessage || "erro"}).`,
        });
      } else {
        setDraftValues({});
        setFeedback({
          type: "success",
          text: `${res.savedCount} quantidade(s) prevista(s) atualizada(s) em bloco com sucesso! O Resumo e as previsões já foram recalculados.`,
        });
      }
    } catch (err) {
      setFeedback({
        type: "error",
        text: err instanceof Error ? err.message : "Erro ao salvar quantidades previstas em bloco.",
      });
    } finally {
      setSavingBulk(false);
    }
  };

  const openEditModal = (row: ManagerRow) => {
    setEditingRow(row);
    setEditLoc(row.localizacao);
    setEditComp(row.construtora);
    setEditPoly(row.poligonal);
    setEditPrev(row.currentPrevistos !== null ? String(row.currentPrevistos) : "");
    setFeedback(null);
  };

  const handleSaveSingleEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingRow || !supabase) return;
    if (!isOnline) {
      setFeedback({ type: "error", text: "Conecte-se à internet para alterar o cadastro no Supabase." });
      return;
    }
    setSavingEdit(true);
    setFeedback(null);
    try {
      const trimmedPrev = editPrev.trim();
      const parsedPrev =
        trimmedPrev === "" ? null : Math.max(0, Math.round(Number(trimmedPrev)));
      await updateAreaOrPoligonalDirect({
        supabase,
        areaId: editingRow.areaId,
        poligonalId: editingRow.poligonalId,
        localizacaoOriginal: editingRow.localizacao,
        poligonalOriginal: editingRow.poligonal,
        localizacao: editLoc,
        poligonal: editPoly,
        construtora: editComp,
        qtd_selos_previstos: parsedPrev,
      });
      setDraftValues((prev) => {
        const next = { ...prev };
        delete next[editingRow.rowKey];
        return next;
      });
      setEditingRow(null);
      await onRefreshData();
      setFeedback({
        type: "success",
        text: `Cadastro de "${editLoc.trim()} · ${editPoly.trim()}" atualizado com sucesso.`,
      });
    } catch (err) {
      setFeedback({
        type: "error",
        text: err instanceof Error ? err.message : "Erro ao alterar cadastro.",
      });
    } finally {
      setSavingEdit(false);
    }
  };

  const handleClearPrevisto = async (row: ManagerRow) => {
    if (!supabase || !isOnline) {
      setFeedback({ type: "error", text: "Conecte-se à internet para remover a quantidade prevista." });
      return;
    }
    setDeleting(true);
    setFeedback(null);
    try {
      const res = await saveBulkPrevistos({
        supabase,
        items: [
          {
            poligonalId: row.poligonalId,
            areaId: row.areaId,
            localizacao: row.localizacao,
            poligonal: row.poligonal,
            qtd_selos_previstos: null,
          },
        ],
      });
      setDraftValues((prev) => {
        const next = { ...prev };
        delete next[row.rowKey];
        return next;
      });
      setConfirmDeleteRow(null);
      await onRefreshData();
      if (res.failedCount > 0) {
        setFeedback({ type: "error", text: res.errorMessage || "Não foi possível zerar a previsão." });
      } else {
        setFeedback({
          type: "success",
          text: `Previsão de "${row.localizacao} · ${row.poligonal}" removida.`,
        });
      }
    } finally {
      setDeleting(false);
    }
  };

  const handleDeletePoligonal = async (row: ManagerRow, deleteAreaIfLast: boolean) => {
    if (!supabase || !isOnline) {
      setFeedback({ type: "error", text: "Conecte-se à internet para excluir no Supabase." });
      return;
    }
    setDeleting(true);
    setFeedback(null);
    try {
      const res = await deletePoligonalOrAreaDirect({
        supabase,
        areaId: row.areaId,
        poligonalId: row.poligonalId,
        deleteEntireAreaIfLast: deleteAreaIfLast,
      });
      setConfirmDeleteRow(null);
      await onRefreshData();
      setFeedback({
        type: "success",
        text: res.deletedArea
          ? `Área "${row.localizacao}" e sua última poligonal "${row.poligonal}" foram excluídas.`
          : `Poligonal "${row.poligonal}" de "${row.localizacao}" excluída com sucesso.`,
      });
    } catch (err) {
      setFeedback({
        type: "error",
        text: err instanceof Error ? err.message : "Erro ao excluir poligonal/área.",
      });
    } finally {
      setDeleting(false);
    }
  };

  const handleAddPoligonalToArea = async (e: React.FormEvent) => {
    e.preventDefault();
    const area = areas.find((a) => a.id === addAreaId);
    if (!area || !addPolyName.trim()) return;
    setAddingPoly(true);
    setFeedback(null);
    try {
      const trimmedPrev = addPrevistos.trim();
      const parsedPrev =
        trimmedPrev === "" ? null : Math.max(0, Math.round(Number(trimmedPrev)));
      await onCreateCadastro({
        localizacao: area.nome,
        poligonal: addPolyName.trim(),
        construtora: area.construtora,
        qtd_selos_previstos: parsedPrev,
      });
      setAddPolyName("");
      setAddPrevistos("");
      setShowAddForm(false);
      await onRefreshData();
      setFeedback({
        type: "success",
        text: `Poligonal "${addPolyName.trim()}" adicionada em "${area.nome}".`,
      });
    } catch (err) {
      setFeedback({
        type: "error",
        text: err instanceof Error ? err.message : "Erro ao adicionar poligonal.",
      });
    } finally {
      setAddingPoly(false);
    }
  };

  return (
    <div className="space-y-4">
      {/* Cabeçalho e KPIs */}
      <section className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-slate-900">
              Quantidades Previstas de Selos em Bloco (PC · Administrador)
            </h2>
            <p className="text-xs text-slate-600 mt-1">
              Preencha ou altere em bloco a quantidade prevista de selos de todas as áreas já
              cadastradas, ou edite/exclua poligonais. Esses valores alimentam o progresso e as
              previsões de entrega no Resumo.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                setShowAddForm((v) => !v);
                if (!addAreaId && areas.length > 0) setAddAreaId(areas[0].id);
              }}
              className="min-h-[40px] px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-xs font-bold text-slate-800 flex items-center gap-1.5"
            >
              <Plus className="w-4 h-4 text-[#176b4d]" />
              <span>Nova poligonal em área existente</span>
            </button>
            <button
              type="button"
              disabled={dirtyPatches.length === 0 || savingBulk || !isOnline || !supabase}
              onClick={() => void handleSaveBulk()}
              className="min-h-[40px] px-4 py-2 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs sm:text-sm font-bold flex items-center gap-2 shadow-sm"
            >
              <Save className="w-4 h-4" />
              <span>
                {savingBulk
                  ? "Salvando..."
                  : dirtyPatches.length > 0
                    ? `Salvar ${dirtyPatches.length} alteração(ões) em bloco`
                    : "Salvar em bloco"}
              </span>
            </button>
          </div>
        </div>

        <div className="grid grid-cols-3 gap-3">
          <div className="rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5">
            <span className="text-[11px] font-semibold text-slate-500 block">
              Áreas / Poligonais listadas
            </span>
            <span className="text-lg font-extrabold text-slate-900 font-mono-tabular">
              {rows.length}
            </span>
          </div>
          <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5">
            <span className="text-[11px] font-semibold text-emerald-800 block">
              Com previsão preenchida
            </span>
            <span className="text-lg font-extrabold text-emerald-950 font-mono-tabular">
              {comPrevisaoCount} de {rows.length}
            </span>
          </div>
          <div className="rounded-xl border border-blue-200 bg-blue-50/70 px-3.5 py-2.5">
            <span className="text-[11px] font-semibold text-blue-800 block">
              Total de selos previstos
            </span>
            <span className="text-lg font-extrabold text-blue-950 font-mono-tabular">
              {totalPrevistoSoma.toLocaleString("pt-BR")}
            </span>
          </div>
        </div>

        {feedback && (
          <div
            className={`rounded-xl border px-3.5 py-2.5 text-xs font-medium flex items-start gap-2 ${
              feedback.type === "success"
                ? "bg-emerald-50 border-emerald-200 text-emerald-900"
                : feedback.type === "warning"
                  ? "bg-amber-50 border-amber-200 text-amber-950"
                  : "bg-red-50 border-red-200 text-red-900"
            }`}
          >
            {feedback.type === "success" ? (
              <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-emerald-700" />
            ) : (
              <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
            )}
            <span>{feedback.text}</span>
          </div>
        )}

        {/* Formulário opcional de nova poligonal para área existente */}
        {showAddForm && (
          <form
            onSubmit={(e) => void handleAddPoligonalToArea(e)}
            className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-3.5 grid grid-cols-1 sm:grid-cols-4 gap-3 items-end"
          >
            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Área cadastrada
              </label>
              <select
                value={addAreaId}
                onChange={(e) => setAddAreaId(e.target.value)}
                required
                className="w-full min-h-[38px] px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-900"
              >
                {areas.map((a) => (
                  <option key={a.id} value={a.id}>
                    {a.nome} ({a.construtora})
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Poligonal
              </label>
              <input
                type="text"
                value={addPolyName}
                onChange={(e) => setAddPolyName(e.target.value)}
                placeholder="Ex.: Poligonal 2"
                required
                className="w-full min-h-[38px] px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-900"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Qtd. prevista de selos
              </label>
              <input
                type="number"
                min={0}
                step={1}
                value={addPrevistos}
                onChange={(e) => setAddPrevistos(e.target.value)}
                placeholder="Ex.: 45"
                className="w-full min-h-[38px] px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-900 font-mono-tabular"
              />
            </div>
            <div className="flex gap-2">
              <button
                type="submit"
                disabled={addingPoly}
                className="min-h-[38px] px-3.5 rounded-lg bg-[#176b4d] hover:bg-[#13583f] text-white text-xs font-bold"
              >
                {addingPoly ? "Incluindo..." : "Incluir"}
              </button>
              <button
                type="button"
                onClick={() => setShowAddForm(false)}
                className="min-h-[38px] px-3 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-semibold"
              >
                Cancelar
              </button>
            </div>
          </form>
        )}

        {/* Filtros */}
        <div className="flex flex-wrap items-center justify-between gap-2 pt-1 border-t border-slate-100">
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchText}
                onChange={(e) => setSearchText(e.target.value)}
                placeholder="Filtrar área, poligonal ou construtora..."
                className="min-h-[38px] pl-8 pr-3 py-1.5 rounded-xl border border-slate-300 text-xs text-slate-900 focus:border-[#176b4d] focus:outline-none w-64"
              />
            </div>
            <select
              value={construtoraFilter}
              onChange={(e) => setConstrutoraFilter(e.target.value)}
              className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-800"
            >
              <option value="">Todas as construtoras</option>
              {construtoraOptions.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
            <label className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 px-2.5 py-1.5 rounded-xl border border-slate-200 bg-slate-50 cursor-pointer">
              <input
                type="checkbox"
                checked={onlyMissingFilter}
                onChange={(e) => setOnlyMissingFilter(e.target.checked)}
                className="rounded border-slate-300 text-[#176b4d] focus:ring-[#176b4d]"
              />
              <span>Somente sem quantidade prevista</span>
            </label>
          </div>
          {dirtyPatches.length > 0 && (
            <button
              type="button"
              onClick={() => setDraftValues({})}
              className="text-xs font-semibold text-slate-600 hover:text-slate-900 underline"
            >
              Descartar alterações não salvas ({dirtyPatches.length})
            </button>
          )}
        </div>
      </section>

      {/* Tabela em bloco */}
      <section className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                <th className="px-4 py-2.5">Área / Localização</th>
                <th className="px-3 py-2.5">Construtora</th>
                <th className="px-3 py-2.5">Poligonal</th>
                <th className="px-3 py-2.5 text-right">Selos no app</th>
                <th className="px-3 py-2.5 w-44">Qtd. Prevista</th>
                <th className="px-4 py-2.5 text-right">Ações</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={6} className="px-4 py-8 text-center text-slate-500">
                    Nenhuma área/poligonal encontrada com os filtros atuais.
                  </td>
                </tr>
              ) : (
                filteredRows.map((row) => {
                  const initialStr =
                    row.currentPrevistos !== null ? String(row.currentPrevistos) : "";
                  const currentInput =
                    row.rowKey in draftValues ? draftValues[row.rowKey] : initialStr;
                  const isDirty =
                    row.rowKey in draftValues &&
                    (currentInput.trim() === ""
                      ? null
                      : Math.max(0, Math.round(Number(currentInput)))) !== row.currentPrevistos;

                  const isConfirmingDel = confirmDeleteRow?.rowKey === row.rowKey;

                  return (
                    <React.Fragment key={row.rowKey}>
                      <tr className={isDirty ? "bg-amber-50/50" : "hover:bg-slate-50/70"}>
                        <td className="px-4 py-2.5 font-semibold text-slate-900">
                          {row.localizacao}
                        </td>
                        <td className="px-3 py-2.5 text-slate-700">{row.construtora}</td>
                        <td className="px-3 py-2.5 font-medium text-slate-800">
                          {row.poligonal}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-tabular text-slate-700">
                          <span className="font-bold text-slate-900">{row.selosFinalizados}</span>{" "}
                          fin. / {row.selosRegistrados} reg.
                        </td>
                        <td className="px-3 py-2.5">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={currentInput}
                            onChange={(e) =>
                              setDraftValues((prev) => ({
                                ...prev,
                                [row.rowKey]: e.target.value,
                              }))
                            }
                            placeholder="Não definido"
                            aria-label={`Quantidade prevista ${row.localizacao} ${row.poligonal}`}
                            className={`w-full min-h-[36px] px-2.5 py-1 rounded-lg border text-xs font-mono-tabular font-bold focus:outline-none ${
                              isDirty
                                ? "border-amber-400 bg-white text-amber-950 focus:border-amber-600"
                                : "border-slate-300 bg-white text-slate-900 focus:border-[#176b4d]"
                            }`}
                          />
                        </td>
                        <td className="px-4 py-2.5 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => openEditModal(row)}
                              title="Alterar localização, construtora, poligonal ou previsão"
                              className="px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 font-semibold inline-flex items-center gap-1"
                            >
                              <Edit3 className="w-3.5 h-3.5 text-blue-700" />
                              <span>Alterar</span>
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                setConfirmDeleteRow(isConfirmingDel ? null : row)
                              }
                              title="Zerar quantidade prevista ou excluir poligonal"
                              className="px-2.5 py-1.5 rounded-lg border border-red-200 bg-red-50/70 hover:bg-red-100 text-red-700 font-semibold inline-flex items-center gap-1"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              <span>Excluir</span>
                            </button>
                          </div>
                        </td>
                      </tr>
                      {isConfirmingDel && (
                        <tr className="bg-red-50/80">
                          <td colSpan={6} className="px-4 py-2.5">
                            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-red-950">
                              <span>
                                O que deseja fazer com{" "}
                                <strong>
                                  {row.localizacao} · {row.poligonal}
                                </strong>
                                ?
                              </span>
                              <div className="flex flex-wrap items-center gap-2">
                                {row.currentPrevistos !== null && (
                                  <button
                                    type="button"
                                    disabled={deleting}
                                    onClick={() => void handleClearPrevisto(row)}
                                    className="px-3 py-1.5 rounded-lg bg-amber-700 hover:bg-amber-800 text-white font-bold inline-flex items-center gap-1"
                                  >
                                    <Eraser className="w-3.5 h-3.5" />
                                    <span>Zerar apenas qtd. prevista</span>
                                  </button>
                                )}
                                <button
                                  type="button"
                                  disabled={deleting}
                                  onClick={() => void handleDeletePoligonal(row, false)}
                                  className="px-3 py-1.5 rounded-lg bg-red-700 hover:bg-red-800 text-white font-bold"
                                >
                                  Excluir poligonal
                                </button>
                                {row.selosRegistrados === 0 && (
                                  <button
                                    type="button"
                                    disabled={deleting}
                                    onClick={() => void handleDeletePoligonal(row, true)}
                                    className="px-3 py-1.5 rounded-lg border border-red-400 bg-white hover:bg-red-100 text-red-800 font-bold"
                                  >
                                    Excluir poligonal (e área se vazia)
                                  </button>
                                )}
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteRow(null)}
                                  className="px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 font-semibold"
                                >
                                  Cancelar
                                </button>
                              </div>
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>

      {/* Modal de alteração completa de Área / Poligonal */}
      {editingRow && (
        <div
          role="dialog"
          aria-modal="true"
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4"
        >
          <form
            onSubmit={(e) => void handleSaveSingleEdit(e)}
            className="bg-white rounded-2xl border border-slate-200 max-w-md w-full p-5 space-y-4 shadow-xl"
          >
            <div className="space-y-1">
              <h3 className="text-base font-bold text-slate-900">
                Alterar Área / Poligonal
              </h3>
              <p className="text-xs text-slate-500">
                Atualiza o nome oficial da área, construtora, poligonal e quantidade prevista no
                Supabase e no aplicativo.
              </p>
            </div>

            <div className="space-y-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Nome da área / localização
                </label>
                <input
                  type="text"
                  required
                  value={editLoc}
                  onChange={(e) => setEditLoc(e.target.value)}
                  className="w-full min-h-[40px] px-3 rounded-xl border border-slate-300 text-sm text-slate-900 focus:border-[#176b4d] focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Construtora
                </label>
                <input
                  type="text"
                  required
                  value={editComp}
                  onChange={(e) => setEditComp(e.target.value)}
                  className="w-full min-h-[40px] px-3 rounded-xl border border-slate-300 text-sm text-slate-900 focus:border-[#176b4d] focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Poligonal
                  </label>
                  <input
                    type="text"
                    required
                    value={editPoly}
                    onChange={(e) => setEditPoly(e.target.value)}
                    className="w-full min-h-[40px] px-3 rounded-xl border border-slate-300 text-sm text-slate-900 focus:border-[#176b4d] focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Qtd. prevista de selos
                  </label>
                  <input
                    type="number"
                    min={0}
                    step={1}
                    value={editPrev}
                    onChange={(e) => setEditPrev(e.target.value)}
                    placeholder="Vazio = sem previsão"
                    className="w-full min-h-[40px] px-3 rounded-xl border border-slate-300 text-sm font-mono-tabular text-slate-900 focus:border-[#176b4d] focus:outline-none"
                  />
                </div>
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setEditingRow(null)}
                disabled={savingEdit}
                className="min-h-[40px] px-4 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-700"
              >
                Cancelar
              </button>
              <button
                type="submit"
                disabled={savingEdit || !isOnline || !supabase}
                className="min-h-[40px] px-4 rounded-xl bg-[#176b4d] hover:bg-[#13583f] disabled:opacity-50 text-white text-xs font-bold"
              >
                {savingEdit ? "Salvando..." : "Salvar alterações"}
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
