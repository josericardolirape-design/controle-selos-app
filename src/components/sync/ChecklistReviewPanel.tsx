import { useState } from "react";
import { getSupabaseClient } from "../../lib/supabaseClient";
import { formatCurrencyBRL } from "../../services/checklistClient";
import { loadChecklistReview, type ChecklistReviewResult } from "../../services/checklistReview";

export function ChecklistReviewPanel({ online }: { online: boolean }) {
  const [result, setResult] = useState<ChecklistReviewResult | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [local, setLocal] = useState("");
  const [onlyIssues, setOnlyIssues] = useState(true);

  async function analyze() {
    setLoading(true);
    setError("");
    setResult(null);
    try {
      setResult(await loadChecklistReview(online ? getSupabaseClient() : null));
    } catch (err) {
      setError(err instanceof Error ? err.message : "Não foi possível concluir a análise.");
    } finally {
      setLoading(false);
    }
  }

  const rows =
    result?.rows.filter(
      (r) => (!local || r.localizacao === local) && (!onlyIssues || r.problemas.length > 0),
    ) || [];
  const money = (value: number | null) =>
    value === null ? "Indisponível" : formatCurrencyBRL(value);

  return (
    <section
      aria-label="Revisão de andamentos e valores"
      className="bg-white rounded-2xl border border-amber-300 p-4 space-y-3"
    >
      <h2 className="font-bold text-slate-900">Revisão de andamentos e valores</h2>
      <p className="text-xs text-slate-600">
        Alto da Bica aparece primeiro. A análise inclui todos os locais e apenas consulta dados.
        Nenhum selo é apagado ou alterado. Em caso de divergência, o valor da planilha é a
        referência proposta para sua conferência.
      </p>
      <button
        type="button"
        disabled={loading}
        onClick={() => void analyze()}
        className="rounded-xl bg-amber-800 text-white px-4 py-2 text-xs font-bold disabled:opacity-50"
      >
        {loading ? "Consultando registros..." : "Analisar andamentos e valores (sem alterar)"}
      </button>
      {error && (
        <p role="alert" className="text-xs text-red-800">
          {error}
        </p>
      )}
      {result && (
        <>
          <p className="text-xs text-slate-600">
            Fonte:{" "}
            {result.source === "supabase"
              ? "Supabase (consulta atual)"
              : "Cópia deste aparelho — pode estar desatualizada"}
            . {result.totalSelos} selos e {result.totalServicos} serviços consultados. Um andamento
            listado não significa que esteja errado: exige histórico ou planilha para confirmação.
          </p>
          <label className="block text-xs">
            Local da revisão
            <select
              aria-label="Local da revisão"
              value={local}
              onChange={(e) => setLocal(e.target.value)}
              className="block border rounded-lg p-2 mt-1"
            >
              <option value="">Todos os locais</option>
              {[...new Set(result.rows.map((r) => r.localizacao))].map((name) => (
                <option key={name} value={name}>
                  {name}
                </option>
              ))}
            </select>
          </label>
          <label className="flex gap-2 text-xs">
            <input
              type="checkbox"
              checked={onlyIssues}
              onChange={(e) => setOnlyIssues(e.target.checked)}
            />
            Somente registros para conferência
          </label>
          <p className="text-xs font-semibold">
            {rows.length} selo(s) na lista. Nenhuma mudança aplicada.
          </p>
          <div className="max-h-[640px] overflow-auto space-y-2">
            {rows.map((r) => (
              <article key={r.key} className="border rounded-xl p-3 text-xs space-y-1">
                <h3 className="font-bold">
                  {r.localizacao} · Pol. {r.poligonal} · Selo {r.numeroSelo}
                </h3>
                {r.selos.map((s) => (
                  <p key={s.id}>
                    {s.id} · {s.status === "finalizado" ? "Finalizado — preservar" : "Em andamento"} ·
                    Início: {s.data_inicio || "não informado"} · Finalização:{" "}
                    {s.data_fim || "não informada"} · Criado: {s.created_at || "não informado"}
                  </p>
                ))}
                <p>
                  Checklist: {money(r.checklistValor)} · Serviços (calculado):{" "}
                  {money(r.servicosValor)} · Planilha (valor registrado): {money(r.planilhaValor)}
                </p>
                {r.problemas.map((p) => (
                  <p key={p} className="text-amber-900">
                    {p}
                  </p>
                ))}
                <p className="text-slate-600">Proposta: {r.proposta}</p>
              </article>
            ))}
          </div>
          {!rows.length && (
            <p className="text-xs">
              Nenhum registro neste filtro. Isso não comprova a restauração de dados antigos.
            </p>
          )}
        </>
      )}
    </section>
  );
}
