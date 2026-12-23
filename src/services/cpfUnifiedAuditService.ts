import type { SupabaseClient } from "@supabase/supabase-js";
import { db, toMoradorCpfRecord } from "../db/dexieDb";
import type { MoradorCpfItem } from "../types/checklist";
import type { CpfUnifiedAuditPlan } from "../utils/cpfUnifiedAuditRepair";
import { cleanupStaleMoradoresCpfDuplicates } from "./moradoresCpfSync";

export interface CpfUnifiedAuditApplyResult {
  updatedMoradores: MoradorCpfItem[];
  deletedMoradorIds: string[];
  relinkedServicosMap: Map<string, string>;
  clearedSeloPdfIds: string[];
  remoteSynced: boolean;
  warnings: string[];
}

/**
 * Aplica de forma segura e incremental o plano da Auditoria Única de CPF:
 * - Atualiza `moradores_cpf` (limpa PDFs divergentes, transfere PDF ao CPF correto e religa `selo_id`)
 * - Remove duplicados de `moradores_cpf` preservando PDFs válidos
 * - Religação de `servicos_selos.selo_id` pelo CPF único
 * - Limpa `selos.laudo_pdf_url` que apontavam para PDF de outro CPF
 *
 * Nunca exclui serviços nem adições/supressões manuais.
 */
export async function applyCpfUnifiedAuditPlan(params: {
  supabase: SupabaseClient | null;
  plan: CpfUnifiedAuditPlan;
}): Promise<CpfUnifiedAuditApplyResult> {
  const { supabase, plan } = params;
  const warnings: string[] = [];
  const updatedMoradoresMap = new Map<string, MoradorCpfItem>();
  const deletedMoradorIds: string[] = [];
  const relinkedServicosMap = new Map<string, string>();
  const clearedSeloPdfIds: string[] = [];
  let remoteSynced = Boolean(supabase);

  // 1) Atualiza registros de moradores_cpf (limpeza de PDF divergente, transferência e selo_id)
  if (plan.moradoresToUpdate.length > 0) {
    const nowIso = new Date().toISOString();
    const stamped = plan.moradoresToUpdate.map((m) => ({ ...m, updated_at: nowIso }));

    if (supabase) {
      for (const m of stamped) {
        const { error } = await supabase
          .from("moradores_cpf")
          .update({
            selo_id: m.selo_id ?? null,
            pdf_titulo: m.pdf_titulo || "",
            pdf_titulo_base: m.pdf_titulo_base || "",
            pdf_url: m.pdf_url || "",
          })
          .eq("id", m.id);
        if (error) {
          warnings.push(`Falha ao atualizar morador ${m.proprietario || m.cpf_digits}: ${error.message}`);
          remoteSynced = false;
        }
      }
    }

    await db.moradores_cpf.bulkPut(stamped.map(toMoradorCpfRecord)).catch(() => {});
    for (const m of stamped) updatedMoradoresMap.set(m.id, m);
  }

  // 2) Mescla/remove sobras duplicadas de moradores_cpf com o mesmo CPF
  if (plan.duplicateGroupsToClean.length > 0) {
    const dedupRes = await cleanupStaleMoradoresCpfDuplicates({
      supabase,
      groups: plan.duplicateGroupsToClean,
    });
    if (dedupRes.error) {
      warnings.push(`Falha ao limpar CPFs duplicados: ${dedupRes.error}`);
      remoteSynced = false;
    } else {
      deletedMoradorIds.push(...dedupRes.deletedIds);
      for (const kept of dedupRes.updatedKeepItems) {
        updatedMoradoresMap.set(kept.id, kept);
      }
    }
  }

  // 3) Religa servicos_selos.selo_id ao selo correto determinado pelo CPF único
  if (plan.servicosToRelink.length > 0) {
    const byNextSelo = new Map<string, string[]>();
    for (const action of plan.servicosToRelink) {
      const list = byNextSelo.get(action.nextSeloId) || [];
      list.push(action.servicoId);
      byNextSelo.set(action.nextSeloId, list);
      relinkedServicosMap.set(action.servicoId, action.nextSeloId);
    }

    if (supabase) {
      for (const [nextSeloId, ids] of byNextSelo.entries()) {
        for (let start = 0; start < ids.length; start += 200) {
          const chunk = ids.slice(start, start + 200);
          const { error } = await supabase
            .from("servicos_selos")
            .update({ selo_id: nextSeloId })
            .in("id", chunk);
          if (error) {
            warnings.push(`Falha ao religar serviços ao selo: ${error.message}`);
            remoteSynced = false;
          }
        }
      }
    }

    for (const action of plan.servicosToRelink) {
      await db.servicos_selos
        .update(action.servicoId, { selo_id: action.nextSeloId })
        .catch(() => {});
    }
  }

  // 4) Limpa laudo_pdf_url do selo quando apontar comprovadamente para PDF de outro CPF
  if (plan.selosToClearPdfUrl.length > 0) {
    for (const action of plan.selosToClearPdfUrl) {
      if (supabase) {
        const { error } = await supabase
          .from("selos")
          .update({ laudo_pdf_url: "" })
          .eq("id", action.seloId);
        if (error) {
          warnings.push(`Falha ao limpar link de PDF do selo ${action.seloLabel}: ${error.message}`);
          remoteSynced = false;
          continue;
        }
      }
      await db.selos.update(action.seloId, { laudo_pdf_url: "" }).catch(() => {});
      clearedSeloPdfIds.push(action.seloId);
    }
  }

  return {
    updatedMoradores: Array.from(updatedMoradoresMap.values()),
    deletedMoradorIds,
    relinkedServicosMap,
    clearedSeloPdfIds,
    remoteSynced,
    warnings,
  };
}
