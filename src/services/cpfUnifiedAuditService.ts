import type { SupabaseClient } from "@supabase/supabase-js";
import { db, toMoradorCpfRecord } from "../db/dexieDb";
import type { MoradorCpfItem } from "../types/checklist";
import type { CpfUnifiedAuditPlan } from "../utils/cpfUnifiedAuditRepair";
import { cleanupStaleMoradoresCpfDuplicates } from "./moradoresCpfSync";
import { deleteOrphanServicos } from "./orphanServicosFix";

export interface CpfUnifiedAuditApplyResult {
  updatedMoradores: MoradorCpfItem[];
  deletedMoradorIds: string[];
  deletedServicoIds: string[];
  relinkedServicosMap: Map<string, string>;
  clearedSeloPdfIds: string[];
  remoteSynced: boolean;
  warnings: string[];
}

async function runWithConcurrency<T>(
  items: T[],
  concurrency: number,
  worker: (item: T) => Promise<void>,
): Promise<void> {
  let cursor = 0;
  const workers = Array.from(
    { length: Math.min(concurrency, items.length) },
    async () => {
      while (cursor < items.length) {
        const index = cursor;
        cursor += 1;
        await worker(items[index]);
      }
    },
  );
  await Promise.all(workers);
}

/**
 * Aplica de forma segura e rápida (lotes paralelos) o plano da Auditoria Única de CPF:
 * - Remove versões/cópias duplicadas de planilhas Excel (preservando sempre a que tem Col. W)
 * - Atualiza `moradores_cpf` (limpa PDFs divergentes, transfere PDF ao CPF correto e religa `selo_id`)
 * - Remove duplicados de `moradores_cpf` preservando PDFs válidos
 * - Religação de `servicos_selos.selo_id` pelo CPF único
 * - Limpa `selos.laudo_pdf_url` que apontavam para PDF de outro CPF
 *
 * Nunca exclui serviços manuais (APP), adições/supressões nem a planilha principal vencedora.
 */
export async function applyCpfUnifiedAuditPlan(params: {
  supabase: SupabaseClient | null;
  plan: CpfUnifiedAuditPlan;
  canDeleteServices?: boolean;
}): Promise<CpfUnifiedAuditApplyResult> {
  const { supabase, plan, canDeleteServices = true } = params;
  const warnings: string[] = [];
  const updatedMoradoresMap = new Map<string, MoradorCpfItem>();
  const deletedMoradorIds: string[] = [];
  const deletedServicoIds: string[] = [];
  const relinkedServicosMap = new Map<string, string>();
  const clearedSeloPdfIds: string[] = [];
  let remoteSynced = Boolean(supabase);

  // 1) Remove planilhas Excel duplicadas/versões excedentes (somente quando permitido)
  if (plan.servicosExcelDuplicadosToDelete.length > 0 && canDeleteServices) {
    const delRes = await deleteOrphanServicos(
      { supabase, items: plan.servicosExcelDuplicadosToDelete },
      db,
    );
    if (delRes.failedCount > 0) {
      warnings.push(
        delRes.errors[0] ||
          "Não foi possível remover todas as linhas de Excel duplicadas no Supabase (verifique permissão de administrador).",
      );
      remoteSynced = false;
    } else {
      for (const item of plan.servicosExcelDuplicadosToDelete) {
        if (item.id) deletedServicoIds.push(item.id);
      }
    }
  }

  // 2) Atualiza registros de moradores_cpf em paralelo controlado
  if (plan.moradoresToUpdate.length > 0) {
    const nowIso = new Date().toISOString();
    const stamped = plan.moradoresToUpdate.map((m) => ({ ...m, updated_at: nowIso }));

    if (supabase) {
      await runWithConcurrency(stamped, 6, async (m) => {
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
          warnings.push(
            `Falha ao atualizar morador ${m.proprietario || m.cpf_digits}: ${error.message}`,
          );
          remoteSynced = false;
        }
      });
    }

    await db.moradores_cpf.bulkPut(stamped.map(toMoradorCpfRecord)).catch(() => {});
    for (const m of stamped) updatedMoradoresMap.set(m.id, m);
  }

  // 3) Mescla/remove sobras duplicadas de moradores_cpf com o mesmo CPF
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

  // 4) Religa servicos_selos.selo_id ao selo correto determinado pelo CPF único (em lotes)
  if (plan.servicosToRelink.length > 0) {
    const byNextSelo = new Map<string, string[]>();
    for (const action of plan.servicosToRelink) {
      const list = byNextSelo.get(action.nextSeloId) || [];
      list.push(action.servicoId);
      byNextSelo.set(action.nextSeloId, list);
      relinkedServicosMap.set(action.servicoId, action.nextSeloId);
    }

    if (supabase) {
      const chunks: Array<{ nextSeloId: string; ids: string[] }> = [];
      for (const [nextSeloId, ids] of byNextSelo.entries()) {
        for (let start = 0; start < ids.length; start += 200) {
          chunks.push({ nextSeloId, ids: ids.slice(start, start + 200) });
        }
      }
      await runWithConcurrency(chunks, 4, async ({ nextSeloId, ids }) => {
        const { error } = await supabase
          .from("servicos_selos")
          .update({ selo_id: nextSeloId })
          .in("id", ids);
        if (error) {
          warnings.push(`Falha ao religar serviços ao selo: ${error.message}`);
          remoteSynced = false;
        }
      });
    }

    await runWithConcurrency(plan.servicosToRelink, 8, async (action) => {
      await db.servicos_selos
        .update(action.servicoId, { selo_id: action.nextSeloId })
        .catch(() => {});
    });
  }

  // 5) Limpa laudo_pdf_url do selo quando apontar comprovadamente para PDF de outro CPF
  if (plan.selosToClearPdfUrl.length > 0) {
    await runWithConcurrency(plan.selosToClearPdfUrl, 4, async (action) => {
      if (supabase) {
        const { error } = await supabase
          .from("selos")
          .update({ laudo_pdf_url: "" })
          .eq("id", action.seloId);
        if (error) {
          warnings.push(
            `Falha ao limpar link de PDF do selo ${action.seloLabel}: ${error.message}`,
          );
          remoteSynced = false;
          return;
        }
      }
      await db.selos.update(action.seloId, { laudo_pdf_url: "" }).catch(() => {});
      clearedSeloPdfIds.push(action.seloId);
    });
  }

  return {
    updatedMoradores: Array.from(updatedMoradoresMap.values()),
    deletedMoradorIds,
    deletedServicoIds,
    relinkedServicosMap,
    clearedSeloPdfIds,
    remoteSynced,
    warnings,
  };
}
