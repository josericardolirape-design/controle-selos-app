import { normalizeArea, normalizeSeal, normalizeText } from "../services/checklistClient";
import type {
  MoradorCpfItem,
  SeloItem,
  ServicoSeloItem,
} from "../types/checklist";
import type { SeloOrcamentoAuditado } from "./executiveAnalytics";
import { extractPolyCore } from "./acompanhamentoSelosBatch";

function polyKey(value: string): string {
  return extractPolyCore(value) || normalizeText(value);
}

export function matchBudgetAuditOwners(
  audit: SeloOrcamentoAuditado,
  services: Pick<ServicoSeloItem, "id" | "selo_id">[],
  seals: Pick<SeloItem, "id" | "localizacao" | "poligonal" | "numero_selo">[],
  owners: MoradorCpfItem[],
): MoradorCpfItem[] {
  const serviceIds = new Set(audit.servicoIds || []);
  const auditServices = services.filter((service) => service.id && serviceIds.has(service.id));
  const matchedSealIds = new Set(
    auditServices.map((service) => service.selo_id).filter((id): id is string => Boolean(id)),
  );
  const sealKey = normalizeSeal(audit.numeroSelo);
  const locationKey = normalizeArea(audit.localizacao);
  const polygonKey = polyKey(audit.poligonal);

  if (sealKey && locationKey) {
    for (const seal of seals) {
      if (normalizeSeal(seal.numero_selo) !== sealKey) continue;
      if (normalizeArea(seal.localizacao) !== locationKey) continue;
      if (polygonKey && polyKey(seal.poligonal) !== polygonKey) continue;
      matchedSealIds.add(seal.id);
    }
  }

  const matched = new Map<string, MoradorCpfItem>();
  for (const owner of owners) {
    const linkedById = Boolean(owner.selo_id && matchedSealIds.has(owner.selo_id));
    const linkedByDetails =
      !owner.selo_id &&
      Boolean(sealKey && locationKey && polygonKey) &&
      normalizeSeal(owner.numero_selo) === sealKey &&
      normalizeArea(owner.localizacao) === locationKey &&
      polyKey(owner.poligonal) === polygonKey;
    if (!linkedById && !linkedByDetails) continue;

    const key = owner.id || owner.chave_unica || `${owner.cpf_digits}:${normalizeText(owner.proprietario)}`;
    matched.set(key, owner);
  }

  return Array.from(matched.values());
}
