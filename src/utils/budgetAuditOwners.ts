import {
  normalizeArea,
  normalizeSeal,
  normalizeText,
  sanitizeExternalUrl,
} from "../services/checklistClient";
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

    const cpfDigits = String(owner.cpf_digits || owner.cpf || "").replace(/\D/g, "");
    const ownerNameKey = normalizeArea(owner.proprietario);
    const key = cpfDigits || ownerNameKey
      ? `${cpfDigits}::${ownerNameKey}`
      : owner.id || owner.chave_unica;
    matched.set(key, owner);
  }

  return Array.from(matched.values());
}

export function getBudgetAuditOwnerMatchStatus(
  owners: MoradorCpfItem[],
  serviceOwnerNames: string[],
): string {
  if (owners.length === 0) return "CPF não localizado";

  const ownerNames = new Set(
    owners.map((owner) => normalizeArea(owner.proprietario)).filter(Boolean),
  );
  const cpfNumbers = new Set(
    owners
      .map((owner) => String(owner.cpf_digits || owner.cpf || "").replace(/\D/g, ""))
      .filter((cpf) => cpf.length === 11),
  );
  const uniqueServiceOwners = Array.from(
    new Set(serviceOwnerNames.map((name) => normalizeArea(name)).filter(Boolean)),
  );

  if (
    owners.length > 1 ||
    ownerNames.size > 1 ||
    cpfNumbers.size > 1 ||
    uniqueServiceOwners.length > 1
  ) {
    return "Divergência: múltiplos titulares/CPFs";
  }
  if (uniqueServiceOwners.length === 0) return "Titular não informado na OS";

  return ownerNames.has(uniqueServiceOwners[0])
    ? "Titular confere"
    : "Divergência titular/CPF";
}

export function findBudgetAuditPdfUrls(
  audit: SeloOrcamentoAuditado,
  services: Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos">[],
  seals: Pick<
    SeloItem,
    "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url"
  >[],
  owners: MoradorCpfItem[],
): string[] {
  const serviceIds = new Set(audit.servicoIds || []);
  const auditServices = services.filter((service) => service.id && serviceIds.has(service.id));
  const linkedSealIds = new Set(
    auditServices
      .flatMap((service) => [service.selo_id, service.seloAbaSelos?.id])
      .filter((id): id is string => Boolean(id)),
  );
  const linkedSeals = seals.filter((seal) => linkedSealIds.has(seal.id));

  if (linkedSeals.length === 0) {
    const matchingSeals = seals.filter(
      (seal) =>
        normalizeSeal(seal.numero_selo) === normalizeSeal(audit.numeroSelo) &&
        normalizeArea(seal.localizacao) === normalizeArea(audit.localizacao) &&
        (!polyKey(audit.poligonal) || polyKey(seal.poligonal) === polyKey(audit.poligonal)),
    );
    if (matchingSeals.length === 1) linkedSeals.push(matchingSeals[0]);
  }

  const relatedOwners = matchBudgetAuditOwners(audit, services, seals, owners);
  const urls = [
    ...auditServices.map((service) => service.seloAbaSelos?.laudo_pdf_url),
    ...linkedSeals.map((seal) => seal.laudo_pdf_url),
    ...relatedOwners.map((owner) => owner.pdf_url),
  ];
  return Array.from(
    new Set(
      urls
        .map((url) => sanitizeExternalUrl(url))
        .filter((url): url is string => Boolean(url)),
    ),
  );
}
