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
import { extractDocumentFilenameMetadataFromLog } from "./documentFilenameParser";
import { locationsAliasMatch } from "./excelServicosBatch";

function polyKey(value: string): string {
  return extractPolyCore(value) || normalizeText(value);
}

export interface BudgetAuditLogOwner {
  cpfDigits: string;
  cpfFormatted: string;
  proprietario: string;
  fileName: string;
}

export interface BudgetAuditLookupIndex<
  TService extends Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos"> = ServicoSeloItem,
  TSeal extends Pick<
    SeloItem,
    "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url"
  > = SeloItem,
> {
  serviceById: Map<string, TService>;
  sealById: Map<string, TSeal>;
  sealsBySealKey: Map<string, TSeal[]>;
  ownersBySealId: Map<string, MoradorCpfItem[]>;
  ownersBySealKey: Map<string, MoradorCpfItem[]>;
}

export function createBudgetAuditLookupIndex<
  TService extends Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos">,
  TSeal extends Pick<
    SeloItem,
    "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url"
  >,
>(
  services: TService[],
  seals: TSeal[],
  owners: MoradorCpfItem[],
): BudgetAuditLookupIndex<TService, TSeal> {
  const serviceById = new Map<string, TService>();
  for (const service of services) {
    if (service.id) serviceById.set(service.id, service);
  }

  const sealById = new Map<string, TSeal>();
  const sealsBySealKey = new Map<string, TSeal[]>();
  for (const seal of seals) {
    if (seal.id) sealById.set(seal.id, seal);
    const sKey = normalizeSeal(seal.numero_selo);
    if (!sKey) continue;
    const list = sealsBySealKey.get(sKey);
    if (list) list.push(seal);
    else sealsBySealKey.set(sKey, [seal]);
  }

  const ownersBySealId = new Map<string, MoradorCpfItem[]>();
  const ownersBySealKey = new Map<string, MoradorCpfItem[]>();
  for (const owner of owners) {
    if (owner.selo_id) {
      const list = ownersBySealId.get(owner.selo_id);
      if (list) list.push(owner);
      else ownersBySealId.set(owner.selo_id, [owner]);
    }
    const sKey = normalizeSeal(owner.numero_selo);
    if (sKey) {
      const list = ownersBySealKey.get(sKey);
      if (list) list.push(owner);
      else ownersBySealKey.set(sKey, [owner]);
    }
  }

  return {
    serviceById,
    sealById,
    sealsBySealKey,
    ownersBySealId,
    ownersBySealKey,
  };
}

export function extractBudgetAuditLogOwners(
  auditServices: Pick<ServicoSeloItem, "logRegistro">[],
): BudgetAuditLogOwner[] {
  const found = new Map<string, BudgetAuditLogOwner>();
  for (const service of auditServices) {
    const parsed = extractDocumentFilenameMetadataFromLog(service.logRegistro);
    if (!parsed || (!parsed.cpfDigits && !parsed.proprietario)) continue;
    const key = parsed.cpfDigits || normalizeArea(parsed.proprietario);
    if (!key || found.has(key)) continue;
    found.set(key, {
      cpfDigits: parsed.cpfDigits,
      cpfFormatted: parsed.cpfFormatted,
      proprietario: parsed.proprietario,
      fileName: parsed.fileName,
    });
  }
  return Array.from(found.values());
}

export function matchBudgetAuditOwners(
  audit: SeloOrcamentoAuditado,
  services: Pick<ServicoSeloItem, "id" | "selo_id">[],
  seals: Pick<SeloItem, "id" | "localizacao" | "poligonal" | "numero_selo">[],
  owners: MoradorCpfItem[],
  index?: BudgetAuditLookupIndex<any, any>,
): MoradorCpfItem[] {
  const serviceIds = audit.servicoIds || [];
  const matchedSealIds = new Set<string>();

  if (index) {
    for (const id of serviceIds) {
      const service = index.serviceById.get(id);
      if (service?.selo_id) matchedSealIds.add(service.selo_id);
    }
  } else {
    const idSet = new Set(serviceIds);
    for (const service of services) {
      if (service.id && idSet.has(service.id) && service.selo_id) {
        matchedSealIds.add(service.selo_id);
      }
    }
  }

  const sealKey = normalizeSeal(audit.numeroSelo);
  const locationKey = normalizeArea(audit.localizacao);
  const polygonKey = polyKey(audit.poligonal);

  const sealCandidates =
    sealKey && locationKey
      ? index
        ? index.sealsBySealKey.get(sealKey) || []
        : seals
      : [];
  for (const seal of sealCandidates) {
    if (normalizeSeal(seal.numero_selo) !== sealKey) continue;
    if (!locationsAliasMatch(seal.localizacao, audit.localizacao)) continue;
    if (polygonKey && polyKey(seal.poligonal) !== polygonKey) continue;
    matchedSealIds.add(seal.id);
  }

  const matched = new Map<string, MoradorCpfItem>();
  const considerOwner = (owner: MoradorCpfItem) => {
    const linkedById = Boolean(owner.selo_id && matchedSealIds.has(owner.selo_id));
    const hasStaleOrMissingSealLink = index
      ? !owner.selo_id || !index.sealById.has(owner.selo_id)
      : !owner.selo_id || !seals.some((seal) => seal.id === owner.selo_id);
    const linkedByDetails =
      hasStaleOrMissingSealLink &&
      Boolean(sealKey && locationKey && polygonKey) &&
      normalizeSeal(owner.numero_selo) === sealKey &&
      locationsAliasMatch(owner.localizacao, audit.localizacao) &&
      polyKey(owner.poligonal) === polygonKey;
    if (!linkedById && !linkedByDetails) return;

    const cpfDigits = String(owner.cpf_digits || owner.cpf || "").replace(/\D/g, "");
    const ownerNameKey = normalizeArea(owner.proprietario);
    const key =
      cpfDigits || ownerNameKey
        ? `${cpfDigits}::${ownerNameKey}`
        : owner.id || owner.chave_unica;
    matched.set(key, owner);
  };

  if (index) {
    for (const sealId of matchedSealIds) {
      const byId = index.ownersBySealId.get(sealId);
      if (byId) {
        for (const owner of byId) considerOwner(owner);
      }
    }
    if (sealKey) {
      const byKey = index.ownersBySealKey.get(sealKey);
      if (byKey) {
        for (const owner of byKey) considerOwner(owner);
      }
    }
  } else {
    for (const owner of owners) {
      considerOwner(owner);
    }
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
  index?: BudgetAuditLookupIndex<any, any>,
): string[] {
  const serviceIds = audit.servicoIds || [];
  const auditServices: Array<Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos">> = [];

  if (index) {
    for (const id of serviceIds) {
      const s = index.serviceById.get(id);
      if (s) auditServices.push(s);
    }
  } else {
    const idSet = new Set(serviceIds);
    for (const service of services) {
      if (service.id && idSet.has(service.id)) auditServices.push(service);
    }
  }

  const linkedSealIds = new Set(
    auditServices
      .flatMap((service) => [service.selo_id, service.seloAbaSelos?.id])
      .filter((id): id is string => Boolean(id)),
  );
  const linkedSeals: Array<
    Pick<SeloItem, "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url">
  > = [];

  if (index) {
    for (const sealId of linkedSealIds) {
      const seal = index.sealById.get(sealId);
      if (seal) linkedSeals.push(seal);
    }
  } else {
    for (const seal of seals) {
      if (linkedSealIds.has(seal.id)) linkedSeals.push(seal);
    }
  }

  if (linkedSeals.length === 0) {
    const sealKey = normalizeSeal(audit.numeroSelo);
    const polyNormalized = polyKey(audit.poligonal);
    const candidates = index ? index.sealsBySealKey.get(sealKey) || [] : seals;
    const matchingSeals = candidates.filter(
      (seal) =>
        normalizeSeal(seal.numero_selo) === sealKey &&
        locationsAliasMatch(seal.localizacao, audit.localizacao) &&
        (!polyNormalized || polyKey(seal.poligonal) === polyNormalized),
    );
    if (matchingSeals.length === 1) linkedSeals.push(matchingSeals[0]);
  }

  const relatedOwners = matchBudgetAuditOwners(audit, services, seals, owners, index);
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
