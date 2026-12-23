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
import {
  extractDocumentFilenameMetadataFromLog,
  parseDocumentFilenameMetadata,
} from "./documentFilenameParser";
import { locationsAliasMatch } from "./excelServicosBatch";

function polyKey(value: string): string {
  return extractPolyCore(value) || normalizeText(value);
}

function cleanCpfDigits(value: string | undefined | null): string {
  const digits = String(value || "").replace(/\D/g, "");
  return digits.length === 11 ? digits : "";
}

export interface BudgetAuditLogOwner {
  cpfDigits: string;
  cpfFormatted: string;
  proprietario: string;
  fileName: string;
}

export interface BudgetAuditLinkedPdfMeta {
  pdfTitle: string;
  cpfDigits: string;
  proprietario: string;
}

export interface BudgetAuditLookupIndex<
  TService extends Pick<
    ServicoSeloItem,
    "id" | "selo_id" | "seloAbaSelos"
  > & { logRegistro?: string } = ServicoSeloItem,
  TSeal extends Pick<
    SeloItem,
    "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url"
  > = SeloItem,
> {
  serviceById: Map<string, TService>;
  serviceCpfById: Map<string, string>;
  sealById: Map<string, TSeal>;
  sealsBySealKey: Map<string, TSeal[]>;
  ownersBySealId: Map<string, MoradorCpfItem[]>;
  ownersBySealKey: Map<string, MoradorCpfItem[]>;
  ownersByCpfDigits: Map<string, MoradorCpfItem[]>;
}

export function extractBudgetAuditServiceCpfDigits(
  service: { logRegistro?: string },
): string {
  const parsed = extractDocumentFilenameMetadataFromLog(service.logRegistro || "");
  return cleanCpfDigits(parsed?.cpfDigits);
}

export function findLinkedPdfMetadata(
  owners: MoradorCpfItem[],
): BudgetAuditLinkedPdfMeta | null {
  for (const owner of owners) {
    const pdfTitle = String(owner.pdf_titulo || owner.pdf_titulo_base || "").trim();
    if (!pdfTitle) continue;
    const parsed = parseDocumentFilenameMetadata(pdfTitle);
    const pdfCpfDigits = cleanCpfDigits(parsed?.cpfDigits);
    const pdfOwner = String(parsed?.proprietario || "").trim();
    if (pdfCpfDigits || pdfOwner) {
      return {
        pdfTitle,
        cpfDigits: pdfCpfDigits,
        proprietario: pdfOwner,
      };
    }
  }
  return null;
}

export function createBudgetAuditLookupIndex<
  TService extends Pick<
    ServicoSeloItem,
    "id" | "selo_id" | "seloAbaSelos"
  > & { logRegistro?: string },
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
  const serviceCpfById = new Map<string, string>();
  for (const service of services) {
    if (service.id) {
      serviceById.set(service.id, service);
      const cpfDigits = extractBudgetAuditServiceCpfDigits(service);
      if (cpfDigits) serviceCpfById.set(service.id, cpfDigits);
    }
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
  const ownersByCpfDigits = new Map<string, MoradorCpfItem[]>();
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
    const cpfDigits = cleanCpfDigits(owner.cpf_digits || owner.cpf);
    if (cpfDigits) {
      const list = ownersByCpfDigits.get(cpfDigits);
      if (list) list.push(owner);
      else ownersByCpfDigits.set(cpfDigits, [owner]);
    }
  }

  return {
    serviceById,
    serviceCpfById,
    sealById,
    sealsBySealKey,
    ownersBySealId,
    ownersBySealKey,
    ownersByCpfDigits,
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
  services: Array<Pick<ServicoSeloItem, "id" | "selo_id"> & { logRegistro?: string }>,
  seals: Pick<SeloItem, "id" | "localizacao" | "poligonal" | "numero_selo">[],
  owners: MoradorCpfItem[],
  index?: BudgetAuditLookupIndex<any, any>,
): MoradorCpfItem[] {
  const serviceIds = audit.servicoIds || [];
  const matchedSealIds = new Set<string>();
  const serviceCpfSet = new Set<string>();

  if (audit.cpfDigits) {
    const auditCpf = cleanCpfDigits(audit.cpfDigits);
    if (auditCpf) serviceCpfSet.add(auditCpf);
  }

  if (index) {
    for (const id of serviceIds) {
      const service = index.serviceById.get(id);
      if (service?.selo_id) matchedSealIds.add(service.selo_id);
      const cpfDigits = index.serviceCpfById.get(id);
      if (cpfDigits) serviceCpfSet.add(cpfDigits);
    }
  } else {
    const idSet = new Set(serviceIds);
    for (const service of services) {
      if (service.id && idSet.has(service.id)) {
        if (service.selo_id) matchedSealIds.add(service.selo_id);
        const cpfDigits = extractBudgetAuditServiceCpfDigits(service);
        if (cpfDigits) serviceCpfSet.add(cpfDigits);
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
  const addOwner = (owner: MoradorCpfItem) => {
    const cpfDigits = cleanCpfDigits(owner.cpf_digits || owner.cpf);
    const ownerNameKey = normalizeArea(owner.proprietario);
    const key =
      cpfDigits || ownerNameKey
        ? `${cpfDigits}::${ownerNameKey}`
        : owner.id || owner.chave_unica;
    matched.set(key, owner);
  };

  // Chave primária CPF: quando os serviços do Excel trazem CPF(s) explícito(s),
  // cruza diretamente com o cadastro único de CPF (Excel/PDF).
  if (serviceCpfSet.size > 0) {
    if (index) {
      for (const cpfDigits of serviceCpfSet) {
        const byCpf = index.ownersByCpfDigits.get(cpfDigits);
        if (byCpf) {
          for (const owner of byCpf) addOwner(owner);
        }
      }
    } else {
      for (const owner of owners) {
        const cpfDigits = cleanCpfDigits(owner.cpf_digits || owner.cpf);
        if (cpfDigits && serviceCpfSet.has(cpfDigits)) addOwner(owner);
      }
    }
  }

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
    addOwner(owner);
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
  options?: {
    source?: "cadastro" | "excel_log_only";
    linkedPdfCpfDigits?: string;
    serviceCpfDigits?: string[];
  },
): string {
  if (owners.length === 0) return "CPF não localizado";

  const ownerNames = new Set(
    owners.map((owner) => normalizeArea(owner.proprietario)).filter(Boolean),
  );
  const cpfNumbers = new Set(
    owners
      .map((owner) => cleanCpfDigits(owner.cpf_digits || owner.cpf))
      .filter(Boolean),
  );
  const serviceCpfs = new Set(
    (options?.serviceCpfDigits || []).map((cpf) => cleanCpfDigits(cpf)).filter(Boolean),
  );
  const uniqueServiceOwners = Array.from(
    new Set(serviceOwnerNames.map((name) => normalizeArea(name)).filter(Boolean)),
  );

  // Se existe CPF no nome do PDF vinculado e ele diverge do CPF do Excel/cadastro, alerta crítico
  const pdfCpfDigits = cleanCpfDigits(options?.linkedPdfCpfDigits);
  if (pdfCpfDigits) {
    const expectedCpfs = serviceCpfs.size > 0 ? serviceCpfs : cpfNumbers;
    if (expectedCpfs.size > 0 && !expectedCpfs.has(pdfCpfDigits)) {
      return "Divergência CPF: PDF ≠ Excel";
    }
  }

  // Se os serviços do Excel trazem CPF explícito e ele não bate com o cadastro do selo
  if (serviceCpfs.size > 0 && cpfNumbers.size > 0) {
    const allMatch = Array.from(serviceCpfs).every((cpf) => cpfNumbers.has(cpf));
    if (!allMatch) {
      return "Divergência: múltiplos titulares/CPFs";
    }
  }

  if (
    owners.length > 1 ||
    ownerNames.size > 1 ||
    cpfNumbers.size > 1 ||
    serviceCpfs.size > 1 ||
    uniqueServiceOwners.length > 1
  ) {
    return "Divergência: múltiplos titulares/CPFs";
  }

  // Nunca dá falso verde "Titular confere" quando o CPF veio só do próprio nome do arquivo Excel
  if (options?.source === "excel_log_only") {
    return "CPF só no nome do Excel (sem cadastro/PDF)";
  }

  if (uniqueServiceOwners.length === 0) return "Titular não informado na OS";

  return ownerNames.has(uniqueServiceOwners[0])
    ? "Titular confere"
    : "Divergência titular/CPF";
}

export function findBudgetAuditPdfUrls(
  audit: SeloOrcamentoAuditado,
  services: Array<
    Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos"> & { logRegistro?: string }
  >,
  seals: Pick<
    SeloItem,
    "id" | "localizacao" | "poligonal" | "numero_selo" | "laudo_pdf_url"
  >[],
  owners: MoradorCpfItem[],
  index?: BudgetAuditLookupIndex<any, any>,
): string[] {
  const serviceIds = audit.servicoIds || [];
  const auditServices: Array<
    Pick<ServicoSeloItem, "id" | "selo_id" | "seloAbaSelos"> & { logRegistro?: string }
  > = [];
  const expectedCpfs = new Set<string>();
  if (audit.cpfDigits) {
    const c = cleanCpfDigits(audit.cpfDigits);
    if (c) expectedCpfs.add(c);
  }

  if (index) {
    for (const id of serviceIds) {
      const s = index.serviceById.get(id);
      if (s) auditServices.push(s);
      const c = index.serviceCpfById.get(id);
      if (c) expectedCpfs.add(c);
    }
  } else {
    const idSet = new Set(serviceIds);
    for (const service of services) {
      if (service.id && idSet.has(service.id)) {
        auditServices.push(service);
        const c = extractBudgetAuditServiceCpfDigits(service);
        if (c) expectedCpfs.add(c);
      }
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
  const matchingPdfOwners = relatedOwners.filter((owner) => {
    const ownerPdfTitle = String(owner.pdf_titulo || owner.pdf_titulo_base || "").trim();
    const ownerPdfCpf = ownerPdfTitle
      ? cleanCpfDigits(parseDocumentFilenameMetadata(ownerPdfTitle)?.cpfDigits)
      : "";
    if (ownerPdfCpf && expectedCpfs.size > 0 && !expectedCpfs.has(ownerPdfCpf)) {
      return false;
    }
    return true;
  });

  // Se o cadastro único do PDF indica explicitamente outro CPF para o selo, bloqueia o link antigo errado
  const hasConflictingPdfMeta = relatedOwners.some((owner) => {
    const ownerPdfTitle = String(owner.pdf_titulo || owner.pdf_titulo_base || "").trim();
    const ownerPdfCpf = ownerPdfTitle
      ? cleanCpfDigits(parseDocumentFilenameMetadata(ownerPdfTitle)?.cpfDigits)
      : "";
    return Boolean(ownerPdfCpf && expectedCpfs.size > 0 && !expectedCpfs.has(ownerPdfCpf));
  });

  // Prioriza URL vinda do cadastro único por CPF (Excel+PDF) e só cai no selo se não houver conflito de CPF
  const urls = [
    ...matchingPdfOwners.map((owner) => owner.pdf_url),
    ...(hasConflictingPdfMeta
      ? []
      : [
          ...auditServices.map((service) => service.seloAbaSelos?.laudo_pdf_url),
          ...linkedSeals.map((seal) => seal.laudo_pdf_url),
        ]),
  ];
  return Array.from(
    new Set(
      urls
        .map((url) => sanitizeExternalUrl(url))
        .filter((url): url is string => Boolean(url)),
    ),
  );
}
