export type UserRole = "operador" | "administrador";

export interface UserProfile {
  id: string;
  email: string;
  nome: string;
  role: UserRole;
  ativo: boolean;
}

export interface AreaItem {
  id: string;
  nome: string;
  construtora: string;
  link_localizacao?: string | null;
  rnl2_coluna_a?: string;
  version?: number;
  legacy_id?: string | null;
  updated_at?: string;
}

export interface PoligonalItem {
  id: string;
  area_id: string;
  localizacao: string;
  poligonal: string;
  qtd_selos_previstos?: number | null;
  version?: number;
  legacy_id?: string | null;
  updated_at?: string;
}

export interface ParRecente {
  localizacao: string;
  poligonal: string;
}

export interface RegionMapEntry {
  key: string;
  localizacao: string;
  poligonal: string;
  url: string;
  fileName: string;
  fileType: "pdf" | "image" | "link";
  updatedAt: string;
}

export type RegionMapsMap = Record<string, RegionMapEntry>;

export interface SeloItem {
  id: string;
  area_id?: string | null;
  numero_selo: string;
  localizacao: string;
  poligonal: string;
  data_inicio: string;
  data_fim: string | null;
  status: "em_andamento" | "finalizado";
  pendencia: string;
  laudo_pdf_url?: string | null;
  deleted_at?: string | null;
  version?: number;
  legacy_id?: string | null;
  updated_at?: string;
  created_at?: string;
  _pending?: boolean;
  _conflict?: boolean;
}

export interface VistoriaItem {
  id: string;
  area_id?: string | null;
  localizacao: string;
  poligonal: string;
  efetivo: number;
  data_visitoria: string;
  deleted_at?: string | null;
  version?: number;
  legacy_id?: string | null;
  updated_at?: string;
  _pending?: boolean;
}

export interface ResumoGeral {
  inicio: string;
  fim: string;
  finalizados: number;
  total_selos: number;
  percentual_executado: number | null;
  visitorias: number;
  media_efetivo: number | null;
  soma_efetivo: number;
  produtividade: number | null;
  tempo_medio_execucao: number | null;
  total_localizacoes: number;
}

export interface ResumoConstrutora {
  construtora: string;
  finalizados: number;
  total_selos: number;
  percentual_executado: number | null;
  visitorias: number;
  media_efetivo: number | null;
  soma_efetivo: number;
  produtividade: number | null;
  total_localizacoes: number;
}

export interface SeloFinalizado {
  numero_selo: string;
  construtora: string;
  localizacao: string;
  poligonal: string;
  data_inicio: string;
  data_fim: string;
  duracao_dias: number;
}

export interface ResumoResponse {
  ok: true;
  resumo: ResumoGeral;
  resumo_construtoras: ResumoConstrutora[];
  finalizados: SeloFinalizado[];
}

export interface ServicoSeloCampo {
  coluna: string;
  titulo: string;
  valor: string | number;
  valorFormatado: string;
}

export interface ServicoSeloItem {
  id?: string;
  selo_id?: string | null;
  rowNumber: number;
  colunaG?: string;
  poligonalTratada?: string;
  localizacaoTratada?: string;
  proprietario?: string;
  proprietarioColuna?: string;
  colunaI: string;
  colunaJ: string;
  seloConcatenado?: string;
  chaveConcatenada: string;
  cruzadoComSelos?: boolean;
  seloAbaSelos?: SeloItem | null;
  colM: ServicoSeloCampo;
  colO: ServicoSeloCampo;
  colP: ServicoSeloCampo;
  colQ: ServicoSeloCampo;
  colS?: ServicoSeloCampo;
  valorOriginal?: number | null;
  colW?: ServicoSeloCampo;
  valorFinal?: number | null;
  adicao: number | null;
  adicaoTitulo: string;
  supressao: number | null;
  supressaoTitulo: string;
  dataRegistro: string;
  logRegistro: string;
  laudo?: string | null;
  itemNumero?: string | null;
  codigoSinapi?: string | null;
  precoUnitario?: number | null;
  importHash?: string | null;
  version?: number;
  updated_at?: string;
  _pending?: boolean;
  _conflict?: boolean;
}

export interface MoradorCpfItem {
  id: string;
  selo_id?: string | null;
  localizacao: string;
  poligonal: string;
  numero_selo: string;
  proprietario: string;
  cpf: string;
  cpf_digits: string;
  chave_unica: string;
  pdf_titulo?: string;
  pdf_titulo_base?: string;
  pdf_url?: string;
  origem?: string;
  updated_at?: string;
}

export interface ServicoSeloBuscaResponse {
  ok: true;
  aba: string;
  itens: ServicoSeloItem[];
  totalEncontrados?: number;
  selosEncontradosNaAbaSelos?: SeloItem[];
  servicosSelosParserVersion?: number;
  versaoScript?: string;
  colunasDetectadas: {
    adicaoCol: string;
    supressaoCol: string;
    dataCol: string;
    logCol: string;
    proprietarioCol?: string;
  };
}

export interface ServicoCatalogoItem {
  tipo: string;
  descricao: string;
  unidade?: string;
  qtdPrevista?: number | null;
  valorUnitario?: number | null;
  totalPrevisto?: number | null;
}

export type QueuedOpType =
  | "criar_cadastro"
  | "editar_cadastro"
  | "registrar_vistoria"
  | "criar_selo"
  | "atualizar_selo"
  | "excluir_selo"
  | "atualizar_servico_selo"
  | "criar_servico_selo";

export type SyncEntityType =
  | "area"
  | "poligonal"
  | "selo"
  | "vistoria"
  | "servico_selo";

export type SyncOpStatus = "pendente" | "enviando" | "conflito" | "erro";

export interface SyncOutboxItem {
  client_op_id: string;
  op_type: QueuedOpType;
  entity_type: SyncEntityType;
  entity_id: string;
  label: string;
  payload: Record<string, unknown>;
  expected_version: number | null;
  local_before?: Record<string, unknown> | null;
  server_snapshot?: Record<string, unknown> | null;
  server_version?: number | null;
  attempts: number;
  next_retry_at: number;
  created_at: string;
  status: SyncOpStatus;
  error_message?: string;
  error_code?: string;
  supabase_applied?: boolean;
  mirror_snapshot?: Record<string, unknown> | null;
}

export interface QueuedOperation {
  localId: string;
  type: QueuedOpType;
  label: string;
  route: string;
  method: "POST" | "PATCH" | "DELETE";
  payload: Record<string, unknown>;
  createdAt: string;
  status: "pendente" | "enviando" | "erro" | "conflito";
  attempts?: number;
  errorMessage?: string;
  errorCode?: string;
}

export interface LocalCacheState {
  areas: AreaItem[];
  construtoras: string[];
  poligonaisPorArea: Record<string, string[]>;
  poligonaisDetalhadas?: PoligonalItem[];
  pares: ParRecente[];
  regionMaps?: RegionMapsMap;
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  supportsServicosSelos: boolean | null;
  servicosSelosParserVersion?: number | null;
  lastSyncedAt: string | null;
  supportsBatch: boolean | null;
}

export interface SyncStatusState {
  online: boolean;
  syncing: boolean;
  pendingCount: number;
  conflictCount: number;
  errorCount: number;
  lastSyncedAt: string | null;
  lastError: string | null;
  sheetsMirrorWarning?: string | null;
}
