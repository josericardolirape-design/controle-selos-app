export interface AreaItem {
  id: string;
  nome: string;
  construtora: string;
}

export interface ParRecente {
  localizacao: string;
  poligonal: string;
}

export interface SeloItem {
  id: string;
  numero_selo: string;
  localizacao: string;
  poligonal: string;
  data_inicio: string;
  data_fim: string | null;
  status: "em_andamento" | "finalizado";
  pendencia: string;
  _pending?: boolean;
}

export interface VistoriaItem {
  id: string;
  localizacao: string;
  poligonal: string;
  efetivo: number;
  data_visitoria: string;
}

export interface ResumoGeral {
  inicio: string;
  fim: string;
  finalizados: number;
  visitorias: number;
  media_efetivo: number | null;
  soma_efetivo: number;
  produtividade: number | null;
  total_localizacoes: number;
}

export interface ResumoConstrutora {
  construtora: string;
  finalizados: number;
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
  adicao: number | null;
  adicaoTitulo: string;
  supressao: number | null;
  supressaoTitulo: string;
  dataRegistro: string;
  logRegistro: string;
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

export type QueuedOpType =
  | "criar_cadastro"
  | "editar_cadastro"
  | "registrar_vistoria"
  | "criar_selo"
  | "atualizar_selo"
  | "excluir_selo";

export interface QueuedOperation {
  localId: string;
  type: QueuedOpType;
  label: string;
  route: string;
  method: "POST" | "PATCH" | "DELETE";
  payload: Record<string, unknown>;
  createdAt: string;
  status: "pendente" | "enviando" | "erro";
  errorMessage?: string;
  errorCode?: string;
}

export interface LocalCacheState {
  areas: AreaItem[];
  construtoras: string[];
  poligonaisPorArea: Record<string, string[]>;
  pares: ParRecente[];
  selosEmAndamento: SeloItem[];
  selosTodos?: SeloItem[];
  supportsServicosSelos: boolean | null;
  servicosSelosParserVersion?: number | null;
  lastSyncedAt: string | null;
  supportsBatch: boolean | null;
}
