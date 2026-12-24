-- ============================================================================
-- Checklist de Obras — Esquema Supabase PostgreSQL (Offline-First + RLS)
-- Script idempotente: pode ser executado com segurança no SQL Editor do Supabase.
-- ============================================================================

CREATE EXTENSION IF NOT EXISTS pgcrypto;
CREATE EXTENSION IF NOT EXISTS unaccent;

-- ----------------------------------------------------------------------------
-- 1. Funções de normalização (espelham exatamente o frontend)
-- ----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.normalize_area(input_text text)
RETURNS text
LANGUAGE sql
IMMUTABLE
AS $$
  SELECT trim(
    regexp_replace(
      regexp_replace(
        lower(public.unaccent(coalesce(input_text, ''))),
        '[^[:alnum:]\s]+',
        ' ',
        'g'
      ),
      '\s+',
      ' ',
      'g'
    )
  );
$$;

CREATE OR REPLACE FUNCTION public.normalize_text(input_text text)
RETURNS text
LANGUAGE sql
IMMUTABLE
AS $$
  SELECT trim(regexp_replace(lower(coalesce(input_text, '')), '\s+', ' ', 'g'));
$$;

CREATE OR REPLACE FUNCTION public.normalize_seal(input_text text)
RETURNS text
LANGUAGE sql
IMMUTABLE
AS $$
  SELECT regexp_replace(
    regexp_replace(lower(coalesce(input_text, '')), '[^[:alnum:]]+', '', 'g'),
    '(^|[^0-9])0+([0-9]+)',
    '\1\2',
    'g'
  );
$$;

-- ----------------------------------------------------------------------------
-- 2. Perfis de Usuários e Papéis (RBAC: operador | administrador)
-- ----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.perfis_usuarios (
  id uuid PRIMARY KEY REFERENCES auth.users(id) ON DELETE CASCADE,
  email text NOT NULL DEFAULT '',
  nome text NOT NULL DEFAULT '',
  role text NOT NULL DEFAULT 'operador' CHECK (role IN ('operador', 'administrador')),
  ativo boolean NOT NULL DEFAULT true,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

CREATE OR REPLACE FUNCTION public.current_user_role()
RETURNS text
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
  SELECT role
  FROM public.perfis_usuarios
  WHERE id = auth.uid() AND ativo = true
  LIMIT 1;
$$;

CREATE OR REPLACE FUNCTION public.is_active_operator()
RETURNS boolean
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
  SELECT EXISTS (
    SELECT 1
    FROM public.perfis_usuarios
    WHERE id = auth.uid()
      AND ativo = true
      AND role IN ('operador', 'administrador')
  );
$$;

CREATE OR REPLACE FUNCTION public.is_admin()
RETURNS boolean
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
  SELECT EXISTS (
    SELECT 1
    FROM public.perfis_usuarios
    WHERE id = auth.uid()
      AND ativo = true
      AND role = 'administrador'
  );
$$;

CREATE OR REPLACE FUNCTION public.handle_new_user_profile()
RETURNS trigger
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
DECLARE
  v_display_name text;
BEGIN
  v_display_name := coalesce(
    nullif(trim(NEW.raw_user_meta_data ->> 'nome'), ''),
    nullif(trim(NEW.raw_user_meta_data ->> 'full_name'), ''),
    split_part(coalesce(NEW.email, 'usuario'), '@', 1)
  );

  -- Segurança: novos cadastros sempre entram como 'operador'.
  -- Para promover o administrador inicial com segurança, execute manualmente no SQL Editor:
  -- UPDATE public.perfis_usuarios SET role = 'administrador' WHERE lower(email) = 'seu-email@dominio.com';
  INSERT INTO public.perfis_usuarios (id, email, nome, role, ativo)
  VALUES (
    NEW.id,
    coalesce(NEW.email, ''),
    v_display_name,
    'operador',
    true
  )
  ON CONFLICT (id) DO UPDATE
    SET email = EXCLUDED.email,
        updated_at = now();

  RETURN NEW;
END;
$$;

DROP TRIGGER IF EXISTS trg_auth_user_created_profile ON auth.users;
CREATE TRIGGER trg_auth_user_created_profile
  AFTER INSERT ON auth.users
  FOR EACH ROW
  EXECUTE FUNCTION public.handle_new_user_profile();

-- Garante perfil para usuários já existentes antes da criação do trigger (sem auto-promoção)
INSERT INTO public.perfis_usuarios (id, email, nome, role, ativo)
SELECT
  u.id,
  coalesce(u.email, ''),
  coalesce(
    nullif(trim(u.raw_user_meta_data ->> 'nome'), ''),
    split_part(coalesce(u.email, 'usuario'), '@', 1)
  ),
  'operador',
  true
FROM auth.users u
WHERE NOT EXISTS (SELECT 1 FROM public.perfis_usuarios p WHERE p.id = u.id);

-- ----------------------------------------------------------------------------
-- 3. Trigger genérico de versionamento otimista e auditoria
-- ----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.bump_version_and_audit()
RETURNS trigger
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
BEGIN
  IF TG_OP = 'INSERT' THEN
    NEW.version := coalesce(NEW.version, 1);
    NEW.created_at := coalesce(NEW.created_at, now());
    NEW.updated_at := coalesce(NEW.updated_at, now());
    NEW.updated_by := coalesce(auth.uid(), NEW.updated_by);
  ELSE
    NEW.version := OLD.version + 1;
    NEW.updated_at := now();
    NEW.updated_by := coalesce(auth.uid(), OLD.updated_by);
  END IF;
  RETURN NEW;
END;
$$;

-- ----------------------------------------------------------------------------
-- 4. Tabelas de Domínio (preservando IDs legados, datas e relacionamentos)
-- ----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.areas (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  legacy_id text UNIQUE,
  nome text NOT NULL,
  construtora text NOT NULL DEFAULT 'Sem construtora',
  link_localizacao text NOT NULL DEFAULT '',
  rnl2_coluna_a text NOT NULL DEFAULT '',
  nome_normalizado text GENERATED ALWAYS AS (public.normalize_area(nome)) STORED,
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

ALTER TABLE public.areas
  ADD COLUMN IF NOT EXISTS link_localizacao text NOT NULL DEFAULT '';
ALTER TABLE public.areas
  ADD COLUMN IF NOT EXISTS rnl2_coluna_a text NOT NULL DEFAULT '';

CREATE UNIQUE INDEX IF NOT EXISTS uq_areas_nome_normalizado
  ON public.areas (nome_normalizado);

DROP TRIGGER IF EXISTS trg_areas_audit ON public.areas;
CREATE TRIGGER trg_areas_audit
  BEFORE INSERT OR UPDATE ON public.areas
  FOR EACH ROW EXECUTE FUNCTION public.bump_version_and_audit();

CREATE TABLE IF NOT EXISTS public.poligonais (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  legacy_id text UNIQUE,
  area_id uuid NOT NULL REFERENCES public.areas(id) ON DELETE CASCADE,
  localizacao text NOT NULL,
  poligonal text NOT NULL,
  poligonal_normalizada text GENERATED ALWAYS AS (public.normalize_text(poligonal)) STORED,
  qtd_selos_previstos integer CHECK (qtd_selos_previstos IS NULL OR qtd_selos_previstos >= 0),
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

ALTER TABLE public.poligonais
  ADD COLUMN IF NOT EXISTS qtd_selos_previstos integer;

CREATE UNIQUE INDEX IF NOT EXISTS uq_poligonais_area_poly
  ON public.poligonais (area_id, poligonal_normalizada);

DROP TRIGGER IF EXISTS trg_poligonais_audit ON public.poligonais;
CREATE TRIGGER trg_poligonais_audit
  BEFORE INSERT OR UPDATE ON public.poligonais
  FOR EACH ROW EXECUTE FUNCTION public.bump_version_and_audit();

CREATE TABLE IF NOT EXISTS public.selos (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  legacy_id text UNIQUE,
  area_id uuid REFERENCES public.areas(id) ON DELETE SET NULL,
  numero_selo text NOT NULL,
  numero_selo_normalizado text GENERATED ALWAYS AS (public.normalize_seal(numero_selo)) STORED,
  localizacao text NOT NULL,
  localizacao_normalizada text GENERATED ALWAYS AS (public.normalize_area(localizacao)) STORED,
  poligonal text NOT NULL,
  poligonal_normalizada text GENERATED ALWAYS AS (public.normalize_text(poligonal)) STORED,
  data_inicio date NOT NULL,
  data_fim date,
  status text NOT NULL DEFAULT 'em_andamento' CHECK (status IN ('em_andamento', 'finalizado')),
  pendencia text NOT NULL DEFAULT '',
  laudo_pdf_url text,
  deleted_at timestamptz,
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

ALTER TABLE public.selos
  ADD COLUMN IF NOT EXISTS laudo_pdf_url text;

CREATE UNIQUE INDEX IF NOT EXISTS uq_selos_abertos
  ON public.selos (localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado)
  WHERE status = 'em_andamento' AND deleted_at IS NULL;

CREATE INDEX IF NOT EXISTS idx_selos_status_data_fim
  ON public.selos (status, data_fim) WHERE deleted_at IS NULL;

CREATE INDEX IF NOT EXISTS idx_selos_loc_poly
  ON public.selos (localizacao_normalizada, poligonal_normalizada) WHERE deleted_at IS NULL;

DROP TRIGGER IF EXISTS trg_selos_audit ON public.selos;
CREATE TRIGGER trg_selos_audit
  BEFORE INSERT OR UPDATE ON public.selos
  FOR EACH ROW EXECUTE FUNCTION public.bump_version_and_audit();

CREATE TABLE IF NOT EXISTS public.visitorias (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  legacy_id text UNIQUE,
  area_id uuid REFERENCES public.areas(id) ON DELETE SET NULL,
  localizacao text NOT NULL,
  localizacao_normalizada text GENERATED ALWAYS AS (public.normalize_area(localizacao)) STORED,
  poligonal text NOT NULL,
  poligonal_normalizada text GENERATED ALWAYS AS (public.normalize_text(poligonal)) STORED,
  efetivo integer NOT NULL CHECK (efetivo BETWEEN 1 AND 999),
  data_visitoria date NOT NULL,
  deleted_at timestamptz,
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

CREATE INDEX IF NOT EXISTS idx_visitorias_data
  ON public.visitorias (data_visitoria) WHERE deleted_at IS NULL;

DROP TRIGGER IF EXISTS trg_visitorias_audit ON public.visitorias;
CREATE TRIGGER trg_visitorias_audit
  BEFORE INSERT OR UPDATE ON public.visitorias
  FOR EACH ROW EXECUTE FUNCTION public.bump_version_and_audit();

CREATE TABLE IF NOT EXISTS public.servicos_selos (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  legacy_row_number integer UNIQUE,
  selo_id uuid REFERENCES public.selos(id) ON DELETE SET NULL,
  chave_concatenada text NOT NULL DEFAULT '',
  coluna_g text NOT NULL DEFAULT '',
  poligonal_tratada text NOT NULL DEFAULT '',
  poligonal_normalizada text GENERATED ALWAYS AS (public.normalize_text(poligonal_tratada)) STORED,
  localizacao_tratada text NOT NULL DEFAULT '',
  localizacao_normalizada text GENERATED ALWAYS AS (public.normalize_area(localizacao_tratada)) STORED,
  proprietario text NOT NULL DEFAULT '',
  proprietario_coluna text NOT NULL DEFAULT '',
  coluna_i text NOT NULL DEFAULT '',
  coluna_j text NOT NULL DEFAULT '',
  selo_concatenado text NOT NULL DEFAULT '',
  selo_normalizado text GENERATED ALWAYS AS (public.normalize_seal(selo_concatenado)) STORED,
  col_m_titulo text NOT NULL DEFAULT 'Tipo de serviço',
  col_m_valor text NOT NULL DEFAULT '',
  col_o_titulo text NOT NULL DEFAULT 'Serviço',
  col_o_valor text NOT NULL DEFAULT '',
  col_p_titulo text NOT NULL DEFAULT 'Qtd',
  col_p_valor text NOT NULL DEFAULT '',
  col_q_titulo text NOT NULL DEFAULT 'Total',
  col_q_valor text NOT NULL DEFAULT '',
  col_s_titulo text NOT NULL DEFAULT 'Valor total',
  col_s_valor text NOT NULL DEFAULT '',
  col_w_titulo text NOT NULL DEFAULT 'Valor final',
  col_w_valor text NOT NULL DEFAULT '',
  valor_original numeric(14, 2),
  valor_final numeric(14, 2),
  adicao numeric(12, 2) NOT NULL DEFAULT 0,
  adicao_titulo text NOT NULL DEFAULT 'Adição',
  supressao numeric(12, 2) NOT NULL DEFAULT 0,
  supressao_titulo text NOT NULL DEFAULT 'Supressão',
  data_registro text NOT NULL DEFAULT '',
  log_registro text NOT NULL DEFAULT '',
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS col_s_titulo text NOT NULL DEFAULT 'Valor total';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS col_s_valor text NOT NULL DEFAULT '';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS valor_original numeric(14, 2);
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS col_w_titulo text NOT NULL DEFAULT 'Valor final';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS col_w_valor text NOT NULL DEFAULT '';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS valor_final numeric(14, 2);
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS laudo text NOT NULL DEFAULT '';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS item_numero text NOT NULL DEFAULT '';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS codigo_sinapi text NOT NULL DEFAULT '';
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS preco_unitario numeric(14, 4);
ALTER TABLE public.servicos_selos
  ADD COLUMN IF NOT EXISTS import_hash text;

CREATE UNIQUE INDEX IF NOT EXISTS uq_servicos_selos_import_hash_full
  ON public.servicos_selos (import_hash);
DROP INDEX IF EXISTS public.uq_servicos_selos_import_hash;

CREATE INDEX IF NOT EXISTS idx_servicos_selos_busca
  ON public.servicos_selos (localizacao_normalizada, poligonal_normalizada, selo_normalizado);

DROP TRIGGER IF EXISTS trg_servicos_selos_audit ON public.servicos_selos;
CREATE TRIGGER trg_servicos_selos_audit
  BEFORE INSERT OR UPDATE ON public.servicos_selos
  FOR EACH ROW EXECUTE FUNCTION public.bump_version_and_audit();

-- Cadastro enxuto de Morador + CPF + Título do PDF por selo (alimentado pelo upload de Excel e catalogação de PDFs)
CREATE TABLE IF NOT EXISTS public.moradores_cpf (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  selo_id uuid REFERENCES public.selos(id) ON DELETE SET NULL,
  localizacao text NOT NULL,
  localizacao_normalizada text GENERATED ALWAYS AS (public.normalize_area(localizacao)) STORED,
  poligonal text NOT NULL DEFAULT '',
  poligonal_normalizada text GENERATED ALWAYS AS (public.normalize_text(poligonal)) STORED,
  numero_selo text NOT NULL,
  numero_selo_normalizado text GENERATED ALWAYS AS (public.normalize_seal(numero_selo)) STORED,
  proprietario text NOT NULL DEFAULT '',
  cpf text NOT NULL DEFAULT '',
  cpf_digits text NOT NULL DEFAULT '',
  chave_unica text NOT NULL UNIQUE,
  pdf_titulo text NOT NULL DEFAULT '',
  pdf_titulo_base text NOT NULL DEFAULT '',
  pdf_url text NOT NULL DEFAULT '',
  origem text NOT NULL DEFAULT 'excel',
  version integer NOT NULL DEFAULT 1,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

ALTER TABLE public.moradores_cpf ADD COLUMN IF NOT EXISTS pdf_titulo text NOT NULL DEFAULT '';
ALTER TABLE public.moradores_cpf ADD COLUMN IF NOT EXISTS pdf_titulo_base text NOT NULL DEFAULT '';
ALTER TABLE public.moradores_cpf ADD COLUMN IF NOT EXISTS pdf_url text NOT NULL DEFAULT '';

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_digits
  ON public.moradores_cpf (cpf_digits) WHERE cpf_digits <> '';

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_busca
  ON public.moradores_cpf (localizacao_normalizada, poligonal_normalizada, numero_selo_normalizado);

CREATE INDEX IF NOT EXISTS idx_moradores_cpf_pdf_titulo_base
  ON public.moradores_cpf (pdf_titulo_base) WHERE pdf_titulo_base <> '';

DROP TRIGGER IF EXISTS trg_moradores_cpf_audit ON public.moradores_cpf;
CREATE TRIGGER trg_moradores_cpf_audit
  BEFORE INSERT OR UPDATE ON public.moradores_cpf
  FOR EACH ROW EXECUTE FUNCTION public.bump_version_and_audit();

-- ----------------------------------------------------------------------------
-- 5. Log de idempotência para operações offline (UUID client_op_id)
-- ----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.sync_operacoes_log (
  client_op_id uuid PRIMARY KEY,
  user_id uuid NOT NULL REFERENCES auth.users(id) ON DELETE CASCADE,
  op_type text NOT NULL,
  entity_type text NOT NULL,
  entity_id uuid,
  request_payload jsonb NOT NULL DEFAULT '{}'::jsonb,
  response_payload jsonb NOT NULL DEFAULT '{}'::jsonb,
  created_at timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_sync_operacoes_user_created
  ON public.sync_operacoes_log (user_id, created_at DESC);

-- ----------------------------------------------------------------------------
-- 5a. Histórico auditável de adições e supressões de campo
-- ----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.servicos_medicoes_historico (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  servico_id uuid REFERENCES public.servicos_selos(id) ON DELETE SET NULL,
  selo_id uuid REFERENCES public.selos(id) ON DELETE SET NULL,
  client_op_id uuid UNIQUE,
  origem text NOT NULL DEFAULT 'campo_app'
    CHECK (origem IN ('campo_app', 'criacao_app', 'preservacao_excel', 'revisao_excel', 'ajuste_manual')),
  responsavel text NOT NULL DEFAULT '',
  adicao_anterior numeric(12, 2) NOT NULL DEFAULT 0,
  adicao_nova numeric(12, 2) NOT NULL DEFAULT 0,
  adicao_delta numeric(12, 2) NOT NULL DEFAULT 0,
  supressao_anterior numeric(12, 2) NOT NULL DEFAULT 0,
  supressao_nova numeric(12, 2) NOT NULL DEFAULT 0,
  supressao_delta numeric(12, 2) NOT NULL DEFAULT 0,
  observacao text NOT NULL DEFAULT '',
  user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_medicoes_hist_servico
  ON public.servicos_medicoes_historico (servico_id, created_at DESC);

CREATE INDEX IF NOT EXISTS idx_medicoes_hist_selo
  ON public.servicos_medicoes_historico (selo_id, created_at DESC);

-- ----------------------------------------------------------------------------
-- 5b. Configurações compartilhadas do app (ex.: URL /exec do Google Sheets)
-- ----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.configuracoes_app (
  key text PRIMARY KEY,
  value text NOT NULL DEFAULT '',
  updated_at timestamptz NOT NULL DEFAULT now(),
  updated_by uuid REFERENCES auth.users(id) ON DELETE SET NULL
);

CREATE OR REPLACE FUNCTION public.touch_configuracoes_app()
RETURNS trigger
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
BEGIN
  NEW.updated_at := now();
  NEW.updated_by := coalesce(auth.uid(), NEW.updated_by);
  RETURN NEW;
END;
$$;

DROP TRIGGER IF EXISTS trg_configuracoes_app_audit ON public.configuracoes_app;
CREATE TRIGGER trg_configuracoes_app_audit
  BEFORE INSERT OR UPDATE ON public.configuracoes_app
  FOR EACH ROW EXECUTE FUNCTION public.touch_configuracoes_app();

-- ----------------------------------------------------------------------------
-- 6. Row Level Security (RLS)
-- ----------------------------------------------------------------------------
ALTER TABLE public.perfis_usuarios ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.areas ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.poligonais ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.selos ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.visitorias ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.servicos_selos ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.moradores_cpf ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.sync_operacoes_log ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.servicos_medicoes_historico ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.configuracoes_app ENABLE ROW LEVEL SECURITY;

-- perfis_usuarios
DROP POLICY IF EXISTS perfis_select_own_or_admin ON public.perfis_usuarios;
CREATE POLICY perfis_select_own_or_admin ON public.perfis_usuarios
  FOR SELECT USING (id = auth.uid() OR public.is_admin());

DROP POLICY IF EXISTS perfis_update_admin ON public.perfis_usuarios;
CREATE POLICY perfis_update_admin ON public.perfis_usuarios
  FOR UPDATE USING (public.is_admin())
  WITH CHECK (public.is_admin());

-- areas
DROP POLICY IF EXISTS areas_select_operator ON public.areas;
CREATE POLICY areas_select_operator ON public.areas
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS areas_insert_operator ON public.areas;
CREATE POLICY areas_insert_operator ON public.areas
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS areas_update_admin ON public.areas;
CREATE POLICY areas_update_admin ON public.areas
  FOR UPDATE USING (public.is_admin())
  WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS areas_delete_admin ON public.areas;
CREATE POLICY areas_delete_admin ON public.areas
  FOR DELETE USING (public.is_admin());

-- poligonais
DROP POLICY IF EXISTS poligonais_select_operator ON public.poligonais;
CREATE POLICY poligonais_select_operator ON public.poligonais
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS poligonais_insert_operator ON public.poligonais;
CREATE POLICY poligonais_insert_operator ON public.poligonais
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS poligonais_update_admin ON public.poligonais;
CREATE POLICY poligonais_update_admin ON public.poligonais
  FOR UPDATE USING (public.is_admin())
  WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS poligonais_delete_admin ON public.poligonais;
CREATE POLICY poligonais_delete_admin ON public.poligonais
  FOR DELETE USING (public.is_admin());

-- selos
DROP POLICY IF EXISTS selos_select_operator ON public.selos;
CREATE POLICY selos_select_operator ON public.selos
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS selos_insert_operator ON public.selos;
CREATE POLICY selos_insert_operator ON public.selos
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS selos_update_operator ON public.selos;
CREATE POLICY selos_update_operator ON public.selos
  FOR UPDATE USING (public.is_active_operator())
  WITH CHECK (
    public.is_active_operator()
    AND (deleted_at IS NULL OR public.is_admin())
  );

DROP POLICY IF EXISTS selos_delete_admin ON public.selos;
CREATE POLICY selos_delete_admin ON public.selos
  FOR DELETE USING (public.is_admin());

-- visitorias
DROP POLICY IF EXISTS visitorias_select_operator ON public.visitorias;
CREATE POLICY visitorias_select_operator ON public.visitorias
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS visitorias_insert_operator ON public.visitorias;
CREATE POLICY visitorias_insert_operator ON public.visitorias
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS visitorias_update_operator ON public.visitorias;
CREATE POLICY visitorias_update_operator ON public.visitorias
  FOR UPDATE USING (public.is_active_operator())
  WITH CHECK (
    public.is_active_operator()
    AND (deleted_at IS NULL OR public.is_admin())
  );

DROP POLICY IF EXISTS visitorias_delete_admin ON public.visitorias;
CREATE POLICY visitorias_delete_admin ON public.visitorias
  FOR DELETE USING (public.is_admin());

-- servicos_selos
DROP POLICY IF EXISTS servicos_selos_select_operator ON public.servicos_selos;
CREATE POLICY servicos_selos_select_operator ON public.servicos_selos
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS servicos_selos_insert_admin ON public.servicos_selos;
DROP POLICY IF EXISTS servicos_selos_insert_operator ON public.servicos_selos;
CREATE POLICY servicos_selos_insert_operator ON public.servicos_selos
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS servicos_selos_update_operator ON public.servicos_selos;
CREATE POLICY servicos_selos_update_operator ON public.servicos_selos
  FOR UPDATE USING (public.is_active_operator())
  WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS servicos_selos_delete_admin ON public.servicos_selos;
CREATE POLICY servicos_selos_delete_admin ON public.servicos_selos
  FOR DELETE USING (public.is_admin());

-- moradores_cpf
DROP POLICY IF EXISTS moradores_cpf_select_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_select_operator ON public.moradores_cpf
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_insert_admin ON public.moradores_cpf;
DROP POLICY IF EXISTS moradores_cpf_insert_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_insert_operator ON public.moradores_cpf
  FOR INSERT WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_update_admin ON public.moradores_cpf;
DROP POLICY IF EXISTS moradores_cpf_update_operator ON public.moradores_cpf;
CREATE POLICY moradores_cpf_update_operator ON public.moradores_cpf
  FOR UPDATE USING (public.is_active_operator())
  WITH CHECK (public.is_active_operator());

DROP POLICY IF EXISTS moradores_cpf_delete_admin ON public.moradores_cpf;
CREATE POLICY moradores_cpf_delete_admin ON public.moradores_cpf
  FOR DELETE USING (public.is_admin());

-- sync_operacoes_log
DROP POLICY IF EXISTS sync_log_select_own ON public.sync_operacoes_log;
CREATE POLICY sync_log_select_own ON public.sync_operacoes_log
  FOR SELECT USING (user_id = auth.uid() OR public.is_admin());

DROP POLICY IF EXISTS sync_log_insert_own ON public.sync_operacoes_log;
CREATE POLICY sync_log_insert_own ON public.sync_operacoes_log
  FOR INSERT WITH CHECK (user_id = auth.uid() AND public.is_active_operator());

-- servicos_medicoes_historico (somente inclusão para operadores; exclusão restrita a admin)
DROP POLICY IF EXISTS medicoes_hist_select_operator ON public.servicos_medicoes_historico;
CREATE POLICY medicoes_hist_select_operator ON public.servicos_medicoes_historico
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS medicoes_hist_insert_operator ON public.servicos_medicoes_historico;
CREATE POLICY medicoes_hist_insert_operator ON public.servicos_medicoes_historico
  FOR INSERT WITH CHECK (
    public.is_active_operator()
    AND (user_id IS NULL OR user_id = auth.uid())
  );

DROP POLICY IF EXISTS medicoes_hist_delete_admin ON public.servicos_medicoes_historico;
CREATE POLICY medicoes_hist_delete_admin ON public.servicos_medicoes_historico
  FOR DELETE USING (public.is_admin());

-- configuracoes_app
DROP POLICY IF EXISTS config_select_operator ON public.configuracoes_app;
CREATE POLICY config_select_operator ON public.configuracoes_app
  FOR SELECT USING (public.is_active_operator());

DROP POLICY IF EXISTS config_insert_admin ON public.configuracoes_app;
CREATE POLICY config_insert_admin ON public.configuracoes_app
  FOR INSERT WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS config_update_admin ON public.configuracoes_app;
CREATE POLICY config_update_admin ON public.configuracoes_app
  FOR UPDATE USING (public.is_admin())
  WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS config_delete_admin ON public.configuracoes_app;
CREATE POLICY config_delete_admin ON public.configuracoes_app
  FOR DELETE USING (public.is_admin());

-- ----------------------------------------------------------------------------
-- 7. RPC transacional de sincronização (Idempotência + Controle de Conflitos)
--    SECURITY INVOKER preserva integralmente todas as políticas RLS acima.
-- ----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.sync_aplicar_operacao(
  p_client_op_id uuid,
  p_op_type text,
  p_expected_version integer DEFAULT NULL,
  p_force_overwrite boolean DEFAULT false,
  p_payload jsonb DEFAULT '{}'::jsonb
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY INVOKER
SET search_path = public, pg_temp
AS $$
DECLARE
  v_user_id uuid := auth.uid();
  v_existing_log public.sync_operacoes_log%ROWTYPE;
  v_area public.areas%ROWTYPE;
  v_poly public.poligonais%ROWTYPE;
  v_selo public.selos%ROWTYPE;
  v_vistoria public.visitorias%ROWTYPE;
  v_servico public.servicos_selos%ROWTYPE;
  v_loc text;
  v_poly_txt text;
  v_comp text;
  v_target_id uuid;
  v_data_inicio date;
  v_data_fim date;
  v_pendencia text;
  v_modo text;
  v_prev_adicao numeric(12, 2);
  v_prev_supressao numeric(12, 2);
  v_new_adicao numeric(12, 2);
  v_new_supressao numeric(12, 2);
  v_responsavel text;
  v_data_br text;
  v_log_line text;
  v_numero_selo text;
  v_proprietario text;
  v_tipo_servico text;
  v_desc_servico text;
  v_col_p text;
  v_col_q text;
  v_qtd_previstos integer;
  v_link_loc text;
  v_rnl2_col_a text;
  v_laudo_pdf_url text;
  v_response jsonb;
BEGIN
  IF v_user_id IS NULL OR NOT public.is_active_operator() THEN
    RAISE EXCEPTION 'Usuário não autenticado ou sem permissão ativa.' USING ERRCODE = '42501';
  END IF;

  IF p_client_op_id IS NULL THEN
    RAISE EXCEPTION 'client_op_id obrigatório para idempotência.' USING ERRCODE = '22023';
  END IF;

  -- 1. Idempotência: se já processado anteriormente, retorna ACK armazenado sem duplicar
  SELECT * INTO v_existing_log
  FROM public.sync_operacoes_log
  WHERE client_op_id = p_client_op_id;

  IF FOUND THEN
    RETURN v_existing_log.response_payload || jsonb_build_object('deduplicated', true);
  END IF;

  -- 2. Despacho por tipo de operação
  IF p_op_type = 'criar_cadastro' THEN
    v_loc := trim(coalesce(p_payload ->> 'localizacao', ''));
    v_poly_txt := trim(coalesce(p_payload ->> 'poligonal', ''));
    v_comp := coalesce(nullif(trim(coalesce(p_payload ->> 'construtora', '')), ''), 'Sem construtora');
    v_qtd_previstos := nullif(trim(coalesce(p_payload ->> 'qtd_selos_previstos', '')), '')::integer;
    v_link_loc := trim(coalesce(p_payload ->> 'link_localizacao', ''));
    v_rnl2_col_a := trim(coalesce(p_payload ->> 'rnl2_coluna_a', ''));

    IF v_loc = '' OR v_poly_txt = '' THEN
      RAISE EXCEPTION 'Localização e poligonal são obrigatórias.';
    END IF;
    IF v_qtd_previstos IS NOT NULL AND v_qtd_previstos < 0 THEN
      RAISE EXCEPTION 'Quantidade prevista de selos deve ser maior ou igual a zero.';
    END IF;

    SELECT * INTO v_area
    FROM public.areas
    WHERE nome_normalizado = public.normalize_area(v_loc)
    FOR UPDATE;

    IF FOUND THEN
      IF v_area.construtora <> 'Sem construtora'
         AND public.normalize_text(v_area.construtora) <> public.normalize_text(v_comp) THEN
        RETURN jsonb_build_object(
          'ok', false,
          'status', 'conflict',
          'message', format('A localização %s já está vinculada à construtora %s.', v_area.nome, v_area.construtora),
          'server_record', to_jsonb(v_area),
          'server_version', v_area.version
        );
      END IF;
      IF ((v_area.construtora = 'Sem construtora' AND v_comp <> 'Sem construtora') OR v_link_loc <> '' OR v_rnl2_col_a <> '') AND public.is_admin() THEN
        UPDATE public.areas
        SET construtora = CASE WHEN v_area.construtora = 'Sem construtora' AND v_comp <> 'Sem construtora' THEN v_comp ELSE construtora END,
            link_localizacao = CASE WHEN v_link_loc <> '' THEN v_link_loc ELSE link_localizacao END,
            rnl2_coluna_a = CASE WHEN v_rnl2_col_a <> '' THEN v_rnl2_col_a ELSE rnl2_coluna_a END
        WHERE id = v_area.id
        RETURNING * INTO v_area;
      END IF;
    ELSE
      INSERT INTO public.areas (nome, construtora, link_localizacao, rnl2_coluna_a)
      VALUES (v_loc, v_comp, v_link_loc, v_rnl2_col_a)
      RETURNING * INTO v_area;
    END IF;

    IF public.is_admin() THEN
      INSERT INTO public.poligonais (area_id, localizacao, poligonal, qtd_selos_previstos)
      VALUES (v_area.id, v_area.nome, v_poly_txt, v_qtd_previstos)
      ON CONFLICT (area_id, poligonal_normalizada) DO UPDATE
        SET poligonal = EXCLUDED.poligonal,
            qtd_selos_previstos = COALESCE(EXCLUDED.qtd_selos_previstos, public.poligonais.qtd_selos_previstos)
      RETURNING * INTO v_poly;
    ELSE
      INSERT INTO public.poligonais (area_id, localizacao, poligonal, qtd_selos_previstos)
      VALUES (v_area.id, v_area.nome, v_poly_txt, v_qtd_previstos)
      ON CONFLICT (area_id, poligonal_normalizada) DO NOTHING
      RETURNING * INTO v_poly;

      IF NOT FOUND THEN
        SELECT * INTO v_poly
        FROM public.poligonais
        WHERE area_id = v_area.id
          AND poligonal_normalizada = public.normalize_text(v_poly_txt)
        LIMIT 1;
      END IF;
    END IF;

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'area',
      'entity_id', v_area.id,
      'area', to_jsonb(v_area),
      'poligonal', to_jsonb(v_poly),
      'version', v_area.version
    );

  ELSIF p_op_type = 'editar_cadastro' THEN
    IF NOT public.is_admin() THEN
      RAISE EXCEPTION 'Apenas administradores podem editar cadastros de localização.' USING ERRCODE = '42501';
    END IF;

    v_target_id := nullif(p_payload ->> 'area_id', '')::uuid;
    v_loc := trim(coalesce(p_payload ->> 'localizacao', ''));
    v_poly_txt := trim(coalesce(p_payload ->> 'poligonal', ''));
    v_comp := trim(coalesce(p_payload ->> 'construtora', 'Sem construtora'));
    v_qtd_previstos := nullif(trim(coalesce(p_payload ->> 'qtd_selos_previstos', '')), '')::integer;
    v_link_loc := trim(coalesce(p_payload ->> 'link_localizacao', ''));
    v_rnl2_col_a := trim(coalesce(p_payload ->> 'rnl2_coluna_a', ''));

    IF v_qtd_previstos IS NOT NULL AND v_qtd_previstos < 0 THEN
      RAISE EXCEPTION 'Quantidade prevista de selos deve ser maior ou igual a zero.';
    END IF;

    SELECT * INTO v_area FROM public.areas WHERE id = v_target_id FOR UPDATE;
    IF NOT FOUND THEN
      RAISE EXCEPTION 'Cadastro de localização não encontrado.';
    END IF;

    IF p_expected_version IS NOT NULL AND v_area.version <> p_expected_version AND NOT p_force_overwrite THEN
      RETURN jsonb_build_object(
        'ok', false,
        'status', 'conflict',
        'message', 'Este cadastro foi alterado por outro usuário no servidor.',
        'server_record', to_jsonb(v_area),
        'server_version', v_area.version
      );
    END IF;

    UPDATE public.areas
    SET nome = v_loc,
        construtora = v_comp,
        link_localizacao = CASE
          WHEN p_payload ? 'link_localizacao' THEN v_link_loc
          ELSE link_localizacao
        END,
        rnl2_coluna_a = CASE
          WHEN p_payload ? 'rnl2_coluna_a' THEN v_rnl2_col_a
          ELSE rnl2_coluna_a
        END
    WHERE id = v_area.id
    RETURNING * INTO v_area;

    UPDATE public.poligonais
    SET localizacao = v_area.nome,
        poligonal = CASE
          WHEN poligonal_normalizada = public.normalize_text(coalesce(p_payload ->> 'poligonal_original', ''))
          THEN v_poly_txt
          ELSE poligonal
        END,
        qtd_selos_previstos = CASE
          WHEN poligonal_normalizada = public.normalize_text(coalesce(p_payload ->> 'poligonal_original', ''))
            AND (p_payload ? 'qtd_selos_previstos')
          THEN v_qtd_previstos
          ELSE qtd_selos_previstos
        END
    WHERE area_id = v_area.id;

    SELECT * INTO v_poly
    FROM public.poligonais
    WHERE area_id = v_area.id
      AND poligonal_normalizada = public.normalize_text(v_poly_txt)
    LIMIT 1;

    UPDATE public.selos
    SET localizacao = v_area.nome,
        poligonal = CASE
          WHEN poligonal_normalizada = public.normalize_text(coalesce(p_payload ->> 'poligonal_original', ''))
          THEN v_poly_txt
          ELSE poligonal
        END
    WHERE area_id = v_area.id
       OR localizacao_normalizada = public.normalize_area(coalesce(p_payload ->> 'localizacao_original', ''));

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'area',
      'entity_id', v_area.id,
      'area', to_jsonb(v_area),
      'poligonal', to_jsonb(v_poly),
      'version', v_area.version
    );

  ELSIF p_op_type = 'registrar_vistoria' THEN
    v_loc := trim(coalesce(p_payload ->> 'localizacao', ''));
    v_poly_txt := trim(coalesce(p_payload ->> 'poligonal', ''));

    SELECT * INTO v_area
    FROM public.areas
    WHERE nome_normalizado = public.normalize_area(v_loc)
    LIMIT 1;

    INSERT INTO public.visitorias (
      id,
      area_id,
      localizacao,
      poligonal,
      efetivo,
      data_visitoria
    )
    VALUES (
      coalesce(nullif(p_payload ->> 'id', '')::uuid, gen_random_uuid()),
      v_area.id,
      coalesce(v_area.nome, v_loc),
      v_poly_txt,
      (p_payload ->> 'efetivo')::integer,
      (p_payload ->> 'data_visitoria')::date
    )
    RETURNING * INTO v_vistoria;

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'vistoria',
      'entity_id', v_vistoria.id,
      'vistoria', to_jsonb(v_vistoria),
      'version', v_vistoria.version
    );

  ELSIF p_op_type = 'criar_selo' THEN
    v_loc := trim(coalesce(p_payload ->> 'localizacao', ''));
    v_poly_txt := trim(coalesce(p_payload ->> 'poligonal', ''));

    SELECT * INTO v_selo
    FROM public.selos
    WHERE deleted_at IS NULL
      AND status = 'em_andamento'
      AND localizacao_normalizada = public.normalize_area(v_loc)
      AND poligonal_normalizada = public.normalize_text(v_poly_txt)
      AND numero_selo_normalizado = public.normalize_seal(coalesce(p_payload ->> 'numero_selo', ''))
    LIMIT 1;

    IF FOUND THEN
      RETURN jsonb_build_object(
        'ok', false,
        'status', 'conflict',
        'message', format('O selo %s já está em andamento em %s (%s).', v_selo.numero_selo, v_selo.localizacao, v_selo.poligonal),
        'server_record', to_jsonb(v_selo),
        'server_version', v_selo.version
      );
    END IF;

    SELECT * INTO v_area
    FROM public.areas
    WHERE nome_normalizado = public.normalize_area(v_loc)
    LIMIT 1;

    INSERT INTO public.selos (
      id,
      area_id,
      numero_selo,
      localizacao,
      poligonal,
      data_inicio,
      data_fim,
      status,
      pendencia
    )
    VALUES (
      coalesce(nullif(p_payload ->> 'id', '')::uuid, gen_random_uuid()),
      v_area.id,
      trim(coalesce(p_payload ->> 'numero_selo', '')),
      coalesce(v_area.nome, v_loc),
      v_poly_txt,
      (p_payload ->> 'data_inicio')::date,
      NULL,
      'em_andamento',
      ''
    )
    RETURNING * INTO v_selo;

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'selo',
      'entity_id', v_selo.id,
      'selo', to_jsonb(v_selo),
      'version', v_selo.version
    );

  ELSIF p_op_type = 'atualizar_selo' THEN
    v_target_id := (p_payload ->> 'id')::uuid;
    SELECT * INTO v_selo
    FROM public.selos
    WHERE id = v_target_id AND deleted_at IS NULL
    FOR UPDATE;

    IF NOT FOUND THEN
      RETURN jsonb_build_object(
        'ok', false,
        'status', 'conflict',
        'message', 'Este selo não existe mais no servidor (pode ter sido excluído).',
        'server_record', NULL,
        'server_version', NULL
      );
    END IF;

    IF p_expected_version IS NOT NULL AND v_selo.version <> p_expected_version AND NOT p_force_overwrite THEN
      RETURN jsonb_build_object(
        'ok', false,
        'status', 'conflict',
        'message', format('O selo %s foi alterado no servidor (v%s vs sua base v%s).', v_selo.numero_selo, v_selo.version, p_expected_version),
        'server_record', to_jsonb(v_selo),
        'server_version', v_selo.version
      );
    END IF;

    v_data_inicio := coalesce(nullif(p_payload ->> 'data_inicio', '')::date, v_selo.data_inicio);
    v_data_fim := nullif(p_payload ->> 'data_fim', '')::date;
    v_pendencia := coalesce(p_payload ->> 'pendencia', v_selo.pendencia);
    v_laudo_pdf_url := nullif(trim(coalesce(p_payload ->> 'laudo_pdf_url', '')), '');

    UPDATE public.selos
    SET data_inicio = v_data_inicio,
        data_fim = v_data_fim,
        status = CASE WHEN v_data_fim IS NOT NULL THEN 'finalizado' ELSE 'em_andamento' END,
        pendencia = v_pendencia,
        laudo_pdf_url = CASE
          WHEN p_payload ? 'laudo_pdf_url' THEN v_laudo_pdf_url
          ELSE laudo_pdf_url
        END
    WHERE id = v_selo.id
    RETURNING * INTO v_selo;

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'selo',
      'entity_id', v_selo.id,
      'selo', to_jsonb(v_selo),
      'version', v_selo.version
    );

  ELSIF p_op_type = 'excluir_selo' THEN
    IF NOT public.is_admin() THEN
      RAISE EXCEPTION 'Apenas administradores podem excluir selos.' USING ERRCODE = '42501';
    END IF;

    v_target_id := (p_payload ->> 'id')::uuid;
    SELECT * INTO v_selo
    FROM public.selos
    WHERE id = v_target_id AND deleted_at IS NULL
    FOR UPDATE;

    IF NOT FOUND THEN
      v_response := jsonb_build_object(
        'ok', true,
        'status', 'applied',
        'entity_type', 'selo',
        'entity_id', v_target_id,
        'already_deleted', true
      );
    ELSE
      IF p_expected_version IS NOT NULL AND v_selo.version <> p_expected_version AND NOT p_force_overwrite THEN
        RETURN jsonb_build_object(
          'ok', false,
          'status', 'conflict',
          'message', format('O selo %s foi alterado no servidor antes da exclusão.', v_selo.numero_selo),
          'server_record', to_jsonb(v_selo),
          'server_version', v_selo.version
        );
      END IF;

      UPDATE public.selos
      SET deleted_at = now()
      WHERE id = v_selo.id
      RETURNING * INTO v_selo;

      v_response := jsonb_build_object(
        'ok', true,
        'status', 'applied',
        'entity_type', 'selo',
        'entity_id', v_selo.id,
        'version', v_selo.version
      );
    END IF;

  ELSIF p_op_type = 'atualizar_servico_selo' THEN
    v_target_id := (p_payload ->> 'id')::uuid;
    v_modo := coalesce(p_payload ->> 'modo', 'somar');
    v_responsavel := trim(coalesce(p_payload ->> 'responsavel', ''));

    IF v_responsavel = '' THEN
      RAISE EXCEPTION 'Responsável obrigatório para registrar o log.';
    END IF;

    SELECT * INTO v_servico
    FROM public.servicos_selos
    WHERE id = v_target_id
    FOR UPDATE;

    IF NOT FOUND THEN
      RETURN jsonb_build_object(
        'ok', false,
        'status', 'conflict',
        'message', 'Registro de serviço não encontrado no servidor.',
        'server_record', NULL,
        'server_version', NULL
      );
    END IF;

    IF p_expected_version IS NOT NULL AND v_servico.version <> p_expected_version AND NOT p_force_overwrite THEN
      RETURN jsonb_build_object(
        'ok', false,
        'status', 'conflict',
        'message', format('Este item de serviço foi alterado no servidor (v%s vs v%s).', v_servico.version, p_expected_version),
        'server_record', to_jsonb(v_servico),
        'server_version', v_servico.version
      );
    END IF;

    v_prev_adicao := coalesce(v_servico.adicao, 0);
    v_prev_supressao := coalesce(v_servico.supressao, 0);

    IF v_modo = 'somar' THEN
      v_new_adicao := round(v_prev_adicao + coalesce((p_payload ->> 'adicaoDelta')::numeric, 0), 2);
      v_new_supressao := round(v_prev_supressao + coalesce((p_payload ->> 'supressaoDelta')::numeric, 0), 2);
    ELSE
      v_new_adicao := coalesce((p_payload ->> 'adicaoValor')::numeric, v_prev_adicao, 0);
      v_new_supressao := coalesce((p_payload ->> 'supressaoValor')::numeric, v_prev_supressao, 0);
    END IF;

    v_data_br := to_char(timezone('America/Sao_Paulo', now()), 'DD/MM/YYYY');
    v_log_line := format(
      '%s | %s | Adição: %s | Supressão: %s',
      to_char(timezone('America/Sao_Paulo', now()), 'DD/MM/YYYY HH24:MI'),
      v_responsavel,
      v_new_adicao,
      v_new_supressao
    );

    UPDATE public.servicos_selos
    SET adicao = v_new_adicao,
        supressao = v_new_supressao,
        data_registro = v_data_br,
        log_registro = CASE
          WHEN coalesce(trim(log_registro), '') = '' THEN v_log_line
          ELSE v_log_line || E'\n' || log_registro
        END
    WHERE id = v_servico.id
    RETURNING * INTO v_servico;

    INSERT INTO public.servicos_medicoes_historico (
      servico_id,
      selo_id,
      client_op_id,
      origem,
      responsavel,
      adicao_anterior,
      adicao_nova,
      adicao_delta,
      supressao_anterior,
      supressao_nova,
      supressao_delta,
      observacao,
      user_id
    )
    VALUES (
      v_servico.id,
      v_servico.selo_id,
      p_client_op_id,
      'campo_app',
      v_responsavel,
      v_prev_adicao,
      v_new_adicao,
      round(v_new_adicao - v_prev_adicao, 2),
      v_prev_supressao,
      v_new_supressao,
      round(v_new_supressao - v_prev_supressao, 2),
      format('Modo: %s', v_modo),
      v_user_id
    )
    ON CONFLICT (client_op_id) DO NOTHING;

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'servico_selo',
      'entity_id', v_servico.id,
      'servico_selo', to_jsonb(v_servico),
      'version', v_servico.version
    );

  ELSIF p_op_type = 'criar_servico_selo' THEN
    v_loc := trim(coalesce(p_payload ->> 'localizacao', ''));
    v_poly_txt := trim(coalesce(p_payload ->> 'poligonal', ''));
    v_numero_selo := trim(coalesce(p_payload ->> 'numero_selo', ''));
    v_proprietario := trim(coalesce(p_payload ->> 'proprietario', ''));
    v_tipo_servico := coalesce(nullif(trim(coalesce(p_payload ->> 'tipo_servico', '')), ''), 'SERVIÇO EXTRA');
    v_desc_servico := trim(coalesce(p_payload ->> 'servico', ''));
    v_col_p := trim(coalesce(p_payload ->> 'quantidade', ''));
    v_col_q := trim(coalesce(p_payload ->> 'total', ''));
    v_responsavel := trim(coalesce(p_payload ->> 'responsavel', ''));
    v_new_adicao := round(coalesce((p_payload ->> 'adicao')::numeric, 0), 2);
    v_new_supressao := round(coalesce((p_payload ->> 'supressao')::numeric, 0), 2);

    IF v_loc = '' OR v_poly_txt = '' OR v_numero_selo = '' OR v_desc_servico = '' THEN
      RAISE EXCEPTION 'Localização, poligonal, selo e descrição do serviço são obrigatórios.';
    END IF;
    IF v_responsavel = '' THEN
      RAISE EXCEPTION 'Responsável obrigatório para registrar o log.';
    END IF;

    SELECT * INTO v_selo
    FROM public.selos
    WHERE deleted_at IS NULL
      AND localizacao_normalizada = public.normalize_area(v_loc)
      AND poligonal_normalizada = public.normalize_text(v_poly_txt)
      AND numero_selo_normalizado = public.normalize_seal(v_numero_selo)
    ORDER BY created_at DESC
    LIMIT 1;

    v_data_br := to_char(timezone('America/Sao_Paulo', now()), 'DD/MM/YYYY');
    v_log_line := format(
      '%s | %s | Serviço incluído no app | Adição: %s | Supressão: %s',
      to_char(timezone('America/Sao_Paulo', now()), 'DD/MM/YYYY HH24:MI'),
      v_responsavel,
      v_new_adicao,
      v_new_supressao
    );

    INSERT INTO public.servicos_selos (
      id,
      legacy_row_number,
      selo_id,
      chave_concatenada,
      coluna_g,
      poligonal_tratada,
      localizacao_tratada,
      proprietario,
      proprietario_coluna,
      coluna_i,
      coluna_j,
      selo_concatenado,
      col_m_titulo,
      col_m_valor,
      col_o_titulo,
      col_o_valor,
      col_p_titulo,
      col_p_valor,
      col_q_titulo,
      col_q_valor,
      adicao,
      adicao_titulo,
      supressao,
      supressao_titulo,
      data_registro,
      log_registro
    )
    VALUES (
      coalesce(nullif(p_payload ->> 'id', '')::uuid, gen_random_uuid()),
      NULL,
      v_selo.id,
      format('%s|%s|%s', v_loc, v_poly_txt, v_numero_selo),
      format('%s - %s', v_poly_txt, v_loc),
      v_poly_txt,
      v_loc,
      v_proprietario,
      'APP',
      v_numero_selo,
      '',
      v_numero_selo,
      'Tipo de serviço',
      v_tipo_servico,
      'Serviço',
      v_desc_servico,
      'Qtd',
      coalesce(nullif(v_col_p, ''), '0'),
      'Total',
      coalesce(nullif(v_col_q, ''), '0'),
      v_new_adicao,
      'Adição',
      v_new_supressao,
      'Supressão',
      v_data_br,
      v_log_line
    )
    RETURNING * INTO v_servico;

    IF v_new_adicao <> 0 OR v_new_supressao <> 0 THEN
      INSERT INTO public.servicos_medicoes_historico (
        servico_id,
        selo_id,
        client_op_id,
        origem,
        responsavel,
        adicao_anterior,
        adicao_nova,
        adicao_delta,
        supressao_anterior,
        supressao_nova,
        supressao_delta,
        observacao,
        user_id
      )
      VALUES (
        v_servico.id,
        v_servico.selo_id,
        p_client_op_id,
        'criacao_app',
        v_responsavel,
        0,
        v_new_adicao,
        v_new_adicao,
        0,
        v_new_supressao,
        v_new_supressao,
        'Serviço incluído no app',
        v_user_id
      )
      ON CONFLICT (client_op_id) DO NOTHING;
    END IF;

    v_response := jsonb_build_object(
      'ok', true,
      'status', 'applied',
      'entity_type', 'servico_selo',
      'entity_id', v_servico.id,
      'servico_selo', to_jsonb(v_servico),
      'version', v_servico.version
    );

  ELSE
    RAISE EXCEPTION 'Operação desconhecida: %', p_op_type;
  END IF;

  INSERT INTO public.sync_operacoes_log (
    client_op_id,
    user_id,
    op_type,
    entity_type,
    entity_id,
    request_payload,
    response_payload
  )
  VALUES (
    p_client_op_id,
    v_user_id,
    p_op_type,
    coalesce(v_response ->> 'entity_type', p_op_type),
    nullif(v_response ->> 'entity_id', '')::uuid,
    p_payload,
    v_response
  );

  RETURN v_response;
END;
$$;

-- ----------------------------------------------------------------------------
-- 7a. RPC transacional atômica para importação/substituição Excel em lote
--     SECURITY INVOKER preserva integralmente todas as políticas RLS.
--     Em qualquer conflito de versão ou erro, toda a operação sofre rollback.
-- ----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.excel_aplicar_lote_servicos(
  p_rows jsonb DEFAULT '[]'::jsonb,
  p_delete_items jsonb DEFAULT '[]'::jsonb,
  p_replace_existing boolean DEFAULT false,
  p_responsavel text DEFAULT '',
  p_history_items jsonb DEFAULT '[]'::jsonb
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY INVOKER
SET search_path = public, pg_temp
AS $$
DECLARE
  v_user_id uuid := auth.uid();
  v_item jsonb;
  v_del jsonb;
  v_hist jsonb;
  v_row_id uuid;
  v_saved_id uuid;
  v_hash text;
  v_del_id uuid;
  v_expected_version integer;
  v_deleted_id uuid;
  v_inserted_ids uuid[] := ARRAY[]::uuid[];
  v_deleted_ids uuid[] := ARRAY[]::uuid[];
  v_upserted_rows jsonb := '[]'::jsonb;
  v_history_count integer := 0;
  v_hist_servico_id uuid;
  v_hist_selo_id uuid;
  v_hist_op_id uuid;
  v_hist_adicao_ant numeric(12, 2);
  v_hist_adicao_nova numeric(12, 2);
  v_hist_sup_ant numeric(12, 2);
  v_hist_sup_nova numeric(12, 2);
BEGIN
  IF v_user_id IS NULL OR NOT public.is_active_operator() THEN
    RAISE EXCEPTION 'Usuário não autenticado ou sem permissão ativa.' USING ERRCODE = '42501';
  END IF;

  IF p_rows IS NULL OR jsonb_typeof(p_rows) <> 'array' THEN
    RAISE EXCEPTION 'p_rows deve ser um array JSON válido.' USING ERRCODE = '22023';
  END IF;

  IF p_delete_items IS NULL OR jsonb_typeof(p_delete_items) <> 'array' THEN
    RAISE EXCEPTION 'p_delete_items deve ser um array JSON válido.' USING ERRCODE = '22023';
  END IF;

  IF (coalesce(p_replace_existing, false) OR jsonb_array_length(p_delete_items) > 0)
     AND NOT public.is_admin() THEN
    RAISE EXCEPTION 'Apenas administradores podem substituir ou excluir registros anteriores.' USING ERRCODE = '42501';
  END IF;

  -- 1. Inserção/atualização idempotente dentro da mesma transação
  FOR v_item IN SELECT value FROM jsonb_array_elements(p_rows)
  LOOP
    v_hash := nullif(trim(coalesce(v_item ->> 'import_hash', '')), '');
    IF v_hash IS NULL THEN
      RAISE EXCEPTION 'import_hash obrigatório para cada linha do lote Excel.' USING ERRCODE = '22023';
    END IF;

    v_row_id := coalesce(nullif(trim(coalesce(v_item ->> 'id', '')), '')::uuid, gen_random_uuid());
    v_saved_id := NULL;

    IF coalesce(p_replace_existing, false) THEN
      INSERT INTO public.servicos_selos (
        id,
        legacy_row_number,
        selo_id,
        chave_concatenada,
        coluna_g,
        poligonal_tratada,
        localizacao_tratada,
        proprietario,
        proprietario_coluna,
        coluna_i,
        coluna_j,
        selo_concatenado,
        col_m_titulo,
        col_m_valor,
        col_o_titulo,
        col_o_valor,
        col_p_titulo,
        col_p_valor,
        col_q_titulo,
        col_q_valor,
        col_s_titulo,
        col_s_valor,
        col_w_titulo,
        col_w_valor,
        valor_original,
        valor_final,
        adicao,
        adicao_titulo,
        supressao,
        supressao_titulo,
        data_registro,
        log_registro,
        laudo,
        item_numero,
        codigo_sinapi,
        preco_unitario,
        import_hash
      )
      VALUES (
        v_row_id,
        NULL,
        nullif(trim(coalesce(v_item ->> 'selo_id', '')), '')::uuid,
        coalesce(v_item ->> 'chave_concatenada', ''),
        coalesce(v_item ->> 'coluna_g', ''),
        coalesce(v_item ->> 'poligonal_tratada', ''),
        coalesce(v_item ->> 'localizacao_tratada', ''),
        coalesce(v_item ->> 'proprietario', ''),
        coalesce(nullif(v_item ->> 'proprietario_coluna', ''), 'C'),
        coalesce(v_item ->> 'coluna_i', ''),
        coalesce(v_item ->> 'coluna_j', ''),
        coalesce(v_item ->> 'selo_concatenado', ''),
        coalesce(nullif(v_item ->> 'col_m_titulo', ''), 'Tipo de serviço'),
        coalesce(v_item ->> 'col_m_valor', ''),
        coalesce(nullif(v_item ->> 'col_o_titulo', ''), 'Serviço'),
        coalesce(v_item ->> 'col_o_valor', ''),
        coalesce(nullif(v_item ->> 'col_p_titulo', ''), 'Unidade medida'),
        coalesce(v_item ->> 'col_p_valor', ''),
        coalesce(nullif(v_item ->> 'col_q_titulo', ''), 'Quantidade'),
        coalesce(v_item ->> 'col_q_valor', ''),
        coalesce(nullif(v_item ->> 'col_s_titulo', ''), 'Valor total'),
        coalesce(v_item ->> 'col_s_valor', ''),
        coalesce(nullif(v_item ->> 'col_w_titulo', ''), 'Valor final'),
        coalesce(v_item ->> 'col_w_valor', ''),
        nullif(trim(coalesce(v_item ->> 'valor_original', '')), '')::numeric(14, 2),
        nullif(trim(coalesce(v_item ->> 'valor_final', '')), '')::numeric(14, 2),
        coalesce(nullif(trim(coalesce(v_item ->> 'adicao', '')), '')::numeric(12, 2), 0),
        coalesce(nullif(v_item ->> 'adicao_titulo', ''), 'Adição'),
        coalesce(nullif(trim(coalesce(v_item ->> 'supressao', '')), '')::numeric(12, 2), 0),
        coalesce(nullif(v_item ->> 'supressao_titulo', ''), 'Supressão'),
        coalesce(v_item ->> 'data_registro', ''),
        coalesce(v_item ->> 'log_registro', ''),
        coalesce(v_item ->> 'laudo', ''),
        coalesce(v_item ->> 'item_numero', ''),
        coalesce(v_item ->> 'codigo_sinapi', ''),
        nullif(trim(coalesce(v_item ->> 'preco_unitario', '')), '')::numeric(14, 4),
        v_hash
      )
      ON CONFLICT (import_hash) DO UPDATE SET
        selo_id = EXCLUDED.selo_id,
        chave_concatenada = EXCLUDED.chave_concatenada,
        coluna_g = EXCLUDED.coluna_g,
        poligonal_tratada = EXCLUDED.poligonal_tratada,
        localizacao_tratada = EXCLUDED.localizacao_tratada,
        proprietario = EXCLUDED.proprietario,
        proprietario_coluna = EXCLUDED.proprietario_coluna,
        coluna_i = EXCLUDED.coluna_i,
        coluna_j = EXCLUDED.coluna_j,
        selo_concatenado = EXCLUDED.selo_concatenado,
        col_m_titulo = EXCLUDED.col_m_titulo,
        col_m_valor = EXCLUDED.col_m_valor,
        col_o_titulo = EXCLUDED.col_o_titulo,
        col_o_valor = EXCLUDED.col_o_valor,
        col_p_titulo = EXCLUDED.col_p_titulo,
        col_p_valor = EXCLUDED.col_p_valor,
        col_q_titulo = EXCLUDED.col_q_titulo,
        col_q_valor = EXCLUDED.col_q_valor,
        col_s_titulo = EXCLUDED.col_s_titulo,
        col_s_valor = EXCLUDED.col_s_valor,
        col_w_titulo = EXCLUDED.col_w_titulo,
        col_w_valor = EXCLUDED.col_w_valor,
        valor_original = EXCLUDED.valor_original,
        valor_final = EXCLUDED.valor_final,
        adicao = EXCLUDED.adicao,
        adicao_titulo = EXCLUDED.adicao_titulo,
        supressao = EXCLUDED.supressao,
        supressao_titulo = EXCLUDED.supressao_titulo,
        data_registro = EXCLUDED.data_registro,
        log_registro = EXCLUDED.log_registro,
        laudo = EXCLUDED.laudo,
        item_numero = EXCLUDED.item_numero,
        codigo_sinapi = EXCLUDED.codigo_sinapi,
        preco_unitario = EXCLUDED.preco_unitario
      RETURNING id INTO v_saved_id;
    ELSE
      INSERT INTO public.servicos_selos (
        id,
        legacy_row_number,
        selo_id,
        chave_concatenada,
        coluna_g,
        poligonal_tratada,
        localizacao_tratada,
        proprietario,
        proprietario_coluna,
        coluna_i,
        coluna_j,
        selo_concatenado,
        col_m_titulo,
        col_m_valor,
        col_o_titulo,
        col_o_valor,
        col_p_titulo,
        col_p_valor,
        col_q_titulo,
        col_q_valor,
        col_s_titulo,
        col_s_valor,
        col_w_titulo,
        col_w_valor,
        valor_original,
        valor_final,
        adicao,
        adicao_titulo,
        supressao,
        supressao_titulo,
        data_registro,
        log_registro,
        laudo,
        item_numero,
        codigo_sinapi,
        preco_unitario,
        import_hash
      )
      VALUES (
        v_row_id,
        NULL,
        nullif(trim(coalesce(v_item ->> 'selo_id', '')), '')::uuid,
        coalesce(v_item ->> 'chave_concatenada', ''),
        coalesce(v_item ->> 'coluna_g', ''),
        coalesce(v_item ->> 'poligonal_tratada', ''),
        coalesce(v_item ->> 'localizacao_tratada', ''),
        coalesce(v_item ->> 'proprietario', ''),
        coalesce(nullif(v_item ->> 'proprietario_coluna', ''), 'C'),
        coalesce(v_item ->> 'coluna_i', ''),
        coalesce(v_item ->> 'coluna_j', ''),
        coalesce(v_item ->> 'selo_concatenado', ''),
        coalesce(nullif(v_item ->> 'col_m_titulo', ''), 'Tipo de serviço'),
        coalesce(v_item ->> 'col_m_valor', ''),
        coalesce(nullif(v_item ->> 'col_o_titulo', ''), 'Serviço'),
        coalesce(v_item ->> 'col_o_valor', ''),
        coalesce(nullif(v_item ->> 'col_p_titulo', ''), 'Unidade medida'),
        coalesce(v_item ->> 'col_p_valor', ''),
        coalesce(nullif(v_item ->> 'col_q_titulo', ''), 'Quantidade'),
        coalesce(v_item ->> 'col_q_valor', ''),
        coalesce(nullif(v_item ->> 'col_s_titulo', ''), 'Valor total'),
        coalesce(v_item ->> 'col_s_valor', ''),
        coalesce(nullif(v_item ->> 'col_w_titulo', ''), 'Valor final'),
        coalesce(v_item ->> 'col_w_valor', ''),
        nullif(trim(coalesce(v_item ->> 'valor_original', '')), '')::numeric(14, 2),
        nullif(trim(coalesce(v_item ->> 'valor_final', '')), '')::numeric(14, 2),
        coalesce(nullif(trim(coalesce(v_item ->> 'adicao', '')), '')::numeric(12, 2), 0),
        coalesce(nullif(v_item ->> 'adicao_titulo', ''), 'Adição'),
        coalesce(nullif(trim(coalesce(v_item ->> 'supressao', '')), '')::numeric(12, 2), 0),
        coalesce(nullif(v_item ->> 'supressao_titulo', ''), 'Supressão'),
        coalesce(v_item ->> 'data_registro', ''),
        coalesce(v_item ->> 'log_registro', ''),
        coalesce(v_item ->> 'laudo', ''),
        coalesce(v_item ->> 'item_numero', ''),
        coalesce(v_item ->> 'codigo_sinapi', ''),
        nullif(trim(coalesce(v_item ->> 'preco_unitario', '')), '')::numeric(14, 4),
        v_hash
      )
      ON CONFLICT (import_hash) DO NOTHING
      RETURNING id INTO v_saved_id;
    END IF;

    IF v_saved_id IS NOT NULL THEN
      v_inserted_ids := array_append(v_inserted_ids, v_saved_id);
      v_upserted_rows := v_upserted_rows || jsonb_build_array(
        jsonb_build_object('id', v_saved_id, 'import_hash', v_hash)
      );
    END IF;
  END LOOP;

  -- 2. Exclusão atômica de registros antigos com verificação otimista de versão
  FOR v_del IN SELECT value FROM jsonb_array_elements(p_delete_items)
  LOOP
    v_del_id := nullif(trim(coalesce(v_del ->> 'id', '')), '')::uuid;
    v_expected_version := coalesce(nullif(trim(coalesce(v_del ->> 'expected_version', '')), '')::integer, 1);
    IF v_del_id IS NULL THEN
      CONTINUE;
    END IF;

    -- Proteção dupla: nunca excluir um registro recém-inserido ou atualizado nesta mesma transação
    IF v_del_id = ANY(v_inserted_ids) THEN
      CONTINUE;
    END IF;

    DELETE FROM public.servicos_selos
    WHERE id = v_del_id
      AND version = v_expected_version
    RETURNING id INTO v_deleted_id;

    IF NOT FOUND THEN
      RAISE EXCEPTION 'Conflito de versão ao substituir registro antigo (%). Toda a importação foi revertida.', v_del_id
        USING ERRCODE = '40001';
    END IF;

    v_deleted_ids := array_append(v_deleted_ids, v_deleted_id);
  END LOOP;

  -- 3. Registro auditável das medições preservadas na substituição
  IF p_history_items IS NOT NULL AND jsonb_typeof(p_history_items) = 'array' THEN
    FOR v_hist IN SELECT value FROM jsonb_array_elements(p_history_items)
    LOOP
      v_hist_servico_id := nullif(trim(coalesce(v_hist ->> 'servico_id', '')), '')::uuid;
      v_hist_selo_id := nullif(trim(coalesce(v_hist ->> 'selo_id', '')), '')::uuid;
      v_hist_op_id := nullif(trim(coalesce(v_hist ->> 'client_op_id', '')), '')::uuid;
      v_hist_adicao_ant := coalesce(nullif(trim(coalesce(v_hist ->> 'adicao_anterior', '')), '')::numeric(12, 2), 0);
      v_hist_adicao_nova := coalesce(nullif(trim(coalesce(v_hist ->> 'adicao_nova', '')), '')::numeric(12, 2), 0);
      v_hist_sup_ant := coalesce(nullif(trim(coalesce(v_hist ->> 'supressao_anterior', '')), '')::numeric(12, 2), 0);
      v_hist_sup_nova := coalesce(nullif(trim(coalesce(v_hist ->> 'supressao_nova', '')), '')::numeric(12, 2), 0);

      INSERT INTO public.servicos_medicoes_historico (
        servico_id,
        selo_id,
        client_op_id,
        origem,
        responsavel,
        adicao_anterior,
        adicao_nova,
        adicao_delta,
        supressao_anterior,
        supressao_nova,
        supressao_delta,
        observacao,
        user_id
      )
      VALUES (
        v_hist_servico_id,
        v_hist_selo_id,
        v_hist_op_id,
        'preservacao_excel',
        coalesce(nullif(trim(p_responsavel), ''), 'Upload PC'),
        v_hist_adicao_ant,
        v_hist_adicao_nova,
        round(v_hist_adicao_nova - v_hist_adicao_ant, 2),
        v_hist_sup_ant,
        v_hist_sup_nova,
        round(v_hist_sup_nova - v_hist_sup_ant, 2),
        coalesce(v_hist ->> 'observacao', 'Medição de campo preservada na substituição Excel'),
        v_user_id
      )
      ON CONFLICT (client_op_id) DO NOTHING;

      v_history_count := v_history_count + 1;
    END LOOP;
  END IF;

  RETURN jsonb_build_object(
    'ok', true,
    'inserted_ids', to_jsonb(v_inserted_ids),
    'upserted_rows', v_upserted_rows,
    'deleted_ids', to_jsonb(v_deleted_ids),
    'history_count', v_history_count
  );
END;
$$;

-- ----------------------------------------------------------------------------
-- 7b. Monitor de capacidade de armazenamento do banco (Plano Free 500 MB)
-- ----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.get_supabase_storage_status()
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, pg_temp
AS $$
DECLARE
  v_db_bytes bigint;
  v_limit_bytes bigint := 524288000;
  v_servicos_bytes bigint;
  v_selos_bytes bigint;
  v_visitorias_bytes bigint;
  v_areas_bytes bigint;
  v_poligonais_bytes bigint;
  v_sync_log_bytes bigint;
  v_servicos_count bigint;
  v_selos_count bigint;
  v_visitorias_count bigint;
  v_areas_count bigint;
  v_poligonais_count bigint;
  v_sync_log_count bigint;
BEGIN
  IF NOT public.is_active_operator() THEN
    RAISE EXCEPTION 'Acesso negado.';
  END IF;

  v_db_bytes := pg_database_size(current_database());
  v_servicos_bytes := coalesce(pg_total_relation_size('public.servicos_selos'), 0);
  v_selos_bytes := coalesce(pg_total_relation_size('public.selos'), 0);
  v_visitorias_bytes := coalesce(pg_total_relation_size('public.visitorias'), 0);
  v_areas_bytes := coalesce(pg_total_relation_size('public.areas'), 0);
  v_poligonais_bytes := coalesce(pg_total_relation_size('public.poligonais'), 0);
  v_sync_log_bytes := coalesce(pg_total_relation_size('public.sync_operacoes_log'), 0);

  SELECT count(*) INTO v_servicos_count FROM public.servicos_selos;
  SELECT count(*) INTO v_selos_count FROM public.selos WHERE deleted_at IS NULL;
  SELECT count(*) INTO v_visitorias_count FROM public.visitorias WHERE deleted_at IS NULL;
  SELECT count(*) INTO v_areas_count FROM public.areas;
  SELECT count(*) INTO v_poligonais_count FROM public.poligonais;
  SELECT count(*) INTO v_sync_log_count FROM public.sync_operacoes_log;

  RETURN jsonb_build_object(
    'ok', true,
    'db_bytes', v_db_bytes,
    'limit_bytes', v_limit_bytes,
    'percent_used', round((v_db_bytes::numeric / v_limit_bytes::numeric) * 100, 2),
    'tables', jsonb_build_object(
      'servicos_selos', jsonb_build_object('bytes', v_servicos_bytes, 'count', v_servicos_count),
      'selos', jsonb_build_object('bytes', v_selos_bytes, 'count', v_selos_count),
      'visitorias', jsonb_build_object('bytes', v_visitorias_bytes, 'count', v_visitorias_count),
      'areas', jsonb_build_object('bytes', v_areas_bytes, 'count', v_areas_count),
      'poligonais', jsonb_build_object('bytes', v_poligonais_bytes, 'count', v_poligonais_count),
      'sync_operacoes_log', jsonb_build_object('bytes', v_sync_log_bytes, 'count', v_sync_log_count)
    )
  );
END;
$$;

-- ----------------------------------------------------------------------------
-- 8. Permissões de acesso para usuários autenticados (necessário além das RLS)
-- ----------------------------------------------------------------------------
GRANT USAGE ON SCHEMA public TO authenticated;

GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE
  public.perfis_usuarios,
  public.areas,
  public.poligonais,
  public.selos,
  public.visitorias,
  public.servicos_selos,
  public.moradores_cpf,
  public.sync_operacoes_log,
  public.servicos_medicoes_historico,
  public.configuracoes_app
TO authenticated;

GRANT USAGE, SELECT ON ALL SEQUENCES IN SCHEMA public TO authenticated;

GRANT EXECUTE ON FUNCTION
  public.normalize_area(text),
  public.normalize_text(text),
  public.normalize_seal(text),
  public.current_user_role(),
  public.is_active_operator(),
  public.is_admin(),
  public.sync_aplicar_operacao(uuid, text, integer, boolean, jsonb),
  public.excel_aplicar_lote_servicos(jsonb, jsonb, boolean, text, jsonb),
  public.get_supabase_storage_status()
TO authenticated;

