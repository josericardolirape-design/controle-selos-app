# Guia de Migração — Google Sheets para Supabase PostgreSQL (Offline-First PWA)

Este documento descreve como configurar o banco Supabase, as políticas de segurança (RLS), as variáveis de ambiente na Vercel/localmente e a importação inicial dos dados preservando a planilha do Google Sheets como cópia de segurança.

## 1. Variáveis de Ambiente

Crie um arquivo `.env` local (não versionado no Git) ou configure as variáveis no painel da **Vercel** (`Settings > Environment Variables`):

```bash
VITE_SUPABASE_URL="https://SEU-PROJETO.supabase.co"
VITE_SUPABASE_ANON_KEY="sua-chave-publica-anon-key"
# Opcional: URL /exec do Apps Script usada apenas para leitura na migração de backup
VITE_GAS_BACKUP_URL="https://script.google.com/macros/s/.../exec"
```

> **Importante (Segurança):** Nunca adicione a chave `service_role` do Supabase ao frontend ou em variáveis com prefixo `VITE_`. Todo o controle de acesso utiliza `VITE_SUPABASE_ANON_KEY` combinado com Row Level Security (`RLS`).

## 2. Banco de Dados no Supabase

1. Crie um projeto no Supabase (`https://supabase.com/dashboard`).
2. Abra **SQL Editor > New query**.
3. Cole todo o conteúdo de `supabase/schema.sql` e execute (**Run**).
4. Verifique em **Authentication > Providers > Email** se o login por **Email/Password** está habilitado.
   - Para facilitar o uso em campo, o primeiro usuário criado recebe automaticamente o papel `administrador` na tabela `public.perfis_usuarios`.
   - Usuários seguintes recebem o papel `operador` (podendo ser promovidos pelo administrador diretamente na tabela `perfis_usuarios`).

## 3. Fluxo Offline-First e Sincronização

- **Banco local (`IndexedDB / Dexie.js`)**: `areas`, `poligonais`, `selos`, `visitorias`, `servicos_selos`, `meta` e `fila_operacoes`.
- **Idempotência**: toda operação offline gera um `client_op_id` (UUID v4). A função RPC `sync_aplicar_operacao` registra cada UUID em `public.sync_operacoes_log` para impedir duplicidades em retentativas.
- **Conflitos por versão (`version`)**: alterações simultâneas não sobrescrevem silenciosamente. Quando `expected_version` diverge da versão no servidor, o registro fica marcado como `conflito` e o aplicativo exibe o modal de decisão (**Manter versão do servidor** ou **Aplicar minha alteração**).
- **Gatilhos automáticos de sincronização**: inicialização do app, evento `online`, retorno ao primeiro plano (`visibilitychange`) e botão manual **Sincronizar**.

## 4. Importação Inicial do Google Sheets (Backup Intacto)

1. Faça login no aplicativo com uma conta **Administrador**.
2. Acesse a aba **Migração / Sync** no menu superior.
3. Informe a URL `/exec` do Apps Script v2.4 (ou use a padrão já configurada) e clique em **Importar do Google Sheets (Somente leitura)**.
4. O importador lê localizações, poligonais, selos (em andamento e finalizados), visitorias e itens de `serviços selos` sem alterar ou apagar nada na planilha original.
5. Os identificadores legados são gravados em `legacy_id` / `legacy_row_number`, preservando datas e relacionamentos.

## 5. Build e Deploy na Vercel / GitHub

- Comando de build: `npm run build`
- Diretório de saída: `dist`
- O arquivo `vercel.json` garante fallback SPA preservando `/sw.js`, `/manifest.webmanifest` e os ícones PWA.
