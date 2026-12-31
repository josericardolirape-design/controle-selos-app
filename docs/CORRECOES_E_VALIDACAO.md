# Correções aplicadas e validação pendente

## Correção aplicada nesta versão

### Fila Supabase -> Google Sheets
- Antes, a operação era removida de `fila_operacoes` mesmo quando o espelhamento no Google Sheets falhava. Isso deixava o Supabase atualizado e o Sheets divergente, sem uma nova tentativa automática garantida.
- Agora, falhas de espelhamento são propagadas para o mecanismo de sincronização. A operação fica registrada como erro na fila local e pode ser tentada novamente pelo mecanismo de retry.
- O retry permite que operações já aplicadas no Supabase (resposta idempotente/deduplicada) tentem novamente o espelhamento no Sheets.
- URL `/exec` ausente/inválida agora é tratada como falha explícita, mantendo a operação na fila em vez de descartá-la.

### Teto orçamentário
- Corrigida a mensagem que afirmava que um teto alterado offline seria sincronizado automaticamente. O código não possuía uma fila de envio pendente para esse ajuste; a mensagem agora informa que o valor ficou apenas no dispositivo e que deve ser aplicado novamente por um administrador quando estiver conectado.
- A gravação remota continua sujeita às políticas RLS de administrador da tabela `configuracoes_app`.

## O que foi conferido no código
- A importação Excel usa `import_hash` e a rotina SQL transacional `sync_importacao_excel_lote`; o schema incluído define índice UNIQUE integral em `servicos_selos(import_hash)`, necessário para idempotência.
- A classificação da importação consulta fingerprints do Supabase e complementa com o cache local. Se o Supabase estiver indisponível, o próprio código avisa que a checagem ficou limitada ao cache local.
- O reconciliador global atual (`pushSupabaseAuthorityToGoogleSheets`) lê áreas, poligonais, selos e vistorias. Ele não lê `servicos_selos`; portanto não deve ser tratado como reparo integral da aba de serviços.

## Importante: o que não pode ser garantido sem acesso ao ambiente de produção

Este pacote contém correções no código-fonte, mas não foi possível autenticar no projeto Supabase nem no Apps Script/Google Sheets do usuário. Por isso, não foi possível validar em produção:
- permissões RLS do usuário administrador;
- existência/versão publicada do endpoint Apps Script `/exec` e seus métodos;
- estado real dos dados e duplicidades existentes nas tabelas e abas;
- aplicação do `supabase/schema.sql` no projeto remoto;
- consistência entre as abas Google e as tabelas Supabase após uma reconciliação real.

**Não execute migrations ou reconciliações destrutivas sem backup.** O Supabase deve continuar sendo a fonte oficial; o Google Sheets é o espelho. Depois de instalar esta versão, teste primeiro com um registro de homologação e confirme que uma falha simulada no Sheets deixa a operação na fila.
