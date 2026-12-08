# Auditoria técnica do APS VBA

**Escopo:** revisão estática do código na branch `auditoria/correcoes-sem-sap`.  
**Data:** 08/12/2026.  
**Limitação:** esta revisão não executa o Excel, não compila os módulos VBA e não valida o comportamento com uma cópia real da planilha. Os pontos abaixo são riscos identificados pela leitura do código, não falhas reproduzidas em execução.

## Resumo executivo

A arquitetura do motor contém proteções úteis: `APS_Encaixar` trabalha sobre uma cópia em memória, valida sobreposições antes de aceitar o resultado e restaura o vetor de operações quando o cálculo falha. O calendário também separa intervalos úteis de paradas e exceções.

A proteção, porém, não cobre todas as gravações na planilha. Antes de usar o APS em produção, é necessário fechar os riscos de gravação parcial, migração de IDs e sincronização de setups, além de confirmar regras de negócio que o próprio código identifica como inferidas.

## Achados prioritários

### P0 — Migração de IDs pode falhar sem avisar e deixar alterações parciais

**Local:** `modAPS_Base.bas`, procedimento `APS_GarantirIDs` (aprox. linhas 1744–1838).

O procedimento usa `On Error GoTo Sai`, mas o rótulo de saída não informa o erro ao chamador nem restaura as células já alteradas. A rotina pode criar a coluna de ID, gravar alguns identificadores e remapear referências de Setup/Limpeza antes de ocorrer uma falha. Nesse cenário, o chamador não recebe um resultado explícito de sucesso ou fracasso.

**Risco:** migração incompleta ou vínculos parcialmente atualizados sem aviso claro.

**Correção recomendada:** transformar a rotina em função com retorno de sucesso/erro; validar e preparar todos os IDs e remapeamentos antes de gravar; fazer backup das células/linhas afetadas; abortar se qualquer backup falhar; restaurar tudo em caso de erro; reportar a falha ao chamador. Preservar a regra de não reutilizar IDs.

### P0 — Sincronização de Setup pode prosseguir mesmo quando um backup falha

**Local:** `modAPS_Base.bas`, `APS_SincronizarSetups` (aprox. linhas 963–1090).

A rotina registra uma mensagem quando `APS_BackupLinha` retorna falso, mas depois continua para a fase de gravação. Se ocorrer erro mais adiante, o tratamento tenta restaurar as linhas listadas; uma linha cujo backup falhou não pode ser garantidamente restaurada, apesar da mensagem de rollback afirmar que todas foram restauradas.

**Risco:** perda de garantia de recuperação em uma operação que altera vínculos e horários de Setup/Limpeza.

**Correção recomendada:** se qualquer backup falhar, interromper antes da primeira gravação. Só iniciar a fase de alteração quando todos os backups necessários tiverem sido concluídos com sucesso. No rollback, informar explicitamente se alguma restauração também falhou.

### P0 — Encaixe atômico em memória não torna atômica a gravação no Excel

**Locais:** `modAPS_Base.bas`, `APS_SalvarOperacao` (aprox. linhas 2054–2200); `modAPS_Motor.bas`, `APS_ReencaixarLinha` (aprox. linhas 1082–1216).

`APS_Encaixar` protege o vetor de operações em memória: se o cálculo ou a validação falhar, restaura a cópia e não aceita a cascata. Depois disso, os chamadores gravam a OP e as operações deslocadas em várias chamadas sequenciais (`APS_GravarOp` / `APS_GravarHorario`). Não foi identificada, nesses fluxos, uma transação de gravação com backup completo de todas as linhas e rollback confiável se uma gravação intermediária falhar.

**Risco:** o cálculo pode ser válido, mas uma falha durante a escrita pode deixar apenas parte da cascata gravada.

**Correção recomendada:** antes da primeira gravação, identificar todas as linhas que serão alteradas e fazer backup completo. Se qualquer backup falhar, não gravar. Se qualquer gravação falhar, restaurar todas as linhas e comunicar separadamente o resultado da restauração. Aplicar o mesmo padrão ao fluxo de edição manual.

## Achados importantes

### P1 — Critério de operação remanejável está explicitamente marcado como inferência

**Local:** `modAPS_Motor.bas`, função `Movivel` (aprox. linhas 175–197).

O comentário do próprio código informa que a regra de não mover operações “Em Andamento” ou “Concluída” é uma interpretação conservadora, não uma regra recuperada de fonte original, e pede confirmação. Como esse critério influencia a cascata e a ocupação de máquina, não deve ser alterado nem tratado como regra definitivamente aprovada sem confirmação documental/funcional.

**Ação:** manter o comportamento atual durante a auditoria e registrar a confirmação dessa regra como requisito pendente antes da homologação.

### P1 — Limites máximos do calendário podem encerrar buscas longas

**Local:** `modAPS_Calendario.bas`, `APS_ProximoDisponivel`, `APS_AdicionarTrabalho` e `APS_SubtrairTrabalho` (aprox. linhas 167–250).

As buscas têm limites fixos de 400 dias para encontrar o próximo período disponível e 1000 iterações para somar/subtrair trabalho. Se o calendário estiver sem períodos válidos por tempo superior ao limite ou uma duração atravessar uma janela muito longa, as funções retornam -1 sem distinguir claramente “calendário inválido” de “limite de busca atingido”.

**Ação:** definir o horizonte de planejamento permitido e tornar o limite explícito/diagnosticável. Testar calendários sem dias úteis, exceções, paradas longas e operações que cruzem meses/anos.

### P1 — Rotinas reconstruídas precisam de validação independente

**Locais:** `modAPS_Motor.bas` (`APS_Sobrepoe`, `Movivel`, `APS_BlocoMovivel` e trechos de encaixe); `modAPS_Calendario.bas` (`APS_SubtrairTrabalho`); `modAPS_Base.bas` (`APS_SincronizarSetups` e `APS_SalvarOperacaoComSetup`).

Os próprios comentários identificam algumas rotinas como reconstruções/adaptações compatíveis, não código original. Isso não prova que estejam erradas, mas exige testes de regressão e comparação com as regras operacionais antes de homologar.

## Proteções já observadas

- `APS_Encaixar` cria cópia do vetor de operações e restaura o estado em memória quando o encaixe ou a validação falha.
- A validação do encaixe procura sobreposições entre operações ativas da mesma máquina, respeitando o vínculo de Setup/Limpeza.
- A rotina de limpeza de setups órfãos já faz backup antes de apagar linhas e possui caminho de restauração em caso de erro.
- O contador de IDs considera o maior ID gravado e o contador persistido, ajudando a evitar reutilização após exclusões.
- A inicialização do APS registra falhas das etapas principais em vez de ocultá-las todas.

## Plano de correção e testes

1. Corrigir o fluxo de backup/rollback de `APS_SincronizarSetups`.
2. Tornar `APS_GarantirIDs` transacional e com retorno de erro verificável.
3. Criar uma rotina reutilizável de transação para gravações de OP + cascata e edição manual.
4. Revisar e confirmar a regra de remanejamento de status.
5. Testar calendário e duração nos limites do horizonte.
6. Executar compilação VBA e testes em uma cópia descartável do XLSM, nunca no arquivo original.
7. Só depois avaliar integração das correções na branch principal.

## Estado

**Não homologado.** O arquivo XLSM original não foi alterado. Nenhuma destas conclusões substitui compilação e teste funcional no Excel.
