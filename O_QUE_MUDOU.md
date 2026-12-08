# Correcoes
1. Erro anterior: o Cards que usei vinha do Fase H (mais antigo): o botao CALENDARIO abria o formulario antigo e faltava a correcao "editar duracao do Setup move a producao". Agora modAPS_Cards.bas = pacote_instalar, SEM nenhuma alteracao (diff = 0 linhas).
2. Botao CADASTROS E PARAMETROS: criado por `APS_GarantirBotaoParametros` (modAPS_Parametros), nao pelo Cards. Mede o fim do botao mais baixo da area A1 (NOVA/HOJE/CALENDARIO), coloca o novo 3 pt abaixo, mesma largura/estilo, cresce a linha 1 so o necessario (hoje 78 -> 100 pt) e confere que nao cruza nenhum outro objeto (se cruzar, nao cria e avisa). Chamado em APS_AoAbrir (so cria se faltar) e manualmente por APS_CriarBotaoParametros. Abre frmAPS_Parametros (nao a Nova Operacao).
3. Layout real analisado no seu Fase H: coluna A larga 26,7; linha 1 = 78 pt; NOVA OPERACAO em 32-52 pt, HOJE/CALENDARIO em 55-73 pt; linhas 1-3 e coluna A sao CONGELADAS (sempre visiveis). A simulacao usa estas medidas (simulacao_tela_principal_botao.png).
NAO testado no Excel: compilacao, posicao/aparencia final, clique, comportamento com seus zoom/tela.


# Correcao posterior (21/10)
modAPS_Motor REMOVIDO do pacote: comparando por procedimento (sem diferenca de maiuscula/minuscula), o Motor do seu Fase H so difere do do pacote em `APS_AgendarTick` e a versao do Fase H e a MAIS NOVA (cancelamento seguro do agendamento, `mProxCancelado`). Instalar o Motor do pacote seria uma regressao. Mantenha o seu Motor.


# Remocao da integracao SAP
A integracao SAP foi retirada do escopo do APS nesta branch. O modulo `modAPS_SAP.bas` foi removido do pacote e a inicializacao automatica da aba SAP foi retirada de `APS_AoAbrir`. O motor de planejamento, calendario, operacoes, cards e visao mensal foram preservados. ATENCAO: o arquivo binario `APS_PURAN_Planejamento1.xlsm` ainda precisa ser atualizado/recompilado no Excel para que a remocao tambem exista dentro do projeto VBA incorporado na planilha. Nao substituir a planilha original antes dessa validacao.
