# Correcoes
1. Erro anterior: o Cards que usei vinha do Fase H (mais antigo): o botao CALENDARIO abria o formulario antigo e faltava a correcao "editar duracao do Setup move a producao". Agora modAPS_Cards.bas = pacote_instalar, SEM nenhuma alteracao (diff = 0 linhas).
2. Botao CADASTROS E PARAMETROS: criado por `APS_GarantirBotaoParametros` (modAPS_Parametros), nao pelo Cards. Mede o fim do botao mais baixo da area A1 (NOVA/HOJE/CALENDARIO), coloca o novo 3 pt abaixo, mesma largura/estilo, cresce a linha 1 so o necessario (hoje 78 -> 100 pt) e confere que nao cruza nenhum outro objeto (se cruzar, nao cria e avisa). Chamado em APS_AoAbrir (so cria se faltar) e manualmente por APS_CriarBotaoParametros. Abre frmAPS_Parametros (nao a Nova Operacao).
3. Layout real analisado no seu Fase H: coluna A larga 26,7; linha 1 = 78 pt; NOVA OPERACAO em 32-52 pt, HOJE/CALENDARIO em 55-73 pt; linhas 1-3 e coluna A sao CONGELADAS (sempre visiveis). A simulacao usa estas medidas (simulacao_tela_principal_botao.png).
NAO testado no Excel: compilacao, posicao/aparencia final, clique, comportamento com seus zoom/tela.


# Correcao posterior (21/10)
modAPS_Motor REMOVIDO do pacote: comparando por procedimento (sem diferenca de maiuscula/minuscula), o Motor do seu Fase H so difere do do pacote em `APS_AgendarTick` e a versao do Fase H e a MAIS NOVA (cancelamento seguro do agendamento, `mProxCancelado`). Instalar o Motor do pacote seria uma regressao. Mantenha o seu Motor.


# Estabilizacao sem SAP (08/12/2026)
- Removida a chamada APS_GarantirAbaSAP da rotina APS_AoAbrir.
- Removido o modulo-fonte modAPS_SAP.bas do pacote da branch.
- Atualizado LEIA-ME.txt para nao orientar a importacao do modulo SAP.
- A branch principal main permanece intacta.
- IMPORTANTE: o arquivo binario APS_PURAN_Planejamento1.xlsm ainda nao foi alterado. Portanto, o projeto VBA dentro da planilha pode continuar contendo o modulo antigo; para concluir a remocao dentro do Excel, sera necessario importar a versao atualizada de modAPS_Base.bas e remover modAPS_SAP no Editor VBA. A planilha ainda precisa ser compilada e testada no Excel.


# Protecao de integridade dos IDs (08/12/2026)
- APS_GarantirIDs agora retorna Boolean: True quando conclui (ou quando nao ha layout atual para migrar) e False quando ocorre erro.
- A falha deixa uma mensagem na barra de status do Excel, em vez de ser descartada silenciosamente.
- APS_LerOps, APS_SalvarOperacao e a atualizacao de Cards interrompem o processamento se a garantia dos IDs falhar.
- Nao foram alteradas as regras de identificacao, a numeracao existente ou o motor de encaixe.
- Validacao estatica dos pontos de chamada realizada; compilacao e teste funcional no Excel ainda pendentes.
