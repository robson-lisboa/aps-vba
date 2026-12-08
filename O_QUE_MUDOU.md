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


# Cadastro flexivel de produtos, maquinas e parametros (08/12/2026)
- Criado o modulo `modAPS_CadastroLivre.bas`, com armazenamento persistente no proprio arquivo Excel por nomes definidos ocultos.
- Criada a tela `frmAPS_CadastroLivre.frm`, acessada pelo botao **Cadastro flexivel** dentro da tela atual de Cadastros e Parametros.
- Permite cadastrar produtos novos (codigo e nome), maquinas/etapas novas e parametros livres vinculados a processo + produto + maquina.
- Cada parametro guarda nome, valor, unidade e situacao Ativo/Inativo. A lista permite selecionar, editar e excluir parametros.
- Produtos e maquinas criados pelo usuario passam a integrar as listas gerais do APS; produtos novos entram sem lote/velocidade presumidos (valores zero).
- O cadastro flexivel e independente dos parametros legados e nao altera operacoes ja gravadas.
- Importante: os parametros livres sao armazenados e consultaveis no cadastro, mas ainda nao alimentam automaticamente os calculos de duracao/encaixe. Para isso, cada tipo de parametro precisara ser associado a uma regra de calculo validada. O motor de encaixe foi preservado.
- Remocao de produto/maquina existe no modulo com bloqueio quando ha parametros vinculados, mas a tela inicial oferece exclusao de parametros; nao apagar produto/maquina diretamente sem avaliar referencias em operacoes existentes.
- Validacao realizada por leitura estatica dos fontes e conferencia das gravacoes no GitHub. Compilacao, abertura da tela e testes de clique ainda dependem do Excel/VBA; o arquivo binario `.xlsm` nao foi atualizado.
- Arquivos novos: `modAPS_CadastroLivre.bas` e `frmAPS_CadastroLivre.frm`. Arquivos alterados: `modAPS_Base.bas`, `frmAPS_Parametros.frm`.


# Ajustes do cadastro flexivel (08/12/2026)
- Corrigidas as funcoes auxiliares que criam controles dinamicos do formulario (retorno dos objetos e chamadas).
- A tela agora apresenta listas de produtos e maquinas/etapas cadastrados, com acao para remover o item selecionado.
- A exclusao pede confirmacao e e bloqueada quando existem parametros vinculados ou quando o item aparece em operacoes existentes.
- Se nao for possivel verificar a planilha de operacoes, a exclusao e bloqueada por seguranca.
- Corrigido o retorno do ID ao editar um parametro, evitando que a tela passe a editar outro registro.
- A verificacao realizada continua sendo estatica nos fontes do GitHub. Compilacao e funcionamento real ainda dependem do Excel Desktop.
