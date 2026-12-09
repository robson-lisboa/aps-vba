# Correção de quantidade do APS Puran

## O que foi alterado nesta branch
- Corrigida a tabela padrão dos 11 produtos Puran: os lotes agora são armazenados em unidades inteiras de comprimidos (ex.: 4.000.000, não 4.000).
- APS_ParLote agora usa a quantidade padrão do produto quando não existe parâmetro específico da máquina e corrige apenas o erro conhecido de escala x1.000; tamanhos personalizados diferentes são preservados.
- O conteúdo por caixa usa 30 comprimidos como padrão para os produtos Puran em comprimidos (2 blísteres x 15), sem aplicar isso à Mistura para Puran.
- As referências de velocidade 150/200 do APS Puran são interpretadas como caixas/minuto, conforme a fórmula validada: comprimidos ÷ 30 ÷ velocidade.
- O cálculo Mediseal usa caixas/minuto e aplica o OEE uma única vez.
- O formulário passa a exibir a quantidade final em comprimidos.
- A coluna antiga de caixas é mantida oculta para preservar compatibilidade com operações históricas; os valores antigos são copiados para a nova coluna como caixas x 30, sem apagar a origem. A coluna visível passa a se chamar “Quantidade final do lote (comprimidos)”.

## Conferência numérica (OEE = 100%)
| Dosagem | Quantidade (comprimidos) | Velocidade (caixas/min) | Tempo de referência |
|---|---:|---:|---:|
| 12,5 | 833.333 | 150 | 3h05 |
| 25 | 4.000.000 | 200 | 11h07 |
| 37,5 | 833.333 | 150 | 3h05 |
| 50 | 4.000.000 | 200 | 11h07 |
| 62,5 | 833.333 | 150 | 3h05 |
| 75 | 2.666.667 | 200 | 7h24 |
| 100 | 2.000.000 | 200 | 5h33 |
| 125 | 2.000.000 | 200 | 5h33 |
| 150 | 1.333.333 | 200 | 3h42 |
| 175 | 1.333.333 | 200 | 3h42 |
| 300 | 833.333 | 200 | 2h19 |

## Limite de validação
Os módulos-fonte foram atualizados no GitHub. A pasta de trabalho .xlsm não foi reconstruída nesta alteração e a compilação/execução dentro do Excel ainda precisa ser feita. Antes de usar em produção, importar os três arquivos atualizados (modAPS_Base.bas, modAPS_Parametros.bas, frmAPS_Operacao.frm) em uma cópia de teste, compilar o VBA e conferir as 11 dosagens e uma operação real de teste. Não substituir o arquivo de produção antes dessa validação.