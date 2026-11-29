# Como funciona

## A ideia geral

Uma planilha de cadastro costuma ter dois tipos de problema. Um é dado desatualizado: a empresa mudou de
endereço, trocou de telefone, foi baixada. O outro é escrita bagunçada: cada pessoa digitou de um jeito, o
Excel comeu o zero do CNPJ, o CEP está sem hífen numa linha e com hífen na outra.

O programa trata os dois separadamente. Para o dado, usa uma fonte (a API, a base da Receita ou a sua
planilha de referência) e só troca quando a planilha diz outra coisa. Para a escrita, aplica as mesmas
regras em todas as linhas, sem mudar o conteúdo. Por isso o resultado mostra a origem de cada mudança:
o nome da origem dos dados (API, Arquivo ou Planilha) quando o dado veio dela, **Padronização** quando só a
escrita mudou.

## Passo a passo de uma conferência

1. **Ler a planilha.** O programa acha a linha do cabeçalho, a primeira linha de dados e o que é cada coluna,
   pelo nome e pelo conteúdo. Linhas de total e cabeçalhos repetidos no meio ficam de fora.
2. **Recuperar o que o Excel estragou.** CNPJ e CEP guardados como número perderam o zero da frente. O
   programa só completa quando o dígito verificador (no CNPJ) ou o tamanho (no CEP) confirma.
3. **Consultar a fonte.** Cada CNPJ válido é consultado uma vez, mesmo que apareça em várias linhas. As
   respostas ficam guardadas, então uma conferência interrompida continua de onde parou.
4. **Decidir linha a linha.** Para cada campo, compara a planilha com a fonte (veja abaixo).
5. **Padronizar a escrita.** Aplica as regras escolhidas em Ajustes.
6. **Conferir o CEP.** Consulta a base de CEP para ver se o CEP final combina com a rua e a cidade, e para
   pegar a grafia com acento.
7. **Gravar.** Uma planilha nova com as mesmas abas e colunas, e um relatório com as duas listas.

## Quando o programa troca um dado

A regra principal é não mexer no que já está certo. Diferenças que não mudam o sentido não contam: maiúscula
e minúscula, acento, pontuação, espaço sobrando, abreviação ("Dr." e "Doutor", "Jd." e "Jardim"). "R. das
Flores" e "RUA DAS FLORES" são a mesma rua.

Quando a diferença é real, vale a fonte, com algumas proteções:

- **O nome da empresa protege a linha.** Por padrão ele não é trocado; em Ajustes dá para pedir que seja
  atualizado pela origem dos dados, e mesmo assim só quando é da mesma empresa. Se o nome não parece ser da
  empresa daquele CNPJ, provavelmente o CNPJ está errado. Trocar o endereço pelo de outra empresa espalharia o erro, então a
  linha fica como está e vai para "conferir na mão".
- **Empresa que não está ativa não é mexida.** Se o CNPJ foi baixado, o cadastro pode estar certo e a
  empresa ter fechado. Quem decide é você.
- **O endereço é um bloco.** Rua, número, complemento, bairro e CEP andam juntos. Se a fonte tem outra rua,
  o endereço inteiro vem da fonte, sem sobras do antigo. Um complemento antigo, como "Sala 12", sai do
  endereço e aparece em "conferir na mão", para você decidir se ainda vale.
- **Os Correios desempatam.** Se a rua da planilha é a que os Correios dão para aquele CEP e a da fonte não
  é, a planilha fica e o programa avisa a divergência.
- **Dado que a fonte não tem não é apagado.** Se a fonte não tem e-mail, fica o e-mail da planilha.
- **Telefone igual a um dos telefones da fonte fica.** A fonte guarda mais de um telefone; se o da planilha
  é um deles, não há o que trocar.

## Por que a conferência pode rodar duas vezes sem mudar nada

Toda regra de escrita dá o mesmo resultado quando aplicada de novo, então conferir a planilha já
corrigida não muda mais nada. Isso vale para todas as combinações de Ajustes, e os testes do programa
verificam todas, com endereços dos 27 estados e casos difíceis: setores de Brasília, quadras e lotes de
Goiânia, endereços rurais, rodovias, cidades com apóstrofo e hífen, cidades com o mesmo nome em estados
diferentes.

## De onde vem cada informação

| Informação | Fonte |
|---|---|
| Razão social, endereço, telefones, e-mail, situação | a origem escolhida em Ajustes (API, base da Receita ou sua planilha) |
| Grafia com acento da rua e do bairro; conferência do CEP | base de CEP (BrasilAPI, com ViaCEP de reserva) |
| Nome oficial da cidade | lista de municípios do IBGE, que vem com o programa (funciona sem internet) |

A base da Receita e as APIs de CNPJ trazem os mesmos dados abertos. A diferença é onde eles estão: na
internet, consultados um a um, ou no seu computador, lidos de uma vez.
