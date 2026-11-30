# Tutorial: sua primeira conferência

Este tutorial usa a planilha de exemplo que vem com o programa. Ela tem empresas inventadas e respostas
gravadas, então dá para fazer tudo sem internet e sem arriscar dado de verdade. Ele cobre o caminho
inteiro: abrir a planilha, conferir, entender o resultado e baixar os arquivos.

Antes de começar, o programa precisa estar instalado (veja [Começar](../README.md#começar)).

## 1. Abra o programa

Dê dois cliques em **abrir.bat** (no Linux e no macOS, `./abrir.sh`). O navegador abre na tela
inicial. Se ele não abrir, digite `http://localhost:8501` na barra de endereço. Se outro programa já usa esse
endereço, abra com `abrir.bat --porta 8502` e use `http://localhost:8502`.

![Tela inicial](imagens/1-inicio.png)

Na tela inicial, a única ação é soltar a planilha. Logo abaixo aparecem a origem dos dados e as regras de
escrita em vigor. Com o programa recém-instalado, a origem é a **API** (consulta
pela internet) e o endereço sai **por extenso**, como os Correios escrevem.

## 2. Abra a planilha de exemplo

Clique em **Experimentar com uma planilha de exemplo**, logo abaixo da área de soltar. Com uma planilha sua,
basta arrastar o arquivo para a área de soltar ou clicar em "escolha o arquivo".

![Planilha aberta](imagens/2-planilha-aberta.png)

Enquanto o exemplo estiver aberto, a linha embaixo mostra "Origem dos dados: Exemplo", porque as respostas são
as gravadas, não as da API. Ao abrir uma planilha sua ou clicar em **Nova planilha**, volta para a
origem escolhida em Ajustes.

O programa mostra quantas linhas encontrou e em qual coluna está o CNPJ. Em **Colunas reconhecidas** dá para
ver o que ele achou em cada coluna (razão social, rua, número, bairro, CEP etc.). Ele lê a
planilha como ela está, com cabeçalho em português ou em inglês e colunas em qualquer ordem. Se não achar a
coluna do CNPJ, pergunta qual é.

## 3. Confira

Clique em **Conferir e corrigir**. Uma barra mostra o andamento e quanto falta. Com a planilha de exemplo,
termina em um instante. Com uma planilha real, a primeira conferência pela API leva cerca de 0,4 segundo por
CNPJ, porque as consultas têm limite por minuto: 1.000 CNPJs levam uns 7 minutos e 5.000, perto de 35.
Conferir de novo é quase instantâneo, porque cada resposta fica guardada por 30 dias.
Para parar no meio, clique em **Cancelar**: nada é gravado e a tela volta ao início, sem a planilha.

## 4. Veja o que mudou

![O que mudou](imagens/3-o-que-mudou.png)

No topo, três números resumem a conferência: quantas linhas foram conferidas, quantas mudaram e quantos
itens precisam de você. Em **O que mudou** aparece cada célula alterada, com o valor antigo numa coluna e o
novo na seguinte. A coluna **Origem** diz por que mudou:

- O nome da origem dos dados (**API**, **Arquivo**, **Planilha**, ou **Exemplo** neste tutorial) quer dizer
  que o dado veio dela, porque a planilha estava diferente. Na linha 3, a rua "R. Brasil" virou "Avenida
  Brasil", que é o endereço da resposta simulada do exemplo para aquele CNPJ. Pelo mesmo motivo, na linha 6
  o telefone "(51) 1000-0909" virou "5110000505", o da resposta simulada.
- **Padronização** quer dizer que o dado era o mesmo, só a escrita mudou para seguir as regras. É o caso do
  telefone "(11) 1000-0101" que passa a "1110000101", ou do CNPJ que tinha perdido o zero da frente no Excel.

O menu **Campo**, à direita das abas, mostra só as mudanças de um campo (só telefones, por exemplo).

O número de linhas do resumo é o mesmo que aparece ao abrir a planilha. Linhas de total e cabeçalhos
repetidos no meio da planilha não contam; quando existem, a tela avisa ao abrir ("1 linha pulada").

## 5. Veja o que precisa de você

![Conferir na mão](imagens/4-conferir-na-mao.png)

A aba **Conferir na mão** lista o que o programa não deve decidir sozinho: CNPJ inválido, empresa baixada ou
inapta, CNPJ repetido, CPF na coluna do CNPJ, CEP que aponta para outra cidade. Cada item diz o que
conferir. A [referência](referencia.md#avisos-de-conferir-na-mão) explica cada aviso e o que fazer com ele.

## 6. Baixe o resultado

**Baixar planilha corrigida** entrega a planilha corrigida, com as mesmas abas e colunas da original, sem
cores nem anotações. As duas listas da tela (o que mudou e o que conferir na mão) mostram
tudo, sem cortar: role a tabela para ver o resto.

Com planilhas suas, cada conferência também fica no **Histórico** (canto de cima), com a planilha corrigida e
um relatório com as duas listas, caso você feche a tela sem baixar. A planilha de exemplo não entra no
histórico.

Se o programa não reconheceu alguma coluna, ou reconheceu errado, abra **Colunas reconhecidas** logo abaixo do
nome do arquivo: cada campo tem um menu com as colunas da planilha, e "Não tem na planilha" quando ela não traz esse
dado.

## 7. Ajuste as regras, se precisar

![Ajustes](imagens/5-ajustes.png)

Em **Ajustes** você escolhe a origem dos dados, a escrita do endereço (por extenso ou abreviado), o formato do
CNPJ, do CEP e do telefone, e se quer ser avisado de bairros e cidades com nome muito longo. As escolhas ficam
salvas para as próximas vezes. Os [guias](guias.md) explicam cada opção.

Para conferir uma planilha sua, clique em **Nova planilha** e solte o arquivo. O programa volta a usar a
origem de dados escolhida em Ajustes.
