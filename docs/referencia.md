# Referência

## Arquivos aceitos

Planilhas `.xlsx`, `.xlsm` e `.csv` (separado por ponto e vírgula ou vírgula, como o Excel salva). Um `.xls`
antigo precisa ser salvo como `.xlsx` no Excel antes. PDF não é planilha: exporte o relatório do seu sistema
como `.xlsx` ou `.csv`, ou copie a tabela do PDF para o Excel e salve.

A planilha corrigida mantém as abas, as colunas, os dados e a formatação das células. Gráficos, imagens,
tabelas dinâmicas e macros não são copiados: use a corrigida como fonte dos dados, não como cópia do arquivo.

## Colunas reconhecidas

O programa procura o cabeçalho nas primeiras 30 linhas e decide qual coluna é cada campo pelo nome e pelo
conteúdo: um valor com cara de CNPJ válido, de CEP, de UF, de e-mail, de telefone, ou uma rua começando por
"Rua" ou "Av.". Só o CNPJ é obrigatório; um campo que a planilha não tem não é conferido.

| Campo | Nomes reconhecidos (exemplos) |
|---|---|
| CNPJ | CNPJ, CNPJ/CPF, Tax Number 1, STCD1 (ou qualquer coluna, como Documento, cheia de CNPJs) |
| Nome da empresa | Razão Social, Nome, Main Name, NAME1 |
| Nome fantasia | Nome Fantasia, Fantasia |
| Rua | Logradouro, Endereço, Rua, Street, STRAS |
| Número | Número, Nº, House Number |
| Complemento | Complemento |
| Bairro | Bairro, District |
| Cidade | Cidade, Município, City, ORT01 |
| CEP | CEP, Postal Code, PSTLZ |
| UF | UF, Estado, Region, REGIO |
| Telefone | Telefone, Fone, Telephone, TELF1 |
| E-mail | E-mail, Email |
| Inscrição estadual | Inscrição Estadual, IE |

Na tela, **Colunas reconhecidas** mostra o que foi achado em cada planilha.

## CNPJ

São aceitos o CNPJ numérico e o alfanumérico (IN RFB nº 2.229/2024, para CNPJs novos a partir de julho de
2026): 12 letras ou números e 2 dígitos verificadores, como `12.ABC.345/01DE-35`. Os dígitos verificadores
são conferidos nos dois casos. Pontuação, espaços e letras minúsculas na planilha não importam.

O CNPJ que o Excel guardou como número e perdeu o zero da frente (360305000023 em vez de 00360305000023) volta a ter
14 dígitos. O que o Excel transformou em notação científica (1,12E+13) não tem conserto e vai para "conferir
na mão".

## Regras de comparação

- Maiúscula, acento, pontuação e espaço repetido não contam como diferença ("S.A." = "S A", "Dr." =
  "Doutor"). CEP, telefone e CNPJ comparam só os dígitos.
- Se a fonte não tem o dado (comum no e-mail), fica o da planilha.
- O nome da empresa só é trocado se você escolher "Atualizar pela origem dos dados" em Ajustes, e só quando é
  da mesma empresa (o nome da fonte vem bem escrito: "BEBIDAS GAMA S.A." vira "Bebidas Gama S.A."; um nome já escrito com
  acento na planilha fica). Se ele não parece ser da empresa daquele CNPJ, o conteúdo da linha não
  muda e ela vai para "conferir na mão": o CNPJ pode estar errado, e trocar o endereço espalharia o erro.
- CNPJ que não está ativo (baixado, inapto, suspenso ou nulo): o conteúdo da linha não muda, só o aviso.
- Nesses dois casos, a escrita segue as mesmas regras (formato do CNPJ, do CEP e do telefone, maiúsculas,
  zero que o Excel comeu). O dado não muda: nenhuma rua, telefone ou e-mail vem da fonte.
- Telefone: se o da planilha é um dos telefones da fonte, fica o da planilha.
- O endereço é decidido em bloco. CEP e complemento da planilha só ficam se ela fala do mesmo lugar que a
  fonte (mesma rua e número). A rua da planilha que os Correios confirmam para o CEP não é trocada.
- Células com fórmula não são lidas nem alteradas.
- Linha sem dados da fonte (CNPJ inválido, vazio, não encontrado ou com erro de consulta) não muda de conteúdo,
  mas recebe as mesmas regras de escrita: CNPJ, rua, número, bairro, UF, cidade, e-mail, CEP e telefone. Um CPF
  na coluna do CNPJ fica como está.
- Linhas de total e cabeçalhos repetidos no meio da planilha ficam como estão e não entram na contagem.

## Regras de escrita

Por extenso (padrão), como os Correios:

- "R. Dr. Arnaldo" vira "Rua Doutor Arnaldo"; "Jd. Paulista" vira "Jardim Paulista"; "PCA" vira "Praça".

Abreviado (em Ajustes):

- Rua, Avenida, Alameda e Rodovia viram R., Av., Al. e Rod. quando o nome tem mais de 5 letras ("Rua Nadir"
  fica; "Rua Brasil" vira "R. Brasil"). Travessa, Praça, Estrada, Setor e os outros tipos ficam por extenso.
- Títulos com ponto: Dr., Drª., Prof., Profª., Eng., Engª., Pres., Pref., Dep., Ver., Cel., Maj., Ten.,
  Cap., Mal., Gal., Com., Des., Sen., Rev. e Distr.
- Bairro: Jardim, Vila, Parque, Alameda e Distrito viram Jd., Vl., Pq., Al. e Distr.

Nas duas escritas:

- Cidade: o nome oficial do IBGE ("SAO PAULO" vira "São Paulo"; "Santa Barbara D Oeste" vira "Santa Bárbara
  d'Oeste").
- Texto todo em maiúsculas ganha maiúsculas e minúsculas e os acentos da base de CEP. Quando a base de CEP
  não tem a palavra, um dicionário do português põe o acento das palavras que só têm uma grafia com acento
  (José, São, Estação, Conceição); palavras que existem com e sem acento (Secretaria, Secretária) ficam
  como estão. Siglas de setor (SBS,
  SQN), rodovias (BR-116), números romanos (Dom Pedro II) e abreviações de quadra e lote (Qd., Lt.) são
  preservadas.
- Complemento escrito junto da rua (Bloco, Sala, Conjunto, Torre, Lote...) vai para a coluna de complemento,
  se houver. Sem essa coluna, fica na rua e o programa avisa. Se o endereço foi trocado pela fonte, o
  complemento era do endereço antigo: ele sai e aparece em "conferir na mão".
- Número vazio vira "S/N"; UF em maiúsculas; e-mail em minúsculas e sem espaços.
- Sem coluna de número, o número continua na rua ("Avenida Paulista, 1000").
- CNPJ, CEP, inscrição estadual e telefone são gravados como texto, para o Excel não comer o zero de novo.

## Ajustes

| Ajuste | Opções (a primeira é o padrão) | No config.local.json |
|---|---|---|
| Origem dos dados | API, Arquivo ou banco, Planilha, Só padronizar | `"fonte": "api"`, `"base_local"`, `"planilha"` ou `"nenhuma"` |
| Pasta da base | `base_receita` | `"base_local": "caminho"` |
| Planilha de referência | nenhuma | `"planilha_referencia": "caminho"` |
| Endereço | por extenso, abreviado | `"abreviar": false` ou `true` |
| CNPJ | só números, com pontuação | `"formatos": {"cnpj": "numeros"}` ou `"pontuado"` |
| CEP | com hífen, só números | `"formatos": {"cep": "hifen"}` ou `"numeros"` |
| Telefone | só números, com pontuação | `"formatos": {"telefone": "numeros"}` ou `"pontuado"` |
| Nome da empresa | manter o da planilha, atualizar pela origem | `"atualizar_nome": false` ou `true` |
| Avisar quando passar de | não avisar | `"limite": {"bairro": 35, "cidade": 30}` (`null` não avisa) |

Duas chaves existem só no arquivo: `"conferir_cep": false` desliga a consulta de CEP (e a grafia com
acento que vem dela), e `"nome_das_cidades": false` desliga a lista do IBGE. A tela grava as escolhas no
`config.local.json`, na pasta do programa. O `config.json` guarda só os padrões e vem com o programa:
atualizar o programa não apaga as suas escolhas. Para voltar aos padrões, apague o `config.local.json`.
Caminhos relativos valem a partir da pasta do programa.

## O que sai do computador

A planilha não sai do computador: nomes, endereços, telefones e e-mails nunca são enviados. Vão pela
internet somente CNPJs e CEPs, e só os que ainda não estão guardados (cada resposta vale 30 dias):

- com a origem **API**, cada CNPJ válido, para a BrasilAPI ou a Minha Receita;
- nas origens API, Arquivo e Planilha, cada CEP com 8 dígitos (da planilha ou da fonte), para a BrasilAPI ou o ViaCEP,
  enquanto a consulta de CEP estiver ligada (o padrão). `"conferir_cep": false` no `config.local.json` desliga
  (não há essa opção na tela);
- com a origem **Só padronizar**, nada sai.

Em qualquer origem, a lista de meses e a base da Receita só são buscadas no servidor da Receita quando você
pede: no instalador, em **Ajustes** > **Baixar dados** ou com `baixar_base.py`.

## Respostas guardadas

Cada resposta da API e da base de CEP fica guardada na pasta `cache`, dentro da pasta do programa, por 30
dias. Conferir de novo dentro desse prazo não consulta a internet; depois dele, a consulta é refeita. O
resultado diz a data dos dados ("consulta de hoje" ou "dados consultados desde 10/11/2026"). Para forçar
dados novos antes disso, apague a pasta `cache`.

## Empresas do exterior

Empresa com UF "EX" (endereço fora do Brasil) não passa pelas regras dos Correios: sem conferência de CEP,
sem nome oficial de cidade, sem aviso de acento. Os dados da fonte entram como vêm, sem espaços sobrando.

## Mensagens de erro e o que fazer

| Mensagem | O que fazer |
|---|---|
| O arquivo está vazio | Abra no Excel, confira se tem dados e salve de novo. |
| A planilha não tem linhas para conferir | O arquivo só tem o cabeçalho, ou não tem nada escrito. Confira se é a aba certa e se os dados estão nela. |
| Formato .txt não é aceito / PDF não é planilha | Exporte do seu sistema como .xlsx ou .csv, ou copie a tabela para o Excel e salve como .xlsx. |
| Arquivo .xls antigo | Abra no Excel e salve como .xlsx. |
| Não consegui abrir o arquivo | O arquivo está corrompido ou protegido por senha. Tire a senha no Excel e salve uma cópia como .xlsx; se não abre nem no Excel, peça o arquivo de novo. |
| A tela já estava aberta | O programa já estava rodando: o navegador abre a mesma tela. Se a porta 8501 é de outro programa, a tela abre sozinha na próxima livre (8502, 8503...). |
| As portas 8501 a 8520 estão ocupadas | Feche algum programa ou abra com outra porta: `abrir.bat --porta 9000` (no Linux e no macOS, `./abrir.sh --porta 9000`). |
| Faltam arquivos do programa | O antivírus costuma pôr arquivos em quarentena: restaure de lá, ou baixe o programa de novo e copie por cima da pasta. Os ajustes e o histórico ficam. |
| A pasta não aceita gravação | O programa guarda o cache e o histórico na própria pasta. Mova a pasta para Documentos. |
| Não deu para baixar o openpyxl | O proxy ou o firewall da empresa bloqueou o pypi.org. Peça para liberar pypi.org e files.pythonhosted.org, ou rode o instalador uma vez em outra rede. Depois disso não precisa mais. |
| O Python 3.10 ou mais novo não foi encontrado | Responda `s` para o instalador baixar o Python só para o seu usuário (sem administrador), ou instale pelo site e marque "Add python.exe to PATH". |
| Sem acesso à API | A internet caiu ou a rede da empresa bloqueia brasilapi.com.br e minhareceita.org. A escrita foi padronizada, mas os dados não foram atualizados. Sem acesso, use a origem **Arquivo ou banco** (baixado em outra rede) ou **Planilha**. |
| Ainda não há dados baixados | Em Ajustes, clique em **Baixar dados** ou em **Escolher pasta**. |
| Sem conexão com o servidor da Receita | Confira a internet e baixe de novo: o download continua de onde parou. |
| config.local.json tem um erro na linha... | Corrija o arquivo ou apague-o para voltar aos padrões. Mudanças feitas nele à mão valem a partir da próxima conferência, sem fechar a tela. |
| Erro ao consultar a Receita (numa linha) | A API não respondeu para aquele CNPJ. Confira de novo: o que já foi consultado não é refeito. |

Para abrir sem que o navegador abra sozinho, use `--sem-navegador` (por exemplo `./abrir.sh --porta 8502
--sem-navegador`) e digite o endereço no navegador.

## Avisos de "conferir na mão"

| Aviso | O que quer dizer | O que fazer |
|---|---|---|
| CNPJ inválido | Os dígitos verificadores não batem, ou o tamanho está errado. | Pegar o CNPJ certo no cadastro da empresa ou na nota fiscal. |
| CNPJ vazio / CNPJ não informado | A linha não tem CNPJ. | Completar, se for empresa. |
| CPF na coluna do CNPJ | O número tem 11 dígitos: é pessoa física. | Nada, se for mesmo pessoa física. CPF não é conferido. |
| CNPJ parece estragado pelo Excel | Notação científica ou zeros no fim: o Excel arredondou. | Pegar o valor de novo no sistema de origem. |
| CNPJ repetido na planilha | O mesmo CNPJ aparece em mais de uma linha. | Ver se é filial cadastrada duas vezes ou erro de cópia. |
| CNPJ não existe na Receita (ou na referência) | A fonte não conhece o CNPJ. Com Planilha como origem, o CNPJ não está na sua planilha de referência. | Conferir o número, ou completar a referência. |
| Erro ao consultar a Receita | A API não respondeu. | Conferir de novo; o que já foi consultado não é refeito. |
| CNPJ baixado, inapto, suspenso, nulo | A empresa não está ativa. O conteúdo da linha não mudou; só a escrita. | Decidir se o cadastro continua. |
| Nome não bate com o CNPJ | O nome da planilha não parece ser da empresa desse CNPJ. O conteúdo da linha não mudou; só a escrita. | Conferir se o CNPJ é dessa empresa. Marcas muito curtas podem cair aqui sem erro. |
| Acentos não confirmados | O texto veio em maiúsculas e nenhuma fonte tem a grafia com acento. | Conferir a grafia. |
| Rua diverge da Receita (planilha mantida), e o mesmo para Bairro, Cidade e CEP | A fonte diz outra coisa, mas os Correios confirmam a planilha. Com Planilha como origem, o texto diz "referência". | Ver qual está certo; a planilha ficou como estava. |
| CEP aponta para outra rua / outra cidade / outro estado | Pela base de CEP, o CEP final é de outra rua, cidade ou estado. Cada linha tem no máximo um aviso de CEP, o que explica a causa. | Conferir nos Correios; às vezes o aviso traz um palpite com o CEP certo. |
| CEP não encontrado na base de CEP / Não deu para consultar o CEP | A base de CEP não conhece o CEP, ou não respondeu. | Conferir nos Correios, ou conferir de novo mais tarde. |
| CEP de outro estado | O CEP não está na faixa de CEPs do estado informado. | Conferir o CEP e a UF. |
| Complemento na rua | Sem coluna de complemento, o complemento ficou junto da rua. | Nada, ou criar a coluna Complemento na planilha. |
| Complemento do endereço antigo removido | O endereço foi trocado e o complemento era do endereço antigo. | Ver se o complemento ainda vale no endereço novo. |
| Complemento já tinha outro texto | A coluna de complemento já tinha algo; os dois foram juntados. | Ajustar o texto. |
| Receita sem rua: endereço da planilha mantido | A fonte não tem logradouro (comum em MEI). | Conferir o endereço. |
| Telefone com DDD inexistente | O DDD não existe no Brasil. | Corrigir o telefone. |
| IE com dígitos inválidos | A inscrição estadual não passa no dígito verificador (SP, DF e PR). | Pegar a IE certa. |
| Bairro ou cidade passa de N caracteres | Maior que o limite escolhido em Ajustes. | Abreviar na mão para caber no seu sistema. |
| Linha de cabeçalho repetida / Linha que não parece cadastro | Cabeçalho no meio da planilha, ou linha de total. Fica como está e não entra em "linhas conferidas"; aparece nesta lista só para você saber que foi pulada. | Nada. |

## Limitações

- A inscrição estadual só é conferida em SP, DF e PR. Nos outros estados ela não é verificada.
- A BrasilAPI responde até para CEP inexistente, então "CEP não encontrado" é raro e não prova que o CEP existe.
- A base mensal da Receita tem dados de até um mês atrás.
- Siglas curtas no nome da rua (como "Avenida FAB") podem sair só com a primeira letra maiúscula quando a base
  de CEP não confirma a grafia.

## Desenvolvimento

```
.venv\Scripts\python.exe -m unittest discover -s tests
```

Os testes não usam a internet: as respostas das fontes são simuladas.

| Arquivo | Papel |
|---|---|
| `app.py`, `web/index.html` | tela no navegador (servidor local, sem dependências além do Python) |
| `conferir.py` | uso pelo terminal |
| `baixar_base.py` | baixa a base mensal da Receita |
| `instalar.bat`, `abrir.bat`, `instalar.sh`, `abrir.sh` | instalar e abrir com dois cliques |
| `conferidor/colunas.py` | acha cabeçalho, primeira linha de dados e colunas |
| `conferidor/conferencia.py` | conferência linha a linha |
| `conferidor/endereco.py` | comparação de endereços (planilha, fonte e base de CEP) |
| `conferidor/padronizacao.py` | regras de escrita |
| `conferidor/documentos.py` | dígitos verificadores de CNPJ e inscrição estadual |
| `conferidor/fontes.py` | fontes de CNPJ, CEP e municípios |
| `conferidor/config.py` | leitura dos padrões (`config.json`) e das escolhas (`config.local.json`) |
| `exemplo/` | planilha e respostas inventadas, usadas nos testes e no exemplo da tela |
