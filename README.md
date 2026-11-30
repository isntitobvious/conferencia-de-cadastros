# Conferência de cadastros

![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-informational) ![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-informational)

**Quer testar sem instalar?** Tem uma versão online no meu portfólio: [abrir](https://bymatheuslima.com/).

Confere planilhas de clientes e fornecedores pelo CNPJ. Atualiza endereço, telefone e e-mail com os dados
públicos da empresa, padroniza a escrita e separa o que precisa de conferência humana.

**Experimentar agora:** o [tutorial](docs/tutorial.md) usa uma planilha de exemplo com dados inventados, sem internet.

![Resultado de uma conferência](docs/imagens/3-o-que-mudou.png)

## Começar

1. **Baixar.** Em <https://github.com/isntitobvious/conferencia-de-cadastros>, **Code** > **Download ZIP**, e descompacte em
   qualquer pasta (ou `git clone https://github.com/isntitobvious/conferencia-de-cadastros`).
2. **Instalar.** No Windows, dois cliques em **instalar.bat**. No Linux e no macOS, `./instalar.sh`. No fim,
   ele pergunta uma vez se quer baixar a base da Receita (cerca de 7 GB, opcional): responda **n** para usar a
   API.
3. **Abrir.** Sempre pelo **abrir.bat** (ou `./abrir.sh`). A tela abre no navegador.

Se o Windows mostrar "O Windows protegeu o computador" (acontece com arquivos baixados), clique em **Mais
informações** > **Executar assim mesmo**. Não precisa de administrador: tudo fica dentro da pasta do programa.

O instalador precisa do Python 3.10 ou mais novo e avisa se ele faltar (<https://www.python.org/downloads/>;
no Windows, marque "Add python.exe to PATH" ao instalar). Para testar sem arriscar dado
nenhum, clique em **Experimentar com uma planilha de exemplo** na primeira tela; o
[tutorial](docs/tutorial.md) segue esse caminho passo a passo.

## Como funciona

```mermaid
flowchart LR
    A[Planilha .xlsx ou .csv] --> B[Reconhece as colunas]
    B --> C{Origem dos dados}
    C -->|API| D[Dados da empresa]
    C -->|Arquivo da Receita| D
    C -->|Sua planilha| D
    D --> E[Compara e padroniza]
    E --> F[Planilha corrigida]
    E --> G[O que mudou]
    E --> H[Conferir na mão]
```

A planilha original nunca é alterada: o resultado é sempre um arquivo novo. A tela mostra, linha a linha, o
que mudou e por quê, e lista o que o programa não quis decidir sozinho.

## De onde vêm os dados

| Origem | Custo | O que vai pela internet | Atualização | Quando usar |
|---|---|---|---|---|
| API (padrão) | grátis, sem cadastro | CNPJs e CEPs¹ | na hora | uso do dia a dia; nada para configurar |
| Arquivo da Receita | grátis, cerca de 7 GB de disco | CEPs¹ | mensal | planilhas grandes, conferência frequente ou sem internet |
| Sua planilha | grátis | CEPs¹ | a sua | quando o cadastro de referência é o do seu sistema |
| Só padronizar | grátis | nada | não se aplica | só arrumar a escrita, sem buscar dado nenhum |

¹ Detalhes em [Os dados saem do meu computador?](#perguntas-frequentes). A base da Receita só é baixada quando
você pede, em qualquer origem.

A origem se troca em **Ajustes**. A base da Receita é opcional e vai sendo atualizada assim:

```mermaid
flowchart TD
    A[Instalação pergunta se quer a base] -->|sim| B[Baixa o mês mais recente]
    A -->|não| C[Usa a API]
    B --> D[Passa a usar a base sozinho]
    E[Botão Baixar dados em Ajustes] --> F[Baixa o mês novo]
    F --> G[Usa sempre o mês mais recente completo]
```

## O que muda e o que nunca muda

Muda: endereço, telefone e e-mail desatualizados (vindos da origem dos dados), a escrita (por extenso ou
abreviada, acentos, CEP, telefone e CNPJ no formato escolhido, nome oficial da cidade) e os zeros que o Excel
comeu.

Nunca muda: a planilha original; o nome da empresa, a não ser que você peça em Ajustes; linhas de empresa
baixada ou com nome que não bate com o CNPJ (só a escrita); células com fórmula; dado que a fonte não tem.

## Perguntas frequentes

**Os dados saem do meu computador?** A planilha não sai do computador: nomes, endereços, telefones e e-mails nunca são enviados. Vão pela
internet somente CNPJs e CEPs, e só os que ainda não estão guardados (cada resposta vale 30 dias):

- com a origem **API**, cada CNPJ válido, para a BrasilAPI ou a Minha Receita;
- nas origens API, Arquivo e Planilha, cada CEP com 8 dígitos (da planilha ou da fonte), para a BrasilAPI ou o ViaCEP,
  enquanto a consulta de CEP estiver ligada (o padrão). `"conferir_cep": false` no `config.local.json` desliga
  (não há essa opção na tela);
- com a origem **Só padronizar**, nada sai.

Em qualquer origem, a lista de meses e a base da Receita só são buscadas no servidor da Receita quando você
pede: no instalador, em **Ajustes** > **Baixar dados** ou com `baixar_base.py`.

**Quanto demora?** Pela API, cerca de 0,4 segundo por CNPJ na primeira vez: 1.000 CNPJs levam uns 7 minutos
e 5.000, perto de 35. As respostas ficam guardadas por 30 dias, então conferir de novo é quase instantâneo.
Com a base da Receita no computador, a primeira conferência do mês lê os arquivos uma vez e as seguintes são
rápidas.

**A planilha do meu sistema não foi reconhecida.** Abra **Colunas reconhecidas**, embaixo do nome do arquivo: cada campo
tem um menu para escolher a coluna certa, ou "Não tem na planilha". Cabeçalhos em português, em inglês e
códigos comuns de sistemas de gestão são reconhecidos automaticamente.

**Por que há itens em "Conferir na mão"?** São casos em que trocar o dado sozinho poderia piorar: CNPJ
inválido, empresa baixada, nome que não bate com o CNPJ, CEP de outra cidade. Cada aviso diz o que conferir; a
[referência](docs/referencia.md#avisos-de-conferir-na-mão) explica todos.

**Como atualizo a base da Receita?** Em **Ajustes** > **Arquivo ou banco de dados** > **Baixar dados**, uma
vez por mês. O programa passa a usar o mês novo automaticamente.

**Uma conferência ficou para trás?** Em **Histórico** ficam as 30 últimas, com a planilha corrigida.

## Documentação

- [Tutorial](docs/tutorial.md): a primeira conferência, passo a passo.
- [Guias](docs/guias.md): trocar a origem dos dados, baixar a base, formatos, histórico, terminal, fonte própria.
- [Referência](docs/referencia.md): regras, colunas reconhecidas, ajustes, mensagens de erro e avisos.
- [Como funciona](docs/como-funciona.md): como o programa decide o que trocar.

## Fontes dos dados e créditos

- **CNPJ:** Cadastro Nacional da Pessoa Jurídica, dados abertos publicados pela Receita Federal do Brasil
  (<https://arquivos.receitafederal.gov.br/index.php/s/gn672Ad4CF8N6TK>), dentro da política de dados abertos
  do governo federal (Decreto nº 8.777/2016). O programa não inclui nem redistribui esses dados: baixa direto
  do servidor oficial, e só quando você pede.
- **APIs de CNPJ:** BrasilAPI (<https://brasilapi.com.br>) e Minha Receita (<https://minhareceita.org>),
  cada uma com os próprios termos de uso.
- **CEP:** BrasilAPI e ViaCEP (<https://viacep.com.br>).
- **Lista de municípios** (`conferidor/dados/municipios.txt.gz`): IBGE, API de localidades
  (<https://servicodados.ibge.gov.br>).
- **Listas de palavras com e sem acento** (`conferidor/dados/com_acento.txt.gz` e `sem_acento.txt.gz`): geradas a
  partir do dicionário de português do pyspellchecker (licença MIT).

## Desenvolvimento

Para rodar os testes:

```
.venv\Scripts\python.exe -m unittest discover -s tests     # Windows
.venv/bin/python -m unittest discover -s tests             # Linux e macOS
```

Os testes não usam a internet. Mais detalhes na [referência](docs/referencia.md#desenvolvimento).

## Licença

MIT, só para o código do programa; os dados são das fontes acima. Veja [LICENSE](LICENSE).
