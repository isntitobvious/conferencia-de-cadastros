# Guias

## Trocar a origem dos dados

A origem dos dados é de onde vêm as informações usadas para corrigir a planilha. Ela aparece embaixo da área
de soltar ("Origem de dados: API") e se troca em **Ajustes** > **Origem dos dados**. Há quatro opções.

**API** é o padrão e não precisa de nada. O programa consulta a BrasilAPI e, quando ela está ocupada, a
Minha Receita. As duas são gratuitas, não pedem cadastro nem chave, e repassam os dados abertos da Receita
Federal. O único limite é de consultas por minuto, cerca de 0,4 segundo por CNPJ: 5.000 CNPJs levam perto de
35 minutos na primeira vez. Cada resposta fica guardada no computador, então conferir de novo é rápido.

**Arquivo ou banco de dados** usa a base completa da Receita guardada no próprio computador. Não tem limite
de consultas e não depende da API. Escolha essa opção e clique em **Baixar dados** para baixar o mês mais
recente, ou em **Escolher pasta** se você já tem os arquivos em algum lugar. Veja o guia seguinte.

**Planilha** usa um cadastro seu como referência, por exemplo a exportação do seu sistema de gestão. Clique
em **Escolher planilha** e selecione o arquivo (.xlsx, .xlsm ou .csv). Ele precisa ter uma coluna de CNPJ;
as outras colunas são reconhecidas como na planilha conferida. Uma coluna "Situação" (ativa, baixada...) é
opcional: sem ela, todo CNPJ da referência conta como ativo. CNPJ que não está na referência aparece em
"conferir na mão", e os textos do resultado dizem "referência" no lugar de "Receita".

**Só padronizar** não busca dado nenhum: só arruma a escrita da planilha com as regras escolhidas, e nada sai
do computador.

Clique em **Salvar**. A escolha vale até ser trocada de novo.

## Baixar a base de CNPJ

A Receita Federal publica todo mês os dados abertos de CNPJ de todas as empresas do país. Com eles no
computador, a conferência não depende de API, não tem limite de consultas e funciona com a internet
instável. Compensa para quem confere planilhas grandes com frequência. Para uso eventual, a API basta.

Há dois jeitos de baixar:

- **Na instalação.** No fim, o instalar.bat pergunta se você quer baixar a base. Responda **s** para baixar o
  mês mais recente. Se responder não, nada muda: o programa usa a API.
- **Pela tela, a qualquer momento.** Em **Ajustes** > **Arquivo ou banco de dados** > **Baixar dados**.
  A barra mostra quanto já foi baixado.

O download tem cerca de 7 GB e é sempre o mesmo conjunto, de um mês só. São os 10 arquivos de
Estabelecimentos (endereço, telefone, e-mail e situação), os 10 de Empresas (razão social) e o de Municípios.
Os outros arquivos da Receita, como Sócios e Simples, não são usados na conferência e não são baixados. Se o download parar no meio, mande baixar de novo: ele continua de onde parou.

Pelo terminal, `.venv\Scripts\python.exe baixar_base.py` baixa o mês mais recente, e `baixar_base.py --listar`
mostra os meses que a Receita tem publicados.

Os arquivos ficam na pasta `base_receita`, numa subpasta com o mês (`base_receita/2026-11`). O programa sempre
usa o mês mais recente que estiver completo. Meses antigos podem ser apagados. Para atualizar, baixe de novo
no mês seguinte.

A base vem toda em maiúsculas e sem acento. Para escrever "Rua Voluntários da Pátria" com acento, o programa
consulta a base de CEP pela internet. Sem internet, a conferência funciona igual e marca como "Acentos não
confirmados" o que não deu para confirmar.

## Escolher a escrita do endereço e os formatos

Em **Ajustes**:

- **Endereço:** **Por extenso** escreve como os Correios ("Rua Doutor Arnaldo", "Jardim Paulista"). É o
  padrão e o que mais combina com as bases oficiais. **Abreviado** usa R., Av., Al., Rod., títulos como Dr. e
  Prof., e Jd., Vl., Pq. no bairro.
- **CNPJ:** só números (90234567000034) ou com pontuação (90.234.567/0000-34).
- **CEP:** com hífen (01001-000) ou só números (01001000).
- **Telefone:** só números (1110001234) ou com pontuação ((11) 1000-1234).
- **Nome da empresa:** **Manter o da planilha** (padrão) ou **Atualizar pela origem dos dados**. Atualizando,
  o nome vem da fonte bem escrito ("BEBIDAS GAMA S.A." vira "Bebidas Gama S.A."), mas só quando a planilha e a fonte falam
  da mesma empresa; se o nome não bate, a linha fica como está e vai para "conferir na mão".
- **Avisar quando passar de:** se o seu sistema tem limite de tamanho para bairro ou cidade, ponha o número de
  caracteres. O que passar vai para "conferir na mão". Em branco, não avisa.

As escolhas valem para todas as linhas e aparecem na linha "Regras" embaixo da área de soltar, para você saber
o que está em vigor antes de conferir. A [referência](referencia.md#regras-de-escrita) tem todas as regras de
escrita.

## Recuperar uma conferência antiga

Cada conferência fica guardada em **Histórico**, no canto de cima: data, nome da planilha, quantas linhas,
quantas mudaram e quantas precisam de conferência na mão. Os links baixam de novo a planilha corrigida e o
relatório. Ficam as 30 mais recentes; quando entra uma nova, a mais antiga sai. Os arquivos estão na pasta
`historico`, dentro da pasta do programa.

## Conferir pelo terminal

Para automatizar, a conferência também roda sem a tela:

```
.venv\Scripts\python.exe conferir.py minha_planilha.xlsx
```

No Linux e no macOS, use `.venv/bin/python`. O resultado vai para a pasta `saida`, com data e hora no nome:
`minha_planilha_conferida_AAAAMMDD_HHMM.xlsx` e `minha_planilha_relatorio_AAAAMMDD_HHMM.xlsx`. A opção
`--saida` troca a pasta, e `--colunas` só mostra as colunas reconhecidas, sem conferir. As regras e a origem
dos dados são as mesmas escolhidas em Ajustes. `conferir.py --help` lista tudo.

## Ligar uma fonte própria

Quem programa em Python pode ligar outra fonte de CNPJ, como o banco de dados da empresa ou uma API paga.
Uma fonte é uma classe com um nome e um método `buscar(cnpj)` que devolve uma `Consulta`, definida em
`conferidor/fontes.py`:

```python
from conferidor.fontes import Consulta


class MinhaFonte:
    nome = "Banco da empresa"   # é o que aparece na coluna Origem e em Ajustes
    referencia = True           # opcional: os avisos dizem "referência" em vez de "Receita"

    def buscar(self, cnpj):
        dados = ...   # consulta sua API, banco ou arquivo
        if dados is None:
            return Consulta(cnpj, "nao_encontrado", fonte=self.nome)
        return Consulta(
            cnpj, "ok", fonte=self.nome,
            situacao="ATIVA",   # ATIVA, BAIXADA, INAPTA, SUSPENSA ou NULA
            dados={"razao_social": ..., "nome_fantasia": ..., "rua": ..., "numero": ..., "bairro": ...,
                   "cidade": ..., "cep": ..., "uf": ..., "telefone": ..., "email": ...},
            telefones=[...],   # todos os telefones, com DDD
        )
```

Campo que a fonte não tem pode ficar vazio: a conferência mantém o da planilha. Em erro de rede ou de
acesso, devolva `Consulta(cnpj, "erro", fonte=self.nome, erro="o que houve")`. Se a fonte trabalha melhor em
lote, crie também `preparar(cnpjs, progresso)`: ele é chamado uma vez, antes das consultas, com todos os
CNPJs da planilha.

Para ligar, salve a classe num arquivo novo (por exemplo `conferidor/minha_fonte.py`) e acrescente a opção
em `montar_fontes`, no arquivo `conferidor/config.py`:

```python
elif cfg["fonte"] == "minha":
    from .minha_fonte import MinhaFonte
    cnpj = MinhaFonte()
```

Depois, ponha `"fonte": "minha"` no `config.local.json`.
