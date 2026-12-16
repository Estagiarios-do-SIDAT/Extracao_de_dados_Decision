# Consulta consolidada do Power BI — Decision

Documentação da fonte de dados usada no painel de FAIA e FARC da Decision.

Escrita para quem vai **usar** o painel, não para quem escreveu o SQL. A regra de
cálculo de cada indicador está em [faia-farc-calculation.md](../docs/faia-farc-calculation.md).

---

## Índice

1. [Finalidade](#1-finalidade)
2. [Consulta de referência](#2-consulta-de-referência)
3. [Como usar no Power BI](#3-como-usar-no-power-bi)
4. [Power BI e SQL Server](#4-power-bi-e-sql-server)
5. [Período da consulta](#5-período-da-consulta)
6. [Saída](#6-saída) — inclui [Data Entrada Grupo Decision](#61-data-entrada-grupo-decision)
7. [Diferença para a consulta manual](#7-diferença-para-a-consulta-manual)
8. [`Data de Encerramento Decision`](#8-data-de-encerramento-decision)
9. [Desempenho](#9-desempenho)
10. [Conferência](#10-conferência)
11. [Cuidados](#11-cuidados)
12. [Limitações](#12-limitações)
13. [Manutenção no Power Query](#13-manutenção-no-power-query)
14. [Feriados no painel (FeriadosTCU)](#14-feriados-no-painel-feriadostcu)
15. [Carga completa (sem atualização incremental)](#15-carga-completa-sem-atualização-incremental)

Há uma versão desta documentação em HTML, para exibir dentro do painel no visual
**HTML Content**: `powerbi/documentacao-powerbi-decision.html`. Ela deriva
deste arquivo; se os dois divergirem, **vale este**.

---

## 1. Finalidade

A consulta reúne, em **uma linha por chamado**:

```text
dados do chamado
resultado do FAIA
resultado do FARC
```

Ela devolve **um único resultado**, com **31 colunas**. Não traz tabelas de
diagnóstico nem resultados intermediários.

Arquivos:

```text
powerbi/consulta_faia_farc_power_bi.m     A consulta do painel (Power Query M) — a única que vai para o Power BI
queries/consulta_faia_farc_painel.sql     consulta de referência do painel: o SQL que o .m executa (fonte do .m; testes)
```

O `.m` lê o calendário da consulta `FeriadosTCU` do próprio PBIX, valida e
executa o SQL com o parâmetro `@Feriados`. Ele é **gerado** a partir de
`queries/consulta_faia_farc_painel.sql` por `tools/gerar_powerbi_m.ps1`; o SQL
não se cola no Power BI, e o `tools/verificar_feriados.ps1` acusa `.m`
desatualizado. Para gerar de novo:

```powershell
.\tools\gerar_powerbi_m.ps1 -Consulta .\queries\consulta_faia_farc_painel.sql -Saida .\powerbi\consulta_faia_farc_power_bi.m
```

---

## 2. Consulta de referência

A **referência funcional** continua sendo a consulta manual:

```text
queries/consulta_faia_farc.sql
```

A versão do Power BI **não reimplementa** nenhum cálculo. O motor — FAIA, FARC,
motores de rotina e de status, suspensões, calendário, feriados, terminais,
posse/reposse — é o mesmo. O que muda é o período e o formato de saída
(ver [seção 7](#7-diferença-para-a-consulta-manual)).

Quando houver dúvida sobre **como** um número é calculado, a resposta está na
consulta manual e em [faia-farc-calculation.md](../docs/faia-farc-calculation.md).

### De onde vêm os dados

| Tabela | Papel |
|---|---|
| `dbo.call_req` | O chamado: tipo, severidade, status, categoria, abertura, fechamento |
| `dbo.act_log` | O histórico de eventos: mudanças de status, transferências de grupo, solução, envio de pesquisa. É daqui que saem quase todos os marcos de tempo |
| `dbo.ca_contact` | Nomes de pessoas e grupos |
| `dbo.cr_stat`, `dbo.pri`, `dbo.prob_ctg` | Dicionários de status, severidade e categoria |
| `dbo.grpmem` | Composição dos grupos |
| `dbo.audit_log`, `dbo.View_Audit_Group` | Histórico de grupo, **quando existirem** na instalação. São opcionais: a consulta testa a existência antes de usar |

Todo o processamento intermediário acontece em **tabelas temporárias** com
sufixo `_DEC`. Nada é gravado em tabela permanente — a consulta é **somente
leitura**.

---

## 3. Como usar no Power BI

O SQL não é colado em **Instrução SQL**: os feriados vêm da consulta
`FeriadosTCU` do PBIX e chegam ao SQL como parâmetro. A consulta do painel é o
`.m`:

1. Crie a consulta do calendário: **Página Inicial → Nova Fonte → Consulta Nula
   → Editor Avançado**, cole `powerbi/FeriadosTCU.m`, renomeie a consulta para
   `FeriadosTCU` e desmarque **Habilitar carga** (ver
   [seção 14](#14-feriados-no-painel-feriadostcu)).
2. **Nova Fonte → Consulta Nula → Editor Avançado** e cole o conteúdo inteiro de
   `consulta_faia_farc_power_bi.m`.
3. Não há link nem arquivo a configurar: o `.m` lê `FeriadosTCU`.
4. Credenciais: só o SQL Server, como hoje.
5. Carregue e, na primeira vez, confira a quantidade de chamados
   (ver [seção 10](#10-conferência)).
6. Nas próximas vezes, basta **Atualizar**: o período se ajusta sozinho
   (ver [seção 5](#5-período-da-consulta)) e o calendário `FeriadosTCU` é lido de novo.
7. Na primeira atualização depois de qualquer mudança no texto SQL, o Power BI
   pede para **aprovar a execução da consulta nativa**. Isso é esperado.

Não é preciso ajustar datas a cada mês. Consulta `FeriadosTCU` ausente ou
com linha inválida **falha a atualização** com mensagem; o painel nunca é
calculado sem feriados. Detalhes na [seção 14](#14-feriados-no-painel-feriadostcu).

---

## 4. Power BI e SQL Server

### Quem executa a consulta

O `.sql` é **T-SQL puro**. O `.m` só lê e valida o arquivo de feriados e envia
o SQL com o parâmetro `@Feriados`.

```text
A consulta é usada pelo Power BI, mas é executada pelo SQL Server.
O Power BI envia o script pelo conector, com o parâmetro @Feriados, e importa o resultado.
```

O Power BI **não calcula nada**: abre a conexão, manda o texto do script e a
lista de feriados, espera e recebe o result set final. O mesmo script roda
integralmente no SSMS, com `@Feriados` declarado (ver abaixo).

### O banco precisa ser o `mdb`

Todas as referências a tabelas são de **duas partes** (`dbo.call_req`,
`dbo.act_log`, …), e nomes de duas partes se resolvem no **banco atual da
sessão**. Por isso o script começa com `USE mdb;` — assim ele não depende do
cliente. No Power BI a instrução é inofensiva, porque a conexão já aponta para o
`mdb`.

Fora do `mdb`, o lote inteiro falharia na compilação com
`Msg 208 — Invalid object name`, e **nada** seria devolvido.

### Como rodar no SSMS

1. Conecte no mesmo servidor usado pelo Power BI.
2. Confirme `mdb` na caixa de banco de dados.
3. Gere uma cópia com os feriados declarados
   (`.\tools\executar_consulta.ps1 -Consulta .\queries\consulta_faia_farc_painel.sql -GerarSql C:\temp\painel.sql`),
   abra-a **inteira** e execute **sem selecionar trecho**. Executar só um
   pedaço quebra a consulta: as temporárias dos blocos anteriores não existiriam.
   O arquivo original, sem `@Feriados`, falha com
   `Must declare the scalar variable "@Feriados"`.
4. Basta permissão de leitura nas tabelas acima e de criar temporária em
   `tempdb`.
5. Não é preciso sessão limpa: as temporárias têm sufixo `_DEC` e cada bloco
   começa com `IF OBJECT_ID(...) DROP TABLE`.

### Se der erro no SSMS

| Erro | Causa provável | O que fazer |
|---|---|---|
| `Msg 208 — Invalid object name 'dbo.call_req'` | Sessão em outro banco | Selecionar `mdb`; conferir se o `USE mdb;` foi colado junto |
| `Msg 207 — Invalid column name` | Temporária antiga de outra versão do script ainda viva na sessão | Abrir sessão nova e repetir; se persistir, é defeito do arquivo |
| `Msg 1088 / objeto #... não existe` | Foi executado só um trecho selecionado | Executar o arquivo inteiro |
| `Must declare the scalar variable "@Feriados"` | Arquivo executado sem a lista de feriados | Gerar a cópia com `tools/executar_consulta.ps1 -GerarSql` |
| `Feriados: @Feriados vazio ou invalido` / `data fora do formato` | Lista de feriados vazia ou com data inválida | Corrigir `powerbi/FeriadosTCU.m` e rodar `tools/atualizar_calendario_sql.ps1` ([seção 14](#14-feriados-no-painel-feriadostcu)) |
| Demora muito | Volume ou bloqueio | Ver [seção 9](#9-desempenho) |

Ao relatar um problema, informe **cliente**, **banco atual**, **usuário**,
**mensagem completa com o número da linha** e se o arquivo foi executado inteiro.

---

## 5. Período da consulta

O período é **automático**. Não há data para editar a cada mês.

- A consulta devolve os chamados **encerrados nos últimos 12 meses até hoje**.
- A cobertura é controlada por um único número, `@CoberturaMeses`, que é a
  **primeira instrução** do SQL. O padrão é `12`.
- As datas são interpretadas no **horário do Brasil (GMT-3)**. O SDM grava em
  UTC; a consulta converte.
- Não há data fixa no código: tudo deriva do relógio do servidor no momento da
  atualização.

### Limites exatos

```text
início  INCLUSIVO   hoje menos @CoberturaMeses meses, às 00:00:00
fim     EXCLUSIVO   AMANHÃ às 00:00:00
```

O intervalo é **semiaberto** — `>= início` e `< fim`. O fim é **amanhã**, e não
hoje, porque o filtro é por instante de fechamento: com o fim em "hoje 00:00" o
dia corrente ficaria inteiro de fora, e com "hoje 23:59:59" perder-se-ia o último
segundo. Assim **tudo que fechou hoje entra**, sem duplicar a borda.

**Exemplo, atualizando em 18/09/2026:**

```text
janela = 18/09/2025 00:00:00  até  19/09/2026 00:00:00 (exclusivo)
       = chamados encerrados de 18/09/2025 até 18/09/2026, inclusive
```

No dia seguinte a janela anda um dia, sozinha.

### O que o período faz e o que não faz

**O filtro usa a data de fechamento do chamado** (`close_date`): entra no
resultado todo chamado que **fechou** dentro da janela.

> O período **seleciona quais chamados entram**. Ele **não corta** os tempos
> calculados.

Se um chamado fechou dentro da janela mas foi aberto antes dela, o FAIA e o FARC
são calculados sobre a vida inteira do chamado.

**Meses de borda.** A janela começa no mesmo dia do mês em que se atualiza. Ao
agrupar o painel por mês, o **primeiro** mês aparece parcial (do dia de início
em diante) e o **mês corrente** também, porque ainda não terminou. Não é defeito.

### Mudar a cobertura

Para 6, 18 ou 24 meses, troca-se só o número de `@CoberturaMeses`. O passo a
passo no Power Query está na [seção 13](#13-manutenção-no-power-query).

| Cobertura desejada | Linha do SQL |
|---|---|
| 6 meses | `DECLARE @CoberturaMeses int = 6;` |
| 12 meses (padrão) | `DECLARE @CoberturaMeses int = 12;` |
| 18 meses | `DECLARE @CoberturaMeses int = 18;` |
| 24 meses | `DECLARE @CoberturaMeses int = 24;` |

Nenhuma regra de negócio depende desse número. Cobertura maior significa mais
chamados e mais tempo de atualização. Antes de ir além de 12 meses, confira se os
feriados do período mais antigo estão no calendário `FeriadosTCU` — ver
[`powerbi/FeriadosTCU.m`](FeriadosTCU.m).

---

## 6. Saída

```text
1 result set
1 linha por SDM
31 colunas
FAIA e FARC juntos, na mesma linha
```

As 31 colunas, na ordem em que saem:

| # | Coluna | Origem |
|---|---|---|
| 1 | `SDM` | compartilhada |
| 2 | `Tipo Chamado` | compartilhada |
| 3 | `Severidade` | compartilhada |
| 4 | `Status` | compartilhada |
| 5 | `Categoria` | compartilhada |
| 6 | `Responsável Abertura` | compartilhada |
| 7 | `Responsável Atendimento` | compartilhada |
| 8 | `Resumo` | compartilhada |
| 9 | `Item de Configuração` | compartilhada |
| 10 | `Data de Abertura` | compartilhada |
| 11 | `Data Entrada Grupo Decision` | compartilhada — ver [seção 6.1](#61-data-entrada-grupo-decision) |
| 12 | `Data de Encerramento Total do Chamado` | compartilhada |
| 13 | `Data de Encerramento Decision` | compartilhada — ver [seção 8](#8-data-de-encerramento-decision) |
| 14 | `Tempo Total Decision` | compartilhada |
| 15 | `Tempo Suspenso` | compartilhada |
| 16 | `Data Captura` | FAIA |
| 17 | `Tempo Primeiro Atendimento` | FAIA |
| 18 | `Primeiro Atendimento Excedido` | FAIA |
| 19 | `Meta Primeiro Atendimento` | FAIA |
| 20 | `Indicador Reabertura` | FAIA |
| 21 | `Acordo Prazo` | FAIA (reservada, sempre `-`) |
| 22 | `Acordo Qualidade` | FAIA (reservada, sempre `-`) |
| 23 | `Justificativa` | FAIA (reservada, sempre `-`) |
| 24 | `nHR_FAIA` | FAIA |
| 25 | `FAIA` | FAIA |
| 26 | `Data Resolução` | FARC |
| 27 | `Tempo de Atendimento` | FARC |
| 28 | `Tempo Atendimento Excedido` | FARC |
| 29 | `Meta Atendimento` | FARC |
| 30 | `nHR_FARC` | FARC |
| 31 | `FARC` | FARC |

`Item de Configuração` é o IC associado ao chamado no SDM — o campo *Item de
configuração* da tela do chamado. Chamado sem IC fica com a coluna vazia.

Um chamado que exista só no escopo do FARC aparece com as colunas do FAIA
**vazias** — ele não some do resultado.

### 6.1 Data Entrada Grupo Decision

Marca **quando o chamado caiu no grupo Fornecedores - Decision**, sempre na
**primeira** entrada. Se o chamado saiu e voltou ao grupo, a coluna continua
mostrando a primeira vez.

É uma coluna diferente de `Data Captura`, e não a substitui:

| Coluna | O que marca |
|---|---|
| `Data de Abertura` | Abertura do chamado no SDM, em qualquer grupo |
| `Data Entrada Grupo Decision` | Quando o chamado passou a ser da Decision |
| `Data Captura` | Primeira ida para "Em andamento", quando alguém começou a atuar |

Quando o chamado **nasce** no grupo, a entrada coincide com a abertura. Quando
chega por transferência, fica entre a abertura e o momento em que a Decision
assumiu o atendimento.

No período conferido as três aparecem em ordem crescente em todos os chamados,
mas isso é um **resultado observado**, não uma restrição imposta pela consulta:
cada coluna vem de uma fonte própria.

Chamado sem registro de entrada no histórico fica com a coluna **vazia**, do
mesmo modo que `Data Captura` fica vazia quando não houve captura.

A coluna é informativa: nenhum tempo, meta, `nHR` ou valor de FAIA/FARC muda por
causa dela.

---

## 7. Diferença para a consulta manual

| | Consulta manual | Consulta Power BI |
|---|---|---|
| Arquivo | `queries/consulta_faia_farc.sql` | `queries/consulta_faia_farc_painel.sql` (executada pelo `powerbi/consulta_faia_farc_power_bi.m`) |
| Período | **Digitado à mão** (`@InicioBrasil` / `@FimBrasil`, fim inclusivo `23:59:59`) | **Automático**: últimos `@CoberturaMeses` meses até hoje, fim exclusivo em amanhã 00:00 |
| Saída | Várias janelas opcionais por categoria, mais bloco de diagnóstico | **Um** result set, sem filtro de categoria |
| Uso | Execução e análise pontual de um período | Atualização do painel |
| Regra de cálculo | **A mesma** | **A mesma** |

O recorte por G1, G2, SAN, Servidores ou LibQuantum, que na manual é feito por
flags, no Power BI é feito **no próprio painel**, pela coluna `Categoria`, que já
vem no resultado.

Não há diferença funcional entre as duas para nenhuma das 31 colunas.

As diferenças de texto entre os dois arquivos são de três tipos, nenhum deles de
regra:

- **período** — digitado na manual, automático no painel;
- **saída** — janelas opcionais na manual, um único result set no painel;
- **desempenho** — o painel lê `dbo.act_log` uma única vez, na temporária
  `#AtosDEC`, e os blocos caros leem dela; a manual lê a tabela diretamente.
  O texto de cada evento e os filtros são os mesmos (ver [seção 9](#9-desempenho)).

O fim inclusivo da manual (`<= 23:59:59`) e o exclusivo do painel
(`< amanhã 00:00`) selecionam exatamente os mesmos chamados, porque `close_date`
tem resolução de segundos.

Para conferir a equivalência, execute as duas para a **mesma janela** e compare
chamado a chamado. O resultado da última conferência está na
[seção 12](#12-limitações).

---

## 8. `Data de Encerramento Decision`

Esta coluna merece seção própria porque é a que mais gera dúvida.

### Não é o `close_date`

```text
Data de Encerramento Total do Chamado  ->  quando o chamado fechou no SDM
Data de Encerramento Decision          ->  quando a Decision concluiu a atuação dela
```

São coisas diferentes e podem ter valores diferentes — ou uma pode estar
preenchida e a outra não.

O marco da Decision é a **entrada em "Em homologação"**: o momento em que a
equipe terminou o trabalho e entregou o chamado para homologação. A consulta
reconhece esse marco a partir dos eventos do `act_log`.

### Entrada em homologação gravada como `RE`

Alguns chamados registram a entrada em "Em homologação" com um tipo de evento
diferente do usual (`RE`). A linha de status lê esse evento, e o marco é
reconhecido como qualquer outra entrada em homologação: vale a última
**entrada** em posse da Decision. Um `SOLN` posterior, com o chamado já em
homologação, não é nova entrada.

O mesmo evento é lido pelos motores do `Tempo Total Decision` e do
`Tempo de Atendimento` (FARC): a partir dele o chamado está em homologação, que
é pausa.

O fallback abaixo, criado quando a linha de status ainda não lia `RE`, continua
na consulta como rede de segurança:

```text
Se a lógica original já encontrou um encerramento válido:
    preserva exatamente o valor.

Se a lógica original resultaria em NULL:
    procura um evento RE cuja transição tenha como DESTINO um status
    classificado como homologação da Decision.
```

O fallback respeita **as mesmas regras** do marco original: o mesmo parser de
origem/destino, o mesmo catálogo de status, a janela `open_date..close_date` e a
posse da Decision. Havendo mais de um evento válido, vale o **último**.

```text
RE -> Em homologação é FALLBACK somente para NULL.
Nenhum valor já preenchido é sobrescrito.
```

Detalhe que costuma confundir: um evento cujo texto **menciona** "Em homologação"
não é necessariamente uma **entrada**. O fechamento
`de 'Em homologação' para 'Resolvido, concluído'` menciona a palavra, mas é uma
**saída** — e não conta. O que vale é o **destino** da transição.

### `NULL` legítimo

> Um chamado pode estar **fechado no sistema** e ainda ter
> `Data de Encerramento Decision = NULL`.

Isso acontece quando **não houve conclusão da atividade pela Decision**. O
exemplo típico são checklists e rotinas semanais que **não foram executados** por
causa de um feriado ou ponto facultativo: o chamado é encerrado como *"Não
resolvido, fechado"*, sem nunca passar por "Em homologação".

Nesses casos o `NULL` está **certo**. Preencher a coluna com `close_date`, com
`Data Resolução` ou com o evento de fechamento passaria a afirmar que a Decision
concluiu uma atividade que os próprios logs registram como **não executada**.

Um `NULL` nessa coluna, portanto, é **informação**, não falha de dados. A
evidência detalhada dos casos investigados está no histórico do projeto, em
`project-context/DECISION-HISTORICO-CONTEXTO-MESTRE.md`.

---

## 9. Desempenho

**O problema.** A consulta lia `dbo.act_log` várias vezes, e em alguns blocos uma
vez **por linha** (subconsultas correlacionadas). Como o texto de cada evento é
reconstruído e vasculhado caractere a caractere, isso dominava o tempo total.

**A solução.**

- **`#AtosDEC`** — os eventos relevantes de `act_log` são materializados **uma
  única vez**, já com o texto pronto, com índice local.
- **Pré-cálculo compartilhado** dos pares `SOLN → SRVY_SENT`, feito uma vez e
  reaproveitado pelos dois motores em vez de calculado duas vezes.
- Índices locais nas temporárias que entram nos cruzamentos.

**O resultado medido:**

| Momento | Tempo |
|---|---|
| Antes da otimização | ~662 s |
| Depois da otimização | ~42 s |
| Depois da correção de encerramento via `RE` | ~1 min 20 s |

> Estes números são **medições do ambiente testado em 08/2026**, com a janela
> anterior (732 chamados). Não são SLA de execução: variam com volume, carga do
> servidor e plano escolhido pelo otimizador. Com a janela de 12 meses o volume é
> maior, e o tempo cresce junto.

Nenhum índice permanente foi criado no banco. Toda a otimização vive em
tabelas temporárias da sessão.

---

## 10. Conferência

Depois de carregar, vale conferir:

**1. Não há chamado duplicado.** É a checagem mais importante:

```text
COUNT(*) deve ser igual a COUNT(DISTINCT SDM)
```

Se os dois números diferirem, existe duplicidade e o resultado não deve ser
usado.

**2. Quantidade de linhas.** Compare com a atualização anterior: a janela anda
um dia por dia, então o total deve variar pouco de uma atualização para outra.
Uma variação grande merece investigação.

**3. Datas.** O esperado é `Data de Abertura` ≤ `Data Entrada Grupo Decision` ≤
`Data Captura` ≤ `Data de Encerramento Total do Chamado`. Um chamado fora dessa
ordem não é erro automático: vale checar o histórico de grupo dele. Chamado sem
captura fica com `Data Captura` vazia — é normal, e o mesmo vale para a entrada
no grupo quando o histórico não a registra.

**4. `Data de Encerramento Decision` vazia.** Não é erro por si só. Confira se o
chamado é uma rotina não executada antes de tratar como defeito
(ver [seção 8](#8-data-de-encerramento-decision)).

**5. `nHR_FAIA` e `nHR_FARC`.** Devem aparecer **com casas decimais**. São
proporcionais: um atraso de 1h30 aparece como `1,50`, nunca como `2`.

**6. Tipos de chamado.** Devem aparecer `Incidente`, `Solicitação` e `Problema`.

---

## 11. Cuidados

- **Não substituir `NULL` legítimo de `Data de Encerramento Decision` por
  `close_date`.** Ver [seção 8](#8-data-de-encerramento-decision).
- **Não alterar filtros de status sem validar regressão.** A lista de status é
  lida por código (sigla), nunca por texto, e mudanças ali afetam o escopo
  inteiro.
- **Mudanças no tratamento de `act_log` devem preservar o desempenho.**
  Reintroduzir leitura crua da tabela já custou minutos de execução uma vez.
- **Manter 31 colunas e uma linha por SDM.** Toda tabela que pode multiplicar
  linhas é agregada antes da junção final; alterar isso quebra o contrato de
  saída.
- **Preservar a equivalência funcional com a consulta manual.** As duas devem
  produzir os mesmos valores para o mesmo período.
- **Feriados e pontos facultativos** ficam na consulta `FeriadosTCU` do PBIX,
  e não no texto SQL do painel. A consulta manual usa a cópia
  `powerbi/FeriadosTCU.m` (bloco embutido nos SQL de `queries/`), mantida igual. Passo a passo na
  [seção 13](#13-manutenção-no-power-query).
- **O período é uma janela móvel**, calculada a cada atualização a partir da
  data corrente. Trocar `@CoberturaMeses` muda quantos meses ela cobre; datas
  fixas descaracterizam a regra e exigem nova validação.

---

## 12. Limitações

**Validado em execução no SQL Server, em 18/09/2026:**

- a consulta executa com sucesso e devolve um único result set;
- a janela móvel é calculada corretamente: `18/09/2025 00:00` até
  `19/09/2026 00:00` exclusivo; o chamado encerrado mais cedo fechou em
  18/09/2025 às 10:38, o que confirma a inclusão do dia inicial, e nenhum dos
  1.478 chamados está fora da janela;
- 1.478 linhas e 1.478 SDMs distintos, sem duplicidade;
- **equivalência com a consulta manual**: executada com o mesmo período, a
  manual devolveu **exatamente o mesmo resultado** — as mesmas colunas na mesma
  ordem, os mesmos 1.478 SDMs, nenhuma divergência em nenhuma coluna de nenhum
  chamado. Os dois arquivos exportados são **byte a byte idênticos** (mesmo
  SHA256). Somas conferidas: `FAIA` 4,73; `FARC` 149,55; `nHR_FAIA` 47,35;
  `nHR_FARC` 416,40, iguais nas duas.
- a conferência foi repetida com o calendário vigente, com o mesmo resultado:
  mesma janela, mesmos 1.478 SDMs e 0 divergências entre as duas consultas.

**Conferência de `Data Entrada Grupo Decision`**, na janela de 22/09/2025 a
22/09/2026:

- as 1.478 linhas trazem a coluna preenchida; nenhuma ficou vazia;
- 1.429 chamados nasceram no grupo (entrada = abertura) e 49 chegaram por
  transferência (entrada posterior à abertura);
- em todos eles a entrada no grupo ficou antes ou no mesmo instante da
  `Data Captura`, e nunca antes da `Data de Abertura`;
- nos chamados que entraram, saíram e voltaram ao grupo, a coluna mostra a
  **primeira** entrada. Em `1725544`, que entrou em 19/08 às 18:13:03, saiu em
  20/08 às 10:55:16 e voltou às 10:56:41, a coluna traz 19/08 18:13:03;
- os valores conferidos contra o `act_log` bruto coincidem ao segundo;
- painel e consulta de referência devolvem a coluna com o mesmo valor em todos
  os 1.478 chamados.

**Validado no código** (leitura e conferência estática):

- um único lote, sem `GO`, começando com `USE mdb;`; parser do SQL Server 2016
  sem erros;
- `@CoberturaMeses` é declarado uma única vez, na primeira instrução;
- todas as temporárias são criadas antes de serem usadas;
- os nomes das temporárias não colidem com os das outras consultas do
  repositório;
- as duas consultas leem os feriados do mesmo arquivo, pelo parâmetro
  `@Feriados` (desde 2026-10-07);
- `nHR_FAIA` e `nHR_FARC` usam divisão proporcional, sem `CEILING`.

**Limitações conhecidas:**

- os feriados móveis e pontos facultativos estão no arquivo de feriados para
  **2025 e 2026**, conforme as portarias do TCU. Os de **2027 ainda não
  existem**: a partir de janeiro de 2027 o calendário comercial fica incompleto
  até que a portaria daquele ano seja cadastrada no arquivo — ver
  [seção 13](#13-manutenção-no-power-query);
- a carga completa com `FeriadosTCU` foi validada no Power BI Desktop
  (15/12/2026, [seção 15](#15-carga-completa-sem-atualização-incremental)); a
  atualização pelo gateway no Power BI Service ainda depende de republicação e
  validação no serviço;
- os tempos da [seção 9](#9-desempenho) são medições pontuais do ambiente
  testado, não garantia de execução;
- `dbo.audit_log` e `dbo.View_Audit_Group` são tratadas como **opcionais**. Se
  existirem nesta instalação com esquema diferente do esperado, o reforço de
  histórico de grupo pode falhar — a consulta testa a existência do objeto, mas
  não o esquema dele.

---

## 13. Manutenção no Power Query

O texto SQL fica dentro da consulta M, no valor `SqlTexto`. A cobertura é uma
linha desse SQL. **Os feriados não ficam no SQL do painel**: ficam na consulta
`FeriadosTCU` do mesmo PBIX.

### Onde fica o texto SQL

1. No Power BI Desktop: **Página Inicial → Transformar dados**. Abre o Power
   Query.
2. No painel **Consultas**, à esquerda, selecione a consulta da Decision.
3. **Página Inicial → Editor Avançado.** O SQL está no texto `SqlTexto`.
4. Depois de editar: **Concluído → Fechar e aplicar**. Na primeira atualização
   o Power BI pede para **aprovar a consulta nativa** — aprove.

O caminho recomendado é alterar `queries/consulta_faia_farc_painel.sql` no
repositório, gerar o `.m` de novo
(`.\tools\gerar_powerbi_m.ps1 -Consulta .\queries\consulta_faia_farc_painel.sql -Saida .\powerbi\consulta_faia_farc_power_bi.m`)
e colar o `.m` inteiro no Editor Avançado. O `.m` gerado é versionado no
repositório.

### Mudar a cobertura (6, 12, 18, 24 meses)

A primeira instrução do SQL, logo abaixo de `SET TRANSACTION ...`, é:

```sql
DECLARE @CoberturaMeses int = 12;
```

1. Abra o **Editor Avançado** como acima.
2. No começo do texto `SqlTexto`, troque `12` pelo número de meses.
3. **Concluído → Fechar e aplicar**, e aprove a consulta nativa.

É o único número que muda. Não altere mais nada do texto para mudar o período.

A consulta usada pelo painel fica incorporada ao próprio relatório, então a
troca vale a partir da próxima atualização. Existe um repositório interno, usado
para versionamento e manutenção técnica, onde a mesma alteração é registrada
pela equipe responsável quando a cobertura muda em definitivo.

### Atualizar feriados e pontos facultativos

**Onde estão.** Na consulta **`FeriadosTCU`** do PBIX, e não no SQL; a
consulta manual usa a cópia `powerbi/FeriadosTCU.m`. É o calendário do TCU, o
mesmo para Virtual TI, Decision, A2B e Protect4 (cada PBIX com a sua cópia).
Texto simples, em duas seções, uma data por linha; formato, alteração e leitura
pelo Power BI na [seção 14](#14-feriados-no-painel-feriadostcu):

| Seção do arquivo | O que guarda | Data |
|---|---|---|
| `## Feriados Fixos` | Feriados nacionais que caem no mesmo dia todo ano (Natal, Tiradentes, Finados…) | `DD-MM` — ex.: `25-12` |
| `## Feriados móveis/diferenciados e pontos facultativos` | Datas de um ano: o feriado de data variável (Paixão de Cristo) e os **pontos facultativos do TCU** | `DD-MM-AAAA` — ex.: `03-04-2026`, `21-11-2025` |

No SQL, o bloco `[FERIADOS E PONTOS FACULTATIVOS]` só recebe a lista
(`@Feriados`), valida e monta `#FeriadosFixos_DEC` e `#FeriadosPorData_DEC`,
usadas pelos cálculos como antes.

**De onde vêm as datas.** Só de fonte **oficial do TCU**: a portaria anual do
Presidente do TCU que "divulga os feriados nacionais e define os dias de ponto
facultativo" do ano, publicada no **Boletim do TCU (BTCU)**, e **todas as
portarias que a alterarem**. As alterações durante o ano são comuns — em 2025
foram três, que acrescentaram 02/05, 21/11 e 26/12; em 2026, uma, que
acrescentou 29/06 (jogo da Seleção na Copa). Não use calendário civil genérico, blog nem
calendário de outro órgão: o que vale é o expediente do TCU.

Onde procurar: `pesquisa.apps.tcu.gov.br`, base **Normas**, buscando "ponto
facultativo" e o ano. A ficha da portaria anual lista, em "Alterada por", todas as
alterações. Cada ato traz um código de autenticidade verificável em
`www.tcu.gov.br/autenticidade`.

Fontes do cadastro atual:

| Ano | Portaria anual | Alterações |
|---|---|---|
| 2025 | Portaria-TCU nº 10, de 13/01/2025 | nº 67 (28/04/2025), nº 157 (30/10/2025), nº 176 (19/12/2025) |
| 2026 | Portaria-TCU nº 1, de 08/01/2026 (02/01 também pela nº 179, de 19/12/2025) | nº 93 (25/06/2026) |

Os textos foram conferidos no Boletim do TCU pelos códigos de autenticidade
(lista no histórico do projeto, `project-context/`).

O que entra em cada tipo:

- **feriado nacional de data fixa** → `DD-MM`, uma vez só, vale para todos os
  anos;
- **feriado nacional móvel** (Paixão de Cristo) e **ponto facultativo** →
  `DD-MM-AAAA`, com o ano, juntos na segunda seção;
- ponto facultativo de **meio expediente**, se algum dia houver, precisa de
  decisão antes de ser cadastrado: o arquivo só representa o dia inteiro.

A classificação segue a Portaria (feriado nacional ou ponto facultativo), e
não o fato de a data mudar a cada ano: Carnaval, Quarta-Feira de Cinzas e Corpus
Christi também mudam de data, mas a Portaria os define como ponto facultativo.
No arquivo, o feriado de data variável e os pontos facultativos ficam juntos
porque têm o mesmo efeito no cálculo. A Páscoa cai sempre num domingo e não
precisa de cadastro.

**Como fazer.** Sem mexer no SQL do painel:

1. No Power BI Desktop: **Transformar dados →** consulta **`FeriadosTCU`** **→
   Editor Avançado**.
2. **Adicionar:** inclua a data, sozinha na linha, sob o `Ano de AAAA.` da seção
   `## Feriados móveis/diferenciados e pontos facultativos`. Ex., o ponto
   facultativo de 21/11/2025 (Portaria-TCU nº 157/2025):
   ```text
   21-11-2025
   ```
   Registre a Portaria (número e código de autenticidade) no histórico do
   projeto (`project-context/`). Não repita os feriados fixos (`DD-MM`): eles
   já valem todo ano.
3. **Corrigir:** edite a data na linha existente.
4. **Remover:** apague a linha da data.
5. **Concluído → Fechar e aplicar → Atualizar**, e salve o PBIX com nome novo.
   Para o serviço, republique (seção 15).
6. Copie a consulta para `powerbi/FeriadosTCU.m` e rode
   `tools/atualizar_calendario_sql.ps1` e `tools/verificar_feriados.ps1`; a
   consulta manual passa a usar a lista nova. Repita nos outros painéis, se
   valer para eles.

**Cuidados.**

- Data inexistente (`30-02-2026`), linha que parece data fora do formato
  (`2026-02-30`, `26/11/2026`), data repetida ou fora da seção certa **falham a
  atualização** com a linha do problema; nada é calculado com uma lista pela
  metade nem com zero feriados.
- Um feriado que cai em sábado ou domingo não muda o tempo comercial, porque
  fim de semana já fica fora dele. Na Decision, ele só aparece como motivo no
  diagnóstico de rotina aberta nesse dia.
- O ano de um feriado fixo não se escreve: `DD-MM` vale para todos os anos.

**Efeito nos cálculos.** Um dia cadastrado deixa de contar como tempo
**comercial**. Isso afeta:

- as metas de FAIA e FARC contadas em horário comercial (segunda a sexta,
  08:00–20:00) — as metas em tempo **corrido** não mudam;
- o início da contagem quando o chamado é aberto num feriado;
- a classificação e o motor das rotinas;
- o tempo suspenso do FARC.

Os valores só mudam depois de **atualizar** o painel. Como o cálculo usa a vida
inteira de cada chamado, um feriado novo pode alterar chamados já carregados
antes, se a vida deles passar pela data.

**Situação atual do cadastro.** Os feriados fixos valem para todos os anos. Os
móveis e os pontos facultativos estão no arquivo para **2025 e 2026 completos**,
conferidos contra as portarias da tabela acima. **2027 ainda não está
cadastrado.**

**Quando revisar.** Sempre que a janela passar a cobrir um ano novo — com a
cobertura padrão de 12 meses, isso acontece a partir de **1º de janeiro** —, e
sempre que o TCU publicar uma portaria que altere o calendário do ano corrente.
Aumentar `@CoberturaMeses` além de 12 também exige conferir se o ano mais antigo
alcançado está cadastrado.

## 14. Feriados no painel (FeriadosTCU)

Desde 15/12/2026 o calendário de feriados e pontos facultativos do TCU fica
**dentro do PBIX**, numa consulta do Power Query chamada **`FeriadosTCU`**
(Consulta Nula, não carregada no modelo). Ela devolve o texto do calendário, no
mesmo formato do antigo `feriados.txt`. Nenhuma consulta do painel lê arquivo,
pasta, SharePoint ou endereço web; não há credencial nem fonte de nuvem para o
calendário. A leitura antiga pelo SharePoint está registrada em
[`docs/historico/feriados-sharepoint-ate-2026-12-14.md`](../docs/historico/feriados-sharepoint-ate-2026-12-14.md).

### Onde fica o calendário

| Cópia | Quem usa |
|---|---|
| consulta `FeriadosTCU` do PBIX da Decision | **o painel**: a consulta do relatório lê esse texto a cada atualização |
| [`powerbi/FeriadosTCU.m`](FeriadosTCU.m) | cópia versionada da consulta; `tools/executar_consulta.ps1` e `tools/verificar_feriados.ps1` leem dela |
| bloco `-- >>> CALENDARIO PADRAO` … `-- <<< CALENDARIO PADRAO` dos SQL de `queries/` | só o SQL executado sozinho (SSMS); gerado de `powerbi/FeriadosTCU.m` por `tools/atualizar_calendario_sql.ps1` |

Cada PBIX tem a **sua** cópia (Decision, Virtual TI, A2B e Protect4; o COI não usa calendário).
Alterar um painel não altera os outros.

### Para que serve

- **Horário TCU:** conta de segunda a sexta, das 08:00 às 20:00. Cada data do
  calendário sai **inteira** do Horário TCU (não existe meio expediente).
  Sábado e domingo já ficam de fora sem cadastro; por isso a Páscoa, que é
  sempre num domingo, não aparece no arquivo.
- **24x7:** soma todas as horas, inclusive fins de semana, feriados e pontos
  facultativos. O calendário não altera a contagem 24x7.
- **Fonte das datas:** só a Portaria do TCU que "divulga os feriados nacionais e
  define os dias de ponto facultativo" do ano, publicada no Boletim do TCU, e
  todas as Portarias que a alterarem (`pesquisa.apps.tcu.gov.br`, base
  **Normas**; a ficha da Portaria anual lista as alterações em "Alterada por").
  Não entram feriados estaduais, municipais ou de outros órgãos.

### As seções e a classificação das datas

O arquivo tem **duas seções**:

| Seção (título literal no arquivo) | O que guarda | Formato | Vale |
|---|---|---|---|
| `## Feriados Fixos` | só os feriados nacionais que caem sempre no mesmo dia | `DD-MM` | todo ano |
| `## Feriados móveis/diferenciados e pontos facultativos` | todas as datas de um ano específico, agrupadas sob `Ano de AAAA.` | `DD-MM-AAAA` | só naquele dia |

A segunda seção junta duas classificações da Portaria porque, no cálculo, as
duas têm o mesmo efeito: o dia inteiro sai do Horário TCU (a contagem 24x7 não
muda). A classificação oficial continua existindo e é a que se confere na
Portaria:

| Classificação na Portaria | Exemplos | Onde fica no arquivo |
|---|---|---|
| feriado nacional de data fixa | Natal, Tiradentes, Finados | `## Feriados Fixos` |
| feriado nacional de data variável | Paixão de Cristo (Sexta-feira da Paixão) | segunda seção |
| ponto facultativo | Carnaval, Quarta-Feira de Cinzas, Corpus Christi, emendas, vésperas, Dia do Servidor Público, datas extraordinárias | segunda seção |

Carnaval e Corpus Christi também mudam de data, mas a Portaria-TCU nº 1/2026,
por exemplo, os define como ponto facultativo; a Paixão de Cristo é feriado
nacional. A Páscoa cai sempre num domingo e não é cadastrada.

### Formato do arquivo (contrato de leitura)

O `.m` do Power BI (sobre o texto da consulta `FeriadosTCU`) e o
`tools/feriados.ps1` (usado pelo `verificar_feriados.ps1`, pelo
`executar_consulta.ps1` e pelo `atualizar_calendario_sql.ps1`, sobre
`powerbi/FeriadosTCU.m`) aplicam as mesmas regras e dão o mesmo resultado para
o mesmo calendário. Cada linha, sem os espaços
das pontas, é classificada assim:

| Linha (exemplo) | Como é lida |
|---|---|
| `## Feriados Fixos` | título de uma das seções aceitas; maiúsculas, acentos e espaços a mais no nome não importam |
| `## Observações`, `### Notas` | qualquer linha que comece com `##` é título: se o nome não for o de uma seção aceita, **erro**; uma seção repetida também é **erro** |
| `25-12` | feriado fixo, só em `## Feriados Fixos`; vale para o mesmo dia e mês de todos os anos |
| `04-06-2026` | data com ano, só em `## Feriados móveis/diferenciados e pontos facultativos` (ou nas duas seções do formato antigo); vale só nesse dia |
| `Ano de 2026.`, linha vazia, frase de texto | ignorada |
| `04-06-2026 Corpus Christi` | **ignorada sem erro**: a data fica fora do calendário sem aviso |
| `2026.`, `04/06/2026`, `4-6-2026`, `2026-06-04` | só números e sinais, fora do formato: **erro** |
| `31-04-2026`; data repetida, mesmo em outra seção; data na seção errada | **erro** |

Por isso:

- **escreva cada data sozinha na linha**; um comentário vai na linha de cima;
- **o rótulo de ano começa com a palavra "Ano"** (`Ano de 2027.`). A linha
  `2027.` sozinha interrompe a atualização;
- não renomeie, traduza nem crie títulos de seção;
- `powerbi/FeriadosTCU.m` fica em **UTF-8**; dentro do PBIX o texto é da
  própria consulta. Quebras de linha CRLF ou LF funcionam igual;
- o calendário precisa ter pelo menos uma data;
- um feriado fixo em `29-02` só valeria nos anos bissextos.

Um ano sem nenhuma data com ano cadastrada **não** dá erro: nesse ano só os
feriados fixos saem do Horário TCU, e a Paixão de Cristo e os pontos
facultativos contam como dias úteis. Por isso o ano novo precisa ser cadastrado
assim que a Portaria for publicada.

### Como o Power BI usa o calendário

1. `FeriadosTCU` devolve o texto do calendário, entre aspas.
2. A consulta do relatório (`.m`) lê esse texto e valida linha a linha com as
   regras acima. Qualquer erro interrompe a atualização com
   `Calendario FeriadosTCU invalido: ...` e a linha do problema; o SQL nem é
   executado.
3. A lista vai ao SQL no **parâmetro** `@Feriados`, em JSON (`DD-MM` → `MM-DD`,
   `DD-MM-AAAA` → `AAAA-MM-DD`), por `Value.NativeQuery`. Antes de enviar, o
   `.m` retira do SQL o bloco `CALENDARIO PADRAO` (o calendário embutido para o
   SSMS). Nada do calendário é concatenado no texto SQL.
4. O SQL confere o formato de novo e monta as duas listas: dias e meses que
   valem todo ano e datas que valem uma vez.

`FeriadosTCU` não acessa nenhuma fonte de dados: não há credencial nem nível de
privacidade a configurar para ela, e a única fonte da consulta continua sendo o
SQL Server (`bdados-14r`, `mdb`).

**O SQL executado sozinho.** Os arquivos de `queries/` rodam no SSMS sem
preparo: o bloco `CALENDARIO PADRAO` declara `@Feriados` com o calendário de
`powerbi/FeriadosTCU.m`. Quando o Power BI ou o `tools/executar_consulta.ps1`
executam o SQL, o bloco é retirado e o calendário chega como parâmetro. As três
formas (SQL antigo com o `feriados.txt`, parâmetro `FeriadosTCU` e bloco
embutido) deram o mesmo resultado, linha a linha e coluna a coluna, em
15/12/2026 (auditoria em `Documentos e Relatórios/Auditorias/2026-12-15/`).

### Alterar datas ou cadastrar um ano novo

1. Confirme as datas na Portaria do ano (e nas que a alterarem). Só fonte
   oficial do TCU; não cadastre ano futuro antes da Portaria e não apague anos
   anteriores.
2. No Power BI Desktop, abra o PBIX: **Página Inicial → Transformar dados →**
   consulta **`FeriadosTCU`** **→ Editor Avançado**.
3. Edite o texto entre as aspas de `Calendario`: inclua, corrija ou apague a
   linha da data. Datas com ano vão sob `Ano de AAAA.` da seção
   `## Feriados móveis/diferenciados e pontos facultativos`; feriado fixo
   (`DD-MM`) só se a Portaria criar um feriado nacional fixo novo. Não use aspas
   duplas nem a sequência `#(` no texto.
4. **Concluído → Fechar e aplicar → Atualizar.** Um erro de digitação
   interrompe a atualização com a linha do problema; o painel não é calculado
   com o calendário pela metade.
5. Salve o PBIX **com nome novo** (não sobrescreva a versão anterior).
6. Repita nos outros painéis que usam o calendário, se a alteração valer para
   eles.
7. No repositório: copie a consulta para `powerbi/FeriadosTCU.m`, rode
   `.\tools\atualizar_calendario_sql.ps1` (atualiza o bloco embutido dos SQL) e
   `.\tools\verificar_feriados.ps1` (valida o calendário e confere `.m` e
   blocos em dia).
8. Registre a Portaria (número e código de autenticidade) no histórico do
   projeto (`project-context/`).
9. Para o Power BI Service, republique o PBIX (roteiro na seção "Carga completa
   (sem atualização incremental)"). O calendário viaja dentro do PBIX: não há
   arquivo a substituir nem credencial nova.

### Falhas que interrompem a atualização

Com a mensagem e, quando for o caso, a linha do calendário:

- consulta `FeriadosTCU` ausente, renomeada ou que não devolve texto;
- texto vazio, sem nenhuma data ou com caracteres inválidos;
- título de seção desconhecido ou repetido, ou seções do formato novo e do
  antigo no mesmo texto;
- data fora do formato, inexistente, repetida ou na seção errada;
- linha só com números e sinais que não seja uma data válida.

O relatório nunca é calculado com zero feriados nem volta sozinho a um
calendário padrão. Atenção: uma data com texto na mesma linha **não** interrompe
a atualização; ela é ignorada (ver o formato, acima).

### Onde o calendário pesa neste projeto

P3, P4 e P5 contam no Horário TCU e perdem os dias cadastrados; P1 e P2 contam corrido (24x7) e não mudam. Na Decision, o calendário também pesa no início da contagem de chamados abertos em feriado, nas rotinas e no tempo suspenso do FARC; fontes do cadastro atual e efeitos em *Atualizar feriados e pontos facultativos* (seção 13).

**Conferência do calendário (14/12/2026).** 2025 e 2026 estão completos pelas Portarias-TCU publicadas. Para 2027 não havia portaria publicada até 14/12/2026, e nada foi cadastrado: só entram datas com fonte oficial do TCU. A Portaria-TCU nº 152, de 30/09/2026 (BTCU Administrativo nº 182, de 01/10/2026), transferiu o Dia do Servidor de 28/10 para 30/10/2026; o calendário ainda tem 28/10/2026. Efeito medido, sem aplicar: 16 chamados mudariam de tempo; FAIA (0,17), FARC (259,94) e a quantidade de excedidos não mudariam. Outubro de 2026 está entre os 3 meses atualizados pela política até 31/12/2026; depois disso, a correção só chega ao painel com reconciliação ou atualização completa. A correção do calendário aguarda decisão do usuário.

---

## 15. Carga completa (sem atualização incremental)

Desde 15/12/2026 o modelo **não tem atualização incremental**: sem política de
atualização, sem os parâmetros `RangeStart` e `RangeEnd` e sem partições
mensais. A tabela `Consulta` volta a ter uma única partição de importação (o
`.m` desta pasta), e **cada atualização executa a consulta inteira**: a janela
da [seção 5](#5-período-da-consulta), de hoje menos 12 meses, às 00:00, até
amanhã às 00:00 (horário de Brasília), pela data de encerramento.

**Por quê.** Com política incremental, o Power BI Service não deixa baixar o
PBIX completo do modelo publicado. A carga completa devolve essa possibilidade
e elimina as diferenças de partições arquivadas (chamado reaberto, alterado ou
excluído depois de carregado).

**O que não mudou.** Páginas, visuais, medidas, relacionamentos, colunas e seus
IDs (`lineageTag`), formatos e indicadores. Saíram só as peças do incremental:
a tabela física oculta `Consulta Particionada`, a tabela `Janela do Painel` e os
parâmetros `RangeStart`/`RangeEnd`. A tabela `Consulta` voltou a ser a tabela
física carregada pelo `.m` (como até a v7).

**PBIX.** `painel-decision-carga-completa-sem-incremental-2026-12-15.pbix`
(ver `Painéis/Decision`). O texto do incremental, como estava, está em
[`docs/historico/atualizacao-incremental-ate-2026-12-15.md`](../docs/historico/atualizacao-incremental-ate-2026-12-15.md).

### Conferência (15/12/2026)

- **Sem política.** No PBIX salvo e reaberto: nenhuma política de atualização (`TMSCHEMA_REFRESH_POLICIES` vazio), uma partição de importação por tabela, sem `RangeStart`/`RangeEnd`; única expressão compartilhada: `FeriadosTCU`.
- **Atualização convencional no Desktop** (botão Atualizar, sem XMLA/TMSL): cerca de 100 s de carga depois da aprovação da consulta nativa. O tempo de relógio (23 min) inclui a espera da aprovação e não mede a consulta.
- **Modelo × SQL:** `Consulta` com 1.501 linhas (1.501 SDM), fechamentos de 15/12/2025 12:06 a 15/12/2026 16:33. A consulta de `queries/` executada à parte (72 s) devolveu as mesmas linhas; as 31 colunas comuns são iguais (o modelo tem a mais as colunas calculadas `Status das Metas` e `Grupo Categoria`).
- **PBIX:** `Painéis/Decision/painel-decision-carga-completa-sem-incremental-2026-12-15.pbix`. O `painel-decision.pbix` anterior não foi alterado.

### Republicação no Power BI Service (roteiro; não executado)

Nenhuma publicação foi feita nesta etapa. Roteiro para a equipe que publica:

1. No Power BI Desktop, abra o PBIX de carga completa, **Atualizar** e confira
   os números (seção de conferência deste documento).
2. **Página Inicial → Publicar** no workspace do painel, **substituindo** o
   modelo semântico existente. O modelo publicado deixa de ter política
   incremental; as partições antigas do serviço são descartadas.
3. No serviço, *modelo semântico → Configurações → Credenciais da fonte de
   dados*: só o SQL Server (`bdados-14r`, `mdb`), pelo gateway, como hoje. Não há
   fonte SharePoint nem fonte de nuvem (se ainda aparecer uma credencial antiga
   de SharePoint, ela não é usada).
4. *Atualizar agora* e conferir o *Histórico de atualização* (*Concluído*). A
   primeira atualização já é a carga completa; o tempo esperado é o da medição
   abaixo, mais a latência do gateway.
5. Conferir que *Baixar este arquivo* (PBIX completo) está disponível.
6. Reativar o agendamento existente, se tiver sido pausado, e conferir o
   histórico depois da primeira execução agendada.

Validação no Service: **pendente** (só uma atualização real no serviço
confirma).

