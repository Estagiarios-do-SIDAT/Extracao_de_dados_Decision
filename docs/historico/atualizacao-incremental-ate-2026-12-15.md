# Histórico — atualização incremental (14/12/2026 a 15/12/2026)

> **Não vale mais.** Em 15/12/2026 a atualização incremental foi retirada do
> modelo (política, `RangeStart`/`RangeEnd` e partições), para o PBIX completo
> poder ser baixado do Power BI Service. O painel volta a fazer carga completa a
> cada atualização (ver `powerbi/powerbi-query.md`, seção "Carga completa (sem
> atualização incremental)"). O texto abaixo é a seção como estava antes da
> retirada, guardada só como registro. O script `tools/reconciliar_particoes.ps1`
> foi movido para `tools/historico/`.

## 15. Atualização incremental

A partir do painel `v8-incremental` (14/12/2026), a consulta é carregada em
**partições mensais**, e só as partições recentes são reconsultadas a cada
atualização. A janela exibida **não mudou**: continua a da
[seção 5](#5-período-da-consulta), de hoje menos 12 meses, às 00:00, até amanhã às
00:00, no horário do Brasil. Ela não passou a começar no dia 1 e não ganhou dias
a mais.

### Janela física e janela lógica

Uma partição antiga não é reconsultada. Se ela fosse a própria janela, o dia
que sai da janela a cada dia continuaria no painel. Por isso o modelo separa
três tabelas:

| Tabela | O que contém | Quem calcula e quando |
|---|---|---|
| `Consulta Particionada` (oculta) | Chamados por `Data de Encerramento Total do Chamado`, uma partição por mês do calendário, no horário do Brasil | O SQL desta pasta, uma execução por partição, com `@RangeStart` e `@RangeEnd` |
| `Janela do Painel` (oculta) | Início (inclusivo) e fim (exclusivo) da janela, com a **mesma fórmula** do SQL | DAX, a cada atualização do modelo |
| `Consulta` (a dos visuais) | As linhas de `Consulta Particionada` com encerramento `>=` início e `<` fim da janela | DAX (tabela calculada), a cada atualização do modelo |

Os visuais, as medidas, as colunas calculadas, o seletor de data, o indicador
de favorito e a exportação continuam ligados a `Consulta`, com os mesmos nomes e
tipos. A margem física nunca chega a um visual: a tabela calculada já entrega só a
janela. O recorte também não depende de filtro de visual nem de medida.

Fórmula da `Janela do Painel` (mesma do bloco `[JANELA DINAMICA]` do SQL):

```text
hoje    = data de (UTCNOW() - 3 h)             -- SQL: CONVERT(date, DATEADD(HOUR, -3, SYSUTCDATETIME()))
início  = EDATE(hoje, -12), 00:00              -- SQL: DATEADD(MONTH, -12, hoje)
fim     = hoje + 1 dia, 00:00 (exclusivo)      -- SQL: DATEADD(DAY, 1, hoje)
```

`EDATE` e `DATEADD(MONTH)` levam o dia inexistente ao último dia do mês do mesmo
jeito. Por exemplo, em 29/02/2028 a janela começa em 28/02/2027, e em 28/02/2028
também. Foram conferidas 261 datas entre 2026 e 2029 (dias 1, 15, 28, 29, 30 e 31,
viradas de ano e anos bissextos).

**Quando o "hoje" é avaliado.** O DAX usa `UTCNOW()` dentro de uma tabela
calculada. Ela é recalculada no fim de cada atualização, no Desktop ou no
Service, e não muda entre consultas e cliques. Não usa `TODAY()` nem `NOW()`,
que seguem o fuso da máquina. O SQL continua avaliando o próprio `hoje` em cada
partição reconsultada.

Se uma atualização atravessar a meia-noite de Brasília, a janela usa a data do
fim da atualização. Um chamado fechado depois da leitura do SQL entra na
atualização seguinte, como antes.

### Política de atualização

| Item | Valor | Por quê |
|---|---|---|
| Coluna da partição | `Data de Encerramento Total do Chamado` (`close_date` no horário do Brasil, ao segundo) | É a coluna que seleciona o chamado. O chamado inteiro fica numa partição só, e a linha do tempo dele (abertura a encerramento) é calculada inteira, como antes |
| Granularidade | mês | Partição diária não melhora o recorte (quem recorta é a tabela calculada) e multiplica execuções do SQL |
| Arquivar | **13 meses** antes do mês corrente | O início da janela é o dia D de 12 meses atrás, e a partição começa no dia 1 desse mês. Com o fuso da atualização agendada em Brasília, 12 meses bastam. Com o fuso padrão (UTC), ou por XMLA (sempre UTC), entre 21h e 24h do último dia do mês o Service já está no mês seguinte e descartaria o mês do início da janela. O 13º mês é só margem física |
| Atualizar | **3 meses** (corrente e dois anteriores) | Cobre o fechamento atrasado, a reabertura e o ajuste recentes. O que muda depois disso é tratado em [Dados que mudam depois de carregados](#dados-que-mudam-depois-de-carregados) |
| Detectar alterações | não | `pollingExpression` não vê exclusão nem chamado que sai da partição. Ver abaixo |

### O SQL recebe os limites

- O `.m` passa `RangeStart` e `RangeEnd` ao SQL como parâmetros de
  `Value.NativeQuery`, sem concatenar texto. O SQL guarda os valores em
  `@ParticaoInicio` e `@ParticaoFim`, no bloco `PERIODO POWER BI`. O gerador tira
  o bloco `PERIODO REFERENCIA`, em que os dois são `NULL`.
- A seleção é a **interseção** da partição com a janela móvel:
  `close_date >= @SelecaoInicioEpoch AND close_date < @SelecaoFimEpoch`, em epoch
  inteiro. O filtro é sargável, como antes. Partição fora da janela sai vazia.
  Partição além de 2038 também sai vazia, sem estourar o `DATEDIFF`.
- No Desktop, `RangeStart` = 01/01/2020 e `RangeEnd` = 01/01/2100. A interseção
  faz o Desktop carregar exatamente a janela.
- O `.m` repete o filtro semiaberto na coluna da partição, para nenhuma linha
  cair em duas partições.
- Na consulta de referência, sem partição, a seleção é a janela, e o resultado
  é idêntico ao de antes (conferido linha a linha).

### Mudar a cobertura

Com a atualização incremental, a cobertura fica em **três** lugares, que precisam
mudar juntos:

1. `@CoberturaMeses` no SQL (seção 13);
2. `VAR CoberturaMeses` na tabela `Janela do Painel`;
3. a política da tabela `Consulta Particionada`: arquivar cobertura + 1 meses.

Se mudar só o SQL, o painel continua mostrando 12 meses.

### Dados que mudam depois de carregados

Uma partição fora dos 3 meses atualizados guarda o resultado da última vez em que
foi lida. Situações que deixam o painel diferente de uma carga completa até a
partição ser lida de novo:

| Situação | Efeito sem reconciliação |
|---|---|
| Chamado reaberto, com novo encerramento meses depois | A linha antiga fica na partição antiga e a nova entra no mês do novo encerramento: o SDM aparece duas vezes. Se a linha antiga continuar na janela, conta em dobro |
| Chamado reaberto e ainda aberto | A linha antiga continua no painel |
| Correção posterior de categoria, grupo, status, log ou tempo suspenso que altere FAIA ou FARC de um chamado antigo | O valor antigo continua |
| Exclusão no SDM | A linha continua |
| `close_date` alterado para outro mês | Mesma coisa que reabertura |

Medida com `DISTINCTCOUNT` não resolve: o SDM duplicado tem valores diferentes
nas duas linhas.

Tratamento:

- **Atualização completa periódica**: mensal, depois do fechamento do mês, e
  sempre que houver correção retroativa conhecida. No Service, por XMLA (Premium
  ou PPU), `refresh` do tipo `full` com `applyRefreshPolicy: true` relê todas as
  partições. Em capacidade Pro, sem XMLA, o equivalente é republicar o PBIX e
  atualizar: a publicação substitui o modelo, e a primeira atualização cria e
  carrega todas as partições de novo. Isso é uma carga completa, com o tempo de
  uma.
- **Reconciliação de partições**: reler uma partição antiga pelo SQL (só
  leitura) e comparar com o conteúdo dela no modelo. Se diferir, atualizar só
  aquela partição (TMSL `refresh` da partição, Premium). O script
  `tools/reconciliar_particoes.ps1` faz a comparação mês a mês, todas as
  colunas, e imprime o TMSL das partições divergentes, sem executá-lo:

  ```powershell
  .\tools\reconciliar_particoes.ps1 -ArquivoM .\powerbi\consulta_faia_farc_power_bi.m `
      -Xmla <endpoint> -Tabela 'Consulta Particionada' `
      -ColunaParticao 'Data de Encerramento Total do Chamado' -Meses 2026-11,2026-12
  ```

  Depois de atualizar partições, recalcule as tabelas calculadas (`Consulta`,
  `Janela do Painel`) com um `refresh` do tipo `calculate`; o script imprime
  esse comando também. Testado em 14/12/2026 no PBIX v8 local, seis meses, sem
  divergência.
- Nenhum agendamento foi criado. A validação no Service está pendente (ver
  roteiro).

### Conferência

- Referência sem partição × versão anterior (HEAD): mesmo resultado, linha a
  linha, todas as colunas.
- Partição larga (2020–2100) × consulta do Power BI anterior: idênticas.
- União das partições mensais (11/2025 a 01/2027) = carga completa, multiconjunto
  de todas as colunas, sem chamado fora da partição e sem SDM duplicado.
- Partição de um dia, partição até 12:00:00 de hoje e partição de 12:00:00 em
  diante: a união também é a carga completa.
- Partições de 11/2025, 01/2027 e 2100: vazias.
- **Desktop** (PBIX `painel-decision-atualizado-2026-12-14-v8-incremental.pbix`,
  fora do Git):
  - consulta nativa idêntica à do `.m`; atualização em 174 s;
  - `Janela do Painel` = [14/12/2025, 15/12/2026);
  - `Consulta Particionada` e `Consulta` com 1 496 linhas, iguais ao SQL linha a
    linha nas 31 colunas;
  - Qtd SDM 1 496, PA excedido 6, TA excedido 5, FAIA 0,17, FARC 259,94,
    nHR_FAIA 1,74 e nHR_FARC 692,36, iguais ao SQL.
- **Bordas da janela.** `EDATE` do DAX foi comparado com `DATEADD(MONTH)` do SQL
  em 261 datas: dias 1, 15 e 28 a 31, viradas de mês e de ano, fevereiro e
  29/02/2028. Nenhuma diferença.
- **Simulação sintética**, 151 dias:
  - sem mudança no SDM, a tabela lógica do modelo incremental foi igual à carga
    completa em todos os dias;
  - com mudanças em chamados já arquivados, as partições ficaram diferentes até
    a reconciliação, que as corrigiu;
  - com o serviço em UTC, arquivar 12 meses daria diferença em 12 dias de fim de
    mês, e 13 meses não deram nenhuma.

No Desktop não dá para aplicar a política (as partições só existem no Service).
Atualize com `applyRefreshPolicy: false`, ou pelo botão Atualizar, que ignora a
política.
