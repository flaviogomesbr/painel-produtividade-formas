# Painel de produtividade — montagem e desmontagem de fôrmas

Site estático que lê `dados/dados.json`. Uma rotina agendada baixa a planilha da
nuvem, regenera esse JSON e publica sozinha.

```
index.html                            o painel
dados/dados.json                      dados que ele consome
scripts/baixar.py                     baixa a planilha (Google Sheets ou Microsoft 365)
scripts/gerar_dados.py                converte a planilha em dados.json
.github/workflows/atualizar-dados.yml agendamento da atualização
```

Custo total: zero. O GitHub Pages hospeda de graça e o GitHub Actions dá minutos
ilimitados em repositório público. Cada atualização consome cerca de um minuto.

---

## Parte 1 — Colocar o painel no ar (10 minutos)

1. Crie uma conta em **github.com**, se ainda não tiver. É grátis.
2. Clique em **New repository**. Nome: `painel-formas`. Marque **Public**.
   Clique em **Create repository**.
3. Na tela seguinte, clique em **uploading an existing file** e arraste **todo o
   conteúdo desta pasta**, mantendo as subpastas. Confira que o arquivo
   `.github/workflows/atualizar-dados.yml` subiu — o navegador às vezes ignora
   pastas que começam com ponto. Se ele não aparecer, use **Add file → Create
   new file** e digite o caminho completo no campo do nome.
4. Clique em **Commit changes**.
5. Vá em **Settings → Pages**. Em *Source*, escolha **Deploy from a branch**.
   Em *Branch*, escolha `main` e a pasta `/ (root)`. Clique em **Save**.
6. Espere dois ou três minutos. O painel estará em:
   `https://SEU-USUARIO.github.io/painel-formas/`

Pronto — qualquer pessoa com o link abre, sem login.

> **Antes de seguir, decida uma coisa.** Repositório público significa que o
> `dados.json` fica acessível a qualquer pessoa na internet: produtividade,
> efetivo e custo por obra. Se isso for sensível, veja a Parte 5.

---

## Parte 2 — Conectar a planilha

O painel aceita as duas nuvens. Escolha o caminho da sua.

### Caminho A — Google Sheets (mais simples)

1. Abra a planilha no Google Sheets.
2. **Compartilhar → Acesso geral → Qualquer pessoa com o link → Leitor.**
3. **Copiar link.**
4. No GitHub: **Settings → Secrets and variables → Actions → New repository
   secret**. Nome: `LINK_PRODUTIVIDADE`. Valor: o link copiado. **Add secret**.
5. Repita para a planilha de custos, com o nome `LINK_CUSTOS`. Esta é opcional —
   sem ela o painel funciona, só a aba de Custo fica sem os valores orçados.

Não precisa de mais nada. A rotina exporta a planilha em xlsx sozinha.

### Caminho B — Excel no OneDrive ou SharePoint

1. Abra a planilha, clique em **Compartilhar → Copiar link**.
2. Guarde nos secrets `LINK_PRODUTIVIDADE` e `LINK_CUSTOS`, como acima.
3. Se o link for do tipo **"Qualquer pessoa com o link"**, acabou.

   Se a empresa bloqueia link anônimo — o caso da maioria dos tenants
   corporativos —, o link só abre para quem está logado, e a rotina precisa de
   credencial própria. Peça ao TI:

   - Portal Azure → **Microsoft Entra ID → App registrations → New registration**.
     Nome: `Painel Formas`. Registrar.
   - **API permissions → Add a permission → Microsoft Graph → Application
     permissions → Files.Read.All** → Add → **Grant admin consent**.
   - **Certificates & secrets → New client secret** → copiar o *Value* na hora
     (ele some depois que você sai da tela).
   - No GitHub, criar mais três secrets: `TENANT_ID` (Directory ID),
     `CLIENT_ID` (Application ID) e `CLIENT_SECRET` (o valor acima).

O script decide sozinho: link do Google usa exportação direta; link da Microsoft
usa o Graph se as credenciais existirem, senão tenta o link anônimo.

---

## Parte 3 — Testar

No GitHub: **Actions → Atualizar dados do painel → Run workflow → Run workflow**.

Em cerca de um minuto o log mostra quantas semanas foram lidas. Recarregue o
painel: o cabeçalho deve exibir **atualização automática** em verde, com a data
da planilha e o horário da geração.

Se aparecer *cópia local* em vermelho, algo falhou. Abra o log da execução em
Actions — a mensagem diz se o problema foi permissão do link ou nome de aba.

---

## Parte 4 — Ritmo da atualização

Já configurado para rodar **de hora em hora, dias úteis, das 7h às 20h de
Brasília**. Para mudar, edite a linha `cron` no arquivo do workflow (o horário é
UTC; Brasília é UTC−3):

| Frequência | cron |
|---|---|
| Uma vez por dia, 7h | `0 10 * * *` |
| A cada 30 min, dias úteis | `*/30 10-23 * * 1-5` |
| A cada 6 horas | `0 */6 * * *` |

O agendamento do GitHub costuma atrasar alguns minutos em horário de pico, e o
commit só acontece quando os dados realmente mudam.

Para atualizar na hora, sem esperar, use o botão **Run workflow**.

---

## Parte 5 — Quando quiser restringir o acesso

GitHub Pages em repositório público é sempre aberto. Para fechar sem reescrever
nada:

1. Crie conta em **cloudflare.com** (plano gratuito).
2. **Workers & Pages → Create → Pages → Connect to Git**, apontando para o mesmo
   repositório.
3. Em **Zero Trust → Access → Applications**, adicione o site e escolha
   **Azure AD / Entra ID** como provedor de login.

Até 50 usuários sem custo. O painel não muda; a autenticação fica por conta do
Cloudflare.

---

## Se você mexer na planilha

O `gerar_dados.py` lê:

- **uma aba por obra**, com nome começando em `Prod_` — `Prod_Serena_CONCLUÍDO`,
  `Prod_Arte-Penha`, `Prod_Origem-Itaquera`, `Prod_Altus_CONCLUÍDO`. Obra nova é
  só criar mais uma aba com esse prefixo; ela aparece no painel sozinha, com cor
  atribuída automaticamente;
- a aba **`GERAL`**, de onde saem o quadro consolidado por obra e (se
  `DATA_ATUALIZACAO_FIXA` estiver vazia) a data de atualização (célula D3).
  Quando a obra tem **uma linha por torre** (ex.: Origem Itaquera, torres 05, 06 e
  07), elas viram **uma linha por obra pela média simples das torres** — cada torre
  pesa igual —, e as colunas de máxima ficam com o maior valor entre as torres.
  O painel calcula do mesmo jeito: o P15 da média tratada é feito **dentro de cada
  torre** e a obra é a média simples das torres (Origem Itaquera: 23,24 na média
  tratada em 17/11/2026). Cada aba `Prod_` é uma torre;
- a aba **`BD-Obras`**: um trecho por linha (`OBRA`, `TRECHO`, área, volume e
  **`APARTAMENTOS / VIRADA`**, achada pelo nome do cabeçalho). É dela que sai a guia
  **apto/dia** (veja abaixo). Trecho novo ou obra nova: preencha os apartamentos por virada
  ali, senão as semanas com esse trecho ficam sem valor de apto/dia (o log do workflow avisa).
  Trecho de **platibanda** ou **ático** com a coluna em branco vale **0 apto** (não tem
  apartamento), como já vinha na planilha anterior;
- abas com **`OBSOLET`** no nome (ex.: `Prod_Origem-Itaquera_T7_OBSOLET`) são
  **ignoradas**, para não contar a mesma obra duas vezes.

As colunas são procuradas **pelo nome do cabeçalho**, não pela posição. Feriados e
espessura média aceitam variações de nome entre abas (`QTDE. FERIADOS NA SEMANA`,
`... EM DIA ÚTIL ...`, `... / DIAS SEM EQUIPE ...`; espessura em `m2/m3` ou `m3/m2`):
basta o cabeçalho conter `FERIAD` / `ESPESSURA MÉDIA PRODUZIDA`. Por isso
as abas podem ter colunas diferentes entre si — `EMPREITEIRO` em umas e não em
outras, `TORRE` uma vez ou seis vezes — sem quebrar nada. Inserir ou mover coluna
também é seguro.

O que quebra:

- mudar o prefixo `Prod_` das abas de obra, ou renomear a aba `GERAL`;
- renomear cabeçalhos como `SOMA DA ÁREA DE FÔRMA MONTADA NA SEMANA (m2)`,
  `QTDE. MÉDIA DE MONTADORES NA SEMANA` ou `PRODUTIVIDADE MÉDIA DIÁRIA POR
  MONTADOR (m2/dia)`;
- apagar a coluna `OBRA`, que é a âncora usada para localizar o cabeçalho.

A linha do cabeçalho e as colunas do quadro `GERAL` são descobertas
automaticamente, então mover o cabeçalho de linha ou reordenar o quadro não
atrapalha.

Depois de cada alteração de estrutura, rode o workflow pelo botão **Run workflow**
e confira o log antes de confiar no painel.

Nas abas `C.Geo_*` (ciclo de concretagem) a coluna da data usada no ritmo pode se chamar
`Data` ou `Data (Cálculo Ritmo)` (nome adotado na R09); as colunas `Torre` e `Pavto.`
continuam obrigatórias.

O balão de explicação da média tratada (ícone "i") é posicionado pelo `app.js` e abre
sempre inteiro dentro da janela: embaixo do ícone, ou em cima se couber, ou encostado
na borda (com rolagem interna) em janelas muito baixas.

Para fixar a cor de uma obra, edite o mapa `HEX` no `index.html`.

## Data de atualização do painel

Cabeçalho e rodapé mostram a data da planilha (aba GERAL, `DATA ATUALIZAÇÃO`;
hoje 11/12/2026, versão R12). A constante `DATA_ATUALIZACAO_FIXA` do
`scripts/gerar_dados.py` está como `None`; para forçar outra data, preencha com
`"AAAA-MM-DD"`. Já `DATA_ATUALIZACAO_MINIMA` (hoje `2026-12-13`) vale só quando é
mais nova que a da planilha: foi usada para fechar a semana 07/12 a 13/12/2026, que a
planilha ainda datava de 11/12. Passando a data da planilha dessa mínima, a da planilha
vale sozinha (o cabeçalho mostra a data efetiva).

Ao abrir, o painel já vem no filtro **Semanal**, na última semana com valores
válidos (hoje 07/12 a 13/12/2026); "Todo Período" fica a um clique no filtro. O
mesmo período vale para as abas Ciclo e Ficha.

Os filtros de período **Semanal, Mensal e Anual** abrem sempre no período mais
recente com produtividade calculada, isto é, com área concretada **e** montadores
lançados (sem passar da data de atualização). Uma semana em andamento, ainda sem
montadores, não vira o período inicial.

**Semana completa.** O painel só considera semanas já terminadas na data de
atualização da planilha (a semana vale quando o sábado, início + 5 dias, é igual
ou anterior a essa data). Exemplo: com data de atualização 11/12/2026, a última semana
válida seria 30/11 a 05/12/2026 e a semana 07/12 a 12/12 (ainda incompleta) ficaria de
fora, assim como os eventos de ciclo de concretagem de 07/12 em diante; ela entraria
quando a data passasse do sábado dela. Hoje a data efetiva é 13/12/2026, então a última
semana válida é 07/12 a 13/12/2026 e o "Todo Período" termina em 13/12/2026. A regra fica na função `aplicaCorteSemanaCompleta` do `index.html`.

## Guia apto/dia (Produtividade)

Botão da unidade, entre m²/h e concret./sem. Mostra quantos **apartamentos** a equipe
concretou **por dia trabalhado e por montador** (aptos/dia·montador), na mesma base do m²/dia.
Cálculo, semana a semana, por torre:

1. cada concretagem lançada na semana (aba `Prod_`, colunas de trecho montado) vale os
   **`APARTAMENTOS / VIRADA`** daquele trecho na aba `BD-Obras` (cruzamento por obra + trecho);
2. soma das viradas da semana ÷ **dias trabalhados** ÷ **montadores** (efetivo médio da
   semana, o mesmo do m²/dia) = aptos/dia·montador da semana.

Ex.: semana com os trechos 1 e 2 do Altus (3 + 3 aptos), 5,5 dias e 10 montadores →
6 ÷ 5,5 ÷ 10 = 0,11 apto/dia·montador. Semana sem montadores lançados fica sem valor.
Daí em diante vale a mesma regra das outras unidades: média tratada (P15 por torre), obra =
média simples das torres, semana sem concretagem não entra, cartões com variação, gráficos
e mapa de calor. A **meta** inicial é 0,24 apto/dia·montador (ajuste no campo Meta). A
tabela do Banco de dados semanal ganhou as colunas **Aptos** e **Aptos/dia·mont.** Se o mesmo
trecho/pavimento estiver lançado duas vezes na mesma semana, o painel conta as duas (como já
faz com a área e as concretagens). Na unidade concret./sem o valor continua sendo
concretagens por semana; só o rótulo ao lado da meta traz "·montador".

## Gráfico 4 — Evolução (eixo "calendário")

O eixo acompanha o filtro de período: **Semanal** mostra semana a semana todas as
semanas do mês escolhido; **Mensal**, mês a mês todos os meses do ano escolhido;
**Anual**, ano a ano todos os anos com dados; **Personalizado** escolhe pela duração
(até 62 dias semana a semana, até cerca de 2 anos mês a mês, acima disso ano a ano);
**Todo Período** segue semana a semana. Em cada período a obra tem **um ponto só**:
cada torre entra com a sua média (simples, ou tratada pelo P15 da própria torre) e a
obra é a **média simples das torres** (mesma regra do resto do painel) — não mais o maior
valor entre as torres. Ao passar o mouse, o balão mostra o valor de cada torre. Na unidade
**concretagens/semana**, a semana sem concretagem **dentro da vida da torre** (da 1ª à
última semana com produção dela) entra como **0** e conta na média — a linha da planilha
com área 0 ou, se a planilha nem lista a semana, uma semana criada pelo painel. Antes da 1ª
e depois da última semana da torre não conta (a torre ainda não existia / já terminou).
O zero nunca é descartado pelo corte P15, e o P15 é calculado só sobre as semanas com
concretagem. As unidades m²/dia, m³/dia, m²/h e apto/dia não ganham zeros (semana sem produção não
tem produtividade).

No eixo **"a partir da 1ª concretagem"** cada obra segue desde a própria 1ª concretagem, e as
obras **em andamento** (status da Ficha Técnica; sem status, a que concretou nas últimas 4
semanas) são comparadas **até a mesma semana do calendário**: a última em que todas elas têm
dado (hoje, 09/11/26). Origem Itaquera, que começou antes, chega à 35ª semana dela e Arte
Penha à 32ª — as duas terminam na mesma semana do calendário. Obra concluída não limita nem
é cortada (já terminou antes). A legenda informa a semana do calendário do corte e qual obra o
define. Com uma só obra selecionada não há corte; o eixo "calendário" também não é afetado.
O mapa de calor (gráfico 6) mostra todas as semanas de cada obra.

## Cartões com variação em relação ao período anterior

Têm o indicador: **PRODUT. GERAL**, **MELHOR OBRA (MÉDIA)**, **MELHOR OBRA (MÁXIMO)** e
**OBRAS COM MÉDIA ACIMA DA META** (aba Produtividade) e **CICLO MÉDIO**, **MELHOR OBRA (CICLO
MÉDIO)** e **MELHOR CICLO (MÍNIMO)** (aba Ciclo de Concretagem). Abaixo do valor principal
aparece seta verde para cima (melhorou), seta vermelha para baixo (piorou) ou traço amarelo
(igual, quando a variação arredonda para 0,0%), com o percentual (sempre uma casa decimal) e o
valor anterior.

- **Período anterior:** semana anterior (filtro Semanal), mês anterior (Mensal), ano anterior
  (Anual) ou, no Personalizado, o mês/ano cheio anterior ou a faixa de mesma duração logo antes.
  "Todo Período", ou período anterior sem dados, não mostra variação.
- **Valor anterior:** é o mesmo cálculo do cartão (mesmas obras selecionadas, mesma unidade,
  média comum ou tratada) aplicado ao período anterior — o número que o cartão mostra se o filtro
  for ajustado para esse período.
- **MELHOR OBRA:** se a melhor obra do período anterior era outra, o cartão avisa
  ("obra anterior: ...").
- **OBRAS COM MÉDIA ACIMA DA META:** o que varia é a parcela de obras acima da meta, então a
  diferença vem em % (ex.: −50,0%), com o anterior em "N de M (X%)".
- **Cartões do Ciclo:** menor é melhor. O percentual mede quanto o ciclo encurtou (+, seta verde)
  ou alongou (−, seta vermelha) em relação ao período anterior.

## Mapa de calor (gráfico 6)

Cada célula é a **média simples das torres da obra naquela semana** (mesma regra do
consolidado da aba GERAL e do gráfico 1). Na média tratada, a torre abaixo do corte
P15 sai da média da semana; se todas as torres da semana saíram, o número aparece
riscado. A coluna **Média** traz a média da obra no período (a mesma do gráfico 1 e
da aba GERAL) e a linha **Média das obras** traz a média entre as obras selecionadas
(a mesma do cartão PRODUT. GERAL); com uma só obra selecionada, a linha some. Passando
o mouse numa célula, o balão lista o valor de cada torre.

**Cores.** A escala é fixa pela **meta** da unidade (campo Meta do painel), não pelo menor
e maior valor da tela: vermelho em 50% da meta ou menos, amarelo em 85%, verde na meta
ou acima. As células das médias (coluna Média e linha Média das obras) usam a mesma
escala. Se a meta for zerada, a escala volta a ser relativa ao menor e ao maior valor.

## Contagem de semanas e Custos

Onde o painel diz "N semanas" (legenda do gráfico 1, balões, rodapé, tabela de Custo),
a conta é de **semanas distintas** — duas torres trabalhando na mesma semana contam uma
só. A média continua feita por torre. No gráfico semanal de Custos há **um ponto por
obra e semana** (custo somado das torres ÷ área somada); o balão informa quando a
semana teve mais de uma torre. Na Base semanal, a coluna Obra traz a torre ao lado.

## Efetivo (gráfico 4) e Ciclo de concretagem

**Efetivo.** É a média de montadores das **mesmas semanas que entram na produtividade**
(semanas com produção e equipe lançada), calculada por torre; a obra é a média simples
das torres. Na média tratada, entram só as semanas que passaram do corte P15 da própria
torre, para o ponto do gráfico falar das mesmas semanas nos dois eixos. Por isso não
coincide com a coluna EFETIVO da aba GERAL, que também conta semanas sem produção
(equipe já lançada antes da obra começar) e, no "ajustado", corta pelo próprio efetivo.

**Ciclo.** O ciclo médio é calculado **por torre**; a obra é a média simples das torres e
o cartão CICLO MÉDIO é a média simples das obras selecionadas (Origem Itaquera:
2,9 dias, contra 3,0 se todas as concretagens fossem juntadas). Mínimo, máximo e a
contagem de concretagens continuam sobre todos os eventos.

**Obras por período (Produtividade e Ciclo).** Os botões de obra dessas duas abas só mostram as
obras que estavam em execução no período escolhido; as demais saem dos botões, gráficos,
cartões e legendas (ex.: semana 23/11/26 - 29/11/26 não mostra Serena nem Altus, já
concluídas). A obra está em execução entre a 1ª concretagem e a última concretagem da Ficha
Técnica (semanas e concretagens já lançadas ampliam esse intervalo); obra com status
**em andamento** não tem data final, então continua aparecendo nos períodos seguintes. Obra
sem nenhuma data na Ficha e sem lançamentos não é escondida. Se nenhuma obra estiver em
execução no período, o painel avisa "nenhuma obra em andamento no período selecionado".
Voltando a um período anterior, os botões escondidos reaparecem com a seleção que tinham.

**Meta.** O campo Meta (comum a todas as unidades) tem o sinal **≥** antes da caixa: a meta é
um valor mínimo, atingida quando a produtividade é maior ou igual a ele. O cartão META também traz o **≥** acima do número.

**Aviso sob o filtro Período.** Em todas as abas (Produtividade, Ciclo, Custo e Ficha) a barra
de filtros traz, abaixo do Período, o texto "*IMPORTANTE: para visualizar o histórico de todas
as obras até o momento, selecione "Todo Período" no filtro Período." (parágrafo
`avisoPeriodo` no `index.html`).

**Filtro de status.** O filtro "obras concluídas / em andamento / todas as obras" só aparece
quando o período tem os dois tipos de obra em execução (ex.: todo o período, ou um mês em que
a Serena ainda está concluindo enquanto Arte Penha e Origem já rodam). Nos demais períodos
ele some e vale "todas as obras". A escolha feita fica guardada e volta quando o filtro
reaparece.

**Ficha Técnica.** Obedece ao filtro de período e de obra: só aparecem as obras cujo
período de execução cruza o período escolhido.
Com **remover todas** nenhuma obra aparece (inclusive Villagio Eucaliptos, que não tem
botão próprio); marcando ao menos uma obra, o Villagio volta a aparecer.
Nas obras com status **em andamento**, o campo *Última concretagem (platibanda)* mostra
"Em andamento"; a data só aparece quando o status da obra deixa de ser "em andamento"
(ex.: "obra concluída"). A data que está na planilha para essas obras é a previsão do
planejamento, por isso não é exibida enquanto a obra não conclui.
