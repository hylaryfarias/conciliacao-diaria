# Conciliação manual · Grupo Ragga

Conciliação diária de PIX, débito e crédito em três pontas: **PDV** (relatório de cupons),
**maquininha Sicredi** (relatórios do portal) e **extrato bancário**.

## Etapa 1 · PIX: PDV × maquininha

```bash
pip install python-calamine pandas openpyxl
python3 scripts/pdv_pix.py entrada/<relatorio_cupons>.xlsx saida
```

Gera `saida/pdv_pix_<inicio>_a_<fim>.xlsx` com o resumo de PIX por loja e dia e a lista
por cupom. Formas de pagamento do PDV tratadas como PIX de maquininha:
`PIX MAQUININHA`, `PIX - TEF`, `TEF - PIX`.

## Pastas

- `entrada/` arquivos recebidos (PDV, portal Sicredi, extrato)
- `scripts/` leitores e motor de cruzamento
- `saida/` resultados de cada rodada

## Etapa 2 · PIX: maquininha × extrato

```bash
python3 scripts/concilia_pix_banco.py entrada/<extrato>.xlsx entrada/<pdv_cupons>.xlsx entrada/<portal_loja>.xlsx ...
```

Período de fechamento = o coberto pelo portal (ou --de/--ate). Regra medida (ROBS, 54 de 54): PIX cai **D0 em dia útil**; sábado, domingo e
feriado caem no **próximo dia útil**. Sem taxa. Venda após a última data do extrato fica
como **"aguarda extrato"**, nunca como divergência.

## Regras aprendidas no dado

- **Data do PDV é dia de movimento.** Cupom antes das 06:00 pertence ao dia seguinte do calendário
  (299 de 301 caixas-dia). A maquininha e o banco usam data calendário.
- **Hora do PDV é a do fechamento do cupom**, até ~80 min depois do pagamento na máquina. Só desempata.
- **Máquinas POS (terminais APT…) não são integradas**: o caixa digita a venda, às vezes no dia
  seguinte e às vezes com a forma errada. A TEF (terminal TFI…) bate hora a hora.
- **Serviço não baixado é divergência.** A taxa de serviço é um item do cupom. Quando a máquina
  cobra cupom × 1,10 e o PDV fecha sem a taxa, o cliente pagou a mais do que o PDV diz e a sobra
  sai do caixa sem registro. O motor casa os dois lados (status "SERVIÇO NÃO BAIXADO"), soma na
  coluna "Serviço não baixado" e o painel conta como em aberto. 74 casos em 01–14/10, 71 deles
  no caixa PDV 02 da ISAIAS 01, à noite.
- **Comanda bate, forma não** (`scripts/concilia_cupom.py`, roda depois das três formas): soma o
  que sobrou sem par em cada cupom e procura na máquina, em qualquer modalidade, 1 a 4 vendas
  com a mesma soma (36 h antes a 30 min depois do cupom, até 3 h entre si). Mesa dividida com
  divisão de formas diferente nos dois lados. O painel marca "conciliado por total da comanda".
- **Conta dividida** (motor, automático): cupom sem par procura (b) um grupo de 2 a 4 PIX, todos em até 3 h, cuja soma bate o cupom; (c) o inverso, um PIX que
  paga 2 a 4 cupons fechados em até 3 h. Janela larga demais nos grupos gera par falso.
- **PIX a mais no banco não trava a venda.** Crédito "Vendas no Pix" sem venda própria é classificado:
  (a) PIX PAGO · MÁQUINA NÃO REGISTROU — há baixa PIX no PDV sem par na máquina com o mesmo valor:
  a máquina recusou/cancelou, o PIX entrou, o cupom fecha contra o banco; (b) PIX EM DUPLICIDADE —
  o valor já foi pago por outro crédito: cliente pagou duas vezes, devolver (ou DEVOLVIDO quando há
  DEVOLUCAO PIX do mesmo pagador no extrato); (c) OUTRA NATUREZA — sem venda de mesmo valor.
  Janela das vendas do PDV passa a ser por dia de movimento (madrugada do último dia entra).
- **Sobras dos dois lados se compensam** (Financeiro): baixa no PDV sem par e venda na máquina sem par
  são pagamento parcial de comanda. O painel abre o dia só pelo líquido |PDV sem par − máquina sem par|
  e mostra as duas listas em amarelo, para consulta.
- **Até R$ 1,00 é conciliado** (Financeiro): último passo do casamento aceita diferença de até R$ 1,00
  entre PDV e máquina na janela; no painel, dia e loja só ficam vermelhos se o aberto passar de R$ 1,00.
- **PIX só existe pela máquina** (QR code/TEF). PIX do PDV sem par na máquina → procurar cartão
  órfão de mesmo valor em D ou D−1 (o motor já faz e marca "PROVÁVEL FORMA ERRADA").

## Crédito e débito · etapa 1

```bash
python3 scripts/concilia_cartao.py entrada/<pdv_cupons>.xlsx entrada/<portal_loja>.xlsx ...
```

Gera `saida/concilia_credito_*.xlsx` e `saida/concilia_debito_*.xlsx`: PDV × maquininha pelo
valor bruto, cupom a cupom (PDV pode lançar de 30 min antes a 36 h depois da máquina). A ponta
do banco (D+1 útil, MDR, antecipação) é a etapa 2, ainda não iniciada.

## Ajustes de forma de pagamento (reclassificação)

Quando o PDV baixou com a forma errada e o caixa já fechou, o ajuste é feito no painel
(botão "Transferir para…" na pendência), com justificativa, autor e hora. Fica no banco de dados
do artefato, coleção `ajustes`, e é lido de volta a cada rodada com a ferramenta de dados do
artefato. O painel aplica os ajustes em cima dos números gerados.

## Funcionamento das lojas

- MAPOLI não abre sábado e domingo: esses dias ficam sem venda nos dois lados (traço no painel).
- ISAIAS 01 não abre às terças à noite.

## O que o operador baixou vale

Dois cupons baixados e um só pagamento na máquina é falta de caixa, mesmo com cupons idênticos
(mesmo caixa, valor e minuto). O motor mantém "SEM PAR NA MAQUININHA" e preenche "Cupom igual" com o
vizinho que casou, para a loja explicar. Vale (Ticket, Alelo, Pluxee, Fepas, Elo/Visa voucher) passado na
máquina no mesmo minuto de uma baixa de cartão/PIX sem par vira "PROVÁVEL FORMA ERRADA: VOUCHER",
transferível no painel para Voucher.

## Transferência de forma com evidência é automática

Regra do Financeiro (20/10): toda baixa com forma errada que tenha evidência na máquina (mesmo valor,
mesma loja, poucos minutos de diferença: PIX baixado e cartão na máquina, crédito × débito, dinheiro
baixado e PIX na máquina, vale baixado como cartão) é transferida direto, sem clique um a um. O registro
continua igual: um documento em `ajustes` no painel (id `<loja>_<data>_<cupom>_<origem>_<aut>`), com a
justificativa e a autorização da máquina, e a cópia em `ajustes/ajustes.csv`. Só o que não tem par
claro continua como pendência para decisão.

## Dia único: o dia de movimento

A venda vai da abertura do caixa até a reabertura da loja às 10h. O PDV já informa o dia de
movimento; a Sicredi e o extrato viram à meia-noite. Todos os leitores convertem a maquininha
para o mesmo dia do PDV (`pdv_pix.dia_movimento`: datetime − 10 h), então o cruzamento, as
planilhas de `saida/` e o painel usam um dia só. A coluna "Data calendário" guarda a data
original. `portal_sicredi.ler_portais` junta os Históricos de uma mesma loja (semanas diferentes,
exports sobrepostos) antes de cruzar. Exemplo: BIGGS 13, 09/10, PIX = R$ 2.440,69 nos dois lados
(40 cupons: 35 do dia, 2 do delivery fechados às 00:48 e 3 da madrugada).

## Virada de dia

Com o dia único, só sobra "virada" o cupom fechado no PDV depois das 10h do dia seguinte ao
pagamento na máquina (raro). O painel marca o Δ desses dias como "virada de dia ✓", lista o cupom nos dois dias
(com a data do outro lado em laranja) e cria uma pendência informativa "CONCILIADO · VIRADA DE
DIA" por cupom. Não é divergência e não entra no em aberto. Exemplo: BIGGS 13, 09/10, PIX
−R$ 95,08 = cupons 11328 e 11330 do delivery, pagos 09/10 à noite e fechados 10/10 00:48.

## Fechamento de dia conferido no caixa

Quando a diferença entre PDV e máquina apareceu na contagem física do caixa (sobra ou falta),
o dia é fechado no painel pelo botão "Fechar dia…" na coluna "Fechamento" da tabela de dias (o botão
existe em todo dia com relatório da máquina, para a conferência diária, inclusive nos que já batem), com o
valor conferido no caixa, justificativa, autor e hora. Fica na coleção `fechamentos` do artefato
(id `<loja>_<pix|credito|debito>_<data>`). O dia e as pendências daquela data saem do em aberto, a
loja fecha, e o registro aparece ao abrir o dia (com botão "Reabrir dia"). Primeiro caso: MAPOLI,
PIX, 08/10, R$ 6,00 a mais na máquina que sobrou no caixa físico.

## Painel

```bash
python3 scripts/gera_painel.py entrada/<pdv_cupons>.xlsx --de 2026-10-08 --ate 2026-10-14
```

Lê as planilhas de `saida/` e grava `painel/index.html` (template em `painel/template.html`,
cores e tipografia do Manual de Identidade Visual · Grupo Ragga). Publicado em
https://claude.ai/artifact/8hmLnVrM6CiE3omwzP7oms — republicar a cada rodada.

### Painel na Vercel

O mesmo `painel/index.html` roda fora do Claude em https://conciliacao-diaria.vercel.app.
`vercel.json` publica só a pasta `painel/` (as planilhas de `entrada/` e `saida/` não vão
pro site). Os ajustes, fechamentos e vistos ficam num Redis e passam por `api/dados.js`.
Configuração, uma vez só, no projeto da Vercel:

1. Storage → Create Database → **Redis** (Official Redis for Vercel) → plano **Free** (30 MB)
   → Connect ao projeto `conciliacao-diaria`. Isso cria a variável `REDIS_URL`.
   (Também funciona com Upstash: `KV_REST_API_URL`/`KV_REST_API_TOKEN` pelo Marketplace
   ou `UPSTASH_REDIS_REST_URL`/`UPSTASH_REDIS_REST_TOKEN` direto do site da Upstash.)
2. Deployments → Redeploy.

Sem senha por padrão: quem tiver o link vê e grava. Se um dia quiser proteger, basta
criar a variável `PAINEL_SENHA` em Settings → Environment Variables e redeployar; o
painel passa a pedir a senha uma vez e guarda no navegador.

Na primeira abertura com o banco vazio, `api/dados.js` importa `ajustes/seed_painel.json`
(cópia do que estava gravado no painel do Claude em 22/10). A partir daí, o que for
gravado na Vercel fica na Vercel; o painel do Claude e o da Vercel não se sincronizam.
Quem estiver com o painel aberto vê o que os outros gravam em até 5 s (o painel pergunta
ao banco se a versão mudou e só baixa os dados quando mudou).

`ajustes/importar.json` é o caminho do Claude para gravar no banco sem acesso direto a ele:
ajustes, fechamentos e vistos listados ali entram no banco na primeira leitura depois do
deploy (cada versão do arquivo é aplicada uma vez; nunca sobrescreve o que já está gravado;
`remover` apaga ids). Depois de importado, o conteúdo pode ser substituído pelo lote seguinte.

## Cartão · etapa 2: o que a Sicredi devia pagar × o que caiu na conta

```bash
python3 scripts/concilia_cartao_banco.py "entrada/extrato_todas_*.xlsx" entrada/portal/*detalhado*.xlsx --de 2026-10-01 --ate 2026-10-24 --aluguel "entrada/aluguel/*.xlsx" --recebimentos "entrada/recebimentos/*.xlsx"
```

Chave: (loja, data de pagamento, produto, bandeira). O portal informa, venda a venda, o líquido
(bruto − MDR) e a data efetiva do pagamento (sem ela, D+1 útil da data calendário); o extrato traz
o crédito já separado nesse eixo (`SICREDI DEBITO VISA`, `SICREDI ANTEC MASTER`, `SICREDI CREDITO ELO`).
Débito bate centavo a centavo. Crédito desconta a antecipação automática, cuja taxa muda por dia e sai do
próprio extrato (as bandeiras concordam entre si). Parte da ELO cai fora da antecipação, em D+2, pelo
líquido exato. O aluguel das máquinas é descontado da liquidação do dia da cobrança: o Histórico de
aluguel do portal (um arquivo por EC, `entrada/aluguel/aluguel_<EC>_<AAAA-MM>.xlsx`) entra no cálculo.
Melhor ainda é o **Relatório Detalhado de Recebimentos Pagos** (portal Sicredi, Meus Domicílios, um por EC,
`entrada/recebimentos/recebimentos_<EC>_<de>_a_<ate>.xlsx`): cada "Código de pagamento" é uma linha do extrato
e traz, venda a venda, o desconto de antecipação exato e as linhas "compensado por UR - Cobrança de Aluguel"
que mostram de qual liquidação (e bandeira) o aluguel saiu. Com ele o lote fecha sem deduzir taxa nem ratear
aluguel por tentativa (medido: ROBS, R$ 918,00 saíram em 02/10, 05/10 e de um voucher em 15/10).
Status por lote: CONCILIADO, DIVERGENTE, SEM CRÉDITO, AGUARDA EXTRATO, AGUARDA PORTAL (venda ainda sem
data efetiva no Histórico exportado; reexportar resolve), VENDA ANTES DO PERÍODO. Saída em
`saida/concilia_cartao_banco_<de>_a_<ate>.xlsx`; o painel lê as abas Recebimentos e Por dia de venda.

## Taxa de serviço sem o relatório por forma de pagamento

`scripts/isaias_taxa.py --loja "ISAIAS 01 - MARINGA" --de 2026-10-01 --ate 2026-10-20` cruza o relatório de
cupons (totais + operador, `entrada/pdv_totais_*.xlsx`) e o analítico (`entrada/pdv_analitico_*.xlsx`) com o
Histórico de vendas da Sicredi, sem depender da forma de pagamento: casa valor exato (até 36 h, comanda virada)
e cupom × 1,10 = máquina (até 2 h), o par mais próximo no tempo primeiro. Gera `saida/isaias_taxa_servico_<de>_a_<ate>.xlsx`
com a prova par a par (terminal exclusivo do caixa, minutos até o fechamento, concorrentes livres).

## Um mês por vez, numa página só

`painel/index.html` é só a tela (150 KB). Os dados ficam em `painel/dados/<AAAA-MM>.json` (um por mês,
~1 MB) e os cupons e lançamentos de cada loja em `painel/dados/<AAAA-MM>/<loja>.json`, carregados quando
alguém abre um dia. `painel/dados/meses.json` lista os meses; o seletor ao lado do "de / até" troca de mês
sem sair da página, e o "de / até" anda dentro do mês. `gera_painel.py --de --ate` grava o mês de `--de`.
`painel/claude.html` é a cópia com tudo embutido, para o artefato no Claude.

## Dia conferido e travado (15/12/2026)

Dezembro é conferido dia a dia: quando um dia está revisado, ele é travado em `ajustes/dias_fechados.json`
(`{"2026-12-01": {"fechado_em", "por", "nota", "importar_hash", "snapshot"}}`) para não mudar mais.
Vale o mesmo que a trava de mês (`ajustes/meses_fechados.json`), só que por dia de movimento:

- **API** (`api/dados.js`): nenhum ajuste ou fechamento com `data` nesse dia (ou com a data no id) entra,
  muda ou sai do banco. Pelo painel a gravação volta 423; na importação do repositório os ids do dia são
  pulados, salvo a versão de `ajustes/importar.json` selada com a trava (`importar_hash`).
- **Painel**: o dia aparece `fechado ✓ 🔒`, sem botões de fechar, reabrir, transferir ou desfazer; o carimbo
  mostra `🔒 dia conferido: 01` (ou `N dias conferidos`).
- **Retrato**: a trava guarda PDV, maquininha e Δ de cada ponta (loja × forma) do dia. `gera_painel.py`
  regera o dia normalmente (ele precisa seguir aparecendo com o banco), mas compara com o retrato: se
  algum número mudou, grava `mudou` no dia e o painel avisa em vermelho (`⚠ 01 mudou desde a trava`).
- **Scripts de fechamento automático** (fecha_batidos, fecha_auto, auto_transf, regra 4, regras 1 e 2)
  pulam pontas de dia travado.

Para travar: todas as pontas do dia fechadas, aí `fecha_dia.py 2026-12-01 "<nota>"` (recusa se sobrar
ponta aberta); regera o painel e sobe. Para mexer num dia travado é preciso autorização: tira o dia do
arquivo, faz a alteração, trava de novo (novo retrato e novo hash).

## Valor exato em outra forma vence a tolerância (15/12/2026)

Antes de fechar um casamento com diferença de centavos (até R$ 1,00), o motor (`concilia_pix.py`,
`concilia_cartao.py`: `cupom_exato_outra_forma`) olha se existe cupom de **valor exato** em outra forma que
passa na maquininha (cartão, PIX ou vale; dinheiro, pagamento online e venda a prazo não entram), até 3 h da
passada e sem passada própria na forma dele. Se existe, a passada é desse cupom (baixa em forma errada): fica
"sem par" e o cupom parecido fica livre para a passada certa; a transferência de forma entra pelo caminho normal
(prova = mesmo valor, única no dia). Medido em dezembro/2026: 183 casamentos com diferença; 15 min pegava só o
BIGGS 01 01/12 (débito R$ 40,55 era o cupom TEF-VOUCHER 90288, não o 70566 de R$ 40,00, que era o par do crédito
de R$ 40,00 na maquininha de motoboy); 3 h pega também os pares de delivery com as formas trocadas (BIGGS 02
01/12: 41,90/41,00; BIGGS 07 14/12: 40,40/40,05), porque o cupom de delivery fecha até ~3 h depois do pagamento.

## Lojas na Teknisa (regra anotada em 11/12/2026)
Conforme as lojas migram do Cloudfy para a Teknisa Retail, elas deixam de ter relatório da TEF (o PIX e os cartões
passam só pela maquininha e pelo banco). A lista de lojas e a data da migração está em `entrada/lojas_teknisa.csv`.
Para essas lojas o PDV vem do export "Vendas Realizadas no Período" da Teknisa cruzado com os "Lançamentos de Caixa"
(`scripts/teknisa_lanc.py`); a forma de pagamento só aparece no export depois que o dia é consolidado na Teknisa.

## Justificativa do fechamento: só o que compete à diferença (15/12/2026)

A justificativa de um fechamento explica **a diferença de fato** (sobra/falta), item a item: cupom sem passada,
passada sem cupom, centavos. O que não compõe a diferença não entra: transferências de forma (já estão
registradas como ajuste no painel), comanda agrupada que fecha em zero, histórico de correção ("o motor tinha
casado errado", "era X antes"). Dia que bate: "PDV e maquininha batem no <forma>, cupom a cupom", e só.
A justificativa de uma transferência descreve o caso como ele é (cupom, passada, valor, terminal, por que casa).

## Como responder (anotado em 11/12/2026)
Respostas sucintas: o resultado e o que falta, sem recontar o caminho. Detalhe só quando ela pedir.

Pedir arquivo só quando ele já pode existir na data de hoje (horário de Brasília, servidor está em UTC). Extrato de D só existe em D+1; Recebimentos com data efetiva só à tarde de D+1. O que ainda não existe não entra em "o que falta": entra como "amanhã, quando sair". Pedido inútil = perda de confiança (14/12).

## Regras aprovadas em 11/12/2026 (sobra/falta)
- **Vale de mesmo valor no dia**: cupom lançado como PIX/cartão no PDV e passada de vale (Alelo, Ticket, Pluxee…) de
  mesmo valor na máquina no mesmo dia, mesmo fora do mesmo minuto, é transferência de forma (sem outro par em aberto).
- **Comanda agrupada**: uma passada na máquina igual à soma de 2 ou 3 cupons em aberto em até 30 minutos (operador
  cobrou duas comandas juntas) casa os cupons com a passada; se os cupons são de outra forma, viram transferência.
- **NÃO vale** casar por mesmo valor em outro dia (até 3 dias): prova fraca, ela recusou.
- **Arquivo TEF** (`entrada/pix_tef_<de>_a_<ate>.xlsx`): é o export "vendas" resumido do portal (Data, Hora, Método, Valor,
  Status, Loja - Descrição), todas as lojas Cloudfy num arquivo só; nele a MAPOLI vem com o nome **CASARIA** (o leitor já
  traduz). Só as linhas PIX entram no cruzamento; cartão e voucher vêm do detalhado por EC.
- **PIX da conta só prova cupom do mesmo dia** (15/12/2026): um PIX que caiu na conta sem passada na máquina só explica um
  cupom PIX sem par do mesmo dia de movimento (ou da madrugada seguinte, que o banco credita no dia calendário seguinte).
  Antes a janela era de 4 dias e um PIX de 11/12 "provou" um cupom de 08/12 na BIGGS 05; o dia fechou como bateu e era falta.
- **NUNCA casar venda de uma loja com outra** (14/12/2026): passada na máquina de uma loja nunca explica cupom de outra loja,
  mesmo com valor igual e horário próximo (ex.: ROBS débito R$ 77,15 23:56 × BIGGS 02 cupom R$ 77,15 00:20 em 01/12 é coincidência).
  Cada loja fecha só com o próprio PDV, a própria máquina e o próprio extrato. Nem sugerir. Também NUNCA transferência ou ajuste entre lojas (18/12/2026): todo ajuste tem uma loja só, de origem e de destino.

## Taxas contratadas com a Sicredi (anotadas em 11/12/2026, iguais nas 17 lojas)
- Crédito à vista: Mastercard/Visa 0,91% · ELO/AMEX 1,35% · Cabal 1,40%. Débito: Mastercard/Visa 0,75% · ELO 1,05% · Cabal 1,10%.
- Antecipação automática 1,46% ao mês, cobrada sobre o bruto, proporcional aos dias entre o pagamento e o vencimento
  (venda + 30 dias, movido para o dia útil seguinte). Medido em novembro: 22.214 de 22.558 vendas batem com até R$ 0,05.
- PIX sem taxa. Voucher (Alelo, Ticket, Pluxee…) 3,60% (medido 3,04% em novembro); voucher ainda não é conciliado
  cupom a cupom nem no banco, só o total do dia na aba Caixa.
- Aluguel das máquinas: 154 máquinas, R$ 8.166,00/mês no contrato. Cobrado: out R$ 8.166, nov R$ 1.401, dez R$ 2.284.
- Novembro: 384 vendas de cartão nacional cobradas acima do contrato (crédito ~2,5%, débito ~1,5%), R$ 257,21 a mais.

## Taxas no motor (gravado em 11/12/2026)

- `entrada/taxas_sicredi.csv` guarda a taxa contratada por produto e bandeira (MDR), a antecipação (1,46% a.m.) e o
  voucher (3,60%). `concilia_cartao_banco.py` confere cada venda paga pela Sicredi contra essa tabela: MDR = bruto ×
  taxa (folga de R$ 0,01) e antecipação = bruto × 1,46% × dias/30, com vencimento = venda + 30 dias movido para o dia
  útil seguinte (folga de R$ 0,05 ou 2%). Só o que foi cobrado **a mais** entra na lista.
- Saída: aba "Taxas fora do contrato" no `concilia_cartao_banco_*.xlsx` e o arquivo `saida/taxas_fora_do_contrato_<de>_a_<ate>.xlsx`
  (aba "Por máquina" + "Vendas"), pronto para mandar à Sicredi. No painel, aba Fechamento: chip "N vendas com taxa
  fora do contrato (R$ X a mais)" e, em cada loja, "taxa fora do contrato: N vendas (+R$ X)".
- Novembro/2026 (medido com o motor): 383 vendas, R$ 353,71 a mais, 380 delas na BIGGS 06 e 363 numa única máquina
  (terminal TFI5EE70: crédito a 2,45% em vez de 0,91%, débito a 1,45% em vez de 0,75%). É a máquina que está cadastrada
  fora do contrato, não a loja.

## Taxas novas (negociação, vigência 12 meses) — em vigor desde as vendas de 12/12/2026

Tabela MDR negociada com a Sicredi (print de 15/12/2026):

| | Débito | Crédito | Parcelado 2–6 | Parcelado 7–12 | Voucher |
|---|---|---|---|---|---|
| Visa e Master | 0,58% | 0,81% | 3,05% | 3,39% | sem mudança |
| Demais bandeiras | 0,89% | 1,35% | 4,05% | 4,39% | sem mudança |

- Medido no detalhado das 17 lojas: até 11/12 o MDR era 0,91/0,75 (Visa/Master) e 1,35/1,05 (ELO); **de 12/12 em
  diante** 0,81/0,58 e 1,35/0,89, em todas as lojas. A tabela entrou dois dias antes do combinado (14/12).
- `entrada/taxas_sicredi.csv` tem as linhas com `vigencia_de = 2026-12-12`; o motor confere MDR = bruto × taxa pela
  data da venda, e a antecipação segue 1,46% a.m. proporcional aos dias (conferida à parte). Parcelado fica anotado
  na tabela mas ainda não é conferido venda a venda (o relatório de recebimentos traz uma linha por parcela).
- Aba "Taxa aplicada por loja" (no `concilia_cartao_banco_*.xlsx` e no `taxas_fora_do_contrato_*.xlsx`): taxa
  efetiva por loja × produto × bandeira × contrato em vigor. Vendas fora do contrato continuam na aba própria e no
  chip do painel.

## Texto do fechamento (aprovado em 14/12/2026, manter assim)

Botão de copiar da aba Fechamento, formato WhatsApp: cabeçalho em negrito com período, uma linha de contexto, e quatro
blocos curtos: 💳 Vendas (PDV × máquina), 🏦 Caiu na conta (com o motivo da diferença, o que falta cair e o que espera
o Histórico), 💸 Taxas (MDR, antecipação, aluguel e vendas fora do contrato por loja), 🧾 Caixa (fechados, sobra,
falta, líquido, dias em conferência com a loja). Sem contagem de fechamentos na sobra/falta e sem "todas as diferenças
com justificativa registrada". Fecha com "Painel: conciliacao-diaria.vercel.app".

## Venda cancelada devolve a antecipação (14/12)
No relatório de Recebimentos, a venda de crédito cancelada vem com "Desconto antecipação" negativo (a Sicredi devolve a taxa da venda cancelada), mas o "Valor líquido" da linha não inclui essa devolução. No banco o lote cai com ela. Por isso o painel mostrava todo dia "caiu a mais contra o esperado" (R$ 0,35 a R$ 5,40 por lote, sempre positivo, só crédito): não era arredondamento. O motor agora soma a devolução no líquido esperado do lote (`liq_banco` em `ler_recebimentos`). Medido 01–10/12: Δ total dos lotes conciliados caiu de R$ 22,88 para R$ 0,22, e o "divergente" ISAIAS 03 02/12 (+R$ 2,59) fechou. Arredondamento de verdade é ±R$ 0,01–0,02 por lote.

## Lote pago junto com vendas de fora do período (14/12)
A Sicredi paga num lote só vendas de dias diferentes (10 e 11/12 caíram juntas em 14/12). O motor confere o lote inteiro, mas o Δ agora é repartido por bandeira na proporção do líquido do período: a falta de uma venda de fora do período não vira cobrança do dia que está no painel (caso: AMEX do BIGGS 02 de 11/12 apareceu como "divergente" no painel de 01–10). E a data de pagamento programada no Recebimentos (linhas depois do último dia completo do export) agora vale como data da venda: a AMEX de 11/12 cai em 15/12 como "Liquidação de Venda", sem antecipação, e não em 14/12.

## Estorno de aluguel de máquina (15/12/2026)

Quando a Sicredi cobra aluguel indevido e devolve, o extrato traz uma entrada `REEMBOLSO POS SICREDI` na conta da loja.
Não é venda nem lote: `concilia_cartao_banco.estornos_aluguel` separa essas entradas na aba **Estornos de aluguel**, o
painel leva para `loja.estorno_aluguel` e mostra na Taxas do mês (coluna Aluguel, "estorno −R$", abatido do total), na
ponta "Taxas e aluguel" da loja e no texto da diretoria (linha abaixo de 💸 Taxas). Só entradas; a cobrança em si continua
vindo do Histórico de aluguel / Recebimentos. Caso: 14/12/2026, BIGGS 06 R$ 870,00, BIGGS 10 R$ 15,00, BIGGS 12 R$ 8,29.

## Regra 4 (aprovada em 14/12/2026): dinheiro com correspondência exata
Cupom lançado como DINHEIRO no PDV com o mesmo valor de uma passada da máquina sem cupom, no mesmo dia, vira a forma da máquina (transferência dinheiro → PIX/crédito/débito). Se houver mais de um cupom dinheiro com o valor, vai o mais próximo no horário. Caso medido: BIGGS 02, 09/12, o caixa fechou cinco comandas como dinheiro de madrugada e às 17:50 (R$ 253,05) que tinham passado na máquina. Medido em 01–12/12: 33 trocas, R$ 1.443,59, 15 delas no BIGGS 02. Script: scratchpad `mede4.mjs` + `regra4.py <de> <ate> [--grava]`.

Formato ajustado em 14/12 (tarde): sub-linhas começam com ">" na coluna 0 (citação do WhatsApp; com espaço antes não funciona); bloco Vendas em 4 linhas ("💳 *Vendas:* " / "PDV … · " / "Máquina … " / "Resultado: (±R$ …)") e linha em branco depois; "a cair" traz a data do lote ("R$ 33,05 cai 15/12"); sem linha "Nenhuma loja em conferência"; lote sem Recebimentos: "+R$ X em N lotes que o Recebimentos ainda não cobre".

Regra 4 estendida (14/12, "é troca de forma, mesma coisa"): além de dinheiro, vale o cupom em VOUCHER, "Pagamento online" só quando a forma Teknisa é DELIVERY DIRETO (iFood continua fora: o pedido é pago na plataforma) e "Venda a prazo". Mesmo critério: valor exato, cupom de 15 min antes a 3 h depois da passada (delivery direto: até 1 h antes, o pedido é lançado antes de ser pago na entrega), sem cupom em aberto na própria forma que explique. Medido 01–12/12: 34 trocas, R$ 1.657,45 (14 dinheiro, 11 delivery direto, 9 vale). Caso: BIGGS 04 09/12, primeiro dia no Teknisa, o caixa 003 fechou as comandas da noite em lote às 02:2x com a forma que calhou; BIGGS 13 09/12, 4 pedidos de delivery direto pagos na máquina.
Sincronização com o painel publicado: `sync_prod.py <mes>` simula o banco (todas as versões commitadas do importar.json, HSETNX/HSET/HDEL) e monta `atualizar`/`remover` do mês com o que mudou. Rodar sempre que um fechamento já commitado for refeito. Scripts que tiram fechamento pra refazer também tiram do `atualizar` (senão o HSET devolve o velho).
Delivery direto (14/12, Financeiro): muitos pedidos são baixados como "delivery direto" sem a forma real; a forma correta vem da passada da máquina (regra 4). O que não casar com passada nenhuma é dinheiro na entrega ou valor diferente (taxa de entrega, troco): fica como está e vai na lista pra loja.

## Venda não paga pela Sicredi (16/12/2026)

"Eu preciso saber quando tiver algo pendente e não foi pago." O passo `scripts/pendentes_sicredi.py` roda todo dia dentro do `roda_tudo.sh`, antes do painel, e grava `saida/pendentes_sicredi.xlsx`.

- **Não pagos**: venda de cartão que a loja deu como paga e a Sicredi não aprovou. Entra quando (1) no export mais novo do portal a venda está com Status "Pendente" (vem com Produto "Todos os serviços", bandeira n/a, MDR zero, sem pagamento efetivo), ou (2) a TEF registrou débito/crédito "Aprovada" e não existe venda Aprovada/Autorizada na Sicredi de mesmo valor, mesma loja, em até 5 minutos. O cupom do PDV vai junto quando existe.
- **Aprovada depois**: venda que esteve Pendente num export e virou Aprovada no seguinte (informativo; o motor passa a casar o cupom).
- No painel: aviso vermelho no topo ("⚠ N vendas não pagas pela Sicredi · R$ X", com a lista no título) e, no conciliador de caixa, a venda entra no "Esperado na conta" da forma e do dia, com o status do banco "não pago R$ X · pendente Sicredi". Assim o "Caiu na conta" mostra a diferença em vez de dizer que caiu tudo.
- PIX pela TEF não passa pelo portal Sicredi (vai direto para a conta e é conferido no extrato) e voucher é pago pela operadora; por isso o cruzamento TEF × Sicredi olha só débito e crédito.
- Medição de 01/11 a 13/12: das vendas de cartão aprovadas na TEF, só as duas da MAPOLI (25/11 R$ 27,77 e 11/12 R$ 30,08, terminal TFI5EE8F, TEF offline) não foram aprovadas pela Sicredi. BIGGS 05 e BIGGS 13 em 12/11 vieram pendentes no export de 13/11 e aprovadas no de 19/11 (pagas em 18/11); novembro não se mexe.

## Auditoria dos recebimentos e regra de mostrar tudo (17/12/2026)

"Vc teria que ter me mostrado qualquer inconsistência" — toda inconsistência encontrada nos relatórios entra na resposta, sem esperar a pergunta.

`scripts/audita_recebimentos.py` roda todo dia no `roda_tudo.sh` (desde o dia 1º do mês) e grava `saida/auditoria_recebimentos.xlsx`. Cruza cada linha do Relatório de Pagamentos de todas as lojas com os relatórios de vendas e aponta: pago sem venda aprovada; venda aprovada com pagamento vencido que não aparece em nenhum pagamento; venda cancelada sem desconto, desconto sem venda paga ou cancelamento com valor diferente; venda paga duas vezes; valor pago diferente do vendido; liquidação mais de 2 dias úteis depois da prevista (feriados nacionais fora); e lançamento fora do padrão (ex.: "CR-Pagamento de Auxílio Social do Governo Federal", BIGGS 06, 25/11, R$ 0,26). No painel: aviso vermelho no topo, com a lista no título. A inconsistência pertence ao dia da venda: só aparece quando esse dia está no período filtrado e já completo (a venda de novembro paga em dezembro é assunto do fechamento de novembro, não aparece no painel de dezembro).

- Venda de crédito cancelada depois de paga: a Sicredi desconta o líquido e devolve a taxa de antecipação; com a devolução contada o par fecha em zero (dezembro, 38 vendas: R$ 0,02 de arredondamento).
- Atraso de 1 a 3 dias corridos em venda feita perto da meia-noite, voucher ou fim de semana/feriado é normal e não entra.
- Medição de 01/11 a 15/12: única inconsistência real é a venda MAPOLI 25/11 R$ 27,77, pendente na Sicredi e paga em 17/12 (novembro não se mexe).

## Forma errada automática (18/12/2026)

"PROVÁVEL FORMA ERRADA" com correspondência forte é transferida sem perguntar (`scripts/auto_forma.py --grava`):
valor exato, mesma loja; a passada de destino está livre (sem par no PDV; no voucher, não casou com cupom de voucher);
uma passada para o cupom e um cupom para a passada; horário até 40 min, ou delivery (cupom de madrugada) com a passada
antes, no mesmo dia de movimento. O que não passa nesses critérios fica para a revisão. Depois,
`scripts/fecha_auto.py <dia>... --grava` fecha como batido o que zerou. Dia já fechado com falta que tinha a passada
em outra forma é refeito (`--reabre`) e entra em `atualizar.fechamentos`.
VR (Refeição/Benefícios) passa na maquininha Sicredi pela TEF, mas não aparece no relatório de vendas da Sicredi: a VR
paga direto na conta (PIX "VR BENEFICIOS"). Voucher VR se confere no relatório da TEF.

## Ordem de busca: o mais perto do real primeiro (18/12/2026)

"Vc só busca em outras referências depois de não achar nada que seja o mais próximo possível do real." Ordem:
1. mesma forma, mesmo minuto, valor exato (inclusive dois cupons da mesma forma pagos numa passada só, no mesmo minuto);
2. só então outra forma no mesmo dia de movimento (forma errada, comanda);
3. só então outros dias ou outros relatórios (banco, TEF).
Comanda e forma errada nunca usam passada de outro dia de movimento (BIGGS 02: cupom 2001513 do dia 16 tinha levado
débito 91,80 + 6,00 e PIX 30,90 do dia 15; o débito 91,80 das 21:36 é dos cupons de débito 43,40 + 48,40 das 21:37).

## Fechamento automático do que for possível (21/12/2026)

"Fecha tudo que vc conseguir, até o dia completo. E eu volto revisando." `scripts/fecha_dia.py <de> <ate> --grava` fecha
cada loja/forma/dia aberto com a justificativa só do que compõe a diferença: cupons sem pagamento (falta), vendas da
máquina sem cupom (sobra), serviço não baixado, virada de dia, comanda agrupada na mesma forma (2 ou 3 cupons em até
10 min = uma passada de 90 min antes a 30 min depois) e diferença dentro da tolerância. Não fecha quando a conta não
bate dentro de R$ 1,00 ou quando há comanda paga em formas diferentes sem correspondência forte: esses ficam para a revisão.
Comanda paga em duas formas com tudo perto do cupom vira transferência da parte paga na outra forma.

## VR pela TEF (21/12/2026)

VR (Benefícios/Refeição) passa na maquininha pela TEF, mas a VR paga direto na conta: não aparece no portal Sicredi. `ler_vr_tef` (portal_sicredi.py) lê as linhas Voucher/VR aprovadas de `entrada/pix_tef_*.xlsx` e o `gera_painel.py` soma no vale da máquina do caixa (antes o VR aparecia como falta de vale). Cupom lançado como TEF - DEBITO com VR de mesmo valor na TEF até 5 min (sem passada de débito na Sicredi) é transferido débito → vale, aut "VR<hhmmss>". Medido 01–17/12: 23 cupons, R$ 1.535,15 (BIGGS 01, 04, 11, 12, 13, ISAIAS 01, MAPOLI, ROBS).

## PIX com vários cupons só com revisão (22/12/2026)

"Não vai ter PIX com vários cupons, só o contrário. Cupom com vários pagamentos é ok." e "Sempre com revisão os PIX: aponta e eu decido." O `concilia_pix.py` continua casando um PIX com 2 a 4 cupons de soma exata (grupo N:1), mas a partir de dezembro/2026 o `gera_painel.py` só aceita o grupo listado em `ajustes/pix_grupos_aprovados.json` (chave `loja|dia de movimento|aut. do PIX`). O grupo novo fica com "· A REVISAR" na linha e vira pendência "PIX COM VÁRIOS CUPONS · A REVISAR" com a lista de cupons; aprovado, entra no arquivo; recusado, sai do casamento (PIX sobra, cupons faltam). Aprovados em 22/12: os 23 grupos de 01–17/12. O grupo 1:N (um cupom pago em vários PIX) não precisa de revisão.

Caixa (22/12/2026): "Voucher IFood (Desconto)" (BIGGS 13, Cloudfy) é desconto do iFood e não passa na maquininha; o `gera_painel.py` passa a contar em Pagamento online, não em vale (era a falta de R$ 2,00 a R$ 30,00 no vale do BIGGS 13 em 02, 03, 05, 06 e 07/12).

## PADRÃO: o painel só mostra dias COMPLETOS (29/12/2026)
O painel nunca mostra dia incompleto. O dia de movimento D vai até 10h de D+1, então D só entra quando o PDV cobre D e o
relatório de vendas da maquininha de **todas** as lojas e a TEF já cobrem D+1 (a madrugada). `gera_painel.py` corta o
`--ate` sozinho no último dia completo e avisa (só passa com `--incompleto`). Revisão e fechamento seguem o mesmo limite.
- **Loja a loja (30/12/2026).** Cada loja Teknisa (BIGGS 02, 04, 05, 06, 07, 08, 13) tem o próprio relatório de cupons, e o arquivo `..._a_<fim>.xlsx` só garante o dia de movimento até `<fim> − 1`. O corte usa o **menor** fim entre as lojas. Erro que isso evita: em 30/12 o relatório Teknisa da BIGGS 02 e da BIGGS 04 parava no meio do dia 28, o painel mostrou o 28 e foram gravados fechamentos com dados incompletos.
- **Todas as fontes, loja a loja, pelo conteúdo (30/12/2026).** `scripts/completude.py` mede até que dia cada fonte está completa em cada loja: PDV, vendas da maquininha, TEF, recebimentos Sicredi e banco. Ter recebido o arquivo não prova nada: o relatório pode ter sido exportado no meio do dia. O painel para no menor dia completo. Erro que isso evita: o relatório de recebimentos da MAPOLI exportado às 9h36 de 28/12 trazia só 9 vouchers e valia como completo até 30/12.
- **Regra A do banco (Financeiro, 30/12/2026).** O dia só entra quando o extrato já tem TODOS os pagamentos de cartão das vendas dele, nas datas programadas pela Sicredi (relatório de recebimentos), conferidos lote a lote: qualquer lote "AGUARDA EXTRATO" ou "AGUARDA PORTAL" segura o dia para todas as lojas. Exemplo: venda Elo da BIGGS 12 de 28/12 (00:27 de 29/12) programada para 31/12 segura o 28 até o extrato de 31/12. PIX: o dia D precisa do extrato inteiro de D+1; o último dia de um export feito durante o dia não conta como inteiro.
- **Claude não confere, não transfere e não fecha dia que não esteja completo para TODAS as lojas**, mesmo que o painel mostre o dia. Antes de mexer num dia novo: rodar o painel e confirmar que o corte não reduziu o `--ate`.
- **Banco (Upstash, plano grátis: 500 mil comandos/mês).** A importação do `importar.json` grava só o que falta ou mudou (antes regravava tudo a cada publicação e estourou o limite em 30/12). Juntar alterações e publicar menos vezes; o painel aberto consulta a versão a cada 30 s, só com a aba visível.

