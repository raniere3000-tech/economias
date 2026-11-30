# Painel de entradas de economias de esgoto 2026

Contexto para continuar o desenvolvimento no Claude Code. Este arquivo resume tudo o que foi decidido até agora.

## Regras de trabalho

- **Pergunte antes de executar.** Quando houver dúvida sobre regra de negócio, layout ou formato, faça as perguntas necessárias antes de mudar o código. O dono do painel prefere responder perguntas a receber algo diferente do que pediu.
- **Valide os números.** Confira toda mudança de cálculo com `tests/conferir_totais.py`, que recalcula os números em Python de forma independente.
- **Mantenha um arquivo só.** O painel é um único `index.html`, sem build e sem dependências além das Google Fonts.
- **Escreva em português do Brasil.** Os textos da interface e os comentários do código ficam em português.
- **Mantenha a aba Dados em dia (pedido do usuário, 30/10/2026).** Quando as regras com o cadastro estiverem implementadas, o painel ganha uma aba **Dados** com todas as regras enumeradas, explicando em detalhe como cada cálculo é feito e o que é considerado. Toda mudança de regra ou ajuste de cálculo atualiza também a aba Dados, na mesma versão.
- **Aumente a versão a cada atualização.** A constante `VERSAO_SITE` no `index.html` aparece no cabeçalho (`<span id="versao">`). Suba a versão em toda mudança publicada, para identificar a versão em uso e poder voltar à anterior pelo histórico do Git.

## Objetivo

Desde a v1.23 o painel tem dois painéis com as mesmas regras: **Esgoto** e **Água** (economias a mais de água: novas entradas e aumentos de economias, mês a mês, contra dez/25). O texto abaixo fala de esgoto; para água vale o mesmo trocando as colunas (ver "Painel Água").

Medir quantas **economias** passaram a faturar esgoto em 2026, mês a mês, comparando com dezembro de 2025, e quanto isso representa no faturamento de esgoto. O foco são as economias, não as matrículas. As saídas aparecem só para conhecimento e **nunca são descontadas** do total.

## Origem

A base vinha do sistema em .xlsx. Como tinha mais linhas do que o Excel suporta, foi exportada em partes: 3 abas, de dezembro de 2025 a fevereiro de 2026, de março a maio de 2026 e de junho a setembro de 2026. As referências vão até setembro de 2026.

- **Primeira tentativa:** consolidar no próprio Excel, com PROCX, EMPILHARV e SOMASES. Travou por causa do volume.
- **Restrições:** o usuário não quer Power Query, e o sistema só exporta .xlsx (CSV não é opção).

O painel nasceu para substituir essa consolidação. Ele é publicado no GitHub Pages, num repositório novo em outra conta do GitHub.

## Estrutura do repositório

```
index.html                  painel completo (HTML + CSS + JS + worker inline)
README.md                   instruções de uso
.gitignore                  bloqueia *.xlsx, *.xls, *.csv e ~$* (dados nunca vão para o repositório)
CLAUDE.md                   este arquivo
tests/gerar_base_teste.py   gera base sintética no formato da exportação
tests/conferir_totais.py    recalcula os números do Resumo em Python para conferência (e o comparativo com listas Virar)
tests/gerar_lista_teste.py  gera uma lista "Virar para Água e Esgoto" a partir da base sintética
tests/gerar_base_contratos_teste.py  acrescenta à base sintética trocas de titularidade em que só o contrato antigo faturou
tests/gerar_cadastro_teste.py  gera um cadastro de dez/25 sintético a partir da base sintética
tests/gerar_cadastro_atual_teste.py  gera um cadastro atual sintético (ULTIMO_CONTRATO, SIT_CONTRATO, TIPO_FATURAMENTO) para os filtros do cadastro atual
```

Publicação: GitHub Pages, branch `main`, pasta raiz. Para atualizar, basta substituir o `index.html`.

## Dados de entrada

Cada aba precisa ter, com o cabeçalho na linha em que aparece `NUM_LIGACAO` (a leitura procura nas primeiras 30 linhas), as colunas abaixo. A comparação dos nomes ignora acentos e maiúsculas.

`NUM_LIGACAO, NOM_CLIENTE, CIDADE, SUB_CATEGORIA, SIT_LIG, SIT_CONTRATO, Referência, ULTIMO_CONTRATO, COD_GRUPO, TIPO_FATURAMENTO, Faturamento_bruto_direta_agua, Faturamento_bruto_direta_esgoto, Qtd_eco_fat_agua, Qtd_eco_fat_esgoto, Eco_total`

- **Mais de um contrato no mesmo mês (v1.29, pedido do usuário):** com troca de titularidade, o contrato encerrado (NÃO) pode ter faturado e o novo (SIM) vir zerado no mesmo mês. Até a v1.28 valia só a linha do SIM, e a matrícula aparecia sem faturar (em dez/25 virava "recuperada – ativa sem faturar"). Agora, em `Store.build()`: fatura no mês se qualquer contrato faturou; `qa`, `qe` e `et` = o maior valor entre os contratos; `fa` e `fe` = soma; grupo e tipo da linha do SIM (`sel`); `D.ult` = 1 SIM, 0 NÃO, 2 "SIM + NÃO". Vale para todos os meses e para esgoto e água. Os meses com mais de um contrato saem em `d.multi` (`j`, valores da regra antiga `qa/qe/fa/fe`, `n` contratos). A aba Dados mostra o antes e depois (`antesDepois()`, que prepara uma cópia com os valores antigos; `htmlAntesDepois()`, `exportAntesDepois()` → `antes_depois_contratos_<serviço>.csv`). Base guardada por versão anterior não tem `multi`: o painel pede ↻ Atualizar. Teste: `python tests/gerar_base_contratos_teste.py base_teste.xlsx base_multi.xlsx` (40 casos em dez/25, 20 em mar/26) e `conferir_totais.py --cad cad_teste.xlsx base_multi.xlsx`: agora dez/25 194 matrículas e 307 economias, 2.368 economias novas e 1.476 matrículas; com a regra antiga (versão anterior do `conferir_totais.py`) 155, 246, 2.429 e 1.515 — os mesmos números da coluna "Antes" da aba Dados.
- **Linhas consideradas (v1.18):** *(substituída pela regra de mais de um contrato da v1.29 acima: não vale mais só a linha do último contrato)* entram **todos os contratos** da matrícula, sem filtro de `ULTIMO_CONTRATO`. Com troca de titularidade, os meses anteriores vêm só com o contrato antigo (NÃO) e precisam contar; até a v1.17 o filtro SIM apagava esses meses, e a matrícula parecia nova na base no mês do contrato novo. **Cada matrícula conta uma vez por mês:** com mais de uma linha da mesma matrícula na mesma referência, vale a do último contrato (SIM); entre contratos iguais, a de mais `Qtd_eco_fat_esgoto`; no empate, a última lida (`build()`). O cadastro (nome, cidade…) é o da referência mais recente, preferindo o último contrato. O rodapé mostra as linhas de contratos anteriores e as repetidas descartadas. A coluna "Último contrato" do Consolidado mostra SIM/NÃO do contrato usado no mês (`D.ult`).
- **Abas e meses repetidos (v1.32, pedido do usuário):** o usuário vai acrescentar abas novas ao mesmo arquivo conforme os meses fecham. Todas as abas de todos os arquivos são lidas (inclusive ocultas, `sheetList()`); o mês vem só da Referência de cada linha, nunca do nome da aba. No worker, `Store` guarda a aba de cada linha (`rAba`, `abaNomes`) e os meses de cada aba (`stats.abas[].meses`); `build()` conta a mesma matrícula e mês vinda de abas ou arquivos diferentes em `stats.dupAbas` ({ref, a, b, n}). Como essas linhas viram "mais de um contrato" (economias = maior, faturamento = soma), um mês repetido dobra o R$: o Resumo mostra o aviso laranja `#avisoAbas` (`avisoAbas()`), e a aba Dados tem a seção "Abas lidas e meses de cada aba" (`htmlAbas()`), com os meses de cada aba e os meses em mais de uma aba (repetido × dividido sem matrículas repetidas). Base guardada por versão anterior não tem `meses`: pede ↻ Atualizar.
- **Diagnóstico dos aumentos (v1.33, sem mudar números):** o usuário acrescentou out/26 e os aumentos de água pularam de no máximo 530 para 2.030 (mesma consulta dos outros meses, sem aviso de mês repetido). Na aba Dados, `htmlDiagAum()`/`diagAum()` mostram por mês quanto dos aumentos (`D.eA`) vem de mês com mais de um contrato (`D.ult === 2`), de economias do serviço maiores que o `Eco_total`, iguais às do outro serviço, que voltam no mês seguinte, de quem faturava em dez/25 × entrou em 2026, e pelo tamanho (1, 2–5, 6+); no mês escolhido (`#dgAumMes`, padrão o de mais aumentos), COD_GRUPO e cidades, e `exportDiagAum()` → `diagnostico_aumentos_<serviço>_<mês>.csv`. **Pendente:** decidir com o usuário depois que ele olhar out/26 na base real.
- **Economias limitadas ao Eco_total (v1.34, decisão do usuário):** no arquivo de aumentos de out/26 (esgoto, base real) 67 de 83 matrículas faturaram exatamente o dobro do Eco_total, quase todas sem conta em set/26: duas contas na mesma Referência dobram a Qtd_eco_fat. Agora `prepara()` faz `d.Q = min(Qtd_eco_fat, Eco_total)` quando Eco_total > 0 (`d.Qraw` guarda o valor da base; `d.capEco`/`d.capN` por mês, mostrados no diagnóstico de aumentos). Vale para todos os meses, água e esgoto. O faturamento (R$) **não** muda (o valor das duas contas foi faturado no mês; o usuário não decidiu, ficou o padrão). Aba Dados: regra 7 nova, renumeração (grupos 9 a 14, limite 11, teto 15, conferências 21). `conferir_totais.py` aplica o mesmo limite. Base sintética (com 33 economias limitadas em set/26): esgoto 2.397 = 295 + 100 + 1.952 + 50 aumentos, 1.509 matrículas; água 2.397 = 340 + 2.007 + 50; set/26 267; fat. das novas no ano R$ 1.402.182.
- **Base de metas em Excel (v1.36, pedido do usuário):** botão "⬇ Base de metas (Excel)" ao lado do analítico (`exportMetas()`), um arquivo por painel (`base_metas_<serviço>_<último mês>.xlsx`), respeitando os filtros. O .xlsx é gerado sem bibliotecas (`baixaXlsx()`/`sheetXml()`/`zipStore()`: zip sem compressão, `inlineStr`, estilos `XS`, `fullCalcOnLoad`). Aba **Resumo gerencial**: célula amarela B4 para digitar a meta anual; % atingido, falta, meta proporcional (meta ÷ 12 × meses da base) e % acumulado por mês são fórmulas; economias por mês e grupo, acumulado, matrículas, deixaram de faturar, total por cidade. Aba **Matrículas**: uma linha por matrícula com `ligMes > 0` — `MES_ENTRADA`, `MOTIVO_ENTRADA`, `GRUPO_ENTRADA`, `ECONOMIAS_ENTRADA` (parte do grupo; 0 quando a primeira entrada é aumento), `MESES_COM_AUMENTO`, `ECONOMIAS_AUMENTO`, `ECONOMIAS_NOVAS_2026` (= entrada + aumento), `NOVAS_<mês>`, as 8 colunas da base no mês da entrada (`_MES_ENTRADA`) e no último mês (`_ULTIMO_MES`) e o cadastro. Base sintética: 1.509 matrículas, soma 2.397 = Resumo; conferido no LibreOffice (meta 3.000 → 79,9%). A linha do tempo passou a quebrar o texto (`overflow-wrap:anywhere`) em telas menores.
- **Filtro "Só último contrato (SIM)" (v1.37, pedido do usuário, 12/11/2026):** a subpasta Cadastro pode ter dois arquivos: o que tem "dez" ou "2025" no nome é a foto de dez/25 (`lerBase(..,'cad')`); os outros são o **cadastro atual** (ex.: "Base Cadastro - 11.11.2026.xlsx"), lido por `processCadAtual()` (`lerBase(..,'cadAtual')`, só NUM_LIGACAO e ULTIMO_CONTRATO, todas as abas; `flag` 1 = alguma linha SIM, 2 = alguma NÃO), guardado na chave `cadAtual` do IndexedDB e indexado em `CADA` (`usaCadAtual()`). Sem nenhum arquivo com dez/2025 no nome, todos valem como dez/25 (como antes). `d.ultOk[m]` = 1 se a matrícula está no cadastro atual com SIM (basta uma linha SIM; fora do cadastro = 0). Botão "Todos os contratos | Só último contrato (SIM)" (`#tgUlt`, `st.soUlt`, desligado ao abrir, escondido sem cadastro atual): ligado, `keepMask()` tira a matrícula inteira, em todos os meses, como um filtro de cidade — vale para Resumo, Consolidado, aba Dados, conferências (também fora da base), listas Virar e downloads, nos dois painéis. O rodapé avisa ("FILTRO LIGADO"), os downloads ganham `_so_ultimo_contrato` no nome (`nomeUlt()`) e a base de metas cita o filtro. Aba Dados: regra 22 (filtros) e "Arquivos em uso". Teste: `python tests/gerar_cadastro_atual_teste.py base_teste.xlsx cad_atual.xlsx` (7 SIM, 1 NÃO, 1 NÃO+SIM e 1 fora a cada 10) e `conferir_totais.py --cad cad_teste.xlsx --ult cad_atual.xlsx base_teste.xlsx`: esgoto e água 1.915 economias e 1.207 matrículas (sem filtro 2.397 e 1.509), 2.400 matrículas no Consolidado, fat. das novas no ano R$ 1.133.805.
- **Filtro "Só último contrato ativo" (v1.38, ajuste da v1.37 com o arquivo real):** no cadastro de 11/11/2026 (aba Query1, 182.271 linhas, 23 colunas, entre elas NUM_LIGACAO, CHAVE_LIGACAO, SIT_LIG, SIT_CONTRATO, ULTIMO_CONTRATO) **toda** matrícula tem exatamente uma linha SIM (146.986 matrículas; 27.496 também com uma linha NÃO, do contrato anterior), por isso o filtro da v1.37 (basta uma linha SIM) quase não tirava ninguém. Pedido do usuário: contar só as entradas das matrículas que "permaneceram na base", e "permanecem as que estão no último contrato, com contrato ativo". Agora `processCadAtual()` exige também SIT_CONTRATO e grava o bit 4 em `flag` (linha SIM com SIT_CONTRATO = ATIVO); `simAtual()`/`d.ultOk` usam esse bit (91.512 matrículas no arquivo real). Cadastro atual guardado pela v1.37 (sem `stats.v >= 2`) é descartado com aviso para ↻ Atualizar. Botão "Só último contrato ativo", sufixo `_so_contrato_ativo` nos downloads. `gerar_cadastro_atual_teste.py` agora gera SIT_CONTRATO (6 ATIVO, 1 ENCERRADO, 1 ANULADO, 1 NÃO ENCERRADO + SIM ATIVO, 1 fora a cada 10) e `conferir_totais.py --ult` exige SIM + ATIVO: esgoto e água 1.693 economias e 1.064 matrículas, 2.100 matrículas da base no filtro, fat. das novas no ano R$ 998.851.
- **Filtro "Só AGUA E ESGOTO" e matrículas que deixaram de faturar (v1.39, pedido do usuário, 13/11/2026):** segundo botão "Todos os tipos | Só AGUA E ESGOTO" (`#tgAe`, `st.soAe`, desligado ao abrir), **só no painel Esgoto** (escondido na Água; `aeLigado()` exige `D.servico === 'esgoto'`), para ver o saldo das entradas que continuam com esgoto. `processCadAtual()` lê também TIPO_FATURAMENTO (opcional) e grava o bit 8 em `flag` (linha SIM com AGUA E ESGOTO); `stats.v = 3`, `stats.temTipo`. `d.aeOk`/`aeAtual()`; `keepMask()` aplica os dois filtros juntos; fora da base, `passaAtual()` (listas e conferências). Cadastro atual lido pela v1.38 continua valendo para o filtro de contrato ativo, mas o botão AGUA E ESGOTO só aparece depois de ↻ Atualizar. Downloads: sufixo `_so_agua_e_esgoto` (somado ao `_so_contrato_ativo`). No arquivo real, linhas SIM: AGUA 141.934 (86.695 ativas), AGUA E ESGOTO 5.052 (4.817 ativas). **Linha do tempo em Matrículas:** nova linha "Matrículas que deixaram de faturar" (`o.saiM` por mês: faturava no mês anterior e ficou sem economias, sem contar redução; `o.saiMAno` no total, cada matrícula uma vez). Teste (`gerar_cadastro_atual_teste.py` agora gera TIPO_FATURAMENTO: AGUA em 1 de cada 3 dezenas; `conferir_totais.py --ae cad_atual.xlsx`, junto ou sem `--ult`): sem filtro 2.397/1.509, saídas de matrículas mar–set 41, 25, 29, 51, 53, 64, 70 e 327 no ano; só ativo 1.693/1.064 (231); só AGUA E ESGOTO 1.438/906 (196); os dois 1.140/722 (148).
- **Legenda dos grupos na linha do tempo (v1.40, pedido do usuário, 25/11/2026, modelo 2 escolhido entre três protótipos):** cartões acima da linha do tempo (`#ltLeg`, CSS `.lt-leg`, textos em `LEGENDA`), um por grupo do painel (`GR`), com a cor do grupo na borda esquerda; aparece em Economias e Matrículas e some em Faturamento. Textos: Novas — crescimento da base (economias fora do cadastro de dez/25); Recuperadas — reativação de cadastro existente (cadastradas em dez/25, sem faturamento no mês); Passaram a faturar esgoto (só no Esgoto) — matrículas que faturavam só água em dez/25; Aumentos — incremento de economias em matrículas ativas (só o que supera o maior número de economias já faturado). A nota do cartão ficou curta e deixou de mostrar o "p/ água" errado do painel Água. Números não mudam.
- **Filtros do cadastro atual ligados ao abrir (v1.41, pedido do usuário, 26/11/2026):** com o cadastro atual carregado, `usaCadAtual()` liga "Só último contrato ativo" (`st.soUlt`, nos dois painéis) e "Só AGUA E ESGOTO" (`st.soAe`, só aparece no Esgoto) e marca os botões (`sincTg()`); sem ele, ficam desligados. Reler a pasta volta ao padrão. Base sintética com os dois filtros: Esgoto 1.140 economias e 722 matrículas, Água (só contrato ativo) 1.693 e 1.064.
- **Base de justificativa em Excel (v1.42, pedido do usuário, 26/11/2026, "Excel com abas"):** botão "⬇ Base de justificativa (Excel)" ao lado da base de metas (`exportJustificativa()`, `justificativa_<serviço>_<último mês>.xlsx`, respeita todos os filtros). Aba **Resumo**: por mês, economias por grupo (`o.eC`), total do mês (`o.ent`, o da linha do tempo), "Soma na aba do mês (conferência)" (fórmula `SUM('jan-26'!K:K)`), matrículas (`o.lig`) e linhas; linha Total 2026 com fórmulas; legenda dos grupos. Uma aba por mês (`jan-26`…) e a aba **Total 2026** com as linhas de "Entradas do mês (com motivo)". As linhas vêm de `entradasDoMes(r, k, xl)` + `headEntradas()`, agora usadas também pelo CSV `exportEntradas()` (coluna K = `ECONOMIAS_ENTRADA`, `COL_ECO_ENTRADA`). Base sintética com os dois filtros: Esgoto 1.140 = 160 + 43 + 915 + 22, 722 matrículas, 744 linhas; Água 1.693 = 250 + 1.412 + 31, 1.064 matrículas; conferido no LibreOffice (soma de cada aba = painel) e o CSV de entradas continua igual.
- **Premissas em linguagem simples na aba Dados (v1.43, pedido do usuário, 27/11/2026, no modelo da aba Dados do painel de duplicidades da arrecadação, repositório arrecada-o):** `htmlPremissas()` abre a aba Dados com "Premissas: como o resultado é feito", 26 itens numerados por tema (o que é analisado, o que conta como economia nova, grupos, matrículas, filtros, faturamento, como conferir, cuidados e limites), com exemplos (`.ex`) e os números atuais do painel aberto (`fluxos(keepMask())`, filtros ligados, contagens dos cadastros e dos filtros). Esgoto e Água mudam o texto (`T('esgoto')`; "Passaram a faturar esgoto" e "Só AGUA E ESGOTO" só no Esgoto). O que já existia virou "Regras do painel (detalhe técnico)". **Toda mudança de regra atualiza também as premissas.**
- **Base única para Esgoto e Água (v1.44, pedido do usuário, 30/11/2026):** os arquivos de esgoto e de água eram o mesmo arquivo em duas subpastas. Agora a pasta conectada tem a subpasta **Base** (renomeada de Esgoto; o nome não importa para a leitura, só Água, Cadastro e Faturamento são reconhecidas) com um arquivo só (sugestão de nome: "Base Economias - <data>.xlsx", sem "virar" no nome) e as listas Virar. Sem subpasta Água, `aguaDaBase(d)` monta o painel Água a partir da mesma leitura (cópia rasa: mesmos arrays; `listas: []`, `meta.daBase`), na leitura da pasta, no "Carregar arquivo" e ao abrir a página (a chave `agua` do IndexedDB é apagada e a água não é guardada à parte). No worker, `build()` faz também a escolha da linha pelo outro serviço (`d.outro`: `grp`, `tipo`, `multi`), para o COD_GRUPO, o tipo e o antes/depois da v1.29 da água saírem iguais aos de uma leitura própria. Com arquivos numa subpasta Água, ela continua valendo como base própria. Teste (`base_multi.xlsx` + lista Virar): pasta só com Base × Base + Água com o mesmo arquivo — Resumo, aba Dados, Consolidado CSV, Entradas CSV e base de justificativa idênticos nos dois painéis, com e sem filtros; Água com contrato ativo 729 economias e 428 matrículas (= `conferir_totais.py --agua`). Aba Dados: "Arquivos em uso" mostra "Base do estudo (esgoto e água)" e a regra 1 descreve a pasta Base.
- **Referência:** pode vir como data real do Excel (número de série) ou como texto `dd/mm/aaaa`. É normalizada para `AAAA-MM`.
- **Abas ignoradas:** abas sem `NUM_LIGACAO` são ignoradas e listadas no rodapé.
- **Listas de comparação (v1.15):** arquivo com "virar" no nome (ex.: "Julho - Virar para Água e Esgoto.xlsx") é uma lista de matrículas que deveriam passar a faturar esgoto no mês do nome. O worker guarda só as matrículas (com nome, cidade, sub-categoria e economias da própria lista) em `d.listas`, agrupadas por mês, e **nunca soma essas linhas à base**. O mês vem do nome do arquivo (janeiro a dezembro, sem acento) e, desde a v1.16, é procurado entre as referências de 2026 da base pelo mês, sem depender do ano. Na v1.15 o ano vinha do nome ou da Referência da lista: sem Referência ou com outro ano, o mês previsto não era achado e todas as matrículas que começaram a faturar caíam em "antes" (o usuário viu 706 de 770 em julho). Na v1.17 a página também tira o mês do nome do arquivo (`mesDoNome()` em `montaListas()`), porque uma base guardada no IndexedDB por versão anterior não tem o campo `mes` das listas (o usuário abriu o painel com a base lida pela v1.15 e viu o aviso de mês não identificado). Sem mês no nome, vale a Referência da lista; se nem assim o mês estiver na base, o cartão mostra um aviso e essas matrículas ficam na situação 6 ("mês previsto não identificado"), nunca em "antes". Também não filtram `ULTIMO_CONTRATO` (v1.18) e não exigem a coluna Referência.
- **Estrutura da pasta (v1.22):** a pasta conectada (hoje "Nova pasta", dentro de "Painel Análise Esgoto" no OneDrive) tem as subpastas **Esgoto** (base de esgoto e listas Virar) e **Água** (base de água). Arquivo dentro de uma subpasta chamada "Água" (sem acento ou maiúscula também vale) **não entra na base de esgoto**: o caminho vem de `f.caminho` (montado em `coletaXlsx`) ou de `webkitRelativePath`. A lista desses arquivos fica em `st.aguaArquivos` e é guardada em `D.meta.agua`.
- **Volume esperado:** cerca de 3 milhões de linhas no total. No teste, 600 mil linhas foram lidas em cerca de 7 segundos.

## Arquitetura (index.html)

### Leitura (worker inline, `<script type="text/plain" id="worker-src">`)

- **Leitor de .xlsx próprio:** não usa SheetJS. O worker lê o diretório central do zip (com suporte a zip64), descompacta cada parte com `DecompressionStream('deflate-raw')` e processa o XML em fluxo, linha a linha (`</row>`). Isso evita carregar a planilha inteira na memória.
- **Textos compartilhados:** os `sharedStrings` são lidos primeiro. As abas são localizadas via `workbook.xml` e os `.rels`.
- **Acumulação:** a classe `Store` acumula as linhas em typed arrays que crescem conforme a leitura. O método `build()` gera matrizes planas com o índice `m * nR + r` (m = matrícula, r = referência ordenada):
  - `present`, `grp`, `tipo` (índice no dicionário), `fa`, `fe`, `qa`, `qe`, `et`.
  - Por matrícula: `mats`, `nomes`, `cid`, `sub`, `sl`, `sc` (índices de dicionário), com os dados cadastrais da referência mais recente.
- **Resultado:** volta para a página com `postMessage`, transferindo os buffers.

### Armazenamento no navegador

O banco IndexedDB `painel-esgoto-2026`, store `dados`, guarda duas chaves:

- **`atual`:** a base processada, que abre direto na próxima visita.
- **`pasta`:** o handle da File System Access API.

O botão "📁 Conectar pasta" usa `showDirectoryPicker`, que só existe no Chrome e no Edge. Depois disso, "↻ Atualizar" relê a pasta, inclusive as subpastas, e ignora os arquivos `~$`. Em outros navegadores, o painel usa `<input webkitdirectory>`, que não lembra a pasta. "Apagar dados do navegador" remove as duas chaves.

### Derivados calculados ao carregar (`derive()`)

| Derivado | O que é |
|---|---|
| `hasE[j]` | Faturando esgoto no mês: 1 quando `Qtd_eco_fat_esgoto > 0` (desde a v1.12). O `TIPO_FATURAMENTO` da exportação é o tipo **atual** da matrícula, não o de cada referência, por isso não entra em nenhuma conta. Ausente na referência = não faturando. |
| `div[j]` | Divergência, só em mês faturando esgoto: `1` = `Qtd_eco_fat_esgoto ≠ Eco_total`; `2` = economias de esgoto sem valor em `Faturamento_bruto_direta_esgoto`. |
| `entra[m]` | Referência em que a matrícula passa a faturar esgoto **pela primeira vez** em 2026, só para quem não faturava em dez/25; `-1` se não houver. |
| `nova[m]` | 1 para matrícula nova: aparece na base pela primeira vez em 2026 já faturando esgoto (`entra[m]` igual à primeira referência em que a matrícula aparece). |
| `ligMes[m]` | Mês em que a matrícula passa a contar como ligação que passou a faturar esgoto: o primeiro mês em que soma economias novas (troca ou aumento); `-1` se não somar. Usado no Resumo e nos filtros do Consolidado. |
| `ecoNov[m]` | Economias novas da matrícula em 2026 (troca + aumentos). |
| `pri[m]` | Primeiro mês em que a matrícula aparece faturando esgoto na base (dez/25 incluído); `-1` se nunca. Coluna `PRIMEIRO_MES_FATURANDO_ESGOTO` nos analíticos e no CSV do Consolidado. |
| `cmp` | Comparativo com as listas (`montaListas()`): por lista, o mês previsto `rL` e a situação de cada matrícula pelo `pri[m]`: 0 começou no mês previsto, 1 antes, 2 depois, 3 já faturava em dez/25, 4 ainda não faturou, 5 não está na base, 6 começou a faturar mas o mês previsto não foi identificado; `sitMat` guarda a situação por matrícula da base. |
| `anyOut[m]` | 1 se deixou de faturar esgoto em algum mês. |
| `yStat[m]` | Situação no ano (coluna "Esgoto em 2026"): 0 sem esgoto faturado, 1 já faturava, 2 nova faturando em 2026, 3 deixou de faturar, 4 já faturava e passou a faturar mais economias em 2026. 2 e 4 são exatamente as ligações com `ligMes > 0`. |

## Regras de negócio (definidas com o usuário)

Calculadas em `fluxos(k)`, onde `k` é a máscara dos filtros. A comparação é sempre com o mês anterior.

- **Faturando esgoto (regra da v1.12, definida pelo usuário):** a matrícula fatura esgoto num mês quando a `Qtd_eco_fat_esgoto` é maior que 0, qualquer que seja o tipo. O `TIPO_FATURAMENTO` da base é o atual: a matrícula pode estar como AGUA hoje e ter faturado esgoto antes. Veio da conferência de jul/26 em Miracema (planilha do usuário com 744 matrículas e 774 economias, painel com +732), em que 4 matrículas com tipo AGUA faturavam esgoto e matrículas AGUA E ESGOTO com 0 economias em dez/25 eram tratadas como já faturando.
- **Troca (entrada):** a matrícula não faturava esgoto no mês anterior (ou não existia) e passou a faturar. Conta a `Qtd_eco_fat_esgoto` do mês, **só na primeira vez** em 2026 (`r === entra[m]`). Matrícula nova que já aparece faturando esgoto entra aqui.
- **Aumento:** a matrícula faturava esgoto no mês anterior e no atual, e a `Qtd_eco_fat_esgoto` subiu. Conta a diferença; por exemplo, de 10 para 12 soma 2. **Soma ao total** de economias novas.
- **Contagem de economias (decidido na v1.3):** vale a `Qtd_eco_fat_esgoto`, a quantidade de economias que fatura esgoto de fato. Na v1.2 foi testado contar o `Eco_total` em toda ligação com AGUA E ESGOTO; o usuário achou o número muito abaixo e descartou.
- **Economias novas no mês:** troca + aumento. O total do ano é a soma dos meses, sem desconto de saídas.
- **Origem (como o Resumo mostra as economias novas):** o usuário não quer ver a separação "X por troca e Y por aumento". As economias novas aparecem divididas pela origem da ligação: **ligações que já estavam na base** (passaram de AGUA para AGUA E ESGOTO) e **matrículas novas já com AGUA E ESGOTO** (`nova[m]`). O aumento continua somando, no grupo da ligação. Matrícula que não aparece em dez/25 e surge em 2026 já com esgoto conta como nova.
- **Ligações que passaram a faturar esgoto (regra da v1.6):** são as mesmas matrículas que somam economias novas, por troca ou por aumento. Cada uma conta uma vez no ano, no primeiro mês em que soma economias, no grupo da sua origem. Ligação que já tinha esgoto em dez/25 e aumentou economias conta (caso da decisão judicial de jul/26). Troca com `Qtd_eco_fat_esgoto` 0 não soma economias e por isso também não conta ligação naquele mês. Antes da v1.6 só contava a troca de tipo, e o usuário viu +1.419 economias com só +311 ligações.
- **Saídas (só para conhecimento):** a matrícula deixou de faturar esgoto (economias de esgoto foram a 0); conta as economias do mês anterior. A redução de economias em quem continua com esgoto também entra como saída informativa.
- **Reentrada (só para conhecimento, não soma):** a ligação voltou a ter esgoto depois de sair. Isso vale para quem já tinha entrado em 2026 e também para quem já pagava em dez/25.
- **Faturamento de esgoto das economias novas:** é calculado por coorte, em cada mês em que a ligação continua faturando esgoto.
  - Ligação que entrou por troca: conta o `Faturamento_bruto_direta_esgoto` inteiro, de `entra[m]` em diante.
  - Ligação que já pagava em dez/25 e aumentou economias: conta só a parte proporcional, `fe * (qe_atual − qe_dez) / qe_atual`, quando `qe_atual > qe_dez`.
- **Faturando esgoto na base:** "matrículas faturando esgoto na base" e "economias faturando esgoto na base" (dez/25 na linha do tempo) e "Economias com esgoto faturadas" no gráfico de faturamento usam a mesma regra (`o.ligTot`, `o.ecoTot`). Na v1.11 exigiam também o tipo AGUA E ESGOTO; na v1.12 o tipo saiu.
- **Faturamento existente:** faturamento de esgoto total do mês menos o faturamento das economias novas.
- **Divergências:** aparecem numa linha discreta no Consolidado (desde a v1.7; no Resumo o usuário achou grande demais), contadas por ligação no último mês, com o link "Ver só as divergentes" que aplica o filtro.

## Painel Água (v1.23)

- **Regras (confirmadas pelo usuário):** as mesmas do esgoto, com `Qtd_eco_fat_agua` no lugar de `Qtd_eco_fat_esgoto` e `Faturamento_bruto_direta_agua` no lugar de `Faturamento_bruto_direta_esgoto`. Faturando água = `Qtd_eco_fat_agua > 0`, sem olhar o `TIPO_FATURAMENTO` (decidido com o usuário depois da v1.23: mesmo padrão de contagem por economias faturadas do esgoto, sem restringir ao tipo AGUA); entradas e aumentos mês a mês com total no fim; nova entrada = quem não faturava água em dez/25 (matrículas novas ou que estavam cortadas em dez/25). Mesmas colunas e meses da base de esgoto.
- **Regra do teto (v1.24, só no painel Água, `SVS.agua.regra = 'teto'`):** definida pelo usuário, que achou alto o "já existiam na base" da água (muitos cortes e religações). Cada matrícula tem um teto de economias: o faturado em dez/25 para quem já faturava, 0 para quem não faturava ou não estava na base. Em cada mês, só soma o que passar do teto, e o teto sobe (3 → 5 soma 2; volta a 3 e a 5, não soma; vai a 6, soma 1). Cortada e religada com as mesmas economias não soma. **Três grupos:** 1 novas na base (não estavam na base em dez/25; `D.nova` na água = ausente em dez/25 e faturou em 2026), 2 recuperadas da base de dez/25 (estavam em dez/25 sem faturar; contam uma vez) e 3 aumentos (o que passa do teto depois, inclusive em novas e recuperadas). O esgoto segue a regra 'mes' (entrada só na primeira vez, aumento mês a mês), a pedido do usuário; perguntar se quer o teto também no esgoto.
- **Resultado por matrícula e mês (v1.24):** `derive()` grava `D.ent` (economias novas contadas), `D.cat` (grupo: 1, 2, 3) e `D.mv` (movimento: 1 passou a faturar, 2 passou a faturar mais economias — somam —, 3 voltou a faturar, 4 deixou de faturar, 5 menos economias, 6 voltou a economias que já tinha). `fluxos()`, o Resumo (`GR`: grupos e cores do painel) e o analítico de movimentos só leem esses arrays; o analítico ganhou a coluna `GRUPO`. Na base de casos do teste (`casos_agua.py`, cinco matrículas): 12 economias = 4 novas na base + 2 recuperadas + 6 aumentos, em 4 matrículas.
- **Duas bases (`DS.esgoto`, `DS.agua`):** cada uma lida num worker próprio (`lerBase(files, servico)`), a de água com os arquivos da subpasta Água. `D` aponta para a do painel escolhido (`ativa()`). `prepara(d, servico)` define `d.Q`/`d.F` (economias e faturamento do serviço: `qe`/`fe` no esgoto, `qa`/`fa` na água) e `d.qk`; todo o cálculo (`derive`, `fluxos`, Consolidado, analíticos, comparativo) usa `D.Q`/`D.F`, nunca `D.qe`/`D.fe` direto. No worker, `build(servico)` desempata linhas repetidas pelas economias do serviço. Listas Virar só no esgoto.
- **Armazenamento:** a base de água fica na chave `agua` do IndexedDB. Ela é relida (ou apagada, se a subpasta Água estiver vazia) só quando a leitura vem de uma pasta; "Carregar arquivo" mexe só na base de esgoto.
- **Textos:** escritos para esgoto. No painel Água, `T()` troca "esgoto/Esgoto/ESGOTO" por "água/Água/AGUA" (palavra inteira) e `traduzTela()` aplica isso aos textos e aos atributos `title`/`aria-label` de `#view-resumo` e `#view-cons`, guardando o original (volta ao trocar de painel). O corpo da tabela do Consolidado não passa por ela, para não mexer em dados como "AGUA E ESGOTO"; ali a situação e as dicas usam `T()` direto. Nomes de colunas calculadas nos downloads usam `HC()`, que troca ESGOTO por AGUA também dentro do nome (`PRIMEIRO_MES_FATURANDO_AGUA`); colunas da base (`Faturamento_bruto_direta_esgoto`…) não mudam. Arquivos: `analitico_agua_…`, `consolidado_agua.csv`. Ao escrever texto novo, evite construções que ficam erradas com "água" (ex.: "do esgoto").
- **Sem base de água:** o painel Água mostra `#view-agua` com os arquivos achados na subpasta (ou a orientação de onde colocar).
- **Teste:** a base de água de teste é a base de esgoto com as colunas de água e esgoto trocadas; o painel Água tem de dar os mesmos números do esgoto da base original (2.430 economias, 1.516 matrículas, set/26 2.164 economias, R$ 271.628 e R$ 247.441). `python tests/conferir_totais.py --agua base_agua.xlsx` confere a água.

## Aba "Arquivos do faturamento" (v1.25)

- **Retirada na v1.35 (pedido do usuário, 11/11/2026):** "serão considerados apenas os números do BI" (a base do estudo). Saíram o seletor "Base do estudo | Arquivos do faturamento", `DS.fat_*`, `preparaFat()`, `FatStore`/`processFat()` no worker, o cartão de comparação e `tests/conferir_faturamento.py`. A subpasta **Faturamento**, se existir, é **ignorada** na leitura (`pastaFat`), e a chave `fat` antiga do IndexedDB é apagada ao abrir (`idbDelFat()`). `streamCsv()` ficou, porque o cadastro aceita .csv. O texto abaixo é só histórico.

- **Pedido do usuário:** uma aba nova, com os painéis Esgoto e Água, que faz as mesmas contas sobre os arquivos do painel de faturamento (repositório analise-faturamento-agua-esgoto, mesma conta do GitHub) e compara com a base do estudo. Escolhas: "mesmo painel + comparação" e "as mesmas regras de hoje" (água 'teto', esgoto 'mes').
- **Pasta:** subpasta **Faturamento** dentro da pasta conectada, ao lado de Esgoto e Água, com os mesmos arquivos do painel de faturamento: a fatura e um consumo por mês, com o mês no nome (ex.: "Consumo 12-2025.csv"). Aceita .csv (`;`, UTF-8 ou Latin-1) e .xlsx. Cronograma, RF e "avulso" são ignorados (pelas colunas ou pelo nome). A mesma cópia (nome + tamanho) em duas pastas conta uma vez.
- **Leitura (worker, `processFat()`, `FatStore`):** fatura = colunas Rubrica, Valor Parcela e Data de Vencimento; vale só VALOR DE AGUA e VALOR DE ESGOTO, no mês da Referencia de Leitura; faturamento = soma do Valor Parcela. Consumo = Leitura Atual, Consumo Medido e Consumo Faturado; mês do nome do arquivo (MM-AAAA ou mes-AA), da pasta ou de Mes/Ano Lancamento. Economias da ligação no mês = Residencial + Comercial + Industrial + Publica, quando o Consumo Faturado > 0 e a fatura tem a rubrica do serviço (`qa`/`qe`), **uma vez por ligação**. O painel de faturamento soma por linha de fatura: isso fica em `qaL`/`qeL`, só para a comparação. Cadastro da fatura mais recente (Nome da Localidade = cidade, Categoria = sub-categoria). `ULTIMO_CONTRATO` = SIM e tipo vazio.
- **Tela:** toggle "Base do estudo | Arquivos do faturamento" (`st.fonte`), antes de Esgoto | Água (`st.painel` continua sendo o serviço). `DS.fat_esgoto` e `DS.fat_agua` (`preparaFat()`) vêm da mesma leitura, guardada na chave `fat` do IndexedDB (relida ou apagada só em leitura de pasta). `chave()` escolhe a base; downloads com `ARQ()` (`consolidado_faturamento_agua.csv`…). Rodapé próprio (nomes de rubrica em `data-literal`, que `traduzTela()` não traduz).
- **Cartão "Comparação com a base do estudo"** (`renderCmpFat()`, só nessa aba): por mês, economias faturando, faturamento, economias novas faturando e matrículas faturando, estudo × faturamento, com a diferença, e a linha cinza das economias somadas por linha de fatura (a conta do painel de faturamento). Filtro de cidade vale pelo nome nas duas bases; o de sub-categoria não entra.
- **Teste:** a pasta sintética do painel de faturamento (`dados_sinteticos.gera_pasta(..., n_ligacoes=600, n_grupos=6, semente=11, mes_atual=(9,2026), formato_fatura='csv', n_meses=10, com_dre=True)`) dá dez/25 500 matrículas e 799 economias, R$ água 84.219 e esgoto 67.375; água (teto) +73 economias (28 novas na base + 45 recuperadas) e +41 matrículas; esgoto +73 e +41. `python tests/conferir_faturamento.py <pasta Faturamento>` mostra os totais por mês (por ligação e por linha) e `--base saida.xlsx` gera a base no formato do estudo para o `conferir_totais.py`.

## Cadastro de dez/25, grupos de entrada e aba Dados (v1.26)

- **Mudança da v1.31 (pedido do usuário, 03/11/2026): a situação da ligação saiu das contas.** O usuário achou a contagem pouco clara e a SIT_LIG do cadastro com muitas informações desencontradas. Agora o cadastro serve **só para saber se a matrícula já estava na base**: quem estava no cadastro e não faturou em dez/25 é **Recuperada** (grupo 2, `G_RECUP`, qualquer situação); quem não estava é **Nova na base** (grupo 1). Exceção pedida: **PROVISÓRIA continua nova**. O **limite** continua (até as economias do cadastro é recuperada, o resto é aumento). O TIPO_FATURAMENTO do cadastro continua separando quem faturava só água (**Passaram a faturar esgoto**, código 5). Quem faturou em dez/25 vem da **própria base de cada aba** (estudo ou arquivos do faturamento). Grupos na tela: Novas na base, Recuperadas, Passaram a faturar esgoto (só esgoto), Aumentos; os códigos 3 e 4 (cortadas, ativas sem faturar) não existem mais. Downloads: MOTIVO "Recuperada" (sem a situação), e `SIT_LIG_CADASTRO_DEZ25` fica só para consulta. Conferências: fora do cadastro faturando em dez/25; economias do cadastro ≠ faturadas em dez/25; no cadastro sem faturar em dez/25 (qualquer situação menos provisória; no esgoto só tipo AGUA E ESGOTO). O diagnóstico da aba Dados vale para todas as recuperadas (`diagnostico_recuperadas_<serviço>.csv`). Regras da aba Dados renumeradas (grupos 8 a 13, teto 14, conferências 20). Na base sintética: esgoto 2.430 = 295 novas + 100 recuperadas + 1.952 passaram a faturar esgoto + 83 aumentos (1.516 matrículas: 175, 67, 1.267, 7); água 2.430 = 340 + 2.007 + 83 (203, 1.306, 7). Conferências esgoto 0, 16, 153; água 0, 16, 2.507. O texto abaixo (v1.26–v1.30) descreve as regras antigas por situação, mantidas só como histórico.

- **Cadastro:** subpasta **Cadastro** da pasta conectada (arquivo real "Base_Cadastro_Dezembro-2025.xlsx", aba Query1, 142.337 matrículas, uma por linha). Colunas: `NUM_LIGACAO, NOM_CLIENTE, CIDADE, SIT_CONTRATO, SIT_LIG, SUB_CATEGORIA, QTD_ECO_COM, QTD_ECO_IND, QTD_ECO_PUB, QTD_ECO_RES, QTD_ECO_OUT, TOTAL_ECO, TIPO_FATURAMENTO`. É foto de dez/25 (SIT_LIG e TIPO_FATURAMENTO de dezembro, confirmado pelo usuário). Lido no worker por `processCad()` (`lerBase(files, 'cad')`), guardado na chave `cad` do IndexedDB e indexado em `CAD` (`usaCad()`, que prepara de novo todas as bases). `prepara()` grava `d.cadI[m]` (índice no cadastro ou -1). Situações reais: ATIVA, INATIVA, DESATIVADA, CORTADA, CORTE PEDIDO, PROVISÓRIA.
- **Grupos (`D.cls[m]` e `D.cat[j]`; constantes `G_*`, nomes em `GRUPOS`/`GR_NOME`/`CLS_NOME`):** quem faturou em dez/25 já está na base (0), qualquer que seja a situação, inclusive fora do cadastro. Quem não faturou: **1 novas na base** (fora do cadastro ou PROVISÓRIA), **2 recuperadas – inativas/desativadas** (INATIVA, DESATIVADA), **3 recuperadas – cortadas** (CORTADA, CORTE PEDIDO), **4 recuperadas – ativas sem faturar** (ATIVA e situações não previstas, listadas na aba Dados), **5 passaram a faturar esgoto** (só esgoto; vale antes de 2–4: faturava água em dez/25 ou estava no cadastro com tipo AGUA, menos PROVISÓRIA), **6 aumentos**, **7 recuperadas da base de dez/25** (só sem cadastro). Situação pela SIT_LIG, não pela SIT_CONTRATO. Economias do cadastro = COM + IND + PUB + RES (sem OUT).
- **Contagem (regra do teto nos dois serviços desde a v1.26; o esgoto deixou a regra 'mes'):** teto = economias faturadas em dez/25 (0 se não faturava); só soma o que passar do teto. Na primeira vez, conta no grupo até o limite (`lim`: economias do cadastro nos grupos 2–5; no grupo 5 fora do cadastro, as economias de água de dez/25; sem limite no 1 e no 7) e o resto é aumento (`D.eA[j]`). Aumentos partem do faturado em dez/25, não do cadastro. `fluxos()` soma `ent − eA` no grupo de `cat` e `eA` em aumentos (`o.eC[1..7]`, `o.ligC`). A matrícula conta uma vez, no grupo da primeira entrada (`ligCat`).
- **Conferências** (cartão "Conferência com o cadastro de dez/25", `conferencias()`/`renderCad()`/`exportConf()`): (a) fora do cadastro faturando em dez/25; (b) inativas/desativadas faturando em dez/25; (c) economias do cadastro ≠ faturadas em dez/25; (d) SIT_LIG ATIVA sem faturar em dez/25 (no esgoto, só tipo AGUA E ESGOTO no cadastro), inclusive fora da base. Listas `conferencia_cadastro_N_<serviço>.csv`.
- **Downloads:** `ORIGEM` agora é o grupo da matrícula (`CLS_NOME`), seguido de `SIT_LIG_CADASTRO_DEZ25, TIPO_FATURAMENTO_CADASTRO_DEZ25, ECO_CADASTRO_DEZ25` (`CAD_HEAD`, `cadCols()`) nos analíticos e no CSV do Consolidado. O analítico de movimentos ganhou `ECONOMIAS_NO_GRUPO` (vai para o GRUPO da linha) e `ECONOMIAS_AUMENTO` (soma = aumentos do Resumo).
- **Entradas do mês com motivo (v1.27, pedido do usuário):** terceira opção do seletor "Analítico" ("Entradas do mês (com motivo)", `exportEntradas()`, arquivo `entradas_<serviço>_<mês>.csv`), com o mesmo seletor de mês. Uma linha por matrícula, mês e motivo; a soma de `ECONOMIAS_ENTRADA` no mês é o total do Resumo (jan/26 do print do usuário: 688) e `CONTA_COMO_MATRICULA = SIM` dá as matrículas. `MOTIVO` (`motivo()`) detalha pela SIT_LIG do cadastro: Nova na base (fora do cadastro / Provisória), Recuperada (Inativa), Recuperada (Desativada), Recuperada (Cortada), Recuperada (Corte pedido), Recuperada (Ativa sem faturar), Passou a faturar esgoto, Aumento de economias (sem cadastro: Recuperada (base de dez/25)). Quem passa do limite do grupo gera duas linhas (grupo + aumento). Colunas: dados da matrícula, motivo, grupo, movimento, economias de dez/25, teto antes do mês, mês anterior e do mês, as 8 colunas da base no mês (`_MES`) e todas as colunas do cadastro (economias por categoria em `CAD.catE`, 6 por matrícula; cadastro guardado por versão anterior não as tem até ser relido). Na base sintética com `cad_teste.xlsx`: esgoto jan/26 258 economias e 164 matrículas; ano 2.430 e 1.516 (204 fora do cadastro + 91 provisória, 15 inativa + 26 desativada, 34 cortada, 25 ativa, 1.952 passou a faturar esgoto, 83 aumento).
# Painel de entradas de economias de esgoto 2026

Contexto para continuar o desenvolvimento no Claude Code. Este arquivo resume tudo o que foi decidido até agora.

## Regras de trabalho

- **Pergunte antes de executar.** Quando houver dúvida sobre regra de negócio, layout ou formato, faça as perguntas necessárias antes de mudar o código. O dono do painel prefere responder perguntas a receber algo diferente do que pediu.
- **Valide os números.** Confira toda mudança de cálculo com `tests/conferir_totais.py`, que recalcula os números em Python de forma independente.
- **Mantenha um arquivo só.** O painel é um único `index.html`, sem build e sem dependências além das Google Fonts.
- **Escreva em português do Brasil.** Os textos da interface e os comentários do código ficam em português.
- **Mantenha a aba Dados em dia (pedido do usuário, 30/10/2026).** Quando as regras com o cadastro estiverem implementadas, o painel ganha uma aba **Dados** com todas as regras enumeradas, explicando em detalhe como cada cálculo é feito e o que é considerado. Toda mudança de regra ou ajuste de cálculo atualiza também a aba Dados, na mesma versão.
- **Aumente a versão a cada atualização.** A constante `VERSAO_SITE` no `index.html` aparece no cabeçalho (`<span id="versao">`). Suba a versão em toda mudança publicada, para identificar a versão em uso e poder voltar à anterior pelo histórico do Git.

## Objetivo

Desde a v1.23 o painel tem dois painéis com as mesmas regras: **Esgoto** e **Água** (economias a mais de água: novas entradas e aumentos de economias, mês a mês, contra dez/25). O texto abaixo fala de esgoto; para água vale o mesmo trocando as colunas (ver "Painel Água").

Medir quantas **economias** passaram a faturar esgoto em 2026, mês a mês, comparando com dezembro de 2025, e quanto isso representa no faturamento de esgoto. O foco são as economias, não as matrículas. As saídas aparecem só para conhecimento e **nunca são descontadas** do total.

## Origem

A base vinha do sistema em .xlsx. Como tinha mais linhas do que o Excel suporta, foi exportada em partes: 3 abas, de dezembro de 2025 a fevereiro de 2026, de março a maio de 2026 e de junho a setembro de 2026. As referências vão até setembro de 2026.

- **Primeira tentativa:** consolidar no próprio Excel, com PROCX, EMPILHARV e SOMASES. Travou por causa do volume.
- **Restrições:** o usuário não quer Power Query, e o sistema só exporta .xlsx (CSV não é opção).

O painel nasceu para substituir essa consolidação. Ele é publicado no GitHub Pages, num repositório novo em outra conta do GitHub.

## Estrutura do repositório

```
index.html                  painel completo (HTML + CSS + JS + worker inline)
README.md                   instruções de uso
.gitignore                  bloqueia *.xlsx, *.xls, *.csv e ~$* (dados nunca vão para o repositório)
CLAUDE.md                   este arquivo
tests/gerar_base_teste.py   gera base sintética no formato da exportação
tests/conferir_totais.py    recalcula os números do Resumo em Python para conferência (e o comparativo com listas Virar)
tests/gerar_lista_teste.py  gera uma lista "Virar para Água e Esgoto" a partir da base sintética
tests/gerar_base_contratos_teste.py  acrescenta à base sintética trocas de titularidade em que só o contrato antigo faturou
tests/gerar_cadastro_teste.py  gera um cadastro de dez/25 sintético a partir da base sintética
```

Publicação: GitHub Pages, branch `main`, pasta raiz. Para atualizar, basta substituir o `index.html`.

## Dados de entrada

Cada aba precisa ter, com o cabeçalho na linha em que aparece `NUM_LIGACAO` (a leitura procura nas primeiras 30 linhas), as colunas abaixo. A comparação dos nomes ignora acentos e maiúsculas.

`NUM_LIGACAO, NOM_CLIENTE, CIDADE, SUB_CATEGORIA, SIT_LIG, SIT_CONTRATO, Referência, ULTIMO_CONTRATO, COD_GRUPO, TIPO_FATURAMENTO, Faturamento_bruto_direta_agua, Faturamento_bruto_direta_esgoto, Qtd_eco_fat_agua, Qtd_eco_fat_esgoto, Eco_total`

- **Mais de um contrato no mesmo mês (v1.29, pedido do usuário):** com troca de titularidade, o contrato encerrado (NÃO) pode ter faturado e o novo (SIM) vir zerado no mesmo mês. Até a v1.28 valia só a linha do SIM, e a matrícula aparecia sem faturar (em dez/25 virava "recuperada – ativa sem faturar"). Agora, em `Store.build()`: fatura no mês se qualquer contrato faturou; `qa`, `qe` e `et` = o maior valor entre os contratos; `fa` e `fe` = soma; grupo e tipo da linha do SIM (`sel`); `D.ult` = 1 SIM, 0 NÃO, 2 "SIM + NÃO". Vale para todos os meses e para esgoto e água. Os meses com mais de um contrato saem em `d.multi` (`j`, valores da regra antiga `qa/qe/fa/fe`, `n` contratos). A aba Dados mostra o antes e depois (`antesDepois()`, que prepara uma cópia com os valores antigos; `htmlAntesDepois()`, `exportAntesDepois()` → `antes_depois_contratos_<serviço>.csv`). Base guardada por versão anterior não tem `multi`: o painel pede ↻ Atualizar. Teste: `python tests/gerar_base_contratos_teste.py base_teste.xlsx base_multi.xlsx` (40 casos em dez/25, 20 em mar/26) e `conferir_totais.py --cad cad_teste.xlsx base_multi.xlsx`: agora dez/25 194 matrículas e 307 economias, 2.368 economias novas e 1.476 matrículas; com a regra antiga (versão anterior do `conferir_totais.py`) 155, 246, 2.429 e 1.515 — os mesmos números da coluna "Antes" da aba Dados.
- **Linhas consideradas (v1.18):** *(substituída pela regra de mais de um contrato da v1.29 acima: não vale mais só a linha do último contrato)* entram **todos os contratos** da matrícula, sem filtro de `ULTIMO_CONTRATO`. Com troca de titularidade, os meses anteriores vêm só com o contrato antigo (NÃO) e precisam contar; até a v1.17 o filtro SIM apagava esses meses, e a matrícula parecia nova na base no mês do contrato novo. **Cada matrícula conta uma vez por mês:** com mais de uma linha da mesma matrícula na mesma referência, vale a do último contrato (SIM); entre contratos iguais, a de mais `Qtd_eco_fat_esgoto`; no empate, a última lida (`build()`). O cadastro (nome, cidade…) é o da referência mais recente, preferindo o último contrato. O rodapé mostra as linhas de contratos anteriores e as repetidas descartadas. A coluna "Último contrato" do Consolidado mostra SIM/NÃO do contrato usado no mês (`D.ult`).
- **Referência:** pode vir como data real do Excel (número de série) ou como texto `dd/mm/aaaa`. É normalizada para `AAAA-MM`.
- **Abas ignoradas:** abas sem `NUM_LIGACAO` são ignoradas e listadas no rodapé.
- **Listas de comparação (v1.15):** arquivo com "virar" no nome (ex.: "Julho - Virar para Água e Esgoto.xlsx") é uma lista de matrículas que deveriam passar a faturar esgoto no mês do nome. O worker guarda só as matrículas (com nome, cidade, sub-categoria e economias da própria lista) em `d.listas`, agrupadas por mês, e **nunca soma essas linhas à base**. O mês vem do nome do arquivo (janeiro a dezembro, sem acento) e, desde a v1.16, é procurado entre as referências de 2026 da base pelo mês, sem depender do ano. Na v1.15 o ano vinha do nome ou da Referência da lista: sem Referência ou com outro ano, o mês previsto não era achado e todas as matrículas que começaram a faturar caíam em "antes" (o usuário viu 706 de 770 em julho). Na v1.17 a página também tira o mês do nome do arquivo (`mesDoNome()` em `montaListas()`), porque uma base guardada no IndexedDB por versão anterior não tem o campo `mes` das listas (o usuário abriu o painel com a base lida pela v1.15 e viu o aviso de mês não identificado). Sem mês no nome, vale a Referência da lista; se nem assim o mês estiver na base, o cartão mostra um aviso e essas matrículas ficam na situação 6 ("mês previsto não identificado"), nunca em "antes". Também não filtram `ULTIMO_CONTRATO` (v1.18) e não exigem a coluna Referência.
- **Estrutura da pasta (v1.22):** a pasta conectada (hoje "Nova pasta", dentro de "Painel Análise Esgoto" no OneDrive) tem as subpastas **Esgoto** (base de esgoto e listas Virar) e **Água** (base de água). Arquivo dentro de uma subpasta chamada "Água" (sem acento ou maiúscula também vale) **não entra na base de esgoto**: o caminho vem de `f.caminho` (montado em `coletaXlsx`) ou de `webkitRelativePath`. A lista desses arquivos fica em `st.aguaArquivos` e é guardada em `D.meta.agua`.
- **Volume esperado:** cerca de 3 milhões de linhas no total. No teste, 600 mil linhas foram lidas em cerca de 7 segundos.

## Arquitetura (index.html)

### Leitura (worker inline, `<script type="text/plain" id="worker-src">`)

- **Leitor de .xlsx próprio:** não usa SheetJS. O worker lê o diretório central do zip (com suporte a zip64), descompacta cada parte com `DecompressionStream('deflate-raw')` e processa o XML em fluxo, linha a linha (`</row>`). Isso evita carregar a planilha inteira na memória.
- **Textos compartilhados:** os `sharedStrings` são lidos primeiro. As abas são localizadas via `workbook.xml` e os `.rels`.
- **Acumulação:** a classe `Store` acumula as linhas em typed arrays que crescem conforme a leitura. O método `build()` gera matrizes planas com o índice `m * nR + r` (m = matrícula, r = referência ordenada):
  - `present`, `grp`, `tipo` (índice no dicionário), `fa`, `fe`, `qa`, `qe`, `et`.
  - Por matrícula: `mats`, `nomes`, `cid`, `sub`, `sl`, `sc` (índices de dicionário), com os dados cadastrais da referência mais recente.
- **Resultado:** volta para a página com `postMessage`, transferindo os buffers.

### Armazenamento no navegador

O banco IndexedDB `painel-esgoto-2026`, store `dados`, guarda duas chaves:

- **`atual`:** a base processada, que abre direto na próxima visita.
- **`pasta`:** o handle da File System Access API.

O botão "📁 Conectar pasta" usa `showDirectoryPicker`, que só existe no Chrome e no Edge. Depois disso, "↻ Atualizar" relê a pasta, inclusive as subpastas, e ignora os arquivos `~$`. Em outros navegadores, o painel usa `<input webkitdirectory>`, que não lembra a pasta. "Apagar dados do navegador" remove as duas chaves.

### Derivados calculados ao carregar (`derive()`)

| Derivado | O que é |
|---|---|
| `hasE[j]` | Faturando esgoto no mês: 1 quando `Qtd_eco_fat_esgoto > 0` (desde a v1.12). O `TIPO_FATURAMENTO` da exportação é o tipo **atual** da matrícula, não o de cada referência, por isso não entra em nenhuma conta. Ausente na referência = não faturando. |
| `div[j]` | Divergência, só em mês faturando esgoto: `1` = `Qtd_eco_fat_esgoto ≠ Eco_total`; `2` = economias de esgoto sem valor em `Faturamento_bruto_direta_esgoto`. |
| `entra[m]` | Referência em que a matrícula passa a faturar esgoto **pela primeira vez** em 2026, só para quem não faturava em dez/25; `-1` se não houver. |
| `nova[m]` | 1 para matrícula nova: aparece na base pela primeira vez em 2026 já faturando esgoto (`entra[m]` igual à primeira referência em que a matrícula aparece). |
| `ligMes[m]` | Mês em que a matrícula passa a contar como ligação que passou a faturar esgoto: o primeiro mês em que soma economias novas (troca ou aumento); `-1` se não somar. Usado no Resumo e nos filtros do Consolidado. |
| `ecoNov[m]` | Economias novas da matrícula em 2026 (troca + aumentos). |
| `pri[m]` | Primeiro mês em que a matrícula aparece faturando esgoto na base (dez/25 incluído); `-1` se nunca. Coluna `PRIMEIRO_MES_FATURANDO_ESGOTO` nos analíticos e no CSV do Consolidado. |
| `cmp` | Comparativo com as listas (`montaListas()`): por lista, o mês previsto `rL` e a situação de cada matrícula pelo `pri[m]`: 0 começou no mês previsto, 1 antes, 2 depois, 3 já faturava em dez/25, 4 ainda não faturou, 5 não está na base, 6 começou a faturar mas o mês previsto não foi identificado; `sitMat` guarda a situação por matrícula da base. |
| `anyOut[m]` | 1 se deixou de faturar esgoto em algum mês. |
| `yStat[m]` | Situação no ano (coluna "Esgoto em 2026"): 0 sem esgoto faturado, 1 já faturava, 2 nova faturando em 2026, 3 deixou de faturar, 4 já faturava e passou a faturar mais economias em 2026. 2 e 4 são exatamente as ligações com `ligMes > 0`. |

## Regras de negócio (definidas com o usuário)

Calculadas em `fluxos(k)`, onde `k` é a máscara dos filtros. A comparação é sempre com o mês anterior.

- **Faturando esgoto (regra da v1.12, definida pelo usuário):** a matrícula fatura esgoto num mês quando a `Qtd_eco_fat_esgoto` é maior que 0, qualquer que seja o tipo. O `TIPO_FATURAMENTO` da base é o atual: a matrícula pode estar como AGUA hoje e ter faturado esgoto antes. Veio da conferência de jul/26 em Miracema (planilha do usuário com 744 matrículas e 774 economias, painel com +732), em que 4 matrículas com tipo AGUA faturavam esgoto e matrículas AGUA E ESGOTO com 0 economias em dez/25 eram tratadas como já faturando.
- **Troca (entrada):** a matrícula não faturava esgoto no mês anterior (ou não existia) e passou a faturar. Conta a `Qtd_eco_fat_esgoto` do mês, **só na primeira vez** em 2026 (`r === entra[m]`). Matrícula nova que já aparece faturando esgoto entra aqui.
- **Aumento:** a matrícula faturava esgoto no mês anterior e no atual, e a `Qtd_eco_fat_esgoto` subiu. Conta a diferença; por exemplo, de 10 para 12 soma 2. **Soma ao total** de economias novas.
- **Contagem de economias (decidido na v1.3):** vale a `Qtd_eco_fat_esgoto`, a quantidade de economias que fatura esgoto de fato. Na v1.2 foi testado contar o `Eco_total` em toda ligação com AGUA E ESGOTO; o usuário achou o número muito abaixo e descartou.
- **Economias novas no mês:** troca + aumento. O total do ano é a soma dos meses, sem desconto de saídas.
- **Origem (como o Resumo mostra as economias novas):** o usuário não quer ver a separação "X por troca e Y por aumento". As economias novas aparecem divididas pela origem da ligação: **ligações que já estavam na base** (passaram de AGUA para AGUA E ESGOTO) e **matrículas novas já com AGUA E ESGOTO** (`nova[m]`). O aumento continua somando, no grupo da ligação. Matrícula que não aparece em dez/25 e surge em 2026 já com esgoto conta como nova.
- **Ligações que passaram a faturar esgoto (regra da v1.6):** são as mesmas matrículas que somam economias novas, por troca ou por aumento. Cada uma conta uma vez no ano, no primeiro mês em que soma economias, no grupo da sua origem. Ligação que já tinha esgoto em dez/25 e aumentou economias conta (caso da decisão judicial de jul/26). Troca com `Qtd_eco_fat_esgoto` 0 não soma economias e por isso também não conta ligação naquele mês. Antes da v1.6 só contava a troca de tipo, e o usuário viu +1.419 economias com só +311 ligações.
- **Saídas (só para conhecimento):** a matrícula deixou de faturar esgoto (economias de esgoto foram a 0); conta as economias do mês anterior. A redução de economias em quem continua com esgoto também entra como saída informativa.
- **Reentrada (só para conhecimento, não soma):** a ligação voltou a ter esgoto depois de sair. Isso vale para quem já tinha entrado em 2026 e também para quem já pagava em dez/25.
- **Faturamento de esgoto das economias novas:** é calculado por coorte, em cada mês em que a ligação continua faturando esgoto.
  - Ligação que entrou por troca: conta o `Faturamento_bruto_direta_esgoto` inteiro, de `entra[m]` em diante.
  - Ligação que já pagava em dez/25 e aumentou economias: conta só a parte proporcional, `fe * (qe_atual − qe_dez) / qe_atual`, quando `qe_atual > qe_dez`.
- **Faturando esgoto na base:** "matrículas faturando esgoto na base" e "economias faturando esgoto na base" (dez/25 na linha do tempo) e "Economias com esgoto faturadas" no gráfico de faturamento usam a mesma regra (`o.ligTot`, `o.ecoTot`). Na v1.11 exigiam também o tipo AGUA E ESGOTO; na v1.12 o tipo saiu.
- **Faturamento existente:** faturamento de esgoto total do mês menos o faturamento das economias novas.
- **Divergências:** aparecem numa linha discreta no Consolidado (desde a v1.7; no Resumo o usuário achou grande demais), contadas por ligação no último mês, com o link "Ver só as divergentes" que aplica o filtro.

## Painel Água (v1.23)

- **Regras (confirmadas pelo usuário):** as mesmas do esgoto, com `Qtd_eco_fat_agua` no lugar de `Qtd_eco_fat_esgoto` e `Faturamento_bruto_direta_agua` no lugar de `Faturamento_bruto_direta_esgoto`. Faturando água = `Qtd_eco_fat_agua > 0`, sem olhar o `TIPO_FATURAMENTO` (decidido com o usuário depois da v1.23: mesmo padrão de contagem por economias faturadas do esgoto, sem restringir ao tipo AGUA); entradas e aumentos mês a mês com total no fim; nova entrada = quem não faturava água em dez/25 (matrículas novas ou que estavam cortadas em dez/25). Mesmas colunas e meses da base de esgoto.
- **Regra do teto (v1.24, só no painel Água, `SVS.agua.regra = 'teto'`):** definida pelo usuário, que achou alto o "já existiam na base" da água (muitos cortes e religações). Cada matrícula tem um teto de economias: o faturado em dez/25 para quem já faturava, 0 para quem não faturava ou não estava na base. Em cada mês, só soma o que passar do teto, e o teto sobe (3 → 5 soma 2; volta a 3 e a 5, não soma; vai a 6, soma 1). Cortada e religada com as mesmas economias não soma. **Três grupos:** 1 novas na base (não estavam na base em dez/25; `D.nova` na água = ausente em dez/25 e faturou em 2026), 2 recuperadas da base de dez/25 (estavam em dez/25 sem faturar; contam uma vez) e 3 aumentos (o que passa do teto depois, inclusive em novas e recuperadas). O esgoto segue a regra 'mes' (entrada só na primeira vez, aumento mês a mês), a pedido do usuário; perguntar se quer o teto também no esgoto.
- **Resultado por matrícula e mês (v1.24):** `derive()` grava `D.ent` (economias novas contadas), `D.cat` (grupo: 1, 2, 3) e `D.mv` (movimento: 1 passou a faturar, 2 passou a faturar mais economias — somam —, 3 voltou a faturar, 4 deixou de faturar, 5 menos economias, 6 voltou a economias que já tinha). `fluxos()`, o Resumo (`GR`: grupos e cores do painel) e o analítico de movimentos só leem esses arrays; o analítico ganhou a coluna `GRUPO`. Na base de casos do teste (`casos_agua.py`, cinco matrículas): 12 economias = 4 novas na base + 2 recuperadas + 6 aumentos, em 4 matrículas.
- **Duas bases (`DS.esgoto`, `DS.agua`):** cada uma lida num worker próprio (`lerBase(files, servico)`), a de água com os arquivos da subpasta Água. `D` aponta para a do painel escolhido (`ativa()`). `prepara(d, servico)` define `d.Q`/`d.F` (economias e faturamento do serviço: `qe`/`fe` no esgoto, `qa`/`fa` na água) e `d.qk`; todo o cálculo (`derive`, `fluxos`, Consolidado, analíticos, comparativo) usa `D.Q`/`D.F`, nunca `D.qe`/`D.fe` direto. No worker, `build(servico)` desempata linhas repetidas pelas economias do serviço. Listas Virar só no esgoto.
- **Armazenamento:** a base de água fica na chave `agua` do IndexedDB. Ela é relida (ou apagada, se a subpasta Água estiver vazia) só quando a leitura vem de uma pasta; "Carregar arquivo" mexe só na base de esgoto.
- **Textos:** escritos para esgoto. No painel Água, `T()` troca "esgoto/Esgoto/ESGOTO" por "água/Água/AGUA" (palavra inteira) e `traduzTela()` aplica isso aos textos e aos atributos `title`/`aria-label` de `#view-resumo` e `#view-cons`, guardando o original (volta ao trocar de painel). O corpo da tabela do Consolidado não passa por ela, para não mexer em dados como "AGUA E ESGOTO"; ali a situação e as dicas usam `T()` direto. Nomes de colunas calculadas nos downloads usam `HC()`, que troca ESGOTO por AGUA também dentro do nome (`PRIMEIRO_MES_FATURANDO_AGUA`); colunas da base (`Faturamento_bruto_direta_esgoto`…) não mudam. Arquivos: `analitico_agua_…`, `consolidado_agua.csv`. Ao escrever texto novo, evite construções que ficam erradas com "água" (ex.: "do esgoto").
- **Sem base de água:** o painel Água mostra `#view-agua` com os arquivos achados na subpasta (ou a orientação de onde colocar).
- **Teste:** a base de água de teste é a base de esgoto com as colunas de água e esgoto trocadas; o painel Água tem de dar os mesmos números do esgoto da base original (2.430 economias, 1.516 matrículas, set/26 2.164 economias, R$ 271.628 e R$ 247.441). `python tests/conferir_totais.py --agua base_agua.xlsx` confere a água.

## Aba "Arquivos do faturamento" (v1.25)

- **Pedido do usuário:** uma aba nova, com os painéis Esgoto e Água, que faz as mesmas contas sobre os arquivos do painel de faturamento (repositório analise-faturamento-agua-esgoto, mesma conta do GitHub) e compara com a base do estudo. Escolhas: "mesmo painel + comparação" e "as mesmas regras de hoje" (água 'teto', esgoto 'mes').
- **Pasta:** subpasta **Faturamento** dentro da pasta conectada, ao lado de Esgoto e Água, com os mesmos arquivos do painel de faturamento: a fatura e um consumo por mês, com o mês no nome (ex.: "Consumo 12-2025.csv"). Aceita .csv (`;`, UTF-8 ou Latin-1) e .xlsx. Cronograma, RF e "avulso" são ignorados (pelas colunas ou pelo nome). A mesma cópia (nome + tamanho) em duas pastas conta uma vez.
- **Leitura (worker, `processFat()`, `FatStore`):** fatura = colunas Rubrica, Valor Parcela e Data de Vencimento; vale só VALOR DE AGUA e VALOR DE ESGOTO, no mês da Referencia de Leitura; faturamento = soma do Valor Parcela. Consumo = Leitura Atual, Consumo Medido e Consumo Faturado; mês do nome do arquivo (MM-AAAA ou mes-AA), da pasta ou de Mes/Ano Lancamento. Economias da ligação no mês = Residencial + Comercial + Industrial + Publica, quando o Consumo Faturado > 0 e a fatura tem a rubrica do serviço (`qa`/`qe`), **uma vez por ligação**. O painel de faturamento soma por linha de fatura: isso fica em `qaL`/`qeL`, só para a comparação. Cadastro da fatura mais recente (Nome da Localidade = cidade, Categoria = sub-categoria). `ULTIMO_CONTRATO` = SIM e tipo vazio.
- **Tela:** toggle "Base do estudo | Arquivos do faturamento" (`st.fonte`), antes de Esgoto | Água (`st.painel` continua sendo o serviço). `DS.fat_esgoto` e `DS.fat_agua` (`preparaFat()`) vêm da mesma leitura, guardada na chave `fat` do IndexedDB (relida ou apagada só em leitura de pasta). `chave()` escolhe a base; downloads com `ARQ()` (`consolidado_faturamento_agua.csv`…). Rodapé próprio (nomes de rubrica em `data-literal`, que `traduzTela()` não traduz).
- **Cartão "Comparação com a base do estudo"** (`renderCmpFat()`, só nessa aba): por mês, economias faturando, faturamento, economias novas faturando e matrículas faturando, estudo × faturamento, com a diferença, e a linha cinza das economias somadas por linha de fatura (a conta do painel de faturamento). Filtro de cidade vale pelo nome nas duas bases; o de sub-categoria não entra.
- **Teste:** a pasta sintética do painel de faturamento (`dados_sinteticos.gera_pasta(..., n_ligacoes=600, n_grupos=6, semente=11, mes_atual=(9,2026), formato_fatura='csv', n_meses=10, com_dre=True)`) dá dez/25 500 matrículas e 799 economias, R$ água 84.219 e esgoto 67.375; água (teto) +73 economias (28 novas na base + 45 recuperadas) e +41 matrículas; esgoto +73 e +41. `python tests/conferir_faturamento.py <pasta Faturamento>` mostra os totais por mês (por ligação e por linha) e `--base saida.xlsx` gera a base no formato do estudo para o `conferir_totais.py`.

## Cadastro de dez/25, grupos de entrada e aba Dados (v1.26)

- **Mudança da v1.31 (pedido do usuário, 03/11/2026): a situação da ligação saiu das contas.** O usuário achou a contagem pouco clara e a SIT_LIG do cadastro com muitas informações desencontradas. Agora o cadastro serve **só para saber se a matrícula já estava na base**: quem estava no cadastro e não faturou em dez/25 é **Recuperada** (grupo 2, `G_RECUP`, qualquer situação); quem não estava é **Nova na base** (grupo 1). Exceção pedida: **PROVISÓRIA continua nova**. O **limite** continua (até as economias do cadastro é recuperada, o resto é aumento). O TIPO_FATURAMENTO do cadastro continua separando quem faturava só água (**Passaram a faturar esgoto**, código 5). Quem faturou em dez/25 vem da **própria base de cada aba** (estudo ou arquivos do faturamento). Grupos na tela: Novas na base, Recuperadas, Passaram a faturar esgoto (só esgoto), Aumentos; os códigos 3 e 4 (cortadas, ativas sem faturar) não existem mais. Downloads: MOTIVO "Recuperada" (sem a situação), e `SIT_LIG_CADASTRO_DEZ25` fica só para consulta. Conferências: fora do cadastro faturando em dez/25; economias do cadastro ≠ faturadas em dez/25; no cadastro sem faturar em dez/25 (qualquer situação menos provisória; no esgoto só tipo AGUA E ESGOTO). O diagnóstico da aba Dados vale para todas as recuperadas (`diagnostico_recuperadas_<serviço>.csv`). Regras da aba Dados renumeradas (grupos 8 a 13, teto 14, conferências 20). Na base sintética: esgoto 2.430 = 295 novas + 100 recuperadas + 1.952 passaram a faturar esgoto + 83 aumentos (1.516 matrículas: 175, 67, 1.267, 7); água 2.430 = 340 + 2.007 + 83 (203, 1.306, 7). Conferências esgoto 0, 16, 153; água 0, 16, 2.507. O texto abaixo (v1.26–v1.30) descreve as regras antigas por situação, mantidas só como histórico.

- **Cadastro:** subpasta **Cadastro** da pasta conectada (arquivo real "Base_Cadastro_Dezembro-2025.xlsx", aba Query1, 142.337 matrículas, uma por linha). Colunas: `NUM_LIGACAO, NOM_CLIENTE, CIDADE, SIT_CONTRATO, SIT_LIG, SUB_CATEGORIA, QTD_ECO_COM, QTD_ECO_IND, QTD_ECO_PUB, QTD_ECO_RES, QTD_ECO_OUT, TOTAL_ECO, TIPO_FATURAMENTO`. É foto de dez/25 (SIT_LIG e TIPO_FATURAMENTO de dezembro, confirmado pelo usuário). Lido no worker por `processCad()` (`lerBase(files, 'cad')`), guardado na chave `cad` do IndexedDB e indexado em `CAD` (`usaCad()`, que prepara de novo todas as bases). `prepara()` grava `d.cadI[m]` (índice no cadastro ou -1). Situações reais: ATIVA, INATIVA, DESATIVADA, CORTADA, CORTE PEDIDO, PROVISÓRIA.
- **Grupos (`D.cls[m]` e `D.cat[j]`; constantes `G_*`, nomes em `GRUPOS`/`GR_NOME`/`CLS_NOME`):** quem faturou em dez/25 já está na base (0), qualquer que seja a situação, inclusive fora do cadastro. Quem não faturou: **1 novas na base** (fora do cadastro ou PROVISÓRIA), **2 recuperadas – inativas/desativadas** (INATIVA, DESATIVADA), **3 recuperadas – cortadas** (CORTADA, CORTE PEDIDO), **4 recuperadas – ativas sem faturar** (ATIVA e situações não previstas, listadas na aba Dados), **5 passaram a faturar esgoto** (só esgoto; vale antes de 2–4: faturava água em dez/25 ou estava no cadastro com tipo AGUA, menos PROVISÓRIA), **6 aumentos**, **7 recuperadas da base de dez/25** (só sem cadastro). Situação pela SIT_LIG, não pela SIT_CONTRATO. Economias do cadastro = COM + IND + PUB + RES (sem OUT).
- **Contagem (regra do teto nos dois serviços desde a v1.26; o esgoto deixou a regra 'mes'):** teto = economias faturadas em dez/25 (0 se não faturava); só soma o que passar do teto. Na primeira vez, conta no grupo até o limite (`lim`: economias do cadastro nos grupos 2–5; no grupo 5 fora do cadastro, as economias de água de dez/25; sem limite no 1 e no 7) e o resto é aumento (`D.eA[j]`). Aumentos partem do faturado em dez/25, não do cadastro. `fluxos()` soma `ent − eA` no grupo de `cat` e `eA` em aumentos (`o.eC[1..7]`, `o.ligC`). A matrícula conta uma vez, no grupo da primeira entrada (`ligCat`).
- **Conferências** (cartão "Conferência com o cadastro de dez/25", `conferencias()`/`renderCad()`/`exportConf()`): (a) fora do cadastro faturando em dez/25; (b) inativas/desativadas faturando em dez/25; (c) economias do cadastro ≠ faturadas em dez/25; (d) SIT_LIG ATIVA sem faturar em dez/25 (no esgoto, só tipo AGUA E ESGOTO no cadastro), inclusive fora da base. Listas `conferencia_cadastro_N_<serviço>.csv`.
- **Downloads:** `ORIGEM` agora é o grupo da matrícula (`CLS_NOME`), seguido de `SIT_LIG_CADASTRO_DEZ25, TIPO_FATURAMENTO_CADASTRO_DEZ25, ECO_CADASTRO_DEZ25` (`CAD_HEAD`, `cadCols()`) nos analíticos e no CSV do Consolidado. O analítico de movimentos ganhou `ECONOMIAS_NO_GRUPO` (vai para o GRUPO da linha) e `ECONOMIAS_AUMENTO` (soma = aumentos do Resumo).
- **Entradas do mês com motivo (v1.27, pedido do usuário):** terceira opção do seletor "Analítico" ("Entradas do mês (com motivo)", `exportEntradas()`, arquivo `entradas_<serviço>_<mês>.csv`), com o mesmo seletor de mês. Uma linha por matrícula, mês e motivo; a soma de `ECONOMIAS_ENTRADA` no mês é o total do Resumo (jan/26 do print do usuário: 688) e `CONTA_COMO_MATRICULA = SIM` dá as matrículas. `MOTIVO` (`motivo()`) detalha pela SIT_LIG do cadastro: Nova na base (fora do cadastro / Provisória), Recuperada (Inativa), Recuperada (Desativada), Recuperada (Cortada), Recuperada (Corte pedido), Recuperada (Ativa sem faturar), Passou a faturar esgoto, Aumento de economias (sem cadastro: Recuperada (base de dez/25)). Quem passa do limite do grupo gera duas linhas (grupo + aumento). Colunas: dados da matrícula, motivo, grupo, movimento, economias de dez/25, teto antes do mês, mês anterior e do mês, as 8 colunas da base no mês (`_MES`) e todas as colunas do cadastro (economias por categoria em `CAD.catE`, 6 por matrícula; cadastro guardado por versão anterior não as tem até ser relido). Na base sintética com `cad_teste.xlsx`: esgoto jan/26 258 economias e 164 matrículas; ano 2.430 e 1.516 (204 fora do cadastro + 91 provisória, 15 inativa + 26 desativada, 34 cortada, 25 ativa, 1.952 passou a faturar esgoto, 83 aumento).
- **Aba Dados** (subaba ao lado de Resumo e Consolidado, `renderDados()`): todas as regras numeradas (1 a 29), os arquivos em uso e a tabela de situações do cadastro com o grupo de cada uma. **Toda mudança de regra atualiza `renderDados()` na mesma versão.**
- **Teste:** `python tests/gerar_cadastro_teste.py base_teste.xlsx cad_teste.xlsx` gera um cadastro sintético; `python tests/conferir_totais.py --cad cad_teste.xlsx base_teste.xlsx` (e com `--agua` sobre a base de água de teste) dá os grupos. Esgoto: 2.430 = 295 novas na base + 41 inativas/desativadas + 34 cortadas + 25 ativas sem faturar + 1.952 passaram a faturar esgoto + 83 aumentos; 1.516 matrículas (175, 29, 21, 17, 1.267, 7). Água: 2.430 = 340 + 133 + 106 + 1.768 + 83; 1.516 matrículas (203, 83, 66, 1.157, 7). Conferências no esgoto: 0, 2, 16, 56; na água 0, 2, 16, 2.201.

## Vocabulário da interface (definido na v1.8)

- **"Novas" é sempre "novas faturando":** as economias e matrículas não são necessariamente novas na base, e sim novas faturando esgoto. Use "economias novas faturando esgoto" e "matrículas novas faturando esgoto", em indicadores, gráficos, linha do tempo e tabelas.
- **Não misture economias com matrículas no mesmo texto.** A divisão de origem segue o padrão do gráfico de faturamento ("Economias que já faturavam" / "Economias novas faturando em 2026"), desde a v1.10: **"Economias que já existiam na base"** e **"Economias novas faturando em 2026"** (o mesmo com matrículas) em legendas, gráficos, tabelas e dicas; na linha do tempo, "X já existiam na base" e "Y economias novas faturando". As linhas de soma se chamam "Total de economias no mês" e "Total de matrículas no mês", para não repetir o nome da parte.
- **Faturamento:** "economias que já faturavam" e "economias novas faturando em 2026".
- **Saídas:** "economias que deixaram de faturar" (só para conhecimento) e "economias que voltaram a faturar" (não somadas).
- **"Ligação" não aparece no Resumo;** a unidade de contagem é a matrícula.

## Layout atual

O estilo copia o **painel de faturamento** do usuário (repositório painel-faturamento-unificado).

- **Fontes e cores:**
  - Fontes IBM Plex Sans e IBM Plex Sans Condensed.
  - Paleta: marinho `#102840`, azul `#176b9c`, azul-claro `#64748b`, fundo `#f3f6f9`, linhas `#dbe4ec` e tint `#e7f0f6`.
  - **Positivo é marinho e azul, negativo é laranja** (`#E8710A`, texto `#C2560C`).
- **Cabeçalho:**
  - Gradiente `#0b2447 → #14375e → #1b4a76`, com o selo "Águas do Rio · Esgoto" em `#5ee7c8`.
  - Botões translúcidos com ícone e status à direita.
  - O progresso da leitura aparece dentro do próprio cabeçalho; não existe janela sobreposta.
- **Ícone da aba (v1.21):** SVG embutido como data URI no `<head>` (sem arquivo separado): quadrado arredondado com o gradiente do cabeçalho e uma gota d'água no verde-água `#5ee7c8`, com uma onda marinho. A gota ocupa quase todo o quadrado para ficar legível em 16 px.
- **Toolbar:**
  - Painéis **Esgoto | Água** (v1.22, `st.painel`, `showPainel()`): o painel muda o título, o selo e o `<title>` ("Entradas de economias de água 2026"). Os filtros recomeçam em "Todas" ao trocar de painel.
  - Subabas Resumo e Consolidado nos dois painéis (somem no painel sem base).
  - Filtros de Cidade e Sub-categoria em listas de seleção (Todas, Nenhuma e um selo com a quantidade marcada), no mesmo padrão do outro painel.

### Resumo

1. **Faixa de 8 indicadores:**
   - economias novas faturando esgoto em 2026, em destaque;
   - matrículas novas faturando esgoto em 2026, em destaque (títulos dos indicadores quebram em até 2 linhas);
   - média por mês;
   - melhor mês;
   - faturamento de esgoto das novas no último mês, com a participação no total;
   - faturamento das novas somado no ano;
   - faturamento de esgoto total no último mês, com a variação sobre dez/25;
   - economias que deixaram de faturar, com borda laranja.
2. **Cartão "Linha do tempo de 2026"**, recriado a partir do print do painel antigo, na paleta clara, com um seletor **Economias / Matrículas / Faturamento** (`st.lt`) que mostra uma informação por vez:
   - Economias: dez/25 com as economias faturando esgoto na base; cada mês com as economias novas faturando, quantas já existiam na base e quantas são economias novas faturando, e as que deixaram de faturar (laranja);
   - Matrículas: o mesmo com matrículas, sem as que deixaram de faturar;
   - Faturamento: dez/25 com o faturamento de esgoto do mês; cada mês com o faturamento das economias novas faturando (com a participação no total) e o faturamento de esgoto do mês;
   - última coluna "Total 2026", mais larga e com fundo tint: os mesmos itens somados no ano;
   - os blocos ficam alinhados entre as colunas com `grid-template-rows: subgrid` (3 linhas por coluna);
   - não mostra troca e aumento.
   - **rótulos abreviados dos grupos (v1.28, pedido do usuário):** campo `abv` de `GRUPOS` — novas, rec. inat./desat., rec. cortadas, rec. ativas, p/ esgoto, aumentos (rec. de dez/25 sem cadastro), um por linha sem quebra; o nome completo fica no `title` e a legenda das abreviações na nota do cartão.
3. **Cartão "Economias novas faturando esgoto, por mês":**
   - colunas empilhadas pela origem: economias que já existiam na base em marinho e economias novas faturando em 2026 em azul;
   - **o valor exato fica sempre em cima da coluna**, e as partes aparecem dentro dela quando a altura é de pelo menos 17px;
   - embaixo, uma **tabela compacta alinhada às colunas** com as duas origens, economias novas no mês, acumulado, ligações que passaram a faturar esgoto, ligações acumuladas, saídas e reentradas.
   - **Interativo:** ao passar o mouse (ou tocar) numa coluna, ela fica destacada e uma dica mostra os dados do mês: as duas origens, economias novas, acumulado, ligações que passaram a faturar esgoto (já na base, matrículas novas, acumuladas), economias acrescentadas em ligações que já tinham esgoto e quantas ligações foram, saídas e reentradas. O mesmo vale para o gráfico de faturamento (existente, novas, total, participação e economias com esgoto). A dica é montada por `ligaDica(el)` a partir de `el.dica = { n, titulo, linhas }`, definido em `renderResumo()`.
   - O alinhamento funciona porque o SVG tem `viewBox` de 1000 de largura e área de rótulos de 180, enquanto a tabela usa `table-layout: fixed` com a primeira coluna em 18%. As demais colunas têm larguras iguais nos dois.
   - **Analítico (v1.13):** no topo do cartão, o seletor de mês ("Todos os meses" ou um mês) e o botão "⬇ Baixar analítico" (`exportAnalitico()`) geram um CSV (`;`, BOM, vírgula decimal) com uma linha por matrícula e mês com movimento de esgoto, ordenado por mês e matrícula, respeitando os filtros de cidade e sub-categoria. Colunas: `REFERENCIA, NUM_LIGACAO, NOM_CLIENTE, CIDADE, SUB_CATEGORIA, SIT_LIG, SIT_CONTRATO, TIPO_FATURAMENTO_ATUAL, ORIGEM, MOVIMENTO, SOMA_NO_TOTAL, ECO_ESGOTO_MES_ANTERIOR, ECO_ESGOTO_MES, ECONOMIAS_CONTADAS, CONTA_COMO_MATRICULA, ECO_TOTAL_MES, FAT_ESGOTO_MES`. Movimentos: passou a faturar esgoto, passou a faturar mais economias (os dois somam), voltou a faturar, deixou de faturar e passou a faturar menos economias (não somam). Com `SOMA_NO_TOTAL = SIM`, a soma de `ECONOMIAS_CONTADAS` é igual às economias novas faturando do Resumo, e `CONTA_COMO_MATRICULA = SIM` dá as matrículas novas faturando. Na base sintética: todos os meses 2.430 economias e 1.516 matrículas; jul/26 298 e 189.
   - **Analítico de todas as economias (v1.14):** o seletor "Analítico" escolhe entre "Movimentos do mês" (o arquivo acima) e "Todas as economias faturando" (`exportTodas()`): uma linha por matrícula e mês com economias de esgoto faturadas ou valor de esgoto, de dez/25 em diante (ao escolher esse tipo, o mês começa no último, porque todos os meses podem passar do limite de 1.048.576 linhas do Excel). Colunas: `REFERENCIA`, cadastro, `TIPO_FATURAMENTO_ATUAL, SITUACAO_NO_MES` (Faturando na base, Já faturava, Nova faturando em 2026, Já faturava e fatura mais economias, Voltou a faturar, Valor de esgoto sem economias de esgoto), `ORIGEM, MES_PASSOU_A_FATURAR_ESGOTO, ECO_ESGOTO_MES, ECO_NOVAS_FATURANDO, ECO_TOTAL_MES, FAT_ESGOTO_MES, FAT_ESGOTO_NOVAS`. Por mês, a soma de `ECO_ESGOTO_MES` é a linha "Economias com esgoto faturadas", `FAT_ESGOTO_MES` o faturamento de esgoto total e `FAT_ESGOTO_NOVAS` o das economias novas faturando. Na base sintética, set/26: 2.164 economias, R$ 271.628 e R$ 247.441.
   - **Colunas novas (v1.15):** os dois analíticos ganharam `PRIMEIRO_MES_FATURANDO_ESGOTO` e `LISTAS_VIRAR` (ex.: "jul/26: Começou no mês previsto").
   - **Primeiro mês faturando em todo download (v1.20, pedido do usuário):** `PRIMEIRO_MES_FATURANDO_ESGOTO` fica sempre logo depois dos dados da matrícula: nos analíticos depois de `SIT_CONTRATO`, no CSV do Consolidado depois de `ESGOTO_2026`, no comparativo depois de `SITUACAO`. Todo download novo deve trazer essa coluna.
4. **Cartão "Comparativo com as listas de virar para Água e Esgoto"** (v1.15, só aparece quando há listas): uma linha por lista com as matrículas na lista, que começaram no mês previsto, antes, depois, já faturavam em dez/25, ainda não faturaram e não estão na base, mais as economias de esgoto da própria lista e as faturadas na base no mês previsto. Os números são botões que abrem o Consolidado com o filtro "Lista virar". Respeita os filtros de cidade e sub-categoria (fora da base, pela cidade da lista). **Seletor Matrículas / Economias (v1.20, `st.lsv`):** na visão Economias as mesmas situações somam `ecoLista()`: de quem começou a faturar, a `Qtd_eco_fat_esgoto` do primeiro mês faturando; de quem ainda não faturou, o `Eco_total` do último mês em que aparece; fora da base, as economias da própria lista (`Qtd_eco_fat_esgoto`, ou `Eco_total`); e há a coluna "De esgoto faturadas na base no mês previsto". O CSV traz essa conta em `ECONOMIAS_COMPARATIVO`. O botão "⬇ Baixar comparativo" (`exportListas()`) gera um CSV com uma linha por matrícula das listas, inclusive as que não estão na base. Na base sintética da v1.18 com as listas de `gerar_lista_teste.py`: jul/26 225 matrículas (113 no mês, 40 antes, 16 depois, 15 já faturavam, 26 ainda não, 15 fora da base) e 351 economias (175, 63, 29, 23, 46, 15; 252 de esgoto faturadas em jul); set/26 215 matrículas (106, 53, 0, 15, 26, 15) e 328 economias (157, 91, 0, 22, 43, 15; 250).
5. **Cartão "Faturamento de esgoto por mês":** colunas empilhadas entre o que já existia (`#BCD0E1`) e as economias novas (marinho), de dez/25 a set/26, com o total em reais em cima. A tabela alinhada traz existente, novas, total, participação das novas e economias com esgoto faturadas.
6. **Tabelas Por cidade e Por sub-categoria:**
   - meses, Total 2026 e as que deixaram de faturar (só para conhecimento);
   - na tabela por cidade, o seletor **"Cidades na tabela"** (`st.cidTab`, mesmo componente dos filtros) escolhe as linhas mostradas; o Total soma só as cidades escolhidas e os indicadores não mudam;
   - um seletor Economias / Faturamento (R$), que fica no cartão de cidade e vale para as duas;
   - ordenação ao clicar nos títulos.
7. **Rodapé** com a origem da base, as linhas desconsideradas, as listas de comparação (fora dos totais) e a regra de medição.

### Consolidado

Uma linha por matrícula. As colunas cadastrais, "Esgoto em 2026" e "1º mês faturando esgoto" (`pri[m]`, v1.19, pedido do usuário; "–" se nunca faturou) ficam fixas, seguidas das 8 colunas por referência: `ULTIMO_CONTRATO, COD_GRUPO, TIPO_FATURAMENTO, Fat. água, Fat. esgoto, Eco. água, Eco. esgoto, Eco. total`.

- **Busca:** por matrícula ou nome.
- **Filtro de movimento:**
  - passou a faturar esgoto em 2026: as mesmas ligações do Resumo (`ligMes > 0`);
  - passou a faturar esgoto num mês: `ligMes` igual ao mês escolhido, igual à linha do tempo;
  - deixou de faturar em algum mês;
  - deixou de pagar num mês específico (troca de tipo);
  - divergentes;
  - aumentou, reduziu ou sem mudança.
- **Filtro "Lista virar"** (aparece quando há listas): todas da lista na base ou uma situação do comparativo.
- **Ordenação:** por matrícula, maior aumento ou maior redução.
- **Colunas visíveis:** escolhidas por chips.
- **Paginação:** 100 por página.
- **Destaques:** a troca de tipo fica destacada no mês (tint para entrada, laranja-claro para saída), e as economias divergentes ficam em amarelo, com o motivo no `title`.
- **Aviso de divergências** acima da contagem, quando houver.
- **Exportação CSV:** separador `;`, BOM, vírgula decimal, mais as colunas `MES_PASSOU_A_FATURAR_ESGOTO` (`ligMes`), `ECONOMIAS_NOVAS_2026` (`ecoNov`), `MESES_TROCA_PARA_ESGOTO`, `MESES_DEIXOU_DE_PAGAR` e `MESES_COM_DIVERGENCIA`. Com o filtro "Passou a faturar esgoto em 2026", a soma de `ECONOMIAS_NOVAS_2026` é igual às economias novas do Resumo.

## Preferências do usuário

- Quer ver **valores exatos** sobre as colunas dos gráficos, sem abreviação como "mil" nos rótulos. Só o eixo usa abreviação.
- Quer a **tabela compacta alinhada embaixo do gráfico** e também a **linha do tempo** em cartões, que voltou na v1.2.
- O que o Resumo precisa responder logo de cara: **entradas de economias por mês e total do ano** e **faturamento de esgoto das novas economias e do total**.
- Não pediu ranking de cidades, comparação com meta nem destaques automáticos. Pergunte antes de incluir.

## Pendências e ideias em aberto

- **Base real de água:** ainda não chegou (o usuário vai mandar para análise quando tiver). Quando chegar, conferir os números com ele e a dúvida abaixo.

- **Testes automatizados:** ainda não existem testes nem CI de interface. A validação foi feita com Playwright e Chromium sobre a base sintética, comparando com `tests/conferir_totais.py`.

## Como validar uma mudança

```bash
python tests/gerar_base_teste.py 3000 base_teste.xlsx     # gera a base sintética (requer openpyxl)
python tests/conferir_totais.py base_teste.xlsx           # números de referência
python tests/conferir_totais.py --agua base_agua.xlsx     # painel Água (base de água de teste = base de esgoto com as colunas trocadas)
python tests/gerar_lista_teste.py base_teste.xlsx 2026-07 "Julho - Virar para Agua e Esgoto.xlsx"
python tests/conferir_totais.py base_teste.xlsx "Julho - Virar para Agua e Esgoto.xlsx"   # comparativo
# no teste com Playwright, use nomes de arquivo sem acento: o setInputFiles daqui descarta arquivos com acento no nome
# abra o index.html no Chrome/Edge, carregue base_teste.xlsx e compare com a saída acima
```

Valores de referência com a base sintética padrão (3000 matrículas, semente 7). Desde a v1.2 o gerador inclui ligações com AGUA E ESGOTO e economias de esgoto zeradas em mar/26 e abr/26 (1 a cada 37 matrículas); desde a v1.18, trocas de titularidade (1 a cada 41 matrículas só com o contrato anterior, NÃO, de dez/25 a fev/26), com 572 linhas repetidas no mesmo mês descartadas. Com o filtro antigo (só SIM) essa base daria 150 matrículas na base e 157 matrículas novas na base, em vez de 154 e 142:

Base em dez/25: **154** matrículas e **245** economias faturando esgoto. **2.430** economias novas faturando (2.183 já existiam na base + 247 de matrículas novas), **1.516** matrículas novas faturando (1.374 já existiam na base + 142 novas), faturamento das novas em set/26 de **R$ 247.441**, no ano de **R$ 1.402.791**, economias que deixaram de faturar **536** e que voltaram a faturar **25**.

Nunca suba arquivos `.xlsx` ou `.csv` para o repositório: o `.gitignore` já bloqueia, e os dados reais têm nomes de clientes.
: todas as regras numeradas (1 a 29), os arquivos em uso e a tabela de situações do cadastro com o grupo de cada uma. **Toda mudança de regra atualiza `renderDados()` na mesma versão.**
- **Teste:** `python tests/gerar_cadastro_teste.py base_teste.xlsx cad_teste.xlsx` gera um cadastro sintético; `python tests/conferir_totais.py --cad cad_teste.xlsx base_teste.xlsx` (e com `--agua` sobre a base de água de teste) dá os grupos. Esgoto: 2.430 = 295 novas na base + 41 inativas/desativadas + 34 cortadas + 25 ativas sem faturar + 1.952 passaram a faturar esgoto + 83 aumentos; 1.516 matrículas (175, 29, 21, 17, 1.267, 7). Água: 2.430 = 340 + 133 + 106 + 1.768 + 83; 1.516 matrículas (203, 83, 66, 1.157, 7). Conferências no esgoto: 0, 2, 16, 56; na água 0, 2, 16, 2.201.

## Vocabulário da interface (definido na v1.8)

- **"Novas" é sempre "novas faturando":** as economias e matrículas não são necessariamente novas na base, e sim novas faturando esgoto. Use "economias novas faturando esgoto" e "matrículas novas faturando esgoto", em indicadores, gráficos, linha do tempo e tabelas.
- **Não misture economias com matrículas no mesmo texto.** A divisão de origem segue o padrão do gráfico de faturamento ("Economias que já faturavam" / "Economias novas faturando em 2026"), desde a v1.10: **"Economias que já existiam na base"** e **"Economias novas faturando em 2026"** (o mesmo com matrículas) em legendas, gráficos, tabelas e dicas; na linha do tempo, "X já existiam na base" e "Y economias novas faturando". As linhas de soma se chamam "Total de economias no mês" e "Total de matrículas no mês", para não repetir o nome da parte.
- **Faturamento:** "economias que já faturavam" e "economias novas faturando em 2026".
- **Saídas:** "economias que deixaram de faturar" (só para conhecimento) e "economias que voltaram a faturar" (não somadas).
- **"Ligação" não aparece no Resumo;** a unidade de contagem é a matrícula.

## Layout atual

O estilo copia o **painel de faturamento** do usuário (repositório painel-faturamento-unificado).

- **Fontes e cores:**
  - Fontes IBM Plex Sans e IBM Plex Sans Condensed.
  - Paleta: marinho `#102840`, azul `#176b9c`, azul-claro `#64748b`, fundo `#f3f6f9`, linhas `#dbe4ec` e tint `#e7f0f6`.
  - **Positivo é marinho e azul, negativo é laranja** (`#E8710A`, texto `#C2560C`).
- **Cabeçalho:**
  - Gradiente `#0b2447 → #14375e → #1b4a76`, com o selo "Águas do Rio · Esgoto" em `#5ee7c8`.
  - Botões translúcidos com ícone e status à direita.
  - O progresso da leitura aparece dentro do próprio cabeçalho; não existe janela sobreposta.
- **Ícone da aba (v1.21):** SVG embutido como data URI no `<head>` (sem arquivo separado): quadrado arredondado com o gradiente do cabeçalho e uma gota d'água no verde-água `#5ee7c8`, com uma onda marinho. A gota ocupa quase todo o quadrado para ficar legível em 16 px.
- **Toolbar:**
  - Painéis **Esgoto | Água** (v1.22, `st.painel`, `showPainel()`): o painel muda o título, o selo e o `<title>` ("Entradas de economias de água 2026"). Os filtros recomeçam em "Todas" ao trocar de painel.
  - Subabas Resumo e Consolidado nos dois painéis (somem no painel sem base).
  - Filtros de Cidade e Sub-categoria em listas de seleção (Todas, Nenhuma e um selo com a quantidade marcada), no mesmo padrão do outro painel.

### Resumo

1. **Faixa de 8 indicadores:**
   - economias novas faturando esgoto em 2026, em destaque;
   - matrículas novas faturando esgoto em 2026, em destaque (títulos dos indicadores quebram em até 2 linhas);
   - média por mês;
   - melhor mês;
   - faturamento de esgoto das novas no último mês, com a participação no total;
   - faturamento das novas somado no ano;
   - faturamento de esgoto total no último mês, com a variação sobre dez/25;
   - economias que deixaram de faturar, com borda laranja.
2. **Cartão "Linha do tempo de 2026"**, recriado a partir do print do painel antigo, na paleta clara, com um seletor **Economias / Matrículas / Faturamento** (`st.lt`) que mostra uma informação por vez:
   - Economias: dez/25 com as economias faturando esgoto na base; cada mês com as economias novas faturando, quantas já existiam na base e quantas são economias novas faturando, e as que deixaram de faturar (laranja);
   - Matrículas: o mesmo com matrículas, sem as que deixaram de faturar;
   - Faturamento: dez/25 com o faturamento de esgoto do mês; cada mês com o faturamento das economias novas faturando (com a participação no total) e o faturamento de esgoto do mês;
   - última coluna "Total 2026", mais larga e com fundo tint: os mesmos itens somados no ano;
   - os blocos ficam alinhados entre as colunas com `grid-template-rows: subgrid` (3 linhas por coluna);
   - não mostra troca e aumento.
   - **rótulos abreviados dos grupos (v1.28, pedido do usuário):** campo `abv` de `GRUPOS` — novas, rec. inat./desat., rec. cortadas, rec. ativas, p/ esgoto, aumentos (rec. de dez/25 sem cadastro), um por linha sem quebra; o nome completo fica no `title` e a legenda das abreviações na nota do cartão.
3. **Cartão "Economias novas faturando esgoto, por mês":**
   - colunas empilhadas pela origem: economias que já existiam na base em marinho e economias novas faturando em 2026 em azul;
   - **o valor exato fica sempre em cima da coluna**, e as partes aparecem dentro dela quando a altura é de pelo menos 17px;
   - embaixo, uma **tabela compacta alinhada às colunas** com as duas origens, economias novas no mês, acumulado, ligações que passaram a faturar esgoto, ligações acumuladas, saídas e reentradas.
   - **Interativo:** ao passar o mouse (ou tocar) numa coluna, ela fica destacada e uma dica mostra os dados do mês: as duas origens, economias novas, acumulado, ligações que passaram a faturar esgoto (já na base, matrículas novas, acumuladas), economias acrescentadas em ligações que já tinham esgoto e quantas ligações foram, saídas e reentradas. O mesmo vale para o gráfico de faturamento (existente, novas, total, participação e economias com esgoto). A dica é montada por `ligaDica(el)` a partir de `el.dica = { n, titulo, linhas }`, definido em `renderResumo()`.
   - O alinhamento funciona porque o SVG tem `viewBox` de 1000 de largura e área de rótulos de 180, enquanto a tabela usa `table-layout: fixed` com a primeira coluna em 18%. As demais colunas têm larguras iguais nos dois.
   - **Analítico (v1.13):** no topo do cartão, o seletor de mês ("Todos os meses" ou um mês) e o botão "⬇ Baixar analítico" (`exportAnalitico()`) geram um CSV (`;`, BOM, vírgula decimal) com uma linha por matrícula e mês com movimento de esgoto, ordenado por mês e matrícula, respeitando os filtros de cidade e sub-categoria. Colunas: `REFERENCIA, NUM_LIGACAO, NOM_CLIENTE, CIDADE, SUB_CATEGORIA, SIT_LIG, SIT_CONTRATO, TIPO_FATURAMENTO_ATUAL, ORIGEM, MOVIMENTO, SOMA_NO_TOTAL, ECO_ESGOTO_MES_ANTERIOR, ECO_ESGOTO_MES, ECONOMIAS_CONTADAS, CONTA_COMO_MATRICULA, ECO_TOTAL_MES, FAT_ESGOTO_MES`. Movimentos: passou a faturar esgoto, passou a faturar mais economias (os dois somam), voltou a faturar, deixou de faturar e passou a faturar menos economias (não somam). Com `SOMA_NO_TOTAL = SIM`, a soma de `ECONOMIAS_CONTADAS` é igual às economias novas faturando do Resumo, e `CONTA_COMO_MATRICULA = SIM` dá as matrículas novas faturando. Na base sintética: todos os meses 2.430 economias e 1.516 matrículas; jul/26 298 e 189.
   - **Analítico de todas as economias (v1.14):** o seletor "Analítico" escolhe entre "Movimentos do mês" (o arquivo acima) e "Todas as economias faturando" (`exportTodas()`): uma linha por matrícula e mês com economias de esgoto faturadas ou valor de esgoto, de dez/25 em diante (ao escolher esse tipo, o mês começa no último, porque todos os meses podem passar do limite de 1.048.576 linhas do Excel). Colunas: `REFERENCIA`, cadastro, `TIPO_FATURAMENTO_ATUAL, SITUACAO_NO_MES` (Faturando na base, Já faturava, Nova faturando em 2026, Já faturava e fatura mais economias, Voltou a faturar, Valor de esgoto sem economias de esgoto), `ORIGEM, MES_PASSOU_A_FATURAR_ESGOTO, ECO_ESGOTO_MES, ECO_NOVAS_FATURANDO, ECO_TOTAL_MES, FAT_ESGOTO_MES, FAT_ESGOTO_NOVAS`. Por mês, a soma de `ECO_ESGOTO_MES` é a linha "Economias com esgoto faturadas", `FAT_ESGOTO_MES` o faturamento de esgoto total e `FAT_ESGOTO_NOVAS` o das economias novas faturando. Na base sintética, set/26: 2.164 economias, R$ 271.628 e R$ 247.441.
   - **Colunas novas (v1.15):** os dois analíticos ganharam `PRIMEIRO_MES_FATURANDO_ESGOTO` e `LISTAS_VIRAR` (ex.: "jul/26: Começou no mês previsto").
   - **Primeiro mês faturando em todo download (v1.20, pedido do usuário):** `PRIMEIRO_MES_FATURANDO_ESGOTO` fica sempre logo depois dos dados da matrícula: nos analíticos depois de `SIT_CONTRATO`, no CSV do Consolidado depois de `ESGOTO_2026`, no comparativo depois de `SITUACAO`. Todo download novo deve trazer essa coluna.
4. **Cartão "Comparativo com as listas de virar para Água e Esgoto"** (v1.15, só aparece quando há listas): uma linha por lista com as matrículas na lista, que começaram no mês previsto, antes, depois, já faturavam em dez/25, ainda não faturaram e não estão na base, mais as economias de esgoto da própria lista e as faturadas na base no mês previsto. Os números são botões que abrem o Consolidado com o filtro "Lista virar". Respeita os filtros de cidade e sub-categoria (fora da base, pela cidade da lista). **Seletor Matrículas / Economias (v1.20, `st.lsv`):** na visão Economias as mesmas situações somam `ecoLista()`: de quem começou a faturar, a `Qtd_eco_fat_esgoto` do primeiro mês faturando; de quem ainda não faturou, o `Eco_total` do último mês em que aparece; fora da base, as economias da própria lista (`Qtd_eco_fat_esgoto`, ou `Eco_total`); e há a coluna "De esgoto faturadas na base no mês previsto". O CSV traz essa conta em `ECONOMIAS_COMPARATIVO`. O botão "⬇ Baixar comparativo" (`exportListas()`) gera um CSV com uma linha por matrícula das listas, inclusive as que não estão na base. Na base sintética da v1.18 com as listas de `gerar_lista_teste.py`: jul/26 225 matrículas (113 no mês, 40 antes, 16 depois, 15 já faturavam, 26 ainda não, 15 fora da base) e 351 economias (175, 63, 29, 23, 46, 15; 252 de esgoto faturadas em jul); set/26 215 matrículas (106, 53, 0, 15, 26, 15) e 328 economias (157, 91, 0, 22, 43, 15; 250).
5. **Cartão "Faturamento de esgoto por mês":** colunas empilhadas entre o que já existia (`#BCD0E1`) e as economias novas (marinho), de dez/25 a set/26, com o total em reais em cima. A tabela alinhada traz existente, novas, total, participação das novas e economias com esgoto faturadas.
6. **Tabelas Por cidade e Por sub-categoria:**
   - meses, Total 2026 e as que deixaram de faturar (só para conhecimento);
   - na tabela por cidade, o seletor **"Cidades na tabela"** (`st.cidTab`, mesmo componente dos filtros) escolhe as linhas mostradas; o Total soma só as cidades escolhidas e os indicadores não mudam;
   - um seletor Economias / Faturamento (R$), que fica no cartão de cidade e vale para as duas;
   - ordenação ao clicar nos títulos.
7. **Rodapé** com a origem da base, as linhas desconsideradas, as listas de comparação (fora dos totais) e a regra de medição.

### Consolidado

Uma linha por matrícula. As colunas cadastrais, "Esgoto em 2026" e "1º mês faturando esgoto" (`pri[m]`, v1.19, pedido do usuário; "–" se nunca faturou) ficam fixas, seguidas das 8 colunas por referência: `ULTIMO_CONTRATO, COD_GRUPO, TIPO_FATURAMENTO, Fat. água, Fat. esgoto, Eco. água, Eco. esgoto, Eco. total`.

- **Busca:** por matrícula ou nome.
- **Filtro de movimento:**
  - passou a faturar esgoto em 2026: as mesmas ligações do Resumo (`ligMes > 0`);
  - passou a faturar esgoto num mês: `ligMes` igual ao mês escolhido, igual à linha do tempo;
  - deixou de faturar em algum mês;
  - deixou de pagar num mês específico (troca de tipo);
  - divergentes;
  - aumentou, reduziu ou sem mudança.
- **Filtro "Lista virar"** (aparece quando há listas): todas da lista na base ou uma situação do comparativo.
- **Ordenação:** por matrícula, maior aumento ou maior redução.
- **Colunas visíveis:** escolhidas por chips.
- **Paginação:** 100 por página.
- **Destaques:** a troca de tipo fica destacada no mês (tint para entrada, laranja-claro para saída), e as economias divergentes ficam em amarelo, com o motivo no `title`.
- **Aviso de divergências** acima da contagem, quando houver.
- **Exportação CSV:** separador `;`, BOM, vírgula decimal, mais as colunas `MES_PASSOU_A_FATURAR_ESGOTO` (`ligMes`), `ECONOMIAS_NOVAS_2026` (`ecoNov`), `MESES_TROCA_PARA_ESGOTO`, `MESES_DEIXOU_DE_PAGAR` e `MESES_COM_DIVERGENCIA`. Com o filtro "Passou a faturar esgoto em 2026", a soma de `ECONOMIAS_NOVAS_2026` é igual às economias novas do Resumo.

## Preferências do usuário

- Quer ver **valores exatos** sobre as colunas dos gráficos, sem abreviação como "mil" nos rótulos. Só o eixo usa abreviação.
- Quer a **tabela compacta alinhada embaixo do gráfico** e também a **linha do tempo** em cartões, que voltou na v1.2.
- O que o Resumo precisa responder logo de cara: **entradas de economias por mês e total do ano** e **faturamento de esgoto das novas economias e do total**.
- Não pediu ranking de cidades, comparação com meta nem destaques automáticos. Pergunte antes de incluir.

## Pendências e ideias em aberto

- **Base real de água:** ainda não chegou (o usuário vai mandar para análise quando tiver). Quando chegar, conferir os números com ele e a dúvida abaixo.

- **Testes automatizados:** ainda não existem testes nem CI de interface. A validação foi feita com Playwright e Chromium sobre a base sintética, comparando com `tests/conferir_totais.py`.

## Como validar uma mudança

```bash
python tests/gerar_base_teste.py 3000 base_teste.xlsx     # gera a base sintética (requer openpyxl)
python tests/conferir_totais.py base_teste.xlsx           # números de referência
python tests/conferir_totais.py --agua base_agua.xlsx     # painel Água (base de água de teste = base de esgoto com as colunas trocadas)
python tests/gerar_lista_teste.py base_teste.xlsx 2026-07 "Julho - Virar para Agua e Esgoto.xlsx"
python tests/conferir_totais.py base_teste.xlsx "Julho - Virar para Agua e Esgoto.xlsx"   # comparativo
# no teste com Playwright, use nomes de arquivo sem acento: o setInputFiles daqui descarta arquivos com acento no nome
# abra o index.html no Chrome/Edge, carregue base_teste.xlsx e compare com a saída acima
```

Valores de referência com a base sintética padrão (3000 matrículas, semente 7). Desde a v1.2 o gerador inclui ligações com AGUA E ESGOTO e economias de esgoto zeradas em mar/26 e abr/26 (1 a cada 37 matrículas); desde a v1.18, trocas de titularidade (1 a cada 41 matrículas só com o contrato anterior, NÃO, de dez/25 a fev/26), com 572 linhas repetidas no mesmo mês descartadas. Com o filtro antigo (só SIM) essa base daria 150 matrículas na base e 157 matrículas novas na base, em vez de 154 e 142:

Base em dez/25: **154** matrículas e **245** economias faturando esgoto. **2.430** economias novas faturando (2.183 já existiam na base + 247 de matrículas novas), **1.516** matrículas novas faturando (1.374 já existiam na base + 142 novas), faturamento das novas em set/26 de **R$ 247.441**, no ano de **R$ 1.402.791**, economias que deixaram de faturar **536** e que voltaram a faturar **25**.

Nunca suba arquivos `.xlsx` ou `.csv` para o repositório: o `.gitignore` já bloqueia, e os dados reais têm nomes de clientes.
