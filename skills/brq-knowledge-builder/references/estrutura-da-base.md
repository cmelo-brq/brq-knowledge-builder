# Estrutura da base de conhecimento — o contrato

Este documento define **exatamente** como a base é gerada. Outros chats do Claude, outras skills e
pessoas vão consultar a base para tirar relatórios, montar apresentações e responder perguntas: a
estrutura precisa ser sempre a mesma. Não invente arquivos, não renomeie seções, não mude o esquema de
IDs. Se um tema não aparece nas fontes, o arquivo existe mesmo assim e diz isso explicitamente.

Versão do contrato: **1.0** (vai no frontmatter de todo arquivo como `kb_versao`).

**Divisão do trabalho.** O conteúdo literal das fontes é guardado pelo script (`kb.py extrair`), sem
perda e com SHA-256: texto em `fontes/integral/`, tabelas completas em `fontes/tabelas/`, páginas sem texto
em `fontes/paginas/`, imagens em `midia/`. Os arquivos `.md` escritos pelo Claude são o **índice** desse
conteúdo (resumos, temas, registros, conflitos, com citação) e **não** repetem o texto das fontes.

---

## 1. Princípio: extrair, nunca criar

A base é um **espelho organizado** do que está nas fontes. Ela funciona como um banco de dados
temporário: guarda o que existe, do jeito que existe, com a origem de cada informação.

| Pode | Não pode |
|---|---|
| Transcrever, organizar por tema, agrupar, indexar | Concluir, recomendar, opinar, avaliar |
| Reescrever com outras palavras **sem mudar o sentido**, citando a fonte | Deduzir o que a fonte não diz ("provavelmente", "isso indica que") |
| Copiar números, datas e nomes **exatamente** como estão | Calcular totais, médias, variações, percentuais que a fonte não traz |
| Registrar que duas fontes dizem coisas diferentes | Escolher qual das duas está certa |
| Dizer que algo está ilegível, ambíguo ou ausente | Completar lacunas, corrigir "erros" da fonte |
| Transcrever um diagrama legível para Mermaid | Desenhar diagramas que não existem nas fontes |

Se a fonte tem um erro evidente (soma errada, data impossível), transcreva como está e anote
`[assim na fonte]`. Quem consulta a base decide o que fazer.

---

## 2. Nome, local e versões

### 2.1 Nome da base
`kb-<nome>`, em minúsculas, sem espaços nem acentos, palavras separadas por hífen
(ex.: `kb-projeto-atlas`, `kb-cliente-acme-2026`). O nome é definido pelo usuário. Se ele não disser,
proponha a partir do nome da pasta de origem e confirme.

O identificador completo de uma versão é `kb-<nome>@vNNN` (ex.: `kb-projeto-atlas@v003`). Use-o
sempre que citar a base em outro lugar (relatório, apresentação, resposta).

### 2.2 Local
A pasta `kb-<nome>/` fica **fora** da pasta de origem (ao lado dela, por padrão), para não ser lida de
novo como fonte. Para origem no SharePoint, o padrão é `~/kb-workspace/kb-<nome>/`. Outro local só se
o usuário indicar, sempre com o nome `kb-<nome>`.

### 2.3 Versões imutáveis
```
kb-<nome>/
├── VERSOES.md              registro legível de todas as versões (só cresce)
├── versoes.json            registro de máquina (só cresce); campo "atual" aponta a última selada
├── v001/                   versão selada: completa, somente leitura, nunca mais alterada
├── v002/                   outra versão selada, também completa (não é um "delta")
└── _rascunho-v003/         versão em construção; vira v003 ao ser selada
```

Regras:
1. **Uma versão selada nunca é alterada.** Nem para corrigir um erro de digitação. Toda correção,
   inclusão ou remoção gera uma nova versão.
2. Cada versão é **completa**: quem abre `v003/` tem toda a base, sem precisar das anteriores.
3. Versões são numeradas em sequência, com 3 dígitos, sem pular (`v001`, `v002`…).
4. Só pode existir **um** rascunho por vez.
5. O selo (`SELO.json` + `_apoio/manifesto.json`) guarda o SHA-256 de cada arquivo. `kb.py verificar`
   confirma que nada foi alterado depois do selo.
6. Uma nova versão começa como **cópia da anterior**; só o que mudou nas fontes é refeito. Os IDs de
   itens que continuam existindo **não mudam** entre versões.

---

## 3. Conteúdo de uma versão

```
vNNN/
├── 00-LEIA-PRIMEIRO.md          porta de entrada: o que a base cobre e como consultá-la
├── 01-fontes.md                 catálogo de todas as fontes (FNT-xxx) e o que mudou nesta versão
├── 02-temas.md                  lista dos temas (TEM-xxx) com resumo factual de cada um
├── 03-entidades.md              pessoas (por papel), organizações, áreas, sistemas, produtos, projetos, locais (ENT)
├── 04-glossario.md              termos, siglas e definições encontrados nas fontes (TER)
├── 05-numeros.md                todo valor numérico relevante, com unidade, data-base e escopo (NUM)
├── 06-cronologia.md             eventos, prazos e marcos datados (EVT)
├── 07-tabelas.md                catálogo das tabelas extraídas para Excel (TAB)
├── 08-imagens-e-diagramas.md    imagens com conteúdo (IMG) e diagramas (DGR): descrição do que se vê e transcrição
├── 09-conflitos.md              pontos em que as fontes se contradizem (CNF), lado a lado
├── 10-bases-importadas.md       bases do Software X-Ray ou outras bases kb encontradas na origem (BXI)
├── 99-cobertura.md              gerado pelo script: fontes cobertas, pendências, imagens não descritas e lacunas (LAC)
├── fontes/
│   ├── integral/FNT-001.txt     gerado pelo script: texto literal completo de cada fonte (para citação literal)
│   ├── tabelas/FNT-001/*.csv    gerado pelo script: cada tabela da fonte, completa
│   ├── paginas/FNT-001/p-NNN.png  gerado pelo script: páginas de PDF sem texto (escaneadas)
│   └── FNT-001-<slug>.md        só quando há o que o script não guardou como texto: transcrição dessa parte
├── temas/
│   └── TEM-001-<slug>.md        índice de um assunto: resumo e onde está cada parte nas fontes, com citação
├── dados/
│   ├── TAB-001-<slug>.xlsx      uma tabela por arquivo: aba "dados" + aba "_origem"
│   └── registros.xlsx           gerado pelo script: fontes, entidades, glossário, números, cronologia… em abas
├── midia/
│   ├── IMG-001-<...>.png        imagens originais extraídas das fontes (sem duplicatas)
│   └── DGR-001-<slug>.svg       diagramas vetoriais vindos das fontes (quando houver)
├── importadas/
│   └── <nome-da-base>/          cópia integral de cada base importada (Software X-Ray ou outra kb), sem reescrever
├── _apoio/                    arquivos de máquina
│   ├── inventario.json          todas as fontes, com hash e situação (nova, alterada…)
│   ├── extracao.json            extração de cada fonte: SHA-256 do que foi guardado e o que faltou guardar
│   ├── midia.json               imagens por hash → IMG-xxx (mantém IDs entre versões)
│   ├── indice.json              todos os IDs da base: tipo, título, arquivo, fontes
│   └── manifesto.json           gerado no selo: SHA-256 de cada arquivo
└── SELO.json                    gerado no selo: versão, data, hash do manifesto, versão anterior
```

Durante o rascunho existe também `_trabalho/` (renderizações sob demanda, mosaicos, arquivos
descompactados). Ela é apagada no selo; nada que a base precise fica nela.

**Garantia de não perda.** O `kb.py cobertura` (e o `selar`, que o executa) só deixa selar se:
1. todo arquivo guardado pelo script existe e tem o mesmo SHA-256 da extração;
2. toda imagem em `midia/` existe e tem o SHA-256 registrado em `_apoio/midia.json`;
3. toda base importada está completa em `importadas/`;
4. toda fonte cujo conteúdo o script não conseguiu guardar (extração falhou ou parcial, página sem texto
   que não pôde virar imagem, arquivo sem conteúdo reconhecido) tem a transcrição dessa parte em
   `fontes/FNT-xxx-<slug>.md` ou uma lacuna `LAC` declarada.

Os modelos de cada arquivo estão em `references/modelos/`. Seções sem conteúdo ficam com a frase
"Não encontrado nas fontes desta versão."

---

## 4. Frontmatter obrigatório

Todo `.md` da base começa com:

```yaml
---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "v003"
documento: "05-numeros"             # nome do arquivo sem .md
titulo: "Números e indicadores"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001", "FNT-004"]       # fontes usadas neste arquivo (ou "todas")
ids: ["NUM-001..NUM-084"]            # IDs DEFINIDOS neste arquivo; lista ou faixas "A..B"
resumo: "Uma frase dizendo o que este arquivo contém."
---
```

A **primeira linha** do corpo repete o contexto em texto: "Números e indicadores encontrados nas fontes
da base **kb-projeto-atlas@v003**." Assim um trecho isolado continua compreensível.

---

## 5. Esquema de IDs

IDs têm 3 dígitos (4 se passar de 999) e são definidos num único arquivo "dono". O ID é definido na
**primeira coluna** de uma tabela do arquivo dono cujo cabeçalho começa por `ID` (`| ID | Nome | ...`
→ `| ENT-004 | ... |`), ou no título dos arquivos de detalhe (`# FNT-004 — ...`, `# TEM-002 — ...`).
Tabelas auxiliares (relações, referências) não começam pela coluna `ID`.

| Prefixo | O que identifica | Arquivo dono |
|---|---|---|
| `FNT-` | Fonte (arquivo, página do SharePoint, e-mail, item dentro de um .zip) | `01-fontes` (+ `fontes/FNT-xxx-*.md`, quando houver) |
| `TEM-` | Tema / assunto | `02-temas` (+ `temas/TEM-xxx-*.md`) |
| `ENT-` | Entidade: pessoa (papel), organização, área, sistema, produto, projeto, local | `03-entidades` |
| `TER-` | Termo, sigla ou definição | `04-glossario` |
| `NUM-` | Número ou indicador | `05-numeros` |
| `EVT-` | Evento, prazo ou marco datado | `06-cronologia` |
| `TAB-` | Tabela extraída para Excel | `07-tabelas` (+ `dados/TAB-xxx-*.xlsx`) |
| `IMG-` | Imagem extraída (o arquivo e o ID são do script; a descrição, quando houver, fica em 08) | `08-imagens-e-diagramas` (+ `midia/`) |
| `DGR-` | Diagrama transcrito (Mermaid ou SVG) | `08-imagens-e-diagramas` |
| `CNF-` | Conflito entre fontes | `09-conflitos` |
| `BXI-` | Base importada (Software X-Ray ou outra kb) | `10-bases-importadas` (+ `importadas/`) |
| `LAC-` | Lacuna: algo que não pôde ser lido | `99-cobertura` (seção "Lacunas declaradas") |

Os IDs `FNT` e `IMG` são atribuídos pelo script (estáveis entre versões). Os demais, por você: ao
criar uma nova versão, continue a numeração da anterior e reaproveite o ID de tudo o que continua.

Ao citar um ID fora do arquivo dono, escreva o ID e o nome: `ENT-004 (Diretoria Financeira)`.

---

## 6. Citação de fonte (obrigatória)

Toda informação tem a origem entre colchetes, o mais precisa possível:

| Tipo de fonte | Formato |
|---|---|
| Texto com seções | `[FNT-004 §3.2]` ou `[FNT-004 "Escopo do projeto"]` |
| PDF | `[FNT-007 p.12]` |
| Apresentação | `[FNT-010 slide 5]` (notas: `slide 5, notas`) |
| Planilha | `[FNT-003 aba "Vendas" B4:F20]` |
| E-mail | `[FNT-021 e-mail de 2026-03-04]` |
| Imagem | `[FNT-015]` ou `[IMG-008]` |
| Base importada | `[BXI-001 RN-012]` (o ID dentro da base importada) |

Várias fontes dizendo a mesma coisa: `[FNT-004 p.2; FNT-010 slide 3]`.

---

## 7. Formatos

Use o formato mais simples que guarda a informação sem perda:

| Informação | Formato |
|---|---|
| Texto, listas, definições, descrições | Markdown |
| Dados tabulares (linhas × colunas) | CSV completo em `fontes/tabelas/` (sempre, pelo script); Excel `.xlsx` em `dados/` (via `kb.py tabela`) para as tabelas que alimentam relatórios; no Markdown, só o catálogo e tabelas pequenas (até ~15 linhas) |
| Fluxos, organogramas, sequências, estados, relações que estão desenhados nas fontes | Mermaid dentro do Markdown (` ```mermaid `) |
| Imagem original | arquivo original em `midia/` (sempre, pelo script) + descrição em `08` quando o conteúdo só existe na imagem |
| Desenho vetorial que veio como vetor (SVG, Visio, draw.io) ou que o Mermaid não representa | `.svg` em `midia/`, fiel ao original |
| Dados para máquina (índices, inventário, manifesto) | JSON em `_apoio/` |

Mermaid e SVG **só transcrevem** o que está desenhado na fonte, com os mesmos rótulos. Nunca crie um
diagrama a partir de texto corrido.

---

## 8. Regras de escrita

### 8.1 Fidelidade
- Números, valores monetários, datas, percentuais, nomes próprios e códigos: **exatamente** como na
  fonte, com unidade, moeda e data-base. `R$ 1,2 mi (2025, valor previsto)` e não `R$ 1.200.000`.
- Frases importantes (definições, compromissos, metas, requisitos, cláusulas) entre aspas, literais.
- Trecho ilegível: `[ilegível]`. Trecho ambíguo: transcreva e anote `[ambíguo na fonte]`.

### 8.2 Tudo, sem filtro de importância
Toda informação das fontes está na base: o literal completo no que o script guardou (`fontes/integral/`,
`fontes/tabelas/`, `fontes/paginas/`, `midia/`), o índice nos `.md`. Nada é descartado por parecer
irrelevante. O índice (temas e registros) cobre todos os assuntos, entidades, números e datas das
fontes, mas aponta para o literal em vez de copiá-lo. Exceções, sempre listadas em `99-cobertura`:
arquivos temporários (`~$*`, `Thumbs.db`) e imagens não descritas (que continuam guardadas em `midia/`).

### 8.3 Ausência é informação
Diga explicitamente o que **não** está nas fontes: "Nenhuma fonte informa o orçamento de 2027.",
"Não há data de conclusão para EVT-014." Quem consulta não tem as fontes: se a base não diz, ele não sabe.

### 8.4 Conflitos
Quando duas fontes divergem, registre as duas versões em `09-conflitos.md` (CNF), com datas e
citações, e cite o CNF onde a informação aparece. Não escolha uma.

### 8.5 Dados sensíveis
Nomes e cargos de pessoas citadas nas fontes ficam (são parte do conteúdo). **Mascare** senhas,
tokens, chaves, CPF/RG, dados bancários e de saúde: só os 4 primeiros caracteres + `****`
e o local (`token de API (ab12****) em [FNT-009 p.3]`).

### 8.6 Arquivos autossuficientes
- Frontmatter + primeira linha de contexto em todo arquivo.
- Cada seção `##` compreensível sozinha.
- Arquivo com mais de ~1.500 linhas: divida mantendo o prefixo (`temas/TEM-007-orcamento-parte-2.md`)
  e liste as partes no `00-LEIA-PRIMEIRO`.
- Nunca edite os arquivos gerados pelo script (`fontes/integral/`, `fontes/tabelas/`, `fontes/paginas/`,
  `midia/IMG-*`): o `cobertura` confere o SHA-256 de cada um.

### 8.7 Idioma
Português do Brasil para a estrutura (títulos, rótulos). O conteúdo transcrito fica no idioma original
da fonte; se for outro idioma, não traduza o literal (pode acrescentar uma tradução marcada como tal).
