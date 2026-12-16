# Estrutura da base de conhecimento — o contrato

Este documento define **exatamente** como a base é gerada. Outros chats do Claude, outras skills e
pessoas vão consultar a base para tirar relatórios, montar apresentações e responder perguntas: a
estrutura precisa ser sempre a mesma. Não invente arquivos, não renomeie seções, não mude o esquema de IDs.

Versão do contrato: **1.1** (vai no frontmatter de todo arquivo como `kb_versao`).

**Divisão do trabalho.** Quase toda a base é gerada pelo script (`kb.py extrair`), sem gastar token: cada
documento vira um `.md` literal em `fontes/`, e os catálogos (`00`, `01`, `07`, `08`, `10`) e a cobertura
(`99`) são montados a partir dele. O Claude escreve só o `02-temas.md` (visão geral e mapa dos assuntos), a
partir do sumário que o script prepara, e declara as lacunas do que não pôde ser lido.

---

## 1. Princípio: extrair, nunca criar

A base é um **espelho organizado** do que está nas fontes: guarda o que existe, do jeito que existe, com a
origem de cada informação.

| Pode | Não pode |
|---|---|
| Converter, organizar, agrupar, indexar | Concluir, recomendar, opinar, avaliar |
| Resumir **sem mudar o sentido**, citando a fonte | Deduzir o que a fonte não diz ("provavelmente", "isso indica que") |
| Copiar números, datas e nomes **exatamente** como estão | Calcular totais, médias, variações, percentuais que a fonte não traz |
| Registrar que duas fontes dizem coisas diferentes | Escolher qual das duas está certa |
| Converter para Mermaid um diagrama que tem estrutura no arquivo | Desenhar diagramas que não existem nas fontes |

---

## 2. Nome, local e versões

### 2.1 Nome da base
`kb-<nome>`, em minúsculas, sem espaços nem acentos, palavras separadas por hífen (ex.: `kb-projeto-atlas`).
O nome é definido pelo usuário. Se ele não disser, proponha a partir do nome da pasta de origem e confirme.
O identificador de uma versão é `kb-<nome>@vNNN` (ex.: `kb-projeto-atlas@v003`).

### 2.2 Local
A pasta `kb-<nome>/` fica **fora** da pasta de origem (ao lado dela, por padrão). Para origem no
SharePoint, o padrão é `~/kb-workspace/kb-<nome>/`.

### 2.3 Versões imutáveis
```
kb-<nome>/
├── VERSOES.md              registro legível de todas as versões (só cresce)
├── versoes.json            registro de máquina; campo "atual" aponta a última selada
├── v001/                   versão selada: completa, somente leitura, nunca mais alterada
├── v002/                   outra versão selada, também completa (não é um "delta")
└── _rascunho-v003/         versão em construção; vira v003 ao ser selada
```

1. **Uma versão selada nunca é alterada.** Toda correção, inclusão ou remoção gera uma nova versão.
2. Cada versão é **completa**: quem abre `v003/` tem toda a base, sem precisar das anteriores.
3. Só pode existir **um** rascunho por vez.
4. O selo (`SELO.json` + `_apoio/manifesto.json`) guarda o SHA-256 de cada arquivo; `kb.py verificar`
   confirma que nada foi alterado depois do selo.
5. Uma nova versão começa como **cópia da anterior**; o script reconverte só o que mudou. Os IDs de
   tudo o que continua existindo **não mudam**. Uma base feita por uma versão do Builder anterior à 1.2
   (contrato 1.0, com `fontes/integral/`) começa a próxima versão do zero, mantendo os IDs das fontes.

---

## 3. Conteúdo de uma versão

```
vNNN/
├── 00-LEIA-PRIMEIRO.md          [script] porta de entrada: o que a base contém e como consultar
├── 01-fontes.md                 [script] catálogo das fontes (FNT), com link para o .md de cada uma e o que mudou
├── 02-temas.md                  [Claude] visão geral e mapa dos assuntos (TEM), com links para as fontes
├── 07-tabelas.md                [script] catálogo das tabelas (CSV completos) e das tabelas em Excel (TAB)
├── 08-imagens-e-diagramas.md    [script] diagramas em Mermaid (DGR) e imagens (IMG)
├── 10-bases-importadas.md       [script] bases do Software X-Ray ou outras bases kb encontradas na origem (BXI)
├── 99-cobertura.md              [script] fontes, pendências e lacunas declaradas (LAC, escritas pelo Claude)
├── fontes/
│   ├── FNT-001-<nome>.md        [script] o documento convertido em Markdown, literal
│   ├── tabelas/FNT-001/*.csv    [script] cada tabela do documento, completa
│   └── paginas/FNT-001/p-NNN.png  [script] páginas de PDF sem texto (escaneadas)
├── midia/IMG-001-<...>.png      [script] imagens das fontes (sem duplicatas)
├── dados/
│   ├── TAB-001-<slug>.xlsx      [opcional] tabela em Excel gerada com `kb.py tabela`
│   └── registros.xlsx           [script] as tabelas com ID dos .md, em abas
├── importadas/<nome>/           [script] cópia integral de cada base importada
├── _apoio/                      [script] inventario, extracao, midia, diagramas, indice e manifesto (JSON)
└── SELO.json                    [script] gerado no selo
```

**Opcionais** (só quando o usuário pedir uma base mais detalhada): `03-entidades.md` (ENT),
`04-glossario.md` (TER), `05-numeros.md` (NUM), `06-cronologia.md` (EVT), `09-conflitos.md` (CNF) e
`temas/TEM-xxx-*.md`. Se existirem, seguem os modelos em `references/modelos/` e são validados pelo
`cobertura`; se não existirem, a base continua completa.

Durante o rascunho existe também `_trabalho/` (sumário para o Claude, renderizações, arquivos
descompactados). Ela é apagada no selo.

### 3.1 O `.md` de cada fonte
Gerado pelo script, com frontmatter, título `# FNT-004 — <arquivo>` e uma linha com caminho, tipo,
tamanho, data e SHA-256 do original. O corpo é o conteúdo literal, na ordem do documento:
- títulos do Word viram `##`/`###`; listas viram `-`; cada slide vira `## Slide n — título`, com as notas
  em `### Notas do slide n`; cada aba vira `## Aba "nome"`; cada página de PDF vira `## Página n`;
- tabelas viram tabelas Markdown (até 400 linhas; o CSV completo é linkado);
- imagens aparecem no lugar onde estavam, como `![IMG-003](../midia/IMG-003-...)`;
- diagramas com estrutura no arquivo (draw.io, Visio, formas ligadas por conectores e SmartArt do
  PowerPoint) viram um bloco ` ```mermaid ` com os mesmos rótulos, identificado como `DGR-xxx`;
- páginas escaneadas aparecem como imagem (`fontes/paginas/`); o texto delas não é transcrito.

### 3.2 Garantia de não perda
O `kb.py cobertura` (e o `selar`, que o executa) só deixa selar se:
1. todo arquivo gerado pelo script para as fontes (`.md`, CSV, páginas) existe e tem o SHA-256 da extração;
2. toda imagem em `midia/` existe e tem o SHA-256 registrado em `_apoio/midia.json`;
3. toda base importada está completa em `importadas/`;
4. toda fonte cujo conteúdo o script não conseguiu guardar (extração falhou ou parcial, página sem texto
   que não virou imagem, arquivo sem conteúdo reconhecido) tem uma lacuna `LAC` declarada.

**Nunca edite os arquivos gerados pelo script.** Se algo precisa mudar, rode o `kb.py` de novo.

---

## 4. Frontmatter obrigatório

Todo `.md` da base começa com:

```yaml
---
kb_versao: "1.1"
base: "kb-<nome>"
versao: "v003"
documento: "02-temas"                # nome do arquivo sem .md
titulo: "Temas"
gerado_em: "AAAA-MM-DD"
fontes: "todas"                      # ou ["FNT-001", "FNT-004"]
ids: ["TEM-001", "TEM-002"]          # IDs DEFINIDOS neste arquivo
resumo: "Uma frase dizendo o que este arquivo contém."
---
```

A **primeira linha** do corpo repete o contexto: "Visão geral e temas da base **kb-projeto-atlas@v003**."

---

## 5. Esquema de IDs

IDs têm 3 dígitos (4 se passar de 999) e são definidos num único arquivo "dono", na **primeira coluna** de
uma tabela cujo cabeçalho começa por `ID`, ou no título dos arquivos de detalhe (`# FNT-004 — ...`).

| Prefixo | O que identifica | Arquivo dono | Quem atribui |
|---|---|---|---|
| `FNT-` | Fonte (arquivo, página do SharePoint, e-mail, item dentro de um .zip) | `01-fontes` (+ `fontes/FNT-xxx-*.md`) | script |
| `TEM-` | Tema / assunto | `02-temas` (+ `temas/TEM-xxx-*.md`, opcional) | Claude |
| `TAB-` | Tabela em Excel | `07-tabelas` (+ `dados/TAB-xxx-*.xlsx`) | Claude, com `kb.py tabela` |
| `IMG-` | Imagem extraída | `08-imagens-e-diagramas` (+ `midia/`) | script |
| `DGR-` | Diagrama convertido em Mermaid | `08-imagens-e-diagramas` (bloco no `.md` da fonte) | script |
| `BXI-` | Base importada | `10-bases-importadas` (+ `importadas/`) | script |
| `LAC-` | Lacuna: algo que não pôde ser lido | `99-cobertura` (seção "Lacunas declaradas") | Claude |
| `ENT-` `TER-` `NUM-` `EVT-` `CNF-` | Entidade, termo, número, evento, conflito | `03` a `06`, `09` (opcionais) | Claude |

Os IDs do script são estáveis entre versões. Os do Claude continuam a numeração da versão anterior.

---

## 6. Citação de fonte

Toda informação escrita pelo Claude tem a origem entre colchetes, o mais precisa possível:
`[FNT-004 "Escopo"]`, `[FNT-007 p.12]`, `[FNT-010 slide 5]`, `[FNT-003 aba "Vendas"]`,
`[FNT-021 e-mail de 2026-03-04]`, `[DGR-002]`, `[BXI-001 RN-012]`. Sempre que possível, com link para o
`.md` da fonte: `[FNT-004 "Escopo"](fontes/FNT-004-plano.md)`.

---

## 7. Regras de escrita (para o que o Claude escreve)

- Números, datas, nomes e códigos **exatamente** como na fonte.
- Nada de conclusões, recomendações ou cálculos que a fonte não traz.
- Fontes que divergem: as duas versões, lado a lado, com citação.
- Ausências ditas explicitamente quando importam ("Nenhuma fonte informa o orçamento de 2027.").
- Dados sensíveis (senhas, tokens, CPF, dados bancários e de saúde) mascarados no que o Claude escreve:
  4 primeiros caracteres + `****`. O `.md` da fonte é literal e não é mascarado: avise o usuário quando
  houver dado sensível nas fontes.
- Português do Brasil para a estrutura; o conteúdo citado fica no idioma original.
