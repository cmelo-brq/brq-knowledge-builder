---
name: brq-knowledge-builder
description: BRQ Knowledge Builder. Lê tudo o que há numa pasta local ou do SharePoint (Word, Excel, PowerPoint, PDF, e-mails, imagens, diagramas, .zip, subpastas e bases do Software X-Ray) e gera uma base de conhecimento completa, versionada e imutável (pasta kb-nome, versões v001, v002…) em Markdown, Excel, JSON, Mermaid e SVG, sem criar nem deduzir nada. A base serve para depois tirar relatórios, montar apresentações e responder perguntas. Use quando o usuário pedir para "gerar a base de conhecimento", "montar uma base", "consolidar os documentos", "ler a pasta toda", "indexar o SharePoint" ou "gerar uma nova versão da base". Also triggers on "knowledge base from folder", "knowledge base", "knowledge builder".
---

# BRQ Knowledge Builder

Transforma **todo** o conteúdo de uma pasta (local ou SharePoint, com subpastas) numa **base de
conhecimento** para o Claude: organizada, com a fonte de cada informação, versionada e imutável.

**Para que serve:** depois, alguém com acesso à base (um chat do Claude, outra skill, uma pessoa)
tira relatórios, monta apresentações ou faz perguntas **sem abrir as fontes**.

**Divisão do trabalho (é o que mantém a skill rápida e barata):**
- **O script guarda tudo, sem perda.** O `kb.py extrair` guarda de forma permanente o texto literal de
  cada fonte (`fontes/integral/`), todas as tabelas completas em CSV (`fontes/tabelas/`), as páginas sem
  texto como imagem (`fontes/paginas/`) e as imagens (`midia/`), com o SHA-256 de cada arquivo. O
  `cobertura` e o `selar` bloqueiam se algo sumiu, foi alterado ou não pôde ser guardado sem transcrição
  ou lacuna declarada. Isso não gasta token.
- **Você monta o índice, sem reescrever as fontes.** Leia cada fonte **uma vez** e escreva só o que um
  script não faz: resumo curto de cada fonte, temas (como índice que aponta para os trechos), entidades,
  termos, números, datas e conflitos, sempre com citação. Nunca copie o conteúdo das fontes para a base:
  ele já está no integral.

**O que esta skill NÃO faz:** não cria, não deduz, não conclui, não calcula, não recomenda.

**Família de skills BRQ:** irmã do **BRQ Software X-Ray** (lê código e gera `xray-<projeto>`). As duas
bases seguem a mesma filosofia (só fatos, com fonte, estrutura fixa). Uma base do Software X-Ray (pasta ou
.zip) encontrada na origem entra inteira na base de documentos.

**A origem nunca é alterada.** A skill só lê a pasta de origem e cria a base em outro lugar.

Antes de começar, leia `references/estrutura-da-base.md` (o contrato da base). Arquivos de apoio
(caminhos relativos à pasta desta skill):
- `references/estrutura-da-base.md` — nome, versões, arquivos, IDs, citação e regras (**obrigatório**)
- `references/modelos/` — modelo de cada arquivo da base; abra só o modelo do arquivo que for escrever
- `references/leitura-de-formatos.md` — o que fazer quando a extração automática não basta
- `scripts/kb.py` — inventário, extração com garantia de não perda, tabelas Excel, índice, cobertura, selo e verificação

Requisitos: Python 3.8+ e `pip install openpyxl pypdf` (no Windows o Python pode ser `py`).
Recomendado: Poppler (`pdftoppm`) ou `pip install pypdfium2`, para guardar páginas escaneadas como imagem.
Opcionais: `pip install extract-msg` (e-mails .msg), LibreOffice (`.doc/.xls/.ppt` e renderizar slides).

**Rode tudo no computador onde estão os documentos** (Claude Code ou app desktop com acesso à pasta). Se a
sessão não tiver terminal nesse computador, avise o usuário antes: copiar arquivo por arquivo para a nuvem
e de volta é lento e caro.

---

## Fase 0 — Obter os documentos

1. **Nome da base:** `kb-<nome>` (minúsculas, hífens). Se o usuário não deu, proponha a partir da pasta
   de origem e confirme antes de criar. Se a base já existe, esta execução gera a **próxima versão**.
2. **Origem:**
   - **Pasta local:** use como está. **Não altere nada na origem.**
   - **SharePoint / OneDrive / Teams:** na ordem de preferência:
     a) a biblioteca sincronizada no computador pelo OneDrive → use o caminho local. Arquivos "somente
        online" são baixados ao serem lidos: avise o usuário se a pasta for grande;
     b) um conector do Microsoft 365/SharePoint disponível na sessão → baixe a pasta para
        `~/kb-workspace/_origem-<nome>/`, mantendo a estrutura. Páginas do site (.aspx) viram `.html`.
        Guarde a URL para `--origem-url`;
     c) nenhum dos dois → peça ao usuário para sincronizar a biblioteca ou exportar a pasta (.zip).
3. **Destino:** `kb-<nome>/` **fora** da origem — por padrão ao lado dela; para SharePoint,
   `~/kb-workspace/kb-<nome>/`. Outro local só se o usuário indicar.

## Fase 1 — Inventário

```
python "<pasta-da-skill>/scripts/kb.py" iniciar "<origem>" --base "<destino>/kb-<nome>" [--origem-url "<URL>"]
```

- Cria o rascunho `_rascunho-vNNN`. Se já há versão selada, o rascunho começa como cópia da anterior e o
  inventário compara as fontes: `nova`, `alterada`, `inalterada`, `movida`, `removida`.
  `--do-zero` refaz tudo (use só se o usuário pedir).
- Abre subpastas, `.zip` e anexos de e-mail (cada item vira uma fonte própria `arquivo.zip!/item`), ignora
  temporários e detecta bases do Software X-Ray ou outras bases kb (cada uma vira uma fonte só).
- Atribui os IDs `FNT-xxx`, estáveis entre versões.

## Fase 2 — Extração (o script guarda tudo)

```
python "<pasta-da-skill>/scripts/kb.py" extrair --base "<base>"
```

Para cada fonte nova ou alterada, guarda de forma permanente:
- `fontes/integral/FNT-xxx.txt` — texto literal completo, com `[TABELA n]`, `[IMAGEM IMG-xxx]` e
  `[PÁGINA SEM TEXTO …]` no lugar certo;
- `fontes/tabelas/FNT-xxx/*.csv` — cada tabela completa (abas de Excel, tabelas de Word/PDF/HTML, CSV,
  fórmulas). Tabelas longas aparecem resumidas no integral, que aponta o CSV;
- `fontes/paginas/FNT-xxx/p-NNN.png` — páginas de PDF sem texto (escaneadas);
- `midia/IMG-xxx-*` — cada imagem embutida, sem duplicatas;
- `_apoio/extracao.json` — por fonte: status, SHA-256 de tudo o que foi guardado e `faltas` (o que o
  script **não** conseguiu guardar).

O resumo final lista as fontes com conteúdo não guardado. Só elas exigem ação sua: tente outro meio
(`references/leitura-de-formatos.md`) e transcreva o que faltou em `fontes/FNT-xxx-<slug>.md`
(modelo `FNT-modelo.md`), ou declare uma lacuna `LAC-xxx`. Nunca edite os arquivos que o script guardou:
o `cobertura` confere o SHA-256 de cada um.

## Fase 3 — Leitura (uma passada por fonte)

Para cada fonte nova ou alterada, leia `fontes/integral/FNT-xxx.txt` **uma vez**, até o fim (por partes,
se for grande). Enquanto lê, anote em rascunho de trabalho, não na base:
- um resumo factual de 1 a 3 frases e os assuntos da fonte (vão para `01-fontes.md`);
- os itens dos registros: entidades, termos, números, eventos, conflitos — cada um com a citação.

Não volte a abrir o integral depois para escrever os temas: use as suas anotações.

**Imagens — olhe só quando o conteúdo existe apenas nela:**
- imagem que é a própria fonte (foto, print, diagrama salvo como arquivo);
- páginas escaneadas (`fontes/paginas/`): transcreva o texto em `fontes/FNT-xxx-<slug>.md`. Se forem mais
  de ~30 páginas, pergunte antes ao usuário: as imagens já estão guardadas, e a transcrição pode ficar para
  depois ou se limitar às partes que interessam;
- diagramas, SmartArt e gráficos marcados em `leitura_visual`, quando o texto extraído não basta:
  diagrama legível → Mermaid com os mesmos rótulos (DGR); gráfico → valores legíveis viram NUM.
- **Não olhe** logos, ícones, fotos decorativas nem a imagem de slides cujo texto já está no integral
  (apresentações exportadas em PDF). Essas imagens ficam guardadas em `midia/` sem descrição; o
  `99-cobertura.md` lista todas.

**Base importada (Software X-Ray ou outra kb):** não reescreva. Ela já está copiada em `importadas/`. Leia
só o `00-LEIA-PRIMEIRO` dela, registre como `BXI` em `10-bases-importadas.md` e cite os itens dela como
`[BXI-001 RN-012]`.

**Muitas fontes** (mais de ~80 ou mais de ~1.000 páginas): divida em lotes e use subagentes, se houver.
Dê a cada um só o necessário: a lista de FNT, as seções 5, 6 e 8 do contrato e **faixas de IDs
exclusivas** (ex.: lote 2 usa ENT-200..299, NUM-200..299, EVT-200..299, TER-200..299, CNF-200..299).
Cada subagente devolve só as linhas de `01-fontes`, as linhas dos registros e os assuntos. Você
consolida: a mesma entidade/termo vinda de lotes diferentes vira **uma** linha.

## Fase 4 — Registros e tabelas

Escreva, a partir dos modelos: `03-entidades`, `04-glossario`, `05-numeros`, `06-cronologia`,
`08-imagens-e-diagramas` (só as imagens e diagramas que você descreveu), `09-conflitos`,
`10-bases-importadas`.

As tabelas já estão guardadas completas em `fontes/tabelas/`. Gere Excel (TAB) só para as tabelas de
dados que vão alimentar relatórios (as abas principais das planilhas, tabelas grandes de números):
```
python "<pasta-da-skill>/scripts/kb.py" tabela --base "<base>" --csv "fontes/tabelas/FNT-007/01-aba-custos.csv" \
       --id TAB-001 --titulo "Custos por item" --fonte FNT-007 --local "aba Custos A1:B4"
```

## Fase 5 — Escrever o índice da base

1. `temas/TEM-xxx-*.md` (modelo `TEM-modelo.md`): para cada assunto que aparece nas fontes, um resumo de
   3 a 6 frases com citação e a tabela **onde está nas fontes** (fonte, posição, o que tem ali em uma
   linha), mais os NUM, EVT, TAB, DGR, ENT e CNF do tema e o que as fontes **não** informam. É um índice:
   não copie trechos longos das fontes.
2. `02-temas.md`, `01-fontes.md` (com resumo de cada fonte e "O que mudou nesta versão") e, por último,
   `00-LEIA-PRIMEIRO.md`.

Regras inegociáveis (detalhes no contrato):
- Cada informação com fonte `[FNT-xxx local]`. Números, datas e nomes **exatamente** como na fonte.
- Nada de "provavelmente", conclusões, totais calculados ou correções. Erro da fonte: `[assim na fonte]`.
- Fontes que divergem: as duas versões, lado a lado, num CNF.
- Ausências ditas explicitamente. Dados sensíveis mascarados.
- Frontmatter completo e primeira linha de contexto em todo `.md`.

## Fase 6 — Cobertura, selo e fechamento

1. ```
   python "<pasta-da-skill>/scripts/kb.py" cobertura --base "<base>"
   ```
   Gera `_apoio/indice.json`, `dados/registros.xlsx` e `99-cobertura.md` e lista as **pendências**: arquivo
   guardado pelo script que sumiu ou foi alterado (rode `kb.py extrair --fonte FNT-xxx`), fonte com
   conteúdo não guardado sem transcrição nem LAC, fonte fora de `01-fontes.md`, TAB sem Excel, ID citado e
   não definido, ID duplicado, frontmatter errado, fonte removida ainda citada. Corrija tudo de uma vez e
   rode de novo só para confirmar; não reabra fontes inteiras para isso. O que não puder ser lido vira
   lacuna em "Lacunas declaradas" de `99-cobertura.md` (`| LAC-001 | o que | FNT-xxx | motivo |`) e é
   citado na linha da fonte em `01-fontes.md`.
2. Selar (só funciona sem pendências):
   ```
   python "<pasta-da-skill>/scripts/kb.py" selar --base "<base>" --nota "<o que motivou esta versão>"
   python "<pasta-da-skill>/scripts/kb.py" verificar --base "<base>"
   ```
   O selo apaga `_trabalho/`, grava o manifesto SHA-256 e o `SELO.json`, renomeia para `vNNN`, deixa
   tudo somente leitura e atualiza `versoes.json` e `VERSOES.md`.
3. Se a base for copiada para outro lugar (outro computador, OneDrive, SharePoint), a cópia perde a trava
   de escrita. O `verificar` avisa; rode `kb.py proteger --base "<base>"` no destino para reaplicar.

Ao terminar, avise o usuário de forma simples e amigável, sem jargão do script: qual base foi criada
(`kb-<nome>@vNNN`) e onde está, quantos documentos foram lidos (e o que mudou desde a versão anterior),
o que a base reúne e o que não deu para ler, com o motivo. Sugira duas ou três perguntas que ele já pode
fazer à base. Lembre que a base contém o conteúdo das fontes: compartilhe com o mesmo cuidado.

---

## Nova versão (base já existente)

- `iniciar` copia a versão atual para o rascunho e o `extrair` processa **só** o que mudou (e as fontes
  extraídas por uma versão antiga do script, automaticamente). Refaça apenas:
  - **nova:** Fases 3 a 5 para ela;
  - **alterada:** compare o integral novo com o da versão anterior (`<base>/<vAnterior>/fontes/integral/`),
    atualize a linha em `01-fontes`, os temas e os itens que a citam; itens que deixaram de existir saem;
  - **movida:** atualize o caminho em `01-fontes.md`;
  - **removida:** o script já apaga o integral, as tabelas e as páginas dela no rascunho. Apague
    `fontes/FNT-xxx-*.md` se houver, retire as citações e os itens que só ela sustentava e marque a linha
    em `01-fontes.md` como "removida em vNNN".
- Mantenha os IDs de tudo o que continua; novos itens continuam a numeração.
- Corrigir um erro numa versão selada também é uma nova versão (com `--nota` explicando a correção).
- `kb.py status` mostra versões e rascunho; `kb.py descartar --base <base> --confirmar` apaga um rascunho
  (nunca uma versão selada).

## Consultar uma base existente

Se o usuário pedir relatório, apresentação ou respostas **a partir** de uma base `kb-*`: use a versão
`atual` de `versoes.json` (ou a que ele indicar), comece por `00-LEIA-PRIMEIRO.md`, ache o assunto em
`02-temas.md` / `temas/` e leia **só os trechos** indicados em `fontes/integral/` (e os CSV em
`fontes/tabelas/` para dados completos). Use `dados/registros.xlsx` e as TAB para números, cite
`kb-<nome>@vNNN` e os IDs usados, e **nunca escreva dentro de uma versão selada**. Na dúvida sobre
integridade, rode `kb.py verificar`.
