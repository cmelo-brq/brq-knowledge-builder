---
name: brq-knowledge-builder
description: BRQ Knowledge Builder. Lê tudo o que há numa pasta local ou do SharePoint (Word, Excel, PowerPoint, PDF, e-mails, imagens, diagramas, .zip, subpastas e bases do Software X-Ray) e gera uma base de conhecimento completa, versionada e imutável (pasta kb-nome, versões v001, v002…) em Markdown, Excel, JSON, Mermaid e SVG, sem criar nem deduzir nada. A base serve para depois tirar relatórios, montar apresentações e responder perguntas. Use quando o usuário pedir para "gerar a base de conhecimento", "montar uma base", "consolidar os documentos", "ler a pasta toda", "indexar o SharePoint" ou "gerar uma nova versão da base". Also triggers on "knowledge base from folder", "knowledge base", "knowledge builder".
---

# BRQ Knowledge Builder

Transforma **todo** o conteúdo de uma pasta (local ou SharePoint, com subpastas) numa **base de
conhecimento** para o Claude: organizada, com a fonte de cada informação, versionada e imutável.
Funciona como um banco de dados temporário: cada geração é uma nova versão completa e selada.

**Para que serve:** depois, alguém com acesso à base (um chat do Claude, outra skill, uma pessoa)
tira relatórios, monta apresentações ou faz perguntas **sem abrir as fontes**. Tudo o que estava nas
fontes precisa estar na base.

**O que esta skill NÃO faz:** não cria, não deduz, não conclui, não calcula, não recomenda. Ela só
extrai e organiza o que existe. Relatórios e apresentações são feitos depois, por quem consulta a base.

**Família de skills BRQ:** esta skill é irmã do **BRQ Software X-Ray**. O Software X-Ray lê **código** e gera
`xray-<projeto>`; o BRQ Knowledge Builder lê **documentos** e gera `kb-<nome>`. As duas bases seguem a mesma
filosofia (só fatos, com fonte, estrutura fixa) para que uma terceira skill possa consumi-las juntas e gerar
os documentos que as pessoas pedem. Se a pasta tiver uma base do Software X-Ray (pasta ou .zip), ela entra
inteira na base de documentos.

**A origem nunca é alterada.** A skill só lê a pasta de origem e cria a base em outro lugar.

Antes de começar, leia `references/estrutura-da-base.md`: é o contrato da base. Siga-o à risca.

Arquivos de apoio (caminhos relativos à pasta desta skill):
- `references/estrutura-da-base.md` — nome, versões, arquivos, IDs, citação, formatos e regras (**obrigatório**)
- `references/modelos/` — modelo de cada arquivo da base (`FNT-modelo.md` e `TEM-modelo.md` para os arquivos de detalhe)
- `references/leitura-de-formatos.md` — como ler cada tipo de fonte, inclusive imagens, diagramas e bases do Software X-Ray (pasta ou .zip)
- `scripts/kb.py` — inventário, extração, tabelas Excel, índice, cobertura, selo e verificação

Requisitos: Python 3.8+ e `pip install openpyxl pypdf` (no Windows o Python pode ser `py`).
Opcionais: `pip install extract-msg` (e-mails .msg), LibreOffice (`.doc/.xls/.ppt` e renderizar slides),
Poppler (`pdftoppm`, para ver páginas de PDF como imagem).

---

## Fase 0 — Obter os documentos

1. **Nome da base:** `kb-<nome>` (minúsculas, hífens). Se o usuário não deu, proponha a partir da pasta
   de origem e confirme antes de criar. Se a base já existe, esta execução gera a **próxima versão**.
2. **Origem:**
   - **Pasta local:** use como está. **Não altere nada na origem.**
   - **SharePoint / OneDrive / Teams:** na ordem de preferência:
     a) a biblioteca sincronizada no computador pelo OneDrive (botão "Sincronizar" ou "Adicionar atalho
        a Meus arquivos") → use o caminho local. Arquivos "somente online" são baixados ao serem lidos:
        avise o usuário se a pasta for grande;
     b) um conector do Microsoft 365/SharePoint disponível na sessão → liste a pasta recursivamente e
        baixe cada arquivo para `~/kb-workspace/_origem-<nome>/`, mantendo a estrutura de pastas. Páginas
        do site (.aspx) viram `.html`. Guarde a URL para `--origem-url`;
     c) nenhum dos dois → peça ao usuário para sincronizar a biblioteca ou exportar a pasta (.zip).
3. **Destino:** `kb-<nome>/` **fora** da origem — por padrão ao lado dela; para SharePoint,
   `~/kb-workspace/kb-<nome>/`. Outro local só se o usuário indicar.

## Fase 1 — Inventário

```
python "<pasta-da-skill>/scripts/kb.py" iniciar "<origem>" --base "<destino>/kb-<nome>" [--origem-url "<URL>"]
```

- Cria o rascunho `_rascunho-vNNN`. Se já há versão selada, o rascunho começa como **cópia da anterior**
  e o inventário compara as fontes: `nova`, `alterada`, `inalterada`, `movida`, `removida`.
  `--do-zero` refaz tudo (use só se o usuário pedir).
- Lê subpastas, abre `.zip` e anexos de e-mail (cada item vira uma fonte própria `arquivo.zip!/item`),
  ignora temporários (`~$*`, `Thumbs.db`) e detecta **bases do Software X-Ray ou outras bases kb** dentro da origem
  (cada uma vira uma fonte só, importada inteira).
- Atribui os IDs `FNT-xxx`, estáveis entre versões.

Leia o resumo impresso e planeje: quantas fontes, de que tipos, quais precisam de leitura visual.

## Fase 2 — Extração

```
python "<pasta-da-skill>/scripts/kb.py" extrair --base "<base>"
```

Gera, para cada fonte nova ou alterada:
- `fontes/integral/FNT-xxx.txt` — texto literal completo (com `[TABELA n]` e `[IMAGEM IMG-xxx]` no lugar certo);
- `_trabalho/tabelas/FNT-xxx/*.csv` — cada tabela da fonte (abas de Excel, tabelas de Word/PDF/HTML, CSV, fórmulas);
- `midia/IMG-xxx-*` — cada imagem embutida, sem duplicatas;
- `_trabalho/paginas/FNT-xxx/p-NNN.png` — páginas de PDF sem texto (digitalizadas), para ler como imagem;
- `_apoio/extracao.json` — status de cada fonte e o que precisa de **leitura visual**.

**Conferência visual em mosaico:** para olhar muitas páginas de uma vez, gere folhas 2×2 com
`kb.py mosaico --base "<base>" [--fonte FNT-xxx]` (fica em `_trabalho/mosaicos/`) e abra cada folha com a
leitura de imagens. Amplie a imagem original só onde houver detalhe pequeno.

**Apresentação exportada em PDF:** quando o extrair avisa que as páginas são "a imagem do slide inteiro com o texto
por cima", o texto integral já tem todo o conteúdo escrito. Mesmo assim, passe pelo mosaico para pegar o que só
existe no desenho (barras de cronograma, setas de organograma, destaques de cor, páginas sem texto). Em
`08-imagens-e-diagramas.md`, essas imagens entram como "slide completo", com "igual ao transcrito" e só o que
elas acrescentam.

Fonte que falhou: tente outro meio (ver `references/leitura-de-formatos.md`); se não houver, declare uma
lacuna `LAC-xxx`. Slides com diagrama feito de formas, gráficos e Visio: renderize e olhe
(`kb.py renderizar --base "<base>" --fonte FNT-xxx --paginas 3-5`).

## Fase 3 — Leitura e transcrição

Para **cada** fonte nova ou alterada, leia o texto integral **inteiro** e, quando indicado, as imagens e
páginas renderizadas (use a ferramenta de leitura de imagem). Então escreva `fontes/FNT-xxx-<slug>.md`
a partir de `references/modelos/FNT-modelo.md`: toda a informação, na estrutura da fonte, com a posição
de cada trecho. Ao mesmo tempo, anote os itens para os registros (entidades, termos, números, eventos,
tabelas, imagens, conflitos).

- **Nada é descartado** por parecer irrelevante (contrato §8.2).
- Imagens: descreva só o que se vê; transcreva o texto da imagem; diagrama legível → Mermaid com os mesmos
  rótulos (DGR); gráfico → valores legíveis viram NUM ou TAB.
- **Base importada (Software X-Ray ou outra kb):** não reescreva. Ela já está copiada em `importadas/`. Leia o
  `00-LEIA-PRIMEIRO` e o `01-visao-geral` dela, registre como `BXI` em `10-bases-importadas.md`
  e, nos temas, cite os itens dela como `[BXI-001 RN-012]`.

**Muitas fontes** (mais de ~40 ou mais de ~300 páginas): divida em lotes e use subagentes em paralelo,
se disponíveis. Dê a cada um: a lista de FNT, o contrato, o `FNT-modelo.md` e **faixas de IDs exclusivas**
(ex.: lote 2 usa ENT-200..299, NUM-200..299, EVT-200..299, TER-200..299, TAB-200..299, CNF-200..299).
Cada subagente devolve os `fontes/FNT-*.md` prontos e as linhas de registro. Você consolida: a mesma
entidade/termo vinda de lotes diferentes vira **uma** linha (fique com um ID e cite todas as fontes).
Lacunas na numeração são permitidas.

## Fase 4 — Registros e tabelas

Escreva, a partir dos modelos: `03-entidades`, `04-glossario`, `05-numeros`, `06-cronologia`,
`08-imagens-e-diagramas`, `09-conflitos`, `10-bases-importadas`.

Para cada tabela com dados (escolha a partir dos CSV em `_trabalho/tabelas/`; tabelas lidas de imagem ou
PDF você transcreve num CSV), gere o Excel e registre em `07-tabelas.md`:
```
python "<pasta-da-skill>/scripts/kb.py" tabela --base "<base>" --csv "<arquivo.csv>" --id TAB-001 \
       --titulo "Custos por item" --fonte FNT-007 --local "aba Custos A1:B4"
```
Toda aba de planilha com dados e toda tabela com mais de ~15 linhas vira uma TAB. Valores **sem**
alteração (`--texto` mantém tudo como texto, se a conversão de números atrapalhar).

## Fase 5 — Escrever a base

1. `temas/TEM-xxx-*.md` (modelo `TEM-modelo.md`): para cada assunto que aparece nas fontes (títulos,
   pastas, assuntos recorrentes), tudo o que as fontes dizem sobre ele, com citação, números, datas,
   diagramas, entidades e o que as fontes **não** informam. Toda fonte com conteúdo de assunto deve
   alimentar pelo menos um tema.
2. `02-temas.md`, `01-fontes.md` (com "O que mudou nesta versão") e, por último, `00-LEIA-PRIMEIRO.md`
   (ele resume os outros).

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
   Gera `_apoio/indice.json`, `dados/registros.xlsx` e `99-cobertura.md`, e lista as **pendências**:
   fonte sem transcrição, imagem sem descrição, TAB sem Excel, ID citado e não definido, ID duplicado,
   frontmatter errado, fonte removida ainda citada. Resolva e rode de novo até zerar. O que não puder ser
   lido vira lacuna na seção "Lacunas declaradas" de `99-cobertura.md`
   (`| LAC-001 | o que | FNT-xxx | motivo |`) e é citado na linha da fonte em `01-fontes.md`.
2. Releia `00-LEIA-PRIMEIRO.md` e confira os números da tabela "Números desta versão" com o índice.
3. Selar (só funciona sem pendências):
   ```
   python "<pasta-da-skill>/scripts/kb.py" selar --base "<base>" --nota "<o que motivou esta versão>"
   python "<pasta-da-skill>/scripts/kb.py" verificar --base "<base>"
   ```
   O selo apaga `_trabalho/`, grava o manifesto SHA-256 e o `SELO.json`, renomeia para `vNNN`, deixa
   tudo somente leitura e atualiza `versoes.json` e `VERSOES.md`.
4. Se a base foi gerada num lugar e copiada para outro (outro computador, OneDrive, SharePoint), a cópia
   perde a trava de escrita. O `verificar` avisa; rode
   `python "<pasta-da-skill>/scripts/kb.py" proteger --base "<base>"` no destino para reaplicar.
   O selo continua valendo mesmo sem a trava: qualquer alteração aparece no `verificar`.

Ao terminar, avise o usuário de forma simples e amigável, sem jargão do script: qual base foi criada
(`kb-<nome>@vNNN`) e onde está, quantos documentos foram lidos (e o que mudou desde a versão anterior),
o que a base reúne (temas, números, datas, tabelas em Excel, imagens, divergências entre documentos) e o que
não deu para ler, com o motivo. Sugira duas ou três perguntas que ele já pode fazer à base.
Lembre que a base contém o conteúdo das fontes: compartilhe com o mesmo cuidado que as fontes originais.

---

## Nova versão (base já existente)

- `iniciar` copia a versão atual para o rascunho; refaça **só** o que mudou:
  - **nova:** Fases 3 a 5 para ela;
  - **alterada:** compare o texto integral novo com o da versão anterior (`<base>/<vAnterior>/fontes/integral/`),
    atualize o `FNT` e todos os itens que a citam; itens que deixaram de existir saem da base;
  - **movida:** atualize o caminho em `01-fontes.md` e na ficha do `FNT`;
  - **removida:** apague `fontes/FNT-xxx-*` e `fontes/integral/FNT-xxx.txt`, retire as citações e os itens
    que só ela sustentava, e marque a linha em `01-fontes.md` como "removida em vNNN".
- Mantenha os IDs de tudo o que continua; novos itens continuam a numeração.
- Corrigir um erro numa versão selada também é uma nova versão (com `--nota` explicando a correção).
- `kb.py status` mostra versões e rascunho; `kb.py descartar --base <base> --confirmar` apaga um rascunho
  (nunca uma versão selada).

## Consultar uma base existente

Se o usuário pedir relatório, apresentação ou respostas **a partir** de uma base `kb-*`:
use a versão `atual` de `versoes.json` (ou a que ele indicar), comece por `00-LEIA-PRIMEIRO.md`, use
`dados/registros.xlsx` e as TAB para números, cite `kb-<nome>@vNNN` e os IDs usados, e **nunca escreva
dentro de uma versão selada**. Na dúvida sobre integridade, rode `kb.py verificar`.
