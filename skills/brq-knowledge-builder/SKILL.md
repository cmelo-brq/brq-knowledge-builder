---
name: brq-knowledge-builder
description: BRQ Knowledge Builder. Converte tudo o que há numa pasta local ou do SharePoint (Word, Excel, PowerPoint, PDF, e-mails, imagens, diagramas, .zip, subpastas e bases do Software X-Ray) numa base de conhecimento em Markdown, versionada e imutável (pasta kb-nome, versões v001, v002…), com tabelas completas, imagens e diagramas em Mermaid, sem criar nem deduzir nada. A base serve para depois tirar relatórios, montar apresentações e responder perguntas. Use quando o usuário pedir para "gerar a base de conhecimento", "montar uma base", "converter os documentos em Markdown", "consolidar os documentos", "ler a pasta toda", "indexar o SharePoint" ou "gerar uma nova versão da base". Also triggers on "knowledge base from folder", "knowledge base", "knowledge builder".
---

# BRQ Knowledge Builder

Converte **todo** o conteúdo de uma pasta (local ou SharePoint, com subpastas) numa **base de
conhecimento em Markdown**: um `.md` por documento, catálogos com links, tabelas completas, imagens e
diagramas em Mermaid, com a fonte de cada informação, versionada e imutável.

**Para que serve:** depois, alguém com acesso à base (um chat do Claude, outra skill, uma pessoa) tira
relatórios, monta apresentações ou faz perguntas **sem abrir os arquivos originais**.

**Rápido por construção:** o script `kb.py` faz quase tudo, sem gastar token: converte os documentos,
gera os catálogos, guarda tabelas e imagens, converte diagramas para Mermaid e confere que nada se
perdeu. Você só escreve o `02-temas.md` (visão geral e mapa dos assuntos) a partir de um sumário curto,
e declara as lacunas do que não pôde ser lido. **Não leia os documentos inteiros e não reescreva nada
que o script gerou.**

**O que esta skill NÃO faz:** não cria, não deduz, não conclui, não calcula, não recomenda.

**A origem nunca é alterada.** A skill só lê a pasta de origem e cria a base em outro lugar.

Arquivos de apoio (caminhos relativos à pasta desta skill):
- `references/estrutura-da-base.md` — o contrato da base (leia a seção 3 se for a primeira vez)
- `references/modelos/02-temas.md` — o modelo do único arquivo que você escreve
- `references/leitura-de-formatos.md` — o que fazer quando a conversão automática não basta
- `scripts/kb.py` — inventário, conversão, catálogos, cobertura, selo e verificação

Requisitos: Python 3.8+ e `pip install openpyxl pypdf` (no Windows o Python pode ser `py`).
Recomendado: Poppler (`pdftoppm`) ou `pip install pypdfium2`, para guardar páginas escaneadas como imagem.
Opcionais: `pip install extract-msg` (e-mails .msg), LibreOffice (`.doc/.xls/.ppt`).

**Rode no computador onde estão os documentos** (Claude Code ou app desktop com acesso à pasta). Se a
sessão não tiver terminal nesse computador, avise o usuário antes: copiar arquivo por arquivo para a nuvem
e de volta é lento e caro.

---

## 1. Nome, origem e destino

1. **Nome da base:** `kb-<nome>` (minúsculas, hífens). Se o usuário não deu, proponha a partir da pasta
   de origem e confirme. Se a base já existe, esta execução gera a **próxima versão**.
2. **Origem:**
   - **Pasta local:** use como está.
   - **SharePoint / OneDrive / Teams:** de preferência a biblioteca sincronizada pelo OneDrive (caminho
     local; avise se houver muitos arquivos "somente online"). Sem isso, um conector do Microsoft 365
     disponível na sessão: baixe para `~/kb-workspace/_origem-<nome>/` mantendo as pastas e guarde a URL
     para `--origem-url`. Sem nenhum dos dois, peça ao usuário para sincronizar ou exportar a pasta (.zip).
3. **Destino:** `kb-<nome>/` **fora** da origem — por padrão ao lado dela; para SharePoint,
   `~/kb-workspace/kb-<nome>/`.

## 2. Inventário e conversão (script)

```
python "<pasta-da-skill>/scripts/kb.py" iniciar "<origem>" --base "<destino>/kb-<nome>" [--origem-url "<URL>"]
python "<pasta-da-skill>/scripts/kb.py" extrair --base "<destino>/kb-<nome>"
```

- O `iniciar` abre subpastas, `.zip` e anexos de e-mail, detecta bases do Software X-Ray ou outras bases
  kb e atribui os IDs `FNT-xxx` (estáveis entre versões). Numa nova versão, compara com a anterior:
  `nova`, `alterada`, `inalterada`, `movida`, `removida`.
- O `extrair` converte cada fonte nova ou alterada em `fontes/FNT-xxx-<nome>.md` (títulos, listas,
  tabelas, imagens no lugar e diagramas com estrutura em Mermaid), guarda as tabelas completas em CSV e as
  páginas escaneadas como imagem, e gera `00-LEIA-PRIMEIRO`, `01-fontes`, `07-tabelas`,
  `08-imagens-e-diagramas` e `10-bases-importadas`. Também prepara `_trabalho/sumario.md`.

O resumo final lista as fontes cujo conteúdo o script **não** conseguiu guardar (vídeo, formato antigo
sem LibreOffice, arquivo corrompido…). Para cada uma, veja se `references/leitura-de-formatos.md` tem uma
saída simples (instalar uma ferramenta e rodar `kb.py extrair --fonte FNT-xxx` de novo); se não, declare a
lacuna na seção "Lacunas declaradas" de `99-cobertura.md` (o arquivo é criado pelo `kb.py cobertura`):
`| LAC-001 | o que não pôde ser lido | FNT-xxx | motivo |`.

## 3. Escrever o `02-temas.md` (o único passo do Claude)

Leia **só** `_trabalho/sumario.md`: para cada fonte, os títulos das seções e o começo do texto. Não abra
os `.md` das fontes inteiros. Se um título for ambíguo, abra só aquele trecho.

Escreva `02-temas.md` a partir do modelo `references/modelos/02-temas.md`:
- **Visão geral:** 3 a 8 frases, só fatos das fontes, com citação: do que trata o conjunto, quais tipos
  de documento existem, o período coberto se as fontes disserem.
- **Temas:** uma tabela `| ID | Tema | Do que trata | Onde está |`, com 5 a 30 temas que aparecem nos
  títulos das fontes. "Onde está" aponta as fontes e seções com link, ex.:
  `[FNT-004 "Escopo"](fontes/FNT-004-plano.md), [FNT-010 slides 3–5](fontes/FNT-010-kickoff.md)`.
  Inclua os diagramas relevantes (`DGR-002`) e tabelas (`FNT-006 aba "Custos"`).

Regras: nada de conclusões, cálculos ou recomendações; números e nomes exatamente como na fonte.

**Muitas fontes** (sumário com mais de ~3.000 linhas): divida o sumário em partes e, se houver
subagentes, dê a cada um uma parte e a tarefa de devolver só linhas da tabela de temas (sem IDs). Você
junta, elimina repetidos e numera os TEM.

**Base mais detalhada (só se o usuário pedir):** registros de pessoas e áreas (`03-entidades`), termos
(`04-glossario`), números (`05-numeros`), datas (`06-cronologia`), conflitos (`09-conflitos`) e
`temas/TEM-xxx-*.md`, a partir dos modelos em `references/modelos/`. Isso exige ler os documentos
inteiros: avise que vai demorar e gastar mais. Tabelas em Excel para relatórios:
`kb.py tabela --base "<base>" --csv "fontes/tabelas/FNT-007/01-aba-custos.csv" --id TAB-001 --titulo "Custos" --fonte FNT-007 --local "aba Custos"`.

## 4. Cobertura, selo e fechamento

```
python "<pasta-da-skill>/scripts/kb.py" cobertura --base "<base>"
python "<pasta-da-skill>/scripts/kb.py" selar --base "<base>" --nota "<o que motivou esta versão>"
python "<pasta-da-skill>/scripts/kb.py" verificar --base "<base>"
```

- O `cobertura` lista as pendências: `02-temas.md` ausente, fonte com conteúdo não guardado sem lacuna,
  arquivo do script que sumiu ou foi alterado (rode `kb.py extrair --fonte FNT-xxx`), ID citado e não
  definido, frontmatter errado. Corrija tudo de uma vez e rode de novo só para confirmar.
- O `selar` só funciona sem pendências: apaga `_trabalho/`, grava o manifesto SHA-256, renomeia para
  `vNNN`, deixa tudo somente leitura e atualiza `versoes.json` e `VERSOES.md`.
- Se a base for copiada para outro lugar, rode `kb.py proteger --base "<base>"` no destino para reaplicar
  a trava de escrita.

Ao terminar, avise o usuário de forma simples, sem jargão do script: qual base foi criada
(`kb-<nome>@vNNN`) e onde está, quantos documentos foram convertidos (e o que mudou desde a versão
anterior), quantos diagramas viraram Mermaid, o que não deu para ler e por quê. Sugira duas ou três
perguntas que ele já pode fazer à base. Lembre que a base contém o conteúdo das fontes, sem máscara:
compartilhe com o mesmo cuidado.

---

## Nova versão (base já existente)

- Rode `iniciar` e `extrair` como acima: o script copia a versão atual e reconverte **só** o que mudou;
  catálogos, imagens e diagramas são atualizados sozinhos, e o que vinha de fontes removidas é apagado.
- Atualize o `02-temas.md` só para as fontes novas, alteradas e removidas (o sumário marca a situação de
  cada uma). Mantenha os IDs TEM de tudo o que continua.
- Base feita por uma versão do Builder anterior à 1.2: o `iniciar` começa a nova versão do zero
  automaticamente (os IDs das fontes continuam os mesmos). Escreva o `02-temas.md` de novo.
- `kb.py status` mostra versões e rascunho; `kb.py descartar --base <base> --confirmar` apaga um rascunho
  (nunca uma versão selada).

## Consultar uma base existente

Se o usuário pedir relatório, apresentação ou respostas **a partir** de uma base `kb-*`: use a versão
`atual` de `versoes.json` (ou a que ele indicar), comece por `00-LEIA-PRIMEIRO.md` e `02-temas.md`, ache
as fontes em `01-fontes.md` e leia **só os trechos** necessários dos `.md` em `fontes/` (e os CSV em
`fontes/tabelas/` para dados completos). Cite `kb-<nome>@vNNN` e os IDs usados, e **nunca escreva dentro
de uma versão selada**. Na dúvida sobre integridade, rode `kb.py verificar`.
