# BRQ Knowledge Builder

📄 Página do projeto: https://cmelo-brq.github.io/brq-knowledge-builder/

**Uma pasta cheia de documentos vira uma base que o Claude consulta.**

Você aponta uma pasta, no seu computador ou no SharePoint. A skill lê tudo o que está lá dentro (Word, Excel,
PowerPoint, PDF, e-mails, imagens, diagramas, .zip e todas as subpastas) e organiza numa base de conhecimento:
cada informação no seu lugar e com a indicação do documento e da página de onde veio. Depois, é só perguntar.

A skill **não inventa nada**: só registra o que está escrito. A pasta de origem **nunca é alterada**.

## Por que usar

| Vantagem | Na prática |
|---|---|
| **Resposta mais rápida** | A informação já está organizada por assunto. Você pergunta em vez de abrir dezenas de arquivos. |
| **Menos tokens, menor custo** | O Claude não relê todos os PDFs e planilhas a cada pergunta: lê só o trecho da base que responde. A economia cresce com o tamanho da pasta e com o número de perguntas. |
| **Resposta que dá para conferir** | Toda informação aponta o documento e o local exato: página, slide, aba ou célula. |
| **Nada se perde** | Uma verificação confere se todo documento foi lido. O que não deu para ler aparece com o motivo. |
| **Histórico que não muda** | Cada geração vira uma versão fechada (`v001`, `v002`…), somente leitura e com selo de verificação. Se alguém alterar um arquivo, o selo acusa. |
| **Documentos protegidos** | A origem só é lida. Senhas, tokens e dados pessoais sensíveis aparecem mascarados. A base fica na pasta que você escolher. |

## Exemplo do começo ao fim (caso fictício)

O projeto Atlas tem uma pasta no SharePoint com 120 arquivos: contratos, atas, planilhas de custos,
apresentações de status e e-mails.

1. **Você pede:** "Gere a base de conhecimento kb-projeto-atlas a partir da pasta do projeto Atlas."
2. **A skill lê** os 120 arquivos: um script guarda o conteúdo de cada um sem perda (texto, tabelas, páginas escaneadas, imagens) e o Claude monta o índice da base ao lado da pasta, sem mexer nela.
3. **Você recebe** `kb-projeto-atlas@v001`: 14 temas, 210 números, 85 datas, 32 tabelas em Excel, 3 divergências
   entre documentos e 2 arquivos que não deram para ler, com o motivo.
4. **Você pergunta**, num chat com acesso à base:

| Pergunta | Tipo de resposta |
|---|---|
| Qual é o orçamento aprovado do projeto? | R$ 2,4 milhões (CAPEX 2026), segundo o plano do projeto `[FNT-004 p.2]`. Atenção: a apresentação de março cita R$ 2,5 milhões `[FNT-031 slide 3]`; a base registra os dois `[CNF-001]`. |
| Quais prazos foram adiados? | O go-live passou de 30/06/2027 para 31/07/2027, decidido na reunião de 10/03/2026 `[FNT-012 p.1]`. |
| Quem é o responsável pela migração de dados? | Nenhum documento da pasta informa. A base diz quando não sabe, em vez de inventar. |
| O que mudou entre a v001 e a v002? | 3 documentos novos, 1 alterado (o cronograma) e 1 removido; lista em `01-fontes.md` e `VERSOES.md`. |

**Sobre a precisão:** a base registra exatamente o que está nos documentos, com a fonte de cada item, e confere se
nenhum ficou de fora. Se os documentos estiverem errados ou desatualizados, a base mostra isso como está, sem corrigir.

## Instalação

Requisitos: Python 3.8 ou superior e `pip install openpyxl pypdf`.
Opcionais: `pip install extract-msg` (e-mails .msg), LibreOffice (arquivos antigos .doc/.xls/.ppt e slides como
imagem) e Poppler (`pdftoppm`, para PDFs digitalizados).

### Claude Code, como plugin (recomendado)
```
/plugin marketplace add cmelo-brq/brq-knowledge-builder
/plugin install brq-knowledge-builder@brq-knowledge-builder
```

### Claude Code, cópia manual
Copie a pasta `skills/brq-knowledge-builder` para `~/.claude/skills/` (Windows: `%USERPROFILE%\.claude\skills\`).

### Claude.ai (Desktop e web)
1. Compacte a pasta `skills/brq-knowledge-builder` num `.zip` (a pasta inteira, com o `SKILL.md` dentro).
2. Em **Configurações → Capacidades → Skills**, envie o `.zip`.
3. No chat, conecte a pasta ou envie os documentos compactados.

### OpenAI Codex e Cursor
A mesma skill funciona nos dois. Veja `integracoes/openai-codex/README.md` e `integracoes/cursor/README.md`.

O Claude Code é o ambiente mais indicado: lê pastas grandes diretamente e pode dividir a leitura entre subagentes.

## Como usar

**Para gerar a base**
- "Gere a base de conhecimento kb-projeto-atlas a partir de `C:\Clientes\Atlas`."
- "Leia a pasta do SharePoint do contrato (sincronizada no meu OneDrive) e monte a base."
- "Entraram documentos novos: gere uma nova versão da `kb-projeto-atlas`."

**Para usar a base**, abra um chat do Claude com acesso à pasta `kb-<nome>` (ou envie a versão para um projeto):
- "Monte uma apresentação com o status do projeto usando a kb-projeto-atlas@v003."
- "Faça um relatório dos custos por fase, com a fonte de cada valor."
- "Onde os documentos discordam sobre o orçamento?"
- "Faça uma linha do tempo com todos os marcos e prazos."

A base contém o conteúdo dos documentos lidos: compartilhe com o mesmo cuidado que os originais.

## Versões que não mudam

```
kb-<nome>/
├── VERSOES.md          histórico de versões
├── versoes.json        registro de máquina ("atual" aponta a última)
├── v001/               versão selada (somente leitura, com código de verificação de cada arquivo)
└── v002/               nova versão: só o que mudou nos documentos é refeito
```

Uma versão selada nunca muda; uma correção gera a próxima versão. O comando `verificar` mostra se algo foi mexido
depois do selo, e o `proteger` devolve a trava de somente leitura quando a base é copiada para outro lugar.

## O que cada versão contém

| Arquivo | Conteúdo |
|---|---|
| `00-LEIA-PRIMEIRO.md` | Porta de entrada: o que a base cobre e como consultar |
| `01-fontes.md` + `fontes/` | Lista dos documentos com o resumo de cada um; texto integral, tabelas completas em CSV e páginas escaneadas, guardados pelo script |
| `02-temas.md` + `temas/` | Cada assunto: resumo e onde está nos documentos, com a fonte |
| `03-entidades.md` | Pessoas (por papel), áreas, empresas, sistemas, projetos |
| `04-glossario.md` | Termos e siglas definidos nos documentos |
| `05-numeros.md` | Todos os números, com unidade, data-base e fonte |
| `06-cronologia.md` | Eventos, prazos e marcos |
| `07-tabelas.md` + `dados/*.xlsx` | Tabelas completas em Excel, e `registros.xlsx` com todos os catálogos |
| `08-imagens-e-diagramas.md` + `midia/` | Todas as imagens originais; descrição fiel das que têm conteúdo e diagramas em Mermaid |
| `09-conflitos.md` | Onde os documentos discordam, lado a lado |
| `10-bases-importadas.md` + `importadas/` | Bases do Software X-Ray encontradas, incluídas inteiras |
| `99-cobertura.md` | O que foi lido, o que não deu e quais imagens ficaram sem descrição |
| `_apoio/` | Arquivos de máquina (inventário, índice, manifesto) |

## Família de skills BRQ

| Skill | Lê | Gera |
|---|---|---|
| [BRQ Software X-Ray](https://github.com/cmelo-brq/brq-software-xray) | Código-fonte de qualquer sistema | `xray-<projeto>` |
| **BRQ Knowledge Builder** | Documentos de uma pasta local ou do SharePoint | `kb-<nome>` |
| *Em breve* | As duas bases | Os documentos que as equipes mais pedem |

As skills seguem a mesma filosofia: só fatos, com fonte e estrutura fixa, para que as bases possam ser usadas juntas.

## Estrutura do repositório
```
.claude-plugin/            plugin.json e marketplace.json
docs/                      página do GitHub Pages (com cartão para links compartilhados)
integracoes/               versões para OpenAI Codex e Cursor
skills/brq-knowledge-builder/
├── SKILL.md               instruções da skill
├── references/            contrato da base, guia de formatos e modelos dos arquivos
└── scripts/kb.py          inventário, extração, Excel, cobertura, selo e verificação
```
