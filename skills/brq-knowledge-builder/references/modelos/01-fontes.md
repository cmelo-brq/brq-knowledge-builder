---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "01-fontes"
titulo: "Fontes"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: ["FNT-001..FNT-0NN"]
resumo: "Catálogo de todas as fontes lidas e do que mudou em relação à versão anterior."
---

Catálogo das fontes da base **kb-<nome>@vNNN** (origem: <caminho ou URL>).

## Catálogo
| ID | Título / assunto | Caminho na origem | Tipo | Data do documento | Autor / área | Páginas | Situação | Resumo (1 a 3 frases, com fatos da fonte) | Temas | Conteúdo |
|---|---|---|---|---|---|---|---|---|---|---|
| FNT-001 | <título como está no documento> | `Pasta/arquivo.docx` | word | 2026-03-10 (assim na fonte) | <se a fonte disser> | 12 | nova | <do que trata e o que traz> | TEM-001, TEM-003 | integral |
| FNT-002 | <arquivo .zip> | `anexos.zip` | compactado | — | — | — | nova | Contém 3 arquivos | — | itens em FNT-003..FNT-005 |
| FNT-006 | <contrato escaneado> | `contrato.pdf` | pdf | — | — | 9 | nova | <…> | TEM-002 | integral + `fontes/FNT-006-<slug>.md` (p.2–9 escaneadas) |
| FNT-009 | <arquivo ilegível> | `x.mp4` | audio-video | — | — | — | nova | não lido | — | lacuna LAC-001 |

"Situação" vem do inventário: nova, alterada, inalterada, movida (diga o caminho anterior), removida (diga "removida em vNNN").
"Data do documento" e "Autor" só se a própria fonte informar; senão "não informado".
"Conteúdo": `integral` quando o script guardou tudo (texto em `fontes/integral/FNT-xxx.txt`, tabelas em
`fontes/tabelas/FNT-xxx/`); acrescente a transcrição complementar ou a lacuna quando houver.

## O que mudou nesta versão
- Novas: <IDs> · Alteradas: <IDs, com uma frase do que mudou> · Removidas: <IDs> · Movidas: <IDs>
- Primeira versão: "Versão inicial."

## Fontes por pasta
<árvore resumida da origem com os IDs>
