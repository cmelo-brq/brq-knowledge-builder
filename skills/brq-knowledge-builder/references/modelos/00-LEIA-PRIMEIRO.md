---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "00-LEIA-PRIMEIRO"
titulo: "Leia primeiro"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: []
resumo: "Porta de entrada da base: o que ela cobre, de onde veio e como consultá-la."
---

Base de conhecimento **kb-<nome>@vNNN**, gerada em <data> a partir de <origem: caminho local ou URL do SharePoint>.

## O que é esta base
Espelho organizado de **todo** o conteúdo encontrado na origem (<n> fontes). O conteúdo literal de cada
fonte está guardado em `fontes/` e `midia/`; os arquivos `.md` são o índice dele. Nada aqui foi criado,
deduzido ou calculado: cada informação traz a fonte entre colchetes (`[FNT-004 p.3]`). Esta versão é
selada e imutável; versões anteriores e posteriores estão listadas em `../VERSOES.md`.

## O conteúdo em poucas linhas
<5 a 10 linhas factuais: assuntos cobertos, período das informações, principais organizações/projetos citados — sem avaliação>

## Como consultar
| Para… | Use |
|---|---|
| Saber quais documentos existem e o que cada um contém | `01-fontes.md` |
| Ler ou citar o texto exato de uma fonte | `fontes/integral/FNT-xxx.txt` (e `fontes/FNT-xxx-*.md`, quando houver transcrição de páginas escaneadas) |
| Achar onde um assunto aparece em todas as fontes | `02-temas.md` e `temas/TEM-xxx-*.md` |
| Pessoas, áreas, empresas, sistemas, projetos | `03-entidades.md` |
| Siglas e definições | `04-glossario.md` |
| Números para relatórios e apresentações | `05-numeros.md` e a aba "Numeros" de `dados/registros.xlsx` |
| Datas, prazos, marcos, linha do tempo | `06-cronologia.md` |
| Dados tabulares completos | `07-tabelas.md` e `dados/TAB-xxx-*.xlsx`; toda tabela de toda fonte em CSV em `fontes/tabelas/` |
| Imagens, gráficos e diagramas | `08-imagens-e-diagramas.md` e `midia/`; páginas escaneadas em `fontes/paginas/` |
| Onde as fontes se contradizem | `09-conflitos.md` |
| Bases do Software X-Ray ou outras bases kb incluídas | `10-bases-importadas.md` e `importadas/` |
| O que não pôde ser lido e quais imagens não foram descritas | `99-cobertura.md` |
| Todos os IDs em formato de máquina | `_apoio/indice.json` |

## Temas
| ID | Tema | Arquivo |
|---|---|---|
| TEM-001 | | `temas/TEM-001-<slug>.md` |

## Números desta versão
| Fontes | Temas | Entidades | Termos | Números | Eventos | Tabelas | Imagens | Conflitos | Lacunas |
|---|---|---|---|---|---|---|---|---|---|
| | | | | | | | | | |

## Convenções
- `[FNT-xxx …]` = fonte da informação. `[BXI-001 RN-012]` = item de uma base importada.
- IDs: `FNT` fonte · `TEM` tema · `ENT` entidade · `TER` termo · `NUM` número · `EVT` evento · `TAB` tabela ·
  `IMG` imagem · `DGR` diagrama · `CNF` conflito · `BXI` base importada · `LAC` lacuna.
- `[assim na fonte]`, `[ilegível]`, `[ambíguo na fonte]`: marcas de fidelidade; nada foi corrigido.
- Dados sensíveis aparecem mascarados (`ab12****`).
- Ao usar esta base num relatório ou apresentação, cite `kb-<nome>@vNNN` e os IDs usados.

## Limites desta versão
<resumo das lacunas LAC de 99-cobertura.md; ou "Nenhuma lacuna.">
