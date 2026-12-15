---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "07-tabelas"
titulo: "Tabelas"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: ["TAB-001..TAB-0NN"]
resumo: "Catálogo das tabelas das fontes extraídas para Excel."
---

Tabelas da base **kb-<nome>@vNNN**. Cada tabela está completa num `.xlsx` em `dados/` (aba "dados" com
os valores e aba "_origem" com a procedência). `dados/registros.xlsx` reúne os catálogos desta base.

## Catálogo
| ID | Título | O que contém (colunas principais) | Linhas | Fonte e local | Arquivo |
|---|---|---|---|---|---|
| TAB-001 | Custos por item | Item, Valor | 3 | [FNT-007 aba "Custos" A1:B4] | `dados/TAB-001-custos-por-item.xlsx` |

Fórmulas de planilhas de origem ficam numa TAB própria (célula, fórmula, valor calculado) quando existirem.
