---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "10-bases-importadas"
titulo: "Bases importadas"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: ["BXI-001"]
resumo: "Bases do Software X-Ray ou outras bases kb encontradas na origem e incluídas integralmente."
---

Bases estruturadas encontradas na origem e incluídas na base **kb-<nome>@vNNN**.

## Catálogo
| ID | Base | Tipo | Fonte | Versão / commit da base | Pasta nesta base | O que cobre (segundo o 00-LEIA-PRIMEIRO dela) |
|---|---|---|---|---|---|---|
| BXI-001 | xray-faturamento | X-Ray | FNT-001 | xray_versao 1.0, commit <hash> | `importadas/xray-faturamento/` | <resumo factual> |

## Como usar
- A base importada está **inteira e sem alterações** na pasta indicada; leia o `00-LEIA-PRIMEIRO.md` dela.
- Para citar um item dela: `[BXI-001 RN-012]` (o ID dentro da base importada).
- Os itens dela que tratam dos mesmos assuntos desta base aparecem nos temas, citados assim.
- Se a base importada e outra fonte divergem, há um CNF.

## Itens da base importada usados nos temas
| BXI | ID interno | Assunto | Tema desta base |
|---|---|---|---|
| BXI-001 | RN-012 | Cálculo de desconto | TEM-003 |
