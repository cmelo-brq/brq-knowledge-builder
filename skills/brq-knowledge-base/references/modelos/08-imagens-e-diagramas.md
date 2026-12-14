---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "08-imagens-e-diagramas"
titulo: "Imagens e diagramas"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: ["IMG-001..IMG-0NN", "DGR-001..DGR-0NN"]
resumo: "Descrição fiel de cada imagem das fontes e transcrição dos diagramas."
---

Imagens e diagramas das fontes da base **kb-<nome>@vNNN**. Arquivos em `midia/`.

## Imagens
| ID | Arquivo | Onde aparece | Tipo | O que se vê (só o visível) | Texto na imagem (literal) | Diagrama |
|---|---|---|---|---|---|---|
| IMG-001 | `midia/IMG-001-....png` | [FNT-011 após §1; FNT-012 slide 2] | diagrama | Duas caixas ligadas por uma linha | "Vendas", "Faturamento" | DGR-001 |

Tipos: foto · print de tela · gráfico · diagrama · tabela em imagem · logotipo · documento digitalizado · decorativa.
Gráfico: transcreva título, eixos, séries e valores legíveis (e registre os valores como NUM ou TAB).
Imagem decorativa: liste com "decorativa" e não descreva mais.

## Diagramas
### DGR-001 — <título como na fonte>
Transcrição de IMG-001 [FNT-011]. Rótulos e ligações exatamente como desenhados.

```mermaid
flowchart LR
  A["Vendas"] --- B["Faturamento"]
```

| ID | Título | Origem | Formato | Arquivo |
|---|---|---|---|---|
| DGR-001 | | IMG-001 | mermaid (acima) | — |
| DGR-002 | | FNT-004 (draw.io) | svg | `midia/DGR-002-<slug>.svg` |
