---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "08-imagens-e-diagramas"
titulo: "Imagens e diagramas"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: ["IMG-001..IMG-0NN", "DGR-001..DGR-0NN"]
resumo: "Descrição fiel das imagens cujo conteúdo só existe nelas e transcrição dos diagramas."
---

Imagens e diagramas das fontes da base **kb-<nome>@vNNN**. Todas as imagens das fontes estão guardadas
em `midia/`; aqui entram só as que têm conteúdo que não está no texto (diagramas, gráficos, prints, fotos
com informação, documentos escaneados). As demais (logos, ícones, decorativas, slides cujo texto já está
no integral) aparecem em "Imagens guardadas sem descrição", no `99-cobertura.md`.

## Imagens
| ID | Arquivo | Onde aparece | Tipo | O que se vê (só o visível) | Texto na imagem (literal) | Diagrama |
|---|---|---|---|---|---|---|
| IMG-001 | `midia/IMG-001-....png` | [FNT-011 após §1; FNT-012 slide 2] | diagrama | Duas caixas ligadas por uma linha | "Vendas", "Faturamento" | DGR-001 |

Tipos: foto · print de tela · gráfico · diagrama · tabela em imagem · documento digitalizado.
Gráfico: transcreva título, eixos, séries e valores legíveis (e registre os valores como NUM ou TAB).
Logotipos e imagens decorativas: não entram aqui.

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
