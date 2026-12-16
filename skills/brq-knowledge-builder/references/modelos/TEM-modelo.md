---
kb_versao: "1.0"
base: "kb-<nome>"
versao: "vNNN"
documento: "TEM-modelo"
titulo: "<Nome do tema>"
gerado_em: "AAAA-MM-DD"
fontes: ["FNT-001"]
ids: ["TEM-001"]
resumo: "Resumo de <tema> e onde está nas fontes tudo o que elas dizem sobre ele."
---

# TEM-001 — <Nome do tema>

Índice de tudo o que as fontes da base **kb-<nome>@vNNN** dizem sobre **<tema>**. O texto literal está
em `fontes/integral/` (e as tabelas completas em `fontes/tabelas/`).

## Em resumo
<3 a 6 frases, só fatos das fontes, cada um com citação. Nada de conclusões. Aspas só para o literal
importante (definições, metas, compromissos, cláusulas).>

## Onde está nas fontes
| Fonte | Onde | O que tem ali (uma linha) |
|---|---|---|
| FNT-004 | §2 "Escopo do projeto" | Escopo, entregas e exclusões |
| FNT-010 | slides 3 a 5 | Cronograma das fases e responsáveis |
| FNT-007 | aba "Custos" (`fontes/tabelas/FNT-007/01-aba-custos.csv`) | Custo por item, 2026 |

## Números, datas, tabelas e diagramas deste tema
- NUM-003 (Orçamento aprovado), NUM-007 (…)
- EVT-002 (Go-live previsto), EVT-005 (…)
- TAB-001 (Custos por item) → `dados/TAB-001-custos-por-item.xlsx`
- DGR-001 (Fluxo de aprovação), IMG-008

## Entidades envolvidas
- ENT-001 (Ana Souza — Gerente do projeto), ENT-004 (Diretoria Financeira)

## Divergências entre fontes
- CNF-002 (Orçamento total) — FNT-004 diz R$ 2,4 mi; FNT-010 diz R$ 2,5 mi. Ou "Nenhuma."

## O que as fontes não informam
- <ausências relevantes: "Nenhuma fonte informa o responsável pela fase de testes.">
