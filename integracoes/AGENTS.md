# BRQ Knowledge Builder — instruções para agentes

Este arquivo serve para qualquer agente que leia `AGENTS.md` (OpenAI Codex, Cursor e outros).
Copie-o para a raiz do projeto onde você vai trabalhar, ou junte o conteúdo ao `AGENTS.md` que já existir.

## Quando usar
Quando o pedido for gerar ou atualizar uma base de conhecimento a partir de uma pasta de documentos
("gerar a base de conhecimento", "ler a pasta toda", "consolidar os documentos", "indexar o SharePoint",
"gerar uma nova versão da base").

## O que fazer
1. Abra e siga **à risca** o arquivo `SKILL.md` da skill `brq-knowledge-builder`. Ele fica em um destes lugares:
   - `~/.codex/skills/brq-knowledge-builder/SKILL.md` ou `.agents/skills/brq-knowledge-builder/SKILL.md` (Codex);
   - `.cursor/skills/brq-knowledge-builder/SKILL.md` (Cursor);
   - `skills/brq-knowledge-builder/SKILL.md` (cópia do repositório).
2. Antes de começar, leia `references/estrutura-da-base.md` (o contrato da base).
3. Use o script `scripts/kb.py` em todas as fases: `iniciar`, `extrair`, `tabela`, `cobertura`, `selar`, `verificar`.

## Regras que nunca mudam
- A pasta de origem **só é lida**. Nada é criado, alterado ou apagado nela.
- A base registra só o que está nas fontes, sempre com a fonte. Nada de deduzir, concluir ou calcular.
- Versão selada (`v001`, `v002`…) nunca é alterada. Correção gera nova versão.
