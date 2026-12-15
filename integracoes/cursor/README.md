# BRQ Knowledge Builder no Cursor

O Cursor usa a mesma skill (pasta com `SKILL.md`, `references/` e `scripts/`). A regra
`.cursor/rules/brq-knowledge-builder.mdc` faz o agente do Cursor encontrar e seguir a skill quando o pedido combinar.

## Instalação no projeto onde você vai trabalhar
Windows (PowerShell), a partir da pasta deste repositório:
```powershell
$destino = "C:\caminho\do\seu\projeto"
New-Item -ItemType Directory -Force "$destino\.cursor\skills", "$destino\.cursor\rules" | Out-Null
Copy-Item -Recurse -Force ".\skills\brq-knowledge-builder" "$destino\.cursor\skills\"
Copy-Item -Force ".\integracoes\cursor\.cursor\rules\brq-knowledge-builder.mdc" "$destino\.cursor\rules\"
```
macOS / Linux:
```bash
destino=~/caminho/do/seu/projeto
mkdir -p "$destino/.cursor/skills" "$destino/.cursor/rules"
cp -R skills/brq-knowledge-builder "$destino/.cursor/skills/"
cp integracoes/cursor/.cursor/rules/brq-knowledge-builder.mdc "$destino/.cursor/rules/"
```

Se a sua versão do Cursor já reconhece skills sozinha (pasta `.cursor/skills`), a regra continua útil:
ela reforça quando usar a skill e as regras que nunca mudam.

## Requisitos
Os mesmos da versão Claude: Python 3.8+ com `pip install openpyxl pypdf`. Opcionais: LibreOffice e Poppler.

## Como usar
No chat do agente do Cursor: "Gere a base de conhecimento kb-projeto-atlas a partir de `C:\Clientes\Atlas`."

## Diferenças em relação ao Claude
- **Imagens:** páginas digitalizadas, slides e diagramas precisam de um modelo que aceite imagens. Sem isso,
  essas páginas viram lacunas (LAC) na cobertura.
- **Subagentes:** em pastas grandes, a leitura é feita em sequência, por lotes de fontes.
