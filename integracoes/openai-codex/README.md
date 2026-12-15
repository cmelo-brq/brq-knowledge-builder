# BRQ Knowledge Builder no OpenAI Codex

O Codex (CLI, extensão de IDE e app) lê skills no mesmo formato do Claude: uma pasta com `SKILL.md`,
`references/` e `scripts/`. A skill é a mesma; só muda onde ela fica.

## Instalação
**Para todos os seus projetos** (Windows, PowerShell):
```powershell
New-Item -ItemType Directory -Force "$HOME\.codex\skills" | Out-Null
Copy-Item -Recurse -Force ".\skills\brq-knowledge-builder" "$HOME\.codex\skills\"
```
macOS / Linux:
```bash
mkdir -p ~/.codex/skills && cp -R skills/brq-knowledge-builder ~/.codex/skills/
```

**Só para um projeto:** copie a pasta para `.agents/skills/brq-knowledge-builder/` dentro do projeto.

**Se a sua versão do Codex ainda não reconhecer skills:** copie `integracoes/AGENTS.md` para a raiz do
projeto. O Codex lê o `AGENTS.md` e segue o `SKILL.md` a partir dele.

## Requisitos
Os mesmos da versão Claude: Python 3.8+ com `pip install openpyxl pypdf`.
Opcionais: LibreOffice e Poppler.

## Como usar
No Codex, peça em linguagem natural:
- "Gere a base de conhecimento kb-projeto-atlas a partir de `C:\Clientes\Atlas`."
- "Gere uma nova versão da kb-projeto-atlas."

## Diferenças em relação ao Claude
- **Imagens:** a leitura de páginas digitalizadas, slides e diagramas depende de o modelo aceitar imagens.
  Sem isso, essas páginas viram lacunas (LAC) na cobertura.
- **Subagentes:** o Codex não divide o trabalho em subagentes como o Claude Code. Em pastas grandes, a
  leitura é feita em sequência, por lotes de fontes.
- **ChatGPT (GPTs):** não é indicado. Ele não acessa pastas locais nem roda o script sobre os seus arquivos.
  Para OpenAI, use o Codex.
