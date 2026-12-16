# Conversão de cada tipo de fonte

O `kb.py extrair` converte cada fonte em `fontes/FNT-xxx-<nome>.md` sozinho. Você não precisa ler nem
corrigir esses arquivos. Este guia mostra o que o script faz com cada formato e o que fazer quando ele
**não** consegue guardar o conteúdo: a fonte aparece em `faltas` (em `_apoio/extracao.json`), no resumo
do `extrair` e como pendência no `cobertura`.

| Tipo | O que vai para o `.md` | Se não der certo |
|---|---|---|
| Word (.docx) | Títulos, parágrafos, listas, tabelas, imagens no lugar, cabeçalhos/rodapés, notas, comentários, metadados | — |
| Excel (.xlsx/.xlsm) | Cada aba como tabela (até 400 linhas; CSV completo), abas ocultas marcadas, células mescladas, comentários, fórmulas (CSV próprio), imagens, títulos dos gráficos | `pip install openpyxl` |
| PowerPoint (.pptx) | Cada slide com título e tópicos, tabelas, imagens, notas do apresentador, dados de gráficos; formas ligadas por conectores e SmartArt viram **Mermaid** | — |
| PDF | Texto por página e imagens; páginas sem texto (escaneadas) guardadas como imagem e linkadas | `pip install pypdf`; para guardar páginas escaneadas, Poppler (`pdftoppm`) ou `pip install pypdfium2` |
| .doc / .xls / .ppt / .rtf | Convertidos com LibreOffice e tratados como os formatos novos | Instale o LibreOffice ou peça o arquivo salvo no formato novo; senão, lacuna |
| OpenDocument (.odt/.ods/.odp) | Títulos, parágrafos, tabelas/abas, imagens | — |
| E-mail (.eml/.msg) | Remetente, destinatários, data, assunto e corpo; anexos viram fontes próprias | `.msg`: `pip install extract-msg` |
| HTML / páginas do SharePoint | Texto, títulos, listas, tabelas, referências de imagens | Imagens externas não são baixadas |
| CSV / TSV | Tabela (até 400 linhas; CSV completo) | — |
| JSON / XML / YAML / config | Conteúdo literal em bloco de código | — |
| Texto / Markdown | Conteúdo literal | — |
| Imagem (.png/.jpg/…) / SVG | Copiada para `midia/` e linkada (SVG: também os textos) | — |
| Visio (.vsdx) | Cada página vira **Mermaid** (formas e conectores) + textos soltos | — |
| draw.io (.drawio) | Cada diagrama vira **Mermaid** (nós e ligações com rótulos) + textos soltos | Diagrama compactado ilegível: lacuna |
| .zip | Lista de itens; cada item vira uma fonte própria | — |
| .rar / .7z / .tar | Não abertos | Peça o conteúdo descompactado; senão, lacuna |
| Áudio / vídeo | Não transcritos | Lacuna, a menos que exista transcrição junto |
| Base do Software X-Ray ou outra base kb | Copiada inteira para `importadas/` e listada em `10-bases-importadas` | — |

Depois de instalar o que faltava, rode `kb.py extrair --base <base> --fonte FNT-xxx` só para aquela fonte.
O que continuar sem solução vira lacuna em `99-cobertura.md`: `| LAC-001 | o que não pôde ser lido | FNT-xxx | motivo |`.

## O que o script não faz (de propósito, para ser rápido)
- **Não lê imagens.** Fotos, prints, páginas escaneadas e diagramas que são só desenho (sem estrutura no
  arquivo) ficam guardados e linkados no `.md`, mas o texto dentro deles não é transcrito.
- **Não interpreta.** O `.md` é literal: não corrige, não resume, não mascara dados sensíveis.

Se o usuário pedir que uma imagem ou página escaneada específica seja lida, abra a imagem, transcreva o
que se vê num tema (`temas/TEM-xxx-*.md`) com a citação `[FNT-xxx p.N, lido da imagem]` e diga isso a ele.
Nunca edite o `.md` gerado pelo script.

## Duplicatas e versões
- Mesmo arquivo em duas pastas (mesmo SHA-256): as duas são fontes, cada uma com seu `.md`.
- Versões diferentes do mesmo documento (`contrato_v1`, `contrato_v2`): ambas entram; no `02-temas.md`,
  aponte as duas.
