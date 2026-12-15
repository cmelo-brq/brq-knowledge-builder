# Leitura de cada tipo de fonte

O `kb.py extrair` faz a parte mecânica. Este guia diz o que conferir e o que fazer quando a extração
automática não basta. Regra geral: **leia o texto integral inteiro** e, onde houver `leitura_visual`
em `_apoio/extracao.json`, **olhe** a imagem ou a página renderizada.

| Tipo | O que o script extrai | O que você ainda faz |
|---|---|---|
| Word (.docx) | Títulos (`#`), parágrafos, listas, tabelas, imagens no lugar, cabeçalhos/rodapés, notas, comentários, metadados | Conferir tabelas mescladas; ler as imagens; caixas de texto e formas desenhadas podem faltar → renderize se houver dúvida |
| Excel (.xlsx/.xlsm) | Cada aba completa (abas ocultas marcadas), células mescladas, comentários, fórmulas (CSV próprio), imagens, títulos dos gráficos | Cada aba com dados vira TAB; fórmulas viram TAB ("Fórmulas de …") — elas são regras do negócio; gráficos: renderize e leia os valores |
| PowerPoint (.pptx) | Título e texto de cada slide (ordem da apresentação, slides ocultos marcados), tabelas, imagens, notas do apresentador, SmartArt, dados de gráficos | Slides com muitas formas = diagrama → `kb.py renderizar` e transcreva para Mermaid; notas do apresentador são conteúdo |
| PDF | Texto por página, imagens por página; páginas sem texto renderizadas em `_trabalho/paginas/` | Páginas digitalizadas: leia a imagem e transcreva (é OCR feito por você; marque `[lido da imagem]`); tabelas de PDF: transcreva em CSV e gere TAB |
| .doc / .xls / .ppt / .rtf | Convertidos com LibreOffice e extraídos como os atuais | Sem LibreOffice: lacuna ou peça ao usuário o arquivo salvo no formato novo |
| OpenDocument (.odt/.ods/.odp) | Títulos, parágrafos, tabelas/abas, imagens | Como Word/Excel |
| E-mail (.eml/.msg) | Remetente, destinatários, data, assunto, corpo; anexos viram fontes próprias | Registrar a data como EVT quando houver decisão/compromisso; `.msg` exige `extract-msg` |
| HTML / páginas do SharePoint | Texto, títulos, tabelas, referências de imagens | Imagens externas não são baixadas: registre a referência |
| CSV / TSV | Tabela completa | Vira TAB |
| JSON / XML / YAML / texto | Conteúdo literal | Estruturas de dados com muitos registros: considerar uma TAB |
| Imagem (.png/.jpg/…) | Copiada para `midia/` | Ver a imagem; descrever só o visível; transcrever o texto; diagrama → Mermaid (DGR); gráfico → NUM/TAB |
| SVG | Copiado para `midia/` + textos | Se for diagrama, registre como DGR apontando o arquivo |
| Visio (.vsdx) | Texto das formas e conexões por página | Renderize (LibreOffice) e transcreva para Mermaid |
| draw.io (.drawio) | Nós e ligações com rótulos | Transcreva direto para Mermaid (DGR) |
| .zip | Lista de itens; cada item vira uma fonte própria | A linha do .zip em `01-fontes` aponta os itens; não precisa de transcrição própria |
| .rar / .7z / .tar | Não abertos | Peça o conteúdo descompactado ou declare LAC |
| Áudio / vídeo | Não transcritos | Lacuna LAC, a menos que exista transcrição junto |
| Base do Software X-Ray (`xray_versao` no `00-LEIA-PRIMEIRO.md`), em pasta ou em .zip | Copiada inteira para `importadas/` | Registrar BXI; ler `00-LEIA-PRIMEIRO` e `01-visao-geral`; citar itens como `[BXI-001 RN-012]` |
| Outra base do BRQ Knowledge Builder (`kb-*`) | Copiada a versão atual para `importadas/` | Igual à do Software X-Ray; não misture os IDs dela com os desta base |

## Apresentações exportadas em PDF
Muitos PDFs de apresentação (PowerPoint, Google Slides, Canva, Figma) trazem em cada página **a imagem do slide
inteiro** e o texto por cima. O `extrair` reconhece esse padrão, marca a imagem como
`[IMAGEM IMG-xxx — imagem da página inteira]` e avisa. Nesse caso:
- O conteúdo escrito vem do texto integral; não transcreva a imagem de novo.
- Olhe todas as páginas pelo mosaico (`kb.py mosaico`) para pegar o que só existe no desenho: barras de
  cronograma, ligações de organograma, linhas do tempo, destaques de cor, páginas sem texto (capa, encerramento).
- Ilustrações pequenas dentro do slide (prints, exemplos): amplie a imagem original e transcreva o que for legível,
  marcando `[cortado na imagem]` onde o print estiver cortado.
- As imagens ficam na base: servem para reaproveitar o slide num relatório ou numa apresentação.

## Leitura visual (imagens e páginas)
- Use a ferramenta de leitura de imagens para ver o arquivo.
- Escreva o que **se vê**: elementos, rótulos, setas, legendas, valores. Não interprete a intenção.
- Texto ilegível: `[ilegível]`. Parte cortada: `[cortado na imagem]`.
- Diagrama → Mermaid só com o que está desenhado: mesmos rótulos, mesmas ligações, mesmo sentido das setas.
  Se o desenho não cabe no Mermaid (mapa, planta, layout livre), descreva em texto e deixe a imagem original como referência.

## Documentos grandes
- Texto integral com mais de ~3.000 linhas: leia por partes (offset/limit) até o fim. Não pare no começo.
- `fontes/FNT-xxx` com mais de ~1.500 linhas: divida em partes (`FNT-007-relatorio-parte-2.md`), cada parte
  com frontmatter próprio; o título `# FNT-007 — …` fica só na primeira.

## Duplicatas
- Mesmo arquivo em duas pastas (mesmo SHA-256): as duas são fontes; a segunda transcrição pode dizer
  "Conteúdo idêntico a FNT-004 (mesmo SHA-256)" e não repetir o texto.
- Versões diferentes do mesmo documento (`contrato_v1`, `contrato_v2`): ambas entram; diferenças relevantes
  entre elas viram CNF, com as datas de cada uma.
