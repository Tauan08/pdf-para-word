# PDF para Word — conversão fiel ao layout (pt-BR)

Conversor PDF → DOCX 100% no navegador (nada é enviado a servidor).
Motor em `src/pdf2word.js`; UI em `index.html`; meta/tags em `main.pjs`.

## Como funciona
1. PDF.js (`pdfjs-dist@4.10.38/build/pdf.min.mjs` via jsDelivr, worker via Blob URL)
   extrai os itens de texto com posição, tamanho e fonte. Negrito/itálico reais vêm de
   `page.commonObjs.get(fontName, cb)` → `{name, bold, italic}` (o `fontName` do item é críptico).
   Cores são lidas do operator list (`setFillRGBColor/Gray/CMYKColor`) e só aplicadas
   quando a contagem de `showText` casa exatamente com os itens de texto.
2. Reconstrução: colunas por uma "rua branca" vertical recorrente; linhas por baseline;
   parágrafos por espaçamento vertical, indentação e mudança de fonte; títulos por
   razão de tamanho sobre o tamanho de corpo dominante; alinhamento (centro/direita/
   justificado) pela geometria das linhas; bullets viram lista real do Word (numbering),
   numeradas mantêm o número literal; tabelas são detectadas por segmentos alinhados
   em ≥3 linhas e recriadas como tabelas DOCX; cabeçalho/rodapé repetido em ≥metade
   das páginas (topo/base, dígitos normalizados) vai para header/footer da seção.
3. Imagens: extraídas do operator list (`paintImageXObject/JpegXObject/Inline`) com
   bbox da matriz de transformação e inseridas entre os blocos pela altura (y).
   Imagem de página inteira (escaneada) é ignorada aqui e tratada abaixo.
4. Página sem texto (<15 caracteres, escaneada): renderizada (JPEG) e inserida como
   imagem no modo editável. No modo "Visual exato", todas as páginas viram imagem.
5. DOCX gerado com `docx@9.5.1` (esm.sh): `Packer.toBlob`.

## Limitações conhecidas
- Texto rotacionado/vertical, caixas de texto sobrepostas complexas e formulários
  preenchidos por campos podem sair em ordem de leitura aproximada.
- Cor de fonte só quando o mapeamento item↔operador confere (senão preto).
- Fontes sem nome reconhecível caem para uma família genérica (Calibri/Arial/Times…).
- OCR não é feito de propósito (privacidade/offline); escaneadas viram imagem.

## Teste rápido
Botão "Testar com um PDF de exemplo" gera um PDF de 2 páginas (título, parágrafo de
3 linhas, trecho em negrito, bullets, tabela, duas colunas, cor, header/footer repetidos)
e o carrega como arquivo atual — basta clicar em Converter.
