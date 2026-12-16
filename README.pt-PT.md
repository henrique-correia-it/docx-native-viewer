# Word Native Viewer

Abra documentos do Word (`.docx`, `.docm`, `.dotx`, `.dotm`) diretamente no VS Code, paginados como no Word: páginas reais, cabeçalhos e rodapés, estilos, listas, tabelas, imagens, formas, notas de rodapé, comentários e equações. A vista atualiza-se em direto quando o ficheiro muda. Não precisa do Office.

[English](README.md)

![Word Native Viewer](docs/screenshot.png)

## Funcionalidades

- **Páginas como no Word**: tamanho e margens por secção, vertical e horizontal, colunas, quebras de página e de coluna, controlo de linhas isoladas, manter com o seguinte, manter linhas juntas e linhas de tabela divididas entre páginas, com o cabeçalho repetido.
- **Formatação**: estilos de parágrafo e de carácter (com herança `basedOn` e tipos de letra e cores do tema), espaçamento entre linhas e parágrafos, avanços, limites e sombreado, tabulações com caracteres de preenchimento, realce, índice e expoente, versaletes.
- **Listas**: numeradas, com marcas e de vários níveis, com reinício e numeração legal.
- **Tabelas**: estilos de tabela com linhas e colunas em faixas, formatos da primeira/última linha e coluna, células unidas, limites, margens e alinhamento vertical das células.
- **Cabeçalhos e rodapés**: primeira página, páginas pares e ímpares, com os campos `PAGE`, `NUMPAGES` e `SECTIONPAGES` atualizados. Os números de página do índice (`PAGEREF`) vêm da paginação.
- **Imagens, formas e caixas de texto**: em linha e flutuantes, incluindo gráficos e imagens e marcas de água VML antigas.
- **Notas de rodapé e de fim**, **comentários** (passe o rato para os ler), **alterações registadas** (marcações simples, todas ou nenhuma) e **equações** (em MathML).
- **Navegação**: painel de títulos, seletor de página, zoom (largura da página, página inteira, 50–200 %), procurar com `Ctrl+F`, ligações que abrem no navegador ou saltam para marcadores.
- **Atualização em direto**: quando o Word, um script ou um agente de IA guarda o ficheiro, a vista atualiza-se no lugar, mantém a posição e destaca por instantes o que mudou.
- **Diffs do Git**: os dois lados de um diff de um `.docx` são mostrados corretamente.
- **Rápido e privado**: a renderização corre localmente numa thread em segundo plano; nada é enviado.
- Interface em 10 idiomas: English, 中文, Español, Português, Français, Deutsch, 日本語, 한국어, Русский, Italiano.

## Utilização

Abra qualquer ficheiro `.docx` no VS Code. Para usar o editor de texto, clique com o botão direito no ficheiro → **Abrir com…**.

| Ação | Atalho |
| --- | --- |
| Aumentar / reduzir / 100 % | `Ctrl +` / `Ctrl −` / `Ctrl 0` (ou `Ctrl` + roda do rato) |
| Página anterior / seguinte | `Shift+PageUp` / `Shift+PageDown` |
| Início / fim do documento | `Ctrl+Home` / `Ctrl+End` |
| Procurar | `Ctrl+F` |

O botão **Word** (e o comando **Abrir documento no Word**) abre o ficheiro no Microsoft Word ou na aplicação predefinida.

## Definições

| Definição | Predefinição | Descrição |
| --- | --- | --- |
| `docxNativeViewer.autoReload` | `true` | Voltar a renderizar quando o ficheiro muda no disco. |
| `docxNativeViewer.highlightChanges` | `true` | Destacar por instantes os parágrafos e tabelas que mudaram numa atualização em direto. |
| `docxNativeViewer.language` | `auto` | Idioma da interface (`auto` segue o VS Code). |

## Limitações

A paginação é calculada pelo motor do navegador, por isso uma quebra de linha pode ocasionalmente diferir do Word numa palavra, o que pode mudar uma quebra de página. Os ficheiros binários `.doc` antigos e os documentos protegidos por palavra-passe não são suportados. Objetos OLE incorporados, SmartArt (salvo se tiver uma imagem alternativa) e campos de formulário que não sejam caixas de verificação são mostrados de forma simplificada.

## Licença

MIT
