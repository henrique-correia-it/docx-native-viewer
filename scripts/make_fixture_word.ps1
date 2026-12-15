# Builds test/fixtures/report.docx with Microsoft Word itself (COM automation) and exports the reference
# PDF Word produces for it (test/fixtures/report.pdf), used to compare the viewer against real Word layout.
#   powershell -ExecutionPolicy Bypass -File scripts/make_fixture_word.ps1
# Requires Word for Windows. All content is fictitious.

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$fixtures = Join-Path $root 'test\fixtures'
$docxPath = Join-Path $fixtures 'report.docx'
$pdfPath = Join-Path $fixtures 'report.pdf'
$photo = Join-Path $fixtures 'photo.png'

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Add()
  $sel = $word.Selection
  function Style($id) { $sel.Style = $doc.Styles.Item($id) }
  function Para($text) { $sel.TypeText($text); $sel.TypeParagraph() }

  # Page setup: A4, 2.5 cm margins
  $doc.PageSetup.PaperSize = 7
  $cm = 28.3465
  $doc.PageSetup.TopMargin = 2.5 * $cm; $doc.PageSetup.BottomMargin = 2.5 * $cm
  $doc.PageSetup.LeftMargin = 2.5 * $cm; $doc.PageSetup.RightMargin = 2.5 * $cm

  # Header / footer with page numbers
  $sec = $doc.Sections.Item(1)
  $hdr = $sec.Headers.Item(1).Range
  $hdr.Text = "Northwind Labs`tRelatório anual 2026"
  $hdr.ParagraphFormat.Alignment = 0
  $ftr = $sec.Footers.Item(1).Range
  $ftr.Text = 'Página '
  $ftr.Collapse(0)
  $ftr.Fields.Add($ftr, 33) | Out-Null   # wdFieldPage
  $ftr = $sec.Footers.Item(1).Range
  $ftr.InsertAfter(' de ')
  $ftr.Collapse(0)
  $ftr.Fields.Add($ftr, 26) | Out-Null   # wdFieldNumPages
  $sec.Footers.Item(1).Range.ParagraphFormat.Alignment = 1

  # Title page
  Style(-63); Para('Relatório anual 2026')
  Style(-75); Para('Resultados, projetos e perspetivas')
  Style(-1)
  $sel.TypeText('Preparado pela equipa de análise. Este documento é fictício e serve para testar o visualizador.')
  $sel.TypeParagraph()
  $tocAnchor = $sel.Range
  $sel.TypeParagraph()
  $sel.InsertBreak(7)   # page break

  # Chapter 1
  Style(-2); Para('1. Introdução')
  Style(-1)
  $sel.TypeText('Este ano foi marcado por ')
  $sel.Font.Bold = 1; $sel.TypeText('crescimento sustentado'); $sel.Font.Bold = 0
  $sel.TypeText(', por ')
  $sel.Font.Italic = 1; $sel.TypeText('novos mercados'); $sel.Font.Italic = 0
  $sel.TypeText(' e por uma equipa ')
  $sel.Font.Underline = 1; $sel.TypeText('mais forte'); $sel.Font.Underline = 0
  $sel.TypeText('. As receitas subiram ')
  $sel.Font.Color = 0x0000C0; $sel.Font.Bold = 1; $sel.TypeText('18,4 %'); $sel.Font.Bold = 0; $sel.Font.Color = -16777216
  $sel.TypeText(' face a 2025')
  $doc.Footnotes.Add($sel.Range, [Type]::Missing, 'Valores auditados, sem impostos.') | Out-Null
  $sel.TypeText(', e o CO')
  $sel.Font.Subscript = 1; $sel.TypeText('2'); $sel.Font.Subscript = 0
  $sel.TypeText(' por unidade caiu para 4,2 m')
  $sel.Font.Superscript = 1; $sel.TypeText('3'); $sel.Font.Superscript = 0
  $sel.TypeText('. ')
  $sel.Range.HighlightColorIndex = 7
  $sel.TypeText('Texto realçado a amarelo.')
  $sel.Range.HighlightColorIndex = 0
  $sel.TypeParagraph()
  $sel.Range.HighlightColorIndex = 0
  Para('O texto seguinte é longo para testar a justificação e a quebra de linhas ao longo de vários parágrafos. Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.')
  $doc.Paragraphs.Item($doc.Paragraphs.Count - 1).Alignment = 3

  Style(-3); Para('1.1 Destaques')
  Style(-49)
  Para('Abertura de dois escritórios novos')
  Para('Lançamento da plataforma de dados')
  Para('Certificação ISO 27001')
  Style(-1)
  Style(-50)
  Para('Planear o orçamento')
  Para('Contratar a equipa')
  Para('Executar o plano')
  Style(-1)
  $sel.TypeText('Mais informação em ')
  $link = $doc.Hyperlinks.Add($sel.Range, 'https://example.com/relatorio', '', '', 'example.com/relatorio')
  $sel.TypeText('.')
  $sel.TypeParagraph()

  # Tab stops with dot leaders
  $p = $sel.Paragraphs.Item(1)
  $p.TabStops.ClearAll()
  $p.TabStops.Add(15 * $cm, 2, 1) | Out-Null   # right aligned, dot leader
  Para("Receita total`t142 800 €")
  Para("Custos operacionais`t96 150 €")
  $sel.Paragraphs.Item(1).TabStops.ClearAll()

  # Chapter 2: table
  Style(-2); Para('2. Resultados por região')
  Style(-1)
  $tblRange = $sel.Range
  $tbl = $doc.Tables.Add($tblRange, 6, 4)
  $tbl.Style = $doc.Styles.Item(-162)   # Grid Table 4 - Accent 1 may not exist by number; fallback below
  $data = @(
    @('Região', 'Unidades', 'Receita', 'Margem'),
    @('Norte', '120', '142 800 €', '23 %'),
    @('Centro', '340', '101 660 €', '18 %'),
    @('Lisboa', '860', '85 140 €', '31 %'),
    @('Sul', '410', '24 190 €', '27 %'),
    @('Total', '1 730', '353 790 €', '')
  )
  for ($r = 0; $r -lt 6; $r++) { for ($c = 0; $c -lt 4; $c++) { $tbl.Cell($r + 1, $c + 1).Range.Text = $data[$r][$c] } }
  $tbl.Rows.Item(1).HeadingFormat = -1
  $tbl.Cell(6, 3).Merge($tbl.Cell(6, 4))
  for ($r = 2; $r -le 6; $r++) { $tbl.Cell($r, 2).Range.ParagraphFormat.Alignment = 2; $tbl.Cell($r, 3).Range.ParagraphFormat.Alignment = 2 }
  $sel.EndKey(6) | Out-Null

  Style(-1)
  $sel.TypeParagraph()
  $sel.TypeText('Figura 1: imagem de exemplo.')
  $sel.TypeParagraph()
  $sel.InlineShapes.AddPicture($photo) | Out-Null
  $sel.TypeParagraph()

  # Equation
  $sel.TypeText('Fórmula: ')
  $eqRange = $sel.Range
  $eqRange.Text = 'x=(-b±√(b^2-4ac))/2a'
  $om = $doc.OMaths.Add($eqRange)
  $om.OMaths.Item(1).BuildUp()
  $sel.EndKey(6) | Out-Null
  $sel.TypeParagraph()

  # Text box and a shape (floating)
  $anchorRange = $sel.Range
  $tb = $doc.Shapes.AddTextbox(1, 330, 120, 170, 60, $anchorRange)
  $tb.TextFrame.TextRange.Text = 'Nota: caixa de texto flutuante.'
  $shape = $doc.Shapes.AddShape(5, 330, 200, 120, 50, $anchorRange)   # rounded rectangle
  $shape.Fill.ForeColor.RGB = 0x4F9B2E
  $shape.TextFrame.TextRange.Text = 'Forma'

  # Comment
  $c = $doc.Comments.Add($doc.Paragraphs.Item(5).Range, 'Rever estes números com a contabilidade.')

  # Landscape section with two columns
  $sel.EndKey(6) | Out-Null
  $sel.InsertBreak(2)   # next page section break
  $s2 = $doc.Sections.Item($doc.Sections.Count)
  $s2.PageSetup.Orientation = 1
  $s2.PageSetup.TextColumns.SetCount(2)
  Style(-2); Para('3. Perspetivas (secção horizontal, duas colunas)')
  Style(-1)
  for ($i = 1; $i -le 8; $i++) {
    Para("Parágrafo $i da secção em duas colunas. Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur. Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum.")
  }

  # Table of contents at the anchor on the title page
  $doc.TablesOfContents.Add($tocAnchor, $true, 1, 3) | Out-Null
  $doc.TablesOfContents.Item(1).Update()
  $doc.Fields.Update() | Out-Null

  $doc.SaveAs2([string]$docxPath, 16)
  $doc.ExportAsFixedFormat([string]$pdfPath, 17)
  $doc.Close(0)
  "OK pages=" + (Get-Item $pdfPath).Length
}
finally {
  $word.Quit([ref]0)
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}

