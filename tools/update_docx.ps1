# Обновляет поля (содержание, номера страниц) в report/Записка.docx через Word, подставляет число страниц,
# рисунков и таблиц в реферат, сохраняет документ и экспортирует PDF.
# Запуск из корня репозитория:  powershell -ExecutionPolicy Bypass -File tools/update_docx.ps1 -Figs 11 -Tabs 13
param([int]$Figs, [int]$Tabs, [string]$Name = 'Записка')
$root = Split-Path -Parent $PSScriptRoot
$docx = Join-Path $root "report\$Name.docx"
$pdf = Join-Path $root "report\$Name.pdf"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    Write-Output 'open'
    $doc = $word.Documents.Open($docx, $false, $false, $false)
    Write-Output 'fields'
    $doc.Fields.Update() | Out-Null
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
    Write-Output 'stats'
    $pages = $doc.ComputeStatistics(2)
    Write-Output 'replace'
    foreach ($pair in @(@('{PAGES}', "$pages"), @('{FIGS}', "$Figs"), @('{TABS}', "$Tabs"))) {
        $find = $doc.Content.Find
        $find.Execute($pair[0], $false, $false, $false, $false, $false, $true, 0, $false, $pair[1], 2) | Out-Null
    }
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
    $chars = $doc.ComputeStatistics(5)
    $doc.Save()
    Write-Output 'pdf'
    $doc.ExportAsFixedFormat($pdf, 17)
    $doc.Close()
    Write-Output "pages=$pages chars_with_spaces=$chars"
}
finally {
    $word.Quit()
}
