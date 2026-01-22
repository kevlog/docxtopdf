$word = New-Object -ComObject Word.Application
$word.Visible = $false

Get-ChildItem "C:\Users\user\Desktop\02. Dok_PL_FSD" -Filter *.doc | ForEach-Object {
    $doc = $word.Documents.Open($_.FullName)
    $pdfPath = $_.FullName -replace ".doc$", ".pdf"
    $doc.SaveAs([ref] $pdfPath, [ref] 17)
    $doc.Close()
}

$word.Quit()
