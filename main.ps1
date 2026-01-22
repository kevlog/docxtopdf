# Jika pengen nampilin emoji, tapi tetep aja gabisa hahaha
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Buat Word COM
$word = New-Object -ComObject Word.Application
$word.Visible = $false

# Input folder dari user
$inputFolder = Read-Host "Masukkan path folder input"
$outputFolder = Join-Path $inputFolder "pdf"

# Buat folder output jika belum ada
if (!(Test-Path $outputFolder)) {
    New-Item -ItemType Directory -Path $outputFolder
}

# Proses semua .doc dan .docx, termasuk subfolder
Get-ChildItem $inputFolder -Include *.doc, *.docx -File -Recurse | ForEach-Object {
    Write-Host "`nProcessing: $($_.Name)"
    try {
        $doc = $word.Documents.Open($_.FullName)
        $pdfPath = [string](Join-Path $outputFolder ($_.BaseName + ".pdf"))
		$doc.SaveAs2($pdfPath, 17)
        $doc.Close()
        Write-Host "[OK] Success: $($_.BaseName).pdf"
    } catch {
        Write-Host "[FAIL] Failed: $($_.BaseName).pdf - $_"
    }
}

$word.Quit()
Write-Host "All files processed!`nOutput folder: $outputFolder"