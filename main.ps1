# Jika pengen nampilin emoji, tapi tetep aja gabisa hahaha
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Buat Word COM
$word = New-Object -ComObject Word.Application
$word.Visible = $false

# Input folder dari user
$inputFolder = Read-Host "Masukkan path folder input"

# Proses semua .doc dan .docx, termasuk subfolder
Get-ChildItem $inputFolder -Include *.doc, *.docx -File -Recurse | ForEach-Object {

    # Tentukan folder output PDF di subfolder yang sama
    $fileFolder = $_.DirectoryName
    $pdfOutputFolder = Join-Path $fileFolder "pdf"

    # Buat folder pdf jika belum ada
    if (!(Test-Path $pdfOutputFolder)) {
        New-Item -ItemType Directory -Path $pdfOutputFolder -Force | Out-Null
    }

    # Path file PDF
    $pdfPath = Join-Path $pdfOutputFolder ($_.BaseName + ".pdf")
	
	# Cek apakah PDF sudah ada
	if (Test-Path $pdfPath) {
		Write-Host "[SKIP] File already exists: $($_.BaseName).pdf"
		return
	}

    Write-Host "`nProcessing: $($_.Name)"
    try {
        $doc = $word.Documents.Open($_.FullName)
        $doc.SaveAs2($pdfPath, 17)
        $doc.Close()
        Write-Host "[OK] Success: $($_.BaseName).pdf"
    } catch {
        Write-Host "[FAIL] Failed: $($_.BaseName).pdf - $_"
    }
}

$word.Quit()
Write-Host "`nAll files processed!"
Write-Host "PDF folders created inside each subfolder."
