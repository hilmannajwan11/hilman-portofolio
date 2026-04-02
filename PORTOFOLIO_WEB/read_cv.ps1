Add-Type -AssemblyName WindowsBase
$docxPath = Join-Path $PSScriptRoot '..\CV MEK_2526-HILMAN NAJWAN ROSYADI-0520230067.docx'
$pkg = [System.IO.Packaging.Package]::Open($docxPath)
$docPart = $pkg.GetPart([System.Uri]::new('/word/document.xml', [System.UriKind]::Relative))
$content = [System.IO.StreamReader]::new($docPart.GetStream()).ReadToEnd()
$pkg.Close()
($content -replace '<[^>]+>','') -replace '\s+',' '
