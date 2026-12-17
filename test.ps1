# Automatski test instaliranog dodatka (pokrece Word u pozadini).
# Rezultat se upisuje u test_rezultat.txt
$ErrorActionPreference = 'Stop'
$target = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP\Cirilica.dotm'
$out    = Join-Path $PSScriptRoot 'test_rezultat.txt'
function U([string]$s) { [regex]::Unescape($s) }   # \uXXXX -> znak

$lines = New-Object System.Collections.Generic.List[string]
$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $loaded = $false
    foreach ($a in $word.AddIns) { if ($a.Name -eq 'Cirilica.dotm' -and $a.Installed) { $loaded = $true } }
    if (-not $loaded) { [void]$word.AddIns.Add($target, $true) }
    $lines.Add("Dodatak ucitan iz STARTUP: $loaded")

    $words = @('Ljubljana', (U 'NJEGO\u0160'), (U 'd\u017eep'), (U 'D\u017eemal'), 'injekcija', 'konjunkcija',
               (U 'nad\u017eivjeti'), (U 'NAD\u017dIVJETI'), (U 'pod\u017eupan'), 'djevojka', (U '\u0111ak'),
               (U '\u0107evapi'), (U '\u010dovjek'), 'konj', 'Tanjug', (U 'odje\u0107a'), (U 'LJE\u0160NJAK'),
               'Djordje','DJORDJE','takodje','izmedju','gradjevina','rodjen','rodjenu','tudjeg','andjeo','djeca','Djevojka','gdje','nedjelja','vidjeti','odjel','odjava','podjela',(U 'nadja\u010dati'),'DJ')
    foreach ($w in $words) { $arg = [string]$w; $lines.Add("$w -> " + $word.Run('TestRijec', [ref]$arg)) }

    $doc = $word.Documents.Add()
    $doc.Content.Text = (U "Djeca idu u VI razred, a XIV vijek je pro\u0161ao. Posjetite www.vlada.ba ili pi\u0161ite na info@test.ba. Windows je OS. Fajl C:\\Moji\\dokument.docx ostaje.")
    $doc.Content.InsertParagraphAfter()
    $doc.Content.InsertAfter((U "VI STE NA\u0160I PRIJATELJI"))
    $doc.Content.InsertParagraphAfter()
    $doc.Content.InsertAfter('Link: ')
    $end = $doc.Content; $end.Collapse(0); $end.Move(1, -1) | Out-Null
    [void]$doc.Hyperlinks.Add($end, 'https://primjer.ba', [Type]::Missing, [Type]::Missing, 'Klikni ovdje')
    $doc.Sections(1).Headers(1).Range.Text = (U 'Zaglavlje: Op\u0161tina Drvar')

    $lines.Add('--- original ---')
    $lines.Add($doc.Content.Text)
    $word.Selection.HomeKey(6) | Out-Null   # nista oznaceno -> cijeli dokument
    $word.Run('LatinicaUCirilicu')
    $lines.Add('--- u cirilicu ---')
    $lines.Add($doc.Content.Text)
    $lines.Add('--- zaglavlje ---')
    $lines.Add($doc.Sections(1).Headers(1).Range.Text)
    $lines.Add('--- jezik prve rijeci: ' + $doc.Words(1).LanguageID)

    $word.Selection.HomeKey(6) | Out-Null
    $word.Run('CirilicaULatinicu')
    $lines.Add('--- nazad u latinicu ---')
    $lines.Add($doc.Content.Text)
    $lines.Add('--- zaglavlje ---')
    $lines.Add($doc.Sections(1).Headers(1).Range.Text)
    $lines.Add('--- jezik prve rijeci: ' + $doc.Words(1).LanguageID)

    # samo oznaceni dio: oznaci prvu rijec i vrati je u cirilicu
    $doc.Words(1).Select()
    $word.Run('LatinicaUCirilicu')
    $lines.Add('--- samo prva rijec u cirilicu ---')
    $lines.Add($doc.Paragraphs(1).Range.Text)
    $no = 0; $doc.Close([ref]$no)

    $cw = @((U 'Љубљана'), (U 'ЉЕШЊАК'), (U 'Џемал'), (U 'ЏЕП'), (U 'Њ'), (U 'ИСТОЧНИ ДРВАР'), (U 'Ђорђе'), (U 'Ћуприја'))
    foreach ($w in $cw) { $arg = [string]$w; $lines.Add("$w -> " + $word.Run('TestRijecLat', [ref]$arg)) }
}
catch { $lines.Add("GRESKA: $_") }
finally { $no = 0; $word.Quit([ref]$no); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }

[IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true)))
Write-Host "Test zavrsen -> $out"
