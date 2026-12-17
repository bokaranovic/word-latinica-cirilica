# ==========================================================================
#  BUILD: pravi Cirilica.dotm iz izvornog koda (src\) - samo za razvoj.
#  Obicni korisnici NE trebaju ovo - oni pokrecu Instaliraj.bat.
#
#  Sta radi:
#   1. privremeno ukljuci "Trust access to the VBA project object model"
#      (potrebno da se VBA kod ubaci u sablon), a na kraju ga VRATI kako je bilo
#   2. preko Worda napravi sablon Cirilica.dotm sa VBA kodom i precicama
#      Ctrl+Alt+Shift+C i Ctrl+Alt+Shift+L
#   3. u sablon doda grupu "Pismo" na kartici View (Ribbon)
#   4. ukloni licne podatke (autor) iz sablona
#   5. sa -Install kopira sablon i u Wordov STARTUP folder
#
#  Pokretanje:  powershell -ExecutionPolicy Bypass -File build.ps1 [-Install]
# ==========================================================================
param([switch]$Install)
$ErrorActionPreference = 'Stop'

$root      = $PSScriptRoot
$basFile   = Join-Path $root 'src\Transliteracija.bas'
$uiFile    = Join-Path $root 'src\customUI14.xml'
$buildDir  = $root
$buildFile = Join-Path $root 'Cirilica.dotm'
$startup   = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
$target    = Join-Path $startup 'Cirilica.dotm'
$secKey    = 'HKCU:\Software\Microsoft\Office\16.0\Word\Security'

if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    Write-Host 'Word je otvoren. Zatvorite SVE Word prozore pa pokrenite instalaciju ponovo.' -ForegroundColor Yellow
    exit 1
}

New-Item -ItemType Directory -Force -Path $startup  | Out-Null
if (Test-Path $buildFile) { Remove-Item $buildFile -Force }

# --- 1. privremeno dozvoli pristup VBA projektu (pamtimo staru vrijednost) ---
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$old = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

$word = $null
try {
    # --- 2. napravi sablon sa VBA kodom ---
    Write-Host 'Pravim sablon u Wordu...'
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Add()
    [void]$doc.VBProject.VBComponents.Import($basFile)

    # precica Ctrl+Alt+Shift+C -> Cir_Auto (snima se u sablon)
    $word.CustomizationContext = $doc
    $wdKeyControl = 512; $wdKeyAlt = 1024; $wdKeyShift = 256; $wdKeyC = 67
    $keyCode = $wdKeyControl + $wdKeyAlt + $wdKeyShift + $wdKeyC   # = BuildKeyCode(...)
    [void]$word.KeyBindings.Add(2, 'Transliteracija.LatinicaUCirilicu', $keyCode)   # 2 = wdKeyCategoryMacro
    # Ctrl+Alt+Shift+L -> cirilica u latinicu
    $keyCodeL = $wdKeyControl + $wdKeyAlt + $wdKeyShift + 76
    [void]$word.KeyBindings.Add(2, 'Transliteracija.CirilicaULatinicu', $keyCodeL)

    $fn = [string]$buildFile; $fmt = 15; $doc.SaveAs2([ref]$fn, [ref]$fmt)   # 15 = wdFormatXMLTemplateMacroEnabled (.dotm)
    $no = 0; $doc.Close([ref]$no)
}
finally {
    # --- vrati sigurnosnu postavku kako je bila (uvijek, i kad nesto pukne) ---
    # Dva puta: odmah, i ponovo kad se Word ugasi, jer je Word pri gasenju
    # moze sam ponovo upisati.
    function Restore-Vbom {
        if ($null -eq $old) { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue }
        else { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $old -Type DWord }
    }
    Restore-Vbom
    if ($word) {
        try { $no = 0; $word.Quit([ref]$no) } catch { try { $word.Quit() } catch {} }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Wait-Process -Name WINWORD -Timeout 20 -ErrorAction SilentlyContinue
    Restore-Vbom
    $now = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
    if ($now -ne $old) { Write-Host 'PAZNJA: opcija "Trust access to the VBA project object model" nije vracena!' -ForegroundColor Red }
}

# --- 3. ubaci karticu na traci (customUI) u .dotm (to je ZIP fajl) ---
Write-Host 'Dodajem karticu na traci...'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Read-Entry($zip, $name) {
    $e = $zip.GetEntry($name)
    $sr = New-Object System.IO.StreamReader($e.Open())
    $t = $sr.ReadToEnd(); $sr.Close(); return $t
}
function Write-Entry($zip, $name, [string]$text) {
    $old = $zip.GetEntry($name); if ($old) { $old.Delete() }
    $e = $zip.CreateEntry($name)
    $sw = New-Object System.IO.StreamWriter($e.Open(), $utf8)
    $sw.Write($text); $sw.Close()
}

$zip = [System.IO.Compression.ZipFile]::Open($buildFile, 'Update')
try {
    Write-Entry $zip 'customUI/customUI14.xml' ([IO.File]::ReadAllText($uiFile, [Text.Encoding]::UTF8))

    $rels = Read-Entry $zip '_rels/.rels'
    if ($rels -notmatch 'customUI14\.xml') {
        $rel = '<Relationship Id="rIdCirilicaUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
        $rels = $rels.Replace('</Relationships>', $rel + '</Relationships>')
        Write-Entry $zip '_rels/.rels' $rels
    }

    $ct = Read-Entry $zip '[Content_Types].xml'
    if ($ct -notmatch 'Extension="xml"') {
        $ct = $ct.Replace('<Default ', '<Default Extension="xml" ContentType="application/xml"/><Default ')
        Write-Entry $zip '[Content_Types].xml' $ct
    }

    # ukloni licne podatke (ime autora) iz metapodataka
    $core = Read-Entry $zip 'docProps/core.xml'
    $core = $core -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>'
    $core = $core -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>'
    $core = $core -replace '<dc:title>[^<]*</dc:title>', '<dc:title>Latinica - Cirilica</dc:title>'
    Write-Entry $zip 'docProps/core.xml' $core
}
finally { $zip.Dispose() }

Write-Host "Napravljeno: $buildFile" -ForegroundColor Green
if (-not $Install) { exit 0 }

# --- 5. kopiraj u STARTUP (trajno ucitavanje) ---
Copy-Item $buildFile $target -Force
Write-Host "Instalirano: $target" -ForegroundColor Green
Write-Host 'Otvorite Word -> kartica View (Prikaz) -> grupa "Pismo".'
Write-Host 'Precice: Ctrl+Alt+Shift+C (u cirilicu), Ctrl+Alt+Shift+L (u latinicu)'
