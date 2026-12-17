Attribute VB_Name = "Transliteracija"
'==========================================================================
'  LATINICA <-> CIRILICA   (srpski jezik, ijekavica, Bosna i Hercegovina)
'  Word 2016 / 2019 / 2021 / 2024 / Microsoft 365
'
'  Sta radi:
'   - pretvara oznaceni tekst ili cijeli dokument (ukljucujuci zaglavlja,
'     podnozja, fusnote, komentare i tekstualne okvire)
'   - lj, nj, dz(z sa kvakom) -> jedno slovo (lj, nj, dz u cirilici),
'     osim u izuzecima (injekcija, konjunkcija, nadzivjeti, podzupan...)
'   - "dj" umjesto slova d-crtica postaje jedno slovo (Djordje, takodje,
'     gradjevina), a u ijekavskim rijecima i iza prefiksa ostaje D+J
'     (djeca, djevojka, gdje, odjeca, podjela, odjava)
'   - NE dira: strane rijeci (sa q, w, x, y), web i e-mail adrese,
'     putanje do fajlova, hiperlinkove i rimske brojeve (VI, XIV, III)
'   - pretvorenom tekstu postavlja jezik "srpski (cirilica, BiH)"
'   - cijela pretvorba se ponistava jednim Ctrl+Z
'   - obrnuto: cirilica -> latinica (Lj/LJ, Nj/NJ, Dz/DZ prema velicini slova)
'   - bez oznake pretvara cijeli dokument, sa oznakom samo oznaceno
'
'  Napomena: kod je namjerno pisan samo ASCII znakovima, a sva nasa i
'  cirilicna slova se prave preko ChrW(), jer VBA editor ne podrzava
'  Unicode u izvornom kodu.
'==========================================================================
Option Explicit

' Jezik "Serbian (Cyrillic, Bosnia and Herzegovina)" = sr-Cyrl-BA
Private Const LANG_SR_CYRL_BA As Long = 7194
' Jezik "Serbian (Latin, Bosnia and Herzegovina)" = sr-Latn-BA
Private Const LANG_SR_LATN_BA As Long = 6170

' --------------------------------------------------------------------------
' IZUZECI: dijelovi rijeci (malim slovima) u kojima "lj", "nj" ili "dz"
' NISU jedno slovo nego dva (npr. in-jekcija, nad-zivjeti).
' U ovoj listi "dz" znaci "d" + "z sa kvakom". Razdvojeno znakom |
' Slobodno dopisi svoje izuzetke.
' --------------------------------------------------------------------------
Private Const IZUZECI As String = _
    "injek|injun|konjug|konjunk|konjekt|vanjezi|vanjevrop|tanjug|benjamin|" & _
    "nadzanj|nadziv|nadznj|podzup|podzanr|podznj|predzel"

' --------------------------------------------------------------------------
' Slovo D-crtica napisano kao "dj" (Djordje, takodje, izmedju).
' Pravilo:  dj + bilo sta osim "e"  -> jedno slovo (vodja, medju, dodji)
'           dje                     -> D+J (djeca, vidjeti, nedjelja)
' DJ_DVA:   rijeci u kojima je ipak D+J      (jace od svega ostalog)
' DJ_JEDNO: rijeci sa "dje" gdje je jedno slovo (rodjen, takodje, tudjeg)
' Pisi bez kvacica (c, s, z). ^ = pocetak rijeci, $ = kraj rijeci.
' --------------------------------------------------------------------------
Private Const DJ_DVA As String = _
    "^dj$|^dje$|gdje|ovdje|ondje|vidje$|sjedje$|zudje$|zudji|adjunk|" & _
    "^odja|^odju|odjav|podjar|podjah|podjas|nadjac|nadjah|nadjun|" & _
    "predjun|predjubi|koadj|^odjen|preodjen|zaodjen|razodjen|" & _
    "^zadjen|^udjen|^djenu|nadjenut|nadjenul|nadjenuo|nadjenuv|" & _
    "nadjenem|nadjenes"
Private Const DJ_JEDNO As String = _
    "djen|djer|dje$|djem$|djes$|djemo$|djete$|djeg$|djega$|djemu$|" & _
    "andjel|andjeo|rdjev|radjev|djevrek|medjed"

' Znakovi koji razdvajaju "komade" teksta (razmak, tab, novi red, celija...)
Private mSep As String
Private mLetters As String          ' sva latinicna slova
Private mCyrLetters As String       ' sva srpska cirilicna slova
Private mRev(0 To &H45F) As String  ' cirilicni kod -> latinica
Private mToCyr As Boolean           ' smjer: True = u cirilicu, False = u latinicu

Private mMap(0 To 383) As Long      ' latinicni kod -> cirilicni kod
Private mIsLat(0 To 383) As Boolean ' da li je kod latinicno slovo
Private mExc() As String            ' izuzeci (sa pravim z-kvakom)
Private mDjDva() As String          ' DJ_DVA, razdvojeno
Private mDjJedno() As String        ' DJ_JEDNO, razdvojeno
Private mInit As Boolean
Private mSafe As Boolean            ' opseg ima komentare, obiljezivace i sl.
Private mWhere As String            ' gdje se trenutno radi (za poruku o gresci)
Private mLastError As String        ' greska zadnje pretvorbe (prazno = u redu)
Private mCount As Long              ' broj pretvorenih rijeci

'==========================================================================
'  JAVNE KOMANDE
'==========================================================================

' LATINICA -> CIRILICA  (dugme na kartici View, precica Ctrl+Alt+Shift+C)
' Ako je nesto oznaceno - pretvara oznaceno, inace cijeli dokument.
Public Sub LatinicaUCirilicu()
    If Documents.Count = 0 Then Exit Sub
    RunConversion Not HasSelection(), True
End Sub

' CIRILICA -> LATINICA  (dugme na kartici View, precica Ctrl+Alt+Shift+L)
Public Sub CirilicaULatinicu()
    If Documents.Count = 0 Then Exit Sub
    RunConversion Not HasSelection(), False
End Sub

' Stari nazivi (zbog kompatibilnosti)
Public Sub Cir_Auto()
    LatinicaUCirilicu
End Sub

Public Sub Lat_Auto()
    CirilicaULatinicu
End Sub

' --- Pozivi sa trake (Ribbon) ---
Public Sub Rb_LatCir(control As Object)
    LatinicaUCirilicu
End Sub

Public Sub Rb_CirLat(control As Object)
    CirilicaULatinicu
End Sub

' --- Za testiranje: pretvara jednu rijec ---
Public Function TestRijec(ByVal s As String) As String
    InitTables
    TestRijec = ToCyr(s)
End Function

' --- Za testiranje: greska zadnje pretvorbe ---
Public Function ZadnjaGreska() As String
    ZadnjaGreska = mLastError
End Function

Public Function TestRijecLat(ByVal s As String) As String
    InitTables
    TestRijecLat = ToLat(s)
End Function

'==========================================================================
'  GLAVNA LOGIKA
'==========================================================================

Private Function HasSelection() As Boolean
    HasSelection = Not (Selection.Type = wdSelectionIP Or Len(Selection.Range.Text) = 0)
End Function

Private Sub RunConversion(ByVal wholeDoc As Boolean, ByVal toCyrillic As Boolean)
    Dim story As Range, part As Range
    Dim errText As String
    Dim undoOpen As Boolean, oldHidden As Boolean, hiddenSet As Boolean

    On Error GoTo Fail
    InitTables
    mCount = 0
    mLastError = ""
    mToCyr = toCyrillic

    Application.ScreenUpdating = False
    If mToCyr Then
        Application.UndoRecord.StartCustomRecord "Latinica u cirilicu"
    Else
        Application.UndoRecord.StartCustomRecord "Cirilica u latinicu"
    End If
    undoOpen = True
    ' vidi i skrivene obiljezivace (sadrzaj, unakrsne reference)
    oldHidden = ActiveDocument.Bookmarks.ShowHidden
    ActiveDocument.Bookmarks.ShowHidden = True
    hiddenSet = True

    If wholeDoc Then
        ' Sve "price" dokumenta: glavni tekst, zaglavlja, podnozja,
        ' fusnote, komentari, tekstualni okviri...
        For Each story In ActiveDocument.StoryRanges
            Set part = story
            Do While Not part Is Nothing
                ProcessStory part
                Set part = part.NextStoryRange
            Loop
        Next story
    Else
        ProcessStory Selection.Range
    End If

    ResetFind ActiveDocument.Content

Done:
    If hiddenSet Then ActiveDocument.Bookmarks.ShowHidden = oldHidden
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True
    Application.StatusBar = "Pretvaranje pisma: pretvoreno rijeci: " & mCount
    If Len(errText) > 0 Then
        mLastError = errText
        ' kad je Word skriven (automatizacija) dijalog bi ga zaglavio
        If Application.Visible Then
            MsgBox "Doslo je do greske:" & vbCr & errText & vbCr & vbCr & _
                   "Sve sto je promijenjeno mozete vratiti sa Ctrl+Z.", vbExclamation, "Pretvaranje pisma"
        End If
    End If
    Exit Sub

Fail:
    errText = Err.Description & " [" & mWhere & "]"
    Resume Done
End Sub

' --------------------------------------------------------------------------
' BRZI NACIN: pasus se procita jednom, pretvori u memoriji i upise sa sto
' manje izmjena (obicno jednom). Word je spor kad dobije hiljade sitnih
' izmjena, a makroi rade samo u jednoj niti, pa je ovo glavno ubrzanje.
' Pasusi sa poljima, linkovima, slikama, komentarima, obiljezivacima i sl.
' idu starim nacinom (ProcessRange, rijec po rijec) da se nista ne osteti.
' --------------------------------------------------------------------------
Private Sub ProcessStory(ByVal target As Range)
    Dim para As Paragraph, pr As Range, n As Long, lastStart As Long
    Dim slow As Boolean, special As Boolean

    If target Is Nothing Then Exit Sub
    If target.Start >= target.End Then Exit Sub

    ' uz ukljuceno pracenje izmjena ostaje rijec po rijec (citljivije izmjene)
    slow = ActiveDocument.TrackRevisions
    ' ako u cijelom opsegu nema nista posebno, ne provjeravaj svaki pasus
    special = HasSpecial(target)
    mSafe = special

    Set para = target.Paragraphs(1)
    Do While Not para Is Nothing
        Set pr = para.Range
        mWhere = "dio " & target.StoryType & ", pasus " & (n + 1) & ", upis"
        If pr.Start >= target.End Then Exit Do
        If target.StoryType = wdCommentsStory Then
            ' u tekstu komentara se Word zna zaglaviti na pretrazi (Find), pa se
            ' ide samo brzim nacinom; komentar sa poljem/linkom ostaje kakav jeste
            FastParagraph pr, target
        ElseIf slow Then
            ProcessRange Clip(pr, target)
        ElseIf special And HasSpecial(pr) Then
            ProcessRange Clip(pr, target)
        ElseIf Not FastParagraph(pr, target) Then
            ProcessRange Clip(pr, target)
        End If
        n = n + 1
        If (n Mod 100) = 0 Then
            Application.StatusBar = "Pretvaranje pisma: " & mCount & " rijeci..."
        End If
        mWhere = "dio " & target.StoryType & ", poslije pasusa " & n
        lastStart = pr.Start
        Set para = para.Next
        If Not para Is Nothing Then
            If para.Range.Start <= lastStart Then
                Err.Raise vbObjectError + 515, , "Obrada ne napreduje (pasusi), " & para.Range.Start & " <= " & lastStart
            End If
        End If
    Loop
End Sub

' Presjek pasusa i zadanog opsega
Private Function Clip(ByVal pr As Range, ByVal target As Range) As Range
    Dim r As Range, s As Long, e As Long
    s = pr.Start: e = pr.End
    If target.Start > s Then s = target.Start
    If target.End < e Then e = target.End
    Set r = pr.Duplicate
    r.SetRange s, e
    Set Clip = r
End Function

' Ima li u opsegu icega sto bi se prepisivanjem teksta moglo ostetiti.
' Ako Word za neki dio teksta ne podrzava provjeru, racunamo da ima.
Private Function HasSpecial(ByVal r As Range) As Boolean
    On Error GoTo Nesigurno
    HasSpecial = True
    If r.Fields.Count > 0 Then Exit Function
    If r.Hyperlinks.Count > 0 Then Exit Function
    If r.Bookmarks.Count > 0 Then Exit Function
    If r.InlineShapes.Count > 0 Then Exit Function
    If r.ContentControls.Count > 0 Then Exit Function
    If r.Revisions.Count > 0 Then Exit Function
    If r.OMaths.Count > 0 Then Exit Function
    If r.ShapeRange.Count > 0 Then Exit Function
    If r.StoryType <> wdCommentsStory Then
        If r.Comments.Count > 0 Then Exit Function
    End If
    HasSpecial = False
    Exit Function
Nesigurno:
    HasSpecial = True
End Function

' Pretvara jedan pasus. Vraca False ako pasus treba obraditi starim nacinom.
Private Function FastParagraph(ByVal pr As Range, ByVal target As Range) As Boolean
    Dim body As String, p0 As Long, n As Long, i As Long, j As Long, k As Long
    Dim selA As Long, selB As Long, a As Long, b As Long, cnt As Long
    Dim ws() As Long, we() As Long, nw() As String
    Dim w As String, t As String, lowPara As Boolean, first As Long

    body = pr.Text
    ' skini oznaku kraja pasusa / celije (CR, odnosno CR + BEL)
    Do While Len(body) > 0
        If InStr(vbCr & Chr$(7), Right$(body, 1)) = 0 Then Exit Do
        body = Left$(body, Len(body) - 1)
    Loop
    n = Len(body)
    If n = 0 Then FastParagraph = True: Exit Function

    ' znak u tekstu mora tacno odgovarati poziciji u dokumentu
    ' (zadnji pasus ili celija: oznaka kraja zauzima jedno mjesto)
    p0 = pr.Start
    ' komentar na pocetku ima skriven znak koji se ne vidi u tekstu
    If pr.StoryType = wdCommentsStory And pr.End - p0 = n + 2 Then p0 = p0 + 1
    If pr.End - p0 <> n + 1 Then Exit Function

    FastParagraph = True
    selA = target.Start - p0 + 1              ' prvi oznaceni znak
    selB = target.End - p0                    ' zadnji oznaceni znak
    lowPara = (body <> UCase$(body))

    ' 1) nadji rijeci i pripremi njihov novi oblik
    ReDim ws(1 To n): ReDim we(1 To n): ReDim nw(1 To n)
    i = 1
    Do While i <= n
        If IsOurLetter(AscW(Mid$(body, i, 1)) And &HFFFF&) Then
            j = i
            Do While j < n
                If Not IsOurLetter(AscW(Mid$(body, j + 1, 1)) And &HFFFF&) Then Exit Do
                j = j + 1
            Loop
            a = i: If selA > a Then a = selA
            b = j: If selB < b Then b = selB
            If a <= b Then
                w = Mid$(body, a, b - a + 1)
                If mToCyr Then
                    If KeepLatin(body, i, j, lowPara) Then t = w Else t = ToCyr(w)
                Else
                    t = ToLat(w)
                End If
                If t <> w Then
                    cnt = cnt + 1
                    ws(cnt) = a: we(cnt) = b: nw(cnt) = t
                End If
            End If
            i = j
        End If
        i = i + 1
    Loop
    If cnt = 0 Then Exit Function

    ' 2) upisi od kraja prema pocetku, da se ranije pozicije ne pomjere
    k = cnt
    Do While k >= 1
        first = k
        Do While first > 1
            If HasBreak(Mid$(body, we(first - 1) + 1, ws(first) - we(first - 1) - 1)) Then Exit Do
            first = first - 1
        Loop
        WriteWords pr, p0, body, ws, we, nw, first, k
        k = first - 1
    Loop
    mCount = mCount + cnt
End Function

' Upisuje rijeci a..b jednom izmjenom ako je formatiranje isto,
' inace dijeli na pola dok ne dodje do dijelova istog formata.
Private Sub WriteWords(ByVal pr As Range, ByVal p0 As Long, ByRef body As String, _
                       ws() As Long, we() As Long, nw() As String, _
                       ByVal a As Long, ByVal b As Long)
    Dim r As Range, s As String, k As Long, m As Long

    Set r = pr.Duplicate
    r.SetRange p0 + ws(a) - 1, p0 + we(b)
    If a < b Then
        If Not SameFormat(r) Then
            m = (a + b) \ 2
            WriteWords pr, p0, body, ws, we, nw, m + 1, b
            WriteWords pr, p0, body, ws, we, nw, a, m
            Exit Sub
        End If
    End If

    s = nw(a)
    For k = a + 1 To b
        s = s & Mid$(body, we(k - 1) + 1, ws(k) - we(k - 1) - 1) & nw(k)
    Next k
    If mSafe Then PutText r, s Else r.Text = s
    If mToCyr Then r.LanguageID = LANG_SR_CYRL_BA Else r.LanguageID = LANG_SR_LATN_BA
End Sub

' Mijenja tekst opsega tako da komentari i obiljezivaci zakaceni tacno na tu
' rijec ostanu: novi tekst se umetne UNUTAR starog, pa se stari obrise.
' (Obicno r.Text = s bi obrisalo i komentar/obiljezivac.)
Private Sub PutText(ByVal r As Range, ByVal s As String)
    Dim q As Range, a As Long, b As Long, n As Long

    ' Obicna zamjena: uz pracenje izmjena (stari tekst ionako ostaje) i u
    ' samom tekstu komentara (tu se Word zaglavi na umetanju unutar rijeci)
    If ActiveDocument.TrackRevisions Or r.StoryType = wdCommentsStory Then
        r.Text = s
        Exit Sub
    End If

    a = r.Start: b = r.End: n = Len(s)
    Set q = r.Duplicate
    If b - a >= 2 Then
        q.SetRange a + 1, a + 1
        q.InsertAfter s
        q.SetRange a + 1 + n, b + n
        q.Text = ""
        q.SetRange a, a + 1
        q.Text = ""
    Else
        ' jedno slovo: komentar samo na tom slovu se ne moze sacuvati,
        ' pa tada slovo ostaje kakvo jeste
        If OnlyCommented(r) Then Exit Sub
        q.InsertBefore s
        q.SetRange a + n, b + n
        q.Text = ""
    End If
    r.SetRange a, a + n
End Sub

' Da li je neki komentar zakacen tacno na ovaj opseg
' (u fusnotama i slicno Word ne podrzava komentare i javlja gresku = nema ih)
Private Function OnlyCommented(ByVal r As Range) As Boolean
    Dim sc As Range
    On Error GoTo Nema
    If r.Comments.Count > 0 Then
        Set sc = r.Comments(1).Scope
        OnlyCommented = (sc.Start = r.Start And sc.End = r.End)
    End If
Nema:
End Function

' Da li cijeli opseg ima isto formatiranje (Word za mijesano vraca 9999999)
Private Function SameFormat(ByVal r As Range) As Boolean
    Const MIX As Long = 9999999
    On Error GoTo Razlicito
    With r.Font
        If Len(.Name) = 0 Then Exit Function
        If .Size = MIX Or .Bold = MIX Or .Italic = MIX Then Exit Function
        If .Underline = MIX Or .UnderlineColor = MIX Or .Color = MIX Then Exit Function
        If .StrikeThrough = MIX Or .DoubleStrikeThrough = MIX Then Exit Function
        If .Superscript = MIX Or .Subscript = MIX Then Exit Function
        If .SmallCaps = MIX Or .AllCaps = MIX Or .Hidden = MIX Then Exit Function
        If .Spacing = MIX Or .Position = MIX Or .Scaling = MIX Or .Kerning = MIX Then Exit Function
        If .Shading.BackgroundPatternColor = MIX Then Exit Function
    End With
    If r.HighlightColorIndex = MIX Then Exit Function
    If r.CharacterStyle Is Nothing Then Exit Function
    SameFormat = True
Razlicito:
End Function

' Znakovi izmedju rijeci koje nikad ne prepisujemo: kontrolni znakovi
' (tab, novi red, fusnota...), "(" jer se tako cita i ubaceni simbol,
' "/" jer se tako moze citati slika, te posebni Unicode znakovi.
Private Function HasBreak(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 32 Or c = 40 Or c = 47 Or c >= &HD800& Then
            HasBreak = True
            Exit Function
        End If
    Next i
End Function

' Da li je znak slovo pisma iz kojeg pretvaramo
Private Function IsOurLetter(ByVal c As Long) As Boolean
    If mToCyr Then
        If c <= 383 Then IsOurLetter = mIsLat(c)
    Else
        If c <= &H45F Then IsOurLetter = (Len(mRev(c)) > 0)
    End If
End Function

' Rijec (znakovi i..j pasusa) koja ostaje latinicom - ista pravila kao ShouldConvert
Private Function KeepLatin(ByRef body As String, ByVal i As Long, ByVal j As Long, _
                           ByVal lowPara As Boolean) As Boolean
    Dim w As String
    KeepLatin = True
    w = Mid$(body, i, j - i + 1)
    If HasForeignLetters(w) Then Exit Function
    If lowPara Then
        If IsRoman(w) Then Exit Function
    End If
    Do While i > 1
        If InStr(1, mSep, Mid$(body, i - 1, 1), vbBinaryCompare) > 0 Then Exit Do
        i = i - 1
    Loop
    Do While j < Len(body)
        If InStr(1, mSep, Mid$(body, j + 1, 1), vbBinaryCompare) > 0 Then Exit Do
        j = j + 1
    Loop
    KeepLatin = LooksLikeAddress(LCase$(Mid$(body, i, j - i + 1)))
End Function

' SPORI NACIN: prolazi rijec po rijec (samo za pasuse sa posebnim sadrzajem)
Private Sub ProcessRange(ByVal target As Range)
    Dim r As Range, txt As String, nw As String
    Dim steps As Long, maxSteps As Long

    If target Is Nothing Then Exit Sub
    If target.Start >= target.End Then Exit Sub

    Set r = target.Duplicate
    r.Collapse wdCollapseStart
    With r.Find
        .ClearFormatting
        If mToCyr Then
            .Text = "[" & mLetters & "]"
        Else
            .Text = "[" & mCyrLetters & "]"
        End If
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
    End With

    ' zastita od beskonacne petlje: rijeci ne moze biti vise nego znakova
    maxSteps = target.End - target.Start + 1
    Do While r.Find.Execute
        steps = steps + 1
        If steps > maxSteps Then
            Err.Raise vbObjectError + 514, , "Obrada ne napreduje (rijeci), znak " & r.Start & ", opseg " & target.Start & "-" & target.End & ", tekst '" & Left$(txt, 20) & "'"
        End If
        ' Find nastavlja do kraja price - stani na kraju zadanog opsega
        If r.Start >= target.End Then Exit Do
        ' nadjeno je prvo slovo - prosiri do kraja rijeci
        If mToCyr Then
            r.MoveEndWhile Cset:=mLetters, Count:=wdForward
        Else
            r.MoveEndWhile Cset:=mCyrLetters, Count:=wdForward
        End If
        If r.End > target.End Then r.End = target.End

        txt = r.Text
        ' oznaka komentara zauzima mjesto, a ne vidi se u tekstu: skrati opseg
        ' da je ne zahvati, inace bi se komentar obrisao zajedno sa rijeci
        Do While r.End - r.Start > Len(txt) And r.End - r.Start > 1
            r.End = r.End - 1
            txt = r.Text
        Loop
        If mToCyr Then
            If ShouldConvert(r, txt) Then nw = ToCyr(txt) Else nw = txt
        Else
            nw = ToLat(txt)
        End If
        If nw <> txt Then
            PutText r, nw
            If mToCyr Then r.LanguageID = LANG_SR_CYRL_BA Else r.LanguageID = LANG_SR_LATN_BA
            mCount = mCount + 1
            If (mCount Mod 500) = 0 Then
                Application.StatusBar = "Pretvaranje pisma: " & mCount & " rijeci..."
            End If
        End If
        r.Collapse wdCollapseEnd
    Loop
End Sub

' Odlucuje da li rijec treba pretvoriti
Private Function ShouldConvert(ByVal r As Range, ByVal txt As String) As Boolean
    Dim c As Range, chunk As String

    ShouldConvert = False

    ' 1) strana rijec (q, w, x, y nema u nasoj abecedi)
    If HasForeignLetters(txt) Then Exit Function

    ' 2) tekst hiperlinka
    If r.Hyperlinks.Count > 0 Then Exit Function

    ' 3) "komad" teksta do prvog razmaka: web/e-mail adresa, putanja...
    Set c = r.Duplicate
    c.MoveStartUntil Cset:=mSep, Count:=wdBackward
    c.MoveEndUntil Cset:=mSep, Count:=wdForward
    chunk = LCase$(c.Text)
    If LooksLikeAddress(chunk) Then Exit Function

    ' 4) rimski broj (VI, XIV, MMXXVI) - osim u naslovima pisanim VELIKIM slovima
    If IsRoman(txt) Then
        If ParagraphHasLowercase(r) Then Exit Function
    End If

    ShouldConvert = True
End Function

'==========================================================================
'  PRETVARANJE JEDNE RIJECI
'==========================================================================

Private Function ToCyr(ByVal s As String) As String
    Dim n As Long, i As Long, k As Long, p As Long
    Dim lowS As String, two As String, ch As String
    Dim noDig() As Boolean, m As Long, code As Long
    Dim isUp As Boolean, outS As String, stem As String

    n = Len(s)
    If n = 0 Then Exit Function
    lowS = LCase$(s)
    ReDim noDig(1 To n + 1)

    ' Oznaci digrafe koji su u izuzecima (npr. in-jekcija)
    For k = LBound(mExc) To UBound(mExc)
        stem = mExc(k)
        If Len(stem) > 1 Then
            p = InStr(1, lowS, stem, vbBinaryCompare)
            Do While p > 0
                MarkStem noDig, p, stem
                p = InStr(p + 1, lowS, stem, vbBinaryCompare)
            Loop
        End If
    Next k

    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        isUp = (ch <> Mid$(lowS, i, 1))

        ' Digrafi: lj, nj, dz(kvaka)
        If i < n And Not noDig(i) Then
            two = Mid$(lowS, i, 2)
            If two = "lj" Then
                outS = outS & IIf(isUp, ChrW(&H409), ChrW(&H459))
                i = i + 2
                GoTo NextChar
            ElseIf two = "nj" Then
                outS = outS & IIf(isUp, ChrW(&H40A), ChrW(&H45A))
                i = i + 2
                GoTo NextChar
            ElseIf two = "d" & ChrW(&H17E) Then
                outS = outS & IIf(isUp, ChrW(&H40F), ChrW(&H45F))
                i = i + 2
                GoTo NextChar
            ElseIf two = "dj" Then
                If DjJednoSlovo(lowS, i) Then
                    outS = outS & IIf(isUp, ChrW(&H402), ChrW(&H452))
                    i = i + 2
                    GoTo NextChar
                End If
            End If
        End If

        ' Pojedinacno slovo
        code = AscW(ch) And &HFFFF&
        m = 0
        If code <= 383 Then m = mMap(code)
        If m <> 0 Then
            outS = outS & ChrW(m)
        Else
            outS = outS & ch
        End If
        i = i + 1
NextChar:
    Loop

    ToCyr = outS
End Function

' Da li je "dj" na mjestu i (u rijeci malim slovima) zapravo slovo D-crtica
Private Function DjJednoSlovo(ByVal lowS As String, ByVal i As Long) As Boolean
    Dim w As String
    ' bez kvacica, da isto radi i za tekst pisan "osisanom" latinicom
    w = Replace(Replace(lowS, ChrW(&H10D), "c"), ChrW(&H107), "c")
    w = Replace(Replace(w, ChrW(&H161), "s"), ChrW(&H17E), "z")
    w = "^" & w & "$"
    i = i + 1                               ' pomak zbog "^"
    If PokrivaDj(w, i, mDjDva) Then Exit Function
    If Mid$(w, i + 2, 1) <> "e" Then
        DjJednoSlovo = True
    Else
        DjJednoSlovo = PokrivaDj(w, i, mDjJedno)
    End If
End Function

' Da li neki obrazac iz liste obuhvata bas ovo "dj" (pozicija p)
Private Function PokrivaDj(ByVal w As String, ByVal p As Long, ByRef lista() As String) As Boolean
    Dim k As Long, q As Long
    For k = LBound(lista) To UBound(lista)
        q = InStr(1, w, lista(k), vbBinaryCompare)
        Do While q > 0 And q <= p
            If q + Len(lista(k)) >= p + 2 Then PokrivaDj = True: Exit Function
            q = InStr(q + 1, w, lista(k), vbBinaryCompare)
        Loop
    Next k
End Function

' Cirilica -> latinica za jednu rijec.
' Lj/Nj/Dz: "LJ" ako je rijec pisana VELIKIM slovima, inace "Lj" (Ljubljana).
Private Function ToLat(ByVal s As String) As String
    Dim n As Long, i As Long, ch As String, code As Long, outS As String
    Dim lat As String, nextUp As Boolean, prevUp As Boolean, nx As String

    n = Len(s)
    For i = 1 To n
        ch = Mid$(s, i, 1)
        code = AscW(ch) And &HFFFF&
        lat = ""
        If code <= UBound(mRev) Then lat = mRev(code)
        If Len(lat) = 0 Then
            outS = outS & ch
        ElseIf Len(lat) = 2 And code < &H410 Then
            ' veliko Lj / Nj / Dz
            nextUp = False: prevUp = False
            If i < n Then
                nx = Mid$(s, i + 1, 1)
                nextUp = (nx <> LCase$(nx))
            ElseIf i > 1 Then
                nx = Mid$(s, i - 1, 1)
                prevUp = (nx <> LCase$(nx))
            End If
            If nextUp Or prevUp Then
                outS = outS & UCase$(lat)
            Else
                outS = outS & lat
            End If
        Else
            outS = outS & lat
        End If
    Next i
    ToLat = outS
End Function

' Oznacava pozicije digrafa unutar pronadjenog izuzetka
Private Sub MarkStem(noDig() As Boolean, ByVal p As Long, ByVal stem As String)
    Dim k As Long, two As String
    For k = 1 To Len(stem) - 1
        two = Mid$(stem, k, 2)
        If two = "lj" Or two = "nj" Or two = "d" & ChrW(&H17E) Then
            noDig(p + k - 1) = True
        End If
    Next k
End Sub

'==========================================================================
'  POMOCNE FUNKCIJE
'==========================================================================

Private Sub InitTables()
    Dim lat As Variant, cyr As Variant, i As Long, lc As Long, cc As Long
    Dim parts As Variant

    If mInit Then Exit Sub

    ' Velika slova: latinica -> cirilica
    '        A     B     C     D     E     F     G     H     I     J
    lat = Array(65, 66, 67, 68, 69, 70, 71, 72, 73, 74, _
                75, 76, 77, 78, 79, 80, 82, 83, 84, 85, 86, 90, _
                &H10C, &H106, &H110, &HD0, &H160, &H17D)
    '        K     L     M     N     O     P     R     S     T     U     V     Z
    '        C(kvaka) C(crtica) D(crtica) D(eth) S(kvaka) Z(kvaka)
    cyr = Array(&H410, &H411, &H426, &H414, &H415, &H424, &H413, &H425, &H418, &H408, _
                &H41A, &H41B, &H41C, &H41D, &H41E, &H41F, &H420, &H421, &H422, &H423, &H412, &H417, _
                &H427, &H40B, &H402, &H402, &H428, &H416)

    For i = LBound(lat) To UBound(lat)
        ' veliko slovo
        mMap(lat(i)) = cyr(i)
        ' malo latinicno slovo: ASCII i Eth +32, ostala (C, S, Z, D sa kvakom/crticom) +1
        If lat(i) < 256 Then lc = lat(i) + 32 Else lc = lat(i) + 1
        ' malo cirilicno slovo: A..Sh +32, Dj/J/Lj/Nj/Ch/Dz +80
        If cyr(i) < &H410 Then cc = cyr(i) + &H50 Else cc = cyr(i) + &H20
        mMap(lc) = cc
        ' obrnuto (cirilica -> latinica); Eth (&HD0) preskacemo, Dj ide na D-crticu
        If lat(i) <> &HD0 Then
            mRev(cyr(i)) = ChrW(lat(i))
            mRev(cc) = ChrW(lc)
            mCyrLetters = mCyrLetters & ChrW(cyr(i)) & ChrW(cc)
        End If
    Next i

    ' Lj, Nj, Dz (velika i mala)
    mRev(&H409) = "Lj": mRev(&H459) = "lj"
    mRev(&H40A) = "Nj": mRev(&H45A) = "nj"
    mRev(&H40F) = "D" & ChrW(&H17E): mRev(&H45F) = "d" & ChrW(&H17E)
    mCyrLetters = mCyrLetters & ChrW(&H409) & ChrW(&H459) & ChrW(&H40A) & _
                  ChrW(&H45A) & ChrW(&H40F) & ChrW(&H45F)

    mDjDva = Split(DJ_DVA, "|")
    mDjJedno = Split(DJ_JEDNO, "|")

    ' Izuzeci: "dz" u listi znaci d + z sa kvakom
    parts = Split(IZUZECI, "|")
    ReDim mExc(0 To UBound(parts))
    For i = 0 To UBound(parts)
        mExc(i) = Replace(Trim$(LCase$(parts(i))), "dz", "d" & ChrW(&H17E))
    Next i

    mSep = " " & vbTab & vbCr & vbLf & Chr(7) & Chr(11) & Chr(12) & Chr(13) & _
           ChrW(&HA0) & ChrW(&H2002) & ChrW(&H2003) & ChrW(&H2009)

    ' Sva latinicna slova (ukljucujuci q, w, x, y da strane rijeci ostanu cijele)
    mLetters = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz" & _
        ChrW(&H10C) & ChrW(&H10D) & ChrW(&H106) & ChrW(&H107) & _
        ChrW(&H110) & ChrW(&H111) & ChrW(&HD0) & ChrW(&HF0) & _
        ChrW(&H160) & ChrW(&H161) & ChrW(&H17D) & ChrW(&H17E)

    For i = 1 To Len(mLetters)
        mIsLat(AscW(Mid$(mLetters, i, 1))) = True
    Next i

    mInit = True
End Sub

Private Function HasForeignLetters(ByVal s As String) As Boolean
    HasForeignLetters = (InStr(1, s, "q", vbTextCompare) > 0) Or _
                        (InStr(1, s, "w", vbTextCompare) > 0) Or _
                        (InStr(1, s, "x", vbTextCompare) > 0) Or _
                        (InStr(1, s, "y", vbTextCompare) > 0)
End Function

' Web adresa, e-mail, putanja do fajla, programski naziv...
Private Function LooksLikeAddress(ByVal chunk As String) As Boolean
    Dim t As String, tlds As Variant, i As Long

    If InStr(chunk, "@") > 0 Or InStr(chunk, "://") > 0 Or _
       InStr(chunk, "www.") > 0 Or InStr(chunk, "\") > 0 Or _
       InStr(chunk, "_") > 0 Then
        LooksLikeAddress = True
        Exit Function
    End If

    ' skini interpunkciju sa kraja pa provjeri domen (npr. "vlada.ba")
    t = chunk
    Do While Len(t) > 0 And InStr(".,;:!?)""'" & ChrW(&H201D) & ChrW(&H2019), Right$(t, 1)) > 0
        t = Left$(t, Len(t) - 1)
    Loop
    tlds = Array(".com", ".org", ".net", ".ba", ".rs", ".hr", ".me", ".eu", _
                 ".info", ".edu", ".gov", ".io", ".de", ".at", ".si", ".uk", ".html", ".pdf", ".docx")
    For i = LBound(tlds) To UBound(tlds)
        If Len(t) > Len(tlds(i)) Then
            If Right$(t, Len(tlds(i))) = tlds(i) Then
                LooksLikeAddress = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function ParagraphHasLowercase(ByVal r As Range) As Boolean
    Dim p As String
    p = r.Paragraphs(1).Range.Text
    ParagraphHasLowercase = (p <> UCase$(p))
End Function

' Ispravan rimski broj od 2+ znaka koji sadrzi I, V ili X (npr. II, VI, XIV)
Private Function IsRoman(ByVal s As String) As Boolean
    Dim i As Long, v As Long, prev As Long, total As Long

    IsRoman = False
    If Len(s) < 2 Then Exit Function
    For i = 1 To Len(s)
        If InStr(1, "IVXLCDM", Mid$(s, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next i
    If InStr(1, s, "I", vbBinaryCompare) = 0 And InStr(1, s, "V", vbBinaryCompare) = 0 And _
       InStr(1, s, "X", vbBinaryCompare) = 0 Then Exit Function

    For i = Len(s) To 1 Step -1
        v = RomanValue(Mid$(s, i, 1))
        If v < prev Then
            total = total - v
        Else
            total = total + v
            prev = v
        End If
    Next i

    If total > 0 And total < 4000 Then IsRoman = (ToRoman(total) = s)
End Function

Private Function RomanValue(ByVal c As String) As Long
    Select Case c
        Case "I": RomanValue = 1
        Case "V": RomanValue = 5
        Case "X": RomanValue = 10
        Case "L": RomanValue = 50
        Case "C": RomanValue = 100
        Case "D": RomanValue = 500
        Case "M": RomanValue = 1000
    End Select
End Function

Private Function ToRoman(ByVal n As Long) As String
    Dim vals As Variant, syms As Variant, i As Long, s As String
    vals = Array(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
    syms = Array("M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I")
    For i = 0 To 12
        Do While n >= vals(i)
            s = s & syms(i)
            n = n - vals(i)
        Loop
    Next i
    ToRoman = s
End Function

' Vraca Find postavke na normalno (da ne ostanu "wildcards" u dijalogu Pronadji)
Private Sub ResetFind(ByVal rng As Range)
    Dim r As Range
    Set r = rng.Duplicate
    r.Collapse wdCollapseStart
    With r.Find
        .ClearFormatting
        .Text = ""
        .MatchWildcards = False
    End With
End Sub
