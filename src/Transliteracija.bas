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
'   - "dj" ostaje D+J (ijekavica: djeca, djevojka, odjeca, podjela)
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

' Znakovi koji razdvajaju "komade" teksta (razmak, tab, novi red, celija...)
Private mSep As String
Private mLetters As String          ' sva latinicna slova
Private mCyrLetters As String       ' sva srpska cirilicna slova
Private mRev(0 To &H45F) As String  ' cirilicni kod -> latinica
Private mToCyr As Boolean           ' smjer: True = u cirilicu, False = u latinicu

Private mMap(0 To 383) As Long      ' latinicni kod -> cirilicni kod
Private mExc() As String            ' izuzeci (sa pravim z-kvakom)
Private mInit As Boolean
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
    Dim undoOpen As Boolean

    On Error GoTo Fail
    InitTables
    mCount = 0
    mToCyr = toCyrillic

    Application.ScreenUpdating = False
    If mToCyr Then
        Application.UndoRecord.StartCustomRecord "Latinica u cirilicu"
    Else
        Application.UndoRecord.StartCustomRecord "Cirilica u latinicu"
    End If
    undoOpen = True

    If wholeDoc Then
        ' Sve "price" dokumenta: glavni tekst, zaglavlja, podnozja,
        ' fusnote, komentari, tekstualni okviri...
        For Each story In ActiveDocument.StoryRanges
            Set part = story
            Do While Not part Is Nothing
                ProcessRange part
                Set part = part.NextStoryRange
            Loop
        Next story
    Else
        ProcessRange Selection.Range
    End If

    ResetFind ActiveDocument.Content

Done:
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True
    Application.StatusBar = "Pretvaranje pisma: pretvoreno rijeci: " & mCount
    Exit Sub

Fail:
    MsgBox "Doslo je do greske:" & vbCr & Err.Description, vbExclamation, "Pretvaranje pisma"
    Resume Done
End Sub

' Prolazi kroz sve latinicne rijeci u opsegu i pretvara ih
Private Sub ProcessRange(ByVal target As Range)
    Dim r As Range, txt As String, nw As String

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

    Do While r.Find.Execute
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
        If mToCyr Then
            If ShouldConvert(r, txt) Then nw = ToCyr(txt) Else nw = txt
        Else
            nw = ToLat(txt)
        End If
        If nw <> txt Then
            r.Text = nw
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
