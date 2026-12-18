Attribute VB_Name = "Mitarbeit"
Option Explicit

' Mitarbeit: liest die Dateien der App aus dem Ordner "Aktualisierungsdatei"
' (gemeinsam für alle Kurse, z. B. Notenmanagement\Aktualisierungsdatei, oder neben dieser
' Datei) in die Tabelle "SoMi" im Reiter "Sonstige Mitarbeit" ein. Gelesen werden nur
' Dateien, deren Spalte "Kurs" zu Start!D5 passt.
' Eingelesene Dateien wandern in den Unterordner "eingelesen". Doppelte Einträge
' (gleiche Eintrags-ID) werden übersprungen.

Private Const ORDNER As String = "Aktualisierungsdatei"
Private Const ERLEDIGT As String = "eingelesen"
Private Const BLATT As String = "Sonstige Mitarbeit"
Private Const TABELLE As String = "SoMi"

Public LetzteAnzahl As Long

' Läuft beim Öffnen der Datei: meldet sich nur, wenn neue Stunden da sind.
Public Sub Auto_Open()
    Einlesen 1
End Sub

' Hängt am Knopf "Aktualisieren".
Public Sub Aktualisieren()
    Einlesen 0
End Sub

' Für Tests ohne Meldungsfenster.
Public Sub AktualisierenStill()
    Einlesen 2
End Sub

' modus 0 = Knopf, 1 = beim Öffnen, 2 = ohne Meldung
Private Sub Einlesen(ByVal modus As Integer)
    Dim ordnerListe As Collection, o As Variant, datei As String
    Dim lo As ListObject, ids As Object, i As Long, kurs As String
    Dim nDateien As Long, nZeilen As Long, nDoppelt As Long, qMax As Long

    On Error GoTo Fehler
    Set ordnerListe = AlleOrdner(LokalerPfad(ThisWorkbook.Path))
    If ordnerListe.Count = 0 Then
        LetzteAnzahl = 0
        If modus = 0 Then MsgBox "Kein Ordner """ & ORDNER & """ gefunden. Er muss neben dieser Datei oder in einem Ordner darüber liegen (z. B. Notenmanagement\" & ORDNER & ").", vbExclamation, "Aktualisieren"
        Exit Sub
    End If
    kurs = Trim(CStr(ThisWorkbook.Worksheets("Start").Range("D5").Value))
    If kurs = "" Then
        LetzteAnzahl = 0
        If modus = 0 Then MsgBox "Bitte zuerst auf dem Blatt ""Start"" die Kursbezeichnung eintragen (z. B. M 8a).", vbExclamation, "Aktualisieren"
        Exit Sub
    End If

    Set lo = ThisWorkbook.Worksheets(BLATT).ListObjects(TABELLE)
    Set ids = CreateObject("Scripting.Dictionary")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.ListRows.Count
            If CStr(lo.DataBodyRange.Cells(i, 8).Value) <> "" Then ids(CStr(lo.DataBodyRange.Cells(i, 8).Value)) = True
        Next i
    End If

    Application.ScreenUpdating = False
    qMax = Val(ThisWorkbook.Worksheets(BLATT).Range("D4").Value)
    For Each o In ordnerListe
        Dim dateien As Collection, d As Variant
        Set dateien = New Collection
        datei = Dir(o & "\*.csv")
        Do While datei <> ""
            dateien.Add datei
            datei = Dir()
        Loop
        For Each d In dateien
            Dim inhalt As String, zeilen() As String, f() As String, z As Long, eigene As Boolean
            inhalt = LeseUtf8(o & "\" & d)
            inhalt = Replace(inhalt, vbCrLf, vbLf)
            zeilen = Split(inhalt, vbLf)
            eigene = True
            If UBound(zeilen) >= 1 Then
                f = Split(zeilen(1), ";")
                If UBound(f) >= 8 Then eigene = (StrComp(Trim(f(8)), kurs, vbTextCompare) = 0)
            End If
            If eigene Then
                For z = 1 To UBound(zeilen)            ' Zeile 0 = Überschrift
                    If Trim(zeilen(z)) <> "" Then
                        f = Split(zeilen(z), ";")
                        If UBound(f) >= 7 Then
                            If ids.Exists(f(7)) Then
                                nDoppelt = nDoppelt + 1
                            Else
                                NeueZeile lo, f
                                ids(f(7)) = True
                                nZeilen = nZeilen + 1
                                If Val(f(1)) > qMax Then qMax = Val(f(1))
                            End If
                        End If
                    End If
                Next z
                If Dir(o & "\" & ERLEDIGT, vbDirectory) = "" Then MkDir o & "\" & ERLEDIGT
                If Dir(o & "\" & ERLEDIGT & "\" & d) <> "" Then Kill o & "\" & ERLEDIGT & "\" & d
                Name o & "\" & d As o & "\" & ERLEDIGT & "\" & d
                nDateien = nDateien + 1
            End If
        Next d
    Next o
    If qMax > 0 Then ThisWorkbook.Worksheets(BLATT).Range("D4").Value = qMax
    LeereZeilenWeg lo
    Application.ScreenUpdating = True
    If nZeilen > 0 Then Application.CalculateFull

    LetzteAnzahl = nZeilen
    If nDateien = 0 Then
        If modus = 0 Then MsgBox "Keine neuen Stunden für " & kurs & " im Ordner """ & ORDNER & """.", vbInformation, "Aktualisieren"
    ElseIf modus = 0 Or (modus = 1 And nZeilen > 0) Then
        MsgBox kurs & ": " & nDateien & IIf(nDateien = 1, " Stunde", " Stunden") & " eingelesen, " & nZeilen & " neue Zeilen." & _
            IIf(nDoppelt > 0, vbLf & nDoppelt & " Zeilen waren schon vorhanden und wurden übersprungen.", ""), vbInformation, "Aktualisieren"
    End If
    Exit Sub
Fehler:
    Application.ScreenUpdating = True
    LetzteAnzahl = -1
    If modus = 2 Then Exit Sub
    MsgBox "Beim Einlesen ist ein Fehler aufgetreten:" & vbLf & Err.Description, vbExclamation, "Aktualisieren"
End Sub

' Sucht "Aktualisierungsdatei" neben der Datei und in bis zu drei Ordnern darüber.
Private Function AlleOrdner(ByVal start As String) As Collection
    Dim c As New Collection, p As String, k As Integer, pos As Long
    p = start
    For k = 0 To 3
        If p = "" Then Exit For
        If Dir(p & "\" & ORDNER, vbDirectory) <> "" Then c.Add p & "\" & ORDNER
        pos = InStrRev(p, "\")
        If pos <= 3 Then Exit For
        p = Left(p, pos - 1)
    Next k
    Set AlleOrdner = c
End Function

Private Sub NeueZeile(lo As ListObject, f() As String)
    Dim r As ListRow, dt As Date
    Set r = lo.ListRows.Add
    dt = DateSerial(CInt(Mid(f(0), 1, 4)), CInt(Mid(f(0), 6, 2)), CInt(Mid(f(0), 9, 2)))
    r.Range.Cells(1, 1).Value = dt
    r.Range.Cells(1, 1).NumberFormat = "DD.MM.YYYY"
    r.Range.Cells(1, 2).Value = Val(f(1))
    r.Range.Cells(1, 3).Value = f(2)
    r.Range.Cells(1, 4).Value = f(3)
    r.Range.Cells(1, 5).Value = f(4)
    r.Range.Cells(1, 6).NumberFormat = "@"
    r.Range.Cells(1, 6).Value = f(5)
    r.Range.Cells(1, 7).Value = f(6)
    r.Range.Cells(1, 8).Value = f(7)
    r.Range.HorizontalAlignment = -4108          ' zentriert
    r.Range.Cells(1, 7).HorizontalAlignment = -4131   ' Besonderheit linksbündig
End Sub

Private Sub LeereZeilenWeg(lo As ListObject)
    Dim i As Long
    If lo.ListRows.Count < 2 Then Exit Sub
    For i = lo.ListRows.Count To 1 Step -1
        If Application.WorksheetFunction.CountA(lo.ListRows(i).Range) = 0 Then lo.ListRows(i).Delete
    Next i
End Sub

Private Function LeseUtf8(ByVal datei As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile datei
    LeseUtf8 = st.ReadText
    st.Close
    If Left(LeseUtf8, 1) = ChrW(65279) Then LeseUtf8 = Mid(LeseUtf8, 2)
End Function

' OneDrive liefert ThisWorkbook.Path manchmal als Web-Adresse. Hier wird daraus der lokale Pfad.
Private Function LokalerPfad(ByVal p As String) As String
    Dim basis As String, rest As String, pos As Long
    If LCase(Left(p, 8)) <> "https://" Then
        LokalerPfad = p
        Exit Function
    End If
    basis = Environ("OneDriveConsumer")
    If basis = "" Then basis = Environ("OneDrive")
    rest = Mid(p, 9)                                   ' d.docs.live.net/CID/Ordner/...
    pos = InStr(rest, "/"): rest = Mid(rest, pos + 1)  ' CID/Ordner/...
    If InStr(LCase(p), "d.docs.live.net") > 0 Then
        pos = InStr(rest, "/")
        If pos > 0 Then rest = Mid(rest, pos + 1) Else rest = ""
    End If
    rest = Replace(UrlDecode(rest), "/", "\")
    LokalerPfad = basis & IIf(rest = "", "", "\" & rest)
End Function

Private Function UrlDecode(ByVal s As String) As String
    Dim b() As Byte, n As Long, i As Long, st As Object
    If InStr(s, "%") = 0 Then UrlDecode = s: Exit Function
    ReDim b(0 To Len(s))
    i = 1
    Do While i <= Len(s)
        If Mid(s, i, 1) = "%" And i + 2 <= Len(s) Then
            b(n) = CByte("&H" & Mid(s, i + 1, 2)): i = i + 3
        Else
            b(n) = AscW(Mid(s, i, 1)) And 255: i = i + 1
        End If
        n = n + 1
    Loop
    ReDim Preserve b(0 To n - 1)
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.Write b
    st.Position = 0: st.Type = 2: st.Charset = "utf-8"
    UrlDecode = st.ReadText
    st.Close
End Function
