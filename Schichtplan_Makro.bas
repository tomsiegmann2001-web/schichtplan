Attribute VB_Name = "SchichtplanAutomatik"
Option Explicit

' ============================================================
'  SCHICHTPLAN AUTOMATISIERUNG
'  Makros:
'    1. KW_Erstellen      → Neue Kalenderwoche automatisch anlegen
'    2. Abwesenheiten_Update → Abwesenheiten in allen KW-Sheets aktualisieren
' ============================================================

' ─────────────────────────────────────────────────────────────
'  HILFSFUNKTIONEN
' ─────────────────────────────────────────────────────────────

' Montag einer ISO-Kalenderwoche berechnen
Private Function MondayOfKW(kw As Integer, jahr As Integer) As Date
    Dim jan4 As Date
    jan4 = DateSerial(jahr, 1, 4)
    Dim mondayW1 As Date
    mondayW1 = jan4 - (Weekday(jan4, 2) - 1)
    MondayOfKW = mondayW1 + (kw - 1) * 7
End Function

' Schichtzeit aus Schichtzeiten-Sheet nachschlagen (Bereich + Schicht-Code)
Private Function GetSchichtzeit(bereich As String, schichtCode As String) As String
    Dim ws As Worksheet
    Dim i As Integer
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Schichtzeiten")
    On Error GoTo 0
    If ws Is Nothing Then
        GetSchichtzeit = schichtCode
        Exit Function
    End If
    For i = 2 To 30
        Dim b As String: b = Trim(CStr(ws.Cells(i, 1).Value))
        Dim s As String: s = Trim(CStr(ws.Cells(i, 2).Value))
        Dim z As String: z = Trim(CStr(ws.Cells(i, 3).Value))
        If b = bereich And s = schichtCode Then
            ' Convert time serial to HH:MM if needed
            If IsDate(z) Or (InStr(z, ":") > 0 And Len(z) <= 8) Then
                GetSchichtzeit = Format(CDate(z), "HH:MM")
            Else
                GetSchichtzeit = z
            End If
            Exit Function
        End If
    Next i
    GetSchichtzeit = schichtCode
End Function

' Schicht-Code aus Rhythmus-Sheet holen (z.B. "Früh", "Spät", "7", "8")
Private Function GetRhythmusCode(rhythmusSheet As String, kw As Integer, colIdx As Integer) As String
    Dim ws As Worksheet
    Dim i As Integer
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(rhythmusSheet)
    On Error GoTo 0
    If ws Is Nothing Then
        GetRhythmusCode = ""
        Exit Function
    End If
    For i = 2 To 60
        If CStr(ws.Cells(i, 1).Value) = CStr(kw) Then
            Dim val As String
            val = Trim(CStr(ws.Cells(i, colIdx).Value))
            GetRhythmusCode = val
            Exit Function
        End If
    Next i
    GetRhythmusCode = ""
End Function

' Vollständige Schichtzeit für einen Mitarbeiter ermitteln
' Schaut in Tabelle1 nach, ob Rhythmus oder Festzeit
Private Function GetMitarbeiterSchichtzeit(mitarbeiterName As String, kw As Integer) As String
    Dim ws As Worksheet
    Dim i As Integer
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Tabelle1")
    On Error GoTo 0
    If ws Is Nothing Then
        GetMitarbeiterSchichtzeit = ""
        Exit Function
    End If

    For i = 2 To 50
        If ws.Cells(i, 1).Value = "" Then Exit For
        If Trim(CStr(ws.Cells(i, 1).Value)) = mitarbeiterName Then
            Dim bereich As String: bereich = Trim(CStr(ws.Cells(i, 2).Value))
            Dim standard As String: standard = Trim(CStr(ws.Cells(i, 3).Value))
            Dim rhythmusSheet As String: rhythmusSheet = Trim(CStr(ws.Cells(i, 4).Value))
            Dim rhythmusCol As Integer
            On Error Resume Next
            rhythmusCol = CInt(ws.Cells(i, 5).Value)
            On Error GoTo 0

            If LCase(standard) = "rhythmus" And rhythmusSheet <> "" And rhythmusCol > 0 Then
                Dim code As String
                code = GetRhythmusCode(rhythmusSheet, kw, rhythmusCol)
                If code <> "" Then
                    Dim zeit As String
                    zeit = GetSchichtzeit(bereich, code)
                    If zeit <> "" Then
                        GetMitarbeiterSchichtzeit = zeit
                    Else
                        GetMitarbeiterSchichtzeit = code
                    End If
                Else
                    GetMitarbeiterSchichtzeit = "?"
                End If
            Else
                ' Fixed time
                If InStr(standard, ":") > 0 Then
                    ' Could be a time serial — convert to string
                    On Error Resume Next
                    Dim dt As Date: dt = CDate(ws.Cells(i, 3).Value)
                    If Err.Number = 0 Then
                        standard = Format(dt, "HH:MM")
                    End If
                    On Error GoTo 0
                End If
                GetMitarbeiterSchichtzeit = standard
            End If
            Exit Function
        End If
    Next i

    GetMitarbeiterSchichtzeit = ""
End Function

' Abwesenheitsgrund für Mitarbeiter an einem bestimmten Datum prüfen
' Gibt "" zurück wenn anwesend, sonst den Grund
Private Function GetAbwesenheit(mitarbeiterName As String, datum As Date) As String
    Dim ws As Worksheet
    Dim i As Integer
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Abwesenheiten")
    On Error GoTo 0
    If ws Is Nothing Then
        GetAbwesenheit = ""
        Exit Function
    End If

    For i = 2 To 500
        If ws.Cells(i, 1).Value = "" Then Exit For
        If Trim(CStr(ws.Cells(i, 1).Value)) = mitarbeiterName Then
            Dim vonDate As Date
            Dim bisDate As Date
            On Error Resume Next
            vonDate = CDate(ws.Cells(i, 2).Value)
            bisDate = CDate(ws.Cells(i, 3).Value)
            On Error GoTo 0
            If Err.Number = 0 Then
                If datum >= vonDate And datum <= bisDate Then
                    GetAbwesenheit = Trim(CStr(ws.Cells(i, 4).Value))
                    Exit Function
                End If
            End If
        End If
    Next i
    GetAbwesenheit = ""
End Function

' Nächste freie KW ermitteln
Private Function GetNextKW() As Integer
    Dim maxKW As Integer: maxKW = 0
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If Left(ws.Name, 2) = "KW" Then
            On Error Resume Next
            Dim n As Integer: n = CInt(Mid(ws.Name, 3))
            If Err.Number = 0 And n > maxKW Then maxKW = n
            On Error GoTo 0
        End If
    Next ws
    If maxKW = 0 Then
        GetNextKW = DatePart("ww", Date, 2, 2)
    Else
        GetNextKW = maxKW + 1
    End If
End Function

' Alle Mitarbeiter aus Tabelle1 alphabetisch holen
Private Function GetAllMitarbeiter() As Variant
    Dim ws As Worksheet
    Dim i As Integer
    Dim names() As String
    Dim count As Integer: count = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Tabelle1")
    On Error GoTo 0
    If ws Is Nothing Then
        GetAllMitarbeiter = Array()
        Exit Function
    End If

    For i = 2 To 50
        If ws.Cells(i, 1).Value = "" Then Exit For
        count = count + 1
        ReDim Preserve names(count - 1)
        names(count - 1) = Trim(CStr(ws.Cells(i, 1).Value))
    Next i

    ' Simple bubble sort
    Dim j As Integer
    Dim tmp As String
    For i = 0 To count - 2
        For j = 0 To count - 2 - i
            If names(j) > names(j + 1) Then
                tmp = names(j): names(j) = names(j + 1): names(j + 1) = tmp
            End If
        Next j
    Next i

    GetAllMitarbeiter = names
End Function

' ─────────────────────────────────────────────────────────────
'  MAKRO 1: Neue KW automatisch erstellen
' ─────────────────────────────────────────────────────────────
Sub KW_Erstellen()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' ── Input ──
    Dim nextKW As Integer: nextKW = GetNextKW()
    Dim kwInput As String
    kwInput = InputBox("Welche Kalenderwoche soll erstellt werden?", _
                       "Neue KW erstellen", CStr(nextKW))
    If kwInput = "" Then GoTo Cleanup
    If Not IsNumeric(kwInput) Then
        MsgBox "Bitte eine gültige Zahl eingeben.", vbExclamation
        GoTo Cleanup
    End If
    Dim kw As Integer: kw = CInt(kwInput)

    Dim jahrInput As String
    jahrInput = InputBox("Für welches Jahr?", "Jahr", CStr(Year(Date)))
    If jahrInput = "" Then GoTo Cleanup
    Dim jahr As Integer: jahr = CInt(jahrInput)

    Dim sheetName As String: sheetName = "KW" & kw

    ' ── Bereits vorhanden? ──
    Dim wsCheck As Worksheet
    For Each wsCheck In ThisWorkbook.Worksheets
        If wsCheck.Name = sheetName Then
            Dim answer As VbMsgBoxResult
            answer = MsgBox(sheetName & " existiert bereits." & Chr(10) & _
                            "Überschreiben?", vbYesNo + vbQuestion, "Achtung")
            If answer = vbNo Then GoTo Cleanup
            Application.DisplayAlerts = False
            wsCheck.Delete
            Application.DisplayAlerts = True
            Exit For
        End If
    Next wsCheck

    ' ── VORLAGE kopieren ──
    Dim wsVorlage As Worksheet
    On Error Resume Next
    Set wsVorlage = ThisWorkbook.Sheets("VORLAGE")
    On Error GoTo 0
    If wsVorlage Is Nothing Then
        MsgBox "Das VORLAGE-Sheet wurde nicht gefunden!" & Chr(10) & _
               "Bitte stelle sicher, dass das Sheet 'VORLAGE' in der Datei vorhanden ist.", vbCritical
        GoTo Cleanup
    End If

    ' Position: nach PLANO, vor KW-Sheets oder am Ende der KW-Sheets
    Dim insertAfter As Worksheet
    Set insertAfter = Nothing
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If Left(ws.Name, 2) = "KW" Then
            On Error Resume Next
            Dim n As Integer: n = CInt(Mid(ws.Name, 3))
            If Err.Number = 0 And n < kw Then Set insertAfter = ws
            On Error GoTo 0
        End If
    Next ws
    If insertAfter Is Nothing Then
        ' Put after PLANO or after VORLAGE
        On Error Resume Next
        Set insertAfter = ThisWorkbook.Sheets("PLANO")
        On Error GoTo 0
        If insertAfter Is Nothing Then Set insertAfter = wsVorlage
    End If

    wsVorlage.Copy After:=insertAfter
    Dim wsNew As Worksheet
    Set wsNew = ThisWorkbook.Worksheets(insertAfter.Index + 1)
    wsNew.Name = sheetName

    ' ── Datum berechnen ──
    Dim monDate As Date
    monDate = MondayOfKW(kw, jahr)
    Dim friDate As Date: friDate = monDate + 4
    Dim dayDates(4) As Date  ' Mo=0, Di=1, Mi=2, Do=3, Fr=4
    Dim d As Integer
    For d = 0 To 4
        dayDates(d) = monDate + d
    Next d

    ' ── Header füllen ──
    wsNew.Cells(2, 2).Value = jahr
    wsNew.Cells(2, 2).NumberFormat = "0"
    wsNew.Cells(2, 3).Value = kw
    wsNew.Cells(2, 3).NumberFormat = "0"
    wsNew.Cells(2, 4).Value = monDate
    wsNew.Cells(2, 4).NumberFormat = "DD.MM.YYYY"
    wsNew.Cells(2, 5).Value = "bis"
    wsNew.Cells(2, 6).Value = friDate
    wsNew.Cells(2, 6).NumberFormat = "DD.MM.YYYY"

    ' ── VORLAGE Struktur: Abteilungen und Mitarbeiter aus Sheet-Inhalt lesen ──
    ' Die Abteilungs-Daten lesen wir aus dem VORLAGE-Sheet (Namen in Spalte A)
    ' VBA liest die Zeilen-Struktur dynamisch

    Dim lastDataRow As Integer: lastDataRow = 40  ' ca. letzte Daten-Zeile
    Dim row As Integer
    For row = 3 To wsNew.UsedRange.Rows.Count
        Dim cellVal As String
        cellVal = Trim(CStr(wsNew.Cells(row, 1).Value))
        If cellVal = "" Then GoTo NextRow

        ' Prüfen ob es eine Mitarbeiter-Zeile ist (kein Abteilungs-Header, nicht "Mitarbeiter")
        ' Abteilungs-Header: Zelle ist blau gefärbt (Fill = 2E75B6)
        ' Spalten-Header: Wert = "Mitarbeiter"
        If cellVal = "Mitarbeiter" Or cellVal = "Besonderheiten:" Or _
           cellVal = "Anwesenheit" Then GoTo NextRow

        ' Prüfen ob Abteilungs-Header (blauer Hintergrund)
        Dim fillColor As Long
        On Error Resume Next
        fillColor = wsNew.Cells(row, 1).Interior.Color
        On Error GoTo 0
        If fillColor = RGB(46, 117, 182) Then GoTo NextRow  ' Abteilungs-Header überspringen

        ' Es ist eine Mitarbeiter-Zeile → Schichtzeit und Tage füllen
        Dim empName As String: empName = cellVal

        ' Schichtzeit holen
        Dim schichtzeit As String
        schichtzeit = GetMitarbeiterSchichtzeit(empName, kw)
        If schichtzeit <> "" Then
            wsNew.Cells(row, 2).Value = schichtzeit
        End If

        ' Tage füllen (Spalten C bis G = 3 bis 7)
        For d = 0 To 4
            Dim abw As String
            abw = GetAbwesenheit(empName, dayDates(d))
            If abw <> "" Then
                wsNew.Cells(row, 3 + d).Value = abw
                ' Rot einfärben bei Abwesenheit
                wsNew.Cells(row, 3 + d).Font.Color = RGB(192, 0, 0)
                wsNew.Cells(row, 3 + d).Font.Bold = True
            Else
                wsNew.Cells(row, 3 + d).Value = Chr(10003)  ' ✓
                wsNew.Cells(row, 3 + d).Font.Color = RGB(0, 128, 0)
                wsNew.Cells(row, 3 + d).Font.Bold = False
            End If
        Next d

NextRow:
    Next row

    ' ── Anwesenheitsliste füllen ──
    Dim allEmp As Variant
    allEmp = GetAllMitarbeiter()
    Dim anwRow As Integer: anwRow = -1

    ' Anwesenheitsliste-Startzeile finden (Zelle mit Wert "Anwesenheit" in Spalte L)
    For row = 1 To wsNew.UsedRange.Rows.Count
        If Trim(CStr(wsNew.Cells(row, 12).Value)) = "Anwesenheit" Then
            anwRow = row + 1
            Exit For
        End If
    Next row

    If anwRow > 0 Then
        ' Alle Abwesenheitstage prüfen (Mo-Fr)
        Dim empIdx As Integer
        For empIdx = 0 To UBound(allEmp)
            Dim empN As String: empN = allEmp(empIdx)
            wsNew.Cells(anwRow, 12).Value = empN
            wsNew.Cells(anwRow, 12).Font.Name = "Arial"
            wsNew.Cells(anwRow, 12).Font.Size = 9

            ' Prüfen ob die ganze Woche abwesend
            Dim abwTage As Integer: abwTage = 0
            For d = 0 To 4
                If GetAbwesenheit(empN, dayDates(d)) <> "" Then abwTage = abwTage + 1
            Next d

            If abwTage = 5 Then
                wsNew.Cells(anwRow, 13).Value = Chr(128308) & " fehlt"
                wsNew.Cells(anwRow, 13).Font.Color = RGB(192, 0, 0)
            ElseIf abwTage > 0 Then
                wsNew.Cells(anwRow, 13).Value = Chr(9888) & " teil-abw."
                wsNew.Cells(anwRow, 13).Font.Color = RGB(197, 90, 17)
            Else
                wsNew.Cells(anwRow, 13).Value = Chr(10003)
                wsNew.Cells(anwRow, 13).Font.Color = RGB(0, 128, 0)
            End If
            wsNew.Cells(anwRow, 13).Font.Name = "Arial"
            wsNew.Cells(anwRow, 13).Font.Size = 9

            anwRow = anwRow + 1
        Next empIdx
    End If

    ' ── Besonderheiten: Abwesenheiten der Woche auflisten ──
    Dim besonRow As Integer: besonRow = -1
    For row = 1 To wsNew.UsedRange.Rows.Count
        If Trim(CStr(wsNew.Cells(row, 1).Value)) = "Besonderheiten:" Then
            besonRow = row + 1
            Exit For
        End If
    Next row

    If besonRow > 0 Then
        Dim wsAbw As Worksheet
        On Error Resume Next
        Set wsAbw = ThisWorkbook.Sheets("Abwesenheiten")
        On Error GoTo 0
        If Not wsAbw Is Nothing Then
            Dim besonOffset As Integer: besonOffset = 0
            For row = 2 To 500
                If wsAbw.Cells(row, 1).Value = "" Then Exit For
                Dim abwName As String: abwName = Trim(CStr(wsAbw.Cells(row, 1).Value))
                Dim abwVon As Date: abwVon = CDate(wsAbw.Cells(row, 2).Value)
                Dim abwBis As Date: abwBis = CDate(wsAbw.Cells(row, 3).Value)
                Dim abwGrund As String: abwGrund = Trim(CStr(wsAbw.Cells(row, 4).Value))
                ' Überschneidung mit der KW-Woche prüfen
                If abwBis >= monDate And abwVon <= friDate Then
                    wsNew.Cells(besonRow + besonOffset, 4).Value = abwName
                    wsNew.Cells(besonRow + besonOffset, 5).Value = _
                        Format(abwVon, "DD.MM.") & " - " & Format(abwBis, "DD.MM.") & _
                        " (" & abwGrund & ")"
                    besonOffset = besonOffset + 1
                    If besonOffset >= 8 Then Exit For  ' Max 8 Einträge
                End If
            Next row
        End If
    End If

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "KW" & kw & " wurde automatisch erstellt!" & Chr(10) & Chr(10) & _
           "Zeitraum: " & Format(monDate, "DD.MM.YYYY") & " – " & Format(friDate, "DD.MM.YYYY") & Chr(10) & Chr(10) & _
           "Bitte Folgendes manuell prüfen:" & Chr(10) & _
           "  • Abteilungs-Umbesetzungen (z.B. Vertretungen)" & Chr(10) & _
           "  • Besondere Schichtzeiten oder Zusatzschichten" & Chr(10) & _
           "  • Neue Abwesenheiten die noch nicht im Abwesenheiten-Sheet stehen", _
           vbInformation, "KW" & kw & " erstellt"
    wsNew.Activate
    Exit Sub

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

' ─────────────────────────────────────────────────────────────
'  MAKRO 2: Abwesenheiten in bestehenden Sheets aktualisieren
' ─────────────────────────────────────────────────────────────
Sub Abwesenheiten_Update()
    Dim updatedSheets As Integer: updatedSheets = 0
    Dim ws As Worksheet
    Dim answer As VbMsgBoxResult

    answer = MsgBox("Abwesenheiten in ALLEN KW-Sheets aktualisieren?" & Chr(10) & Chr(10) & _
                    "Hinweis: Nur Zellen die aktuell '✓' enthalten werden geprüft." & Chr(10) & _
                    "Manuelle Einträge (z.B. Vertretungs-Notizen) bleiben unberührt.", _
                    vbYesNo + vbQuestion, "Abwesenheiten aktualisieren")
    If answer = vbNo Then Exit Sub

    Application.ScreenUpdating = False

    For Each ws In ThisWorkbook.Worksheets
        If Left(ws.Name, 2) = "KW" And Len(ws.Name) <= 5 Then
            On Error Resume Next
            Dim kwNum As Integer: kwNum = CInt(Mid(ws.Name, 3))
            Dim jahrNum As Integer: jahrNum = CInt(ws.Cells(2, 2).Value)
            Dim monD As Date: monD = MondayOfKW(kwNum, jahrNum)
            On Error GoTo 0
            If Err.Number <> 0 Then GoTo NextSheet

            Dim dayD(4) As Date
            Dim d As Integer
            For d = 0 To 4
                dayD(d) = monD + d
            Next d

            Dim row As Integer
            For row = 3 To ws.UsedRange.Rows.Count
                Dim cellV As String: cellV = Trim(CStr(ws.Cells(row, 1).Value))
                If cellV = "" Or cellV = "Mitarbeiter" Or cellV = "Besonderheiten:" Then GoTo NextRow2
                If ws.Cells(row, 1).Interior.Color = RGB(46, 117, 182) Then GoTo NextRow2

                Dim empN As String: empN = cellV

                For d = 0 To 4
                    Dim curVal As String: curVal = Trim(CStr(ws.Cells(row, 3 + d).Value))
                    ' Nur ✓ Zellen prüfen (nicht manuelle Einträge überschreiben)
                    If curVal = Chr(10003) Or curVal = "v" Or curVal = "✓" Then
                        Dim abwReason As String
                        abwReason = GetAbwesenheit(empN, dayD(d))
                        If abwReason <> "" Then
                            ws.Cells(row, 3 + d).Value = abwReason
                            ws.Cells(row, 3 + d).Font.Color = RGB(192, 0, 0)
                            ws.Cells(row, 3 + d).Font.Bold = True
                        End If
                    End If
                Next d
NextRow2:
            Next row
            updatedSheets = updatedSheets + 1
NextSheet:
        End If
    Next ws

    Application.ScreenUpdating = True
    MsgBox updatedSheets & " KW-Sheet(s) wurden aktualisiert.", vbInformation, "Fertig"
End Sub

' ─────────────────────────────────────────────────────────────
'  MAKRO 3: Neue Abwesenheit schnell eintragen
' ─────────────────────────────────────────────────────────────
Sub Abwesenheit_Eintragen()
    ' Mitarbeiter-Liste aufbauen
    Dim wsTab As Worksheet
    On Error Resume Next
    Set wsTab = ThisWorkbook.Sheets("Tabelle1")
    On Error GoTo 0
    If wsTab Is Nothing Then
        MsgBox "Tabelle1-Sheet nicht gefunden.", vbCritical
        Exit Sub
    End If

    Dim names() As String
    Dim count As Integer: count = 0
    Dim i As Integer
    For i = 2 To 50
        If wsTab.Cells(i, 1).Value = "" Then Exit For
        count = count + 1
        ReDim Preserve names(count - 1)
        names(count - 1) = Trim(CStr(wsTab.Cells(i, 1).Value))
    Next i

    Dim nameStr As String: nameStr = ""
    For i = 0 To count - 1
        nameStr = nameStr & (i + 1) & ". " & names(i) & Chr(10)
    Next i

    Dim empChoice As String
    empChoice = InputBox("Welcher Mitarbeiter ist abwesend?" & Chr(10) & Chr(10) & nameStr, _
                         "Abwesenheit eintragen")
    If empChoice = "" Then Exit Sub

    Dim empName As String
    If IsNumeric(empChoice) Then
        Dim idx As Integer: idx = CInt(empChoice) - 1
        If idx >= 0 And idx < count Then
            empName = names(idx)
        Else
            MsgBox "Ungültige Auswahl.", vbExclamation
            Exit Sub
        End If
    Else
        empName = empChoice
    End If

    Dim vonInput As String
    vonInput = InputBox("Von (DD.MM.YYYY):", "Abwesenheit: " & empName, Format(Date, "DD.MM.YYYY"))
    If vonInput = "" Then Exit Sub
    If Not IsDate(vonInput) Then
        MsgBox "Ungültiges Datum.", vbExclamation
        Exit Sub
    End If

    Dim bisInput As String
    bisInput = InputBox("Bis (DD.MM.YYYY):", "Abwesenheit: " & empName, vonInput)
    If bisInput = "" Then Exit Sub
    If Not IsDate(bisInput) Then
        MsgBox "Ungültiges Datum.", vbExclamation
        Exit Sub
    End If

    Dim grundInput As String
    grundInput = InputBox("Grund:", "Abwesenheit: " & empName, "Urlaub")
    If grundInput = "" Then Exit Sub

    ' In Abwesenheiten-Sheet eintragen
    Dim wsAbw As Worksheet
    On Error Resume Next
    Set wsAbw = ThisWorkbook.Sheets("Abwesenheiten")
    On Error GoTo 0
    If wsAbw Is Nothing Then
        MsgBox "Abwesenheiten-Sheet nicht gefunden.", vbCritical
        Exit Sub
    End If

    Dim nextRow As Integer: nextRow = 2
    Do While wsAbw.Cells(nextRow, 1).Value <> ""
        nextRow = nextRow + 1
    Loop

    wsAbw.Cells(nextRow, 1).Value = empName
    wsAbw.Cells(nextRow, 2).Value = CDate(vonInput)
    wsAbw.Cells(nextRow, 2).NumberFormat = "DD.MM.YYYY"
    wsAbw.Cells(nextRow, 3).Value = CDate(bisInput)
    wsAbw.Cells(nextRow, 3).NumberFormat = "DD.MM.YYYY"
    wsAbw.Cells(nextRow, 4).Value = grundInput

    MsgBox "Abwesenheit eingetragen!" & Chr(10) & Chr(10) & _
           empName & Chr(10) & _
           "Von: " & vonInput & Chr(10) & _
           "Bis: " & bisInput & Chr(10) & _
           "Grund: " & grundInput & Chr(10) & Chr(10) & _
           "Tipp: Makro 'Abwesenheiten_Update' ausführen um alle KW-Sheets zu aktualisieren.", _
           vbInformation, "Eingetragen"
End Sub
