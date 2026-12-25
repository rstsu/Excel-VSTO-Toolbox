Imports System.Xml.Linq
Partial Public Module DemoCatalog
    Private Function GetVbaExamples() As List(Of DemoDefinition)
        Return New List(Of DemoDefinition) From {
            New DemoDefinition With {
                .Id = "vba_001",
                .Category = DemoCategory.Vba,
                .Title = "Alle ENVIRON Variablen ausgeben",
                .Tags = {"vba", "environ", "variablen", "ausgeben", "text"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Alle ENVIRON Variablen mit Inhalt werden in einer neuen Datei aufgelistet.
Wie z. B. USERNAME, USERPROFILE, TEMP...

!!!!!!!!WICHTIG!!!!!!!!
Den Code über den Button "Code kopieren" in die Zwischenablage übernehmen und dann im VBA-Editor ein Modul einfügen und dort den Code hineinkopieren.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main()
    Dim wkbBook As Workbook
    Dim strTMP() As String
    Dim lngTMP As Long
    On Error GoTo Fin
    lngTMP = 1
    Set wkbBook = Workbooks.Add(1)
    With wkbBook.Worksheets(lngTMP)
        Do
            strTMP = Split(Environ(lngTMP), "=")
            If Join(strTMP) <> "" Then
                .Cells(lngTMP, 1).Value = strTMP(0)
                .Cells(lngTMP, 2).Value = strTMP(1)
                lngTMP = lngTMP + 1
            End If
        Loop Until Join(strTMP) = ""
        .Columns("A:B").AutoFit
    End With
Fin:
    Set wkbBook = Nothing
    If Err.Number <> 0 Then MsgBox "Fehler: " & Err.Number & " " & Err.Description
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_002",
                .Category = DemoCategory.Vba,
                .Title = "Alle Filter aller Tabellenblätter zurücksetzen",
                .Tags = {"vba", "filter", "tabellenblätter", "zurücksetzen", "tabellenblatt"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Alle gesetzten Filter werden beim beenden der Datei zurückgesetzt.
Das passiert auf allen Tabellenblättern.

!!!!!!!!WICHTIG!!!!!!!!
Der Code gehört unter "DieseArbeitsmappe" - NICHT in ein Modul.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim wksSheet As Worksheet
    For Each wksSheet In ThisWorkbook.Worksheets
        With wksSheet
            ' Falls die Tabellenblätter mit einem Paaswort geschützt sind
            '.Unprotect Password:="DEINPASSWORT"
            If .AutoFilterMode Then
                If .FilterMode Then
                    .ShowAllData
                End If
            End If
            ' Passwortschutz des Tabellenblattes wieder setzen
            ' UserInterfaceOnly auf True bedeutet - VBA kann Änderungen vornehmen, ohne dass der Blattschutz entfernt werden muss
            '.Protect Password:="DEINPASSWORT", UserInterfaceOnly:=True
        End With
    Next wksSheet
    ThisWorkbook.Save
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_003",
                .Category = DemoCategory.Vba,
                .Title = "UserForm zur Laufzeit erstellen",
                .Tags = {"vba", "userform", "laufzeit", "erstellen", "ausführen"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Es wird zur Laufzeit eine UserForm mit "OptionButtons" und "CommansButton" erstellt und gleich angezeigt.
Dort kann eine Auswahl getroffen werden.
Dann schließt sich die UserForm (Klick auf CommandButton "OK")und wird auch wieder entfernt, also keine UserForm vorhanden.

!!!!!!!!WICHTIG!!!!!!!!
Datei - Optionen - Trust Center - Einstellungen für das Trust Center... - Makroeinstellungen - "Zugriff auf das VBA-Projektmodell vertrauen" - dieser Haken MUSS gesetzt sein, damit der Code funktioniert.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main()
  Dim strC As String
  strC = strC & vbLf & "Private WithEvents Opt1 as MSForms.OptionButton"
  strC = strC & vbLf & "Private WithEvents Opt2 as MSForms.OptionButton"
  strC = strC & vbLf & "Private WithEvents Opt3 as MSForms.OptionButton"
  strC = strC & vbLf & "Private WithEvents Cmd1 as MSForms.CommandButton"
  strC = strC & vbLf
  strC = strC & vbLf & "Private Sub UserForm_Initialize"
  strC = strC & vbLf & "  With Me"
  strC = strC & vbLf & "    .Caption = ""Abfrage"""
  strC = strC & vbLf & "    .Width = 190"
  strC = strC & vbLf & "    With .Controls.Add(""Forms.Label.1"")"
  strC = strC & vbLf & "      .Top = 10"
  strC = strC & vbLf & "      .Left = 20"
  strC = strC & vbLf & "      .Width = 200"
  strC = strC & vbLf & "      .Font.Size = 10"
  strC = strC & vbLf & "      .Caption = ""Bitte wählen Sie aus den Optionen"""
  strC = strC & vbLf & "    End With"
  strC = strC & vbLf & "    Set Opt1 = .Controls.Add(""Forms.OptionButton.1"")"
  strC = strC & vbLf & "    With  Opt1"
  strC = strC & vbLf & "     .Top = 40"
  strC = strC & vbLf & "     .Left = 40"
  strC = strC & vbLf & "     .Caption = ""Drucken"""
  strC = strC & vbLf & "    End With"
  strC = strC & vbLf & "    Set Opt2 = .Controls.Add(""Forms.OptionButton.1"")"
  strC = strC & vbLf & "    With Opt2"
  strC = strC & vbLf & "      .Top = 60"
  strC = strC & vbLf & "      .Left = 40"
  strC = strC & vbLf & "      .Caption = ""Speichern"""
  strC = strC & vbLf & "    End With"
  strC = strC & vbLf & "    Set Opt3 = .Controls.Add(""Forms.OptionButton.1"")"
  strC = strC & vbLf & "    With Opt3"
  strC = strC & vbLf & "      .Top = 80"
  strC = strC & vbLf & "      .Left = 40"
  strC = strC & vbLf & "      .Caption = ""Drucken und Speichern"""
  strC = strC & vbLf & "    End With"
  strC = strC & vbLf & "    Set Cmd1 = .Controls.Add(""Forms.CommandButton.1"")"
  strC = strC & vbLf & "    With Cmd1"
  strC = strC & vbLf & "      .Top = 120"
  strC = strC & vbLf & "      .Left = 35"
  strC = strC & vbLf & "      .Width = 115"
  strC = strC & vbLf & "      .Caption = ""OK"""
  strC = strC & vbLf & "    End With"
  strC = strC & vbLf & "  End With"
  strC = strC & vbLf & "End Sub"
  strC = strC & vbLf
  strC = strC & vbLf & "Private Sub Cmd1_Click"
  strC = strC & vbLf & "  If Opt1 Then"
  strC = strC & vbLf & "    Call Drucken"
  strC = strC & vbLf & "    Unload Me"
  strC = strC & vbLf & "  ElseIf Opt2 Then"
  strC = strC & vbLf & "    Call Speichern"
  strC = strC & vbLf & "    Unload Me"
  strC = strC & vbLf & "  ElseIf Opt3 Then"
  strC = strC & vbLf & "    Call Drucken"
  strC = strC & vbLf & "    Call Speichern"
  strC = strC & vbLf & "    Unload Me"
  strC = strC & vbLf & "  Else"
  strC = strC & vbLf & "    MsgBox ""Bitte wählen Sie eine Option"", vbExclamation, ""Nochmal"""
  strC = strC & vbLf & "  End If"
  strC = strC & vbLf & "End Sub"
  With Application.VBE.ActiveVBProject
    With .VBComponents.Add(3)
      .CodeModule.InsertLines .CodeModule.CountOfLines + 1, strC
      VBA.UserForms.Add(.Name).Show
      .Collection.Remove .CodeModule.Parent
    End With
  End With
End Sub
Public Sub Drucken()
'Code zum drucken
  MsgBox "Drucken"
End Sub
Public Sub Speichern()
'Code zum speichern
  MsgBox "Speichern"
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_004",
                .Category = DemoCategory.Vba,
                .Title = "Kreuztabelle aus Liste erste 3 Buchstaben",
                .Tags = {"vba", "text", "kreuztabelle", "intelligente tabelle", "liste"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus einer Liste (A2:A15) wird eine Kreuztabelle erstellt.
Grundlage sind die ersten 3 gleichen Buchstaben.
Es ist auch in Formeln und Power Query gelöst. Mit der gleichen Bezeichnung.
Die Aufgabe wurde mit einfachen Werten und einer "intelligenten Tabelle" gelöst.

!!!!!!!!WICHTIG!!!!!!!!
Den Code über den Button "Code kopieren" in die Zwischenablage übernehmen und dann im VBA-Editor ein Modul einfügen und dort den Code hineinkopieren.
Erst dann funktionieren die beiden Buttons im Tabellenblatt.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main_1()
    Dim strPrefix As String
    Dim vaArrZ() As Variant
    Dim varArrQ As Variant
    Dim lngMaxCol As Long
    Dim lngCount As Long
    Dim lngGroup As Long
    Dim strTMP As String
    Dim lngRow As Long
    Dim lngCol As Long
    With ThisWorkbook.Worksheets("Demo_VBA_4")
        .Range("G1:M" & .Rows.Count).Clear
        varArrQ = Range("C2", Cells(Rows.Count, "C").End(xlUp)).Value2
        lngGroup = 1
        lngCol = 1
        strTMP = Left$(varArrQ(1, 1), 3)
        For lngCount = 2 To UBound(varArrQ, 1)
            strPrefix = Left$(varArrQ(lngCount, 1), 3)
            If strPrefix = strTMP Then
                lngCol = lngCol + 1
            Else
                If lngCol > lngMaxCol Then lngMaxCol = lngCol
                lngGroup = lngGroup + 1
                lngCol = 1
                strTMP = strPrefix
            End If
        Next lngCount
        If lngCol > lngMaxCol Then lngMaxCol = lngCol
        ReDim vaArrZ(1 To lngGroup + 1, 1 To lngMaxCol)
        For lngCount = 1 To lngMaxCol
            vaArrZ(1, lngCount) = "Pos" & lngCount
        Next
        lngRow = 2
        lngCol = 1
        strTMP = Left$(varArrQ(1, 1), 3)
        vaArrZ(lngRow, lngCol) = varArrQ(1, 1)
        For lngCount = 2 To UBound(varArrQ, 1)
            strPrefix = Left$(varArrQ(lngCount, 1), 3)
            If strPrefix = strTMP Then
                lngCol = lngCol + 1
            Else
                lngRow = lngRow + 1
                lngCol = 1
                strTMP = strPrefix
            End If
            vaArrZ(lngRow, lngCol) = varArrQ(lngCount, 1)
        Next lngCount
        .Range("G1").Resize(UBound(vaArrZ, 1), UBound(vaArrZ, 2)).Value = vaArrZ
    End With
End Sub
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main_2()
    Dim objList As ListObject
    Dim strPrefix As String
    Dim vaArrZ() As Variant
    Dim varArrQ As Variant
    Dim lngMaxCol As Long
    Dim lngCount As Long
    Dim lngGroup As Long
    Dim strTMP As String
    Dim lngRow As Long
    Dim lngCol As Long
    With ThisWorkbook.Worksheets("Demo_VBA_4")
        Set objList = .ListObjects("Demo_VBA_4")
        .Range("G1:M" & .Rows.Count).Clear
        varArrQ = objList.ListColumns(1).DataBodyRange.Value2
        lngGroup = 1
        lngCol = 1
        strTMP = Left$(varArrQ(1, 1), 3)
        For lngCount = 2 To UBound(varArrQ, 1)
            strPrefix = Left$(varArrQ(lngCount, 1), 3)
            If strPrefix = strTMP Then
                lngCol = lngCol + 1
            Else
                If lngCol > lngMaxCol Then lngMaxCol = lngCol
                lngGroup = lngGroup + 1
                lngCol = 1
                strTMP = strPrefix
            End If
        Next lngCount
        If lngCol > lngMaxCol Then lngMaxCol = lngCol
        ReDim vaArrZ(1 To lngGroup + 1, 1 To lngMaxCol)
        For lngCount = 1 To lngMaxCol
            vaArrZ(1, lngCount) = "Pos" & lngCount
        Next
        lngRow = 2
        lngCol = 1
        strTMP = Left$(varArrQ(1, 1), 3)
        vaArrZ(lngRow, lngCol) = varArrQ(1, 1)
        For lngCount = 2 To UBound(varArrQ, 1)
            strPrefix = Left$(varArrQ(lngCount, 1), 3)
            If strPrefix = strTMP Then
                lngCol = lngCol + 1
            Else
                lngRow = lngRow + 1
                lngCol = 1
                strTMP = strPrefix
            End If
            vaArrZ(lngRow, lngCol) = varArrQ(lngCount, 1)
        Next
        .Range("G1").Resize(UBound(vaArrZ, 1), UBound(vaArrZ, 2)).Value = vaArrZ
    End With
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_005",
                .Category = DemoCategory.Vba,
                .Title = "Links in klickbare Hyperlinks umwandeln",
                .Tags = {"vba", "link", "hyperlink", "umwandeln", "liste"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Eine Liste (A2:A7) mit Links wird in klickbare Hyperlinks umgewandelt (Main_1).
Die Texte werden in Spalte C als klickbare Hyperlinks ausgegeben (Main_2).
Die Hyperlinks (nicht der Text) in Spalte A werden entfernt. Und die Links in Spalte C komplett (Main_3).

!!!!!!!!WICHTIG!!!!!!!!
Den Code über den Button "Code kopieren" in die Zwischenablage übernehmen und dann im VBA-Editor ein Modul einfügen und dort den Code hineinkopieren.
Erst dann funktionieren die drei Buttons im Tabellenblatt.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox

' Die Links in Spalte A werden in klickbare Hyperlinks umgewandelt
' Es wird das aktive Tabellenblatt genommen
Public Sub Main_1_1()
    Dim rngCell As Range
    For Each rngCell In Range(Range("A2"), Cells(Rows.Count, 1).End(xlUp))
        rngCell.Parent.Hyperlinks.Add Anchor:=rngCell, Address:=rngCell.Value, TextToDisplay:=rngCell.Value
    Next rngCell
End Sub
' Oder trage die Formmel per VBA ein - hier in Spalte C, Links stehen in Spalte A
' Es wird das aktive Tabellenblatt genutzt
Public Sub Main_2_1()
    Range("C2:C" & Cells(Rows.Count, 1).End(xlUp).Row).Formula2 = "=HYPERLINK(A2,A2)"
    Columns("C").Autofit
End Sub
' Hyperlinks in Spalte A werden entfernt
' Auch hier das aktive Tabellenblatt
Public Sub Main_3_1()
    Range("A2:A" & Cells(Rows.Count, 1).End(xlUp).Row).Hyperlinks.Delete
    Range("C2:C" & Cells(Rows.Count, 1).End(xlUp).Row).ClearContents
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_006",
                .Category = DemoCategory.Vba,
                .Title = "Access Datenbank erstellen...",
                .Tags = {"vba", "access", "adox", "ace", "oledb"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Eine Access-Datenbank komplett per VBA erzeugen – inklusive Tabelle, Autowert-Primärschlüssel und Index. Die Datenbank wird am Ende geöffnet.
Die Datei wird im lokalenTemp-Ordner erstellt.

!!!!!!!!WICHTIG!!!!!!!!
Den Code über den Button "Code kopieren" in die Zwischenablage übernehmen und dann im VBA-Editor ein Modul einfügen und dort den Code hineinkopieren.
Erst dann funktioniert der Button im Tabellenblatt.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
        ByVal hwnd As LongPtr, _
        ByVal lpOperation As String, _
        ByVal lpFile As String, _
        ByVal lpParameters As String, _
        ByVal lpDirectory As String, _
        ByVal nShowCmd As Long) As LongPtr
Private Const SW_MAXIMIZE = 3
Public Sub Main_Access_1()
    Dim strDescription As String
    Dim varProvider As Variant
    Dim strFileName As String
    Dim strProvider As String
    Dim catCatalog As Object
    Dim objTable As Object
    Dim objIndex As Object
    Dim objConn As Object
    Dim lngError As Long
    strFileName = Environ$("TEMP") & "\VBA_Demo_6.accdb"
    On Error GoTo Fin
    If Len(Dir$(strFileName)) > 0 Then Kill strFileName
    Set catCatalog = CreateObject("ADOX.Catalog")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        Err.Clear
        On Error Resume Next
        catCatalog.Create "Provider=" & CStr(varProvider) & ";Data Source=" & strFileName & ";"
        If Err.Number = 0 Then
            strProvider = CStr(varProvider)
            On Error GoTo Fin
            Exit For
        End If
        lngError = Err.Number
        strDescription = Err.Description
        On Error GoTo Fin
    Next varProvider
    If Len(strProvider) = 0 Then
        Err.Raise vbObjectError + 1000, _
            "CreateDataBase_1", _
            "Es wurde kein geeigneter ACE-OLEDB-Provider gefunden." & _
            vbCrLf & vbCrLf & _
            "Letzter Fehler: " & lngError & _
            vbCrLf & strDescription
    End If
    Set objConn = CreateObject("ADODB.Connection")
    With objConn
        .CursorLocation = 3       'adUseClient
        .Provider = strProvider
        .Properties("Data Source") = strFileName
        .Open
    End With
    Set objTable = CreateObject("ADOX.Table")
    With objTable
        .Name = "Lieferanten"
        .ParentCatalog = catCatalog
        .Columns.Append "Primaer", 3   'adInteger
        With .Columns("Primaer")
            .Properties("Description") = "Schluessel"
            .Properties("Autoincrement") = True
        End With
        .Columns.Append "Name", 202, 60   'adVarWChar
        With .Columns("Name")
            .Properties("Description") = "Nachname"
            .Properties("Jet OLEDB:Allow Zero Length") = True
            .Properties("Nullable") = True
        End With
    End With
    catCatalog.Tables.Append objTable
    Set objIndex = CreateObject("ADOX.Index")
    With objIndex
        .Name = "PrimaryKey"
        .Columns.Append "Primaer"
        .PrimaryKey = True
        .Unique = True
    End With
    objTable.Indexes.Append objIndex
    MsgBox "Datenbank wurde erstellt:" & vbCrLf & _
        strFileName & vbCrLf & vbCrLf & _
        "Provider: " & strProvider, vbInformation
    If objConn.State = 1 Then objConn.Close
    If ShellExecute(Application.hwnd, "Open", strFileName, vbNullString, vbNullString, SW_MAXIMIZE) <= 32 Then
        MsgBox "Die Datenbank wurde erstellt, konnte aber nicht geöffnet werden.", vbExclamation
    End If
Fin:
    If Err.Number <> 0 Then MsgBox "Fehler: " & Err.Number & vbCrLf & Err.Description, vbExclamation
    If Not objConn Is Nothing Then
        If objConn.State = 1 Then objConn.Close
    End If
    Set objIndex = Nothing
    Set objTable = Nothing
    Set catCatalog = Nothing
    Set objConn = Nothing
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_007",
                .Category = DemoCategory.Vba,
                .Title = "Spalte nach Vorgabe aufteilen - mit UDF und Formeln",
                .Tags = {"vba", "udf", "aufteilen", "spalte", "formeln"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Spalte A (mit Überschrift) und Spalte C (ohne Überschrift) werden nach Vorgaben aufgeteilt.
Mit einer UDF (Tabellenblatt UDF) und mit Formeln (Tabellenblatt Formeln).
"Alte" UDF mit "neuen" Formeln ersetzt. ;-)

=fncSplit("A")          3er-Gruppen pro Zeile, keine Überschrift
=fncSplit("A";4)        4er-Gruppen pro Zeile, keine Überschrift
=fncSplit("A";;0)       3 Zeilen pro Spalte, Überschrift
=fncSplit("A"; 3; 1)    3er-Gruppen pro Zeile, mit Überschrift
=fncSplit("C";;0;0)     3 Zeilen pro Spalte, keine Überschrift
=fncSplit("C";4;0;0)    4 Zeilen pro Spalte, keine Überschrift

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv
in folgenden Ordner entpackt:

%TEMP%\Excel-VSTO-Toolbox\VBA_07

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
'Excel -VSTO - Toolbox
'Power Query - Demo
'Ralf Stolzenburg (Case)
'https://github.com/rstsu/Excel-VSTO-Toolbox

'=fncSplit("A")         3er-Gruppen pro Zeile, keine Überschrift
'=fncSplit("A";4)       4er-Gruppen pro Zeile, keine Überschrift
'=fncSplit("A";;0)      3 Zeilen pro Spalte, Überschrift
'=fncSplit("A"; 3; 1)   3er-Gruppen pro Zeile, mit Überschrift (erste Zeile ignoriert)
'=fncSplit("C";;0;0)    3 Zeilen pro Spalte, keine Überschrift
'=fncSplit("C";4;0;0)   4 Zeilen pro Spalte, keine Überschrift
Public Function fncSplit(strColumn As String, Optional lngCount As Long = 3, Optional lngArt As Long = 1, Optional lngHead As Long = 1) As Variant
    Dim varResult() As Variant
    Dim lngColumn As Long
    Dim rngRange As Range
    Dim varArr As Variant
    Dim lngRCount As Long
    Dim lngCCount As Long
    Dim lngStart As Long
    Dim lngRow As Long
    Dim lngRC As Long
    Set rngRange = Range(strColumn & "1", Cells(Rows.Count, strColumn).End(xlUp))
    lngStart = 1 + lngHead
    varArr = rngRange.Resize(rngRange.Rows.Count - lngHead, 1).Offset(lngHead, 0).Value
    lngRC = UBound(varArr, 1)
    Do While lngRC Mod lngCount <> 0
        lngRC = lngRC + 1
    Loop
    If lngArt = 1 Then
        lngRCount = lngRC \ lngCount
        lngCCount = lngCount
        ReDim varResult(1 To lngRCount, 1 To lngCCount)
        For lngRow = 1 To lngRCount
            For lngColumn = 1 To lngCCount
                If (lngRow - 1) * lngCount + lngColumn <= UBound(varArr, 1) Then
                    varResult(lngRow, lngColumn) = varArr((lngRow - 1) * lngCount + lngColumn, 1)
                Else
                    varResult(lngRow, lngColumn) = vbNullString
                End If
            Next lngColumn
        Next lngRow
    Else
        lngRCount = lngCount
        lngCCount = lngRC \ lngCount
        ReDim varResult(1 To lngRCount, 1 To lngCCount)
        For lngColumn = 1 To lngCCount
            For lngRow = 1 To lngRCount
                If (lngColumn - 1) * lngCount + lngRow <= UBound(varArr, 1) Then
                    varResult(lngRow, lngColumn) = varArr((lngColumn - 1) * lngCount + lngRow, 1)
                Else
                    varResult(lngRow, lngColumn) = vbNullString
                End If
            Next lngRow
        Next lngColumn
    End If
    fncSplit = varResult
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_008",
                .Category = DemoCategory.Vba,
                .Title = "Access Datenbank erstellen - die Zweite...",
                .Tags = {"vba", "access", "adox", "ace", "oledb"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Es wird eine Accessdatenbank im lokalen Temp-Ordner mit Namen "VBA_Demo_8.accdb" aus Excel erstellt.
Access_Datenbank_erstellen_VBA_Demo_8_accdb.xlsb

Dann werden folgende Tabellen angelegt:
1. Kunden
2. Artikel
3. Bestellungen
4. Bestellpositionen

In den entsprechenden Tabellen werden Daten zu Kunden, Artikel, Bestellungen und  Bestellpositionen erstellt.
Nachdem noch Beziehungen eingerichtet sind, wird die Datei geöffnet.

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv
in folgenden Ordner entpackt:

%TEMP%\Excel-VSTO-Toolbox\VBA_08

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
        ByVal hwnd As LongPtr, _
        ByVal lpOperation As String, _
        ByVal lpFile As String, _
        ByVal lpParameters As String, _
        ByVal lpDirectory As String, _
        ByVal nShowCmd As Long) As LongPtr
Private Const SW_MAXIMIZE = 3
Public Sub Main_Access_2()
    Dim strDescription As String
    Dim varProvider As Variant
    Dim strFileName As String
    Dim strProvider As String
    Dim catCatalog As Object
    Dim objTable As Object
    Dim objIndex As Object
    Dim objConn As Object
    Dim lngError As Long
    strFileName = Environ$("TEMP") & "\VBA_Demo_8.accdb"
    On Error GoTo Fin
    If Len(Dir$(strFileName)) > 0 Then Kill strFileName
    Set catCatalog = CreateObject("ADOX.Catalog")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        Err.Clear
        On Error Resume Next
        catCatalog.Create "Provider=" & CStr(varProvider) & ";Data Source=" & strFileName & ";"
        If Err.Number = 0 Then
            strProvider = CStr(varProvider)
            On Error GoTo Fin
            Exit For
        End If
        lngError = Err.Number
        strDescription = Err.Description
        On Error GoTo Fin
    Next varProvider
    If Len(strProvider) = 0 Then
        Err.Raise vbObjectError + 1000, _
            "CreateDataBase_1", _
            "Es wurde kein geeigneter ACE-OLEDB-Provider gefunden." & _
            vbCrLf & vbCrLf & _
            "Letzter Fehler: " & lngError & _
            vbCrLf & strDescription
    End If
    Set objConn = CreateObject("ADODB.Connection")
    With objConn
        .CursorLocation = 3
        .Open "Provider=" & strProvider & ";Data Source=" & strFileName & ";"
        .Execute _
            "CREATE TABLE Kunden (" & _
            "KundenID AUTOINCREMENT CONSTRAINT PK_Kunden PRIMARY KEY, " & _
            "Firma VARCHAR(100), " & _
            "Ansprechpartner VARCHAR(100), " & _
            "Ort VARCHAR(50), " & _
            "Land VARCHAR(50))"
        .Execute _
            "CREATE TABLE Artikel (" & _
            "ArtikelID AUTOINCREMENT CONSTRAINT PK_Artikel PRIMARY KEY, " & _
            "Bezeichnung VARCHAR(100), " & _
            "Preis CURRENCY, " & _
            "Bestand INTEGER)"
        .Execute _
            "CREATE TABLE Bestellungen (" & _
            "BestellID AUTOINCREMENT CONSTRAINT PK_Bestellungen PRIMARY KEY, " & _
            "KundenID LONG, " & _
            "Bestelldatum DATETIME)"
        .Execute _
            "CREATE TABLE Bestellpositionen (" & _
            "PositionsID AUTOINCREMENT CONSTRAINT PK_Bestellpositionen PRIMARY KEY, " & _
            "BestellID LONG, " & _
            "ArtikelID LONG, " & _
            "Menge INTEGER, " & _
            "Einzelpreis CURRENCY)"
        .Execute _
            "ALTER TABLE Bestellungen " & _
            "ADD CONSTRAINT FK_Bestellungen_Kunden " & _
            "FOREIGN KEY (KundenID) REFERENCES Kunden (KundenID)"
        .Execute _
            "ALTER TABLE Bestellpositionen " & _
            "ADD CONSTRAINT FK_Positionen_Bestellungen " & _
            "FOREIGN KEY (BestellID) REFERENCES Bestellungen (BestellID)"
        .Execute _
            "ALTER TABLE Bestellpositionen " & _
            "ADD CONSTRAINT FK_Positionen_Artikel " & _
            "FOREIGN KEY (ArtikelID) REFERENCES Artikel (ArtikelID)"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Nordstern GmbH', 'Anna Berger', 'Hamburg', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Rheinblick AG', 'Michael Weber', 'Köln', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Alpenhandel KG', 'Sabine Keller', 'München', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Spree Büroservice', 'Thomas Richter', 'Berlin', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('MainTech GmbH', 'Julia Hartmann', 'Frankfurt', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Elbe Logistik', 'Martin Schulze', 'Dresden', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Westfalen Bürobedarf', 'Petra König', 'Dortmund', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Donau Consulting', 'Daniel Fischer', 'Ulm', 'Deutschland')"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Notebookständer', 29.9, 35)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('USB-C Hub', 39.5, 28)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Funkmaus', 24.9, 42)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Tastatur', 49.9, 21)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Webcam', 59.0, 17)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Headset', 69.9, 14)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Monitorarm', 84.5, 9)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Laptop-Tasche', 44.0, 31)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (1, #01/12/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (2, #01/18/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (1, #02/03/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (4, #02/15/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (5, #03/02/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (3, #03/21/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (6, #04/09/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (2, #04/28/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (7, #05/10/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (8, #05/23/2026#)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (1, 1, 2, 29.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (1, 3, 2, 24.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (2, 2, 3, 39.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (2, 4, 1, 49.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (3, 5, 2, 59)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (3, 6, 1, 69.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (4, 3, 4, 24.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (4, 8, 2, 44)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (5, 7, 2, 84.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (5, 2, 2, 39.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (6, 4, 3, 49.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (7, 6, 2, 69.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (8, 1, 5, 29.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (8, 5, 2, 59)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (9, 8, 3, 44)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (10, 2, 1, 39.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (10, 3, 2, 24.9)"
        MsgBox "Datenbank wurde erstellt:" & vbCrLf & _
            strFileName & vbCrLf & vbCrLf & _
            "Provider: " & strProvider, vbInformation
        If .State = 1 Then .Close
    End With
    If ShellExecute(Application.hwnd, "Open", strFileName, vbNullString, vbNullString, SW_MAXIMIZE) <= 32 Then
        MsgBox "Die Datenbank wurde erstellt, konnte aber nicht geöffnet werden.", vbExclamation
    End If
Fin:
    If Err.Number <> 0 Then MsgBox "Fehler: " & Err.Number & vbCrLf & Err.Description, vbExclamation
    If Not objConn Is Nothing Then
        If objConn.State = 1 Then objConn.Close
    End If
    Set objIndex = Nothing
    Set objTable = Nothing
    Set catCatalog = Nothing
    Set objConn = Nothing
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_009",
                .Category = DemoCategory.Vba,
                .Title = "Klassenprogrammierung - UserForm - TextBox - Text markieren",
                .Tags = {"vba", "userform", "klassenprogrammierung", "textbox", "markieren", "farbe", "doppelklick"},
                .Description = TextBlock(
    <text>
        <![CDATA[
UserForm - TextBox - Klassenprogrammierung.
Klassenprogrammierung_UserForm_TextBox_Text_markieren_Farbe_wechseln_und_zurueck.xlsb

In einer UserForm werden alle TextBoxen in einem Array gesammelt und der Klasse zugewiesen.
Damit wird bei jeder TextBox beim aktivieren der gesamte Text markiert.
Bei einem Doppleklick in die TextBox wird Schrift- und Hintergrundfarbe geändert. Nächster Doppelklick alles wieder zurück.

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv
in folgenden Ordner entpackt:

%TEMP%\Excel-VSTO-Toolbox\VBA_09

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
DieseArbeitsmappe:
Option Explicit
Private Sub Workbook_Open()
    UserForm1.Show
End Sub

UserForm1:
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' Klasse initialisieren. Nur TextBoxen über Array sammeln.
' Text in TextBox1 markieren. Bei Doppelklick Farbe wechseln und zurück.
Private mobjTextBoxClass() As clsTextBox
Private Sub UserForm_Initialize()
    Dim objControl As Control
    Dim lngIndex As Long
    For Each objControl In Controls
        If TypeOf objControl Is MSForms.TextBox Then
            ReDim Preserve mobjTextBoxClass(lngIndex)
            Set mobjTextBoxClass(lngIndex) = New clsTextBox
            Set mobjTextBoxClass(lngIndex).prpTextBox = objControl
            lngIndex = lngIndex + 1
        End If
    Next objControl
    With TextBox1
        .SelStart = 0
        .SelLength = .TextLength
    End With
End Sub
Private Sub UserForm_Terminate()
    Dim lngIndex As Long
    If CBool(Not Not mobjTextBoxClass) Then
        For lngIndex = LBound(mobjTextBoxClass) To UBound(mobjTextBoxClass)
            Set mobjTextBoxClass(lngIndex) = Nothing
        Next lngIndex
    End If
End Sub
Private Sub CommandButton1_Click()
    Unload Me
End Sub

Modul1:
Option Explicit
Public Sub Main()
    UserForm1.Show
End Sub

Klassenmodul (Name = clsTextBox):
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' Klasse initialisieren. Nur TextBoxen über Array sammeln.
' Text in TextBox1 markieren. Bei Doppelklick Farbe wechseln und zurück.
' https://learn.microsoft.com/de-de/dotnet/visual-basic/language-reference/modifiers/withevents
Private WithEvents mobjTextBox As MSForms.TextBox
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/property-get-statement
Private Property Get TextBox() As MSForms.TextBox
    Set TextBox = mobjTextBox
End Property
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/property-set-statement
Friend Property Set prpTextBox(objTextBox As MSForms.TextBox)
    Set mobjTextBox = objTextBox
End Property
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/terminate-event-visual-basic-for-applications
Private Sub Class_Terminate()
    Set mobjTextBox = Nothing
End Sub
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/mousedown-mouseup-events
Private Sub mobjTextBox_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    With mobjTextBox
        .SelStart = 0
        .SelLength = .TextLength
    End With
End Sub
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/dblclick-event
Private Sub mobjTextBox_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    With TextBox
        .BackColor = IIf(.BackColor = &H80000005, &HC0FFC0, &H80000005)
        .ForeColor = IIf(.ForeColor = -2147483640, &HFF&, -2147483640)
    End With
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0010",
                .Category = DemoCategory.Vba,
                .Title = "Datum umwandeln",
                .Tags = {"formel", "datum", "utc", "mez", "mesz", "vba", "power query"},
                .Description = TextBlock(
    <text>
        <![CDATA[
March 6 2020 8:00:12 AM
February 28 2020 11:17:26 AM
January 24 2020 3:22:44 PM
December 30 2023 1:38 PM
November 22 2024 7:29 AM
8/31/2025 8:15:57 AM
4/24/2022 9:31:16 AM
9/24/2026 9:31:16 PM
2026-11-22T14:30:00Z
2026-08-12T14:30:00Z

Diese Daten werden umgewandelt. Auch UTC nach MEZ/MESZ.
VBA_Power_Query_Formel_Datum_umwandeln.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_VBA_PQ_Formel

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
' Excel -VSTO - Toolbox
' Power Query - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private Declare PtrSafe Function VarDateFromStr Lib "oleaut32.dll" _
    (ByVal strIn As LongPtr, _
    ByVal lcid As Long, _
    ByVal dwFlags As Long, _
    ByRef pDateOut As Date) As Long
' https://learn.microsoft.com/en-us/windows/win32/api/oleauto/nf-oleauto-vardatefromstr
Function fncDate(ByVal strTMP As String, Optional ByVal lcid As Long = 1033) As Date
    Call VarDateFromStr(StrPtr(strTMP), lcid, &H80000000, fncDate)
End Function
Public Sub Main()
    Dim lngLastRow As Long
    Dim dateTMP As Date
    On Error GoTo Fin
    With Tabelle1
        For lngLastRow = 2 To IIf(Len(.Cells(.Rows.Count, 1)), .Rows.Count, .Cells(.Rows.Count, 1).End(xlUp).Row)
            If .Cells(lngLastRow, 1).Value <> "" Then
                dateTMP = fncDate(.Cells(lngLastRow, 1).Text)
                If dateTMP = "00:00:00" Then dateTMP = fncUTCtoDE(.Cells(lngLastRow, 1).Text)
                .Cells(lngLastRow, 4).NumberFormat = "dd/mm/yyyy hh:mm:ss"
                .Cells(lngLastRow, 4).Value = dateTMP
                .Cells(lngLastRow, 6).NumberFormat = "dd/mm/yyyy"
                .Cells(lngLastRow, 6).Value = DateValue(dateTMP)
                .Cells(lngLastRow, 7).NumberFormat = "hh:mm:ss"
                .Cells(lngLastRow, 7).Value = TimeValue(dateTMP)
            End If
        Next lngLastRow
    End With
Fin:
    If Err.Number <> 0 Then MsgBox "Fehler: " & Err.Number & " " & Err.Description
End Sub
Public Function fncUTCtoDE(utcString As String) As Date
    Dim lngOffset As Long
    Dim dateStart As Date
    Dim dateEnd As Date
    Dim dateUTC As Date
    dateUTC = DateSerial(CInt(Mid$(utcString, 1, 4)), CInt(Mid$(utcString, 6, 2)), CInt(Mid$(utcString, 9, 2))) + _
        TimeSerial(CInt(Mid$(utcString, 12, 2)), CInt(Mid$(utcString, 15, 2)), CInt(Mid$(utcString, 18, 2)))
    dateStart = DateSerial(CInt(Mid$(utcString, 1, 4)), 3, 31 - Weekday(DateSerial(CInt(Mid$(utcString, 1, 4)), 3, 31), vbMonday) + 1)
    dateEnd = DateSerial(CInt(Mid$(utcString, 1, 4)), 10, 31 - Weekday(DateSerial(CInt(Mid$(utcString, 1, 4)), 10, 31), vbMonday) + 1)
    lngOffset = 1
    If dateUTC >= dateStart + TimeSerial(1, 0, 0) And dateUTC < dateEnd + TimeSerial(1, 0, 0) Then
        lngOffset = lngOffset + 1
    End If
    fncUTCtoDE = dateUTC + lngOffset / 24
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0011",
                .Category = DemoCategory.Vba,
                .Title = "Langer Text in Zellen aufteilen...",
                .Tags = {"auftrennenl", "text", "aufteilen", "formel", "regex", "vba", "power query"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Lange Texte in Zellen werden nach vorgegebener Anzahl von Zeichen aufgetrennt.
Nicht mitten im Wort.
Verschiedene Möglichkeiten (in Spalten, Zeilen, Blöcken...).
Mit RegEx, Power Query, Formeln und VBA (UDF und Sub).

RegEx_Power_Query_Formel_VBA_Text_auftrennen.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_RegEx_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Option Explicit
'Excel -VSTO - Toolbox
'Regex, Power Query, Formel und VBA - Demo
'Ralf Stolzenburg (Case)
'https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main()
    Dim varArr As Variant
    Dim lngLoop As Long
    Dim lngTMP As Long
    Dim lngRow As Long
    Range("D2:I14").ClearContents
    lngRow = 2
    For lngLoop = 2 To Cells(Rows.Count, "A").End(xlUp).Row
        If Len(Cells(lngLoop, "A").Value) > 0 Then
            varArr = SplitTextByLength(CStr(Cells(lngLoop, "A").Value), Range("C1").Value)
            For lngTMP = 0 To UBound(varArr)
                Cells(lngRow, 4 + lngTMP).Value = varArr(lngTMP)
            Next lngTMP
            lngRow = lngRow + 1
        End If
    Next lngLoop
End Sub
Private Function SplitTextByLength(ByVal strText As String, ByVal lngMaxLen As Long) As Variant
    Dim strTestText As String
    Dim strCurrTExt As String
    Dim strResult() As String
    Dim strWords() As String
    Dim lngLoop As Long
    Dim lngTMP As Long
    strText = Application.Trim(strText)
    If Len(strText) = 0 Or lngMaxLen <= 0 Then
        SplitTextByLength = Array("")
        Exit Function
    End If
    strWords = Split(strText, " ")
    ReDim strResult(0 To UBound(strWords))
    strCurrTExt = strWords(0)
    For lngLoop = 1 To UBound(strWords)
        strTestText = strCurrTExt & " " & strWords(lngLoop)
        If Len(strTestText) <= lngMaxLen Then
            strCurrTExt = strTestText
        Else
            strResult(lngTMP) = strCurrTExt
            lngTMP = lngTMP + 1
            strCurrTExt = strWords(lngLoop)
        End If
    Next lngLoop
    strResult(lngTMP) = strCurrTExt
    ReDim Preserve strResult(0 To lngTMP)
    SplitTextByLength = strResult
End Function
Public Function TextTrennen(ByVal strText As String, ByVal lngMaxLen As Long) As Variant
    Dim varResult() As Variant
    Dim varArr As Variant
    Dim lngLoop As Long
    varArr = SplitTextByLength(strText, lngMaxLen)
    ReDim varResult(1 To UBound(varArr) + 1, 1 To 1)
    For lngLoop = 0 To UBound(varArr)
        varResult(lngLoop + 1, 1) = varArr(lngLoop)
    Next lngLoop
    TextTrennen = varResult
End Function
Public Function TextTrennen_A(ByVal strText As String, ByVal lngMaxLen As Long) As Variant
    Dim varResult() As Variant
    Dim varArr As Variant
    Dim lngLoop As Long
    varArr = SplitTextByLength(strText, lngMaxLen)
    ReDim varResult(1 To 1, 1 To UBound(varArr) + 1)
    For lngLoop = 0 To UBound(varArr)
        varResult(1, lngLoop + 1) = varArr(lngLoop)
    Next lngLoop
    TextTrennen_A = varResult
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0012",
                .Category = DemoCategory.Vba,
                .Title = "Klassenprogrammierung - UserForm - TextBox - Nur Zahlen und ein Komma",
                .Tags = {"vba", "userform", "klassenprogrammierung", "textbox", "markieren", "zahl", "komma"},
                .Description = TextBlock(
    <text>
        <![CDATA[
In einer UserForm werden alle TextBoxen in einem Array gesammelt und der Klasse zugewiesen.
Damit wird bei jeder TextBox beim aktivieren der gesamte Text markiert.
Eingabe über die Tastatur - es werden nur Zahlen und ein Komma zugelassen.

Klassenprogrammierung_UserForm_TextBox_Text_markieren_nur_Zahlen_und_Komma.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\VBA_12

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
DieseArbeitsmappe:
Option Explicit
Private Sub Workbook_Open()
    UserForm1.Show
End Sub

UserForm1:
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' Klasse initialisieren. Nur TextBoxen über Array sammeln.
' Text in TextBoxen markieren. Nur Zahlen und ein Komma zulassen.
Private mobjTextBoxClass() As clsTextBox
Private Sub UserForm_Initialize()
    Dim objControl As Control
    Dim lngIndex As Long
    For Each objControl In Controls
        If TypeOf objControl Is MSForms.TextBox Then
            ReDim Preserve mobjTextBoxClass(lngIndex)
            Set mobjTextBoxClass(lngIndex) = New clsTextBox
            Set mobjTextBoxClass(lngIndex).prpTextBox = objControl
            lngIndex = lngIndex + 1
        End If
    Next objControl
    With TextBox1
        .SelStart = 0
        .SelLength = .TextLength
    End With
End Sub
Private Sub UserForm_Terminate()
    Dim lngIndex As Long
    If CBool(Not Not mobjTextBoxClass) Then
        For lngIndex = LBound(mobjTextBoxClass) To UBound(mobjTextBoxClass)
            Set mobjTextBoxClass(lngIndex) = Nothing
        Next lngIndex
    End If
End Sub
Private Sub CommandButton1_Click()
    Unload Me
End Sub

Modul1:
Option Explicit
Public Sub Main()
    UserForm1.Show
End Sub

Klassenmodul (Name = clsTextBox):
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' Klasse initialisieren. Nur TextBoxen über Array sammeln.
' Text in TextBoxen markieren. Nur Zahlen und ein Komma zulassen.
' https://learn.microsoft.com/de-de/dotnet/visual-basic/language-reference/modifiers/withevents
Private WithEvents mobjTextBox As MSForms.TextBox
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/property-get-statement
Private Property Get TextBox() As MSForms.TextBox
    Set TextBox = mobjTextBox
End Property
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/property-set-statement
Friend Property Set prpTextBox(objTextBox As MSForms.TextBox)
    Set mobjTextBox = objTextBox
End Property
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/terminate-event-visual-basic-for-applications
Private Sub Class_Terminate()
    Set mobjTextBox = Nothing
End Sub
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/mousedown-mouseup-events
Private Sub mobjTextBox_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    With mobjTextBox
        .SelStart = 0
        .SelLength = .TextLength
    End With
End Sub
' https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/keypress-event
Private Sub mobjTextBox_KeyPress(ByVal intKeyASc As MSForms.ReturnInteger) 'Prüfen Zahleneingaben
    Select Case intKeyASc 'Nur Zahlen und Komma zulassen
        Case 48 To 57
            'Mach NIX
        Case 44
            If InStr(1, mobjTextBox, ",") > 0 Then intKeyASc = 0
        Case Else
            intKeyASc = 0
            MsgBox "NUR Zahlen und EIN Komma!"
    End Select
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0013",
                .Category = DemoCategory.Vba,
                .Title = "Ereignisse applikationsweit mit einer Klasse überwachen...",
                .Tags = {"vba", "applikation", "klassenprogrammierung", "ereignisse", "events", "protokoll"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Eine Klasse hört mit – auch wenn eine andere Arbeitsmappe aktiv ist.
Die Klasse clsApplication empfängt Ereignisse der Excel-Anwendung.
Damit erfasst sie auch Aktionen in anderen geöffneten Arbeitsmappen derselben Excel-Instanz.
Eine separat gestartete Excel-Instanz wird nicht überwacht.

Klassenprogrammierung_Applikationweit.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\VBA_13

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
DieseArbeitsmappe:
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private mobjApplication As clsApplication
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    If Not Saved Then
        Select Case MsgBox("Sollen Ihre Änderungen in '" & Name & "' gespeichert werden", vbExclamation Or vbYesNoCancel)
            Case vbYes
                Save
            Case vbNo
                Saved = True
            Case vbCancel
                Cancel = True
        End Select
    End If
    If Not Cancel Then Set mobjApplication = Nothing
End Sub
Private Sub Workbook_Open()
    Set mobjApplication = New clsApplication
End Sub

Modul1:
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Protokoll(ByVal Ereignis As String, Optional ByVal Sh As Object, Optional ByVal Info As String)
    Dim wksSheet As Worksheet
    Dim lngCount As Long
    On Error GoTo Fin
    Application.EnableEvents = False
    Set wksSheet = ThisWorkbook.Worksheets("Protokoll")
    With wksSheet
        lngCount = .Cells(.Rows.Count, 1).End(xlUp).Row + 1
        .Cells(lngCount, 1).Value = Now
        .Cells(lngCount, 2).Value = Ereignis
        If Not Sh Is Nothing Then
            .Cells(lngCount, 3).Value = Sh.Parent.Name
            .Cells(lngCount, 4).Value = Sh.Name
        End If
        .Cells(lngCount, 5).Value = Info
        .Columns("A:E").AutoFit
    End With
Fin:
    Set wksSheet = Nothing
    Application.EnableEvents = True
End Sub

Klassenmodul (Name = clsApplication):
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private WithEvents mobjApplication As Application
Private Sub Class_Initialize()
    Set mobjApplication = Application
End Sub
Private Sub Class_Terminate()
    Set mobjApplication = Nothing
End Sub
Private Sub mobjApplication_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Protokoll "Auswahl", Sh, Target.Address
End Sub
Private Sub mobjApplication_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Protokoll "Änderung", Sh, Target.Address
End Sub
Private Sub mobjApplication_SheetActivate(ByVal Sh As Object)
    Protokoll "Blatt aktiviert", Sh
End Sub
Private Sub mobjApplication_WorkbookOpen(ByVal Wb As Workbook)
    Protokoll "Mappe geöffnet: " & Wb.Name
End Sub
Private Sub mobjApplication_WorkbookActivate(ByVal Wb As Workbook)
    Protokoll "Mappe aktiviert: " & Wb.Name
End Sub
Private Sub mobjApplication_WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Protokoll "Mappe vor dem Speichern: " & Wb.Name, Info:="Speichern-unter-Dialog: " & CStr(SaveAsUI)
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0014",
                .Category = DemoCategory.Vba,
                .Title = "Arbeitsmappendesign, RGB-, HEX- und Long-Farbwerte...",
                .Tags = {"vba", "farbe", "design", "hex", "farbwerte", "long"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Liest Office- und benutzerdefinierte Farbschemata aus, vergleicht sie mit dem aktuellen Arbeitsmappendesign
und analysiert RGB-, HEX- und Long-Farbwerte einschließlich ihrer Häufigkeit.
Getestet unter Windows 11 - Office 365 (beides 64 Bit).

Designfarben_XML_Auswertung_Farbanalyse.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\VBA_14

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' Modul1
Option Explicit
' Excel -VSTO - Toolbox
' VBA - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main()
    Dim wksSheet As Worksheet
    Dim varOrigin As Variant
    Dim varNames As Variant
    Dim varHead As Variant
    Dim lngLastRow As Long
    Dim varPath As Variant
    Dim lngColor As Long
    Dim lngCount As Long
    Dim lngTMP As Long
    Dim lngRow As Long
    Dim lngHit As Long
    Dim lngXML As Long
    ' Pfade müssen - je nach Officeversion - angepasst werden!!!
    varPath = Array( _
        Environ$("ProgramFiles") & _
        "\Microsoft Office\root\Document Themes 16\Theme Colors\", _
        Environ$("ProgramFiles(x86)") & _
        "\Microsoft Office\root\Document Themes 16\Theme Colors\", _
        Environ$("APPDATA") & _
        "\Microsoft\Templates\Document Themes\Theme Colors\")
    varOrigin = Array("Office", "Office", "Benutzerdefiniert")
    varNames = Array( _
        "dk1", "lt1", "dk2", "lt2", _
        "accent1", "accent2", "accent3", _
        "accent4", "accent5", "accent6", _
        "hlink", "folHlink")
    varHead = Array( _
        "Dunkel 1", "Hell 1", "Dunkel 2", "Hell 2", _
        "Akzent 1", "Akzent 2", "Akzent 3", _
        "Akzent 4", "Akzent 5", "Akzent 6", _
        "Hyperlink", "Hyperlink Klick")
    Application.ScreenUpdating = False
    On Error Resume Next
    Set wksSheet = ThisWorkbook.Worksheets("XML_Farben")
    On Error GoTo Fin
    If wksSheet Is Nothing Then
        Set wksSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wksSheet.Name = "XML_Farben"
    Else
        If wksSheet.AutoFilterMode Then wksSheet.AutoFilterMode = False
        wksSheet.Cells.Clear
    End If
    With wksSheet
        .Cells(1, 1).Value = "Datei"
        .Cells(1, 2).Value = "Farbschema"
        .Cells(1, 3).Value = "Herkunft"
        For lngTMP = 0 To 11
            .Cells(1, lngTMP + 4).Value = varHead(lngTMP)
        Next lngTMP
        .Cells(1, 16).Value = "Übereinstimmungen"
    lngRow = 2
    For lngTMP = LBound(varPath) To UBound(varPath)
        ParseFolder CStr(varPath(lngTMP)), CStr(varOrigin(lngTMP)), wksSheet, lngRow, lngXML, varNames
    Next lngTMP
    lngLastRow = lngRow
    .Cells(lngRow, 1).Value = "(Arbeitsmappe)"
    .Cells(lngRow, 2).Value = "Aktuelles Arbeitsmappendesign"
    .Cells(lngRow, 3).Value = "Arbeitsmappe"
    For lngTMP = 1 To 12
        lngColor = ThisWorkbook.Theme.ThemeColorScheme.Colors(lngTMP).RGB
        SchreibeThemeFarbe .Cells(lngRow, lngTMP + 3), lngColor
    Next lngTMP
    For lngTMP = 2 To lngLastRow
        lngHit = 0
        For lngCount = 4 To 15
            If Len(.Cells(lngTMP, lngCount).Value2) > 0 Then
                If .Cells(lngTMP, lngCount).Interior.Color = .Cells(lngLastRow, lngCount).Interior.Color Then
                    lngHit = lngHit + 1
                End If
            End If
        Next lngCount
        .Cells(lngTMP, 16).Value = lngHit
    Next lngTMP
    .Range("A1:P1").Font.Bold = True
    .Range("A1:P1").Interior.Color = RGB(220, 220, 220)
    .Range("A" & lngLastRow & ":C" & lngLastRow).Font.Bold = True
    .Range("A" & lngLastRow & ":C" & lngLastRow).Font.Italic = True
    .Range("A" & lngLastRow & ":C" & lngLastRow).Font.Color = vbRed
    .Range("A1:P" & lngLastRow).AutoFilter
    .Columns("A:C").AutoFit
    .Columns("D:O").ColumnWidth = 14
    .Columns("P").AutoFit
    .Rows(1).RowHeight = 30
    Application.ScreenUpdating = True
    MsgBox lngXML & " XML-Farbschemata eingelesen." & vbCrLf & _
           "Aktuelles Arbeitsmappendesign ergänzt." & vbCrLf & _
           "Gesamt: " & lngLastRow - 1 & " Farbschemata.", vbInformation
    End With
Fin:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then MsgBox "Error: " & Err.Number & " " & Err.Description
End Sub
Private Sub ParseFolder(ByVal strPath As String, ByVal strSource As String, ByVal wksSheet As Worksheet, ByRef lngRow As Long, ByRef lngXML As Long, ByVal varNames As Variant)
    Dim objSchema As Object
    Dim strFile As String
    Dim objNode As Object
    Dim lngColor As Long
    Dim strHEX As String
    Dim objXML As Object
    Dim lngTMP As Long
    If Not Len(Dir(strPath, vbDirectory)) = 0 Then
        Set objXML = CreateObject("MSXML2.DOMDocument.6.0")
        objXML.async = False
        objXML.SetProperty "SelectionLanguage", "XPath"
        objXML.SetProperty "SelectionNamespaces", "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'"
        strFile = Dir(strPath & "*.xml")
        Do While Len(strFile) > 0
            If objXML.Load(strPath & strFile) Then
                Set objSchema = objXML.SelectSingleNode("//a:clrScheme")
                If Not objSchema Is Nothing Then
                    wksSheet.Cells(lngRow, 1).Value = strFile
                    wksSheet.Cells(lngRow, 2).Value = objSchema.getAttribute("name")
                    wksSheet.Cells(lngRow, 3).Value = strSource
                    For lngTMP = 0 To 11
                        strHEX = ""
                        Set objNode = objSchema.SelectSingleNode("a:" & varNames(lngTMP) & "/a:srgbClr")
                        If Not objNode Is Nothing Then
                            strHEX = objNode.getAttribute("val")
                        Else
                            Set objNode = objSchema.SelectSingleNode("a:" & varNames(lngTMP) & "/a:sysClr")
                            If Not objNode Is Nothing Then
                                strHEX = objNode.getAttribute("lastClr")
                            End If
                        End If
                        If Len(strHEX) = 6 Then
                            If strHEX Like "[0-9A-Fa-f][0-9A-Fa-f]" & "[0-9A-Fa-f][0-9A-Fa-f]" & "[0-9A-Fa-f][0-9A-Fa-f]" Then
                                lngColor = RGB(CLng("&H" & Mid$(strHEX, 1, 2)), CLng("&H" & Mid$(strHEX, 3, 2)), CLng("&H" & Mid$(strHEX, 5, 2)))
                                SchreibeThemeFarbe wksSheet.Cells(lngRow, lngTMP + 4), lngColor
                            End If
                        End If
                    Next lngTMP
                    lngRow = lngRow + 1
                    lngXML = lngXML + 1
                End If
            End If
            strFile = Dir()
        Loop
    End If
End Sub
Private Sub SchreibeThemeFarbe(ByVal rngCell As Range, ByVal lngColor As Long)
    Dim lngR As Long
    Dim lngG As Long
    Dim lngB As Long
    lngR = lngColor Mod 256
    lngG = (lngColor \ 256) Mod 256
    lngB = (lngColor \ 65536) Mod 256
    With rngCell
        .Value = "#" & _
            Right$("0" & Hex$(lngR), 2) & _
            Right$("0" & Hex$(lngG), 2) & _
            Right$("0" & Hex$(lngB), 2)
        .Interior.Color = lngColor
        If lngR * 0.299 + lngG * 0.587 + lngB * 0.114 < 128 Then
            .Font.Color = vbWhite
        Else
            .Font.Color = vbBlack
        End If
        .HorizontalAlignment = xlCenter
        If Not .Comment Is Nothing Then .Comment.Delete
            .AddComment "RGB(" & lngR & ", " & lngG & ", " & lngB & ")" & vbCrLf & "Long: " & lngColor
            .Comment.Visible = False
    End With
End Sub

' Modul2
Option Explicit
' Excel -VSTO - Toolbox
' VBA - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main_1()
    Dim wksSheet As Worksheet
    Dim strHexColor As String
    Dim wksErg As Worksheet
    Dim varKeys As Variant
    Dim objDict As Object
    Dim lngColor As Long
    Dim strKey As String
    Dim lngMulti As Long
    Dim lngCount As Long
    Dim lngGreen As Long
    Dim lngLast As Long
    Dim lngBlue As Long
    Dim lngRow As Long
    Dim lngAll As Long
    Dim lngRed As Long
    Dim lngTMP As Long
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("XML_Farben")
    Set objDict = CreateObject("Scripting.Dictionary")
    lngLast = wksSheet.Cells(wksSheet.Rows.Count, 1).End(xlUp).Row
    For lngTMP = 2 To lngLast
        For lngCount = 4 To 15
            If Len(wksSheet.Cells(lngTMP, lngCount).Value2) > 0 Then
                lngColor = wksSheet.Cells(lngTMP, lngCount).Interior.Color
                strKey = CStr(lngColor)
                If objDict.Exists(strKey) Then
                    objDict(strKey) = objDict(strKey) + 1
                Else
                    objDict.Add strKey, 1&
                End If
                lngAll = lngAll + 1
            End If
        Next lngCount
    Next lngTMP
    On Error Resume Next
    Set wksErg = wksSheet.Parent.Worksheets("Farbanalyse")
    On Error GoTo Fin
    If wksErg Is Nothing Then
        Set wksErg = wksSheet.Parent.Worksheets.Add(After:=wksSheet)
        wksErg.Name = "Farbanalyse"
    Else
        If wksErg.AutoFilterMode Then wksErg.AutoFilterMode = False
        wksErg.Cells.Clear
    End If
    wksErg.Range("A1:H1").Value = Array( _
        "Long", "HEX", "RGB", "Farbe", _
        "Anzahl", "Farbschema", "Designfarbe", "Herkunft")
    lngRow = 2
    For lngTMP = 2 To lngLast
        For lngCount = 4 To 15
            If Len(wksSheet.Cells(lngTMP, lngCount).Value2) > 0 Then
                lngColor = wksSheet.Cells(lngTMP, lngCount).Interior.Color
                strKey = CStr(lngColor)
                lngRed = lngColor Mod 256
                lngGreen = (lngColor \ 256) Mod 256
                lngBlue = (lngColor \ 65536) Mod 256
                strHexColor = "#" & _
                    Right$("0" & Hex$(lngRed), 2) & _
                    Right$("0" & Hex$(lngGreen), 2) & _
                    Right$("0" & Hex$(lngBlue), 2)
                With wksErg
                    .Cells(lngRow, 1).Value = lngColor
                    .Cells(lngRow, 2).Value = strHexColor
                    .Cells(lngRow, 3).Value = "RGB(" & lngRed & ", " & lngGreen & ", " & lngBlue & ")"
                    .Cells(lngRow, 4).Interior.Color = lngColor
                    .Cells(lngRow, 5).Value = objDict(strKey)
                    .Cells(lngRow, 6).Value = wksSheet.Cells(lngTMP, 2).Value
                    .Cells(lngRow, 7).Value = wksSheet.Cells(1, lngCount).Value
                    .Cells(lngRow, 8).Value = wksSheet.Cells(lngTMP, 3).Value
                End With
                lngRow = lngRow + 1
            End If
        Next lngCount
    Next lngTMP
    For Each varKeys In objDict.Keys
        If objDict(varKeys) > 1 Then
            lngMulti = lngMulti + 1
        End If
    Next varKeys
    With wksErg
        .Range("A1:H1").Font.Bold = True
        .Range("A1:H1").Interior.Color = RGB(220, 220, 220)
        .Rows(1).RowHeight = 30
        .Columns("A").ColumnWidth = 15
        .Columns("B").ColumnWidth = 13
        .Columns("C").ColumnWidth = 22
        .Columns("D").ColumnWidth = 14
        .Columns("E").ColumnWidth = 12
        .Columns("F").ColumnWidth = 32
        .Columns("G").ColumnWidth = 24
        .Columns("H").ColumnWidth = 20
        .Range("A1:H" & lngRow - 1).AutoFilter
        .Range("J2").Value = "Auswertung"
        .Range("J2:K2").Font.Bold = True
        .Range("J3").Value = "Farbeinträge"
        .Range("K3").Value = lngAll
        .Range("J4").Value = "Unterschiedliche Farben"
        .Range("K4").Value = objDict.Count
        .Range("J5").Value = "Mehrfach verwendete Farben"
        .Range("K5").Value = lngMulti
        .Range("J6").Value = "Zusätzliche Vorkommen"
        .Range("K6").Value = lngAll - objDict.Count
        .Columns("J:K").AutoFit
    End With
    MsgBox lngAll & " Farbeinträge untersucht." & vbCrLf & _
        objDict.Count & " unterschiedliche Farben." & vbCrLf & _
        lngMulti & " Farben mehrfach vorhanden.", vbInformation
Fin:
    If Err.Number <> 0 Then MsgBox "Error: " & Err.Number & " " & Err.Description
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0015",
                .Category = DemoCategory.Vba,
                .Title = "Zahlenfolgen - Von Fibonacci bis zur eigenen Folge...",
                .Tags = {"fibonacci", "zahlenfolge", "tribonacci", "power query", "startwerte", "gewichtung"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Von Fibonacci und Lucas bis zu Tribonacci und gewichteten Zahlenfolgen:
Diese Demo zeigt, wie sich mathematische Zahlenfolgen mit modernen Excel-Formeln (LET/LAMBDA/MAP/REDUCE),
VBA und Power Query berechnen lassen. Mit frei wählbaren Startwerten, Gewichtungen und interaktiver Auswahl.

Auch in Power Query und Formeln gelöst.

Fibonacci_and_More.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' VBA aus Tabellenblatt "Power_Query":
Option Explicit
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim blnAktualisieren As Boolean
    Dim loVorgaben As ListObject
    Dim loAnzahl As ListObject
    Dim loStart As ListObject
    Dim blnGueltig As Boolean
    Dim rngVorgaben As Range
    Dim blnEigene As Boolean
    Dim rngEigene As Range
    Dim lngAnzahl As Long
    Dim lngI As Long
    On Error Resume Next
    Set loVorgaben = Me.ListObjects("tblVorgaben")
    Set loStart = Me.ListObjects("tblZahlenfolge")
    Set loAnzahl = Me.ListObjects("tblStartwerte")
    If Err.Number = 0 Then
        blnEigene = loVorgaben.DataBodyRange.Cells(1, 2).Value2 = "Eigene Zahlenfolge"
        Set rngVorgaben = loVorgaben.DataBodyRange
        Set rngEigene = Union(loStart.DataBodyRange, loAnzahl.DataBodyRange)
        blnAktualisieren = Not Intersect(Target, rngVorgaben) Is Nothing
        If blnEigene Then
            blnAktualisieren = blnAktualisieren Or Not Intersect(Target, rngEigene) Is Nothing
        End If
        blnGueltig = True
        If blnAktualisieren And blnEigene Then
            With loAnzahl.DataBodyRange.Cells(1, 1)
                blnGueltig = IsNumeric(.Value2)
                If blnGueltig Then
                    blnGueltig = .Value2 = Fix(.Value2) And .Value2 >= 2 And .Value2 <= 5
                End If
                If blnGueltig Then
                    lngAnzahl = CLng(.Value2)
                End If
            End With
            If blnGueltig Then
                blnGueltig = loStart.ListRows.Count >= lngAnzahl
            End If
            If blnGueltig Then
                For lngI = 1 To lngAnzahl
                    With loStart.DataBodyRange
                        If Len(.Cells(lngI, 1).Value2) = 0 Or Len(.Cells(lngI, 2).Value2) = 0 Then
                            blnGueltig = False
                        ElseIf Not IsNumeric(.Cells(lngI, 1).Value2) Or Not IsNumeric(.Cells(lngI, 2).Value2) Then
                            blnGueltig = False
                        End If
                    End With
                Next lngI
            End If
        End If
        If blnAktualisieren Then
            If blnGueltig Then
                ThisWorkbook.RefreshAll
            Else
                MsgBox "Bitte die Vorgaben prüfen:" & vbCrLf & _
                       "Anzahl Startwerte: 2 bis 5" & vbCrLf & _
                       "Startwerte und Gewichte müssen numerisch sein.", _
                       vbExclamation, "Zahlenfolge"
            End If
        End If
    End If
    If Err.Number <> 0 Then
        MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbCritical, "Zahlenfolge"
    End If
    On Error GoTo 0
End Sub

' VBA aus Modul1:
Option Explicit
Public Function Zahlenfolge(ByVal n As Long, Optional ByVal Startwerte As Variant, Optional ByVal Gewichte As Variant, Optional ByVal TitelModus As Long = 0) As Variant
    Dim arrStart() As Double
    Dim arrGewicht() As Double
    Dim arrErgebnis() As Variant
    Dim varStart As Variant
    Dim varGewicht As Variant
    Dim lngM As Long
    Dim lngI As Long
    Dim lngJ As Long
    Dim dblWert As Double
    Dim lngOffset As Long
    On Error GoTo Fin
    If n < 1 Then GoTo Fin
    If IsMissing(Startwerte) Then
        varStart = Array(0, 1)
    Else
        varStart = Startwerte
    End If
    If IsObject(varStart) Then
        varStart = varStart.Value2
    End If
    If Not IsArray(varStart) Then
        varStart = Array(varStart)
    End If
    lngM = AnzahlElemente(varStart)
    If lngM < 1 Then GoTo Fin
    ReDim arrStart(1 To lngM)
    ReDim arrGewicht(1 To lngM)
    For lngI = 1 To lngM
        arrStart(lngI) = CDbl(ElementWert(varStart, lngI))
    Next lngI
    If IsMissing(Gewichte) Then
        For lngI = 1 To lngM
            arrGewicht(lngI) = 1
        Next lngI
    Else
        varGewicht = Gewichte
        If IsObject(varGewicht) Then
            varGewicht = varGewicht.Value2
        End If
        If Not IsArray(varGewicht) Then
            varGewicht = Array(varGewicht)
        End If
        If AnzahlElemente(varGewicht) <> lngM Then
            GoTo Fin
        End If
        For lngI = 1 To lngM
            arrGewicht(lngI) = CDbl(ElementWert(varGewicht, lngI))
        Next lngI
    End If
    If TitelModus < 0 Or TitelModus > 2 Then GoTo Fin
    lngOffset = IIf(TitelModus = 0, 0, 1)
    ReDim arrErgebnis(1 To n + lngOffset, 1 To 1)
    If TitelModus > 0 Then
        arrErgebnis(1, 1) = FolgenName(arrStart, arrGewicht)
        If TitelModus = 2 Then
            arrErgebnis(1, 1) = arrErgebnis(1, 1) & _
                " | dblStart: " & ArrayText(arrStart) & _
                " | Gewichtung: " & ArrayText(arrGewicht)
        End If
    End If
    For lngI = 1 To WorksheetFunction.Min(n, lngM)
        arrErgebnis(lngI + lngOffset, 1) = arrStart(lngI)
    Next lngI
    For lngI = lngM + 1 To n
        dblWert = 0
        For lngJ = 1 To lngM
            dblWert = dblWert + _
                CDbl(arrErgebnis(lngI - lngJ + lngOffset, 1)) * arrGewicht(lngJ)
        Next lngJ
        arrErgebnis(lngI + lngOffset, 1) = dblWert
    Next lngI
    Zahlenfolge = arrErgebnis
    Exit Function
Fin:
    Zahlenfolge = CVErr(xlErrValue)
End Function
Private Function AnzahlElemente(ByVal varArr As Variant) As Long
    Dim lngR As Long
    Dim lngC As Long
    On Error GoTo Fin
    lngR = UBound(varArr, 1) - LBound(varArr, 1) + 1
    lngC = UBound(varArr, 2) - LBound(varArr, 2) + 1
    AnzahlElemente = lngR * lngC
    Exit Function
Fin:
    AnzahlElemente = UBound(varArr) - LBound(varArr) + 1
End Function
Private Function ElementWert(ByVal varArr As Variant, ByVal lngIndex As Long) As Variant
    Dim lngCols As Long
    Dim lngR As Long
    Dim lngC As Long
    On Error GoTo Fin
    lngCols = UBound(varArr, 2) - LBound(varArr, 2) + 1
    lngR = LBound(varArr, 1) + (lngIndex - 1) \ lngCols
    lngC = LBound(varArr, 2) + (lngIndex - 1) Mod lngCols
    ElementWert = varArr(lngR, lngC)
    Exit Function
Fin:
    ElementWert = varArr(LBound(varArr) + lngIndex - 1)
End Function
Private Function FolgenName(ByRef dblStart() As Double, ByRef dblGewicht() As Double) As String
    Dim blnStandard As Boolean
    Dim lngValue As Long
    Dim lngTMP As Long
    lngValue = UBound(dblStart)
    blnStandard = True
    For lngTMP = 1 To lngValue
        If dblGewicht(lngTMP) <> 1 Then
            blnStandard = False
            Exit For
        End If
    Next lngTMP
    Select Case lngValue
        Case 2
            If blnStandard Then
                Select Case True
                    Case dblStart(1) = 0 And dblStart(2) = 1
                        FolgenName = "Fibonacci 0"
                    Case dblStart(1) = 1 And dblStart(2) = 1
                        FolgenName = "Fibonacci 1"
                    Case dblStart(1) = 2 And dblStart(2) = 1
                        FolgenName = "Lucas"
                End Select
            ElseIf dblStart(1) = 0 And dblStart(2) = 1 Then
                Select Case True
                    Case dblGewicht(1) = 2 And dblGewicht(2) = 1
                        FolgenName = "Pell"
                    Case dblGewicht(1) = 1 And dblGewicht(2) = 2
                        FolgenName = "Jacobsthal"
                End Select
            End If
        Case 3
            If blnStandard Then
                If dblStart(1) = 0 And dblStart(2) = 1 _
                   And dblStart(3) = 1 Then
                    FolgenName = "Tribonacci"
                End If
            End If
        Case 4
            If blnStandard Then
                If dblStart(1) = 0 And dblStart(2) = 0 _
                   And dblStart(3) = 0 And dblStart(4) = 1 Then
                    FolgenName = "Tetranacci"
                End If
            End If
    End Select
    If Len(FolgenName) = 0 Then
        FolgenName = "Eigene Zahlenfolge"
    End If
End Function
Private Function ArrayText(ByRef dblWerte() As Double) As String
    Dim strTMP As String
    Dim lngTMP As Long
    For lngTMP = LBound(dblWerte) To UBound(dblWerte)
        If lngTMP > LBound(dblWerte) Then
            strTMP = strTMP & ";"
        End If
        strTMP = strTMP & CStr(dblWerte(lngTMP))
    Next lngTMP
    ArrayText = "(" & strTMP & ")"
End Function

'############################
' Mann kann auch "Evaluieren" - das ist aber abhängig von der Excelversion.
' Eigene Funktionen funktionieren auch in "älteren" Excel-Versionen.
' Zum Testan aber immer geeignet. ;-)
'Function fibonacciEVA(lngTMP As Long) As Variant
'    fibonacciEVA = Application.Evaluate("=VSTACK(""Fibonacci 0"",LET(n," & lngTMP & ",fib,LAMBDA(selbst,k,IF(k<2,k,selbst(selbst,k-1)+selbst(selbst,k-2))),MAP(SEQUENCE(n,,0),LAMBDA(k,fib(fib,k)))))")
'End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0016",
                .Category = DemoCategory.Vba,
                .Title = "Access Datenbank erstellen - die Dritte...",
                .Tags = {"vba", "access", "adox", "ace", "oledb"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Praxisdemo: Access-Datenbank aus Excel erstellen, Daten ergänzen und Ergebnisse direkt in Excel auswerten.

VBA_Access_dritte_Demo.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' Modul Buttons
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Access_ButtonsAktualisieren()
    Dim dblImportiert As Boolean
    Dim dblVorhanden As Boolean
    Dim varProvider As Variant
    Dim dblTabellen As Boolean
    Dim wksSheet As Worksheet
    Dim lngAnzahl As Long
    Dim strPfad As String
    Dim objCN As Object
    Dim objRS As Object
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Steuerung")
    strPfad = Environ$("TEMP") & "\VBA_Demo_9.accdb"
    With wksSheet
        .Shapes("btnErstellen").Visible = msoTrue
        .Shapes("btnSchreiben").Visible = msoFalse
        .Shapes("btnLesen").Visible = msoFalse
    End With
    dblVorhanden = (Len(Dir$(strPfad)) > 0)
    If Not dblVorhanden Then GoTo Ende
    Set objCN = CreateObject("ADODB.Connection")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        On Error Resume Next
        Err.Clear
        objCN.Open "Provider=" & varProvider & ";Data Source=" & strPfad & ";"
        On Error GoTo Fin
        If objCN.State = 1 Then Exit For
    Next varProvider
    If objCN.State <> 1 Then
        Err.Raise vbObjectError + 400, , "Die vorhandene Datenbank konnte nicht geöffnet werden."
    End If
    Set objRS = objCN.OpenSchema(20)
    Do Until objRS.EOF
        Select Case CStr(objRS.Fields("TABLE_NAME").Value)
            Case "Kunden", "Artikel", "Bestellungen", "Bestellpositionen"
                lngAnzahl = lngAnzahl + 1
        End Select
        objRS.MoveNext
    Loop
    Set objRS = Nothing
    dblTabellen = (lngAnzahl = 4)
    If dblTabellen Then
        wksSheet.Shapes("btnSchreiben").Visible = msoTrue
        Set objRS = objCN.Execute("SELECT COUNT(*) FROM DemoImportLog")
        dblImportiert = (CLng(objRS.Fields(0).Value) > 0)
        objRS.Close
        Set objRS = Nothing
    End If
    If dblImportiert Then
        wksSheet.Shapes("btnLesen").Visible = msoTrue
    End If
Ende:
    On Error Resume Next
    If Not objRS Is Nothing Then
        If objRS.State = 1 Then objRS.Close
    End If
    If Not objCN Is Nothing Then
        If objCN.State = 1 Then objCN.Close
    End If
    Exit Sub
Fin:
    MsgBox "Fehler bei der Buttonsteuerung:" & vbCrLf & Err.Number & " - " & Err.Description, vbExclamation, "Access-Demo 3"
    Resume Ende
End Sub

' Modul Datenbank
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main_Access_3()
    Dim strDescription As String
    Dim varProvider As Variant
    Dim strFileName As String
    Dim strProvider As String
    Dim catCatalog As Object
    Dim objTable As Object
    Dim objIndex As Object
    Dim objConn As Object
    Dim lngError As Long
    strFileName = Environ$("TEMP") & "\VBA_Demo_9.accdb"
    On Error GoTo Fin
    If Len(Dir$(strFileName)) > 0 Then
        If MsgBox("Die Datenbank existiert bereits." & vbCrLf & _
              "Soll sie neu erstellt werden?" & vbCrLf & _
              "Alle vorhandenen Daten gehen verloren!", _
              vbYesNo + vbExclamation, "Access-Demo 3") = vbNo Then Exit Sub
        Kill strFileName
    End If
    Set catCatalog = CreateObject("ADOX.Catalog")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        Err.Clear
        On Error Resume Next
        catCatalog.Create "Provider=" & CStr(varProvider) & ";Data Source=" & strFileName & ";"
        If Err.Number = 0 Then
            strProvider = CStr(varProvider)
            On Error GoTo Fin
            Exit For
        End If
        lngError = Err.Number
        strDescription = Err.Description
        On Error GoTo Fin
    Next varProvider
    If Len(strProvider) = 0 Then
        Err.Raise vbObjectError + 1000, _
            "CreateDataBase_1", _
            "Es wurde kein geeigneter ACE-OLEDB-Provider gefunden." & _
            vbCrLf & vbCrLf & _
            "Letzter Fehler: " & lngError & _
            vbCrLf & strDescription
    End If
    Set objConn = CreateObject("ADODB.Connection")
    With objConn
        .CursorLocation = 3
        .Open "Provider=" & strProvider & ";Data Source=" & strFileName & ";"
        .Execute _
            "CREATE TABLE Kunden (" & _
            "KundenID AUTOINCREMENT CONSTRAINT PK_Kunden PRIMARY KEY, " & _
            "Firma VARCHAR(100), " & _
            "Ansprechpartner VARCHAR(100), " & _
            "Ort VARCHAR(50), " & _
            "Land VARCHAR(50))"
        .Execute _
            "CREATE TABLE Artikel (" & _
            "ArtikelID AUTOINCREMENT CONSTRAINT PK_Artikel PRIMARY KEY, " & _
            "Bezeichnung VARCHAR(100), " & _
            "Preis CURRENCY, " & _
            "Bestand INTEGER)"
        .Execute _
            "CREATE TABLE Bestellungen (" & _
            "BestellID AUTOINCREMENT CONSTRAINT PK_Bestellungen PRIMARY KEY, " & _
            "KundenID LONG, " & _
            "Bestelldatum DATETIME)"
        .Execute _
            "CREATE TABLE Bestellpositionen (" & _
            "PositionsID AUTOINCREMENT CONSTRAINT PK_Bestellpositionen PRIMARY KEY, " & _
            "BestellID LONG, " & _
            "ArtikelID LONG, " & _
            "Menge INTEGER, " & _
            "Einzelpreis CURRENCY)"
        .Execute _
            "ALTER TABLE Bestellungen " & _
            "ADD CONSTRAINT FK_Bestellungen_Kunden " & _
            "FOREIGN KEY (KundenID) REFERENCES Kunden (KundenID)"
        .Execute _
            "ALTER TABLE Bestellpositionen " & _
            "ADD CONSTRAINT FK_Positionen_Bestellungen " & _
            "FOREIGN KEY (BestellID) REFERENCES Bestellungen (BestellID)"
        .Execute _
            "ALTER TABLE Bestellpositionen " & _
            "ADD CONSTRAINT FK_Positionen_Artikel " & _
            "FOREIGN KEY (ArtikelID) REFERENCES Artikel (ArtikelID)"
        .Execute "CREATE TABLE DemoImportLog (" & "Importdatum DATETIME)"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Nordstern GmbH', 'Anna Berger', 'Hamburg', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Rheinblick AG', 'Michael Weber', 'Köln', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Alpenhandel KG', 'Sabine Keller', 'München', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Spree Büroservice', 'Thomas Richter', 'Berlin', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('MainTech GmbH', 'Julia Hartmann', 'Frankfurt', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Elbe Logistik', 'Martin Schulze', 'Dresden', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Westfalen Bürobedarf', 'Petra König', 'Dortmund', 'Deutschland')"
        .Execute "INSERT INTO Kunden (Firma, Ansprechpartner, Ort, Land) VALUES ('Donau Consulting', 'Daniel Fischer', 'Ulm', 'Deutschland')"
        .Execute "INSERT INTO Kunden " & "(Firma, Ansprechpartner, Ort, Land) " & "VALUES ('Muster & Partner GmbH', " & "'Thomas Berger', 'Ulm', 'Deutschland')"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Notebookständer', 29.9, 35)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('USB-C Hub', 39.5, 28)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Funkmaus', 24.9, 42)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Tastatur', 49.9, 21)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Webcam', 59.0, 17)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Headset', 69.9, 14)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Monitorarm', 84.5, 9)"
        .Execute "INSERT INTO Artikel (Bezeichnung, Preis, Bestand) VALUES ('Laptop-Tasche', 44.0, 31)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (1, #01/12/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (2, #01/18/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (1, #02/03/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (4, #02/15/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (5, #03/02/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (3, #03/21/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (6, #04/09/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (2, #04/28/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (7, #05/10/2026#)"
        .Execute "INSERT INTO Bestellungen (KundenID, Bestelldatum) VALUES (8, #05/23/2026#)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (1, 1, 2, 29.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (1, 3, 2, 24.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (2, 2, 3, 39.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (2, 4, 1, 49.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (3, 5, 2, 59)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (3, 6, 1, 69.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (4, 3, 4, 24.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (4, 8, 2, 44)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (5, 7, 2, 84.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (5, 2, 2, 39.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (6, 4, 3, 49.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (7, 6, 2, 69.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (8, 1, 5, 29.9)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (8, 5, 2, 59)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (9, 8, 3, 44)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (10, 2, 1, 39.5)"
        .Execute "INSERT INTO Bestellpositionen (BestellID, ArtikelID, Menge, Einzelpreis) VALUES (10, 3, 2, 24.9)"
        If .State = 1 Then .Close
        Access_ButtonsAktualisieren
        MsgBox "Datenbank wurde erstellt:" & vbCrLf & _
            strFileName & vbCrLf & vbCrLf & _
            "Provider: " & strProvider, vbInformation
    End With
Fin:
    If Err.Number <> 0 Then MsgBox "Fehler: " & Err.Number & vbCrLf & Err.Description, vbExclamation
    If Not objConn Is Nothing Then
        If objConn.State = 1 Then objConn.Close
    End If
    Set objIndex = Nothing
    Set objTable = Nothing
    Set catCatalog = Nothing
    Set objConn = Nothing
End Sub

' Modul Lesen
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Access_DatenLesen()
    Dim lngLetzteSpalte As Long
    Dim varProvider As Variant
    Dim lngLetzteZeile As Long
    Dim wksSheet As Worksheet
    Dim strAuswahl As String
    Dim strMeldung As String
    Dim strPfad As String
    Dim lngAnzahl As Long
    Dim strSQL As String
    Dim lngCount As Long
    Dim objCN As Object
    Dim objRS As Object
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Auswertung")
    strAuswahl = Trim$(CStr(wksSheet.Range("B2").Value))
    Select Case strAuswahl
        Case "Alle Kunden"
            strSQL = "SELECT KundenID, Firma, Ansprechpartner, " & _
                  "Ort, Land FROM Kunden ORDER BY Firma"
        Case "Kunden nach Ort"
            strSQL = "SELECT KundenID, Firma, Ansprechpartner, " & _
                  "Ort, Land FROM Kunden " & _
                  "WHERE Ort LIKE " & _
                  SQLText(wksSheet.Range("D2").Value & "%") & _
                  " ORDER BY Firma"
        Case "Alle Bestellungen"
            strSQL = "SELECT B.BestellID, B.Bestelldatum, " & _
                  "K.Firma, K.Ort " & _
                  "FROM Kunden AS K INNER JOIN Bestellungen AS B " & _
                  "ON K.KundenID = B.KundenID " & _
                  "ORDER BY B.Bestelldatum"
        Case "Bestelldetails"
            strSQL = "SELECT B.BestellID, K.Firma, " & _
                  "B.Bestelldatum, A.Bezeichnung, " & _
                  "P.Menge, P.Einzelpreis, " & _
                  "(P.Menge * P.Einzelpreis) AS Gesamtpreis " & _
                  "FROM ((Kunden AS K " & _
                  "INNER JOIN Bestellungen AS B " & _
                  "ON K.KundenID = B.KundenID) " & _
                  "INNER JOIN Bestellpositionen AS P " & _
                  "ON B.BestellID = P.BestellID) " & _
                  "INNER JOIN Artikel AS A " & _
                  "ON P.ArtikelID = A.ArtikelID " & _
                  "ORDER BY B.BestellID, P.PositionsID"
        Case "Umsatz je Kunde"
            strSQL = "SELECT K.Firma, " & _
                  "SUM(P.Menge * P.Einzelpreis) AS Umsatz " & _
                  "FROM (Kunden AS K " & _
                  "INNER JOIN Bestellungen AS B " & _
                  "ON K.KundenID = B.KundenID) " & _
                  "INNER JOIN Bestellpositionen AS P " & _
                  "ON B.BestellID = P.BestellID " & _
                  "GROUP BY K.KundenID, K.Firma ORDER BY " & _
                  "SUM(P.Menge * P.Einzelpreis) DESC"
        Case "Umsatz je Artikel"
            strSQL = "SELECT A.Bezeichnung, " & _
                  "SUM(P.Menge) AS Gesamtmenge, " & _
                  "SUM(P.Menge * P.Einzelpreis) AS Umsatz " & _
                  "FROM Artikel AS A " & _
                  "INNER JOIN Bestellpositionen AS P " & _
                  "ON A.ArtikelID = P.ArtikelID " & _
                  "GROUP BY A.Bezeichnung ORDER BY " & _
                  "SUM(P.Menge * P.Einzelpreis) DESC"
        Case "Kunden ohne Bestellung"
            strSQL = "SELECT K.KundenID, K.Firma, K.Ort " & _
                  "FROM Kunden AS K LEFT JOIN Bestellungen AS B " & _
                  "ON K.KundenID = B.KundenID " & _
                  "WHERE B.BestellID IS NULL ORDER BY K.Firma"
        Case "Artikel mit geringem Bestand"
            strSQL = "SELECT ArtikelID, Bezeichnung, Preis, Bestand " & _
                  "FROM Artikel WHERE Bestand < " & CLng(wksSheet.Range("F2").Value) & _
                  " ORDER BY Bestand"
        Case Else
            MsgBox "Bitte eine gültige Abfrage in B2 auswählen.", _
                   vbExclamation
            Exit Sub
    End Select
    strPfad = Environ$("TEMP") & "\VBA_Demo_9.accdb"
    If Len(Dir$(strPfad)) = 0 Then
        MsgBox "Datenbank nicht gefunden:" & vbCrLf & strPfad, vbExclamation
        Exit Sub
    End If
    Set objCN = CreateObject("ADODB.Connection")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        On Error Resume Next
        Err.Clear
        objCN.Open "Provider=" & varProvider & ";Data Source=" & strPfad & ";"
        On Error GoTo Fin
        If objCN.State = 1 Then Exit For
    Next varProvider
    If objCN.State <> 1 Then
        Err.Raise vbObjectError + 200, , "Kein geeigneter ACE-Provider gefunden."
    End If
    Set objRS = CreateObject("ADODB.Recordset")
    objRS.Open strSQL, objCN, 3, 1
    lngAnzahl = objRS.RecordCount
    With wksSheet
        lngLetzteZeile = .Cells(.Rows.Count, 1).End(xlUp).Row
        lngLetzteSpalte = .Cells(5, .Columns.Count).End(xlToLeft).Column
        .Range(.Cells(5, 1), .Cells(Application.Max(5, lngLetzteZeile), Application.Max(8, lngLetzteSpalte))).Clear
        .Range("J2").Value = strSQL
        For lngCount = 0 To objRS.Fields.Count - 1
            .Cells(5, lngCount + 1).Value = objRS.Fields(lngCount).Name
        Next lngCount
        If lngAnzahl > 0 Then
            .Range("A6").CopyFromRecordset objRS
        End If
        Access_ErgebnisFormatieren wksSheet, objRS, lngAnzahl
        With .Range(.Cells(5, 1), .Cells(5, objRS.Fields.Count))
            .Font.Bold = True
            .Interior.Color = RGB(47, 85, 151)
            .Font.Color = vbWhite
        End With
        .Range(.Cells(5, 1), .Cells(5, objRS.Fields.Count)).EntireColumn.AutoFit
    End With
    MsgBox "Abfrage: " & strAuswahl & vbCrLf & "Gefundene Datensätze: " & lngAnzahl, vbInformation
Ende:
    On Error Resume Next
    If Not objRS Is Nothing Then
        If objRS.State = 1 Then objRS.Close
    End If
    If Not objCN Is Nothing Then
        If objCN.State = 1 Then objCN.Close
    End If
    Exit Sub
Fin:
    strMeldung = "Fehler " & Err.Number & vbCrLf & Err.Description
    MsgBox strMeldung, vbCritical, "Access-Demo 3"
    Resume Ende
End Sub
Private Function SQLText(ByVal varWert As Variant) As String
    SQLText = "'" & Replace(CStr(varWert), "'", "''") & "'"
End Function
Private Sub Access_ErgebnisFormatieren(ByVal wksSheet As Worksheet, ByVal objRS As Object, ByVal lngAnzahl As Long)
    Dim strFeldname As String
    Dim lngCount As Long
    Dim rngRange As Range
    If lngAnzahl <= 0 Then Exit Sub
    For lngCount = 0 To objRS.Fields.Count - 1
        strFeldname = LCase$(objRS.Fields(lngCount).Name)
        Set rngRange = wksSheet.Range(wksSheet.Cells(6, lngCount + 1), wksSheet.Cells(5 + lngAnzahl, lngCount + 1))
        Select Case strFeldname
            Case "bestelldatum", "importdatum"
                rngRange.NumberFormat = "dd.mm.yyyy"
            Case "preis", "einzelpreis", "gesamtpreis", "umsatz"
                rngRange.NumberFormat = "#,##0.00 ""€"""
            Case "bestand", "menge", "gesamtmenge"
                rngRange.NumberFormat = "0"
        End Select
    Next lngCount
End Sub

' Modul Orteauslesen
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Access_Ortsliste()
    Dim varProvider As Variant
    Dim lngLetzteZeile As Long
    Dim wksSheet As Worksheet
    Dim strMeldung As String
    Dim strPfad As String
    Dim lngAnzahl As Long
    Dim objCN As Object
    Dim objRS As Object
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Auswertung")
    strPfad = Environ$("TEMP") & "\VBA_Demo_9.accdb"
    If Len(Dir$(strPfad)) = 0 Then
        MsgBox "Datenbank nicht gefunden:" & vbCrLf & strPfad, vbExclamation
        Exit Sub
    End If
    Set objCN = CreateObject("ADODB.Connection")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        On Error Resume Next
        Err.Clear
        objCN.Open "Provider=" & varProvider & ";Data Source=" & strPfad & ";"
        On Error GoTo Fin
        If objCN.State = 1 Then Exit For
    Next varProvider
    If objCN.State <> 1 Then
        Err.Raise vbObjectError + 300, , "Kein geeigneter ACE-Provider gefunden."
    End If
    Set objRS = objCN.Execute( _
        "SELECT DISTINCT Ort FROM Kunden " & _
        "WHERE Ort IS NOT NULL AND Ort <> '' " & _
        "ORDER BY Ort")
    wksSheet.Range("AA2:AA" & wksSheet.Rows.Count).ClearContents
    If Not objRS.EOF Then
        wksSheet.Range("AA2").CopyFromRecordset objRS
    End If
    lngLetzteZeile = wksSheet.Cells(wksSheet.Rows.Count, "AA").End(xlUp).Row
    If lngLetzteZeile < 2 Then
        Err.Raise vbObjectError + 301, , "Keine Orte in der Datenbank vorhanden."
    End If
    lngAnzahl = lngLetzteZeile - 1
    With wksSheet.Range("D2").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=$AA$2:$AA$" & lngLetzteZeile
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = True
        .ErrorTitle = "Ungültiger Ort"
        .ErrorMessage = "Bitte einen Ort aus der Liste auswählen."
    End With
    If Application.CountIf( _
        wksSheet.Range("AA2:AA" & lngLetzteZeile), _
        wksSheet.Range("D2").Value) = 0 Then
        wksSheet.Range("D2").Value = wksSheet.Range("AA2").Value
    End If
    wksSheet.Columns("AA").Hidden = True
    MsgBox lngAnzahl & " Orte aus Access übernommen.", vbInformation
Ende:
    On Error Resume Next
    If Not objRS Is Nothing Then
        If objRS.State = 1 Then objRS.Close
    End If
    If Not objCN Is Nothing Then
        If objCN.State = 1 Then objCN.Close
    End If
    Exit Sub
Fin:
    strMeldung = "Fehler " & Err.Number & vbCrLf & Err.Description
    MsgBox strMeldung, vbCritical, "Access-Ortsliste"
    Resume Ende
End Sub

' Modul Schreiben
Option Explicit
' Excel-VSTO-Toolbox
' VBA-Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private Const DB_DATEI As String = "VBA_Demo_9.accdb"
Public Sub Access_DatenSchreiben()
    Dim lngZaehler(1 To 4) As Long
    Dim blnTransaktion As Boolean
    Dim objBestellungen As Object
    Dim blnImportiert As Boolean
    Dim varProvider As Variant
    Dim wksSheet As Worksheet
    Dim strMeldung As String
    Dim lngArtikelID As Long
    Dim lngBestellID As Long
    Dim objArtikel As Object
    Dim objKunden As Object
    Dim lngKundenID As Long
    Dim strPfad As String
    Dim strSQL As String
    Dim lngCount As Long
    Dim strRef As String
    Dim objCN As Object
    Dim objRS As Object
    On Error GoTo Fin
    strPfad = Environ$("TEMP") & "\" & DB_DATEI
    If Len(Dir$(strPfad)) = 0 Then
        MsgBox "Datenbank nicht gefunden:" & vbCrLf & strPfad, vbExclamation
        Exit Sub
    End If
    Set objCN = CreateObject("ADODB.Connection")
    For Each varProvider In Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        On Error Resume Next
        Err.Clear
        objCN.Open "Provider=" & varProvider & ";Data Source=" & strPfad & ";"
        On Error GoTo Fin
        If objCN.State = 1 Then Exit For
    Next varProvider
    If objCN.State <> 1 Then
        Err.Raise vbObjectError + 100, , "Kein geeigneter ACE-Provider gefunden."
    End If
    Set objRS = objCN.OpenSchema(20)
    Set objRS = objCN.Execute("SELECT COUNT(*) FROM DemoImportLog")
    blnImportiert = (CLng(objRS.Fields(0).Value) > 0)
    objRS.Close
    Set objRS = Nothing
    If blnImportiert Then
        MsgBox "Die zusätzlichen Daten wurden bereits importiert.", vbInformation
        ThisWorkbook.Worksheets("Steuerung") _
            .Shapes("btnLesen").Visible = msoTrue
        GoTo Ende
    End If
    Set objKunden = CreateObject("Scripting.Dictionary")
    Set objArtikel = CreateObject("Scripting.Dictionary")
    Set objBestellungen = CreateObject("Scripting.Dictionary")
    objKunden.CompareMode = vbTextCompare
    objArtikel.CompareMode = vbTextCompare
    objBestellungen.CompareMode = vbTextCompare
    objCN.BeginTrans
    blnTransaktion = True
    Set wksSheet = ThisWorkbook.Worksheets("Neue_Kunden")
    For lngCount = 2 To lngLetzteZeile(wksSheet)
        strRef = Trim$(CStr(wksSheet.Cells(lngCount, 1).Value))
        If Len(strRef) = 0 Or objKunden.Exists(strRef) Then
            Err.Raise vbObjectError + 101, , "Ungültige Kundenreferenz in Zeile " & lngCount
        End If
        strSQL = "INSERT INTO Kunden " & _
            "(Firma, Ansprechpartner, Ort, Land) VALUES (" & _
            SQLText(wksSheet.Cells(lngCount, 2).Value) & "," & _
            SQLText(wksSheet.Cells(lngCount, 3).Value) & "," & _
            SQLText(wksSheet.Cells(lngCount, 4).Value) & "," & _
            SQLText(wksSheet.Cells(lngCount, 5).Value) & ")"
        objCN.Execute strSQL
        objKunden.Add strRef, NeueID(objCN)
        lngZaehler(1) = lngZaehler(1) + 1
    Next lngCount
    Set wksSheet = ThisWorkbook.Worksheets("Neue_Artikel")
    For lngCount = 2 To lngLetzteZeile(wksSheet)
        strRef = Trim$(CStr(wksSheet.Cells(lngCount, 1).Value))
        If Len(strRef) = 0 Or objArtikel.Exists(strRef) Then
            Err.Raise vbObjectError + 102, , "Ungültige Artikelreferenz in Zeile " & lngCount
        End If
        strSQL = "INSERT INTO Artikel " & _
            "(Bezeichnung, Preis, Bestand) VALUES (" & _
            SQLText(wksSheet.Cells(lngCount, 2).Value) & "," & _
            SQLZahl(wksSheet.Cells(lngCount, 3).Value) & "," & _
            CLng(wksSheet.Cells(lngCount, 4).Value) & ")"
        objCN.Execute strSQL
        objArtikel.Add strRef, NeueID(objCN)
        lngZaehler(2) = lngZaehler(2) + 1
    Next lngCount
    Set wksSheet = ThisWorkbook.Worksheets("Neue_Bestellungen")
    For lngCount = 2 To lngLetzteZeile(wksSheet)
        strRef = Trim$(CStr(wksSheet.Cells(lngCount, 1).Value))
        If Len(strRef) = 0 Or objBestellungen.Exists(strRef) Then
            Err.Raise vbObjectError + 103, , "Ungültige Bestellreferenz in Zeile " & lngCount
        End If
        lngKundenID = ReferenzID(objCN, objKunden, wksSheet.Cells(lngCount, 2).Value, "Kunden", "KundenID")
        If Not IsDate(wksSheet.Cells(lngCount, 3).Value) Then
            Err.Raise vbObjectError + 104, , "Ungültiges Datum in Zeile " & lngCount
        End If
        strSQL = "INSERT INTO Bestellungen " & _
            "(KundenID, Bestelldatum) VALUES (" & _
            lngKundenID & ",#" & Format$(CDate(wksSheet.Cells(lngCount, 3).Value), "mm\/dd\/yyyy") & "#)"
        objCN.Execute strSQL
        objBestellungen.Add strRef, NeueID(objCN)
        lngZaehler(3) = lngZaehler(3) + 1
    Next lngCount
    Set wksSheet = ThisWorkbook.Worksheets("Neue_Positionen")
    For lngCount = 2 To lngLetzteZeile(wksSheet)
        lngBestellID = ReferenzID(objCN, objBestellungen, wksSheet.Cells(lngCount, 1).Value, "Bestellungen", "BestellID")
        lngArtikelID = ReferenzID(objCN, objArtikel, wksSheet.Cells(lngCount, 2).Value, "Artikel", "ArtikelID")
        If Not IsNumeric(wksSheet.Cells(lngCount, 3).Value) Then
            Err.Raise vbObjectError + 105, , "Ungültige Menge in Zeile " & lngCount
        End If
        If CLng(wksSheet.Cells(lngCount, 3).Value) <= 0 Then
            Err.Raise vbObjectError + 106, , "Menge muss positiv sein. Zeile " & lngCount
        End If
        strSQL = "INSERT INTO Bestellpositionen " & _
            "(BestellID, ArtikelID, Menge, Einzelpreis) VALUES (" & _
            lngBestellID & "," & lngArtikelID & "," & _
            CLng(wksSheet.Cells(lngCount, 3).Value) & "," & _
            SQLZahl(wksSheet.Cells(lngCount, 4).Value) & ")"
        objCN.Execute strSQL
        lngZaehler(4) = lngZaehler(4) + 1
    Next lngCount
    objCN.Execute "INSERT INTO DemoImportLog (Importdatum) " & "VALUES (Now())"
    objCN.CommitTrans
    blnTransaktion = False
    Access_ButtonsAktualisieren
    MsgBox "Daten erfolgreich übertragen!" & vbCrLf & vbCrLf & _
       lngZaehler(1) & " Kunden" & vbCrLf & _
       lngZaehler(2) & " Artikel" & vbCrLf & _
       lngZaehler(3) & " Bestellungen" & vbCrLf & _
       lngZaehler(4) & " Bestellpositionen", vbInformation
Ende:
    On Error Resume Next
    If Not objRS Is Nothing Then
        If objRS.State = 1 Then objRS.Close
    End If
    If Not objCN Is Nothing Then
        If objCN.State = 1 Then objCN.Close
    End If
    Exit Sub
Fin:
    strMeldung = "Fehler " & Err.Number & vbCrLf & Err.Description
    On Error Resume Next
    If blnTransaktion Then objCN.RollbackTrans
    MsgBox strMeldung, vbCritical, "Access-Demo 3"
    Resume Ende
End Sub
Private Function lngLetzteZeile(ByVal wksSheet As Worksheet) As Long
    lngLetzteZeile = wksSheet.Cells(wksSheet.Rows.Count, 1).End(xlUp).Row
End Function
Private Function SQLText(ByVal varWert As Variant) As String
    SQLText = "'" & Replace(CStr(varWert), "'", "''") & "'"
End Function
Private Function SQLZahl(ByVal varWert As Variant) As String
    If Not IsNumeric(varWert) Then
        Err.Raise vbObjectError + 110, , "Ungültiger Zahlenwert: " & CStr(varWert)
    End If
    SQLZahl = Trim$(Str$(CDbl(varWert)))
End Function
Private Function NeueID(ByVal objCN As Object) As Long
    Dim objRS As Object
    Set objRS = objCN.Execute("SELECT @@IDENTITY")
    NeueID = CLng(objRS.Fields(0).Value)
    objRS.Close
End Function
Private Function ReferenzID( _
    ByVal objCN As Object, _
    ByVal objZuordnung As Object, _
    ByVal varWert As Variant, _
    ByVal strTabellenname As String, _
    ByVal strIDFeld As String) As Long
    Dim strRef As String
    Dim objRS As Object
    Dim lngID As Long
    strRef = Trim$(CStr(varWert))
    If UCase$(Left$(strRef, 4)) = "ALT:" Then
        If Not IsNumeric(Mid$(strRef, 5)) Then
            Err.Raise vbObjectError + 120, , "Ungültige ALT-Referenz: " & strRef
        End If
        lngID = CLng(Mid$(strRef, 5))
        If lngID <= 0 Then
            Err.Raise vbObjectError + 121, , "Ungültige ID: " & strRef
        End If
        Set objRS = objCN.Execute( _
            "SELECT COUNT(*) FROM [" & strTabellenname & "] " & _
            "WHERE [" & strIDFeld & "]=" & lngID)
        If CLng(objRS.Fields(0).Value) = 0 Then
            objRS.Close
            Err.Raise vbObjectError + 122, , "Datensatz nicht vorhanden: " & strRef
        End If
        objRS.Close
        ReferenzID = lngID
    ElseIf objZuordnung.Exists(strRef) Then
        ReferenzID = CLng(objZuordnung(strRef))
    Else
        Err.Raise vbObjectError + 123, , "Unbekannte Referenz: " & strRef
    End If
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0017",
                .Category = DemoCategory.Vba,
                .Title = "Kalender - lang und quer - erstellen...",
                .Tags = {"kalender", "vba", "funktion", "function", "bundesland", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Jahreskalender für alle 16 Bundesländer mit gesetzlichen Feiertagen, ISO-Kalenderwochen, Schaltjahren und zwei Ansichten.
Gelöst mit Formeln, VBA und Power Query.

Kalender_Formel_VBA_Power_Query.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modKalender
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub VBA_Kalender_Erstellen()
    Dim xlBerechnung As XlCalculation
    Dim wksVorgaben As Worksheet
    Dim varDatenLang As Variant
    Dim varDatenQuer As Variant
    Dim blnxlAnzeige As Boolean
    Dim strFehlerText As String
    Dim blnxlEvents As Boolean
    Dim blnMitHeute As Boolean
    Dim objFeiertage As Object
    Dim blnMitKW As Boolean
    Dim blnMitFT As Boolean
    Dim strLand As String
    Dim lngJahr As Long
    On Error GoTo Fin
    Set wksVorgaben = ThisWorkbook.Worksheets("Vorgaben")
    If Not IsNumeric(wksVorgaben.Range("A2").Value2) Then
        MsgBox "Bitte ein gültiges Kalenderjahr eingeben.", vbExclamation
        Exit Sub
    End If
    lngJahr = CLng(wksVorgaben.Range("A2").Value2)
    If lngJahr < 1900 Or lngJahr > 9998 Then
        MsgBox "Das Jahr muss zwischen 1900 und 9998 liegen.", vbExclamation
        Exit Sub
    End If
    strLand = Trim$(CStr(wksVorgaben.Range("B2").Value2))
    blnMitKW = CBool(wksVorgaben.Range("D2").Value)
    blnMitFT = CBool(wksVorgaben.Range("E2").Value)
    blnMitHeute = CBool(wksVorgaben.Range("F2").Value)
    xlBerechnung = Application.Calculation
    blnxlEvents = Application.EnableEvents
    blnxlAnzeige = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Set objFeiertage = FeiertageBerechnen(lngJahr, strLand)
    KalenderDatenErstellen lngJahr, objFeiertage, blnMitKW, varDatenLang, varDatenQuer
    KalenderLangErstellen varDatenLang, blnMitFT, blnMitHeute
    KalenderQuerErstellen varDatenQuer, blnMitFT, blnMitHeute
Result:
    Application.Calculation = xlBerechnung
    Application.EnableEvents = blnxlEvents
    Application.ScreenUpdating = blnxlAnzeige
    If Len(strFehlerText) > 0 Then
        MsgBox strFehlerText, vbExclamation, "Kalender-Demo"
    Else
        MsgBox "Beide VBA-Kalender für " & lngJahr & " wurden erstellt.", vbInformation
    End If
    Exit Sub
Fin:
    strFehlerText = "Fehler " & Err.Number & ": " & Err.Description
    Resume Result
End Sub
Private Function OsterSonntag(ByVal lngJahr As Long) As Date
    Dim lngMonat As Long
    Dim lngTag As Long
    Dim lngA As Long
    Dim lngB As Long
    Dim lngC As Long
    Dim lngD As Long
    Dim lngE As Long
    Dim lngF As Long
    Dim lngG As Long
    Dim lngH As Long
    Dim lngI As Long
    Dim lngJ As Long
    Dim lngK As Long
    Dim lngL As Long
    lngA = lngJahr Mod 19
    lngB = lngJahr \ 100
    lngC = lngJahr Mod 100
    lngD = lngB \ 4
    lngE = lngB Mod 4
    lngF = (lngB + 8) \ 25
    lngG = (lngB - lngF + 1) \ 3
    lngH = (19 * lngA + lngB - lngD - lngG + 15) Mod 30
    lngI = lngC \ 4
    lngJ = lngC Mod 4
    lngK = (32 + 2 * lngE + 2 * lngI - lngH - lngJ) Mod 7
    lngL = (lngA + 11 * lngH + 22 * lngK) \ 451
    lngMonat = (lngH + lngK - 7 * lngL + 114) \ 31
    lngTag = ((lngH + lngK - 7 * lngL + 114) Mod 31) + 1
    OsterSonntag = DateSerial(lngJahr, lngMonat, lngTag)
End Function
Private Function FeiertageBerechnen(ByVal lngJahr As Long, ByVal strLand As String) As Object
    Dim datDaten(1 To 20) As Date
    Dim wksSheet As Worksheet
    Dim lngDatumKey As Long
    Dim strName As String
    Dim objDict As Object
    Dim datOstern As Date
    Dim varCol As Variant
    Dim lngTMP1 As Long
    Set wksSheet = ThisWorkbook.Worksheets("Feiertage")
    Set objDict = CreateObject("Scripting.Dictionary")
    varCol = Application.Match(strLand, wksSheet.Range("I1:X1"), 0)
    If IsError(varCol) Then
        Err.Raise vbObjectError + 100, , "Bundesland nicht in der Matrix gefunden: " & strLand
    End If
    datOstern = OsterSonntag(lngJahr)
    datDaten(1) = DateSerial(lngJahr, 1, 1)
    datDaten(2) = DateSerial(lngJahr, 1, 6)
    datDaten(3) = DateSerial(lngJahr, 3, 8)
    datDaten(4) = datOstern - 2
    datDaten(5) = datOstern
    datDaten(6) = datOstern + 1
    datDaten(7) = DateSerial(lngJahr, 5, 1)
    datDaten(8) = datOstern + 39
    datDaten(9) = datOstern + 49
    datDaten(10) = datOstern + 50
    datDaten(11) = datOstern + 60
    datDaten(12) = DateSerial(lngJahr, 8, 8)
    datDaten(13) = DateSerial(lngJahr, 8, 15)
    datDaten(14) = DateSerial(lngJahr, 9, 20)
    datDaten(15) = DateSerial(lngJahr, 10, 3)
    datDaten(16) = DateSerial(lngJahr, 10, 31)
    datDaten(17) = DateSerial(lngJahr, 11, 1)
    datDaten(18) = DateSerial(lngJahr, 11, 22) - ((Weekday(DateSerial(lngJahr, 11, 22), vbMonday) - 3 + 7) Mod 7)
    datDaten(19) = DateSerial(lngJahr, 12, 25)
    datDaten(20) = DateSerial(lngJahr, 12, 26)
    For lngTMP1 = 1 To 20
        If Val(wksSheet.Cells(lngTMP1 + 1, CLng(varCol) + 8).Value2) = 1 Then
            strName = CStr(wksSheet.Cells(lngTMP1 + 1, "H").Value2)
            lngDatumKey = CLng(datDaten(lngTMP1))
            objDict(lngDatumKey) = strName
        End If
    Next lngTMP1
    Set FeiertageBerechnen = objDict
End Function
Private Sub KalenderDatenErstellen(ByVal lngJahr As Long, ByVal objFeiertage As Object, ByVal blnMitKW As Boolean, ByRef varLang As Variant, ByRef varQuer As Variant)
    Dim varZeilen() As Variant
    Dim lngTage() As Variant
    Dim strName As String
    Dim datDatum As Date
    Dim strTyp As String
    Dim varKW As Variant
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim lngTMP3 As Long
    Dim lngWT As Long
    lngTMP1 = CLng(DateSerial(lngJahr + 1, 1, 1) - DateSerial(lngJahr, 1, 1))
    ReDim lngTage(1 To lngTMP1, 1 To 5)
    ReDim varZeilen(1 To 5, 1 To lngTMP1)
    For lngTMP2 = 1 To lngTMP1
        datDatum = DateSerial(lngJahr, 1, lngTMP2)
        lngWT = Weekday(datDatum, vbMonday)
        strName = vbNullString
        If objFeiertage.Exists(CLng(datDatum)) Then
            strName = objFeiertage(CLng(datDatum))
        End If
        Select Case True
            Case Len(strName) > 0
                strTyp = "Feiertag"
            Case lngWT = 6
                strTyp = "Samstag"
            Case lngWT = 7
                strTyp = "Sonntag"
            Case Else
                strTyp = "Werktag"
        End Select
        varKW = vbNullString
        If blnMitKW Then varKW = ISO_KW(datDatum)
        lngTage(lngTMP2, 1) = datDatum
        lngTage(lngTMP2, 2) = Format$(datDatum, "dddd")
        lngTage(lngTMP2, 3) = varKW
        lngTage(lngTMP2, 4) = strName
        lngTage(lngTMP2, 5) = strTyp
        For lngTMP3 = 1 To 5
            varZeilen(lngTMP3, lngTMP2) = lngTage(lngTMP2, lngTMP3)
        Next lngTMP3
    Next lngTMP2
    varLang = lngTage
    varQuer = varZeilen
End Sub
Private Function ISO_KW(ByVal datDatum As Date) As Long
    Dim datVierterJanuar As Date
    Dim datErsterMontag As Date
    Dim datDonnerstag As Date
    datDonnerstag = datDatum + 4 - Weekday(datDatum, vbMonday)
    datVierterJanuar = DateSerial(Year(datDonnerstag), 1, 4)
    datErsterMontag = datVierterJanuar - Weekday(datVierterJanuar, vbMonday) + 1
    ISO_KW = (CLng(datDonnerstag - datErsterMontag) \ 7) + 1
End Function
Private Function KalenderBlatt(ByVal strTabName As String) As Worksheet
    Dim wksSheet As Worksheet
    On Error Resume Next
    Set wksSheet = ThisWorkbook.Worksheets(strTabName)
    On Error GoTo 0
    If wksSheet Is Nothing Then
        Set wksSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wksSheet.Name = strTabName
    Else
        With wksSheet
            .Rows("1:5").Clear
            .Columns("A:E").Clear
        End With
    End If
    Set KalenderBlatt = wksSheet
End Function
Private Sub KalenderLangErstellen(ByRef varDaten As Variant, ByVal blnMitFT As Boolean, ByVal blnMitHeute As Boolean)
    Dim wksSheet As Worksheet
    Dim rngBereich As Range
    Dim datDatum As Date
    Dim strTyp As String
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Set wksSheet = KalenderBlatt("VBA_Kalender_Lang")
    wksSheet.Range("A1:E1").Value = Array("Datum", "Wochentag", "ISO-KW", "Feiertag", "Tagestyp")
    lngTMP1 = UBound(varDaten, 1)
    Set rngBereich = wksSheet.Range("A2").Resize(lngTMP1, 5)
    rngBereich.Value = varDaten
    wksSheet.Columns("A").NumberFormat = "dd.mm.yyyy"
    wksSheet.Columns("A:E").AutoFit
    With wksSheet.Range("A1:E1")
        .Font.Bold = True
        .Interior.Color = RGB(35, 65, 100)
        .Font.Color = vbWhite
    End With
    For lngTMP2 = 1 To lngTMP1
        datDatum = varDaten(lngTMP2, 1)
        strTyp = CStr(varDaten(lngTMP2, 5))
        With wksSheet.Range("A" & lngTMP2 + 1 & ":E" & lngTMP2 + 1)
            Select Case strTyp
                Case "Feiertag"
                    If blnMitFT Then .Interior.Color = RGB(255, 210, 210)
                Case "Samstag"
                    .Interior.Color = RGB(220, 235, 250)
                Case "Sonntag"
                    .Interior.Color = RGB(255, 235, 235)
            End Select
            If blnMitHeute And datDatum = Date Then
                HeuteRahmen .Cells
            End If
        End With
    Next lngTMP2
    wksSheet.Activate
    wksSheet.Range("A2").Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
End Sub
Private Sub KalenderQuerErstellen(ByRef varDaten As Variant, ByVal blnMitFT As Boolean, ByVal blnMitHeute As Boolean)
    Dim wksSheet As Worksheet
    Dim strTyp As String
    Dim datDatum As Date
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim rngCol As Range
    Set wksSheet = KalenderBlatt("VBA_Kalender_Quer")
    wksSheet.Range("A1:A5").Value = Application.Transpose(Array("Datum", "Wochentag", "ISO-KW", "Feiertag", "Tagestyp"))
    lngTMP1 = UBound(varDaten, 2)
    wksSheet.Range("B1").Resize(5, lngTMP1).Value = varDaten
    wksSheet.Range("B1").Resize(1, lngTMP1).NumberFormat = "dd.mm.yyyy"
    wksSheet.Columns("A").ColumnWidth = 17
    With wksSheet.Range("A1:A5")
        .Font.Bold = True
        .Interior.Color = RGB(35, 65, 100)
        .Font.Color = vbWhite
    End With
    For lngTMP2 = 1 To lngTMP1
        datDatum = varDaten(1, lngTMP2)
        strTyp = CStr(varDaten(5, lngTMP2))
        Set rngCol = wksSheet.Cells(1, lngTMP2 + 1).Resize(5, 1)
        rngCol.EntireColumn.AutoFit
        If rngCol.ColumnWidth < 13 Then rngCol.ColumnWidth = 13
        If rngCol.ColumnWidth > 24 Then rngCol.ColumnWidth = 24
        Select Case strTyp
            Case "Feiertag"
                If blnMitFT Then rngCol.Interior.Color = RGB(255, 210, 210)
            Case "Samstag"
                rngCol.Interior.Color = RGB(220, 235, 250)
                WochenendRahmen rngCol, True
            Case "Sonntag"
                rngCol.Interior.Color = RGB(255, 235, 235)
                WochenendRahmen rngCol, False
        End Select
        If blnMitHeute And datDatum = Date Then
            HeuteRahmen rngCol
        End If
    Next lngTMP2
    wksSheet.Activate
    wksSheet.Range("B2").Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
End Sub
Private Sub WochenendRahmen(ByVal rngBereich As Range, ByVal blnSamstag As Boolean)
    Dim xlKante As XlBordersIndex
    If blnSamstag Then
        xlKante = xlEdgeLeft
    Else
        xlKante = xlEdgeRight
    End If
    With rngBereich.Borders(xlKante)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(90, 120, 150)
    End With
End Sub
Private Sub HeuteRahmen(ByVal rngBereich As Range)
    Dim varKante As Variant
    rngBereich.Font.Bold = True
    For Each varKante In Array(xlEdgeLeft, xlEdgeRight, xlEdgeTop, xlEdgeBottom)
        With rngBereich.Borders(CLng(varKante))
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = RGB(0, 140, 80)
        End With
    Next varKante
End Sub


' modKalenderPruefung
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Private Const MAX_TAGE As Long = 366
Public Sub Kalender_Pruefen()
    Dim wksBlatt(1 To 6) As Worksheet
    Dim varDaten(1 To 6) As Variant
    Dim varProtokoll() As Variant
    Dim blnErfolgreich As Boolean
    Dim blnAltAnzeige As Boolean
    Dim wksVorgaben As Worksheet
    Dim wkbWorkBook As Workbook
    Dim strTestZelle As String
    Dim wksSheet As Worksheet
    Dim strTestWert As String
    Dim strRefZelle As String
    Dim lngFehlerzahl As Long
    Dim lngMaxFehler As Long
    Dim Ausgabe() As Variant
    Dim varFelder As Variant
    Dim strRefWert As String
    Dim varNamen As Variant
    Dim lngTestNr As Long
    Dim datDatum As Date
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim lngTMP3 As Long
    Dim lngTMP4 As Long
    Dim lngTMP5 As Long
    Dim lngJahr As Long
    Dim lngTage As Long
    On Error GoTo Fin
    Set wkbWorkBook = ThisWorkbook
    Set wksVorgaben = wkbWorkBook.Worksheets("Vorgaben")
    lngJahr = CLng(wksVorgaben.Range("A2").Value2)
    If lngJahr < 1900 Or lngJahr > 9998 Then
        Err.Raise vbObjectError + 101, , "Ungültiges Kalenderjahr."
    End If
    lngTage = DateDiff("d", DateSerial(lngJahr, 1, 1), DateSerial(lngJahr + 1, 1, 1))
    varNamen = Array("Formel_Kalender_Lang", "VBA_Kalender_Lang", "PQ_Kalender_Lang", "Formel_Kalender_Quer", "VBA_Kalender_Quer", "PQ_Kalender_Quer")
    varFelder = Array("Datum", "Wochentag", "KW", "Feiertag", "Tagestyp")
    blnAltAnzeige = Application.ScreenUpdating
    Application.ScreenUpdating = False
    For lngTMP1 = 1 To 6
        Set wksBlatt(lngTMP1) = wkbWorkBook.Worksheets(varNamen(lngTMP1 - 1))
    Next lngTMP1
    varDaten(1) = wksBlatt(1).Range("A2:E367").Value2
    varDaten(2) = wksBlatt(2).Range("A2:E367").Value2
    varDaten(3) = wksBlatt(3).Range("A2:E367").Value2
    varDaten(4) = wksBlatt(4).Range("B1:NC5").Value2
    varDaten(5) = wksBlatt(5).Range("B1:NC5").Value2
    varDaten(6) = wksBlatt(6).Range("B2:NC6").Value2
    lngMaxFehler = MAX_TAGE * 5 * 4
    ReDim varProtokoll(1 To lngMaxFehler, 1 To 8)
    For lngTMP2 = 1 To MAX_TAGE
        If lngTMP2 <= lngTage Then
            datDatum = DateSerial(lngJahr, 1, lngTMP2)
        End If
        For lngTMP3 = 1 To 5
            For lngTestNr = 2 To 3
                strRefWert = Normalwert(varDaten(1)(lngTMP2, lngTMP3), lngTMP3)
                strTestWert = Normalwert(varDaten(lngTestNr)(lngTMP2, lngTMP3), lngTMP3)
                strRefZelle = wksBlatt(1).Cells(lngTMP2 + 1, lngTMP3).Address(False, False)
                strTestZelle = wksBlatt(lngTestNr).Cells(lngTMP2 + 1, lngTMP3).Address(False, False)
                PruefeEintrag varProtokoll, lngFehlerzahl, _
                    "Lang: Formel / " & IIf(lngTestNr = 2, "VBA", "PQ"), _
                    IIf(lngTMP2 <= lngTage, datDatum, 0), _
                    varFelder(lngTMP3 - 1), _
                    strRefZelle, strRefWert, strTestZelle, strTestWert, _
                    lngTMP2 > lngTage
            Next lngTestNr
            For lngTestNr = 5 To 6
                strRefWert = Normalwert(varDaten(4)(lngTMP3, lngTMP2), lngTMP3)
                strTestWert = Normalwert(varDaten(lngTestNr)(lngTMP3, lngTMP2), lngTMP3)
                strRefZelle = wksBlatt(4).Cells(lngTMP3, lngTMP2 + 1).Address(False, False)
                If lngTestNr = 6 Then
                    strTestZelle = wksBlatt(lngTestNr).Cells(lngTMP3 + 1, lngTMP2 + 1).Address(False, False)
                Else
                    strTestZelle = wksBlatt(lngTestNr).Cells(lngTMP3, lngTMP2 + 1).Address(False, False)
                End If
                PruefeEintrag varProtokoll, lngFehlerzahl, _
                    "Quer: Formel / " & IIf(lngTestNr = 5, "VBA", "PQ"), _
                    IIf(lngTMP2 <= lngTage, datDatum, 0), _
                    varFelder(lngTMP3 - 1), _
                    strRefZelle, strRefWert, strTestZelle, strTestWert, _
                    lngTMP2 > lngTage
            Next lngTestNr
        Next lngTMP3
    Next lngTMP2
    Set wksSheet = PruefblattHolen(wkbWorkBook)
    wksSheet.Cells.Clear
    wksSheet.Range("A1:H1").Value = Array( _
        "Vergleich", "Datum", "Feld", _
        "Formelzelle", "Formelwert", _
        "Vergleichszelle", "Vergleichswert", "Hinweis")
    If lngFehlerzahl > 0 Then
        ReDim Ausgabe(1 To lngFehlerzahl, 1 To 8)
        For lngTMP4 = 1 To lngFehlerzahl
            For lngTMP5 = 1 To 8
                Ausgabe(lngTMP4, lngTMP5) = varProtokoll(lngTMP4, lngTMP5)
            Next lngTMP5
        Next lngTMP4
        wksSheet.Range("A2").Resize(lngFehlerzahl, 8).Value = Ausgabe
    End If
    With wksSheet
        .Range("J1").Value = "Prüfergebnis"
        .Range("J2").Value = "Kalenderjahr"
        .Range("K2").Value = lngJahr
        .Range("J3").Value = "Geprüfte lngTage"
        .Range("K3").Value = lngTage
        .Range("J4").Value = "Vergleiche"
        .Range("K4").Value = MAX_TAGE * 5 * 4
        .Range("J5").Value = "Abweichungen"
        .Range("K5").Value = lngFehlerzahl
        .Range("J6").Value = "Prüfzeitpunkt"
        .Range("K6").Value = Now
        .Range("K6").NumberFormat = "dd.mm.yyyy hh:mm:ss"
        .Range("A1:H1").Font.Bold = True
        .Range("A1:H1").Interior.Color = RGB(35, 65, 100)
        .Range("A1:H1").Font.Color = vbWhite
        .Range("J1:K1").Interior.Color = RGB(35, 65, 100)
        .Range("J1:K1").Font.Color = vbWhite
        .Columns("B").NumberFormat = "dd.mm.yyyy"
        .Columns("A:K").AutoFit
        If lngFehlerzahl = 0 Then
            .Range("K5").Interior.Color = RGB(198, 239, 206)
        Else
            .Range("K5").Interior.Color = RGB(255, 199, 206)
        End If
    End With
    blnErfolgreich = True
Result:
    Application.ScreenUpdating = blnAltAnzeige
    If blnErfolgreich Then
        wksSheet.Activate
        wksSheet.Range("A1").Select
        If lngFehlerzahl = 0 Then
            MsgBox "Alle sechs Kalender stimmen überein!" & vbCrLf & "Keine Abweichungen gefunden.", vbInformation
        Else
            MsgBox lngFehlerzahl & " Abweichungen gefunden." & vbCrLf & "Siehe Blatt 'Pruefprotokoll'.", vbExclamation
        End If
    End If
    Exit Sub
Fin:
    MsgBox "Prüfung abgebrochen: " & Err.Description, vbCritical
    Resume Result
End Sub
Private Function Normalwert(ByVal varWert As Variant, ByVal lngFeldNr As Long) As String
    Dim strWert As String
    Dim datDatum As Date
    If IsError(varWert) Then
        Normalwert = "#EXCEL-FEHLER"
        Exit Function
    End If
    If IsEmpty(varWert) Or IsNull(varWert) Then
        Normalwert = ""
        Exit Function
    End If
    strWert = Trim$(CStr(varWert))
    If Len(strWert) = 0 Then
        Normalwert = ""
        Exit Function
    End If
    If lngFeldNr = 1 Then
        If IsNumeric(varWert) Then
            If CDbl(varWert) = 0 Then
                Normalwert = ""
            Else
                Normalwert = Format$(CDate(varWert), "yyyymmdd")
            End If
        ElseIf IsDate(strWert) Then
            datDatum = CDate(strWert)
            Normalwert = Format$(datDatum, "yyyymmdd")
        Else
            Normalwert = "#DATUM:" & strWert
        End If
    Else
        Normalwert = strWert
    End If
End Function
Private Sub PruefeEintrag( _
    ByRef varProtokoll As Variant, _
    ByRef lngFehlerzahl As Long, _
    ByVal strVergleich As String, _
    ByVal varDatum As Variant, _
    ByVal strFeld As String, _
    ByVal strRefZelle As String, _
    ByVal strRefWert As String, _
    ByVal strTestZelle As String, _
    ByVal strTestWert As String, _
    ByVal blnAusserhalb As Boolean)
    If strRefWert = strTestWert Then
        If Left$(strRefWert, 1) <> "#" Then Exit Sub
    End If
    lngFehlerzahl = lngFehlerzahl + 1
    varProtokoll(lngFehlerzahl, 1) = strVergleich
    If Not blnAusserhalb Then
        varProtokoll(lngFehlerzahl, 2) = varDatum
    End If
    varProtokoll(lngFehlerzahl, 3) = strFeld
    varProtokoll(lngFehlerzahl, 4) = strRefZelle
    varProtokoll(lngFehlerzahl, 5) = strRefWert
    varProtokoll(lngFehlerzahl, 6) = strTestZelle
    varProtokoll(lngFehlerzahl, 7) = strTestWert
    If blnAusserhalb Then
        varProtokoll(lngFehlerzahl, 8) = "Wert außerhalb des Kalenderjahres"
    ElseIf Left$(strRefWert, 1) = "#" Or Left$(strTestWert, 1) = "#" Then
        varProtokoll(lngFehlerzahl, 8) = "Fehlerwert"
    Else
        varProtokoll(lngFehlerzahl, 8) = "Werte unterschiedlich"
    End If
End Sub
Private Function PruefblattHolen(ByVal wkbWorkBook As Workbook) As Worksheet
    On Error Resume Next
    Set PruefblattHolen = wkbWorkBook.Worksheets("Pruefprotokoll")
    On Error GoTo 0
    If PruefblattHolen Is Nothing Then
        Set PruefblattHolen = wkbWorkBook.Worksheets.Add(After:=wkbWorkBook.Worksheets(wkbWorkBook.Worksheets.Count))
        PruefblattHolen.Name = "Pruefprotokoll"
    End If
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0018",
                .Category = DemoCategory.Vba,
                .Title = "Freitext - PNR-Nummern auslesen...",
                .Tags = {"text", "vba", "let", "sequenz", "regex", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus Freitext sollen unterschiedlich viele PNR-Nummern in dynamische Spalten PNR1, PNR2, … ausgegeben werden.
Gelöst mit Formeln, Regex, VBA und Power Query.

Demo_Regex_Formel_PQ_VBA.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modRegexArray
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub VBA_Variante1()
    PNR_Auswerten 1
End Sub
Public Sub VBA_Variante2()
    PNR_Auswerten 2
End Sub
Public Sub VBA_Variante3()
    PNR_Auswerten 3
End Sub
Private Sub PNR_Auswerten(ByVal Variante As Long)
    Dim lngLetzteSpalte As Long
    Dim lobjListO As ListObject
    Dim varResult() As Variant
    Dim varListen() As Variant
    Dim lngStartSpalte As Long
    Dim lngLetzteZeile As Long
    Dim lngMaxSpalten As Long
    Dim wksSheet As Worksheet
    Dim objTreffer As Object
    Dim objTeile As Variant
    Dim varDaten As Variant
    Dim varWerte As Variant
    Dim objRegEx As Object
    Dim lngAnzahl As Long
    Dim strTXT As String
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim lngTMP3 As Long
    Set lobjListO = ThisWorkbook.Worksheets("Power_Query").ListObjects("tblDaten")
    Set wksSheet = ThisWorkbook.Worksheets("VBA")
    If lobjListO.DataBodyRange Is Nothing Then Exit Sub
    varDaten = lobjListO.ListColumns("Daten").DataBodyRange.Value2
    lngTMP3 = lobjListO.ListRows.Count
    ReDim varListen(1 To lngTMP3)
    Set objRegEx = CreateObject("VBScript.RegExp")
    objRegEx.Global = True
    objRegEx.IgnoreCase = True
    objRegEx.Pattern = "PNRNummer_[0-9]+"
    For lngTMP1 = 1 To lngTMP3
        strTXT = CStr(varDaten(lngTMP1, 1))
        Select Case Variante
            Case 1
                Set objTreffer = objRegEx.Execute(strTXT)
                If objTreffer.Count > 0 Then
                    ReDim varWerte(0 To objTreffer.Count - 1)
                    For lngTMP2 = 0 To objTreffer.Count - 1
                        varWerte(lngTMP2) = objTreffer(lngTMP2).Value
                    Next lngTMP2
                Else
                    varWerte = Array()
                End If
            Case 2
                objTeile = Split(strTXT, ",")
                If UBound(objTeile) > 0 Then
                    ReDim varWerte(0 To UBound(objTeile) - 1)

                    For lngTMP2 = 0 To UBound(objTeile) - 1
                        varWerte(lngTMP2) = Trim$(objTeile(lngTMP2))
                    Next lngTMP2
                Else
                    varWerte = Array()
                End If
            Case 3
                objTeile = Split(strTXT, ",")
                objRegEx.Pattern = "^PNRNummer_[0-9]+$"
                lngAnzahl = 0
                For lngTMP2 = LBound(objTeile) To UBound(objTeile)
                    If Not objRegEx.Test(Trim$(objTeile(lngTMP2))) Then Exit For
                    lngAnzahl = lngAnzahl + 1
                Next lngTMP2
                If lngAnzahl > 0 Then
                    ReDim varWerte(0 To lngAnzahl - 1)
                    For lngTMP2 = 0 To lngAnzahl - 1
                        varWerte(lngTMP2) = Trim$(objTeile(lngTMP2))
                    Next lngTMP2
                Else
                    varWerte = Array()
                End If
                objRegEx.Pattern = "PNRNummer_[0-9]+"
        End Select
        varListen(lngTMP1) = varWerte
        lngAnzahl = ArrayAnzahl(varWerte)
        If lngAnzahl > lngMaxSpalten Then lngMaxSpalten = lngAnzahl
    Next lngTMP1
    If lngMaxSpalten = 0 Then
        MsgBox "Keine passenden Werte gefunden.", vbInformation
        Exit Sub
    End If
    ReDim varResult(1 To lngTMP3 + 1, 1 To lngMaxSpalten)
    For lngTMP2 = 1 To lngMaxSpalten
        varResult(1, lngTMP2) = "PNR" & lngTMP2
    Next lngTMP2
    For lngTMP1 = 1 To lngTMP3
        varWerte = varListen(lngTMP1)
        For lngTMP2 = 0 To ArrayAnzahl(varWerte) - 1
            varResult(lngTMP1 + 1, lngTMP2 + 1) = varWerte(lngTMP2)
        Next lngTMP2
    Next lngTMP1
    Select Case Variante
        Case 1: lngStartSpalte = 3
        Case 2: lngStartSpalte = 10
        Case 3: lngStartSpalte = 17
    End Select
    lngLetzteZeile = wksSheet.Cells(wksSheet.Rows.Count, lngStartSpalte).End(xlUp).Row
    lngLetzteSpalte = lngStartSpalte + 6
    wksSheet.Range(wksSheet.Cells(1, lngStartSpalte), wksSheet.Cells(Application.Max(1, lngLetzteZeile), lngLetzteSpalte)).ClearContents
    wksSheet.Cells(1, lngStartSpalte).Resize(lngTMP3 + 1, lngMaxSpalten).Value = varResult
    wksSheet.Cells(1, lngStartSpalte).Resize(1, lngMaxSpalten).Font.Bold = True
    wksSheet.Range(wksSheet.Cells(1, lngStartSpalte), wksSheet.Cells(1, lngStartSpalte + lngMaxSpalten - 1)).EntireColumn.AutoFit
End Sub
Private Function ArrayAnzahl(ByVal varArr As Variant) As Long
    On Error Resume Next
    ArrayAnzahl = UBound(varArr) - LBound(varArr) + 1
    On Error GoTo 0
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0019",
                .Category = DemoCategory.Vba,
                .Title = "Access - Datum - ADO - DAO...",
                .Tags = {"access", "vba", "datum", "ado", "dao", "datenbank"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Die Demo vergleicht die Speicherung und Abfrage von Datumsangaben in Access über ADO und DAO.
Identische SQL-Texte können je nach Datenformat, regionalen Einstellungen oder Zugriffsweg verschiedene Ergebnisse liefern.

Demo_VBA_Access_Datum.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modDatenbank
' Excel -VSTO - Toolbox
' VBA - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub DatenbankErstellen()
    Dim strFehlerText As String
    Dim lngFehlerNr As Long
    Dim strDbPfad As String
    Dim objCat As Object
    Dim objCn As Object
    On Error GoTo Fin
    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "Bitte Arbeitsmappe zuerst speichern.", vbExclamation
        Exit Sub
    End If
    strDbPfad = ThisWorkbook.Path & "\DemoDatum.accdb"
    If Len(Dir$(strDbPfad)) > 0 Then
        If MsgBox("Datenbank existiert bereits." & vbCrLf & "Soll sie neu erstellt werden?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
        Kill strDbPfad
    End If
    Set objCat = CreateObject("ADOX.Catalog")
    objCat.Create "Provider=Microsoft.ACE.OLEDB.12.0;" & "Data Source=" & strDbPfad & ";"
    Set objCat = Nothing
    Set objCn = CreateObject("ADODB.Connection")
    objCn.Open "Provider=Microsoft.ACE.OLEDB.12.0;" & "Data Source=" & strDbPfad & ";"
    TabelleErstellen objCn
    objCn.Close
    Set objCn = Nothing
    MsgBox "Datenbank und Tabelle wurden erstellt.", vbInformation
    Exit Sub
Fin:
    lngFehlerNr = Err.Number
    strFehlerText = Err.Description
    On Error Resume Next
    If Not objCn Is Nothing Then
        If objCn.State = 1 Then objCn.Close
    End If
    Set objCn = Nothing
    Set objCat = Nothing
    MsgBox "Fehler beim Erstellen der Datenbank!" & _
           vbCrLf & vbCrLf & _
           "Fehler " & lngFehlerNr & vbCrLf & _
           strFehlerText, vbCritical
End Sub
Public Sub TabelleErstellen(ByVal objCn As Object)
    Dim strSQL As String
    strSQL = "CREATE TABLE TestDatum (" & _
          "ID COUNTER CONSTRAINT PK_TestDatum PRIMARY KEY, " & _
          "DatumKurz DATETIME, " & _
          "DatumZeit DATETIME, " & _
          "DatumTextDE TEXT(30), " & _
          "DatumTextUS TEXT(30), " & _
          "DatumTextISO TEXT(30), " & _
          "DatumZahl DOUBLE, " & _
          "DatumNurZahl LONG, " & _
          "Bemerkung TEXT(255))"
    objCn.Execute strSQL
End Sub

' modLesen
' Excel -VSTO - Toolbox
' VBA - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub DatenAuslesen()
    Dim wksSheet As Worksheet
    Dim strAuswahl As String
    Dim lisTBL As ListObject
    Dim wksSQL As Worksheet
    Dim strDbPfad As String
    Dim rngTreffer As Range
    Dim lngAnzahl As Long
    Dim strSQL As String
    Dim lngTMP1 As Long
    Dim objCn As Object
    Dim objRs As Object
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Steuerung")
    Set wksSQL = ThisWorkbook.Worksheets("SQL_Befehle")
    Set lisTBL = wksSQL.ListObjects("tblSQL")
    With wksSheet
        strAuswahl = Trim$(.Range("B2").Value)
        If Len(strAuswahl) = 0 Then
            MsgBox "Bitte eine SQL-Abfrage auswählen.", vbExclamation
            Exit Sub
        End If
        Set rngTreffer = lisTBL.ListColumns("Bezeichnung").DataBodyRange.Find(What:=strAuswahl, LookIn:=xlValues, LookAt:=xlWhole)
        If rngTreffer Is Nothing Then
            MsgBox "SQL-Abfrage nicht gefunden.", vbExclamation
            Exit Sub
        End If
        strSQL = CStr(wksSQL.Cells(rngTreffer.Row, lisTBL.ListColumns("SQL_Vorlage").Range.Column).Value)
        strSQL = SQLMitParametern(strSQL, wksSheet)
        If UCase$(Left$(Trim$(strSQL), 7)) <> "SELECT " Then
            MsgBox "Bitte eine SELECT-Abfrage auswählen!" & vbCrLf & _
                   "Die gewählte SQL-Anweisung ist nicht zum Auslesen geeignet.", _
                   vbExclamation, "Falscher SQL-Befehl"
            Exit Sub
        End If
        strDbPfad = ThisWorkbook.Path & "\DemoDatum.accdb"
        If Len(Dir$(strDbPfad)) = 0 Then
            MsgBox "Access-Datenbank nicht gefunden.", vbExclamation
            Exit Sub
        End If
        .Range("C12:K" & .Cells(.Rows.Count, 3).End(xlUp).Row).ClearContents
        .Range("B8").ClearContents
        .Range("B10").ClearContents
        .Range("B8").Value = strSQL
        Set objCn = CreateObject("ADODB.Connection")
        objCn.Open "Provider=Microsoft.ACE.OLEDB.12.0;" & "Data Source=" & strDbPfad & ";"
        Set objRs = CreateObject("ADODB.Recordset")
        objRs.Open strSQL, objCn, 3, 1  ' adOpenStatic, adLockReadOnly
        For lngTMP1 = 0 To objRs.Fields.Count - 1
            .Cells(12, lngTMP1 + 3).Value = objRs.Fields(lngTMP1).Name
        Next lngTMP1
        lngAnzahl = objRs.RecordCount
        If Not objRs.EOF Then
            .Range("C13").CopyFromRecordset objRs
            lngAnzahl = .Cells(.Rows.Count, 3).End(xlUp).Row - 12
        End If
        .Range("B10").Value = lngAnzahl
        With .Range(.Cells(12, 3), .Cells(12, objRs.Fields.Count + 2))
            .Font.Bold = True
            .Interior.Color = RGB(31, 78, 121)
            .Font.Color = vbWhite
        End With
        .Range("D13:D" & .Cells(.Rows.Count, 4).End(xlUp).Row).NumberFormat = "dd.mm.yyyy"
        .Range("E13:E" & .Cells(.Rows.Count, 5).End(xlUp).Row).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        .Range("I13:I" & .Cells(.Rows.Count, 9).End(xlUp).Row).NumberFormat = "0.0000000000"
        .Columns("C:K").AutoFit
    End With
    objRs.Close
    objCn.Close
    Set objRs = Nothing
    Set objCn = Nothing
    MsgBox lngAnzahl & " Datensätze ausgelesen.", vbInformation
    Exit Sub
Fin:
    MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbCritical
    On Error Resume Next
    If Not objRs Is Nothing Then
        If objRs.State = 1 Then objRs.Close
    End If
    If Not objCn Is Nothing Then
        If objCn.State = 1 Then objCn.Close
    End If
End Sub
Public Sub DatenAuslesenDAO()
    Dim wksSheet As Worksheet
    Dim strDbPfad As String
    Dim lngAnzahl As Long
    Dim strSQL As String
    Dim lngTMP1 As Long
    Dim objDB As Object
    Dim objRs As Object
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Steuerung")
    strSQL = CStr(wksSheet.Range("B5").Value)
    strSQL = SQLMitParametern(strSQL, wksSheet)
    If UCase$(Left$(Trim$(strSQL), 7)) <> "SELECT " Then
        MsgBox "Bitte eine SELECT-Abfrage auswählen!" & vbCrLf & _
               "Die gewählte SQL-Anweisung ist nicht zum Auslesen geeignet.", _
               vbExclamation, "Falscher SQL-Befehl"
        Exit Sub
    End If
    strDbPfad = ThisWorkbook.Path & "\DemoDatum.accdb"
    If Len(Dir$(strDbPfad)) = 0 Then
        MsgBox "Access-Datenbank nicht gefunden.", vbExclamation
        Exit Sub
    End If
    With wksSheet
        .Range("C12:K" & .Cells(.Rows.Count, 3).End(xlUp).Row).ClearContents
        .Range("B8").ClearContents
        .Range("B10").ClearContents
        .Range("B8").Value = strSQL
        Set objDB = CreateObject("DAO.DBEngine.120").OpenDatabase(strDbPfad)
        Set objRs = objDB.OpenRecordset(strSQL, 4)  ' dbOpenSnapshot
        If Not (objRs.BOF And objRs.EOF) Then
            objRs.MoveLast
            lngAnzahl = objRs.RecordCount
            objRs.MoveFirst
        End If
        For lngTMP1 = 0 To objRs.Fields.Count - 1
            .Cells(12, lngTMP1 + 3).Value = objRs.Fields(lngTMP1).Name
        Next lngTMP1
        If lngAnzahl > 0 Then
            .Range("C13").CopyFromRecordset objRs
        End If
        .Range("B10").Value = lngAnzahl
        With .Range(.Cells(12, 3), .Cells(12, objRs.Fields.Count + 2))
            .Font.Bold = True
            .Interior.Color = RGB(31, 78, 121)
            .Font.Color = vbWhite
        End With
        .Range("D13:D" & .Cells(.Rows.Count, 4).End(xlUp).Row).NumberFormat = "dd.mm.yyyy"
        .Range("E13:E" & .Cells(.Rows.Count, 5).End(xlUp).Row).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        .Range("I13:I" & .Cells(.Rows.Count, 9).End(xlUp).Row).NumberFormat = "0.0000000000"
        .Columns("C:K").AutoFit
    End With
    objRs.Close
    objDB.Close
    Set objRs = Nothing
    Set objDB = Nothing
    MsgBox lngAnzahl & " Datensätze ausgelesen.", vbInformation
    Exit Sub
Fin:
    MsgBox "DAO-Fehler " & Err.Number & vbCrLf & Err.Description, vbCritical
    On Error Resume Next
    If Not objRs Is Nothing Then objRs.Close
    If Not objDB Is Nothing Then objDB.Close
End Sub
Public Function SQLMitParametern(ByVal strVorlage As String, ByVal wksSheet As Worksheet) As String
    Dim datDatum1 As Date
    Dim datDatum2 As Date
    Dim strTXT As String
    Dim strSQL As String
    strSQL = strVorlage
    If InStr(strSQL, "{Datum1}") > 0 Then
        If Not IsDate(wksSheet.Range("B3").Value) Then
            Err.Raise vbObjectError + 1001, , "B3 enthält kein gültiges Datum."
        End If
        datDatum1 = CDate(wksSheet.Range("B3").Value)
        strSQL = Replace(strSQL, "{Datum1}", "#" & Format$(datDatum1, "yyyy-mm-dd") & "#")
    End If
    If InStr(strSQL, "{Datum2}") > 0 Then
        If Not IsDate(wksSheet.Range("B4").Value) Then
            Err.Raise vbObjectError + 1002, , "B4 enthält kein gültiges Datum."
        End If
        datDatum2 = CDate(wksSheet.Range("B4").Value)
        strSQL = Replace(strSQL, "{Datum2}", "#" & Format$(datDatum2, "yyyy-mm-dd") & "#")
    End If
    If InStr(strSQL, "{Text1}") > 0 Then
        If Not IsDate(wksSheet.Range("B3").Value) Then
            Err.Raise vbObjectError + 1003, , "B3 enthält kein gültiges Datum."
        End If
        strTXT = Format$(CDate(wksSheet.Range("B3").Value), "dd.mm.yyyy")
        strTXT = Replace(strTXT, "'", "''")
        strSQL = Replace(strSQL, "{Text1}", "'" & strTXT & "'")
    End If
    If InStr(strSQL, "{") > 0 Or InStr(strSQL, "}") > 0 Then
        Err.Raise vbObjectError + 1004, , "Unbekannter oder nicht ersetzter Platzhalter."
    End If
    SQLMitParametern = strSQL
End Function

' modLoeschen
' Excel -VSTO - Toolbox
' VBA - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub DatenLoeschen()
    Dim strSQLVorschau As String
    Dim strSQLPruefung As String
    Dim objRSVorschau As Object
    Dim wksSheet As Worksheet
    Dim lngBetroffen As Long
    Dim lngGeloescht As Long
    Dim blnAktiv As Boolean
    Dim strDbPfad As String
    Dim strSQL As String
    Dim objRs As Object
    Dim objCn As Object
    Dim lngTMP1 As Long
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Steuerung")
    strSQL = SQLMitParametern(CStr(wksSheet.Range("B5").Value), wksSheet)
    If UCase$(Left$(Trim$(strSQL), 22)) <> "DELETE FROM TESTDATUM " Then
        MsgBox "Keine zulässige DELETE-Abfrage.", vbExclamation
        Exit Sub
    End If
    If InStr(1, strSQL, " WHERE ", vbTextCompare) = 0 Then
        MsgBox "DELETE ohne WHERE ist nicht erlaubt.", vbCritical
        Exit Sub
    End If
    strDbPfad = ThisWorkbook.Path & "\DemoDatum.accdb"
    If Len(Dir$(strDbPfad)) = 0 Then
        MsgBox "Datenbank nicht gefunden.", vbExclamation
        Exit Sub
    End If
    Set objCn = CreateObject("ADODB.Connection")
    objCn.Open "Provider=Microsoft.ACE.OLEDB.12.0;" & "Data Source=" & strDbPfad & ";"
    strSQLPruefung = "SELECT COUNT(*) " & Mid$(strSQL, 7)
    Set objRs = objCn.Execute(strSQLPruefung)
    lngBetroffen = CLng(objRs.Fields(0).Value)
    strSQLVorschau = "SELECT * " & Mid$(strSQL, 7)
    With wksSheet
        .Range("C12:K" & .Cells(.Rows.Count, 3).End(xlUp).Row).ClearContents
        Set objRSVorschau = objCn.Execute(strSQLVorschau)
        For lngTMP1 = 0 To objRSVorschau.Fields.Count - 1
            .Cells(12, lngTMP1 + 3).Value = objRSVorschau.Fields(lngTMP1).Name
        Next lngTMP1
        If Not objRSVorschau.EOF Then
            .Range("C13").CopyFromRecordset objRSVorschau
        End If
        objRSVorschau.Close
        Set objRSVorschau = Nothing
        objRs.Close
        Set objRs = Nothing
        .Range("B8").Value = strSQL
        .Range("B10").Value = lngBetroffen
        If lngBetroffen = 0 Then
            MsgBox "Keine passenden Datensätze gefunden.", vbInformation
            GoTo Ende
        End If
        If MsgBox(lngBetroffen & " Datensätze werden gelöscht!" & _
                  vbCrLf & vbCrLf & _
                  "Löschen wirklich ausführen?", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then
            GoTo Ende
        End If
        objCn.BeginTrans
        blnAktiv = True
        objCn.Execute strSQL, lngGeloescht, 128  ' adExecuteNoRecords
        ' Nur zum Testen!
        'Err.Raise vbObjectError + 1000, , "ADO-Rollback-Test"
        objCn.CommitTrans
        blnAktiv = False
        .Range("B10").Value = lngGeloescht
        MsgBox lngGeloescht & " Datensätze gelöscht.", vbInformation
    End With
Ende:
    If Not objCn Is Nothing Then objCn.Close
    Set objCn = Nothing
    Exit Sub
Fin:
    Dim strFehlerText As String
    Dim lngFehlerNr As Long
    lngFehlerNr = Err.Number
    strFehlerText = Err.Description
    On Error Resume Next
    If blnAktiv Then
        objCn.RollbackTrans
        blnAktiv = False
    End If
    If Not objRSVorschau Is Nothing Then
        If objRSVorschau.State = 1 Then objRSVorschau.Close
    End If
    If Not objRs Is Nothing Then objRs.Close
    If Not objCn Is Nothing Then objCn.Close
    MsgBox "ADO-Fehler " & lngFehlerNr & vbCrLf & strFehlerText & vbCrLf & vbCrLf & "Eine laufende Transaktion wurde zurückgesetzt.", vbCritical
End Sub
Public Sub DatenLoeschenDAO()
    Dim strSQLVorschau As String
    Dim wksSheet As Worksheet
    Dim lngBetroffen As Long
    Dim lngGeloescht As Long
    Dim strDbPfad As String
    Dim lngPosition As Long
    Dim blnAktiv As Boolean
    Dim objWRK As Object
    Dim strSQL As String
    Dim objDB As Object
    Dim objRs As Object
    Dim lngTMP1 As Long
    On Error GoTo Fin
    Set wksSheet = ThisWorkbook.Worksheets("Steuerung")
    strSQL = SQLMitParametern(CStr(wksSheet.Range("B5").Value), wksSheet)
    If UCase$(Left$(Trim$(strSQL), 22)) <> "DELETE FROM TESTDATUM " Then
        MsgBox "Keine zulässige DELETE-Abfrage.", vbExclamation
        Exit Sub
    End If
    lngPosition = InStr(1, strSQL, " WHERE ", vbTextCompare)
    If lngPosition = 0 Then
        MsgBox "DELETE ohne WHERE ist nicht erlaubt.", vbCritical
        Exit Sub
    End If
    strDbPfad = ThisWorkbook.Path & "\DemoDatum.accdb"
    If Len(Dir$(strDbPfad)) = 0 Then
        MsgBox "Datenbank nicht gefunden.", vbExclamation
        Exit Sub
    End If
    Set objWRK = CreateObject("DAO.DBEngine.120").Workspaces(0)
    Set objDB = objWRK.OpenDatabase(strDbPfad)
    strSQLVorschau = "SELECT * FROM TestDatum" & Mid$(strSQL, lngPosition)
    With wksSheet
        .Range("C12:K" & .Cells(.Rows.Count, 3).End(xlUp).Row).ClearContents
        Set objRs = objDB.OpenRecordset(strSQLVorschau, 4) ' dbOpenSnapshot
        If Not (objRs.BOF And objRs.EOF) Then
            objRs.MoveLast
            lngBetroffen = objRs.RecordCount
            objRs.MoveFirst
        End If
        For lngTMP1 = 0 To objRs.Fields.Count - 1
            .Cells(12, lngTMP1 + 3).Value = objRs.Fields(lngTMP1).Name
        Next lngTMP1
        If lngBetroffen > 0 Then
            .Range("C13").CopyFromRecordset objRs
        End If
        objRs.Close
        Set objRs = Nothing
        .Range("B8").Value = strSQL
        .Range("B10").Value = lngBetroffen
        If lngBetroffen = 0 Then
            MsgBox "Keine passenden Datensätze gefunden.", _
                   vbInformation
            GoTo Ende
        End If
        If MsgBox(lngBetroffen & " Datensätze werden gelöscht!" & _
                  vbCrLf & vbCrLf & _
                  "Löschen wirklich ausführen?", _
                  vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then
            GoTo Ende
        End If
        objWRK.BeginTrans
        blnAktiv = True
        objDB.Execute strSQL, 128  ' dbFailOnError
        lngGeloescht = objDB.RecordsAffected
        ' Nur zum Testen!
        'Err.Raise vbObjectError + 1001, , "DAO-Rollback-Test"
        objWRK.CommitTrans
        blnAktiv = False
        .Range("B10").Value = lngGeloescht
        MsgBox lngGeloescht & " Datensätze gelöscht.", vbInformation
    End With
Ende:
    On Error Resume Next
    If Not objRs Is Nothing Then objRs.Close
    If Not objDB Is Nothing Then objDB.Close
    Set objRs = Nothing
    Set objDB = Nothing
    Exit Sub
Fin:
    Dim strFehlerText As String
    Dim lngFehlerNr As Long
    lngFehlerNr = Err.Number
    strFehlerText = Err.Description
    On Error Resume Next
    If blnAktiv Then
        objWRK.Rollback
        blnAktiv = False
    End If
    MsgBox "DAO-Fehler " & lngFehlerNr & vbCrLf & _
           strFehlerText & vbCrLf & vbCrLf & _
           "Eine laufende Transaktion wurde zurückgesetzt.", _
           vbCritical
    Resume Ende
End Sub

' modSchreiben
' Excel -VSTO - Toolbox
' VBA - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub TestdatenSchreiben()
    Const lngAdVarWChar As Long = 202
    Const lngAdParamInput As Long = 1
    Const lngAdInteger As Long = 3
    Const lngAdCmdText As Long = 1
    Const lngAdDouble As Long = 5
    Const lngAdDate As Long = 7
    Dim blnTransAktiv As Boolean
    Dim strFehlerText As String
    Dim strDbPfad As String
    Dim varDaten As Variant
    Dim lngFehlerNr As Long
    Dim objCMD As Object
    Dim datDatum As Date
    Dim lngTMP1 As Long
    Dim objCn As Object
    On Error GoTo Fin
    strDbPfad = ThisWorkbook.Path & "\DemoDatum.accdb"
    If Len(Dir$(strDbPfad)) = 0 Then
        MsgBox "Datenbank nicht gefunden.", vbExclamation
        Exit Sub
    End If
    varDaten = Array( _
        Array(2026, 11, 12, 0, 0, 0), _
        Array(2026, 11, 12, 14, 35, 20), _
        Array(2026, 11, 12, 23, 59, 59), _
        Array(2026, 11, 13, 0, 0, 0), _
        Array(2026, 12, 31, 23, 59, 59), _
        Array(2027, 1, 1, 0, 0, 0), _
        Array(2024, 2, 29, 12, 30, 0), _
        Array(2025, 2, 28, 12, 30, 0), _
        Array(2026, 3, 4, 8, 15, 0), _
        Array(2026, 4, 3, 8, 15, 0), _
        Array(1899, 12, 30, 0, 0, 0), _
        Array(1900, 1, 1, 12, 0, 0))
    Set objCn = CreateObject("ADODB.Connection")
    objCn.Open "Provider=Microsoft.ACE.OLEDB.12.0;" & "Data Source=" & strDbPfad & ";"
    objCn.Execute "DROP TABLE TestDatum"
    TabelleErstellen objCn
    Set objCMD = CreateObject("ADODB.Command")
    Set objCMD.ActiveConnection = objCn
    With objCMD
        .CommandType = lngAdCmdText
        .Prepared = True
        .CommandText = _
            "INSERT INTO TestDatum " & _
            "(DatumKurz, DatumZeit, DatumTextDE, " & _
            "DatumTextUS, DatumTextISO, DatumZahl, " & _
            "DatumNurZahl, Bemerkung) " & _
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"
        .Parameters.Append .CreateParameter("p1", lngAdDate, lngAdParamInput)
        .Parameters.Append .CreateParameter("p2", lngAdDate, lngAdParamInput)
        .Parameters.Append .CreateParameter("p3", lngAdVarWChar, lngAdParamInput, 30)
        .Parameters.Append .CreateParameter("p4", lngAdVarWChar, lngAdParamInput, 30)
        .Parameters.Append .CreateParameter("p5", lngAdVarWChar, lngAdParamInput, 30)
        .Parameters.Append .CreateParameter("p6", lngAdDouble, lngAdParamInput)
        .Parameters.Append .CreateParameter("p7", lngAdInteger, lngAdParamInput)
        .Parameters.Append .CreateParameter("p8", lngAdVarWChar, lngAdParamInput, 255)
        objCn.BeginTrans
        blnTransAktiv = True
        For lngTMP1 = LBound(varDaten) To UBound(varDaten)
            datDatum = DateSerial(varDaten(lngTMP1)(0), varDaten(lngTMP1)(1), varDaten(lngTMP1)(2)) + TimeSerial(varDaten(lngTMP1)(3), varDaten(lngTMP1)(4), varDaten(lngTMP1)(5))
            .Parameters(0).Value = CDate(Int(CDbl(datDatum)))
            .Parameters(1).Value = datDatum
            .Parameters(2).Value = Format$(datDatum, "dd.mm.yyyy")
            .Parameters(3).Value = Format$(datDatum, "mm/dd/yyyy")
            .Parameters(4).Value = Format$(datDatum, "yyyy-mm-dd")
            .Parameters(5).Value = CDbl(datDatum) '.Parameters(5).Value = Val(Replace$(CStr(CDbl(datDatum)), ",", "."))
            .Parameters(6).Value = CLng(Format$(datDatum, "yyyymmdd"))
            .Parameters(7).Value = "Testdatensatz " & (lngTMP1 + 1)
            .Execute
            ' Nur zum testen
            'If lngTMP1 = 5 Then
            '    Err.Raise vbObjectError + 2000, , "Testfehler beim Schreiben"
            'End If
        Next lngTMP1
        objCn.CommitTrans
        blnTransAktiv = False
    End With
    MsgBox UBound(varDaten) + 1 & " Testdatensätze geschrieben.", vbInformation
    Exit Sub
Fin:
    lngFehlerNr = Err.Number
    strFehlerText = Err.Description
    On Error Resume Next
    If blnTransAktiv Then
        objCn.RollbackTrans
    End If
    If Not objCn Is Nothing Then
        If objCn.State = 1 Then objCn.Close
    End If
    Set objCMD = Nothing
    Set objCn = Nothing
    MsgBox "Fehler " & lngFehlerNr & vbCrLf & _
           strFehlerText & vbCrLf & vbCrLf & _
           "Das Schreiben der Testdaten wurde abgebrochen.", _
           vbCritical
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0020",
                .Category = DemoCategory.Vba,
                .Title = "Zerlegung, Normalisierung und Plausibilität - Kennzeichen...",
                .Tags = {"kennzeichen", "vba", "zerlegen", "text", "replace", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Vier Wege zur Zerlegung, Normalisierung und Plausibilitätsprüfung deutscher Kfz-Kennzeichen.
Gelöst mit Formeln, Regex, VBA und Power Query.

RegEx_PQ_Formel_VBA_Kennzeichen_Demo.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' Modul modKennzeichen
' Excel -VSTO - Toolbox
' Power Query, RegEx,VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub KennzeichenPruefen()
    Dim varAusgabe() As Variant
    Dim objListO As ListObject
    Dim varErgebnis As Variant
    Dim wksSheet As Worksheet
    Dim varDaten As Variant
    Dim varKopf As Variant
    Dim lngCount As Long
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    On Error GoTo Fin
    Set objListO = ThisWorkbook.Worksheets("Vorgaben").ListObjects("tblKennzeichen")
    Set wksSheet = ThisWorkbook.Worksheets("VBA")
    If objListO.DataBodyRange Is Nothing Then
        MsgBox "Die Tabelle enthält keine Daten.", vbInformation
        Exit Sub
    End If
    varDaten = objListO.ListColumns("Kennzeichen").DataBodyRange.Value2
    lngCount = objListO.ListRows.Count
    ReDim varAusgabe(1 To lngCount + 1, 1 To 10)
    varKopf = Array("Eingabe", "Bezirk", "Buchstaben", _
                 "Nummer", "Zusatz", "Von", "Bis", _
                 "Normalisiert", "Status", "Diagnose")
    For lngTMP2 = 1 To 10
        varAusgabe(1, lngTMP2) = varKopf(lngTMP2 - 1)
    Next lngTMP2
    For lngTMP1 = 1 To lngCount
        If lngCount = 1 Then
            varErgebnis = ZerlegeKennzeichen(CStr(varDaten))
        Else
            varErgebnis = ZerlegeKennzeichen(CStr(varDaten(lngTMP1, 1)))
        End If
        For lngTMP2 = 1 To 10
            varAusgabe(lngTMP1 + 1, lngTMP2) = varErgebnis(lngTMP2 - 1)
        Next lngTMP2
    Next lngTMP1
    With wksSheet
        .Range("A:J").ClearContents
        .Columns("D").NumberFormat = "@"
        .Columns("F:G").NumberFormat = "@"
        .Range("A1").Resize(lngCount + 1, 10).Value2 = varAusgabe
        .Columns("A:J").AutoFit
    End With
    MsgBox lngCount & " Kennzeichen verarbeitet.", vbInformation
    Exit Sub
Fin:
    MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbExclamation
End Sub
Private Function ZerlegeKennzeichen(ByVal eingabe As String) As Variant
    Dim strBuchstabenTeil As String
    Dim blnMehrdeutig As Boolean
    Dim strOhneZusatz As String
    Dim strGruppen() As String
    Dim strDiagnose As String
    Dim blnSaison As Boolean
    Dim strTeile() As String
    Dim strKompakt As String
    Dim lngGefunden As Long
    Dim strStatus As String
    Dim strFehler As String
    Dim strBasis As String
    Dim strValue As String
    Dim lngMonate As Long
    Dim lngLaenge As Long
    Dim strNorm As String
    Dim lngZiffer As Long
    Dim lngAnzahl As Long
    Dim strBez As String
    Dim strBst As String
    Dim strZus As String
    Dim strVon As String
    Dim strBis As String
    Dim lngSlash As Long
    Dim strRoh As String
    Dim lngTMP1 As Long
    Dim strNr As String
    Dim lngVN As Long
    Dim lngBN As Long
    strRoh = UCase$(Trim$(Replace(eingabe, ChrW$(160), " ")))
    strRoh = LeerzeichenNormalisieren(strRoh)
    lngSlash = Len(strRoh) - Len(Replace(strRoh, "/", ""))
    Select Case lngSlash
        Case 1
            strTeile = Split(strRoh, "/")
            strVon = Right$(Trim$(strTeile(0)), 2)
            strBis = Trim$(strTeile(1))
            blnSaison = Len(strVon) = 2 And Len(strBis) = 2
            If blnSaison Then
                blnSaison = NurZiffern(strVon) And NurZiffern(strBis)
            End If
            If blnSaison Then
                lngVN = CLng(strVon)
                lngBN = CLng(strBis)
                blnSaison = lngVN >= 1 And lngVN <= 12 And lngBN >= 1 And lngBN <= 12
            End If
            If Not blnSaison Then
                ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
                Exit Function
            End If
            strBasis = Trim$(Left$(Trim$(strTeile(0)), Len(Trim$(strTeile(0))) - 2))
        Case 0
            strBasis = strRoh
        Case Else
            ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
            Exit Function
    End Select
    If Len(strBasis) = 0 Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    strValue = Right$(strBasis, 1)
    If strValue = "E" Or strValue = "H" Then
        strZus = strValue
        strOhneZusatz = Trim$(Left$(strBasis, Len(strBasis) - 1))
    Else
        strOhneZusatz = strBasis
    End If
    lngZiffer = 0
    For lngTMP1 = 1 To Len(strOhneZusatz)
        strValue = Mid$(strOhneZusatz, lngTMP1, 1)
        If strValue >= "0" And strValue <= "9" Then
            lngZiffer = lngTMP1
            Exit For
        End If
    Next lngTMP1
    If lngZiffer = 0 Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    strBuchstabenTeil = Left$(strOhneZusatz, lngZiffer - 1)
    strNr = Trim$(Mid$(strOhneZusatz, lngZiffer))
    If Len(strNr) < 1 Or Len(strNr) > 4 Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    If Not NurZiffern(strNr) Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    strKompakt = Replace(Replace(strBuchstabenTeil, " ", ""), "-", "")
    strGruppen = Split(Trim$(Replace(strBuchstabenTeil, "-", " ")), " ")
    lngAnzahl = 0
    For lngTMP1 = LBound(strGruppen) To UBound(strGruppen)
        If strGruppen(lngTMP1) <> "" Then
            lngAnzahl = lngAnzahl + 1
        End If
    Next lngTMP1
    Select Case lngAnzahl
        Case 2
            lngGefunden = 0
            For lngTMP1 = LBound(strGruppen) To UBound(strGruppen)
                If strGruppen(lngTMP1) <> "" Then
                    lngGefunden = lngGefunden + 1
                    If lngGefunden = 1 Then strBez = strGruppen(lngTMP1)
                    If lngGefunden = 2 Then strBst = strGruppen(lngTMP1)
                End If
            Next lngTMP1
        Case 1
            If Len(strKompakt) < 2 Then
                ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
                Exit Function
            End If
            lngZiffer = Len(strKompakt) - 1
            If lngZiffer > 3 Then lngZiffer = 3
            strBez = Left$(strKompakt, lngZiffer)
            strBst = Mid$(strKompakt, lngZiffer + 1)
        Case Else
            ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
            Exit Function
    End Select
    If Len(strBez) < 1 Or Len(strBez) > 3 _
       Or Len(strBst) < 1 Or Len(strBst) > 2 Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    If Not NurBuchstaben(strBez) Or Not NurBuchstaben(strBst) Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    If InStr(strOhneZusatz, "--") > 0 _
       Or InStr(strOhneZusatz, "- -") > 0 Or InStr(strNr, "-") > 0 Then

        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    If Replace(Replace(strOhneZusatz, " ", ""), "-", "") <> strKompakt & strNr Then
        ZerlegeKennzeichen = KennzeichenKeinTreffer(eingabe)
        Exit Function
    End If
    strNorm = strBez & "-" & strBst & " " & strNr & strZus
    If blnSaison Then strNorm = strNorm & " " & strVon & "/" & strBis
    lngLaenge = Len(strBez & strBst & strNr & strZus)
    blnMehrdeutig = lngAnzahl = 1 And Len(strKompakt) >= 3 And Len(strKompakt) <= 4
    If CLng(strNr) = 0 Then
        FehlerAnhaengen strFehler, "Nummer ist 0"
    End If
    If lngLaenge > 8 Then
        FehlerAnhaengen strFehler, "Mehr als 8 Zeichen"
    End If
    If blnSaison Then
        lngMonate = lngBN - lngVN + 1
        If lngBN < lngVN Then
            FehlerAnhaengen strFehler, "Saisonende vor Saisonbeginn"
        ElseIf lngMonate < 2 Then
            FehlerAnhaengen strFehler, "Saison kürzer als 2 Monate"
        ElseIf lngMonate > 11 Then
            FehlerAnhaengen strFehler, "Saison länger als 11 Monate"
        End If
    End If
    If blnMehrdeutig Then
        FehlerAnhaengen strFehler, "Aufteilung möglicherweise blnMehrdeutig"
    End If
    If Len(strFehler) > 0 Then
        strStatus = "Prüfen"
        strDiagnose = strFehler
    ElseIf StrComp(eingabe, strNorm, vbBinaryCompare) <> 0 Then
        strStatus = "Normalisiert"
        strDiagnose = "Schreibweise vereinheitlicht"
    Else
        strStatus = "OK"
        strDiagnose = "Keine Auffälligkeiten"
    End If
    ZerlegeKennzeichen = Array(eingabe, strBez, strBst, strNr, strZus, strVon, strBis, strNorm, strStatus, strDiagnose)
End Function
Private Function NurZiffern(ByVal strTMP As String) As Boolean
    Dim strValue As String
    Dim lngTMP1 As Long
    If Len(strTMP) = 0 Then Exit Function
    For lngTMP1 = 1 To Len(strTMP)
        strValue = Mid$(strTMP, lngTMP1, 1)
        If strValue < "0" Or strValue > "9" Then Exit Function
    Next lngTMP1
    NurZiffern = True
End Function
Private Function NurBuchstaben(ByVal strTMP As String) As Boolean
    Dim strValue As String
    Dim lngTMP1 As Long
    If Len(strTMP) = 0 Then Exit Function
    For lngTMP1 = 1 To Len(strTMP)
        strValue = Mid$(strTMP, lngTMP1, 1)
        If strValue < "A" Or strValue > "Z" Then Exit Function
    Next lngTMP1
    NurBuchstaben = True
End Function
Private Function LeerzeichenNormalisieren(ByVal strTMP As String) As String
    strTMP = Trim$(strTMP)
    Do While InStr(strTMP, "  ") > 0
        strTMP = Replace(strTMP, "  ", " ")
    Loop
    LeerzeichenNormalisieren = strTMP
End Function
Private Sub FehlerAnhaengen(ByRef strListe As String, ByVal strMeldung As String)
    If Len(strListe) > 0 Then strListe = strListe & " | "
    strListe = strListe & strMeldung
End Sub
Private Function KennzeichenKeinTreffer(ByVal strEingabe As String) As Variant
    KennzeichenKeinTreffer = Array(strEingabe, "", "", "", "", "", "", "", "Kein Treffer", "Struktur nicht erkannt")
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0021",
                .Category = DemoCategory.Vba,
                .Title = "Geometrische UserForms – Windows-API in VBA...",
                .Tags = {"api", "vba", "userform", "geometrie", "formen", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Diese Demo zeigt, wie sich Form, Fensterrahmen, Drehwinkel, Hintergrundfarbe und Deckkraft einer UserForm zur Laufzeit verändern lassen.
Excel bleibt dabei weiterhin bedienbar.

Demo_UserForm_Geometrie.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modStart
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ============================================================
' Excel-VSTO-Toolbox | Geometrische UserForms
' Modul: modStart
' Windows / VBA7; getestet mit Excel 365 (64 Bit).
' ============================================================
' ============================================================
' Start der Demo
' ============================================================
' Steuerung mittig über Excel anzeigen. Die Demo wird erst
' beim Klick auf die entsprechende Schaltfläche geladen.
Public Sub DemoStarten()
    With frmSteuerung
        If .Visible Then Exit Sub
        .StartUpPosition = 0
        .Left = Application.Left + (Application.Width - .Width) / 2
        .Top = Application.Top + (Application.Height - .Height) / 2
        .Show vbModeless
    End With
    ThisWorkbook.Worksheets(2).Activate
End Sub

' modFensterAPI
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ============================================================
' Excel-VSTO-Toolbox - Geometrische UserForms
' Windows-API, Geometrie, Positionierung und Ressourcendiagnose
' VBA7 unter Windows; praktisch getestet: Excel 365, 64 Bit.
' 32 Bit und unterschiedliche Monitor-DPI nicht praktisch getestet.
' Keine Timer, kein Subclassing, kein DoEvents.
' ============================================================
' ==================================================
' Windows-API
' ==================================================
Private Declare PtrSafe Function MonitorFromWindow _
    Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByVal dwFlags As Long) As LongPtr

Private Declare PtrSafe Function GetMonitorInfo _
    Lib "user32" Alias "GetMonitorInfoW" ( _
    ByVal hMonitor As LongPtr, _
    ByRef lpmi As MONITORINFO) As Long

Private Declare PtrSafe Function GetCurrentProcess _
    Lib "kernel32" () As LongPtr

Private Declare PtrSafe Function GetGuiResources _
    Lib "user32" ( _
    ByVal hProcess As LongPtr, _
    ByVal uiFlags As Long) As Long

Private Declare PtrSafe Function SetLayeredWindowAttributes _
    Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByVal crKey As Long, _
    ByVal bAlpha As Byte, _
    ByVal dwFlags As Long) As Long

Private Declare PtrSafe Function ReleaseCapture Lib "user32" () As Long

Private Declare PtrSafe Sub SetLastError Lib "kernel32" (ByVal dwErrCode As Long)

Private Declare PtrSafe Function SendMessage Lib "user32" _
    Alias "SendMessageA" ( _
    ByVal hWnd As LongPtr, _
    ByVal wMsg As Long, _
    ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr) As LongPtr
    
Private Declare PtrSafe Function CreatePolygonRgn Lib "gdi32" ( _
    ByRef lpPoint As POINTAPI, _
    ByVal nCount As Long, _
    ByVal nPolyFillMode As Long) As LongPtr

Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByRef lpRect As RECT) As Long

Private Declare PtrSafe Function CreateRectRgn Lib "gdi32" ( _
    ByVal x1 As Long, _
    ByVal y1 As Long, _
    ByVal x2 As Long, _
    ByVal y2 As Long) As LongPtr

Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" ( _
    ByVal x1 As Long, _
    ByVal y1 As Long, _
    ByVal x2 As Long, _
    ByVal y2 As Long, _
    ByVal w As Long, _
    ByVal h As Long) As LongPtr

Private Declare PtrSafe Function CreateEllipticRgn Lib "gdi32" ( _
    ByVal x1 As Long, _
    ByVal y1 As Long, _
    ByVal x2 As Long, _
    ByVal y2 As Long) As LongPtr

Private Declare PtrSafe Function SetWindowRgn Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByVal hRgn As LongPtr, _
    ByVal bRedraw As Long) As Long

Private Declare PtrSafe Function DeleteObject Lib "gdi32" ( _
    ByVal hObject As LongPtr) As Long

Private Declare PtrSafe Function FindWindow Lib "user32" _
    Alias "FindWindowW" ( _
    ByVal lpClassName As LongPtr, _
    ByVal lpWindowName As LongPtr) As LongPtr

Private Declare PtrSafe Function GetWindowThreadProcessId _
    Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByRef lpdwProcessId As Long) As Long

Private Declare PtrSafe Function GetCurrentProcessId _
    Lib "kernel32" () As Long

Private Declare PtrSafe Function IsWindow Lib "user32" ( _
    ByVal hWnd As LongPtr) As Long

Private Declare PtrSafe Function GetWindowLong Lib "user32" _
    Alias "GetWindowLongA" ( _
    ByVal hWnd As LongPtr, _
    ByVal nIndex As Long) As Long

Private Declare PtrSafe Function SetWindowLong Lib "user32" _
    Alias "SetWindowLongA" ( _
    ByVal hWnd As LongPtr, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long

Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal cx As Long, _
    ByVal cy As Long, _
    ByVal uFlags As Long) As Long

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type MONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
End Type

Public Enum E_FensterForm
    ffRechteck = 0
    ffAbgerundet = 1
    ffKreis = 2
    ffEllipse = 3
    ffDreieck = 4
    ffRaute = 5
    ffFuenfeck = 6
    ffSechseck = 7
    ffAchteck = 8
    ffVieleck = 9
    ffStern = 10
    ffHerz = 11
End Enum

Private Type POINTAPI
    X As Long
    Y As Long
End Type

' ==================================================
' Konstanten
' ==================================================

Private Const GR_GDIOBJECTS As Long = 0
Private Const WS_EX_LAYERED As Long = &H80000
Private Const LWA_ALPHA As Long = &H2
Private Const WM_NCLBUTTONDOWN As Long = &HA1
Private Const HTCAPTION As Long = 2
Private Const ALTERNATE As Long = 1
Private Const PI As Double = 3.14159265358979
Private Const GWL_STYLE As Long = -16
Private Const GWL_EXSTYLE As Long = -20
Private Const MONITOR_DEFAULTTONEAREST As Long = 2

Private Const WS_CAPTION As Long = &HC00000
Private Const WS_THICKFRAME As Long = &H40000
Private Const WS_SYSMENU As Long = &H80000

Private Const WS_EX_DLGMODALFRAME As Long = &H1
Private Const WS_EX_WINDOWEDGE As Long = &H100
Private Const WS_EX_CLIENTEDGE As Long = &H200
Private Const WS_EX_STATICEDGE As Long = &H20000

Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SWP_FRAMECHANGED As Long = &H20

' ==================================================
' Strukturen
' ==================================================

Public Type T_FensterStil
    Stil As Long
    ExStil As Long
End Type

' ============================================================
' Fensterhandle und Prozesszugehörigkeit
' ============================================================

' Ein temporärer Fenstertitel aus Prozess-ID und Objektadresse
' ermöglicht die Zuordnung; der Originaltitel wird wiederhergestellt.
Public Function FensterHandleErmitteln( _
    ByVal frm As Object) As LongPtr
    Dim hWnd As LongPtr
    Dim ProzessID As Long
    Dim OriginalCaption As String
    Dim SuchCaption As String
    Dim CaptionGeaendert As Boolean
    On Error GoTo Fehler
    OriginalCaption = frm.Caption
    ' Eindeutigen Fenstertitel erzeugen
    SuchCaption = "UF_" & Hex$(GetCurrentProcessId()) & "_" & Hex$(ObjPtr(frm))
    ' Fenstertitel vorübergehend ändern
    frm.Caption = SuchCaption
    CaptionGeaendert = True
    ' Fenster anhand Klasse und Caption suchen
    hWnd = FindWindow(StrPtr("ThunderDFrame"), StrPtr(SuchCaption))
    ' Alternative Fensterklasse berücksichtigen
    If hWnd = 0 Then
        hWnd = FindWindow(StrPtr("ThunderXFrame"), StrPtr(SuchCaption))
    End If
    ' Ursprünglichen Fenstertitel wiederherstellen
    frm.Caption = OriginalCaption
    CaptionGeaendert = False
    If hWnd = 0 Then Exit Function
    If Not FensterHandleGueltig(hWnd) Then Exit Function
    ' Prozesszugehörigkeit überprüfen
    If GetWindowThreadProcessId(hWnd, ProzessID) = 0 Then
        Exit Function
    End If
    If ProzessID <> GetCurrentProcessId() Then
        Exit Function
    End If
    FensterHandleErmitteln = hWnd
    Exit Function
Fehler:
    Debug.Print "FensterHandleErmitteln: "; Err.Number; " - "; Err.Description
    On Error Resume Next
    If CaptionGeaendert Then
        frm.Caption = OriginalCaption
    End If
End Function

Public Function FensterHandleGueltig(ByVal hWnd As LongPtr) As Boolean
    FensterHandleGueltig = (IsWindow(hWnd) <> 0)
End Function

' ============================================================
' Fensterstile und Rahmen
' ============================================================

Public Function FensterStilErmitteln(ByVal hWnd As LongPtr, Optional ByRef Erfolgreich As Boolean = False) As T_FensterStil
    Dim Ergebnis As T_FensterStil
    Erfolgreich = False
    If Not FensterStilLesen( _
        hWnd, GWL_STYLE, Ergebnis.Stil) Then Exit Function
    If Not FensterStilLesen(hWnd, GWL_EXSTYLE, Ergebnis.ExStil) Then Exit Function
    FensterStilErmitteln = Ergebnis
    Erfolgreich = True
End Function

' Null kann ein gültiger Stilwert sein. Deshalb wird der
' Windows-Fehlercode vor dem Aufruf zurückgesetzt.
Private Function FensterStilLesen(ByVal hWnd As LongPtr, ByVal Index As Long, ByRef Stil As Long) As Boolean
    Dim FehlerCode As Long
    Stil = 0
    If Not FensterHandleGueltig(hWnd) Then Exit Function
    SetLastError 0&
    Stil = GetWindowLong(hWnd, Index)
    FehlerCode = Err.LastDllError
    If Stil = 0 And FehlerCode <> 0 Then
        Debug.Print "GetWindowLong fehlgeschlagen: "; FehlerCode; " | Index: "; Index
    Else
        FensterStilLesen = True
    End If
End Function

' Null kann ein gültiger vorheriger Stilwert sein.
' Stilwerte bleiben auch unter 64 Bit 32 Bit breit.
Private Function FensterStilSchreiben(ByVal hWnd As LongPtr, ByVal Index As Long, ByVal NeuerStil As Long) As Boolean
    Dim AlterStil As Long
    Dim FehlerCode As Long
    If Not FensterHandleGueltig(hWnd) Then Exit Function
    SetLastError 0&
    AlterStil = SetWindowLong(hWnd, Index, NeuerStil)
    FehlerCode = Err.LastDllError
    If AlterStil = 0 And FehlerCode <> 0 Then
        Debug.Print "SetWindowLong fehlgeschlagen: "; FehlerCode; " | Index: "; Index
    Else
        FensterStilSchreiben = True
    End If
End Function

' Ändert nur rahmenbezogene Stilbits; andere Bits bleiben erhalten.
' Bei Fehlern wird die Wiederherstellung des vorherigen Stils versucht.
Public Function FensterRahmenAendern(ByVal hWnd As LongPtr, ByVal Anzeigen As Boolean, ByRef Original As T_FensterStil) As Boolean
    Const MaskeStil As Long = WS_CAPTION Or WS_THICKFRAME Or WS_SYSMENU
    Const MaskeExStil As Long = WS_EX_DLGMODALFRAME Or WS_EX_WINDOWEDGE Or WS_EX_CLIENTEDGE Or WS_EX_STATICEDGE
    Dim Stil As Long
    Dim ExStil As Long
    Dim AlterStil As Long
    Dim AlterExStil As Long
    If Not FensterStilLesen(hWnd, GWL_STYLE, AlterStil) Then Exit Function
    If Not FensterStilLesen(hWnd, GWL_EXSTYLE, AlterExStil) Then Exit Function
    Stil = AlterStil And Not MaskeStil
    ExStil = AlterExStil And Not MaskeExStil
    If Anzeigen Then
        Stil = Stil Or (Original.Stil And MaskeStil)
        ExStil = ExStil Or (Original.ExStil And MaskeExStil)
    End If
    If Stil <> AlterStil Then
        If Not FensterStilSchreiben(hWnd, GWL_STYLE, Stil) Then Exit Function
    End If
    If ExStil <> AlterExStil Then
        If Not FensterStilSchreiben(hWnd, GWL_EXSTYLE, ExStil) Then
            FensterStilSchreiben hWnd, GWL_STYLE, AlterStil
            FensterRahmenAktualisieren hWnd
            Exit Function
        End If
    End If
    If Not FensterRahmenAktualisieren(hWnd) Then
        ' Wiederherstellung versuchen
        FensterStilSchreiben hWnd, GWL_STYLE, AlterStil
        FensterStilSchreiben hWnd, GWL_EXSTYLE, AlterExStil
        FensterRahmenAktualisieren hWnd
        Exit Function
    End If
    FensterRahmenAendern = True
End Function

Private Function FensterRahmenAktualisieren(ByVal hWnd As LongPtr) As Boolean
    Dim FehlerCode As Long
    If Not FensterHandleGueltig(hWnd) Then Exit Function
    If SetWindowPos(hWnd, 0, 0, 0, 0, 0, _
                    SWP_NOMOVE Or _
                    SWP_NOSIZE Or _
                    SWP_NOZORDER Or _
                    SWP_NOACTIVATE Or _
                    SWP_FRAMECHANGED) = 0 Then
        FehlerCode = Err.LastDllError
        Debug.Print "SetWindowPos fehlgeschlagen: "; FehlerCode
    Else
        FensterRahmenAktualisieren = True
    End If
End Function

' ============================================================
' Fensterabmessungen und Positionierung
' ============================================================

' GetWindowRect liefert Fensterkoordinaten, die abhängig vom
' DPI-Modus des Prozesses virtualisiert sein können.
Public Function FensterGroesseErmitteln( _
    ByVal hWnd As LongPtr, _
    ByRef Breite As Long, _
    ByRef Hoehe As Long) As Boolean
    Dim R As RECT
    Dim FehlerCode As Long
    Breite = 0
    Hoehe = 0
    If Not FensterHandleGueltig(hWnd) Then Exit Function
    If GetWindowRect(hWnd, R) = 0 Then
        FehlerCode = Err.LastDllError
        Debug.Print "GetWindowRect fehlgeschlagen: "; FehlerCode
        Exit Function
    End If
    Breite = R.Right - R.Left
    Hoehe = R.Bottom - R.Top
    FensterGroesseErmitteln = (Breite > 0 And Hoehe > 0)
End Function

' Bevorzugt rechts, ersatzweise links neben der Steuerung.
' Der Monitor-Arbeitsbereich dient als Begrenzung; negative
' Koordinaten sind zulässig. Die Fenstergröße bleibt unverändert.
Public Function FensterNebenFensterPositionieren( _
    ByVal hWndSteuerung As LongPtr, _
    ByVal hWndDemo As LongPtr, _
    Optional ByVal Abstand As Long = 25) As Boolean
    Dim hMonitor As LongPtr
    Dim MI As MONITORINFO
    Dim RSteuerung As RECT
    Dim RDemo As RECT
    Dim w As Long
    Dim h As Long
    Dim X As Long
    Dim Y As Long
    Dim FehlerCode As Long
    If Not FensterHandleGueltig(hWndSteuerung) Then Exit Function
    If Not FensterHandleGueltig(hWndDemo) Then Exit Function
    hMonitor = MonitorFromWindow(hWndSteuerung, MONITOR_DEFAULTTONEAREST)
    If hMonitor = 0 Then Exit Function
    MI.cbSize = LenB(MI)
    If GetMonitorInfo(hMonitor, MI) = 0 Then
        FehlerCode = Err.LastDllError
        Debug.Print "GetMonitorInfo fehlgeschlagen: "; FehlerCode
        Exit Function
    End If
    If GetWindowRect(hWndSteuerung, RSteuerung) = 0 Then
        Exit Function
    End If
    If GetWindowRect(hWndDemo, RDemo) = 0 Then
        Exit Function
    End If
    w = RDemo.Right - RDemo.Left
    h = RDemo.Bottom - RDemo.Top
    If w <= 0 Or h <= 0 Then Exit Function
    ' Zunächst rechts neben der Steuerung
    X = RSteuerung.Right + Abstand
    ' Vertikal mittig zur Steuerung
    Y = RSteuerung.Top + _
        ((RSteuerung.Bottom - RSteuerung.Top) - h) \ 2
    ' Rechts nicht genügend Platz?
    If X + w > MI.rcWork.Right Then
        X = RSteuerung.Left - Abstand - w
    End If
    ' Horizontal auf Arbeitsbereich begrenzen
    If X + w > MI.rcWork.Right Then
        X = MI.rcWork.Right - w
    End If
    If X < MI.rcWork.Left Then
        X = MI.rcWork.Left
    End If
    ' Vertikal auf Arbeitsbereich begrenzen
    If Y + h > MI.rcWork.Bottom Then
        Y = MI.rcWork.Bottom - h
    End If
    If Y < MI.rcWork.Top Then
        Y = MI.rcWork.Top
    End If
    If SetWindowPos(hWndDemo, 0, X, Y, 0, 0, _
                    SWP_NOSIZE Or _
                    SWP_NOZORDER Or _
                    SWP_NOACTIVATE) = 0 Then
        FehlerCode = Err.LastDllError
        Debug.Print "Positionierung fehlgeschlagen: "; FehlerCode
    Else
        FensterNebenFensterPositionieren = True
    End If
End Function

' Windows übernimmt die Verschiebung über eine simulierte
' Mausaktion im Titelleistenbereich. Kein Timer erforderlich.
Public Sub FensterVerschieben(ByVal hWnd As LongPtr)
    If Not FensterHandleGueltig(hWnd) Then Exit Sub
    ReleaseCapture
    SendMessage hWnd, WM_NCLBUTTONDOWN, HTCAPTION, 0
End Sub

' ============================================================
' Geometrie und Fensterregionen
' ============================================================

Public Function FensterFormAendern( _
    ByVal hWnd As LongPtr, _
    ByVal Form As E_FensterForm, _
    Optional ByVal Eckpunkte As Long = 6, _
    Optional ByVal Drehwinkel As Double = 0, _
    Optional ByVal Innenradius As Long = 45) As Boolean
    Dim w As Long
    Dim h As Long
    Dim d As Long
    Dim X As Long
    Dim Y As Long
    Dim Rundung As Long
    Dim EllipsenHoehe As Long
    Dim hRgn As LongPtr
    If Not FensterGroesseErmitteln(hWnd, w, h) Then Exit Function
    Select Case Form
        Case ffRechteck
            hRgn = CreateRectRgn(0, 0, w, h)
        Case ffAbgerundet
            Rundung = Application.Min(w, h) \ 3
            hRgn = CreateRoundRectRgn(0, 0, w, h, Rundung, Rundung)
        Case ffKreis
            d = Application.Min(w, h)
            X = (w - d) \ 2
            Y = (h - d) \ 2
            hRgn = CreateEllipticRgn(X, Y, X + d, Y + d)
        Case ffEllipse
            EllipsenHoehe = h * 2 \ 3
            Y = (h - EllipsenHoehe) \ 2
            hRgn = CreateEllipticRgn(0, Y, w, Y + EllipsenHoehe)
        Case ffDreieck
            hRgn = PolygonErstellen(w, h, 3, Drehwinkel)
        Case ffRaute
            hRgn = PolygonErstellen(w, h, 4, Drehwinkel)
        Case ffFuenfeck
            hRgn = PolygonErstellen(w, h, 5, Drehwinkel)
        Case ffSechseck
            hRgn = PolygonErstellen(w, h, 6, Drehwinkel)
        Case ffAchteck
            hRgn = PolygonErstellen(w, h, 8, Drehwinkel)
        Case ffVieleck
            hRgn = PolygonErstellen(w, h, Eckpunkte, Drehwinkel)
        Case ffStern
            hRgn = SternErstellen(w, h, Eckpunkte, Innenradius, Drehwinkel)
        Case ffHerz
            hRgn = HerzErstellen(w, h, Drehwinkel)
    End Select
    FensterFormAendern = FensterRegionSetzen(hWnd, hRgn)
End Function

' Regelmäßige Eckpunkte mit gleichmäßigen Winkelabständen.
Private Function PolygonErstellen( _
    ByVal Breite As Long, _
    ByVal Hoehe As Long, _
    ByVal Eckpunkte As Long, _
    Optional ByVal Drehwinkel As Double = 0) As LongPtr
    Dim pts() As POINTAPI
    Dim MittelpunktX As Double
    Dim MittelpunktY As Double
    Dim Radius As Double
    Dim Winkel As Double
    Dim WinkelSchritt As Double
    Dim StartWinkel As Double
    Dim i As Long
    If Eckpunkte < 3 Or Eckpunkte > 100 Then Exit Function
    If Breite < 2 Or Hoehe < 2 Then Exit Function
    ReDim pts(0 To Eckpunkte - 1)
    ' Mittelpunkt und Radius
    MittelpunktX = Breite / 2
    MittelpunktY = Hoehe / 2
    Radius = (Application.Min(Breite, Hoehe) - 2) / 2
    ' Winkelberechnung im Bogenmaß
    WinkelSchritt = 2 * PI / Eckpunkte
    StartWinkel = (Drehwinkel - 90) * PI / 180
    ' Eckpunkte berechnen
    For i = 0 To Eckpunkte - 1
        Winkel = StartWinkel + i * WinkelSchritt
        pts(i).X = CLng(MittelpunktX + Radius * Cos(Winkel))
        pts(i).Y = CLng(MittelpunktY + Radius * Sin(Winkel))
    Next i
    ' Polygonregion erstellen
    PolygonErstellen = CreatePolygonRgn(pts(0), Eckpunkte, ALTERNATE)
End Function

' Abwechselnde Außen- und Innenpunkte; zwei Punkte je Zacke.
Private Function SternErstellen( _
    ByVal Breite As Long, _
    ByVal Hoehe As Long, _
    ByVal Zacken As Long, _
    ByVal InnenradiusProzent As Long, _
    Optional ByVal Drehwinkel As Double = 0) As LongPtr
    Dim pts() As POINTAPI
    Dim MittelpunktX As Double
    Dim MittelpunktY As Double
    Dim Aussenradius As Double
    Dim Innenradius As Double
    Dim Radius As Double
    Dim Winkel As Double
    Dim WinkelSchritt As Double
    Dim StartWinkel As Double
    Dim Anzahl As Long
    Dim i As Long
    If Zacken < 3 Or Zacken > 30 Then Exit Function
    If InnenradiusProzent < 10 Or InnenradiusProzent > 90 Then Exit Function
    If Breite < 2 Or Hoehe < 2 Then Exit Function
    Anzahl = Zacken * 2
    ReDim pts(0 To Anzahl - 1)
    MittelpunktX = Breite / 2
    MittelpunktY = Hoehe / 2
    Aussenradius = (Application.Min(Breite, Hoehe) - 2) / 2
    Innenradius = Aussenradius * InnenradiusProzent / 100
    WinkelSchritt = 2 * PI / Anzahl
    StartWinkel = (Drehwinkel - 90) * PI / 180
    For i = 0 To Anzahl - 1
        Winkel = StartWinkel + i * WinkelSchritt
        If i Mod 2 = 0 Then
            Radius = Aussenradius
        Else
            Radius = Innenradius
        End If
        pts(i).X = CLng(MittelpunktX + Radius * Cos(Winkel))
        pts(i).Y = CLng(MittelpunktY + Radius * Sin(Winkel))
    Next i
    SternErstellen = CreatePolygonRgn(pts(0), Anzahl, ALTERNATE)
End Function

' Parametrische Herzkurve, zentriert, skaliert und gedreht.
Private Function HerzErstellen( _
    ByVal Breite As Long, _
    ByVal Hoehe As Long, _
    Optional ByVal Drehwinkel As Double = 0) As LongPtr
    Const Anzahl As Long = 360
    Dim pts(0 To Anzahl - 1) As POINTAPI
    Dim X(0 To Anzahl - 1) As Double
    Dim Y(0 To Anzahl - 1) As Double
    Dim MinX As Double, MaxX As Double
    Dim MinY As Double, MaxY As Double
    Dim MitteX As Double
    Dim MitteY As Double
    Dim MittelpunktX As Double
    Dim MittelpunktY As Double
    Dim Radius As Double
    Dim MaxRadius As Double
    Dim Faktor As Double
    Dim Winkel As Double
    Dim CosW As Double
    Dim SinW As Double
    Dim t As Double
    Dim px As Double
    Dim py As Double
    Dim i As Long
    If Breite < 2 Or Hoehe < 2 Then Exit Function
    ' Herzkurve berechnen
    For i = 0 To Anzahl - 1
        t = 2 * PI * i / Anzahl
        X(i) = 16 * Sin(t) ^ 3
        Y(i) = -(13 * Cos(t) - 5 * Cos(2 * t) - 2 * Cos(3 * t) - Cos(4 * t))
        If i = 0 Then
            MinX = X(i): MaxX = X(i)
            MinY = Y(i): MaxY = Y(i)
        Else
            If X(i) < MinX Then MinX = X(i)
            If X(i) > MaxX Then MaxX = X(i)
            If Y(i) < MinY Then MinY = Y(i)
            If Y(i) > MaxY Then MaxY = Y(i)
        End If
    Next i
    ' Mittelpunkt der Herzkurve
    MitteX = (MinX + MaxX) / 2
    MitteY = (MinY + MaxY) / 2
    ' Größten Abstand vom Mittelpunkt ermitteln
    For i = 0 To Anzahl - 1
        px = X(i) - MitteX
        py = Y(i) - MitteY
        Radius = Sqr(px ^ 2 + py ^ 2)
        If Radius > MaxRadius Then MaxRadius = Radius
    Next i
    If MaxRadius = 0 Then Exit Function
    ' Einheitliche Skalierung für alle Drehwinkel
    Faktor = (Application.Min(Breite, Hoehe) - 2) / (2 * MaxRadius)
    MittelpunktX = Breite / 2
    MittelpunktY = Hoehe / 2
    Winkel = Drehwinkel * PI / 180
    CosW = Cos(Winkel)
    SinW = Sin(Winkel)
    ' Skalieren, drehen und positionieren
    For i = 0 To Anzahl - 1
        px = (X(i) - MitteX) * Faktor
        py = (Y(i) - MitteY) * Faktor
        pts(i).X = CLng(MittelpunktX + px * CosW - py * SinW)
        pts(i).Y = CLng(MittelpunktY + px * SinW + py * CosW)
    Next i
    HerzErstellen = CreatePolygonRgn(pts(0), Anzahl, ALTERNATE)
End Function

' Bei erfolgreichem SetWindowRgn übernimmt Windows die Region.
' Danach darf VBA das Handle nicht mehr freigeben.
' Bei Fehlschlag bleibt die Freigabe Aufgabe dieses Codes.
Private Function FensterRegionSetzen(ByVal hWnd As LongPtr, ByVal hRgn As LongPtr) As Boolean
    If hRgn = 0 Then
        Debug.Print "FensterRegionSetzen: Keine Region erzeugt."
        Exit Function
    End If
    If FensterHandleGueltig(hWnd) Then
        If SetWindowRgn(hWnd, hRgn, 1&) <> 0 Then
            ' Windows besitzt jetzt die Region
            FensterRegionSetzen = True
        Else
            Debug.Print "SetWindowRgn fehlgeschlagen."
        End If
    Else
        Debug.Print "FensterRegionSetzen: Ungültiges Handle."
    End If
    ' Nur bei fehlgeschlagener Übergabe selbst löschen
    If Not FensterRegionSetzen Then
        If DeleteObject(hRgn) = 0 Then
            Debug.Print "DeleteObject fehlgeschlagen."
        End If
    End If
End Function

' ============================================================
' Transparenz
' ============================================================

Public Function FensterDeckkraftAendern(ByVal hWnd As LongPtr, ByVal Deckkraft As Long) As Boolean
    Dim ExStil As Long
    Dim Alpha As Byte
    Dim FehlerCode As Long
    If Deckkraft < 20 Or Deckkraft > 100 Then Exit Function
    If Not FensterStilLesen(hWnd, GWL_EXSTYLE, ExStil) Then Exit Function
    If (ExStil And WS_EX_LAYERED) = 0 Then
        If Not FensterStilSchreiben(hWnd, GWL_EXSTYLE, ExStil Or WS_EX_LAYERED) Then
            Exit Function
        End If
    End If
    Alpha = CByte(Deckkraft * 255 / 100)
    If SetLayeredWindowAttributes(hWnd, 0&, Alpha, LWA_ALPHA) = 0 Then
        FehlerCode = Err.LastDllError
        Debug.Print "SetLayeredWindowAttributes fehlgeschlagen: "; FehlerCode
    Else
        FensterDeckkraftAendern = True
    End If
End Function

' ============================================================
' Ressourcendiagnose
' ============================================================

' Anzahl der GDI-Objekte des aktuellen Excel-Prozesses.
' Der Pseudohandle von GetCurrentProcess muss nicht geschlossen werden.
Public Function GDIObjekteErmitteln() As Long
    GDIObjekteErmitteln = GetGuiResources(GetCurrentProcess(), GR_GDIOBJECTS)
End Function

' frmDemo
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ============================================================
' Excel-VSTO-Toolbox | Geometrische UserForms
' Modul: frmDemo
' Windows / VBA7; getestet mit Excel 365 (64 Bit).
' ============================================================
Private m_hWnd As LongPtr
Private m_OriginalStil As T_FensterStil
Private m_RahmenOffen As Boolean
Private m_RegionOffen As Boolean
Private m_FarbeOffen As Boolean
Private m_DeckkraftOffen As Boolean
Private m_RahmenAnzeigen As Boolean
Private m_Form As E_FensterForm
Private m_Eckpunkte As Long
Private m_Drehwinkel As Double
Private m_Innenradius As Long
Private m_Verschieben As Boolean
Private m_Farbe As Long
Private m_Deckkraft As Long
Private m_hWndSteuerung As LongPtr
Private m_AnwendungAktiv As Boolean

' ============================================================
' UserForm-Lebenszyklus
' ============================================================

Private Sub UserForm_Initialize()
    m_RahmenAnzeigen = True
    m_Form = ffRechteck
    m_Eckpunkte = 6
    m_Drehwinkel = 0
    m_Innenradius = 45
    m_Verschieben = True
    m_Farbe = Me.BackColor
    m_Deckkraft = 100
End Sub

' Bei modeless angezeigten UserForms kann Show vor Activate
' zurückkehren. Handle, Originalstil und erste Positionierung
' werden deshalb hier ermittelt bzw. angewendet.
Private Sub UserForm_Activate()
    Dim Erfolgreich As Boolean
    If Not FensterHandleGueltig(m_hWnd) Then
        m_hWnd = FensterHandleErmitteln(Me)
        If m_hWnd = 0 Then
            Debug.Print "Fensterhandle nicht gefunden!"
            Exit Sub
        End If
        m_OriginalStil = FensterStilErmitteln(m_hWnd, Erfolgreich)
        If Not Erfolgreich Then
            Debug.Print "Ursprünglicher Fensterstil nicht ermittelt!"
            m_hWnd = 0
            Exit Sub
        End If
        EinstellungenNeuAnwenden
        DemoPositionieren
    End If
End Sub

Private Sub UserForm_Terminate()
    m_hWnd = 0
    m_RahmenOffen = False
    m_RegionOffen = False
    m_FarbeOffen = False
    m_DeckkraftOffen = False
End Sub

' ============================================================
' Einstellungsverwaltung
' ============================================================
' Nur formabhängig relevante Änderungen lösen eine neue Region aus.
Public Sub EinstellungenSetzen( _
    ByVal Rahmen As Boolean, _
    ByVal Form As E_FensterForm, _
    ByVal Eckpunkte As Long, _
    ByVal Drehwinkel As Double, _
    ByVal Innenradius As Long, _
    ByVal Verschieben As Boolean, _
    ByVal Farbe As Long, _
    ByVal Deckkraft As Long)
    Dim RahmenGeaendert As Boolean
    Dim RegionGeaendert As Boolean
    Dim FarbeGeaendert As Boolean
    Dim DeckkraftGeaendert As Boolean
    ' Änderungen vor dem Speichern ermitteln
    RahmenGeaendert = (m_RahmenAnzeigen <> Rahmen)
    RegionGeaendert = (m_Form <> Form)
    Select Case Form
        Case ffVieleck
            RegionGeaendert = RegionGeaendert Or (m_Eckpunkte <> Eckpunkte) Or (m_Drehwinkel <> Drehwinkel)
        Case ffStern
            RegionGeaendert = RegionGeaendert Or _
                             (m_Eckpunkte <> Eckpunkte) Or _
                             (m_Drehwinkel <> Drehwinkel) Or _
                             (m_Innenradius <> Innenradius)
        Case ffDreieck, ffRaute, ffFuenfeck, ffSechseck, ffAchteck, ffHerz
            RegionGeaendert = RegionGeaendert Or (m_Drehwinkel <> Drehwinkel)
    End Select
    FarbeGeaendert = (m_Farbe <> Farbe)
    DeckkraftGeaendert = (m_Deckkraft <> Deckkraft)
    ' Bei Rahmenänderung auch Region aktualisieren
    RegionGeaendert = RegionGeaendert Or RahmenGeaendert
    ' Neue Einstellungen speichern
    m_RahmenAnzeigen = Rahmen
    m_Form = Form
    m_Eckpunkte = Eckpunkte
    m_Drehwinkel = Drehwinkel
    m_Innenradius = Innenradius
    m_Verschieben = Verschieben
    m_Farbe = Farbe
    m_Deckkraft = Deckkraft
    ' Nur erforderliche Aktualisierungen durchführen
    m_RahmenOffen = m_RahmenOffen Or RahmenGeaendert
    m_RegionOffen = m_RegionOffen Or RegionGeaendert
    m_FarbeOffen = m_FarbeOffen Or FarbeGeaendert
    m_DeckkraftOffen = m_DeckkraftOffen Or DeckkraftGeaendert
    EinstellungenAnwenden
End Sub

Public Sub EinstellungenNeuAnwenden()
    m_RahmenOffen = True
    m_RegionOffen = True
    m_FarbeOffen = True
    m_DeckkraftOffen = True
    EinstellungenAnwenden
End Sub

' Nur offene Einstellungsbereiche aktualisieren. Statusflags
' werden erst nach Erfolg zurückgesetzt. Fehler bleiben offen.
' Die Ereignissperre verhindert rekursive Aufrufe durch Resize.
Private Sub EinstellungenAnwenden()
    Dim Bereich As String
    If m_AnwendungAktiv Then Exit Sub
    On Error GoTo Fehler
    If m_hWnd = 0 Then Exit Sub
    If Not FensterHandleGueltig(m_hWnd) Then Exit Sub
    m_AnwendungAktiv = True
    If m_FarbeOffen Then
        Bereich = "Farbe"
        Me.BackColor = m_Farbe
        m_FarbeOffen = False
    End If
    If m_RahmenOffen Then
        Bereich = "Rahmen"
        ' Region nach Rahmenänderung erneut anwenden
        m_RegionOffen = True
        If FensterRahmenAendern( _
            m_hWnd, m_RahmenAnzeigen, m_OriginalStil) Then
            m_RahmenOffen = False
        Else
            Debug.Print "Aktualisierung offen: Rahmen"
        End If
    End If
    ' Region erst nach erfolgreicher Rahmenaktualisierung
    If m_RegionOffen And Not m_RahmenOffen Then
        Bereich = "Region"
        If FensterFormAendern( _
            m_hWnd, _
            m_Form, _
            m_Eckpunkte, _
            m_Drehwinkel, _
            m_Innenradius) Then
            m_RegionOffen = False
        Else
            Debug.Print "Aktualisierung offen: Region"
        End If
    End If
    If m_DeckkraftOffen Then
        Bereich = "Deckkraft"
        If FensterDeckkraftAendern(m_hWnd, m_Deckkraft) Then
            m_DeckkraftOffen = False
        Else
            Debug.Print "Aktualisierung offen: Deckkraft"
        End If
    End If
    m_AnwendungAktiv = False
    Exit Sub
Fehler:
    m_AnwendungAktiv = False
    Debug.Print "frmDemo.EinstellungenAnwenden"
    Debug.Print "Bereich: "; Bereich
    Debug.Print "Fehler:  "; Err.Number; " - "; Err.Description
End Sub

' ============================================================
' Positionierung
' ============================================================

Public Sub SteuerungSetzen(ByVal hWnd As LongPtr)
    m_hWndSteuerung = hWnd
End Sub

' Nach der Positionierung die Region bei geänderten Abmessungen
' erneut berechnen (z. B. bei einem Monitorwechsel).
Public Sub DemoPositionieren()
    Dim BreiteVorher As Long
    Dim HoeheVorher As Long
    Dim BreiteNachher As Long
    Dim HoeheNachher As Long
    If Not FensterHandleGueltig(m_hWnd) Then Exit Sub
    If Not FensterHandleGueltig(m_hWndSteuerung) Then Exit Sub
    If Not FensterGroesseErmitteln(m_hWnd, BreiteVorher, HoeheVorher) Then Exit Sub
    If Not FensterNebenFensterPositionieren(m_hWndSteuerung, m_hWnd) Then
        Debug.Print "Positionierung fehlgeschlagen!"
        Exit Sub
    End If
    If Not FensterGroesseErmitteln(m_hWnd, BreiteNachher, HoeheNachher) Then Exit Sub
    If BreiteVorher <> BreiteNachher Or HoeheVorher <> HoeheNachher Then
        m_RegionOffen = True
        EinstellungenAnwenden
    End If
End Sub

' ============================================================
' Fensterereignisse
' ============================================================
' Windows übernimmt die Verschiebung. Anschließend werden
' geänderte Fensterabmessungen berücksichtigt.
Private Sub UserForm_MouseDown( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal X As Single, _
    ByVal Y As Single)
    Const MAUSTASTE_LINKS As Integer = 1
    Dim BreiteVorher As Long
    Dim HoeheVorher As Long
    Dim BreiteNachher As Long
    Dim HoeheNachher As Long
    If Button <> MAUSTASTE_LINKS Then Exit Sub
    If Not m_Verschieben Then Exit Sub
    If Not FensterGroesseErmitteln(m_hWnd, BreiteVorher, HoeheVorher) Then Exit Sub
    FensterVerschieben m_hWnd
    If Not FensterGroesseErmitteln(m_hWnd, BreiteNachher, HoeheNachher) Then Exit Sub
    If BreiteVorher <> BreiteNachher Or HoeheVorher <> HoeheNachher Then
        m_RegionOffen = True
        EinstellungenAnwenden
    End If
End Sub

' Region als offen markieren; die zentrale Ereignissperre
' verhindert einen rekursiven Aktualisierungsaufruf.
Private Sub UserForm_Resize()
    If m_hWnd = 0 Then Exit Sub
    m_RegionOffen = True
    EinstellungenAnwenden
End Sub

' frmSteuerung
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ============================================================
' Excel-VSTO-Toolbox | Geometrische UserForms
' Modul: frmSteuerung
' Windows / VBA7; getestet mit Excel 365 (64 Bit).
' ============================================================
Private m_Aktualisierung As Boolean
Private m_VieleckEcken As Long
Private m_SternZacken As Long
' ============================================================
' Initialisierung
' ============================================================
Private Sub UserForm_Initialize()
    On Error GoTo Fehler
    m_Aktualisierung = True
    m_VieleckEcken = 6
    m_SternZacken = 5
    With Me.spnEckpunkte
        .Min = 3
        .Max = 100
        .SmallChange = 1
        .Value = m_VieleckEcken
    End With
    Me.txtEckpunkte.Value = Me.spnEckpunkte.Value
    With Me.scrDrehwinkel
        .Min = 0
        .Max = 360
        .SmallChange = 1
        .LargeChange = 15
        .Value = 0
    End With
    Me.txtDrehwinkel.Value = Me.scrDrehwinkel.Value & "°"
    With Me.spnInnenradius
        .Min = 10
        .Max = 90
        .SmallChange = 1
        .Value = 45
    End With
    Me.txtInnenradius.Value = Me.spnInnenradius.Value & "%"
    With Me.cboForm
        .Clear
        .AddItem "Rechteck"
        .AddItem "Abgerundetes Rechteck"
        .AddItem "Kreis"
        .AddItem "Ellipse"
        .AddItem "Dreieck"
        .AddItem "Raute"
        .AddItem "Fünfeck"
        .AddItem "Sechseck"
        .AddItem "Achteck"
        .AddItem "Beliebiges Vieleck"
        .AddItem "Stern"
        .AddItem "Herz"
        .ListIndex = ffRechteck
    End With
    FarbenInitialisieren
    With Me.scrDeckkraft
        .Min = 20
        .Max = 100
        .SmallChange = 1
        .LargeChange = 10
        .Value = 100
    End With
    Me.txtDeckkraft.Value = Me.scrDeckkraft.Value & "%"
    SteuerelementeAktualisieren
    m_Aktualisierung = False
    Exit Sub
Fehler:
    m_Aktualisierung = False
    Debug.Print "frmSteuerung.UserForm_Initialize: "; Err.Number; " - "; Err.Description
    Err.Raise Err.Number, "frmSteuerung.UserForm_Initialize", Err.Description
End Sub

' ============================================================
' Demo starten und beenden
' ============================================================

Private Sub cmdDemo_Click()
    Dim hWndSteuerung As LongPtr
    On Error GoTo Fehler
    hWndSteuerung = FensterHandleErmitteln(Me)
    With frmDemo
        .SteuerungSetzen hWndSteuerung
        If Not .Visible Then
            ' Vorläufige Startposition
            .StartUpPosition = 0
            .Left = Me.Left + Me.Width + 20
            .Top = Me.Top
        End If
        .EinstellungenSetzen _
            Me.chkRahmen.Value, _
            Me.cboForm.ListIndex, _
            Me.spnEckpunkte.Value, _
            Me.scrDrehwinkel.Value, _
            Me.spnInnenradius.Value, _
            Me.chkVerschieben.Value, _
            FarbeErmitteln(), _
            Me.scrDeckkraft.Value
        If Not .Visible Then
            ' Positionierung erfolgt in UserForm_Activate
            .Show vbModeless
        Else
            .DemoPositionieren
            .EinstellungenNeuAnwenden
        End If
    End With
    Exit Sub
Fehler:
    Debug.Print "frmSteuerung.cmdDemo_Click: "; Err.Number; " - "; Err.Description
End Sub

Private Sub cmdSchliessen_Click()
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Dim frm As Object
    On Error GoTo Fehler
    For Each frm In VBA.UserForms
        If frm.Name = "frmDemo" Then
            Unload frm
            Exit For
        End If
    Next frm
    ThisWorkbook.Worksheets(1).Activate
    Exit Sub
Fehler:
    Debug.Print "frmSteuerung.UserForm_QueryClose: "; Err.Number; " - "; Err.Description
    Cancel = True
End Sub

' ============================================================
' Geometrische Einstellungen
' ============================================================

Private Sub cboForm_Change()
    If m_Aktualisierung Then Exit Sub
    On Error GoTo Fehler
    m_Aktualisierung = True
    SteuerelementeAktualisieren
    m_Aktualisierung = False
    EinstellungenUebertragen
    Exit Sub
Fehler:
    m_Aktualisierung = False
    Debug.Print "frmSteuerung.cboForm_Change: "; Err.Number; " - "; Err.Description
End Sub

Private Sub spnEckpunkte_Change()
    If m_Aktualisierung Then Exit Sub
    Me.txtEckpunkte.Value = Me.spnEckpunkte.Value
    Select Case Me.cboForm.ListIndex
        Case ffVieleck
            m_VieleckEcken = Me.spnEckpunkte.Value
        Case ffStern
            m_SternZacken = Me.spnEckpunkte.Value
    End Select
    EinstellungenUebertragen
End Sub

Private Sub spnInnenradius_Change()
    If m_Aktualisierung Then Exit Sub
    Me.txtInnenradius.Value = Me.spnInnenradius.Value & "%"
    EinstellungenUebertragen
End Sub

Private Sub scrDrehwinkel_Change()
    DrehwinkelAktualisieren
End Sub

Private Sub scrDrehwinkel_Scroll()
    DrehwinkelAktualisieren
End Sub

Private Sub cmdWinkelReset_Click()
    Me.scrDrehwinkel.Value = 0
End Sub

Private Sub DrehwinkelAktualisieren()
    If m_Aktualisierung Then Exit Sub
    Me.txtDrehwinkel.Value = Me.scrDrehwinkel.Value & "°"
    EinstellungenUebertragen
End Sub

' ============================================================
' Darstellung und Bedienung
' ============================================================

Private Sub chkRahmen_Click()
    EinstellungenUebertragen
End Sub

Private Sub chkVerschieben_Click()
    EinstellungenUebertragen
End Sub

Private Sub cboFarbe_Change()
    If m_Aktualisierung Then Exit Sub
    If Me.cboFarbe.ListIndex < 0 Then Exit Sub
    Me.lblFarbVorschau.BackColor = FarbeErmitteln()
    EinstellungenUebertragen
End Sub

Private Sub scrDeckkraft_Change()
    DeckkraftAktualisieren
End Sub

Private Sub scrDeckkraft_Scroll()
    DeckkraftAktualisieren
End Sub

Private Sub cmdDeckkraftReset_Click()
    Me.scrDeckkraft.Value = 100
End Sub

Private Sub DeckkraftAktualisieren()
    If m_Aktualisierung Then Exit Sub
    Me.txtDeckkraft.Value = Me.scrDeckkraft.Value & "%"
    EinstellungenUebertragen
End Sub

' ============================================================
' Steuerelemente und Datenübertragung
' ============================================================

' Nur relevante Steuerelemente aktivieren. Vieleck-Ecken und
' Sternzacken werden getrennt gespeichert.
Private Sub SteuerelementeAktualisieren()
    Dim EckpunkteAktiv As Boolean
    Dim DrehwinkelAktiv As Boolean
    Dim InnenradiusAktiv As Boolean
    Select Case Me.cboForm.ListIndex
        Case ffVieleck
            EckpunkteAktiv = True
            DrehwinkelAktiv = True
            Me.lblEckpunkte.Caption = "Anzahl Eckpunkte"
            With Me.spnEckpunkte
                .Max = 100
                .Value = m_VieleckEcken
            End With
        Case ffStern
            EckpunkteAktiv = True
            DrehwinkelAktiv = True
            InnenradiusAktiv = True
            Me.lblEckpunkte.Caption = "Anzahl Zacken"
            With Me.spnEckpunkte
                .Value = m_SternZacken
                .Max = 30
            End With
        Case ffDreieck, ffRaute, ffFuenfeck, ffSechseck, ffAchteck, ffHerz
            DrehwinkelAktiv = True
            Me.lblEckpunkte.Caption = "Anzahl Eckpunkte"
        Case Else
            Me.lblEckpunkte.Caption = "Anzahl Eckpunkte"
    End Select
    Me.txtEckpunkte.Value = Me.spnEckpunkte.Value
    Me.lblEckpunkte.Enabled = EckpunkteAktiv
    Me.txtEckpunkte.Enabled = EckpunkteAktiv
    Me.spnEckpunkte.Enabled = EckpunkteAktiv
    Me.lblDrehwinkel.Enabled = DrehwinkelAktiv
    Me.txtDrehwinkel.Enabled = DrehwinkelAktiv
    Me.scrDrehwinkel.Enabled = DrehwinkelAktiv
    Me.cmdWinkelReset.Enabled = DrehwinkelAktiv
    Me.lblInnenradius.Enabled = InnenradiusAktiv
    Me.txtInnenradius.Enabled = InnenradiusAktiv
    Me.spnInnenradius.Enabled = InnenradiusAktiv
End Sub

' Nur bereits geladene UserForms durchsuchen, damit die
' Standardinstanz frmDemo nicht unbeabsichtigt geladen wird.
Private Sub EinstellungenUebertragen()
    Dim frm As Object
    On Error GoTo Fehler
    If m_Aktualisierung Then Exit Sub
    If Me.cboForm.ListIndex < 0 Then Exit Sub
    For Each frm In VBA.UserForms
        If frm.Name = "frmDemo" Then
            If frm.Visible Then
                frm.EinstellungenSetzen _
                    Me.chkRahmen.Value, _
                    Me.cboForm.ListIndex, _
                    Me.spnEckpunkte.Value, _
                    Me.scrDrehwinkel.Value, _
                    Me.spnInnenradius.Value, _
                    Me.chkVerschieben.Value, _
                    FarbeErmitteln(), _
                    Me.scrDeckkraft.Value
            End If
            Exit For
        End If
    Next frm
    Exit Sub
Fehler:
    Debug.Print "frmSteuerung.EinstellungenUebertragen: "; Err.Number; " - "; Err.Description
End Sub

' ============================================================
' Farbverwaltung
' ============================================================

' Die zweite, unsichtbare Spalte enthält den numerischen Farbwert.
Private Sub FarbenInitialisieren()
    With Me.cboFarbe
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "110 pt;0 pt"
    End With
    FarbeHinzufuegen "Standard", &H8000000F
    FarbeHinzufuegen "Weiß", RGB(255, 255, 255)
    FarbeHinzufuegen "Schwarz", RGB(0, 0, 0)
    FarbeHinzufuegen "Rot", RGB(220, 80, 80)
    FarbeHinzufuegen "Grün", RGB(80, 180, 120)
    FarbeHinzufuegen "Blau", RGB(100, 149, 237)
    FarbeHinzufuegen "Gelb", RGB(240, 210, 80)
    FarbeHinzufuegen "Orange", RGB(245, 160, 80)
    FarbeHinzufuegen "Violett", RGB(160, 120, 200)
    FarbeHinzufuegen "Türkis", RGB(80, 200, 200)
    Me.cboFarbe.ListIndex = 0
    Me.lblFarbVorschau.BackColor = FarbeErmitteln()
End Sub

Private Sub FarbeHinzufuegen(ByVal Bezeichnung As String, ByVal Farbwert As Long)
    With Me.cboFarbe
        .AddItem Bezeichnung
        .List(.ListCount - 1, 1) = Farbwert
    End With
End Sub

Private Function FarbeErmitteln() As Long
    With Me.cboFarbe
        If .ListIndex >= 0 Then
            FarbeErmitteln = CLng(.List(.ListIndex, 1))
        Else
            FarbeErmitteln = &H8000000F
        End If
    End With
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0022",
                .Category = DemoCategory.Vba,
                .Title = "RegEx - Patternextraktion, Tokenisierung und Strukturanalyse...",
                .Tags = {"regex", "vba", "pattern", "token", "analyse", "struktur"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Diese Demo erklärt reguläre Ausdrücke Schritt für Schritt.
Sie zeigt, aus welchen Token ein Pattern besteht, wie Gruppen und Referenzen zusammenhängen und welche Auffälligkeiten die Analyse erkennt.

RegEx_Parser_Interpreter_Demo.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modPattern
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' Extraktion von RegEx-Pattern aus Zellformeln oder Textwerten.
' ----------------------------------------------------------------------
' Liest ein Formelargument unter Beachtung von Zeichenketten, Klammern und
' strukturierten Verweisen. Nummer ist einsbasiert.
' ----------------------------------------------------------------------
Private Function GetArgument(ByVal strFormel As String, ByVal lngNummer As Long) As String
    Dim lngGeschweift As Long
    Dim strZeichen As String
    Dim blnInText As Boolean
    Dim lngStart As Long
    Dim lngEbene As Long
    Dim lngEckig As Long
    Dim lngArgNr As Long
    Dim lngTMP1 As Long
    If lngNummer < 1 Then Exit Function
    lngStart = InStr(1, strFormel, "(") + 1
    If lngStart = 1 Then Exit Function
    lngEbene = 1
    lngArgNr = 1
    lngTMP1 = lngStart
    Do While lngTMP1 <= Len(strFormel)
        strZeichen = Mid$(strFormel, lngTMP1, 1)
        If strZeichen = """" Then
            If blnInText And Mid$(strFormel, lngTMP1 + 1, 1) = """" Then
                lngTMP1 = lngTMP1 + 1
            Else
                blnInText = Not blnInText
            End If
        ElseIf Not blnInText Then
            Select Case strZeichen
                Case "["
                    lngEckig = lngEckig + 1
                Case "]"
                    lngEckig = lngEckig - 1
                Case "{"
                    lngGeschweift = lngGeschweift + 1
                Case "}"
                    lngGeschweift = lngGeschweift - 1
            End Select
            If lngEckig = 0 And lngGeschweift = 0 Then
                Select Case strZeichen
                    Case "("
                        lngEbene = lngEbene + 1
                    Case ")"
                        lngEbene = lngEbene - 1
                        If lngEbene = 0 Then
                            If lngArgNr = lngNummer Then
                                GetArgument = Trim$( _
                                    Mid$(strFormel, lngStart, lngTMP1 - lngStart))
                            End If
                            Exit Function
                        End If
                    Case ","
                        If lngEbene = 1 Then
                            If lngArgNr = lngNummer Then
                                GetArgument = Trim$( _
                                    Mid$(strFormel, lngStart, lngTMP1 - lngStart))
                                Exit Function
                            End If
                            lngArgNr = lngArgNr + 1
                            lngStart = lngTMP1 + 1
                        End If
                End Select
            End If
        End If
        lngTMP1 = lngTMP1 + 1
    Loop
End Function
' ----------------------------------------------------------------------
' Öffentliche Tabellenblattfunktion; liefert einen Einzelwert oder eine
' zweidimensionale Matrix in der Form des Zellbereichs.
' ----------------------------------------------------------------------
Public Function pattern(ByVal rngZellen As Range) As Variant
    Dim varErgebnis() As Variant
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Application.Volatile
    If rngZellen.CountLarge = 1 Then
        pattern = PatternEinzel(rngZellen)
        Exit Function
    End If
    ReDim varErgebnis(1 To rngZellen.Rows.Count, 1 To rngZellen.Columns.Count)
    For lngTMP1 = 1 To rngZellen.Rows.Count
        For lngTMP2 = 1 To rngZellen.Columns.Count
            varErgebnis(lngTMP1, lngTMP2) = PatternEinzel(rngZellen.Cells(lngTMP1, lngTMP2))
        Next lngTMP2
    Next lngTMP1
    pattern = varErgebnis
End Function
' ----------------------------------------------------------------------
' Extrahiert das zweite Argument einer RegEx-Funktion; sonst wird ein
' Textwert der Zelle übernommen.
' ----------------------------------------------------------------------
Private Function PatternEinzel(ByVal rngZelle As Range) As Variant
    Dim strFunktionsname As String
    Dim strArgument As String
    Dim strFormel As String
    Dim varWert As Variant
    Dim lngTMP1 As Long
    PatternEinzel = CVErr(xlErrValue)
    If rngZelle.CountLarge <> 1 Then Exit Function
    varWert = rngZelle.Value2
    'Direkt eingegebenes Pattern
    If Not rngZelle.HasFormula Then
        If VarType(varWert) = vbString Then
            PatternEinzel = varWert
        End If
        Exit Function
    End If
    strFormel = rngZelle.Formula2
    lngTMP1 = InStr(1, strFormel, "(")
    If lngTMP1 > 2 Then
        strFunktionsname = UCase$(Mid$(strFormel, 2, lngTMP1 - 2))
        strFunktionsname = Replace(strFunktionsname, "_XLFN.", "")
        If Left$(strFunktionsname, 1) = "@" Then
            strFunktionsname = Mid$(strFunktionsname, 2)
        End If
        Select Case strFunktionsname
            Case "REGEXEXTRACT", "REGEXTEST", "REGEXREPLACE"
                strArgument = GetArgument(strFormel, 2)
                If Len(strArgument) > 0 Then
                    PatternEinzel = WertePatternArgumentAus(rngZelle, strArgument)
                End If
                Exit Function
        End Select
    End If
    'Durch eine sonstige strFormel erzeugtes Pattern
    If VarType(varWert) = vbString Then
        PatternEinzel = varWert
    End If
End Function
'Excel-Auswertung lokal absichern; keine Dialoge aus einer UDF.
' ----------------------------------------------------------------------
' Wertet das Argument im Kontext des Tabellenblatts aus; Laufzeitfehler
' werden als Excel-Fehlerwert zurückgegeben.
' ----------------------------------------------------------------------
Private Function WertePatternArgumentAus(ByVal rngZelle As Range, ByVal strArgument As String) As Variant
    WertePatternArgumentAus = CVErr(xlErrValue)
    On Error Resume Next
    WertePatternArgumentAus = rngZelle.Parent.Evaluate(strArgument)
    If Err.Number <> 0 Then
        WertePatternArgumentAus = CVErr(xlErrValue)
        Err.Clear
    End If
    On Error GoTo 0
End Function

' modToken
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' --------------------------------------------------------------------------
' Lexikongestützte Tokenisierung und strukturelle Analyse von PCRE2-Pattern.
' Kein Matching und kein Ersatz für die PCRE2-Kompilierung.
' --------------------------------------------------------------------------
    Private Const TOKEN_SPALTEN As Long = 4
    Private Const PARSER_SPALTEN As Long = 18
    Private Enum RegExModifikator
        rmKeiner = 0
        rmI = 1
        rmM = 2
        rmS = 4
        rmX = 8
        rmXX = 16
        rmU = 32
        rmJ = 64
        rmN = 128
        rmR = 256
    End Enum
' ----------------------------------------------------------------------
' Prüft eine Modifikatorfolge und übernimmt die neue Maske nur bei
' erfolgreicher Auswertung.
' ----------------------------------------------------------------------
Private Function AktualisiereModifikatoren( _
    ByVal strToken As String, _
    ByRef lngModifikatoren As Long) As Boolean
    Dim strInhalt As String
    Dim strZeichen As String
    Dim lngMaske As Long
    Dim lngNeu As Long
    Dim lngTMP1 As Long
    Dim blnDeaktivieren As Boolean
    Dim blnMinusVorhanden As Boolean
    If Left$(strToken, 2) <> "(?" Then Exit Function
    If Len(strToken) < 4 Then Exit Function
    If Right$(strToken, 1) <> ")" And Right$(strToken, 1) <> ":" Then Exit Function
    strInhalt = Mid$(strToken, 3, Len(strToken) - 3)
    If Len(strInhalt) = 0 Then Exit Function
    lngNeu = lngModifikatoren
    lngTMP1 = 1
    Do While lngTMP1 <= Len(strInhalt)
        strZeichen = Mid$(strInhalt, lngTMP1, 1)
        Select Case strZeichen
            Case "^"
                If lngTMP1 <> 1 Then Exit Function
                lngNeu = lngNeu And Not (rmI Or rmM Or rmS Or rmN Or rmX Or rmXX)
                blnDeaktivieren = False
            Case "-"
                If blnMinusVorhanden Then Exit Function
                If Left$(strInhalt, 1) = "^" Then Exit Function
                blnMinusVorhanden = True
                blnDeaktivieren = True
            Case Else
                If strZeichen = "x" Then
                    If Mid$(strInhalt, lngTMP1, 2) = "xx" Then
                        strZeichen = "xx"
                        lngTMP1 = lngTMP1 + 1
                    End If
                End If
                lngMaske = GetModifikatorMaske(strZeichen)
                If lngMaske = 0 Then Exit Function
                If blnDeaktivieren Then
                    If strZeichen = "x" Or strZeichen = "xx" Then
                        lngMaske = rmX Or rmXX
                    End If
                    lngNeu = lngNeu And Not lngMaske
                Else
                    lngNeu = lngNeu Or lngMaske
                End If
        End Select
        lngTMP1 = lngTMP1 + 1
    Loop
    lngModifikatoren = lngNeu
    AktualisiereModifikatoren = True
End Function
' ----------------------------------------------------------------------
' Verwaltet die Modifikatormaske und den Gruppenstapel während der
' Tokenisierung; Klassen und Quotierung bleiben geschützt.
' ----------------------------------------------------------------------
Private Sub AktualisiereTokenizerModifikatoren( _
    ByVal strToken As String, _
    ByVal strKategorie As String, _
    ByVal blnInKlasse As Boolean, _
    ByVal blnQuotiert As Boolean, _
    ByRef lngModifikatoren As Long, _
    ByRef lngGruppenTiefe As Long, _
    ByRef alngStapelModifikatoren() As Long)
    If blnInKlasse Or blnQuotiert Then Exit Sub
    Select Case strKategorie
        Case "Literal", "Unbekannt", "Ignoriert", "Kommentar"
            Exit Sub
        Case "Fehler"
            If Not IstFehlerhafteGruppenbedingung(strToken, strKategorie) Then Exit Sub
    End Select
    If IstGruppenanfang(strToken, strKategorie) Then
        lngGruppenTiefe = lngGruppenTiefe + 1
        alngStapelModifikatoren(lngGruppenTiefe) = lngModifikatoren
        AktualisiereModifikatoren strToken, lngModifikatoren
    ElseIf strToken = ")" Then
        If lngGruppenTiefe > 0 Then
            lngModifikatoren = alngStapelModifikatoren(lngGruppenTiefe)
            lngGruppenTiefe = lngGruppenTiefe - 1
        End If
    Else
        AktualisiereModifikatoren strToken, lngModifikatoren
    End If
End Sub
' ----------------------------------------------------------------------
' Registriert Gruppen und löst Rückreferenzen sowie Unterprogrammaufrufe in
' einem nachgelagerten Durchlauf auf.
' ----------------------------------------------------------------------
Private Sub AnalysiereReferenzen( _
    ByRef avarErgebnis() As Variant, _
    ByRef alngNummernstand() As Long)
    Dim objNachNummer As Object
    Dim objNachName As Object
    Dim colZeilen As Collection
    Dim colNamenszeilen As Collection
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim varGruppenzeile As Variant
    Dim varNamenszeile As Variant
    Dim strToken As String
    Dim strKategorie As String
    Dim strInhalt As String
    Dim strNummer As String
    Dim strName As String
    Dim strReferenztyp As String
    Dim lngZielnummer As Long
    Dim strZielgruppen As String
    Dim strZielpositionen As String
    Dim blnUnterprogramm As Boolean
    Dim blnNumerisch As Boolean
    Dim blnRelativ As Boolean
    Dim blnGesamtpattern As Boolean
    lngTMP2 = UBound(avarErgebnis, 1)
    avarErgebnis(2, 11) = "Referenztyp"
    avarErgebnis(2, 12) = "Zielgruppe"
    avarErgebnis(2, 13) = "Zielposition"
    avarErgebnis(2, 14) = "Interpretation"
    avarErgebnis(2, 15) = "Codepoint"
    avarErgebnis(2, 16) = "Literaler Rest"
    Set objNachNummer = CreateObject("Scripting.Dictionary")
    Set objNachName = CreateObject("Scripting.Dictionary")
    objNachNummer.CompareMode = vbBinaryCompare
    objNachName.CompareMode = vbBinaryCompare
    '========================================
    'Gruppenverzeichnisse aufbauen
    '========================================
    For lngTMP1 = 3 To lngTMP2
        'Nur öffnende Erfassungsgruppen registrieren
        If Len(CStr(avarErgebnis(lngTMP1, 9))) > 0 And Left$(CStr(avarErgebnis(lngTMP1, 2)), 1) = "(" Then
            strNummer = CStr(avarErgebnis(lngTMP1, 9))
            strName = CStr(avarErgebnis(lngTMP1, 10))
            RegistriereGruppenzeile objNachNummer, strNummer, lngTMP1
            If Len(strName) > 0 Then
                RegistriereGruppenzeile objNachName, strName, lngTMP1
            End If
        End If
    Next lngTMP1
    '========================================
    'Referenzen auflösen
    '========================================
    For lngTMP1 = 3 To lngTMP2
        strToken = CStr(avarErgebnis(lngTMP1, 2))
        strKategorie = CStr(avarErgebnis(lngTMP1, 3))
        If Not AufloesenNumerischeEscapeSequenz(avarErgebnis, lngTMP1, alngNummernstand(lngTMP1)) Then
            Select Case strKategorie
            Case "Rückreferenz", "Unterprogrammaufruf", "Rekursion", "Mehrdeutig"
                If GetReferenzInfo(strToken, strInhalt, blnUnterprogramm, blnNumerisch, blnRelativ, blnGesamtpattern) Then
                    Set colZeilen = Nothing
                    strZielgruppen = vbNullString
                    strZielpositionen = vbNullString
                    strReferenztyp = vbNullString
                    If blnGesamtpattern Then
                        strReferenztyp = "Gesamtrekursion"
                        strZielgruppen = "0"
                        strZielpositionen = "1"
                    Else
                        'Referenztyp bestimmen
                        If blnNumerisch Then
                            If blnRelativ Then
                                strReferenztyp = "Relativ"
                            Else
                                strReferenztyp = "Absolut"
                            End If
                        Else
                            strReferenztyp = "Benannt"
                        End If
                        If blnUnterprogramm Then
                            Select Case strReferenztyp
                                Case "Relativ"
                                    strReferenztyp = "Relativer Unterprogrammaufruf"
                                Case "Absolut"
                                    strReferenztyp = "Absoluter Unterprogrammaufruf"
                                Case "Benannt"
                                    strReferenztyp = "Benannter Unterprogrammaufruf"
                            End Select
                        Else
                            Select Case strReferenztyp
                                Case "Relativ"
                                    strReferenztyp = "Relative Rückreferenz"
                                Case "Absolut"
                                    strReferenztyp = "Absolute Rückreferenz"
                                Case "Benannt"
                                    strReferenztyp = "Benannte Rückreferenz"
                            End Select
                        End If
                        'Numerische Referenz auflösen
                        If blnNumerisch Then
                            If GetZielnummer(strInhalt, blnRelativ, alngNummernstand(lngTMP1), lngZielnummer) Then
                                strNummer = CStr(lngZielnummer)
                                If objNachNummer.Exists(strNummer) Then
                                    Set colZeilen = objNachNummer(strNummer)
                                Else
                                    DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Gruppe " & strNummer & " ist nicht definiert."
                                End If
                            Else
                                DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Ungültige numerische " & "Gruppenreferenz: " & strInhalt
                            End If
                        Else
                            'Benannte Referenz auflösen
                            If objNachName.Exists(strInhalt) Then
                                Set colNamenszeilen = objNachName(strInhalt)
                                'Alle Positionen der zugehörigen
                                'Gruppennummern berücksichtigen
                                Set colZeilen = New Collection
                                For Each varNamenszeile In colNamenszeilen
                                    strNummer = CStr(avarErgebnis(varNamenszeile, 9))
                                    For Each varGruppenzeile In objNachNummer(strNummer)
                                        colZeilen.Add varGruppenzeile
                                    Next varGruppenzeile
                                Next varNamenszeile
                            Else
                                DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Der Gruppenname '" & strInhalt & "' ist nicht definiert."
                            End If
                        End If
                        'Zielinformationen zusammenstellen
                        If Not colZeilen Is Nothing Then
                            For Each varGruppenzeile In colZeilen
                                ListeErgaenzen strZielgruppen, CStr(avarErgebnis(varGruppenzeile, 9))
                                ListeErgaenzen strZielpositionen, CStr(avarErgebnis(varGruppenzeile, 1))
                                'Unterprogrammaufrufe verwenden
                                'die erste passende Definition
                                If blnUnterprogramm Then Exit For
                            Next varGruppenzeile
                        End If
                    End If
                    avarErgebnis(lngTMP1, 11) = strReferenztyp
                    avarErgebnis(lngTMP1, 12) = Replace(strZielgruppen, ";", "; ")
                    avarErgebnis(lngTMP1, 13) = Replace(strZielpositionen, ";", "; ")
                Else
                    DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Referenz konnte nicht zerlegt werden."
                End If
            End Select
        End If
    Next lngTMP1
End Sub
' ----------------------------------------------------------------------
' Entscheidet anhand des bisherigen Gruppenstands über die Interpretation
' numerischer Escape-Folgen.
' ----------------------------------------------------------------------
Private Function AufloesenNumerischeEscapeSequenz( _
    ByRef avarErgebnis() As Variant, _
    ByVal lngZeile As Long, _
    ByVal lngNummernstand As Long) As Boolean
    Dim strToken As String
    Dim strKategorie As String
    Dim strZiffernfolge As String
    Dim strOktalTeil As String
    Dim strLiteralerRest As String
    Dim lngCodepoint As Long
    strToken = CStr(avarErgebnis(lngZeile, 2))
    strKategorie = CStr(avarErgebnis(lngZeile, 3))
    'Nur relevante Tokenkategorien berücksichtigen
    Select Case strKategorie
        Case "Mehrdeutig", "Rückreferenz"
        Case Else
            Exit Function
    End Select
    If Not IstDirekteNumerischeReferenz(strToken) Then
        Exit Function
    End If
    strZiffernfolge = Mid$(strToken, 2)
    'Einstellige Referenzen bleiben Rückreferenzen
    If Len(strZiffernfolge) = 1 Then
        avarErgebnis(lngZeile, 14) = "Numerische Rückreferenz"
        Exit Function
    End If
    'Prüfen, ob die Gruppennummer bereits vergeben wurde
    If VergleicheGanzzahlen(strZiffernfolge, CStr(lngNummernstand)) <= 0 Then
        avarErgebnis(lngZeile, 14) = "Numerische Rückreferenz"
        'Weitere Verarbeitung durch P4
        Exit Function
    End If
    'Keine vorherige Gruppe:
    'Oktale Interpretation versuchen
    If ZerlegeOktalfolge(strZiffernfolge, strOktalTeil, lngCodepoint, strLiteralerRest) Then
        If Len(strLiteralerRest) = 0 Then
            avarErgebnis(lngZeile, 14) = "Oktaler Zeichencode"
        Else
            avarErgebnis(lngZeile, 14) = "Oktaler Zeichencode mit literalem Rest"
        End If
        avarErgebnis(lngZeile, 15) = UnicodeHex(lngCodepoint)
        avarErgebnis(lngZeile, 16) = strLiteralerRest
    Else
        avarErgebnis(lngZeile, 14) = "Ungültige numerische Escape-Sequenz"
        DiagnoseErgaenzen avarErgebnis(lngZeile, 7), "Gruppe " & strZiffernfolge & " wurde an dieser Stelle noch nicht definiert. " & "Eine oktale Interpretation ist nicht möglich."
    End If
    'Token wurde abschließend durch P5 behandelt
    AufloesenNumerischeEscapeSequenz = True
End Function
' ----------------------------------------------------------------------
' Wandelt einen Codepoint in eine VBA-Zeichenfolge um, bei Bedarf als
' Surrogatpaar.
' ----------------------------------------------------------------------
Private Function CodepointToString( _
    ByVal lngCodepoint As Long) As String
    Dim lngHighSurrogate As Long
    Dim lngLowSurrogate As Long
    If lngCodepoint < 0 Or lngCodepoint > &H10FFFF Then Exit Function
    If lngCodepoint >= &HD800& And lngCodepoint <= &HDFFF& Then
        Exit Function
    End If
    If lngCodepoint <= &HFFFF& Then
        CodepointToString = ChrW(lngCodepoint)
    Else
        lngCodepoint = lngCodepoint - &H10000
        lngHighSurrogate = &HD800& + (lngCodepoint \ &H400)
        lngLowSurrogate = &HDC00& + (lngCodepoint Mod &H400)
        CodepointToString = ChrW(lngHighSurrogate) & ChrW(lngLowSurrogate)
    End If
End Function
' ----------------------------------------------------------------------
' Dekodiert eine numerische Codepoint-Angabe.
' ----------------------------------------------------------------------
Private Function DecodeCodepoint( _
    ByVal strInhalt As String, _
    ByVal lngBasis As Long, _
    ByRef lngCodepoint As Long) As Boolean
    Dim lngTMP1 As Long
    Dim lngZiffer As Long
    Dim strZeichen As String
    Const MaxCodepoint As Long = &H10FFFF
    lngCodepoint = 0
    If Len(strInhalt) = 0 Then Exit Function
    If lngBasis <> 8 And lngBasis <> 16 Then Exit Function
    For lngTMP1 = 1 To Len(strInhalt)
        strZeichen = UCase$(Mid$(strInhalt, lngTMP1, 1))
        lngZiffer = InStr(1, "0123456789ABCDEF", strZeichen, vbBinaryCompare) - 1
        If lngZiffer < 0 Or lngZiffer >= lngBasis Then Exit Function
        'Wertebereich vor der Multiplikation prüfen
        If lngCodepoint > (MaxCodepoint - lngZiffer) \ lngBasis Then
            Exit Function
        End If
        lngCodepoint = lngCodepoint * lngBasis + lngZiffer
    Next lngTMP1
    DecodeCodepoint = True
End Function
' ----------------------------------------------------------------------
' Ergänzt eine vorhandene Diagnose, ohne sie zu überschreiben.
' ----------------------------------------------------------------------
Private Sub DiagnoseErgaenzen( _
    ByRef varZiel As Variant, _
    ByVal strMeldung As String)
    If IsEmpty(varZiel) Then
        varZiel = strMeldung
    ElseIf Len(CStr(varZiel)) = 0 Then
        varZiel = strMeldung
    Else
        varZiel = CStr(varZiel) & " | " & strMeldung
    End If
End Sub
' ----------------------------------------------------------------------
' Beschreibt die Wirkung eines Tokens unter aktiven Modifikatoren; feste und
' possessive Quantifizierer werden unterschieden.
' ----------------------------------------------------------------------
Private Function EffektiveInterpretation( _
    ByVal strToken As String, ByVal strKategorie As String, _
    ByVal lngModifikatoren As Long, ByVal strZeilenende As String, _
    ByVal blnInKlasse As Boolean) As String
    Dim lngBasisEnde As Long
    Dim strZusatz As String
    Dim blnGierig As Boolean
    Dim astrTeile() As String
    Dim strUntergrenze As String, strObergrenze As String
    Dim blnExakt As Boolean
    If blnInKlasse Then Exit Function
    Select Case strKategorie
        Case "Quantifizierer"
            If Left$(strToken, 1) = "{" Then
                lngBasisEnde = InStr(1, strToken, "}")
            Else
                lngBasisEnde = 1
            End If
            If lngBasisEnde = 0 Then Exit Function
            'Der Tokenizer nimmt Zwischenraum nur mit einem Zusatz auf.
            If Len(strToken) > lngBasisEnde Then strZusatz = Right$(strToken, 1)
            If Left$(strToken, 1) = "{" Then
                astrTeile = Split(Mid$(strToken, 2, lngBasisEnde - 2), ",")
                If UBound(astrTeile) = 0 Then
                    blnExakt = True
                ElseIf UBound(astrTeile) = 1 Then
                    strUntergrenze = Trim$(Replace(astrTeile(0), vbTab, " "))
                    strObergrenze = Trim$(Replace(astrTeile(1), vbTab, " "))
                    If Len(strUntergrenze) = 0 Then strUntergrenze = "0"
                    If Len(strObergrenze) > 0 Then
                        blnExakt = (VergleicheGanzzahlen(strUntergrenze, strObergrenze) = 0)
                    End If
                End If
            End If
            If strZusatz = "+" Then
                EffektiveInterpretation = "Possessiv (kein Backtracking der Wiederholungen)."
            ElseIf blnExakt Then
                EffektiveInterpretation = "Feste Wiederholungsanzahl; Gierigkeit ohne Einfluss auf die Anzahl."
            Else
                blnGierig = Not ModifikatorAktiv(lngModifikatoren, rmU)
                If strZusatz = "?" Then blnGierig = Not blnGierig
                If blnGierig Then
                    EffektiveInterpretation = "Gierig (greedy)."
                Else
                    EffektiveInterpretation = "Nicht gierig (lazy)."
                End If
            End If
        Case "Anker"
            Select Case strToken
                Case "^"
                    EffektiveInterpretation = "Textanfang."
                    If ModifikatorAktiv(lngModifikatoren, rmM) Then
                        EffektiveInterpretation = "Textanfang oder nach einem Zeilenumbruch (" & strZeilenende & "); nicht am Textende nach abschließendem Umbruch."
                    End If
                Case "$"
                    EffektiveInterpretation = "Textende oder vor abschließendem Zeilenumbruch (" & strZeilenende & ")."
                    If ModifikatorAktiv(lngModifikatoren, rmM) Then
                        EffektiveInterpretation = "Textende oder vor jedem Zeilenumbruch (" & strZeilenende & ")."
                    End If
                Case "\A": EffektiveInterpretation = "Absoluter Textanfang."
                Case "\Z": EffektiveInterpretation = "Textende oder vor abschließendem Zeilenumbruch (" & strZeilenende & ")."
                Case "\z": EffektiveInterpretation = "Absolutes Textende."
                Case "\G": EffektiveInterpretation = "Startoffset des aktuellen Suchaufrufs."
            End Select
        Case "Zeichenklasse"
            If strToken = "." Then
                If ModifikatorAktiv(lngModifikatoren, rmS) Then
                    EffektiveInterpretation = "Ein beliebiges Zeichen, auch Zeilenumbruch (DOTALL)."
                Else
                    EffektiveInterpretation = "Ein Zeichen außer Zeilenumbruch (" & strZeilenende & ")."
                End If
            End If
    End Select
End Function
' ----------------------------------------------------------------------
' Indexiert Lexikonzeilen nach dem ersten Zeichen; binärer Vergleich und
' ursprüngliche Reihenfolge bleiben erhalten.
' ----------------------------------------------------------------------
Private Function ErstelleLexikonIndex(ByRef varLexikon As Variant) As Object
    Dim objIndex As Object
    Dim colZeilen As Collection
    Dim lngTMP1 As Long
    Dim strSchluessel As String
    Set objIndex = CreateObject("Scripting.Dictionary")
    objIndex.CompareMode = vbBinaryCompare
    For lngTMP1 = 1 To UBound(varLexikon, 1)
        strSchluessel = Left$(CStr(varLexikon(lngTMP1, 1)), 1)
        If Len(strSchluessel) > 0 Then
            If objIndex.Exists(strSchluessel) Then
                Set colZeilen = objIndex(strSchluessel)
            Else
                Set colZeilen = New Collection
                objIndex.Add strSchluessel, colZeilen
            End If
            colZeilen.Add lngTMP1
        End If
    Next lngTMP1
    Set ErstelleLexikonIndex = objIndex
End Function
' ----------------------------------------------------------------------
' Ermittelt eine mögliche Grenze eines Zeichenbereichs und deren Codepoint.
' ----------------------------------------------------------------------
Private Function GetBereichsgrenze( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef lngCodepoint As Long) As Boolean
    Dim strZeichen As String
    Dim strFolgezeichen As String
    Dim strInhalt As String
    Dim lngBasis As Long
    Dim lngEnde As Long
    Dim lngTMP1 As Long
    Dim lngWert As Long
    Dim lngHighSurrogate As Long
    Dim lngLowSurrogate As Long
    Dim strPosixKategorie As String
    Dim strPosixErklaerung As String
    strToken = vbNullString
    lngCodepoint = -1
    strZeichen = Mid$(strAusdruck, lngPos, 1)
    If Len(strZeichen) = 0 Then Exit Function
    Select Case strZeichen
        Case "]"
            Exit Function
        Case "["
        If GetPosixToken(strAusdruck, lngPos, strToken, strPosixKategorie, strPosixErklaerung) Then
            lngCodepoint = -1
            GetBereichsgrenze = True
        Else
            strToken = "["
            lngCodepoint = 91
            GetBereichsgrenze = True
        End If
        Exit Function
        Case "\"
            strFolgezeichen = Mid$(strAusdruck, lngPos + 1, 1)
            Select Case strFolgezeichen
                Case "x", "o"
                    If strFolgezeichen = "x" Then
                        lngBasis = 16
                    Else
                        lngBasis = 8
                    End If
                    If Mid$(strAusdruck, lngPos + 2, 1) = "{" Then
                        lngEnde = InStr(lngPos + 3, strAusdruck, "}", vbBinaryCompare)
                        If lngEnde = 0 Then Exit Function
                        strInhalt = Mid$(strAusdruck, lngPos + 3, lngEnde - lngPos - 3)
                        strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
                    ElseIf strFolgezeichen = "x" Then
                        'Maximal zwei hexadezimale Ziffern
                        For lngTMP1 = lngPos + 2 To lngPos + 3
                            strZeichen = Mid$(strAusdruck, lngTMP1, 1)
                            If Len(strZeichen) = 0 Then Exit For
                            If Not UCase$(strZeichen) Like "[0-9A-F]" Then Exit For
                            strInhalt = strInhalt & strZeichen
                        Next lngTMP1
                        strToken = "\x" & strInhalt
                    Else
                        Exit Function
                    End If
                Case "8", "9"
                    lngCodepoint = AscW(strFolgezeichen)
                    strToken = "\" & strFolgezeichen
                Case "0" To "7"
                    lngBasis = 8
                    For lngTMP1 = lngPos + 1 To lngPos + 3
                        strZeichen = Mid$(strAusdruck, lngTMP1, 1)
                        If Len(strZeichen) = 0 Then Exit For
                        If Not strZeichen Like "[0-7]" Then Exit For
                        strInhalt = strInhalt & strZeichen
                    Next lngTMP1
                    strToken = "\" & strInhalt
                Case "a", "b", "e", "f", "n", "r", "t"
                    Select Case strFolgezeichen
                        Case "a": lngCodepoint = 7
                        Case "b": lngCodepoint = 8
                        Case "e": lngCodepoint = 27
                        Case "f": lngCodepoint = 12
                        Case "n": lngCodepoint = 10
                        Case "r": lngCodepoint = 13
                        Case "t": lngCodepoint = 9
                    End Select
                    strToken = "\" & strFolgezeichen
                Case "c"
                    strZeichen = Mid$(strAusdruck, lngPos + 2, 1)
                    If Len(strZeichen) = 0 Then Exit Function
                    lngWert = AscW(strZeichen) And &HFFFF&
                    If lngWert < 32 Or lngWert > 126 Then Exit Function
                    lngCodepoint = AscW(UCase$(strZeichen)) Xor 64
                    strToken = Mid$(strAusdruck, lngPos, 3)
                Case "d", "D", "s", "S", "w", "W", "h", "H", "v", "V"
                    'Zeichenmenge statt Einzelzeichen
                    strToken = "\" & strFolgezeichen
                Case "p", "P"
                    'Unicode-Eigenschaft
                    If Mid$(strAusdruck, lngPos + 2, 1) = "{" Then
                        lngEnde = InStr(lngPos + 3, strAusdruck, "}", vbBinaryCompare)
                        If lngEnde = 0 Then Exit Function
                        strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
                    Else
                        strZeichen = Mid$(strAusdruck, lngPos + 2, 1)
                        If Len(strZeichen) = 0 Then Exit Function
                        strToken = Mid$(strAusdruck, lngPos, 3)
                    End If
                Case Else
                    If Len(strFolgezeichen) = 0 Then Exit Function
                    'Unbekannte Buchstaben- und Ziffern-Escapes
                    'nicht als Literale interpretieren
                    If strFolgezeichen Like "[A-Za-z0-9]" Then
                        Exit Function
                    End If
                    lngCodepoint = AscW(strFolgezeichen) And &HFFFF&
                    strToken = "\" & strFolgezeichen
            End Select
        Case Else
            lngCodepoint = AscW(strZeichen) And &HFFFF&
            strToken = strZeichen
            'UTF-16-Surrogatpaar erkennen
            If lngCodepoint >= &HD800& And lngCodepoint <= &HDBFF& Then
                strFolgezeichen = Mid$(strAusdruck, lngPos + 1, 1)
                If Len(strFolgezeichen) = 0 Then Exit Function
                lngHighSurrogate = lngCodepoint
                lngLowSurrogate = AscW(strFolgezeichen) And &HFFFF&
                If lngLowSurrogate < &HDC00& Or lngLowSurrogate > &HDFFF& Then Exit Function
                lngCodepoint = &H10000 + (lngHighSurrogate - &HD800&) * 1024 + (lngLowSurrogate - &HDC00&)
                strToken = strZeichen & strFolgezeichen
            ElseIf lngCodepoint >= &HDC00& And lngCodepoint <= &HDFFF& Then
                Exit Function
            End If
    End Select
    'Numerische Zeichencodes umrechnen
    If lngBasis > 0 Then
        If Len(strInhalt) = 0 Then Exit Function
        lngCodepoint = 0
        For lngTMP1 = 1 To Len(strInhalt)
            strZeichen = UCase$(Mid$(strInhalt, lngTMP1, 1))
            lngWert = InStr(1, "0123456789ABCDEF", strZeichen, vbBinaryCompare) - 1
            If lngWert < 0 Or lngWert >= lngBasis Then Exit Function
            'Überlauf und ungültige Codepoints vermeiden
            If lngCodepoint > (&H10FFFF - lngWert) \ lngBasis Then
                Exit Function
            End If
            lngCodepoint = lngCodepoint * lngBasis + lngWert
        Next lngTMP1
        If lngCodepoint >= &HD800& And lngCodepoint <= &HDFFF& Then Exit Function
    End If
    GetBereichsgrenze = (Len(strToken) > 0)
End Function
' ----------------------------------------------------------------------
' Erkennt numerische und textuelle Callouts einschließlich ihrer
' Begrenzungszeichen.
' ----------------------------------------------------------------------
Private Function GetCalloutToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngTMP1 As Long
    Dim lngEnde As Long
    Dim strZeichen As String
    Dim lngNummer As Long
    Dim strNummerText As String
    Dim strCalloutText As String
    Dim strBegrenzer As String
    Dim strSchlusszeichen As String
    Dim blnAbgeschlossen As Boolean
    Dim strFehlertext As String
    If StrComp(Mid$(strAusdruck, lngPos, 3), "(?C", vbBinaryCompare) <> 0 Then Exit Function
    lngTMP1 = lngPos + 3
    strZeichen = Mid$(strAusdruck, lngTMP1, 1)
    strKategorie = "Callout"
    Select Case strZeichen
        Case ")"
            'Callout ohne Nummer
            lngEnde = lngTMP1
            strErklaerung = "Numerischer Callout mit Nummer 0."
        Case "0" To "9"
            'Numerischer Callout
            Do While lngTMP1 <= Len(strAusdruck)
                strZeichen = Mid$(strAusdruck, lngTMP1, 1)
                If Not strZeichen Like "[0-9]" Then Exit Do
                strNummerText = strNummerText & strZeichen
                'Überlauf bei sehr langen Zahlen vermeiden
                If lngNummer <= 255 Then
                    lngNummer = lngNummer * 10 + CLng(strZeichen)
                End If
                lngTMP1 = lngTMP1 + 1
            Loop
            If Mid$(strAusdruck, lngTMP1, 1) <> ")" Then
                strFehlertext = "Ungültiger oder unvollständiger " & "numerischer Callout."
            Else
                lngEnde = lngTMP1
                If lngNummer > 255 Then
                    strFehlertext = "Ungültige Callout-Nummer '" & strNummerText & "'. Zulässig sind 0 bis 255."
                Else
                    strErklaerung = "Numerischer Callout mit Nummer " & lngNummer & "."
                End If
            End If
        Case """", "'", "`", "^", "%", "#", "$", "{"
            'Textbasierter Callout
            strBegrenzer = strZeichen
            If strBegrenzer = "{" Then
                strSchlusszeichen = "}"
            Else
                strSchlusszeichen = strBegrenzer
            End If
            lngTMP1 = lngTMP1 + 1
            Do While lngTMP1 <= Len(strAusdruck)
                strZeichen = Mid$(strAusdruck, lngTMP1, 1)
                If strZeichen = strSchlusszeichen Then
                    If Mid$(strAusdruck, lngTMP1 + 1, 1) = strSchlusszeichen Then
                        'Verdoppeltes Begrenzungszeichen
                        strCalloutText = strCalloutText & strZeichen
                        lngTMP1 = lngTMP1 + 2
                    Else
                        blnAbgeschlossen = True
                        lngTMP1 = lngTMP1 + 1
                        Exit Do
                    End If
                Else
                    strCalloutText = strCalloutText & strZeichen
                    lngTMP1 = lngTMP1 + 1
                End If
            Loop
            If Not blnAbgeschlossen Then
                strFehlertext = "Unvollständiger textbasierter " & "Callout: Begrenzungszeichen fehlt."
            ElseIf Mid$(strAusdruck, lngTMP1, 1) <> ")" Then
                strFehlertext = "Ungültiger textbasierter Callout: " & "Schließende Klammer fehlt oder " & "unerwartete Zeichen vorhanden."
            Else
                lngEnde = lngTMP1
                If Len(strCalloutText) = 0 Then
                    strErklaerung = "Textbasierter Callout " & "mit leerem Text."
                Else
                    strErklaerung = "Textbasierter Callout mit Text: '" & strCalloutText & "'."
                End If
            End If
        Case Else
            strFehlertext = "Ungültiges oder fehlendes " & "Callout-Argument."
    End Select
    'Fehlerbehandlung
    If Len(strFehlertext) > 0 Then
        strKategorie = "Fehler"
        strErklaerung = strFehlertext
        If lngEnde = 0 Then
            lngEnde = InStr(lngTMP1, strAusdruck, ")", vbBinaryCompare)
            If lngEnde = 0 Then lngEnde = Len(strAusdruck)
        End If
    End If
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    GetCalloutToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt explizite RegEx-Kommentare der Form (?#...).
' ----------------------------------------------------------------------
Private Function GetCommentToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngEnde As Long
    Dim strInhalt As String
    If Mid$(strAusdruck, lngPos, 3) <> "(?#" Then Exit Function
    lngEnde = InStr(lngPos + 3, strAusdruck, ")", vbBinaryCompare)
    If lngEnde = 0 Then
        strToken = Mid$(strAusdruck, lngPos)
        strKategorie = "Fehler"
        strErklaerung = "Unvollständiger Kommentar: " & "Schließende Klammer fehlt."
    Else
        strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
        strInhalt = Mid$(strAusdruck, lngPos + 3, lngEnde - lngPos - 3)
        strKategorie = "Kommentar"
        If Len(strInhalt) = 0 Then
            strErklaerung = "Leerer Kommentar ohne Einfluss " & "auf die Mustersuche."
        Else
            strErklaerung = "Kommentar ohne Einfluss auf die " & "Mustersuche: " & strInhalt
        End If
    End If
    GetCommentToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt den Kopf einer bedingten Gruppe und prüft dessen Syntax.
' ----------------------------------------------------------------------
Private Function GetConditionalToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngStart As Long
    Dim lngEnde As Long
    Dim strInhalt As String
    Dim strGruppenname As String
    Dim blnGueltig As Boolean
    Dim blnBenannt As Boolean
    Dim blnRelativ As Boolean
    If Mid$(strAusdruck, lngPos, 3) <> "(?(" Then Exit Function
    lngStart = lngPos + 3
    'Assertions separat analysieren
    Select Case True
        Case Mid$(strAusdruck, lngStart, 2) = "?="
            strErklaerung = "Bedingte Gruppe mit positivem Lookahead."
        Case Mid$(strAusdruck, lngStart, 2) = "?!"
            strErklaerung = "Bedingte Gruppe mit negativem Lookahead."
        Case Mid$(strAusdruck, lngStart, 3) = "?<="
            strErklaerung = "Bedingte Gruppe mit positivem Lookbehind."
        Case Mid$(strAusdruck, lngStart, 3) = "?<!"
            strErklaerung = "Bedingte Gruppe mit negativem Lookbehind."
    End Select
    If Len(strErklaerung) > 0 Then
        strToken = "(?"
        strKategorie = "Bedingte Gruppe"
        GetConditionalToken = True
        Exit Function
    End If
    lngEnde = InStr(lngStart, strAusdruck, ")", vbBinaryCompare)
    If lngEnde = 0 Then
        strToken = Mid$(strAusdruck, lngPos)
        strKategorie = "Fehler"
        strErklaerung = "Unvollständige Gruppenbedingung: " & "Schließende Klammer fehlt."
        GetConditionalToken = True
        Exit Function
    End If
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    strInhalt = Mid$(strAusdruck, lngStart, lngEnde - lngStart)
    strKategorie = "Bedingte Gruppe"
    If Len(strInhalt) >= 2 Then
        If Left$(strInhalt, 1) = "<" And Right$(strInhalt, 1) = ">" Then
            blnBenannt = True
            strGruppenname = Mid$(strInhalt, 2, Len(strInhalt) - 2)
        ElseIf Left$(strInhalt, 1) = "'" And Right$(strInhalt, 1) = "'" Then
            blnBenannt = True
            strGruppenname = Mid$(strInhalt, 2, Len(strInhalt) - 2)
        End If
    End If
    If blnBenannt Then
        blnGueltig = GruppennameGueltig(strGruppenname)
        If blnGueltig Then
            strErklaerung = "Bedingung erfüllt, wenn die benannte " & "Gruppe '" & strGruppenname & "' einen Treffer erfasst hat."
        End If
    ElseIf StrComp(strInhalt, "DEFINE", vbBinaryCompare) = 0 Then
        blnGueltig = True
        strKategorie = "Unterprogrammdefinition"
        strErklaerung = "Definition von Unterprogrammen. " & "Der enthaltene Zweig wird bei der " & "normalen Mustersuche übersprungen."
    ElseIf StrComp(strInhalt, "R", vbBinaryCompare) = 0 Then
        blnGueltig = True
        strErklaerung = "Bedingung erfüllt, wenn ein rekursiver " & "Aufruf oder Unterprogrammaufruf aktiv ist."
    ElseIf StrComp(Left$(strInhalt, 2), "R&", vbBinaryCompare) = 0 Then
        strGruppenname = Mid$(strInhalt, 3)
        blnGueltig = GruppennameGueltig(strGruppenname)
        If blnGueltig Then
            strErklaerung = "Bedingung erfüllt, wenn der aktuelle " & "Rekursions- oder Unterprogrammaufruf " & "die Gruppe '" & strGruppenname & "' betrifft."
        End If
    ElseIf StrComp(Left$(strInhalt, 1), "R", vbBinaryCompare) = 0 And NurZiffern(Mid$(strInhalt, 2)) Then
        blnGueltig = True
        If Val(Mid$(strInhalt, 2)) = 0 Then
            strErklaerung = "Bedingung erfüllt, wenn das gesamte " & "Pattern rekursiv aufgerufen wurde."
        Else
            strErklaerung = "Bedingung erfüllt, wenn der aktuelle " & "Rekursions- oder Unterprogrammaufruf " & "die Gruppe " & Mid$(strInhalt, 2) & " betrifft."
        End If
    ElseIf NurZiffern(strInhalt) Then
        blnGueltig = (Val(strInhalt) > 0)
        If blnGueltig Then
            strErklaerung = "Bedingung erfüllt, wenn Gruppe " & strInhalt & " einen Treffer erfasst hat."
        End If
    ElseIf Left$(strInhalt, 1) = "+" Or Left$(strInhalt, 1) = "-" Then
        blnRelativ = NurZiffern(Mid$(strInhalt, 2))
        If blnRelativ Then
            blnGueltig = (Val(strInhalt) <> 0)
        End If
        If blnGueltig Then
            strErklaerung = "Bedingung erfüllt, wenn die Gruppe " & "mit dem relativen Gruppenoffset " & strInhalt & " einen Treffer erfasst hat."
        End If
    ElseIf GruppennameGueltig(strInhalt) Then
        blnGueltig = True
        strErklaerung = "Bedingung erfüllt, wenn die benannte " & "Gruppe '" & strInhalt & "' einen Treffer erfasst hat."
    End If
    If Not blnGueltig Then
        strKategorie = "Fehler"
        strErklaerung = "Ungültige Gruppenbedingung: '" & strInhalt & "'."
    End If
    GetConditionalToken = True
End Function
' ----------------------------------------------------------------------
' Verteilt die Erkennung variabler Token an spezialisierte Routinen; Kontext
' und Modifikatoren steuern die Auswahl.
' ----------------------------------------------------------------------
Private Function GetDynamicToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByVal blnInKlasse As Boolean, _
    ByVal blnQuotiert As Boolean, _
    ByVal lngModifikatoren As Long, _
    ByVal strZeilenende As String, _
    ByRef varUnicodeLexikon As Variant, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim strZeichen As String
    If blnQuotiert Then Exit Function
    If Mid$(strAusdruck, lngPos, 2) = "\E" Then
        strToken = "\E"
        strKategorie = "Ignoriert"
        strErklaerung = "Quotierungsende ohne aktive Quotierung; wird ignoriert."
        GetDynamicToken = True
        Exit Function
    End If
    If GetExtendedToken(strAusdruck, lngPos, blnInKlasse, blnQuotiert, lngModifikatoren, strZeilenende, strToken, strKategorie, strErklaerung) Then
        GetDynamicToken = True
        Exit Function
    End If
    strZeichen = Mid$(strAusdruck, lngPos, 1)
    If blnInKlasse Then
    'Zeichenbereiche zuerst prüfen
    If GetZeichenbereich(strAusdruck, lngPos, lngModifikatoren, strToken, strKategorie, strErklaerung) Then
        GetDynamicToken = True
        Exit Function
    End If
    'Eigenständige POSIX-Zeichenklassen
    If strZeichen = "[" Then
        If GetPosixToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
            GetDynamicToken = True
            Exit Function
        End If
    End If
End If
    If strZeichen = "\" Then
        'Oktale Zeichencodes
        If GetOctalToken(strAusdruck, lngPos, blnInKlasse, strToken, strKategorie, strErklaerung) Then
            GetDynamicToken = True
            Exit Function
        End If
        'Unicode-Eigenschaften
        If GetUnicodeToken(strAusdruck, lngPos, varUnicodeLexikon, strToken, strKategorie, strErklaerung) Then
            GetDynamicToken = True
            Exit Function
        End If
        'Zeichencodes
        If GetZeichencodeToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
            GetDynamicToken = True
            Exit Function
        End If
    End If
    If blnInKlasse Then Exit Function
    'Rückreferenzen und Unterprogrammaufrufe
    If strZeichen = "\" Or strZeichen = "(" Then
        If GetReferenceToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
            GetDynamicToken = True
            Exit Function
        End If
    End If
    Select Case strZeichen
        Case "{", "*", "+", "?"
            GetDynamicToken = GetQuantifizierer(strAusdruck, lngPos, lngModifikatoren, strZeilenende, strToken, strKategorie, strErklaerung)
        Case "("
            If GetVerbToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
                GetDynamicToken = True
                Exit Function
            End If
            If GetCalloutToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
                GetDynamicToken = True
                Exit Function
            End If
            If GetCommentToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
                GetDynamicToken = True
                Exit Function
            End If
            If GetGroupToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
                GetDynamicToken = True
                Exit Function
            End If
            If GetSubroutineToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
                GetDynamicToken = True
                Exit Function
            End If
            strErklaerung = vbNullString
            If GetConditionalToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung) Then
                GetDynamicToken = True
                Exit Function
            End If
            GetDynamicToken = GetModifierToken(strAusdruck, lngPos, strToken, strKategorie, strErklaerung)
    End Select
End Function
' ----------------------------------------------------------------------
' Erkennt ignorierten Leerraum und Kommentare abhängig von Modifikatoren und
' Kontext.
' ----------------------------------------------------------------------
Private Function GetExtendedToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByVal blnInKlasse As Boolean, _
    ByVal blnQuotiert As Boolean, _
    ByVal lngModifikatoren As Long, _
    ByVal strZeilenende As String, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim strZeichen As String
    Dim lngTMP1 As Long
    If blnQuotiert Then Exit Function
    If Not ModifikatorAktiv(lngModifikatoren, rmX) Then Exit Function
    strZeichen = Mid$(strAusdruck, lngPos, 1)
    'Ignorierter Leerraum
    If IstErweiterterLeerraum(strZeichen, blnInKlasse, lngModifikatoren) Then
        lngTMP1 = lngPos + 1
        Do While lngTMP1 <= Len(strAusdruck)
            strZeichen = Mid$(strAusdruck, lngTMP1, 1)
            If Not IstErweiterterLeerraum(strZeichen, blnInKlasse, lngModifikatoren) Then
                Exit Do
            End If
            lngTMP1 = lngTMP1 + 1
        Loop
        strToken = Mid$(strAusdruck, lngPos, lngTMP1 - lngPos)
        strKategorie = "Ignoriert"
        If blnInKlasse Then
            strErklaerung = "Ignorierter Leerraum innerhalb einer " & "Zeichenklasse (Modifikator xx)."
        Else
            strErklaerung = "Ignorierter Leerraum im erweiterten Modus."
        End If
        GetExtendedToken = True
        Exit Function
    End If
    'Zeilenkommentar außerhalb einer Zeichenklasse
    If Not blnInKlasse And strZeichen = "#" Then
        lngTMP1 = lngPos + 1
        Do While lngTMP1 <= Len(strAusdruck)
            strZeichen = Mid$(strAusdruck, lngTMP1, 1)
            If IstKommentarende(strAusdruck, lngTMP1, strZeilenende) Then
                If Not IstErweiterterLeerraum(strZeichen, False, lngModifikatoren) Then
                    lngTMP1 = lngTMP1 + 1
                End If
                Exit Do
            End If
            lngTMP1 = lngTMP1 + 1
        Loop
        strToken = Mid$(strAusdruck, lngPos, lngTMP1 - lngPos)
        strKategorie = "Kommentar"
        strErklaerung = "Zeilenkommentar im erweiterten Modus."
        GetExtendedToken = True
    End If
End Function
' ----------------------------------------------------------------------
' Erkennt benannte Gruppen und prüft ihre Namenssyntax.
' ----------------------------------------------------------------------
Private Function GetGroupToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngStart As Long
    Dim lngEnde As Long
    Dim strAbschluss As String
    Dim strGruppenname As String
    If Mid$(strAusdruck, lngPos, 4) = "(?<*" Then Exit Function
    If StrComp(Mid$(strAusdruck, lngPos, 4), "(?P<", vbBinaryCompare) = 0 Then
        lngStart = lngPos + 4
        strAbschluss = ">"
    ElseIf Mid$(strAusdruck, lngPos, 3) = "(?<" Then
        'Lookbehinds ausschließen
        Select Case Mid$(strAusdruck, lngPos + 3, 1)
            Case "=", "!"
                Exit Function
        End Select
        lngStart = lngPos + 3
        strAbschluss = ">"
    ElseIf Mid$(strAusdruck, lngPos, 3) = "(?'" Then
        lngStart = lngPos + 3
        strAbschluss = "'"
    Else
        Exit Function
    End If
    lngEnde = InStr(lngStart, strAusdruck, strAbschluss, vbBinaryCompare)
    If lngEnde = 0 Then
        strToken = Mid$(strAusdruck, lngPos)
        strKategorie = "Fehler"
        strErklaerung = "Benannte Erfassungsgruppe ohne " & "abschließendes Namensbegrenzungszeichen."
    Else
        strGruppenname = Mid$(strAusdruck, lngStart, lngEnde - lngStart)
        strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
        If GruppennameGueltig(strGruppenname) Then
            strKategorie = "Gruppe"
            strErklaerung = "Beginn einer benannten " & "Erfassungsgruppe mit dem Namen '" & strGruppenname & "'."
        Else
            strKategorie = "Fehler"
            strErklaerung = "Ungültiger Gruppenname: '" & strGruppenname & "'."
        End If
    End If
    GetGroupToken = True
End Function
' ----------------------------------------------------------------------
' Bestimmt Gruppentyp, Namen und Erfassungseigenschaft unter Berücksichtigung
' von n.
' ----------------------------------------------------------------------
Private Function GetGruppentyp( _
    ByVal strToken As String, _
    ByVal blnNoAutoCapture As Boolean, _
    ByRef strGruppenname As String, _
    ByRef blnErfassend As Boolean) As String
    strGruppenname = vbNullString
    blnErfassend = False
    Select Case strToken
        Case "("
            If blnNoAutoCapture Then
                GetGruppentyp = "Nichterfassungsgruppe"
            Else
                GetGruppentyp = "Erfassungsgruppe"
                blnErfassend = True
            End If
        Case "(?:"
            GetGruppentyp = "Nichterfassungsgruppe"
        Case "(?="
            GetGruppentyp = "Positiver Lookahead"
        Case "(?!"
            GetGruppentyp = "Negativer Lookahead"
        Case "(?<="
            GetGruppentyp = "Positiver Lookbehind"
        Case "(?<!"
            GetGruppentyp = "Negativer Lookbehind"
        Case "(?>", "(*atomic:"
            GetGruppentyp = "Atomare Gruppe"
        Case "(?|"
            GetGruppentyp = "Branch-Reset-Gruppe"
        Case "(?*", "(*napla:", "(*non_atomic_positive_lookahead:"
            GetGruppentyp = "Nichtatomarer positiver Lookahead"
        Case "(?<*", "(*naplb:", "(*non_atomic_positive_lookbehind:"
            GetGruppentyp = "Nichtatomarer positiver Lookbehind"
        Case "(*pla:", "(*positive_lookahead:"
            GetGruppentyp = "Positiver Lookahead"
        Case "(*nla:", "(*negative_lookahead:"
            GetGruppentyp = "Negativer Lookahead"
        Case "(*plb:", "(*positive_lookbehind:"
            GetGruppentyp = "Positiver Lookbehind"
        Case "(*nlb:", "(*negative_lookbehind:"
            GetGruppentyp = "Negativer Lookbehind"
        Case "(*sr:", "(*script_run:"
            GetGruppentyp = "Script-Run-Gruppe"
        Case "(*asr:", "(*atomic_script_run:"
            GetGruppentyp = "Atomare Script-Run-Gruppe"
        Case Else
            If Left$(strToken, 3) = "(?<" And Right$(strToken, 1) = ">" Then
                strGruppenname = Mid$(strToken, 4, Len(strToken) - 4)
                blnErfassend = True
            ElseIf Left$(strToken, 3) = "(?'" And Right$(strToken, 1) = "'" Then
                strGruppenname = Mid$(strToken, 4, Len(strToken) - 4)
                blnErfassend = True
            ElseIf Left$(strToken, 4) = "(?P<" And Right$(strToken, 1) = ">" Then
                strGruppenname = Mid$(strToken, 5, Len(strToken) - 5)
                blnErfassend = True
            ElseIf Left$(strToken, 3) = "(?(" Then
                GetGruppentyp = "Bedingte Gruppe"
            ElseIf Left$(strToken, 2) = "(?" And Right$(strToken, 1) = ":" Then
                GetGruppentyp = "Modifikatorgruppe"
            Else
                GetGruppentyp = "Sonstige Gruppe"
            End If
            If blnErfassend Then
                GetGruppentyp = "Benannte Erfassungsgruppe"
            End If
    End Select
End Function
' ----------------------------------------------------------------------
' Erkennt globale und lokale Modifikatorfolgen und prüft ihre Syntax.
' ----------------------------------------------------------------------
Private Function GetModifierToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngTMP1 As Long
    Dim strZeichen As String
    Dim strOptionText As String
    Dim strBeschreibung As String
    Dim blnAktivieren As Boolean
    Dim blnMinusGefunden As Boolean
    Dim blnReset As Boolean
    Dim lngAnzahl As Long
    If Mid$(strAusdruck, lngPos, 2) <> "(?" Then Exit Function
    lngTMP1 = lngPos + 2
    blnAktivieren = True
    'Optionen zurücksetzen
    If Mid$(strAusdruck, lngTMP1, 1) = "^" Then
        blnReset = True
        strBeschreibung = "Optionen i, m, s, x, xx, U und n " & "zurücksetzen. "
        lngTMP1 = lngTMP1 + 1
    End If
    Do While lngTMP1 <= Len(strAusdruck)
        strZeichen = Mid$(strAusdruck, lngTMP1, 1)
        Select Case strZeichen
            Case ")", ":"
                If lngAnzahl = 0 And Not blnReset And Not blnMinusGefunden Then Exit Function
                strToken = Mid$(strAusdruck, lngPos, lngTMP1 - lngPos + 1)
                strKategorie = "Modifikator"
                If lngAnzahl = 0 And blnMinusGefunden Then
                    strBeschreibung = "Keine Optionsänderung."
                End If
                If strZeichen = ":" Then
                    strErklaerung = "Lokal begrenzte Optionen: " & Trim$(strBeschreibung)
                Else
                    strErklaerung = "Optionsänderung: " & Trim$(strBeschreibung)
                End If
                GetModifierToken = True
                Exit Function
            Case "-"
                If blnMinusGefunden Or blnReset Then Exit Function
                blnMinusGefunden = True
                blnAktivieren = False
            Case "i", "m", "s", "x", "U", "J", "n"
                strOptionText = strZeichen
                'Erweiterten Modus xx berücksichtigen
                If strZeichen = "x" Then
                    If Mid$(strAusdruck, lngTMP1 + 1, 1) = "x" Then
                        strOptionText = "xx"
                        lngTMP1 = lngTMP1 + 1
                    End If
                End If
                strBeschreibung = strBeschreibung & ModifierErklaerung(strOptionText, blnAktivieren) & " "
                lngAnzahl = lngAnzahl + 1
            Case Else
                'Kein unterstützter Modifikator
                Exit Function
        End Select
        lngTMP1 = lngTMP1 + 1
    Loop
    'Erkannter, aber nicht abgeschlossener Modifikator
    If lngAnzahl > 0 Or blnReset Then
        strToken = Mid$(strAusdruck, lngPos)
        strKategorie = "Fehler"
        strErklaerung = "Unvollständiger Modifikator: Abschlusszeichen fehlt."
        GetModifierToken = True
    End If
End Function
' ----------------------------------------------------------------------
' Ordnet einem Modifikator seine Bitmaske zu.
' ----------------------------------------------------------------------
Private Function GetModifikatorMaske( _
    ByVal strZeichen As String) As Long
    Select Case strZeichen
        Case "i": GetModifikatorMaske = rmI
        Case "m": GetModifikatorMaske = rmM
        Case "s": GetModifikatorMaske = rmS
        Case "x": GetModifikatorMaske = rmX
        Case "xx": GetModifikatorMaske = rmX Or rmXX
        Case "U": GetModifikatorMaske = rmU
        Case "J": GetModifikatorMaske = rmJ
        Case "n": GetModifikatorMaske = rmN
        Case "r": GetModifikatorMaske = rmR
    End Select
End Function
' ----------------------------------------------------------------------
' Erkennt Oktal-Escapes unter Berücksichtigung des Klassenkontexts.
' ----------------------------------------------------------------------
Private Function GetOctalToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByVal blnInKlasse As Boolean, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngTMP1 As Long
    Dim strZeichen As String
    Dim strOktalText As String
    Dim lngCodepoint As Long
    Dim strDarstellung As String
    If Mid$(strAusdruck, lngPos, 1) <> "\" Then Exit Function
    strZeichen = Mid$(strAusdruck, lngPos + 1, 1)
    If Len(strZeichen) = 0 Then Exit Function
    If blnInKlasse Then
        If strZeichen = "8" Or strZeichen = "9" Then
            strToken = Mid$(strAusdruck, lngPos, 2)
            strKategorie = "Literal"
            strErklaerung = "Literale Ziffer " & strZeichen & " innerhalb einer Zeichenklasse."
            GetOctalToken = True
            Exit Function
        End If
        If Not strZeichen Like "[0-7]" Then Exit Function
    Else
        'Außerhalb von Zeichenklassen nur eindeutige Fälle
        If strZeichen <> "0" Then Exit Function
    End If
    'Maximal drei oktale Ziffern übernehmen
    For lngTMP1 = lngPos + 1 To lngPos + 3
        strZeichen = Mid$(strAusdruck, lngTMP1, 1)
        If Len(strZeichen) = 0 Then Exit For
        If Not strZeichen Like "[0-7]" Then Exit For
        strOktalText = strOktalText & strZeichen
        lngCodepoint = lngCodepoint * 8 + CLng(strZeichen)
    Next lngTMP1
    strToken = "\" & strOktalText
    strKategorie = "Zeichencode"
    Select Case lngCodepoint
        Case 0
            strDarstellung = "Nullzeichen (NUL)"
        Case 7
            strDarstellung = "Signalzeichen (BEL)"
        Case 8
            strDarstellung = "Rückschritt (BS)"
        Case 9
            strDarstellung = "Tabulator (TAB)"
        Case 10
            strDarstellung = "Zeilenvorschub (LF)"
        Case 11
            strDarstellung = "Vertikaler Tabulator (VT)"
        Case 12
            strDarstellung = "Seitenvorschub (FF)"
        Case 13
            strDarstellung = "Wagenrücklauf (CR)"
        Case 32
            strDarstellung = "Leerzeichen"
        Case 127
            strDarstellung = "Löschzeichen (DEL)"
        Case 1 To 31, 128 To 159
            strDarstellung = "Steuerzeichen"
        Case Else
            strDarstellung = "Zeichen '" & ChrW(lngCodepoint) & "'"
    End Select
    strErklaerung = "Oktaler Zeichencode " & strOktalText & " (dezimal " & lngCodepoint & ", U+" & Right$("0000" & Hex$(lngCodepoint), 4) & "): " & strDarstellung & "."
    GetOctalToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt POSIX-Zeichenklassen innerhalb einer Zeichenklasse.
' ----------------------------------------------------------------------
Private Function GetPosixToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngEnde As Long
    Dim strKlassenname As String
    Dim strBeschreibung As String
    Dim blnNegiert As Boolean
    If Mid$(strAusdruck, lngPos, 2) <> "[:" Then Exit Function
    lngEnde = InStr(lngPos + 2, strAusdruck, ":]", vbBinaryCompare)
    If lngEnde = 0 Then Exit Function
    If InStr(lngPos + 2, strAusdruck, "]", vbBinaryCompare) < lngEnde + 1 Then Exit Function
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 2)
    strKlassenname = Mid$(strAusdruck, lngPos + 2, lngEnde - lngPos - 2)
    If Left$(strKlassenname, 1) = "^" Then
        blnNegiert = True
        strKlassenname = Mid$(strKlassenname, 2)
    End If
    strKategorie = "POSIX-Zeichenklasse"
    Select Case strKlassenname
        Case "alnum"
            strBeschreibung = "Buchstaben und Ziffern"
        Case "alpha"
            strBeschreibung = "Buchstaben"
        Case "ascii"
            strBeschreibung = "ASCII-Zeichen (0 bis 127)"
        Case "blank"
            strBeschreibung = "Horizontale Leerraumzeichen"
        Case "cntrl"
            strBeschreibung = "Steuerzeichen"
        Case "digit"
            strBeschreibung = "Dezimalziffern"
        Case "graph"
            strBeschreibung = "Sichtbare Zeichen ohne Leerzeichen"
        Case "lower"
            strBeschreibung = "Kleinbuchstaben"
        Case "print"
            strBeschreibung = "Druckbare Zeichen"
        Case "punct"
            strBeschreibung = "Satz- und Sonderzeichen"
        Case "space"
            strBeschreibung = "Whitespace-Zeichen"
        Case "upper"
            strBeschreibung = "Großbuchstaben"
        Case "word"
            strBeschreibung = "Wortzeichen"
        Case "xdigit"
            strBeschreibung = "Hexadezimalziffern"
        Case Else
            strKategorie = "Fehler"
            strErklaerung = "Unbekannte POSIX-Zeichenklasse: '" & strKlassenname & "'."
            GetPosixToken = True
            Exit Function
    End Select
    If blnNegiert Then
        strErklaerung = "Ein Zeichen außerhalb der " & "POSIX-Zeichenklasse '" & strKlassenname & "' (" & strBeschreibung & ")."
    Else
        strErklaerung = "Ein Zeichen aus der " & "POSIX-Zeichenklasse '" & strKlassenname & "' (" & strBeschreibung & ")."
    End If
    GetPosixToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt Quantifizierer mit geschweiften Klammern einschließlich Grenzen und
' Suffix.
' ----------------------------------------------------------------------
Private Function GetQuantifizierer( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByVal lngModifikatoren As Long, _
    ByVal strZeilenende As String, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Const MaxWiederholungen As String = "65535"
    Dim lngEnde As Long
    Dim strInhalt As String
    Dim astrTeile() As String
    Dim strZusatz As String
    Dim strMinimum As String
    Dim strMaximum As String
    Dim strFehlertext As String
    Dim lngZusatzPos As Long
    Dim strBasiszeichen As String
    strBasiszeichen = Mid$(strAusdruck, lngPos, 1)
    If strBasiszeichen <> "{" Then
        lngEnde = lngPos
        Select Case strBasiszeichen
            Case "*": strErklaerung = "Null oder mehr Wiederholungen."
            Case "+": strErklaerung = "Eine oder mehr Wiederholungen."
            Case "?": strErklaerung = "Null oder eine Wiederholung."
            Case Else: Exit Function
        End Select
    Else
    lngEnde = InStr(lngPos + 1, strAusdruck, "}")
    If lngEnde = 0 Then Exit Function
    strInhalt = Mid$(strAusdruck, lngPos + 1, lngEnde - lngPos - 1)
    If Len(strInhalt) = 0 Then Exit Function
    astrTeile = Split(strInhalt, ",")
    Dim lngTMP1 As Long
    For lngTMP1 = LBound(astrTeile) To UBound(astrTeile)
        astrTeile(lngTMP1) = Trim$(Replace(astrTeile(lngTMP1), vbTab, " "))
    Next lngTMP1
    Select Case UBound(astrTeile)
        Case 0
            If Not NurZiffern(astrTeile(0)) Then Exit Function
            strMinimum = astrTeile(0)
            strMaximum = astrTeile(0)
            strErklaerung = "Genau " & strMinimum & " Wiederholungen."
        Case 1
            If Len(astrTeile(0)) = 0 Then
                If Len(astrTeile(1)) = 0 Then Exit Function
                strMinimum = "0"
            Else
                If Not NurZiffern(astrTeile(0)) Then Exit Function
                strMinimum = astrTeile(0)
            End If
            If astrTeile(1) = vbNullString Then
                strErklaerung = "Mindestens " & strMinimum & " Wiederholungen."
            Else
                If Not NurZiffern(astrTeile(1)) Then Exit Function
                strMaximum = astrTeile(1)
                strErklaerung = "Mindestens " & strMinimum & ", höchstens " & strMaximum & " Wiederholungen."
            End If
        Case Else
            Exit Function
    End Select
    'Wertebereiche prüfen
    If VergleicheGanzzahlen(strMinimum, MaxWiederholungen) > 0 Then
        strFehlertext = "Die Untergrenze überschreitet " & "den zulässigen Maximalwert von " & MaxWiederholungen & "."
    ElseIf Len(strMaximum) > 0 Then
        If VergleicheGanzzahlen(strMaximum, MaxWiederholungen) > 0 Then
            strFehlertext = "Die Obergrenze überschreitet " & "den zulässigen Maximalwert von " & MaxWiederholungen & "."
        ElseIf VergleicheGanzzahlen(strMinimum, strMaximum) > 0 Then
            strFehlertext = "Die Untergrenze " & strMinimum & " ist größer als die Obergrenze " & strMaximum & "."
        End If
    End If
    End If
    'Zusatz berücksichtigen
    lngZusatzPos = lngEnde + 1
    If ModifikatorAktiv(lngModifikatoren, rmX) Then
        lngZusatzPos = UeberspringeErweitert(strAusdruck, lngZusatzPos, lngModifikatoren, strZeilenende)
    End If
    strZusatz = Mid$(strAusdruck, lngZusatzPos, 1)
    Select Case strZusatz
        Case "?"
            lngEnde = lngZusatzPos
            strErklaerung = strErklaerung & " Zusatz ?: kehrt die Standardgierigkeit um."
        Case "+"
            lngEnde = lngZusatzPos
            strErklaerung = strErklaerung & " Possessiv: ohne Rückgabe " & "bereits erfasster Zeichen."
    End Select
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    If Len(strFehlertext) > 0 Then
        strKategorie = "Fehler"
        strErklaerung = strFehlertext
    Else
        strKategorie = "Quantifizierer"
    End If
    GetQuantifizierer = True
End Function
' ----------------------------------------------------------------------
' Erkennt numerische und benannte Referenzformen sowie entsprechende
' Unterprogrammaufrufe.
' ----------------------------------------------------------------------
Private Function GetReferenceToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim strPraefix As String
    Dim strZeichen As String
    Dim strInhalt As String
    Dim strAbschluss As String
    Dim lngStart As Long
    Dim lngEnde As Long
    Dim blnNumerisch As Boolean
    Dim blnRelativ As Boolean
    Dim blnUnterprogramm As Boolean
    Dim blnNurName As Boolean
    Dim blnDirekt As Boolean
    Dim strOktalTeil As String
    Dim strRest As String
    Dim lngTMP1 As Long
    Dim strZiffernfolge As String
    strPraefix = Mid$(strAusdruck, lngPos, 2)
    'Python-Schreibweise
    If StrComp(Mid$(strAusdruck, lngPos, 4), "(?P=", vbBinaryCompare) = 0 Then
        lngStart = lngPos + 4
        strAbschluss = ")"
        blnNurName = True
    ElseIf StrComp(strPraefix, "\k", vbBinaryCompare) = 0 Then
        lngStart = lngPos + 3
        blnNurName = True
        Select Case Mid$(strAusdruck, lngPos + 2, 1)
            Case "<"
                strAbschluss = ">"
            Case "'"
                strAbschluss = "'"
            Case "{"
                strAbschluss = "}"
            Case Else
                Exit Function
        End Select
    ElseIf StrComp(strPraefix, "\g", vbBinaryCompare) = 0 Then
        lngStart = lngPos + 3
        Select Case Mid$(strAusdruck, lngPos + 2, 1)
            Case "{"
                strAbschluss = "}"
            Case "<"
                strAbschluss = ">"
                blnUnterprogramm = True
            Case "'"
                strAbschluss = "'"
                blnUnterprogramm = True
            Case "-", "0" To "9"
                lngStart = lngPos + 2
            Case Else
                Exit Function
        End Select
    ElseIf Left$(strPraefix, 1) = "\" Then
        strZeichen = Mid$(strAusdruck, lngPos + 1, 1)
        If Len(strZeichen) = 0 Then Exit Function
        If Not strZeichen Like "[1-9]" Then Exit Function
        lngStart = lngPos + 1
        blnDirekt = True
    Else
        Exit Function
    End If
    'Inhalt der Referenz ermitteln
    If Len(strAbschluss) > 0 Then
        lngEnde = InStr(lngStart, strAusdruck, strAbschluss, vbBinaryCompare)
        If lngEnde = 0 Then
            strToken = Mid$(strAusdruck, lngPos)
            strKategorie = "Fehler"
            strErklaerung = "Unvollständige Gruppenreferenz: " & "Abschlusszeichen fehlt."
            GetReferenceToken = True
            Exit Function
        End If
        strInhalt = Mid$(strAusdruck, lngStart, lngEnde - lngStart)
    Else
        lngEnde = lngStart
        If Mid$(strAusdruck, lngEnde, 1) = "-" Then
            lngEnde = lngEnde + 1
        End If
        Do While lngEnde <= Len(strAusdruck)
            strZeichen = Mid$(strAusdruck, lngEnde, 1)
            If Not strZeichen Like "[0-9]" Then Exit Do
            lngEnde = lngEnde + 1
        Loop
        strInhalt = Mid$(strAusdruck, lngStart, lngEnde - lngStart)
        lngEnde = lngEnde - 1
    End If
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    'Art der Referenz bestimmen
    If NurZiffern(strInhalt) Then
        blnNumerisch = True
    ElseIf Left$(strInhalt, 1) = "-" Or Left$(strInhalt, 1) = "+" Then
        blnNumerisch = NurZiffern(Mid$(strInhalt, 2))
        blnRelativ = blnNumerisch
    End If
    If blnNumerisch Then
        If blnRelativ Then
            strZiffernfolge = Mid$(strInhalt, 2)
        Else
            strZiffernfolge = strInhalt
        End If
    End If
    strKategorie = "Rückreferenz"
    If blnUnterprogramm Then
        strKategorie = "Unterprogrammaufruf"
    End If
    If Len(strInhalt) = 0 Then
        strKategorie = "Fehler"
        strErklaerung = "Leere Gruppenreferenz."
    ElseIf blnNumerisch And blnNurName Then
        strKategorie = "Fehler"
        strErklaerung = "Hier wird ein Gruppenname erwartet."
    ElseIf blnNumerisch Then
        If blnDirekt And Len(strInhalt) > 1 Then
    If Left$(strInhalt, 1) Like "[1-7]" Then
        strKategorie = "Mehrdeutig"
        'Maximal drei oktale Ziffern übernehmen
        For lngTMP1 = 1 To Len(strInhalt)
            If lngTMP1 > 3 Then Exit For
            strZeichen = Mid$(strInhalt, lngTMP1, 1)
            If Not strZeichen Like "[0-7]" Then Exit For
            strOktalTeil = strOktalTeil & strZeichen
        Next lngTMP1
        strRest = Mid$(strInhalt, Len(strOktalTeil) + 1)
        strErklaerung = "Numerische Rückreferenz auf Gruppe " & strInhalt & " oder oktaler Zeichencode \" & strOktalTeil & "."
        If Len(strRest) > 0 Then
            strErklaerung = strErklaerung & " Bei oktaler Interpretation folgen " & "die literalen Zeichen '" & strRest & "'."
        End If
        strErklaerung = strErklaerung & " Abhängig vom Gruppenkontext."
    Else
        strKategorie = "Rückreferenz"
        strErklaerung = "Numerische Rückreferenz auf Gruppe " & strInhalt & ". Eine oktale Interpretation " & "ist nicht möglich. Die Existenz der " & "Gruppe muss geprüft werden."
    End If
        ElseIf VergleicheGanzzahlen(strZiffernfolge, "0") = 0 Then
            If blnUnterprogramm And Not blnRelativ Then
                strErklaerung = "Aufruf des gesamten Patterns."
            Else
                strKategorie = "Fehler"
                strErklaerung = "Ungültige Gruppenreferenz: " & strInhalt & "."
            End If
        ElseIf blnRelativ Then
            If blnUnterprogramm Then
                strErklaerung = "Relativer Unterprogrammaufruf " & "mit dem Gruppenoffset " & strInhalt & "."
            Else
                strErklaerung = "Relative Rückreferenz " & "mit dem Gruppenoffset " & strInhalt & "."
            End If
        Else
            If blnUnterprogramm Then
                strErklaerung = "Unterprogrammaufruf der " & "Gruppe " & strInhalt & "."
            Else
                strErklaerung = "Rückreferenz auf den erfassten " & "Inhalt der Gruppe " & strInhalt & "."
            End If
        End If
    ElseIf GruppennameGueltig(strInhalt) Then
        If blnUnterprogramm Then
            strErklaerung = "Unterprogrammaufruf der benannten " & "Gruppe '" & strInhalt & "'."
        Else
            strErklaerung = "Rückreferenz auf den erfassten " & "Inhalt der Gruppe '" & strInhalt & "'."
        End If
    Else
        strKategorie = "Fehler"
        strErklaerung = "Ungültige Gruppenreferenz: '" & strInhalt & "'."
    End If
    GetReferenceToken = True
End Function
' ----------------------------------------------------------------------
' Zerlegt Referenzsyntax in Referenztyp und Zielangabe.
' ----------------------------------------------------------------------
Private Function GetReferenzInfo( _
    ByVal strToken As String, _
    ByRef strInhalt As String, _
    ByRef blnUnterprogramm As Boolean, _
    ByRef blnNumerisch As Boolean, _
    ByRef blnRelativ As Boolean, _
    ByRef blnGesamtpattern As Boolean) As Boolean
    strInhalt = vbNullString
    blnUnterprogramm = False
    blnNumerisch = False
    blnRelativ = False
    blnGesamtpattern = False
    Select Case True
        Case strToken = "(?R)" Or strToken = "(?0)"
            blnUnterprogramm = True
            blnNumerisch = True
            blnGesamtpattern = True
            strInhalt = "0"
        Case Left$(strToken, 4) = "(?P="
            strInhalt = Mid$(strToken, 5, Len(strToken) - 5)
        Case Left$(strToken, 4) = "(?P>"
            blnUnterprogramm = True
            strInhalt = Mid$(strToken, 5, Len(strToken) - 5)
        Case Left$(strToken, 3) = "(?&"
            blnUnterprogramm = True
            strInhalt = Mid$(strToken, 4, Len(strToken) - 4)
        Case Left$(strToken, 3) = "\k<", Left$(strToken, 3) = "\k'", Left$(strToken, 3) = "\k{"
            strInhalt = Mid$(strToken, 4, Len(strToken) - 4)
        Case Left$(strToken, 3) = "\g<", Left$(strToken, 3) = "\g'"
            blnUnterprogramm = True
            strInhalt = Mid$(strToken, 4, Len(strToken) - 4)
        Case Left$(strToken, 3) = "\g{"
            strInhalt = Mid$(strToken, 4, Len(strToken) - 4)
        Case Left$(strToken, 2) = "\g"
            strInhalt = Mid$(strToken, 3)
        Case Left$(strToken, 2) = "(?" And Right$(strToken, 1) = ")"
            blnUnterprogramm = True
            strInhalt = Mid$(strToken, 3, Len(strToken) - 3)
        Case Left$(strToken, 1) = "\"
            strInhalt = Mid$(strToken, 2)
            If Not NurZiffern(strInhalt) Then Exit Function
        Case Else
            Exit Function
    End Select
    If Len(strInhalt) = 0 Then Exit Function
    Select Case Left$(strInhalt, 1)
        Case "+", "-"
            blnRelativ = True
            blnNumerisch = NurZiffern(Mid$(strInhalt, 2))
            If Not blnNumerisch Then Exit Function
        Case Else
            blnNumerisch = NurZiffern(strInhalt)
    End Select
    If blnUnterprogramm And blnNumerisch And Not blnRelativ Then
        blnGesamtpattern = VergleicheGanzzahlen(strInhalt, "0") = 0
    End If
    GetReferenzInfo = True
End Function
' ----------------------------------------------------------------------
' Erkennt Rekursions- und Unterprogrammaufrufe in Gruppenform.
' ----------------------------------------------------------------------
Private Function GetSubroutineToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim lngStart As Long
    Dim lngEnde As Long
    Dim strZeichen As String
    Dim strInhalt As String
    Dim blnBenannt As Boolean
    Dim blnRelativ As Boolean
    Dim blnGueltig As Boolean
    If Mid$(strAusdruck, lngPos, 2) <> "(?" Then Exit Function
    lngStart = lngPos + 2
    strZeichen = Mid$(strAusdruck, lngStart, 1)
    If StrComp(strZeichen, "R", vbBinaryCompare) = 0 Then
        If Mid$(strAusdruck, lngStart + 1, 1) <> ")" Then Exit Function
    ElseIf strZeichen = "&" Then
        blnBenannt = True
        lngStart = lngStart + 1
    ElseIf StrComp(Mid$(strAusdruck, lngStart, 2), "P>", vbBinaryCompare) = 0 Then
        blnBenannt = True
        lngStart = lngStart + 2
    ElseIf strZeichen = "+" Or strZeichen = "-" Then
        'Abgrenzung gegenüber Modifikatoren wie (?-i)
        If Not NurZiffern(Mid$(strAusdruck, lngStart + 1, 1)) Then
            Exit Function
        End If
        blnRelativ = True
    ElseIf Not NurZiffern(strZeichen) Then
        Exit Function
    End If
    lngEnde = InStr(lngStart, strAusdruck, ")", vbBinaryCompare)
    If lngEnde = 0 Then
        strToken = Mid$(strAusdruck, lngPos)
        strKategorie = "Fehler"
        strErklaerung = "Unvollständiger Unterprogrammaufruf: " & "Schließende Klammer fehlt."
        GetSubroutineToken = True
        Exit Function
    End If
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    strInhalt = Mid$(strAusdruck, lngStart, lngEnde - lngStart)
    strKategorie = "Unterprogrammaufruf"
    If blnBenannt Then
        blnGueltig = GruppennameGueltig(strInhalt)
        If blnGueltig Then
            strErklaerung = "Erneute Ausführung des Patterns " & "der benannten Gruppe '" & strInhalt & "'."
        End If
    ElseIf blnRelativ Then
        blnGueltig = NurZiffern(Mid$(strInhalt, 2))
        If blnGueltig Then
            blnGueltig = (Val(strInhalt) <> 0)
        End If
        If blnGueltig Then
            strErklaerung = "Relativer Unterprogrammaufruf " & "mit dem Gruppenoffset " & strInhalt & "."
        End If
    ElseIf StrComp(strInhalt, "R", vbBinaryCompare) = 0 Then
        blnGueltig = True
        strKategorie = "Rekursion"
        strErklaerung = "Rekursiver Aufruf des gesamten Patterns."
    ElseIf NurZiffern(strInhalt) Then
        blnGueltig = True
        If Val(strInhalt) = 0 Then
            strKategorie = "Rekursion"
            strErklaerung = "Rekursiver Aufruf des gesamten Patterns."
        Else
            strErklaerung = "Erneute Ausführung des Patterns " & "der Gruppe " & strInhalt & "."
        End If
    End If
    If Not blnGueltig Then
        strKategorie = "Fehler"
        strErklaerung = "Ungültiger Unterprogrammaufruf: '" & strInhalt & "'."
    End If
    GetSubroutineToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt Unicode-Eigenschaftsausdrücke und verwendet das Unicode-Lexikon zur
' Erklärung.
' ----------------------------------------------------------------------
Private Function GetUnicodeToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef varUnicodeLexikon As Variant, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim strPraefix As String
    Dim strEigenschaft As String
    Dim strBeschreibung As String
    Dim lngEnde As Long
    Dim lngTMP1 As Long
    Dim blnNegiert As Boolean
    Dim blnGefunden As Boolean
    strPraefix = Mid$(strAusdruck, lngPos, 2)
    If StrComp(strPraefix, "\p", vbBinaryCompare) <> 0 And StrComp(strPraefix, "\P", vbBinaryCompare) <> 0 Then
        Exit Function
    End If
    blnNegiert = (StrComp(strPraefix, "\P", vbBinaryCompare) = 0)
    If Mid$(strAusdruck, lngPos + 2, 1) = "{" Then
        lngEnde = InStr(lngPos + 3, strAusdruck, "}")
        If lngEnde = 0 Then
            strToken = Mid$(strAusdruck, lngPos)
            strKategorie = "Fehler"
            strErklaerung = "Unvollständige Unicode-Eigenschaft: " & "Schließende geschweifte Klammer fehlt."
            GetUnicodeToken = True
            Exit Function
        End If
        strEigenschaft = Mid$(strAusdruck, lngPos + 3, lngEnde - lngPos - 3)
        If Left$(strEigenschaft, 1) = "^" Then
            blnNegiert = Not blnNegiert
            strEigenschaft = Mid$(strEigenschaft, 2)
        End If
    Else
        strEigenschaft = Mid$(strAusdruck, lngPos + 2, 1)
        lngEnde = lngPos + 2
    End If
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    If Len(strEigenschaft) = 0 Then
        strKategorie = "Fehler"
        strErklaerung = "Es wurde keine Unicode-Eigenschaft angegeben."
        GetUnicodeToken = True
        Exit Function
    End If
    strKategorie = "Unicode-Eigenschaft"
    'Eigenschaft im Unicode-Lexikon suchen
    For lngTMP1 = 1 To UBound(varUnicodeLexikon, 1)
        If StrComp(CStr(varUnicodeLexikon(lngTMP1, 1)), strEigenschaft, vbTextCompare) = 0 Then
            strBeschreibung = CStr(varUnicodeLexikon(lngTMP1, 3))
            blnGefunden = True
            Exit For
        End If
    Next lngTMP1
    If blnGefunden Then
        If blnNegiert Then
            strErklaerung = "Ein Zeichen ohne die Unicode-Eigenschaft: " & strBeschreibung
        Else
            strErklaerung = "Ein Zeichen mit der Unicode-Eigenschaft: " & strBeschreibung
        End If
    Else
        If blnNegiert Then
            strErklaerung = "Negierte Unicode-Eigenschaft '" & strEigenschaft & "'; nicht im Lexikon enthalten."
        Else
            strErklaerung = "Unicode-Eigenschaft '" & strEigenschaft & "'; nicht im Lexikon enthalten."
        End If
    End If
    GetUnicodeToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt Kontrollverben und Startoptionen einschließlich Argumenten und
' Syntaxdiagnosen.
' ----------------------------------------------------------------------
Private Function GetVerbToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Const MaxRessourcenwert As String = "4294967289"
    Dim lngEnde As Long
    Dim lngTrennPos As Long
    Dim strInhalt As String
    Dim strVerbName As String
    Dim strArgument As String
    Dim strTrenner As String
    Dim strBeschreibung As String
    Dim blnArgumentErlaubt As Boolean
    Dim blnArgumentErforderlich As Boolean
    Dim blnNumerischesArgument As Boolean
    If Mid$(strAusdruck, lngPos, 2) <> "(*" Then Exit Function
    If IstVerbSondergruppe(Mid$(strAusdruck, lngPos + 2)) Then
        Exit Function
    End If
    lngEnde = InStr(lngPos + 2, strAusdruck, ")", vbBinaryCompare)
    If lngEnde = 0 Then
        strToken = Mid$(strAusdruck, lngPos)
        strKategorie = "Fehler"
        strErklaerung = "Unvollständiges PCRE2-Konstrukt: " & "Schließende Klammer fehlt."
        GetVerbToken = True
        Exit Function
    End If
    strInhalt = Mid$(strAusdruck, lngPos + 2, lngEnde - lngPos - 2)
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    'Name und Argument trennen
    lngTrennPos = InStr(1, strInhalt, ":", vbBinaryCompare)
    If lngTrennPos = 0 Then
        lngTrennPos = InStr(1, strInhalt, "=", vbBinaryCompare)
    End If
    If lngTrennPos > 0 Then
        strVerbName = Left$(strInhalt, lngTrennPos - 1)
        strTrenner = Mid$(strInhalt, lngTrennPos, 1)
        strArgument = Mid$(strInhalt, lngTrennPos + 1)
    Else
        strVerbName = strInhalt
    End If
    'Kurzform (*:Name)
    If strVerbName = "" And strTrenner = ":" Then
        strVerbName = "MARK"
    End If
    strKategorie = "Backtracking-Steuerung"
    Select Case strVerbName
        Case "ACCEPT"
            strBeschreibung = "Aktuellen Treffer sofort akzeptieren."
            blnArgumentErlaubt = True
        Case "FAIL", "F"
            strBeschreibung = "Aktuellen Suchpfad sofort " & "scheitern lassen."
            blnArgumentErlaubt = True
        Case "COMMIT"
            strBeschreibung = "Bei anschließendem Scheitern " & "die gesamte Suche abbrechen."
            blnArgumentErlaubt = True
        Case "PRUNE"
            strBeschreibung = "Beim Backtracking den aktuellen " & "Suchversuch aufgeben."
            blnArgumentErlaubt = True
        Case "SKIP"
            strBeschreibung = "Beim Backtracking den aktuellen " & "Suchversuch aufgeben und die " & "nächste Startposition beeinflussen."
            blnArgumentErlaubt = True
        Case "THEN"
            strBeschreibung = "Beim Backtracking zur nächsten " & "Alternative der umgebenden " & "Alternativgruppe wechseln."
            blnArgumentErlaubt = True
        Case "MARK"
            strKategorie = "Markierung"
            strBeschreibung = "Eine benannte Position " & "im Pattern markieren."
            blnArgumentErlaubt = True
            blnArgumentErforderlich = True
        Case "UTF"
            strKategorie = "Startoption"
            strBeschreibung = "UTF-Modus aktivieren."
        Case "UCP"
            strKategorie = "Startoption"
            strBeschreibung = "Unicode-Zeicheneigenschaften " & "für Zeichenklassen verwenden."
        Case "CR"
            strKategorie = "Startoption"
            strBeschreibung = "CR als Zeilenumbruch verwenden."
        Case "LF"
            strKategorie = "Startoption"
            strBeschreibung = "LF als Zeilenumbruch verwenden."
        Case "CRLF"
            strKategorie = "Startoption"
            strBeschreibung = "CRLF als Zeilenumbruch verwenden."
        Case "ANYCRLF"
            strKategorie = "Startoption"
            strBeschreibung = "CR, LF und CRLF als " & "Zeilenumbrüche verwenden."
        Case "ANY"
            strKategorie = "Startoption"
            strBeschreibung = "Alle unterstützten Unicode-" & "Zeilenumbrüche berücksichtigen."
        Case "NUL"
            strKategorie = "Startoption"
            strBeschreibung = "Das Nullzeichen als " & "Zeilenumbruch verwenden."
        Case "BSR_ANYCRLF"
            strKategorie = "Startoption"
            strBeschreibung = "\R auf CR, LF und CRLF beschränken."
        Case "BSR_UNICODE"
            strKategorie = "Startoption"
            strBeschreibung = "\R erkennt alle unterstützten " & "Unicode-Zeilenumbrüche."
        Case "NO_AUTO_POSSESS"
            strKategorie = "Startoption"
            strBeschreibung = "Automatische Umwandlung in " & "possessive Quantifizierer deaktivieren."
        Case "NO_START_OPT"
            strKategorie = "Startoption"
            strBeschreibung = "Optimierungen für den " & "Suchbeginn deaktivieren."
        Case "NO_DOTSTAR_ANCHOR"
            strKategorie = "Startoption"
            strBeschreibung = "Automatische Verankerung " & "durch .* deaktivieren."
        Case "NO_JIT"
            strKategorie = "Startoption"
            strBeschreibung = "JIT-Kompilierung deaktivieren."
        Case "NOTEMPTY"
            strKategorie = "Startoption"
            strBeschreibung = "Leere Treffer ausschließen."
        Case "NOTEMPTY_ATSTART"
            strKategorie = "Startoption"
            strBeschreibung = "Leere Treffer an der " & "ursprünglichen Startposition ausschließen."
        Case "LIMIT_MATCH"
            strKategorie = "Ressourcenbegrenzung"
            strBeschreibung = "Maximalen Suchaufwand begrenzen."
            blnNumerischesArgument = True
        Case "LIMIT_DEPTH", "LIMIT_RECURSION"
            strKategorie = "Ressourcenbegrenzung"
            strBeschreibung = "Maximale Verschachtelungstiefe " & "der internen Verarbeitung begrenzen."
            blnNumerischesArgument = True
        Case "LIMIT_HEAP"
            strKategorie = "Ressourcenbegrenzung"
            strBeschreibung = "Maximalen Heap-Speicher " & "in KiB begrenzen."
            blnNumerischesArgument = True
        Case Else
            strKategorie = "Fehler"
            strErklaerung = "Unbekanntes PCRE2-Konstrukt: '" & strVerbName & "'."
            GetVerbToken = True
            Exit Function
    End Select
    'Argumente prüfen
    If blnNumerischesArgument Then
        If strTrenner <> "=" Then
            strKategorie = "Fehler"
            strErklaerung = "Für " & strVerbName & " wird ein numerisches Argument " & "nach einem Gleichheitszeichen erwartet."
        ElseIf Not NurZiffern(strArgument) Then
            strKategorie = "Fehler"
            strErklaerung = "Ungültiger numerischer Grenzwert: '" & strArgument & "'."
        ElseIf VergleicheGanzzahlen(strArgument, MaxRessourcenwert) > 0 Then
            strKategorie = "Fehler"
            strErklaerung = "Der numerische Grenzwert '" & strArgument & "' überschreitet den " & "zulässigen Maximalwert von " & MaxRessourcenwert & "."
        Else
            strErklaerung = strBeschreibung & " Grenzwert: " & strArgument & "."
        End If
    ElseIf blnArgumentErlaubt Then
        If strTrenner = "" And Not blnArgumentErforderlich Then
            strErklaerung = strBeschreibung
        ElseIf strTrenner = "=" Then
            strKategorie = "Fehler"
            strErklaerung = "Das Verb " & strVerbName & " erlaubt kein Gleichheitszeichen als Argumenttrenner; " & "ein Name wird mit Doppelpunkt eingeleitet."
        ElseIf blnArgumentErforderlich And (strTrenner <> ":" Or Len(strArgument) = 0) Then
            strKategorie = "Fehler"
            strErklaerung = "Für " & strVerbName & " wird ein nicht leerer Name " & "nach einem Doppelpunkt erwartet."
        ElseIf Len(strArgument) = 0 Then
            strErklaerung = strBeschreibung & " Leeres Argument."
        ElseIf strVerbName = "SKIP" Then
            strErklaerung = strBeschreibung & " Bezug auf die Markierung '" & strArgument & "'."
        Else
            strErklaerung = strBeschreibung & " Name: '" & strArgument & "'."
        End If
    ElseIf strTrenner <> "" Then
        strKategorie = "Fehler"
        strErklaerung = "Das Konstrukt " & strVerbName & " erlaubt kein Argument."
    Else
        strErklaerung = strBeschreibung
    End If
    GetVerbToken = True
End Function
' ----------------------------------------------------------------------
' Erkennt und prüft Bereichsausdrücke innerhalb einer Zeichenklasse.
' ----------------------------------------------------------------------
Private Function GetZeichenbereich( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByVal lngModifikatoren As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim strTokenVon As String
    Dim strTokenBis As String
    Dim lngCodeVon As Long
    Dim lngCodeBis As Long
    Dim lngTrennPos As Long
    Dim lngBisPos As Long
    If Not GetBereichsgrenze(strAusdruck, lngPos, strTokenVon, lngCodeVon) Then Exit Function
    lngTrennPos = lngPos + Len(strTokenVon)
    If ModifikatorAktiv(lngModifikatoren, rmXX) Then
        lngTrennPos = UeberspringeHorizontal(strAusdruck, lngTrennPos)
    End If
    If Mid$(strAusdruck, lngTrennPos, 1) <> "-" Then Exit Function
    lngBisPos = lngTrennPos + 1
    If ModifikatorAktiv(lngModifikatoren, rmXX) Then
        lngBisPos = UeberspringeHorizontal(strAusdruck, lngBisPos)
    End If
    If Not GetBereichsgrenze(strAusdruck, lngBisPos, strTokenBis, lngCodeBis) Then Exit Function
    strToken = Mid$(strAusdruck, lngPos, lngBisPos + Len(strTokenBis) - lngPos)
    strKategorie = "Zeichenbereich"
    If lngCodeVon < 0 Or lngCodeBis < 0 Then
        strKategorie = "Fehler"
        strErklaerung = "Ungültiger Zeichenbereich: " & "Beide Bereichsgrenzen müssen " & "einzelne Zeichen sein."
    ElseIf lngCodeVon > lngCodeBis Then
        strKategorie = "Fehler"
        strErklaerung = "Ungültiger Zeichenbereich: " & UnicodeHex(lngCodeVon) & " liegt nach " & UnicodeHex(lngCodeBis) & "."
    Else
        strErklaerung = "Zeichenbereich von " & UnicodeHex(lngCodeVon) & " bis " & UnicodeHex(lngCodeBis) & " (dezimal " & lngCodeVon & " bis " & lngCodeBis & "; " & Format$(lngCodeBis - lngCodeVon + 1, "0") & " Codepoints)."
    End If
    GetZeichenbereich = True
End Function
' ----------------------------------------------------------------------
' Erkennt numerische und Steuerzeichen-Escapes und erzeugt passende
' Erklärungen.
' ----------------------------------------------------------------------
Private Function GetZeichencodeToken( _
    ByVal strAusdruck As String, _
    ByVal lngPos As Long, _
    ByRef strToken As String, _
    ByRef strKategorie As String, _
    ByRef strErklaerung As String) As Boolean
    Dim strPraefix As String
    Dim strInhalt As String
    Dim strZeichen As String
    Dim lngEnde As Long
    Dim lngBasis As Long
    Dim lngCodepoint As Long
    strPraefix = Mid$(strAusdruck, lngPos, 2)
    Select Case strPraefix
        Case "\x"
            lngBasis = 16
            If Mid$(strAusdruck, lngPos + 2, 1) = "{" Then
                lngEnde = InStr(lngPos + 3, strAusdruck, "}")
                If lngEnde = 0 Then Exit Function
                strInhalt = Mid$(strAusdruck, lngPos + 3, lngEnde - lngPos - 3)
            Else
                'Bis zu zwei Hexadezimalziffern
                lngEnde = lngPos + 1
                Do While lngEnde < lngPos + 3 And lngEnde < Len(strAusdruck)
                    strZeichen = Mid$(strAusdruck, lngEnde + 1, 1)
                    If InStr(1, "0123456789ABCDEF", UCase$(strZeichen), vbBinaryCompare) = 0 Then
                        Exit Do
                    End If
                    lngEnde = lngEnde + 1
                Loop
                strInhalt = Mid$(strAusdruck, lngPos + 2, lngEnde - lngPos - 1)
            End If
        Case "\o"
            lngBasis = 8
            If Mid$(strAusdruck, lngPos + 2, 1) <> "{" Then Exit Function
            lngEnde = InStr(lngPos + 3, strAusdruck, "}")
            If lngEnde = 0 Then Exit Function
            strInhalt = Mid$(strAusdruck, lngPos + 3, lngEnde - lngPos - 3)
        Case "\c"
            strZeichen = Mid$(strAusdruck, lngPos + 2, 1)
            If Len(strZeichen) = 0 Then Exit Function
            strToken = Mid$(strAusdruck, lngPos, 3)
            If AscW(strZeichen) < 32 Or AscW(strZeichen) > 126 Then
                strKategorie = "Fehler"
                strErklaerung = "Ungültiges Steuerzeichen."
            Else
                lngCodepoint = AscW(UCase$(strZeichen)) Xor 64
                strKategorie = "Steuerzeichen"
                strErklaerung = "Steuerzeichen mit dem Code " & lngCodepoint & " (U+" & Right$("0000" & Hex$(lngCodepoint), 4) & ")."
            End If
            GetZeichencodeToken = True
            Exit Function
        Case Else
            Exit Function
    End Select
    strToken = Mid$(strAusdruck, lngPos, lngEnde - lngPos + 1)
    strKategorie = "Zeichencode"
    If Not DecodeCodepoint(strInhalt, lngBasis, lngCodepoint) Then
        strKategorie = "Fehler"
        strErklaerung = "Ungültiger Zeichencode oder Wertebereich."
    ElseIf lngCodepoint >= &HD800& And lngCodepoint <= &HDFFF& Then
        strKategorie = "Fehler"
        strErklaerung = "Surrogat-Codepunkt U+" & Hex$(lngCodepoint) & ": kein gültiger Unicode-Skalarwert."
    Else
        If lngBasis = 16 Then
            strErklaerung = "Hexadezimaler Zeichencode " & strInhalt
        Else
            strErklaerung = "Oktaler Zeichencode " & strInhalt
        End If
        strErklaerung = strErklaerung & " (U+" & String$(4 - Len(Hex$(lngCodepoint)) + IIf(Len(Hex$(lngCodepoint)) > 4, Len(Hex$(lngCodepoint)) - 4, 0), "0") & Hex$(lngCodepoint) & ")."
        Select Case lngCodepoint
            Case 0
                strErklaerung = strErklaerung & " Nullzeichen (NUL)."
            Case 9
                strErklaerung = strErklaerung & " Tabulator (TAB)."
            Case 10
                strErklaerung = strErklaerung & " Zeilenvorschub (LF)."
            Case 13
                strErklaerung = strErklaerung & " Wagenrücklauf (CR)."
            Case 32
                strErklaerung = strErklaerung & " Leerzeichen."
            Case 1 To 31, 127 To 159
                strErklaerung = strErklaerung & " Steuerzeichen."
            Case Else
                strErklaerung = strErklaerung & " Zeichen: " & CodepointToString(lngCodepoint)
        End Select
    End If
    GetZeichencodeToken = True
End Function
' ----------------------------------------------------------------------
' Ermittelt die für das Pattern maßgebliche Zeilenendekonvention.
' ----------------------------------------------------------------------
Private Function GetZeilenende(ByVal strAusdruck As String) As String
    Dim lngTMP1 As Long, lngTMP2 As Long, strDirektive As String
    GetZeilenende = "LF"
    lngTMP1 = 1
    Do While Mid$(strAusdruck, lngTMP1, 2) = "(*"
        lngTMP2 = InStr(lngTMP1 + 2, strAusdruck, ")")
        If lngTMP2 = 0 Then Exit Do
        strDirektive = Mid$(strAusdruck, lngTMP1 + 2, lngTMP2 - lngTMP1 - 2)
        Select Case strDirektive
            Case "CR", "LF", "CRLF", "ANYCRLF", "ANY", "NUL"
                GetZeilenende = strDirektive
            Case "UTF", "UCP", "BSR_ANYCRLF", "BSR_UNICODE", "NO_AUTO_POSSESS", "NO_START_OPT", "NO_DOTSTAR_ANCHOR", "NO_JIT", "NOTEMPTY", "NOTEMPTY_ATSTART"
            Case Else
                Dim lngGleich As Long, strLimitName As String, strLimitWert As String
                lngGleich = InStr(strDirektive, "=")
                If lngGleich = 0 Then Exit Do
                strLimitName = Left$(strDirektive, lngGleich - 1)
                strLimitWert = Mid$(strDirektive, lngGleich + 1)
                Select Case strLimitName
                    Case "LIMIT_MATCH", "LIMIT_DEPTH", "LIMIT_RECURSION", "LIMIT_HEAP"
                    Case Else: Exit Do
                End Select
                If Not NurZiffern(strLimitWert) Then Exit Do
                If VergleicheGanzzahlen(strLimitWert, "4294967289") > 0 Then Exit Do
        End Select
        lngTMP1 = lngTMP2 + 1
    Loop
End Function
' ----------------------------------------------------------------------
' Ermittelt und prüft absolute oder relative Gruppennummern.
' ----------------------------------------------------------------------
Private Function GetZielnummer( _
    ByVal strInhalt As String, _
    ByVal blnRelativ As Boolean, _
    ByVal lngNummernstand As Long, _
    ByRef lngZielnummer As Long) As Boolean
    Dim strZiffernfolge As String
    Dim lngAbstand As Long
    lngZielnummer = 0
    If blnRelativ Then
        strZiffernfolge = Mid$(strInhalt, 2)
    Else
        strZiffernfolge = strInhalt
    End If
    If Not NurZiffern(strZiffernfolge) Then Exit Function
    'Überlauf bei extrem großen Zahlen verhindern
    If VergleicheGanzzahlen(strZiffernfolge, "65535") > 0 Then Exit Function
    lngAbstand = CLng(strZiffernfolge)
    If blnRelativ Then
        If lngAbstand = 0 Then Exit Function
        If Left$(strInhalt, 1) = "-" Then
            lngZielnummer = lngNummernstand - lngAbstand + 1
        Else
            lngZielnummer = lngNummernstand + lngAbstand
        End If
    Else
        lngZielnummer = lngAbstand
    End If
    GetZielnummer = lngZielnummer > 0 And lngZielnummer <= 65535
End Function
' ----------------------------------------------------------------------
' Prüft die vom Interpreter unterstützte Gruppennamenssyntax.
' ----------------------------------------------------------------------
Private Function GruppennameGueltig( _
    ByVal strGruppenname As String) As Boolean
    Dim lngTMP1 As Long
    Dim strZeichen As String
    Const Anfang As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_"
    Const Folge As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_0123456789"
    If Len(strGruppenname) = 0 Then Exit Function
    If InStr(1, Anfang, Left$(strGruppenname, 1), vbBinaryCompare) = 0 Then Exit Function
    For lngTMP1 = 2 To Len(strGruppenname)
        strZeichen = Mid$(strGruppenname, lngTMP1, 1)
        If InStr(1, Folge, strZeichen, vbBinaryCompare) = 0 Then Exit Function
    Next lngTMP1
    GruppennameGueltig = True
End Function
' ----------------------------------------------------------------------
' Erkennt direkte numerische Escape-Folgen, die als Rückreferenz oder
' Oktalfolge interpretiert werden können.
' ----------------------------------------------------------------------
Private Function IstDirekteNumerischeReferenz( _
    ByVal strToken As String) As Boolean
    If Len(strToken) < 2 Then Exit Function
    If Left$(strToken, 1) <> "\" Then Exit Function
    If Not Mid$(strToken, 2, 1) Like "[1-9]" Then
        Exit Function
    End If
    IstDirekteNumerischeReferenz = NurZiffern(Mid$(strToken, 2))
End Function
' ----------------------------------------------------------------------
' Prüft Leerraum im erweiterten Modus abhängig vom Klassenkontext.
' ----------------------------------------------------------------------
Private Function IstErweiterterLeerraum( _
    ByVal strZeichen As String, _
    ByVal blnInKlasse As Boolean, _
    ByVal lngModifikatoren As Long) As Boolean
    If Len(strZeichen) <> 1 Then Exit Function
    If blnInKlasse Then
        If ModifikatorAktiv(lngModifikatoren, rmXX) Then
            Select Case strZeichen
                Case " ", vbTab
                    IstErweiterterLeerraum = True
            End Select
        End If
    ElseIf ModifikatorAktiv(lngModifikatoren, rmX) Then
        Select Case AscW(strZeichen)
            Case 9 To 13, 32
                IstErweiterterLeerraum = True
        End Select
    End If
End Function
' ----------------------------------------------------------------------
' Erkennt fehlerhafte, aber strukturell erkennbare Gruppenbedingungen, um
' Klammerfolgefehler zu vermeiden.
' ----------------------------------------------------------------------
Private Function IstFehlerhafteGruppenbedingung( _
    ByVal strToken As String, ByVal strKategorie As String) As Boolean
    IstFehlerhafteGruppenbedingung = (strKategorie = "Fehler" And Left$(strToken, 3) = "(?(" And Right$(strToken, 1) = ")")
End Function
' ----------------------------------------------------------------------
' Entscheidet anhand von Token und Kategorie, ob eine Gruppe eröffnet wird.
' ----------------------------------------------------------------------
Private Function IstGruppenanfang( _
    ByVal strToken As String, _
    ByVal strKategorie As String) As Boolean
    If IstFehlerhafteGruppenbedingung(strToken, strKategorie) Then
        IstGruppenanfang = True
        Exit Function
    End If
    Select Case strKategorie
        Case "Literal", "Fehler", "Unbekannt"
            Exit Function
    End Select
    If Left$(strToken, 1) <> "(" Then Exit Function
    If Right$(strToken, 1) <> ")" Then
        IstGruppenanfang = True
    ElseIf Left$(strToken, 3) = "(?(" Then
        IstGruppenanfang = True
    End If
End Function
' ----------------------------------------------------------------------
' Prüft, ob an der angegebenen Position ein Kommentar endet.
' ----------------------------------------------------------------------
Private Function IstKommentarende(ByVal strAusdruck As String, ByVal lngPos As Long, _
                                  ByVal strZeilenende As String) As Boolean
    Dim strZeichen As String
    strZeichen = Mid$(strAusdruck, lngPos, 1)
    If Len(strZeichen) = 0 Then Exit Function
    Select Case strZeilenende
        Case "CR": IstKommentarende = (strZeichen = vbCr)
        Case "LF": IstKommentarende = (strZeichen = vbLf)
        Case "CRLF": IstKommentarende = (Mid$(strAusdruck, lngPos, 2) = vbCrLf)
        Case "ANYCRLF": IstKommentarende = (strZeichen = vbCr Or strZeichen = vbLf)
        Case "NUL": IstKommentarende = (strZeichen = vbNullChar)
        Case "ANY"
            Select Case AscW(strZeichen)
                Case 10 To 13, 133, &H2028, &H2029: IstKommentarende = True
            End Select
    End Select
End Function
' ----------------------------------------------------------------------
' Unterscheidet verbähnliche Gruppenöffner von Kontrollverben.
' ----------------------------------------------------------------------
Private Function IstVerbSondergruppe( _
    ByVal strInhalt As String) As Boolean
    Dim lngTMP1 As Long
    Dim strGruppenart As String
    lngTMP1 = InStr(1, strInhalt, ":", vbBinaryCompare)
    If lngTMP1 = 0 Then Exit Function
    strGruppenart = Left$(strInhalt, lngTMP1 - 1)
    Select Case strGruppenart
        Case "atomic", "pla", "positive_lookahead", "nla", "negative_lookahead", "plb", "positive_lookbehind", "nlb", "negative_lookbehind", "napla", "non_atomic_positive_lookahead", "naplb", "non_atomic_positive_lookbehind", "sr", "script_run", "asr", "atomic_script_run"
            IstVerbSondergruppe = True
    End Select
End Function
' ----------------------------------------------------------------------
' Prüft, ob ein statischer Lexikoneintrag im aktuellen Kontext verwendet
' werden darf.
' ----------------------------------------------------------------------
Private Function KontextPasst(ByVal strLexikonKontext As String, _
                              ByVal strAktuellerKontext As String) As Boolean
    Select Case strAktuellerKontext
        Case "Quotiert"
            KontextPasst = strLexikonKontext = "Quotiert"
        Case "Klassenanfang"
            KontextPasst = strLexikonKontext = "Überall" Or strLexikonKontext = "Klasse" Or strLexikonKontext = "Klassenanfang"
        Case Else
            KontextPasst = strLexikonKontext = "Überall" Or strLexikonKontext = strAktuellerKontext
    End Select
End Function
' ----------------------------------------------------------------------
' Ergänzt eine Liste um einen noch nicht enthaltenen Wert.
' ----------------------------------------------------------------------
Private Sub ListeErgaenzen( _
    ByRef strListe As String, _
    ByVal strWert As String)
    If InStr(1, ";" & strListe & ";", ";" & strWert & ";", vbBinaryCompare) = 0 Then
        If Len(strListe) > 0 Then
            strListe = strListe & ";"
        End If
        strListe = strListe & strWert
    End If
End Sub
' ----------------------------------------------------------------------
' Lädt die statische RegEx-Tokentabelle.
' ----------------------------------------------------------------------
Private Function LoadLexikon() As Variant
    LoadLexikon = ThisWorkbook.Worksheets("RegEx_Lexikon").ListObjects("tblRegExLexikon").DataBodyRange.Value2
End Function
' ----------------------------------------------------------------------
' Lädt die Unicode-Eigenschaftstabelle für die dynamische Erkennung.
' ----------------------------------------------------------------------
Private Function LoadUnicodeLexikon() As Variant
    LoadUnicodeLexikon = ThisWorkbook.Worksheets("Unicode_Lexikon").ListObjects("tblUnicodeLexikon").DataBodyRange.Value2
End Function
' ----------------------------------------------------------------------
' Erzeugt eine lesbare Erklärung der Modifikatorfolge.
' ----------------------------------------------------------------------
Private Function ModifierErklaerung( _
    ByVal strOptionText As String, _
    ByVal blnAktivieren As Boolean) As String
    Dim strBeschreibung As String
    Select Case strOptionText
        Case "i"
            strBeschreibung = "Groß-/Kleinschreibung ignorieren"
        Case "m"
            strBeschreibung = "Mehrzeilenmodus"
        Case "s"
            strBeschreibung = "Punkt erfasst auch Zeilenumbrüche"
        Case "x"
            strBeschreibung = "Erweiterter Modus: unmaskierte " & "Whitespace-Zeichen und Kommentare " & "außerhalb von Zeichenklassen ignorieren"
        Case "xx"
            strBeschreibung = "Erweiterter Modus: zusätzlich " & "unmaskierte Leerzeichen und Tabulatoren " & "innerhalb von Zeichenklassen ignorieren"
        Case "U"
            strBeschreibung = "Standardmäßige Gierigkeit " & "der Quantifizierer umkehren"
        Case "J"
            strBeschreibung = "Doppelte Gruppennamen zulassen"
        Case "n"
            strBeschreibung = "Automatische Erfassung " & "unbenannter Gruppen deaktivieren"
        Case Else
            strBeschreibung = "Unbekannte Option"
    End Select
    If blnAktivieren Then
        ModifierErklaerung = "Option " & strOptionText & " aktivieren (" & strBeschreibung & ")."
    Else
        ModifierErklaerung = "Option " & strOptionText & " deaktivieren (" & strBeschreibung & ")."
    End If
End Function
' ----------------------------------------------------------------------
' Prüft, ob das angegebene Modifikatorbit gesetzt ist.
' ----------------------------------------------------------------------
Private Function ModifikatorAktiv(ByVal lngModifikatoren As Long, ByVal objModifikator As RegExModifikator) As Boolean
    ModifikatorAktiv = (lngModifikatoren And objModifikator) <> 0
End Function
' ----------------------------------------------------------------------
' Formatiert die aktive Bitmaske als lesbare Modifikatorfolge.
' ----------------------------------------------------------------------
Private Function ModifikatorenAlsText(ByVal lngModifikatoren As Long) As String
    Dim strErgebnis As String
    If ModifikatorAktiv(lngModifikatoren, rmI) Then
        strErgebnis = strErgebnis & "i"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmM) Then
        strErgebnis = strErgebnis & "m"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmS) Then
        strErgebnis = strErgebnis & "s"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmXX) Then
        strErgebnis = strErgebnis & "xx"
    ElseIf ModifikatorAktiv(lngModifikatoren, rmX) Then
        strErgebnis = strErgebnis & "x"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmU) Then
        strErgebnis = strErgebnis & "U"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmJ) Then
        strErgebnis = strErgebnis & "J"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmN) Then
        strErgebnis = strErgebnis & "n"
    End If
    If ModifikatorAktiv(lngModifikatoren, rmR) Then
        strErgebnis = strErgebnis & "r"
    End If
    ModifikatorenAlsText = strErgebnis
End Function
' ----------------------------------------------------------------------
' Prüft auf eine nichtleere Folge dezimaler ASCII-Ziffern.
' ----------------------------------------------------------------------
Private Function NurZiffern(ByVal strText As String) As Boolean
    If Len(strText) = 0 Then Exit Function
    NurZiffern = Not (strText Like "*[!0-9]*")
End Function
' ----------------------------------------------------------------------
' Erweitert die vier Tokenizerspalten auf 18 Spalten; verwaltet Gruppen,
' Gegenpositionen, Nummerierung, Modifikatoren und nachgelagerte Prüfungen.
' ----------------------------------------------------------------------
Private Function ParsePattern( _
    ByRef varTokenDaten As Variant) As Variant
    Dim avarErgebnis() As Variant
    Dim alngStapel() As Long
    Dim alngStapelBranchBasis() As Long
    Dim alngStapelBranchMaximum() As Long
    Dim objGruppenNachName As Object
    Dim objNamenNachNummer As Object
    Dim objBekanntePaare As Object
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim lngTMP3 As Long
    Dim lngTiefe As Long
    Dim lngGegenZeile As Long
    Dim lngKlassenZeile As Long
    Dim strToken As String
    Dim strKategorie As String
    Dim strGruppentyp As String
    Dim strGruppenname As String
    Dim lngGruppennummer As Long
    Dim blnErfassend As Boolean
    Dim alngNummernstand() As Long
    Dim strZeilenende As String
    Dim lngModifikatoren As Long
    Dim alngStapelModifikatoren() As Long
    strZeilenende = GetZeilenende(CStr(varTokenDaten(1, 2)))
    lngTMP3 = UBound(varTokenDaten, 1)
    ReDim avarErgebnis(1 To lngTMP3, 1 To PARSER_SPALTEN)
    ReDim alngNummernstand(1 To lngTMP3)
    ReDim alngStapel(1 To lngTMP3)
    ReDim alngStapelModifikatoren(1 To lngTMP3)
    ReDim alngStapelBranchBasis(1 To lngTMP3)
    ReDim alngStapelBranchMaximum(1 To lngTMP3)
    'Gruppenverwaltung initialisieren
    Set objGruppenNachName = CreateObject("Scripting.Dictionary")
    Set objNamenNachNummer = CreateObject("Scripting.Dictionary")
    Set objBekanntePaare = CreateObject("Scripting.Dictionary")
    objGruppenNachName.CompareMode = vbBinaryCompare
    objNamenNachNummer.CompareMode = vbBinaryCompare
    objBekanntePaare.CompareMode = vbBinaryCompare
    'Vorhandene Token-Daten übernehmen
    For lngTMP1 = 1 To lngTMP3
        For lngTMP2 = 1 To TOKEN_SPALTEN
            avarErgebnis(lngTMP1, lngTMP2) = varTokenDaten(lngTMP1, lngTMP2)
        Next lngTMP2
    Next lngTMP1
    'Zusätzliche Überschriften
    avarErgebnis(2, 5) = "Tiefe"
    avarErgebnis(2, 6) = "Gegenposition"
    avarErgebnis(2, 7) = "Diagnose"
    avarErgebnis(2, 8) = "Gruppentyp"
    avarErgebnis(2, 9) = "Gruppennummer"
    avarErgebnis(2, 10) = "Gruppenname"
    avarErgebnis(2, 17) = "Aktive Modifikatoren"
    avarErgebnis(2, 18) = "Effektive Interpretation"
    'Token analysieren
    For lngTMP1 = 3 To lngTMP3
        strToken = CStr(avarErgebnis(lngTMP1, 2))
        strKategorie = CStr(avarErgebnis(lngTMP1, 3))
        alngNummernstand(lngTMP1) = lngGruppennummer
        avarErgebnis(lngTMP1, 17) = ModifikatorenAlsText(lngModifikatoren)
        avarErgebnis(lngTMP1, 5) = lngTiefe
        avarErgebnis(lngTMP1, 18) = EffektiveInterpretation(strToken, strKategorie, lngModifikatoren, strZeilenende, lngKlassenZeile > 0)
        'Vorhandene Fehler übernehmen
        If strKategorie = "Fehler" Then
            DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), CStr(avarErgebnis(lngTMP1, 4))
        End If
        If (strKategorie <> "Literal" And strKategorie <> "Fehler" And strKategorie <> "Unbekannt" And strKategorie <> "Ignoriert" And strKategorie <> "Kommentar") Or IstFehlerhafteGruppenbedingung(strToken, strKategorie) Then
            If lngKlassenZeile > 0 Then
                'Ende einer Zeichenklasse
                If strToken = "]" Then
                    avarErgebnis(lngTMP1, 6) = avarErgebnis(lngKlassenZeile, 1)
                    avarErgebnis(lngKlassenZeile, 6) = avarErgebnis(lngTMP1, 1)
                    lngKlassenZeile = 0
                End If
            ElseIf strToken = "[" Then
                'Beginn einer Zeichenklasse
                lngKlassenZeile = lngTMP1
            ElseIf IstGruppenanfang(strToken, strKategorie) Then
                'Gruppe öffnen
                lngTiefe = lngTiefe + 1
                alngStapel(lngTiefe) = lngTMP1
                avarErgebnis(lngTMP1, 5) = lngTiefe
                'Aktuelle Modifikatorzustände sichern
                alngStapelModifikatoren(lngTiefe) = lngModifikatoren
                'Gruppentyp ermitteln
                strGruppentyp = GetGruppentyp(strToken, ModifikatorAktiv(lngModifikatoren, rmN), strGruppenname, blnErfassend)
                If strKategorie = "Bedingte Gruppe" Then strGruppentyp = "Bedingte Gruppe"
                If strKategorie = "Unterprogrammdefinition" Then strGruppentyp = "Unterprogrammdefinition"
                avarErgebnis(lngTMP1, 8) = strGruppentyp
                'Erfassungsgruppe nummerieren
                If blnErfassend Then
                    lngGruppennummer = lngGruppennummer + 1
                    avarErgebnis(lngTMP1, 9) = lngGruppennummer
                End If
                'Gruppenname registrieren und prüfen
                If Len(strGruppenname) > 0 Then
                    avarErgebnis(lngTMP1, 10) = strGruppenname
                    PruefeGruppenname strGruppenname, lngGruppennummer, ModifikatorAktiv(lngModifikatoren, rmJ), objGruppenNachName, objNamenNachNummer, objBekanntePaare, avarErgebnis(lngTMP1, 7)
                End If
                'Branch-Reset initialisieren
                alngStapelBranchBasis(lngTiefe) = lngGruppennummer
                alngStapelBranchMaximum(lngTiefe) = lngGruppennummer
                'Lokale Modifikatoren anwenden
                If strGruppentyp = "Modifikatorgruppe" Then
                    AktualisiereModifikatoren strToken, lngModifikatoren
                End If
            ElseIf strToken = ")" Then
                'Gruppe schließen
                If lngTiefe > 0 Then
                    lngGegenZeile = alngStapel(lngTiefe)
                    avarErgebnis(lngTMP1, 6) = avarErgebnis(lngGegenZeile, 1)
                    avarErgebnis(lngGegenZeile, 6) = avarErgebnis(lngTMP1, 1)
                    'Gruppeninformationen übernehmen
                    For lngTMP2 = 8 To 10
                        avarErgebnis(lngTMP1, lngTMP2) = avarErgebnis(lngGegenZeile, lngTMP2)
                    Next lngTMP2
                    'Branch-Reset abschließen
                    If avarErgebnis(lngGegenZeile, 8) = "Branch-Reset-Gruppe" Then
                        If lngGruppennummer < alngStapelBranchMaximum(lngTiefe) Then
                            lngGruppennummer = alngStapelBranchMaximum(lngTiefe)
                        End If
                    End If
                    'Modifikatorzustände wiederherstellen
                    lngModifikatoren = alngStapelModifikatoren(lngTiefe)
                    alngStapel(lngTiefe) = 0
                    lngTiefe = lngTiefe - 1
                Else
                    DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Schließende Gruppenklammer " & "ohne Gegenstück."
                End If
            ElseIf strToken = "|" Then
                'Alternative innerhalb einer Branch-Reset-Gruppe
                If lngTiefe > 0 Then
                    lngGegenZeile = alngStapel(lngTiefe)
                    If avarErgebnis(lngGegenZeile, 8) = "Branch-Reset-Gruppe" Then
                        'Bisheriges Maximum sichern
                        If lngGruppennummer > alngStapelBranchMaximum(lngTiefe) Then
                            alngStapelBranchMaximum(lngTiefe) = lngGruppennummer
                        End If
                        'Nummerierung zurücksetzen
                        lngGruppennummer = alngStapelBranchBasis(lngTiefe)
                    End If
                End If
            Else
                'Eigenständige Modifikatoren berücksichtigen
                AktualisiereModifikatoren strToken, lngModifikatoren
            End If
        End If
    Next lngTMP1
    'Nicht geschlossene Gruppen
    For lngTMP1 = 1 To lngTiefe
        lngGegenZeile = alngStapel(lngTMP1)
        DiagnoseErgaenzen avarErgebnis(lngGegenZeile, 7), "Öffnende Gruppenklammer ohne Gegenstück."
    Next lngTMP1
    'Nicht geschlossene Zeichenklasse
    If lngKlassenZeile > 0 Then
        DiagnoseErgaenzen avarErgebnis(lngKlassenZeile, 7), "Zeichenklasse wurde nicht geschlossen."
    End If
    AnalysiereReferenzen avarErgebnis, alngNummernstand
    PruefeQuantifizierer avarErgebnis
    PruefeStartoptionen avarErgebnis
    PruefeBedingungen avarErgebnis, alngNummernstand
    'Leere Arrayelemente durch Leertext ersetzen
    For lngTMP1 = 1 To lngTMP3
        For lngTMP2 = TOKEN_SPALTEN + 1 To PARSER_SPALTEN
            If IsEmpty(avarErgebnis(lngTMP1, lngTMP2)) Then
                avarErgebnis(lngTMP1, lngTMP2) = vbNullString
            End If
        Next lngTMP2
    Next lngTMP1
    ParsePattern = avarErgebnis
End Function
' ----------------------------------------------------------------------
' Öffentliche Tabellenblattfunktion: lädt beide Lexika einmal, analysiert
' jede Zelle und stapelt die Ergebnisblöcke; optional mit Leerzeilen und
' Parser.
' ----------------------------------------------------------------------
Public Function PatternAnalyse( _
    ByVal rngZellen As Range, _
    Optional ByVal blnLeerzeile As Boolean = False, _
    Optional ByVal blnMitParser As Boolean = False) As Variant
    Dim varLexikon As Variant
    Dim objLexikonIndex As Object
    Dim varUnicodeLexikon As Variant
    Dim colBloecke As Collection
    Dim varBlock As Variant
    Dim avarErgebnis() As Variant
    Dim rngZelle As Range
    Dim lngGesamt As Long
    Dim lngSpalten As Long
    Dim lngZeile As Long
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim lngTMP3 As Long
    Application.Volatile
    'Lexika nur einmal laden
    varLexikon = LoadLexikon()
    Set objLexikonIndex = ErstelleLexikonIndex(varLexikon)
    varUnicodeLexikon = LoadUnicodeLexikon()
    Set colBloecke = New Collection
    'Jede Zelle des Bereichs analysieren
    For Each rngZelle In rngZellen.Cells
        varBlock = PatternAnalyseEinzel(rngZelle, varLexikon, objLexikonIndex, varUnicodeLexikon, blnMitParser)
        colBloecke.Add varBlock
        lngGesamt = lngGesamt + UBound(varBlock, 1)
        If UBound(varBlock, 2) > lngSpalten Then
            lngSpalten = UBound(varBlock, 2)
        End If
    Next rngZelle
    'Optionale Leerzeilen berücksichtigen
    If blnLeerzeile And colBloecke.Count > 1 Then
        lngGesamt = lngGesamt + colBloecke.Count - 1
    End If
    ReDim avarErgebnis(1 To lngGesamt, 1 To lngSpalten)
    'Mit leerem Text vorbelegen
    For lngTMP1 = 1 To lngGesamt
        For lngTMP2 = 1 To lngSpalten
            avarErgebnis(lngTMP1, lngTMP2) = vbNullString
        Next lngTMP2
    Next lngTMP1
    'Blöcke untereinander einsortieren
    lngZeile = 0
    For lngTMP3 = 1 To colBloecke.Count
        varBlock = colBloecke(lngTMP3)
        For lngTMP1 = 1 To UBound(varBlock, 1)
            lngZeile = lngZeile + 1
            For lngTMP2 = 1 To UBound(varBlock, 2)
                avarErgebnis(lngZeile, lngTMP2) = varBlock(lngTMP1, lngTMP2)
            Next lngTMP2
        Next lngTMP1
        'Leerzeile nur zwischen den Blöcken
        If blnLeerzeile And lngTMP3 < colBloecke.Count Then
            lngZeile = lngZeile + 1
        End If
    Next lngTMP3
    PatternAnalyse = avarErgebnis
End Function
' ----------------------------------------------------------------------
' Ermittelt das Pattern einer Zelle und erzeugt einen Tokenblock oder
' Parserblock; ungültige Eingaben ergeben einen Fehlerblock.
' ----------------------------------------------------------------------
Private Function PatternAnalyseEinzel( _
    ByVal rngZelle As Range, _
    ByRef varLexikon As Variant, _
    ByVal objLexikonIndex As Object, _
    ByRef varUnicodeLexikon As Variant, _
    ByVal blnMitParser As Boolean) As Variant
    Dim varAusdruck As Variant
    Dim varTokenDaten As Variant
    Dim avarFehlerblock() As Variant
    Dim lngSpalten As Long
    Dim lngTMP1 As Long
    varAusdruck = pattern(rngZelle)
    If IsError(varAusdruck) Or IsArray(varAusdruck) Then
        If blnMitParser Then
            lngSpalten = PARSER_SPALTEN
        Else
            lngSpalten = TOKEN_SPALTEN
        End If
        ReDim avarFehlerblock(1 To 1, 1 To lngSpalten)
        For lngTMP1 = 1 To lngSpalten
            avarFehlerblock(1, lngTMP1) = vbNullString
        Next lngTMP1
        avarFehlerblock(1, 1) = "Pattern (" & rngZelle.Address(False, False) & ")"
        avarFehlerblock(1, 2) = CVErr(xlErrValue)
        If blnMitParser Then
            avarFehlerblock(1, 7) = "Das Pattern konnte nicht ermittelt werden."
        End If
        PatternAnalyseEinzel = avarFehlerblock
        Exit Function
    End If
    'Stufe 1: Tokenisierung
    varTokenDaten = TokenizePattern(CStr(varAusdruck), varLexikon, objLexikonIndex, varUnicodeLexikon)
    'Stufe 2: Optionale Syntaxanalyse
    If blnMitParser Then
        varTokenDaten = ParsePattern(varTokenDaten)
    End If
    'Zelladresse in der Ausgabe ergänzen
    varTokenDaten(1, 1) = "Pattern (" & rngZelle.Address(False, False) & ")"
    PatternAnalyseEinzel = varTokenDaten
End Function
' ----------------------------------------------------------------------
' Prüft Gruppenbedingungen, Zielgruppen und die zulässige Anzahl direkter
' Alternativen.
' ----------------------------------------------------------------------
Private Sub PruefeBedingungen(ByRef avarErgebnis() As Variant, _
                             ByRef alngNummernstand() As Long)
    Dim objNamen As Object, objNummern As Object
    Dim alngStapel() As Long, alngAlternativen() As Long
    Dim lngTMP1 As Long, lngTMP2 As Long, lngTiefe As Long, lngZeile As Long
    Dim strToken As String, strKategorie As String, strInhalt As String
    Dim strZiel As String, strArt As String, lngZielnummer As Long
    Dim blnRelativ As Boolean, blnNumerisch As Boolean, blnGueltig As Boolean
    Dim blnInKlasse As Boolean
    lngTMP2 = UBound(avarErgebnis, 1)
    ReDim alngStapel(1 To lngTMP2)
    ReDim alngAlternativen(1 To lngTMP2)
    Set objNamen = CreateObject("Scripting.Dictionary")
    Set objNummern = CreateObject("Scripting.Dictionary")
    objNamen.CompareMode = vbBinaryCompare
    objNummern.CompareMode = vbBinaryCompare
    For lngTMP1 = 3 To lngTMP2
        If Len(CStr(avarErgebnis(lngTMP1, 9))) > 0 And Left$(CStr(avarErgebnis(lngTMP1, 2)), 1) = "(" Then
            objNummern(CStr(avarErgebnis(lngTMP1, 9))) = True
            If Len(CStr(avarErgebnis(lngTMP1, 10))) > 0 Then
                objNamen(CStr(avarErgebnis(lngTMP1, 10))) = True
            End If
        End If
    Next lngTMP1
    For lngTMP1 = 3 To lngTMP2
        strToken = CStr(avarErgebnis(lngTMP1, 2))
        strKategorie = CStr(avarErgebnis(lngTMP1, 3))
        Select Case strKategorie
            Case "Fehler"
                'Ungültige, aber abgeschlossene Bedingung strukturell erfassen.
                If Not blnInKlasse And IstFehlerhafteGruppenbedingung(strToken, strKategorie) Then
                    lngTiefe = lngTiefe + 1
                    alngStapel(lngTiefe) = lngTMP1
                    alngAlternativen(lngTiefe) = 0
                End If
            Case "Literal", "Unbekannt", "Kommentar", "Ignoriert"
                'Keine Strukturwirkung.
            Case Else
                If blnInKlasse Then
                    If strToken = "]" Then blnInKlasse = False
                ElseIf strToken = "[" Then
                    blnInKlasse = True
                ElseIf IstGruppenanfang(strToken, strKategorie) Then
                    lngTiefe = lngTiefe + 1
                    alngStapel(lngTiefe) = lngTMP1
                    alngAlternativen(lngTiefe) = 0
                    If strKategorie = "Bedingte Gruppe" Or strKategorie = "Unterprogrammdefinition" Then
                        If strToken = "(?" Then
                            avarErgebnis(lngTMP1, 18) = "Assertionsbedingung."
                        ElseIf Len(strToken) >= 4 Then
                            strInhalt = Mid$(strToken, 4, Len(strToken) - 4)
                            strZiel = strInhalt
                            strArt = "Gruppenbedingung"
                            blnRelativ = False
                            blnNumerisch = False
                            blnGueltig = True
                            If strInhalt = "DEFINE" Then
                                strArt = "Unterprogrammdefinition"
                                strZiel = vbNullString
                            ElseIf Left$(strInhalt, 1) = "<" Or Left$(strInhalt, 1) = "'" Then
                                strZiel = Mid$(strInhalt, 2, Len(strInhalt) - 2)
                                blnGueltig = objNamen.Exists(strZiel)
                            ElseIf objNamen.Exists(strInhalt) Then
                                'Ein vorhandener Name hat Vorrang vor R bzw. Rn.
                            ElseIf strInhalt = "R" Or strInhalt = "R0" Then
                                strArt = "Rekursionsbedingung"
                                strZiel = vbNullString
                            ElseIf Left$(strInhalt, 2) = "R&" Then
                                strArt = "Rekursionsbedingung"
                                strZiel = Mid$(strInhalt, 3)
                                blnGueltig = objNamen.Exists(strZiel)
                            ElseIf Left$(strInhalt, 1) = "R" And NurZiffern(Mid$(strInhalt, 2)) Then
                                strArt = "Rekursionsbedingung"
                                strZiel = Mid$(strInhalt, 2)
                                blnNumerisch = True
                            ElseIf NurZiffern(strInhalt) Then
                                blnNumerisch = True
                            ElseIf Left$(strInhalt, 1) = "+" Or Left$(strInhalt, 1) = "-" Then
                                blnNumerisch = True
                                blnRelativ = True
                            Else
                                blnGueltig = False
                            End If
                            If blnNumerisch Then
                                blnGueltig = GetZielnummer(strZiel, blnRelativ, alngNummernstand(lngTMP1), lngZielnummer)
                                If blnGueltig Then
                                    strZiel = CStr(lngZielnummer)
                                    blnGueltig = objNummern.Exists(strZiel)
                                End If
                            End If
                            avarErgebnis(lngTMP1, 18) = strArt
                            If Len(strZiel) > 0 Then avarErgebnis(lngTMP1, 18) = strArt & ": " & strZiel & "."
                            If Not blnGueltig Then
                                DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Zielgruppe der Bedingung existiert nicht oder ist unzulässig: " & strInhalt & "."
                            End If
                        End If
                    End If
                ElseIf strToken = "|" Then
                    If lngTiefe > 0 Then
                        lngZeile = alngStapel(lngTiefe)
                        alngAlternativen(lngTiefe) = alngAlternativen(lngTiefe) + 1
                        If avarErgebnis(lngZeile, 3) = "Unterprogrammdefinition" Then
                            DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "DEFINE erlaubt keine direkte Alternative."
                        ElseIf avarErgebnis(lngZeile, 3) = "Bedingte Gruppe" Then
                            If alngAlternativen(lngTiefe) > 1 Then
                                DiagnoseErgaenzen avarErgebnis(lngTMP1, 7), "Bedingte Gruppe erlaubt höchstens zwei Zweige."
                            End If
                        End If
                    End If
                ElseIf strToken = ")" Then
                    If lngTiefe > 0 Then lngTiefe = lngTiefe - 1
                End If
        End Select
    Next lngTMP1
End Sub
' ----------------------------------------------------------------------
' Registriert Namen und Nummern und prüft Konflikte unter Berücksichtigung
' von J und Branch-Reset.
' ----------------------------------------------------------------------
Private Sub PruefeGruppenname( _
    ByVal strGruppenname As String, _
    ByVal lngGruppennummer As Long, _
    ByVal blnDuplicateNames As Boolean, _
    ByRef objGruppenNachName As Object, _
    ByRef objNamenNachNummer As Object, _
    ByRef objBekanntePaare As Object, _
    ByRef varDiagnose As Variant)
    Dim strNummer As String
    Dim strPaar As String
    Dim strVorhandenerName As String
    Dim lngVorhandeneNummer As Long
    If Len(strGruppenname) = 0 Then Exit Sub
    strNummer = CStr(lngGruppennummer)
    strPaar = strGruppenname & "|" & strNummer
    '1. Unterschiedliche Namen für dieselbe Nummer
    If objNamenNachNummer.Exists(strNummer) Then
        strVorhandenerName = objNamenNachNummer(strNummer)
        If StrComp(strVorhandenerName, strGruppenname, vbBinaryCompare) <> 0 Then
            DiagnoseErgaenzen varDiagnose, "Gruppennummer " & strNummer & " ist bereits dem Namen '" & strVorhandenerName & "' zugeordnet. " & "Ein weiterer Name '" & strGruppenname & "' ist nicht zulässig."
        End If
    Else
        objNamenNachNummer.Add strNummer, strGruppenname
    End If
    '2. Gleicher Name für unterschiedliche Nummern
    If objGruppenNachName.Exists(strGruppenname) Then
        lngVorhandeneNummer = objGruppenNachName(strGruppenname)
        If Not objBekanntePaare.Exists(strPaar) Then
            If lngVorhandeneNummer <> lngGruppennummer Then
                If Not blnDuplicateNames Then
                    DiagnoseErgaenzen varDiagnose, "Der Gruppenname '" & strGruppenname & "' wurde bereits für Gruppe " & lngVorhandeneNummer & " verwendet. " & "Doppelte Gruppennamen erfordern " & "den Modifikator J."
                End If
            End If
        End If
    Else
        objGruppenNachName.Add strGruppenname, lngGruppennummer
    End If
    '3. Kombination aus Name und Nummer registrieren
    If Not objBekanntePaare.Exists(strPaar) Then
        objBekanntePaare.Add strPaar, True
    End If
End Sub
' ----------------------------------------------------------------------
' Prüft die strukturelle Zulässigkeit von Quantifizierern und ergänzt
' Diagnosen.
' ----------------------------------------------------------------------
Private Sub PruefeQuantifizierer(ByRef varErgebnis As Variant)
    Dim lngTMP1 As Long
    Dim strToken As String, strKategorie As String
    Dim blnBezugszeichen As Boolean, blnBereitsQuantifiziert As Boolean
    Dim blnInKlasse As Boolean
    For lngTMP1 = 3 To UBound(varErgebnis, 1)
        strToken = CStr(varErgebnis(lngTMP1, 2))
        strKategorie = CStr(varErgebnis(lngTMP1, 3))
        If blnInKlasse Then
            If strToken = "]" And strKategorie = "Struktur" Then
                blnInKlasse = False
                blnBezugszeichen = True
                blnBereitsQuantifiziert = False
            End If
        Else
            Select Case strKategorie
                Case "Ignoriert", "Kommentar", "Quotierung"
                    'Diese Token ändern das Bezugszeichen nicht.
                Case "Quantifizierer"
                    If blnBereitsQuantifiziert Then
                        DiagnoseErgaenzen varErgebnis(lngTMP1, 7), "Aufeinanderfolgende Quantifizierer sind nicht zulässig."
                    ElseIf Not blnBezugszeichen Then
                        DiagnoseErgaenzen varErgebnis(lngTMP1, 7), "Quantifizierer ohne zulässiges Bezugszeichen."
                    End If
                    blnBezugszeichen = False
                    blnBereitsQuantifiziert = True
                Case Else
                    blnBereitsQuantifiziert = False
                    Select Case strKategorie
                        Case "Literal", "Zeichenklasse", "Unicode-Eigenschaft", "Zeichencode", "Steuerzeichen", "Rückreferenz", "Mehrdeutig", "Unterprogrammaufruf", "Rekursion"
                            blnBezugszeichen = (strToken <> "\K" And strToken <> "\b" And strToken <> "\B")
                        Case "Unbekannt", "Fehler"
                            'Keine zusätzliche Diagnose auf unsicherer Grundlage.
                            blnBezugszeichen = True
                        Case Else
                            blnBezugszeichen = False
                            If strToken = "[" And strKategorie = "Struktur" Then
                                blnInKlasse = True
                            ElseIf strToken = ")" And strKategorie = "Struktur" Then
                                blnBezugszeichen = (Len(CStr(varErgebnis(lngTMP1, 6))) > 0)
                            ElseIf strToken = "(*ACCEPT)" Then
                                blnBezugszeichen = True
                            End If
                    End Select
            End Select
        End If
    Next lngTMP1
End Sub
' ----------------------------------------------------------------------
' Prüft Position und Zusammenspiel der Startoptionen.
' ----------------------------------------------------------------------
Private Sub PruefeStartoptionen(ByRef varErgebnis As Variant)
    Dim lngTMP1 As Long, lngVorher As Long, lngTMP2 As Long
    Dim strToken As String, strKategorie As String, strName As String
    Dim strSchluessel As String, strWert As String
    Dim blnAnfang As Boolean
    Dim objLetzte As Object
    Set objLetzte = CreateObject("Scripting.Dictionary")
    blnAnfang = True
    For lngTMP1 = 3 To UBound(varErgebnis, 1)
        strToken = CStr(varErgebnis(lngTMP1, 2))
        strKategorie = CStr(varErgebnis(lngTMP1, 3))
        If strKategorie = "Startoption" Or strKategorie = "Ressourcenbegrenzung" Then
            If Not blnAnfang Then
                DiagnoseErgaenzen varErgebnis(lngTMP1, 7), "Startoption nur am unmittelbaren Patternanfang zulässig."
            Else
                strName = Mid$(strToken, 3, Len(strToken) - 3)
                lngTMP2 = InStr(strName, "=")
                strWert = vbNullString
                If lngTMP2 > 0 Then
                    strWert = Mid$(strName, lngTMP2 + 1)
                    strName = Left$(strName, lngTMP2 - 1)
                End If
                strSchluessel = strName
                Select Case strName
                    Case "CR", "LF", "CRLF", "ANYCRLF", "ANY", "NUL"
                        strSchluessel = "Zeilenende"
                    Case "BSR_ANYCRLF", "BSR_UNICODE"
                        strSchluessel = "BSR"
                    Case "LIMIT_RECURSION"
                        strSchluessel = "LIMIT_DEPTH"
                End Select
                If objLetzte.Exists(strSchluessel) Then
                    lngVorher = CLng(objLetzte(strSchluessel))
                    If CStr(varErgebnis(lngVorher, 2)) = strToken Then
                        varErgebnis(lngVorher, 18) = "Wiederholt durch " & strToken & "."
                    Else
                        varErgebnis(lngVorher, 18) = "Überschrieben durch " & strToken & "."
                    End If
                End If
                objLetzte(strSchluessel) = lngTMP1
                If strKategorie = "Ressourcenbegrenzung" Then
                    varErgebnis(lngTMP1, 18) = "Pattern-Grenzwert: " & strWert & "; externe niedrigere Limits bleiben wirksam."
                Else
                    varErgebnis(lngTMP1, 18) = "Aktive Startoption: " & strName & "."
                End If
            End If
        Else
            'Auch Kommentare, Leerraum und Quotierung beenden den Startblock.
            blnAnfang = False
        End If
    Next lngTMP1
End Sub
' ----------------------------------------------------------------------
' Ordnet einer Gruppenkennung die zugehörige Ergebniszeile zu.
' ----------------------------------------------------------------------
Private Sub RegistriereGruppenzeile( _
    ByRef objLexikon As Object, _
    ByVal strSchluessel As String, _
    ByVal lngGruppenzeile As Long)
    Dim colZeilen As Collection
    If objLexikon.Exists(strSchluessel) Then
        Set colZeilen = objLexikon(strSchluessel)
    Else
        Set colZeilen = New Collection
        objLexikon.Add strSchluessel, colZeilen
    End If
    colZeilen.Add lngGruppenzeile
End Sub
' ----------------------------------------------------------------------
' Zerlegt den Ausdruck von links nach rechts; dynamische Erkennung vor
' indizierter statischer Suche. Positionen und Längen beziehen sich auf VBA-
' UTF-16-Einheiten.
' ----------------------------------------------------------------------
Private Function TokenizePattern( _
    ByVal strAusdruck As String, _
    ByRef varLexikon As Variant, _
    ByVal objLexikonIndex As Object, _
    ByRef varUnicodeLexikon As Variant) As Variant
    Dim avarErgebnis() As Variant
    Dim avarAusgabe() As Variant
    Dim lngPos As Long
    Dim lngTMP1 As Long
    Dim lngTMP2 As Long
    Dim lngTMP3 As Long
    Dim varKandidat As Variant
    Dim colKandidaten As Collection
    Dim strSchluessel As String
    Dim lngTreffer As Long
    Dim lngPrioritaet As Long
    Dim strToken As String
    Dim strKategorie As String
    Dim strErklaerung As String
    Dim strKontext As String
    Dim blnInKlasse As Boolean
    Dim blnKlassenanfang As Boolean
    Dim blnNegierungMoeglich As Boolean
    Dim blnQuotiert As Boolean
    Dim blnKontextOK As Boolean
    Dim blnDynamisch As Boolean
    Dim lngModifikatoren As Long
    Dim alngStapelModifikatoren() As Long
    Dim lngGruppenTiefe As Long
    Dim strZeilenende As String
    ReDim avarErgebnis(1 To Len(strAusdruck) + 2, 1 To 4)
    lngTMP3 = 2
    avarErgebnis(1, 1) = "Pattern"
    avarErgebnis(1, 2) = strAusdruck
    avarErgebnis(1, 3) = vbNullString
    avarErgebnis(1, 4) = vbNullString
    avarErgebnis(2, 1) = "Position"
    avarErgebnis(2, 2) = "Token"
    avarErgebnis(2, 3) = "Kategorie"
    avarErgebnis(2, 4) = "Erklärung"
    strZeilenende = GetZeilenende(strAusdruck)
    lngPos = 1
    ReDim alngStapelModifikatoren(1 To Len(strAusdruck) + 1)
    Do While lngPos <= Len(strAusdruck)
        lngTreffer = 0
        lngPrioritaet = -1
        strToken = vbNullString
        strKategorie = vbNullString
        strErklaerung = vbNullString
        blnDynamisch = False
        'Aktuellen Kontext bestimmen
        If blnQuotiert Then
            strKontext = "Quotiert"
        ElseIf blnKlassenanfang Then
            strKontext = "Klassenanfang"
        ElseIf blnInKlasse Then
            strKontext = "Klasse"
        Else
            strKontext = "Außerhalb"
        End If
        'Sonderfälle am Anfang einer Zeichenklasse
        If blnInKlasse And Not blnQuotiert Then
            Select Case Mid$(strAusdruck, lngPos, 1)
                Case "^"
                    If blnNegierungMoeglich Then
                        strToken = "^"
                        strKategorie = "Negierung"
                        strErklaerung = "Negiert die Zeichenklasse."
                        blnDynamisch = True
                    End If
                Case "]"
                    If blnKlassenanfang Then
                        strToken = "]"
                        strKategorie = "Literal"
                        strErklaerung = "Das tatsächliche Zeichen ]."
                        blnDynamisch = True
                    End If
            End Select
        End If
        'Dynamischen Token suchen
        If Not blnDynamisch Then
            blnDynamisch = GetDynamicToken(strAusdruck, lngPos, blnInKlasse, blnQuotiert, lngModifikatoren, strZeilenende, varUnicodeLexikon, strToken, strKategorie, strErklaerung)
        End If
        If Not blnDynamisch Then
            'Passenden Eintrag im Lexikon suchen
            strSchluessel = Mid$(strAusdruck, lngPos, 1)
            If objLexikonIndex.Exists(strSchluessel) Then
                Set colKandidaten = objLexikonIndex(strSchluessel)
                For Each varKandidat In colKandidaten
                    lngTMP1 = CLng(varKandidat)
                    strToken = CStr(varLexikon(lngTMP1, 1))
                    blnKontextOK = KontextPasst(CStr(varLexikon(lngTMP1, 3)), strKontext)
                    If blnKontextOK And Len(strToken) > 0 Then
                        If StrComp(Mid$(strAusdruck, lngPos, Len(strToken)), strToken, vbBinaryCompare) = 0 Then
                            If CLng(varLexikon(lngTMP1, 4)) > lngPrioritaet Then
                                lngTreffer = lngTMP1
                                lngPrioritaet = CLng(varLexikon(lngTMP1, 4))
                            End If
                        End If
                    End If
                Next varKandidat
            End If
            If lngTreffer > 0 Then
                strToken = CStr(varLexikon(lngTreffer, 1))
                strKategorie = CStr(varLexikon(lngTreffer, 2))
                strErklaerung = CStr(varLexikon(lngTreffer, 5))
            Else
                strToken = Mid$(strAusdruck, lngPos, 1)
                If strToken = "\" And Not blnQuotiert Then
                    strToken = Mid$(strAusdruck, lngPos, 2)
                    If Len(strToken) = 1 Then
                        strKategorie = "Fehler"
                        strErklaerung = "Maskierungszeichen ohne Folgezeichen."
                    Else
                        strKategorie = "Unbekannt"
                        strErklaerung = "Escape-Sequenz noch nicht ausgewertet."
                    End If
                Else
                    strKategorie = "Literal"
                    Select Case strToken
                        Case " "
                            strErklaerung = "Ein Leerzeichen."
                        Case vbTab
                            strErklaerung = "Ein Tabulator."
                        Case "-"
                            strErklaerung = "Ein Bindestrich."
                        Case Else
                            strErklaerung = "Das tatsächliche Zeichen: " & strToken
                    End Select
                End If
            End If
        End If
        'Kontextabhängige Korrekturen
        If blnInKlasse And Not blnQuotiert Then
            Select Case strToken
                Case "^"
                    If Not blnNegierungMoeglich Then
                        strKategorie = "Literal"
                        strErklaerung = "Das tatsächliche Zeichen ^."
                    End If
                Case "-"
                    strKategorie = "Literal"
                    strErklaerung = "Ein literaler Bindestrich."
                Case "]"
                    If blnKlassenanfang Then
                        strKategorie = "Literal"
                        strErklaerung = "Das tatsächliche Zeichen ]."
                    End If
            End Select
        End If
        'Sicherheitsprüfung gegen leere Token
        If Len(strToken) = 0 Then
            strToken = Mid$(strAusdruck, lngPos, 1)
            strKategorie = "Fehler"
            strErklaerung = "Interner Tokenisierungsfehler: leerer Token."
        End If
        AktualisiereTokenizerModifikatoren strToken, strKategorie, blnInKlasse, blnQuotiert, lngModifikatoren, lngGruppenTiefe, alngStapelModifikatoren
        'Ergebnis schreiben
        lngTMP3 = lngTMP3 + 1
        avarErgebnis(lngTMP3, 1) = lngPos
        avarErgebnis(lngTMP3, 2) = strToken
        avarErgebnis(lngTMP3, 3) = strKategorie
        avarErgebnis(lngTMP3, 4) = strErklaerung
                'Kontext für den nächsten Token aktualisieren
        If strKategorie <> "Ignoriert" And strKategorie <> "Kommentar" Then
            If blnQuotiert Then
                If strToken = "\E" Then
                    blnQuotiert = False
                ElseIf blnInKlasse Then
                    blnKlassenanfang = False
                    blnNegierungMoeglich = False
                End If
            ElseIf strToken = "\Q" Then
                blnQuotiert = True
                blnNegierungMoeglich = False
            ElseIf blnInKlasse Then
                Select Case strToken
                    Case "^"
                        If blnNegierungMoeglich Then
                            blnNegierungMoeglich = False
                        Else
                            blnKlassenanfang = False
                        End If
                    Case "]"
                        If Not blnKlassenanfang Then
                            blnInKlasse = False
                        End If
                        blnKlassenanfang = False
                        blnNegierungMoeglich = False
                    Case Else
                        blnKlassenanfang = False
                        blnNegierungMoeglich = False
                End Select
            ElseIf strToken = "[" Then
                blnInKlasse = True
                blnKlassenanfang = True
                blnNegierungMoeglich = True
            End If
        End If
        lngPos = lngPos + Len(strToken)
    Loop
    'Array auf tatsächliche Größe reduzieren
    ReDim avarAusgabe(1 To lngTMP3, 1 To 4)
    For lngTMP1 = 1 To lngTMP3
        For lngTMP2 = 1 To 4
            avarAusgabe(lngTMP1, lngTMP2) = avarErgebnis(lngTMP1, lngTMP2)
        Next lngTMP2
    Next lngTMP1
    TokenizePattern = avarAusgabe
End Function
' ----------------------------------------------------------------------
' Überspringt im erweiterten Modus ignorierbare Zeichen.
' ----------------------------------------------------------------------
Private Function UeberspringeErweitert(ByVal strAusdruck As String, ByVal lngPos As Long, _
                                      ByVal lngModifikatoren As Long, ByVal strZeilenende As String) As Long
    Dim strToken As String, strKategorie As String, strErklaerung As String
    Do While lngPos <= Len(strAusdruck)
        If Not GetExtendedToken(strAusdruck, lngPos, False, False, lngModifikatoren, strZeilenende, strToken, strKategorie, strErklaerung) Then Exit Do
        lngPos = lngPos + Len(strToken)
    Loop
    UeberspringeErweitert = lngPos
End Function
' ----------------------------------------------------------------------
' Ermittelt die Position nach horizontalem Leerraum.
' ----------------------------------------------------------------------
Private Function UeberspringeHorizontal(ByVal strAusdruck As String, ByVal lngPos As Long) As Long
    Do While lngPos <= Len(strAusdruck)
        Select Case Mid$(strAusdruck, lngPos, 1)
            Case " ", vbTab: lngPos = lngPos + 1
            Case Else: Exit Do
        End Select
    Loop
    UeberspringeHorizontal = lngPos
End Function
' ----------------------------------------------------------------------
' Formatiert einen Codepoint als hexadezimale Unicode-Angabe.
' ----------------------------------------------------------------------
Private Function UnicodeHex( _
    ByVal lngCodepoint As Long) As String
    Dim strHexText As String
    strHexText = Hex$(lngCodepoint)
    If Len(strHexText) < 4 Then
        strHexText = Right$("0000" & strHexText, 4)
    End If
    UnicodeHex = "U+" & strHexText
End Function
' ----------------------------------------------------------------------
' Vergleicht dezimale Ganzzahltexte ohne numerischen Überlauf; führende
' Nullen werden berücksichtigt.
' ----------------------------------------------------------------------
Private Function VergleicheGanzzahlen( _
    ByVal strZahl1 As String, _
    ByVal strZahl2 As String) As Long
    Dim lngTMP1 As Long
    'Führende Nullen entfernen
    lngTMP1 = 1
    Do While lngTMP1 < Len(strZahl1)
        If Mid$(strZahl1, lngTMP1, 1) <> "0" Then Exit Do
        lngTMP1 = lngTMP1 + 1
    Loop
    strZahl1 = Mid$(strZahl1, lngTMP1)
    lngTMP1 = 1
    Do While lngTMP1 < Len(strZahl2)
        If Mid$(strZahl2, lngTMP1, 1) <> "0" Then Exit Do
        lngTMP1 = lngTMP1 + 1
    Loop
    strZahl2 = Mid$(strZahl2, lngTMP1)
    'Zahlen vergleichen
    If Len(strZahl1) < Len(strZahl2) Then
        VergleicheGanzzahlen = -1
    ElseIf Len(strZahl1) > Len(strZahl2) Then
        VergleicheGanzzahlen = 1
    Else
        VergleicheGanzzahlen = StrComp(strZahl1, strZahl2, vbBinaryCompare)
    End If
End Function
' ----------------------------------------------------------------------
' Zerlegt eine numerische Escape-Folge in Oktalanteil und verbleibende
' Zeichen.
' ----------------------------------------------------------------------
Private Function ZerlegeOktalfolge( _
    ByVal strZiffernfolge As String, _
    ByRef strOktalTeil As String, _
    ByRef lngCodepoint As Long, _
    ByRef strLiteralerRest As String) As Boolean
    Dim lngTMP1 As Long
    Dim strZeichen As String
    strOktalTeil = vbNullString
    strLiteralerRest = vbNullString
    lngCodepoint = 0
    For lngTMP1 = 1 To Len(strZiffernfolge)
        If lngTMP1 > 3 Then Exit For
        strZeichen = Mid$(strZiffernfolge, lngTMP1, 1)
        If Not strZeichen Like "[0-7]" Then Exit For
        strOktalTeil = strOktalTeil & strZeichen
        lngCodepoint = lngCodepoint * 8 + CLng(strZeichen)
    Next lngTMP1
    If Len(strOktalTeil) = 0 Then Exit Function
    strLiteralerRest = Mid$(strZiffernfolge, Len(strOktalTeil) + 1)
    ZerlegeOktalfolge = True
End Function
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0023",
                .Category = DemoCategory.Vba,
                .Title = "UserForm - Skalieren - Steuerelemente am Rand...",
                .Tags = {"userform", "vba", "slider", "bildlaufleisten", "skalieren", "anpassen"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Eine UserForm wird vergrößert oder verkleinert.
Werden Steuerelemente anhand der Außenmaße skaliert, kann ihre Position im Innenbereich vom erwarteten Ergebnis abweichen.
Rahmen und Titelleiste wachsen nicht proportional mit.

UF_UserForm_Skalieren.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modStart
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Public Sub Main_1()
    Application.Goto Tabelle1.Range("A1"), True
    frmBildlaufleiste.Show False
End Sub
Public Sub Main_2()
    Application.Goto Tabelle1.Range("A1"), True
    frmSlider.Show False
End Sub

' modSkalierung
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ======================================================================
' Skalierungsdemo | P5F - Quellcodedokumentation
' Gemeinsame Logik für Bildlaufleisten und ActiveX-Slider.
' Alle geometrischen Maße in Punkten, nicht Pixeln.
' Keine direkte Abhängigkeit von MSComctlLib in diesem Modul.
' ======================================================================
' Die Enum-Werte entsprechen den nullbasierten ComboBox-Indizes.
Public Enum SkalierungsMethode
    skAussenmasse = 0
    skInnenmasse = 1
    skMittelpunkt = 2
    skZentrierung = 3
End Enum
' Außenmaße enthalten Rahmen und Titelleiste; Innenmaße beschreiben die
' für Steuerelemente verfügbare Fläche.
Public Type TFormMasse
    Breite As Double
    Hoehe As Double
    InnenBreite As Double
    InnenHoehe As Double
End Type
' Originalgeometrie je Steuerelement. Keine fortlaufende Skalierung
' der bereits veränderten Maße, um Rundungsdrift zu vermeiden.
Public Type TControlMasse
    Links As Double
    Oben As Double
    Breite As Double
    Hoehe As Double
End Type
' Ganzzahlige Istwerte und Grenzen für die vier Regler.
Public Type TReglerGrenzen
    x As Long
    y As Long
    W As Long
    H As Long
    MaxX As Long
    MaxY As Long
    MinW As Long
    MinH As Long
    MaxW As Long
    MaxH As Long
End Type
' ----------------------------------------------------------------------
' Speichert Außen- und Innenmaße als unveränderliche Berechnungsbasis.
' ----------------------------------------------------------------------
Public Sub FormMasseSpeichern( _
    ByVal frm As Object, _
    ByRef Original As TFormMasse)
    With Original
        .Breite = frm.Width
        .Hoehe = frm.Height
        .InnenBreite = frm.InsideWidth
        .InnenHoehe = frm.InsideHeight
    End With
End Sub
' ----------------------------------------------------------------------
' Speichert Position und Größe eines Steuerelements vor der ersten Skalierung.
' ----------------------------------------------------------------------
Public Sub ControlMasseSpeichern( _
    ByVal ctl As MSForms.Control, _
    ByRef Original As TControlMasse)
    With Original
        .Links = ctl.Left
        .Oben = ctl.Top
        .Breite = ctl.Width
        .Hoehe = ctl.Height
    End With
End Sub
' ----------------------------------------------------------------------
' Berechnet Position und Größe aus den Originalmaßen.
' AbstandX/Y wirken nur bei absoluter Zentrierung; alle Maße in Punkten.
' frm ist bewusst Object: der Zugriff auf Width über MSForms.UserForm
' führte im Entwicklungstest zu Laufzeitfehler 438.
' ----------------------------------------------------------------------
Public Sub SteuerelementSkalieren( _
    ByVal frm As Object, _
    ByVal ctl As MSForms.Control, _
    ByVal Methode As SkalierungsMethode, _
    ByRef Form0 As TFormMasse, _
    ByRef Control0 As TControlMasse, _
    Optional ByVal AbstandX As Double = 0, _
    Optional ByVal AbstandY As Double = 0)
    Dim W As Double, H As Double
    Dim fx As Double, fy As Double
    Dim l As Double, t As Double
    Dim bw As Double, bh As Double
    W = frm.InsideWidth
    H = frm.InsideHeight
    With Control0
        Select Case Methode
            ' Position und Größe proportional zu den Außenmaßen.
            ' Rahmen und Titelleiste wachsen nicht proportional mit.
            Case skAussenmasse
                fx = frm.Width / Form0.Breite
                fy = frm.Height / Form0.Hoehe
                l = .Links * fx
                t = .Oben * fy
                bw = .Breite * fx
                bh = .Hoehe * fy
            ' Position und Größe proportional zur tatsächlichen Innenfläche.
            Case skInnenmasse
                fx = W / Form0.InnenBreite
                fy = H / Form0.InnenHoehe
                l = .Links * fx
                t = .Oben * fy
                bw = .Breite * fx
                bh = .Hoehe * fy
            ' Originalmittelpunkt proportional verschieben und die halbe
            ' Originalgröße abziehen; die Buttonabmessungen bleiben konstant.
            Case skMittelpunkt
                fx = W / Form0.InnenBreite
                fy = H / Form0.InnenHoehe
                l = (.Links + .Breite / 2) * fx - .Breite / 2
                t = (.Oben + .Hoehe / 2) * fy - .Hoehe / 2
                bw = .Breite
                bh = .Hoehe
            ' Absolute Innenmitte mit optionalem festem Abstand.
            ' Die ursprüngliche Position spielt hier keine Rolle.
            Case skZentrierung
                l = (W - .Breite) / 2 + AbstandX
                t = (H - .Hoehe) / 2 + AbstandY
                bw = .Breite
                bh = .Hoehe
            Case Else
                Exit Sub
        End Select
    End With
    ctl.Move l, t, bw, bh
End Sub
' ----------------------------------------------------------------------
' Begrenzt zuerst die Größe, dann die Position relativ zum Excel-Fenster.
' Wird nur bei Synchronisierung bzw. Reset ausgeführt, nicht permanent.
' ----------------------------------------------------------------------
Public Sub FensterBegrenzen(ByVal frm As Object)
    Dim ew As Long, eh As Long
    Dim x As Double, y As Double
    ew = Int(Application.Width)
    eh = Int(Application.Height)
    If ew <= 0 Or eh <= 0 Then Exit Sub
    With frm
        'UserForm darf nicht groesser als Excel sein
        .Width = Application.Min(.Width, ew)
        .Height = Application.Min(.Height, eh)
        'Relative Position innerhalb von Excel
        x = .Left - Application.Left
        y = .Top - Application.Top
        'Position begrenzen
        x = Application.Max(0, Application.Min(x, ew - .Width))
        y = Application.Max(0, Application.Min(y, eh - .Height))
        .Left = Application.Left + x
        .Top = Application.Top + y
    End With
End Sub
' ----------------------------------------------------------------------
' Ermittelt aktuelle ganzzahlige Reglerwerte und zulässige Grenzen.
' Position und Größe teilen sich den verfügbaren Platz im Excel-Fenster.
' ----------------------------------------------------------------------
Public Sub ReglerGrenzenBerechnen( _
    ByVal frm As Object, _
    ByRef G As TReglerGrenzen)
    Dim ew As Long, eh As Long
    ew = Int(Application.Width)
    eh = Int(Application.Height)
    With G
        .x = CLng(frm.Left - Application.Left)
        .y = CLng(frm.Top - Application.Top)
        .W = CLng(frm.Width)
        .H = CLng(frm.Height)
        ' Bewegungsspielraum = Excel-Abmessung minus aktuelle Fenstergröße.
        .MaxX = Application.Max(0, ew - .W)
        .MaxY = Application.Max(0, eh - .H)
        ' Maximale Größe = verbleibender Platz ab aktueller Position.
        .MaxW = Application.Max(1, ew - .x)
        .MaxH = Application.Max(1, eh - .y)
        ' Reguläre Mindestgröße 240 x 200; bei Platzmangel oder bereits
        ' kleinerem Fenster wird die Untergrenze entsprechend reduziert.
        .MinW = Application.Min(240, .MaxW, .W)
        .MinH = Application.Min(200, .MaxH, .H)
    End With
End Sub
' ----------------------------------------------------------------------
' Aktualisiert beide Reglertypen über ihre gemeinsamen Eigenschaften.
' lo/hi sind die Zielgrenzen, v der gewünschte Wert.
' ----------------------------------------------------------------------
Public Sub ReglerAktualisieren( _
    ByVal ctl As Object, _
    ByVal lo As Long, _
    ByVal hi As Long, _
    ByVal v As Long)
    Dim Aktiv As Boolean
    v = Application.Max(lo, Application.Min(v, hi))
    Aktiv = (lo < hi)
    ' Bei fehlendem Spielraum bleibt der Regler deaktiviert.
    ' Ein künstlicher Bereich vermeidet identische Min-/Max-Werte.
    If lo = hi Then hi = lo + 1
    With ctl
        'Bisherigen Bereich bei Bedarf erweitern
        If lo < .Min Then .Min = lo
        If hi > .Max Then .Max = hi
        'Wert nur bei Aenderung setzen
        ' Zuerst einen im alten (erweiterten) und neuen Bereich gültigen
        ' Wert setzen, erst danach die endgültigen Grenzen verengen.
        If .Value <> v Then .Value = v
        'Endgueltige Grenzen setzen
        If .Max <> hi Then .Max = hi
        If .Min <> lo Then .Min = lo
        'Status nur bei Aenderung setzen
        If .Enabled <> Aktiv Then .Enabled = Aktiv
    End With
End Sub
' ----------------------------------------------------------------------
' Stellt die Originalgröße und die linke obere Ecke des aktuellen
' Excel-Fensters wieder her; die Methode bleibt hier unverändert.
' ----------------------------------------------------------------------
Public Sub FensterZuruecksetzen( _
    ByVal frm As Object, _
    ByRef Original As TFormMasse)
    With frm
        .Left = Application.Left
        .Top = Application.Top
        .Width = Original.Breite
        .Height = Original.Hoehe
    End With
    FensterBegrenzen frm
End Sub
' ----------------------------------------------------------------------
' Zeigt Faktoren, aktuelle Buttonmaße und Mittelpunktabweichung an.
' Negative Abweichungen bedeuten links bzw. oberhalb der Innenmitte.
' ----------------------------------------------------------------------
Public Sub WerteAnzeigen(ByVal frm As Object, ByVal ctl As MSForms.Control, _
    ByRef Form0 As TFormMasse)
    MsgBox "Aussenfaktor X/Y: " & Format(frm.Width / Form0.Breite, "0.0000") & " / " & Format(frm.Height / Form0.Hoehe, "0.0000") & vbCrLf & "Innenfaktor X/Y: " & Format(frm.InsideWidth / Form0.InnenBreite, "0.0000") & " / " & Format(frm.InsideHeight / Form0.InnenHoehe, "0.0000") & vbCrLf & vbCrLf & "Button Left/Top: " & Format(ctl.Left, "0.00") & " / " & Format(ctl.Top, "0.00") & vbCrLf & "Button Width/Height: " & Format(ctl.Width, "0.00") & " / " & Format(ctl.Height, "0.00") & vbCrLf & "Abweichung von Mitte X/Y: " & Format(ctl.Left + ctl.Width / 2 - frm.InsideWidth / 2, "0.00") & " / " & Format(ctl.Top + ctl.Height / 2 - frm.InsideHeight / 2, "0.00"), vbInformation, ctl.Caption
End Sub
' ----------------------------------------------------------------------
' Legt gemeinsame Ausgangsgröße und Position beider UserForms fest.
' ----------------------------------------------------------------------
Public Sub DemoFensterInitialisieren(ByVal frm As Object, ByVal Titel As String)
    With frm
        .Caption = Titel
        .StartUpPosition = 0
        .Width = 300
        .Height = 270
        .Left = Application.Left
        .Top = Application.Top
    End With
End Sub
' ----------------------------------------------------------------------
' Erzeugt die gemeinsamen Steuerelemente zur Laufzeit.
' Die ByRef-Parameter liefern die Objektreferenzen an die UserForm zurück.
' ----------------------------------------------------------------------
Public Sub DemoControlsInitialisieren(ByVal frm As Object, _
    ByRef cbo As MSForms.ComboBox, ByRef lbl As MSForms.Label, _
    ByRef cmd As MSForms.CommandButton, ByRef cmdTest As MSForms.CommandButton, _
    ByRef cmdReset As MSForms.CommandButton, ByRef cmdResetAlles As MSForms.CommandButton)
    'Auswahl der Skalierungsmethode
    ' Reihenfolge der Einträge muss mit SkalierungsMethode übereinstimmen.
    Set cbo = frm.Controls.Add("Forms.ComboBox.1")
    With cbo
        .Style = fmStyleDropDownList
        .AddItem "1 - Außenmaße"
        .AddItem "2 - Innenmaße"
        .AddItem "3 - Mittelpunkt"
        .AddItem "4 - Zentrierung"
        .ListIndex = 0
    End With
    'Informationsanzeige
    Set lbl = frm.Controls.Add("Forms.Label.1")
    'Button erstellen
    Set cmd = frm.Controls.Add("Forms.CommandButton.1")
    With cmd
        .Caption = "Werte"
        .BackColor = vbGreen
        .Width = 60
        .Height = 24
        .Left = (frm.InsideWidth - .Width) / 2
        .Top = (frm.InsideHeight - .Height) / 2
    End With
    'Zweiten Button erstellen
    ' Außermittige Ausgangsposition macht Methode 3 und 4 unterscheidbar.
    Set cmdTest = frm.Controls.Add("Forms.CommandButton.1")
    With cmdTest
        .Caption = "Test"
        .BackColor = vbYellow
        .Width = 60
        .Height = 24
        .Left = 30
        .Top = 75
    End With
    'Reset-Buttons erstellen
    Set cmdReset = frm.Controls.Add("Forms.CommandButton.1", "cmdReset")
    With cmdReset
        .Caption = "Reset Position/Groesse"
        .ControlTipText = "Position und Groesse zuruecksetzen"
    End With
    Set cmdResetAlles = frm.Controls.Add("Forms.CommandButton.1", "cmdResetAlles")
    With cmdResetAlles
        .Caption = "Reset Alles"
        .ControlTipText = "Auch Skalierungsmethode zuruecksetzen"
    End With
End Sub
' ----------------------------------------------------------------------
' Ordnet Bedien- und Anzeigeelemente im Innenbereich an und skaliert
' nur die beiden Demo-Buttons nach der ausgewählten Methode.
' ----------------------------------------------------------------------
Public Sub DemoLayout(ByVal frm As Object, _
    ByVal cbo As MSForms.ComboBox, ByVal lbl As MSForms.Label, _
    ByVal cmd As MSForms.CommandButton, ByVal cmdTest As MSForms.CommandButton, _
    ByVal cmdReset As MSForms.CommandButton, ByVal cmdResetAlles As MSForms.CommandButton, _
    ByRef Form0 As TFormMasse, ByRef Button0 As TControlMasse, _
    ByRef ButtonTest0 As TControlMasse)
    Dim W As Double, H As Double, ResetBreite As Double
    W = frm.InsideWidth
    H = frm.InsideHeight
    'ComboBox positionieren
    cbo.Move 20, 20, W - 40, 18
    ' Je 20 Punkte Außenabstand und 8 Punkte zwischen den Reset-Buttons.
    ResetBreite = (W - 48) / 2
    ' Reset-Buttons Position
    cmdReset.Move 20, 43, ResetBreite, 18
    cmdResetAlles.Move 28 + ResetBreite, 43, ResetBreite, 18
    'Steuerelement skalieren
    SteuerelementSkalieren frm, cmd, cbo.ListIndex, Form0, Button0
    'Gelben Button skalieren
    ' Nur bei Methode 4: 36 Punkte oberhalb der Mitte, damit die
    ' beiden Demo-Buttons nicht deckungsgleich angeordnet werden.
    SteuerelementSkalieren frm, cmdTest, cbo.ListIndex, Form0, ButtonTest0, 0, -36
    'Informationsanzeige
    lbl.Move 20, H - 48, W - 40, 30
    lbl.Caption = "Aussen: " & Format(frm.Width, "0.0") & " x " & Format(frm.Height, "0.0") & vbCrLf & "Innen: " & Format(W, "0.0") & " x " & Format(H, "0.0")
End Sub
' ----------------------------------------------------------------------
' Begrenzt das Fenster und gleicht alle vier Regler mit den Istmaßen ab.
' Die aufrufende UserForm muss dabei ihre Ereignisse absichern.
' ----------------------------------------------------------------------
Public Sub DemoReglerSynchronisieren(ByVal frm As Object, _
    ByVal ReglerX As Object, ByVal ReglerY As Object, _
    ByVal ReglerW As Object, ByVal ReglerH As Object)
    Dim Grenzen As TReglerGrenzen
    FensterBegrenzen frm
    ReglerGrenzenBerechnen frm, Grenzen
    With Grenzen
        ReglerAktualisieren ReglerX, 0, .MaxX, .x
        ReglerAktualisieren ReglerY, 0, .MaxY, .y
        ReglerAktualisieren ReglerW, .MinW, .MaxW, .W
        ReglerAktualisieren ReglerH, .MinH, .MaxH, .H
    End With
End Sub

' frmBildlaufleiste
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ======================================================================
' Skalierungsdemo | P5F - Quellcodedokumentation
' MSForms-Bildlaufleisten; kein zusätzlicher Slider-Verweis
' für diese UserForm selbst erforderlich.
' Gemeinsame Berechnungen und Bedienelemente: modSkalierung.
' X/Y verschieben, W/H ändern Breite und Höhe.
' ======================================================================
Private WithEvents sbX As MSForms.ScrollBar
Private WithEvents sbY As MSForms.ScrollBar
Private WithEvents sbW As MSForms.ScrollBar
Private WithEvents sbH As MSForms.ScrollBar
Private WithEvents cbo As MSForms.ComboBox
Private WithEvents cmd As MSForms.CommandButton
Private lbl As MSForms.Label
' Sperrt Ereignisse während der Initialisierung.
Private bereit As Boolean
Private WithEvents cmdTest As MSForms.CommandButton
' Originalmaße der Form und beider Demo-Buttons.
Private Form0 As TFormMasse
Private Button0 As TControlMasse
Private ButtonTest0 As TControlMasse
' Sperrt verschachtelte Ereignisse während Synchronisierung und Reset.
Private Aktualisierung As Boolean
Private WithEvents cmdReset As MSForms.CommandButton
Private WithEvents cmdResetAlles As MSForms.CommandButton
' ----------------------------------------------------------------------
' Erzeugt die Regler und gemeinsamen Steuerelemente zur Laufzeit.
' Erst nach Speicherung aller Originalmaße wird die Ereignislogik freigegeben.
' ----------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim Auswahl As MSForms.ComboBox
    Dim Werte As MSForms.CommandButton, Test As MSForms.CommandButton
    Dim ResetTaste As MSForms.CommandButton, ResetAlles As MSForms.CommandButton
    DemoFensterInitialisieren Me, "Skalierungsdemo - Bildlaufleisten"
    Set sbX = Me.Controls.Add("Forms.ScrollBar.1")
    Set sbY = Me.Controls.Add("Forms.ScrollBar.1")
    Set sbW = Me.Controls.Add("Forms.ScrollBar.1")
    Set sbH = Me.Controls.Add("Forms.ScrollBar.1")
    ScrollBarInit sbX, fmOrientationHorizontal, 0, CLng(Application.Width), 0
    ScrollBarInit sbY, fmOrientationVertical, 0, CLng(Application.Height), 0
    ScrollBarInit sbW, fmOrientationHorizontal, 240, CLng(Application.Max(300, Application.Width)), 300
    ScrollBarInit sbH, fmOrientationVertical, 200, CLng(Application.Max(270, Application.Height)), 270
    DemoControlsInitialisieren Me, Auswahl, lbl, Werte, Test, ResetTaste, ResetAlles
    ' Die zurückgegebenen Objekte an WithEvents-Variablen binden,
    ' damit die UserForm ihre Ereignisse empfangen kann.
    Set cbo = Auswahl
    Set cmd = Werte
    Set cmdTest = Test
    Set cmdReset = ResetTaste
    Set cmdResetAlles = ResetAlles
    FormMasseSpeichern Me, Form0
    ControlMasseSpeichern cmd, Button0
    ControlMasseSpeichern cmdTest, ButtonTest0
    ' Erst jetzt sind alle Objekte und Originalmaße verfügbar.
    bereit = True
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Initialisiert Ausrichtung, Wertebereich und Schrittweiten der MSForms-Bildlaufleiste.
' ----------------------------------------------------------------------
Private Sub ScrollBarInit( _
    ByVal s As MSForms.ScrollBar, _
    ByVal o As MSForms.fmOrientation, _
    ByVal lo As Long, _
    ByVal hi As Long, _
    ByVal v As Long)
    With s
        .Orientation = o
        .Min = lo
        .Max = hi
        .Value = v
        .SmallChange = 1
        .LargeChange = 10
    End With
End Sub
' ----------------------------------------------------------------------
' Positioniert die vier Regler am Innenrand und delegiert das übrige Layout.
' ----------------------------------------------------------------------
Private Sub LayoutDemo()
    Dim W As Double, H As Double
    If Not bereit Then Exit Sub
    W = Me.InsideWidth
    H = Me.InsideHeight
    'Bildlaufleisten positionieren
    sbX.Move 15, 0, W - 30, 15
    sbY.Move 0, 15, 15, H - 30
    sbW.Move 15, H - 15, W - 30, 15
    sbH.Move W - 15, 15, 15, H - 30
    DemoLayout Me, cbo, lbl, cmd, cmdTest, cmdReset, cmdResetAlles, Form0, Button0, ButtonTest0
End Sub
' ----------------------------------------------------------------------
' Synchronisiert Fenster, Regler und Layout. Die Sperre verhindert
' rekursive Ereignisaufrufe und wird auch im Fehlerfall aufgehoben.
' ----------------------------------------------------------------------
Private Sub ReglerSynchronisieren()
    If Not bereit Or Aktualisierung Then Exit Sub
    On Error GoTo Fehler
    ' Programmgesteuerte Änderungen können weitere Ereignisse auslösen.
    Aktualisierung = True
    DemoReglerSynchronisieren Me, sbX, sbY, sbW, sbH
    LayoutDemo
    ' Neuzeichnen gegen Grafikartefakte nach dem Verschieben der Controls.
    Me.Repaint
    Aktualisierung = False
    Exit Sub
Fehler:
    Aktualisierung = False
    MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbExclamation, "ReglerSynchronisieren"
End Sub
' ----------------------------------------------------------------------
' Setzt Position und Größe zurück; Alles=True setzt auch die Methode zurück.
' Zwischenzustände werden nicht einzeln synchronisiert.
' ----------------------------------------------------------------------
Private Sub ResetAusfuehren( _
    ByVal Alles As Boolean)
    If Not bereit Or Aktualisierung Then Exit Sub
    On Error GoTo Fehler
    ' Programmgesteuerte Änderungen können weitere Ereignisse auslösen.
    Aktualisierung = True
    ' Resize- und Change-Ereignisse bleiben während des Reset gesperrt.
    FensterZuruecksetzen Me, Form0
    If Alles Then cbo.ListIndex = skAussenmasse
    Aktualisierung = False
    ReglerSynchronisieren
    Exit Sub
Fehler:
    Aktualisierung = False
    MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbExclamation, "ResetAusfuehren"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Application.Goto Tabelle2.Range("A1"), True
End Sub
' ----------------------------------------------------------------------
' Reagiert auf Größenänderungen, sofern keine Aktualisierung läuft.
' ----------------------------------------------------------------------
Private Sub UserForm_Resize()
    If Not bereit Or Aktualisierung Then Exit Sub
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Wendet die gewählte Skalierungsmethode auf die Demo-Buttons an.
' ----------------------------------------------------------------------
Private Sub cbo_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    LayoutDemo
    ' Neuzeichnen gegen Grafikartefakte nach dem Verschieben der Controls.
    Me.Repaint
End Sub
' ----------------------------------------------------------------------
' Übernimmt die horizontale Position relativ zu Excel und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub sbX_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Left = Application.Left + sbX.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Übernimmt die vertikale Position relativ zu Excel und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub sbY_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Top = Application.Top + sbY.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Übernimmt die Fensterbreite und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub sbW_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Width = sbW.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Übernimmt die Fensterhöhe und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub sbH_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Height = sbH.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Ermöglicht die sichtbare Größenänderung bereits während des Ziehens.
' ----------------------------------------------------------------------
' Für X/Y bewusst kein Scroll-Handler: der Regler würde sich
' beim Verschieben unter dem Mauszeiger bewegen und kann zittern.
Private Sub sbW_Scroll()
    sbW_Change
End Sub
' ----------------------------------------------------------------------
' Ermöglicht die sichtbare Größenänderung bereits während des Ziehens.
' ----------------------------------------------------------------------
Private Sub sbH_Scroll()
    sbH_Change
End Sub
' ----------------------------------------------------------------------
' Zeigt die aktuellen Messwerte des grünen Buttons.
' ----------------------------------------------------------------------
Private Sub cmd_Click()
    WerteAnzeigen Me, cmd, Form0
End Sub
' ----------------------------------------------------------------------
' Zeigt die aktuellen Messwerte des gelben Buttons.
' ----------------------------------------------------------------------
Private Sub cmdTest_Click()
    WerteAnzeigen Me, cmdTest, Form0
End Sub
' ----------------------------------------------------------------------
' Setzt Position und Größe zurück, behält die Methode bei.
' ----------------------------------------------------------------------
Private Sub cmdReset_Click()
    ResetAusfuehren False
End Sub
' ----------------------------------------------------------------------
' Setzt Position, Größe und Skalierungsmethode zurück.
' ----------------------------------------------------------------------
Private Sub cmdResetAlles_Click()
    ResetAusfuehren True
End Sub

' frmSlider
Option Explicit
' Excel -VSTO - Toolbox
' Power Query, VBA und Formel - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
' ======================================================================
' Skalierungsdemo | P5F - Quellcodedokumentation
' ActiveX-Slider: Microsoft Windows Common Controls 6.0;
' Verweis auf MSComctlLib und verfügbares Slider-Control erforderlich.
' Gemeinsame Berechnungen und Bedienelemente: modSkalierung.
' X/Y verschieben, W/H ändern Breite und Höhe.
' ======================================================================
Private WithEvents slX As MSComctlLib.Slider
Private WithEvents slY As MSComctlLib.Slider
Private WithEvents slW As MSComctlLib.Slider
Private WithEvents slH As MSComctlLib.Slider
Private WithEvents cbo As MSForms.ComboBox
Private WithEvents cmd As MSForms.CommandButton
Private lbl As MSForms.Label
' Sperrt Ereignisse während der Initialisierung.
Private bereit As Boolean
' Explizite Orientierungswerte des ActiveX-Sliders.
Private Const SliderHorizontal As Long = 0
Private Const SliderVertikal As Long = 1
Private WithEvents cmdTest As MSForms.CommandButton
' Originalmaße der Form und beider Demo-Buttons.
Private Form0 As TFormMasse
Private Button0 As TControlMasse
Private ButtonTest0 As TControlMasse
' Sperrt verschachtelte Ereignisse während Synchronisierung und Reset.
Private Aktualisierung As Boolean
Private WithEvents cmdReset As MSForms.CommandButton
Private WithEvents cmdResetAlles As MSForms.CommandButton
' ----------------------------------------------------------------------
' Erzeugt die Regler und gemeinsamen Steuerelemente zur Laufzeit.
' Erst nach Speicherung aller Originalmaße wird die Ereignislogik freigegeben.
' ----------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim Auswahl As MSForms.ComboBox
    Dim Werte As MSForms.CommandButton, Test As MSForms.CommandButton
    Dim ResetTaste As MSForms.CommandButton, ResetAlles As MSForms.CommandButton
    DemoFensterInitialisieren Me, "Skalierungsdemo - Slider"
    Set slX = Me.Controls.Add("MSComctlLib.Slider.2", "SliderX")
    Set slY = Me.Controls.Add("MSComctlLib.Slider.2", "SliderY")
    Set slW = Me.Controls.Add("MSComctlLib.Slider.2", "SliderW")
    Set slH = Me.Controls.Add("MSComctlLib.Slider.2", "SliderH")
    'Slider initialisieren
    SliderInit slX, SliderHorizontal, 0, CLng(Application.Width), 0
    SliderInit slY, SliderVertikal, 0, CLng(Application.Height), 0
    SliderInit slW, SliderHorizontal, 240, CLng(Application.Max(300, Application.Width)), 300
    SliderInit slH, SliderVertikal, 200, CLng(Application.Max(270, Application.Height)), 270
    DemoControlsInitialisieren Me, Auswahl, lbl, Werte, Test, ResetTaste, ResetAlles
    ' Die zurückgegebenen Objekte an WithEvents-Variablen binden,
    ' damit die UserForm ihre Ereignisse empfangen kann.
    Set cbo = Auswahl
    Set cmd = Werte
    Set cmdTest = Test
    Set cmdReset = ResetTaste
    Set cmdResetAlles = ResetAlles
    FormMasseSpeichern Me, Form0
    ControlMasseSpeichern cmd, Button0
    ControlMasseSpeichern cmdTest, ButtonTest0
    ' Erst jetzt sind alle Objekte und Originalmaße verfügbar.
    bereit = True
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Initialisiert den ActiveX-Slider. Die Reihenfolge der Grenzen ist wichtig.
' ----------------------------------------------------------------------
Private Sub SliderInit( _
    ByVal s As MSComctlLib.Slider, _
    ByVal o As Long, _
    ByVal lo As Long, _
    ByVal hi As Long, _
    ByVal v As Long)
    With s
        .Orientation = o
        ' Standardbereich des Sliders zunächst erweitern, dann Value setzen.
        ' Min erst danach erhöhen, sonst droht Fehler 380.
        .Max = hi
        .Value = v
        .Min = lo
        .SmallChange = 1
        .LargeChange = 10
        .TickStyle = sldNoTicks
    End With
End Sub
' ----------------------------------------------------------------------
' Positioniert die vier Regler am Innenrand und delegiert das übrige Layout.
' ----------------------------------------------------------------------
Private Sub LayoutDemo()
    Dim W As Double, H As Double
    If Not bereit Then Exit Sub
    W = Me.InsideWidth
    H = Me.InsideHeight
    'Slider positionieren
    ' Geometrie über die Controls-Auflistung der UserForm setzen.
    Me.Controls("SliderX").Move 15, 0, W - 30, 15
    Me.Controls("SliderY").Move 0, 15, 15, H - 30
    Me.Controls("SliderW").Move 15, H - 15, W - 30, 15
    Me.Controls("SliderH").Move W - 15, 15, 15, H - 30
    DemoLayout Me, cbo, lbl, cmd, cmdTest, cmdReset, cmdResetAlles, Form0, Button0, ButtonTest0
End Sub
' ----------------------------------------------------------------------
' Synchronisiert Fenster, Regler und Layout. Die Sperre verhindert
' rekursive Ereignisaufrufe und wird auch im Fehlerfall aufgehoben.
' ----------------------------------------------------------------------
Private Sub ReglerSynchronisieren()
    If Not bereit Or Aktualisierung Then Exit Sub
    On Error GoTo Fehler
    ' Programmgesteuerte Änderungen können weitere Ereignisse auslösen.
    Aktualisierung = True
    DemoReglerSynchronisieren Me, slX, slY, slW, slH
    LayoutDemo
    ' Neuzeichnen gegen Grafikartefakte nach dem Verschieben der Controls.
    Me.Repaint
    Aktualisierung = False
    Exit Sub
Fehler:
    Aktualisierung = False
    MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbExclamation, "ReglerSynchronisieren"
End Sub
' ----------------------------------------------------------------------
' Setzt Position und Größe zurück; Alles=True setzt auch die Methode zurück.
' Zwischenzustände werden nicht einzeln synchronisiert.
' ----------------------------------------------------------------------
Private Sub ResetAusfuehren( _
    ByVal Alles As Boolean)
    If Not bereit Or Aktualisierung Then Exit Sub
    On Error GoTo Fehler
    ' Programmgesteuerte Änderungen können weitere Ereignisse auslösen.
    Aktualisierung = True
    ' Resize- und Change-Ereignisse bleiben während des Reset gesperrt.
    FensterZuruecksetzen Me, Form0
    If Alles Then cbo.ListIndex = skAussenmasse
    Aktualisierung = False
    ReglerSynchronisieren
    Exit Sub
Fehler:
    Aktualisierung = False
    MsgBox "Fehler " & Err.Number & vbCrLf & Err.Description, vbExclamation, "ResetAusfuehren"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Application.Goto Tabelle2.Range("A1"), True
End Sub
' ----------------------------------------------------------------------
' Reagiert auf Größenänderungen, sofern keine Aktualisierung läuft.
' ----------------------------------------------------------------------
Private Sub UserForm_Resize()
    If Not bereit Or Aktualisierung Then Exit Sub
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Wendet die gewählte Skalierungsmethode auf die Demo-Buttons an.
' ----------------------------------------------------------------------
Private Sub cbo_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    LayoutDemo
    ' Neuzeichnen gegen Grafikartefakte nach dem Verschieben der Controls.
    Me.Repaint
End Sub
' ----------------------------------------------------------------------
' Übernimmt die horizontale Position relativ zu Excel und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub slX_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Left = Application.Left + slX.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Übernimmt die vertikale Position relativ zu Excel und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub slY_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Top = Application.Top + slY.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Übernimmt die Fensterbreite und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub slW_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Width = slW.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Übernimmt die Fensterhöhe und synchronisiert die Regler.
' ----------------------------------------------------------------------
Private Sub slH_Change()
    If Not bereit Or Aktualisierung Then Exit Sub
    Me.Height = slH.Value
    ReglerSynchronisieren
End Sub
' ----------------------------------------------------------------------
' Ermöglicht die sichtbare Größenänderung bereits während des Ziehens.
' ----------------------------------------------------------------------
' Für X/Y bewusst kein Scroll-Handler: der Regler würde sich
' beim Verschieben unter dem Mauszeiger bewegen und kann zittern.
Private Sub slW_Scroll()
    slW_Change
End Sub
' ----------------------------------------------------------------------
' Ermöglicht die sichtbare Größenänderung bereits während des Ziehens.
' ----------------------------------------------------------------------
Private Sub slH_Scroll()
    slH_Change
End Sub
' ----------------------------------------------------------------------
' Zeigt die aktuellen Messwerte des grünen Buttons.
' ----------------------------------------------------------------------
Private Sub cmd_Click()
    WerteAnzeigen Me, cmd, Form0
End Sub
' ----------------------------------------------------------------------
' Zeigt die aktuellen Messwerte des gelben Buttons.
' ----------------------------------------------------------------------
Private Sub cmdTest_Click()
    WerteAnzeigen Me, cmdTest, Form0
End Sub
' ----------------------------------------------------------------------
' Setzt Position und Größe zurück, behält die Methode bei.
' ----------------------------------------------------------------------
Private Sub cmdReset_Click()
    ResetAusfuehren False
End Sub
' ----------------------------------------------------------------------
' Setzt Position, Größe und Skalierungsmethode zurück.
' ----------------------------------------------------------------------
Private Sub cmdResetAlles_Click()
    ResetAusfuehren True
End Sub
        ]]>
    </code>
        )
            }, New DemoDefinition With {
                .Id = "vba_0024",
                .Category = DemoCategory.Vba,
                .Title = "Outlook - Task anlegen, ändern, auslesen...",
                .Tags = {"outlook", "task", "vba", "entryid", "storeid", "aufgaben"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Outlook-Aufgaben aus Excel verwalten.
Excel und klassisches Outlook für Windows mit eingerichtetem Profil.

Demo_Excel_Outlook_Task.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_PQ_Formel_VBA

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
' modAufgabeAendern
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub AufgabeAendern()
    Dim objTabelle As ListObject
    Dim varSpalten As Variant
    Dim lngSpalte As Long
    Dim rngZeile As Range
    Dim strFehler As String
    On Error GoTo Fehler
    Set objTabelle = ThisWorkbook.Worksheets("Aufgaben").ListObjects("tblAufgaben")
    varSpalten = Array("Start", "Fällig", "Betreff", "Beschreibung", "Status", "Priorität", "Erledigt in %", "Erinnerung", "EntryID", "StoreID", "Ergebnis")
    For lngSpalte = 1 To 11
        If objTabelle.ListColumns(lngSpalte).Name <> varSpalten(lngSpalte - 1) Then Err.Raise vbObjectError + 301, , "Spaltenfolge prüfen. Erwartet wird " & varSpalten(lngSpalte - 1)
    Next lngSpalte
    If Not ActiveSheet Is objTabelle.Parent Then
        MsgBox "Bitte das Blatt Aufgaben aktivieren.", vbInformation
    ElseIf ThisWorkbook.ReadOnly Or objTabelle.Parent.ProtectContents Then
        MsgBox "Bitte Schreibschutz bzw. Blattschutz prüfen.", vbExclamation
    ElseIf TypeName(Selection) <> "Range" Or objTabelle.ListRows.Count = 0 Then
        MsgBox "Bitte eine Zelle der gewünschten Aufgabe markieren.", vbInformation
    ElseIf Selection.Areas.Count <> 1 Or Selection.Rows.Count <> 1 Then
        MsgBox "Bitte nur eine Zeile auswählen.", vbInformation
    ElseIf Application.Intersect(ActiveCell, objTabelle.DataBodyRange) Is Nothing Then
        MsgBox "Bitte eine Datenzelle in tblAufgaben markieren.", vbInformation
    Else
        Set rngZeile = Application.Intersect(ActiveCell.EntireRow, objTabelle.DataBodyRange)
        rngZeile.Calculate
        AufgabeUebertragen rngZeile
    End If
Fehler:
    If Err.Number <> 0 Then
        strFehler = Err.Number & " - " & Err.Description
        If Not rngZeile Is Nothing Then rngZeile.Cells(1, 11).Value = strFehler
        MsgBox strFehler, vbExclamation
    End If
End Sub
' Fehler gelangen zum Aufrufer. Keine Neuanlage bei fehlender Zuordnung.
Private Sub AufgabeUebertragen(ByVal rngZeile As Range)
    Dim objOutlook As Object
    Dim objSitzung As Object
    Dim objZiel As Object
    Dim strName As String
    Dim strFrage As String
    Dim objAufgabe As Object
    Dim varDaten As Variant
    Dim strBetreff As String
    Dim lngStatus As Long
    Dim lngPrioritaet As Long
    Dim dblAnteil As Double
    Dim datStart As Date
    Dim datFaellig As Date
    Dim datErinnerung As Date
    varDaten = rngZeile.Value
    If Len(Trim$(varDaten(1, 9))) = 0 Or Len(Trim$(varDaten(1, 10))) = 0 Then Err.Raise 5, , "EntryID oder StoreID fehlt"
    strBetreff = Trim$(varDaten(1, 3))
    If Len(strBetreff) = 0 Or Len(strBetreff) > 255 Then Err.Raise 5, , "Betreff prüfen"
    If Not IsDate(varDaten(1, 1)) Or Not IsDate(varDaten(1, 2)) Then Err.Raise 5, , "Datum prüfen"
    datStart = DateValue(varDaten(1, 1))
    datFaellig = DateValue(varDaten(1, 2))
    If datFaellig < datStart Then Err.Raise 5, , "Fälligkeit vor Start"
    Select Case LCase$(Trim$(varDaten(1, 5)))
        Case "nicht begonnen": lngStatus = 0
        Case "in bearbeitung": lngStatus = 1
        Case "erledigt": lngStatus = olTaskComplete
        Case "warten auf andere": lngStatus = 3
        Case "zurückgestellt": lngStatus = 4
        Case Else: Err.Raise 5, , "Status prüfen"
    End Select
    Select Case LCase$(Trim$(varDaten(1, 6)))
        Case "niedrig": lngPrioritaet = 0
        Case "normal": lngPrioritaet = 1
        Case "hoch": lngPrioritaet = 2
        Case Else: Err.Raise 5, , "Priorität prüfen"
    End Select
    If Not IsNumeric(varDaten(1, 7)) Then Err.Raise 5, , "Prozentangabe prüfen"
    dblAnteil = CDbl(varDaten(1, 7))
    If dblAnteil < 0 Or dblAnteil > 1 Then Err.Raise 5, , "Nur 0 bis 100 % zulässig"
    If (lngStatus = olTaskComplete) <> (CLng(dblAnteil * 100) = 100) Or (lngStatus = 0 And dblAnteil > 0) Then Err.Raise 5, , "Status und Prozent prüfen"
    If Len(varDaten(1, 8)) > 0 And lngStatus <> olTaskComplete Then
        If Not IsDate(varDaten(1, 8)) Then Err.Raise 5, , "Erinnerung prüfen"
        datErinnerung = CDate(varDaten(1, 8))
    End If
    strName = Trim$(ThisWorkbook.Worksheets("Konfiguration").Range("B4").Value)
    If Len(strName) = 0 Then Err.Raise 5, , "Unterordner in B4 fehlt"
    Set objOutlook = CreateObject("Outlook.Application")
    Set objSitzung = objOutlook.GetNamespace("MAPI")
    Set objZiel = objSitzung.GetDefaultFolder(olFolderTasks).Folders.Item(strName)
    Set objAufgabe = objSitzung.GetItemFromID(CStr(varDaten(1, 9)), CStr(varDaten(1, 10)))
    If objAufgabe Is Nothing Then Err.Raise 5, , "Aufgabe nicht gefunden"
    With objAufgabe
        If .Class <> olTask Then Err.Raise 5, , "Keine Outlook-Aufgabe"
        If .Parent.EntryID <> objZiel.EntryID Or .Parent.StoreID <> objZiel.StoreID Then Err.Raise 5, , "Aufgabe liegt in einem anderen Ordner"
        If .IsRecurring Then Err.Raise 5, , "Serienaufgaben sind ausgenommen"
        If Not .Saved Then Err.Raise 5, , "Ungespeicherte Änderungen in Outlook"
        strFrage = objZiel.FolderPath & vbCrLf & "Outlook: " & .Subject & vbCrLf & "Excel: " & strBetreff & vbCrLf & "Zeile " & rngZeile.Row & " vollständig (A bis H) übertragen?"
        If MsgBox(strFrage, vbQuestion Or vbYesNo Or vbDefaultButton2, "Aufgabe ändern") = vbYes Then
            .Subject = strBetreff
            If .Body <> CStr(varDaten(1, 4)) Then .Body = CStr(varDaten(1, 4))
            .StartDate = datStart
            .DueDate = datFaellig
            .Importance = lngPrioritaet
            .PercentComplete = CLng(dblAnteil * 100)
            .Status = lngStatus
            .ReminderSet = False
            If datErinnerung > Now Then
                .ReminderTime = datErinnerung
                .ReminderSet = True
            End If
            .Save
            rngZeile.Cells(1, 11).Value = "Geändert am " & Format$(Now, "dd.mm.yyyy hh:nn:ss")
        End If
    End With
End Sub

' modAufgabeLaden
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub AufgabeLaden()
    Dim objTabelle As ListObject
    Dim varSpalten As Variant
    Dim lngSpalte As Long
    Dim rngZeile As Range
    Dim strFehler As String
    On Error GoTo Fehler
    Set objTabelle = ThisWorkbook.Worksheets("Aufgaben").ListObjects("tblAufgaben")
    varSpalten = Array("Start", "Fällig", "Betreff", "Beschreibung", "Status", "Priorität", "Erledigt in %", "Erinnerung", "EntryID", "StoreID", "Ergebnis")
    For lngSpalte = 1 To 11
        If objTabelle.ListColumns(lngSpalte).Name <> varSpalten(lngSpalte - 1) Then Err.Raise vbObjectError + 301, , "Spaltenfolge prüfen. Erwartet wird " & varSpalten(lngSpalte - 1)
    Next lngSpalte
    If Not ActiveSheet Is objTabelle.Parent Then
        MsgBox "Bitte das Blatt Aufgaben aktivieren.", vbInformation
    ElseIf ThisWorkbook.ReadOnly Or objTabelle.Parent.ProtectContents Then
        MsgBox "Bitte Schreibschutz bzw. Blattschutz prüfen.", vbExclamation
    ElseIf TypeName(Selection) <> "Range" Or objTabelle.ListRows.Count = 0 Then
        MsgBox "Bitte eine Zelle der gewünschten Aufgabe markieren.", vbInformation
    ElseIf Selection.Areas.Count <> 1 Or Selection.Rows.Count <> 1 Then
        MsgBox "Bitte nur eine Zeile auswählen.", vbInformation
    ElseIf Application.Intersect(ActiveCell, objTabelle.DataBodyRange) Is Nothing Then
        MsgBox "Bitte eine Datenzelle in tblAufgaben markieren.", vbInformation
    Else
        Set rngZeile = Application.Intersect(ActiveCell.EntireRow, objTabelle.DataBodyRange)
        rngZeile.Calculate
        AufgabeVergleichen rngZeile, varSpalten
    End If
Fehler:
    If Err.Number <> 0 Then
        strFehler = Err.Number & " - " & Err.Description
        MsgBox strFehler, vbExclamation
    End If
End Sub
Private Sub AufgabeVergleichen(ByVal rngZeile As Range, ByVal varSpalten As Variant)
    Dim objOutlook As Object
    Dim objSitzung As Object
    Dim objZiel As Object
    Dim objAufgabe As Object
    Dim strName As String
    Dim varDaten As Variant
    Dim varNeu(1 To 1, 1 To 8) As Variant
    Dim lngErgebnis As Long
    varDaten = rngZeile.Value
    If Len(Trim$(varDaten(1, 9))) = 0 Or Len(Trim$(varDaten(1, 10))) = 0 Then Err.Raise 5, , "EntryID oder StoreID fehlt"
    strName = Trim$(ThisWorkbook.Worksheets("Konfiguration").Range("B4").Value)
    If Len(strName) = 0 Then Err.Raise 5, , "Unterordner in B4 fehlt"
    Set objOutlook = CreateObject("Outlook.Application")
    Set objSitzung = objOutlook.GetNamespace("MAPI")
    Set objZiel = objSitzung.GetDefaultFolder(olFolderTasks).Folders.Item(strName)
    Set objAufgabe = objSitzung.GetItemFromID(CStr(varDaten(1, 9)), CStr(varDaten(1, 10)))
    If objAufgabe Is Nothing Then Err.Raise 5, , "Aufgabe nicht gefunden"
    AufgabeAuslesen objAufgabe, objZiel, varNeu
    lngErgebnis = ZeileVergleichen(rngZeile, objAufgabe, varNeu, varSpalten)
    If lngErgebnis = 3 Then MsgBox "Keine Änderungen zu übernehmen.", vbInformation
End Sub

' modAufgabeLoeschen
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub AufgabeLoeschen()
    Dim objTabelle As ListObject
    Dim objZeile As ListRow
    Dim objAufgabe As Object
    Dim objKontrolle As Object
    Dim varAuswahl As Variant
    Dim strBetreff As String
    Dim strEntryID As String
    Dim strStoreID As String
    Dim strOutlookBetreff As String
    Dim strFrage As String
    Dim strFehler As String
    Dim blnOutlookGeloescht As Boolean
    On Error GoTo Fehler
    Set objTabelle = ThisWorkbook.Worksheets("Aufgaben").ListObjects("tblAufgaben")
    If Not ActiveSheet Is objTabelle.Parent Then
        MsgBox "Bitte auf dem Blatt Aufgaben eine Datenzelle auswählen.", vbInformation
    ElseIf ThisWorkbook.ReadOnly Or objTabelle.Parent.ProtectContents Then
        MsgBox "Bitte Schreibschutz bzw. Blattschutz prüfen.", vbExclamation
    ElseIf TypeName(Selection) <> "Range" Or objTabelle.ListRows.Count = 0 Then
        MsgBox "Bitte eine Datenzelle auswählen.", vbInformation
    ElseIf Selection.CountLarge <> 1 Then
        MsgBox "Bitte genau eine Zelle auswählen.", vbInformation
    ElseIf Application.Intersect(ActiveCell, objTabelle.DataBodyRange) Is Nothing Then
        MsgBox "Bitte eine Zelle innerhalb der Aufgabendaten auswählen.", vbInformation
    Else
        Set objZeile = objTabelle.ListRows(ActiveCell.Row - objTabelle.HeaderRowRange.Row)
        With objZeile.Range
            If .EntireRow.Hidden Then Err.Raise 5, , "Ausgewählte Aufgabe ist ausgeblendet."
            strBetreff = CStr(.Cells(1, objTabelle.ListColumns("Betreff").Index).Value2)
            strEntryID = CStr(.Cells(1, objTabelle.ListColumns("EntryID").Index).Value2)
            strStoreID = CStr(.Cells(1, objTabelle.ListColumns("StoreID").Index).Value2)
        End With
        varAuswahl = Application.InputBox("1   Nur in Outlook" & vbCrLf & "2   Nur in Excel" & vbCrLf & "3   In Outlook und Excel" & vbCrLf & vbCrLf & "Bitte 1, 2 oder 3 eingeben.", "Aufgabe löschen - Zeile " & objZeile.Range.Row, Type:=1)
        If VarType(varAuswahl) <> vbBoolean Then
            Select Case varAuswahl
                Case 1, 2, 3
                    strFrage = "Excel-Zeile " & objZeile.Range.Row & ": " & Left$(strBetreff, 255) & vbCrLf
                    If varAuswahl <> 2 Then
                        Set objAufgabe = GepruefteAufgabe(strEntryID, strStoreID, objTabelle)
                        strOutlookBetreff = objAufgabe.Subject
                        strFrage = strFrage & "Outlook: " & strOutlookBetreff & vbCrLf & objAufgabe.Parent.FolderPath & vbCrLf
                    End If
                    Select Case varAuswahl
                        Case 1
                            strFrage = strFrage & vbCrLf & "Nur in Outlook löschen? Die Excel-Zeile behält beide IDs."
                        Case 2
                            strFrage = strFrage & vbCrLf & "Nur die Excel-Zeile löschen? Lokale Änderungen gehen verloren."
                        Case 3
                            strFrage = strFrage & vbCrLf & "Outlook-Aufgabe UND Excel-Zeile löschen?"
                    End Select
                    If MsgBox(strFrage, vbYesNo Or vbExclamation Or vbDefaultButton2, "Löschen bestätigen") = vbYes Then
                        If varAuswahl <> 2 Then
                            ' Vor dem Löschen den Ordner und den angezeigten Betreff erneut prüfen.
                            Set objKontrolle = GepruefteAufgabe(strEntryID, strStoreID, objTabelle)
                            If objKontrolle.Subject <> strOutlookBetreff Then Err.Raise 5, , "Betreff wurde geändert."
                            objKontrolle.Delete
                            blnOutlookGeloescht = True
                        End If
                        If varAuswahl = 1 Then
                            objZeile.Range.Cells(1, objTabelle.ListColumns("Ergebnis").Index).Value = "In Outlook gelöscht " & Format$(Now, "dd.mm.yyyy hh:nn")
                        Else
                            objZeile.Delete
                        End If
                    End If
                Case Else
                    MsgBox "Ungültige Auswahl. Es wurde nichts gelöscht.", vbInformation
            End Select
        End If
    End If
Fehler:
    If Err.Number <> 0 Then
        strFehler = Err.Description
        If blnOutlookGeloescht Then strFehler = "Outlook-Aufgabe bereits gelöscht. Excel-Zeile prüfen!" & vbCrLf & strFehler
        MsgBox strFehler, vbExclamation
    End If
End Sub
Private Function GepruefteAufgabe(ByVal strEntryID As String, ByVal strStoreID As String, _
                                 ByVal objTabelle As ListObject) As Object
    Dim objOutlook As Object
    Dim objSitzung As Object
    Dim objZiel As Object
    Dim objAufgabe As Object
    Dim objZeile As ListRow
    Dim strName As String
    Dim lngTreffer As Long
    Dim lngEntry As Long
    Dim lngStore As Long
    If Len(Trim$(strEntryID)) = 0 Or Len(Trim$(strStoreID)) = 0 Then Err.Raise 5, , "ID-Paar fehlt."
    lngEntry = objTabelle.ListColumns("EntryID").Index
    lngStore = objTabelle.ListColumns("StoreID").Index
    For Each objZeile In objTabelle.ListRows
        With objZeile.Range
            If StrComp(.Cells(1, lngEntry).Value2, strEntryID, vbTextCompare) = 0 And StrComp(.Cells(1, lngStore).Value2, strStoreID, vbTextCompare) = 0 Then lngTreffer = lngTreffer + 1
        End With
    Next objZeile
    If lngTreffer <> 1 Then Err.Raise 5, , "Das ID-Paar ist nicht eindeutig."
    strName = Trim$(ThisWorkbook.Worksheets("Konfiguration").Range("B4").Value)
    If Len(strName) = 0 Then Err.Raise 5, , "Unterordner in B4 fehlt."
    Set objOutlook = CreateObject("Outlook.Application")
    Set objSitzung = objOutlook.GetNamespace("MAPI")
    Set objZiel = objSitzung.GetDefaultFolder(olFolderTasks).Folders.Item(strName)
    Set objAufgabe = objSitzung.GetItemFromID(strEntryID, strStoreID)
    If objAufgabe Is Nothing Then Err.Raise 5, , "Aufgabe nicht gefunden."
    With objAufgabe
        If .Class <> olTask Then Err.Raise 5, , "Keine Outlook-Aufgabe."
        If .Parent.EntryID <> objZiel.EntryID Or .Parent.StoreID <> objZiel.StoreID Then Err.Raise 5, , "Aufgabe liegt in einem anderen Ordner."
        If .IsRecurring Then Err.Raise 5, , "Serienaufgaben sind ausgenommen."
        If Not .Saved Then Err.Raise 5, , "Ungespeicherte Änderungen in Outlook."
    End With
    Set GepruefteAufgabe = objAufgabe
End Function

' modOrdnerLaden
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Public Sub OrdnerLaden()
    Dim objOutlook As Object
    Dim objZiel As Object
    Dim objIndex As Object
    Dim objZeile As ListRow
    Dim objElement As Object
    Dim strName As String
    Dim strSchluessel As String
    Dim strHinweise As String
    Dim lngAnzahl(1 To 5) As Long
    Dim lngErgebnis As Long
    Dim lngUnvollstaendig As Long
    Dim objTabelle As ListObject
    Dim varSpalten As Variant
    Dim lngSpalte As Long
    On Error GoTo Fehler
    Set objTabelle = ThisWorkbook.Worksheets("Aufgaben").ListObjects("tblAufgaben")
    varSpalten = Array("Start", "Fällig", "Betreff", "Beschreibung", "Status", "Priorität", "Erledigt in %", "Erinnerung", "EntryID", "StoreID", "Ergebnis")
    For lngSpalte = 1 To 11
        If objTabelle.ListColumns(lngSpalte).Name <> varSpalten(lngSpalte - 1) Then Err.Raise vbObjectError + 301, , "Spaltenfolge prüfen. Erwartet wird " & varSpalten(lngSpalte - 1)
    Next lngSpalte
    If ThisWorkbook.ReadOnly Or objTabelle.Parent.ProtectContents Then Err.Raise 5, , "Schreibschutz prüfen"
    strName = Trim$(ThisWorkbook.Worksheets("Konfiguration").Range("B4").Value)
    If Len(strName) = 0 Then Err.Raise 5, , "Unterordner in B4 fehlt"
    Set objOutlook = CreateObject("Outlook.Application")
    Set objZiel = objOutlook.GetNamespace("MAPI").GetDefaultFolder(olFolderTasks).Folders.Item(strName)
    If objZiel.DefaultItemType <> 3 Then Err.Raise 5, , "Kein Aufgabenordner"
    ' Einmaliger Index über alle Zeilen einschließlich ausgeblendeter Aufgaben.
    Set objIndex = CreateObject("Scripting.Dictionary")
    objIndex.CompareMode = vbTextCompare
    objTabelle.Range.Calculate
    For Each objZeile In objTabelle.ListRows
        With objZeile.Range
            If Len(.Cells(1, 9).Value2) > 0 And Len(.Cells(1, 10).Value2) > 0 Then
                strSchluessel = .Cells(1, 10).Value2 & "|" & .Cells(1, 9).Value2
                If objIndex.Exists(strSchluessel) Then Err.Raise 5, , "Doppeltes ID-Paar in Zeile " & .Row
                objIndex.Add strSchluessel, objZeile.Index
            ElseIf Len(.Cells(1, 9).Value2) + Len(.Cells(1, 10).Value2) > 0 Then
                lngUnvollstaendig = lngUnvollstaendig + 1
            End If
        End With
    Next objZeile
    If lngUnvollstaendig > 0 Then Err.Raise 5, , "Unvollständige ID-Paare: " & lngUnvollstaendig & ". Bitte zuerst prüfen."
    If MsgBox(objZiel.FolderPath & vbCrLf & "Neue Aufgaben anfügen und Änderungen einzeln prüfen?", vbYesNo Or vbQuestion Or vbDefaultButton2, "Ordner einlesen") = vbYes Then
        For Each objElement In objZiel.Items
            lngErgebnis = ElementLesen(objElement, objZiel, objTabelle, objIndex, varSpalten, strHinweise)
            lngAnzahl(lngErgebnis) = lngAnzahl(lngErgebnis) + 1
        Next objElement
        MsgBox "Neu: " & lngAnzahl(1) & vbCrLf & "Aktualisiert: " & lngAnzahl(2) & vbCrLf & "Unverändert: " & lngAnzahl(3) & vbCrLf & "Abgelehnt: " & lngAnzahl(4) & vbCrLf & "Ausgenommen oder fehlerhaft: " & lngAnzahl(5) & vbCrLf & Left$(strHinweise, 650), vbInformation, "Ordner eingelesen"
    End If
Fehler:
    If Err.Number <> 0 Then MsgBox Err.Description, vbExclamation
End Sub
Private Function ElementLesen(ByVal objAufgabe As Object, ByVal objZiel As Object, _
    ByVal objTabelle As ListObject, ByVal objIndex As Object, ByRef varSpalten As Variant, _
    ByRef strHinweise As String) As Long
    Dim strSchluessel As String
    Dim rngZeile As Range
    Dim strBetreff As String
    Dim varNeu(1 To 1, 1 To 11) As Variant
    On Error GoTo Fehler
    strBetreff = Left$(objAufgabe.Subject, 45)
    AufgabeAuslesen objAufgabe, objZiel, varNeu
    varNeu(1, 9) = objAufgabe.EntryID
    varNeu(1, 10) = objZiel.StoreID
    If Len(varNeu(1, 9)) = 0 Then Err.Raise 5, , "EntryID fehlt"
    strSchluessel = varNeu(1, 10) & "|" & varNeu(1, 9)
    If objIndex.Exists(strSchluessel) Then
        Set rngZeile = objTabelle.ListRows(objIndex(strSchluessel)).Range
        ElementLesen = ZeileVergleichen(rngZeile, objAufgabe, varNeu, varSpalten)
    Else
        varNeu(1, 11) = "Importiert am " & Format$(Now, "dd.mm.yyyy hh:nn:ss")
        Set rngZeile = objTabelle.ListRows.Add.Range
        With rngZeile
            .Cells(1, 11).Value = "Speicherung prüfen"
            .Cells(1, 3).Resize(1, 2).NumberFormat = "@"
            .Cells(1, 9).Resize(1, 2).NumberFormat = "@"
            .Cells(1, 9).Resize(1, 2).ShrinkToFit = True
            .Cells(1, 1).Resize(1, 11).Value = varNeu
        End With
        objIndex.Add strSchluessel, objTabelle.ListRows.Count
        ElementLesen = 1
    End If
Fehler:
    If Err.Number <> 0 Then
        strHinweise = strHinweise & strBetreff & " - " & Err.Description & vbCrLf
        ElementLesen = 5
    End If
End Function
Public Function ZeileVergleichen(ByVal rngZeile As Range, ByVal objAufgabe As Object, _
    ByRef varNeu() As Variant, ByRef varSpalten As Variant) As Long
    Dim varDaten As Variant
    Dim lngSpalte As Long
    Dim strAlt As String
    Dim strNeu As String
    Dim strFrage As String
    Dim blnAendern(1 To 8) As Boolean
    Dim strBlock As String
    Dim blnAbbruch As Boolean
    Dim blnStartNeu As Boolean
    Dim blnBehalten As Boolean
    Dim rngErinnerung As Range
    varDaten = rngZeile.Value
    ZeileVergleichen = 4
    ' Anlegen und Ändern setzen für vergangene Zeiten und erledigte Aufgaben keine Erinnerung.
    Set rngErinnerung = rngZeile.Cells(1, 8)
    blnStartNeu = Feldwert(varDaten(1, 1), 1) <> Feldwert(varNeu(1, 1), 1)
    If IsEmpty(varNeu(1, 8)) Then
        blnBehalten = objAufgabe.Complete
        If IsDate(varDaten(1, 8)) Then
            If CDate(varDaten(1, 8)) <= Now Then blnBehalten = True
        End If
    ElseIf rngErinnerung.HasFormula Then
        If UCase$(rngErinnerung.FormulaR1C1) = "=RC1+KONFIGURATION!R5C2" Then
            If IsDate(varNeu(1, 1)) Then
                blnBehalten = Abs(CDbl(varNeu(1, 1)) + ThisWorkbook.Worksheets("Konfiguration").Range("B5").Value2 - CDbl(varNeu(1, 8))) < 0.5 / 86400
            End If
        End If
    End If
    ' Nur geänderte Felder anzeigen und erst nach der letzten Bestätigung schreiben.
    For lngSpalte = 1 To 8
        strAlt = Feldwert(varDaten(1, lngSpalte), lngSpalte)
        strNeu = Feldwert(varNeu(1, lngSpalte), lngSpalte)
        blnAendern(lngSpalte) = StrComp(strAlt, strNeu, vbBinaryCompare) <> 0
        If lngSpalte = 8 Then
            If blnBehalten Then
                blnAendern(8) = False
            ElseIf blnStartNeu And rngErinnerung.HasFormula Then
                blnAendern(8) = True
            End If
        End If
        If blnAendern(lngSpalte) And Not blnAbbruch Then
            strBlock = varSpalten(lngSpalte - 1) & vbCrLf & "Excel:      " & Vorschau(strAlt) & vbCrLf & "Outlook:  " & Vorschau(strNeu) & vbCrLf & vbCrLf
            If lngSpalte = 8 And rngErinnerung.HasFormula Then strBlock = strBlock & "Die Formel in H wird ersetzt." & vbCrLf & vbCrLf
            If Len(strFrage & strBlock) > 830 Then
                blnAbbruch = MsgBox(strFrage & "Weitere Änderungen anzeigen?", vbOKCancel Or vbInformation, "Vorschau - Zeile " & rngZeile.Row) <> vbOK
                strFrage = ""
            End If
            strFrage = strFrage & strBlock
        End If
    Next lngSpalte
    If Not blnAbbruch Then
        If Len(strFrage) = 0 Then
            ZeileVergleichen = 3
        ElseIf MsgBox(strFrage & "Alle angezeigten Änderungen in Excel übernehmen?", vbQuestion Or vbYesNo Or vbDefaultButton2, "Aus Outlook laden - Zeile " & rngZeile.Row) = vbYes Then
            For lngSpalte = 1 To 8
                If blnAendern(lngSpalte) Then
                    With rngZeile.Cells(1, lngSpalte)
                        If lngSpalte = 3 Or lngSpalte = 4 Then .NumberFormat = "@"
                        .Value = varNeu(1, lngSpalte)
                    End With
                End If
            Next lngSpalte
            If blnStartNeu And rngErinnerung.HasFormula Then rngErinnerung.Calculate
            rngZeile.Cells(1, 11).Value = "Geladen am " & Format$(Now, "dd.mm.yyyy hh:nn:ss")
            ZeileVergleichen = 2
        End If
    End If
End Function
Private Function Feldwert(ByVal varWert As Variant, ByVal lngSpalte As Long) As String
    If IsError(varWert) Then
        Feldwert = "#Zellfehler"
    ElseIf Len(CStr(varWert)) > 0 Then
        Select Case lngSpalte
            Case 1, 2, 8
                Feldwert = Format$(varWert, "dd.mm.yyyy hh:nn:ss")
            Case 7
                Feldwert = Format$(varWert, "0.00%")
            Case Else
                Feldwert = Replace(CStr(varWert), vbCrLf, vbLf)
        End Select
    End If
End Function
Private Function Vorschau(ByVal strWert As String) As String
    Vorschau = Replace(strWert, vbLf, " ")
    If Len(Vorschau) = 0 Then Vorschau = "(leer)"
    If Len(Vorschau) > 320 Then Vorschau = Left$(Vorschau, 317) & "..."
End Function
' Einzelabruf und Ordnerimport verwenden dieselbe Feldzuordnung.
Public Sub AufgabeAuslesen(ByVal objAufgabe As Object, ByVal objZiel As Object, ByRef varNeu() As Variant)
    With objAufgabe
        If .Class <> olTask Then Err.Raise 5, , "Keine Outlook-Aufgabe"
        If .Parent.EntryID <> objZiel.EntryID Or .Parent.StoreID <> objZiel.StoreID Then Err.Raise 5, , "Aufgabe liegt in einem anderen Ordner"
        If .IsRecurring Then Err.Raise 5, , "Serienaufgaben sind ausgenommen"
        If Not .Saved Then Err.Raise 5, , "Ungespeicherte Änderungen in Outlook"
        ' Outlook verwendet den 01.01.4501 für nicht gesetzte Termine.
        If .StartDate <> DateSerial(4501, 1, 1) Then varNeu(1, 1) = .StartDate
        If .DueDate <> DateSerial(4501, 1, 1) Then varNeu(1, 2) = .DueDate
        varNeu(1, 3) = .Subject
        varNeu(1, 4) = Replace(Replace(.Body, vbCrLf, vbLf), vbCr, vbLf)
        If Len(varNeu(1, 4)) > 32767 Then Err.Raise 5, , "Beschreibung zu lang für eine Excel-Zelle"
        varNeu(1, 5) = Choose(.Status + 1, "Nicht begonnen", "In Bearbeitung", "Erledigt", "Warten auf andere", "Zurückgestellt")
        varNeu(1, 6) = Choose(.Importance + 1, "Niedrig", "Normal", "Hoch")
        varNeu(1, 7) = .PercentComplete / 100#
        If .ReminderSet Then varNeu(1, 8) = .ReminderTime
    End With
End Sub

' modOutlookAufgaben
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Private Const strSperre As String = "Speicherung prüfen"
Public Sub NeueAufgabenErstellen()
    Dim objTabelle As ListObject
    Dim objZeile As ListRow
    Dim objOutlook As Object
    Dim objStandard As Object
    Dim objZiel As Object
    Dim objOrdner As Object
    Dim strName As String
    Dim lngErstellt As Long
    Dim lngUebersprungen As Long
    Dim lngFehler As Long
    Dim strErgebnis As String
    Dim varSpalten As Variant
    Dim lngSpalte As Long
    On Error GoTo Fehler
    Set objTabelle = ThisWorkbook.Worksheets("Aufgaben").ListObjects("tblAufgaben")
    varSpalten = Array("Start", "Fällig", "Betreff", "Beschreibung", "Status", "Priorität", "Erledigt in %", "Erinnerung", "EntryID", "StoreID", "Ergebnis")
    For lngSpalte = 1 To 11
        If objTabelle.ListColumns(lngSpalte).Name <> varSpalten(lngSpalte - 1) Then Err.Raise vbObjectError + 301, , "Spaltenfolge prüfen. Erwartet wird " & varSpalten(lngSpalte - 1)
    Next lngSpalte
    strName = Trim$(ThisWorkbook.Worksheets("Konfiguration").Range("B4").Value)
    If ThisWorkbook.ReadOnly Or objTabelle.Parent.ProtectContents Then
        MsgBox "Bitte Schreibschutz bzw. Blattschutz prüfen.", vbExclamation
    ElseIf objTabelle.ListRows.Count = 0 Then
        MsgBox "Keine Aufgaben vorhanden.", vbInformation
    Else
        Set objOutlook = CreateObject("Outlook.Application")
        Set objStandard = objOutlook.GetNamespace("MAPI").GetDefaultFolder(olFolderTasks)
        For Each objOrdner In objStandard.Folders
            If StrComp(objOrdner.Name, strName, vbTextCompare) = 0 Then Set objZiel = objOrdner
        Next objOrdner
        If objZiel Is Nothing Then
            MsgBox "Bitte in der Konfiguration den Unterordner prüfen oder erstellen.", vbExclamation
        ElseIf objZiel.DefaultItemType <> olTaskItem Then
            MsgBox "Der gewählte Ordner ist kein Aufgabenordner.", vbExclamation
        ElseIf MsgBox("Neue Aufgaben aus der gesamten Tabelle in Outlook anlegen?" & vbCrLf & objZiel.FolderPath & vbCrLf & "Auch gefilterte und ausgeblendete Zeilen werden geprüft.", vbQuestion Or vbYesNo Or vbDefaultButton2, "Aufgaben erstellen") = vbYes Then
            objTabelle.Range.Calculate
            For Each objZeile In objTabelle.ListRows
                strErgebnis = AufgabeErstellen(objZeile.Range, objZiel)
                objZeile.Range.Cells(1, 11).Value = strErgebnis
                Select Case strErgebnis
                    Case "Erstellt", "Erstellt ohne Erinnerung"
                        lngErstellt = lngErstellt + 1
                    Case "IDs vorhanden"
                        lngUebersprungen = lngUebersprungen + 1
                    Case Else
                        lngFehler = lngFehler + 1
                End Select
            Next objZeile
            AufgabenordnerPruefen
            MsgBox "Erstellt: " & lngErstellt & vbCrLf & "IDs vorhanden: " & lngUebersprungen & vbCrLf & "Zu prüfen: " & lngFehler & vbCrLf & "Bitte die Arbeitsmappe speichern.", vbInformation
        End If
    End If
Fehler:
    If Err.Number <> 0 Then MsgBox "Aufgabenanlage: " & Err.Description, vbExclamation
End Sub
' Vor Save eine Sperre setzen, falls Outlook nach dem Speichern keine ID zurückliefert.
Private Function AufgabeErstellen(ByVal rngZeile As Range, ByVal objZiel As Object) As String
    Dim objAufgabe As Object
    Dim varDaten As Variant
    Dim strBetreff As String
    Dim lngStatus As Long
    Dim lngPrioritaet As Long
    Dim dblAnteil As Double
    Dim datStart As Date
    Dim datFaellig As Date
    Dim datErinnerung As Date
    Dim blnSpeicherung As Boolean
    Dim strFehler As String
    On Error GoTo Fehler
    varDaten = rngZeile.Value
    Err.Clear
    If Len(varDaten(1, 9)) > 0 Or Len(varDaten(1, 10)) > 0 Then
        If Len(varDaten(1, 9)) > 0 And Len(varDaten(1, 10)) > 0 Then
            AufgabeErstellen = "IDs vorhanden"
        Else
            AufgabeErstellen = "ID-Paar unvollständig"
        End If
    ElseIf Left$(CStr(varDaten(1, 11)), Len(strSperre)) = strSperre Then
        AufgabeErstellen = CStr(varDaten(1, 11))
    Else
        strBetreff = Trim$(varDaten(1, 3))
        If Len(strBetreff) = 0 Or Len(strBetreff) > 255 Then Err.Raise 5, , "Betreff prüfen"
        If Not IsDate(varDaten(1, 1)) Or Not IsDate(varDaten(1, 2)) Then Err.Raise 5, , "Datum prüfen"
        datStart = DateValue(varDaten(1, 1))
        datFaellig = DateValue(varDaten(1, 2))
        If datFaellig < datStart Then Err.Raise 5, , "Fälligkeit vor Start"
        Select Case LCase$(Trim$(varDaten(1, 5)))
            Case "nicht begonnen": lngStatus = 0
            Case "in bearbeitung": lngStatus = 1
            Case "erledigt": lngStatus = olTaskComplete
            Case "warten auf andere": lngStatus = 3
            Case "zurückgestellt": lngStatus = 4
            Case Else: Err.Raise 5, , "Status prüfen"
        End Select
        Select Case LCase$(Trim$(varDaten(1, 6)))
            Case "niedrig": lngPrioritaet = 0
            Case "normal": lngPrioritaet = 1
            Case "hoch": lngPrioritaet = 2
            Case Else: Err.Raise 5, , "Priorität prüfen"
        End Select
        If Not IsNumeric(varDaten(1, 7)) Then Err.Raise 5, , "Prozentangabe prüfen"
        dblAnteil = CDbl(varDaten(1, 7))
        If dblAnteil < 0 Or dblAnteil > 1 Then Err.Raise 5, , "Nur 0 bis 100 % zulässig"
        If (lngStatus = olTaskComplete) <> (CLng(dblAnteil * 100) = 100) Or (lngStatus = 0 And dblAnteil > 0) Then Err.Raise 5, , "Status und Prozent prüfen"
        If Len(varDaten(1, 8)) > 0 And lngStatus <> olTaskComplete Then
            If Not IsDate(varDaten(1, 8)) Then Err.Raise 5, , "Erinnerung prüfen"
            datErinnerung = CDate(varDaten(1, 8))
        End If
        Set objAufgabe = objZiel.Items.Add("IPM.Task")
        With objAufgabe
            .Subject = strBetreff
            .Body = CStr(varDaten(1, 4))
            .StartDate = datStart
            .DueDate = datFaellig
            .Importance = lngPrioritaet
            .PercentComplete = CLng(dblAnteil * 100)
            .Status = lngStatus
            .ReminderSet = False
            If datErinnerung > Now Then
                .ReminderTime = datErinnerung
                .ReminderSet = True
            End If
            rngZeile.Cells(1, 11).Value = strSperre
            blnSpeicherung = True
            .Save
            ' Relative Beispieltermine nach der ersten Übertragung festhalten.
            rngZeile.Cells(1, 1).Resize(1, 2).Value2 = rngZeile.Cells(1, 1).Resize(1, 2).Value2
            If Len(.EntryID) = 0 Then Err.Raise 5, , "EntryID fehlt"
            rngZeile.Cells(1, 9).Value = .EntryID
            rngZeile.Cells(1, 10).Value = objZiel.StoreID
            AufgabeErstellen = "Erstellt"
            If datErinnerung > 0 And Not .ReminderSet Then AufgabeErstellen = "Erstellt ohne Erinnerung"
        End With
    End If
Fehler:
    If Err.Number <> 0 Then
        strFehler = Err.Number & " - " & Err.Description
        If blnSpeicherung Then strFehler = strSperre & ": " & strFehler
        AufgabeErstellen = strFehler
    End If
End Function

' modOutlookDemo
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
' Outlook-Konstanten für Late Binding
Public Const olFolderTasks As Long = 13
Public Const olTask As Long = 48
Public Const olTaskItem As Long = 3
Public Const olTaskComplete As Long = 2
Public Sub AufgabenAnzeigen()
    ThisWorkbook.Worksheets("Aufgaben").Activate
End Sub
' Ausschließlich lokale Daten der Demomappe ersetzen.
Public Sub DemoZuruecksetzen()
    Dim objTabelle As ListObject
    Dim objBlatt As Worksheet
    Dim lngZeile As Long
    Dim lngLetzte As Long
    Dim varBeispiele As Variant
    Dim lngSpalte As Long
    On Error GoTo Fehler
    If MsgBox("Alle Excel-Aufgaben, IDs, Suchergebnisse und Einstellungen ersetzen?" & vbCrLf & "Outlook bleibt unverändert. Erneutes Anlegen kann Duplikate erzeugen." & vbCrLf & "Bitte bei Bedarf vorher eine Kopie speichern.", vbExclamation Or vbYesNo Or vbDefaultButton2, "Demo zurücksetzen") = vbYes Then
        Set objTabelle = ThisWorkbook.Worksheets("Aufgaben").ListObjects("tblAufgaben")
        For Each objBlatt In ThisWorkbook.Worksheets
            If objBlatt.ProtectContents Then Err.Raise 5, , "Blattschutz prüfen."
        Next objBlatt
        If objTabelle.AutoFilter.FilterMode Then objTabelle.AutoFilter.ShowAllData
        With ThisWorkbook.Worksheets("Konfiguration")
            .Range("B4") = "Excel-Demo Aufgaben"
            .Range("B5") = TimeSerial(10, 0, 0)
            .Range("B9:B16").ClearContents
            .Range("B9") = "Noch nicht geprüft"
        End With
        With ThisWorkbook.Worksheets("Suche")
            .Range("B4,B8:B11").ClearContents
            .Range("B5:B6") = "(Alle)"
            lngLetzte = .Cells(.Rows.Count, 1).End(xlUp).Row
            If lngLetzte >= 13 Then .Range("A13:G" & lngLetzte).ClearContents
        End With
        If Not objTabelle.DataBodyRange Is Nothing Then objTabelle.DataBodyRange.ClearContents
        objTabelle.Resize objTabelle.HeaderRowRange.Resize(9, 11)
        varBeispiele = Array(Array("Monatsbericht erstellen", "Kundenbesprechung vorbereiten", "Angebote vergleichen", "Präsentation fertigstellen", "Datensicherung überprüfen", "Reisekostenabrechnung erstellen", "Besprechungsprotokoll versenden", "Jahresplanung aktualisieren"), Array("Umsätze und Kosten prüfen", "Tagesordnung abstimmen", "Lieferfristen erfassen", "Diagramme ergänzen", "Wiederherstellung testen", "Belege zuordnen", "Beschlüsse zusammenfassen", "Meilensteine festlegen"), Array("In Bearbeitung", "Nicht begonnen", "Warten auf andere", "In Bearbeitung", "Erledigt", "Zurückgestellt", "Nicht begonnen", "Nicht begonnen"), Array("Hoch", "Hoch", "Normal", "Normal", "Hoch", "Niedrig", "Normal", "Niedrig"), Array(0.5, 0, 0.25, 0.75, 1, 0, 0, 0))
        For lngZeile = 1 To 8
            With objTabelle.ListRows(lngZeile).Range
                .Cells(1, 1).Formula = "=TODAY()+" & (lngZeile - 1)
                .Cells(1, 2).FormulaR1C1 = "=RC1+2"
                For lngSpalte = 3 To 7
                    .Cells(1, lngSpalte).Value = varBeispiele(lngSpalte - 3)(lngZeile - 1)
                Next lngSpalte
                .Cells(1, 8).FormulaR1C1 = "=RC1+Konfiguration!R5C2"
            End With
        Next lngZeile
        objTabelle.Range.Calculate
        MsgBox "Die acht Beispiele sind wiederhergestellt.", vbInformation
    End If
Fehler:
    If Err.Number <> 0 Then MsgBox Err.Description, vbExclamation
End Sub

' modOutlookOrdner
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Private Enum OrdnerAktion
    OrdnerPruefen
    OrdnerAnlegen
    OrdnerEntfernen
End Enum
' Verbindung und Unterordner prüfen, ohne Aufgaben zu verändern.
Public Sub AufgabenordnerPruefen()
    OrdnerVerwalten OrdnerPruefen
End Sub
Public Sub AufgabenordnerErstellen()
    OrdnerVerwalten OrdnerAnlegen
End Sub
Public Sub AufgabenordnerLoeschen()
    OrdnerVerwalten OrdnerEntfernen
End Sub
' Ausschließlich direkte Unterordner des Standard-Aufgabenordners suchen.
Private Function UnterordnerSuchen(ByVal objStandard As Object, ByVal strOrdnername As String) As Object
    Dim objOrdner As Object
    For Each objOrdner In objStandard.Folders
        If StrComp(objOrdner.Name, strOrdnername, vbTextCompare) = 0 Then
            Set UnterordnerSuchen = objOrdner
        End If
    Next objOrdner
End Function
Private Sub OrdnerVerwalten(ByVal enmAktion As OrdnerAktion)
    Dim objBlatt As Worksheet
    Dim objOutlook As Object
    Dim objStandard As Object
    Dim objOrdner As Object
    Dim strOrdnername As String
    Dim strErgebnis As String
    Dim strFehler As String
    On Error GoTo Fehler
    Set objBlatt = ThisWorkbook.Worksheets("Konfiguration")
    objBlatt.Range("B9:B16").ClearContents
    strOrdnername = Trim$(objBlatt.Range("B4").Value)
    If Len(strOrdnername) = 0 Or InStr(strOrdnername, "\") > 0 Or InStr(strOrdnername, "/") > 0 Then
        strErgebnis = "In B4 bitte einen einzelnen Ordnernamen ohne Pfad eingeben."
    Else
        Set objOutlook = CreateObject("Outlook.Application")
        Set objStandard = objOutlook.GetNamespace("MAPI").GetDefaultFolder(olFolderTasks)
        objBlatt.Range("B9") = "Verbunden"
        objBlatt.Range("B10") = objStandard.FolderPath
        Set objOrdner = UnterordnerSuchen(objStandard, strOrdnername)
        Select Case enmAktion
            Case OrdnerPruefen
                strErgebnis = "Ordner geprüft."
            Case OrdnerAnlegen
                If objOrdner Is Nothing Then
                    Set objOrdner = objStandard.Folders.Add(strOrdnername, olFolderTasks)
                    strErgebnis = "Aufgabenordner erstellt."
                Else
                    strErgebnis = "Name bereits vergeben. Kein Ordner angelegt."
                End If
            Case OrdnerEntfernen
                If objOrdner Is Nothing Then
                    strErgebnis = "Ordner nicht gefunden."
                ElseIf objOrdner.DefaultItemType <> olTaskItem Then
                    strErgebnis = "Kein Aufgabenordner. Löschen gesperrt."
                ElseIf objOrdner.Items.Count > 0 Or objOrdner.Folders.Count > 0 Then
                    strErgebnis = "Ordner enthält Elemente oder Unterordner. Löschen gesperrt."
                ElseIf MsgBox("Diesen leeren Outlook-Ordner löschen?" & vbCrLf & objOrdner.FolderPath, vbQuestion Or vbYesNo Or vbDefaultButton2, "Aufgabenordner löschen") = vbYes Then
                    If objOrdner.Items.Count = 0 And objOrdner.Folders.Count = 0 Then
                        objOrdner.Delete
                        Set objOrdner = UnterordnerSuchen(objStandard, strOrdnername)
                        strErgebnis = "Löschbefehl ausgeführt."
                    Else
                        strErgebnis = "Ordner nicht mehr leer. Löschen abgebrochen."
                    End If
                Else
                    strErgebnis = "Löschen abgebrochen."
                End If
        End Select
        With objBlatt
            If objOrdner Is Nothing Then
                .Range("B11") = "'" & strOrdnername & " - Nicht vorhanden"
            ElseIf objOrdner.DefaultItemType = olTaskItem Then
                .Range("B11") = "'" & strOrdnername & " - Vorhanden"
                .Range("B13") = CStr(objOrdner.Items.Count) & " Aufgaben / " & CStr(objOrdner.Folders.Count) & " Unterordner"
                .Range("B14") = objOrdner.EntryID
                .Range("B15") = objOrdner.StoreID
            Else
                .Range("B11") = "'" & strOrdnername & " - Kein Aufgabenordner"
            End If
            .Range("B12") = Now
        End With
    End If
    objBlatt.Range("B16") = strErgebnis
    objBlatt.Rows("9:16").AutoFit
Fehler:
    If Err.Number <> 0 Then
        strFehler = "Ordnerverwaltung (" & Err.Number & "): " & Err.Description
        If Not objBlatt Is Nothing Then objBlatt.Range("B16") = strFehler
        MsgBox strFehler, vbExclamation
    End If
End Sub

' modOutlookSuche
' Excel - VSTO - Toolbox
' VBA, Outlook, Task - Demo
' Ralf Stolzenburg (Case)
' https://github.com/rstsu/Excel-VSTO-Toolbox
Option Explicit
Private Const lngErsteZeile As Long = 13
Private Function Suchfilter(ByVal objBlatt As Worksheet) As String
    Dim strBetreff As String
    Dim strFilter As String
    Dim strStatus As String
    Dim strPrioritaet As String
    Dim lngStatus As Long
    Dim lngPrioritaet As Long
    strBetreff = CStr(objBlatt.Range("B4").Value2)
    strStatus = Trim$(objBlatt.Range("B5").Value2)
    strPrioritaet = Trim$(objBlatt.Range("B6").Value2)
    Select Case strStatus
        Case "", "(Alle)": lngStatus = -1
        Case "Nicht begonnen": lngStatus = 0
        Case "In Bearbeitung": lngStatus = 1
        Case "Erledigt": lngStatus = 2
        Case "Warten auf andere": lngStatus = 3
        Case "Zurückgestellt": lngStatus = 4
        Case Else: Err.Raise 5, , "Status in B5 prüfen."
    End Select
    Select Case strPrioritaet
        Case "", "(Alle)": lngPrioritaet = -1
        Case "Niedrig": lngPrioritaet = 0
        Case "Normal": lngPrioritaet = 1
        Case "Hoch": lngPrioritaet = 2
        Case Else: Err.Raise 5, , "Priorität in B6 prüfen."
    End Select
    ' Apostrophe innerhalb eines Textkriteriums verdoppeln.
    If Len(strBetreff) > 0 Then strFilter = "[Subject] = '" & Replace(strBetreff, "'", "''") & "'"
    If lngStatus >= 0 Then
        If Len(strFilter) > 0 Then strFilter = strFilter & " AND "
        strFilter = strFilter & "[Status] = " & lngStatus
    End If
    If lngPrioritaet >= 0 Then
        If Len(strFilter) > 0 Then strFilter = strFilter & " AND "
        strFilter = strFilter & "[Importance] = " & lngPrioritaet
    End If
    If Len(strFilter) = 0 Then strFilter = "[Status] >= 0"
    Suchfilter = strFilter
End Function
Public Sub SucheVergleichen()
    Dim objBlatt As Worksheet
    Dim objOutlook As Object
    Dim objOrdner As Object
    Dim objElemente As Object
    Dim objTreffer As Object
    Dim objAuswahl As Object
    Dim objIndex As Object
    Dim strOrdner As String
    Dim strFilter As String
    Dim lngLetzteZeile As Long
    Dim lngFind As Long
    Dim lngRestrict As Long
    Dim lngGemeinsam As Long
    Dim lngZeile As Long
    Dim strFehler As String
    On Error GoTo Fehler
    Set objBlatt = ThisWorkbook.Worksheets("Suche")
    With objBlatt
        lngLetzteZeile = .Cells(.Rows.Count, 1).End(xlUp).Row
        If lngLetzteZeile >= lngErsteZeile Then .Range("A13:G" & lngLetzteZeile).ClearContents
        .Range("B8:B11").ClearContents
        strFilter = Suchfilter(objBlatt)
        .Range("B8").Value = strFilter
    End With
    strOrdner = Trim$(ThisWorkbook.Worksheets("Konfiguration").Range("B4").Value2)
    If Len(strOrdner) = 0 Then Err.Raise 5, , "Unterordner in B4 fehlt."
    Set objOutlook = CreateObject("Outlook.Application")
    Set objOrdner = objOutlook.GetNamespace("MAPI").GetDefaultFolder(olFolderTasks).Folders.Item(strOrdner)
    If objOrdner.DefaultItemType <> 3 Then Err.Raise 5, , "Kein Aufgabenordner."
    Set objElemente = objOrdner.Items
    Set objIndex = CreateObject("Scripting.Dictionary")
    objIndex.CompareMode = vbTextCompare
    ' 1. FindNext gehört zur selben Items-Sammlung wie Find.
    Set objTreffer = objElemente.Find(strFilter)
    Do Until objTreffer Is Nothing
        If objTreffer.Class = olTask Then
            If objIndex.Exists(objTreffer.EntryID) Then Err.Raise 5, , "Wiederholte EntryID bei FindNext."
            lngZeile = lngErsteZeile + objIndex.Count
            objIndex.Add objTreffer.EntryID, lngZeile
            lngFind = lngFind + 1
            TrefferAusgeben objBlatt, lngZeile, objTreffer, "Nur Find/FindNext"
        End If
        Set objTreffer = objElemente.FindNext
    Loop
    ' 2. Restrict liefert alle passenden Elemente als eigene Sammlung.
    Set objAuswahl = objElemente.Restrict(strFilter)
    For Each objTreffer In objAuswahl
        If objTreffer.Class = olTask Then
            lngRestrict = lngRestrict + 1
            If objIndex.Exists(objTreffer.EntryID) Then
                lngZeile = objIndex(objTreffer.EntryID)
                If objBlatt.Cells(lngZeile, 1).Value2 <> "Nur Find/FindNext" Then Err.Raise 5, , "Wiederholte EntryID bei Restrict."
                objBlatt.Cells(lngZeile, 1).Value = "Beide"
                lngGemeinsam = lngGemeinsam + 1
            Else
                lngZeile = lngErsteZeile + objIndex.Count
                objIndex.Add objTreffer.EntryID, lngZeile
                TrefferAusgeben objBlatt, lngZeile, objTreffer, "Nur Restrict"
            End If
        End If
    Next objTreffer
    With objBlatt
        .Range("B9").Value = lngFind
        .Range("B10").Value = lngRestrict
        If objIndex.Count = 0 Then
            .Range("B11").Value = "Beide Verfahren ohne Treffer"
        ElseIf lngGemeinsam = objIndex.Count Then
            .Range("B11").Value = "Identische Aufgaben"
        Else
            .Range("B11").Value = "Abweichungen: " & objIndex.Count - lngGemeinsam
        End If
    End With
Fehler:
    If Err.Number <> 0 Then
        strFehler = Err.Number & " - " & Err.Description
        If Not objBlatt Is Nothing Then objBlatt.Range("B11") = "Abgebrochen - Ergebnis unvollständig"
        MsgBox strFehler, vbExclamation
    End If
End Sub
Private Sub TrefferAusgeben(ByVal objBlatt As Worksheet, ByVal lngZeile As Long, _
                            ByVal objAufgabe As Object, ByVal strVerfahren As String)
    With objBlatt
        .Cells(lngZeile, 1).Value = strVerfahren
        .Cells(lngZeile, 2).NumberFormat = "@"
        .Cells(lngZeile, 2).Value2 = objAufgabe.Subject
        .Cells(lngZeile, 3).Value = Choose(objAufgabe.Status + 1, "Nicht begonnen", "In Bearbeitung", "Erledigt", "Warten auf andere", "Zurückgestellt")
        .Cells(lngZeile, 4).Value = Choose(objAufgabe.Importance + 1, "Niedrig", "Normal", "Hoch")
        .Cells(lngZeile, 5).NumberFormat = "dd.mm.yyyy"
        If objAufgabe.DueDate <> DateSerial(4501, 1, 1) Then .Cells(lngZeile, 5).Value = objAufgabe.DueDate
        .Cells(lngZeile, 6).NumberFormat = "0%"
        .Cells(lngZeile, 6).Value = objAufgabe.PercentComplete / 100#
        .Cells(lngZeile, 7).NumberFormat = "@"
        .Cells(lngZeile, 7).Value2 = objAufgabe.EntryID
        .Cells(lngZeile, 7).ShrinkToFit = True
    End With
End Sub
        ]]>
    </code>
        )
            }
        }
    End Function
End Module

