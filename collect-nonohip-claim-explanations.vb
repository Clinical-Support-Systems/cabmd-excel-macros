Option Explicit

Public Sub CollectNonOHIPClaims()
    Const EXP_HEADER As String = "Exp. Codes"
    Const CLAIM_HEADER As String = "Claim #"

    Dim ws As Worksheet, dest As Worksheet
    Dim expHdr As Range
    Dim expCol As Long, claimCol As Long
    Dim r As Long, rStart As Long, rEnd As Long
    Dim pasteRow As Long
    Dim idVal As String, claimVal As String, expVal As Variant

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Recreate output sheet
    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets("All_ExpCodes").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set dest = Worksheets.Add(After:=Sheets(Sheets.Count))
    dest.Name = "All_ExpCodes"
    dest.Range("A1:F1").Value = Array("Sheet", "Row", "Claim #", "Identifier", "Exp. Code", "Link")
    pasteRow = 2

    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like "rptFinancial*" Then
            Set expHdr = FindHeaderCell(ws, EXP_HEADER)
            If Not expHdr Is Nothing Then
                expCol = expHdr.Column
                claimCol = FindHeaderCol(ws, CLAIM_HEADER)

                rStart = expHdr.Row + 1
                rEnd = ws.Cells(ws.Rows.Count, expCol).End(xlUp).Row

                If rEnd >= rStart Then
                    For r = rStart To rEnd
                        ' Only take non-OHIP rows ? column E = "N"
                        If UCase$(Trim$(ws.Cells(r, 5).Text)) = "N" Then
                            ' Claim # (keep leading zeros by using .Text)
                            claimVal = ""
                            If claimCol > 0 Then claimVal = ws.Cells(r, claimCol).Text

                            ' Exp. Code value
                            expVal = ws.Cells(r, expCol).Value

                            ' ?? Identifier: scan across the row for DB# (handles "Direct Bill" + line breaks/spaces)
                            idVal = FindDBIdentifierInRow(ws, r, 1, 26) ' search A:Z (adjust width if needed)

                            ' Output only if we have at least Exp Code or Identifier (your call—remove this check if not needed)
                            If LenB(idVal) > 0 Or LenB(expVal & "") > 0 Then
                                With dest
                                    .Cells(pasteRow, 1).Value = ws.Name
                                    .Cells(pasteRow, 2).Value = r
                                    .Cells(pasteRow, 3).Value = claimVal
                                    .Cells(pasteRow, 4).Value = idVal
                                    .Cells(pasteRow, 5).Value = expVal

                                    ' Real hyperlink back to source row (column A of that row)
                                    .Hyperlinks.Add anchor:=.Cells(pasteRow, 6), _
                                        Address:="", _
                                        SubAddress:="'" & ws.Name & "'!A" & r, _
                                        TextToDisplay:="Go"
                                End With
                                pasteRow = pasteRow + 1
                            End If
                        End If
                    Next r
                End If
            End If
        End If
    Next ws

    With dest.UsedRange
        .Columns.AutoFit
        .AutoFilter
    End With

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Done! " & (pasteRow - 2) & " non-OHIP rows collected into '" & dest.Name & "'.", vbInformation
End Sub

'================ Helpers ================

Private Function FindHeaderCell(ByVal ws As Worksheet, ByVal headerText As String) As Range
    Dim f As Range
    Set f = ws.Rows("1:50").Find(What:=headerText, LookIn:=xlValues, LookAt:=xlWhole, _
                                 SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
    Set FindHeaderCell = f
End Function

Private Function FindHeaderCol(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim c As Range
    Set c = FindHeaderCell(ws, headerText)
    If Not c Is Nothing Then FindHeaderCol = c.Column Else FindHeaderCol = 0
End Function

' Scan columns colFirst..colLast on row r for an identifier like DB00019719 (spaces/line breaks ok)
Private Function FindDBIdentifierInRow(ByVal ws As Worksheet, ByVal r As Long, _
                                       ByVal colFirst As Long, ByVal colLast As Long) As String
    Dim c As Long, txt As String, hit As String

    For c = colFirst To colLast
        ' Use .Text to capture the displayed value (preserves formatting, line breaks)
        txt = ws.Cells(r, c).Text
        hit = ExtractDBIdentifier(txt)
        If LenB(hit) > 0 Then
            FindDBIdentifierInRow = hit
            Exit Function
        End If
    Next c
    FindDBIdentifierInRow = ""
End Function

' Extracts DB identifier from any text, tolerant to spaces and newlines
Private Function ExtractDBIdentifier(ByVal raw As String) As String
    Dim cleaned As String
    Dim re As Object, m As Object

    ' Normalize: remove spaces and CR/LF so "DB 000123" or "DB" & vbLf & "000123" work
    cleaned = UCase$(raw)
    cleaned = Replace(cleaned, vbCr, "")
    cleaned = Replace(cleaned, vbLf, "")
    cleaned = Replace(cleaned, " ", "")

    ' Now look for DB followed by digits (keep leading zeros)
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "DB[0-9]+"
    re.IgnoreCase = True

    If re.test(cleaned) Then
        Set m = re.Execute(cleaned)
        ExtractDBIdentifier = m(0).Value
    Else
        ExtractDBIdentifier = ""
    End If
End Function


