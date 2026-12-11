Attribute VB_Name = "Summary"
Option Explicit

' Results summary: a sheet "Risk Summary N" next to every "Risk Results N", one page ready to
' print or to paste into a deck, with the go/no-go numbers of each output:
'   mean, standard deviation, P5, P50, P95, probability of a value below zero,
'   probability of reaching a target typed by the user (at least or at most the target),
'   and a GO or NO-GO decision against a required probability.
' The numbers are formulas over the results sheet, so a new target recalculates at once.
' The targets, the goals and the required probability of the latest summary carry over to the
' summary of the next run, matched by the address of each output.

Public Const SUMMARY_PREFIX As String = "Risk Summary "
Private Const RESULTS_PREFIX As String = "Risk Results "
Private Const DEFAULT_REQUIRED As Double = 0.9

' Columns of the table, counted from 1
Public Const SUM_COL_NAME As Long = 1
Public Const SUM_COL_CELL As Long = 2
Public Const SUM_COL_MEAN As Long = 3
Public Const SUM_COL_STD As Long = 4
Public Const SUM_COL_P5 As Long = 5
Public Const SUM_COL_P50 As Long = 6
Public Const SUM_COL_P95 As Long = 7
Public Const SUM_COL_LOSS As Long = 8
Public Const SUM_COL_GOAL As Long = 9
Public Const SUM_COL_TARGET As Long = 10
Public Const SUM_COL_REACH As Long = 11
Public Const SUM_COL_DECISION As Long = 12
Private Const SUM_COLUMNS As Long = 12
' Hidden column with the two goals of the list in the Goal column
Private Const LIST_COLUMN As Long = 14

Private Const HEADER_ROW As Long = 7
Private Const FIRST_ROW As Long = 8

Public Function ProduceSummary(ResultsWS As Worksheet, RiskOutputs As Collection, ByVal Iterations As Long, _
                               ByVal ScenarioLabel As String) As Worksheet
' Creates (or empties and fills again) the summary sheet of the results sheet ResultsWS
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim Goals As New Collection
    Dim Targets As New Collection
    Dim Required As Double
    Dim RiskOutput As ClsRiskOutput
    Dim FirstOutput As Range
    Dim FC As FormatCondition
    Dim N As Long
    Dim J As Long
    Dim R As Long
    Dim Rng As String
    Dim Fmt As String
    Dim Key As String
    Dim T As String
    Dim Gl As String
    Dim P As String
    Dim V As Variant

    N = RiskOutputs.Count
    If N = 0 Then Exit Function
    Set WB = ResultsWS.Parent
    ReadPrevious WB, Goals, Targets, Required
    Set WS = SummarySheetFor(ResultsWS)
    Set FirstOutput = ResultsWS.Range("OutputResults")

    With WS
        .Range("A1").Value = "Results Summary"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A2").Value = "Results sheet"
        .Hyperlinks.Add Anchor:=.Range("B2"), Address:=vbNullString, _
            SubAddress:=QuoteIfNeeded(ResultsWS.Name) & "!A1", TextToDisplay:=ResultsWS.Name
        If Len(ScenarioLabel) > 0 Then
            .Range("A3").Value = "Scenario"
            SetText .Range("B3"), ScenarioLabel
        End If
        .Range("A4").Value = "Iterations"
        .Range("B4").Value = Iterations
        .Range("A5").Value = "Required probability for GO"
        .Range("B5").Value = Required
        .Range("B5").NumberFormat = "0%"
        .Names.Add Name:="RequiredProbability", RefersTo:=.Range("B5")
        ThickBorders .Range("B5")
        .Range("A6").Value = "Date"
        .Range("B6").Value = Now
        .Range("B6").NumberFormat = "yyyy-mm-dd hh:mm"
        .Range("B2:B6").HorizontalAlignment = xlLeft

        .Cells(HEADER_ROW, 1).Resize(1, SUM_COLUMNS).Value = Array("Output", "Cell", "Mean", "Std. Deviation", _
            "P5", "P50", "P95", "P(< 0)", "Goal", "Target", "P(reach target)", "Decision")
        With .Cells(HEADER_ROW, 1).Resize(1, SUM_COLUMNS)
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
        End With

        ' The two goals of the list of the Goal column
        .Cells(1, LIST_COLUMN).Value = ">="
        .Cells(2, LIST_COLUMN).Value = "<="

        R = FIRST_ROW
        J = 0
        For Each RiskOutput In RiskOutputs
            J = J + 1
            Rng = QuoteIfNeeded(ResultsWS.Name) & "!" & FirstOutput.Offset(0, J - 1).Resize(Iterations, 1).Address
            Key = AddressWithSheet(RiskOutput.Cell)
            T = .Cells(R, SUM_COL_TARGET).Address
            Gl = .Cells(R, SUM_COL_GOAL).Address
            P = .Cells(R, SUM_COL_REACH).Address
            Fmt = OutputFormat(RiskOutput.Cell)

            SetText .Cells(R, SUM_COL_NAME), RiskOutput.Name
            SetText .Cells(R, SUM_COL_CELL), Key
            .Cells(R, SUM_COL_MEAN).Formula = "=AGGREGATE(1,6," & Rng & ")"
            .Cells(R, SUM_COL_STD).Formula = "=AGGREGATE(7,6," & Rng & ")"
            .Cells(R, SUM_COL_P5).Formula = "=AGGREGATE(16,6," & Rng & ",0.05)"
            .Cells(R, SUM_COL_P50).Formula = "=AGGREGATE(16,6," & Rng & ",0.5)"
            .Cells(R, SUM_COL_P95).Formula = "=AGGREGATE(16,6," & Rng & ",0.95)"
            .Cells(R, SUM_COL_MEAN).Resize(1, 5).NumberFormat = Fmt
            .Cells(R, SUM_COL_LOSS).Formula = "=IFERROR(COUNTIF(" & Rng & ",""<0"")/COUNT(" & Rng & "),NA())"

            ' Goal and target of the previous summary, if it had this output
            V = Lookup(Goals, Key)
            If CStr(V) = "<=" Then
                .Cells(R, SUM_COL_GOAL).Value = "<="
            Else
                .Cells(R, SUM_COL_GOAL).Value = ">="
            End If
            .Cells(R, SUM_COL_TARGET).NumberFormat = Fmt
            V = Lookup(Targets, Key)
            If IsNumberValue(V) Then .Cells(R, SUM_COL_TARGET).Value = V

            .Cells(R, SUM_COL_REACH).Formula = "=IF(ISNUMBER(" & T & "),IFERROR(IF(" & Gl & "=""<="",COUNTIF(" & Rng & _
                ",""<=""&" & T & "),COUNTIF(" & Rng & ","">=""&" & T & "))/COUNT(" & Rng & "),NA()),"""")"
            .Cells(R, SUM_COL_DECISION).Formula = "=IF(ISNUMBER(" & P & "),IF(" & P & ">=$B$5,""GO"",""NO-GO""),"""")"
            R = R + 1
        Next RiskOutput

        .Names.Add Name:="SummaryTable", RefersTo:=.Cells(FIRST_ROW, 1).Resize(N, SUM_COLUMNS)
        .Cells(FIRST_ROW, SUM_COL_LOSS).Resize(N, 1).NumberFormat = "0.0%"
        .Cells(FIRST_ROW, SUM_COL_REACH).Resize(N, 1).NumberFormat = "0.0%"
        .Cells(FIRST_ROW, SUM_COL_GOAL).Resize(N, 1).HorizontalAlignment = xlCenter
        ThickBorders .Cells(HEADER_ROW, 1).Resize(1, SUM_COLUMNS)
        ThickBorders .Cells(FIRST_ROW, 1).Resize(N, SUM_COLUMNS)
        ThickBorders .Cells(FIRST_ROW, SUM_COL_TARGET).Resize(N, 1)

        With .Cells(FIRST_ROW, SUM_COL_DECISION).Resize(N, 1)
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
            Set FC = .FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""GO""")
            FC.Interior.Color = RGB(0, 153, 0)
            FC.Font.Color = RGB(255, 255, 255)
            Set FC = .FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""NO-GO""")
            FC.Interior.Color = RGB(204, 0, 0)
            FC.Font.Color = RGB(255, 255, 255)
        End With

        ' Values first, so that the widths fit them
        .Calculate
        .Columns(1).Resize(, SUM_COLUMNS).AutoFit
        If .Columns(1).ColumnWidth < 12 Then .Columns(1).ColumnWidth = 12
        .Columns(LIST_COLUMN).Hidden = True

        ' How to use the table, under it and outside the print area
        .Cells(FIRST_ROW + N + 1, 1).Value = "Type a target and choose >= or <= in Goal. The decision is GO " & _
            "when the probability of reaching the target is at least the required probability (B5)."
        .Cells(FIRST_ROW + N + 1, 1).Font.Italic = True
    End With

    ' A list of the two goals in the Goal column; the reference to the hidden cells reads the same
    ' in every language of Excel
    On Error Resume Next
    With WS.Cells(FIRST_ROW, SUM_COL_GOAL).Resize(N, 1).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
            Formula1:="=" & WS.Cells(1, LIST_COLUMN).Resize(2, 1).Address
    End With
    ' One page wide, landscape. Without a printer Excel may refuse the page setup: it is skipped
    Application.PrintCommunication = False
    With WS.PageSetup
        .PrintArea = WS.Range("A1").Resize(FIRST_ROW + N - 1, SUM_COLUMNS).Address
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
    End With
    Application.PrintCommunication = True
    Err.Clear
    On Error GoTo 0

    WS.Calculate
    Set ProduceSummary = WS
End Function

Public Function IsSummarySheet(WS As Worksheet) As Boolean
    IsSummarySheet = (Left$(WS.Name, Len(SUMMARY_PREFIX)) = SUMMARY_PREFIX)
End Function

Public Function LatestSummarySheet(WB As Workbook) As Worksheet
' The "Risk Summary N" sheet with the largest N (Nothing when the workbook has none)
    Dim WS As Worksheet
    Dim Num As Long
    Dim Best As Long
    Dim Suffix As String

    Best = -1
    For Each WS In WB.Worksheets
        If IsSummarySheet(WS) Then
            Suffix = Mid$(WS.Name, Len(SUMMARY_PREFIX) + 1)
            If IsNumeric(Suffix) Then
                Num = CLng(Suffix)
                If Num > Best Then
                    Best = Num
                    Set LatestSummarySheet = WS
                End If
            End If
        End If
    Next WS
End Function

Private Function SummarySheetFor(ResultsWS As Worksheet) As Worksheet
' "Risk Summary N" for "Risk Results N": a new sheet after the results, or the same sheet emptied
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim SheetName As String

    Set WB = ResultsWS.Parent
    SheetName = SUMMARY_PREFIX & Mid$(ResultsWS.Name, Len(RESULTS_PREFIX) + 1)
    On Error Resume Next
    Set WS = WB.Worksheets(SheetName)
    On Error GoTo 0
    If WS Is Nothing Then
        Set WS = WB.Worksheets.Add(After:=ResultsWS)
        WS.Name = SheetName
    Else
        WS.Columns(LIST_COLUMN).Hidden = False
        ResetSheet WS
    End If
    Set SummarySheetFor = WS
End Function

Private Sub ReadPrevious(WB As Workbook, Goals As Collection, Targets As Collection, ByRef Required As Double)
' The goals, targets and required probability of the latest summary of the workbook
    Dim WS As Worksheet
    Dim Tbl As Range
    Dim V As Variant
    Dim I As Long
    Dim Key As String

    Required = DEFAULT_REQUIRED
    Set WS = LatestSummarySheet(WB)
    If WS Is Nothing Then Exit Sub
    On Error Resume Next
    V = Empty
    V = WS.Range("RequiredProbability").Value
    If IsNumberValue(V) Then
        If V > 0 And V <= 1 Then Required = CDbl(V)
    End If
    Set Tbl = WS.Range("SummaryTable")
    Err.Clear
    On Error GoTo 0
    If Tbl Is Nothing Then Exit Sub
    For I = 1 To Tbl.Rows.Count
        V = Tbl.Cells(I, SUM_COL_CELL).Value
        If Not IsError(V) Then
            Key = CStr(V)
            If Len(Key) > 0 Then
                Remember Goals, Key, Tbl.Cells(I, SUM_COL_GOAL).Value
                Remember Targets, Key, Tbl.Cells(I, SUM_COL_TARGET).Value
            End If
        End If
    Next I
End Sub

Private Sub Remember(Coll As Collection, ByVal Key As String, ByVal Value As Variant)
    If IsError(Value) Then Exit Sub
    On Error Resume Next
    Coll.Add Value, Key
End Sub

Private Function Lookup(Coll As Collection, ByVal Key As String) As Variant
' The value kept for Key, or Empty
    Lookup = Empty
    On Error Resume Next
    Lookup = Coll(Key)
End Function

Private Function OutputFormat(Cell As Range) As String
' The number format of the output cell, or two decimals with thousands for General
    Dim F As Variant
    F = Cell.NumberFormat
    If IsNull(F) Then F = "General"
    If F = "General" Or Len(F) = 0 Then
        OutputFormat = "#,##0.00"
    Else
        OutputFormat = CStr(F)
    End If
End Function

Private Function IsNumberValue(ByVal V As Variant) As Boolean
' True for a number read from a cell (not empty, text, an error or a logical value)
    Select Case VarType(V)
        Case vbDouble, vbSingle, vbCurrency, vbLong, vbInteger, vbDecimal
            IsNumberValue = True
        Case Else
            IsNumberValue = False
    End Select
End Function

Private Sub SetText(Cell As Range, ByVal Text As String)
' Writes Text as text, also when it starts with a character Excel would read as a formula
    Select Case Left$(Text, 1)
        Case "=", "+", "-", "@", "'"
            Cell.Value = "'" & Text
        Case Else
            Cell.Value = Text
    End Select
End Sub
