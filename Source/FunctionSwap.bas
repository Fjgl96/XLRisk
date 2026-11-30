Attribute VB_Name = "FunctionSwap"
Option Explicit

' Swap Functions: replaces every Risk function of the workbook by its value (the expected value of the
' distributions, 0 for RiskOutput, the last result of the statistics), so the file can be sent to people
' without XLRisk, and puts the functions back on the second press.
' The original formulas are kept in a hidden sheet named "XLRisk Swap".

Public Const SWAP_SHEET As String = "XLRisk Swap"

Public Sub SwapFunctions()
' Action for the Swap Functions button
    Dim WB As Workbook
    Dim N As Long

    Set WB = ActiveWorkBook
    If HasSwapSheet(WB) Then
        N = SwapIn(WB)
        MsgBox CStr(N) & " cells got their Risk functions back.", Title:="XLRisk Swap Functions"
    Else
        If MsgBox("Replace every Risk function of this workbook by its value, so that the file works without XLRisk?" & vbCrLf & vbCrLf & _
            "Distributions show their expected value, RiskOutput 0 and the statistics their last result. " _
            & "The original formulas are saved in a hidden sheet. Press Swap Functions again to restore them.", _
            vbOKCancel + vbQuestion, "XLRisk Swap Functions") = vbCancel Then Exit Sub
        N = SwapOut(WB)
        If N = 0 Then
            MsgBox "This workbook has no Risk functions to swap.", Title:="XLRisk Swap Functions"
        Else
            MsgBox CStr(N) & " cells now hold values instead of Risk functions." & vbCrLf & _
                "Press Swap Functions again to restore them.", Title:="XLRisk Swap Functions"
        End If
    End If
End Sub

Public Function HasSwapSheet(WB As Workbook) As Boolean
    Dim WS As Worksheet
    On Error Resume Next
    Set WS = WB.Worksheets(SWAP_SHEET)
    HasSwapSheet = Not WS Is Nothing
End Function

Public Function SwapOut(WB As Workbook) As Long
' Replaces the Risk functions by their expected values. Returns the number of cells changed.
    Dim OldSample As Boolean
    Dim OldAlerts As Boolean
    Dim Store As Worksheet
    Dim Sht As Worksheet
    Dim Formulas As Range
    Dim Cell As Range
    Dim NewFormula As String
    Dim N As Long

    OldSample = ProduceRandomSample
    ProduceRandomSample = False
    Set Store = WB.Worksheets.Add(After:=WB.Worksheets(WB.Worksheets.Count))
    Store.Name = SWAP_SHEET
    Store.Range("A1:C1").Value = Array("Sheet", "Cell", "Original formula")
    N = 0
    For Each Sht In WB.Worksheets
        If IsModelSheet(Sht) Then
            Set Formulas = Nothing
            On Error Resume Next
            Set Formulas = Sht.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If Not Formulas Is Nothing Then
                For Each Cell In Formulas
                    If Not Cell.HasArray Then
                        NewFormula = ReplaceRiskCalls(Sht, Cell.Formula)
                        If NewFormula <> Cell.Formula Then
                            N = N + 1
                            Store.Cells(N + 1, 1).Value = Sht.Name
                            Store.Cells(N + 1, 2).Value = Cell.Address
                            Store.Cells(N + 1, 3).Value = "'" & Cell.Formula
                            Cell.Formula = NewFormula
                        End If
                    End If
                Next Cell
            End If
        End If
    Next Sht
    ProduceRandomSample = OldSample
    If N = 0 Then
        OldAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        Store.Delete
        Application.DisplayAlerts = OldAlerts
    Else
        Store.Visible = xlSheetHidden
    End If
    Application.CalculateFull
    SwapOut = N
End Function

Public Function SwapIn(WB As Workbook) As Long
' Puts back the formulas saved by SwapOut. Returns the number of cells restored.
    Dim Store As Worksheet
    Dim Row As Long
    Dim N As Long
    Dim OldAlerts As Boolean

    Set Store = WB.Worksheets(SWAP_SHEET)
    Row = 2
    N = 0
    Do While Len(CStr(Store.Cells(Row, 1).Value)) > 0
        On Error Resume Next
        WB.Worksheets(CStr(Store.Cells(Row, 1).Value)).Range(CStr(Store.Cells(Row, 2).Value)).Formula = _
            CStr(Store.Cells(Row, 3).Value)
        If Err.Number = 0 Then N = N + 1
        Err.Clear
        On Error GoTo 0
        Row = Row + 1
    Loop
    OldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Store.Visible = xlSheetVisible
    Store.Delete
    Application.DisplayAlerts = OldAlerts
    Application.CalculateFull
    SwapIn = N
End Function

Public Function ReplaceRiskCalls(Sht As Worksheet, ByVal Formula As String) As String
' Replaces each call to a Risk function inside Formula by its value, so the formula works
' without XLRisk: the expected value of the distributions and of RiskSimtable, 0 for RiskOutput
' and the last result of the statistics (NA() when the cell has no result yet).
' A distribution whose value cannot be evaluated is left as it is.
    Dim FunctionList As Variant
    Dim ResultList As Variant
    Dim Fn As Variant
    Dim Pos As Long
    Dim Best As Long
    Dim BestLen As Long
    Dim BestIsResult As Boolean
    Dim P As Long
    Dim Q As Long
    Dim CallText As String
    Dim V As Variant
    Dim Lit As String

    FunctionList = RiskFunctionList()
    ResultList = ResultFunctionList()
    Pos = 1
    Do
        ' Earliest call of any function to replace, from Pos
        Best = 0
        BestIsResult = False
        For Each Fn In FunctionList
            P = FindCall(Formula, CStr(Fn), Pos)
            If P > 0 And (Best = 0 Or P < Best) Then
                Best = P
                BestLen = Len(Fn)
            End If
        Next Fn
        For Each Fn In ResultList
            P = FindCall(Formula, CStr(Fn), Pos)
            If P > 0 And (Best = 0 Or P < Best) Then
                Best = P
                BestLen = Len(Fn)
                BestIsResult = True
            End If
        Next Fn
        P = FindCall(Formula, SIMTABLE_FUNCTION, Pos)
        If P > 0 And (Best = 0 Or P < Best) Then
            Best = P
            BestLen = Len(SIMTABLE_FUNCTION)
        End If
        If Best = 0 Then Exit Do
        Q = MatchingParen(Formula, Best + BestLen)
        If Q = 0 Then Exit Do
        CallText = Mid$(Formula, Best, Q - Best + 1)
        V = Sht.Evaluate(CallText)
        Lit = vbNullString
        If IsError(V) Or Not IsNumeric(V) Or VarType(V) = vbString Or VarType(V) = vbBoolean Then
            If BestIsResult Then Lit = "NA()"
        Else
            Lit = NumberText(CDbl(V))
        End If
        If Len(Lit) > 0 Then
            Formula = Left$(Formula, Best - 1) & Lit & Mid$(Formula, Q + 1)
            Pos = Best + Len(Lit)
        Else
            Pos = Q + 1
        End If
    Loop
    ReplaceRiskCalls = Formula
End Function
