Attribute VB_Name = "Scenarios"
Option Explicit
Option Base 1

' Scenarios in one run, as RiskSimtable in @RISK. RiskSimtable({10, 20, 30}) is written as an
' argument of a Risk function, and the XLRisk sheet says which element is in use:
'     =RiskNormal(RiskSimtable({10, 20, 30}), 5)
' With "All" in the cell "Scenario to run" of the XLRisk sheet, Run simulates every scenario one
' after the other. Each scenario gets its own results sheet, and all of them use the same seed
' (the same random numbers), so the scenarios differ only by the values of RiskSimtable.

Public Const SIMTABLE_FUNCTION As String = "RiskSimtable"
Public Const SIMTABLE_INDEX As String = "SimTableIndex"
' Text of the cell SimTableIndex that runs every scenario
Public Const SCENARIOS_ALL As String = "All"

Public Function RiskSimtable(Values As Variant, Optional Position As Variant) As Variant
Attribute RiskSimtable.VB_Description = "Value of the scenario in use. As an argument of a Risk function it runs one simulation per scenario: =RiskNormal(RiskSimtable({10,20,30}),5)"
Attribute RiskSimtable.VB_ProcData.VB_Invoke_Func = " \n20"
'   Returns the value of Values that belongs to the scenario in use.
'   Values: range or array with one value per scenario.
'   The scenario in use is the number in the cell "Scenario to run" of the XLRisk sheet; when it
'   says "All" the model shows the first scenario.
'   Position: optional. A fixed element, instead of the scenario in use.
    Dim List() As Double
    Dim WB As Workbook
    Dim K As Variant

    Application.Volatile True
    On Error GoTo Invalid
    If Not ReadNumbers(Values, List) Then GoTo Invalid
    If IsMissing(Position) Then
        K = 1
        Set WB = ActiveWorkbook
        On Error Resume Next
        If TypeOf Application.Caller Is Range Then Set WB = Application.Caller.Parent.Parent
        If Not WB Is Nothing Then K = WB.Worksheets("XLRisk").Range(SIMTABLE_INDEX).Value
        On Error GoTo Invalid
        If Not IsNumeric(K) Then K = 1   '"All": the model shows the first scenario
        If K < 1 Then K = 1
    Else
        K = Position
        If Not IsNumeric(K) Then GoTo Invalid
    End If
    K = CDbl(K)
    If K > UBound(List) Then GoTo Invalid
    RiskSimtable = List(CLng(K))
    Exit Function
Invalid:
    RiskSimtable = CVErr(xlErrValue)
End Function

Public Function ScenarioIndex(WB As Workbook) As Variant
' Value of the cell "Scenario to run" of the XLRisk sheet: "All" or a scenario number.
' Empty when the workbook has no such cell.
    On Error Resume Next
    ScenarioIndex = WB.Worksheets("XLRisk").Range(SIMTABLE_INDEX).Value
End Function

Public Sub SetScenarioIndex(WB As Workbook, ByVal Value As Variant)
' Writes the cell "Scenario to run", adding the setting when the workbook does not have it
' (workbooks set up before version 1.3)
    Dim XLRisk As Worksheet
    Dim Cell As Range

    On Error GoTo Failed
    Set XLRisk = WB.Worksheets("XLRisk")
    Set Cell = Nothing
    On Error Resume Next
    Set Cell = XLRisk.Range(SIMTABLE_INDEX)
    On Error GoTo Failed
    If Cell Is Nothing Then
        Set Cell = XLRisk.Cells(14, 2)
        XLRisk.Names.Add Name:=SIMTABLE_INDEX, RefersTo:=Cell
        XLRisk.Cells(14, 1).Value = "Scenario to run (RiskSimtable): All or a number"
        XLRisk.Cells(14, 1).Font.Italic = True
    End If
    Cell.Value = Value
    Exit Sub
Failed:
End Sub

Public Function RunsAllScenarios(ByVal Index As Variant) As Boolean
' True when the cell "Scenario to run" says to run every scenario
    Dim S As String
    On Error GoTo No
    S = UCase$(Trim$(CStr(Index)))
    RunsAllScenarios = (S = UCase$(SCENARIOS_ALL) Or S = "TODOS")
    Exit Function
No:
    RunsAllScenarios = False
End Function

Public Function ScenarioCount(WB As Workbook, Optional ByRef Message As String) As Long
' Number of simulations that one Run performs:
'   0  the model has no RiskSimtable
'   1  one simulation: the cell "Scenario to run" holds a scenario number, or there is one value
'   N  N simulations, one per scenario ("All" in the cell, and every RiskSimtable has N values)
'  -1  nothing is simulated: the values of RiskSimtable cannot be read, their numbers differ,
'      or the scenario asked does not exist. Message says why (the caller shows it).
    Dim SimTables As Collection
    Dim Cell As Range
    Dim N As Long
    Dim M As Long
    Dim K As Double

    ScenarioCount = 0
    Message = vbNullString
    Set SimTables = New Collection
    SimTableCells WB, SimTables
    If SimTables.Count = 0 Then Exit Function

    ' Every RiskSimtable must have the same number of values
    For Each Cell In SimTables
        M = SimTableLength(WB, Cell)
        If M < 0 Then
            Message = "The RiskSimtable functions in cell " & AddressWithSheet(Cell) & _
                " do not have the same number of values."
            ScenarioCount = -1
            Exit Function
        ElseIf M = 0 Then
            Message = "The values of RiskSimtable in cell " & AddressWithSheet(Cell) & " cannot be read." & _
                vbCrLf & "Use a range or an array of numbers, like RiskSimtable({10, 20, 30})."
            ScenarioCount = -1
            Exit Function
        End If
        If N = 0 Then N = M
        If M <> N Then
            Message = "Every RiskSimtable must have the same number of values." & vbCrLf & _
                "Cell " & AddressWithSheet(Cell) & " has " & CStr(M) & " and the others have " & CStr(N) & "."
            ScenarioCount = -1
            Exit Function
        End If
    Next Cell

    ' A workbook set up before version 1.3 has no cell "Scenario to run": like a new XLRisk
    ' sheet, it runs every scenario
    If IsEmpty(ScenarioIndex(WB)) Or RunsAllScenarios(ScenarioIndex(WB)) Then
        ScenarioCount = N
        Exit Function
    End If
    ' A single scenario: it has to be one of the values
    If IsNumeric(ScenarioIndex(WB)) Then
        K = CDbl(ScenarioIndex(WB))
        If K >= 1 And K > N Then
            Message = "The cell ""Scenario to run"" asks for scenario " & CStr(K) & _
                ", but the RiskSimtable functions have " & CStr(N) & " values."
            ScenarioCount = -1
            Exit Function
        End If
    End If
    ScenarioCount = 1
End Function

Public Sub SimTableCells(WB As Workbook, Coll As Collection)
' Adds the cells of the model whose formula uses RiskSimtable
    Dim Sht As Worksheet
    Dim Formulas As Range
    Dim Cell As Range

    For Each Sht In WB.Worksheets
        If IsModelSheet(Sht) Then
            Set Formulas = Nothing
            On Error Resume Next
            Set Formulas = Sht.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If Not Formulas Is Nothing Then
                For Each Cell In Formulas
                    If FindCall(Cell.Formula, SIMTABLE_FUNCTION, 1) > 0 Then Coll.Add Cell, AddressWithSheet(Cell)
                Next Cell
            End If
        End If
    Next Sht
End Sub

Public Function SimTableLength(WB As Workbook, Cell As Range) As Long
' Number of values of the RiskSimtable functions in Cell (they all must agree):
' 0 when a value cannot be read, -1 when two RiskSimtable of the cell differ
    Dim F As String
    Dim Pos As Long
    Dim P As Long
    Dim M As Long
    Dim N As Long
    Dim V As Variant

    F = Cell.Formula
    Pos = 1
    Do
        P = FindCall(F, SIMTABLE_FUNCTION, Pos)
        If P = 0 Then Exit Do
        Pos = P + Len(SIMTABLE_FUNCTION)
        P = InStr(P, F, "(")
        If P = 0 Then
            SimTableLength = 0
            Exit Function
        End If
        On Error GoTo Failed
        ' Evaluated on the sheet of the cell, where its references and names mean what the
        ' formula means (Workbook has no Evaluate method)
        V = Cell.Worksheet.Evaluate(FirstArgumentText(F, P))
        On Error GoTo 0
        M = 0
        ' Only the numbers count: an empty cell is not a value of the scenario (an empty
        ' range is evaluated as an array of empty values)
        If TypeName(V) = "Range" Then
            M = WorksheetFunction.Count(V)
        ElseIf IsArray(V) Then
            M = NumericElements(V)
        ElseIf IsNumeric(V) Then
            M = 1
        End If
        If M < 1 Then
            SimTableLength = 0
            Exit Function
        End If
        If N = 0 Then N = M
        If M <> N Then
            SimTableLength = -1
            Exit Function
        End If
    Loop
    SimTableLength = N
    Exit Function
Failed:
    SimTableLength = 0
End Function

Private Function NumericElements(Arr As Variant) As Long
' Number of elements of Arr (one or two dimensions) that hold a number
    Dim I As Long
    Dim J As Long
    Dim N As Long

    If NumberOfArrayDimensions(Arr) > 1 Then
        For I = LBound(Arr, 1) To UBound(Arr, 1)
            For J = LBound(Arr, 2) To UBound(Arr, 2)
                N = N + NumericCount(Arr(I, J))
            Next J
        Next I
    Else
        For I = LBound(Arr, 1) To UBound(Arr, 1)
            N = N + NumericCount(Arr(I))
        Next I
    End If
    NumericElements = N
End Function

Private Function NumericCount(X As Variant) As Long
    NumericCount = 0
    Select Case VarType(X)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal, vbByte
            NumericCount = 1
    End Select
End Function
