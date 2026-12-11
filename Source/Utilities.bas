Attribute VB_Name = "Utilities"
Option Explicit
Option Base 1

Sub CollectRiskInputs(Coll As Collection)
'  Adds all risk inputs of the ActiveWorkbook (cell with risk formulas) to Coll
'  On Exit The collection contains the risk input cells
    Dim Sht As Worksheet
    Dim Formulas As Range
    Dim Cell As Range
    Dim RiskFunction As Variant
    Dim FunctionList As Variant
    Dim RiskInput As ClsRiskInput
    Dim Formula As String
    Dim Pos As Long
        
    FunctionList = RiskFunctionList()
        
    For Each Sht In ActiveWorkBook.Worksheets 'loop through the sheets in the workbook
        On Error GoTo Error 'in case there are no formulas
        'Limit the search to the UsedRange and use SpecialCells to reduce looping further
        Set Formulas = Sht.UsedRange.SpecialCells(xlCellTypeFormulas)
        For Each Cell In Formulas 'loop through the SpecialCells only
            '  Check whether the formula contains a Risk function
            Formula = Cell.Formula
            Pos = InStr(1, Formula, "risk", vbTextCompare)
            If Pos > 0 Then
                For Each RiskFunction In FunctionList
                     If InStr(Pos, Formula, RiskFunction & "(", vbTextCompare) > 0 Then
                         Set RiskInput = New ClsRiskInput
                         RiskInput.Init Cell
                         Call Coll.Add(RiskInput, AddressWithSheet(Cell))
                         Exit For
                     End If
                Next RiskFunction
            End If
        Next Cell
        Set Formulas = Nothing
NextSheet:
    Next Sht
    Exit Sub
Error:
    Resume NextSheet
End Sub

Public Function OneRiskFunctionPerCell(Coll As Collection) As Boolean
    Dim RiskInput As ClsRiskInput
    Dim FunctionList As Variant
    Dim RiskFunction As Variant
    Dim Count As Integer
    Dim Pos As Integer
    
    OneRiskFunctionPerCell = True
    FunctionList = RiskFunctionList()
    For Each RiskInput In Coll
        Count = 0
        For Each RiskFunction In FunctionList
            Pos = 1
            Do Until Pos = 0
                ' Match the name followed by "(" so that RiskLogNorm is not counted inside RiskLognorm2
                Pos = InStr(Pos, RiskInput.Cell.Formula, RiskFunction & "(", vbTextCompare)
                If Pos > 0 Then
                    Count = Count + 1
                    Pos = Pos + Len(RiskFunction)
                End If
            If Count > 1 Then
                OneRiskFunctionPerCell = False
                Inform "XLRisk allows only one risk function per cell. Cell " & AddressWithSheet(RiskInput.Cell) & _
                    " contains more than one risk function", "Multiple risk functions in cell"
                Exit Function
            End If
            Loop
        Next RiskFunction
    Next RiskInput
End Function

Public Function InputCells() As Variant
' Returns an array of cells containing input formulas in the Active Workbook
' Can be used as an array function in Excel
    Dim I As Integer
    Dim Coll As New Collection
    Dim Cell As Range
    Dim Result() As Variant
    CollectRiskInputs Coll
    
    ' Convert collection to an array
    ReDim Result(Coll.Count, 2)
    For I = 1 To Coll.Count
      Set Cell = Coll(I).Cell
      Result(I, 1) = AddressWithSheet(Cell)
      Result(I, 2) = Right(Cell.Formula, Len(Cell.Formula) - 1)
    Next I
    
    InputCells = Result
End Function

Public Sub CollectRiskOutputs(Coll As Collection)
'  Adds all risk outputs of the ActiveWorkbook to Coll
'  The collection contains pairs (name, output cells)
'  Assumes XLRisk sheet exists
    Dim Sht As Worksheet
    Dim R As Range
    Dim RiskOutputRange As Range
    Dim Row As Integer
    Dim Cell As Range
    Dim RiskOutput As ClsRiskOutput
    Dim Seen As New Collection
    
    Set Sht = ActiveWorkBook.Worksheets("XLRisk")
    Set R = Sht.Range("RiskOutputs").CurrentRegion
    
    For Row = 2 To R.Rows.Count
        If IsError(R.Cells(Row, 1).Value) Then
            Err.Raise vbObjectError + 513, "XLRisk", "The output in cell " & R.Cells(Row, 1).Address(False, False) & _
                " of the XLRisk sheet shows an error. Select that cell, press F2 and Enter to recalculate it, " & _
                "or delete the row and add the output again."
        End If
        Set RiskOutputRange = Range(R.Cells(Row, 1).Value)
        For Each Cell In RiskOutputRange
            Set RiskOutput = New ClsRiskOutput
            RiskOutput.Init R.Cells(Row, 2).Value, Cell
            Coll.Add RiskOutput
            MarkSeen Seen, AddressWithSheet(Cell)
        Next Cell
    Next Row

    ' Outputs marked in their formula with RiskOutput
    CollectFormulaOutputs Coll, Seen
End Sub

Private Sub CollectFormulaOutputs(Coll As Collection, Seen As Collection)
' Adds the cells whose formula contains RiskOutput( and are not outputs already
    Dim Sht As Worksheet
    Dim Formulas As Range
    Dim Cell As Range
    Dim OutputItem As ClsRiskOutput
    Dim Key As String

    For Each Sht In ActiveWorkBook.Worksheets
        If Sht.Name <> "XLRisk" And Left(Sht.Name, 13) <> "Risk Results " And Not IsSummarySheet(Sht) Then
            Set Formulas = Nothing
            On Error Resume Next
            Set Formulas = Sht.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If Not Formulas Is Nothing Then
                For Each Cell In Formulas
                    If InStr(1, Cell.Formula, "RiskOutput(", vbTextCompare) > 0 Then
                        Key = AddressWithSheet(Cell)
                        If Not IsSeen(Seen, Key) Then
                            Set OutputItem = New ClsRiskOutput
                            OutputItem.Init RiskOutputName(Cell), Cell
                            Coll.Add OutputItem
                            MarkSeen Seen, Key
                        End If
                    End If
                Next Cell
            End If
        End If
    Next Sht
End Sub

Private Function RiskOutputName(Cell As Range) As String
' The name given as first argument of RiskOutput("Name"); the cell address otherwise
    Dim F As String
    Dim Pos As Long
    Dim Rest As String
    Dim EndPos As Long

    F = Cell.Formula
    Pos = InStr(1, F, "RiskOutput(", vbTextCompare)
    Rest = LTrim(Mid(F, Pos + Len("RiskOutput(")))
    If Left(Rest, 1) = """" Then
        EndPos = InStr(2, Rest, """")
        If EndPos > 2 Then RiskOutputName = Mid(Rest, 2, EndPos - 2)
    End If
    If Len(RiskOutputName) = 0 Then RiskOutputName = AddressWithSheet(Cell)
End Function

Private Sub MarkSeen(Seen As Collection, Key As String)
    On Error Resume Next
    Seen.Add True, Key
End Sub

Private Function IsSeen(Seen As Collection, Key As String) As Boolean
    Dim Dummy As Variant
    On Error GoTo NotSeen
    Dummy = Seen(Key)
    IsSeen = True
    Exit Function
NotSeen:
    IsSeen = False
End Function

Public Sub ThickBorders(R As Range)
    With R
        R.Borders(xlEdgeTop).LineStyle = xlContinuous
        R.Borders(xlEdgeTop).Weight = xlMedium
        R.Borders(xlEdgeBottom).LineStyle = xlContinuous
        R.Borders(xlEdgeBottom).Weight = xlMedium
        R.Borders(xlEdgeLeft).LineStyle = xlContinuous
        R.Borders(xlEdgeLeft).Weight = xlMedium
        R.Borders(xlEdgeRight).LineStyle = xlContinuous
        R.Borders(xlEdgeRight).Weight = xlMedium
    End With
End Sub

Public Function QuoteIfNeeded(S As String) As String
    If S Like "*[!0-9a-zA-Z]*" Then
        QuoteIfNeeded = "'" & S & "'"
    Else
        QuoteIfNeeded = S
    End If
End Function

Public Function AddressWithSheet(R As Range) As String
    AddressWithSheet = QuoteIfNeeded(R.Parent.Name) & "!" & R.Address
End Function

Public Function NameOrAddress(R As Range) As String
    On Error Resume Next
    NameOrAddress = R.Name.Name
    If Len(NameOrAddress) = 0 Then NameOrAddress = AddressWithSheet(R)
End Function

Public Function InputLabels(Inputs As Collection) As Variant
' Labels of the risk inputs for the tornado charts and the tables of the results sheet, as @RISK
' names its inputs (1-based array, in the order of Inputs):
'   0. the name given with RiskName in the formula of the cell (since version 1.4);
'   1. a defined name of the cell;
'   2. the row label: the nearest text to the left of the cell, in the same row. When two inputs
'      have the same row label (a line of the model with one input per year), the column header
'      is added: the nearest text above the cell, in the same column ("Ventas - 2027");
'   3. the address of the cell, as before, when there is no text to use.
' Labels that still repeat get the address of the cell. The results sheet keeps the address (or
' the defined name) in its row 2, which the statistics functions use to find the cell.
    Dim Labels() As String
    Dim Before() As String
    Dim Kinds() As Long         '0 RiskName, 1 defined name, 2 row label, 3 address
    Dim I As Long
    Dim N As Long
    Dim Header As String
    Dim Cell As Range

    N = Inputs.Count
    If N = 0 Then
        InputLabels = Array()
        Exit Function
    End If
    ReDim Labels(1 To N)
    ReDim Kinds(1 To N)
    For I = 1 To N
        Set Cell = Inputs(I).Cell
        Labels(I) = RiskNameOf(Cell)
        Kinds(I) = 0
        If Len(Labels(I)) = 0 Then
            Labels(I) = DefinedNameOf(Cell)
            Kinds(I) = 1
        End If
        If Len(Labels(I)) = 0 Then
            Labels(I) = NearestText(Cell, 0, -1)
            Kinds(I) = 2
        End If
        If Len(Labels(I)) = 0 Then
            Labels(I) = AddressWithSheet(Cell)
            Kinds(I) = 3
        End If
    Next I
    ' Row labels used by more than one input: add the column header. The repeats are counted on
    ' a copy, so that renaming one input does not hide the repeat from the next one
    Before = Labels
    For I = 1 To N
        If Kinds(I) = 2 And CountLabel(Before, I) > 1 Then
            Header = ColumnHeader(Inputs(I).Cell)
            If Len(Header) > 0 Then Labels(I) = Labels(I) & " - " & Header
        End If
    Next I
    ' Labels that still repeat: add the address
    Before = Labels
    For I = 1 To N
        If Kinds(I) <> 3 And CountLabel(Before, I) > 1 Then
            Labels(I) = Labels(I) & " (" & Inputs(I).Cell.Address(False, False) & ")"
        End If
    Next I
    InputLabels = Labels
End Function

Private Function CountLabel(Labels() As String, ByVal I As Long) As Long
' How many labels are equal to Labels(I), without case, counting itself
    Dim J As Long
    For J = LBound(Labels) To UBound(Labels)
        If StrComp(Labels(J), Labels(I), vbTextCompare) = 0 Then CountLabel = CountLabel + 1
    Next J
End Function

Private Function ColumnHeader(Cell As Range) As String
' The column header of an input: the nearest text above it or, when the headers are numbers or
' dates (years, months), the displayed text of the top row of its block of cells
    Dim Block As Range
    ColumnHeader = NearestText(Cell, -1, 0)
    If Len(ColumnHeader) > 0 Then Exit Function
    On Error Resume Next
    Set Block = Cell.CurrentRegion
    If Block Is Nothing Then Exit Function
    If Block.Row < Cell.Row Then
        ColumnHeader = Trim$(Block.Worksheet.Cells(Block.Row, Cell.Column).Text)
    End If
End Function

Private Function DefinedNameOf(Cell As Range) As String
' The defined name of the cell without its sheet ("Ventas", not "Modelo!Ventas"); empty if none
    Dim S As String
    On Error Resume Next
    S = Cell.Name.Name
    On Error GoTo 0
    If InStr(S, "!") > 0 Then S = Mid$(S, InStrRev(S, "!") + 1)
    DefinedNameOf = S
End Function

Private Function NearestText(Cell As Range, ByVal DRow As Long, ByVal DCol As Long) As String
' The nearest cell with text from Cell in one direction (DRow, DCol = -1 or 0), up to 50 cells
' away: the row label (to the left) or the column header (above). Numbers, dates and errors are
' skipped. Empty if there is none.
    Const MAX_STEPS As Long = 50
    Dim R As Long
    Dim C As Long
    Dim K As Long
    Dim V As Variant
    Dim S As String

    R = Cell.Row
    C = Cell.Column
    For K = 1 To MAX_STEPS
        R = R + DRow
        C = C + DCol
        If R < 1 Or C < 1 Then Exit For
        V = Cell.Worksheet.Cells(R, C).Value
        If VarType(V) = vbString Then
            S = Trim$(Replace(Replace(CStr(V), vbLf, " "), vbCr, " "))
            If Len(S) > 0 Then
                If Len(S) > 40 Then S = Left$(S, 38) & ".."
                NearestText = S
                Exit Function
            End If
        End If
    Next K
End Function

Public Function IsModelSheet(WS As Worksheet) As Boolean
' The sheets that hold the model: not the XLRisk sheet, the results, their summaries, the
' comparison nor the sheet where Swap Functions keeps the original formulas
    IsModelSheet = WS.Name <> SWAP_SHEET And WS.Name <> "XLRisk" And WS.Name <> COMPARE_SHEET _
        And Left$(WS.Name, 13) <> "Risk Results " And Not IsSummarySheet(WS)
End Function

Public Function NumberText(ByVal X As Double) As String
' A number as formula text, with a dot as decimal separator and negatives in parentheses
    Dim S As String
    S = Trim$(Str$(X))
    If Left$(S, 1) = "." Then S = "0" & S
    If Left$(S, 2) = "-." Then S = "-0" & Mid$(S, 2)
    If X < 0 Then S = "(" & S & ")"
    NumberText = S
End Function

Public Function FindCall(ByVal Formula As String, ByVal Fn As String, ByVal Start As Long) As Long
' Position of "Fn(" in Formula from Start, as a whole function name and outside text in quotes
    Dim P As Long
    Dim Before As String
    P = InStr(Start, Formula, Fn & "(", vbTextCompare)
    Do While P > 0
        If P > 1 Then Before = Mid$(Formula, P - 1, 1) Else Before = ""
        If Not (Before Like "[A-Za-z0-9_.]") And Not InsideQuotes(Formula, P) Then
            FindCall = P
            Exit Function
        End If
        P = InStr(P + 1, Formula, Fn & "(", vbTextCompare)
    Loop
    FindCall = 0
End Function

Public Function InsideQuotes(ByVal Formula As String, ByVal P As Long) As Boolean
' True when position P of Formula is inside text in quotes
    Dim I As Long
    Dim Inside As Boolean
    For I = 1 To P - 1
        If Mid$(Formula, I, 1) = """" Then Inside = Not Inside
    Next I
    InsideQuotes = Inside
End Function

Public Function MatchingParen(ByVal Formula As String, ByVal OpenPos As Long) As Long
' Position of the parenthesis that closes the one at OpenPos; 0 if there is none
    Dim I As Long
    Dim Depth As Long
    Dim Ch As String
    Dim InText As Boolean
    For I = OpenPos To Len(Formula)
        Ch = Mid$(Formula, I, 1)
        If Ch = """" Then
            InText = Not InText
        ElseIf Not InText Then
            If Ch = "(" Then
                Depth = Depth + 1
            ElseIf Ch = ")" Then
                Depth = Depth - 1
                If Depth = 0 Then
                    MatchingParen = I
                    Exit Function
                End If
            End If
        End If
    Next I
    MatchingParen = 0
End Function

Public Function FirstArgumentText(ByVal Formula As String, ByVal OpenPos As Long) As String
' Text of the first argument of the function call whose opening parenthesis is at OpenPos.
' Parentheses and braces ({10, 20, 30}) nest: a comma inside them does not end the argument.
    Dim I As Long
    Dim Depth As Long
    Dim StartPos As Long
    Dim EndPos As Long
    Dim Ch As String
    Dim InText As Boolean

    Depth = 1
    StartPos = OpenPos + 1
    For I = OpenPos + 1 To Len(Formula)
        Ch = Mid$(Formula, I, 1)
        If Ch = """" Then
            InText = Not InText
        ElseIf Not InText Then
            If Ch = "(" Or Ch = "{" Then
                Depth = Depth + 1
            ElseIf Ch = ")" Or Ch = "}" Then
                Depth = Depth - 1
                If Depth = 0 Then
                    EndPos = I - 1
                    Exit For
                End If
            ElseIf Ch = "," And Depth = 1 Then
                EndPos = I - 1
                Exit For
            End If
        End If
    Next I
    If EndPos >= StartPos Then FirstArgumentText = Trim$(Mid$(Formula, StartPos, EndPos - StartPos + 1))
End Function

Public Function ModeEstimate(Data As Variant) As Double
' Mode of a set of numbers: the most frequent value. When no value repeats (the continuous
' results of a simulation) the midpoint of the narrowest group that holds 5% of the values,
' the same value as the Mode row of the results sheet.
    Dim Values() As Double
    Dim I As Long
    Dim N As Long
    Dim Repeat As Long
    Dim BestRepeat As Long
    Dim ModeValue As Double
    Dim Group As Long
    Dim BestStart As Long
    Dim BestSpan As Double
    Dim Span As Double

    ReDim Values(1 To UBound(Data) - LBound(Data) + 1)
    For I = LBound(Data) To UBound(Data)
        Select Case VarType(Data(I))
            Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal
                N = N + 1
                Values(N) = CDbl(Data(I))
        End Select
    Next I
    If N = 0 Then Exit Function
    ReDim Preserve Values(1 To N)
    If N = 1 Then
        ModeEstimate = Values(1)
        Exit Function
    End If
    QuickSort Values

    ' The most frequent value, when some value repeats
    Repeat = 1
    BestRepeat = 1
    For I = 2 To N
        If Values(I) = Values(I - 1) Then
            Repeat = Repeat + 1
            If Repeat > BestRepeat Then
                BestRepeat = Repeat
                ModeValue = Values(I)
            End If
        Else
            Repeat = 1
        End If
    Next I
    If BestRepeat > 1 Then
        ModeEstimate = ModeValue
        Exit Function
    End If

    ' No value repeats: the narrowest group of 5% of the values
    Group = CLng(N * 0.05)
    If Group < 2 Then Group = 2
    BestSpan = -1
    For I = 1 To N - Group + 1
        Span = Values(I + Group - 1) - Values(I)
        If BestSpan < 0 Or Span < BestSpan Then
            BestSpan = Span
            BestStart = I
        End If
    Next I
    ModeEstimate = (Values(BestStart) + Values(BestStart + Group - 1)) / 2
End Function

Public Function SortedTable(Table As Range, Col As Long, Optional Ascending As Boolean = True, _
    Optional Absolute As Boolean = False) As Variant
    Dim ColVals() As Double
    Dim NRows As Long
    Dim NCols As Long
    Dim V As Variant
    Dim I As Long
    Dim J As Long
    Dim Ranks As Variant
    Dim CellVal As Variant
    
    NRows = Table.Rows.Count
    NCols = Table.Columns.Count
    
    'Error Checking
    If (NRows < 2) Or (NCols < 2) Or (Col < 1) Or (Col > NCols) Then
        SortedTable = CVErr(xlErrValue)
        Exit Function
    End If
    
    ReDim ColVals(1 To NRows)
    For I = 1 To NRows
        If Absolute Then
            ColVals(I) = Abs(Table.Cells(I, Col).Value)
        Else
            ColVals(I) = Table.Cells(I, Col).Value
        End If
    Next I
    
    ReDim V(1 To NRows, 1 To NCols)
    Ranks = ArrayRank(ColVals)
    For J = 1 To NCols
        For I = 1 To NRows
            CellVal = Table.Cells(I, J).Value
            '  Keep empty cells empty
            If Ascending Then
                V(Ranks(I), J) = IIf(IsEmpty(CellVal), "", CellVal)
            Else
                V(NRows + 1 - Ranks(I)) = IIf(IsEmpty(CellVal), "", CellVal)
            End If
        Next I
    Next J
    SortedTable = V
End Function

