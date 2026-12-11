Attribute VB_Name = "RiskProperties"
Option Explicit

' Property functions of @RISK, written as extra arguments of a distribution function:
'   =RiskNormal(100, 30, RiskTruncate(0, ), RiskName("Precio"))
' Each one returns a short text token that the distribution reads (see ClsDraw), so it can go in
' any of the optional arguments, in any order and together with RiskCorrmat. Written alone in a
' cell they only show their token.
'
' RiskTruncate is applied to the cumulative probability, as @RISK does: the uniform sample of the
' cell (Latin Hypercube and RiskCorrmat included) is mapped into the probabilities that fall
' between the limits, so the samples keep their stratification and their correlation.

Public Const PROP_PREFIX As String = "XLRiskProp|"
Public Const PROP_TRUNCATE As String = "Truncate"
Public Const PROP_SHIFT As String = "Shift"
Public Const PROP_NAME As String = "Name"
Public Const PROP_STATIC As String = "Static"

' Limits of the cumulative probability of truncated distributions and their means, by the
' parameters of the distribution and the limits (see ClsDraw). Emptied at the start of a run.
Private mDrawCache As Collection
Private Const DRAW_CACHE_MAX As Long = 5000

Public Function RiskTruncate(Optional Minimum As Variant, Optional Maximum As Variant) As Variant
Attribute RiskTruncate.VB_Description = "Limits the values of a distribution: =RiskNormal(100, 30, RiskTruncate(0, )). Leave a limit empty for none"
Attribute RiskTruncate.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim HasMin As Boolean
    Dim HasMax As Boolean
    Dim Lo As Double
    Dim Hi As Double

    If Not LimitValue(Minimum, HasMin, Lo) Or Not LimitValue(Maximum, HasMax, Hi) Then
        RiskTruncate = CVErr(xlErrValue)
        Exit Function
    End If
    If HasMin And HasMax Then
        If Hi < Lo Then
            RiskTruncate = CVErr(xlErrValue)
            Exit Function
        End If
    End If
    RiskTruncate = PROP_PREFIX & PROP_TRUNCATE & "|" & IIf(HasMin, PropNumber(Lo), "") & _
        "|" & IIf(HasMax, PropNumber(Hi), "")
End Function

Public Function RiskShift(Amount As Double) As Variant
Attribute RiskShift.VB_Description = "Adds an amount to every value of a distribution: =RiskLogNorm(10, 2, RiskShift(5))"
Attribute RiskShift.VB_ProcData.VB_Invoke_Func = " \n20"
    RiskShift = PROP_PREFIX & PROP_SHIFT & "|" & PropNumber(Amount)
End Function

Public Function RiskName(Name As String) As Variant
Attribute RiskName.VB_Description = "Name of the input in the tornado charts and tables: =RiskNormal(100, 10, RiskName(""Precio""))"
Attribute RiskName.VB_ProcData.VB_Invoke_Func = " \n20"
    RiskName = PROP_PREFIX & PROP_NAME & "|" & Name
End Function

Public Function RiskStatic(Value As Double) As Variant
Attribute RiskStatic.VB_Description = "Value that the distribution shows outside a simulation, instead of its expected value"
Attribute RiskStatic.VB_ProcData.VB_Invoke_Func = " \n20"
    RiskStatic = PROP_PREFIX & PROP_STATIC & "|" & PropNumber(Value)
End Function

Public Function PropertyFunctionList() As Variant
' The property functions, which Swap Functions leaves inside the calls it replaces
    PropertyFunctionList = Array("RiskTruncate", "RiskShift", "RiskName", "RiskStatic")
End Function

Private Function LimitValue(V As Variant, ByRef Has As Boolean, ByRef X As Double) As Boolean
' A limit of RiskTruncate: missing or empty means no limit
    Dim Item As Variant
    LimitValue = True
    Has = False
    If IsMissing(V) Then Exit Function
    If IsObject(V) Then
        Item = V.Cells(1, 1).Value
    Else
        Item = V
    End If
    If IsEmpty(Item) Then Exit Function
    If VarType(Item) = vbString Then
        If Len(Trim$(Item)) = 0 Then Exit Function
        LimitValue = False
        Exit Function
    End If
    If IsError(Item) Or Not IsNumeric(Item) Then
        LimitValue = False
        Exit Function
    End If
    Has = True
    X = CDbl(Item)
End Function

Public Function PropNumber(ByVal X As Double) As String
' A number written with a decimal point whatever the regional settings (read back with Val)
    PropNumber = Trim$(Str$(X))
End Function

Public Function NewDraw(Optional X1 As Variant, Optional X2 As Variant, Optional X3 As Variant, _
    Optional X4 As Variant, Optional X5 As Variant) As ClsDraw
' The draw of a distribution function with its optional arguments: RiskCorrmat and the
' property functions
    Dim Dr As ClsDraw
    Set Dr = New ClsDraw
    Dr.Add X1
    Dr.Add X2
    Dr.Add X3
    Dr.Add X4
    Dr.Add X5
    Set NewDraw = Dr
End Function

Public Function OptionalNumber(V As Variant, ByVal DefaultValue As Double, Dr As ClsDraw) As Double
' An optional numeric argument (the limits of RiskBeta, the mean of RiskStudentT...) that may
' hold a property function instead, as in =RiskStudent(5, RiskTruncate(-3, 3)): the property goes
' to the draw and the default value is used
    Dim Item As Variant
    OptionalNumber = DefaultValue
    If IsMissing(V) Then Exit Function
    If IsObject(V) Then
        Item = V.Cells(1, 1).Value
    Else
        Item = V
    End If
    If IsEmpty(Item) Then Exit Function
    If VarType(Item) = vbString Then
        Dr.Add Item
        Exit Function
    End If
    If IsError(Item) Or Not IsNumeric(Item) Then
        Dr.Invalidate
        Exit Function
    End If
    OptionalNumber = CDbl(Item)
End Function

Public Function DrawUniform() As Double
' The uniform sample of the calling cell in the current iteration (Latin Hypercube and
' correlations applied), or a fresh random number outside a simulation
    If gSimulation Is Nothing Then
        DrawUniform = RngUniform()
    Else
        DrawUniform = gSimulation.GetRndSample(Application.Caller)
    End If
End Function

Public Function ParamKey(ParamArray Parts() As Variant) As String
' Text that identifies the parameters of a distribution, for the cache of the truncation limits
    Dim I As Long
    Dim Item As Variant
    Dim S As String
    For I = LBound(Parts) To UBound(Parts)
        If IsObject(Parts(I)) Then
            If Parts(I).Cells.Count = 1 Then
                S = S & ";" & KeyText(Parts(I).Value2)
            Else
                For Each Item In Parts(I).Value2
                    S = S & ";" & KeyText(Item)
                Next Item
            End If
        ElseIf IsArray(Parts(I)) Then
            For Each Item In Parts(I)
                S = S & ";" & KeyText(Item)
            Next Item
        Else
            S = S & ";" & KeyText(Parts(I))
        End If
        S = S & "/"
    Next I
    ParamKey = S
End Function

Private Function KeyText(ByVal V As Variant) As String
' CStr without the error 13 of an error value
    If IsError(V) Then
        KeyText = "#"
    ElseIf IsNumeric(V) And VarType(V) <> vbString Then
        KeyText = PropNumber(CDbl(V))
    Else
        KeyText = CStr(V)
    End If
End Function

Public Sub ClearDrawCache()
    Set mDrawCache = Nothing
End Sub

Public Function DrawCacheGet(ByVal Key As String, ByRef V As Variant) As Boolean
    DrawCacheGet = False
    If mDrawCache Is Nothing Then Exit Function
    On Error GoTo NotFound
    V = mDrawCache.Item(Key)
    DrawCacheGet = True
    Exit Function
NotFound:
    DrawCacheGet = False
End Function

Public Sub DrawCachePut(ByVal Key As String, V As Variant)
    If mDrawCache Is Nothing Then Set mDrawCache = New Collection
    If mDrawCache.Count >= DRAW_CACHE_MAX Then Set mDrawCache = New Collection
    On Error Resume Next
    mDrawCache.Remove Key
    mDrawCache.Add V, Key
End Sub

'----------------------------------------------------------------------------
' Parameters of RiskLogNorm
'----------------------------------------------------------------------------

Public Function LognormUsesAtRisk() As Boolean
' True when RiskLogNorm takes the mean and standard deviation of the variable, as @RISK's
' RiskLognorm; False when it takes those of Ln(X), as the original XLRisk and RiskLognorm2
    Dim WB As Workbook
    If Not gSimulation Is Nothing Then
        LognormUsesAtRisk = gSimulation.LognormAtRisk
        Exit Function
    End If
    On Error Resume Next
    If TypeName(Application.Caller) = "Range" Then Set WB = Application.Caller.Worksheet.Parent
    If WB Is Nothing Then Set WB = ActiveWorkbook
    On Error GoTo 0
    LognormUsesAtRisk = LognormSettingAtRisk(WB)
End Function

Public Function LognormSettingAtRisk(WB As Workbook) As Boolean
' The setting "Lognormal parameters" of the XLRisk sheet of WB:
'   - a workbook without an XLRisk sheet has never been set up: the convention of @RISK;
'   - an XLRisk sheet made before version 1.4 has no such setting: the parameters of Ln(X), as
'     the workbook was built, so that its results do not change;
'   - otherwise the setting: "LN" for the parameters of Ln(X), anything else for @RISK.
    Dim WS As Worksheet
    Dim V As Variant
    LognormSettingAtRisk = True
    If WB Is Nothing Then Exit Function
    On Error Resume Next
    Set WS = WB.Worksheets("XLRisk")
    If WS Is Nothing Then Exit Function
    V = Empty
    V = WS.Range("LognormParams").Value
    On Error GoTo 0
    If IsEmpty(V) Then
        LognormSettingAtRisk = False
    ElseIf IsError(V) Then
        ' @RISK typed in a cell without text format can turn into a formula and an error
        LognormSettingAtRisk = True
    Else
        LognormSettingAtRisk = (StrComp(Trim$(CStr(V)), "LN", vbTextCompare) <> 0)
    End If
End Function

Public Function LognormLnParams(ByVal Mean As Double, ByVal StDev As Double, _
    ByRef Mu As Double, ByRef Sigma As Double) As Boolean
' Mean and standard deviation of Ln(X) for a lognormal variable X with the given mean and
' standard deviation. Returns False when they do not exist (mean or deviation not positive).
    Dim Ratio As Double
    LognormLnParams = False
    If Mean <= 0 Or StDev <= 0 Then Exit Function
    Ratio = (StDev / Mean) ^ 2
    Sigma = Sqr(Log(1# + Ratio))
    Mu = Log(Mean) - 0.5 * Log(1# + Ratio)
    LognormLnParams = True
End Function

'----------------------------------------------------------------------------
' RiskName in the labels of the inputs
'----------------------------------------------------------------------------

Public Function RiskNameOf(Cell As Range) As String
' The name given with RiskName in the formula of the cell, or empty
    Dim Formula As String
    Dim P As Long
    Dim Arg As String
    Dim V As Variant

    On Error GoTo NoName
    If Not Cell.HasFormula Then Exit Function
    Formula = Cell.Formula
    P = FindCall(Formula, "RiskName", 1)
    If P = 0 Then Exit Function
    Arg = FirstArgumentText(Formula, P + Len("RiskName"))
    If Len(Arg) = 0 Then Exit Function
    If Len(Arg) >= 2 And Left$(Arg, 1) = """" And Right$(Arg, 1) = """" Then
        RiskNameOf = Replace(Mid$(Arg, 2, Len(Arg) - 2), """""", """")
    Else
        V = Cell.Worksheet.Evaluate(Arg)
        If Not IsError(V) Then RiskNameOf = CStr(V)
    End If
    RiskNameOf = Trim$(RiskNameOf)
    Exit Function
NoName:
    RiskNameOf = vbNullString
End Function
