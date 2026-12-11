Attribute VB_Name = "SelfTests"
Option Explicit

' Self tests for XLRisk
'
' How to run them: in Excel press Alt+F8, type XLRisk.xlam!XLRiskSelfTests
' in the "Macro name" box and press Run. A new workbook lists every check
' with PASS or FAIL. Nothing is saved.
'
' Reference values
' - The MRG32k3a values for six seeds equal to 12345 are the published values
'   of L'Ecuyer's reference implementation (first output 0.1270111220...).
' - tests/reference/mrg32k3a_reference.py regenerates every reference value
'   used here and runs the same statistical checks outside Excel.
' - The simulation checks compare simulated statistics with exact values of
'   the model, with a tolerance of about 3 standard errors.

Private Const SIM_ITERATIONS As Long = 5000
Private Const SIM_SEED As Double = 20261125#

Private mReport As Worksheet
Private mRow As Long
Private mChecks As Long
Private mFailures As Long
' True while a script runs the tests (XLRiskSelfTestsUnattended): no message boxes
Private mUnattended As Boolean

Public Function XLRiskSelfTestsUnattended(Optional ByVal OnlyGroup As String) As String
'   The same checks as XLRiskSelfTests, without message boxes, for build\selftest.ps1.
'   Returns "PASSED <checks>", "FAILED <failures> of <checks>" or "ERROR <description>".
'   The report stays in the workbook "XLRisk Self Tests", which the script reads and closes.
'   OnlyGroup runs the checks of one group only: "Generator", "Latin Hypercube", "Simulation",
'   "Version 1.2", "Version 1.3", "Version 1.4" or "Results Summary".
    mUnattended = True
    On Error GoTo Failed
    RunAllTests OnlyGroup
    mUnattended = False
    If mFailures = 0 Then
        XLRiskSelfTestsUnattended = "PASSED " & mChecks
    Else
        XLRiskSelfTestsUnattended = "FAILED " & mFailures & " of " & mChecks
    End If
    Exit Function
Failed:
    mUnattended = False
    gSilent = False
    XLRiskSelfTestsUnattended = "ERROR " & Err.Description
End Function

Public Sub XLRiskSelfTests()
    RunAllTests
    If mFailures = 0 Then
        MsgBox "All " & mChecks & " XLRisk self tests passed.", vbInformation, "XLRisk " & XLRISK_VERSION
    Else
        MsgBox mFailures & " of " & mChecks & " XLRisk self tests failed. See the report.", _
               vbExclamation, "XLRisk " & XLRISK_VERSION
    End If
End Sub

Private Sub RunAllTests(Optional ByVal OnlyGroup As String)
    Dim StartTime As Double
    Dim OldLegacy As Boolean
    Dim OldSilent As Boolean

    StartTime = Timer
    OldLegacy = UseLegacyRnd
    OldSilent = gSilent
    UseLegacyRnd = False
    ' The engine keeps its messages in gLastMessage instead of showing them
    gSilent = True
    mChecks = 0
    mFailures = 0
    gLastMessage = vbNullString

    CreateReport
    If Wanted(OnlyGroup, "Generator") Then
        TestRngReferenceValues
        TestRngSeeding
        TestRngUniformity
    End If
    If Wanted(OnlyGroup, "Latin Hypercube") Then TestShuffle
    If Wanted(OnlyGroup, "Simulation") Then TestSimulation
    If Wanted(OnlyGroup, "Version 1.2") Then TestVersion12
    If Wanted(OnlyGroup, "Version 1.3") Then TestVersion13
    If Wanted(OnlyGroup, "Version 1.4") Then TestVersion14
    If Wanted(OnlyGroup, "Results Summary") Then TestResultsSummary

    If Len(gLastMessage) > 0 Then WriteInfo "Engine", "Last message of the engine", gLastMessage
    UseLegacyRnd = OldLegacy
    gSilent = OldSilent
    RngRandomize
    FinishReport Timer - StartTime
End Sub

Private Function Wanted(ByVal OnlyGroup As String, ByVal Group As String) As Boolean
' True for every group when none is given, and for the group asked otherwise
    Wanted = (Len(OnlyGroup) = 0) Or (StrComp(Trim$(OnlyGroup), Group, vbTextCompare) = 0)
End Function

'---------------------------------------------------------------------------
' Random number generator
'---------------------------------------------------------------------------

Private Sub TestRngReferenceValues()
    Const G As String = "Generator"
    RngSetState 12345#, 12345#, 12345#, 12345#, 12345#, 12345#
    CheckNear G, "MRG32k3a published value #1", 0.127011122046577, RngUniform(), 1E-12
    CheckNear G, "MRG32k3a published value #2", 0.318527565396795, RngUniform(), 1E-12
    CheckNear G, "MRG32k3a published value #3", 0.30918601558327, RngUniform(), 1E-12
End Sub

Private Sub TestRngSeeding()
    Const G As String = "Generator"
    Dim First(1 To 1000) As Double
    Dim I As Long
    Dim Same As Boolean

    RngSeed 12345#
    CheckNear G, "RngSeed 12345, value #1", 0.19447201221487, RngUniform(), 1E-12
    CheckNear G, "RngSeed 12345, value #2", 1.20970596364207E-02, RngUniform(), 1E-12
    CheckNear G, "RngSeed 12345, value #3", 0.188748790477344, RngUniform(), 1E-12

    RngSeed 777#
    For I = 1 To 1000
        First(I) = RngUniform()
    Next I
    RngSeed 777#
    Same = True
    For I = 1 To 1000
        If RngUniform() <> First(I) Then Same = False
    Next I
    CheckTrue G, "The same seed gives the same 1,000 numbers", Same, IIf(Same, "identical", "different")
End Sub

Private Sub TestRngUniformity()
    Const G As String = "Generator"
    Const N As Long = 200000
    Const BINS As Long = 100
    Dim Counts(1 To 100) As Long
    Dim I As Long
    Dim Bin As Long
    Dim U As Double
    Dim Prev As Double
    Dim SumU As Double
    Dim SumU2 As Double
    Dim SumLag As Double
    Dim MeanU As Double
    Dim VarU As Double
    Dim Lag1 As Double
    Dim ChiSq As Double
    Dim Expected As Double

    RngSeed 2026#
    Prev = 0#
    For I = 1 To N
        U = RngUniform()
        SumU = SumU + U
        SumU2 = SumU2 + U * U
        If I > 1 Then SumLag = SumLag + U * Prev
        Bin = Int(U * BINS) + 1
        Counts(Bin) = Counts(Bin) + 1
        Prev = U
    Next I

    MeanU = SumU / N
    VarU = SumU2 / N - MeanU * MeanU
    Lag1 = (SumLag / (N - 1) - 0.25) * 12#
    Expected = N / BINS
    For I = 1 To BINS
        ChiSq = ChiSq + (Counts(I) - Expected) ^ 2 / Expected
    Next I

    CheckNear G, "Mean of 200,000 uniforms", 0.5, MeanU, 4# * Sqr(1# / 12# / N)
    CheckNear G, "Variance of 200,000 uniforms", 1# / 12#, VarU, 0.0007
    CheckNear G, "Lag-1 autocorrelation", 0#, Lag1, 4# / Sqr(N)
    CheckBelow G, "Chi-square of 100 bins (99.9% critical value)", 148.23, ChiSq
End Sub

'---------------------------------------------------------------------------
' Latin Hypercube shuffle
'---------------------------------------------------------------------------

Private Sub TestShuffle()
    Const G As String = "Latin Hypercube"
    Const REPS As Long = 20000
    Dim V(1 To 10) As Double
    Dim Counts(1 To 10) As Long
    Dim R As Long
    Dim I As Long
    Dim Total As Double
    Dim ChiSq As Double
    Dim Expected As Double
    Dim IntegrityOK As Boolean

    RngSeed 99#
    IntegrityOK = True
    For R = 1 To REPS
        For I = 1 To 10
            V(I) = I
        Next I
        Shuffle V
        Total = 0#
        For I = 1 To 10
            Total = Total + V(I)
            If V(I) = 1# Then Counts(I) = Counts(I) + 1
        Next I
        If Total <> 55# Then IntegrityOK = False
    Next R

    Expected = REPS / 10
    For I = 1 To 10
        ChiSq = ChiSq + (Counts(I) - Expected) ^ 2 / Expected
    Next I

    CheckTrue G, "Shuffle keeps every value", IntegrityOK, IIf(IntegrityOK, "sum = 55 in every run", "values lost")
    CheckBelow G, "Shuffle is uniform: chi-square of 10 positions (99.9%)", 27.88, ChiSq
End Sub

'---------------------------------------------------------------------------
' Full simulation of a small model with known exact results
'---------------------------------------------------------------------------

Private Sub TestSimulation()
    Const G As String = "Simulation"
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim XS As Worksheet
    Dim Sim As ClsSimulation
    Dim Res1 As Variant
    Dim Res2 As Variant
    Dim C As Long
    Dim Same As Boolean

    On Error GoTo Failed
    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set WS = WB.Worksheets(1)
    WS.Name = "Model"
    BuildModel WS

    WB.Activate
    Set XS = SetUpXLRisk
    XS.Range("Seed").Value = SIM_SEED
    XS.Range("Iterations").Value = SIM_ITERATIONS
    XS.Range("ScreenUpdate").Value = False
    XS.Range("LatinHypercube").Value = True
    AddTestOutput XS, WS.Range("F3"), "Profit"
    AddTestOutput XS, WS.Range("F4"), "Normal"
    AddTestOutput XS, WS.Range("F5"), "CorrA"
    AddTestOutput XS, WS.Range("F6"), "CorrB"
    AddTestOutput XS, WS.Range("F7"), "Loss"
    XS.Calculate

    ' First run
    Set Sim = RunSimulation(WB)
    If Sim.OutputCount <> 8 Then
        WriteRow G, "Simulation found the 8 test outputs", 8, Sim.OutputCount, 0, False
        WB.Close SaveChanges:=False
        Exit Sub
    End If
    Res1 = Sim.LastResults
    C = 1 + Sim.InputCount  ' last column before the outputs

    CheckNear G, "Iterations completed", SIM_ITERATIONS, UBound(Res1, 1), 0
    ' Price x quantity: price 45/50/56 (25%/50%/25%), quantity 8,000/10,000/12,000
    ' (30%/50%/20%), unit cost 32, fixed cost 150,000.
    ' Exact mean profit 28,850 and exact probability of loss 35%.
    CheckNear G, "Mean profit of the price x quantity model", 28850#, ColMean(Res1, C + 1), 2000#
    CheckNear G, "Probability of loss of the price x quantity model", 0.35, ColMean(Res1, C + 5), 0.02
    CheckNear G, "RiskNormal(100, 15): mean", 100#, ColMean(Res1, C + 2), 0.64
    CheckNear G, "RiskNormal(100, 15): standard deviation", 15#, ColStd(Res1, C + 2), 0.45
    CheckNear G, "Correlation induced by RiskCorrmat (target 0.7)", 0.7, ColCorrel(Res1, C + 3, C + 4), 0.03
    WriteInfo G, "Seconds for " & Format(SIM_ITERATIONS, "#,##0") & " iterations", Sim.LoopSeconds

    ' Functions with the same names as in @RISK
    Const F As String = "@RISK functions"
    CheckNear F, "RiskOutput(""Name"") in a formula adds the output", ColMean(Res1, C + 1), ColMean(Res1, C + 6), 0.000001
    CheckNear F, "RiskPoisson(4): mean", 4#, ColMean(Res1, C + 7), 0.09
    CheckNear F, "RiskLognorm2(0, 0.25): mean", 1.0317434074991, ColMean(Res1, C + 8), 0.012
    CheckNear F, "RiskMean(cell)", ColMean(Res1, C + 1), CellNumber(WS.Range("K1")), 0.001
    CheckNear F, "RiskStdDev(cell)", ColStd(Res1, C + 1), CellNumber(WS.Range("K2")), 0.001
    CheckNear F, "RiskMin(cell)", WorksheetFunction.Min(ColValues(Res1, C + 1)), CellNumber(WS.Range("K3")), 0.001
    CheckNear F, "RiskMax(cell)", WorksheetFunction.Max(ColValues(Res1, C + 1)), CellNumber(WS.Range("K4")), 0.001
    CheckNear F, "RiskPercentile(cell, 0.5)", _
              WorksheetFunction.Percentile_Inc(ColValues(Res1, C + 1), 0.5), CellNumber(WS.Range("K5")), 0.001
    CheckNear F, "RiskTarget(cell, 0) = probability of loss", ColMean(Res1, C + 5), CellNumber(WS.Range("K6")), 0.000001
    CheckTrue F, "Statistics of a cell without results return #N/A", IsError(WS.Range("K7").Value), _
              IIf(IsError(WS.Range("K7").Value), "#N/A", "a value")
    CheckTrue G, "Other open workbooks recalculate again after the run", _
              mReport.EnableCalculation, IIf(mReport.EnableCalculation, "restored", "still suspended")

    ' Second run with the same seed must reproduce every number
    Set Sim = RunSimulation(WB)
    Res2 = Sim.LastResults
    Same = SameResults(Res1, Res2)
    CheckTrue G, "A fixed Seed reproduces the whole simulation", Same, IIf(Same, "identical", "different")

    WB.Close SaveChanges:=False
    Exit Sub

Failed:
    WriteRow G, "Simulation ran without errors", "no error", Err.Description, "", False
    On Error Resume Next
    Set gSimulation = Nothing
    If Not WB Is Nothing Then WB.Close SaveChanges:=False
End Sub

Private Sub TestVersion12()
' Version 1.2: RiskDiscrete in any order, Bernoulli and Binomial without rounding, RiskTriGen,
' data tables off by default, histogram for older Excel, tornado of the change in output mean,
' Compare Runs and Swap Functions.
    Const G As String = "Version 1.2"
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim XS As Worksheet
    Dim RR As Worksheet
    Dim CS As Worksheet
    Dim Sim As ClsSimulation
    Dim Res As Variant
    Dim V As Variant
    Dim T As Range
    Dim C As Long
    Dim I As Long
    Dim N As Long
    Dim N45 As Long
    Dim N56 As Long
    Dim OnlyListed As Boolean
    Dim OldSample As Boolean
    Dim Original As String
    Dim Detail As String

    OldSample = ProduceRandomSample
    On Error GoTo Failed
    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set WS = WB.Worksheets(1)
    WS.Name = "Model12"
    With WS
        .Range("A1").Formula = "=RiskDiscrete({56,45,50},{0.25,0.25,0.5})"
        .Range("A2").Formula = "=RiskBernoulli(0.15)"
        .Range("A3").Formula = "=RiskBinomial(10,0.15)"
        .Range("A4").Formula = "=RiskTriGen(80,100,130,0.1,0.9)"
        .Range("A5").Formula = "=2*A1+A4"
        .Range("A6").Formula = "=A1"
        .Range("A7").Formula = "=A4"
        .Range("A8").Formula = "=A2"
    End With

    ' Expected values, with Show Samples off
    ProduceRandomSample = False
    WB.Activate
    Application.CalculateFull
    CheckNear G, "RiskDiscrete with values in any order: expected value", 50.25, CellNumber(WS.Range("A1")), 0.000000001
    CheckNear G, "RiskBernoulli(0.15) shows 0.15, not a rounded 0", 0.15, CellNumber(WS.Range("A2")), 0.000000001
    CheckNear G, "RiskBinomial(10, 0.15) shows 1.5, not a rounded 2", 1.5, CellNumber(WS.Range("A3")), 0.000000001
    CheckNear G, "RiskTriGen(80, 100, 130, 10%, 90%): expected value", 104.296539858006, CellNumber(WS.Range("A4")), 0.0001

    ' A new XLRisk sheet has data tables off
    Set XS = SetUpXLRisk
    CheckTrue G, "New XLRisk sheet: Calculate data tables is off", (XS.Range("CalcDataTables").Value = False), _
              CStr(XS.Range("CalcDataTables").Value)
    XS.Range("Seed").Value = SIM_SEED
    XS.Range("Iterations").Value = SIM_ITERATIONS
    XS.Range("ScreenUpdate").Value = False
    XS.Range("LatinHypercube").Value = True
    AddTestOutput XS, WS.Range("A5"), "Sum"
    AddTestOutput XS, WS.Range("A6"), "Disc"
    AddTestOutput XS, WS.Range("A7"), "TriGen"
    AddTestOutput XS, WS.Range("A8"), "Bern"
    XS.Calculate

    gForceHistogramFallback = True
    Set Sim = RunSimulation(WB)
    gForceHistogramFallback = False
    Res = Sim.LastResults
    C = 1 + Sim.InputCount

    ' RiskDiscrete with unordered values
    V = ColValues(Res, C + 2)
    N = UBound(V)
    OnlyListed = True
    For I = 1 To N
        If V(I) = 45 Then
            N45 = N45 + 1
        ElseIf V(I) = 56 Then
            N56 = N56 + 1
        ElseIf V(I) <> 50 Then
            OnlyListed = False
        End If
    Next I
    CheckTrue G, "RiskDiscrete in any order: only the listed values", OnlyListed, IIf(OnlyListed, "45, 50, 56", "other values")
    CheckNear G, "RiskDiscrete in any order: share of 45", 0.25, N45 / N, 0.02
    CheckNear G, "RiskDiscrete in any order: share of 56", 0.25, N56 / N, 0.02
    CheckNear G, "RiskBernoulli(0.15): mean in the simulation", 0.15, ColMean(Res, C + 4), 0.015
    CheckNear G, "RiskTriGen: 10th percentile is the bottom value 80", 80#, _
              WorksheetFunction.Percentile_Inc(ColValues(Res, C + 3), 0.1), 1.5
    CheckNear G, "RiskTriGen: 90th percentile is the top value 130", 130#, _
              WorksheetFunction.Percentile_Inc(ColValues(Res, C + 3), 0.9), 1.5

    Set RR = WB.Worksheets("Risk Results 1")

    ' Histogram for Excel 2013 and older (forced)
    Set T = Nothing
    On Error Resume Next
    Set T = RR.Range("OutDistTable1")
    On Error GoTo Failed
    CheckTrue G, "Histogram for older Excel: table of counts", Not T Is Nothing, IIf(T Is Nothing, "missing", "found")
    If Not T Is Nothing Then
        CheckNear G, "Histogram for older Excel: counts add up to the iterations", SIM_ITERATIONS, _
                  WorksheetFunction.Sum(T.Offset(1, 1).Resize(20, 1)), 0
    End If

    ' Tornado of the change in output mean, output Sum = 2 x Discrete + TriGen
    Set T = Nothing
    On Error Resume Next
    Set T = RR.Range("MeanTornadoTable1")
    On Error GoTo Failed
    CheckTrue G, "Output mean tornado: table for the first output", Not T Is Nothing, IIf(T Is Nothing, "missing", "found")
    If Not T Is Nothing Then
        Detail = CStr(T.Offset(1, 0).Value) & " / " & CStr(T.Offset(2, 0).Value) & " / " & CStr(T.Offset(3, 0).Value)
        CheckTrue G, "Output mean tornado: only the 2 inputs that change the output, largest swing first", _
                  (InStr(1, T.Offset(1, 0).Value, "$A$4") > 0) And (InStr(1, T.Offset(2, 0).Value, "$A$1") > 0) _
                  And Len(CStr(T.Offset(3, 0).Value)) = 0, Detail
        CheckNear G, "Output mean tornado: swing of RiskTriGen (exact 63.4)", 63.42, CellNumber(T.Offset(1, 5)), 5
        CheckNear G, "Output mean tornado: swing of 2 x RiskDiscrete (exact 22)", 22#, CellNumber(T.Offset(2, 5)), 4
        CheckNear G, "Output mean tornado: share of variance of RiskTriGen (exact 84.9%)", 0.849, CellNumber(T.Offset(1, 6)), 0.03
        CheckNear G, "Output mean tornado: shares add up to 100%", 1#, _
                  CellNumber(T.Offset(1, 6)) + CellNumber(T.Offset(2, 6)), 0.000001
    End If

    ' Compare Runs: a second run with the same seed must give the same column
    Set Sim = RunSimulation(WB)
    Set CS = CompareRunsFor(WB, AddressWithSheet(WS.Range("A5")))
    CheckTrue G, "Compare Runs: sheet with the two runs", Not CS Is Nothing, IIf(CS Is Nothing, "missing", "found")
    If Not CS Is Nothing Then
        CheckTrue G, "Compare Runs: one column per run", _
                  (CS.Range("B3").Value = "Risk Results 1") And (CS.Range("C3").Value = "Risk Results 2"), _
                  CStr(CS.Range("B3").Value) & " / " & CStr(CS.Range("C3").Value)
        CheckNear G, "Compare Runs: mean of the first run", ColMean(Res, C + 1), CellNumber(CS.Range("B4")), 0.000001
        CheckNear G, "Compare Runs: same seed gives the same mean", CellNumber(CS.Range("B4")), CellNumber(CS.Range("C4")), 0.000001
        CheckNear G, "Compare Runs: chart with one curve per run", 2, CS.ChartObjects(1).Chart.SeriesCollection.Count, 0
    End If

    ' Swap Functions
    Original = WS.Range("A4").Formula
    ProduceRandomSample = False
    N = SwapOut(WB)
    CheckNear G, "Swap Functions: the 4 Risk functions are replaced", 4, N, 0
    CheckTrue G, "Swap Functions: the cell holds the expected value", _
              (InStr(1, WS.Range("A1").Formula, "Risk", vbTextCompare) = 0) And _
              (Abs(CellNumber(WS.Range("A1")) - 50.25) < 0.000000001), WS.Range("A1").Formula
    N = SwapIn(WB)
    CheckTrue G, "Swap Functions: the second press restores the formulas", _
              (WS.Range("A4").Formula = Original) And Not HasSwapSheet(WB), WS.Range("A4").Formula

    ProduceRandomSample = OldSample
    WB.Close SaveChanges:=False
    Exit Sub

Failed:
    WriteRow G, "Version 1.2 checks ran without errors", "no error", Err.Description, "", False
    On Error Resume Next
    gForceHistogramFallback = False
    ProduceRandomSample = OldSample
    Set gSimulation = Nothing
    If Not WB Is Nothing Then WB.Close SaveChanges:=False
End Sub

Private Sub TestVersion13()
' Version 1.3: t, logistic, Gumbel, chi-square, integer uniform, geometric, negative binomial
' and histogram distributions; Poisson with large means; PERT and triangular with the mode at an
' end; statistics in cells; Mode of the results sheet; scenarios with RiskSimtable; Swap Functions
' with RiskOutput, RiskSimtable and the statistics; overwrite of the results sheet; About box.
' The reference values are printed by tests/reference/distributions_reference.py
    Const G As String = "Version 1.3"
    Const SCEN_ITERATIONS As Long = 500
    Dim LB As Workbook
    Dim Coll As Collection
    Dim Labels As Variant
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim XS As Worksheet
    Dim RR As Worksheet
    Dim R2 As Worksheet
    Dim CS As Worksheet
    Dim Sim As ClsSimulation
    Dim Res As Variant
    Dim V As Variant
    Dim A As Variant
    Dim B As Variant
    Dim T As Range
    Dim C As Long
    Dim I As Long
    Dim N As Long
    Dim K As Long
    Dim OK As Boolean
    Dim Message As String
    Dim F As String
    Dim OldSample As Boolean
    Dim Original As String

    OldSample = ProduceRandomSample
    On Error GoTo Failed

    ' Quantiles against the reference values
    CheckNear G, "PoissonQuantile(5, 0.4404)", 4, PoissonQuantile(5, 0.4404), 0
    CheckNear G, "PoissonQuantile(5, 0.4406)", 5, PoissonQuantile(5, 0.4406), 0
    CheckNear G, "PoissonQuantile(5, 0.99999)", 17, PoissonQuantile(5, 0.99999), 0
    CheckNear G, "PoissonQuantile(31, 0.5): first mean found by bisection", 31, PoissonQuantile(31, 0.5), 0
    CheckNear G, "PoissonQuantile(200, 0.49)", 199, PoissonQuantile(200, 0.49), 0
    CheckNear G, "PoissonQuantile(200, 0.5)", 200, PoissonQuantile(200, 0.5), 0
    CheckNear G, "PoissonQuantile(200, 0.001)", 158, PoissonQuantile(200, 0.001), 0
    CheckNear G, "PoissonQuantile(200, 0.999)", 245, PoissonQuantile(200, 0.999), 0
    CheckNear G, "PoissonQuantile(5000, 0.5)", 5000, PoissonQuantile(5000, 0.5), 0
    CheckNear G, "NegBinomialQuantile(5, 0.4, 0.05)", 2, NegBinomialQuantile(5, 0.4, 0.05), 0
    CheckNear G, "NegBinomialQuantile(5, 0.4, 0.5)", 7, NegBinomialQuantile(5, 0.4, 0.5), 0
    CheckNear G, "NegBinomialQuantile(5, 0.4, 0.9)", 13, NegBinomialQuantile(5, 0.4, 0.9), 0
    CheckNear G, "NegBinomialQuantile(5, 0.4, 0.999)", 27, NegBinomialQuantile(5, 0.4, 0.999), 0

    ' Formula helpers
    F = "=""RiskNormal("" & RiskNormal(0,1)"
    CheckNear G, "FindCall: the name inside text in quotes is not a call", 18, FindCall(F, "RiskNormal", 1), 0
    CheckNear G, "MatchingParen", 32, MatchingParen(F, 28), 0
    CheckTrue G, "FirstArgumentText", (FirstArgumentText(F, 28) = "0"), FirstArgumentText(F, 28)
    CheckTrue G, "FirstArgumentText: a comma inside braces does not end the argument", _
        (FirstArgumentText("=RiskNormal(RiskSimtable({10,20,30}),5)", 25) = "{10,20,30}"), _
        FirstArgumentText("=RiskNormal(RiskSimtable({10,20,30}),5)", 25)
    V = Array(3, 1, 3, 2)
    CheckNear G, "ModeEstimate: the most frequent value", 3, ModeEstimate(V), 0
    V = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10)
    CheckNear G, "ModeEstimate: without repeats, the center of the densest group", 1.5, ModeEstimate(V), 0.000000001
    CheckTrue G, "NumberText writes a decimal point and parentheses for negatives", _
        (NumberText(0.5) = "0.5") And (NumberText(-2.25) = "(-2.25)") And (NumberText(1000#) = "1000"), _
        NumberText(0.5) & " " & NumberText(-2.25)

    ' The new distributions: expected value, then a simulation
    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set WS = WB.Worksheets(1)
    WS.Name = "Model13"
    BuildModel13 WS
    ProduceRandomSample = False
    WB.Activate
    Application.CalculateFull
    CheckNear G, "RiskStudentT(5, 10, 2): expected value", 10, EvalNumber(WS, "RiskStudentT(5,10,2)"), 0.000000001
    CheckTrue G, "RiskStudentT(1): the mean does not exist, #N/A", EvalIsError(WS, "RiskStudentT(1)"), ""
    CheckNear G, "RiskLogistic(100, 10): expected value", 100, EvalNumber(WS, "RiskLogistic(100,10)"), 0.000000001
    CheckNear G, "RiskExtValue(100, 10): expected value, location 100 + Euler's gamma x 10 (as @RISK)", 105.772156649015, _
        EvalNumber(WS, "RiskExtValue(100,10)"), 0.000000001
    CheckNear G, "RiskStudent, the name of @RISK: expected value", 10, EvalNumber(WS, "RiskStudent(5,10,2)"), 0.000000001
    CheckNear G, "RiskGeomet, the name of @RISK: expected value", 3, EvalNumber(WS, "RiskGeomet(0.25)"), 0.000000001
    CheckNear G, "RiskNegbin, the name of @RISK: expected value", 7.5, EvalNumber(WS, "RiskNegbin(5,0.4)"), 0.000000001
    CheckTrue G, "RiskStudentT and RiskChiSq with less than 1 degree of freedom are #VALUE!", _
        EvalIsError(WS, "RiskStudentT(0.5)") And EvalIsError(WS, "RiskChiSq(0.5)"), ""
    CheckNear G, "RiskChiSq(8): expected value", 8, EvalNumber(WS, "RiskChiSq(8)"), 0.000000001
    CheckNear G, "RiskIntUniform(1, 6): expected value", 3.5, EvalNumber(WS, "RiskIntUniform(1,6)"), 0.000000001
    CheckNear G, "RiskGeometric(0.25): expected value", 3, EvalNumber(WS, "RiskGeometric(0.25)"), 0.000000001
    CheckNear G, "RiskNegBinomial(5, 0.4): expected value", 7.5, EvalNumber(WS, "RiskNegBinomial(5,0.4)"), 0.000000001
    CheckNear G, "RiskHistogrm(0, 100, {1,2,3,2,1}): expected value", 50, _
        EvalNumber(WS, "RiskHistogrm(0,100,{1,2,3,2,1})"), 0.000000001
    CheckNear G, "RiskPert(5, 5, 10): expected value", 35 / 6, EvalNumber(WS, "RiskPert(5,5,10)"), 0.000000001
    CheckNear G, "RiskPert(5, 10, 10): expected value", 55 / 6, EvalNumber(WS, "RiskPert(5,10,10)"), 0.000000001
    CheckNear G, "RiskTriang(5, 5, 10): expected value", 20 / 3, EvalNumber(WS, "RiskTriang(5,5,10)"), 0.000000001
    CheckTrue G, "RiskPert(5, 10, 5): an impossible range is still #VALUE!", EvalIsError(WS, "RiskPert(5,10,5)"), ""
    CheckTrue G, "Invalid parameters return an error value, not a VBA error (it crashed Excel from Evaluate)", _
        EvalIsError(WS, "RiskExpon(0)") And EvalIsError(WS, "RiskTriang(5,10,5)") And _
        EvalIsError(WS, "RiskCumul(200,100,{10,20,30},{0.1,0.3,0.6})"), "RiskExpon(0), RiskTriang(5,10,5), RiskCumul"
    CheckTrue G, "RiskNormal with a negative or zero deviation is #VALUE!", EvalIsError(WS, "RiskNormal(0,0)"), ""
    CheckTrue G, "RiskCumul with 3 values and 2 probabilities: #VALUE! (it used to fail inside VBA)", _
        EvalIsError(WS, "RiskCumul(0,100,{10,20,30},{0.1,0.3})"), ""
    CheckNear G, "RiskPert(5, 5, 5): a fixed value", 5, EvalNumber(WS, "RiskPert(5,5,5)"), 0

    Set XS = SetUpXLRisk
    XS.Range("Seed").Value = SIM_SEED
    XS.Range("Iterations").Value = SIM_ITERATIONS
    XS.Range("ScreenUpdate").Value = False
    XS.Range("LatinHypercube").Value = True
    For I = 1 To 12
        AddTestOutput XS, WS.Cells(I, 1), "Out" & CStr(I)
    Next I
    XS.Calculate
    gLastMessage = vbNullString
    Set Sim = RunSimulation(WB)
    If Sim.OutputCount <> 12 Then
        WriteRow G, "Simulation found the 12 outputs", 12, Sim.OutputCount, 0, False
        GoTo Done
    End If
    Res = Sim.LastResults
    C = 1 + Sim.InputCount   'last column before the outputs
    CheckTrue G, "The engine gave no message while simulating", (Len(gLastMessage) = 0), gLastMessage

    CheckNear G, "RiskStudentT(5): mean", 0, ColMean(Res, C + 1), 0.06
    CheckNear G, "RiskStudentT(5): variance (exact 1.667)", 5 / 3, ColVar(Res, C + 1), 0.25
    CheckNear G, "RiskLogistic(100, 10): mean", 100, ColMean(Res, C + 2), 0.6
    CheckNear G, "RiskLogistic(100, 10): standard deviation (exact 18.138)", 18.137994, ColStd(Res, C + 2), 0.5
    CheckNear G, "RiskExtValue(100, 10): mean (exact 105.772)", 105.772156649015, ColMean(Res, C + 3), 0.5
    CheckNear G, "RiskExtValue(100, 10): standard deviation (exact 12.825)", 12.825498, ColStd(Res, C + 3), 0.4
    CheckNear G, "RiskChiSq(8): mean", 8, ColMean(Res, C + 4), 0.15
    CheckNear G, "RiskChiSq(8): variance (exact 16)", 16, ColVar(Res, C + 4), 5
    CheckNear G, "RiskIntUniform(1, 6): mean", 3.5, ColMean(Res, C + 5), 0.08
    V = ColValues(Res, C + 5)
    OK = True
    For I = 1 To UBound(V)
        If V(I) <> Int(V(I)) Or V(I) < 1 Or V(I) > 6 Then OK = False
    Next I
    CheckTrue G, "RiskIntUniform(1, 6): only whole numbers from 1 to 6", OK, IIf(OK, "integers from 1 to 6", "other values")
    CheckNear G, "RiskGeometric(0.25): mean (exact 3)", 3, ColMean(Res, C + 6), 0.15
    CheckNear G, "RiskNegBinomial(5, 0.4): mean (exact 7.5)", 7.5, ColMean(Res, C + 7), 0.18
    CheckNear G, "RiskNegBinomial(5, 0.4): variance (exact 18.75)", 18.75, ColVar(Res, C + 7), 1.4
    CheckNear G, "RiskHistogrm(0, 100, {1,2,3,2,1}): mean (exact 50)", 50, ColMean(Res, C + 8), 0.8
    CheckNear G, "RiskHistogrm: half of the values are below 50", 0.5, ColShareBelow(Res, C + 8, 50), 0.03
    CheckNear G, "RiskPoisson(200): mean (large mean)", 200, ColMean(Res, C + 9), 2.5
    CheckNear G, "RiskPoisson(200): variance (exact 200)", 200, ColVar(Res, C + 9), 90
    CheckNear G, "RiskPert(5, 5, 10): mean (exact 5.833)", 35 / 6, ColMean(Res, C + 10), 0.03
    CheckNear G, "RiskPert(5, 10, 10): mean (exact 9.167)", 55 / 6, ColMean(Res, C + 11), 0.03
    CheckNear G, "RiskTriang(5, 5, 10): mean (exact 6.667)", 20 / 3, ColMean(Res, C + 12), 0.04

    ' The Mode row of the results sheet
    Set RR = WB.Worksheets("Risk Results 1")
    Set T = RR.Range("SimStats").Offset(2, 1)
    CheckTrue G, "Results sheet: the Mode row is a number (MODE.SNGL gave #N/A)", _
        Not IsError(T.Value) And IsNumeric(T.Value), T.Text
    CheckTrue G, "Results sheet: the Mode lies between the minimum and the maximum of the output", _
        (CellNumber(T) >= WorksheetFunction.Min(ColValues(Res, C + 1))) And _
        (CellNumber(T) <= WorksheetFunction.Max(ColValues(Res, C + 1))), Format(CellNumber(T), "0.0000")

    ' The statistics in cells read the results sheet
    CheckNear G, "RiskMedian(cell) is the median of the results", _
        WorksheetFunction.Median(ColValues(Res, C + 1)), CellNumber(WS.Range("F1")), 0.000001
    CheckNear G, "RiskMode(cell) is the estimated mode of the results", _
        ModeEstimate(ColValues(Res, C + 2)), CellNumber(WS.Range("F2")), 0.000001
    CheckNear G, "RiskVariance(cell)", WorksheetFunction.Var_S(ColValues(Res, C + 1)), CellNumber(WS.Range("F3")), 0.00001
    CheckNear G, "RiskSkewness(cell)", WorksheetFunction.Skew(ColValues(Res, C + 2)), CellNumber(WS.Range("F4")), 0.00001
    CheckNear G, "RiskKurtosis(cell)", WorksheetFunction.Kurt(ColValues(Res, C + 3)), CellNumber(WS.Range("F5")), 0.00001
    CheckNear G, "RiskStdErrOfMean(cell)", ColStd(Res, C + 1) / Sqr(SIM_ITERATIONS), CellNumber(WS.Range("F6")), 0.00001
    CheckNear G, "RiskTrials(cell)", SIM_ITERATIONS, CellNumber(WS.Range("F7")), 0
    CheckNear G, "RiskSample(cell, 1) is the first iteration", Res(1, C + 1), CellNumber(WS.Range("F8")), 0.000001
    CheckTrue G, "RiskSample(cell, 0) is #VALUE!", IsError(WS.Range("F9").Value), WS.Range("F9").Text
    CheckTrue G, "RiskSample(cell, beyond the last iteration) is #N/A", IsError(WS.Range("F10").Value), WS.Range("F10").Text
    CheckTrue G, "RiskMode of a whole number output is one of its values", _
        CellNumber(WS.Range("F11")) >= 1 And CellNumber(WS.Range("F11")) <= 6 And _
        CellNumber(WS.Range("F11")) = Int(CellNumber(WS.Range("F11"))), WS.Range("F11").Text
    WB.Close SaveChanges:=False

    ' Scenarios with RiskSimtable
    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set WS = WB.Worksheets(1)
    WS.Name = "Scen"
    With WS
        .Range("D1").Value = 10
        .Range("D2").Value = 20
        .Range("D3").Value = 30
        .Range("B1").Formula = "=RiskNormal(RiskSimtable({10,20,30}),5)"
        .Range("B2").Formula = "=RiskSimtable(D1:D3)"           'the same values, as a range
        .Range("B3").Formula = "=RiskOutput(""Mean"")+B1"
        .Range("B4").Formula = "=RiskMean(B3)"
        .Range("B5").Formula = "=RiskMode(B4)"                  'B4 has no results
    End With
    WB.Activate
    Set XS = SetUpXLRisk
    CheckTrue G, "New XLRisk sheet: Scenario to run is All", (XS.Range("SimTableIndex").Value = SCENARIOS_ALL), _
        CStr(XS.Range("SimTableIndex").Value)
    CheckTrue G, "New XLRisk sheet: Overwrite results is off", (XS.Range("OverwriteResults").Value = False), _
        CStr(XS.Range("OverwriteResults").Value)
    XS.Range("Seed").Value = SIM_SEED
    XS.Range("Iterations").Value = SCEN_ITERATIONS
    XS.Range("ScreenUpdate").Value = False
    XS.Range("LatinHypercube").Value = True
    XS.Calculate
    CheckNear G, "RiskSimtable shows the first scenario when all of them run", 10, CellNumber(WS.Range("B2")), 0
    CheckNear G, "RiskSimtable with a fixed position", 30, EvalNumber(WS, "RiskSimtable({10,20,30},3)"), 0
    gLastMessage = vbNullString
    Set Sim = RunSimulation(WB)
    CheckTrue G, "All the scenarios: the engine gave no message", (Len(gLastMessage) = 0), gLastMessage
    CheckNear G, "All the scenarios: one simulation per value of RiskSimtable", 3, ResultSheets(WB).Count, 0
    CheckNear G, "Scenario 1: mean of RiskNormal(RiskSimtable({10,20,30}), 5)", 10, ResultsMean(WB, 1), 0.8
    CheckNear G, "Scenario 2: mean", 20, ResultsMean(WB, 2), 0.8
    CheckNear G, "Scenario 3: mean", 30, ResultsMean(WB, 3), 0.8
    CheckTrue G, "Each results sheet says which scenario it is", _
        (ResultSheetLabel(WB.Worksheets("Risk Results 2")) = "Scenario 2 of 3"), _
        ResultSheetLabel(WB.Worksheets("Risk Results 2"))
    CheckTrue G, "After running all the scenarios the cell says All again", _
        (XS.Range("SimTableIndex").Value = SCENARIOS_ALL), CStr(XS.Range("SimTableIndex").Value)
    A = WB.Worksheets("Risk Results 1").Range("OutputResults").Resize(SCEN_ITERATIONS, 1).Value
    B = WB.Worksheets("Risk Results 3").Range("OutputResults").Resize(SCEN_ITERATIONS, 1).Value
    OK = True
    For I = 1 To SCEN_ITERATIONS
        If Abs((B(I, 1) - 30) - (A(I, 1) - 10)) > 0.000001 Then OK = False
    Next I
    CheckTrue G, "All the scenarios use the same random numbers (the same seed)", OK, _
        IIf(OK, "the same deviations from the scenario value", "different deviations")
    Set CS = CompareRunsFor(WB, AddressWithSheet(WS.Range("B3")))
    If Not CS Is Nothing Then
        CheckTrue G, "Compare Runs names each run with its scenario", _
            (CS.Range("C3").Value = "Risk Results 2 (Scenario 2 of 3)"), CStr(CS.Range("C3").Value)
    Else
        WriteRow G, "Compare Runs with the three scenarios", "a sheet", "missing", "", False
    End If

    ' One scenario
    XS.Range("SimTableIndex").Value = 2
    XS.Calculate
    CheckNear G, "Scenario 2 in use: RiskSimtable returns its second value", 20, CellNumber(WS.Range("B2")), 0
    Set Sim = RunSimulation(WB)
    CheckNear G, "A scenario number: one simulation", 4, ResultSheets(WB).Count, 0
    CheckNear G, "Scenario 2 alone: mean", 20, ResultsMean(WB, 4), 0.8
    CheckTrue G, "A scenario number: the cell keeps it after the run", (XS.Range("SimTableIndex").Value = 2), _
        CStr(XS.Range("SimTableIndex").Value)
    CheckTrue G, "A single simulation has no scenario label", _
        (Len(ResultSheetLabel(WB.Worksheets("Risk Results 4"))) = 0), ResultSheetLabel(WB.Worksheets("Risk Results 4"))

    ' What cannot be simulated is reported, and nothing is simulated
    WS.Range("B2").Formula = "=RiskSimtable(D1:D2)"
    K = ScenarioCount(WB, Message)
    CheckTrue G, "RiskSimtable functions with different numbers of values stop the run", (K = -1) And (Len(Message) > 0), Message
    WS.Range("B2").Formula = "=RiskSimtable(D1:D3)"
    XS.Range("SimTableIndex").Value = 5
    K = ScenarioCount(WB, Message)
    CheckTrue G, "A scenario number beyond the values stops the run", (K = -1) And (Len(Message) > 0), Message
    WS.Range("B2").Formula = "=RiskSimtable(E1:E3)"             'empty cells
    XS.Range("SimTableIndex").Value = SCENARIOS_ALL
    K = ScenarioCount(WB, Message)
    CheckTrue G, "A RiskSimtable whose values cannot be read stops the run", (K = -1) And (Len(Message) > 0), Message
    CheckNear G, "Nothing was simulated", 4, ResultSheets(WB).Count, 0
    WS.Range("B2").Formula = "=RiskSimtable(D1:D3)"

    ' Overwrite the results sheet
    XS.Range("SimTableIndex").Value = 2
    XS.Range("OverwriteResults").Value = True
    Set Sim = RunSimulation(WB)
    CheckNear G, "Overwrite results: the number of results sheets does not grow", 4, ResultSheets(WB).Count, 0
    CheckNear G, "Overwrite results: the latest sheet holds the new run", 20, ResultsMean(WB, 4), 0.8
    XS.Range("SimTableIndex").Value = SCENARIOS_ALL
    Set Sim = RunSimulation(WB)
    CheckNear G, "Overwrite results with all the scenarios: only the previous results are replaced", _
        6, ResultSheets(WB).Count, 0
    ' The reused sheet (4) against one created in the same run (5): both hold a scenario
    Set R2 = WB.Worksheets("Risk Results 4")
    Set RR = WB.Worksheets("Risk Results 5")
    CheckNear G, "Overwrite results: no chart is left from the previous run", RR.Shapes.Count, R2.Shapes.Count, 0
    CheckNear G, "Overwrite results: no name is duplicated", RR.Names.Count, R2.Names.Count, 0
    CheckNear G, "Overwrite results: the sheet is filled again", RR.UsedRange.Rows.Count, R2.UsedRange.Rows.Count, 2

    ' Swap Functions with RiskSimtable, RiskOutput and the statistics
    Original = WS.Range("B3").Formula & "|" & WS.Range("B1").Formula
    ProduceRandomSample = False
    N = SwapOut(WB)
    CheckNear G, "Swap Functions replaces distributions, RiskSimtable, RiskOutput and statistics", 5, N, 0
    CheckTrue G, "Swap Functions: RiskOutput becomes 0", (WS.Range("B3").Formula = "=0+B1"), WS.Range("B3").Formula
    CheckTrue G, "Swap Functions: RiskSimtable becomes its value", (WS.Range("B2").Formula = "=10"), WS.Range("B2").Formula
    CheckTrue G, "Swap Functions: no Risk function is left in the model", _
        (InStr(1, WS.Range("B1").Formula, "Risk", vbTextCompare) = 0) And _
        (InStr(1, WS.Range("B4").Formula, "Risk", vbTextCompare) = 0), _
        WS.Range("B1").Formula & " / " & WS.Range("B4").Formula
    CheckTrue G, "Swap Functions: a statistic becomes its last result", _
        Abs(CellNumber(WS.Range("B4")) - ResultsMean(WB, 6)) < 0.000001, WS.Range("B4").Formula
    CheckTrue G, "Swap Functions: a statistic without results becomes NA()", (WS.Range("B5").Formula = "=NA()"), _
        WS.Range("B5").Formula
    N = SwapIn(WB)
    CheckTrue G, "Swap Functions: the second press restores every formula", _
        ((WS.Range("B3").Formula & "|" & WS.Range("B1").Formula) = Original) And Not HasSwapSheet(WB), _
        WS.Range("B3").Formula

    ' Seed 0 (random): every scenario still uses the same random numbers
    XS.Range("OverwriteResults").Value = False
    XS.Range("SimTableIndex").Value = SCENARIOS_ALL
    XS.Range("Seed").Value = 0
    Set Sim = RunSimulation(WB)
    CheckNear G, "Seed 0 with all the scenarios: one simulation per scenario", 9, ResultSheets(WB).Count, 0
    A = WB.Worksheets("Risk Results 7").Range("OutputResults").Resize(SCEN_ITERATIONS, 1).Value
    B = WB.Worksheets("Risk Results 9").Range("OutputResults").Resize(SCEN_ITERATIONS, 1).Value
    OK = True
    For I = 1 To SCEN_ITERATIONS
        If Abs((B(I, 1) - 30) - (A(I, 1) - 10)) > 0.000001 Then OK = False
    Next I
    CheckTrue G, "Seed 0: all the scenarios use the same random numbers", OK, _
        IIf(OK, "the same deviations from the scenario value", "different deviations")
    XS.Range("Seed").Value = SIM_SEED

    ' A workbook set up before version 1.3 has no cell "Scenario to run": every scenario runs
    XS.Range(SIMTABLE_INDEX).Name.Delete
    K = ScenarioCount(WB, Message)
    CheckNear G, "Without the cell Scenario to run, every scenario runs (as a new XLRisk sheet)", 3, K, 0
    SetScenarioIndex WB, SCENARIOS_ALL

    ' Labels of the inputs in the tornado charts: row label, column header, defined name, address
    Set LB = Workbooks.Add(xlWBATWorksheet)
    With LB.Worksheets(1)
        .Name = "Labels"
        .Range("B1").Value = 2027                               'years as numbers, as in most models
        .Range("C1").Value = 2028
        .Range("A2").Value = "Ventas"
        .Range("B2").Formula = "=RiskNormal(100,10)"
        .Range("C2").Formula = "=RiskNormal(110,10)"
        .Range("A3").Value = "Costo fijo"
        .Range("B3").Formula = "=RiskUniform(10,20)"
        .Range("B4").Formula = "=RiskTriang(1,2,3)"
        LB.Names.Add Name:="Inflacion", RefersTo:=.Range("B4")
        .Range("E6").Formula = "=RiskNormal(0,1)"
    End With
    LB.Activate
    Set Coll = New Collection
    CollectRiskInputs Coll
    Labels = InputLabels(Coll)
    F = "|" & Join(Labels, "|") & "|"
    CheckTrue G, "Tornado labels: the row label, with the column header when it repeats", _
        (InStr(F, "|Ventas - 2027|") > 0) And (InStr(F, "|Ventas - 2028|") > 0) And (InStr(F, "|Costo fijo|") > 0), F
    CheckTrue G, "Tornado labels: a defined name first, and the address when there is no text", _
        (InStr(F, "|Inflacion|") > 0) And (InStr(F, "|Labels!$E$6|") > 0), F
    LB.Close SaveChanges:=False
    WB.Activate

    ' The About box
    Load AboutBox
    CheckTrue G, "About box shows the version of the add-in", _
        (AboutBox.lblVersionNumber.Caption = XLRISK_VERSION), AboutBox.lblVersionNumber.Caption
    Unload AboutBox

Done:
    ProduceRandomSample = OldSample
    gScenarioBatch = 0
    WB.Close SaveChanges:=False
    Exit Sub

Failed:
    WriteRow G, "Version 1.3 checks ran without errors", "no error", Err.Description, "", False
    On Error Resume Next
    ProduceRandomSample = OldSample
    gScenarioBatch = 0
    Set gSimulation = Nothing
    If Not WB Is Nothing Then WB.Close SaveChanges:=False
End Sub

'---------------------------------------------------------------------------
' Version 1.4: compatibility with @RISK
'---------------------------------------------------------------------------

Private Sub TestVersion14()
' Version 1.4: RiskLogNorm with the mean and standard deviation of the variable (setting
' "Lognormal parameters" of the XLRisk sheet) and the property functions RiskTruncate, RiskShift,
' RiskName and RiskStatic, alone and together with RiskCorrmat and Latin Hypercube.
' The reference values are printed by tests/reference/properties_reference.py
    Const G As String = "Version 1.4"
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim XS As Worksheet
    Dim Sim As ClsSimulation
    Dim Coll As Collection
    Dim Labels As Variant
    Dim Res As Variant
    Dim V As Variant
    Dim W As Variant
    Dim C As Long
    Dim I As Long
    Dim OK As Boolean
    Dim F As String
    Dim OldSample As Boolean

    OldSample = ProduceRandomSample
    On Error GoTo Failed

    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set WS = WB.Worksheets(1)
    WS.Name = "Model14"
    BuildModel14 WS
    ProduceRandomSample = False
    WB.Activate
    Application.CalculateFull

    ' RiskLogNorm: a workbook without an XLRisk sheet follows @RISK
    CheckNear G, "RiskLogNorm(100, 10) without an XLRisk sheet: mean 100, as @RISK", 100, _
        EvalNumber(WS, "RiskLogNorm(100,10)"), 0.000000001
    CheckTrue G, "RiskLogNorm(-5, 1) with the setting @RISK is #VALUE! (no lognormal has a negative mean)", _
        EvalIsError(WS, "RiskLogNorm(-5,1)"), ""
    CheckNear G, "RiskLognorm2(0, 0.25) keeps the parameters of Ln(X)", 1.0317434074991, _
        EvalNumber(WS, "RiskLognorm2(0,0.25)"), 0.000000001
    CheckTrue G, "LognormLnParams(100, 10): mu and sigma of Ln(X)", _
        LognormParamsMatch(100, 10, 4.60019502056151, 0.0997513451195927), "4.600195, 0.099751"

    ' Values outside a simulation
    CheckNear G, "RiskUniform(0, 10, RiskTruncate(2, )): mean 6", 6, EvalNumber(WS, "RiskUniform(0,10,RiskTruncate(2,))"), 0.000001
    CheckNear G, "RiskNormal(0, 1, RiskTruncate(0, )): mean (exact 0.7979)", 0.797884560802865, _
        EvalNumber(WS, "RiskNormal(0,1,RiskTruncate(0,))"), 0.002
    CheckNear G, "RiskExpon(10, RiskTruncate(, 10)): mean (exact 4.1802)", 4.18023293130674, _
        EvalNumber(WS, "RiskExpon(10,RiskTruncate(,10))"), 0.0001
    CheckNear G, "RiskBeta(2, 3, RiskTruncate(0.2, 0.8)): a property in the slot of an optional limit", _
        0.446545454547637, EvalNumber(WS, "RiskBeta(2,3,RiskTruncate(0.2,0.8))"), 0.0001
    CheckNear G, "RiskStudent(5, RiskTruncate(-3, 3)): mean 0 (a property in the slot of the mean)", 0, _
        EvalNumber(WS, "RiskStudent(5,RiskTruncate(-3,3))"), 0.001
    CheckNear G, "RiskDiscrete({1,2,3,4}, equal, RiskTruncate(2, 3)): mean 2.5", 2.5, _
        EvalNumber(WS, "RiskDiscrete({1,2,3,4},{0.25,0.25,0.25,0.25},RiskTruncate(2,3))"), 0.000001
    CheckNear G, "RiskNormal(100, 20, RiskShift(50)): mean 150", 150, EvalNumber(WS, "RiskNormal(100,20,RiskShift(50))"), 0.000000001
    CheckNear G, "RiskUniform(0, 10, RiskShift(5), RiskTruncate(8, )): the limits apply to the shifted values", 11.5, _
        EvalNumber(WS, "RiskUniform(0,10,RiskShift(5),RiskTruncate(8,))"), 0.000001
    CheckNear G, "RiskExpon(10, RiskStatic(7)): the static value outside a simulation", 7, _
        EvalNumber(WS, "RiskExpon(10,RiskStatic(7))"), 0
    CheckNear G, "RiskTriang(5, 5, 5, RiskShift(1)): a fixed value, shifted", 6, EvalNumber(WS, "RiskTriang(5,5,5,RiskShift(1))"), 0
    CheckNear G, "RiskNormal(10, 2, RiskName(""Precio"")): RiskName does not change the value", 10, _
        EvalNumber(WS, "RiskNormal(10,2,RiskName(""Precio""))"), 0
    CheckTrue G, "RiskTruncate(5, 1): the maximum below the minimum is #VALUE!", EvalIsError(WS, "RiskTruncate(5,1)"), ""
    CheckTrue G, "RiskUniform(0, 1, RiskTruncate(2, 3)): no values between the limits, #VALUE!", _
        EvalIsError(WS, "RiskUniform(0,1,RiskTruncate(2,3))"), ""
    CheckTrue G, "RiskNormal(0, 1, ""text""): an extra argument that is not a property is #VALUE!", _
        EvalIsError(WS, "RiskNormal(0,1,""text"")"), ""
    CheckNear G, "RiskNormal(0, 1, 0): a number, as RiskCorrmat returns, is still accepted", 0, _
        EvalNumber(WS, "RiskNormal(0,1,0)"), 0

    ' The setting of the XLRisk sheet
    Set XS = SetUpXLRisk
    CheckTrue G, "New XLRisk sheet: Lognormal parameters is @RISK", _
        (CStr(XS.Range("LognormParams").Value) = "@RISK"), CStr(XS.Range("LognormParams").Value)
    XS.Range("LognormParams").Value = "LN"
    CheckNear G, "RiskLogNorm(0, 0.25) with the setting LN: the parameters of Ln(X), as before", 1.0317434074991, _
        EvalNumber(WS, "RiskLogNorm(0,0.25)"), 0.000000001
    XS.Range("LognormParams").Name.Delete
    CheckNear G, "RiskLogNorm(0, 0.25) in an XLRisk sheet made before 1.4: the parameters of Ln(X)", 1.0317434074991, _
        EvalNumber(WS, "RiskLogNorm(0,0.25)"), 0.000000001
    XS.Names.Add Name:="LognormParams", RefersTo:=XS.Cells(15, 2)
    XS.Range("LognormParams").Value = "@RISK"
    CheckNear G, "RiskLogNorm(100, 10) with the setting @RISK: mean 100", 100, EvalNumber(WS, "RiskLogNorm(100,10)"), 0.000000001

    ' A simulation
    XS.Range("Seed").Value = SIM_SEED
    XS.Range("Iterations").Value = SIM_ITERATIONS
    XS.Range("ScreenUpdate").Value = False
    XS.Range("LatinHypercube").Value = True
    For I = 1 To 10
        AddTestOutput XS, WS.Cells(I, 1), "Out" & CStr(I)
    Next I
    XS.Calculate
    gLastMessage = vbNullString
    Set Sim = RunSimulation(WB)
    If Sim.OutputCount <> 10 Then
        WriteRow G, "Simulation found the 10 outputs", 10, Sim.OutputCount, 0, False
        GoTo Done
    End If
    Res = Sim.LastResults
    C = 1 + Sim.InputCount   'last column before the outputs
    CheckTrue G, "The engine gave no message while simulating", (Len(gLastMessage) = 0), gLastMessage

    CheckNear G, "RiskLogNorm(100, 10): mean of the samples", 100, ColMean(Res, C + 1), 0.3
    CheckNear G, "RiskLogNorm(100, 10): standard deviation of the samples", 10, ColStd(Res, C + 1), 0.4
    CheckNear G, "RiskNormal(0, 1, RiskTruncate(0, )): mean", 0.797884560802865, ColMean(Res, C + 2), 0.03
    CheckTrue G, "RiskNormal(0, 1, RiskTruncate(0, )): no negative samples", _
        WorksheetFunction.Min(ColValues(Res, C + 2)) >= 0, Format(WorksheetFunction.Min(ColValues(Res, C + 2)), "0.000000")
    CheckNear G, "RiskUniform(0, 10, RiskTruncate(2, )): mean", 6, ColMean(Res, C + 3), 0.05
    CheckTrue G, "RiskUniform(0, 10, RiskTruncate(2, )): samples between 2 and 10", _
        WorksheetFunction.Min(ColValues(Res, C + 3)) >= 2 And WorksheetFunction.Max(ColValues(Res, C + 3)) <= 10, _
        Format(WorksheetFunction.Min(ColValues(Res, C + 3)), "0.000") & " to " & Format(WorksheetFunction.Max(ColValues(Res, C + 3)), "0.000")
    CheckNear G, "RiskNormal(100, 20, RiskShift(50)): mean", 150, ColMean(Res, C + 4), 0.6
    V = ColValues(Res, C + 5)
    W = ColValues(Res, C + 6)
    OK = True
    For I = 1 To UBound(V)
        If Abs(V(I)) > 1 Or Abs(W(I)) > 1 Then OK = False
    Next I
    CheckTrue G, "RiskCorrmat and RiskTruncate(-1, 1) together: samples between -1 and 1", OK, _
        IIf(OK, "between -1 and 1", "outside the limits")
    CheckTrue G, "RiskCorrmat and RiskTruncate(-1, 1) together: the correlation stays (0.8 asked)", _
        ColCorrel(Res, C + 5, C + 6) > 0.6, Format(ColCorrel(Res, C + 5, C + 6), "0.000")
    V = ColValues(Res, C + 7)
    OK = True
    For I = 1 To UBound(V)
        If V(I) <> 2 And V(I) <> 3 Then OK = False
    Next I
    CheckTrue G, "RiskDiscrete with RiskTruncate(2, 3): only 2 and 3", OK, IIf(OK, "2 and 3", "other values")
    CheckNear G, "RiskDiscrete with RiskTruncate(2, 3): half of the samples are 2", 0.5, ColShareBelow(Res, C + 7, 2), 0.03
    CheckNear G, "RiskPoisson(4, RiskName(""Llamadas"")): mean", 4, ColMean(Res, C + 8), 0.1
    CheckTrue G, "RiskExpon(10, RiskTruncate(, 10), RiskStatic(7)): samples up to 10", _
        WorksheetFunction.Max(ColValues(Res, C + 9)) <= 10, Format(WorksheetFunction.Max(ColValues(Res, C + 9)), "0.000")
    CheckNear G, "RiskExpon(10, RiskTruncate(, 10), RiskStatic(7)): mean (exact 4.1802)", 4.18023293130674, ColMean(Res, C + 9), 0.08
    CheckNear G, "RiskStatic: the cell shows 7 again after the simulation", 7, CellNumber(WS.Range("A9")), 0
    CheckNear G, "RiskBeta(2, 3, RiskTruncate(0.2, 0.8)): mean", 0.446545454547637, ColMean(Res, C + 10), 0.005
    CheckTrue G, "RiskBeta(2, 3, RiskTruncate(0.2, 0.8)): samples between 0.2 and 0.8", _
        WorksheetFunction.Min(ColValues(Res, C + 10)) >= 0.2 And WorksheetFunction.Max(ColValues(Res, C + 10)) <= 0.8, ""

    ' RiskName comes first in the labels of the tornado charts
    Set Coll = New Collection
    CollectRiskInputs Coll
    Labels = InputLabels(Coll)
    F = "|" & Join(Labels, "|") & "|"
    CheckTrue G, "Tornado labels: the name given with RiskName", (InStr(F, "|Llamadas|") > 0), F
    CheckTrue G, "RiskNameOf reads the name of a formula", (RiskNameOf(WS.Range("A8")) = "Llamadas"), RiskNameOf(WS.Range("A8"))

Done:
    ProduceRandomSample = OldSample
    WB.Close SaveChanges:=False
    Exit Sub

Failed:
    WriteRow G, "Version 1.4 checks ran without errors", "no error", Err.Description, "", False
    On Error Resume Next
    ProduceRandomSample = OldSample
    Set gSimulation = Nothing
    If Not WB Is Nothing Then WB.Close SaveChanges:=False
End Sub

Private Function LognormParamsMatch(ByVal Mean As Double, ByVal StDev As Double, _
    ByVal MuExpected As Double, ByVal SigmaExpected As Double) As Boolean
    Dim Mu As Double
    Dim Sigma As Double
    LognormParamsMatch = False
    If Not LognormLnParams(Mean, StDev, Mu, Sigma) Then Exit Function
    LognormParamsMatch = (Abs(Mu - MuExpected) < 0.000000001) And (Abs(Sigma - SigmaExpected) < 0.000000001)
End Function

Private Sub BuildModel14(WS As Worksheet)
' The distributions of version 1.4 in column A (outputs too) and a correlation matrix in H1:I2
    With WS
        .Range("H1").Value = 1
        .Range("I1").Value = 0.8
        .Range("H2").Value = 0.8
        .Range("I2").Value = 1
        .Range("A1").Formula = "=RiskLogNorm(100,10)"
        .Range("A2").Formula = "=RiskNormal(0,1,RiskTruncate(0,))"
        .Range("A3").Formula = "=RiskUniform(0,10,RiskTruncate(2,))"
        .Range("A4").Formula = "=RiskNormal(100,20,RiskShift(50))"
        .Range("A5").Formula = "=RiskNormal(0,1,RiskCorrmat(H1:I2,1),RiskTruncate(-1,1))"
        .Range("A6").Formula = "=RiskNormal(0,1,RiskTruncate(-1,1),RiskCorrmat(H1:I2,2))"
        .Range("A7").Formula = "=RiskDiscrete({1,2,3,4},{0.25,0.25,0.25,0.25},RiskTruncate(2,3))"
        .Range("A8").Formula = "=RiskPoisson(4,RiskName(""Llamadas""))"
        .Range("A9").Formula = "=RiskExpon(10,RiskTruncate(,10),RiskStatic(7))"
        .Range("A10").Formula = "=RiskBeta(2,3,RiskTruncate(0.2,0.8))"
    End With
End Sub

Private Sub TestResultsSummary()
' The sheet "Risk Summary N": the statistics of each output, the probability of a loss and of
' reaching a target, the GO or NO-GO decision, and the goals, targets and required probability
' kept from one run to the next (also when the results sheet is overwritten)
    Const G As String = "Results Summary"
    Const ITER As Long = 1000
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim XS As Worksheet
    Dim SS As Worksheet
    Dim RR As Worksheet
    Dim Sim As ClsSimulation
    Dim Sim2 As ClsSimulation
    Dim Res As Variant
    Dim Tbl As Range
    Dim C As Long
    Dim SheetCount As Long
    Dim Target As Double
    Dim Share As Double
    Dim Expected As String

    On Error GoTo Failed
    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set WS = WB.Worksheets(1)
    WS.Name = "Model"
    BuildModel WS
    WB.Activate
    Set XS = SetUpXLRisk
    XS.Range("Seed").Value = SIM_SEED
    XS.Range("Iterations").Value = ITER
    XS.Range("ScreenUpdate").Value = False
    XS.Range("LatinHypercube").Value = True
    AddTestOutput XS, WS.Range("F3"), "Profit"
    AddTestOutput XS, WS.Range("F4"), "Normal"
    XS.Calculate

    ' First run: the summary of Risk Results 1
    Set Sim = RunSimulation(WB)
    Res = Sim.LastResults
    C = 2 + Sim.InputCount  ' column of Profit, the first output
    Set SS = Nothing
    On Error Resume Next
    Set SS = WB.Worksheets("Risk Summary 1")
    On Error GoTo Failed
    CheckTrue G, "A run makes the sheet Risk Summary 1", Not SS Is Nothing, ""
    If SS Is Nothing Then GoTo Done
    Set RR = WB.Worksheets("Risk Results 1")
    CheckTrue G, "The summary comes right after its results sheet", (SS.Index = RR.Index + 1), CStr(SS.Index)
    CheckTrue G, "The results sheet links to the summary", (CellText(RR.Range("A11")) = "Results Summary"), _
        CellText(RR.Range("A11"))
    CheckTrue G, "The summary is not a model sheet (Swap Functions and outputs skip it)", Not IsModelSheet(SS), ""
    Set Tbl = SS.Range("SummaryTable")
    CheckNear G, "One row for every output", Sim.OutputCount, Tbl.Rows.Count, 0
    CheckTrue G, "The first row is the output Profit", (CellText(Tbl.Cells(1, SUM_COL_NAME)) = "Profit"), _
        CellText(Tbl.Cells(1, SUM_COL_NAME))
    CheckTrue G, "The Cell column holds the address of the output", _
        (CellText(Tbl.Cells(1, SUM_COL_CELL)) = AddressWithSheet(WS.Range("F3"))), CellText(Tbl.Cells(1, SUM_COL_CELL))
    CheckNear G, "Mean of Profit, the same as the results", ColMean(Res, C), CellNumber(Tbl.Cells(1, SUM_COL_MEAN)), 0.01
    CheckNear G, "Std. Deviation of Profit", ColStd(Res, C), CellNumber(Tbl.Cells(1, SUM_COL_STD)), 0.01
    CheckNear G, "P5 of Profit", WorksheetFunction.Percentile_Inc(ColValues(Res, C), 0.05), _
        CellNumber(Tbl.Cells(1, SUM_COL_P5)), 0.000001
    CheckNear G, "P50 of Profit", WorksheetFunction.Percentile_Inc(ColValues(Res, C), 0.5), _
        CellNumber(Tbl.Cells(1, SUM_COL_P50)), 0.000001
    CheckNear G, "P95 of Profit", WorksheetFunction.Percentile_Inc(ColValues(Res, C), 0.95), _
        CellNumber(Tbl.Cells(1, SUM_COL_P95)), 0.000001
    CheckNear G, "P(< 0) of Profit: the share of iterations below zero", 1 - ColShareAtLeast(Res, C, 0), _
        CellNumber(Tbl.Cells(1, SUM_COL_LOSS)), 0.000000001
    CheckNear G, "Mean of Normal, the second output", ColMean(Res, C + 1), CellNumber(Tbl.Cells(2, SUM_COL_MEAN)), 0.000001
    CheckTrue G, "Without a target the decision is empty", (CellText(Tbl.Cells(1, SUM_COL_DECISION)) = ""), _
        CellText(Tbl.Cells(1, SUM_COL_DECISION))
    CheckNear G, "The required probability starts at 90%", 0.9, CellNumber(SS.Range("RequiredProbability")), 0

    ' A target of at least the median
    Target = CellNumber(Tbl.Cells(1, SUM_COL_P50))
    Tbl.Cells(1, SUM_COL_TARGET).Value = Target
    SS.Calculate
    Share = ColShareAtLeast(Res, C, Target)
    CheckNear G, "Goal >= median: P(reach target) is the share of iterations at the target or above", Share, _
        CellNumber(Tbl.Cells(1, SUM_COL_REACH)), 0.000000001
    If Share >= 0.9 Then Expected = "GO" Else Expected = "NO-GO"
    CheckTrue G, "Goal >= median with 90% required: " & Expected, (CellText(Tbl.Cells(1, SUM_COL_DECISION)) = Expected), _
        CellText(Tbl.Cells(1, SUM_COL_DECISION))
    SS.Range("RequiredProbability").Value = 0.5
    SS.Calculate
    CheckTrue G, "With 50% required the same target is GO", (CellText(Tbl.Cells(1, SUM_COL_DECISION)) = "GO"), _
        CellText(Tbl.Cells(1, SUM_COL_DECISION))

    ' A target of at most P95, as for a cost
    Target = CellNumber(Tbl.Cells(1, SUM_COL_P95))
    Tbl.Cells(1, SUM_COL_GOAL).Value = "<="
    Tbl.Cells(1, SUM_COL_TARGET).Value = Target
    SS.Calculate
    Share = ColShareBelow(Res, C, Target)
    CheckNear G, "Goal <= P95: P(reach target) is the share of iterations at the target or below", Share, _
        CellNumber(Tbl.Cells(1, SUM_COL_REACH)), 0.000000001
    CheckTrue G, "Goal <= P95 with 50% required: GO", (CellText(Tbl.Cells(1, SUM_COL_DECISION)) = "GO"), _
        CellText(Tbl.Cells(1, SUM_COL_DECISION))

    ' Second run: the goal, target and required probability carry over
    Set Sim2 = RunSimulation(WB)
    CheckNear G, "The summary sheets are not read as risk inputs", Sim.InputCount, Sim2.InputCount, 0
    Set SS = Nothing
    On Error Resume Next
    Set SS = WB.Worksheets("Risk Summary 2")
    On Error GoTo Failed
    CheckTrue G, "The second run makes Risk Summary 2", Not SS Is Nothing, ""
    If SS Is Nothing Then GoTo Done
    Set Tbl = SS.Range("SummaryTable")
    CheckTrue G, "The goal <= carries over to the next run", (CellText(Tbl.Cells(1, SUM_COL_GOAL)) = "<="), _
        CellText(Tbl.Cells(1, SUM_COL_GOAL))
    CheckNear G, "The target carries over to the next run", Target, CellNumber(Tbl.Cells(1, SUM_COL_TARGET)), 0
    CheckNear G, "The required probability carries over to the next run", 0.5, _
        CellNumber(SS.Range("RequiredProbability")), 0
    CheckTrue G, "An output without a target keeps the goal >=", (CellText(Tbl.Cells(2, SUM_COL_GOAL)) = ">="), _
        CellText(Tbl.Cells(2, SUM_COL_GOAL))

    ' Overwrite previous results: the same two sheets are used again, with the target
    XS.Range("OverwriteResults").Value = True
    SheetCount = WB.Worksheets.Count
    Set Sim2 = RunSimulation(WB)
    CheckNear G, "Overwrite previous results: no new sheet", SheetCount, WB.Worksheets.Count, 0
    Set Tbl = WB.Worksheets("Risk Summary 2").Range("SummaryTable")
    CheckNear G, "Overwrite previous results: the target is kept", Target, CellNumber(Tbl.Cells(1, SUM_COL_TARGET)), 0
    CheckTrue G, "Overwrite previous results: the decision is calculated again", _
        (CellText(Tbl.Cells(1, SUM_COL_DECISION)) = "GO"), CellText(Tbl.Cells(1, SUM_COL_DECISION))

Done:
    WB.Close SaveChanges:=False
    Exit Sub

Failed:
    WriteRow G, "Results Summary checks ran without errors", "no error", Err.Description, "", False
    On Error Resume Next
    Set gSimulation = Nothing
    If Not WB Is Nothing Then WB.Close SaveChanges:=False
End Sub

Private Sub BuildModel13(WS As Worksheet)
' The 12 distributions of version 1.3 in column A (outputs too), statistics in column F
    With WS
        .Range("A1").Formula = "=RiskStudentT(5)"
        .Range("A2").Formula = "=RiskLogistic(100,10)"
        .Range("A3").Formula = "=RiskExtValue(100,10)"
        .Range("A4").Formula = "=RiskChiSq(8)"
        .Range("A5").Formula = "=RiskIntUniform(1,6)"
        .Range("A6").Formula = "=RiskGeometric(0.25)"
        .Range("A7").Formula = "=RiskNegBinomial(5,0.4)"
        .Range("A8").Formula = "=RiskHistogrm(0,100,{1,2,3,2,1})"
        .Range("A9").Formula = "=RiskPoisson(200)"
        .Range("A10").Formula = "=RiskPert(5,5,10)"
        .Range("A11").Formula = "=RiskPert(5,10,10)"
        .Range("A12").Formula = "=RiskTriang(5,5,10)"
        ' Statistics of the latest simulation
        .Range("F1").Formula = "=RiskMedian(A1)"
        .Range("F2").Formula = "=RiskMode(A2)"
        .Range("F3").Formula = "=RiskVariance(A1)"
        .Range("F4").Formula = "=RiskSkewness(A2)"
        .Range("F5").Formula = "=RiskKurtosis(A3)"
        .Range("F6").Formula = "=RiskStdErrOfMean(A1)"
        .Range("F7").Formula = "=RiskTrials(A1)"
        .Range("F8").Formula = "=RiskSample(A1,1)"
        .Range("F9").Formula = "=RiskSample(A1,0)"
        .Range("F10").Formula = "=RiskSample(A1,999999)"
        .Range("F11").Formula = "=RiskMode(A5)"
    End With
End Sub

Private Sub BuildModel(WS As Worksheet)
    With WS
        .Range("A1").Value = 45
        .Range("A2").Value = 50
        .Range("A3").Value = 56
        .Range("B1").Value = 0.25
        .Range("B2").Value = 0.5
        .Range("B3").Value = 0.25
        .Range("C1").Value = 8000
        .Range("C2").Value = 10000
        .Range("C3").Value = 12000
        .Range("D1").Value = 0.3
        .Range("D2").Value = 0.5
        .Range("D3").Value = 0.2
        .Range("H1").Value = 1
        .Range("I1").Value = 0.7
        .Range("H2").Value = 0.7
        .Range("I2").Value = 1
        .Range("F1").Formula = "=RiskDiscrete(A1:A3,B1:B3)"
        .Range("F2").Formula = "=RiskDiscrete(C1:C3,D1:D3)"
        .Range("F3").Formula = "=(F1-32)*F2-150000"
        .Range("F4").Formula = "=RiskNormal(100,15)"
        .Range("F5").Formula = "=RiskNormal(0,1,RiskCorrmat(H1:I2,1))"
        .Range("F6").Formula = "=RiskNormal(0,1,RiskCorrmat(H1:I2,2))"
        .Range("F7").Formula = "=IF(F3<0,1,0)"
        ' Outputs marked in the formula, as in @RISK
        .Range("F8").Formula = "=RiskOutput(""ProfitCopy"")+F3"
        .Range("F9").Formula = "=RiskOutput(""Poisson"")+RiskPoisson(4)"
        .Range("F10").Formula = "=RiskOutput(""LN2"")+RiskLognorm2(0,0.25)"
        ' Statistics of the latest simulation
        .Range("K1").Formula = "=RiskMean(F3)"
        .Range("K2").Formula = "=RiskStdDev(F3)"
        .Range("K3").Formula = "=RiskMin(F3)"
        .Range("K4").Formula = "=RiskMax(F3)"
        .Range("K5").Formula = "=RiskPercentile(F3,0.5)"
        .Range("K6").Formula = "=RiskTarget(F3,0)"
        .Range("K7").Formula = "=RiskMean(A1)"
    End With
End Sub

Private Sub AddTestOutput(XS As Worksheet, Cell As Range, ByVal OutputName As String)
' Registers an output the same way as the Add Output button
    Dim R As Range
    Set R = XS.Range("RiskOutputs").CurrentRegion
    Set R = R.Rows(R.Rows.Count).Offset(1)
    R.Cells(1, 1).Formula = "=AddressWithSheet(" & AddressWithSheet(Cell) & ")"
    R.Cells(1, 2).Value = OutputName
End Sub

Private Function RunSimulation(WB As Workbook) As ClsSimulation
' Runs a simulation the same way as the Run button
    Dim Sim As ClsSimulation
    WB.Activate
    Set Sim = New ClsSimulation
    Set gSimulation = Sim
    Sim.Run
    Set gSimulation = Nothing
    Set RunSimulation = Sim
End Function

'---------------------------------------------------------------------------
' Statistics helpers
'---------------------------------------------------------------------------

Private Function ColMean(R As Variant, ByVal Col As Long) As Double
    Dim I As Long
    Dim S As Double
    For I = LBound(R, 1) To UBound(R, 1)
        S = S + R(I, Col)
    Next I
    ColMean = S / (UBound(R, 1) - LBound(R, 1) + 1)
End Function

Private Function ColStd(R As Variant, ByVal Col As Long) As Double
    Dim I As Long
    Dim M As Double
    Dim S As Double
    M = ColMean(R, Col)
    For I = LBound(R, 1) To UBound(R, 1)
        S = S + (R(I, Col) - M) ^ 2
    Next I
    ColStd = Sqr(S / (UBound(R, 1) - LBound(R, 1)))
End Function

Private Function ColCorrel(R As Variant, ByVal ColX As Long, ByVal ColY As Long) As Double
    Dim I As Long
    Dim MX As Double
    Dim MY As Double
    Dim SXY As Double
    Dim SXX As Double
    Dim SYY As Double
    MX = ColMean(R, ColX)
    MY = ColMean(R, ColY)
    For I = LBound(R, 1) To UBound(R, 1)
        SXY = SXY + (R(I, ColX) - MX) * (R(I, ColY) - MY)
        SXX = SXX + (R(I, ColX) - MX) ^ 2
        SYY = SYY + (R(I, ColY) - MY) ^ 2
    Next I
    ColCorrel = SXY / Sqr(SXX * SYY)
End Function

Private Function ColValues(R As Variant, ByVal Col As Long) As Variant
' One column of the results as a 1-based array of Doubles
    Dim I As Long
    Dim V() As Double
    ReDim V(1 To UBound(R, 1) - LBound(R, 1) + 1)
    For I = LBound(R, 1) To UBound(R, 1)
        V(I - LBound(R, 1) + 1) = R(I, Col)
    Next I
    ColValues = V
End Function

Private Function ColVar(R As Variant, ByVal Col As Long) As Double
    ColVar = ColStd(R, Col) ^ 2
End Function

Private Function ColShareBelow(R As Variant, ByVal Col As Long, ByVal Limit As Double) As Double
' Share of the iterations whose value is Limit or less
    Dim I As Long
    Dim N As Long
    Dim K As Long
    For I = LBound(R, 1) To UBound(R, 1)
        N = N + 1
        If R(I, Col) <= Limit Then K = K + 1
    Next I
    ColShareBelow = K / N
End Function

Private Function ColShareAtLeast(R As Variant, ByVal Col As Long, ByVal Limit As Double) As Double
' Share of the iterations whose value is Limit or more
    Dim I As Long
    Dim N As Long
    Dim K As Long
    For I = LBound(R, 1) To UBound(R, 1)
        N = N + 1
        If R(I, Col) >= Limit Then K = K + 1
    Next I
    ColShareAtLeast = K / N
End Function

Private Function ResultsMean(WB As Workbook, ByVal Number As Long) As Double
' The mean of the first output in the sheet "Risk Results N"
    ResultsMean = CellNumber(WB.Worksheets("Risk Results " & CStr(Number)).Range("SimStats").Offset(0, 1))
End Function

Private Function EvalNumber(WS As Worksheet, ByVal Formula As String) As Double
' The value of a formula evaluated on WS, or a value that fails every check when it is an error
    Dim V As Variant
    V = WS.Evaluate(Formula)
    If IsError(V) Or Not IsNumeric(V) Then
        EvalNumber = -1E+300
    Else
        EvalNumber = CDbl(V)
    End If
End Function

Private Function EvalIsError(WS As Worksheet, ByVal Formula As String) As Boolean
    EvalIsError = IsError(WS.Evaluate(Formula))
End Function

Private Function CellText(Cell As Range) As String
' Value of a cell as text, "#ERROR" when the cell holds an error
    If IsError(Cell.Value) Then
        CellText = "#ERROR"
    Else
        CellText = CStr(Cell.Value)
    End If
End Function

Private Function CellNumber(Cell As Range) As Double
' Value of a cell, or a value that fails every check when the cell holds an error
    If IsError(Cell.Value) Or Not IsNumeric(Cell.Value) Then
        CellNumber = -1E+300
    Else
        CellNumber = Cell.Value
    End If
End Function

Private Function SameResults(A As Variant, B As Variant) As Boolean
    Dim I As Long
    Dim J As Long
    SameResults = False
    If UBound(A, 1) <> UBound(B, 1) Or UBound(A, 2) <> UBound(B, 2) Then Exit Function
    For I = LBound(A, 1) To UBound(A, 1)
        For J = LBound(A, 2) To UBound(A, 2)
            If A(I, J) <> B(I, J) Then Exit Function
        Next J
    Next I
    SameResults = True
End Function

'---------------------------------------------------------------------------
' Report
'---------------------------------------------------------------------------

Private Sub CreateReport()
    Dim WB As Workbook
    Set WB = Workbooks.Add(xlWBATWorksheet)
    Set mReport = WB.Worksheets(1)
    mReport.Name = "XLRisk Self Tests"
    With mReport
        .Range("A1").Value = "XLRisk " & XLRISK_VERSION & " self tests"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A3").Value = "Group"
        .Range("B3").Value = "Check"
        .Range("C3").Value = "Expected"
        .Range("D3").Value = "Obtained"
        .Range("E3").Value = "Tolerance"
        .Range("F3").Value = "Result"
        .Range("A3:F3").Font.Bold = True
    End With
    mRow = 4
End Sub

Private Sub WriteRow(ByVal Group As String, ByVal CheckName As String, ByVal Expected As Variant, _
                     ByVal Obtained As Variant, ByVal Tolerance As Variant, ByVal Passed As Boolean)
    With mReport
        .Cells(mRow, 1).Value = Group
        .Cells(mRow, 2).Value = CheckName
        .Cells(mRow, 3).Value = AsText(Expected)
        .Cells(mRow, 4).Value = AsText(Obtained)
        .Cells(mRow, 5).Value = Tolerance
        With .Cells(mRow, 6)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            If Passed Then
                .Value = "PASS"
                .Interior.Color = RGB(0, 140, 0)
            Else
                .Value = "FAIL"
                .Interior.Color = RGB(200, 0, 0)
            End If
        End With
    End With
    mChecks = mChecks + 1
    If Not Passed Then mFailures = mFailures + 1
    mRow = mRow + 1
End Sub

Private Function AsText(ByVal V As Variant) As Variant
' A text that looks like a formula (a formula shown as detail) is written as text
    If VarType(V) = vbString Then
        If Left(V, 1) = "=" Then V = "'" & V
    End If
    AsText = V
End Function

Private Sub WriteInfo(ByVal Group As String, ByVal Label As String, ByVal Value As Variant)
' Informative row: not counted as a check
    With mReport
        .Cells(mRow, 1).Value = Group
        .Cells(mRow, 2).Value = Label
        .Cells(mRow, 4).Value = Value
        With .Cells(mRow, 6)
            .Value = "INFO"
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 56, 100)
        End With
    End With
    mRow = mRow + 1
End Sub

Private Sub CheckNear(ByVal Group As String, ByVal CheckName As String, ByVal Expected As Double, _
                      ByVal Obtained As Double, ByVal Tolerance As Double)
    WriteRow Group, CheckName, Expected, Obtained, Tolerance, (Abs(Obtained - Expected) <= Tolerance)
End Sub

Private Sub CheckBelow(ByVal Group As String, ByVal CheckName As String, ByVal Limit As Double, ByVal Obtained As Double)
    WriteRow Group, CheckName, "< " & CStr(Limit), Obtained, "", (Obtained < Limit)
End Sub

Private Sub CheckTrue(ByVal Group As String, ByVal CheckName As String, ByVal Condition As Boolean, ByVal Detail As String)
    WriteRow Group, CheckName, "TRUE", Detail, "", Condition
End Sub

Private Sub FinishReport(ByVal Seconds As Double)
    With mReport
        .Range("A2").Value = mChecks & " checks, " & mFailures & " failed, " & Format(Seconds, "0") & " seconds"
        .Columns("A:F").AutoFit
        .Parent.Activate
        .Activate
    End With
    If mUnattended Then Exit Sub
    If mFailures = 0 Then
        MsgBox "All " & mChecks & " XLRisk self tests passed.", vbInformation, "XLRisk " & XLRISK_VERSION
    Else
        MsgBox mFailures & " of " & mChecks & " XLRisk self tests failed. See the report.", _
               vbExclamation, "XLRisk " & XLRISK_VERSION
    End If
End Sub
