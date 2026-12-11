VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClsDraw"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' One evaluation of a distribution function together with its property functions
' (RiskTruncate, RiskShift, RiskStatic; see the RiskProperties module).
'
' The distribution function keeps its own inverse of the cumulative distribution and asks this
' object for the probabilities to invert, in a loop:
'
'     Do While Dr.Pending
'         Dr.Value = <the inverse at Dr.U>
'     Loop
'     RiskXxx = Dr.Result
'
' Without truncation the loop runs once, with the uniform sample of the cell, exactly as before.
' With RiskTruncate(a, b) the loop first finds by bisection the probabilities Pa and Pb where the
' distribution reaches a and b, and then inverts Pa + U x (Pb - Pa): the sample keeps its Latin
' Hypercube stratum and its correlation. Outside a simulation it averages the inverse over 400
' points between Pa and Pb, which gives the mean of the truncated distribution. Both results are
' kept in a cache by parameters and limits, so the bisection runs once per run for fixed parameters.

Private Const U_EDGE As Double = 0.000000000001
Private Const BISECTION_STEPS As Long = 60
Private Const MEAN_POINTS As Long = 400

Private Const PH_START As Long = 0
Private Const PH_LOW_FIRST As Long = 1
Private Const PH_LOW_LAST As Long = 2
Private Const PH_LOW_BISECT As Long = 3
Private Const PH_HIGH_FIRST As Long = 4
Private Const PH_HIGH_LAST As Long = 5
Private Const PH_HIGH_BISECT As Long = 6
Private Const PH_SAMPLE As Long = 7
Private Const PH_MEAN As Long = 8
Private Const PH_DONE As Long = 9

Private mValid As Boolean
Private mHasMin As Boolean
Private mMin As Double
Private mHasMax As Boolean
Private mMax As Double
Private mShift As Double
Private mHasStatic As Boolean
Private mStatic As Double
Private mKey As String

Private mPhase As Long
Private mU As Double
Private mValue As Double
Private mLo As Double
Private mHi As Double
Private mStep As Long
Private mUA As Double
Private mUB As Double
Private mDrawnU As Double
Private mSum As Double
Private mResult As Variant
Private mBoundsKnown As Boolean

Private Sub Class_Initialize()
    mValid = True
    mPhase = PH_START
    mResult = CVErr(xlErrValue)
End Sub

Public Sub Add(Optional V As Variant)
' One optional argument of a distribution function: the link to a correlation matrix (the number
' that RiskCorrmat returns, ignored here) or a property function
    Dim S As String
    Dim Parts() As String

    If IsMissing(V) Then Exit Sub
    If IsObject(V) Then Exit Sub
    If IsEmpty(V) Then Exit Sub
    If IsError(V) Then
        mValid = False
        Exit Sub
    End If
    If VarType(V) <> vbString Then
        If Not IsNumeric(V) Then mValid = False
        Exit Sub
    End If
    S = CStr(V)
    If Left$(S, Len(PROP_PREFIX)) <> PROP_PREFIX Then
        mValid = False
        Exit Sub
    End If
    Parts = Split(Mid$(S, Len(PROP_PREFIX) + 1), "|", 3)
    Select Case Parts(0)
        Case PROP_TRUNCATE
            If UBound(Parts) < 2 Then
                mValid = False
                Exit Sub
            End If
            mHasMin = (Len(Parts(1)) > 0)
            If mHasMin Then mMin = Val(Parts(1))
            mHasMax = (Len(Parts(2)) > 0)
            If mHasMax Then mMax = Val(Parts(2))
            If mHasMin And mHasMax Then
                If mMax < mMin Then mValid = False
            End If
        Case PROP_SHIFT
            If UBound(Parts) >= 1 Then mShift = Val(Parts(1))
        Case PROP_STATIC
            If UBound(Parts) >= 1 Then
                mHasStatic = True
                mStatic = Val(Parts(1))
            End If
        Case PROP_NAME
            ' Read from the formula for the labels (RiskNameOf); nothing to do for the value
        Case Else
            mValid = False
    End Select
End Sub

Public Sub Invalidate()
    mValid = False
End Sub

Property Get Valid() As Boolean
    Valid = mValid
End Property

Property Get Truncated() As Boolean
    Truncated = mHasMin Or mHasMax
End Property

Property Let Key(ByVal S As String)
' The parameters of the distribution (see ParamKey), for the cache of the truncation limits
    mKey = S
End Property

Property Get UseExpected() As Boolean
' True when the function only has to show its value outside a simulation and can do it with
' Expected: no samples are being drawn and the value needs no truncation
    UseExpected = (Not ProduceRandomSample) And (mHasStatic Or Not Truncated)
End Property

Public Function Expected(ByVal BaseMean As Variant) As Variant
' The value outside a simulation of a distribution that is not truncated: the RiskStatic value,
' or else the expected value plus the shift
    If Not mValid Then
        Expected = CVErr(xlErrValue)
    ElseIf mHasStatic Then
        Expected = mStatic
    ElseIf IsError(BaseMean) Then
        Expected = BaseMean
    Else
        Expected = CDbl(BaseMean) + mShift
    End If
End Function

Public Function Fixed(ByVal X As Double) As Variant
' The value of a distribution reduced to a constant (RiskTriang(5, 5, 5)), with its properties
    Dim Y As Double
    If Not mValid Then
        Fixed = CVErr(xlErrValue)
        Exit Function
    End If
    If mHasStatic And Not ProduceRandomSample Then
        Fixed = mStatic
        Exit Function
    End If
    Y = X + mShift
    If (mHasMin And Y < mMin) Or (mHasMax And Y > mMax) Then
        Fixed = CVErr(xlErrValue)
    Else
        Fixed = Y
    End If
End Function

Property Get U() As Double
' The probability to invert now
    U = mU
End Property

Property Get UInside() As Double
' The probability to invert, kept away from 0 and 1 where some inverses diverge
    UInside = mU
    If UInside < U_EDGE Then UInside = U_EDGE
    If UInside > 1# - U_EDGE Then UInside = 1# - U_EDGE
End Property

Property Let Value(ByVal X As Double)
' The inverse of the cumulative distribution at U
    mValue = X
End Property

Property Get Result() As Variant
    If mValid Then
        Result = mResult
    Else
        Result = CVErr(xlErrValue)
    End If
End Property

Public Function Pending() As Boolean
' True while the function has to invert one more probability (U). Each call first takes the
' Value of the previous one.
    If Not mValid Then
        Pending = False
        Exit Function
    End If

    Select Case mPhase
        Case PH_START
            If ProduceRandomSample Then mDrawnU = DrawUniform()
            If Not Truncated Then
                If Not ProduceRandomSample Then
                    ' The caller should have used Expected; nothing to invert
                    mValid = False
                Else
                    mPhase = PH_SAMPLE
                    mU = mDrawnU
                End If
            ElseIf LookupBounds() Then
                AfterBounds
            Else
                BeginLow
            End If

        Case PH_LOW_FIRST
            If mValue >= LowLimit() Then
                mUA = 0#
                BeginHigh
            Else
                mPhase = PH_LOW_LAST
                mU = 1# - U_EDGE
            End If

        Case PH_LOW_LAST
            If mValue < LowLimit() Then
                mValid = False          ' the whole distribution is below the minimum
            Else
                mLo = U_EDGE
                mHi = 1# - U_EDGE
                mStep = 0
                mPhase = PH_LOW_BISECT
                mU = (mLo + mHi) / 2#
            End If

        Case PH_LOW_BISECT
            If mValue >= LowLimit() Then mHi = mU Else mLo = mU
            mStep = mStep + 1
            If mStep >= BISECTION_STEPS Then
                mUA = mHi
                BeginHigh
            Else
                mU = (mLo + mHi) / 2#
            End If

        Case PH_HIGH_FIRST
            If mValue <= HighLimit() Then
                mUB = 1#
                AfterBounds
            Else
                mPhase = PH_HIGH_LAST
                mU = U_EDGE
            End If

        Case PH_HIGH_LAST
            If mValue > HighLimit() Then
                mValid = False          ' the whole distribution is above the maximum
            Else
                mLo = U_EDGE
                mHi = 1# - U_EDGE
                mStep = 0
                mPhase = PH_HIGH_BISECT
                mU = (mLo + mHi) / 2#
            End If

        Case PH_HIGH_BISECT
            If mValue <= HighLimit() Then mLo = mU Else mHi = mU
            mStep = mStep + 1
            If mStep >= BISECTION_STEPS Then
                mUB = mLo
                AfterBounds
            Else
                mU = (mLo + mHi) / 2#
            End If

        Case PH_SAMPLE
            mResult = Clip(mValue) + mShift
            mPhase = PH_DONE

        Case PH_MEAN
            mSum = mSum + Clip(mValue)
            mStep = mStep + 1
            If mStep >= MEAN_POINTS Then
                DrawCachePut "M" & FullKey(), mSum / MEAN_POINTS
                mResult = mSum / MEAN_POINTS + mShift
                mPhase = PH_DONE
            Else
                mU = MeanPoint(mStep)
            End If

        Case Else
            mPhase = PH_DONE
    End Select

    Pending = mValid And (mPhase <> PH_DONE)
End Function

Private Sub BeginLow()
    If mHasMin Then
        mPhase = PH_LOW_FIRST
        mU = U_EDGE
    Else
        mUA = 0#
        BeginHigh
    End If
End Sub

Private Sub BeginHigh()
    If mHasMax Then
        mPhase = PH_HIGH_FIRST
        mU = 1# - U_EDGE
    Else
        mUB = 1#
        AfterBounds
    End If
End Sub

Private Sub AfterBounds()
' The probabilities of the limits are known: invert the sample, or average for the mean
    Dim Cached As Variant
    If mUB <= mUA Then
        mValid = False              ' no probability between the limits
        Exit Sub
    End If
    If Not mBoundsKnown Then DrawCachePut "B" & FullKey(), Array(mUA, mUB)
    If ProduceRandomSample Then
        mPhase = PH_SAMPLE
        mU = mUA + mDrawnU * (mUB - mUA)
    ElseIf DrawCacheGet("M" & FullKey(), Cached) Then
        mResult = CDbl(Cached) + mShift
        mPhase = PH_DONE
    Else
        mPhase = PH_MEAN
        mStep = 0
        mSum = 0#
        mU = MeanPoint(0)
    End If
End Sub

Private Function LookupBounds() As Boolean
    Dim Cached As Variant
    LookupBounds = False
    If Not DrawCacheGet("B" & FullKey(), Cached) Then Exit Function
    mUA = Cached(LBound(Cached))
    mUB = Cached(LBound(Cached) + 1)
    mBoundsKnown = True
    LookupBounds = True
End Function

Private Function MeanPoint(ByVal K As Long) As Double
' The K-th of MEAN_POINTS probabilities, at the centers of equal steps between the limits
    MeanPoint = mUA + (K + 0.5) / MEAN_POINTS * (mUB - mUA)
End Function

Private Function FullKey() As String
    FullKey = mKey & "|" & IIf(mHasMin, PropNumber(LowLimit()), "") & "|" & IIf(mHasMax, PropNumber(HighLimit()), "")
End Function

Private Function LowLimit() As Double
' The minimum before the shift: the limits apply to the shifted values, as in @RISK
    LowLimit = mMin - mShift
End Function

Private Function HighLimit() As Double
    HighLimit = mMax - mShift
End Function

Private Function Clip(ByVal X As Double) As Double
' The inverse of the probabilities between the limits stays between them; rounding aside
    Clip = X
    If mHasMin Then
        If Clip < LowLimit() Then Clip = LowLimit()
    End If
    If mHasMax Then
        If Clip > HighLimit() Then Clip = HighLimit()
    End If
End Function
