Attribute VB_Name = "HighPassThermal"
Option Explicit

Private Const PI_VALUE As Double = 3.14159265358979

Public Function HP_SPECTRUM_STATUS(ByVal Profile As Range) As String
    Dim Data As Variant
    HP_SPECTRUM_STATUS = ReadProfile(Profile, Data)
    If Len(HP_SPECTRUM_STATUS) = 0 Then
        HP_SPECTRUM_STATUS = "Спектр ВЧ 0–" & CStr(Data(UBound(Data, 1), 1) / 1000#) & " кГц"
    End If
End Function

Public Function HP_COIL_CURRENT_SQUARED(ByVal Power As Double, ByVal Load As Double, _
        ByVal Frequency As Double, ByVal CapFirst_uF As Double, ByVal CoilFirst_mH As Double, _
        ByVal CapSecond_uF As Double, ByVal CoilSecond_mH As Double, _
        ByVal CoilIndex As Long, ByVal Profile As Range) As Variant

    If CoilIndex < 1 Or CoilIndex > 2 Then
        HP_COIL_CURRENT_SQUARED = CVErr(xlErrValue)
        Exit Function
    End If
    If CoilFirst_mH <= 0# Or (CoilIndex = 2 And CoilSecond_mH <= 0#) Then
        HP_COIL_CURRENT_SQUARED = 0#
        Exit Function
    End If
    If Power < 0# Or Load <= 0# Or Frequency <= 0# Or CapFirst_uF <= 0# Or _
       (CoilSecond_mH > 0# And CapSecond_uF <= 0#) Then
        HP_COIL_CURRENT_SQUARED = "Проверьте параметры ФВЧ"
        Exit Function
    End If

    Dim Data As Variant
    Dim Status As String
    Status = ReadProfile(Profile, Data)
    If Len(Status) > 0 Then
        HP_COIL_CURRENT_SQUARED = Status
        Exit Function
    End If

    ' Model input voltage from amplifier power specified into Load.
    ' The filter uses the selected L/C values, with ideal reactances.
    Dim CapFirst As Double, CapSecond As Double
    Dim CoilFirst As Double, CoilSecond As Double
    CapFirst = CapFirst_uF * 0.000001
    CapSecond = CapSecond_uF * 0.000001
    CoilFirst = CoilFirst_mH * 0.001
    CoilSecond = CoilSecond_mH * 0.001

    Dim Row As Long, FreqLow As Double, FreqHigh As Double, Weight As Double
    Dim LeftEdge As Double, RightEdge As Double, Total As Double
    For Row = 1 To UBound(Data, 1)
        Weight = Data(Row, 2)
        If Row > 1 Then
            Weight = Weight - Data(Row - 1, 2)
            FreqLow = Data(Row - 1, 1)
        End If
        If Weight > 0# Then
            FreqHigh = Data(Row, 1)
            LeftEdge = FreqLow
            Do While LeftEdge < FreqHigh
                ' Limit quadrature intervals to one octave near and above the cutoff.
                RightEdge = 2# * LeftEdge
                If RightEdge < Frequency / 8# Then RightEdge = Frequency / 8#
                If RightEdge > FreqHigh Then RightEdge = FreqHigh
                Total = Total + Weight / (FreqHigh - FreqLow) * IntegrateCurrent( _
                   LeftEdge, RightEdge, Load, CapFirst, CoilFirst, CapSecond, CoilSecond, CoilIndex)
                LeftEdge = RightEdge
            Loop
        End If
    Next Row
    HP_COIL_CURRENT_SQUARED = Power * Load * Total
End Function

Public Function SpectrumBandFraction(ByVal FreqLow As Double, ByVal FreqHigh As Double, _
        ByVal Profile As Range) As Variant
    Dim Data As Variant, Status As String
    Status = ReadProfile(Profile, Data)
    If Len(Status) > 0 Then
        SpectrumBandFraction = Status
    Else
        SpectrumBandFraction = Application.Max(0#, CumulativeFraction(FreqHigh, Data) - CumulativeFraction(FreqLow, Data))
    End If
End Function

Private Function CumulativeFraction(ByVal Frequency As Double, ByRef Data As Variant) As Double
    If Frequency <= 0# Then Exit Function
    Dim Row As Long, PreviousFrequency As Double, PreviousFraction As Double
    For Row = 1 To UBound(Data, 1)
        If Frequency <= Data(Row, 1) Then
            CumulativeFraction = PreviousFraction + (Frequency - PreviousFrequency) * _
                (Data(Row, 2) - PreviousFraction) / (Data(Row, 1) - PreviousFrequency)
            Exit Function
        End If
        PreviousFrequency = Data(Row, 1)
        PreviousFraction = Data(Row, 2)
    Next Row
    CumulativeFraction = 1#
End Function

Private Function ReadProfile(ByVal Profile As Range, ByRef Data As Variant) As String
    ReadProfile = "Проверьте профиль спектра"
    If Profile Is Nothing Then Exit Function
    If Profile.Areas.Count <> 1 Or Profile.Columns.Count < 2 Or Profile.Columns.Count > 3 Then Exit Function
    Data = Profile.Value2

    Dim Row As Long
    For Row = 1 To UBound(Data, 1)
        If VarType(Data(Row, 1)) <> vbDouble Or VarType(Data(Row, 2)) <> vbDouble Then Exit Function
        If Data(Row, 1) < 0# Or Data(Row, 2) < 0# Or Data(Row, 2) > 1# Then Exit Function
        If Row > 1 Then
            If Data(Row, 1) <= Data(Row - 1, 1) Or Data(Row, 2) < Data(Row - 1, 2) Then Exit Function
        End If
    Next Row
    If Data(1, 1) = 0# And Data(1, 2) <> 0# Then Exit Function
    If Data(UBound(Data, 1), 1) = 0# Or Data(UBound(Data, 1), 2) <> 1# Then Exit Function
    ReadProfile = vbNullString
End Function

Private Function IntegrateCurrent(ByVal FreqLow As Double, ByVal FreqHigh As Double, _
        ByVal Load As Double, ByVal CapFirst As Double, ByVal CoilFirst As Double, _
        ByVal CapSecond As Double, ByVal CoilSecond As Double, ByVal CoilIndex As Long) As Double

    ' Eight-point Gauss-Legendre quadrature on a bounded frequency interval.
    Dim Nodes As Variant, Weights As Variant, Index As Long
    Nodes = Array(0.18343464249565, 0.525532409916329, 0.796666477413627, 0.960289856497536)
    Weights = Array(0.362683783378362, 0.313706645877887, 0.222381034453374, 0.101228536290376)
    Dim Midpoint As Double, HalfWidth As Double, Offset As Double, Total As Double
    Midpoint = (FreqHigh + FreqLow) / 2#
    HalfWidth = (FreqHigh - FreqLow) / 2#
    For Index = 0 To 3
        Offset = HalfWidth * CDbl(Nodes(Index))
        Total = Total + CDbl(Weights(Index)) * ( _
            CurrentGainSquared(Midpoint - Offset, Load, CapFirst, CoilFirst, CapSecond, CoilSecond, CoilIndex) + _
            CurrentGainSquared(Midpoint + Offset, Load, CapFirst, CoilFirst, CapSecond, CoilSecond, CoilIndex))
    Next Index
    IntegrateCurrent = HalfWidth * Total
End Function

Private Function CurrentGainSquared(ByVal Frequency As Double, ByVal Load As Double, _
        ByVal CapFirst As Double, ByVal CoilFirst As Double, ByVal CapSecond As Double, _
        ByVal CoilSecond As Double, ByVal CoilIndex As Long) As Double

    If Frequency <= 0# Then Exit Function

    ' C1 series, L1 shunt; optional C2 series, optional L2 shunt at the load.
    Dim Angular As Double, CapReactanceFirst As Double, CapReactanceSecond As Double
    Dim CoilAdmittanceFirst As Double, CoilAdmittanceSecond As Double
    Angular = 2# * PI_VALUE * Frequency
    CapReactanceFirst = 1# / (Angular * CapFirst)
    CoilAdmittanceFirst = 1# / (Angular * CoilFirst)
    If CapSecond > 0# Then CapReactanceSecond = 1# / (Angular * CapSecond)
    If CoilSecond > 0# Then CoilAdmittanceSecond = 1# / (Angular * CoilSecond)

    Dim TailReal As Double, TailImag As Double, FirstStage As Double
    Dim DenReal As Double, DenImag As Double, DenSquared As Double
    TailReal = 1# - CapReactanceSecond * CoilAdmittanceSecond
    TailImag = -CapReactanceSecond / Load
    FirstStage = 1# - CapReactanceFirst * CoilAdmittanceFirst
    DenReal = FirstStage * TailReal - CapReactanceFirst * CoilAdmittanceSecond
    DenImag = FirstStage * TailImag - CapReactanceFirst / Load
    DenSquared = DenReal * DenReal + DenImag * DenImag
    If CoilIndex = 1 Then
        CurrentGainSquared = CoilAdmittanceFirst ^ 2 * (TailReal ^ 2 + TailImag ^ 2) / DenSquared
    Else
        CurrentGainSquared = CoilAdmittanceSecond ^ 2 / DenSquared
    End If
End Function

