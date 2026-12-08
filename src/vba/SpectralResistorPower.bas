Attribute VB_Name = "SpectralResistorPower"
Option Explicit


' Главная функция для вычисления мощности резистора (основной нагрев идет на последовательном R1 в L-pad)
Function CalcResistorPower(AmpPower As Double, FreqLow As Double, FreqHigh As Double, AttenuationDB As Double) As Variant
    
    ' Если ослабления нет, резистор не нужен
    If AttenuationDB <= 0 Then
        CalcResistorPower = 0
        Exit Function
    End If
    
    ' 1. Вычисляем долю мощности для заданной полосы частот (СЧ, ВЧ или НЧ)
    Dim K_band As Variant
    K_band = GetSpectralBand(FreqLow, FreqHigh)
    If Not IsNumeric(K_band) Then
        CalcResistorPower = K_band
        Exit Function
    End If
    
    ' 2. Вычисляем мощность, выделяемую на последовательном резисторе R1
    Dim K_vol As Double
    Dim P_in As Double
    Dim P_resistor As Double
    
    ' Коэффициент ослабления по напряжению
    K_vol = 10 ^ (AttenuationDB / 20)
    ' Мощность, пришедшая в полосу динамика
    P_in = AmpPower * K_band
    ' Тепловая мощность на резисторе R1
    P_resistor = P_in * ((K_vol - 1) / K_vol)
    
    ' 3. Округляем до ближайшего стандартного номинала в большую сторону
    Dim StdPower As Variant
    Dim i As Integer
    ' Массив стандартных мощностей резисторов (в Ваттах)
    StdPower = Array(5, 10, 15, 20, 25, 30, 50)
    
    For i = LBound(StdPower) To UBound(StdPower)
        If P_resistor <= StdPower(i) Then
            CalcResistorPower = StdPower(i)
            Exit Function
        End If
    Next i
    
    ' Если расчетная мощность превысила 50 Вт
    CalcResistorPower = "Перегрев: " & Round(P_resistor, 1) & " Вт"
    
End Function

' Вспомогательная функция: линейная интерполяция спектрального коэффициента
Private Function GetSpectralBand(ByVal FreqLow As Double, ByVal FreqHigh As Double) As Variant
    Application.Volatile
    Dim Profile As Range
    Set Profile = ThisWorkbook.Worksheets("Справочные таблицы").ListObjects("VchSpectrum").DataBodyRange
    GetSpectralBand = SpectrumBandFraction(FreqLow, FreqHigh, Profile)
End Function

Function CalcRealTemp(FullTemp As Double, FreqLow As Double, FreqHigh As Double) As Variant
    Dim K_band As Variant
    
    ' Вычисляем долю спектральной энергии
    K_band = GetSpectralBand(FreqLow, FreqHigh)
    If Not IsNumeric(K_band) Then
        CalcRealTemp = K_band
        Exit Function
    End If
    
    ' Считаем температуру
    CalcRealTemp = 25 + (FullTemp - 25) * K_band
    
    ' Устанавливаем базовый минимум в 25 градусов
    If CalcRealTemp < 25 Then CalcRealTemp = 25
    
End Function

Function CalcBscResistorPower(AmpPower As Double, FreqBSC As Double, FreqHigh As Double, ResistorValue As Double, SpeakerZ As Double) As Variant
    
    Dim K_band As Variant
    Dim P_band As Double
    Dim P_resistor As Double
    
    ' Защита от деления на ноль и нулевых значений
    If SpeakerZ <= 0 Or ResistorValue <= 0 Then
        CalcBscResistorPower = 0
        Exit Function
    End If
    
    ' 1. Вычисляем долю мощности для частот ВЫШЕ бафл-степа (от F_bsc до F_high)
    K_band = GetSpectralBand(FreqBSC, FreqHigh)
    If Not IsNumeric(K_band) Then
        CalcBscResistorPower = K_band
        Exit Function
    End If
    
    ' 2. Энергия, попадающая в этот частотный диапазон
    P_band = AmpPower * K_band
    
    ' 3. Вычисляем реальную тепловую мощность на резисторе BSC
    P_resistor = P_band * ((SpeakerZ * ResistorValue) / ((SpeakerZ + ResistorValue) ^ 2))
    
    ' 4. Округляем до ближайшего стандартного номинала в большую сторону
    Dim StdPower As Variant
    Dim i As Integer
    StdPower = Array(5, 10, 15, 20, 25, 30, 50)
    
    For i = LBound(StdPower) To UBound(StdPower)
        If P_resistor <= StdPower(i) Then
            CalcBscResistorPower = StdPower(i)
            Exit Function
        End If
    Next i
    
    ' Если расчетная мощность превысила 50 Вт
    CalcBscResistorPower = "Перегрев: " & Round(P_resistor, 1) & " Вт"
    
End Function

Function CalcParallelResistorPower(AmpPower As Double, FilterType As String, TargetFreq As Double, FreqLow As Double, FreqHigh As Double, Optional Bandwidth As Double = 200) As Variant
    
    Dim P_resistor As Double
    Dim K_band As Variant
    Dim C_low As Double, C_high As Double
    Dim I_low As Double, I_high As Double
    
    ' 1. Определяем рабочую полосу самого параллельного компонента (Цобеля или Режектора)
    Select Case UCase(Trim(FilterType))
        
        Case "ZOBEL", "ЦОБЕЛЬ"
            C_low = TargetFreq
            C_high = 20000 ' Верхняя граница звукового диапазона
            
        Case "NOTCH", "РЕЖЕКТОР"
            C_low = TargetFreq - (Bandwidth / 2)
            If C_low < 0 Then C_low = 0
            C_high = TargetFreq + (Bandwidth / 2)
            
        Case Else
            CalcParallelResistorPower = "Ошибка: Укажите 'Zobel' или 'Notch'"
            Exit Function
            
    End Select
    
    ' 2. Находим ПЕРЕСЕЧЕНИЕ диапазонов (Окно компонента + Окно динамика после кроссовера)
    ' Используем математическую логику: Max для нижних границ, Min для верхних
    If C_low > FreqLow Then I_low = C_low Else I_low = FreqLow
    If C_high < FreqHigh Then I_high = C_high Else I_high = FreqHigh
    
    ' 3. Расчет мощности только в зоне пересечения
    If I_low >= I_high Then
        ' Диапазоны не пересекаются! Сигнал сюда вообще не доходит (отрезан кроссовером)
        P_resistor = 0
    Else
        ' Берем долю энергии из матрицы только для зоны наложения
        K_band = GetSpectralBand(I_low, I_high)
        If Not IsNumeric(K_band) Then
            CalcParallelResistorPower = K_band
            Exit Function
        End If
        
        If UCase(Trim(FilterType)) = "ZOBEL" Or UCase(Trim(FilterType)) = "ЦОБЕЛЬ" Then
            ' В Цобеле ток делится пополам с динамиком
            P_resistor = AmpPower * K_band * 0.5
        Else
            ' Для Режектора берем всю энергию пересекающейся полосы
            P_resistor = AmpPower * K_band
        End If
    End If
    
    ' 4. Выдаем стандартный номинал (минимум 5 Вт, даже если P_resistor = 0)
    Dim StdPower As Variant
    Dim i As Integer
    StdPower = Array(5, 10, 15, 20, 25, 30, 50)
    
    For i = LBound(StdPower) To UBound(StdPower)
        If P_resistor <= StdPower(i) Then
            CalcParallelResistorPower = StdPower(i)
            Exit Function
        End If
    Next i
    
    CalcParallelResistorPower = "Перегрев: " & Round(P_resistor, 1) & " Вт"
    
End Function

