Attribute VB_Name = "Check_7_1_3"
Option Explicit

Private Sub ParseProfileString(ByVal Marking As String, ByRef pCode As String, ByRef h_mm As Double, ByRef isRolledI As Boolean)
    Dim s As String, i As Integer, ch As String, numStr As String
    Dim cleanS As String
    
    s = LCase(Trim(Marking))
    pCode = ""
    h_mm = 0
    isRolledI = False
    
    ' 1. Определение типа профиля по ключевым словам и маркировке
    If InStr(s, "труба") > 0 Or InStr(s, "тр.") > 0 Then
        pCode = "труба"
    ElseIf (InStr(s, "сварн") > 0 Or InStr(s, "св.") > 0) And (InStr(s, "двутавр") > 0 Or InStr(s, "дв.") > 0) Then
        pCode = "двутавр_сварной"
    ElseIf InStr(s, "короб") > 0 Then
        pCode = "коробка"
    ElseIf InStr(s, "крест") > 0 Then
        pCode = "крест"
    ElseIf InStr(s, "швеллер") > 0 Or InStr(s, "шв.") > 0 Then
        If InStr(s, "угол") = 0 Then pCode = "швеллер"
    ElseIf InStr(s, "тавр") > 0 Then
        pCode = "тавр"
    ElseIf InStr(s, "угол") > 0 Or InStr(s, "уг.") > 0 Then
        pCode = "уголок"
    ElseIf InStr(s, "двутавр") > 0 Or InStr(s, "дв.") > 0 Then
        pCode = "двутавр_прокатный"
        isRolledI = True
    End If
    
    cleanS = s
    If InStr(cleanS, "гост") > 0 Then cleanS = Left(cleanS, InStr(cleanS, "гост") - 1)
    If InStr(cleanS, "сто") > 0 Then cleanS = Left(cleanS, InStr(cleanS, "сто") - 1)
    
    For i = 1 To Len(cleanS)
        ch = Mid(cleanS, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Or ch = "," Then
            If ch = "," Then ch = "."
            numStr = numStr & ch
        Else
            If Len(numStr) > 0 Then Exit For
        End If
    Next i
    
    If Len(numStr) > 0 Then
        h_mm = val(numStr)
        If isRolledI And h_mm < 150 Then
            h_mm = h_mm * 10
        End If
    End If
End Sub

Public Function SectionType_SP16(ByVal Marking As String, Optional ByVal InWebPlane As Boolean = False) As Variant
    Dim pCode As String, h_mm As Double, isRolledI As Boolean
    
    Call ParseProfileString(Marking, pCode, h_mm, isRolledI)
    
    Select Case pCode
        Case "труба"
            SectionType_SP16 = "a"
        Case "двутавр_прокатный"
            If h_mm > 500 And InWebPlane Then
                SectionType_SP16 = "a"
            Else
                SectionType_SP16 = "b"
            End If
        Case "двутавр_сварной", "коробка", "крест"
            SectionType_SP16 = "b"
        Case "швеллер", "тавр", "уголок"
            SectionType_SP16 = "c"
        Case Else
            SectionType_SP16 = CVErr(xlErrValue)
    End Select
End Function

' Вывод типа сечения по таблице 7 с учетом проверяемых плоскостей x-x и y-y
' Если заданы обе плоскости и типы различаются (двутавр > 500 мм), возвращает "a / b"
Public Function SectionType2D_SP16(ByVal Marking As String, _
                                   Optional ByVal mux As Variant, Optional ByVal Ix_mm4 As Variant, _
                                   Optional ByVal muy As Variant, Optional ByVal Iy_mm4 As Variant) As Variant
    Dim checkX As Boolean, checkY As Boolean
    Dim typeX As Variant, typeY As Variant
    
    If IsMissing(mux) And IsMissing(Ix_mm4) And IsMissing(muy) And IsMissing(Iy_mm4) Then
        checkX = True
        checkY = True
    Else
        checkX = IsPositiveArg(mux) And IsPositiveArg(Ix_mm4)
        checkY = IsPositiveArg(muy) And IsPositiveArg(Iy_mm4)
    End If
    
    If Not checkX And Not checkY Then
        SectionType2D_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    If checkX Then
        typeX = SectionType_SP16(Marking, True)
        If IsError(typeX) Then
            SectionType2D_SP16 = typeX
            Exit Function
        End If
    End If
    
    If checkY Then
        typeY = SectionType_SP16(Marking, False)
        If IsError(typeY) Then
            SectionType2D_SP16 = typeY
            Exit Function
        End If
    End If
    
    If checkX And checkY Then
        If CStr(typeX) = CStr(typeY) Then
            SectionType2D_SP16 = typeX
        Else
            SectionType2D_SP16 = CStr(typeX) & " / " & CStr(typeY)
        End If
    ElseIf checkX Then
        SectionType2D_SP16 = typeX
    Else
        SectionType2D_SP16 = typeY
    End If
End Function

Public Function Lambda_SP16(ByVal l_mm As Double, ByVal mu As Double, ByVal I_mm4 As Double, ByVal A_mm2 As Double) As Variant
    Dim i_mm As Double, lef_mm As Double
    
    If I_mm4 <= 0 Or A_mm2 <= 0 Or l_mm < 0 Or mu <= 0 Then
        Lambda_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    lef_mm = l_mm * mu
    i_mm = Sqr(I_mm4 / A_mm2)
    Lambda_SP16 = lef_mm / i_mm
End Function

Public Function LambdaBar_SP16(ByVal Lambda As Double, ByVal Ry As Double, Optional ByVal E As Double = 206000) As Double
    LambdaBar_SP16 = Lambda * Sqr(Ry / E)
End Function

Public Function Phi_SP16(ByVal LambdaBar As Double, ByVal SectionType As String) As Variant
    Dim alpha As Double, beta As Double
    Dim delta As Double, phi As Double
    Dim limitLambda As Double
    Dim sType As String
    
    If LambdaBar < 0 Then
        Phi_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    sType = LCase(Trim(SectionType))
    Select Case sType
        Case "a", "а"
            alpha = 0.03: beta = 0.06: limitLambda = 3.8
        Case "b", "в"
            alpha = 0.04: beta = 0.09: limitLambda = 4.4
        Case "c", "с"
            alpha = 0.04: beta = 0.14: limitLambda = 5.8
        Case Else
            Phi_SP16 = CVErr(xlErrValue)
            Exit Function
    End Select
    
    If LambdaBar < 0.6 And (sType = "a" Or sType = "а" Or sType = "b" Or sType = "в") Then
        Phi_SP16 = 1#
        Exit Function
    End If
    
    If LambdaBar < 0.000001 Then
        Phi_SP16 = 1#
        Exit Function
    End If
    
    delta = 9.87 * (1 - alpha + beta * LambdaBar) + LambdaBar ^ 2
    phi = 0.5 * (delta - Sqr(delta ^ 2 - 39.48 * LambdaBar ^ 2)) / (LambdaBar ^ 2)
    
    If LambdaBar > limitLambda Then
        If phi > 7.6 / (LambdaBar ^ 2) Then
            phi = 7.6 / (LambdaBar ^ 2)
        End If
    End If
    
    ' Тип c при LambdaBar < 0,6: норма значение не задаёт; принято по (8), но не более 1 (в запас)
    If LambdaBar < 0.6 And phi > 1# Then phi = 1#

    Phi_SP16 = phi
End Function

Public Function Alpha_SP16(ByVal N_kN As Double, ByVal A_mm2 As Double, ByVal Ry_MPa As Double, _
                           ByVal l_mm As Double, _
                           ByVal mux As Variant, ByVal Ix_mm4 As Variant, _
                           ByVal muy As Variant, ByVal Iy_mm4 As Variant, _
                           ByVal SectionType As String, ByVal Gamma_c As Double, _
                           Optional ByVal E_MPa As Double = 206000) As Variant
    Dim checkX As Boolean, checkY As Boolean
    Dim lamX As Variant, lamY As Variant, maxLam As Double
    Dim lBar As Double, phi As Variant, res As Double
    
    If l_mm <= 0 Or A_mm2 <= 0 Or Ry_MPa <= 0 Or Gamma_c <= 0 Or E_MPa <= 0 Then
        Alpha_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    checkX = IsPositiveArg(mux) And IsPositiveArg(Ix_mm4)
    checkY = IsPositiveArg(muy) And IsPositiveArg(Iy_mm4)
    
    If Not checkX And Not checkY Then
        Alpha_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    If checkX Then
        lamX = Lambda_SP16(l_mm, CDbl(mux), CDbl(Ix_mm4), A_mm2)
        If IsError(lamX) Then
            Alpha_SP16 = lamX
            Exit Function
        End If
    End If
    
    If checkY Then
        lamY = Lambda_SP16(l_mm, CDbl(muy), CDbl(Iy_mm4), A_mm2)
        If IsError(lamY) Then
            Alpha_SP16 = lamY
            Exit Function
        End If
    End If
    
    If checkX And checkY Then
        If CDbl(lamX) >= CDbl(lamY) Then maxLam = CDbl(lamX) Else maxLam = CDbl(lamY)
    ElseIf checkX Then
        maxLam = CDbl(lamX)
    Else
        maxLam = CDbl(lamY)
    End If
    
    lBar = LambdaBar_SP16(maxLam, Ry_MPa, E_MPa)
    phi = Phi_SP16(lBar, SectionType)
    If IsError(phi) Then
        Alpha_SP16 = phi
        Exit Function
    End If
    
    res = (N_kN * 1000#) / (CDbl(phi) * A_mm2 * Ry_MPa * Gamma_c)
    
    If res < 0.5 Then
        Alpha_SP16 = 0.5
    Else
        Alpha_SP16 = res
    End If
End Function


Public Function GammaRes_SP16(ByVal LambdaBar As Double, ByVal Ry As Double) As Double
    Dim g245 As Double, g390 As Double
    
    If LambdaBar <= 3 Then
        g245 = 1#
    Else
        g245 = 0.1 * LambdaBar + 0.7
    End If
    
    If LambdaBar <= 5 Then
        g390 = 1#
    Else
        g390 = 0.02 * LambdaBar + 0.9
    End If
    
    If Ry <= 245 Then
        GammaRes_SP16 = g245
    ElseIf Ry >= 390 Then
        GammaRes_SP16 = g390
    Else
        GammaRes_SP16 = g245 + (g390 - g245) * (Ry - 245) / (390 - 245)
    End If
End Function

Public Function StabilityCheckAuto_SP16(ByVal N_kN As Double, ByVal A_mm2 As Double, ByVal Ry_MPa As Double, _
                                        ByVal l_mm As Double, ByVal mu As Double, ByVal I_mm4 As Double, _
                                        ByVal Marking As String, _
                                        Optional ByVal InWebPlane As Boolean = False, _
                                        Optional ByVal Gamma_c As Double = 1#, _
                                        Optional ByVal E_MPa As Double = 206000) As Variant
    Dim i_mm As Double, lef_mm As Double, lambdaVal As Double, lBar As Double, phi As Variant, gRes As Double
    Dim sType As Variant, pCode As String, h_mm As Double, isRolledI As Boolean
    
    If A_mm2 <= 0 Or I_mm4 <= 0 Or l_mm < 0 Or mu <= 0 Then
        StabilityCheckAuto_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    lef_mm = l_mm * mu
    i_mm = Sqr(I_mm4 / A_mm2)
    lambdaVal = lef_mm / i_mm
    
    Call ParseProfileString(Marking, pCode, h_mm, isRolledI)
    sType = SectionType_SP16(Marking, InWebPlane)
    If IsError(sType) Then
        StabilityCheckAuto_SP16 = sType
        Exit Function
    End If
    
    lBar = LambdaBar_SP16(lambdaVal, Ry_MPa, E_MPa)
    phi = Phi_SP16(lBar, CStr(sType))
    If IsError(phi) Then
        StabilityCheckAuto_SP16 = phi
        Exit Function
    End If
    
    If isRolledI Then
        gRes = GammaRes_SP16(lBar, Ry_MPa)
    Else
        gRes = 1#
    End If
    
    StabilityCheckAuto_SP16 = (N_kN * 1000#) / (gRes * phi * A_mm2 * Ry_MPa * Gamma_c)
End Function

Private Function IsPositiveArg(ByVal val As Variant) As Boolean
    IsPositiveArg = False
    If Not IsMissing(val) And Not IsEmpty(val) Then
        If IsNumeric(val) Then
            If CDbl(val) > 0 Then IsPositiveArg = True
        End If
    End If
End Function

Public Function StabilityCheck2D_SP16(ByVal N_kN As Double, ByVal A_mm2 As Double, ByVal Ry_MPa As Double, _
                                      ByVal l_mm As Double, _
                                      ByVal mux As Variant, ByVal Ix_mm4 As Variant, _
                                      ByVal muy As Variant, ByVal Iy_mm4 As Variant, _
                                      ByVal Marking As String, _
                                      Optional ByVal lambda_u As Variant, _
                                      Optional ByVal Gamma_c As Double = 1#, _
                                      Optional ByVal E_MPa As Double = 206000) As Variant
    Dim checkX As Boolean, checkY As Boolean
    Dim utilX As Variant, utilY As Variant
    Dim lamX As Double, lamY As Double, maxLam As Double
    
    If l_mm <= 0 Or A_mm2 <= 0 Then
        StabilityCheck2D_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    checkX = IsPositiveArg(mux) And IsPositiveArg(Ix_mm4)
    checkY = IsPositiveArg(muy) And IsPositiveArg(Iy_mm4)
    
    If Not checkX And Not checkY Then
        StabilityCheck2D_SP16 = CVErr(xlErrValue)
        Exit Function
    End If
    
    If checkX Then
        lamX = (l_mm * CDbl(mux)) / Sqr(CDbl(Ix_mm4) / A_mm2)
        utilX = StabilityCheckAuto_SP16(N_kN, A_mm2, Ry_MPa, l_mm, CDbl(mux), CDbl(Ix_mm4), Marking, True, Gamma_c, E_MPa)
        If IsError(utilX) Then
            StabilityCheck2D_SP16 = utilX
            Exit Function
        End If
    End If
    
    If checkY Then
        lamY = (l_mm * CDbl(muy)) / Sqr(CDbl(Iy_mm4) / A_mm2)
        utilY = StabilityCheckAuto_SP16(N_kN, A_mm2, Ry_MPa, l_mm, CDbl(muy), CDbl(Iy_mm4), Marking, False, Gamma_c, E_MPa)
        If IsError(utilY) Then
            StabilityCheck2D_SP16 = utilY
            Exit Function
        End If
    End If
    
    If checkX And checkY Then
        If lamX >= lamY Then maxLam = lamX Else maxLam = lamY
    ElseIf checkX Then
        maxLam = lamX
    Else
        maxLam = lamY
    End If
    
    If IsPositiveArg(lambda_u) Then
        If maxLam > CDbl(lambda_u) Then
            StabilityCheck2D_SP16 = maxLam / CDbl(lambda_u)
            Exit Function
        End If
    End If
    
    If checkX And checkY Then
        If CDbl(utilX) >= CDbl(utilY) Then
            StabilityCheck2D_SP16 = utilX
        Else
            StabilityCheck2D_SP16 = utilY
        End If
    ElseIf checkX Then
        StabilityCheck2D_SP16 = utilX
    Else
        StabilityCheck2D_SP16 = utilY
    End If
End Function


