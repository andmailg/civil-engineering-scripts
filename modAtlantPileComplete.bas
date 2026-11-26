Attribute VB_Name = "modAtlantPileComplete"
Option Explicit

' ==============================================================================
' КОМПЛЕКСНЫЙ РАСЧЕТ, ПОДБОР И ГЕНЕРАТОР ШАБЛОНА ДЛЯ СВАЙ «АТЛАНТ»
' Нормативная база: СТО 63317637-001-2019, СП 24.13330, СП 63.13330, СП 16.13330
' ==============================================================================

' ------------------------------------------------------------------------------
' ЧАСТЬ 1. ПОЛЬЗОВАТЕЛЬСКИЕ ФУНКЦИИ EXCEL (UDF)
' ------------------------------------------------------------------------------

' 1. ПРОВЕРКА ПРОЧНОСТИ НА ИЗГИБ С УЧЕТОМ ПРОДОЛЬНОГО ИЗГИБА (K_пр <= 1.0)
Public Function CheckAtlantStrength(ByVal D
    pile
    mm As Double,  ByVal RodType As String,  ByVal ConcreteClass As String,  ByVal N
    kN As Double,  ByVal M
    kNm As Double,  Optional ByVal E
    soil
    MPa As Double = 10#,  Optional ByVal FreeLen
    m As Double = 0#,  Optional ByVal Corr
    mm As Double = 0#,  Optional ByVal Gamma
    cb As Double = 0.85,  Optional ByVal IsLongTerm As Boolean = True) As Variant
    On Error GoTo ErrHandler
    Dim res As Variant
    res = RunFullAtlantCalcSingle(D_pile_mm, RodType, ConcreteClass, N_kN, M_kNm, 0#,  E_soil_MPa, FreeLen_m, "Песок", 5#, True, Corr_mm, Gamma_cb, IsLongTerm)
    If IsArray(res) Then CheckAtlantStrength = res(0) Else CheckAtlantStrength = res
        Exit Function
        ErrHandler:
        CheckAtlantStrength = "Ошибка расчета прочности"
    End Function

' 2. ПРОВЕРКА ПРОЧНОСТИ НА ПОПЕРЕЧНУЮ СИЛУ Q (K_Q <= 1.0)
    Public Function CheckAtlantShearQ(ByVal D
        pile
        mm As Double,  ByVal RodType As String,  ByVal ConcreteClass As String,  ByVal N
        kN As Double,  ByVal Q
        kN As Double,  Optional ByVal Corr
        mm As Double = 0#,  Optional ByVal Gamma
        cb As Double = 0.85) As Variant
        On Error GoTo ErrHandler
        Dim K_Q As Double, Qb_min_kN As Double, tau_MPa As Double, Rs_shear_MPa As Double, errMsg As String
        If Not CalcShearCapacity(D_pile_mm, RodType, ConcreteClass, N_kN, Q_kN, Corr_mm, Gamma_cb,  K_Q, Qb_min_kN, tau_MPa, Rs_shear_MPa, errMsg) Then
            CheckAtlantShearQ = errMsg
            Else
            CheckAtlantShearQ = Round(K_Q, 3)
        End If
        Exit Function
        ErrHandler:
        CheckAtlantShearQ = "Ошибка расчета на срез Q"
    End Function

' 3. ШИРИНА РАСКРЫТИЯ НОРМАЛЬНЫХ ТРЕЩИН a_crc (мм)
    Public Function CalcAtlantCrackWidth(ByVal D
        pile
        mm As Double,  ByVal RodType As String,  ByVal ConcreteClass As String,  ByVal N
        kN As Double,  ByVal M
        kNm As Double,  Optional ByVal E
        soil
        MPa As Double = 10#,  Optional ByVal FreeLen
        m As Double = 0#,  Optional ByVal Corr
        mm As Double = 0#,  Optional ByVal IsLongTerm As Boolean = True) As Variant
        On Error GoTo ErrHandler
        Dim res As Variant
        res = RunFullAtlantCalcSingle(D_pile_mm, RodType, ConcreteClass, N_kN, M_kNm, 0#,  E_soil_MPa, FreeLen_m, "Песок", 5#, True, Corr_mm, 0.85, IsLongTerm)
        If IsArray(res) Then CalcAtlantCrackWidth = res(1) Else CalcAtlantCrackWidth = res
            Exit Function
            ErrHandler:
            CalcAtlantCrackWidth = "Ошибка расчета трещин"
        End Function

' 4. ПОСЛОЙНОЕ СУММИРОВАНИЕ Fd (БОК + ПЯТА) И ДОПУСКАЕМОЙ НАГРУЗКИ Ap
        Public Function CalcAtlantSoilLayeredFd(ByVal D
            bore
            mm As Double,  ByVal RodType As String,  ByVal SoilTypesRange As Range,  ByVal LayerLengthsRange As Range,  Optional ByVal TipSoilType As String = "",  Optional ByVal PileDepth
            m As Double = 5#,  Optional ByVal IsPermanent As Boolean = True,  Optional ByVal ReturnAp As Boolean = False) As Variant
            On Error GoTo ErrHandler
            If SoilTypesRange.Count <> LayerLengthsRange.Count Then
                CalcAtlantSoilLayeredFd = "Ошибка: разная длина диапазонов слоев"
                Exit Function
            End If
    
            Dim D_rod As Double, d_in As Double, As_nom As Double, Ns_kN As Double
            If Not GetAtlantRodProps(RodType, D_rod, d_in, As_nom, Ns_kN) Then
                CalcAtlantSoilLayeredFd = "Ошибка: неизвестная штанга"
                Exit Function
            End If
    
            Dim Fd_side As Double: Fd_side = 0#
            Dim Pi As Double: Pi = 4# * Atn(1#)
            Dim i As Long, soilStr As String, len_m As Double
            Dim kd As Double, qsk As Double, D_root_m As Double
    
            For i = 1 To SoilTypesRange.Count
                soilStr = Trim(CStr(SoilTypesRange.Cells(i).Value))
                len_m = Val(Replace(CStr(LayerLengthsRange.Cells(i).Value), ",", "."))
                If soilStr <> "" And len_m > 0# Then
                    If Not GetSoilPropsSTO(soilStr, kd, qsk) Then
                        CalcAtlantSoilLayeredFd = "Ошибка: неизвестный грунт в строке " & i & " (" & soilStr & ")"
                        Exit Function
                    End If
                    D_root_m = (D_bore_mm / 1000#) * kd
                    Fd_side = Fd_side + Pi * D_root_m * len_m * qsk
                End If
                Next i
    
                Dim Fd_tip As Double: Fd_tip = 0#
                If Trim(TipSoilType) <> "" Then
                    Dim R_tip_kPa As Double
                    If Not GetTipResistanceSP24(TipSoilType, PileDepth_m, R_tip_kPa) Then
                        CalcAtlantSoilLayeredFd = "Ошибка: неизвестный грунт под острием (" & TipSoilType & ")"
                        Exit Function
                    End If
                    Fd_tip = R_tip_kPa * (Pi * ((D_bore_mm / 1000#) ^ 2) / 4#)
                End If
    
                Dim Fd_total As Double: Fd_total = Fd_side + Fd_tip
                If Not ReturnAp Then
                    CalcAtlantSoilLayeredFd = Round(Fd_total, 2)
                    Else
                    Dim Am_kN As Double: Am_kN = 0.95 * Ns_kN
                    Dim gamma_k As Double: gamma_k = IIf(IsPermanent, 1.75, 1.5)
                    CalcAtlantSoilLayeredFd = Round(WorksheetFunction.Min(Am_kN / 1.5, Fd_total / gamma_k), 2)
                End If
                Exit Function
                ErrHandler:
                CalcAtlantSoilLayeredFd = "Ошибка послойного расчета Fd"
            End Function

' 5. ГОРИЗОНТАЛЬНОЕ ПЕРЕМЕЩЕНИЕ ГОЛОВЫ СВАИ u0 (мм) ПО ПРИЛОЖЕНИЮ В СП 24.13330
            Public Function CalcAtlantHeadDeflection(ByVal D
                pile
                mm As Double,  ByVal RodType As String,  ByVal ConcreteClass As String,  ByVal Q
                kN As Double,  ByVal M
                kNm As Double,  ByVal PileLen
                m As Double,  ByVal TopSoilType As String,  Optional ByVal K
                soil
                kNm4 As Double = 0#,  Optional ByVal IsFixedHead As Boolean = False,  Optional ByVal FreeLen
                m As Double = 0#,  Optional ByVal Corr
                mm As Double = 0#) As Variant
                On Error GoTo ErrHandler
                Dim u0_mm As Double, psi_rad As Double, alpha_eps As Double, K_used As Double, errMsg As String
                If Not CalcLateralDisplacementSP24(D_pile_mm, RodType, ConcreteClass, Q_kN, M_kNm,  PileLen_m, TopSoilType, K_soil_kNm4, IsFixedHead,  FreeLen_m, Corr_mm, u0_mm, psi_rad, alpha_eps, K_used, errMsg) Then
                    CalcAtlantHeadDeflection = errMsg
                    Else
                    CalcAtlantHeadDeflection = Round(u0_mm, 2)
                End If
                Exit Function
                ErrHandler:
                CalcAtlantHeadDeflection = "Ошибка расчета перемещения"
            End Function

' 6. АВТОМАТИЧЕСКИЙ ПОДБОР МИНИМАЛЬНОГО ТИПОРАЗМЕРА ШТАНГИ ИЗ ТАБЛ. 5.1 СТО
            Public Function SelectAtlantRod(ByVal D
                pile
                mm As Double,  ByVal ConcreteClass As String,  ByVal N
                kN As Double,  ByVal M
                kNm As Double,  ByVal Q
                kN As Double,  ByVal SoilTypesRange As Range,  ByVal LayerLengthsRange As Range,  Optional ByVal acrc
                ult
                mm As Double = 0.3,  Optional ByVal TipSoilType As String = "",  Optional ByVal PileDepth
                m As Double = 5#,  Optional ByVal E
                soil
                MPa As Double = 10#,  Optional ByVal FreeLen
                m As Double = 0#,  Optional ByVal IsPermanent As Boolean = True,  Optional ByVal Corr
                mm As Double = 0#,  Optional ByVal Gamma
                cb As Double = 0.85,  Optional ByVal IsLongTerm As Boolean = True) As Variant
                On Error GoTo ErrHandler
                Dim rods As Variant
                rods = Array("30х8", "42х8", "42х10", "57х6", "57х8", "57х10",  "73х9", "73х11", "73х13", "103х13", "103х26")
                 
                Dim idx As Integer, candidate As String, res As Variant
                For idx = LBound(rods) To UBound(rods)
                    candidate = CStr(rods(idx))
                    res = RunFullAtlantCalcLayered(D_pile_mm, candidate, ConcreteClass, N_kN, M_kNm, Q_kN,  PileDepth_m, "Песок", 0#, False, E_soil_MPa, FreeLen_m,  SoilTypesRange, LayerLengthsRange, TipSoilType,  IsPermanent, Corr_mm, Gamma_cb, IsLongTerm)
                    If IsArray(res) Then
                        If res(0) <= 1# And res(19) <= 1# And res(1) <= acrc_ult_mm And Abs(N_kN) <= res(12) Then
                            SelectAtlantRod = candidate
                            Exit Function
                        End If
                    End If
                    Next idx
                    SelectAtlantRod = "Не подобрано (увеличьте Ø сваи или добавьте каркас)"
                    Exit Function
                    ErrHandler:
                    SelectAtlantRod = "Ошибка подбора штанги"
                End Function
' 7. ПОЛНЫЙ ТЕКСТОВЫЙ ОТЧЕТ В ЯЧЕЙКУ (ВСЕ 6 ГРУПП ПРОВЕРОК)
                Public Function ReportAtlantPile(ByVal D
                    pile
                    mm As Double,  ByVal RodType As String,  ByVal ConcreteClass As String,  ByVal N
                    kN As Double,  ByVal M
                    kNm As Double,  ByVal Q
                    kN As Double,  ByVal SoilTypesRange As Range,  ByVal LayerLengthsRange As Range,  Optional ByVal TipSoilType As String = "",  Optional ByVal PileDepth
                    m As Double = 5#,  Optional ByVal TopSoilType As String = "Суглинок",  Optional ByVal K
                    soil
                    kNm4 As Double = 0#,  Optional ByVal IsFixedHead As Boolean = False,  Optional ByVal acrc
                    ult
                    mm As Double = 0.3,  Optional ByVal E
                    soil
                    MPa As Double = 10#,  Optional ByVal FreeLen
                    m As Double = 0#,  Optional ByVal IsPermanent As Boolean = True,  Optional ByVal Corr
                    mm As Double = 0#,  Optional ByVal Gamma
                    cb As Double = 0.85,  Optional ByVal IsLongTerm As Boolean = True) As Variant
                    On Error GoTo ErrHandler
                    Dim res As Variant
                    res = RunFullAtlantCalcLayered(D_pile_mm, RodType, ConcreteClass, N_kN, M_kNm, Q_kN,  PileDepth_m, TopSoilType, K_soil_kNm4, IsFixedHead,  E_soil_MPa, FreeLen_m, SoilTypesRange, LayerLengthsRange,  TipSoilType, IsPermanent, Corr_mm, Gamma_cb, IsLongTerm)
                    If Not IsArray(res) Then
                        ReportAtlantPile = res
                        Exit Function
                    End If
                    Dim NL As String: NL = vbLf
                    Dim s As String
                    s = "=== ОТЧЕТ ПО СВАЕ АТЛАНТ Ø" & D_pile_mm & " мм (штанга " & RodType & ", " & ConcreteClass & ") ===" & NL
                    s = s & "1. ПРОДОЛЬНЫЙ ИЗГИБ (СП 24.13330 п.7.1.8 / СП 63.13330 п.8.1.15):" & NL
                    s = s & "   l0 = " & Format(res(2), "0.00") & " м; N_cr = " & Format(res(3), "0.0") & " кН; " &  "eta = " & Format(res(4), "0.000") & "; M_расч = " & Format(res(5), "0.00") & " кНм" & NL
                    s = s & "2. ПРОЧНОСТЬ НОРМАЛЬНОГО СЕЧЕНИЯ (I ГПС, СП 63.13330):" & NL
                    s = s & "   M_ult = " & Format(res(6), "0.00") & " кНм; Коэф. исп. K_пр = " & Format(res(0), "0.000") &  " -> " & IIf(res(0) <= 1#, "[ПРОХОДИТ]", "[НЕ ПРОХОДИТ]") & NL
                    s = s & "3. ПРОЧНОСТЬ НА ПОПЕРЕЧНУЮ СИЛУ Q (СП 63.13330 / СП 16.13330):" & NL
                    s = s & "   Qb,min = " & Format(res(20), "0.0") & " кН; tau_штанги = " & Format(res(21), "0.0") & " МПа " &  "(Rs,срез = " & Format(res(22), "0.0") & " МПа); K_Q = " & Format(res(19), "0.000") &  " -> " & IIf(res(19) <= 1#, "[ПРОХОДИТ]", "[НЕ ПРОХОДИТ]") & NL
                    s = s & "4. ТРЕЩИНОСТОЙКОСТЬ (II ГПС, СП 63.13330 п.8.2.15):" & NL
                    s = s & "   M_crc = " & Format(res(7), "0.00") & " кН*м; x = " & Format(res(8), "0.0") & " мм; " &  "sigma_s = " & Format(res(9), "0.0") & " МПа" & NL
                    s = s & "   a_crc = " & Format(res(1), "0.000") & " мм (пред. " & Format(acrc_ult_mm, "0.00") & " мм) -> " &  IIf(res(1) <= acrc_ult_mm, "[ПРОХОДИТ]", "[НЕ ПРОХОДИТ]") & NL
                    s = s & "5. НЕСУЩАЯ СПОСОБНОСТЬ ПО ГРУНТУ И ТЯГЕ (СТО п.6.4 / СП 24 табл. 7.8):" & NL
                    s = s & "   Fd_бок = " & Format(res(13), "0.0") & " кН; Fd_пят = " & Format(res(14), "0.0") & " кН; " &  "Fd_сум = " & Format(res(10), "0.0") & " кН" & NL
                    s = s & "   Am = " & Format(res(11), "0.0") & " кН; Ap_доп = " & Format(res(12), "0.0") & " кН (N = " &  Format(N_kN, "0.0") & " кН) -> " & IIf(Abs(N_kN) <= res(12), "[ПРОХОДИТ]", "[НЕ ПРОХОДИТ]") & NL
                    s = s & "6. ГОРИЗОНТАЛЬНЫЕ ДЕФОРМАЦИИ ГОЛОВЫ СВАИ (Приложение В СП 24.13330):" & NL
                    s = s & "   K = " & Format(res(17), "0") & " кН/м4; alpha_eps = " & Format(res(18), "0.000") & " 1/м; " &  "Смещение u0 = " & Format(res(15), "0.00") & " мм (psi0 = " & Format(res(16), "0.0000") & " рад)"
                    ReportAtlantPile = s
                    Exit Function
                    ErrHandler:
                    ReportAtlantPile = "Ошибка формирования отчета"
                End Function
' ------------------------------------------------------------------------------
' ЧАСТЬ 2. ЯДРО ВЫЧИСЛЕНИЙ И СПРАВОЧНИКИ СТО / СП
' ------------------------------------------------------------------------------
                Private Function RunFullAtlantCalcSingle(ByVal D
                    pile
                    mm As Double, ByVal RodType As String,  ByVal ConcreteClass As String, ByVal N
                    kN As Double,  ByVal M
                    kNm As Double, ByVal Q
                    kN As Double,  ByVal E
                    soil
                    MPa As Double, ByVal FreeLen
                    m As Double,  ByVal SoilType As String, ByVal RootLen
                    m As Double,  ByVal IsPermanent As Boolean, ByVal Corr
                    mm As Double,  ByVal Gamma
                    cb As Double, ByVal IsLongTerm As Boolean) As Variant
                    Dim kd As Double, qsk As Double
                    If Not GetSoilPropsSTO(SoilType, kd, qsk) Then
                        RunFullAtlantCalcSingle = "Ошибка: неизвестный тип грунта"
                        Exit Function
                    End If
                    Dim Pi As Double: Pi = 4# * Atn(1#)
                    Dim Fd_side As Double: Fd_side = Pi * ((D_pile_mm / 1000#) * kd) * RootLen_m * qsk
                    Dim u0_mm As Double, psi_rad As Double, alpha_eps As Double, K_used As Double, errMsg As String
                    Call CalcLateralDisplacementSP24(D_pile_mm, RodType, ConcreteClass, Q_kN, M_kNm,  RootLen_m, SoilType, 0#, False, FreeLen_m, Corr_mm,  u0_mm, psi_rad, alpha_eps, K_used, errMsg)
                    Dim K_Q As Double, Qb_min_kN As Double, tau_MPa As Double, Rs_shear_MPa As Double
                    If Not CalcShearCapacity(D_pile_mm, RodType, ConcreteClass, N_kN, Q_kN, Corr_mm, Gamma_cb,  K_Q, Qb_min_kN, tau_MPa, Rs_shear_MPa, errMsg) Then
                        RunFullAtlantCalcSingle = errMsg
                        Exit Function
                    End If
                    RunFullAtlantCalcSingle = CoreSectionAndPileCalc(D_pile_mm, RodType, ConcreteClass, N_kN, M_kNm,  E_soil_MPa, FreeLen_m, Fd_side, 0#,  u0_mm, psi_rad, K_used, alpha_eps,  K_Q, Qb_min_kN, tau_MPa, Rs_shear_MPa,  IsPermanent, Corr_mm, Gamma_cb, IsLongTerm)
                End Function
                Private Function RunFullAtlantCalcLayered(ByVal D
                    pile
                    mm As Double, ByVal RodType As String,  ByVal ConcreteClass As String, ByVal N
                    kN As Double,  ByVal M
                    kNm As Double, ByVal Q
                    kN As Double,  ByVal PileDepth
                    m As Double, ByVal TopSoilType As String,  ByVal K
                    soil
                    kNm4 As Double, ByVal IsFixedHead As Boolean,  ByVal E
                    soil
                    MPa As Double, ByVal FreeLen
                    m As Double,  ByVal SoilTypesRange As Range, ByVal LayerLengthsRange As Range,  ByVal TipSoilType As String, ByVal IsPermanent As Boolean,  ByVal Corr
                    mm As Double, ByVal Gamma
                    cb As Double,  ByVal IsLongTerm As Boolean) As Variant
                    If SoilTypesRange.Count <> LayerLengthsRange.Count Then
                        RunFullAtlantCalcLayered = "Ошибка: разная длина диапазонов слоев"
                        Exit Function
                    End If
                    Dim Pi As Double: Pi = 4# * Atn(1#)
                    Dim Fd_side As Double: Fd_side = 0#
                    Dim i As Long, soilStr As String, len_m As Double, kd As Double, qsk As Double
                    For i = 1 To SoilTypesRange.Count
                        soilStr = Trim(CStr(SoilTypesRange.Cells(i).Value))
                        len_m = Val(Replace(CStr(LayerLengthsRange.Cells(i).Value), ",", "."))
                        If soilStr <> "" And len_m > 0# Then
                            If Not GetSoilPropsSTO(soilStr, kd, qsk) Then
                                RunFullAtlantCalcLayered = "Ошибка: неизвестный грунт (" & soilStr & ")"
                                Exit Function
                            End If
                            Fd_side = Fd_side + Pi * ((D_pile_mm / 1000#) * kd) * len_m * qsk
                        End If
                        Next i
                        Dim Fd_tip As Double: Fd_tip = 0#
                        If Trim(TipSoilType) <> "" Then
                            Dim R_tip_kPa As Double
                            If Not GetTipResistanceSP24(TipSoilType, PileDepth_m, R_tip_kPa) Then
                                RunFullAtlantCalcLayered = "Ошибка: неизвестный грунт под острием (" & TipSoilType & ")"
                                Exit Function
                            End If
                            Fd_tip = R_tip_kPa * (Pi * ((D_pile_mm / 1000#) ^ 2) / 4#)
                        End If
                        Dim u0_mm As Double, psi_rad As Double, alpha_eps As Double, K_used As Double, errMsg As String
                        If Not CalcLateralDisplacementSP24(D_pile_mm, RodType, ConcreteClass, Q_kN, M_kNm,  PileDepth_m, TopSoilType, K_soil_kNm4, IsFixedHead,  FreeLen_m, Corr_mm, u0_mm, psi_rad, alpha_eps, K_used, errMsg) Then
                            RunFullAtlantCalcLayered = errMsg
                            Exit Function
                        End If
                        Dim K_Q As Double, Qb_min_kN As Double, tau_MPa As Double, Rs_shear_MPa As Double
                        If Not CalcShearCapacity(D_pile_mm, RodType, ConcreteClass, N_kN, Q_kN, Corr_mm, Gamma_cb,  K_Q, Qb_min_kN, tau_MPa, Rs_shear_MPa, errMsg) Then
                            RunFullAtlantCalcLayered = errMsg
                            Exit Function
                        End If
                        RunFullAtlantCalcLayered = CoreSectionAndPileCalc(D_pile_mm, RodType, ConcreteClass, N_kN, M_kNm,  E_soil_MPa, FreeLen_m, Fd_side, Fd_tip,  u0_mm, psi_rad, K_used, alpha_eps,  K_Q, Qb_min_kN, tau_MPa, Rs_shear_MPa,  IsPermanent, Corr_mm, Gamma_cb, IsLongTerm)
                    End Function
                    Private Function CoreSectionAndPileCalc(ByVal D
                        pile
                        mm As Double, ByVal RodType As String,  ByVal ConcreteClass As String, ByVal N
                        kN As Double,  ByVal M
                        kNm As Double, ByVal E
                        soil
                        MPa As Double,  ByVal FreeLen
                        m As Double, ByVal Fd
                        side
                        kN As Double,  ByVal Fd
                        tip
                        kN As Double, ByVal u0
                        mm As Double,  ByVal psi
                        rad As Double, ByVal K
                        used As Double,  ByVal alpha
                        eps As Double, ByVal K
                        Q As Double,  ByVal Qb
                        min
                        kN As Double, ByVal tau
                        MPa As Double,  ByVal Rs
                        shear
                        MPa As Double, ByVal IsPermanent As Boolean,  ByVal Corr
                        mm As Double, ByVal Gamma
                        cb As Double,  ByVal IsLongTerm As Boolean) As Variant
                        Dim D_rod As Double, d_in As Double, As_nom As Double, Ns_kN As Double
                        If Not GetAtlantRodProps(RodType, D_rod, d_in, As_nom, Ns_kN) Then
                            CoreSectionAndPileCalc = "Ошибка: неизвестная марка штанги"
                            Exit Function
                        End If
                        Dim D_eff As Double: D_eff = D_rod - 2# * Corr_mm
                        If D_eff <= d_in Then
                            CoreSectionAndPileCalc = "Ошибка: сечение штанги съедено коррозией"
                            Exit Function
                        End If
                        Dim Rb_MPa As Double, Rbt_MPa As Double, Eb_MPa As Double
                        If Not GetConcreteProps(ConcreteClass, Rb_MPa, Rbt_MPa, Eb_MPa, False) Then
                            CoreSectionAndPileCalc = "Ошибка: неизвестный класс бетона"
                            Exit Function
                        End If
                        Dim Rb_des As Double: Rb_des = Rb_MPa * 0.9 * Gamma_cb
                        Dim Rb_ser As Double, Rbt_ser As Double, Eb_ser As Double
                        Call GetConcreteProps(ConcreteClass, Rb_ser, Rbt_ser, Eb_ser, True)
                        Dim Pi As Double: Pi = 4# * Atn(1#)
                        Dim Es_MPa As Double: Es_MPa = 200000#
                        Dim Rs_MPa As Double: Rs_MPa = 0.95 * (Ns_kN * 1000#) / As_nom
                        Dim k_corr As Double: k_corr = (D_eff ^ 2 - d_in ^ 2) / (D_rod ^ 2 - d_in ^ 2)
                        Dim As_eff As Double: As_eff = As_nom * k_corr
' 1. Продольный изгиб
                        Dim l0_soil_mm As Double
                        If E_soil_MPa < 2# Then
                            l0_soil_mm = 25# * D_pile_mm
                            ElseIf E_soil_MPa < 5# Then
                                l0_soil_mm = 15# * D_pile_mm
                                Else
                                l0_soil_mm = 0#
                            End If
                            Dim l0_mm As Double: l0_mm = l0_soil_mm + 2# * (FreeLen_m * 1000#)
                            Dim Ncr_kN As Double, eta As Double
                            If l0_mm <= 0# Or N_kN <= 0# Then
                                Ncr_kN = 999999#
                                eta = 1#
                                Else
                                Dim Is_mm4 As Double: Is_mm4 = (Pi * (D_eff ^ 4 - d_in ^ 4) / 64#) * k_corr
                                Dim Ib_mm4 As Double: Ib_mm4 = (Pi * (D_pile_mm ^ 4) / 64#) - (Pi * (D_eff ^ 4 - d_in ^ 4) / 64#)
                                Dim e0_mm As Double: e0_mm = (Abs(M_kNm) * 1000#) / N_kN
                                Dim delta_e As Double: delta_e = e0_mm / D_pile_mm
                                Dim delta_e_min As Double: delta_e_min = 0.5 - 0.01 * (l0_mm / D_pile_mm) - 0.01 * Rb_des
                                If delta_e < delta_e_min Then delta_e = delta_e_min
                                    If delta_e < 0.15 Then delta_e = 0.15
                                        Dim phi_l As Double: phi_l = IIf(IsLongTerm, 1.5, 1#)
                                        Dim kb As Double: kb = 0.15 / (phi_l * (0.3 + delta_e))
                                        Dim ks As Double: ks = 0.7
                                        Dim D_stiff As Double: D_stiff = kb * Eb_MPa * Ib_mm4 + ks * Es_MPa * Is_mm4
                                        Ncr_kN = ((Pi ^ 2) * D_stiff / (l0_mm ^ 2)) / 1000#
                                        If N_kN >= 0.95 * Ncr_kN Then eta = 20# Else eta = 1# / (1# - (N_kN / Ncr_kN))
                                        End If
                                        Dim M_des_kNm As Double: M_des_kNm = Abs(M_kNm) * eta
' 2. Прочность нормального сечения
                                        Dim Mult_kNm As Double
                                        Mult_kNm = CalcUltimateMoment(D_pile_mm, D_eff, d_in, As_nom, D_rod,  Rb_des, 0.002, 0.0035, Rs_MPa, Es_MPa, 0.025, N_kN)
                                        Dim K_str As Double
                                        If Mult_kNm <= 0# Then K_str = 999# Else K_str = M_des_kNm / Mult_kNm
' 3. Трещиностойкость
                                            Dim Ab_mm2 As Double: Ab_mm2 = Pi * (D_pile_mm ^ 2) / 4# - As_eff
                                            Dim Ib_ser As Double: Ib_ser = Pi * (D_pile_mm ^ 4) / 64# - Pi * (D_eff ^ 4 - d_in ^ 4) / 64#
                                            Dim Is_ser As Double: Is_ser = (Pi * (D_eff ^ 4 - d_in ^ 4) / 64#) * k_corr
                                            Dim alpha As Double: alpha = Es_MPa / Eb_ser
                                            Dim A_red As Double: A_red = Ab_mm2 + alpha * As_eff
                                            Dim I_red As Double: I_red = Ib_ser + alpha * Is_ser
                                            Dim W_pl As Double: W_pl = 1.3 * (I_red / (D_pile_mm / 2#))
                                            Dim N_N As Double: N_N = N_kN * 1000#
                                            Dim M_Nmm As Double: M_Nmm = M_des_kNm * 1000000#
                                            Dim Mcrc_Nmm As Double: Mcrc_Nmm = Rbt_ser * W_pl + N_N * (W_pl / A_red)
                                            Dim Mcrc_kNm As Double: Mcrc_kNm = Mcrc_Nmm / 1000000#
                                            Dim x_c_mm As Double, sigma_s As Double, a_crc As Double
                                            If M_Nmm <= Mcrc_Nmm Then
                                                x_c_mm = D_pile_mm
                                                sigma_s = 0#
                                                a_crc = 0#
                                                Else
                                                Call CalcCrackedSectionState(D_pile_mm, D_eff, d_in, As_eff, Eb_ser, Es_MPa,  N_N, M_Nmm, x_c_mm, sigma_s)
                                                If sigma_s <= 0# Then
                                                    a_crc = 0#
                                                    Else
                                                    Dim phi1 As Double: phi1 = IIf(IsLongTerm, 1.4, 1#)
                                                    Dim phi2 As Double: phi2 = 0.8
                                                    Dim Abt As Double: Abt = (Pi * (D_pile_mm ^ 2) / 8#) - (As_eff / 2#)
                                                    Dim Ls As Double: Ls = 0.5 * (Abt / As_eff) * D_eff
                                                    If Ls < 10# * D_eff Then Ls = 10# * D_eff
                                                        If Ls > 40# * D_eff Then Ls = 40# * D_eff
                                                            If Ls < 100# Then Ls = 100#
                                                                If Ls > 400# Then Ls = 400#
                                                                    a_crc = phi1 * phi2 * 1# * 1# * (sigma_s / Es_MPa) * Ls
                                                                End If
                                                            End If
' 4. Несущая способность
                                                            Dim Fd_total_kN As Double: Fd_total_kN = Fd_side_kN + Fd_tip_kN
                                                            Dim Am_kN As Double: Am_kN = 0.95 * Ns_kN
                                                            Dim gamma_k As Double: gamma_k = IIf(IsPermanent, 1.75, 1.5)
                                                            Dim Ap_kN As Double: Ap_kN = WorksheetFunction.Min(Am_kN / 1.5, Fd_total_kN / gamma_k)
                                                            Dim out(0 To 22) As Double
                                                            out(0) = Round(K_str, 3)
                                                            out(1) = Round(a_crc, 3)
                                                            out(2) = Round(l0_mm / 1000#, 2)
                                                            out(3) = Round(Ncr_kN, 1)
                                                            out(4) = Round(eta, 3)
                                                            out(5) = Round(M_des_kNm, 2)
                                                            out(6) = Round(Mult_kNm, 2)
                                                            out(7) = Round(Mcrc_kNm, 2)
                                                            out(8) = Round(x_c_mm, 1)
                                                            out(9) = Round(sigma_s, 1)
                                                            out(10) = Round(Fd_total_kN, 1)
                                                            out(11) = Round(Am_kN, 1)
                                                            out(12) = Round(Ap_kN, 1)
                                                            out(13) = Round(Fd_side_kN, 1)
                                                            out(14) = Round(Fd_tip_kN, 1)
                                                            out(15) = Round(u0_mm, 2)
                                                            out(16) = Round(psi_rad, 4)
                                                            out(17) = Round(K_used, 0)
                                                            out(18) = Round(alpha_eps, 3)
                                                            out(19) = Round(K_Q, 3)
                                                            out(20) = Round(Qb_min_kN, 1)
                                                            out(21) = Round(tau_MPa, 1)
                                                            out(22) = Round(Rs_shear_MPa, 1)
                                                            CoreSectionAndPileCalc = out
                                                        End Function
                                                        Private Function CalcShearCapacity(ByVal D
                                                            pile
                                                            mm As Double, ByVal RodType As String,  ByVal ConcreteClass As String, ByVal N
                                                            kN As Double,  ByVal Q
                                                            kN As Double, ByVal Corr
                                                            mm As Double,  ByVal Gamma
                                                            cb As Double, ByRef K
                                                            Q
                                                            out As Double,  ByRef Qb
                                                            min
                                                            out As Double, ByRef tau
                                                            out As Double,  ByRef Rs
                                                            shear
                                                            out As Double, ByRef errMsg As String) As Boolean
                                                            Dim D_rod As Double, d_in As Double, As_nom As Double, Ns_kN As Double
                                                            If Not GetAtlantRodProps(RodType, D_rod, d_in, As_nom, Ns_kN) Then
                                                                errMsg = "Ошибка: неизвестная штанга": CalcShearCapacity = False: Exit Function
                                                            End If
                                                            Dim D_eff As Double: D_eff = D_rod - 2# * Corr_mm
                                                            If D_eff <= d_in Then
                                                                errMsg = "Ошибка: сечение штанги съедено коррозией": CalcShearCapacity = False: Exit Function
                                                            End If
                                                            Dim Rb_MPa As Double, Rbt_MPa As Double, Eb_MPa As Double
                                                            If Not GetConcreteProps(ConcreteClass, Rb_MPa, Rbt_MPa, Eb_MPa, False) Then
                                                                errMsg = "Ошибка: неизвестный бетон": CalcShearCapacity = False: Exit Function
                                                            End If
                                                            Dim Pi As Double: Pi = 4# * Atn(1#)
                                                            Dim Rb_des As Double: Rb_des = Rb_MPa * 0.9 * Gamma_cb
                                                            Dim Rbt_des As Double: Rbt_des = Rbt_MPa * 0.9 * Gamma_cb
                                                            Dim b_eq As Double: b_eq = 0.8862 * D_pile_mm
                                                            Dim h0_eq As Double: h0_eq = 0.5 * D_pile_mm
                                                            Dim Ab_mm2 As Double: Ab_mm2 = Pi * (D_pile_mm ^ 2) / 4#
                                                            Dim phi_n As Double: phi_n = 1#
                                                            If N_kN > 0# Then
                                                                phi_n = 1# + 0.1 * ((N_kN * 1000#) / (Rb_des * Ab_mm2))
                                                                If phi_n > 1.5 Then phi_n = 1.5
                                                                End If
                                                                Qb_min_out = (0.5 * Rbt_des * b_eq * h0_eq * phi_n) / 1000#
                                                                Dim K_Q_conc As Double: K_Q_conc = Abs(Q_kN) / Qb_min_out
                                                                Dim k_corr As Double: k_corr = (D_eff ^ 2 - d_in ^ 2) / (D_rod ^ 2 - d_in ^ 2)
                                                                Dim As_eff As Double: As_eff = As_nom * k_corr
                                                                Dim Ry_MPa As Double: Ry_MPa = (Ns_kN * 1000#) / As_nom
                                                                Rs_shear_out = 0.58 * Ry_MPa * 0.95
                                                                tau_out = (2# * Abs(Q_kN) * 1000#) / As_eff
                                                                Dim K_Q_steel As Double: K_Q_steel = tau_out / Rs_shear_out
                                                                K_Q_out = WorksheetFunction.Min(K_Q_conc, K_Q_steel)
                                                                CalcShearCapacity = True
                                                            End Function
                                                            Private Function CalcLateralDisplacementSP24(ByVal D
                                                                pile
                                                                mm As Double, ByVal RodType As String,  ByVal ConcreteClass As String, ByVal Q
                                                                kN As Double,  ByVal M
                                                                kNm As Double, ByVal PileLen
                                                                m As Double,  ByVal TopSoilType As String, ByVal K
                                                                soil
                                                                kNm4 As Double,  ByVal IsFixedHead As Boolean, ByVal FreeLen
                                                                m As Double,  ByVal Corr
                                                                mm As Double, ByRef u0
                                                                mm As Double,  ByRef psi
                                                                rad As Double, ByRef alpha
                                                                eps As Double,  ByRef K
                                                                used As Double, ByRef errMsg As String) As Boolean
                                                                Dim D_rod As Double, d_in As Double, As_nom As Double, Ns_kN As Double
                                                                If Not GetAtlantRodProps(RodType, D_rod, d_in, As_nom, Ns_kN) Then
                                                                    errMsg = "Ошибка: неизвестная штанга": CalcLateralDisplacementSP24 = False: Exit Function
                                                                End If
                                                                Dim Rb_ser As Double, Rbt_ser As Double, Eb_ser As Double
                                                                If Not GetConcreteProps(ConcreteClass, Rb_ser, Rbt_ser, Eb_ser, True) Then
                                                                    errMsg = "Ошибка: неизвестный бетон": CalcLateralDisplacementSP24 = False: Exit Function
                                                                End If
                                                                If K_soil_kNm4 > 0# Then
                                                                    K_used = K_soil_kNm4
                                                                    Else
                                                                    If Not GetKPropSP24(TopSoilType, K_used) Then
                                                                        errMsg = "Ошибка: неизвестный грунт для расчета K (" & TopSoilType & ")"
                                                                        CalcLateralDisplacementSP24 = False: Exit Function
                                                                    End If
                                                                End If
                                                                Dim Pi As Double: Pi = 4# * Atn(1#)
                                                                Dim D_eff As Double: D_eff = WorksheetFunction.Max(d_in + 0.5, D_rod - 2# * Corr_mm)
                                                                Dim k_corr As Double: k_corr = (D_eff ^ 2 - d_in ^ 2) / (D_rod ^ 2 - d_in ^ 2)
                                                                Dim Es_MPa As Double: Es_MPa = 200000#
                                                                Dim Ib_mm4 As Double: Ib_mm4 = Pi * (D_pile_mm ^ 4) / 64# - Pi * (D_eff ^ 4 - d_in ^ 4) / 64#
                                                                Dim Is_mm4 As Double: Is_mm4 = (Pi * (D_eff ^ 4 - d_in ^ 4) / 64#) * k_corr
                                                                Dim EI_kNm2 As Double
                                                                EI_kNm2 = 0.55 * (Eb_ser * 1000# * (Ib_mm4 * 1E-12) + Es_MPa * 1000# * (Is_mm4 * 1E-12))
                                                                Dim d_m As Double: d_m = D_pile_mm / 1000#
                                                                Dim bp_m As Double: bp_m = IIf(d_m < 0.8, 1.5 * d_m + 0.5, d_m + 1#)
                                                                alpha_eps = ((K_used * bp_m) / EI_kNm2) ^ 0.2
                                                                Dim H0 As Double: H0 = Abs(Q_kN)
                                                                Dim M0 As Double: M0 = Abs(M_kNm) + H0 * FreeLen_m
                                                                Dim l_bar As Double: l_bar = alpha_eps * PileLen_m
                                                                Dim A0 As Double, B0 As Double, C0 As Double
                                                                If l_bar >= 4# Then
                                                                    A0 = 2.441: B0 = 1.621: C0 = 1.751
                                                                    ElseIf l_bar >= 2.5 Then
                                                                        A0 = 2.441 + 0.45 * (4# - l_bar)
                                                                        B0 = 1.621 + 0.35 * (4# - l_bar)
                                                                        C0 = 1.751 + 0.4 * (4# - l_bar)
                                                                        Else
                                                                        A0 = 3.5: B0 = 2.3: C0 = 2.5
                                                                    End If
                                                                    Dim u_gr_m As Double, psi_gr As Double
                                                                    If Not IsFixedHead Then
                                                                        u_gr_m = (H0 / (alpha_eps ^ 3 * EI_kNm2)) * A0 + (M0 / (alpha_eps ^ 2 * EI_kNm2)) * B0
                                                                        psi_gr = (H0 / (alpha_eps ^ 2 * EI_kNm2)) * B0 + (M0 / (alpha_eps * EI_kNm2)) * C0
                                                                        Else
                                                                        u_gr_m = (H0 / (alpha_eps ^ 3 * EI_kNm2)) * (A0 - (B0 ^ 2) / C0)
                                                                        psi_gr = 0#
                                                                    End If
                                                                    Dim u_free_m As Double
                                                                    If FreeLen_m > 0# And Not IsFixedHead Then
                                                                        u_free_m = psi_gr * FreeLen_m + (H0 * FreeLen_m ^ 3) / (3# * EI_kNm2) + (Abs(M_kNm) * FreeLen_m ^ 2) / (2# * EI_kNm2)
                                                                        Else
                                                                        u_free_m = 0#
                                                                    End If
                                                                    u0_mm = (u_gr_m + u_free_m) * 1000#
                                                                    psi_rad = psi_gr
                                                                    CalcLateralDisplacementSP24 = True
                                                                End Function
                                                                Private Function GetTipResistanceSP24(ByVal SoilType As String, ByVal Depth
                                                                    m As Double, ByRef R
                                                                    kPa As Double) As Boolean
                                                                    Dim h As Double: h = Depth_m
                                                                    If h < 3# Then h = 3#
                                                                        If h > 30# Then h = 30#
                                                                            Dim key As String: key = LCase(Trim(SoilType))
                                                                            Dim R3 As Double, R10 As Double, R20 As Double, R30 As Double
                                                                            Select Case True
                                                                                Case InStr(key, "грав") > 0 Or InStr(key, "крупн") > 0: R3 = 1800: R10 = 3200: R20 = 4800: R30 = 6000
                                                                                Case InStr(key, "средн") > 0 Or InStr(key, "пес") > 0:  R3 = 1200: R10 = 2200: R20 = 3400: R30 = 4400
                                                                                Case InStr(key, "мелк") > 0 Or InStr(key, "пылев") > 0:  R3 = 850:  R10 = 1500: R20 = 2300: R30 = 3000
                                                                                Case InStr(key, "супес") > 0:                           R3 = 750:  R10 = 1300: R20 = 2000: R30 = 2600
                                                                                Case InStr(key, "суглин") > 0:                          R3 = 650:  R10 = 1150: R20 = 1800: R30 = 2300
                                                                                Case InStr(key, "глин") > 0:                            R3 = 600:  R10 = 1050: R20 = 1650: R30 = 2100
                                                                                Case InStr(key, "скал") > 0:                            R3 = 5000: R10 = 5000: R20 = 5000: R30 = 5000
                                                                                Case Else: GetTipResistanceSP24 = False: Exit Function
                                                                            End Select
                                                                            If h <= 10# Then
                                                                                R_kPa = R3 + (R10 - R3) * (h - 3#) / 7#
                                                                                ElseIf h <= 20# Then
                                                                                    R_kPa = R10 + (R20 - R10) * (h - 10#) / 10#
                                                                                    Else
                                                                                    R_kPa = R20 + (R30 - R20) * (h - 20#) / 10#
                                                                                End If
                                                                                GetTipResistanceSP24 = True
                                                                            End Function
                                                                            Private Function GetKPropSP24(ByVal SoilType As String, ByRef K
                                                                                kNm4 As Double) As Boolean
                                                                                Dim key As String: key = LCase(Trim(SoilType))
                                                                                Select Case True
                                                                                    Case InStr(key, "грав") > 0: K_kNm4 = 35000#
                                                                                    Case InStr(key, "пес") > 0:  K_kNm4 = 15000#
                                                                                    Case InStr(key, "супес") > 0: K_kNm4 = 10000#
                                                                                    Case InStr(key, "суглин") > 0: K_kNm4 = 8000#
                                                                                    Case InStr(key, "глин") > 0: K_kNm4 = 7000#
                                                                                    Case InStr(key, "торф") > 0 Or InStr(key, "ил") > 0: K_kNm4 = 1500#
                                                                                    Case Else: GetKPropSP24 = False: Exit Function
                                                                                End Select
                                                                                GetKPropSP24 = True
                                                                            End Function
                                                                            Private Function GetSoilPropsSTO(ByVal SoilType As String, ByRef kd As Double, ByRef qsk As Double) As Boolean
                                                                                Dim key As String: key = LCase(Trim(SoilType))
                                                                                Select Case True
                                                                                    Case InStr(key, "грав") > 0: kd = 2#:   qsk = 200#
                                                                                    Case InStr(key, "пес") > 0:  kd = 1.5:  qsk = 150#
                                                                                    Case InStr(key, "супес") > 0 Or InStr(key, "суглин") > 0: kd = 1.4: qsk = 100#
                                                                                    Case InStr(key, "глин") > 0: kd = 1.3:  qsk = 100#
                                                                                    Case InStr(key, "скал") > 0: kd = 1#:   qsk = 250#
                                                                                    Case Else: GetSoilPropsSTO = False: Exit Function
                                                                                End Select
                                                                                GetSoilPropsSTO = True
                                                                            End Function
                                                                            Private Function GetAtlantRodProps(ByVal RodType As String,  ByRef D
                                                                                out As Double, ByRef d
                                                                                in As Double,  ByRef As
                                                                                mm2 As Double, ByRef Ns
                                                                                kN As Double) As Boolean
                                                                                Dim key As String: key = LCase(Trim(Replace(RodType, "x", "х")))
                                                                                Select Case key
                                                                                    Case "30х8":   D_out = 30:  d_in = 14: As_mm2 = 552.9:  Ns_kN = 260
                                                                                    Case "42х8":   D_out = 42:  d_in = 26: As_mm2 = 854.5:  Ns_kN = 470
                                                                                    Case "42х10":  D_out = 42:  d_in = 22: As_mm2 = 1005.3: Ns_kN = 553
                                                                                    Case "57х6":   D_out = 57:  d_in = 45: As_mm2 = 961.3:  Ns_kN = 576
                                                                                    Case "57х8":   D_out = 57:  d_in = 41: As_mm2 = 1231.5: Ns_kN = 727
                                                                                    Case "57х10":  D_out = 57:  d_in = 37: As_mm2 = 1476.5: Ns_kN = 856
                                                                                    Case "73х9":   D_out = 73:  d_in = 55: As_mm2 = 1809.6: Ns_kN = 1050
                                                                                    Case "73х11":  D_out = 73:  d_in = 51: As_mm2 = 2142.6: Ns_kN = 1285
                                                                                    Case "73х13":  D_out = 73:  d_in = 47: As_mm2 = 2450.4: Ns_kN = 1445
                                                                                    Case "103х13": D_out = 103: d_in = 77: As_mm2 = 3675.7: Ns_kN = 1800
                                                                                    Case "103х26": D_out = 103: d_in = 51: As_mm2 = 6289.5: Ns_kN = 2670
                                                                                    Case Else: GetAtlantRodProps = False: Exit Function
                                                                                End Select
                                                                                GetAtlantRodProps = True
                                                                            End Function
                                                                            Private Function GetConcreteProps(ByVal ClassStr As String,  ByRef Rb As Double, ByRef Rbt As Double,  ByRef Eb As Double, Optional ByVal IsServiceability As Boolean = False) As Boolean
                                                                                Dim key As String: key = UCase(Trim(Replace(ClassStr, "В", "B")))
                                                                                Select Case key
                                                                                    Case "B15": Rb = IIf(IsServiceability, 11#, 8.5):   Rbt = IIf(IsServiceability, 1.1, 0.75):  Eb = 24000#
                                                                                    Case "B20": Rb = IIf(IsServiceability, 15#, 11.5):  Rbt = IIf(IsServiceability, 1.35, 0.9):  Eb = 27500#
                                                                                    Case "B25": Rb = IIf(IsServiceability, 18.5, 14.5): Rbt = IIf(IsServiceability, 1.55, 1.05): Eb = 30000#
                                                                                    Case "B30": Rb = IIf(IsServiceability, 22#, 17#):   Rbt = IIf(IsServiceability, 1.75, 1.15): Eb = 32500#
                                                                                    Case Else: GetConcreteProps = False: Exit Function
                                                                                End Select
                                                                                GetConcreteProps = True
                                                                            End Function
                                                                            Private Function CalcUltimateMoment(ByVal D
                                                                                pile As Double, ByVal D
                                                                                eff As Double, ByVal d
                                                                                in As Double,  ByVal As
                                                                                nom As Double, ByVal D
                                                                                rod As Double,  ByVal Rb As Double, ByVal eps
                                                                                b0 As Double, ByVal eps
                                                                                b2 As Double,  ByVal Rs As Double, ByVal Es As Double, ByVal eps
                                                                                s
                                                                                ult As Double,  ByVal N
                                                                                target
                                                                                kN As Double) As Double
                                                                                Dim nSlices As Integer: nSlices = 100
                                                                                Dim dy As Double: dy = D_pile / nSlices
                                                                                Dim R_p As Double: R_p = D_pile / 2#
                                                                                Dim R_o As Double: R_o = D_eff / 2#
                                                                                Dim R_i As Double: R_i = d_in / 2#
                                                                                Dim k_prof As Double: k_prof = As_nom / (4# * Atn(1#) * (D_rod ^ 2 - d_in ^ 2) / 4#)
                                                                                Dim maxM As Double: maxM = 0#
                                                                                Dim i As Integer, iter As Integer, stepChi As Integer
                                                                                Dim x_c As Double, x_low As Double, x_high As Double
                                                                                Dim y As Double, b_pile As Double, b_out As Double, b_in As Double
                                                                                Dim A_b_i As Double, A_s_i As Double, eps As Double, sig_b As Double, sig_s As Double
                                                                                Dim N_calc As Double, M_calc As Double, chi As Double
                                                                                For stepChi = 1 To 60
                                                                                    chi = (eps_b2 / D_pile) * (stepChi / 20#)
                                                                                    x_low = -2# * D_pile
                                                                                    x_high = 3# * D_pile
                                                                                    For iter = 1 To 40
                                                                                        x_c = 0.5 * (x_low + x_high)
                                                                                        N_calc = 0#
                                                                                        For i = 1 To nSlices
                                                                                            y = (i - 0.5) * dy
                                                                                            eps = chi * (x_c - y)
                                                                                            b_pile = 2# * Sqr(WorksheetFunction.Max(0#, R_p ^ 2 - (R_p - y) ^ 2))
                                                                                            b_out = 2# * Sqr(WorksheetFunction.Max(0#, R_o ^ 2 - (R_p - y) ^ 2))
                                                                                            b_in = 2# * Sqr(WorksheetFunction.Max(0#, R_i ^ 2 - (R_p - y) ^ 2))
                                                                                            A_s_i = (b_out - b_in) * dy * k_prof
                                                                                            A_b_i = b_pile * dy - (b_out - b_in) * dy
                                                                                            If eps <= 0# Then
                                                                                                sig_b = 0#
                                                                                                ElseIf eps <= eps_b0 Then
                                                                                                    sig_b = Rb * (eps / eps_b0)
                                                                                                    Else
                                                                                                    sig_b = Rb
                                                                                                End If
                                                                                                sig_s = eps * Es
                                                                                                If sig_s > Rs Then sig_s = Rs
                                                                                                    If sig_s < -Rs Then sig_s = -Rs
                                                                                                        N_calc = N_calc + (sig_b * A_b_i + sig_s * A_s_i) / 1000#
                                                                                                        Next i
                                                                                                        If N_calc < N_target_kN Then x_low = x_c Else x_high = x_c
                                                                                                            Next iter
                                                                                                            If (chi * x_c) <= eps_b2 And Abs(chi * (x_c - (R_p + R_o))) <= eps_s_ult Then
                                                                                                                M_calc = 0#
                                                                                                                For i = 1 To nSlices
                                                                                                                    y = (i - 0.5) * dy
                                                                                                                    eps = chi * (x_c - y)
                                                                                                                    b_pile = 2# * Sqr(WorksheetFunction.Max(0#, R_p ^ 2 - (R_p - y) ^ 2))
                                                                                                                    b_out = 2# * Sqr(WorksheetFunction.Max(0#, R_o ^ 2 - (R_p - y) ^ 2))
                                                                                                                    b_in = 2# * Sqr(WorksheetFunction.Max(0#, R_i ^ 2 - (R_p - y) ^ 2))
                                                                                                                    A_s_i = (b_out - b_in) * dy * k_prof
                                                                                                                    A_b_i = b_pile * dy - (b_out - b_in) * dy
                                                                                                                    If eps <= 0# Then
                                                                                                                        sig_b = 0#
                                                                                                                        ElseIf eps <= eps_b0 Then
                                                                                                                            sig_b = Rb * (eps / eps_b0)
                                                                                                                            Else
                                                                                                                            sig_b = Rb
                                                                                                                        End If
                                                                                                                        sig_s = eps * Es
                                                                                                                        If sig_s > Rs Then sig_s = Rs
                                                                                                                            If sig_s < -Rs Then sig_s = -Rs
                                                                                                                                M_calc = M_calc + (sig_b * A_b_i + sig_s * A_s_i) * (R_p - y) / 1000000#
                                                                                                                                Next i
                                                                                                                                If M_calc > maxM Then maxM = M_calc
                                                                                                                                End If
                                                                                                                                Next stepChi
                                                                                                                                CalcUltimateMoment = maxM
                                                                                                                            End Function
                                                                                                                            Private Sub CalcCrackedSectionState(ByVal D
                                                                                                                                pile As Double, ByVal D
                                                                                                                                eff As Double, ByVal d
                                                                                                                                in As Double,  ByVal As
                                                                                                                                eff As Double, ByVal Eb As Double, ByVal Es As Double,  ByVal N
                                                                                                                                N As Double, ByVal M
                                                                                                                                Nmm As Double,  ByRef x
                                                                                                                                c
                                                                                                                                out As Double, ByRef sigma
                                                                                                                                s
                                                                                                                                out As Double)
                                                                                                                                Dim nSlices As Integer: nSlices = 80
                                                                                                                                Dim dy As Double: dy = D_pile / nSlices
                                                                                                                                Dim R_p As Double: R_p = D_pile / 2#
                                                                                                                                Dim R_o As Double: R_o = D_eff / 2#
                                                                                                                                Dim R_i As Double: R_i = d_in / 2#
                                                                                                                                Dim k_prof As Double: k_prof = As_eff / (4# * Atn(1#) * (D_eff ^ 2 - d_in ^ 2) / 4#)
                                                                                                                                Dim Eb_red As Double: Eb_red = 0.35 * Eb
                                                                                                                                Dim x_low As Double: x_low = 0.01 * D_pile
                                                                                                                                Dim x_high As Double: x_high = 0.99 * D_pile
                                                                                                                                Dim x_c As Double, iter As Integer, i As Integer
                                                                                                                                Dim y As Double, b_pile As Double, b_out As Double, b_in As Double
                                                                                                                                Dim A_b_i As Double, A_s_i As Double, A_eq As Double
                                                                                                                                Dim S_red As Double, I_red As Double, M_x As Double
                                                                                                                                For iter = 1 To 40
                                                                                                                                    x_c = 0.5 * (x_low + x_high)
                                                                                                                                    S_red = 0#: I_red = 0#
                                                                                                                                    For i = 1 To nSlices
                                                                                                                                        y = (i - 0.5) * dy
                                                                                                                                        b_pile = 2# * Sqr(WorksheetFunction.Max(0#, R_p ^ 2 - (R_p - y) ^ 2))
                                                                                                                                        b_out = 2# * Sqr(WorksheetFunction.Max(0#, R_o ^ 2 - (R_p - y) ^ 2))
                                                                                                                                        b_in = 2# * Sqr(WorksheetFunction.Max(0#, R_i ^ 2 - (R_p - y) ^ 2))
                                                                                                                                        A_s_i = (b_out - b_in) * dy * k_prof
                                                                                                                                        A_b_i = IIf(y <= x_c, b_pile * dy - (b_out - b_in) * dy, 0#)
                                                                                                                                        A_eq = A_b_i + (Es / Eb_red) * A_s_i
                                                                                                                                        S_red = S_red + A_eq * (x_c - y)
                                                                                                                                        I_red = I_red + A_eq * ((x_c - y) ^ 2)
                                                                                                                                        Next i
                                                                                                                                        If N_N <= 1# Then
                                                                                                                                            If S_red < 0# Then x_low = x_c Else x_high = x_c
                                                                                                                                                Else
                                                                                                                                                M_x = M_Nmm - N_N * (R_p - x_c)
                                                                                                                                                If (S_red * M_x - N_N * I_red) < 0# Then x_low = x_c Else x_high = x_c
                                                                                                                                                End If
                                                                                                                                                Next iter
                                                                                                                                                x_c_out = x_c
                                                                                                                                                Dim y_bot As Double: y_bot = R_p + R_o
                                                                                                                                                If N_N <= 1# Then
                                                                                                                                                    sigma_s_out = (Es / Eb_red) * (M_Nmm / I_red) * (y_bot - x_c)
                                                                                                                                                    Else
                                                                                                                                                    sigma_s_out = (Es / Eb_red) * (N_N / S_red) * (y_bot - x_c)
                                                                                                                                                End If
                                                                                                                                            End Sub
' ------------------------------------------------------------------------------
' ЧАСТЬ 3. МАКРОС-ГЕНЕРАТОР ОФОРМЛЕННОГО РАСЧЕТНОГО ЛИСТА EXCEL
' ------------------------------------------------------------------------------
                                                                                                                                            Public Sub CreateAtlantCalculationSheet()
                                                                                                                                                Dim wb As Workbook: Set wb = ActiveWorkbook
                                                                                                                                                Dim ws As Worksheet
                                                                                                                                                Dim sheetName As String: sheetName = "Расчет_Сваи_Атлант"
                                                                                                                                                Application.DisplayAlerts = False
                                                                                                                                                On Error Resume Next
                                                                                                                                                wb.Worksheets(sheetName).Delete
                                                                                                                                                On Error GoTo 0
                                                                                                                                                Application.DisplayAlerts = True
                                                                                                                                                Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
                                                                                                                                                ws.Name = sheetName
                                                                                                                                                ws.Activate
                                                                                                                                                ActiveWindow.DisplayGridlines = True
                                                                                                                                                ws.Cells.Font.Name = "Calibri"
                                                                                                                                                ws.Cells.Font.Size = 10
                                                                                                                                                ws.Columns("A").ColumnWidth = 3
                                                                                                                                                ws.Columns("B").ColumnWidth = 38
                                                                                                                                                ws.Columns("C").ColumnWidth = 18
                                                                                                                                                ws.Columns("D").ColumnWidth = 14
                                                                                                                                                ws.Columns("E").ColumnWidth = 4
                                                                                                                                                ws.Columns("F").ColumnWidth = 22
                                                                                                                                                ws.Columns("G").ColumnWidth = 18
                                                                                                                                                ws.Columns("H").ColumnWidth = 4
                                                                                                                                                ws.Columns("I").ColumnWidth = 42
                                                                                                                                                ws.Columns("J").ColumnWidth = 20
                                                                                                                                                ws.Columns("K").ColumnWidth = 14
                                                                                                                                                With ws.Range("B2:K2")
                                                                                                                                                    .Merge
                                                                                                                                                    .Value = "РАСЧЕТ БУРОИНЪЕКЦИОННОЙ СВАИ СИСТЕМЫ «АТЛАНТ» (СТО 63317637-001-2019 / СП 24.13330 / СП 63.13330)"
                                                                                                                                                    .Font.Size = 13
                                                                                                                                                    .Font.Bold = True
                                                                                                                                                    .Font.Color = RGB(255, 255, 255)
                                                                                                                                                    .Interior.Color = RGB(31, 78, 120)
                                                                                                                                                    .HorizontalAlignment = xlCenter
                                                                                                                                                    .VerticalAlignment = xlCenter
                                                                                                                                                    .RowHeight = 30
                                                                                                                                                End With
                                                                                                                                                FormatSectionHeader ws.Range("B4:D4"), "1. ИСХОДНЫЕ ДАННЫЕ И НАГРУЗКИ"
                                                                                                                                                Dim inputs As Variant
                                                                                                                                                inputs = Array(  Array("Диаметр бурения / сваи D_скв", 300, "мм"),  Array("Марка винтовой штанги «Атлант»", "73х11", "-"),  Array("Класс инъекционного раствора / бетона", "B20", "-"),  Array("Коэф. условий работы бетона gamma_cb", 0.85, "-"),  Array("Расчетная продольная сила N (сжатие +)", 94, "кН"),  Array("Расчетный изгибающий момент M", 10, "кН*м"),  Array("Расчетная поперечная сила Q", 18, "кН"),  Array("Предельная ширина раскрытия трещин a_crc,ult", 0.3, "мм"),  Array("Глубина заложения нижнего конца сваи", 8, "м"),  Array("Грунт под нижним концом сваи (пята)", "Песок", "-"),  Array("Грунт у головы сваи (для расчета K)", "Суглинок", "-"),  Array("Коэф. пропорциональности K (0 = авто)", 0, "кН/м4"),  Array("Жесткая заделка головы в ростверк", False, "ЛОЖЬ/ИСТИНА"),  Array("Модуль деформации E слабого грунта", 10, "МПа"),  Array("Свободная длина сваи над грунтом l_св", 0, "м"),  Array("Постоянная конструкция (> 2 лет)", True, "ЛОЖЬ/ИСТИНА"),  Array("Глубина коррозии на сторону (п. 5.3.4 СТО)", 0, "мм"),  Array("Учет длительного действия нагрузки", True, "ЛОЖЬ/ИСТИНА")  )
                                                                                                                                                Dim r As Long, idx As Long
                                                                                                                                                r = 5
                                                                                                                                                For idx = LBound(inputs) To UBound(inputs)
                                                                                                                                                    ws.Cells(r, 2).Value = inputs(idx)(0)
                                                                                                                                                    ws.Cells(r, 3).Value = inputs(idx)(1)
                                                                                                                                                    ws.Cells(r, 4).Value = inputs(idx)(2)
                                                                                                                                                    ws.Cells(r, 3).Interior.Color = RGB(255, 251, 224)
                                                                                                                                                    ws.Cells(r, 3).Font.Bold = True
                                                                                                                                                    ws.Cells(r, 3).HorizontalAlignment = xlCenter
                                                                                                                                                    ws.Cells(r, 4).HorizontalAlignment = xlCenter
                                                                                                                                                    ws.Cells(r, 4).Font.Color = RGB(100, 100, 100)
                                                                                                                                                    ApplyThinBorders ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
                                                                                                                                                    ws.Rows(r).RowHeight = 20
                                                                                                                                                    r = r + 1
                                                                                                                                                    Next idx
                                                                                                                                                    AddDropDown ws.Range("C6"), "30х8,42х8,42х10,57х6,57х8,57х10,73х9,73х11,73х13,103х13,103х26"
                                                                                                                                                    AddDropDown ws.Range("C7"), "B15,B20,B25,B30"
                                                                                                                                                    AddDropDown ws.Range("C14"), "Гравий,Песок,Мелкий песок,Супесь,Суглинок,Глина,Скала"
                                                                                                                                                    AddDropDown ws.Range("C15"), "Гравий,Песок,Супесь,Суглинок,Глина,Торф"
                                                                                                                                                    AddDropDown ws.Range("C17"), "ИСТИНА,ЛОЖЬ"
                                                                                                                                                    AddDropDown ws.Range("C20"), "ИСТИНА,ЛОЖЬ"
                                                                                                                                                    AddDropDown ws.Range("C21"), "0,0.9,1.5,2.9"
                                                                                                                                                    AddDropDown ws.Range("C22"), "ИСТИНА,ЛОЖЬ"
                                                                                                                                                    FormatSectionHeader ws.Range("F4:G4"), "2. ГРУНТЫ ПО КОРНЮ СВАИ (lk)"
                                                                                                                                                    ws.Range("F5").Value = "Тип грунта (табл. 6.2 СТО)"
                                                                                                                                                    ws.Range("G5").Value = "Длина участка, м"
                                                                                                                                                    With ws.Range("F5:G5")
                                                                                                                                                        .Font.Bold = True
                                                                                                                                                        .Interior.Color = RGB(217, 225, 242)
                                                                                                                                                        .HorizontalAlignment = xlCenter
                                                                                                                                                        .RowHeight = 22
                                                                                                                                                    End With
                                                                                                                                                    ApplyThinBorders ws.Range("F5:G5")
                                                                                                                                                    Dim layers As Variant
                                                                                                                                                    layers = Array(  Array("Суглинок", 1.5),  Array("Песок", 2.5),  Array("Глина", 1#),  Array("", 0#),  Array("", 0#),  Array("", 0#)  )
                                                                                                                                                    For idx = LBound(layers) To UBound(layers)
                                                                                                                                                        r = 6 + idx
                                                                                                                                                        ws.Cells(r, 6).Value = layers(idx)(0)
                                                                                                                                                        ws.Cells(r, 7).Value = layers(idx)(1)
                                                                                                                                                        ws.Cells(r, 6).Interior.Color = RGB(255, 251, 224)
                                                                                                                                                        ws.Cells(r, 7).Interior.Color = RGB(255, 251, 224)
                                                                                                                                                        ws.Cells(r, 6).HorizontalAlignment = xlCenter
                                                                                                                                                        ws.Cells(r, 7).HorizontalAlignment = xlCenter
                                                                                                                                                        ws.Cells(r, 7).NumberFormat = "0.00"
                                                                                                                                                        AddDropDown ws.Cells(r, 6), "Гравий,Песок,Супесь,Суглинок,Глина,Скала"
                                                                                                                                                        ApplyThinBorders ws.Range(ws.Cells(r, 6), ws.Cells(r, 7))
                                                                                                                                                        ws.Rows(r).RowHeight = 20
                                                                                                                                                        Next idx
                                                                                                                                                        ws.Range("F12").Value = "Суммарная длина корня lk:"
                                                                                                                                                        ws.Range("F12").Font.Bold = True
                                                                                                                                                        ws.Range("G12").Formula = "=SUM(G6:G11)"
                                                                                                                                                        ws.Range("G12").Font.Bold = True
                                                                                                                                                        ws.Range("G12").HorizontalAlignment = xlCenter
                                                                                                                                                        ws.Range("G12").NumberFormat = "0.00 ""м"""
                                                                                                                                                        ws.Range("F12:G12").Interior.Color = RGB(237, 237, 237)
                                                                                                                                                        ApplyThinBorders ws.Range("F12:G12")
                                                                                                                                                        FormatSectionHeader ws.Range("I4:K4"), "3. РЕЗУЛЬТАТЫ ПРОВЕРОК И АВТОПОДБОР"
                                                                                                                                                        Dim results As Variant
                                                                                                                                                        results = Array(  Array("Рекомендуемая мин. штанга (автоподбор)", "=SelectAtlantRod(C5;C7;C9;C10;C11;F6:F11;G6:G11;C12;C14;C13;C18;C19;C20;C21;C8;C22)", "-", "@"),  Array("Коэф. использования прочности на изгиб K_пр", "=CheckAtlantStrength(C5;C6;C7;C9;C10;C18;C19;C21;C8;C22)", "<= 1,00", "0.000"),  Array("Коэф. использования на поперечную силу K_Q", "=CheckAtlantShearQ(C5;C6;C7;C9;C11;C21;C8)", "<= 1,00", "0.000"),  Array("Ширина раскрытия трещин a_crc", "=CalcAtlantCrackWidth(C5;C6;C7;C9;C10;C18;C19;C21;C22)", "мм", "0.000"),  Array("Несущая способность по грунту Fd (бок + пята)", "=CalcAtlantSoilLayeredFd(C5;C6;F6:F11;G6:G11;C14;C13;C20;FALSE)", "кН", "0.0"),  Array("Допускаемая осевая нагрузка на сваю Ap", "=CalcAtlantSoilLayeredFd(C5;C6;F6:F11;G6:G11;C14;C13;C20;TRUE)", "кН", "0.0"),  Array("Горизонтальное перемещение головы сваи u0", "=CalcAtlantHeadDeflection(C5;C6;C7;C11;C10;C13;C15;C16;C17;C19;C21)", "мм", "0.00")  )
                                                                                                                                                        r = 5
                                                                                                                                                        For idx = LBound(results) To UBound(results)
                                                                                                                                                            ws.Cells(r, 9).Value = results(idx)(0)
                                                                                                                                                            ws.Cells(r, 10).FormulaLocal = results(idx)(1)
                                                                                                                                                            ws.Cells(r, 11).Value = results(idx)(2)
                                                                                                                                                            ws.Cells(r, 10).Font.Bold = True
                                                                                                                                                            ws.Cells(r, 10).HorizontalAlignment = xlCenter
                                                                                                                                                            ws.Cells(r, 10).NumberFormat = results(idx)(3)
                                                                                                                                                            ws.Cells(r, 11).HorizontalAlignment = xlCenter
                                                                                                                                                            ws.Cells(r, 11).Font.Color = RGB(100, 100, 100)
                                                                                                                                                            If idx = 0 Then
                                                                                                                                                                ws.Cells(r, 10).Interior.Color = RGB(226, 239, 218)
                                                                                                                                                                Else
                                                                                                                                                                ws.Cells(r, 10).Interior.Color = RGB(242, 242, 242)
                                                                                                                                                            End If
                                                                                                                                                            ApplyThinBorders ws.Range(ws.Cells(r, 9), ws.Cells(r, 11))
                                                                                                                                                            ws.Rows(r).RowHeight = 22
                                                                                                                                                            r = r + 1
                                                                                                                                                            Next idx
                                                                                                                                                            FormatSectionHeader ws.Range("F14:K14"), "4. ПОДРОБНЫЙ РАСЧЕТНЫЙ ОТЧЕТ (ПРОМЕЖУТОЧНЫЕ ВЕЛИЧИНЫ)"
                                                                                                                                                            With ws.Range("F15:K22")
                                                                                                                                                                .Merge
                                                                                                                                                                .FormulaLocal = "=ReportAtlantPile(C5;C6;C7;C9;C10;C11;F6:F11;G6:G11;C14;C13;C15;C16;C17;C12;C18;C19;C20;C21;C8;C22)"
                                                                                                                                                                .WrapText = True
                                                                                                                                                                .Font.Name = "Consolas"
                                                                                                                                                                .Font.Size = 9.5
                                                                                                                                                                .HorizontalAlignment = xlLeft
                                                                                                                                                                .VerticalAlignment = xlTop
                                                                                                                                                                .Interior.Color = RGB(249, 250, 252)
                                                                                                                                                            End With
                                                                                                                                                            ApplyThinBorders ws.Range("F15:K22")
                                                                                                                                                            ws.Calculate
                                                                                                                                                            MsgBox "Расчетный лист «" & sheetName & "» успешно создан!", vbInformation, "Генератор шаблона Атлант"
                                                                                                                                                        End Sub
                                                                                                                                                        Private Sub FormatSectionHeader(ByVal rng As Range, ByVal titleText As String)
                                                                                                                                                            With rng
                                                                                                                                                                .Merge
                                                                                                                                                                .Value = titleText
                                                                                                                                                                .Font.Bold = True
                                                                                                                                                                .Font.Color = RGB(255, 255, 255)
                                                                                                                                                                .Interior.Color = RGB(47, 85, 151)
                                                                                                                                                                .HorizontalAlignment = xlLeft
                                                                                                                                                                .VerticalAlignment = xlCenter
                                                                                                                                                                .IndentLevel = 1
                                                                                                                                                                .RowHeight = 24
                                                                                                                                                            End With
                                                                                                                                                        End Sub
                                                                                                                                                        Private Sub ApplyThinBorders(ByVal rng As Range)
                                                                                                                                                            Dim b As Variant
                                                                                                                                                            For Each b In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
                                                                                                                                                                With rng.Borders(b)
                                                                                                                                                                    .LineStyle = xlContinuous
                                                                                                                                                                    .Weight = xlThin
                                                                                                                                                                    .Color = RGB(180, 180, 180)
                                                                                                                                                                End With
                                                                                                                                                                Next b
                                                                                                                                                            End Sub
                                                                                                                                                            Private Sub AddDropDown(ByVal rng As Range, ByVal listItems As String)
                                                                                                                                                                With rng.Validation
                                                                                                                                                                    .Delete
                                                                                                                                                                    .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=listItems
                                                                                                                                                                    .IgnoreBlank = True
                                                                                                                                                                    .InCellDropdown = True
                                                                                                                                                                End With
                                                                                                                                                            End Sub
