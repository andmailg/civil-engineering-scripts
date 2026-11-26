Attribute VB_Name = "modAtlantSTO"
Option Explicit

' ==============================================================================
' МОДУЛЬ «АТЛАНТ-СТО»: расчеты и контроль по СТО 63317637-001-2019
'   п. 5.3.4   – коррозия штанг;          п. 6.3   – параметры анкерного крепления
'   п. 6.4     – Am, Fd, Ap;              п. 7.4, 8.9 – расход раствора
'   разд. 10   – испытания (табл. 10.1–10.4, критерии стабилизации, решения 10.8)
' Отдельный модуль, с modAtlantPileComplete не связан (можно держать оба).
' Все функции – UDF Excel (префикс Atlant...). Макрос: CreateAtlantAnchorSheet.
' ==============================================================================

Private Const PI As Double = 3.14159265358979

' ------------------------------------------------------------------------------
' СПРАВОЧНИКИ (табл. 5.1, 6.2)
' ------------------------------------------------------------------------------

Private Function RodRow(ByVal nm As String, ByRef Dout As Double, ByRef Din As Double, _
                        ByRef Area As Double, ByRef Ns As Double, ByRef Rup As Double, _
                        ByRef Mass As Double) As Boolean
    Dim k As String, pos As Long, dd As Double, wall As Double
    k = LCase(Trim(nm))
    k = Replace(k, "x", ChrW(1093))
    k = Replace(k, "*", ChrW(1093))
    pos = InStr(k, ChrW(1093))
    If pos < 2 Then Exit Function
    dd = Val(Left$(k, pos - 1))
    wall = Val(Mid$(k, pos + 1))
    Select Case CLng(dd * 100# + wall)
        Case 3008: Ns = 260: Rup = 326: Mass = 4.3
        Case 4208: Ns = 470: Rup = 590: Mass = 6.7
        Case 4210: Ns = 553: Rup = 694: Mass = 7.8
        Case 5706: Ns = 576: Rup = 759: Mass = 7.5
        Case 5708: Ns = 727: Rup = 973: Mass = 9.6
        Case 5710: Ns = 856: Rup = 1166: Mass = 11.6
        Case 7309: Ns = 1050: Rup = 1430: Mass = 14.2
        Case 7311: Ns = 1285: Rup = 1692: Mass = 16.8
        Case 7313: Ns = 1445: Rup = 1800: Mass = 19.2
        Case 10313: Ns = 1800: Rup = 2270: Mass = 28.8
        Case 10326: Ns = 2670: Rup = 3660: Mass = 49.4
        Case Else: Exit Function
    End Select
    Dout = dd
    Din = dd - 2# * wall
    Area = PI * (Dout ^ 2 - Din ^ 2) / 4#
    RodRow = True
End Function

' Несущая способность тяги по материалу с учетом коррозии (мм на сторону): As_eff, кН
Private Function EffNs(ByVal rod As String, ByVal corr As Double, ByRef Ns As Double) As Boolean
    Dim Dout As Double, Din As Double, Area As Double, Nn As Double, Rup As Double, Mass As Double
    If Not RodRow(rod, Dout, Din, Area, Nn, Rup, Mass) Then Exit Function
    Dim De As Double: De = Dout - 2# * corr
    If De <= Din Then Exit Function
    Ns = Nn * (De ^ 2 - Din ^ 2) / (Dout ^ 2 - Din ^ 2)
    EffNs = True
End Function

' Порядок проверок важен («супесь», «мелкий песок» содержат «пес»; «суглинок» содержит «глин»)
Private Function SoilCode(ByVal s As String) As Long
    Dim k As String
    k = LCase(Trim(s))
    If k = "" Then
        SoilCode = 0
    ElseIf InStr(k, "скал") > 0 Then
        SoilCode = 5
    ElseIf InStr(k, "грав") > 0 Or InStr(k, "щеб") > 0 Or InStr(k, "галь") > 0 Then
        SoilCode = 1
    ElseIf InStr(k, "супес") > 0 Or InStr(k, "суглин") > 0 Then
        SoilCode = 3
    ElseIf InStr(k, "глин") > 0 Then
        SoilCode = 4
    ElseIf InStr(k, "пес") > 0 Then
        SoilCode = 2
    Else
        SoilCode = 0
    End If
End Function

' Табл. 6.2: kd и q_sk (кПа)
Private Function SideProps(ByVal s As String, ByRef kd As Double, ByRef qsk As Double) As Boolean
    Select Case SoilCode(s)
        Case 1: kd = 2#: qsk = 200#
        Case 2: kd = 1.5: qsk = 150#
        Case 3: kd = 1.4: qsk = 100#
        Case 4: kd = 1.3: qsk = 100#
        Case 5: kd = 1#: qsk = 250#
        Case Else: Exit Function
    End Select
    SideProps = True
End Function

Private Function TruthV(ByVal v As Variant, ByVal dflt As Boolean) As Boolean
    On Error GoTo Fail
    If IsObject(v) Then v = v.Value2
    If IsError(v) Then TruthV = dflt: Exit Function
    Select Case VarType(v)
        Case vbBoolean
            TruthV = v
        Case vbString
            Select Case LCase(Trim(CStr(v)))
                Case "да", "истина", "true", "yes", "1": TruthV = True
                Case "нет", "ложь", "false", "no", "0": TruthV = False
                Case Else: TruthV = dflt
            End Select
        Case vbEmpty, vbNull
            TruthV = dflt
        Case Else
            TruthV = (CDbl(v) <> 0#)
    End Select
    Exit Function
Fail:
    TruthV = dflt
End Function

Private Function Ceil(ByVal x As Double) As Double
    Ceil = -Int(-x)
End Function

' ------------------------------------------------------------------------------
' 1. ШТАНГИ, КОРРОЗИЯ, НЕСУЩАЯ СПОСОБНОСТЬ (табл. 5.1, п. 5.3.4, п. 6.4)
' ------------------------------------------------------------------------------

' Свойство штанги: "Dout","Din","Area","As","Rup","Mass"
Public Function AtlantRod(ByVal rod As String, ByVal prop As String) As Variant
    Dim Dout As Double, Din As Double, Area As Double, Ns As Double, Rup As Double, Mass As Double
    If Not RodRow(rod, Dout, Din, Area, Ns, Rup, Mass) Then AtlantRod = "Ошибка: неизвестная штанга": Exit Function
    Select Case LCase(Trim(prop))
        Case "dout": AtlantRod = Dout
        Case "din": AtlantRod = Din
        Case "area": AtlantRod = Round(Area, 1)
        Case "as": AtlantRod = Ns
        Case "rup": AtlantRod = Rup
        Case "mass": AtlantRod = Mass
        Case Else: AtlantRod = "Ошибка: свойство Dout/Din/Area/As/Rup/Mass"
    End Select
End Function

' Глубина коррозии за 60 лет без доп. защиты (п. 5.3.4), мм.
' Принимает 0..3 или текст: «Нет», «Неагрессивные», «Среднеагрессивные», «Агрессивные».
Public Function AtlantCorrosionDepth(ByVal aggr As Variant) As Variant
    On Error GoTo Fail
    If IsObject(aggr) Then aggr = aggr.Value2
    Dim k As String
    If VarType(aggr) <> vbString Then
        Select Case CLng(aggr)
            Case 0: AtlantCorrosionDepth = 0#
            Case 1: AtlantCorrosionDepth = 0.9
            Case 2: AtlantCorrosionDepth = 1.5
            Case 3: AtlantCorrosionDepth = 2.9
            Case Else: GoTo Fail
        End Select
        Exit Function
    End If
    k = LCase(Trim(CStr(aggr)))
    If k = "" Or Left$(k, 3) = "нет" Then
        AtlantCorrosionDepth = 0#
    ElseIf InStr(k, "неагр") > 0 Or InStr(k, "не агр") > 0 Then
        AtlantCorrosionDepth = 0.9
    ElseIf InStr(k, "средн") > 0 Then
        AtlantCorrosionDepth = 1.5
    ElseIf InStr(k, "агр") > 0 Then
        AtlantCorrosionDepth = 2.9
    Else
        GoTo Fail
    End If
    Exit Function
Fail:
    AtlantCorrosionDepth = "Ошибка: степень агрессивности"
End Function

' Am = gamma_c * As, gamma_c = 0,95 (формула 1), с учетом коррозии corr_mm
Public Function AtlantAm(ByVal rod As String, Optional ByVal corr_mm As Double = 0#) As Variant
    Dim Ns As Double
    If Not EffNs(rod, corr_mm, Ns) Then AtlantAm = "Ошибка: штанга/коррозия": Exit Function
    AtlantAm = Round(0.95 * Ns, 1)
End Function

' Fd = pi * D * lk * qsk, D = d_скв * kd (формулы 2, 3), послойно, кН
Public Function AtlantFd(ByVal D_bore_mm As Double, ByVal Soils As Range, ByVal Lens As Range) As Variant
    On Error GoTo Fail
    If Soils.Count <> Lens.Count Then AtlantFd = "Ошибка: диапазоны разной длины": Exit Function
    Dim i As Long, s As String, L As Double, kd As Double, q As Double, tot As Double
    For i = 1 To Soils.Count
        s = Trim(CStr(Soils.Cells(i).Value))
        L = Val(Replace(CStr(Lens.Cells(i).Value), ",", "."))
        If s <> "" And L > 0# Then
            If Not SideProps(s, kd, q) Then AtlantFd = "Ошибка: грунт «" & s & "» отсутствует в табл. 6.2": Exit Function
            tot = tot + PI * (D_bore_mm / 1000# * kd) * L * q
        End If
    Next i
    AtlantFd = Round(tot, 1)
    Exit Function
Fail:
    AtlantFd = "Ошибка расчета Fd"
End Function

' Допускаемая нагрузка Ap = min(Am/1,5 ; Fd/gamma_k) (формула 4); gamma_k = 1,5 / 1,75 (постоянный)
Public Function AtlantAp(ByVal rod As String, ByVal D_bore_mm As Double, _
                         ByVal Soils As Range, ByVal Lens As Range, _
                         Optional ByVal IsPermanent As Variant = True, _
                         Optional ByVal corr_mm As Double = 0#) As Variant
    Dim Am As Variant, Fd As Variant, gk As Double
    Am = AtlantAm(rod, corr_mm)
    If VarType(Am) = vbString Then AtlantAp = Am: Exit Function
    Fd = AtlantFd(D_bore_mm, Soils, Lens)
    If VarType(Fd) = vbString Then AtlantAp = Fd: Exit Function
    gk = IIf(TruthV(IsPermanent, True), 1.75, 1.5)
    If Am / 1.5 < Fd / gk Then AtlantAp = Round(Am / 1.5, 1) Else AtlantAp = Round(Fd / gk, 1)
End Function

' Что определяет несущую способность: «тяга» или «грунт»
Public Function AtlantApGoverning(ByVal rod As String, ByVal D_bore_mm As Double, _
                                  ByVal Soils As Range, ByVal Lens As Range, _
                                  Optional ByVal IsPermanent As Variant = True, _
                                  Optional ByVal corr_mm As Double = 0#) As Variant
    Dim Am As Variant, Fd As Variant, gk As Double
    Am = AtlantAm(rod, corr_mm)
    If VarType(Am) = vbString Then AtlantApGoverning = Am: Exit Function
    Fd = AtlantFd(D_bore_mm, Soils, Lens)
    If VarType(Fd) = vbString Then AtlantApGoverning = Fd: Exit Function
    gk = IIf(TruthV(IsPermanent, True), 1.75, 1.5)
    If Am / 1.5 < Fd / gk Then AtlantApGoverning = "тяга" Else AtlantApGoverning = "грунт"
End Function

' Требуемая длина корня в одном грунте: lk = gamma_k * Ap / (pi * d * kd * qsk), м
Public Function AtlantRootLength(ByVal Ap_kN As Double, ByVal D_bore_mm As Double, _
                                 ByVal Soil As String, Optional ByVal IsPermanent As Variant = True) As Variant
    Dim kd As Double, q As Double, gk As Double
    If Not SideProps(Soil, kd, q) Then AtlantRootLength = "Ошибка: грунт не найден в табл. 6.2": Exit Function
    gk = IIf(TruthV(IsPermanent, True), 1.75, 1.5)
    AtlantRootLength = Round(gk * Ap_kN / (PI * (D_bore_mm / 1000# * kd) * q), 2)
End Function

' Минимальная штанга по прочности тяги: Am/1,5 >= Ap
Public Function AtlantPickRod(ByVal Ap_kN As Double, Optional ByVal corr_mm As Double = 0#) As Variant
    Dim rods As Variant, i As Long, Ns As Double
    rods = Array("30х8", "42х8", "42х10", "57х6", "57х8", "57х10", "73х9", "73х11", "73х13", "103х13", "103х26")
    For i = LBound(rods) To UBound(rods)
        If EffNs(CStr(rods(i)), corr_mm, Ns) Then
            If 0.95 * Ns / 1.5 >= Ap_kN Then AtlantPickRod = rods(i): Exit Function
        End If
    Next i
    AtlantPickRod = "Не подобрано (> 103х26)"
End Function

' ------------------------------------------------------------------------------
' 2. ИСПЫТАНИЯ (разд. 10)
' ------------------------------------------------------------------------------

' Испытательная нагрузка, кН. kind: «пробные», «контрольные», «приемочные», «приемочные повышенной».
' Для пробных при заданной штанге проверяется условие (5): 1,75*Ap <= 0,95*As.
Public Function AtlantTestLoad(ByVal kind As String, ByVal Ap_kN As Double, Optional ByVal rod As String = "") As Variant
    Dim k As String: k = LCase(Trim(kind))
    If InStr(k, "проб") > 0 Then
        If rod <> "" Then
            Dim Ns As Double
            If Not EffNs(rod, 0#, Ns) Then AtlantTestLoad = "Ошибка: штанга": Exit Function
            If 1.75 * Ap_kN > 0.95 * Ns Then
                AtlantTestLoad = "Не выполняется (5): 1,75Ap > 0,95As – увеличить сечение тяги или уменьшить корень"
                Exit Function
            End If
        End If
        AtlantTestLoad = Round(1.75 * Ap_kN, 1)
    ElseIf InStr(k, "контр") > 0 Then
        AtlantTestLoad = Round(1.5 * Ap_kN, 1)
    ElseIf InStr(k, "прием") > 0 Then
        If InStr(k, "повыш") > 0 Then AtlantTestLoad = Round(1.5 * Ap_kN, 1) Else AtlantTestLoad = Round(1.25 * Ap_kN, 1)
    Else
        AtlantTestLoad = "Ошибка: вид испытаний"
    End If
End Function

' Количество испытаний.
'  анкеры: пробные – не менее 3 на ярус (10.3.2); контрольные – не менее 10% (10.5.2);
'          приемочные – все остальные (10.6.1);
'  нагели: пробные – не менее 5 на каждый вид грунта (10.10.2); контрольные – каждый 20-й (10.10.4).
Public Function AtlantTestCount(ByVal kind As String, ByVal Ntotal As Double, _
                                Optional ByVal Tiers As Double = 1, _
                                Optional ByVal SoilKinds As Double = 1) As Variant
    Dim k As String: k = LCase(Trim(kind))
    Dim nProbe As Double, nCtrl As Double
    If InStr(k, "нагел") > 0 Then
        If InStr(k, "проб") > 0 Then
            AtlantTestCount = 5# * SoilKinds
        ElseIf InStr(k, "контр") > 0 Then
            AtlantTestCount = Ceil(Ntotal / 20#)
        Else
            AtlantTestCount = "Ошибка: для нагелей – пробные/контрольные"
        End If
        Exit Function
    End If
    nProbe = 3# * Tiers
    nCtrl = Ceil(0.1 * Ntotal)
    If InStr(k, "проб") > 0 Then
        AtlantTestCount = nProbe
    ElseIf InStr(k, "контр") > 0 Then
        AtlantTestCount = nCtrl
    ElseIf InStr(k, "прием") > 0 Then
        AtlantTestCount = IIf(Ntotal - nProbe - nCtrl > 0#, Ntotal - nProbe - nCtrl, 0#)
    Else
        AtlantTestCount = "Ошибка: вид испытаний"
    End If
End Function

' Критерий стабилизации: приращение перемещения за последние N мин не более X мм.
'  пробные: 0,1 мм за 60 мин (120 – IL>0,5);  контрольные: 0,05 за 30 (60);  приемочные: 0,03 за 20 (40).
' s_start_mm – отсчет в начале окна, s_end_mm – в конце; SoftSoil = Да при IL > 0,5.
Public Function AtlantStabilization(ByVal kind As String, ByVal s_start_mm As Double, _
                                    ByVal s_end_mm As Double, Optional ByVal SoftSoil As Variant = False) As Variant
    Dim k As String, lim As Double, win As Double, soft As Boolean
    k = LCase(Trim(kind)): soft = TruthV(SoftSoil, False)
    If InStr(k, "проб") > 0 Then
        lim = 0.1: win = IIf(soft, 120#, 60#)
    ElseIf InStr(k, "контр") > 0 Then
        lim = 0.05: win = IIf(soft, 60#, 30#)
    ElseIf InStr(k, "прием") > 0 Then
        lim = 0.03: win = IIf(soft, 40#, 20#)
    Else
        AtlantStabilization = "Ошибка: вид испытаний": Exit Function
    End If
    Dim d As Double: d = Abs(s_end_mm - s_start_mm)
    If d <= lim Then
        AtlantStabilization = "Стабилизация достигнута: " & Format(d, "0.000") & " мм за " & win & " мин (<= " & lim & ")"
    Else
        AtlantStabilization = "НЕТ стабилизации: " & Format(d, "0.000") & " мм за " & win & " мин (> " & lim & ")"
    End If
End Function

' Усилие закрепления при отказе анкера (п. 10.8.3).
'  FailLoad – нагрузка отказа, PrevStage – предыдущая ступень, Ab – усилие блокировки, Ap – расчетная.
Public Function AtlantLockLoad(ByVal FailLoad As Double, ByVal PrevStage As Double, _
                               ByVal Ab As Double, ByVal Ap As Double) As Variant
    If FailLoad <= 1.2 * Ab Then
        AtlantLockLoad = PrevStage
    ElseIf FailLoad <= 1.5 * Ap Then
        AtlantLockLoad = Ab
    Else
        AtlantLockLoad = "Отказа в пределах 1,5Ap нет – закрепление при Ab"
    End If
End Function

' Условие (12): 1,5*Ap0/a <= (Af1 + Af0 + Af2)/L1 – можно не усиливать крепь при отказе анкера №0.
Public Function AtlantNeighborCheck(ByVal Ap0 As Double, ByVal a As Double, ByVal Af0 As Double, _
                                    ByVal Af1 As Double, ByVal Af2 As Double, ByVal L1 As Double) As Variant
    If a <= 0# Or L1 <= 0# Then AtlantNeighborCheck = "Ошибка: a и L1 > 0": Exit Function
    Dim lhs As Double, rhs As Double
    lhs = 1.5 * Ap0 / a: rhs = (Af1 + Af0 + Af2) / L1
    AtlantNeighborCheck = IIf(lhs <= rhs, "Усиление не требуется: ", "Усиление требуется: ") & _
                          Format(lhs, "0.0") & " " & IIf(lhs <= rhs, "<=", ">") & " " & Format(rhs, "0.0") & " кН/м"
End Function

' То же для группы до 6 соседних анкеров (10.8.6): Af – диапазон фактических несущих способностей соседей
Public Function AtlantNeighborCheckN(ByVal Ap0 As Double, ByVal a As Double, ByVal Af0 As Double, _
                                     ByVal AfNeighbors As Range, ByVal Ltot As Double) As Variant
    If a <= 0# Or Ltot <= 0# Then AtlantNeighborCheckN = "Ошибка: a и L > 0": Exit Function
    If AfNeighbors.Count > 6 Then AtlantNeighborCheckN = "Ошибка: не более 6 соседних анкеров": Exit Function
    Dim i As Long, sm As Double, lhs As Double, rhs As Double
    sm = Af0
    For i = 1 To AfNeighbors.Count
        sm = sm + Val(Replace(CStr(AfNeighbors.Cells(i).Value), ",", "."))
    Next i
    lhs = 1.5 * Ap0 / a: rhs = sm / Ltot
    AtlantNeighborCheckN = IIf(lhs <= rhs, "Усиление не требуется: ", "Усиление требуется: ") & _
                           Format(lhs, "0.0") & " " & IIf(lhs <= rhs, "<=", ">") & " " & Format(rhs, "0.0") & " кН/м"
End Function

' Давление в маслостанции, МПа: p = F / A_поршня (F, кН; A, см2)
Public Function AtlantJackPressure(ByVal F_kN As Double, ByVal PistonArea_cm2 As Double) As Variant
    If PistonArea_cm2 <= 0# Then AtlantJackPressure = "Ошибка: площадь поршня": Exit Function
    AtlantJackPressure = Round(10# * F_kN / PistonArea_cm2, 2)
End Function

' ------------------------------------------------------------------------------
' 3. РАСТВОР (п. 7.3.7, 7.4.5, 8.9, 8.10)
' ------------------------------------------------------------------------------

' Расход инъекционного раствора, л на 1 п.м.
'  «Атлант»: 1,2 * теор. объем по диаметру долота, но не менее 50 л/п.м (7.4.5);
'  «AtlantJET»: 120..200 л/п.м (8.9) – ReturnMax=ЛОЖЬ даёт 120, ИСТИНА – 200.
Public Function AtlantGroutPerM(ByVal D_mm As Double, ByVal tech As String, _
                                Optional ByVal ReturnMax As Variant = False) As Variant
    Dim Vth As Double: Vth = PI * (D_mm / 1000#) ^ 2 / 4# * 1000#
    If InStr(LCase(tech), "jet") > 0 Then
        AtlantGroutPerM = IIf(TruthV(ReturnMax, False), 200#, 120#)
    Else
        AtlantGroutPerM = Round(IIf(1.2 * Vth > 50#, 1.2 * Vth, 50#), 1)
    End If
End Function

' Масса цемента в 1 л раствора, кг, при В/Ц (плотность цемента rho, кг/л; по умолчанию 3,1)
Public Function AtlantCementPerLitre(ByVal WC As Double, Optional ByVal rho As Double = 3.1) As Variant
    If WC <= 0# Then AtlantCementPerLitre = "Ошибка: В/Ц": Exit Function
    AtlantCementPerLitre = Round(1# / (1# / rho + WC), 3)
End Function

' Цемент (кг) и вода (л) на V литров раствора: возвращает «цемент; вода»
Public Function AtlantBatch(ByVal V_l As Double, ByVal WC As Double, Optional ByVal rho As Double = 3.1) As Variant
    If WC <= 0# Then AtlantBatch = "Ошибка: В/Ц": Exit Function
    Dim c As Double: c = V_l / (1# / rho + WC)
    AtlantBatch = Format(c, "0.0") & " кг цемента; " & Format(c * WC, "0.0") & " л воды"
End Function

' ------------------------------------------------------------------------------
' 4. ГЕОМЕТРИЯ АНКЕРНОГО КРЕПЛЕНИЯ КОТЛОВАНА (п. 6.1.2, 6.3.1, 6.3.2, табл. 6.1)
' ------------------------------------------------------------------------------

' Рекомендуемое число ярусов (табл. 6.1)
Public Function AtlantTiers(ByVal Hk_m As Double) As Variant
    If Hk_m < 4# Then
        AtlantTiers = "Глубина < 4 м – вне табл. 6.1"
    ElseIf Hk_m <= 10# Then
        AtlantTiers = "1-3"
    ElseIf Hk_m <= 15# Then
        AtlantTiers = "2-4"
    ElseIf Hk_m <= 20# Then
        AtlantTiers = "3-6"
    Else
        AtlantTiers = "> 4"
    End If
End Function

' Радиус зоны влияния: 5*Hk, но не более 2*L (п. 6.1.2), м
Public Function AtlantInfluenceRadius(ByVal Hk_m As Double, ByVal Lhoriz_m As Double) As Variant
    AtlantInfluenceRadius = Round(IIf(5# * Hk_m < 2# * Lhoriz_m, 5# * Hk_m, 2# * Lhoriz_m), 1)
End Function

' Проверка параметров по рекомендациям 6.3.1–6.3.2. Возвращает «Соответствует» или перечень замечаний.
'  HeadDepth_m – глубина оголовка от поверхности, Lfree_m – условная свободная длина,
'  FoundationBase_m – глубина подошвы существующих фундаментов (0 – нет),
'  RootSpacing_m – расстояние между корнями (0 – не проверять).
Public Function AtlantGeometryCheck(ByVal Angle_deg As Double, ByVal Step_m As Double, _
                                    ByVal Lroot_m As Double, ByVal Ltotal_m As Double, _
                                    ByVal Hk_m As Double, ByVal HeadDepth_m As Double, _
                                    ByVal Lfree_m As Double, _
                                    Optional ByVal FoundationBase_m As Double = 0#, _
                                    Optional ByVal D_bore_mm As Double = 0#, _
                                    Optional ByVal RootSpacing_m As Double = 0#) As Variant
    Dim s As String
    If Angle_deg < 10# Then s = s & "угол < 10° (трудно удержать раствор); "
    If Angle_deg > 35# Then s = s & "угол > 35° (растет вертикальная составляющая); "
    If Step_m < 1# Or Step_m > 3.2 Then s = s & "шаг вне 1,0–3,2 м; "
    If Lroot_m < 4# Or Lroot_m > 15# Then s = s & "корень вне 4–15 м; "
    If Hk_m > 0# Then
        If Ltotal_m < 0.5 * Hk_m Or Ltotal_m > 1.5 * Hk_m Then s = s & "длина анкера вне (0,5–1,5)*Hk; "
    End If
    Dim zRoot As Double: zRoot = HeadDepth_m + Lfree_m * Sin(Angle_deg * PI / 180#)
    If zRoot < 4# Then s = s & "начало корня на глубине " & Format(zRoot, "0.0") & " м < 4 м; "
    If FoundationBase_m > 0# Then
        If zRoot < FoundationBase_m + 2# Then s = s & "начало корня менее 2 м ниже подошвы фундаментов; "
    End If
    If RootSpacing_m > 0# And D_bore_mm > 0# Then
        Dim sMin As Double: sMin = 5# * D_bore_mm / 1000#
        If sMin < 0.8 Then sMin = 0.8
        If RootSpacing_m < sMin Then s = s & "расстояние между корнями < " & Format(sMin, "0.00") & " м; "
    End If
    If s = "" Then AtlantGeometryCheck = "Соответствует 6.3.1–6.3.2" Else AtlantGeometryCheck = s
End Function

' ------------------------------------------------------------------------------
' 5. ЛИСТ «АНКЕР_АТЛАНТ»: расчет Ap + программы испытаний
' ------------------------------------------------------------------------------

Public Sub CreateAtlantAnchorSheet()
    Dim wb As Workbook: Set wb = ActiveWorkbook
    Dim ws As Worksheet, nm As String: nm = "Анкер_Атлант"
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(nm).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    ws.Activate
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 46
    ws.Columns("C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 12
    ws.Columns("E").ColumnWidth = 3
    ws.Columns("F").ColumnWidth = 24
    ws.Columns("G").ColumnWidth = 16
    ws.Columns("H").ColumnWidth = 3
    ws.Columns("I").ColumnWidth = 46
    ws.Columns("J").ColumnWidth = 22
    ws.Columns("K").ColumnWidth = 12
    ws.Columns("M:O").ColumnWidth = 18

    With ws.Range("B2:K2")
        .Merge
        .Value = "ГРУНТОВЫЙ АНКЕР «АТЛАНТ»: НЕСУЩАЯ СПОСОБНОСТЬ И ПРОГРАММЫ ИСПЫТАНИЙ (СТО 63317637-001-2019)"
        .Font.Size = 13: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .RowHeight = 30
    End With

    ' списки (M:O)
    PutCol ws, "M", Array("Штанги", "30х8", "42х8", "42х10", "57х6", "57х8", "57х10", "73х9", "73х11", "73х13", "103х13", "103х26")
    PutCol ws, "N", Array("Да/Нет", "Да", "Нет")
    PutCol ws, "O", Array("Грунт", "Гравий", "Песок", "Супесь", "Суглинок", "Глина", "Скала")
    ws.Range("M3").Value = "Справочники (для списков)"
    ws.Range("M3:O15").Font.Color = RGB(120, 120, 120)
    ws.Range("M4:O4").Font.Bold = True
    ws.Range("M20").Value = "Коррозия"
    ws.Range("M21").Value = "Нет"
    ws.Range("M22").Value = "Неагрессивные"
    ws.Range("M23").Value = "Среднеагрессивные"
    ws.Range("M24").Value = "Агрессивные"
    ws.Range("M20:M24").Font.Color = RGB(120, 120, 120)

    Header ws.Range("B4:D4"), "1. ИСХОДНЫЕ ДАННЫЕ"
    Dim inp As Variant
    inp = Array( _
        Array("Штанга «Атлант»", "73х11", "-"), _
        Array("Диаметр скважины / долота", 150, "мм"), _
        Array("Постоянный анкер (> 2 лет)", "Да", "Да/Нет"), _
        Array("Агрессивность грунтов (коррозия без доп. защиты)", "Нет", "-"), _
        Array("Расчетная нагрузка на анкер Ap", 400, "кН"), _
        Array("Количество анкеров всего", 120, "шт"), _
        Array("Количество ярусов", 3, "шт"), _
        Array("Корень в связных грунтах (глины, суглинки, супеси)", "Да", "Да/Нет"), _
        Array("Сооружение повышенной ответственности", "Нет", "Да/Нет"), _
        Array("Площадь поршня домкрата", 100, "см2"), _
        Array("Усилие блокировки Ab", 100, "кН"))
    Dim r As Long, i As Long
    r = 5
    For i = LBound(inp) To UBound(inp)
        ws.Cells(r, 2).Value = inp(i)(0)
        ws.Cells(r, 3).Value = inp(i)(1)
        ws.Cells(r, 4).Value = inp(i)(2)
        ws.Cells(r, 3).Interior.Color = RGB(255, 251, 224)
        ws.Cells(r, 3).Font.Bold = True
        ws.Cells(r, 3).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).Font.Color = RGB(100, 100, 100)
        Borders ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
        ws.Rows(r).RowHeight = 20
        r = r + 1
    Next i
    ' C5 штанга, C6 D, C7 пост., C8 коррозия, C9 Ap, C10 N, C11 ярусы, C12 связные, C13 повыш., C14 площадь, C15 Ab
    DropDown ws.Range("C5"), "=$M$5:$M$15"
    DropDown ws.Range("C7"), "=$N$5:$N$6"
    DropDown ws.Range("C8"), "=$M$21:$M$24"
    DropDown ws.Range("C12"), "=$N$5:$N$6"
    DropDown ws.Range("C13"), "=$N$5:$N$6"

    Header ws.Range("F4:G4"), "2. ГРУНТЫ ПО КОРНЮ (табл. 6.2)"
    ws.Range("F5").Value = "Грунт": ws.Range("G5").Value = "Длина, м"
    With ws.Range("F5:G5")
        .Font.Bold = True: .Interior.Color = RGB(217, 225, 242): .HorizontalAlignment = xlCenter
    End With
    Borders ws.Range("F5:G5")
    Dim lay As Variant
    lay = Array(Array("Суглинок", 3#), Array("Песок", 6#), Array("", 0#), Array("", 0#), Array("", 0#), Array("", 0#))
    For i = 0 To 5
        r = 6 + i
        ws.Cells(r, 6).Value = lay(i)(0)
        ws.Cells(r, 7).Value = lay(i)(1)
        ws.Range(ws.Cells(r, 6), ws.Cells(r, 7)).Interior.Color = RGB(255, 251, 224)
        ws.Range(ws.Cells(r, 6), ws.Cells(r, 7)).HorizontalAlignment = xlCenter
        DropDown ws.Cells(r, 6), "=$O$5:$O$10"
        Borders ws.Range(ws.Cells(r, 6), ws.Cells(r, 7))
    Next i
    ws.Range("F12").Value = "Длина корня lk:"
    ws.Range("G12").Formula = "=SUM(G6:G11)"
    ws.Range("F12:G12").Font.Bold = True
    ws.Range("F12:G12").Interior.Color = RGB(237, 237, 237)
    ws.Range("G12").HorizontalAlignment = xlCenter
    Borders ws.Range("F12:G12")

    Header ws.Range("I4:K4"), "3. РЕЗУЛЬТАТЫ"
    Dim res As Variant
    res = Array( _
        Array("Глубина коррозии (п. 5.3.4)", "=AtlantCorrosionDepth(C8)", "мм", "0.0"), _
        Array("Am = 0,95*As с учетом коррозии (1)", "=AtlantAm(C5,J5)", "кН", "0.0"), _
        Array("Fd по грунту, послойно (2),(3)", "=AtlantFd(C6,F6:F11,G6:G11)", "кН", "0.0"), _
        Array("Допускаемая нагрузка Ap,доп (4)", "=AtlantAp(C5,C6,F6:F11,G6:G11,C7,J5)", "кН", "0.0"), _
        Array("Определяет", "=AtlantApGoverning(C5,C6,F6:F11,G6:G11,C7,J5)", "-", "General"), _
        Array("Проверка Ap <= Ap,доп", "=IF(ISNUMBER(J8),IF(C9<=J8,""ВЫПОЛНЯЕТСЯ"",""НЕ ВЫПОЛНЯЕТСЯ""),J8)", "-", "General"), _
        Array("Мин. штанга по прочности тяги для Ap", "=AtlantPickRod(C9,J5)", "-", "General"), _
        Array("Пробные: Au,max (5)", "=AtlantTestLoad(""пробные"",C9,C5)", "кН", "0.0"), _
        Array("Контрольные: 1,5*Ap", "=AtlantTestLoad(""контрольные"",C9)", "кН", "0.0"), _
        Array("Приемочные: 1,25*Ap (1,5*Ap повышенной)", "=IF(C13=""Да"",AtlantTestLoad(""приемочные повышенной"",C9),AtlantTestLoad(""приемочные"",C9))", "кН", "0.0"), _
        Array("Кол-во пробных / контрольных / приемочных", "=AtlantTestCount(""пробные"",C10,C11)&"" / ""&AtlantTestCount(""контрольные"",C10,C11)&"" / ""&AtlantTestCount(""приемочные"",C10,C11)", "шт", "General"), _
        Array("Расход раствора «Атлант» при инъекции", "=AtlantGroutPerM(C6,""Атлант"")", "л/п.м", "0.0"))
    r = 5
    For i = LBound(res) To UBound(res)
        ws.Cells(r, 9).Value = res(i)(0)
        ws.Cells(r, 10).Formula = res(i)(1)
        ws.Cells(r, 11).Value = res(i)(2)
        ws.Cells(r, 10).NumberFormat = res(i)(3)
        ws.Cells(r, 10).Font.Bold = True
        ws.Cells(r, 10).HorizontalAlignment = xlCenter
        ws.Cells(r, 10).Interior.Color = RGB(242, 242, 242)
        ws.Cells(r, 11).HorizontalAlignment = xlCenter
        ws.Cells(r, 11).Font.Color = RGB(100, 100, 100)
        Borders ws.Range(ws.Cells(r, 9), ws.Cells(r, 11))
        r = r + 1
    Next i

    ' --- программы испытаний ---
    Dim r0 As Long
    r0 = 19
    r0 = Program(ws, r0, "ПРОБНЫЕ ИСПЫТАНИЯ при известной Ap (табл. 10.2)", _
                 Array(0.2, 0.4, 0.7, 1#, 1.25, 1.5, 1.75), Array(0, 10, 10, 30, 30, 30, 30), Array(0, 20, 20, 60, 60, 60, 60), _
                 "после каждой ступени – разгрузка до A0 с отсчетами (10.3.6); на последней – до стабилизации: 0,1 мм за 60 мин (120 мин при IL>0,5)")
    r0 = Program(ws, r0 + 1, "КОНТРОЛЬНЫЕ ИСПЫТАНИЯ, не менее 10% анкеров (табл. 10.3, 10.5.5)", _
                 Array(0.2, 0.4, 0.7, 1#, 1.25, 1.5), Array(0, 5, 10, 15, 20, 60), Array(0, 5, 10, 15, 20, 30), _
                 "после каждой ступени – разгрузка до A0 (10.5.4); стабилизация: 0,05 мм за 30 мин (60 мин при IL>0,5); затем натяжение до Ab")
    r0 = Program(ws, r0 + 1, "ПРИЕМОЧНЫЕ ИСПЫТАНИЯ (табл. 10.4)", _
                 Array(0.2, 0.4, 0.7, 1#, 1.25, 1.5), Array(0, 1, 1, 1, 40, 40), Array(0, 1, 1, 1, 20, 20), _
                 "ступень 1,5*Ap – только для сооружений повышенной ответственности; стабилизация: 0,03 мм за 20 мин (40 мин при IL>0,5)")
    ws.Cells(r0 + 2, 2).Value = "Отсчеты перемещений: 5; 10; 15; 20; 30; 45; 60; 90; 120 мин и далее (10.3.9, 10.5.7, 10.6.5). Прибор – точность не хуже 0,01 мм (10.2.4)."
    ws.Cells(r0 + 2, 2).Font.Italic = True
    ws.Cells(r0 + 2, 2).Font.Color = RGB(100, 100, 100)
    ws.Calculate
    MsgBox "Лист «" & nm & "» создан.", vbInformation, "Атлант-СТО"
End Sub

' Таблица программы испытаний; возвращает последнюю занятую строку
Private Function Program(ByVal ws As Worksheet, ByVal r0 As Long, ByVal title As String, _
                         ByVal fac As Variant, ByVal holdCoh As Variant, ByVal holdNon As Variant, _
                         ByVal note As String) As Long
    Dim r As Long, i As Long
    Header ws.Range("B" & r0 & ":G" & r0), title
    r = r0 + 1
    ws.Cells(r, 2).Value = "Ступень": ws.Cells(r, 3).Value = "Доля от Ap"
    ws.Cells(r, 4).Value = "Нагрузка, кН": ws.Cells(r, 5).Value = ""
    ws.Cells(r, 6).Value = "Давление, МПа": ws.Cells(r, 7).Value = "Выдержка, мин"
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, 7))
        .Font.Bold = True: .Interior.Color = RGB(217, 225, 242): .HorizontalAlignment = xlCenter
    End With
    For i = LBound(fac) To UBound(fac)
        r = r + 1
        ws.Cells(r, 2).Value = IIf(i = LBound(fac), "0 (начальная A0)", "Ступень " & (i - LBound(fac)))
        ws.Cells(r, 3).Value = fac(i)
        ws.Cells(r, 3).NumberFormat = "0.00"
        ws.Cells(r, 4).Formula = "=C" & r & "*$C$9"
        ws.Cells(r, 4).NumberFormat = "0.0"
        ws.Cells(r, 6).Formula = "=IF($C$14>0,10*D" & r & "/$C$14,"""")"
        ws.Cells(r, 6).NumberFormat = "0.0"
        If holdCoh(i) = 0 Then
            ws.Cells(r, 7).Value = "-"
        Else
            ws.Cells(r, 7).Formula = "=IF($C$12=""Да""," & holdCoh(i) & "," & holdNon(i) & ")"
        End If
        ws.Range(ws.Cells(r, 3), ws.Cells(r, 7)).HorizontalAlignment = xlCenter
    Next i
    Borders ws.Range(ws.Cells(r0 + 1, 2), ws.Cells(r, 7))
    ws.Cells(r + 1, 2).Value = note
    ws.Cells(r + 1, 2).Font.Italic = True
    ws.Cells(r + 1, 2).Font.Size = 9
    ws.Cells(r + 1, 2).Font.Color = RGB(100, 100, 100)
    Program = r + 1
End Function

Private Sub PutCol(ByVal ws As Worksheet, ByVal col As String, ByVal items As Variant)
    Dim i As Long
    For i = LBound(items) To UBound(items)
        ws.Range(col & (4 + i - LBound(items))).Value = items(i)
    Next i
End Sub

Private Sub Header(ByVal rng As Range, ByVal txt As String)
    With rng
        .Merge
        .Value = txt
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(47, 85, 151)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .RowHeight = 24
    End With
End Sub

Private Sub Borders(ByVal rng As Range)
    Dim b As Variant
    For Each b In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        With rng.Borders(b)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(180, 180, 180)
        End With
    Next b
End Sub

Private Sub DropDown(ByVal rng As Range, ByVal src As String)
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=src
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub
