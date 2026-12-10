Attribute VB_Name = "modAtlantPileComplete"
Option Explicit

' ==============================================================================
' РАСЧЕТ, ПОДБОР И ГЕНЕРАТОР ЛИСТА ДЛЯ СВАЙ «АТЛАНТ»   (версия 2, исправленная)
' База: СТО 63317637-001-2019 (табл. 5.1, 6.2, п. 5.3.4, 6.4), СП 24.13330, СП 63.13330
'
' Что исправлено относительно версии 1 – см. сообщение в чате. Главное:
'  * убраны посторонние строки (текст чата, «Используйте код с осторожностью»,
'    оборванный вызов .Delete) – модуль теперь компилируется;
'  * Супесь/Мелкий песок больше не определяются как «Песок» (InStr "пес");
'  * убран двойной учет коррозии в моментах инерции;
'  * убраны вызовы WorksheetFunction в циклах, геометрия сечения считается один раз
'    (расчет быстрее на порядки);
'  * предельный момент считается из условия N = const без дискретного перебора кривизны;
'  * трещины считаются по нормативным нагрузкам (N, M / gamma_f);
'  * логические параметры принимают Да/Нет/ИСТИНА/ЛОЖЬ в любой локали;
'  * формулы на листе пишутся через .Formula (не зависят от языка Excel),
'    списки берутся из ячеек (не зависят от разделителя списка).
' ==============================================================================

Private Const PI As Double = 3.14159265358979
Private Const ES_MPA As Double = 200000#       ' модуль упругости стали
Private Const PHI_L_LONG As Double = 1.5       ' phi_l при длительных нагрузках (принято автором; для полностью длительных норма дает до 2,0)
Private Const EI_REDUCTION As Double = 0.55    ' понижение жесткости EI для горизонтального расчета (принято автором, уточнить по СП 24)
Private Const N_SLICES As Long = 120           ' число полос при интегрировании сечения
Public Const FORCES_SHEET As String = "Усилия_CSV"     ' лист с усилиями по сечениям (из CSV)
Public Const FORCES_RANGE As String = "$A$2:$F$5000"

Private Type TRod
    Dout As Double      ' внешний диаметр, мм
    Din As Double       ' внутренний диаметр, мм
    Area As Double      ' площадь сечения, мм2
    Ns As Double        ' несущая способность по материалу As, кН (табл. 5.1)
End Type

Private Type TConc
    Rb As Double
    Rbt As Double
    RbSer As Double
    RbtSer As Double
    Eb As Double
End Type

Private Type TIn
    Dp As Double            ' диаметр сваи (скважины), мм
    RodName As String
    ConcName As String
    N As Double             ' расчетная осевая сила, кН (сжатие +)
    M As Double             ' расчетный момент, кН*м
    Q As Double             ' расчетная поперечная сила, кН
    LoadFactor As Double    ' средний gamma_f: нормативные нагрузки = расчетные / gamma_f
    Esoil As Double         ' модуль деформации слабого грунта, МПа
    FreeLen As Double       ' свободная длина над грунтом, м
    Corr As Double          ' глубина коррозии на сторону, мм
    GammaCb As Double
    LongTerm As Boolean
    Permanent As Boolean
    Depth As Double         ' глубина заложения нижнего конца, м
    TopSoil As String
    Ksoil As Double
    FixedHead As Boolean
    SteelOnly As Boolean    ' режим «только сталь»: сечение = стальная штанга (СТО п. 6.4.1, 6.4.3)
End Type

Private Type TOut
    ErrMsg As String
    Kstr As Double
    Acrc As Double
    L0 As Double
    Ncr As Double
    Eta As Double
    Mdes As Double
    Mult As Double
    Mcrc As Double
    Xc As Double
    SigS As Double
    Unstable As Boolean
    KQ As Double
    QbMin As Double
    Tau As Double
    RsShear As Double
    FdSide As Double
    FdTot As Double
    Am As Double
    Ap As Double
    SumLen As Double
    U0 As Double
    Psi As Double
    Kused As Double
    AlphaE As Double
    Nu As Double
    KN As Double
    KM As Double
End Type

' ------------------------------------------------------------------------------
' ЧАСТЬ 1. ПОЛЬЗОВАТЕЛЬСКИЕ ФУНКЦИИ EXCEL (UDF)
' ------------------------------------------------------------------------------

' 1. Коэффициент использования по прочности нормального сечения K_пр (<= 1)
Public Function CheckAtlantStrength(ByVal D_pile_mm As Double, _
                                    ByVal RodType As String, _
                                    ByVal ConcreteClass As String, _
                                    ByVal N_kN As Double, _
                                    ByVal M_kNm As Double, _
                                    Optional ByVal E_soil_MPa As Double = 10#, _
                                    Optional ByVal FreeLen_m As Double = 0#, _
                                    Optional ByVal Corr_mm As Double = 0#, _
                                    Optional ByVal Gamma_cb As Double = 0.85, _
                                    Optional ByVal IsLongTerm As Variant = True, _
                                    Optional ByVal SteelOnly As Variant = False, _
                                    Optional ByVal Forces As Range = Nothing) As Variant
    On Error GoTo ErrHandler
    Dim p As TIn, o As TOut
    InitIn p
    p.SteelOnly = ToBool(SteelOnly, False)
    p.Dp = D_pile_mm: p.RodName = RodType: p.ConcName = ConcreteClass
    p.N = -N_kN: p.M = M_kNm: p.Esoil = E_soil_MPa: p.FreeLen = FreeLen_m
    p.Corr = Corr_mm: p.GammaCb = Gamma_cb: p.LongTerm = ToBool(IsLongTerm, True)
    If UseForces(Forces) Then
        Dim kmx As Double, kqx As Double, acx As Double, nmx As Double, mmx As Double, qmx As Double, fmsg As String
        If Not ForcesMax(p, Forces, kmx, kqx, acx, nmx, mmx, qmx, fmsg) Then CheckAtlantStrength = fmsg: Exit Function
        CheckAtlantStrength = Round(kmx, 3)
        Exit Function
    End If
    If Not CalcSection(p, o) Then CheckAtlantStrength = o.ErrMsg: Exit Function
    CheckAtlantStrength = Round(o.Kstr, 3)
    Exit Function
ErrHandler:
    CheckAtlantStrength = "Ошибка расчета прочности"
End Function

' 2. Коэффициент использования по поперечной силе K_Q (<= 1)
Public Function CheckAtlantShearQ(ByVal D_pile_mm As Double, _
                                  ByVal RodType As String, _
                                  ByVal ConcreteClass As String, _
                                  ByVal N_kN As Double, _
                                  ByVal Q_kN As Double, _
                                  Optional ByVal Corr_mm As Double = 0#, _
                                  Optional ByVal Gamma_cb As Double = 0.85, _
                                    Optional ByVal SteelOnly As Variant = False, _
                                    Optional ByVal Forces As Range = Nothing) As Variant
    On Error GoTo ErrHandler
    Dim p As TIn, o As TOut
    InitIn p
    p.SteelOnly = ToBool(SteelOnly, False)
    p.Dp = D_pile_mm: p.RodName = RodType: p.ConcName = ConcreteClass
    p.N = -N_kN: p.Q = Q_kN: p.Corr = Corr_mm: p.GammaCb = Gamma_cb
    If UseForces(Forces) Then
        Dim kmx As Double, kqx As Double, acx As Double, nmx As Double, mmx As Double, qmx As Double, fmsg As String
        If Not ForcesMax(p, Forces, kmx, kqx, acx, nmx, mmx, qmx, fmsg) Then CheckAtlantShearQ = fmsg: Exit Function
        CheckAtlantShearQ = Round(kqx, 3)
        Exit Function
    End If
    If Not CalcSection(p, o) Then CheckAtlantShearQ = o.ErrMsg: Exit Function
    CheckAtlantShearQ = Round(o.KQ, 3)
    Exit Function
ErrHandler:
    CheckAtlantShearQ = "Ошибка расчета на срез Q"
End Function

' 3. Ширина раскрытия нормальных трещин a_crc, мм (по нормативным нагрузкам N/gamma_f, M/gamma_f)
Public Function CalcAtlantCrackWidth(ByVal D_pile_mm As Double, _
                                     ByVal RodType As String, _
                                     ByVal ConcreteClass As String, _
                                     ByVal N_kN As Double, _
                                     ByVal M_kNm As Double, _
                                     Optional ByVal E_soil_MPa As Double = 10#, _
                                     Optional ByVal FreeLen_m As Double = 0#, _
                                     Optional ByVal Corr_mm As Double = 0#, _
                                     Optional ByVal IsLongTerm As Variant = True, _
                                     Optional ByVal LoadFactor As Double = 1#, _
                                    Optional ByVal SteelOnly As Variant = False, _
                                    Optional ByVal Forces As Range = Nothing) As Variant
    On Error GoTo ErrHandler
    Dim p As TIn, o As TOut
    InitIn p
    p.SteelOnly = ToBool(SteelOnly, False)
    p.Dp = D_pile_mm: p.RodName = RodType: p.ConcName = ConcreteClass
    p.N = -N_kN: p.M = M_kNm: p.Esoil = E_soil_MPa: p.FreeLen = FreeLen_m
    p.Corr = Corr_mm: p.LongTerm = ToBool(IsLongTerm, True): p.LoadFactor = LoadFactor
    If UseForces(Forces) Then
        Dim kmx As Double, kqx As Double, acx As Double, nmx As Double, mmx As Double, qmx As Double, fmsg As String
        If Not ForcesMax(p, Forces, kmx, kqx, acx, nmx, mmx, qmx, fmsg) Then CalcAtlantCrackWidth = fmsg: Exit Function
        CalcAtlantCrackWidth = Round(acx, 3)
        Exit Function
    End If
    If Not CalcSection(p, o) Then CalcAtlantCrackWidth = o.ErrMsg: Exit Function
    CalcAtlantCrackWidth = Round(o.Acrc, 3)
    Exit Function
ErrHandler:
    CalcAtlantCrackWidth = "Ошибка расчета трещин"
End Function

' 4. Послойное суммирование Fd по боковой поверхности и допускаемая нагрузка Ap (СТО п. 6.4; пята не учитывается)
Public Function CalcAtlantSoilLayeredFd(ByVal D_bore_mm As Double, _
                                        ByVal RodType As String, _
                                        ByVal SoilTypesRange As Range, _
                                        ByVal LayerLengthsRange As Range, _
                                        Optional ByVal IsPermanent As Variant = True, _
                                        Optional ByVal ReturnAp As Variant = False, _
                                        Optional ByVal Corr_mm As Double = 0#) As Variant
    On Error GoTo ErrHandler
    Dim p As TIn, o As TOut
    InitIn p
    p.Dp = D_bore_mm: p.RodName = RodType
    p.Permanent = ToBool(IsPermanent, True): p.Corr = Corr_mm
    If Not CalcBearing(p, SoilTypesRange, LayerLengthsRange, o) Then
        CalcAtlantSoilLayeredFd = o.ErrMsg
        Exit Function
    End If
    If ToBool(ReturnAp, False) Then
        CalcAtlantSoilLayeredFd = Round(o.Ap, 2)
    Else
        CalcAtlantSoilLayeredFd = Round(o.FdTot, 2)
    End If
    Exit Function
ErrHandler:
    CalcAtlantSoilLayeredFd = "Ошибка послойного расчета Fd"
End Function

' 5. Горизонтальное перемещение головы сваи u0, мм (прил. В СП 24.13330, упрощенно)
Public Function CalcAtlantHeadDeflection(ByVal D_pile_mm As Double, _
                                         ByVal RodType As String, _
                                         ByVal ConcreteClass As String, _
                                         ByVal Q_kN As Double, _
                                         ByVal M_kNm As Double, _
                                         ByVal PileLen_m As Double, _
                                         ByVal TopSoilType As String, _
                                         Optional ByVal K_soil_kNm4 As Double = 0#, _
                                         Optional ByVal IsFixedHead As Variant = False, _
                                         Optional ByVal FreeLen_m As Double = 0#, _
                                         Optional ByVal Corr_mm As Double = 0#) As Variant
    On Error GoTo ErrHandler
    Dim p As TIn, o As TOut
    InitIn p
    p.Dp = D_pile_mm: p.RodName = RodType: p.ConcName = ConcreteClass
    p.Q = Q_kN: p.M = M_kNm: p.Depth = PileLen_m: p.TopSoil = TopSoilType
    p.Ksoil = K_soil_kNm4: p.FixedHead = ToBool(IsFixedHead, False)
    p.FreeLen = FreeLen_m: p.Corr = Corr_mm
    If Not CalcLateral(p, o) Then CalcAtlantHeadDeflection = o.ErrMsg: Exit Function
    CalcAtlantHeadDeflection = Round(o.U0, 2)
    Exit Function
ErrHandler:
    CalcAtlantHeadDeflection = "Ошибка расчета перемещения"
End Function

' 6. Подбор минимального типоразмера штанги из табл. 5.1 СТО
'    Условия: K_пр<=1, K_Q<=1, a_crc<=предела, |N|<=Ap; при u_ult_mm>0 еще и u0<=u_ult_mm.
Public Function SelectAtlantRod(ByVal D_pile_mm As Double, _
                                ByVal ConcreteClass As String, _
                                ByVal N_kN As Double, _
                                ByVal M_kNm As Double, _
                                ByVal Q_kN As Double, _
                                ByVal SoilTypesRange As Range, _
                                ByVal LayerLengthsRange As Range, _
                                Optional ByVal acrc_ult_mm As Double = 0.3, _
                                Optional ByVal PileDepth_m As Double = 5#, _
                                Optional ByVal E_soil_MPa As Double = 10#, _
                                Optional ByVal FreeLen_m As Double = 0#, _
                                Optional ByVal IsPermanent As Variant = True, _
                                Optional ByVal Corr_mm As Double = 0#, _
                                Optional ByVal Gamma_cb As Double = 0.85, _
                                Optional ByVal IsLongTerm As Variant = True, _
                                Optional ByVal TopSoilType As String = "", _
                                Optional ByVal K_soil_kNm4 As Double = 0#, _
                                Optional ByVal IsFixedHead As Variant = False, _
                                Optional ByVal u_ult_mm As Double = 0#, _
                                Optional ByVal LoadFactor As Double = 1#, _
                                    Optional ByVal SteelOnly As Variant = False, _
                                    Optional ByVal Forces As Range = Nothing) As Variant
    On Error GoTo ErrHandler
    Dim rods As Variant
    rods = Array("30х8", "42х8", "42х10", "57х6", "57х8", "57х10", _
                 "73х9", "73х11", "73х13", "103х13", "103х26")
    Dim idx As Long, p As TIn, o As TOut, doLat As Boolean, ok As Boolean
    Dim useF As Boolean, kx As Double, kqx As Double, ax As Double, nmx As Double, mmx As Double, qmx As Double, fmsg As String
    doLat = (Trim(TopSoilType) <> "" Or K_soil_kNm4 > 0#)
    useF = UseForces(Forces)
    For idx = LBound(rods) To UBound(rods)
        InitIn p
        p.SteelOnly = ToBool(SteelOnly, False)
        p.Dp = D_pile_mm: p.RodName = CStr(rods(idx)): p.ConcName = ConcreteClass
        p.N = -N_kN: p.M = M_kNm: p.Q = Q_kN: p.Esoil = E_soil_MPa: p.FreeLen = FreeLen_m
        p.Corr = Corr_mm: p.GammaCb = Gamma_cb: p.LongTerm = ToBool(IsLongTerm, True)
        p.Permanent = ToBool(IsPermanent, True): p.Depth = PileDepth_m
        p.TopSoil = TopSoilType: p.Ksoil = K_soil_kNm4
        p.FixedHead = ToBool(IsFixedHead, False): p.LoadFactor = LoadFactor
        If useF Then
            ' все сечения из таблицы усилий (лист «Усилия_CSV»): условия проверяются в каждом сечении
            ok = ForcesMax(p, Forces, kx, kqx, ax, nmx, mmx, qmx, fmsg)
            If ok Then ok = (kx <= 1#) And (kqx <= 1#) And (ax <= acrc_ult_mm)
            If ok Then
                p.N = nmx: p.M = mmx: p.Q = qmx
                ok = CalcBearing(p, SoilTypesRange, LayerLengthsRange, o)
                If ok Then ok = (Abs(nmx) <= o.Ap)
                If ok And doLat And u_ult_mm > 0# Then
                    ok = CalcLateral(p, o)
                    If ok Then ok = (o.U0 <= u_ult_mm)
                End If
            End If
            If ok Then SelectAtlantRod = p.RodName: Exit Function
        ElseIf CalcAll(p, SoilTypesRange, LayerLengthsRange, doLat, o) Then
            ok = (o.Kstr <= 1#) And (o.KQ <= 1#) And (o.Acrc <= acrc_ult_mm) And (Abs(N_kN) <= o.Ap)
            If ok And doLat And u_ult_mm > 0# Then ok = (o.U0 <= u_ult_mm)
            If ok Then SelectAtlantRod = p.RodName: Exit Function
        End If
    Next idx
    SelectAtlantRod = "Не подобрано (увеличьте диаметр сваи или добавьте каркас)"
    Exit Function
ErrHandler:
    SelectAtlantRod = "Ошибка подбора штанги"
End Function

' 7. Текстовый отчет. LineNo = 0 – весь текст; LineNo = 1..17 – одна строка отчета
'    (на листе отчет выводится построчно: в одну ячейку Excel показывает не более ~1024 знаков)
Public Function ReportAtlantPile(ByVal D_pile_mm As Double, _
                                 ByVal RodType As String, _
                                 ByVal ConcreteClass As String, _
                                 ByVal N_kN As Double, _
                                 ByVal M_kNm As Double, _
                                 ByVal Q_kN As Double, _
                                 ByVal SoilTypesRange As Range, _
                                 ByVal LayerLengthsRange As Range, _
                                 Optional ByVal PileDepth_m As Double = 5#, _
                                 Optional ByVal TopSoilType As String = "Суглинок", _
                                 Optional ByVal K_soil_kNm4 As Double = 0#, _
                                 Optional ByVal IsFixedHead As Variant = False, _
                                 Optional ByVal acrc_ult_mm As Double = 0.3, _
                                 Optional ByVal E_soil_MPa As Double = 10#, _
                                 Optional ByVal FreeLen_m As Double = 0#, _
                                 Optional ByVal IsPermanent As Variant = True, _
                                 Optional ByVal Corr_mm As Double = 0#, _
                                 Optional ByVal Gamma_cb As Double = 0.85, _
                                 Optional ByVal IsLongTerm As Variant = True, _
                                 Optional ByVal LoadFactor As Double = 1#, _
                                 Optional ByVal LineNo As Long = 0, _
                                    Optional ByVal SteelOnly As Variant = False) As Variant
    On Error GoTo ErrHandler
    Dim p As TIn, o As TOut
    InitIn p
    p.SteelOnly = ToBool(SteelOnly, False)
    p.Dp = D_pile_mm: p.RodName = RodType: p.ConcName = ConcreteClass
    p.N = -N_kN: p.M = M_kNm: p.Q = Q_kN: p.Esoil = E_soil_MPa: p.FreeLen = FreeLen_m
    p.Corr = Corr_mm: p.GammaCb = Gamma_cb: p.LongTerm = ToBool(IsLongTerm, True)
    p.Permanent = ToBool(IsPermanent, True): p.Depth = PileDepth_m
    p.TopSoil = TopSoilType: p.Ksoil = K_soil_kNm4
    p.FixedHead = ToBool(IsFixedHead, False): p.LoadFactor = LoadFactor
    If Not CalcAll(p, SoilTypesRange, LayerLengthsRange, True, o) Then
        If LineNo <= 1 Then ReportAtlantPile = o.ErrMsg Else ReportAtlantPile = ""
        Exit Function
    End If
    Dim L() As String
    L = BuildLines(p, o, acrc_ult_mm)
    If LineNo >= 1 Then
        If LineNo <= UBound(L) Then ReportAtlantPile = L(LineNo) Else ReportAtlantPile = ""
    Else
        Dim i As Long, s As String
        For i = 1 To UBound(L)
            If L(i) <> "" Then
                If s <> "" Then s = s & vbLf
                s = s & L(i)
            End If
        Next i
        ReportAtlantPile = s
    End If
    Exit Function
ErrHandler:
    ReportAtlantPile = "Ошибка формирования отчета"
End Function

' 8. Характеристики штанги для режима «только сталь» (используются макросом формирования записки).
'    prop: "Nu" (кН), "Mu" (кН*м), "Qu" (кН), "Ry" (МПа, расчетное), "Ryn" (МПа, нормативное), "A" (мм2, с коррозией),
'          "A0" (мм2, номинал), "W" (мм3), "As" (кН), "Dout", "Din" (мм)
Public Function AtlantSteelProp(ByVal RodType As String, ByVal Corr_mm As Double, ByVal prop As String) As Variant
    Dim rd As TRod
    If Not GetRod(RodType, rd) Then AtlantSteelProp = "Ошибка: неизвестная штанга": Exit Function
    Dim Deff As Double: Deff = rd.Dout - 2# * Corr_mm
    If Deff <= rd.Din Then AtlantSteelProp = "Ошибка: сечение съедено коррозией": Exit Function
    Dim Ry As Double: Ry = rd.Ns * 1000# / rd.Area
    Dim Aeff As Double: Aeff = PI * (Deff ^ 2 - rd.Din ^ 2) / 4#
    Dim W As Double: W = PI * (Deff ^ 4 - rd.Din ^ 4) / (32# * Deff)
    Dim RdSt As Double: RdSt = 0.95 * Ry / 1.5
    Select Case LCase(Trim(prop))
        Case "nu": AtlantSteelProp = 0.95 * (Ry * Aeff / 1000#) / 1.5
        Case "mu": AtlantSteelProp = RdSt * W / 1000000#
        Case "qu": AtlantSteelProp = 0.58 * RdSt * Aeff / 2# / 1000#
        Case "ry": AtlantSteelProp = RdSt
        Case "ryn": AtlantSteelProp = Ry
        Case "a": AtlantSteelProp = Aeff
        Case "a0": AtlantSteelProp = rd.Area
        Case "w": AtlantSteelProp = W
        Case "as": AtlantSteelProp = Ry * Aeff / 1000#
        Case "dout": AtlantSteelProp = rd.Dout
        Case "din": AtlantSteelProp = rd.Din
        Case Else: AtlantSteelProp = "Ошибка: свойство"
    End Select
End Function

' ------------------------------------------------------------------------------
' ТАБЛИЦА УСИЛИЙ ПО СЕЧЕНИЯМ (лист «Усилия_CSV»: Элемент, N, My, Mz, Qy, Qz – как в CSV, сжатие N < 0)
' ------------------------------------------------------------------------------


Public Function EnsureForcesSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(FORCES_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = FORCES_SHEET
        ws.Range("A1:F1").Value = Array("Элемент", "N, кН", "My, кН*м", "Mz, кН*м", "Qy, кН", "Qz, кН")
        ws.Range("A1:F1").Font.Bold = True
        ws.Range("A1:F1").Interior.Color = RGB(217, 225, 242)
        ws.Range("H1").Value = "Усилия по сечениям из CSV (сжатие N отрицательно, как в файле). Заполняется макросом CreateAtlantReport или вручную."
        ws.Columns("A:F").ColumnWidth = 12
    End If
    Set EnsureForcesSheet = ws
End Function

Private Function FVal(ByVal F As Range, ByVal r As Long, ByVal c As Long) As Double
    FVal = Val(Replace(CStr(F.Cells(r, c).Value), ",", "."))
End Function

Private Function RowHasForces(ByVal F As Range, ByVal r As Long) As Boolean
    RowHasForces = (Trim(CStr(F.Cells(r, 1).Value)) <> "") And (Trim(CStr(F.Cells(r, 2).Value)) <> "")
End Function

Private Function UseForces(ByVal F As Range) As Boolean
    Dim r As Long
    If F Is Nothing Then Exit Function
    For r = 1 To F.Rows.Count
        If RowHasForces(F, r) Then UseForces = True: Exit Function
    Next r
End Function

' Расчет сечения для всех строк таблицы усилий: максимальные K, K_Q, a_crc и экстремальные N (со знаком «сжатие +»), M, Q
Private Function ForcesMax(ByRef p As TIn, ByVal F As Range, ByRef kmax As Double, ByRef kqmax As Double, _
                           ByRef acmax As Double, ByRef nmax As Double, ByRef mmax As Double, _
                           ByRef qmax As Double, ByRef msg As String) As Boolean
    Dim r As Long, o As TOut, My As Double, Mz As Double, Qy As Double, Qz As Double
    kmax = 0#: kqmax = 0#: acmax = 0#: nmax = 0#: mmax = 0#: qmax = 0#
    For r = 1 To F.Rows.Count
        If RowHasForces(F, r) Then
            p.N = -FVal(F, r, 2)                       ' в файле сжатие отрицательно
            My = FVal(F, r, 3): Mz = FVal(F, r, 4): Qy = FVal(F, r, 5): Qz = FVal(F, r, 6)
            p.M = Sqr(My * My + Mz * Mz): p.Q = Sqr(Qy * Qy + Qz * Qz)
            If Abs(p.N) > Abs(nmax) Then nmax = p.N
            If p.M > mmax Then mmax = p.M
            If p.Q > qmax Then qmax = p.Q
            If Not CalcSection(p, o) Then msg = o.ErrMsg: Exit Function
            If o.Kstr > kmax Then kmax = o.Kstr
            If o.KQ > kqmax Then kqmax = o.KQ
            If o.Acrc > acmax Then acmax = o.Acrc
        End If
    Next r
    ForcesMax = True
End Function

' ------------------------------------------------------------------------------
' ЧАСТЬ 2. ЯДРО ВЫЧИСЛЕНИЙ
' ------------------------------------------------------------------------------

Private Sub InitIn(ByRef p As TIn)
    p.LoadFactor = 1#
    p.Esoil = 10#
    p.GammaCb = 0.85
    p.LongTerm = True
    p.Permanent = True
    p.Depth = 5#
    p.TopSoil = "Суглинок"
End Sub

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Private Function Sqr0(ByVal x As Double) As Double
    If x > 0# Then Sqr0 = Sqr(x) Else Sqr0 = 0#
End Function

' Логический параметр из ячейки: Да/Нет, ИСТИНА/ЛОЖЬ, TRUE/FALSE, 1/0
Private Function ToBool(ByVal v As Variant, ByVal dflt As Boolean) As Boolean
    On Error GoTo Fail
    If IsObject(v) Then v = v.Value2
    If IsError(v) Then ToBool = dflt: Exit Function
    Select Case VarType(v)
        Case vbBoolean
            ToBool = v
        Case vbString
            Select Case LCase(Trim(CStr(v)))
                Case "да", "истина", "true", "yes", "1"
                    ToBool = True
                Case "нет", "ложь", "false", "no", "0"
                    ToBool = False
                Case Else
                    ToBool = dflt
            End Select
        Case vbEmpty, vbNull
            ToBool = dflt
        Case Else
            ToBool = (CDbl(v) <> 0#)
    End Select
    Exit Function
Fail:
    ToBool = dflt
End Function

' Штанга: ключ вида «73х11» (русская «х», латинская x и * допустимы). Табл. 5.1 СТО.
Private Function GetRod(ByVal nm As String, ByRef r As TRod) As Boolean
    Dim k As String, pos As Long, dd As Double, wall As Double, key As Long
    k = LCase(Trim(nm))
    k = Replace(k, "x", ChrW(1093))
    k = Replace(k, ChrW(215), ChrW(1093))
    k = Replace(k, "*", ChrW(1093))
    pos = InStr(k, ChrW(1093))
    If pos < 2 Then Exit Function
    dd = Val(Left$(k, pos - 1))
    wall = Val(Mid$(k, pos + 1))
    key = CLng(dd * 100# + wall)
    Select Case key
        Case 3008: r.Ns = 260
        Case 4208: r.Ns = 470
        Case 4210: r.Ns = 553
        Case 5706: r.Ns = 576
        Case 5708: r.Ns = 727
        Case 5710: r.Ns = 856
        Case 7309: r.Ns = 1050
        Case 7311: r.Ns = 1285
        Case 7313: r.Ns = 1445
        Case 10313: r.Ns = 1800
        Case 10326: r.Ns = 2670
        Case Else: Exit Function
    End Select
    r.Dout = dd
    r.Din = dd - 2# * wall
    r.Area = PI * (r.Dout ^ 2 - r.Din ^ 2) / 4#     ' совпадает с графой «Условная площадь сечения» табл. 5.1
    GetRod = True
End Function

' Бетон/раствор (СП 63.13330, табл. 6.7–6.12)
Private Function GetConc(ByVal nm As String, ByRef c As TConc) As Boolean
    Dim k As String
    k = UCase(Trim(nm))
    k = Replace(k, ChrW(1042), "B")      ' русская «В» -> латинская B
    Select Case k
        Case "B15"
            c.Rb = 8.5: c.Rbt = 0.75: c.RbSer = 11#: c.RbtSer = 1.1: c.Eb = 24000#
        Case "B20"
            c.Rb = 11.5: c.Rbt = 0.9: c.RbSer = 15#: c.RbtSer = 1.35: c.Eb = 27500#
        Case "B25"
            c.Rb = 14.5: c.Rbt = 1.05: c.RbSer = 18.5: c.RbtSer = 1.55: c.Eb = 30000#
        Case "B30"
            c.Rb = 17#: c.Rbt = 1.15: c.RbSer = 22#: c.RbtSer = 1.75: c.Eb = 32500#
        Case Else
            Exit Function
    End Select
    GetConc = True
End Function

' Код грунта. Порядок проверок важен: «супесь» и «мелкий песок» содержат «пес», «суглинок» содержит «глин».
Private Function SoilCode(ByVal s As String) As Long
    Dim k As String
    k = LCase(Trim(s))
    If k = "" Then
        SoilCode = 0
    ElseIf InStr(k, "торф") > 0 Or Left$(k, 2) = "ил" Then
        SoilCode = 8
    ElseIf InStr(k, "скал") > 0 Then
        SoilCode = 7
    ElseIf InStr(k, "грав") > 0 Or InStr(k, "щеб") > 0 Or InStr(k, "галь") > 0 Then
        SoilCode = 1
    ElseIf InStr(k, "супес") > 0 Then
        SoilCode = 4
    ElseIf InStr(k, "суглин") > 0 Then
        SoilCode = 5
    ElseIf InStr(k, "глин") > 0 Then
        SoilCode = 6
    ElseIf InStr(k, "мелк") > 0 Or InStr(k, "пылев") > 0 Then
        SoilCode = 3
    ElseIf InStr(k, "пес") > 0 Then
        SoilCode = 2
    Else
        SoilCode = 0
    End If
End Function

' СТО, табл. 6.2: kd и q_sk (кПа)
Private Function GetSoilSide(ByVal s As String, ByRef kd As Double, ByRef qsk As Double) As Boolean
    Select Case SoilCode(s)
        Case 1: kd = 2#: qsk = 200#
        Case 2, 3: kd = 1.5: qsk = 150#
        Case 4, 5: kd = 1.4: qsk = 100#
        Case 6: kd = 1.3: qsk = 100#
        Case 7: kd = 1#: qsk = 250#
        Case Else: Exit Function     ' торф/ил и неизвестные в табл. 6.2 отсутствуют
    End Select
    GetSoilSide = True
End Function

' Коэффициент пропорциональности K, кН/м4 – ЗАГЛУШКИ автора кода; в проекте брать по табл. В.1 СП 24 (по IL / плотности)
Private Function GetK(ByVal s As String, ByRef K As Double) As Boolean
    Select Case SoilCode(s)
        Case 1: K = 35000#
        Case 2, 3: K = 15000#
        Case 4: K = 10000#
        Case 5: K = 8000#
        Case 6: K = 7000#
        Case 8: K = 1500#
        Case Else: Exit Function
    End Select
    GetK = True
End Function

' Разбиение круглого сечения на горизонтальные полосы (считается один раз)
Private Sub BuildSlices(ByVal Dp As Double, ByVal Deff As Double, ByVal Din As Double, _
                        ByVal n As Long, ByRef yy() As Double, _
                        ByRef aConc() As Double, ByRef aSteel() As Double)
    Dim i As Long, dy As Double, Rp As Double, Ro As Double, Ri As Double
    Dim t As Double, bP As Double, bO As Double, bI As Double
    ReDim yy(1 To n)
    ReDim aConc(1 To n)
    ReDim aSteel(1 To n)
    dy = Dp / n: Rp = Dp / 2#: Ro = Deff / 2#: Ri = Din / 2#
    For i = 1 To n
        yy(i) = (i - 0.5) * dy                 ' от верхней (сжатой) грани
        t = Rp - yy(i)
        bP = 2# * Sqr0(Rp * Rp - t * t)
        bO = 2# * Sqr0(Ro * Ro - t * t)
        bI = 2# * Sqr0(Ri * Ri - t * t)
        aSteel(i) = (bO - bI) * dy             ' кольцо трубы
        aConc(i) = bP * dy - aSteel(i)         ' раствор (включая заполнение полости трубы)
    Next i
End Sub

' Усилия в сечении при предельном состоянии для заданной глубины нейтральной оси xc
Private Sub UltForces(ByVal xc As Double, ByVal Rp As Double, ByVal ybot As Double, _
                      ByVal Rb As Double, ByVal Rs As Double, ByVal n As Long, _
                      ByRef yy() As Double, ByRef aConc() As Double, ByRef aSteel() As Double, _
                      ByRef Nk As Double, ByRef Mk As Double)
    Const EB0 As Double = 0.002
    Const EB2 As Double = 0.0035
    Const ES_ULT As Double = 0.025
    Dim chi As Double, chiS As Double, i As Long
    Dim eps As Double, sb As Double, ss As Double, f As Double
    chi = EB2 / xc                       ' предельная деформация сжатого раствора
    If ybot > xc Then
        chiS = ES_ULT / (ybot - xc)      ' предельное удлинение стали
        If chiS < chi Then chi = chiS
    End If
    Nk = 0#: Mk = 0#
    For i = 1 To n
        eps = chi * (xc - yy(i))
        If eps <= 0# Then
            sb = 0#
        ElseIf eps < EB0 Then
            sb = Rb * eps / EB0
        Else
            sb = Rb
        End If
        ss = eps * ES_MPA
        If ss > Rs Then ss = Rs
        If ss < -Rs Then ss = -Rs
        f = sb * aConc(i) + ss * aSteel(i)
        Nk = Nk + f
        Mk = Mk + f * (Rp - yy(i))
    Next i
    Nk = Nk / 1000#         ' Н -> кН
    Mk = Mk / 1000000#      ' Н*мм -> кН*м
End Sub

' Предельный момент M_ult при заданной продольной силе (N>0 – сжатие), кН*м
Private Function UltimateMoment(ByVal Dp As Double, ByVal Deff As Double, ByVal Din As Double, _
                                ByVal Rb As Double, ByVal Rs As Double, ByVal Ntarget As Double) As Double
    Dim n As Long: n = N_SLICES
    Dim yy() As Double, aConc() As Double, aSteel() As Double
    BuildSlices Dp, Deff, Din, n, yy, aConc, aSteel
    Dim Rp As Double: Rp = Dp / 2#
    Dim ybot As Double: ybot = Rp + Deff / 2#
    Dim lo As Double, hi As Double, xc As Double, Nk As Double, Mk As Double, it As Long
    lo = 0.001 * Dp: hi = 10# * Dp
    UltForces lo, Rp, ybot, Rb, Rs, n, yy, aConc, aSteel, Nk, Mk
    If Nk > Ntarget Then Exit Function          ' растяжение больше, чем воспринимает сталь
    UltForces hi, Rp, ybot, Rb, Rs, n, yy, aConc, aSteel, Nk, Mk
    If Nk < Ntarget Then Exit Function          ' сжатие больше несущей способности сечения
    For it = 1 To 60
        xc = 0.5 * (lo + hi)
        UltForces xc, Rp, ybot, Rb, Rs, n, yy, aConc, aSteel, Nk, Mk
        If Nk < Ntarget Then lo = xc Else hi = xc
    Next it
    xc = 0.5 * (lo + hi)
    UltForces xc, Rp, ybot, Rb, Rs, n, yy, aConc, aSteel, Nk, Mk
    If Mk > 0# Then UltimateMoment = Mk
End Function

' Приведенное сечение с трещинами: высота сжатой зоны и напряжение в стали (МПа)
Private Sub CrackedState(ByVal Dp As Double, ByVal Deff As Double, ByVal Din As Double, _
                         ByVal Eb As Double, ByVal N_N As Double, ByVal M_Nmm As Double, _
                         ByRef xc_out As Double, ByRef sig_out As Double)
    Const EB_RED_K As Double = 0.35        ' Eb,red = 0,35*Eb (длительное действие, приближенно)
    Dim n As Long: n = N_SLICES
    Dim yy() As Double, aConc() As Double, aSteel() As Double
    BuildSlices Dp, Deff, Din, n, yy, aConc, aSteel
    Dim nred As Double: nred = ES_MPA / (EB_RED_K * Eb)
    Dim Rp As Double: Rp = Dp / 2#
    Dim lo As Double, hi As Double, xc As Double
    Dim S As Double, Isum As Double, Mx As Double, f As Double, aeq As Double
    Dim it As Long, i As Long
    lo = 0.01 * Dp: hi = 0.99 * Dp
    For it = 1 To 41
        If it <= 40 Then xc = 0.5 * (lo + hi) Else xc = 0.5 * (lo + hi)
        S = 0#: Isum = 0#
        For i = 1 To n
            If yy(i) <= xc Then aeq = aConc(i) + nred * aSteel(i) Else aeq = nred * aSteel(i)
            S = S + aeq * (xc - yy(i))
            Isum = Isum + aeq * (xc - yy(i)) ^ 2
        Next i
        If it <= 40 Then
            If N_N <= 1# Then
                f = S
            Else
                Mx = M_Nmm - N_N * (Rp - xc)
                f = S * Mx - N_N * Isum
            End If
            If f < 0# Then lo = xc Else hi = xc
        End If
    Next it
    xc_out = xc
    Dim ybot As Double: ybot = Rp + Deff / 2#
    sig_out = 0#
    If N_N <= 1# Then
        If Isum > 0# Then sig_out = nred * (M_Nmm / Isum) * (ybot - xc)
    Else
        If S > 0# Then sig_out = nred * (N_N / S) * (ybot - xc)
    End If
End Sub

' Сечение: продольный изгиб, прочность, поперечная сила, трещиностойкость
Private Function CalcSection(ByRef p As TIn, ByRef o As TOut) As Boolean
    Dim rd As TRod, cc As TConc
    If Not GetRod(p.RodName, rd) Then o.ErrMsg = "Ошибка: неизвестная марка штанги": Exit Function
    If Not GetConc(p.ConcName, cc) Then o.ErrMsg = "Ошибка: неизвестный класс бетона": Exit Function
    If p.Dp <= rd.Dout Then o.ErrMsg = "Ошибка: диаметр сваи не больше диаметра штанги": Exit Function
    Dim Deff As Double: Deff = rd.Dout - 2# * p.Corr
    If Deff <= rd.Din Then o.ErrMsg = "Ошибка: сечение штанги съедено коррозией": Exit Function

    Dim Ry As Double: Ry = rd.Ns * 1000# / rd.Area           ' МПа (Ryn, нормативное сопротивление)
    Dim Rs As Double: Rs = 0.95 * Ry                         ' коэффициент 0,95 по СТО п. 6.4.1 (отдельного gamma_s нет)
    Dim AsEff As Double: AsEff = PI * (Deff ^ 2 - rd.Din ^ 2) / 4#
    Dim Isteel As Double: Isteel = PI * (Deff ^ 4 - rd.Din ^ 4) / 64#
    Dim Iconc As Double: Iconc = PI * p.Dp ^ 4 / 64# - Isteel
    Dim Aconc As Double: Aconc = PI * p.Dp ^ 2 / 4# - AsEff
    Dim gbLong As Double: gbLong = IIf(p.LongTerm, 0.9, 1#)
    Dim RbD As Double: RbD = cc.Rb * gbLong * p.GammaCb
    Dim RbtD As Double: RbtD = cc.Rbt * gbLong * p.GammaCb

    ' --- РЕЖИМ «ТОЛЬКО СТАЛЬ»: штанга без учета раствора (СТО п. 6.4.1, 6.4.3) ---
    If p.SteelOnly Then
        Dim RdSt As Double, Wst As Double
        RdSt = 0.95 * Ry / 1.5                                   ' gamma_c / gamma_m
        Wst = PI * (Deff ^ 4 - rd.Din ^ 4) / (32# * Deff)        ' упругий момент сопротивления, мм3
        o.Nu = 0.95 * (Ry * AsEff / 1000#) / 1.5                 ' кН
        o.Mult = RdSt * Wst / 1000000#                           ' кН*м
        o.QbMin = 0.58 * RdSt * AsEff / 2# / 1000#               ' Qu, кН (tau = 2Q/A <= 0,58*Ry)
        o.L0 = 0#: o.Ncr = 999999#: o.Eta = 1#: o.Unstable = False
        o.Mdes = Abs(p.M)
        o.KN = Abs(p.N) / o.Nu
        o.KM = o.Mdes / o.Mult
        o.Kstr = o.KN + o.KM
        o.Tau = 2# * Abs(p.Q) * 1000# / AsEff
        o.RsShear = 0.58 * RdSt
        o.KQ = Abs(p.Q) / o.QbMin
        o.Mcrc = 0#: o.Xc = 0#: o.SigS = 0#: o.Acrc = 0#
        CalcSection = True
        Exit Function
    End If

    ' --- 1. Продольный изгиб ---
    Dim l0 As Double
    If p.Esoil < 2# Then
        l0 = 25# * p.Dp
    ElseIf p.Esoil < 5# Then
        l0 = 15# * p.Dp
    Else
        l0 = 0#
    End If
    l0 = l0 + 2# * p.FreeLen * 1000#
    Dim ea As Double: ea = MaxD(10#, p.Dp / 30#)              ' случайный эксцентриситет, мм
    Dim Mmin As Double
    If p.N > 0# Then Mmin = p.N * ea / 1000# Else Mmin = 0#
    Dim Mdes0 As Double: Mdes0 = MaxD(Abs(p.M), Mmin)
    Dim Ncr As Double, eta As Double
    o.Unstable = False
    If l0 <= 0# Or p.N <= 0# Then
        Ncr = 999999#: eta = 1#
    Else
        Dim de As Double, deMin As Double, kb As Double, Dst As Double, phil As Double
        de = (Mdes0 * 1000# / p.N) / p.Dp
        deMin = 0.5 - 0.01 * l0 / p.Dp - 0.01 * RbD
        If de < deMin Then de = deMin
        If de < 0.15 Then de = 0.15
        If de > 1.5 Then de = 1.5
        phil = IIf(p.LongTerm, PHI_L_LONG, 1#)
        kb = 0.15 / (phil * (0.3 + de))
        Dst = kb * cc.Eb * Iconc + 0.7 * ES_MPA * Isteel
        Ncr = (PI ^ 2) * Dst / (l0 ^ 2) / 1000#
        If p.N >= 0.95 * Ncr Then
            o.Unstable = True: eta = 999#
        Else
            eta = 1# / (1# - p.N / Ncr)
        End If
    End If
    o.L0 = l0: o.Ncr = Ncr: o.Eta = eta
    o.Mdes = Mdes0 * eta

    ' --- 2. Прочность нормального сечения ---
    o.Mult = UltimateMoment(p.Dp, Deff, rd.Din, RbD, Rs, p.N)
    If o.Unstable Or o.Mult <= 0# Then o.Kstr = 999# Else o.Kstr = o.Mdes / o.Mult

    ' --- 3. Поперечная сила ---
    Dim bEq As Double: bEq = 0.8862 * p.Dp
    Dim h0 As Double: h0 = 0.5 * p.Dp
    Dim phin As Double: phin = 1#
    If p.N > 0# Then
        phin = 1# + 0.1 * (p.N * 1000#) / (RbD * PI * p.Dp ^ 2 / 4#)
        If phin > 1.5 Then phin = 1.5
    End If
    o.QbMin = 0.5 * RbtD * bEq * h0 * phin / 1000#
    Dim KQc As Double, KQs As Double
    KQc = Abs(p.Q) / o.QbMin
    o.RsShear = 0.58 * Ry * 0.95
    o.Tau = 2# * Abs(p.Q) * 1000# / AsEff
    KQs = o.Tau / o.RsShear
    o.KQ = MinD(KQc, KQs)

    ' --- 4. Трещиностойкость (нормативные нагрузки = расчетные / gamma_f) ---
    Dim lf As Double: lf = MaxD(p.LoadFactor, 0.01)
    Dim Nser As Double: Nser = p.N / lf
    Dim Mser As Double: Mser = Abs(p.M) / lf
    Dim etaS As Double
    If Ncr >= 999999# Or Nser <= 0# Then
        etaS = 1#
    ElseIf Nser >= 0.95 * Ncr Then
        etaS = 20#
    Else
        etaS = 1# / (1# - Nser / Ncr)
    End If
    Mser = Mser * etaS
    Dim alp As Double: alp = ES_MPA / cc.Eb
    Dim Ared As Double: Ared = Aconc + alp * AsEff
    Dim Ired As Double: Ired = Iconc + alp * Isteel
    Dim Wred As Double: Wred = Ired / (p.Dp / 2#)
    Dim Wpl As Double: Wpl = 1.3 * Wred
    Dim McrcNmm As Double: McrcNmm = cc.RbtSer * Wpl + Nser * 1000# * (Wred / Ared)
    If McrcNmm < 0# Then McrcNmm = 0#                  ' при растяжении трещиностойкость сечения исчерпана
    o.Mcrc = McrcNmm / 1000000#
    Dim MserNmm As Double: MserNmm = Mser * 1000000#
    If MserNmm <= McrcNmm Then
        o.Xc = p.Dp: o.SigS = 0#: o.Acrc = 0#
    Else
        If Nser < 0# Then
            ' растяжение: напряжение в стали от N и M, раствор в растянутой зоне не работает
            Dim WstT As Double: WstT = PI * (Deff ^ 4 - rd.Din ^ 4) / (32# * Deff)
            o.Xc = 0#
            o.SigS = (-Nser * 1000# / AsEff) + MserNmm / WstT
        Else
            CrackedState p.Dp, Deff, rd.Din, cc.Eb, Nser * 1000#, MserNmm, o.Xc, o.SigS
        End If
        If o.SigS <= 0# Then
            o.Acrc = 0#
        Else
            Dim phiCr As Double: phiCr = IIf(p.LongTerm, 1.4, 1#)
            Dim Abt As Double: Abt = PI * p.Dp ^ 2 / 8# - AsEff / 2#
            Dim Ls As Double: Ls = 0.5 * (Abt / AsEff) * Deff
            If Ls < 10# * Deff Then Ls = 10# * Deff
            If Ls > 40# * Deff Then Ls = 40# * Deff
            If Ls < 100# Then Ls = 100#
            If Ls > 400# Then Ls = 400#
            o.Acrc = phiCr * 0.8 * (o.SigS / ES_MPA) * Ls
        End If
    End If
    CalcSection = True
End Function

' Несущая способность по грунту и тяге (СТО п. 6.4)
Private Function CalcBearing(ByRef p As TIn, ByVal rngS As Range, ByVal rngL As Range, ByRef o As TOut) As Boolean
    Dim rd As TRod
    If Not GetRod(p.RodName, rd) Then o.ErrMsg = "Ошибка: неизвестная марка штанги": Exit Function
    If rngS.Count <> rngL.Count Then o.ErrMsg = "Ошибка: разная длина диапазонов слоев": Exit Function
    Dim i As Long, s As String, L As Double, kd As Double, q As Double
    o.FdSide = 0#: o.SumLen = 0#
    For i = 1 To rngS.Count
        s = Trim(CStr(rngS.Cells(i).Value))
        L = Val(Replace(CStr(rngL.Cells(i).Value), ",", "."))
        If s <> "" And L > 0# Then
            If Not GetSoilSide(s, kd, q) Then
                o.ErrMsg = "Ошибка: грунт в строке " & i & " (" & s & ") отсутствует в табл. 6.2 СТО"
                Exit Function
            End If
            o.FdSide = o.FdSide + PI * (p.Dp / 1000# * kd) * L * q       ' формулы (2), (3) СТО
            o.SumLen = o.SumLen + L
        End If
    Next i
    o.FdTot = o.FdSide                                                   ' пята не учитывается (СТО п. 6.4.2)
    Dim Deff As Double: Deff = MaxD(rd.Din + 0.5, rd.Dout - 2# * p.Corr)
    Dim AsEff As Double: AsEff = PI * (Deff ^ 2 - rd.Din ^ 2) / 4#
    o.Am = 0.95 * (rd.Ns * AsEff / rd.Area)                              ' формула (1): gamma_c * As
    Dim gk As Double: gk = IIf(p.Permanent, 1.75, 1.5)                   ' п. 6.4.3
    o.Ap = MinD(o.Am / 1.5, o.FdTot / gk)                                ' формула (4)
    CalcBearing = True
End Function

' Горизонтальное смещение головы сваи (упрощенно по прил. В СП 24.13330)
Private Function CalcLateral(ByRef p As TIn, ByRef o As TOut) As Boolean
    Dim rd As TRod, cc As TConc, K As Double
    If Not GetRod(p.RodName, rd) Then o.ErrMsg = "Ошибка: неизвестная марка штанги": Exit Function
    If Not GetConc(p.ConcName, cc) Then o.ErrMsg = "Ошибка: неизвестный класс бетона": Exit Function
    If p.Ksoil > 0# Then
        K = p.Ksoil
    ElseIf Not GetK(p.TopSoil, K) Then
        o.ErrMsg = "Ошибка: неизвестный грунт для расчета K (" & p.TopSoil & ")"
        Exit Function
    End If
    Dim Deff As Double: Deff = MaxD(rd.Din + 0.5, rd.Dout - 2# * p.Corr)
    Dim Isteel As Double: Isteel = PI * (Deff ^ 4 - rd.Din ^ 4) / 64#
    Dim Iconc As Double: Iconc = PI * p.Dp ^ 4 / 64# - Isteel
    Dim EI As Double
    EI = EI_REDUCTION * (cc.Eb * 1000# * Iconc * 0.000000000001 + ES_MPA * 1000# * Isteel * 0.000000000001)   ' кН*м2
    Dim dm As Double: dm = p.Dp / 1000#
    Dim bp As Double
    If dm < 0.8 Then bp = 1.5 * dm + 0.5 Else bp = dm + 1#
    Dim ae As Double: ae = ((K * bp) / EI) ^ 0.2
    Dim H0 As Double: H0 = Abs(p.Q)
    Dim M0 As Double: M0 = Abs(p.M) + H0 * p.FreeLen
    Dim lb As Double: lb = ae * p.Depth
    If lb < 2.5 Then
        o.ErrMsg = "Свая короткая (alpha*l < 2,5): считать как жесткую по СП 24, прил. В"
        Exit Function
    End If
    Dim Ac As Double, Bc As Double, Cq As Double
    If lb >= 4# Then
        Ac = 2.441: Bc = 1.621: Cq = 1.751
    Else
        Ac = 2.441 + 0.45 * (4# - lb)
        Bc = 1.621 + 0.35 * (4# - lb)
        Cq = 1.751 + 0.4 * (4# - lb)
    End If
    Dim ug As Double, psig As Double, uf As Double
    If Not p.FixedHead Then
        ug = H0 / (ae ^ 3 * EI) * Ac + M0 / (ae ^ 2 * EI) * Bc
        psig = H0 / (ae ^ 2 * EI) * Bc + M0 / (ae * EI) * Cq
        If p.FreeLen > 0# Then
            uf = psig * p.FreeLen + H0 * p.FreeLen ^ 3 / (3# * EI) + Abs(p.M) * p.FreeLen ^ 2 / (2# * EI)
        End If
    Else
        ug = H0 / (ae ^ 3 * EI) * (Ac - Bc ^ 2 / Cq)
        psig = 0#
        If p.FreeLen > 0# Then uf = H0 * p.FreeLen ^ 3 / (12# * EI)
    End If
    o.U0 = (ug + uf) * 1000#
    o.Psi = psig: o.Kused = K: o.AlphaE = ae
    CalcLateral = True
End Function

Private Function CalcAll(ByRef p As TIn, ByVal rngS As Range, ByVal rngL As Range, _
                         ByVal withLateral As Boolean, ByRef o As TOut) As Boolean
    Dim blank As TOut
    o = blank
    If Not CalcSection(p, o) Then Exit Function
    If Not CalcBearing(p, rngS, rngL, o) Then Exit Function
    If withLateral Then
        If Not CalcLateral(p, o) Then Exit Function
    End If
    CalcAll = True
End Function

Private Function PassTxt(ByVal ok As Boolean) As String
    If ok Then PassTxt = "[ПРОХОДИТ]" Else PassTxt = "[НЕ ПРОХОДИТ]"
End Function

Private Function BuildLines(ByRef p As TIn, ByRef o As TOut, ByVal acrcUlt As Double) As String()
    Dim L(1 To 17) As String
    Dim Ncr_s As String
    If o.Ncr >= 999999# Then Ncr_s = "-" Else Ncr_s = Format(o.Ncr, "0.0") & " кН"
    L(1) = "=== ОТЧЕТ ПО СВАЕ АТЛАНТ d=" & Format(p.Dp, "0") & " мм (штанга " & p.RodName & ", " & p.ConcName & ") ==="
    If p.SteelOnly Then
        L(1) = "=== ОТЧЕТ ПО СВАЕ АТЛАНТ: РЕЖИМ «ТОЛЬКО СТАЛЬ» (штанга " & p.RodName & ", раствор и грунт не учитываются) ==="
        L(2) = "1. Расчетные характеристики (СТО п. 6.4.1, 6.4.3: gamma_c = 0,95; gamma_m = 1,5):"
        L(3) = "   Ryn = " & Format(o.RsShear / 0.58 * 1.5 / 0.95, "0.0") & " МПа; Ry = " & Format(o.RsShear / 0.58, "0.0") & " МПа; Nu = " & Format(o.Nu, "0.0") & " кН; Mu = " & Format(o.Mult, "0.000") & " кН*м; Qu = " & Format(o.QbMin, "0.0") & " кН"
        L(4) = "2. Прочность при совместном действии N и M: K = |N|/Nu + M/Mu <= 1:"
        L(5) = "   |N|/Nu = " & Format(o.KN, "0.000") & "; M/Mu = " & Format(o.KM, "0.000") & "; K = " & Format(o.Kstr, "0.000") & " -> " & PassTxt(o.Kstr <= 1#)
        L(6) = "3. Поперечная сила Q (tau = 2Q/A <= 0,58*Ry):"
        L(7) = "   tau = " & Format(o.Tau, "0.0") & " МПа (0,58*Ry = " & Format(o.RsShear, "0.0") & " МПа); K_Q = " & Format(o.KQ, "0.000") & " -> " & PassTxt(o.KQ <= 1#)
        L(8) = "4. Продольный изгиб и трещиностойкость в режиме «только сталь» не проверяются."
        L(9) = "": L(10) = ""
    Else
    L(2) = "1. Продольный изгиб (СП 63.13330, п. 8.1.15):"
    L(3) = "   l0 = " & Format(o.L0 / 1000#, "0.00") & " м; Ncr = " & Ncr_s & "; eta = " & Format(o.Eta, "0.000") & _
           "; M_расч = " & Format(o.Mdes, "0.00") & " кН*м"
    L(4) = "2. Прочность нормального сечения (I ГПС):"
    L(5) = "   M_ult = " & Format(o.Mult, "0.00") & " кН*м; K_пр = " & Format(o.Kstr, "0.000") & " -> " & PassTxt(o.Kstr <= 1#)
    L(6) = "3. Поперечная сила Q:"
    L(7) = "   Qb,min = " & Format(o.QbMin, "0.0") & " кН; tau = " & Format(o.Tau, "0.0") & " МПа (Rs,срез = " & _
           Format(o.RsShear, "0.0") & " МПа); K_Q = " & Format(o.KQ, "0.000") & " -> " & PassTxt(o.KQ <= 1#)
    L(8) = "4. Трещиностойкость (II ГПС, нормативные нагрузки = расчетные / " & Format(p.LoadFactor, "0.00") & "):"
    L(9) = "   M_crc = " & Format(o.Mcrc, "0.00") & " кН*м; x = " & Format(o.Xc, "0.0") & " мм; sigma_s = " & Format(o.SigS, "0.0") & " МПа"
    L(10) = "   a_crc = " & Format(o.Acrc, "0.000") & " мм (пред. " & Format(acrcUlt, "0.00") & " мм) -> " & PassTxt(o.Acrc <= acrcUlt)
    End If
    L(1) = L(1) & " | " & IIf(p.N > 0#, "СЖАТИЕ", IIf(p.N < 0#, "РАСТЯЖЕНИЕ", "N = 0"))
    L(11) = "5. Несущая способность по грунту и тяге (СТО п. 6.4):"
    L(12) = "   Fd = " & Format(o.FdTot, "0.0") & " кН (только боковая поверхность, пята не учитывается)"
    L(13) = "   Am = " & Format(o.Am, "0.0") & " кН; Ap_доп = " & Format(o.Ap, "0.0") & " кН (N = " & Format(-p.N, "0.0") & " кН) -> " & PassTxt(Abs(p.N) <= o.Ap)
    L(14) = "6. Горизонтальные деформации головы сваи (прил. В СП 24.13330; по составному сечению):"
    L(15) = "   K = " & Format(o.Kused, "0") & " кН/м4; alpha_eps = " & Format(o.AlphaE, "0.000") & " 1/м; u0 = " & _
            Format(o.U0, "0.00") & " мм (psi0 = " & Format(o.Psi, "0.0000") & " рад)"
    L(16) = ""
    If o.Unstable Then L(16) = "!!! N >= 0,95*Ncr: потеря устойчивости, увеличить сечение/жесткость."
    If o.SumLen > p.Depth + 0.001 Then
        If L(16) <> "" Then L(16) = L(16) & " "
        L(16) = L(16) & "!!! Сумма длин слоев (" & Format(o.SumLen, "0.00") & " м) больше глубины сваи."
    End If
    L(17) = ""
    BuildLines = L
End Function

' ------------------------------------------------------------------------------
' ЧАСТЬ 3. МАКРОС-ГЕНЕРАТОР РАСЧЕТНОГО ЛИСТА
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
    EnsureForcesSheet wb
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = sheetName
    ws.Activate
    ActiveWindow.DisplayGridlines = True
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 44
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 12
    ws.Columns("E").ColumnWidth = 3
    ws.Columns("F").ColumnWidth = 26
    ws.Columns("G").ColumnWidth = 16
    ws.Columns("H").ColumnWidth = 3
    ws.Columns("I").ColumnWidth = 46
    ws.Columns("J").ColumnWidth = 22
    ws.Columns("K").ColumnWidth = 12
    ws.Columns("M:T").ColumnWidth = 14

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

    ' --- справочники для выпадающих списков (колонки M:S) ---
    ws.Range("M3").Value = "Справочники (для списков)"
    ws.Range("M3").Font.Italic = True
    PutList ws, "M", Array("Штанги", "30х8", "42х8", "42х10", "57х6", "57х8", "57х10", "73х9", "73х11", "73х13", "103х13", "103х26")
    PutList ws, "N", Array("Бетон", "B15", "B20", "B25", "B30")
    PutList ws, "O", Array("Грунт корня", "Гравий", "Песок", "Мелкий песок", "Супесь", "Суглинок", "Глина", "Скала")
    PutList ws, "P", Array("Грунт у головы", "Гравий", "Песок", "Мелкий песок", "Супесь", "Суглинок", "Глина", "Торф")
    ws.Range("R4").Value = "Коррозия, мм": ws.Range("R5").Value = 0: ws.Range("R6").Value = 0.9
    ws.Range("R7").Value = 1.5: ws.Range("R8").Value = 2.9
    PutList ws, "S", Array("Да/Нет", "Да", "Нет")
    PutList ws, "T", Array("Режим сечения", "Сталь+раствор", "Только сталь")
    ws.Range("M4:T4").Font.Bold = True
    ws.Range("M3:T12").Font.Color = RGB(120, 120, 120)

    FormatSectionHeader ws.Range("B4:D4"), "1. ИСХОДНЫЕ ДАННЫЕ И НАГРУЗКИ"
    Dim inputs As Variant
    inputs = Array( _
        Array("Диаметр бурения / сваи D_скв", 300, "мм"), _
        Array("Марка винтовой штанги «Атлант»", "73х11", "-"), _
        Array("Класс инъекционного раствора / бетона", "B20", "-"), _
        Array("Коэф. условий работы бетона gamma_cb", 0.85, "-"), _
        Array("Расчетная продольная сила N (растяжение +, сжатие -)", -94, "кН"), _
        Array("Расчетный изгибающий момент M", 10, "кН*м"), _
        Array("Расчетная поперечная сила Q", 18, "кН"), _
        Array("Предельная ширина раскрытия трещин a_crc,ult", 0.3, "мм"), _
        Array("Глубина заложения нижнего конца сваи", 8, "м"), _
                Array("Грунт у головы сваи (для расчета K)", "Суглинок", "-"), _
        Array("Коэф. пропорциональности K (0 = авто)", 0, "кН/м4"), _
        Array("Жесткая заделка головы в ростверк", "Нет", "Да/Нет"), _
        Array("Модуль деформации E слабого грунта", 10, "МПа"), _
        Array("Свободная длина сваи над грунтом l_св", 0, "м"), _
        Array("Постоянная конструкция (> 2 лет)", "Да", "Да/Нет"), _
        Array("Глубина коррозии на сторону (п. 5.3.4 СТО)", 0, "мм"), _
        Array("Учет длительного действия нагрузки", "Да", "Да/Нет"), _
        Array("Средний gamma_f (норм. нагрузки = расчетные / gamma_f; 1 = уже норм.)", 1.15, "-"), _
        Array("Режим расчета сечения (Сталь+раствор / Только сталь)", "Сталь+раствор", "-"))
    Dim r As Long, idx As Long
    r = 5
    For idx = LBound(inputs) To UBound(inputs)
        ws.Cells(r, 2).Value = inputs(idx)(0)
        ws.Cells(r, 3).Value = inputs(idx)(1)
        ws.Cells(r, 4).Value = inputs(idx)(2)
        ws.Cells(r, 2).WrapText = True
        ws.Cells(r, 3).Interior.Color = RGB(255, 251, 224)
        ws.Cells(r, 3).Font.Bold = True
        ws.Cells(r, 3).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).Font.Color = RGB(100, 100, 100)
        ApplyThinBorders ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
        ws.Rows(r).RowHeight = 20
        r = r + 1
    Next idx
    ws.Rows(22).RowHeight = 30
    AddDropDown ws.Range("C6"), "=$M$5:$M$15"
    AddDropDown ws.Range("C7"), "=$N$5:$N$8"
    AddDropDown ws.Range("C14"), "=$P$5:$P$11"
    AddDropDown ws.Range("C16"), "=$S$5:$S$6"
    AddDropDown ws.Range("C19"), "=$S$5:$S$6"
    AddDropDown ws.Range("C20"), "=$R$5:$R$8"
    AddDropDown ws.Range("C21"), "=$S$5:$S$6"
    AddDropDown ws.Range("C23"), "=$T$5:$T$6"

    FormatSectionHeader ws.Range("F4:G4"), "2. ГРУНТЫ ПО СТВОЛУ (СТО табл. 6.2)"
    ws.Range("F5").Value = "Тип грунта"
    ws.Range("G5").Value = "Длина участка, м"
    With ws.Range("F5:G5")
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .HorizontalAlignment = xlCenter
    End With
    ApplyThinBorders ws.Range("F5:G5")
    Dim layers As Variant
    layers = Array(Array("Суглинок", 1.5), Array("Песок", 2.5), Array("Глина", 1#), _
                   Array("", 0#), Array("", 0#), Array("", 0#))
    For idx = LBound(layers) To UBound(layers)
        r = 6 + idx
        ws.Cells(r, 6).Value = layers(idx)(0)
        ws.Cells(r, 7).Value = layers(idx)(1)
        ws.Cells(r, 6).Interior.Color = RGB(255, 251, 224)
        ws.Cells(r, 7).Interior.Color = RGB(255, 251, 224)
        ws.Cells(r, 6).HorizontalAlignment = xlCenter
        ws.Cells(r, 7).HorizontalAlignment = xlCenter
        ws.Cells(r, 7).NumberFormat = "0.00"
        AddDropDown ws.Cells(r, 6), "=$O$5:$O$11"
        ApplyThinBorders ws.Range(ws.Cells(r, 6), ws.Cells(r, 7))
    Next idx
    ws.Range("F12").Value = "Суммарная длина участков:"
    ws.Range("F12").Font.Bold = True
    ws.Range("G12").Formula = "=SUM(G6:G11)"
    ws.Range("G12").Font.Bold = True
    ws.Range("G12").HorizontalAlignment = xlCenter
    ws.Range("G12").NumberFormat = "0.00"
    ws.Range("F12:G12").Interior.Color = RGB(237, 237, 237)
    ApplyThinBorders ws.Range("F12:G12")

    FormatSectionHeader ws.Range("I4:K4"), "3. РЕЗУЛЬТАТЫ ПРОВЕРОК И АВТОПОДБОР"
    Dim results As Variant
    results = Array( _
        Array("Рекомендуемая мин. штанга (автоподбор, все сечения листа Усилия_CSV)", _
              "=SelectAtlantRod(C5,C7,C9,C10,C11,F6:F11,G6:G11,C12,C13,C17,C18,C19,C20,C8,C21,C14,C15,C16,0,C22,(C23=""Только сталь""),'" & FORCES_SHEET & "'!" & FORCES_RANGE & ")", "-", "General"), _
        Array("K_пр (макс. по сечениям листа Усилия_CSV, иначе по C9:C11)", _
              "=CheckAtlantStrength(C5,C6,C7,C9,C10,C17,C18,C20,C8,C21,(C23=""Только сталь""),'" & FORCES_SHEET & "'!" & FORCES_RANGE & ")", "<= 1,00", "0.000"), _
        Array("K_Q (макс. по сечениям листа Усилия_CSV, иначе по C9:C11)", _
              "=CheckAtlantShearQ(C5,C6,C7,C9,C11,C20,C8,(C23=""Только сталь""),'" & FORCES_SHEET & "'!" & FORCES_RANGE & ")", "<= 1,00", "0.000"), _
        Array("Ширина раскрытия трещин a_crc (макс. по сечениям)", _
              "=CalcAtlantCrackWidth(C5,C6,C7,C9,C10,C17,C18,C20,C21,C22,(C23=""Только сталь""),'" & FORCES_SHEET & "'!" & FORCES_RANGE & ")", "мм", "0.000"), _
        Array("Несущая способность по грунту Fd (боковая поверхность)", _
              "=CalcAtlantSoilLayeredFd(C5,C6,F6:F11,G6:G11,C19,FALSE,C20)", "кН", "0.0"), _
        Array("Допускаемая осевая нагрузка на сваю Ap", _
              "=CalcAtlantSoilLayeredFd(C5,C6,F6:F11,G6:G11,C19,TRUE,C20)", "кН", "0.0"), _
        Array("Горизонтальное перемещение головы сваи u0", _
              "=CalcAtlantHeadDeflection(C5,C6,C7,C11,C10,C13,C14,C15,C16,C18,C20)", "мм", "0.00"))
    r = 5
    For idx = LBound(results) To UBound(results)
        ws.Cells(r, 9).Value = results(idx)(0)
        ws.Cells(r, 10).Formula = results(idx)(1)
        ws.Cells(r, 11).Value = results(idx)(2)
        ws.Cells(r, 10).NumberFormat = results(idx)(3)
        ws.Cells(r, 10).Font.Bold = True
        ws.Cells(r, 10).HorizontalAlignment = xlCenter
        ws.Cells(r, 11).HorizontalAlignment = xlCenter
        ws.Cells(r, 11).Font.Color = RGB(100, 100, 100)
        If idx = 0 Then
            ws.Cells(r, 10).Interior.Color = RGB(226, 239, 218)
        Else
            ws.Cells(r, 10).Interior.Color = RGB(242, 242, 242)
        End If
        ApplyThinBorders ws.Range(ws.Cells(r, 9), ws.Cells(r, 11))
        r = r + 1
    Next idx

    FormatSectionHeader ws.Range("F14:K14"), "4. ПОДРОБНЫЙ РАСЧЕТНЫЙ ОТЧЕТ (ПО СТРОКАМ)"
    Dim rep As String
    rep = "=ReportAtlantPile(C5,C6,C7,C9,C10,C11,F6:F11,G6:G11,C13,C14,C15,C16,C12,C17,C18,C19,C20,C8,C21,C22,"
    For r = 15 To 31
        With ws.Range("F" & r & ":K" & r)
            .Merge
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Name = "Consolas"
            .Font.Size = 9.5
            .Interior.Color = RGB(249, 250, 252)
        End With
        ws.Range("F" & r).Formula = rep & (r - 14) & ",(C23=""Только сталь""))"
    Next r
    ApplyThinBorders ws.Range("F15:K31")

    ws.Range("B25").Value = "Примечания:"
    ws.Range("B25").Font.Bold = True
    ws.Range("B26").Value = "1. K и условия учета продольного изгиба – ориентировочные; принимать по изысканиям и СП 24 (табл. В.1)."
    ws.Range("B27").Value = "2. Fd по СТО п. 6.4.2 – только по боковой поверхности; сопротивление под нижним концом не учитывается."
    ws.Range("B28").Value = "3. Расчет сечения – инженерная модель; результат подлежит проверке в проектной организации."
    ws.Range("B30").Value = "5. Знак N как в CSV: растяжение положительно, сжатие отрицательно; проверки (в т.ч. по всем сечениям) выполняются и для сжатых, и для растянутых свай."
    ws.Range("B29").Value = "4. Если лист «Усилия_CSV» заполнен (макрос CreateAtlantReport), автоподбор и K проверяются по всем его сечениям, а не по C9:C11."
    ws.Range("B26:B30").Font.Color = RGB(100, 100, 100)
    ws.Range("B26:B30").Font.Size = 9

    ws.Calculate
    MsgBox "Расчетный лист «" & sheetName & "» успешно создан!", vbInformation, "Генератор шаблона Атлант"
End Sub

Private Sub PutList(ByVal ws As Worksheet, ByVal col As String, ByVal items As Variant)
    Dim i As Long
    For i = LBound(items) To UBound(items)
        ws.Range(col & (4 + i - LBound(items))).Value = items(i)
    Next i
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

' Список берется из диапазона ячеек (не зависит от разделителя списка в региональных настройках)
Private Sub AddDropDown(ByVal rng As Range, ByVal sourceRef As String)
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=sourceRef
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub
