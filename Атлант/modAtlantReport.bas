Attribute VB_Name = "modAtlantReport"
Option Explicit

' ==============================================================================
' ФОРМИРОВАНИЕ ПОЯСНИТЕЛЬНОЙ ЗАПИСКИ (MS Word) ПО CSV С УСИЛИЯМИ
' Расчет несущей способности сваи «Атлант» по материалу (режим «только сталь»,
' СТО 63317637-001-2019, п. 6.4.1, 6.4.3).
'
' Запуск: Alt+F8 -> CreateAtlantReport -> выбрать CSV (Windows-1251, разделитель «;»).
' Требуется: установленный MS Word; модуль modAtlantPileComplete в этой же книге
' (функция AtlantSteelProp – единый источник характеристик штанги).
' Колонки CSV (нумерация с 0): 3 – элемент, 11 – N, 12 – Qy, 13 – Qz, 14 – Mx, 15 – My, 16 – Mz.
' ==============================================================================

Private gCnt As Long
Private gEl() As Long
Private gN() As Double
Private gNc() As Double
Private gM() As Double
Private gQ() As Double
Private gMy() As Double
Private gMz() As Double
Private gQy() As Double
Private gQz() As Double
Private gMxMax As Double

Private wdApp As Object
Private wdDoc As Object

Private sSqrt As String, sSq As String, sCube As String, sSup4 As String, sPi As String
Private sGam As String, sLe As String, sMul As String, sMin As String, sDot As String
Private sDash As String, sTau As String, sM3 As String

Private Const GAMMA_C As Double = 0.95
Private Const GAMMA_M As Double = 1.5

Private Sub InitSym()
    sSqrt = ChrW(8730): sSq = ChrW(178): sCube = ChrW(179): sSup4 = ChrW(8308)
    sPi = ChrW(960): sGam = ChrW(947): sLe = ChrW(8804): sMul = ChrW(215)
    sMin = ChrW(8722): sDot = ChrW(183): sDash = ChrW(8211): sTau = ChrW(964)
    sM3 = ChrW(8315) & ChrW(179)
End Sub

' число в скобках, если отрицательное (для подстановки под знак степени)
Private Function Pr(ByVal x As Double) As String
    If x < 0# Then Pr = "(" & Format(x, "0.00") & ")" Else Pr = Format(x, "0.00")
End Function

Private Function Fmt_0(ByVal x As Double) As String
    Fmt_0 = Format(x, "0")
End Function
Private Function Fmt_1(ByVal x As Double) As String
    Fmt_1 = Format(x, "0.0")
End Function
Private Function Fmt_2(ByVal x As Double) As String
    Fmt_2 = Format(x, "0.00")
End Function
Private Function Fmt_3(ByVal x As Double) As String
    Fmt_3 = Format(x, "0.000")
End Function

' ------------------------------------------------------------------------------
' ЧТЕНИЕ CSV
' ------------------------------------------------------------------------------

Private Function ReadAllText(ByVal path As String) As String
    On Error GoTo Fallback
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "windows-1251"
    st.Open
    st.LoadFromFile path
    ReadAllText = st.ReadText
    st.Close
    Exit Function
Fallback:
    Dim b() As Byte, ff As Integer
    ff = FreeFile
    Open path For Binary Access Read As #ff
    ReDim b(0 To LOF(ff) - 1)
    Get #ff, , b
    Close #ff
    ReadAllText = StrConv(b, vbUnicode)
End Function

' Проверка числа без зависимости от региональных настроек Windows/Excel (IsNumeric зависит от них)
Private Function IsNum(ByVal s As String) As Boolean
    s = Trim(s)
    If s = "" Then Exit Function
    If s Like "*[!0-9.eE+-]*" Then Exit Function
    IsNum = (s Like "*#*")
End Function

Private Function ParseCsv(ByVal path As String) As Boolean
    Dim txt As String, lines() As String, i As Long, j As Long, f() As String
    txt = ReadAllText(path)
    lines = Split(Replace(txt, vbCr, ""), vbLf)
    ReDim gEl(1 To UBound(lines) + 1)
    ReDim gN(1 To UBound(lines) + 1)
    ReDim gNc(1 To UBound(lines) + 1)
    ReDim gM(1 To UBound(lines) + 1)
    ReDim gQ(1 To UBound(lines) + 1)
    ReDim gMy(1 To UBound(lines) + 1)
    ReDim gMz(1 To UBound(lines) + 1)
    ReDim gQy(1 To UBound(lines) + 1)
    ReDim gQz(1 To UBound(lines) + 1)
    gCnt = 0: gMxMax = 0#
    For i = 0 To UBound(lines)
        f = Split(lines(i), ";")
        If UBound(f) >= 16 Then
            For j = 0 To UBound(f)
                f(j) = Replace(Trim(f(j)), ",", ".")      ' десятичная запятая -> точка (Val понимает только точку)
            Next j
            If IsNum(f(3)) And IsNum(f(11)) And IsNum(f(12)) And IsNum(f(15)) And IsNum(f(16)) Then
                If True Then
                    gCnt = gCnt + 1
                    gEl(gCnt) = CLng(Val(Trim(f(3))))
                    gN(gCnt) = Val(Trim(f(11)))
                    gNc(gCnt) = Abs(gN(gCnt))
                    gQy(gCnt) = Val(Trim(f(12)))
                    gQz(gCnt) = Val(Trim(f(13)))
                    If Abs(Val(Trim(f(14)))) > gMxMax Then gMxMax = Abs(Val(Trim(f(14))))
                    gMy(gCnt) = Val(Trim(f(15)))
                    gMz(gCnt) = Val(Trim(f(16)))
                    gM(gCnt) = Sqr(gMy(gCnt) ^ 2 + gMz(gCnt) ^ 2)
                    gQ(gCnt) = Sqr(gQy(gCnt) ^ 2 + gQz(gCnt) ^ 2)
                End If
            End If
        End If
    Next i
    ParseCsv = (gCnt > 0)
End Function

' ------------------------------------------------------------------------------
' РАСЧЕТ ПО СТАЛИ
' ------------------------------------------------------------------------------

Private Function Prop(ByVal rod As String, ByVal corr As Double, ByVal nm As String) As Double
    Dim v As Variant
    v = AtlantSteelProp(rod, corr, nm)
    If VarType(v) = vbString Then Prop = -1# Else Prop = CDbl(v)
End Function

' K_max, K_q,max и номер самого нагруженного сечения для штанги rod при коррозии corr
Private Function EvalRod(ByVal rod As String, ByVal corr As Double, ByRef worst As Long, _
                         ByRef kmax As Double, ByRef kqmax As Double) As Boolean
    Dim Nu As Double, Mu As Double, Qu As Double, i As Long, k As Double
    Nu = Prop(rod, corr, "Nu"): Mu = Prop(rod, corr, "Mu"): Qu = Prop(rod, corr, "Qu")
    If Nu <= 0# Or Mu <= 0# Or Qu <= 0# Then Exit Function
    kmax = -1#: kqmax = 0#: worst = 1
    For i = 1 To gCnt
        k = gNc(i) / Nu + gM(i) / Mu
        If k > kmax Then kmax = k: worst = i
        If gQ(i) / Qu > kqmax Then kqmax = gQ(i) / Qu
    Next i
    EvalRod = True
End Function

Private Function RodList() As Variant
    RodList = Array("30" & ChrW(1093) & "8", "42" & ChrW(1093) & "8", "42" & ChrW(1093) & "10", _
                    "57" & ChrW(1093) & "6", "57" & ChrW(1093) & "8", "57" & ChrW(1093) & "10", _
                    "73" & ChrW(1093) & "9", "73" & ChrW(1093) & "11", "73" & ChrW(1093) & "13", _
                    "103" & ChrW(1093) & "13", "103" & ChrW(1093) & "26")
End Function

Private Function MinRod(ByVal corr As Double) As String
    Dim rods As Variant, i As Long, w As Long, k As Double, kq As Double
    rods = RodList()
    For i = LBound(rods) To UBound(rods)
        If EvalRod(CStr(rods(i)), corr, w, k, kq) Then
            If k <= 1# And kq <= 1# Then MinRod = CStr(rods(i)): Exit Function
        End If
    Next i
    MinRod = "не подобрана"
End Function

' ------------------------------------------------------------------------------
' ВЫВОД В WORD
' ------------------------------------------------------------------------------

Private Function AddP(ByVal txt As String, Optional ByVal kind As String = "p") As Object
    Dim r As Object, pg As Object, pos As Long
    pos = wdDoc.Content.End - 1
    Set r = wdDoc.Range(pos, pos)
    r.InsertAfter txt & vbCr
    Set pg = wdDoc.Paragraphs(wdDoc.Paragraphs.Count - 1)
    Select Case kind
        Case "h1"
            pg.Style = wdDoc.Styles(-2)
        Case "h2"
            pg.Style = wdDoc.Styles(-3)
        Case "title"
            pg.Alignment = 1
            pg.Range.Font.Bold = True
            pg.Range.Font.Size = 14
        Case "sub"
            pg.Alignment = 1
        Case "cap"
            pg.KeepWithNext = True
            pg.Alignment = 0
            pg.SpaceBefore = 6
        Case "bul"
            pg.LeftIndent = wdApp.CentimetersToPoints(1)
            pg.FirstLineIndent = -wdApp.CentimetersToPoints(0.5)
        Case "sp"
            pg.SpaceAfter = 0
            pg.Range.Font.Size = 4
    End Select
    Set AddP = pg
End Function

Private Sub AddFormula(ByVal txt As String, ByVal num As String)
    Dim pg As Object
    Set pg = AddP(vbTab & txt & vbTab & "(" & num & ")", "p")
    pg.Alignment = 0
    pg.TabStops.ClearAll
    pg.TabStops.Add 226.8, 1
    pg.TabStops.Add 453.5, 2
End Sub

' body: строки через vbCr, ячейки через vbTab (без завершающего vbCr)
Private Sub AddTable(ByVal body As String, ByVal nRows As Long, ByVal nCols As Long, Optional ByVal hlRow As Long = 0)
    Dim pos0 As Long, pos1 As Long, tb As Object
    pos0 = wdDoc.Content.End - 1
    wdDoc.Range(pos0, pos0).InsertAfter body & vbCr
    pos1 = pos0 + Len(body) + 1
    Set tb = wdDoc.Range(pos0, pos1).ConvertToTable(1, nRows, nCols)
    tb.Borders.Enable = True
    tb.Range.Font.Size = 10
    tb.Range.ParagraphFormat.Alignment = 1
    tb.Range.ParagraphFormat.SpaceAfter = 0
    tb.Range.ParagraphFormat.LineSpacingRule = 0
    tb.Range.Cells.VerticalAlignment = 1
    tb.Rows.AllowBreakAcrossPages = False
    tb.Rows(1).Range.Font.Bold = True
    tb.Rows(1).Shading.BackgroundPatternColor = RGB(231, 230, 230)
    tb.Rows(1).HeadingFormat = True
    If hlRow > 0 Then
        tb.Rows(hlRow).Shading.BackgroundPatternColor = RGB(226, 239, 218)
        tb.Rows(hlRow).Range.Font.Bold = True
    End If
    tb.AutoFitBehavior 2
    AddP "", "sp"
End Sub

Private Sub SetupDocument()
    With wdDoc.PageSetup
        .PaperSize = 7
        .LeftMargin = wdApp.CentimetersToPoints(3)
        .RightMargin = wdApp.CentimetersToPoints(2)
        .TopMargin = wdApp.CentimetersToPoints(2)
        .BottomMargin = wdApp.CentimetersToPoints(2)
    End With
    With wdDoc.Styles(-1)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .ParagraphFormat.Alignment = 3
        .ParagraphFormat.SpaceAfter = 6
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.LineSpacingRule = 5
        .ParagraphFormat.LineSpacing = 15
    End With
    With wdDoc.Styles(-2)
        .Font.Name = "Times New Roman": .Font.Size = 14: .Font.Bold = True: .Font.Color = 0
        .ParagraphFormat.Alignment = 0: .ParagraphFormat.SpaceBefore = 14: .ParagraphFormat.SpaceAfter = 6
        .ParagraphFormat.KeepWithNext = True
    End With
    With wdDoc.Styles(-3)
        .Font.Name = "Times New Roman": .Font.Size = 12: .Font.Bold = True: .Font.Color = 0
        .ParagraphFormat.Alignment = 0: .ParagraphFormat.SpaceBefore = 10: .ParagraphFormat.SpaceAfter = 4
        .ParagraphFormat.KeepWithNext = True
    End With
    wdDoc.Sections(1).Footers(1).PageNumbers.Add 1, True
End Sub

' ------------------------------------------------------------------------------
' ГЛАВНЫЙ МАКРОС
' ------------------------------------------------------------------------------

Public Sub CreateAtlantReport()
    On Error GoTo EH
    InitSym
    Dim path As String
    With Application.FileDialog(3)
        .Title = "Выберите CSV с усилиями в элементах сваи"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "CSV", "*.csv"
        If .Show <> -1 Then Exit Sub
        path = .SelectedItems(1)
    End With
    If Not ParseCsv(path) Then
        MsgBox "В файле не найдено строк с усилиями (ожидаются колонки: элемент, N, Qy, Qz, Mx, My, Mz).", vbExclamation
        Exit Sub
    End If

    ' коррозия: по умолчанию из листа расчета (C20), иначе 0
    Dim corrDef As String, corrIn As String, corr As Double
    corrDef = "0"
    On Error Resume Next
    corrDef = CStr(ThisWorkbook.Worksheets("Расчет_Сваи_Атлант").Range("C20").Value)
    On Error GoTo EH
    corrIn = InputBox("Глубина коррозии на сторону, мм (0 – без коррозии или при наличии защиты по п. 5.3.3 СТО):", _
                      "Параметры расчета", corrDef)
    If corrIn = "" Then Exit Sub
    corr = Val(Replace(corrIn, ",", "."))

    ' подбор
    Dim rods As Variant, i As Long, j As Long, w As Long, k As Double, kq As Double
    rods = RodList()
    Dim chosen As String: chosen = MinRod(corr)
    If chosen = "не подобрана" Then
        MsgBox "Ни один типоразмер табл. 5.1 не удовлетворяет условиям прочности при заданных усилиях.", vbExclamation
        Exit Sub
    End If
    Dim first As String: first = CStr(rods(0))
    Dim wFirst As Long, kFirst As Double, kqFirst As Double
    EvalRod first, corr, wFirst, kFirst, kqFirst

    Dim wCh As Long, kCh As Double, kqCh As Double
    EvalRod chosen, corr, wCh, kCh, kqCh
    Dim Nu As Double, Mu As Double, Qu As Double, RyD As Double, RyN As Double, A0 As Double, Aef As Double
    Dim Wm As Double, Dout As Double, Din As Double, AsK As Double, AsEf As Double, Deff As Double
    Nu = Prop(chosen, corr, "Nu"): Mu = Prop(chosen, corr, "Mu"): Qu = Prop(chosen, corr, "Qu")
    RyD = Prop(chosen, corr, "Ry"): RyN = Prop(chosen, corr, "Ryn"): A0 = Prop(chosen, corr, "A0")
    Aef = Prop(chosen, corr, "A"): Wm = Prop(chosen, corr, "W"): Dout = Prop(chosen, corr, "Dout")
    Din = Prop(chosen, corr, "Din"): AsK = Prop(chosen, 0#, "As")
    AsEf = Prop(chosen, corr, "As"): Deff = Dout - 2# * corr

    ' максимумы
    Dim ixN As Long, ixM As Long, ixQ As Long
    ixN = 1: ixM = 1: ixQ = 1
    For i = 2 To gCnt
        If gNc(i) > gNc(ixN) Then ixN = i
        If gM(i) > gM(ixM) Then ixM = i
        If gQ(i) > gQ(ixQ) Then ixQ = i
    Next i

    ' группы элементов по сотням
    Dim gKey(1 To 200) As Long, gC(1 To 200) As Long, gMin(1 To 200) As Long, gMax(1 To 200) As Long
    Dim gNm(1 To 200) As Double, gMm(1 To 200) As Double, gQm(1 To 200) As Double
    Dim nG As Long, gi As Long, found As Boolean
    For i = 1 To gCnt
        found = False
        For gi = 1 To nG
            If gKey(gi) = gEl(i) \ 100 Then found = True: Exit For
        Next gi
        If Not found Then
            nG = nG + 1: gi = nG: gKey(gi) = gEl(i) \ 100: gMin(gi) = gEl(i): gMax(gi) = gEl(i)
        End If
        gC(gi) = gC(gi) + 1
        If gEl(i) < gMin(gi) Then gMin(gi) = gEl(i)
        If gEl(i) > gMax(gi) Then gMax(gi) = gEl(i)
        If gNc(i) > gNm(gi) Then gNm(gi) = gNc(i)
        If gM(i) > gMm(gi) Then gMm(gi) = gM(i)
        If gQ(i) > gQm(gi) Then gQm(gi) = gQ(i)
    Next i

    ' --- документ Word ---
    Set wdApp = CreateObject("Word.Application")
    Set wdDoc = wdApp.Documents.Add
    SetupDocument
    Dim s As String, tbl As String
    Dim ccTxt As String
    If corr > 0# Then
        ccTxt = "Коррозия учтена: уменьшение наружного диаметра штанги на " & Fmt_1(2# * corr) & " мм (глубина коррозии " & Fmt_1(corr) & " мм на сторону, п. 5.3.4 СТО)."
    Else
        ccTxt = "Коррозия в основном расчете не учитывается (временная конструкция либо предусмотрена защита по п. 5.3.3 СТО); чувствительность к коррозии дана в разделе 5."
    End If

    AddP "Расчет несущей способности сваи по материалу", "title"
    AddP "Винтовая анкерная штанга «Атлант» (СТО 63317637-001-2019)", "sub"

    AddP "1. Исходные данные", "h1"
    AddP "Внутренние усилия в элементах сваи приняты из файла «" & Mid(path, InStrRev(path, "\") + 1) & "». В файле " & gCnt & _
         " расчетных сечений, объединенных в " & nG & " групп(ы) элементов. Нумерация элементов в таблицах соответствует нумерации в файле."
    AddP "Принятые обозначения и знаки: N " & sDash & " продольная сила (в файле сжатие отрицательно, в расчете используется модуль |N|); " & _
         "My, Mz " & sDash & " изгибающие моменты в двух плоскостях; Qy, Qz " & sDash & " поперечные силы; наибольший по модулю крутящий момент Mx в файле " & _
         "равен " & Fmt_2(gMxMax) & " кН" & sDot & "м. Усилия приняты как расчетные."
    AddP "Равнодействующие усилия в сечении:"
    AddFormula "M = " & sSqrt & "(My" & sSq & " + Mz" & sSq & "),   Q = " & sSqrt & "(Qy" & sSq & " + Qz" & sSq & ")", "1"
    AddP "Таблица 1 " & sDash & " Максимальные усилия по группам элементов", "cap"
    tbl = "Группа элементов" & vbTab & "Сечений, шт." & vbTab & "|N|, кН" & vbTab & "M, кН" & sDot & "м" & vbTab & "Q, кН"
    For gi = 1 To nG
        tbl = tbl & vbCr & gMin(gi) & sDash & gMax(gi) & vbTab & gC(gi) & vbTab & Fmt_2(gNm(gi)) & vbTab & Fmt_2(gMm(gi)) & vbTab & Fmt_2(gQm(gi))
    Next gi
    AddTable tbl, nG + 1, 5
    AddP "Максимальные значения по всему массиву: |N| = " & Fmt_2(gNc(ixN)) & " кН (элемент " & gEl(ixN) & "); M = " & Fmt_2(gM(ixM)) & _
         " кН" & sDot & "м (элемент " & gEl(ixM) & "); Q = " & Fmt_2(gQ(ixQ)) & " кН (элемент " & gEl(ixQ) & ")."

    AddP "2. Нормативная основа и допущения", "h1"
    AddP "Несущая способность по материалу определена по СТО 63317637-001-2019: характеристики штанг " & sDash & " таблица 5.1 (п. 5.1.6); " & _
         "коэффициент работы составной тяги " & sGam & "с = 0,95 (п. 6.4.1); коэффициент надежности по прочности тяги " & sGam & "m = 1,5 (п. 6.4.3)."
    AddP sDash & " Работа сечения учитывается только по стальной штанге (трубе); вклад инъекционного раствора и бокового отпора грунта не учитывается, что идет в запас.", "bul"
    AddP sDash & " Штанга считается раскрепленной по длине грунтом и раствором, расчетная длина для проверки устойчивости не вводится. Если часть сваи работает на свободной длине или в слабых грунтах, устойчивость проверяется отдельно.", "bul"
    AddP sDash & " Совместное действие N и M проверяется линейным условием взаимодействия по упругому моменту сопротивления (запас по сравнению с пластическим расчетом).", "bul"
    AddP sDash & " Обозначения по СП 16.13330: Ryn " & sDash & " нормативное, Ry " & sDash & " расчетное сопротивление стали. Нормативное сопротивление принято как Ryn = As/A0, где As " & sDash & _
         " несущая способность по материалу из табл. 5.1, A0 " & sDash & " номинальная площадь сечения штанги (без коррозии); расчетное Ry = " & sGam & "с" & sDot & "Ryn/" & sGam & "m, значения " & sGam & "с и " & sGam & _
         "m приняты по СТО. Расчетное сопротивление срезу принято 0,58" & sDot & "Ry по аналогии с СП 16.13330 (принято проектировщиком).", "bul"
    AddP sDash & " " & ccTxt, "bul"

    AddP "3. Расчетные зависимости", "h1"
    AddP "Предельная осевая сила и расчетное сопротивление стали:"
    AddFormula "Nu = " & sGam & "с " & sDot & " As,эфф / " & sGam & "m,    Ry = " & sGam & "с " & sDot & " Ryn / " & sGam & "m", "2"
    AddP "где Ryn = As / A0 " & sDash & " нормативное сопротивление по номинальным данным табл. 5.1 (As " & sDash & " несущая способность по материалу, кН; A0 " & sDash & _
         " номинальная площадь сечения, мм" & sSq & "; Ryn получается в кН/мм" & sSq & ", 1 кН/мм" & sSq & " = 1000 МПа); As,эфф = Ryn " & sDot & " A " & sDash & _
         " несущая способность штанги с учетом коррозии (без коррозии As,эфф = As); A и W " & sDash & " площадь сечения и момент сопротивления штанги с учетом коррозии (без коррозии A = A0)."
    AddP "Предельный изгибающий момент и предельная поперечная сила (трубчатое сечение, " & sTau & "max = 2Q/A):"
    AddFormula "Mu = Ry " & sDot & " W,    W = " & sPi & " (D" & sSup4 & " " & sMin & " d" & sSup4 & ") / (32 " & sDot & " D)", "3"
    AddFormula "Qu = 0,58 " & sDot & " Ry " & sDot & " A / 2", "4"
    AddP "Условия прочности:"
    AddFormula "K = |N| / Nu + M / Mu " & sLe & " 1,       Kq = Q / Qu " & sLe & " 1", "5"

    AddP "4. Результаты расчета", "h1"
    AddP "4.1. Подбор минимального типоразмера штанги", "h2"
    AddP "Проверка выполнена для всех " & gCnt & " сечений по типоразмерам таблицы 5.1 в порядке возрастания несущей способности. " & _
         "В таблице 2 приведены наиболее нагруженное сечение каждого типоразмера и коэффициенты использования."
    AddP "Таблица 2 " & sDash & " Подбор типоразмера штанги", "cap"
    tbl = "Штанга" & vbTab & "D" & sMul & "d, мм" & vbTab & "Nu, кН" & vbTab & "Mu, кН" & sDot & "м" & vbTab & "Qu, кН" & vbTab & "Критич. элемент" & vbTab & "K" & vbTab & "Kq" & vbTab & "Результат"
    Dim hl As Long, okr As String
    For i = LBound(rods) To UBound(rods)
        If EvalRod(CStr(rods(i)), corr, w, k, kq) Then
            If k <= 1# And kq <= 1# Then okr = "проходит" Else okr = "не проходит"
            tbl = tbl & vbCr & rods(i) & vbTab & Fmt_0(Prop(CStr(rods(i)), corr, "Dout")) & sMul & Fmt_0(Prop(CStr(rods(i)), corr, "Din")) & vbTab & _
                  Fmt_1(Prop(CStr(rods(i)), corr, "Nu")) & vbTab & Fmt_3(Prop(CStr(rods(i)), corr, "Mu")) & vbTab & Fmt_1(Prop(CStr(rods(i)), corr, "Qu")) & vbTab & _
                  gEl(w) & vbTab & Fmt_3(k) & vbTab & Fmt_3(kq) & vbTab & okr
        Else
            tbl = tbl & vbCr & rods(i) & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "сечение съедено коррозией"
        End If
        If CStr(rods(i)) = chosen Then hl = i - LBound(rods) + 2
    Next i
    AddTable tbl, UBound(rods) - LBound(rods) + 2, 9, hl
    If kFirst > 1# And chosen <> first Then
        AddP "Штанга " & first & " не удовлетворяет условию (5): в элементе " & gEl(wFirst) & " коэффициент K = " & Fmt_3(kFirst) & _
             " > 1. Минимальный типоразмер, удовлетворяющий всем проверкам, " & sDash & " штанга " & chosen & "."
    Else
        AddP "Минимальный типоразмер таблицы 5.1 " & sDash & " штанга " & chosen & " " & sDash & " удовлетворяет всем проверкам."
    End If

    AddP "4.2. Проверка штанги " & chosen & " в расчетном сечении", "h2"
    AddP "Наиболее нагруженное сечение " & sDash & " элемент " & gEl(wCh) & ": N = " & Fmt_2(gNc(wCh)) & " кН (сжатие), My = " & Fmt_2(gMy(wCh)) & _
         " кН" & sDot & "м, Mz = " & Fmt_2(gMz(wCh)) & " кН" & sDot & "м, Qy = " & Fmt_2(gQy(wCh)) & " кН, Qz = " & Fmt_2(gQz(wCh)) & " кН."
    If corr > 0# Then
        AddP "Геометрия штанги " & chosen & " (номинал, без коррозии): D = " & Fmt_0(Dout) & " мм, d = " & Fmt_0(Din) & " мм, A0 = " & Fmt_1(A0) & " мм" & sSq & _
             ", As = " & Fmt_0(AsK) & " кН (табл. 5.1)."
        AddP "С учетом коррозии (" & Fmt_1(corr) & " мм на сторону): Dэфф = D " & sMin & " 2" & sDot & Fmt_1(corr) & " = " & Fmt_1(Deff) & " мм; A = " & Fmt_1(Aef) & _
             " мм" & sSq & "; W = " & Fmt_0(Wm) & " мм" & sCube & "; As,эфф = Ryn " & sDot & " A = " & Format(RyN / 1000#, "0.0000") & " " & sDot & " " & Fmt_1(Aef) & " = " & Fmt_1(AsEf) & " кН."
    Else
        AddP "Геометрия штанги " & chosen & " (коррозия не учитывается): D = " & Fmt_0(Dout) & " мм, d = " & Fmt_0(Din) & " мм, A = A0 = " & Fmt_1(A0) & " мм" & sSq & _
             ", As = As,эфф = " & Fmt_0(AsK) & " кН, W = " & Fmt_0(Wm) & " мм" & sCube & "."
    End If
    AddP "Ryn = As / A0 = " & Fmt_0(AsK) & " / " & Fmt_1(A0) & " = " & Format(RyN / 1000#, "0.0000") & " кН/мм" & sSq & " = " & Fmt_1(RyN) & " МПа; Ry = 0,95 " & sDot & " " & Fmt_1(RyN) & " / 1,5 = " & Fmt_1(RyD) & " МПа."
    AddP "Nu = 0,95 " & sDot & " " & Fmt_1(AsEf) & " / 1,5 = " & Fmt_1(Nu) & " кН."
    AddP "Mu = Ry " & sDot & " W = " & Fmt_1(RyD) & " " & sDot & " " & Fmt_0(Wm) & " = " & Fmt_0(RyD * Wm) & " Н" & sDot & "мм = " & Fmt_3(Mu) & " кН" & sDot & "м."
    AddP "Qu = 0,58 " & sDot & " Ry " & sDot & " A / 2 = 0,58 " & sDot & " " & Fmt_1(RyD) & " " & sDot & " " & Fmt_1(Aef) & " / 2 = " & Fmt_0(0.58 * RyD * Aef / 2#) & " Н = " & Fmt_1(Qu) & " кН."
    AddP "M = " & sSqrt & "(" & Pr(gMy(wCh)) & sSq & " + " & Pr(gMz(wCh)) & sSq & ") = " & Fmt_2(gM(wCh)) & " кН" & sDot & "м;   Q = " & sSqrt & "(" & _
         Pr(gQy(wCh)) & sSq & " + " & Pr(gQz(wCh)) & sSq & ") = " & Fmt_2(gQ(wCh)) & " кН."
    AddP "K = " & Fmt_2(gNc(wCh)) & " / " & Fmt_1(Nu) & " + " & Fmt_2(gM(wCh)) & " / " & Fmt_3(Mu) & " = " & Fmt_3(gNc(wCh) / Nu) & " + " & Fmt_3(gM(wCh) / Mu) & _
         " = " & Fmt_3(kCh) & " " & sLe & " 1 " & sDash & " условие выполнено;   Kq = " & Fmt_2(gQ(wCh)) & " / " & Fmt_1(Qu) & " = " & Fmt_3(kqCh) & " " & sLe & " 1 " & sDash & " условие выполнено."
    AddP "Максимальная осевая сила " & Fmt_2(gNc(ixN)) & " кН (элемент " & gEl(ixN) & ") составляет " & Fmt_3(gNc(ixN) / Nu) & " от Nu. Результаты по всем сечениям приведены в приложении А."

    AddP "5. Чувствительность к коррозии (п. 5.3.4 СТО)", "h1"
    AddP "Для постоянных конструкций без дополнительной антикоррозионной защиты уменьшение наружного диаметра принято на удвоенную глубину коррозии за 60 лет " & _
         "(0,9 / 1,5 / 2,9 мм для неагрессивных / среднеагрессивных / агрессивных грунтов)."
    AddP "Таблица 3 " & sDash & " Штанга " & chosen & " с учетом коррозии и минимальный типоразмер для каждой глубины коррозии", "cap"
    Dim dl As Variant, mrs(0 To 3) As String
    tbl = "Глубина коррозии, мм" & vbTab & "A, мм" & sSq & vbTab & "Nu, кН" & vbTab & "Mu, кН" & sDot & "м" & vbTab & "K" & vbTab & "Результат" & vbTab & "Мин. штанга без защиты"
    j = 0
    For Each dl In Array(0#, 0.9, 1.5, 2.9)
        mrs(j) = MinRod(CDbl(dl))
        If EvalRod(chosen, CDbl(dl), w, k, kq) Then
            If k <= 1# And kq <= 1# Then okr = "проходит" Else okr = "не проходит"
            tbl = tbl & vbCr & Fmt_1(CDbl(dl)) & vbTab & Fmt_1(Prop(chosen, CDbl(dl), "A")) & vbTab & Fmt_1(Prop(chosen, CDbl(dl), "Nu")) & vbTab & _
                  Fmt_3(Prop(chosen, CDbl(dl), "Mu")) & vbTab & Fmt_3(k) & vbTab & okr & vbTab & mrs(j)
        Else
            tbl = tbl & vbCr & Fmt_1(CDbl(dl)) & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "-" & vbTab & "не проходит" & vbTab & mrs(j)
        End If
        j = j + 1
    Next dl
    AddTable tbl, 5, 7
    AddP "Без защиты штанга " & chosen & " допустима при глубине коррозии, для которой в таблице 3 указан результат «проходит». Для остальных значений без защиты " & _
         "требуется штанга, указанная в последней колонке (0,9 мм " & sDash & " " & mrs(1) & "; 1,5 мм " & sDash & " " & mrs(2) & "; 2,9 мм " & sDash & " " & mrs(3) & _
         "). Вместо увеличения типоразмера может быть принята дополнительная защита по п. 5.3.3 (цинкование, пластиковая труба)."

    AddP "6. Вывод", "h1"
    AddP "По несущей способности по материалу минимально допустимым типоразмером является винтовая анкерная штанга " & chosen & ". Максимальный коэффициент использования K = " & _
         Fmt_3(kCh) & " (элемент " & gEl(wCh) & "), по поперечной силе Kq = " & Fmt_3(kqCh) & "."

    Dim pgA As Object
    Set pgA = AddP("Приложение А. Проверка штанги " & chosen & " по всем сечениям", "h1")
    pgA.PageBreakBefore = True
    AddP "Выделено наиболее нагруженное сечение. Nu = " & Fmt_1(Nu) & " кН; Mu = " & Fmt_3(Mu) & " кН" & sDot & "м; Qu = " & Fmt_1(Qu) & " кН."
    tbl = "Элемент" & vbTab & "|N|, кН" & vbTab & "M, кН" & sDot & "м" & vbTab & "Q, кН" & vbTab & "|N|/Nu" & vbTab & "M/Mu" & vbTab & "K" & vbTab & "Q/Qu"
    For i = 1 To gCnt
        tbl = tbl & vbCr & gEl(i) & vbTab & Fmt_2(gNc(i)) & vbTab & Fmt_2(gM(i)) & vbTab & Fmt_2(gQ(i)) & vbTab & Fmt_3(gNc(i) / Nu) & vbTab & _
              Fmt_3(gM(i) / Mu) & vbTab & Fmt_3(gNc(i) / Nu + gM(i) / Mu) & vbTab & Fmt_3(gQ(i) / Qu)
    Next i
    AddTable tbl, gCnt + 1, 8, wCh + 1

    ' сохранение рядом с CSV
    Dim outPath As String
    outPath = Left(path, InStrRev(path, "\")) & "Расчет_сваи_Атлант_по_материалу.docx"
    On Error Resume Next
    wdDoc.SaveAs2 outPath, 16
    On Error GoTo EH
    wdApp.Visible = True
    wdApp.Activate
    MsgBox "Записка сформирована: подобрана штанга " & chosen & "." & vbCrLf & "Прочитано сечений из CSV: " & gCnt & vbCrLf & "Файл: " & outPath, vbInformation, "Атлант: записка"
    Exit Sub
EH:
    MsgBox "Ошибка формирования записки: " & Err.Description, vbExclamation
    On Error Resume Next
    If Not wdApp Is Nothing Then wdApp.Visible = True
End Sub
