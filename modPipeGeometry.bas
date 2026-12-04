Attribute VB_Name = "modPipeGeometry"
Option Explicit

' Универсальный парсер сечения:
' isRect = True -> профильная труба (p1 = H, p2 = B, p3 = t)
' isRect = False -> круглая труба (p1 = D, p2 = t, p3 = 0)
Private Function ParseSection(ByVal txt As String, ByRef isRect As Boolean, _
                              ByRef p1 As Double, ByRef p2 As Double, ByRef p3 As Double) As Boolean
    Dim regex As Object
    Dim matches As Object
    Dim cleanTxt As String
    
    cleanTxt = Replace(txt, ",", ".")
    
    Set regex = CreateObject("VBScript.RegExp")
    regex.IgnoreCase = True
    regex.Global = False
    
    ' 1. Профильная труба HxBxt (например, 60х40х3 или 80*80*4)
    regex.Pattern = "(\d+(?:\.\d+)?)\s*[xх\*]\s*(\d+(?:\.\d+)?)\s*[xх\*]\s*(\d+(?:\.\d+)?)"
    If regex.Test(cleanTxt) Then
        Set matches = regex.Execute(cleanTxt)
        p1 = val(matches(0).SubMatches(0)) ' Высота H
        p2 = val(matches(0).SubMatches(1)) ' Ширина B
        p3 = val(matches(0).SubMatches(2)) ' Толщина t
        If p1 > 0 And p2 > 0 And p3 > 0 And (2 * p3 < p1) And (2 * p3 < p2) Then
            isRect = True
            ParseSection = True
            Exit Function
        End If
    End If
    
    ' 2. Круглая труба Dxt (например, O102х6 или 57x3.5)
    regex.Pattern = "(\d+(?:\.\d+)?)\s*[xх\*]\s*(\d+(?:\.\d+)?)"
    If regex.Test(cleanTxt) Then
        Set matches = regex.Execute(cleanTxt)
        p1 = val(matches(0).SubMatches(0)) ' Диаметр D
        p2 = val(matches(0).SubMatches(1)) ' Толщина t
        p3 = 0
        If p1 > 0 And p2 > 0 And (2 * p2 < p1) Then
            isRect = False
            ParseSection = True
            Exit Function
        End If
    End If
    
    ParseSection = False
End Function

' Возвращает диаметр круглой трубы
Public Function GetPipeDiameter(ByVal txt As String) As Double
    Dim isRect As Boolean
    Dim p1 As Double, p2 As Double, p3 As Double
    
    If ParseSection(txt, isRect, p1, p2, p3) Then
        If Not isRect Then
            GetPipeDiameter = p1
            Exit Function
        End If
    End If
    
    GetPipeDiameter = 0
End Function

' Определение наружного радиуса скругления R по ГОСТ 30245-2012
Private Function GetOuterRadius(ByVal t As Double) As Double
    If t <= 6 Then
        GetOuterRadius = 2 * t
    ElseIf t <= 10 Then
        GetOuterRadius = 2.5 * t
    Else
        GetOuterRadius = 3 * t
    End If
End Function

' Расчет момента инерции прямоугольной трубы с учетом скруглений (по формулам ГОСТ 30245)
Private Function CalcRectInertia(ByVal H As Double, ByVal B As Double, ByVal t As Double, ByVal useRadius As Boolean) As Double
    Dim R As Double, r_in As Double, pi As Double
    Dim I_rect As Double, dI_corners As Double
    Dim yc_out As Double, yc_in As Double
    
    I_rect = (B * (H ^ 3) - (B - 2 * t) * ((H - 2 * t) ^ 3)) / 12
    
    If Not useRadius Then
        CalcRectInertia = I_rect
        Exit Function
    End If
    
    R = GetOuterRadius(t)
    ' Проверка, чтобы радиус скругления не превышал половину меньшей стороны
    If 2 * R >= H Or 2 * R >= B Then
        CalcRectInertia = I_rect
        Exit Function
    End If
    
    r_in = R - t
    pi = WorksheetFunction.pi()
    
    ' Вычитаем 4 угловых выреза (разница между квадратом R x R и четвертью круга радиуса R)
    ' Центроид выреза от центра круга: c = 4*R / (3*pi) -> от центра дуги к вершине угла: R - 4*R/(3*pi)
    yc_out = (H / 2 - R) + (4 * R / (3 * pi)) ' Не используется напрямую, считаем через разность квадрата и сектора:
    
    ' Момент инерции 4-х углов (квадрат минус сектор) относительно оси X:
    Dim I_sq_out As Double, I_sec_out As Double
    Dim I_sq_in As Double, I_sec_in As Double
    
    ' Для наружного контура (вычитаем из полного прямоугольника 4 угловых обрезка)
    I_sq_out = 4 * ((R ^ 4) / 12 + (R ^ 2) * ((H / 2 - R / 2) ^ 2))
    I_sec_out = 4 * ((pi / 16 - 4 / (9 * pi)) * (R ^ 4) + (pi * (R ^ 2) / 4) * ((H / 2 - R + 4 * R / (3 * pi)) ^ 2))
    
    ' Для внутреннего контура (прибавляем 4 угловых обрезка, т.к. вычитаем меньшую полость)
    I_sq_in = 4 * ((r_in ^ 4) / 12 + (r_in ^ 2) * (((H - 2 * t) / 2 - r_in / 2) ^ 2))
    I_sec_in = 4 * ((pi / 16 - 4 / (9 * pi)) * (r_in ^ 4) + (pi * (r_in ^ 2) / 4) * (((H - 2 * t) / 2 - r_in + 4 * r_in / (3 * pi)) ^ 2))
    
    CalcRectInertia = I_rect - (I_sq_out - I_sec_out) + (I_sq_in - I_sec_in)
End Function

' ================= ОСНОВНЫЕ ФУНКЦИИ ДЛЯ EXCEL =================
' Параметр useRadius (необязательный): True (по умолчанию) - по ГОСТ 30245 со скруглениями; False - без скруглений

' 1. Площадь поперечного сечения A (мм2)
Public Function PipeArea(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeArea.VB_Description = "Вычисляет площадь поперечного сечения A (мм?) круглой или профильной трубы."
Attribute PipeArea.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    Dim R As Double, r_in As Double, A_rect As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeArea = CVErr(xlErrValue)
        Exit Function
    End If
    
    If isRect Then
        A_rect = p1 * p2 - (p1 - 2 * p3) * (p2 - 2 * p3)
        If useRadius Then
            R = GetOuterRadius(p3)
            If 2 * R < p1 And 2 * R < p2 Then
                r_in = R - p3
                ' Вычитаем 4 угловых разности (квадрат минус четверть круга)
                PipeArea = A_rect - (4 - WorksheetFunction.pi()) * (R ^ 2 - r_in ^ 2)
                Exit Function
            End If
        End If
        PipeArea = A_rect
    Else
        PipeArea = WorksheetFunction.pi() * (p1 ^ 2 - (p1 - 2 * p2) ^ 2) / 4
    End If
End Function

' 2. Осевой момент инерции Ix (мм4)
Public Function PipeIx(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeIx.VB_Description = "Вычисляет осевой момент инерции Ix (мм?) относительно главной горизонтальной оси X."
Attribute PipeIx.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeIx = CVErr(xlErrValue)
        Exit Function
    End If
    
    If isRect Then
        PipeIx = CalcRectInertia(p1, p2, p3, useRadius)
    Else
        PipeIx = WorksheetFunction.pi() * (p1 ^ 4 - (p1 - 2 * p2) ^ 4) / 64
    End If
End Function

' 3. Осевой момент инерции Iy (мм4)
Public Function PipeIy(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeIy.VB_Description = "Вычисляет осевой момент инерции Iy (мм?) относительно вертикальной оси Y."
Attribute PipeIy.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeIy = CVErr(xlErrValue)
        Exit Function
    End If
    
    If isRect Then
        ' Меняем местами H (p1) и B (p2)
        PipeIy = CalcRectInertia(p2, p1, p3, useRadius)
    Else
        ' Для круглой трубы Iy = Ix
        PipeIy = WorksheetFunction.pi() * (p1 ^ 4 - (p1 - 2 * p2) ^ 4) / 64
    End If
End Function

' 4. Момент сопротивления Wx (мм3)
Public Function PipeWx(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeWx.VB_Description = "Вычисляет момент сопротивления Wx (мм?) относительно оси X."
Attribute PipeWx.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeWx = CVErr(xlErrValue)
        Exit Function
    End If
    
    PipeWx = PipeIx(cellText, useRadius) / (p1 / 2)
End Function

' 5. Момент сопротивления Wy (мм3)
Public Function PipeWy(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeWy.VB_Description = "Вычисляет момент сопротивления Wy (мм?) относительно оси Y."
Attribute PipeWy.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeWy = CVErr(xlErrValue)
        Exit Function
    End If
    
    If isRect Then
        PipeWy = PipeIy(cellText, useRadius) / (p2 / 2)
    Else
        PipeWy = PipeIx(cellText, useRadius) / (p1 / 2)
    End If
End Function

' 6. Радиус инерции ix (мм)
Public Function PipeRadiusX(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeRadiusX.VB_Description = "Вычисляет радиус инерции ix (мм) относительно оси X."
Attribute PipeRadiusX.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim A As Variant, Ix As Variant
    A = PipeArea(cellText, useRadius)
    Ix = PipeIx(cellText, useRadius)
    If IsError(A) Or IsError(Ix) Then
        PipeRadiusX = CVErr(xlErrValue)
    Else
        PipeRadiusX = Sqr(Ix / A)
    End If
End Function

' 7. Радиус инерции iy (мм)
Public Function PipeRadiusY(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeRadiusY.VB_Description = "Вычисляет радиус инерции iy (мм) относительно оси Y."
Attribute PipeRadiusY.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim A As Variant, Iy As Variant
    A = PipeArea(cellText, useRadius)
    Iy = PipeIy(cellText, useRadius)
    If IsError(A) Or IsError(Iy) Then
        PipeRadiusY = CVErr(xlErrValue)
    Else
        PipeRadiusY = Sqr(Iy / A)
    End If
End Function

' 8. Теоретическая масса 1 п.м. (кг/м)
Public Function PipeWeight(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeWeight.VB_Description = "Вычисляет теоретическую массу 1 погонного метра трубы (кг/м) при плотности 7850 кг/м?."
Attribute PipeWeight.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim A As Variant
    A = PipeArea(cellText, useRadius)
    If IsError(A) Then
        PipeWeight = A
    Else
        PipeWeight = A * 0.00785
    End If
End Function

' 9. Момент инерции при кручении It (мм4) для замкнутых профилей
' useRadius = True (по умолчанию) - по ГОСТ 30245 со скруглениями; False - без скруглений
Public Function PipeIt(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeIt.VB_Description = "Вычисляет момент инерции при кручении It (мм?) для замкнутого профиля по ГОСТ 30245."
Attribute PipeIt.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    Dim R As Double, r_mid As Double, pi As Double
    Dim A_mid As Double, L_mid As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeIt = CVErr(xlErrValue)
        Exit Function
    End If
    
    pi = WorksheetFunction.pi()
    
    If Not isRect Then
        ' Круглая труба: полярный момент инерции Ip = pi * (D^4 - d^4) / 32
        PipeIt = pi * (p1 ^ 4 - (p1 - 2 * p2) ^ 4) / 32
    Else
        ' Профильная труба H x B x t (формула Бредта с уточнением по ГОСТ 30245-2012 / EN 10219)
        ' p1 = H, p2 = B, p3 = t
        If useRadius Then
            R = GetOuterRadius(p3)
            If 2 * R < p1 And 2 * R < p2 Then
                ' Радиус по срединной линии стенки
                r_mid = R - p3 / 2
                ' Площадь, ограниченная срединным контуром с учетом скруглений
                A_mid = (p1 - p3) * (p2 - p3) - (4 - pi) * (r_mid ^ 2)
                ' Периметр срединного контура
                L_mid = 2 * ((p1 - p3) + (p2 - p3)) - (8 - 2 * pi) * r_mid
                ' Формула ГОСТ 30245-2012 (Приложение Б)
                PipeIt = (4 * (A_mid ^ 2) * p3) / L_mid + (L_mid * (p3 ^ 3)) / 3
                Exit Function
            End If
        End If
        
        ' Вариант без скруглений (useRadius = False)
        A_mid = (p1 - p3) * (p2 - p3)
        L_mid = 2 * ((p1 - p3) + (p2 - p3))
        PipeIt = (4 * (A_mid ^ 2) * p3) / L_mid + (L_mid * (p3 ^ 3)) / 3
    End If
End Function

' 10. Момент сопротивления при кручении Wt (мм3) для замкнутых профилей
' useRadius = True (по умолчанию) - по ГОСТ 30245 со скруглениями; False - без скруглений
Public Function PipeWt(ByVal cellText As String, Optional ByVal useRadius As Boolean = True) As Variant
Attribute PipeWt.VB_Description = "Вычисляет момент сопротивления при кручении Wt (мм?) для замкнутого профиля по ГОСТ 30245."
Attribute PipeWt.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim isRect As Boolean, p1 As Double, p2 As Double, p3 As Double
    Dim R As Double, r_mid As Double, pi As Double
    Dim A_mid As Double, L_mid As Double, It As Double
    
    If Not ParseSection(cellText, isRect, p1, p2, p3) Then
        PipeWt = CVErr(xlErrValue)
        Exit Function
    End If
    
    pi = WorksheetFunction.pi()
    It = PipeIt(cellText, useRadius)
    
    If Not isRect Then
        ' Круглая труба: Wp = Ip / (D / 2) = pi * (D^4 - d^4) / (16 * D)
        PipeWt = It / (p1 / 2)
    Else
        ' Профильная труба H x B x t (по Приложению Б ГОСТ 30245-2012 / EN 10219)
        ' p1 = H, p2 = B, p3 = t
        If useRadius Then
            R = GetOuterRadius(p3)
            If 2 * R < p1 And 2 * R < p2 Then
                r_mid = R - p3 / 2
                A_mid = (p1 - p3) * (p2 - p3) - (4 - pi) * (r_mid ^ 2)
                L_mid = 2 * ((p1 - p3) + (p2 - p3)) - (8 - 2 * pi) * r_mid
                PipeWt = It / (p3 + (2 * A_mid) / L_mid)
                Exit Function
            End If
        End If
        
        ' Вариант без скруглений (useRadius = False)
        A_mid = (p1 - p3) * (p2 - p3)
        L_mid = 2 * ((p1 - p3) + (p2 - p3))
        PipeWt = It / (p3 + (2 * A_mid) / L_mid)
    End If
End Function

' Макрос для регистрации описаний функций и их аргументов в мастере функций Excel (fx)
Public Sub RegisterPipeFunctions(Optional ByVal Silent As Boolean = False)
    Dim catName As String
    Dim argDesc(1 To 2) As String
    
    catName = "Геометрия сечений" ' Название категории в мастере функций
    
    argDesc(1) = "Ячейка или текст с обозначением трубы (например: ""O102х6"" или ""60х40х3 ГОСТ 30245"")."
    argDesc(2) = "Необязательный: ИСТИНА (по умолчанию) — учитывать скругления углов по ГОСТ 30245; ЛОЖЬ — без скруглений."
    
    ' 1. PipeArea
    Application.MacroOptions Macro:="PipeArea", _
        Description:="Вычисляет площадь поперечного сечения A (мм?) круглой или профильной трубы.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 2. PipeIx
    Application.MacroOptions Macro:="PipeIx", _
        Description:="Вычисляет осевой момент инерции Ix (мм?) относительно главной горизонтальной оси X.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 3. PipeIy
    Application.MacroOptions Macro:="PipeIy", _
        Description:="Вычисляет осевой момент инерции Iy (мм?) относительно вертикальной оси Y.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 4. PipeWx
    Application.MacroOptions Macro:="PipeWx", _
        Description:="Вычисляет момент сопротивления Wx (мм?) относительно оси X.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 5. PipeWy
    Application.MacroOptions Macro:="PipeWy", _
        Description:="Вычисляет момент сопротивления Wy (мм?) относительно оси Y.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 6. PipeRadiusX
    Application.MacroOptions Macro:="PipeRadiusX", _
        Description:="Вычисляет радиус инерции ix (мм) относительно оси X.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 7. PipeRadiusY
    Application.MacroOptions Macro:="PipeRadiusY", _
        Description:="Вычисляет радиус инерции iy (мм) относительно оси Y.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 8. PipeWeight
    Application.MacroOptions Macro:="PipeWeight", _
        Description:="Вычисляет теоретическую массу 1 погонного метра трубы (кг/м) при плотности 7850 кг/м?.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 9. PipeIt
    Application.MacroOptions Macro:="PipeIt", _
        Description:="Вычисляет момент инерции при кручении It (мм?) для замкнутого профиля по ГОСТ 30245.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    ' 10. PipeWt
    Application.MacroOptions Macro:="PipeWt", _
        Description:="Вычисляет момент сопротивления при кручении Wt (мм?) для замкнутого профиля по ГОСТ 30245.", _
        Category:=catName, ArgumentDescriptions:=argDesc
        
    If Not Silent Then
        MsgBox "Описания всех 10 функций успешно добавлены в категорию «" & catName & "»!", vbInformation, "Готово"
    End If
End Sub




