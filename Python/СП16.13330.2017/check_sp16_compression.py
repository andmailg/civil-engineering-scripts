import glob
import io
import math
import os
import re
from collections import defaultdict
from typing import Any, Optional, cast

import numpy as np
import pandas as pd
from openpyxl.styles import Font, PatternFill

# ==============================================================================
# 1. НАСТРОЙКИ (ОБЩИЕ ДЛЯ ВСЕХ ЭЛЕМЕНТОВ)
# ==============================================================================

# --- Входные файлы (все три обязательны) --------------------------------------
# Относительные пути отсчитываются от ПАПКИ СКРИПТА (а не от текущей папки терминала/IDE).
FORCES_FILE = "Усилия_Стойка.csv"    # 1. Внутренние усилия («Усилия в балочном элементе»)
NODES_FILE = "Узлы.csv"           # 2. Координаты узлов: Узел; X; Y; Z
SECTIONS_FILE = "Сечение_Стойка.csv"  # 3. Таблица сечений модели (ID, Площадь, Asy, Asz, Iyy, Izz, Cyp...)
OUTPUT_PREFIX = "Отчет_СП16"      # Отчёты: <префикс>_<ID>_<сечение>.xlsx, по одному на каждое сечение
FILE_ENCODING = "utf-8-sig"       # Кодировка ВСЕХ входных CSV (UTF-8 с BOM); разделитель «;»

# --- Единицы ------------------------------------------------------------------
# Единицы читаются из заголовков столбцов (например «My (кН·мм)», «X(м)», «Площадь (мм^2)»).
# Константы ниже используются ТОЛЬКО если в заголовке единиц нет.
COORD_TO_M = 1.0         # Множитель координат узлов в метры (м -> 1.0, мм -> 0.001)
SECTION_LEN_TO_MM = 1.0  # Множитель длины в файле сечений в мм (мм -> 1.0, см -> 10, м -> 1000)

# --- Поиск раскреплений по скачкам усилий в узлах -----------------------------
# Раздельное управление поиском промежуточных раскреплений по плоскостям:
#   True  — соосные КЭ объединяются в единый стержень до узла со скачком усилий;
#   False — поиск раскреплений отключён: скачки игнорируются, все соосные КЭ
#           безусловно объединяются в единый суперэлемент.
FIND_BRACES_y = True  # Поиск раскреплений в плоскости x-z (для длины Ly, изгиб отн. оси y)
FIND_BRACES_z = False  # Поиск раскреплений в плоскости x-y (для длины Lz, изгиб отн. оси z)

# Общие пороги скачков усилий в узлах (для плоскостей с FIND_BRACES_* = True):
FORCE_JUMP_TOL_KN = 0.5    # Порог скачка сил (N, Qy, Qz), кН
MOMENT_JUMP_TOL_KNM = 0.5  # Порог скачка моментов (My, Mz), кН·м

# --- Материал и условия работы ------------------------------------------------
RY = 240.0       # Расчётное сопротивление стали Ry, МПа (Н/мм2)
RS = 0.58 * RY   # Расчётное сопротивление сдвигу Rs, МПа (табл. 2 СП 16)
E = 206000.0     # Модуль упругости стали E, МПа
# Коэффициент условий работы gamma_c — принимается по табл. 1 СП 16.13330.2017
# (или по разделам 16-18 для опор ВЛ и т.п.); если ни одна позиция не подходит — 1.0.
# Значения табл. 1 учитываются раздельно и совместно не применяются (прим. 1).
GAMMA_C = 0.85

MU_y = 1.0       # Коэффициент расчётной длины mu_y (изгиб относительно оси y, в плоскости x-z)
MU_z = 2.0       # Коэффициент расчётной длины mu_z (изгиб относительно оси z, в плоскости x-y)

# Роль элемента (для предельной гибкости, табл. 32 и 33 СП 16.13330.2017).
# Ключ -> позиции таблиц 32 (сжатые) / 33 (растянутые):
#   "column"           - основные колонны                                   (32: поз. 4;  33: нет, как поз. 5)
#   "column_secondary" - второстепенные колонны, решётка колонн, вертикальные связи
#                        между колоннами ниже крановых путей                 (32: поз. 5;  33: поз. 4)
#   "chord"            - пояса, опорные раскосы и стойки плоских ферм и пр.,
#                        пространственных конструкций из труб высотой до 50 м (32: поз. 1а; 33: поз. 1)
#   "chord_tall"       - то же, пространственные конструкции высотой св. 50 м  (32: поз. 1б; 33: поз. 1)
#   "brace"            - прочие элементы плоских ферм, труб, парных уголков   (32: поз. 2а; 33: поз. 2)
#   "brace_bolted"     - пространственные/структурные из одиночных уголков на болтах
#                                                                            (32: поз. 2б; 33: поз. 2)
#   "chord_erection"   - верхние пояса ферм, не закреплённые при монтаже      (32: поз. 3;  33: поз. 1)
#   "tie"              - прочие элементы связей, стержни для уменьшения расчётных длин
#                                                                            (32: поз. 6;  33: поз. 5)
#   "wind_tee"         - тавровые/крестовые элементы под ветровой нагрузкой, вертикальная плоскость
#                                                                            (32: поз. 7;  33: поз. 8)
#   "line_chord"       - ВЛ/ОРУ/КС: пояса, опорные раскосы стоек и траверс, тяги траверс
#                                                                            (32: поз. 1а; 33: поз. 6)
#   "line_member"      - ВЛ/ОРУ/КС: прочие элементы опор                      (32: поз. 2а; 33: поз. 7)
ROLE = "column"

# Тип нагрузок для предельной гибкости растянутых элементов (табл. 33):
#   "static" - статические; "dynamic" - динамические, приложенные непосредственно
#   к конструкции; "crane" - от кранов и железнодорожных составов.
# Для ролей wind_tee, line_chord, line_member в табл. 33 задан только столбец "dynamic".
# Примечания 1-3 и 5 к табл. 33 не реализованы (проверка гибкости ведётся в обеих плоскостях - в запас).
TENSION_LOAD = "static"

# П. 10.4.2: для конструкций группы 4 (приложение В СП 16) предельная гибкость повышается на 10%.
STRUCTURE_GROUP_4 = False

# Тип поперечного сечения для автоматического выбора кривой по таблице 7 СП 16.
# "КРУГЛОЕ СПЛОШНОЕ", "ПРЯМОУГОЛЬНОЕ ПОЛОЕ С ЗАКРУГЛЕННЫМИ УГЛАМИ",
# "КВАДРАТНОЕ СПЛОШНОЕ", "ДВУТАВР ПРОКАТНЫЙ", "ДВУТАВР СВАРНОЙ",
# "КОРОБЧАТОЕ", "КРЕСТОВОЕ", "УГОЛКОВОЕ", "ШВЕЛЛЕРНОЕ", "ТАВРОВОЕ",
# "ПРОЧЕЕ ОТКРЫТОЕ ТОНКОСТЕННОЕ".
SECTION_TYPE = "КРУГЛОЕ СПЛОШНОЕ"

# Геометрическая высота сечения для условия h > 500 мм берётся автоматически из файла
# SECTIONS_FILE по расстояниям до крайних волокон (Cyp/Cym, Czp/Czm).
# Для прокатного двутавра формула (7а) и gamma_res включаются автоматически по SECTION_TYPE.
# gamma_res применяется только в проверке устойчивости при центральном сжатии.

# --- Параметры для расчёта коэффициента eta по таблице Д.2 СП 16.13330.2017 ---
# Тип сечения по табл. Д.2 (целое число от 1 до 11):
#   1 - сплошной квадрат, ромб (изгиб по диагонали), крестовое, уголков/тавров
#   2 - квадрат/коробка при изгибе по диагонали (t/h = 0.25)
#   3 - сплошной круг
#   4 - круглая труба, квадратная/прямоугольная труба (коробка)
#   5 - симметричный двутавр, швеллер, коробка (изгиб в плоскости стенки)
#   6, 7 - несимметричный двутавр / тавр (eta5 с поправкой на a1/h <= 0.15)
#   8 - двутавр, крестовое сечение при изгибе из плоскости стенки
#   9, 10, 11 - швеллер / тавр / уголок при изгибе в плоскости полки / обушка
SECTION_TYPE_D2 = 4  # По умолчанию 4 (круглые и профильные трубы)
AF_AW = None         # Af / Aw для типов 5..11 (для 1..4 не используется); для типов 5-7 площадь
                     # вертикальных элементов полок не учитывается (прим. 1 к табл. Д.2)
A1_H = 0.0           # Отношение a1 / h <= 0.15 для несимметричных сечений типов 6 и 7

# Пластическая проверка прочности (необязательно; None - только упругая проверка).
# Применяется по формуле (105) СП 16 только при растяжении и при tau <= 0.5 Rs:
PLASTIC_cy = None  # коэффициент учёта пластических деформаций при изгибе My (табл. Е.1)
PLASTIC_cz = None  # то же для Mz
PLASTIC_N = None   # показатель степени при продольной силе n (табл. Е.1)

# ==============================================================================
# ЛОГИКА: все элементы файла усилий считаются имеющими ОДИН тип сечения. Расчёт
# выполняется отдельно для каждого сечения из SECTIONS_FILE, на выходе - по одному
# отчёту на сечение.
#
# SECTIONS_FILE («Сечения.csv», таблица сечений модели). Столбцы (единицы в скобках
# игнорируются):
#   ID, Форма, Название, Площадь, Asy, Asz, Iyy, Izz, Cyp, Cym, Czp, Czm
#   (остальные не используются)
#   Из файла берутся площадь, площади сдвига Asy/Asz (для Qy/Qz) и моменты инерции
#   Iyy/Izz. Упругие моменты сопротивления Wy = Iyy / max(Czp, Czm),
#   Wz = Izz / max(Cyp, Cym), радиусы инерции r = sqrt(I / A) в файле отсутствуют
#   и вычисляются из его величин.
# ==============================================================================

# Коэффициенты alpha, beta для кривых устойчивости (табл. 7, п. 7.1.3 СП 16.13330.2017)
CURVE_COEFF = {"a": (0.03, 0.06), "b": (0.04, 0.09), "c": (0.04, 0.14)}
# Условная гибкость, свыше которой phi по формуле (8) принимается не более 7.6 / lam_bar^2
PHI_CAP_LAMBDA = {"a": 3.8, "b": 4.4, "c": 5.8}


SECTION_CURVE_TYPES = {
    "КРУГЛОЕ СПЛОШНОЕ": "a",
    "ПРЯМОУГОЛЬНОЕ ПОЛОЕ С ЗАКРУГЛЕННЫМИ УГЛАМИ": "a",
    "КВАДРАТНОЕ СПЛОШНОЕ": "b",
    "ДВУТАВР ПРОКАТНЫЙ": "b",
    "ДВУТАВР СВАРНОЙ": "b",
    "КОРОБЧАТОЕ": "b",
    "КРЕСТОВОЕ": "b",
    "ТАВРОВОЕ": "c",
    "УГОЛКОВОЕ": "c",
    "ШВЕЛЛЕРНОЕ": "c",
    "ПРОЧЕЕ ОТКРЫТОЕ ТОНКОСТЕННОЕ": "c",
}


def get_stability_curve(section_type: str, plane: str, iy: float, iz: float,
                        section_height_mm: float = 0.0) -> str:
    """Тип кривой a/b/c по табл. 7 СП 16 для заданной формы и плоскости.

    plane='y' соответствует изгибу относительно y в плоскости x-z (Iy);
    plane='z' — изгибу относительно z в плоскости x-y (Iz).
    Для прокатного двутавра в плоскости меньшей жесткости принимается c;
    в плоскости стенки — b, а при h > 500 мм — a (примечание 1).
    """
    name = str(section_type).strip().upper()
    if name not in SECTION_CURVE_TYPES:
        raise ValueError(f"Неизвестный SECTION_TYPE={section_type!r}; допустимо: {list(SECTION_CURVE_TYPES)}")
    if plane not in ("y", "z"):
        raise ValueError("plane должен быть 'y' или 'z'.")
    if name == "ДВУТАВР ПРОКАТНЫЙ":
        wall_plane = (iy >= iz) if plane == "y" else (iz >= iy)
        if not wall_plane:
            return "c"
        return "a" if section_height_mm > 500.0 else "b"
    return SECTION_CURVE_TYPES[name]

# Табл. 32 и 33 СП 16.13330.2017 (с Изм. 2, 6):
#   роль -> ((a, b) для сжатых: lam_u = a - b * alpha, (статические, динамические, краны) для растянутых).
# alpha = N / (phi * A * Ry * gamma_c), но не менее 0.5 (в соответствующих случаях phi -> phi_e).
# None - в табл. 33 для данного столбца стоит прочерк.
ROLES = {
    "column": ((180.0, 60.0), (400.0, 400.0, 300.0)),            # 33: прямой позиции нет -> как поз. 5
    "column_secondary": ((210.0, 60.0), (300.0, 300.0, 200.0)),  # 33: поз. 4
    "chord": ((180.0, 60.0), (400.0, 250.0, 250.0)),
    "chord_tall": ((120.0, 0.0), (400.0, 250.0, 250.0)),
    "brace": ((210.0, 60.0), (400.0, 350.0, 300.0)),
    "brace_bolted": ((220.0, 40.0), (400.0, 350.0, 300.0)),
    "chord_erection": ((220.0, 0.0), (400.0, 250.0, 250.0)),
    "tie": ((200.0, 0.0), (400.0, 400.0, 300.0)),
    "wind_tee": ((150.0, 0.0), (None, 150.0, None)),
    "line_chord": ((180.0, 60.0), (None, 250.0, None)),
    "line_member": ((210.0, 60.0), (None, 350.0, None)),
}
TENSION_LOAD_INDEX = {"static": 0, "dynamic": 1, "crane": 2}

# ==============================================================================
# 2. ФУНКЦИИ НОРМАТИВНОГО РАСЧЁТА ПО СП 16.13330.2017
# ==============================================================================


def _collect_chain_lengths(seg_lengths: dict, adj: dict) -> dict:
    """Суммирует длины сегментов по компонентам связности графа adj."""
    visited = set()
    res = {}
    for elem in seg_lengths:
        if elem in visited:
            continue
        comp = []
        stack = [elem]
        visited.add(elem)
        while stack:
            curr = stack.pop()
            comp.append(curr)
            for nxt in adj[curr]:
                if nxt not in visited:
                    visited.add(nxt)
                    stack.append(nxt)
        total_L = sum(seg_lengths[e] for e in comp)
        for e in comp:
            res[e] = total_L
    return res


def calc_phi(lambda_bar: float, curve: str) -> float:
    """Коэффициент устойчивости при центральном сжатии phi (п. 7.1.3 СП 16.13330.2017,
    формулы (8), (9), табл. 7) для типа сечения a, b или c.
    - при lam_bar >= 0.6 - по формуле (8);
    - phi не более 7.6 / lam_bar^2 при lam_bar > 3.8 / 4.4 / 5.8 для типов a / b / c;
    - при lam_bar < 0.6 для типов a и b phi = 1;
    - при lam_bar < 0.6 для типа c норма значение не задаёт: принято по формуле (8),
      но не более 1 (в запас)."""
    lam_bar = float(lambda_bar)
    if lam_bar < 0.6 and curve in ("a", "b"):
        return 1.0
    if lam_bar < 1e-9:
        return 1.0
    alpha, beta = CURVE_COEFF[curve]
    delta = 9.87 * (1.0 - alpha + beta * lam_bar) + lam_bar ** 2                  # (9)
    phi = 0.5 * (delta - math.sqrt(max(0.0, delta ** 2 - 39.48 * lam_bar ** 2))) / lam_bar ** 2  # (8)
    if lam_bar > PHI_CAP_LAMBDA[curve]:
        phi = min(phi, 7.6 / lam_bar ** 2)
    if lam_bar < 0.6:
        phi = min(phi, 1.0)
    return phi


def _gamma_res_ry245(lambda_bar: float) -> float:
    """gamma_res для Ry = 245 МПа (С255): 1 при lam_bar <= 3; 0.1*lam_bar + 0.7 при lam_bar > 3."""
    return 1.0 if lambda_bar <= 3.0 else 0.1 * lambda_bar + 0.7


def _gamma_res_ry390(lambda_bar: float) -> float:
    """gamma_res для Ry = 390 МПа (С390): 1 при lam_bar <= 5; 0.02*lam_bar + 0.9 при lam_bar > 5."""
    return 1.0 if lambda_bar <= 5.0 else 0.02 * lambda_bar + 0.9


def calc_gamma_res(lambda_bar: float, ry: float) -> float:
    """Коэффициент gamma_res учёта распределения остаточных напряжений (п. 7.1.3, формула (7а)),
    только для прокатных двутавров.
    - Ry <= 245 МПа - как для Ry = 245 МПа;
    - Ry >= 390 МПа - как для Ry = 390 МПа;
    - 245 < Ry < 390 МПа - линейная интерполяция по Ry между значениями gamma_res
      для 245 и 390 МПа при той же условной гибкости lam_bar."""
    g245 = _gamma_res_ry245(lambda_bar)
    if ry <= 245.0:
        return g245
    g390 = _gamma_res_ry390(lambda_bar)
    if ry >= 390.0:
        return g390
    return g245 + (g390 - g245) * (ry - 245.0) / (390.0 - 245.0)


def _eta_type5(lam: float, m: float, af_aw: float) -> float:
    """Коэффициент eta для типа сечения 5 по таблице Д.2 с линейной интерполяцией по Af/Aw."""
    ratios = [0.25, 0.5, 1.0]
    r = float(np.clip(af_aw, ratios[0], ratios[-1]))
    vals = []
    # Af/Aw = 0.25
    if lam <= 5.0:
        vals.append((1.45 - 0.05 * m) - 0.01 * (5.0 - m) * lam if m <= 5.0 else 1.2)
    else:
        vals.append(1.2)
    # Af/Aw = 0.5
    if lam <= 5.0:
        vals.append((1.75 - 0.1 * m) - 0.02 * (5.0 - m) * lam if m <= 5.0 else 1.25)
    else:
        vals.append(1.25)
    # Af/Aw >= 1.0
    # Коэффициент 0.012 при (6 - m) - по табл. Д.2 СП 16.13330.2017 (Изм. 1-6)
    if lam <= 5.0:
        vals.append((1.90 - 0.1 * m) - 0.012 * (6.0 - m) * lam if m <= 5.0 else 1.4 - 0.02 * lam)
    else:
        vals.append(1.3)
    return float(np.interp(r, ratios, vals))


def calc_eta(sec_type: int, lambda_bar: float, m: float, af_aw: Optional[float] = None,
             a1_h: float = 0.0) -> float:
    """Коэффициент влияния формы сечения eta по таблице Д.2 СП 16.13330.2017 (с Изм. № 6).
    Типы 6 и 7: eta5 - значение для типа 5 при тех же Af/Aw (прим. 2 к табл. Д.2), с поправкой на a1/h."""
    lam = float(lambda_bar)
    m_val = float(m)

    if sec_type == 1:
        return 1.0
    if sec_type == 2:
        return 0.85
    if sec_type == 3:
        return (0.75 + 0.02 * lam) if lam <= 5.0 else 0.85
    if sec_type == 4:
        if lam <= 5.0 and m_val <= 5.0:
            return (1.35 - 0.05 * m_val) - 0.01 * (5.0 - m_val) * lam
        return 1.1

    if af_aw is None:
        raise ValueError(f"Для типа сечения {sec_type} по табл. Д.2 необходимо задать AF_AW (Af/Aw).")

    if sec_type == 5:
        return _eta_type5(lam, m_val, af_aw)
    if sec_type == 6:
        eta5 = _eta_type5(lam, m_val, af_aw)
        if lam <= 5.0 and m_val <= 5.0:
            return eta5 * (1.0 - 0.3 * (5.0 - m_val) * a1_h)
        return eta5
    if sec_type == 7:
        return _eta_type5(lam, m_val, af_aw) * (1.0 - 0.8 * a1_h)
    if sec_type == 8:
        if lam > 5.0 or m_val > 5.0:
            return 1.0
        ratios = [0.25, 0.5, 1.0]
        r = float(np.clip(af_aw, ratios[0], ratios[-1]))
        vals = [
            (0.75 + 0.05 * m_val) + 0.01 * (5.0 - m_val) * lam,
            (0.5 + 0.1 * m_val) + 0.02 * (5.0 - m_val) * lam,
            (0.25 + 0.15 * m_val) + 0.03 * (5.0 - m_val) * lam,
        ]
        return float(np.interp(r, ratios, vals))
    if sec_type == 9:
        if lam > 5.0 or m_val > 5.0:
            return 1.0
        ratios = [0.5, 1.0]
        r = float(np.clip(af_aw, ratios[0], ratios[-1]))
        vals = [
            (1.25 - 0.05 * m_val) - 0.01 * (5.0 - m_val) * lam,
            (1.5 - 0.1 * m_val) - 0.02 * (5.0 - m_val) * lam,
        ]
        return float(np.interp(r, ratios, vals))
    if sec_type == 10:
        ratios = [0.5, 1.0, 2.0]
        r = float(np.clip(af_aw, ratios[0], ratios[-1]))
        if lam <= 5.0:
            vals = [
                1.4,
                (1.6 - 0.01 * (5.0 - m_val) * lam) if m_val <= 5.0 else 1.6,
                (1.8 - 0.02 * (5.0 - m_val) * lam) if m_val <= 5.0 else 1.8,
            ]
        else:
            vals = [
                1.4,
                (1.35 + 0.05 * m_val) if m_val <= 5.0 else 1.6,
                (1.3 + 0.1 * m_val) if m_val <= 5.0 else 1.8,
            ]
        return float(np.interp(r, ratios, vals))
    if sec_type == 11:
        ratios = [0.5, 1.0, 1.5, 2.0]
        r = float(np.clip(af_aw, ratios[0], ratios[-1]))
        # В табл. Д.2 для Af/Aw = 1.5 и 2.0 значение дано только при lam <= 5 и m <= 5 (иначе «-»)
        if r > 1.0 and (lam > 5.0 or m_val > 5.0):
            return math.nan
        if m_val <= 5.0:
            vals = [
                1.45 + 0.04 * m_val,
                1.8 + 0.12 * m_val,
                2.0 + 0.25 * m_val + 0.1 * lam,
                3.0 + 0.25 * m_val + 0.1 * lam,
            ]
            return float(np.interp(r, ratios, vals))
        return float(np.interp(r, [0.5, 1.0], [1.65, 2.4]))
    raise ValueError(f"Неизвестный тип сечения SECTION_TYPE_D2={sec_type} (ожидалось 1..11).")


# Таблица Д.3 СП 16.13330.2017 (с Поправками, с Изменениями № 1-6)
# Строки: условная гибкость lambda_bar; столбцы: приведённый относительный эксцентриситет m_ef
LAMBDA_GRID = np.array([
    0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5, 5.0, 5.5, 6.0, 6.5, 7.0, 8.0, 9.0
])
MEF_GRID = np.array([
    0.1, 0.25, 0.5, 0.75, 1.0, 1.25, 1.5, 1.75, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5, 5.0, 5.5,
    6.0, 6.5, 7.0, 8.0, 9.0, 10.0, 12.0, 14.0, 17.0, 20.0
])
PHI_E_TABLE = np.array([
    # 0.1    0.25   0.5    0.75   1.0    1.25   1.5    1.75   2.0    2.5    3.0    3.5    4.0    4.5    5.0    5.5    6.0    6.5    7.0    8.0    9.0    10     12     14     17     20
    [0.967, 0.922, 0.850, 0.782, 0.722, 0.669, 0.620, 0.577, 0.538, 0.469, 0.417, 0.370, 0.337, 0.307, 0.280, 0.260, 0.237, 0.222, 0.210, 0.183, 0.164, 0.150, 0.125, 0.106, 0.090, 0.077],  # 0.5
    [0.925, 0.854, 0.778, 0.711, 0.653, 0.600, 0.563, 0.520, 0.484, 0.427, 0.382, 0.341, 0.307, 0.283, 0.259, 0.240, 0.225, 0.209, 0.196, 0.175, 0.157, 0.142, 0.121, 0.103, 0.086, 0.074],  # 1.0
    [0.875, 0.804, 0.716, 0.647, 0.593, 0.548, 0.507, 0.470, 0.439, 0.388, 0.347, 0.312, 0.283, 0.262, 0.240, 0.223, 0.207, 0.195, 0.182, 0.163, 0.148, 0.134, 0.114, 0.099, 0.082, 0.070],  # 1.5
    [0.813, 0.742, 0.653, 0.587, 0.536, 0.496, 0.457, 0.425, 0.397, 0.352, 0.315, 0.286, 0.260, 0.240, 0.222, 0.206, 0.193, 0.182, 0.170, 0.153, 0.138, 0.125, 0.107, 0.094, 0.079, 0.067],  # 2.0
    [0.742, 0.672, 0.587, 0.526, 0.480, 0.442, 0.410, 0.383, 0.357, 0.317, 0.287, 0.262, 0.238, 0.220, 0.204, 0.190, 0.178, 0.168, 0.158, 0.144, 0.130, 0.118, 0.101, 0.090, 0.076, 0.065],  # 2.5
    [0.667, 0.597, 0.520, 0.465, 0.425, 0.395, 0.365, 0.342, 0.320, 0.287, 0.260, 0.238, 0.217, 0.202, 0.187, 0.175, 0.166, 0.156, 0.147, 0.135, 0.123, 0.112, 0.097, 0.086, 0.073, 0.063],  # 3.0
    [0.587, 0.522, 0.455, 0.408, 0.375, 0.350, 0.325, 0.303, 0.287, 0.258, 0.233, 0.216, 0.198, 0.183, 0.172, 0.162, 0.153, 0.145, 0.137, 0.125, 0.115, 0.106, 0.092, 0.082, 0.069, 0.060],  # 3.5
    [0.505, 0.447, 0.394, 0.356, 0.330, 0.309, 0.289, 0.270, 0.256, 0.232, 0.212, 0.197, 0.181, 0.168, 0.158, 0.149, 0.140, 0.135, 0.127, 0.118, 0.108, 0.098, 0.088, 0.078, 0.066, 0.057],  # 4.0
    [0.418, 0.382, 0.342, 0.310, 0.288, 0.272, 0.257, 0.242, 0.229, 0.208, 0.192, 0.178, 0.165, 0.155, 0.146, 0.137, 0.130, 0.125, 0.118, 0.110, 0.101, 0.093, 0.083, 0.075, 0.064, 0.055],  # 4.5
    [0.354, 0.326, 0.295, 0.273, 0.253, 0.239, 0.225, 0.215, 0.205, 0.188, 0.175, 0.162, 0.150, 0.143, 0.135, 0.126, 0.120, 0.117, 0.111, 0.103, 0.095, 0.088, 0.079, 0.072, 0.062, 0.053],  # 5.0
    [0.302, 0.280, 0.256, 0.240, 0.224, 0.212, 0.200, 0.192, 0.184, 0.170, 0.158, 0.148, 0.138, 0.132, 0.124, 0.117, 0.112, 0.108, 0.104, 0.095, 0.089, 0.084, 0.075, 0.069, 0.060, 0.051],  # 5.5
    [0.258, 0.244, 0.223, 0.210, 0.198, 0.190, 0.178, 0.172, 0.166, 0.153, 0.145, 0.137, 0.128, 0.120, 0.115, 0.109, 0.104, 0.100, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan],  # 6.0
    [0.223, 0.213, 0.196, 0.185, 0.176, 0.170, 0.160, 0.155, 0.149, 0.140, 0.132, 0.125, 0.117, 0.112, 0.106, 0.101, 0.097, 0.094, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan],  # 6.5
    [0.194, 0.186, 0.173, 0.163, 0.157, 0.152, 0.145, 0.141, 0.136, 0.127, 0.121, 0.115, 0.108, 0.102, 0.098, 0.094, 0.091, 0.087, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan],  # 7.0
    [0.152, 0.146, 0.138, 0.133, 0.128, 0.121, 0.117, 0.115, 0.113, 0.106, 0.100, 0.095, 0.091, 0.087, 0.083, 0.081, 0.078, 0.076, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan],  # 8.0
    [0.122, 0.117, 0.112, 0.107, 0.103, 0.100, 0.098, 0.096, 0.093, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan, np.nan],  # 9.0
])


def interp_phi_e(lambda_bar: float, m_ef: float) -> float:
    """Строгая билинейная интерполяция коэффициента phi_e по таблице Д.3 СП 16.
    При выходе за пределы заполненной области таблицы Д.3 возвращает math.nan.
    Узлы таблицы с нулевым весом (точка лежит на линии сетки) не учитываются."""
    if lambda_bar > LAMBDA_GRID[-1]:
        return math.nan
    lb = max(float(lambda_bar), float(LAMBDA_GRID[0]))
    me = float(np.clip(m_ef, MEF_GRID[0], MEF_GRID[-1]))
    i = int(np.clip(np.searchsorted(LAMBDA_GRID, lb, side="right") - 1, 0, len(LAMBDA_GRID) - 2))
    j = int(np.clip(np.searchsorted(MEF_GRID, me, side="right") - 1, 0, len(MEF_GRID) - 2))
    tx = (lb - LAMBDA_GRID[i]) / (LAMBDA_GRID[i + 1] - LAMBDA_GRID[i])
    ty = (me - MEF_GRID[j]) / (MEF_GRID[j + 1] - MEF_GRID[j])
    total = 0.0
    for di, wx in ((0, 1.0 - tx), (1, tx)):
        for dj, wy in ((0, 1.0 - ty), (1, ty)):
            w = wx * wy
            if w < 1e-12:
                continue
            q = PHI_E_TABLE[i + di, j + dj]
            if np.isnan(q):
                return math.nan
            total += w * float(q)
    return float(total)


def check_element_sp16(
    N_kN: float, My_kNm: float, Mz_kNm: float, Vy_kN: float, Vz_kN: float,
    sec: dict, Ly_m: float, Lz_m: float,
) -> dict:
    """Проверка стержня произвольного сечения по СП 16.13330.2017.
    Характеристики сечения (sec) берутся из файла, в мм / мм2 / мм3 / мм4.
    Знак N: отрицательный = сжатие, положительный = растяжение (стандарт midas)."""
    A, Wy, Wz = sec["A"], sec["Wy"], sec["Wz"]
    role = sec["role"]
    section_height_mm = sec["section_height_mm"]
    is_rolled_i_beam = sec["section_type"] == "ДВУТАВР ПРОКАТНЫЙ"
    curve_y = get_stability_curve(sec["section_type"], "y", sec["Iy"], sec["Iz"], section_height_mm)
    curve_z = get_stability_curve(sec["section_type"], "z", sec["Iy"], sec["Iz"], section_height_mm)

    # Усилия в Н и Н*мм
    N = N_kN * 1e3
    My, Mz = abs(My_kNm) * 1e6, abs(Mz_kNm) * 1e6
    M_res = math.hypot(My, Mz)
    Vy, Vz = abs(Vy_kN) * 1e3, abs(Vz_kN) * 1e3
    R = RY * GAMMA_C

    # Расчётная длина и гибкости по обеим осям
    Lef_y = Ly_m * 1000.0 * MU_y
    Lef_z = Lz_m * 1000.0 * MU_z
    lam_y, lam_z = Lef_y / sec["ry"], Lef_z / sec["rz"]
    lam = max(lam_y, lam_z)
    lam_bar_y = lam_y * math.sqrt(RY / E)
    lam_bar_z = lam_z * math.sqrt(RY / E)
    lam_bar = max(lam_bar_y, lam_bar_z)
    phi_y = calc_phi(lam_bar_y, curve_y)
    phi_z = calc_phi(lam_bar_z, curve_z)
    phi = min(phi_y, phi_z)
    gamma_res_y = calc_gamma_res(lam_bar_y, RY) if is_rolled_i_beam else 1.0
    gamma_res_z = calc_gamma_res(lam_bar_z, RY) if is_rolled_i_beam else 1.0

    is_compressed = N < -1.0
    N_comp = abs(N) if is_compressed else 0.0

    # 1. Прочность при совместном действии N, My, Mz (п. 9.1.1, формулы (105), (106))
    k_elastic = abs(N) / (A * R) + My / (Wy * R) + Mz / (Wz * R)
    k_strength = k_elastic

    # 2. Сдвиг: tau = Q / Av по каждой оси, tau <= Rs * gamma_c (формула (42))
    tau_over_rs = max(Vy / sec["Avy"], Vz / sec["Avz"]) / RS
    k_shear = tau_over_rs / GAMMA_C

    # Пластическая формула (105) допустима только при tau <= 0.5 Rs (п. 9.1.1)
    if ((not is_compressed) and tau_over_rs <= 0.5
            and all(sec.get(k) is not None for k in ("cy", "cz", "n"))):
        k_plast = ((abs(N) / (A * R)) ** sec["n"]
                   + My / (sec["cy"] * Wy * R) + Mz / (sec["cz"] * Wz * R))
        k_strength = min(k_elastic, k_plast)

    # 3. Устойчивость при сжатии
    k_stab_axial = 0.0
    k_stab_axial_y = 0.0
    k_stab_axial_z = 0.0
    k_stab_ecc = 0.0
    k_stab_ecc_y = 0.0
    k_stab_ecc_z = 0.0
    phi_e_y = math.nan
    phi_e_z = math.nan
    eta_val = ""
    note = ""
    phi_for_alpha = phi  # для alpha в табл. 32 при внецентренном сжатии берётся phi_e
    if is_compressed:
        # Центральное сжатие: формула (7) отдельно для каждой плоскости.
        k_stab_axial_y = N_comp / (gamma_res_y * phi_y * A * R)
        k_stab_axial_z = N_comp / (gamma_res_z * phi_z * A * R)
        k_stab_axial = max(k_stab_axial_y, k_stab_axial_z)
        # Внецентренное сжатие (п. 9.2.2): расчёт раздельно в каждой плоскости.
        # Для плоскости x-z используются My, Wy, lambda_bar_y; для x-y — Mz, Wz, lambda_bar_z.
        if My > 1.0 or Mz > 1.0:
            plane_results = {}
            for plane, moment, section_modulus, lambda_plane, phi_plane in (
                ("y", My, Wy, lam_bar_y, phi_y),
                ("z", Mz, Wz, lam_bar_z, phi_z),
            ):
                if moment <= 1.0:
                    plane_results[plane] = {
                        "m": 0.0, "eta": 0.0, "m_ef": 0.0,
                        "phi_e": phi_plane,
                        "k": N_comp / (phi_plane * A * R), "error": "",
                    }
                    continue

                m_plane = (moment / N_comp) * A / section_modulus
                eta_plane = calc_eta(
                    sec_type=sec["sec_type_d2"],
                    lambda_bar=lambda_plane,
                    m=m_plane,
                    af_aw=sec["af_aw"],
                    a1_h=sec["a1_h"],
                )
                if math.isnan(eta_plane):
                    plane_results[plane] = {
                        "m": m_plane, "eta": eta_plane, "m_ef": math.nan,
                        "phi_e": math.nan, "k": float("inf"),
                        "error": f"Выход за пределы табл. Д.2 (m={m_plane:.2f})",
                    }
                    continue

                m_ef_plane = eta_plane * m_plane
                if m_ef_plane <= 20.0:
                    phi_e_plane = interp_phi_e(lambda_plane, m_ef_plane)
                    if math.isnan(phi_e_plane):
                        plane_results[plane] = {
                            "m": m_plane, "eta": eta_plane, "m_ef": m_ef_plane,
                            "phi_e": math.nan, "k": float("inf"),
                            "error": (f"Выход за пределы табл. Д.3 "
                                      f"(условная гибкость={lambda_plane:.2f}, m_ef={m_ef_plane:.2f})"),
                        }
                    else:
                        phi_e_plane = min(phi_e_plane, phi_plane)  # Примечание 2 к табл. Д.3
                        plane_results[plane] = {
                            "m": m_plane, "eta": eta_plane, "m_ef": m_ef_plane,
                            "phi_e": phi_e_plane,
                            "k": N_comp / (phi_e_plane * A * R), "error": "",
                        }
                else:
                    # При m_ef > 20 — расчёт как для изгибаемого элемента.
                    plane_results[plane] = {
                        "m": m_plane, "eta": eta_plane, "m_ef": m_ef_plane,
                        "phi_e": math.nan, "k": k_strength, "error": "m_ef > 20",
                    }

            k_stab_ecc_y = plane_results["y"]["k"]
            k_stab_ecc_z = plane_results["z"]["k"]
            k_stab_ecc = max(k_stab_ecc_y, k_stab_ecc_z)
            eta_val = (f"y={plane_results['y']['eta']:.3f}; "
                       f"z={plane_results['z']['eta']:.3f}")
            phi_e_y = plane_results["y"]["phi_e"]
            phi_e_z = plane_results["z"]["phi_e"]
            valid_phi_e = [v for v in (phi_e_y, phi_e_z) if math.isfinite(v)]
            if valid_phi_e:
                phi_for_alpha = min(valid_phi_e)
            errors = [f"{axis}: {res['error']}" for axis, res in plane_results.items() if res["error"]]
            if errors:
                note = "; ".join(errors)
        else:
            k_stab_ecc_y = k_stab_axial_y
            k_stab_ecc_z = k_stab_axial_z
            phi_e_y, phi_e_z = phi_y, phi_z
            k_stab_ecc = max(k_stab_ecc_y, k_stab_ecc_z)

    # 4. Предельная гибкость (табл. 32 - сжатые, табл. 33 - растянутые, п. 10.4.1)
    comp_limit, tens_limits = ROLES[role]
    if is_compressed:
        a_u, b_u = comp_limit
        alpha_u = max(0.5, N_comp / (phi_for_alpha * A * R))  # alpha не менее 0.5
        lam_u = a_u - b_u * alpha_u
    else:
        lam_u = tens_limits[TENSION_LOAD_INDEX[TENSION_LOAD]]
    if STRUCTURE_GROUP_4:
        lam_u *= 1.10  # п. 10.4.2
    k_slend = lam / lam_u

    k_max = max(k_strength, k_shear, k_stab_axial, k_stab_ecc, k_slend)
    status = "OK" if k_max <= 1.0 else "НЕ ПРОХОДИТ"
    return {
        "Кривая устойчивости y (пл. x-z)": curve_y,
        "Кривая устойчивости z (пл. x-y)": curve_z,
        "lam_bar_y": round(lam_bar_y, 3),
        "lam_bar_z": round(lam_bar_z, 3),
        "phi_y": round(phi_y, 4),
        "phi_z": round(phi_z, 4),
        "phi (мин. по плоскостям)": round(phi, 4),
        "gamma_res_y": round(gamma_res_y, 4),
        "gamma_res_z": round(gamma_res_z, 4),
        "eta (табл. Д.2), y/z": eta_val,
        "phi_e_y (табл. Д.3)": round(phi_e_y, 4) if math.isfinite(phi_e_y) else "—",
        "phi_e_z (табл. Д.3)": round(phi_e_z, 4) if math.isfinite(phi_e_z) else "—",
        "Устойч. внецентр. сжатие y": round(k_stab_ecc_y, 3) if math.isfinite(k_stab_ecc_y) else "Вне табл. Д.2/Д.3",
        "Устойч. внецентр. сжатие z": round(k_stab_ecc_z, 3) if math.isfinite(k_stab_ecc_z) else "Вне табл. Д.2/Д.3",
        "Прочность (N+M)": round(k_strength, 3),
        "Сдвиг (Q)": round(k_shear, 3),
        "Устойч. сжатие y (phi_y)": round(k_stab_axial_y, 3),
        "Устойч. сжатие z (phi_z)": round(k_stab_axial_z, 3),
        "Устойч. сжатие (макс.)": round(k_stab_axial, 3),
        "Устойч. сж+изг (макс.)": (round(k_stab_ecc, 3) if math.isfinite(k_stab_ecc)
                                   else "Вне табл. Д.2/Д.3"),
        "Гибкость (lam/lam_u)": round(k_slend, 3),
        "Макс. коэф. исп.": round(k_max, 3) if math.isfinite(k_max) else "Вне табл. Д.2/Д.3",
        "Статус СП 16": status,
        "Примечание": note,
    }


# ==============================================================================
# 3. ЗАГРУЗКА ФАЙЛОВ И ФОРМИРОВАНИЕ ОТЧЁТА
# ==============================================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FORCE_UNITS = {"н": 1e-3, "n": 1e-3, "кн": 1.0, "kn": 1.0, "мн": 1e3, "mn": 1e3}      # -> кН
LENGTH_UNITS = {"мм": 1e-3, "mm": 1e-3, "см": 1e-2, "cm": 1e-2, "м": 1.0, "m": 1.0}   # -> м


def resolve(path: str) -> str:
    """Абсолютный путь: относительные пути ищутся сначала в папке скрипта, затем в текущей папке."""
    if os.path.isabs(path):
        return path
    for base in (BASE_DIR, os.getcwd()):
        p = os.path.join(base, path)
        if os.path.exists(p):
            return p
    return os.path.join(BASE_DIR, path)


def header_unit(col: str):
    """Единица из последних скобок заголовка: «My (кН·мм)» -> «кН·мм»; нет скобок -> None."""
    m = re.findall(r"\(([^()]*)\)", str(col))
    return m[-1].strip() if m else None


def _unit_token(u: str) -> str:
    """Единица в нижнем регистре, без пробелов и без показателя степени (мм^2 -> мм)."""
    token = u.strip().lower().replace(" ", "")
    return re.sub(r"\^?\d+$|[²³⁴]$", "", token)


def force_factor(col: str) -> float:
    """Множитель перевода силы из единицы заголовка в кН (нет единицы -> кН)."""
    u = header_unit(col)
    if u is None:
        return 1.0
    f = FORCE_UNITS.get(_unit_token(u))
    if f is None:
        raise SystemExit(f"Ошибка: не распознана единица силы «{u}» в столбце «{col}».")
    return f


def moment_factor(col: str) -> float:
    """Множитель перевода момента (сила·длина) из единицы заголовка в кН·м (нет единицы -> кН·м)."""
    u = header_unit(col)
    if u is None:
        return 1.0
    parts = [p for p in re.split(r"[·*×\u2022\u00b7]", u.replace(" ", "")) if p]
    if (len(parts) == 2 and _unit_token(parts[0]) in FORCE_UNITS
            and _unit_token(parts[1]) in LENGTH_UNITS):
        return FORCE_UNITS[_unit_token(parts[0])] * LENGTH_UNITS[_unit_token(parts[1])]
    raise SystemExit(
        f"Ошибка: не распознана единица момента «{u}» в столбце «{col}» "
        f"(ожидалось, например, кН·м или кН·мм)."
    )


def length_factor_m(col: str, default: float) -> float:
    """Множитель длины из заголовка в метры; если единицы нет - default."""
    u = header_unit(col)
    if u is None:
        return default
    f = LENGTH_UNITS.get(_unit_token(u))
    if f is None:
        raise SystemExit(f"Ошибка: не распознана единица длины «{u}» в столбце «{col}».")
    return f


def read_text(path: str) -> str:
    """Чтение входного CSV в кодировке FILE_ENCODING (одной для всех файлов)."""
    full = resolve(path)
    if not os.path.exists(full):
        near = sorted(os.path.basename(p) for p in glob.glob(os.path.join(BASE_DIR, "*.csv")))
        raise SystemExit(
            f"Ошибка: файл «{path}» не найден.\n"
            f"Папка скрипта: {BASE_DIR}\n"
            f"CSV-файлы в этой папке: {near if near else 'нет'}\n"
            f"Проверьте имя файла (в частности, количество символов «_») и значение в начале скрипта."
        )
    with open(full, "rb") as fh:
        raw = fh.read()
    try:
        return raw.decode(FILE_ENCODING)
    except UnicodeDecodeError:
        raise SystemExit(
            f"Ошибка: файл «{path}» не читается как {FILE_ENCODING}. "
            f"Пересохраните все входные CSV в одной кодировке или поменяйте FILE_ENCODING."
        )


def load_forces_csv(path: str) -> pd.DataFrame:
    """Читает CSV «Усилия в балочном элементе» и возвращает таблицу
    со столбцами Elem, Load, Node, N, Vy, Vz, Mx, My, Mz в кН и кН·м
    (единицы определяются по заголовкам столбцов)."""
    text = read_text(path)
    lines = text.splitlines()
    skip = next(i for i, ln in enumerate(lines) if "Элемент" in ln)
    df = pd.read_csv(io.StringIO("\n".join(lines[skip:])), sep=";", dtype=str)
    df.columns = [" ".join(str(c).split()) for c in df.columns]

    def find(prefix: str) -> str:
        for c in df.columns:
            if c.startswith(prefix):
                return c
        raise KeyError(f"В CSV не найден столбец «{prefix}». Есть: {list(df.columns)}")

    node_col = next((c for c in df.columns if c.replace(" ", "") == "Часть.1"), None)
    out = pd.DataFrame({
        "Elem": pd.to_numeric(df[find("Элемент")], errors="coerce"),
        "Load": df[find("Нагрузка")].astype(str).str.strip(),
        "Node": df[node_col] if node_col else "",
    })
    units = []
    for key, prefix in [("N", "N"), ("Vy", "Qy"), ("Vz", "Qz"),
                        ("Mx", "Mx"), ("My", "My"), ("Mz", "Mz")]:
        col = find(prefix)
        factor = force_factor(col) if key in ("N", "Vy", "Vz") else moment_factor(col)
        out[key] = pd.to_numeric(df[col].astype(str).str.replace(",", ".", regex=False),
                                 errors="coerce") * factor
        units.append(f"{key}: {header_unit(col) or 'кН/кН·м по умолчанию'}")
    print("Единицы в файле усилий -> " + "; ".join(units) + " (пересчёт в кН и кН·м выполнен)")
    out = out.dropna(subset=["Elem", "N", "My", "Mz", "Vy", "Vz"]).copy()
    out["Elem"] = out["Elem"].astype(int)
    return out


def _norm(name: str) -> str:
    """Нормализация заголовка: без единиц в скобках, пробелов и регистра."""
    s = re.sub(r"[\[(].*?[\])]", "", str(name))
    return "".join(s.split()).lower()


def _to_float(v) -> float:
    return float(str(v).strip().replace(",", ".").replace("\u00a0", ""))


def _read_table(path: str, key_variants: list) -> pd.DataFrame:
    """CSV с «;», заголовок ищется по строке, где есть один из key_variants."""
    lines = read_text(path).splitlines()
    first = next((i for i, ln in enumerate(lines)
                  if any(_norm(c) in key_variants for c in ln.split(";"))), None)
    if first is None:
        raise SystemExit(f"Ошибка: в «{path}» не найден заголовок (ожидался один из {key_variants}).")
    df = pd.read_csv(io.StringIO("\n".join(lines[first:])), sep=";", dtype=str)
    df.attrs["first_row"] = first
    return df


def _find_col(df, variants, path, required: bool = True) -> str | None:
    cols = {_norm(c): c for c in df.columns}
    for v in variants:
        if v in cols:
            return cols[v]
    if required:
        raise SystemExit(f"Ошибка: в «{path}» нет столбца {variants[0]!r}. Найдены: {list(df.columns)}")
    return None


def load_section_table(path: str) -> tuple:
    """Читает таблицу сечений модели. Возвращает (by_id {id: sec}, errors {id: msg})."""
    df = _read_table(path, ["id", "номер", "№"])
    c = {k: _find_col(df, v, path) for k, v in {
        "id": ["id", "номер", "№"],
        "A": ["площадь", "area", "a"],
        "Avy": ["asy"], "Avz": ["asz"],
        "Iy": ["iyy"], "Iz": ["izz"],
        "Cyp": ["cyp"], "Cym": ["cym"], "Czp": ["czp"], "Czm": ["czm"],
    }.items()}
    c_form = _find_col(df, ["форма", "shape"], path, required=False)
    c_name = _find_col(df, ["название", "имя", "name"], path, required=False)
    c_str = {k: cast(str, v) for k, v in c.items()}
    k1 = length_factor_m(c_str["A"], SECTION_LEN_TO_MM / 1000.0) * 1000.0  # длина файла -> мм
    scale = {"A": k1 ** 2, "Avy": k1 ** 2, "Avz": k1 ** 2, "Iy": k1 ** 4, "Iz": k1 ** 4,
             "Cyp": k1, "Cym": k1, "Czp": k1, "Czm": k1}
    by_id, errors = {}, {}
    for _, r in df.iterrows():
        try:
            sid = int(_to_float(r[c_str["id"]]))
        except (ValueError, TypeError):
            continue
        form = str(r[c_form]).strip() if c_form else ""
        title = str(r[c_name]).strip() if c_name else ""
        label = f"{form} {title}".strip() or f"ID {sid}"
        try:
            sec: dict[str, Any] = {"name": label}
            for key, sc in scale.items():
                try:
                    sec[key] = _to_float(r[c_str[key]]) * sc
                except (ValueError, TypeError):
                    raise ValueError(f"нечисловое значение в столбце «{c_str[key]}»")
                if not (sec[key] > 0):
                    raise ValueError(f"значение в столбце «{c_str[key]}» должно быть > 0")
            sec["Wy"] = sec["Iy"] / max(sec["Czp"], sec["Czm"])
            sec["Wz"] = sec["Iz"] / max(sec["Cyp"], sec["Cym"])
            # Высота профиля — полный габарит по обеим локальным поперечным осям.
            # Это позволяет учитывать поворот сечения в модели без отдельной константы.
            sec["section_height_mm"] = max(sec["Cyp"] + sec["Cym"], sec["Czp"] + sec["Czm"])
            sec["ry"] = math.sqrt(sec["Iy"] / sec["A"])
            sec["rz"] = math.sqrt(sec["Iz"] / sec["A"])
            by_id[sid] = sec
        except ValueError as ex:
            errors[sid] = f"сечение ID {sid} ({label}): {ex}"
    return by_id, errors


def load_nodes(path: str) -> dict:
    """Читает координаты узлов: {номер: (X, Y, Z)} в метрах (файл обязателен)."""
    text = read_text(path)
    df = pd.read_csv(io.StringIO(text), sep=None, engine="python", dtype=str)
    cols = {c: " ".join(str(c).split()).lower() for c in df.columns}

    def pick(prefixes):
        for c, n in cols.items():
            if any(n.startswith(p) for p in prefixes):
                return c
        return None

    c_id = pick(("узел", "node", "№", "номер", "id"))
    c_X, c_Y, c_Z = pick(("x",)), pick(("y",)), pick(("z",))
    if None in (c_id, c_X, c_Y, c_Z):
        df = pd.read_csv(io.StringIO(text), sep=None, engine="python", dtype=str, header=None)
        c_id, c_X, c_Y, c_Z = df.columns[:4]
    assert c_id is not None and c_X is not None and c_Y is not None and c_Z is not None
    nodes = {}
    for _, r in df.iterrows():
        try:
            num = int(float(str(r[c_id]).replace(",", ".")))
            xyz = tuple(float(str(r[c]).replace(",", ".")) * length_factor_m(c, COORD_TO_M)
                        for c in (c_X, c_Y, c_Z))
        except ValueError:
            continue
        nodes[num] = xyz
    return nodes


def element_lengths(
    df: pd.DataFrame,
    nodes: dict,
    find_braces_y: bool = FIND_BRACES_y,
    find_braces_z: bool = FIND_BRACES_z,
    force_jump_tol_kN: float = FORCE_JUMP_TOL_KN,
    moment_jump_tol_kNm: float = MOMENT_JUMP_TOL_KNM,
) -> tuple:
    """Определяет геометрические длины конструктивных элементов раздельно для двух
    главных плоскостей инерции: (Ly_м, Lz_м).
    Для плоскости с find_braces_* == True цепочка соосных КЭ разрывается в узлах
    со скачком усилий выше порога; при find_braces_* == False скачки игнорируются
    и все соосные КЭ объединяются в единый суперэлемент.
    Возвращает (lengths {elem: (Ly_м, Lz_м)}, problems {elem: сообщение})."""
    seg_lengths, seg_ends, problems = {}, {}, {}
    # Метка конца элемента в столбце «Часть»: «I[123]», «J(456)», «I 123», «J789»
    pat = re.compile(r"^\s*([IJ])\s*[\[(]?\s*(\d+)", re.IGNORECASE)
    for elem, g in df.groupby("Elem"):
        ends = {"I": set(), "J": set()}
        for v in g["Node"].astype(str):
            m = pat.match(v)
            if m:
                ends[m.group(1).upper()].add(int(m.group(2)))
        if not ends["I"] or not ends["J"]:
            problems[elem] = "в выгрузке нет строки узла I или J для элемента"
            continue
        if len(ends["I"]) > 1 or len(ends["J"]) > 1:
            problems[elem] = f"неоднозначные узлы: I={sorted(ends['I'])}, J={sorted(ends['J'])}"
            continue
        ni, nj = next(iter(ends["I"])), next(iter(ends["J"]))
        if not nodes:
            problems[elem] = f"не найден файл координат узлов «{NODES_FILE}» (узлы I={ni}, J={nj})"
            continue
        miss = [n for n in (ni, nj) if n not in nodes]
        if miss:
            problems[elem] = f"нет координат узла(ов) {miss} в «{NODES_FILE}»"
            continue
        L = math.dist(nodes[ni], nodes[nj])
        if L <= 1e-9:
            problems[elem] = f"нулевая длина (узлы I={ni}, J={nj} совпадают)"
            continue
        seg_lengths[elem] = L
        seg_ends[elem] = (ni, nj)

    need_forces = bool(find_braces_y) or bool(find_braces_z)
    # Усилия в узлах (загружаются только если хотя бы в одной плоскости включён поиск раскреплений)
    end_forces = {}
    if need_forces:
        for _, r in df.iterrows():
            elem = r["Elem"]
            if elem not in seg_lengths:
                continue
            m = pat.match(str(r["Node"]))
            if m:
                n_num = int(m.group(2))
                end_forces[(elem, n_num, r["Load"])] = (
                    float(r["N"]), float(r["Vy"]), float(r["Vz"]),
                    float(r["My"]), float(r["Mz"]),
                )
    loads = df["Load"].unique() if need_forces else ()

    unit_vec = {}
    node_to_elems = defaultdict(list)
    for elem, (ni, nj) in seg_ends.items():
        p1, p2 = nodes[ni], nodes[nj]
        L = seg_lengths[elem]
        unit_vec[elem] = tuple((p2[k] - p1[k]) / L for k in range(3))
        node_to_elems[ni].append(elem)
        node_to_elems[nj].append(elem)

    # Два графа смежности:
    # adj_y — отсутствие раскреплений в плоскости x-z (изгиб относительно оси y: N, Vz, My)
    # adj_z — отсутствие раскреплений в плоскости x-y (изгиб относительно оси z: N, Vy, Mz)
    adj_y = defaultdict(set)
    adj_z = defaultdict(set)
    for node, elems in node_to_elems.items():
        if len(elems) != 2:
            continue
        e1, e2 = elems
        dot = abs(sum(unit_vec[e1][k] * unit_vec[e2][k] for k in range(3)))
        if dot < 0.9999:
            continue
        # Если find_braces_* == False, раскреплений в этой плоскости нет -> сегменты склеиваются
        brace_y = False
        brace_z = False
        if need_forces:
            for ld in loads:
                f1 = end_forces.get((e1, node, ld))
                f2 = end_forces.get((e2, node, ld))
                if not (f1 and f2):
                    continue
                dN = abs(f1[0] - f2[0])
                dVy, dVz = abs(f1[1] - f2[1]), abs(f1[2] - f2[2])
                dMy, dMz = abs(f1[3] - f2[3]), abs(f1[4] - f2[4])
                if find_braces_y and not brace_y:
                    if dN > force_jump_tol_kN or dVz > force_jump_tol_kN or dMy > moment_jump_tol_kNm:
                        brace_y = True
                if find_braces_z and not brace_z:
                    if dN > force_jump_tol_kN or dVy > force_jump_tol_kN or dMz > moment_jump_tol_kNm:
                        brace_z = True
                if (not find_braces_y or brace_y) and (not find_braces_z or brace_z):
                    break
        if not brace_y:
            adj_y[e1].add(e2)
            adj_y[e2].add(e1)
        if not brace_z:
            adj_z[e1].add(e2)
            adj_z[e2].add(e1)

    Ly_map = _collect_chain_lengths(seg_lengths, adj_y)
    Lz_map = _collect_chain_lengths(seg_lengths, adj_z)
    lengths = {elem: (Ly_map[elem], Lz_map[elem]) for elem in seg_lengths}
    return lengths, problems


def safe_name(text: str) -> str:
    """Имя для файла: без символов, недопустимых в Windows."""
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(text)).strip("_")


def _brace_status_text() -> str:
    y_str = "поиск вкл" if FIND_BRACES_y else "откл (суперэлемент)"
    z_str = "поиск вкл" if FIND_BRACES_z else "откл (суперэлемент)"
    base = f"Ly (пл. x-z): {y_str}; Lz (пл. x-y): {z_str}"
    if FIND_BRACES_y or FIND_BRACES_z:
        return f"{base} [пороги: {FORCE_JUMP_TOL_KN} кН, {MOMENT_JUMP_TOL_KNM} кН·м]"
    return base


def write_report(path: str, sec: dict | None, res_df: pd.DataFrame, skipped_df: pd.DataFrame,
                 section_error: Optional[str] = None) -> None:
    """Записывает отчёт по одному сечению."""
    param_rows = [("Сечение", sec["name"] if sec else "")]
    if sec:
        param_rows += [
            ("Поиск раскреплений", _brace_status_text()),
            ("Роль элементов", ROLE),
            ("Нагрузки для растянутых (табл. 33)", TENSION_LOAD),
            ("Группа 4, +10% к гибкости (п. 10.4.2)", "да" if STRUCTURE_GROUP_4 else "нет"),
            ("Тип сечения для кривой устойчивости (табл. 7)", SECTION_TYPE),
            ("Габаритная высота сечения по файлу, мм", round(sec["section_height_mm"], 2)),
            ("Формула (7а), gamma_res для прокатного двутавра", "да" if SECTION_TYPE == "ДВУТАВР ПРОКАТНЫЙ" else "не применяется"),
            ("Тип сечения (табл. Д.2)", SECTION_TYPE_D2),
            ("Af/Aw (табл. Д.2)", AF_AW if AF_AW is not None else "не требуется (типы 1-4)"),
            ("a1/h (табл. Д.2)", A1_H if SECTION_TYPE_D2 in (6, 7) else "не используется"),
            ("Ry, МПа", RY), ("E, МПа", E), ("gamma_c", GAMMA_C),
            ("mu_y", MU_y), ("mu_z", MU_z),
            ("A, мм2", round(sec["A"], 2)), ("Iy, мм4", round(sec["Iy"], 1)),
            ("Iz, мм4", round(sec["Iz"], 1)),
            ("Wy, мм3", round(sec["Wy"], 1)), ("Wz, мм3", round(sec["Wz"], 1)),
            ("ry, мм", round(sec["ry"], 3)), ("rz, мм", round(sec["rz"], 3)),
            ("Asy, мм2", round(sec["Avy"], 2)), ("Asz, мм2", round(sec["Avz"], 2)),
        ]
    if section_error:
        param_rows.append(("СООБЩЕНИЕ", section_error))
    params_df = pd.DataFrame(param_rows, columns=["Параметр", "Значение"])

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        if not res_df.empty:
            num_k = pd.to_numeric(res_df["Макс. коэф. исп."], errors="coerce").fillna(float("inf"))
            res_df = res_df.assign(_sort_k=num_k)
            idx_max = res_df.groupby("Элемент №")["_sort_k"].idxmax()
            summary_df = (
                res_df.loc[idx_max]
                .sort_values(by="_sort_k", ascending=False)
                .drop(columns=["_sort_k"])
            )
            res_df = res_df.drop(columns=["_sort_k"])
            summary_df.to_excel(writer, sheet_name="Сводка по элементам", index=False)
            res_df.to_excel(writer, sheet_name="Полный расчёт", index=False)
        params_df.to_excel(writer, sheet_name="Сечение и параметры", index=False)
        if not skipped_df.empty or res_df.empty:
            skipped_df.to_excel(writer, sheet_name="Не рассчитано", index=False)

        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        bold_font = Font(bold=True)
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for cell in ws[1]:
                cell.font = bold_font
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[col[0].column_letter].width = min(max_len, 80) + 4
            if sheet_name in ("Сводка по элементам", "Полный расчёт"):
                headers = [c.value for c in ws[1]]
                status_col_idx = headers.index("Статус СП 16") + 1
                for r in range(2, ws.max_row + 1):
                    cell = ws.cell(row=r, column=status_col_idx)
                    cell.fill = green_fill if cell.value == "OK" else red_fill
            elif sheet_name == "Не рассчитано":
                for r in range(2, ws.max_row + 1):
                    ws.cell(row=r, column=2).fill = red_fill


def main():
    if ROLE not in ROLES:
        raise SystemExit(f"Ошибка: ROLE должен быть одним из {list(ROLES)}.")
    if TENSION_LOAD not in TENSION_LOAD_INDEX:
        raise SystemExit(f"Ошибка: TENSION_LOAD должен быть одним из {list(TENSION_LOAD_INDEX)}.")
    if ROLES[ROLE][1][TENSION_LOAD_INDEX[TENSION_LOAD]] is None:
        ok = [k for k, i in TENSION_LOAD_INDEX.items() if ROLES[ROLE][1][i] is not None]
        raise SystemExit(f"Ошибка: для роли {ROLE!r} в табл. 33 нет предельной гибкости при нагрузках "
                         f"{TENSION_LOAD!r}; допустимо: {ok}.")
    if SECTION_TYPE not in SECTION_CURVE_TYPES:
        raise SystemExit("Ошибка: SECTION_TYPE должен быть одним из: " + ", ".join(SECTION_CURVE_TYPES))
    if SECTION_TYPE_D2 not in range(1, 12):
        raise SystemExit("Ошибка: SECTION_TYPE_D2 должен быть целым числом от 1 до 11 (табл. Д.2 СП 16).")
    if SECTION_TYPE_D2 >= 5 and AF_AW is None:
        raise SystemExit(
            f"Ошибка: для типа сечения SECTION_TYPE_D2={SECTION_TYPE_D2} по табл. Д.2 СП 16 "
            f"необходимо задать параметр AF_AW (отношение площади полки Af к площади стенки Aw)."
        )
    if SECTION_TYPE_D2 in (6, 7) and not (0.0 <= A1_H <= 0.15):
        raise SystemExit("Ошибка: для типов сечений 6 и 7 отношение A1_H (a1/h) должно быть в пределах 0..0.15.")

    print(f"Чтение файла усилий {FORCES_FILE}...")
    df = load_forces_csv(FORCES_FILE)
    elements = sorted(df["Elem"].unique())
    nodes = load_nodes(NODES_FILE)
    lengths, length_problems = element_lengths(
        df,
        nodes,
        find_braces_y=FIND_BRACES_y,
        find_braces_z=FIND_BRACES_z,
        force_jump_tol_kN=FORCE_JUMP_TOL_KN,
        moment_jump_tol_kNm=MOMENT_JUMP_TOL_KNM,
    )
    print(f"Координат узлов: {len(nodes)}; раскрепления -> {_brace_status_text()}; "
          f"длина определена для {len(lengths)} из {len(elements)} элементов.")

    by_id, sec_errors = load_section_table(SECTIONS_FILE)
    ids = sorted(set(by_id) | set(sec_errors))
    print(f"Сечений в файле: {len(ids)}. Расчёт выполняется для каждого сечения для всех элементов.")

    skipped_df = pd.DataFrame(
        [{"Элемент №": e, "Сообщение": msg} for e, msg in sorted(length_problems.items())],
        columns=["Элемент №", "Сообщение"])
    if not skipped_df.empty:
        print(f"Внимание: для {len(skipped_df)} элементов длина не определена — они не рассчитываются.")
        for _, r in skipped_df.head(5).iterrows():
            print(f"  элемент {r['Элемент №']}: {r['Сообщение']}")

    for sid in ids:
        if sid in sec_errors:
            out = os.path.join(BASE_DIR, f"{OUTPUT_PREFIX}_{sid}.xlsx")
            print(f"Сечение ID {sid}: {sec_errors[sid]} — расчёт не выполнен.")
            write_report(out, None, pd.DataFrame(), skipped_df, section_error=sec_errors[sid])
            continue
        sec = dict(by_id[sid])
        sec.update({
            "role": ROLE,
            "section_type": SECTION_TYPE,
            "sec_type_d2": SECTION_TYPE_D2,
            "af_aw": AF_AW,
            "a1_h": A1_H,
            "cy": PLASTIC_cy,
            "cz": PLASTIC_cz,
            "n": PLASTIC_N,
        })
        results = []
        for _, row in df.iterrows():
            elem = row["Elem"]
            if elem in length_problems:
                continue
            Ly_m, Lz_m = lengths[elem]
            res = check_element_sp16(
                N_kN=float(row["N"]), My_kNm=float(row["My"]), Mz_kNm=float(row["Mz"]),
                Vy_kN=float(row["Vy"]), Vz_kN=float(row["Vz"]),
                sec=sec, Ly_m=Ly_m, Lz_m=Lz_m,
            )
            results.append({
                "Элемент №": elem,
                "Узел": row["Node"],
                "Сечение": sec["name"],
                "Ly, м": round(Ly_m, 3),
                "Lz, м": round(Lz_m, 3),
                "Сочетание": row["Load"],
                "N, кН": round(float(row["N"]), 2),
                "My, кНм": round(float(row["My"]), 2),
                "Mz, кНм": round(float(row["Mz"]), 2),
                **res,
            })
        res_df = pd.DataFrame(results)
        out = os.path.join(BASE_DIR, f"{OUTPUT_PREFIX}_{sid}_{safe_name(sec['name'])}.xlsx")
        write_report(out, sec, res_df, skipped_df)
        if res_df.empty:
            print(f"[{sec['name']}] ни один элемент не рассчитан -> {out}")
        else:
            num_k = pd.to_numeric(res_df["Макс. коэф. исп."], errors="coerce").fillna(float("inf"))
            worst = res_df.iloc[num_k.to_numpy().argmax()].to_dict()
            n_fail = res_df.loc[res_df["Статус СП 16"] != "OK", "Элемент №"].nunique()
            print(f"[{sec['name']}] макс. коэф. {worst['Макс. коэф. исп.']} "
                  f"(элемент {worst['Элемент №']}, {worst['Сочетание']}); "
                  f"не проходят: {n_fail} из {res_df['Элемент №'].nunique()} -> {out}")
    print("Готово.")


if __name__ == "__main__":
    main()
